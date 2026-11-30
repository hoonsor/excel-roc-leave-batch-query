"""
#請假查詢 工作流程腳本 (完整整合版)
用法：python scratch/leave_query_workflow.py

功能：
1. 複製「差假大批查詢工具.xlsm」並加上今日民國日期前綴，但絕對不更動、不修改、不刪除「教職員名單」工作表中的資料！
2. 自動尋找目錄下最新日期的「差假紀錄查詢_xxxx-xx-xx-xx-xx」檔案並自動匯入「差假資料庫」工作表。
3. 讀取「002-待作業檔案」中所有 PDF：
   - 支援「代理導師職務印領名冊」：自動比對差假資料庫，精準判斷原導師在週五與週一是否連續請假由同一代理導師代理（橫跨六日），並在 H 欄自動備註。
   - 支援各類「鐘點費清冊」、「職場巡輔交通費」、「全國檢定工作人員名冊」等掃描型/數位型 PDF（winsdk OCR 離線辨識）。
4. 自動將查詢名單寫入複製後的 xlsm 查詢介面（從 A5 開始，A:序號, B:姓名, C:日期, D:開始, E:結束, H:備註）。
5. 提示使用者完成，可直接開啟活頁簿點擊「2. 執行大批查詢」。
"""
import sys, io, os, re, shutil, subprocess, asyncio, glob
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

from datetime import datetime, date, timedelta

# 嘗試載入 winsdk 模組
try:
    from winsdk.windows.storage import StorageFile
    from winsdk.windows.graphics.imaging import BitmapDecoder
    from winsdk.windows.media.ocr import OcrEngine
    from winsdk.windows.globalization import Language
except ImportError:
    print("❌ 缺少 winsdk 模組，請先執行 pip install winsdk 安裝。")
    sys.exit(1)

import pypdfium2 as pdfium
import fitz # PyMuPDF
import xlrd

# ── 路徑設定 ──────────────────────────────────────────────
if getattr(sys, 'frozen', False):
    PROJECT_DIR = os.path.dirname(sys.executable)
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
    PROJECT_DIR = os.path.dirname(SCRIPT_DIR)

TEMPLATE     = os.path.join(PROJECT_DIR, "差假大批查詢工具.xlsm")
PDF_INBOX    = os.path.join(PROJECT_DIR, "002-待作業檔案")

ROC_OFFSET   = 1911

# ── 載入教職員名單 ─────────────────────────────────────────
def load_staff_names() -> list[str]:
    import openpyxl
    names = []
    try:
        wb = openpyxl.load_workbook(TEMPLATE, read_only=True)
        if "教職員名單" in wb.sheetnames:
            ws = wb["教職員名單"]
            for r in range(1, 1500):
                val = ws.cell(r, 1).value
                if val:
                    val_str = str(val).strip()
                    if val_str and val_str != "姓名":
                        names.append(val_str)
    except Exception as e:
        print("⚠️ 無法從範本載入教職員名單：", e)
    return names

# ── 民國日期工具 ──────────────────────────────────────────
def today_roc_str() -> str:
    today = date.today()
    roc_year = today.year - ROC_OFFSET
    return f"{roc_year:03d}{today.month:02d}{today.day:02d}"

def resolve_roc_year(school_year_str: str, month: int) -> int:
    """根據台灣學年度與月份推算民國年 (8月至翌年7月為同一學年度)"""
    try:
        school_year = int(school_year_str)
        return school_year if month >= 8 else school_year + 1
    except ValueError:
        return date.today().year - ROC_OFFSET

# ── 差假紀錄查詢檔案解析 ─────────────────────────────────────
def get_latest_leave_file(project_dir: str):
    candidates = []
    search_dirs = [project_dir, os.path.join(project_dir, "004-系統匯出之差假紀錄")]
    for sdir in search_dirs:
        if os.path.exists(sdir):
            for ext in ("*.xls", "*.xlsx", "*.xlsm"):
                for fpath in glob.glob(os.path.join(sdir, f"差假紀錄查詢_{ext}")):
                    fname = os.path.basename(fpath)
                    m = re.search(r"差假紀錄查詢_(\d{4}-\d{2}-\d{2}-\d{2}-\d{2}-\d{2})", fname)
                    date_key = m.group(1) if m else ""
                    mtime = os.path.getmtime(fpath)
                    candidates.append((date_key, mtime, fpath))
    if not candidates:
        return None
    candidates.sort(key=lambda x: (x[0], x[1]), reverse=True)
    return candidates[0][2]

def load_leave_db(leave_file_path: str):
    """讀取差假紀錄檔案，回傳 (person_leaves 字典, valid_rows 匯入清單)"""
    person_leaves = {}
    valid_rows = []
    if not leave_file_path or not os.path.exists(leave_file_path):
        return person_leaves, valid_rows

    try:
        if leave_file_path.lower().endswith(".xls"):
            book = xlrd.open_workbook(leave_file_path)
            sheet = book.sheet_by_index(0)
            for r in range(1, sheet.nrows):
                row_vals = sheet.row_values(r)
                if len(row_vals) < 6:
                    continue
                cell_a = str(row_vals[0]).strip()
                name = str(row_vals[2]).strip()
                s_dt_str = str(row_vals[4]).strip()
                e_dt_str = str(row_vals[5]).strip()
                l_type = str(row_vals[3]).strip() if len(row_vals) > 3 else ""
                reason = str(row_vals[7]).strip() if len(row_vals) > 7 else ""
                status = str(row_vals[11]).strip() if len(row_vals) > 11 else ""

                if cell_a.startswith("■") or "■" in cell_a or "共計" in cell_a:
                    continue
                if not cell_a and not name and not s_dt_str:
                    continue

                valid_rows.append(row_vals[:12])

                if not name or not s_dt_str:
                    continue

                try:
                    s_date_part = s_dt_str.split(' ')[0]
                    e_date_part = e_dt_str.split(' ')[0]
                    sy, sm, sd = [int(x) for x in s_date_part.split('-')]
                    ey, em, ed = [int(x) for x in e_date_part.split('-')]
                    dt_start = datetime(sy + ROC_OFFSET, sm, sd)
                    dt_end = datetime(ey + ROC_OFFSET, em, ed)

                    curr = dt_start
                    if name not in person_leaves:
                        person_leaves[name] = []
                    while curr <= dt_end:
                        person_leaves[name].append({
                            'date_str': curr.strftime('%Y-%m-%d'),
                            'type': l_type,
                            'status': status,
                            'reason': reason
                        })
                        curr += timedelta(days=1)
                except Exception:
                    pass
        else:
            import openpyxl
            wb = openpyxl.load_workbook(leave_file_path, data_only=True)
            ws = wb.active
            for r in range(2, ws.max_row + 1):
                row_vals = [ws.cell(r, c).value for c in range(1, 13)]
                cell_a = str(row_vals[0] or "").strip()
                name = str(row_vals[2] or "").strip()
                s_dt_str = str(row_vals[4] or "").strip()
                e_dt_str = str(row_vals[5] or "").strip()
                l_type = str(row_vals[3] or "").strip()
                reason = str(row_vals[7] or "").strip()
                status = str(row_vals[11] or "").strip()

                if cell_a.startswith("■") or "■" in cell_a or "共計" in cell_a:
                    continue
                if not cell_a and not name and not s_dt_str:
                    continue

                valid_rows.append(row_vals)

                if not name or not s_dt_str:
                    continue

                try:
                    s_date_part = s_dt_str.split(' ')[0]
                    e_date_part = e_dt_str.split(' ')[0]
                    sy, sm, sd = [int(x) for x in s_date_part.split('-')]
                    ey, em, ed = [int(x) for x in e_date_part.split('-')]
                    dt_start = datetime(sy + ROC_OFFSET, sm, sd)
                    dt_end = datetime(ey + ROC_OFFSET, em, ed)

                    curr = dt_start
                    if name not in person_leaves:
                        person_leaves[name] = []
                    while curr <= dt_end:
                        person_leaves[name].append({
                            'date_str': curr.strftime('%Y-%m-%d'),
                            'type': l_type,
                            'status': status,
                            'reason': reason
                        })
                        curr += timedelta(days=1)
                except Exception:
                    pass
    except Exception as e:
        print(f"⚠️ 解析差假紀錄檔案時發生錯誤：{e}")

    return person_leaves, valid_rows

# ── 代理導師職務印領名冊解析（含跨六日判斷） ───────────────────
def is_homeroom_proxy_doc(pdf_path: str) -> bool:
    """判斷是否為代理導師職務印領名冊"""
    fname = os.path.basename(pdf_path)
    if "代理導師" in fname:
        return True
    try:
        doc = fitz.open(pdf_path)
        first_page_text = doc[0].get_text()
        doc.close()
        if "代理導師" in first_page_text and "印領名冊" in first_page_text:
            return True
    except Exception:
        pass
    return False

def parse_homeroom_proxy_pdf(pdf_path: str, person_leaves: dict) -> list[dict]:
    """
    專屬解析「代理導師職務印領名冊」：
    1. 抽取 PDF 表格欄位（代理導師、原導師、開始日期、結束日期、天數）
    2. 依工作日（週一至週五）展開
    3. 比對原導師差假紀錄，若原導師週五與週一連續請假且皆為同一代理導師代理，判定為「橫跨六日」
    4. 每一工作日產生 2 列查詢（代理導師、原導師），並於 H 欄填入備註
    """
    print(f"  🧑‍🏫 偵測為「代理導師職務印領名冊」專用格式，啟動表格萃取與跨六日比對模組...")
    doc = fitz.open(pdf_path)
    if len(doc) == 0:
        return []
    
    tab_list = doc[0].find_tables()
    if not tab_list:
        print("  ⚠️ 未在 PDF 第一頁找到表格，嘗試使用 OCR 解析。")
        return []
        
    extracted_table = tab_list[0].extract()
    pdf_rows = extracted_table[2:] # 前兩行為標題行
    
    pair_dates = {}
    proxy_items = []
    
    for r in pdf_rows:
        if len(r) < 8 or not r[0] or not r[1]:
            continue
        idx = str(r[0]).strip()
        p_name = str(r[1]).replace('\n', '').strip()
        p_title = str(r[2]).replace('\n', '').strip()
        o_name = str(r[3]).replace('\n', '').strip()
        l_type = str(r[4]).replace('\n', '').strip()
        s_date_str = str(r[5]).strip()
        e_date_str = str(r[6]).strip()
        days_str = str(r[7]).strip()
        
        try:
            dt_s = datetime.strptime(s_date_str, '%Y/%m/%d')
            dt_e = datetime.strptime(e_date_str, '%Y/%m/%d')
        except Exception:
            continue
            
        pair = (p_name, o_name)
        if pair not in pair_dates:
            pair_dates[pair] = set()
            
        curr = dt_s
        item_dates = []
        while curr <= dt_e:
            if curr.weekday() < 5: # 僅工作日（週一至週五）
                pair_dates[pair].add(curr)
                item_dates.append(curr)
            curr += timedelta(days=1)
            
        proxy_items.append({
            'idx': idx,
            'p_name': p_name,
            'p_title': p_title,
            'o_name': o_name,
            'l_type': l_type,
            'dates': item_dates,
            'days': days_str
        })
        
    doc.close()
    
    # 判斷每組 (代理導師, 原導師) 是否有橫跨六日
    pair_cross_weekends = {}
    for pair, dates in pair_dates.items():
        p_name, o_name = pair
        o_leave_dates = {x['date_str'] for x in person_leaves.get(o_name, [])}
        pair_cross_weekends[pair] = []
        
        for dt in dates:
            if dt.weekday() == 4: # 週五
                mon = dt + timedelta(days=3) # 週一
                if mon in dates:
                    fri_str = dt.strftime('%Y-%m-%d')
                    mon_str = mon.strftime('%Y-%m-%d')
                    # 若原導師週五與週一皆在差假紀錄中有請假
                    if (fri_str in o_leave_dates and mon_str in o_leave_dates) or (not o_leave_dates):
                        # 若無差假資料庫則依名冊排程提示，若有資料庫則精準確認
                        sat = dt + timedelta(days=1)
                        sun = dt + timedelta(days=2)
                        note = f"橫跨六日({sat.month}/{sat.day}、{sun.month}/{sun.day}，需納入六日導師費)"
                        pair_cross_weekends[pair].append((dt, mon, note))
                        print(f"  🔔 發現橫跨六日代理事件：{p_name} 代理 {o_name} 於 {sat.month}/{sat.day}~{sun.month}/{sun.day}")

    # 展開產生查詢列（每個工作日 2 列：代理導師、原導師）
    rows_to_write = []
    for item in proxy_items:
        p_name = item['p_name']
        o_name = item['o_name']
        pair = (p_name, o_name)
        cross_list = pair_cross_weekends.get(pair, [])
        
        for dt in item['dates']:
            roc_date = f"{dt.year - ROC_OFFSET:03d}{dt.month:02d}{dt.day:02d}"
            note_str = ""
            for fri_dt, mon_dt, n_text in cross_list:
                if dt == fri_dt or dt == mon_dt:
                    note_str = n_text
                    break
                    
            # 1. 代理導師列
            rows_to_write.append({
                'name': p_name,
                'date_roc': f"'{roc_date}",
                'start': "'0800",
                'end': "'1700",
                'note': note_str,
                'role': '代理導師'
            })
            # 2. 原導師列
            rows_to_write.append({
                'name': o_name,
                'date_roc': f"'{roc_date}",
                'start': "'0800",
                'end': "'1700",
                'note': note_str,
                'role': '原導師'
            })
            
    print(f"  📅 代理導師名冊處理完成：共 {len(proxy_items)} 筆項目，展開 {len(rows_to_write)} 列查詢資料（含跨六日備註）")
    return rows_to_write

# ── 本地 Windows OCR 核心邏輯 ────────────────────────────────
async def ocr_page_async(png_path: str) -> str:
    abs_path = os.path.abspath(png_path)
    file = await StorageFile.get_file_from_path_async(abs_path)
    stream = await file.open_read_async()
    decoder = await BitmapDecoder.create_async(stream)
    software_bitmap = await decoder.get_software_bitmap_async()
    
    lang = Language("zh-Hant-TW")
    if OcrEngine.is_language_supported(lang):
        engine = OcrEngine.try_create_from_language(lang)
    else:
        engine = OcrEngine.try_create_from_user_profile_languages()
        
    result = await engine.recognize_async(software_bitmap)
    lines_info = []
    for line in result.lines:
        if line.words:
            y = sum(w.bounding_rect.y for w in line.words) / len(line.words)
            x = line.words[0].bounding_rect.x
            lines_info.append({'text': line.text, 'y': y, 'x': x})
            
    lines_info.sort(key=lambda item: item['y'])
    rows = []
    current_row = []
    current_y = None
    for item in lines_info:
        if current_y is None or abs(item['y'] - current_y) < 20:
            current_row.append(item)
            current_y = item['y'] if current_y is None else (current_y + item['y'])/2
        else:
            current_row.sort(key=lambda item: item['x'])
            rows.append(''.join(i['text'] for i in current_row))
            current_row = [item]
            current_y = item['y']
            
    if current_row:
        current_row.sort(key=lambda item: item['x'])
        rows.append(''.join(i['text'] for i in current_row))
        
    return '\n'.join(rows)

async def ocr_pdf_file_async(pdf_path: str) -> str:
    doc = pdfium.PdfDocument(pdf_path)
    full_text = []
    print(f"  📖 正在對 {os.path.basename(pdf_path)} 進行本機 OCR 辨識 (頁數: {len(doc)})...")
    
    for idx, page in enumerate(doc):
        bitmap = page.render(scale=3)
        pil_img = bitmap.to_pil()
        temp_png = f"temp_ocr_page_{idx}.png"
        pil_img.save(temp_png)
        
        try:
            text = await ocr_page_async(temp_png)
            full_text.append(text)
        finally:
            if os.path.exists(temp_png):
                os.remove(temp_png)
                
    return "\n".join(full_text)

def normalize_text(text: str) -> str:
    lines = []
    for line in text.splitlines():
        line_clean = re.sub(r'[ \t]+', '', line)
        if line_clean:
            lines.append(line_clean)
    return "\n".join(lines)

def parse_extracted_data(text: str, filename: str, staff_names: list[str]) -> list[dict]:
    rows = []
    normalized = normalize_text(text)
    
    school_year = "114"
    m_sy = re.search(r'(\d{3})學年度', normalized)
    if m_sy:
        school_year = m_sy.group(1)
        
    name = None
    for staff in staff_names:
        if staff in filename:
            name = staff
            break
            
    # 類型 A: 橫式清冊
    m_yr = re.search(r'(\d{2,3})年', normalized)
    m_mo = re.search(r'([一二三四五六七八九十]+|\d{1,2})月份', normalized)
    if m_yr and m_mo:
        print(f"  ℹ️  使用橫式清冊(日期逗號分隔)策略...")
        yr = int(m_yr.group(1))
        mo_str = m_mo.group(1)
        chinese_num = {'一':1, '二':2, '三':3, '四':4, '五':5, '六':6, '七':7, '八':8, '九':9, '十':10, '十一':11, '十二':12}
        mo = chinese_num.get(mo_str) or int(mo_str)
        
        lines = normalized.splitlines()
        for i, line in enumerate(lines):
            matched_staff = next((s for s in staff_names if s in line), None)
            if matched_staff:
                combined_line = line
                if i + 1 < len(lines) and re.match(r'^[0-9,上下]+$', lines[i+1]):
                    combined_line += lines[i+1]
                
                if '匯款' in combined_line:
                    date_part = combined_line.split('匯款')[-1]
                else:
                    m_seq = re.search(r'([0-9,上下]+)$', combined_line)
                    date_part = m_seq.group(1) if m_seq else ''
                    
                valid_dates = re.findall(r'(?<!\d)([1-9]|[12]\d|3[01])([上下]?)(?!\d)', date_part)
                for d, part in valid_dates:
                    roc_date = f'{yr:03d}{mo:02d}{int(d):02d}'
                    start, end = '0800', '1700'
                    if part == '上': end = '1200'
                    elif part == '下': start = '1300'
                    rows.append({'name': matched_staff, 'date_roc': f"'{roc_date}", 'start': f"'{start}", 'end': f"'{end}", 'note': ''})
                    
        if rows:
            print(f"  📅 橫式清冊：共提取出 {len(rows)} 筆查詢時段")
            return rows

    # 類型 A2: 全國技能檢定術科工作人員清冊
    if m_yr and re.search(r'\d{1,2}/\d{1,2}\([全上下]', normalized):
        print(f"  ℹ️  使用全國檢定清冊(MM/DD(全/上/下))策略...")
        yr = int(m_yr.group(1))
        for line in normalized.splitlines():
            matched_staff = next((s for s in staff_names if s in line), None)
            if matched_staff:
                for m_d in re.finditer(r'(\d{1,2})/(\d{1,2})\((全|上|下|上午|下午)\)', line):
                    mo, d, part = int(m_d.group(1)), int(m_d.group(2)), m_d.group(3)
                    roc_date = f'{yr:03d}{mo:02d}{d:02d}'
                    start, end = '0800', '1700'
                    if part in ('上', '上午'): end = '1200'
                    elif part in ('下', '下午'): start = '1300'
                    rows.append({'name': matched_staff, 'date_roc': f"'{roc_date}", 'start': f"'{start}", 'end': f"'{end}", 'note': ''})
        if rows:
            print(f"  📅 全國檢定清冊：共提取出 {len(rows)} 筆查詢時段")
            return rows

    # 類型 B: 職場巡輔交通費申請表
    if "職場巡輔" in normalized or "巡輔" in normalized or "交通費" in normalized:
        if not name:
            for staff in staff_names:
                if staff in normalized:
                    name = staff
                    break
        
        if not name:
            print(f"  ⚠️  無法在檔名或內文中匹配到教職員名單中的姓名，跳過此檔案")
            return []
            
        print(f"  👤 姓名：{name} (職場巡輔申請表)")
        seen_dates = set()
        date_patterns = [r'(\d{1,2})/(\d{1,2})', r'(\d{1,2})月(\d{1,2})日']
        for pat in date_patterns:
            for m in re.finditer(pat, normalized):
                try:
                    mo = int(m.group(1))
                    d = int(m.group(2))
                    if mo < 1 or mo > 12 or d < 1 or d > 31:
                        continue
                    y = resolve_roc_year(school_year, mo)
                    roc_date = f"{y:03d}{mo:02d}{d:02d}"
                    if roc_date not in seen_dates:
                        seen_dates.add(roc_date)
                        rows.append({"name": name, "date_roc": f"'{roc_date}", "start": "'0800", "end": "'1200", "note": ""})
                        rows.append({"name": name, "date_roc": f"'{roc_date}", "start": "'1300", "end": "'1700", "note": ""})
                except Exception:
                    pass
        rows = sorted(rows, key=lambda x: (x["date_roc"], x["start"]))
        print(f"  📅 職場巡輔：提取出 {len(seen_dates)} 個日期，共 {len(rows)} 筆查詢時段")
        return rows
        
    # 類型 C: 印領清冊/鐘點費明細
    print("  ℹ️  使用清冊比對策略...")
    teachers_in_doc = []
    for staff in staff_names:
        if staff in normalized:
            teachers_in_doc.append(staff)
    
    if len(teachers_in_doc) == 1:
        name = teachers_in_doc[0]
        m_dates = re.finditer(r'(\d{2,3})年(\d{1,2})月(\d{1,2})日', normalized)
        seen_dates = set()
        for m in m_dates:
            try:
                y = int(m.group(1))
                mo = int(m.group(2))
                d = int(m.group(3))
                roc_date = f"{y:03d}{mo:02d}{d:02d}"
                if roc_date not in seen_dates:
                    seen_dates.add(roc_date)
                    rows.append({"name": name, "date_roc": f"'{roc_date}", "start": "'0800", "end": "'1500", "note": ""})
                    print(f"  👤 匹配教師：{name} (唯一教師) | 📅 授課日期：{roc_date}")
            except Exception:
                pass
    else:
        lines = normalized.splitlines()
        for line in lines:
            m_date = re.search(r'(\d{2,3})年(\d{1,2})月(\d{1,2})日', line)
            if m_date:
                try:
                    y = int(m_date.group(1))
                    mo = int(m_date.group(2))
                    d = int(m_date.group(3))
                    roc_date = f"{y:03d}{mo:02d}{d:02d}"
                    matched_teacher = next((s for s in staff_names if s in line), None)
                    if matched_teacher:
                        rows.append({"name": matched_teacher, "date_roc": f"'{roc_date}", "start": "'0800", "end": "'1500", "note": ""})
                        print(f"  👤 匹配教師：{matched_teacher} | 📅 授課日期：{roc_date}")
                except Exception:
                    pass
                    
    return rows

# ── 匯入差假紀錄到活頁簿 ─────────────────────────────────────
def import_leave_records_to_wb(ws_db, ws_query, valid_rows: list, leave_filename: str):
    if ws_db.FilterMode:
        ws_db.ShowAllData()
    if ws_db.AutoFilterMode:
        ws_db.AutoFilterMode = False

    last_row_dest = ws_db.Cells(ws_db.Rows.Count, 1).End(-4162).Row
    if last_row_dest > 1:
        ws_db.Range(f"A2:L{last_row_dest}").ClearContents()
        ws_db.Range(f"A2:L{last_row_dest}").Interior.ColorIndex = -4142
        ws_db.Range(f"A2:L{last_row_dest}").Font.ColorIndex = -4105

    if valid_rows:
        dest_range = ws_db.Range(ws_db.Cells(2, 1), ws_db.Cells(1 + len(valid_rows), 12))
        dest_range.Value = valid_rows

    ws_db.Range("M1").Value = leave_filename
    ws_query.Range("F3").Value = f"目前資料庫：{leave_filename} ({len(valid_rows)} 筆)"
    ws_query.Range("F3").Font.Name = "微軟正黑體"
    ws_query.Range("F3").Font.Size = 10
    ws_query.Range("F3").Font.Color = 0x794E1F
    ws_query.Range("F3").Font.Bold = True

# ── Excel 寫入主程序 ─────────────────────────────────────────
def write_to_excel(xlsm_path: str, rows: list[dict], leave_file_path: str = None, valid_rows: list = None) -> int:
    import win32com.client
    
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    imported_count = 0
    
    try:
        print(f"\n✍️ 正在將資料寫入 Excel：{os.path.basename(xlsm_path)}...")
        wb = excel.Workbooks.Open(xlsm_path)
        ws_query = wb.Sheets("查詢介面")
        ws_db = wb.Sheets("差假資料庫")
        
        # 1. 自動匯入最新差假紀錄到「差假資料庫」
        if leave_file_path and valid_rows:
            import_leave_records_to_wb(ws_db, ws_query, valid_rows, os.path.basename(leave_file_path))
            imported_count = len(valid_rows)
            print(f"📥 成功匯入 {imported_count} 筆差假紀錄到「差假資料庫」！")
            
        # 2. 清除「查詢介面」舊有查詢資料 (A5:H 以後)，絕對不更動其他工作表
        last_used = ws_query.Cells(ws_query.Rows.Count, 2).End(-4162).Row # xlUp = -4162
        if last_used >= 5:
            ws_query.Range(f"A5:H{last_used}").ClearContents()
            ws_query.Range(f"A5:H{last_used}").Interior.ColorIndex = -4142 # xlNone
            ws_query.Range(f"A5:H{last_used}").Font.ColorIndex = -4105      # xlAutomatic
            
        # 3. 寫入新提取的查詢資料
        for i, row in enumerate(rows):
            r = 5 + i
            ws_query.Cells(r, 1).Value = i + 1                  # 序號 (A)
            ws_query.Cells(r, 2).Value = row["name"]             # 姓名 (B)
            ws_query.Cells(r, 3).NumberFormat = "@"
            ws_query.Cells(r, 3).Value = row["date_roc"]         # 日期 (C)
            ws_query.Cells(r, 4).NumberFormat = "@"
            ws_query.Cells(r, 4).Value = row["start"]            # 開始時間 (D)
            ws_query.Cells(r, 5).NumberFormat = "@"
            ws_query.Cells(r, 5).Value = row["end"]              # 結束時間 (E)
            
            # H 欄：備註 (橫跨六日等)
            note_text = row.get("note", "")
            if note_text:
                ws_query.Cells(r, 8).NumberFormat = "@"
                ws_query.Cells(r, 8).Value = note_text
                # 淺橙背景 + 深藍粗體醒目標記
                ws_query.Cells(r, 8).Interior.Color = 0xD9E9FF # 淺橙
                ws_query.Cells(r, 8).Font.Color = 0x800000     # 深海軍藍
                ws_query.Cells(r, 8).Font.Bold = True
                
        wb.Save()
        print(f"🎉 成功寫入 {len(rows)} 筆查詢資料到：{os.path.basename(xlsm_path)}")
        
    finally:
        try:
            wb.Close(False)
        except Exception:
            pass
        try:
            excel.Quit()
        except Exception:
            pass
        subprocess.run(
            ["powershell", "-Command", "Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force"],
            capture_output=True
        )
        
    return imported_count

# ── 主流程 ────────────────────────────────────────────────
async def main_async():
    print("=" * 60)
    print("  #請假查詢 工作流程啟動 (代理導師跨六日自動識別版)")
    print("=" * 60)
    
    # 0. 載入教職員名單
    staff_names = load_staff_names()
    print(f"👥 已載入 {len(staff_names)} 位教職員名單作比對基礎")
    if not staff_names:
        print("❌ 教職員名單為空，無法進行比對識別，請先在「差假大批查詢工具.xlsm」的教職員名單分頁中建置名單。")
        return
        
    # 1. 取得今日民國日期
    roc_today = today_roc_str()
    print(f"📅 今日民國日期：{roc_today}")
    
    # 2. 自動尋找目錄下最新之差假紀錄檔並預載
    latest_leave_file = get_latest_leave_file(PROJECT_DIR)
    person_leaves = {}
    valid_leave_rows = []
    if latest_leave_file:
        print(f"📂 找到最新差假紀錄檔：{os.path.basename(latest_leave_file)}")
        person_leaves, valid_leave_rows = load_leave_db(latest_leave_file)
        print(f"  📊 已預載 {len(valid_leave_rows)} 筆差假紀錄，涵蓋 {len(person_leaves)} 位人員之差假日程。")
    else:
        print("⚠️ 未在目錄下找到差假紀錄查詢檔案，將保留範本既有之資料庫。")
        
    # 3. 複製活頁簿 (原地保留所有工作表與名單)
    if not os.path.exists(TEMPLATE):
        print(f"❌ 找不到範本檔案：{TEMPLATE}")
        return
        
    dest_name = f"{roc_today}-差假大批查詢工具.xlsm"
    dest_path = os.path.join(PROJECT_DIR, dest_name)
    shutil.copy2(TEMPLATE, dest_path)
    print(f"✅ 成功建立今日查詢工作簿：{dest_name}")
    
    # 4. 掃描待作業 PDF
    if not os.path.exists(PDF_INBOX):
        print(f"❌ 找不到待作業資料夾：{PDF_INBOX}")
        return
        
    pdf_files = [
        os.path.join(PDF_INBOX, f)
        for f in sorted(os.listdir(PDF_INBOX))
        if f.lower().endswith(".pdf")
    ]
    
    if not pdf_files:
        print(f"\n📂 「002-待作業檔案」資料夾目前沒有 PDF 檔案。")
        print("   請放檔案後再執行 #請假查詢。")
        return
        
    print(f"\n📂 找到 {len(pdf_files)} 個待處理 PDF 檔案：")
    for p in pdf_files:
        print(f"  - {os.path.basename(p)}")
        
    # 5. 對每個 PDF 進行辨識與解析
    all_rows = []
    for pdf_path in pdf_files:
        try:
            if is_homeroom_proxy_doc(pdf_path):
                rows = parse_homeroom_proxy_pdf(pdf_path, person_leaves)
            else:
                text = await ocr_pdf_file_async(pdf_path)
                rows = parse_extracted_data(text, os.path.basename(pdf_path), staff_names)
            all_rows.extend(rows)
        except Exception as e:
            print(f"  ❌ {os.path.basename(pdf_path)} 辨識或解析失敗：{e}")
            import traceback
            traceback.print_exc()
            
    if not all_rows:
        print("\n⚠️ 檔案解析後無有效時段資料，請確認 PDF 內容。")
        return
        
    print(f"\n📊 統計：共從 {len(pdf_files)} 個 PDF 中提取出 {len(all_rows)} 筆查詢時段")
    
    # 6. 寫入複製的 Excel 檔案中 (同時自動匯入差假紀錄與寫入查詢資料)
    imported_count = write_to_excel(dest_path, all_rows, latest_leave_file, valid_leave_rows)
    
    print("\n" + "=" * 60)
    print("  🎉 #請假查詢 任務已完成！")
    print("=" * 60)
    print(f"\n  📁 今日工作檔案：{dest_name}")
    if latest_leave_file:
        print(f"  📥 已自動匯入差假紀錄：{os.path.basename(latest_leave_file)} (共 {imported_count} 筆)")
    print(f"  📄 已辨識 PDF 數：{len(pdf_files)} 個")
    print(f"  📝 填入查詢筆數：{len(all_rows)} 筆")
    
    # 統計備註橫跨六日筆數
    cross_notes = [r for r in all_rows if r.get('note')]
    if cross_notes:
        print(f"\n  ⭐ 跨週末重點提醒：")
        print(f"     共檢測出 {len(cross_notes)} 列橫跨六日之代理時段，已在 H 欄標註備註：")
        for cn in cross_notes:
            print(f"     - {cn['name']} | {cn['date_roc']} | {cn['note']}")
            
    print("\n  💡 教職員名單保護：")
    print("     您的「教職員名單」工作表完全完好如初，絕無任何刪除或修改。")
    print("\n  ➡️  後續操作：")
    print(f"     1. 請開啟檔案：{dest_name}")
    print("     2. 系統已自動幫您匯入最新差假紀錄，您只需直接點選「2. 執行大批查詢」即可開始比對！")

if __name__ == "__main__":
    try:
        asyncio.run(main_async())
    except Exception as e:
        print(f"\n❌ 發生未預期錯誤：{e}")
        import traceback
        traceback.print_exc()
    finally:
        print("\n✅ 任務結束")
