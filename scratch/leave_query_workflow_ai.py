import sys, os, glob, shutil, asyncio, json, datetime
import xlwings as xw
import pypdfium2 as pdfium
from google import genai
from pydantic import BaseModel, Field

class LeaveRecord(BaseModel):
    name: str = Field(description="教職員姓名（若有空格請刪除）")
    date_roc: str = Field(description="民國日期，格式為 YYYMMDD，例如 1150102")
    start: str = Field(description="開始時間，如 0800（上午）, 1300（下午）")
    end: str = Field(description="結束時間，如 1200（上午）, 1700（下午/全天）")

class LeaveExtraction(BaseModel):
    records: list[LeaveRecord]

def get_staff_names(wb) -> list[str]:
    ws = wb.sheets["教職員名單"]
    names = []
    r = 2
    while True:
        name = ws.range(f"B{r}").value
        if not name: break
        names.append(str(name).strip().replace(' ', ''))
        r += 1
    return names

async def process_pdf_ai(pdf_path: str, staff_names: list[str]) -> list[dict]:
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        print("❌ 錯誤：找不到 GEMINI_API_KEY 環境變數，請先設定。")
        sys.exit(1)
        
    client = genai.Client(api_key=api_key)
    
    print(f"  📖 正在使用 Gemini 2.5 Flash 解析 {os.path.basename(pdf_path)}...")
    doc = pdfium.PdfDocument(pdf_path)
    all_records = []
    
    for i in range(len(doc)):
        page = doc[i]
        bitmap = page.render(scale=3)
        pil_img = bitmap.to_pil()
        
        prompt = f'''
請從這張圖片中萃取出教職員的差假/出差時段。
這是一份包含多位教職員姓名與日期的清冊。
請提取每位教職員對應的日期與時間。
如果是上午，時間為 0800 到 1200。
如果是下午，時間為 1300 到 1700。
如果是全天（沒有特別標註上下午），時間為 0800 到 1700。
民國年份與月份通常寫在標題或右上角。
請注意：只有存在於以下名單中的姓名才需要提取：
{", ".join(staff_names)}
'''
        
        try:
            response = client.models.generate_content(
                model='gemini-2.5-flash',
                contents=[prompt, pil_img],
                config={
                    'response_mime_type': 'application/json',
                    'response_schema': LeaveExtraction,
                    'temperature': 0.1,
                }
            )
            result = json.loads(response.text)
            for r in result.get('records', []):
                all_records.append({
                    'name': r['name'],
                    'date_roc': r['date_roc'],
                    'start': r['start'],
                    'end': r['end']
                })
            print(f"    ✔️ 第 {i+1} 頁提取了 {len(result.get('records', []))} 筆資料")
        except Exception as e:
            print(f"    ❌ 第 {i+1} 頁解析失敗: {e}")
            
    return all_records

async def main():
    print("============================================================")
    print("  🤖 #請假查詢 工作流程啟動 (Gemini AI 智慧辨識版)")
    print("============================================================")
    
    base_dir = r"d:\北科附工\015-Antigravity工作資料夾\03-Antigravity協助撰寫巨集"
    src_excel = os.path.join(base_dir, "差假大批查詢工具.xlsm")
    today_roc = str(datetime.date.today().year - 1911) + datetime.date.today().strftime("%m%d")
    target_excel = os.path.join(base_dir, f"{today_roc}-差假大批查詢工具.xlsm")
    pdf_dir = os.path.join(base_dir, "002-待作業檔案")
    
    if not os.path.exists(target_excel):
        shutil.copy2(src_excel, target_excel)
        print(f"✅ 成功建立今日查詢工作簿：{os.path.basename(target_excel)}")
    
    app = xw.App(visible=False)
    try:
        wb = app.books.open(target_excel)
        staff_names = get_staff_names(wb)
        print(f"👥 已載入 {len(staff_names)} 位教職員名單作比對基礎")
        
        pdfs = glob.glob(os.path.join(pdf_dir, "*.pdf"))
        if not pdfs:
            print("⚠️ 找不到待處理的 PDF 檔案。")
            return
            
        print(f"\\n📂 找到 {len(pdfs)} 個待處理 PDF 檔案：")
        all_query_data = []
        for pdf in pdfs:
            print(f"  - {os.path.basename(pdf)}")
            records = await process_pdf_ai(pdf, staff_names)
            all_query_data.extend(records)
            
        print(f"\\n📊 統計：共從 {len(pdfs)} 個 PDF 中提取出 {len(all_query_data)} 筆查詢時段")
        
        if all_query_data:
            print("\\n✍️ 正在將資料寫入 Excel...")
            ws_query = wb.sheets["查詢介面"]
            
            last_row = ws_query.range("A" + str(ws_query.cells.last_cell.row)).end("up").row
            if last_row > 1:
                ws_query.range(f"A2:D{last_row}").clear_contents()
                
            write_data = []
            for r in all_query_data:
                write_data.append([r['name'], r['date_roc'], r['start'], r['end']])
                
            ws_query.range("A2").value = write_data
            wb.save()
            print(f"🎉 成功寫入 {len(all_query_data)} 筆資料到：{os.path.basename(target_excel)}")
            
        print("\\n============================================================")
        print("  🎉 AI 解析任務已完成！")
        print("============================================================")
    finally:
        wb.close()
        app.quit()
        import subprocess
        subprocess.run("taskkill /f /im excel.exe", shell=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        
    input("\\n請按 Enter 鍵結束並關閉視窗...")

if __name__ == "__main__":
    asyncio.run(main())
