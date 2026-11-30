@echo off
chcp 65001 >nul
echo ====================================================
echo   #請假查詢 封裝程式碼為 Windows 獨立應用程式 (.exe)
echo ====================================================

echo 1. 檢查並安裝必要的 Python 套件 (pyinstaller)
pip install pyinstaller winsdk pypdfium2 openpyxl pywin32

echo 2. 開始打包 leave_query_workflow.py (這會花費幾分鐘)...
rem 清除舊的 build 和 dist 資料夾
if exist "build" rd /s /q "build"
if exist "dist\LeaveQueryApp" rd /s /q "dist\LeaveQueryApp"

rem 使用 PyInstaller 打包
pyinstaller --noconfirm --onedir --console --name "啟動請假查詢" "scratch\leave_query_workflow.py"

echo 3. 準備發布資料夾結構 (LeaveQueryApp)
mkdir "dist\LeaveQueryApp"
move "dist\啟動請假查詢\*" "dist\LeaveQueryApp\"
rd /s /q "dist\啟動請假查詢"
rd /s /q "build"
del "啟動請假查詢.spec"

echo 4. 複製相依檔案與資料夾
copy /y "差假大批查詢工具.xlsm" "dist\LeaveQueryApp\"
mkdir "dist\LeaveQueryApp\002-待作業檔案"

echo ====================================================
echo   封裝完成！
echo   請前往 dist\LeaveQueryApp 目錄查看結果。
echo ====================================================
