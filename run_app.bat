@echo off
chcp 65001 > nul
echo ===================================================
echo   MLPR Monthly Report System (Google Sheets -> PPTX)
echo ===================================================
echo.
if not exist ".venv" (
    echo [1/2] กำลังสร้าง Virtual Environment...
    python -m venv .venv
)
call .venv\Scripts\activate.bat
echo [2/2] กำลังตรวจสอบ/ติดตั้งไลบรารี...
pip install -q -r requirements.txt
echo.
echo กำลังเปิดหน้าเว็บระบบ MLPR Slide System...
streamlit run app.py
pause
