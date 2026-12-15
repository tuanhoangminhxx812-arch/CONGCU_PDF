@echo off
chcp 65001 >nul
title Cong cu Xu ly PDF & Van ban (100%% Offline)
cd /d "%~dp0"

echo ==============================================================
echo   CONG CU XU LY PDF ^& VAN BAN - CHE DO 100%% OFFLINE
echo   Du lieu chi xu ly cuc bo tren may tinh cua ban (localhost)
echo ==============================================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [!] Chua tim thay moi truong ao .venv. Dang tu dong khoi tao...
    python -m venv .venv
    if errorlevel 1 (
        echo [LOI] Khong tim thay Python tren may tinh. Vui long cai dat Python 3.10+.
        pause
        exit /b 1
    )
    echo [*] Dang cai dat cac thu vien can thiet tu requirements.txt...
    ".venv\Scripts\pip.exe" install -r requirements.txt
    if errorlevel 1 (
        echo [LOI] Cai dat thu vien that bai.
        pause
        exit /b 1
    )
)

echo [*] Dang khoi dong ung dung tai: http://127.0.0.1:8501
echo [*] Giu cua so nay mo trong khi su dung. Nhan Ctrl+C hoac dong cua so de tat app.
echo.

".venv\Scripts\python.exe" -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501 --server.headless false --browser.gatherUsageStats false

pause
