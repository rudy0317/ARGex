@echo off
cd /d "%~dp0"

if not exist ".venv\Scripts\activate.bat" (
    where python >nul 2>nul
    if errorlevel 1 (
        echo [ERROR] Python belum terinstall. Install Python 3.12+ dari https://www.python.org/downloads/
        echo         Centang "Add python.exe to PATH" saat install, lalu jalankan file ini lagi.
        pause
        exit /b 1
    )

    echo [SETUP] Membuat virtual environment...
    python -m venv .venv
    if errorlevel 1 goto :fail
)

call ".venv\Scripts\activate.bat"
if errorlevel 1 goto :fail

if not exist ".venv\.deps_ok" (
    echo [SETUP] Menginstall library dari requirements.txt, tunggu sebentar...
    python -m pip install --upgrade pip
    python -m pip install -r requirements.txt
    if errorlevel 1 goto :fail
    echo ok> ".venv\.deps_ok"
)

echo.
echo [READY] Virtual environment (.venv) sudah aktif.
echo         Lokasi project / app.py : %CD%\app.py
echo         Jalankan aplikasi dengan : streamlit run app.py
echo.
cmd /k
goto :eof

:fail
echo [ERROR] Setup gagal. Cek koneksi internet atau environment Python lalu jalankan lagi.
pause
exit /b 1
