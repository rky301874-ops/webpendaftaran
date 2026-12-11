@echo off
setlocal
cd /d "%~dp0"
echo ==========================================
echo   METRONICS - SISTEM PENDAFTARAN LOKAL
echo ==========================================
if not exist ".env" (
  copy ".env.example" ".env" >nul
  echo File .env dibuat. Silakan cek APP_SECRET_KEY dan ADMIN_PASSWORD.
  echo Buka .env dengan Notepad, ubah nilainya, lalu jalankan ulang.
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" (
  echo Membuat virtual environment...
  py -3 -m venv .venv
  if errorlevel 1 python -m venv .venv
)
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
pip install -r requirements.txt
echo.
echo Pastikan MySQL di XAMPP sudah START.
python app.py
pause
