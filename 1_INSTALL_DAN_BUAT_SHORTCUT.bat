@echo off
title INSTALLER RAPOR SMP AFGO - WINDOWS
color 1F
echo ============================================================
echo        INSTALASI APLIKASI DESKTOP RAPOR SMP AFGO
echo ============================================================
echo.

cd /d "%~dp0"

python --version >nul 2>&1
if errorlevel 1 (
    echo [PERINGATAN] Python belum terpasang di laptop Windows ini!
    echo Silakan download dan install Python 3.10+ dari https://www.python.org/downloads/
    echo PENTING: Centang opsi "Add Python to PATH" saat instalasi Python.
    pause
    exit /b 1
)

echo [1/3] Menyiapkan lingkungan aplikasi (Virtual Environment)...
if not exist "venv" (
    python -m venv venv
)

echo [2/3] Menginstal seluruh komponen aplikasi (Flask, ReportLab, OpenPyXL, Word)...
call venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt

echo [3/3] Membuat Shortcut Desktop & Start Menu Windows...
powershell -ExecutionPolicy Bypass -Command ^
  "$ws = New-Object -ComObject WScript.Shell; ^
   $desk = [Environment]::GetFolderPath('Desktop'); ^
   $sc = $ws.CreateShortcut($desk + '\RAPOR SMP AFGO.lnk'); ^
   $sc.TargetPath = '%~dp0JALANKAN_RAPOR_SMP_AFGO.bat'; ^
   $sc.WorkingDirectory = '%~dp0'; ^
   $sc.IconLocation = '%~dp0icon_afgo.ico'; ^
   $sc.WindowStyle = 7; ^
   $sc.Save(); ^
   $startMenu = [Environment]::GetFolderPath('Programs'); ^
   $sc2 = $ws.CreateShortcut($startMenu + '\RAPOR SMP AFGO.lnk'); ^
   $sc2.TargetPath = '%~dp0JALANKAN_RAPOR_SMP_AFGO.bat'; ^
   $sc2.WorkingDirectory = '%~dp0'; ^
   $sc2.IconLocation = '%~dp0icon_afgo.ico'; ^
   $sc2.WindowStyle = 7; ^
   $sc2.Save();"

echo.
echo ============================================================
echo   INSTALASI SELESAI! Shortcut "RAPOR SMP AFGO" sudah dibuat
echo   di Desktop dan Start Menu Windows Anda.
echo ============================================================
echo.
start "" "%~dp0JALANKAN_RAPOR_SMP_AFGO.bat"
exit
