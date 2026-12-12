\
    @echo off
    setlocal
    title BUILD EXE - RAPOR SMP AFGO
    cd /d "%~dp0"

    echo ============================================================
    echo        BUILD RAPOR SMP AFGO - WINDOWS
    echo ============================================================

    where py >nul 2>&1
    if errorlevel 1 (
        echo Python Launcher (py) tidak ditemukan.
        echo Gunakan workflow GitHub Actions untuk build tanpa memasang Python di PC tujuan.
        pause
        exit /b 1
    )

    if not exist "venv\Scripts\python.exe" py -3 -m venv venv
    call "venv\Scripts\activate.bat"
    python -m pip install --upgrade pip
    if errorlevel 1 goto gagal
    pip install -r requirements.txt
    if errorlevel 1 goto gagal

    echo.
    echo Membuat EXE mandiri...
    pyinstaller --noconfirm --clean --onefile --windowed ^
      --name "RAPOR_SMP_AFGO" ^
      --icon "icon_afgo.ico" ^
      --add-data "templates;templates" ^
      --collect-all reportlab ^
      app.py
    if errorlevel 1 goto gagal

    echo.
    echo BERHASIL: dist\RAPOR_SMP_AFGO.exe
    echo EXE ini sudah membawa runtime Python dan library aplikasi.
    echo Salin juga folder Template_Impor_Excel jika diperlukan.
    pause
    exit /b 0

    :gagal
    echo.
    echo BUILD GAGAL. Periksa pesan error di atas.
    pause
    exit /b 1
