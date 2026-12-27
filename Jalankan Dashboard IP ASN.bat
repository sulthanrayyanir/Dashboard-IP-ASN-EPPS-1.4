@echo off
setlocal
cd /d "%~dp0"
title Dashboard IP ASN Kemenkes
echo Dashboard IP ASN Kemenkes + Skoring Tes EPPS
echo.
if not exist "epps\lembar.xlsx" goto incomplete
if not exist "report_editor.py" goto incomplete
if not exist "app.py" goto incomplete
set "VENV=.venv-dashboard"
set "PY=%VENV%\Scripts\python.exe"
if exist "%PY%" goto deps
where py >nul 2>nul
if errorlevel 1 goto plain
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3,11) else 1)" >nul 2>nul
if errorlevel 1 goto plain
py -3 -m venv "%VENV%"
if errorlevel 1 goto failed
goto deps
:plain
python -c "import sys; sys.exit(0 if sys.version_info >= (3,11) else 1)" >nul 2>nul
if errorlevel 1 goto needpy
python -m venv "%VENV%"
if errorlevel 1 goto failed
:deps
if not exist "%VENV%\installed.txt" goto install
fc /b "requirements.txt" "%VENV%\installed.txt" >nul 2>nul
if errorlevel 1 goto install
"%PY%" -c "import streamlit,pandas,plotly.express,numpy,openpyxl,docx,xlsxwriter,xlrd" >nul 2>nul
if not errorlevel 1 goto launch
:install
echo Menyiapkan pustaka Python. Sambungkan internet untuk instalasi pertama.
"%PY%" -m pip install --disable-pip-version-check -r requirements.txt
if errorlevel 1 goto failed
copy /y "requirements.txt" "%VENV%\installed.txt" >nul
:launch
echo Biarkan jendela ini terbuka. Untuk berhenti, tekan Ctrl+C.
echo Jika browser belum terbuka, buka http://127.0.0.1:8501
"%PY%" -m streamlit run app.py --server.address=127.0.0.1 --server.port=8501 --browser.serverAddress=127.0.0.1 --server.headless=false --browser.gatherUsageStats=false
if errorlevel 1 goto failed
exit /b 0
:needpy
echo Pasang Python 3.11 atau lebih baru untuk Windows 64-bit.
echo https://www.python.org/downloads/windows/
echo Pilih Add Python to PATH, lalu jalankan lagi berkas ini.
pause
exit /b 1
:incomplete
echo Ekstrak seluruh isi ZIP ke folder biasa sebelum menjalankan dashboard.
pause
exit /b 1
:failed
echo Dashboard belum berhasil dijalankan. Periksa pesan di atas.
echo Cek sambungan internet saat instalasi dan tutup dashboard lain di port 8501.
pause
exit /b 1
