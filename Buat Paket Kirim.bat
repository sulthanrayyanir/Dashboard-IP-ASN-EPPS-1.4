@echo off
setlocal
cd /d "%~dp0"
set "ZIP_NAME=Dashboard-IP-ASN-Kemenkes.zip"
powershell -NoProfile -Command "$ErrorActionPreference='Stop'; $f=@('app.py','report_editor.py','requirements.txt','Jalankan Dashboard IP ASN.bat','Buat Shortcut Desktop.bat','Buat Paket Kirim.bat','README_KIRIM.txt','README.md','epps','tests'); Compress-Archive -Path $f -DestinationPath '%ZIP_NAME%' -Force"
if errorlevel 1 (
  echo Gagal membuat paket.
  pause
  exit /b 1
)
echo Paket siap: %ZIP_NAME%
echo Riwayat peserta lokal tidak ikut dikirim.
pause
