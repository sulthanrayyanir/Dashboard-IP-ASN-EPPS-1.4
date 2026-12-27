@echo off
setlocal

cd /d "%~dp0"

powershell -NoProfile -ExecutionPolicy Bypass -Command "$Desktop=[Environment]::GetFolderPath('Desktop'); $ShortcutPath=Join-Path $Desktop 'Dashboard IP ASN Kemenkes.lnk'; $Target=(Resolve-Path '.\Jalankan Dashboard IP ASN.bat').Path; $Shell=New-Object -ComObject WScript.Shell; $Shortcut=$Shell.CreateShortcut($ShortcutPath); $Shortcut.TargetPath=$Target; $Shortcut.WorkingDirectory=(Get-Location).Path; $Shortcut.IconLocation='%SystemRoot%\System32\shell32.dll,13'; $Shortcut.Save(); Write-Host 'Shortcut dibuat di Desktop:' $ShortcutPath"

echo.
pause
