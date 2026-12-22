@echo off
rem Mail Export launcher: removes the "downloaded from the internet" mark from the
rem downloaded file, then starts MailExport.exe. This avoids the Windows SmartScreen warning.
cd /d "%~dp0"
if not exist "%~dp0MailExport.exe" (
    echo MailExport.exe was not found. Please extract the zip file to a folder first.
    pause
    exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath '%~dp0MailExport.exe' -ErrorAction SilentlyContinue" >nul 2>nul
start "" "%~dp0MailExport.exe" %*
