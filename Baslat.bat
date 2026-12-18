@echo off
rem Mail Export baslatici: indirilen dosyanin "internetten geldi" isaretini kaldirir,
rem ardindan MailExport.exe'yi baslatir. Boylece Windows SmartScreen uyarisi cikmaz.
cd /d "%~dp0"
if not exist "%~dp0MailExport.exe" (
    echo MailExport.exe bulunamadi. Zip dosyasini once bir klasore cikarin.
    pause
    exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath '%~dp0MailExport.exe' -ErrorAction SilentlyContinue" >nul 2>nul
start "" "%~dp0MailExport.exe" %*
