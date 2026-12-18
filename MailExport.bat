@echo off
cd /d "%~dp0"
where pyw >nul 2>nul
if %errorlevel%==0 (
    start "" pyw -3 "%~dp0mbox_filter_gui.py" %*
    exit /b
)
where pythonw >nul 2>nul
if %errorlevel%==0 (
    start "" pythonw "%~dp0mbox_filter_gui.py" %*
    exit /b
)
where py >nul 2>nul
if %errorlevel%==0 (
    py -3 "%~dp0mbox_filter_gui.py" %*
    exit /b
)
python "%~dp0mbox_filter_gui.py" %*
