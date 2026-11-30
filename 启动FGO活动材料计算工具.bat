@echo off
setlocal
cd /d "%~dp0"
where pythonw >nul 2>nul
if errorlevel 1 (
    echo Python was not found. Please install Python 3.10 or newer.
    pause
    exit /b 1
)
for %%F in ("FGO*.py") do (
    start "" pythonw "%%~fF"
    exit /b 0
)
echo Could not find FGO*.py next to this launcher.
pause
