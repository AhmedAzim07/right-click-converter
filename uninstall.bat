@echo off
cd /d "%~dp0"
where py >nul 2>nul && (py -3 install.py --uninstall %*) || (python install.py --uninstall %*)
echo.
pause
