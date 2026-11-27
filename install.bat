@echo off
setlocal
cd /d "%~dp0"
title File Converter installer

rem Prefer the python.org launcher (the Microsoft Store Python cannot add Explorer menus)
where py >nul 2>nul
if %errorlevel%==0 (
    py -3 install.py %*
    goto done
)
python --version >nul 2>nul
if %errorlevel%==0 (
    python install.py %*
    goto done
)

echo Python was not found. Installing Python 3.12 from python.org with winget...
winget install -e --id Python.Python.3.12 --scope user --accept-source-agreements --accept-package-agreements
if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" install.py %*
) else (
    echo Could not install Python automatically. Get it from https://www.python.org/downloads/ and run install.bat again.
)

:done
echo.
pause
