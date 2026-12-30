@echo off
rem CertiSpeed - create .venv and install dependencies
rem Double-click to run. Options: -Recreate  -PythonPath D:\Python\Python312\python.exe  -IndexUrl <mirror>
setlocal
cd /d "%~dp0"

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_env.ps1" %*
set "CODE=%ERRORLEVEL%"

echo.
if not "%CODE%"=="0" (
    echo [FAILED] exit code %CODE% - see the messages above.
) else (
    echo [DONE] run: .venv\Scripts\python.exe main.py
    echo [DONE] build: .venv\Scripts\pyinstaller.exe build.spec --noconfirm
)
echo.
pause
exit /b %CODE%
