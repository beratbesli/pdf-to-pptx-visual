@echo off
chcp 65001 >nul
cd /d "%~dp0"
"%~dp0.venv\Scripts\python.exe" "%~dp0app.py" %*
if %ERRORLEVEL% neq 0 (
    echo.
    echo Application exited with an error ^(code: %ERRORLEVEL%^).
    pause
)
