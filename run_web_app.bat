@echo off
setlocal
cd /d "%~dp0"

if exist "%~dp0.venv\Scripts\python.exe" (
    set "APP_PYTHON=%~dp0.venv\Scripts\python.exe"
) else (
    set "APP_PYTHON=python"
)

"%APP_PYTHON%" -c "import fastapi,uvicorn,multipart,jinja2,openpyxl,selenium,pythoncom" >nul 2>nul
if errorlevel 1 (
    echo Installing or updating application dependencies...
    "%APP_PYTHON%" -m pip install -r "%~dp0requirements.txt"
    if errorlevel 1 goto :error
)

"%APP_PYTHON%" -m uvicorn app.main:app --host 0.0.0.0 --port 7000 --workers 1
goto :end

:error
echo.
echo Could not prepare the application. Review the error above, then run this Batch again.
pause
exit /b 1

:end
pause
