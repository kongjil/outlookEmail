@echo off
setlocal
cd /d "%~dp0"

set "NEED_KEY=0"
if not exist "secret_key.txt" (
    set "NEED_KEY=1"
) else (
    for %%A in ("secret_key.txt") do if %%~zA==0 set "NEED_KEY=1"
)

if "%NEED_KEY%"=="1" (
    python -c "import secrets; print(secrets.token_hex(32))" > "secret_key.txt.tmp"
    if errorlevel 1 (
        if exist "secret_key.txt.tmp" del /f /q "secret_key.txt.tmp"
        echo Failed to generate SECRET_KEY. Please ensure Python 3 is installed.
        exit /b 1
    )
    for %%A in ("secret_key.txt.tmp") do if %%~zA==0 (
        del /f /q "secret_key.txt.tmp"
        echo Generated SECRET_KEY is empty.
        exit /b 1
    )
    move /y "secret_key.txt.tmp" "secret_key.txt" >nul
)

REM Read SECRET_KEY
set /p SECRET_KEY=<"secret_key.txt"
if "%SECRET_KEY%"=="" (
    echo SECRET_KEY in secret_key.txt is empty.
    exit /b 1
)

REM Start application
python web_outlook_app.py
