@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".env" (
    copy ".env.example" ".env" >nul
    echo.
    echo .env created. Fill in VK_GROUP_TOKEN, VK_GROUP_ID and PROXYAPI_KEY.
    echo Notepad will open now. Save the file and run start_bot.bat again.
    echo.
    notepad ".env"
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment...
    python -m venv .venv
    if errorlevel 1 goto error
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    if errorlevel 1 goto error
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 goto error
)

".venv\Scripts\python.exe" bot.py --check
if errorlevel 1 goto error

".venv\Scripts\python.exe" bot.py
pause
exit /b 0

:error
echo.
echo Error. See the message above.
pause
exit /b 1
