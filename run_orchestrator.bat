@echo off
cd /d "C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA"

if not exist "logs" mkdir "logs"

set LOGFILE=logs/out_%DATE:~-4%%DATE:~3,2%%DATE:~0,2%_%TIME:~0,2%%TIME:~3,2%%TIME:~6,2%.log
set LOGFILE=%LOGFILE: =0%

echo ----- START %DATE% %TIME% ----- >> "%LOGFILE%"
"C:\Users\Dell 6540\AppData\Local\Programs\Python\Python312\python.exe" "Scraping_Master.py" >> "%LOGFILE%" 2>&1
echo ----- EXIT %DATE% %TIME% code=%ERRORLEVEL% ----- >> "%LOGFILE%"
exit /b %ERRORLEVEL%
