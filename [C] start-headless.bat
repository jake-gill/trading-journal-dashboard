@echo off
REM Trading Journal Live - watchdog loop.
REM Keeps the local dashboard server alive. If python exits, the loop waits
REM 5 seconds and relaunches it. Runs hidden through [C] start-hidden.vbs.
REM
REM For visible-console debugging, use [C] start-trading-journal-dashboard.bat.

cd /d "%~dp0"

:loop
python "[C] journal_server.py" >> "[C] server-out.log" 2>> "[C] server-err.log"
echo [%date% %time%] dashboard exited with code %ERRORLEVEL% - restarting in 5s... >> "[C] server-out.log"
timeout /t 5 /nobreak >nul
goto loop
