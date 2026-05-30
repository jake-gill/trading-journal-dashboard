@echo off
REM One-time install (run as administrator): register a Windows Task Scheduler
REM job that launches Trading Journal Live automatically every time you log in.
REM The server runs hidden via [C] start-hidden.vbs and auto-restarts on crash
REM via [C] start-headless.bat. Uses WakeToRun + StartWhenAvailable so a
REM missed/asleep logon still fires.
REM
REM Re-run this file to recreate the task.
REM To remove:           schtasks /Delete /TN "DayTrading-Journal-Dashboard" /F
REM To trigger manually: schtasks /Run    /TN "DayTrading-Journal-Dashboard"
REM To check status:     schtasks /Query  /TN "DayTrading-Journal-Dashboard" /V /FO LIST

set TASK_NAME=DayTrading-Journal-Dashboard
set RUN_VBS=%~dp0[C] start-hidden.vbs

echo Registering task "%TASK_NAME%" to run on every logon (with WakeToRun)...

powershell -NoProfile -Command "$action = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('\"' + '%RUN_VBS%' + '\"'); $trigger = New-ScheduledTaskTrigger -AtLogOn; $settings = New-ScheduledTaskSettingsSet -WakeToRun -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 0); Register-ScheduledTask -TaskName '%TASK_NAME%' -Action $action -Trigger $trigger -Settings $settings -Force | Out-Null"

if %ERRORLEVEL% NEQ 0 (
  echo.
  echo Failed to register task. If you see "Access is denied", right-click this
  echo .bat and choose "Run as administrator".
  pause
  exit /b %ERRORLEVEL%
)

echo.
echo Done. Dashboard will auto-start at next logon via the scheduled task.
echo.
echo To start it RIGHT NOW without rebooting:
echo   schtasks /Run /TN "%TASK_NAME%"
echo Then open: http://127.0.0.1:8765/
echo.
pause
