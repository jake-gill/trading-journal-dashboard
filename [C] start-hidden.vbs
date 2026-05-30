' Trading Journal Live - invisible launcher.
' Runs [C] start-headless.bat with no console window.
' Used by the Task Scheduler ONLOGON job registered by [C] install-dashboard-startup.bat.
'
' To stop the dashboard manually:
'   1. Task Manager -> kill python.exe and any cmd.exe running start-headless.bat
'   2. (optional) schtasks /Delete /TN "DayTrading-Journal-Dashboard" /F

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh  = CreateObject("WScript.Shell")
batPath = fso.GetParentFolderName(WScript.ScriptFullName) & "\[C] start-headless.bat"
sh.Run """" & batPath & """", 0, False
