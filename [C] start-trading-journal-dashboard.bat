@echo off
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$health='http://127.0.0.1:8765/api/health'; try { Invoke-RestMethod -Uri $health -TimeoutSec 1 | Out-Null } catch { $launcher = Join-Path (Get-Location) '[C] start-hidden.vbs'; Start-Process -FilePath 'wscript.exe' -ArgumentList ([char]34 + $launcher + [char]34) -WindowStyle Hidden; Start-Sleep -Milliseconds 900 }; Start-Process 'http://127.0.0.1:8765/'"
