@echo off
cd /d "%~dp0"

echo Restarting Trading Journal Live...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$port=8765; $health='http://127.0.0.1:8765/api/health'; $pids=@(Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue | Select-Object -ExpandProperty OwningProcess -Unique); foreach ($processId in $pids) { try { Stop-Process -Id $processId -Force } catch {} }; Start-Sleep -Seconds 6; try { Invoke-RestMethod -Uri $health -TimeoutSec 1 | Out-Null } catch { $launcher=Join-Path (Get-Location) '[C] start-hidden.vbs'; Start-Process -FilePath 'wscript.exe' -ArgumentList ([char]34 + $launcher + [char]34) -WindowStyle Hidden; Start-Sleep -Milliseconds 900 }; Start-Process 'http://127.0.0.1:8765/'"

echo Done.
