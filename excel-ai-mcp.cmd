@echo off
setlocal enabledelayedexpansion

:loop
set "line="
set /p "line="
if not defined line exit /b

set "tmpfile=%TEMP%\mcp_req_%RANDOM%.json"
echo !line! > "%tmpfile%"

powershell -NoProfile -Command "$r=Invoke-RestMethod -Uri http://localhost:52000/mcp -Method Post -Body (Get-Content '%tmpfile%' -Raw) -ContentType 'application/json' -TimeoutSec 10; Write-Host ($r | ConvertTo-Json -Compress -Depth 10)"
del "%tmpfile%" 2>nul

goto loop
