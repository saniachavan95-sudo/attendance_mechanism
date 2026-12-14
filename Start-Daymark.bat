@echo off
setlocal
cd /d "%~dp0"

if not exist "%~dp0runtime\node.exe" (
  echo The portable Node runtime is missing. Re-extract the full ZIP package.
  pause
  exit /b 1
)

set "NODE_ENV=production"
set "COOKIE_SECURE=false"
set "HOST=0.0.0.0"
set "PORT=3001"
set "DATA_DIR=%~dp0data"
set "DAYMARK_VIEWER=0"
if /I "%~1"=="--hr-viewer" (
  set "HOST=127.0.0.1"
  set "PORT=3002"
  set "DAYMARK_VIEWER=1"
)

"%~dp0runtime\node.exe" -e "fetch('http://127.0.0.1:%PORT%/api/health').then(r=>process.exit(r.ok?0:1)).catch(()=>process.exit(1))" >nul 2>nul
if not errorlevel 1 goto server_ready

start "Daymark Attendance Server" "%~dp0runtime\node.exe" "%~dp0server\server.bundle.mjs"

for /L %%i in (1,1,30) do (
  "%~dp0runtime\node.exe" -e "fetch('http://127.0.0.1:%PORT%/api/health').then(r=>process.exit(r.ok?0:1)).catch(()=>process.exit(1))" >nul 2>nul
  if not errorlevel 1 goto server_ready
  timeout /t 1 /nobreak >nul
)

echo Daymark did not start. Check the Daymark Attendance Server window for an error.
pause
exit /b 1

:server_ready
start "" "http://localhost:%PORT%"
exit /b 0
