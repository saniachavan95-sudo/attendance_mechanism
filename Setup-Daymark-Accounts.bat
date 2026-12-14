@echo off
setlocal
cd /d "%~dp0"
set "DATA_DIR=%~dp0data"

if not exist "%~dp0runtime\node.exe" (
  echo The portable Node runtime is missing. Re-extract the full ZIP package.
  pause
  exit /b 1
)

"%~dp0runtime\node.exe" "%~dp0scripts\setup-users.bundle.mjs" %*
if errorlevel 1 (
  echo Account setup did not complete.
)
pause
