@echo off
setlocal
cd /d "%~dp0"
title MarkItDown Local

echo ========================================
echo   MarkItDown Local Converter
echo ========================================
echo.

where node >nul 2>nul
if %errorlevel% neq 0 (
  echo Node.js was not found on this computer.
  echo Opening the offline browser converter instead...
  if exist "%~dp0public\standalone.html" (
    start "" "%~dp0public\standalone.html"
    exit /b 0
  )
  echo ERROR: Could not find public\standalone.html.
  pause
  exit /b 1
)

if not exist "%~dp0node_modules" (
  echo Installing dependencies for the first run...
  call npm install
  if %errorlevel% neq 0 (
    echo.
    echo npm install failed. Opening the offline browser converter instead...
    if exist "%~dp0public\standalone.html" start "" "%~dp0public\standalone.html"
    pause
    exit /b 1
  )
)

echo Opening http://localhost:3000 in your browser...
start "" cmd /c "timeout /t 2 /nobreak >nul && start http://localhost:3000"

echo Starting local server. Keep this window open while using the app.
echo Press Ctrl+C to stop.
echo.
node server.js
pause
