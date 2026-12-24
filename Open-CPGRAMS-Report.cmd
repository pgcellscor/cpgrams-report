@echo off
setlocal
cd /d  %~dp0
set PORT=8000
echo Starting SCoR CPGRAMS Report...
echo.
where py >nul 2>nul
if %errorlevel%==0 (
  start  http://localhost:%PORT%/
 py -m http.server %PORT%
 goto :eof
)
where python >nul 2>nul
if %errorlevel%==0 (
 start  http://localhost:%PORT%/
  python -m http.server %PORT%
  goto :eof
)
echo Python not found. Opening index.html directly (may have limited online sheet fetch).
start  %~dp0index.html
pause
