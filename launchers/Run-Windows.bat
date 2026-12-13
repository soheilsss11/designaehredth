@echo off
setlocal
cd /d "%~dp0"
if not exist app.py cd ..
where py >nul 2>&1
if %errorlevel%==0 (set "PY=py -3") else (set "PY=python")
%PY% --version >nul 2>&1
if errorlevel 1 (
  echo Python 3 is not installed. Install Python 3.11 or newer from python.org,
  echo enable Add Python to PATH during installation, and run this file again.
  pause
  exit /b 1
)
if not exist .venv\Scripts\python.exe (
  echo Creating the Python environment...
  %PY% -m venv .venv
  if errorlevel 1 goto error
)
echo Installing dependencies; internet is required...
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 goto error
echo.
echo Opening http://localhost:3000 - keep this window open while using the app.
start "" http://localhost:3000
.venv\Scripts\python.exe app.py
if errorlevel 1 goto error
pause
exit /b 0
:error
echo.
echo Setup or startup failed. Check the error above, then try again.
pause
exit /b 1
