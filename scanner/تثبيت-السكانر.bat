@echo off
title Scanner setup - Archive program (one time only)
cd /d "%~dp0"
echo.
echo  ===== Scanner program setup =====
echo.

rem 1) Python
set "PY="
py -3 -c "import sys" >nul 2>nul && set "PY=py -3"
if not defined PY (
  python -c "import sys" >nul 2>nul && set "PY=python"
)
if not defined PY (
  echo  Python is not installed.
  echo  Windows 7 : install Python 3.8.10  and tick "Add Python 3.8 to PATH"
  echo  Windows 10: install Python from python.org and tick "Add python.exe to PATH"
  echo.
  pause
  exit /b
)

rem 2) Libraries: first from the "packages" folder (no internet needed)
%PY% -c "import PIL, win32com.client" >nul 2>nul
if errorlevel 1 (
  echo  Installing libraries from the packages folder...
  %PY% -m pip install --no-index --find-links "%~dp0packages" pywin32 pillow
  %PY% -c "import PIL, win32com.client" >nul 2>nul
)
rem    ...if that did not work: from the internet (works behind company firewalls too)
if errorlevel 1 (
  echo  Installing libraries from the internet...
  %PY% -m pip install --trusted-host pypi.org --trusted-host files.pythonhosted.org -r requirements.txt
  %PY% -c "import PIL, win32com.client" >nul 2>nul
)
if errorlevel 1 (
  echo.
  echo  ERROR: could not install the libraries. Please take a photo of this window.
  echo.
  pause
  exit /b
)

rem 3) Start the scanner program in the background
set "PYW="
for /f "usebackq delims=" %%i in (`%PY% -c "import sys,os;print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))"`) do set "PYW=%%i"
if not exist "%PYW%" (
  echo  ERROR: pythonw.exe not found. Please take a photo of this window.
  pause
  exit /b
)
start "" "%PYW%" "%~dp0scanner_agent.py" --install
echo.
echo  ===== DONE =====
echo  The scanner program now runs in the background,
echo  and starts by itself every time the computer starts.
echo  This window will close by itself.
timeout /t 6 /nobreak >nul
exit
