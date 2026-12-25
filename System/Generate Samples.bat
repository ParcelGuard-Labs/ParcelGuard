@echo off
setlocal
cd /d "%~dp0"
py -3 -c "import sys; assert sys.version_info >= (3,10)" >nul 2>&1
if not errorlevel 1 (
  py -3 bootstrap.py generator %*
  goto finish
)
python -c "import sys; assert sys.version_info >= (3,10)" >nul 2>&1
if errorlevel 1 (
  echo Install Python 3.10 or newer and run this launcher again.
  pause
  exit /b 1
)
python bootstrap.py generator %*
:finish
set result=%errorlevel%
if "%~1"=="" pause
exit /b %result%
