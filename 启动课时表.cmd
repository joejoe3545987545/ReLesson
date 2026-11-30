@echo off
setlocal
set "PY=%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
if not exist "%PY%" (
  echo Python runtime not found: %PY%
  echo Install Python 3.10+ with openpyxl, or edit PY above.
  pause
  exit /b 1
)
"%PY%" "%~dp0lesson.py" serve --open
if errorlevel 1 pause
