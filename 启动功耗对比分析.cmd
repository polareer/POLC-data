@echo off
cd /d "%~dp0"
set "APP=%~dp0power_analysis_app.py"
set "PYTHONW="
for %%P in (pythonw.exe) do set "PYTHONW=%%~$PATH:P"

if not defined PYTHONW (
  echo [ERROR] pythonw.exe was not found in PATH.
  pause
  exit /b 1
)

if not exist "%APP%" (
  echo [ERROR] Application file was not found: %APP%
  pause
  exit /b 1
)

start "Power analysis" "%PYTHONW%" "%APP%"
