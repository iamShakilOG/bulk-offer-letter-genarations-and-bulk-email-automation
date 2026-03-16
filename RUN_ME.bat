@echo off
setlocal
echo Starting contract automation...
set "PY=python"
if exist "..\\.venv\\Scripts\\python.exe" set "PY=..\\.venv\\Scripts\\python.exe"
echo Using Python: %PY%
%PY% src\\run.py
if errorlevel 1 (
  echo.
  echo The automation finished with errors. Please check the logs folder.
) else (
  echo.
  echo The automation finished. Please check the logs folder.
)
pause
