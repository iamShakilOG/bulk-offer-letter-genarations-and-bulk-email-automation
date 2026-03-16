@echo off
setlocal
echo Starting contract automation...
python run.py
if errorlevel 1 (
  echo.
  echo The automation finished with errors. Please check the logs folder.
) else (
  echo.
  echo The automation finished. Please check the logs folder.
)
pause
