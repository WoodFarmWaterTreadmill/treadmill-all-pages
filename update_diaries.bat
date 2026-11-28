@echo off
setlocal
if "%~1"=="" (
  echo Drag your latest .xlsx workbook onto this file.
  echo.
  pause
  exit /b 1
)
py -m pip install -r "%~dp0requirements.txt"
py "%~dp0update_diaries.py" "%~1"
echo.
pause
