@echo off
chcp 65001 >nul
setlocal
rem Debug launcher: shows console output and Python tracebacks.
call "%~dp0find_python.bat"
if not defined PY (
  echo [ERROR] No Python with PyMuPDF and python-docx found.
  echo Put your python.exe path into python_path.txt next to this file,
  echo or install them: pip install pymupdf python-docx
  pause
  exit /b 1
)
"%PY%" "%~dp0app.py"
echo.
echo [exit code %errorlevel%]
pause >nul
endlocal
