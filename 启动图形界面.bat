@echo off
chcp 65001 >nul
setlocal
call "%~dp0find_python.bat"
if not defined PY (
  echo [ERROR] No Python with PyMuPDF and python-docx found.
  echo Put your python.exe path into python_path.txt next to this file,
  echo or install them: pip install pymupdf python-docx
  pause
  exit /b 1
)
if defined PYW (
  start "" "%PYW%" "%~dp0app.py"
) else (
  start "" "%PY%" "%~dp0app.py"
)
endlocal
