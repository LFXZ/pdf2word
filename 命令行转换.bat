@echo off
chcp 65001 >nul
setlocal
rem Drag one or many .pdf files onto this .bat to convert them in place.
rem Default: best-effort style-preserving conversion, no options needed.
rem Run converter.py --help for basics, --advanced-help for tuning flags.
call "%~dp0find_python.bat"
if not defined PY (
  echo [ERROR] No Python with PyMuPDF and python-docx found.
  echo Put your python.exe path into python_path.txt next to this file,
  echo or install them: pip install pymupdf python-docx
  pause
  exit /b 1
)
"%PY%" "%~dp0converter.py" %*
echo.
echo Done. Press any key to close.
pause >nul
endlocal
