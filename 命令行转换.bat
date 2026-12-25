@echo off
chcp 65001 >nul
setlocal
rem Drag one or many .pdf files onto this .bat to convert them in place.
rem Default: best-effort style-preserving conversion, no options needed.
rem Run converter.py --help for basics, --advanced-help for tuning flags.
set "PY=D:\Software\miniconda3\envs\cdga\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" "%~dp0converter.py" %*
echo.
echo Done. Press any key to close.
pause >nul
endlocal
