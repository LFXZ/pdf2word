@echo off
chcp 65001 >nul
setlocal
rem Debug launcher: shows console output and Python tracebacks.
set "PY=D:\Software\miniconda3\envs\cdga\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" "%~dp0app.py"
echo.
echo [exit code %errorlevel%]
pause >nul
endlocal
