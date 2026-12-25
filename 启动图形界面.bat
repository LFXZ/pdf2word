@echo off
chcp 65001 >nul
setlocal
set "PYW=D:\Software\miniconda3\envs\cdga\pythonw.exe"
set "PY=D:\Software\miniconda3\envs\cdga\python.exe"
if exist "%PYW%" (
  start "" "%PYW%" "%~dp0app.py"
) else if exist "%PY%" (
  start "" "%PY%" "%~dp0app.py"
) else (
  echo [ERROR] Python not found. Edit this .bat and set PYW / PY to your python path.
  pause
)
endlocal
