@echo off
rem Sets PY (and PYW when available) to a Python that can import fitz + docx.
rem Order: python_path.txt (local override) > python/pythonw on PATH > py -3.
set "PY="
set "PYW="
if exist "%~dp0python_path.txt" (
  for /f "usebackq delims=" %%i in ("%~dp0python_path.txt") do call :try "%%i"
)
if not defined PY (
  for /f "delims=" %%i in ('where python 2^>nul') do call :try "%%i"
)
if not defined PY (
  for /f "delims=" %%i in ('where pythonw 2^>nul') do call :try "%%i"
)
if not defined PY (
  for /f "delims=" %%i in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do call :try "%%i"
)
goto :eof

:try
if defined PY goto :eof
if not exist "%~1" goto :eof
"%~1" -c "import fitz, docx" >nul 2>nul
if errorlevel 1 goto :eof
set "PY=%~1"
for %%d in ("%~dp1pythonw.exe") do if exist "%%~fd" set "PYW=%%~fd"
goto :eof
