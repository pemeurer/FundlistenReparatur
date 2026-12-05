@echo off
rem Fundlisten-Reparatur starten (Windows) – Doppelklick genügt.
rem Alternativ ohne Python: die fertige Fundlisten-Reparatur.exe von GitHub (Releases) verwenden.
setlocal
cd /d "%~dp0"
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY (
  echo Python 3 wurde nicht gefunden.
  echo Bitte von https://www.python.org/downloads/ installieren ^(Haken bei "Add python.exe to PATH"^)
  echo oder die fertige Fundlisten-Reparatur.exe verwenden.
  pause
  exit /b 1
)
%PY% -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
  echo Einmalig wird das benoetigte Paket "openpyxl" installiert ...
  %PY% -m pip install --user openpyxl
  if errorlevel 1 ( pause & exit /b 1 )
)
for /f "delims=" %%i in ('%PY% -c "import sys,os;print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))"') do set "PYW=%%i"
if exist "%PYW%" (
  start "" "%PYW%" "Fundlisten-Reparatur.pyw" %*
) else (
  %PY% "Fundlisten-Reparatur.pyw" %*
)
