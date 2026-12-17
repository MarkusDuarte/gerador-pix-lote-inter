@echo off
REM Abre o app em processo proprio, SEM console e SEM ficar preso ao terminal
REM que o iniciou. Se o terminal for fechado, a janela do app continua aberta.

cd /d "%~dp0"

start "" pythonw "%~dp0app_pix.py"
if errorlevel 1 (
  echo pythonw nao encontrado; tentando python...
  start "" python "%~dp0app_pix.py"
)
