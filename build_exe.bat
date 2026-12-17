@echo off
REM ============================================================================
REM Empacota o app como executavel Windows SEM janela de console (CMD).
REM
REM Modo padrao: --onedir (pasta com o .exe e as DLLs ao lado).
REM   E de proposito. O --onefile se descompacta sozinho num diretorio temporario
REM   a cada execucao, que e exatamente o comportamento de um packer de malware:
REM   e o que mais dispara heuristica de antivirus e SmartScreen. O --onedir
REM   tambem abre bem mais rapido.
REM
REM   build_exe.bat            -> pasta dist\GeradorPixInter\  (recomendado)
REM   build_exe.bat onefile    -> arquivo unico dist\GeradorPixInter.exe
REM ============================================================================

cd /d "%~dp0"

set MODO=--onedir
if /i "%~1"=="onefile" set MODO=--onefile

REM "python -m PyInstaller" em vez de "pyinstaller": o instalador do pip nem
REM sempre poe o script no PATH, mas o modulo esta sempre acessivel.
python -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
  echo PyInstaller nao encontrado. Instale com:
  echo     pip install pyinstaller
  pause
  exit /b 1
)

if not exist icone.ico (
  echo Gerando icone...
  python gerar_icone.py
)

echo Limpando builds anteriores...
if exist build rmdir /s /q build
if exist dist  rmdir /s /q dist
if exist GeradorPixInter.spec del GeradorPixInter.spec

echo Empacotando (%MODO%)...
python -m PyInstaller ^
  %MODO% ^
  --windowed ^
  --noupx ^
  --clean ^
  --noconfirm ^
  --name GeradorPixInter ^
  --icon icone.ico ^
  --version-file versao.txt ^
  --hidden-import openpyxl.cell._writer ^
  --collect-all openpyxl ^
  --collect-submodules openpyxl ^
  --exclude-module matplotlib ^
  --exclude-module scipy ^
  --exclude-module IPython ^
  --exclude-module notebook ^
  --exclude-module pytest ^
  --exclude-module PyQt5 ^
  --exclude-module PySide2 ^
  --exclude-module PIL ^
  --exclude-module lxml ^
  app_pix.py

REM PIL so e usado por gerar_icone.py (build), nunca pelo app; lxml so serviria
REM para ler HTML. Fora os dois, sao ~19 MB a menos. pyarrow NAO pode sair: o
REM pandas 3.x depende dele para ler a planilha.

if errorlevel 1 (
  echo.
  echo FALHOU. Veja as mensagens acima.
  pause
  exit /b 1
)

echo.
if /i "%~1"=="onefile" (
  echo Pronto: dist\GeradorPixInter.exe
) else (
  echo Pronto: dist\GeradorPixInter\GeradorPixInter.exe
  echo Distribua a PASTA inteira, nao so o .exe.
)
echo.
echo Se o SmartScreen avisar na primeira execucao, veja a secao
echo "Aviso do Windows" no README.md.
pause
