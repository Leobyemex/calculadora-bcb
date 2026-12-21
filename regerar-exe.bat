@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo === RECOMPILACAO (formato pasta/onedir) ===
echo.

if not exist calculadora_bcb.py (
    echo ERRO: calculadora_bcb.py nao encontrado nesta pasta!
    pause
    exit /b 1
)

echo --- Versao ---
findstr /c:"APP_VERSION  =" calculadora_bcb.py
set "VER="
for /f "tokens=3" %%a in ('findstr /c:"APP_VERSION  =" calculadora_bcb.py') do set "VER=%%a"
set VER=%VER:"=%
echo.

echo --- Limpando caches e builds antigos ---
if exist __pycache__ rmdir /s /q __pycache__
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist CalculadoraBCB.spec del CalculadoraBCB.spec

echo --- Python usado no build ---
REM Usa o Python 3.14 (mesmo das versoes anteriores) para manter a
REM pasta _internal compativel com quem atualiza pela versao antiga.
set "PY=python"
py -3.14 --version >nul 2>&1 && set "PY=py -3.14"
%PY% --version

echo --- Dependencias ---
%PY% -m pip install --upgrade pip 2>nul
%PY% -m pip install pyinstaller openpyxl reportlab --upgrade
echo.

echo --- Compilando (formato pasta) - 3 a 5 min ---
REM etiqueta de versao gravada na _internal (usada para concluir atualizacoes)
(echo %VER%)> build_version.txt
%PY% -m PyInstaller --onedir --windowed --icon icone.ico --name CalculadoraBCB --noconfirm ^
  --collect-all openpyxl --collect-all reportlab ^
  --add-data "build_version.txt;." ^
  calculadora_bcb.py
if errorlevel 1 (
    echo ERRO na compilacao!
    pause
    exit /b 1
)

if exist build rmdir /s /q build
if exist CalculadoraBCB.spec del CalculadoraBCB.spec

echo.
echo ===== SUCESSO! =====
echo  Pasta do app:  dist\CalculadoraBCB\
echo  (rode o CalculadoraBCB.exe de DENTRO dessa pasta - ele precisa da _internal)
echo.
pause
