@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=python"
where py >nul 2>nul && set "PY=py -3"
%PY% --version >nul 2>nul
if errorlevel 1 (
  echo Python nao encontrado. Instale o Python 3.9 ou superior e tente de novo.
  pause
  exit /b 1
)
%PY% -c "import openpyxl, pypdf" 2>nul
if errorlevel 1 (
  echo Instalando bibliotecas, so na primeira vez...
  %PY% -m pip install --user --no-index --find-links bibliotecas openpyxl pypdf || %PY% -m pip install --user openpyxl pypdf
)
%PY% iniciar.py
pause
