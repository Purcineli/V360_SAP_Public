@echo off
setlocal

set "BASE=%~dp0"
set "PY=%BASE%venv\Scripts\python.exe"
set "SCRIPT=%BASE%main.py"

cd /d "%BASE%" || goto erro

if not exist "%PY%" goto erro
if not exist "%SCRIPT%" goto erro

echo Rodando script...
"%PY%" "%SCRIPT%"

echo.
echo Finalizado com cod %ERRORLEVEL%
pause
exit /b

:erro
echo.
echo ERRO: Verifique se o ambiente virtual esta configurado corretamente.
echo Execute: python -m venv venv  e depois  venv\Scripts\pip install -r requirements.txt
pause
