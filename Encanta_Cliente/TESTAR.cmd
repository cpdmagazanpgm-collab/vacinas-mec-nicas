@echo off
setlocal
cd /d "%~dp0"
if not exist "..\.venv\Scripts\python.exe" (
    echo Abra ABRIR.bat na pasta principal para preparar a central.
    pause
    exit /b 1
)
"..\.venv\Scripts\python.exe" -m unittest discover -s testes -v
pause
