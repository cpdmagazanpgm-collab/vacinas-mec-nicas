@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title Preparar Central de Etiquetas FarmaLider
echo Preparando Encanta Cliente e Vacinas na mesma janela...
echo.

if not exist "%LOCALAPPDATA%\EncantaCliente\Python313\python.exe" goto procurar_python
"%LOCALAPPDATA%\EncantaCliente\Python313\python.exe" -c "import sys,venv,tkinter; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 goto usar_python_encanta
:procurar_python
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 goto usar_launcher
python -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 goto usar_python
echo Nao foi encontrado Python 3.10 ou mais recente.
echo Instale o Python pelo site oficial abaixo.
echo No instalador, marque Add python.exe to PATH e mantenha Tcl/Tk habilitado.
echo.
echo https://www.python.org/downloads/windows/
echo.
echo Depois execute este arquivo novamente.
pause
exit /b 1

:usar_python_encanta
"%LOCALAPPDATA%\EncantaCliente\Python313\python.exe" -m venv ".venv"
goto conferir_ambiente

:usar_launcher
py -3 -m venv ".venv"
goto conferir_ambiente

:usar_python
python -m venv ".venv"

:conferir_ambiente
if not exist ".venv\Scripts\python.exe" goto falha
".venv\Scripts\python.exe" -m pip install -r "%~dp0requirements.txt"
if errorlevel 1 goto falha
".venv\Scripts\python.exe" -c "import tkinter,xlrd,openpyxl; from PIL import Image,ImageFont,ImageTk; print('Dependencias verificadas.')"
if errorlevel 1 goto falha
echo.
echo Preparacao concluida. Abra o arquivo ABRIR.bat.
echo A impressora Zebra deve estar instalada no Windows ou acessivel pela rede.
pause
exit /b 0

:falha
echo.
echo A preparacao nao foi concluida. Confira a mensagem acima.
echo A instalacao das dependencias precisa de internet.
echo Se faltar tkinter, reinstale o Python com Tcl/Tk habilitado.
pause
exit /b 1
