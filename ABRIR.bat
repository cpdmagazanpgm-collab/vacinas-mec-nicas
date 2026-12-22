@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title FarmaLider - Central de etiquetas
if not exist ".venv\Scripts\python.exe" goto instalar
".venv\Scripts\python.exe" -c "import sys,tkinter,xlrd,openpyxl; from PIL import Image,ImageFont,ImageTk,ImageWin; from importlib.metadata import version; assert sys.version_info >= (3,10); assert (3,1,5) <= tuple(map(int,version('openpyxl').split('.')[:3])) < (4,0,0); assert (10,4) <= tuple(map(int,version('Pillow').split('.')[:2])) < (13,0); assert (2,0,1) <= tuple(map(int,version('xlrd').split('.')[:3])) < (3,0,0)" >nul 2>&1
if not errorlevel 1 goto abrir
:instalar
call "%~dp0INSTALAR_TUDO.bat" --abrir-ao-finalizar
if errorlevel 1 exit /b 1
:abrir
rem pythonw abre a Central como aplicativo, sem janela preta de console.
if not exist ".venv\Scripts\pythonw.exe" goto console
start "" ".venv\Scripts\pythonw.exe" "%~dp0central_etiquetas.py"
exit /b 0
:console
".venv\Scripts\python.exe" "%~dp0central_etiquetas.py"
if errorlevel 1 pause
