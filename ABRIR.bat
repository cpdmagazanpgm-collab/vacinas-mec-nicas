@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title FarmaLider - Central de etiquetas
if not exist ".venv\Scripts\python.exe" goto instalar
".venv\Scripts\python.exe" -c "import sys,tkinter,xlrd,openpyxl; from PIL import Image,ImageFont,ImageTk,ImageWin; from importlib.metadata import version; assert sys.version_info >= (3,10); assert (3,1,5) <= tuple(map(int,version('openpyxl').split('.')[:3])) < (4,0,0); assert (10,4) <= tuple(map(int,version('Pillow').split('.')[:2])) < (13,0); assert (2,0,1) <= tuple(map(int,version('xlrd').split('.')[:3])) < (3,0,0)" >nul 2>&1
if not errorlevel 1 goto abrir
:instalar
rem O atalho abre minimizado: reabre em janela visivel para mostrar o andamento.
if /i not "%~1"=="--atalho" goto preparar
start "" /normal cmd /c call "%~f0"
exit /b 0
:preparar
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
if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" goto usar_python_instalado
echo Nao foi encontrado Python 3.10 ou mais recente.
echo Instalando o Python agora. Isso pode levar alguns minutos...
winget install --id Python.Python.3.13 -e --source winget --scope user --accept-package-agreements --accept-source-agreements
if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" goto usar_python_instalado
echo.
echo Nao foi possivel instalar o Python automaticamente.
echo Instale o Python pelo site oficial abaixo.
echo No instalador, marque Add python.exe to PATH e mantenha Tcl/Tk habilitado.
echo.
echo https://www.python.org/downloads/windows/
start "" "https://www.python.org/downloads/windows/"
echo.
echo Depois execute este arquivo novamente.
pause
exit /b 1

:usar_python_instalado
"%LOCALAPPDATA%\Programs\Python\Python313\python.exe" -m venv --clear ".venv"
goto conferir_ambiente

:usar_python_encanta
"%LOCALAPPDATA%\EncantaCliente\Python313\python.exe" -m venv --clear ".venv"
goto conferir_ambiente

:usar_launcher
py -3 -m venv --clear ".venv"
goto conferir_ambiente

:usar_python
python -m venv --clear ".venv"

:conferir_ambiente
if not exist ".venv\Scripts\python.exe" goto falha
".venv\Scripts\python.exe" -m pip install -r "%~dp0requirements.txt"
if errorlevel 1 goto falha
".venv\Scripts\python.exe" -c "import sys,tkinter,xlrd,openpyxl; from PIL import Image,ImageFont,ImageTk,ImageWin; from importlib.metadata import version; assert sys.version_info >= (3,10); assert (3,1,5) <= tuple(map(int,version('openpyxl').split('.')[:3])) < (4,0,0); assert (10,4) <= tuple(map(int,version('Pillow').split('.')[:2])) < (13,0); assert (2,0,1) <= tuple(map(int,version('xlrd').split('.')[:3])) < (3,0,0); print('Python, Tcl/Tk e dependencias verificadas.')"
if errorlevel 1 goto falha
echo.
echo Preparacao concluida.
echo A impressora Zebra deve estar instalada no Windows ou acessivel pela rede.
:abrir
rem Cria o atalho na primeira abertura, ou de novo se a pasta mudar de lugar.
set "ATALHO_PASTA="
if exist ".venv\atalho.txt" set /p ATALHO_PASTA=<".venv\atalho.txt"
if /i "%ATALHO_PASTA%"=="%CD%" goto iniciar
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $p=(Get-Location).Path; $ws=New-Object -ComObject WScript.Shell; $l=$ws.CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Central de Etiquetas.lnk'); $l.TargetPath=$p+'\ABRIR.bat'; $l.Arguments='--atalho'; $l.WorkingDirectory=$p; $l.WindowStyle=7; $l.IconLocation=$p+'\assets\icone_central.ico'; $l.Description='FarmaLIDER - Central de etiquetas'; $l.Save()" >nul 2>&1
if errorlevel 1 goto iniciar
>".venv\atalho.txt" cd
:iniciar
rem pythonw abre a Central como aplicativo, sem janela preta de console.
if not exist ".venv\Scripts\pythonw.exe" goto console
start "" ".venv\Scripts\pythonw.exe" "%~dp0central_etiquetas.py"
exit /b 0
:console
".venv\Scripts\python.exe" "%~dp0central_etiquetas.py"
if errorlevel 1 pause
exit /b 0

:falha
echo.
echo A preparacao nao foi concluida. Confira a mensagem acima.
echo A instalacao das dependencias precisa de internet.
echo Se faltar tkinter, reinstale o Python com Tcl/Tk habilitado.
pause
exit /b 1
