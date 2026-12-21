@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title Criar atalho da Central de etiquetas
echo Criando o atalho "Central de Etiquetas" na Area de Trabalho...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$p=(Get-Location).Path; $ws=New-Object -ComObject WScript.Shell; $l=$ws.CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Central de Etiquetas.lnk'); $l.TargetPath=$p+'\ABRIR.bat'; $l.WorkingDirectory=$p; $l.WindowStyle=7; $l.IconLocation=$p+'\assets\icone_central.ico'; $l.Description='FarmaLIDER - Central de etiquetas'; $l.Save()"
if errorlevel 1 goto falha
echo.
echo Pronto. Use o icone "Central de Etiquetas" da Area de Trabalho para abrir o aplicativo.
echo Se quiser, clique com o botao direito no icone e escolha Fixar na barra de tarefas.
pause
exit /b 0
:falha
echo.
echo Nao foi possivel criar o atalho. Abra ABRIR.bat diretamente.
pause
exit /b 1
