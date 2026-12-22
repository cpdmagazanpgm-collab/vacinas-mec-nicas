@echo off
setlocal EnableExtensions
call "%~dp0ABRIR.bat" --somente-instalar
exit /b %errorlevel%
