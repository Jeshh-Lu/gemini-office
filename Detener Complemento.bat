@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Deteniendo servidor y limpiando sesion de desarrollo...
call npm run stop
pause
