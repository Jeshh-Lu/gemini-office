@echo off
cd /d "%~dp0"
echo Deteniendo servidor y limpiando sesion de desarrollo...
call npm run stop
pause
