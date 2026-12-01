@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ========================================================
echo   Iniciando Gemini Agente IA en Microsoft Excel...
echo ========================================================
echo.
call npx office-addin-dev-certs install
call npm run start:excel
pause
