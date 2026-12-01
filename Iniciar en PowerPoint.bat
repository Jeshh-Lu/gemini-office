@echo off
cd /d "%~dp0"
echo ========================================================
echo   Iniciando Gemini Agente IA en Microsoft PowerPoint...
echo ========================================================
echo.
call npx office-addin-dev-certs install
call npm run start:powerpoint
pause
