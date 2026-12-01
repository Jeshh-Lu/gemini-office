@echo off
cd /d "%~dp0"
echo ===============================================================
echo   Asistente para subir tu complemento Gemini a GitHub
echo ===============================================================
echo.
echo 1. Entra a https://github.com/new y crea un repositorio PUBLICO vacio
echo    Ejemplo de nombre: gemini-office (sin README ni .gitignore).
echo.
set /p REPO_URL="2. Pega aqui el enlace HTTPS del repositorio y presiona Enter: "
if "%REPO_URL%"=="" (
  echo No ingresaste ninguna URL.
  pause
  exit /b 1
)
echo.
echo Conectando y subiendo archivos a GitHub...
git branch -M main
git remote remove origin >nul 2>&1
git remote add origin "%REPO_URL%"
git push -u origin main
echo.
if %ERRORLEVEL% EQU 0 (
  echo ===============================================================
  echo   LISTO: Tu proyecto ya se subio a GitHub correctamente.
  echo   Ahora en GitHub ve a Settings - Pages - Source: GitHub Actions
  echo ===============================================================
) else (
  echo Hubo un error al subir. Revisa la URL e inicia sesion si GitHub lo pide.
)
pause
