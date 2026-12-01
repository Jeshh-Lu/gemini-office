@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ===============================================================
echo   Asistente para subir tu complemento Gemini a GitHub
echo ===============================================================
echo.
echo 1. Entra a https://github.com/new y crea un repositorio PUBLICO vacio
echo    (por ejemplo llamado: gemini-office). No marques README ni .gitignore.
echo.
set /p REPO_URL="2. Pega aqui el enlace HTTPS del repositorio (ej. https://github.com/usuario/gemini-office.git): "

if "%REPO_URL%"=="" (
  echo No ingresaste ninguna URL. Intenta de nuevo.
  pause
  exit /b 1
)

echo.
echo Conectando y subiendo archivos a GitHub...
git branch -M main
git remote remove origin >nul 2>&1
git remote add origin "%REPO_URL%"
git push -u origin main

if %ERRORLEVEL% EQU 0 (
  echo.
  echo ===============================================================
  echo   ¡Listo! Tu proyecto ya se subio a GitHub correctamente.
  echo   Ahora ve a tu repositorio en GitHub:
  echo   Settings ^> Pages ^> Source ^> elige "GitHub Actions".
  echo ===============================================================
) else (
  echo.
  echo Hubo un detalle al subir. Verifica que la URL sea correcta y hayas iniciado sesion en la ventana de GitHub.
)
pause
