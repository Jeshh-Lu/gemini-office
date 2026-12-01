param(
  [string]$PagesUrl
)

$ErrorActionPreference = "Stop"
Set-Location -Path (Split-Path -Parent $PSScriptRoot)

Write-Host "===============================================================" -ForegroundColor Cyan
Write-Host "  Instalacion Permanente en Office 365 desde GitHub Pages" -ForegroundColor Cyan
Write-Host "===============================================================" -ForegroundColor Cyan
Write-Host ""

if ([string]::IsNullOrWhiteSpace($PagesUrl)) {
  $PagesUrl = Read-Host "Pega la URL de tu GitHub Pages (ej. https://tu-usuario.github.io/gemini-office)"
}

$PagesUrl = $PagesUrl.Trim().TrimEnd("/")
if (-not $PagesUrl.StartsWith("https://")) {
  Write-Host "Error: La URL debe comenzar con https://" -ForegroundColor Red
  Read-Host "Presiona Enter para salir"
  exit 1
}

# 1. Generar manifest.prod.xml apuntando a GitHub Pages
node scripts/create-prod-manifest.mjs $PagesUrl

# 2. Crear carpeta local para el catalogo de Office
$CatalogDir = "C:\ComplementosOffice"
if (-not (Test-Path $CatalogDir)) {
  New-Item -ItemType Directory -Path $CatalogDir -Force | Out-Null
}
Copy-Item -Path "manifest.prod.xml" -Destination (Join-Path $CatalogDir "gemini-office-manifest.xml") -Force

# 3. Compartir la carpeta en red local (solicita permiso de Administrador solo para crear el recurso compartido)
$ShareName = "ComplementosOffice"
$CurrentUser = "$env:USERDOMAIN\$env:USERNAME"
$NetworkPath = "\\$env:COMPUTERNAME\$ShareName"

Write-Host ""
Write-Host "Configurando carpeta compartida local $NetworkPath ..." -ForegroundColor Yellow

$ShareCmd = "net share $ShareName /delete >nul 2>&1 & net share $ShareName=`"$CatalogDir`" /GRANT:`"$env:USERNAME,FULL`""
Start-Process -FilePath "cmd.exe" -ArgumentList "/c $ShareCmd" -Verb RunAs -Wait

Set-Clipboard -Value $NetworkPath

Write-Host ""
Write-Host "===============================================================" -ForegroundColor Green
Write-Host "  ¡Carpeta de catalogo lista y copiada a tu portapapeles!" -ForegroundColor Green
Write-Host "  Ruta copiada (Ctrl+V): $NetworkPath" -ForegroundColor Green
Write-Host "===============================================================" -ForegroundColor Green
Write-Host ""
Write-Host "Ultimo paso dentro de Excel (solo se hace una vez y sirve para Excel, Word y PowerPoint):"
Write-Host "  1. Abre Excel -> Archivo -> Opciones -> Centro de confianza"
Write-Host "  2. Haz clic en 'Configuracion del Centro de confianza...' -> 'Catalogos de complementos de confianza'"
Write-Host "  3. En 'Direccion URL del catalogo' presiona Ctrl+V ($NetworkPath) y haz clic en 'Agregar catalogo'"
Write-Host "  4. Marca la casilla 'Mostrar en el menu', haz clic en Aceptar y reinicia Office."
Write-Host "  5. Ve a Insertar -> Mis complementos -> Carpeta compartida -> selecciona 'Gemini Agente IA' -> Agregar."
Write-Host ""
Read-Host "Presiona Enter para finalizar"
