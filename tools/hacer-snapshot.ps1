# ============================================================
#  Snapshot del proyecto (zip con fecha en el nombre)
#  Uso: powershell -ExecutionPolicy Bypass -File tools\hacer-snapshot.ps1 [-Etiqueta "texto"]
# ============================================================
param(
    [string]$Etiqueta = "ficha-graficas-ventana-tiempo"
)

$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$stamp = Get-Date -Format "yyyyMMdd-HHmmss"
$nombre = "energia_$stamp-$Etiqueta.zip"
$destino = Join-Path "snapshots" $nombre

if (!(Test-Path "snapshots")) { New-Item -ItemType Directory -Path "snapshots" | Out-Null }

# Se incluye el código y los datos; se excluye la propia carpeta de snapshots.
$incluir = @("*.aspx", "*.md", "pages", "css", "js", "data", "img", "tools", "lib")

Write-Host "Comprimiendo..."
Compress-Archive -Path $incluir -DestinationPath $destino -CompressionLevel Optimal -Force

$f = Get-Item $destino
# NOTA: no se usa [math]::Round porque el entorno corporativo corre en
# ConstrainedLanguage y bloquea la invocación de métodos .NET. La cifra se
# obtiene con una división y el formateo de cadena, que sí están permitidos.
$mb = [string]([int]($f.Length / 1MB)) + " MB"
Write-Host ""
Write-Host "=================================================="
Write-Host (" Snapshot : " + $f.Name)
Write-Host (" Tamano   : " + $mb + " (" + $f.Length + " bytes)")
Write-Host (" Fecha    : " + $f.LastWriteTime)
Write-Host "=================================================="

Write-Host ""
Write-Host "Snapshots disponibles:"
Get-ChildItem "snapshots" -Filter "*.zip" | Sort-Object LastWriteTime -Descending |
    Select-Object -First 6 |
    ForEach-Object { "  " + $_.Name + "  " + [string]([int]($_.Length / 1MB)) + " MB" }
