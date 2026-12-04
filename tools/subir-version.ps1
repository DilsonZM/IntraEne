# Sube el ?v= de todas las paginas a la version indicada.
# Uso: powershell -File tools\subir-version.ps1 -Version 9.2
param(
    [Parameter(Mandatory = $true)][string]$Version
)

$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

# ---------------------------------------------------------------
#  QUE PAGINAS SE TOCAN
#  Solo las 11 paginas de la aplicacion: Inicio.aspx en la raiz y
#  pages\*.aspx. Antes se recorria el arbol completo con -Recurse y se
#  actualizaban tambien copias que no forman parte de la aplicacion
#  (una carpeta EN\ con un duplicado del proyecto, snapshots\, etc.).
#  Eso reescribia archivos ajenos en cada publicacion sin avisar.
#  Si algun dia se anade una pagina, hay que registrarla aqui.
# ---------------------------------------------------------------
function Get-PaginasApp {
    $lista = @()
    if (Test-Path "Inicio.aspx") { $lista += Get-Item "Inicio.aspx" }
    if (Test-Path "pages") {
        $lista += Get-ChildItem "pages" -Filter "*.aspx" -File
    }
    return $lista
}

Write-Host ""
Write-Host ("SUBIENDO VERSION A ?v=" + $Version)
Write-Host "=============================================================="

$tocados = 0
foreach ($p in (Get-PaginasApp)) {
    $c = Get-Content $p.FullName -Raw -Encoding UTF8
    $antes = $c

    # Colapsa duplicados primero (por si quedo ?v=?v=).
    while ($c -match '\?v=\?v=') { $c = $c -replace '\?v=\?v=', '?v=' }

    # Sustituye cualquier version por la nueva.
    $c = $c -replace '\?v=[0-9]+(?:\.[0-9]+)*', ('?v=' + $Version)

    if ($c -ne $antes) {
        Set-Content -Path $p.FullName -Value $c -Encoding UTF8 -NoNewline
        $tocados = $tocados + 1
    }
}

Write-Host (" Paginas actualizadas: " + $tocados)
Write-Host "================================================================"
Write-Host ""

# ---------------------------------------------------------------
#  ASSETS PWA: manifiesto, iconos y service worker.
#  `?v=` solo tiene sentido donde se enlaza un archivo (el .aspx), pero los
#  assets se sirven como binarios y su versionado real lo hace la carpeta de
#  OneDrive. Aqui se deja constancia de que existen y se avisa si falta
#  alguno: un apple-touch-icon ausente hace que iOS instale un marcador sin
#  logo, y un manifiesto ausente rompe la instalacion como app.
# ---------------------------------------------------------------
$assetsPwa = @(
    "pages\manifest-registro-diario.json",
    "pages\sw-registro-diario.js",
    "img\apple-touch-icon.png",
    "img\pwa-192.png",
    "img\pwa-512.png",
    "img\pwa-maskable-192.png",
    "img\pwa-maskable-512.png"
)
$faltantes = @()
foreach ($a in $assetsPwa) {
    if (-not (Test-Path $a)) { $faltantes += $a }
}
if ($faltantes.Count -gt 0) {
    Write-Host ("  FALTAN ASSETS PWA: " + ($faltantes -join ", ")) -ForegroundColor Red
}
else {
    Write-Host (" Assets PWA presentes: " + $assetsPwa.Count)
}
Write-Host "================================================================"
Write-Host ""

# Verificacion
# Se comprueba que TODOS los ?v= de cada pagina usen la version nueva y que no
# queden duplicados (?v=?v=). No se exige que exista app.js: la vista de
# registro diario no lo carga y antes eso se reportaba como problema falso.
$ok = 0
$mal = 0
$esperado = '?v=' + $Version
foreach ($p in (Get-PaginasApp)) {
    $c = Get-Content $p.FullName -Raw -Encoding UTF8
    $versiones = @([regex]::Matches($c, '\?v=([0-9]+(?:\.[0-9]+)*)') |
        ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
    $dup = ([regex]::Matches($c, '\?v=\?v=')).Count
    $todasBien = ($versiones.Count -eq 1) -and ((@($versiones)[0]) -eq $Version) -and ($dup -eq 0)
    if ($todasBien) { $ok = $ok + 1 }
    else {
        $mal = $mal + 1
        Write-Host ("  MAL: " + $p.Name + "  versiones: " + ($versiones -join ", ")) -ForegroundColor Red
    }
}
Write-Host (" Verificadas OK: " + $ok + "   con problemas: " + $mal)
