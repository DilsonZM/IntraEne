<#
============================================================
 SNAPSHOTS LOCALES — copias de seguridad sin Git (Windows)
------------------------------------------------------------
 Crea copias .zip fechadas de la intranet, conserva las ultimas N
 y puede vigilar cambios para copiar automaticamente.

 NO es codigo de la aplicacion: es tooling de desarrollo.
 No requiere npm, build, ni instalar nada: usa PowerShell 5.1
 (incluido en Windows 10/11) y .NET del sistema.

 USO (desde la carpeta del proyecto):
   .\tools\snapshots.ps1 snap                 copia del codigo (rapida)
   .\tools\snapshots.ps1 snap -Completo       copia completa (lib + img)
   .\tools\snapshots.ps1 snap -Nota "texto"   copia con nota
   .\tools\snapshots.ps1 list                 lista las copias
   .\tools\snapshots.ps1 restore -Nombre X    restaura en _restore-X\
   .\tools\snapshots.ps1 prune -Keep 20       conserva solo las N recientes
   .\tools\snapshots.ps1 watch                vigila y copia automatico

 Si PowerShell esta bloqueado por politica, usa los .bat de la misma
 carpeta (incluyen -ExecutionPolicy Bypass) o el tar de Windows.
============================================================
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateSet('snap', 'list', 'restore', 'prune', 'watch', 'help')]
    [string]$Action = 'help',

    [string]$Nota = '',
    [switch]$Completo,
    [int]$Keep = 20,
    [string]$Nombre = '',
    [int]$Segundos = 5,
    [string]$Version = ''
)

$ErrorActionPreference = 'Stop'

$Root    = Split-Path -Parent $PSScriptRoot
$SnapDir = Join-Path $Root 'snapshots'

# Nunca entran en una copia (se comparan contra el PRIMER nivel de la ruta)
$ExcluirBase = @('snapshots', '.git', 'node_modules', '.vscode', 'tmp_snap', '_tmp-kmz')
# Archivos temporales o respaldos que tampoco deben entrar
$ExcluirArchivos = @('desktop.ini', 'Thumbs.db', '.DS_Store')
$ExcluirPatrones = @('*.zip', 'tmp_*.json')
# El modo rapido omite lo vendorizado y las imagenes (no cambian con el codigo)
$ExcluirCodigo = @('lib', 'img')
# Extensiones del modo "codigo"
$ExtensionesCodigo = @('*.html', '*.css', '*.js', '*.json', '*.geojson', '*.md', '*.txt')

function AsegurarCarpeta { if (-not (Test-Path $SnapDir)) { New-Item -ItemType Directory -Path $SnapDir | Out-Null } }

# Un archivo entra en la copia solo si no es temporal, no es un respaldo previo
# y no vive bajo una carpeta excluida.
function EsIncluible {
    param($Archivo)
    if (-not $Archivo) { return $false }
    if ($ExcluirArchivos -contains $Archivo.Name) { return $false }
    foreach ($pat in $ExcluirPatrones) {
        if ($Archivo.Name -like $pat) { return $false }
    }
    return $true
}

function EsRestauracion($ruta) { return ($ruta -match '[\\/]_restore-[^\\/]*[\\/]') }

# Separador de rutas del sistema (Windows '\', Linux/macOS '/')
$Sep = [System.IO.Path]::DirectorySeparatorChar

# Archivos del modo codigo, como objetos FileInfo
function ObtenerArchivosCodigo {
    $items = @()
    foreach ($ext in $ExtensionesCodigo) {
        $items += Get-ChildItem -Path $Root -Filter $ext -File -Recurse -ErrorAction SilentlyContinue |
            Where-Object {
                $rel = $_.FullName.Substring($Root.Length).TrimStart($Sep)
                $partes = $rel.Split($Sep)
                if ($partes.Count -lt 2) { return $true }
                $carpeta = $partes[0]
                if (($ExcluirBase + $ExcluirCodigo) -contains $carpeta) { return $false }
                if (EsRestauracion $_.FullName) { return $false }
                return (EsIncluible $_)
            }
    }
    return $items | Sort-Object FullName -Unique
}

function EscribirManifiesto {
    param([string]$RutaZip, [string]$Modo, [int]$Cantidad)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $manifiesto = @(
        'Intranet Gerencia de Activos Electricos'
        "Copia: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
        "Modo: $Modo"
        "Archivos: $Cantidad"
        $(if ($Nota) { "Nota: $Nota" } else { $null })
    ) | Where-Object { $_ -ne $null }
    # OJO: el parametro no puede llamarse $Zip; PowerShell no distingue
    # mayusculas y el tipo [string] convertiria el objeto ZipArchive a texto.
    $archivoZip = [System.IO.Compression.ZipFile]::Open($RutaZip, 'Update')
    try {
        $entrada = $archivoZip.CreateEntry('_SNAPSHOT.txt', [System.IO.Compression.CompressionLevel]::Optimal)
        $stream = $entrada.Open()
        $writer = [System.IO.StreamWriter]::new($stream)
        $writer.WriteLine(($manifiesto -join "`r`n"))
        $writer.Dispose()
    } finally { $archivoZip.Dispose() }
}

function Invoke-Snap {
    AsegurarCarpeta
    $sufijo = ''
    if ($Nota) {
        $limpio = ($Nota -replace '[^a-zA-Z0-9\-_ ]', '').Trim() -replace '\s+', '-'
        if ($limpio) { $sufijo = "_$($limpio.Substring(0, [Math]::Min(32, $limpio.Length)))" }
    }
    # La version va en el nombre para saber que estado del sitio representa.
    if ($Version) {
        $v = ($Version -replace '[^a-zA-Z0-9\.\-_]', '').Trim()
        if ($v) { $sufijo = "_$v$sufijo" }
    }
    $destino = Join-Path $SnapDir ("energia_{0}{1}.zip" -f (Get-Date -Format 'yyyyMMdd-HHmmss'), $sufijo)
    if (Test-Path $destino) { $destino = $destino -replace '\.zip$', "_$([guid]::NewGuid().ToString('N').Substring(0,4)).zip" }

    # Se comprime desde una carpeta temporal para controlar exactamente que entra
    # (Compress-Archive no permite excluir por patron).
    $stage = Join-Path ([System.IO.Path]::GetTempPath()) ("snap_" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $stage | Out-Null

    try {
        $archivos = if ($Completo) {
            Get-ChildItem -Path $Root -Recurse -File -ErrorAction SilentlyContinue |
                Where-Object {
                    $rel = $_.FullName.Substring($Root.Length).TrimStart($Sep)
                    $carpeta = $rel.Split($Sep)[0]
                    ($ExcluirBase -notcontains $carpeta) -and -not (EsRestauracion $_.FullName) -and (EsIncluible $_)
                }
        } else {
            ObtenerArchivosCodigo
        }

        if (-not $archivos -or @($archivos).Count -eq 0) { throw 'No se encontraron archivos para copiar.' }

        foreach ($archivo in $archivos) {
            $rel = $archivo.FullName.Substring($Root.Length).TrimStart($Sep)
            $destinoArchivo = Join-Path $stage $rel
            $carpetaDestino = Split-Path -Parent $destinoArchivo
            if (-not (Test-Path $carpetaDestino)) { New-Item -ItemType Directory -Path $carpetaDestino -Force | Out-Null }
            Copy-Item -LiteralPath $archivo.FullName -Destination $destinoArchivo -Force
        }

        Add-Type -AssemblyName System.IO.Compression.FileSystem
        if (Test-Path $destino) { Remove-Item $destino -Force }
        [System.IO.Compression.ZipFile]::CreateFromDirectory($stage, $destino, [System.IO.Compression.CompressionLevel]::Optimal, $false)

        $modo = if ($Completo) { 'COMPLETA (codigo + lib + img)' } else { 'CODIGO (html/css/js/datos/docs)' }
        EscribirManifiesto -RutaZip $destino -Modo $modo -Cantidad @($archivos).Count

        $kb = [Math]::Round((Get-Item $destino).Length / 1KB)
        Write-Host ("OK  Copia creada: {0}  ({1} archivos, {2} KB)" -f (Join-Path 'snapshots' (Split-Path -Leaf $destino)), @($archivos).Count, $kb) -ForegroundColor Green
        Invoke-Prune -Cantidad $Keep -Silencioso
        return $destino
    } finally {
        if (Test-Path $stage) { Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

function ObtenerCopias {
    if (-not (Test-Path $SnapDir)) { return @() }
    return Get-ChildItem -Path $SnapDir -Filter '*.zip' -File | Sort-Object LastWriteTime -Descending
}

function Invoke-List {
    $copias = @(ObtenerCopias)
    if ($copias.Count -eq 0) { Write-Host 'Todavia no hay copias.'; return }
    Write-Host "Copias en $SnapDir (mas reciente primero):" -ForegroundColor Cyan
    '{0,-4} {1,-18} {2,-9} {3}' -f '#', 'FECHA', 'TAMANO', 'ARCHIVO'
    $i = 0
    foreach ($c in $copias) {
        $i++
        '{0,-4} {1,-18} {2,-9} {3}' -f $i, $c.LastWriteTime.ToString('yyyy-MM-dd HH:mm'), ("{0} KB" -f [Math]::Round($c.Length / 1KB)), $c.Name
    }
    Write-Host ''
    Write-Host ("Total: {0} copias - se conservan las ultimas {1}" -f $i, $Keep)
}

function Invoke-Prune {
    param([int]$Cantidad = 20, [switch]$Silencioso)
    $copias = @(ObtenerCopias)
    if ($copias.Count -le $Cantidad) { return }
    $borrar = $copias | Select-Object -Skip $Cantidad
    foreach ($c in $borrar) {
        Remove-Item -LiteralPath $c.FullName -Force
        if (-not $Silencioso) { Write-Host "Eliminada: $($c.Name)" -ForegroundColor DarkYellow }
    }
    if (-not $Silencioso) { Write-Host ("Depuracion: {0} copias -> {1} conservadas." -f $copias.Count, $Cantidad) }
}

function Invoke-Restore {
    if (-not $Nombre) { Write-Host 'Uso: .\tools\snapshots.ps1 restore -Nombre energia_YYYYMMDD-HHmmss.zip' -ForegroundColor Yellow; return }
    $zip = if (Test-Path $Nombre) { Get-Item $Nombre } else { Join-Path $SnapDir $Nombre }
    if (-not (Test-Path $zip)) { Write-Host "ERROR: no existe $Nombre" -ForegroundColor Red; return }
    $base = [System.IO.Path]::GetFileNameWithoutExtension($zip)
    $destino = Join-Path $Root "_restore-$base"
    if (Test-Path $destino) { Remove-Item $destino -Recurse -Force }
    New-Item -ItemType Directory -Path $destino | Out-Null
    Expand-Archive -LiteralPath $zip -DestinationPath $destino -Force
    Write-Host "OK  Copia restaurada en: $destino" -ForegroundColor Green
    Write-Host '    Revisa el contenido y copia los archivos que necesites sobre el proyecto.'
    Write-Host '    (No se sobrescribe nada automaticamente, para no perder trabajo.)'
}

function ObtenerFirma {
    $archivos = ObtenerArchivosCodigo
    return (($archivos | ForEach-Object { "$($_.FullName)|$($_.Length)|$($_.LastWriteTimeUtc.Ticks)" }) -join "`n")
}

function Invoke-Watch {
    AsegurarCarpeta
    Write-Host "Vigilando cambios cada $Segundos s. Se copia el CODIGO automaticamente." -ForegroundColor Cyan
    Write-Host "Carpeta: $SnapDir   (conserva $Keep)   Ctrl+C para salir."
    $anterior = ObtenerFirma
    while ($true) {
        Start-Sleep -Seconds $Segundos
        $actual = ObtenerFirma
        if ($actual -ne $anterior) {
            Start-Sleep -Seconds 2   # deja terminar de guardar el editor
            $estable = ObtenerFirma
            if ($estable -eq $actual) {
                Write-Host ("[{0}] Cambio detectado -> creando copia" -f (Get-Date -Format 'HH:mm:ss')) -ForegroundColor Yellow
                Invoke-Snap
                $anterior = $estable
            }
        }
    }
}

switch ($Action) {
    'snap'    { Invoke-Snap | Out-Null }
    'list'    { Invoke-List }
    'prune'   { Invoke-Prune -Cantidad $Keep }
    'restore' { Invoke-Restore }
    'watch'   { Invoke-Watch }
    default {
        Get-Content $PSCommandPath | Select-Object -Skip 1 -First 30 | ForEach-Object { $_ -replace '^#\s?', '' }
    }
}
