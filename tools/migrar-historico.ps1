<#
.SYNOPSIS
    Migra los registros de BomHistoricoOperacion a BomRegistrosForm.

.DESCRIPTION
    Lee data\historico-operacion-export.json (respaldo congelado de la lista
    vieja), lo normaliza y lo inserta en BomRegistrosForm.

    Reglas de la migración:
      - BOMBA      : se toma del campo Estacion viejo, quitando el prefijo de
                     nivel ("B1-5000304" -> "5000304"). Es el codigo de bomba.
      - ESTACION   : se resuelve por BOMBA contra data\estaciones-bombas.json
                     (el CSV de estaciones y bombas).
      - TAJO       : se conserva el tajo HISTORICO, no el del CSV. El registro
                     de octubre ocurrio en CRS/EMBALSE 140 aunque hoy la bomba
                     este en otro tajo.
      - FECHA      : se normaliza de T00:00:00Z a T05:00:00Z (UTC-5) para que
                     SharePoint no muestre el dia anterior.
      - ID_ENVIO   : constante MIG-OCT26 (Forms solo genera numeros, no choca).
      - ID_REGISTRO: MIG-OCT26-<Title viejo>. Idempotente y trazable.

.PARAMETER DryRun
    Muestra la tabla completa de las 375 filas sin escribir nada.

.PARAMETER Lote
    Tamano de lote para la insercion (por defecto 50).

.EXAMPLE
    .\tools\migrar-historico.ps1 -DryRun

.EXAMPLE
    .\tools\migrar-historico.ps1 -Lote 25
#>
[CmdletBinding()]
param(
    [switch]$DryRun,
    [int]$Lote = 50
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------- rutas
$raiz = Split-Path -Parent $PSScriptRoot
if (-not (Test-Path (Join-Path $raiz 'js\config.js'))) { $raiz = (Get-Location).Path }

$rutaExport  = Join-Path $raiz 'data\historico-operacion-export.json'
$rutaEstMapa = Join-Path $raiz 'data\estaciones-bombas.json'
$rutaLog     = Join-Path $raiz 'data\migracion-log.json'

foreach ($p in @($rutaExport, $rutaEstMapa)) {
    if (-not (Test-Path $p)) { throw "No existe el archivo requerido: $p" }
}

$PREFIJO_ENVIO = 'MIG-OCT26'

# ---------------------------------------------------------------- carga
Write-Host ''
Write-Host '=== MIGRACION BomHistoricoOperacion -> BomRegistrosForm ===' -ForegroundColor Cyan
if ($DryRun) { Write-Host 'MODO: DryRun (no se escribe nada)' -ForegroundColor Yellow }
Write-Host ''

$export = Get-Content $rutaExport -Encoding UTF8 -Raw | ConvertFrom-Json
$estMapa = Get-Content $rutaEstMapa -Encoding UTF8 -Raw | ConvertFrom-Json
$items = $export.items

Write-Host ("Registros de origen : {0}" -f $items.Count)
Write-Host ("Estaciones en mapa  : {0}" -f $estMapa.total)

# indice bomba -> estacion
$bombaAEstacion = @{}
foreach ($prop in $estMapa.estaciones.PSObject.Properties) {
    $cod = $prop.Value.bomba
    if ([string]::IsNullOrWhiteSpace($cod)) { continue }
    if (-not $bombaAEstacion.ContainsKey($cod)) {
        $bombaAEstacion[$cod] = $prop.Name
    }
}
Write-Host ("Bombas indexadas    : {0}" -f $bombaAEstacion.Count)
Write-Host ''

# ---------------------------------------------------------------- normalizar
$filas = @()
$avisos = @()
$sinEstacion = 0
$sinBomba = 0

foreach ($it in $items) {

    # --- bomba
    $estVieja = [string]$it.Estacion
    $bomba = $estVieja.Trim()
    if ($bomba -match '^B\d+-') { $bomba = $bomba -replace '^B\d+-', '' }
    $bomba = $bomba.Trim()

    # --- estacion actual
    $estacion = ''
    if (-not [string]::IsNullOrWhiteSpace($bomba) -and $bombaAEstacion.ContainsKey($bomba)) {
        $estacion = $bombaAEstacion[$bomba]
    } else {
        $sinBomba++
    }

    # --- tajo historico
    $tajo = [string]$it.Tajo
    $tajo = $tajo.Trim()
    if ([string]::IsNullOrWhiteSpace($tajo)) {
        $tajo = 'TABACO'          # unico registro sin tajo en el origen
        $avisos += ("{0}: sin tajo en origen, se asigna TABACO" -f $it.Title)
    }

    # --- fecha normalizada a 05:00Z
    $fecha = [string]$it.Fecha
    if ($fecha -match '^(\d{4}-\d{2}-\d{2})') {
        $fecha = $matches[1] + 'T05:00:00Z'
    }

    # --- horas
    $hOp = 0; $hSb = 0; $hDn = 0
    if ($null -ne $it.HorasOperacion) { $hOp = [int]$it.HorasOperacion }
    if ($null -ne $it.HorasStandby)   { $hSb = [int]$it.HorasStandby }
    if ($null -ne $it.HorasDown)      { $hDn = [int]$it.HorasDown }

    # --- codigos (solo si estan entre las 8 opciones validas)
    $codigosValidos = @('0','12','17','21','22','23','24','26')
    $codSb = ''
    if ($null -ne $it.CodigoStandby) {
        $c = ([string]$it.CodigoStandby).Trim()
        if ($codigosValidos -contains $c) { $codSb = $c }
        elseif ($c -ne '') { $avisos += ("{0}: CodigoStandby '{1}' no valido, se omite" -f $it.Title, $c) }
    }
    $codDn = ''
    if ($null -ne $it.CodigoDown) {
        $c = ([string]$it.CodigoDown).Trim()
        if ($codigosValidos -contains $c) { $codDn = $c }
        elseif ($c -ne '') { $avisos += ("{0}: CodigoDown '{1}' no valido, se omite" -f $it.Title, $c) }
    }

    # --- observaciones: comentario viejo + nota si la bomba esta en taller hoy
    $obs = [string]$it.Comentario
    $obs = $obs.Trim()
    $enTaller = $false
    if (-not [string]::IsNullOrWhiteSpace($estacion)) {
        $info = $estMapa.estaciones.$estacion
        if ($info -and ($info.ubicacion -eq 'TALLER' -or $info.ubicacion -eq 'BODEGA')) {
            $enTaller = $true
        }
    }
    if ($enTaller) {
        $nota = "[MIGRADO] Bomba hoy en TALLER (" + $estacion + ")"
        if ($obs -eq '') { $obs = $nota } else { $obs = $obs + ' - ' + $nota }
    }

    # --- identificadores
    $titleViejo = [string]$it.Title
    if ([string]::IsNullOrWhiteSpace($titleViejo)) { $titleViejo = 'ID' + $it.ID }
    $idRegistro = $PREFIJO_ENVIO + '-' + $titleViejo

    $fila = [ordered]@{
        origenID     = $it.ID
        origenTitle  = $titleViejo
        ID_ENVIO     = $PREFIJO_ENVIO
        ID_REGISTRO  = $idRegistro
        FECHA        = $fecha
        TAJO         = $tajo
        ESTACION     = $estacion
        BOMBA        = $bomba
        ESTADO       = [string]$it.EstadoActual
        H_OPERACION  = $hOp
        H_STANDBY    = $hSb
        H_DOWN       = $hDn
        COD_STANDBY  = $codSb
        COD_DOWN     = $codDn
        RESPONSABLE  = [string]$it.Responsable
        OBSERVACIONES= $obs
        bombaEnTaller= $enTaller
        estacionOk   = ($estacion -ne '')
    }
    $filas += $fila
}

# ---------------------------------------------------------------- resumen
$totalFilas   = $filas.Count
$okEstacion   = ($filas | Where-Object { $_.estacionOk }).Count
$nokEstacion  = ($filas | Where-Object { -not $_.estacionOk }).Count
$talleres     = ($filas | Where-Object { $_.bombaEnTaller }).Count
$idsDuplicados = ($filas | Group-Object { $_.ID_REGISTRO } | Where-Object { $_.Count -gt 1 })

Write-Host '--- RESUMEN DE NORMALIZACION ---' -ForegroundColor Cyan
Write-Host ("Filas a migrar         : {0}" -f $totalFilas)
Write-Host ("Con estacion resuelta  : {0}" -f $okEstacion)
Write-Host ("Sin estacion (bomba ?) : {0}" -f $nokEstacion) -ForegroundColor $(if ($nokEstacion -gt 0) { 'Yellow' } else { 'Gray' })
Write-Host ("Bomba hoy en taller    : {0}" -f $talleres) -ForegroundColor Yellow
Write-Host ("ID_REGISTRO duplicados : {0}" -f $idsDuplicados.Count) -ForegroundColor $(if ($idsDuplicados.Count -gt 0) { 'Red' } else { 'Gray' })
if ($idsDuplicados.Count -gt 0) {
    foreach ($d in $idsDuplicados) { Write-Host ("   ! " + $d.Name + " x" + $d.Count) -ForegroundColor Red }
}
Write-Host ''

$porTajo = $filas | Group-Object { $_.TAJO } | Sort-Object Count -Descending
Write-Host '--- POR TAJO (historico) ---' -ForegroundColor Cyan
foreach ($g in $porTajo) { Write-Host ("  {0,-14} {1,4}" -f $g.Name, $g.Count) }
Write-Host ''

$porEstado = $filas | Group-Object { $_.ESTADO } | Sort-Object Count -Descending
Write-Host '--- POR ESTADO ---' -ForegroundColor Cyan
foreach ($g in $porEstado) { Write-Host ("  {0,-14} {1,4}" -f $g.Name, $g.Count) }
Write-Host ''

if ($avisos.Count -gt 0) {
    Write-Host ("--- AVISOS ({0}) ---" -f $avisos.Count) -ForegroundColor Yellow
    $avisos | Select-Object -First 30 | ForEach-Object { Write-Host ("  " + $_) -ForegroundColor Yellow }
    if ($avisos.Count -gt 30) { Write-Host ("  ... y {0} mas" -f ($avisos.Count - 30)) -ForegroundColor Yellow }
    Write-Host ''
}

# ---------------------------------------------------------------- dry run
if ($DryRun) {
    Write-Host '--- PRIMERAS 30 FILAS ---' -ForegroundColor Cyan
    $i = 0
    foreach ($f in $filas) {
        if ($i -ge 30) { break }
        Write-Host ("{0,-22} {1} {2,-13} {3,-8} {4,-11} {5,-10} {6}" -f `
            $f.ID_REGISTRO, $f.FECHA.Substring(0,10), $f.TAJO, $f.ESTACION, $f.BOMBA, $f.ESTADO, $f.COD_STANDBY)
        $i++
    }
    Write-Host ''
    Write-Host ("DryRun completado. Se insertarian {0} filas en BomRegistrosForm." -f $totalFilas) -ForegroundColor Yellow
    Write-Host 'Para ejecutar de verdad, omita -DryRun.' -ForegroundColor Yellow
    return
}

# ---------------------------------------------------------------- ejecucion
Write-Host '--- EJECUCION REAL ---' -ForegroundColor Red
Write-Host 'Esta accion escribe en SharePoint. Confirme con SI.' -ForegroundColor Red
$confirm = Read-Host 'Escriba SI para continuar'
if ($confirm -ne 'SI') { Write-Host 'Cancelado.' -ForegroundColor Yellow; return }

Write-Host ''
Write-Host 'La insercion se hace desde el navegador (REST + digest).' -ForegroundColor Cyan
Write-Host 'Use la consola de la pagina de SharePoint con el contenido de:' -ForegroundColor Cyan
Write-Host ('   data\migracion-payload.json') -ForegroundColor White
Write-Host ''
Write-Host 'Generando payload...' -ForegroundColor Cyan

$payload = @()
foreach ($f in $filas) {
    $o = [ordered]@{}
    $o['ID_ENVIO']      = $f.ID_ENVIO
    $o['ID_REGISTRO']   = $f.ID_REGISTRO
    $o['RESPONSABLE']   = $f.RESPONSABLE
    $o['FECHA_CAPTUTA'] = $f.FECHA
    $o['TAJO']          = $f.TAJO
    $o['ESTACION']      = $f.ESTACION
    $o['BOMBA']         = $f.BOMBA
    $o['ESTADO']        = $f.ESTADO
    $o['HORAS_OPERACION'] = [string]$f.H_OPERACION
    $o['HORAS_STANDBY']   = [string]$f.H_STANDBY
    $o['HORAS_DOWN']      = [string]$f.H_DOWN
    $o['CAMBIO_BOMBA']    = 'No'
    $o['OBSERVACIONES']   = $f.OBSERVACIONES
    if ($f.COD_STANDBY -ne '') { $o['COD_STANDBY'] = $f.COD_STANDBY }
    if ($f.COD_DOWN -ne '')    { $o['COD_DOWN'] = $f.COD_DOWN }
    $payload += $o
}

$rutaPayload = Join-Path $raiz 'data\migracion-payload.json'
$json = $payload | ConvertTo-Json -Depth 4
$json | Out-File -FilePath $rutaPayload -Encoding utf8 -Force
Write-Host ("Payload escrito: {0} ({1} bytes)" -f $rutaPayload, $json.Length) -ForegroundColor Green
Write-Host ''

# log de lo normalizado (para auditoria y para poder revertir)
$log = [ordered]@{
    generado = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    prefijo  = $PREFIJO_ENVIO
    total    = $totalFilas
    filas    = $filas
}
$logJson = $log | ConvertTo-Json -Depth 6
$logJson | Out-File -FilePath $rutaLog -Encoding utf8 -Force
Write-Host ("Log escrito: {0}" -f $rutaLog) -ForegroundColor Green
Write-Host ''
Write-Host 'Siguiente paso: ejecutar la insercion desde la consola del navegador.' -ForegroundColor Cyan
