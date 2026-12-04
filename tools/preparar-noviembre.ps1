# ============================================================
#  Genera el payload REST para subir NOVIEMBRE a BomRegistrosForm
#  ------------------------------------------------------------
#  NO escribe en SharePoint: solo produce el JSON por lotes.
#  La escritura la hace tools\subir-noviembre.ps1 via REST.
#
#  Reglas decididas con el usuario (2026-11-24):
#   - ESTACION vacio en las bombas sin codigo ESTA.
#   - "SUM 831" -> "TAJO 831".
#   - Duplicados exactos (misma bomba+tajo+fecha): se sube UNO.
#   - ID_REGISTRO -> MIG-NOV26-REG-####
#   - Octubre se conserva; noviembre entra como datos nuevos.
#
#  Uso:
#     powershell -ExecutionPolicy Bypass -File tools\preparar-noviembre.ps1
# ============================================================

param(
    [string]$Origen = "data\noviembre-preview.json",
    [string]$Carpeta = "data\noviembre-payload",
    # Que hacer con 5000318, que el Excel reporta en LA PUENTE y en TABACO:
    #   "LA PUENTE" | "TABACO" | "ambos"
    [string]$Tajo5000318 = "LA PUENTE",
    [int]$Lote = 250
)

$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz
if (!(Test-Path $Origen)) { throw "No existe: $Origen" }

function EscaparJson([string]$texto) {
    if ($null -eq $texto) { return "" }
    $t = $texto -replace '\\', '\\' -replace '"', '\"' -replace "`r", '' -replace "`n", '\n' -replace "`t", '\t'
    # Caracteres de control que rompen el JSON
    $t = $t -replace "`b", '' -replace "`f", ''
    return $t
}

# --- Cargar la vista previa -------------------------------------------
$raw = Get-Content $Origen -Raw -Encoding UTF8
$raw = $raw -replace "^\uFEFF", ""
$filas = $raw | ConvertFrom-Json
Write-Host "Filas leidas: $($filas.Count)"

# --- 1. Deduplicar (misma bomba + fecha + tajo) -----------------------
#  El Excel trae 5000309 duplicada en ANNEX (2 filas por dia, casi siempre
#  identicas). Se conserva la PRIMERA aparicion y se registra el descarte.
$vistos = @{}
$desc = @()
$limpias = @()
foreach ($f in $filas) {
    $clave = ([string]$f.BOMBA).Trim() + "|" + ([string]$f.FECHA) + "|" + ([string]$f.Tajo).Trim()
    if ($vistos.ContainsKey($clave)) {
        $desc += ('{"fila":' + $f.fila + ',"BOMBA":"' + (EscaparJson $f.BOMBA) +
                  '","FECHA":"' + (EscaparJson $f.FECHA) + '","Tajo":"' + (EscaparJson $f.Tajo) +
                  '","motivo":"duplicado exacto bomba+fecha+tajo"}')
        continue
    }
    $vistos[$clave] = 1
    $limpias += $f
}
Write-Host "Duplicados exactos descartados: $($desc.Count)"
Write-Host "Filas utiles: $($limpias.Count)"

# --- 2. Normalizar tajo y construir el payload ------------------------
$mapaTajo = @{ "SUM 831" = "TAJO 831" }
$validos = @("ANNEX","LA PUENTE","TABACO","PATILLA","EWP","COMUNEROS","OREGANAL","TAJO CUÑA","TAJO 100","TAJO 831","CRS","EMBALSE 140")

$items = @()
$omitidos318 = 0
$fueraChoice = @{}
$codigosDescartados = @{}
$sinFecha = 0
$n = 0

foreach ($f in $limpias) {
    $tajo = ([string]$f.Tajo).Trim()
    if ($mapaTajo.ContainsKey($tajo)) { $tajo = $mapaTajo[$tajo] }

    # 5000318 viene en dos tajos: se conserva solo el elegido.
    if (([string]$f.BOMBA).Trim() -eq "5000318" -and $Tajo5000318 -ne "ambos") {
        if ($tajo -ne $Tajo5000318) { $omitidos318++; continue }
    }

    if ($validos -notcontains $tajo) {
        if ($null -eq $fueraChoice[$tajo]) { $fueraChoice[$tajo] = 1 } else { $fueraChoice[$tajo] = $fueraChoice[$tajo] + 1 }
    }

    $fecha = [string]$f.FECHA
    if (-not $fecha) { $sinFecha++; continue }

    $n++
    # ID_REGISTRO nuevo: MIG-NOV26-REG-#### (4 digitos, creciente)
    $num = [string]$n
    while ($num.Length -lt 4) { $num = "0" + $num }
    $idReg = "MIG-NOV26-REG-" + $num

    # Horas como TEXTO (la columna es Text en SharePoint). Se conserva el
    # valor tal cual viene del Excel, sin redondear ni corregir sumas.
    $hOp = [string]$f.OPERATIVAS
    $hSb = [string]$f.STANDBY
    $hDn = [string]$f.DOWN
    if ($hOp -eq "") { $hOp = "0" }
    if ($hSb -eq "") { $hSb = "0" }
    if ($hDn -eq "") { $hDn = "0" }

    $codSt = ([string]$f.COD_ST).Trim()
    $codDn = ([string]$f.COD_DOWN).Trim()

    # Solo se envia un codigo ST que exista en el Choice de la lista. El
    # catalogo del Excel y el Choice no son iguales: la hoja 'Codigos ST'
    # define 23,24,25,26,27,28,29,30,31 mientras el Choice tenia
    # 0,12,17,21,22,23,24,26. El 30 (ACCESO) y el 31 (COMBUSTIBLE) se
    # agregaron al Choice el 2026-11-24. El valor 3 de una fila Operativa es
    # un error del reporte (el 3 es 'ENTRADA DE AGUA EN EL ESTATOR', un
    # codigo Down) y se envia vacio para no perder la fila.
    $codigosValidos = @("0","12","17","21","22","23","24","25","26","27","28","29","30","31")
    if ($codSt -and $codigosValidos -notcontains $codSt) {
        $codigosDescartados[$codSt] = $(if ($null -eq $codigosDescartados[$codSt]) { 1 } else { $codigosDescartados[$codSt] + 1 })
        $codSt = ""
    }

    $json = '{"Title":"' + (EscaparJson $idReg) + '"' +
        ',"ID_ENVIO":"MIG-NOV26"' +
        ',"ID_REGISTRO":"' + (EscaparJson $idReg) + '"' +
        ',"TAJO":"' + (EscaparJson $tajo) + '"' +
        ',"ESTACION":"' + (EscaparJson ([string]$f.ESTACION).Trim()) + '"' +
        ',"BOMBA":"' + (EscaparJson ([string]$f.BOMBA).Trim()) + '"' +
        ',"ESTADO":"' + (EscaparJson ([string]$f.ESTADO).Trim()) + '"' +
        ',"HORAS_OPERACION":"' + (EscaparJson $hOp) + '"' +
        ',"HORAS_STANDBY":"' + (EscaparJson $hSb) + '"' +
        ',"HORAS_DOWN":"' + (EscaparJson $hDn) + '"'
    if ($codSt) { $json += ',"COD_STANDBY":"' + (EscaparJson $codSt) + '"' }
    if ($codDn) { $json += ',"COD_DOWN":"' + (EscaparJson $codDn) + '"' }
    $json += ',"FECHA_CAPTUTA":"' + (EscaparJson $fecha) + 'T05:00:00Z"}'

    $items += $json
}

# --- 3. Escribir por lotes --------------------------------------------
if (Test-Path $Carpeta) { Remove-Item $Carpeta -Recurse -Force }
New-Item -ItemType Directory -Path $Carpeta | Out-Null

$lotes = 0
$i = 0
while ($i -lt $items.Count) {
    $fin = $i + $Lote - 1
    if ($fin -ge $items.Count) { $fin = $items.Count - 1 }
    $trozo = $items[$i..$fin]
    $lotes++
    $nombre = "lote-{0:00}.json" -f $lotes
    $cuerpo = '{"metadata":{"type":"SP.ListItem"},"results":[' + ($trozo -join ",") + ']}'
    Set-Content -Path (Join-Path $Carpeta $nombre) -Value $cuerpo -Encoding UTF8 -NoNewline
    $i = $fin + 1
}

# Manifiesto de descartes
Set-Content -Path (Join-Path $Carpeta "_descartados.json") -Value ("[" + ($desc -join ",") + "]") -Encoding UTF8 -NoNewline

Write-Host ""
Write-Host "=================================================="
Write-Host " Itemos a subir      : $($items.Count)"
Write-Host " Lotes               : $lotes (de $Lote)"
Write-Host " Carpeta             : $Carpeta"
Write-Host " Descartados (dup)   : $($desc.Count)"
Write-Host " Omitidos 5000318    : $omitidos318 (se conserva '$Tajo5000318')"
Write-Host " Sin fecha           : $sinFecha"
if ($fueraChoice.Keys.Count -gt 0) {
    Write-Host " TAJO fuera de Choice:"
    foreach ($k in $fueraChoice.Keys) { Write-Host ("   '{0}' x{1}" -f $k, $fueraChoice[$k]) }
}
if ($codigosDescartados.Keys.Count -gt 0) {
    Write-Host " COD_STANDBY descartados (no existen en el Choice):"
    foreach ($k in $codigosDescartados.Keys) { Write-Host ("   codigo '{0}' x{1} -> se envia vacio" -f $k, $codigosDescartados[$k]) }
}
Write-Host "=================================================="
