# ============================================================
#  Excel -> JSON del historico de operacion de bombas
#  ------------------------------------------------------------
#  Convierte la hoja "Historico" del libro HistoricoBombas.xlsx
#  en data/historico-operacion.json, con las 12 columnas del
#  formulario (incluida EstadoActual).
#
#  Uso:
#     powershell -ExecutionPolicy Bypass -File tools\excel-historico-json.ps1 -Origen "data\HistoricoBombas.xlsx"
#
#  RESTRICCIONES DEL ENTORNO (lenguaje restringido):
#  - NO usar [pscustomobject]@{}  -> el JSON se arma como texto.
#  - NO usar metodos de Hashtable (.ContainsKey) -> se indexa directo.
#  - NO usar metodos de DateTime (.AddDays/.ToString) -> la fecha se
#    calcula con aritmetica entera (algoritmo civil_from_days).
# ============================================================

param(
    [Parameter(Mandatory = $true)][string]$Origen,
    [string]$Destino = "data\historico-operacion.json"
)

$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

if (!(Test-Path $Origen)) { throw "No existe el archivo: $Origen" }

# --- Escapado de cadenas para JSON ------------------------------------
function EscaparJson([string]$texto) {
    if ($null -eq $texto) { return "" }
    return ($texto -replace '\\', '\\' -replace '"', '\"' -replace "`r", '' -replace "`n", '\n' -replace "`t", '\t')
}

# --- Truncado entero sin llamadas a metodos ----------------------------
#  En PowerShell el cast [int] REDONDEA al par mas cercano, no trunca.
#  Y en lenguaje restringido no se puede usar [math]::Floor.
#  Esta funcion trunca comparando: si el entero quedo por encima del
#  valor real, se le resta 1. Solo vale para valores positivos, que es
#  el caso de todas las fechas.
function Trunc([double]$x) {
    $t = [int]$x
    if ($t -gt $x) { $t = $t - 1 }
    return $t
}

# --- Numero de serie de Excel -> "yyyy-MM-dd" -------------------------
#  Serie 1 = 1900-01-01 (con el bug del 29-feb-1900), base real 1899-12-30.
#  Se pasa a "dias desde 1970-01-01" y se aplica civil_from_days, que solo
#  necesita divisiones enteras.
function FechaDesdeSerial([double]$serial) {
    $dias = Trunc($serial - 25569)
    $z = $dias + 719468
    $era = Trunc($z / 146097)
    if ($z -lt 0 -and ($z % 146097) -ne 0) { $era = $era - 1 }
    $doe = $z - $era * 146097
    $yoe = Trunc((($doe - (Trunc($doe / 1460)) + (Trunc($doe / 36524)) - (Trunc($doe / 146096))) / 365))
    $y = $yoe + $era * 400
    $doy = $doe - (365 * $yoe + (Trunc($yoe / 4)) - (Trunc($yoe / 100)))
    $mp = Trunc((5 * $doy + 2) / 153)
    $d = $doy - (Trunc((153 * $mp + 2) / 5)) + 1
    $m = $mp + 3
    if ($mp -ge 10) { $m = $mp - 9 }
    if ($m -le 2) { $y = $y + 1 }

    $mm = [string]$m
    if ($m -lt 10) { $mm = "0" + [string]$m }
    $dd = [string]$d
    if ($d -lt 10) { $dd = "0" + [string]$d }
    return ([string]$y + "-" + $mm + "-" + $dd)
}

# --- 1. Descomprimir el xlsx ------------------------------------------
$tmp = Join-Path $raiz "tmp_xlsx\extraido"
if (Test-Path "tmp_xlsx") { Remove-Item "tmp_xlsx" -Recurse -Force }
New-Item -ItemType Directory -Path "tmp_xlsx" | Out-Null
Copy-Item $Origen "tmp_xlsx\libro.zip" -Force
Expand-Archive -Path "tmp_xlsx\libro.zip" -DestinationPath $tmp -Force

# --- 2. Tabla de cadenas compartidas ----------------------------------
$ssRaw = Get-Content "$tmp\xl\sharedStrings.xml" -Raw -Encoding UTF8
$strs = @(
    [regex]::Matches($ssRaw, '<si>(.*?)</si>', 'Singleline') | ForEach-Object {
        $t = $_.Groups[1].Value
        $m = [regex]::Matches($t, '<t[^>]*>(.*?)</t>', 'Singleline')
        $join = ($m | ForEach-Object { $_.Groups[1].Value }) -join ''
        $join -replace '&lt;', '<' -replace '&gt;', '>' -replace '&amp;', '&' -replace '&quot;', '"' -replace '&apos;', "'"
    }
)

# --- 3. Localizar la hoja "Historico" ---------------------------------
$wbRaw = Get-Content "$tmp\xl\workbook.xml" -Raw -Encoding UTF8
$sheetMatch = [regex]::Match($wbRaw, '<sheet[^>]*name="Historico"[^>]*r:id="(rId\d+)"')
if (!$sheetMatch.Success) { throw "No se encontro la hoja 'Historico'." }
$relsRaw = Get-Content "$tmp\xl\_rels\workbook.xml.rels" -Raw -Encoding UTF8
$target = [regex]::Match($relsRaw, 'Id="' + $sheetMatch.Groups[1].Value + '"[^>]*Target="([^"]+)"').Groups[1].Value
$relTarget = $target -replace '^/xl/', '' -replace '^xl/', ''
$sheetPath = Join-Path $tmp (Join-Path "xl" ($relTarget -replace '/', '\'))

$sheetRaw = Get-Content $sheetPath -Raw -Encoding UTF8
$filas = [regex]::Matches($sheetRaw, '<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', 'Singleline')

# --- 4. Construir el JSON ---------------------------------------------
$partes = @()
$totalRegistros = 0
$bombas = @{}
$fechas = @{}
$sumaMal = 0
$estados = @{}

foreach ($fila in $filas) {
    $numFila = [int]$fila.Groups[1].Value
    if ($numFila -eq 1) { continue }   # cabeceras

    $cuerpo = $fila.Groups[2].Value
    $celdas = [regex]::Matches($cuerpo, '<c r="([A-Z]+)\d+"([^>]*)>(.*?)</c>', 'Singleline')

    $valores = @{}
    foreach ($c in $celdas) {
        $col = $c.Groups[1].Value
        $attr = $c.Groups[2].Value
        $inner = $c.Groups[3].Value

        if ($attr -match 't="s"') {
            $idx = [int]([regex]::Match($inner, '<v>(\d+)</v>').Groups[1].Value)
            $valores[$col] = $strs[$idx]
        }
        elseif ($attr -match 't="inlineStr"') {
            $valores[$col] = ([regex]::Match($inner, '<t[^>]*>(.*?)</t>', 'Singleline')).Groups[1].Value
        }
        elseif ($inner -match '<v>([^<]*)</v>') {
            $valores[$col] = $matches[1]
        }
        else {
            $valores[$col] = ""
        }
    }

    # Fecha
    $fechaISO = $null
    $rawFecha = [string]$valores['B']
    if ($rawFecha -match '^\d+(\.\d+)?$') {
        $fechaISO = FechaDesdeSerial ([double]$rawFecha)
    }
    elseif ($rawFecha -match '^\d{4}-\d{2}-\d{2}') {
        $fechaISO = $rawFecha.Substring(0, 10)
    }

    # Horas
    $hOp = 0; $hSb = 0; $hDn = 0
    if ([string]$valores['F'] -match '^-?\d+(\.\d+)?$') { $hOp = [double]$valores['F'] }
    if ([string]$valores['G'] -match '^-?\d+(\.\d+)?$') { $hSb = [double]$valores['G'] }
    if ([string]$valores['I'] -match '^-?\d+(\.\d+)?$') { $hDn = [double]$valores['I'] }

    $dif = $hOp + $hSb + $hDn - 24
    if ($dif -gt 0.01 -or $dif -lt -0.01) { $sumaMal = $sumaMal + 1 }

    $idReg = [string]$valores['A']
    $resp = [string]$valores['C']
    $tajo = [string]$valores['D']
    $est = [string]$valores['E']
    $codSb = [string]$valores['H']
    $codDn = [string]$valores['J']
    $rol = [string]$valores['K']
    $estAct = [string]$valores['L']

    if ($est) { $bombas[$est] = 1 }
    if ($fechaISO) { $fechas[$fechaISO] = 1 }
    if ($estAct) {
        if ($null -eq $estados[$estAct]) { $estados[$estAct] = 1 }
        else { $estados[$estAct] = $estados[$estAct] + 1 }
    }

    $fechaJson = "null"
    if ($fechaISO) { $fechaJson = '"' + $fechaISO + 'T00:00:00Z"' }

    $partes += '{"ID_Registro":"' + (EscaparJson $idReg) + '"' +
        ',"Fecha":' + $fechaJson +
        ',"Responsable":"' + (EscaparJson $resp) + '"' +
        ',"Tajo":"' + (EscaparJson $tajo) + '"' +
        ',"Estacion":"' + (EscaparJson $est) + '"' +
        ',"HorasOperacion":' + $hOp +
        ',"HorasStandby":' + $hSb +
        ',"CodigoStandby":"' + (EscaparJson $codSb) + '"' +
        ',"HorasDown":' + $hDn +
        ',"CodigoDown":"' + (EscaparJson $codDn) + '"' +
        ',"RolUsuario":"' + (EscaparJson $rol) + '"' +
        ',"EstadoActual":"' + (EscaparJson $estAct) + '"}'

    $totalRegistros = $totalRegistros + 1
}

$json = "[" + ($partes -join ",") + "]"
Set-Content -Path $Destino -Value $json -Encoding UTF8 -NoNewline

# --- 5. Resumen de control --------------------------------------------
$fechasOrd = @($fechas.Keys | Sort-Object)

Write-Host ""
Write-Host "=================================================="
Write-Host " JSON generado : $Destino"
Write-Host " Registros     : $totalRegistros"
Write-Host " Bombas        : $($bombas.Keys.Count)"
if ($fechasOrd.Count -gt 0) {
    Write-Host " Rango fechas  : $($fechasOrd[0]) -> $($fechasOrd[$fechasOrd.Count - 1])  ($($fechasOrd.Count) dias)"
}
Write-Host " Filas != 24 h : $sumaMal"
Write-Host " Estados:"
foreach ($k in $estados.Keys) { Write-Host ("   {0,-12} {1}" -f $k, $estados[$k]) }
Write-Host "=================================================="

Remove-Item "tmp_xlsx" -Recurse -Force
