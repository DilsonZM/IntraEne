# ============================================================
#  Lectura de la hoja "Reporte diario" del Excel consolidado
#  ------------------------------------------------------------
#  NO escribe en SharePoint. Solo extrae y valida para poder
#  revisar los datos ANTES de subirlos.
#
#  Uso:
#     powershell -ExecutionPolicy Bypass -File tools\leer-reporte-noviembre.ps1
#
#  RESTRICCIONES (lenguaje restringido):
#   - Sin [pscustomobject], sin New-Object, sin metodos de DateTime.
#   - La fecha se calcula con aritmetica entera (civil_from_days).
# ============================================================

param(
    [string]$Origen = "DocExt\Reporte_Operativo_Bombas_Consolidado.xlsx",
    [string]$Destino = "data\noviembre-preview.json"
)

$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz
if (!(Test-Path $Origen)) { throw "No existe: $Origen" }

function EscaparJson([string]$texto) {
    if ($null -eq $texto) { return "" }
    return ($texto -replace '\\', '\\' -replace '"', '\"' -replace "`r", '' -replace "`n", '\n' -replace "`t", '\t')
}

function Trunc([double]$x) {
    $t = [int]$x
    if ($t -gt $x) { $t = $t - 1 }
    return $t
}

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
    $mm = [string]$m; if ($m -lt 10) { $mm = "0" + [string]$m }
    $dd = [string]$d; if ($d -lt 10) { $dd = "0" + [string]$d }
    return ([string]$y + "-" + $mm + "-" + $dd)
}

# --- 1. Descomprimir ---------------------------------------------------
$tmp = Join-Path $raiz "tmp_nov\extraido"
if (Test-Path "tmp_nov") { Remove-Item "tmp_nov" -Recurse -Force }
New-Item -ItemType Directory -Path "tmp_nov" | Out-Null
Copy-Item $Origen "tmp_nov\libro.zip" -Force
Expand-Archive -Path "tmp_nov\libro.zip" -DestinationPath $tmp -Force

# --- 2. Cadenas compartidas -------------------------------------------
$ssRaw = Get-Content "$tmp\xl\sharedStrings.xml" -Raw -Encoding UTF8
$strs = @(
    [regex]::Matches($ssRaw, '<si>(.*?)</si>', 'Singleline') | ForEach-Object {
        $t = $_.Groups[1].Value
        $m = [regex]::Matches($t, '<t[^>]*>(.*?)</t>', 'Singleline')
        $join = ($m | ForEach-Object { $_.Groups[1].Value }) -join ''
        $join -replace '&lt;', '<' -replace '&gt;', '>' -replace '&amp;', '&' -replace '&quot;', '"' -replace '&apos;', "'"
    }
)
Write-Host "Cadenas compartidas: $($strs.Count)"

# --- 3. Hoja "Reporte diario" (sheet1) --------------------------------
$sheetRaw = Get-Content "$tmp\xl\worksheets\sheet1.xml" -Raw -Encoding UTF8
$filas = [regex]::Matches($sheetRaw, '<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', 'Singleline')
Write-Host "Filas de la hoja : $($filas.Count)"

$partes = @()
$total = 0
$sumaMal = 0
$fechas = @{}
$tajos = @{}
$estados = @{}
$envios = @{}
$sinFecha = 0

foreach ($fila in $filas) {
    $numFila = [int]$fila.Groups[1].Value
    if ($numFila -eq 1) { continue }

    $cuerpo = $fila.Groups[2].Value
    # OJO: una celda vacia se serializa autocerrada (<c r="G3" s="5"/>). Si el
    # patron solo acepta la forma con cierre explicito, esa celda se "come" la
    # siguiente y TODAS las columnas se corren una posicion a la derecha (el
    # Tajo salia vacio y la fecha aparecia en COD DOWN). Por eso la
    # alternancia: primero se intenta la forma autocerrada.
    $celdas = [regex]::Matches($cuerpo, '<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', 'Singleline')

    $v = @{}
    foreach ($c in $celdas) {
        $col = $c.Groups[1].Value
        $attr = $c.Groups[2].Value
        $inner = $c.Groups[3].Value
        if ([string]::IsNullOrEmpty($inner)) { $v[$col] = ""; continue }
        if ($attr -match 't="s"') {
            $idx = [int]([regex]::Match($inner, '<v>(\d+)</v>').Groups[1].Value)
            $v[$col] = $strs[$idx]
        }
        elseif ($attr -match 't="inlineStr"') {
            $v[$col] = ([regex]::Match($inner, '<t[^>]*>(.*?)</t>', 'Singleline')).Groups[1].Value
        }
        elseif ($inner -match '<v>([^<]*)</v>') {
            $v[$col] = $matches[1]
        }
        else { $v[$col] = "" }
    }

    $idEnvio = [string]$v['A']
    $idReg   = [string]$v['B']
    $resp    = [string]$v['D']
    $cedula  = [string]$v['E']
    $tajo    = [string]$v['F']
    $est     = [string]$v['G']
    $noBomba = [string]$v['H']
    $estado  = [string]$v['I']

    $hOp = 0; $hSb = 0; $hDn = 0
    if ([string]$v['J'] -match '^-?\d+(\.\d+)?$') { $hOp = [double]$v['J'] }
    if ([string]$v['K'] -match '^-?\d+(\.\d+)?$') { $hSb = [double]$v['K'] }
    if ([string]$v['M'] -match '^-?\d+(\.\d+)?$') { $hDn = [double]$v['M'] }
    $codSt = [string]$v['L']
    $codDn = [string]$v['N']

    $fechaISO = $null
    $rawF = [string]$v['O']
    if ($rawF -match '^\d+(\.\d+)?$') { $fechaISO = FechaDesdeSerial ([double]$rawF) }
    elseif ($rawF -match '^\d{4}-\d{2}-\d{2}') { $fechaISO = $rawF.Substring(0, 10) }
    if (!$fechaISO) { $sinFecha = $sinFecha + 1 }

    $dif = $hOp + $hSb + $hDn - 24
    $ok24 = "true"
    if ($dif -gt 0.01 -or $dif -lt -0.01) { $sumaMal = $sumaMal + 1; $ok24 = "false" }

    if ($fechaISO) { $fechas[$fechaISO] = 1 }
    if ($tajo) { $tajos[$tajo] = 1 }
    if ($estado) { $estados[$estado] = 1 }
    if ($idEnvio) { $envios[$idEnvio] = 1 }

    $partes += '{"fila":' + $numFila +
        ',"ID_ENVIO":"' + (EscaparJson $idEnvio) + '"' +
        ',"ID_REGISTRO":"' + (EscaparJson $idReg) + '"' +
        ',"RESPONSABLE":"' + (EscaparJson $resp) + '"' +
        ',"CEDULA":"' + (EscaparJson $cedula) + '"' +
        ',"Tajo":"' + (EscaparJson $tajo) + '"' +
        ',"ESTACION":"' + (EscaparJson $est) + '"' +
        ',"BOMBA":"' + (EscaparJson $noBomba) + '"' +
        ',"ESTADO":"' + (EscaparJson $estado) + '"' +
        ',"OPERATIVAS":' + $hOp +
        ',"STANDBY":' + $hSb +
        ',"COD_ST":"' + (EscaparJson $codSt) + '"' +
        ',"DOWN":' + $hDn +
        ',"COD_DOWN":"' + (EscaparJson $codDn) + '"' +
        ',"FECHA":' + $(if ($fechaISO) { '"' + $fechaISO + '"' } else { 'null' }) +
        ',"SUMA24":' + $ok24 + '}'

    $total = $total + 1
}

Set-Content -Path $Destino -Value ("[" + ($partes -join ",") + "]") -Encoding UTF8 -NoNewline

$fechasOrd = @($fechas.Keys | Sort-Object)
Write-Host ""
Write-Host "=================================================="
Write-Host " Registros     : $total"
Write-Host " Sin fecha     : $sinFecha"
Write-Host " Filas != 24 h : $sumaMal"
Write-Host " Envios        : $($envios.Keys.Count)"
Write-Host " Tajos         : $($tajos.Keys.Count) -> $(($tajos.Keys | Sort-Object) -join ', ')"
Write-Host " Estados       : $(($estados.Keys | Sort-Object) -join ', ')"
if ($fechasOrd.Count -gt 0) {
    Write-Host " Rango fechas  : $($fechasOrd[0]) -> $($fechasOrd[$fechasOrd.Count-1]) ($($fechasOrd.Count) dias)"
    Write-Host " Dias          : $($fechasOrd -join ', ')"
}
Write-Host " Vista previa  : $Destino"
Write-Host "=================================================="

Remove-Item "tmp_nov" -Recurse -Force
