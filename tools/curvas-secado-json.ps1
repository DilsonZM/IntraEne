# ============================================================
#  Curvas de secado: CSV consolidado -> JSON
#  ------------------------------------------------------------
#  Convierte DocExt\NivelesConsolidado.csv en data/curvas-secado.json
#  aplicando las REGLAS DE CARGA acordadas.
#
#  ENTRADA (encabezados literales del archivo):
#    Tajo | Fecha | Nivel Registrado Puente Sur | Cota Control | Comentarios
#
#  REGLAS
#   1. Con lectura (celda no vacia, incluso 0) -> nivel + cota + comentario.
#   2. Sin lectura pero con comentario        -> cota + comentario, nivel vacio.
#   3. Sin lectura y sin comentario           -> se omite (calendario futuro).
#
#  FECHAS: el CSV usa M/D/YYYY (ej. 1/2/2026 = 2 de enero de 2026).
#  Solo se valida y se reformatea a YYYY-MM-DD.
#
#  RESTRICCIONES DEL ENTORNO (lenguaje restringido):
#   - NO New-Object  -> el JSON se arma como texto.
#   - NO funciones estilo C  Fn(x)  -> se llama con espacio:  Fn $x
#   - Los parametros de funcion se declaran con param() y se invocan sin parentesis.
#
#  USO
#    powershell -ExecutionPolicy Bypass -File tools\curvas-secado-json.ps1
#    powershell -ExecutionPolicy Bypass -File tools\curvas-secado-json.ps1 -Tajos Tabaco,EWP
# ============================================================

param(
    [string]$Origen = "DocExt\NivelesConsolidado.csv",
    [string]$Destino = "data\curvas-secado.json",
    # Tajos con curva de secado habilitada, escritos como en el CSV.
    # En el JSON y en SharePoint se guardan en MAYUSCULAS (TABACO, LA-PUENTE,
    # EWP) para respetar la convencion de la columna Tajo de las demas listas.
    [string[]]$Tajos = @("Tabaco", "La-Puente", "EWP")
)

$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

if (!(Test-Path $Origen)) { throw "No existe el archivo: $Origen" }

# ---------- Utilidades ------------------------------------------------

function EscaparJson {
    param([string]$texto)
    if ($null -eq $texto) { return "" }
    $t = $texto.Trim()
    $t = $t -replace '\\', '\\'
    $t = $t -replace '"', '\"'
    $t = $t -replace "`r", ' '
    $t = $t -replace "`n", '\n'
    $t = $t -replace "`t", '\t'
    return $t
}

# "M/D/YYYY" -> "YYYY-MM-DD" (o "" si no es valida).
# Se valida con regex + cast: [ref]/TryParse no existen en lenguaje restringido.
function FechaISO {
    param([string]$texto)
    $limpio = $texto.Trim()
    if ($limpio -notmatch '^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})$') { return "" }
    $mes = [int]$matches[1]
    $dia = [int]$matches[2]
    $anio = [int]$matches[3]
    if ($mes -lt 1 -or $mes -gt 12) { return "" }
    if ($dia -lt 1 -or $dia -gt 31) { return "" }
    if ($anio -lt 1900 -or $anio -gt 2100) { return "" }
    return ("{0:D4}-{1:D2}-{2:D2}" -f $anio, $mes, $dia)
}

# Numero decimal con punto, sin comillas. Vacio o invalido -> null.
function NumeroJson {
    param([string]$texto)
    $t = $texto.Trim()
    if ($t -eq "") { return "null" }
    $t = $t -replace ',', '.'
    if ($t -notmatch '^-?[0-9]+(\.[0-9]+)?$') { return "null" }
    return $t
}

function Clave {
    param([string]$tajo, [string]$fechaISO)
    return ($tajo.ToUpper() + "|" + $fechaISO)
}

# Nombre del tajo tal como se guarda en SharePoint.
# La convencion del proyecto (ver tools\LISTAS-SHAREPOINT.txt) es MAYUSCULAS
# con guion: TABACO, LA-PUENTE, EWP. El CSV los trae como "Tabaco" y
# "La-Puente"; aqui se normalizan UNA sola vez, para que el valor que se
# carga en la lista y el que usa el $filter de la app sean el mismo.
function TajoSharePoint {
    param([string]$tajo)
    return $tajo.Trim().ToUpper()
}

# ---------- Lectura ---------------------------------------------------

Write-Host "=== Curvas de secado: CSV -> JSON ===" -ForegroundColor Cyan
Write-Host ("Origen : {0}" -f $Origen)
Write-Host ("Tajos  : {0}" -f ($Tajos -join ', '))

$filas = Import-Csv $Origen
Write-Host ("Filas del CSV: {0}" -f $filas.Count)

$permitidos = @{}
foreach ($t in $Tajos) { $permitidos[$t.ToLower()] = $true }

$piezas = @()
$totalLecturas = 0
$totalComentarios = 0
$totalOmitidas = 0
$omitidasPorTajo = 0
$porTajo = @{}
$avisos = @()

foreach ($f in $filas) {
    $tajo = $f.Tajo.Trim()
    if (-not $permitidos.ContainsKey($tajo.ToLower())) {
        $omitidasPorTajo = $omitidasPorTajo + 1
        continue
    }

    $fechaLegible = $f.Fecha
    $fecha = FechaISO $f.Fecha
    if ($fecha -eq "") {
        $avisos += ("Fecha invalida en {0}: '{1}'" -f $tajo, $fechaLegible)
        continue
    }

    $nivelTexto = $f.'Nivel Registrado Puente Sur'
    $cotaTexto = $f.'Cota Control'
    $comentario = $f.Comentarios

    $tieneNivel = ($nivelTexto.Trim() -ne "")
    $tieneComentario = ($comentario.Trim() -ne "")

    # Regla 3: ni lectura ni comentario -> se omite.
    if (-not $tieneNivel -and -not $tieneComentario) {
        $totalOmitidas = $totalOmitidas + 1
        continue
    }

    $nivelJson = NumeroJson $nivelTexto
    $cotaJson = NumeroJson $cotaTexto

    if ($tieneNivel -and $nivelJson -eq "null") {
        $avisos += ("Nivel no numerico en {0} {1}: '{2}'" -f $tajo, $fechaLegible, $nivelTexto)
        continue
    }
    if ($cotaJson -eq "null") {
        $avisos += ("Cota no numerica en {0} {1}: '{2}'" -f $tajo, $fechaLegible, $cotaTexto)
        continue
    }

    # Aviso: valor muy por encima de su cota (posible error de captura).
    if ($tieneNivel) {
        $n = [double]$nivelJson
        $c = [double]$cotaJson
        if ($n -gt ($c + 40)) {
            $avisos += ("Atipico: {0} {1} nivel={2} cota={3}" -f $tajo, $fechaLegible, $nivelJson, $cotaJson)
        }
    }

    $clave = Clave $tajo $fecha
    $tajoSp = TajoSharePoint $tajo

    $obj = '{' +
        '"clave":"' + (EscaparJson $clave) + '",' +
        '"Title":"' + (EscaparJson $clave) + '",' +
        '"Tajo":"' + (EscaparJson $tajoSp) + '",' +
        '"Fecha":"' + $fecha + '",' +
        '"NivelRegistrado":' + $nivelJson + ',' +
        '"CotaControl":' + $cotaJson + ',' +
        '"Comentarios":"' + (EscaparJson $comentario) + '"' +
    '}'
    $piezas += $obj

    if ($tieneNivel) { $totalLecturas = $totalLecturas + 1 }
    else { $totalComentarios = $totalComentarios + 1 }

    $claveTajo = $tajo.ToLower()
    if (-not $porTajo.ContainsKey($claveTajo)) {
        $porTajo[$claveTajo] = @{ nombre = $tajo; lecturas = 0; comentarios = 0 }
    }
    $actual = $porTajo[$claveTajo]
    if ($tieneNivel) { $actual.lecturas = $actual.lecturas + 1 }
    else { $actual.comentarios = $actual.comentarios + 1 }
    $porTajo[$claveTajo] = $actual
}

# ---------- Escritura ------------------------------------------------

$listaTajos = ($Tajos | ForEach-Object { '"' + (EscaparJson $_) + '"' }) -join ','
$cabecera = '{"generado":"' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '",' +
            '"origen":"' + (EscaparJson $Origen) + '",' +
            '"tajos":[' + $listaTajos + '],' +
            '"registros":['

$contenido = $cabecera + ($piezas -join ',') + ']}'

$dir = Split-Path -Parent $Destino
if (!(Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
Set-Content -Path $Destino -Value $contenido -Encoding UTF8 -NoNewline

# ---------- Resumen --------------------------------------------------

Write-Host ""
Write-Host "=== RESUMEN POR TAJO ===" -ForegroundColor Cyan
$ordenados = $porTajo.Keys | Sort-Object
foreach ($k in $ordenados) {
    $d = $porTajo[$k]
    $reg = $d.lecturas + $d.comentarios
    Write-Host ("  {0,-10} lecturas={1,4}  comentSinLectura={2,4}  registros={3,4}" -f $d.nombre, $d.lecturas, $d.comentarios, $reg)
}
Write-Host ("  {0,-10} {1,4}  {2,4}  {3,4}" -f "TOTAL", $totalLecturas, $totalComentarios, ($totalLecturas + $totalComentarios)) -ForegroundColor Green
Write-Host ""
Write-Host ("Omitidas (sin lectura ni comentario): {0}" -f $totalOmitidas)
if ($omitidasPorTajo -gt 0) { Write-Host ("Omitidas por tajo no habilitado: {0}" -f $omitidasPorTajo) }
Write-Host ("Archivo: {0}" -f $Destino)

if ($avisos.Count -gt 0) {
    Write-Host ""
    Write-Host ("=== AVISOS ({0}) ===" -f $avisos.Count) -ForegroundColor Yellow
    foreach ($a in $avisos) { Write-Host ("  " + $a) }
}
