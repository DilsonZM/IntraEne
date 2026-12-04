# Reemplaza la funcion renderHistorial completa por la version nueva.
# Usa -Raw y .Replace para NO aplanar el archivo.
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$ruta = "js\app.js"
$c = Get-Content $ruta -Raw -Encoding UTF8
$nuevo = Get-Content "_nuevo_render2.js" -Raw -Encoding UTF8

# Marcas de inicio y fin (se concatenan para no confundir al parser).
$ini = "    function renderHistorial(estacion" + "Id) {"
$fin = "    function showEstacion(estacion" + "Id) {"

$i = $c.IndexOf($ini)
$j = $c.IndexOf($fin)

Write-Host ("inicio=" + $i + "  fin=" + $j)

if ($i -lt 1 -or $j -le $i) {
    Write-Host "ERROR: no se encontraron las marcas" -ForegroundColor Red
    exit 1
}

$antes = $c.Substring(0, $i)
$despues = $c.Substring($j)
$res = $antes + $nuevo + $despues

Set-Content -Path $ruta -Value $res -Encoding UTF8 -NoNewline

# Verificaciones
$v = Get-Content $ruta -Raw -Encoding UTF8
$lineas = ([regex]::Matches($v, "`n")).Count
$llavesA = ([regex]::Matches($v, '\{')).Count
$llavesC = ([regex]::Matches($v, '\}')).Count

Write-Host ""
Write-Host "================================================================"
Write-Host (" Caracteres : " + $v.Length)
Write-Host (" Lineas     : " + $lineas)
Write-Host (" Llaves     : " + $llavesA + " / " + $llavesC + " (deben coincidir)")
Write-Host (" Termina en : [" + $v.Substring($v.Length - 14) + "]")

# Duplicados de funciones clave
foreach ($fn in @("function renderHistorial", "function ventanaPorDefecto", "function desplazar(", "function historialSectionHtml")) {
    $n = ([regex]::Matches($v, [regex]::Escape($fn))).Count
    Write-Host (" " + $fn.PadRight(32) + " -> " + $n)
}
Write-Host "================================================================"

Remove-Item "_nuevo_render2.js" -Force
