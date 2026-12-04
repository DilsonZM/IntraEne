# Reemplaza la funcion de cumplimiento Dewatering por la version de tarjeta oscura.
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$ruta = "js\app.js"
$c = Get-Content $ruta -Raw -Encoding UTF8
$nuevo = Get-Content "_nuevo_dw.js" -Raw -Encoding UTF8

$marcaIni = "    /* ---------- Cumplimiento Dewatering (medidor semicircular) ----------"
$marcaFin = "    /* ---------- Universo real de la red hidraulica ----------"

$i = $c.IndexOf($marcaIni)
$j = $c.IndexOf($marcaFin)

Write-Host ("inicio=" + $i + "  fin=" + $j)

if ($i -lt 1 -or $j -le $i) {
    Write-Host "ERROR: no se encontraron las marcas" -ForegroundColor Red
    exit 1
}

$res = $c.Substring(0, $i) + $nuevo + $c.Substring($j)
Set-Content -Path $ruta -Value $res -Encoding UTF8 -NoNewline

$v = Get-Content $ruta -Raw -Encoding UTF8
Write-Host ""
Write-Host "================================================================"
Write-Host (" Caracteres : " + $v.Length)
Write-Host (" Lineas     : " + ([regex]::Matches($v, "`n")).Count)
Write-Host (" Llaves     : " + ([regex]::Matches($v, '\{')).Count + " / " + ([regex]::Matches($v, '\}')).Count)
Write-Host (" Termina en : [" + $v.Substring($v.Length - 14) + "]")
foreach ($fn in @("function renderCumplimientoDewatering", "function animarMedidor", "function renderMapKpis", "function kpiTarjeta", "function kpiEsqueleto")) {
    Write-Host (" " + $fn.PadRight(42) + " -> " + ([regex]::Matches($v, [regex]::Escape($fn))).Count)
}
Write-Host "================================================================"

Remove-Item "_nuevo_dw.js" -Force
