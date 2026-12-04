# Elimina el CSS huerfano del encabezado anterior.
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$ruta = "css\energia.css"
$c = Get-Content $ruta -Raw -Encoding UTF8
$antes = $c.Length

$marcaIni = "/* ---------- KPIs " + [char]0x00AB + "c" + [char]0x00F3 + "mo estamos bombeando" + [char]0x00BB + " ----------"
$marcaFin = "/* ---------- Barra de herramientas " + [char]0x00FA + "nica del hist" + [char]0x00F3 + "rico ----------"

$i = $c.IndexOf($marcaIni)
$j = $c.IndexOf($marcaFin)

Write-Host ("inicio=" + $i + "  fin=" + $j)

if ($i -lt 1 -or $j -le $i) {
    Write-Host "ERROR: no se encontraron las marcas" -ForegroundColor Red
    exit 1
}

$nota = "/* El CSS del encabezado anterior (.mapa-kpis, .mapa-kpi-card, .dw-card...)`r`n" +
        "   se retiro: el encabezado usa ahora el namespace .bombeo- / .bm-. */`r`n`r`n"

$res = $c.Substring(0, $i) + $nota + $c.Substring($j)
Set-Content -Path $ruta -Value $res -Encoding UTF8 -NoNewline

$v = Get-Content $ruta -Raw -Encoding UTF8
Write-Host ""
Write-Host "================================================================"
Write-Host (" Antes  : " + $antes + " chars")
Write-Host (" Ahora  : " + $v.Length + " chars")
Write-Host (" Lineas : " + ([regex]::Matches($v, "`n")).Count)
Write-Host (" Llaves : " + ([regex]::Matches($v, '\{')).Count + " / " + ([regex]::Matches($v, '\}')).Count)
Write-Host ""
Write-Host " Referencias que deben ser 0:"
foreach ($sel in @(".mapa-kpi-card", ".dw-card", ".dw-medidor", ".mapa-resumen", ".mapa-kpis")) {
    Write-Host ("   " + $sel.PadRight(20) + " -> " + ([regex]::Matches($v, [regex]::Escape($sel))).Count)
}
Write-Host "================================================================"
