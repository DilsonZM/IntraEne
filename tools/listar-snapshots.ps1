# Lista los snapshots existentes con su tamano.
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$lista = Get-ChildItem "snapshots" -Filter "*.zip" | Sort-Object LastWriteTime -Descending

Write-Host ""
Write-Host "SNAPSHOTS ENCONTRADOS: " + $lista.Count
Write-Host "================================================================"

$i = 0
foreach ($f in $lista) {
    if ($i -ge 8) { break }
    $i = $i + 1
    $mb = $f.Length / 1048576
    # Redondeo sin [math] (bloqueado en lenguaje restringido).
    $mb2 = [int]($mb * 100)
    $mbTxt = ([string]($mb2 / 100)) + " MB"

    $fecha = $f.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss")
    Write-Host ("  " + $f.Name)
    Write-Host ("     " + $mbTxt + "   " + $fecha)
}

Write-Host "================================================================"
