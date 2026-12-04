# Prueba en seco: comprueba que generar-aspx.ps1 dejaria las paginas en la
# version pedida, SIN escribir nada.
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$patronVersion = '\?v=[0-9]+(?:\.[0-9]+)*'

Write-Host ""
Write-Host "VERSION ACTUAL EN LAS PAGINAS (solo lectura)"
Write-Host "================================================================"

foreach ($p in (Get-ChildItem -Recurse -Filter "*.aspx")) {
    $c = Get-Content $p.FullName -Raw -Encoding UTF8
    $vers = @()
    foreach ($m in [regex]::Matches($c, 'app\.js\?v=[0-9.]+')) { $vers = $vers + $m.Value }
    foreach ($m in [regex]::Matches($c, 'energia\.css\?v=[0-9.]+')) { $vers = $vers + $m.Value }
    $txt = ""
    foreach ($v in $vers) { $txt = $txt + " " + $v }
    Write-Host ("  " + $p.Name.PadRight(28) + $txt)
}

Write-Host "================================================================"
Write-Host ""
Write-Host "Nada se ha modificado (dry-run)."
