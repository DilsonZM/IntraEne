# Borra los snapshots corruptos del intento fallido (nombre sin fecha).
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$malos = Get-ChildItem "snapshots" -Filter "energia_-*.zip"
Write-Host ("Encontrados con nombre invalido: " + $malos.Count)

foreach ($f in $malos) {
    $mb = [int](($f.Length / 1048576) * 100) / 100
    Write-Host ("  borrando: " + $f.Name + "  (" + $mb + " MB, incompleto)")
    Remove-Item $f.FullName -Force
}

Write-Host ""
Write-Host "Snapshots validos que quedan:"
Get-ChildItem "snapshots" -Filter "*.zip" | Sort-Object LastWriteTime -Descending | ForEach-Object {
    $mb = [int](($_.Length / 1048576) * 100) / 100
    Write-Host ("  " + $_.Name + "  (" + $mb + " MB)")
}
