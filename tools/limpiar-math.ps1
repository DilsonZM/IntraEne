# Quita las llamadas a [Math]::Round (bloqueadas en lenguaje restringido)
# y las reemplaza por el valor directo.
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$ruta = "tools\crear-kml2.ps1"
$c = Get-Content $ruta -Raw -Encoding UTF8

# Reemplazos simples: [Math]::Round(X, n) -> X
$c = $c.Replace('[Math]::Round($rutaCom[0][1], 6)', '$rutaCom[0][1]')
$c = $c.Replace('[Math]::Round($rutaCom[0][0], 6)', '$rutaCom[0][0]')
$c = $c.Replace('[Math]::Round($rutaCom[$uf][1], 6)', '$rutaCom[$uf][1]')
$c = $c.Replace('[Math]::Round($rutaCom[$uf][0], 6)', '$rutaCom[$uf][0]')
$c = $c.Replace('[Math]::Round($rutaEje[0][1], 6)', '$rutaEje[0][1]')
$c = $c.Replace('[Math]::Round($rutaEje[0][0], 6)', '$rutaEje[0][0]')
$c = $c.Replace('[Math]::Round($rutaEje[$uf2][1], 6)', '$rutaEje[$uf2][1]')
$c = $c.Replace('[Math]::Round($rutaEje[$uf2][0], 6)', '$rutaEje[$uf2][0]')
$c = $c.Replace('[Math]::Round($p[1], 6)', '$p[1]')
$c = $c.Replace('[Math]::Round($p[0], 6)', '$p[0]')
$c = $c.Replace('[Math]::Round($p[1], 8)', '$p[1]')
$c = $c.Replace('[Math]::Round($p[0], 8)', '$p[0]')

Set-Content -Path $ruta -Value $c -Encoding UTF8 -NoNewline

$restantes = ([regex]::Matches($c, '\[Math\]::Round')).Count
Write-Host (" Reemplazos hechos. Quedan [Math]::Round: " + $restantes)
