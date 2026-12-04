# Repara las versiones rotas que dejo el generador: ?v=?v=?v=?v=9.1 -> ?v=9.1
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$paginas = Get-ChildItem -Recurse -Filter "*.aspx" | Where-Object { $_.FullName -notmatch "tmp_snap" }

Write-Host ""
Write-Host "REPARANDO VERSIONES"
Write-Host "================================================================"

foreach ($p in $paginas) {
    $c = Get-Content $p.FullName -Raw -Encoding UTF8
    $antes = $c

    # Colapsa cualquier repeticion de ?v= en uno solo.
    # ?v=?v=?v=?v=9.1  ->  ?v=9.1
    while ($c -match '\?v=\?v=') {
        $c = $c -replace '\?v=\?v=', '?v='
    }
    # Por si quedo ?v= suelto sin numero al final de una cadena duplicada.
    $c = $c -replace '\?v=(?=[\"`])', '?v=9.1'

    if ($c -ne $antes) {
        Set-Content -Path $p.FullName -Value $c -Encoding UTF8 -NoNewline
        Write-Host ("  reparado: " + $p.Name)
    }
}

Write-Host "================================================================"
Write-Host ""
Write-Host "VERIFICACION"
Write-Host "================================================================"
foreach ($p in $paginas) {
    $c = Get-Content $p.FullName -Raw -Encoding UTF8
    $app = [regex]::Match($c, 'app\.js\?v=[0-9.]+')
    $css = [regex]::Match($c, 'energia\.css\?v=[0-9.]+')
    $roto = ([regex]::Matches($c, '\?v=\?v=')).Count
    Write-Host ("  " + $p.Name.PadRight(28) + $app.Value.PadRight(18) + $css.Value.PadRight(26) + " rotos=" + $roto)
}
Write-Host "================================================================"
