# Busca el KMZ nuevo y muestra qué hay en data/
$ErrorActionPreference = "Continue"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

Write-Host "=== data/ ==="
Get-ChildItem "data" -File | ForEach-Object {
    $mb = [int](($_.Length / 1024) * 100) / 100
    Write-Host ("  " + $_.Name.PadRight(34) + $mb + " KB   " + $_.LastWriteTime.ToString("yyyy-MM-dd HH:mm"))
}

Write-Host ""
Write-Host "=== Buscando KmlRutas2 ==="
$busqueda = @(
    "C:\Users\dzuleta2\Downloads",
    "C:\Users\dzuleta2\Desktop",
    "C:\Users\dzuleta2\Documents",
    "C:\Users\dzuleta2\AppData\Local\Temp"
)
foreach ($d in $busqueda) {
    if (Test-Path $d) {
        $enc = Get-ChildItem $d -Filter "KmlRutas2*" -Recurse -ErrorAction SilentlyContinue
        foreach ($f in $enc) {
            Write-Host ("  ENCONTRADO: " + $f.FullName + "  (" + $f.Length + " bytes)")
        }
    }
}
Write-Host "=== fin ==="
