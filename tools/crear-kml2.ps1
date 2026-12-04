# ============================================================
#  KML 2.0 -> plan de creacion para SharePoint
#  ------------------------------------------------------------
#    Comuneros --> El Ejemplo : 5 lineas (2 operativas + 3 en proceso)
#    El Ejemplo --> Tajo 100  : 3 lineas (todas en proceso)
#  Y una bomba por linea (8 en total).
#
#  Este script solo PREPARA el plan (data/kml2-plan.json). La escritura en
#  SharePoint la hace el navegador, que ya tiene la sesion y el digest.
# ============================================================
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$kml = "C:\Users\dzuleta2\Downloads\KmlRutas2.0.kml"
if (!(Test-Path $kml)) { Write-Host "No existe $kml" -ForegroundColor Red; exit 1 }
$c = Get-Content $kml -Raw -Encoding UTF8

# ---------- Leer una ruta del KML como lista de [lng, lat] ----------
function Get-Ruta($nombrePlacemark) {
    $marcas = [regex]::Matches($c, '<(?:kml:)?Placemark\b[^>]*>(.*?)</(?:kml:)?Placemark>', 'Singleline')
    foreach ($m in $marcas) {
        $cuerpo = $m.Groups[1].Value
        $nombre = [regex]::Match($cuerpo, '<(?:kml:)?name>(.*?)</(?:kml:)?name>', 'Singleline').Groups[1].Value
        if ($nombre -ne $nombrePlacemark) { continue }
        $coords = [regex]::Match($cuerpo, '<(?:kml:)?coordinates>(.*?)</(?:kml:)?coordinates>', 'Singleline').Groups[1].Value
        $arr = @(($coords.Trim() -split '\s+') | Where-Object { $_ -ne "" })
        $lista = @()
        foreach ($par in $arr) {
            $p = $par -split ','
            if ($p.Count -ge 2) { $lista = $lista + ,@([double]$p[0], [double]$p[1]) }
        }
        return ,$lista
    }
    return ,@()
}

# ---------- Punto de arranque de cada bomba sobre la ruta ----------
# NO se usa haversine: [Math]::Sin/Cos/Sqrt estan bloqueados en lenguaje
# restringido. Como todos los vertices del tramo son casi colineales, basta
# tomar un vertice de la ruta desplazado por indice: la bomba 1 arranca en
# el vertice 0, la 2 en el 1, etc. Asi quedan separadas y sin encimarse.
function PuntoSobreRuta($puntos, $indice) {
    if ($puntos.Count -eq 0) { return @(0, 0) }
    $i = $indice
    if ($i -ge $puntos.Count) { $i = $puntos.Count - 1 }
    return @($puntos[$i][0], $puntos[$i][1])
}

$rutaCom = Get-Ruta "Comuneros-ElEjemplo"
$rutaEje = Get-Ruta "ELEjemplo-Tajo100"

Write-Host ""
Write-Host "=== RUTAS LEIDAS ==="
Write-Host (" Comuneros-ElEjemplo : " + $rutaCom.Count + " vertices")
Write-Host (" ELEjemplo-Tajo100   : " + $rutaEje.Count + " vertices")
if ($rutaCom.Count -gt 0) {
    Write-Host ("   inicio Comuneros : " + $rutaCom[0][1] + ", " + $rutaCom[0][0])
    $uf = $rutaCom.Count - 1
    Write-Host ("   fin Comuneros    : " + $rutaCom[$uf][1] + ", " + $rutaCom[$uf][0])
}
if ($rutaEje.Count -gt 0) {
    Write-Host ("   inicio ElEjemplo : " + $rutaEje[0][1] + ", " + $rutaEje[0][0])
    $uf2 = $rutaEje.Count - 1
    Write-Host ("   fin ElEjemplo    : " + $rutaEje[$uf2][1] + ", " + $rutaEje[$uf2][0])
}

# ---------- Plan ----------
$defs = @(
    @{ id="COM-EJE-1";   tramo="Comuneros-ElEjemplo"; tajo="COMUNEROS"; estado="disponible"; ruta=$rutaCom; idx=0; eq="B1" },
    @{ id="COM-EJE-2";   tramo="Comuneros-ElEjemplo"; tajo="COMUNEROS"; estado="disponible"; ruta=$rutaCom; idx=1; eq="B2" },
    @{ id="COM-EJE-3";   tramo="Comuneros-ElEjemplo"; tajo="COMUNEROS"; estado="en proceso"; ruta=$rutaCom; idx=2; eq="B3" },
    @{ id="COM-EJE-4";   tramo="Comuneros-ElEjemplo"; tajo="COMUNEROS"; estado="en proceso"; ruta=$rutaCom; idx=3; eq="B4" },
    @{ id="COM-EJE-5";   tramo="Comuneros-ElEjemplo"; tajo="COMUNEROS"; estado="en proceso"; ruta=$rutaCom; idx=4; eq="B5" },
    @{ id="EJE-T100-1";  tramo="ELEjemplo-Tajo100";   tajo="EJEMPLO";   estado="en proceso"; ruta=$rutaEje; idx=0; eq="B6" },
    @{ id="EJE-T100-2";  tramo="ELEjemplo-Tajo100";   tajo="EJEMPLO";   estado="en proceso"; ruta=$rutaEje; idx=1; eq="B7" },
    @{ id="EJE-T100-3";  tramo="ELEjemplo-Tajo100";   tajo="EJEMPLO";   estado="en proceso"; ruta=$rutaEje; idx=2; eq="B8" }
)

Write-Host ""
Write-Host "=== PLAN DE CREACION ==="
$partes = @()
foreach ($d in $defs) {
    # Cada bomba arranca en un vertice distinto de la ruta: separadas y sin
    # encimarse, sin necesidad de calcular distancias.
    $p = PuntoSobreRuta $d.ruta $d.idx
    $geo = @()
    foreach ($v in $d.ruta) { $geo = $geo + ("[" + $v[0] + "," + $v[1] + "]") }

    Write-Host ("  " + $d.id.PadRight(12) + $d.estado.PadRight(14) + $d.eq + "  @ " + $p[1] + ", " + $p[0])

    $partes = $partes + ('{"linea":"' + $d.id + '","tramo":"' + $d.tramo + '","tajo":"' + $d.tajo +
        '","estado":"' + $d.estado + '","equipo":"' + $d.eq +
        '","lat":' + $p[1] + ',"lng":' + $p[0] +
        ',"geometria":[' + ($geo -join ",") + ']}')
}

$json = "[" + ($partes -join ",") + "]"
Set-Content -Path "data\kml2-plan.json" -Value $json -Encoding UTF8 -NoNewline

$f = Get-Item "data\kml2-plan.json"
Write-Host ""
Write-Host "================================================================"
Write-Host (" Plan: data\kml2-plan.json (" + [int]($f.Length / 1024) + " KB)")
Write-Host "================================================================"
