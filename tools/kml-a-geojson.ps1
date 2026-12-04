# Convierte el KML nuevo (8 rutas) a data/KmlRutas.geojson
# Formato de salida: FeatureCollection con properties.ruta = nombre del placemark.
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

$kml = "C:\Users\dzuleta2\Downloads\KmlRutas2.0.kml"
if (!(Test-Path $kml)) { Write-Host "No existe $kml" -ForegroundColor Red; exit 1 }

$c = Get-Content $kml -Raw -Encoding UTF8
$marcas = [regex]::Matches($c, '<(?:kml:)?Placemark\b[^>]*>(.*?)</(?:kml:)?Placemark>', 'Singleline')

Write-Host ""
Write-Host "CONVIRTIENDO KML -> GEOJSON"
Write-Host "================================================================"

$features = @()
foreach ($m in $marcas) {
    $cuerpo = $m.Groups[1].Value
    $nombre = [regex]::Match($cuerpo, '<(?:kml:)?name>(.*?)</(?:kml:)?name>', 'Singleline').Groups[1].Value
    $coords = [regex]::Match($cuerpo, '<(?:kml:)?coordinates>(.*?)</(?:kml:)?coordinates>', 'Singleline').Groups[1].Value

    if (!$nombre -or !$coords) { continue }
    if ($cuerpo -notmatch 'LineString') { continue }

    # KML: "lng,lat,alt" separados por espacios -> GeoJSON [lng, lat]
    $puntos = @()
    foreach ($par in @(($coords.Trim() -split '\s+') | Where-Object { $_ -ne "" })) {
        $p = $par -split ','
        if ($p.Count -ge 2) {
            $lng = $p[0]
            $lat = $p[1]
            $puntos = $puntos + ("[" + $lng + "," + $lat + "]")
        }
    }
    if ($puntos.Count -lt 2) { continue }

    $feature = '{"type":"Feature","properties":{"ruta":"' + $nombre + '","vertices":' + $puntos.Count + '},' +
               '"geometry":{"type":"LineString","coordinates":[' + ($puntos -join ",") + ']}}'
    $features = $features + $feature

    Write-Host ("  " + $nombre.PadRight(24) + $puntos.Count.ToString().PadLeft(4) + " vertices")
}

$geojson = '{"type":"FeatureCollection","features":[' + ($features -join ",") + ']}'
Set-Content -Path "data\KmlRutas.geojson" -Value $geojson -Encoding UTF8 -NoNewline

Write-Host ""
Write-Host "================================================================"
Write-Host (" Rutas escritas : " + $features.Count)
$f = Get-Item "data\KmlRutas.geojson"
Write-Host (" Archivo        : data\KmlRutas.geojson (" + [int]($f.Length / 1024) + " KB)")
Write-Host "================================================================"
