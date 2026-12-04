# Extrae los Placemark y sus coordenadas del KML nuevo.
$ErrorActionPreference = "Stop"
$kml = "C:\Users\dzuleta2\Downloads\KmlRutas2.0.kml"

if (!(Test-Path $kml)) { Write-Host "No existe $kml" -ForegroundColor Red; exit 1 }

$c = Get-Content $kml -Raw -Encoding UTF8

Write-Host "================================================================"
Write-Host " PLACEMARKS DEL KML"
Write-Host "================================================================"

# Cada Placemark: nombre + coordenadas
$marcas = [regex]::Matches($c, '<Placemark>(.*?)</Placemark>', 'Singleline')
Write-Host (" Total placemarks: " + $marcas.Count)
Write-Host ""

$i = 0
foreach ($m in $marcas) {
    $i = $i + 1
    $cuerpo = $m.Groups[1].Value

    $nombre = [regex]::Match($cuerpo, '<name>(.*?)</name>', 'Singleline').Groups[1].Value
    $coords = [regex]::Match($cuerpo, '<coordinates>(.*?)</coordinates>', 'Singleline').Groups[1].Value
    $tipo = if ($cuerpo -match '<LineString>') { "LineString" }
            elseif ($cuerpo -match '<Point>') { "Point" }
            elseif ($cuerpo -match '<Polygon>') { "Polygon" }
            else { "otro" }

    # Contar vertices
    $puntos = 0
    if ($coords) {
        $limpio = $coords.Trim()
        $puntos = ($limpio -split '\s+').Count
    }

    Write-Host (" [" + $i + "] " + $nombre + "   (" + $tipo + ", " + $puntos + " vertices)")

    # Primer y ultimo vertice para identificar el tramo
    if ($puntos -gt 0) {
        $arr = ($coords.Trim() -split '\s+')
        $primero = $arr[0]
        $ultimo = $arr[$arr.Count - 1]
        Write-Host ("      inicio: " + $primero)
        Write-Host ("      fin   : " + $ultimo)
    }
    Write-Host ""
}

Write-Host "================================================================"
Write-Host " NOMBRES DE CARPETAS"
Write-Host "================================================================"
foreach ($f in [regex]::Matches($c, '<Folder[^>]*>\s*<name>(.*?)</name>', 'Singleline')) {
    Write-Host ("  - " + $f.Groups[1].Value)
}
