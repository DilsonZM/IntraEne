# Extrae Placemarks tolerando prefijos de namespace.
$ErrorActionPreference = "Stop"
$kml = "C:\Users\dzuleta2\Downloads\KmlRutas2.0.kml"
$c = Get-Content $kml -Raw -Encoding UTF8

Write-Host "================================================================"
Write-Host " ESTRUCTURA DEL KML"
Write-Host "================================================================"

$tags = [regex]::Matches($c, '<([A-Za-z:]+)[ >]') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique
Write-Host (" Etiquetas: " + ($tags -join ", "))
Write-Host ""

$marcas = [regex]::Matches($c, '<(?:kml:)?Placemark\b[^>]*>(.*?)</(?:kml:)?Placemark>', 'Singleline')
Write-Host (" Total placemarks: " + $marcas.Count)
Write-Host ""

$i = 0
foreach ($m in $marcas) {
    $i = $i + 1
    $cuerpo = $m.Groups[1].Value

    $nombre = [regex]::Match($cuerpo, '<(?:kml:)?name>(.*?)</(?:kml:)?name>', 'Singleline').Groups[1].Value
    $coords = [regex]::Match($cuerpo, '<(?:kml:)?coordinates>(.*?)</(?:kml:)?coordinates>', 'Singleline').Groups[1].Value
    $tipo = if ($cuerpo -match 'LineString') { "LineString" }
            elseif ($cuerpo -match '<(?:kml:)?Point') { "Point" }
            elseif ($cuerpo -match 'Polygon') { "Polygon" }
            else { "otro" }

    $puntos = 0
    $primero = ""
    $ultimo = ""
    if ($coords) {
        $arr = @(($coords.Trim() -split '\s+') | Where-Object { $_ -ne "" })
        $puntos = $arr.Count
        if ($puntos -gt 0) {
            $primero = $arr[0]
            $ultimo = $arr[$puntos - 1]
        }
    }

    Write-Host (" [" + $i + "] " + $nombre + "   (" + $tipo + ", " + $puntos + " vertices)")
    if ($puntos -gt 0) {
        Write-Host ("      inicio: " + $primero)
        Write-Host ("      fin   : " + $ultimo)
    }
    Write-Host ""
}

Write-Host "================================================================"
Write-Host " CARPETAS"
Write-Host "================================================================"
foreach ($f in [regex]::Matches($c, '<(?:kml:)?Folder\b[^>]*>(.*?)</(?:kml:)?Folder>', 'Singleline')) {
    $n = [regex]::Match($f.Groups[1].Value, '<(?:kml:)?name>(.*?)</(?:kml:)?name>', 'Singleline')
    if ($n.Success) { Write-Host ("  - " + $n.Groups[1].Value) }
}
