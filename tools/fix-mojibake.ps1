$ruta = "js\app.js"
$c = Get-Content $ruta -Raw -Encoding UTF8

# Correcciones de doble codificación (UTF-8 leído como Latin-1).
$c = $c.Replace("Ã­", "i")
$c = $c.Replace("Ã³", "o")
$c = $c.Replace("Ã¡", "a")
$c = $c.Replace("Ã©", "e")
$c = $c.Replace("Ã±", "n")
$c = $c.Replace("Ãº", "u")
$c = $c.Replace("Â¿", "?")

Set-Content -Path $ruta -Value $c -Encoding UTF8 -NoNewline
Write-Host "Listo"
