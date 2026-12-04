# Verificador de estructura para archivos JS sin Node.
# Recorre el archivo ignorando cadenas y comentarios y comprueba que los
# delimitadores { } ( ) [ ] cierren en el orden correcto. Detecta los
# errores introducidos al editar bloques a mano.
# Escrito sin tipos .NET para funcionar en ConstrainedLanguage.

param(
    [Parameter(Mandatory = $true)][string]$Ruta
)

$ErrorActionPreference = 'Stop'
$texto = [string](Get-Content -LiteralPath $Ruta -Raw -Encoding UTF8)

# Pila con dos arrays paralelos: ConstrainedLanguage no permite Stack.
$pilaChar = @()
$pilaLin = @()
$tope = 0

$i = 0
$linea = 1
$n = $texto.Length
$falla = ""
# Ultimo caracter significativo (no espacio ni salto de linea). Se usa para
# distinguir una division de un literal de expresion regular.
$ultimo = ''

while ($i -lt $n) {
    $c = [string]$texto[$i]

    if ($c -eq "`n") { $linea++; $i++; continue }

    if ($c -eq '/') {
        $sig = ""
        if (($i + 1) -lt $n) { $sig = [string]$texto[$i + 1] }
        if ($sig -eq '/') {
            while ($i -lt $n) {
                if ([string]$texto[$i] -eq "`n") { break }
                $i++
            }
            continue
        }
        if ($sig -eq '*') {
            $i = $i + 2
            while ($i -lt $n) {
                if ([string]$texto[$i] -eq "`n") { $linea++ }
                if ([string]$texto[$i] -eq '*' -and ($i + 1) -lt $n -and [string]$texto[$i + 1] -eq '/') {
                    $i = $i + 2
                    break
                }
                $i++
            }
            continue
        }
        # Literal de expresion regular: solo cuando el caracter significativo
        # anterior no puede ser el final de un operando.
        if ("(,=:[!&|?{};+-*%~^<>".Contains($ultimo) -or $ultimo -eq '') {
            $i++
            $enClase = $false
            while ($i -lt $n) {
                $d = [string]$texto[$i]
                if ($d -eq [string][char]92) { $i = $i + 2; continue }
                if ($d -eq "`n") { $linea++; $i++; continue }
                if ($d -eq '[') { $enClase = $true; $i++; continue }
                if ($d -eq ']') { $enClase = $false; $i++; continue }
                if ($d -eq '/' -and -not $enClase) { $i++; break }
                $i++
            }
            $ultimo = '/'
            continue
        }
    }

    if ($c -eq "'" -or $c -eq '"') {
        $q = $c
        $i++
        while ($i -lt $n) {
            $d = [string]$texto[$i]
            if ($d -eq [string][char]92) { $i = $i + 2; continue }
            if ($d -eq "`n") { $linea++; $i++; continue }
            if ($d -eq $q) { $i++; break }
            $i++
        }
        $ultimo = $q
        continue
    }

    # Template literal: el contenido entre acentos graves es texto, pero las
    # interpolaciones ${ ... } SI son codigo y hay que recorrerlas. Sin esto
    # las llaves de `${x ? "a" : "b"}` desbalanceaban la pila.
    if ($c -eq [string][char]96) {
        $i++
        while ($i -lt $n) {
            $d = [string]$texto[$i]
            if ($d -eq [string][char]92) { $i = $i + 2; continue }
            if ($d -eq "`n") { $linea++; $i++; continue }
            if ($d -eq [string][char]96) { $i++; break }
            if ($d -eq '$' -and ($i + 1) -lt $n -and [string]$texto[$i + 1] -eq '{') {
                # Recorrer la interpolacion contando llaves anidadas. No se
                # interpretan cadenas ni regex aqui a proposito: un literal
                # como /'/g dentro de la interpolacion confundiria al escaner
                # y solo las llaves afectan al balance que se comprueba.
                $i = $i + 2
                $prof = 1
                while ($i -lt $n -and $prof -gt 0) {
                    $e = [string]$texto[$i]
                    if ($e -eq "`n") { $linea++ }
                    elseif ($e -eq '{') { $prof++ }
                    elseif ($e -eq '}') { $prof-- }
                    $i++
                }
                continue
            }
            $i++
        }
        $ultimo = '`'
        continue
    }

    if ($c -eq '{' -or $c -eq '(' -or $c -eq '[') {
        # Se escribe en la posicion `$tope`, no se concatena: tras un cierre
        # la pila se acorta pero el array conserva los elementos viejos, y
        # concatenar dejaria el nuevo elemento fuera del tope real.
        if ($tope -lt $pilaChar.Length) {
            $pilaChar[$tope] = $c
            $pilaLin[$tope] = $linea
        }
        else {
            $pilaChar = $pilaChar + $c
            $pilaLin = $pilaLin + $linea
        }
        $tope++
        $i++
        $ultimo = $c
        continue
    }

    if ($c -eq '}' -or $c -eq ')' -or $c -eq ']') {
        $esperado = ''
        if ($c -eq '}') { $esperado = '{' }
        if ($c -eq ')') { $esperado = '(' }
        if ($c -eq ']') { $esperado = '[' }

        if ($tope -eq 0) {
            $falla = "FALLA linea $linea : cierre '$c' sin apertura"
            break
        }
        $abierto = [string]$pilaChar[$tope - 1]
        $lineaAbierta = $pilaLin[$tope - 1]
        if ($abierto -ne $esperado) {
            $falla = "FALLA linea $linea : se cerro '$c' pero se esperaba cierre de '$abierto' (abierto en linea $lineaAbierta)"
            break
        }
        $tope--
        $i++
        $ultimo = $c
        continue
    }

    if (-not [char]::IsWhiteSpace($texto[$i])) { $ultimo = $c }
    $i++
}

if ($falla -eq "" -and $tope -gt 0) {
    $falla = "FALLA: quedaron $tope delimitadores sin cerrar (el mas reciente: '$($pilaChar[$tope-1])' en linea $($pilaLin[$tope-1]))"
}

if ($falla -ne "") {
    Write-Output $falla
    exit 1
}

Write-Output ("OK {0} · {1} lineas · delimitadores balanceados" -f (Split-Path $Ruta -Leaf), $linea)
exit 0
