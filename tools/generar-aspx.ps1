<#
=====================================================================
 generar-aspx.ps1 - Genera las paginas .aspx de la intranet
=====================================================================

Normaliza las 11 paginas del proyecto:

    Inicio.aspx                 <- portada (raiz)
    pages/*.aspx                <- 10 paginas interiores

Es una operacion IDEMPOTENTE: toma los .aspx actuales como origen y
los deja en forma canonica. Tras la migracion el HTML ya no existe.

REGLAS que aplica (no cambiar sin revisar):

 1. RUTAS RELATIVAS. Nada de <base> ni rutas absolutas /sites/...
    Los recursos (css/, js/, lib/, img/) y los enlaces entre paginas
    quedan igual que en el HTML original. Asi la app funciona en
    cualquier subcarpeta de SiteAssets.

 2. UTF-8 CON BOM. SharePoint puede servir el .aspx sin cabecera de
    charset y el navegador lo lee como Latin-1 ("Energia" con signos
    raros). El BOM fuerza UTF-8. NO eliminarlo.

 3. SOLO .aspx. Todos los href internos quedan en .aspx.

 4. FAVICON. Inserta el bloque del icono de pestana si no existe.

Uso (desde la raiz del proyecto):

    powershell -ExecutionPolicy Bypass -File tools\generar-aspx.ps1 -Version 9.1

El parametro -Version es OBLIGATORIO en la practica: fija el ?v= de los
scripts y del CSS. Si se omite, se usa el valor por defecto y las paginas
quedan con ESA version (el navegador sirve JS viejo). Subir la version
cada vez que se toque js/ o css/.

Nota: este archivo se guarda SIN BOM y sin acentos, a proposito. En
PowerShell 5.1 un archivo con acentos y sin BOM se lee como Latin-1 y
el script se rompe.
=====================================================================
#>

[CmdletBinding()]
param(
    # Version del cache-busting que se aplica a js/ y css/ en todas las
    # paginas. Subirla al modificar cualquier archivo de js/ o css/.
    [string]$Version = "9.1"
)

$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------
# 1. Tabla de paginas: origen -> destino
# ---------------------------------------------------------------
$paginas = @(
    @("Inicio.aspx",                      "Inicio.aspx"),
    @("pages/Nosotros.aspx",              "pages/Nosotros.aspx"),
    @("pages/Sistemas.aspx",              "pages/Sistemas.aspx"),
    @("pages/Bombeo.aspx",                "pages/Bombeo.aspx"),
    @("pages/Equipos-Electricos.aspx",    "pages/Equipos-Electricos.aspx"),
    @("pages/Redes-y-Subestaciones.aspx", "pages/Redes-y-Subestaciones.aspx"),
    @("pages/Suministro-de-Energia.aspx", "pages/Suministro-de-Energia.aspx"),
    @("pages/Servipit.aspx",            "pages/Servipit.aspx"),
    @("pages/Documental.aspx",            "pages/Documental.aspx"),
    @("pages/Indicadores.aspx",           "pages/Indicadores.aspx"),
    @("pages/Seguridad.aspx",             "pages/Seguridad.aspx"),
    @("pages/Contactos.aspx",             "pages/Contactos.aspx"),
    @("pages/Registro-Diario.aspx",       "pages/Registro-Diario.aspx"),
    @("pages/Estado-Activos.aspx",        "pages/Estado-Activos.aspx"),
    @("pages/Reportar-Movimiento.aspx",   "pages/Reportar-Movimiento.aspx"),
    @("pages/Conciliacion-Movimientos.aspx", "pages/Conciliacion-Movimientos.aspx")
@("pages/Telemetria.aspx",            "pages/Telemetria.aspx")
)

Write-Host ""
Write-Host "GENERADOR DE PAGINAS ASPX" -ForegroundColor Cyan
Write-Host ""

$generadas = 0
$avisos = 0
$manifiesto = @()
$manifiesto += "PAGINAS ASPX"
$manifiesto += ("Fecha: " + (Get-Date -Format "yyyy-MM-dd HH:mm:ss"))
$manifiesto += ""

foreach ($p in $paginas) {
    $origen  = [string]$p[0]
    $destino = [string]$p[1]

    if (-not (Test-Path $origen)) {
        Write-Host ("  [OMITIDO] no existe " + $origen) -ForegroundColor Yellow
        $avisos++
        continue
    }

    # Si el origen y el destino son el mismo archivo (ya migrado a .aspx),
    # se trabaja sobre una copia en memoria ($html) para no bloquear la
    # escritura. No hace falta ninguna bandera: Get-Content -Raw ya deja el
    # contenido en memoria antes de reescribir.

    $html = Get-Content -Raw -Path $origen -Encoding UTF8

    # ---- 1. Quitar la directiva ASP.NET si ya esta (se vuelve a poner al final) ----
    $html = $html -replace '<%@[^%]*%>\s*', ''

    # ---- 2. Corregir referencias a scripts obsoletos ----
    # env.js.bak fue un respaldo temporal: si queda referenciado, el script
    # real no se carga y los enlaces no se reescriben.
    $html = $html -replace 'env\.js\.bak', 'env.js'

    # ---- 2b. Versionado de los scripts y estilos ----
    # SharePoint cachea los .js y .css con fuerza. El query string obliga al
    # navegador a pedir la version nueva.
    #
    # IMPORTANTE: la version se toma del parametro -Version, NO se fija aqui.
    # Si se hardcodea, volver a ejecutar este script REVIERTE todas las
    # paginas a esa version y el navegador sirve JS viejo (paso una vez y
    # dejo la app sin mapa).
    #
    # Se hace con reemplazo LITERAL (no -replace): los $1 de un regex se
    # confunden con el </script> que sigue y rompen las comillas.
    $version = "?v=" + $Version
    $patronVersion = '\?v=[0-9]+(?:\.[0-9]+)*'

    foreach ($s in @("config", "env", "sharepoint-api", "app")) {
        foreach ($pre in @("js/", "../js/")) {
            # Quita CUALQUIER version previa (v=3.0, v=8.7, v=9.1...).
            $html = $html -replace ('src="' + [regex]::Escape($pre + $s + '.js') + $patronVersion + '">'), ('src="' + $pre + $s + '.js">')
            $html = $html -replace ('src="' + [regex]::Escape($pre + $s + '.js') + $patronVersion + '"'), ('src="' + $pre + $s + '.js"')
            # Aplica la version actual.
            $html = $html.Replace('src="' + $pre + $s + '.js"', 'src="' + $pre + $s + '.js' + $version + '"')
        }
        # Repara el cierre si quedo sin ">": .js?v=X"</script> -> .js?v=X"></script>
        $html = $html.Replace('.js' + $version + '"</script>', '.js' + $version + '"></script>')
    }

    # Estilos: mismo tratamiento para el CSS.
    foreach ($pre in @("css/", "../css/")) {
        $html = $html -replace ('href="' + [regex]::Escape($pre + 'energia.css') + $patronVersion + '"'), ('href="' + $pre + 'energia.css"')
        $html = $html.Replace('href="' + $pre + 'energia.css"', 'href="' + $pre + 'energia.css' + $version + '"')
    }

    # ---- 3. Normalizar enlaces internos a .aspx ----
    # Portada: index.html / Inicio.aspx -> Inicio.aspx
    $html = $html -replace 'href="((?:\.\./)*)(?:pages/)?[Ii]ndex\.html"', 'href="$1Inicio.aspx"'

    # Paginas de la carpeta pages/
    $html = $html -replace 'href="(\.\./)*pages/nosotros\.html"',             'href="$1pages/Nosotros.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/sistemas\.html"',             'href="$1pages/Sistemas.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/bombeo\.html"',               'href="$1pages/Bombeo.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/equipos-electricos\.html"',   'href="$1pages/Equipos-Electricos.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/redes-subestaciones\.html"',  'href="$1pages/Redes-y-Subestaciones.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/suministro-energia\.html"',   'href="$1pages/Suministro-de-Energia.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/servipit\.html"',            'href="$1pages/Servipit.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/documental\.html"',           'href="$1pages/Documental.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/indicadores\.html"',          'href="$1pages/Indicadores.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/seguridad\.html"',            'href="$1pages/Seguridad.aspx"'
    $html = $html -replace 'href="(\.\./)*pages/contactos\.html"',            'href="$1pages/Contactos.aspx"'

    # Mismo directorio (paginas dentro de pages/)
    $html = $html -replace 'href="nosotros\.html"',            'href="Nosotros.aspx"'
    $html = $html -replace 'href="sistemas\.html"',            'href="Sistemas.aspx"'
    $html = $html -replace 'href="bombeo\.html"',              'href="Bombeo.aspx"'
    $html = $html -replace 'href="equipos-electricos\.html"',  'href="Equipos-Electricos.aspx"'
    $html = $html -replace 'href="redes-subestaciones\.html"', 'href="Redes-y-Subestaciones.aspx"'
    $html = $html -replace 'href="suministro-energia\.html"',  'href="Suministro-de-Energia.aspx"'
    $html = $html -replace 'href="servipit\.html"',           'href="Servipit.aspx"'
    $html = $html -replace 'href="documental\.html"',          'href="Documental.aspx"'
    $html = $html -replace 'href="indicadores\.html"',         'href="Indicadores.aspx"'
    $html = $html -replace 'href="seguridad\.html"',           'href="Seguridad.aspx"'
    $html = $html -replace 'href="contactos\.html"',           'href="Contactos.aspx"'

    # Red de seguridad: cualquier .html interno que quede
    $html = $html -replace 'href="([^"]*?)\.html([^"]*)"', 'href="$1.aspx$2"'

    # ---- 3. Favicon (icono de la pestana) ----
    if ($html -notmatch 'rel="icon"') {
        $pre = "../img/"
        if ($destino -notlike "pages/*") { $pre = "img/" }
        $svg  = $pre + "favicon.svg"
        $png  = $pre + "favicon-32.png"
        $apple = $pre + "favicon-180.png"
        $favicon = "`r`n    <!-- Favicon: E de Energia -->" +
                   "`r`n    <link rel=`"icon`" type=`"image/svg+xml`" href=`"$svg`">" +
                   "`r`n    <link rel=`"alternate icon`" type=`"image/png`" sizes=`"32x32`" href=`"$png`">" +
                   "`r`n    <link rel=`"apple-touch-icon`" sizes=`"180x180`" href=`"$apple`">"
        $html = $html -replace '(?s)</head>', ($favicon + "`r`n</head>")
    }

    # ---- 4. Verificar que los scripts referenciados existan ----
    # Un <script src="js/env.js.bak"> a un archivo inexistente deja la app
    # sin su modulo de rutas: los enlaces no se reescriben y quedan rotas.
    foreach ($nombreJs in @("config.js", "env.js", "sharepoint-api.js", "app.js", "demo-data.js", "historial-data.js")) {
        $rutaJs = "js\" + $nombreJs
        if (-not (Test-Path -LiteralPath $rutaJs)) {
            Write-Host ("  [AVISO] falta js/" + $nombreJs) -ForegroundColor Red
            $avisos++
        }
    }

    # ---- 5. Directiva ASP.NET al inicio del archivo ----
    $html = '<%@ Page Language="C#" %>' + "`r`n" + $html

    # ---- 6. Guardar como UTF-8 CON BOM ----
    $dir = Split-Path $destino -Parent
    if ($dir) { if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null } }
    Set-Content -Path $destino -Value $html -Encoding UTF8 -NoNewline
    $manifiesto += $destino
    $generadas++
    Write-Host ("  OK  " + $destino) -ForegroundColor Green
}

$manifiesto += ""
$manifiesto += ("Total: " + $generadas + " paginas")
$manifiesto += "NO BORRAR EL BOM (3 primeros bytes EF BB BF) de los .aspx."

Set-Content -Path "tools\paginas-aspx.txt" -Value $manifiesto -Encoding UTF8

Write-Host ""
Write-Host ("Paginas procesadas: " + $generadas) -ForegroundColor Cyan
if ($avisos -gt 0) { Write-Host ("Avisos: " + $avisos) -ForegroundColor Yellow }
Write-Host ""
