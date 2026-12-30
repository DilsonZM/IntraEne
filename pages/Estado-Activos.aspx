<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es" class="arrancando">
<head>
    <meta charset="utf-8">
    <title>Gestión integral de flota</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <meta name="theme-color" content="#063b47">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.80" rel="stylesheet">
    <link href="../css/estado-activos.css?v=17.80" rel="stylesheet">
    <link href="../css/flota.css?v=17.80" rel="stylesheet">
    <link href="../css/reportar-movimiento.css?v=17.80" rel="stylesheet">
    <link href="../css/cabecera-global.css?v=17.80" rel="stylesheet">
    <link href="../css/menu-global.css?v=17.80" rel="stylesheet">
    <link href="../css/panel-admin.css?v=17.80" rel="stylesheet">
    <link href="../css/buscador-global.css?v=17.80" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <meta name="apple-mobile-web-app-title" content="Estado de Activos">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <style>
    /* v17.76 — arranque determinista: la página está oculta hasta que JS
       resuelve la ruta (vista/modo) y pinta la sección correcta. Evita el
       destello de la estructura anterior en la carga o recarga directa. */
    html.arrancando #fleet-app-v1,
    html.arrancando #ea-ficha,
    html.arrancando #ea-vista { display: none !important; }
    html.arrancando #ea-skeleton { display: block; }
    /* v17.76 — en modalidad campo el menú interno nunca se pinta. */
    html[data-rd-modo="campo"] #fleet-app-v1 .app-nav { display: none !important; }
    html[data-rd-modo="campo"] #fleet-app-v1 .app-shell { grid-template-columns: minmax(0, 1fr); }
    #ea-skeleton { display: none; padding: 16px 18px; }
    #ea-skeleton .kpi-row { display: grid; grid-template-columns: repeat(4, minmax(0,1fr)); gap: 10px; margin-bottom: 14px; }
    #ea-skeleton .kpi { height: 64px; border-radius: 9px; background: #eef3f4; }
    #ea-skeleton .ln { height: 14px; border-radius: 6px; background: #eef3f4; margin-bottom: 9px; }
    #ea-skeleton .ln.w40 { width: 40%; }
    #ea-skeleton .ln.w70 { width: 70%; }
    #ea-skeleton .ln.w90 { width: 90%; }
    #ea-skeleton .panel { height: 190px; border-radius: 9px; background: #eef3f4; }
    #ea-skeleton .hint { margin-top: 10px; font-size: 12px; color: #64777a; }
    </style>
</head>
<body class="ea-body">

<!-- ==================== ENCABEZADO BLANCO (estático inicial) ==========
     Se muestra desde el primer pintado para que nunca aparezca una pantalla
     vacía. CabeceraGlobal.montar() lo sustituye por el componente real en el
     mismo nodo (mismo id de contenedor), sin duplicar encabezados. -->
<header class="rd-app-head" id="cg-head-static" role="banner">
    <button type="button" class="rd-app-menu" aria-label="Abrir menú" aria-expanded="false"
            aria-controls="cg-drawer"><i class="fas fa-bars" aria-hidden="true"></i></button>
    <div class="rd-app-marca">
        <span class="rd-app-logo" aria-hidden="true"><i class="fas fa-water"></i></span>
        <span class="rd-app-marca-txt" id="cg-st-titulo">Gestión integral de flota</span>
    </div>
    <button type="button" class="rd-app-refrescar" aria-label="Actualizar datos"
            title="Actualizar datos"><svg viewBox="0 0 24 24" width="18" height="18"
            aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2"
            stroke-linecap="round" stroke-linejoin="round"><path d="M20 11a8 8 0 1 0-2.3 5.7"/>
            <path d="M20 4v7h-7"/></svg></button>
    <span class="rd-conexion" role="status" aria-live="polite">
        <i class="rd-conexion-dot" aria-hidden="true"></i><span id="cg-st-conexion">En línea</span></span>
</header>
<script>
/* Título del encabezado antes de que cargue el módulo de cabecera. */
(function () {
    var campo = false;
    try { campo = new URL(window.location.href).searchParams.get("modo") === "campo"; } catch (e) {}
    var t = document.getElementById("cg-st-titulo");
    if (t) t.textContent = campo ? "Reportar movimiento" : "Gestión integral de flota";
}());
</script>

<div class="ea-wrap">

    <!-- ==================== ESQUELETO DE CARGA ==================== -->
    <div id="ea-skeleton" aria-hidden="true">
        <div class="kpi-row">
            <div class="kpi"></div><div class="kpi"></div><div class="kpi"></div><div class="kpi"></div>
        </div>
        <div class="ln w40"></div>
        <div class="ln w70"></div>
        <div class="panel"></div>
        <p class="hint" id="ea-skeleton-hint">Cargando la vista…</p>
    </div>

    <div id="fleet-app-v1" hidden>
        <div class="app-shell">
            <nav class="app-nav" aria-label="M&oacute;dulos de gesti&oacute;n de flota"></nav>
            <main id="fleet-content-v1" aria-live="polite"></main>
        </div>
    </div>

    <!-- ==================== FICHA DE TRAZABILIDAD ======================== -->
    <div id="ea-ficha" hidden>

        <p style="margin:0 0 10px;">
            <button type="button" class="ea-btn" id="ea-volver-lista">
                <i class="fas fa-arrow-left" aria-hidden="true"></i> Volver a la gesti&oacute;n de flota
            </button>
        </p>

        <section class="ea-card">
            <div class="ea-ficha-head">
                <div>
                    <h2 class="ea-ficha-cod" id="ea-f-cod">&mdash;</h2>
                    <p class="ea-ficha-tipo" id="ea-f-tipo"></p>
                </div>
                <div>
                    <button type="button" class="ea-btn" id="ea-f-cond-btn" hidden>
                        <i class="fas fa-clipboard-check" aria-hidden="true"></i>
                        Registrar condici&oacute;n t&eacute;cnica
                    </button>
                </div>
            </div>
            <p class="ea-msg is-info" id="ea-f-actualizado"></p>

            <div class="ea-ficha-4">
                <div class="ea-f4">
                    <div class="ea-f4-k">Ubicaci&oacute;n f&iacute;sica</div>
                    <div class="ea-f4-v" id="ea-f4-ubic">&mdash;</div>
                    <div class="ea-f4-s" id="ea-f4-ubic-s"></div>
                </div>
                <div class="ea-f4">
                    <div class="ea-f4-k">Condici&oacute;n t&eacute;cnica</div>
                    <div class="ea-f4-v" id="ea-f4-cond">&mdash;</div>
                    <div class="ea-f4-s" id="ea-f4-cond-s"></div>
                </div>
                <div class="ea-f4">
                    <div class="ea-f4-k">Situaci&oacute;n de montaje</div>
                    <div class="ea-f4-v" id="ea-f4-mont">&mdash;</div>
                    <div class="ea-f4-s" id="ea-f4-mont-s"></div>
                </div>
                <div class="ea-f4">
                    <div class="ea-f4-k">Estado operativo</div>
                    <div class="ea-f4-v" id="ea-f4-op">&mdash;</div>
                    <div class="ea-f4-s" id="ea-f4-op-s"></div>
                </div>
            </div>
        </section>

        <section class="ea-card">
            <h2>Recorrido del componente</h2>
            <p class="ea-msg is-info">Los hitos son eventos reales. Una bomba puede omitir etapas o repetir ciclos de reparaci&oacute;n.</p>
            <div id="ea-rec"></div>
            <div class="ea-foco" id="ea-foco"></div>
        </section>

        <section class="ea-card">
            <h2>Indicadores de tiempo</h2>
            <div class="ea-ind" id="ea-ind-tiempos"></div>
        </section>

        <section class="ea-card">
            <h2>Historial consolidado</h2>
            <div class="ea-hist-filtros" id="ea-hist-filtros" role="group" aria-label="Filtros del historial"></div>
            <div class="ea-hist" id="ea-hist"></div>
            <p class="ea-vacio" id="ea-hist-vacio" hidden>Sin eventos registrados para este filtro.</p>
        </section>
    </div>

    <p class="ea-pie" style="margin:20px 0 0;text-align:center;font-size:11.5px;color:#64748b;">
        <strong>Uso interno</strong> &middot; Gerencia de Activos El&eacute;ctricos
    </p>
</div>

<!-- ============================ DIALOGO CONDICION ============================ -->
<dialog class="ea-dlg" id="ea-dlg" aria-labelledby="ea-dlg-tit">
    <h2 id="ea-dlg-tit">Registrar condici&oacute;n t&eacute;cnica</h2>
    <p class="sub" id="ea-dlg-sub"></p>
    <p class="ea-msg is-info" id="ea-dlg-ubic"></p>

    <label class="ea-campo">Equipo
        <input type="text" id="ea-d-equipo" readonly>
    </label>
    <label class="ea-campo">Condici&oacute;n anterior
        <input type="text" id="ea-d-ant" readonly>
    </label>
    <label class="ea-campo">Tipo de evento
        <select id="ea-d-evento"></select>
    </label>
    <label class="ea-campo">Condici&oacute;n nueva
        <select id="ea-d-cond"></select>
    </label>
    <label class="ea-campo">Fecha y hora efectiva
        <input type="datetime-local" id="ea-d-fecha">
    </label>
    <label class="ea-campo">Orden de trabajo <em style="font-weight:400;color:#6a8296;">(opcional)</em>
        <input type="text" id="ea-d-ot" maxlength="60" autocomplete="off">
    </label>
    <label class="ea-campo">Observaciones <em style="font-weight:400;color:#6a8296;">(opcional)</em>
        <textarea id="ea-d-obs" maxlength="400"></textarea>
    </label>

    <p class="ea-dlg-msg is-info" id="ea-dlg-msg" role="alert" hidden></p>

    <div class="ea-dlg-acc">
        <button type="button" class="ea-btn" id="ea-d-cancelar">Cancelar</button>
        <button type="button" class="ea-btn is-primary" id="ea-d-guardar">Registrar</button>
    </div>
</dialog>

<script>
/* v17.76 — resolución determinista de la ruta ANTES de pintar.
   Se ejecuta en línea, inmediatamente después del contenido y antes de los
   módulos grandes. Deja `html.arrancando` con la vista correcta visible; si
   algo falla, retira la clase para que nunca quede una pantalla en blanco. */
(function () {
    var q = {};
    try {
        var u = new URL(window.location.href);
        u.searchParams.forEach(function (v, k) { q[k.toLowerCase()] = v; });
    } catch (e) { /* respaldo */ }
    var vista = (q.vista || "down").toLowerCase();
    var campo = (q.modo || "").toLowerCase() === "campo";
    document.documentElement.setAttribute("data-rd-vista", vista);
    document.documentElement.setAttribute("data-rd-modo", campo ? "campo" : "gestion");
    /* El contenedor arranca ya en la forma solicitada: sin menú interno en
       campo, sin skeleton en gestión cuando JS está listo. */
    setTimeout(function () {
        var h = document.documentElement;
        if (h.classList.contains("arrancando")) {
            h.classList.remove("arrancando");
            var f = document.getElementById("fleet-app-v1");
            if (f) f.hidden = false;
        }
    }, 4000);
}());
</script>
<script src="../js/config.js?v=17.80"></script>
<script src="../js/montaje-core.js?v=17.80"></script>
<script src="../js/montaje-repo.js?v=17.80"></script>
<script src="../js/env.js?v=17.80"></script>
<script src="../js/sharepoint-api.js?v=17.80"></script>
<script src="../js/situacion-equipo.js?v=17.80"></script>
<script src="../js/eventos-condicion.js?v=17.80"></script>
<script src="../js/trazabilidad.js?v=17.80"></script>
<script src="../js/estado-activos.js?v=17.80"></script>
<script src="../js/xlsx-escritor.js?v=17.80"></script>
<script src="../js/flota-core.js?v=17.80"></script>
<script src="../js/menu-global.js?v=17.80"></script>
<script src="../js/cabecera-global.js?v=17.80"></script>
<script src="../js/panel-admin.js?v=17.80"></script>
<script src="../js/movimiento-form-html.js?v=17.80"></script>
<script src="../js/movimiento-comandos.js?v=17.80"></script>
<script src="../js/ubicacion-fisica.js?v=17.80"></script>
<script src="../js/reportar-movimiento.js?v=17.80"></script>
<script src="../js/flota-vista.js?v=17.80"></script>
</body>
</html>







