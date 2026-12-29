<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>Gestion integral de flota - Estado de Activos</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <meta name="theme-color" content="#063b47">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.68" rel="stylesheet">
    <link href="../css/estado-activos.css?v=17.68" rel="stylesheet">
    <link href="../css/flota.css?v=17.68" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <meta name="apple-mobile-web-app-title" content="Estado de Activos">
    <meta name="apple-mobile-web-app-capable" content="yes">
</head>
<body class="ea-body">
<div class="ea-wrap">

    <!-- ==================== GESTION INTEGRAL DE FLOTA ==================== -->
    <div id="fleet-app-v1">
        <header class="app-header">
            <div class="eyebrow">UNIDAD DE PROCESO &middot; SISTEMAS DE BOMBEO</div>
            <h1>Gesti&oacute;n integral de flota</h1>
            <p>Superintendencia de Energ&iacute;a &middot; Mina Cerrej&oacute;n</p>
        </header>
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

<script src="../js/config.js?v=17.68"></script>
<script src="../js/env.js?v=17.68"></script>
<script src="../js/sharepoint-api.js?v=17.68"></script>
<script src="../js/situacion-equipo.js?v=17.68"></script>
<script src="../js/eventos-condicion.js?v=17.68"></script>
<script src="../js/trazabilidad.js?v=17.68"></script>
<script src="../js/estado-activos.js?v=17.68"></script>
<script src="../js/xlsx-escritor.js?v=17.68"></script>
<script src="../js/flota-core.js?v=17.68"></script>
<script src="../js/flota-vista.js?v=17.68"></script>
</body>
</html>
