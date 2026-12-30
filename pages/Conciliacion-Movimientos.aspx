<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>Conciliación de movimientos — Sistema de Bombeo</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <meta name="theme-color" content="#007970">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.88" rel="stylesheet">
    <link href="../css/reportar-movimiento.css?v=17.88" rel="stylesheet">
    <link href="../css/menu-global.css?v=17.88" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <link rel="apple-touch-icon" sizes="180x180" href="../img/apple-touch-icon.png?v=17.88">

    <script src="../js/config.js?v=17.88"></script>
    <script src="../js/env.js?v=17.88"></script>
    <script src="../js/montaje-core.js?v=17.88"></script>
    <script src="../js/montaje-repo.js?v=17.88"></script>
    <script src="../js/sharepoint-api.js?v=17.88"></script>
    <script src="../js/situacion-equipo.js?v=17.88"></script>
    <script src="../js/menu-global.js?v=17.88"></script>
    <script src="../js/cabecera-global.js?v=17.88"></script>
    <script>
    (function () {
        try {
            if (window.CabeceraGlobal && window.CabeceraGlobal.montar) {
                window.CabeceraGlobal.montar({ titulo: "Conciliación de movimientos", soloDrawer: true });
            }
        } catch (e) { /* el menú nunca debe romper la página */ }
    }());
    </script>
    <script src="../js/conciliacion-movimientos.js?v=17.88"></script>
</head>
<body class="rm-body">

    <header class="rm-topbar">
        <div class="rm-topbar-in">
            <div class="rm-marca">
                <a class="rm-logo" href="Acceso-Bombeo.aspx" aria-label="Sistema de Bombeo">
                    <svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor"
                         stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <path d="M12 2C10 5 4.8 10 4.8 14.1a7.2 7.2 0 1 0 14.4 0C19.2 10 14 5 12 2Z"/>
                        <path d="M8.6 14.2q.3 3.1 3.4 3.6"/>
                    </svg>
                </a>
                <a class="rm-nombre" href="Acceso-Bombeo.aspx">Sistema de Bombeo</a>
                <span class="rm-depto">Mina Cerrejón · Superintendencia de Energía</span>
            </div>
            <div class="rm-acciones-top">
                <button type="button" class="rm-menu-btn" data-cg-menu-btn
                        aria-label="Abrir menú" aria-haspopup="dialog" aria-expanded="false"
                        aria-controls="cg-drawer"><i class="fas fa-bars" aria-hidden="true"></i></button>
                <a class="rm-volver" href="Reportar-Movimiento.aspx">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                     stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <path d="M19 12H5M11 6l-6 6 6 6"/>
                </svg>
                    Volver a Reportar movimiento
                </a>
            </div>
        </div>
    </header>

    <main class="rm-wrap">

        <div class="rm-heading">
            <div>
                <h1 class="rm-titulo">Conciliación de movimientos</h1>
                <p class="rm-sub">Operaciones que quedaron sin cerrar. Verifica, completa el
                    histórico o cancela si no se aplicó. Cada acción queda trazada.</p>
            </div>
            <button type="button" class="rm-btn is-sec" id="cc-refrescar">Refrescar</button>
        </div>

        <p class="rm-aviso is-warn" id="cc-permiso" hidden role="alert"></p>
        <p class="rm-msg is-info" id="cc-msg" hidden></p>

        <section class="rm-card" id="cc-resumen" style="padding:16px 20px;margin-bottom:16px;"></section>

        <section class="rm-card" id="cc-lista" style="padding:8px 16px 16px;overflow-x:auto;">
            <p class="rm-hint">Leyendo…</p>
        </section>

        <footer class="rm-pie">
            <div class="rm-pie-nota">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                     stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <circle cx="12" cy="12" r="9"/><path d="M12 11v5m0-9v.6"/>
                </svg>
                <span>Uso interno · no libera reservas ajenas ni sobrescribe movimientos posteriores</span>
            </div>
            <span>Gerencia de Activos Eléctricos</span>
        </footer>
    </main>

    <dialog class="rm-dlg" id="cc-dlg" aria-labelledby="cc-dlg-tit" style="width:min(560px,94vw);">
        <button type="button" class="rm-dlg-close" id="cc-dlg-cerrar" aria-label="Cerrar">×</button>
        <h2 id="cc-dlg-tit">Movimiento</h2>
        <p class="rm-dlg-sub" id="cc-dlg-sub"></p>
        <div id="cc-dlg-cuerpo"></div>
        <p class="rm-msg is-info" id="cc-dlg-msg" hidden role="status"></p>
        <div class="rm-dlg-acc" id="cc-dlg-acc"></div>
    </dialog>

<script src="../js/conciliacion-vista.js?v=17.88"></script>
</body>
</html>


