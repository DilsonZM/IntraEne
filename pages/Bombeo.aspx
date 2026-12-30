<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>Sistema de Bombeo — Superintendencia de Energía | Mina Cerrejón</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../lib/bootstrap-icons/bootstrap-icons.css" rel="stylesheet">
    <link rel="stylesheet" href="../lib/animate/animate.min.css">
    <link rel="stylesheet" href="../lib/leaflet/leaflet.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../lib/sweetalert2/sweetalert2.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.78" rel="stylesheet">
    <link href="../css/doc-explorer.css?v=17.78" rel="stylesheet">
    <link href="../css/menu-global.css?v=17.78" rel="stylesheet">

    <!-- Favicon: E de Energía. `apple-touch-icon` apunta al PNG OPACO de
         180x180 (colorType 2, sin alfa): iOS no admite transparencia y un PNG
         con alfa se dibuja con fondo negro al agregarlo a la pantalla de
         inicio. -->
    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <link rel="apple-touch-icon" sizes="180x180" href="../img/apple-touch-icon.png?v=17.78">

    <!-- ============================================================
         PWA (iOS / iPadOS / Android / escritorio)
         ------------------------------------------------------------
         `crossorigin="use-credentials"` es OBLIGATORIO: SharePoint exige la
         cookie de sesión corporativa también para los recursos estáticos.
         Sin él, Safari pide el .json sin credenciales y recibe la redirección
         al login, con lo que el manifiesto se descarta.
         Las meta de Apple van ESTÁTICAS en el <head> inicial; inyectadas por
         JS más tarde, Safari las ignora.
         ============================================================ -->
    <link rel="manifest" href="manifest-registro-diario.json?v=17.78" crossorigin="use-credentials">
    <meta name="application-name" content="Sistema de Bombeo">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-title" content="Sistema de Bombeo">
    <meta name="apple-mobile-web-app-status-bar-style" content="default"></head>
<body>
    <div id="spinner" class="bg-white position-fixed translate-middle w-100 vh-100 top-50 start-50 d-flex align-items-center justify-content-center" style="display:none;">
        <div class="spinner-border text-primary" style="width: 3rem; height: 3rem;" role="status"></div>
    </div>

    <div class="container-fluid header-top">
        <div class="container">
            <div class="topbar px-0 py-2 d-none d-lg-block" style="height: 45px;">
                <div class="row gx-0 align-items-center h-100">
                    <div class="col-lg-8 text-center text-lg-start mb-lg-0">
                        <div class="d-flex flex-wrap">
                            <div class="border-end border-primary pe-3"><span class="text-muted small"><i class="fas fa-industry text-primary me-2"></i>Mina Cerrejón — La Guajira, Colombia</span></div>
                            <div class="ps-3"><span class="text-muted small"><i class="fas fa-shield-alt text-primary me-2"></i>Uso interno</span></div>
                        </div>
                    </div>
                    <div class="col-lg-4 text-center text-lg-end"><span class="text-muted small topbar-usuario" data-usuario-header title="Intranet corporativa"><i class="fas fa-user-circle text-primary me-2"></i><span data-usuario-nombre>Intranet corporativa</span></span></div>
                </div>
            </div>
            <div class="nav-bar px-0 py-lg-0">
                <nav class="navbar navbar-expand-lg navbar-light">
                    <a href="../Inicio.aspx" class="navbar-brand">
                        <img src="../img/LOGO_wrhite.jpg" alt="Cerrejón - Superintendencia de Energía" class="logo-header">
                    </a>
                    <button type="button" class="rm-menu-btn me-2" data-cg-menu-btn aria-label="Abrir menú" title="Menú de la app"><i class="fas fa-bars" aria-hidden="true"></i></button>
                    <button class="navbar-toggler" type="button" data-bs-toggle="collapse" data-bs-target="#navbarCollapse"><span class="fa fa-bars"></span></button>
                    <div class="collapse navbar-collapse" id="navbarCollapse">
                        <div class="navbar-nav mx-auto">
                            <a href="../Inicio.aspx" class="nav-item nav-link">Inicio</a>
                            <a href="Nosotros.aspx" class="nav-item nav-link">Nosotros</a>
                            <div class="nav-item dropdown">
                                <a href="#" class="nav-link active" data-bs-toggle="dropdown"><span class="dropdown-toggle">Sistemas</span></a>
                                <div class="dropdown-menu">
                                    <a href="Sistemas.aspx" class="dropdown-item">Visión general</a>
                                    <a href="Equipos-Electricos.aspx" class="dropdown-item">Equipos Eléctricos</a>
                                    <a href="Redes-y-Subestaciones.aspx" class="dropdown-item">Redes y Subestaciones</a>
                                    <a href="Servipit.aspx" class="dropdown-item">Servipit</a>
                                    <a href="Bombeo.aspx" class="dropdown-item">Sistema de Bombeo</a>
                                    <a href="Suministro-de-Energia.aspx" class="dropdown-item">Suministro de Energía</a>
                                </div>
                            </div>
                            <a href="Documental.aspx" class="nav-item nav-link">Gestión Documental</a>
                            <a href="Indicadores.aspx" class="nav-item nav-link">Indicadores</a>
                            <a href="Seguridad.aspx" class="nav-item nav-link">Seguridad</a>
                            <a href="Contactos.aspx" class="nav-item nav-link">Contactos</a>
                        </div>
                    </div>
                </nav>
            </div>
        </div>
    </div>

    <section class="hero-section" style="min-height: 280px;">
        <div class="carousel-caption">
            <div class="container">
                <div class="row">
                    <div class="col-lg-8">
                        <h4 style="color: var(--color-primary-light); letter-spacing: 2px; text-transform: uppercase;">Unidad de Proceso · Sistemas de Bombeo</h4>
                        <h1 class="text-white mb-3" style="font-size: 2.4rem;">Sistema de Bombeo</h1>
                        <p class="text-white mb-0 fs-5">Mapa operativo, documentación técnica y estado de las estaciones de bombeo</p>
                    </div>
                </div>
            </div>
        </div>
    </section>

    <section class="section">
        <div class="container">
            <!-- NAVEGACIÓN PRINCIPAL DEL SISTEMA DE BOMBEO
                 Barra horizontal de 5 destinos, en este orden:
                   Mapa · Monitoreo Bombas · Reporte Sistema · Documentos · Acceso App

                 «Torres de llenado» YA NO es un destino de esta barra: pasa a
                 ser una CATEGORÍA dentro del mapa (barra flotante sobre el
                 lienzo), junto con Líneas Principales, Incendios y Pozos.

                 Cada destino tiene su naturaleza:
                   · Mapa / Documentos  -> cambian de PANEL dentro de esta página.
                   · Monitoreo Bombas   -> navega a otra vista (matriz).
                   · Reporte Sistema    -> abre el MISMO reporte que el botón
                     «Reporte» del mapa, sin salir de la página.
                   · Acceso App         -> enlace de salida.

                 Se distinguen con `data-tab` (panel) y `data-accion` (acción
                 o navegación), para que `initSistemaTabs()` no intente
                 conmutar paneles con botones que no los cambian. -->
            <nav class="bombeo-tabs" aria-label="Secciones del Sistema de Bombeo">
                <button class="bombeo-tab active" data-tab="disponibilidad" aria-current="page">
                    <svg class="bombeo-tab-icono" viewBox="0 0 24 24" fill="none" stroke="currentColor"
                         stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <path d="M9 4.5L3.5 6.8v12.7L9 17.2l6 2.3 5.5-2.3V4.5L15 6.8 9 4.5z"/>
                        <path d="M9 4.5v12.7M15 6.8v12.7"/>
                    </svg>
                    Mapa
                </button>
                <!-- MONITOREO DE BOMBAS: la matriz «Reporte Base Monitoreo».
                     Es otra vista (Registro-Diario.aspx en modo matriz), no un
                     panel de esta página: por eso es un enlace y no un
                     `data-tab`. Se reutiliza su ruta y su comportamiento
                     reales; no se crea una vista nueva. -->
                <a class="bombeo-tab bombeo-tab-enlace" href="Registro-Diario.aspx?modo=matriz">
                    <svg class="bombeo-tab-icono" viewBox="0 0 24 24" fill="none" stroke="currentColor"
                         stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <rect x="3.5" y="4.5" width="17" height="15" rx="2"/>
                        <path d="M3.5 9.5h17M9 9.5v10M3.5 14.5h17"/>
                    </svg>
                    Monitoreo Bombas
                </a>

                <!-- REPORTE SISTEMA: abre EXACTAMENTE el mismo reporte que el
                     botón «Reporte» del mapa (el modal de reporte operativo de
                     líneas de bombeo). No se crea otro reporte ni otra vista:
                     se delega en la misma acción, `ReporteBombeo.abrir()`. -->
                <button class="bombeo-tab" type="button" data-accion="reporte-sistema">
                    <svg class="bombeo-tab-icono" viewBox="0 0 24 24" fill="none" stroke="currentColor"
                         stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <path d="M6 3.5h8l4 4v13H6z"/>
                        <path d="M14 3.5v4h4M9 12h6M9 15.5h6M9 8.5h2"/>
                    </svg>
                    Reporte Sistema
                </button>

                <!-- ESTADO ACTIVOS: acceso directo al reporte consolidado del
                     inventario de bombas (instaladas y en proyecto). Todavía
                     no existe la vista: el clic abre un modal que explica qué
                     hará. Se marca `data-accion` para que el conmutador de
                     paneles no lo trate como pestaña. -->
                <button class="bombeo-tab" type="button" data-accion="estado-activos">
                    <svg class="bombeo-tab-icono" viewBox="0 0 24 24" fill="none" stroke="currentColor"
                         stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <rect x="3.5" y="4.5" width="17" height="15" rx="2"/>
                        <path d="M3.5 9.5h17"/>
                        <path d="M7.5 13.5h3M7.5 16.5h6M14 13.5h2.5"/>
                    </svg>
                    Estado Activos
                </button>

                <button class="bombeo-tab" data-tab="documentos">
                    <svg class="bombeo-tab-icono" viewBox="0 0 24 24" fill="none" stroke="currentColor"
                         stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <path d="M3.5 7.5a2 2 0 0 1 2-2h4l2 2.5h7a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2h-13a2 2 0 0 1-2-2v-10.5z"/>
                    </svg>
                    Documentos
                </button>

                <!-- ACCESO A LA APP DE CAPTURA.
                     Va como ENLACE, no como pestaña: no cambia de panel dentro
                     de esta página, navega a otra vista. Mezclarlo con los
                     `data-tab` habría dejado una pestaña que no responde al
                     clic de pestaña. Mismo lenguaje visual que las pestañas
                     para que la barra se lea como una sola unidad. -->
                <a class="bombeo-tab bombeo-tab-enlace" href="Acceso-Bombeo.aspx">
                    <svg class="bombeo-tab-icono" viewBox="0 0 24 24" fill="none" stroke="currentColor"
                         stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <rect x="6.5" y="2.5" width="11" height="19" rx="2.5"/>
                        <path d="M11 18.5h2"/>
                        <path d="M12 6.5v5M9.8 9.2 12 11.4l2.2-2.2"/>
                    </svg>
                    Acceso App
                </a>
            </nav>

            <!-- Panel: Mapa del sistema (visible por defecto) -->
            <div class="sistema-panel" data-panel="disponibilidad" style="display:block;">
                <div id="estaciones-mapa" class="mapa-operacional" data-sistema="bombeo" style="margin-top:16px;"></div>
            </div>

            <!-- Panel: Documentos
                 El contenido lo pinta js/doc-explorer.js (módulo compartido con
                 Redes y Subestaciones, Equipos y Suministro). Los `id` legados
                 `bombeo-tree` / `bombeo-content` se conservan porque el módulo
                 los reconoce y así no hay que tocar más marcado. -->
            <div class="sistema-panel" data-panel="documentos" style="display:none;">
                <div class="dx-layout" style="margin-top:24px;">
                    <aside class="dx-tree" id="doc-tree" data-sistema="bombeo"></aside>
                    <main class="dx-content" id="doc-content"></main>
                </div>
            </div>
        </div>
    </section>

    <footer class="footer">
        <div class="container">
            <div class="row g-5">
                <div class="col-lg-4">
                    <img src="../img/LOGO_wrhite.jpg" alt="Cerrejón" class="logo-footer">
                    <div class="footer-brand">Superintendencia de Energía</div>
                    <div class="footer-sub mb-3">Mina Cerrejón</div>
                    <p>Información, herramientas y conocimiento para apoyar una operación segura, confiable y eficiente</p>
                    <p class="small text-muted mb-0"><i class="fas fa-shield-alt me-2"></i>Uso interno — Energía</p>
                </div>
                <div class="col-lg-4">
                    <h5>Navegación</h5>
                    <ul class="list-unstyled">
                        <li><a href="../Inicio.aspx">Inicio</a></li>
                        <li><a href="Nosotros.aspx">Nosotros</a></li>
                        <li><a href="Sistemas.aspx">Sistemas</a></li>
                        <li><a href="Bombeo.aspx">Sistema de Bombeo</a></li>
                        <li><a href="Documental.aspx">Gestión Documental</a></li>
                        <li><a href="Indicadores.aspx">Indicadores</a></li>
                        <li><a href="Seguridad.aspx">Seguridad</a></li>
                        <li><a href="Contactos.aspx">Contactos</a></li>
                    </ul>
                </div>
                <div class="col-lg-4">
                    <h5>Información</h5>
                    <p class="small">Esta intranet es un espacio de uso interno destinado a la gestión de información técnica, documental y operativa de la Superintendencia de Energía</p>
                </div>
            </div>
        </div>
        <div class="footer-bottom">
            <div class="container">
                <div class="row">
                    <div class="col-md-6 text-center text-md-start"><span>© Superintendencia de Energía — Mina Cerrejón. Uso interno.</span></div>
                    <div class="col-md-6 text-center text-md-end"><span>Versión Desarrollo — Intranet</span></div>
                </div>
            </div>
        </div>
    </footer>

    <a href="#" class="btn btn-primary btn-lg-square back-to-top" style="position:fixed; right:30px; bottom:30px; z-index:99;"><i class="fa fa-arrow-up"></i></a>

    <script src="../lib/jquery/jquery.min.js"></script>
    <script src="../lib/bootstrap/bootstrap.bundle.min.js"></script>
    <script src="../lib/wow/wow.min.js"></script>
    <script src="../lib/leaflet/leaflet.js"></script>
    <script src="../lib/chartjs/chart.umd.min.js"></script>
    <script src="../js/config.js?v=17.78"></script>
    <script src="../js/env.js?v=17.78"></script>
    <script src="../js/sharepoint-api.js?v=17.78"></script>
    <!-- Datos del INFORME DE INSPECCIÓN del booster 5000920021
         (2922-183-LMN01-ST-EST-01-ANX-02-002-R0), transcritos del PDF.
         Va antes de app.js para que window.BOOSTER_INSPECCION exista cuando
         el mapa se inicializa. Sin este archivo el marcador del booster no
         aparece; no hay cifras simuladas. -->
    <script src="../js/booster-inspeccion.js?v=17.78"></script>
    <script src="../lib/sweetalert2/sweetalert2.all.min.js"></script>
    <script src="../js/sync.js?v=17.78"></script>
    <script src="../js/curvas-secado.js?v=17.78"></script>
    <script src="../js/reporte.js?v=17.78"></script>
    <script src="../js/app.js?v=17.78"></script>
    <script src="../js/mapa-offline.js?v=17.78"></script>
    <script src="../js/doc-explorer.js?v=17.78"></script>
<script src="../js/menu-global.js?v=17.78"></script>
<script src="../js/cabecera-global.js?v=17.78"></script>
<script>
/* v17.78 — menú lateral global compartido. La página conserva su
   cabecera y sus controles del mapa: aquí solo se monta el cajón. */
(function () {
    try {
        if (window.CabeceraGlobal && window.CabeceraGlobal.montar) {
            window.CabeceraGlobal.montar({ titulo: "Mapa de bombeo", soloDrawer: true });
        }
    } catch (e) { /* el menú nunca debe romper el mapa */ }
}());
</script>
    <script>
        /* Arranque del explorador documental COMPARTIDO. Bombeo es una página
           de pestañas: el panel de documentos arranca oculto, así que la carga
           (árbol, tarjetas, archivos) se difiere a la primera vez que se abre
           la pestaña «Documentos». Si el usuario entra directamente con
           `?tab=documentos`, `init` detecta el panel visible y carga en el acto. */
        document.addEventListener("DOMContentLoaded", function () {
            if (window.DocExplorer) DocExplorer.init({ sistema: "bombeo" });
        });
    </script>
</body>
</html>


