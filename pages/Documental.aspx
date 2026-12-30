<%@ Page Language="C#" %>

<!DOCTYPE html>

<html lang="es">

<head>

    <meta charset="utf-8">

    <title>Gestión Documental — Superintendencia de Energía | Mina Cerrejón</title>

    <meta name="viewport" content="width=device-width, initial-scale=1.0">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">

    <link href="../lib/bootstrap-icons/bootstrap-icons.css" rel="stylesheet">

    <link rel="stylesheet" href="../lib/animate/animate.min.css">

    <link href="../css/bootstrap.min.css" rel="stylesheet">

    <link href="../lib/sweetalert2/sweetalert2.min.css" rel="stylesheet">

    <link href="../css/energia.css?v=17.88" rel="stylesheet">

    <link href="../css/doc-explorer.css?v=17.88" rel="stylesheet">



    <!-- Favicon: E de Energía -->

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">

    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">

    <link rel="apple-touch-icon" sizes="180x180" href="../img/favicon-180.png"></head>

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

                    <button class="navbar-toggler" type="button" data-bs-toggle="collapse" data-bs-target="#navbarCollapse"><span class="fa fa-bars"></span></button>

                    <div class="collapse navbar-collapse" id="navbarCollapse">

                        <div class="navbar-nav mx-auto">

                            <a href="../Inicio.aspx" class="nav-item nav-link">Inicio</a>

                            <a href="Nosotros.aspx" class="nav-item nav-link">Nosotros</a>

                            <div class="nav-item dropdown">

                                <a href="#" class="nav-link" data-bs-toggle="dropdown"><span class="dropdown-toggle">Sistemas</span></a>

                                <div class="dropdown-menu">

                                    <a href="Sistemas.aspx" class="dropdown-item">Visión general</a>

                                    <a href="Equipos-Electricos.aspx" class="dropdown-item">Equipos Eléctricos</a>

                                    <a href="Redes-y-Subestaciones.aspx" class="dropdown-item">Redes y Subestaciones</a>

                                    <a href="Servipit.aspx" class="dropdown-item">Servipit</a>

                                    <a href="Bombeo.aspx" class="dropdown-item">Sistema de Bombeo</a>

                                    <a href="Telemetria.aspx" class="dropdown-item">Telemetría</a>

                                    <a href="Suministro-de-Energia.aspx" class="dropdown-item">Suministro de Energía</a>

                                </div>

                            </div>

                            <a href="Documental.aspx" class="nav-item nav-link active">Gestión Documental</a>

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

                        <h4 style="color: var(--color-primary-light); letter-spacing: 2px; text-transform: uppercase;">Gestión Documental</h4>

                        <h1 class="text-white mb-3" style="font-size: 2.4rem;">Repositorio documental general</h1>

                        <p class="text-white mb-0 fs-5">Accede a la documentación técnica de cada sistema: Equipos Eléctricos, Redes y Subestaciones, Servipit, Sistema de Bombeo y Suministro de Energía</p>

                    </div>

                </div>

            </div>

        </div>

    </section>



    <section class="section">

        <div class="container">

            <!-- ================= BÚSQUEDA GLOBAL =================

                 Va PRIMERO, antes del directorio: es la razón por la que

                 alguien entra a Gestión Documental. El motor consulta la

                 biblioteca completa con CAML recursivo (no el índice de

                 búsqueda, que tarda minutos en reflejar un archivo nuevo).

                 Esta vista es de SOLO LECTURA: no hay editar, mover ni

                 eliminar. Las acciones de escritura viven en la vista de cada

                 sistema. -->

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Búsqueda</div>

                <h2>Buscar documentos</h2>

                <p>Busca por nombre, descripción o carpeta en toda la biblioteca de activos eléctricos</p>

            </div>

            <div class="row">

                <div class="col-12">

                    <form class="dx-busqueda-global dx-entrada" id="doc-search-form" role="search" onsubmit="return false;">

                        <div class="dx-busqueda-campo">

                            <i class="fas fa-search" aria-hidden="true"></i>

                            <!-- type="text" y NO type="search": Chrome y Edge pintan

                                 su propia "x" nativa en los campos de búsqueda, y

                                 se duplicaba con el botón .dx-limpiar. -->

                            <input type="text" id="doc-search" autocomplete="off"

                                   placeholder="Nombre del documento, código de equipo, tipo o carpeta…"

                                   aria-label="Buscar documentos en toda la biblioteca"

                                   aria-autocomplete="list" aria-controls="doc-sugerencias"

                                   aria-expanded="false" role="combobox">

                            <button type="button" class="dx-limpiar" id="doc-search-clear"

                                    aria-label="Limpiar búsqueda" style="display:none;">

                                <i class="fas fa-times"></i>

                            </button>

                            <!-- Sugerencias: las pinta js/documental.js a partir

                                 de 3 caracteres. -->

                            <div class="dx-sugerencias" id="doc-sugerencias" role="listbox"

                                 aria-label="Sugerencias de documentos" hidden></div>

                        </div>

                        <button class="dx-btn dx-btn-primary" type="submit" id="doc-search-btn">

                            <i class="fas fa-search"></i> Buscar

                        </button>

                    </form>

                    <p class="text-muted small mt-2">

                        Se consultan las carpetas de Equipos Eléctricos, Redes y Subestaciones, Servipit, Sistema de Bombeo y Suministro de Energía.

                    </p>

                </div>

            </div>



            <!-- Resultados: los pinta js/documental.js -->

            <div class="row">

                <div class="col-12">

                    <div id="doc-search-results" aria-live="polite"></div>

                </div>

            </div>



            <div class="divider"></div>



            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Sistemas</div>

                <h2>Documentación por sistema</h2>

                <p>Cada sistema lleva a su repositorio documental, donde sí se puede gestionar</p>

            </div>

            <!-- data-contexto="documental": cada tarjeta usa el destino

                 documental del sistema (`pageDocumental` en CONFIG), no el

                 destino por defecto. En Bombeo eso abre su pestaña Documentos. -->

            <div class="row g-4" id="sistemas-container" data-contexto="documental"></div>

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

    <script src="../js/config.js?v=17.88"></script>

    <script src="../js/env.js?v=17.88"></script>

    <script src="../js/sharepoint-api.js?v=17.88"></script>

    <script src="../lib/sweetalert2/sweetalert2.all.min.js"></script>

    <script src="../js/sync.js?v=17.88"></script>

    <script src="../js/reporte.js?v=17.88"></script>

    <script src="../js/app.js?v=17.88"></script>

    <script src="../js/doc-explorer.js?v=17.88"></script>

    <!-- Motor del buscador global. Va después de doc-explorer.js porque

         reutiliza sus utilidades de icono y descarga. -->

    <script src="../js/documental.js?v=17.88"></script>

    <script>

        document.addEventListener("DOMContentLoaded", function () {

            if (window.Documental) Documental.init();

        });

    </script>

</body>

</html>

