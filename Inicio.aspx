<%@ Page Language="C#" %>

<!DOCTYPE html>

<html lang="es">

<head>

    <meta charset="utf-8">

    <title>Superintendencia de Energía — Mina Cerrejón</title>

    <meta name="viewport" content="width=device-width, initial-scale=1.0">

    <meta name="description" content="Intranet institucional de la Superintendencia de Energía de Mina Cerrejón. Información, sistemas, documentación e indicadores.">

    <meta name="keywords" content="Cerrejón, Energía, Bombeo, Mantenimiento, Operación, Confiabilidad, Intranet">



    <!-- Font Awesome local -->

    <link rel="stylesheet" href="lib/fontawesome/all.css">

    <link href="lib/bootstrap-icons/bootstrap-icons.css" rel="stylesheet">



    <!-- Librerías locales -->

    <link rel="stylesheet" href="lib/animate/animate.min.css">

    <link rel="stylesheet" href="lib/owlcarousel/assets/owl.carousel.min.css">



    <!-- Bootstrap local -->

    <link href="css/bootstrap.min.css" rel="stylesheet">



    <!-- Estilos institucionales -->

<link href="lib/sweetalert2/sweetalert2.min.css" rel="stylesheet">

    <link href="css/energia.css?v=17.90" rel="stylesheet">



    <!-- Favicon: E de Energía -->

    <link rel="icon" type="image/svg+xml" href="img/favicon.svg">

    <link rel="alternate icon" type="image/png" sizes="32x32" href="img/favicon-32.png">

    <link rel="apple-touch-icon" sizes="180x180" href="img/favicon-180.png"></head>

<body>



    <!-- Spinner -->

    <div id="spinner" class="bg-white position-fixed translate-middle w-100 vh-100 top-50 start-50 d-flex align-items-center justify-content-center" style="display:none;">

        <div class="spinner-border text-primary" style="width: 3rem; height: 3rem;" role="status">

            <span class="sr-only">Cargando...</span>

        </div>

    </div>



    <!-- ============== HEADER ============== -->

    <div class="container-fluid header-top">

        <div class="container">

            <!-- Topbar institucional -->

            <div class="topbar px-0 py-2 d-none d-lg-block" style="height: 45px;">

                <div class="row gx-0 align-items-center h-100">

                    <div class="col-lg-8 text-center text-lg-start mb-lg-0">

                        <div class="d-flex flex-wrap">

                            <div class="border-end border-primary pe-3">

                                <span class="text-muted small"><i class="fas fa-industry text-primary me-2"></i>Mina Cerrejón — La Guajira, Colombia</span>

                            </div>

                            <div class="ps-3">

                                <span class="text-muted small"><i class="fas fa-shield-alt text-primary me-2"></i>Uso interno</span>

                            </div>

                        </div>

                    </div>

                    <div class="col-lg-4 text-center text-lg-end">

                        <span class="text-muted small topbar-usuario" data-usuario-header title="Intranet corporativa"><i class="fas fa-user-circle text-primary me-2"></i><span data-usuario-nombre>Intranet corporativa</span></span>

                    </div>

                </div>

            </div>



            <!-- Navbar -->

            <div class="nav-bar px-0 py-lg-0">

                <nav class="navbar navbar-expand-lg navbar-light">

                    <a href="Inicio.aspx" class="navbar-brand">

                        <img src="img/LOGO_wrhite.jpg" alt="Cerrejón - Superintendencia de Energía" class="logo-header">

                    </a>

                    <button class="navbar-toggler" type="button" data-bs-toggle="collapse" data-bs-target="#navbarCollapse">

                        <span class="fa fa-bars"></span>

                    </button>

                    <div class="collapse navbar-collapse" id="navbarCollapse">

                        <div class="navbar-nav mx-auto">

                            <a href="Inicio.aspx" class="nav-item nav-link active">Inicio</a>

                            <a href="pages/Nosotros.aspx" class="nav-item nav-link">Nosotros</a>

                            <div class="nav-item dropdown">

                                <a href="#" class="nav-link" data-bs-toggle="dropdown"><span class="dropdown-toggle">Sistemas</span></a>

                                <div class="dropdown-menu">

                                    <a href="pages/Sistemas.aspx" class="dropdown-item">Visión general</a>

                                    <a href="pages/Equipos-Electricos.aspx" class="dropdown-item">Equipos Eléctricos</a>

                                    <a href="pages/Redes-y-Subestaciones.aspx" class="dropdown-item">Redes y Subestaciones</a>

                                    <a href="pages/Servipit.aspx" class="dropdown-item">Servipit</a>

                                    <a href="pages/Bombeo.aspx" class="dropdown-item">Sistema de Bombeo</a>

                                    <a href="pages/Telemetria.aspx" class="dropdown-item">Telemetría</a>

                                    <a href="pages/Suministro-de-Energia.aspx" class="dropdown-item">Suministro de Energía</a>

                                </div>

                            </div>

                            <a href="pages/Documental.aspx" class="nav-item nav-link">Gestión Documental</a>

                            <a href="pages/Indicadores.aspx" class="nav-item nav-link">Indicadores</a>

                            <a href="pages/Seguridad.aspx" class="nav-item nav-link">Seguridad</a>

                            <a href="pages/Contactos.aspx" class="nav-item nav-link">Contactos</a>

                        </div>

                    </div>

                </nav>

            </div>

        </div>

    </div>



    <!-- ============== HERO ============== -->

    <div class="header-carousel owl-carousel overflow-hidden">

        <div class="header-carousel-item hero-section hero-bg-1">

            <div class="carousel-caption">

                <div class="container">

                    <div class="row">

                        <div class="col-lg-7 animated fadeInLeft">

                            <h4 class="text-white text-uppercase fw-bold mb-3" style="color: var(--color-primary-light) !important;">Superintendencia de Energía</h4>

                            <h1 class="display-3 text-white mb-4">Energía que impulsa la operación</h1>

                            <p class="mb-4 fs-5">Un espacio central para consultar información, sistemas, documentación e indicadores de la Superintendencia de Energía de Mina Cerrejón.</p>

                            <div class="d-flex flex-wrap gap-2">

                                <a href="pages/Nosotros.aspx" class="btn btn-light py-3 px-4"><i class="fas fa-building me-2"></i> Conocer la Superintendencia</a>

                                <a href="pages/Sistemas.aspx" class="btn btn-primary py-3 px-4"><i class="fas fa-cogs me-2"></i> Explorar Sistemas</a>

                            </div>

                        </div>

                    </div>

                </div>

            </div>

        </div>

        <div class="header-carousel-item hero-section hero-bg-2">

            <div class="carousel-caption">

                <div class="container">

                    <div class="row">

                        <div class="col-lg-7 animated fadeInLeft">

                            <h4 class="text-white text-uppercase fw-bold mb-3" style="color: var(--color-primary-light) !important;">Sistema de Bombeo</h4>

                            <h1 class="display-3 text-white mb-4">Información técnica para una operación confiable</h1>

                            <p class="mb-4 fs-5">Accede a la información de equipos, operación, mantenimiento, planos, procedimientos y documentación técnica del Sistema de Bombeo.</p>

                            <a href="pages/Bombeo.aspx" class="btn btn-primary py-3 px-4"><i class="fas fa-water me-2"></i> Ir al Sistema de Bombeo</a>

                        </div>

                    </div>

                </div>

            </div>

        </div>

        <div class="header-carousel-item hero-section hero-bg-3">

            <div class="carousel-caption">

                <div class="container">

                    <div class="row">

                        <div class="col-lg-11 animated fadeInLeft">

                            <h4 class="text-white text-uppercase fw-bold mb-2" style="color: var(--color-primary-light) !important;">¿Cómo estamos?</h4>

                            <h1 class="text-white mb-4" style="font-size: 2.2rem; font-weight: 700;">Indicadores para conocer el estado de nuestra gestión</h1>

                            <div class="hero-indicadores-grid" id="hero-indicadores-container"></div>

                            <p class="text-white-50 small mb-3 mt-2" style="opacity:.7;">Los valores se cargarán desde SharePoint / Power BI cuando se conecten las fuentes reales.</p>

                            <a href="pages/Indicadores.aspx" class="btn btn-primary py-3 px-4"><i class="fas fa-chart-line me-2"></i> Ver Indicadores</a>

                        </div>

                    </div>

                </div>

            </div>

        </div>

    </div>



    <!-- ============== NOSOTROS ============== -->

    <section class="section bg-light-grey">

        <div class="container">

            <div class="row g-5 align-items-stretch">

                <div class="col-lg-7 wow fadeInLeft">

                    <div class="section-header text-start" style="margin: 0 0 24px; max-width: none;">

                        <div class="eyebrow">¿Quiénes somos?</div>

                        <h2>Una Superintendencia enfocada en la continuidad de la operación</h2>

                    </div>

                    <p>La Superintendencia de Energía integra capacidades técnicas, operativas y de gestión orientadas a garantizar la disponibilidad, confiabilidad y seguridad de los sistemas que soportan la operación.</p>

                    <p>Desde esta intranet buscamos centralizar información relevante, facilitar el acceso a herramientas y documentación técnica y fortalecer la colaboración entre los equipos que hacen posible la operación.</p>

                    <div class="row g-4 mt-3">

                        <div class="col-md-6">

                            <div class="card-institutional">

                                <div class="icon-circle"><i class="fas fa-cogs"></i></div>

                                <h4>Operación</h4>

                                <p>Gestión y seguimiento de los sistemas necesarios para soportar la continuidad operacional.</p>

                            </div>

                        </div>

                        <div class="col-md-6">

                            <div class="card-institutional">

                                <div class="icon-circle"><i class="fas fa-chart-line"></i></div>

                                <h4>Confiabilidad</h4>

                                <p>Información técnica e indicadores para apoyar la toma de decisiones y la gestión de activos.</p>

                            </div>

                        </div>

                    </div>

                </div>

                <div class="col-lg-5 wow fadeInRight d-flex">

                    <div class="nosotros-img-wrap img-lightbox-wrap">

                        <img src="img/EquipoEnergia.jpg" class="img-lightbox" alt="Equipo Superintendencia de Energía" data-lightbox-caption="Superintendencia de Energía — Mina Cerrejón">

                        <div class="galeria-overlay">

                            <i class="fas fa-search-plus"></i>

                            <span>Equipo Superintendencia de Energía</span>

                        </div>

                    </div>

                </div>

            </div>

        </div>

    </section>



    <!-- ============== NUESTROS SISTEMAS ============== -->

    <section class="section">

        <div class="container">

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Nuestros Sistemas</div>

                <h2>Conoce los sistemas que soportan nuestra operación</h2>

            </div>

            <div class="row g-4">

                <div class="col-md-6 wow fadeInUp" data-wow-delay="0.1s">

                    <div class="card-institutional">

                        <div class="icon-circle"><i class="fas fa-water"></i></div>

                        <h4>Sistema de Bombeo</h4>

                        <p>Información técnica, documental y operacional asociada al Sistema de Bombeo.</p>

                        <a href="pages/Bombeo.aspx" class="btn btn-outline-primary mt-3">Explorar</a>

                    </div>

                </div>

                <div class="col-md-6 wow fadeInUp" data-wow-delay="0.2s">

                    <div class="card-institutional">

                        <div class="icon-circle"><i class="fas fa-bolt"></i></div>

                        <h4>Equipos Eléctricos</h4>

                        <p>Información técnica, documental y operacional asociada a los equipos eléctricos.</p>

                        <a href="pages/Equipos-Electricos.aspx" class="btn btn-outline-primary mt-3">Explorar</a>

                    </div>

                </div>

                <div class="col-md-6 wow fadeInUp" data-wow-delay="0.3s">

                    <div class="card-institutional">

                        <div class="icon-circle"><i class="fas fa-sitemap"></i></div>

                        <h4>Redes y Subestaciones</h4>

                        <p>Información técnica, documental y operacional de redes y subestaciones.</p>

                        <a href="pages/Redes-y-Subestaciones.aspx" class="btn btn-outline-primary mt-3">Explorar</a>

                    </div>

                </div>

                <div class="col-md-6 wow fadeInUp" data-wow-delay="0.4s">

                    <div class="card-institutional">

                        <div class="icon-circle"><i class="fas fa-plug"></i></div>

                        <h4>Suministro de Energía</h4>

                        <p>Información técnica, documental y operacional del suministro de energía.</p>

                        <a href="pages/Suministro-de-Energia.aspx" class="btn btn-outline-primary mt-3">Explorar</a>

                    </div>

                </div>

            </div>

        </div>

    </section>



    <!-- ============== SISTEMA DE BOMBEO DESTACADO ============== -->

    <section class="section bg-light-grey">

        <div class="container">

            <div class="bombeo-featured wow fadeInUp">

                <div class="row align-items-center">

                    <div class="col-lg-7">

                        <div class="eyebrow">Sistema de Bombeo</div>

                        <h2>Toda la información técnica en un solo lugar</h2>

                        <p class="mb-4">Consulta de forma organizada la información asociada a los sistemas, equipos, documentación, mantenimiento, operación e inspecciones del Sistema de Bombeo.</p>

                        <div class="mb-4">

                            <a href="pages/Bombeo.aspx" class="quick-link"><i class="fas fa-shield-alt"></i> Documentos estándares</a>

                            <a href="pages/Bombeo.aspx" class="quick-link"><i class="fas fa-clipboard-check"></i> Comisionamiento</a>

                            <a href="pages/Bombeo.aspx" class="quick-link"><i class="fas fa-list-ol"></i> Procedimientos del sistema</a>

                            <a href="pages/Bombeo.aspx" class="quick-link"><i class="fas fa-drafting-compass"></i> Diseño hidráulico</a>

                            <a href="pages/Bombeo.aspx" class="quick-link"><i class="fas fa-layer-group"></i> Estándar de Áreas</a>

                        </div>

                        <a href="pages/Bombeo.aspx" class="btn btn-primary py-3 px-5"><i class="fas fa-arrow-right me-2"></i> Ingresar al Sistema de Bombeo</a>

                    </div>

                    <div class="col-lg-5 text-center mt-4 mt-lg-0">

                        <i class="fas fa-water" style="font-size: 8rem; color: var(--color-primary-light); opacity: .8;"></i>

                    </div>

                </div>

            </div>

        </div>

    </section>



    <!-- ============== ACCESOS RÁPIDOS ============== -->

    <section class="section quick-access">

        <div class="container">

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Accesos rápidos</div>

                <h2>Información al alcance de un clic</h2>

            </div>

            <div class="row g-4" id="quick-access-container"></div>

        </div>

    </section>



    <!-- ============== INDICADORES ============== -->

    <section class="section">

        <div class="container">

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">¿Cómo estamos?</div>

                <h2>Indicadores para conocer el estado de nuestra gestión</h2>

                <p>Los valores se cargarán desde SharePoint / Power BI cuando se conecten las fuentes reales.</p>

            </div>

            <div class="row g-4" id="indicadores-container"></div>

        </div>

    </section>



    <!-- ============== SEGURIDAD ============== -->

    <section class="section security-section">

        <div class="container">

            <div class="row align-items-center">

                <div class="col-lg-8 wow fadeInLeft">

                    <div class="eyebrow" style="color: var(--color-primary-light);">Seguridad</div>

                    <h2>Seguridad es lo primero</h2>

                    <p class="mb-4">La seguridad es un componente fundamental de nuestra operación. Este espacio permite consultar información, requisitos y recursos relacionados con la gestión segura de nuestras actividades.</p>

                    <div class="d-flex flex-wrap gap-2">

                        <a href="pages/Seguridad.aspx" class="btn btn-light py-3 px-4"><i class="fas fa-shield-alt me-2"></i> Recursos de Seguridad</a>

                        <a href="pages/Documental.aspx" class="btn btn-outline-light py-3 px-4"><i class="fas fa-file-alt me-2"></i> Procedimientos</a>

                        <a href="pages/Documental.aspx" class="btn btn-outline-light py-3 px-4"><i class="fas fa-folder-open me-2"></i> Documentación</a>

                    </div>

                </div>

                <div class="col-lg-4 text-center mt-4 mt-lg-0 wow fadeInRight">

                    <i class="fas fa-hard-hat" style="font-size: 7rem; color: var(--color-primary-light); opacity: .85;"></i>

                </div>

            </div>

        </div>

    </section>



    <!-- ============== ACTUALIDAD ============== -->

    <section class="section bg-light-grey">

        <div class="container">

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Actualidad</div>

                <h2>Comunicaciones y novedades</h2>

                <p>Espacio preparado para alimentarse desde una lista de SharePoint.</p>

            </div>

            <div class="row g-4" id="noticias-container"></div>

        </div>

    </section>



    <!-- ============== NUESTRO EQUIPO ============== -->

    <section class="section">

        <div class="container">

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Nuestro equipo</div>

                <h2>Personas que hacen posible nuestra operación</h2>

                <p>La información de las personas se actualizará desde la lista de SharePoint correspondiente.</p>

            </div>

            <div class="row g-4" id="equipo-container"></div>

        </div>

    </section>



    <!-- ============== FOOTER ============== -->

    <footer class="footer">

        <div class="container">

            <div class="row g-5">

                <div class="col-lg-4">

                    <img src="img/LOGO_wrhite.jpg" alt="Cerrejón" class="logo-footer">

                    <div class="footer-brand">Superintendencia de Energía</div>

                    <div class="footer-sub mb-3">Mina Cerrejón</div>

                    <p>Información, herramientas y conocimiento para apoyar una operación segura, confiable y eficiente.</p>

                    <p class="small text-muted mb-0"><i class="fas fa-shield-alt me-2"></i>Uso interno — Energía</p>

                </div>

                <div class="col-lg-4">

                    <h5>Navegación</h5>

                    <ul class="list-unstyled">

                        <li><a href="Inicio.aspx"><i class="fas fa-chevron-right me-2 small"></i>Inicio</a></li>

                        <li><a href="pages/Nosotros.aspx"><i class="fas fa-chevron-right me-2 small"></i>Nosotros</a></li>

                        <li><a href="pages/Sistemas.aspx"><i class="fas fa-chevron-right me-2 small"></i>Sistemas</a></li>

                        <li><a href="pages/Bombeo.aspx"><i class="fas fa-chevron-right me-2 small"></i>Sistema de Bombeo</a></li>

                        <li><a href="pages/Documental.aspx"><i class="fas fa-chevron-right me-2 small"></i>Gestión Documental</a></li>

                        <li><a href="pages/Indicadores.aspx"><i class="fas fa-chevron-right me-2 small"></i>Indicadores</a></li>

                        <li><a href="pages/Seguridad.aspx"><i class="fas fa-chevron-right me-2 small"></i>Seguridad</a></li>

                        <li><a href="pages/Contactos.aspx"><i class="fas fa-chevron-right me-2 small"></i>Contactos</a></li>

                    </ul>

                </div>

                <div class="col-lg-4">

                    <h5>Información</h5>

                    <p class="small">Esta intranet es un espacio de uso interno destinado a la gestión de información técnica, documental y operativa de la Superintendencia de Energía.</p>

                    <p class="small text-muted mb-0">La información contenida es responsabilidad de cada área y debe utilizarse conforme a las políticas internas de Cerrejón.</p>

                </div>

            </div>

        </div>

        <div class="footer-bottom">

            <div class="container">

                <div class="row">

                    <div class="col-md-6 text-center text-md-start">

                        <span>© Superintendencia de Energía — Mina Cerrejón. Uso interno.</span>

                    </div>

                    <div class="col-md-6 text-center text-md-end">

                        <span>Versión Desarrollo — Intranet</span>

                    </div>

                </div>

            </div>

        </div>

    </footer>



    <!-- Back to top -->

    <a href="#" class="btn btn-primary btn-lg-square back-to-top" style="position:fixed; right:30px; bottom:30px; z-index:99;"><i class="fa fa-arrow-up"></i></a>



    <!-- Scripts -->

    <script src="lib/jquery/jquery.min.js"></script>

    <script src="lib/bootstrap/bootstrap.bundle.min.js"></script>

    <script src="lib/wow/wow.min.js"></script>

    <script src="lib/easing/easing.min.js"></script>

    <script src="lib/waypoints/waypoints.min.js"></script>

    <script src="lib/owlcarousel/owl.carousel.min.js"></script>



    <!-- Config + App -->

    <script src="js/config.js?v=17.90"></script>

    <script src="js/env.js?v=17.90"></script>

    <script src="js/sharepoint-api.js?v=17.90"></script>

<script src="lib/sweetalert2/sweetalert2.all.min.js"></script>

    <script src="js/sync.js?v=17.90"></script>

    <script src="js/reporte.js?v=17.90"></script>

    <script src="js/app.js?v=17.90"></script>

</body>

</html>

