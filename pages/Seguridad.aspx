<%@ Page Language="C#" %>

<!DOCTYPE html>

<html lang="es">

<head>

    <meta charset="utf-8">

    <title>Seguridad — Superintendencia de Energía | Mina Cerrejón</title>

    <meta name="viewport" content="width=device-width, initial-scale=1.0">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">

    <link href="../lib/bootstrap-icons/bootstrap-icons.css" rel="stylesheet">

    <link rel="stylesheet" href="../lib/animate/animate.min.css">

    <link href="../css/bootstrap.min.css" rel="stylesheet">

    <link href="../lib/sweetalert2/sweetalert2.min.css" rel="stylesheet">

    <link href="../css/energia.css?v=17.93" rel="stylesheet">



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

                            <a href="Documental.aspx" class="nav-item nav-link">Gestión Documental</a>

                            <a href="Indicadores.aspx" class="nav-item nav-link">Indicadores</a>

                            <a href="Seguridad.aspx" class="nav-item nav-link active">Seguridad</a>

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

                        <h4 style="color: var(--color-primary-light); letter-spacing: 2px; text-transform: uppercase;">Seguridad</h4>

                        <h1 class="text-white mb-3" style="font-size: 2.4rem;">Seguridad es lo primero</h1>

                        <p class="text-white mb-0 fs-5">Información, requisitos y recursos para una gestión segura</p>

                    </div>

                </div>

            </div>

        </div>

    </section>



    <section class="section security-section">

        <div class="container">

            <div class="row align-items-center">

                <div class="col-lg-8 wow fadeInLeft">

                    <div class="eyebrow" style="color: var(--color-primary-light);">Compromiso</div>

                    <h2 class="text-white">Una operación segura es una operación confiable</h2>

                    <p class="mb-4">La seguridad es un componente fundamental de nuestra operación. Este espacio permite consultar información, requisitos y recursos relacionados con la gestión segura de nuestras actividades.</p>

                    <div class="d-flex flex-wrap gap-2">

                        <a href="Documental.aspx" class="btn btn-light py-3 px-4"><i class="fas fa-shield-alt me-2"></i> Recursos de Seguridad</a>

                        <a href="Documental.aspx" class="btn btn-outline-light py-3 px-4"><i class="fas fa-file-alt me-2"></i> Procedimientos</a>

                        <a href="Documental.aspx" class="btn btn-outline-light py-3 px-4"><i class="fas fa-folder-open me-2"></i> Documentación</a>

                    </div>

                </div>

                <div class="col-lg-4 text-center mt-4 mt-lg-0 wow fadeInRight">

                    <i class="fas fa-hard-hat" style="font-size: 7rem; color: var(--color-primary-light); opacity: .85;"></i>

                </div>

            </div>

        </div>

    </section>



    <section class="section">

        <div class="container">

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Pilares</div>

                <h2>Gestión de seguridad</h2>

            </div>

            <div class="row g-4">

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.1s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-hard-hat"></i></div>

                        <h4>Equipos de protección</h4>

                        <p>Requisitos y recursos de elementos de protección personal</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.2s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-exclamation-triangle"></i></div>

                        <h4>Permisos de trabajo</h4>

                        <p>Procedimientos para trabajos de alto riesgo</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.3s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-first-aid"></i></div>

                        <h4>Respuesta a emergencias</h4>

                        <p>Protocolos y contactos ante emergencias</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.4s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-clipboard-check"></i></div>

                        <h4>Inspecciones</h4>

                        <p>Listas de verificación y registros de inspección</p>

                    </div>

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

    <script src="../js/config.js?v=17.93"></script>

    <script src="../js/env.js?v=17.93"></script>

    <script src="../js/sharepoint-api.js?v=17.93"></script>

    <script src="../lib/sweetalert2/sweetalert2.all.min.js"></script>

    <script src="../js/sync.js?v=17.93"></script>

    <script src="../js/reporte.js?v=17.93"></script>

    <script src="../js/app.js?v=17.93"></script>

</body>

</html>

