<%@ Page Language="C#" %>

<!DOCTYPE html>

<html lang="es">

<head>

    <meta charset="utf-8">

    <title>Nosotros — Superintendencia de Energía | Mina Cerrejón</title>

    <meta name="viewport" content="width=device-width, initial-scale=1.0">

    <meta name="description" content="Información institucional sobre la Superintendencia de Energía de Mina Cerrejón.">



    <link rel="stylesheet" href="../lib/fontawesome/all.css">

    <link href="../lib/bootstrap-icons/bootstrap-icons.css" rel="stylesheet">

    <link rel="stylesheet" href="../lib/animate/animate.min.css">

    <link rel="stylesheet" href="../lib/owlcarousel/assets/owl.carousel.min.css">

    <link href="../css/bootstrap.min.css" rel="stylesheet">

    <link href="../lib/sweetalert2/sweetalert2.min.css" rel="stylesheet">

    <link href="../css/energia.css?v=17.84" rel="stylesheet">



    <!-- Favicon: E de Energía -->

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">

    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">

    <link rel="apple-touch-icon" sizes="180x180" href="../img/favicon-180.png"></head>

<body>



    <div id="spinner" class="bg-white position-fixed translate-middle w-100 vh-100 top-50 start-50 d-flex align-items-center justify-content-center" style="display:none;">

        <div class="spinner-border text-primary" style="width: 3rem; height: 3rem;" role="status">

            <span class="sr-only">Cargando...</span>

        </div>

    </div>



    <!-- HEADER -->

    <div class="container-fluid header-top">

        <div class="container">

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

            <div class="nav-bar px-0 py-lg-0">

                <nav class="navbar navbar-expand-lg navbar-light">

                    <a href="../Inicio.aspx" class="navbar-brand">

                        <img src="../img/LOGO_wrhite.jpg" alt="Cerrejón - Superintendencia de Energía" class="logo-header">

                    </a>

                    <button class="navbar-toggler" type="button" data-bs-toggle="collapse" data-bs-target="#navbarCollapse">

                        <span class="fa fa-bars"></span>

                    </button>

                    <div class="collapse navbar-collapse" id="navbarCollapse">

                        <div class="navbar-nav mx-auto">

                            <a href="../Inicio.aspx" class="nav-item nav-link">Inicio</a>

                            <a href="Nosotros.aspx" class="nav-item nav-link active">Nosotros</a>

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

                            <a href="Seguridad.aspx" class="nav-item nav-link">Seguridad</a>

                            <a href="Contactos.aspx" class="nav-item nav-link">Contactos</a>

                        </div>

                    </div>

                </nav>

            </div>

        </div>

    </div>



    <!-- HERO SIMPLE -->

    <section class="hero-section" style="min-height: 280px;">

        <div class="carousel-caption">

            <div class="container">

                <div class="row">

                    <div class="col-lg-8">

                        <h4 style="color: var(--color-primary-light); letter-spacing: 2px; text-transform: uppercase;">Nosotros</h4>

                        <h1 class="text-white mb-3" style="font-size: 2.4rem;">La Superintendencia de Energía</h1>

                        <p class="text-white mb-0 fs-5">Información institucional, organización y equipo</p>

                    </div>

                </div>

            </div>

        </div>

    </section>



    <!-- CONTENIDO -->

    <section class="section">

        <div class="container">

            <div class="row g-5">

                <div class="col-lg-7 wow fadeInLeft">

                    <div class="section-header text-start" style="margin: 0 0 24px; max-width: none;">

                        <div class="eyebrow">¿Quiénes somos?</div>

                        <h2>Una Superintendencia enfocada en la continuidad de la operación</h2>

                    </div>

                    <p>La Superintendencia de Energía integra capacidades técnicas, operativas y de gestión orientadas a garantizar la disponibilidad, confiabilidad y seguridad de los sistemas que soportan la operación</p>

                    <p>Desde esta intranet buscamos centralizar información relevante, facilitar el acceso a herramientas y documentación técnica y fortalecer la colaboración entre los equipos que hacen posible la operación</p>

                </div>

                <div class="col-lg-5 wow fadeInRight">

                    <img src="../img/EquipoEnergia.jpg" class="img-fluid rounded shadow nosotros-img-rounded" alt="Superintendencia de Energía">

                </div>

            </div>



            <div class="divider"></div>



            <!-- ============== MISIÓN Y VISIÓN ============== -->

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Superintendencia de Energía</div>

                <h2>Misión y Visión</h2>

            </div>

            <div class="row g-4">

                <!-- Misión -->

                <div class="col-lg-6 wow fadeInLeft" data-wow-delay="0.1s">

                    <div class="mv-card">

                        <div class="mv-header">

                            <div class="icon-circle"><i class="fas fa-bullseye"></i></div>

                            <h3>Misión</h3>

                        </div>

                        <p>Garantizar el suministro de energía eléctrica y sus servicios asociados en la mina de Cerrejón, asegurando la gestión integral, calidad y mejora continua de nuestros servicios, generando valor para la operación y nuestra gente, de manera segura, costo-efectiva y oportuna.</p>

                        <div class="mv-metrics">

                            <div class="mv-metrics-title">Métricas de Misión</div>

                            <div class="mv-metric">

                                <span class="mv-metric-label">Disponibilidad de Energía</span>

                                <span class="mv-metric-target">Meta: <strong>99.2 %</strong></span>

                            </div>

                            <div class="mv-metric">

                                <span class="mv-metric-label">Cumplimiento Plan Minero</span>

                                <span class="mv-metric-target">Meta: <strong>90 %</strong></span>

                            </div>

                        </div>

                    </div>

                </div>

                <!-- Visión -->

                <div class="col-lg-6 wow fadeInRight" data-wow-delay="0.2s">

                    <div class="mv-card">

                        <div class="mv-header">

                            <div class="icon-circle"><i class="fas fa-eye"></i></div>

                            <h3>Visión</h3>

                        </div>

                        <p>Ser en el 2028 un referente en la gestión integral de activos eléctricos, que garantiza el suministro de energía eléctrica y los servicios requeridos por la operación, basados en lineamientos del sistema de gestión integral de activos y mejoramiento continuo, agregando valor a su gente y sus procesos.</p>

                        <div class="mv-metrics">

                            <div class="mv-metrics-title">Métricas de Visión</div>

                            <div class="mv-metric">

                                <span class="mv-metric-label">Cumplimiento estrategia SGIA</span>

                                <span class="mv-metric-target">Meta: <strong>95 %</strong></span>

                            </div>

                            <div class="mv-metric">

                                <span class="mv-metric-label">Cumplimiento iniciativas estratégicas</span>

                                <span class="mv-metric-target">Meta: <strong>90 %</strong></span>

                            </div>

                        </div>

                    </div>

                </div>

            </div>



            <div class="divider"></div>



            <!-- ============== INICIATIVAS ESTRATÉGICAS ============== -->

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Superintendencia de Energía</div>

                <h2>Iniciativas estratégicas 2026</h2>

                <p>Línea de tiempo de las iniciativas estratégicas del año</p>

            </div>



            <div class="timeline-carousel owl-carousel" id="iniciativas-carousel">

                <div class="timeline-item">

                    <div class="timeline-marker">

                        <span class="timeline-number">01</span>

                        <div class="timeline-icon"><i class="fas fa-cogs"></i></div>

                    </div>

                    <div class="timeline-card">

                        <h4>Plan estratégico para la gestión del sistema de bombeo</h4>

                    </div>

                </div>

                <div class="timeline-item">

                    <div class="timeline-marker">

                        <span class="timeline-number">02</span>

                        <div class="timeline-icon"><i class="fas fa-chart-line"></i></div>

                    </div>

                    <div class="timeline-card">

                        <h4>Aseguramiento del cumplimiento del plan minero eléctrico 2026</h4>

                    </div>

                </div>

                <div class="timeline-item">

                    <div class="timeline-marker">

                        <span class="timeline-number">03</span>

                        <div class="timeline-icon"><i class="fas fa-bolt"></i></div>

                    </div>

                    <div class="timeline-card">

                        <h4>Plan estratégico para la gestión de la línea de 110 kV</h4>

                    </div>

                </div>

            </div>



            <div class="divider"></div>



            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Nuestra organización</div>

                <h2>¿Cómo estamos constituidos?</h2>

                <p>Conoce las áreas, equipos y principales responsabilidades que hacen parte de la Superintendencia de Energía, unidad que integra la Gerencia de Activos Eléctricos</p>

            </div>

            <div class="row g-4">

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.1s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-user-tie"></i></div>

                        <h4>Superintendencia</h4>

                        <p>[RESPONSABLE / ÁREA]</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.2s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-industry"></i></div>

                        <h4>Operación</h4>

                        <p>[DESCRIPCIÓN]</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.3s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-tools"></i></div>

                        <h4>Mantenimiento</h4>

                        <p>[DESCRIPCIÓN]</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.4s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-project-diagram"></i></div>

                        <h4>Ingeniería</h4>

                        <p>[DESCRIPCIÓN]</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.5s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-chart-line"></i></div>

                        <h4>Confiabilidad</h4>

                        <p>[DESCRIPCIÓN]</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.6s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-tasks"></i></div>

                        <h4>Planeación</h4>

                        <p>[DESCRIPCIÓN]</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.7s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-headset"></i></div>

                        <h4>Soporte Técnico</h4>

                        <p>[DESCRIPCIÓN]</p>

                    </div>

                </div>

                <div class="col-md-6 col-lg-3 wow fadeInUp" data-wow-delay="0.8s">

                    <div class="card-institutional text-center">

                        <div class="icon-circle mx-auto"><i class="fas fa-hard-hat"></i></div>

                        <h4>Seguridad</h4>

                        <p>[DESCRIPCIÓN]</p>

                    </div>

                </div>

            </div>



            <div class="divider"></div>



            <!-- ============== EQUIPO CERREJÓN: SUPERINTENDENCIA DE ENERGÍA ============== -->

            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Nuestra gente</div>

                <h2>Equipo Cerrejón: Superintendencia de Energía</h2>

                <p>Responsables de garantizar el suministro de energía eléctrica a todas las instalaciones del complejo, incluyendo zona residencial, industrial y minera</p>

            </div>



            <div class="row g-5 align-items-center mb-4">

                <div class="col-lg-7 wow fadeInLeft">

                    <p>Este equipo hace posible que actividades clave de la operación, como el cargue de material con palas eléctricas, se realicen de forma segura y confiable; y que en casa se puedan disfrutar servicios tan cotidianos como encender una licuadora. También trabaja en mantener iluminadas distintas áreas de la mina, una labor importante para el desarrollo de la operación durante el turno nocturno.</p>

                    <p>La Superintendencia de Energía suministra energía al sistema de bombeo de la operación y realiza el mantenimiento oportuno de las subestaciones eléctricas, entre otras labores</p>

                </div>

                <div class="col-lg-5 wow fadeInRight">

                    <img src="../img/EquipoEnergia2.jpg" class="img-fluid rounded shadow" alt="Equipo Superintendencia de Energía">

                </div>

            </div>



            <!-- Carrusel de imágenes del equipo -->

            <div class="equipo-galeria owl-carousel" id="equipo-galeria" data-wow-delay="0.2s">

                <div class="equipo-galeria-item">

                    <img src="../img/EquipoEnergia.jpg" alt="Equipo de la Superintendencia de Energía" class="img-lightbox" data-lightbox-caption="Equipo de la Superintendencia de Energía">

                    <div class="galeria-overlay">

                        <i class="fas fa-search-plus"></i>

                        <span>Equipo de la Superintendencia de Energía</span>

                    </div>

                </div>

                <div class="equipo-galeria-item">

                    <img src="../img/EquipoEnergia2.jpg" alt="Equipo de la Superintendencia de Energía" class="img-lightbox" data-lightbox-caption="Equipo de la Superintendencia de Energía">

                    <div class="galeria-overlay">

                        <i class="fas fa-search-plus"></i>

                        <span>Equipo de la Superintendencia de Energía</span>

                    </div>

                </div>

                <div class="equipo-galeria-item">

                    <img src="../img/TaniaHerreraTecnicaEnergia.jpg" alt="Tania Herrera, técnica Electricista" class="img-lightbox" data-lightbox-caption="Tania Herrera — Técnica Electricista">

                    <div class="galeria-overlay">

                        <i class="fas fa-search-plus"></i>

                        <span>Tania Herrera — Técnica Electricista</span>

                    </div>

                </div>

                <div class="equipo-galeria-item">

                    <img src="../img/DavidJuliaoSuperintendenteEncargado.jpg" alt="David Juliao, superintendente encargado de Energía" class="img-lightbox" data-lightbox-caption="David Juliao — Superintendente encargado de Energía">

                    <div class="galeria-overlay">

                        <i class="fas fa-search-plus"></i>

                        <span>David Juliao — Superintendente encargado de Energía</span>

                    </div>

                </div>

                <div class="equipo-galeria-item">

                    <img src="../img/HermesSupervisorLinea.jpg" alt="Hermes Mendoza, supervisor de Línea de Energía" class="img-lightbox" data-lightbox-caption="Hermes Mendoza — Supervisor de Línea de Energía">

                    <div class="galeria-overlay">

                        <i class="fas fa-search-plus"></i>

                        <span>Hermes Mendoza — Supervisor de Línea de Energía</span>

                    </div>

                </div>

                <div class="equipo-galeria-item">

                    <img src="../img/FabianGerentejpg.jpg" alt="Fabian De Luque, Gerente encargado Mantenimiento de Instalaciones, Energía y Contratos" class="img-lightbox" data-lightbox-caption="Fabian De Luque — Gerente encargado Mantenimiento de Instalaciones, Energía y Contratos">

                    <div class="galeria-overlay">

                        <i class="fas fa-search-plus"></i>

                        <span>Fabian De Luque — Gerente encargado Mantenimiento de Instalaciones, Energía y Contratos</span>

                    </div>

                </div>

            </div>



            <!-- Testimonios del equipo -->

            <div class="row g-4 mt-4">

                <div class="col-md-6">

                    <div class="testimonio-card">

                        <i class="fas fa-quote-left testimonio-quote"></i>

                        <p>Orgullosa de pertenecer a este equipo en el que me siento valorada, en el que han creído en mis capacidades. Mis compañeros y yo, nos enfocamos en hacer nuestro trabajo seguro para llegar sanos a casa.</p>

                        <div class="testimonio-autor">

                            <strong>Tania Herrera</strong>

                            <span>Técnica Electricista</span>

                        </div>

                    </div>

                </div>

                <div class="col-md-6">

                    <div class="testimonio-card">

                        <i class="fas fa-quote-left testimonio-quote"></i>

                        <p>Como equipo sabemos que nuestro trabajo es importante para hacer posible la operación y la responsabilidad es ese valor que nos impulsa a hacer de la mejor manera nuestra labor. Me alegra ver el sentido de pertenencia que tenemos por lo que hacemos.</p>

                        <div class="testimonio-autor">

                            <strong>David Juliao</strong>

                            <span>Superintendente encargado de Energía</span>

                        </div>

                    </div>

                </div>

                <div class="col-md-6">

                    <div class="testimonio-card">

                        <i class="fas fa-quote-left testimonio-quote"></i>

                        <p>Nuestros valores se entrelazan, los reflejamos día a día en nuestras acciones. Durante estos 38 años que llevo en la compañía, gracias a Dios sin accidentes, ha sido fundamental la seguridad, analizar bien la tarea y mirar las condiciones del área, de los equipos y del entorno.</p>

                        <div class="testimonio-autor">

                            <strong>Hermes Mendoza</strong>

                            <span>Supervisor de Línea de Energía</span>

                        </div>

                    </div>

                </div>

                <div class="col-md-6">

                    <div class="testimonio-card">

                        <i class="fas fa-quote-left testimonio-quote"></i>

                        <p>El éxito de la Superintendencia de Energía se fundamenta en un liderazgo visionario, que prioriza la Salud &amp; Seguridad como pilar fundamental, fomenta el trabajo colaborativo sólido y promueve el compromiso decidido de cada uno de los miembros del equipo</p>

                        <div class="testimonio-autor">

                            <strong>Fabian De Luque</strong>

                            <span>Gerente encargado Mantenimiento de Instalaciones, Energía y Contratos</span>

                        </div>

                    </div>

                </div>

            </div>



            <div class="divider"></div>



            <div class="section-header wow fadeInUp">

                <div class="eyebrow">Nuestro equipo</div>

                <h2>Personas que hacen posible nuestra operación</h2>

                <p>La información del equipo se actualizará desde la lista de SharePoint correspondiente</p>

            </div>

            <div class="row g-4" id="equipo-container"></div>

        </div>

    </section>



    <!-- FOOTER -->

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

                        <li><a href="../Inicio.aspx"><i class="fas fa-chevron-right me-2 small"></i>Inicio</a></li>

                        <li><a href="Nosotros.aspx"><i class="fas fa-chevron-right me-2 small"></i>Nosotros</a></li>

                        <li><a href="Sistemas.aspx"><i class="fas fa-chevron-right me-2 small"></i>Sistemas</a></li>

                        <li><a href="Bombeo.aspx"><i class="fas fa-chevron-right me-2 small"></i>Sistema de Bombeo</a></li>

                        <li><a href="Documental.aspx"><i class="fas fa-chevron-right me-2 small"></i>Gestión Documental</a></li>

                        <li><a href="Indicadores.aspx"><i class="fas fa-chevron-right me-2 small"></i>Indicadores</a></li>

                        <li><a href="Seguridad.aspx"><i class="fas fa-chevron-right me-2 small"></i>Seguridad</a></li>

                        <li><a href="Contactos.aspx"><i class="fas fa-chevron-right me-2 small"></i>Contactos</a></li>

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



    <a href="#" class="btn btn-primary btn-lg-square back-to-top" style="position:fixed; right:30px; bottom:30px; z-index:99;"><i class="fa fa-arrow-up"></i></a>



    <script src="../lib/jquery/jquery.min.js"></script>

    <script src="../lib/bootstrap/bootstrap.bundle.min.js"></script>

    <script src="../lib/wow/wow.min.js"></script>

    <script src="../lib/easing/easing.min.js"></script>

    <script src="../lib/waypoints/waypoints.min.js"></script>

    <script src="../lib/owlcarousel/owl.carousel.min.js"></script>

    <script src="../js/config.js?v=17.84"></script>

    <script src="../js/env.js?v=17.84"></script>

    <script src="../js/sharepoint-api.js?v=17.84"></script>

    <script src="../lib/sweetalert2/sweetalert2.all.min.js"></script>

    <script src="../js/sync.js?v=17.84"></script>

    <script src="../js/reporte.js?v=17.84"></script>

    <script src="../js/app.js?v=17.84"></script>

</body>

</html>

