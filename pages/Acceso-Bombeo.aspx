<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <!-- Título corto: es el nombre que iOS usa al "Agregar a pantalla de
         inicio" si no hay `apple-mobile-web-app-title`. -->
    <title>Sistema de Bombeo</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <meta name="theme-color" content="#00649E">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=15.81" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <!-- apple-touch-icon: PNG OPACO de 180x180 (colorType 2, sin canal alfa).
         iOS no admite transparencia: un PNG con alfa se dibuja con fondo
         negro. Ruta relativa directa, sin redirecciones. -->
    <link rel="apple-touch-icon" sizes="180x180" href="../img/apple-touch-icon.png?v=15.81">

    <!-- ============================================================
         PWA (iOS / iPadOS / Android / escritorio)
         ------------------------------------------------------------
         `crossorigin="use-credentials"` es OBLIGATORIO: SharePoint exige la
         cookie de sesión corporativa también para los recursos estáticos.
         Sin él, Safari pide el .json sin credenciales, recibe la redirección
         al login y descarta el manifiesto: la app termina instalándose como
         un marcador de navegador, sin ícono ni nombre.
         Las meta de Apple van ESTÁTICAS en el <head> inicial: si se inyectan
         por JS más tarde, Safari ya no las tiene en cuenta.
         ============================================================ -->
    <link rel="manifest" href="manifest-registro-diario.json?v=15.81" crossorigin="use-credentials">
    <meta name="application-name" content="Sistema de Bombeo">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-title" content="Sistema de Bombeo">
    <meta name="apple-mobile-web-app-status-bar-style" content="default">

    <!-- ============================================================
         PÁGINA PADRE DEL QR — Sistema de Bombeo
         ------------------------------------------------------------
         Es la primera pantalla que ve alguien que escanea el código QR de
         campo desde un celular o una tablet. NO carga JavaScript de datos ni
         toca SharePoint: solo presenta tres accesos y navega. Así abre al
         instante incluso con señal débil.

         Todo el CSS va aquí dentro (no depende de energia.css para el layout)
         para que no haya ni un parpadeo mientras baja la hoja externa.

         Los destinos son rutas RELATIVAS, obligatorio en este proyecto:
         nunca `/sites/...` absolutas.
         ============================================================ -->
    <style>
        /* ---------- Superficie ----------
           Gris azulado de la app con un radial Teal muy tenue arriba: da
           profundidad y hace que las tarjetas blancas resalten. */
        .ac-body {
            min-height: 100dvh;
            display: flex;
            flex-direction: column;
            justify-content: center;
            align-items: center;
            margin: 0;
            padding: 24px 16px;
            padding-top: calc(24px + env(safe-area-inset-top));
            padding-bottom: calc(24px + env(safe-area-inset-bottom));
            background-color: #f3f6f9;
            background-image: radial-gradient(120% 62% at 50% 0%,
                rgba(0, 175, 170, .10) 0%,
                rgba(0, 175, 170, .04) 38%,
                rgba(243, 246, 249, 0) 72%);
            background-repeat: no-repeat;
            font-family: "Segoe UI", Arial, sans-serif;
            color: #0f172a;
            -webkit-font-smoothing: antialiased;
        }

        .ac-wrap { width: 100%; max-width: 460px; }

        /* ---------- Cabecera ---------- */
        .ac-head {
            display: flex;
            flex-direction: column;
            align-items: center;
            text-align: center;
            margin-bottom: 22px;
        }
        .ac-logo {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 58px;
            height: 58px;
            margin-bottom: 14px;
            border-radius: 16px;
            background: linear-gradient(135deg, #009994, #00afaa);
            box-shadow: 0 10px 22px rgba(0, 175, 170, .22);
            color: #fff;
        }
        .ac-logo svg { display: block; }

        .ac-marca {
            margin: 0 0 8px;
            font-size: 11px;
            font-weight: 700;
            letter-spacing: .09em;
            text-transform: uppercase;
            color: #00746f;
        }
        .ac-titulo {
            margin: 0 0 6px;
            font-size: 25px;
            font-weight: 800;
            line-height: 1.18;
            letter-spacing: -.02em;
            color: #0f172a;
        }
        .ac-sub {
            margin: 0;
            font-size: 14px;
            line-height: 1.45;
            color: #526071;
        }

        /* ---------- Tarjetas de acción ---------- */
        .ac-lista {
            display: flex;
            flex-direction: column;
            gap: 12px;
            margin: 0;
            padding: 0;
            list-style: none;
        }

        .ac-card {
            display: flex;
            align-items: center;
            gap: 14px;
            padding: 16px 18px;
            border: 1px solid #e2e8f0;
            border-radius: 14px;
            background: #ffffff;
            box-shadow: 0 2px 8px rgba(15, 23, 42, .04);
            text-decoration: none;
            color: inherit;
            transition: transform .16s ease, box-shadow .16s ease, border-color .16s ease;
            -webkit-tap-highlight-color: transparent;
        }
        .ac-card:hover,
        .ac-card:focus-visible {
            text-decoration: none;
            color: inherit;
            transform: translateY(-1px);
            box-shadow: 0 6px 18px rgba(15, 23, 42, .09);
            outline: none;
        }
        .ac-card:focus-visible { box-shadow: 0 0 0 3px rgba(0, 175, 170, .35), 0 6px 18px rgba(15, 23, 42, .09); }
        .ac-card:active { transform: scale(.99); }

        /* Borde semántico por tarjeta al pasar el cursor. */
        .ac-card.is-estado:hover, .ac-card.is-estado:focus-visible { border-color: #f0a58e; }
        .ac-card.is-horas:hover,  .ac-card.is-horas:focus-visible  { border-color: #7fd6d2; }
        .ac-card.is-mapa:hover,   .ac-card.is-mapa:focus-visible   { border-color: #a8c6f2; }
        .ac-card.is-matriz:hover, .ac-card.is-matriz:focus-visible { border-color: #c4a9d6; }

        .ac-card-ico {
            flex: 0 0 auto;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 46px;
            height: 46px;
            border-radius: 12px;
        }
        .ac-card-ico svg { display: block; }
        .ac-card-ico.is-estado { background: #fff1ed; color: #d1522b; }
        .ac-card-ico.is-horas  { background: #e6f7f6; color: #00afaa; }
        .ac-card-ico.is-mapa   { background: #eef4ff; color: #2563c9; }
        .ac-card-ico.is-matriz { background: #f3eefb; color: #763F84; }

        /* Título y subtítulo APILADOS. Antes eran dos <span> inline dentro de
           un contenedor normal: se pegaban en la misma línea y se partían mal. */
        .ac-card-txt {
            display: flex;
            flex-direction: column;
            gap: 3px;
            text-align: left;
            flex: 1 1 auto;
            min-width: 0;
        }
        .ac-card-tit {
            margin: 0;
            font-size: 16px;
            font-weight: 700;
            line-height: 1.25;
            color: #0f172a;
            /* «Reporte Base Monitoreo» es más largo que el nombre anterior:
               debe partirse en dos líneas dentro de la tarjeta sin desbordar. */
            overflow-wrap: break-word;
            word-break: break-word;
        }
        .ac-card-desc {
            margin: 0;
            font-size: 13px;
            font-weight: 400;
            line-height: 1.35;
            color: #5b6777;
        }

        .ac-card-flecha {
            flex: 0 0 auto;
            display: inline-flex;
            align-items: center;
            color: #9aa9b3;
            transition: transform .16s ease, color .16s ease;
        }
        .ac-card-flecha svg { display: block; }
        .ac-card:hover .ac-card-flecha { transform: translateX(2px); color: #526071; }

        /* ---------- Pie institucional ---------- */
        .ac-pie {
            margin: 24px 0 0;
            text-align: center;
            line-height: 1.5;
        }
        .ac-pie-l1 {
            margin: 0;
            font-size: 12px;
            color: #64748b;
        }
        .ac-pie-l1 strong { color: #475569; font-weight: 700; }

        /* ---------- Ajustes por tamaño ---------- */
        @media (max-width: 360px) {
            .ac-titulo { font-size: 22px; }
            .ac-card { padding: 14px 15px; gap: 12px; }
            .ac-card-ico { width: 42px; height: 42px; }
            .ac-card-tit { font-size: 15.5px; }
        }
        /* Tablet: el bloque no debe quedar diminuto en el centro. Se sube un
           poco el aire vertical y la tipografía, sin llegar a dos columnas
           (tres tarjetas apiladas se leen mejor de un vistazo). */
        @media (min-width: 768px) {
            .ac-titulo { font-size: 26px; }
            .ac-head { margin-bottom: 26px; }
            .ac-lista { gap: 14px; }
            .ac-card { padding: 18px 20px; }
        }
        /* Pantallas muy bajas: el centrado vertical estricto recortaría el
           pie. Se alinea arriba y se deja respirar. */
        @media (max-height: 620px) {
            .ac-body { justify-content: flex-start; }
        }
        @media (prefers-reduced-motion: reduce) {
            .ac-card,
            .ac-card-flecha { transition: none; }
            .ac-card:hover { transform: none; }
            .ac-card:active { transform: none; }
            .ac-card:hover .ac-card-flecha { transform: none; }
        }
    </style>
</head>
<body class="ac-body">
    <div class="ac-wrap">

        <header class="ac-head">
            <!-- Ícono Material *water_drop* dibujado como SVG inline: sin
                 dependencia de Font Awesome ni de ninguna fuente externa. -->
            <div class="ac-logo" aria-hidden="true">
                <svg viewBox="0 0 24 24" width="28" height="28" fill="none"
                     stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                     stroke-linejoin="round">
                    <path d="M12 3.2c3.4 3.8 5.6 6.4 5.6 9.1a5.6 5.6 0 11-11.2 0c0-2.7 2.2-5.3 5.6-9.1z"/>
                </svg>
            </div>
            <p class="ac-marca">Mina Cerrejón · Superintendencia de Energía</p>
            <h1 class="ac-titulo">Sistema de Bombeo</h1>
            <p class="ac-sub">Selecciona la tarea que vas a realizar en campo</p>
        </header>

        <!-- ORDEN: primero Horas operativas (el cierre de turno es la tarea
             principal del día) y después Reportar estado (novedad puntual). -->
        <main class="ac-lista">
            <!-- 1. Horas operativas: cierre de turno de 12 h -->
            <a class="ac-card is-horas" href="Registro-Diario.aspx?modo=horas">
                <span class="ac-card-ico is-horas" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="24" height="24" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <circle cx="12" cy="12" r="9"/>
                        <path d="M12 7v5l3.5 2"/>
                    </svg>
                </span>
                <span class="ac-card-txt">
                    <span class="ac-card-tit">Reportar horas operativas</span>
                    <span class="ac-card-desc">Registro de horas y cierre de turno</span>
                </span>
                <span class="ac-card-flecha" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="18" height="18" fill="none"
                         stroke="currentColor" stroke-width="2" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M9 5l7 7-7 7"/>
                    </svg>
                </span>
            </a>

            <!-- 2. Reportar estado: cambio en vivo, según novedad -->
            <a class="ac-card is-estado" href="Registro-Diario.aspx?modo=estado">
                <span class="ac-card-ico is-estado" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="24" height="24" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M13 2L4.5 13.5h6L11 22l8.5-11.5h-6L13 2z"/>
                    </svg>
                </span>
                <span class="ac-card-txt">
                    <span class="ac-card-tit">Reportar estado</span>
                    <span class="ac-card-desc">Cambios según novedad</span>
                </span>
                <span class="ac-card-flecha" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="18" height="18" fill="none"
                         stroke="currentColor" stroke-width="2" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M9 5l7 7-7 7"/>
                    </svg>
                </span>
            </a>

            <!-- 3. Reporte Base Monitoreo: panorama de todos los tajos -->
            <a class="ac-card is-matriz" href="Registro-Diario.aspx?modo=matriz">
                <span class="ac-card-ico is-matriz" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="24" height="24" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <rect x="3" y="3" width="7.5" height="11" rx="2"/>
                        <rect x="13.5" y="3" width="7.5" height="6.5" rx="2"/>
                        <rect x="13.5" y="12.5" width="7.5" height="8.5" rx="2"/>
                        <rect x="3" y="17" width="7.5" height="4" rx="2"/>
                    </svg>
                </span>
                <span class="ac-card-txt">
                    <span class="ac-card-tit">Reporte Base Monitoreo</span>
                    <span class="ac-card-desc">Monitoreo general por tajo, línea e historial</span>
                </span>
                <span class="ac-card-flecha" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="18" height="18" fill="none"
                         stroke="currentColor" stroke-width="2" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M9 5l7 7-7 7"/>
                    </svg>
                </span>
            </a>

            <!-- 4. Mapa operacional (SIEMPRE la última tarjeta) -->
            <a class="ac-card is-mapa" href="Bombeo.aspx">
                <span class="ac-card-ico is-mapa" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="24" height="24" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M9 4L3 6.5v13L9 17l6 2.5 6-2.5v-13L15 6.5 9 4z"/>
                        <path d="M9 4v13M15 6.5v13"/>
                        <path d="M12 7.2c1.5 0 2.7 1.2 2.7 2.7 0 2-2.7 4.1-2.7 4.1s-2.7-2.1-2.7-4.1c0-1.5 1.2-2.7 2.7-2.7z"/>
                    </svg>
                </span>
                <span class="ac-card-txt">
                    <span class="ac-card-tit">Ver mapa de bombeo</span>
                    <span class="ac-card-desc">Vista principal del mapa y estado de líneas</span>
                </span>
                <span class="ac-card-flecha" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="18" height="18" fill="none"
                         stroke="currentColor" stroke-width="2" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M9 5l7 7-7 7"/>
                    </svg>
                </span>
            </a>
        </main>

        <footer class="ac-pie">
            <p class="ac-pie-l1"><strong>Uso interno</strong> · Gerencia de Activos Eléctricos</p>
        </footer>
    </div>
</body>
</html>
