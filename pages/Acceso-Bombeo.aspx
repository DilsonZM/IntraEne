<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>Sistema de Bombeo</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <meta name="theme-color" content="#00649E">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.90" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <link rel="apple-touch-icon" sizes="180x180" href="../img/apple-touch-icon.png?v=17.90">

    <meta name="application-name" content="Sistema de Bombeo">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-title" content="Sistema de Bombeo">
    <meta name="apple-mobile-web-app-status-bar-style" content="default">

    <!-- ============================================================
         PÁGINA PADRE DEL QR — Sistema de Bombeo (SEIS ACCESOS)
         ------------------------------------------------------------
         Primera pantalla que ve alguien que escanea el QR de campo.
         No consulta listas ni datos operativos: solo presenta los
         accesos y navega. Así abre al instante incluso con señal
         débil.

         Todo el CSS del layout vive aquí para que no haya parpadeo
         mientras baja la hoja externa. Las rutas son RELATIVAS.
         ============================================================ -->
    <style>
        /* ---------- Superficie ---------- */
        .ac-body {
            min-height: 100dvh;
            min-height: 100vh;
            display: flex;
            flex-direction: column;
            justify-content: center;
            align-items: center;
            margin: 0;
            padding: 24px 16px;
            padding-top: calc(24px + env(safe-area-inset-top));
            padding-bottom: calc(24px + env(safe-area-inset-bottom));
            background-color: #F3F7F9;
            background-image:
                radial-gradient(120% 62% at 50% 0%,
                    rgba(0, 175, 170, .10) 0%,
                    rgba(0, 175, 170, .04) 38%,
                    rgba(243, 247, 249, 0) 72%);
            background-repeat: no-repeat;
            font-family: "Segoe UI", Arial, sans-serif;
            color: #132D43;
            -webkit-font-smoothing: antialiased;
        }
        .ac-contorno {
            position: absolute;
            top: 0; left: 0;
            width: 100%; height: 460px;
            z-index: 0;
            pointer-events: none;
        }
        .ac-wrap {
            position: relative;
            z-index: 1;
            width: 100%;
            max-width: 1010px;
            padding: 22px 0 8px;
        }

        /* ---------- Cabecera ---------- */
        .ac-head {
            display: flex;
            flex-direction: column;
            align-items: center;
            text-align: center;
            margin-bottom: 34px;
        }
        .ac-logo {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 56px; height: 56px;
            margin-bottom: 15px;
            border-radius: 17px;
            background: linear-gradient(140deg, #00837f, #00afaa);
            box-shadow: 0 6px 15px rgba(0, 116, 111, .18);
            color: #fff;
        }
        .ac-logo svg { display: block; }
        .ac-marca {
            margin: 0 0 8px;
            font-size: 11.5px;
            font-weight: 700;
            letter-spacing: 1.35px;
            text-transform: uppercase;
            color: #006f6b;
        }
        .ac-titulo {
            margin: 0 0 8px;
            font-size: 34px;
            font-weight: 770;
            line-height: 1.18;
            letter-spacing: -1.1px;
            color: #0f172a;
        }
        .ac-sub {
            margin: 0;
            font-size: 15px;
            line-height: 1.5;
            color: #506477;
        }

        /* ---------- Dos columnas: Consultar | Reportar ----------
           En PC y tablet van lado a lado; en pantallas estrechas se apilan
           primero CONSULTAR y después REPORTAR (orden del HTML). */
        .ac-grupos {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 32px;
            align-items: start;
        }
        .ac-grupo { min-width: 0; }
        .ac-grupo[hidden] { display: none; }
        .ac-grupo-tit {
            display: flex;
            align-items: center;
            gap: 14px;
            margin: 0 2px 15px;
            font-size: 13px;
            font-weight: 700;
            letter-spacing: 1.4px;
            text-transform: uppercase;
            color: var(--ac-ink);
        }
        .ac-grupo-tit::after {
            content: "";
            flex: 1;
            height: 1px;
            background: #c9dce2;
        }
        /* Azul para Consultar; verde azulado para Reportar. */
        .ac-grupo.is-consultar  { --ac-ink: #00649e; --ac-pale: #e9f3fc; }
        .ac-grupo.is-reportar   { --ac-ink: #007e76; --ac-pale: #e1f6f3; }

        /* ---------- Tarjetas ---------- */
        .ac-lista {
            display: flex;
            flex-direction: column;
            gap: 13px;
            margin: 0;
            padding: 0;
            list-style: none;
        }
        .ac-lista li { min-width: 0; }
        .ac-lista li[hidden] { display: none; }

        .ac-card {
            display: flex;
            align-items: center;
            gap: 17px;
            width: 100%;
            min-height: 106px;
            padding: 18px 20px;
            box-sizing: border-box;
            border: 1px solid #dbe5ea;
            border-radius: 15px;
            background: #ffffff;
            box-shadow: 0 3px 9px rgba(30, 72, 99, .03);
            text-decoration: none;
            color: inherit;
            cursor: pointer;
            transition: box-shadow .18s ease, border-color .18s ease, background .18s ease;
            -webkit-tap-highlight-color: transparent;
        }
        .ac-card:hover {
            border-color: var(--ac-ink);
            box-shadow: 0 4px 12px rgba(21, 54, 93, .06);
            text-decoration: none;
            color: inherit;
        }
        .ac-card:active { background: var(--ac-pale); }
        .ac-card:focus-visible {
            outline: 3px solid #007b81;
            outline-offset: 3px;
        }

        .ac-card-sym {
            display: grid;
            place-items: center;
            width: 52px; height: 52px;
            flex: 0 0 auto;
            border-radius: 14px;
            background: var(--ac-pale);
            color: var(--ac-ink);
        }
        .ac-card-sym svg { display: block; }

        .ac-card-txt {
            display: flex;
            flex-direction: column;
            gap: 5px;
            min-width: 0;
            flex: 1 1 auto;
            text-align: left;
        }
        .ac-card-tit {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 5px 10px;
            margin: 0;
            font-size: 18px;
            font-weight: 690;
            letter-spacing: -.35px;
            line-height: 1.35;
            color: #0f172a;
            overflow-wrap: break-word;
            word-break: break-word;
        }
        .ac-card-desc {
            display: block;
            margin: 0;
            font-size: 14px;
            font-weight: 400;
            line-height: 1.45;
            color: #506477;
            overflow-wrap: break-word;
        }
        .ac-tag {
            display: inline-block;
            padding: 4px 8px;
            border-radius: 6px;
            background: #fff3d8;
            color: #875000;
            font-size: 11px;
            font-weight: 600;
            letter-spacing: 0;
            white-space: nowrap;
        }
        .ac-card-flecha {
            display: flex;
            align-items: center;
            justify-content: center;
            margin-left: auto;
            flex: 0 0 auto;
            width: 19px; height: 19px;
            color: #738a9a;
            transition: color .18s ease;
        }
        .ac-card:hover .ac-card-flecha { color: var(--ac-ink); }
        .ac-card-flecha svg { display: block; }

        /* ---------- Pie ---------- */
        .ac-pie {
            margin: 35px 0 0;
            text-align: center;
            font-size: 12px;
            color: #566d7c;
        }
        .ac-pie b { color: #475569; font-weight: 700; }
        .ac-pie span { margin: 0 10px; color: #9babb8; }

        .ac-nota {
            margin: 14px 0 0;
            padding: 10px 12px;
            border: 1px solid #d8e3ea;
            border-radius: 10px;
            background: #ffffff;
            font-size: 12.5px;
            line-height: 1.45;
            color: #4E677D;
            text-align: center;
        }
        .ac-nota[hidden] { display: none; }

        .ac-toast {
            position: fixed;
            left: 50%;
            bottom: calc(24px + env(safe-area-inset-bottom));
            transform: translate(-50%, 8px);
            z-index: 40;
            max-width: min(420px, 88vw);
            padding: 11px 15px;
            border-radius: 11px;
            background: #132D43;
            color: #FFFFFF;
            font-family: "Segoe UI", Arial, sans-serif;
            font-size: 13px;
            line-height: 1.4;
            box-shadow: 0 8px 24px rgba(15, 23, 42, .24);
            opacity: 0;
            transition: opacity .18s ease, transform .18s ease;
        }
        .ac-toast[hidden] { display: none; }
        .ac-toast.is-visible { opacity: 1; transform: translate(-50%, 0); }

        /* ---------- Ajustes por tamaño ---------- */

        /* Tablet y escritorio con poca altura. */
        @media (min-width: 741px) and (max-height: 720px) {
            .ac-wrap { padding: 18px 0; }
            .ac-head { margin-bottom: 19px; }
            .ac-titulo { font-size: 28px; }
            .ac-logo { width: 44px; height: 44px; border-radius: 13px; margin-bottom: 10px; }
            .ac-card { min-height: 91px; padding-block: 12px; }
            .ac-pie { margin-top: 21px; }
        }

        /* Entre 741 y 970 px: tarjetas más compactas, aún en 2 columnas. */
        @media (max-width: 970px) and (min-width: 741px) {
            .ac-grupos { gap: 18px; }
            .ac-card { padding: 14px; gap: 12px; min-height: 117px; }
            .ac-card-sym { width: 42px; height: 42px; border-radius: 11px; }
            .ac-card-sym svg { width: 23px; height: 23px; }
            .ac-card-tit { font-size: 16.5px; }
            .ac-card-desc { font-size: 13px; }
            .ac-tag { font-size: 10px; }
            .ac-card-flecha { width: 15px; height: 15px; }
        }

        /* Pantallas estrechas y móvil: UNA columna, primero Consultar y
           después Reportar. */
        @media (max-width: 740px) {
            .ac-body { justify-content: flex-start; padding-top: 24px; }
            .ac-wrap { padding: 24px 0 8px; }
            .ac-grupos { grid-template-columns: 1fr; gap: 23px; }
            .ac-head { margin-bottom: 21px; }
            .ac-titulo { font-size: 26px; }
            .ac-sub { font-size: 14px; }
            .ac-logo { width: 44px; height: 44px; border-radius: 13px; margin-bottom: 12px; }
            .ac-marca { font-size: 10px; letter-spacing: .65px; }
            .ac-grupo-tit { font-size: 11.5px; margin-bottom: 9px; }
            .ac-lista { gap: 8px; }
            .ac-card { min-height: 85px; padding: 12px; gap: 12px; }
            .ac-card-sym { width: 42px; height: 42px; border-radius: 12px; }
            .ac-card-tit { font-size: 16px; }
            .ac-card-desc { font-size: 13px; }
            .ac-pie { margin-top: 24px; font-size: 11px; }
        }

        @media (max-width: 420px) {
            .ac-titulo { font-size: 23px; letter-spacing: -.6px; }
            .ac-card { padding: 11px; gap: 10px; }
            .ac-card-sym { width: 36px; height: 36px; border-radius: 10px; }
            .ac-card-sym svg { width: 20px; height: 20px; }
        }

        @media (prefers-reduced-motion: reduce) {
            .ac-card, .ac-card-flecha, .ac-toast { transition: none; }
            .ac-card:hover .ac-card-flecha { transform: none; }
        }
    </style>
</head>
<body class="ac-body">
    <!-- Curvas de nivel decorativas: patrón de la máquina de referencia,
         dibujado en SVG inline (sin dependencias externas). -->
    <svg class="ac-contorno" viewBox="0 0 1440 460" preserveAspectRatio="none" aria-hidden="true">
        <g stroke="#007c81" stroke-width="1" opacity=".13" fill="none">
            <path d="M-10 346C76 235 166 367 209 215S421 183 468 57S521 -36 594 -62"/>
            <path transform="translate(12 8)" d="M-10 346C76 235 166 367 209 215S421 183 468 57S521 -36 594 -62"/>
            <path transform="translate(24 16)" d="M-10 346C76 235 166 367 209 215S421 183 468 57S521 -36 594 -62"/>
            <path transform="translate(36 24)" d="M-10 346C76 235 166 367 209 215S421 183 468 57S521 -36 594 -62"/>
            <path transform="translate(48 32)" d="M-10 346C76 235 166 367 209 215S421 183 468 57S521 -36 594 -62"/>
            <path transform="translate(60 40)" d="M-10 346C76 235 166 367 209 215S421 183 468 57S521 -36 594 -62"/>
            <path transform="translate(72 48)" d="M-10 346C76 235 166 367 209 215S421 183 468 57S521 -36 594 -62"/>
            <path transform="translate(84 56)" d="M-10 346C76 235 166 367 209 215S421 183 468 57S521 -36 594 -62"/>
            <path d="M926 -20C981 150 1182 10 1166 176S1408 197 1451 350"/>
            <path transform="translate(11 10)" d="M926 -20C981 150 1182 10 1166 176S1408 197 1451 350"/>
            <path transform="translate(22 20)" d="M926 -20C981 150 1182 10 1166 176S1408 197 1451 350"/>
            <path transform="translate(33 30)" d="M926 -20C981 150 1182 10 1166 176S1408 197 1451 350"/>
            <path transform="translate(44 40)" d="M926 -20C981 150 1182 10 1166 176S1408 197 1451 350"/>
            <path transform="translate(55 50)" d="M926 -20C981 150 1182 10 1166 176S1408 197 1451 350"/>
            <path transform="translate(66 60)" d="M926 -20C981 150 1182 10 1166 176S1408 197 1451 350"/>
            <path transform="translate(77 70)" d="M926 -20C981 150 1182 10 1166 176S1408 197 1451 350"/>
        </g>
    </svg>

    <div class="ac-wrap">

        <header class="ac-head">
            <!-- Símbolo de agua, igual al de la máquina de referencia. -->
            <div class="ac-logo" aria-hidden="true">
                <svg viewBox="0 0 24 24" width="31" height="31" fill="none"
                     stroke="currentColor" stroke-width="1.55" stroke-linecap="round"
                     stroke-linejoin="round">
                    <path d="M12 2C10 5 4.8 10 4.8 14.1a7.2 7.2 0 1 0 14.4 0C19.2 10 14 5 12 2Z"/>
                    <path d="M8.6 14.2q.3 3.1 3.4 3.6"/>
                </svg>
            </div>
            <p class="ac-marca">Mina Cerrejón · Superintendencia de Energía</p>
            <h1 class="ac-titulo">Sistema de Bombeo</h1>
            <p class="ac-sub">Selecciona la tarea que quieres realizar.</p>
        </header>

        <nav class="ac-grupos" aria-label="Accesos de bombeo">
            <!-- ============================================================
                 CONSULTAR — azul. Tres accesos.
                 ============================================================ -->
            <section class="ac-grupo is-consultar" aria-labelledby="ac-tit-consultar">
                <h2 class="ac-grupo-tit" id="ac-tit-consultar">Consultar</h2>
                <ul class="ac-lista">
                    <!-- 1 · MAPA: misma ruta que «Ver mapa de bombeo». -->
                    <li>
                        <a class="ac-card" href="Bombeo.aspx">
                            <span class="ac-card-sym" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="26" height="26" fill="none"
                                     stroke="currentColor" stroke-width="1.8" stroke-linecap="round"
                                     stroke-linejoin="round">
                                    <path d="M2.5 5 9 2.5l6 2.5 6.5-2.5V19L15 21.5 9 19l-6.5 2.5ZM9 2.5V19m6-14v16.5"/>
                                </svg>
                            </span>
                            <span class="ac-card-txt">
                                <span class="ac-card-tit">Mapa</span>
                                <span class="ac-card-desc">Consulta el mapa y el estado de las líneas.</span>
                            </span>
                            <span class="ac-card-flecha" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="19" height="19" fill="none"
                                     stroke="currentColor" stroke-width="2" stroke-linecap="round"
                                     stroke-linejoin="round"><path d="M9 5l7 7-7 7"/></svg>
                            </span>
                        </a>
                    </li>
                    <!-- 2 · REPORTE BASE: la matriz de Reporte Base Monitoreo,
                         conservando su modo y parámetros. -->
                    <li>
                        <a class="ac-card" href="Registro-Diario.aspx?modo=matriz">
                            <span class="ac-card-sym" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="26" height="26" fill="none"
                                     stroke="currentColor" stroke-width="1.8" stroke-linecap="round"
                                     stroke-linejoin="round">
                                    <rect x="3" y="3" width="7" height="10" rx="1.5"/>
                                    <rect x="14" y="3" width="7" height="6" rx="1.5"/>
                                    <rect x="3" y="17" width="7" height="4" rx="1.5"/>
                                    <rect x="14" y="13" width="7" height="8" rx="1.5"/>
                                </svg>
                            </span>
                            <span class="ac-card-txt">
                                <span class="ac-card-tit">Reporte Base</span>
                                <span class="ac-card-desc">Monitorea tajos, líneas e historial de estados.</span>
                            </span>
                            <span class="ac-card-flecha" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="19" height="19" fill="none"
                                     stroke="currentColor" stroke-width="2" stroke-linecap="round"
                                     stroke-linejoin="round"><path d="M9 5l7 7-7 7"/></svg>
                            </span>
                        </a>
                    </li>
                    <!-- 3 · ESTADO DE ACTIVOS: vista en construcción. Enlaza a su
                         presentación; el rótulo lo identifica. -->
                    <li>
                        <a class="ac-card" href="Estado-Activos.aspx">
                            <span class="ac-card-sym" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="26" height="26" fill="none"
                                     stroke="currentColor" stroke-width="1.8" stroke-linecap="round"
                                     stroke-linejoin="round">
                                    <path d="M12 2 2.8 7v10l9.2 5 9.2-5V7ZM3 7l9 5 9-5m-9 5v10M7.5 4.5l9.1 5"/>
                                </svg>
                            </span>
                            <span class="ac-card-txt">
                                <span class="ac-card-tit">Estado de Activos
                                    <span class="ac-tag">En construcción</span>
                                </span>
                                <span class="ac-card-desc">Revisa el inventario, la ubicación y la condición de los equipos.</span>
                            </span>
                            <span class="ac-card-flecha" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="19" height="19" fill="none"
                                     stroke="currentColor" stroke-width="2" stroke-linecap="round"
                                     stroke-linejoin="round"><path d="M9 5l7 7-7 7"/></svg>
                            </span>
                        </a>
                    </li>
                </ul>
            </section>

            <!-- ============================================================
                 REPORTAR — verde azulado. Tres accesos.
                 ============================================================ -->
            <section class="ac-grupo is-reportar" data-ac-bloque="reportar" aria-labelledby="ac-tit-reportar">
                <h2 class="ac-grupo-tit" id="ac-tit-reportar">Reportar</h2>
                <ul class="ac-lista">
                    <!-- 4 · REPORTAR FIN DE TURNO: flujo de Horas operativas,
                         SIN ejecutar el cierre ni cerrar la sesión. -->
                    <li>
                        <a class="ac-card" href="Registro-Diario.aspx?modo=horas">
                            <span class="ac-card-sym" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="26" height="26" fill="none"
                                     stroke="currentColor" stroke-width="1.8" stroke-linecap="round"
                                     stroke-linejoin="round">
                                    <circle cx="12" cy="12" r="9"/>
                                    <path d="M12 6.8v5.6l3.8 2.3"/>
                                </svg>
                            </span>
                            <span class="ac-card-txt">
                                <span class="ac-card-tit">Reportar fin de turno</span>
                                <span class="ac-card-desc">Registra las horas operativas y cierra el turno.</span>
                            </span>
                            <span class="ac-card-flecha" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="19" height="19" fill="none"
                                     stroke="currentColor" stroke-width="2" stroke-linecap="round"
                                     stroke-linejoin="round"><path d="M9 5l7 7-7 7"/></svg>
                            </span>
                        </a>
                    </li>
                    <!-- 5 · REPORTAR CAMBIO DE ESTADO: flujo «Reportar estado».
                         Se oculta si el rol no puede registrar (ver JS). -->
                    <li data-ac-toggle="estado">
                        <a class="ac-card" href="Registro-Diario.aspx?modo=estado">
                            <span class="ac-card-sym" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="26" height="26" fill="none"
                                     stroke="currentColor" stroke-width="1.8" stroke-linecap="round"
                                     stroke-linejoin="round">
                                    <path d="M2 12h5l3.3-9 4.1 18 3.1-9H22"/>
                                </svg>
                            </span>
                            <span class="ac-card-txt">
                                <span class="ac-card-tit">Reportar cambio de estado</span>
                                <span class="ac-card-desc">Registra una novedad operativa durante el turno.</span>
                            </span>
                            <span class="ac-card-flecha" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="19" height="19" fill="none"
                                     stroke="currentColor" stroke-width="2" stroke-linecap="round"
                                     stroke-linejoin="round"><path d="M9 5l7 7-7 7"/></svg>
                            </span>
                        </a>
                    </li>
                    <!-- 6 · REPORTAR MOVIMIENTO: vista nueva de ubicación
                         física. Se oculta si el rol no gestiona movimientos. -->
                    <li data-ac-toggle="movimiento">
                        <a class="ac-card" href="Estado-Activos.aspx?vista=movimientos&amp;modo=campo">
                            <span class="ac-card-sym" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="26" height="26" fill="none"
                                     stroke="currentColor" stroke-width="1.8" stroke-linecap="round"
                                     stroke-linejoin="round">
                                    <path d="M12 21S4.6 14.3 4.6 9.5a7.4 7.4 0 0 1 14.8 0C19.4 14.3 12 21 12 21Z"/>
                                    <circle cx="12" cy="9.4" r="2.7"/>
                                </svg>
                            </span>
                            <span class="ac-card-txt">
                                <span class="ac-card-tit">Reportar movimiento</span>
                                <span class="ac-card-desc">Registra la ubicación inicial de un equipo o su traslado.</span>
                            </span>
                            <span class="ac-card-flecha" aria-hidden="true">
                                <svg viewBox="0 0 24 24" width="19" height="19" fill="none"
                                     stroke="currentColor" stroke-width="2" stroke-linecap="round"
                                     stroke-linejoin="round"><path d="M9 5l7 7-7 7"/></svg>
                            </span>
                        </a>
                    </li>
                </ul>
            </section>
        </nav>

        <p class="ac-nota" id="ac-nota-perfil" hidden></p>

        <footer class="ac-pie">
            <b>Uso interno</b><span>·</span>Gerencia de Activos Eléctricos
        </footer>
    </div>

    <script src="../js/config.js?v=17.90"></script>
    <script src="../js/env.js?v=17.90"></script>
    <script src="../js/sharepoint-api.js?v=17.90"></script>
    <script src="../js/acceso-bombeo.js?v=17.90"></script>
</body>
</html>

