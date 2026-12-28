<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>Estado de Activos — Sistema de Bombeo</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <meta name="theme-color" content="#00649E">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.55" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <link rel="apple-touch-icon" sizes="180x180" href="../img/apple-touch-icon.png?v=17.55">
    <meta name="apple-mobile-web-app-title" content="Estado de Activos">
    <meta name="apple-mobile-web-app-capable" content="yes">

    <style>
        .ea-body {
            margin: 0;
            min-height: 100dvh;
            min-height: 100vh;
            background: #F3F7F9;
            font-family: "Segoe UI", Arial, sans-serif;
            color: #132D43;
            -webkit-font-smoothing: antialiased;
        }
        .ea-wrap {
            width: 100%;
            max-width: 1010px;
            margin: 0 auto;
            padding: 26px 16px 40px;
        }
        .ea-head {
            display: flex;
            align-items: flex-start;
            justify-content: space-between;
            gap: 14px;
            flex-wrap: wrap;
            margin-bottom: 20px;
        }
        .ea-marca {
            margin: 0 0 4px;
            font-size: 10.5px;
            font-weight: 700;
            letter-spacing: .08em;
            text-transform: uppercase;
            color: #00649e;
        }
        .ea-titulo {
            margin: 0 0 6px;
            font-size: 26px;
            font-weight: 800;
            line-height: 1.15;
            letter-spacing: -.02em;
        }
        .ea-sub {
            margin: 0;
            font-size: 14px;
            line-height: 1.45;
            color: #4E677D;
            max-width: 720px;
        }
        .ea-volver {
            flex: 0 0 auto;
            display: inline-flex;
            align-items: center;
            gap: 7px;
            height: 34px;
            padding: 0 12px;
            border: 1px solid #D8E3EA;
            border-radius: 10px;
            background: #ffffff;
            color: #132D43;
            font-size: .76rem;
            font-weight: 700;
            text-decoration: none;
            cursor: pointer;
        }
        .ea-volver:hover { background: #F3F7F9; }
        .ea-volver:focus-visible { outline: 2px solid #00649E; outline-offset: 2px; }
        .ea-volver i { color: #007C78; font-size: .72rem; }

        .ea-badge {
            display: inline-flex;
            align-items: center;
            gap: 7px;
            padding: 6px 11px;
            border-radius: 999px;
            background: #FFF1CD;
            color: #7A5B00;
            font-size: 11.5px;
            font-weight: 700;
        }

        .ea-card {
            border: 1px solid #D8E3EA;
            border-radius: 14px;
            background: #ffffff;
            box-shadow: 0 1px 3px rgba(15, 23, 42, .05);
            padding: 18px;
            margin-bottom: 16px;
        }
        .ea-card h2 {
            margin: 0 0 4px;
            font-size: 16px;
            font-weight: 700;
        }
        .ea-card p {
            margin: 0 0 4px;
            font-size: 13px;
            line-height: 1.5;
            color: #4E677D;
        }
        .ea-sec {
            list-style: none;
            margin: 14px 0 0;
            padding: 0;
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
            gap: 12px;
        }
        .ea-sec li {
            display: flex;
            gap: 12px;
            padding: 14px;
            border: 1px solid #EEF3F7;
            border-radius: 12px;
            background: #FBFDFE;
            min-width: 0;
        }
        .ea-sec-ico {
            flex: 0 0 auto;
            display: grid;
            place-items: center;
            width: 40px;
            height: 40px;
            border-radius: 11px;
            background: #E9F3FC;
            color: #00649e;
            font-size: 1rem;
        }
        .ea-sec h3 {
            margin: 0 0 4px;
            font-size: 14px;
            font-weight: 700;
        }
        .ea-sec p {
            margin: 0;
            font-size: 12.5px;
            line-height: 1.45;
            color: #4E677D;
        }
        .ea-sec strong { color: #132D43; }

        .ea-nota {
            display: flex;
            gap: 11px;
            padding: 13px 14px;
            border: 1px solid #BBD3F0;
            border-radius: 12px;
            background: #EFF6FF;
            color: #1E4E8C;
            font-size: 12.5px;
            line-height: 1.5;
        }
        .ea-nota i { margin-top: 2px; }
        .ea-pie {
            margin: 22px 0 0;
            text-align: center;
            font-size: 11.5px;
            color: #64748b;
        }
        .ea-pie strong { color: #475569; }
        @media (max-width: 560px) {
            .ea-wrap { padding: 18px 12px 30px; }
            .ea-titulo { font-size: 22px; }
            .ea-card { padding: 14px; }
            .ea-sec { grid-template-columns: 1fr; }
        }
    </style>
</head>
<body class="ea-body">
<div class="ea-wrap">

    <header class="ea-head">
        <div>
            <p class="ea-marca">Mina Cerrejón · Superintendencia de Energía</p>
            <h1 class="ea-titulo">Estado de Activos</h1>
            <p class="ea-sub">
                Consulta integral del inventario, la ubicación, la condición y la
                composición de los activos del Sistema de Bombeo.
            </p>
        </div>
        <a class="ea-volver" href="Acceso-Bombeo.aspx">
            <i class="fas fa-arrow-left" aria-hidden="true"></i>
            Volver al selector
        </a>
    </header>

    <section class="ea-card">
        <span class="ea-badge">
            <i class="fas fa-hard-hat" aria-hidden="true"></i>
            En construcción
        </span>
        <h2 style="margin-top:12px;">Alcance previsto</h2>
        <p>
            Esta vista todavía no está construida. Aquí se reunirá el estado
            del parque de bombas del Sistema de Bombeo. El contenido que sigue
            describe lo que ofrecerá la vista, sin datos simulados.
        </p>

        <ul class="ea-sec">
            <li>
                <span class="ea-sec-ico" aria-hidden="true"><i class="fas fa-sitemap"></i></span>
                <div>
                    <h3>Inventario de estaciones y asignaciones</h3>
                    <p>Estaciones de bombeo, bombas instaladas y líneas
                        asignadas. Una frontera entre el maestro técnico y el
                        estado operativo vigente.</p>
                </div>
            </li>
            <li>
                <span class="ea-sec-ico" aria-hidden="true"><i class="fas fa-map-marked-alt"></i></span>
                <div>
                    <h3>Ubicación</h3>
                    <p>Tajos, niveles, líneas, talleres y bodegas. La ubicación
                        física de cada equipo, coherente con el registro de
                        movimientos.</p>
                </div>
            </li>
            <li>
                <span class="ea-sec-ico" aria-hidden="true"><i class="fas fa-clipboard-check"></i></span>
                <div>
                    <h3>Estado y condición</h3>
                    <p>Operación, mantenimiento, reconstrucción y proyectos.
                        La condición técnica declarada y su disponibilidad.</p>
                </div>
            </li>
            <li>
                <span class="ea-sec-ico" aria-hidden="true"><i class="fas fa-cogs"></i></span>
                <div>
                    <h3>Composición técnica</h3>
                    <p>Bombas, motores, skid, boosters, barcazas y válvulas.
                        Los componentes que forman cada conjunto.</p>
                </div>
            </li>
            <li>
                <span class="ea-sec-ico" aria-hidden="true"><i class="fas fa-clipboard-list"></i></span>
                <div>
                    <h3>Gestión y trazabilidad</h3>
                    <p>Movimientos, componentes faltantes y observaciones. El
                        historial de lo que cambió y quién lo registró.</p>
                </div>
            </li>
            <li>
                <span class="ea-sec-ico" aria-hidden="true"><i class="fas fa-file-export"></i></span>
                <div>
                    <h3>Consulta con filtros y exportación a Excel</h3>
                    <p>Búsqueda por código, tipo, ubicación y condición.
                        Exportación del resultado filtrado.</p>
                </div>
            </li>
        </ul>
    </section>

    <div class="ea-nota">
        <i class="fas fa-database" aria-hidden="true"></i>
        <span>
            <strong>Fuentes previstas:</strong> el inventario maestro de activos
            (<code>BomActivos</code>) y los datos operativos de SharePoint
            (asignaciones, movimientos y estaciones). No se muestran datos de
            ejemplo ni exportaciones simuladas: cuando la vista esté construida
            leerá directamente esas fuentes.
        </span>
    </div>

    <p class="ea-pie"><strong>Uso interno</strong> · Gerencia de Activos Eléctricos</p>
</div>
</body>
</html>
