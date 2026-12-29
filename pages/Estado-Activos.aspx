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
    <link href="../css/energia.css?v=17.63" rel="stylesheet">
    <link href="../css/estado-activos.css?v=17.63" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <meta name="apple-mobile-web-app-title" content="Estado de Activos">
    <meta name="apple-mobile-web-app-capable" content="yes">
</head>
<body class="ea-body">
<div class="ea-wrap">

    <header class="ea-head">
        <div>
            <p class="ea-marca">Mina Cerrejón · Superintendencia de Energía</p>
            <h1 class="ea-titulo">Estado de Activos</h1>
            <p class="ea-sub">
                Recorrido de cada componente: ubicación física, condición técnica,
                montaje y estado operativo. Cada eje se lee de su fuente y no se
                infiere uno a partir del otro.
            </p>
        </div>
        <a class="ea-volver" href="Acceso-Bombeo.aspx">
            <i class="fas fa-arrow-left" aria-hidden="true"></i>
            Volver al selector
        </a>
    </header>

    <!-- ============================ VISTA GENERAL ============================ -->
    <div id="ea-vista">

        <section class="ea-card">
            <div class="ea-ind" id="ea-ind" role="group" aria-label="Indicadores de la flota"></div>
            <div class="ea-filtros">
                <label>Buscar
                    <input type="search" id="ea-q" placeholder="Código, modelo o estación"
                           autocomplete="off" aria-label="Buscar por código, modelo o estación">
                </label>
                <label>Tajo
                    <select id="ea-f-tajo" aria-label="Filtrar por tajo"></select>
                </label>
                <label>Ubicación
                    <select id="ea-f-ubic" aria-label="Filtrar por ubicación"></select>
                </label>
                <label>Condición técnica
                    <select id="ea-f-cond" aria-label="Filtrar por condición técnica"></select>
                </label>
                <label>Situación de montaje
                    <select id="ea-f-mont" aria-label="Filtrar por situación de montaje"></select>
                </label>
                <label>Tipo de bomba
                    <select id="ea-f-tipo" aria-label="Filtrar por tipo de bomba"></select>
                </label>
                <label>Estado operativo
                    <select id="ea-f-op" aria-label="Filtrar por estado operativo"></select>
                </label>
            </div>
            <div class="ea-acciones">
                <button type="button" class="ea-btn is-primary" id="ea-refrescar">
                    <i class="fas fa-sync-alt" aria-hidden="true"></i> Refrescar
                </button>
                <button type="button" class="ea-btn" id="ea-exportar">
                    <i class="fas fa-file-export" aria-hidden="true"></i> Exportar a Excel
                </button>
                <span class="ea-msg is-info" id="ea-msg" role="status" aria-live="polite"></span>
            </div>
        </section>

        <section class="ea-card">
            <div id="ea-resumen-tot" class="ea-msg is-info"></div>
            <div class="ea-tabla-wrap">
                <table class="ea-tabla" id="ea-tabla">
                    <thead>
                        <tr>
                            <th>Código</th>
                            <th>Modelo</th>
                            <th>Tipo</th>
                            <th>Ubicación actual</th>
                            <th>Condición técnica</th>
                            <th>Montaje</th>
                            <th>Estación</th>
                            <th>Estado operativo</th>
                            <th>Días en ubicación</th>
                            <th>Última actualización</th>
                            <th></th>
                        </tr>
                    </thead>
                    <tbody id="ea-tbody"></tbody>
                </table>
            </div>
            <p class="ea-vacio" id="ea-vacio" hidden></p>
        </section>
    </div>

    <!-- ============================ FICHA INDIVIDUAL ============================ -->
    <div id="ea-ficha" hidden>

        <p style="margin:0 0 10px;">
            <button type="button" class="ea-btn" id="ea-volver-lista">
                <i class="fas fa-arrow-left" aria-hidden="true"></i> Volver a la vista general
            </button>
        </p>

        <section class="ea-card">
            <div class="ea-ficha-head">
                <div>
                    <h2 class="ea-ficha-cod" id="ea-f-cod">—</h2>
                    <p class="ea-ficha-tipo" id="ea-f-tipo"></p>
                </div>
                <div>
                    <button type="button" class="ea-btn" id="ea-f-cond-btn" hidden>
                        <i class="fas fa-clipboard-check" aria-hidden="true"></i>
                        Registrar condición técnica
                    </button>
                </div>
            </div>
            <p class="ea-msg is-info" id="ea-f-actualizado"></p>

            <div class="ea-ficha-4">
                <div class="ea-f4">
                    <div class="ea-f4-k">Ubicación física</div>
                    <div class="ea-f4-v" id="ea-f4-ubic">—</div>
                    <div class="ea-f4-s" id="ea-f4-ubic-s"></div>
                </div>
                <div class="ea-f4">
                    <div class="ea-f4-k">Condición técnica</div>
                    <div class="ea-f4-v" id="ea-f4-cond">—</div>
                    <div class="ea-f4-s" id="ea-f4-cond-s"></div>
                </div>
                <div class="ea-f4">
                    <div class="ea-f4-k">Situación de montaje</div>
                    <div class="ea-f4-v" id="ea-f4-mont">—</div>
                    <div class="ea-f4-s" id="ea-f4-mont-s"></div>
                </div>
                <div class="ea-f4">
                    <div class="ea-f4-k">Estado operativo</div>
                    <div class="ea-f4-v" id="ea-f4-op">—</div>
                    <div class="ea-f4-s" id="ea-f4-op-s"></div>
                </div>
            </div>
        </section>

        <section class="ea-card">
            <h2>Recorrido del componente</h2>
            <p class="ea-msg is-info">Los hitos son eventos reales. Una bomba puede omitir etapas o repetir ciclos de reparación.</p>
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
        <strong>Uso interno</strong> · Gerencia de Activos Eléctricos
    </p>
</div>

<!-- ============================ DIÁLOGO CONDICIÓN ============================ -->
<dialog class="ea-dlg" id="ea-dlg" aria-labelledby="ea-dlg-tit">
    <h2 id="ea-dlg-tit">Registrar condición técnica</h2>
    <p class="sub" id="ea-dlg-sub"></p>
    <p class="ea-msg is-info" id="ea-dlg-ubic"></p>

    <label class="ea-campo">Equipo
        <input type="text" id="ea-d-equipo" readonly>
    </label>
    <label class="ea-campo">Condición anterior
        <input type="text" id="ea-d-ant" readonly>
    </label>
    <label class="ea-campo">Tipo de evento
        <select id="ea-d-evento"></select>
    </label>
    <label class="ea-campo">Condición nueva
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

<script src="../js/config.js?v=17.63"></script>
<script src="../js/env.js?v=17.63"></script>
<script src="../js/sharepoint-api.js?v=17.63"></script>
<script src="../js/situacion-equipo.js?v=17.63"></script>
<script src="../js/eventos-condicion.js?v=17.63"></script>
<script src="../js/trazabilidad.js?v=17.63"></script>
<script src="../js/xlsx-escritor.js?v=17.63"></script>
<script src="../js/estado-activos.js?v=17.63"></script>
</body>
</html>
