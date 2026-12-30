<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>Reportar movimiento — Sistema de Bombeo</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <meta name="theme-color" content="#007970">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.78" rel="stylesheet">
    <link href="../css/reportar-movimiento.css?v=17.78" rel="stylesheet">
    <link href="../css/buscador-global.css?v=17.78" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <link rel="apple-touch-icon" sizes="180x180" href="../img/apple-touch-icon.png?v=17.78">

    <script src="../js/config.js?v=17.78"></script>
    <script src="../js/env.js?v=17.78"></script>
    <!-- ORDEN IMPORTANTE: montaje-core y montaje-repo se declaran ANTES de
         sharepoint-api; éste construye `SPApi.montajeRepo` en su carga
         (`MontajeRepo.crear(...)`). Al revés quedaría null y el motor de
         montaje no podría reservar ni escribir. -->
    <script src="../js/montaje-core.js?v=17.78"></script>
    <script src="../js/montaje-repo.js?v=17.78"></script>
    <script src="../js/sharepoint-api.js?v=17.78"></script>
    <script src="../js/situacion-equipo.js?v=17.78"></script>
    <script src="../js/movimiento-comandos.js?v=17.78"></script>
    <script src="../js/ubicacion-fisica.js?v=17.78"></script>
    <script src="../js/eventos-condicion.js?v=17.78"></script>
</head>
<body class="rm-body">

    <!-- CABECERA INSTITUCIONAL DE LA VISTA -->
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
            <a class="rm-volver" href="Acceso-Bombeo.aspx" id="rm-volver">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                     stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <path d="M19 12H5M11 6l-6 6 6 6"/>
                </svg>
                Volver al selector
            </a>
            <a class="rm-volver" href="Conciliacion-Movimientos.aspx" id="rm-conciliacion" hidden
               style="margin-left:8px;">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                     stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <path d="M4 6h16M4 12h16M4 18h10"/>
                </svg>
                Conciliación
            </a>
            <a class="rm-volver" href="Estado-Activos.aspx" id="rm-trazabilidad" hidden
               style="margin-left:8px;">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                     stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <path d="M5 4v16M5 8h7l2 2h6M5 16h5l2-2h8"/>
                </svg>
                Ver trazabilidad
            </a>
        </div>
    </header>

    <main class="rm-wrap">

        <!-- TÍTULO + PASOS -->
        <div class="rm-heading">
            <div>
                <h1 class="rm-titulo">Reportar movimiento</h1>
                <p class="rm-sub">Verifica el equipo, la ubicación y la operación antes de confirmar.</p>
            </div>
            <ol class="rm-pasos" id="rm-pasos" aria-label="Pasos del registro">
                <li class="rm-paso is-now" data-paso="0"><i>1</i>Equipo</li>
                <b aria-hidden="true"></b>
                <li class="rm-paso" data-paso="1"><i>2</i>Operación</li>
                <b aria-hidden="true"></b>
                <li class="rm-paso" data-paso="2"><i>3</i>Revisión</li>
            </ol>
        </div>

        <div class="rm-grid">

            <!-- ====================================================
                 FORMULARIO (izquierda)
                 ==================================================== -->
            <div class="rm-card is-form">

                <!-- PASO 1 · EQUIPO -->
                <div class="rm-section">
                    <h2 class="rm-h2"><label for="rm-buscar-txt">Buscar equipo</label></h2>
                    <button type="button" class="rm-link" id="rm-cambiar" hidden>
                        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                             stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                            <path d="M3 11a9 9 0 1 1 2 7M3 5v6h6"/>
                        </svg>
                        Cambiar equipo
                    </button>
                </div>

                <div class="rm-buscar" id="rm-buscar-caja">
                    <div class="bs-campo rm-buscar-campo">
                        <svg class="bs-lupa rm-buscar-lupa" viewBox="0 0 24 24" fill="none"
                             stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                             stroke-linejoin="round" aria-hidden="true" focusable="false">
                            <path d="M17 10a7 7 0 1 1-14 0 7 7 0 0 1 14 0ZM15 15l6 6"/>
                        </svg>
                        <input class="bs-input rm-buscar-input" type="text" inputmode="search"
                               enterkeyhint="search" id="rm-buscar-txt"
                               aria-label="Buscar equipo"
                               placeholder="Buscar por código, modelo o nombre del equipo"
                               autocomplete="off" autocapitalize="off" spellcheck="false"
                               aria-describedby="rm-buscar-msg" aria-autocomplete="list"
                               aria-controls="rm-buscar-sug" role="combobox" aria-expanded="false">
                        <button type="button" class="bs-x rm-buscar-x" id="rm-buscar-x"
                                aria-label="Limpiar búsqueda" hidden>
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
                                 stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                                <path d="M6 6l12 12M18 6L6 18"/>
                            </svg>
                        </button>
                    </div>
                    <button type="button" class="rm-btn" id="rm-buscar-btn">Buscar</button>
                </div>

                <div class="rm-resultados bs-sug" id="rm-buscar-sug" role="listbox" hidden></div>
                <p class="rm-msg is-info" id="rm-buscar-msg" role="status" aria-live="polite" hidden></p>
                <div class="rm-resultados" id="rm-resultados" hidden></div>

                <!-- FICHA DE SITUACIÓN DEL EQUIPO -->
                <div class="rm-aviso is-info" id="rm-eq-ficha" hidden>
                    <div class="rm-ficha-linea">
                        <strong data-rm-eq-cod></strong>
                        <span data-rm-eq-tipo></span>
                        <span class="rm-chip" data-rm-eq-chip></span>
                    </div>
                    <div><small data-rm-eq-ubic></small></div>
                </div>
                <p class="rm-aviso" id="rm-eq-det" hidden role="alert"></p>

                <hr class="rm-rule">

                <!-- PASO 2 · OPERACIÓN -->
                <h2 class="rm-h2">¿Qué operación vas a realizar?</h2>
                <p class="rm-hint" id="rm-guia">Busca un equipo para comenzar.</p>

                <div class="rm-acciones" id="rm-acciones" role="group" aria-label="Operaciones disponibles"
                     hidden></div>

                <!-- Bloque de la operación (se muestra según la acción elegida) -->
                <div id="rm-bloque-operacion" hidden>

                    <!-- Campos de estación: Fitment y Traslado entre estaciones -->
                    <div class="rm-fields" id="rm-fields-vacante" hidden style="margin-top:16px;">
                        <label class="rm-field">
                            <span>Posición de destino <span class="rm-req">*</span></span>
                            <select id="rm-posicion-destino" aria-required="true"></select>
                        </label>
                    </div>

                    <!-- Destino físico: seis categorías -->
                    <div class="rm-tipos-slot" id="rm-tipos-slot" hidden>
                        <h3 class="rm-h3">Tipo de ubicación</h3>
                        <div class="rm-tipos" id="rm-tipos" role="group"
                             aria-label="Tipo de ubicación"></div>
                    </div>
                    <p class="rm-sinCat" id="rm-sinCat" hidden></p>

                    <!-- Campos del destino (se muestran según la categoría) -->
                    <div class="rm-fields" id="rm-fields">
                        <label class="rm-field" data-cat="estacion" hidden>
                            <span>Tajo <span class="rm-req">*</span></span>
                            <select id="rm-tajo" aria-required="true"></select>
                        </label>
                        <label class="rm-field" data-cat="estacion" hidden>
                            <span>Línea <span class="rm-req">*</span></span>
                            <select id="rm-linea" aria-required="true"></select>
                        </label>
                        <label class="rm-field" data-cat="estacion" hidden>
                            <span>Nivel <span class="rm-req">*</span></span>
                            <select id="rm-nivel" aria-required="true"></select>
                        </label>
                        <label class="rm-field" data-cat="estacion" hidden>
                            <span>Posición o estación <span class="rm-req">*</span></span>
                            <select id="rm-posicion" aria-required="true"></select>
                        </label>

                        <label class="rm-field" data-cat="taller-bombas" hidden>
                            <span>Taller o sede de bombas <span class="rm-req">*</span></span>
                            <select id="rm-inst-taller-bombas" aria-required="true"></select>
                        </label>
                        <label class="rm-field" data-cat="taller-recon" hidden>
                            <span>Taller de reconstrucción <span class="rm-req">*</span></span>
                            <select id="rm-inst-taller-recon" aria-required="true"></select>
                        </label>
                        <label class="rm-field" data-cat="patio" hidden>
                            <span>Patio y sector aplicable <span class="rm-req">*</span></span>
                            <select id="rm-inst-patio" aria-required="true"></select>
                        </label>
                        <label class="rm-field" data-cat="bodega" hidden>
                            <span>Bodega <span class="rm-req">*</span></span>
                            <select id="rm-inst-bodega" aria-required="true"></select>
                        </label>
                        <label class="rm-field" data-cat="bodega" hidden>
                            <span>Ubicación interna <em class="rm-opc">(opcional)</em></span>
                            <input type="text" id="rm-bodega-int" maxlength="60"
                                   placeholder="Estante, zona o pasillo" autocomplete="off">
                        </label>
                        <label class="rm-field" data-cat="mina" hidden>
                            <span>Zona o tajo <span class="rm-req">*</span></span>
                            <select id="rm-mina-zona" aria-required="true"></select>
                        </label>
                        <label class="rm-field" data-cat="mina" hidden>
                            <span>Punto de referencia <span class="rm-req">*</span></span>
                            <select id="rm-mina-ref" aria-required="true"></select>
                        </label>
                    </div>

                    <!-- Bomba entrante (sólo Reemplazo) -->
                    <div id="rm-bloque-entrante" hidden style="margin-top:16px;">
                        <label class="rm-field">
                            <span>Bomba entrante <span class="rm-req">*</span></span>
                            <select id="rm-entrante" aria-required="true"></select>
                        </label>
                    </div>

                    <!-- Condición de retiro (Defitment / Reemplazo) -->
                    <div class="rm-fields" id="rm-bloque-condicion" hidden style="margin-top:16px;">
                        <label class="rm-field">
                            <span>Condición de retiro <span class="rm-req">*</span></span>
                            <select id="rm-condicion" aria-required="true"></select>
                        </label>
                        <label class="rm-field">
                            <span>Motivo <em class="rm-opc">(opcional)</em></span>
                            <input type="text" id="rm-motivo" maxlength="120"
                                   placeholder="Motivo del retiro" autocomplete="off">
                        </label>
                    </div>
                </div>

                <!-- Fecha y hora del movimiento (hora de Colombia) -->
                <div class="rm-fields" id="rm-bloque-fecha" style="margin-top:14px;">
                    <label class="rm-field">
                        <span>Fecha y hora del movimiento <span class="rm-req">*</span></span>
                        <span class="rm-fecha">
                            <input type="text" id="rm-fecha-txt" class="rm-fecha-txt"
                                   readonly tabindex="0" autocomplete="off"
                                   aria-label="Fecha y hora del movimiento (hora de Colombia)"
                                   placeholder="DD/MM/AAAA · hh:mm a. m.">
                            <input type="datetime-local" id="rm-fecha" class="rm-fecha-native"
                                   aria-label="Selector de fecha y hora" tabindex="-1">
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                                 stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                                <circle cx="12" cy="12" r="9"/><path d="M12 6.8v5.6l3.8 2.3"/>
                            </svg>
                        </span>
                    </label>
                </div>

                <label class="rm-memo" id="rm-bloque-obs">
                    <span>Observaciones <em>(opcional)</em></span>
                    <textarea id="rm-obs" rows="2" maxlength="400"
                              placeholder="Agrega un detalle sobre el movimiento"></textarea>
                </label>
            </div>

            <!-- ====================================================
                 RESUMEN
                 ==================================================== -->
            <aside class="rm-card is-resumen" aria-label="Resumen del movimiento">
                <h2 class="rm-resumen-tit">Resumen del movimiento</h2>

                <div class="rm-equipo">
                    <span class="rm-equipo-ico" aria-hidden="true">
                        <svg viewBox="0 0 72 54" fill="none" stroke="currentColor"
                             stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">
                            <path fill="#d1e6f1" stroke="none"
                                  d="M5 45h61v4H5zM11 37h6v8h-6zm30-1h6v9h-6zm15 0h6v9h-6z"/>
                            <path fill="#e4f3fa" stroke="none" d="M13 21V9h11v15M10 9h17V5H10Z"/>
                            <path fill="#afd5e8" stroke="none"
                                  d="M29 23h9v11h-9zM38 17h21q6 0 6 7v9q0 6-6 6H38z"/>
                            <path d="M42 21h17m-17 5h17m-17 5h17m-17 4h17M44 17v-5h10v5M7 27H3v6h6"/>
                            <circle cx="19" cy="29" r="13" fill="#77c1c1" stroke="none"/>
                            <circle cx="19" cy="29" r="8.5" fill="#ecfafc" stroke="none"/>
                            <circle cx="19" cy="29" r="3" fill="none"/>
                        </svg>
                    </span>
                    <span class="rm-equipo-txt">
                        <b class="rm-equipo-cod" id="rm-res-cod">Sin equipo</b>
                        <span class="rm-equipo-tipo" id="rm-res-tipo">Busca un código o nombre</span>
                        <span class="rm-equipo-desc" id="rm-res-desc" hidden></span>
                    </span>
                </div>

                <div style="margin-top:12px;">
                    <span class="rm-chip is-inicial" id="rm-res-op" hidden>
                        <span id="rm-res-op-txt">Selecciona una operación</span>
                    </span>
                </div>

                <div class="rm-ruta">
                    <div class="rm-parada">
                        <span class="rm-parada-ico" aria-hidden="true">
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                                 stroke-linecap="round" stroke-linejoin="round">
                                <circle cx="12" cy="12" r="8"/><circle cx="12" cy="12" r="3"/>
                            </svg>
                        </span>
                        <span class="rm-parada-lbl">Ubicación actual</span>
                        <b class="rm-parada-val" id="rm-res-origen">Por consultar</b>
                        <p class="rm-parada-sub" id="rm-res-origen-sub"></p>
                    </div>
                    <div class="rm-parada">
                        <span class="rm-parada-ico" aria-hidden="true">
                            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                                 stroke-linecap="round" stroke-linejoin="round">
                                <path d="M12 22S4 14.6 4 9.5a8 8 0 0 1 16 0C20 14.6 12 22 12 22Z"/>
                                <circle cx="12" cy="9.5" r="3"/>
                            </svg>
                        </span>
                        <span class="rm-parada-lbl">Destino</span>
                        <b class="rm-parada-val" id="rm-res-destino">Por seleccionar</b>
                        <p class="rm-parada-sub" id="rm-res-destino-sub"></p>
                    </div>
                </div>

                <hr class="rm-rule">

                <div class="rm-feat">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                         stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <circle cx="12" cy="12" r="9"/><path d="M12 6.8v5.6l3.8 2.3"/>
                    </svg>
                    <div>
                        <span class="rm-parada-lbl">Fecha y hora · Colombia</span>
                        <span class="rm-feat-val" id="rm-res-fecha">Sin fecha</span>
                    </div>
                </div>

                <div class="rm-feat">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                         stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <path d="M16 7.2a4 4 0 1 1-8 0 4 4 0 1 1 8 0Z"/>
                        <path d="M4 21v-2a6 5 0 0 1 6-5h4a6 5 0 0 1 6 5v2"/>
                    </svg>
                    <div>
                        <span class="rm-parada-lbl">Reportado por</span>
                        <span class="rm-feat-val" id="rm-res-responsable">Usuario de la sesión</span>
                    </div>
                </div>

                <div class="rm-ultimo" id="rm-ultimo" hidden>
                    <span id="rm-ultimo-txt"></span>
                    <button type="button" class="rm-hist-btn" id="rm-ver-hist">Ver historial</button>
                </div>

                <p class="rm-aviso is-error" id="rm-aviso" hidden role="status" aria-live="polite"></p>
                <p class="rm-aviso is-warn" id="rm-bloqueo" hidden role="alert"></p>

                <div class="rm-resumen-pie">
                    <button type="button" class="rm-btn is-primary" id="rm-revisar" disabled>
                        Revisar movimiento
                        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
                             stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                            <path d="M4 12h16m-7-7 7 7-7 7"/>
                        </svg>
                    </button>
                </div>
            </aside>
        </div>

        <!-- Historial de movimientos del equipo -->
        <section class="rm-card" id="rm-historial" hidden style="margin-top:21px;padding:18px 22px;"
                 aria-labelledby="rm-hist-tit">
            <h2 class="rm-h2" id="rm-hist-tit">Historial de movimientos</h2>
            <div id="rm-hist-lista" style="margin-top:10px;display:flex;flex-direction:column;gap:8px;"></div>
        </section>

        <!-- PIE -->
        <footer class="rm-pie">
            <div class="rm-pie-nota">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9"
                     stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                    <circle cx="12" cy="12" r="9"/><path d="M12 11v5m0-9v.6"/>
                </svg>
                <span>Uso interno · las ubicaciones provienen de SharePoint</span>
            </div>
            <span>Gerencia de Activos Eléctricos</span>
        </footer>
    </main>

    <!-- DIÁLOGO DE REVISIÓN -->
    <dialog class="rm-dlg" id="rm-dlg" aria-labelledby="rm-dlg-tit">
        <button type="button" class="rm-dlg-close" id="rm-dlg-cerrar" aria-label="Cerrar">×</button>
        <h2 id="rm-dlg-tit">Revisar movimiento</h2>
        <p class="rm-dlg-sub" id="rm-dlg-sub"></p>
        <div class="rm-dlg-route" id="rm-dlg-route"></div>
        <div class="rm-dlg-efectos" id="rm-dlg-efectos"></div>
        <p class="rm-dlg-obs" id="rm-dlg-obs" hidden></p>
        <p class="rm-dlg-msg" id="rm-dlg-msg" hidden role="alert"></p>
        <div class="rm-dlg-acc">
            <button type="button" class="rm-btn is-sec" id="rm-dlg-editar">Editar</button>
            <button type="button" class="rm-btn is-sec" id="rm-dlg-cancelar">Cancelar</button>
            <button type="button" class="rm-btn" id="rm-dlg-confirmar">Confirmar movimiento</button>
        </div>
    </dialog>

<script src="../js/conciliacion-movimientos.js?v=17.78"></script>
<script src="../js/reportar-movimiento.js?v=17.78"></script>
</body>
</html>


