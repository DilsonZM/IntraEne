/* ============================================================================
   COMPONENTE REUTILIZABLE ? FORMULARIO "REPORTAR MOVIMIENTO" (v17.70)
   ----------------------------------------------------------------------------
   Extraído de pages/Reportar-Movimiento.aspx para renderizarse DENTRO de
   Estado-Activos.aspx (vista=movimientos) sin iframe y sin duplicar el motor.
   Devuelve el markup; los IDs son los mismos que usa reportar-movimiento.js.
   ============================================================================ */
(function (root) {
    "use strict";
    var HTML = `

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
                               placeholder="Buscar por código, modelo o nombre del equipo" autocomplete="off"
                               autocapitalize="off" spellcheck="false"
                               aria-describedby="rm-buscar-msg"
                               aria-autocomplete="list" aria-controls="rm-buscar-sug"
                               role="combobox" aria-expanded="false">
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
    `;
    root.MovimientoFormHTML = { html: function () { return HTML; } };
})(typeof window !== "undefined" ? window : globalThis);


