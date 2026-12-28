/* ============================================================================
   CONCILIACIÓN DE MOVIMIENTOS — vista administrativa (v17.58)
   Página: pages/Conciliacion-Movimientos.aspx
   ----------------------------------------------------------------------------
   Lista los movimientos de BomMovimientosBombas que NO están en «Completado»,
   con su diagnóstico y la acción recomendada. Cada acción exige permiso
   administrativo, confirmación explícita y deja trazabilidad en el propio
   registro (DetalleResultado) y en el intento correspondiente.

   No libera reservas ajenas. No sobrescribe movimientos posteriores.
   ============================================================================ */
(function (root) {
    "use strict";

    var api = null;
    var CC = null;

    var ui = {
        permiso: null,
        items: [],
        cargando: false,
        accionActual: null
    };

    function $(s, c) { return (c || document).querySelector(s); }
    function esc(v) {
        return String(v == null ? "" : v)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }
    function txt(v) { return String(v == null ? "" : v).trim(); }

    function textoColombia(v) {
        var d = v instanceof Date ? v : new Date(txt(v));
        if (isNaN(d.getTime())) return "—";
        try {
            var f = new Intl.DateTimeFormat("en-GB", {
                timeZone: "America/Bogota", year: "numeric", month: "2-digit",
                day: "2-digit", hour: "2-digit", minute: "2-digit", hour12: false
            }).formatToParts(d);
            var o = {};
            (f || []).forEach(function (p) { o[p.type] = p.value; });
            var hh = Number(o.hour); if (o.hour === "24" || hh === 24) hh = 0;
            var h12 = hh % 12; if (h12 === 0) h12 = 12;
            return o.day + "/" + o.month + "/" + o.year + " · " + h12 + ":"
                + String(o.minute).padStart(2, "0") + " " + (hh < 12 ? "a. m." : "p. m.");
        } catch (e) { return d.toISOString(); }
    }

    function msg(texto, tipo) {
        var el = $("#cc-msg");
        if (!el) return;
        if (!texto) { el.hidden = true; el.textContent = ""; return; }
        el.hidden = false;
        el.className = "rm-msg is-" + (tipo || "info");
        el.textContent = texto;
    }

    /* ---------- Pintado de la tabla ------------------------------------- */
    function pintar(items) {
        ui.items = items || [];
        var cont = $("#cc-lista");
        if (!cont) return;
        if (!ui.items.length) {
            cont.innerHTML = "<div class='rm-sinCat'>No hay movimientos pendientes: "
                + "todos están en Completado.</div>";
            pintarResumen();
            return;
        }
        cont.innerHTML = "<table class='rm-conc-tabla'><thead><tr>"
            + "<th>Equipo</th><th>Movimiento</th><th>Fecha</th><th>Antigüedad</th>"
            + "<th>Origen → Destino</th><th>Ubicación actual</th><th>Diagnóstico</th>"
            + "<th>Acción recomendada</th></tr></thead><tbody>"
            + ui.items.map(function (x) {
                return "<tr data-op='" + esc(x.title) + "'>"
                    + "<td class='rm-conc-cod'>" + esc(x.bomba || "—") + "</td>"
                    + "<td><code>" + esc(x.title) + "</code>"
                    + (x.esMOVUI ? "<br><small>formulario anterior</small>" : "") + "</td>"
                    + "<td>" + esc(textoColombia(x.fecha)) + "</td>"
                    + "<td>" + esc(x.antiguedad) + "</td>"
                    + "<td>" + esc(x.origen) + "<br>→ " + esc(x.destino) + "</td>"
                    + "<td>" + esc(x.ubicacionActual) + "<br><small>" + esc(x.montaje) + "</small></td>"
                    + "<td>" + esc(x.diagnosticoTexto) + "</td>"
                    + "<td><b>" + esc(x.recomendadaTexto) + "</b>"
                    + (x.posterior ? "<br><small>posterior: " + esc(x.posterior) + "</small>" : "")
                    + "<br><button type='button' class='rm-btn is-sec' data-cc-ver='"
                    + esc(x.title) + "'>Ver operación</button>"
                    + "</td></tr>";
            }).join("")
            + "</tbody></table>";
        pintarResumen();
    }

    function pintarResumen() {
        var el = $("#cc-resumen");
        if (!el) return;
        var r = CC.resumen(ui.items);
        var ETIQUETA = {
            pendiente_asignacion_aplicada: "Asignación aplicada (sólo falta cerrar el histórico)",
            pendiente_sin_cambios: "Sin cambios aplicados",
            pendiente_parcial: "Parcialmente ejecutado",
            pendiente_con_reserva: "Con reserva activa",
            pendiente_contradictorio: "Contradictorio",
            pendiente_con_posterior: "Con movimiento posterior"
        };
        var partes = Object.keys(r).map(function (k) {
            return "<span class='rm-chip is-conflicto'>" + esc(ETIQUETA[k] || k)
                + ": " + r[k] + "</span>";
        });
        el.innerHTML = "<b>" + ui.items.length + " movimiento(s) pendiente(s)</b>"
            + (partes.length ? "<div style='margin-top:8px;display:flex;flex-wrap:wrap;gap:8px'>"
                + partes.join("") + "</div>" : "");
    }

    /* ---------- Apertura de la operación -------------------------------- */
    function verOperacion(titulo) {
        var x = ui.items.filter(function (i) { return txt(i.title) === txt(titulo); })[0];
        if (!x) return;
        ui.accionActual = x;
        var dlg = $("#cc-dlg");
        var tit = $("#cc-dlg-tit"), sub = $("#cc-dlg-sub"), cuerpo = $("#cc-dlg-cuerpo"),
            acc = $("#cc-dlg-acc"), res = $("#cc-dlg-msg");
        if (tit) tit.textContent = "Movimiento " + x.title;
        if (sub) sub.textContent = x.bomba + " · " + x.tipoOperacion + " · "
            + textoColombia(x.fecha);
        if (cuerpo) {
            cuerpo.innerHTML = ""
                + "<dl class='rm-pendiente-dl'>"
                + "<dt>Identificador</dt><dd>" + esc(x.title) + "</dd>"
                + "<dt>Resultado</dt><dd>" + esc(x.resultado) + "</dd>"
                + "<dt>Diagnóstico</dt><dd>" + esc(x.diagnosticoTexto) + "</dd>"
                + "<dt>Origen</dt><dd>" + esc(x.origen) + "</dd>"
                + "<dt>Destino esperado</dt><dd>" + esc(x.destino) + "</dd>"
                + "<dt>Ubicación actual</dt><dd>" + esc(x.ubicacionActual) + "</dd>"
                + "<dt>Estado de montaje</dt><dd>" + esc(x.montaje) + "</dd>"
                + "<dt>Responsable</dt><dd>" + esc(x.usuario || "—") + "</dd>"
                + "<dt>Antigüedad</dt><dd>" + esc(x.antiguedad) + "</dd>"
                + (x.reserva ? "<dt>Reserva activa</dt><dd>" + esc(x.reserva) + "</dd>" : "")
                + (x.posterior ? "<dt>Movimiento posterior</dt><dd>" + esc(x.posterior) + "</dd>" : "")
                + "</dl>";
        }
        if (res) { res.hidden = true; res.textContent = ""; }
        if (acc) {
            var html = "<button type='button' class='rm-btn is-sec' data-cc-accion='verificar'>"
                + "Verificar operación</button>";
            if (CC.esAdmin(ui.permiso)) {
                if (x.diagnostico === "pendiente_asignacion_aplicada") {
                    html += "<button type='button' class='rm-btn' data-cc-accion='completar'>"
                        + "Completar registro histórico</button>";
                }
                if (x.diagnostico === "pendiente_sin_cambios") {
                    html += "<button type='button' class='rm-btn is-sec' data-cc-accion='cancelar'>"
                        + "Cancelar operación no aplicada</button>";
                }
                if (x.diagnostico === "pendiente_con_reserva") {
                    html += "<button type='button' class='rm-btn' data-cc-accion='reanudar'>"
                        + "Reanudar operación</button>";
                }
            } else {
                html += "<span class='rm-pendiente-nota'>Sólo un administrador puede "
                    + "aplicar la reparación.</span>";
            }
            html += "<button type='button' class='rm-btn is-sec' data-cc-cerrar>Cerrar</button>";
            acc.innerHTML = html;
        }
        if (dlg && dlg.showModal) { try { dlg.showModal(); } catch (e) { dlg.setAttribute("open", ""); } }
    }

    function cerrarDialogo() {
        var dlg = $("#cc-dlg");
        if (!dlg) return;
        if (dlg.close) { try { dlg.close(); } catch (e) { dlg.removeAttribute("open"); } }
        else dlg.removeAttribute("open");
    }

    function msgDialogo(texto, tipo) {
        var el = $("#cc-dlg-msg");
        if (!el) return;
        if (!texto) { el.hidden = true; el.textContent = ""; return; }
        el.hidden = false;
        el.className = "rm-msg is-" + (tipo || "info");
        el.textContent = texto;
    }

    /* ---------- Ejecución de acciones ---------------------------------- */
    function ejecutar(accion) {
        var x = ui.accionActual;
        if (!x) return;
        if (!CC.puedeGestionar(ui.permiso)) {
            msgDialogo("Tu rol no permite conciliar movimientos.", "error");
            return;
        }
        msgDialogo("Procesando…", "info");
        var p = null;
        if (accion === "verificar") p = CC.verificar(x.title, ui.permiso);
        else if (accion === "completar") p = CC.completarHistorico(x.title, ui.permiso);
        else if (accion === "cancelar") p = CC.cancelarNoAplicada(x.title, ui.permiso);
        else if (accion === "reanudar") p = CC.reanudar(x.title, ui.permiso);
        if (!p) return;
        p.then(function (r) {
            if (!r || !r.ok) {
                msgDialogo((r && r.error) || "La acción no se completó.", "error");
                return;
            }
            msgDialogo(r.mensaje || "Acción aplicada y verificada.", "ok");
            if (accion !== "verificar") {
                cerrarDialogo();
                cargar();
            } else {
                msgDialogo("Verificado: " + (r.diagnostico
                    ? r.diagnostico.diagnosticoTexto
                    : "el movimiento ya está en Completado."), "ok");
            }
        }).catch(function (err) {
            msgDialogo("Error: " + ((err && err.message) || err), "error");
        });
    }

    /* ---------- Carga --------------------------------------------------- */
    function cargar() {
        if (ui.cargando) return;
        ui.cargando = true;
        msg("Leyendo movimientos de SharePoint…", "info");
        CC.listar().then(function (r) {
            ui.cargando = false;
            if (!r.ok) {
                msg("No se pudo leer BomMovimientosBombas: " + (r.error || "") + " Reintenta.", "error");
                return;
            }
            msg("", "");
            pintar(r.items);
        }).catch(function (err) {
            ui.cargando = false;
            msg("No se pudo leer: " + ((err && err.message) || err), "error");
        });
    }

    function resolverPermiso() {
        if (!api || !api.getPermisosBombeo) {
            ui.permiso = { disponible: false };
            return Promise.resolve(ui.permiso);
        }
        return api.getPermisosBombeo().then(function (p) {
            ui.permiso = Object.assign({}, p, {
                disponible: !!(p && p.disponible !== false),
                rol: (p && p.rol) || ""
            });
            return ui.permiso;
        }).catch(function () {
            ui.permiso = { disponible: false };
            return ui.permiso;
        });
    }

    function init() {
        api = root.SPApi;
        CC = root.ConciliacionMovimientos;
        if (!api || !CC) {
            msg("No se cargó la capa de datos. Recarga la página.", "error");
            return;
        }
        resolverPermiso().then(function (p) {
            var nota = $("#cc-permiso");
            if (nota) {
                if (!CC.puedeGestionar(p)) {
                    nota.hidden = false;
                    nota.textContent = "Tu rol no permite conciliar movimientos: la vista "
                        + "queda en modo consulta.";
                } else if (!CC.esAdmin(p)) {
                    nota.hidden = false;
                    nota.textContent = "Puedes verificar operaciones, pero sólo un "
                        + "administrador puede aplicar la reparación.";
                } else {
                    nota.hidden = true;
                }
            }
            cargar();
        });

        var btn = $("#cc-refrescar");
        if (btn) btn.addEventListener("click", cargar);
        var lista = $("#cc-lista");
        if (lista) {
            lista.addEventListener("click", function (ev) {
                var b = ev.target.closest("[data-cc-ver]");
                if (!b) return;
                verOperacion(b.getAttribute("data-cc-ver"));
            });
        }
        var acc = $("#cc-dlg-acc");
        if (acc) {
            acc.addEventListener("click", function (ev) {
                if (ev.target.closest("[data-cc-cerrar]")) { cerrarDialogo(); return; }
                var b = ev.target.closest("[data-cc-accion]");
                if (!b) return;
                var a = b.getAttribute("data-cc-accion");
                if (a === "completar" || a === "cancelar" || a === "reanudar") {
                    if (!window.confirm("¿Confirmas la acción «" + a + "» sobre "
                        + ui.accionActual.title + "? Queda trazabilidad en el histórico.")) {
                        return;
                    }
                }
                ejecutar(a);
            });
        }
        var cerrar = $("#cc-dlg-cerrar");
        if (cerrar) cerrar.addEventListener("click", cerrarDialogo);
        var dlg = $("#cc-dlg");
        if (dlg) dlg.addEventListener("cancel", function () { /* cierre nativo */ });
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", init);
    } else {
        init();
    }

    root.ConciliacionVista = {
        cargar: cargar,
        verOperacion: verOperacion,
        ejecutar: ejecutar,
        _ui: function () { return ui; }
    };
})(typeof window !== "undefined" ? window : globalThis);
