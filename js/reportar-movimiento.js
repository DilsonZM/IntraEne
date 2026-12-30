/* ============================================================================
   REPORTAR MOVIMIENTO — gestión de movimientos (v17.57)
   Página: pages/Reportar-Movimiento.aspx
   ----------------------------------------------------------------------------
   Centraliza las cuatro operaciones de montaje más la ubicación física:

      1. EQUIPO    → búsqueda con situación (montada / libre / conflicto /
                     pendiente / fallo) y situación de montaje verificada.
      2. OPERACIÓN → sólo las acciones compatibles con la situación:
                       montada → Desmontar · Reemplazar · Trasladar entre estaciones
                       libre   → Montar · Mover equipo · Asignar ubicación ·
                                 Dejar como repuesto
      3. REVISIÓN  → resumen + diálogo de confirmación.

   TODA escritura pasa por MovimientoComandos. La vista NO escribe nunca.
   Sin dependencias externas. Sin build. Una sola capa REST: SPApi.
   ============================================================================ */
(function (root) {
    "use strict";

    var U = null;      // UbicacionFisica (catálogos de las seis categorías)
    var api = null;    // SPApi
    var MC = null;     // MovimientoComandos
    var SE = null;     // SituacionEquipo

    /* v17.70 — contenedor raíz y listeners para poder montar/desmontar el
       componente. En la página propia el contenedor es `document`; dentro de
       Estado-Activos es el div del panel de movimientos. Los listeners se
       registran una sola vez por montaje y se retiran al desmontar, para no
       duplicar handlers al abrir/cerrar la sección repetidamente. */
    var raiz = null;
    var listeners = [];

    var ui = {
        equipo: null,
        accion: "",
        destino: null,
        catalogos: null,
        claveIdempotencia: "",
        guardando: false,
        permiso: null,
        hayEsquema: false,
        usuario: "",
        usuarioId: ""
    };

    function $(s, c) { return (c || raiz || document).querySelector(s); }
    function $$(s, c) { return Array.prototype.slice.call((c || raiz || document).querySelectorAll(s)); }
    /* Registro de listeners del componente: se retiran al desmontar para no
       duplicar handlers al abrir/cerrar la sección repetidamente. */
    function enlazar(el, evento, fn, opciones) {
        if (!el) return;
        el.addEventListener(evento, fn, opciones);
        listeners.push({ el: el, evento: evento, fn: fn, opciones: opciones });
    }
    function txt(v) { return String(v == null ? "" : v).trim(); }
    function esc(v) {
        return String(v == null ? "" : v)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }
    function cmp(v) { return txt(v).toUpperCase(); }
    function unicos(a) {
        var v = Object.create(null), out = [];
        (a || []).forEach(function (x) {
            var t = txt(x), k = t.toUpperCase();
            if (!k || v[k]) return;
            v[k] = true; out.push(t);
        });
        return out;
    }

    /* ---------- Fecha y hora de Colombia (UTC-5) ---------- */
    function ahoraBogotaLocalInput() {
        var d = new Date(Date.now() - 5 * 60 * 60 * 1000);
        var p = function (n) { return String(n).padStart(2, "0"); };
        return d.getUTCFullYear() + "-" + p(d.getUTCMonth() + 1) + "-" + p(d.getUTCDate())
            + "T" + p(d.getUTCHours()) + ":" + p(d.getUTCMinutes());
    }
    function valorInputAISO(valor) {
        var v = txt(valor);
        if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(v)) return "";
        var d = new Date(v + ":00-05:00");
        return isNaN(d.getTime()) ? "" : d.toISOString();
    }
    function textoColombia(v) {
        var d = v instanceof Date ? v : new Date(txt(v));
        if (isNaN(d.getTime())) return "";
        var f;
        try {
            f = new Intl.DateTimeFormat("en-GB", {
                timeZone: "America/Bogota", year: "numeric", month: "2-digit",
                day: "2-digit", hour: "2-digit", minute: "2-digit", hour12: false
            }).formatToParts(d);
        } catch (e) { return d.toISOString(); }
        var o = {};
        (f || []).forEach(function (p) { o[p.type] = p.value; });
        var hh = Number(o.hour); if (o.hour === "24" || hh === 24) hh = 0;
        var h12 = hh % 12; if (h12 === 0) h12 = 12;
        var mi = String(o.minute).padStart(2, "0");
        return o.day + "/" + o.month + "/" + o.year + " · " + h12 + ":" + mi
            + " " + (hh < 12 ? "a. m." : "p. m.");
    }
    function textoColombiaDeInputLocal(valor) {
        var v = txt(valor);
        if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(v)) return "";
        var a = v.slice(0, 4), m = v.slice(5, 7), d = v.slice(8, 10);
        var hh = Number(v.slice(11, 13)), mi = v.slice(14, 16);
        var h12 = hh % 12; if (h12 === 0) h12 = 12;
        return d + "/" + m + "/" + a + " · " + h12 + ":" + mi + " " + (hh < 12 ? "a. m." : "p. m.");
    }

    /* ---------- Iconos de las seis categorías ---------- */
    function svgIco(inner) {
        return '<svg viewBox="0 0 64 56" fill="none" stroke="currentColor" stroke-width="2"'
            + ' stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + inner + '</svg>';
    }
    var ICONOS = {
        "taller-bombas": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".16" stroke="none" '
            + 'd="M6 20 32 7l26 13H6Z"/>'
            + '<path d="M9 21v27h46V21M26 48V34h12v14"/>'
            + '<path class="rm-ico-f" fill="currentColor" fill-opacity=".2" stroke="none" '
            + 'd="M14 44V28h13v16H14Z"/>'
            + '<circle cx="44" cy="36" r="9"/><circle cx="44" cy="36" r="3.4"/>'
            + '<path d="M44 27v-5h8v8M14 27v-4h13v4"/>'
        ),
        "taller-recon": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".18" stroke="none" '
            + 'd="M8 12 20 24 16 28 4 16Z"/>'
            + '<path d="M14 4l12 12-6 6L8 10Z"/>'
            + '<path d="M26 16l10 10M46 40l10 10-6 6-10-10"/>'
            + '<path d="M40 34l12 12-6 6-12-12Z"/>'
            + '<path d="M6 40l12-12 6 6-12 12Z"/>'
            + '<circle class="rm-ico-f" fill="currentColor" fill-opacity=".22" cx="44" cy="44" r="7"/>'
        ),
        "patio": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".16" stroke="none" '
            + 'd="M32 5 12 12v14c0 11 8 18 20 22 12-4 20-11 20-22V12L32 5Z"/>'
            + '<path d="M32 5 12 12v14c0 11 8 18 20 22 12-4 20-11 20-22V12L32 5Z"/>'
            + '<path d="M23 27l7 8 13-15"/>'
        ),
        "estacion": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".18" stroke="none" '
            + 'd="M6 45h44v5H6z"/>'
            + '<circle class="rm-ico-f" fill="currentColor" fill-opacity=".22" cx="29" cy="29" r="15"/>'
            + '<circle cx="29" cy="29" r="15"/><circle cx="29" cy="29" r="4.5"/>'
            + '<path d="M29 14V7h20v12h9M14 29H7v16h7"/>'
            + '<path d="M49 13l7 6-7 6"/>'
        ),
        "mina": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".18" stroke="none" '
            + 'd="M8 14h30l-3 18H8V14Z"/>'
            + '<path d="M8 14h30l-3 18H8V14Z"/>'
            + '<path d="M38 32h14l6 8H38M11 32h27"/>'
            + '<circle class="rm-ico-f" fill="currentColor" fill-opacity=".22" cx="19" cy="43" r="7"/>'
            + '<circle cx="19" cy="43" r="7"/><circle cx="19" cy="43" r="2.4"/>'
            + '<circle class="rm-ico-f" fill="currentColor" fill-opacity=".22" cx="47" cy="43" r="7"/>'
            + '<circle cx="47" cy="43" r="7"/><circle cx="47" cy="43" r="2.4"/>'
            + '<path d="M12 20h22M13 26h20"/>'
        ),
        "bodega": svgIco(
            '<path d="M8 14 32 4l24 10v38H8V14Z"/>'
            + '<path class="rm-ico-f" fill="currentColor" fill-opacity=".16" stroke="none" '
            + 'd="M14 30h16v22H14z"/>'
            + '<path d="M14 30h16v22H14V30ZM14 38h16M22 30v8"/>'
            + '<path d="M38 34h10v18H38zM38 42h10"/>'
            + '<path d="M4 52h56"/>'
        )
    };

    /* ---------- Permisos y esquema ---------- */
    function resolverPermiso() {
        if (!api || !api.getPermisosBombeo) {
            ui.permiso = { disponible: false, puede: false };
            return Promise.resolve(ui.permiso);
        }
        return api.getPermisosBombeo().then(function (p) {
            ui.permiso = {
                disponible: !!(p && p.disponible !== false),
                puede: !!(p && MC.permisoValido(p)),
                rol: (p && p.rol) || "",
                soloVista: !!(p && p.soloVista),
                puedeGestionarMontajeYDesmontaje: !!(p && p.puedeGestionarMontajeYDesmontaje),
                puedeGestionarCondicionTecnica: !!(p && p.puedeGestionarCondicionTecnica),
                rolDetalle: (p && p.rolDetalle) || null,
                escrituraGlobal: !(p && p.escrituraGlobal === false)
            };
            try {
                ui.usuario = (p && p.usuario && p.usuario.Title) || "";
                ui.usuarioId = (p && p.usuario && (p.usuario.Id || p.usuario.Email)) || "";
            } catch (e) { /* noop */ }
            return ui.permiso;
        }).catch(function () {
            ui.permiso = { disponible: false, puede: false };
            return ui.permiso;
        });
    }

    function comprobarEsquema() {
        var L = ((root.CONFIG || {}).sharePoint || {}).lists || {};
        if (!api || !api.getListItemsResiliente) return Promise.resolve(false);
        return Promise.all([
            api.getListItemsResiliente(L.movimientosBombas || "BomMovimientosBombas",
                ["Id", "Title", "ClaveIdempotencia"]).then(function () { return true; })
                .catch(function () { return false; }),
            api.getListItemsResiliente(L.asignacionesBombas || "BomAsignacionesBombas",
                ["Id", "Title", "Bomba"]).then(function () { return true; })
                .catch(function () { return false; })
        ]).then(function (r) {
            ui.hayEsquema = !!(r[0] && r[1]);
            return ui.hayEsquema;
        });
    }

    function guardadoHabilitado() {
        return !!(ui.hayEsquema && ui.permiso && ui.permiso.puede && !ui.guardando);
    }

    function pintarBloqueo() {
        var el = $("#rm-bloqueo");
        if (!el) return;
        var m = "";
        if (!ui.permiso || !ui.permiso.puede) {
            m = "Tu rol no permite registrar movimientos. La vista queda en modo consulta.";
        } else if (!ui.hayEsquema) {
            m = "El esquema de SharePoint todavía no permite registrar movimientos.";
        }
        el.hidden = !m;
        el.textContent = m;
    }

    /* ---------- Pasos y guía ---------- */
    function marcarPaso(n) {
        $$(".rm-paso").forEach(function (li, i) {
            li.className = "rm-paso" + (i < n ? " is-done" : (i === n ? " is-now" : ""));
        });
    }
    function guia(texto) {
        var el = $("#rm-guia");
        if (!el) return;
        el.textContent = texto || "";
        el.hidden = !texto;
    }
    function msgBuscar(tipo, texto) {
        var el = $("#rm-buscar-msg");
        if (!el) return;
        if (!texto) { el.hidden = true; el.textContent = ""; return; }
        el.hidden = false;
        el.className = "rm-msg is-" + (tipo || "info");
        el.textContent = texto;
    }

    function tipoActivo(m) {
        var t = txt(m && m.tipoMotor);
        if (!t) {
            var eb = txt(m && m.estadoBomba);
            return eb ? ("Bomba " + eb) : "Tipo de activo sin dato";
        }
        var u = t.toUpperCase();
        if (u.indexOf("ELECTROSUMERGIBLE") !== -1) return "Bomba electrosumergible";
        if (u.indexOf("DIESEL") !== -1 || u.indexOf("DIÉSEL") !== -1) return "Bomba diésel";
        if (u.indexOf("ELECTRIC") !== -1 || u.indexOf("ELÉCTRIC") !== -1) return "Bomba eléctrica";
        return t;
    }

    var SIT = {
        montada: { txt: "Montada", clase: "is-montada" },
        libre_ubicada: { txt: "Sin montar", clase: "is-libre" },
        libre_sin_ubicacion: { txt: "Asignación inicial", clase: "is-sin" },
        conflicto: { txt: "Revisar", clase: "is-conflicto" },
        pendiente: { txt: "Por verificar", clase: "is-pendiente" },
        fallo: { txt: "Sin verificar", clase: "is-fallo" }
    };

    /* ---------- Búsqueda con sugerencias dinámicas (v17.76) ----------------
       · Debounce ~300 ms; una sola consulta por términos estabilizados.
       · Coincidencia exacta de código primero.
       · Descarta respuestas que llegan tarde de búsquedas anteriores.
       · Navegación por teclado (↓ ↑ Enter Escape) y selección por clic.
    */
    var buscando = false;
    var peticionBusqueda = 0;
    var temporizadorBusqueda = null;
    var sugerencias = [];
    var sugerenciaFoco = -1;

    /* Pinta una fila de resultado/sugerencia: código y modelo en la primera
       línea, accionamiento y ubicación en la segunda, chip de situación a la
       derecha. */
    function filaHit(it, conRol) {
        var s = SIT[it.situacion] || SIT.fallo;
        var modelo = txt(it.modelo) || "";
        var partes = [];
        if (it.tipoMotor) partes.push(tipoActivo(it));
        if (it.ubicacionTexto) partes.push(it.ubicacionTexto);
        var sub = it.situacion === "conflicto"
            ? (it.detalleConflicto || "Revisar")
            : partes.join(" · ");
        return "<button type='button' class='rm-hit'"
            + (conRol ? " role='option' aria-selected='false'" : "")
            + " data-bomba='" + esc(it.codigo) + "'>"
            + "<span class='rm-hit-txt'>"
            + "<span class='rm-hit-cod'>" + esc(it.codigo)
            + (modelo ? " · " + esc(modelo) : "") + "</span>"
            + "<span class='rm-hit-ubic'>" + esc(sub || "Sin más datos") + "</span>"
            + "</span>"
            + "<span class='rm-chip " + s.clase + "'>" + esc(s.txt) + "</span>"
            + "</button>";
    }

    function buscar() {
        var q = txt(($("#rm-buscar-txt") || {}).value || "");
        var res = $("#rm-resultados");
        if (buscando) return;
        if (!q) {
            msgBuscar("info", "Escribe un código o nombre para buscar.");
            if (res) { res.hidden = true; res.innerHTML = ""; }
            return;
        }
        buscando = true;
        var miPeticion = ++peticionBusqueda;
        msgBuscar("info", "Buscando en el inventario maestro…");
        if (res) { res.hidden = true; res.innerHTML = ""; }
        MC.buscar(q, 20).then(function (r) {
            if (miPeticion !== peticionBusqueda) return;
            buscando = false;
            if (!r.lecturaCompleta) {
                msgBuscar("error", "No se pudo leer el inventario: "
                    + (r.errorLectura || "error de lectura") + ". Reintenta.");
                return;
            }
            if (!r.items.length) {
                msgBuscar("error", "Sin coincidencias para «" + q + "». Verifica el código o el nombre.");
                return;
            }
            msgBuscar("", "");
            if (!res) return;
            res.hidden = false;
            res.innerHTML = "<p class='rm-resultados-tit'>" + r.items.length
                + (r.total > r.items.length ? " de " + r.total : "") + " resultado(s)</p>"
                + r.items.map(function (it) { return filaHit(it, false); }).join("");
        }).catch(function (err) {
            if (miPeticion !== peticionBusqueda) return;
            buscando = false;
            msgBuscar("error", "No se pudo consultar el inventario: "
                + ((err && err.message) || err) + ". Reintenta.");
        });
    }

    /* Sugerencias que se muestran mentras se escribe. Ordena el código exacto
       primero; usa el mismo MC.buscar que el botón Buscar. */
    function sugerir(q) {
        var caja = $("#rm-buscar-sug");
        if (!caja) return;
        q = txt(q);
        if (!q) {
            sugerencias = []; sugerenciaFoco = -1;
            caja.hidden = true; caja.innerHTML = "";
            return;
        }
        var miPeticion = ++peticionBusqueda;
        MC.buscar(q, 8).then(function (r) {
            if (miPeticion !== peticionBusqueda) return;
            if (!r || !r.lecturaCompleta || !r.items.length) {
                sugerencias = []; sugerenciaFoco = -1;
                caja.hidden = true; caja.innerHTML = "";
                return;
            }
            var qq = cmp(q);
            sugerencias = r.items.slice().sort(function (a, b) {
                var ea = cmp(a.codigo) === qq ? 0 : 1;
                var eb = cmp(b.codigo) === qq ? 0 : 1;
                if (ea !== eb) return ea - eb;
                return cmp(a.codigo).localeCompare(cmp(b.codigo));
            });
            sugerenciaFoco = -1;
            caja.hidden = false;
            caja.innerHTML = sugerencias.map(function (it) {
                return filaHit(it, true);
            }).join("");
            var inp = $("#rm-buscar-txt");
            if (inp) inp.setAttribute("aria-expanded", "true");
        }).catch(function () { /* la sugerencia no es crítica */ });
    }

    function limpiarSug() {
        var caja = $("#rm-buscar-sug");
        if (caja) { caja.hidden = true; caja.innerHTML = ""; }
        sugerencias = []; sugerenciaFoco = -1;
        var inp = $("#rm-buscar-txt");
        if (inp) inp.setAttribute("aria-expanded", "false");
    }
    function moverSugerencia(delta) {
        var caja = $("#rm-buscar-sug");
        if (!caja || caja.hidden || !sugerencias.length) return false;
        sugerenciaFoco = sugerenciaFoco + delta;
        if (sugerenciaFoco < 0) sugerenciaFoco = sugerencias.length - 1;
        if (sugerenciaFoco >= sugerencias.length) sugerenciaFoco = 0;
        var botones = caja.querySelectorAll(".rm-hit");
        Array.prototype.forEach.call(botones, function (b, i) {
            var sel = i === sugerenciaFoco;
            b.setAttribute("aria-selected", sel ? "true" : "false");
            b.classList.toggle("is-focus", sel);
            if (sel && b.scrollIntoView) {
                try { b.scrollIntoView({ block: "nearest" }); } catch (e) { /* noop */ }
            }
        });
        return true;
    }
    function confirmarSugerencia() {
        if (sugerenciaFoco >= 0 && sugerencias[sugerenciaFoco]) {
            var cod = sugerencias[sugerenciaFoco].codigo;
            limpiarSug();
            seleccionarEquipo(cod);
            return true;
        }
        return false;
    }

    /* Enlace contextual a la trazabilidad del equipo seleccionado. */
    function pintarTrazabilidad() {
        var a = $("#rm-trazabilidad");
        if (!a) return;
        var e = ui.equipo;
        if (!e || !e.maestro) { a.hidden = true; return; }
        a.hidden = false;
        a.setAttribute("href", "Estado-Activos.aspx?equipo="
            + encodeURIComponent(e.maestro.codigo));
    }

    /* ---------- Selección de equipo ---------- */
    function pintarFicha() {
        var box = $("#rm-eq-ficha");
        if (!box) return;
        var e = ui.equipo;
        if (!e || !e.maestro) { box.hidden = true; return; }
        var s = SIT[e.situacion] || SIT.fallo;
        box.hidden = false;
        var c = $("[data-rm-eq-cod]", box), t = $("[data-rm-eq-tipo]", box),
            u = $("[data-rm-eq-ubic]", box), chip = $("[data-rm-eq-chip]", box),
            det = $("#rm-eq-det");
        if (c) c.textContent = e.maestro.codigo || "—";
        if (t) t.textContent = " · " + tipoActivo(e.maestro);
        if (chip) { chip.className = "rm-chip " + s.clase; chip.textContent = s.txt; }
        if (u) {
            u.textContent = e.ubicacionTexto
                || (e.situacion === "libre_sin_ubicacion"
                    ? "Sin ubicación registrada · ausencia comprobada"
                    : "Sin ubicación registrada");
        }
        if (det) {
            if (e.conflicto || e.pendiente) {
                /* La tarjeta única de diagnóstico (abajo) es la que informa el
                   pendiente o el conflicto: aquí NO se repite la advertencia. */
                det.hidden = true;
                det.textContent = "";
            } else if (!e.lecturaCompleta) {
                det.hidden = false;
                det.className = "rm-aviso is-error";
                det.textContent = "No se pudo verificar la situación del equipo: "
                    + (e.errorLectura || "lectura incompleta") + ". No se permite escribir.";
            } else {
                det.hidden = true;
                det.textContent = "";
            }
        }
    }

    function pintarAcciones() {
        var cont = $("#rm-acciones");
        if (!cont) return;
        var e = ui.equipo;
        if (!e || !e.maestro) { cont.innerHTML = ""; cont.hidden = true; return; }
        var acciones = e.acciones || [];
        cont.hidden = false;
        if (!acciones.length) {
            cont.innerHTML = tarjetaSinAcciones(e);
            return;
        }
        cont.innerHTML = acciones.map(function (a) {
            return "<button type='button' class='rm-accion' data-accion='" + esc(a.id) + "'"
                + " aria-pressed='" + (ui.accion === a.id ? "true" : "false") + "'>"
                + "<span class='rm-accion-marca' aria-hidden='true'>"
                + "<svg viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='3'"
                + " stroke-linecap='round' stroke-linejoin='round'><path d='M5 12.5 10 17.5 19 7'/></svg>"
                + "</span>"
                + "<span class='rm-accion-txt'><b>" + esc(a.texto) + "</b>"
                + "<i>" + esc(a.sub) + "</i></span>"
                + "</button>";
        }).join("")
            /* Acción adicional (v17.61): registra CONDICIÓN TÉCNICA sin
               trasladar ni desmontar. Disponible aunque haya un pendiente de
               ubicación: no toca montaje ni asignación. */
            + (puedeCondicion(e)
                ? "<button type='button' class='rm-accion' data-accion='condicion_tecnica'"
                    + " aria-pressed='false'>"
                    + "<span class='rm-accion-marca' aria-hidden='true'>"
                    + "<svg viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='3'"
                    + " stroke-linecap='round' stroke-linejoin='round'><path d='M5 12.5 10 17.5 19 7'/></svg>"
                    + "</span>"
                    + "<span class='rm-accion-txt'><b>Actualizar condición técnica</b>"
                    + "<i>Sin trasladar ni desmontar</i></span>"
                    + "</button>"
                : "");
    }

    /* ¿Se puede registrar condición técnica? Requiere permiso de gestor con
       escritura y no estar en fallo de lectura. No exige que la situación
       permita movimientos: una bomba con pendiente de UBICACIÓN también puede
       recibir un hito de reparación. */
    function puedeCondicion(e) {
        if (!e || !e.maestro) return false;
        if (!e.lecturaCompleta) return false;
        if (!root.EventosCondicion || !root.EventosCondicion.permisoValido) return false;
        if (ui.permiso && ui.permiso.disponible === false) return false;
        /* v17.63: la condición técnica tiene permiso PROPIO
           (`PuedeGestionarCondicionTecnica`). No se exige el de montaje: un rol
           puede declarar condición sin poder mover el equipo. */
        return !!root.EventosCondicion.permisoValido(ui.permiso || {});
    }

    function seleccionarEquipo(codigo) {
        return MC.clasificar(codigo).then(function (sit) {
            if (!sit.maestro) {
                msgBuscar("error", "No se encontró el equipo " + codigo + " en el inventario maestro.");
                return;
            }
            ui.equipo = sit;
            ui.accion = "";
            ui.destino = null;
            ui.claveIdempotencia = "";
            ui.resumen = null;

            var caja = $("#rm-buscar-caja"), res = $("#rm-resultados"), cam = $("#rm-cambiar");
            if (caja) caja.hidden = true;
            if (res) { res.hidden = true; res.innerHTML = ""; }
            if (cam) cam.hidden = false;
            limpiarSug();
            msgBuscar("", "");

            pintarFicha();
            pintarAcciones();
            pintarCamposOperacion();
            refrescar();
            pintarHistorial(sit.maestro.codigo);
            pintarUltimo(sit.maestro);
            pintarTrazabilidad();
        }).catch(function (err) {
            msgBuscar("error", "No se pudo consultar el equipo: "
                + ((err && err.message) || err) + ". Reintenta.");
        });
    }

    /* Tarjeta informativa cuando no hay operaciones disponibles. Prioriza el
       motivo REAL: lectura incompleta, conflicto o movimiento pendiente. */
    function tarjetaSinAcciones(e) {
        if (!e.lecturaCompleta) {
            return "<div class='rm-pendiente'>"
                + "<b>No se pudo verificar la situación del equipo</b>"
                + "<p>La lectura de SharePoint quedó incompleta"
                + (e.errorLectura ? ": " + esc(e.errorLectura) : "") + ".</p>"
                + "<div class='rm-pendiente-acc'><button type='button' class='rm-btn is-sec'"
                + " data-rm-reverificar>Verificar nuevamente</button></div>"
                + "</div>";
        }
        if (e.conflicto) {
            return "<div class='rm-pendiente'>"
                + "<b>" + esc(e.conflicto.titulo) + "</b>"
                + "<p>" + esc(e.conflicto.detalle) + "</p>"
                + "<div class='rm-pendiente-acc'>"
                + "<button type='button' class='rm-btn is-sec' data-rm-reverificar>Verificar nuevamente</button>"
                + "</div></div>";
        }
        if (e.pendiente) {
            return tarjetaPendiente(e);
        }
        return "<div class='rm-sinCat'>No hay operaciones disponibles para este equipo "
            + "en su situación actual.</div>";
    }

    function esAdminActual() {
        var p = ui.permiso || {};
        var rol = String(p.rol || "").toUpperCase();
        return rol.indexOf("ADMIN") !== -1 || p.esAdmin === true || p.puedeAdministrar === true;
    }

    /* ---------- Tarjeta ÚNICA de diagnóstico del pendiente ----------------
       Indicadores dinámicos con icono de verificación / advertencia / error.
       Reemplaza las advertencias amarillas duplicadas. */
    var ICONO_CHK = {
        ok: "<svg viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='2.6'"
            + " stroke-linecap='round' stroke-linejoin='round' aria-hidden='true'>"
            + "<path d='M5 12.5 10 17.5 19 7'/></svg>",
        warn: "<svg viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='2.2'"
            + " stroke-linecap='round' stroke-linejoin='round' aria-hidden='true'>"
            + "<path d='M12 4 21 20H3z'/><path d='M12 10v5'/><path d='M12 17.6v.4'/></svg>",
        error: "<svg viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='2.4'"
            + " stroke-linecap='round' stroke-linejoin='round' aria-hidden='true'>"
            + "<circle cx='12' cy='12' r='9'/><path d='M8.5 8.5l7 7M15.5 8.5l-7 7'/></svg>"
    };

    function tarjetaPendiente(e) {
        var m = e.pendiente;
        var CC = root.ConciliacionMovimientos;
        var diag = null;
        if (CC && CC.diagnosticar && e.datos) {
            try { diag = CC.diagnosticar(m, e.datos); } catch (err) { diag = null; }
        }
        var fecha = textoColombia(m.FechaEfectiva || m.FechaRegistro) || "—";
        var origen = txt(m.PosicionOrigenClave) || txt(m.PosicionClave) || "—";
        var destino = txt(m.DestinoDetalle) || txt(m.DestinoEstacion)
            || [txt(m.Tajo), txt(m.LineaId), txt(m.Nivel)].filter(Boolean).join(" · ") || "—";
        var checks = (diag && diag.checks) || [];
        var malos = checks.filter(function (c) { return c.estado !== "ok"; }).length;
        var estado = malos ? (checks.some(function (c) { return c.estado === "error"; })
            ? "is-error" : "is-warn") : "is-warn";

        return "<div class='rm-pendiente " + estado + "'>"
            + "<b>Movimiento pendiente de verificación</b>"
            + "<dl class='rm-pendiente-dl'>"
            + "<dt>Identificador</dt><dd>" + esc(txt(m.Title)) + "</dd>"
            + "<dt>Fecha</dt><dd>" + esc(fecha) + "</dd>"
            + "<dt>Responsable</dt><dd>" + esc(txt(m.UsuarioResponsable) || "—") + "</dd>"
            + "<dt>Origen</dt><dd>" + esc(origen) + "</dd>"
            + "<dt>Destino</dt><dd>" + esc(destino) + "</dd>"
            + "</dl>"
            + (checks.length
                ? "<ul class='rm-pendiente-chk'>" + checks.map(function (c) {
                    var ic = ICONO_CHK[c.estado] || ICONO_CHK.warn;
                    var v = c.valor;
                    if (c.id === "fecha" && /^\d{4}-\d{2}-\d{2}T/.test(v)) {
                        v = textoColombia(v) || v;
                    }
                    return "<li class='is-" + esc(c.estado) + "'><span class='rm-chk-ico'"
                        + " aria-hidden='true'>" + ic + "</span>"
                        + "<span class='rm-chk-txt'><b>" + esc(c.etiqueta) + "</b>"
                        + (v ? "<i>" + esc(v) + "</i>" : "") + "</span></li>";
                }).join("") + "</ul>"
                : "<p class='rm-pendiente-nota'>La operación no se cerró. Por integridad no se "
                    + "permiten movimientos nuevos sobre este equipo hasta conciliarla.</p>")
            + "<div class='rm-pendiente-acc'>"
            + "<button type='button' class='rm-btn is-sec' data-rm-ver-op>Consultar operación</button>"
            + "<button type='button' class='rm-btn is-sec' data-rm-reverificar>Verificar nuevamente</button>"
            + (esAdminActual()
                ? "<button type='button' class='rm-btn' data-rm-conciliar>Conciliar movimiento</button>"
                : "<span class='rm-pendiente-nota'>Solicita revisión administrativa.</span>")
            + "</div></div>";
    }

    function cambiarEquipo() {
        ui.equipo = null;
        ui.accion = "";
        ui.destino = null;
        ui.resumen = null;
        ui.claveIdempotencia = "";
        var caja = $("#rm-buscar-caja"), cam = $("#rm-cambiar"), inp = $("#rm-buscar-txt");
        if (caja) caja.hidden = false;
        if (cam) cam.hidden = true;
        limpiarSug();
        var btnX0 = $("#rm-buscar-x"); if (btnX0) btnX0.hidden = true;
        pintarFicha();
        pintarAcciones();
        pintarCamposOperacion();
        pintarUltimo(null);
        pintarTrazabilidad();
        var hist = $("#rm-historial"); if (hist) hist.hidden = true;
        refrescar();
        if (inp) { inp.value = ""; try { inp.focus(); } catch (e) { /* noop */ } }
    }

    /* ---------- Catálogos de destino ---------- */
    function catalogoDe(catId) {
        var c = (ui.catalogos && ui.catalogos.catalogos) || {};
        return c[catId] || [];
    }

    function renderTipos() {
        var cont = $("#rm-tipos");
        if (!cont || !MC) return;
        cont.innerHTML = (MC.CATEGORIAS || []).map(function (c) {
            return "<button type='button' class='rm-tipo' data-cat-id='" + esc(c.id) + "'"
                + " aria-pressed='false'>"
                + "<span class='rm-tipo-marca' aria-hidden='true'>"
                + "<svg viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='3'"
                + " stroke-linecap='round' stroke-linejoin='round'><path d='M5 12.5 10 17.5 19 7'/></svg>"
                + "</span>"
                + "<span class='rm-tipo-ico' aria-hidden='true'>" + (ICONOS[c.id] || "") + "</span>"
                + "<span class='rm-tipo-nom'>" + esc(c.etiqueta) + "</span>"
                + "</button>";
        }).join("");
    }

    function opcionesSelect(sel, lista, vacio) {
        if (!sel) return;
        var html = "<option value=''>" + esc(vacio || "Selecciona…") + "</option>";
        (lista || []).forEach(function (o) {
            html += "<option value='" + esc(o) + "'>" + esc(o) + "</option>";
        });
        sel.innerHTML = html;
    }

    function categoriaActual() { return MC.categoriaPorId(ui.accion ? ui.destinoCategoria : ""); }

    /* La operación elegida determina qué campos se piden.
       Fitment y Traslado entre estaciones eligen POSICIÓN vacante (el motor de
       montaje la valida y la ocupa). Las demás eligen DESTINO físico con las
       seis categorías. */
    function necesitaCategoria() {
        return ui.accion && !esOperacionEstacion();
    }
    function esOperacionEstacion() {
        return ui.accion === "fitment" || ui.accion === "traslado_estaciones";
    }

    /* Rellena los campos dependientes del destino elegido. */
    function pintarCamposOperacion() {
        var bloque = $("#rm-bloque-operacion");
        if (!bloque) return;
        if (!ui.accion || !ui.equipo || !ui.equipo.maestro) {
            bloque.hidden = true;
            return;
        }
        bloque.hidden = false;
        $$("#rm-fields .rm-field").forEach(function (l) {
            var c = l.getAttribute("data-cat");
            l.hidden = !c || c !== ui.destinoCategoria;
        });
        pintarCamposMotivo();

        var esDeEstacion = esOperacionEstacion();
        var vacante = $("#rm-fields-vacante");
        var slotTipos = $("#rm-tipos-slot");
        if (vacante) vacante.hidden = !esDeEstacion;
        if (slotTipos) slotTipos.hidden = !necesitaCategoria();
        if (esDeEstacion) {
            $$("#rm-fields .rm-field").forEach(function (l) { l.hidden = true; });
            var rows = catalogoDe("estacion");
            if (!rows.length) {
                mostrarSinCatalogo("estacion", "Sin ubicaciones configuradas para Estación de bombeo.");
                return;
            }
            mostrarSinCatalogo("", "");
            llenarPosicionesVacantes(rows);
        } else if (ui.destinoCategoria) {
            if (ui.destinoCategoria === "estacion") {
                var filas = catalogoDe("estacion");
                if (!filas.length) {
                    mostrarSinCatalogo("estacion", "Sin ubicaciones configuradas para Estación de bombeo.");
                    return;
                }
                mostrarSinCatalogo("", "");
                llenarCatalogoEstacion(filas);
            } else if (ui.destinoCategoria === "mina") {
                var tajos = catalogoDe("mina");
                var refs = catalogoDe("minaRef");
                opcionesSelect($("#rm-mina-zona"), tajos, "Selecciona zona o tajo…");
                opcionesSelect($("#rm-mina-ref"), refs, "Selecciona punto de referencia…");
                if (!tajos.length || !refs.length) {
                    mostrarSinCatalogo("mina", "Sin ubicaciones configuradas para Mina.");
                } else { mostrarSinCatalogo("", ""); }
            } else {
                var sel = $("#rm-inst-" + ui.destinoCategoria);
                var lista = catalogoDe(ui.destinoCategoria);
                if (!lista.length) {
                    mostrarSinCatalogo(ui.destinoCategoria,
                        "Sin ubicaciones configuradas para esta categoría.");
                    opcionesSelect(sel, [], "Sin ubicaciones configuradas");
                    if (sel) sel.disabled = true;
                } else {
                    mostrarSinCatalogo("", "");
                    if (sel) sel.disabled = false;
                    opcionesSelect(sel, lista);
                }
            }
        }
    }

    function mostrarSinCatalogo(catId, msg) {
        var cont = $("#rm-sinCat");
        if (!cont) return;
        if (!msg) { cont.hidden = true; cont.textContent = ""; return; }
        cont.hidden = false;
        cont.textContent = msg;
    }

    /* Campos propios de cada operación (condición, motivo, bomba entrante). */
    function pintarCamposMotivo() {
        var cond = $("#rm-bloque-condicion");
        if (cond) cond.hidden = !(ui.accion === "defitment" || ui.accion === "reemplazo");
        var ent = $("#rm-bloque-entrante");
        if (ent) ent.hidden = ui.accion !== "reemplazo";
        if (ui.accion === "reemplazo" && ui.equipo) {
            /* Candidatas: bombas libres del inventario. */
            var maestros = (ui.catalogos && ui.catalogos.maestros) || [];
            var sel = $("#rm-entrante");
            if (sel) {
                var libres = maestros.filter(function (m) {
                    return m.codigo && m.codigo.toUpperCase() !== (ui.equipo.maestro.codigo || "").toUpperCase();
                }).map(function (m) { return m.codigo; });
                opcionesSelect(sel, unicos(libres).slice(0, 400), "Selecciona la bomba entrante…");
            }
        }
        var condSel = $("#rm-condicion");
        if (condSel && condSel.options.length <= 1) {
            opcionesSelect(condSel, ["Operativa", "Con falla", "Pendiente de diagnostico"],
                "Selecciona la condición…");
        }
    }

    /* Campos del destino cuando es una estación (Fitment no: ahí se elige
       posición vacante). */
    function llenarCatalogoEstacion(rows) {
        var sTajo = $("#rm-tajo"), sLinea = $("#rm-linea"),
            sNivel = $("#rm-nivel"), sPos = $("#rm-posicion");
        if (!sTajo) return;
        opcionesSelect(sTajo, unicos(rows.map(function (p) { return p.tajo; })), "Selecciona tajo…");
        sLinea.innerHTML = "<option value=''>Selecciona tajo primero</option>";
        sNivel.innerHTML = "<option value=''>Selecciona línea primero</option>";
        sPos.innerHTML = "<option value=''>Selecciona nivel primero</option>";
    }

    function llenarPosicionesVacantes(rows) {
        var sel = $("#rm-posicion-destino");
        if (!sel) return;
        var vacantes = rows.filter(function (p) {
            return txt(p.clavePosicion) && !txt(p.bombaInstalada);
        });
        if (!vacantes.length) {
            mostrarSinCatalogo("estacion",
                "Sin posiciones vacantes configuradas. Todas las posiciones con clave están ocupadas.");
            sel.innerHTML = "<option value=''>Sin posiciones vacantes</option>";
            return;
        }
        var html = "<option value=''>Selecciona posición vacante…</option>";
        vacantes.forEach(function (p) {
            html += "<option value='" + esc(p.clavePosicion) + "'>"
                + esc(p.clavePosicion + " · " + [p.tajo, p.lineaId, p.nivel].filter(Boolean).join(" · "))
                + "</option>";
        });
        sel.innerHTML = html;
    }

    /* ---------- Lectura del destino / comando -------------------------- */
    function leerDestino() {
        var cat = ui.destinoCategoria;
        if (!cat) return { ok: false, error: "Selecciona el tipo de ubicación." };
        var d = {};
        if (cat === "estacion") {
            var sPos = $("#rm-posicion");
            var opt = sPos && sPos.selectedOptions && sPos.selectedOptions[0];
            if (!opt || !txt(opt.value)) {
                return { ok: false, error: "Falta la posición o estación." };
            }
            d.tajo = txt(opt.getAttribute("data-tajo"));
            d.linea = txt(opt.getAttribute("data-linea"));
            d.nivel = txt(opt.getAttribute("data-nivel"));
            d.clavePosicion = txt(opt.getAttribute("data-clave"));
            d.estacionBombeo = txt(opt.getAttribute("data-eb"));
            d.estacionNombre = txt(opt.getAttribute("data-nombre"));
            d.permitirSinNivel = !d.nivel;
        } else if (cat === "mina") {
            d.tajo = txt(($("#rm-mina-zona") || {}).value || "");
            d.referencia = txt(($("#rm-mina-ref") || {}).value || "");
        } else if (cat === "bodega") {
            var bod = txt(($("#rm-inst-bodega") || {}).value || "");
            var inte = txt(($("#rm-bodega-int") || {}).value || "");
            d.detalle = bod && inte ? (bod + " · " + inte) : (bod || inte);
        } else {
            d.detalle = txt(($("#rm-inst-" + cat) || {}).value || "");
        }
        return MC.validarDestino(cat, d);
    }

    /* Arma el comando que se manda a MovimientoComandos. */
    function armarComando() {
        var e = ui.equipo;
        if (!e || !ui.accion) return null;
        var iso = valorInputAISO(($("#rm-fecha") || {}).value || "");
        var c = {
            operacion: ui.accion,
            bomba: e.maestro.codigo,
            fechaEfectiva: iso,
            usuario: ui.usuario,
            usuarioId: ui.usuarioId,
            observaciones: txt(($("#rm-obs") || {}).value || ""),
            condicionRetiro: txt(($("#rm-condicion") || {}).value || ""),
            motivoDescripcion: txt(($("#rm-motivo") || {}).value || ""),
            claveIdempotencia: ui.claveIdempotencia
        };
        if (["movimiento_fisico", "asignacion_inicial", "repuesto"].indexOf(ui.accion) >= 0) {
            c.origenRevisado = e.asignacion ? e.asignacion.movimientoVigente : "";
            c.etagRevisado = e.asignacion ? e.asignacion.etag : "";
            c.claveIdempotencia = "";
        }
        if (ui.accion === "reemplazo") c.bombaEntrante = txt(($("#rm-entrante") || {}).value || "");
        if (ui.accion === "fitment" || ui.accion === "traslado_estaciones") {
            c.posicionDestinoClave = txt(($("#rm-posicion-destino") || {}).value || "");
        } else if (esOperacionDestino()) {
            var v = leerDestino();
            if (v.ok) {
                c.destinoCategoria = ui.destinoCategoria;
                c.destinoDatos = leerDatosDestino();
                c.destinoTipo = MC.destinoTipoAsig(v.ubicacion);
                c.destinoDetalle = MC.detalleConCategoria(v.ubicacion);
                c.ubicacion = v.ubicacion;
            }
            if (ui.accion === "repuesto") {
                c.posicionReferencia = txt(c.destinoDatos && c.destinoDatos.clavePosicion);
            }
        }
        return c;
    }

    function esOperacionDestino() {
        return ui.accion && ui.accion !== "fitment" && ui.accion !== "traslado_estaciones"
            && ui.accion !== "reemplazo";
    }

    function leerDatosDestino() {
        var cat = ui.destinoCategoria, d = {};
        if (cat === "estacion") {
            var sPos = $("#rm-posicion");
            var opt = sPos && sPos.selectedOptions && sPos.selectedOptions[0];
            if (opt) {
                d.tajo = txt(opt.getAttribute("data-tajo"));
                d.linea = txt(opt.getAttribute("data-linea"));
                d.nivel = txt(opt.getAttribute("data-nivel"));
                d.clavePosicion = txt(opt.getAttribute("data-clave"));
                d.estacionBombeo = txt(opt.getAttribute("data-eb"));
                d.estacionNombre = txt(opt.getAttribute("data-nombre"));
                d.permitirSinNivel = !d.nivel;
            }
        } else if (cat === "mina") {
            d.tajo = txt(($("#rm-mina-zona") || {}).value || "");
            d.referencia = txt(($("#rm-mina-ref") || {}).value || "");
        } else if (cat === "bodega") {
            var bod = txt(($("#rm-inst-bodega") || {}).value || "");
            var inte = txt(($("#rm-bodega-int") || {}).value || "");
            d.detalle = bod && inte ? (bod + " · " + inte) : (bod || inte);
        } else {
            d.detalle = txt(($("#rm-inst-" + cat) || {}).value || "");
        }
        return d;
    }

    /* ---------- Refresco del resumen ---------- */
    function textoOrigen() {
        var e = ui.equipo;
        if (!e) return "Por consultar";
        if (e.situacion === "montada" && e.posicion) {
            return [e.posicion.tajo, e.posicion.lineaId, e.posicion.nivel]
                .filter(Boolean).join(" · ") || e.posicion.clavePosicion;
        }
        if (e.situacion === "libre_sin_ubicacion") return "Sin ubicación registrada";
        return e.ubicacionTexto || "Sin ubicación registrada";
    }

    function textoDestino() {
        var e = ui.equipo;
        if (!e) return "Por seleccionar";
        /* Con un movimiento pendiente no hay destino por elegir: se muestra el
           destino REGISTRADO por esa operación. */
        if (e.pendiente) {
            var m = e.pendiente;
            var reg = txt(m.DestinoDetalle) || txt(m.DestinoEstacion)
                || [txt(m.Tajo), txt(m.LineaId), txt(m.Nivel)].filter(Boolean).join(" · ")
                || txt(m.PosicionDestinoClave) || txt(m.PosicionClave);
            return reg || "Sin destino registrado";
        }
        if (ui.accion === "fitment" || ui.accion === "traslado_estaciones") {
            var pd = txt(($("#rm-posicion-destino") || {}).value || "");
            if (!pd) return "Por seleccionar";
            var fila = (ui.equipo.datos.estaciones || []).filter(function (p) {
                return p.clavePosicion === pd;
            })[0];
            return pd + (fila ? " · " + [fila.tajo, fila.lineaId, fila.nivel].filter(Boolean).join(" · ") : "");
        }
        if (ui.accion === "reemplazo") {
            var ent = txt(($("#rm-entrante") || {}).value || "");
            return ent ? (ent + " · se instala en la posición") : "Por seleccionar";
        }
        var v = leerDestino();
        return v.ok ? v.ubicacion.texto : "Por seleccionar";
    }

    function pintarResumen() {
        var e = ui.equipo;
        var cod = $("#rm-res-cod"), tip = $("#rm-res-tipo"), des = $("#rm-res-desc");
        if (cod) cod.textContent = e ? e.maestro.codigo : "Sin equipo";
        if (tip) tip.textContent = e ? tipoActivo(e.maestro)
            : "Busca un código o nombre";
        if (des) {
            var d = e ? [txt(e.maestro.modelo), txt(e.maestro.descripcion),
                txt(e.maestro.motor) ? ("Motor " + txt(e.maestro.motor)) : "",
                txt(e.maestro.flota)].filter(Boolean).join(" · ") : "";
            des.hidden = !d;
            des.textContent = d;
        }
        var chip = $("#rm-res-op"), chipTxt = $("#rm-res-op-txt");
        if (chip) {
            if (!e) { chip.hidden = true; }
            else {
                chip.hidden = false;
                var acc = accionActual();
                chip.className = "rm-chip " + (acc ? "is-traslado" : "is-inicial");
                if (chipTxt) chipTxt.textContent = acc ? acc.texto : (SIT[e.situacion] || SIT.fallo).txt;
            }
        }

        var or = $("#rm-res-origen"), orSub = $("#rm-res-origen-sub");
        if (or) or.textContent = textoOrigen();
        if (orSub) orSub.textContent = e ? (e.hayMontaje
            ? "Montada en " + (e.posicion.clavePosicion || "una posición")
            : "Sin montaje vigente") : "";

        var de = $("#rm-res-destino"), deSub = $("#rm-res-destino-sub");
        var destino = textoDestino();
        if (de) de.textContent = destino;
        if (deSub) deSub.textContent = accionActual() ? accionActual().sub : "";

        var fe = $("#rm-res-fecha");
        if (fe) fe.textContent = textoColombia(valorInputAISO(($("#rm-fecha") || {}).value || "")) || "Sin fecha";
        var re = $("#rm-res-responsable");
        if (re) re.textContent = ui.usuario || "Usuario de la sesión";
        var ft = $("#rm-fecha-txt");
        if (ft) ft.value = textoColombiaDeInputLocal(($("#rm-fecha") || {}).value || "");
    }

    function accionActual() {
        if (!ui.equipo || !ui.accion) return null;
        return (ui.equipo.acciones || []).filter(function (a) { return a.id === ui.accion; })[0] || null;
    }

    /* ---------- Validación y estado del botón ---------- */
    /* Con un movimiento pendiente el equipo queda BLOQUEADO: no hay campos de
       nueva operación, ni fecha, ni observaciones, ni botón «Revisar». */
    function equipoBloqueado(e) {
        return !!(e && (e.pendiente || e.conflicto || !e.lecturaCompleta));
    }

    function refrescar() {
        pintarResumen();
        var motivo = "";
        var e = ui.equipo;

        if (!e) { guia("Busca un equipo por código o nombre."); }
        else if (!ui.accion) { guia("Elige la operación según la situación del equipo."); }
        else { guia(""); }

        if (!e || !ui.accion) { motivo = ""; }
        else if (!e.lecturaCompleta) {
            motivo = "No se pudo verificar la situación del equipo. No se permite escribir.";
        } else if (e.conflicto) {
            motivo = e.conflicto.titulo + ": " + e.conflicto.detalle
                + " Concordar los registros antes de mover este equipo.";
        } else if (e.pendiente) {
            motivo = "Existe la operación " + txt(e.pendiente.Title)
                + " sin verificar. Consulta su resultado antes de reintentar.";
        } else if (esOperacionDestino()) {
            var v = leerDestino();
            if (!v.ok) motivo = v.error;
        } else if (ui.accion === "fitment" || ui.accion === "traslado_estaciones") {
            if (!txt(($("#rm-posicion-destino") || {}).value || "")) {
                motivo = "Falta la posición de destino.";
            }
        }
        if (!motivo && e && ui.accion) {
            if (!valorInputAISO(($("#rm-fecha") || {}).value || "")) {
                motivo = "La fecha u hora del movimiento no es válida.";
            } else if ((ui.accion === "defitment" || ui.accion === "reemplazo")
                && !txt(($("#rm-condicion") || {}).value || "")) {
                motivo = "Falta la condición de retiro.";
            } else if (ui.accion === "reemplazo" && !txt(($("#rm-entrante") || {}).value || "")) {
                motivo = "Falta la bomba entrante.";
            } else if (!guardadoHabilitado()) {
                motivo = (!ui.permiso || !ui.permiso.puede)
                    ? "Tu rol no permite registrar movimientos."
                    : "El esquema de SharePoint todavía no permite registrar movimientos.";
            }
        }

        var av = $("#rm-aviso");
        if (av) {
            if (motivo && !equipoBloqueado(e)) {
                av.hidden = false; av.className = "rm-aviso is-error"; av.textContent = motivo;
            } else { av.hidden = true; av.textContent = ""; }
        }

        /* Campos de nueva operación, fecha, observaciones y botón «Revisar»:
           ocultos si el equipo está bloqueado. El motivo lo explica la tarjeta
           única de diagnóstico (o el conflicto), sin advertencias repetidas. */
        var bloq = equipoBloqueado(e);
        if (bloq) {
            var bloqueOp = $("#rm-bloque-operacion");
            if (bloqueOp) bloqueOp.hidden = true;
            var bFecha = $("#rm-bloque-fecha");
            if (bFecha) bFecha.hidden = true;
            var bObs = $("#rm-bloque-obs");
            if (bObs) bObs.hidden = true;
            var bRev = $("#rm-revisar");
            if (bRev) bRev.hidden = true;
        } else {
            var bRev2 = $("#rm-revisar");
            if (bRev2) bRev2.hidden = false;
            var bFecha2 = $("#rm-bloque-fecha");
            if (bFecha2) bFecha2.hidden = false;
            var bObs2 = $("#rm-bloque-obs");
            if (bObs2) bObs2.hidden = false;
        }
        var btn = $("#rm-revisar");
        var ok = !!(e && ui.accion && !motivo && !bloq && guardadoHabilitado());
        if (btn) btn.disabled = !ok;
        marcarPaso(bloq ? 1 : (!e ? 0 : (!ui.accion ? 1 : 2)));
    }

    /* ---------- Selección de operación ---------- */
    function seleccionarAccion(id) {
        if (!ui.equipo || !ui.equipo.maestro) return;
        if (id === "condicion_tecnica") { abrirCondicionTecnica(); return; }
        var acc = (ui.equipo.acciones || []).filter(function (a) { return a.id === id; })[0];
        if (!acc) return;
        ui.accion = id;
        ui.destinoCategoria = id === "repuesto" ? "estacion" : "";
        ui.claveIdempotencia = "";
        ui.resumen = null;
        $$("#rm-acciones .rm-accion").forEach(function (b) {
            b.setAttribute("aria-pressed", b.getAttribute("data-accion") === id ? "true" : "false");
        });
        $$("#rm-tipos .rm-tipo").forEach(function (b) {
            var estacion = b.getAttribute("data-cat-id") === "estacion";
            b.disabled = id === "repuesto" && !estacion;
            b.setAttribute("aria-pressed", id === "repuesto" && estacion ? "true" : "false");
        });
        pintarCamposOperacion();
        refrescar();
    }

    /* ---------- Registrar condición técnica (v17.61) ----------------------
       Reutiliza el diálogo existente con los campos de condición. NO toca
       BomEstaciones, ubicación, ocupación, horas ni estado operativo. */
    function abrirCondicionTecnica() {
        var e = ui.equipo;
        var EC = root.EventosCondicion;
        if (!e || !e.maestro || !EC) return;
        if (!puedeCondicion(e)) {
            msgBuscar("error", "Tu rol no permite registrar condición técnica.");
            return;
        }
        var dlg = $("#rm-dlg");
        if (!dlg) return;
        var tit = $("#rm-dlg-tit"), sub = $("#rm-dlg-sub"), ruta = $("#rm-dlg-route"),
            efectos = $("#rm-dlg-efectos"), obs = $("#rm-dlg-obs"), msg = $("#rm-dlg-msg");
        if (tit) tit.textContent = "Actualizar condición técnica";
        if (sub) sub.textContent = e.maestro.codigo + " · " + tipoActivo(e.maestro)
            + " · " + (textoColombia(new Date().toISOString()) || "");
        if (obs) { obs.hidden = true; obs.textContent = ""; }

        var ubic = textoOrigen();
        if (ruta) {
            ruta.innerHTML = "<div style='font-size:13px;color:#52697e'>Ubicación actual (solo lectura)</div>"
                + "<div style='font-weight:650;margin-bottom:10px'>" + esc(ubic) + "</div>"
                + "<div style='font-size:13px;color:#52697e'>Condición anterior</div>"
                + "<div style='font-weight:650;margin-bottom:10px' id='rm-cond-ant'>"
                + "Consultando…</div>"
                + "<label class='rm-field' style='margin-bottom:10px'><span>Fecha y hora efectiva</span>"
                + "<input type='datetime-local' id='rm-cond-fecha' value='"
                + esc(ahoraBogotaLocalInput()) + "'></label>"
                + "<label class='rm-field' style='margin-bottom:10px'><span>Tipo de evento</span>"
                + "<select id='rm-cond-evento'><option value=''>Selecciona el evento…</option>"
                + EC.EVENTOS.map(function (x) {
                    return "<option value='" + esc(x) + "'>" + esc(x) + "</option>";
                }).join("") + "</select></label>"
                + "<label class='rm-field' style='margin-bottom:10px'><span>Condición nueva</span>"
                + "<select id='rm-cond-nueva'><option value=''>Selecciona la condición…</option>"
                + EC.CONDICIONES.map(function (x) {
                    return "<option value='" + esc(x) + "'>" + esc(x) + "</option>";
                }).join("") + "</select></label>"
                + "<label class='rm-field' style='margin-bottom:10px'><span>Orden de trabajo (opcional)</span>"
                + "<input type='text' id='rm-cond-ot' maxlength='60' autocomplete='off'></label>"
                + "<label class='rm-field' style='margin-bottom:10px'><span>Observaciones (opcional)</span>"
                + "<textarea id='rm-cond-obs' rows='2' maxlength='400'></textarea></label>";
        }
        if (efectos) {
            efectos.innerHTML = "";
        }
        if (msg) { msg.hidden = true; msg.textContent = ""; }
        var btn = $("#rm-dlg-confirmar");
        if (btn) { btn.textContent = "Registrar condición"; btn.disabled = false; }

        /* El select del evento sugiere la condición. Se registra con
           `enlazar` para que el desmontaje retire el listener cuando el
           diálogo se vuelve a construir. */
        var selEv = $("#rm-cond-evento");
        enlazar(selEv, "change", function () {
            var sug = EC.SUGIERE[selEv.value];
            var selC = $("#rm-cond-nueva");
            if (sug && selC) selC.value = sug;
        });

        /* Condición anterior: se lee de BomEventosCondicion (fuente única). */
        if (EC.leerTodos && EC.deEquipo && EC.vigente) {
            EC.leerTodos().then(function (r) {
                var celda = $("#rm-cond-ant");
                if (!celda) return;
                if (!r || !r.ok) {
                    celda.textContent = "Sin información suficiente (no se pudo leer BomEventosCondicion)";
                    return;
                }
                var vig = EC.vigente(EC.deEquipo(e.maestro.codigo, r.items || []));
                celda.textContent = vig ? vig.condicionNueva : "(sin condición registrada)";
            }).catch(function () {
                var celda = $("#rm-cond-ant");
                if (celda) celda.textContent = "Sin información suficiente";
            });
        }

        /* Guardado específico: desactiva temporalmente el confirmar de movimiento. */
        ui._condicion = true;
        if (dlg.showModal) { try { dlg.showModal(); } catch (err) { dlg.setAttribute("open", ""); } }
    }

    function confirmarCondicionTecnica() {
        var EC = root.EventosCondicion;
        var e = ui.equipo;
        if (!EC || !e || !e.maestro) return;
        var tipoEvento = txt(($("#rm-cond-evento") || {}).value || "");
        var condicionNueva = txt(($("#rm-cond-nueva") || {}).value || "");
        var ot = txt(($("#rm-cond-ot") || {}).value || "");
        var obs = txt(($("#rm-cond-obs") || {}).value || "");
        var msg = $("#rm-dlg-msg");
        if (!tipoEvento) { if (msg) { msg.hidden = false; msg.className = "rm-dlg-msg is-error"; msg.textContent = "Selecciona el tipo de evento."; } return; }
        if (!condicionNueva) { if (msg) { msg.hidden = false; msg.className = "rm-dlg-msg is-error"; msg.textContent = "Selecciona la condición resultante."; } return; }

        var btn = $("#rm-dlg-confirmar");
        if (btn) { btn.disabled = true; btn.setAttribute("aria-busy", "true"); }
        if (msg) { msg.hidden = false; msg.textContent = "Verificando con SharePoint…"; }

        EC.registrar({
            equipo: e.maestro.codigo,
            tipoEvento: tipoEvento,
            condicionNueva: condicionNueva,
            fechaEfectiva: (function () {
                var v = txt(($("#rm-cond-fecha") || {}).value || "");
                var d = v ? new Date(v) : new Date();
                return isNaN(d.getTime()) ? new Date().toISOString() : d.toISOString();
            })(),
            referenciaOt: ot,
            observaciones: obs,
            usuario: ui.usuario,
            usuarioId: ui.usuarioId,
            fuente: "Reportar-Movimiento"
        }, ui.permiso).then(function (r) {
            if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
            if (!r || !r.ok) {
                if (msg) { msg.hidden = false; msg.className = "rm-dlg-msg is-error";
                    msg.textContent = (r && r.error) || "No se pudo registrar el evento."; }
                return;
            }
            ui._condicion = false;
            cerrarRevision();
            msgBuscar("ok", r.repetido
                ? "Ese evento de condición ya estaba registrado; no se duplicó."
                : "Condición técnica registrada y verificada por relectura.");
            return seleccionarEquipo(e.maestro.codigo);
        }).catch(function (err) {
            if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
            if (msg) { msg.hidden = false; msg.className = "rm-dlg-msg is-error";
                msg.textContent = "Error al registrar: " + ((err && err.message) || err); }
        });
    }

    function seleccionarCategoria(catId) {
        if (!ui.equipo || !ui.accion) return;
        ui.destinoCategoria = catId;
        ui.claveIdempotencia = "";
        ui.resumen = null;
        $$("#rm-tipos .rm-tipo").forEach(function (b) {
            b.setAttribute("aria-pressed", b.getAttribute("data-cat-id") === catId ? "true" : "false");
        });
        $$("#rm-fields select").forEach(function (s) { if (s.options.length) s.value = ""; });
        var bi = $("#rm-bodega-int"); if (bi) bi.value = "";
        pintarCamposOperacion();
        refrescar();
    }

    /* ---------- Último movimiento e historial ---------------------------
       Tres fechas que NO son lo mismo y se muestran por separado:
         · último CONFIRMADO  → el movimiento Completado más reciente
                                (BomMovimientosBombas), si existe.
         · PENDIENTE          → movimiento sin cerrar; nunca se presenta
                                como completado.
         · histórico del maestro → BomActivos.FechaMovimiento (referencia). */
    function pintarUltimo(m) {
        var box = $("#rm-ultimo"), t = $("#rm-ultimo-txt");
        if (!box) return;
        var e = ui.equipo;
        var filas = [];

        if (e && e.ultimoConfirmado) {
            var uc = e.ultimoConfirmado;
            filas.push("Último movimiento confirmado: "
                + (textoColombia(uc.FechaEfectiva || uc.FechaRegistro) || "—")
                + (txt(uc.Title) ? " · " + txt(uc.Title) : ""));
        }
        if (e && e.pendiente) {
            var p = e.pendiente;
            filas.push("Movimiento PENDIENTE de verificación: "
                + (textoColombia(p.FechaEfectiva || p.FechaRegistro) || "—")
                + " · " + txt(p.Title)
                + " (" + (txt(p.Resultado) || "sin resultado") + ")");
        }
        if (m && txt(m.fechaMovimiento)) {
            filas.push("Último movimiento del inventario maestro: "
                + (textoColombia(m.fechaMovimiento) || "—"));
        }

        if (!filas.length) { box.hidden = true; return; }
        box.hidden = false;
        if (t) {
            t.innerHTML = filas.map(function (f) {
                return "<span style='display:block'>" + esc(f) + "</span>";
            }).join("");
        }
    }

    function pintarHistorial(bomba) {
        var sec = $("#rm-historial"), lista = $("#rm-hist-lista");
        if (!sec || !lista) return;
        sec.hidden = true;
        lista.innerHTML = "";
        U.getHistorialMovimientos(bomba).then(function (filas) {
            if (!filas || !filas.length) { sec.hidden = true; return; }
            lista.innerHTML = filas.slice(0, 12).map(function (f) {
                var destino = [f.DestinoTipo, f.DestinoDetalle].filter(Boolean).join(" · ")
                    || [f.Tajo, f.LineaId, f.Nivel].filter(Boolean).join(" · ")
                    || f.PosicionClave || "—";
                return "<div class='rm-hist-it'>"
                    + "<div><strong>" + esc(f.TipoOperacion || "Movimiento") + " → " + esc(destino) + "</strong></div>"
                    + "<div style='font-size:12.5px;color:#5b7287'>"
                    + esc(textoColombia(f.FechaEfectiva || f.FechaRegistro) || "—")
                    + (f.UsuarioResponsable ? " · " + esc(f.UsuarioResponsable) : "")
                    + (f.Resultado ? " · Estado: " + esc(f.Resultado) : "")
                    + "</div></div>";
            }).join("");
        }).catch(function () { sec.hidden = true; });
    }

    /* ---------- Detalle de la operación pendiente ------------------------
       «Consultar operación»: muestra los datos reales del movimiento que
       bloquea al equipo. Sólo lee. */
    function abrirDetalleOperacion() {
        var e = ui.equipo;
        if (!e || !e.pendiente) return;
        var m = e.pendiente;
        var dlg = $("#rm-dlg");
        if (!dlg) return;
        var tit = $("#rm-dlg-tit"), sub = $("#rm-dlg-sub"), ruta = $("#rm-dlg-route"),
            efectos = $("#rm-dlg-efectos"), obs = $("#rm-dlg-obs"), msg = $("#rm-dlg-msg"),
            btnConf = $("#rm-dlg-confirmar"), btnEdit = $("#rm-dlg-editar"),
            btnCanc = $("#rm-dlg-cancelar");
        if (tit) tit.textContent = "Operación pendiente";
        if (sub) sub.textContent = txt(m.Title);
        if (ruta) {
            ruta.innerHTML = "<div style='font-size:13px;color:#52697e'>Tipo</div>"
                + "<div style='font-weight:650;margin-bottom:10px'>" + esc(txt(m.TipoOperacion)) + "</div>"
                + "<div style='font-size:13px;color:#52697e'>Resultado</div>"
                + "<div style='font-weight:650;margin-bottom:10px'>" + esc(txt(m.Resultado)) + "</div>"
                + "<div style='font-size:13px;color:#52697e'>Fecha</div>"
                + "<div style='font-weight:650'>"
                + esc(textoColombia(m.FechaEfectiva || m.FechaRegistro) || "—") + "</div>";
        }
        if (efectos) {
            efectos.innerHTML = "<div class='rm-efecto'>Origen: "
                + esc(txt(m.PosicionOrigenClave) || txt(m.PosicionClave) || "—") + "</div>"
                + "<div class='rm-efecto'>Destino: "
                + esc(txt(m.DestinoDetalle) || txt(m.DestinoEstacion) || "—") + "</div>"
                + "<div class='rm-efecto'>Responsable: "
                + esc(txt(m.UsuarioResponsable) || "—") + "</div>";
        }
        if (obs) { obs.hidden = true; obs.textContent = ""; }
        if (msg) {
            msg.hidden = false;
            msg.textContent = "Mientras esta operación no esté conciliada, la vista no permite "
                + "movimientos nuevos sobre el equipo.";
        }
        if (btnConf) btnConf.hidden = true;
        if (btnEdit) btnEdit.hidden = true;
        if (btnCanc) btnCanc.textContent = "Cerrar";
        if (dlg.showModal) { try { dlg.showModal(); } catch (err) { dlg.setAttribute("open", ""); } }
    }

    /* ---------- Revisión ---------- */
    function abrirRevision() {
        if (!ui.equipo || !ui.accion) { refrescar(); return; }
        var cmd = armarComando();
        if (!cmd) { refrescar(); return; }
        MC.previsualizar(cmd).then(function (pv) {
            if (!pv.ok) {
                refrescar();
                var av = $("#rm-aviso");
                if (av) {
                    av.hidden = false;
                    av.className = "rm-aviso is-error";
                    av.textContent = pv.errores[0] || "El comando no es válido.";
                }
                return;
            }
            ui.claveIdempotencia = cmd.claveIdempotencia = pv.claveIdempotencia;
            ui.resumen = { comando: cmd, previsualizacion: pv };
            pintarDialogo(cmd, pv);
            var dlg = $("#rm-dlg");
            if (dlg && dlg.showModal) {
                try { dlg.showModal(); } catch (e) { dlg.setAttribute("open", ""); }
            }
            marcarPaso(2);
        }).catch(function (err) {
            var av = $("#rm-aviso");
            if (av) {
                av.hidden = false;
                av.className = "rm-aviso is-error";
                av.textContent = "No se pudo validar la operación: " + ((err && err.message) || err);
            }
        });
    }

    function pintarDialogo(cmd, pv) {
        var acc = accionActual();
        var tit = $("#rm-dlg-tit"), sub = $("#rm-dlg-sub"), ruta = $("#rm-dlg-route"),
            obs = $("#rm-dlg-obs"), efectos = $("#rm-dlg-efectos"), msg = $("#rm-dlg-msg"),
            btn = $("#rm-dlg-confirmar");
        if (tit) tit.textContent = acc ? acc.texto : "Confirmar movimiento";
        if (sub) sub.textContent = ui.equipo.maestro.codigo + " · "
            + tipoActivo(ui.equipo.maestro) + " · "
            + textoColombia(cmd.fechaEfectiva);
        if (ruta) {
            var destino = textoDestino();
            ruta.innerHTML = "<div style='font-size:13px;color:#52697e'>Origen</div>"
                + "<div style='font-weight:650;margin-bottom:10px'>" + esc(textoOrigen()) + "</div>"
                + "<div style='font-size:13px;color:#52697e'>Destino</div>"
                + "<div style='font-weight:650;color:#007970'>" + esc(destino) + "</div>";
        }
        var o = txt(cmd.observaciones);
        if (obs) {
            if (o) { obs.hidden = false; obs.textContent = "Observaciones: " + o; }
            else { obs.hidden = true; obs.textContent = ""; }
        }
        if (efectos) {
            efectos.innerHTML = (pv.efectos || []).map(function (t) {
                return "<div class='rm-efecto'>· " + esc(t) + "</div>";
            }).join("");
        }
        if (msg) { msg.hidden = true; msg.textContent = ""; }
        if (btn) { btn.hidden = false; btn.disabled = false; btn.removeAttribute("aria-busy"); }
        var editar = $("#rm-dlg-editar"), cancelar = $("#rm-dlg-cancelar");
        if (editar) editar.hidden = false;
        if (cancelar) cancelar.textContent = "Cancelar";
        /* Si venimos de «condición técnica» u otra vista, se restaura el
           contenido propio del movimiento. */
        if (btn) btn.textContent = "Confirmar movimiento";
        ui._condicion = false;
    }

    function cerrarRevision() {
        var dlg = $("#rm-dlg");
        if (!dlg) return;
        if (dlg.close) { try { dlg.close(); } catch (e) { dlg.removeAttribute("open"); } }
        else dlg.removeAttribute("open");
        ui._condicion = false;
        var btn = $("#rm-dlg-confirmar");
        if (btn) btn.textContent = "Confirmar movimiento";
        marcarPaso(2);
    }

    function msgDialogo(texto) {
        var el = $("#rm-dlg-msg");
        if (!el) return;
        if (!texto) { el.hidden = true; el.textContent = ""; return; }
        el.hidden = false;
        el.textContent = texto;
    }

    /* ---------- Confirmación ------------------------------------------- */
    function confirmar() {
        if (ui._condicion) { confirmarCondicionTecnica(); return; }
        if (ui.guardando) return;
        if (!ui.resumen || !guardadoHabilitado()) {
            msgDialogo("No se puede confirmar. Cierra y revisa el equipo y los permisos.");
            return;
        }
        ui.guardando = true;
        var btn = $("#rm-dlg-confirmar");
        var cmd = ui.resumen.comando;
        var controles = ["#rm-dlg-editar", "#rm-dlg-cancelar", "#rm-dlg-cerrar"];
        controles.forEach(function (s) { var el = $(s); if (el) el.disabled = true; });
        if (btn) { btn.disabled = true; btn.setAttribute("aria-busy", "true"); btn.textContent = "Guardando…"; }
        msgDialogo("Verificando el movimiento con SharePoint…");
        var avisoLento = setTimeout(function () {
            msgDialogo("La respuesta está tardando. No reenvíes el movimiento. ");
            var zona = $("#rm-dlg-msg");
            if (zona) {
                var enlace = document.createElement("a");
                enlace.href = "Reportar-Movimiento.aspx?bomba=" + encodeURIComponent(cmd.bomba);
                enlace.target = "_blank";
                enlace.rel = "noopener";
                enlace.textContent = "Consultar el equipo en otra pestaña";
                zona.appendChild(enlace);
            }
        }, 15000);
        function liberar() {
            clearTimeout(avisoLento);
            ui.guardando = false;
            controles.forEach(function (s) { var el = $(s); if (el) el.disabled = false; });
            if (btn) {
                btn.disabled = false;
                btn.removeAttribute("aria-busy");
                btn.textContent = "Confirmar movimiento";
            }
        }
        return Promise.resolve().then(function () {
            return MC.confirmar(cmd, ui.permiso);
        }).then(function (r) {
            liberar();
            if (!r || !r.ok) {
                if (r && r.pendienteVerificacion && btn) btn.disabled = true;
                msgDialogo(((r && r.error) || "No se pudo guardar el movimiento.")
                    + (r && r.pendienteVerificacion ? " Cierra y consulta el historial antes de reintentar." : ""));
                return;
            }
            msgDialogo("");
            cerrarRevision();
            var codigo = ui.equipo.maestro.codigo;
            ui.accion = "";
            ui.destinoCategoria = "";
            ui.resumen = null;
            ui.claveIdempotencia = "";
            var obs = $("#rm-obs"); if (obs) obs.value = "";
            return seleccionarEquipo(codigo).then(function () {
                msgBuscar("ok", r.repetido
                    ? "Este movimiento ya estaba registrado; no se duplicó."
                    : "Movimiento confirmado y verificado por relectura.");
                /* Si la operación se abrió desde otra sección (Recuperación
                   DOWN), se avisa para que la aplicación vuelva a ella y
                   refresque sus datos. */
                if (ui.retorno && typeof ui._opciones === "object"
                    && ui._opciones && typeof ui._opciones.onConfirmado === "function") {
                    try { ui._opciones.onConfirmado(ui.equipo); } catch (e) { /* noop */ }
                }
            });
        }).catch(function (err) {
            liberar();
            msgDialogo("Error al guardar: " + ((err && err.message) || err));
        });
    }

    /* ---------- Arranque ---------- */
    function montar(contenedor, opciones) {
        var o = opciones || {};
        if (ui._montado) desmontar();
        raiz = contenedor || document;
        ui._montado = true;
        ui._opciones = o;
        return _iniciar(o);
    }

    /* Cuerpo del arranque. Sirve igual al montar dentro de Estado-Activos y en
       la página propia Reportar-Movimiento.aspx. */
    function _iniciar(o) {
        U = root.UbicacionFisica;
        api = root.SPApi;
        MC = root.MovimientoComandos;
        SE = root.SituacionEquipo;
        if (!U || !api || !MC || !SE) {
            msgBuscar("error", "No se cargó la capa de datos. Recarga la página.");
            return;
        }

        var fecha = $("#rm-fecha");
        if (fecha) fecha.value = ahoraBogotaLocalInput();

        renderTipos();
        marcarPaso(0);

        /* Secuencia de arranque: permisos → esquema → catálogos. El enlace
           profundo (?bomba=) espera a esta promesa: si selecciona el equipo
           antes de que el permiso esté resuelto, `puedeCondicion()` devuelve
           false y la acción «Actualizar condición técnica» no se dibuja. */
        ui._listo = Promise.resolve()
            .then(function () { return resolverPermiso(); })
            .then(function () { return comprobarEsquema(); })
            .then(function () { pintarBloqueo(); })
            .then(function () {
                /* Enlace a Conciliación sólo para administradores. */
                var conc = $("#rm-conciliacion");
                if (conc) conc.hidden = !esAdminActual();
            })
            .then(function () { return U.getCatalogos(); })
            .then(function (c) {
                ui.catalogos = c;
                refrescar();
            })
            .catch(function (err) {
                msgBuscar("error", "No se pudieron leer los catálogos: "
                    + ((err && err.message) || err) + ". Reintenta.");
                refrescar();
            });

        var btnBuscar = $("#rm-buscar-btn");
        if (btnBuscar) enlazar(btnBuscar, "click", function () { limpiarSug(); buscar(); });
        var inp = $("#rm-buscar-txt");
        var btnX = $("#rm-buscar-x");
        if (inp) {
            /* Debounce de ~300 ms: no se consulta por cada tecla. */
            enlazar(inp, "input", function () {
                if (btnX) btnX.hidden = !txt(inp.value);
                if (temporizadorBusqueda) clearTimeout(temporizadorBusqueda);
                temporizadorBusqueda = setTimeout(function () {
                    temporizadorBusqueda = null;
                    sugerir(inp.value);
                }, 300);
            });
            enlazar(inp, "keydown", function (ev) {
                if (ev.key === "ArrowDown") { if (moverSugerencia(1)) ev.preventDefault(); return; }
                if (ev.key === "ArrowUp") { if (moverSugerencia(-1)) ev.preventDefault(); return; }
                if (ev.key === "Escape") {
                    if (!$("#rm-buscar-sug").hidden) { limpiarSug(); ev.preventDefault(); }
                    return;
                }
                if (ev.key === "Enter") {
                    ev.preventDefault();
                    if (confirmarSugerencia()) return;
                    limpiarSug();
                    buscar();
                }
            });
        }
        if (btnX) {
            enlazar(btnX, "click", function () {
                /* Limpia el campo, cancela búsquedas pendientes, descarta
                   respuestas asíncronas anteriores y devuelve el foco. */
                if (inp) { inp.value = ""; try { inp.focus(); } catch (e) { /* noop */ } }
                if (temporizadorBusqueda) { clearTimeout(temporizadorBusqueda); temporizadorBusqueda = null; }
                peticionBusqueda++;
                buscando = false;
                btnX.hidden = true;
                limpiarSug();
                msgBuscar("", "");
                var res0 = $("#rm-resultados");
                if (res0) { res0.hidden = true; res0.innerHTML = ""; }
            });
        }
        var sug = $("#rm-buscar-sug");
        if (sug) {
            enlazar(sug, "click", function (ev) {
                var b = ev.target.closest("[data-bomba]");
                if (!b) return;
                limpiarSug();
                seleccionarEquipo(b.getAttribute("data-bomba"));
            });
        }
        var res = $("#rm-resultados");
        if (res) {
            enlazar(res, "click", function (ev) {
                var b = ev.target.closest("[data-bomba]");
                if (!b) return;
                seleccionarEquipo(b.getAttribute("data-bomba"));
            });
        }
        var cam = $("#rm-cambiar");
        if (cam) enlazar(cam, "click", cambiarEquipo);

        var acciones = $("#rm-acciones");
        if (acciones) {
            enlazar(acciones, "click", function (ev) {
                /* Botones de la tarjeta de pendiente / conflicto. */
                if (ev.target.closest("[data-rm-reverificar]")) {
                    if (ui.equipo) {
                        var cod = ui.equipo.maestro ? ui.equipo.maestro.codigo : "";
                        if (cod) seleccionarEquipo(cod);
                    }
                    return;
                }
                if (ev.target.closest("[data-rm-ver-op]")) {
                    abrirDetalleOperacion();
                    return;
                }
                if (ev.target.closest("[data-rm-conciliar]")) {
                    var url = "Reportar-Movimiento.aspx?conciliar=1";
                    if (ui.equipo && ui.equipo.maestro) {
                        url += "&bomba=" + encodeURIComponent(ui.equipo.maestro.codigo);
                    }
                    window.location.href = url;
                    return;
                }
                var b = ev.target.closest("[data-accion]");
                if (!b) return;
                seleccionarAccion(b.getAttribute("data-accion"));
            });
        }
        var tipos = $("#rm-tipos");
        if (tipos) {
            enlazar(tipos, "click", function (ev) {
                var b = ev.target.closest(".rm-tipo");
                if (!b) return;
                seleccionarCategoria(b.getAttribute("data-cat-id"));
            });
        }

        /* Cascada de estación para destinos de seis categorías */
        var sTajo = $("#rm-tajo");
        if (sTajo) enlazar(sTajo, "change", function () {
            var rows = catalogoDe("estacion").filter(function (p) {
                return txt(p.tajo) === txt(sTajo.value);
            });
            opcionesSelect($("#rm-linea"), unicos(rows.map(function (p) { return p.lineaId; })),
                "Selecciona línea…");
            $("#rm-nivel").innerHTML = "<option value=''>Selecciona línea primero</option>";
            $("#rm-posicion").innerHTML = "<option value=''>Selecciona nivel primero</option>";
            refrescar();
        });
        var sLinea = $("#rm-linea");
        if (sLinea) enlazar(sLinea, "change", function () {
            var rows = catalogoDe("estacion").filter(function (p) {
                return txt(p.tajo) === txt(sTajo.value) && txt(p.lineaId) === txt(sLinea.value);
            });
            opcionesSelect($("#rm-nivel"), unicos(rows.map(function (p) { return p.nivel; })),
                "Selecciona nivel…");
            $("#rm-posicion").innerHTML = "<option value=''>Selecciona nivel primero</option>";
            refrescar();
        });
        var sNivel = $("#rm-nivel");
        if (sNivel) enlazar(sNivel, "change", function () {
            var rows = catalogoDe("estacion").filter(function (p) {
                return txt(p.tajo) === txt(sTajo.value)
                    && txt(p.lineaId) === txt(sLinea.value)
                    && txt(p.nivel) === txt(sNivel.value);
            });
            var html = "<option value=''>Selecciona posición o estación…</option>";
            rows.forEach(function (p, i) {
                var et = p.clavePosicion
                    ? p.clavePosicion + (p.estacionBombeo ? " · " + p.estacionBombeo : "")
                        + (p.nombre ? " · " + p.nombre : "")
                    : (p.nombre || ("Posición " + (i + 1)));
                html += "<option value='" + esc(p.clavePosicion || ("N-" + i)) + "'"
                    + " data-clave='" + esc(p.clavePosicion) + "'"
                    + " data-eb='" + esc(p.estacionBombeo) + "'"
                    + " data-nombre='" + esc(p.nombre) + "'"
                    + " data-tajo='" + esc(p.tajo) + "'"
                    + " data-linea='" + esc(p.lineaId) + "'"
                    + " data-nivel='" + esc(p.nivel) + "'"
                    + ">" + esc(et) + "</option>";
            });
            $("#rm-posicion").innerHTML = html;
            refrescar();
        });

        $$("#rm-fields select, #rm-fields input, #rm-memo, #rm-acciones")
            .forEach(function (el) {
                if (el.id === "rm-tajo" || el.id === "rm-linea" || el.id === "rm-nivel") return;
                enlazar(el, "change", refrescar);
            });
        var obs = $("#rm-obs");
        if (obs) enlazar(obs, "input", refrescar);
        if (fecha) {
            enlazar(fecha, "change", refrescar);
            enlazar(fecha, "input", refrescar);
        }

        var rev = $("#rm-revisar");
        if (rev) enlazar(rev, "click", abrirRevision);
        var dEdit = $("#rm-dlg-editar");
        if (dEdit) enlazar(dEdit, "click", cerrarRevision);
        var dCanc = $("#rm-dlg-cancelar");
        if (dCanc) enlazar(dCanc, "click", function () {
            ui.resumen = null;
            cerrarRevision();
            marcarPaso(1);
        });
        var dCerr = $("#rm-dlg-cerrar");
        if (dCerr) enlazar(dCerr, "click", cerrarRevision);
        var dConf = $("#rm-dlg-confirmar");
        if (dConf) enlazar(dConf, "click", confirmar);
        var dlg = $("#rm-dlg");
        if (dlg) enlazar(dlg, "cancel", function (ev) {
            if (ui.guardando) { ev.preventDefault(); return; }
            marcarPaso(1);
        });

        var verHist = $("#rm-ver-hist");
        if (verHist) enlazar(verHist, "click", function () {
            var sec = $("#rm-historial");
            if (!sec) return;
            sec.hidden = !sec.hidden;
        });

        /* Enlace profundo desde «Reportar cambio de estado»:
           ?bomba=<código>&tajo=…&retorno=…
           La vista revalida el equipo y los permisos; nunca ejecuta una acción
           por abrir la URL. El retorno se conserva en «Volver al selector». */
        var q = paramsUrl();
        /* `opciones` (v17.70): quien monta el componente dentro de
           Estado-Activos pasa `bomba` y `operacion` ya validados desde la URL
           de la página contenedora. Tienen prioridad sobre la URL propia del
           componente. */
        var o2 = o || {};
        var bombaUrl = txt(o2.bomba) || txt(q.bomba);
        var retorno = txt(o2.retorno) || txt(q.retorno);
        if (retorno) {
            var volver = $("#rm-volver");
            if (volver) {
                volver.setAttribute("href", retorno);
                volver.setAttribute("data-rm-retorno", retorno);
            }
        }
        /* Si el usuario confirma un movimiento, al terminar debe regresar a la
           sección de origen (Recuperación DOWN) cuando se abrió desde allí. */
        ui.retorno = retorno;
        if (bombaUrl) {
            Promise.resolve()
                .then(function () { return ui._listo || Promise.resolve(); })
                .then(function () { return seleccionarEquipo(bombaUrl); })
                .then(function () {
                    /* La operación llega como INTENCIÓN: sólo se preselecciona
                       la acción si la situación vigente la permite. El usuario
                       siempre confirma; abrir una URL nunca ejecuta nada. */
                    if (txt(o2.operacion) && ui.equipo) {
                        var idAcc = accionDeOperacion(txt(o2.operacion));
                        if (idAcc) {
                            var disponibles = $$("#rm-acciones [data-accion]")
                                .map(function (b) { return b.getAttribute("data-accion"); });
                            if (disponibles.indexOf(idAcc) >= 0) seleccionarAccion(idAcc);
                        }
                    }
                    if (txt(q.tajo)) {
                        var av = $("#rm-aviso");
                        if (av && !ui.equipo) {
                            av.hidden = false;
                            av.className = "rm-aviso is-error";
                            av.textContent = "La bomba " + bombaUrl + " no está en el inventario maestro.";
                        }
                    }
                });
        }
    }

    /* Traduce la operación pedida por URL a la acción REAL de la interfaz
       (ids de MovimientoComandos.accionesDe). Sólo se aceptan ids reales:
       un valor desconocido se ignora y no preselecciona nada. */
    function accionDeOperacion(op) {
        var t = txt(op).toLowerCase();
        if (!t) return "";
        var mapa = {
            defitment: "defitment",
            desmontar: "defitment",
            fitment: "fitment",
            montar: "fitment",
            reemplazo: "reemplazo",
            reemplazar: "reemplazo",
            movimiento_fisico: "movimiento_fisico",
            movimiento: "movimiento_fisico",
            mover: "movimiento_fisico",
            traslado_estaciones: "traslado_estaciones",
            traslado: "traslado_estaciones",
            trasladar: "traslado_estaciones",
            repuesto: "repuesto",
            asignacion_inicial: "asignacion_inicial",
            asignacion: "asignacion_inicial",
            condicion: "condicion_tecnica",
            condicion_tecnica: "condicion_tecnica"
        };
        return mapa[t] || "";
    }

    /* Lee los parámetros de la URL sin depender de la ruta ni del hash. */
    function paramsUrl() {
        var out = {};
        try {
            var s = String((root.location && root.location.search) || "");
            if (s.charAt(0) === "?") s = s.slice(1);
            s.split("&").forEach(function (par) {
                if (!par) return;
                var i = par.indexOf("=");
                var k = i === -1 ? par : par.slice(0, i);
                var v = i === -1 ? "" : par.slice(i + 1);
                try { out[decodeURIComponent(k).toLowerCase()] = decodeURIComponent(v.replace(/\+/g, " ")); }
                catch (e) { out[k.toLowerCase()] = v; }
            });
        } catch (e) { /* noop */ }
        return out;
    }

    /* Desmontaje: quita los listeners registrados y limpia el estado del
       componente. Se llama al salir de la sección Movimientos y se invoca
       automáticamente al volver a montar. */
    function desmontar() {
        listeners.forEach(function (l) {
            try { l.el.removeEventListener(l.evento, l.fn, l.opciones); } catch (e) { /* noop */ }
        });
        listeners = [];
        ui._montado = false;
        ui.equipo = null;
        ui.accion = "";
        ui.destino = null;
        ui.resumen = null;
        ui.claveIdempotencia = "";
        ui.guardando = false;
        ui._condicion = false;
        if (temporizadorBusqueda) { clearTimeout(temporizadorBusqueda); temporizadorBusqueda = null; }
        peticionBusqueda++;
        sugerencias = [];
        sugerenciaFoco = -1;
        buscando = false;
    }

    /* Montaje usual en la página propia: el documento entero es el
       contenedor y tolera el DOMContentLoaded. */
    function iniciarPagina() {
        montar(document, {});
    }
    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", iniciarPagina);
    } else {
        iniciarPagina();
    }

    root.ReportarMovimiento = {
        montar: montar,
        desmontar: desmontar,
        montado: function () { return !!ui._montado; },
        seleccionarEquipo: seleccionarEquipo,
        seleccionarAccion: seleccionarAccion,
        seleccionarCategoria: seleccionarCategoria,
        abrirRevision: abrirRevision,
        confirmar: confirmar,
        leerDestino: leerDestino,
        armarComando: armarComando,
        refrescar: refrescar,
        _ui: function () { return ui; }
    };
})(typeof window !== "undefined" ? window : globalThis);



