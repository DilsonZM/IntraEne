/* ============================================================================
   REPORTAR MOVIMIENTO — vista de ubicación física (v17.55)
   Página: pages/Reportar-Movimiento.aspx
   ----------------------------------------------------------------------------
   Tres pasos visibles en una misma pantalla:
     1. Equipo   → búsqueda por código o nombre (44–48 px de alto).
     2. Destino  → SEIS categorías con tarjeta seleccionable y catálogo real.
     3. Revisión → diálogo con Editar / Cancelar / Confirmar.

   Reglas
     · En producción arranca con el buscador vacío y sin destino elegido.
     · Un equipo SIN ubicación confirmada recibe una ASIGNACIÓN INICIAL.
     · Un equipo ya ubicado se TRASLADA; el origen se muestra en lectura.
     · Destino incompleto o idéntico al origen se rechaza.
     · Catálogo vacío → «Sin ubicaciones configuradas» y confirmación bloqueada.
     · Revisar y Cancelar no escriben. Confirmar escribe, relee y verifica.
     · Un traslado no cambia horas, estado operativo ni montaje.
     · Sin permiso o sin esquema, el guardado queda DESHABILITADO con motivo.

   Sin dependencias externas. Sin build. Una sola capa REST: SPApi.
   ============================================================================ */
(function (root) {
    "use strict";

    var U = null;
    var api = null;

    var ui = {
        equipo: null,        // { maestro, asignacion, ubicacionActual, tieneUbicacion }
        origen: null,        // ubicación vigente normalizada (o null)
        catalogos: null,     // { catalogos:{...}, estacion:[...] }
        categoria: "",       // id de la categoría elegida
        resumen: null,       // { ubicacion, iso, fechaTxt }
        claveIdempotencia: "",
        guardando: false,
        permiso: null,
        hayEsquema: false,
        usuario: ""
    };

    function $(s, c) { return (c || document).querySelector(s); }
    function $$(s, c) { return Array.prototype.slice.call((c || document).querySelectorAll(s)); }
    function txt(v) { return String(v == null ? "" : v).trim(); }
    function esc(v) {
        return String(v == null ? "" : v)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }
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
    function isoATextoColombia(iso) {
        var d = new Date(txt(iso));
        if (isNaN(d.getTime())) return txt(iso) || "—";
        try {
            return d.toLocaleString("es-CO", {
                timeZone: "America/Bogota", year: "numeric", month: "2-digit",
                day: "2-digit", hour: "2-digit", minute: "2-digit"
            });
        } catch (e) { return d.toISOString(); }
    }

    /* Formato colombiano único: DD/MM/AAAA · hh:mm a. m./p. m.
       Se calcula con las partes en America/Bogota para no depender del
       formato regional del navegador (Edge/Safari/tablets devuelven así
       «12/28/2026 11:17 AM»). */
    function partesBogota(v) {
        var d = v instanceof Date ? v : new Date(txt(v));
        if (isNaN(d.getTime())) return null;
        var f;
        try {
            f = new Intl.DateTimeFormat("en-GB", {
                timeZone: "America/Bogota", year: "numeric", month: "2-digit",
                day: "2-digit", hour: "2-digit", minute: "2-digit", hour12: false
            }).formatToParts(d);
        } catch (e) {
            f = new Intl.DateTimeFormat("en-GB", {
                timeZone: "UTC", year: "numeric", month: "2-digit",
                day: "2-digit", hour: "2-digit", minute: "2-digit", hour12: false
            }).formatToParts(d);
        }
        var o = {};
        (f || []).forEach(function (p) { o[p.type] = p.value; });
        var hh = Number(o.hour);
        if (o.hour === "24") hh = 0;
        return {
            dd: o.day, mm: o.month, aa: o.year,
            hh: hh, mi: Number(o.minute)
        };
    }
    function textoColombia(v) {
        var p = partesBogota(v);
        if (!p) return "";
        var h12 = p.hh % 12; if (h12 === 0) h12 = 12;
        var suf = p.hh < 12 ? "a. m." : "p. m.";
        var mi = String(p.mi).padStart(2, "0");
        return p.dd + "/" + p.mm + "/" + p.aa + " · " + h12 + ":" + mi + " " + suf;
    }
    function textoColombiaDeInputLocal(valor) {
        var v = txt(valor);
        if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(v)) return "";
        /* El campo datetime-local ya está en hora de Colombia (no lleva zona):
           se arma la fecha con sus partes para no reinterpretarla. */
        var a = v.slice(0, 4), m = v.slice(5, 7), d = v.slice(8, 10);
        var hh = Number(v.slice(11, 13)), mi = v.slice(14, 16);
        var h12 = hh % 12; if (h12 === 0) h12 = 12;
        return d + "/" + m + "/" + a + " · " + h12 + ":" + mi + " " + (hh < 12 ? "a. m." : "p. m.");
    }

    /* ---------- Iconos industriales de las seis categorías ----------
       SVG propios, mismo estilo gráfico: trazo firme y un relleno a dos
       tonalidades (`.rm-ico-f` = tono claro de la categoría,
        `.rm-ico-l` = acento). Heredan el color del contenedor para que la
       tarjeta pase de azul corporativo a verde turquesa al seleccionarse. */
    function svgIco(inner) {
        return '<svg viewBox="0 0 64 56" fill="none" stroke="currentColor" stroke-width="2"'
            + ' stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + inner + '</svg>';
    }
    var ICONOS = {
        /* Taller de bombas: nave industrial + bomba hidráulica centrífuga */
        "taller-bombas": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".16" stroke="none" '
            + 'd="M6 20 32 7l26 13H6Z"/>'
            + '<path d="M9 21v27h46V21M26 48V34h12v14"/>'
            + '<path class="rm-ico-f" fill="currentColor" fill-opacity=".2" stroke="none" '
            + 'd="M14 44V28h13v16H14Z"/>'
            + '<circle cx="44" cy="36" r="9"/><circle cx="44" cy="36" r="3.4"/>'
            + '<path d="M44 27v-5h8v8M14 27v-4h13v4"/>'
        ),
        /* Taller de reconstrucción: martillo y llave cruzados */
        "taller-recon": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".18" stroke="none" '
            + 'd="M8 12 20 24 16 28 4 16Z"/>'
            + '<path d="M14 4l12 12-6 6L8 10Z"/>'
            + '<path d="M26 16l10 10M46 40l10 10-6 6-10-10"/>'
            + '<path d="M40 34l12 12-6 6-12-12Z"/>'
            + '<path d="M6 40l12-12 6 6-12 12Z"/>'
            + '<circle class="rm-ico-f" fill="currentColor" fill-opacity=".22" cx="44" cy="44" r="7"/>'
        ),
        /* Patio de preservación: equipo protegido con escudo */
        "patio": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".16" stroke="none" '
            + 'd="M32 5 12 12v14c0 11 8 18 20 22 12-4 20-11 20-22V12L32 5Z"/>'
            + '<path d="M32 5 12 12v14c0 11 8 18 20 22 12-4 20-11 20-22V12L32 5Z"/>'
            + '<path d="M23 27l7 8 13-15"/>'
        ),
        /* Estación de bombeo: bomba hidráulica con tubería y manómetro */
        "estacion": svgIco(
            '<path class="rm-ico-f" fill="currentColor" fill-opacity=".18" stroke="none" '
            + 'd="M6 45h44v5H6z"/>'
            + '<circle class="rm-ico-f" fill="currentColor" fill-opacity=".22" cx="29" cy="29" r="15"/>'
            + '<circle cx="29" cy="29" r="15"/><circle cx="29" cy="29" r="4.5"/>'
            + '<path d="M29 14V7h20v12h9M14 29H7v16h7"/>'
            + '<path d="M49 13l7 6-7 6"/>'
        ),
        /* Mina: camión minero de acarreo */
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
        /* Bodega: almacén industrial con cajas apiladas */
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
            ui.permiso = { disponible: false, puede: false, motivo: "Sin capa de permisos." };
            return Promise.resolve(ui.permiso);
        }
        return api.getPermisosBombeo().then(function (p) {
            var puede = !!(p && p.disponible && !p.soloVista
                && p.puedeGestionarMontajeYDesmontaje === true
                && p.escrituraGlobal !== false);
            ui.permiso = {
                disponible: !!(p && p.disponible),
                puede: puede,
                rol: (p && p.rol) || "",
                motivo: (p && p.error) || ""
            };
            try { ui.usuario = (p && p.usuario && p.usuario.Title) || ""; } catch (e) { /* noop */ }
            return ui.permiso;
        }).catch(function () {
            ui.permiso = { disponible: false, puede: false, motivo: "No se pudo leer el rol." };
            return ui.permiso;
        });
    }

    function comprobarEsquema() {
        var L = ((root.CONFIG || {}).sharePoint || {}).lists || {};
        var lista = L.movimientosBombas || "BomMovimientosBombas";
        var listaAsig = L.asignacionesBombas || "BomAsignacionesBombas";
        if (!api || !api.getListItemsResiliente) return Promise.resolve(false);
        return Promise.all([
            api.getListItemsResiliente(lista, ["Id", "Title", "ClaveIdempotencia", "FechaRegistro"])
                .then(function () { return true; }).catch(function () { return false; }),
            api.getListItemsResiliente(listaAsig, ["Id", "Title", "Bomba", "PosicionClave"])
                .then(function () { return true; }).catch(function () { return false; })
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
        var sinPermiso = !ui.permiso || !ui.permiso.puede;
        if (sinPermiso) {
            el.hidden = false;
            el.textContent = "Tu rol no tiene el permiso para gestionar movimientos "
                + "(PuedeGestionarMontajeYDesmontaje). El formulario queda en modo consulta.";
        } else if (!ui.hayEsquema) {
            el.hidden = false;
            el.textContent = "El esquema de SharePoint todavía no permite registrar movimientos. "
                + "El formulario está listo; el guardado queda deshabilitado.";
        } else {
            el.hidden = true;
        }
    }

    function tipoActivo(m) {
        var t = txt(m && m.tipoMotor);
        if (!t) return "Tipo de activo sin dato";
        var u = t.toUpperCase();
        if (u.indexOf("ELECTROSUMERGIBLE") !== -1) return "Bomba electrosumergible";
        if (u.indexOf("DIESEL") !== -1 || u.indexOf("DIÉSEL") !== -1) return "Bomba diésel";
        if (u.indexOf("ELECTRIC") !== -1 || u.indexOf("ELÉCTRIC") !== -1) return "Bomba eléctrica";
        return t;
    }

    /* ---------- Pasos ---------- */
    function marcarPaso(n) {
        $$(".rm-paso").forEach(function (li, i) {
            if (i < n) { li.className = "rm-paso is-done"; }
            else if (i === n) { li.className = "rm-paso is-now"; }
            else { li.className = "rm-paso"; }
        });
    }

    /* ---------- Avisos del buscador ---------- */
    function msgBuscar(tipo, texto) {
        var el = $("#rm-buscar-msg");
        if (!el) return;
        if (!texto) { el.hidden = true; el.textContent = ""; return; }
        el.hidden = false;
        el.className = "rm-msg is-" + (tipo || "info");
        el.textContent = texto;
    }

    /* ---------- Tarjetas de las seis categorías ---------- */
    function renderTipos() {
        var cont = $("#rm-tipos");
        if (!cont || !U) return;
        cont.innerHTML = (U.CATEGORIAS || []).map(function (c) {
            return "<button type='button' class='rm-tipo' data-cat-id='" + esc(c.id) + "'"
                + " aria-pressed='false' aria-disabled='true'>"
                + "<span class='rm-tipo-marca' aria-hidden='true'>"
                + "<svg viewBox='0 0 24 24' fill='none' stroke='currentColor' stroke-width='3'"
                + " stroke-linecap='round' stroke-linejoin='round'><path d='M5 12.5 10 17.5 19 7'/></svg>"
                + "</span>"
                + "<span class='rm-tipo-ico' aria-hidden='true'>" + (ICONOS[c.id] || "") + "</span>"
                + "<span class='rm-tipo-nom'>" + esc(c.etiqueta) + "</span>"
                + "</button>";
        }).join("");
    }

    function habilitarTipos(on) {
        $$("#rm-tipos .rm-tipo").forEach(function (b) {
            b.setAttribute("aria-disabled", on ? "false" : "true");
            b.tabIndex = on ? 0 : -1;
        });
    }

    /* ---------- Instrucción contextual única ----------
       Antes había tres mensajes simultáneos y un aviso amarillo al entrar.
       Ahora hay UNA sola guía bajo «Tipo de ubicación» y el aviso solo
       aparece ante inconsistencias o acciones que requieren atención. */
    function guia(texto) {
        var el = $("#rm-guia");
        if (!el) return;
        el.textContent = texto || "";
        el.hidden = !texto;
    }

    function categoriaActual() {
        return (U.CATEGORIAS || []).filter(function (c) { return c.id === ui.categoria; })[0] || null;
    }

    /* ---------- Catálogos por categoría ---------- */
    function opcionesSelect(sel, lista, vacio) {
        if (!sel) return;
        var html = "<option value=''>" + esc(vacio || "Selecciona…") + "</option>";
        (lista || []).forEach(function (o) {
            html += "<option value='" + esc(o) + "'>" + esc(o) + "</option>";
        });
        sel.innerHTML = html;
    }

    function catalogoDe(catId) {
        var cat = (ui.catalogos && ui.catalogos.catalogos) || {};
        return cat[catId] || [];
    }

    function mostrarSinCatalogo(catId, msg) {
        var cont = $("#rm-sinCat");
        if (!cont) return;
        if (!msg) { cont.hidden = true; cont.textContent = ""; return; }
        cont.hidden = false;
        cont.textContent = msg;
        if (catId) {
            var sm = $("#rm-sin-" + catId);
            if (sm) sm.hidden = true;
        }
    }

    /* Muestra sólo los campos de la categoría elegida y los rellena. */
    function pintarCampos() {
        var catId = ui.categoria;
        $$("#rm-fields .rm-field").forEach(function (lbl) {
            var c = lbl.getAttribute("data-cat");
            lbl.hidden = !c || c !== catId;
        });
        if (!catId) { mostrarSinCatalogo("", ""); return; }

        if (catId === "estacion") {
            var rows = catalogoDe("estacion");
            if (!rows.length) {
                mostrarSinCatalogo("estacion", "Sin ubicaciones configuradas para Estación de bombeo.");
                return;
            }
            mostrarSinCatalogo("", "");
            llenarEstacion(rows, true);
            return;
        }

        var lista = catalogoDe(catId);
        if (catId === "mina") {
            var tajos = (ui.catalogos && ui.catalogos.catalogos && ui.catalogos.catalogos.mina) || [];
            var refs = (ui.catalogos && ui.catalogos.catalogos && ui.catalogos.catalogos.minaRef) || [];
            opcionesSelect($("#rm-mina-zona"), tajos, "Selecciona zona o tajo…");
            opcionesSelect($("#rm-mina-ref"), refs, "Selecciona punto de referencia…");
            if (!tajos.length) {
                mostrarSinCatalogo("mina", "Sin ubicaciones configuradas para Mina.");
                return;
            }
            if (!refs.length) {
                mostrarSinCatalogo("mina", "Sin ubicaciones configuradas para Mina: "
                    + "faltan puntos de referencia en el inventario maestro.");
                return;
            }
            mostrarSinCatalogo("", "");
            return;
        }

        var sel = $("#rm-inst-" + catId);
        if (!lista.length) {
            mostrarSinCatalogo(catId, "Sin ubicaciones configuradas para esta categoría.");
            opcionesSelect(sel, [], "Sin ubicaciones configuradas");
            if (sel) sel.disabled = true;
            return;
        }
        mostrarSinCatalogo("", "");
        if (sel) sel.disabled = false;
        opcionesSelect(sel, lista, "Selecciona…");
    }

    /* Cascada Tajo → Línea → Nivel → Posición/Estación sobre BomEstaciones. */
    function llenarEstacion(rows, reiniciar) {
        var sTajo = $("#rm-tajo"), sLinea = $("#rm-linea"),
            sNivel = $("#rm-nivel"), sPos = $("#rm-posicion");
        if (!sTajo || !sLinea || !sNivel || !sPos) return;

        if (reiniciar) {
            opcionesSelect(sTajo, unicos(rows.map(function (p) { return p.tajo; })), "Selecciona tajo…");
            sLinea.innerHTML = "<option value=''>Selecciona tajo primero</option>";
            sNivel.innerHTML = "<option value=''>Selecciona línea primero</option>";
            sPos.innerHTML = "<option value=''>Selecciona nivel primero</option>";
            return;
        }

        var tajo = txt(sTajo.value);
        if (!tajo) {
            sLinea.innerHTML = "<option value=''>Selecciona tajo primero</option>";
            sNivel.innerHTML = "<option value=''>Selecciona línea primero</option>";
            sPos.innerHTML = "<option value=''>Selecciona nivel primero</option>";
            return;
        }
        var porTajo = rows.filter(function (p) { return txt(p.tajo) === tajo; });
        opcionesSelect(sLinea, unicos(porTajo.map(function (p) { return p.lineaId; })),
            "Selecciona línea…");
        sNivel.innerHTML = "<option value=''>Selecciona línea primero</option>";
        sPos.innerHTML = "<option value=''>Selecciona nivel primero</option>";
    }

    function llenarNiveles(rows, reiniciar) {
        var sTajo = $("#rm-tajo"), sLinea = $("#rm-linea"),
            sNivel = $("#rm-nivel"), sPos = $("#rm-posicion");
        if (!sTajo || !sLinea || !sNivel || !sPos) return;
        if (reiniciar) { sNivel.innerHTML = "<option value=''>Selecciona línea primero</option>"; return; }
        var tajo = txt(sTajo.value), linea = txt(sLinea.value);
        if (!tajo || !linea) {
            sNivel.innerHTML = "<option value=''>Selecciona línea primero</option>";
            sPos.innerHTML = "<option value=''>Selecciona nivel primero</option>";
            return;
        }
        var porLinea = rows.filter(function (p) {
            return txt(p.tajo) === tajo && txt(p.lineaId) === linea;
        });
        var nivs = unicos(porLinea.map(function (p) { return p.nivel; }));
        var haySinNivel = porLinea.some(function (p) { return !txt(p.nivel); });
        var html = "<option value=''>Selecciona nivel…</option>";
        nivs.forEach(function (n) { html += "<option value='" + esc(n) + "'>" + esc(n) + "</option>"; });
        if (haySinNivel) html += "<option value='__SN__'>(sin nivel registrado)</option>";
        sNivel.innerHTML = html;
        sPos.innerHTML = "<option value=''>Selecciona nivel primero</option>";
    }

    function llenarPosicionesDeCascada(rows) {
        var sTajo = $("#rm-tajo"), sLinea = $("#rm-linea"), sNivel = $("#rm-nivel"),
            sPos = $("#rm-posicion"), sm = $("#rm-pos-sin");
        if (!sTajo || !sLinea || !sNivel || !sPos) return;
        var niv = txt(sNivel.value);
        if (!niv) {
            sPos.innerHTML = "<option value=''>Selecciona nivel primero</option>";
            if (sm) sm.hidden = true;
            return;
        }
        var tajo = txt(sTajo.value), linea = txt(sLinea.value);
        var filtradas = rows.filter(function (p) {
            if (txt(p.tajo) !== tajo || txt(p.lineaId) !== linea) return false;
            return niv === "__SN__" ? !txt(p.nivel) : txt(p.nivel) === niv;
        });
        if (!filtradas.length) {
            sPos.innerHTML = "<option value=''>Sin posiciones para este nivel</option>";
            if (sm) {
                sm.hidden = false;
                sm.textContent = "Sin ubicaciones configuradas para esta línea y nivel.";
            }
            return;
        }
        if (sm) sm.hidden = true;
        var html = "<option value=''>Selecciona posición o estación…</option>";
        filtradas.forEach(function (p, i) {
            var etiqueta = p.clavePosicion
                ? p.clavePosicion + (p.estacionBombeo ? " · " + p.estacionBombeo : "")
                    + (p.nombre ? " · " + p.nombre : "")
                : (p.nombre || p.clavePosicion || "Posición " + (i + 1));
            html += "<option value='" + esc(p.clavePosicion || ("N-" + i)) + "'"
                + " data-clave='" + esc(p.clavePosicion) + "'"
                + " data-eb='" + esc(p.estacionBombeo) + "'"
                + " data-nombre='" + esc(p.nombre) + "'"
                + " data-tajo='" + esc(p.tajo) + "'"
                + " data-linea='" + esc(p.lineaId) + "'"
                + " data-nivel='" + esc(p.nivel) + "'"
                + ">" + esc(etiqueta) + "</option>";
        });
        sPos.innerHTML = html;
        if (filtradas.length === 1) sPos.selectedIndex = 1;
    }

    /* ---------- Lectura del destino y validación ---------- */
    function leerDestino() {
        var cat = ui.categoria;
        if (!cat) return { ok: false, error: "Selecciona el tipo de ubicación.", campo: "categoria" };
        var d = {};
        if (cat === "estacion") {
            var sPos = $("#rm-posicion");
            var opt = sPos && sPos.selectedOptions && sPos.selectedOptions[0];
            if (!opt || !txt(opt.value)) {
                return { ok: false, error: "Falta la posición o estación.", campo: "clavePosicion" };
            }
            d.tajo = txt(opt.getAttribute("data-tajo"));
            d.linea = txt(opt.getAttribute("data-linea"));
            d.nivel = txt(opt.getAttribute("data-nivel"));
            d.clavePosicion = txt(opt.getAttribute("data-clave"));
            d.estacionBombeo = txt(opt.getAttribute("data-eb"));
            d.estacionNombre = txt(opt.getAttribute("data-nombre"));
            d.permitirSinNivel = !d.nivel;
        } else if (cat === "mina") {
            d.tajo = txt($("#rm-mina-zona").value);
            d.detalle = txt($("#rm-mina-ref").value);
        } else if (cat === "bodega") {
            var bod = txt($("#rm-inst-bodega").value);
            var inte = txt($("#rm-bodega-int").value);
            d.detalle = bod && inte ? (bod + " · " + inte) : (bod || inte);
        } else {
            var sel = $("#rm-inst-" + cat);
            d.detalle = sel ? txt(sel.value) : "";
        }
        return U.construirDestino(cat, d);
    }

    function isoFecha() { return valorInputAISO($("#rm-fecha") ? $("#rm-fecha").value : ""); }

    /* ---------- Resumen en vivo ---------- */
    function textoOrigen() {
        if (!ui.equipo) return "Por consultar";
        if (!ui.equipo.tieneUbicacion) return "Sin ubicación registrada";
        var o = ui.origen;
        return (o && (o.texto || o.detalle)) || "Sin ubicación registrada";
    }

    function pintarResumen(v, iso) {
        var eq = ui.equipo;
        var cod = $("#rm-res-cod"), tip = $("#rm-res-tipo"), des = $("#rm-res-desc");
        if (cod) cod.textContent = eq ? eq.maestro.bomba : "Sin equipo";
        if (tip) tip.textContent = eq ? tipoActivo(eq.maestro) : "Busca un código o nombre";
        if (des) {
            var d = eq ? descripcionEquipo(eq.maestro) : "";
            des.hidden = !d;
            des.textContent = d;
        }

        var chip = $("#rm-res-op"), chipTxt = $("#rm-res-op-txt");
        if (chip) {
            if (!eq) { chip.hidden = true; }
            else {
                chip.hidden = false;
                var inicial = !eq.tieneUbicacion;
                chip.className = "rm-chip " + (inicial ? "is-inicial" : "is-traslado");
                if (chipTxt) chipTxt.textContent = inicial ? "Asignación inicial" : "Traslado";
                var svg = chip.querySelector("svg");
                if (svg) svg.innerHTML = inicial
                    ? '<path d="M12 5v14M5 12h14"/>'
                    : '<path d="M4 12h14m-5-6 6 6-6 6"/>';
            }
        }

        var or = $("#rm-res-origen"), orSub = $("#rm-res-origen-sub");
        if (or) or.textContent = textoOrigen();
        if (orSub) {
            orSub.textContent = !eq ? "" : (eq.tieneUbicacion
                ? "Ubicación vigente en SharePoint"
                : "Sin ubicación registrada");
        }

        var de = $("#rm-res-destino"), deSub = $("#rm-res-destino-sub");
        var cat = categoriaActual();
        if (v && v.ok) {
            if (de) de.textContent = v.ubicacion.texto;
            if (deSub) deSub.textContent = cat ? cat.etiqueta : "";
        } else {
            if (de) de.textContent = "Por seleccionar";
            if (deSub) deSub.textContent = cat ? cat.etiqueta : "";
        }

        var fe = $("#rm-res-fecha");
        if (fe) {
            var tc = iso ? textoColombia(iso) : "";
            fe.textContent = tc || "Sin fecha";
        }
        var re = $("#rm-res-responsable");
        if (re) re.textContent = ui.usuario || "Usuario de la sesión";

        var ft = $("#rm-fecha-txt");
        if (ft) {
            var tlocal = textoColombiaDeInputLocal(($("#rm-fecha") || {}).value || "");
            ft.value = tlocal || "";
            ft.placeholder = "DD/MM/AAAA · hh:mm a. m.";
        }
    }

    /* Descripción legible del equipo: modelo, tipo de motor y referencia
       que ya existen en el inventario maestro (no se inventa nada). */
    function descripcionEquipo(m) {
        if (!m) return "";
        var partes = [];
        if (txt(m.modelo) && txt(m.modelo) !== "-") partes.push("Modelo " + txt(m.modelo));
        if (txt(m.descripcion)) partes.push(txt(m.descripcion));
        if (txt(m.motor)) partes.push("Motor " + txt(m.motor));
        if (txt(m.flota)) partes.push(txt(m.flota));
        return partes.join(" · ");
    }

    /* No permitir una ASIGNACIÓN INICIAL cuando:
       · ya existe una asignación vigente (el equipo tiene ubicación), o
       · hay una inconsistencia pendiente (la estación lo reporta instalado
         pero el inventario maestro dice otra cosa) que debe resolverse antes.
       Devuelve el texto del bloqueo o "" si no aplica. */
    function bloqueoAsignacionInicial() {
        var eq = ui.equipo;
        if (!eq) return "";
        if (eq.inconsistencia) {
            return "Este equipo tiene datos en conflicto (estación instalada vs. "
                + "inventario maestro). Corrige la inconsistencia antes de registrar "
                + "el movimiento.";
        }
        if (eq.estacionVigente) {
            return "Este equipo figura instalado en la estación "
                + (eq.estacionVigente.nombre || eq.estacionVigente.tajo || "")
                + ". No corresponde una asignación inicial; usa el flujo de "
                + "montaje/desmontaje o traslada a un destino distinto.";
        }
        return "";
    }

    /* Recalcula el resumen, el aviso y el estado del botón Revisar.
       El aviso amarillo SOLO aparece ante una inconsistencia real o una
       acción que requiera atención; la orientación es la guía contextual. */
    function refrescar() {
        var v = leerDestino();
        var iso = isoFecha();
        pintarResumen(v, iso);

        /* Guía contextual única */
        if (!ui.equipo) guia("Busca un equipo por código o nombre.");
        else if (!ui.categoria) guia("Elige dónde queda el equipo.");
        else if (!v.ok && ui.categoria) guia("Completa el destino del equipo.");
        else guia("");

        var motivo = "";
        var tipo = "error";
        if (!ui.equipo || !ui.categoria) { motivo = ""; }
        else if (!v.ok) { motivo = v.error; }
        else if (!iso) { motivo = "La fecha u hora del movimiento no es válida."; }
        else if (ui.equipo.tieneUbicacion && U.ubicacionIgual(ui.origen, v.ubicacion)) {
            motivo = "El equipo ya está en esa ubicación. Elige un destino distinto.";
        } else if (bloqueoAsignacionInicial()) {
            motivo = bloqueoAsignacionInicial();
        } else if (!guardadoHabilitado()) {
            motivo = (!ui.permiso || !ui.permiso.puede)
                ? "Tu rol no permite registrar movimientos."
                : "El esquema de SharePoint todavía no permite registrar movimientos.";
        }

        var av = $("#rm-aviso");
        if (av) {
            if (motivo) { av.hidden = false; av.className = "rm-aviso is-" + tipo; av.textContent = motivo; }
            else { av.hidden = true; av.textContent = ""; }
        }
        var btn = $("#rm-revisar");
        if (btn) btn.disabled = !(ui.equipo && ui.categoria && v.ok && iso && !motivo);
        marcarPaso(!ui.equipo ? 0 : (!ui.categoria || !v.ok ? 1 : 2));
    }

    /* ---------- Búsqueda ---------- */
    var buscando = false;
    function buscar() {
        var q = txt(($("#rm-buscar-txt") || {}).value || "");
        if (buscando) return;
        var res = $("#rm-resultados");
        if (!q) {
            msgBuscar("info", "Escribe un código o nombre para buscar.");
            if (res) { res.hidden = true; res.innerHTML = ""; }
            return;
        }
        buscando = true;
        msgBuscar("info", "Buscando en el inventario maestro…");
        if (res) { res.hidden = true; res.innerHTML = ""; }
        U.buscarEquipos(q, 20).then(function (lista) {
            buscando = false;
            if (!lista.length) {
                msgBuscar("error", "Sin coincidencias para «" + q + "». Verifica el código o el nombre.");
                return;
            }
            msgBuscar("", "");
            if (!res) return;
            res.hidden = false;
            res.innerHTML = "<p class='rm-resultados-tit'>" + lista.length + " resultado(s)</p>"
                + lista.map(function (e) {
                    return "<button type='button' class='rm-hit' data-bomba='" + esc(e.bomba) + "'>"
                        + "<span class='rm-hit-cod'>" + esc(e.bomba) + "</span>"
                        + "<span class='rm-hit-tipo'>" + esc(tipoActivo(e)) + "</span>"
                        + "<span class='rm-hit-ubic'>"
                        + (e.tieneUbicacion ? esc(e.ubicacionResumen) : "Sin ubicación registrada")
                        + "</span></button>";
                }).join("");
        }).catch(function (err) {
            buscando = false;
            msgBuscar("error", "No se pudo consultar el inventario: "
                + ((err && err.message) || err) + ". Reintenta.");
        });
    }

    /* ---------- Selección de equipo ---------- */
    function limpiarSeleccion() {
        ui.equipo = null; ui.origen = null; ui.categoria = "";
        ui.resumen = null; ui.claveIdempotencia = "";
    }

    function pintarFicha() {
        var box = $("#rm-eq-ficha");
        if (!box) return;
        if (!ui.equipo) { box.hidden = true; return; }
        var m = ui.equipo.maestro || {};
        box.hidden = false;
        var c = $("[data-rm-eq-cod]", box), t = $("[data-rm-eq-tipo]", box), u = $("[data-rm-eq-ubic]", box);
        if (c) c.textContent = m.bomba || "—";
        if (t) t.textContent = " · " + tipoActivo(m);
        if (u) {
            u.textContent = ui.equipo.tieneUbicacion
                ? "Ubicación actual: " + textoOrigen()
                    + (ui.equipo.origenUbicacion
                        ? " (" + ui.equipo.origenUbicacion + ")" : "")
                : "Sin ubicación registrada · asignación inicial";
        }
    }

    function seleccionarEquipo(codigo) {
        return U.resolverEquipo(codigo).then(function (eq) {
            if (!eq) {
                msgBuscar("error", "No se encontró el equipo " + codigo + " en el inventario maestro.");
                return;
            }
            ui.equipo = eq;
            ui.origen = eq.ubicacionActual || null;
            ui.categoria = "";
            ui.resumen = null;
            ui.claveIdempotencia = "";

            var caja = $("#rm-buscar-caja"), res = $("#rm-resultados"), cam = $("#rm-cambiar");
            if (caja) caja.hidden = true;
            if (res) { res.hidden = true; res.innerHTML = ""; }
            if (cam) cam.hidden = false;
            msgBuscar("", "");

            $$("#rm-tipos .rm-tipo").forEach(function (b) { b.setAttribute("aria-pressed", "false"); });
            pintarFicha();
            /* Los tipos son seleccionables siempre; la validación de
               asignación inicial se hace en refrescar()/abrirRevision(). */
            habilitarTipos(true);
            pintarCampos();
            pintarHistorial(eq.maestro.bomba);
            pintarUltimo(eq);
            refrescar();
        }).catch(function (err) {
            msgBuscar("error", "No se pudo consultar la ubicación del equipo: "
                + ((err && err.message) || err) + ". Reintenta.");
        });
    }

    function cambiarEquipo() {
        limpiarSeleccion();
        var caja = $("#rm-buscar-caja"), cam = $("#rm-cambiar"), inp = $("#rm-buscar-txt");
        if (caja) caja.hidden = false;
        if (cam) cam.hidden = true;
        $$("#rm-tipos .rm-tipo").forEach(function (b) { b.setAttribute("aria-pressed", "false"); });
        habilitarTipos(false);
        pintarFicha();
        pintarCampos();
        pintarUltimo(null);
        var hist = $("#rm-historial"); if (hist) hist.hidden = true;
        refrescar();
        if (inp) { inp.value = ""; try { inp.focus(); } catch (e) { /* noop */ } }
    }

    /* Reabre la vista tras confirmar: se limpia el destino y se refresca el
       equipo con su nueva ubicación leída de SharePoint. */
    function reiniciarTras() {
        ui.categoria = "";
        ui.resumen = null;
        ui.claveIdempotencia = "";
        $$("#rm-tipos .rm-tipo").forEach(function (b) { b.setAttribute("aria-pressed", "false"); });
        pintarCampos();
        var obs = $("#rm-obs"); if (obs) obs.value = "";
        refrescar();
    }

    function seleccionarCategoria(catId) {
        if (!ui.equipo) return;
        ui.categoria = catId;
        ui.claveIdempotencia = "";
        ui.resumen = null;
        $$("#rm-tipos .rm-tipo").forEach(function (b) {
            b.setAttribute("aria-pressed", b.getAttribute("data-cat-id") === catId ? "true" : "false");
        });
        /* Al cambiar de categoría se limpian las selecciones dependientes. */
        $$("#rm-fields select").forEach(function (s) { if (s.options.length) s.value = ""; });
        var bi = $("#rm-bodega-int"); if (bi) bi.value = "";
        pintarCampos();
        refrescar();
    }

    /* ---------- Último movimiento e historial ---------- */
    function pintarUltimo(eq) {
        var box = $("#rm-ultimo"), txtEl = $("#rm-ultimo-txt"), btn = $("#rm-ver-hist");
        if (!box) return;
        var m = eq && eq.maestro;
        var fecha = m && m.fechaMovimiento;
        var accion = m && m.ultimaAccion;
        if (!fecha) { box.hidden = true; return; }
        box.hidden = false;
        var nominal = "";
        if (accion === "C") nominal = "Instalación";
        else if (accion === "D") nominal = "Retiro";
        if (txtEl) {
            txtEl.textContent = "Último movimiento" + (nominal ? " (" + nominal + ")" : "")
                + ": " + textoColombia(fecha);
        }
        if (btn) {
            var hay = !!(eq && eq.maestro && eq.maestro.bomba);
            btn.hidden = !hay;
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
        }).catch(function () { sec.hidden = true; /* el historial queda oculto */ });
    }

    /* ---------- Revisión (paso 3) ---------- */
    function abrirRevision() {
        var v = leerDestino();
        var iso = isoFecha();
        if (!ui.equipo || !v.ok || !iso) { refrescar(); return false; }
        if (ui.equipo.tieneUbicacion && U.ubicacionIgual(ui.origen, v.ubicacion)) { refrescar(); return false; }
        if (bloqueoAsignacionInicial()) { refrescar(); return false; }
        if (!guardadoHabilitado()) { refrescar(); return false; }

        ui.resumen = { ubicacion: v.ubicacion, iso: iso };
        if (!ui.claveIdempotencia) {
            ui.claveIdempotencia = U.claveIdempotencia(ui.equipo.maestro.bomba, v.ubicacion, iso);
        }
        var esInicial = !ui.equipo.tieneUbicacion;
        var dlg = $("#rm-dlg");
        var tit = $("#rm-dlg-tit"), sub = $("#rm-dlg-sub"), ruta = $("#rm-dlg-route"),
            obs = $("#rm-dlg-obs"), msg = $("#rm-dlg-msg"), btn = $("#rm-dlg-confirmar");
        if (tit) tit.textContent = esInicial ? "Registrar asignación inicial" : "Registrar traslado";
        if (sub) sub.textContent = ui.equipo.maestro.bomba + " · " + tipoActivo(ui.equipo.maestro)
            + " · " + textoColombia(iso);
        if (ruta) {
            ruta.innerHTML = "<div style='font-size:13px;color:#52697e'>Origen</div>"
                + "<div style='font-weight:650;margin-bottom:10px'>" + esc(textoOrigen()) + "</div>"
                + "<div style='font-size:13px;color:#52697e'>Destino</div>"
                + "<div style='font-weight:650;color:#007970'>" + esc(v.ubicacion.texto) + "</div>";
        }
        var o = txt(($("#rm-obs") || {}).value || "");
        if (obs) {
            if (o) { obs.hidden = false; obs.textContent = "Observaciones: " + o; }
            else { obs.hidden = true; obs.textContent = ""; }
        }
        if (msg) { msg.hidden = true; msg.textContent = ""; }
        if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
        marcarPaso(2);
        if (dlg && dlg.showModal) { try { dlg.showModal(); } catch (e) { dlg.setAttribute("open", ""); } }
        return true;
    }

    function cerrarRevision() {
        var dlg = $("#rm-dlg");
        if (!dlg) return;
        if (dlg.close) { try { dlg.close(); } catch (e) { dlg.removeAttribute("open"); } }
        else dlg.removeAttribute("open");
        marcarPaso(2);
    }

    function msgDialogo(texto) {
        var el = $("#rm-dlg-msg");
        if (!el) return;
        if (!texto) { el.hidden = true; el.textContent = ""; return; }
        el.hidden = false;
        el.textContent = texto;
    }

    function confirmar() {
        if (ui.guardando) return;
        if (!guardadoHabilitado()) return;
        if (!ui.resumen) return;
        ui.guardando = true;
        var btn = $("#rm-dlg-confirmar");
        if (btn) { btn.disabled = true; btn.setAttribute("aria-busy", "true"); }
        msgDialogo("");

        var b = ui.resumen.ubicacion;
        var entrada = {
            bomba: ui.equipo.maestro.bomba,
            ubicacion: b,
            fechaHora: ui.resumen.iso,
            usuario: ui.usuario || "Usuario de la sesión",
            observaciones: txt(($("#rm-obs") || {}).value || ""),
            claveIdempotencia: ui.claveIdempotencia,
            antes: ui.equipo.asignacion || null,
            origenPosicionClave: (ui.equipo.asignacion && ui.equipo.asignacion.posicionClave) || ""
        };

        U.guardarMovimiento(entrada).then(function (r) {
            ui.guardando = false;
            if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
            if (!r || !r.ok) {
                msgDialogo((r && r.error) || "No se pudo guardar el movimiento. No se registró nada.");
                return;
            }
            if (r.repetido) {
                msgDialogo("");
                cerrarRevision();
                msgBuscar("ok", "Este movimiento ya estaba registrado; no se duplicó.");
                return;
            }
            msgDialogo("");
            cerrarRevision();
            U.invalidar();
            var codigo = ui.equipo.maestro.bomba;
            return seleccionarEquipo(codigo).then(function () {
                reiniciarTras();
                msgBuscar("ok", "Movimiento confirmado y verificado por relectura.");
            });
        }).catch(function (err) {
            ui.guardando = false;
            if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
            msgDialogo("Error al guardar: " + ((err && err.message) || err));
        });
    }

    /* ---------- Arranque ---------- */
    function init() {
        U = root.UbicacionFisica;
        api = root.SPApi;
        if (!U || !api) {
            msgBuscar("error", "No se cargó la capa de datos. Recarga la página.");
            return;
        }

        var fecha = $("#rm-fecha");
        if (fecha) fecha.value = ahoraBogotaLocalInput();

        renderTipos();
        habilitarTipos(false);
        marcarPaso(0);

        /* Permisos + esquema + catálogos reales */
        Promise.resolve()
            .then(function () { return resolverPermiso(); })
            .then(function () { return comprobarEsquema(); })
            .then(function () { pintarBloqueo(); })
            .then(function () { return U.getCatalogos(); })
            .then(function (c) {
                ui.catalogos = c;
                refrescar();
            })
            .catch(function (err) {
                msgBuscar("error", "No se pudieron leer los catálogos de SharePoint: "
                    + ((err && err.message) || err) + ". Reintenta.");
                refrescar();
            });

        /* Buscador */
        var btnBuscar = $("#rm-buscar-btn");
        if (btnBuscar) btnBuscar.addEventListener("click", buscar);
        var inp = $("#rm-buscar-txt");
        if (inp) {
            inp.addEventListener("keydown", function (ev) {
                if (ev.key === "Enter") { ev.preventDefault(); buscar(); }
            });
        }
        var res = $("#rm-resultados");
        if (res) {
            res.addEventListener("click", function (ev) {
                var b = ev.target.closest("[data-bomba]");
                if (!b) return;
                seleccionarEquipo(b.getAttribute("data-bomba"));
            });
        }
        var cam = $("#rm-cambiar");
        if (cam) cam.addEventListener("click", cambiarEquipo);

        /* Tarjetas de categoría */
        var tipos = $("#rm-tipos");
        if (tipos) {
            tipos.addEventListener("click", function (ev) {
                var b = ev.target.closest(".rm-tipo");
                if (!b) return;
                if (b.getAttribute("aria-disabled") === "true") return;
                seleccionarCategoria(b.getAttribute("data-cat-id"));
            });
        }

        /* Cascada de estación */
        var sTajo = $("#rm-tajo");
        if (sTajo) sTajo.addEventListener("change", function () {
            llenarEstacion(catalogoDe("estacion"), false); refrescar();
        });
        var sLinea = $("#rm-linea");
        if (sLinea) sLinea.addEventListener("change", function () {
            llenarNiveles(catalogoDe("estacion"), false);
            refrescar();
        });
        var sNivel = $("#rm-nivel");
        if (sNivel) sNivel.addEventListener("change", function () {
            llenarPosicionesDeCascada(catalogoDe("estacion"));
            refrescar();
        });
        var sPos = $("#rm-posicion");
        if (sPos) sPos.addEventListener("change", refrescar);

        /* Resto de campos */
        $$("#rm-fields select, #rm-fields input, #rm-memo").forEach(function (el) {
            if (el.id === "rm-tajo" || el.id === "rm-linea" || el.id === "rm-nivel" ||
                el.id === "rm-posicion" || el.id === "rm-responsable") return;
            el.addEventListener("change", refrescar);
        });
        var obs = $("#rm-obs");
        if (obs) obs.addEventListener("input", refrescar);
        if (fecha) { fecha.addEventListener("change", refrescar); fecha.addEventListener("input", refrescar); }

        var verHist = $("#rm-ver-hist");
        if (verHist) verHist.addEventListener("click", function () {
            var sec = $("#rm-historial");
            if (!sec) return;
            sec.hidden = !sec.hidden;
            if (!sec.hidden && sec.scrollIntoView) {
                try { sec.scrollIntoView({ behavior: "smooth", block: "nearest" }); }
                catch (e) { sec.scrollIntoView(); }
            }
        });

        /* Diálogo */
        var rev = $("#rm-revisar");
        if (rev) rev.addEventListener("click", function () { abrirRevision(); });
        var dEdit = $("#rm-dlg-editar");
        if (dEdit) dEdit.addEventListener("click", cerrarRevision);
        var dCanc = $("#rm-dlg-cancelar");
        if (dCanc) dCanc.addEventListener("click", function () {
            ui.resumen = null;
            ui.claveIdempotencia = "";
            cerrarRevision();
            marcarPaso(1);
        });
        var dCerr = $("#rm-dlg-cerrar");
        if (dCerr) dCerr.addEventListener("click", cerrarRevision);
        var dConf = $("#rm-dlg-confirmar");
        if (dConf) dConf.addEventListener("click", confirmar);
        var dlg = $("#rm-dlg");
        if (dlg) dlg.addEventListener("cancel", function () { marcarPaso(1); });
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", init);
    } else {
        init();
    }

    /* API mínima para pruebas locales. */
    root.ReportarMovimiento = {
        seleccionarEquipo: seleccionarEquipo,
        seleccionarCategoria: seleccionarCategoria,
        abrirRevision: abrirRevision,
        confirmar: confirmar,
        leerDestino: leerDestino,
        refrescar: refrescar,
        _ui: function () { return ui; }
    };
})(typeof window !== "undefined" ? window : globalThis);
