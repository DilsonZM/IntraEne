/* ============================================================================
   REPORTAR MOVIMIENTO — vista de ubicación física
   ----------------------------------------------------------------------------
   Página: pages/Reportar-Movimiento.aspx

   Flujo:
     1. Buscar el equipo (código o nombre) en BomActivos.
     2. Ver origen en solo lectura y elegir destino.
     3. Resumen, editar, cancelar o confirmar.

   Reglas
     · Un equipo SIN ubicación puede recibir una ASIGNACIÓN INICIAL.
     · Un equipo YA ubicado se TRASLADA.
     · Destino incompleto o idéntico al origen se rechaza.
     · El guardado se comprueba con relectura y se distingue pendiente de
       sincronizar / confirmado / error.
     · No cambia horas, estado operativo ni composición de la estación.
     · Si falta el esquema de SharePoint el guardado queda DESHABILITADO.

   Sin dependencias externas. Sin build. Una sola capa REST: SPApi.
   ============================================================================ */
(function (root) {
    "use strict";

    var U = null;            // UbicacionFisica
    var api = null;          // SPApi

    /* ---------- Estado de la vista ---------- */
    var ui = {
        equipo: null,        // { maestro, asignacion, tieneUbicacion }
        origen: null,        // ubicación vigente normalizada (o null)
        destinos: null,      // { posiciones, asignaciones, maestros }
        borrador: null,      // { tipo, tajo, linea, nivel, clavePosicion, destinoDetalle, fecha, obs }
        resumen: null,
        claveIdempotencia: "",
        guardando: false,
        permiso: null,       // { disponible, puede } del rol resolvido
        hayEsquema: false,
        usuario: ""
    };

    function $(sel, ctx) { return (ctx || document).querySelector(sel); }
    function $$(sel, ctx) { return Array.prototype.slice.call((ctx || document).querySelectorAll(sel)); }
    function txt(v) { return String(v == null ? "" : v).trim(); }
    function esc(v) {
        return String(v == null ? "" : v)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }

    /* ---------- Avisos ---------- */
    function mostrarErrorBuscar(msg) {
        var el = $("#rm-buscar-error");
        if (!el) return;
        el.hidden = !msg;
        if (msg) el.querySelector("span").textContent = msg;
    }

    /* ---------- Hora de Colombia (America/Bogota, UTC-5) ---------- */
    function ahoraBogotaLocalInput() {
        var d = new Date(Date.now() - 5 * 60 * 60 * 1000);
        var pad = function (n) { return String(n).padStart(2, "0"); };
        return d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate())
            + "T" + pad(d.getUTCHours()) + ":" + pad(d.getUTCMinutes());
    }
    function valorInputAISO(valor) {
        /* datetime-local no trae zona: se interpreta en hora de Colombia y se
           convierte a ISO real (Z) para SharePoint. */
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

    /* ---------- Permisos: se revalida el rol en el destino ---------- */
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

    /* ---------- Esquema: ¿se puede escribir de verdad? ---------- */
    function comprobarEsquema() {
        /* Se exige el permiso del rol Y que la lista de movimientos exista y
           acepte el tipo de movimiento. Sin esto, el guardado queda
           deshabilitado y el motivo visible: nunca se simula éxito. */
        var L = (root.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
        var lista = L.movimientosBombas || "BomMovimientosBombas";
        var listaAsig = L.asignacionesBombas || "BomAsignacionesBombas";
        var listo = !!(api && api.getListItemsResiliente);
        if (!listo) return Promise.resolve(false);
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

    function aplicarBloqueo() {
        var bloq = $("#rm-bloqueo");
        if (!bloq) return;
        var sinPermiso = !ui.permiso || !ui.permiso.puede;
        var sinEsquema = !ui.hayEsquema;
        if (sinPermiso || sinEsquema) {
            bloq.hidden = false;
            var t = $("[data-rm-bloqueo-txt]", bloq);
            if (t) {
                t.textContent = sinPermiso
                    ? "Tu rol no tiene el permiso para gestionar montajes/movimientos (PuedeGestionarMontajeYDesmontaje). El formulario está disponible en modo consulta."
                    : "El esquema de SharePoint todavía no permite registrar movimientos (falta la lista o sus columnas). El formulario está listo; el guardado queda deshabilitado hasta habilitar el soporte.";
            }
        } else {
            bloq.hidden = true;
        }
    }

    /* ---------- Render de ficha, origen, selectores ---------- */
    function pintarFicha() {
        var cont = $("#rm-ficha-eq");
        if (!cont || !ui.equipo) return;
        var m = ui.equipo.maestro || {};
        cont.innerHTML = ""
            + "<div class='rm-dato'><dt>Equipo</dt><dd class='is-fuerte'>" + esc(m.bomba || "—") + "</dd></div>"
            + "<div class='rm-dato'><dt>Tipo de activo</dt><dd>" + esc(etiquetaTipoActivo(m)) + "</dd></div>"
            + "<div class='rm-dato'><dt>Última ubicación confirmada</dt><dd>"
            + esc(ui.equipo.tieneUbicacion ? descripcionOrigen() : "Sin ubicación registrada") + "</dd></div>";
    }
    function etiquetaTipoActivo(m) {
        var t = txt(m.tipoMotor);
        if (!t) return "Sin dato de tipo";
        var up = t.toUpperCase();
        if (up.indexOf("ELECTROSUMERGIBLE") !== -1) return "Bomba electrosumergible";
        if (up.indexOf("DIESEL") !== -1 || up.indexOf("DIÉSEL") !== -1) return "Bomba diésel";
        if (up.indexOf("ELECTRIC") !== -1 || up.indexOf("ELÉCTRIC") !== -1) return "Bomba eléctrica";
        return t;
    }

    function normalizarOrigen() {
        var e = ui.equipo;
        if (!e || !e.asignacion) { ui.origen = null; return; }
        var a = e.asignacion;
        if (a.posicionClave) {
            var pos = (ui.destinos && ui.destinos.posiciones || []).filter(function (p) {
                return p.clavePosicion === a.posicionClave;
            })[0];
            ui.origen = {
                tipo: "tajo",
                tajo: (pos && pos.tajo) || "",
                linea: (pos && pos.lineaId) || "",
                nivel: (pos && pos.nivel) || "",
                clavePosicion: a.posicionClave,
                estacionBombeo: a.estacionBombeo || (pos && pos.estacionBombeo) || "",
                destinoTipo: "",
                destinoDetalle: "",
                texto: pos ? [pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" · ")
                    : a.posicionClave
            };
            return;
        }
        if (a.destinoTipo === "Taller") {
            ui.origen = { tipo: "taller", tajo: "", linea: "", nivel: "", clavePosicion: "",
                estacionBombeo: a.estacionBombeo || "", destinoTipo: "Taller",
                destinoDetalle: a.destinoDetalle || "", texto: a.destinoDetalle ? "Taller " + a.destinoDetalle : "Taller" };
            return;
        }
        if (a.destinoTipo === "Almacen") {
            ui.origen = { tipo: "bodega", tajo: "", linea: "", nivel: "", clavePosicion: "",
                estacionBombeo: a.estacionBombeo || "", destinoTipo: "Almacen",
                destinoDetalle: a.destinoDetalle || "", texto: a.destinoDetalle ? "Bodega " + a.destinoDetalle : "Bodega" };
            return;
        }
        ui.origen = { tipo: "sin-ubicacion", tajo: "", linea: "", nivel: "", clavePosicion: "",
            estacionBombeo: a.estacionBombeo || "", destinoTipo: a.destinoTipo || "",
            destinoDetalle: a.destinoDetalle || "", texto: "Sin ubicación confirmada" };
    }

    function descripcionOrigen() {
        if (ui.origen) return ui.origen.texto || "Sin ubicación confirmada";
        if (ui.equipo && ui.equipo.asignacion) {
            return U.resumenUbicacionCorto(ui.equipo.asignacion, null);
        }
        return "Sin ubicación registrada";
    }

    function pintarOrigen() {
        var el = $("[data-rm-origen-valor]");
        if (!el) return;
        var e = ui.equipo;
        el.textContent = e && e.tieneUbicacion
            ? descripcionOrigen()
            : "Sin ubicación registrada · se registrará como asignación inicial";
    }

    function aplicarTipoDestino() {
        var tipo = txt($("#rm-tipo").value);
        var tajoBox = $("#rm-destino-tajo");
        var instBox = $("#rm-destino-instalacion");
        if (tajoBox) tajoBox.hidden = tipo !== "tajo";
        if (instBox) instBox.hidden = !(tipo === "taller" || tipo === "bodega");
        var lbl = $("[data-rm-inst-label]");
        if (lbl) lbl.textContent = (tipo === "taller" ? "Taller" : "Bodega") + " *";
        rellenarSelectoresDestino(tipo);
    }

    function opcionesSelect(sel, lista, etiqueta, actual) {
        if (!sel) return;
        var html = "<option value=''>Selecciona…</option>";
        lista.forEach(function (o) {
            var val = typeof o === "string" ? o : o.valor;
            var txtOpt = typeof o === "string" ? o : (o.etiqueta || o.valor);
            html += "<option value='" + esc(val) + "'" + (txt(actual) === txt(val) ? " selected" : "") + ">"
                + esc(txtOpt) + "</option>";
        });
        sel.innerHTML = html;
    }

    function rellenarSelectoresDestino(tipo) {
        var pos = (ui.destinos && ui.destinos.posiciones) || [];
        if (tipo === "tajo") {
            var b = ui.borrador || {};
            var tajos = unicos(pos.map(function (p) { return p.tajo; }).filter(Boolean)).sort();
            opcionesSelect($("#rm-tajo"), tajos, "Tajo", b.tajo);
            var tajoSel = txt($("#rm-tajo").value);
            var lineas = unicos(pos.filter(function (p) { return !tajoSel || p.tajo === tajoSel; })
                .map(function (p) { return p.lineaId; }).filter(Boolean)).sort();
            opcionesSelect($("#rm-linea"), lineas, "Línea", b.linea);
            var lineaSel = txt($("#rm-linea").value);
            var niveles = unicos(pos.filter(function (p) {
                return (!tajoSel || p.tajo === tajoSel) && (!lineaSel || p.lineaId === lineaSel);
            }).map(function (p) { return p.nivel; }).filter(Boolean)).sort();
            opcionesSelect($("#rm-nivel"), niveles, "Nivel", b.nivel);
            var nivelSel = txt($("#rm-nivel").value);
            var posDisponibles = pos.filter(function (p) {
                return (!tajoSel || p.tajo === tajoSel)
                    && (!lineaSel || p.lineaId === lineaSel)
                    && (!nivelSel || p.nivel === nivelSel);
            });
            opcionesSelect($("#rm-posicion"), posDisponibles.map(function (p) {
                return { valor: p.clavePosicion, etiqueta: p.clavePosicion + (p.bombaInstalada ? " · " + p.bombaInstalada : " · libre") };
            }), "Posición", b.clavePosicion);
        } else if (tipo === "taller") {
            opcionesSelect($("#rm-instalacion"),
                unicos(U.catalogoTalleres()).concat(["Otro"]), "Taller",
                (b2().destinoDetalle || "").indexOf("OTRO") === 0 ? "Otro" : b2().destinoDetalle);
        } else if (tipo === "bodega") {
            opcionesSelect($("#rm-instalacion"),
                unicos(U.catalogoBodegas()).concat(["Otro"]), "Bodega",
                (b2().destinoDetalle || "").indexOf("OTRO") === 0 ? "Otro" : b2().destinoDetalle);
        }
    }
    function b2() { return ui.borrador || {}; }
    function unicos(a) {
        var v = Object.create(null), out = [];
        (a || []).forEach(function (x) {
            var k = txt(x).toUpperCase();
            if (!k || v[k]) return;
            v[k] = true; out.push(txt(x));
        });
        return out;
    }

    /* ---------- Selección de un equipo ---------- */
    function seleccionarEquipo(codigo) {
        return U.resolverEquipo(codigo).then(function (eq) {
            if (!eq) {
                mostrarErrorBuscar("No se encontró el equipo " + codigo + " en el inventario maestro.");
                return;
            }
            ui.equipo = eq;
            ui.borrador = null;
            ui.resumen = null;
            ui.claveIdempotencia = "";
            normalizarOrigen();
            var p2 = $("#rm-paso2"); if (p2) p2.hidden = false;
            var p3 = $("#rm-paso3"); if (p3) p3.hidden = true;
            var res = $("#rm-resultado"); if (res) res.hidden = true;
            pintarFicha();
            pintarOrigen();
            pintarHistorial(eq.maestro.bomba);
            /* Aviso de montaje incompatible: si la bomba aparece montada en
               una posición distinta a la de origen, el traslado de ubicación
               no la "desmonta" ni "monta": eso corresponde al flujo de
               montaje/desmontaje. Se explica antes de continuar. */
            mostrarAvisoMontaje();
            aplicarTipoDestino();
        });
    }

    function mostrarAvisoMontaje() {
        var el = $("#rm-aviso-montaje");
        if (!el) return;
        var m = ui.equipo && ui.equipo.maestro;
        var a = ui.equipo && ui.equipo.asignacion;
        var aviso = "";
        if (m && a && a.posicionClave) {
            aviso = "Este equipo está ubicado en una posición de bombeo (" + a.posicionClave + "). "
                + "Si lo que necesitas es retirarlo o cambiarlo de posición, usa el flujo de montaje/desmontaje. "
                + "Reportar movimiento sólo actualiza la ubicación física; no cambia horas ni estado operativo.";
        }
        el.hidden = !aviso;
        var t = $("[data-rm-aviso-montaje-txt]", el);
        if (t && aviso) t.textContent = aviso;
    }

    function pintarHistorial(bomba) {
        var sec = $("#rm-historial"), lista = $("#rm-hist-lista");
        if (!sec || !lista) return;
        U.getHistorialMovimientos(bomba).then(function (filas) {
            var propios = (filas || []).filter(function (f) {
                return /^MOVUI-|^MOV-EA-/.test(txt(f.ClaveIdempotencia) || "") || true;
            });
            if (!propios.length) { sec.hidden = true; return; }
            sec.hidden = false;
            lista.innerHTML = propios.slice(0, 8).map(function (f) {
                var destino = [f.DestinoTipo, f.DestinoDetalle].filter(Boolean).join(" · ")
                    || [f.Tajo, f.LineaId, f.Nivel].filter(Boolean).join(" · ")
                    || f.PosicionClave || "—";
                return "<li class='rm-hist-it' data-resultado='" + esc(f.Resultado || "") + "'>"
                    + "<span class='rm-hist-linea'>" + esc(f.TipoOperacion || "Movimiento") + " → " + esc(destino) + "</span>"
                    + "<span class='rm-hist-meta'>" + esc(isoATextoColombia(f.FechaEfectiva || f.FechaRegistro))
                    + (f.UsuarioResponsable ? " · " + esc(f.UsuarioResponsable) : "") + "</span>"
                    + (f.Resultado ? "<span class='rm-hist-meta'>Estado: " + esc(f.Resultado) + "</span>" : "")
                    + "</li>";
            }).join("");
        }).catch(function () { sec.hidden = true; });
    }

    /* ---------- Construcción del borrador y validación ---------- */
    function leerBorrador() {
        var tipo = txt($("#rm-tipo").value);
        var b = { tipo: tipo, tajo: "", linea: "", nivel: "", clavePosicion: "",
            estacionBombeo: "", destinoDetalle: "", fecha: txt($("#rm-fecha").value),
            obs: txt($("#rm-obs").value) };
        if (tipo === "tajo") {
            b.tajo = txt($("#rm-tajo").value);
            b.linea = txt($("#rm-linea").value);
            b.nivel = txt($("#rm-nivel").value);
            b.clavePosicion = txt($("#rm-posicion").value);
            var p = (ui.destinos && ui.destinos.posiciones || []).filter(function (x) {
                return x.clavePosicion === b.clavePosicion;
            })[0];
            if (p) { b.estacionBombeo = p.estacionBombeo; b.tajo = p.tajo || b.tajo; b.linea = p.lineaId || b.linea; b.nivel = p.nivel || b.nivel; }
            /* El origen del traslado va en columnas propias de la cabecera
               (PosicionOrigenClave / PosicionClave) y eso lo consume la capa
               de datos: aquí no se duplica. */
        } else if (tipo === "taller" || tipo === "bodega") {
            var inst = txt($("#rm-instalacion").value);
            b.destinoDetalle = inst === "Otro" ? txt($("#rm-otro-nombre").value) : inst;
        }
        return b;
    }

    function construirDestino(b) {
        return U.construirUbicacion({
            tipo: b.tipo, tajo: b.tajo, linea: b.linea, nivel: b.nivel,
            clavePosicion: b.clavePosicion, estacionBombeo: b.estacionBombeo,
            destinoDetalle: b.destinoDetalle
        });
    }

    function validarBorrador(b) {
        var r = construirDestino(b);
        if (!r.ok) return { ok: false, error: r.error, campo: r.campo };
        if (!txt(b.fecha)) return { ok: false, error: "Falta la fecha y hora del movimiento.", campo: "fecha" };
        var iso = valorInputAISO(b.fecha);
        if (!iso) return { ok: false, error: "La fecha u hora no es válida.", campo: "fecha" };
        if (ui.origen && U.ubicacionIgual(ui.origen, r.ubicacion)) {
            return { ok: false, error: "El destino es idéntico al origen. Elige una ubicación distinta.", campo: "destino" };
        }
        return { ok: true, ubicacion: r.ubicacion, iso: iso };
    }

    function mostrarErrorConfirmar(msg) {
        var el = $("#rm-confirmar-error");
        if (!el) return;
        el.hidden = !msg;
        if (msg) el.querySelector("span").textContent = msg;
    }

    /* ---------- Resumen ---------- */
    function irAResumen() {
        var b = leerBorrador();
        ui.borrador = b;
        var v = validarBorrador(b);
        if (!v.ok) {
            mostrarErrorConfirmar(v.error);
            /* Llevar el foco al campo problemático si existe */
            return;
        }
        mostrarErrorConfirmar("");
        ui.resumen = { borrador: b, ubicacion: v.ubicacion, iso: v.iso };
        if (!ui.claveIdempotencia) {
            ui.claveIdempotencia = U.claveIdempotencia(ui.equipo.maestro.bomba, v.ubicacion, v.iso);
        }
        pintarResumen();
        var p3 = $("#rm-paso3"); if (p3) p3.hidden = false;
        if (p3 && p3.scrollIntoView) {
            try { p3.scrollIntoView({ behavior: "smooth", block: "start" }); } catch (e) { p3.scrollIntoView(); }
        }
    }

    function pintarResumen() {
        var cont = $("#rm-resumen");
        if (!cont || !ui.resumen) return;
        var b = ui.resumen.borrador, u = ui.resumen.ubicacion;
        var origen = descripcionOrigen();
        var destino = u.texto;
        var fechaTxt = isoATextoColombia(ui.resumen.iso);
        var tituloInicial = !(ui.equipo && ui.equipo.tieneUbicacion);
        cont.innerHTML = ""
            + "<div class='rm-resumen-block'>"
            + "<h4>Equipo</h4><p><strong>" + esc(ui.equipo.maestro.bomba) + "</strong> · "
            + esc(etiquetaTipoActivo(ui.equipo.maestro)) + "</p></div>"
            + "<div class='rm-resumen-block'>"
            + "<h4>" + (tituloInicial ? "Ubicación inicial (nueva)" : "Origen") + "</h4>"
            + "<p>" + esc(origen) + "</p></div>"
            + "<div class='rm-resumen-block'>"
            + "<h4>Destino</h4><p>" + esc(destino) + "</p></div>"
            + "<div class='rm-resumen-block'>"
            + "<h4>Fecha y hora (Colombia)</h4><p>" + esc(fechaTxt) + "</p></div>"
            + "<div class='rm-resumen-block'>"
            + "<h4>Reportado por</h4><p>" + esc(ui.usuario || "Usuario de la sesión") + "</p></div>"
            + (b.obs ? "<div class='rm-resumen-block'><h4>Observaciones</h4><p>" + esc(b.obs) + "</p></div>" : "")
            + "<div class='rm-estado is-info'><i class='fas fa-info-circle'></i><span>"
            + (tituloInicial
                ? "Se registrará una ASIGNACIÓN INICIAL: el equipo no tenía ubicación."
                : "Se registrará un TRASLADO: la ubicación anterior queda en el historial.")
            + "</span></div>";

        var btn = $("#rm-confirmar");
        var habilitado = guardadoHabilitado();
        if (btn) {
            btn.disabled = !habilitado;
            btn.title = habilitado ? "" : "El guardado está deshabilitado (permiso o esquema).";
        }
        var gp = $("#rm-guardado-pendiente");
        if (gp) gp.hidden = habilitado;
    }

    /* ---------- Confirmar ---------- */
    function confirmar() {
        if (ui.guardando) return;                    // doble toque: se ignora
        if (!guardadoHabilitado()) return;
        if (!ui.resumen) return;
        ui.guardando = true;
        var btn = $("#rm-confirmar");
        if (btn) { btn.disabled = true; btn.setAttribute("aria-busy", "true"); }
        mostrarErrorConfirmar("");
        var b = ui.resumen.borrador, u = ui.resumen.ubicacion;
        var entrada = {
            bomba: ui.equipo.maestro.bomba,
            ubicacion: u,
            fechaHora: ui.resumen.iso,
            usuario: ui.usuario || "Usuario de la sesión",
            observaciones: b.obs,
            claveIdempotencia: ui.claveIdempotencia,
            antes: ui.equipo.asignacion || null,
            origiPosicionClave: (ui.equipo.asignacion && ui.equipo.asignacion.posicionClave) || ""
        };
        U.guardarMovimiento(entrada).then(function (r) {
            ui.guardando = false;
            if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
            if (!r || !r.ok) {
                var mensaje = (r && r.error) || "No se pudo guardar el movimiento.";
                mostrarResultado("error", "Error al guardar: " + mensaje + ". El movimiento NO se registró.");
                return;
            }
            if (r.repetido) {
                mostrarResultado("ok", "Este movimiento ya estaba registrado (no se duplicó).");
                return;
            }
            mostrarResultado("ok", "Movimiento confirmado y verificado por relectura.");
            /* Releer para reflejar la nueva ubicación vigente */
            U.invalidar();
            return seleccionarEquipo(ui.equipo.maestro.bomba).then(function () {
                var p3 = $("#rm-paso3"); if (p3) p3.hidden = true;
            });
        }).catch(function (err) {
            ui.guardando = false;
            if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
            mostrarResultado("error", "Error al guardar: " + ((err && err.message) || err));
        });
    }

    function mostrarResultado(tipo, texto) {
        var box = $("#rm-resultado");
        var est = $("#rm-resultado-estado");
        if (!box || !est) return;
        box.hidden = false;
        est.className = "rm-estado is-" + (tipo === "ok" ? "ok" : "error");
        var sp = est.querySelector("span");
        if (sp) sp.textContent = texto;
        var ic = est.querySelector("i");
        if (ic) ic.className = "fas " + (tipo === "ok" ? "fa-check-circle" : "fa-exclamation-circle");
    }

    /* ---------- Búsqueda ---------- */
    var buscando = false;
    function buscar() {
        var q = txt($("#rm-buscar-txt").value);
        if (buscando) return;
        if (!q) {
            mostrarErrorBuscar("");
            var v = $("#rm-buscar-vacio"); if (v) v.hidden = true;
            var r = $("#rm-resultados"); if (r) { r.hidden = true; r.innerHTML = ""; }
            return;
        }
        buscando = true;
        mostrarErrorBuscar("");
        U.buscarEquipos(q, 20).then(function (lista) {
            buscando = false;
            var vac = $("#rm-buscar-vacio"); if (vac) vac.hidden = lista.length > 0;
            var ul = $("#rm-resultados");
            if (!ul) return;
            ul.hidden = lista.length === 0;
            ul.innerHTML = lista.map(function (e) {
                return "<li><button type='button' class='rm-opcion' role='option' data-rm-bomba='" + esc(e.bomba) + "'>"
                    + "<span class='rm-opcion-txt'>"
                    + "<span class='rm-opcion-cod'>" + esc(e.bomba) + "</span>"
                    + "<p class='rm-opcion-sub'>" + esc(e.tipoMotor || "Sin tipo de motor") + "</p>"
                    + "</span>"
                    + "<span class='rm-opcion-tag " + (e.tieneUbicacion ? "is-ubicado" : "is-sin") + "'>"
                    + (e.tieneUbicacion ? esc(e.ubicacionResumen) : "Sin ubicación") + "</span>"
                    + "</button></li>";
            }).join("");
        }).catch(function (err) {
            buscando = false;
            mostrarErrorBuscar("No se pudo consultar el inventario: " + ((err && err.message) || err) + ". Reintenta.");
        });
    }

    /* ---------- Arranque ---------- */
    function init() {
        U = root.UbicacionFisica;
        api = root.SPApi;
        if (!U || !api) {
            mostrarErrorBuscar("No se cargó la capa de datos. Recarga la página.");
            return;
        }
        var lista = (root.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};

        /* Opciones de tipo de ubicación */
        var tipoSel = $("#rm-tipo");
        if (tipoSel) {
            tipoSel.innerHTML = "<option value=''>Selecciona…</option>"
                + "<option value='tajo'>Tajo (posición en línea)</option>"
                + "<option value='taller'>Taller</option>"
                + "<option value='bodega'>Bodega / almacén</option>";
        }

        /* Fecha inicial: ahora en hora de Colombia */
        var fecha = $("#rm-fecha");
        if (fecha) fecha.value = ahoraBogotaLocalInput();

        /* Arranque: permiso resuelto + catálogos reales + esquema */
        Promise.resolve()
            .then(function () { return resolverPermiso(); })
            .then(function () {
                return Promise.all([
                    U.getPosiciones().catch(function () { return []; }),
                    U.getAsignaciones().catch(function () { return []; })
                ]);
            })
            .then(function (r) {
                ui.destinos = { posiciones: r[0], asignaciones: r[1], maestros: [] };
                return comprobarEsquema();
            })
            .then(function () {
                aplicarBloqueo();
                /* Prellenar el responsable */
                var resp = $("#rm-responsable");
                if (resp) resp.value = ui.usuario || "Usuario de la sesión";
            });

        /* Eventos */
        /* Cascada Tajo → Línea → Nivel → Posición: al cambiar un nivel
           superior se recalcula el siguiente. El borrador se limpia de los
           campos que dejan de ser válidos. */
        var tajoSelEl = $("#rm-tajo");
        if (tajoSelEl) tajoSelEl.addEventListener("change", function () {
            var b = leerBorrador(); b.linea = ""; b.nivel = ""; b.clavePosicion = "";
            ui.borrador = b;
            rellenarSelectoresDestino("tajo");
        });
        var lineaSelEl = $("#rm-linea");
        if (lineaSelEl) lineaSelEl.addEventListener("change", function () {
            var b = leerBorrador(); b.nivel = ""; b.clavePosicion = "";
            ui.borrador = b;
            rellenarSelectoresDestino("tajo");
        });
        var nivelSelEl = $("#rm-nivel");
        if (nivelSelEl) nivelSelEl.addEventListener("change", function () {
            var b = leerBorrador(); b.clavePosicion = "";
            ui.borrador = b;
            rellenarSelectoresDestino("tajo");
        });

        var btnBuscar = $("#rm-buscar-btn");
        if (btnBuscar) btnBuscar.addEventListener("click", buscar);
        var inp = $("#rm-buscar-txt");
        if (inp) {
            inp.addEventListener("keydown", function (ev) {
                if (ev.key === "Enter") { ev.preventDefault(); buscar(); }
            });
        }
        var resultados = $("#rm-resultados");
        if (resultados) {
            resultados.addEventListener("click", function (ev) {
                var b = ev.target.closest("[data-rm-bomba]");
                if (!b) return;
                seleccionarEquipo(b.getAttribute("data-rm-bomba"));
            });
        }
        var tip = $("#rm-tipo");
        if (tip) tip.addEventListener("change", function () {
            var b = leerBorrador(); b.tipo = tip.value;
            ui.borrador = b;
            aplicarTipoDestino();
        });
        var inst = $("#rm-instalacion");
        if (inst) inst.addEventListener("change", function () {
            var otro = $("#rm-otro-nombre-wrap");
            if (otro) otro.hidden = inst.value !== "Otro";
        });
        var rev = $("#rm-revisar");
        if (rev) rev.addEventListener("click", irAResumen);
        var lim = $("#rm-limpiar");
        if (lim) lim.addEventListener("click", function () {
            ui.borrador = null; ui.resumen = null; ui.claveIdempotencia = "";
            if (typeof tip !== "undefined" && tip) { tip.value = ""; aplicarTipoDestino(); }
            var obs = $("#rm-obs"); if (obs) obs.value = "";
            if (fecha) fecha.value = ahoraBogotaLocalInput();
        });
        var edit = $("#rm-editar");
        if (edit) edit.addEventListener("click", function () {
            var p3 = $("#rm-paso3"); if (p3) p3.hidden = true;
            var p2 = $("#rm-paso2"); if (p2) p2.scrollIntoView && p2.scrollIntoView({ behavior: "smooth", block: "start" });
        });
        var canc = $("#rm-cancelar");
        if (canc) canc.addEventListener("click", function () {
            ui.resumen = null; ui.claveIdempotencia = "";
            var p3 = $("#rm-paso3"); if (p3) p3.hidden = true;
            mostrarErrorConfirmar("");
        });
        var conf = $("#rm-confirmar");
        if (conf) conf.addEventListener("click", confirmar);
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", init);
    } else {
        init();
    }

    /* API mínima para pruebas locales (no se usa en producción). */
    root.ReportarMovimiento = {
        seleccionarEquipo: seleccionarEquipo,
        construirDestino: construirDestino,
        validarBorrador: validarBorrador,
        _ui: function () { return ui; }
    };
})(typeof window !== "undefined" ? window : globalThis);
