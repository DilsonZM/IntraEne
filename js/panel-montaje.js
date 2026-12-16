/* ============================================================================
   PANEL CONTEXTUAL DE MONTAJE / DESMONTAJE
   ----------------------------------------------------------------------------
   Se abre EXCLUSIVAMENTE desde Registro-Diario.aspx en modo cambio de estado.
   No es una vista independiente: reutiliza [data-rd-modal] y los componentes
   visuales de la captura.

   Acciones: Reemplazar bomba, Desmontar bomba, Montar bomba en posicion
   vacante y Traslado explicito cuando la bomba entrante esta montada en otra
   linea. El selector consume BomActivos real y cruza posiciones locales,
   asignaciones gestionadas, lineas y tajos.
   ============================================================================ */
(function (root) {
    "use strict";

    var ui = {
        abierto: false,
        modo: "",
        bomba: null,
        datos: null,
        candidatos: [],
        consulta: "",
        seleccion: null,
        borrador: {},
        resumen: null,
        error: "",
        cargando: false,
        posicionVacante: null
    };

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function esc(v) {
        return String(v == null ? "" : v)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }
    function api() { return root.SPApi || {}; }
    function repo() { return api().montajeRepo || null; }
    function core() { return root.MontajeCore || null; }
    function modal() { return document.querySelector("[data-rd-modal]"); }
    function toast(msg, tipo) {
        if (root.RegistroDiario && typeof root.RegistroDiario.toast === "function") {
            root.RegistroDiario.toast(msg, tipo);
        }
    }
    function permisosVista() {
        try {
            if (root.RegistroDiario && typeof root.RegistroDiario.permisos === "function") {
                return root.RegistroDiario.permisos() || {};
            }
        } catch (e) { /* noop */ }
        return {};
    }
    function permitido() {
        var p = permisosVista();
        return p && p.cargado !== false && !p.soloVista
            && p.puedeGestionarMontajeYDesmontaje === true
            && p.escrituraGlobal !== false;
    }
    function activo() {
        var cfg = root.CONFIG || {};
        var m = cfg.montaje || (cfg.sharePoint && cfg.sharePoint.montaje) || {};
        return m.activo === true;
    }

    function cargarDatos(forzar) {
        if (ui.datos && !forzar) return Promise.resolve(ui.datos);
        var r = repo();
        if (!r) return Promise.reject(new Error("El servicio de movimientos no esta disponible."));
        ui.cargando = true;
        return Promise.all([
            r.listarMaestros().catch(function () { return []; }),
            r.listarPosiciones().catch(function () { return []; }),
            r.listarAsignaciones().catch(function () { return []; }),
            r.listarLineas().catch(function () { return []; })
        ]).then(function (res) {
            ui.datos = {
                maestros: res[0] || [],
                posiciones: res[1] || [],
                asignaciones: res[2] || [],
                lineas: res[3] || []
            };
            ui.cargando = false;
            return ui.datos;
        });
    }

    function posicionDeBomba(codigo) {
        var c = txt(codigo).toUpperCase();
        var pos = (ui.datos && ui.datos.posiciones) || [];
        var asig = (ui.datos && ui.datos.asignaciones) || [];
        var a = asig.filter(function (x) {
            return txt(x.Bomba).toUpperCase() === c && txt(x.PosicionClave);
        })[0];
        var clave = a ? txt(a.PosicionClave).toUpperCase() : "";
        if (clave) {
            var porClave = pos.filter(function (p) {
                return txt(p.clavePosicion).toUpperCase() === clave
                    || ("POS-" + txt(p.titulo)).toUpperCase() === clave;
            })[0];
            if (porClave) return porClave;
        }
        return pos.filter(function (p) {
            return txt(p.bombaInstalada).toUpperCase() === c;
        })[0] || null;
    }
    function buscarMaestro(codigo) {
        var c = txt(codigo).toLowerCase();
        return ((ui.datos && ui.datos.maestros) || []).filter(function (m) {
            return txt(m.Bomba).toLowerCase() === c;
        })[0] || null;
    }
    function nombreLinea(lineaId) {
        var l = ((ui.datos && ui.datos.lineas) || []).filter(function (x) {
            return txt(x.Title).toUpperCase() === txt(lineaId).toUpperCase();
        })[0];
        return l ? (txt(l.Nombre) || txt(l.Title)) : txt(lineaId);
    }

    function clasificar(posOverride) {
        var c = core();
        if (!c || !c.crearEngine) return [];
        var pos = posOverride || (ui.bomba ? posicionDeBomba(ui.bomba.codigo) : null);
        var eng = c.crearEngine(repo());
        return eng.clasificarCandidatos({
            maestros: ui.datos.maestros,
            posiciones: ui.datos.posiciones,
            asignaciones: ui.datos.asignaciones,
            lineas: ui.datos.lineas,
            consulta: ui.consulta,
            bombaActual: ui.modo === "montaje" ? "" : (ui.bomba && ui.bomba.codigo),
            tajoDestino: pos && pos.tajo,
            lineaDestino: pos && pos.lineaId,
            posicionDestino: pos && pos.clavePosicion
        });
    }

    function cabecera(titulo) {
        return '<div class="rd-modal-head">'
            + '<div class="rd-modal-head-txt"><h2 class="rd-modal-titulo">' + esc(titulo) + "</h2>"
            + '<p class="rd-modal-meta">'
            + esc(ui.modo === "montaje" && ui.posicionVacante
                ? ("Posicion vacante " + (ui.posicionVacante.clavePosicion || ui.posicionVacante.titulo))
                : (ui.bomba ? ("Bomba " + ui.bomba.codigo + " · " + (nombreLinea(posicionDeBomba(ui.bomba.codigo) && posicionDeBomba(ui.bomba.codigo).lineaId) || "Sin linea")) : "Posicion / bomba"))
            + "</p></div>"
            + '<button type="button" class="rd-modal-cerrar" data-rm-cerrar aria-label="Cerrar">'
            + '<i class="fas fa-times" aria-hidden="true"></i></button></div>';
    }

    function selectorHtml() {
        var cands = ui.candidatos || [];
        if (!cands.length) {
            return '<div class="rd-montaje-vacio">No se encontraron bombas en el maestro '
                + "con ese criterio.</div>";
        }
        return '<div class="rd-montaje-lista">' + cands.map(function (x) {
            var datos = [x.modelo, x.tipoMotor, x.estacion].filter(Boolean).join(" · ");
            var ubic = x.posicion ? ("Posicion " + x.posicion + (x.tajo ? " · " + x.tajo : ""))
                : (x.lineaId ? ("Linea " + x.lineaId + (x.lineaNombre ? " · " + x.lineaNombre : ""))
                    : (x.destinoDetalle || x.tajo || "Sin ubicacion registrada"));
            return '<button type="button" class="rd-montaje-cand is-' + esc(x.situacion) + '"'
                + ' data-rm-cand="' + esc(x.bomba) + '"'
                + (x.situacion === "bomba_actual" ? " disabled" : "") + ">"
                + '<div class="rd-montaje-cand-top"><b>' + esc(x.bomba) + "</b>"
                + '<span class="rd-montaje-cand-sit">' + esc(x.etiqueta) + "</span></div>"
                + '<div class="rd-montaje-cand-meta">' + esc(datos || "Sin datos tecnicos") + "</div>"
                + '<div class="rd-montaje-cand-ubi"><i class="fas fa-map-marker-alt" aria-hidden="true"></i> '
                + esc(ubic) + "</div>"
                + (x.discrepancia ? '<div class="rd-montaje-discrepancia">' + esc(x.discrepancia) + "</div>" : "")
                + "</button>";
        }).join("") + "</div>";
    }

    function camposRetiro() {
        var cats = (core() && core().CONDICIONES) || ["Operativa", "Con falla", "Pendiente de diagnostico"];
        var dests = ["Otra linea o estacion", "Taller", "Almacen", "Sin asignacion"];
        var b = ui.borrador || {};
        return '<div class="rd-montaje-grid">'
            + '<label class="rd-montaje-campo"><span>Condicion tecnica al retirar *</span><select data-rm-f="condicionRetiro">'
            + '<option value="">Selecciona...</option>'
            + cats.map(function (c) {
                return '<option value="' + esc(c) + '"' + (b.condicionRetiro === c ? " selected" : "") + ">" + esc(c) + "</option>";
            }).join("") + "</select></label>"
            + '<label class="rd-montaje-campo"><span>Destino de la retirada *</span><select data-rm-f="destinoTipo">'
            + '<option value="">Selecciona...</option>'
            + dests.map(function (c) {
                return '<option value="' + esc(c) + '"' + (b.destinoTipo === c ? " selected" : "") + ">" + esc(c) + "</option>";
            }).join("") + "</select></label>"
            + '<label class="rd-montaje-campo"><span>Estacion / linea de destino</span>'
            + '<input type="text" data-rm-f="destinoEstacion" value="' + esc(b.destinoEstacion || "") + '"></label>'
            + '<label class="rd-montaje-campo"><span>Taller / almacen / ubicacion</span>'
            + '<input type="text" data-rm-f="destinoDetalle" value="' + esc(b.destinoDetalle || "") + '"></label>'
            + '<label class="rd-montaje-campo"><span>Motivo del movimiento *</span>'
            + '<input type="text" data-rm-f="motivoDescripcion" value="' + esc(b.motivoDescripcion || "") + '"></label>'
            + '<label class="rd-montaje-campo"><span>Referencia OT o documento</span>'
            + '<input type="text" data-rm-f="referenciaOT" value="' + esc(b.referenciaOT || "") + '"></label>'
            + '<label class="rd-montaje-campo rd-montaje-ancho"><span>Observaciones</span>'
            + '<textarea rows="2" data-rm-f="observaciones">' + esc(b.observaciones || "") + "</textarea></label>"
            + "</div>";
    }

    function htmlPanel() {
        var m = modal();
        if (!m) return;
        var cuerpo = "";
        var pie = "";
        var titulo = ui.modo === "reemplazo" ? "Reemplazar bomba"
            : ui.modo === "desmontaje" ? "Desmontar bomba"
                : ui.modo === "montaje" ? "Montar bomba"
                    : ui.modo === "traslado" ? "Trasladar bomba"
                        : ui.modo === "resumen" ? "Resumen del movimiento" : "";

        if (ui.modo === "reemplazo" || ui.modo === "traslado" || ui.modo === "montaje") {
            var pos = ui.modo === "montaje" ? ui.posicionVacante
                : (ui.bomba ? posicionDeBomba(ui.bomba.codigo) : null);
            cuerpo += '<div class="rd-montaje-contexto">'
                + (ui.modo === "montaje"
                    ? "<span>Posicion vacante: <b>" + esc(pos ? (pos.clavePosicion || pos.titulo) : "") + "</b>"
                        + (pos ? " · " + esc([pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" / ")) : "") + "</span>"
                    : "<span>Bomba actual: <b>" + esc(ui.bomba.codigo) + "</b>"
                        + (pos ? " · " + esc([pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" / ")) : "") + "</span>")
                + "</div>"
                + '<div class="rd-montaje-buscador">'
                + '<input type="search" data-rm-consulta value="' + esc(ui.consulta)
                + '" placeholder="Buscar por codigo, parcial, modelo o estacion...">'
                + "</div>"
                + selectorHtml()
                + (ui.seleccion && ui.modo !== "montaje" ? camposRetiro() : "");
            if (ui.seleccion) {
                pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-cerrar>Cancelar</button>'
                    + '<button type="button" class="rd-btn rd-btn-primario" data-rm-revisar>Revisar movimiento</button>';
            }
        } else if (ui.modo === "desmontaje") {
            cuerpo = camposRetiro();
            pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-cerrar>Cancelar</button>'
                + '<button type="button" class="rd-btn rd-btn-primario" data-rm-revisar>Revisar desmontaje</button>';
        } else if (ui.modo === "resumen") {
            cuerpo = resumenHtml();
            pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-atras>Volver</button>'
                + '<button type="button" class="rd-btn rd-btn-primario" data-rm-ejecutar'
                + (activo() ? "" : " disabled") + '>Confirmar y guardar</button>';
        }

        m.innerHTML = '<div class="rd-modal-caja rd-montaje-modal" role="document">'
            + cabecera(titulo)
            + '<div class="rd-modal-cuerpo rd-montaje-cuerpo">'
            + (ui.error ? '<div class="rd-montaje-error">' + esc(ui.error) + "</div>" : "")
            + (activo() ? "" : '<div class="rd-montaje-aviso"><i class="fas fa-triangle-exclamation"></i> '
                + "El modulo esta desactivado hasta completar validaciones.</div>")
            + (ui.cargando ? '<div class="rd-montaje-vacio">Cargando catalogo tecnico...</div>' : cuerpo)
            + "</div>"
            + '<div class="rd-modal-pie">' + pie + "</div></div>";
        m.hidden = false;
        m.removeAttribute("aria-hidden");
        document.body.classList.add("rd-modal-abierto");
    }

    function resumenHtml() {
        var r = ui.resumen || {};
        var d = r.datos || {};
        var ret = r.retirada, ins = r.instalada;
        if (d.tipoOperacion === "Desmontaje") {
            return '<div class="rd-montaje-flujo">'
                + '<div class="rd-montaje-caja rd-montaje-retirada"><span>BOMBA RETIRADA</span>'
                + (ret ? "<b>" + esc(ret.bomba) + "</b><small>Modelo: " + esc(ret.modelo || "Sin dato")
                    + "</small><small>Motor: " + esc(ret.motor || "Sin dato")
                    + "</small><small>Condicion: " + esc(d.condicionRetiro || "-")
                    + "</small><small>Destino: " + esc(d.destinoTipo || "-")
                    + (d.destinoDetalle || d.destinoEstacion ? " (" + esc(d.destinoDetalle || d.destinoEstacion) + ")" : "")
                    + "</small>" : "<b>Sin retirada</b>")
                + "</div>"
                + '<div class="rd-montaje-flecha"><i class="fas fa-long-arrow-alt-right"></i></div>'
                + '<div class="rd-montaje-caja rd-montaje-instalada"><span>POSICION DESTINO</span>'
                + "<b>Vacante</b><small>Queda libre para un futuro montaje</small></div></div>"
                + '<div class="rd-montaje-resumen-lineas">'
                + '<div><span>Operacion</span><b>' + esc(d.tipoOperacion) + "</b></div>"
                + '<div><span>Posicion</span><b>' + esc(d.posicionClave || "") + "</b></div>"
                + '<div><span>Tajo / Linea / Nivel</span><b>'
                + esc([d.tajo, d.lineaId, d.nivel].filter(Boolean).join(" / ") || "-") + "</b></div>"
                + '<div><span>Motivo</span><b>' + esc(d.motivoDescripcion || "-") + "</b></div>"
                + '<div><span>Observaciones</span><b>' + esc(d.observaciones || "-") + "</b></div>"
                + '<div><span>Referencia</span><b>' + esc(d.referenciaOT || "-") + "</b></div>"
                + "</div>";
        }
        return '<div class="rd-montaje-flujo">'
            + '<div class="rd-montaje-caja rd-montaje-retirada"><span>BOMBA RETIRADA</span>'
            + (ret ? "<b>" + esc(ret.bomba) + "</b><small>Modelo: " + esc(ret.modelo || "Sin dato")
                + "</small><small>Motor: " + esc(ret.motor || "Sin dato")
                + "</small><small>Condicion: " + esc(d.condicionRetiro || "-")
                + "</small><small>Destino: " + esc(d.destinoTipo || "-")
                + (d.destinoDetalle || d.destinoEstacion ? " (" + esc(d.destinoDetalle || d.destinoEstacion) + ")" : "")
                + "</small>" : '<b>Sin retirada</b><small>Posicion vacante</small>')
            + "</div>"
            + '<div class="rd-montaje-flecha"><i class="fas fa-long-arrow-alt-right"></i></div>'
            + '<div class="rd-montaje-caja rd-montaje-instalada"><span>BOMBA INSTALADA</span>'
            + (ins ? "<b>" + esc(ins.bomba) + "</b><small>Modelo: " + esc(ins.modelo || "Sin dato")
                + "</small><small>Motor: " + esc(ins.motor || "Sin dato")
                + "</small><small>Estado: En proceso</small>"
                + (r.avisoTraslado ? "<small>Origen: " + esc(r.avisoTraslado) + "</small>" : "")
                : '<b>Sin bomba</b><small>La posicion queda vacante</small>')
            + "</div></div>"
            + '<div class="rd-montaje-resumen-lineas">'
            + '<div><span>Operacion</span><b>' + esc(d.tipoOperacion) + "</b></div>"
            + '<div><span>Posicion</span><b>' + esc(d.posicionClave || d.posicionOrigenClave || "") + "</b></div>"
            + '<div><span>Tajo / Linea / Nivel</span><b>'
            + esc([d.tajo, d.lineaId, d.nivel].filter(Boolean).join(" / ") || "-") + "</b></div>"
            + '<div><span>Motivo</span><b>' + esc(d.motivoDescripcion || "-") + "</b></div>"
            + '<div><span>Observaciones</span><b>' + esc(d.observaciones || "-") + "</b></div>"
            + '<div><span>Referencia</span><b>' + esc(d.referenciaOT || "-") + "</b></div>"
            + "</div>";
    }

    function abrir(opcion) {
        if (!permitido()) return;
        if (!activo()) {
            toast("El modulo de movimientos esta desactivado hasta completar las validaciones.", "aviso");
            return;
        }
        opcion = opcion || {};
        ui.modo = opcion.modo || "reemplazo";
        ui.bomba = opcion.bomba || null;
        ui.posicionVacante = opcion.posicion || null;
        ui.seleccion = null;
        ui.borrador = {};
        ui.resumen = null;
        ui.error = "";
        ui.consulta = "";
        ui.abierto = true;
        if (root.RegistroDiario && typeof root.RegistroDiario.prepararModalMontaje === "function") {
            root.RegistroDiario.prepararModalMontaje();
        }
        htmlPanel();
        cargarDatos().then(function () {
            ui.candidatos = clasificar(ui.modo === "montaje" ? ui.posicionVacante : null);
            htmlPanel();
            enlazar();
        }).catch(function (e) {
            ui.error = "No se pudo cargar el catalogo: " + ((e && e.message) || e);
            htmlPanel();
        });
    }

    function cerrar() {
        ui.abierto = false;
        var m = modal();
        if (m) { m.hidden = true; m.innerHTML = ""; }
        document.body.classList.remove("rd-modal-abierto");
        if (root.RegistroDiario && typeof root.RegistroDiario.cerrarModalEstado === "function") {
            root.RegistroDiario.cerrarModalEstado();
        }
    }

    function leerCampos() {
        var m = modal();
        if (!m) return;
        Array.prototype.forEach.call(m.querySelectorAll("[data-rm-f]"), function (el) {
            ui.borrador[el.getAttribute("data-rm-f")] = el.value;
        });
    }

    function revisar() {
        leerCampos();
        var sel = ui.seleccion;
        var cand = sel ? ui.candidatos.filter(function (x) { return x.bomba === sel; })[0] : null;
        if (ui.modo !== "desmontaje") {
            if (!cand) { ui.error = "Selecciona una bomba del maestro tecnico."; htmlPanel(); return; }
            if (cand.situacion === "bomba_actual") { ui.error = "No puedes usar la bomba actual como reemplazo."; htmlPanel(); return; }
            if (cand.situacion === "montada_misma_linea") {
                ui.error = "La bomba ya esta montada en esta linea. No se permite duplicar el montaje.";
                htmlPanel(); return;
            }
            if (cand.situacion === "montada_otra_linea" && ui.modo !== "traslado") {
                ui.modo = "traslado";
            }
        }
        var d = Object.assign({}, ui.borrador);
        var pos = ui.modo === "montaje" ? ui.posicionVacante
            : posicionDeBomba(ui.bomba && ui.bomba.codigo);
        if (!pos) { ui.error = "No se encontro la posicion en el desarrollo."; htmlPanel(); return; }
        d.posicionClave = pos.clavePosicion || ("POS-" + pos.titulo);
        d.posicionOrigenClave = d.posicionClave;
        d.posicionDestinoClave = d.posicionClave;
        d.tajo = pos.tajo;
        d.lineaId = pos.lineaId;
        d.nivel = pos.nivel;
        d.estacionBombeo = pos.estacionBombeo;
        if (ui.modo === "montaje") {
            d.tipoOperacion = "Montaje";
            d.bombaInstalada = sel;
            d.bombaRetirada = "";
        } else if (ui.modo === "desmontaje") {
            d.tipoOperacion = "Desmontaje";
            d.bombaRetirada = ui.bomba.codigo;
        } else if (ui.modo === "traslado") {
            /* Traslado: la bomba entrante ya esta montada en otra posicion.
               El origen es SU posicion actual; el destino es la posicion de
               la bomba abierta. Si el origen no se puede resolver en el
               desarrollo (bomba compartida o fuera de lista), se marca
               origenExterno para no tocar una posicion ajena. */
            var posOrigen = cand && cand.posicion
                ? ui.datos.posiciones.filter(function (p) {
                    return txt(p.clavePosicion) === txt(cand.posicion);
                })[0] : null;
            d.tipoOperacion = "Traslado";
            d.bombaInstalada = sel;
            d.bombaRetirada = pos ? pos.bombaInstalada : ui.bomba.codigo;
            d.posicionOrigenClave = posOrigen ? (posOrigen.clavePosicion || ("POS-" + posOrigen.titulo)) : "";
            d.posicionDestinoClave = pos.clavePosicion || ("POS-" + pos.titulo);
            d.origenExterno = !posOrigen;
            if (d.origenExterno) {
                d.posicionOrigenClave = txt(cand && cand.posicion) || "EXTERNA";
            }
        } else {
            d.tipoOperacion = "Reemplazo";
            d.bombaRetirada = ui.bomba.codigo;
            d.bombaInstalada = sel;
        }
        ui.borrador = d;
        var ret = d.bombaRetirada ? buscarMaestro(d.bombaRetirada) : null;
        var ins = d.bombaInstalada ? buscarMaestro(d.bombaInstalada) : null;
        ui.resumen = {
            datos: d,
            retirada: ret ? { bomba: d.bombaRetirada, modelo: ret.ModeloBomba, motor: ret.Motor } : null,
            instalada: ins ? { bomba: d.bombaInstalada, modelo: ins.ModeloBomba, motor: ins.Motor } : null,
            avisoTraslado: cand && cand.requiereTraslado
                ? (cand.lineaId + (cand.lineaNombre ? " · " + cand.lineaNombre : "")) : ""
        };
        ui.modo = "resumen";
        ui.error = "";
        htmlPanel();
    }

    function ejecutar() {
        if (!activo()) { ui.error = "El modulo de movimientos esta desactivado en configuracion."; htmlPanel(); return; }
        if (!permitido()) { ui.error = "Tu rol ya no tiene permiso para gestionar montaje y desmontaje."; htmlPanel(); return; }
        if (navigator.onLine === false) { ui.error = "Sin conexion: los movimientos solo se ejecutan en linea."; htmlPanel(); return; }
        var c = core(), r = repo();
        var datos = Object.assign({}, ui.borrador);
        datos.claveIdempotencia = "UI-" + Date.now() + "-" + Math.floor(Math.random() * 9000 + 1000);
        var p = permisosVista();
        var ctx = {
            enLinea: navigator.onLine !== false,
            usuario: p.detalle || (api().usuarioActual && (api().usuarioActual() || {}).Title) || "",
            permisos: {
                disponible: p.disponible !== false,
                puedeGestionarMontajeYDesmontaje: p.puedeGestionarMontajeYDesmontaje === true,
                escrituraGlobal: p.escrituraGlobal !== false,
                soloVista: !!p.soloVista
            }
        };
        var engine = c.crearEngine(r);
        ui.error = "";
        engine.ejecutar(datos, ctx).then(function (res) {
            toast("Movimiento " + (res.movimiento ? res.movimiento.Title : "") + " registrado y verificado.", "ok");
            ui.abierto = false;
            ui.datos = null;
            if (root.RegistroDiario && typeof root.RegistroDiario.cerrarModalEstado === "function") {
                root.RegistroDiario.cerrarModalEstado();
            }
            if (root.RegistroDiario && typeof root.RegistroDiario.refrescarAsignaciones === "function") {
                root.RegistroDiario.refrescarAsignaciones();
            } else if (root.RegistroDiario && typeof root.RegistroDiario.recargar === "function") {
                root.RegistroDiario.recargar();
            }
        }).catch(function (err) {
            ui.error = "No se completo el movimiento: " + ((err && err.message) || err)
                + (err && err.operacionId ? " (#" + err.operacionId + ")" : "");
            htmlPanel();
        });
    }

    function enlazar() {
        var m = modal();
        if (!m || m.__rmEnlazado) return;
        m.__rmEnlazado = true;
        m.addEventListener("click", function (ev) {
            var t = ev.target;
            if (!t.closest) return;
            if (t.closest("[data-rm-cerrar]")) { cerrar(); return; }
            var cand = t.closest("[data-rm-cand]");
            if (cand) {
                var cod = cand.getAttribute("data-rm-cand");
                var obj = ui.candidatos.filter(function (x) { return x.bomba === cod; })[0];
                if (obj && obj.situacion === "montada_otra_linea") {
                    ui.seleccion = cod;
                    if (ui.modo !== "montaje" && ui.modo !== "traslado") ui.modo = "traslado";
                    ui.error = "La bomba " + cod + " se encuentra montada en " + obj.lineaId
                        + (obj.lineaNombre ? " (" + obj.lineaNombre + ")" : "") + ", tajo " + obj.tajo
                        + ". Para instalarla aqui es necesario gestionar su traslado.";
                    htmlPanel();
                    return;
                }
                ui.seleccion = cod;
                ui.error = "";
                htmlPanel();
                return;
            }
            if (t.closest("[data-rm-revisar]")) { revisar(); return; }
            if (t.closest("[data-rm-atras]")) {
                ui.modo = ui.borrador.tipoOperacion === "Desmontaje" ? "desmontaje"
                    : (ui.borrador.tipoOperacion === "Montaje" ? "montaje"
                        : (ui.borrador.tipoOperacion === "Traslado" ? "traslado" : "reemplazo"));
                ui.resumen = null; htmlPanel(); return;
            }
            if (t.closest("[data-rm-ejecutar]")) { ejecutar(); return; }
        });
        m.addEventListener("input", function (ev) {
            var t = ev.target;
            if (t && t.getAttribute && t.getAttribute("data-rm-consulta") !== null) {
                ui.consulta = t.value;
                ui.candidatos = clasificar(ui.modo === "montaje" ? ui.posicionVacante : null);
                var cont = m.querySelector(".rd-montaje-lista");
                if (cont) cont.outerHTML = selectorHtml();
            }
        });
        m.addEventListener("change", function (ev) {
            var t = ev.target;
            if (t && t.getAttribute && t.getAttribute("data-rm-f")) {
                ui.borrador[t.getAttribute("data-rm-f")] = t.value;
            }
        });
    }

    root.PanelMontaje = {
        abrir: abrir,
        cerrar: cerrar,
        permitido: permitido,
        activo: activo,
        __ui: ui
    };
})(typeof window !== "undefined" ? window : this);
