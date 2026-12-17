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
        posicion: null,
        contextoPosicion: null,
        tajoActual: "",
        datos: null,
        candidatos: [],
        consulta: "",
        seleccion: null,
        borrador: {},
        resumen: null,
        error: "",
        cargando: false,
        guardando: false,
        claveIdempotencia: "",
        posicionVacante: null
    };
    var DESTINOS = ["Otra linea o posicion", "Taller", "Almacen", "Sin asignacion"];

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
        return m.activo === true && m.migracionCompletada === true;
    }

    function cargarDatos(forzar) {
        if (ui.datos && !forzar) return Promise.resolve(ui.datos);
        var r = repo();
        if (!r) return Promise.reject(new Error("El servicio de movimientos no esta disponible."));
        ui.cargando = true;
        var todas = (typeof r.listarPosicionesTodas === "function")
            ? r.listarPosicionesTodas().catch(function () { return []; })
            : r.listarPosiciones().catch(function () { return []; });
        return Promise.all([
            r.listarMaestros().catch(function () { return []; }),
            r.listarPosiciones().catch(function () { return []; }),
            r.listarAsignaciones().catch(function () { return []; }),
            r.listarLineas().catch(function () { return []; }),
            todas
        ]).then(function (res) {
            ui.datos = {
                maestros: res[0] || [],
                posiciones: res[1] || [],
                asignaciones: res[2] || [],
                lineas: res[3] || [],
                posicionesTodas: res[4] || []
            };
            ui.cargando = false;
            return ui.datos;
        });
    }

    function filaDePosicion() {
        if (ui.posicion && ui.posicion._fila) return ui.posicion._fila;
        if (!ui.bomba) return null;
        var r = root.RegistroDiario;
        /* El contexto ya lo resolvio RegistroDiario al abrir el panel. */
        return null;
    }

    function posicionDeBomba(codigo) {
        if (ui.posicion) return ui.posicion;
        var c = txt(codigo).toUpperCase();
        if (!c) return null;
        var pos = (ui.datos && ui.datos.posiciones) || [];
        var asig = (ui.datos && ui.datos.asignaciones) || [];
        var a = asig.filter(function (x) {
            return txt(x.Bomba).toUpperCase() === c && txt(x.PosicionClave);
        })[0];
        var clave = a ? txt(a.PosicionClave).toUpperCase() : "";
        if (clave) {
            var porClave = pos.filter(function (p) {
                return txt(p.clavePosicion).toUpperCase() === clave;
            })[0];
            if (porClave) return porClave;
        }
        return pos.filter(function (p) {
            return txt(p.bombaInstalada).toUpperCase() === c;
        })[0] || null;
    }

    /* Maestro por codigo completo (incluye sufijos -1). */
    function buscarMaestro(codigo) {
        var c = txt(codigo).toLowerCase();
        if (!c) return null;
        return ((ui.datos && ui.datos.maestros) || []).filter(function (m) {
            var b = txt(m.Bomba).toLowerCase();
            var t = txt(m.Title).toLowerCase();
            return b === c || t === c || t === "bomba-" + c;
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
        var pos = posOverride || posicionDeBomba(ui.bomba && ui.bomba.codigo);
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
                + "con ese criterio. Solo se listan registros con codigo de bomba identificable; "
                + "los registros sin codigo o con identificador no numerico sin referencia se excluyen y se informan en el catalogo.</div>";
        }
        return '<div class="rd-montaje-lista">' + cands.map(function (x) {
            var datos = [x.modelo, x.tipoMotor, x.estacion].filter(Boolean).join(" · ");
            var linea = x.lineaNombre && x.lineaId
                ? (x.lineaId + " · " + x.lineaNombre)
                : (x.lineaId || x.lineaNombre || "");
            var ubic = [x.ubicacionTexto, linea ? "Línea " + linea : ""].filter(Boolean).join(" · ");
            if (!ubic) ubic = "Ubicación sin verificar";
            return '<button type="button" class="rd-montaje-cand is-' + esc(x.situacion) + '"'
                + ' data-rm-cand="' + esc(x.bomba) + '"'
                + (x.situacion === "bomba_actual" || x.situacion === "ubicacion_sin_verificar"
                    ? " disabled" : "") + ">"
                + '<div class="rd-montaje-cand-top"><b>' + esc(x.bomba) + "</b>"
                + '<span class="rd-montaje-cand-sit">' + esc(x.etiqueta) + "</span></div>"
                + '<div class="rd-montaje-cand-meta">' + esc(datos || "Sin datos tecnicos") + "</div>"
                + '<div class="rd-montaje-cand-ubi"><i class="fas fa-map-marker-alt" aria-hidden="true"></i> '
                + esc(ubic) + (x.fuente ? " · Fuente: " + esc(x.fuente) : "") + "</div>"
                + (x.discrepancia ? '<div class="rd-montaje-discrepancia">' + esc(x.discrepancia) + "</div>" : "")
                + "</button>";
        }).join("") + "</div>";
    }

    function opcionesHtml(lista, actual) {
        return lista.map(function (c) {
            return '<option value="' + esc(c) + '"' + (actual === c ? " selected" : "") + ">"
                + esc(c) + "</option>";
        }).join("");
    }

    function posicionesHtml(actual) {
        var pos = ((ui.datos && ui.datos.posiciones) || []).filter(function (p) {
            if (ui.modo === "montaje" && ui.posicionVacante
                && p.clavePosicion === ui.posicionVacante.clavePosicion) return false;
            return txt(p.clavePosicion);
        });
        return '<option value="">Selecciona posicion...</option>' + pos.map(function (p) {
            var etq = (p.clavePosicion || "") + " ? " + [p.tajo, p.lineaId, p.nivel].filter(Boolean).join(" / ")
                + (p.bombaInstalada ? " ? OCUPADA por " + p.bombaInstalada : " ? vacante");
            return '<option value="' + esc(p.clavePosicion) + '"' + (actual === p.clavePosicion ? " selected" : "") + ">"
                + esc(etq) + "</option>";
        }).join("");
    }

    function camposRetiro() {
        var cats = (core() && core().CONDICIONES) || ["Operativa", "Con falla", "Pendiente de diagnostico"];
        var b = ui.borrador || {};
        var dest = txt(b.destinoTipo || "");
        var html = '<div class="rd-montaje-grid">'
            + '<label class="rd-montaje-campo"><span>Condicion tecnica al retirar *</span><select data-rm-f="condicionRetiro">'
            + '<option value="">Selecciona...</option>' + opcionesHtml(cats, b.condicionRetiro) + "</select></label>"
            + '<label class="rd-montaje-campo"><span>Destino de la retirada *</span><select data-rm-f="destinoTipo">'
            + '<option value="">Selecciona...</option>' + opcionesHtml(DESTINOS, dest) + "</select></label>";
        var sel = ui.seleccion;
        if (sel && ui.modo !== "desmontaje") {
            var cand = (ui.candidatos || []).filter(function (x) { return x.bomba === sel; })[0];
            if (cand && cand.situacion === "montada_otra_linea") {
                html += '<label class="rd-montaje-campo rd-montaje-ancho"><span>Confirmacion de traslado</span>'
                    + '<label class="rd-montaje-check"><input type="checkbox" data-rm-f="trasladoConfirmado"'
                    + (b.trasladoConfirmado ? " checked" : "") + '> Confirmo el traslado de ' + esc(cand.bomba)
                    + ' desde ' + esc(cand.ubicacionTexto || cand.lineaId || "otra posicion")
                    + '. La posicion de origen quedara vacante.</label></label>';
            }
            if (cand && (cand.situacion === "taller" || cand.situacion === "almacen")) {
                html += '<label class="rd-montaje-campo"><span>Liberacion / aptitud para montaje *</span>'
                    + '<label class="rd-montaje-check"><input type="checkbox" data-rm-f="liberacionConfirmada"'
                    + (b.liberacionConfirmada ? " checked" : "") + '> Confirmo que la bomba esta liberada para montaje</label></label>'
                    + '<label class="rd-montaje-campo"><span>Responsable de la liberacion *</span>'
                    + '<input type="text" data-rm-f="liberacionResponsable" value="' + esc(b.liberacionResponsable || "") + '"></label>'
                    + '<label class="rd-montaje-campo"><span>Referencia u observacion de liberacion *</span>'
                    + '<input type="text" data-rm-f="liberacionReferencia" value="' + esc(b.liberacionReferencia || "") + '"></label>';
            }
        }
        if (dest === "Otra linea o posicion") {
            html += '<label class="rd-montaje-campo"><span>Posicion destino</span>'
                + '<select data-rm-f="posicionDestinoClave">' + posicionesHtml(b.posicionDestinoClave || "") + "</select></label>"
                + '<label class="rd-montaje-campo"><span>Confirmar montaje en esa posicion</span>'
                + '<label class="rd-montaje-check"><input type="checkbox" data-rm-f="montajeConfirmado"'
                + (b.montajeConfirmado ? " checked" : "") + '> Confirmo el montaje en la posicion destino</label></label>';
        } else if (dest === "Taller") {
            html += '<label class="rd-montaje-campo"><span>Nombre del taller *</span>'
                + '<input type="text" data-rm-f="destinoDetalle" value="' + esc(b.destinoDetalle || "") + '"></label>';
        } else if (dest === "Almacen") {
            html += '<label class="rd-montaje-campo"><span>Nombre o ubicacion del almacen / reserva *</span>'
                + '<input type="text" data-rm-f="destinoDetalle" value="' + esc(b.destinoDetalle || "") + '"></label>';
        } else if (dest === "Sin asignacion") {
            html += '<label class="rd-montaje-campo"><span>Ubicacion fisica *</span>'
                + '<input type="text" data-rm-f="destinoDetalle" value="' + esc(b.destinoDetalle || "") + '"></label>'
                + '<label class="rd-montaje-campo"><span>Ubicacion pendiente</span>'
                + '<label class="rd-montaje-check"><input type="checkbox" data-rm-f="ubicacionPendiente"'
                + (b.ubicacionPendiente ? " checked" : "") + '> Ubicacion pendiente de confirmar (exige observacion)</label></label>';
        }
        html += '<label class="rd-montaje-campo"><span>Motivo del movimiento *</span>'
            + '<input type="text" data-rm-f="motivoDescripcion" value="' + esc(b.motivoDescripcion || "") + '"></label>'
            + '<label class="rd-montaje-campo"><span>Fecha y hora efectiva *</span>'
            + '<input type="datetime-local" data-rm-f="fechaEfectiva" value="' + esc(b.fechaEfectiva || "") + '"></label>'
            + '<label class="rd-montaje-campo"><span>Referencia OT o documento</span>'
            + '<input type="text" data-rm-f="referenciaOT" value="' + esc(b.referenciaOT || "") + '"></label>'
            + '<label class="rd-montaje-campo rd-montaje-ancho"><span>Observaciones'
            + (b.condicionRetiro && /falla/i.test(b.condicionRetiro) ? " *" : "") + '</span>'
            + '<textarea rows="2" data-rm-f="observaciones">' + esc(b.observaciones || "") + "</textarea></label>"
            + "</div>";
        return html;
    }

    function contextoHtml() {
        var pos = ui.modo === "montaje" ? ui.posicionVacante : ui.posicion;
        var b = ui.bomba || null;
        var m = b ? buscarMaestro(b.codigoCompleto || b.codigo) : null;
        var est = pos ? txt(pos.estacionBombeo || pos.estacionBombeo) : "";
        var html = '<div class="rd-montaje-contexto">';
        if (ui.modo === "montaje") {
            html += "<span>Posicion vacante: <b>" + esc(pos ? (pos.clavePosicion || pos.claveGuardada || "") : "") + "</b>"
                + (pos ? " ? " + esc([pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" / ")) : "") + "</span>";
        } else if (b) {
            html += "<span>Bomba actual: <b>" + esc(b.codigoCompleto || b.codigo) + "</b>"
                + (pos ? " ? " + esc([pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" / ")) : "")
                + (pos && pos.estacionBombeo ? " ? " + esc(pos.estacionBombeo) : "")
                + (m ? " ? " + esc([m.ModeloBomba, m.TipoMotor].filter(Boolean).join(" ? ")) : "")
                + (b.estado ? " ? Estado previo: " + esc(etiquetaEstadoVisible(b.estado)) : "")
                + "</span>";
        }
        if (ui.contextoPosicion && !ui.contextoPosicion.ok) {
            html += '<div class="rd-montaje-discrepancia">' + esc(ui.contextoPosicion.motivo || "")
                + "</div>";
        }
        html += "</div>";
        return html;
    }
    function etiquetaEstadoVisible(v) {
        var s = txt(v);
        return s || "Sin dato";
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
            cuerpo += contextoHtml()
                + '<div class="rd-montaje-buscador">'
                + '<input type="search" data-rm-consulta value="' + esc(ui.consulta)
                + '" placeholder="Buscar por codigo, parcial, modelo o estacion...">'
                + "</div>"
                + selectorHtml()
                + (ui.seleccion ? camposRetiro() : "");
            if (ui.seleccion) {
                pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-cerrar>Cancelar</button>'
                    + '<button type="button" class="rd-btn rd-btn-primario" data-rm-revisar>Revisar movimiento</button>';
            }
        } else if (ui.modo === "desmontaje") {
            cuerpo = contextoHtml() + camposRetiro();
            pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-cerrar>Cancelar</button>'
                + '<button type="button" class="rd-btn rd-btn-primario" data-rm-revisar>Revisar desmontaje</button>';
        } else if (ui.modo === "resumen") {
            cuerpo = resumenHtml();
            pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-atras>Volver</button>'
                + '<button type="button" class="rd-btn rd-btn-primario" data-rm-ejecutar'
                + (activo() && permitido() && !ui.guardando ? "" : " disabled") + ">"
                + (ui.guardando ? "Guardando..." : "Confirmar y guardar") + "</button>";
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
        var pos = r.posicion || (ui.posicionVacante || ui.posicion);
        var extraVacia = "";
        if (d.tipoOperacion === "Traslado" && d.posicionOrigenClave) {
            extraVacia = "Origen queda vacante: " + d.posicionOrigenClave;
        }
        if (d.tipoOperacion === "Desmontaje" && d.posicionDestinoClave) {
            extraVacia = "La bomba se envia a " + d.posicionDestinoClave + " (montaje pendiente de confirmar).";
        }
        if (d.tipoOperacion === "Reemplazo" && d.posicionDestinoClave) {
            extraVacia = "La bomba retirada se envia a " + d.posicionClave + ".";
        }
        var cajaRet = '<div class="rd-montaje-caja rd-montaje-retirada"><span>BOMBA RETIRADA</span>'
            + (ret ? "<b>" + esc(ret.bomba) + "</b><small>Modelo: " + esc(ret.modelo || "Sin dato")
                + "</small><small>Tipo de motor: " + esc(ret.tipoMotor || "Sin dato")
                + (ret.motor && !/^\d+$/.test(String(ret.motor)) ? " ? " + esc(ret.motor) : "")
                + "</small><small>Condicion: " + esc(d.condicionRetiro || "-")
                + "</small><small>Destino: " + esc([d.destinoTipo, d.destinoDetalle || d.destinoEstacion].filter(Boolean).join(" ? ") || "-")
                + "</small>" : '<b>Sin retirada</b><small>Posicion vacante</small>') + "</div>";
        var cajaIns = '<div class="rd-montaje-caja rd-montaje-instalada"><span>BOMBA INSTALADA</span>'
            + (ins ? "<b>" + esc(ins.bomba) + "</b><small>Modelo: " + esc(ins.modelo || "Sin dato")
                + "</small><small>Tipo de motor: " + esc(ins.tipoMotor || "Sin dato")
                + (ins.motor && !/^\d+$/.test(String(ins.motor)) ? " ? " + esc(ins.motor) : "")
                + "</small><small>Estado posterior: En proceso</small>"
                + (ins.origen ? "<small>Origen: " + esc(ins.origen) + "</small>" : "")
                : '<b>Sin bomba</b><small>La posicion queda vacante</small>') + "</div>";
        var lineas = '<div class="rd-montaje-resumen-lineas">'
            + '<div><span>Operacion</span><b>' + esc(d.tipoOperacion) + "</b></div>"
            + '<div><span>Posicion</span><b>' + esc(pos ? (pos.clavePosicion || "") : (d.posicionClave || "")) + "</b></div>"
            + '<div><span>Tajo / Linea / Nivel</span><b>' + esc([pos && pos.tajo || d.tajo, pos && pos.lineaId || d.lineaId, pos && pos.nivel || d.nivel].filter(Boolean).join(" / ") || "-") + "</b></div>"
            + (d.posicionDestinoClave && d.tipoOperacion === "Traslado"
                ? '<div><span>Posicion destino</span><b>' + esc(d.posicionDestinoClave) + "</b></div>" : "")
            + '<div><span>Motivo</span><b>' + esc(d.motivoDescripcion || "-") + "</b></div>"
            + '<div><span>Observaciones</span><b>' + esc(d.observaciones || "-") + "</b></div>"
            + '<div><span>Referencia OT</span><b>' + esc(d.referenciaOT || "-") + "</b></div>"
            + '<div><span>Fecha efectiva</span><b>' + esc(bonitoFecha(d.fechaEfectiva)) + "</b></div>"
            + '<div><span>Usuario responsable</span><b>' + esc(usuarioVista()) + "</b></div>"
            + (d.requiereTraslado ? '<div><span>Traslado confirmado</span><b>' + (d.trasladoConfirmado ? "Si" : "No") + "</b></div>" : "")
            + (d.vieneDeTaller ? '<div><span>Liberacion</span><b>' + (d.liberacionConfirmada ? "Confirmada" : "No") + "</b></div>" : "")
            + "</div>";
        return '<div class="rd-montaje-flujo">' + cajaRet
            + '<div class="rd-montaje-flecha"><i class="fas fa-long-arrow-alt-right"></i></div>'
            + cajaIns + "</div>" + lineas
            + (extraVacia ? '<div class="rd-montaje-aviso">' + esc(extraVacia) + "</div>" : "");
    }
    function bonitoFecha(v) {
        var s = txt(v);
        if (!s) return "-";
        return s.replace("T", " ");
    }
    function usuarioVista() {
        var p = permisosVista();
        return txt(p.detalle || p.usuario || (api().usuarioActual && (api().usuarioActual() || {}).Title) || "Sesion actual");
    }

    function abrir(opcion) {
        if (!permitido()) return;
        opcion = opcion || {};
        ui.modo = opcion.modo || "reemplazo";
        ui.bomba = opcion.bomba || null;
        ui.posicion = opcion.posicion || null;
        ui.contextoPosicion = opcion.contextoPosicion || null;
        ui.tajoActual = opcion.tajoActual || "";
        ui.posicionVacante = ui.modo === "montaje" ? (opcion.posicion || null) : null;
        ui.seleccion = null;
        ui.borrador = {};
        ui.resumen = null;
        ui.error = "";
        ui.consulta = "";
        ui.guardando = false;
        ui.claveIdempotencia = "";
        ui.abierto = true;
        /* Fecha y hora efectiva precargada con el instante actual. */
        var ahora = new Date();
        function dos(n) { return (n < 10 ? "0" : "") + n; }
        ui.borrador.fechaEfectiva = ahora.getFullYear() + "-" + dos(ahora.getMonth() + 1)
            + "-" + dos(ahora.getDate()) + "T" + dos(ahora.getHours()) + ":" + dos(ahora.getMinutes());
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

    function problemasDePosicion() {
        if (ui.modo === "montaje") {
            if (!ui.posicionVacante) return "No se pudo resolver la posicion vacante seleccionada.";
            if (!txt(ui.posicionVacante.claveGuardada) && !txt(ui.posicionVacante.clavePosicion)) {
                return "La posicion no tiene ClavePosicion: no esta migrada y no admite movimientos.";
            }
            return "";
        }
        if (ui.contextoPosicion && !ui.contextoPosicion.ok) {
            return (ui.contextoPosicion.motivo || "No se pudo resolver la posicion de la bomba.")
                + " Revisa BomEstaciones antes de confirmar.";
        }
        if (!ui.posicion) return "No se encontro la posicion real en BomEstaciones para esta bomba.";
        if (!txt(ui.posicion.claveGuardada)) {
            return "La posicion " + (ui.posicion.titulo || "") + " no tiene ClavePosicion: no esta migrada. No se pueden guardar movimientos sobre ella.";
        }
        return "";
    }

    function revisionPrevia() {
        var c = core();
        var d = Object.assign({}, ui.borrador);
        var p = problemasDePosicion();
        if (p) throw Object.assign(new Error(p), { ui: true });
        var sel = ui.seleccion;
        var cand = sel ? ui.candidatos.filter(function (x) { return x.bomba === sel; })[0] : null;
        var pos = ui.modo === "montaje" ? ui.posicionVacante : ui.posicion;
        if (ui.modo !== "desmontaje") {
            if (!cand) throw Object.assign(new Error("Selecciona una bomba del maestro tecnico."), { ui: true });
            if (cand.situacion === "bomba_actual") {
                throw Object.assign(new Error("No puedes usar la bomba actual como reemplazo."), { ui: true });
            }
            if (cand.situacion === "ubicacion_sin_verificar") {
                throw Object.assign(new Error("La ubicacion de esta bomba no esta verificada. No se puede usar como candidata hasta confirmar donde esta instalada."), { ui: true });
            }
            if (cand.situacion === "montada_misma_linea") {
                throw Object.assign(new Error("La bomba ya esta montada en esta linea. No se permite duplicar el montaje."), { ui: true });
            }
            if (cand.situacion === "montada_otra_linea" && ui.modo !== "traslado") {
                ui.modo = "traslado";
            }
        }
        var clavePos = pos.clavePosicion || pos.clavePosicion;
        d.posicionClave = txt(clavePos);
        d.posicionOrigenClave = d.posicionClave;
        d.tajo = pos.tajo || d.tajo;
        d.lineaId = pos.lineaId || d.lineaId;
        d.nivel = pos.nivel != null ? String(pos.nivel) : "";
        d.estacionBombeo = pos.estacionBombeo || "";
        d.estadoOperativoPrevio = ui.bomba && ui.bomba.estado ? String(ui.bomba.estado) : "";
        d.estadoOperativoFecha = (ui.bomba && ui.bomba.estadoFecha) || "";
        if (ui.modo === "montaje") {
            d.tipoOperacion = "Montaje";
            d.bombaInstalada = sel;
            d.bombaRetirada = "";
        } else if (ui.modo === "desmontaje") {
            d.tipoOperacion = "Desmontaje";
            d.bombaRetirada = ui.bomba.codigo;
            d.bombaInstalada = "";
        } else if (ui.modo === "traslado") {
            d.tipoOperacion = "Traslado";
            d.bombaInstalada = sel;
            d.bombaRetirada = pos ? (pos.bombaInstalada || "") : (ui.bomba.codigo || "");
            var posOrigenClave = cand && cand.posicion ? cand.posicion : "";
            d.posicionOrigenClave = posOrigenClave || "EXTERNA";
            d.posicionDestinoClave = txt(clavePos);
            d.origenExterno = !posOrigenClave;
            d.requiereTraslado = true;
            d.trasladoConfirmado = d.trasladoConfirmado === true;
            if (!posOrigenClave) {
                /* Si viene del maestro pero no hay posicion gestionada, el
                   origen es externo: debe confirmarlo el responsable. */
                d.origenExterno = true;
            }
            if (cand && cand.fuente === "maestro") d.origenExterno = true;
            d.origenBombaInstalada = cand ? (cand.ubicacionTexto || cand.ubicacionMaestro || "") : "";
            if (!pos.bombaInstalada) {
                d.bombaRetirada = "";
            }
        } else {
            d.tipoOperacion = "Reemplazo";
            d.bombaRetirada = ui.bomba.codigo;
            d.bombaInstalada = sel;
            if (cand && cand.situacion === "montada_otra_linea") {
                d.requiereTraslado = true;
                d.posicionOrigenClave = cand.posicion || "";
                d.origenExterno = !cand.posicion;
            }
        }
        if (cand) {
            d.condicionEntrante = cand.condicion || "";
            d.vieneDeTaller = cand.situacion === "taller" || cand.situacion === "almacen";
            d.origenBombaInstalada = cand.ubicacionTexto || "";
        }
        if (d.destinoTipo === "Otra linea o posicion" && d.posicionDestinoClave) {
            d.montajeConfirmado = d.montajeConfirmado === true;
        }
        if (c && typeof c.validarRetiro === "function"
            && (d.tipoOperacion === "Desmontaje" || d.tipoOperacion === "Reemplazo"
                || (d.tipoOperacion === "Traslado" && d.bombaRetirada))) {
            try { c.validarRetiro(d); } catch (err) { throw Object.assign(err, { ui: true }); }
        }
        if (d.tipoOperacion === "Traslado" || d.tipoOperacion === "Reemplazo") {
            if (d.requiereTraslado && d.trasladoConfirmado !== true) {
                throw Object.assign(new Error("Confirma explicitamente el traslado de la bomba desde su posicion de origen."), { ui: true });
            }
        }
        /* Merge: lo digitado se conserva; solo se sobrescribe lo que el
           calculo de la operacion determina. Asi "Volver" no pierde datos. */
        ui.borrador = Object.assign({}, ui.borrador, d);
        var ret = d.bombaRetirada ? buscarMaestro(d.bombaRetirada) : null;
        var ins = d.bombaInstalada ? buscarMaestro(d.bombaInstalada) : null;
        var extra = {};
        try { extra = JSON.parse((pos && pos.__extra) || "{}"); } catch (e) { extra = {}; }
        ui.resumen = {
            datos: d,
            posicion: pos,
            retirada: ret ? { bomba: d.bombaRetirada, modelo: ret.ModeloBomba, motor: ret.Motor,
                tipoMotor: ret.TipoMotor, condicion: d.condicionRetiro || "",
                destino: d.destinoTipo || "", detalle: d.destinoDetalle || d.destinoEstacion || "" }
                : (d.bombaRetirada ? { bomba: d.bombaRetirada, modelo: "", motor: "",
                    condicion: d.condicionRetiro || "", destino: d.destinoTipo || "", detalle: "" } : null),
            instalada: ins ? { bomba: d.bombaInstalada, modelo: ins.ModeloBomba, motor: ins.Motor,
                tipoMotor: ins.TipoMotor, origen: cand ? (cand.ubicacionTexto || "") : (d.origenBombaInstalada || "") } : null,
            avisoTraslado: (cand && cand.requiereTraslado)
                ? (cand.lineaId + (cand.lineaNombre ? " ? " + cand.lineaNombre : "")) : ""
        };
        ui.modo = "resumen";
        ui.error = "";
    }

    function revisar() {
        leerCampos();
        try {
            revisionPrevia();
            htmlPanel();
        } catch (e) {
            ui.error = (e && e.message) || String(e);
            htmlPanel();
        }
    }

    function ejecutar() {
        if (ui.guardando) return;
        if (!permitido()) { ui.error = "Tu rol ya no tiene permiso para gestionar montaje y desmontaje."; htmlPanel(); return; }
        if (!activo()) { ui.error = "El modulo de movimientos esta desactivado en configuracion."; htmlPanel(); return; }
        if (navigator.onLine === false) { ui.error = "Sin conexion: los movimientos solo se ejecutan en linea."; htmlPanel(); return; }
        var c = core(), r = repo();
        var datos = Object.assign({}, ui.resumen && ui.resumen.datos ? ui.resumen.datos : ui.borrador);
        if (!ui.claveIdempotencia) {
            ui.claveIdempotencia = "UI-" + Date.now() + "-" + Math.floor(Math.random() * 9000 + 1000);
        }
        datos.claveIdempotencia = ui.claveIdempotencia;
        var p = permisosVista();
        var ctx = {
            enLinea: navigator.onLine !== false,
            usuario: p.detalle || (api().usuarioActual && (api().usuarioActual() || {}).Title) || "",
            migracionCompletada: true,
            permisos: {
                disponible: p.disponible !== false,
                puedeGestionarMontajeYDesmontaje: p.puedeGestionarMontajeYDesmontaje === true,
                escrituraGlobal: p.escrituraGlobal !== false,
                soloVista: !!p.soloVista
            }
        };
        var engine = c.crearEngine(r);
        ui.error = "";
        ui.guardando = true;
        var btn = modal() ? modal().querySelector("[data-rm-ejecutar]") : null;
        if (btn) { btn.disabled = true; btn.textContent = "Guardando..."; }
        engine.ejecutar(datos, ctx).then(function (res) {
            ui.guardando = false;
            if (!res || res.ok === false) {
                throw Object.assign(new Error((res && res.movimiento && res.movimiento.DetalleResultado)
                    || "El movimiento no quedo verificado."), { operacionId: res && res.movimiento && res.movimiento.Title });
            }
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
            ui.guardando = false;
            if (btn) { btn.disabled = false; btn.textContent = "Confirmar y guardar"; }
            ui.error = "No se completo el movimiento: " + ((err && err.message) || err)
                + (err && err.operacionId ? " (#" + err.operacionId + ")" : "")
                + (err && err.recuperable ? " Puedes reintentar la misma operacion sin duplicarla." : "");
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
                if (obj && obj.situacion === "bomba_actual") {
                    ui.error = "No puedes seleccionar la bomba actual como bomba entrante.";
                    htmlPanel(); return;
                }
                if (obj && obj.situacion === "ubicacion_sin_verificar") {
                    ui.error = "La ubicación de la bomba " + cod + " no está verificada; no se ofrece como disponible.";
                    htmlPanel();
                    return;
                }
                if (obj && obj.situacion === "montada_otra_linea") {
                    ui.seleccion = cod;
                    if (ui.modo !== "montaje" && ui.modo !== "traslado") ui.modo = "traslado";
                    ui.error = "La bomba " + cod + " se encuentra montada en "
                        + (obj.ubicacionLocal || obj.lineaId || "otra posición")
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
            var campoInput = t && t.getAttribute && t.getAttribute("data-rm-f");
            if (campoInput) ui.borrador[campoInput] = t.value;
        });
        m.addEventListener("change", function (ev) {
            var t = ev.target;
            if (!t || !t.getAttribute) return;
            var campo = t.getAttribute("data-rm-f");
            if (!campo) return;
            if (t.type === "checkbox") {
                ui.borrador[campo] = !!t.checked;
            } else {
                ui.borrador[campo] = t.value;
            }
            if (campo === "destinoTipo") {
                /* Limpiar valores ocultos de una seleccion anterior. */
                ui.borrador.posicionDestinoClave = "";
                ui.borrador.destinoDetalle = "";
                ui.borrador.destinoEstacion = "";
                ui.borrador.montajeConfirmado = false;
                ui.borrador.ubicacionPendiente = false;
                htmlPanel();
            } else if (campo === "condicionRetiro" || campo === "trasladoConfirmado"
                || campo === "liberacionConfirmada" || campo === "ubicacionPendiente") {
                htmlPanel();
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
