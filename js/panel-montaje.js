    /* ============================================================================
       PANEL CONTEXTUAL DE MONTAJE / DESMONTAJE (COMPACTO)
       ----------------------------------------------------------------------------
       Se abre EXCLUSIVAMENTE desde Registro-Diario.aspx en modo cambio de estado.

       LO QUE SE PIDE (y nada mas)
         Reemplazar:  bomba que se instala + destino de la retirada +
                      ubicacion correspondiente + comentario opcional.
         Desmontar:   destino + ubicacion + comentario opcional.

       LO QUE NO SE PIDE (se conserva en auditoria, no se inventa)
         Modelo, motor, ESTA, POS, estado previo, condicion tecnica, motivo
         del movimiento, aptitud, fecha editable, OT, responsable manual.

       REGLAS
         · Al elegir la entrante se oculta el buscador y se muestra su codigo
           con «Cambiar selección»; se conservan los demas datos.
         · Una entrante MONTADA en otra posición BLOQUEA el reemplazo: hay que
           registrar antes su desmontaje en el origen.
         · En un reemplazo la entrante queda OPERATIVA (no «En proceso»).
         · Los errores se muestran junto al campo concreto.

       Este archivo se publica con BOM: SharePoint sirve los .js sin cabecera
       `charset` y, sin BOM, los acentos se ven como '?'.
       ============================================================================ */
    (function (root) {
    "use strict";

    var ui = {
        abierto: false,
        modo: "",
        bomba: null,
        posicion: null,
        contextoPosicion: null,
        datos: null,
        candidatos: [],
        consulta: "",
        seleccion: null,
        borrador: {},
        resumen: null,
        error: "",
        errorCampo: "",
        cargando: false,
        guardando: false,
        claveIdempotencia: "",
        posicionVacante: null,
        mostrarBuscador: true,
        reservaEntrante: null
    };

    var DESTINOS = ["Taller", "Almacen", "Otra linea o posicion", "Sin asignacion"];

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
    function cfg() { return (root.CONFIG || {}); }
    function cfgMontaje() {
        var c = cfg();
        return c.montaje || (c.sharePoint && c.sharePoint.montaje) || {};
    }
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
        var m = cfgMontaje();
        return m.activo === true && m.migracionCompletada === true;
    }

    /* ---------- USUARIO DE SESION ---------- */
    function usuarioSesion() {
        var p = permisosVista();
        var nombre = txt(p.detalle || p.usuario);
        var identificador = "";
        try {
            var u = api().usuarioActual && api().usuarioActual();
            if (u) {
                nombre = nombre || txt(u.Title);
                identificador = txt(u.Email || u.LoginName);
            }
        } catch (e) { /* noop */ }
        return { nombre: nombre || "Usuario de la sesión", identificador: identificador,
            fecha: new Date().toISOString() };
    }

    /* ---------- DATOS ---------- */
    function cargarDatos(forzar) {
        if (ui.datos && !forzar) return Promise.resolve(ui.datos);
        var r = repo();
        if (!r) return Promise.reject(new Error("El servicio de movimientos no está disponible."));
        ui.cargando = true;
        return Promise.all([
            r.listarMaestros().catch(function () { return []; }),
            r.listarPosiciones().catch(function () { return []; }),
            r.listarAsignaciones().catch(function () { return []; }),
            r.listarLineas().catch(function () { return []; })
        ]).then(function (res) {
            ui.datos = { maestros: res[0] || [], posiciones: res[1] || [],
                asignaciones: res[2] || [], lineas: res[3] || [] };
            ui.cargando = false;
            return ui.datos;
        });
    }

    function candidatasDe() {
        var c = core();
        if (!c || !c.crearEngine) return [];
        var eng = c.crearEngine(repo());
        return eng.clasificarCandidatos({
            maestros: ui.datos.maestros,
            posiciones: ui.datos.posiciones,
            asignaciones: ui.datos.asignaciones,
            lineas: ui.datos.lineas,
            consulta: ui.consulta,
            bombaActual: ui.modo === "montaje" ? "" : (ui.bomba && ui.bomba.codigo),
            tajoDestino: ui.posicion && ui.posicion.tajo,
            lineaDestino: ui.posicion && ui.posicion.lineaId,
            posicionDestino: ui.posicion && ui.posicion.clavePosicion
        });
    }
    function candidataActual() {
        if (!ui.seleccion) return null;
        return (ui.candidatos || []).filter(function (x) {
            return x.bomba === ui.seleccion;
        })[0] || null;
    }

    /* ---------- LIMPIEZA POR CAMBIO DE ENTRANTE ----------
       Se borra lo que era especifico de la entrante anterior. Los datos de
       la bomba RETIRADA y el destino elegido se conservan. */
    function limpiarEstadoDeEntrante() {
        var b = ui.borrador || {};
        ["tipoOperacion", "bombaInstalada", "posicionOrigenClave", "posicionDestinoClave",
            "posicionRetiradaDestino", "requiereTraslado", "trasladoConfirmado",
            "origenExterno", "origenBombaInstalada", "vieneDeTaller",
            "liberacionConfirmada", "aptitudConfirmada", "condicionEntrante",
            "ubicacionPendiente", "origenPendienteConfirmado"
        ].forEach(function (k) { delete b[k]; });
        ui.borrador = b;
        ui.resumen = null;
        ui.error = "";
        ui.errorCampo = "";
    }

    /* ---------- SELECTORES DE DESTINO ---------- */
    function ubicacionesCatalogo() {
        /* Solo se ofrecen ubicaciones de un CATALOGO VERIFICADO. No hay
           catalogo de talleres/almacenes: se escribe el nombre. Nunca se
           inventan nombres ni se convierten textos de prueba en catalogo. */
        var cfgM = cfgMontaje();
        var lista = (cfgM.ubicaciones && cfgM.ubicaciones.almacenTaller) || [];
        return lista.map(function (x) { return txt(x); }).filter(Boolean);
    }
    function tajosDisponibles() {
        var out = [], vistos = {};
        (ui.datos && ui.datos.posiciones || []).forEach(function (p) {
            var t = txt(p.tajo);
            if (!t || vistos[t.toUpperCase()]) return;
            vistos[t.toUpperCase()] = true;
            out.push(t);
        });
        return out.sort();
    }
    function lineasDeTajo(tajo) {
        var t = txt(tajo).toUpperCase(), out = [], vistos = {};
        (ui.datos && ui.datos.posiciones || []).forEach(function (p) {
            if (t && txt(p.tajo).toUpperCase() !== t) return;
            var l = txt(p.lineaId);
            if (!l || vistos[l.toUpperCase()]) return;
            vistos[l.toUpperCase()] = true;
            out.push(l);
        });
        return out.sort();
    }
    function posicionesDeLinea(tajo, linea) {
        var t = txt(tajo).toUpperCase(), l = txt(linea).toUpperCase();
        return (ui.datos && ui.datos.posiciones || []).filter(function (p) {
            return (!t || txt(p.tajo).toUpperCase() === t) && (!l || txt(p.lineaId).toUpperCase() === l);
        });
    }
    function etiquetaPosicion(p) {
        return txt(p.clavePosicion) + " | " + [p.tajo, p.lineaId, p.nivel].filter(Boolean).join(" | ")
            + (p.bombaInstalada ? " (ocupada por " + p.bombaInstalada + ")" : " (vacante)");
    }

    /* ---------- CAMPOS ---------- */
    function campoError(nombre) {
        return ui.errorCampo === nombre
            ? '<div class="rd-montaje-error-campo">' + esc(ui.error) + "</div>" : "";
    }

    function selectorDestino() {
        var b = ui.borrador || {};
        var dest = txt(b.destinoTipo);
        var html = "";
        if (dest === "Taller" || dest === "Almacen") {
            var catalogo = ubicacionesCatalogo();
            /* Si NO hay catalogo verificado, el nombre va DIRECTO en un campo
               unico: el selector anterior solo ofrecia "Otra ubicacion" y
               hacia el formulario inestable sin aportar nada. */
            if (catalogo.length) {
                html += '<label class="rd-montaje-campo"><span>Ubicación *</span>'
                    + '<select data-rm-f="destinoUbicacion"><option value="">Selecciona...</option>'
                    + catalogo.map(function (u) {
                        return '<option value="' + esc(u) + '"' + (b.destinoUbicacion === u ? " selected" : "") + ">"
                            + esc(u) + "</option>";
                    }).join("")
                    + '<option value="Otra"' + (b.destinoUbicacion === "Otra" ? " selected" : "") + ">Otra</option>"
                    + "</select></label>";
            }
            html += '<label class="rd-montaje-campo"><span>Nombre de '
                + (dest === "Taller" ? "taller" : "almacen") + " *</span>"
                + '<input type="text" data-rm-f="destinoDetalle" value="' + esc(b.destinoDetalle || "") + '">'
                + campoError("destinoDetalle") + "</label>";
        } else if (dest === "Otra linea o posicion") {
            html += '<label class="rd-montaje-campo"><span>Tajo de destino *</span>'
                + '<select data-rm-f="destinoTajo"><option value="">Selecciona...</option>'
                + tajosDisponibles().map(function (t) {
                    return '<option value="' + esc(t) + '"' + (b.destinoTajo === t ? " selected" : "") + ">"
                        + esc(t) + "</option>";
                }).join("") + "</select>" + campoError("destinoTajo") + "</label>";
            if (txt(b.destinoTajo)) {
                html += '<label class="rd-montaje-campo"><span>Línea de destino *</span>'
                    + '<select data-rm-f="destinoLinea"><option value="">Selecciona...</option>'
                    + lineasDeTajo(b.destinoTajo).map(function (l) {
                        return '<option value="' + esc(l) + '"' + (b.destinoLinea === l ? " selected" : "") + ">"
                            + esc(l) + "</option>";
                    }).join("") + "</select>" + campoError("destinoLinea") + "</label>";
            }
            if (txt(b.destinoTajo) && txt(b.destinoLinea)) {
                html += '<label class="rd-montaje-campo"><span>Posición de destino *</span>'
                    + '<select data-rm-f="posicionDestinoClave"><option value="">Selecciona...</option>'
                    + posicionesDeLinea(b.destinoTajo, b.destinoLinea).map(function (p) {
                        return '<option value="' + esc(p.clavePosicion) + '"'
                            + (b.posicionDestinoClave === p.clavePosicion ? " selected" : "") + ">"
                            + esc(etiquetaPosicion(p)) + "</option>";
                    }).join("") + "</select>" + campoError("posicionDestinoClave") + "</label>";
            }
            var sel = (ui.datos && ui.datos.posiciones || []).filter(function (p) {
                return txt(p.clavePosicion) === txt(b.posicionDestinoClave);
            })[0];
            if (sel) {
                html += '<div class="rd-montaje-nota">Destino previsto: ' + esc(etiquetaPosicion(sel))
                    + ". Registrar el destino NO es confirmar otro montaje.</div>";
            }
        } else if (dest === "Sin asignacion") {
            html += '<label class="rd-montaje-campo"><span>Ubicación conocida</span>'
                + '<input type="text" data-rm-f="destinoDetalle" value="' + esc(b.destinoDetalle || "")
                + '" placeholder="Solo si la conoces">' + campoError("destinoDetalle") + "</label>"
                + '<label class="rd-montaje-campo"><span>Ubicación pendiente</span>'
                + '<label class="rd-montaje-check"><input type="checkbox" data-rm-f="ubicacionPendiente"'
                + (b.ubicacionPendiente ? " checked" : "") + '> No se conoce todavia</label></label>';
        }
        return html;
    }

    function camposDestino() {
        var b = ui.borrador || {};
        var dest = txt(b.destinoTipo);
        var html = '<div class="rd-montaje-grid">'
            + '<label class="rd-montaje-campo"><span>¿Dónde queda la retirada? *</span>'
            + '<select data-rm-f="destinoTipo"><option value="">Selecciona...</option>'
            + DESTINOS.map(function (d) {
                return '<option value="' + esc(d) + '"' + (dest === d ? " selected" : "") + ">"
                    + esc(d) + "</option>";
            }).join("") + "</select>" + campoError("destinoTipo") + "</label>"
            + selectorDestino()
            + '<label class="rd-montaje-campo rd-montaje-ancho"><span>Comentario (opcional)</span>'
            + '<textarea rows="2" data-rm-f="observaciones">' + esc(b.observaciones || "") + "</textarea></label>"
            + "</div>";
        return html;
    }

    /* ---------- RESERVA DE LA ENTRANTE (SOLO LECTURA) ----------
       Se consulta al seleccionar la entrante y se vuelve a consultar a
       pedido del usuario. Una reserva AJENA no se libera nunca: solo se
       informa. */
    function consultarReservaEntrante(codigo) {
        var r = repo();
        if (!r || typeof r.consultarReserva !== "function" || !codigo) {
            return Promise.resolve(null);
        }
        return r.consultarReserva(codigo).then(function (res) {
            ui.reservaEntrante = (res && res.reservada)
                ? { bomba: codigo, operacion: res.operacion || "" }
                : null;
            return ui.reservaEntrante;
        }).catch(function () {
            ui.reservaEntrante = null;
            return null;
        });
    }

    /* ---------- AVISO DE ENTRANTE RESERVADA ---------- */
    function avisoReserva() {
        var res = ui.reservaEntrante;
        if (!res) return "";
        return '<div class="rd-montaje-aviso rd-montaje-bloqueo">'
            + '<i class="fas fa-lock" aria-hidden="true"></i><div>'
            + "<b>La bomba " + esc(res.bomba) + " está reservada"
            + (res.operacion ? " por la operación " + esc(res.operacion) : " por otra operación")
            + ".</b> No se puede usar en este movimiento hasta que esa operación "
            + "se cierre. La reserva no se libera desde aquí."
            + '<div class="rd-montaje-acciones-origen">'
            + '<button type="button" class="rd-montaje-btn" data-rm-revisar-reserva>'
            + '<i class="fas fa-sync" aria-hidden="true"></i> Actualizar comprobación</button>'
            + "</div></div></div>";
    }

    /* ---------- TARJETA DE LA ENTRANTE ---------- */
    function tarjetaEntrante() {
        var c = candidataActual();
        if (!c) return "";
        return '<div class="rd-montaje-entrante">'
            + '<div class="rd-montaje-entrante-cab"><span>Bomba que entra</span>'
            + '<button type="button" class="rd-montaje-btn-cambiar" data-rm-cambiar>'
            + '<i class="fas fa-undo" aria-hidden="true"></i> Cambiar selección</button></div>'
            + '<div class="rd-montaje-entrante-ficha">'
            + '<div><span>Código</span><b>' + esc(c.bomba) + "</b></div>"
            + '<div><span>Ubicación</span><b>' + esc(c.ubicacionTexto || "Sin verificar") + "</b></div>"
            + "</div></div>";
    }

    /* ---------- AVISO DE ENTRANTE MONTADA ---------- */
    function avisoEntrante() {
        var c = candidataActual();
        if (!c) return "";
        if (c.situacion === "montada_otra_linea") {
            var origen = [c.tajo, c.lineaId, c.posicion].filter(Boolean).join(" | ");
            return '<div class="rd-montaje-aviso rd-montaje-bloqueo">'
                + '<i class="fas fa-lock" aria-hidden="true"></i><div>'
                + "<b>Esta bomba está instalada en " + esc(origen || "otra posición")
                + ".</b> Registra primero su desmontaje."
                + (c.posicion && c.fuente === "local"
                    ? '<div class="rd-montaje-acciones-origen">'
                        + '<button type="button" class="rd-montaje-btn" data-rm-ir-origen="'
                        + esc(c.posicion) + '">'
                        + '<i class="fas fa-arrow-left" aria-hidden="true"></i> Ir a desmontar en origen</button>'
                        + "</div>"
                    : '<div class="rd-montaje-nota">Su ubicacion procede del maestro. Verifica o '
                        + "regulariza la asignacion por el procedimiento autorizado.</div>")
                + "</div></div>";
        }
        if (c.situacion === "ubicacion_sin_verificar") {
            return '<div class="rd-montaje-aviso rd-montaje-bloqueo">'
                + '<i class="fas fa-question-circle" aria-hidden="true"></i><div><b>Asignación por verificar.</b> '
                + esc(c.discrepancia || "No se conoce dónde está esta bomba.")
                + " No se asume que este disponible.</div></div>";
        }
        if (c.situacion === "taller" && c.discrepancia) {
            return '<div class="rd-montaje-aviso rd-montaje-bloqueo">'
                + '<i class="fas fa-question-circle" aria-hidden="true"></i><div><b>Asignación por verificar.</b> '
                + esc(c.discrepancia) + "</div></div>";
        }
        return "";
    }

    /* ---------- LISTADO DE CANDIDATOS ---------- */
    function selectorHtml() {
        var cands = ui.candidatos || [];
        if (!cands.length) {
            return '<div class="rd-montaje-vacio">No se encontraron bombas en el maestro '
                + "con ese criterio.</div>";
        }
        return '<div class="rd-montaje-lista">' + cands.map(function (x) {
            var bloqueable = x.situacion === "bomba_actual" || x.situacion === "ubicacion_sin_verificar";
            return '<button type="button" class="rd-montaje-cand is-' + esc(x.situacion) + '"'
                + ' data-rm-cand="' + esc(x.bomba) + '"' + (bloqueable ? " disabled" : "") + ">"
                + '<div class="rd-montaje-cand-top"><b>' + esc(x.bomba) + "</b>"
                + '<span class="rd-montaje-cand-sit">' + esc(x.etiqueta) + "</span></div>"
                + '<div class="rd-montaje-cand-ubi">' + esc(x.ubicacionTexto || "Sin verificar") + "</div>"
                + (x.discrepancia ? '<div class="rd-montaje-discrepancia">' + esc(x.discrepancia) + "</div>" : "")
                + "</button>";
        }).join("") + "</div>";
    }

    /* ---------- ENCABEZADO Y RESUMEN ---------- */
    function cabecera(titulo) {
        var pos = ui.posicion || ui.posicionVacante || {};
        var meta = [pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" | ");
        var b = ui.borrador || {};
        var entra = ui.seleccion ? ui.seleccion : "Seleccionar bomba";
        var sale = ui.bomba ? (ui.bomba.codigoCompleto || ui.bomba.codigo) : "";
        /* En un DESMONTAJE no hay bomba entrante: no se muestra la flecha
           ni «Entra». En un reemplazo se muestran ambas. */
        var esDesmontaje = /desmontar/i.test(String(titulo || ""));
        var linea = esDesmontaje
            ? "<div class=\"rd-montaje-linea\"><span>Sale: <b>" + esc(sale) + "</b></span></div>"
            : "<div class=\"rd-montaje-linea\"><span>Sale: <b>" + esc(sale) + "</b></span>"
                + "<span>→</span><span>Entra: <b>" + esc(entra) + "</b></span></div>";
        return '<div class="rd-modal-head">'
            + '<div class="rd-modal-head-txt"><h2 class="rd-modal-titulo">' + esc(titulo) + "</h2>"
            + '<p class="rd-modal-meta">' + esc(meta) + "</p>" + linea + "</div>"
            + '<button type="button" class="rd-modal-cerrar" data-rm-cerrar aria-label="Cerrar">'
            + '<i class="fas fa-times" aria-hidden="true"></i></button></div>';
    }

    function resumenHtml() {
        var r = ui.resumen || {};
        var d = r.datos || {};
        var u = usuarioSesion();
        var pos = r.posicion || {};
        var destinoTxt = [d.destinoTipo, d.destinoDetalle].filter(Boolean).join(" | ") || "-";
        var entra = d.bombaInstalada
            ? "<b>" + esc(d.bombaInstalada) + "</b> → Operativa en "
                + esc([pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" | "))
            : "<b>Sin bomba</b>";
        return '<div class="rd-montaje-flujo">'
            + '<div class="rd-montaje-caja rd-montaje-retirada"><span>SALE</span>'
            + "<b>" + esc(d.bombaRetirada || "") + "</b>"
            + "<small>Destino: " + esc(destinoTxt) + "</small></div>"
            + '<div class="rd-montaje-flecha"><i class="fas fa-long-arrow-alt-right"></i></div>'
            + '<div class="rd-montaje-caja rd-montaje-instalada"><span>ENTRA</span>'
            + entra + "</div></div>"
            + '<div class="rd-montaje-resumen-lineas">'
            + '<div><span>Posición</span><b>' + esc(pos.clavePosicion || d.posicionClave || "") + "</b></div>"
            + '<div><span>Comentario</span><b>' + esc(d.observaciones || "-") + "</b></div>"
            + '<div><span>Registrado por</span><b>' + esc(u.nombre) + "</b></div>"
            + "</div>";
    }

    /* ---------- PANEL ---------- */
    function htmlPanel() {
        var m = modal();
        if (!m) return;
        var cuerpo = "";
        var pie = "";
        /* El tipo de operacion manda: en el RESUMEN el modo ya es
           "resumen", asi que mirar el modo daria siempre "Desmontar". */
        /* El tipo de operacion se compara en MINUSCULAS: el modo del panel es
           "reemplazo"/"desmontaje"/"montaje" y el tipo persistido es
           "Reemplazo"/"Desmontaje"/"Montaje". Comparar sin normalizar hacia que
           un reemplazo se pintara como desmontaje. */
        var tipoOp = String((ui.resumen && ui.resumen.datos && ui.resumen.datos.tipoOperacion)
            || ui.borrador.tipoOperacion || ui.modo || "").toLowerCase();
        var esReemplazo = tipoOp === "reemplazo";
        var esMontaje = tipoOp === "montaje" || ui.modo === "montaje";
        var titulo = esMontaje ? "Montar bomba"
            : (esReemplazo ? "Reemplazar bomba" : "Desmontar bomba");

        if (ui.modo === "resumen") {
            cuerpo = resumenHtml();
            pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-atras>Volver</button>'
                + '<button type="button" class="rd-btn rd-btn-secundario" data-rm-cerrar>Cancelar</button>'
                + '<button type="button" class="rd-btn rd-btn-primario" data-rm-ejecutar'
                + (activo() && permitido() && !ui.guardando ? "" : " disabled") + ">"
                + (ui.guardando ? "Guardando..."
                    : (esReemplazo ? "Confirmar reemplazo" : "Confirmar desmontaje")) + "</button>";
        } else {
            if (esReemplazo || esMontaje) {
                cuerpo += avisoEntrante();
                cuerpo += avisoReserva();
                if (ui.mostrarBuscador || !ui.seleccion) {
                    cuerpo += '<div class="rd-montaje-buscador">'
                        + '<input type="search" data-rm-consulta value="' + esc(ui.consulta)
                        + '" placeholder="Buscar la bomba que se instalara...">'
                        + "</div>" + selectorHtml();
                } else {
                    cuerpo += tarjetaEntrante();
                }
            }
            if (!esMontaje) cuerpo += camposDestino();
            else cuerpo += '<div class="rd-montaje-grid">'
                + '<label class="rd-montaje-campo rd-montaje-ancho"><span>Comentario (opcional)</span>'
                + '<textarea rows="2" data-rm-f="observaciones">' + esc((ui.borrador || {}).observaciones || "")
                + "</textarea></label></div>";
            if ((esReemplazo || esMontaje) && ui.seleccion) {
                pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-cerrar>Cancelar</button>'
                    + '<button type="button" class="rd-btn rd-btn-primario" data-rm-revisar>Revisar</button>';
            } else if (!esReemplazo && !esMontaje) {
                pie = '<button type="button" class="rd-btn rd-btn-secundario" data-rm-cerrar>Cancelar</button>'
                    + '<button type="button" class="rd-btn rd-btn-primario" data-rm-revisar>Revisar</button>';
            }
        }

        m.innerHTML = '<div class="rd-modal-caja rd-montaje-modal" role="document">'
            + cabecera(titulo)
            + '<div class="rd-modal-cuerpo rd-montaje-cuerpo">'
            + (ui.error && !ui.errorCampo ? '<div class="rd-montaje-error">' + esc(ui.error) + "</div>" : "")
            + (activo() ? "" : '<div class="rd-montaje-aviso"><i class="fas fa-triangle-exclamation"></i> '
                + "El módulo está desactivado hasta completar validaciones.</div>")
            + (ui.cargando ? '<div class="rd-montaje-vacio">Cargando catálogo técnico...</div>' : cuerpo)
            + "</div>"
            + '<div class="rd-modal-pie">' + pie + "</div></div>";
        m.hidden = false;
        m.removeAttribute("aria-hidden");
        document.body.classList.add("rd-modal-abierto");
    }

    /* ---------- ABRIR / CERRAR ---------- */
    function abrir(opcion) {
        if (!permitido()) return;
        opcion = opcion || {};
        /* Si habia un panel abierto, se cierra antes de abrir otro: si no,
           el modo anterior ("desmontaje") se colaba en el nuevo formulario. */
        if (ui.abierto) cerrar();
        ui.modo = opcion.modo || "reemplazo";
        ui.bomba = opcion.bomba || null;
        ui.posicion = opcion.posicion || null;
        ui.contextoPosicion = opcion.contextoPosicion || null;
        ui.posicionVacante = ui.modo === "montaje" ? (opcion.posicion || null) : null;
        ui.seleccion = null;
        ui.borrador = {};
        ui.resumen = null;
        ui.error = "";
        ui.errorCampo = "";
        ui.error = "";
        ui.errorCampo = "";
        ui.consulta = "";
        ui.guardando = false;
        ui.mostrarBuscador = true;
        ui.claveIdempotencia = "";
        ui.abierto = true;
        if (root.RegistroDiario && typeof root.RegistroDiario.prepararModalMontaje === "function") {
            root.RegistroDiario.prepararModalMontaje();
        }
        htmlPanel();
        cargarDatos().then(function () {
            ui.candidatos = candidatasDe();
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
            var campo = el.getAttribute("data-rm-f");
            if (el.type === "checkbox") ui.borrador[campo] = !!el.checked;
            else ui.borrador[campo] = el.value;
        });
    }

    /* ---------- REVISION ---------- */
    function revisionPrevia() {
        var c = core();
        var d = Object.assign({}, ui.borrador);
        var sel = ui.seleccion;
        var cand = sel ? (ui.candidatos || []).filter(function (x) { return x.bomba === sel; })[0] : null;
        var pos = ui.posicion || ui.posicionVacante || {};

        if (ui.modo === "reemplazo" || ui.modo === "montaje") {
            if (!cand) {
                throw Object.assign(new Error("Elige la bomba que se instalara."), { campo: "" });
            }
            if (cand.situacion === "bomba_actual") {
                throw Object.assign(new Error("No puedes reemplazar una bomba por si misma."), { campo: "" });
            }
            if (cand.situacion === "ubicacion_sin_verificar") {
                throw Object.assign(new Error("Asignación por verificar: no se conoce dónde está esta bomba. "
                    + "Verifica o regulariza la asignacion antes de instalarla."), { campo: "" });
            }
            if (cand.situacion === "montada_otra_linea") {
                var origen = [cand.tajo, cand.lineaId, cand.posicion].filter(Boolean).join(" | ");
                throw Object.assign(new Error("Esta bomba está instalada en " + (origen || "otra posición")
                    + ". Registra primero su desmontaje."), { campo: "" });
            }
            if (cand.situacion === "montada_misma_linea") {
                throw Object.assign(new Error("Esta bomba ya está montada en esta posición."), { campo: "" });
            }
        }

        d.posicionClave = txt(pos.clavePosicion);
        d.posicionOrigenClave = d.posicionClave;
        d.tajo = pos.tajo || d.tajo;
        d.lineaId = pos.lineaId || d.lineaId;
        d.nivel = pos.nivel != null ? String(pos.nivel) : "";
        d.estacionBombeo = pos.estacionBombeo || "";
        /* Datos TECNICOS que ya se conocen: se conservan para la auditoria
           sin pedirlos al usuario. */
        d.estadoOperativoPrevio = ui.bomba && ui.bomba.estado ? String(ui.bomba.estado) : "";
        d.estadoOperativoFecha = (ui.bomba && ui.bomba.estadoFecha) || "";

        if (ui.modo === "reemplazo") {
            d.tipoOperacion = "Reemplazo";
            d.bombaRetirada = ui.bomba.codigo;
            d.bombaInstalada = sel;
        } else if (ui.modo === "montaje") {
            d.tipoOperacion = "Montaje";
            d.bombaRetirada = "";
            d.bombaInstalada = sel;
            d.posicionClave = txt(pos.clavePosicion);
            d.posicionOrigenClave = d.posicionClave;
            ui.borrador = Object.assign({}, ui.borrador, d);
            ui.resumen = { datos: d, posicion: pos };
            ui.modo = "resumen";
            ui.error = ""; ui.errorCampo = "";
            return;
        } else {
            d.tipoOperacion = "Desmontaje";
            d.bombaRetirada = ui.bomba.codigo;
            d.bombaInstalada = "";
        }
        if (cand) {
            d.condicionEntrante = cand.condicion || "";
            d.origenBombaInstalada = cand.ubicacionTexto || "";
            d.origenEnDesarrollo = cand.fuente === "local";
        }
        if (c && typeof c.validarRetiro === "function" && ui.modo !== "montaje") {
            try {
                c.validarRetiro(d);
            } catch (err) {
                /* El error se muestra junto al campo concreto. */
                throw Object.assign(err, { campo: err.campo || "" });
            }
        }
        ui.borrador = Object.assign({}, ui.borrador, d);
        ui.resumen = { datos: d, posicion: pos };
        ui.modo = "resumen";
        ui.error = "";
        ui.errorCampo = "";
    }

    function revisar() {
        leerCampos();
        try {
            revisionPrevia();
            htmlPanel();
        } catch (e) {
            ui.error = (e && e.message) || String(e);
            ui.errorCampo = (e && e.campo) || "";
            if (ui.errorCampo) {
                /* Volver al formulario para que el error vea el campo. */
                ui.modo = ui.borrador.tipoOperacion === "Desmontaje" ? "desmontaje" : "reemplazo";
                ui.resumen = null;
            }
            htmlPanel();
        }
    }

    /* ---------- GUARDADO ---------- */
    function ejecutar() {
        if (ui.guardando) return;
        if (!permitido()) { ui.error = "Tu rol ya no tiene permiso para gestionar montaje y desmontaje."; ui.errorCampo = ""; htmlPanel(); return; }
        if (!activo()) { ui.error = "El módulo de movimientos está desactivado en configuración."; ui.errorCampo = ""; htmlPanel(); return; }
        if (navigator.onLine === false) { ui.error = "Sin conexión: los movimientos solo se ejecutan en línea."; ui.errorCampo = ""; htmlPanel(); return; }
        var c = core(), r = repo();
        var datos = Object.assign({}, ui.resumen && ui.resumen.datos ? ui.resumen.datos : ui.borrador);
        if (!ui.claveIdempotencia) {
            ui.claveIdempotencia = "UI-" + Date.now() + "-" + Math.floor(Math.random() * 9000 + 1000);
        }
        datos.claveIdempotencia = ui.claveIdempotencia;
        var u = usuarioSesion();
        datos.usuarioRegistro = u.nombre;
        datos.usuarioRegistroId = u.identificador || "";
        var p = permisosVista();
        var ctx = {
            enLinea: navigator.onLine !== false,
            usuario: u.nombre,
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
        ui.errorCampo = "";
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
            }
        }).catch(function (err) {
            ui.guardando = false;
            if (btn) { btn.disabled = false; btn.textContent = "Confirmar"; }
            /* Un bloqueo por reserva ajena ya trae su diagnostico: no se
               antepone el prefijo generico ni se pierde el formulario. */
            var esReserva = err && err.codigo === "RESERVA_BLOQUEANTE";
            ui.error = (esReserva ? "" : "No se completo el movimiento: ") + ((err && err.message) || err)
                + (err && err.operacionId ? " (#" + err.operacionId + ")" : "")
                + (err && err.recuperable ? " Puedes reintentar la misma operación sin duplicarla." : "");
            ui.errorCampo = "";
            /* Se conserva el formulario: no se anuncia exito parcial. */
            ui.modo = ui.borrador.tipoOperacion === "Desmontaje" ? "desmontaje" : "reemplazo";
            ui.resumen = null;
            htmlPanel();
        });
    }

    /* ---------- IR A DESMONTAR EN EL ORIGEN ---------- */
    function codigoDe(b) {
        return String((b && (b.codigoCompleto || b.codigo)) || "").replace(/\D/g, "").slice(-7);
    }
    function estadoBombas() {
        try {
            var st = root.RegistroDiario && root.RegistroDiario.estado();
            return (st && st.bombas) || [];
        } catch (e) { return []; }
    }
    function irAlOrigen(clavePosicion) {
        var clave = txt(clavePosicion);
        if (!clave) return;
        var pos = (ui.datos && ui.datos.posiciones || []).filter(function (p) {
            return txt(p.clavePosicion) === clave;
        })[0];
        if (!pos) {
            ui.error = "La posición de origen " + clave + " no está disponible en BomEstaciones.";
            ui.errorCampo = ""; htmlPanel(); return;
        }
        var bomba = txt(pos.bombaInstalada);
        if (!bomba) {
            ui.error = "La posición de origen " + clave + " ya no tiene ninguna bomba instalada.";
            ui.errorCampo = "";
            ui.seleccion = null;
            ui.mostrarBuscador = true;
            limpiarEstadoDeEntrante();
            htmlPanel(); return;
        }
        var selBomba = null;
        (estadoBombas() || []).forEach(function (b) { if (codigoDe(b) === bomba) selBomba = b; });
        if (!selBomba) {
            ui.error = "La bomba " + bomba + " de la posición de origen no está en este tajo.";
            ui.errorCampo = ""; htmlPanel(); return;
        }
        /* Se conserva el borrador del reemplazo (destino, comentario) y se
           marca el origen pendiente: al volver se relee la asignacion y solo
           se continua si el desmontaje quedo confirmado. */
        ui.borrador = Object.assign({}, ui.borrador, { _origenPendiente: clave });
        ui.error = ""; ui.errorCampo = "";
        ui.modo = "desmontaje";
        ui.bomba = selBomba;
        ui.posicion = pos;
        ui.mostrarBuscador = true;
        htmlPanel();
        enlazar();
    }

    /* ---------- EVENTOS ---------- */
    function enlazar() {
        var m = modal();
        if (!m || m.__rmEnlazado) return;
        m.__rmEnlazado = true;
        m.addEventListener("click", function (ev) {
            var t = ev.target;
            if (!t.closest) return;
            if (t.closest("[data-rm-cerrar]")) { cerrar(); return; }
            if (t.closest("[data-rm-cambiar]")) {
                ui.seleccion = null;
                ui.mostrarBuscador = true;
                ui.error = ""; ui.errorCampo = "";
                limpiarEstadoDeEntrante();
                htmlPanel();
                return;
            }
            var revisarReserva = t.closest("[data-rm-revisar-reserva]");
            if (revisarReserva) {
                consultarReservaEntrante(ui.seleccion).then(function () { htmlPanel(); });
                return;
            }
            var irOrigen = t.closest("[data-rm-ir-origen]");
            if (irOrigen) { irAlOrigen(irOrigen.getAttribute("data-rm-ir-origen")); return; }
            var cand = t.closest("[data-rm-cand]");
            if (cand) {
                var cod = cand.getAttribute("data-rm-cand");
                var obj = (ui.candidatos || []).filter(function (x) { return x.bomba === cod; })[0];
                if (obj && obj.situacion === "bomba_actual") {
                    ui.error = "No puedes reemplazar una bomba por si misma.";
                    ui.errorCampo = ""; htmlPanel(); return;
                }
                if (obj && obj.situacion === "ubicacion_sin_verificar") {
                    ui.error = "Asignación por verificar: no se conoce dónde está esta bomba.";
                    ui.errorCampo = ""; htmlPanel(); return;
                }
                /* Cambio de entrante: se limpia lo especifico de la anterior
                   y se recalcula con la nueva. */
                if (ui.seleccion && ui.seleccion !== cod) limpiarEstadoDeEntrante();
                ui.seleccion = cod;
                ui.mostrarBuscador = false;
                ui.error = ""; ui.errorCampo = "";
                htmlPanel();
                consultarReservaEntrante(cod).then(function () { htmlPanel(); });
                return;
            }
            if (t.closest("[data-rm-atras]")) {
                /* Volver al formulario: se conserva todo lo digitado. */
                ui.modo = (ui.borrador.tipoOperacion === "Desmontaje") ? "desmontaje" : "reemplazo";
                ui.resumen = null;
                ui.error = ""; ui.errorCampo = "";
                htmlPanel();
                return;
            }
            if (t.closest("[data-rm-revisar]")) { revisar(); return; }
            if (t.closest("[data-rm-ejecutar]")) { ejecutar(); return; }
        });
        m.addEventListener("input", function (ev) {
            var t = ev.target;
            if (!t || !t.getAttribute) return;
            if (t.getAttribute("data-rm-consulta") !== null) {
                ui.consulta = t.value;
                ui.candidatos = candidatasDe();
                var cont = m.querySelector(".rd-montaje-lista");
                if (cont) cont.outerHTML = selectorHtml();
                return;
            }
            var campo = t.getAttribute("data-rm-f");
            if (campo) ui.borrador[campo] = t.value;
        });
        m.addEventListener("change", function (ev) {
            var t = ev.target;
            if (!t || !t.getAttribute) return;
            var campo = t.getAttribute("data-rm-f");
            if (!campo) return;
            if (t.type === "checkbox") ui.borrador[campo] = !!t.checked;
            else ui.borrador[campo] = t.value;
            if (campo === "destinoTipo") {
                /* Cambiar de destino limpia SOLO los valores del destino
                   anterior: el comentario y la entrante se conservan. */
                ui.borrador.destinoDetalle = "";
                ui.borrador.destinoUbicacion = "";
                ui.borrador.destinoTajo = "";
                ui.borrador.destinoLinea = "";
                ui.borrador.posicionDestinoClave = "";
                ui.borrador.ubicacionPendiente = false;
                ui.error = ""; ui.errorCampo = "";
                htmlPanel();
            } else if (campo === "destinoTajo") {
                ui.borrador.destinoLinea = "";
                ui.borrador.posicionDestinoClave = "";
                htmlPanel();
            } else if (campo === "destinoLinea") {
                ui.borrador.posicionDestinoClave = "";
                htmlPanel();
            } else if (campo === "destinoUbicacion") {
                /* El selector es solo una ayuda: el nombre se escribe en el
                   campo unico, que no se limpia al cambiar. */
                htmlPanel();
            } else if (campo === "ubicacionPendiente") {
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

