/* ============================================================================
   REPOSITORIO REST DE MONTAJE / DESMONTAJE
   ----------------------------------------------------------------------------
   Adaptador entre el nucleo (MontajeCore) y SharePoint. Se inyecta en
   SPApi.montajeRepo. Usa las listas propuestas:
     - BomEstaciones        (posiciones: ClavePosicion, EstacionBombeo, BombaInstalada, ReservaOperacionId)
     - BomAsignacionesBombas (una fila por bomba fisica)
     - BomMovimientosBombas  (cabecera de auditoria)
     - BomMovimientosIntentos (append-only de intentos)
     - BomActivos           (solo lectura)
   No se publica ni se activa en produccion sin aprobacion.
   ============================================================================ */
(function (root) {
    "use strict";

    function crear(deps) {
        var fetchJson = deps.fetchJson;
        var refLista = deps.refLista;
        var getDigest = deps.getDigest;
        var getListItemsResiliente = deps.getListItemsResiliente;
        var CONFIG = deps.CONFIG || (root.CONFIG || {});
        function lista(nombre) {
            var l = (CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
            return l[nombre] || "";
        }
        function txt(v) { return String(v == null ? "" : v).trim(); }
        function esc(v) { return String(v == null ? "" : v).replace(/'/g, "''"); }

        function postItem(nombreLista, cuerpo, etagOpcional) {
            var headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            };
            var url = "web/" + refLista(lista(nombreLista)) + "/items";
            if (etagOpcional !== undefined) {
                headers["X-HTTP-Method"] = "MERGE";
                headers["IF-MATCH"] = etagOpcional || "*";
                url += "(0)";
            }
            return fetchJson(url, { method: "POST", headers: headers, body: JSON.stringify(cuerpo) });
        }

        function actualizarItem(nombreLista, id, datos) {
            var cuerpo = Object.assign({
                "__metadata": { "type": "SP.Data." + lista(nombreLista).replace(/\s/g, "_") + "ListItem" }
            }, datos);
            var headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose",
                "X-HTTP-Method": "MERGE",
                "IF-MATCH": "*"
            };
            var url = "web/" + refLista(lista(nombreLista)) + "/items(" + id + ")";
            return fetchJson(url, { method: "POST", headers: headers, body: JSON.stringify(cuerpo) });
        }

        function crearItem(nombreLista, datos) {
            var cuerpo = Object.assign({
                "__metadata": { "type": "SP.Data." + lista(nombreLista).replace(/\s/g, "_") + "ListItem" }
            }, datos);
            var headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            };
            var url = "web/" + refLista(lista(nombreLista)) + "/items";
            return fetchJson(url, { method: "POST", headers: headers, body: JSON.stringify(cuerpo) })
                .then(function (r) {
                    var d = (r && r.d) || {};
                    return { Id: d.Id || 0, Title: d.Title || datos.Title || "" };
                });
        }

        function getMaster(codigo) {
            var activos = lista("activos") || "BomActivos";
            return getListItemsResiliente(activos,
                ["Title", "EstacionTittle", "Linea", "Posicion", "Referencia", "Bomba",
                    "EstadoBomba", "ModeloBomba", "Motor", "Estacion", "Ubicacion",
                    "TipoMotor", "UltimaAccion", "FechaMovimiento", "ReferenciaMovimiento"])
                .then(function (filas) {
                    var c = String(codigo || "").trim();
                    var f = (filas || []).filter(function (x) {
                        return String(x.Bomba || "").trim() === c
                            || String(x.Title || "").trim() === c;
                    })[0];
                    if (!f) return null;
                    return {
                        bomba: txt(f.Bomba),
                        modelo: txt(f.ModeloBomba),
                        motor: txt(f.Motor),
                        tipoMotor: txt(f.TipoMotor),
                        estacion: txt(f.Estacion || f.EstacionTittle),
                        linea: txt(f.Linea),
                        posicion: txt(f.Posicion),
                        ubicacion: txt(f.Ubicacion),
                        estadoBomba: txt(f.EstadoBomba)
                    };
                });
        }

        function getPosicion(clave) {
            var est = lista("estaciones") || "BomEstaciones";
            return getListItemsResiliente(est,
                ["Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                    "Tajo", "LineaId", "Nivel", "Estado", "ReservaOperacionId"])
                .then(function (filas) {
                    var c = txt(clave);
                    var f = (filas || []).filter(function (x) {
                        return txt(x.ClavePosicion) === c || txt(x.Title) === c
                            || ("POS-" + txt(x.Title)) === c;
                    })[0];
                    if (!f) return null;
                    var tieneCampo = Object.prototype.hasOwnProperty.call(f, "BombaInstalada") && !!txt(f.ClavePosicion);
                    var cod = "";
                    if (tieneCampo) cod = txt(f.BombaInstalada);
                    else {
                        var m = txt(f.Title).match(/(\d{7}(?:-\d)?)/);
                        cod = m ? m[1] : txt(f.Title);
                    }
                    return {
                        id: f.Id, titulo: f.Title,
                        clavePosicion: txt(f.ClavePosicion) || ("POS-" + txt(f.Title)),
                        estacionBombeo: txt(f.EstacionBombeo), bombaInstalada: cod,
                        tajo: txt(f.Tajo), lineaId: txt(f.LineaId), nivel: txt(f.Nivel),
                        estado: txt(f.Estado), reservaOperacion: txt(f.ReservaOperacionId),
                        __etag: (f.__metadata && f.__metadata.etag) || ""
                    };
                });
        }

        function getAsignacion(bomba) {
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            return getListItemsResiliente(l,
                ["Title", "Bomba", "PosicionClave", "EstacionBombeo", "CondicionActual",
                    "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva",
                    "Version"])
                .then(function (filas) {
                    var b = txt(bomba);
                    var f = (filas || []).filter(function (x) {
                        return txt(x.Bomba) === b || txt(x.Title) === b;
                    })[0];
                    if (!f) return null;
                    return {
                        id: f.Id, Bomba: txt(f.Bomba) || txt(f.Title),
                        PosicionClave: txt(f.PosicionClave), EstacionBombeo: txt(f.EstacionBombeo),
                        CondicionActual: txt(f.CondicionActual), DestinoTipo: txt(f.DestinoTipo),
                        DestinoDetalle: txt(f.DestinoDetalle), MovimientoVigenteId: txt(f.MovimientoVigenteId),
                        FechaEfectiva: txt(f.FechaEfectiva), Version: txt(f.Version)
                    };
                });
        }

        function getMovimientoPorClave(clave) {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            if (!txt(clave)) return Promise.resolve(null);
            return getListItemsResiliente(l,
                ["Title", "ClaveIdempotencia", "Resultado", "TipoOperacion", "BombaRetirada", "BombaInstalada"])
                .then(function (filas) {
                    var f = (filas || []).filter(function (x) {
                        return txt(x.ClaveIdempotencia) === txt(clave);
                    })[0];
                    return f || null;
                });
        }

        function crearMovimiento(cabecera) {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            return crearItem(l, cabecera).then(function (r) {
                return { Title: r.Title || cabecera.Title, Id: r.Id };
            });
        }

        function actualizarMovimiento(id, datos) {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            return getListItemsResiliente(l, ["Id", "Title"]).then(function (filas) {
                var f = (filas || []).filter(function (x) { return txt(x.Title) === txt(id); })[0];
                if (!f) throw new Error("Movimiento no encontrado: " + id);
                return actualizarItem(l, f.Id, datos);
            });
        }

        function getMovimiento(id) {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            return getListItemsResiliente(l, [
                "Title", "ClaveIdempotencia", "TipoOperacion", "PosicionClave",
                "PosicionOrigenClave", "PosicionDestinoClave", "BombaRetirada", "BombaInstalada",
                "CondicionRetiro", "DestinoTipo", "DestinoDetalle", "DestinoEstacion",
                "MotivoCodigo", "MotivoDescripcion", "Observaciones", "ReferenciaOT",
                "FechaEfectiva", "Resultado"
            ]).then(function (filas) {
                return (filas || []).filter(function (x) { return txt(x.Title) === txt(id); })[0] || null;
            });
        }

        function listarPosiciones() {
            var est = lista("estaciones") || "BomEstaciones";
            return getListItemsResiliente(est,
                ["Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                    "Tajo", "LineaId", "Nivel", "Estado", "ReservaOperacionId"])
                .then(function (filas) {
                    return (filas || []).map(function (f) {
                        var tieneCampo = Object.prototype.hasOwnProperty.call(f, "BombaInstalada") && !!txt(f.ClavePosicion);
                        var cod = "";
                        if (tieneCampo) cod = txt(f.BombaInstalada);
                        else {
                            var m = txt(f.Title).match(/(\d{7}(?:-\d)?)/);
                            cod = m ? m[1] : txt(f.Title);
                        }
                        return {
                            id: f.Id, titulo: txt(f.Title),
                            clavePosicion: txt(f.ClavePosicion) || ("POS-" + txt(f.Title)),
                            estacionBombeo: txt(f.EstacionBombeo),
                            bombaInstalada: cod,
                            tieneCampoBomba: tieneCampo,
                            tajo: txt(f.Tajo), lineaId: txt(f.LineaId), nivel: txt(f.Nivel),
                            estado: txt(f.Estado), reservaOperacion: txt(f.ReservaOperacionId),
                            __etag: (f.__metadata && f.__metadata.etag) || ""
                        };
                    });
                });
        }

        function listarMaestros() {
            var activos = lista("activos") || "BomActivos";
            return getListItemsResiliente(activos,
                ["Title", "EstacionTittle", "Linea", "Posicion", "Referencia", "Bomba",
                    "EstadoBomba", "ModeloBomba", "Motor", "Estacion", "Ubicacion", "TipoMotor"])
                .then(function (filas) { return filas || []; });
        }

        function listarLineas() {
            var l = lista("lineasBombeo") || "BomLineas";
            return getListItemsResiliente(l, ["Title", "Nombre", "Tajo"])
                .then(function (filas) { return filas || []; });
        }

        function listarMovimientos() {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            return getListItemsResiliente(l, [
                "Title", "TipoOperacion", "PosicionClave", "BombaRetirada", "BombaInstalada",
                "CondicionRetiro", "DestinoTipo", "DestinoDetalle", "MotivoDescripcion",
                "FechaEfectiva", "FechaRegistro", "UsuarioResponsable", "Resultado",
                "DetalleResultado", "Tajo", "LineaId", "Nivel"
            ]).then(function (filas) { return filas || []; });
        }

        function listarIntentos(operacionId) {
            var l = lista("movimientosIntentos") || "BomMovimientosIntentos";
            return getListItemsResiliente(l, [
                "OperacionId", "Secuencia", "Accion", "Resultado", "Detalle", "Usuario", "FechaHora"
            ]).then(function (filas) {
                return (filas || []).filter(function (f) {
                    return txt(f.OperacionId) === txt(operacionId);
                });
            });
        }

        function listarAsignaciones() {
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            return getListItemsResiliente(l, [
                "Title", "Bomba", "PosicionClave", "EstacionBombeo", "CondicionActual",
                "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva"
            ]);
        }

        /* Reservas: se usa el campo ReservaOperacionId de la posicion y una
           fila de asignacion con MovimientoVigenteId. El nucleo llama en orden
           determinista y aqui se comprueba contra la relectura. */
        function reservar(recurso, operacionId, usuario) {
            var partes = String(recurso).split(":");
            var tipo = partes[0], valor = partes.slice(1).join(":");
            if (tipo === "POS") {
                return getPosicion(valor).then(function (p) {
                    if (!p) throw new Error("Posicion no encontrada: " + valor);
                    if (p.reservaOperacion && p.reservaOperacion !== operacionId) {
                        return { ok: false, operacion: p.reservaOperacion };
                    }
                    return actualizarItem(lista("estaciones"), p.id, {
                        ReservaOperacionId: operacionId
                    }).then(function () { return { ok: true }; });
                });
            }
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            return getAsignacion(valor).then(function (a) {
                if (a && a.MovimientoVigenteId && a.MovimientoVigenteId !== operacionId) {
                    return { ok: false, operacion: a.MovimientoVigenteId };
                }
                return crearItem(l, {
                    Title: valor, Bomba: valor,
                    PosicionClave: "", MovimientoVigenteId: operacionId,
                    Version: operacionId
                }).then(function () { return { ok: true }; });
            });
        }

        function liberar(recurso, operacionId) {
            var partes = String(recurso).split(":");
            var tipo = partes[0], valor = partes.slice(1).join(":");
            if (tipo === "POS") {
                return getPosicion(valor).then(function (p) {
                    if (!p) return { ok: true };
                    return actualizarItem(lista("estaciones"), p.id, { ReservaOperacionId: "" });
                }).then(function () { return { ok: true }; });
            }
            return Promise.resolve({ ok: true });
        }

        function registrarIntento(intento) {
            var l = lista("movimientosIntentos") || "BomMovimientosIntentos";
            return crearItem(l, {
                Title: intento.operacionId + "-" + (intento.secuencia || 0) + "-" + (intento.accion || "OK"),
                OperacionId: intento.operacionId,
                Secuencia: intento.secuencia || 0,
                Accion: intento.accion || "",
                Resultado: intento.resultado || "",
                Detalle: intento.detalle || "",
                Usuario: intento.usuario || "",
                FechaHora: intento.fechaHora || new Date().toISOString()
            });
        }

        function commitirOperacion(args) {
            var op = args.operacion, plan = args.plan;
            return aplicarCambios(op, plan);
        }

        function aplicarCambios(op, plan) {
            var est = lista("estaciones"), asi = lista("asignacionesBombas");
            var tareas = [];
            var posOrigen = plan.posOrigen;
            var posDestino = plan.posDestino;
            if (op.tipoOperacion === "Desmontaje") {
                tareas.push(actualizarItem(est, posOrigen.id, {
                    BombaInstalada: "", Estado: "vacante"
                }));
                tareas.push(guardarAsignacion(op.bombaRetirada || posOrigen.bombaInstalada, {
                    PosicionClave: "", EstacionBombeo: posOrigen.estacionBombeo || "",
                    CondicionActual: op.condicionRetiro || "", DestinoTipo: op.destinoTipo || "",
                    DestinoDetalle: op.destinoDetalle || "", MovimientoVigenteId: op.id
                }));
            } else if (op.tipoOperacion === "Recuperacion") {
                tareas.push(Promise.resolve({ ok: true }));
            } else if (op.tipoOperacion === "Traslado") {
                tareas.push(actualizarItem(est, posOrigen.id, { BombaInstalada: "", Estado: "vacante" }));
                tareas.push(actualizarItem(est, posDestino.id, {
                    BombaInstalada: op.bombaInstalada, Estado: "en proceso"
                }));
                tareas.push(guardarAsignacion(op.bombaInstalada, {
                    PosicionClave: posDestino.clavePosicion || posDestino.titulo,
                    EstacionBombeo: posDestino.estacionBombeo || "",
                    CondicionActual: "Operativa", DestinoTipo: "", DestinoDetalle: "",
                    MovimientoVigenteId: op.id
                }));
                if (txt(op.bombaRetiradaDestino)) {
                    tareas.push(guardarAsignacion(op.bombaRetiradaDestino, {
                        PosicionClave: "",
                        EstacionBombeo: posDestino.estacionBombeo || "",
                        CondicionActual: op.condicionRetiro || "",
                        DestinoTipo: op.destinoTipo || "",
                        DestinoDetalle: op.destinoDetalle || "",
                        MovimientoVigenteId: op.id
                    }));
                }
            } else {
                tareas.push(actualizarItem(est, posOrigen.id, {
                    BombaInstalada: op.bombaInstalada, Estado: "en proceso"
                }));
                if (op.bombaRetirada) {
                    tareas.push(guardarAsignacion(op.bombaRetirada, {
                        PosicionClave: "", EstacionBombeo: posOrigen.estacionBombeo || "",
                        CondicionActual: op.condicionRetiro || "", DestinoTipo: op.destinoTipo || "",
                        DestinoDetalle: op.destinoDetalle || "", MovimientoVigenteId: op.id
                    }));
                }
                tareas.push(guardarAsignacion(op.bombaInstalada, {
                    PosicionClave: posOrigen.clavePosicion || posOrigen.titulo,
                    EstacionBombeo: posOrigen.estacionBombeo || "",
                    CondicionActual: "Operativa", DestinoTipo: "", DestinoDetalle: "",
                    MovimientoVigenteId: op.id
                }));
            }
            return Promise.all(tareas).then(function () { return { ok: true }; });
        }

        function verificarOperacion(args) {
            var op = args.operacion, plan = args.plan;
            var est = lista("estaciones");
            return getListItemsResiliente(est, ["Title", "ClavePosicion", "BombaInstalada", "Estado"])
                .then(function (filas) {
                    function porClave(c) {
                        return (filas || []).filter(function (x) {
                            return txt(x.ClavePosicion) === txt(c) || txt(x.Title) === txt(c);
                        })[0];
                    }
                    if (op.tipoOperacion === "Desmontaje") {
                        var p = porClave(op.posicionClave);
                        return { ok: !!p && txt(p.BombaInstalada) === "", detalle: p || null };
                    }
                    if (op.tipoOperacion === "Traslado") {
                        var po = porClave(op.posicionOrigenClave);
                        var pd = porClave(op.posicionDestinoClave);
                        return { ok: !!po && !!pd && txt(po.BombaInstalada) === ""
                            && txt(pd.BombaInstalada) === op.bombaInstalada, detalle: { po: po, pd: pd } };
                    }
                    var px = porClave(op.posicionClave);
                    return { ok: !!px && txt(px.BombaInstalada) === op.bombaInstalada, detalle: px };
                });
        }

        function guardarAsignacion(bomba, datos) {
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            return getAsignacion(bomba).then(function (a) {
                if (a && a.id) {
                    return actualizarItem(l, a.id, Object.assign({
                        Title: bomba, Bomba: bomba
                    }, datos));
                }
                return crearItem(l, Object.assign({ Title: bomba, Bomba: bomba }, datos));
            });
        }

        /* Bandera de despliegue (BomConfig.ControlMontajeActivo). No es
           seguridad: solo impide activar el modulo antes de completar la
           migracion y validaciones. */
        function leerBanderaActiva() {
            var l = lista("config") || "BomConfig";
            var clave = (CONFIG.sharePoint && CONFIG.sharePoint.lists
                && CONFIG.sharePoint.montaje && CONFIG.sharePoint.montaje.claveConfig)
                || (CONFIG.montaje && CONFIG.montaje.claveConfig) || "ControlMontajeActivo";
            return getListItemsResiliente(l, ["Title", "LecturaGlobal", "EscrituraGlobal", "Notas"])
                .then(function (filas) {
                    var f = (filas || [])[0] || {};
                    return String(f[clave] || "").toLowerCase() === "si";
                }).catch(function () { return false; });
        }

        function configMontaje() {
            return CONFIG.montaje || (CONFIG.sharePoint && CONFIG.sharePoint.montaje) || {};
        }

        function moduloActivo() {
            if (configMontaje().activo !== true) return Promise.resolve(false);
            return leerBanderaActiva();
        }

        function revalidarAntesDeEscribir(ctx) {
            return Promise.resolve().then(function () {
                if (configMontaje().activo !== true) return false;
                return leerBanderaActiva().then(function (activa) {
                    if (!activa) return false;
                    if (deps.permisosFrescos) {
                        return Promise.resolve(deps.permisosFrescos()).then(function (p) {
                            return !!(p && p.puedeGestionarMontajeYDesmontaje === true
                                && p.escrituraGlobal !== false && !p.soloVista);
                        });
                    }
                    return true;
                });
            });
        }

        return {
            moduloActivo: moduloActivo,
            listarPosiciones: listarPosiciones,
            listarMaestros: listarMaestros,
            listarLineas: listarLineas,
            listarMovimientos: listarMovimientos,
            listarIntentos: listarIntentos,
            revalidarAntesDeEscribir: revalidarAntesDeEscribir,
            leerBanderaActiva: leerBanderaActiva,
            getMaster: getMaster,
            getPosicion: getPosicion,
            getAsignacion: getAsignacion,
            getMovimiento: getMovimiento,
            getMovimientoPorClave: getMovimientoPorClave,
            crearMovimiento: crearMovimiento,
            actualizarMovimiento: actualizarMovimiento,
            listarAsignaciones: listarAsignaciones,
            reservar: reservar,
            liberar: liberar,
            registrarIntento: registrarIntento,
            commitirOperacion: commitirOperacion,
            reanudarCommit: function (args) { return commitirOperacion(args); },
            verificarOperacion: verificarOperacion
        };
    }

    root.MontajeRepo = { crear: crear };
    if (typeof module !== "undefined" && module.exports) module.exports = root.MontajeRepo;
})(typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : this));
