/* ============================================================================
   MONTAJE / DESMONTAJE DE BOMBAS - NUCLEO (Fase 1 y 2)
   ----------------------------------------------------------------------------
   Logica pura y verificable. No conoce SharePoint ni el DOM: trabaja contra
   un repositorio inyectado. En produccion el repositorio es la capa REST de
   `sharepoint-api.js`; en pruebas es un repositorio en memoria.

   IDENTIDADES INDEPENDIENTES
     - Estacion de bombeo: ESTAxxx (BomActivos, solo lectura).
     - Bomba fisica: codigo completo (BomActivos.Bomba).
     - Posicion fisica: ClavePosicion estable en BomEstaciones.
   La asignacion vigente vive en BomAsignacionesBombas (una fila por bomba).
   El historial de movimientos vive en BomMovimientosBombas + Intentos.

   ESTE ARCHIVO NO SE PUBLICA COMO SEGURIDAD DEL SERVIDOR: la autorizacion
   efectiva es la de SharePoint. Aqui solo se revalida la bandera del rol.
   ============================================================================ */
(function (root) {
    "use strict";

    var TIPOS = {
        MONTAJE: "Montaje",
        DESMONTAJE: "Desmontaje",
        REEMPLAZO: "Reemplazo",
        TRASLADO: "Traslado",
        INCORPORACION: "Incorporacion"
    };

    var CONDICIONES = ["Operativa", "Con falla", "Pendiente de diagnostico"];
    var DESTINOS = ["Otra estacion", "Otra linea o estacion", "Taller", "Almacen", "Sin asignacion"];

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function ahoraISO() { return new Date().toISOString(); }

    function codigoBomba(v) {
        var s = txt(v);
        var m = s.match(/(\d{7}(?:-\d)?)/);
        return m ? m[1] : s;
    }

    function normalizarPosicion(p) {
        p = p || {};
        return {
            id: p.id || p.Id || 0,
            titulo: txt(p.Title || p.titulo),
            clavePosicion: txt(p.ClavePosicion || p.clavePosicion),
            estacionBombeo: txt(p.EstacionBombeo || p.estacionBombeo),
            bombaInstalada: txt(p.BombaInstalada || p.bombaInstalada),
            tajo: txt(p.Tajo || p.tajo),
            lineaId: txt(p.LineaId || p.lineaId),
            nivel: txt(p.Nivel || p.nivel),
            estado: txt(p.Estado || p.estado),
            reservaOperacion: txt(p.ReservaOperacionId || p.reservaOperacion),
            etag: txt(p.__etag || p.etag),
            crudo: p
        };
    }

    function crearEngine(repo, opciones) {
        opciones = opciones || {};
        var reloj = opciones.reloj || ahoraISO;
        var idGen = opciones.idGen || function () {
            return "MOV-" + new Date().toISOString().replace(/[-:.TZ]/g, "").slice(0, 14)
                + "-" + Math.floor(Math.random() * 9000 + 1000);
        };

        function permisoValido(permisos) {
            return !!(permisos && permisos.disponible !== false
                && permisos.puedeGestionarMontajeYDesmontaje === true
                && permisos.escrituraGlobal !== false && !permisos.soloVista);
        }

        function exigirContexto(ctx) {
            ctx = ctx || {};
            if (ctx.enLinea === false) {
                var e = new Error("Sin conexion: los movimientos solo se ejecutan en linea.");
                e.codigo = "OFFLINE"; throw e;
            }
            if (!permisoValido(ctx.permisos)) {
                var p = new Error("Tu rol no tiene permiso para gestionar montaje y desmontaje.");
                p.codigo = "SIN_PERMISO"; throw p;
            }
            if (!ctx.migracionCompletada) {
                var m = new Error("El modulo aun no esta habilitado: falta migracion/validacion.");
                m.codigo = "MODULO_INACTIVO"; throw m;
            }
        }

        function claveRecurso(tipo, valor) {
            return tipo + ":" + txt(valor).toUpperCase();
        }

        function recursosOperacion(op) {
            var out = [];
            function add(tipo, valor) { if (txt(valor)) out.push(claveRecurso(tipo, valor)); }
            add("POS", op.posicionOrigenClave || op.posicionClave);
            add("POS", op.posicionDestinoClave);
            add("BOM", op.bombaRetirada);
            add("BOM", op.bombaRetiradaDestino);
            add("BOM", op.bombaInstalada);
            /* Orden determinista y sin duplicados. */
            out = out.filter(function (x, i) { return out.indexOf(x) === i; });
            out.sort();
            return out;
        }

        function reservarRecursos(op, ctx) {
            var recursos = recursosOperacion(op);
            return Promise.resolve().then(function () {
                function paso(i) {
                    if (i >= recursos.length) return true;
                    var r = recursos[i];
                    return repo.reservar(r, op.id, ctx.usuario).then(function (res) {
                        if (!res || res.ok === false) {
                            var e = new Error("Recurso " + r + " reservado por otra operacion"
                                + (res && res.operacion ? " (" + res.operacion + ")" : "") + ".");
                            e.codigo = "CONFLICTO";
                            e.operacionBloqueante = res && res.operacion;
                            throw e;
                        }
                        return paso(i + 1);
                    });
                }
                return paso(0);
            });
        }

        function liberarRecursos(op) {
            var recursos = recursosOperacion(op);
            return recursos.reduce(function (p, r) {
                return p.then(function () { return repo.liberar(r, op.id); });
            }, Promise.resolve());
        }

        function registrarIntento(opId, accion, resultado, detalle, ctx) {
            return repo.registrarIntento({
                operacionId: opId,
                secuencia: 0,
                accion: accion,
                resultado: resultado,
                detalle: detallex(detalle),
                usuario: (ctx && ctx.usuario) || "",
                fechaHora: reloj()
            });
        }
        function detallex(v) { return v == null ? "" : (typeof v === "string" ? v : JSON.stringify(v)); }

        function fotoTecnica(master) {
            if (!master) return {};
            return {
                bomba: codigoBomba(master.bomba || master.Bomba || master.Title),
                modelo: txt(master.modelo || master.ModeloBomba),
                motor: txt(master.motor || master.Motor),
                tipoMotor: txt(master.tipoMotor || master.TipoMotor),
                estacion: txt(master.estacion || master.Estacion || master.EstacionTittle)
            };
        }

        function buscarMaster(codigo, permitirAusente) {
            return Promise.resolve(repo.getMaster(codigo)).then(function (m) {
                if (!m && !permitirAusente) {
                    var e = new Error("La bomba " + codigo + " no existe en el maestro.");
                    e.codigo = "NO_MAESTRO"; throw e;
                }
                return m || {};
            });
        }

        function obtenerAsignacion(codigo) {
            return Promise.resolve(repo.getAsignacion(codigo)).then(function (a) {
                return a || { Bomba: codigo, PosicionClave: "", DestinoTipo: "", CondicionActual: "" };
            });
        }

        function validarRetiro(datos) {
            if (!datos) return false;
            if (CONDICIONES.indexOf(txt(datos.condicionRetiro)) === -1) {
                var e = new Error("Selecciona la condicion tecnica al retirar.");
                e.codigo = "CONDICION"; throw e;
            }
            if (!txt(datos.motivoDescripcion)) {
                var m = new Error("La descripcion del motivo es obligatoria.");
                m.codigo = "MOTIVO"; throw m;
            }
            if (DESTINOS.indexOf(txt(datos.destinoTipo)) === -1) {
                var d = new Error("Selecciona el destino de la bomba retirada.");
                d.codigo = "DESTINO"; throw d;
            }
            if (txt(datos.destinoTipo) === "Otra estacion" && !txt(datos.destinoEstacion)) {
                var de = new Error("Indica la estacion de destino.");
                de.codigo = "DESTINO_ESTACION"; throw de;
            }
            if (txt(datos.destinoTipo) === "Otra linea o estacion" && !txt(datos.destinoEstacion)) {
                var dl = new Error("Indica la linea o estacion de destino.");
                dl.codigo = "DESTINO_ESTACION"; throw dl;
            }
            if ((txt(datos.destinoTipo) === "Taller" || txt(datos.destinoTipo) === "Almacen")
                && !txt(datos.destinoDetalle)) {
                var dd = new Error("Indica el nombre del taller o almacen.");
                dd.codigo = "DESTINO_DETALLE"; throw dd;
            }
        }

        function planificar(datos) {
            var tipo = txt(datos.tipoOperacion);
            if ([TIPOS.MONTAJE, TIPOS.DESMONTAJE, TIPOS.REEMPLAZO,
                 TIPOS.TRASLADO, TIPOS.INCORPORACION].indexOf(tipo) === -1) {
                throw Object.assign(new Error("Tipo de movimiento no valido."), { codigo: "TIPO" });
            }
            var p = Object.assign({}, datos);
            p.tipoOperacion = tipo;
            p.bombaInstalada = codigoBomba(datos.bombaInstalada);
            p.bombaRetirada = codigoBomba(datos.bombaRetirada);
            return p;
        }

        function ejecutar(datos, ctx) {
            ctx = ctx || {};
            var op;
            try {
                exigirContexto(ctx);
                op = planificar(datos || {});
            } catch (e) {
                return Promise.reject(e);
            }
            /* Idempotencia: misma clave -> devuelve la misma operacion. */
            var comprobarActivo = (typeof repo.moduloActivo === "function")
                ? Promise.resolve(repo.moduloActivo()).then(function (ok) {
                    if (ok === false) {
                        throw Object.assign(new Error("El modulo de montaje esta desactivado en configuracion."),
                            { codigo: "MODULO_INACTIVO" });
                    }
                })
                : Promise.resolve();
            return comprobarActivo.then(function () {
                return repo.getMovimientoPorClave(op.claveIdempotencia);
            }).then(function (prev) {
                if (prev) return { repetido: true, movimiento: prev, ok: prev.Resultado === "Completado" };
                return ejecutarNuevo(op, ctx);
            });
        }

        function ejecutarNuevo(op, ctx) {
            return Promise.resolve().then(function () {
                return evaluarReglas(op);
            }).then(function (plan) {
                op.id = idGen();
                op.recursos = recursosOperacion(op);
                var cabecera = {
                    Title: op.id,
                    ClaveIdempotencia: op.claveIdempotencia || op.id,
                    TipoOperacion: op.tipoOperacion,
                    PosicionClave: op.posicionClave || "",
                    PosicionOrigenClave: op.posicionOrigenClave || "",
                    PosicionDestinoClave: op.posicionDestinoClave || "",
                    EstacionBombeo: op.estacionBombeo || "",
                    Tajo: op.tajo || "",
                    LineaId: op.lineaId || "",
                    Nivel: op.nivel || "",
                    BombaRetirada: op.bombaRetirada || "",
                    BombaInstalada: op.bombaInstalada || "",
                    OrigenBombaInstalada: op.origenBombaInstalada || "",
                    CondicionRetiro: op.condicionRetiro || "",
                    DestinoTipo: op.destinoTipo || "",
                    DestinoDetalle: op.destinoDetalle || "",
                    DestinoEstacion: op.destinoEstacion || "",
                    MotivoCodigo: op.motivoCodigo || "",
                    MotivoDescripcion: op.motivoDescripcion || "",
                    Observaciones: op.observaciones || "",
                    ReferenciaOT: op.referenciaOT || "",
                    FechaEfectiva: op.fechaEfectiva || reloj(),
                    FechaRegistro: reloj(),
                    UsuarioResponsable: ctx.usuario || "",
                    AsignacionAntes: JSON.stringify(plan.antes),
                    AsignacionDespues: JSON.stringify(plan.despues),
                    SnapshotRetirada: JSON.stringify(plan.fotoRetirada || {}),
                    SnapshotInstalada: JSON.stringify(plan.fotoInstalada || {}),
                    Resultado: "Pendiente",
                    DetalleResultado: "",
                    CorreoEstado: "No"
                };
                return repo.crearMovimiento(cabecera).then(function (mov) {
                    op.id = mov.Title || op.id;
                    return registrarIntento(op.id, "PLANIFICAR", "OK", plan.despues, ctx)
                        .then(function () { return reservarRecursos(op, ctx); })
                        .then(function () {
                            return registrarIntento(op.id, "RESERVAR", "OK", op.recursos, ctx);
                        })
                        .then(function () {
                            /* Revalidacion justo antes de escribir: si el
                               permiso o la sesion cambiaron, se aborta. */
                            if (typeof repo.revalidarAntesDeEscribir === "function") {
                                return repo.revalidarAntesDeEscribir(ctx).then(function (ok) {
                                    if (!ok) throw Object.assign(
                                        new Error("El permiso o la sesion cambiaron antes de escribir."),
                                        { codigo: "SIN_PERMISO" });
                                });
                            }
                        })
                        .then(function () {
                            return repo.commitirOperacion({ operacion: op, plan: plan, ctx: ctx,
                                registrarIntento: function (a, r, d) {
                                    return registrarIntento(op.id, a, r, d, ctx);
                                } });
                        })
                        .then(function (resultado) {
                            return verificarYTerminar(op, plan, resultado, ctx);
                        })
                        .catch(function (error) {
                            var conflicto = error && (error.codigo === "CONFLICTO"
                                || error.codigo === "SIN_PERMISO"
                                || error.codigo === "MODULO_INACTIVO");
                            var accion = conflicto ? "RECHAZAR" : "FALLO";
                            return registrarIntento(op.id, accion, conflicto ? "RECHAZADO" : "PARCIAL",
                                (error && error.message) || error, ctx).then(function () {
                                if (conflicto) return liberarRecursos(op);
                            }).then(function () {
                                return repo.actualizarMovimiento(op.id, {
                                    Resultado: conflicto ? "Fallido" : "Pendiente",
                                    DetalleResultado: (error && error.message) || String(error)
                                });
                            }).then(function () {
                                var e = error instanceof Error ? error : new Error(String(error));
                                e.operacionId = op.id;
                                e.recuperable = !conflicto;
                                throw e;
                            });
                        });
                });
            });
        }

        function evaluarReglas(op) {
            return Promise.resolve().then(function () {
                var necesitaRetiro = (op.tipoOperacion === TIPOS.DESMONTAJE
                    || op.tipoOperacion === TIPOS.REEMPLAZO);
                if (necesitaRetiro) validarRetiro(op);
                var posClave = op.posicionClave || op.posicionOrigenClave;
                var getPos = function (clave) {
                    return Promise.resolve(repo.getPosicion(clave)).then(function (p) {
                        if (!p) throw Object.assign(new Error("Posicion no encontrada: " + clave), { codigo: "POS_NO_EXISTE" });
                        return p;
                    });
                };
                if (op.tipoOperacion === TIPOS.MONTAJE || op.tipoOperacion === TIPOS.INCORPORACION) {
                    return Promise.all([getPos(posClave), buscarMaster(op.bombaInstalada),
                        obtenerAsignacion(op.bombaInstalada)]).then(function (r) {
                        var pos = r[0], master = r[1], asig = r[2];
                        if (txt(pos.bombaInstalada)) throw Object.assign(new Error("La posicion no esta vacante."), { codigo: "POS_OCUPADA" });
                        if (txt(asig.PosicionClave)) {
                            var e = new Error("La bomba ya esta montada en " + asig.PosicionClave + ". Usa Traslado.");
                            e.codigo = "BOMBA_EN_OTRA_POSICION"; throw e;
                        }
                        return armarPlan(op, pos, null, master, getPos);
                    });
                }
                if (op.tipoOperacion === TIPOS.DESMONTAJE) {
                    return getPos(posClave).then(function (pos) {
                        var retirada = op.bombaRetirada || txt(pos.bombaInstalada);
                        if (!txt(pos.bombaInstalada) || txt(pos.bombaInstalada) !== retirada) {
                            throw Object.assign(new Error("La bomba indicada no esta en la posicion."), { codigo: "BOMBA_NO_EN_POSICION" });
                        }
                        op.bombaRetirada = retirada;
                        return buscarMaster(retirada, true).then(function (master) {
                            return armarPlan(op, pos, master, null, getPos);
                        });
                    });
                }
                if (op.tipoOperacion === TIPOS.REEMPLAZO) {
                    return Promise.all([getPos(posClave), buscarMaster(op.bombaInstalada || ""),
                        buscarMaster(op.bombaRetirada || "", true), obtenerAsignacion(op.bombaInstalada)])
                        .then(function (r) {
                        var pos = r[0], entrante = r[1], retirada = r[2], asig = r[3];
                        if (pos.bombaInstalada !== op.bombaRetirada) {
                            throw Object.assign(new Error("La bomba retirada no coincide con la instalada."), { codigo: "BOMBA_NO_EN_POSICION" });
                        }
                        if (op.bombaRetirada === op.bombaInstalada) {
                            throw Object.assign(new Error("La bomba entrante debe ser distinta de la retirada."), { codigo: "MISMA_BOMBA" });
                        }
                        if (txt(asig.PosicionClave)) {
                            var e = new Error("La bomba entrante ya esta montada en " + asig.PosicionClave + ". Usa Traslado.");
                            e.codigo = "BOMBA_EN_OTRA_POSICION"; throw e;
                        }
                        return armarPlan(op, pos, retirada, entrante, getPos);
                    });
                }
                /* TRASLADO. Soporta dos formas:
                   (1) posicion destino vacante: origen -> destino;
                   (2) posicion destino ocupada: relevo (bombaRetirada) con
                       datos de retiro obligatorios. Si el origen no esta
                       gestionado por la app (`origenExterno`), solo se
                       registra el movimiento local y no se toca la posicion
                       externa. */
                var origen = op.posicionOrigenClave;
                var destino = op.posicionDestinoClave;
                var getOrigen = op.origenExterno
                    ? Promise.resolve({ clavePosicion: origen, bombaInstalada: op.bombaInstalada,
                        tajo: op.tajo, lineaId: op.lineaId, nivel: op.nivel })
                    : getPos(origen);
                return Promise.all([getOrigen, getPos(destino), buscarMaster(op.bombaInstalada || "", true),
                    obtenerAsignacion(op.bombaInstalada)]).then(function (r) {
                    var po = r[0], pd = r[1], master = r[2], asig = r[3];
                    if (!op.origenExterno && po.bombaInstalada !== op.bombaInstalada) {
                        throw Object.assign(new Error("La bomba no esta en la posicion de origen."), { codigo: "BOMBA_NO_EN_POSICION" });
                    }
                    if (txt(asig.PosicionClave) && asig.PosicionClave !== origen) {
                        throw Object.assign(new Error("La bomba figura en otra posicion."), { codigo: "BOMBA_EN_OTRA_POSICION" });
                    }
                    if (txt(pd.bombaInstalada)) {
                        if (!op.bombaRetirada || op.bombaRetirada !== txt(pd.bombaInstalada)) {
                            throw Object.assign(new Error("La posicion destino ya tiene otra bomba; "
                                + "indica la bomba retirada para el traslado con reemplazo."),
                                { codigo: "POS_OCUPADA" });
                        }
                        validarRetiro(op);
                        return buscarMaster(op.bombaRetirada, true).then(function (ret) {
                            return armarPlan(op, po, ret, master, getPos, pd);
                        });
                    }
                    return armarPlan(op, po, master, master, getPos, pd);
                });
            });
        }

        function armarPlan(op, posOrigen, masterRetirada, masterInstalada, getPos, posDestinoDado) {
            var posDestino = posDestinoDado || null;
            var origenClave = posOrigen.clavePosicion || posOrigen.titulo;
            var destClave = posDestino ? (posDestino.clavePosicion || posDestino.titulo) : "";
            op.posicionClave = op.posicionClave || origenClave;
            op.tajo = op.tajo || posOrigen.tajo || (posDestino && posDestino.tajo) || "";
            op.lineaId = op.lineaId || posOrigen.lineaId || (posDestino && posDestino.lineaId) || "";
            op.nivel = op.nivel || posOrigen.nivel || (posDestino && posDestino.nivel) || "";
            op.estacionBombeo = op.estacionBombeo || posOrigen.estacionBombeo || "";
            var antes = {
                posicion: posOrigen.clavePosicion || posOrigen.titulo,
                bombaInstalada: posOrigen.bombaInstalada || "",
                bombaRetirada: masterRetirada ? (codigoBomba(masterRetirada.bomba || masterRetirada.Bomba || masterRetirada.Title)) : "",
                origenEntrante: masterInstalada ? (op.origenBombaInstalada || "") : ""
            };
            var despues = {};
            if (op.tipoOperacion === TIPOS.MONTAJE || op.tipoOperacion === TIPOS.INCORPORACION) {
                despues = { posicion: origenClave, bombaInstalada: op.bombaInstalada, estadoPosicion: "en proceso", destinoRetirada: "" };
            } else if (op.tipoOperacion === TIPOS.DESMONTAJE) {
                despues = {
                    posicion: origenClave, bombaInstalada: "", estadoPosicion: "vacante",
                    bombaRetirada: op.bombaRetirada, condicion: op.condicionRetiro,
                    destinoTipo: op.destinoTipo, destinoDetalle: op.destinoDetalle || op.destinoEstacion || ""
                };
            } else if (op.tipoOperacion === TIPOS.REEMPLAZO) {
                despues = {
                    posicion: origenClave, bombaInstalada: op.bombaInstalada, estadoPosicion: "en proceso",
                    bombaRetirada: op.bombaRetirada, condicion: op.condicionRetiro,
                    destinoTipo: op.destinoTipo, destinoDetalle: op.destinoDetalle || op.destinoEstacion || ""
                };
            } else {
                despues = {
                    posicionOrigen: origenClave, posicionDestino: destClave,
                    bombaInstalada: op.bombaInstalada, estadoPosicion: "en proceso",
                    origenExterno: !!op.origenExterno
                };
                if (posDestino && txt(posDestino.bombaInstalada)) {
                    despues.bombaRetiradaDestino = txt(posDestino.bombaInstalada);
                    despues.condicion = op.condicionRetiro;
                    despues.destinoTipo = op.destinoTipo;
                    despues.destinoDetalle = op.destinoDetalle || op.destinoEstacion || "";
                }
            }
            op.bombaRetiradaDestino = (posDestino && txt(posDestino.bombaInstalada)) || "";
            return Promise.resolve({
                antes: antes, despues: despues, posOrigen: posOrigen, posDestino: posDestino,
                fotoRetirada: fotoTecnica(masterRetirada), fotoInstalada: fotoTecnica(masterInstalada)
            });
        }

        function verificarYTerminar(op, plan, resultado, ctx) {
            return Promise.resolve(repo.verificarOperacion({ operacion: op, plan: plan, resultado: resultado }))
                .then(function (ver) {
                    if (!ver || !ver.ok) {
                        var e = new Error("No se pudo verificar el estado final de las asignaciones.");
                        e.codigo = "VERIFICACION"; e.operacionId = op.id; throw e;
                    }
                    return registrarIntento(op.id, "VERIFICAR", "OK", ver.detalle || "", ctx);
                })
                .then(function () {
                    return repo.actualizarMovimiento(op.id, {
                        Resultado: "Completado", DetalleResultado: "Verificado por relectura"
                    });
                })
                .then(function () { return liberarRecursos(op); })
                .then(function () {
                    return { ok: true, repetido: false, movimiento: { Title: op.id,
                        Resultado: "Completado", TipoOperacion: op.tipoOperacion,
                        BombaRetirada: op.bombaRetirada, BombaInstalada: op.bombaInstalada } };
                });
        }

        function reanudar(operacionId, ctx) {
            ctx = ctx || {};
            return Promise.resolve().then(function () {
                exigirContexto(ctx);
                return repo.getMovimiento(operacionId);
            }).then(function (mov) {
                if (!mov) throw Object.assign(new Error("Movimiento no encontrado."), { codigo: "NO_EXISTE" });
                if (mov.Resultado === "Completado") {
                    return { ok: true, yaCompletado: true, movimiento: mov };
                }
                var op = {
                    id: mov.Title,
                    claveIdempotencia: mov.ClaveIdempotencia || mov.Title,
                    tipoOperacion: mov.TipoOperacion,
                    posicionClave: mov.PosicionClave,
                    posicionOrigenClave: mov.PosicionOrigenClave,
                    posicionDestinoClave: mov.PosicionDestinoClave,
                    bombaRetirada: mov.BombaRetirada,
                    bombaInstalada: mov.BombaInstalada,
                    condicionRetiro: mov.CondicionRetiro,
                    destinoTipo: mov.DestinoTipo,
                    destinoDetalle: mov.DestinoDetalle,
                    destinoEstacion: mov.DestinoEstacion,
                    motivoCodigo: mov.MotivoCodigo,
                    motivoDescripcion: mov.MotivoDescripcion,
                    observaciones: mov.Observaciones,
                    referenciaOT: mov.ReferenciaOT,
                    fechaEfectiva: mov.FechaEfectiva
                };
                return reservarRecursos(op, ctx).then(function () {
                    /* Reconstruye el plan desde el estado persistido: el
                       reintento continua la MISMA operacion y no crea otra. */
                    if (op.tipoOperacion === TIPOS.MONTAJE || op.tipoOperacion === TIPOS.INCORPORACION) {
                        return Promise.all([repo.getPosicion(op.posicionClave),
                            buscarMaster(op.bombaInstalada)]).then(function (r) {
                            return armarPlan(op, r[0] || { clavePosicion: op.posicionClave },
                                null, r[1], repo.getPosicion);
                        });
                    }
                    if (op.tipoOperacion === TIPOS.DESMONTAJE) {
                        return repo.getPosicion(op.posicionClave).then(function (p) {
                            var b = op.bombaRetirada || txt(p && p.bombaInstalada);
                            return buscarMaster(b).then(function (m) {
                                return armarPlan(Object.assign({}, op, {
                                    bombaRetirada: b,
                                    posicionClave: op.posicionClave || (p && p.clavePosicion)
                                }), p, m, null, repo.getPosicion);
                            });
                        });
                    }
                    if (op.tipoOperacion === TIPOS.REEMPLAZO) {
                        return Promise.all([repo.getPosicion(op.posicionClave),
                            buscarMaster(op.bombaRetirada), buscarMaster(op.bombaInstalada)])
                            .then(function (r) {
                            return armarPlan(op, r[0], r[1], r[2], repo.getPosicion);
                        });
                    }
                    return Promise.all([repo.getPosicion(op.posicionOrigenClave),
                        repo.getPosicion(op.posicionDestinoClave),
                        buscarMaster(op.bombaInstalada)]).then(function (r) {
                        return armarPlan(op, r[0], r[2], r[2], repo.getPosicion, r[1]);
                    });
                }).then(function (plan) {
                    return repo.reanudarCommit({ operacion: op, plan: plan, ctx: ctx,
                        registrarIntento: function (a, r, d) { return registrarIntento(op.id, a, r, d, ctx); } });
                }).then(function (resultado) {
                    return verificarYTerminar(op, {}, resultado, ctx);
                }).catch(function (error) {
                    return registrarIntento(op.id, "REANUDAR_FALLO", "PARCIAL",
                        (error && error.message) || error, ctx).then(function () {
                        var e = error instanceof Error ? error : new Error(String(error));
                        e.operacionId = op.id; e.recuperable = true; throw e;
                    });
                });
            });
        }

        function bombasSinEstacion() {
            return Promise.resolve(repo.listarAsignaciones()).then(function (filas) {
                return (filas || []).filter(function (a) {
                    return !txt(a.PosicionClave) && txt(a.Bomba);
                }).map(function (a) {
                    var destino = txt(a.DestinoTipo);
                    var etiqueta = destino === "Taller" ? "En taller"
                        : destino === "Almacen" ? "En almacen"
                        : destino === "Otra estacion" ? "Traslado a estacion"
                        : (txt(a.DestinoDetalle) ? txt(a.DestinoDetalle) : "Pendiente de ubicacion");
                    return Object.assign({}, a, { etiquetaUbicacion: etiqueta });
                });
            });
        }

        /* Migracion en seco: no escribe nada. */
        function simularMigracion(entrada, opcionesMig) {
            opcionesMig = opcionesMig || {};
            var posiciones = (entrada.posiciones || []).map(normalizarPosicion);
            var activos = entrada.activos || [];
            var asignaciones = entrada.asignaciones || [];
            var maestroPorBomba = {}, estaPorBomba = {};
            activos.forEach(function (a) {
                var b = codigoBomba(a.Bomba || a.bomba || a.Title || "");
                if (b) maestroPorBomba[b] = a;
                var e = txt(a.Estacion || a.EstacionTittle || a.estacion);
                if (b && e) estaPorBomba[b] = e;
            });
            var porBomba = {}, porClave = {}, inconsistencias = [];
            posiciones.forEach(function (p) {
                var b = codigoBomba(p.bombaInstalada || p.titulo);
                if (p.clavePosicion) {
                    if (porClave[p.clavePosicion]) {
                        inconsistencias.push({ tipo: "POSICION_DUPLICADA", clave: p.clavePosicion, detalle: "Dos filas comparten ClavePosicion." });
                    }
                    porClave[p.clavePosicion] = p;
                }
                if (b) {
                    if (!porBomba[b]) porBomba[b] = [];
                    porBomba[b].push(p);
                }
                if (p.estacionBombeo && !/^ESTA\d{3}$/.test(p.estacionBombeo)) {
                    inconsistencias.push({ tipo: "ESTA_INVALIDO", clave: p.clavePosicion || p.titulo, detalle: p.estacionBombeo });
                }
            });
            var duplicadas = Object.keys(porBomba).filter(function (b) { return porBomba[b].length > 1; });
            duplicadas.forEach(function (b) {
                inconsistencias.push({
                    tipo: "BOMBA_DUPLICADA", bomba: b,
                    detalle: porBomba[b].map(function (p) { return p.titulo || p.clavePosicion; }).join(", ")
                });
            });
            var sinAsignacion = Object.keys(maestroPorBomba).filter(function (b) { return !porBomba[b]; });
            var bombaCompartida = [];
            if (opcionesMig.compartidas && opcionesMig.compartidas.length) {
                bombaCompartida = opcionesMig.compartidas.map(function (b) {
                    var c = codigoBomba(b);
                    return { bomba: c, fisicaUnica: true, montajes: porBomba[c] ? porBomba[c].length : 0 };
                });
            }
            var posicionesPropuestas = posiciones.map(function (p) {
                var b = codigoBomba(p.bombaInstalada || p.titulo);
                return {
                    origen: p.titulo,
                    clavePosicion: p.clavePosicion || (p.titulo ? "POS-" + p.titulo : ""),
                    estacionBombeo: p.estacionBombeo || estaPorBomba[b] || "",
                    bombaInstalada: b,
                    tajo: p.tajo, lineaId: p.lineaId, nivel: p.nivel,
                    estado: p.estado
                };
            });
            return {
                simulado: true,
                filasEstaciones: posiciones.length,
                posicionesFisicas: posicionesPropuestas.length,
                bombasFisicasUnicas: Object.keys(porBomba).length,
                bombasCompartidas: bombaCompartida,
                relacionesEsta: posicionesPropuestas.filter(function (p) { return p.estacionBombeo; }).length,
                bombasSinAsignacion: sinAsignacion,
                duplicadas: duplicadas,
                inconsistencias: inconsistencias,
                posicionesPropuestas: posicionesPropuestas,
                asignacionesExistentes: asignaciones.length,
                escritura: opcionesMig.dryRun !== false ? "NINGUNA (dry-run)" : "BLOQUEADA"
            };
        }

        /* Clasifica las bombas de BomActivos para el selector contextual.
           Cruza maestro (Ellipse), posiciones locales (BomEstaciones),
           asignaciones gestionadas (BomAsignacionesBombas), líneas y tajos.
           Nunca oculta bombas montadas en otras líneas: las marca para que
           el usuario vea su ubicación real y decida un traslado explícito. */
        function clasificarCandidatos(entrada) {
            entrada = entrada || {};
            var maestros = entrada.maestros || [];
            var posiciones = (entrada.posiciones || []).map(normalizarPosicion);
            var asignaciones = entrada.asignaciones || [];
            var lineas = entrada.lineas || [];
            var lineaNombre = {};
            lineas.forEach(function (l) {
                var t = txt(l.Title || l.title || l);
                if (t) lineaNombre[t.toUpperCase()] = txt(l.Nombre || l.nombre || t);
            });
            var posPorBomba = {}, posPorClave = {};
            posiciones.forEach(function (p) {
                posPorClave[txt(p.clavePosicion).toUpperCase()] = p;
                if (txt(p.bombaInstalada)) {
                    var b = codigoBomba(p.bombaInstalada).toUpperCase();
                    if (!posPorBomba[b]) posPorBomba[b] = [];
                    posPorBomba[b].push(p);
                }
            });
            var asigPorBomba = {};
            asignaciones.forEach(function (a) {
                var b = codigoBomba(a.Bomba || a.BombaCodigo || "").toUpperCase();
                if (b) asigPorBomba[b] = a;
            });
            var tajoDest = txt(entrada.tajoDestino).toUpperCase();
            var lineaDest = txt(entrada.lineaDestino).toUpperCase();
            var posDest = txt(entrada.posicionDestino).toUpperCase();
            var actual = codigoBomba(entrada.bombaActual || "").toUpperCase();
            var q = txt(entrada.consulta).toLowerCase();

            var salida = [];
            maestros.forEach(function (m) {
                var cod = txt(m.Bomba || m.bomba);
                if (!cod) return;
                var clave = cod.toUpperCase();
                var est = txt(m.Estacion || m.EstacionTittle);
                var tajoMaestro = txt(m.Ubicacion || m.Tajo);
                var lineaMaestro = txt(m.Linea);
                var textoBusqueda = [cod, m.ModeloBomba, m.Motor, m.TipoMotor, est,
                    m.Ubicacion, m.Linea, m.Posicion].join(" ").toLowerCase();
                if (q && textoBusqueda.indexOf(q) === -1) return;

                var asign = asigPorBomba[clave] || null;
                var posLocal = posPorBomba[clave] || [];
                var poseria = posLocal[0] || null;
                var asignPos = asign ? txt(asign.PosicionClave) : "";
                var situacion = "ubicacion_sin_verificar";
                var etiqueta = "Ubicación sin verificar";
                var posKey = "";
                var tajo = "";
                var lineaId = "";
                var nivel = "";
                var lineaNom = "";
                var destinoTipo = txt(asign && asign.DestinoTipo);
                var destinoDetalle = txt(asign && asign.DestinoDetalle);
                var fuente = "maestro";

                if (clave === actual) {
                    situacion = "bomba_actual";
                    etiqueta = "Bomba actual (retirada)";
                } else if (asignPos || (asign && destinoTipo) || poseria) {
                    if (asignPos) {
                        var p = posPorClave[asignPos.toUpperCase()] || poseria;
                        tajo = txt(p && p.tajo) || tajoMaestro;
                        lineaId = txt(p && p.lineaId) || lineaMaestro;
                        nivel = txt(p && p.nivel);
                        posKey = asignPos;
                    } else if (poseria) {
                        tajo = poseria.tajo;
                        lineaId = poseria.lineaId;
                        nivel = poseria.nivel;
                        posKey = poseria.clavePosicion;
                    }
                    lineaNom = lineaNombre[txt(lineaId).toUpperCase()] || "";
                    if (asignPos || poseria) {
                        var mismaLinea = lineaDest && txt(lineaId).toUpperCase() === lineaDest;
                        situacion = mismaLinea ? "montada_misma_linea" : "montada_otra_linea";
                        etiqueta = mismaLinea ? "Montada en esta línea" : "Montada en otra línea";
                        fuente = "local";
                    } else if (/^taller/i.test(destinoTipo)) {
                        situacion = "taller"; etiqueta = "En taller"; fuente = "local";
                    } else if (/^almac/i.test(destinoTipo)) {
                        situacion = "almacen"; etiqueta = "En almacén"; fuente = "local";
                    } else if (/sin asignacion/i.test(destinoTipo)) {
                        situacion = "sin_asignacion"; etiqueta = "Sin asignación"; fuente = "local";
                    } else {
                        situacion = "ubicacion_sin_verificar";
                        etiqueta = "Ubicación sin verificar";
                    }
                } else if (/^taller/i.test(tajoMaestro) || /taller/i.test(txt(m.Referencia))) {
                    situacion = "taller";
                    etiqueta = "En taller (maestro)";
                    destinoDetalle = tajoMaestro || m.Referencia || "";
                } else if (/^almac/i.test(tajoMaestro)) {
                    situacion = "almacen"; etiqueta = "En almacén (maestro)";
                    destinoDetalle = tajoMaestro;
                } else if (est || tajoMaestro || lineaMaestro) {
                    /* El maestro lo ubica en una estación/línea: está instalada
                       o asociada. No se muestra como disponible directo. */
                    tajo = tajoMaestro;
                    lineaId = lineaMaestro;
                    lineaNom = lineaNombre[lineaMaestro.toUpperCase()] || "";
                    situacion = (lineaDest && lineaMaestro.toUpperCase() === lineaDest)
                        ? "montada_misma_linea" : "montada_otra_linea";
                    etiqueta = "Montada en otra línea";
                    fuente = "maestro";
                }

                var discrepancia = "";
                if (poseria && tajoMaestro && txt(poseria.tajo) &&
                    txt(poseria.tajo).toUpperCase() !== tajoMaestro.toUpperCase()) {
                    discrepancia = "Maestro Ellipse: " + tajoMaestro
                        + " | Asignación local: " + poseria.tajo;
                }
                if (asignPos && posLocal.length &&
                    !posLocal.some(function (p) {
                        return txt(p.clavePosicion).toUpperCase() === asignPos.toUpperCase();
                    })) {
                    discrepancia = (discrepancia ? discrepancia + " · " : "")
                        + "Asignación local apunta a " + asignPos + " sin fila de posición coincidente";
                }

                var permitido = false;
                if (situacion === "sin_asignacion" || situacion === "ubicacion_sin_verificar"
                    || situacion === "taller" || situacion === "almacen") {
                    permitido = situacion !== "ubicacion_sin_verificar";
                } else if (situacion === "montada_otra_linea") {
                    permitido = true; /* requiere traslado explícito */
                } else if (situacion === "montada_misma_linea") {
                    permitido = false;
                }
                salida.push({
                    bomba: cod,
                    modelo: txt(m.ModeloBomba),
                    motor: txt(m.Motor),
                    tipoMotor: txt(m.TipoMotor),
                    estacion: est,
                    tajo: tajo || tajoMaestro,
                    lineaId: lineaId || lineaMaestro,
                    lineaNombre: lineaNom,
                    nivel: nivel || txt(m.Posicion),
                    posicion: posKey,
                    condicion: txt(m.EstadoBomba),
                    situacion: situacion,
                    etiqueta: etiqueta,
                    destinoTipo: destinoTipo,
                    destinoDetalle: destinoDetalle,
                    fuente: fuente,
                    discrepancia: discrepancia,
                    seleccionDirecta: permitido,
                    requiereTraslado: situacion === "montada_otra_linea",
                    accionSugerida: situacion === "montada_otra_linea" ? "traslado"
                        : (situacion === "taller" || situacion === "almacen" || situacion === "sin_asignacion"
                            ? "montaje" : "revisar")
                });
            });
            var orden = {
                montada_otra_linea: 1, taller: 2, almacen: 3, sin_asignacion: 4,
                ubicacion_sin_verificar: 5, montada_misma_linea: 6, bomba_actual: 7
            };
            salida.sort(function (a, b) {
                var oa = orden[a.situacion] || 9, ob = orden[b.situacion] || 9;
                if (oa !== ob) return oa - ob;
                return a.bomba.localeCompare(b.bomba);
            });
            return salida;
        }

        return {
            clasificarCandidatos: clasificarCandidatos,
            ejecutar: ejecutar,
            reanudar: reanudar,
            bombasSinEstacion: bombasSinEstacion,
            planificar: planificar,
            validarRetiro: validarRetiro,
            permisoValido: permisoValido,
            recursosOperacion: recursosOperacion,
            simularMigracion: simularMigracion,
            CONDICIONES: CONDICIONES,
            DESTINOS: DESTINOS,
            TIPOS: TIPOS
        };
    }

    var api = {
        crearEngine: crearEngine,
        codigoBomba: codigoBomba,
        CONDICIONES: CONDICIONES,
        DESTINOS: DESTINOS,
        TIPOS: TIPOS
    };
    root.MontajeCore = api;
    if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : this));
