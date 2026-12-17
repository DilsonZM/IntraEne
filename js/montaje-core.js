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
    var DESTINOS = ["Otra linea o posicion", "Taller", "Almacen", "Sin asignacion"];
    var DESTINO_PENDIENTE = "Ubicacion pendiente de confirmar";

    function normalizarDestino(v) {
        var s = txt(v).toLowerCase();
        if (!s) return "";
        if (s.indexOf("taller") !== -1) return "Taller";
        if (s.indexOf("almac") !== -1 || s.indexOf("reserva") !== -1 || s.indexOf("bodega") !== -1) return "Almacen";
        if (s.indexOf("sin asign") !== -1 || s.indexOf("sin estaci") !== -1) return "Sin asignacion";
        if (s.indexOf("otra") !== -1 || s.indexOf("linea") !== -1 || s.indexOf("posici") !== -1
            || s.indexOf("estacion") !== -1) return "Otra linea o posicion";
        return txt(v);
    }

    function fechaValida(v) {
        var s = txt(v);
        if (!s) return false;
        var d = new Date(s);
        return !isNaN(d.getTime());
    }

    function opcionDestino(datos) {
        if (datos.ubicacionPendiente === true) return DESTINO_PENDIENTE;
        var det = txt(datos.destinoDetalle);
        if (txt(datos.destinoTipo) === "Sin asignacion" && !det) return DESTINO_PENDIENTE;
        return det || txt(datos.destinoEstacion);
    }

    function numeroOTexto(v) { return typeof v === "number" && isFinite(v) ? String(v) : txt(v); }

    function clavePosicionDeFila(fila) {
        fila = fila || {};
        var existe = txt(fila.ClavePosicion || fila.clavePosicion);
        if (existe) return existe;
        var id = fila.Id || fila.id || fila.ID;
        return id ? "POS-" + id : "";
    }

    function normalizarComparable(s) {
        return txt(s).normalize ? txt(s).normalize("NFD").replace(/[\u0300-\u036f]/g, "")
            .toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim()
            : txt(s).toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();
    }

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function ahoraISO() { return new Date().toISOString(); }

    function codigoBomba(v) {
        var s = txt(v);
        var m = s.match(/(\d{7}(?:-\d)?)/);
        return m ? m[1] : s;
    }

    /* Identidad real de una fila de BomActivos. En el maestro conviven filas
       con Bomba = DO/DI/N/A y el código real en Referencia o en Title
       (BOMBA-5000128). Se usa el primer código válido y se informa el motivo
       cuando no hay ninguno: no se excluye en silencio. */
    function esCodigoBombaValido(v) {
        return /^\d{7}(?:-\d)?$/.test(txt(v));
    }

    function identidadMaestro(row) {
        row = row || {};
        var candidatos = [row.Bomba, row.bomba, row.Referencia, row.referencia, row.Title, row.title];
        /* Un Title tipo BOMBA-5000128 contiene el código tras el prefijo. */
        candidatos = candidatos.concat([
            row.Title, row.title
        ]);
        for (var i = 0; i < candidatos.length; i++) {
            var s = txt(candidatos[i]);
            if (!s) continue;
            if (esCodigoBombaValido(s)) return s;
            var m = s.match(/(?:^|\b)(?:BOMBA[-_ ]?)(\d{7}(?:-\d)?)(?:\b|$)/i);
            if (m && esCodigoBombaValido(m[1])) return m[1];
        }
        return "";
    }

    function motivoExclusionMaestro(row) {
        row = row || {};
        if (!txt(row.Bomba || row.bomba)) {
            if (txt(row.Title || row.title)) return "Sin código de bomba en Bomba/Referencia (Title: " + txt(row.Title) + ")";
            return "Registro sin código de bomba";
        }
        return "Identificador no numérico sin Referencia utilizable: " + txt(row.Bomba);
    }

    function analizarMaestros(maestros) {
        var validos = [], excluidos = [], vistos = Object.create(null);
        (maestros || []).forEach(function (m) {
            var cod = identidadMaestro(m);
            if (!cod) {
                excluidos.push({
                    bomba: txt(m && (m.Bomba || m.Title)) || "[sin código]",
                    titulo: txt(m && m.Title),
                    motivo: motivoExclusionMaestro(m)
                });
                return;
            }
            var clave = cod.toUpperCase();
            if (vistos[clave]) {
                /* Se conserva la fila con Bomba numérica (es la identidad
                   oficial) y se informa la duplicada. */
                if (esCodigoBombaValido(m && m.Bomba) && !esCodigoBombaValido(vistos[clave].row && vistos[clave].row.Bomba)) {
                    excluidos.push({ bomba: vistos[clave].codigo, titulo: vistos[clave].row.Title,
                        motivo: "Registro duplicado en BomActivos; se conserva la fila con Bomba numérica" });
                    vistos[clave] = { codigo: cod, row: m };
                } else {
                    excluidos.push({ bomba: cod, titulo: m && m.Title,
                        motivo: "Registro duplicado en BomActivos; se conserva el primero" });
                }
                return;
            }
            vistos[clave] = { codigo: cod, row: m };
            validos.push({ codigo: cod, row: m });
        });
        return { validos: validos, excluidos: excluidos };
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
            nivel: numeroOTexto(p.Nivel != null ? p.Nivel : p.nivel),
            estado: txt(p.Estado || p.estado),
            reservaOperacion: txt(p.ReservaOperacionId || p.reservaOperacion),
            etag: txt(p.__etag || p.etag),
            crudo: p
        };
    }

    function clavePosicion(p) {
        p = normalizarPosicion(p);
        return p.clavePosicion || (p.id ? "POS-" + p.id : "");
    }

    function clavePosicionDeFila(fila) {
        fila = fila || {};
        var existe = txt(fila.ClavePosicion || fila.clavePosicion);
        if (existe) return existe;
        var id = fila.Id || fila.id || fila.ID;
        return id ? "POS-" + id : "";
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
                var e = new Error("Sin conexión: los movimientos solo se ejecutan en línea.");
                e.codigo = "OFFLINE"; throw e;
            }
            if (!permisoValido(ctx.permisos)) {
                var p = new Error("Tu rol no tiene permiso para gestionar montaje y desmontaje.");
                p.codigo = "SIN_PERMISO"; throw p;
            }
            if (!ctx.migracionCompletada) {
                var m = new Error("El módulo aún no está habilitado: falta migración/validación.");
                m.codigo = "MODULO_INACTIVO"; throw m;
            }
        }

        function claveRecurso(tipo, valor) {
            return tipo + ":" + txt(valor).toUpperCase();
        }

        function recursosOperacion(op) {
            var out = [];
            function add(tipo, valor) { if (txt(valor)) out.push(claveRecurso(tipo, valor)); }
            /* Un origen externo no es una posicion gestionada: no se reserva
               en BomEstaciones. */
            if (!op.origenExterno) add("POS", op.posicionOrigenClave || op.posicionClave);
            if (!op.origenExterno || op.posicionDestinoClave) add("POS", op.posicionDestinoClave);
            add("POS", op.posicionRetiradaDestino);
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
                            var e = new Error("Recurso " + r + " reservado por otra operación"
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

        /* ---------- VALIDACION DEL RECORRIDO COMPACTO ----------
           Solo se validan los campos que el usuario ve:
             ? Destino de la retirada (obligatorio).
             ? Ubicacion correspondiente (obligatoria si el destino la exige).
             ? Para el REEMPLAZO: la bomba entrante debe existir y NO estar
               montada en otra posición (esa se desmonta antes, por separado).
           La condicion tecnica, el motivo, la aptitud, la fecha y la OT ya no
           se piden: no se inventan ni se exigen como requisitos ocultos. */
        function validarRetiro(datos) {
            if (!datos) return false;
            /* Un MONTAJE en posicion vacante no tiene retirada: no hay
               destino que registrar. */
            if (datos.tipoOperacion === "Montaje" || datos.tipoOperacion === "Incorporacion") return true;
            var destino = normalizarDestino(datos.destinoTipo);
            if (!destino) {
                var d0 = new Error("Elige a donde queda la bomba retirada.");
                d0.codigo = "DESTINO"; throw d0;
            }
            if (destino === "Taller" || destino === "Almacen") {
                var nombre = txt(datos.destinoDetalle);
                if (!nombre) {
                    var dm = new Error(destino === "Taller"
                        ? "Escribe el nombre del taller."
                        : "Escribe el nombre del almacen.");
                    dm.codigo = "DESTINO_DETALLE"; throw dm;
                }
            }
            if (destino === "Sin asignacion") {
                if (!txt(datos.destinoDetalle)) {
                    var ds = new Error("Escribe la ubicacion conocida de la bomba, "
                        + "o elige la opcion de ubicacion pendiente.");
                    ds.codigo = "DESTINO_DETALLE"; throw ds;
                }
            }
            if (destino === "Otra linea o posicion") {
                /* Se acepta una posicion gestionada (elegida con los selectores
                   dependientes) o un destino descrito. Registrar el destino
                   NO es confirmar otro montaje. */
                if (!txt(datos.posicionDestinoClave) && !txt(datos.destinoDetalle)) {
                    var dt = new Error("Elige la línea y la posición de destino.");
                    dt.codigo = "DESTINO_LINEA"; throw dt;
                }
            }
        }

        function planificar(datos) {
            var tipo = txt(datos.tipoOperacion);
            if ([TIPOS.MONTAJE, TIPOS.DESMONTAJE, TIPOS.REEMPLAZO,
                 TIPOS.TRASLADO, TIPOS.INCORPORACION].indexOf(tipo) === -1) {
                throw Object.assign(new Error("Tipo de movimiento no válido."), { codigo: "TIPO" });
            }
            var p = Object.assign({}, datos);
            p.tipoOperacion = tipo;
            p.bombaInstalada = codigoBomba(datos.bombaInstalada);
            p.bombaRetirada = codigoBomba(datos.bombaRetirada);
            p.destinoTipo = normalizarDestino(datos.destinoTipo);
            /* Fecha efectiva: el formulario la precarga con la hora actual;
               si no llega, se toma el instante de registro (nunca se deja
               vacia en una operacion persistida). */
            if (!txt(p.fechaEfectiva)) p.fechaEfectiva = reloj();
            if (p.destinoTipo !== "Sin asignacion") p.ubicacionPendiente = false;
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
                        throw Object.assign(new Error("El módulo de montaje está desactivado en configuración."),
                            { codigo: "MODULO_INACTIVO" });
                    }
                })
                : Promise.resolve();
            return comprobarActivo.then(function () {
                return repo.getMovimientoPorClave(op.claveIdempotencia);
            }).then(function (prev) {
                if (prev) return { repetido: true, movimiento: prev, ok: prev.Resultado === "Completado" };
                /* PUNTO 3: se comprueba la reserva de las bombas ANTES de
                   entrar en la operacion. Si una está reservada por OTRA
                   operacion se aborta aqui: no se crea cabecera, no se
                   registra intento y la reserva ajena NO se libera. */
                return consultarReservasBloqueantes(op, prev && prev.Title).then(function (bloqueos) {
                    if (bloqueos && bloqueos.length) {
                        var detalle = bloqueos.map(function (x) {
                            if (x.estado === "colgada") {
                                return "la bomba " + x.bomba + " tiene una reserva colgada de la operación "
                                    + (x.operacion || "sin identificar")
                                    + (x.resultadoOperacion ? " (" + x.resultadoOperacion + ")" : "")
                                    + "; esa reserva no se libera desde aquí y requiere el "
                                    + "procedimiento de recuperación";
                            }
                            return "la bomba " + x.bomba + (x.operacion
                                ? " está reservada por la operación " + x.operacion
                                : " está reservada por otra operación");
                        }).join("; ");
                        var e = new Error("No se aplico el movimiento: " + detalle + ".");
                        e.codigo = "RESERVA_BLOQUEANTE";
                        e.operacionBloqueante = bloqueos[0].operacion || "";
                        e.bombasReservadas = bloqueos;
                        throw e;
                    }
                    return ejecutarNuevo(op, ctx);
                });
            });
        }

        function ejecutarNuevo(op, ctx) {
            return Promise.resolve().then(function () {
                return evaluarReglas(op);
            }).then(function (plan) {
                op.id = idGen();
                op.recursos = recursosOperacion(op);
                /* Campos logicos que no tienen columna propia se conservan
                   dentro de los JSON de auditoria, sin crear columnas nuevas
                   ni tocar BomCod/BomActivos. */
                var extra = {
                    origenBombaInstalada: op.origenBombaInstalada || "",
                    origenExterno: !!op.origenExterno,
                    requiereTraslado: !!op.requiereTraslado,
                    trasladoConfirmado: op.trasladoConfirmado === true,
                    posicionOrigenEntrante: op.posicionOrigenClave || "",
                    origenEntranteExterno: !!op.origenExterno,
                    vieneDeTaller: !!op.vieneDeTaller,
                    liberacionConfirmada: op.liberacionConfirmada === true,
                    liberacionResponsable: op.liberacionResponsable || "",
                    liberacionReferencia: op.liberacionReferencia || "",
                    ubicacionPendiente: op.ubicacionPendiente === true,
                    montajeConfirmado: op.montajeConfirmado === true,
                    posicionRetiradaDestino: op.posicionRetiradaDestino || "",
                    condicionEntrante: op.condicionEntrante || "",
                    estadoOperativoPrevio: op.estadoOperativoPrevio || "",
                    estadoOperativoFecha: op.estadoOperativoFecha || "",
                    destinatarioCorreo: (op.destinatarioCorreo
                        || (root.CONFIG && root.CONFIG.montaje && root.CONFIG.montaje.destinatarioCorreo)
                        || (root.CONFIG && root.CONFIG.sharePoint && root.CONFIG.sharePoint.montaje
                            && root.CONFIG.sharePoint.montaje.destinatarioCorreo) || "")
                };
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
                    AsignacionAntes: JSON.stringify(Object.assign({}, plan.antes, { extra: extra })),
                    AsignacionDespues: JSON.stringify(Object.assign({}, plan.despues, { extra: extra })),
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
                                        new Error("El permiso o la sesión cambiaron antes de escribir."),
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

        /* Reservas vigentes que bloquean una operacion. Solo LECTURA:
           no escribe ni libera nada. La reserva ajena NUNCA se libera
           automaticamente: se informa al usuario. */
        function consultarReservasBloqueantes(op, operacionPropia) {
            var bombas = [];
            function add(b) {
                var v = txt(b);
                if (v && bombas.indexOf(v) === -1) bombas.push(v);
            }
            add(op.bombaInstalada);
            add(op.bombaRetirada);
            if (typeof repo.consultarReserva !== "function") {
                return Promise.resolve([]);
            }
            var propia = txt(operacionPropia);
            return bombas.reduce(function (p, b) {
                return p.then(function (acum) {
                    return repo.consultarReserva(b).then(function (r) {
                        if (r && r.reservada && (!propia || txt(r.operacion) !== propia)) {
                            /* La reserva propia (la de la operacion que ya
                               existe con esta misma clave) NO bloquea: esa
                               operacion se reanuda, no se duplica. */
                            var op = txt(r.operacion);
                            var pend = { bomba: b, operacion: op, estado: "activa" };
                            if (op && typeof repo.getMovimiento === "function") {
                                return repo.getMovimiento(op).then(function (mov) {
                                    if (mov && mov.Resultado && mov.Resultado !== "Pendiente") {
                                        /* Reserva COLGADA: la operacion que
                                           la tomo ya no esta pendiente. Se
                                           informa con precision; NO se
                                           libera automaticamente. */
                                        pend.estado = "colgada";
                                        pend.resultadoOperacion = mov.Resultado;
                                    } else if (!mov) {
                                        pend.estado = "colgada";
                                        pend.resultadoOperacion = "";
                                    }
                                    acum.push(pend);
                                    return acum;
                                }).catch(function () { acum.push(pend); return acum; });
                            }
                            acum.push(pend);
                        }
                        return acum;
                    }).catch(function () { return acum; });
                });
            }, Promise.resolve([]));
        }

        function evaluarReglas(op) {
            return Promise.resolve().then(function () {
                var necesitaRetiro = (op.tipoOperacion === TIPOS.DESMONTAJE
                    || op.tipoOperacion === TIPOS.REEMPLAZO
                    || op.tipoOperacion === TIPOS.TRASLADO);
                var getPos = function (clave) {
                    return Promise.resolve(repo.getPosicion(clave)).then(function (p) {
                        if (!p) throw Object.assign(new Error("Posición no encontrada: " + clave), { codigo: "POS_NO_EXISTE" });
                        return normalizarPosicion(p);
                    });
                };
                var claveDest = function (op2) {
                    return op2.posicionDestinoClave || (op2.posicionOrigenClave !== op2.posicionClave
                        ? op2.posicionClave : "") || "";
                };

                if (op.tipoOperacion === TIPOS.MONTAJE || op.tipoOperacion === TIPOS.INCORPORACION) {
                    return Promise.all([getPos(op.posicionClave), buscarMaster(op.bombaInstalada),
                        obtenerAsignacion(op.bombaInstalada), getPos(op.posicionOrigenClave || op.posicionClave)]).then(function (r) {
                        var pos = r[0], master = r[1], asig = r[2];
                        if (txt(pos.bombaInstalada)) {
                            var occ = new Error("La posición no está vacante. Contiene la bomba " + pos.bombaInstalada + ".");
                            occ.codigo = "POS_OCUPADA"; throw occ;
                        }
                        var posAsig = txt(asig.PosicionClave);
                        if (posAsig && posAsig !== clavePosicion(pos)) {
                            var e = new Error("La bomba ya está montada en " + posAsig + ". Usa Traslado.");
                            e.codigo = "BOMBA_EN_OTRA_POSICION"; throw e;
                        }
                        return armarPlan(op, pos, null, master, getPos);
                    });
                }

                if (op.tipoOperacion === TIPOS.DESMONTAJE) {
                    return getPos(op.posicionClave).then(function (pos) {
                        var retirada = op.bombaRetirada || txt(pos.bombaInstalada);
                        if (!txt(pos.bombaInstalada) || txt(pos.bombaInstalada) !== retirada) {
                            throw Object.assign(new Error("La bomba indicada no está en la posición."), { codigo: "BOMBA_NO_EN_POSICION" });
                        }
                        op.bombaRetirada = retirada;
                        validarRetiro(op);
                        return Promise.all([buscarMaster(retirada, true),
                            op.posicionDestinoClave ? getPos(op.posicionDestinoClave) : Promise.resolve(null)])
                            .then(function (r) {
                            var master = r[0], pd = r[1];
                            if (pd && op.montajeConfirmado === true) {
                                if (txt(pd.bombaInstalada) && txt(pd.bombaInstalada) !== retirada) {
                                    throw Object.assign(new Error("La posición destino ya está ocupada por "
                                        + pd.bombaInstalada + ". No se puede confirmar el montaje directo; "
                                        + "use un reemplazo o un traslado con relevo."), { codigo: "POS_OCUPADA" });
                                }
                                if (!txt(pd.bombaInstalada) && op.destinoTipo !== "Otra linea o posicion") {
                                    op.destinoTipo = "Otra linea o posicion";
                                }
                                return armarPlan(op, pos, master, null, getPos, pd);
                            }
                            return armarPlan(op, pos, master, null, getPos);
                        });
                    });
                }

                if (op.tipoOperacion === TIPOS.REEMPLAZO) {
                    return Promise.all([getPos(op.posicionClave), buscarMaster(op.bombaInstalada || ""),
                        buscarMaster(op.bombaRetirada || "", true), obtenerAsignacion(op.bombaInstalada),
                        op.posicionDestinoClave ? getPos(op.posicionDestinoClave) : Promise.resolve(null)])
                        .then(function (r) {
                        var pos = r[0], entrante = r[1], retirada = r[2], asig = r[3], pd = r[4];
                        if (pos.bombaInstalada !== op.bombaRetirada) {
                            throw Object.assign(new Error("La bomba retirada no coincide con la instalada."),
                                { codigo: "BOMBA_NO_EN_POSICION" });
                        }
                        if (op.bombaRetirada === op.bombaInstalada) {
                            throw Object.assign(new Error("La bomba entrante debe ser distinta de la retirada."),
                                { codigo: "MISMA_BOMBA" });
                        }
                        validarRetiro(op);
                        var posAsig = txt(asig.PosicionClave);
                        var vieneMontada = !!posAsig && posAsig !== clavePosicion(pos);
                        if (vieneMontada) {
                            /* REGLA v16.41: una entrante montada NO se traslada
                               sola. Hay que registrar antes su desmontaje en el
                               origen: el reemplazo queda BLOQUEADO. */
                            throw Object.assign(new Error("La bomba " + op.bombaInstalada
                                + " figura instalada en " + posAsig
                                + ". Antes de instalarla aquí, registra su desmontaje en el origen."),
                                { codigo: "BOMBA_EN_OTRA_POSICION" });
                        }
                        if (!vieneMontada && posAsig && posAsig === clavePosicion(pos)) {
                            throw Object.assign(new Error("La bomba entrante ya está en la posición."),
                                { codigo: "MISMA_BOMBA" });
                        }
                        /* Sin traslado implicito: no hay posicion de origen que
                           liberar en este momento. */
                        var getOrigenEntrante = function () { return Promise.resolve(null); };
                        return getOrigenEntrante().then(function (poEntrante) {
                            var planPromise;
                            if (pd && op.montajeConfirmado === true) {
                                if (txt(pd.bombaInstalada)) {
                                    throw Object.assign(new Error("La posición destino ya está ocupada por "
                                        + pd.bombaInstalada + "."), { codigo: "POS_OCUPADA" });
                                }
                                planPromise = armarPlan(op, pos, retirada, entrante, getPos, pd);
                            } else {
                                planPromise = armarPlan(op, pos, retirada, entrante, getPos);
                            }
                            return planPromise.then(function (plan) {
                                if (poEntrante && !poEntrante.externa) {
                                    if (txt(poEntrante.bombaInstalada) !== op.bombaInstalada) {
                                        throw Object.assign(new Error("La bomba entrante no está en la posición de origen "
                                            + op.posicionOrigenClave + "."), { codigo: "BOMBA_NO_EN_POSICION" });
                                    }
                                    plan.posOrigenEntrante = poEntrante;
                                    plan.origenEntranteClave = op.posicionOrigenClave;
                                } else if (poEntrante && poEntrante.externa) {
                                    plan.origenEntranteExterno = true;
                                    plan.origenEntranteClave = op.posicionOrigenClave;
                                }
                                return plan;
                            });
                        });
                    });
                }

                /* TRASLADO: la bomba entrante esta montada en una posicion
                   gestionada y se mueve a la posicion seleccionada. La
                   posicion destino puede estar vacante (traslado simple) o
                   ocupada (traslado con relevo, con datos de retiro). */
                var origen = op.posicionOrigenClave;
                var destino = op.posicionDestinoClave || op.posicionClave;
                var getOrigen = op.origenExterno
                    ? Promise.resolve({ clavePosicion: origen, bombaInstalada: op.bombaInstalada,
                        tajo: op.tajo, lineaId: op.lineaId, nivel: op.nivel })
                    : getPos(origen);
                return Promise.all([getOrigen, getPos(destino), buscarMaster(op.bombaInstalada || "", true),
                    obtenerAsignacion(op.bombaInstalada)]).then(function (r) {
                    var po = r[0], pd = r[1], master = r[2], asig = r[3];
                    if (!op.origenExterno && po.bombaInstalada !== op.bombaInstalada) {
                        throw Object.assign(new Error("La bomba no está en la posición de origen."), { codigo: "BOMBA_NO_EN_POSICION" });
                    }
                    if (op.origenExterno && !op.trasladoConfirmado) {
                        throw Object.assign(new Error("Confirma explicitamente el origen externo del traslado."),
                            { codigo: "TRASLADO_CONFIRMAR" });
                    }
                    if (txt(asig.PosicionClave) && asig.PosicionClave !== origen
                        && asig.PosicionClave !== clavePosicion(pd)) {
                        throw Object.assign(new Error("La bomba figura en otra posición."), { codigo: "BOMBA_EN_OTRA_POSICION" });
                    }
                    if (!op.requiereTraslado && !op.trasladoConfirmado) {
                        throw Object.assign(new Error("Confirma explicitamente el traslado de la bomba."),
                            { codigo: "TRASLADO_CONFIRMAR" });
                    }
                    if (txt(pd.bombaInstalada)) {
                        if (!op.bombaRetirada || op.bombaRetirada !== txt(pd.bombaInstalada)) {
                            throw Object.assign(new Error("La posición destino ya tiene la bomba "
                                + pd.bombaInstalada + "; indica la bomba retirada para el traslado con reemplazo."),
                                { codigo: "POS_OCUPADA" });
                        }
                        validarRetiro(op);
                        return buscarMaster(op.bombaRetirada, true).then(function (ret) {
                            return armarPlan(op, po, ret, master, getPos, pd);
                        });
                    }
                    return armarPlan(op, po, null, master, getPos, pd);
                });
            });
        }

        function armarPlan(op, posOrigen, masterRetirada, masterInstalada, getPos, posDestinoDado) {
            var posDestino = posDestinoDado || null;
            var origenClave = clavePosicion(posOrigen) || posOrigen.titulo;
            var destClave = posDestino ? (clavePosicion(posDestino) || posDestino.titulo) : "";
            var retiradaClave = "";
            if (op.destinoTipo === "Otra linea o posicion" && op.montajeConfirmado === true) {
                retiradaClave = destClave;
            }
            op.posicionClave = op.posicionClave || origenClave;
            if (op.tipoOperacion === TIPOS.TRASLADO) {
                op.posicionOrigenClave = op.posicionOrigenClave || origenClave;
                op.posicionDestinoClave = op.posicionDestinoClave || destClave;
            }
            if (retiradaClave) op.posicionRetiradaDestino = retiradaClave;
            op.tajo = op.tajo || posOrigen.tajo || (posDestino && posDestino.tajo) || "";
            op.lineaId = op.lineaId || posOrigen.lineaId || (posDestino && posDestino.lineaId) || "";
            op.nivel = op.nivel || posOrigen.nivel || (posDestino && posDestino.nivel) || "";
            op.estacionBombeo = op.estacionBombeo || posOrigen.estacionBombeo || "";
            var antes = {
                posicion: origenClave,
                posicionDestino: destClave,
                bombaInstalada: posOrigen.bombaInstalada || "",
                bombaRetirada: masterRetirada
                    ? codigoBomba(masterRetirada.bomba || masterRetirada.Bomba || masterRetirada.Title) : "",
                bombaInstaladaDestino: posDestino ? (posDestino.bombaInstalada || "") : "",
                origenEntrante: masterInstalada ? (op.origenBombaInstalada || "") : "",
                estadoOperativoPrevio: op.estadoOperativoPrevio || "",
                estadoOperativoFecha: op.estadoOperativoFecha || ""
            };
            var despues = {};
            if (op.tipoOperacion === TIPOS.MONTAJE || op.tipoOperacion === TIPOS.INCORPORACION) {
                despues = { posicion: origenClave, bombaInstalada: op.bombaInstalada,
                    estadoPosicion: "en proceso", destinoRetirada: "" };
            } else if (op.tipoOperacion === TIPOS.DESMONTAJE) {
                despues = {
                    posicion: origenClave, bombaInstalada: "", estadoPosicion: "vacante",
                    bombaRetirada: op.bombaRetirada, condicion: op.condicionRetiro,
                    destinoTipo: op.destinoTipo, destinoDetalle: op.destinoDetalle || op.destinoEstacion || "",
                    posicionRetiradaDestino: retiradaClave,
                    bombaInstaladaDestino: retiradaClave ? op.bombaRetirada : ""
                };
            } else if (op.tipoOperacion === TIPOS.REEMPLAZO) {
                despues = {
                    posicion: origenClave, bombaInstalada: op.bombaInstalada,
                    /* REGLA v16.46: un reemplazo AUTORIZADO deja la entrante
                       OPERATIVA: no pasa por "En proceso" ni pide una segunda
                       habilitacion. El valor persistido es "operativo" (el
                       del Choice real; "disponible" es de linea). */
                    estadoPosicion: "operativo", bombaRetirada: op.bombaRetirada,
                    destinoTipo: op.destinoTipo,
                    destinoDetalle: op.destinoDetalle || op.destinoEstacion || "",
                    posicionRetiradaDestino: retiradaClave,
                    bombaInstaladaDestino: retiradaClave ? op.bombaRetirada : ""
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
                antes: antes, despues: despues,
                posOrigen: posOrigen, posDestino: posDestino,
                posRetiradaDestinoClave: retiradaClave,
                fotoRetirada: fotoTecnica(masterRetirada),
                fotoInstalada: fotoTecnica(masterInstalada)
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
                .then(function () {
                    if (typeof repo.reservarNotificacionMovimiento === "function") {
                        return repo.reservarNotificacionMovimiento({
                            operacionId: op.id,
                            movimiento: op,
                            plan: plan || {}
                        }).then(function (resNot) {
                            if (resNot && resNot.ok) {
                                return repo.actualizarMovimiento(op.id, {
                                    CorreoEstado: "Reservado"
                                }).catch(function () { return null; });
                            }
                            return null;
                        }).catch(function () { return null; });
                    }
                    return null;
                })
                .then(function () {
                    op.recursos = op.recursos || recursosOperacion(op);
                    return liberarRecursos(op);
                })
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
                var extra = {};
                try { extra = JSON.parse(mov.AsignacionDespues || "{}").extra || {}; } catch (e) { extra = {}; }
                var op = {
                    id: mov.Title,
                    claveIdempotencia: mov.ClaveIdempotencia || mov.Title,
                    tipoOperacion: mov.TipoOperacion,
                    posicionClave: mov.PosicionClave,
                    posicionOrigenClave: mov.PosicionOrigenClave,
                    posicionDestinoClave: mov.PosicionDestinoClave,
                    posicionRetiradaDestino: extra.posicionRetiradaDestino || "",
                    bombaRetirada: mov.BombaRetirada,
                    bombaInstalada: mov.BombaInstalada,
                    condicionRetiro: mov.CondicionRetiro,
                    destinoTipo: normalizarDestino(mov.DestinoTipo),
                    destinoDetalle: mov.DestinoDetalle,
                    destinoEstacion: mov.DestinoEstacion,
                    motivoCodigo: mov.MotivoCodigo,
                    motivoDescripcion: mov.MotivoDescripcion,
                    observaciones: mov.Observaciones,
                    referenciaOT: mov.ReferenciaOT,
                    fechaEfectiva: mov.FechaEfectiva,
                    origenExterno: extra.origenExterno === true,
                    requiereTraslado: extra.requiereTraslado === true,
                    trasladoConfirmado: extra.trasladoConfirmado === true,
                    montajeConfirmado: extra.montajeConfirmado === true,
                    ubicacionPendiente: extra.ubicacionPendiente === true,
                    vieneDeTaller: extra.vieneDeTaller === true,
                    liberacionConfirmada: extra.liberacionConfirmada === true,
                    liberacionResponsable: extra.liberacionResponsable || "",
                    liberacionReferencia: extra.liberacionReferencia || "",
                    origenBombaInstalada: extra.origenBombaInstalada || "",
                    condicionEntrante: extra.condicionEntrante || "",
                    estadoOperativoPrevio: extra.estadoOperativoPrevio || "",
                    estadoOperativoFecha: extra.estadoOperativoFecha || ""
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
                            return Promise.all([buscarMaster(b),
                                op.posicionRetiradaDestino ? repo.getPosicion(op.posicionRetiradaDestino) : Promise.resolve(null)])
                                .then(function (r) {
                                return armarPlan(Object.assign({}, op, {
                                    bombaRetirada: b,
                                    posicionClave: op.posicionClave || (p && p.clavePosicion)
                                }), p, r[0], null, repo.getPosicion, r[1]);
                            });
                        });
                    }
                    if (op.tipoOperacion === TIPOS.REEMPLAZO) {
                        return Promise.all([repo.getPosicion(op.posicionClave),
                            buscarMaster(op.bombaRetirada), buscarMaster(op.bombaInstalada),
                            op.posicionRetiradaDestino ? repo.getPosicion(op.posicionRetiradaDestino) : Promise.resolve(null)])
                            .then(function (r) {
                            return armarPlan(op, r[0], r[1], r[2], repo.getPosicion, r[3]);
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
                    return !txt(a.PosicionClave) && txt(a.Bomba) && !/^RESERVA\|/i.test(txt(a.Version));
                }).map(function (a) {
                    var destino = normalizarDestino(a.DestinoTipo);
                    var detalle = txt(a.DestinoDetalle);
                    var etiqueta = destino === "Taller" ? ("En taller" + (detalle ? " · " + detalle : ""))
                        : destino === "Almacen" ? ("En almacén" + (detalle ? " · " + detalle : ""))
                        : destino === "Otra linea o posicion" ? ("Traslado a " + (detalle || txt(a.DestinoEstacion)))
                        : (detalle ? detalle : "Sin asignación");
                    return Object.assign({}, a, {
                        etiquetaUbicacion: etiqueta,
                        condicion: txt(a.CondicionActual) || "Sin dato"
                    });
                });
            });
        }

        /* Migracion: analisis deterministico por fila de BomEstaciones.
           - La clave de posicion es estable y NO depende del codigo de bomba
             ni de Title: `POS-<Id>`. Cambiar la bomba de una posicion no
             cambia su clave.
           - Solo se marca VALIDA una relacion inequivoca: codigo de 7 digitos
             (con sufijo opcional -n) presente en BomEstaciones, un unico
             registro en BomActivos, relacion ESTAxxx valida, y ubicacion del
             maestro coherente con el tajo local.
           - Duplicados (p.ej. 5000228 en dos filas), sin codigo, o con
             discrepancia de ubicacion quedan BLOQUEADOS: no se migran ni se
             adivinan.
           - 5000231 y 5000294 (EWP L5/L6) se conservan como posiciones
             fisicas unicas compartidas por dos lineas.
           - `dryRun` por defecto: no escribe ni toca nada. */
        function analizarMigracion(entrada, opcionesMig) {
            opcionesMig = opcionesMig || {};
            var filas = (entrada.posiciones || []);
            var activos = entrada.activos || [];
            var asignaciones = entrada.asignaciones || [];
            var analisisMaestro = analizarMaestros(activos);
            var maestroPorBomba = {};
            analisisMaestro.validos.forEach(function (x) { maestroPorBomba[x.codigo.toUpperCase()] = x.row; });
            var aliasTajo = { "LA-PUENTE": "LA PUENTE", "LA PUENTE": "LA PUENTE" };
            function normTajo(v) {
                var n = normalizarComparable(v);
                return aliasTajo[n] || n;
            }
            function normLinea(v) {
                return normalizarComparable(v);
            }
            /* Conteo de codigos por fila para detectar duplicidades ANTES de
               migrar. Un codigo repetido no permite saber cual fila es la
               posicion vigente: ambas quedan ambiguas. */
            var conteoPorCodigo = {};
            filas.forEach(function (f) {
                var c = codigoBomba(f.Title || f.title || "");
                if (!c) return;
                conteoPorCodigo[c] = (conteoPorCodigo[c] || 0) + 1;
            });
            /* Posiciones fisicas por linea/nivel para detectar filas que
               describen la misma posicion fisica (no asumir 51 = 51). */
            var conteoPorPosicionFisica = {};
            filas.forEach(function (f) {
                var k = normTajo(f.Tajo || f.tajo) + "|" + normLinea(f.LineaId || f.lineaId) + "|" + normalizarComparable(f.Nivel != null ? f.Nivel : f.nivel);
                if (k === "||") return;
                conteoPorPosicionFisica[k] = (conteoPorPosicionFisica[k] || 0) + 1;
            });
            var propuestas = [], bloqueadas = [], inconsistencias = [];
            var porBomba = {}, porLineaNivel = {};
            filas.forEach(function (f) {
                var id = f.Id || f.id || 0;
                var clave = "POS-" + id;
                var titulo = txt(f.Title || f.titulo);
                var cod = codigoBomba(titulo);
                var nf = {
                    id: id, titulo: titulo, clavePosicion: clave,
                    tajo: txt(f.Tajo || f.tajo), lineaId: txt(f.LineaId || f.lineaId),
                    nivel: numeroOTexto(f.Nivel != null ? f.Nivel : f.nivel),
                    estado: txt(f.Estado || f.estado),
                    estacionBombeo: txt(f.EstacionBombeo || f.estacionBombeo),
                    bombaInstalada: cod,
                    lineasExtra: []
                };
                var kFisica = normTajo(nf.tajo) + "|" + normLinea(nf.lineaId) + "|" + normalizarComparable(nf.nivel);
                if (kFisica !== "||" && conteoPorPosicionFisica[kFisica] > 1) {
                    nf.compartida = true;
                }

                function bloquear(tipo, detalle, extra) {
                    nf.motivo = tipo;
                    nf.detalle = detalle;
                    bloqueadas.push(Object.assign({ id: id, titulo: titulo, codigo: cod, clavePosicion: clave,
                        tipo: tipo, detalle: detalle, fila: nf }, extra || {}));
                    inconsistencias.push({ tipo: tipo, id: id, fila: titulo || clave, detalle: detalle });
                }
                if (!esCodigoBombaValido(cod)) {
                    bloquear("SIN_CODIGO", "La fila no tiene un código de bomba válido (Title: " + (titulo || "vacío") + ").");
                    return;
                }
                if (conteoPorCodigo[cod] > 1) {
                    bloquear("BOMBA_DUPLICADA", "La bomba " + cod + " aparece en " + conteoPorCodigo[cod]
                        + " filas de BomEstaciones; no se resuelve automáticamente cuál es la posición vigente.");
                    return;
                }
                var maestros = analisisMaestro.validos.filter(function (x) { return x.codigo === cod; });
                if (!maestros.length) {
                    bloquear("SIN_MAESTRO", "El código " + cod + " no existe en BomActivos.");
                    return;
                }
                var m = maestros[0].row;
                if (!/^ESTA\d{3}$/.test(txt(m.Estacion))) {
                    bloquear("ESTA_INVALIDO", "BomActivos no tiene una estacion ESTAxxx valida para " + cod + ".");
                    return;
                }
                var ubMaestro = normTajo(m.Ubicacion != null ? m.Ubicacion : m.Ubicacion);
                var tajoLocal = normTajo(nf.tajo);
                if (ubMaestro && tajoLocal && ubMaestro !== tajoLocal) {
                    bloquear("UBICACION_DISCREPANTE", "Maestro (Ellipse) ubica " + cod + " en ?" + txt(m.Ubicacion)
                        + "? y BomEstaciones en ?" + nf.tajo + "?.");
                    return;
                }
                if (!ubMaestro) {
                    bloquear("UBICACION_DESCONOCIDA", "BomActivos no tiene ubicacion para " + cod + ".");
                    return;
                }
                /* EWP L5/L6: dos lineas comparten la misma posicion fisica.
                   Se documenta como compartida sin duplicar la asignacion. */
                var lineas = [nf.lineaId];
                if (Array.isArray(opcionesMig.compartidas)) {
                    opcionesMig.compartidas.forEach(function (c) {
                        var cc = codigoBomba(c);
                        if (cc === cod) nf.compartida = true;
                    });
                }
                nf.estacionBombeo = txt(m.Estacion);
                nf.modelo = txt(m.ModeloBomba);
                nf.tipoMotor = txt(m.TipoMotor);
                nf.ubicacionMaestro = txt(m.Ubicacion);
                nf.lineas = lineas;
                nf.lineaReferencia = txt(m.Linea);
                nf.validada = true;
                porBomba[cod] = nf;
                propuestas.push(nf);
            });
            var fisicas = {};
            propuestas.forEach(function (p) {
                var k = normTajo(p.tajo) + "|" + normLinea(p.lineaId) + "|" + normalizarComparable(p.nivel);
                if (!fisicas[k]) fisicas[k] = [];
                fisicas[k].push(p.clavePosicion);
            });
            var posicionesFisicas = Object.keys(fisicas).length;
            var relacionesEsta = propuestas.filter(function (p) { return /^ESTA\d{3}$/.test(p.estacionBombeo); }).length;
            var bombasCompartidas = (opcionesMig.compartidas || []).map(function (b) {
                var c = codigoBomba(b);
                return { bomba: c, fisicaUnica: true,
                    clavePosicion: porBomba[c] ? porBomba[c].clavePosicion : "",
                    estado: porBomba[c] ? porBomba[c].estado : "",
                    montajes: propuestas.filter(function (p) { return p.bombaInstalada === c; }).length };
            });
            return {
                simulado: true,
                filasEstaciones: filas.length,
                posicionesFisicas: posicionesFisicas,
                posicionesPropuestas: propuestas,
                bloqueadas: bloqueadas,
                inconsistencias: inconsistencias,
                bombasFisicasUnicas: Object.keys(porBomba).length,
                bombasCompartidas: bombasCompartidas,
                relacionesEsta: relacionesEsta,
                bombasSinAsignacion: analisisMaestro.validos
                    .map(function (x) { return x.codigo; })
                    .filter(function (c) { return !porBomba[c]; }),
                maestrosExcluidos: analisisMaestro.excluidos,
                asignacionesExistentes: asignaciones.length,
                escritura: opcionesMig.dryRun !== false ? "NINGUNA (dry-run)" : "SOLO LAS VALIDAS INDICADAS"
            };
        }

        function simularMigracion(entrada, opcionesMig) {
            return analizarMigracion(entrada, opcionesMig);
        }

        /* Clasifica las bombas de BomActivos para el selector contextual.
           No filtra por codigo numerico puro: usa la identidad completa
           (Bomba, Referencia, Title) conservando sufijos (-1). Excluye e
           informa los registros sin identidad utilizable. Cruza maestro,
           posiciones BomEstaciones, asignaciones gestionadas y lineas.
           Nunca presenta una bomba montada en otra linea como disponible. */
        function clasificarCandidatos(entrada) {
            entrada = entrada || {};
            var lineas = entrada.lineas || [];
            var lineaNombre = {};
            lineas.forEach(function (l) {
                var t = txt(l.Title || l.title || l);
                if (t) lineaNombre[t.toUpperCase()] = txt(l.Nombre || l.nombre || t);
            });
            var analisis = analizarMaestros(entrada.maestros || []);
            var posiciones = (entrada.posiciones || []).map(normalizarPosicion);
            var todasPosiciones = (entrada.posicionesTodas || entrada.posiciones || []).map(normalizarPosicion);
            var asignaciones = entrada.asignaciones || [];
            var posPorBomba = {}, posPorClave = {};
            todasPosiciones.forEach(function (p) {
                if (p.clavePosicion) posPorClave[txt(p.clavePosicion).toUpperCase()] = p;
                if (txt(p.bombaInstalada)) {
                    var b = codigoBomba(p.bombaInstalada).toUpperCase();
                    if (!posPorBomba[b]) posPorBomba[b] = [];
                    posPorBomba[b].push(p);
                }
            });
            var asigPorBomba = {};
            asignaciones.forEach(function (a) {
                var b = codigoBomba(a.Bomba || a.BombaCodigo || "").toUpperCase();
                if (b && !/^RESERVA\|/i.test(txt(a.Version))) asigPorBomba[b] = a;
            });
            var tajoDest = txt(entrada.tajoDestino).toUpperCase();
            var lineaDest = txt(entrada.lineaDestino).toUpperCase();
            var posDest = txt(entrada.posicionDestino).toUpperCase();
            var actual = codigoBomba(entrada.bombaActual || "").toUpperCase();
            var q = txt(entrada.consulta).toLowerCase();

            var salida = [];
            analisis.validos.forEach(function (mItem) {
                var m = mItem.row;
                var cod = mItem.codigo;
                var clave = cod.toUpperCase();
                var est = txt(m.Estacion);
                var tajoMaestro = txt(m.Ubicacion || m.Tajo);
                var lineaMaestro = txt(m.Linea);
                var textoBusqueda = [cod, m.Bomba, m.ModeloBomba, m.Motor, m.TipoMotor, est,
                    m.Ubicacion, m.Linea, m.Posicion, m.Referencia, m.Title].join(" ").toLowerCase();
                if (q && textoBusqueda.indexOf(q) === -1) return;

                var asign = asigPorBomba[clave] || null;
                var posLocal = posPorBomba[clave] || [];
                var posLocalGestionada = posLocal.filter(function (p) { return txt(p.clavePosicion); })[0] || null;
                var poseria = posLocalGestionada || posLocal[0] || null;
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
                var ubicacionLocal = "";
                var ubicacionMaestro = "";
                var ubicacionTexto = "";
                var discrepancia = "";

                if (clave === actual) {
                    situacion = "bomba_actual";
                    etiqueta = "Bomba actual (retirada)";
                } else if (asignPos || (asign && destinoTipo) || poseria) {
                    if (asignPos) {
                        var p = posPorClave[asignPos.toUpperCase()] || poseria;
                        tajo = txt(p && p.tajo) || tajoMaestro;
                        lineaId = txt(p && p.lineaId) || lineaMaestro;
                        nivel = p ? p.nivel : "";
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
                        ubicacionLocal = [tajo, lineaId, nivel].filter(Boolean).join(" | ");
                    } else if (/^taller/i.test(destinoTipo) || /^reconstruccion/i.test(destinoTipo)
                        || /^mtto\s*bombas/i.test(destinoTipo) || /^bodega/i.test(destinoTipo)) {
                        situacion = "taller"; etiqueta = "En taller o almacén"; fuente = "local";
                        ubicacionLocal = [destinoTipo, destinoDetalle].filter(Boolean).join(" | ");
                    } else if (/^almac/i.test(destinoTipo)) {
                        situacion = "almacen"; etiqueta = "En almacén"; fuente = "local";
                        ubicacionLocal = [destinoTipo, destinoDetalle].filter(Boolean).join(" | ");
                    } else if (/sin asignacion/i.test(destinoTipo)) {
                        situacion = "sin_asignacion"; etiqueta = "Sin asignación"; fuente = "local";
                        ubicacionLocal = [destinoTipo, destinoDetalle].filter(Boolean).join(" | ");
                    }
                } else if (/^taller/i.test(tajoMaestro) || /^reconstruccion/i.test(tajoMaestro)
                    || /^mtto\s*bombas/i.test(tajoMaestro) || /^bodega/i.test(tajoMaestro)
                    || /taller/i.test(txt(m.Referencia))) {
                    /* Ubicaciones externas de Ellipse que NO son una linea del
                       desarrollo: taller, reconstruccion, mantenimiento o
                       bodega. La bomba no esta "montada en otra linea": esta
                       FUERA, y por eso exige confirmacion de liberacion. */
                    situacion = "taller";
                    etiqueta = "En taller o almacén";
                    destinoDetalle = tajoMaestro || m.Referencia || "";
                    ubicacionMaestro = [tajoMaestro, m.Referencia].filter(Boolean).join(" | ");
                    ubicacionLocal = "";
                } else if (/^almac/i.test(tajoMaestro) || /^bodega/i.test(tajoMaestro)) {
                    situacion = "almacen"; etiqueta = "En almacén";
                    destinoDetalle = tajoMaestro;
                    ubicacionMaestro = tajoMaestro;
                } else if (est || tajoMaestro || lineaMaestro) {
                    tajo = tajoMaestro;
                    lineaId = lineaMaestro;
                    lineaNom = lineaNombre[lineaMaestro.toUpperCase()] || "";
                    situacion = (lineaDest && lineaMaestro.toUpperCase() === lineaDest)
                        ? "montada_misma_linea" : "montada_otra_linea";
                    etiqueta = etiquetaUbicacionMaestro(tajoMaestro, est);
                    fuente = "maestro";
                    ubicacionMaestro = [est, lineaMaestro, tajoMaestro, m.Referencia].filter(Boolean).join(" | ");
                }

                if (!ubicacionLocal) ubicacionLocal = [tajo, lineaId, nivel].filter(Boolean).join(" | ");
                if (!ubicacionMaestro) ubicacionMaestro = [est, lineaMaestro, tajoMaestro, m.Referencia].filter(Boolean).join(" | ");
                ubicacionTexto = ubicacionLocal
                    ? (ubicacionMaestro && ubicacionMaestro !== ubicacionLocal
                        ? ubicacionLocal + " | " + ubicacionMaestro
                        : ubicacionLocal)
                    : (ubicacionMaestro
                        ? "" + ubicacionMaestro
                        : "Ubicación sin verificar");

                if (poseria && tajoMaestro && txt(poseria.tajo) &&
                    normalizarComparable(poseria.tajo) !== normalizarComparable(tajoMaestro)) {
                    discrepancia = "Maestro Ellipse: " + tajoMaestro
                        + " | Asignación local: " + poseria.tajo;
                }
                if (asignPos && posLocal.length &&
                    !posLocal.some(function (p) {
                        return txt(p.clavePosicion).toUpperCase() === asignPos.toUpperCase();
                    })) {
                    discrepancia = (discrepancia ? discrepancia + " ? " : "")
                        + "Asignación local apunta a " + asignPos + " sin fila de posición coincidente";
                }
                if (posLocal.length > 1) {
                    discrepancia = (discrepancia ? discrepancia + " ? " : "")
                        + "La bomba aparece en " + posLocal.length
                        + " posiciones locales: no se asigna ubicación hasta conciliarlas";
                    situacion = "ubicacion_sin_verificar";
                    etiqueta = "Ubicación contradictoria";
                }

                salida.push({
                    bomba: cod,
                    titulo: txt(m.Title),
                    modelo: txt(m.ModeloBomba),
                    motor: txt(m.Motor),
                    tipoMotor: txt(m.TipoMotor),
                    estacion: est,
                    tajo: tajo || tajoMaestro,
                    lineaId: lineaId || lineaMaestro,
                    lineaNombre: lineaNom,
                    nivel: nivel || numeroOTexto(m.Posicion),
                    posicion: posKey,
                    condicion: txt(m.EstadoBomba),
                    situacion: situacion,
                    etiqueta: etiqueta,
                    destinoTipo: destinoTipo,
                    destinoDetalle: destinoDetalle,
                    ubicacionLocal: ubicacionLocal,
                    ubicacionMaestro: ubicacionMaestro,
                    ubicacionTexto: ubicacionTexto,
                    fuente: fuente,
                    discrepancia: discrepancia,
                    seleccionDirecta: situacion === "taller" || situacion === "almacen"
                        || situacion === "sin_asignacion" || situacion === "montada_otra_linea",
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
                return a.bomba.localeCompare(b.bomba, "es", { numeric: true });
            });
            return salida;
        }
        function etiquetaUbicacionMaestro(tajoMaestro, est) {
            if (tajoMaestro && est) return "Montada en " + tajoMaestro + " (" + est + ")";
            if (tajoMaestro) return "Montada en " + tajoMaestro;
            return "Asociada a " + (est || "estación");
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
            consultarReservasBloqueantes: consultarReservasBloqueantes,
            simularMigracion: simularMigracion,
            analizarMigracion: analizarMigracion,
            analizarMaestros: analizarMaestros,
            identidadMaestro: identidadMaestro,
            normalizarDestino: normalizarDestino,
            clavePosicionDeFila: clavePosicionDeFila,
            CONDICIONES: CONDICIONES,
            DESTINOS: DESTINOS,
            TIPOS: TIPOS
        };
    }

    var api = {
        crearEngine: crearEngine,
        codigoBomba: codigoBomba,
        analizarMaestros: analizarMaestros,
        identidadMaestro: identidadMaestro,
        motivoExclusionMaestro: motivoExclusionMaestro,
        esCodigoBombaValido: esCodigoBombaValido,
        normalizarDestino: normalizarDestino,
        clavePosicionDeFila: clavePosicionDeFila,
        CONDICIONES: CONDICIONES,
        DESTINOS: DESTINOS,
        TIPOS: TIPOS
    };
    root.MontajeCore = api;
    if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : this));
