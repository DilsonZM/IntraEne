/* ============================================================================
   CONCILIACIÓN DE MOVIMIENTOS — módulo administrativo (v17.58)
   ----------------------------------------------------------------------------
   Diagnostica las operaciones de BomMovimientosBombas que NO están en
   «Completado» y propone / ejecuta la reparación autorizada.

   CAUSA RAÍZ QUE LO MOTIVA
     v17.55/v17.56: `ubicacion-fisica.js#guardarMovimiento` creaba la cabecera
     con Resultado="Pendiente", escribía BomAsignacionesBombas, releía y
     devolvía `confirmado: true` SIN actualizar nunca el histórico. El
     movimiento quedaba «Pendiente» para siempre y bloqueaba el equipo.

   CLASIFICACIÓN (sin escribir nada)
     · completado                 → no aparece
     · pendiente_asignacion_aplicada → la asignación apunta al movimiento
                                       (MovimientoVigenteId) y coincide el destino
     · pendiente_sin_cambios       → no hay asignación que lo referencie
     · pendiente_parcial           → hay cambios pero no coinciden
     · pendiente_con_reserva       → existe ReservaOperacionId / RESERVA|
     · pendiente_contradictorio    → la bomba está montada en una estación
     · pendiente_con_posterior     → hay otro movimiento posterior del equipo

   ACCIONES (solo con permiso administrativo, confirmación y trazabilidad)
     · verificar            → vuelve a leer y diagnostica (no escribe)
     · completar_historico  → Resultado = Completado + DetalleResultado
     · cancelar_no_aplicada → Resultado = Cancelado (solo si NO se aplicó)
     · reanudar             → reanuda la operación con el motor (autorizado)

   NO libera reservas ajenas. NO sobrescribe movimientos posteriores.
   NO cambia el esquema: usa los valores REALES del campo Text `Resultado`
   (Completado / Pendiente / Cancelado).
   ============================================================================ */
(function (root) {
    "use strict";

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function cmp(s) {
        var t = txt(s);
        if (t.normalize) t = t.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        return t.toUpperCase().replace(/\s+/g, " ").trim();
    }
    function api() { return root.SPApi || {}; }
    function listas() { return ((root.CONFIG || {}).sharePoint || {}).lists || {}; }
    function SE() { return root.SituacionEquipo || {}; }

    var COL_MOV = ["Id", "Title", "ClaveIdempotencia", "TipoOperacion", "PosicionClave",
        "PosicionOrigenClave", "PosicionDestinoClave", "EstacionBombeo", "Tajo", "LineaId",
        "Nivel", "BombaRetirada", "BombaInstalada", "DestinoTipo", "DestinoDetalle",
        "DestinoEstacion", "UsuarioResponsable", "Resultado", "DetalleResultado",
        "Observaciones", "FechaEfectiva", "FechaRegistro", "Modified", "Created"];

    /* ---------- Permiso administrativo ------------------------------------ */
    function esAdmin(permisos) {
        if (!permisos || permisos.disponible === false) return false;
        if (permisos.soloVista) return false;
        if (permisos.escrituraGlobal === false) return false;
        var rol = cmp(permisos.rol);
        if (rol === "ADMINISTRADOR" || rol === "ADMIN") return true;
        return permisos.puedeAdministrar === true || permisos.esAdmin === true;
    }
    function puedeGestionar(permisos) {
        return !!(permisos && permisos.disponible !== false && !permisos.soloVista
            && permisos.escrituraGlobal !== false
            && (permisos.puedeGestionarMontajeYDesmontaje === true || esAdmin(permisos)));
    }

    /* ---------- Antigüedad legible --------------------------------------- */
    function antiguedad(iso) {
        var d = new Date(txt(iso));
        if (isNaN(d.getTime())) return "";
        var ms = Date.now() - d.getTime();
        if (ms < 0) ms = 0;
        var min = Math.floor(ms / 60000);
        if (min < 60) return min + " min";
        var h = Math.floor(min / 60);
        if (h < 24) return h + " h";
        var dias = Math.floor(h / 24);
        return dias + (dias === 1 ? " día" : " días");
    }

    /* ---------- Lectura y diagnóstico ----------------------------------- */
    function leerTodo() {
        var L = listas();
        return Promise.all([
            api().getListItemsResiliente(L.movimientosBombas || "BomMovimientosBombas", COL_MOV),
            api().getListItemsResiliente(L.asignacionesBombas || "BomAsignacionesBombas",
                ["Id", "Title", "Bomba", "PosicionClave", "EstacionBombeo", "DestinoTipo",
                    "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva", "Version"]),
            api().getListItemsResiliente(L.estaciones || "BomEstaciones",
                ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                    "Equipo", "Tajo", "LineaId", "Nivel", "Estado", "ReservaOperacionId"]),
            api().getListItemsResiliente(L.activos || "BomActivos",
                ["Id", "Title", "Bomba", "Ubicacion", "Referencia", "TieneEstacion", "EstadoBomba"])
        ]).then(function (r) {
            return { movimientos: r[0] || [], asignaciones: r[1] || [],
                estaciones: r[2] || [], activos: r[3] || [], ok: true };
        }).catch(function (err) {
            return { movimientos: [], asignaciones: [], estaciones: [], activos: [],
                ok: false, error: String((err && err.message) || err) };
        });
    }

    /* Clasifica UN movimiento pendiente. Devuelve diagnóstico + acción
       recomendada. No escribe. */
    function diagnosticar(m, datos) {
        var d = datos || {};
        var res = cmp(m.Resultado);
        if (res === "COMPLETADO") return null;
        var b = txt(m.BombaInstalada) || txt(m.BombaRetirada);

        var asig = (d.asignaciones || []).filter(function (a) {
            return cmp(a.Bomba || a.Title) === cmp(b);
        })[0] || null;

        var montada = (d.estaciones || []).filter(function (p) {
            return cmp(p.BombaInstalada) === cmp(b) && txt(p.ClavePosicion);
        })[0] || null;

        var reservaPos = (d.estaciones || []).filter(function (p) {
            return cmp(p.ReservaOperacionId) === cmp(m.Title);
        })[0] || null;
        var reservaBom = asig && /^RESERVA\|/i.test(txt(asig.Version))
            && cmp(asig.Version.split("|")[1]) === cmp(m.Title);

        /* ¿Hay un movimiento POSTERIOR del mismo equipo? */
        var posterior = (d.movimientos || []).filter(function (x) {
            if (txt(x.Title) === txt(m.Title)) return false;
            var mismoEquipo = cmp(x.BombaInstalada) === cmp(b) || cmp(x.BombaRetirada) === cmp(b);
            if (!mismoEquipo) return false;
            var f1 = new Date(txt(x.FechaRegistro || x.Created));
            var f2 = new Date(txt(m.FechaRegistro || m.Created));
            if (isNaN(f1.getTime()) || isNaN(f2.getTime())) return false;
            return f1.getTime() > f2.getTime();
        })[0] || null;

        /* ¿La asignación vigente referencia ESTE movimiento? */
        var coincideMV = !!asig && cmp(asig.MovimientoVigenteId) === cmp(m.Title);
        var esperaDetalle = txt(m.DestinoDetalle) || txt(m.DestinoEstacion);
        var detalleCoincide = coincideMV && (
            !esperaDetalle || !txt(asig.DestinoDetalle)
            || cmp(asig.DestinoDetalle) === cmp(esperaDetalle)
            || cmp(asig.DestinoDetalle).indexOf(cmp(esperaDetalle)) !== -1);

        var dx, recomendada, aplicada;
        if (montada) {
            dx = "pendiente_contradictorio";
            recomendada = "revisar_inconsistencia";
            aplicada = false;
        } else if (reservaPos || reservaBom) {
            dx = "pendiente_con_reserva";
            recomendada = "verificar";
            aplicada = false;
        } else if (posterior) {
            dx = "pendiente_con_posterior";
            recomendada = "revisar_inconsistencia";
            aplicada = false;
        } else if (detalleCoincide) {
            dx = "pendiente_asignacion_aplicada";
            recomendada = "completar_historico";
            aplicada = true;
        } else if (coincideMV) {
            dx = "pendiente_parcial";
            recomendada = "revisar_inconsistencia";
            aplicada = false;
        } else if (!asig) {
            dx = "pendiente_sin_cambios";
            recomendada = "cancelar_no_aplicada";
            aplicada = false;
        } else {
            dx = "pendiente_sin_cambios";
            recomendada = "verificar";
            aplicada = false;
        }

        var origen = txt(m.PosicionOrigenClave) || txt(m.PosicionClave) || "(sin origen)";
        var destino = esperaDetalle || [txt(m.Tajo), txt(m.LineaId), txt(m.Nivel)]
            .filter(Boolean).join(" · ") || "(sin destino)";
        var actual = montada
            ? ("Montada en " + (txt(montada.ClavePosicion) || ("Id " + montada.Id)))
            : (asig ? (txt(asig.DestinoDetalle) || txt(asig.DestinoTipo) || "Sin detalle") : "Sin asignación");

        return {
            id: m.Id,
            title: txt(m.Title),
            bomba: b,
            tipoOperacion: txt(m.TipoOperacion),
            fecha: txt(m.FechaEfectiva || m.FechaRegistro),
            fechaRegistro: txt(m.FechaRegistro || m.Created),
            antiguedad: antiguedad(m.FechaRegistro || m.Created),
            usuario: txt(m.UsuarioResponsable),
            origen: origen,
            destino: destino,
            ubicacionActual: actual,
            montaje: montada ? "Montada" : "Sin montar",
            resultado: txt(m.Resultado) || "(vacío)",
            esMOVUI: cmp(m.Title).indexOf("MOVUI-") === 0,
            diagnostico: dx,
            diagnosticoTexto: TEXTO_DX[dx] || dx,
            recomendada: recomendada,
            recomendadaTexto: TEXTO_ACC[recomendada] || recomendada,
            aplicada: aplicada,
            reserva: reservaPos ? ("POS " + txt(reservaPos.ReservaOperacionId)) : (reservaBom ? "BOM" : ""),
            posterior: posterior ? txt(posterior.Title) : "",
            movimiento: m
        };
    }

    var TEXTO_DX = {
        pendiente_asignacion_aplicada: "Pendiente con asignación aplicada y verificable: "
            + "la ubicación vigente ya corresponde a este movimiento; solo faltó cerrar el histórico.",
        pendiente_sin_cambios: "Pendiente sin cambios aplicados: no hay asignación que lo referencie.",
        pendiente_parcial: "Pendiente parcialmente ejecutado: la asignación lo referencia pero "
            + "el detalle no coincide.",
        pendiente_con_reserva: "Pendiente con reserva activa: el recurso sigue reservado.",
        pendiente_contradictorio: "Pendiente contradictorio: la bomba figura montada en una "
            + "estación, lo que impide cerrarlo como traslado.",
        pendiente_con_posterior: "Pendiente histórico: existe un movimiento posterior del mismo "
            + "equipo; no se debe sobrescribir."
    };
    var TEXTO_ACC = {
        completar_historico: "Completar registro histórico",
        cancelar_no_aplicada: "Cancelar operación no aplicada",
        revisar_inconsistencia: "Revisar inconsistencia",
        verificar: "Verificar operación"
    };

    /* Lista de todos los pendientes diagnosticados. */
    function listar(opciones) {
        var o = opciones || {};
        return leerTodo().then(function (datos) {
            var out = (datos.movimientos || []).map(function (m) {
                return diagnosticar(m, datos);
            }).filter(Boolean);
            out.sort(function (a, b) {
                return String(b.fechaRegistro).localeCompare(String(a.fechaRegistro));
            });
            if (o.soloRecomendados) out = out.filter(function (x) { return x.aplicada || x.diagnostico; });
            return { ok: datos.ok, error: datos.error || "", items: out, total: out.length, datos: datos };
        });
    }

    /* Cuenta por diagnóstico. */
    function resumen(items) {
        var c = {};
        (items || []).forEach(function (x) {
            c[x.diagnostico] = (c[x.diagnostico] || 0) + 1;
        });
        return c;
    }

    /* ---------- Acciones -------------------------------------------------- */
    function requiereAdmin(permisos) {
        if (!puedeGestionar(permisos)) {
            return { ok: false, error: "Tu rol no tiene permiso para conciliar movimientos." };
        }
        return null;
    }

    /* Verificar: vuelve a leer el estado y devuelve el diagnóstico fresco. */
    function verificar(titulo, permisos) {
        var f = requiereAdmin(permisos);
        if (f) return Promise.resolve(f);
        return leerTodo().then(function (datos) {
            var m = (datos.movimientos || []).filter(function (x) {
                return txt(x.Title) === txt(titulo);
            })[0];
            if (!m) return { ok: false, error: "No se encontró el movimiento " + titulo + "." };
            var d = diagnosticar(m, datos);
            if (!d) return { ok: true, yaCompletado: true, diagnostico: null,
                mensaje: "El movimiento ya está en Completado." };
            return { ok: true, diagnostico: d };
        }).catch(function (err) {
            return { ok: false, error: String((err && err.message) || err) };
        });
    }

    /* Completar histórico: SOLO cuando el diagnóstico dice que la asignación
       ya se aplicó y coincide. Relees antes de escribir. */
    function completarHistorico(titulo, permisos, detalle) {
        var f = requiereAdmin(permisos);
        if (f) return Promise.resolve(f);
        return leerTodo().then(function (datos) {
            var m = (datos.movimientos || []).filter(function (x) {
                return txt(x.Title) === txt(titulo);
            })[0];
            if (!m) return { ok: false, error: "No se encontró el movimiento " + titulo + "." };
            var d = diagnosticar(m, datos);
            if (!d) return { ok: true, yaCompletado: true, mensaje: "Ya estaba en Completado." };
            if (d.diagnostico !== "pendiente_asignacion_aplicada") {
                return { ok: false, error: "No se puede completar: " + d.diagnosticoTexto };
            }
            var L = listas();
            var lista = L.movimientosBombas || "BomMovimientosBombas";
            return api().actualizarItemBombeo(lista, Number(m.Id), {
                Resultado: "Completado",
                DetalleResultado: txt(detalle)
                    || ("Conciliado: asignación verificada por relectura (" + d.ubicacionActual + ")")
            }, m.__etag || "*").then(function () {
                /* Relectura para confirmar. */
                return api().getListItemsResiliente(lista, ["Id", "Title", "Resultado"])
                    .then(function (filas) {
                        var leido = (filas || []).filter(function (x) {
                            return txt(x.Title) === txt(titulo);
                        })[0];
                        if (!leido || cmp(leido.Resultado) !== "COMPLETADO") {
                            return { ok: false,
                                error: "La relectura no muestra Completado. Reintenta." };
                        }
                        return { ok: true, resultado: "Completado", movimiento: leido,
                            mensaje: "Histórico cerrado y verificado." };
                    });
            }).catch(function (err) {
                return { ok: false, error: String((err && err.message) || err) };
            });
        });
    }

    /* Cancelar operación NO aplicada: SOLO si no hubo cambios. */
    function cancelarNoAplicada(titulo, permisos, motivo) {
        var f = requiereAdmin(permisos);
        if (f) return Promise.resolve(f);
        return leerTodo().then(function (datos) {
            var m = (datos.movimientos || []).filter(function (x) {
                return txt(x.Title) === txt(titulo);
            })[0];
            if (!m) return { ok: false, error: "No se encontró el movimiento " + titulo + "." };
            var d = diagnosticar(m, datos);
            if (!d) return { ok: false, error: "El movimiento ya está en Completado." };
            if (d.diagnostico !== "pendiente_sin_cambios") {
                return { ok: false, error: "No se puede cancelar: " + d.diagnosticoTexto };
            }
            var L = listas();
            var lista = L.movimientosBombas || "BomMovimientosBombas";
            return api().actualizarItemBombeo(lista, Number(m.Id), {
                Resultado: "Cancelado",
                DetalleResultado: "Cancelado por conciliación: "
                    + (txt(motivo) || "la operación no se aplicó a la asignación.")
            }, m.__etag || "*").then(function () {
                return api().getListItemsResiliente(lista, ["Id", "Title", "Resultado"])
                    .then(function (filas) {
                        var leido = (filas || []).filter(function (x) {
                            return txt(x.Title) === txt(titulo);
                        })[0];
                        if (!leido || cmp(leido.Resultado) !== "CANCELADO") {
                            return { ok: false, error: "La relectura no muestra Cancelado." };
                        }
                        return { ok: true, resultado: "Cancelado", movimiento: leido,
                            mensaje: "Operación cancelada y verificada." };
                    });
            }).catch(function (err) {
                return { ok: false, error: String((err && err.message) || err) };
            });
        });
    }

    /* Reanudar: reutiliza el motor de montaje para una operación que tiene
       reserva. Conserva el control de concurrencia del repositorio. */
    function reanudar(titulo, permisos) {
        var f = requiereAdmin(permisos);
        if (f) return Promise.resolve(f);
        if (!root.MontajeCore || !api().montajeRepo) {
            return Promise.resolve({ ok: false, error: "El motor de montaje no está disponible." });
        }
        var eng = root.MontajeCore.crearEngine(api().montajeRepo);
        return eng.reanudar(titulo, {
            enLinea: (typeof navigator === "undefined" || navigator.onLine !== false),
            usuario: txt(permisos && permisos.usuario),
            migracionCompletada: true,
            permisos: {
                disponible: permisos && permisos.disponible !== false,
                puedeGestionarMontajeYDesmontaje: !!(permisos && permisos.puedeGestionarMontajeYDesmontaje),
                escrituraGlobal: !(permisos && permisos.escrituraGlobal === false),
                soloVista: !!(permisos && permisos.soloVista)
            }
        }).then(function (r) {
            return { ok: !!(r && (r.ok || r.yaCompletado)), movimiento: r && r.movimiento,
                error: r && !r.ok ? "No se pudo reanudar." : "" };
        }).catch(function (err) {
            return { ok: false, error: String((err && err.message) || err) };
        });
    }

    root.ConciliacionMovimientos = {
        esAdmin: esAdmin,
        puedeGestionar: puedeGestionar,
        diagnosticar: diagnosticar,
        listar: listar,
        resumen: resumen,
        verificar: verificar,
        completarHistorico: completarHistorico,
        cancelarNoAplicada: cancelarNoAplicada,
        reanudar: reanudar,
        antiguedad: antiguedad,
        TEXTO_DX: TEXTO_DX,
        TEXTO_ACC: TEXTO_ACC,
        leerTodo: leerTodo
    };
})(typeof window !== "undefined" ? window : globalThis);
