/* ============================================================================
   CONCILIACIÓN DE MOVIMIENTOS — módulo administrativo (v17.59)
   ----------------------------------------------------------------------------
   Diagnostica las operaciones de BomMovimientosBombas que NO están en
   «Completado» y propone / ejecuta la reparación autorizada.

   CAUSA RAÍZ QUE LO MOTIVA
     v17.55/v17.56: `ubicacion-fisica.js#guardarMovimiento` creaba la cabecera
     con Resultado="Pendiente", escribía BomAsignacionesBombas, releía y
     devolvía `confirmado: true` SIN actualizar nunca el histórico.

   ENDURECIMIENTO v17.59
     · Comparaciones EXACTAS y normalizadas (sin `indexOf`).
     · Un destino vacío NUNCA coincide: los campos obligatorios del tipo de
       operación deben existir en ambos lados.
     · Los registros «Cancelado» no se diagnostican como pendientes.
     · Las reservas se validan también contra operaciones AJENAS que afecten
       la misma bomba o posición.
     · Sólo «Traslado» (ubicación física) puede cerrarse con estas reglas.
       Montaje / Desmontaje / Reemplazo los gobierna el motor de montaje.
     · Todo cierre usa el ETag real del item; sin ETag se rechaza.
     · La autorización administrativa es el ROL Administrador, revalidado en
       SharePoint justo antes de escribir. `puedeGestionarMontajeYDesmontaje`
       por sí solo NO autoriza la conciliación.

   NO libera reservas ajenas. NO sobrescribe movimientos posteriores.
   ============================================================================ */
(function (root) {
    "use strict";

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function cmp(s) {
        var t = txt(s);
        if (t.normalize) t = t.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        return t.toUpperCase().replace(/\s+/g, " ").trim();
    }
    /* Igualdad exacta normalizada. Dos vacíos NO son iguales: un campo
       obligatorio ausente nunca puede darse por coincidente. */
    function igual(a, b) {
        var x = cmp(a), y = cmp(b);
        return x !== "" && x === y;
    }
    function ambosVacios(a, b) { return cmp(a) === "" && cmp(b) === ""; }
    function instante(v) {
        if (!txt(v)) return null;
        var d = new Date(txt(v));
        return isNaN(d.getTime()) ? null : d.getTime();
    }
    function api() { return root.SPApi || {}; }
    function listas() { return ((root.CONFIG || {}).sharePoint || {}).lists || {}; }

    var COL_MOV = ["Id", "Title", "ClaveIdempotencia", "TipoOperacion", "PosicionClave",
        "PosicionOrigenClave", "PosicionDestinoClave", "EstacionBombeo", "Tajo", "LineaId",
        "Nivel", "BombaRetirada", "BombaInstalada", "DestinoTipo", "DestinoDetalle",
        "DestinoEstacion", "UsuarioResponsable", "Resultado", "DetalleResultado",
        "Observaciones", "FechaEfectiva", "FechaRegistro", "Modified", "Created"];
    var COL_ASIG = ["Id", "Title", "Bomba", "PosicionClave", "EstacionBombeo", "DestinoTipo",
        "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva", "Version"];
    var COL_EST = ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
        "Equipo", "Tajo", "LineaId", "Nivel", "Estado", "ReservaOperacionId"];
    var COL_ACT = ["Id", "Title", "Bomba", "Ubicacion", "Referencia", "TieneEstacion",
        "EstadoBomba"];

    /* ---------- Permiso administrativo ------------------------------------ */
    /* Sólo el rol «Administrador» autoriza conciliar. Ningún otro permiso
       (`puedeGestionarMontajeYDesmontaje`, `puedeAdministrar`, etc.) concede
       esta potestad. */
    function esAdmin(permisos) {
        if (!permisos || permisos.disponible === false) return false;
        if (permisos.soloVista) return false;
        if (permisos.escrituraGlobal === false) return false;
        var rol = cmp(permisos.rol);
        return rol === "ADMINISTRADOR" || rol === "ADMIN";
    }
    /* `puedeGestionar` sólo habilita la LECTURA/diagnóstico de la vista. */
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

    /* ---------- Lectura --------------------------------------------------- */
    function leerTodo() {
        var L = listas();
        return Promise.all([
            api().getListItemsResiliente(L.movimientosBombas || "BomMovimientosBombas", COL_MOV),
            api().getListItemsResiliente(L.asignacionesBombas || "BomAsignacionesBombas", COL_ASIG),
            api().getListItemsResiliente(L.estaciones || "BomEstaciones", COL_EST),
            api().getListItemsResiliente(L.activos || "BomActivos", COL_ACT)
        ]).then(function (r) {
            return { movimientos: r[0] || [], asignaciones: r[1] || [],
                estaciones: r[2] || [], activos: r[3] || [], ok: true };
        }).catch(function (err) {
            return { movimientos: [], asignaciones: [], estaciones: [], activos: [],
                ok: false, error: String((err && err.message) || err) };
        });
    }

    /* ---------- Clasificación del tipo de operación ----------------------- */
    /* Operaciones de UBICACIÓN FÍSICA (las que genera MovimientoComandos sin
       pasar por el motor de montaje). Se reconocen tanto el vocabulario nuevo
       (MOVF-…: MovimientoFisico / Incorporacion / Repuesto) como el histórico
       «Traslado» / vacío de la v17.55, que nunca tocó posiciones.
       Montaje, Desmontaje y Reemplazo los gobierna el motor de montaje
       (posiciones, reservas, condiciones y estados de estación). */
    var TIPOS_FISICOS = ["", "TRASLADO", "MOVIMIENTOFISICO", "INCORPORACION", "REPUESTO"];
    function esTrasladoFisico(m) {
        var t = cmp(m && m.TipoOperacion);
        return TIPOS_FISICOS.indexOf(t) >= 0;
    }

    /* ---------- Normalización de las dos formas de datos ------------------ */
    /* `ConciliacionMovimientos.leerTodo()` devuelve las filas CRUDAS de
       SharePoint (Bomba, DestinoTipo…) mientras que `SituacionEquipo`
       las entrega normalizadas (bomba, destinoTipo…). El diagnóstico debe
       aceptar las dos, o la vista web no vería la asignación. */
    function canonAsig(a) {
        if (!a) return null;
        return {
            Id: a.Id || a.id,
            Bomba: txt(a.Bomba || a.Title || a.bomba || a.titulo),
            PosicionClave: txt(a.PosicionClave || a.posicionClave),
            EstacionBombeo: txt(a.EstacionBombeo || a.estacionBombeo),
            DestinoTipo: txt(a.DestinoTipo || a.destinoTipo),
            DestinoDetalle: txt(a.DestinoDetalle || a.destinoDetalle),
            MovimientoVigenteId: txt(a.MovimientoVigenteId || a.movimientoVigente),
            FechaEfectiva: txt(a.FechaEfectiva || a.fechaEfectiva),
            Version: txt(a.Version || a.version),
            __etag: txt(a.__etag)
        };
    }
    function canonEst(p) {
        if (!p) return null;
        return {
            Id: p.Id || p.id,
            Title: txt(p.Title || p.titulo),
            ClavePosicion: txt(p.ClavePosicion || p.clavePosicion),
            BombaInstalada: txt(p.BombaInstalada || p.bombaInstalada),
            Equipo: txt(p.Equipo || p.equipo),
            ReservaOperacionId: txt(p.ReservaOperacionId || p.reservaOperacion),
            Tajo: txt(p.Tajo || p.tajo),
            LineaId: txt(p.LineaId || p.lineaId),
            Nivel: txt(p.Nivel || p.nivel)
        };
    }
    function canonMov(m) {
        if (!m) return null;
        return {
            Id: m.Id || m.id,
            Title: txt(m.Title || m.title),
            TipoOperacion: txt(m.TipoOperacion || m.tipoOperacion),
            BombaInstalada: txt(m.BombaInstalada || m.bombaInstalada),
            BombaRetirada: txt(m.BombaRetirada || m.bombaRetirada),
            DestinoTipo: txt(m.DestinoTipo || m.destinoTipo),
            DestinoDetalle: txt(m.DestinoDetalle || m.destinoDetalle),
            DestinoEstacion: txt(m.DestinoEstacion || m.destinoEstacion),
            PosicionClave: txt(m.PosicionClave || m.posicionClave),
            PosicionOrigenClave: txt(m.PosicionOrigenClave || m.posicionOrigenClave),
            PosicionDestinoClave: txt(m.PosicionDestinoClave || m.posicionDestinoClave),
            EstacionBombeo: txt(m.EstacionBombeo || m.estacionBombeo),
            Tajo: txt(m.Tajo || m.tajo),
            LineaId: txt(m.LineaId || m.lineaId),
            Nivel: txt(m.Nivel || m.nivel),
            UsuarioResponsable: txt(m.UsuarioResponsable || m.usuarioResponsable),
            Resultado: txt(m.Resultado || m.resultado),
            DetalleResultado: txt(m.DetalleResultado || m.detalleResultado),
            FechaEfectiva: txt(m.FechaEfectiva || m.fechaEfectiva),
            FechaRegistro: txt(m.FechaRegistro || m.fechaRegistro),
            Created: txt(m.Created || m.created),
            __etag: txt(m.__etag || (m.__metadata && m.__metadata.etag))
        };
    }

    /* ---------- Diagnóstico ---------------------------------------------- */
    function chk(id, etiqueta, estado, valor) {
        return { id: id, etiqueta: etiqueta, estado: estado, valor: txt(valor) };
    }

    /* Comparación campo a campo del destino (obligatorios).
       Devuelve la lista de checks y si el destino coincide exactamente. */
    function compararDestino(m, asig) {
        var checks = [];
        var coincide = true;
        function obligatorio(id, etiqueta, esperado, real) {
            if (cmp(esperado) === "") {
                checks.push(chk(id, etiqueta, "error",
                    "El movimiento no registró " + etiqueta.toLowerCase() + "."));
                coincide = false;
                return;
            }
            if (cmp(real) === "") {
                checks.push(chk(id, etiqueta, "error",
                    "La asignación no tiene " + etiqueta.toLowerCase() + "."));
                coincide = false;
                return;
            }
            var ok = igual(esperado, real);
            checks.push(chk(id, etiqueta, ok ? "ok" : "error",
                ok ? txt(esperado) : (txt(real) + " ≠ " + txt(esperado))));
            if (!ok) coincide = false;
        }
        function opcional(id, etiqueta, esperado, real) {
            if (ambosVacios(esperado, real)) {
                checks.push(chk(id, etiqueta, "ok", "—"));
                return;
            }
            var ok = igual(esperado, real);
            checks.push(chk(id, etiqueta, ok ? "ok" : "error",
                ok ? txt(esperado)
                    : ((txt(real) || "(vacío)") + " ≠ " + (txt(esperado) || "(vacío)"))));
            if (!ok) coincide = false;
        }

        obligatorio("tipo destino", "Tipo destino", m.DestinoTipo,
            asig ? asig.DestinoTipo : "");
        obligatorio("detalle destino", "Detalle destino",
            m.DestinoDetalle || m.DestinoEstacion,
            asig ? (asig.DestinoDetalle || asig.EstacionBombeo) : "");

        /* Posición: si el movimiento la exige debe coincidir; si el destino no
           es una posición (taller, patio, bodega) la asignación tampoco debe
           traer una posición en uso. */
        var posEsperada = txt(m.PosicionDestinoClave) || txt(m.PosicionClave);
        var posReal = asig ? txt(asig.PosicionClave) : "";
        if (posEsperada) obligatorio("posicion", "Posición", posEsperada, posReal);
        else opcional("posicion", "Posición", "", posReal);

        opcional("estacion", "Estación", m.EstacionBombeo,
            asig ? asig.EstacionBombeo : "");

        return { coincide: coincide, checks: checks };
    }

    /* ---------- Origen real del movimiento de ubicación física ------------
       MovimientoComandos crea la cabecera con BombaRetirada = bomba y
       BombaInstalada vacío (una ubicación física no desmonta: la bomba viaja
       con el equipo). El histórico antiguo («Traslado», v17.55) usaba el
       campo opuesto. Este módulo no conoce el tipo de operación: deduce el
       origen por el campo que trae la bomba. */
    function bombaDeMovFisico(m) {
        if (!m) return "";
        var inst = txt(m.BombaInstalada), ret = txt(m.BombaRetirada);
        if (inst && !ret) return inst;
        if (ret && !inst) return ret;
        return inst || ret;
    }

    /* Diagnostica UN movimiento pendiente. No escribe. */
    function diagnosticar(mov, datos) {
        if (!mov) return null;
        var m = canonMov(mov);
        var res = cmp(m.Resultado);
        if (res === "COMPLETADO") return null;
        /* Los registros cancelados NO son pendientes: no bloquean ni se
           diagnostican. */
        if (res === "CANCELADO") return null;

        var d = {
            movimientos: ((datos || {}).movimientos || []).map(canonMov),
            asignaciones: ((datos || {}).asignaciones || []).map(canonAsig),
            estaciones: ((datos || {}).estaciones || []).map(canonEst),
            activos: (datos || {}).activos || []
        };
        var b = esTrasladoFisico(m) ? bombaDeMovFisico(m)
            : (txt(m.BombaInstalada) || txt(m.BombaRetirada));
        var checks = [];

        /* --- Asignaciones relacionadas con la bomba ---------------------- */
        var asigs = (d.asignaciones || []).filter(function (a) {
            return cmp(a.Bomba || a.Title) === cmp(b);
        });
        var duplicadas = asigs.length > 1;
        var referidas = asigs.filter(function (a) {
            return igual(a.MovimientoVigenteId, m.Title);
        });
        var asig = referidas.length === 1 ? referidas[0]
            : (asigs.length === 1 ? asigs[0] : null);
        var coincideMV = referidas.length === 1;

        checks.push(chk("asignacion", "Asignación registrada",
            coincideMV ? "ok" : (asigs.length ? "warn" : "error"),
            duplicadas ? (asigs.length + " asignaciones para la bomba")
                : (coincideMV ? (txt(asig.DestinoDetalle) || txt(asig.DestinoTipo) || "Vigente")
                    : (asigs.length ? "No la referencia este movimiento" : "Sin asignación"))));

        /* --- Montaje vigente -------------------------------------------- */
        var montada = (d.estaciones || []).filter(function (p) {
            return cmp(p.BombaInstalada) === cmp(b) && txt(p.ClavePosicion);
        })[0] || null;
        var esperaMontaje = !esTrasladoFisico(m);
        checks.push(chk("montaje", "Montaje vigente",
            montada ? (esperaMontaje ? "warn" : "error") : "ok",
            montada ? ("Montada en " + (txt(montada.ClavePosicion) || ("Id " + montada.Id)))
                : "Sin montar"));

        /* --- Reservas propias y AJENAS ---------------------------------- */
        var reservas = [];
        (d.estaciones || []).forEach(function (p) {
            var r = txt(p.ReservaOperacionId);
            if (!r) return;
            var afectaBomba = cmp(p.BombaInstalada) === cmp(b);
            var afectaPos = (txt(m.PosicionDestinoClave)
                && igual(p.ClavePosicion, m.PosicionDestinoClave))
                || (txt(m.PosicionClave) && igual(p.ClavePosicion, m.PosicionClave));
            if (!afectaBomba && !afectaPos) return;
            reservas.push({ propia: igual(r, m.Title),
                origen: "POS " + txt(p.ClavePosicion), operacion: r });
        });
        asigs.forEach(function (a) {
            var v = txt(a.Version);
            if (!/^RESERVA\|/i.test(v)) return;
            var op = v.split("|")[1] || "";
            reservas.push({ propia: igual(op, m.Title),
                origen: "BOM " + txt(a.Bomba), operacion: op });
        });
        /* Operaciones ajenas del mismo equipo/posición que aún no cerraron. */
        (d.movimientos || []).forEach(function (x) {
            if (txt(x.Title) === txt(m.Title)) return;
            var estado = cmp(x.Resultado);
            if (estado === "COMPLETADO" || estado === "CANCELADO") return;
            var mismaBomba = cmp(x.BombaInstalada) === cmp(b)
                || cmp(x.BombaRetirada) === cmp(b);
            var mismaPos = (txt(m.PosicionDestinoClave)
                && igual(x.PosicionClave, m.PosicionDestinoClave))
                || (txt(m.PosicionClave) && igual(x.PosicionClave, m.PosicionClave));
            if (!mismaBomba && !mismaPos) return;
            reservas.push({ propia: false, origen: "MOV " + txt(x.Title),
                operacion: txt(x.Title) });
        });
        var reservaPropia = reservas.filter(function (r) { return r.propia; })[0] || null;
        var reservaAjena = reservas.filter(function (r) { return !r.propia; })[0] || null;
        checks.push(chk("reservas", "Reservas detectadas",
            reservas.length ? (reservaAjena ? "error" : "warn") : "ok",
            reservas.length ? reservas.map(function (r) {
                return (r.propia ? "Propia " : "Ajena ") + r.origen + " · " + r.operacion;
            }).join(" / ") : "Ninguna"));

        /* --- Movimientos posteriores ------------------------------------ */
        var t0 = instante(m.FechaRegistro) || instante(m.Created) || instante(m.FechaEfectiva);
        var posteriores = (d.movimientos || []).filter(function (x) {
            if (txt(x.Title) === txt(m.Title)) return false;
            var estado = cmp(x.Resultado);
            if (estado === "CANCELADO") return false;
            var mismoEquipo = cmp(x.BombaInstalada) === cmp(b)
                || cmp(x.BombaRetirada) === cmp(b);
            if (!mismoEquipo) return false;
            var t1 = instante(x.FechaRegistro) || instante(x.Created) || instante(x.FechaEfectiva);
            if (t1 == null || t0 == null) return false;
            return t1 > t0;
        });
        var posterior = posteriores[0] || null;
        checks.push(chk("posteriores", "Movimientos posteriores",
            posterior ? "error" : "ok",
            posterior ? txt(posterior.Title) : "Ninguno"));

        /* --- Destino / fecha / resultado -------------------------------- */
        var destino = esTrasladoFisico(m)
            ? compararDestino(m, asig)
            : { coincide: false, checks: [] };
        destino.checks.forEach(function (c) { checks.push(c); });

        var tMov = instante(m.FechaEfectiva);
        var tAsig = asig ? instante(asig.FechaEfectiva) : null;
        var fechaOk = true, fechaEstado = "ok", fechaValor = "—";
        if (tMov != null && tAsig != null) {
            fechaOk = tMov === tAsig;
            fechaEstado = fechaOk ? "ok" : "error";
            fechaValor = fechaOk ? txt(m.FechaEfectiva)
                : (txt(asig.FechaEfectiva) + " ≠ " + txt(m.FechaEfectiva));
        } else if (tMov == null) {
            fechaOk = false; fechaEstado = "error";
            fechaValor = "El movimiento no tiene fecha efectiva";
        } else {
            /* La asignación puede no traer el campo: se informa, no invalida
               por sí solo. */
            fechaEstado = "warn"; fechaValor = "La asignación no registra fecha";
        }
        checks.push(chk("fecha", "Fecha efectiva", fechaEstado, fechaValor));

        checks.push(chk("historico", "Estado del histórico",
            res === "PENDIENTE" ? "error" : "warn", txt(m.Resultado) || "(vacío)"));

        /* --- Resolución del diagnóstico --------------------------------- */
        var traslado = esTrasladoFisico(m);
        var aplicada = !!(traslado && coincideMV && destino.coincide && fechaOk
            && !montada && !reservas.length && !posterior && !duplicadas);

        var dx, recomendada;
        if (!b) {
            dx = "pendiente_contradictorio"; recomendada = "revisar_inconsistencia";
        } else if (duplicadas) {
            dx = "pendiente_asignaciones_duplicadas"; recomendada = "revisar_inconsistencia";
        } else if (montada && !esperaMontaje) {
            dx = "pendiente_contradictorio"; recomendada = "revisar_inconsistencia";
        } else if (!traslado) {
            /* Montaje / Desmontaje / Reemplazo: no se cierra con estas reglas. */
            dx = "pendiente_operacion_motor"; recomendada = "revisar_inconsistencia";
        } else if (reservas.length) {
            dx = "pendiente_con_reserva"; recomendada = "verificar";
        } else if (posterior) {
            dx = "pendiente_con_posterior"; recomendada = "revisar_inconsistencia";
        } else if (aplicada) {
            dx = "pendiente_asignacion_aplicada"; recomendada = "completar_historico";
        } else if (coincideMV) {
            dx = "pendiente_parcial"; recomendada = "revisar_inconsistencia";
        } else if (!asigs.length) {
            dx = "pendiente_sin_cambios"; recomendada = "cancelar_no_aplicada";
        } else {
            dx = "pendiente_sin_cambios"; recomendada = "verificar";
        }

        var origen = txt(m.PosicionOrigenClave) || txt(m.PosicionClave) || "(sin origen)";
        var destinoTxt = txt(m.DestinoDetalle) || txt(m.DestinoEstacion)
            || [txt(m.Tajo), txt(m.LineaId), txt(m.Nivel)].filter(Boolean).join(" · ")
            || "(sin destino)";
        var actual = montada
            ? ("Montada en " + (txt(montada.ClavePosicion) || ("Id " + montada.Id)))
            : (asig ? (txt(asig.DestinoDetalle) || txt(asig.DestinoTipo) || "Sin detalle")
                : "Sin asignación");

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
            destino: destinoTxt,
            ubicacionActual: actual,
            montaje: montada ? "Montada" : "Sin montar",
            resultado: txt(m.Resultado) || "(vacío)",
            esMOVUI: cmp(m.Title).indexOf("MOVUI-") === 0,
            diagnostico: dx,
            diagnosticoTexto: TEXTO_DX[dx] || dx,
            recomendada: recomendada,
            recomendadaTexto: TEXTO_ACC[recomendada] || recomendada,
            aplicada: aplicada,
            reserva: reservaAjena
                ? ("AJENA " + reservaAjena.origen)
                : (reservaPropia ? ("PROPIA " + reservaPropia.origen) : ""),
            reservaPropia: !!reservaPropia,
            reservaAjena: !!reservaAjena,
            posterior: posterior ? txt(posterior.Title) : "",
            duplicadas: duplicadas ? asigs.length : 0,
            checks: checks,
            movimiento: m
        };
    }

    var TEXTO_DX = {
        pendiente_asignacion_aplicada: "Pendiente con asignación aplicada y verificable: "
            + "la ubicación vigente ya corresponde exactamente a este movimiento; sólo faltó "
            + "cerrar el histórico.",
        pendiente_sin_cambios: "Pendiente sin cambios aplicados: no hay asignación que lo "
            + "referencie.",
        pendiente_parcial: "Pendiente parcialmente ejecutado: la asignación lo referencia pero "
            + "el destino, la posición, la estación o la fecha no coinciden.",
        pendiente_con_reserva: "Pendiente con reserva activa: el recurso sigue reservado por "
            + "esta u otra operación.",
        pendiente_contradictorio: "Pendiente contradictorio: la bomba figura montada en una "
            + "estación o el movimiento no identifica la bomba.",
        pendiente_con_posterior: "Pendiente histórico: existe un movimiento posterior del mismo "
            + "equipo; no se debe sobrescribir.",
        pendiente_asignaciones_duplicadas: "Pendiente con asignaciones duplicadas para la "
            + "misma bomba: hay que depurar el maestro antes de conciliar.",
        pendiente_operacion_motor: "Pendiente de montaje, desmontaje o reemplazo: lo gobierna "
            + "el motor de montaje (posiciones, reservas y estados) y no se cierra con las "
            + "reglas de traslado físico."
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
            if (o.soloRecomendados) {
                out = out.filter(function (x) { return x.aplicada || x.diagnostico; });
            }
            return { ok: datos.ok, error: datos.error || "", items: out, total: out.length,
                datos: datos };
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

    /* ---------- Permisos antes de actuar ---------------------------------- */
    function requiereAdmin(permisos) {
        if (!esAdmin(permisos)) {
            return { ok: false, error: "Sólo un administrador autorizado puede conciliar "
                + "movimientos." };
        }
        return null;
    }
    /* Relee los permisos en SharePoint justo antes de escribir. Si la consulta
       no está disponible se exige igualmente el rol administrativo de la
       sesión. */
    function revalidarAdmin(permisos) {
        if (!esAdmin(permisos)) {
            return Promise.resolve({ ok: false,
                error: "Sólo un administrador autorizado puede conciliar movimientos." });
        }
        if (!api().getPermisosBombeo) return Promise.resolve({ ok: true });
        return Promise.resolve().then(function () {
            return api().getPermisosBombeo();
        }).then(function (p) {
            if (!esAdmin(p)) {
                return { ok: false, error: "Los permisos cambiaron: ya no tienes autorización "
                    + "administrativa para conciliar." };
            }
            return { ok: true };
        }).catch(function (err) {
            return { ok: false, error: "No se pudieron revalidar los permisos: "
                + ((err && err.message) || "error") + ". No se escribió nada." };
        });
    }

    function etagDe(m) { return txt(m && m.__etag); }

    function buscarMovimiento(titulo, datos) {
        return (datos.movimientos || []).filter(function (x) {
            return txt(x.Title) === txt(titulo);
        })[0] || null;
    }

    /* Verificar: vuelve a leer el estado y devuelve el diagnóstico fresco. */
    function verificar(titulo, permisos) {
        if (!puedeGestionar(permisos)) {
            return Promise.resolve({ ok: false,
                error: "Tu rol no permite consultar movimientos." });
        }
        return leerTodo().then(function (datos) {
            var m = buscarMovimiento(titulo, datos);
            if (!m) return { ok: false, error: "No se encontró el movimiento " + titulo + "." };
            var d = diagnosticar(m, datos);
            if (!d) {
                return { ok: true, yaCompletado: true, diagnostico: null,
                    mensaje: "El movimiento ya está cerrado (Completado o Cancelado)." };
            }
            return { ok: true, diagnostico: d };
        }).catch(function (err) {
            return { ok: false, error: String((err && err.message) || err) };
        });
    }

    /* Completar histórico: SOLO traslado físico con asignación aplicada y
       verificada, admin revalidado y ETag real. */
    function completarHistorico(titulo, permisos, detalle) {
        var f = requiereAdmin(permisos);
        if (f) return Promise.resolve(f);
        return leerTodo().then(function (datos) {
            var m = buscarMovimiento(titulo, datos);
            if (!m) return { ok: false, error: "No se encontró el movimiento " + titulo + "." };
            var d = diagnosticar(m, datos);
            if (!d) return { ok: true, yaCompletado: true, mensaje: "Ya estaba cerrado." };
            if (d.diagnostico !== "pendiente_asignacion_aplicada") {
                return { ok: false, error: "No se puede completar: " + d.diagnosticoTexto };
            }
            var etag = etagDe(m);
            if (!etag) {
                return { ok: false, error: "No se pudo obtener el ETag del movimiento; "
                    + "no se escribió nada. Reintenta la lectura." };
            }
            return revalidarAdmin(permisos).then(function (okp) {
                if (!okp.ok) return okp;
                var L = listas();
                var lista = L.movimientosBombas || "BomMovimientosBombas";
                return api().actualizarItemBombeo(lista, Number(m.Id), {
                    Resultado: "Completado",
                    DetalleResultado: txt(detalle)
                        || ("Conciliado administrativamente. Asignación vigente verificada "
                            + "por relectura. Destino " + d.destino + ".")
                }, etag).then(function () {
                    return api().getListItemsResiliente(lista,
                        ["Id", "Title", "Resultado", "DetalleResultado"])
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
                });
            });
        }).catch(function (err) {
            return { ok: false, error: String((err && err.message) || err) };
        });
    }

    /* Cancelar operación NO aplicada: SOLO si no hubo cambios. */
    function cancelarNoAplicada(titulo, permisos, motivo) {
        var f = requiereAdmin(permisos);
        if (f) return Promise.resolve(f);
        return leerTodo().then(function (datos) {
            var m = buscarMovimiento(titulo, datos);
            if (!m) return { ok: false, error: "No se encontró el movimiento " + titulo + "." };
            var d = diagnosticar(m, datos);
            if (!d) return { ok: false, error: "El movimiento ya está cerrado." };
            if (d.diagnostico !== "pendiente_sin_cambios") {
                return { ok: false, error: "No se puede cancelar: " + d.diagnosticoTexto };
            }
            var etag = etagDe(m);
            if (!etag) {
                return { ok: false, error: "No se pudo obtener el ETag del movimiento; "
                    + "no se escribió nada." };
            }
            return revalidarAdmin(permisos).then(function (okp) {
                if (!okp.ok) return okp;
                var L = listas();
                var lista = L.movimientosBombas || "BomMovimientosBombas";
                return api().actualizarItemBombeo(lista, Number(m.Id), {
                    Resultado: "Cancelado",
                    DetalleResultado: "Cancelado por conciliación: "
                        + (txt(motivo) || "la operación no se aplicó a la asignación.")
                }, etag).then(function () {
                    return api().getListItemsResiliente(lista,
                        ["Id", "Title", "Resultado"]).then(function (filas) {
                            var leido = (filas || []).filter(function (x) {
                                return txt(x.Title) === txt(titulo);
                            })[0];
                            if (!leido || cmp(leido.Resultado) !== "CANCELADO") {
                                return { ok: false, error: "La relectura no muestra Cancelado." };
                            }
                            return { ok: true, resultado: "Cancelado", movimiento: leido,
                                mensaje: "Operación cancelada y verificada." };
                        });
                });
            });
        }).catch(function (err) {
            return { ok: false, error: String((err && err.message) || err) };
        });
    }

    /* Reanudar: reutiliza el motor de montaje para una operación que tiene
       reserva. Conserva el control de concurrencia del repositorio. */
    function reanudar(titulo, permisos) {
        var f = requiereAdmin(permisos);
        if (f) return Promise.resolve(f);
        if (!root.MontajeCore || !api().montajeRepo) {
            return Promise.resolve({ ok: false,
                error: "El motor de montaje no está disponible." });
        }
        return revalidarAdmin(permisos).then(function (okp) {
            if (!okp.ok) return okp;
            var eng = root.MontajeCore.crearEngine(api().montajeRepo);
            return eng.reanudar(titulo, {
                enLinea: (typeof navigator === "undefined" || navigator.onLine !== false),
                usuario: txt(permisos && permisos.usuario),
                migracionCompletada: true,
                permisos: {
                    disponible: permisos && permisos.disponible !== false,
                    puedeGestionarMontajeYDesmontaje: true,
                    escrituraGlobal: !(permisos && permisos.escrituraGlobal === false),
                    soloVista: !!(permisos && permisos.soloVista)
                }
            }).then(function (r) {
                return { ok: !!(r && (r.ok || r.yaCompletado)), movimiento: r && r.movimiento,
                    error: r && !r.ok ? "No se pudo reanudar." : "" };
            });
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
        esTrasladoFisico: esTrasladoFisico,
        TEXTO_DX: TEXTO_DX,
        TEXTO_ACC: TEXTO_ACC,
        leerTodo: leerTodo
    };
})(typeof window !== "undefined" ? window : globalThis);
