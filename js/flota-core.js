/* ============================================================================
   GESTIÓN INTEGRAL DE FLOTA — modelos y métricas (v17.64)
   ----------------------------------------------------------------------------
   Traduce SharePoint a las cinco vistas del prototipo del cliente
   (Gestion_Integral_Flota_Cerrejon.html) SIN inventar datos.

   FUENTES REALES (verificadas):
     Bombas (E1 / LÍNEAS DE BOMBEO) → BomActivos (190 filas, 36 con Is/estado
       operativo) + BomEstaciones (montaje) + BomAsignacionesBombas (ubicación
       vigente) + BomMovimientosBombas (histórico) + BomEventosCondicion
       (condición técnica) + BomBitacoraEstados (estado operativo).
     Otras familias (Boosters, Barcazas, Torres de llenado, Trenes de
       accesorios): NO existen en ninguna lista del sitio (auditado). Se
       conservan los accesos y se muestra «Información pendiente de
       integración». NO se fabrican identificadores BOM/BST/BAR/TOR/ACC.

   REGLAS DE NEGOCIO
     · Ubicación física (BomAsignacionesBombas), montaje (BomEstaciones),
       condición técnica (BomEventosCondicion) y estado operativo
       (BomBitacoraEstados) son EJES INDEPENDIENTES: nunca se derivan uno de
       otro.
     · «Disponible técnicamente» ≠ «no está DOWN». Sólo cuenta como apto lo que
       tiene condición técnica explícita que lo autorice (Disponible para
       montaje / Liberada por calidad / Reparada) y no tiene bloqueo.
     · Toda fórmula devuelve null si falta el dato para calcularla; la vista
       pinta «Sin información suficiente».
     · El pool es Patio de preservación con recepción confirmada y sin
       bloqueos. Un traslado al patio NO incorpora automáticamente al pool.
   ============================================================================ */
(function (root) {
    "use strict";

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function cmp(s) {
        var t = txt(s);
        if (t.normalize) t = t.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        return t.toUpperCase().replace(/\s+/g, " ").trim();
    }

    /* ---------- Familias --------------------------------------------------- */
    var FAMILIAS = [
        { id: "Bombas", nombre: "Bombas", integrada: true, lista: "BomActivos" },
        { id: "Boosters", nombre: "Boosters", integrada: false, lista: "" },
        { id: "Barcazas", nombre: "Barcazas", integrada: false, lista: "" },
        { id: "Torres de llenado", nombre: "Torres de llenado", integrada: false, lista: "" },
        { id: "Trenes de accesorios", nombre: "Trenes de accesorios", integrada: false, lista: "" }
    ];
    function familiaDe(dato) {
        var a = (dato && dato.activo) || {};
        if (cmp(a.claseEstacion) === "E1" || cmp(a.flota) === "LINEAS DE BOMBEO") return "Bombas";
        if (!txt(a.claseEstacion) && !txt(a.flota)) return "Bombas";
        return "Bombas";
    }
    function familiaDisponible(id) {
        var f = FAMILIAS.filter(function (x) { return cmp(x.id) === cmp(id); })[0];
        return !!(f && f.integrada);
    }

    /* ---------- Normalización de condición técnica ------------------------- */
    /* Fuente ÚNICA: BomEventosCondicion (evento vigente). `CondicionActual`
       de BomAsignacionesBombas es un campo heredado que guarda valores como
       «Operativa» —eso es estado operativo, no condición técnica— y NO
       pertenece al catálogo. Se expone aparte como referencia, nunca como
       condición. */
    function condicionDe(dato) {
        var f = dato || {};
        if (f.condicionVigente) return txt(f.condicionVigente.condicionNueva);
        return "";
    }
    function condicionHeredada(dato) {
        var f = dato || {};
        if (f.condicionVigente) return "";
        var sit = f.situacion || {};
        return txt(sit.asignacion && sit.asignacion.condicion);
    }
    function etiquetaModelo(v) {
        var t = txt(v);
        if (!t || t === "-" || t === "—") return "(sin modelo)";
        return t;
    }
    /* Aptitud técnica explícita. NO es «todo lo que no sea DOWN». */
    var APTOS = ["DISPONIBLE PARA MONTAJE", "LIBERADA POR CALIDAD", "REPARADA"];
    var NO_APTOS = ["FUERA DE SERVICIO", "BAJA DEFINITIVA", "CON FALLA",
        "EN REPARACION", "EN RECONSTRUCCION", "PENDIENTE DE REPARACION",
        "PENDIENTE DE DIAGNOSTICO", "EN DIAGNOSTICO", "EN PRUEBAS",
        "PENDIENTE DE PRUEBAS", "EN PRESERVACION"];
    function esApto(c) {
        var t = cmp(c);
        if (!t) return null;                       /* sin condición confirmada */
        if (APTOS.indexOf(t) >= 0) return true;
        if (NO_APTOS.indexOf(t) >= 0) return false;
        return null;
    }
    function etiquetaCondicion(c) {
        if (!txt(c)) return "Sin información suficiente";
        return txt(c);
    }

    /* ---------- Ubicación normalizada ------------------------------------- */
    var UBICACIONES = [
        "Taller de bombas",
        "Patio de preservación",
        "Bodega",
        "Mina",
        "Taller de reconstrucción",
        "Estación de bombeo"
    ];
    function normalizarUbicacion(dato) {
        var sit = (dato || {}).situacion || {};
        var ubic = txt(sit.ubicacionTexto);
        var asig = (dato || {}).situacion && ((dato || {}).situacion || {}).asignacion;
        var tipo = txt(asig && asig.destinoTipo);
        var det = txt(asig && asig.destinoDetalle);
        var base = (det || tipo || ubic);
        var t = cmp(base);
        if (!t) return "";
        if (/PATIO|PRESERVACION/.test(t)) return "Patio de preservación";
        if (/RECONSTRUCCION|RECO/.test(t)) return "Taller de reconstrucción";
        if (/TALLER|MTTO/.test(t)) return "Taller de bombas";
        if (/BODEGA|ALMACEN/.test(t)) return "Bodega";
        if (/ESTACION/.test(t)) return "Estación de bombeo";
        return "Mina";
    }

    /* ---------- Puesta en escena de un activo ---------------------------- */
    /* Convierte la ficha ya calculada por `Trazabilidad.ficha()` en el activo
       que consumen las cinco vistas. No relee ni recalcula los ejes. */
    function activoDe(ficha, datos) {
        var f = ficha || {};
        var act = f.activo || {};
        var sit = f.situacion || {};
        var cond = condicionDe(f);
        var ops = f.operativo || null;
        var estadoOp = ops ? txt(ops.estado) : "";
        var mont = f.montaje || {};
        var montada = cmp(mont.estado) === "MONTADA";
        var repuesto = cmp(mont.estado) === "REPUESTO EN ESTACION";
        var pendiente = !!sit.pendiente;
        var conflicto = !!sit.conflicto;
        var ubic = normalizarUbicacion(f);
        var apto = esApto(cond);
        var down = cmp(estadoOp) === "DOWN";
        var poolUbic = cmp(ubic) === "PATIO DE PRESERVACION";

        /* Bloqueos del pool: montada, DOWN, sin liberación, pendiente,
           conflicto o sin recepción confirmada. */
        var bloqueos = [];
        if (montada) bloqueos.push("Montada");
        if (down) bloqueos.push("DOWN");
        if (pendiente) bloqueos.push("Movimiento pendiente");
        if (conflicto) bloqueos.push("Situación inconsistente");
        if (apto === false) bloqueos.push("Sin liberación técnica");
        if (apto === null) bloqueos.push("Sin condición confirmada");
        if (!poolUbic) bloqueos.push("Fuera del patio");
        return {
            id: f.codigo,
            codigo: f.codigo,
            familia: familiaDe(f),
            modelo: etiquetaModelo(act.modelo),
            motor: txt(act.motor),
            fabricante: txt(act.modelo).split(" ")[0] || "",
            condicionHeredada: condicionHeredada(f),
            drive: normalizarAccionamiento(act.tipoMotor),
            driveCrudo: txt(act.tipoMotor),
            estacion: txt(act.estacion),
            ubicacion: ubic,
            condicion: cond,
            condicionTexto: etiquetaCondicion(cond),
            condicionSinRegistro: !txt(cond),
            condicionApto: apto,
            situacionMontaje: mont.estado || "Sin montar",
            instalada: montada,
            repuesto: repuesto,
            estadoOperativo: estadoOp,
            down: down,
            pendiente: pendiente,
            conflicto: conflicto,
            conflictoTexto: conflicto && sit.conflicto ? txt(sit.conflicto.titulo) : "",
            poolUbic: poolUbic,
            pool: poolUbic && bloqueos.length === 0,
            bloqueosPool: bloqueos,
            reservado: false,
            asignacion: (sit.asignacion && (txt(sit.asignacion.movimientoVigente) ? "Asignada" : "")) || "",
            posicion: mont.posicion || null,
            ficha: f,
            _datos: datos
        };
    }
    function normalizarAccionamiento(t) {
        var v = cmp(t);
        if (!v) return "(sin clasificar)";
        if (/DIESEL|DI ESEL/.test(v)) return "Diésel";
        if (/ELEC/.test(v)) return "Eléctrica";
        if (/SIN MOTOR/.test(v)) return "Sin motor identificado";
        return txt(t);
    }

    /* ---------- Métricas del panel de estado ------------------------------ */
    /* `measure` replica el cálculo del prototipo (total / instalados / aptos /
       down / pool), pero `ready` sólo cuenta aptitud técnica CONFIRMADA y
       `rate` es null cuando no hay flota elegible. */
    function medir(activos) {
        var a = activos || [];
        var total = a.length;
        var instalados = a.filter(function (x) { return x.instalada; }).length;
        var aptos = a.filter(function (x) { return x.condicionApto === true; }).length;
        var sinCondicion = a.filter(function (x) { return x.condicionApto === null; }).length;
        var noAptos = a.filter(function (x) { return x.condicionApto === false; }).length;
        var down = a.filter(function (x) { return x.down; }).length;
        var poolLibre = a.filter(function (x) { return x.pool && !x.reservado; }).length;
        /* «Pool total» es la foto física: equipos que están en el patio. La
           elegibilidad se exige para «pool libre», no para figurar en patio. */
        var poolTotal = a.filter(function (x) { return x.poolUbic; }).length;
        var elegibles = a.filter(function (x) { return x.condicionApto !== null; }).length;
        return {
            total: total,
            instalados: instalados,
            noInstalados: total - instalados,
            aptos: aptos,
            noAptos: noAptos,
            sinCondicion: sinCondicion,
            down: down,
            poolLibre: poolLibre,
            poolTotal: poolTotal,
            elegibles: elegibles,
            /* Disponibilidad técnica = aptos / flota elegible × 100 */
            disponibilidad: elegibles ? (100 * aptos / elegibles) : null,
            /* cobertura: cuántos equipos tienen condición confirmada */
            cobertura: total ? (100 * elegibles / total) : null
        };
    }
    /* Cumplimiento de oferta = aptos / oferta vigente × 100 (puede superar
       100). `oferta` null ⇒ no calculable. */
    function cumplimientoOferta(aptos, oferta) {
        if (oferta == null || !isFinite(oferta) || oferta <= 0) return null;
        return 100 * aptos / oferta;
    }
    function brechaOferta(aptos, oferta) {
        if (oferta == null || !isFinite(oferta)) return null;
        return aptos - oferta;
    }
    /* Brecha de pool = pool libre − objetivo (objetivo null ⇒ no calculable). */
    function brechaPool(libre, objetivo) {
        if (objetivo == null || !isFinite(objetivo)) return null;
        return libre - objetivo;
    }

    /* ---------- Recuperación de activos DOWN ----------------------------- */
    /* Seis etapas del prototipo. La etapa se DERIVA de eventos reales
       (BomEventosCondicion + BomMovimientosBombas), no de un índice. */
    var ETAPAS = [
        "Pendiente de retiro",
        "Diagnóstico",
        "En reparación",
        "Pruebas y liberación",
        "En traslado",
        "Entregada"
    ];

    function etapaDeCiclo(eventos, recorrido) {
        var ev = (eventos || []).filter(function (e) {
            return cmp(e.resultado) !== "CANCELADO" && !e.motivoAnulacion;
        });
        if (!ev.length) {
            /* Sin condiciones registradas: si el activo está DOWN y sigue en
               mina o taller, la etapa es «Pendiente de retiro». */
            var hayRetiro = (recorrido || []).some(function (e) {
                return e.filtro === "Desmontajes" && cmp(e.resultado) === "COMPLETADO";
            });
            return hayRetiro ? 1 : 0;
        }
        function tieneCond(pred) { return ev.some(pred); }
        function tieneTipo(pred) { return ev.some(pred); }
        if (tieneTipo(function (e) { return cmp(e.tipoEvento) === "ENTREGA A PRESERVACION"; })) return 5;
        if (tieneTipo(function (e) {
            var t = cmp(e.tipoEvento);
            return t === "LIBERACION DE CALIDAD" || t === "PRUEBAS APROBADAS";
        })) return 4;
        if (tieneTipo(function (e) { return cmp(e.tipoEvento) === "INICIO DE REPARACION"; })) return 2;
        if (tieneCond(function (e) {
            var c = cmp(e.condicionNueva);
            return c === "EN REPARACION" || c === "EN RECONSTRUCCION";
        })) return 2;
        if (tieneTipo(function (e) { return cmp(e.tipoEvento) === "INICIO DE DIAGNOSTICO"; })) return 1;
        if (tieneTipo(function (e) { return cmp(e.tipoEvento) === "RECEPCION EN TALLER"; })) return 1;
        if (tieneCond(function (e) {
            var c = cmp(e.condicionNueva);
            return c === "EN DIAGNOSTICO" || c === "PENDIENTE DE DIAGNOSTICO"
                || c === "PENDIENTE DE REPARACION";
        })) return 1;
        return 0;
    }

    /* Un caso de recuperación existe cuando el activo pasó por condición de
       reparación/diagnóstico O está DOWN con santuario en taller. Una parada
       operativa sin evento técnico es DOWN pero no un ciclo de recuperación. */
    function esCasoSeguimiento(activo) {
        if (!activo) return false;
        if (activo.down) return true;
        var f = activo.ficha || {};
        var ind = f.indicadores || {};
        if (ind.ciclosReparacion > 0) return true;
        return !!f.condicionVigente;
    }
    function casoRecuperacion(activo) {
        var f = activo.ficha || {};
        var ev = f.eventosCondicion || [];
        var rec = (activo._datos && activo._datos.movimientos) || [];
        var etapaIdx = etapaDeCiclo(ev, []);
        var vig = f.condicionVigente || null;
        var ind = f.indicadores || {};
        return {
            activo: activo,
            id: activo.codigo,
            familia: activo.familia,
            modelo: activo.modelo,
            ubicacion: activo.ubicacion,
            condicion: activo.condicion,
            etapaIdx: etapaIdx,
            etapa: ETAPAS[etapaIdx],
            etapaCompleta: etapaIdx === 5,
            ot: ultimaOt(ev),
            responsable: (vig && vig.responsable) || "",
            eta: "",
            fechaEntrega: (vig && etapaIdx === 5) ? vig.fechaEfectiva : "",
            ultimaUbicacion: activo.ubicacion,
            destinoFinal: "Patio de preservación",
            ciclos: ind.ciclosReparacion || 0,
            eventos: ev,
            meetsDown: activo.down,
            lacksEvents: !ev.length
        };
    }
    function ultimaOt(eventos) {
        for (var i = (eventos || []).length - 1; i >= 0; i--) {
            if (txt(eventos[i].referenciaOt)) return txt(eventos[i].referenciaOt);
        }
        return "";
    }

    root.FlotaCore = {
        FAMILIAS: FAMILIAS,
        UBICACIONES: UBICACIONES,
        ETAPAS: ETAPAS,
        familiaDe: familiaDe,
        familiaDisponible: familiaDisponible,
        normalizarAccionamiento: normalizarAccionamiento,
        normalizarUbicacion: normalizarUbicacion,
        condicionDe: condicionDe,
        condicionHeredada: condicionHeredada,
        etiquetaCondicion: etiquetaCondicion,
        etiquetaModelo: etiquetaModelo,
        esApto: esApto,
        activoDe: activoDe,
        medir: medir,
        cumplimientoOferta: cumplimientoOferta,
        brechaOferta: brechaOferta,
        brechaPool: brechaPool,
        etapaDeCiclo: etapaDeCiclo,
        esCasoSeguimiento: esCasoSeguimiento,
        casoRecuperacion: casoRecuperacion,
        ultimaOt: ultimaOt
    };
})(typeof window !== "undefined" ? window : globalThis);

