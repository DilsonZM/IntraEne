/* ============================================================================
   TRAZABILIDAD DEL COMPONENTE — consolida los cuatro ejes (v17.61)
   ----------------------------------------------------------------------------
   EJES INDEPENDIENTES (no se mezclan):
     1. UBICACIÓN FÍSICA   → BomAsignacionesBombas (vigente) +
                             BomMovimientosBombas (histórico)
     2. MONTAJE            → BomEstaciones.BombaInstalada (y repuesto en posición)
     3. CONDICIÓN TÉCNICA  → BomEventosCondicion (vigente + histórico) +
                             BomMovimientosBombas.CondicionRetiro (heredado)
     4. ESTADO OPERATIVO   → BomBitacoraEstados (último reporte real)

   REGLAS
     · Una bomba desmontada NO aparece operativa por arrastrar un reporte
       antiguo: el estado operativo se muestra con su fecha y, si no hay
       montaje vigente, se anota «sin montaje vigente».
     · Un evento de condición NO es un traslado; un traslado NO es una
       reparación. El recorrido se arma con eventos REALES, sin imponer una
       secuencia fija.
     · Una conciliación administrativa no es un movimiento físico nuevo.
     · Si falta información se dice «Sin información suficiente». No se
       inventan fechas.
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
    function EC() { return root.EventosCondicion || {}; }
    function SE() { return root.SituacionEquipo || {}; }
    function listas() { return ((root.CONFIG || {}).sharePoint || {}).lists || {}; }

    var COL_BIT = ["Id", "Title", "BOMBA", "TAJO", "ESTACION", "ESTADO",
        "FECHA_HORA", "TECNICO", "TURNO_REF", "MOTIVO_STANDBY", "MOTIVO_DOWN",
        "OBSERVACIONES", "Created", "Modified"];

    /* ---------- Normalización de estado operativo ------------------------ */
    function estadoOperativoDe(v) {
        var t = cmp(v);
        if (t === "OPERATIVO") return "Operativo";
        if (t === "STANDBY") return "Standby";
        if (t === "DOWN") return "Down";
        if (t === "EN PROCESO") return "En proceso";
        return txt(v);
    }

    /* ---------- Lectura de las cuatro fuentes ----------------------------- */
    function leerBitacora() {
        if (!api().getListItemsResiliente) return Promise.resolve({ ok: false, items: [] });
        return api().getListItemsResiliente(
            listas().bitacoraEstados || "BomBitacoraEstados", COL_BIT)
            .then(function (filas) {
                return { ok: true, items: (filas || []).map(function (f) {
                    return {
                        id: Number(f.Id) || 0,
                        title: txt(f.Title),
                        bomba: txt(f.BOMBA),
                        tajo: txt(f.TAJO),
                        estacion: txt(f.ESTACION),
                        estado: estadoOperativoDe(f.ESTADO && f.ESTADO.Value !== undefined
                            ? f.ESTADO.Value : f.ESTADO),
                        estadoCrudo: f.ESTADO,
                        fechaHora: txt(f.FECHA_HORA),
                        tecnico: txt(f.TECNICO),
                        turno: txt(f.TURNO_REF),
                        motivoStandby: txt(f.MOTIVO_STANDBY),
                        motivoDown: txt(f.MOTIVO_DOWN),
                        observaciones: txt(f.OBSERVACIONES),
                        etag: txt(f.__etag || (f.__metadata && f.__metadata.etag))
                    };
                }) };
            }).catch(function (err) {
                return { ok: false, items: [], error: String((err && err.message) || err) };
            });
    }

    /* Lee TODO lo necesario para la vista general (una sola pasada). */
    function leerFlota() {
        return Promise.all([
            api().getListItemsResiliente(listas().activos || "BomActivos", SE().COL_ACTIVOS || ["Id", "Title", "Bomba"]),
            api().getListItemsResiliente(listas().estaciones || "BomEstaciones", SE().COL_ESTACIONES || ["Id", "Title"]),
            api().getListItemsResiliente(listas().asignacionesBombas || "BomAsignacionesBombas", SE().COL_ASIG || ["Id", "Title"]),
            api().getListItemsResiliente(listas().movimientosBombas || "BomMovimientosBombas", SE().COL_MOV || ["Id", "Title"]),
            leerBitacora(),
            (EC().leerTodos ? EC().leerTodos() : Promise.resolve({ ok: true, items: [] }))
        ]).then(function (r) {
            return {
                ok: true,
                activos: r[0] || [],
                estaciones: r[1] || [],
                asignaciones: r[2] || [],
                movimientos: r[3] || [],
                bitacora: (r[4] && r[4].items) || [],
                bitacoraOk: !!(r[4] && r[4].ok),
                eventos: (r[5] && r[5].items) || [],
                eventosOk: !!(r[5] && r[5].ok)
            };
        }).catch(function (err) {
            return { ok: false, error: String((err && err.message) || err),
                activos: [], estaciones: [], asignaciones: [], movimientos: [],
                bitacora: [], eventos: [], bitacoraOk: false, eventosOk: false };
        });
    }

    /* ---------- Último estado operativo ---------------------------------- */
    /* Acepta las filas normalizadas (`bomba`, `estado`…) y las CRUDAS de
       SharePoint (`BOMBA`, `ESTADO`…): la vista puede recibir cualquiera. */
    function bombaDeBitacora(b) { return txt(b && (b.bomba || b.BOMBA)); }
    function estadoDeBitacora(b) {
        var e = b && (b.estado !== undefined ? b.estado : b.ESTADO);
        return estadoOperativoDe(e && e.Value !== undefined ? e.Value : e);
    }
    function fechaDeBitacora(b) { return txt(b && (b.fechaHora || b.FECHA_HORA)); }
    function tecnicoDeBitacora(b) { return txt(b && (b.tecnico || b.TECNICO)); }

    function ultimoOperativo(codigo, bitacora) {
        var k = cmp(codigo);
        var filas = (bitacora || []).filter(function (b) { return cmp(bombaDeBitacora(b)) === k; });
        filas.sort(function (a, b) {
            var fa = fechaDeBitacora(a) || txt(a.creado);
            var fb = fechaDeBitacora(b) || txt(b.creado);
            if (fa !== fb) return fa < fb ? 1 : -1;
            return (b.id || b.Id || 0) - (a.id || a.Id || 0);
        });
        var r = filas[0];
        if (!r) return null;
        return {
            id: r.id || r.Id || 0,
            bomba: bombaDeBitacora(r),
            estado: estadoDeBitacora(r),
            fechaHora: fechaDeBitacora(r),
            tecnico: tecnicoDeBitacora(r)
        };
    }

    /* ---------- Montaje: incluye el repuesto en estación ------------------ */
    /* El repuesto NO ocupa la posición del titular: se detecta por
       BomEstaciones sin BombaInstalada pero con la bomba como Equipo, o por
       la asignación con referencia de posición. */
    function montajeDe(codigo, datos, sit) {
        var k = cmp(codigo);
        if (sit && sit.hayMontaje) {
            return { estado: "Montada", posicion: sit.posicion || null, detalle: "" };
        }
        var repuesto = (datos.estaciones || []).filter(function (p) {
            return !txt(p.BombaInstalada) && cmp(p.Equipo) === k;
        })[0] || null;
        if (repuesto) {
            return { estado: "Repuesto en estación", posicion: repuesto,
                detalle: txt(repuesto.Nombre || repuesto.Title) };
        }
        if (sit && sit.pendiente) return { estado: "Pendiente de verificación",
            posicion: null, detalle: txt(sit.pendiente.Title) };
        if (sit && sit.conflicto) return { estado: "Inconsistencia detectada",
            posicion: null, detalle: txt(sit.conflicto.titulo) };
        return { estado: "Sin montar", posicion: null, detalle: "" };
    }

    /* ---------- Ficha de un componente ------------------------------------ */
    function ficha(codigo, datos) {
        var k = cmp(codigo);
        var d = datos || {};
        var activo = (d.activos || []).filter(function (a) {
            var cod = a.codigo || a.Bomba || a.bomba || a.Title;
            return cmp(cod) === k;
        })[0] || null;

        var sit = null;
        if (SE().clasificar) {
            try {
                sit = SE().clasificar(codigo, {
                    activos: (d.activos || []).map(function (a) { return SE().normalizarActivo(a); }),
                    estaciones: (d.estaciones || []).map(function (p) { return SE().normalizarEstacion(p); }),
                    asignaciones: (d.asignaciones || []).map(function (a) { return SE().normalizarAsignacion(a); }),
                    movimientos: d.movimientos || [],
                    lecturaCompleta: true
                });
            } catch (e) { sit = null; }
        }

        var evCond = (EC().deEquipo ? EC().deEquipo(codigo, d.eventos) : []);
        var vigCond = (EC().vigente ? EC().vigente(evCond) : null);
        var ind = (EC().indicadores ? EC().indicadores(evCond) : {});
        var op = ultimoOperativo(codigo, d.bitacora);
        var mont = montajeDe(codigo, d, sit);

        return {
            codigo: codigo,
            activo: sit && sit.maestro ? sit.maestro : activo,
            situacion: sit,
            condicionVigente: vigCond,
            condicionTexto: vigCond ? vigCond.condicionNueva
                : (sit && sit.asignacion && txt(sit.asignacion.condicion) ? txt(sit.asignacion.condicion) : ""),
            condicionOrigen: vigCond ? "BomEventosCondicion" : (txt(sit && sit.asignacion && sit.asignacion.condicion) ? "CondicionActual (heredada)" : ""),
            montaje: mont,
            operativo: op,
            operativoAplicable: !!(op && sit && sit.hayMontaje),
            indicadores: ind,
            eventosCondicion: evCond
        };
    }

    /* ---------- Recorrido cronológico (historial consolidado) ------------- */
    /* Unifica y evita duplicar eventos de la misma operación. Clasifica por
       filtro: movimientos / montajes / desmontajes / reemplazos / condicion /
       estados / correcciones. */
    function origenEtiqueta(m) {
        var t = cmp(m.TipoOperacion);
        if (t === "MONTAJE") return "Montaje";
        if (t === "DESMONTAJE") return "Desmontaje";
        if (t === "REEMPLAZO") return "Reemplazo";
        if (t === "INCORPORACION") return "Incorporación";
        if (t === "REPUESTO") return "Repuesto";
        if (t === "MOVIMIENTOFISICO" || t === "TRASLADO" || t === "") return "Movimiento físico";
        return t;
    }

    function esCorreccion(m) {
        var r = cmp(m.DetalleResultado);
        return cmp(m.Title).indexOf("MOVUI-") === 0
            || r.indexOf("CONCILIADO ADMINISTRATIVAMENTE") >= 0;
    }

    function recorrido(codigo, datos) {
        var k = cmp(codigo);
        var out = [];

        /* 1. Movimientos de ubicación / montaje */
        (datos.movimientos || []).forEach(function (m) {
            var inst = txt(m.BombaInstalada) || txt(m.bombaInstalada) || "";
            var ret = txt(m.BombaRetirada) || txt(m.bombaRetirada) || "";
            if (cmp(inst) !== k && cmp(ret) !== k) return;
            var tipo = txt(m.TipoOperacion) || txt(m.tipoOperacion);
            var res = cmp(txt(m.Resultado) || txt(m.resultado));
            var filtro = "Movimientos físicos";
            var t = cmp(tipo);
            if (t === "MONTAJE") filtro = "Montajes";
            else if (t === "DESMONTAJE") filtro = "Desmontajes";
            else if (t === "REEMPLAZO") filtro = "Reemplazos";
            if (esCorreccion(m)) filtro = "Correcciones administrativas";
            out.push({
                fuente: "BomMovimientosBombas",
                idRegistro: txt(m.Id || m.id),
                clave: "MOV|" + txt(m.Title || m.title),
                titulo: esCorreccion(m)
                    ? ("Conciliación administrativa · " + origenEtiqueta(m))
                    : origenEtiqueta(m),
                tipoEvento: tipo,
                filtro: filtro,
                fechaEfectiva: txt(m.FechaEfectiva || m.fechaEfectiva),
                fechaRegistro: txt(m.FechaRegistro || m.fechaRegistro),
                responsable: txt(m.UsuarioResponsable || m.usuarioResponsable),
                ubicacionAntes: txt(m.PosicionOrigenClave || m.posicionOrigenClave),
                ubicacionDespues: txt(m.DestinoDetalle || m.destinoDetalle),
                condicionAntes: "",
                condicionDespues: txt(m.CondicionRetiro || m.condicionRetiro),
                ot: txt(m.ReferenciaOT || m.referenciaOt),
                observaciones: txt(m.Observaciones || m.observaciones),
                resultado: res === "COMPLETADO" ? "Completado"
                    : (res === "CANCELADO" ? "Cancelado" : (res === "PENDIENTE" ? "Pendiente" : res)),
                pendiente: res === "PENDIENTE",
                cancelado: res === "CANCELADO",
                correccion: esCorreccion(m),
                detalle: txt(m.DetalleResultado || m.detalleResultado),
                claveIdem: txt(m.ClaveIdempotencia || m.claveIdempotencia)
            });
        });

        /* 2. Eventos de condición técnica */
        (datos.eventos || []).forEach(function (e) {
            if (cmp(e.codigo) !== k) return;
            var anulado = !!e.motivoAnulacion;
            out.push({
                fuente: "BomEventosCondicion",
                idRegistro: String(e.id),
                clave: "COND|" + e.id,
                titulo: e.tipoEvento,
                tipoEvento: e.tipoEvento,
                filtro: anulado ? "Correcciones administrativas" : "Condición técnica",
                fechaEfectiva: e.fechaEfectiva,
                fechaRegistro: e.fechaRegistro,
                responsable: e.responsable,
                ubicacionAntes: "",
                ubicacionDespues: "",
                condicionAntes: e.condicionAnterior,
                condicionDespues: e.condicionNueva,
                ot: e.referenciaOt,
                observaciones: e.observaciones,
                resultado: anulado ? "Corregido" : e.resultado,
                pendiente: false,
                cancelado: anulado,
                correccion: anulado || e.eventoCorregidoId > 0,
                detalle: anulado ? e.motivoAnulacion : "",
                claveIdem: e.clave,
                correccionDe: e.eventoCorregidoId ? String(e.eventoCorregidoId) : ""
            });
        });

        /* 3. Estado operativo */
        (datos.bitacora || []).forEach(function (b) {
            if (cmp(bombaDeBitacora(b)) !== k) return;
            var est = estadoDeBitacora(b);
            var idb = b.id || b.Id;
            out.push({
                fuente: "BomBitacoraEstados",
                idRegistro: String(idb),
                clave: "OPE|" + idb,
                titulo: "Reporte operativo: " + est,
                tipoEvento: est,
                filtro: "Estados operativos",
                fechaEfectiva: fechaDeBitacora(b),
                fechaRegistro: fechaDeBitacora(b) || txt(b.Created),
                responsable: tecnicoDeBitacora(b),
                ubicacionAntes: "",
                ubicacionDespues: (b.estacion || b.ESTACION) ? ("Estación " + (b.estacion || b.ESTACION)) : "",
                condicionAntes: "",
                condicionDespues: "",
                ot: txt(b.turno || b.TURNO_REF),
                observaciones: [
                    (b.motivoDown || b.MOTIVO_DOWN) ? ("Down: " + (b.motivoDown || b.MOTIVO_DOWN)) : "",
                    (b.motivoStandby || b.MOTIVO_STANDBY) ? ("Standby: " + (b.motivoStandby || b.MOTIVO_STANDBY)) : "",
                    txt(b.observaciones || b.OBSERVACIONES)].filter(Boolean).join(" · "),
                resultado: "Completado",
                pendiente: false,
                cancelado: false,
                correccion: false,
                detalle: "",
                claveIdem: ""
            });
        });

        /* Orden: fecha efectiva; desempate fecha de registro; luego id. */
        out.sort(function (a, b) {
            var fa = txt(a.fechaEfectiva) || txt(a.fechaRegistro);
            var fb = txt(b.fechaEfectiva) || txt(b.fechaRegistro);
            if (fa !== fb) return fa < fb ? -1 : 1;
            var ra = txt(a.fechaRegistro), rb = txt(b.fechaRegistro);
            if (ra !== rb) return ra < rb ? -1 : 1;
            return (Number(a.idRegistro) || 0) - (Number(b.idRegistro) || 0);
        });
        return out;
    }

    /* ---------- Totales de la flota (filtros interactivos) --------------- */
    /* No sumar ejes distintos como si fuesen excluyentes: se devuelven por
       separado. */
    function totalesfiltros(fichas) {
        var t = { total: 0, montadas: 0, sinMontar: 0, repuesto: 0,
            enReparacion: 0, disponibles: 0, enPreservacion: 0,
            pendientes: 0, conflictos: 0, sinCondicion: 0 };
        (fichas || []).forEach(function (f) {
            t.total++;
            var m = cmp(f.montaje && f.montaje.estado);
            if (m === "MONTADA") t.montadas++;
            else if (m === "REPUESTO EN ESTACION") t.repuesto++;
            else if (m === "PENDIENTE DE VERIFICACION") t.pendientes++;
            else if (m === "INCONSISTENCIA DETECTADA") t.conflictos++;
            else t.sinMontar++;

            var c = txt(f.condicionTexto);
            if (!c) t.sinCondicion++;
            if (EC().esEnReparacion && EC().esEnReparacion(c)) t.enReparacion++;
            if (EC().esDisponible && EC().esDisponible(c)) t.disponibles++;
            if (EC().esPreservacion && EC().esPreservacion(c)) t.enPreservacion++;
        });
        return t;
    }

    root.Trazabilidad = {
        leerBitacora: leerBitacora,
        leerFlota: leerFlota,
        ultimoOperativo: ultimoOperativo,
        montajeDe: montajeDe,
        ficha: ficha,
        recorrido: recorrido,
        totalesfiltros: totalesfiltros,
        estadoOperativoDe: estadoOperativoDe,
        origenEtiqueta: origenEtiqueta,
        COL_BIT: COL_BIT
    };
})(typeof window !== "undefined" ? window : globalThis);
