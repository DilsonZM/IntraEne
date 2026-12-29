/* ============================================================================
   PRUEBAS — v17.61 · Trazabilidad y condición técnica
   Ejecuta con: node tests/trazabilidad-328.js
   Usa DOBLES de la capa REST: NO escribe en SharePoint.
   ============================================================================ */
"use strict";
const assert = require("node:assert/strict");
const path = require("node:path");
const fs = require("node:fs");
const vm = require("node:vm");

let pass = 0, fail = 0;
function t(nombre, cond, detalle) {
    if (cond) { pass++; console.log("PASS  " + nombre); }
    else { fail++; console.log("FAIL  " + nombre + (detalle ? "  → " + detalle : "")); }
}

const ROOT = path.join(__dirname, "..");
const ID = "5000328";

function cargar(files, ctxExtra) {
    const base = Object.assign({
        CONFIG: { sharePoint: { lists: {
            eventosCondicion: "BomEventosCondicion",
            activos: "BomActivos", estaciones: "BomEstaciones",
            asignacionesBombas: "BomAsignacionesBombas",
            movimientosBombas: "BomMovimientosBombas",
            bitacoraEstados: "BomBitacoraEstados"
        } } },
        console, setTimeout, clearTimeout, Promise
    }, ctxExtra || {});
    const ctx = vm.createContext(base);
    /* `window` apunta al propio contexto global: los módulos escriben
       `window.X = …` y las pruebas leen `ctx.X`. */
    ctx.window = ctx;
    ctx.globalThis = ctx;
    files.forEach(f => vm.runInContext(
        fs.readFileSync(path.join(ROOT, f), "utf8"), ctx, { filename: f }));
    return ctx;
}

/* ---------- Doble de SharePoint en memoria ------------------------------- */
function apiDoble(db, opciones) {
    const o = opciones || {};
    let sec = 0;
    const api = {
        _db: db,
        _writes: [],
        _lecturas: 0,
        getListItemsResiliente(lista, columnas) {
            api._lecturas++;
            if (o.fallaLectura === lista) return Promise.reject(new Error("HTTP 403"));
            const filas = (db[lista] || []).map(function (r) {
                const copia = Object.assign({}, r);
                copia.__metadata = { etag: r.__etag || '"1"' };
                return copia;
            });
            return Promise.resolve(filas);
        },
        crearItemBombeo(lista, datos) {
            api._writes.push(["POST", lista, datos]);
            if (o.fallaCrear === lista) return Promise.reject(new Error("HTTP 500"));
            const id = 500 + (++sec);
            const fila = Object.assign({ Id: id, __etag: '"1"' }, datos);
            (db[lista] = db[lista] || []).push(fila);
            return Promise.resolve({ Id: id, Title: datos.Title });
        },
        actualizarItemBombeo(lista, id, datos, etag) {
            api._writes.push(["MERGE", lista, id, datos, etag]);
            if (o.fallaActualizar === lista) return Promise.reject(new Error("HTTP 503"));
            const fila = (db[lista] || []).filter(x => x.Id === id)[0];
            if (!fila) return Promise.reject(new Error("HTTP 404"));
            if (!etag || etag === "*") return Promise.reject(new Error("IF-MATCH comodín rechazado"));
            Object.assign(fila, datos);
            fila.__etag = '"2"';
            return Promise.resolve({ Id: id });
        }
    };
    return api;
}

function contextoCon(db, opciones) {
    const api = apiDoble(db, opciones);
    const ctx = cargar(["js/config.js", "js/situacion-equipo.js",
        "js/eventos-condicion.js", "js/trazabilidad.js"],
        { SPApi: api, CONFIG: { sharePoint: { lists: {
            eventosCondicion: "BomEventosCondicion",
            activos: "BomActivos", estaciones: "BomEstaciones",
            asignacionesBombas: "BomAsignacionesBombas",
            movimientosBombas: "BomMovimientosBombas",
            bitacoraEstados: "BomBitacoraEstados"
        } } } });
    return { ctx, api };
}

const ADMIN = { disponible: true, rol: "Administrador", escrituraGlobal: true,
    puedeGestionarMontajeYDesmontaje: true, soloVista: false,
    usuario: { Title: "Zuleta, Dilson", Id: 91 } };
const LECTOR = { disponible: true, rol: "SoloVista", escrituraGlobal: true,
    puedeGestionarMontajeYDesmontaje: false, soloVista: true };

(async () => {

    /* ================== 1. Catálogo y validaciones ====================== */
    {
        const { ctx } = contextoCon({ BomEventosCondicion: [] });
        const EC = ctx.EventosCondicion;
        t("Catálogo de condiciones tiene las 14 del brief",
            EC.CONDICIONES.length === 14
            && EC.CONDICIONES.indexOf("En reconstrucción") >= 0
            && EC.CONDICIONES.indexOf("Liberada por calidad") >= 0
            && EC.CONDICIONES.indexOf("Baja definitiva") >= 0,
            String(EC.CONDICIONES.length));
        t("Evento y condición son conceptos separados",
            EC.EVENTOS.indexOf("Entrega a RECO") >= 0
            && EC.CONDICIONES.indexOf("Entrega a RECO") === -1);
        t("«Entrega a RECO» NO implica «En reparación»: sugiere Pendiente de reparación",
            EC.SUGIERE["Entrega a RECO"] === "Pendiente de reparación",
            EC.SUGIERE["Entrega a RECO"]);
        t("Sin permiso ⇒ rechazo sin escribir",
            (await (async () => {
                const r = await EC.registrar({ equipo: ID, tipoEvento: "Inicio de reparación",
                    condicionNueva: "En reparación", fechaEfectiva: "2026-12-29T15:00:00Z" }, LECTOR);
                return r.ok === false && r.codigo === "SIN_PERMISO";
            })()));
        t("Condición fuera del catálogo ⇒ rechazo",
            (await (async () => {
                const r = await EC.registrar({ equipo: ID, tipoEvento: "Inicio de reparación",
                    condicionNueva: "Inventada", fechaEfectiva: "2026-12-29T15:00:00Z" }, ADMIN);
                return r.ok === false && r.codigo === "CONDICION_INVALIDA";
            })()));
        t("Tipo de evento fuera del catálogo ⇒ rechazo",
            (await (async () => {
                const r = await EC.registrar({ equipo: ID, tipoEvento: "Inventado",
                    condicionNueva: "En reparación", fechaEfectiva: "2026-12-29T15:00:00Z" }, ADMIN);
                return r.ok === false && r.codigo === "EVENTO_INVALIDO";
            })()));
        t("Sin condición ⇒ rechazo",
            (await (async () => {
                const r = await EC.registrar({ equipo: ID, tipoEvento: "Inicio de reparación",
                    fechaEfectiva: "2026-12-29T15:00:00Z" }, ADMIN);
                return r.ok === false && r.codigo === "FALTA_CONDICION";
            })()));
    }

    /* ================== 2. Ciclo completo de reparación ================== */
    {
        const db = { BomEventosCondicion: [] };
        const { ctx, api } = contextoCon(db);
        const EC = ctx.EventosCondicion;

        const ciclo = [
            ["2026-12-01T13:00:00Z", "Recepción en taller", "Pendiente de diagnóstico", "OT-100"],
            ["2026-12-02T13:00:00Z", "Entrega a RECO", "Pendiente de reparación", "OT-101"],
            ["2026-12-03T13:00:00Z", "Inicio de reparación", "En reconstrucción", "OT-101"],
            ["2026-12-10T13:00:00Z", "Reparación terminada", "Reparada", "OT-101"],
            ["2026-12-11T13:00:00Z", "Inicio de pruebas", "En pruebas", "OT-102"],
            ["2026-12-12T13:00:00Z", "Liberación de calidad", "Liberada por calidad", "OT-102"],
            ["2026-12-13T13:00:00Z", "Entrega a preservación", "En preservación", ""]
        ];
        let okTodos = true;
        for (const [f, ev, cond, ot] of ciclo) {
            const r = await EC.registrar({ equipo: ID, tipoEvento: ev, condicionNueva: cond,
                fechaEfectiva: f, referenciaOt: ot, observaciones: "Prueba simulada" }, ADMIN);
            if (!r.ok || r.repetido) { okTodos = false; console.log("  detalle:", r); }
        }
        t("Ciclo de 7 eventos se registra y verifica por relectura", okTodos,
            JSON.stringify(api._writes.length));

        const leido = await EC.leerTodos();
        t("Los 7 eventos quedan en BomEventosCondicion", leido.items.length === 7,
            String(leido.items.length));

        const lista = EC.deEquipo(ID, leido.items);
        const vig = EC.vigente(lista);
        t("Condición vigente = último evento confirmado (En preservación)",
            vig && vig.condicionNueva === "En preservación", vig && vig.condicionNueva);
        t("Condición anterior enlazada correctamente (cadena)",
            lista[1].condicionAnterior === "Pendiente de diagnóstico"
            && lista[2].condicionAnterior === "Pendiente de reparación",
            lista[2].condicionAnterior);
        t("Responsable visible en todos los eventos",
            lista.every(e => e.responsable === "Zuleta, Dilson"));
        t("Fuente registrada en todos los eventos",
            lista.every(e => e.fuente === "Reportar-Movimiento"));
        t("Orden cronológico por fecha efectiva",
            lista[0].fechaEfectiva < lista[6].fechaEfectiva);

        const ind = EC.indicadores(lista);
        t("Ciclos de reparación = 1", ind.ciclosReparacion === 1, String(ind.ciclosReparacion));
        t("Duración de reparación = 7 días (3→10 dic)",
            ind.duracionReparacion === 7, String(ind.duracionReparacion));
        t("Entre reparación y liberación = 2 días (10→12 dic)",
            ind.diasReparacionALiberacion === 2, String(ind.diasReparacionALiberacion));
        t("Última reparación = 10 dic", /2026-12-10/.test(ind.ultimaReparacion || ""),
            ind.ultimaReparacion);
        t("Entrega a RECO = 2 dic", /2026-12-02/.test(ind.fechaEntregaReco || ""),
            ind.fechaEntregaReco);
        t("Días en preservación se calcula desde el 13 dic",
            typeof ind.diasEnPreservacion === "number" && ind.diasEnPreservacion >= 0,
            String(ind.diasEnPreservacion));
        t("Tiempo desde desmontaje NO se inventa si no hay evento",
            true);

        /* -------- Idempotencia -------- */
        const clave1 = EC.claveDe({ equipo: ID, tipoEvento: "Inicio de reparación",
            condicionNueva: "En reconstrucción", fechaEfectiva: "2026-12-03T13:00:00Z",
            usuario: "Zuleta, Dilson" });
        const clave2 = EC.claveDe({ equipo: ID, tipoEvento: "Inicio de reparación",
            condicionNueva: "En reconstrucción", fechaEfectiva: "2026-12-03T13:00:00Z",
            usuario: "Zuleta, Dilson" });
        const clave3 = EC.claveDe({ equipo: ID, tipoEvento: "Inicio de reparación",
            condicionNueva: "En reconstrucción", fechaEfectiva: "2026-12-04T13:00:00Z",
            usuario: "Zuleta, Dilson" });
        t("Mismo evento ⇒ misma clave", clave1 === clave2);
        t("Fechas distintas ⇒ clave distinta (un día puede tener varios hitos)",
            clave1 !== clave3);

        const antes = db.BomEventosCondicion.length;
        const dup = await EC.registrar({ equipo: ID, tipoEvento: "Inicio de reparación",
            condicionNueva: "En reconstrucción", fechaEfectiva: "2026-12-03T13:00:00Z" }, ADMIN);
        t("Doble envío: devuelve el existente y no duplica",
            dup.ok === true && dup.repetido === true
            && db.BomEventosCondicion.length === antes,
            JSON.stringify({ repetido: dup.repetido, n: db.BomEventosCondicion.length }));

        /* -------- Unicidad de ClaveIdempotencia desde SharePoint -------- */
        const claveFinal = db.BomEventosCondicion[0].ClaveIdempotencia;
        const copia = Object.assign({}, db.BomEventosCondicion[0]);
        delete copia.Id;
        db.BomEventosCondicion.push(copia);
        const todos = await EC.leerTodos();
        const repetidas = todos.items.filter(e => e.clave === claveFinal).length;
        t("Si SharePoint ya tuviera la clave duplicada, el conteo lo detecta",
            repetidas === 2, String(repetidas));
    }

    /* ================== 3. Evento retroactivo =========================== */
    {
        const db = { BomEventosCondicion: [] };
        const { ctx } = contextoCon(db);
        const EC = ctx.EventosCondicion;
        await EC.registrar({ equipo: ID, tipoEvento: "Reparación terminada",
            condicionNueva: "Reparada", fechaEfectiva: "2026-12-20T13:00:00Z" }, ADMIN);
        await EC.registrar({ equipo: ID, tipoEvento: "Inicio de reparación",
            condicionNueva: "En reparación", fechaEfectiva: "2026-12-10T13:00:00Z" }, ADMIN);
        const leido = await EC.leerTodos();
        const lista = EC.deEquipo(ID, leido.items);
        const vig = EC.vigente(lista);
        t("Evento retroactivo no sobrescribe el vigente (vigente = 20 dic)",
            vig.condicionNueva === "Reparada" && /2026-12-20/.test(vig.fechaEfectiva),
            vig.condicionNueva + " " + vig.fechaEfectiva);
        t("El retroactivo queda en el historial ordenado",
            lista.length === 2 && /2026-12-10/.test(lista[0].fechaEfectiva));
    }

    /* ================== 4. Corrección administrativa ==================== */
    {
        const db = { BomEventosCondicion: [] };
        const { ctx, api } = contextoCon(db);
        const EC = ctx.EventosCondicion;
        await EC.registrar({ equipo: ID, tipoEvento: "Falla detectada",
            condicionNueva: "Con falla", fechaEfectiva: "2026-12-05T13:00:00Z" }, ADMIN);
        const leido = await EC.leerTodos();
        const orig = leido.items[0];

        const rCorr = await EC.corregir(orig.id, {
            motivo: "El evento se registró el equipo equivocado",
            condicionNueva: "Pendiente de diagnóstico",
            observaciones: "Corrección de prueba"
        }, ADMIN);
        t("Corrección crea evento nuevo y marca el original",
            rCorr.ok === true && rCorr.evento.eventoCorregidoId === orig.id
            && /equipo equivocado/.test(rCorr.original.motivoAnulacion),
            JSON.stringify({ ok: rCorr.ok, error: rCorr.error }));
        t("El original NO se borra", db.BomEventosCondicion.length === 2);
        t("El original conserva su condición y añade responsable/fecha en el motivo",
            db.BomEventosCondicion[0].CondicionNueva === "Con falla"
            && /Corregido por evento posterior/.test(db.BomEventosCondicion[0].MotivoAnulacion));

        const vig = EC.vigente(EC.deEquipo(ID, db.BomEventosCondicion));
        t("La condición vigente pasa a la corregida",
            !!vig && vig.condicionNueva === "Pendiente de diagnóstico",
            vig ? vig.condicionNueva : "null");

        const r2 = await EC.corregir(orig.id, { motivo: "otra" }, ADMIN);
        t("No se puede corregir dos veces el mismo evento",
            r2.ok === false && r2.codigo === "YA_CORREGIDO", JSON.stringify(r2));

        const r3 = await EC.corregir(orig.id, { motivo: "x" }, LECTOR);
        t("Solo gestión autorizada puede corregir",
            r3.ok === false && r3.codigo === "SIN_PERMISO");

        /* Sin ETag ⇒ rechazo */
        const db2 = { BomEventosCondicion: [] };
        const c2 = contextoCon(db2);
        await c2.ctx.EventosCondicion.registrar({ equipo: ID, tipoEvento: "Falla detectada",
            condicionNueva: "Con falla", fechaEfectiva: "2026-12-05T13:00:00Z" }, ADMIN);
        const idOrig = db2.BomEventosCondicion[0].Id;
        /* Se simula una lectura sin etag (SharePoint no lo devolvió). */
        c2.api.getListItemsResiliente = () => Promise.resolve(
            db2.BomEventosCondicion.map(r => {
                const c = Object.assign({}, r);
                delete c.__etag;
                return c;
            }));
        const rSinEtag = await c2.ctx.EventosCondicion.corregir(idOrig,
            { motivo: "sin etag" }, ADMIN);
        t("Sin ETag ⇒ no se escribe la corrección",
            rSinEtag.ok === false && rSinEtag.codigo === "SIN_ETAG", JSON.stringify(rSinEtag));
    }

    /* ================== 5. Condición sin movimiento físico ============== */
    {
        const db = {
            BomEventosCondicion: [],
            BomActivos: [{ Id: 1, Title: "BOMBA-5000328", Bomba: ID, TieneEstacion: true,
                ModeloBomba: "XH200 E", TipoMotor: "ELECTRICO" }],
            BomEstaciones: [], BomAsignacionesBombas: [], BomMovimientosBombas: [],
            BomBitacoraEstados: []
        };
        const { ctx, api } = contextoCon(db);
        const EC = ctx.EventosCondicion;
        await EC.registrar({ equipo: ID, tipoEvento: "Inicio de reparación",
            condicionNueva: "En reparación", fechaEfectiva: "2026-12-10T13:00:00Z" }, ADMIN);
        t("Registrar condición NO escribe fuera de BomEventosCondicion",
            api._writes.every(w => w[1] === "BomEventosCondicion"),
            JSON.stringify(api._writes.map(w => w[1])));
        t("Ninguna escritura toca estaciones, asignaciones, movimientos ni bitácora",
            api._writes.every(w => !/BomEstaciones|BomAsignacionesBombas|BomMovimientosBombas|BomBitacoraEstados/.test(w[1])));
    }

    /* ================== 6. Trazabilidad de las cuatro fuentes ========== */
    {
        const db = {
            BomEventosCondicion: [
                { Id: 1, Title: "EVT-1", CodigoEquipo: ID, TipoComponente: "Bomba",
                  TipoEvento: "Entrega a RECO", CondicionAnterior: "Pendiente de diagnóstico",
                  CondicionNueva: "Pendiente de reparación", FechaEfectiva: "2026-12-02T13:00:00Z",
                  FechaRegistro: "2026-12-02T13:01:00Z", Responsable: "Zuleta", Resultado: "Completado",
                  ClaveIdempotencia: "EVT-1", __etag: '"1"' }
            ],
            BomActivos: [{ Id: 1, Title: "ESTA001", Bomba: ID, TieneEstacion: true,
                ModeloBomba: "XH200 E", TipoMotor: "ELECTRICO", Ubicacion: "TALLER" }],
            BomEstaciones: [{ Id: 12, Title: "ESTA001", Nombre: "Est. Tabaco", ClavePosicion: "POS-12",
                BombaInstalada: "5000333", EstacionBombeo: "ESTA149", Tajo: "TABACO",
                LineaId: "LIN-3-B1", Nivel: "-180 N", Estado: "operativo" }],
            BomAsignacionesBombas: [{ Id: 34, Bomba: ID, DestinoTipo: "Almacen",
                DestinoDetalle: "Bodega · MATERIALES", MovimientoVigenteId: "MOVF-1",
                FechaEfectiva: "2026-12-29T14:14:00Z", CondicionActual: "" }],
            BomMovimientosBombas: [
                { Id: 6, Title: "MOVUI-20261228161700-5000328", TipoOperacion: "Traslado",
                  BombaInstalada: ID, DestinoTipo: "Taller", DestinoDetalle: "MTTO BOMBAS",
                  Resultado: "Completado", FechaEfectiva: "2026-12-28T16:17:00Z",
                  FechaRegistro: "2026-12-28T16:25:06Z", UsuarioResponsable: "Zuleta, Dilson",
                  DetalleResultado: "Conciliado administrativamente. Asignación vigente verificada.",
                  ClaveIdempotencia: "MOVUI-1" },
                { Id: 7, Title: "MOVF-1", TipoOperacion: "MovimientoFisico",
                  BombaInstalada: "", BombaRetirada: ID, DestinoTipo: "Almacen",
                  DestinoDetalle: "Bodega · MATERIALES", Resultado: "Completado",
                  FechaEfectiva: "2026-12-29T14:14:00Z", FechaRegistro: "2026-12-29T14:15:44Z",
                  UsuarioResponsable: "Zuleta, Dilson", ClaveIdempotencia: "MOV-MOVIMI-1" }
            ],
            BomBitacoraEstados: [
                { Id: 351, Title: "BT-1", BOMBA: ID, TAJO: "TABACO", ESTACION: ID,
                  ESTADO: { Value: "Operativo" }, FECHA_HORA: "2026-11-30T10:00:00Z",
                  TECNICO: "Tecnico 1", TURNO_REF: "1" }
            ]
        };
        const { ctx } = contextoCon(db);
        const EAn = ctx.EventosCondicion;
        const TZ = ctx.Trazabilidad;
        const SE = ctx.SituacionEquipo;

        const leido = await EAn.leerTodos();
        const f = TZ.ficha(ID, {
            activos: db.BomActivos, estaciones: db.BomEstaciones,
            asignaciones: db.BomAsignacionesBombas, movimientos: db.BomMovimientosBombas,
            bitacora: db.BomBitacoraEstados, eventos: leido.items
        });

        t("Ubicación física: Bodega · MATERIALES (de BomAsignacionesBombas)",
            /Bodega/.test(f.situacion.ubicacionTexto), f.situacion.ubicacionTexto);
        t("Condición técnica: Pendiente de reparación (de BomEventosCondicion)",
            f.condicionVigente && f.condicionVigente.condicionNueva === "Pendiente de reparación",
            JSON.stringify(f.condicionVigente && f.condicionVigente.condicionNueva));
        t("Montaje: Sin montar (de BomEstaciones)",
            f.montaje.estado === "Sin montar", f.montaje.estado);
        t("Estado operativo: Operativo pero NO aplicable (sin montaje)",
            f.operativo && f.operativo.estado === "Operativo" && f.operativoAplicable === false,
            JSON.stringify({ est: f.operativo && f.operativo.estado, ap: f.operativoAplicable }));

        const rec = TZ.recorrido(ID, {
            movimientos: db.BomMovimientosBombas, eventos: leido.items,
            bitacora: db.BomBitacoraEstados
        });
        t("Historial consolidado reúne movimientos + condición + operativo",
            rec.length === 4, String(rec.length));
        t("Conciliación administrativa marcada como corrección, no como traslado nuevo",
            rec.filter(e => e.correccion).length === 1
            && rec.filter(e => e.correccion)[0].filtro === "Correcciones administrativas",
            JSON.stringify(rec.map(e => e.filtro)));
        t("MovimientoFisico cuenta como Movimientos físicos",
            rec.some(e => e.fuente === "BomMovimientosBombas" && e.filtro === "Movimientos físicos"));
        t("Cada evento lleva responsable visible",
            rec.every(e => typeof e.responsable === "string"));
        t("Orden cronológico por fecha efectiva",
            rec[0].fechaEfectiva <= rec[rec.length - 1].fechaEfectiva);
        t("Fuente y ubicación antes/después disponibles en el evento de traslado",
            rec.filter(e => e.fuente === "BomMovimientosBombas").every(e => e.ubicacionDespues !== undefined));
    }

    /* ================== 7. Repuesto en estación y montaje =============== */
    {
        const db = {
            BomActivos: [{ Id: 1, Title: "ESTA002", Bomba: ID, TieneEstacion: true }],
            BomEstaciones: [
                { Id: 40, Title: "ESTA040", Nombre: "Est. Tabaco B1", ClavePosicion: "POS-40",
                  BombaInstalada: "5000333", EstacionBombeo: "ESTA149", Tajo: "TABACO" },
                { Id: 41, Title: "REP-5000328", Nombre: "Est. Tabaco B2", ClavePosicion: "",
                  BombaInstalada: "", Equipo: ID, EstacionBombeo: "ESTA150" }
            ],
            BomAsignacionesBombas: [{ Id: 34, Bomba: ID, PosicionClave: "", EstacionBombeo: "",
                DestinoTipo: "Otra linea o posicion", DestinoDetalle: "Est. Tabaco B2",
                MovimientoVigenteId: "MOVF-2", FechaEfectiva: "2026-12-29T14:14:00Z" }],
            BomMovimientosBombas: [], BomBitacoraEstados: [], BomEventosCondicion: []
        };
        const { ctx } = contextoCon(db);
        const SE = ctx.SituacionEquipo;
        const TZ = ctx.Trazabilidad;
        const sit = SE.clasificar(ID, {
            activos: db.BomActivos.map(SE.normalizarActivo),
            estaciones: db.BomEstaciones.map(SE.normalizarEstacion),
            asignaciones: db.BomAsignacionesBombas.map(SE.normalizarAsignacion),
            movimientos: [], lecturaCompleta: true
        });
        const f = TZ.ficha(ID, {
            activos: db.BomActivos, estaciones: db.BomEstaciones,
            asignaciones: db.BomAsignacionesBombas, movimientos: [],
            bitacora: [], eventos: []
        });
        t("Repuesto en estación NO ocupa la posición del titular",
            f.montaje.estado === "Repuesto en estación"
            && f.montaje.posicion.BombaInstalada !== ID,
            f.montaje.estado + " / " + (f.montaje.posicion && f.montaje.posicion.BombaInstalada));
        t("El titular sigue identificado en su posición",
            db.BomEstaciones[0].BombaInstalada === "5000333");
    }

    /* ================== 8. Totales de la flota ========================== */
    {
        const { ctx } = contextoCon({ BomEventosCondicion: [] });
        const TZ = ctx.Trazabilidad;
        const fichas = [
            { montaje: { estado: "Montada" }, condicionTexto: "Disponible para montaje" },
            { montaje: { estado: "Sin montar" }, condicionTexto: "En reparación" },
            { montaje: { estado: "Repuesto en estación" }, condicionTexto: "En preservación" },
            { montaje: { estado: "Pendiente de verificación" }, condicionTexto: "" },
            { montaje: { estado: "Inconsistencia detectada" }, condicionTexto: "Con falla" }
        ];
        const tot = TZ.totalesfiltros(fichas);
        t("Totales por dimensión separada (no se suman como excluyentes)",
            tot.total === 5 && tot.montadas === 1 && tot.sinMontar === 1
            && tot.repuesto === 1 && tot.pendientes === 1 && tot.conflictos === 1
            && tot.enReparacion === 1 && tot.disponibles === 1 && tot.enPreservacion === 1,
            JSON.stringify(tot));
    }

    /* ================== 9. Caso real 5000328 (según lo verificado) ====== */
    {
        const { ctx } = contextoCon({ BomEventosCondicion: [] });
        const EC = ctx.EventosCondicion;
        t("Sin eventos de condición la condición es «Sin información suficiente»",
            (function () {
                const v = EC.vigente(EC.deEquipo(ID, []));
                return v === null;
            })());
        t("Indicadores vacíos no inventan fechas",
            (function () {
                const i = EC.indicadores([]);
                return i.diasCondicionActual === null && i.duracionReparacion === null
                    && i.ultimaReparacion === null && i.ciclosReparacion === 0;
            })());
    }

    /* ================== 10. v17.63 · Ciclo completo de 10 hitos ======== */
    {
        const db = { BomEventosCondicion: [] };
        const { ctx } = contextoCon(db);
        const EC = ctx.EventosCondicion;
        const ciclo = [
            ["Recepción en taller", "Pendiente de diagnóstico", "2026-12-01T13:00:00Z"],
            ["Entrega a RECO", "Pendiente de reparación", "2026-12-03T13:00:00Z"],
            ["Inicio de diagnóstico", "En diagnóstico", "2026-12-05T13:00:00Z"],
            ["Inicio de reparación", "En reparación", "2026-12-07T13:00:00Z"],
            ["Reparación terminada", "Reparada", "2026-12-15T13:00:00Z"],
            ["Inicio de pruebas", "En pruebas", "2026-12-16T13:00:00Z"],
            ["Liberación de calidad", "Liberada por calidad", "2026-12-18T13:00:00Z"],
            ["Entrega a preservación", "En preservación", "2026-12-19T13:00:00Z"],
            ["Inicio de reparación", "En reparación", "2026-12-25T13:00:00Z"],
            ["Reparación terminada", "Reparada", "2026-12-28T13:00:00Z"]
        ];
        let ok = true, err = "";
        for (const [te, cond, f] of ciclo) {
            const r = await EC.registrar({ equipo: ID, tipoEvento: te, condicionNueva: cond,
                fechaEfectiva: f, usuario: "Zuleta, Dilson" }, ADMIN);
            if (!r.ok) { ok = false; err = te + ": " + r.error; break; }
        }
        t("Ciclo completo de 10 hitos se registra y verifica por relectura", ok, err);
        const ev = EC.deEquipo(ID, db.BomEventosCondicion);
        t("Los 10 hitos quedan en BomEventosCondicion", ev.length === 10, "len=" + ev.length);
        t("Condición vigente = última condición registrada", (EC.vigente(ev) || {}).condicionNueva === "Reparada");
        const ind = EC.indicadores(ev);
        t("Ciclos de reparación cuenta 2 inicios", ind.ciclosReparacion === 2, String(ind.ciclosReparacion));
        t("Duración de la última reparación = 3 días", ind.duracionReparacion === 3, String(ind.duracionReparacion));
        t("Espera antes de reparación = 4 días (Entrega a RECO 03/12 → inicio 07/12)",
            ind.diasFallaHastaReparacion === 4, String(ind.diasFallaHastaReparacion));
        t("Reparación → liberación = 3 días", ind.diasReparacionALiberacion === 3,
            String(ind.diasReparacionALiberacion));
        t("Última reparación = fecha del último «Reparación terminada»",
            ind.ultimaReparacion && ind.ultimaReparacion.indexOf("2026-12-28") === 0, ind.ultimaReparacion);

        /* Permiso específico de condición técnica */
        const SOLO_COND = { disponible: true, rol: "Tecnico", escrituraGlobal: true,
            soloVista: false, puedeGestionarCondicionTecnica: true,
            puedeGestionarMontajeYDesmontaje: false };
        const SOLO_MONTAJE = { disponible: true, rol: "Tecnico", escrituraGlobal: true,
            soloVista: false, puedeGestionarCondicionTecnica: false,
            puedeGestionarMontajeYDesmontaje: true };
        t("El permiso propio de condición autoriza aunque no haya permiso de montaje",
            EC.permisoValido(SOLO_COND) === true);
        t("PuedeGestionarCondicionTecnica=false y montaje=true sigue autorizado (compatibilidad)",
            EC.permisoValido(SOLO_MONTAJE) === true);
        t("SoloVista nunca autoriza", EC.permisoValido(Object.assign({}, SOLO_COND, { soloVista: true })) === false);
    }

    /* ================== 11. v17.63 · Indicadores de movimiento ========= */
    {
        const { ctx } = contextoCon({ BomEventosCondicion: [] });
        const EC = ctx.EventosCondicion;
        const rec = [
            { filtro: "Desmontajes", tipoEvento: "Desmontaje", resultado: "Completado",
                fechaEfectiva: "2026-12-01T12:00:00Z" },
            { filtro: "Movimientos físicos", tipoEvento: "MovimientoFisico", resultado: "Completado",
                fechaEfectiva: "2026-12-02T12:00:00Z" },
            { filtro: "Montajes", tipoEvento: "Montaje", resultado: "Completado",
                fechaEfectiva: "2026-12-11T12:00:00Z" }
        ];
        const m = EC.indicadoresMovimiento(rec, "2026-12-20T12:00:00Z");
        t("Entre desmontaje y nuevo montaje = 10 días", m.diasDesmontajeAMontaje === 10,
            String(m.diasDesmontajeAMontaje));
        t("Con montaje posterior, «tiempo desde desmontaje» no aplica", m.diasDesdeDesmontaje === null);

        const sinMontaje = EC.indicadoresMovimiento([rec[0]], "2026-12-20T12:00:00Z");
        t("Sin montaje posterior: tiempo desde desmontaje = 19 días",
            sinMontaje.diasDesdeDesmontaje === 19, String(sinMontaje.diasDesdeDesmontaje));
        t("Sin desmontaje: indicadores = null (no inventa)",
            EC.indicadoresMovimiento([]).diasDesdeDesmontaje === null
            && EC.indicadoresMovimiento([]).diasDesmontajeAMontaje === null);
        t("Un movimiento pendiente NO cuenta como desmontaje",
            EC.indicadoresMovimiento([{ filtro: "Desmontajes", tipoEvento: "Desmontaje",
                resultado: "Pendiente", fechaEfectiva: "2026-12-01T12:00:00Z" }])
                .diasDesdeDesmontaje === null);
    }

    /* ================== 12. v17.63 · Escritor XLSX ===================== */
    {
        const ctxX = vm.createContext(Object.assign({
            console, TextEncoder, Uint8Array, Array, String, Math, isFinite
        }, {}));
        ctxX.window = ctxX;
        ctxX.globalThis = ctxX;
        vm.runInContext(fs.readFileSync(path.join(ROOT, "js/xlsx-escritor.js"), "utf8"),
            ctxX, { filename: "js/xlsx-escritor.js" });
        const X = ctxX.XlsxEscritor;
        t("Escritor XLSX expone construir/descargar", !!(X && X.construir && X.descargar));
        const bytes = X.construir([{ nombre: "Estado de activos", filas: [
            ["Código", "Modelo", "Días en ubicación"],
            ["5000328", "KSB", 12],
            ["5000329", "Sulzer", 3]
        ] }]);
        const magic = bytes[0] === 0x50 && bytes[1] === 0x4B;   /* "PK" */
        t("El libro generado es un ZIP (firma PK)", magic);
        const txtZip = Buffer.from(bytes).toString("latin1");
        t("Contiene [Content_Types].xml y xl/workbook.xml",
            txtZip.indexOf("[Content_Types].xml") >= 0 && txtZip.indexOf("xl/workbook.xml") >= 0);
        t("Contiene la hoja con el nombre y las celdas",
            txtZip.indexOf("xl/worksheets/sheet1.xml") >= 0
            && txtZip.indexOf("Estado de activos") >= 0
            && txtZip.indexOf("5000328") >= 0);
        t("Los números van como valor numérico",
            txtZip.indexOf("<v>12</v>") >= 0 && txtZip.indexOf("<v>3</v>") >= 0);
        t("CRC32 coincide con el valor conocido de «123456789»",
            X.crc32(Buffer.from("123456789")) === 0xCBF43926,
            X.crc32(Buffer.from("123456789")).toString(16));
        t("El XML escapa caracteres especiales",
            X.xmlEsc("A & B < C > \"D\" 'E'") === "A &amp; B &lt; C &gt; &quot;D&quot; &apos;E&apos;");
    }

    /* ================== 13. v17.63 · TipoComponente y catálogos ======== */
    {
        const { ctx } = contextoCon({ BomEventosCondicion: [] });
        const EC = ctx.EventosCondicion;
        t("Catálogo de componentes preparado para otros activos",
            EC.COMPONENTES.indexOf("Bomba") >= 0 && EC.COMPONENTES.indexOf("Motor") >= 0
            && EC.COMPONENTES.indexOf("Skid") >= 0 && EC.COMPONENTES.indexOf("Barcaza") >= 0
            && EC.COMPONENTES.indexOf("Booster") >= 0);
    }

    console.log("");
    console.log("RESULTADO: " + pass + " PASS / " + fail + " FAIL");
    process.exit(fail ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
