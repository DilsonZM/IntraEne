/* ============================================================================
   PRUEBAS — v17.81 · Módulo de Telemetría (lógica pura, sin DOM)
   Ejecuta con: node tests\telemetria-328.js

   Cubre:
     · Plan base: 92 bombas, 1.196 actividades, 1.196 identificadores únicos.
     · Cálculos: estados, avance, programado, atraso, indicadores.
     · Permisos: Administrador escribe; Supervisor/Operador/SoloVista no.
     · Exportación: genera un .xlsx real (OOXML con hojas).
   Sin SharePoint y sin navegador.
   ============================================================================ */
"use strict";
const assert = require("node:assert/strict");
const path = require("node:path");
const fs = require("node:fs");
const vm = require("node:vm");

let pass = 0, fail = 0;
function t(nombre, cond, detalle) {
    if (cond) { pass++; console.log("PASS  " + nombre); }
    else { fail++; console.log("FAIL  " + nombre + (detalle ? "  -> " + detalle : "")); }
}

const ROOT = path.join(__dirname, "..");
function cargar(files, extra) {
    const ctx = vm.createContext(Object.assign({
        console, Intl, Date, isFinite, Number, String, Math, JSON,
        navigator: { onLine: true }
    }, extra || {}));
    ctx.window = ctx; ctx.globalThis = ctx;
    files.forEach(f => vm.runInContext(fs.readFileSync(path.join(ROOT, f), "utf8"),
        ctx, { filename: f }));
    return ctx;
}

const creados = [];
const TeApiFake = {
    LISTAS: { avances: "TeAvances", auditoria: "TeAuditoria", actividades: "TeActividades",
              equipos: "TeEquipos", frentes: "TeFrentes", entregables: "TeEntregables",
              recepciones: "TeRecepciones", verificaciones: "TeVerificaciones" },
    crear: function (l, d) { creados.push({ lista: l, datos: d }); return Promise.resolve({ ok: true }); },
    actualizar: function () { return Promise.resolve({ ok: true }); },
    leerTodo: function () {
        return Promise.resolve({ ok: true, proyectos: [], equipos: [], actividades: [], avances: [],
            recepciones: [], entregables: [], frentes: [], verificaciones: [] });
    },
    limpiarCache: function () { return Promise.resolve(); },
    actualizarItem: function () { return Promise.resolve({ ok: true }); }
};
const ctx = cargar([
    "js/telemetria-plan.js",
    "js/telemetria-calculos.js",
    "js/telemetria-permisos.js",
    "js/xlsx-escritor.js",
    "js/telemetria-exportacion.js",
    "js/telemetria-puente.js"
], { TeApi: TeApiFake,
     TePermisos: { cargar: function () { return Promise.resolve({ escribir: true, rol: "Administrador" }); } },
     SPApi: { getCurrentUser: function () { return Promise.resolve({ Title: "Prueba" }); } },
     location: { search: "?v=17.91" },
     document: { readyState: "complete", addEventListener: function () {},
                 querySelectorAll: function () { return []; } } });
const P = ctx.TE_PLAN_BASE;
const Calc = ctx.TeCalc;
const Perm = ctx.TePermisos;

/* ---------- 1. Plan base ---------------------------------------------- */
t("Plan base con 92 bombas", P.pumps.length === 92, "got " + P.pumps.length);
t("Plan base con 16 frentes", P.fronts.length === 16, "got " + P.fronts.length);
let acts = 0; const ids = new Set();
P.pumps.forEach(p => (p.plan || []).forEach(a => { acts++; ids.add(a.id); }));
t("Plan base con 1.196 actividades", acts === 1196, "got " + acts);
t("1.196 identificadores únicos", ids.size === 1196, "got " + ids.size);
t("Fecha de corte 2026-12-29", P.cutoff === "2026-12-29", "got " + P.cutoff);
t("Primera bomba TAB-01", P.pumps[0].code === "TAB-01", P.pumps[0].code);

/* ---------- 2. Estados de actividad ------------------------------------ */
t("Actividad 100% es Finalizada",
    Calc.estadoActividad({ pct: 100, end: "2026-01-01" }, "2026-12-29") === "Finalizada");
t("Actividad con fin vencido y avance parcial es Atrasada",
    Calc.estadoActividad({ pct: 50, end: "2026-01-01" }, "2026-12-29") === "Atrasada");
t("Actividad sin avance y fin futuro es Sin reporte",
    Calc.estadoActividad({ pct: null, end: "2027-06-01" }, "2026-12-29") === "Sin reporte");
t("Actividad 0% con fin futuro es Pendiente",
    Calc.estadoActividad({ pct: 0, end: "2027-06-01" }, "2026-12-29") === "Pendiente");
t("Actividad no aplicable es No aplica",
    Calc.estadoActividad({ pct: 0, na: true }, "2026-12-29") === "No aplica");

/* ---------- 3. Avance programado y atraso ------------------------------ */
const prog = Calc.programado({ start: "2026-01-01", end: "2026-12-31" }, "2026-07-01");
t("Avance programado a mitad de año ≈ 50%", prog >= 48 && prog <= 51, "got " + prog);
const dias = Calc.diasAtraso({ pct: 0, end: "2026-12-01" }, "2026-12-11");
t("Días de atraso = 10", dias === 10, "got " + dias);
t("Actividad finalizada no tiene atraso",
    Calc.diasAtraso({ pct: 100, end: "2026-01-01" }, "2026-12-29") === 0);

/* ---------- 4. Indicadores -------------------------------------------- */
const ind = Calc.indicadores(P, P.cutoff);
t("92 bombas previstas", ind.previstas === 92, "got " + ind.previstas);
t("2 bombas instaladas", ind.instaladas === 2, "got " + ind.instaladas);
t("90 bombas pendientes", ind.pendientes === 90, "got " + ind.pendientes);
t("1.196 actividades aplicables", ind.actividadesAplicables === 1196, "got " + ind.actividadesAplicables);
t("122 actividades finalizadas", ind.finalizadas === 122, "got " + ind.finalizadas);
t("Porcentaje de instalación 2%", ind.pctInstalacion === 2, "got " + ind.pctInstalacion);
t("Avance real en 0..100", ind.avanceReal >= 0 && ind.avanceReal <= 100, "got " + ind.avanceReal);

/* ---------- 5. Permisos ----------------------------------------------- */
function permiso(p) {
    return Perm.evaluar(Object.assign({
        disponible: true, rol: "Administrador", activo: true, listado: true,
        escrituraGlobal: true, soloVista: false, esAdmin: true,
        nativo: { agregar: true, editar: true }, fila: {
            PuedeVerTelemetria: "Sí",
            PuedeEditarPlanTelemetria: "Sí",
            PuedeRegistrarAvanceTelemetria: "Sí",
            PuedeGestionarEntregablesTelemetria: "Sí",
            PuedeGestionarRecepcionesTelemetria: "Sí",
            PuedeImportarTelemetria: "Sí",
            PuedeExportarTelemetria: "Sí"
        }
    }, p));
}

const admin = permiso({});
t("Administrador puede escribir", admin.escribir === true);
t("Administrador registra avances", admin.registrarAvance === true);
t("Administrador exporta", admin.exportar === true);

const sup = permiso({
    rol: "Supervisor", esAdmin: false, soloVista: true,
    fila: { PuedeVerTelemetria: "Sí", PuedeEditarPlanTelemetria: "No", PuedeRegistrarAvanceTelemetria: "No" }
});
t("Supervisor no escribe", sup.escribir === false);
t("Supervisor no registra avances", sup.registrarAvance === false);
t("Supervisor sí consulta", sup.consulta === true);
t("Supervisor sí exporta", sup.exportar === true);

const op = permiso({
    rol: "Operador", esAdmin: false, soloVista: true,
    fila: { PuedeVerTelemetria: "Sí", PuedeRegistrarAvanceTelemetria: "No" }
});
t("Operador no escribe", op.escribir === false);
t("Operador no registra avances", op.registrarAvance === false);

const vista = permiso({ rol: "SoloVista", esAdmin: false, soloVista: true, fila: {} });
t("SoloVista no escribe", vista.escribir === false);

const bloqueado = permiso({ rol: "Administrador", esAdmin: true, activo: false });
t("Usuario inactivo no escribe", bloqueado.escribir === false);
t("Usuario inactivo no consulta", bloqueado.consulta === false);

const sinRol = permiso({ rol: "", esAdmin: false, soloVista: true, fila: null, listado: false });
t("Usuario sin rol no escribe", sinRol.escribir === false);

const globalOff = permiso({
    rol: "Administrador", esAdmin: true, escrituraGlobal: false
});
t("Escritura global apagada bloquea", globalOff.escribir === false);

const noPermiso = permiso({
    rol: "Administrador", esAdmin: true,
    fila: { PuedeRegistrarAvanceTelemetria: "No" }
});
t("Permiso 'No' no se interpreta como verdadero", noPermiso.registrarAvance === false);

const nativo = permiso({
    rol: "Administrador", esAdmin: true,
    nativo: { agregar: false, editar: false }
});
t("Sin permisos nativos de SharePoint bloquea", nativo.escribir === false);

/* ---------- 6. Exportación XLSX --------------------------------------- */
let capturado = null;
ctx.XlsxEscritor.descargar = function (nombre, hojas) { capturado = { nombre, hojas }; };
const res = ctx.TeExport.exportar({
    plan: P, corte: P.cutoff, avances: [], entregables: [], recepciones: []
});
t("Exportación produce archivo .xlsx", /\.xlsx$/.test(res.archivo), res.archivo);
t("Exportación incluye 7 hojas", res.hojas.length === 7, res.hojas.join(","));
t("Hoja Plan detallado presente", res.hojas.indexOf("Plan detallado") >= 0);
t("Hoja Resumen presente", res.hojas.indexOf("Resumen") >= 0);
t("xlsx real: cabecera PK", (() => {
    const bytes = ctx.XlsxEscritor.construir(capturado.hojas);
    return bytes && bytes[0] === 0x50 && bytes[1] === 0x4B;
})());

/* ---------- Resumen --------------------------------------------------- */
/* ---------- N. Telemetría: estados de guardado e idempotencia ---------- */
(async function () {
    const puente = ctx.TeBridge;
    const E = puente.estado();

    /* 1. Doble guardado simultáneo: se rechaza el segundo. */
    E.perm = { escribir: true, rol: "Administrador" };
    E.guardando = true;
    let bloqueado = false;
    try { await puente.guardar({ pumps: [], fronts: [] }, 0); }
    catch (e) { bloqueado = /guardado en curso/.test(e.message); }
    t("Doble guardado simultáneo se rechaza", bloqueado);
    E.guardando = false;

    /* 2. Clave de idempotencia determinista y sin fila duplicada. */
    const base = JSON.parse(JSON.stringify(ctx.TE_PLAN_BASE));
    E.base = ctx.TE_PLAN_BASE;
    E.items = { avances: [], verificaciones: [], actividades: [], equipos: [], frentes: [],
                entregables: [], recepciones: [] };
    const data = JSON.parse(JSON.stringify(base));
    data.pumps[0].plan[0].pct = 60;

    try { await puente.guardar(data, 0); } catch (e) { /* otros cambios sin fila en TeActividades */ }
    const av1 = creados.filter(x => x.lista === "TeAvances");
    t("Un cambio de avance crea exactamente una fila", av1.length === 1, "got " + av1.length);
    const clave = av1[0] && av1[0].datos.ClaveIdempotencia;
    t("La clave de idempotencia es determinista (sin timestamp)",
        typeof clave === "string" && /^AV-TAB-01-01-60-\d{4}-\d{2}-\d{2}$/.test(clave), String(clave));

    /* El registro creado ya existe en SharePoint: reintentar no debe duplicar. */
    E.items.avances = [{ Id: 999, IdActividad: "TAB-01-01", AvanceNuevo: 60,
                         FechaEfectiva: clave.slice(-10), ClaveIdempotencia: clave,
                         FechaRegistro: new Date().toISOString() }];
    const antes = creados.filter(x => x.lista === "TeAvances").length;
    try { await puente.guardar(data, 1); } catch (e) { /* idem */ }
    const despues = creados.filter(x => x.lista === "TeAvances").length;
    t("Reintentar con la misma clave no duplica la fila", despues === antes,
        antes + " -> " + despues);

    console.log("\nRESULTADO: " + pass + " PASS, " + fail + " FAIL");
})();
