/* ============================================================================
   PRUEBAS — v17.64 · Gestión integral de flota (lógica pura, sin DOM)
   Ejecuta con: node tests\flota-328.js
   Sin SharePoint, sin navegador: sólo FlotaCore (modelos y métricas).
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
function cargar(files) {
    const ctx = vm.createContext({ console, Intl, Date, isFinite, Number, String, Math });
    ctx.window = ctx; ctx.globalThis = ctx;
    files.forEach(f => vm.runInContext(fs.readFileSync(path.join(ROOT, f), "utf8"),
        ctx, { filename: f }));
    return ctx;
}

const ctx = cargar(["js/flota-core.js"]);
const FC = ctx.FlotaCore;

/* ---------- Fábrica de fichas simuladas -------------------------------- */
function ficha(o) {
    const x = Object.assign({
        codigo: "5000001",
        activo: { modelo: "XH200 E", motor: "M1", tipoMotor: "ELECTRICO", claseEstacion: "E1", flota: "LINEAS DE BOMBEO" },
        situacion: { ubicacionTexto: "Taller de bombas", asignacion: { destinoTipo: "Taller", destinoDetalle: "Taller de bombas", condicion: "Operativa" }, pendiente: null, conflicto: null },
        montaje: { estado: "Sin montar", posicion: null, detalle: "" },
        condicionVigente: null,
        condicionTexto: "",
        operativo: { estado: "Operativo", fechaHora: "2026-12-01T10:00:00Z" },
        indicadores: { ciclosReparacion: 0 },
        eventosCondicion: []
    }, o || {});
    return x;
}

(async () => {

    /* ============== 1. Familias: sólo Bombas tiene datos ============== */
    t("Existen las 5 familias del prototipo",
        FC.FAMILIAS.length === 5
        && FC.FAMILIAS.map(f => f.id).join("|") ===
        "Bombas|Boosters|Barcazas|Torres de llenado|Trenes de accesorios",
        FC.FAMILIAS.map(f => f.id).join("|"));
    t("Sólo Bombas está integrada; el resto queda pendiente",
        FC.familiaDisponible("Bombas") === true
        && FC.familiaDisponible("Boosters") === false
        && FC.familiaDisponible("Barcazas") === false
        && FC.familiaDisponible("Torres de llenado") === false
        && FC.familiaDisponible("Trenes de accesorios") === false);
    t("Toda fila de BomActivos (E1) se clasifica como Bomba",
        FC.familiaDe({ activo: { claseEstacion: "E1", flota: "LINEAS DE BOMBEO" } }) === "Bombas");
    t("No se fabrican identificadores ficticios",
        !/BOM-001|BST-001|BAR-001|TOR-001|ACC-001/.test(
            JSON.stringify(FC.FAMILIAS) + JSON.stringify(FC.ETAPAS)));

    /* ============== 2. Condición técnica y aptitud ==================== */
    const conCond = (c) => FC.esApto(c);
    t("Apto: Disponible para montaje / Liberada / Reparada",
        conCond("Disponible para montaje") === true
        && conCond("Liberada por calidad") === true
        && conCond("Reparada") === true);
    t("NO apto: las condiciones de reparación, prueba y baja",
        conCond("Con falla") === false && conCond("En reparación") === false
        && conCond("En reconstrucción") === false
        && conCond("Fuera de servicio") === false
        && conCond("Baja definitiva") === false
        && conCond("En preservación") === false);
    t("Sin condición ⇒ aptitud DESCONOCIDA (null), no se asume disponible",
        conCond("") === null && conCond(null) === null);
    t("La condición heredada de la asignación NO es condición técnica",
        (function () {
            const a = FC.activoDe(ficha({}), {});
            return a.condicion === "" && a.condicionApto === null
                && a.condicionHeredada === "Operativa";
        })());
    t("Un equipo que no está DOWN no se marca apto automáticamente",
        (function () {
            const a = FC.activoDe(ficha({}), {});
            return a.down === false && a.condicionApto === null;
        })());

    /* ============== 3. Fórmulas del dashboard ======================== */
    t("Disponibilidad técnica = aptos / elegibles × 100",
        (function () {
            const m = FC.medir([
                { condicionApto: true, instalada: false, down: false, pool: false, reservado: false },
                { condicionApto: true, instalada: true, down: false, pool: false, reservado: false },
                { condicionApto: false, instalada: false, down: true, pool: false, reservado: false },
                { condicionApto: null, instalada: false, down: false, pool: false, reservado: false }
            ]);
            /* 2 aptos de 3 elegibles (los null no son elegibles) */
            return Math.abs(m.disponibilidad - (200 / 3)) < 1e-9 && m.elegibles === 3;
        })());
    t("Sin flota elegible ⇒ disponibilidad null (no se divide por cero)",
        FC.medir([{ condicionApto: null }]).disponibilidad === null);
    t("Cumplimiento de oferta puede superar el 100%",
        FC.cumplimientoOferta(12, 8) === 150);
    t("Cumplimiento de oferta con oferta 0 ⇒ null (no infinito)",
        FC.cumplimientoOferta(5, 0) === null);
    t("Cumplimiento de oferta con oferta nula ⇒ null",
        FC.cumplimientoOferta(5, null) === null);
    t("Brecha de oferta = aptos − oferta",
        FC.brechaOferta(12, 8) === 4 && FC.brechaOferta(6, 10) === -4);
    t("Brecha de oferta sin oferta ⇒ null",
        FC.brechaOferta(6, null) === null);
    t("Brecha de pool sin objetivo configurado ⇒ null",
        FC.brechaPool(4, null) === null && FC.brechaPool(4, 10) === -6);

    /* ============== 4. Pool: bloqueos =============================== */
    t("Montada ⇒ nunca es pool libre",
        (function () {
            const a = FC.activoDe(ficha({
                condicionVigente: { condicionNueva: "Disponible para montaje" },
                situacion: { ubicacionTexto: "Patio de preservación", asignacion: { destinoTipo: "Patio", destinoDetalle: "Patio de preservación" } },
                montaje: { estado: "Montada", posicion: {} }
            }), {});
            return a.pool === false && a.bloqueosPool.indexOf("Montada") >= 0;
        })());
    t("DOWN ⇒ nunca es pool libre",
        (function () {
            const a = FC.activoDe(ficha({
                condicionVigente: { condicionNueva: "Disponible para montaje" },
                situacion: { ubicacionTexto: "Patio de preservación", asignacion: { destinoTipo: "Patio", destinoDetalle: "Patio de preservación" } },
                operativo: { estado: "Down" }
            }), {});
            return a.pool === false && a.bloqueosPool.indexOf("DOWN") >= 0;
        })());
    t("Sin liberación técnica (apto false) ⇒ no es pool",
        (function () {
            const a = FC.activoDe(ficha({
                condicionVigente: { condicionNueva: "En reparación" },
                situacion: { ubicacionTexto: "Patio de preservación", asignacion: { destinoTipo: "Patio", destinoDetalle: "Patio de preservación" } }
            }), {});
            return a.pool === false;
        })());
    t("Sin condición confirmada ⇒ no es pool",
        (function () {
            const a = FC.activoDe(ficha({
                situacion: { ubicacionTexto: "Patio de preservación", asignacion: { destinoTipo: "Patio", destinoDetalle: "Patio de preservación" } }
            }), {});
            return a.pool === false && a.bloqueosPool.indexOf("Sin condición confirmada") >= 0;
        })());
    t("Con movimiento pendiente ⇒ no es pool",
        (function () {
            const a = FC.activoDe(ficha({
                condicionVigente: { condicionNueva: "Disponible para montaje" },
                situacion: { ubicacionTexto: "Patio de preservación", asignacion: { destinoTipo: "Patio", destinoDetalle: "Patio de preservación" }, pendiente: { Id: 9 } }
            }), {});
            return a.pool === false && a.bloqueosPool.indexOf("Movimiento pendiente") >= 0;
        })());
    t("Un traslado al patio NO incorpora al pool automáticamente",
        (function () {
            const a = FC.activoDe(ficha({
                situacion: { ubicacionTexto: "Patio de preservación", asignacion: { destinoTipo: "Patio", destinoDetalle: "Patio de preservación" } }
            }), {});
            return a.poolUbic === true && a.pool === false;
        })());
    t("Pool libre: en patio, liberada, sin bloqueos",
        (function () {
            const a = FC.activoDe(ficha({
                condicionVigente: { condicionNueva: "Liberada por calidad" },
                situacion: { ubicacionTexto: "Patio de preservación", asignacion: { destinoTipo: "Patio", destinoDetalle: "Patio de preservación" } },
                operativo: null
            }), {});
            return a.pool === true && a.bloqueosPool.length === 0 && a.poolUbic === true;
        })());

    /* ============== 5. Normalización de ubicación =================== */
    t("Ubicación: Patio/Preservación/Reconstrucción/Taller/Bodega/Estación/Mina",
        FC.normalizarUbicacion({ situacion: { ubicacionTexto: "PATIO PRESERVACION", asignacion: { destinoTipo: "Patio" } } }) === "Patio de preservación"
        && FC.normalizarUbicacion({ situacion: { ubicacionTexto: "Taller de reconstrucción", asignacion: { destinoDetalle: "RECONSTRUCCION" } } }) === "Taller de reconstrucción"
        && FC.normalizarUbicacion({ situacion: { asignacion: { destinoDetalle: "MTTO BOMBAS" } } }) === "Taller de bombas"
        && FC.normalizarUbicacion({ situacion: { asignacion: { destinoDetalle: "Bodega · MATERIALES" } } }) === "Bodega"
        && FC.normalizarUbicacion({ situacion: { ubicacionTexto: "TABACO · L1 · N1" } }) === "Mina");
    t("Sin ubicación ⇒ cadena vacía (no se inventa)",
        FC.normalizarUbicacion({ situacion: { ubicacionTexto: "" } }) === "");

    /* ============== 6. Accionamiento ================================ */
    t("Accionamiento normalizado",
        FC.normalizarAccionamiento("DIESEL") === "Diésel"
        && FC.normalizarAccionamiento("ELECTRICO") === "Eléctrica"
        && FC.normalizarAccionamiento("ELECTRICO INTEGRADO (ELECTROSUMERGIBLE)") === "Eléctrica"
        && FC.normalizarAccionamiento("SIN MOTOR IDENTIFICADO") === "Sin motor identificado"
        && FC.normalizarAccionamiento("") === "(sin clasificar)");

    /* ============== 7. Etapas de recuperación ======================= */
    const ev = (tipoEvento, condicionNueva) => ({ tipoEvento, condicionNueva, resultado: "Completado", fechaEfectiva: "2026-12-01T10:00:00Z" });
    t("Sin eventos y con retiro completado ⇒ etapa 1 (Diagnóstico)",
        FC.etapaDeCiclo([], [{ filtro: "Desmontajes", resultado: "Completado" }]) === 1);
    t("Sin eventos ni retiro ⇒ etapa 0 (Pendiente de retiro)",
        FC.etapaDeCiclo([], []) === 0);
    t("Recepción en taller ⇒ Diagnóstico",
        FC.etapaDeCiclo([ev("Recepción en taller", "Pendiente de diagnóstico")], []) === 1);
    t("Inicio de reparación ⇒ En reparación",
        FC.etapaDeCiclo([ev("Inicio de reparación", "En reparación")], []) === 2);
    t("Liberación de calidad ⇒ Pruebas y liberación",
        FC.etapaDeCiclo([ev("Liberación de calidad", "Liberada por calidad")], []) === 4);
    t("Entrega a preservación ⇒ Entregada",
        FC.etapaDeCiclo([ev("Entrega a preservación", "En preservación")], []) === 5);
    t("Evento cancelado no avanza la etapa",
        FC.etapaDeCiclo([{ tipoEvento: "Inicio de reparación", condicionNueva: "En reparación",
            resultado: "Cancelado", fechaEfectiva: "2026-12-01T10:00:00Z" }], []) === 0);
    t("Evento anulado no avanza la etapa",
        FC.etapaDeCiclo([{ tipoEvento: "Inicio de reparación", condicionNueva: "En reparación",
            resultado: "Completado", motivoAnulacion: "Corregido" }], []) === 0);
    t("Las 6 etapas tienen el nombre del prototipo",
        FC.ETAPAS.join("|") ===
        "Pendiente de retiro|Diagnóstico|En reparación|Pruebas y liberación|En traslado|Entregada");

    /* ============== 8. Casos de seguimiento ========================= */
    t("Un DOWN entra en seguimiento",
        FC.esCasoSeguimiento({ down: true }) === true);
    t("Un equipo con condición técnica registrada entra en seguimiento",
        FC.esCasoSeguimiento({ down: false, ficha: { condicionVigente: { condicionNueva: "En reparación" }, indicadores: {} } }) === true);
    t("Un equipo sano sin condición ni ciclos NO entra en seguimiento",
        FC.esCasoSeguimiento({ down: false, ficha: { condicionVigente: null, indicadores: { ciclosReparacion: 0 } } }) === false);
    t("El caso expone etapa, OT, ciclos y destino final",
        (function () {
            const a = FC.activoDe(ficha({
                condicionVigente: { condicionNueva: "En reparación", fechaEfectiva: "2026-12-20T10:00:00Z", responsable: "Zuleta, Dilson" },
                eventosCondicion: [
                    { tipoEvento: "Inicio de reparación", condicionNueva: "En reparación", resultado: "Completado", referenciaOt: "OT-77", fechaEfectiva: "2026-12-20T10:00:00Z" }
                ],
                indicadores: { ciclosReparacion: 1 }
            }), {});
            const c = FC.casoRecuperacion(a);
            return c.etapa === "En reparación" && c.ot === "OT-77"
                && c.ciclos === 1 && c.destinoFinal === "Patio de preservación"
                && c.responsable === "Zuleta, Dilson" && c.etapaIdx === 2;
        })());
    t("Sin eventos el caso lo declara (no inventa hitos)",
        (function () {
            const a = FC.activoDe(ficha({}), {});
            const c = FC.casoRecuperacion(a);
            return c.lacksEvents === true && c.ot === "";
        })());

    /* ============== 9. Etiqueta de modelo =========================== */
    t("Modelo «-» o vacío se muestra como (sin modelo)",
        FC.etiquetaModelo("-") === "(sin modelo)"
        && FC.etiquetaModelo("") === "(sin modelo)"
        && FC.etiquetaModelo("—") === "(sin modelo)"
        && FC.etiquetaModelo("XH200 E") === "XH200 E");

    console.log("");
    console.log("RESULTADO: " + pass + " PASS / " + fail + " FAIL");
    process.exit(fail ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
