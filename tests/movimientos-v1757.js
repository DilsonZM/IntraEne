/* ============================================================================
   PRUEBAS — Reportar movimiento v17.57 (situación, comandos, protector)
   ----------------------------------------------------------------------------
   Ejecuta con Node:  node tests/movimientos-v1757.js
   Usa DOBLES de la capa REST: NO escribe en SharePoint de producción.
   Prefijo PASS/FAIL por caso y resumen final.
   ============================================================================ */
"use strict";
const path = require("path");
const fs = require("fs");

const ROOT = path.join(__dirname, "..");
let pass = 0, fail = 0;
function t(nombre, cond, detalle) {
    if (cond) { pass++; console.log("PASS  " + nombre); }
    else { fail++; console.log("FAIL  " + nombre + (detalle ? "  → " + detalle : "")); }
}

/* ---------- Carga de los módulos en un entorno global ---------- */
globalThis.CONFIG = {
    sharePoint: {
        lists: {
            activos: "BomActivos",
            estaciones: "BomEstaciones",
            asignacionesBombas: "BomAsignacionesBombas",
            movimientosBombas: "BomMovimientosBombas",
            movimientosIntentos: "BomMovimientosIntentos",
            tajos: "BomTajos"
        }
    }
};
function load(rel) {
    const code = fs.readFileSync(path.join(ROOT, rel), "utf8");
    new Function("window", "globalThis", "module", code)(
        globalThis, globalThis, { exports: {} });
}
load("js/montaje-core.js");
load("js/montaje-repo.js");
load("js/situacion-equipo.js");

const SE = globalThis.SituacionEquipo;

/* ---------- Datos de prueba (dobles, coherentes con el esquema real) ------- */
const ACTIVOS = [
    { Id: 1, Title: "ESTA001", Bomba: "5000333", Estacion: "ESTA001", Ubicacion: "TABACO",
      Referencia: "NIVEL -180", ModeloBomba: "XH200 E", TipoMotor: "ELECTRICO", TieneEstacion: true },
    { Id: 2, Title: "ESTA002", Bomba: "5000329", Estacion: "ESTA002", Ubicacion: "TABACO",
      Referencia: "NIVEL -180", ModeloBomba: "XH200 E", TipoMotor: "ELECTRICO", TieneEstacion: true },
    { Id: 3, Title: "ESTA003", Bomba: "5000128", Estacion: "ESTA003", Ubicacion: "RECONSTRUCCION",
      Referencia: "5000128", ModeloBomba: "FLYGT 2250", TieneEstacion: false },
    { Id: 4, Title: "SIN-DATO-192", Bomba: null, Ubicacion: null, Referencia: null,
      TieneEstacion: false },
    { Id: 5, Title: "ESTA005", Bomba: "5000304", Estacion: "ESTA005", Ubicacion: "TALLER",
      Referencia: "MTTO BOMBAS", ModeloBomba: "HL260 E", TipoMotor: "ELECTRICO", TieneEstacion: true }
];
const ESTACIONES = [
    { Id: 12, Title: "ESTA001", Nombre: "Estación Tabaco B1", ClavePosicion: "POS-12",
      EstacionBombeo: "ESTA149", BombaInstalada: "5000333", Tajo: "TABACO",
      LineaId: "LIN-3-B1", Nivel: "-180 N", Estado: "operativo", TipoEstacion: "estacion" },
    { Id: 13, Title: "ESTA002", Nombre: "Estación Tabaco B2", ClavePosicion: "POS-13",
      EstacionBombeo: "ESTA145", BombaInstalada: "5000329", Tajo: "TABACO",
      LineaId: "LIN-2-B1", Nivel: "-180 N", Estado: "operativo", TipoEstacion: "estacion" },
    /* Fila legacy SIN ClavePosicion que identifica a 5000304 (caso real) */
    { Id: 14, Title: "5000304", Nombre: "Estación Tabaco B1 -180 N", ClavePosicion: null,
      EstacionBombeo: null, BombaInstalada: null, Equipo: "B1-5000304",
      Tajo: "TABACO", LineaId: "LIN-1-B1", Nivel: "-180 N", Estado: "down",
      TipoEstacion: "estacion" }
];
const ASIGNACIONES = [
    { Id: 1, Bomba: "5000333", PosicionClave: "POS-12", EstacionBombeo: "ESTA149",
      CondicionActual: "Operativa", DestinoTipo: null, DestinoDetalle: null,
      MovimientoVigenteId: "MOV-1", Version: null },
    { Id: 2, Bomba: "5000329", PosicionClave: "POS-13", EstacionBombeo: "ESTA145",
      CondicionActual: "Operativa", DestinoTipo: null, DestinoDetalle: null,
      MovimientoVigenteId: "MOV-2", Version: null }
];
const MOVIMIENTOS = [];

function datos(extra) {
    return Object.assign({
        activos: SE.leerTodo ? ACTIVOS.map(SE.normalizarActivo) : ACTIVOS,
        estaciones: ESTACIONES.map(SE.normalizarEstacion),
        asignaciones: ASIGNACIONES.map(SE.normalizarAsignacion),
        movimientos: MOVIMIENTOS.slice(),
        lecturaCompleta: true
    }, extra || {});
}

/* ---------- 1. Clasificación de situaciones ------------------------------- */
const D = datos();
const r333 = SE.clasificar("5000333", D);
t("5000333 se clasifica como montada en POS-12",
    r333.situacion === "montada" && r333.hayMontaje && r333.posicion.clavePosicion === "POS-12");

const r128 = SE.clasificar("5000128", D);
t("5000128 (TieneEstacion=false) usa el código de Referencia",
    r128.maestro && r128.maestro.codigo === "5000128");

const r192 = SE.clasificar("SIN-DATO-192", D);
t("SIN-DATO-192 queda libre_sin_ubicacion (ausencia comprobada)",
    r192.situacion === "libre_sin_ubicacion");

const r304 = SE.clasificar("5000304", D);
t("5000304 detecta conflicto FILA_LEGACY_SIN_CLAVE",
    r304.situacion === "conflicto" && r304.conflicto.codigo === "FILA_LEGACY_SIN_CLAVE",
    JSON.stringify(r304.conflicto));

t("Lectura incompleta ⇒ situación fallo (nunca asignación inicial)",
    SE.clasificar("SIN-DATO-192", datos({ lecturaCompleta: false })).situacion === "fallo");

/* Dos posiciones reclaman la misma bomba */
const D2 = datos();
D2.estaciones.push({ id: 99, titulo: "X", nombre: "Duplicada", clavePosicion: "POS-99",
    estacionBombeo: "E", bombaInstalada: "5000333", equipo: "", tajo: "TABACO",
    lineaId: "L9", nivel: "0", estado: "operativo", tipoEstacion: "estacion", reservaOperacion: "" });
t("Bomba instalada en dos posiciones ⇒ conflicto DOS_POSICIONES",
    SE.clasificar("5000333", D2).conflicto.codigo === "DOS_POSICIONES",
    JSON.stringify(SE.clasificar("5000333", D2).conflicto));

/* Asignación apunta a posición ocupada por otra */
const D3 = datos();
D3.asignaciones = D3.asignaciones.map(a => a.bomba === "5000333"
    ? Object.assign({}, a, { posicionClave: "POS-13" }) : a);
t("Asignación en posición ocupada por otra ⇒ ASIGNACION_NO_COINCIDE",
    SE.clasificar("5000333", D3).conflicto.codigo === "ASIGNACION_NO_COINCIDE",
    JSON.stringify(SE.clasificar("5000333", D3).conflicto));

/* Operación pendiente */
const D4 = datos({ movimientos: [{ Title: "MOVUI-PEND", BombaInstalada: "",
    BombaRetirada: "5000128", Resultado: "Pendiente" }] });
t("Operación Pendiente ⇒ se reporta y bloquea",
    !!SE.clasificar("5000128", D4).pendiente);

/* ---------- 2. Acciones permitidas por situación --------------------------- */
load("js/movimiento-comandos.js");
const MC = globalThis.MovimientoComandos;
const acc = (sit) => MC.accionesDe(sit).map(a => a.id).join(",");

t("Montada ⇒ defitment, reemplazo, traslado_estaciones",
    acc(r333) === "defitment,reemplazo,traslado_estaciones", acc(r333));
t("Libre con ubicación ⇒ fitment, movimiento_fisico, repuesto",
    acc(r128) === "fitment,movimiento_fisico,repuesto", acc(r128));
t("Libre sin ubicación ⇒ fitment, movimiento_fisico, asignacion_inicial",
    acc(r192) === "fitment,movimiento_fisico,asignacion_inicial", acc(r192));
t("Conflicto ⇒ ninguna acción", acc(r304) === "", acc(r304));
t("Lectura incompleta ⇒ ninguna acción", acc({ lecturaCompleta: false }) === "");

/* ---------- 3. Validación de destinos ------------------------------------ */
t("Destino vacío se rechaza", !MC.validarDestino("estacion", {}).ok);
t("Destino de taller con detalle se acepta",
    MC.validarDestino("taller-bombas", { detalle: "MTTO BOMBAS" }).ok);
t("Bodega exige detalle", !MC.validarDestino("bodega", {}).ok);
t("Mina exige tajo y referencia",
    !MC.validarDestino("mina", { tajo: "TABACO" }).ok &&
    MC.validarDestino("mina", { tajo: "TABACO", referencia: "LAGUNA NORTE" }).ok);

/* ---------- 4. Clave de idempotencia ------------------------------------ */
const k1 = MC.claveDe({ operacion: "defitment", bomba: "5000333",
    destinoCategoria: "patio", destinoDetalle: "PATIO K5", usuario: "A",
    fechaEfectiva: "2026-12-28T19:00:00.000Z" });
const k2 = MC.claveDe({ operacion: "defitment", bomba: "5000333",
    destinoCategoria: "patio", destinoDetalle: "PATIO K5", usuario: "A",
    fechaEfectiva: "2026-12-28T19:05:00.000Z" });
const k3 = MC.claveDe({ operacion: "defitment", bomba: "5000333",
    destinoCategoria: "patio", destinoDetalle: "PATIO PRESERVACION", usuario: "A",
    fechaEfectiva: "2026-12-28T19:00:00.000Z" });
t("Misma intención en minutos distintos ⇒ misma clave", k1 === k2, k1 + " vs " + k2);
t("Destino distinto ⇒ clave distinta", k1 !== k3);

/* ---------- 5. Efectos declarados --------------------------------------- */
t("Defitment declara que libera la posición",
    MC.efectosDe({ operacion: "defitment" }).join(" ").indexOf("libera") !== -1);
t("Movimiento físico declara que NO toca ocupación",
    MC.efectosDe({ operacion: "movimiento_fisico" }).join(" ").indexOf("No toca") !== -1);

/* ---------- 6. Confirmar sin permiso ----------------------------------- */
/* ---------- 7. CAUSA RAÍZ: ciclo de vida de BomMovimientosBombas --------
   v17.58: `guardarMovimiento` debe cerrar el histórico (Resultado =
   Completado) tras verificar la relectura. Se prueba el ciclo completo con
   dobles de SPApi.                                                        */
function crearApiDoble(o) {
    o = o || {};
    const L = o.lista || {};
    return {
        _llamadas: [],
        _mov: o.mov || [],
        _asig: o.asig || [],
        _est: o.est || [],
        getListItemsResiliente(nombre, columnas) {
            if (nombre === "BomMovimientosBombas") return Promise.resolve(this._mov.slice());
            if (nombre === "BomAsignacionesBombas") return Promise.resolve(this._asig.slice());
            if (nombre === "BomEstaciones") return Promise.resolve(this._est.slice());
            return Promise.resolve([]);
        },
        crearItemBombeo(lista, datos) {
            this._llamadas.push(["POST", lista, datos]);
            if (o.fallaCrear === lista) return Promise.reject(new Error("fallo al crear " + lista));
            const n = (o.secuencia = (o.secuencia || 0) + 1);
            const item = Object.assign({ Id: 100 + n }, datos);
            if (lista === "BomMovimientosBombas") this._mov.push(item);
            else if (lista === "BomAsignacionesBombas") this._asig.push(item);
            else if (lista === "BomEstaciones") this._est.push(item);
            return Promise.resolve({ Id: 100 + n, Title: datos.Title });
        },
        actualizarItemBombeo(lista, id, datos, etag) {
            this._llamadas.push(["MERGE", lista, id, datos]);
            if (o.fallaActualizar === lista) return Promise.reject(new Error("fallo al actualizar " + lista));
            if (lista === "BomMovimientosBombas") {
                const m = this._mov.filter(x => x.Id === id)[0];
                if (m) Object.assign(m, datos);
                return Promise.resolve({ Id: id });
            }
            if (lista === "BomAsignacionesBombas") {
                const a = this._asig.filter(x => x.Id === id)[0];
                if (a) Object.assign(a, datos);
                return Promise.resolve({ Id: id });
            }
            return Promise.resolve({ Id: id });
        }
    };
}

(async () => {
    const r1 = await MC.confirmar({ operacion: "defitment", bomba: "5000333" },
        { disponible: true, puedeGestionarMontajeYDesmontaje: false, escrituraGlobal: true });
    t("Sin permiso ⇒ rechazo, no escribe",
        r1.ok === false && /permiso/i.test(r1.error || ""), JSON.stringify(r1));

    const r2 = await MC.confirmar({ operacion: "defitment", bomba: "5000333" },
        { disponible: true, puedeGestionarMontajeYDesmontaje: true, soloVista: true });
    t("SoloVista ⇒ rechazo", r2.ok === false);

    const r3 = await MC.confirmar({ operacion: "defitment", bomba: "5000333" },
        { disponible: true, puedeGestionarMontajeYDesmontaje: true, escrituraGlobal: false });
    t("Escritura global desactivada ⇒ rechazo", r3.ok === false);

    /* ---- Ciclo de vida del movimiento (ubicacion-fisica) ---- */
    const apiBase = globalThis.SPApi;
    function cargarUbicacion() {
        globalThis.SPApi = crearApiDoble({ est: ESTACIONES });
        /* recarga limpia del módulo */
        delete globalThis.UbicacionFisica;
        load("js/ubicacion-fisica.js");
        return globalThis.UbicacionFisica;
    }
    const U = cargarUbicacion();
    const entrada = {
        bomba: "5000128",
        ubicacion: { categoriaId: "taller-bombas", detalle: "MTTO BOMBAS", texto: "MTTO BOMBAS" },
        fechaHora: "2026-12-28T17:00:00.000Z",
        usuario: "Prueba",
        observaciones: "x",
        claveIdempotencia: "TEST-CICLO-1"
    };
    const res = await U.guardarMovimiento(entrada);
    const movCreado = globalThis.SPApi._mov[0];
    t("Movimiento CONFIRMADO: se cierra en Completado",
        res.ok === true && movCreado && movCreado.Resultado === "Completado",
        JSON.stringify({ ok: res.ok, res: movCreado && movCreado.Resultado }));

    /* Fallo DESPUÉS de crear la cabecera (al escribir la asignación).
       La asignación no existe todavía ⇒ se crea con POST: fallaCrear. */
    const U2 = (function () { globalThis.SPApi = crearApiDoble({
        est: ESTACIONES, fallaCrear: "BomAsignacionesBombas" });
        delete globalThis.UbicacionFisica; load("js/ubicacion-fisica.js");
        return globalThis.UbicacionFisica; })();
    const res2 = await U2.guardarMovimiento(Object.assign({}, entrada, {
        claveIdempotencia: "TEST-CICLO-2" }));
    t("Fallo al escribir la asignación ⇒ no informa éxito",
        res2.ok === false && res2.pendienteVerificacion === true, JSON.stringify(res2));

    /* Fallo al marcar Completado */
    const U3 = (function () { globalThis.SPApi = crearApiDoble({
        est: ESTACIONES, fallaActualizar: "BomMovimientosBombas" });
        delete globalThis.UbicacionFisica; load("js/ubicacion-fisica.js");
        return globalThis.UbicacionFisica; })();
    const res3 = await U3.guardarMovimiento(Object.assign({}, entrada, {
        claveIdempotencia: "TEST-CICLO-3" }));
    t("Fallo al marcar Completado ⇒ no informa éxito",
        res3.ok === false && res3.codigo === "HISTORICO_SIN_CERRAR", JSON.stringify(res3));

    /* Protección Fase A: bomba montada NO se traslada */
    const U4 = (function () { globalThis.SPApi = crearApiDoble({
        est: ESTACIONES }); delete globalThis.UbicacionFisica;
        load("js/ubicacion-fisica.js"); return globalThis.UbicacionFisica; })();
    const res4 = await U4.guardarMovimiento({
        bomba: "5000333",
        ubicacion: { categoriaId: "patio", detalle: "PATIO K5", texto: "PATIO K5" },
        fechaHora: "2026-12-28T17:00:00.000Z", usuario: "Prueba",
        claveIdempotencia: "TEST-CICLO-4"
    });
    t("Bomba montada ⇒ bloquea el traslado directo con BOMBA_MONTADA",
        res4.ok === false && res4.codigo === "BOMBA_MONTADA", JSON.stringify(res4));
    t("El rechazo trae el desmontaje precargado",
        !!(res4.montaje && res4.montaje.clavePosicion === "POS-12"));

    /* ---- Conciliación ---- */
    load("js/conciliacion-movimientos.js");
    const CC = globalThis.ConciliacionMovimientos;
    const movs = [
        { Id: 1, Title: "MOV-OK", BombaInstalada: "5000294", Resultado: "Completado",
          FechaRegistro: "2026-12-01T10:00:00Z" },
        { Id: 6, Title: "MOVUI-20261228161700-5000328", BombaInstalada: "5000328",
          TipoOperacion: "Traslado", DestinoTipo: "Taller", DestinoDetalle: "MTTO BOMBAS",
          Resultado: "Pendiente", FechaEfectiva: "2026-12-28T16:17:00Z",
          FechaRegistro: "2026-12-28T16:25:06Z", UsuarioResponsable: "Zuleta" }
    ];
    const asigs = [{ Id: 34, Bomba: "5000328", PosicionClave: "", DestinoTipo: "Taller",
        DestinoDetalle: "MTTO BOMBAS", MovimientoVigenteId: "MOVUI-20261228161700-5000328" }];
    const diagnostico = CC.diagnosticar(movs[1], { movimientos: movs, asignaciones: asigs, estaciones: [] });
    t("5000328 se diagnostica como pendiente_asignacion_aplicada",
        diagnostico.diagnostico === "pendiente_asignacion_aplicada", diagnostico.diagnostico);
    t("La acción recomendada es completar_historico",
        diagnostico.recomendada === "completar_historico", diagnostico.recomendada);

    /* Movimiento pendiente heredado bloquea nuevas operaciones */
    const r328 = SE.clasificar("5000328", datos({
        activos: ACTIVOS.map(SE.normalizarActivo).concat([
            SE.normalizarActivo({ Id: 9, Title: "ESTA009", Bomba: "5000328",
                TieneEstacion: true, Ubicacion: "ANNEX", Referencia: "LAGUNA CRS" })]),
        asignaciones: ASIGNACIONES.map(SE.normalizarAsignacion).concat([
            SE.normalizarAsignacion({ Id: 34, Bomba: "5000328", DestinoTipo: "Taller",
                DestinoDetalle: "MTTO BOMBAS", MovimientoVigenteId: "MOVUI-1" })]),
        movimientos: [{ Title: "MOVUI-1", BombaInstalada: "5000328", Resultado: "Pendiente" }]
    }));
    t("Pendiente heredado ⇒ ninguna acción (no se permite otro movimiento)",
        MC.accionesDe(r328).length === 0 && !!r328.pendiente,
        r328.situacion + " / " + JSON.stringify(r328.pendiente));

    t("Cancelado NO bloquea como pendiente",
        SE.clasificar("5000128", datos({ movimientos: [
            { Title: "MOVUI-2", BombaInstalada: "5000128", Resultado: "Cancelado" }]
        })).pendiente === null);

    console.log("");
    console.log("RESULTADO: " + pass + " PASS / " + fail + " FAIL");
    process.exit(fail ? 1 : 0);
})();
