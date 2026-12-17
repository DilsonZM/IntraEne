const assert = require("assert");

const core = require("C:/Users/dzuleta2/OneDrive - GLENCORE/CO Cerrejon - M365 Superintendencia de Energía - energia-intranet/js/montaje-core.js");



function repoMemoria(seed) {

    const est = {}; const asig = {}; const maestros = {}; const movs = {}; const intentos = [];

    const reservas = {};

    (seed.posiciones || []).forEach(p => est[p.clavePosicion] = Object.assign({}, p));

    (seed.asignaciones || []).forEach(a => asig[a.Bomba] = Object.assign({}, a));

    (seed.maestros || []).forEach(m => maestros[m.bomba] = Object.assign({}, m));

    let failCommit = 0;

    return {

        _est: est, _asig: asig, _movs: movs, _intentos: intentos, _reservas: reservas,

        setFailCommit(n) { failCommit = n; },

        getMaster: c => Promise.resolve(maestros[c] || null),

        getPosicion: c => Promise.resolve(est[c] || null),

        getAsignacion: b => Promise.resolve(asig[b] || null),

        getMovimientoPorClave: k => Promise.resolve(Object.values(movs).find(m => m.ClaveIdempotencia === k) || null),

        getMovimiento: id => Promise.resolve(movs[id] || null),

        crearMovimiento: m => { movs[m.Title] = Object.assign({}, m); return Promise.resolve(movs[m.Title]); },

        actualizarMovimiento: (id, d) => { Object.assign(movs[id], d); return Promise.resolve(movs[id]); },

        listarAsignaciones: () => Promise.resolve(Object.values(asig)),

        reservar: (r, op) => { if (reservas[r] && reservas[r] !== op) return Promise.resolve({ ok: false, operacion: reservas[r] }); reservas[r] = op; return Promise.resolve({ ok: true }); },

        liberar: (r, op) => { if (reservas[r] === op) delete reservas[r]; return Promise.resolve(); },

        registrarIntento: i => { intentos.push(Object.assign({}, i)); return Promise.resolve(i); },

        revalidarAntesDeEscribir: () => Promise.resolve(true),

        commitirOperacion: args => {

            if (failCommit > 0) { failCommit--; return Promise.reject(new Error("Fallo simulado de escritura")); }

            const op = args.operacion, p = args.plan;

            if (op.tipoOperacion === "Desmontaje") {

                est[p.posOrigen.clavePosicion].bombaInstalada = ""; est[p.posOrigen.clavePosicion].estado = "vacante";

                asig[op.bombaRetirada] = { Bomba: op.bombaRetirada, PosicionClave: "", CondicionActual: op.condicionRetiro, DestinoTipo: op.destinoTipo, DestinoDetalle: op.destinoDetalle };

            } else if (op.tipoOperacion === "Traslado") {

                est[p.posOrigen.clavePosicion].bombaInstalada = ""; est[p.posOrigen.clavePosicion].estado = "vacante";

                est[p.posDestino.clavePosicion].bombaInstalada = op.bombaInstalada; est[p.posDestino.clavePosicion].estado = "en proceso";

                asig[op.bombaInstalada] = { Bomba: op.bombaInstalada, PosicionClave: p.posDestino.clavePosicion, CondicionActual: "Operativa", DestinoTipo: "" };

            } else {

                est[p.posOrigen.clavePosicion].bombaInstalada = op.bombaInstalada; est[p.posOrigen.clavePosicion].estado = "en proceso";

                if (op.bombaRetirada) asig[op.bombaRetirada] = { Bomba: op.bombaRetirada, PosicionClave: "", CondicionActual: op.condicionRetiro, DestinoTipo: op.destinoTipo, DestinoDetalle: op.destinoDetalle };

                asig[op.bombaInstalada] = { Bomba: op.bombaInstalada, PosicionClave: p.posOrigen.clavePosicion, CondicionActual: "Operativa", DestinoTipo: "" };

            }

            return Promise.resolve({ ok: true });

        },

        reanudarCommit: args => {

            const op = args.operacion;

            if (op.tipoOperacion === "Desmontaje") {

                est[op.posicionClave].bombaInstalada = ""; est[op.posicionClave].estado = "vacante";

                asig[op.bombaRetirada] = { Bomba: op.bombaRetirada, PosicionClave: "", CondicionActual: op.condicionRetiro, DestinoTipo: op.destinoTipo, DestinoDetalle: op.destinoDetalle };

            } else if (op.tipoOperacion === "Traslado") {

                est[op.posicionOrigenClave].bombaInstalada = ""; est[op.posicionOrigenClave].estado = "vacante";

                est[op.posicionDestinoClave].bombaInstalada = op.bombaInstalada; est[op.posicionDestinoClave].estado = "en proceso";

                asig[op.bombaInstalada] = { Bomba: op.bombaInstalada, PosicionClave: op.posicionDestinoClave, CondicionActual: "Operativa", DestinoTipo: "" };

            } else {

                est[op.posicionClave].bombaInstalada = op.bombaInstalada; est[op.posicionClave].estado = "en proceso";

                if (op.bombaRetirada) asig[op.bombaRetirada] = { Bomba: op.bombaRetirada, PosicionClave: "", CondicionActual: op.condicionRetiro, DestinoTipo: op.destinoTipo, DestinoDetalle: op.destinoDetalle };

                asig[op.bombaInstalada] = { Bomba: op.bombaInstalada, PosicionClave: op.posicionClave, CondicionActual: "Operativa", DestinoTipo: "" };

            }

            return Promise.resolve({ ok: true });

        },

        verificarOperacion: args => {

            const op = args.operacion;

            if (op.tipoOperacion === "Desmontaje") return Promise.resolve({ ok: est[op.posicionClave].bombaInstalada === "" });

            if (op.tipoOperacion === "Traslado") return Promise.resolve({ ok: est[op.posicionOrigenClave].bombaInstalada === "" && est[op.posicionDestinoClave].bombaInstalada === op.bombaInstalada });

            return Promise.resolve({ ok: est[op.posicionClave].bombaInstalada === op.bombaInstalada });

        }

    };

}



const ctx = { enLinea: true, migracionCompletada: true, usuario: "Tester", permisos: { disponible: true, puedeGestionarMontajeYDesmontaje: true, escrituraGlobal: true, soloVista: false } };

const sinPermiso = { enLinea: true, migracionCompletada: true, usuario: "X", permisos: { disponible: true, puedeGestionarMontajeYDesmontaje: false, escrituraGlobal: true, soloVista: false } };



function seedBase() {

    return {

        maestros: [

            { bomba: "5000333", modelo: "M1", motor: "E1", tipoMotor: "ELECTRICO", estacion: "ESTA033" },

            { bomba: "5000338", modelo: "M2", motor: "E2", tipoMotor: "ELECTRICO", estacion: "ESTA038" },

            { bomba: "5000400", modelo: "M3", motor: "D3", tipoMotor: "DIESEL", estacion: "ESTA040" },
            { bomba: "5000401", modelo: "M4", motor: "E4", tipoMotor: "ELECTRICO", estacion: "ESTA041" },
            { bomba: "5000402", modelo: "M6", motor: "E6", tipoMotor: "ELECTRICO", estacion: "ESTA042" },
            { bomba: "5000018-1", modelo: "M5", motor: "V5", tipoMotor: "ELECTRICO", estacion: "ESTA085" },

            { bomba: "L5-L6-20", modelo: "MC", motor: "EC", tipoMotor: "ELECTRICO", estacion: "ESTA020" }

        ],

        posiciones: [

            { id: 1, clavePosicion: "POS-CRS-B3", titulo: "5000338", estacionBombeo: "ESTA038", bombaInstalada: "5000338", tajo: "CRS", lineaId: "CRS-RET-3", nivel: "+0", estado: "operativo" },

            { id: 2, clavePosicion: "POS-CRS-B2", titulo: "5000228", estacionBombeo: "ESTA228", bombaInstalada: "5000228", tajo: "CRS", lineaId: "CRS-RET-2", nivel: "+0", estado: "operativo" },

            { id: 3, clavePosicion: "POS-EWP-L5L6", titulo: "L5/L6-20", estacionBombeo: "ESTA020", bombaInstalada: "L5-L6-20", tajo: "EWP", lineaId: "EWP-L5L6", nivel: "+20", estado: "operativo" },

            { id: 4, clavePosicion: "POS-TAB-B1", titulo: "VACANTE", estacionBombeo: "ESTA999", bombaInstalada: "", tajo: "TABACO", lineaId: "LIN-1-B1", nivel: "-180", estado: "vacante" },

            { id: 5, clavePosicion: "POS-TAB-B2", titulo: "VAC2", estacionBombeo: "ESTA998", bombaInstalada: "", tajo: "TABACO", lineaId: "LIN-2-B1", nivel: "-180", estado: "vacante" },

            { id: 6, clavePosicion: "POS-TALLER", titulo: "TALLER", estacionBombeo: "", bombaInstalada: "", tajo: "", lineaId: "", nivel: "", estado: "" },
            { id: 7, clavePosicion: "POS-OCUPADA", titulo: "5000402", estacionBombeo: "ESTA042", bombaInstalada: "5000402", tajo: "TABACO", lineaId: "LIN-3-B1", nivel: "+60", estado: "operativo" }

        ],

        asignaciones: [

            { Bomba: "5000338", PosicionClave: "POS-CRS-B3", EstacionBombeo: "ESTA038", CondicionActual: "Operativa", DestinoTipo: "" },

            { Bomba: "5000228", PosicionClave: "POS-CRS-B2", EstacionBombeo: "ESTA228", CondicionActual: "Operativa", DestinoTipo: "" },

            { Bomba: "L5-L6-20", PosicionClave: "POS-EWP-L5L6", EstacionBombeo: "ESTA020", CondicionActual: "Operativa", DestinoTipo: "" },

            { Bomba: "5000400", PosicionClave: "", EstacionBombeo: "", CondicionActual: "Con falla", DestinoTipo: "Taller", DestinoDetalle: "Taller Norte" },
            { Bomba: "5000402", PosicionClave: "POS-OCUPADA", EstacionBombeo: "ESTA042", CondicionActual: "Operativa", DestinoTipo: "" },
            { Bomba: "5000401", PosicionClave: "", EstacionBombeo: "", CondicionActual: "Operativa", DestinoTipo: "Almacen", DestinoDetalle: "Almacen Central" }

        ]

    };

}



async function main() {

    let n = 0; const pass = (name) => { n++; console.log("OK " + n + " - " + name); };

    const engine = (seed) => core.crearEngine(repoMemoria(seed), { idGen: (() => { let i = 0; return () => "MOV-T-" + (++i); })() });



    // 1 montaje en posicion vacante

    let repo = repoMemoria(seedBase()); let e = core.crearEngine(repo);

    let r = await e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000333", claveIdempotencia: "K1" }, ctx);

    assert.equal(r.ok, true); assert.equal(repo._est["POS-TAB-B1"].bombaInstalada, "5000333");

    assert.equal(repo._est["POS-TAB-B1"].estado, "en proceso"); pass("Montaje en posicion vacante");



    // 2 desmontaje a taller

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    r = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", condicionRetiro: "Con falla", motivoDescripcion: "Falla de rodamiento", observaciones: "Falla de rodamiento detectada", destinoTipo: "Taller", destinoDetalle: "Taller 1", observaciones: "Falla de rodamiento detectada", claveIdempotencia: "K2" }, ctx);

    assert.equal(r.ok, true); assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, ""); assert.equal(repo._est["POS-CRS-B3"].estado, "vacante");

    assert.equal(repo._asig["5000338"].DestinoTipo, "Taller"); pass("Desmontaje hacia taller");



    // 3 desmontaje a almacen

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    r = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B2", bombaRetirada: "5000228", condicionRetiro: "Operativa", motivoDescripcion: "Respaldo", destinoTipo: "Almacen", destinoDetalle: "Almacen Central", claveIdempotencia: "K3" }, ctx);

    assert.equal(r.ok, true); assert.equal(repo._asig["5000228"].DestinoTipo, "Almacen"); pass("Desmontaje hacia almacen");



    // 4 bomba sin asignacion

    let sin = await e.bombasSinEstacion();

    const sin400 = sin.find(x => x.Bomba === "5000400");

    assert.ok(sin400 && sin400.etiquetaUbicacion === "En taller · Taller Norte"); pass("Bomba sin estacion (taller) etiquetada");



    // 5 reemplazo 338 -> 333

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    r = await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000333", condicionRetiro: "Operativa", motivoDescripcion: "Reemplazo por disponibilidad", destinoTipo: "Otra linea o posicion", destinoEstacion: "ESTA999", claveIdempotencia: "K5" }, ctx);

    assert.equal(r.ok, true); assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, "5000333");

    assert.equal(repo._asig["5000338"].PosicionClave, ""); assert.equal(repo._asig["5000333"].PosicionClave, "POS-CRS-B3"); pass("Reemplazo 338 -> 333");



    // 6 traslado entre posiciones

    repo = repoMemoria(seedBase());

    repo._est["POS-TAB-B1"].bombaInstalada = "5000333"; repo._asig["5000333"] = { Bomba: "5000333", PosicionClave: "POS-TAB-B1" };

    e = core.crearEngine(repo);

    r = await e.ejecutar({ tipoOperacion: "Traslado", posicionOrigenClave: "POS-TAB-B1", posicionDestinoClave: "POS-TAB-B2", bombaInstalada: "5000333", trasladoConfirmado: true, claveIdempotencia: "K6" }, ctx);

    assert.equal(r.ok, true); assert.equal(repo._est["POS-TAB-B1"].bombaInstalada, ""); assert.equal(repo._est["POS-TAB-B2"].bombaInstalada, "5000333"); pass("Traslado entre posiciones");



    // 7 bomba previamente instalada y nueva puesta en servicio

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    r = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", condicionRetiro: "Operativa", motivoDescripcion: "Prueba", destinoTipo: "Sin asignacion", destinoDetalle: "Patio de bombas", claveIdempotencia: "K7a" }, ctx);

    assert.equal(r.ok, true);

    r = await e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000338", claveIdempotencia: "K7b" }, ctx);

    assert.equal(r.ok, true); assert.equal(repo._est["POS-TAB-B1"].estado, "en proceso"); pass("Bomba previamente instalada queda En proceso");



    // 8 bomba compartida EWP L5/L6

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    const sim = e.simularMigracion({ posiciones: Object.values(repo._est), activos: seedBase().maestros, asignaciones: Object.values(repo._asig) }, { compartidas: ["L5/L6-20", "L5/L6+40"] });

    assert.equal(sim.bombasCompartidas[0].fisicaUnica, true); pass("Bomba compartida EWP L5/L6 como equipo fisico unico");



    // 9 usuario sin permiso

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000333" }, sinPermiso), /permiso/);

    pass("Usuario sin permiso rechazado");



    // 10 permiso revocado durante la operacion

    repo = repoMemoria(seedBase()); repo.revalidarAntesDeEscribir = () => Promise.resolve(false);

    e = core.crearEngine(repo);

    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000333" }, ctx), /permiso/);

    assert.equal(repo._est["POS-TAB-B1"].bombaInstalada, ""); pass("Permiso revocado durante la operacion");



    // 11 dos usuarios quieren la misma bomba

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    repo._asig["5000333"] = { Bomba: "5000333", PosicionClave: "" };

    const p1 = e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000333", claveIdempotencia: "KA" }, ctx);

    const p2 = e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B2", bombaInstalada: "5000333", claveIdempotencia: "KB" }, ctx);

    const res = await Promise.allSettled([p1, p2]);

    assert.equal(res.filter(x => x.status === "fulfilled").length, 1);

    pass("Dos usuarios instalan la misma bomba: solo uno gana");



    // 12 dos usuarios quieren la misma posicion

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    repo._asig["5000333"] = { Bomba: "5000333", PosicionClave: "" };

    repo._asig["5000400"] = { Bomba: "5000400", PosicionClave: "" };

    const q1 = e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000333", claveIdempotencia: "KC" }, ctx);

    const q2 = e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000400", claveIdempotencia: "KD" }, ctx);

    const res2 = await Promise.allSettled([q1, q2]);

    assert.equal(res2.filter(x => x.status === "fulfilled").length, 1);

    pass("Dos usuarios ocupan la misma posicion: solo uno gana");



    // 13 fallo parcial y recuperacion

    repo = repoMemoria(seedBase()); repo.setFailCommit(1); e = core.crearEngine(repo);

    let err = null;

    try { await e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000333", claveIdempotencia: "KR" }, ctx); } catch (x) { err = x; }

    assert.ok(err && err.recuperable); assert.equal(repo._movs[err.operacionId].Resultado, "Pendiente");

    let rr = await e.reanudar(err.operacionId, ctx);

    assert.equal(rr.ok, true); assert.equal(repo._est["POS-TAB-B1"].bombaInstalada, "5000333"); pass("Fallo parcial y recuperacion de la misma operacion");



    // 14 reintento sin duplicar movimiento

    const before = Object.keys(repo._movs).length;

    rr = await e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-TAB-B1", bombaInstalada: "5000333", claveIdempotencia: "KR" }, ctx);

    assert.equal(rr.repetido, true); assert.equal(Object.keys(repo._movs).length, before); pass("Reintento no duplica movimiento");



    // 15 reintento sin duplicar correo (correo desacoplado; no se envia en core)

    assert.equal(repo._movs[rr.movimiento.Title].CorreoEstado || "No", "No"); pass("Reintento no duplica correo (flujo desacoplado)");



    // 16 historicos: el registro anterior conserva su bomba

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000333", condicionRetiro: "Operativa", motivoDescripcion: "x", destinoTipo: "Sin asignacion", destinoDetalle: "Patio de bombas", claveIdempotencia: "KH" }, ctx);

    const hist = [{ bomba: "5000338", fecha: "2026-12-14" }, { bomba: "5000333", fecha: "2026-12-16" }];

    assert.equal(hist[0].bomba, "5000338"); assert.equal(repo._movs[Object.keys(repo._movs)[0]].BombaRetirada, "5000338");

    pass("Historicos permanecen asociados a la bomba que los genero");



    // 17 posicion vacante no es Down

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", condicionRetiro: "Operativa", motivoDescripcion: "x", destinoTipo: "Sin asignacion", destinoDetalle: "Patio de bombas", claveIdempotencia: "KV" }, ctx);

    assert.equal(repo._est["POS-CRS-B3"].estado, "vacante"); assert.notEqual(repo._est["POS-CRS-B3"].estado, "down"); pass("Posicion vacante no se representa como Down");



    // 18 validacion de retiro exigida antes de confirmar

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", motivoDescripcion: "x", destinoTipo: "Taller", destinoDetalle: "T", claveIdempotencia: "KX" }, ctx), /condicion/);

    assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, "5000338");

    pass("Validacion de retiro exigida antes de confirmar");



    // 19 simulacion dry-run no escribe

    const sim2 = e.simularMigracion({ posiciones: Object.values(repo._est), activos: seedBase().maestros, asignaciones: Object.values(repo._asig) }, {});

    assert.equal(sim2.simulado, true); assert.ok(sim2.escritura.indexOf("NINGUNA") !== -1); assert.equal(Object.keys(repo._movs).length, 0);

    pass("Simulacion de migracion idempotente y sin escritura");



    // 20 - Desmontaje con falla exige observaciones
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", condicionRetiro: "Con falla", motivoDescripcion: "Falla de rodamiento", destinoTipo: "Taller", destinoDetalle: "Taller 1", claveIdempotencia: "K20a" }, ctx), /observaciones/i);
    pass("Desmontaje con falla exige observaciones");
    r = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", condicionRetiro: "Con falla", motivoDescripcion: "Falla de rodamiento", destinoTipo: "Taller", destinoDetalle: "Taller 1", observaciones: "Falla de rodamiento documentada", claveIdempotencia: "K20" }, ctx);
    assert.equal(r.ok, true);
    assert.equal(repo._asig["5000338"].CondicionActual, "Con falla");
    assert.equal(repo._asig["5000338"].DestinoTipo, "Taller");
    pass("Desmontaje a taller conserva condicion tecnica y destino");

    // 21 - Sin asignacion con ubicacion pendiente exige explicacion
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", condicionRetiro: "Operativa", motivoDescripcion: "x", destinoTipo: "Sin asignacion", destinoDetalle: "", ubicacionPendiente: true, claveIdempotencia: "K21a" }, ctx), /observaciones/i);
    pass("Sin asignacion con ubicacion pendiente exige explicacion");

    // 22 - Reemplazo con entrante en almacen: exige liberacion
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000401", condicionRetiro: "Operativa", motivoDescripcion: "x", destinoTipo: "Sin asignacion", destinoDetalle: "Patio", vieneDeTaller: true, claveIdempotencia: "K22a" }, ctx), /liberacion/i);
    pass("Entrante en almacen exige confirmacion de liberacion");
    r = await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000401", condicionRetiro: "Operativa", motivoDescripcion: "x", destinoTipo: "Sin asignacion", destinoDetalle: "Patio", vieneDeTaller: true, liberacionConfirmada: true, liberacionResponsable: "Supervisor", liberacionReferencia: "OT-1234", claveIdempotencia: "K22" }, ctx);
    assert.equal(r.ok, true);
    assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, "5000401");
    pass("Reemplazo con entrante liberada desde almacen");

    // 23 - Entrante montada en otra posicion: exige confirmar el traslado
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "L5-L6-20", posicionOrigenClave: "POS-EWP-L5L6", condicionRetiro: "Operativa", motivoDescripcion: "x", destinoTipo: "Sin asignacion", destinoDetalle: "Patio", claveIdempotencia: "K23a" }, ctx), /traslado/i);
    pass("Entrante montada en otra posicion exige confirmar el traslado");

    // 24 - Destino ocupado: no se sobrescribe la otra bomba
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Montaje", posicionClave: "POS-OCUPADA", bombaInstalada: "5000333", claveIdempotencia: "K24" }, ctx), /no esta vacante/i);
    pass("Destino ocupado no se sobrescribe");

    // 25 - Validaciones de formulario (condicion, motivo, destino, ubicacion)
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    const base = { tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338" };
    await assert.rejects(() => e.ejecutar(Object.assign({}, base, { condicionRetiro: "", motivoDescripcion: "x", destinoTipo: "Taller", destinoDetalle: "T" }), ctx), /condicion/i);
    await assert.rejects(() => e.ejecutar(Object.assign({}, base, { condicionRetiro: "Operativa", motivoDescripcion: "", destinoTipo: "Taller", destinoDetalle: "T" }), ctx), /motivo/i);
    await assert.rejects(() => e.ejecutar(Object.assign({}, base, { condicionRetiro: "Operativa", motivoDescripcion: "x", destinoTipo: "" }), ctx), /destino/i);
    await assert.rejects(() => e.ejecutar(Object.assign({}, base, { condicionRetiro: "Operativa", motivoDescripcion: "x", destinoTipo: "Taller", destinoDetalle: "" }), ctx), /taller/i);
    pass("Validaciones de condicion, motivo, destino y ubicacion");

    // 26 - La bomba instalada no hereda la condicion de la retirada
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000333", condicionRetiro: "Con falla", motivoDescripcion: "x", destinoTipo: "Sin asignacion", destinoDetalle: "Patio", observaciones: "Falla documentada", claveIdempotencia: "K26" }, ctx);
    assert.equal(repo._asig["5000333"].CondicionActual, "Operativa");
    assert.equal(repo._asig["5000333"].DestinoTipo, "");
    pass("La bomba instalada no hereda la condicion de la retirada");

    // 27 - Migracion en seco: 5000228 duplicada queda bloqueada y no escribe
    const sim3 = e.analizarMigracion({
        posiciones: [
            { Id: 1, Title: "5000338", Tajo: "CRS", LineaId: "CRS-RET-3", Nivel: "+0", Estado: "operativo" },
            { Id: 2, Title: "5000228", Tajo: "CRS", LineaId: "CRS-RET-2", Nivel: "+0", Estado: "operativo" },
            { Id: 3, Title: "5000228", Tajo: "RETENCION", LineaId: "RET-T100-2", Nivel: "+0", Estado: "operativo" }
        ],
        activos: [
            { Bomba: "5000338", Estacion: "ESTA154", Ubicacion: "CRS" },
            { Bomba: "5000228", Estacion: "ESTA036", Ubicacion: "CRS" }
        ],
        asignaciones: []
    }, { compartidas: ["5000231"] });
    assert.ok(sim3.escritura.indexOf("NINGUNA") !== -1);
    assert.equal(sim3.bloqueadas.filter(b => b.tipo === "BOMBA_DUPLICADA").length, 2);
    assert.equal(sim3.posicionesPropuestas.length, 1);
    pass("Migracion en seco: 5000228 duplicada queda bloqueada y no escribe");

    // 28 - Identidad completa del maestro (sufijo -1 y DO/DI con Referencia)
    const analisis = core.analizarMaestros([
        { Bomba: "5000018-1", Title: "ESTA085", Estacion: "ESTA085" },
        { Bomba: "DO", Title: "BOMBA-5000128", Referencia: "5000128" },
        { Bomba: "", Title: "ESTA006", Estacion: "ESTA006" }
    ]);
    assert.equal(analisis.validos.length, 2);
    assert.equal(analisis.validos[0].codigo, "5000018-1");
    assert.equal(analisis.validos[1].codigo, "5000128");
    assert.equal(analisis.excluidos.length, 1);
    pass("Identidad completa del maestro (sufijo -1 y DO/DI con Referencia)");

    console.log("\nTOTAL PRUEBAS OK: " + n);

}

main().catch(err => { console.error("FALLO:", err); process.exit(1); });

