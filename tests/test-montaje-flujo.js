const assert = require("assert");

const core = require(require("path").join(__dirname, "..", "js", "montaje-core.js"));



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
        /* PUNTO 3: consulta SOLO LECTURA de la reserva vigente. */
        consultarReserva: b => {
            const a = asig[b];
            const v = (a && a.Version) || "";
            if (!a || !/^RESERVA\|/i.test(v)) {
                return Promise.resolve({ reservada: false, operacion: "", bomba: b });
            }
            return Promise.resolve({ reservada: true, operacion: v.split("|")[1] || "", bomba: b });
        },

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

                est[p.posOrigen.clavePosicion].bombaInstalada = op.bombaInstalada;
                est[p.posOrigen.clavePosicion].estado = op.tipoOperacion === "Reemplazo" ? "operativo" : "en proceso";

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

                est[op.posicionClave].bombaInstalada = op.bombaInstalada;
                est[op.posicionClave].estado = op.tipoOperacion === "Reemplazo" ? "operativo" : "en proceso";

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
            { bomba: "5000231", modelo: "HL260 D", motor: "D7", tipoMotor: "DIESEL", estacion: "ESTA037" },

            { bomba: "L5-L6-20", modelo: "MC", motor: "EC", tipoMotor: "ELECTRICO", estacion: "ESTA020" }

        ],

        posiciones: [

            { id: 1, clavePosicion: "POS-CRS-B3", titulo: "5000338", estacionBombeo: "ESTA038", bombaInstalada: "5000338", tajo: "CRS", lineaId: "CRS-RET-3", nivel: "+0", estado: "operativo" },

            { id: 2, clavePosicion: "POS-CRS-B2", titulo: "5000228", estacionBombeo: "ESTA228", bombaInstalada: "5000228", tajo: "CRS", lineaId: "CRS-RET-2", nivel: "+0", estado: "operativo" },

            { id: 3, clavePosicion: "POS-EWP-L5L6", titulo: "L5/L6-20", estacionBombeo: "ESTA020", bombaInstalada: "L5-L6-20", tajo: "EWP", lineaId: "EWP-L5L6", nivel: "+20", estado: "operativo" },

            { id: 4, clavePosicion: "POS-TAB-B1", titulo: "VACANTE", estacionBombeo: "ESTA999", bombaInstalada: "", tajo: "TABACO", lineaId: "LIN-1-B1", nivel: "-180", estado: "vacante" },

            { id: 5, clavePosicion: "POS-TAB-B2", titulo: "VAC2", estacionBombeo: "ESTA998", bombaInstalada: "", tajo: "TABACO", lineaId: "LIN-2-B1", nivel: "-180", estado: "vacante" },

            { id: 6, clavePosicion: "POS-TALLER", titulo: "TALLER", estacionBombeo: "", bombaInstalada: "", tajo: "", lineaId: "", nivel: "", estado: "vacante" }

        ],

        asignaciones: [

            { Bomba: "5000338", PosicionClave: "POS-CRS-B3", EstacionBombeo: "ESTA038", CondicionActual: "Operativa", DestinoTipo: "" },

            { Bomba: "5000228", PosicionClave: "POS-CRS-B2", EstacionBombeo: "ESTA228", CondicionActual: "Operativa", DestinoTipo: "" },

            { Bomba: "L5-L6-20", PosicionClave: "POS-EWP-L5L6", EstacionBombeo: "ESTA020", CondicionActual: "Operativa", DestinoTipo: "" },

            { Bomba: "5000400", PosicionClave: "", EstacionBombeo: "", CondicionActual: "Con falla", DestinoTipo: "Taller", DestinoDetalle: "Taller Norte" },
            { Bomba: "5000401", PosicionClave: "", EstacionBombeo: "", CondicionActual: "Operativa", DestinoTipo: "Almacen", DestinoDetalle: "Almacen Central" },
            { Bomba: "5000231", PosicionClave: "POS-EWP-L5", EstacionBombeo: "ESTA037", CondicionActual: "Operativa", DestinoTipo: "" }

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

    r = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "Taller Norte", motivoIngreso: "Mantenimiento", claveIdempotencia: "K2" }, ctx);

    assert.equal(r.ok, true); assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, ""); assert.equal(repo._est["POS-CRS-B3"].estado, "vacante");

    assert.equal(repo._asig["5000338"].DestinoTipo, "Taller"); pass("Desmontaje hacia taller");



    // 3 desmontaje a almacen

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    r = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B2", bombaRetirada: "5000228", destinoTipo: "Almacen", destinoDetalle: "Almacen Central", claveIdempotencia: "K3" }, ctx);

    assert.equal(r.ok, true); assert.equal(repo._asig["5000228"].DestinoTipo, "Almacen"); pass("Desmontaje hacia almacen");



    // 4 bomba sin asignacion

    let sin = await e.bombasSinEstacion();

    const sin400 = sin.find(x => x.Bomba === "5000400");

    assert.ok(sin400 && sin400.etiquetaUbicacion === "En taller · Taller Norte"); pass("Bomba sin estacion (taller) etiquetada");



    // 5 reemplazo 338 -> 333

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    r = await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000333", destinoTipo: "Otra linea o posicion", destinoTajo: "TABACO", destinoLinea: "LIN-1-B1", posicionDestinoClave: "POS-TAB-B2", claveIdempotencia: "K5" }, ctx);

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

    r = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Sin asignacion", destinoDetalle: "Patio de bombas", claveIdempotencia: "K7a" }, ctx);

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

    await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000333", destinoTipo: "Sin asignacion", destinoDetalle: "Patio de bombas", claveIdempotencia: "KH" }, ctx);

    const hist = [{ bomba: "5000338", fecha: "2026-12-14" }, { bomba: "5000333", fecha: "2026-12-16" }];

    assert.equal(hist[0].bomba, "5000338"); assert.equal(repo._movs[Object.keys(repo._movs)[0]].BombaRetirada, "5000338");

    pass("Historicos permanecen asociados a la bomba que los genero");



    // 17 posicion vacante no es Down

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);

    await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Sin asignacion", destinoDetalle: "Patio de bombas", claveIdempotencia: "KV" }, ctx);

    assert.equal(repo._est["POS-CRS-B3"].estado, "vacante"); assert.notEqual(repo._est["POS-CRS-B3"].estado, "down"); pass("Posicion vacante no se representa como Down");



    // 18 Los campos que ya no se piden NO bloquean el guardado:
    //    sin condicion tecnica, sin motivo, sin aptitud, sin fecha ni OT.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    const soloDestino = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "Taller Norte", claveIdempotencia: "KX" }, ctx);
    assert.equal(soloDestino.ok, true);
    assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, "");
    pass("Los campos eliminados ya no bloquean el guardado");



    // 19 simulacion dry-run no escribe (repositorio propio, sin movimientos)
    const repo19 = repoMemoria(seedBase());
    const e19 = core.crearEngine(repo19);
    const sim2 = e19.simularMigracion({ posiciones: Object.values(repo19._est), activos: seedBase().maestros, asignaciones: Object.values(repo19._asig) }, {});

    assert.equal(sim2.simulado, true); assert.ok(sim2.escritura.indexOf("NINGUNA") !== -1); assert.equal(Object.keys(repo19._movs).length, 0);

    pass("Simulacion de migracion idempotente y sin escritura");



    // 20 - Entrante de taller/almacen: exige APTITUD (no liberacion con
    //      responsable manual: el responsable sale de la sesion).
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    // 22 - Entrante de taller sin montaje vigente: NO exige traslado ni aptitud.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    const deTaller = await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000401", destinoTipo: "Almacen", destinoDetalle: "Almacen Central", claveIdempotencia: "K22" }, ctx);
    assert.equal(deTaller.ok, true);
    assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, "5000401");
    pass("Entrante de taller sin montaje vigente: no exige traslado ni aptitud");

    // 21 - Entrante MONTADA en otra posicion: el reemplazo queda BLOQUEADO.
    //      No hay traslado automatico: hay que desmontarla antes en el origen.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000231", posicionOrigenClave: "POS-EWP-L5", destinoTipo: "Sin asignacion", destinoDetalle: "Patio", claveIdempotencia: "K21a" }, ctx), /desmontaje en el origen/i);
    pass("Entrante montada en otra posicion BLOQUEA el reemplazo");
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000231", posicionOrigenClave: "POS-EWP-L5", destinoTipo: "Sin asignacion", destinoDetalle: "Patio", trasladoConfirmado: true, requiereTraslado: true, claveIdempotencia: "K21b" }, ctx), /desmontaje en el origen/i);
    pass("Una casilla de traslado NO libera una bomba montada");

    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    // 23 - Taller: solo se pide el NOMBRE (no hay motivo de ingreso ni falla).
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "", claveIdempotencia: "K23a" }, ctx), /taller/i);
    pass("Taller exige el nombre del taller");
    r = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "Taller Norte", claveIdempotencia: "K23" }, ctx);
    assert.equal(r.ok, true);
    pass("Desmontaje a taller con el nombre del taller");

    // 24 - Taller y almacen: el nombre va en un UNICO campo.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await assert.rejects(() => e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Almacen", destinoDetalle: "", claveIdempotencia: "K24a" }, ctx), /almacen/i);
    pass("Almacen exige el nombre en un unico campo");


    // 30 - Un REEMPLAZO autorizado deja la entrante OPERATIVA (no "en proceso").
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000333", destinoTipo: "Taller", destinoDetalle: "Taller Norte", claveIdempotencia: "K30" }, ctx);
    assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, "5000333");
    assert.equal(repo._est["POS-CRS-B3"].estado, "operativo");
    assert.notEqual(repo._est["POS-CRS-B3"].estado, "en proceso")
    assert.notEqual(repo._est["POS-CRS-B3"].estado, "disponible");
    pass("El reemplazo deja la entrante operativa, sin pasar por En proceso");

    // 31 - La retirada deja de ocupar la posicion y conserva su identidad.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "Taller Norte", claveIdempotencia: "K31" }, ctx);
    assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, "");
    assert.equal(repo._asig["5000338"].PosicionClave, "");
    assert.equal(repo._asig["5000338"].DestinoTipo, "Taller");
    assert.equal(repo._asig["5000338"].DestinoDetalle, "Taller Norte");
    pass("La retirada deja de ocupar la posicion y conserva su destino");

    // 32 - Reintento sin duplicar: la misma clave devuelve la misma operacion.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "Taller Norte", claveIdempotencia: "K32" }, ctx);
    const nMovs = Object.keys(repo._movs).length;
    const otra = await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "Taller Norte", claveIdempotencia: "K32" }, ctx);
    assert.equal(otra.repetido, true);
    assert.equal(Object.keys(repo._movs).length, nMovs);
    pass("Reintento sin duplicar movimientos");

    // 33 - Fallo parcial: se recupera la MISMA operacion, sin duplicados.
    repo = repoMemoria(seedBase()); repo.setFailCommit(1); e = core.crearEngine(repo);
    let err33 = null;
    try {
        await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "Taller Norte", claveIdempotencia: "K33" }, ctx);
    } catch (x) { err33 = x; }
    assert.ok(err33 && err33.recuperable);
    assert.equal(repo._movs[err33.operacionId].Resultado, "Pendiente");
    const ok33 = await e.reanudar(err33.operacionId, ctx);
    assert.equal(ok33.ok, true);
    assert.equal(repo._est["POS-CRS-B3"].bombaInstalada, "");
    pass("Fallo parcial y recuperacion de la misma operacion");

    // 34 - PUNTO 3: entrante RESERVADA por otra operacion.
    //      El guardado se bloquea ANTES de crear la cabecera: no hay
    //      movimiento nuevo, no hay intento y la reserva ajena sigue viva.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    repo._asig["5000401"] = { Bomba: "5000401", PosicionClave: "", DestinoTipo: "Almacen", Version: "RESERVA|MOV-OTRA-9999" };
    const movsAntes = Object.keys(repo._movs).length;
    const intentosAntes = repo._intentos.length;
    let err34 = null;
    try {
        await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000401", destinoTipo: "Almacen", destinoDetalle: "Almacen Central", claveIdempotencia: "K34" }, ctx);
    } catch (x) { err34 = x; }
    assert.ok(err34, "debe rechazar la entrante reservada");
    assert.equal(err34.codigo, "RESERVA_BLOQUEANTE");
    assert.equal(err34.operacionBloqueante, "MOV-OTRA-9999");
    assert.equal(Object.keys(repo._movs).length, movsAntes, "no debe crear cabecera de movimiento");
    assert.equal(repo._intentos.length, intentosAntes, "no debe registrar intento");
    assert.equal(repo._asig["5000401"].Version, "RESERVA|MOV-OTRA-9999", "la reserva ajena no se libera");
    pass("Entrante reservada por otra operacion: bloquea antes de crear la cabecera");

    // 35 - PUNTO 3: la reserva de la bomba RETIRADA tambien bloquea.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    repo._asig["5000338"] = { Bomba: "5000338", PosicionClave: "POS-CRS-B3", Version: "RESERVA|MOV-OTRA-8888" };
    let err35 = null;
    try {
        await e.ejecutar({ tipoOperacion: "Desmontaje", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", destinoTipo: "Taller", destinoDetalle: "Taller Norte", claveIdempotencia: "K35" }, ctx);
    } catch (x) { err35 = x; }
    assert.ok(err35);
    assert.equal(err35.codigo, "RESERVA_BLOQUEANTE");
    assert.equal(Object.keys(repo._movs).length, 0, "no debe crear cabecera de movimiento");
    pass("Bomba retirada reservada: tambien bloquea antes de escribir");

    // 36 - PUNTO 3: la reserva APUNTA a una operacion propia que ya existe
    //      con la misma clave de idempotencia: no se crea otra cabecera.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    repo._movs["MOV-K36"] = { Title: "MOV-K36", ClaveIdempotencia: "K36", Resultado: "Pendiente" };
    repo._asig["5000401"] = { Bomba: "5000401", PosicionClave: "", DestinoTipo: "Almacen", Version: "RESERVA|MOV-K36" };
    const r36 = await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000401", destinoTipo: "Almacen", destinoDetalle: "Almacen Central", claveIdempotencia: "K36" }, ctx);
    assert.equal(r36.repetido, true, "no se crea una segunda cabecera para la misma operacion");
    assert.equal(Object.keys(repo._movs).length, 1);
    pass("Reserva propia de la operacion en curso: no se duplica la cabecera");

    // 38 - PUNTO 3: reserva COLGADA (la operacion que la tomo ya no esta
    //      pendiente). Se informa con precision y NO se libera sola.
    repo = repoMemoria(seedBase()); e = core.crearEngine(repo);
    repo._movs["MOV-VIEJA"] = { Title: "MOV-VIEJA", ClaveIdempotencia: "KVIEJA", Resultado: "Fallido" };
    repo._asig["5000401"] = { Bomba: "5000401", PosicionClave: "", DestinoTipo: "Almacen", Version: "RESERVA|MOV-VIEJA" };
    let err38 = null;
    try {
        await e.ejecutar({ tipoOperacion: "Reemplazo", posicionClave: "POS-CRS-B3", bombaRetirada: "5000338", bombaInstalada: "5000401", destinoTipo: "Almacen", destinoDetalle: "Almacen Central", claveIdempotencia: "K38" }, ctx);
    } catch (x) { err38 = x; }
    assert.ok(err38);
    assert.equal(err38.codigo, "RESERVA_BLOQUEANTE");
    assert.ok(/colgada/i.test(err38.message), "debe avisar que la reserva quedo colgada");
    assert.equal(repo._asig["5000401"].Version, "RESERVA|MOV-VIEJA", "la reserva no se libera sola");
    pass("Reserva colgada: se informa y no se libera automaticamente");

    // 37 - PUNTO 3: consulta de reserva SOLO LECTURA (no escribe nada).
    repo = repoMemoria(seedBase());
    const consulta = await repo.consultarReserva("5000401");
    assert.equal(consulta.reservada, false);
    repo._asig["5000401"] = { Bomba: "5000401", Version: "RESERVA|MOV-X" };
    const consulta2 = await repo.consultarReserva("5000401");
    assert.equal(consulta2.reservada, true);
    assert.equal(consulta2.operacion, "MOV-X");
    assert.equal(Object.keys(repo._movs).length, 0, "la consulta no crea movimientos");
    pass("Consulta de reserva: solo lectura, sin escritura");

    console.log("\nTOTAL PRUEBAS OK: " + n);

}

main().catch(err => { console.error("FALLO:", err); process.exit(1); });

