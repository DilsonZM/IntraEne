/* ============================================================================
   PRUEBA DE LA CAPA REST REAL (sin escribir en SharePoint)
   ----------------------------------------------------------------------------
   Se carga el repositorio DE PRODUCCION (`js/montaje-repo.js`) con un
   `fetchJson` simulado que registra cada peticion. Asi se verifica lo que
   realmente viajaria a SharePoint:

     ? que la peticion va a la lista correcta,
     ? que las escrituras llevan digest y MERGE con ETag,
     ? que una posicion vacante NO escribe 'vacante' en el Choice Estado,
     ? que la reserva y la liberacion de recursos son correctas,
     ? que la notificacion usa la clave MOV- y no toca el flujo de estados.

   Ninguna prueba toca SharePoint: es una simulacion de la red.
   ============================================================================ */
const assert = require("assert");
const path = require("path");
const repoMod = require(path.join(__dirname, "..", "js", "montaje-repo.js"));

let n = 0;
const pass = (nombre) => { n++; console.log("OK " + n + " - " + nombre); };

function crearRepoSimulado(opciones) {
    opciones = opciones || {};
    const llamadas = [];
    let etagSeq = 1;
    function listaItems(nombre) {
        return (opciones.itemsPorLista && opciones.itemsPorLista[nombre]) || [];
    }
    const deps = {
        CONFIG: {
            sharePoint: {
                lists: {
                    estaciones: "BomEstaciones",
                    activos: "BomActivos",
                    asignacionesBombas: "BomAsignacionesBombas",
                    movimientosBombas: "BomMovimientosBombas",
                    movimientosIntentos: "BomMovimientosIntentos",
                    lineasBombeo: "BomLineas"
                },
                montaje: { destinatarioCorreo: "dilson.zuleta.ext@cerrejon.com" }
            }
        },
        getDigest: () => "DIGEST-TEST",
        refLista: t => "lists/getbytitle('" + t + "')",
        getListItemsResiliente: (listaTitulo, columnas) => {
            llamadas.push({ tipo: "lectura", lista: listaTitulo, columnas: columnas.slice() });
            const items = listaItems(listaTitulo).map(f => {
                const o = {};
                columnas.forEach(c => { if (c in f) o[c] = f[c]; });
                /* SharePoint devuelve el identificador como "Id" cuando se
                   pide en el $select, y tambien acepta "ID" como alias. El
                   simulador entrega la variante que exista en el dato. */
                if (columnas.indexOf("Id") !== -1) {
                    if (f.Id != null) o.Id = f.Id;
                    else if (f.ID != null) o.Id = f.ID;
                }
                o.__metadata = { etag: '"' + (etagSeq++) + '"' };
                return o;
            });
            return Promise.resolve(items);
        },
        getListItemsPaged: () => Promise.resolve([]),
        fetchJson: (endpoint, opts) => {
            llamadas.push({
                tipo: "escritura", endpoint: endpoint,
                metodo: (opts && opts.method) || "GET",
                headers: (opts && opts.headers) || {},
                cuerpo: (opts && opts.body) ? JSON.parse(opts.body) : null
            });
            if (opciones.fallarEn && endpoint.indexOf(opciones.fallarEn) !== -1) {
                return Promise.reject(new Error("HTTP 500: fallo simulado"));
            }
            const titulo = (opts && opts.body) ? (JSON.parse(opts.body).Title || "") : "";
            /* Opcion de prueba: simular una respuesta de alta SIN Id. */
            if (opciones.altaSinId) return Promise.resolve({ d: { Title: titulo } });
            return Promise.resolve({ d: { Id: 999, Title: titulo } });
        },
        permisosFrescos: () => Promise.resolve({ puedeGestionarMontajeYDesmontaje: true, escrituraGlobal: true, soloVista: false })
    };
    return { repo: repoMod.crear(deps), llamadas };
}

const POSICIONES = [
    { Id: 1, Title: "5000338", Nombre: "Estacion", ClavePosicion: "POS-1", EstacionBombeo: "ESTA154", BombaInstalada: "5000338", Tajo: "CRS", LineaId: "CRS-RET-3", Nivel: "+0", Estado: "operativo", ReservaOperacionId: "" },
    { Id: 2, Title: "VACANTE", Nombre: "Estacion vacante", ClavePosicion: "POS-2", EstacionBombeo: "ESTA999", BombaInstalada: "", Tajo: "TABACO", LineaId: "LIN-1-B1", Nivel: "-180 N", Estado: "", ReservaOperacionId: "" }
];
const ASIGNACIONES = [
    { Id: 1, Title: "5000338", Bomba: "5000338", PosicionClave: "POS-1", EstacionBombeo: "ESTA154", CondicionActual: "Operativa", DestinoTipo: "", DestinoDetalle: "", MovimientoVigenteId: "", Version: "", FechaEfectiva: "" }
];

async function main() {
    let sim = crearRepoSimulado({ itemsPorLista: { BomEstaciones: POSICIONES } });
    let pos = await sim.repo.listarPosiciones();
    assert.equal(pos.length, 2);
    assert.equal(pos[0].clavePosicion, "POS-1");
    assert.equal(pos[1].migrada, true);
    assert.equal(pos[1].bombaInstalada, "");
    pass("listarPosiciones devuelve las migradas y respeta BombaInstalada vacia");

    sim = crearRepoSimulado({ itemsPorLista: { BomEstaciones: POSICIONES } });
    const p = await sim.repo.getPosicion("POS-2");
    assert.equal(p.id, 2);
    assert.equal(p.bombaInstalada, "");
    pass("getPosicion resuelve la fila por su clave estable");

    sim = crearRepoSimulado({ itemsPorLista: { BomEstaciones: POSICIONES, BomAsignacionesBombas: ASIGNACIONES } });
    await sim.repo.commitirOperacion({
        operacion: {
            id: "MOV-T-1", tipoOperacion: "Desmontaje", bombaRetirada: "5000338",
            posicionClave: "POS-1", posicionRetiradaDestino: "", condicionRetiro: "Con falla",
            destinoTipo: "Taller", destinoDetalle: "Taller Norte"
        },
        plan: { posOrigen: { id: 1, clavePosicion: "POS-1", bombaInstalada: "5000338", estacionBombeo: "ESTA154" }, posDestino: null }
    });
    const escrituraEst = sim.llamadas.filter(c => c.tipo === "escritura" && c.endpoint.indexOf("BomEstaciones") !== -1);
    assert.ok(escrituraEst.length >= 1);
    const cuerpo = escrituraEst[0].cuerpo;
    assert.equal(cuerpo.BombaInstalada, "");
    assert.notEqual(cuerpo.Estado, "vacante");
    assert.equal(escrituraEst[0].headers["X-HTTP-Method"], "MERGE");
    assert.equal(escrituraEst[0].headers["X-RequestDigest"], "DIGEST-TEST");
    assert.ok(escrituraEst[0].headers["IF-MATCH"]);
    pass("Desmontaje: la posicion queda vacia sin escribir 'vacante' en el Choice");

    sim = crearRepoSimulado({ itemsPorLista: { BomEstaciones: POSICIONES, BomAsignacionesBombas: ASIGNACIONES } });
    await sim.repo.commitirOperacion({
        operacion: {
            id: "MOV-T-2", tipoOperacion: "Desmontaje", bombaRetirada: "5000338",
            posicionClave: "POS-1", condicionRetiro: "Operativa", destinoTipo: "Almacen",
            destinoDetalle: "Almacen Central"
        },
        plan: { posOrigen: { id: 1, clavePosicion: "POS-1", bombaInstalada: "5000338", estacionBombeo: "ESTA154" }, posDestino: null }
    });
    const escrituraAsig = sim.llamadas.filter(c => c.tipo === "escritura" && c.endpoint.indexOf("BomAsignacionesBombas") !== -1);
    assert.ok(escrituraAsig.length >= 1);
    assert.equal(escrituraAsig[0].endpoint.indexOf("(1)") !== -1, true);
    assert.equal(escrituraAsig[0].cuerpo.PosicionClave, "");
    assert.equal(escrituraAsig[0].cuerpo.DestinoTipo, "Almacen");
    pass("La asignacion se actualiza por Id (no se duplica la fila de la bomba)");

    sim = crearRepoSimulado({ itemsPorLista: { BomEstaciones: POSICIONES, BomAsignacionesBombas: ASIGNACIONES } });
    const r1 = await sim.repo.reservar("BOM:5000338", "MOV-T-3", "Tester");
    assert.equal(r1.ok, true);
    const marca = sim.llamadas.filter(c => c.tipo === "escritura" && c.endpoint.indexOf("BomAsignacionesBombas") !== -1)[0];
    assert.equal(marca.cuerpo.Version, "RESERVA|MOV-T-3");
    await sim.repo.liberar("BOM:5000338", "MOV-T-3");
    pass("La reserva de bomba usa RESERVA|<operacionId> y se libera");

    sim = crearRepoSimulado({ itemsPorLista: { BomEstaciones: POSICIONES } });
    const rp = await sim.repo.reservar("POS:POS-1", "MOV-T-4", "Tester");
    assert.equal(rp.ok, true);
    const escPos = sim.llamadas.filter(c => c.tipo === "escritura" && c.endpoint.indexOf("BomEstaciones") !== -1)[0];
    assert.equal(escPos.cuerpo.ReservaOperacionId, "MOV-T-4");
    pass("La reserva de posicion escribe ReservaOperacionId");

    sim = crearRepoSimulado({ itemsPorLista: { BomAlertasEnviadas: [] } });
    const rn = await sim.repo.reservarNotificacionMovimiento({ operacionId: "MOV-T-5", movimiento: { Title: "MOV-T-5", tipoOperacion: "Reemplazo", bombaRetirada: "5000338", bombaInstalada: "5000333" } });
    assert.equal(rn.ok, true);
    assert.equal(rn.clave, "MOV-MOV-T-5");
    const cuerpoAlerta = sim.llamadas.filter(c => c.tipo === "escritura" && c.endpoint.indexOf("BomAlertasEnviadas") !== -1)[0].cuerpo;
    assert.equal(cuerpoAlerta.Title, "MOV-MOV-T-5");
    assert.equal(cuerpoAlerta.Destinatario, "dilson.zuleta.ext@cerrejon.com");
    assert.equal(cuerpoAlerta.Resultado, "Pendiente");
    pass("La notificacion de movimientos usa la clave MOV- en BomAlertasEnviadas");

    sim = crearRepoSimulado({ itemsPorLista: { BomAlertasEnviadas: [{ Title: "12345", Resultado: "Enviado" }] } });
    const rn2 = await sim.repo.reservarNotificacionMovimiento({ operacionId: "MOV-T-6", movimiento: { Title: "MOV-T-6" } });
    assert.equal(rn2.ok, true);
    assert.equal(rn2.clave, "MOV-MOV-T-6");
    pass("El flujo de estados conserva sus claves numericas y no colisiona");

    sim = crearRepoSimulado({ itemsPorLista: { BomEstaciones: [{ Id: 2, Title: "VACANTE", ClavePosicion: "POS-2", BombaInstalada: "5000333", Estado: "en proceso" }], BomAsignacionesBombas: [{ Id: 9, Title: "5000333", Bomba: "5000333", PosicionClave: "POS-2", Version: "" }] } });
    const ver = await sim.repo.verificarOperacion({ operacion: { tipoOperacion: "Montaje", posicionClave: "POS-2", bombaInstalada: "5000333", bombaRetirada: "" }, plan: {} });
    assert.equal(ver.ok, true);
    pass("La verificacion por relectura confirma el montaje");

    sim = crearRepoSimulado({ itemsPorLista: { BomEstaciones: [{ Id: 2, Title: "VACANTE", ClavePosicion: "POS-2", BombaInstalada: "", Estado: "" }], BomAsignacionesBombas: [] } });
    const ver2 = await sim.repo.verificarOperacion({ operacion: { tipoOperacion: "Montaje", posicionClave: "POS-2", bombaInstalada: "5000333", bombaRetirada: "" }, plan: {} });
    assert.equal(ver2.ok, false);
    pass("Si la relectura no coincide, la operacion queda sin verificar");

    // 11 - ALTA SIN Id: si SharePoint no devuelve Id numerico, la operacion se
    //      detiene con un diagnostico concreto: no se anuncia exito ni se
    //      intenta actualizar un item sin Id.
    const simSinId = crearRepoSimulado({ itemsPorLista: {}, altaSinId: true });
    await assert.rejects(() => simSinId.repo.crearMovimiento({
        Title: "MOV-X", ClaveIdempotencia: "K11", TipoOperacion: "Desmontaje", Resultado: "Pendiente"
    }), /Id/i);
    pass("Si el alta no devuelve Id, la operacion se detiene con diagnostico");

    // 12 - Id y ID: SharePoint puede devolver cualquiera de las dos variantes.
    const simId = crearRepoSimulado({ itemsPorLista: { BomAsignacionesBombas: [{ ID: 42, Title: "5000299", Bomba: "5000299", PosicionClave: "POS-18", Version: "" }] } });
    const asigId = await simId.repo.getAsignacion("5000299");
    assert.equal(asigId.id, 42);
    pass("El Id se normaliza tanto desde 'Id' como desde 'ID'");

    // 13 - Una peticion que NO pide Id no lo trae: por eso se pide siempre.
    const simSinCampo = crearRepoSimulado({ itemsPorLista: { BomAsignacionesBombas: [{ Title: "5000299", Bomba: "5000299", PosicionClave: "POS-18" }] } });
    await simSinCampo.repo.getAsignacion("5000299");
    const lecturas = simSinCampo.llamadas.filter(c => c.tipo === "lectura" && c.lista === "BomAsignacionesBombas");
    assert.ok(lecturas.length >= 1, "getAsignacion debe leer la lista");
    const columnasPedidas = lecturas[0].columnas;
    assert.ok(columnasPedidas.indexOf("Id") !== -1, "getAsignacion debe pedir 'Id' explicitamente");
    pass("getAsignacion pide 'Id' explicitamente en el $select");

    // 14 - actualizarItem sin Id numerico falla con un mensaje claro.
    await assert.rejects(() => sim.repo.actualizarMovimiento("MOV-NO-EXISTE", { Resultado: "X" }), /no encontrado/i);
    pass("Actualizar un movimiento inexistente falla con diagnostico");

    // 15 - REGRESION HTTP 500 "Valor de texto no valido".
    //      `BomMovimientosIntentos.Detalle` es Text(255). La verificacion
    //      devolvia la fila cruda de SharePoint (355 caracteres con
    //      __metadata) y SharePoint rechazaba el intento VERIFICAR.
    assert.ok(typeof sim.repo.compactarDetalleIntentos === "function",
        "el repo debe exponer compactarDetalleIntentos");
    const filaCruda = {
        __metadata: {
            id: "7e5a819a-fc38-44ec-8eb4-2a503f660f25",
            uri: "https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia/_api/Web/Lists(guid'40e1311d-9323-427d-9be9-00324237c7b6')/Items(18)",
            etag: '"33"',
            type: "SP.Data.BomEstacionesListItem"
        },
        Title: "5000299", Estado: "disponible", ClavePosicion: "POS-18", BombaInstalada: "5000230"
    };
    const crudo = JSON.stringify(filaCruda);
    assert.ok(crudo.length > 255, "la fila cruda debe superar los 255 caracteres");
    const compacto = sim.repo.compactarDetalleIntentos(filaCruda);
    assert.ok(compacto.length <= 254, "el detalle compacto debe caber en Text(255), mide " + compacto.length);
    assert.ok(compacto.indexOf("__metadata") === -1, "no debe viajar __metadata");
    assert.ok(compacto.indexOf("_api/Web/Lists") === -1, "no debe viajar la uri firmada");
    pass("Detalle de intento acotado a Text(255) y sin __metadata");

    // 15b - Un texto realmente largo SI se recorta y se marca.
    const largoTxt = "x".repeat(900);
    const recortado = sim.repo.compactarDetalleIntentos(largoTxt);
    assert.ok(recortado.length <= 254, "un texto largo debe caber en Text(255)");
    assert.ok(/recortado/.test(recortado), "debe marcar el recorte");
    pass("Texto largo: se recorta y se marca");

    // 16 - El resumen de verificacion NO trae metadata y mide poco.
    const resumen = sim.repo.resumirDetalleVerificacion(filaCruda);
    const resumenTxt = JSON.stringify(resumen);
    assert.ok(resumenTxt.length < 120, "el resumen debe ser corto, mide " + resumenTxt.length);
    assert.equal(resumen.clave, "POS-18");
    assert.equal(resumen.bomba, "5000230");
    assert.equal(resumen.estado, "disponible");
    assert.ok(resumenTxt.indexOf("__metadata") === -1);
    pass("Resumen de verificacion compacto y sin metadata");

    // 17 - Un detalle corto se deja intacto (idempotente).
    assert.equal(sim.repo.compactarDetalleIntentos('["BOM:5000230","POS:POS-18"]'),
        '["BOM:5000230","POS:POS-18"]');
    pass("Detalle corto: no se toca");

    console.log("\nTOTAL PRUEBAS OK: " + n);
}

main().catch(err => { console.error("FALLO:", err && err.message, err); process.exit(1); });
