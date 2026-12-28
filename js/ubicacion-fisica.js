/* ============================================================================
   UBICACIÓN FÍSICA DE ACTIVOS DEL SISTEMA DE BOMBEO
   ----------------------------------------------------------------------------
   Capa de DATOS, independiente de la vista «Reportar movimiento».

   QUÉ RESUELVE
     · Dónde queda físicamente una bomba: en una posición de tajo
       (tajo · línea · nivel), en un taller, en una bodega/almacén o sin
       ubicación confirmada.
     · Permite registrar la ubicación INICIAL de un equipo que nunca tuvo
       una, y el TRASLADO de un equipo ya ubicado.

   FUENTES (SharePoint es la verdad)
     · BomActivos             inventario maestro: código (`Bomba`), tipo de
                              motor, línea, posición, ubicación, referencia.
     · BomAsignacionesBombas  ubicación vigente por bomba (una fila por
                              bomba): `PosicionClave` + `EstacionBombeo` +
                              `DestinoTipo`/`DestinoDetalle` para taller,
                              bodega o sin asignación.
     · BomEstaciones          catálogo de posiciones: tajo, línea, nivel y
                              la estación de bombeo (`EstacionBombeo`).
     · BomMovimientosBombas   registro maestro de movimientos (append-only).
                              Se usa su `ClaveIdempotencia` para impedir
                              duplicados por doble toque o reintento.

   QUÉ NO HACE (deliberadamente)
     · NO cambia horas, estado operativo ni composición de la estación. Un
       traslado NO es un montaje ni un desmontaje: eso vive en
       `MontajeCore` / `montaje-repo.js` y mueve `BombaInstalada` sobre una
       posición, lo que tiene reglas propias (permiso, reservas, comisiones).
       Aquí solo se mueve la UBICACIÓN FÍSICA del equipo.
     · NO crea ni modifica listas. Si el esquema no permite escribir, la
       vista deja el guardado deshabilitado y lo explica.

   REGLAS DE UBICACIÓN
     · Tajo (posición en línea): tajo + línea + nivel (clave de posición o
       estación de bombeo). Requiere línea y nivel.
     · Taller / Bodega: solo el nombre de la instalación; NO requiere
       línea ni nivel.
     · Sin ubicación confirmada: el equipo figura en el taller de origen o
       con `DestinoTipo = "Sin asignacion"` y sin posición.

   Rutas RELATIVAS y REST a través de `SPApi` (única capa de red).
   ============================================================================ */
(function (root) {
    "use strict";

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function cmp(s) {
        return txt(s).normalize ? txt(s).normalize("NFD").replace(/[\u0300-\u036f]/g, "")
            .toUpperCase().replace(/\s+/g, " ").trim()
            : txt(s).toUpperCase().replace(/\s+/g, " ").trim();
    }
    function api() { return root.SPApi || {}; }
    function cfg() { return root.CONFIG || {}; }
    function listas() { return (cfg().sharePoint && cfg().sharePoint.lists) || {}; }

    /* ---------- Tipos de ubicación ---------- */
    var TIPOS_UBICACION = {
        TAJO: "tajo",
        TALLER: "taller",
        BODEGA: "bodega",
        SIN_UBICACION: "sin-ubicacion"
    };

    var ETIQUETA_TIPO = {
        "tajo": "Tajo · línea · nivel",
        "taller": "Taller",
        "bodega": "Bodega / almacén",
        "sin-ubicacion": "Sin ubicación confirmada"
    };

    /* Catálogo verificable de instalaciones. Sólo se ofrecen nombres que
       ya existen en los datos; nunca se inventan talleres ni bodegas.
       `K4` es el taller que usa hoy el flujo de montaje. */
    function catalogoTalleres() {
        var m = cfg().montaje || {};
        var extra = (m.ubicaciones && m.talleres) || [];
        var base = ["K4"];
        return base.concat(extra).filter(function (v, i, a) { return v && a.indexOf(v) === i; });
    }

    function catalogoBodegas() {
        var m = cfg().montaje || {};
        var extra = (m.ubicaciones && m.bodegas) || [];
        var base = ["Bodega principal"];
        return base.concat(extra).filter(function (v, i, a) { return v && a.indexOf(v) === i; });
    }

    /* ---------- Catálogos reales desde SharePoint ---------- */

    var cache = { posiciones: null, asignaciones: null, maestros: null, movimientos: null, cuando: 0 };

    function invalidar() {
        cache.posiciones = null; cache.asignaciones = null;
        cache.maestros = null; cache.movimientos = null; cache.cuando = 0;
    }

    /* Posiciones de bombeo (tajos · líneas · niveles). */
    function getPosiciones() {
        if (cache.posiciones) return Promise.resolve(cache.posiciones);
        var L = listas();
        var lista = L.estaciones || "BomEstaciones";
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                "Tajo", "LineaId", "Nivel", "Estado", "TipoEstacion", "Equipo"])
            .then(function (filas) {
                var out = (filas || []).map(function (f) {
                    return {
                        id: Number(f.Id) || 0,
                        clavePosicion: txt(f.ClavePosicion),
                        estacionBombeo: txt(f.EstacionBombeo),
                        bombaInstalada: txt(f.BombaInstalada),
                        tajo: txt(f.Tajo),
                        lineaId: txt(f.LineaId),
                        nivel: txt(f.Nivel),
                        estado: txt(f.Estado),
                        nombre: txt(f.Nombre) || txt(f.Title),
                        tipoEstacion: txt(f.TipoEstacion)
                    };
                }).filter(function (p) { return p.clavePosicion || p.estacionBombeo; });
                cache.posiciones = out;
                return out;
            });
    }

    /* Asignaciones: ubicación vigente por bomba. */
    function getAsignaciones() {
        if (cache.asignaciones) return Promise.resolve(cache.asignaciones);
        var L = listas();
        var lista = L.asignacionesBombas || "BomAsignacionesBombas";
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "Bomba", "PosicionClave", "EstacionBombeo", "CondicionActual",
                "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva", "Version"])
            .then(function (filas) {
                var out = (filas || []).map(function (f) {
                    return {
                        id: Number(f.Id) || 0,
                        bomba: txt(f.Bomba) || txt(f.Title),
                        posicionClave: txt(f.PosicionClave),
                        estacionBombeo: txt(f.EstacionBombeo),
                        condicion: txt(f.CondicionActual),
                        destinoTipo: txt(f.DestinoTipo),
                        destinoDetalle: txt(f.DestinoDetalle),
                        movimientoVigente: txt(f.MovimientoVigenteId),
                        fechaEfectiva: txt(f.FechaEfectiva),
                        version: txt(f.Version)
                    };
                }).filter(function (a) { return a.bomba; });
                cache.asignaciones = out;
                return out;
            });
    }

    /* Inventario maestro. */
    function getMaestros() {
        if (cache.maestros) return Promise.resolve(cache.maestros);
        var L = listas();
        var lista = L.activos || "BomActivos";
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "Bomba", "Estacion", "Linea", "Posicion", "Ubicacion",
                "Referencia", "EstadoBomba", "ModeloBomba", "Motor", "TipoMotor",
                "Activo", "TieneEstacion", "Flota", "ClaseEstacion"])
            .then(function (filas) {
                var out = (filas || []).map(function (f) {
                    return {
                        id: Number(f.Id) || 0,
                        bomba: txt(f.Bomba) || txt(f.Title),
                        estacion: txt(f.Estacion),
                        linea: txt(f.Linea),
                        posicion: txt(f.Posicion),
                        ubicacion: txt(f.Ubicacion),
                        referencia: txt(f.Referencia),
                        estadoBomba: txt(f.EstadoBomba),
                        modelo: txt(f.ModeloBomba),
                        motor: txt(f.Motor),
                        tipoMotor: txt(f.TipoMotor),
                        activo: f.Activo === true,
                        tieneEstacion: f.TieneEstacion !== false,
                        flota: txt(f.Flota),
                        claseEstacion: txt(f.ClaseEstacion)
                    };
                }).filter(function (m) { return m.bomba; });
                cache.maestros = out;
                return out;
            });
    }

    /* ---------- Búsqueda y resolución de un equipo ---------- */

    function normalizar(y) {
        return cmp(y);
    }

    /* Catálogo de equipos para el buscador: código, nombre y tipo.
       Se combina el maestro con las asignaciones para saber si tiene
       ubicación vigente. */
    function buscarEquipos(texto, limite) {
        var q = cmp(texto);
        var tope = Number(limite) || 30;
        return Promise.all([getMaestros(), getAsignaciones()]).then(function (r) {
            var maestros = r[0], asign = r[1];
            var porBomba = Object.create(null);
            asign.forEach(function (a) { porBomba[cmp(a.bomba)] = a; });
            var out = [];
            maestros.forEach(function (m) {
                var mq = cmp(m.bomba + " " + (m.ubicacion || ""));
                if (q && mq.indexOf(q) === -1) return;
                var a = porBomba[cmp(m.bomba)];
                out.push({
                    bomba: m.bomba,
                    nombre: m.modelo || m.ubicacion || m.bomba,
                    tipoMotor: m.tipoMotor,
                    tieneUbicacion: !!(a && (a.posicionClave || a.destinoDetalle || a.destinoTipo)),
                    ubicacionResumen: resumenUbicacionCorto(a, null)
                });
            });
            return out.slice(0, tope);
        });
    }

    /* Resuelve un equipo por código exacto (o por el nombre del maestro). */
    function resolverEquipo(codigo) {
        var c = cmp(codigo);
        if (!c) return Promise.resolve(null);
        return Promise.all([getMaestros(), getAsignaciones()]).then(function (r) {
            var maestros = r[0], asign = r[1];
            var m = maestros.filter(function (x) { return cmp(x.bomba) === c || cmp(x.bomba + " " + x.ubicacion) === c; })[0];
            if (!m) {
                /* Búsqueda por coincidencia parcial única: un código puede
                   venir con prefijo o sufijo (p. ej. «5000304») */
                var parcial = maestros.filter(function (x) { return cmp(x.bomba).indexOf(c) !== -1; });
                if (parcial.length === 1) m = parcial[0];
            }
            if (!m) return null;
            var a = asign.filter(function (x) { return cmp(x.bomba) === cmp(m.bomba); })[0] || null;
            return {
                maestro: m,
                asignacion: a,
                tieneUbicacion: !!(a && (a.posicionClave || a.destinoDetalle || a.destinoTipo))
            };
        });
    }

    /* Resumen legible de una asignación (ubicación vigente). */
    function resumenUbicacionCorto(a, pos) {
        if (!a) return "Sin ubicación registrada";
        if (a.posicionClave) {
            if (pos) {
                return [pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" · ");
            }
            return a.posicionClave;
        }
        if (a.destinoDetalle) return a.destinoDetalle;
        if (a.destinoTipo) return a.destinoTipo === "Taller" ? "En taller"
            : a.destinoTipo === "Almacen" ? "En bodega"
            : a.destinoTipo === "Sin asignacion" ? "Sin asignación" : a.destinoTipo;
        return a.estacionBombeo ? "Estación " + a.estacionBombeo : "Sin ubicación registrada";
    }

    /* ---------- Descripción de una ubicación elegida ---------- */

    /* Construye el objeto de ubicación y valida los campos que correspondan
       al tipo. Devuelve { ok, error, ubicacion }. */
    function construirUbicacion(datos) {
        var d = datos || {};
        var tipo = txt(d.tipo) || TIPOS_UBICACION.TAJO;
        var ub = {
            tipo: tipo,
            tajo: txt(d.tajo),
            linea: txt(d.linea),
            nivel: txt(d.nivel),
            clavePosicion: txt(d.clavePosicion),
            estacionBombeo: txt(d.estacionBombeo),
            destinoTipo: "",
            destinoDetalle: "",
            texto: ""
        };
        if (tipo === TIPOS_UBICACION.TAJO) {
            if (!ub.tajo) return { ok: false, error: "Falta el tajo.", campo: "tajo" };
            if (!ub.linea) return { ok: false, error: "Falta la línea.", campo: "linea" };
            if (!ub.nivel) return { ok: false, error: "Falta el nivel.", campo: "nivel" };
            if (!ub.clavePosicion && !ub.estacionBombeo) {
                return { ok: false, error: "Falta la posición exacta.", campo: "clavePosicion" };
            }
            ub.destinoTipo = "Otra linea o posicion";
            ub.destinoDetalle = ub.estacionBombeo || ub.clavePosicion;
            ub.texto = [ub.tajo, ub.linea, ub.nivel].join(" · ");
        } else if (tipo === TIPOS_UBICACION.TALLER) {
            if (!ub.destinoDetalle) return { ok: false, error: "Falta el taller.", campo: "destinoDetalle" };
            ub.destinoTipo = "Taller";
            ub.texto = "Taller " + ub.destinoDetalle;
        } else if (tipo === TIPOS_UBICACION.BODEGA) {
            if (!ub.destinoDetalle) return { ok: false, error: "Falta la bodega.", campo: "destinoDetalle" };
            ub.destinoTipo = "Almacen";
            ub.texto = "Bodega " + ub.destinoDetalle;
        } else if (tipo === TIPOS_UBICACION.SIN_UBICACION) {
            ub.destinoTipo = "Sin asignacion";
            ub.texto = "Sin ubicación confirmada";
        } else {
            return { ok: false, error: "Tipo de ubicación no reconocido." };
        }
        return { ok: true, ubicacion: ub };
    }

    /* ¿Las dos ubicaciones son la misma? Se compara el destino resuelto,
       no el texto libre: cambiar de mayúsculas o guiones no es un traslado. */
    function ubicacionIgual(a, b) {
        if (!a || !b) return false;
        if (a.tipo !== b.tipo) return false;
        if (a.tipo === TIPOS_UBICACION.TAJO) {
            return cmp(a.clavePosicion) === cmp(b.clavePosicion)
                && cmp(a.estacionBombeo) === cmp(b.estacionBombeo)
                && cmp(a.tajo) === cmp(b.tajo)
                && cmp(a.linea) === cmp(b.linea)
                && cmp(a.nivel) === cmp(b.nivel);
        }
        if (a.tipo === TIPOS_UBICACION.TALLER
            || a.tipo === TIPOS_UBICACION.BODEGA) {
            return cmp(a.destinoDetalle) === cmp(b.destinoDetalle);
        }
        return a.tipo === b.tipo;
    }

    /* ---------- Idempotencia y escritura ---------- */

    /* Clave de idempotencia: bomba + destino + minuto del movimiento.
       Incluye el minuto para que un reintento o un doble toque del MISMO
       movimiento no cree dos filas, sin impedir un traslado legítimo
       posterior al mismo destino. */
    function claveIdempotencia(bomba, ubicacion, iso) {
        var b = cmp(bomba);
        var u = cmp((ubicacion && ubicacion.texto) || "").replace(/[^A-Z0-9]+/g, "-");
        var t = txt(iso).replace(/[^0-9]/g, "").slice(0, 12);
        return "MOVUI-" + b + "-" + u + (t ? "-" + t : "");
    }

    /* Movimientos en vuelo por clave: evita que un doble toque cree dos
       filas mientras la comprobación de idempotencia aún no ve la primera. */
    var enVuelo = Object.create(null);

    function getMovimientoPorClave(clave) {
        var L = listas();
        var lista = L.movimientosBombas || "BomMovimientosBombas";
        if (!txt(clave)) return Promise.resolve(null);
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "ClaveIdempotencia", "Resultado", "TipoOperacion",
                "PosicionClave", "PosicionOrigenClave", "PosicionDestinoClave",
                "DestinoTipo", "DestinoDetalle", "BombaInstalada", "BombaRetirada",
                "FechaEfectiva", "FechaRegistro", "UsuarioResponsable", "Observaciones"])
            .then(function (filas) {
                return (filas || []).filter(function (x) {
                    return txt(x.ClaveIdempotencia) === txt(clave);
                })[0] || null;
            });
    }

    /* Comprueba si otro usuario ya cambió la ubicación entre la lectura y el
       intento de guardar. `antes` es la asignación tal como se leyó. */
    function ubicacionCambio(antes, actual) {
        if (!antes && !actual) return false;
        if (!antes || !actual) return true;
        if (cmp(antes.posicionClave) !== cmp(actual.posicionClave)) return true;
        if (cmp(antes.estacionBombeo) !== cmp(actual.estacionBombeo)) return true;
        if (cmp(antes.destinoTipo) !== cmp(actual.destinoTipo)) return true;
        if (cmp(antes.destinoDetalle) !== cmp(actual.destinoDetalle)) return true;
        return false;
    }

    /* Escribe la ubicación vigente en BomAsignacionesBombas (una fila por
       bomba) y registra el movimiento en BomMovimientosBombas. Devuelve
       { ok, pendiente, movimientoId, error }. NUNCA informa éxito si la
       escritura falló. */
    function guardarMovimiento(entrada) {
        var e = entrada || {};
        var bomba = txt(e.bomba);
        var ubic = e.ubicacion;
        if (!bomba) return Promise.reject(new Error("Falta el código del equipo."));
        if (!ubic || !ubic.tipo) return Promise.reject(new Error("Falta la ubicación de destino."));
        var L = listas();
        var listaAsig = L.asignacionesBombas || "BomAsignacionesBombas";
        var listaMov = L.movimientosBombas || "BomMovimientosBombas";
        var ahora = e.fechaHora ? new Date(e.fechaHora) : new Date();
        var iso = isNaN(ahora.getTime()) ? new Date().toISOString() : ahora.toISOString();
        var clave = e.claveIdempotencia || claveIdempotencia(bomba, ubic, iso);

        /* 0. Candado por clave: dos envíos simultáneos del MISMO movimiento
           (doble toque) comparten la misma promesa. Sin esto, ambos pasaban
           la comprobación de idempotencia antes de que el primero escribiera
           y se creaban dos filas. */
        if (enVuelo[clave]) return enVuelo[clave];
        var ejecucion = guardarInterno(clave);
        enVuelo[clave] = ejecucion;
        ejecucion.then(function () { delete enVuelo[clave]; },
            function () { delete enVuelo[clave]; });
        return ejecucion;

        /* 1. Idempotencia: si ya existe ese movimiento, no se repite. */
        function guardarInterno(clave) {
        return getMovimientoPorClave(clave).then(function (existente) {
            if (existente) {
                return { ok: true, repetido: true, movimientoId: existente.Title || existente.Id || "" };
            }
            /* 2. Relectura de la asignación vigente para detectar cambio
               concurrente. */
            return getAsignaciones().then(function (asig) {
                var actual = asig.filter(function (a) { return cmp(a.bomba) === cmp(bomba); })[0] || null;
                if (ubicacionCambio(e.antes, actual)) {
                    var err = new Error("Otro usuario cambió la ubicación de este equipo. "
                        + "Recarga e intenta de nuevo.");
                    err.codigo = "CONCURRENCIA";
                    throw err;
                }
                /* 3. Cabecera del movimiento (append-only). */
                var titulo = "MOVUI-" + iso.replace(/[-:T.Z]/g, "").slice(0, 14)
                    + "-" + bomba;
                var cabecera = {
                    Title: titulo,
                    ClaveIdempotencia: clave,
                    TipoOperacion: "Traslado",
                    PosicionClave: ubic.clavePosicion || "",
                    PosicionOrigenClave: e.origiPosicionClave || "",
                    PosicionDestinoClave: ubic.clavePosicion || "",
                    BombaInstalada: bomba,
                    DestinoTipo: ubic.destinoTipo || "",
                    DestinoDetalle: ubic.destinoDetalle || "",
                    MotivoDescripcion: e.motivo || "",
                    Observaciones: txt(e.observaciones),
                    UsuarioResponsable: txt(e.usuario),
                    Resultado: "Pendiente",
                    DetalleResultado: "",
                    FechaEfectiva: iso,
                    FechaRegistro: new Date().toISOString(),
                    Tajo: ubic.tajo || "",
                    LineaId: ubic.linea || "",
                    Nivel: ubic.nivel || "",
                    EstacionBombeo: ubic.estacionBombeo || ""
                };
                return api().crearItemBombeo(listaMov, cabecera).then(function (r) {
                    var movId = r && r.Id ? r.Id : 0;
                    /* 4. Actualizar la asignación vigente (una fila por bomba). */
                    var datosAsig = {
                        Bomba: bomba,
                        PosicionClave: ubic.clavePosicion || "",
                        EstacionBombeo: ubic.estacionBombeo || "",
                        DestinoTipo: ubic.tipo === TIPOS_UBICACION.TAJO ? "" : (ubic.destinoTipo || ""),
                        DestinoDetalle: ubic.tipo === TIPOS_UBICACION.TAJO ? "" : (ubic.destinoDetalle || ""),
                        MovimientoVigenteId: titulo,
                        FechaEfectiva: iso
                    };
                    if (ubic.tipo === TIPOS_UBICACION.TAJO) {
                        datosAsig.CondicionActual = actual ? actual.condicion : "";
                    }
                    var guardarAsig = actual
                        ? api().actualizarItemBombeo(listaAsig, actual.id, datosAsig).then(function () { return actual.id; })
                        : api().crearItemBombeo(listaAsig, Object.assign({ Title: bomba }, datosAsig)).then(function (n) { return n && n.Id ? n.Id : 0; });
                    return guardarAsig.then(function () {
                        /* 5. Verificación por relectura. */
                        return api().getListItemsResiliente(listaAsig,
                            ["Id", "Bomba", "PosicionClave", "EstacionBombeo", "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId"])
                            .then(function (filas) {
                                var leida = (filas || []).filter(function (x) { return cmp(x.Bomba) === cmp(bomba); })[0] || null;
                                var coincide = !!leida
                                    && cmp(leida.PosicionClave) === cmp(ubic.clavePosicion || "")
                                    && cmp(leida.DestinoDetalle) === cmp(ubic.tipo === TIPOS_UBICACION.TAJO ? "" : (ubic.destinoDetalle || ""))
                                    && cmp(leida.DestinoTipo) === cmp(ubic.tipo === TIPOS_UBICACION.TAJO ? "" : (ubic.destinoTipo || ""));
                                if (!coincide) {
                                    var err = new Error("La ubicación no quedó guardada (la relectura no coincide).");
                                    err.codigo = "NO_CONFIRMADO";
                                    throw err;
                                }
                                return { ok: true, movimientoId: titulo, asignacionId: leida.Id || 0, confirmado: true };
                            });
                    });
                });
            });
        }).catch(function (error) {
            /* Sólo se reporta fallo: la cola offline y el reintento viven en
               la vista, no aquí. */
            return { ok: false, error: String((error && error.message) || error) };
        });
        }
    }

    /* Historial de movimientos de ubicación de un equipo. */
    function getHistorialMovimientos(bomba) {
        var L = listas();
        var lista = L.movimientosBombas || "BomMovimientosBombas";
        var b = cmp(bomba);
        if (!b) return Promise.resolve([]);
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "ClaveIdempotencia", "TipoOperacion", "PosicionClave",
                "PosicionOrigenClave", "PosicionDestinoClave", "BombaInstalada", "BombaRetirada",
                "DestinoTipo", "DestinoDetalle", "Observaciones", "UsuarioResponsable",
                "Resultado", "FechaEfectiva", "FechaRegistro", "Tajo", "LineaId", "Nivel"])
            .then(function (filas) {
                return (filas || []).filter(function (f) {
                    return cmp(f.BombaInstalada) === b || cmp(f.BombaRetirada) === b;
                }).sort(function (x, y) {
                    var a = txt(x.FechaEfectiva || x.FechaRegistro), c = txt(y.FechaEfectiva || y.FechaRegistro);
                    return c.localeCompare(a);
                });
            });
    }

    root.UbicacionFisica = {
        TIPOS_UBICACION: TIPOS_UBICACION,
        ETIQUETA_TIPO: ETIQUETA_TIPO,
        catalogoTalleres: catalogoTalleres,
        catalogoBodegas: catalogoBodegas,
        invalidar: invalidar,
        getPosiciones: getPosiciones,
        getAsignaciones: getAsignaciones,
        getMaestros: getMaestros,
        buscarEquipos: buscarEquipos,
        resolverEquipo: resolverEquipo,
        resumenUbicacionCorto: resumenUbicacionCorto,
        construirUbicacion: construirUbicacion,
        ubicacionIgual: ubicacionIgual,
        claveIdempotencia: claveIdempotencia,
        getMovimientoPorClave: getMovimientoPorClave,
        ubicacionCambio: ubicacionCambio,
        guardarMovimiento: guardarMovimiento,
        getHistorialMovimientos: getHistorialMovimientos
    };
})(typeof window !== "undefined" ? window : globalThis);
