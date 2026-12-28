/* ============================================================================
   UBICACIÓN FÍSICA DE ACTIVOS DEL SISTEMA DE BOMBEO (v17.55)
   ----------------------------------------------------------------------------
   Capa de DATOS, independiente de la vista «Reportar movimiento».

   SEIS CATEGORÍAS DE DESTINO (definidas por el usuario, en este orden):
     1. Taller de bombas       → taller o sede de bombas
     2. Taller de reconstrucción → taller de reconstrucción
     3. Patio de preservación  → patio y sector
     4. Estación de bombeo     → tajo, línea, nivel y posición (BomEstaciones)
     5. Mina                   → zona o tajo y referencia física
     6. Bodega                 → bodega y ubicación interna, si existe

   FUENTES (SharePoint es la verdad; nada inventado):
     · BomActivos             inventario maestro y su `Ubicacion`/`Referencia`
                              (de ahí salen los catálogos de talleres, patios,
                              bodegas y referencias de mina).
     · BomEstaciones          estaciones de bombeo con Tajo, LineaId, Nivel,
                              EstacionBombeo y ClavePosicion.
     · BomTajos               tajos y su Zona (zona/tajo para Mina).
     · BomAsignacionesBombas  ubicación vigente por bomba.
     · BomMovimientosBombas   registro de movimientos (idempotencia).

   MAPEO AL ESQUEMA DE SHAREPOINT (sin cambios de esquema):
     BomAsignacionesBombas.DestinoTipo  → "Taller" | "Almacen" | "Otra linea o posicion" | "Sin asignacion"
     BomAsignacionesBombas.DestinoDetalle → el detalle legible ("K4", "Patio K5 · Sector A", ...)
     BomAsignacionesBombas.PosicionClave/EstacionBombeo → solo Estación de bombeo
     BomMovimientosBombas.Tajo/LineaId/Nivel/EstacionBombeo → estación de bombeo
     BomMovimientosBombas.DestinoTipo/DestinoDetalle → categoría y detalle

   REGLAS
     · Un traslado de UBICACIÓN no cambia horas, estado operativo, montaje ni
       desmontaje.
     · Si el catálogo de una categoría está vacío, la categoría se muestra pero
       el destino no puede confirmarse.
     · No hay «Otro»: las seis categorías son las únicas admitidas.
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
    function listas() { return ((root.CONFIG || {}).sharePoint || {}).lists || {}; }

    /* ---------- Las seis categorías (orden fijo) ---------- */
    var CATEGORIAS = [
        { id: "taller-bombas",  etiqueta: "Taller de bombas",         destinoTipo: "Taller",
          detalle: "taller de bombas" },
        { id: "taller-recon",   etiqueta: "Taller de reconstrucción", destinoTipo: "Taller",
          detalle: "taller de reconstrucción" },
        { id: "patio",          etiqueta: "Patio de preservación",    destinoTipo: "Taller",
          detalle: "patio de preservación" },
        { id: "estacion",       etiqueta: "Estación de bombeo",       destinoTipo: "Otra linea o posicion",
          detalle: "estación de bombeo" },
        { id: "mina",           etiqueta: "Mina",                     destinoTipo: "Otra linea o posicion",
          detalle: "mina" },
        { id: "bodega",         etiqueta: "Bodega",                   destinoTipo: "Almacen",
          detalle: "bodega" }
    ];

    function categoriaPorId(id) {
        var k = cmp(id);
        return CATEGORIAS.filter(function (c) { return c.id === id || cmp(c.etiqueta) === k; })[0] || null;
    }

    /* ---------- Caché de catálogos ---------- */
    var cache = { maestros: null, posiciones: null, asignaciones: null, tajos: null };

    function invalidar() {
        cache.maestros = null; cache.posiciones = null;
        cache.asignaciones = null; cache.tajos = null;
    }

    function getMaestros() {
        if (cache.maestros) return Promise.resolve(cache.maestros);
        var L = listas();
        var lista = L.activos || "BomActivos";
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "Bomba", "Estacion", "Linea", "Posicion", "Ubicacion",
                "Referencia", "EstadoBomba", "ModeloBomba", "Motor", "TipoMotor",
                "Activo", "TieneEstacion", "Flota", "ClaseEstacion",
                "DescripcionEstacion", "FechaMovimiento", "UltimaAccion",
                "LineaUltimoMovimiento", "PosicionUltimoMovimiento"])
            .then(function (filas) {
                cache.maestros = (filas || []).map(function (f) {
                    /* Los 19 activos sin estación (TieneEstacion=false) traen
                       en `Bomba` un estado («DO», «DI») y el código real en
                       `Referencia` o en `Title` («BOMBA-5000128»). Se
                       normaliza aquí para que el buscador y el guardado usen
                       siempre el código del equipo. */
                    var tieneEst = f.TieneEstacion !== false;
                    var nombreBomba = txt(f.Bomba);
                    var refCodigo = txt(f.Referencia);
                    var tituloCodigo = txt(f.Title).replace(/^BOMBA-/i, "");
                    var esEstado = /^(DO|DI|N\/A|)$/i.test(nombreBomba);
                    var codigo = tieneEst
                        ? (nombreBomba || tituloCodigo)
                        : (esCodigoTexto(refCodigo) ? refCodigo
                            : (esCodigoTexto(tituloCodigo) ? tituloCodigo : nombreBomba));
                    if (!codigo) return null;
                    return {
                        bomba: codigo,
                        estacion: txt(f.Estacion),
                        linea: txt(f.Linea),
                        posicion: txt(f.Posicion),
                        ubicacion: txt(f.Ubicacion),
                        referencia: tieneEst
                            ? txt(f.Referencia)
                            : (esCodigoTexto(refCodigo) ? "" : refCodigo),
                        estadoBomba: txt(f.EstadoBomba) || (esEstado ? nombreBomba : ""),
                        modelo: txt(f.ModeloBomba),
                        motor: txt(f.Motor),
                        tipoMotor: txt(f.TipoMotor),
                        activo: f.Activo === true,
                        id: Number(f.Id) || 0,
                        tieneEstacion: tieneEst,
                        flota: txt(f.Flota),
                        claseEstacion: txt(f.ClaseEstacion),
                        descripcion: txt(f.DescripcionEstacion),
                        fechaMovimiento: txt(f.FechaMovimiento),
                        ultimaAccion: txt(f.UltimaAccion),
                        lineaUltimoMov: txt(f.LineaUltimoMovimiento),
                        posicionUltimoMov: txt(f.PosicionUltimoMovimiento)
                    };
                }).filter(function (m) { return m && m.bomba; });
                return cache.maestros;
            });
    }

    function getPosiciones() {
        if (cache.posiciones) return Promise.resolve(cache.posiciones);
        var L = listas();
        var lista = L.estaciones || "BomEstaciones";
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                "Tajo", "LineaId", "Nivel", "Estado", "TipoEstacion"])
            .then(function (filas) {
                cache.posiciones = (filas || []).map(function (f) {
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
                }).filter(function (p) { return p.tajo || p.clavePosicion || p.estacionBombeo; });
                return cache.posiciones;
            });
    }

    function getAsignaciones() {
        if (cache.asignaciones) return Promise.resolve(cache.asignaciones);
        var L = listas();
        var lista = L.asignacionesBombas || "BomAsignacionesBombas";
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "Bomba", "PosicionClave", "EstacionBombeo", "CondicionActual",
                "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva", "Version"])
            .then(function (filas) {
                cache.asignaciones = (filas || []).map(function (f) {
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
                return cache.asignaciones;
            });
    }

    function getTajos() {
        if (cache.tajos) return Promise.resolve(cache.tajos);
        var L = listas();
        var lista = L.tajos || "BomTajos";
        return api().getListItemsResiliente(lista, ["Title", "Nombre", "Zona"])
            .then(function (filas) {
                cache.tajos = (filas || []).map(function (f) {
                    return { title: txt(f.Title), nombre: txt(f.Nombre) || txt(f.Title), zona: txt(f.Zona) };
                }).filter(function (t) { return t.title; });
                return cache.tajos;
            })
            .catch(function () { cache.tajos = []; return []; });
    }

    /* ---------- Clasificación de los catálogos reales ----------
       Se recorre el inventario maestro y se reparte cada `Ubicacion`/
       `Referencia` en su categoría. NO se inventan nombres: sólo los que ya
       existen en los datos.

       K4 / K5 (v17.56): NO se clasifican. K4 aparece únicamente en
       BomAsignacionesBombas (5000230) y BomMovimientosBombas
       (MOV-20261217191258-7759, MOV-20261217191835-4562, ambos
       TipoOperacion=Reemplazo → el equipo retirado queda en «Taller K4»).
       K5 aparece como «PATIO K5» en BomActivos.Referencia de 5000156 y
       5000306. La relación de K4 con mantenimiento, reconstrucción o
       preservación requiere validación operativa, así que NO se ofrecen
       como destino. Se listan aparte en `sinClasificar` para diagnóstico. */
    function catalogoSinClasificar(maestros, asignaciones) {
        var vals = Object.create(null), orden = [];
        function add(v) { var t = txt(v); if (!t) return; var k = t.toUpperCase(); if (vals[k]) return; vals[k] = true; orden.push(t); }
        (asignaciones || []).forEach(function (a) {
            if (txt(a.destinoDetalle) && !/MTTO BOMBAS|RECONSTRUCCION|PATIO|MATERIALES/i.test(a.destinoDetalle)) {
                add(a.destinoDetalle);
            }
        });
        return orden;
    }

    function catalogoDeMaestros(maestros, catId) {
        var vals = Object.create(null);
        var orden = [];
        function add(v) {
            var t = txt(v);
            if (!t) return;
            var k = t.toUpperCase();
            if (vals[k]) return;
            vals[k] = true; orden.push(t);
        }
        (maestros || []).forEach(function (m) {
            var ub = cmp(m.ubicacion);
            var ref = txt(m.referencia);
            /* Los 19 activos sin estación usan `Ubicacion` con el nombre del
               lugar sin el prefijo TALLER («RECONSTRUCCION», «MTTO BOMBAS»).
               Se aceptan esas dos formas para no perder los talleres. */
            var esTaller = ub === "TALLER" || ub === "MTTO BOMBAS" || ub === "RECONSTRUCCION";
            if (catId === "taller-bombas") {
                if (esTaller && (ub === "MTTO BOMBAS" || /MTTO|MANTENIMIENTO|BOMBAS/i.test(ref))) {
                    add(/MTTO|MANTENIMIENTO/i.test(ref) ? ref : (ub === "MTTO BOMBAS" ? m.ubicacion : ref));
                }
            } else if (catId === "taller-recon") {
                if (esTaller && (ub === "RECONSTRUCCION" || /RECONSTRU/i.test(ref))) {
                    add(/RECONSTRU/i.test(ref) ? ref : m.ubicacion);
                }
            } else if (catId === "patio") {
                if (/PATIO/i.test(ref) || /PATIO/i.test(m.ubicacion)) add(ref || m.ubicacion);
            } else if (catId === "bodega") {
                if (ub === "BODEGA" || /BODEGA/i.test(ref)) add(ref || "Bodega");
            } else if (catId === "mina") {
                /* Referencia física fuera de estación: lagunas, embalses,
                   rampas, niveles, tajos… todo lo que el maestro llama
                   `Ubicacion`/`Referencia` y no es taller, patio ni bodega. */
                if (ub && ub !== "TALLER" && ub !== "BODEGA"
                    && !/PATIO/i.test(ref) && !/PATIO/i.test(m.ubicacion)
                    && !/RECONSTRUCC/i.test(ref)) add(m.ubicacion);
            }
        });
        return orden;
    }

    /* Zonas/tajos para la categoría Mina: sólo BomTajos (Title). */
    function catalogoMina(tajos) {
        var vals = Object.create(null), orden = [];
        function add(v) { var t = txt(v); if (!t) return; var k = t.toUpperCase(); if (vals[k]) return; vals[k] = true; orden.push(t); }
        (tajos || []).forEach(function (t) { add(t.title); });
        return orden;
    }

    /* Puntos de referencia de mina: la `Referencia` de los equipos cuya
       `Ubicacion` es un tajo válido de BomTajos y que describen un lugar
       físico (laguna, embalse, rampa, nivel, sumidero…).
       Se excluyen talleres, patios, bodegas y los valores que son códigos
       de bomba (p. ej. «MTTO BOMBAS || 5000237»), que no son ubicaciones. */
    var REF_MINA = /LAGUNA|EMBALSE|RAMPA|NIVEL|SUMIDERO|CASA|PUEBLO|BOOSTER|CLUB|BARRERA|MACUIRA|CALAGUALA/i;
    var NO_MINA = /PATIO|TALLER|BODEGA|RECONSTRUCC|MTTO/i;

    function esCodigoEquipo(v) { return /^\d[\d\-]*$/.test(txt(v)); }

    /* Un valor «parecido a código de equipo»: 5000128, 5000162-1, BOM-37… */
    function esCodigoTexto(v) {
        var t = txt(v);
        return !!t && /^[A-Z0-9][A-Z0-9\-\.]*$/i.test(t) && /\d/.test(t);
    }

    function catalogoReferenciasMina(maestros, tajos) {
        var setTajo = Object.create(null);
        (tajos || []).forEach(function (t) { setTajo[cmp(t.title)] = true; });
        var vals = Object.create(null), orden = [];
        function add(v) { var t = txt(v); if (!t) return; var k = t.toUpperCase(); if (vals[k]) return; vals[k] = true; orden.push(t); }
        (maestros || []).forEach(function (m) {
            var ub = cmp(m.ubicacion), ref = txt(m.referencia);
            if (!ref || esCodigoEquipo(ref)) return;
            if (NO_MINA.test(ref) || NO_MINA.test(m.ubicacion)) return;
            if (!REF_MINA.test(ref)) return;
            if (!setTajo[ub]) return;
            add(ref);
        });
        return orden;
    }

    /* ---------- Búsqueda y resolución de un equipo ---------- */

    function buscarEquipos(texto, limite) {
        var q = cmp(texto);
        var tope = Number(limite) || 30;
        return Promise.all([getMaestros(), getAsignaciones()]).then(function (r) {
            var maestros = r[0], asign = r[1];
            var porBomba = Object.create(null);
            asign.forEach(function (a) { porBomba[cmp(a.bomba)] = a; });
            var out = [];
            maestros.forEach(function (m) {
                var mq = cmp([m.bomba, m.modelo, m.ubicacion, m.referencia].join(" "));
                if (q && mq.indexOf(q) === -1) return;
                var a = porBomba[cmp(m.bomba)];
                var tiene = !!(a && (a.posicionClave || a.destinoDetalle || a.destinoTipo))
                    || !!(txt(m.ubicacion) || txt(m.referencia));
                out.push({
                    bomba: m.bomba,
                    modelo: m.modelo,
                    tipoMotor: m.tipoMotor,
                    tieneUbicacion: tiene,
                    ubicacionResumen: tiene
                        ? resumenUbicacionCorto(a, null)
                            || [txt(m.ubicacion), txt(m.referencia)].filter(Boolean).join(" · ")
                        : "Sin ubicación registrada"
                });
            });
            return out.slice(0, tope);
        });
    }

    /* Resuelve un equipo y su ubicación vigente. Devuelve:
         { equipo, maestro, asignacion, ubicacionActual|null, lecturaOk, errorLectura } */
    function resolverEquipo(codigo) {
        var c = cmp(codigo);
        if (!c) return Promise.resolve(null);
        return Promise.all([getMaestros(), getAsignaciones(), getPosiciones()]).then(function (r) {
            var maestros = r[0], asign = r[1], posiciones = r[2];
            var m = maestros.filter(function (x) {
                return cmp(x.bomba) === c || cmp([x.bomba, x.modelo, x.ubicacion].join(" ")) === c;
            })[0];
            if (!m) {
                var parcial = maestros.filter(function (x) { return cmp(x.bomba).indexOf(c) !== -1; });
                if (parcial.length === 1) m = parcial[0];
            }
            if (!m) return null;
            var a = asign.filter(function (x) { return cmp(x.bomba) === cmp(m.bomba); })[0] || null;
            var ubicActual = ubicacionDeAsignacion(a, posiciones);

            /* Fuentes alternas de ubicación cuando BomAsignacionesBombas no
               tiene fila para el equipo. Sin esto, un equipo que SÍ está
               instalado (BomEstaciones.BombaInstalada/Equipo o
               BomActivos.Ubicacion/Referencia) se mostraba «sin ubicación» y
               permitía una asignación inicial indebida.
               Cada hallazgo conserva su origen para poder auditarlo. */
            var estacion = null;
            if (!ubicActual) {
                estacion = posiciones.filter(function (p) {
                    return cmp(p.bombaInstalada) === cmp(m.bomba) || cmp(p.nombre) === cmp(m.bomba);
                })[0] || null;
            }
            if (estacion) {
                ubicActual = {
                    categoriaId: "estacion",
                    etiqueta: "Estación de bombeo",
                    tajo: estacion.tajo || "",
                    linea: estacion.lineaId || "",
                    nivel: estacion.nivel || "",
                    clavePosicion: estacion.clavePosicion || "",
                    estacionBombeo: estacion.estacionBombeo || "",
                    detalle: [estacion.tajo, estacion.lineaId, estacion.nivel].filter(Boolean).join(" · ")
                        || estacion.nombre || "",
                    texto: [estacion.tajo, estacion.lineaId, estacion.nivel].filter(Boolean).join(" · ")
                        || estacion.nombre || "",
                    origenDato: "BomEstaciones",
                    origenId: estacion.id
                };
            }
            var maestroUbica = null;
            if (!ubicActual && (txt(m.ubicacion) || txt(m.referencia))) {
                maestroUbica = {
                    categoriaId: "",
                    etiqueta: "Inventario maestro",
                    tajo: txt(m.ubicacion),
                    linea: "",
                    nivel: "",
                    clavePosicion: "",
                    estacionBombeo: "",
                    detalle: [txt(m.ubicacion), txt(m.referencia)].filter(Boolean).join(" · "),
                    texto: [txt(m.ubicacion), txt(m.referencia)].filter(Boolean).join(" · "),
                    origenDato: "BomActivos",
                    origenId: m.id || 0
                };
            }

            return {
                maestro: m,
                asignacion: a,
                estacionVigente: estacion,
                ubicacionActual: ubicActual || maestroUbica,
                tieneUbicacion: !!(ubicActual || maestroUbica),
                origenUbicacion: ubicActual ? (ubicActual.origenDato || "BomAsignacionesBombas")
                    : (maestroUbica ? "BomActivos" : ""),
                inconsistencia: !!(estacion && maestroUbica && ubicActual),
                lecturaOk: true
            };
        });
    }

    /* Traduce una asignación a la ubicación normalizada; devuelve null si no
       hay ninguna (ausencia CONFIRMADA de ubicación). */
    function ubicacionDeAsignacion(a, posiciones) {
        if (!a) return null;
        if (a.posicionClave) {
            var pos = (posiciones || []).filter(function (p) {
                return cmp(p.clavePosicion) === cmp(a.posicionClave);
            })[0];
            return {
                categoriaId: "estacion",
                etiqueta: "Estación de bombeo",
                tajo: (pos && pos.tajo) || "",
                linea: (pos && pos.lineaId) || "",
                nivel: (pos && pos.nivel) || "",
                clavePosicion: a.posicionClave,
                estacionBombeo: a.estacionBombeo || (pos && pos.estacionBombeo) || "",
                detalle: [pos && pos.tajo, pos && pos.lineaId, pos && pos.nivel].filter(Boolean).join(" · ")
                    || a.posicionClave,
                destinoTipo: "Otra linea o posicion",
                texto: [pos && pos.tajo, pos && pos.lineaId, pos && pos.nivel].filter(Boolean).join(" · ")
                    || a.posicionClave,
                origenAsignacion: true
            };
        }
        if (!a.destinoTipo && !a.destinoDetalle) return null;
        var dt = cmp(a.destinoTipo);
        var dd = txt(a.destinoDetalle);
        var cat = null;
        if (dt === "TALLER") {
            if (/RECONSTRUCC/i.test(dd)) cat = "taller-recon";
            else if (/PATIO|PRESERVAC/i.test(dd)) cat = "patio";
            else cat = "taller-bombas";
        } else if (dt === "ALMACEN" || /BODEGA/i.test(dd)) {
            cat = "bodega";
        } else if (/^OTRA|^MINA/i.test(dt) || /MINA/i.test(dd)) {
            cat = "mina";
        } else if (/SIN ASIG/i.test(dt)) {
            /* «Sin asignación» no es una de las seis categorías: se trata como
               sin ubicación confirmada, no como destino válido. */
            return null;
        }
        var det = dd || a.destinoTipo;
        return {
            categoriaId: cat || "mina",
            etiqueta: (categoriaPorId(cat) || { etiqueta: a.destinoTipo }).etiqueta,
            tajo: "", linea: "", nivel: "", clavePosicion: "", estacionBombeo: a.estacionBombeo || "",
            detalle: det,
            destinoTipo: a.destinoTipo,
            texto: det,
            origenAsignacion: true
        };
    }

    function resumenUbicacionCorto(a, pos) {
        if (!a) return "";
        if (a.posicionClave) {
            if (pos) return [pos.tajo, pos.lineaId, pos.nivel].filter(Boolean).join(" · ");
            return a.posicionClave;
        }
        if (a.destinoDetalle) return a.destinoDetalle;
        if (a.destinoTipo) {
            var t = cmp(a.destinoTipo);
            if (t === "TALLER") return "En taller";
            if (t === "ALMACEN") return "En bodega";
            if (/SIN ASIG/.test(t)) return "Sin asignación";
            return a.destinoTipo;
        }
        return a.estacionBombeo ? "Estación " + a.estacionBombeo : "";
    }

    /* ---------- Construcción del destino por categoría ---------- */

    /* `datos` trae la categoría elegida y los campos dependientes. Valida que
       los campos correspondan a la categoría y que exista catálogo. */
    function construirDestino(catId, datos) {
        var cat = categoriaPorId(catId);
        if (!cat) return { ok: false, error: "Tipo de ubicación no reconocido.", campo: "categoria" };
        var d = datos || {};
        var ub = {
            categoriaId: cat.id,
            etiqueta: cat.etiqueta,
            destinoTipo: cat.destinoTipo,
            tajo: "", linea: "", nivel: "", clavePosicion: "", estacionBombeo: "",
            detalle: "",
            texto: ""
        };
        if (cat.id === "estacion") {
            ub.tajo = txt(d.tajo);
            ub.linea = txt(d.linea);
            ub.nivel = txt(d.nivel);
            ub.clavePosicion = txt(d.clavePosicion);
            ub.estacionBombeo = txt(d.estacionBombeo);
            var nombre = txt(d.estacionNombre);
            if (!ub.tajo) return { ok: false, error: "Falta el tajo.", campo: "tajo" };
            if (!ub.linea) return { ok: false, error: "Falta la línea.", campo: "linea" };
            if (!ub.nivel && d.permitirSinNivel !== true) {
                return { ok: false, error: "Falta el nivel.", campo: "nivel" };
            }
            if (!ub.clavePosicion && !ub.estacionBombeo && !nombre) {
                return { ok: false, error: "Falta la posición o estación.", campo: "clavePosicion" };
            }
            ub.detalle = ub.clavePosicion
                ? [ub.tajo, ub.linea, ub.nivel].filter(Boolean).join(" · ")
                : (nombre || [ub.tajo, ub.linea, ub.nivel].filter(Boolean).join(" · "));
            ub.estacionNombre = nombre;
            ub.texto = ub.detalle;
        } else if (cat.id === "mina") {
            ub.tajo = txt(d.tajo);
            ub.detalle = txt(d.estacionBombeo || d.detalle);
            if (!ub.tajo) return { ok: false, error: "Falta la zona o tajo.", campo: "tajo" };
            if (!ub.detalle) return { ok: false, error: "Falta el punto de referencia.", campo: "detalle" };
            ub.texto = ub.tajo + " · " + ub.detalle;
        } else if (cat.id === "patio") {
            ub.detalle = txt(d.detalle);
            if (!ub.detalle) return { ok: false, error: "Falta el patio o sector.", campo: "detalle" };
            ub.texto = ub.detalle;
        } else {
            ub.detalle = txt(d.detalle);
            if (!ub.detalle) return { ok: false, error: "Falta la instalación.", campo: "detalle" };
            ub.texto = ub.detalle;
        }
        return { ok: true, ubicacion: ub };
    }

    /* Compara dos ubicaciones normalizadas (destino repetido). */
    function ubicacionIgual(a, b) {
        if (!a || !b) return false;
        if (cmp(a.categoriaId) !== cmp(b.categoriaId)) return false;
        if (cmp(a.clavePosicion) !== cmp(b.clavePosicion)) return false;
        if (cmp(a.tajo) !== cmp(b.tajo)) return false;
        if (cmp(a.linea) !== cmp(b.linea)) return false;
        if (cmp(a.nivel) !== cmp(b.nivel)) return false;
        if (cmp(a.estacionBombeo) !== cmp(b.estacionBombeo)) return false;
        if (cmp(a.detalle) !== cmp(b.detalle)) return false;
        return true;
    }

    /* ---------- Idempotencia y escritura ---------- */

    function claveIdempotencia(bomba, ubicacion, iso) {
        var b = cmp(bomba);
        var u = cmp((ubicacion && ubicacion.texto) || "").replace(/[^A-Z0-9]+/g, "-");
        var t = txt(iso).replace(/[^0-9]/g, "").slice(0, 12);
        return "MOVUI-" + b + "-" + u + (t ? "-" + t : "");
    }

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

    function ubicacionCambio(antes, actual) {
        if (!antes && !actual) return false;
        if (!antes || !actual) return true;
        return cmp(antes.posicionClave) !== cmp(actual.posicionClave)
            || cmp(antes.estacionBombeo) !== cmp(actual.estacionBombeo)
            || cmp(antes.destinoTipo) !== cmp(actual.destinoTipo)
            || cmp(antes.destinoDetalle) !== cmp(actual.destinoDetalle);
    }

    /* Guarda el movimiento. Devuelve { ok, repetido, confirmado, movimientoId,
       error }. Nunca informa éxito si la escritura falló. */
    function guardarMovimiento(entrada) {
        var e = entrada || {};
        var bomba = txt(e.bomba);
        var ubic = e.ubicacion;
        if (!bomba) return Promise.reject(new Error("Falta el código del equipo."));
        if (!ubic || !ubic.categoriaId) return Promise.reject(new Error("Falta la ubicación de destino."));
        var L = listas();
        var listaAsig = L.asignacionesBombas || "BomAsignacionesBombas";
        var listaMov = L.movimientosBombas || "BomMovimientosBombas";
        var ahora = e.fechaHora ? new Date(e.fechaHora) : new Date();
        var iso = isNaN(ahora.getTime()) ? new Date().toISOString() : ahora.toISOString();
        var clave = e.claveIdempotencia || claveIdempotencia(bomba, ubic, iso);

        if (enVuelo[clave]) return enVuelo[clave];
        var ejecucion = guardarInterno(clave);
        enVuelo[clave] = ejecucion;
        ejecucion.then(function () { delete enVuelo[clave]; },
            function () { delete enVuelo[clave]; });
        return ejecucion;

        function guardarInterno(clave) {
            /* PROTECCIÓN v17.57 · FASE A
               Una bomba MONTADA no se puede retirar cambiando sólo su
               ubicación: hay que desmontarla (Defitment) primero. Sin esta
               guarda, `guardarMovimiento` escribía BomAsignacionesBombas sin
               liberar BomEstaciones.BombaInstalada y dejaba la posición
               ocupada por una bomba que ya no está.
               Se comprueba contra BomEstaciones en cada intento (no se confía
               en la caché) y con lectura completa. */
            return bloquearSiMontada(bomba).then(function (bloqueo) {
                if (bloqueo) return bloqueo;
                return getMovimientoPorClave(clave).then(function (existente) {
                    if (existente) {
                        return { ok: existente.Resultado === "Completado", repetido: true,
                            pendienteVerificacion: existente.Resultado !== "Completado",
                            movimientoId: existente.Title || existente.Id || "" };
                    }
                    return getAsignaciones().then(function (asig) {
                        var actual = asig.filter(function (a) { return cmp(a.bomba) === cmp(bomba); })[0] || null;
                        if (ubicacionCambio(e.antes, actual)) {
                            var err = new Error("Otro usuario cambió la ubicación de este equipo. "
                                + "Recarga e intenta de nuevo.");
                            err.codigo = "CONCURRENCIA";
                            throw err;
                        }
                        var titulo = "MOVUI-" + iso.replace(/[-:T.Z]/g, "").slice(0, 14) + "-" + bomba;
                    var cabecera = {
                        Title: titulo,
                        ClaveIdempotencia: clave,
                        TipoOperacion: "Traslado",
                        PosicionClave: ubic.clavePosicion || "",
                        PosicionOrigenClave: e.origenPosicionClave || "",
                        PosicionDestinoClave: ubic.clavePosicion || "",
                        BombaInstalada: bomba,
                        DestinoTipo: ubic.destinoTipo || "",
                        DestinoDetalle: ubic.detalle || "",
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
                    return api().crearItemBombeo(listaMov, cabecera).then(function () {
                        var datosAsig = {
                            Bomba: bomba,
                            PosicionClave: ubic.clavePosicion || "",
                            EstacionBombeo: ubic.estacionBombeo || "",
                            DestinoTipo: ubDestinoTipoAsig(ubic),
                            DestinoDetalle: ubDestinoDetalleAsig(ubic),
                            MovimientoVigenteId: titulo,
                            FechaEfectiva: iso
                        };
                        if (ubic.categoriaId === "estacion") {
                            datosAsig.CondicionActual = actual ? actual.condicion : "";
                        }
                        var guardarAsig = actual
                            ? api().actualizarItemBombeo(listaAsig, actual.id, datosAsig)
                                .then(function () { return actual.id; })
                            : api().crearItemBombeo(listaAsig, Object.assign({ Title: bomba }, datosAsig))
                                .then(function (n) { return n && n.Id ? n.Id : 0; });
                        return guardarAsig.then(function () {
                            return api().getListItemsResiliente(listaAsig,
                                ["Id", "Bomba", "PosicionClave", "EstacionBombeo", "DestinoTipo", "DestinoDetalle"])
                                .then(function (filas) {
                                    var leida = (filas || []).filter(function (x) {
                                        return cmp(x.Bomba) === cmp(bomba);
                                    })[0] || null;
                                    var coincide = !!leida
                                        && cmp(leida.PosicionClave) === cmp(ubic.clavePosicion || "")
                                        && cmp(leida.DestinoTipo) === cmp(ubDestinoTipoAsig(ubic))
                                        && cmp(leida.DestinoDetalle) === cmp(ubDestinoDetalleAsig(ubic));
                                    if (!coincide) {
                                        var e2 = new Error("La ubicación no quedó guardada (la relectura no coincide).");
                                        e2.codigo = "NO_CONFIRMADO";
                                        throw e2;
                                    }
                                    /* CIERRE DEL CICLO (v17.58).
                                       La relectura confirmó la asignación, así
                                       que AHORA se marca el movimiento como
                                       Completado. Antes se devolvía
                                       `confirmado: true` dejando la cabecera
                                       en Resultado="Pendiente": ese estado
                                       fantasma bloqueaba después cualquier
                                       operación sobre el equipo. */
                                    return cerrarMovimiento(titulo, "Verificado por relectura")
                                        .then(function (cierre) {
                                            if (!cierre.ok) {
                                                /* No se puede afirmar éxito si el
                                                   histórico no quedó cerrado. */
                                                return {
                                                    ok: false, pendienteVerificacion: true,
                                                    movimientoId: titulo, asignacionId: leida.Id || 0,
                                                    codigo: "HISTORICO_SIN_CERRAR",
                                                    error: "La ubicación se guardó, pero el histórico "
                                                        + "no quedó en Completado: "
                                                        + (cierre.error || "error al actualizar")
                                                        + ". La operación queda pendiente de verificación."
                                                };
                                            }
                                            return {
                                                ok: true, movimientoId: titulo,
                                                asignacionId: leida.Id || 0, confirmado: true,
                                                resultado: cierre.resultado
                                            };
                                        });
                                });
                        });
                    });
                    });
                });
            }).catch(function (error) {
                return { ok: false, pendienteVerificacion: true,
                    movimientoId: error && error.operacionId,
                    error: String((error && error.message) || error) };
            });
        }
    }

    /* Marca el histórico como Completado DESPUÉS de verificar y comprueba que
       la escritura quedó. Si falla, la operación NO se da por buena. */
    function cerrarMovimiento(titulo, detalle) {
        var L = listas();
        var lista = L.movimientosBombas || "BomMovimientosBombas";
        return api().getListItemsResiliente(lista,
            ["Id", "Title", "ClaveIdempotencia", "Resultado"])
            .then(function (filas) {
                var f = (filas || []).filter(function (x) {
                    return txt(x.Title) === txt(titulo);
                })[0];
                if (!f) {
                    return { ok: false, error: "No se encontró el movimiento " + titulo + "." };
                }
                if (String(f.Resultado || "").toUpperCase() === "COMPLETADO") {
                    return { ok: true, resultado: "Completado", yaEstaba: true };
                }
                return api().actualizarItemBombeo(lista, f.Id, {
                    Resultado: "Completado",
                    DetalleResultado: txt(detalle) || "Verificado por relectura"
                }, f.__etag || "*").then(function () {
                    /* Se comprueba que el histórico quedó actualizado de verdad. */
                    return api().getListItemsResiliente(lista, ["Id", "Title", "Resultado"])
                        .then(function (f2) {
                            var leido = (f2 || []).filter(function (x) {
                                return txt(x.Title) === txt(titulo);
                            })[0];
                            if (!leido || String(leido.Resultado || "").toUpperCase() !== "COMPLETADO") {
                                return { ok: false, error: "La relectura no muestra Completado." };
                            }
                            return { ok: true, resultado: "Completado" };
                        });
                });
            }).catch(function (err) {
                return { ok: false, error: String((err && err.message) || err) };
            });
    }

    /* PROTECCIÓN v17.57 · FASE A
       Bloquea el traslado/ubicación de una bomba que está MONTADA en
       BomEstaciones. Devuelve el objeto de rechazo (con el desmontaje
       precargado) o null si se puede seguir.
       No usa caché: lee BomEstaciones paginada en cada confirmación. */
    function bloquearSiMontada(codigoBomba) {
        var bomba = txt(codigoBomba);
        var L = listas();
        var listaEst = L.estaciones || "BomEstaciones";
        return api().getListItemsResiliente(listaEst,
            ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                "Tajo", "LineaId", "Nivel", "Estado", "Equipo"])
            .then(function (filas) {
                var k = cmp(bomba);
                var montada = (filas || []).filter(function (f) {
                    return cmp(f.BombaInstalada) === k;
                })[0];
                if (!montada) return null;
                return {
                    ok: false, codigo: "BOMBA_MONTADA",
                    error: "La bomba " + bomba + " está montada en la posición "
                        + (txt(montada.ClavePosicion) || ("Id " + montada.Id))
                        + ". Para trasladarla debes desmontarla primero (Defitment).",
                    montaje: {
                        id: Number(montada.Id) || 0,
                        clavePosicion: txt(montada.ClavePosicion),
                        tajo: txt(montada.Tajo),
                        lineaId: txt(montada.LineaId),
                        nivel: txt(montada.Nivel),
                        estacionBombeo: txt(montada.EstacionBombeo),
                        nombre: txt(montada.Nombre) || txt(montada.Title)
                    }
                };
            })
            .catch(function (err) {
                /* Lectura incompleta: no se escribe sin verificar. */
                return {
                    ok: false, codigo: "SIN_VERIFICAR",
                    error: "No se pudo verificar si la bomba está montada: "
                        + ((err && err.message) || err) + ". No se registró nada."
                };
            });
    }

    /* DestinoTipo/DestinoDetalle que entiende el resto de la app:
         · Estación → "Otra linea o posicion" y el detalle legible
         · Taller / Patio → "Taller" y el nombre real del lugar
         · Mina → "Otra linea o posicion" y la referencia física
         · Bodega → "Almacen" y el nombre real de la bodega
       Se conserva la categoría dentro del detalle cuando ayuda a distinguirlo. */
    function ubDestinoTipoAsig(ub) {
        if (!ub) return "";
        if (ub.categoriaId === "estacion") return "Otra linea o posicion";
        if (ub.categoriaId === "mina") return "Otra linea o posicion";
        if (ub.categoriaId === "bodega") return "Almacen";
        return "Taller";
    }
    function ubDestinoDetalleAsig(ub) {
        if (!ub) return "";
        /* Estación con `ClavePosicion` → el vínculo va en PosicionClave y el
           detalle se deja vacío. Estación sin clave (32 de las 38 filas de
           BomEstaciones no la tienen) → el detalle legible es lo único que
           queda en la asignación, así que sí se escribe. */
        if (ub.categoriaId === "estacion") {
            return ub.clavePosicion ? "" : (ub.detalle || ub.texto || "");
        }
        return ub.detalle || ub.texto || "";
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
                    var a1 = txt(x.FechaEfectiva || x.FechaRegistro), c1 = txt(y.FechaEfectiva || y.FechaRegistro);
                    return c1.localeCompare(a1);
                });
            });
    }

    /* Arma los catálogos por categoría para la vista. */
    function getCatalogos() {
        return Promise.all([getMaestros(), getTajos(), getPosiciones(), getAsignaciones()])
            .then(function (r) {
                var maestros = r[0], tajos = r[1], posiciones = r[2];
                var cat = {
                    "taller-bombas": catalogoDeMaestros(maestros, "taller-bombas"),
                    "taller-recon": catalogoDeMaestros(maestros, "taller-recon"),
                    "patio": catalogoDeMaestros(maestros, "patio"),
                    "mina": catalogoMina(tajos),
                    "minaRef": catalogoReferenciasMina(maestros, tajos),
                    "bodega": catalogoDeMaestros(maestros, "bodega")
                };
                var sinClasificar = catalogoSinClasificar(maestros, r[3]);
                /* Estaciones: filas de BomEstaciones con tajo y línea (el nivel
                   puede faltar en 12 de las 64 filas reales). Se incluyen las
                   de tipo `ind` cuando traen línea, para no dejar fuera
                   posiciones existentes. */
                var est = posiciones.filter(function (p) { return p.tajo && p.lineaId; });
                cat.estacion = est;
                return { maestros: maestros, tajos: tajos, posiciones: posiciones, catalogos: cat,
                    sinClasificar: sinClasificar, estacion: est };
            });
    }

    root.UbicacionFisica = {
        CATEGORIAS: CATEGORIAS,
        categoriaPorId: categoriaPorId,
        invalidar: invalidar,
        getMaestros: getMaestros,
        getPosiciones: getPosiciones,
        getAsignaciones: getAsignaciones,
        getTajos: getTajos,
        getCatalogos: getCatalogos,
        buscarEquipos: buscarEquipos,
        resolverEquipo: resolverEquipo,
        resumenUbicacionCorto: resumenUbicacionCorto,
        construirDestino: construirDestino,
        ubicacionIgual: ubicacionIgual,
        claveIdempotencia: claveIdempotencia,
        getMovimientoPorClave: getMovimientoPorClave,
        ubicacionCambio: ubicacionCambio,
        guardarMovimiento: guardarMovimiento,
        getHistorialMovimientos: getHistorialMovimientos
    };
})(typeof window !== "undefined" ? window : globalThis);
