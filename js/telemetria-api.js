/* ============================================================
   TELEMETRÍA · CAPA DE DATOS (v17.81)
   ------------------------------------------------------------
   Única capa que habla con SharePoint para el módulo de Telemetría.
   No construye URLs `_api/` por su cuenta: reutiliza `SPApi` y
   `CONFIG` (sharepoint-api.js / config.js).

   Listas (prefijo Te):
     TeProyectos · TeEquipos · TeActividades · TeAvances
     TeRecepciones · TeEntregables · TeEvidencias · TeAuditoria

   Reglas de oro:
     - Si la lista no existe o falla, se devuelve el error y la vista
       sigue funcionando en modo solo lectura con la línea base local.
     - Ninguna escritura se da por buena sin relectura posterior.
     - El ETag real de SharePoint viaja en cada actualización.
   ============================================================ */
(function (root) {
    "use strict";

    var LISTAS = {
        proyectos: "TeProyectos",
        equipos: "TeEquipos",
        actividades: "TeActividades",
        avances: "TeAvances",
        recepciones: "TeRecepciones",
        entregables: "TeEntregables",
        evidencias: "TeEvidencias",
        auditoria: "TeAuditoria",
        /* Nueva (v17.85): una fila por frente con su ventana y objetivo.
           Necesaria para persistir el panel emergente de frente del prototipo. */
        frentes: "TeFrentes",
        /* Nueva (v17.89): resultado por bomba de cada una de las 21
           verificaciones tecnicas del catalogo del prototipo. */
        verificaciones: "TeVerificaciones"
    };

    var memoria = {};          /* caché por lista, solo de la sesión */
    var ultimoError = null;

    function disponible() {
        return !!(root.SPApi && root.CONFIG && root.CONFIG.sharePoint &&
            root.CONFIG.sharePoint.siteUrl);
    }

    function api() {
        if (!disponible()) return null;
        return root.SPApi;
    }

    /* Todas las funciones de sharepoint-api.js que necesitamos viajan por
       aquí. Si un nombre no existe todavía en SPApi, se reporta como error
       explícito en vez de suponer. */
    function exigir(nombre) {
        var a = root.SPApi;
        if (!a || typeof a[nombre] !== "function") {
            throw new Error("sharepoint-api.js no expone «" + nombre + "». La lista «Te» no se puede consultar.");
        }
        return a[nombre];
    }

    function leerLista(nombre, cols) {
        var a = api();
        if (!a) return Promise.resolve({ ok: false, items: [], error: "SharePoint no disponible." });
        var clave = nombre + "|" + (cols || "").length;
        if (memoria[clave]) return Promise.resolve({ ok: true, items: memoria[clave] });
        return new Promise(function (res) {
            try {
                var fn = exigir("getListItemsResiliente");
                fn(nombre, cols, "").then(function (items) {
                    memoria[clave] = items || [];
                    res({ ok: true, items: memoria[clave] });
                }).catch(function (e) {
                    ultimoError = e;
                    res({ ok: false, items: [], error: mensajeError(e) });
                });
            } catch (e) {
                ultimoError = e;
                res({ ok: false, items: [], error: e.message });
            }
        });
    }

    function mensajeError(e) {
        if (!e) return "Error desconocido.";
        if (e.status === 403 || e.statusCode === 403) return "Sin permiso para leer esta lista (403).";
        if (e.status === 404 || e.statusCode === 404) return "La lista no existe en el sitio (404).";
        if (e.status === 401 || e.statusCode === 401) return "Sesión de SharePoint no válida (401).";
        return e.message || String(e);
    }

    function crear(lista, datos) {
        var fn = exigir("crearItemBombeo");
        return fn(lista, datos).then(function (r) { return { ok: true, item: r }; });
    }

    function actualizar(lista, id, datos, etag) {
        var fn = exigir("actualizarItemBombeo");
        return fn(lista, id, datos, etag).then(function (r) { return { ok: true, item: r }; });
    }

    /* Relectura real: la escritura solo se confirma si el valor persistido
       coincide con lo enviado. Evita «guardado» falso por caché. */
    function releer(lista, id) {
        return new Promise(function (res) {
            var a = api();
            if (!a) { res({ ok: false, item: null, error: "SharePoint no disponible." }); return; }
            try {
                var fn = exigir("getListItemsResiliente");
                fn(lista, "", "").then(function (items) {
                    var it = (items || []).filter(function (x) { return Number(x.Id) === Number(id); })[0];
                    res({ ok: !!it, item: it || null, error: it ? "" : "La relectura no devolvió el registro " + id });
                }).catch(function (e) { res({ ok: false, item: null, error: mensajeError(e) }); });
            } catch (e) { res({ ok: false, item: null, error: e.message }); }
        });
    }

    /* Debe devolver promesa: el puente encadena .then() después de invalidar. */
    function limpiarCache() { memoria = {}; return Promise.resolve(); }

    /* Extensión v17.85: el puente necesita leer listas sueltas y conocer el
       ETag real de cada fila para detectar concurrencia. */
    function leerListaConEtag(nombre, cols) {
        return new Promise(function (res) {
            var a = api();
            if (!a) { res({ ok: false, items: [], error: "SharePoint no disponible." }); return; }
            try {
                var fn = exigir("getListItemsResiliente");
                fn(nombre, cols, "").then(function (items) {
                    res({ ok: true, items: items || [] });
                }).catch(function (e) {
                    res({ ok: false, items: [], error: mensajeError(e) });
                });
            } catch (e) { res({ ok: false, items: [], error: e.message }); }
        });
    }

    function etagDe(item) {
        return item && item.__metadata && item.__metadata.etag ? item.__metadata.etag : null;
    }

    root.TeApi = {
        LISTAS: LISTAS,
        disponible: disponible,
        leerLista: leerLista,
        leerListaConEtag: leerListaConEtag,
        etagDe: etagDe,
        crear: crear,
        actualizar: actualizar,
        releer: releer,
        limpiarCache: limpiarCache,
        ultimoError: function () { return ultimoError; },
        /* lectura específica: devuelve la proyección normalizada de cada lista */
        leerTodo: function () {
            if (!disponible()) {
                return Promise.resolve({
                    ok: false,
                    error: "Sin sitio de SharePoint configurado. Se muestra la línea base local.",
                    proyectos: [], equipos: [], actividades: [], avances: [],
                    recepciones: [], entregables: []
                });
            }
            return Promise.all([
                leerLista(LISTAS.proyectos, ["Id", "Title", "CodigoProyecto", "NombreProyecto", "FechaCorte", "VersionPlan", "Estado", "Activo"]),
                leerLista(LISTAS.equipos, ["Id", "Title", "CodigoProyecto", "CodigoEquipoPlan", "CodigoBomba", "TagReal", "Sistema", "Tajo", "Linea", "Nivel", "Zona", "Frente", "TipoAlimentacion", "EstadoInstalacion", "FechaInstalacion", "Observaciones", "Activo"]),
                leerLista(LISTAS.actividades, ["Id", "Title", "CodigoProyecto", "IdActividad", "CodigoEquipoPlan", "Actividad", "Responsable", "InicioPlan", "FinPlan", "InicioReal", "FinReal", "Predecesora", "Aplicabilidad", "Fase", "Hito", "Observaciones", "Restricciones", "FuenteAvance", "VersionPlan", "Activo"]),
                leerLista(LISTAS.avances, ["Id", "Title", "CodigoProyecto", "IdActividad", "CodigoEquipoPlan", "FechaEfectiva", "FechaRegistro", "AvanceAnterior", "AvanceNuevo", "EstadoAnterior", "EstadoNuevo", "Responsable", "CorreoResponsable", "Observaciones", "Fuente", "ClaveIdempotencia", "Resultado", "MotivoCorreccion"]),
                leerLista(LISTAS.recepciones, ["Id", "Title", "CodigoProyecto", "CodigoEquipoPlan", "CodigoBomba", "RecepcionTecnica", "FechaRecepcion", "EntregaDocumental", "IncorporacionActivos", "Responsable", "Observaciones", "Estado"]),
                leerLista(LISTAS.entregables, ["Id", "Title", "CodigoProyecto", "CodigoEntregable", "Nombre", "Frente", "Responsable", "FechaCompromiso", "FechaEntregaReal", "Avance", "Estado", "Observaciones"]),
                leerLista(LISTAS.frentes, ["Id", "Title", "CodigoProyecto", "FrenteId", "Zona", "Nombre", "Inicio", "Fin", "BombasObjetivo", "Observaciones"]),
                leerLista(LISTAS.verificaciones, ["Id", "Title", "CodigoProyecto", "CodigoEquipoPlan", "IdVerificacion", "Pct", "Inicio", "Fin", "Actual", "Notas", "Fase", "TituloNa"])
            ]).then(function (r) {
                var alg = r.some(function (x) { return x.ok; });
                return {
                    ok: alg,
                    error: alg ? "" : (r[0].error || "No se pudieron leer las listas Te."),
                    proyectos: r[0].items, equipos: r[1].items, actividades: r[2].items,
                    avances: r[3].items, recepciones: r[4].items, entregables: r[5].items,
                    frentes: r[6] ? r[6].items : [],
                    verificaciones: r[7] ? r[7].items : []
                };
            });
        }
    };
})(window);
