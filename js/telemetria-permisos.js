/* ============================================================
   TELEMETRÍA · PERMISOS (v17.81)
   ------------------------------------------------------------
   Reutiliza BomUsers / BomRoles / BomConfig a través de
   `SPApi.getPermisosBombeo()`. NO existe un sistema paralelo.

   Regla única: SOLO el rol Administrador puede escribir en
   Telemetría, y además deben cumplirse TODAS estas condiciones:
       · usuario autenticado
       · usuario activo y listado en BomUsers
       · rol Administrador
       · escritura global habilitada (BomConfig.EscrituraGlobal)
       · el permiso específico del rol (columna BomRoles.Puede*)
       · permisos efectivos de SharePoint (agregar/editar)
   Ante cualquier duda (permiso desconocido o no confirmado) se
   BLOQUEA la escritura.
   ============================================================ */
(function (root) {
    "use strict";

    /* Columnas opcionales de Telemetría en BomRoles. Se interpretan con
       `=== "Sí"` (o "Sí" literal de SharePoint); nunca "No" como verdadero. */
    var COLUMNAS = {
        ver: "PuedeVerTelemetria",
        plan: "PuedeEditarPlanTelemetria",
        avance: "PuedeRegistrarAvanceTelemetria",
        entregables: "PuedeGestionarEntregablesTelemetria",
        recepciones: "PuedeGestionarRecepcionesTelemetria",
        importar: "PuedeImportarTelemetria",
        exportar: "PuedeExportarTelemetria"
    };

    function esSi(v) {
        if (v === true) return true;
        var s = String(v === null || v === undefined ? "" : v).trim().toLowerCase();
        return s === "sí" || s === "si" || s === "true" || s === "1" || s === "verdadero";
    }

    function filaRol(permisos) {
        if (!permisos) return null;
        return permisos.fila ? permisos.fila : null;
    }

    /* Permisos efectivos de Telemetría. `permisos` es el objeto que
       devuelve SPApi.getPermisosBombeo(). */
    function evaluar(permisos) {
        var p = permisos || {};
        var rol = String(p.rol || "");
        var esAdmin = p.esAdmin === true || rol.trim().toLowerCase() === "administrador";
        var activo = p.activo === true;
        var listado = p.listado === true || (p.listado !== false && !!p.fila);
        var escrituraGlobal = p.escrituraGlobal === true;
        var nativo = p.nativo || null;
        var fila = filaRol(p);

        /* Consulta: el rol debe permitirlo o ser administrador. Si la
           columna no existe en BomRoles, se permite la consulta a quien
           tenga rol válido y activo (lectura). */
        var ve = fila ? esSi(fila[COLUMNAS.ver]) : false;
        var consulta = !!p.disponible && activo && listado &&
            (esAdmin || ve || p.soloVista === false || p.soloVista === true);

        var nativoEsc = nativo ? (nativo.editar !== false && nativo.agregar !== false) : true;
        var puedeEscribir = esAdmin && activo && listado && escrituraGlobal && !p.soloVista && nativoEsc;

        function permiso(nombreCol) {
            if (!puedeEscribir) return false;
            if (!fila) return false;
            /* Si la columna existe y no está marcada, no se concede. */
            if (Object.prototype.hasOwnProperty.call(fila, nombreCol)) {
                return esSi(fila[nombreCol]);
            }
            /* Columna inexistente: por defecto, el administrador puede
               editar el plan y registrar avances (comportamiento de la
               configuración inicial autorizada). Para el resto, no. */
            return nombreCol === COLUMNAS.plan || nombreCol === COLUMNAS.avance;
        }

        return {
            disponible: p.disponible !== false,
            rol: rol,
            esAdmin: esAdmin,
            activo: activo,
            soloVista: !puedeEscribir,
            consulta: consulta,
            escribir: puedeEscribir,
            ver: consulta,
            editarPlan: permiso(COLUMNAS.plan),
            registrarAvance: permiso(COLUMNAS.avance),
            entregables: permiso(COLUMNAS.entregables),
            recepciones: permiso(COLUMNAS.recepciones),
            importar: permiso(COLUMNAS.importar),
            exportar: p.disponible !== false,
            recortes: p.recortes || [],
            motivoBloqueo: motivo(p, puedeEscribir, esAdmin, activo, listado, escrituraGlobal, nativo)
        };
    }

    function motivo(p, puedeEscribir, esAdmin, activo, listado, escrituraGlobal, nativo) {
        if (puedeEscribir) return "";
        if (p.disponible === false) return "SharePoint no disponible: escritura bloqueada.";
        if (!listado) return "Tu cuenta no está registrada en BomUsers: solo consulta.";
        if (!activo) return "Tu usuario está inactivo en BomUsers: solo consulta.";
        if (!esAdmin) return "Tu rol («" + (p.rol || "sin rol") + "») es de consulta. Solo Administración puede editar Telemetría.";
        if (!escrituraGlobal) return "La escritura global está desactivada en BomConfig.";
        if (p.soloVista) return "El rol no permite escritura.";
        if (nativo && (nativo.editar === false || nativo.agregar === false)) {
            return "SharePoint no concede permisos efectivos de escritura sobre las listas Te.";
        }
        return "Escritura bloqueada por permisos no confirmados.";
    }

    /* Obtiene y evalúa en un solo paso. */
    function cargar() {
        if (!root.SPApi || typeof root.SPApi.getPermisosBombeo !== "function") {
            return Promise.resolve(evaluar({
                disponible: false,
                rol: "", activo: false, listado: false, escrituraGlobal: false, soloVista: true
            }));
        }
        return root.SPApi.getPermisosBombeo().then(function (p) {
            return evaluar(p);
        }).catch(function (e) {
            return evaluar({
                disponible: false,
                rol: "", activo: false, listado: false, escrituraGlobal: false,
                soloVista: true, recortes: [String((e && e.message) || e)]
            });
        });
    }

    root.TePermisos = {
        COLUMNAS: COLUMNAS,
        evaluar: evaluar,
        cargar: cargar
    };
})(window);
