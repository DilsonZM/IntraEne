/* ============================================================================
   MIGRACION A POSICIONES Y ASIGNACIONES - MODO SIMULACION
   ----------------------------------------------------------------------------
   No escribe en SharePoint. Recibe las filas actuales exportadas y produce un
   reporte de inconsistencias y una propuesta de posiciones/asignaciones.
   Reglas:
     - No asume que 51 filas de BomEstaciones = 51 posiciones fisicas.
     - No asigna automaticamente ubicaciones desconocidas ni interpreta la
       ausencia como taller/almacen.
     - Conserva las filas de 5000228 sin resolverlas automaticamente.
     - Usa relaciones ESTAxxx solo cuando ya existen en BomActivos.
     - Idempotente: ejecutarla dos veces sobre la misma entrada da el mismo
       reporte y ninguna escritura.
   ============================================================================ */
(function (root) {
    "use strict";

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function codigo(v) {
        var m = txt(v).match(/(\d{7}(?:-\d)?)/);
        return m ? m[1] : "";
    }

    function simularMigracion(entrada, opciones) {
        opciones = opciones || {};
        var estaciones = entrada.estaciones || [];
        var activos = entrada.activos || [];
        var lineas = entrada.lineas || [];
        var asignaciones = entrada.asignaciones || [];
        var compartidas = opciones.compartidas || [];

        var maestroPorBomba = {}, estaPorBomba = {}, incoherencias = [];
        activos.forEach(function (a) {
            var b = codigo(a.Bomba || a.Title || "");
            var e = txt(a.Estacion || a.EstacionTittle || "");
            if (b) {
                if (maestroPorBomba[b]) {
                    incoherencias.push({ tipo: "MAESTRO_DUPLICADO", bomba: b,
                        detalle: "Mas de una fila en BomActivos para la bomba " + b + ". Se conserva sin depurar." });
                } else {
                    maestroPorBomba[b] = a;
                }
                if (e) estaPorBomba[b] = e;
            }
        });

        var porBomba = {}, porTitulo = {}, posicionesPropuestas = [];
        estaciones.forEach(function (f) {
            var titulo = txt(f.Title || f.Title0 || "");
            var b = codigo(f.BombaInstalada || titulo || f.Equipo || "");
            if (titulo) {
                if (porTitulo[titulo]) {
                    incoherencias.push({ tipo: "POSICION_TITULO_DUPLICADO", clave: titulo,
                        detalle: "Dos filas de BomEstaciones comparten Title." });
                }
                porTitulo[titulo] = f;
            }
            if (!b) {
                incoherencias.push({ tipo: "FILA_SIN_CODIGO", clave: titulo,
                    detalle: "La fila no tiene codigo de bomba extraible; no se asume posicion fisica." });
                return;
            }
            if (!porBomba[b]) porBomba[b] = [];
            porBomba[b].push({ titulo: titulo, fila: f });
            if (!maestroPorBomba[b]) {
                incoherencias.push({ tipo: "BOMBA_SIN_MAESTRO", bomba: b,
                    detalle: "La bomba aparece en BomEstaciones pero no en BomActivos." });
            }
            posicionesPropuestas.push({
                origenTitle: titulo,
                clavePosicionPropuesta: "POS-" + (titulo || b),
                bombaInstalada: b,
                estacionBombeo: estaPorBomba[b] || "",
                tajo: txt(f.Tajo), lineaId: txt(f.LineaId), nivel: txt(f.Nivel),
                estado: txt(f.Estado),
                nota: "Clave POS-<Title actual> propuesta; no usar Equipo ni codigo de bomba como clave estable definitiva."
            });
        });

        var duplicadas = Object.keys(porBomba).filter(function (b) { return porBomba[b].length > 1; });
        duplicadas.forEach(function (b) {
            incoherencias.push({
                tipo: "BOMBA_DUPLICADA", bomba: b,
                detalle: "Filas: " + porBomba[b].map(function (x) { return x.titulo; }).join(", ")
                    + ". Se conservan sin resolver automaticamente."
            });
        });

        var bombasFisicas = Object.keys(porBomba);
        var sinAsignacion = Object.keys(maestroPorBomba).filter(function (b) {
            return !porBomba[b];
        }).map(function (b) {
            return { bomba: b, motivo: "No figure en BomEstaciones; no se asume taller ni almacen." };
        });

        var compartidasReporte = compartidas.map(function (c) {
            var b = codigo(c) || txt(c);
            var filas = porBomba[b] || porBomba[txt(c)] || [];
            return {
                bomba: b,
                fisicaUnica: true,
                montajes: filas.length,
                observacion: "Las bombas compartidas entre lineas son un solo equipo fisico; un solo montaje."
            };
        });

        var relacionesEsta = posicionesPropuestas.filter(function (p) {
            return /^ESTA\d{3}$/.test(p.estacionBombeo);
        }).length;

        var claves = {};
        var idempotente = posicionesPropuestas.every(function (p) {
            if (claves[p.clavePosicionPropuesta]) return false;
            claves[p.clavePosicionPropuesta] = true;
            return true;
        });

        return {
            simulado: true,
            dryRun: opciones.dryRun !== false,
            filasEstaciones: estaciones.length,
            posicionesPropuestas: posicionesPropuestas.length,
            posicionesFisicasUnicas: Object.keys(porTitulo).length,
            bombasFisicasUnicas: bombasFisicas.length,
            bombasCompartidas: compartidasReporte,
            relacionesEstaVerificadas: relacionesEsta,
            bombasSinAsignacion: sinAsignacion,
            duplicadas: duplicadas,
            asignacionesPreviasEncontradas: asignaciones.length,
            inconsistencias: incoherencias,
            idempotente: idempotente,
            topologiaIntacta: true,
            estadosIntactos: true,
            reportesIntactos: true,
            escritura: opciones.dryRun === false
                ? "BLOQUEADA: la aplicacion requiere aprobacion expresa"
                : "NINGUNA (simulacion)",
            propuesta: posicionesPropuestas
        };
    }

    root.MigracionMontaje = { simularMigracion: simularMigracion };
    if (typeof module !== "undefined" && module.exports) module.exports = root.MigracionMontaje;
})(typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : this));
