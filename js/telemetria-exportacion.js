/* ============================================================
   TELEMETRÍA · EXPORTACIÓN (v17.81)
   ------------------------------------------------------------
   Exporta un .xlsx REAL (OOXML) usando `XlsxEscritor` (js/xlsx-escritor.js),
   la infraestructura que ya usa el resto de la intranet. No se genera CSV
   renombrado: el binario es un ZIP de hojas válido.

   Hojas exportables:
     · Plan detallado       (una fila por actividad)
     · Cronograma consolidado
     · Avances
     · Equipos
     · Entregables
     · Recepciones
     · Resumen              (indicadores del corte)
   ============================================================ */
(function (root) {
    "use strict";

    function fmtFecha(v) {
        if (!v) return "";
        var p = String(v).slice(0, 10).split("-");
        return p.length === 3 ? p[2] + "/" + p[1] + "/" + p[0] : String(v);
    }

    function hojaPlanDetallado(plan, corte) {
        var filas = [[
            "Zona", "Sistema", "Línea", "Nivel", "Bomba", "ID actividad", "Actividad",
            "Responsable", "Inicio plan", "Fin plan", "Inicio real", "Fin real",
            "Avance (%)", "Avance programado (%)", "Estado", "Días de atraso",
            "Aplicabilidad", "Fase", "Hito", "Predecesoras", "Observaciones"
        ]];
        (plan.pumps || []).forEach(function (p) {
            (p.plan || []).forEach(function (t) {
                filas.push([
                    zonaDe(plan, p), p.system || "", p.line || "", p.level || "", p.code || "",
                    t.id, t.name || "", t.owner || "",
                    fmtFecha(t.start), fmtFecha(t.end), fmtFecha(t.actualStart), fmtFecha(t.actualEnd),
                    t.pct === null || t.pct === undefined ? "" : t.pct,
                    prog(t, corte),
                    root.TeCalc.estadoActividad(t, corte),
                    root.TeCalc.diasAtraso(t, corte),
                    t.na ? "No aplica" : "Aplica",
                    t.phase || "", t.hito || "", t.deps || "", t.notes || ""
                ]);
            });
        });
        return { nombre: "Plan detallado", filas: filas, panel: true, autofiltro: true };
    }

    function prog(t, corte) {
        var v = root.TeCalc.programado(t, corte);
        return v === null ? "" : v;
    }

    function zonaDe(plan, p) {
        var f = (plan.fronts || []).filter(function (x) { return x.id === p.front; })[0];
        return f ? f.zone : "";
    }

    function hojaConsolidado(plan, corte) {
        var filas = [["Zona", "Sistema / frente", "Inicio plan", "Compromiso", "Bombas previstas",
            "Instaladas", "Avance real (%)", "Actividades", "Finalizadas", "Atrasadas"]];
        var porFrente = {};
        (plan.pumps || []).forEach(function (p) {
            var k = p.front;
            if (!porFrente[k]) porFrente[k] = { bombas: 0, instaladas: 0, act: 0, fin: 0, atr: 0 };
            porFrente[k].bombas += 1;
            var r = root.TeCalc.resumenBomba(p, corte);
            if (r.instalada) porFrente[k].instaladas += 1;
            (p.plan || []).forEach(function (t) {
                if (t.na) return;
                porFrente[k].act += 1;
                if (t.pct === 100) porFrente[k].fin += 1;
                if (root.TeCalc.estadoActividad(t, corte) === "Atrasada") porFrente[k].atr += 1;
            });
        });
        (plan.fronts || []).forEach(function (f) {
            var o = porFrente[f.id] || { bombas: 0, instaladas: 0, act: 0, fin: 0, atr: 0 };
            filas.push([
                f.zone, f.name, fmtFecha(f.start), fmtFecha(f.end), o.bombas, o.instaladas,
                o.act ? Math.round(o.fin * 100 / o.act) : 0, o.act, o.fin, o.atr
            ]);
        });
        return { nombre: "Cronograma consolidado", filas: filas, panel: true, autofiltro: true };
    }

    function hojaAvances(avances) {
        var filas = [["Fecha efectiva", "Id actividad", "Bomba", "Avance anterior", "Avance nuevo",
            "Estado anterior", "Estado nuevo", "Responsable", "Observaciones", "Fuente", "Resultado"]];
        (avances || []).forEach(function (a) {
            filas.push([
                fmtFecha(a.FechaEfectiva), a.IdActividad || "", a.CodigoEquipoPlan || "",
                a.AvanceAnterior === null || a.AvanceAnterior === undefined ? "" : a.AvanceAnterior,
                a.AvanceNuevo === null || a.AvanceNuevo === undefined ? "" : a.AvanceNuevo,
                a.EstadoAnterior || "", a.EstadoNuevo || "", a.Responsable || "",
                a.Observaciones || "", a.Fuente || "", a.Resultado || ""
            ]);
        });
        return { nombre: "Avances", filas: filas, panel: true, autofiltro: true };
    }

    function hojaEquipos(plan, corte) {
        var filas = [["Código plan", "Sistema", "Línea", "Nivel", "Zona", "TAG real",
            "Actividades aplicables", "Finalizadas", "Atrasadas", "Avance (%)", "Instalada"]];
        (plan.pumps || []).forEach(function (p) {
            var r = root.TeCalc.resumenBomba(p, corte);
            filas.push([
                p.code, p.system || "", p.line || "", p.level || "", zonaDe(plan, p), p.tag || "",
                r.total, r.finalizadas, r.atrasadas, r.pct, r.instalada ? "Sí" : "No"
            ]);
        });
        return { nombre: "Equipos", filas: filas, panel: true, autofiltro: true };
    }

    function hojaEntregables(entregables) {
        var filas = [["Código", "Nombre", "Frente", "Responsable", "Fecha compromiso",
            "Fecha entrega real", "Avance (%)", "Estado", "Observaciones"]];
        (entregables || []).forEach(function (e) {
            filas.push([
                e.CodigoEntregable || "", e.Nombre || e.Title || "", e.Frente || "",
                e.Responsable || "", fmtFecha(e.FechaCompromiso), fmtFecha(e.FechaEntregaReal),
                e.Avance === null || e.Avance === undefined ? "" : e.Avance,
                e.Estado || "", e.Observaciones || ""
            ]);
        });
        return { nombre: "Entregables", filas: filas, panel: true, autofiltro: true };
    }

    function hojaRecepciones(recepciones) {
        var filas = [["Código bomba", "Recepción técnica", "Fecha recepción", "Entrega documental",
            "Incorporación activos", "Responsable", "Estado", "Observaciones"]];
        (recepciones || []).forEach(function (r) {
            filas.push([
                r.CodigoBomba || r.CodigoEquipoPlan || "", r.RecepcionTecnica || "",
                fmtFecha(r.FechaRecepcion), r.EntregaDocumental || "", r.IncorporacionActivos || "",
                r.Responsable || "", r.Estado || "", r.Observaciones || ""
            ]);
        });
        return { nombre: "Recepciones", filas: filas, panel: true, autofiltro: true };
    }

    function hojaResumen(plan, corte) {
        var i = root.TeCalc.indicadores(plan, corte);
        return {
            nombre: "Resumen",
            filas: [
                ["Indicador", "Valor", "Fecha de corte", fmtFecha(corte)],
                ["Bombas previstas", i.previstas],
                ["Bombas instaladas", i.instaladas],
                ["Bombas pendientes", i.pendientes],
                ["Bombas operativas", i.operativas],
                ["Porcentaje de instalación (%)", i.pctInstalacion],
                ["Actividades", i.actividades],
                ["Actividades aplicables", i.actividadesAplicables],
                ["Finalizadas", i.finalizadas],
                ["En ejecución", i.enEjecucion],
                ["Atrasadas", i.atrasadas],
                ["Sin reporte", i.sinReporte],
                ["Avance real (%)", i.avanceReal],
                ["Avance programado (%)", i.avanceProgramado === null ? "" : i.avanceProgramado],
                ["Desviación (pp)", i.desviacion === null ? "" : i.desviacion]
            ]
        };
    }

    /* `datos` = { plan, corte, avances, entregables, recepciones } */
    function exportar(datos, hojas) {
        if (!root.XlsxEscritor || typeof root.XlsxEscritor.descargar !== "function") {
            throw new Error("xlsx-escritor.js no está cargado en la página.");
        }
        var d = datos || {};
        var plan = d.plan || { pumps: [], fronts: [] };
        var corte = d.corte || root.TeCalc.hoyBogota();
        var disponibles = {
            plan: hojaPlanDetallado(plan, corte),
            consolidado: hojaConsolidado(plan, corte),
            avances: hojaAvances(d.avances),
            equipos: hojaEquipos(plan, corte),
            entregables: hojaEntregables(d.entregables),
            recepciones: hojaRecepciones(d.recepciones),
            resumen: hojaResumen(plan, corte)
        };
        var pedidas = (hojas && hojas.length ? hojas : ["resumen", "plan", "consolidado", "equipos", "entregables", "recepciones", "avances"])
            .map(function (k) { return disponibles[k]; }).filter(Boolean);
        if (!pedidas.length) throw new Error("No hay hojas que exportar.");
        var nombre = d.nombreArchivo || "Telemetria_" + corte.replace(/-/g, "") + ".xlsx";
        root.XlsxEscritor.descargar(nombre, pedidas);
        return { archivo: nombre, hojas: pedidas.map(function (h) { return h.nombre; }) };
    }

    root.TeExport = { exportar: exportar };
})(window);
