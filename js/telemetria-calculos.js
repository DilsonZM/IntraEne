/* ============================================================
   TELEMETRÍA · CÁLCULOS (v17.81)
   ------------------------------------------------------------
   Toda la aritmética del módulo vive aquí: avance por bomba,
   estados, etapas, indicadores, cronograma y carga de trabajo.

   Las fórmulas se conservaron del prototipo original y del Excel
   («Plan instalación telemetría actualizado (1).xlsx»):

     · Una actividad está Finalizada solo si pct === 100 o no aplica.
     · «Atrasada» = fin planificado anterior a la fecha de corte.
     · Avance de una bomba = media simple de sus actividades aplicables.
     · Instalada = TODAS las actividades aplicables al 100 %.
     · Operativa = instalada + etapas de pruebas y visualización completas.
     · Un porcentaje en Excel igual a 1 equivale a 100 %.

   Zona horaria: Colombia (America/Bogota) para «hoy».
   ============================================================ */
(function (root) {
    "use strict";

    var DAY = 86400000;

    function fechaCorta(d) { return d ? String(d).split("-").reverse().join("/") : "—"; }

    function aMs(d) {
        if (!d) return NaN;
        var p = String(d).slice(0, 10).split("-");
        if (p.length !== 3) return NaN;
        return Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
    }

    function hoyBogota() {
        try {
            return new Intl.DateTimeFormat("sv-SE", {
                timeZone: "America/Bogota", year: "numeric", month: "2-digit", day: "2-digit"
            }).format(new Date());
        } catch (e) {
            return new Date().toISOString().slice(0, 10);
        }
    }

    function estadoActividad(t, corte) {
        if (!t) return "Sin reporte";
        if (t.na) return "No aplica";
        if (t.pct === 100) return "Finalizada";
        if (t.end && corte && t.end < corte) return "Atrasada";
        if (t.pct === null || t.pct === undefined) return "Sin reporte";
        return t.pct > 0 ? "En ejecución" : "Pendiente";
    }

    /* Avance programado a la fecha de corte: proporción del rango
       planificado que ya debería haberse consumido. */
    function programado(t, corte) {
        if (!t || !t.start || !t.end || !corte) return null;
        var ini = aMs(t.start), fin = aMs(t.end), c = aMs(corte);
        if (isNaN(ini) || isNaN(fin) || isNaN(c) || fin < ini) return null;
        var v = 100 * (c - ini + DAY) / (fin - ini + DAY);
        return Math.max(0, Math.min(100, Math.round(v)));
    }

    function diasAtraso(t, corte) {
        if (!t || !t.end || t.na) return 0;
        if (t.pct === 100) return 0;
        var fin = aMs(t.end), c = aMs(corte);
        if (isNaN(fin) || isNaN(c) || fin >= c) return 0;
        return Math.round((c - fin) / DAY);
    }

    function avancePct(lista) {
        if (!lista || !lista.length) return 0;
        var v = lista.reduce(function (a, b) { return a + (Number(b.pct) || 0); }, 0);
        return Math.round(v / lista.length);
    }

    /* Agrupa actividades por bomba y calcula sus totales aplicables. */
    function resumenBomba(bomba, corte) {
        var todas = (bomba.plan || []);
        var aplican = todas.filter(function (t) { return !t.na; });
        var finalizadas = aplican.filter(function (t) { return t.pct === 100; });
        var atrasadas = aplican.filter(function (t) { return estadoActividad(t, corte) === "Atrasada"; });
        var pct = avancePct(aplican);
        var completa = aplican.length > 0 && finalizadas.length === aplican.length;
        return {
            total: aplican.length,
            finalizadas: finalizadas.length,
            atrasadas: atrasadas.length,
            pct: pct,
            instalada: completa,
            operativa: completa && estadoFaseCubierta(todas, 8)
        };
    }

    /* Etapa completa si todas sus actividades aplicables están al 100 %. */
    function estadoFaseCubierta(todas, fase) {
        var a = (todas || []).filter(function (t) { return !t.na && Number(t.phase) === fase; });
        return a.length > 0 && a.every(function (t) { return t.pct === 100; });
    }

    function pctListo(n, den) { return den ? Math.round(n * 100 / den) : 0; }

    function indicadores(plan, corte) {
        var bombas = plan.pumps || [];
        var todas = [];
        bombas.forEach(function (p) { (p.plan || []).forEach(function (t) { todas.push(t); }); });
        var aplican = todas.filter(function (t) { return !t.na; });
        var fin = aplican.filter(function (t) { return t.pct === 100; });
        var ejec = aplican.filter(function (t) { return estadoActividad(t, corte) === "En ejecución"; });
        var atr = aplican.filter(function (t) { return estadoActividad(t, corte) === "Atrasada"; });
        var sinRep = aplican.filter(function (t) { return estadoActividad(t, corte) === "Sin reporte"; });
        var instaladas = bombas.filter(function (p) { return resumenBomba(p, corte).instalada; });
        var operativas = bombas.filter(function (p) { return resumenBomba(p, corte).operativa; });
        var avanceReal = avancePct(aplican);
        var prog = aplican.map(function (t) { return programado(t, corte); }).filter(function (x) { return x !== null; });
        var avanceProg = prog.length ? Math.round(prog.reduce(function (a, b) { return a + b; }, 0) / prog.length) : null;
        return {
            previstas: bombas.length,
            instaladas: instaladas.length,
            pendientes: bombas.length - instaladas.length,
            operativas: operativas.length,
            actividades: todas.length,
            actividadesAplicables: aplican.length,
            finalizadas: fin.length,
            enEjecucion: ejec.length,
            atrasadas: atr.length,
            sinReporte: sinRep.length,
            avanceReal: avanceReal,
            avanceProgramado: avanceProg,
            desviacion: avanceProg === null ? null : avanceReal - avanceProg,
            pctInstalacion: pctListo(instaladas.length, bombas.length),
            pctOperativo: pctListo(operativas.length, bombas.length)
        };
    }

    /* Cumplimiento por responsable: % de actividades finalizadas. */
    function porResponsable(plan, corte) {
        var acc = {};
        (plan.pumps || []).forEach(function (p) {
            (p.plan || []).forEach(function (t) {
                if (t.na) return;
                var k = t.owner || "Sin responsable";
                if (!acc[k]) acc[k] = { nombre: k, total: 0, finalizadas: 0, atrasadas: 0 };
                acc[k].total += 1;
                if (t.pct === 100) acc[k].finalizadas += 1;
                if (estadoActividad(t, corte) === "Atrasada") acc[k].atrasadas += 1;
            });
        });
        return Object.keys(acc).map(function (k) {
            var o = acc[k];
            o.pct = o.total ? Math.round(o.finalizadas * 100 / o.total) : 0;
            return o;
        }).sort(function (a, b) { return b.total - a.total; });
    }

    function porSistema(plan, corte) {
        var acc = {};
        (plan.pumps || []).forEach(function (p) {
            var k = p.system || "Sin sistema";
            if (!acc[k]) acc[k] = { sistema: k, bombas: 0, instaladas: 0, actividades: 0, finalizadas: 0, atrasadas: 0, pct: 0 };
            var o = acc[k];
            o.bombas += 1;
            var r = resumenBomba(p, corte);
            if (r.instalada) o.instaladas += 1;
            (p.plan || []).forEach(function (t) {
                if (t.na) return;
                o.actividades += 1;
                if (t.pct === 100) o.finalizadas += 1;
                if (estadoActividad(t, corte) === "Atrasada") o.atrasadas += 1;
            });
        });
        return Object.keys(acc).map(function (k) {
            var o = acc[k];
            o.pct = o.actividades ? Math.round(o.finalizadas * 100 / o.actividades) : 0;
            return o;
        }).sort(function (a, b) { return b.actividades - a.actividades; });
    }

    function porZona(plan, corte) {
        var zonas = {};
        (plan.fronts || []).forEach(function (f) { zonas[f.id] = f.zone; });
        var acc = {};
        (plan.pumps || []).forEach(function (p) {
            var z = zonas[p.front] || "Sin zona";
            if (!acc[z]) acc[z] = { zona: z, bombas: 0, instaladas: 0, pct: 0 };
            acc[z].bombas += 1;
            var r = resumenBomba(p, corte);
            if (r.instalada) acc[z].instaladas += 1;
        });
        return Object.keys(acc).map(function (k) {
            var o = acc[k];
            o.pct = o.bombas ? Math.round(o.instaladas * 100 / o.bombas) : 0;
            return o;
        }).sort(function (a, b) { return b.bombas - a.bombas; });
    }

    /* Carga de trabajo por mes: actividades con inicio planificado dentro
       del mes. Sirve para el balance de carga del módulo. */
    function cargaMensual(plan) {
        var acc = {};
        (plan.pumps || []).forEach(function (p) {
            (p.plan || []).forEach(function (t) {
                if (t.na || !t.start) return;
                var m = String(t.start).slice(0, 7);
                if (!acc[m]) acc[m] = { mes: m, total: 0, finalizadas: 0 };
                acc[m].total += 1;
                if (t.pct === 100) acc[m].finalizadas += 1;
            });
        });
        return Object.keys(acc).sort().map(function (k) { return acc[k]; });
    }

    root.TeCalc = {
        DAY: DAY,
        fechaCorta: fechaCorta,
        aMs: aMs,
        hoyBogota: hoyBogota,
        estadoActividad: estadoActividad,
        programado: programado,
        diasAtraso: diasAtraso,
        avancePct: avancePct,
        resumenBomba: resumenBomba,
        indicadores: indicadores,
        porResponsable: porResponsable,
        porSistema: porSistema,
        porZona: porZona,
        cargaMensual: cargaMensual
    };
})(window);
