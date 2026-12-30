/* ============================================================================
   GESTIÓN INTEGRAL DE FLOTA — vista (v17.64)
   ----------------------------------------------------------------------------
   Réplica de las cinco secciones del prototipo del cliente dentro de
   Estado-Activos.aspx, conectada a los datos reales de SharePoint.

   · NO escribe en SharePoint. Las operaciones físicas y técnicas las sigue
     ejecutando Reportar-Movimiento.aspx (motor único) y se abren desde aquí
     con el equipo precargado y retorno seguro.
   · La ficha individual reutiliza la trazabilidad ya existente
     (`EstadoActivos.abrirFicha`), sin duplicar los cuatro ejes.
   · Exportación XLSX real por sección con `XlsxEscritor`.
   ============================================================================ */
(function (root) {
    "use strict";

    function $(s, c) { return (c || document).querySelector(s); }
    function txt(v) { return String(v == null ? "" : v).trim(); }
    function esc(v) {
        return String(v == null ? "" : v).replace(/[&<>"']/g, function (c) {
            return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" })[c];
        });
    }
    function cmp(s) {
        var t = txt(s);
        if (t.normalize) t = t.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        return t.toUpperCase().replace(/\s+/g, " ").trim();
    }
    var SIN_DATO = "Sin información suficiente";
    function fmt(n) {
        if (n == null || !isFinite(n)) return SIN_DATO;
        try { return Number(n).toLocaleString("es-CO"); } catch (e) { return String(n); }
    }
    /* Fecha local de Colombia con el mismo formateador de la ficha. */
    function fechaCol(iso) {
        if (root.EstadoActivos && root.EstadoActivos._fechaCol) {
            return root.EstadoActivos._fechaCol(iso);
        }
        return txt(iso);
    }
    function pct(n) {
        if (n == null || !isFinite(n)) return SIN_DATO;
        try {
            return Number(n).toLocaleString("es-CO",
                { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + "%";
        } catch (e) { return n + "%"; }
    }

    /* ---------- Iconos (Lucide, licencia ISC) ----------------------------- */
    var ICONOS = {
        "layout-dashboard": [["rect", { width: "7", height: "9", x: "3", y: "3", rx: "1" }],
            ["rect", { width: "7", height: "5", x: "14", y: "3", rx: "1" }],
            ["rect", { width: "7", height: "9", x: "14", y: "12", rx: "1" }],
            ["rect", { width: "7", height: "5", x: "3", y: "16", rx: "1" }]],
        "database": [["ellipse", { cx: "12", cy: "5", rx: "9", ry: "3" }],
            ["path", { d: "M3 5V19A9 3 0 0 0 21 19V5" }],
            ["path", { d: "M3 12A9 3 0 0 0 21 12" }]],
        "arrow-right-left": [["path", { d: "m16 3 4 4-4 4" }], ["path", { d: "M20 7H4" }],
            ["path", { d: "m8 21-4-4 4-4" }], ["path", { d: "M4 17h16" }]],
        "map-pin": [["path", { d: "M20 10c0 4.993-5.539 10.193-7.399 11.799a1 1 0 0 1-1.202 0C9.539 20.193 4 14.993 4 10a8 8 0 0 1 16 0" }],
            ["circle", { cx: "12", cy: "10", r: "3" }]],
        "wrench": [["path", { d: "M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.106-3.105c.32-.322.863-.22.983.218a6 6 0 0 1-8.259 7.057l-7.91 7.91a1 1 0 0 1-2.999-3l7.91-7.91a6 6 0 0 1 7.057-8.259c.438.12.54.662.219.984z" }]],
        "info": [["circle", { cx: "12", cy: "12", r: "10" }], ["path", { d: "M12 16v-4" }],
            ["path", { d: "M12 8h.01" }]],
        "shield-check": [["path", { d: "M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z" }],
            ["path", { d: "m9 12 2 2 4-4" }]],
        "warehouse": [["path", { d: "M18 21V10a1 1 0 0 0-1-1H7a1 1 0 0 0-1 1v11" }],
            ["path", { d: "M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V8a2 2 0 0 1 1.132-1.803l7.95-3.974a2 2 0 0 1 1.837 0l7.948 3.974A2 2 0 0 1 22 8z" }],
            ["path", { d: "M6 13h12" }], ["path", { d: "M6 17h12" }]],
        "factory": [["path", { d: "M12 16h.01" }], ["path", { d: "M16 16h.01" }],
            ["path", { d: "M3 19a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V8.5a.5.5 0 0 0-.769-.422l-4.462 2.844A.5.5 0 0 1 15 10.5v-2a.5.5 0 0 0-.769-.422L9.77 10.922A.5.5 0 0 1 9 10.5V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2z" }],
            ["path", { d: "M8 16h.01" }]],
        "alert-triangle": [["path", { d: "m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3" }],
            ["path", { d: "M12 9v4" }], ["path", { d: "M12 17h.01" }]],
        "truck": [["path", { d: "M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2" }],
            ["path", { d: "M15 18H9" }],
            ["path", { d: "M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14" }],
            ["circle", { cx: "17", cy: "18", r: "2" }], ["circle", { cx: "7", cy: "18", r: "2" }]],
        "clipboard-list": [["rect", { width: "8", height: "4", x: "8", y: "2", rx: "1", ry: "1" }],
            ["path", { d: "M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2" }],
            ["path", { d: "M12 11h4" }], ["path", { d: "M12 16h4" }],
            ["path", { d: "M8 11h.01" }], ["path", { d: "M8 16h.01" }]],
        "check-circle": [["path", { d: "M21.801 10A10 10 0 1 1 17 3.335" }],
            ["path", { d: "m9 11 3 3L22 4" }]],
        "package-check": [["path", { d: "M12 22V12" }], ["path", { d: "m16 17 2 2 4-4" }],
            ["path", { d: "M21 11.127V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.729l7 4a2 2 0 0 0 2 .001l1.32-.753" }],
            ["path", { d: "M3.29 7 12 12l8.71-5" }], ["path", { d: "m7.5 4.27 8.997 5.148" }]],
        "check": [["path", { d: "M20 6 9 17l-5-5" }]]
    };

    function icono(nombre, attrs) {
        var nodos = ICONOS[nombre];
        if (!nodos) return "";
        var a = attrs || {};
        var att = ["width='" + (a.width || 17) + "'", "height='" + (a.height || 17) + "'",
            "viewBox='0 0 24 24'", "fill='none'", "stroke='currentColor'",
            "stroke-width='2'", "stroke-linecap='round'", "stroke-linejoin='round'",
            "aria-hidden='true'"].join(" ");
        return "<svg " + att + ">" + nodos.map(function (n) {
            return "<" + n[0] + " " + Object.keys(n[1]).map(function (k) {
                return k + "='" + n[1][k] + "'";
            }).join(" ") + "/>";
        }).join("") + "</svg>";
    }

    /* ---------- Estado ---------------------------------------------------- */
    var ui = {
        listo: false,
        cargando: false,
        error: "",
        activos: [],
        datos: null,
        casos: [],
        vista: "down",
        familia: "Bombas",
        drive: "Todos",
        invFamilia: "Todas",
        invCondicion: "Todas",
        invDrive: "Todos",
        q: "",
        offset: 0,
        ficha: null,
        locFamilia: "Bombas",
        ubicacion: "Todas",
        soloPool: false,
        downFamilia: "Bombas",
        etapa: "Todas",
        casoId: null,
        movId: "",
        modoCampo: false,
        movBomba: "",
        movOperacion: "",
        vistaOrigen: ""
    };

    var F = ["Bombas", "Boosters", "Barcazas", "Torres de llenado", "Trenes de accesorios"];
    var UBIC = ["Taller de bombas", "Patio de preservación", "Bodega", "Mina",
        "Taller de reconstrucción", "Estación de bombeo"];
    var ETAPAS = ["Pendiente de retiro", "Diagnóstico", "En reparación",
        "Pruebas y liberación", "En traslado", "Entregada"];
    /* Etiqueta visible del paso 1: el prototipo muestra «Retiro a taller»
       aunque el filtro lo llame «Pendiente de retiro». */
    var ETAPAS_LABEL = ["Retiro a taller", "Diagnóstico", "En reparación",
        "Pruebas y liberación", "En traslado", "Entregada"];
    var DESTINO_FINAL = "Patio Preservación";
    var ETAPAS_ICONO = ["truck", "clipboard-list", "wrench", "check-circle", "truck", "package-check"];
    var ETAPAS_DESC = [
        "Retiro del activo y envío al taller",
        "Diagnóstico y definición del alcance",
        "Intervención y reparación del activo",
        "Pruebas aprobadas y liberación técnica",
        "Despacho hacia Patio de preservación",
        "Recepción confirmada en Patio de preservación"
    ];

    function FC() { return root.FlotaCore || {}; }

    /* ---------- Carga ----------------------------------------------------- */
    function cargar() {
        if (ui.cargando) return Promise.resolve();
        ui.cargando = true;
        ui.error = "";
        return root.EstadoActivos.cargar().then(function () {
            return new Promise(function (res) { setTimeout(res, 60); });
        }).then(function () {
            var e = root.EstadoActivos._ui();
            ui.datos = e.datos;
            ui.activos = (e.fichas || []).map(function (f) { return FC().activoDe(f, e.datos); });
            ui.casos = ui.activos.filter(FC().esCasoSeguimiento).map(FC().casoRecuperacion);
            ui.cargando = false;
            ui.listo = true;
            pintar();
        }).catch(function (err) {
            ui.cargando = false;
            ui.error = String((err && err.message) || err);
            pintar();
        });
    }

    /* ---------- Piezas comunes ------------------------------------------- */
    function badge(t, c) {
        return "<span class='badge " + (c || "") + "'>" + esc(t) + "</span>";
    }
    /* En tabla, el texto largo se muestra como insignia corta y se conserva
       el literal completo en el atributo title. */
    function canal(valor) {
        if (valor == null || !isFinite(valor)) {
            return badge("Sin información suficiente", "warn");
        }
        return badge(valor.toFixed(1).replace(".", ",") + " %",
            valor >= 90 ? "good" : (valor < 50 ? "bad" : ""));
    }
    function boton(texto, accion, valor, clase) {
        return "<button type='button' class='" + (clase || "btn") + "' data-fa='" + accion
            + "' data-fv='" + esc(valor == null ? "" : valor) + "'>" + esc(texto) + "</button>";
    }
    function enlaceBoton(texto, href, clase) {
        return "<a class='" + (clase || "btn") + "' href='" + esc(href) + "'>" + esc(texto) + "</a>";
    }
    function cabecera(titulo, sub, acciones) {
        return "<div class='section-head'><div><h2>" + titulo + "</h2><p class='sub'>" + sub
            + "</p></div>" + (acciones || "") + "</div>";
    }
    function metrica(etiqueta, valor, sub, clase) {
        var v = valor == null ? "" : String(valor);
        var esTexto = v.length > 8 || /Sin información/i.test(v);
        var cls = [clase || "", esTexto ? (v === SIN_DATO ? "is-pend" : "is-txt") : ""]
            .filter(Boolean).join(" ");
        return "<div class='metric'><div class='metric-label'>" + esc(etiqueta)
            + "</div><div class='metric-value " + cls + "'>" + esc(v)
            + "</div><div class='metric-sub'>" + esc(sub || "") + "</div></div>";
    }
    function panel(titulo, cuerpo, extra) {
        return "<section class='panel'><div class='panel-head'><h3>" + titulo + "</h3>"
            + (extra || "") + "</div>" + cuerpo + "</section>";
    }
    function barra(valor, segundo) {
        var ancho = function (v) {
            if (v == null) return 0;
            return Math.min(100, Math.max(0, Number(v)));
        };
        return "<div class='bar' role='img' aria-label='" + esc(pct(valor)) + "'>"
            + "<span style='width:" + ancho(valor) + "%'></span>"
            + (segundo !== null && segundo !== undefined
                ? "<span class='down-fill' style='width:" + ancho(segundo) + "%'></span>" : "")
            + "</div>";
    }
    function tabla(cabeceras, filas, vacio) {
        return "<div class='table-wrap'><table><thead><tr>"
            + cabeceras.map(function (h) { return "<th>" + h + "</th>"; }).join("")
            + "</tr></thead><tbody>"
            + (filas.length ? filas.join("")
                : "<tr><td colspan='" + cabeceras.length + "' class='empty'>"
                    + esc(vacio || "No hay registros con estos filtros") + "</td></tr>")
            + "</tbody></table></div>";
    }
    function celda(x, clase) { return "<td class='" + (clase || "") + "'>" + x + "</td>"; }

    function selectorFamilia(clave, valor, conTodas) {
        var ops = conTodas ? ["Todas"].concat(F) : F;
        return "<select aria-label='Familia de activos' data-fs='" + clave + "'>"
            + ops.map(function (v) {
                var pend = v !== "Todas" && !FC().familiaDisponible(v);
                return "<option" + (cmp(valor) === cmp(v) ? " selected" : "") + ">"
                    + esc(v) + (pend ? " (pendiente)" : "") + "</option>";
            }).join("") + "</select>";
    }
    function familiasPendientes() {
        return F.filter(function (f) { return !FC().familiaDisponible(f); });
    }

    /* ============================ 1. ESTADO DE FLOTA ====================== */
    function vistaEstado() {
        var deFamilia = ui.activos.filter(function (x) { return cmp(x.familia) === cmp(ui.familia); });
        var a = deFamilia;
        var m = FC().medir(a);
        var oferta = null;   /* No existe BomMetasFlota: sin oferta configurada. */
        var comp = FC().cumplimientoOferta(m.aptos, oferta);
        var brecha = FC().brechaOferta(m.aptos, oferta);
        var pendientes = familiasPendientes();

        var botonesFamilia = "<div class='familytabs' aria-label='Seleccionar flota'>"
            + F.map(function (f) {
                return "<button type='button' data-fa='familia' data-fv='" + esc(f) + "' aria-pressed='"
                    + (cmp(ui.familia) === cmp(f) ? "true" : "false") + "'>" + esc(f) + "</button>";
            }).join("") + "</div>";

        var porAccionamiento = "";
        if (cmp(ui.familia) === "BOMBAS") {
            var drives = ["Diésel", "Eléctrica"];
            porAccionamiento = panel("Disponibilidad por accionamiento",
                "<div class='split'>" + drives.map(function (d) {
                    var sub = a.filter(function (x) { return cmp(x.drive) === cmp(d); });
                    var mm = FC().medir(sub);
                    return "<button type='button' class='drivebutton' data-fa='drive' data-fv='" + esc(d)
                        + "' aria-pressed='" + (cmp(ui.drive) === cmp(d) ? "true" : "false") + "'>"
                        + "<div class='drive-title'><span>" + esc(d) + "</span><span class='percent'>"
                        + esc(pct(mm.disponibilidad)) + "</span></div>"
                        + barra(mm.disponibilidad, mm.disponibilidad == null ? null : 100 - mm.disponibilidad)
                        + "<div class='legend'><span>" + mm.aptos + " aptos / " + mm.elegibles
                        + " elegibles</span><span>" + mm.down + " DOWN</span></div>"
                        + "<div class='sub'>Sin oferta configurada · cobertura de condición: "
                        + esc(pct(mm.cobertura)) + "</div></button>";
                }).join("") + "</div>");
        }

        var modelos = {};
        a.filter(function (x) { return cmp(ui.drive) === "TODOS" || cmp(x.drive) === cmp(ui.drive); })
            .forEach(function (x) {
                var etq = FC().etiquetaModelo(x.modelo);
                var k = cmp(etq);
                if (!modelos[k]) modelos[k] = { modelo: etq, drive: x.drive, items: [] };
                modelos[k].items.push(x);
            });
        var filasModelo = Object.keys(modelos).sort().map(function (k) {
            var g = modelos[k], mm = FC().medir(g.items);
            return "<tr>" + celda(boton(g.modelo + (g.drive !== "(sin clasificar)" ? " · " + g.drive : ""),
                "modelo", g.modelo + "|" + g.drive, "linkbtn"))
                + celda(mm.total, "num") + celda(mm.aptos, "num good")
                + celda(mm.down, "num bad") + celda(canal(mm.disponibilidad), "num")
                + celda("—", "num")
                + celda(badge("Sin oferta"), "num") + "</tr>";
        });

        var filasFamilia = F.map(function (f) {
            var mm = FC().medir(ui.activos.filter(function (x) { return cmp(x.familia) === cmp(f); }));
            if (!FC().familiaDisponible(f)) {
                return "<tr>" + celda(boton(f, "familia", f, "linkbtn"))
                    + celda("—", "num") + celda("—", "num") + celda("—", "num")
                    + celda(badge("Pendiente de integración"), "num") + "</tr>";
            }
            return "<tr>" + celda(boton(f, "familia", f, "linkbtn"))
                + celda(fmt(mm.total), "num") + celda(fmt(mm.aptos), "num")
                + celda(fmt(mm.down), "num bad")
                + celda(canal(mm.disponibilidad), "num")
                + "</tr>";
        });

        return cabecera("Estado de flota",
            "Visión consolidada, disponibilidad técnica y cumplimiento de la oferta",
            boton("Exportar a Excel", "exportar", "estado"))
            + botonesFamilia
            + (pendientes.length && cmp(ui.familia) !== "BOMBAS"
                ? "<div class='pending-note'>" + icono("info") + " La familia <strong>" + esc(ui.familia)
                + "</strong> no tiene listas propias en el sitio: información pendiente de integración. "
                + "No se fabrican identificadores ni cantidades.</div>"
                : "")
            + "<div class='metric-grid'>"
            + metrica("Flota total", fmt(m.total), fmt(m.instalados) + " instalados · "
                + fmt(m.noInstalados) + " no instalados")
            + metrica("Disponibilidad técnica", pct(m.disponibilidad),
                fmt(m.aptos) + " aptos de " + fmt(m.elegibles) + " elegibles", "good")
            + metrica("Activos DOWN", fmt(m.down), "Requieren gestión", "bad")
            + metrica("Cumplimiento oferta", comp == null ? "Sin información suficiente" : pct(comp),
                oferta == null ? "Sin oferta vigente configurada" : (m.aptos + " reales / " + oferta + " ofertados"),
                comp == null ? "" : (comp >= 100 ? "good" : "bad"))
            + "</div>"
            + "<div class='strip'><span><strong class='good'>" + m.poolLibre
            + "</strong> pool libre</span><span><strong>" + m.poolTotal
            + "</strong> en patio de preservación</span>"
            + "<span><strong class='" + (brecha == null ? "" : (brecha >= 0 ? "good" : "bad")) + "'>"
            + (brecha == null ? "Sin información suficiente" : (brecha > 0 ? "+" : "") + brecha)
            + "</strong> brecha de oferta</span>"
            + "<span><strong>" + m.sinCondicion + "</strong> sin condición confirmada</span></div>"
            + porAccionamiento
            + panel("Disponibilidad por modelo",
                tabla(["Modelo", "Total", "Aptos", "DOWN", "Disp. %", "Oferta", "Cumpl."], filasModelo),
                cmp(ui.drive) !== "TODOS" ? boton("Ver todos", "drive", "Todos", "btn smallbtn")
                    : "<small>Selecciona un modelo para ver los activos</small>")
            + panel("Resumen por familia de activos",
                tabla(["Familia", "Total", "Aptos", "DOWN", "Disp. %"], filasFamilia))
            + "<p class='notice'>Disponibilidad técnica = activos técnicamente aptos / flota elegible × 100. "
            + "La elegibilidad exige condición técnica confirmada: no se asume que un equipo por no estar "
            + "DOWN sea apto. La oferta vigente requiere <code>BomMetasFlota</code> (pendiente de aprobación).</p>";
    }

    /* ============================ 2. INVENTARIO =========================== */
    function esTodas(v) { return cmp(v) === "TODAS" || cmp(v) === "TODOS"; }
    function activosInventario() {
        return ui.activos.filter(function (x) {
            return (esTodas(ui.invFamilia) || cmp(x.familia) === cmp(ui.invFamilia))
                && (esTodas(ui.invCondicion) || cmp(x.condicion) === cmp(ui.invCondicion))
                && (esTodas(ui.invDrive) || cmp(x.drive) === cmp(ui.invDrive))
                && (!ui.q || cmp([x.codigo, x.modelo, x.drive, x.ubicacion, x.estacion].join(" "))
                    .indexOf(cmp(ui.q)) !== -1);
        });
    }
    function vistaInventario() {
        var a = activosInventario();
        var pag = a.slice(ui.offset, ui.offset + 7);
        var filas = pag.map(function (x) {
            return "<tr>" + celda(boton(x.codigo, "detalle", x.codigo, "linkbtn"))
                + celda(esc(x.modelo || "—") + (x.drive ? "<div class='sub'>" + esc(x.drive) + "</div>" : ""))
                + celda(badge(x.down ? "DOWN" : (x.condicionTexto || "Sin información suficiente"),
                    x.down ? "bad" : (x.condicionApto === true ? "good" : "")))
                + celda(esc(x.ubicacion || "Sin ubicación registrada"))
                + celda(x.instalada ? "Instalada" : (x.repuesto ? "Repuesto en estación" : "No instalada"))
                + celda(boton("Ver ficha", "detalle", x.codigo, "btn smallbtn")) + "</tr>";
        });
        var ficha = ui.ficha ? panel("Ficha de activo", fichaHtml(ui.ficha),
            boton("Cerrar ficha", "cerrarDetalle", "", "btn smallbtn")) : "";
        var condiciones = [""].concat(
            (root.EventosCondicion && root.EventosCondicion.CONDICIONES) || []);
        var selCond = "<select aria-label='Condición' data-fs='invCondicion'>"
            + ["Todas"].concat(condiciones.filter(Boolean)).map(function (v) {
                var etq = v === "Todas" ? "Todas" : v;
                return "<option" + (cmp(ui.invCondicion) === cmp(etq) ? " selected" : "") + ">"
                    + esc(etq) + "</option>";
            }).join("") + "</select>";
        var selDrive = "<select aria-label='Accionamiento' data-fs='invDrive'>"
            + ["Todos", "Diésel", "Eléctrica", "(sin clasificar)"].map(function (v) {
                return "<option" + (cmp(ui.invDrive) === cmp(v) ? " selected" : "") + ">"
                    + esc(v) + "</option>";
            }).join("") + "</select>";
        return cabecera("Inventario maestro",
            "Registro individual, características técnicas y configuración de cada activo",
            boton("Exportar a Excel", "exportar", "inventario"))
            + "<form class='filters' id='flota-inv-form'>" + selectorFamilia("invFamilia", ui.invFamilia, true)
            + selCond + selDrive
            + "<div class='bs-campo'>"
            + "<svg class='bs-lupa' viewBox='0 0 24 24' fill='none' stroke='currentColor'"
            + " stroke-width='1.9' stroke-linecap='round' stroke-linejoin='round'"
            + " aria-hidden='true' focusable='false'>"
            + "<path d='M17 10a7 7 0 1 1-14 0 7 7 0 0 1 14 0ZM15 15l6 6'/></svg>"
            + "<input class='bs-input' name='q' id='flota-inv-q' type='text' inputmode='search'"
            + " enterkeyhint='search' value='" + esc(ui.q) + "'"
            + " placeholder='Buscar por código, modelo o ubicación'"
            + " aria-label='Buscar activo' autocomplete='off' autocapitalize='off'"
            + " spellcheck='false'>"
            + "<button type='button' class='bs-x' id='flota-inv-x'"
            + " aria-label='Limpiar búsqueda'" + (ui.q ? "" : " hidden") + ">"
            + "<svg viewBox='0 0 24 24' fill='none' stroke='currentColor'"
            + " stroke-width='2' stroke-linecap='round' aria-hidden='true'>"
            + "<path d='M6 6l12 12M18 6L6 18'/></svg></button>"
            + "</div>"
            + "<button class='btn primary' type='submit'>Buscar</button></form>"
            + panel("Inventario de activos",
                tabla(["Código", "Modelo", "Condición", "Ubicación", "Situación", ""], filas)
                + "<div class='pager'><span>" + (a.length ? (ui.offset + 1) + "–"
                    + Math.min(ui.offset + 7, a.length) : "0") + " de " + a.length + " activos</span><div>"
                + "<button class='btn smallbtn' data-fa='prev'" + (ui.offset === 0 ? " disabled" : "")
                + ">Anterior</button> <button class='btn smallbtn' data-fa='next'"
                + (ui.offset + 7 >= a.length ? " disabled" : "") + ">Siguiente</button></div></div>")
            + ficha;
    }
    function fichaHtml(x) {
        var f = x.ficha || {};
        var filas = [
            ["Código", x.codigo], ["Familia", x.familia], ["Modelo", x.modelo || "—"],
            ["Fabricante", x.fabricante || SIN_DATO], ["Accionamiento", x.drive],
            ["Ubicación", x.ubicacion || "Sin ubicación registrada"],
            ["Situación de montaje", x.situacionMontaje],
            ["Asignación", x.asignacion || "Sin asignación"],
            ["Orden de trabajo", FC().ultimaOt(f.eventosCondicion) || "—"],
            ["Etapa de gestión", (f.condicionVigente && f.condicionVigente.tipoEvento) || "—"],
            ["Responsable", (f.condicionVigente && f.condicionVigente.responsable) || "—"],
            ["Fecha de actualización", fechaCol(f.condicionVigente && f.condicionVigente.fechaEfectiva) || "—"]
        ];
        return "<div class='detail-title'><strong>" + esc(x.codigo) + " · " + esc(x.modelo || "—")
            + "</strong>" + badge(x.down ? "DOWN" : (x.condicionTexto || "Sin información suficiente"),
                x.down ? "bad" : (x.condicionApto === true ? "good" : "")) + "</div>"
            + "<div class='info-grid'>" + filas.map(function (p) {
                return "<div><span>" + esc(p[0]) + "</span><strong>" + esc(p[1] || "—") + "</strong></div>";
            }).join("") + "</div>"
            + "<div class='strip' style='margin-top:12px;margin-bottom:0'>"
            + "<span>Los cuatro ejes (ubicación, condición, montaje y estado operativo) se consultan "
            + "en la trazabilidad del activo.</span>"
            + boton("Ver trazabilidad", "trazabilidad", x.codigo, "btn smallbtn primary")
            + enlaceBoton("Reportar movimiento",
                "Reportar-Movimiento.aspx?bomba=" + encodeURIComponent(x.codigo)
                + "&retorno=" + encodeURIComponent("Estado-Activos.aspx?vista=inventario"),
                "btn smallbtn") + "</div>";
    }

    /* ============================ 3. MOVIMIENTOS ==========================
       El formulario COMPLETO (buscador, situación, acciones, destino, revisión,
       historial y condición técnica) es el componente real de
       reportar-movimiento.js montado dentro de este panel. No se redirige a otra
       página ni se duplica el motor: los botones de la sección lo montan y las
       acciones de escritura siguen siendo las de MovimientoComandos. */
    function vistaMovimientos() {
        return cabecera("Registro de movimientos",
            "Captura de cambios de ubicación, instalación y condición técnica",
            boton("Exportar a Excel", "exportar", "movimientos"))
            + "<div id='rm-host' class='rm-host'></div>";
    }
    function usuarioActual() {
        var p = (root.EstadoActivos && root.EstadoActivos._ui().permiso) || {};
        return (p.usuario && p.usuario.Title) || "Usuario de la sesión";
    }

    /* ---------- Montaje / desmontaje del componente de movimientos -------- */
    function montarMovimientos() {
        if (ui.vista !== "movimientos") return;
        var host = $("#rm-host");
        var RM = root.ReportarMovimiento;
        var HTML = root.MovimientoFormHTML;
        if (!host || !RM || !HTML) return;
        if (host.getAttribute("data-montado") === "1") return;   /* ya montado */
        host.innerHTML = HTML.html();
        host.setAttribute("data-montado", "1");
        /* `ReportarMovimiento.montar` tolera contenedor; las opciones llevan
           el código de bomba (si venía en la URL) y la operación sugerida. */
        RM.montar(host, {
            bomba: ui.movBomba,
            operacion: ui.movOperacion,
            retorno: ui.vistaOrigen === "down" ? "down" : "",
            onConfirmado: function () {
                /* Tras confirmar se refresca la flota; si la operación se abrió
                   desde Recuperación DOWN, se vuelve a ella y se repinta con
                   los datos reevaluados. */
                cargar().then(function () {
                    if (ui.vistaOrigen === "down") {
                        ui.vista = "down";
                        ui.casoId = ui.movBomba || ui.casoId;
                        ui.vistaOrigen = "";
                        aplicarTitulo();
                        pintar();
                    }
                });
            }
        });
    }
    function desmontarMovimientos() {
        var host = $("#rm-host");
        if (host && host.getAttribute("data-montado") === "1") {
            if (root.ReportarMovimiento && root.ReportarMovimiento.desmontar) {
                root.ReportarMovimiento.desmontar();
            }
            host.innerHTML = "";
            host.removeAttribute("data-montado");
        }
    }

    /* ============================ 4. UBICACIÓN Y POOL ===================== */
    function vistaUbicaciones() {
        var a = ui.activos.filter(function (x) { return cmp(x.familia) === cmp(ui.locFamilia); });
        var m = FC().medir(a);
        var filtrados = a.filter(function (x) {
            return (cmp(ui.ubicacion) === "TODAS" || cmp(x.ubicacion) === cmp(ui.ubicacion))
                && (!ui.soloPool || x.pool);
        });
        var iconosLoc = ["wrench", "shield-check", "warehouse", "map-pin", "factory", "wrench"];
        var tarjetas = UBIC.map(function (l, i) {
            var v = a.filter(function (x) { return cmp(x.ubicacion) === cmp(l); });
            return "<button type='button' class='loc' data-fa='ubicacion' data-fv='" + esc(l)
                + "' aria-pressed='" + (cmp(ui.ubicacion) === cmp(l) ? "true" : "false") + "'>"
                + "<div class='loc-top'>" + icono(iconosLoc[i] || "map-pin", { width: 22, height: 22 })
                + "<strong class='n'>" + v.length + "</strong></div>"
                + "<div class='title'>" + esc(l) + "</div>"
                + "<div class='sub'><span class='good'>" + v.filter(function (x) { return x.condicionApto === true; }).length
                + " aptos</span> · <span class='bad'>" + v.filter(function (x) { return x.down; }).length
                + " DOWN</span> · " + v.filter(function (x) { return x.condicionApto === null; }).length
                + " sin condición</div></button>";
        }).join("");
        var objetivo = null;   /* BomConfig no tiene objetivo de pool. */
        var brecha = FC().brechaPool(m.poolLibre, objetivo);
        var filas = filtrados.slice(0, 12).map(function (x) {
            return "<tr>" + celda(boton(x.codigo, "detalle", x.codigo, "linkbtn"))
                + celda(esc(x.modelo || "—"))
                + celda(esc(x.ubicacion || "Sin ubicación registrada")
                    + (x.pendiente ? "<div class='sub'>Con movimiento pendiente</div>" : ""))
                + celda(badge(x.down ? "DOWN" : x.condicionTexto,
                    x.down ? "bad" : (x.condicionApto === true ? "good" : "")))
                + celda(esc(x.pool ? "Pool libre" : (x.bloqueosPool.length ? x.bloqueosPool[0] : "Sin asignación")))
                + "</tr>";
        });
        return cabecera("Ubicación y pool",
            "Inventario físico por lugar de acopio y reserva disponible",
            boton("Exportar a Excel", "exportar", "ubicaciones"))
            + "<div class='filters'>" + selectorFamilia("locFamilia", ui.locFamilia, false)
            + boton("Ver todas las ubicaciones", "todasUbic", "", "btn")
            + boton(ui.soloPool ? "Mostrar todos en patio" : "Consultar pool", "pool", "",
                "btn" + (ui.soloPool ? " primary" : "")) + "</div>"
            + "<div class='location-grid'>" + tarjetas + "</div>"
            + "<section class='panel pool-panel'><div class='panel-head'><div>"
            + "<h3>Pool · Patio de preservación</h3><p class='sub'>Única ubicación habilitada para la reserva</p>"
            + "</div>" + boton("Ver activos del pool", "pool", "", "btn smallbtn") + "</div>"
            + "<div class='metric-grid'>"
            + metrica("Pool total", fmt(m.poolTotal), "Equipos en el patio")
            + metrica("Pool libre", fmt(m.poolLibre), "Aptos y sin bloqueo", "good")
            + metrica("Reservados", "Sin información suficiente", "Requiere BomReservasPool")
            + metrica("Brecha de pool", brecha == null ? "Sin información suficiente" : fmt(brecha),
                objetivo == null ? "Objetivo de pool sin configurar" : "Objetivo: " + objetivo,
                brecha == null ? "" : (brecha >= 0 ? "good" : "bad"))
            + "</div></section>"
            + (a.filter(function (x) { return x.down && cmp(x.ubicacion) === "MINA"; }).length
                ? "<div class='warning-strip'>" + icono("alert-triangle") + "<strong>"
                + a.filter(function (x) { return x.down && cmp(x.ubicacion) === "MINA"; }).length
                + " DOWN en mina</strong> · Pendientes de retiro a taller</div>" : "")
            + "<p class='notice'>Un activo sólo cuenta como pool libre si está en patio, no montado, "
            + "sin DOWN, con liberación técnica verificable, sin movimiento pendiente y sin reserva. "
            + "Un traslado al patio no incorpora automáticamente al pool.</p>"
            + panel((ui.soloPool ? "Activos del pool" : "Inventario físico") + " · "
                + esc(ui.ubicacion === "Todas" ? "Todas las ubicaciones" : ui.ubicacion),
                tabla(["Código", "Modelo", "Ubicación", "Condición", "Asignación"], filas)
                + "<div class='foot'>Mostrando " + Math.min(12, filtrados.length) + " de "
                + filtrados.length + " activos.</div>");
    }

    /* ============================ 5. RECUPERACIÓN DOWN ==================== */
    function vistaDown() {
        var a = ui.casos.filter(function (c) { return cmp(c.familia) === cmp(ui.downFamilia); });
        var filtrados = a.filter(function (c) { return cmp(ui.etapa) === "TODAS" || c.etapa === ui.etapa; });
        var sel = filtrados.filter(function (c) { return c.id === ui.casoId; })[0]
            || filtrados.filter(function (c) { return c.etapa === "En reparación"; })[0]
            || filtrados[0] || null;
        var downs = a.filter(function (c) { return c.meetsDown; });
        var enRep = a.filter(function (c) { return c.etapa === "En reparación"; });
        var enTras = a.filter(function (c) { return c.etapa === "En traslado"; });
        var entreg = a.filter(function (c) { return c.etapa === "Entregada"; });

        var botonesEtapa = "<div class='stage-list'>" + ["Todas"].concat(ETAPAS).map(function (st) {
            var n = a.filter(function (c) { return st === "Todas" || c.etapa === st; }).length;
            return "<button type='button' data-fa='etapa' data-fv='" + esc(st) + "' aria-pressed='"
                + (cmp(ui.etapa) === cmp(st) ? "true" : "false") + "'>"
                + esc(st) + " (" + n + ")</button>";
        }).join("") + "</div>";

        var tarjeta = sel ? tarjetaSeguimiento(sel) : "";
        var filas = filtrados.slice(0, 12).map(function (c) {
            return "<tr class='" + (sel && c.id === sel.id ? "selected-row" : "") + "'>"
                + celda(boton(c.id, "caso", c.id, "linkbtn")
                    + "<div class='sub'>" + esc(c.modelo || "—") + "</div>")
                + celda(badge(c.etapa, c.etapa === "Entregada" ? "good"
                    : (c.etapa === "En traslado" ? "" : (c.etapa === "Pendiente de retiro" ? "bad" : "warn"))))
                + celda(esc(c.ubicacion || "Sin ubicación registrada"))
                + celda(esc(c.fechaEntrega || c.eta || "Sin información suficiente")) + "</tr>";
        });

        return cabecera("Recuperación de activos DOWN",
            "Seguimiento de cada equipo desde el retiro hasta su entrega en patio",
            (ui.modoCampo ? "" : boton("Exportar a Excel", "exportar", "down")))
            + "<div class='filters'>" + selectorFamilia("downFamilia", ui.downFamilia, false) + "</div>"
            + "<div class='metric-grid'>"
            + metrica("Activos DOWN", downs.length, "Pendientes de recuperación técnica", "bad")
            + metrica("En reparación", enRep.length, "Intervención en curso", "warn")
            + metrica("En traslado", enTras.length, "Liberados · hacia el patio")
            + metrica("Entregados", entreg.length, "Recepción confirmada", "good")
            + "</div>" + botonesEtapa + tarjeta
            + panel("Equipos en seguimiento",
                tabla(["Activo", "Etapa actual", "Ubicación", "Entrega estimada / real"], filas),
                "")
            + "<p class='foot'>La etapa se deriva de eventos reales de <code>BomEventosCondicion</code> y "
            + "<code>BomMovimientosBombas</code>; no se avanza incrementando un índice. Un DOWN operativo "
            + "sin eventos técnicos figura como «Pendiente de retiro».</p>";
    }
    function tarjetaSeguimiento(c) {
        var pos = c.etapaIdx;
        var pasos = ETAPAS.map(function (et, i) {
            var cls = (i < pos || pos === 5) ? "complete" : (i === pos ? "current" : "");
            var ico = (i < pos || pos === 5) ? "check" : ETAPAS_ICONO[i];
            var detalle = (i === 5 && pos === 5) ? "Recepción confirmada"
                : (i < pos ? "Completada" : (i === pos ? "Etapa actual" : "Pendiente"));
            return "<div class='track-step " + cls + "'><div class='step-circle'>"
                + icono(ico) + "</div><div class='step-label'><strong>" + esc(ETAPAS_LABEL[i])
                + "</strong><span>" + esc(detalle) + "</span></div></div>";
        }).join("");
        var accion = pos < 5 ? botonSiguiente(c, pos) : badge("Recuperada e incorporada al pool", "good");
        return "<section class='panel tracking-panel'><div class='panel-head'><div>"
            + "<h3>Seguimiento · " + esc(c.id) + "</h3><p class='sub'>" + esc(c.modelo || "—")
            + (c.ot ? " · " + esc(c.ot) : "") + "</p></div>"
            + badge(c.etapa, c.etapa === "Entregada" ? "good" : (c.etapa === "En traslado" ? "" : "warn"))
            + "</div><div class='tracking-summary'><div><span class='sub'>Etapa actual</span><h2>"
            + esc(c.etapa) + "</h2><div class='sub'>" + esc(ETAPAS_DESC[pos] || "") + "</div></div>"
            + "<div><span class='sub'>" + (c.etapa === "Entregada" ? "Entrega confirmada" : "Entrega estimada")
            + "</span><h3>" + esc(c.fechaEntrega || c.eta || "Sin información suficiente") + "</h3>"
            + "<div class='sub'>" + esc(DESTINO_FINAL) + "</div></div></div>"
            + "<div class='track-steps' aria-label='Etapas de recuperación'>" + pasos + "</div>"
            + "<div class='info-grid compact-info'>"
            + "<div><span>Última ubicación confirmada</span><strong>"
            + esc(c.ultimaUbicacion || "Sin ubicación registrada") + "</strong></div>"
            + "<div><span>Condición técnica</span><strong class='"
            + (c.activo.down ? "bad" : "good") + "'>" + esc(c.condicion || "Sin información suficiente")
            + "</strong></div>"
            + "<div><span>Responsable de seguimiento</span><strong>"
            + esc(c.responsable || "Sin registrar") + "</strong></div>"
            + "<div><span>Destino final</span><strong>" + esc(DESTINO_FINAL) + "</strong></div></div>"
            + "<div class='tracking-actions'>" + accion
            + boton("Ver ficha", "trazabilidad", c.id, "btn") + "</div></section>";
    }
    function botonSiguiente(c, pos) {
        var texto = pos === 4 ? "Confirmar entrega al patio"
            : pos === 3 ? "Liberar y despachar"
                : pos === 0 ? "Confirmar retiro a taller"
                    : "Avanzar a " + ETAPAS[pos + 1];
        /* Cada botón abre el componente de movimientos DENTRO de esta misma
           aplicación, con el equipo precargado y la operación sugerida. La
           etapa no se cambia aquí ni con un índice: el avance depende de los
           registros confirmados en SharePoint. */
        var op = pos === 0 ? "defitment"
            : (pos === 1 ? "condicion" : (pos === 3 ? "condicion" : "condicion"));
        return botonConOperacion(texto, c.id, op);
    }
    function botonConOperacion(texto, codigo, operacion) {
        return "<button type='button' class='btn primary' data-fa='irMov' data-fv='"
            + esc(codigo + "|" + (operacion || "")) + "'>" + esc(texto) + "</button>";
    }
    /* Ruta interna de la app: misma página, vista movimientos. Los parámetros
       sólo precargan la intención; nunca ejecutan una operación. */
    function urlMovimiento(codigo, operacion) {
        var q = "Estado-Activos.aspx?vista=movimientos";
        if (codigo) q += "&bomba=" + encodeURIComponent(codigo);
        if (operacion) q += "&operacion=" + encodeURIComponent(operacion);
        return q;
    }

    /* ============================ NAVEGACIÓN ============================== */
    function navHtml() {
        var items = [
            ["estado", "Estado de flota", "layout-dashboard"],
            ["inventario", "Inventario maestro", "database"],
            ["movimientos", "Registro de movimientos", "arrow-right-left"],
            ["ubicaciones", "Ubicación y pool", "map-pin"],
            ["down", "Recuperación de activos DOWN", "wrench"]
        ];
        return "<span class='nav-label'>NAVEGACIÓN</span>"
            + items.map(function (it) {
                return "<button type='button' data-fa='vista' data-fv='" + it[0] + "' aria-pressed='"
                    + (ui.vista === it[0] ? "true" : "false") + "'>" + icono(it[2])
                    + "<span>" + esc(it[1]) + "</span></button>";
            }).join("")
            + "<div class='nav-foot'><a class='nav-return' href='Acceso-Bombeo.aspx'>"
            + icono("map-pin", { width: 13, height: 13 }) + " Volver al selector</a></div>";
    }

    /* ---------- Render --------------------------------------------------- */
    function renderContenido() {
        /* La sección de movimientos tiene su propia carga (informe de
           situación y catálogos): no debe quedar tapada mientras el resto de
           la flota se está leyendo. */
        if (ui.vista === "movimientos") return vistaMovimientos();
        if (ui.cargando && !ui.listo) {
            return "<p class='notice'>Cargando inventario, montaje, condición y estado operativo…</p>";
        }
        if (ui.error) {
            return "<p class='notice'>No se pudo leer la información: " + esc(ui.error) + "</p>";
        }
        if (ui.vista === "estado") return vistaEstado();
        if (ui.vista === "inventario") return vistaInventario();
        if (ui.vista === "ubicaciones") return vistaUbicaciones();
        return vistaDown();
    }
    function pintar() {
        var main = $("#fleet-content-v1");
        if (!main) return;
        var nav = $(".app-nav", $("#fleet-app-v1"));
        if (nav) nav.innerHTML = navHtml();
        desmontarMovimientos();
        main.innerHTML = renderContenido();
        if (ui.vista === "movimientos") montarMovimientos();
    }

    /* ---------- Exportación XLSX ---------------------------------------- */
    function exportar() {
        var X = root.XlsxEscritor;
        if (!X) { return; }
        var hojas = [], nombre = "Flota";
        if (ui.vista === "estado") {
            nombre = "Estado de flota";
            var cab = ["Familia", "Total", "Instalados", "Aptos", "DOWN", "Sin condición",
                "Elegibles", "Disponibilidad %", "Pool libre"];
            var filas = [cab];
            F.forEach(function (f) {
                if (!FC().familiaDisponible(f)) return;
                var m = FC().medir(ui.activos.filter(function (x) {
                    return cmp(x.familia) === cmp(f);
                }));
                filas.push([f, m.total, m.instalados, m.aptos, m.down, m.sinCondicion,
                    m.elegibles, m.disponibilidad == null ? "" : Number(m.disponibilidad.toFixed(1)),
                    m.poolLibre]);
            });
            hojas.push({ nombre: "Estado de flota", filas: filas });
            var m2 = FC().medir(ui.activos.filter(function (x) { return cmp(x.familia) === cmp(ui.familia); }));
            var det = [["Indicador", "Valor"],
                ["Flota total", m2.total], ["Instalados", m2.instalados],
                ["Aptos técnicamente", m2.aptos], ["DOWN", m2.down],
                ["Sin condición confirmada", m2.sinCondicion],
                ["Elegibles", m2.elegibles],
                ["Disponibilidad técnica %", m2.disponibilidad == null ? "" : Number(m2.disponibilidad.toFixed(1))],
                ["Pool libre", m2.poolLibre], ["Oferta vigente", "Sin configurar"]];
            hojas.push({ nombre: "Detalle", filas: det });
        } else if (ui.vista === "inventario") {
            nombre = "Inventario";
            var a = activosInventario();
            hojas.push({ nombre: "Inventario", filas: [["Código", "Familia", "Modelo",
                "Accionamiento", "Condición", "Ubicación", "Situación de montaje", "Estado operativo",
                "DOWN", "Bloqueos de pool"]].concat(a.map(function (x) {
                    return [x.codigo, x.familia, x.modelo, x.drive, x.condicion, x.ubicacion,
                        x.situacionMontaje, x.estadoOperativo, x.down ? "Sí" : "No",
                        x.bloqueosPool.join(" · ")];
                })) });
        } else if (ui.vista === "movimientos") {
            nombre = "Movimientos";
            hojas.push({ nombre: "Movimientos", filas: [["Id", "Título", "Tipo", "Bomba",
                "Origen", "Destino", "Resultado", "Fecha efectiva", "Responsable"]]
                .concat(((ui.datos && ui.datos.movimientos) || []).map(function (mv) {
                    return [mv.Id || "", txt(mv.Title), txt(mv.TipoOperacion),
                        txt(mv.BombaInstalada) || txt(mv.BombaRetirada),
                        txt(mv.PosicionOrigenClave), txt(mv.DestinoDetalle) || txt(mv.DestinoTipo),
                        txt(mv.Resultado), txt(mv.FechaEfectiva), txt(mv.UsuarioResponsable)];
                })) });
        } else if (ui.vista === "ubicaciones") {
            nombre = "Ubicaciones";
            hojas.push({ nombre: "Ubicaciones", filas: [["Ubicación", "Total", "Aptos", "DOWN",
                "Sin condición", "Pool libre"]].concat(UBIC.map(function (l) {
                    var v = ui.activos.filter(function (x) { return cmp(x.ubicacion) === cmp(l); });
                    var m = FC().medir(v);
                    return [l, m.total, m.aptos, m.down, m.sinCondicion, m.poolLibre];
                })) });
            hojas.push({ nombre: "Inventario", filas: [["Código", "Ubicación", "Condición",
                "Situación de montaje", "Pool"]].concat(ui.activos.map(function (x) {
                    return [x.codigo, x.ubicacion, x.condicion, x.situacionMontaje, x.pool ? "Sí" : "No"];
                })) });
        } else {
            nombre = "Recuperación DOWN";
            hojas.push({ nombre: "Recuperación", filas: [["Código", "Familia", "Modelo", "Etapa",
                "Ubicación", "Condición", "OT", "Responsable", "Ciclos", "DOWN"]]
                .concat(ui.casos.map(function (c) {
                    return [c.id, c.familia, c.modelo, c.etapa, c.ubicacion, c.condicion,
                        c.ot, c.responsable, c.ciclos, c.meetsDown ? "Sí" : "No"];
                })) });
        }
        var archivo = "Gestion-Flota-" + nombre.replace(/\s+/g, "-") + "-"
            + new Date().toISOString().slice(0, 10) + ".xlsx";
        X.descargar(archivo, hojas);
    }

    /* ---------- Eventos -------------------------------------------------- */
    function enlazar() {
        var app = $("#fleet-app-v1");
        if (!app) return;
        app.addEventListener("click", function (ev) {
            var b = ev.target.closest("[data-fa]");
            if (!b) return;
            var accion = b.getAttribute("data-fa");
            var valor = b.getAttribute("data-fv") || "";
            if (accion === "vista") { setVista(valor); return; }
            if (accion === "exportar") { exportar(); return; }
            if (accion === "familia") { ui.familia = valor; ui.drive = "Todos"; pintar(); return; }
            if (accion === "drive") { ui.drive = ui.drive === valor ? "Todos" : valor; pintar(); return; }
            if (accion === "modelo") {
                var partes = valor.split("|");
                ui.vista = "inventario"; ui.invFamilia = ui.familia;
                ui.invCondicion = "Todas"; ui.invDrive = partes[1] || "Todos";
                ui.q = partes[0]; ui.offset = 0; ui.ficha = null; pintar(); return;
            }
            if (accion === "detalle") { ui.ficha = busqueda(valor); pintar(); return; }
            if (accion === "cerrarDetalle") { ui.ficha = null; pintar(); return; }
            if (accion === "trazabilidad") { root.EstadoActivos.abrirFicha(valor); return; }
            if (accion === "prev") { ui.offset = Math.max(0, ui.offset - 7); pintar(); return; }
            if (accion === "next") { ui.offset += 7; pintar(); return; }
            if (accion === "ubicacion") {
                ui.ubicacion = valor;
                if (valor !== "Patio de preservación") ui.soloPool = false;
                pintar(); return;
            }
            if (accion === "pool") {
                ui.soloPool = !ui.soloPool;
                ui.ubicacion = ui.soloPool ? "Patio de preservación" : "Todas";
                pintar(); return;
            }
            if (accion === "todasUbic") { ui.ubicacion = "Todas"; ui.soloPool = false; pintar(); return; }
            if (accion === "etapa") { ui.etapa = valor; ui.casoId = null; pintar(); return; }
            if (accion === "caso") { ui.casoId = valor; pintar(); return; }
            if (accion === "irMov") {
                var partesM = String(valor || "").split("|");
                var codigoM = partesM[0] || "";
                var opM = partesM[1] || "";
                if (!codigoM) return;
                irAMovimientos(codigoM, opM);
                return;
            }
        });
        app.addEventListener("change", function (ev) {
            var k = ev.target.getAttribute && ev.target.getAttribute("data-fs");
            if (!k) return;
            ui[k] = ev.target.value;
            if (k === "invFamilia" || k === "invCondicion" || k === "invDrive") {
                ui.offset = 0; ui.ficha = null;
            }
            if (k === "downFamilia") { ui.etapa = "Todas"; ui.casoId = null; }
            if (k === "locFamilia") ui.ubicacion = "Todas";
            pintar();
        });
        app.addEventListener("submit", function (ev) {
            if (ev.target.id !== "flota-inv-form") return;
            ev.preventDefault();
            var f = new FormData(ev.target);
            ui.q = String(f.get("q") || "").trim();
            ui.offset = 0; ui.ficha = null;
            pintar();
        });
        /* X del buscador del inventario: limpia el campo y la b\u00fasqueda. */
        app.addEventListener("click", function (ev) {
            if (!ev.target.closest || !ev.target.closest("#flota-inv-x")) return;
            var inp = $("#flota-inv-q");
            if (inp) { inp.value = ""; try { inp.focus(); } catch (e) { /* noop */ } }
            ui.q = ""; ui.offset = 0; ui.ficha = null;
            pintar();
        });
        /* La X aparece s\u00f3lo cuando hay texto escrito. */
        app.addEventListener("input", function (ev) {
            if (!ev.target || ev.target.id !== "flota-inv-q") return;
            var x = $("#flota-inv-x");
            if (x) x.hidden = !String(ev.target.value || "").trim();
        });
    }
    function busqueda(codigo) {
        return ui.activos.filter(function (x) { return cmp(x.codigo) === cmp(codigo); })[0] || null;
    }

    /* ---------- Enlace profundo y arranque ------------------------------- */
    function params() {
        var out = {};
        var s = String((root.location && root.location.search) || "");
        if (s.charAt(0) === "?") s = s.slice(1);
        s.split("&").forEach(function (p) {
            if (!p) return;
            var i = p.indexOf("=");
            var k = (i === -1 ? p : p.slice(0, i)).toLowerCase();
            var v = i === -1 ? "" : p.slice(i + 1);
            try { out[decodeURIComponent(k)] = decodeURIComponent(v.replace(/\+/g, " ")); }
            catch (e) { out[k] = v; }
        });
        return out;
    }
    function setVista(v) {
        var validas = ["estado", "inventario", "movimientos", "ubicaciones", "down"];
        var antes = ui.vista;
        ui.vista = validas.indexOf(v) >= 0 ? v : "down";
        ui.ficha = null;
        /* Salir de «movimientos» devuelve la modalidad de gestión (el botón de
           campo es sólo el acceso directo del operador). */
        if (ui.vista !== "movimientos") { ui.modoCampo = false; ui.movBomba = ""; ui.movOperacion = ""; }
        /* Si venimos de una sección sin datos cargados (movimientos puro), se
           lee la flota al entrar a una sección que la necesita. */
        if (ui.vista !== "movimientos" && !ui.listo && !ui.cargando) cargar();
        sincronizarUrl();
        aplicarTitulo();
        if (root.CabeceraGlobal && root.CabeceraGlobal.refrescarActivo) {
            root.CabeceraGlobal.refrescarActivo();
        }
        pintar();
    }

    /* Atrás/Adelante del navegador: la vista se resuelve de la URL y se repinta.
       No se vuelve a pedir a SharePoint si los datos ya están cargados. */
    function alNavegar() {
        var q = params();
        var v = q.vista || "down";
        ui.modoCampo = cmp(q.modo) === "CAMPO";
        ui.movBomba = txt(q.bomba);
        ui.movOperacion = txt(q.operacion);
        setVista(v);
    }
    /* Va a Registro de movimientos con equipo y operación precargados sin
       recargar la página (mismo componente y mismo motor). La operación es
       sólo una intención: el componente revalida la situación y sólo
       preselecciona la acción si está disponible. */
    function irAMovimientos(codigo, operacion, campo) {
        ui.vistaOrigen = ui.vista === "movimientos" ? ui.vistaOrigen : ui.vista;
        ui.movBomba = codigo || "";
        ui.movOperacion = operacion || "";
        ui.vista = "movimientos";
        /* `campo` es sólo presentación: el acceso directo global pide campo; las
           acciones de Recuperación DOWN abren dentro de la gestión. */
        ui.modoCampo = campo === true;
        ui.ficha = null;
        sincronizarUrl();
        aplicarTitulo();
        if (root.CabeceraGlobal && root.CabeceraGlobal.refrescarActivo) {
            root.CabeceraGlobal.refrescarActivo();
        }
        pintar();
    }

    /* ---------- Modalidad: gestión vs campo --------------------------------
       La modalidad SÓLO cambia la presentación: en «campo» se oculta el menú
       interno de flota y el encabezado azul para dejar todo el ancho al
       formulario. Nunca concede permisos: los permisos son los del rol. */
    function aplicarModalidad() {
        var app = $("#fleet-app-v1");
        if (!app) return;
        app.classList.toggle("is-campo", ui.modoCampo);
        app.classList.toggle("is-gestion", !ui.modoCampo);
    }

    function init() {
        var app = $("#fleet-app-v1");
        if (!app) return;
        if (!root.EstadoActivos || !FC().activoDe) {
            /* Error de inicialización: mensaje claro con reintentar. */
            var sk = $("#ea-skeleton");
            if (sk) {
                sk.hidden = false;
                var hint = $("#ea-skeleton-hint");
                if (hint) hint.textContent = "No se pudo inicializar la vista. Reintenta.";
            }
            document.documentElement.classList.remove("arrancando");
            return;
        }
        var q = params();
        if (q.vista) ui.vista = q.vista;                 /* por defecto: down */
        ui.modoCampo = cmp(q.modo) === "CAMPO";
        ui.movBomba = txt(q.bomba);
        ui.movOperacion = txt(q.operacion);
        /* La URL y el título se aplican ANTES del primer pintado visible. */
        aplicarTitulo();
        aplicarModalidad();
        montarCabecera();
        enlazar();
        /* El esqueleto se retira en cuanto la estructura correcta está pintada. */
        sincronizarUrl();
        pintar();
        document.documentElement.classList.remove("arrancando");
        var sk2 = $("#ea-skeleton");
        if (sk2) sk2.hidden = true;
        app.hidden = false;
        /* Historial del navegador: Atrás/Adelante mantiene la vista. */
        root.addEventListener("popstate", function () {
            var q = params();
            ui.modoCampo = cmp(q.modo) === "CAMPO";
            ui.movBomba = txt(q.bomba);
            ui.movOperacion = txt(q.operacion);
            setVista(q.vista || "down");
        });
        /* Carga bajo demanda: al abrir directamente Registro de movimientos
           NO se leen las 189 fichas ni el histórico; el componente de
           movimientos consulta lo suyo al montar. */
        if (ui.vista !== "movimientos") cargar();
    }

    /* El título de la cabecera blanca única depende del contexto: en campo el
       operador entra a reportar el movimiento, no a gestionar la flota. */
    function aplicarTitulo() {
        var app = $("#fleet-app-v1");
        if (app) {
            app.classList.toggle("is-campo", ui.modoCampo);
            app.classList.toggle("is-gestion", !ui.modoCampo);
        }
        if (root.CabeceraGlobal && root.CabeceraGlobal._titulo) {
            root.CabeceraGlobal._titulo(ui.modoCampo ? "Reportar movimiento" : "Gestión integral de flota");
        }
        try {
            document.title = ui.modoCampo ? "Reportar movimiento" : "Gestión integral de flota";
        } catch (e) { /* sin title no pasa nada */ }
    }
    function montarCabecera() {
        if (!root.CabeceraGlobal || !root.CabeceraGlobal.montar) return;
        root.CabeceraGlobal.montar({
            titulo: ui.modoCampo ? "Reportar movimiento" : "Gestión integral de flota",
            onRefrescar: function () {
                if (ui.vista === "movimientos") {
                    desmontarMovimientos();
                    pintar();
                    return;
                }
                cargar();
            },
            onCambiarVista: function (destino) {
                /* Sólo registro de movimientos vive aqui; los demas accesos
                   globales son otras paginas y navegan con su URL resuelta. */
                if (destino === "movimiento" || destino === "movimientos") {
                    irAMovimientos("", "", true);
                    return true;
                }
                if (destino === "flota") { setVista("estado"); return true; }
                return false;   /* deja navegar */
            }
        });
    }

    /* URL de la vista activa con historial del navegador (pushState). Se
       conserva la ruta real del sitio; los parámetros se fijan con
       URLSearchParams. Estado (búsqueda, filtros, offset, caso) ya vive en
       `ui`, así que Atrás/Adelante repintan la misma sección. */
    function sincronizarUrl() {
        try {
            var u = new URL(root.location.href);
            if (ui.vista === "down" && !ui.modoCampo) u.searchParams.delete("vista");
            else u.searchParams.set("vista", ui.vista);
            if (ui.modoCampo) u.searchParams.set("modo", "campo");
            else u.searchParams.delete("modo");
            if (ui.movBomba) u.searchParams.set("bomba", ui.movBomba);
            else u.searchParams.delete("bomba");
            if (ui.movOperacion) u.searchParams.set("operacion", ui.movOperacion);
            else u.searchParams.delete("operacion");
            var ns = u.searchParams.toString();
            root.history.replaceState({ vista: ui.vista, modo: ui.modoCampo ? "campo" : "" },
                "", u.pathname + (ns ? "?" + ns : "") + u.hash);
        } catch (e) { /* URL/history no disponible: la app sigue funcionando */ }
    }

    root.FlotaVista = {
        init: init,
        cargar: cargar,
        pintar: pintar,
        exportar: exportar,
        setVista: setVista,
        sincronizarUrl: sincronizarUrl,
        _ui: function () { return ui; }
    };

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", init);
    } else { init(); }
})(typeof window !== "undefined" ? window : globalThis);







