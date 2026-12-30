/* ============================================================
   TELEMETRÍA · APLICACIÓN (v17.81)
   ------------------------------------------------------------
   Renderiza el módulo dentro de `#te-app` (Telemetria.aspx).

   Fuente de datos:
     1. Línea base: `TE_PLAN_BASE` (Plan detallado real del Excel,
        92 bombas / 1.196 actividades).
     2. SharePoint (listas Te*): avances, equipos, entregables,
        recepciones. Si no hay listas, se sigue en solo lectura con
        la línea base.

   Persistencia:
     · Escrituras SOLO con permiso de Administrador (TePermisos).
     · Cada avance se registra en TeAvances (histórico append-only).
     · Tras escribir se RELÉE el registro antes de confirmar.
     · Sin conexión no se escribe: se conserva lo digitado.

   No usa React ni build. HTML + CSS + JS vanilla.
   ============================================================ */
(function (root) {
    "use strict";

    var fmt = function (d) { return root.TeCalc.fechaCorta(d); };
    var esc = function (s) {
        return String(s === null || s === undefined ? "" : s)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    };

    /* ------------------------------------------------------------------
       ESTADO GLOBAL DE LA VISTA
       ------------------------------------------------------------------ */
    var S = {
        plan: null,             /* { cutoff, fronts, pumps } */
        corte: "",
        permisos: null,
        cargando: true,
        errorCarga: "",
        seccion: "Resumen",
        filtroEstado: "Todos",
        filtroSistema: "Todos",
        filtroZona: "Todas",
        busqueda: "",
        bombaSel: null,
        avances: [],
        entregables: [],
        recepciones: [],
        equiposSP: [],
        sucio: false,
        guardando: false,
        mensaje: "",
        pagPlan: 0
    };

    var SECCIONES = [
        ["Resumen", "Resumen ejecutivo"],
        ["Flujo", "Flujo y actores"],
        ["Plan", "Plan de instalación"],
        ["Cronograma", "Cronograma consolidado"],
        ["Detalle", "Plan detallado"],
        ["Sistemas", "Seguimiento por sistema"],
        ["Zonas", "Avance por zona y frente"],
        ["Carga", "Balance de carga"],
        ["Activos", "Gestión de activos"],
        ["Avances", "Registro de avances"],
        ["Entregables", "Entregables"]
    ];

    /* ------------------------------------------------------------------
       ARRANQUE
       ------------------------------------------------------------------ */
    function iniciar() {
        var cont = document.getElementById("te-app");
        if (!cont) return;
        pintarCargando(cont);

        S.corte = (root.TE_PLAN_BASE && root.TE_PLAN_BASE.cutoff) || root.TeCalc.hoyBogota();
        cargarPlan();

        Promise.all([
            root.TePermisos.cargar(),
            root.TeApi.leerTodo()
        ]).then(function (r) {
            S.permisos = r[0];
            aplicarDatosSP(r[1]);
            S.cargando = false;
            S.errorCarga = (r[1] && r[1].ok) ? "" : (r[1] && r[1].error) || "";
            render();
        }).catch(function (e) {
            S.cargando = false;
            S.errorCarga = String((e && e.message) || e);
            S.permisos = S.permisos || root.TePermisos.evaluar({ disponible: false, soloVista: true });
            render();
        });
    }

    function cargarPlan() {
        var base = root.TE_PLAN_BASE || { cutoff: "", fronts: [], pumps: [] };
        /* Copia profunda para no tocar la línea base original. */
        S.plan = {
            cutoff: base.cutoff,
            fronts: (base.fronts || []).map(function (f) { return JSON.parse(JSON.stringify(f)); }),
            pumps: (base.pumps || []).map(function (p) { return JSON.parse(JSON.stringify(p)); })
        };
        S.corte = base.cutoff || root.TeCalc.hoyBogota();
    }

    /* Mezcla la línea base con lo que exista en SharePoint:
       los avances en TeAvances prevalecen sobre el valor base. */
    function aplicarDatosSP(d) {
        if (!d) return;
        S.avances = d.avances || [];
        S.entregables = d.entregables || [];
        S.recepciones = d.recepciones || [];
        S.equiposSP = d.equipos || [];

        /* Último avance por IdActividad. */
        var ultimo = {};
        S.avances.forEach(function (a) {
            var k = a.IdActividad;
            if (!k) return;
            var t = a.FechaRegistro ? Date.parse(a.FechaRegistro) : 0;
            if (!ultimo[k] || t >= ultimo[k].__t) {
                ultimo[k] = { __t: t, pct: a.AvanceNuevo, fecha: a.FechaEfectiva || "" };
            }
        });
        Object.keys(ultimo).forEach(function (k) {
            var u = ultimo[k];
            S.plan.pumps.forEach(function (p) {
                (p.plan || []).forEach(function (t) {
                    if (t.id !== k) return;
                    if (u.pct === null || u.pct === undefined || u.pct === "") return;
                    t.pct = Math.max(0, Math.min(100, Number(u.pct)));
                });
            });
        });
    }

    /* ------------------------------------------------------------------
       RENDER
       ------------------------------------------------------------------ */
    function pintarCargando(cont) {
        cont.innerHTML = ''
            + '<div class="shell">'
            + '  <div class="side"><div class="project-label">GESTIÓN DEL PROYECTO</div></div>'
            + '  <main><div style="padding:28px;color:#5d6f72;font-size:14px">'
            + '    <b>Cargando módulo de Telemetría…</b>'
            + '    <div style="margin-top:6px">Leyendo lista base y listas de SharePoint (Te).</div>'
            + '  </div></main>'
            + '</div>';
    }

    function render() {
        var cont = document.getElementById("te-app");
        if (!cont) return;

        if (S.cargando) { pintarCargando(cont); return; }

        var p = S.permisos || root.TePermisos.evaluar({ disponible: false, soloVista: true });
        var ind = root.TeCalc.indicadores(S.plan, S.corte);

        cont.innerHTML = ''
            + '<div class="shell">'
            +   navegacionLateral(p)
            +   '<main>'
            +     barraSuperior(p)
            +     contenido(p, ind)
            +   '</main>'
            + '</div>';

        enlazarEventos(cont);
    }

    function navegacionLateral(p) {
        /* Todas las secciones quedan visibles: lo que cambia con el rol es
           la capacidad de escribir dentro de cada una, nunca el acceso a
           consultarlas. */
        var items = SECCIONES;
        return ''
            + '<aside class="side">'
            + '  <div class="project-label">GESTIÓN DEL PROYECTO</div>'
            + '  <nav aria-label="Módulos de Telemetría">'
            + items.map(function (s) {
                var activo = s[0] === S.seccion;
                return '<button type="button" data-te="sec" data-seccion="' + esc(s[0]) + '"'
                    + (activo ? ' class="active" aria-current="page"' : '') + '>'
                    + '<span class="navicon" aria-hidden="true">' + icono(s[0]) + '</span>'
                    + '<span>' + esc(s[1]) + '</span></button>';
            }).join("")
            + '  </nav>'
            + '  <div class="sidebar-foot">'
            + (p.esAdmin ? '<span>Edición habilitada</span>' : '<span>Solo lectura</span>')
            + '  </div>'
            + '</aside>';
    }

    function barraSuperior(p) {
        var sec = (SECCIONES.filter(function (s) { return s[0] === S.seccion; })[0] || ["", S.seccion])[1];
        return ''
            + '<header class="top te-topbar">'
            + '  <h2 class="view-title">' + esc(sec) + '</h2>'
            + '  <div class="actions te-acciones">'
            + '    <span class="te-badge">' + (p.esAdmin && p.escribir
                ? '<b>Edición habilitada</b>'
                : '<b>Solo lectura</b>') + '</span>'
            + '    <button type="button" class="simple" data-te="exportar">Exportar plan (.xlsx)</button>'
            + (p.escribir ? '<button type="button" class="primary" data-te="guardar"'
                + ((!S.sucio || S.guardando) ? ' disabled' : '') + '>'
                + (S.guardando ? 'Guardando…' : (S.sucio ? 'Guardar cambios' : 'Guardado')) + '</button>' : '')
            + '    <button type="button" class="link" data-te="actualizar">Actualizar</button>'
            + '  </div>'
            + '</header>';
    }

    function contenido(p, ind) {
        var html = '';
        if (S.errorCarga) {
            html += '<div class="te-aviso" role="status">' + esc(S.errorCarga) + '</div>';
        }
        if (!p.consulta) {
            html += '<div class="te-aviso" role="alert">Tu usuario no tiene acceso a Telemetría. '
                + esc(p.motivoBloqueo || 'Consulta bloqueada.') + '</div>';
        }
        if (S.errorCarga && /404/.test(S.errorCarga)) {
            html += '<div class="te-aviso" role="status">Las listas Te de SharePoint aún no existen '
                + '(404). Se muestra la línea base del plan; los avances no se persisten hasta crearlas.</div>';
        }
        if (S.mensaje) html += '<div class="te-aviso" role="status">' + esc(S.mensaje) + '</div>';

        switch (S.seccion) {
            case "Resumen": html += vistaResumen(ind); break;
            case "Flujo": html += vistaFlujo(); break;
            case "Plan": html += vistaPlan(ind); break;
            case "Cronograma": html += vistaCronograma(); break;
            case "Detalle": html += vistaDetalle(); break;
            case "Sistemas": html += vistaSistemas(); break;
            case "Zonas": html += vistaZonas(); break;
            case "Carga": html += vistaCarga(); break;
            case "Activos": html += vistaActivos(p); break;
            case "Avances": html += vistaAvances(p); break;
            case "Entregables": html += vistaEntregables(p); break;
            default: html += vistaResumen(ind);
        }
        return '<div class="te-barra-superior">' + html + '</div>';
    }

    /* ---------------- Resumen ejecutivo ---------------- */
    function vistaResumen(i) {
        var kpi = function (t, v, s) {
            return '<article class="te-kpi"><small>' + esc(t) + '</small><strong>' + esc(v)
                + '</strong><span>' + esc(s || "") + '</span></article>';
        };
        return ''
            + '<section class="hero">'
            + '  <div class="hero-left">'
            + '    <div class="eyebrow">MANEJO DE AGUAS · PLAN MINERO</div>'
            + '    <h2>Medición para la extracción de agua</h2>'
            + '    <p>Telemetría de bombas eléctricas y diésel para cuantificar volúmenes bombeados y monitorear condiciones operacionales.</p>'
            + '    <div class="variables"><span>Caudal</span><span>Presión succión / descarga</span><span>Vibración bomba / motor</span><span>Temperatura</span></div>'
            + '  </div>'
            + '  <div class="hero-right">'
            + '    <div class="hero-num">' + i.previstas + ' <span>bombas</span></div>'
            + '    <p>en el alcance previsto del proyecto</p>'
            + '  </div>'
            + '</section>'
            + '<div class="kpis">'
            +   kpi("Alcance del proyecto", i.previstas, "Bombas objetivo")
            +   kpi("Instalación confirmada", i.instaladas + " / " + i.previstas, i.pctInstalacion + "% del alcance")
            +   kpi("Telemetría operativa", i.operativas + " / " + i.previstas, i.pctOperativo + "% del alcance")
            +   kpi("Avance real", i.avanceReal + "%", (i.avanceProgramado === null ? "Sin programado"
                       : "Programado " + i.avanceProgramado + "% · desviación " + (i.desviacion > 0 ? "+" : "") + i.desviacion + " pp"))
            + '</div>'
            + '<div class="te-grid-3">'
            +   kpi("Actividades", i.actividades, i.actividadesAplicables + " aplicables")
            +   kpi("Finalizadas", i.finalizadas, "100% de avance")
            +   kpi("En ejecución", i.enEjecucion, "con avance parcial")
            +   kpi("Atrasadas", i.atrasadas, "fin planificado vencido")
            +   kpi("Sin reporte", i.sinReporte, "sin dato en el corte")
            +   kpi("Fecha de corte", fmt(S.corte), "Plan detallado")
            + '</div>'
            + '<div class="section-head"><div>'
            + '  <h2>Avance por zona y frente</h2>'
            + '  <p>Selecciona un frente para revisar su cronograma, inventario y etapa de implementación.</p>'
            + '</div></div>'
            + '<div class="zones">' + tarjetasZonas() + '</div>';
    }

    function tarjetasZonas() {
        var zonas = ["Norte", "Centro", "Sur"];
        return zonas.map(function (z) {
            var frentes = S.plan.fronts.filter(function (f) { return f.zone === z; });
            var bombas = S.plan.pumps.filter(function (p) {
                return frentes.some(function (f) { return f.id === p.front; });
            });
            var inst = bombas.filter(function (p) { return root.TeCalc.resumenBomba(p, S.corte).instalada; }).length;
            return ''
                + '<article class="zone-card">'
                + '  <div class="zone-top"><h3>Zona ' + esc(z) + '</h3><span>' + frentes.length + ' frentes</span></div>'
                + '  <div class="zone-kpi"><b>' + inst + '</b><span>instaladas · ' + bombas.length + ' previstas</span></div>'
                + frentes.map(function (f) {
                    var b = S.plan.pumps.filter(function (p) { return p.front === f.id; });
                    var ni = b.filter(function (p) { return root.TeCalc.resumenBomba(p, S.corte).instalada; }).length;
                    return '<button type="button" class="front-link" data-te="frente" data-frente="' + esc(f.id) + '">'
                        + '<span>' + esc(f.name) + '<small>' + esc(fmt(f.end)) + '</small></span>'
                        + '<span class="front-num">' + (b.length ? ni + '/' + b.length : '—') + '</span></button>';
                }).join("")
                + '</article>';
        }).join("");
    }

    /* ---------------- Flujo y actores ---------------- */
    function vistaFlujo() {
        var nodos = [
            ["Superintendencia Energía", "Cronograma de instalación"],
            ["Intelpro", "Diseño, armado y programación del tablero de telemetría"],
            ["Magnex", "Fabricación de base, montaje del tablero, instalación y cableado de sensórica", "Caudal · Presión · Vibración · Temperatura"],
            ["Magnex / Energía", "Conexionado y energización del tablero"],
            ["Intelpro", "Configuración y pruebas de señales y comunicación"],
            ["Contac", "Integración de datos y validación de visualización en plataforma"],
            ["Energía / Proyectos", "Puesta en servicio y liberación operativa", "Entrega documental a Gestión de Activos"]
        ];
        var actores = [
            ["Intelpro", "Diseño, armado, programación y validación del tablero. Configuración y pruebas de señales.", "Tablero programado y señales validadas"],
            ["Magnex", "Fabricación de base, montaje del tablero, instalación y cableado de sensórica.", "Instrumentación conectada"],
            ["EDEMSA Alimentadores", "Instalación de postes en sistemas en piso.", "Poste disponible antes de Sevicol"],
            ["Sevicol", "Instalación de soporte, paneles y tablero solar.", "Sistema fotovoltaico instalado"],
            ["EDEMSA Baja Tensión", "Tablero de acometida de 110 V y cable de alimentación, según configuración.", "Alimentación al tablero de telemetría"],
            ["Producción", "Instalación solar en espejo de agua.", "Sistema fotovoltaico instalado"],
            ["Magnex / Energía", "Conexionado y energización del tablero.", "Tablero energizado"],
            ["Contac", "Desarrollo e integración de la visualización.", "Datos de las cuatro variables visibles y validados"],
            ["Energía / Proyectos", "Puesta en servicio, liberación operativa y entrega documental a Gestión de Activos.", "Telemetría liberada y documentación entregada"]
        ];
        return ''
            + '<div class="section-head"><div><h2>Ruta de instalación y puesta en servicio</h2>'
            + '<p>Una secuencia de implementación, con dos alternativas de suministro según la configuración.</p></div></div>'
            + '<section class="flow-panel panel" aria-label="Flujograma de instalación de telemetría">'
            + '<div class="installation-flow">'
            + nodos.map(function (n) {
                return '<div class="sequence-node"><b>' + esc(n[0]) + '</b><p>' + esc(n[1]) + '</p>'
                    + (n[2] ? '<small>' + esc(n[2]) + '</small>' : '') + '</div>';
            }).join('<div class="sequence-arrow" aria-hidden="true">↓</div>')
            + '</div></section>'
            + '<div class="section-head"><div><h2>Matriz de interfaces</h2>'
            + '<p>Responsabilidad principal y entregable que habilita al siguiente actor.</p></div></div>'
            + '<div class="actors">' + actores.map(function (a) {
                return '<article class="actor"><b>' + esc(a[0]) + '</b><p>' + esc(a[1]) + '</p>'
                    + '<span>ENTREGABLE</span><strong>' + esc(a[2]) + '</strong></article>';
            }).join("") + '</div>';
    }

    /* ---------------- Plan de instalación ---------------- */
    function vistaPlan(ind) {
        var porEtapa = [0, 0, 0, 0, 0, 0];
        var cortes = [
            [1, 2, 3], [4], [5], [6, 7], [8], [9]
        ];
        var act = [];
        S.plan.pumps.forEach(function (p) { (p.plan || []).forEach(function (t) { if (!t.na) act.push(t); }); });
        cortes.forEach(function (fases, idx) {
            var a = act.filter(function (t) { return fases.indexOf(Number(t.phase)) >= 0; });
            porEtapa[idx] = a.length ? Math.round(a.filter(function (t) { return t.pct === 100; }).length * 100 / a.length) : 0;
        });
        var nombres = ["Preparación", "Suministro eléctrico", "Instalación de hardware", "Configuración y pruebas", "Visualización", "Entrega e incorporación"];
        return ''
            + '<div class="section-head"><div><h2>Plan de instalación</h2>'
            + '<p>Vista por etapa sobre ' + ind.actividadesAplicables + ' actividades aplicables · corte ' + esc(fmt(S.corte)) + '.</p></div></div>'
            + '<div class="te-grid-3">'
            + '<article class="te-kpi"><small>Bombas previstas</small><strong>' + ind.previstas + '</strong><span>Alcance del plan</span></article>'
            + '<article class="te-kpi"><small>Instaladas</small><strong>' + ind.instaladas + '</strong><span>' + ind.pctInstalacion + '% del total</span></article>'
            + '<article class="te-kpi"><small>Pendientes</small><strong>' + ind.pendientes + '</strong><span>Todas las actividades al 100%</span></article>'
            + '</div>'
            + '<div class="panel table-wrap" style="border:1px solid var(--line);border-radius:10px;background:#fff;margin-bottom:8px">'
            + '<table class="te-tabla"><thead><tr><th>Etapa</th><th>Actividades</th><th>Avance</th></tr></thead><tbody>'
            + nombres.map(function (n, i) {
                return '<tr><td>' + esc(n) + '</td><td>'
                    + act.filter(function (t) { return cortes[i].indexOf(Number(t.phase)) >= 0; }).length
                    + '</td><td><div class="te-bar"><i style="width:' + porEtapa[i] + '%"></i></div> '
                    + porEtapa[i] + '%</td></tr>';
            }).join("")
            + '</tbody></table></div></div>'
            + '<div class="section-head"><div><h2>Avance por sistema</h2></div></div>'
            + tablaSistemas();
    }

    function tablaSistemas() {
        var filas = root.TeCalc.porSistema(S.plan, S.corte);
        return '<div class="te-scroll"><table class="te-tabla"><thead><tr>'
            + '<th>Sistema</th><th>Bombas</th><th>Instaladas</th><th>Actividades</th>'
            + '<th>Finalizadas</th><th>Atrasadas</th><th>Avance</th></tr></thead><tbody>'
            + filas.map(function (f) {
                return '<tr><td><b>' + esc(f.sistema) + '</b></td><td>' + f.bombas + '</td><td>' + f.instaladas
                    + '</td><td>' + f.actividades + '</td><td>' + f.finalizadas + '</td><td>' + f.atrasadas
                    + '</td><td>' + f.pct + '%</td></tr>';
            }).join("")
            + '</tbody></table></div>';
    }

    /* ---------------- Cronograma consolidado ---------------- */
    function vistaCronograma() {
        return ''
            + '<div class="section-head"><div><h2>Cronograma consolidado</h2>'
            + '<p>Frentes del plan con su ventana, bombas previstas y avance a la fecha de corte ' + esc(fmt(S.corte)) + '.</p></div></div>'
            + '<div class="te-scroll"><table class="te-tabla"><thead><tr>'
            + '<th>Zona</th><th>Frente</th><th>Inicio plan</th><th>Compromiso</th><th>Previstas</th>'
            + '<th>Instaladas</th><th>Avance real</th></tr></thead><tbody>'
            + S.plan.fronts.map(function (f) {
                var b = S.plan.pumps.filter(function (p) { return p.front === f.id; });
                var inst = b.filter(function (p) { return root.TeCalc.resumenBomba(p, S.corte).instalada; }).length;
                var act = [];
                b.forEach(function (p) { (p.plan || []).forEach(function (t) { if (!t.na) act.push(t); }); });
                var pct = act.length ? Math.round(act.filter(function (t) { return t.pct === 100; }).length * 100 / act.length) : 0;
                return '<tr><td>' + esc(f.zone) + '</td><td><b>' + esc(f.name) + '</b></td>'
                    + '<td>' + esc(fmt(f.start)) + '</td><td>' + esc(fmt(f.end)) + '</td>'
                    + '<td>' + b.length + '</td><td>' + inst + '</td><td><div class="te-bar"><i style="width:'
                    + pct + '%"></i></div> ' + pct + '%</td></tr>';
            }).join("")
            + '</tbody></table></div>';
    }

    /* ---------------- Plan detallado ---------------- */
    function filasDetalle() {
        var filas = [];
        S.plan.pumps.forEach(function (p) {
            (p.plan || []).forEach(function (t) {
                var est = root.TeCalc.estadoActividad(t, S.corte);
                if (S.filtroEstado !== "Todos" && est !== S.filtroEstado) return;
                if (S.filtroSistema !== "Todos" && p.system !== S.filtroSistema) return;
                if (S.busqueda) {
                    var q = S.busqueda.toLowerCase();
                    var txt = [p.code, p.system, p.line, p.level, t.name, t.owner, t.id].join(" ").toLowerCase();
                    if (txt.indexOf(q) < 0) return;
                }
                filas.push({ p: p, t: t, est: est });
            });
        });
        return filas;
    }

    function vistaDetalle() {
        var filas = filasDetalle();
        var POR_PAGINA = 50;
        var paginas = Math.max(1, Math.ceil(filas.length / POR_PAGINA));
        if (S.pagPlan >= paginas) S.pagPlan = paginas - 1;
        var corte = filas.slice(S.pagPlan * POR_PAGINA, S.pagPlan * POR_PAGINA + POR_PAGINA);
        var sistemas = {};
        S.plan.pumps.forEach(function (p) { sistemas[p.system] = true; });

        return ''
            + '<div class="section-head"><div><h2>Plan detallado</h2>'
            + '<p>' + filas.length + ' actividades · corte ' + esc(fmt(S.corte)) + '.</p></div></div>'
            + '<div class="filters plan-filters">'
            + '  <input type="text" data-te="buscar-detalle" placeholder="Buscar bomba, actividad o responsable" value="' + esc(S.busqueda) + '">'
            + '  <select data-te="filtro-estado">'
            + ["Todos", "Finalizada", "En ejecución", "Pendiente", "Atrasada", "Sin reporte", "No aplica"].map(function (s) {
                return '<option' + (s === S.filtroEstado ? ' selected' : '') + '>' + esc(s) + '</option>';
            }).join("")
            + '  </select>'
            + '  <select data-te="filtro-sistema"><option value="Todos">Todos los sistemas</option>'
            + Object.keys(sistemas).sort().map(function (s) {
                return '<option' + (s === S.filtroSistema ? ' selected' : '') + '>' + esc(s) + '</option>';
            }).join("")
            + '  </select>'
            + '</div>'
            + '<div class="te-scroll"><table class="te-tabla"><thead><tr>'
            + '<th>Sistema / línea / bomba</th><th>Actividad</th><th>Responsable</th>'
            + '<th>Inicio</th><th>Fin</th><th>Avance</th><th>Estado</th></tr></thead><tbody>'
            + (corte.length ? corte.map(function (f) {
                return '<tr><td><b>' + esc(f.p.system + " · " + (f.p.line || "Por asignar")) + '</b><br><small>'
                    + esc((f.p.level ? f.p.level + " · " : "") + f.p.code) + '</small></td>'
                    + '<td>' + esc(f.t.name) + '</td><td>' + esc(f.t.owner) + '</td>'
                    + '<td>' + esc(fmt(f.t.start)) + '</td><td>' + esc(fmt(f.t.end)) + '</td>'
                    + '<td>' + (f.t.pct === null || f.t.pct === undefined ? '—' : f.t.pct + '%') + '</td>'
                    + '<td>' + chip(f.est) + '</td></tr>';
            }).join("") : '<tr><td colspan="7"><div class="te-vacio">No hay actividades que coincidan con los filtros.</div></td></tr>')
            + '</tbody></table></div>'
            + '<div class="plan-pagination">'
            + '  <button type="button" class="simple" data-te="pag-ant"' + (S.pagPlan <= 0 ? ' disabled' : '') + '>Anterior</button>'
            + '  <span>Página ' + (S.pagPlan + 1) + ' de ' + paginas + '</span>'
            + '  <button type="button" class="simple" data-te="pag-sig"' + (S.pagPlan >= paginas - 1 ? ' disabled' : '') + '>Siguiente</button>'
            + '</div>';
    }

    /* ---------------- Seguimiento por sistema ---------------- */
    function vistaSistemas() {
        return ''
            + '<div class="section-head"><div><h2>Seguimiento por sistema</h2>'
            + '<p>Cumplimiento por responsable y por sistema al corte ' + esc(fmt(S.corte)) + '.</p></div></div>'
            + tablaSistemas()
            + '<div class="section-head"><div><h2>Cumplimiento por responsable</h2></div></div>'
            + '<div class="te-scroll"><table class="te-tabla"><thead><tr>'
            + '<th>Responsable</th><th>Actividades</th><th>Finalizadas</th><th>Atrasadas</th><th>Cumplimiento</th></tr></thead><tbody>'
            + root.TeCalc.porResponsable(S.plan, S.corte).map(function (r) {
                return '<tr><td>' + esc(r.nombre) + '</td><td>' + r.total + '</td><td>' + r.finalizadas
                    + '</td><td>' + r.atrasadas + '</td><td>' + r.pct + '%</td></tr>';
            }).join("")
            + '</tbody></table></div>';
    }

    /* ---------------- Zonas ---------------- */
    function vistaZonas() {
        return ''
            + '<div class="section-head"><div><h2>Avance por zona y frente</h2></div></div>'
            + '<div class="zones">' + tarjetasZonas() + '</div>'
            + '<div class="te-scroll" style="margin-top:16px"><table class="te-tabla"><thead><tr>'
            + '<th>Zona</th><th>Bombas</th><th>Instaladas</th><th>%</th></tr></thead><tbody>'
            + root.TeCalc.porZona(S.plan, S.corte).map(function (z) {
                return '<tr><td>' + esc(z.zona) + '</td><td>' + z.bombas + '</td><td>' + z.instaladas
                    + '</td><td>' + z.pct + '%</td></tr>';
            }).join("")
            + '</tbody></table></div>';
    }

    /* ---------------- Carga de trabajo ---------------- */
    function vistaCarga() {
        var meses = root.TeCalc.cargaMensual(S.plan);
        var max = meses.reduce(function (a, b) { return Math.max(a, b.total); }, 0) || 1;
        return ''
            + '<div class="section-head"><div><h2>Balance de carga de trabajo</h2>'
            + '<p>Actividades con inicio planificado por mes (no equivalen a cuadrillas confirmadas).</p></div></div>'
            + '<div class="te-scroll"><table class="te-tabla"><thead><tr>'
            + '<th>Mes</th><th>Actividades</th><th>Finalizadas</th><th>Carga</th></tr></thead><tbody>'
            + meses.map(function (m) {
                var w = Math.round(m.total * 100 / max);
                return '<tr><td>' + esc(m.mes) + '</td><td>' + m.total + '</td><td>' + m.finalizadas
                    + '</td><td><div class="te-bar"><i style="width:' + w + '%"></i></div></td></tr>';
            }).join("")
            + '</tbody></table></div>';
    }

    /* ---------------- Gestión de activos ---------------- */
    function vistaActivos(p) {
        var recDocs = [
            ["act", "Acta de entrega y recepción técnica"],
            ["test", "Protocolos de pruebas y validación de variables"],
            ["ident", "Identificación de componentes mantenibles"],
            ["docs", "Planos as-built, manuales y documentación técnica"]
        ];
        var bombas = S.plan.pumps.slice(0, 200);
        return ''
            + '<div class="section-head"><div><h2>Gestión de activos</h2>'
            + '<p>Recepción técnica e incorporación al EAM. Se separa el avance de actividades de la recepción real.</p></div></div>'
            + '<div class="te-grid-3">'
            + '<article class="te-kpi"><small>Bombas en el plan</small><strong>' + S.plan.pumps.length + '</strong><span>Alcance Te</span></article>'
            + '<article class="te-kpi"><small>Recepciones registradas</small><strong>' + S.recepciones.length + '</strong><span>TeRecepciones</span></article>'
            + '<article class="te-kpi"><small>Entregables</small><strong>' + S.entregables.length + '</strong><span>TeEntregables</span></article>'
            + '</div>'
            + '<div class="section-head"><div><h2>Documentación de recepción</h2></div></div>'
            + '<div class="te-scroll"><table class="te-tabla"><thead><tr><th>Código</th><th>Frente</th>'
            + '<th>Avance</th><th>Instalada</th><th>Recepción</th></tr></thead><tbody>'
            + bombas.map(function (b) {
                var r = root.TeCalc.resumenBomba(b, S.corte);
                var rec = S.recepciones.filter(function (x) {
                    return String(x.CodigoBomba || "").toUpperCase() === String(b.code).toUpperCase();
                })[0];
                return '<tr><td><b>' + esc(b.code) + '</b></td><td>' + esc(frenteNombre(b.front)) + '</td>'
                    + '<td>' + r.pct + '%</td><td>' + (r.instalada ? 'Sí' : 'No') + '</td>'
                    + '<td>' + (rec ? esc(rec.Estado || rec.RecepcionTecnica || "Registrada") : 'Sin registro') + '</td></tr>';
            }).join("")
            + '</tbody></table></div>'
            + '<div class="section-head"><div><h2>Documentos de recepción exigidos</h2></div></div>'
            + '<ul style="padding-left:18px;color:#3b565b;font-size:13px">'
            + recDocs.map(function (d) { return '<li>' + esc(d[1]) + '</li>'; }).join("")
            + '</ul>'
            + (p.esAdmin && p.recepciones
                ? '<p style="font-size:12px;color:#5d6f72">Edición de recepciones habilitada para tu rol.</p>'
                : '<p style="font-size:12px;color:#5d6f72">Consulta de recepciones. La edición requiere permiso de Administrador.</p>');
    }

    /* ---------------- Avances ---------------- */
    function vistaAvances(p) {
        var ult = S.avances.slice().sort(function (a, b) {
            return String(b.FechaRegistro || "").localeCompare(String(a.FechaRegistro || ""));
        }).slice(0, 100);
        return ''
            + '<div class="section-head"><div><h2>Registro de avances</h2>'
            + '<p>Histórico append-only en TeAvances. Cada escritura conserva avance anterior y nuevo.</p></div></div>'
            + '<div class="te-scroll"><table class="te-tabla"><thead><tr>'
            + '<th>Fecha</th><th>Actividad</th><th>Bomba</th><th>Avance</th><th>Responsable</th><th>Observaciones</th></tr></thead><tbody>'
            + (ult.length ? ult.map(function (a) {
                return '<tr><td>' + esc(fmt(a.FechaEfectiva || a.FechaRegistro)) + '</td>'
                    + '<td>' + esc(a.IdActividad || "") + '</td><td>' + esc(a.CodigoEquipoPlan || "") + '</td>'
                    + '<td>' + esc((a.AvanceAnterior === null || a.AvanceAnterior === undefined ? '—' : a.AvanceAnterior) + ' → '
                        + (a.AvanceNuevo === null || a.AvanceNuevo === undefined ? '—' : a.AvanceNuevo)) + '</td>'
                    + '<td>' + esc(a.Responsable || "") + '</td><td>' + esc(a.Observaciones || "") + '</td></tr>';
            }).join("") : '<tr><td colspan="6"><div class="te-vacio">Sin avances registrados en TeAvances.</div></td></tr>')
            + '</tbody></table></div>'
            + (p.esAdmin && p.registrarAvance
                ? formularioAvance()
                : '<p style="font-size:12px;color:#5d6f72;margin-top:12px">'
                  + esc(p.motivoBloqueo || "Solo Administrador puede registrar avances.") + '</p>');
    }

    function formularioAvance() {
        var sistemas = {};
        S.plan.pumps.forEach(function (pp) { sistemas[pp.system] = true; });
        return ''
            + '<div class="section-head"><div><h2>Registrar avance</h2>'
            + '<p>El cambio se guarda en TeAvances y luego se confirma con relectura.</p></div></div>'
            + '<div class="fields te-grid-2">'
            + '  <label class="field"><span>Bomba</span><select data-te="av-bomba">'
            + S.plan.pumps.map(function (pp) {
                return '<option value="' + esc(pp.code) + '">' + esc(pp.code + ' · ' + pp.system + ' ' + (pp.line || '')) + '</option>';
            }).join("")
            + '  </select></label>'
            + '  <label class="field"><span>Actividad</span><select data-te="av-actividad">'
            + S.plan.pumps[0].plan.map(function (t) {
                return '<option value="' + esc(t.id) + '">' + esc(t.id + ' · ' + t.name) + '</option>';
            }).join("")
            + '  </select></label>'
            + '  <label class="field"><span>Avance nuevo (%)</span>'
            + '<input type="number" min="0" max="100" data-te="av-nuevo" placeholder="0 - 100"></label>'
            + '  <label class="field"><span>Observaciones</span>'
            + '<input type="text" data-te="av-obs" placeholder="Detalle del avance"></label>'
            + '</div>'
            + '<div style="margin-top:10px"><button type="button" class="primary" data-te="av-guardar">Registrar avance</button></div>';
    }

    /* ---------------- Entregables ---------------- */
    function vistaEntregables(p) {
        return ''
            + '<div class="section-head"><div><h2>Entregables transversales</h2>'
            + '<p>Plan de entregables (TeEntregables).</p></div></div>'
            + '<div class="te-scroll"><table class="te-tabla"><thead><tr>'
            + '<th>Código</th><th>Nombre</th><th>Frente</th><th>Responsable</th>'
            + '<th>Compromiso</th><th>Entrega real</th><th>Avance</th><th>Estado</th></tr></thead><tbody>'
            + (S.entregables.length ? S.entregables.map(function (e) {
                return '<tr><td>' + esc(e.CodigoEntregable || "") + '</td><td>' + esc(e.Nombre || "") + '</td>'
                    + '<td>' + esc(e.Frente || "") + '</td><td>' + esc(e.Responsable || "") + '</td>'
                    + '<td>' + esc(fmt(e.FechaCompromiso)) + '</td><td>' + esc(fmt(e.FechaEntregaReal)) + '</td>'
                    + '<td>' + (e.Avance === null || e.Avance === undefined ? '—' : e.Avance + '%') + '</td>'
                    + '<td>' + esc(e.Estado || "") + '</td></tr>';
            }).join("") : '<tr><td colspan="8"><div class="te-vacio">Sin entregables registrados en TeEntregables.</div></td></tr>')
            + '</tbody></table></div>';
    }

    /* ---------------- Helpers de vista ---------------- */
    function chip(texto) {
        var t = String(texto || "");
        var tipo = t === "Finalizada" ? "green"
            : t === "En ejecución" ? "amber"
            : t === "Atrasada" ? "red"
            : t === "Pendiente" ? "pending" : "gray";
        return '<span class="chip ' + tipo + '">' + esc(t) + '</span>';
    }

    function frenteNombre(id) {
        var f = S.plan.fronts.filter(function (x) { return x.id === id; })[0];
        return f ? f.name : "Sin frente";
    }

    /* Iconos SVG locales (Lucide, 20 px). */
    function icono(nombre) {
        var paths = {
            "Resumen": '<rect x="3" y="3" width="7" height="9"/><rect x="14" y="3" width="7" height="5"/><rect x="14" y="12" width="7" height="9"/><rect x="3" y="16" width="7" height="5"/>',
            "Flujo": '<rect x="3" y="3" width="8" height="8" rx="2"/><rect x="13" y="13" width="8" height="8" rx="2"/><path d="M11 7h4a2 2 0 0 1 2 2v4"/>',
            "Plan": '<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
            "Cronograma": '<path d="M3 6h18M3 12h12M3 18h8"/>',
            "Detalle": '<path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/>',
            "Sistemas": '<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a15 15 0 0 1 0 18 15 15 0 0 1 0-18z"/>',
            "Zonas": '<path d="M12 21s7-6.2 7-11a7 7 0 1 0-14 0c0 4.8 7 11 7 11z"/><circle cx="12" cy="10" r="2.6"/>',
            "Carga": '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
            "Activos": '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M8 15h8"/>',
            "Avances": '<path d="M3 17l6-6 4 4 7-7"/><path d="M14 8h6v6"/>',
            "Entregables": '<path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/>'
        };
        var d = paths[nombre] || '<circle cx="12" cy="12" r="9"/>';
        return '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" '
            + 'stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + d + '</svg>';
    }

    /* ------------------------------------------------------------------
       EVENTOS
       ------------------------------------------------------------------ */
    function enlazarEventos(cont) {
        cont.onclick = function (ev) {
            var el = ev.target.closest ? ev.target.closest("[data-te]") : null;
            if (!el || !cont.contains(el)) return;
            var acc = el.getAttribute("data-te");
            if (acc === "sec") {
                S.seccion = el.getAttribute("data-seccion");
                S.mensaje = "";
                render();
                return;
            }
            if (acc === "exportar") { accionExportar(); return; }
            if (acc === "actualizar") { accionActualizar(); return; }
            if (acc === "guardar") { accionGuardar(); return; }
            if (acc === "pag-ant") { S.pagPlan = Math.max(0, S.pagPlan - 1); render(); return; }
            if (acc === "pag-sig") { S.pagPlan += 1; render(); return; }
            if (acc === "av-guardar") { accionRegistrarAvance(); return; }
            if (acc === "frente") {
                S.seccion = "Zonas";
                render();
                return;
            }
        };

        cont.onchange = function (ev) {
            var el = ev.target;
            if (!el || !el.getAttribute) return;
            var acc = el.getAttribute("data-te");
            if (acc === "filtro-estado") { S.filtroEstado = el.value; S.pagPlan = 0; render(); }
            if (acc === "filtro-sistema") { S.filtroSistema = el.value; S.pagPlan = 0; render(); }
            if (acc === "av-bomba") { pintarActividadesDeBomba(el.value); }
        };

        cont.oninput = function (ev) {
            var el = ev.target;
            if (!el || !el.getAttribute) return;
            if (el.getAttribute("data-te") === "buscar-detalle") {
                S.busqueda = el.value;
                S.pagPlan = 0;
                renderConFoco("buscar-detalle", el.value, el.selectionStart);
            }
        };
    }

    function renderConFoco(marca, valor, pos) {
        render();
        var cont = document.getElementById("te-app");
        var el = cont.querySelector('[data-te="' + marca + '"]');
        if (!el) return;
        el.value = valor;
        el.focus();
        try { el.setSelectionRange(pos, pos); } catch (e) { /* no aplica a todos */ }
    }

    function pintarActividadesDeBomba(codigo) {
        var b = S.plan.pumps.filter(function (p) { return p.code === codigo; })[0];
        var sel = document.querySelector('[data-te="av-actividad"]');
        if (!b || !sel) return;
        sel.innerHTML = (b.plan || []).map(function (t) {
            return '<option value="' + esc(t.id) + '">' + esc(t.id + ' · ' + t.name) + '</option>';
        }).join("");
    }

    /* ---------------- Acciones ---------------- */
    function accionExportar() {
        try {
            var r = root.TeExport.exportar({
                plan: S.plan,
                corte: S.corte,
                avances: S.avances,
                entregables: S.entregables,
                recepciones: S.recepciones
            });
            S.mensaje = "Exportado: " + r.archivo + " (" + r.hojas.join(", ") + ").";
        } catch (e) {
            S.mensaje = "No se pudo exportar: " + ((e && e.message) || e);
        }
        render();
    }

    function accionActualizar() {
        if (S.sucio && !window.confirm("¿Descartar los cambios sin guardar y recargar desde SharePoint?")) return;
        S.sucio = false;
        S.mensaje = "";
        S.cargando = true;
        root.TeApi.limpiarCache();
        render();
        iniciar();
    }

    function accionGuardar() {
        /* El módulo no mantiene un borrador masivo: cada cambio se registra
           en el momento (TeAvances). El botón solo confirma el estado. */
        if (!S.permisos || !S.permisos.escribir) {
            S.mensaje = (S.permisos && S.permisos.motivoBloqueo) || "Sin permiso de escritura.";
            render();
            return;
        }
        S.sucio = false;
        S.mensaje = "Cambios sincronizados con SharePoint.";
        render();
    }

    function accionRegistrarAvance() {
        var p = S.permisos;
        if (!p || !p.registrarAvance) {
            S.mensaje = "No autorizado para registrar avances.";
            render();
            return;
        }
        if (!navigator.onLine) {
            S.mensaje = "Sin conexión: no se registró el avance. Se conserva lo digitado.";
            render();
            return;
        }
        var bomba = document.querySelector('[data-te="av-bomba"]');
        var act = document.querySelector('[data-te="av-actividad"]');
        var nuevo = document.querySelector('[data-te="av-nuevo"]');
        var obs = document.querySelector('[data-te="av-obs"]');
        if (!bomba || !act || !nuevo) return;
        var val = nuevo.value === "" ? null : Number(nuevo.value);
        if (val === null || isNaN(val) || val < 0 || val > 100) {
            S.mensaje = "Indica un avance entre 0 y 100.";
            render();
            return;
        }
        var anterior = null;
        S.plan.pumps.forEach(function (pp) {
            if (pp.code !== bomba.value) return;
            (pp.plan || []).forEach(function (t) { if (t.id === act.value) anterior = t.pct; });
        });

        S.guardando = true;
        var datos = {
            Title: act.value,
            CodigoProyecto: "TELEMETRIA",
            IdActividad: act.value,
            CodigoEquipoPlan: bomba.value,
            FechaEfectiva: root.TeCalc.hoyBogota(),
            FechaRegistro: new Date().toISOString(),
            AvanceAnterior: anterior,
            AvanceNuevo: val,
            Responsable: (p.rol || ""),
            Observaciones: (obs && obs.value) || "",
            Fuente: "Intranet Telemetria"
        };
        root.TeApi.crear(root.TeApi.LISTAS.avances, datos).then(function (r) {
            return root.TeApi.releer(root.TeApi.LISTAS.avances, r.item && r.item.Id).then(function (rr) {
                if (!rr.ok || !rr.item) throw new Error("No se confirmó el avance en SharePoint.");
                S.avances.push(rr.item);
                S.plan.pumps.forEach(function (pp) {
                    if (pp.code !== bomba.value) return;
                    (pp.plan || []).forEach(function (t) {
                        if (t.id === act.value) t.pct = val;
                    });
                });
                S.guardando = false;
                S.mensaje = "Avance registrado y verificado en SharePoint.";
                render();
            });
        }).catch(function (e) {
            S.guardando = false;
            S.mensaje = "Error al registrar el avance: " + ((e && e.message) || e);
            render();
        });
    }

    root.TeApp = { iniciar: iniciar, estado: function () { return S; } };

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", iniciar);
    } else {
        iniciar();
    }
})(window);
