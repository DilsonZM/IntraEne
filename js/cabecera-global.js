/* ============================================================================
   CABECERA GLOBAL BLANCA + MENÚ HAMBURGUESA (v17.70)
   ----------------------------------------------------------------------------
   Réplica del encabezado de Reporte Base Monitoreo (Registro-Diario.aspx) para
   las páginas de la app que deben ofrecer el MISMO marco de navegación:

       · Botón hamburguesa.
       · Icono institucional.
       · Nombre de la vista (texto parametrizable).
       · Botón actualizar.
       · Indicador de conexión.
       · Drawer lateral con los accesos de la app.

   No carga registro-diario.js: solo reproduce la cabecera, el cajón y su
   comportamiento. Las notificaciones operativas siguen siendo exclusivas de
   Base Monitoreo.
   ============================================================================ */
(function (root) {
    "use strict";

    /* ---------- Navegación única de la app -------------------------------
       v17.76: un solo mapa de destinos. Antes cada página/render construía sus
       propias URLs y alguna quedó apuntando a un archivo inexistente
       (Reportar-Movimiento.v1756.aspx) o duplicando parámetros. Aquí se
       declara el destino real y la URL base se resuelve con URL/URLSearchParams
       para no romper la ruta real del sitio SharePoint. */
    var DESTINOS = {
        matriz: {
            titulo: "Reporte Base Monitoreo",
            sub: "Vista general por tajo y línea",
            archivo: "Registro-Diario.aspx",
            params: { modo: "matriz" },
            icono: "base"
        },
        flota: {
            titulo: "Gestión integral de flota",
            sub: "Disponibilidad, oferta e inventario",
            archivo: "Estado-Activos.aspx",
            params: { vista: "estado" },
            icono: "estado"
        },
        horas: {
            titulo: "Reportar fin de turno",
            sub: "Horas operativas y cierre",
            archivo: "Registro-Diario.aspx",
            params: { modo: "horas" },
            icono: "hours"
        },
        estado: {
            titulo: "Reportar cambio de estado",
            sub: "Operativo, Standby o Down",
            archivo: "Registro-Diario.aspx",
            params: { modo: "estado" },
            icono: "cond"
        },
        movimiento: {
            titulo: "Reportar movimiento",
            sub: "Ubicación, montaje y condición",
            archivo: "Estado-Activos.aspx",
            params: { vista: "movimientos", modo: "campo" },
            icono: "mov"
        },
        mapa: {
            titulo: "Mapa de bombeo",
            sub: "Vista general de tajos y líneas",
            archivo: "Bombeo.aspx",
            params: {},
            icono: "mapa"
        },
        qr: {
            titulo: "Acceso rápido (QR)",
            sub: "Pantalla principal de accesos",
            archivo: "Acceso-Bombeo.aspx",
            params: {},
            icono: "qr"
        },
        conciliacion: {
            titulo: "Conciliación de movimientos",
            sub: "Pendientes y cierre histórico",
            archivo: "Conciliacion-Movimientos.aspx",
            params: {},
            icono: "conc"
        }
    };
    var ORDEN = ["mapa", "matriz", "flota", "horas", "estado", "movimiento", "qr", "conciliacion"];

    function urlDe(clave) {
        var d = DESTINOS[clave];
        if (!d) return "";
        var u;
        try {
            var base = root.location ? root.location.href : "";
            u = new URL(d.archivo, base);
            Object.keys(d.params || {}).forEach(function (k) {
                u.searchParams.set(k, d.params[k]);
            });
            return u.href;
        } catch (e) {
            /* Respaldo sin URL(): construir relativo. */
            var p = Object.keys(d.params || {}).map(function (k) {
                return encodeURIComponent(k) + "=" + encodeURIComponent(d.params[k]);
            }).join("&");
            return d.archivo + (p ? "?" + p : "");
        }
    }

    var ICONOS = {
        "hours": "<circle cx='12' cy='12' r='9'/><path d='M12 7v5l3.5 2'/>",
        "estado": "<path d='M13 2L4.5 13.5h6L11 22l8.5-11.5h-6L13 2z'/>",
        "base": "<rect x='3' y='3' width='7.5' height='11' rx='2'/><rect x='13.5' y='3' width='7.5' height='6.5' rx='2'/><rect x='13.5' y='12.5' width='7.5' height='8.5' rx='2'/><rect x='3' y='17' width='7.5' height='4' rx='2'/>",
        "qr": "<rect x='3.5' y='3.5' width='7' height='7' rx='1.6'/><rect x='13.5' y='3.5' width='7' height='7' rx='1.6'/><rect x='3.5' y='13.5' width='7' height='7' rx='1.6'/><path d='M13.5 13.5h2.6v2.6h-2.6zM18.4 13.5h2.1v2.1'/><path d='M13.5 18.1v2.4M18.1 18.1h2.4v2.4'/>",
        "mapa": "<path d='M9 4L3 6.5v13L9 17l6 2.5 6-2.5v-13L15 6.5 9 4z'/><path d='M9 4v13M15 6.5v13'/>",
        "mov": "<path d='M4 7h13l-3-3M20 17H7l3 3'/>",
        "cond": "<path d='M13 2L4.5 13.5h6L11 22l8.5-11.5h-6L13 2z'/>",
        "conc": "<path d='M4 6h16M4 12h16M4 18h10'/><path d='m15 15 3 3-3 3'/>",
        "salir": "<path d='M15 3h4a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-4'/><path d='M10 17l-5-5 5-5'/><path d='M5 12h11'/>"
    };
    function svg(nombre) {
        return "<svg viewBox='0 0 24 24' width='22' height='22' fill='none' stroke='currentColor'"
            + " stroke-width='1.9' stroke-linecap='round' stroke-linejoin='round' aria-hidden='true'>"
            + (ICONOS[nombre] || "") + "</svg>";
    }

    var _inst = null;

    /* Monta cabecera + drawer al inicio del cuerpo.
       opciones = { titulo, vistaActual, onRefrescar, onCambiarVista } */
    function montar(opciones) {
        /* Si se invoca desde <head> (páginas que montan solo el cajón) el
           body aún no existe: se espera al DOM. */
        if (!document.body) {
            document.addEventListener("DOMContentLoaded", function () { montar(opciones); },
                { once: true });
            return null;
        }
        if (_inst) quitar();
        var o = opciones || {};
        _inst = { opciones: o, listeners: [] };

        var cont = document.createElement("div");
        cont.className = "cg-root";
        /* v17.78 — `soloDrawer:true` monta solo el cajón (para páginas con su
           propia cabecera, como el mapa de bombeo o la conciliación): nunca
           se duplican encabezados. El botón hamburguesa lo aporta la página. */
        var soloDrawer = o.soloDrawer === true;
        if (soloDrawer) {
            cont.innerHTML = "<div class='rd-drawer-velo' id='cg-drawer-velo' hidden></div>"
                + "<aside class='rd-drawer' id='cg-drawer' aria-label='Menú de la app' aria-hidden='true'>"
                + tarjetaPerfil()
                + "<div class='rd-drawer-cuerpo' id='cg-drawer-cuerpo'>"
                + menuNavHtml()
                + menuSyncHtml()
                + (root.MenuGlobal ? root.MenuGlobal.htmlAjustes() : "")
                + "</div>"
                + ((root.MenuGlobal && root.MenuGlobal.htmlPie)
                    ? root.MenuGlobal.htmlPie()
                    : "<div class='rd-drawer-pie'><span class='rd-drawer-ver' id='cg-version-2'>v—</span>"
                      + "<span class='rd-drawer-chequeo' id='cg-chequeo-2'>Sin verificar</span></div>")
                + "</aside>";
            _inst.cont = cont;
            document.body.appendChild(cont);
            enlazar(cont, "#cg-drawer-cerrar", "click", cerrar);
            enlazar(cont, "#cg-drawer-velo", "click", cerrar);
            /* Botón hamburguesa de la propia página (mapa, conciliación). */
            Array.prototype.forEach.call(
                document.querySelectorAll("[data-cg-menu-btn]"), function (b) {
                    if (b.__cgMenuBtn) return;
                    b.__cgMenuBtn = true;
                    b.addEventListener("click", function (ev) {
                        ev.preventDefault();
                        if (document.getElementById("cg-drawer").classList.contains("is-abierto")) {
                            cerrar();
                        } else {
                            if (_inst) _inst.abridor = b;
                            abrir();
                        }
                    });
                });
            enlazar(document, null, "keydown", function (ev) { if (ev.key === "Escape") cerrar(); });
            enlazar(root, null, "online", function () { pintarConexion(true); });
            enlazar(root, null, "offline", function () { pintarConexion(false); });
            pintarConexion(navigator.onLine !== false);
            cargarPerfil(cont);
            if (root.MenuGlobal) {
                root.MenuGlobal.enlazarAjustes(cont);
                root.MenuGlobal.pintarPie(cont);
            }
            /* La versión se toma del script de esta página (menu-global.js). */
            if (root.MenuGlobal && root.MenuGlobal.versionActiva) {
                var vEl = cont.querySelector(".rd-drawer-ver");
                if (vEl && (!vEl.textContent || vEl.textContent === "v—")) {
                    vEl.textContent = root.MenuGlobal.versionActiva();
                }
            }
            enlazar(cont, "#cg-drawer", "click", function (ev) {
                var b = ev.target.closest("[data-cg-nav]");
                if (!b) return;
                var destino = b.getAttribute("data-cg-nav");
                if (destino === "administracion") {
                    cerrar();
                    if (root.PanelAdmin && typeof root.PanelAdmin.abrir === "function") {
                        root.PanelAdmin.abrir();
                        return;
                    }
                    /* Sin panel en esta página se abre en Registro Diario;
                       `?admin=1` lo abre al cargar. */
                    root.location.href = urlAdmin();
                    return;
                }
                var h = b.getAttribute("data-href");
                if (h) { root.location.href = h; return; }
                cerrar();
            });
            reflejarActivo(cont);
            return cont;
        }
        cont.innerHTML = "<header class='rd-app-head' role='banner'>"
            + "<button type='button' class='rd-app-menu' id='cg-btn-menu'"
            + " aria-label='Abrir menú' aria-expanded='false' aria-controls='cg-drawer'>"
            + "<i class='fas fa-bars' aria-hidden='true'></i></button>"
            + "<div class='rd-app-marca'>"
            + "<span class='rd-app-logo' aria-hidden='true'><i class='fas fa-water'></i></span>"
            + "<span class='rd-app-marca-txt' id='cg-titulo'></span></div>"
            + "<button type='button' class='rd-app-refrescar' id='cg-btn-refrescar'"
            + " aria-label='Actualizar datos' title='Actualizar datos'>"
            + "<svg viewBox='0 0 24 24' width='18' height='18' aria-hidden='true' fill='none'"
            + " stroke='currentColor' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'>"
            + "<path d='M20 11a8 8 0 1 0-2.3 5.7'/><path d='M20 4v7h-7'/></svg></button>"
            + "<span class='rd-conexion' id='cg-conexion' role='status' aria-live='polite'>"
            + "<i class='rd-conexion-dot' aria-hidden='true'></i>"
            + "<span id='cg-conexion-txt'>En línea</span></span>"
            + "</header>"
            + "<div class='rd-drawer-velo' id='cg-drawer-velo' hidden></div>"
            + "<aside class='rd-drawer' id='cg-drawer' aria-label='Menú de la app' aria-hidden='true'>"
            + tarjetaPerfil()
            + "<div class='rd-drawer-cuerpo' id='cg-drawer-cuerpo'>"
            + menuNavHtml()
            + menuSyncHtml()
            + (root.MenuGlobal ? root.MenuGlobal.htmlAjustes() : "")
            + "</div>"
            + ((root.MenuGlobal && root.MenuGlobal.htmlPie)
                ? root.MenuGlobal.htmlPie()
                : "<div class='rd-drawer-pie'><span class='rd-drawer-ver' id='cg-version'>v—</span>"
                  + "<span class='rd-drawer-chequeo' id='cg-chequeo'>Sin verificar</span></div>")
            + "</aside>";

        /* v17.76 — si la página trae el encabezado estático (para que el
           usuario vea la cabecera definitiva mientras cargan los scripts), se
           sustituye en el mismo tick: nunca hay dos cabeceras ni un hueco. */
        var estatico = document.getElementById("cg-head-static");
        if (estatico && estatico.parentNode) {
            estatico.parentNode.insertBefore(cont, estatico);
            estatico.parentNode.removeChild(estatico);
        } else {
            document.body.insertBefore(cont, document.body.firstChild);
        }
        _inst.cont = cont;
        var tit = cont.querySelector("#cg-titulo");
        if (tit) tit.textContent = o.titulo || "Estado de Activos";

        enlazar(cont, "#cg-btn-menu", "click", function () {
            if (_inst) _inst.abridor = document.getElementById("cg-btn-menu");
            abrir();
        });
        enlazar(cont, "#cg-drawer-cerrar", "click", cerrar);
        enlazar(cont, "#cg-drawer-velo", "click", cerrar);
        enlazar(cont, "#cg-btn-refrescar", "click", function () {
            if (typeof o.onRefrescar === "function") o.onRefrescar();
        });
        enlazar(document, null, "keydown", function (ev) {
            if (ev.key === "Escape") cerrar();
        });
        /* Conexión real del navegador */
        enlazar(root, null, "online", function () { pintarConexion(true); });
        enlazar(root, null, "offline", function () { pintarConexion(false); });
        pintarConexion(navigator.onLine !== false);
        pintarVersion(cont);
        cargarPerfil(cont);
        /* Ajustes persistentes, sincronización real y pie del menú (v17.77). */
        if (root.MenuGlobal) {
            root.MenuGlobal.enlazarAjustes(cont);
            root.MenuGlobal.pintarPie(cont);
        }
        /* Sincronizar ahora: si la página expone su cola (Registro Diario), la
           sube; si no, solo refresca el estado leído. */
        enlazar(cont, "#cg-drawer", "click", function (ev) {
            var b = ev.target.closest("[data-menu-sincronizar]");
            if (!b) return;
            if (root.RegistroDiario && typeof root.RegistroDiario.sincronizar === "function") {
                try { root.RegistroDiario.sincronizar(); } catch (e) { /* noop */ }
            }
            var s = root.MenuGlobal ? root.MenuGlobal.estadoSync() : { estado: "desconocido" };
            var caja = cont.querySelector("[data-menu-grupo='sincronizacion']");
            if (caja && root.MenuGlobal) {
                caja.outerHTML = root.MenuGlobal.htmlSync(s.estado);
            }
        });
        _inst.titulo = function (t) {
            var el = document.getElementById("cg-titulo");
            if (el && t) el.textContent = t;
        };
        /* Navegación del cajón: delegación real sobre el cajón (antes
           querySelector tomaba solo el primer botón y los demás no navegaban). */
        enlazar(cont, "#cg-drawer", "click", function (ev) {
            var b = ev.target.closest("[data-cg-nav]");
            if (!b) return;
            var destino = b.getAttribute("data-cg-nav");
            /* Administración: si esta página trae el panel (Registro Diario),
               se abre en el sitio; si no, se navega a Registro Diario con el
               panel abierto. Va antes del manejo genérico de enlaces. */
            if (destino === "administracion") {
                cerrar();
                if (root.PanelAdmin && typeof root.PanelAdmin.abrir === "function") {
                    root.PanelAdmin.abrir();
                    return;
                }
                root.location.href = urlAdmin();
                return;
            }
            /* Navegación DENTRO de la misma página: la aplicación decide si
               puede cambiar de sección sin recargar (callback). Si no puede o
               el destino es otro archivo, navega con la URL resuelta. */
            var href = b.getAttribute("data-href");
            if (typeof o.onCambiarVista === "function") {
                var manejado = o.onCambiarVista(destino);
                if (manejado === true) { cerrar(); return; }
            }
            if (href) { root.location.href = href; return; }
            cerrar();
        });
        reflejarActivo(cont);
        return cont;
    }

    /* Marca un único acceso como ACTIVO. Se recalcula al montar y cada vez que
       cambia la sección (una sola fuente: ruta + parámetros). */
    function reflejarActivo(ctx) {
        var raiz = ctx || (_inst && _inst.cont);
        if (!raiz) return;
        var activo = activoDeUrl();
        Array.prototype.forEach.call(raiz.querySelectorAll("[data-cg-nav]"), function (b) {
            var es = cmp(b.getAttribute("data-cg-nav")) === cmp(activo);
            b.classList.toggle("is-activo", es);
            if (es) b.setAttribute("aria-current", "page");
            else b.removeAttribute("aria-current");
        });
    }

    /* Oculta los grupos que quedan sin ningún acceso visible (p. ej. Gestión
       cuando el rol no es Administrador). */
    function reflejarGrupos(cont) {
        var raiz = cont || (_inst && _inst.cont);
        if (!raiz) return;
        Array.prototype.forEach.call(raiz.querySelectorAll("[data-menu-grupo]"), function (g) {
            var items = g.querySelectorAll(".rd-nav-item");
            /* Sincronización y Ajustes no son listas de navegación: su contenido
               no se evalúa por visibilidad de accesos. */
            if (!items.length) return;
            var hay = false;
            Array.prototype.forEach.call(items, function (b) { if (!b.hidden) hay = true; });
            g.hidden = !hay;
        });
    }

    function tarjetaPerfil() {
        return "<div class='rd-perfil'><span class='rd-perfil-avatar' data-rd-avatar aria-hidden='true'>"
            + "<span class='rd-perfil-iniciales' id='cg-avatar-ini'>?</span>"
            + "<img class='rd-perfil-foto' id='cg-avatar-foto' alt='' hidden></span>"
            + "<div class='rd-perfil-txt'><strong class='rd-perfil-nombre' id='cg-usuario'>?</strong>"
            + "<div class='rd-perfil-chips'>"
            + "<span class='rd-chip-rol' id='cg-rol'>Verificando…</span>"
            + "<span class='rd-chip-conex is-online'><i class='rd-chip-conex-dot' aria-hidden='true'></i>"
            + "<span id='cg-chip-conex'>En línea</span></span></div></div>"
            + "<button type='button' class='rd-perfil-cerrar' id='cg-drawer-cerrar' aria-label='Cerrar menú'>"
            + "<svg viewBox='0 0 24 24' width='18' height='18' fill='none' stroke='currentColor'"
            + " stroke-width='2' stroke-linecap='round' aria-hidden='true'>"
            + "<path d='M6 6l12 12M18 6L6 18'/></svg></button></div>";
    }

    /* Navegación agrupada del componente único (v17.77). Si MenuGlobal no
       estuviera cargado, se cae al listado plano anterior para no romper. */
    /* Respaldo plano (solo si MenuGlobal no llegó a cargar). */
    function navegacion() {
        var activo = activoDeUrl();
        return ORDEN.map(function (clave) {
            var d = DESTINOS[clave];
            var esActivo = cmp(clave) === cmp(activo);
            return "<button type='button' class='rd-nav-item" + (esActivo ? " is-activo" : "")
                + "' data-cg-nav='" + esc(clave) + "' data-href='" + esc(urlDe(clave))
                + "'" + (esActivo ? " aria-current='page'" : "")
                + "><span class='rd-nav-ico'>" + svg(d.icono) + "</span>"
                + "<span class='rd-nav-txt'><span class='rd-nav-tit'>" + esc(d.titulo)
                + "</span><span class='rd-nav-sub'>" + esc(d.sub) + "</span></span></button>";
        }).join("");
    }
    function menuNavHtml() {
        if (root.MenuGlobal && root.MenuGlobal.htmlNavegacion) {
            return root.MenuGlobal.htmlNavegacion({
                activo: activoDeUrl(),
                atributoNav: "data-cg-nav",
                incluirAdmin: true
            });
        }
        return "<nav class='rd-drawer-grupo' aria-labelledby='cg-nav-tit'>"
            + "<h3 class='rd-drawer-etq' id='cg-nav-tit'>Navegación</h3>" + navegacion() + "</nav>";
    }
    function menuSyncHtml() {
        if (!root.MenuGlobal || !root.MenuGlobal.htmlSync) return "";
        return root.MenuGlobal.htmlSync(root.MenuGlobal.estadoSync().estado);
    }

    function cmp(s) {
        return String(s == null ? "" : s).trim().toUpperCase();
    }
    function esc(s) {
        return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
            return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" })[c];
        });
    }

    /* Determina qué acceso global está ACTIVO según la ruta + parámetros.
       Devuelve la clave de DESTINOS o "". */
    function activoDeUrl() {
        var path = "";
        try { path = String(root.location.pathname || "").toLowerCase(); } catch (e) { path = ""; }
        var q = {};
        try {
            var u = new URL(root.location.href);
            u.searchParams.forEach(function (v, k) { q[k.toLowerCase()] = String(v || ""); });
        } catch (e) { /* noop */ }
        var archivo = path.split("/").pop() || "";
        if (archivo === "registro-diario.aspx") {
            var modo = (q.modo || "").toLowerCase();
            if (modo === "horas") return "horas";
            if (modo === "estado") return "estado";
            if (modo === "matriz" || modo === "") return "matriz";
            return "matriz";
        }
        if (archivo === "estado-activos.aspx") {
            var vista = (q.vista || "").toLowerCase();
            if (vista === "movimientos" && (q.modo || "").toLowerCase() === "campo") return "movimiento";
            return "flota";
        }
        if (archivo === "bombeo.aspx") return "mapa";
        if (archivo === "acceso-bombeo.aspx") return "qr";
        if (archivo === "conciliacion-movimientos.aspx") return "conciliacion";
        return "";
    }

    /* URL que abre el panel de Administración en Registro Diario. Se
       construye con URL/URLSearchParams y una sola vez. */
    function urlAdmin() {
        var base = urlDe("matriz");
        try {
            var u = new URL(base);
            u.searchParams.set("admin", "1");
            return u.href;
        } catch (e) {
            return base + (base.indexOf("?") >= 0 ? "&" : "?") + "admin=1";
        }
    }

    function enlazar(ctx, sel, evento, fn) {
        var el = sel ? ctx.querySelector(sel) : ctx;
        if (!el) return;
        el.addEventListener(evento, fn);
        _inst.listeners.push({ el: el, evento: evento, fn: fn });
    }

    function abrir() {
        var d = document.getElementById("cg-drawer");
        var v = document.getElementById("cg-drawer-velo");
        var b = document.getElementById("cg-btn-menu");
        if (!d) return;
        /* Estado REAL de la cola y del pie en el momento de abrir. */
        try {
            var s = root.MenuGlobal ? root.MenuGlobal.estadoSync().estado : "";
            var caja = d.querySelector("[data-menu-grupo='sincronizacion']");
            if (s && caja && root.MenuGlobal) caja.outerHTML = root.MenuGlobal.htmlSync(s);
            if (root.MenuGlobal) root.MenuGlobal.pintarPie(d);
            reflejarActivo(_inst && _inst.cont);
            reflejarGrupos(_inst && _inst.cont);
        } catch (e) { /* la apertura nunca depende del estado */ }
        d.classList.add("is-abierto");
        d.setAttribute("aria-hidden", "false");
        document.body.classList.add("rd-drawer-abierto");
        if (v) { v.hidden = false; requestAnimationFrame(function () { v.classList.add("is-visible"); }); }
        if (b) b.setAttribute("aria-expanded", "true");
        /* El botón de la propia página (.rm-menu-btn) también refleja el estado. */
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-cg-menu-btn]"), function (x) {
                x.setAttribute("aria-expanded", "true");
            });
        /* Deja el acceso ACTIVO a la vista: con 11 accesos + sincronización +
           ajustes, al abrir desde una vista de GESTIÓN el activo podía quedar
           cortado a mitad de la lista. */
        try {
            var cuerpo = d.querySelector(".rd-drawer-cuerpo");
            var act = d.querySelector(".rd-nav-item.is-activo");
            if (cuerpo && act) {
                var aa = act.getBoundingClientRect(), cc = cuerpo.getBoundingClientRect();
                if (aa.top < cc.top || aa.bottom > cc.bottom) {
                    cuerpo.scrollTop = Math.max(0, cuerpo.scrollTop + (aa.top - cc.top) - 12);
                }
            }
        } catch (e) { /* el scroll nunca impide abrir */ }
        var c = document.getElementById("cg-drawer-cerrar");
        if (c) c.focus();
    }
    function cerrar() {
        var d = document.getElementById("cg-drawer");
        var v = document.getElementById("cg-drawer-velo");
        var b = document.getElementById("cg-btn-menu");
        if (!d) return;
        d.classList.remove("is-abierto");
        d.setAttribute("aria-hidden", "true");
        document.body.classList.remove("rd-drawer-abierto");
        if (v) { v.classList.remove("is-visible"); setTimeout(function () { v.hidden = true; }, 200); }
        if (b) b.setAttribute("aria-expanded", "false");
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-cg-menu-btn]"), function (x) {
                x.setAttribute("aria-expanded", "false");
            });
        /* El foco vuelve al botón que abrió el menú. */
        try {
            var abridor = _inst && _inst.abridor;
            if (abridor && abridor.focus) abridor.focus();
            _inst && (_inst.abridor = null);
        } catch (e) { /* sin foco no pasa nada */ }
    }

    function pintarConexion(online) {
        var txt = document.getElementById("cg-conexion-txt");
        var chip = document.getElementById("cg-chip-conex");
        var nodo = document.getElementById("cg-conexion");
        if (txt) txt.textContent = online ? "En línea" : "Sin conexión";
        if (chip) chip.textContent = online ? "En línea" : "Sin conexión";
        if (nodo) nodo.classList.toggle("is-offline", !online);
    }
    /* Versión activa le\u00edda del propio `?v=` del script (igual que
       registro-diario.js): as\u00ed nunca miente sobre lo que sirvi\u00f3 SharePoint. */
    function versionDeScript() {
        try {
            var s = document.querySelector('script[src*="cabecera-global.js"]')
                || document.querySelector('script[src*="config.js"]');
            var m = s && /[?&]v=([0-9][0-9.]*)/.exec(s.getAttribute("src") || "");
            if (m) return "v" + m[1].replace(/\.$/, "");
        } catch (e) { /* sin pista de versi\u00f3n */ }
        return "";
    }
    function pintarVersion(cont) {
        if (root.MenuGlobal && root.MenuGlobal.pintarPie) {
            root.MenuGlobal.pintarPie(cont || document);
            return;
        }
        var v = versionDeScript() || (root.CONFIG && root.CONFIG.version) || "";
        var el = document.getElementById("cg-version");
        if (el) el.textContent = v ? (String(v).charAt(0) === "v" ? v : "v" + v) : "v—";
    }
    /* Fotografía del usuario de Microsoft 365 (/ _layouts/15/userphoto.aspx).
       Si no hay foto o falla la carga, se queda la inicial (nunca un icono roto). */
    function pintarFotoAvatar(cont, p) {
        var img = cont.querySelector("#cg-avatar-foto");
        if (!img || img.__cgFoto) return;
        var email = (p && (p.email || (p.usuario && p.usuario.Email || p.usuario.email))) || "";
        if (!email) {
            try {
                var cache = JSON.parse(root.localStorage.getItem("rd_usuario_v1") || "null");
                if (cache && cache.email) email = cache.email;
            } catch (e) { /* sin caché de usuario */ }
        }
        if (!email) return;
        img.__cgFoto = true;
        img.addEventListener("error", function () {
            img.hidden = true;
            img.removeAttribute("src");
        });
        img.addEventListener("load", function () {
            if (img.naturalWidth > 0) img.hidden = false;
        });
        img.src = "/_layouts/15/userphoto.aspx?size=M&username=" + encodeURIComponent(email);
    }

    function cargarPerfil(cont) {
        if (!root.SPApi || !root.SPApi.getPermisosBombeo) return;
        root.SPApi.getPermisosBombeo().then(function (p) {
            var u = (p && p.usuario) || {};
            var nombre = u.Title || "Usuario de la sesión";
            var n = document.getElementById("cg-usuario");
            var r = document.getElementById("cg-rol");
            var ini = document.getElementById("cg-avatar-ini");
            if (n) n.textContent = nombre;
            if (r) r.textContent = (p && p.rol) || (p && p.soloVista ? "Solo vista" : "—");
            if (ini) {
                var partes = nombre.replace(/\(.*\)/, "").trim().split(/[\s,]+/);
                ini.textContent = ((partes[0] || "?")[0] || "?").toUpperCase()
                    + ((partes[1] || "")[0] || "").toUpperCase();
            }
            pintarFotoAvatar(cont, p);
            /* Administración sólo para el rol autorizado (no es seguridad: es
               coherencia con el panel, que da 403 si no eres propietario). */
            var esAdmin = p && p.disponible !== false && !p.soloVista
                && cmp(p.rol) === "ADMINISTRADOR";
            var btnAdmin = cont.querySelector("[data-cg-nav='administracion']");
            if (btnAdmin) btnAdmin.hidden = !esAdmin;
            reflejarGrupos(cont);
        }).catch(function () { /* perfil no crítico */ });
    }

    function quitar() {
        if (!_inst) return;
        _inst.listeners.forEach(function (l) {
            try { l.el.removeEventListener(l.evento, l.fn); } catch (e) { /* noop */ }
        });
        if (_inst.cont && _inst.cont.parentNode) _inst.cont.parentNode.removeChild(_inst.cont);
        _inst = null;
    }

    root.CabeceraGlobal = {
        montar: montar,
        quitar: quitar,
        abrir: abrir,
        cerrar: cerrar,
        refrescarActivo: function () { if (_inst) reflejarActivo(_inst.cont); },
        urlDe: urlDe,
        DESTINOS: DESTINOS,
        _activo: activoDeUrl,
        _titulo: function (t) { if (_inst && _inst.titulo) _inst.titulo(t); }
    };
})(typeof window !== "undefined" ? window : globalThis);




