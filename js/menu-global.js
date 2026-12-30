/* ============================================================================
   MEN\u00da LATERAL GLOBAL \u2014 componente \u00fanico compartido (v17.77)
   ----------------------------------------------------------------------------
   UN solo modelo de navegaci\u00f3n, iconos, sincronizaci\u00f3n, ajustes y pie para
   todas las vistas: Registro Diario / Base Monitoreo / Horas / Cambio de
   estado (drawer `#rd-drawer`) y Estado de Activos / Reportar movimiento
   (drawer de CabeceraGlobal `#cg-drawer`).

   Aqu\u00ed vive la DECLARACI\u00d3N. Ninguna p\u00e1gina escribe URLs, iconos ni textos
   de navegaci\u00f3n por su cuenta.
   ============================================================================ */
(function (root) {
    "use strict";

    /* ---------- Iconos (Lucide, 24x24, trazo uniforme) ---------- */
    var ICONOS = {
        inicio: "<path d='M3 10.5 12 3l9 7.5'/><path d='M5 9.5V21h14V9.5'/><path d='M9.5 21v-6h5v6'/>",
        mapa: "<path d='M9 4 3 6.5v13L9 17l6 2.5 6-2.5v-13L15 6.5 9 4z'/><path d='M9 4v13M15 6.5v13'/>",
        base: "<rect x='3' y='3' width='7.5' height='11' rx='2'/><rect x='13.5' y='3' width='7.5' height='6.5' rx='2'/><rect x='13.5' y='12.5' width='7.5' height='8.5' rx='2'/><rect x='3' y='17' width='7.5' height='4' rx='2'/>",
        flota: "<path d='M3 8.5 12 4l9 4.5-9 4.5-9-4.5z'/><path d='M3 12.5 12 17l9-4.5'/><path d='M3 16.5 12 21l9-4.5'/>",
        estado: "<path d='M3 12h4l2.5-6 4 12 2.5-6h5'/>",
        horas: "<circle cx='12' cy='12' r='9'/><path d='M12 7v5l3.5 2'/>",
        movimiento: "<path d='M4 8h15l-3.5-3.5'/><path d='M20 16H5l3.5 3.5'/>",
        conciliacion: "<rect x='8' y='3' width='8' height='4' rx='1.2'/><path d='M8 5H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2'/><path d='m9.2 13.4 2 2 3.6-3.8'/>",
        admin: "<circle cx='12' cy='12' r='3'/><path d='M19.4 15a1.6 1.6 0 0 0 .33 1.77l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.6 1.6 0 0 0-1.77-.33 1.6 1.6 0 0 0-.97 1.47V21a2 2 0 1 1-4 0v-.1a1.6 1.6 0 0 0-1.05-1.46 1.6 1.6 0 0 0-1.77.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06A1.6 1.6 0 0 0 4.6 15a1.6 1.6 0 0 0-1.47-.97H3a2 2 0 1 1 0-4h.1a1.6 1.6 0 0 0 1.46-1.05 1.6 1.6 0 0 0-.33-1.77l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06A1.6 1.6 0 0 0 9 4.6h.07A1.6 1.6 0 0 0 10 3.13V3a2 2 0 1 1 4 0v.1a1.6 1.6 0 0 0 .97 1.47 1.6 1.6 0 0 0 1.77-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06A1.6 1.6 0 0 0 19.4 9v.07a1.6 1.6 0 0 0 1.47.93H21a2 2 0 1 1 0 4h-.1a1.6 1.6 0 0 0-1.5 1z'/>",
        sonido: "<path d='M11 5 6.5 9H3v6h3.5L11 19V5z'/><path d='M15.5 8.8a4.6 4.6 0 0 1 0 6.4'/><path d='M18.4 6a8.4 8.4 0 0 1 0 12'/>",
        alertas: "<path d='M18 8.5a6 6 0 1 0-12 0c0 5.5-2 6.5-2 6.5h16s-2-1-2-6.5'/><path d='M10.3 19.5a2 2 0 0 0 3.4 0'/>",
        cache: "<path d='M21 12a9 9 0 1 1-2.6-6.4'/><path d='M21 4v5h-5'/>",
        nube: "<path d='M6.8 18.5A4.6 4.6 0 0 1 6 9.4a6 6 0 0 1 11.4-1.6 4 4 0 0 1 .8 7.9'/><path d='m9.2 14 2.2 2.2 4-4.4'/>"
    };

    /* ---------- Navegaci\u00f3n: \u00danica declaraci\u00f3n ----------
       `clave` es el identificador de destino; `navModo` (solo Registro Diario)
       indica que el acceso cambia de modo en caliente sin recargar. */
    var GRUPOS = [
        {
            id: "inicio", titulo: "Inicio", items: [
                { clave: "qr", titulo: "Acceso principal", sub: "Selector de aplicaciones", icono: "inicio", url: "Acceso-Bombeo.aspx" }
            ]
        },
        {
            id: "consulta", titulo: "Consulta", items: [
                { clave: "mapa", titulo: "Mapa de bombeo", sub: "Tajos, l\u00edneas y estaciones", icono: "mapa", url: "Bombeo.aspx" },
                { clave: "matriz", titulo: "Reporte Base Monitoreo", sub: "Estado operativo e historial", icono: "base", url: "Registro-Diario.aspx", params: { modo: "matriz" }, navModo: "matriz" },
                { clave: "flota", titulo: "Gesti\u00f3n integral de flota", sub: "Inventario, disponibilidad y recuperaci\u00f3n", icono: "flota", url: "Estado-Activos.aspx", params: { vista: "estado" } }
            ]
        },
        {
            id: "operacion", titulo: "Operaci\u00f3n", items: [
                { clave: "estado", titulo: "Reportar cambio de estado", sub: "Operativo, Standby o Down", icono: "estado", url: "Registro-Diario.aspx", params: { modo: "estado" }, navModo: "estado" },
                { clave: "horas", titulo: "Reportar fin de turno", sub: "Horas operativas y cierre", icono: "horas", url: "Registro-Diario.aspx", params: { modo: "horas" }, navModo: "horas" },
                { clave: "movimiento", titulo: "Reportar movimiento", sub: "Ubicaci\u00f3n, montaje y condici\u00f3n", icono: "movimiento", url: "Estado-Activos.aspx", params: { vista: "movimientos", modo: "campo" } }
            ]
        },
        {
            id: "gestion", titulo: "Gesti\u00f3n", items: [
                { clave: "conciliacion", titulo: "Conciliaci\u00f3n de movimientos", sub: "Verificaci\u00f3n de operaciones pendientes", icono: "conciliacion", url: "Conciliacion-Movimientos.aspx" },
                { clave: "administracion", titulo: "Administraci\u00f3n", sub: "Roles, usuarios y configuraci\u00f3n", icono: "admin", soloAdmin: true }
            ]
        }
    ];

    /* ---------- Utilidades ---------- */
    function esc(v) {
        return String(v == null ? "" : v).replace(/[&<>"']/g, function (c) {
            return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" })[c];
        });
    }
    function cmp(v) { return String(v == null ? "" : v).trim().toUpperCase(); }
    function svg(nombre, tam) {
        var t = tam || 20;
        return "<svg viewBox='0 0 24 24' width='" + t + "' height='" + t + "' fill='none'"
            + " stroke='currentColor' stroke-width='1.9' stroke-linecap='round'"
            + " stroke-linejoin='round' aria-hidden='true' focusable='false'>"
            + (ICONOS[nombre] || ICONOS.inicio) + "</svg>";
    }
    /* URL resuelta con URL/URLSearchParams (nunca concatenando a mano). */
    function urlDe(item) {
        try {
            var base = (root.location && root.location.href) || "";
            var u = new URL(item.url, base);
            Object.keys(item.params || {}).forEach(function (k) {
                u.searchParams.set(k, item.params[k]);
            });
            return u.href;
        } catch (e) {
            var q = Object.keys(item.params || {}).map(function (k) {
                return encodeURIComponent(k) + "=" + encodeURIComponent(item.params[k]);
            }).join("&");
            return item.url + (q ? "?" + q : "");
        }
    }
    function itemDe(clave) {
        var hallado = null;
        GRUPOS.forEach(function (g) {
            g.items.forEach(function (it) { if (cmp(it.clave) === cmp(clave)) hallado = it; });
        });
        return hallado;
    }

    /* ---------- Render de la navegaci\u00f3n agrupada ----------
       opciones:
         \u00b7 `activo`        clave del destino activo (o "")
         \u00b7 `atributoNav`   "data-cg-nav" (por defecto) | "data-rd-nav-modo"
         \u00b7 `incluirAdmin`  true para emitir el bot\u00f3n Administraci\u00f3n
         \u00b7 `ocultar`       objeto { clave: true } para saltar accesos */
    function htmlNavegacion(opciones) {
        var o = opciones || {};
        var attr = o.atributoNav || "data-cg-nav";
        var activo = cmp(o.activo || "");
        var omitir = o.omitirGrupos || [];
        return GRUPOS.filter(function (g) {
            return omitir.indexOf(g.id) < 0;
        }).map(function (g) {
            var html = g.items.filter(function (it) {
                if (it.clave === "administracion" && o.incluirAdmin === false) return false;
                if (o.ocultar && o.ocultar[it.clave]) return false;
                return true;
            }).map(function (it) {
                var esActivo = cmp(it.clave) === activo;
                var attrs = " type='button' class='rd-nav-item" + (esActivo ? " is-activo" : "") + "'";
                if (it.soloAdmin && o.idAdmin) attrs += " id='" + esc(o.idAdmin) + "'";
                if (attr === "data-rd-nav-modo") {
                    /* En Registro Diario los modos cambian en caliente; el resto
                       de accesos son enlaces a otras páginas. */
                    if (it.navModo) attrs += " data-rd-nav-modo='" + esc(it.navModo) + "'";
                    else attrs += " data-cg-nav='" + esc(it.clave) + "'";
                } else {
                    attrs += " " + attr + "='" + esc(it.clave) + "'";
                }
                if (it.url) attrs += " data-href='" + esc(urlDe(it)) + "'";
                if (esActivo) attrs += " aria-current='page'";
                if (it.soloAdmin) attrs += " hidden";
                return "<button" + attrs + ">"
                    + "<span class='rd-nav-ico' aria-hidden='true'>" + svg(it.icono) + "</span>"
                    + "<span class='rd-nav-txt'>"
                    + "<span class='rd-nav-tit'>" + esc(it.titulo) + "</span>"
                    + "<span class='rd-nav-sub'>" + esc(it.sub) + "</span></span>"
                    + "<span class='rd-nav-activo' aria-hidden='true'>Activo</span>"
                    + "</button>";
            }).join("");
            if (!html) return "";
            return "<section class='rd-drawer-grupo' data-menu-grupo='" + esc(g.id) + "'>"
                + "<h3 class='rd-drawer-etq'>" + esc(g.titulo) + "</h3>" + html + "</section>";
        }).join("");
    }

    /* ---------- Ajustes: sonido y alertas (persisten entre p\u00e1ginas) ----
       Mismas claves que Registro Diario: si se cambia aqu\u00ed, all\u00ed cambia. */
    var CLAVE_SONIDO = "rd_matriz_sonido_v1";
    var CLAVE_ALERTAS = "rd_matriz_alertas_v1";

    function leerPref(clave, porDefecto) {
        try {
            var v = root.localStorage.getItem(clave);
            if (v === "0") return false;
            if (v === "1") return true;
        } catch (e) { /* sin storage */ }
        return porDefecto;
    }
    function guardarPref(clave, valor) {
        try { root.localStorage.setItem(clave, valor ? "1" : "0"); } catch (e) { /* noop */ }
    }
    function htmlAjustes() {
        var son = leerPref(CLAVE_SONIDO, true);
        var ale = leerPref(CLAVE_ALERTAS, true);
        function fila(clave, icono, titulo, sub, activo, extra) {
            return "<button type='button' class='rd-nav-item rd-ajuste-sonido' " + extra
                + " data-menu-ajuste='" + clave + "' aria-pressed='" + (activo ? "true" : "false") + "'>"
                + "<span class='rd-nav-ico' aria-hidden='true'>" + svg(icono) + "</span>"
                + "<span class='rd-nav-txt'>"
                + "<span class='rd-nav-tit'>" + esc(titulo) + "</span>"
                + "<span class='rd-nav-sub'>" + esc(sub) + "</span></span>"
                + "<span class='rd-ajuste-estado' aria-hidden='true'>"
                + "<span class='rd-ajuste-pista'><span class='rd-ajuste-bola'></span></span></span>"
                + "</button>";
        }
        return "<section class='rd-drawer-grupo' data-menu-grupo='ajustes'>"
            + "<h3 class='rd-drawer-etq'>Ajustes</h3>"
            + fila("sonido", "sonido", "Sonido de notificaciones", "Avisos y alertas de cambios", son)
            + fila("alertas", "alertas", "Alertas visuales", "Tarjeta flotante al llegar un cambio", ale)
            + "<button type='button' class='rd-nav-item' data-menu-cache='1'>"
            + "<span class='rd-nav-ico' aria-hidden='true'>" + svg("cache") + "</span>"
            + "<span class='rd-nav-txt'>"
            + "<span class='rd-nav-tit'>Limpiar cach\u00e9 y actualizar</span>"
            + "<span class='rd-nav-sub'>Descarga de nuevo la aplicaci\u00f3n</span></span>"
            + "</button></section>";
    }

    function enlazarAjustes(raiz) {
        if (!raiz) return;
        Array.prototype.forEach.call(raiz.querySelectorAll("[data-menu-ajuste]"), function (b) {
            if (b.__mgAjuste) return;
            b.__mgAjuste = true;
            b.addEventListener("click", function () {
                var cual = b.getAttribute("data-menu-ajuste");
                var clave = cual === "sonido" ? CLAVE_SONIDO : CLAVE_ALERTAS;
                var nuevo = !leerPref(clave, true);
                guardarPref(clave, nuevo);
                b.setAttribute("aria-pressed", nuevo ? "true" : "false");
                try {
                    root.dispatchEvent(new CustomEvent("menu-global:ajuste", {
                        detail: { cual: cual, valor: nuevo }
                    }));
                } catch (e) { /* noop */ }
            });
        });
        Array.prototype.forEach.call(raiz.querySelectorAll("[data-menu-cache]"), function (b) {
            if (b.__mgCache) return;
            b.__mgCache = true;
            b.addEventListener("click", function () { limpiarCacheYActualizar(); });
        });
    }

    /* Limpia SOLO cach\u00e9 de la aplicaci\u00f3n: nunca sesiones, colas offline,
       preferencias ni cola de movimientos (se conservan intactas). */
    function limpiarCacheYActualizar() {
        var clavesReservadas = ["rd_cola_offline_v1", "rd_cola_estados_v1",
            "rd_comision_pendiente_v1", "rd_matriz_sonido_v1", "rd_matriz_alertas_v1",
            "rd_usuario_v1", "rd_rol_v1", "rd_sesion_inicio_v1", "rd_cache_contexto_v1"];
        try {
            if (root.caches && root.caches.keys) {
                root.caches.keys().then(function (ks) {
                    ks.forEach(function (k) { root.caches.delete(k); });
                }).catch(function () { });
            }
            for (var i = root.sessionStorage.length - 1; i >= 0; i--) {
                root.sessionStorage.removeItem(root.sessionStorage.key(i));
            }
            for (var j = root.localStorage.length - 1; j >= 0; j--) {
                var k = root.localStorage.key(j) || "";
                if (clavesReservadas.indexOf(k) >= 0) continue;
                if (/cache|sw_|app_/i.test(k)) root.localStorage.removeItem(k);
            }
        } catch (e) { /* noop */ }
        try {
            var r = new URL(root.location.href);
            r.searchParams.set("_fresh", String(Date.now()));
            root.location.replace(r.href);
        } catch (e) {
            root.location.reload();
        }
    }

    /* ---------- Sincronizaci\u00f3n (estado real de la cola offline) -------- */
    var COLA_OFFLINE = "rd_cola_offline_v1";
    var COLA_ESTADOS = "rd_cola_estados_v1";
    var COLA_MOV = "rd_comision_pendiente_v1";

    function contarCola(clave) {
        try {
            var v = root.localStorage.getItem(clave);
            if (!v) return 0;
            var a = JSON.parse(v);
            if (Array.isArray(a)) return a.length;
            if (a && typeof a === "object") return Object.keys(a).length;
            return 0;
        } catch (e) { return -1; }   /* -1 = no se pudo leer */
    }
    function estadoSync() {
        var a = contarCola(COLA_OFFLINE), b = contarCola(COLA_ESTADOS), c = contarCola(COLA_MOV);
        if (a < 0 || b < 0 || c < 0) return { estado: "desconocido", pendientes: 0 };
        var total = a + b + c;
        if (navigator.onLine === false) return { estado: "offline", pendientes: total };
        if (total > 0) return { estado: "pendiente", pendientes: total };
        return { estado: "sincronizado", pendientes: 0 };
    }
    function htmlSync(estado) {
        if (estado === "pendiente") {
            return "<section class='rd-drawer-grupo rd-sync-grupo' data-menu-grupo='sincronizacion'>"
                + "<h3 class='rd-drawer-etq'>Sincronizaci\u00f3n</h3>"
                + "<div class='rd-sync-pend' data-menu-sync-pend>"
                + "<p class='rd-drawer-nota' data-menu-sync-nota>Hay env\u00edos pendientes en este dispositivo.</p>"
                + "<button type='button' class='rd-drawer-btn rd-drawer-btn-primario' data-menu-sincronizar>"
                + "<span class='rd-btn-ico' aria-hidden='true'>" + svg("nube", 17) + "</span>"
                + "<span>Sincronizar ahora</span></button></div></section>";
        }
        var texto = {
            sincronizado: ["Todo sincronizado", "Sin env\u00edos pendientes"],
            offline: ["Sin conexi\u00f3n", "Los reportes se guardar\u00e1n en cola"],
            desconocido: ["Pendiente de verificaci\u00f3n", "No se pudo leer la cola"]
        }[estado] || ["Pendiente de verificaci\u00f3n", "Estado desconocido"];
        return "<section class='rd-drawer-grupo rd-sync-grupo' data-menu-grupo='sincronizacion'>"
            + "<h3 class='rd-drawer-etq'>Sincronizaci\u00f3n</h3>"
            + "<div class='rd-sync-ok' data-menu-sync-ok>"
            + "<span class='rd-sync-ok-ico' aria-hidden='true'>" + svg("nube", 20) + "</span>"
            + "<span class='rd-sync-ok-txt'><strong>" + esc(texto[0]) + "</strong>"
            + "<span class='rd-sync-ok-sub'>" + esc(texto[1]) + "</span></span></div></section>";
    }
    function htmlPie() {
        return "<div class='rd-drawer-pie' data-menu-pie>"
            + "<span class='rd-drawer-ver' data-menu-version>v\u2014</span>"
            + "<span class='rd-drawer-chequeo' data-menu-chequeo>Sin verificar</span></div>";
    }

    /* ---------- Pie: versi\u00f3n real + \u00faltima verificaci\u00f3n ---------- */
    function versionActiva() {
        try {
            var s = document.querySelector('script[src*="menu-global.js"]')
                || document.querySelector('script[src*="cabecera-global.js"]');
            var m = s && /[?&]v=([0-9][0-9.]*)/.exec(s.getAttribute("src") || "");
            if (m) return "v" + m[1].replace(/\.$/, "");
        } catch (e) { /* noop */ }
        try {
            var s2 = document.querySelector('script[src*="config.js"]');
            var m2 = s2 && /[?&]v=([0-9][0-9.]*)/.exec(s2.getAttribute("src") || "");
            if (m2) return "v" + m2[1].replace(/\.$/, "");
        } catch (e2) { /* noop */ }
        return "v\u2014";
    }
    function pintarPie(raiz) {
        var v = raiz.querySelector("[data-menu-version]");
        if (v) v.textContent = versionActiva();
        var c = raiz.querySelector("[data-menu-chequeo]");
        if (!c) return;
        var ms = 0;
        try { ms = Number(root.localStorage.getItem("rd_ultima_verificacion_v1") || 0); } catch (e) { ms = 0; }
        if (!ms) { c.textContent = "Sin verificar"; return; }
        var d = new Date(ms);
        var h = d.getHours(), mnt = d.getMinutes();
        var h12 = h % 12; if (h12 === 0) h12 = 12;
        var suf = h < 12 ? "a. m." : "p. m.";
        c.textContent = "Actualizado " + h12 + ":" + (mnt < 10 ? "0" : "") + mnt + " " + suf;
    }
    /* Registro Diario marca la verificaci\u00f3n real; aqu\u00ed solo se lee. */
    function marcarVerificacion() {
        try { root.localStorage.setItem("rd_ultima_verificacion_v1", String(Date.now())); } catch (e) { /* noop */ }
    }

    /* Marca el acceso activo por clave (para vistas cuyo estado no vive en la
       URL, como los modos en caliente de Registro Diario). */
    function marcarActivo(raiz, clave) {
        if (!raiz) return;
        var c = cmp(clave || "");
        Array.prototype.forEach.call(raiz.querySelectorAll(".rd-nav-item"), function (b) {
            var suya = b.getAttribute("data-rd-nav-modo") || b.getAttribute("data-cg-nav") || "";
            var es = c && cmp(suya) === c;
            b.classList.toggle("is-activo", es);
            if (es) b.setAttribute("aria-current", "page");
            else b.removeAttribute("aria-current");
        });
    }

    /* ---------- Adopción del cajón de Registro Diario ----------
       Registro Diario conserva su markup y sus IDs (`rd-drawer-admin`,
       `rd-btn-instalar`, `rd-drawer-gestion`), pero la lista de accesos, sus
       iconos y sus textos se reemplazan por los de este componente único.
       El cuerpo desplazable se crea una sola vez. */
    function prepararDrawer(drawer, claveActiva) {
        if (!drawer || drawer.__mgPreparado) return false;
        drawer.__mgPreparado = true;

        /* 1. Envolver todo menos encabezado y pie en el cuerpo desplazable. */
        var cuerpo = drawer.querySelector(".rd-drawer-cuerpo");
        if (!cuerpo) {
            cuerpo = document.createElement("div");
            cuerpo.className = "rd-drawer-cuerpo";
            var hijos = Array.prototype.slice.call(drawer.children);
            hijos.forEach(function (h) {
                if (h.classList.contains("rd-perfil")) return;
                if (h.classList.contains("rd-drawer-pie")) return;
                cuerpo.appendChild(h);
            });
            var pie = drawer.querySelector(".rd-drawer-pie");
            drawer.insertBefore(cuerpo, pie || null);
        }

        /* 2. Reemplazar la lista plana por los grupos declarados aquí. */
        var nav = drawer.querySelector("nav.rd-drawer-grupo, #rd-nav-tit");
        var navRaiz = nav && nav.tagName === "NAV" ? nav : (nav ? nav.closest("nav") : null);
        if (navRaiz) {
            var cont = document.createElement("div");
            cont.className = "mg-nav";
            cont.innerHTML = htmlNavegacion({
                activo: claveActiva || "",
                atributoNav: "data-rd-nav-modo",
                omitirGrupos: ["gestion"]
            });
            navRaiz.parentNode.replaceChild(cont, navRaiz);
            /* Los grupos generados necesitan la clase de grupo del cajón. */
            Array.prototype.forEach.call(cont.querySelectorAll("section"), function (x) {
                x.classList.add("rd-drawer-grupo");
            });
        }

        /* 3. Conciliación vive en GESTIÓN junto a Administración. */
        var gest = drawer.querySelector("#rd-drawer-gestion");
        if (gest && !gest.querySelector("[data-cg-nav='conciliacion']")) {
            var conc = itemDe("conciliacion");
            var b = document.createElement("a");
            b.className = "rd-nav-item";
            b.setAttribute("data-cg-nav", "conciliacion");
            b.href = urlDe(conc);
            b.innerHTML = "<span class='rd-nav-ico' aria-hidden='true'>" + svg(conc.icono) + "</span>"
                + "<span class='rd-nav-txt'><span class='rd-nav-tit'>" + esc(conc.titulo) + "</span>"
                + "<span class='rd-nav-sub'>" + esc(conc.sub) + "</span></span>";
            /* Antes del botón Administración (que queda siempre al final de Gestión). */
            var adminBtn = gest.querySelector("#rd-drawer-admin");
            gest.insertBefore(b, adminBtn || gest.children[1] || null);
        }

        /* 3b. Orden de bloques: INICIO/CONSULTA/OPERACIÓN → GESTIÓN →
           SINCRONIZACIÓN → AJUSTES (el markup original tenía Sincronización
           antes de Gestión). */
        if (gest) {
            var contNav = cuerpo.querySelector(".mg-nav");
            var sync = cuerpo.querySelector(".rd-sync-grupo");
            if (contNav && contNav.parentNode === cuerpo) cuerpo.insertBefore(gest, sync || null);
        }

        /* 4. Navegación de los accesos que no son modos en caliente. */
        drawer.addEventListener("click", function (ev) {
            var b = ev.target.closest && ev.target.closest("[data-cg-nav]");
            if (!b) return;
            var destino = b.getAttribute("data-cg-nav");
            if (destino === "administracion") {
                if (root.PanelAdmin && typeof root.PanelAdmin.abrir === "function") {
                    root.PanelAdmin.abrir();
                }
                return;
            }
            var href = b.getAttribute("data-href") || (b.getAttribute("href") || "");
            if (href) root.location.href = href;
        });

        /* Registro Diario conserva sus propios Ajustes, pie y sincronización
           (son los que ejecutan sonido, cola offline y verificación real);
           aquí solo se comparten navegación, iconos y estilos. */
        return true;
    }

    root.MenuGlobal = {
        GRUPOS: GRUPOS,
        ICONOS: ICONOS,
        svg: svg,
        urlDe: urlDe,
        itemDe: itemDe,
        htmlNavegacion: htmlNavegacion,
        htmlAjustes: htmlAjustes,
        htmlSync: htmlSync,
        htmlPie: htmlPie,
        enlazarAjustes: enlazarAjustes,
        estadoSync: estadoSync,
        pintarPie: pintarPie,
        versionActiva: versionActiva,
        marcarVerificacion: marcarVerificacion,
        limpiarCacheYActualizar: limpiarCacheYActualizar,
        prepararDrawer: prepararDrawer,
        marcarActivo: marcarActivo
    };
})(typeof window !== "undefined" ? window : globalThis);


