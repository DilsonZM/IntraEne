/* ============================================================
   ENV — Rutas y entorno de la intranet (.aspx)
   ------------------------------------------------------------
   Este modulo NO contiene datos ni logica de negocio. Responde a:

     1. Donde se esta ejecutando la intranet
        (SharePoint directo o dentro de un iframe).

     2. Como se llama la pagina destino
        (todas las paginas del proyecto son .aspx).

   Desde que el proyecto migro a .aspx el HTML ya no existe.
   Este modulo traduce cualquier referencia antigua del tipo
   "pages/bombeo.html" al archivo real "pages/Bombeo.aspx",
   de modo que los enlaces escritos a mano y los que genera el
   JavaScript (CONFIG.sistemas, CONFIG.quickAccess, app.js)
   siguen funcionando sin tocar cada plantilla.

   Reglas del proyecto que respeta:
   - Sin build, sin npm, sin CDN: se carga con <script src>.
   - No inventa datos ni llama a SharePoint (eso es SPApi).
   - Rutas RELATIVAS: la app vive en SiteAssets/SitePages/
     energia-intranet y debe funcionar en cualquier subcarpeta.
   ============================================================ */

(function () {
    "use strict";

    /* ---------- Mapa de paginas ----------
       clave (nombre sin extension, en minusculas) -> archivo real.
       Es la UNICA fuente de nombres. Si se agrega una pagina,
       registrarla aqui y en tools/generar-aspx.ps1.
    ---------------------------------------- */

    /* Paginas que viven en la RAIZ de la app. */
    var RAIZ = {
        "index": "Inicio",
        "inicio": "Inicio"
    };

    /* Paginas que viven en la carpeta pages/.
       La clave es el nombre del archivo en minusculas y sin extension.
       Debe coincidir EXACTAMENTE con el nombre real del .aspx:
         Redes-y-Subestaciones.aspx  -> clave "redes-y-subestaciones"
         Suministro-de-Energia.aspx   -> clave "suministro-de-eneria" */
    var PAGES = {
        "nosotros": "Nosotros",
        "sistemas": "Sistemas",
        "bombeo": "Bombeo",
        "equipos-electricos": "Equipos-Electricos",
        "redes-y-subestaciones": "Redes-y-Subestaciones",
        "suministro-de-energia": "Suministro-de-Energia",
        "servipit": "Servipit",
        "documental": "Documental",
        "indicadores": "Indicadores",
        "seguridad": "Seguridad",
        "contactos": "Contactos",
        /* Vista de captura. No se enlaza desde el menú ni el mapa: se abre
           solo por URL directa. Se registra aquí para que APP_ENV.pageUrl()
           resuelva su ruta como cualquier otra página. */
        "registro-diario": "Registro-Diario",
        /* Accesos del Sistema de Bombeo (v17.54): la vista de ubicación
           física y la presentación de Estado de Activos. Se registran para
           que APP_ENV.pageUrl() resuelva su ruta como las demás. */
        "estado-activos": "Estado-Activos",
        "reportar-movimiento": "Reportar-Movimiento",
        "conciliacion-movimientos": "Conciliacion-Movimientos",
        /* Módulo de Telemetría (v17.81): plan de instalación y gestión de
           activos de telemetría. Vive en la navegación corporativa. */
        "telemetria": "Telemetria"
    };

    /* Alias: nombres antiguos con guion simple, por si algun enlace los usa. */
    var ALIAS = {
        "redes-subestaciones": "redes-y-subestaciones",
        "suministro-energia": "suministro-de-energia"
    };

    /* ---------- Deteccion del entorno ---------- */

    function esProtocoloArchivo() {
        return window.location.protocol === "file:";
    }

    function esSharePoint() {
        if (esProtocoloArchivo()) return false;
        var host = (window.location.hostname || "").toLowerCase();
        // Solo el dominio. NO se usa la ruta como senal: GitHub Pages y
        // otros hosts estaticos tambien sirven desde /pages/.
        return /\.sharepoint\.com$/.test(host)
            || /\.sharepoint\.us$/.test(host)
            || /\.sharepoint\.de$/.test(host)
            || /(^|\.)sharepoint\.cn$/.test(host);
    }

    function estaEnIframe() {
        try {
            return window.self !== window.top;
        } catch (e) {
            // Acceso bloqueado por CSP: si lanza, estamos dentro de un iframe.
            return true;
        }
    }

    function detectar() {
        var enArchivo = esProtocoloArchivo();
        var iframe = !enArchivo && estaEnIframe();
        return {
            modo: esSharePoint() ? "sharepoint" : "local",
            enArchivo: enArchivo,
            esSharePoint: esSharePoint(),
            enIframe: iframe,
            host: window.location.hostname || "",
            ruta: window.location.pathname || ""
        };
    }

    var ENV = detectar();

    /* ---------- Ubicacion actual ---------- */

    function enCarpetaPages() {
        return /\/pages\//i.test(window.location.pathname || "");
    }

    /* ---------- Carpetas de la aplicacion ----------
       La app tiene dos niveles:
         raiz/  -> Inicio.aspx
         pages/ -> las 10 paginas interiores

       Un mismo enlace ("pages/Bombeo.aspx") debe resolverse distinto
       segun desde donde se pulse:
         desde Inicio.aspx  ->  pages/Bombeo.aspx
         desde Documental.aspx (en pages/)  ->  Bombeo.aspx

       Sin esto se produce "/pages/pages/Bombeo.aspx".            */

    function carpetaActual() {
        return enCarpetaPages() ? "pages" : "raiz";
    }

    /** En que carpeta vive la pagina con esa clave. Null si no existe. */
    function carpetaDestino(clave) {
        var k = normalizarClave(clave);
        if (RAIZ[k]) return "raiz";
        if (PAGES[k]) return "pages";
        return null;
    }

    /** Nombre real del archivo (sin carpeta) de esa clave. */
    function nombreArchivo(clave) {
        if (RAIZ[clave]) return RAIZ[clave] + ".aspx";
        if (PAGES[clave]) return PAGES[clave] + ".aspx";
        return null;
    }

    /** Normaliza una clave: aplica alias y minusculas. */
    function normalizarClave(clave) {
        var k = String(clave || "").toLowerCase();
        return ALIAS[k] || k;
    }

    /**
     * Construye la ruta relativa correcta DESDE la pagina actual
     * hacia la pagina con esa clave.
     */
    function construirRuta(clave) {
        var k = normalizarClave(clave);
        var archivo = nombreArchivo(k);
        if (!archivo) return null;

        var origen = carpetaActual();
        var destino = carpetaDestino(clave);

        if (origen === destino) return archivo;          // misma carpeta
        if (origen === "pages") return "../" + archivo;    // pages/ -> raiz/
        return "pages/" + archivo;                        // raiz/ -> pages/
    }

    /* ---------- Normalizacion de rutas ----------
       Convierte cualquier referencia a una pagina en el archivo real,
       con la ruta correcta segun la pagina actual:

         "pages/bombeo.html"   -> "pages/Bombeo.aspx"  (desde la raiz)
         "pages/bombeo.html"   -> "Bombeo.aspx"         (desde pages/)
         "bombeo.html"         -> "Bombeo.aspx"         (desde pages/)
         "../index.html"       -> "../Inicio.aspx"      (desde pages/)
         "index.html"          -> "Inicio.aspx"         (desde la raiz)
         "pages/Documental.aspx?cat=Planos"
                               -> "pages/Documental.aspx?cat=Planos"
    ------------------------------------------------ */

    function conExtension(href) {
        if (!href || typeof href !== "string") return href;
        // Absolutas, anclas o esquemas: no se tocan.
        if (/^(#|mailto:|tel:|javascript:|https?:|\/\/|\/)/i.test(href)) return href;

        var corte = href.search(/[?#]/);
        var ruta = corte === -1 ? href : href.slice(0, corte);
        var resto = corte === -1 ? "" : href.slice(corte);

        // Quita prefijos de nivel y de carpeta para obtener la clave.
        var trabajo = ruta.replace(/^((?:\.\.\/)+)/, "").replace(/^\.\//, "");
        trabajo = trabajo.replace(/^pages\//i, "");

        var clave = trabajo.replace(/\.(html?|aspx)$/i, "").toLowerCase();
        var destino = construirRuta(clave);
        if (!destino) return href;   // pagina desconocida: no se inventa

        return destino + resto;
    }

    /** Devuelve la URL de una pagina interna.
     *  Acepta rutas ya resueltas ("pages/Bombeo.aspx") y las deja intactas:
     *  solo normaliza la capitalizacion. No añade extensiones dobles. */
    function pageUrl(nombre) {
        if (!nombre) return "Inicio.aspx";
        if (/^(#|mailto:|tel:|javascript|https?:|\/\/)/i.test(nombre)) return nombre;

        // Ya trae extension de pagina: se normaliza y NO se le añade otra.
        if (/\.(html?|aspx)$/i.test(String(nombre).split(/[?#]/)[0])) {
            return conExtension(nombre);
        }
        // Querystring o hash sin extension: se asume html para el traductor.
        if (/[?#]/.test(nombre)) return conExtension(nombre);
        return conExtension(nombre + ".html");
    }

    /* ---------- Reescritura de enlaces en el DOM ---------- */

    var ORIGINAL = "data-href-original";

    function reescribirEnlaces(raiz) {
        var scope = raiz || document;
        var enlaces = scope.querySelectorAll("a[href]");
        var cambios = 0;

        for (var i = 0; i < enlaces.length; i++) {
            var a = enlaces[i];
            var original = a.getAttribute(ORIGINAL);
            var actual = original || a.getAttribute("href");
            if (!actual) continue;

            var nuevo = conExtension(actual);
            if (nuevo === actual) continue;

            if (!original) a.setAttribute(ORIGINAL, actual);
            a.setAttribute("href", nuevo);
            cambios++;
        }
        return cambios;
    }

    function restaurarEnlaces(raiz) {
        var scope = raiz || document;
        var enlaces = scope.querySelectorAll("a[" + ORIGINAL + "]");
        for (var i = 0; i < enlaces.length; i++) {
            enlaces[i].setAttribute("href", enlaces[i].getAttribute(ORIGINAL));
            enlaces[i].removeAttribute(ORIGINAL);
        }
    }

    /* ---------- Ajustes de interfaz ---------- */

    function aplicarClasesEntorno() {
        var body = document.body;
        if (!body) return;
        body.classList.add(ENV.esSharePoint ? "sp-env" : "local-env");
        if (ENV.enIframe) body.classList.add("sp-iframe");

        var html = document.documentElement;
        html.setAttribute("data-entorno", ENV.modo);
        html.setAttribute("data-iframe", ENV.enIframe ? "1" : "0");
    }

    /**
     * Dentro del iframe de SharePoint el alto de ventana es el del
     * contenedor, no el del navegador. Se publica como variable CSS
     * para que el mapa y las secciones ocupen el espacio real.
     */
    function publicarAlto() {
        var alto = window.innerHeight || document.documentElement.clientHeight || 800;
        document.documentElement.style.setProperty("--sp-viewport-h", alto + "px");
    }

    function init() {
        aplicarClasesEntorno();
        reescribirEnlaces(document);
        publicarAlto();
        window.addEventListener("resize", publicarAlto, { passive: true });
    }

    /* ---------- API publica ---------- */

    window.APP_ENV = {
        modo: ENV.modo,
        esSharePoint: ENV.esSharePoint,
        enIframe: ENV.enIframe,
        enArchivo: ENV.enArchivo,
        host: ENV.host,
        ruta: ENV.ruta,
        enPages: enCarpetaPages(),
        pagesExtension: "aspx",

        paginasRaiz: Object.keys(RAIZ),
        paginas: Object.keys(PAGES),

        conExtension: conExtension,
        pageUrl: pageUrl,

        reescribirEnlaces: reescribirEnlaces,
        restaurarEnlaces: restaurarEnlaces,
        publicarAlto: publicarAlto,

        detalle: function () {
            return {
                modo: ENV.modo,
                iframe: ENV.enIframe,
                enPages: enCarpetaPages(),
                host: ENV.host,
                ruta: ENV.ruta
            };
        }
    };

    if (window.CONFIG) {
        CONFIG.entorno = Object.assign({}, CONFIG.entorno || {}, {
            modo: ENV.modo,
            esSharePoint: ENV.esSharePoint,
            enIframe: ENV.enIframe,
            enPages: enCarpetaPages(),
            pagesExtension: "aspx"
        });
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", init);
    } else {
        init();
    }
})();
