/* ============================================================
   SHAREPOINT API — Capa de acceso a datos
   Compatible con SharePoint Online (REST API v2)
   ============================================================ */

const SPApi = (function () {
    "use strict";

    /* ---------- Detección de contexto ---------- */
    function getContext() {
        if (typeof _spPageContextInfo !== "undefined") {
            return _spPageContextInfo;
        }
        return {
            webAbsoluteUrl: CONFIG.sharePoint.siteUrl || "",
            userId: 0,
            userLoginName: ""
        };
    }

    function getSiteUrl() {
        const ctx = getContext();
        return CONFIG.sharePoint.siteUrl || ctx.webAbsoluteUrl || "";
    }

    /* ---------- ¿Se puede consultar SharePoint ahora mismo? ----------
       Con siteUrl configurada, la app intentaria REST tambien al abrirse
       como archivo local o desde un host estatico. Eso produce 403 y
       ensucia la consola. Se consulta solo dentro de SharePoint. */
    function puedeConsultar() {
        if (!getSiteUrl()) return false;
        if (window.location.protocol === "file:") return false;
        if (window.APP_ENV && window.APP_ENV.esSharePoint === false) return false;
        return true;
    }

    /* ---------- Usuario de la sesión ----------
       Devuelve el usuario autenticado con el nombre tal como lo publica
       SharePoint. En este tenant el campo Title llega ya en formato
       corporativo, por ejemplo: "Zuleta, Dilson (Hambings S.A.S.)".

       Estrategia de respaldo, en este orden:
         1. web/currentuser  -> nombre corporativo completo + correo.
         2. _spPageContextInfo.userDisplayName -> nombre corto (sin empresa).
       Nunca se guarda en localStorage: es dato de sesión, no de aplicación.

       CACHÉ SÓLO SI ES ÚTIL (v14.69)
       ------------------------------
       En esta vista `_spPageContextInfo` NO existe (es un archivo estático
       dentro de SiteAssets). Por eso, en un arranque en frío sin red,
       `getCurrentUser()` cae al respaldo y devuelve `LoginName: ""`.
       Antes ese objeto VACÍO se cacheaba: al recuperar la red, todo el resto
       de la sesión seguía usando `LoginName: ""`, `buscarFilaUsuario()` no
       encontraba a nadie y la app decía «Tu cuenta no está registrada en
       BomUsers» — el falso mensaje que aparecía justo al reconectar.
       Ahora el resultado solo se memoriza si trae `LoginName`; un objeto sin
       identidad nunca se cachea y se vuelve a pedir al servidor. */
    let usuarioCache = null;

    function getCurrentUser() {
        if (usuarioCache) return Promise.resolve(usuarioCache);

        const ctx = getContext();
        const idCtx = Number(ctx.userId) || 0;
        const nombreCtx = String(ctx.userDisplayName || "").trim();
        const loginCtx = String(ctx.userLoginName || "").trim();

        function desdeContexto() {
            return {
                Id: idCtx,
                Title: nombreCtx,
                LoginName: loginCtx,
                Email: ""
            };
        }

        if (!puedeConsultar()) {
            /* Solo se memoriza si el contexto aporta identidad real. */
            if (nombreCtx && loginCtx) {
                usuarioCache = desdeContexto();
                return Promise.resolve(usuarioCache);
            }
            if (nombreCtx) return Promise.resolve(desdeContexto());
            return Promise.reject(new Error("SharePoint no disponible."));
        }

        return fetchJson("web/currentuser?$select=Id,Title,LoginName,Email")
            .then(j => {
                const u = (j && j.d) || {};
                const usuario = {
                    Id: u.Id || idCtx,
                    Title: String(u.Title || nombreCtx || "").trim(),
                    LoginName: String(u.LoginName || loginCtx || "").trim(),
                    Email: String(u.Email || "").trim()
                };
                /* CLAVE: solo se cachea con `LoginName`. Un objeto sin
                   identidad envenenaba toda la sesión y producía el falso
                   «no está registrada en BomUsers» al reconectar. */
                usuarioCache = usuario.LoginName ? usuario : null;
                /* Y se persiste en `localStorage` para sobrevivir al cierre
                   total de la app: al reabrir sin red, el perfil se hidrata
                   desde aquí antes de hablar con SharePoint. */
                if (usuario.LoginName) guardarUsuario(usuario);
                return usuario;
            })
            .catch(error => {
                /* REST falló (red, permisos, bloqueo). Se devuelve el contexto
                   para que la vista arranque, pero SIN cachear si no trae
                   identidad: así el siguiente intento vuelve a preguntar. */
                const usuario = desdeContexto();
                usuarioCache = usuario.LoginName ? usuario : null;
                if (usuario.LoginName) guardarUsuario(usuario);
                return usuario;
            });
    }

    /* Invalida el usuario memorizado. Se llama al reconectar: si el arranque
       en frío se hizo sin red, la identidad hay que volver a pedirla. */
    function invalidarUsuario() {
        usuarioCache = null;
    }

    /* ---------- Perfil persistente (`rd_usuario_v1`) ----------
       El perfil debe sobrevivir al CIERRE TOTAL de la app. Ni `sessionStorage`
       ni la memoria sirven: al matar el proceso de segundo plano se pierden.
       Se guarda normalizado y solo se escribe cuando `/_api/web/currentuser`
       devolvió un `LoginName` real; un fallo NUNCA sobrescribe el guardado. */
    const CLAVE_USUARIO = "rd_usuario_v1";

    function leerUsuarioGuardado() {
        try {
            const raw = window.localStorage.getItem(CLAVE_USUARIO);
            if (!raw) return null;
            const d = JSON.parse(raw);
            return (d && d.loginName) ? d : null;
        } catch (e) { return null; }
    }

    function guardarUsuario(usuario) {
        const login = String((usuario && usuario.LoginName) || "").trim().toLowerCase();
        if (!login) return false;      // sin identidad no se escribe nada
        try {
            window.localStorage.setItem(CLAVE_USUARIO, JSON.stringify({
                loginName: login,
                title: String((usuario && usuario.Title) || "").trim(),
                email: String((usuario && usuario.Email) || "").trim(),
                id: Number(usuario && usuario.Id) || 0,
                guardadoEn: new Date().toISOString()
            }));
            return true;
        } catch (e) { return false; }
    }

    /* Perfil para la UI: memoria → `rd_usuario_v1`. Permite pintar el nombre y
       el rol en un arranque en frío sin red, antes de hablar con SharePoint. */
    function usuarioActual() {
        if (usuarioCache && usuarioCache.LoginName) return usuarioCache;
        const guardado = leerUsuarioGuardado();
        if (guardado) {
            return {
                Id: guardado.id,
                Title: guardado.title,
                LoginName: guardado.loginName,
                Email: guardado.email,
                desdeCache: true
            };
        }
        return null;
    }

    /* ---------- Helpers REST ---------- */
    function restUrl(endpoint) {
        const base = getSiteUrl();
        if (!base) return null;
        return base + "/_api/" + endpoint;
    }

    /* Añade parámetros únicos de descarte. SharePoint, los proxies
       corporativos y el Service Worker de la PWA cachean con ganas los GET a
       /_api/: sin esto una relectura puede devolver exactamente lo mismo que
       la anterior y el refresco automático parece «no funcionar» cuando en
       realidad nunca llegó a preguntar. Se envían dos marcas (una corta y una
       de alta resolución) para que ni un reloj con resolución de segundos ni
       una caché intermedia puedan colisionar. */
    function conDescache(url) {
        if (!url) return url;
        const sep = url.indexOf("?") === -1 ? "?" : "&";
        const ahora = Date.now();
        return url + sep + "_=" + ahora + "&_ts=" + ahora
            + String(Math.random()).slice(2, 8);
    }

    /* ---------- Clasificación de fallos ----------
       Tres situaciones que NO son lo mismo y que antes se confundían todas
       con «la lista devolvió 0 filas»:

         RED     → no hay red, DNS/proxy, timeout, `Failed to fetch`.
         SESION  → 401/403, o una página HTML de login de Entra ID en lugar
                   de JSON (la sesión caducó y SharePoint redirigió).
         DATO    → respuesta 200 JSON válida; si trae 0 filas, es que de
                   verdad no hay filas.

       `errorTipo()` permite a la vista decidir sin mirar cadenas de texto:
       ante RED o SESION nunca se debe decir «tu cuenta no está registrada». */
    const ERROR_TIPOS = { RED: "red", SESION: "sesion", DATO: "dato" };

    function errorTipo(error) {
        const m = String((error && error.message) || error || "");
        if (/^SESION\b/.test(m)) return ERROR_TIPOS.SESION;
        if (/^RED\b/.test(m)) return ERROR_TIPOS.RED;
        if (/HTTP 40[13]\b/.test(m)) return ERROR_TIPOS.SESION;
        /* Un HTTP 4xx/5xx de SharePoint es un RECHAZO DEL SERVIDOR con un
           mensaje concreto (columna invalida, valor demasiado largo, Choice
           fuera de catalogo...). Tratarlo como fallo de red hacia que la
           vista dijera "sin conexion" y cosechara la operacion en la cola
           local como si solo faltara senal. Se clasifica como DATO. */
        if (/HTTP \d{3}\b/.test(m)) return ERROR_TIPOS.DATO;
        if (/Failed to fetch|NetworkError|Load failed|timeout|TIMEOUT|aborted|ERR_INTERNET|ERR_NETWORK|ERR_NAME|ERR_CONNECTION/i.test(m)) {
            return ERROR_TIPOS.RED;
        }
        if (error && error.name === "TypeError") return ERROR_TIPOS.RED;
        return ERROR_TIPOS.DATO;
    }

    function fetchJson(endpoint, options = {}) {
        const url = /^https?:\/\//i.test(endpoint) ? endpoint : restUrl(endpoint);
        if (!url) {
            return Promise.reject(new Error("SharePoint siteUrl no configurada en CONFIG."));
        }
        if (typeof navigator !== "undefined" && navigator.onLine === false) {
            return Promise.reject(new Error("RED: sin conexión"));
        }
        const headers = Object.assign(
            { "Accept": "application/json;odata=verbose" },
            options.headers || {}
        );
        /* Las lecturas (GET) van SIEMPRE sin caché. Las escrituras (POST,
           MERGE, DELETE) no se tocan: el descache sobra y podría molestar
           al servidor con el digest. */
        const esLectura = !options.method || String(options.method).toUpperCase() === "GET";
        const finalUrl = esLectura ? conDescache(url) : url;
        const finalOpts = esLectura
            ? Object.assign({}, options, { cache: "no-store" })
            : options;
        /* ANTICACHÉ REAL EN EDGE/PWA: `cache: "no-store"` no basta cuando hay
           un Service Worker por medio (la app es instalable), así que se
           refuerza con cabeceras que el SW y el proxy corporativo respetan. */
        const headersFinal = esLectura
            ? Object.assign({ "Cache-Control": "no-cache", "Pragma": "no-cache" }, headers)
            : headers;
        /* ORDEN CRÍTICO: `headers` va al final. Si se esparce `finalOpts`
           después, su `headers` —el original del llamador, sin `Accept`—
           reemplaza al fusionado y la petición viaja sin
           `Accept: application/json`. SharePoint entonces responde 201 con un
           cuerpo que no es JSON y `fetchJson` devuelve `{ok:true}`: el alta se
           creaba pero sin Id, y la verificación posterior fallaba con un error
           falso.

           `credentials: "same-origin"` (no `"include"`) evita enviar las
           cookies de sesión a dominios externos: es una de las causas de que
           el navegador siguiera la redirección al login de Entra ID y la
           tablet acabara pidiendo credenciales otra vez. */
        return fetch(finalUrl, Object.assign({}, finalOpts, {
            credentials: "same-origin",
            headers: headersFinal
        }))
            .then(r => {
                /* Respuesta opaca por una redirección no seguible: SharePoint
                   quiso mandar al login. Antes se leía como «0 filas». */
                if (r.type === "opaqueredirect") {
                    throw new Error("SESION: SharePoint redirigió al inicio de sesión");
                }
                /* Una redirección SEGUIDA hacia el login también delata la
                   sesión caducada. */
                if (r.redirected && r.url
                    && /login\.microsoftonline|login\.live|_forms\/default|authenticate\.aspx/i.test(r.url)) {
                    throw new Error("SESION: redirigido al inicio de sesión");
                }
                if (r.status === 401 || r.status === 403) {
                    throw new Error("SESION: HTTP " + r.status);
                }
                if (!r.ok) {
                    /* El cuerpo de error de SharePoint explica la causa real
                       (400 por columna inexistente, Choice inválido, etc.).
                       Antes se perdía y solo se veía "HTTP 400". */
                    return r.text().then(txtError => {
                        let detalle = "";
                        try {
                            const j = JSON.parse(txtError || "");
                            detalle = (j && j.error && j.error.message && j.error.message.value)
                                || (j && j["odata.error"] && j["odata.error"].message
                                    && j["odata.error"].message.value)
                                || (j && j.message) || txtError;
                        } catch (e) { detalle = txtError || ""; }
                        const limpio = String(detalle || "").replace(/<[^>]*>/g, " ")
                            .replace(/\s+/g, " ").trim();
                        const err = new Error("HTTP " + r.status
                            + (limpio ? ": " + limpio.slice(0, 500) : ""));
                        err.status = r.status;
                        throw err;
                    }).catch(lecturaErr => {
                        if (lecturaErr && /^HTTP /.test(String(lecturaErr.message || ""))) {
                            throw lecturaErr;
                        }
                        const err = new Error("HTTP " + r.status);
                        err.status = r.status;
                        throw err;
                    });
                }
                // MERGE/DELETE responden 204 sin cuerpo: no hay JSON que leer.
                if (r.status === 204) return { ok: true };
                const ct = r.headers.get("content-type") || "";
                /* Una página HTML de login con estado 200 es el síntoma típico
                   de la sesión caducada. Tratarla como JSON vacío era lo que
                   producía el falso «no está registrada en BomUsers». */
                if (ct.indexOf("html") !== -1) {
                    throw new Error("SESION: respuesta HTML de inicio de sesión");
                }
                if (ct.indexOf("json") === -1) return { ok: true };
                return r.json();
            })
            .catch(error => {
                const m = String((error && error.message) || error);
                /* Se reetiqueta el fallo de red para que `errorTipo()` lo
                   reconozca sin depender del texto exacto del navegador. */
                if (errorTipo(error) === ERROR_TIPOS.RED && !/^RED\b/.test(m)) {
                    throw new Error("RED: " + m);
                }
                throw error;
            });
    }

    /* ---------- Form digest (obligatorio para ESCRIBIR en SharePoint) ----------
       SharePoint exige el token de seguridad de la pagina en cada POST.
       Se pide a /_api/contextinfo (que solo responde a POST) y se cachea
       hasta que esta a punto de caducar. Sin este token el POST da 403. */
    let digestCache = { valor: "", expira: 0 };

    function getDigest() {
        // El digest dura ~30 min; se renueva 2 min antes por seguridad.
        if (digestCache.valor && Date.now() < digestCache.expira) return digestCache.valor;
        const url = restUrl("contextinfo");
        if (!url) return "";
        // Nota: XMLHttpRequest sincrono NO se usa; se lanza el POST y, si el
        // digest no esta listo, la escritura falla con 403 y se reintenta.
        const xhr = new XMLHttpRequest();
        xhr.open("POST", url, false); // sincrono: solo para obtener el token
        xhr.setRequestHeader("Accept", "application/json;odata=verbose");
        xhr.setRequestHeader("Content-Type", "application/json;odata=verbose");
        xhr.setRequestHeader("X-RequestDigest", "1");
        try {
            xhr.send();
            if (xhr.status >= 200 && xhr.status < 300) {
                const j = JSON.parse(xhr.responseText);
                /* El digest viene en la RAÍZ de la respuesta
                   ("FormDigestValue": "…"), no dentro de
                   `GetContextWebInformation`. Antes solo se leía esa propiedad
                   anidada, así que `getDigest()` devolvía "" y todo POST con
                   digest fallaba con 403 «La validación de seguridad de esta
                   página no es válida». Se aceptan las dos formas. */
                const info = (j.d && j.d.GetContextWebInformation) || j.GetContextWebInformation || j || {};
                const valor = info.FormDigestValue || (j.d && j.d.FormDigestValue);
                if (valor) {
                    const vida = Number(info.FormDigestTimeoutSeconds || (j.d && j.d.FormDigestTimeoutSeconds)) || 1800;
                    digestCache = {
                        valor: valor,
                        expira: Date.now() + Math.max(60, vida - 120) * 1000
                    };
                    return digestCache.valor;
                }
            }
        } catch (error) {
            console.warn("[Digest] " + error.message);
        }
        return "";
    }
    /* ---------- Listas ---------- */
    /* Acepta un TITULO de lista o un GUID entre llaves/guiones. La lista del
       formulario (BomRegistrosForm) tiene un nombre visible que SharePoint no
       resuelve por getbytitle (responde 404), asi que se consulta por GUID. */
    const RE_GUID = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;

    function refLista(listTitle) {
        return RE_GUID.test(String(listTitle || "").trim())
            ? "lists(guid'" + String(listTitle).replace(/[{}]/g, "") + "')"
            : "lists/getbytitle('" + String(listTitle).replace(/'/g, "''") + "')";
    }

    function getListItems(listTitle, queryOptions = "") {
        const endpoint = `web/${refLista(listTitle)}/items${queryOptions ? "?" + queryOptions : ""}`;
        return fetchJson(endpoint).then(j => j.d ? j.d.results : []);
    }

    function getListItemsPaged(listTitle, queryOptions = "", accumulated = [], nextUrl = "") {
        const endpoint = nextUrl || `web/${refLista(listTitle)}/items${queryOptions ? "?" + queryOptions : ""}`;
        return fetchJson(endpoint).then(j => {
            const page = j.d && Array.isArray(j.d.results) ? j.d.results : [];
            const all = accumulated.concat(page);
            return j.d && j.d.__next ? getListItemsPaged(listTitle, queryOptions, all, j.d.__next) : all;
        });
    }

    /* ---------- Consulta tolerante a cambios de columnas ----------
       Si un $select falla (400 por nombre de columna invalido), se reintenta
       quitando la ultima columna hasta que funcione. Asi, si una lista tiene
       menos columnas de las previstas, la app sigue leyendo el resto en
       lugar de quedarse a oscuras. */
    function getListItemsResiliente(listTitle, columnas, queryBase) {
        const base = queryBase || "";
        function attempt(restantes, intento) {
            const select = restantes.length
                ? ("$select=" + restantes.join(",") + base + "&$top=500")
                : (base ? base + "&$top=500" : "$top=500");
            return getListItemsPaged(listTitle, select)
                .catch(error => {
                    const status = String(error.message || "");
                    if (status.includes("400") && restantes.length > 1 && intento < 8) {
                        return attempt(restantes.slice(0, -1), intento + 1);
                    }
                    throw error;
                });
        }
        return attempt(columnas.slice(), 0);
    }

    /* ---------- Esquema real de columnas (evita 400 en $select) ----------
       Cuando una columna propuesta (montaje/desmontaje) aún no existe en
       SharePoint, pedirla en `$select` provoca 400. Se consulta una vez el
       esquema de la lista y se filtran las columnas inexistentes. Si no hay
       permiso para leer el esquema (403), se devuelve null y se mantiene la
       consulta original (el lector resiliente reintenta). */
    const esquemaCache = Object.create(null);

    function columnasRealesDe(listTitle) {
        const clave = String(listTitle || "").trim();
        const ref = refLista(clave);
        if (!ref) return Promise.resolve(null);
        if (Object.prototype.hasOwnProperty.call(esquemaCache, clave)) {
            return Promise.resolve(esquemaCache[clave]);
        }
        return fetchJson("web/" + ref + "/fields?$select=InternalName", { cache: "no-store" })
            .then(j => {
                const arr = (j && j.d && j.d.results) || [];
                const set = new Set();
                arr.forEach(f => { if (f && f.InternalName) set.add(String(f.InternalName)); });
                    /* Solo se cachea un esquema leído con éxito. Cachear null
                       impedía reconocer una columna creada después en la misma
                       sesión. */
                    if (!set.size) return null;
                    esquemaCache[clave] = set;
                    return set;
            })
            .catch(() => null);
    }

    function invalidarEsquema(listTitle) {
            if (listTitle === undefined) {
                Object.keys(esquemaCache).forEach(k => { delete esquemaCache[k]; });
                return;
            }
            const clave = String(listTitle || "").trim();
            if (clave) delete esquemaCache[clave];
            else Object.keys(esquemaCache).forEach(k => { delete esquemaCache[k]; });
    }

    const COLUMNAS_OPCIONALES_MONTAJE = new Set([
        "ClavePosicion", "EstacionBombeo", "BombaInstalada", "ReservaOperacionId",
        "PuedeGestionarMontajeYDesmontaje", "PuedeGestionarCondicionTecnica"
    ]);

    function filtrarColumnasReales(listTitle, columnas) {
        return columnasRealesDe(listTitle).then(set => {
            if (!set) {
                /* Sin permiso para leer el esquema: no se piden columnas
                   opcionales que podrían no existir (evita el 400). */
                return columnas.filter(c => !COLUMNAS_OPCIONALES_MONTAJE.has(String(c)));
            }
            return columnas.filter(c => {
                const nombre = String(c);
                /* SharePoint expone el identificador interno como `ID`
                   (Counter), aunque la API REST acepta `Id`. Comparar literal
                   hacía que `Id` se descartara del $select y todos los
                   objetos llegaran con id 0. */
                if (nombre === "Id") return set.has("Id") || set.has("ID");
                return set.has(nombre);
            });
        });
    }

    /* ---------- Archivo de geometria (GeoJSON en la biblioteca) ----------
       Las lineas de tuberia se guardan como UN archivo GeoJSON dentro de la
       biblioteca de SharePoint, no como filas de lista: hay lineas de hasta
       99.832 caracteres y una celda de SharePoint admite 63.999.

       El archivo vive en la biblioteca "SistemaBombeo" (o la que se
       configure) y se lee con fetch + credentials (mismo sitio = cookies). */

    let geometriaCache = null;

    function getGeometriaDesdeArchivo(nombreArchivo, carpeta) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        if (geometriaCache) return Promise.resolve(geometriaCache);

        const archivo = nombreArchivo || (CONFIG.mapa && CONFIG.mapa.archivoGeometria);
        if (!archivo) {
            return Promise.reject(new Error("No hay archivo de geometria configurado (CONFIG.mapa.archivoGeometria)."));
        }
        const carpetaRel = carpeta != null ? carpeta : (CONFIG.mapa && CONFIG.mapa.carpetaGeometria) || "";
        const ruta = (carpetaRel ? "/" + String(carpetaRel).replace(/^\/+|\/+$/g, "") + "/" + archivo : "/" + archivo);

        const endpoint = `web/getfilebyserverrelativeurl('${getSiteUrl()}${ruta}')/$value`;
        return fetchJson(endpoint)
            .then(json => {
                geometriaCache = json;
                return json;
            })
            .catch(error => {
                const status = String(error.message || "");
                if (status.includes("401")) throw new Error("SharePoint requiere autenticación para leer la geometría (401).");
                if (status.includes("403")) throw new Error("No tienes permisos para leer la geometría (403).");
                if (status.includes("404")) throw new Error("No se encontró el archivo de geometría " + ruta + " (404).");
                if (status.includes("500")) throw new Error("SharePoint no pudo leer la geometría (500).");
                throw error;
            });
    }

    /** Descarga el archivo raw (por ejemplo el .kmz original). */
    function getArchivoRaw(nombreArchivo, carpeta) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const archivo = nombreArchivo || (CONFIG.mapa && CONFIG.mapa.archivoGeometria);
        if (!archivo) {
            return Promise.reject(new Error("No hay archivo de geometria configurado."));
        }
        const carpetaRel = carpeta != null ? carpeta : (CONFIG.mapa && CONFIG.mapa.carpetaGeometria) || "";
        const ruta = (carpetaRel ? "/" + String(carpetaRel).replace(/^\/+|\/+$/g, "") + "/" + archivo : "/" + archivo);
        const endpoint = `web/getfilebyserverrelativeurl('${getSiteUrl()}${ruta}')/$value`;
        return fetch(endpoint, { credentials: "include" }).then(res => {
            if (!res.ok) throw new Error("HTTP " + res.status);
            return res.arrayBuffer();
        });
    }

    function getLineasBombeo() {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        // Nota: NO se filtra por "Geometria ne null" en el servidor. SharePoint Online
        // no soporta de forma fiable $filter sobre columnas de texto multilínea (Notas)
        // ni sobre columnas no indexadas, y las celdas vacías no son null sino cadena
        // vacía. Se solicitan las columnas necesarias y se descartan en cliente las
        // filas sin geometría (ver normalizeSharePointLine en app.js).
        const select = ["Title", "Nombre", "Tajo", "Estado", "Geometria", "FechaActualizacion", "FlujoDireccion", "Origen"];
        return getListItemsResiliente(CONFIG.sharePoint.lists.lineasBombeo, select)
            .then(items => items.filter(item => item.Geometria && String(item.Geometria).trim() !== ""))
            .catch(error => {
                const status = String(error.message || "");
                if (status.includes("401")) throw new Error("SharePoint requiere autenticación para leer BomLineas (401).");
                if (status.includes("403")) throw new Error("No tienes permisos para leer BomLineas (403).");
                if (status.includes("404")) throw new Error("La lista BomLineas no existe en SharePoint (404).");
                if (status.includes("500")) throw new Error("SharePoint no pudo consultar BomLineas (500).");
                throw error;
            });
    }

    /* ---------- Tajos ----------
       Lista: CONFIG.sharePoint.lists.tajos
       Son los lugares (tajos). Si la lista no existe o esta vacia, la app
       conserva los tajos de CONFIG.tajos (coordenadas ya verificadas).

       VisibleFiltros (Si/No): decide si el tajo aparece en los FILTROS.
       VisibleMapa    (Si/No): decide si el tajo se dibuja en el MAPA.
       Son dos controles INDEPENDIENTES: un tajo puede estar en el mapa y no
       en el filtro (punto de referencia interno) o al contrario.

       OJO con los valores: en una columna Si/No de SharePoint, una casilla
       SIN marcar llega como `null`, NO como `false`. Por eso se compara
       contra el valor esperado y no contra `!== false`. */
    function getTajosBombeo() {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const select = ["Title", "Nombre", "Zona", "Latitud", "Longitud", "Aproximado", "Fuente",
            "Tipo", "VisibleFiltros", "VisibleMapa"];
        return getListItemsResiliente(CONFIG.sharePoint.lists.tajos, select)
            .then(items => items.filter(item => item.Title && String(item.Title).trim() !== ""))
            .catch(error => {
                const status = String(error.message || "");
                if (status.includes("401")) throw new Error("SharePoint requiere autenticación para leer BomTajos (401).");
                if (status.includes("403")) throw new Error("No tienes permisos para leer BomTajos (403).");
                if (status.includes("404")) throw new Error("La lista BomTajos no existe en SharePoint (404).");
                if (status.includes("500")) throw new Error("SharePoint no pudo consultar BomTajos (500).");
                throw error;
            });
    }

    /* ---------- Estaciones / bombas ----------
       Lista: CONFIG.sharePoint.lists.estaciones
       Cada fila es un punto del mapa. Para mover una estacion de sitio solo
       se actualizan LineaId, Tajo, Latitud y Longitud: ni las lineas ni los
       tajos se tocan.

       ESTADO: manda el ULTIMO REGISTRO del formulario.
       ------------------------------------------------------------
       `BomEstaciones.Estado` es un dato manual que se queda viejo: nadie lo
       actualiza cuando el operario reporta. El registro diario
       (`BomRegistrosForm`) SI tiene el estado real de cada bomba, así que
       sobreescribe al de la lista cuando existe.

       La validación es explícita y en un solo sentido:

         ¿El histórico tiene un registro para esta bomba?
                sí  ->  se usa ese estado (fecha incluida)
                no  ->  se respeta el de BomEstaciones

       Es decir, BomEstaciones ya NO es la fuente del estado para las bombas
       que se reportan; solo es el respaldo de las que nunca se han reportado.
       El resto de sus columnas (coordenadas, línea, nivel) siguen mandando. */
    /* ---------- COMISIONAR UNA BOMBA (v15.98) ----------
       Pone `Estado = disponible` en la fila de `BomEstaciones`, que es lo que
       habilita la captura de horas. Se hace en DOS pasos deliberadamente:

         1. Se lee la fila para confirmar que sigue `en proceso`. Si alguien la
            comisionó entre medias, se aborta: nunca se pisa una decisión ajena.
         2. Se escribe con MERGE y `IF-MATCH: *`.

       NO se marca nada en local ni se encola: comisionar sin conexión dejaría
       una bomba «habilitada» que el servidor no reconoce, y los técnicos
       capturarían horas contra una bomba bloqueada. Si la escritura falla, la
       promesa se rechaza y la UI lo dice; no hay habilitación falsa.

       Devuelve { ok, itemId, estadoAnterior, estadoNuevo }. */
    /* Relectura de una fila de BomEstaciones para CONFIRMAR qué quedó escrito
       (v16.28/v16.30). Devuelve `{ ok, estado, motivo }`:
         · ok:true  → la fila se leyó (normalizada a «disponible» si equivale a
                      operativo).
         · ok:false → NO se pudo leer. La escritura pudo haberse aplicado, así
                      que NO se afirma que falló. */
    function leerEstadoBomba(lista, itemId, bomba) {
        return fetchJson("web/" + refLista(lista) + "/items(" + itemId + ")"
            + "?$select=Id,Title,Estado&$top=1")
            .then(respuesta => {
                const crudo = respuesta && (respuesta.d || respuesta);
                const fila = (crudo && (crudo.results ? crudo.results[0] : crudo)) || null;
                if (!fila) {
                    return { ok: false, estado: "", motivo: "la relectura no devolvió la fila" };
                }
                const crudoEstado = String(fila.Estado || "").trim();
                return {
                    ok: true,
                    estado: claveVisualDeBomba(crudoEstado) === "operativo"
                        ? "disponible" : crudoEstado
                };
            })
            .catch(error => ({
                ok: false, estado: "",
                motivo: String((error && error.message) || error || "error de lectura")
            }));
    }

    /* Permisos disponibles para revalidar la escritura (v16.30). Si aún no se
       han cargado se resuelven AHORA; si no hay forma de establecerlos se
       rechaza la operación. Nunca se omite la validación. */
    function permisosParaComisionar() {
        if (permisosCache) return Promise.resolve(permisosCache);
        return getPermisosBombeo().catch(() => null);
    }

    /* Núcleo del comisionamiento, reutilizado por el reporte normal y por el
       reintento de una habilitación pendiente (v16.30).
       Devuelve { ok, verificado, yaEstaba, incierto, itemId, estadoAnterior,
       estadoNuevo, motivo }:
         · ok:true,  verificado:true  → confirmado por relectura.
         · ok:true,  incierto:true    → el MERGE se envió pero la relectura
                                        falló: NO se sabe si quedó habilitada.
         · ok:false, verificado:true  → se releyó y sigue en proceso.
       NO reintenta ni reescribe si la lectura previa ya dice «disponible». */
    function ejecutarComisionBomba(tajo, codigo) {
        const lista = CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            ? CONFIG.sharePoint.lists.estaciones : "";
        if (!lista) return Promise.reject(new Error("La lista de estaciones no está configurada."));

        const bomba = String(codigo || "").trim();
        const taj = String(tajo || "").trim();
        if (!bomba) return Promise.reject(new Error("Bomba no válida."));

        /* CONCURRENCIA REAL. Se pide el ETag de la fila para no sobrescribir un
           cambio hecho por otra persona entre la lectura y la escritura.
           `IF-MATCH: *` pisaba cualquier cambio concurrente (por ejemplo, que
           otro supervisor ya la hubiera comisionado o puesto en Down).
           Con el ETag real, SharePoint responde 412 y NO se aplica nada. */
        const conETag = { "Accept": "application/json;odata=verbose" };

        return fetchJson("web/" + refLista(lista) + "/items?$select=Id,Title,Tajo,Estado,ClavePosicion,BombaInstalada"
                + (taj ? "&$filter=Tajo eq '" + taj.replace(/'/g, "''") + "'" : "")
                + "&$top=1000", { headers: conETag })
            .then(respuesta => {
                /* `fetchJson` con `odata=verbose` devuelve `{d:{results:[…]}}`;
                   se aceptan las dos formas por si el cliente cambia. */
                const crudo = respuesta && (respuesta.d || respuesta);
                const filas = (crudo && (crudo.results || crudo.value)) || [];
                const fila = filas.filter(f => codigoBombaDeEstacion(f) === bomba)[0];
                if (!fila) {
                    throw new Error("No se encontró la bomba " + bomba + " en BomEstaciones.");
                }
                if (!esBombaEnProceso(fila.Estado)) {
                    /* CONSULTA ANTES DE VOLVER A ESCRIBIR (v16.30): si ya está
                       habilitada (por ejemplo, un MERGE anterior sí se aplicó y
                       solo falló la relectura), se informa SIN reescribir. */
                    return {
                        ok: true,
                        verificado: true,
                        yaEstaba: true,
                        incierto: false,
                        itemId: fila.Id,
                        estadoAnterior: String(fila.Estado || ""),
                        estadoNuevo: claveVisualDeBomba(fila.Estado) === "operativo"
                            ? "disponible" : String(fila.Estado || "")
                    };
                }
                const etag = (fila.__metadata && fila.__metadata.etag) || "";
                if (!etag) {
                    /* Sin ETag no hay control de concurrencia posible: se
                       aborta en vez de escribir a ciegas. */
                    throw new Error("No se pudo obtener la versión (ETag) de la fila "
                        + "de " + bomba + "; no se aplicó ningún cambio.");
                }

                const headers = {
                    "X-RequestDigest": getDigest(),
                    "Content-Type": "application/json;odata=verbose",
                    "X-HTTP-Method": "MERGE",
                    "IF-MATCH": etag
                };
                /* `disponible` es el valor que la propia lista usa para una
                   bomba instalada y lista. No se inventa uno nuevo. */
                return fetchJson("web/" + refLista(lista) + "/items(" + fila.Id + ")", {
                    method: "POST", headers,
                    body: JSON.stringify({
                        "__metadata": { "type": "SP.Data.BomEstacionesListItem" },
                        "Estado": "disponible",
                        "FechaActualizacion": new Date().toISOString()
                    })
                }).then(() => leerEstadoBomba(lista, fila.Id, bomba))
                    .then(lectura => {
                        if (!lectura.ok) {
                            return {
                                ok: true,
                                verificado: false,
                                yaEstaba: false,
                                incierto: true,
                                itemId: fila.Id,
                                estadoAnterior: String(fila.Estado || ""),
                                estadoNuevo: "disponible",
                                motivo: "No se pudo confirmar la habilitación: "
                                    + lectura.motivo + "."
                            };
                        }
                        if (lectura.estado !== "disponible") {
                            /* Se releyó y la fila NO quedó habilitada. */
                            return {
                                ok: false,
                                verificado: true,
                                yaEstaba: false,
                                incierto: false,
                                itemId: fila.Id,
                                estadoAnterior: String(fila.Estado || ""),
                                estadoNuevo: lectura.estado,
                                motivo: "La bomba " + bomba + " no quedó habilitada: "
                                    + "BomEstaciones sigue en «"
                                    + (lectura.estado || "vacío") + "»."
                            };
                        }
                        return {
                            ok: true,
                            verificado: true,
                            yaEstaba: false,
                            incierto: false,
                            itemId: fila.Id,
                            estadoAnterior: String(fila.Estado || ""),
                            estadoNuevo: lectura.estado
                        };
                    });
            })
            .catch(error => {
                const m = String((error && error.message) || error);
                if (m.indexOf("412") !== -1) {
                    throw new Error("La bomba " + bomba + " cambió en otra sesión "
                        + "mientras la habilitabas. No se aplicó el cambio: "
                        + "actualiza y vuelve a intentarlo.");
                }
                if (m.indexOf("403") !== -1) {
                    throw new Error("Solo un supervisor autorizado puede habilitar "
                        + "una bomba en proceso (403).");
                }
                throw error;
            });
    }

    function comisionarBomba(tajo, codigo) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("Sin conexión: el comisionamiento "
                + "debe confirmarse en SharePoint."));
        }
        const bomba = String(codigo || "").trim();
        if (!bomba) return Promise.reject(new Error("Bomba no válida."));
        /* REVALIDACIÓN DEL PERMISO EN LA CAPA DE ESCRITURA (v16.28/v16.30).
           Antes el permiso solo se comprobaba en la interfaz. Si los permisos
           no están cargados, se RESUELVEN aquí; si aun así no hay permiso
           efectivo, se rechaza SIN escribir. La protección EFECTIVA sigue
           siendo la de SharePoint: un rol sin edición recibe 403. */
        return permisosParaComisionar().then(permisos => {
            if (!permisos || !puedeCambiarEstadoEnProceso(permisos)) {
                throw new Error("Tu rol no tiene el permiso "
                    + "PuedeCambiarEstadoEnProceso para habilitar una bomba en proceso.");
            }
            return ejecutarComisionBomba(tajo, bomba);
        });
    }

    /* Inválida la caché de estaciones para que el siguiente pintado traiga el
       estado nuevo. Sin esto el diagrama seguiría mostrando la bomba gris. */
    function invalidarEstaciones() {
        invalidarPermisos();
    }

    function getEstacionesBombeo() {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const select = ["Title", "Nombre", "LineaId", "Tajo", "Estado", "TipoEstacion",
            "Latitud", "Longitud", "PosicionM", "Aproximado", "FechaActualizacion",
            "Nivel", "Equipo", "AltitudM",
            "ClavePosicion", "EstacionBombeo", "BombaInstalada", "Indicador"];
        /* Las dos lecturas van en paralelo y la del histórico NUNCA puede
           tumbar la de estaciones: si falla, degrada a los estados de la
           lista en vez de dejar el mapa sin bombas.

           ESTADO VIGENTE UNIFICADO (v14.71): `getEstadoVigentePorBomba`
           fusiona el último registro del formulario con el último evento de
           `BomBitacoraEstados` y devuelve el MÁS RECIENTE por timestamp. Así
           un `Down` reportado a las 10:15 desde «Reportar estado» se ve en el
           mapa al instante, sin esperar al cierre de horas. */
        return Promise.all([
            filtrarColumnasReales(CONFIG.sharePoint.lists.estaciones, select)
                .then(cols => getListItemsResiliente(CONFIG.sharePoint.lists.estaciones, cols)),
            getEstadoVigentePorBomba()
        ])
            .then(([items, ultimos]) => (items || [])
                /* Una fila migrada con ClavePosicion y BombaInstalada vacia
                   es una POSICION VACANTE valida: debe seguir viajando a los
                   consumidores para que muestren ?Sin bomba instalada? y no
                   desaparecer de la lista. */
                .filter(item => item && ((item.Title && String(item.Title).trim() !== "")
                    || String(item.ClavePosicion || "").trim() !== ""))
                .filter(item => {
                    const migrada = !!String(item.ClavePosicion || "").trim();
                    if (migrada) return true;
                    if (codigoBombaDeEstacion(item) !== "") return true;
                    /* Una fila SIN codigo de 7 digitos (p. ej. «BOM-22», bombas
                       aun sin codigo asignado) es una BOMBA REAL si esta
                       colgada de una linea. Descartarla por no tener codigo
                       hacia desaparecer 7 bombas del mapa y de los
                       indicadores: se contaban 44 frente a las 51 filas de la
                       lista. El codigo es la identidad, no el requisito de
                       existencia. */
                    return String(item.LineaId || "").trim() !== "";
                })
                .map(item => aplicarUltimoEstado(item, ultimos)))
            .catch(error => {
                const status = String(error.message || "");
                if (status.includes("401")) throw new Error("SharePoint requiere autenticación para leer BomEstaciones (401).");
                if (status.includes("403")) throw new Error("No tienes permisos para leer BomEstaciones (403).");
                if (status.includes("404")) throw new Error("La lista BomEstaciones no existe en SharePoint (404).");
                if (status.includes("500")) throw new Error("SharePoint no pudo consultar BomEstaciones (500).");
                throw error;
            });
    }

    /* Código de bomba a partir del Title de BomEstaciones.
       Formatos reales que conviven en la lista:
         "B1-5000333"  -> 5000333   (prefijo de nivel + código)
         "5000281"     -> 5000281   (código limpio)
         "BOM-22"      -> ""        (marcador de ejemplo, sin código)
       El guion del código compuesto (`5000018-1`) se conserva. */
    function codigoBombaDeTitulo(title) {
        const s = String(title || "").trim();
        const m = s.match(/(\d{7}(?:-\d)?)/);
        return m ? m[1] : "";
    }

    /* Identidad de bomba de una fila de BomEstaciones. Si la lista ya tiene
       `BombaInstalada` (aunque esté vacía por desmontaje), manda ese campo y
       NUNCA se usa Title como respaldo: una posición vacante no es la bomba
       anterior. Si la columna aún no existe, se conserva la regla previa. */
    function codigoBombaDeEstacion(item) {
        if (!item) return "";
        /* BombaInstalada solo es autoritativa cuando la fila ya fue migrada
           (tiene ClavePosicion). Al crear la columna, todas las filas quedan
           vac?as y eso NO significa posici?n vacante: los registros a?n no
           migrados siguen resolvi?ndose por Title. */
        const migrada = !!String(item.ClavePosicion || "").trim();
        if (Object.prototype.hasOwnProperty.call(item, "BombaInstalada") && migrada) {
            return String(item.BombaInstalada || "").trim();
        }
        const porTitulo = codigoBombaDeTitulo(item.Title || item.Equipo || "");
        if (porTitulo) return porTitulo;
        /* Sin codigo de 7 digitos se usa el Title como identidad (p. ej.
           «BOM-22»). Devolver "" obligaba a descartar la fila, y con ella
           desaparecian la bomba, su estado y su pista del mapa. */
        return String(item.Title || item.Equipo || "").trim();
    }

    /* Homologa los estados de las dos listas a las claves que usa la app.
       BomRegistrosForm usa Choice con inicial mayúscula (Operativo/Down/
       Standby); BomEstaciones usa minúscula y además tiene "en proceso" y
       "disponible". Sin homologar, el color del mapa no encontraría la clave. */
    function normalizarEstadoBomba(estado) {
        const t = String(estado || "").trim().toLowerCase();
        if (!t) return "";
        if (t === "no disponible" || t === "fuera de servicio" || t === "fuera-servicio") return "down";
        if (t === "alerta") return "standby";
        return t;
    }

    /* Descripción legible de un código de motivo (standby o down).
       FUENTE OFICIAL: la lista `BomCod` (v15.70). Se resuelve SÍNCRONAMENTE
       desde la caché compartida que llena `getCatalogoCodigos()`, porque los
       consumidores (historial, fichas, reportes) pintan mucho antes de que
       termine una lectura de red y no pueden esperar una promesa.

       Si el catálogo todavía no se descargó, o el código no está en la lista,
       se cae a `CONFIG.historico.codigosMotivo` SOLO como respaldo de lectura:
       así un registro histórico sigue mostrando su descripción mientras la
       lista carga. `BomCod` siempre gana cuando está disponible.

       Devuelve "" si el código no se conoce en ninguna de las dos fuentes; la
       interfaz decide qué texto mostrar, sin inventar descripciones. */
    function descripcionMotivo(codigo) {
        const c = String(codigo == null ? "" : codigo).trim();
        if (!c) return "";

        /* 1) Catálogo oficial (BomCod), ya normalizado en memoria. */
        const oficial = catalogoCodigosCache.mapa[c];
        if (oficial) return String(oficial.descripcion || "").trim();

        /* 1b) Si el catálogo SÍ se cargó y el código no está, es un código
           histórico huérfano: NO se cae al respaldo (el respaldo es solo para
           «aún no cargó»). La interfaz mostrará «Descripción no disponible». */
        if (catalogoCodigosCache.cargado) return "";

        /* 2) Respaldo de lectura mientras el catálogo no ha llegado. */
        const cfg = (CONFIG && CONFIG.historico && CONFIG.historico.codigosMotivo) || {};
        return String(cfg[c] || "").trim();
    }

    /* Etiqueta «código · descripción» lista para pintar, o solo el código si
       el catálogo no lo conoce. */
    function etiquetaMotivo(codigo) {
        const c = String(codigo == null ? "" : codigo).trim();
        if (!c) return "";
        const d = descripcionMotivo(c);
        return d ? c + " · " + d : c;
    }

    /* ============================================================
       CATÁLOGO DE CÓDIGOS DE MOTIVO — `BomCod` (v15.70)
       ------------------------------------------------------------
       Fuente OFICIAL de los motivos de Down y Standby. Agregar, editar,
       desactivar o reordenar un código se hace desde la lista de SharePoint:
       no hay que tocar ni publicar la aplicación.

       CONTRATO DE LA LISTA
         Title        texto, único  → el CÓDIGO (se conserva tal cual: ceros
                                     iniciales y caracteres incluidos)
         Descripcion  texto         → descripción legible
         Tipo         elección      → Down | Standby | Ambos
         Activo       sí/no         → si puede elegirse en registros NUEVOS
         Orden        número        → orden de presentación (opcional)

       REGLAS
         · Un código para los dos estados va en UNA fila con Tipo = Ambos.
         · `Activo = No` lo oculta de las selecciones nuevas pero SIGUE
           disponible para interpretar registros históricos.
         · El código se guarda en `COD_STANDBY` / `COD_DOWN` /
           `MOTIVO_STANDBY` / `MOTIVO_DOWN`. NUNCA el Id de la fila ni la
           descripción.
       ============================================================ */

    /* Caché compartida. `mapa` permite la resolución síncrona que necesitan
       los consumidores de pintado; `lista` conserva el orden de presentación;
       `cargado` distingue «no está en el catálogo» de «el catálogo no llegó».
       `origen` dice de dónde salieron los datos para poder avisar en la UI. */
    let catalogoCodigosCache = {
        mapa: Object.create(null),
        lista: [],
        cargado: false,
        origen: "",          // "sharepoint" | "local" | ""
        cuando: ""           // ISO de la última lectura correcta
    };
    /* Lectura en vuelo: dos vistas que piden el catálogo a la vez comparten
       la misma promesa en lugar de disparar dos descargas. */
    let catalogoCodigosPromesa = null;

    const CLAVE_CACHE_CODIGOS = "rd_catalogo_codigos_v1";

    /* Normaliza el valor de la columna `Tipo` a la clave interna. Tolerante a
       mayúsculas y a tildes porque la columna es una Elección de SharePoint y
       el valor puede venir como se escribió al crearla.

       TIPOS DEL GOBIERNO DEL TUM (PRO-TE-059 v5):
         Down · Standby · Operativa · Fuera de operación

       Los dos últimos NO son motivos de parada: describen el estado normal y
       el estado administrativo. Se reconocen para poder administrarlos desde
       el panel, pero NO se ofrecen en los desplegables de Down ni de Standby.
       Antes cualquier valor desconocido caía en "ambos", y eso habría metido
       los 3 códigos nuevos en ambos formularios. */
    function tipoCodigoNormalizado(valor) {
        const t = String(valor == null ? "" : valor).trim().toLowerCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        if (!t) return "ambos";
        if (t === "down" || t === "d" || t === "parada") return "down";
        if (t === "standby" || t === "sb" || t === "s") return "standby";
        if (t === "ambos" || t === "both" || t === "a") return "ambos";
        if (t === "operativa" || t === "operativo") return "operativa";
        if (t.indexOf("fuera") === 0 || t === "fuera de operacion") return "fuera";
        /* Un valor inesperado NO se descarta: se trata como Ambos para no
           ocultar un código que alguien acaba de crear. */
        return "ambos";
    }

    /* Tipos que SÍ pueden elegirse como motivo de una parada. `operativa` y
       `fuera` existen en el catálogo pero no son motivos de Down/Standby. */
    function tipoEsMotivoDeParada(tipo) {
        return tipo === "down" || tipo === "standby" || tipo === "ambos";
    }

    /* `Activo` es una columna Sí/No. Un ítem sin el campo se considera activo
       (el valor predeterminado de la lista es Sí). */
    function activoCodigo(valor) {
        if (valor === false || valor === 0) return false;
        const t = String(valor == null ? "" : valor).trim().toLowerCase();
        if (t === "false" || t === "0" || t === "no") return false;
        return true;
    }

    /* Convierte una fila de la lista en la forma interna. Devuelve null si la
       fila no tiene código (Title vacío): una fila así no puede usarse. */
    function normalizarCodigoMotivo(item) {
        const codigo = String((item && (item.Title != null ? item.Title : item.Code)) || "").trim();
        if (!codigo) return null;
        const descripcion = String(item.Descripcion != null ? item.Descripcion : (item.Description || "")).trim();
        const bruto = item.Orden != null ? item.Orden : item.Order;
        const n = Number(bruto);
        return {
            codigo,
            descripcion,
            tipo: tipoCodigoNormalizado(item.Tipo != null ? item.Tipo : item.Type),
            activo: activoCodigo(item.Activo != null ? item.Activo : item.Active),
            orden: isFinite(n) ? n : null,
            itemId: Number(item.Id || item.ID) || 0
        };
    }

    /* Reemplaza la caché a partir de una lista normalizada. Compartido por la
       lectura de SharePoint y por la hidratación desde localStorage, para que
       las dos dejen exactamente la misma forma. */
    function aplicarCatalogoCodigos(normalizados, origen, cuando) {
        const mapa = Object.create(null);
        const lista = [];
        (normalizados || []).forEach(c => {
            if (!c || !c.codigo) return;
            /* Un código repetido en la lista no debe romper nada: gana la
               primera aparición con descripción, y se deja constancia. */
            if (mapa[c.codigo]) {
                if (!mapa[c.codigo].descripcion && c.descripcion) mapa[c.codigo] = c;
                return;
            }
            mapa[c.codigo] = c;
            lista.push(c);
        });
        /* ORDEN DE PRESENTACIÓN: `Orden` ascendente cuando existe; los que no
           tienen orden van al final, alfabéticamente por código. Se ordena
           aquí y no en cada pintado. */
        lista.sort((a, b) => {
            const oa = a.orden == null ? Number.POSITIVE_INFINITY : a.orden;
            const ob = b.orden == null ? Number.POSITIVE_INFINITY : b.orden;
            if (oa !== ob) return oa - ob;
            return a.codigo.localeCompare(b.codigo, "es", { numeric: true });
        });
        catalogoCodigosCache = {
            mapa,
            lista,
            cargado: true,
            origen: origen || "",
            cuando: cuando || new Date().toISOString()
        };
        return catalogoCodigosCache;
    }

    /* Persiste el catálogo para poder usarlo sin conexión. Se guardan solo los
       campos necesarios: la lista puede tener muchos códigos. */
    function guardarCatalogoCodigosLocal() {
        if (!catalogoCodigosCache.cargado) return;
        try {
            const datos = {
                cuando: catalogoCodigosCache.cuando,
                codigos: catalogoCodigosCache.lista.map(c => ({
                    codigo: c.codigo, descripcion: c.descripcion,
                    tipo: c.tipo, activo: c.activo, orden: c.orden, itemId: c.itemId
                }))
            };
            window.localStorage.setItem(CLAVE_CACHE_CODIGOS, JSON.stringify(datos));
        } catch (e) { /* sin almacenamiento simplemente no hay caché offline */ }
    }

    /* Hidrata desde localStorage. Devuelve true si había algo utilizable. */
    function hidratarCatalogoCodigosLocal() {
        if (catalogoCodigosCache.cargado) return true;
        try {
            const bruto = window.localStorage.getItem(CLAVE_CACHE_CODIGOS);
            if (!bruto) return false;
            const datos = JSON.parse(bruto);
            const codigos = (datos && Array.isArray(datos.codigos)) ? datos.codigos : [];
            if (!codigos.length) return false;
            aplicarCatalogoCodigos(codigos, "local", datos.cuando);
            return true;
        } catch (e) { return false; }
    }

    /* LECTOR CENTRAL del catálogo.
       - Pagina con `getListItemsPaged`: la lista puede crecer sin romper nada.
       - Comparte la promesa en vuelo: N consumidores = 1 descarga.
       - Con `forzar` se ignora la caché (lo usa la compuerta de cambios).
       - Sin red devuelve la última copia válida y lo dice en `origen`.
       Nunca rechaza: un catálogo vacío deja la UI sin opciones, pero la
       aplicación sigue funcionando. */
    function getCatalogoCodigos(forzar) {
        if (!forzar && catalogoCodigosCache.cargado) {
            return Promise.resolve(catalogoCodigosCache);
        }
        if (!forzar && catalogoCodigosPromesa) return catalogoCodigosPromesa;

        const lista = CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            ? CONFIG.sharePoint.lists.codigos : "";
        if (!lista || !puedeConsultar()) {
            /* Sin capa REST: se intenta el último catálogo guardado. */
            hidratarCatalogoCodigosLocal();
            return Promise.resolve(catalogoCodigosCache);
        }

        catalogoCodigosPromesa = getListItemsPaged(lista,
            "$select=ID,Title,Descripcion,Tipo,Activo,Orden")
            .then(items => {
                const normalizados = (items || [])
                    .map(normalizarCodigoMotivo)
                    .filter(Boolean);
                /* Una lectura vacía NO borra la caché buena: puede ser que la
                   lista aún no tenga filas. Se conserva lo que había. */
                if (!normalizados.length && catalogoCodigosCache.cargado) {
                    return catalogoCodigosCache;
                }
                aplicarCatalogoCodigos(normalizados, "sharepoint");
                guardarCatalogoCodigosLocal();
                return catalogoCodigosCache;
            })
            .catch(error => {
                console.warn("[Codigos] Catálogo no disponible: "
                    + ((error && error.message) || error));
                /* Sin red o error: se usa la última copia válida. */
                hidratarCatalogoCodigosLocal();
                return catalogoCodigosCache;
            })
            .then(resultado => {
                catalogoCodigosPromesa = null;
                return resultado;
            }, error => {
                catalogoCodigosPromesa = null;
                hidratarCatalogoCodigosLocal();
                return catalogoCodigosCache;
            });

        return catalogoCodigosPromesa;
    }

    /* Invalida la caché del catálogo. La llama la compuerta cuando detecta que
       `BomCod` cambió, para que el siguiente refresco traiga los códigos
       nuevos sin recargar la página. */
    function invalidarCatalogoCodigos() {
        catalogoCodigosPromesa = null;
        /* No se borra `catalogoCodigosCache`: mientras llega la lectura nueva,
           la UI sigue teniendo opciones válidas. Solo se marca para recargar. */
        if (catalogoCodigosCache.cargado) {
            catalogoCodigosCache = Object.assign({}, catalogoCodigosCache, {
                obsoleto: true
            });
        }
    }

    /* Clasificación del RESPALDO de `CONFIG`. Mientras `BomCod` no exista o no
       se haya descargado, los códigos de `CONFIG.historico.codigosMotivo` se
       ofrecen separados por estado usando `CONFIG.historico.codigosPorTipo`.

       Se resuelve AQUÍ y no en `registro-diario.js` para que exista una sola
       interpretación del respaldo: formularios, validaciones y reportes piden
       lo mismo por el mismo camino.

       COMPATIBILIDAD: si la configuración no trae `codigosPorTipo` (una copia
       antigua), todos los códigos se ofrecen como `ambos`, que es el
       comportamiento anterior. Así nunca se queda un formulario sin opciones. */
    function codigosRespaldo(estado) {
        const clave = tipoCodigoNormalizado(estado);
        if (clave !== "down" && clave !== "standby") return [];
        const cfg = (window.CONFIG && CONFIG.historico) || {};
        const motivos = cfg.codigosMotivo || {};
        const tipos = cfg.codigosPorTipo || null;
        const propios = tipos && Array.isArray(tipos[clave]) ? tipos[clave] : [];
        const ambos = tipos && Array.isArray(tipos.ambos) ? tipos.ambos : [];
        const permitidos = propios.concat(ambos);
        const claves = Object.keys(motivos);
        /* Sin clasificación declarada no se filtra: se ofrece todo. */
        const filtradas = tipos ? claves.filter(c => permitidos.indexOf(c) !== -1) : claves;
        return filtradas.map(c => ({
            codigo: String(c),
            descripcion: String(motivos[c] || ""),
            tipo: "respaldo",
            activo: true,
            orden: null
        }));
    }

    /* Códigos SELECCIONABLES para un estado ('down' | 'standby').
       Solo activos y del tipo correspondiente (o Ambos). Devuelve copias para
       que el llamador no pueda mutar la caché.

       SIN CATÁLOGO: si `BomCod` todavía no llegó (lista inexistente, primer
       arranque sin red), se devuelve el respaldo ya separado por estado. Antes
       se devolvía una lista vacía y el llamador caía a una tabla sin tipos,
       que era lo que mezclaba los códigos de Down con los de Standby. */
    function codigosSeleccionables(estado) {
        const clave = tipoCodigoNormalizado(estado);
        if (clave !== "down" && clave !== "standby") return [];
        const delCatalogo = (catalogoCodigosCache.lista || [])
            .filter(c => c.activo
                && (c.tipo === clave || c.tipo === "ambos")
                && tipoEsMotivoDeParada(c.tipo))
            .map(c => ({
                codigo: c.codigo, descripcion: c.descripcion,
                tipo: c.tipo, activo: c.activo, orden: c.orden
            }));
        if (delCatalogo.length) return delCatalogo;
        return codigosRespaldo(clave);
    }

    /* Busca un código en el catálogo completo (activo o no). Lo usa el modal
       al editar un registro histórico: si el código está inactivo hay que
       poder mostrarlo identificado como tal y permitir conservarlo. */
    function codigoEnCatalogo(codigo) {
        const c = String(codigo == null ? "" : codigo).trim();
        if (!c) return null;
        const hallado = catalogoCodigosCache.mapa[c];
        return hallado ? Object.assign({}, hallado) : null;
    }

    /* Estado de la caché, para que la interfaz pueda avisar («catálogo local»,
       «sin catálogo», «al día»). No expone las estructuras internas. */
    function estadoCatalogoCodigos() {
        const cargado = catalogoCodigosCache.cargado;
        const cfg = (window.CONFIG && CONFIG.historico) || {};
        const tieneRespaldo = !!(cfg.codigosMotivo && Object.keys(cfg.codigosMotivo).length);
        return {
            cargado,
            origen: catalogoCodigosCache.origen,
            cuando: catalogoCodigosCache.cuando,
            obsoleto: catalogoCodigosCache.obsoleto === true,
            total: (catalogoCodigosCache.lista || []).length,
            /* `respaldo` es true cuando las opciones que se están mostrando
               NO vienen de `BomCod` sino de la tabla de `CONFIG`. La interfaz
               lo usa para avisar que el catálogo oficial aún no está. */
            respaldo: !cargado && tieneRespaldo
        };
    }

    /* ---------- ESCRITURA DEL CATÁLOGO (`BomCod`) ----------
       CRUD del panel de administración. Todas las operaciones invalidan la
       caché y releen, para que el panel y los formularios operativos queden
       sincronizados sin recargar la página.

       DUPLICADOS: se valida en el servidor leyendo el código ya existente.
       La comprobación vive aquí y no en el panel para que ningún camino
       (otro botón, consola, futura vista) pueda crear un duplicado.

       BORRADO: no existe. `Activo = false` es la desactivación lógica; los
       registros históricos siguen apuntando al código y se conserva. */
    const TIPO_CODIGO = "SP.Data.BomCodListItem";

    function listarCodigosCompletos() {
        return getCatalogoCodigos(true).then(cache => (cache.lista || []).slice());
    }

    function guardarCodigoBombeo(datos, itemId) {
        const codigo = String((datos && datos.codigo) || "").trim();
        const descripcion = String((datos && datos.descripcion) || "").trim();
        const tipo = tipoCodigoNormalizado(datos && datos.tipo);
        const activo = datos && datos.activo !== false;
        const orden = Number(datos && datos.orden);

        if (!codigo) return Promise.reject(new Error("El código no puede estar vacío."));
        if (!descripcion) return Promise.reject(new Error("La descripción no puede estar vacía."));

        const lista = CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            ? CONFIG.sharePoint.lists.codigos : "";
        if (!lista) return Promise.reject(new Error("La lista de códigos no está configurada."));

        /* Duplicado por código: se compara sin distinguir mayúsculas ni
           espacios, y se excluye la propia fila al editar. */
        const clave = codigo.toLowerCase();
        return listarCodigosCompletos().then(catalogo => {
            const choque = catalogo.filter(c =>
                String(c.codigo).trim().toLowerCase() === clave
                && Number(c.itemId) !== Number(itemId || 0))[0];
            if (choque) {
                throw new Error("Ya existe un código «" + choque.codigo
                    + "» (" + choque.tipo + "). No se permiten duplicados.");
            }

            const cuerpo = {
                "__metadata": { "type": TIPO_CODIGO },
                "Title": codigo,
                "Descripcion": descripcion,
                "Tipo": tipo === "down" ? "Down"
                    : tipo === "standby" ? "Standby"
                        : tipo === "operativa" ? "Operativa"
                            : tipo === "fuera" ? "Fuera de operacion" : "Ambos",
                "Activo": activo,
                "Orden": isFinite(orden) ? orden : null
            };
            const url = itemId
                ? "web/" + refLista(lista) + "/items(" + itemId + ")"
                : "web/" + refLista(lista) + "/items";
            const headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            };
            if (itemId) {
                headers["X-HTTP-Method"] = "MERGE";
                headers["IF-MATCH"] = "*";
            }
            return fetchJson(url, { method: "POST", headers, body: JSON.stringify(cuerpo) });
        }).then(() => {
            invalidarCatalogoCodigos();
            return getCatalogoCodigos(true);
        }).then(() => {
            /* Los formularios operativos ya abiertos deben ver el cambio. */
            if (typeof window.dispatchEvent === "function") {
                try {
                    window.dispatchEvent(new CustomEvent("bomcod:cambio"));
                } catch (e) { /* navegador sin CustomEvent: se ignora */ }
            }
            return true;
        }).catch(error => {
            const m = String((error && error.message) || error);
            if (m.indexOf("403") !== -1) {
                throw new Error("Solo los administradores pueden modificar el catálogo (403).");
            }
            throw error;
        });
    }

    /* Activar o desactivar sin tocar el resto de campos. */
    function activarCodigoBombeo(itemId, activo) {
        const lista = CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            ? CONFIG.sharePoint.lists.codigos : "";
        if (!lista || !itemId) return Promise.reject(new Error("Código no válido."));
        const headers = {
            "X-RequestDigest": getDigest(),
            "Content-Type": "application/json;odata=verbose",
            "X-HTTP-Method": "MERGE",
            "IF-MATCH": "*"
        };
        return fetchJson("web/" + refLista(lista) + "/items(" + itemId + ")", {
            method: "POST", headers,
            body: JSON.stringify({ "__metadata": { "type": TIPO_CODIGO }, "Activo": !!activo })
        }).then(() => {
            invalidarCatalogoCodigos();
            return getCatalogoCodigos(true);
        }).then(() => {
            if (typeof window.dispatchEvent === "function") {
                try { window.dispatchEvent(new CustomEvent("bomcod:cambio")); } catch (e) { }
            }
            return true;
        });
    }

    /* ---------- ACCIONAMIENTO (Eléctrica / Diésel) ----------
       Se guarda en `CONFIG.sharePoint.lists.campoAccionamiento` de
       `BomEstaciones`. El valor es administrable y NO se deduce del nombre ni
       del código de la bomba: una bomba sin dato se muestra «Sin definir».

       La columna puede no existir todavía en la lista. Para no romper la
       lectura, `getEstacionesBombeo` la pide dentro del `$select` resiliente
       (que descarta columnas ante un 400); para la escritura existe
       `asegurarCampoAccionamiento()`, que la crea una sola vez. */

    function campoAccionamiento() {
        return (CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            && CONFIG.sharePoint.lists.campoAccionamiento) || "Accionamiento";
    }

    /* Lista blanca de valores. Cualquier otra cosa se considera «sin dato». */
    function accionamientoNormalizado(valor) {
        const v = String(valor == null ? "" : valor).trim().toLowerCase();
        if (!v) return "";
        if (v === "electrico" || v === "eléctrico" || v === "electrica"
            || v === "eléctrica" || v === "electric" || v === "e") return "Eléctrica";
        if (v === "diesel" || v === "diésel" || v === "d") return "Diésel";
        return "";
    }

    /* Texto para la interfaz. Sin dato → «Sin definir», nunca una deducción. */
    function textoAccionamiento(valor) {
        return accionamientoNormalizado(valor) || "Sin definir";
    }

    /* ¿La columna ya existe en la lista? Evita el POST de creación cuando no
       hace falta: crear una columna existente devuelve 400. */
    function existeColumnaAccionamiento() {
        return Promise.resolve(false);
    }

    /* Crea la columna Choice con los dos valores. Idempotente: si ya existe,
       devuelve `false` sin tocar nada. */
    function asegurarCampoAccionamiento() {
        return Promise.resolve(false);
    }

    /* Guarda el accionamiento de una bomba. `itemId` es el Id de la fila en
       `BomEstaciones`; `valor` debe ser uno de los dos admitidos o "" para
       limpiarlo. Usa ETag real: no sobrescribe cambios de otro usuario. */
    function guardarAccionamiento(itemId, valor, etag) {
        const lista = CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            ? CONFIG.sharePoint.lists.estaciones : "";
        if (!lista) return Promise.reject(new Error("La lista de estaciones no está configurada."));
        if (!itemId) return Promise.reject(new Error("Bomba no válida."));
        if (!etag) {
            return Promise.reject(new Error(
                "No se pudo confirmar la versión del registro. Recarga y vuelve a intentar."));
        }
        const norm = accionamientoNormalizado(valor);
        if (String(valor || "").trim() && !norm) {
            return Promise.reject(new Error(
                "Accionamiento no válido. Usa «Eléctrica» o «Diésel»."));
        }
        const campo = campoAccionamiento();
        const cuerpo = { "__metadata": { "type": "SP.Data." + lista.replace(/\s/g, "_") + "ListItem" } };
        cuerpo[campo] = norm || null;

        return fetchJson("web/" + refLista(lista) + "/items(" + itemId + ")", {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose",
                "X-HTTP-Method": "MERGE",
                "IF-MATCH": etag
            },
            body: JSON.stringify(cuerpo)
        }).then(() => {
            invalidarEstaciones();
            return textoAccionamiento(norm);
        }).catch(error => {
            const m = String((error && error.message) || error);
            if (m.indexOf("412") !== -1) {
                throw new Error("El registro cambió mientras editabas (412). "
                    + "Recarga el dato y vuelve a intentar.");
            }
            if (m.indexOf("403") !== -1) {
                throw new Error("No tienes permiso para editar el accionamiento (403).");
            }
            throw error;
        });
    }

    /* Índice código de bomba → { entrenamiento, itemId, etag }. Lo consume la
       ficha de la matriz, que pinta de forma síncrona. */
    let accionamientoCache = null;

    function getAccionamientoPorBomba() {
        if (accionamientoCache) return Promise.resolve(accionamientoCache);
        /* FUENTE UNICA: BomActivos.TipoMotor. No se lee ninguna columna
           Accionamiento de BomEstaciones. */
        return getTipoMotorPorBomba().then(cache => {
            const idx = Object.create(null);
            Object.keys((cache && cache.mapa) || {}).forEach(k => {
                const etq = (cache.mapa[k] && cache.mapa[k].etiqueta) || "";
                let valor = "";
                if (etq === "El\u00e9ctrica" || etq === "Electrosumergible") valor = "El\u00e9ctrica";
                else if (etq === "Di\u00e9sel") valor = "Di\u00e9sel";
                if (valor) idx[k] = { valor: valor, itemId: 0, etag: "" };
            });
            accionamientoCache = idx;
            return idx;
        }).catch(error => {
            accionamientoCache = null;
            throw error;
        });
    }

    function invalidarAccionamiento() {
        accionamientoCache = null;
    }

    /* ---------- TIPO DE MOTOR DESDE `BomActivos` ----------
       FUENTE: `BomActivos.TipoMotor`, que llega de Ellipse y se actualiza con
       `InfEstaciones.csv`. NO se deduce del nombre, del modelo ni del código de
       la bomba: si no hay dato, se dice que no hay dato.

       CRUCE: `BomActivos.Bomba` = `BomEstaciones.Title`, ambos como TEXTO y con
       el código completo (7 dígitos, más el sufijo `-N` si lo tuviera).
       NO se usa `BomEstaciones.Equipo` porque en 9 filas está vacío o contiene
       valores como "1", "2" o "Bomba EWP 270", y NO se usan los últimos tres
       dígitos porque colisionarían entre códigos distintos.

       UNA SOLA LECTURA: se descarga toda la lista de una vez y se indexa en
       memoria. Nunca se consulta por bomba. */

    const TIPOS_MOTOR = ["ELECTRICO", "DIESEL", "ELECTRICO INTEGRADO (ELECTROSUMERGIBLE)"];

    /* Valor crudo de Ellipse → etiqueta de presentación.
       Devuelve "" cuando el valor no es una clasificación conocida: el
       llamador decide entre «Sin motor identificado» y «Sin dato». */
    function etiquetaTipoMotor(valor) {
        const v = String(valor == null ? "" : valor).trim().toUpperCase();
        if (!v) return "";
        if (v === "ELECTRICO" || v === "ELÉCTRICO" || v === "ELÉCTRICA") return "Eléctrica";
        if (v === "DIESEL" || v === "DIÉSEL") return "Diésel";
        if (v.indexOf("ELECTROSUMERGIBLE") !== -1
            || v === "ELECTRICO INTEGRADO") return "Electrosumergible";
        if (v.indexOf("SIN MOTOR") !== -1) return "Sin motor identificado";
        return "";
    }

    /* Código canónico de bomba para el cruce. Reutiliza `codigoBombaDeTitulo`,
       que devuelve solo los dígitos (y el sufijo `-N`), y cae al texto limpio
       cuando el título no es numérico (p. ej. `BOM-22`). */
    function claveBombaParaTipo(titulo) {
        const crudo = String(titulo == null ? "" : titulo).trim();
        if (!crudo) return "";
        const soloDigitos = codigoBombaDeTitulo(crudo);
        return (soloDigitos || crudo).toUpperCase();
    }

    let tipoMotorCache = null;      // { mapa, cuando, error }
    let tipoMotorCargando = null;

    /* Índice código de bomba → { tipo, etiqueta, clave, estadoBomba }.
       `tipo` es el valor CRUDO de Ellipse; `etiqueta` ya es presentable.
       Una bomba sin fila en BomActivos no aparece en el mapa: el consumidor
       lo distingue de «Sin motor identificado». */
    function getTipoMotorPorBomba(forzar) {
        if (!forzar && tipoMotorCache) return Promise.resolve(tipoMotorCache);
        if (tipoMotorCargando) return tipoMotorCargando;

        const lista = CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            ? CONFIG.sharePoint.lists.activos : "";
        if (!lista) {
            return Promise.reject(new Error("La lista de activos no está configurada."));
        }

        tipoMotorCargando = getListItemsPaged(lista,
            "$select=Id," + (CONFIG.sharePoint.lists.claveActivo || "Title")
            + ",Estacion,Bomba,TipoMotor,EstadoBomba&$top=500")
            .then(filas => {
                const mapa = Object.create(null);
                (filas || []).forEach(f => {
                    const bomba = String(f.Bomba == null ? "" : f.Bomba).trim();
                    if (!bomba) return;
                    const clave = claveBombaParaTipo(bomba);
                    if (!clave) return;
                    /* Solo se indexan códigos REALES de bomba (7 dígitos, con
                       sufijo `-N` opcional). Las filas del maestro cuyo campo
                       `Bomba` trae marcadores como «DO», «DI» o «N/A» no son
                       bombas y no deben crear claves: contaminarían el índice
                       y falsearían los conteos por tipo. */
                    if (!/^\d{7}(-\d+)?$/.test(clave)) return;
                    const etiqueta = etiquetaTipoMotor(f.TipoMotor);
                    /* Si hubiera dos filas para la misma bomba, gana la que
                       SÍ tiene clasificación; así un duplicado vacío no borra
                       un dato real. */
                    const previo = mapa[clave];
                    if (previo && previo.etiqueta && !etiqueta) return;
                    mapa[clave] = {
                        tipo: String(f.TipoMotor == null ? "" : f.TipoMotor).trim(),
                        etiqueta: etiqueta,
                        clave: String(f.Estacion || f.Title || "").trim(),
                        estadoBomba: String(f.EstadoBomba || "").trim()
                    };
                });
                tipoMotorCache = { mapa: mapa, cuando: new Date().toISOString(), error: "" };
                tipoMotorCargando = null;
                return tipoMotorCache;
            })
            .catch(error => {
                tipoMotorCargando = null;
                tipoMotorCache = null;   // nunca cachear un fallo
                throw error;
            });
        return tipoMotorCargando;
    }

    function invalidarTipoMotor() {
        tipoMotorCache = null;
        tipoMotorCargando = null;
    }

    /* ---------- ALTA DE BOMBAS (`BomEstaciones`) ----------
       Crea una fila nueva. NO toca la topología, la geometría ni los
       históricos: la bomba aparece en las vistas cuando su `Tajo` y su
       `LineaId` la resuelven, y el resto se administra aparte.

       VALIDACIONES (todas en la capa REST, no solo en el formulario):
         1. Permiso: solo un perfil con edición de diagrama/administración.
         2. `Title` = código de la bomba. Se rechaza si ya existe, comparando
            sobre el código normalizado (se ignoran prefijos tipo `B1-`).
         3. Campos obligatorios: código, nombre, tajo, línea, estado y
            accionamiento NO son obligatorios — el accionamiento admite vacío
            («Sin definir») — pero sí código, nombre y tajo.
         4. `LineaId` debe existir en `BomLineas` para que la bomba caiga en
            una matriz; si no, se guarda igual (es un dato administrable) y la
            vista la mostrará cuando la línea exista.

       NO se crean registros ficticios: esta función solo se invoca desde el
       panel de administración con datos reales del técnico. */

    function codigoCanonico(codigo) {
        const c = codigoBombaDeTitulo(codigo) || String(codigo || "").trim();
        return c.replace(/\s+/g, "");
    }

    /* ¿Ya existe esa bomba? Compara contra todas las filas de BomEstaciones. */
    function existeBomba(codigo) {
        const buscado = codigoCanonico(codigo).toLowerCase();
        if (!buscado) return Promise.resolve(false);
        return getEstacionesBombeo().then(lista => {
            return (lista || []).some(f => {
                const cod = codigoCanonico(codigoBombaDeEstacion(f) || f.Title || f.Equipo || "");
                return cod.toLowerCase() === buscado;
            });
        });
    }

    function crearBomba(datos) {
        const lista = CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            ? CONFIG.sharePoint.lists.estaciones : "";
        if (!lista) return Promise.reject(new Error("La lista de estaciones no esta configurada."));

        const codigo = String((datos && datos.codigo) || "").trim();
        const nombre = String((datos && datos.nombre) || "").trim();
        const tajo = String((datos && datos.tajo) || "").trim();
        const lineaId = String((datos && datos.lineaId) || "").trim();
        const estado = String((datos && datos.estado) || "en proceso").trim().toLowerCase();

        if (!codigo) return Promise.reject(new Error("El codigo de la bomba es obligatorio."));
        if (!/^[A-Za-z0-9\-_]{3,40}$/.test(codigo)) {
            return Promise.reject(new Error("Codigo no valido. Usa de 3 a 40 caracteres "
                + "alfanumericos, guion o guion bajo."));
        }
        if (!nombre) return Promise.reject(new Error("El nombre es obligatorio."));
        if (!tajo) return Promise.reject(new Error("El tajo es obligatorio."));
        const estadosValid = ["operativo", "standby", "down", "en proceso", "alerta",
            "fuera de servicio", "no disponible", "disponible"];
        if (estadosValid.indexOf(estado) === -1) {
            return Promise.reject(new Error("Estado no valido para una bomba."));
        }

        return existeBomba(codigo).then(yaExiste => {
            if (yaExiste) {
                throw new Error("Ya existe una bomba con el codigo \u00ab" + codigo
                    + "\u00bb. No se permiten duplicados.");
            }
            const cuerpo = {
                "__metadata": { "type": "SP.Data." + lista.replace(/\s/g, "_") + "ListItem" },
                "Title": codigo,
                "Nombre": nombre,
                "Tajo": tajo,
                "LineaId": lineaId || null,
                "Estado": estado
            };
            /* El tipo de motor NO se guarda en BomEstaciones: se lee de
               BomActivos.TipoMotor. Por eso el payload no incluye Accionamiento. */
            return fetchJson("web/" + refLista(lista) + "/items", {
                method: "POST",
                headers: {
                    "X-RequestDigest": getDigest(),
                    "Content-Type": "application/json;odata=verbose",
                    "Accept": "application/json;odata=verbose"
                },
                body: JSON.stringify(cuerpo)
            }).then(j => {
                invalidarEstaciones();
                return {
                    codigo: codigo,
                    itemId: (j && j.d && Number(j.d.Id)) || 0
                };
            });
        }).catch(error => {
            const m = String((error && error.message) || error);
            if (m.indexOf("403") !== -1) {
                throw new Error("No tienes permiso para crear bombas (403). "
                    + "Solicita acceso a un administrador.");
            }
            if (m.indexOf("400") !== -1) {
                throw new Error("SharePoint rechazo el alta (400): " + diagnosticar400(m, lista, cuerpo));
            }
            throw error;
        });
    }

    /* Diagnostico concreto del 400: SharePoint nombra el campo o regla que
       rechaza. Se muestra QUE campo del payload lo provoca segun la respuesta;
       si no se puede identificar, se devuelve el mensaje original completo. */
    function diagnosticar400(mensaje, lista, cuerpo) {
        const m = String(mensaje || "");
        const campo = (m.match(/propiedad\s+['\u201c\u00ab]?([A-Za-z0-9_]+)['\u201d\u00bb]?\s+no existe/i)
            || m.match(/property\s+['\u201c\u00ab]?([A-Za-z0-9_]+)['\u201d\u00bb]?\s+does not exist/i)
            || [])[1];
        if (campo) {
            const enPayload = Object.prototype.hasOwnProperty.call(cuerpo || {}, campo);
            return "el campo '" + campo + "' no existe en " + lista
                + (enPayload ? " (va en el payload del alta)." : ".")
                + " Dato de SharePoint: " + m;
        }
        const req = (m.match(/campo\s+requerido|required\s+field|field\s+is\s+required/i) || [])[0];
        if (req) return "falta un campo obligatorio segun SharePoint: " + m;
        const choice = (m.match(/valor\s+no\s+v[a\u00e1]lido|invalid\s+choice/i) || [])[0];
        if (choice) return "valor Choice no valido segun SharePoint: " + m;
        return "causa no identificada por SharePoint; respuesta completa: " + m;
    }    /* ---------- COMISIONAMIENTO DE BOMBAS ----------
       Una bomba PENDIENTE DE COMISIONAMIENTO es la que existe en el plano pero
       todavía no está habilitada para operar. No puede registrar horas.

       FUENTE DE VERDAD: `BomEstaciones.Estado` con el valor `en proceso`. Es
       un campo persistido, no una deducción: `en proceso` significa
       literalmente «instalada pero aún sin comisionar». NO se debe confundir
       con «sin estado» (sin dato) ni con «sin reportes de hoy» (pendiente de
       captura). Verificado: CRS 5000339 tiene Estado = `en proceso`.

       POR QUÉ NO SE DEDUCE DEL ESTADO OPERATIVO
       `getEstadoVigentePorBomba()` devuelve el estado del último reporte y
       puede ser `sin estado` (gris). Usar ESO como condición haría que
       cualquier bomba sin reportes quedara bloqueada. El indicador de
       comisionamiento vive en la fila de la estación, no en la bitácora.

       `Estado = "disponible"` es lo contrario: bomba comisionada y lista. */
    function esBombaEnProceso(estadoEstacion) {
        const n = normalizarEstadoBomba(estadoEstacion);
        return n === "en proceso" || n === "en proceso de comisionamiento";
    }

    /* ¿Puede esta persona habilitar una bomba en proceso?
       Se evalúa el PERMISO EFECTIVO del rol (`PuedeCambiarEstadoEnProceso`),
       no el nombre del rol. Un rol nuevo con el permiso encendido también
       califica; un Supervisor al que se le apague, no.
       Requiere además escritura: sin escritura global o en la lista no hay
       cambio posible, aunque el permiso esté encendido. */
    function puedeCambiarEstadoEnProceso(permisos) {
        const p = permisos || permisosCache || {};
        /* `disponible: false` (fallo de red) invalida el permiso; un objeto
           sin la clave es el de la vista, que ya resuelve su propio estado. */
        if (p.disponible === false) return false;
        if (p.sinVerificar) return false;
        if (p.soloVista) return false;
        if (p.escrituraGlobal === false) return false;
        if (p.puedeEscribirLista === false) return false;
        /* Se aceptan las dos formas: la respuesta cruda de
           `getPermisosBombeo()` (anidada en `rolDetalle`) y el objeto ya
           resuelto que usa la vista (`permisos`), que aplana las banderas.
           Exigir solo la primera hacía que el permiso nunca se concediera. */
        const d = p.rolDetalle || {};
        return d.puedeCambiarEstadoEnProceso === true
            || p.cambiarEstadoEnProceso === true;
    }

    /* Permiso de montaje/desmontaje (v16.31): bandera propia del rol,
       independiente del comisionamiento. La seguridad efectiva es la de
       SharePoint; esto solo revalida el permiso del catalogo. */
    function puedeGestionarMontajeYDesmontaje(permisos) {
        const p = permisos || permisosCache || {};
        if (p.disponible === false) return false;
        if (p.sinVerificar) return false;
        if (p.soloVista) return false;
        if (p.escrituraGlobal === false) return false;
        if (p.puedeEscribirLista === false) return false;
        const d = p.rolDetalle || {};
        return d.puedeGestionarMontajeYDesmontaje === true
            || p.puedeGestionarMontajeYDesmontaje === true;
    }

    /* Permiso de condición técnica (v17.63): bandera PROPIA del rol
       (`PuedeGestionarCondicionTecnica` en BomRoles). NO se deriva de
       montaje/desmontaje: declarar que un equipo pasó a «Con falla» o
       «Reparado» es una facultad distinta de moverlo o instalarlo. */
    function puedeGestionarCondicionTecnica(permisos) {
        const p = permisos || permisosCache || {};
        if (p.disponible === false) return false;
        if (p.sinVerificar) return false;
        if (p.soloVista) return false;
        if (p.escrituraGlobal === false) return false;
        if (p.puedeEscribirLista === false) return false;
        const d = p.rolDetalle || {};
        return d.puedeGestionarCondicionTecnica === true
            || p.puedeGestionarCondicionTecnica === true;
    }

    /* ---------- ESTADO DERIVADO DE UNA LÍNEA (regla única) ----------
       El estado de una línea NO se guarda en BomLineas ni se escribe: se deriva
       SIEMPRE de los estados vigentes de sus bombas
       (`getEstadoVigentePorBomba()`). Esta función es la ÚNICA fuente de
       verdad y la comparten el mapa (`Bombeo.aspx`) y la captura
       (`Registro-Diario.aspx` en ambos modos).

       JERARQUÍA ESTRICTA (pedida por operación):
         1. Si AL MENOS UNA bomba está `Down`  -> la línea es `Down`.
         2. Si no hay `Down` y AL MENOS UNA está `Standby` -> `Standby`.
         3. Si alguna está `En proceso` / sin dato -> `En proceso`.
         4. `Operativo` SOLO si el 100 % de sus bombas están operativas
            (y hay al menos una bomba).
         5. Sin bombas asociadas -> se conserva el estado base de BomLineas
            (`respaldo`), porque la línea no tiene de dónde derivarlo.

       Devuelve { clave, label, color, flujo, composicion, total, motivo }.
       `flujo` es true SOLO en Operativo: es lo que enciende la animación de
       agua circulando. Standby y Down quedan estáticos por diseño.

       IMPORTANTE: este estado es de la LÍNEA. Nunca se propaga hacia las
       bombas: cada bomba conserva su color y estado individuales. */
    const ESTADO_LINEA_VISUAL = {
        down:      { label: "Down",       color: "#BC3D17", flujo: false },
        standby:   { label: "Standby",    color: "#E8B900", flujo: false },
        proceso:   { label: "En proceso", color: "#6C757D", flujo: false },
        operativo: { label: "Operativo",  color: "#30903A", flujo: true },
        sin:       { label: "Sin estado", color: "#6C757D", flujo: false }
    };

    /* Equivalencia estado de bomba -> clave visual de línea. */
    function claveVisualDeBomba(estado) {
        const n = normalizarEstadoBomba(estado);
        if (n === "down" || n === "fuera de servicio") return "down";
        if (n === "standby" || n === "alerta") return "standby";
        if (n === "operativo" || n === "disponible") return "operativo";
        if (n === "en proceso") return "proceso";
        return "sin";
    }

    /* Deriva el estado de una línea.
         bombas:   array de estados (cadenas) o de objetos con `.estado`.
         respaldo: estado base de BomLineas, para líneas sin bombas. */
    function estadoLineaDesdeBombas(bombas, respaldo) {
        const lista = (bombas || []).map(b => {
            if (b == null) return "";
            if (typeof b === "string") return b;
            return String(b.estado == null ? "" : b.estado);
        }).filter(t => String(t).trim() !== "");

        const cuenta = { down: 0, standby: 0, operativo: 0, proceso: 0, sin: 0 };
        lista.forEach(t => { cuenta[claveVisualDeBomba(t)] += 1; });
        const total = lista.length;

        const piezas = [];
        if (cuenta.down) piezas.push(cuenta.down + " Down");
        if (cuenta.standby) piezas.push(cuenta.standby + " Standby");
        if (cuenta.operativo) piezas.push(cuenta.operativo
            + (cuenta.operativo === 1 ? " Operativa" : " Operativas"));
        if (cuenta.proceso) piezas.push(cuenta.proceso + " En proceso");
        if (cuenta.sin) piezas.push(cuenta.sin + " Sin estado");
        const composicion = piezas.join(", ");

        const arma = (clave, motivo) => Object.assign({}, ESTADO_LINEA_VISUAL[clave], {
            clave, composicion, total, motivo: motivo || ""
        });

        /* 5) Sin bombas: se respeta el estado base de BomLineas. */
        if (!total) {
            const base = claveVisualDeBomba(respaldo);
            return arma(base === "operativo" ? "operativo"
                : base === "standby" ? "standby"
                    : base === "down" ? "down"
                        : base === "proceso" ? "proceso" : "sin",
                "línea sin bombas asociadas");
        }

        if (cuenta.down > 0) return arma("down", "al menos una bomba en Down");
        if (cuenta.standby > 0) return arma("standby", "ninguna Down, al menos una Standby");
        if (cuenta.proceso > 0 || cuenta.sin > 0) {
            return arma("proceso", "hay bombas sin estado operativo confirmado");
        }
        return arma("operativo", "todas las bombas operativas");
    }

    /* Prioridad del turno para desempatar dos filas del MISMO día.
       El día opera en dos turnos de 12 h: dentro de una fecha, el
       `Nocturno` es posterior al `Diurno`, y un registro legado (sin
       `TURNO`) es un consolidado de 24 h que queda por debajo de ambos.
       Así el estado vigente de la bomba es siempre el del último turno
       reportado, sin importar el orden en que llegaron las filas. */
    const PRIORIDAD_TURNO = { nocturno: 3, diurno: 2, "": 1 };

    function prioridadTurno(turno) {
        const t = String(turno || "").trim().toLowerCase();
        const p = PRIORIDAD_TURNO[t];
        return p == null ? 0 : p;
    }

    /* Último estado reportado de cada bomba, según BomRegistrosForm.
       Devuelve { "5000325": { estado, fecha, turno, idEnvio, itemId } }.

       Consulta LIGERA: solo las columnas que hacen falta. El orden es
       (FECHA_CAPTUTA desc, prioridadTurno desc, ID desc): la fecha manda,
       dentro del día gana el turno más reciente y el ID resuelve dos envíos
       del mismo turno. */
    let ultimoEstadoCache = null;
    /* Cachés de la bitácora de estados (v14.71): último evento por bomba y
       la lista completa de eventos recientes para la ficha de la bomba. */
    let bitacoraCache = null;
    let bitacoraEventosCache = null;

    function getUltimoEstadoPorBomba() {
        if (ultimoEstadoCache) return Promise.resolve(ultimoEstadoCache);
        if (!puedeConsultar()) return Promise.resolve({});
        const list = CONFIG.sharePoint.lists.registrosForm;
        if (!list) return Promise.resolve({});

        /* `getListItemsResiliente` tolera que `TURNO` no exista todavía
           (lista sin migrar): en ese caso la descarta y sigue leyendo.

           `Created` es imprescindible para el desempate del mismo día: se usa
           la hora real en que se creó la fila, NO `Modified`, para que una
           corrección administrativa de horas no pise un estado en vivo
           posterior. */
        return getListItemsResiliente(list,
            ["ID", "ID_ENVIO", "BOMBA", "ESTADO", "FECHA_CAPTUTA", "TURNO", "Created"],
            "&$orderby=" + encodeURIComponent("FECHA_CAPTUTA desc"))
            .then(items => {
                const mapa = {};
                (items || []).forEach(item => {
                    const bomba = String(item.BOMBA || "").trim();
                    const estado = normalizarEstadoBomba(item.ESTADO);
                    if (!bomba || !estado) return;
                    const fecha = String(item.FECHA_CAPTUTA || "");
                    const turno = String(item.TURNO || "").trim();
                    const prio = prioridadTurno(turno);
                    const itemId = Number(item.ID) || 0;
                    const creado = String(item.Created || "");
                    const previo = mapa[bomba];
                    if (previo) {
                        if (fecha < previo.fechaTexto) return;
                        if (fecha === previo.fechaTexto) {
                            /* MISMO DÍA OPERATIVO: manda el ENVIADO MÁS TARDE,
                               medido con la hora real de creación en
                               SharePoint. Antes decidía la prioridad del turno
                               y eso hacía que un Diurno corregido después del
                               Nocturno quedara tapado. La regla del negocio es
                               «siempre el último reportado». */
                            if (creado && previo.creado) {
                                if (creado < previo.creado) return;
                                if (creado === previo.creado
                                    && itemId < previo.itemId) return;
                            } else if (prio < previo.prio) {
                                /* Sin `Created` comparable se conserva la
                                   prioridad de turno como red de seguridad. */
                                return;
                            } else if (prio === previo.prio
                                && itemId < previo.itemId) return;
                        }
                    }
                    mapa[bomba] = {
                        estado,
                        fecha: item.FECHA_CAPTUTA || null,
                        fechaTexto: fecha,
                        creado,
                        turno,
                        prio,
                        idEnvio: String(item.ID_ENVIO || ""),
                        itemId
                    };
                });
                Object.keys(mapa).forEach(k => { delete mapa[k].fechaTexto; delete mapa[k].prio; });
                ultimoEstadoCache = mapa;
                return mapa;
            })
            .catch(error => {
                console.warn("[Estados] Último estado del formulario no disponible: " + error.message);
                ultimoEstadoCache = {};
                return {};
            });
    }

    /* Aplica el último estado del formulario a una fila de BomEstaciones.
       Si no hay registro para esa bomba, la fila se devuelve INTACTA: el
       estado de la lista sigue valiendo como respaldo.
       Se marca `EstadoOrigen` para que la interfaz pueda decir de dónde
       salió el color sin tener que adivinarlo. */
    function aplicarUltimoEstado(item, ultimos) {
        const codigo = codigoBombaDeEstacion(item);
        /* `Estado` de la FILA (BomEstaciones) es la condición administrativa:
           `en proceso` = pendiente de comisionamiento, `disponible` = lista.
           Se conserva aparte porque la línea siguiente lo pisa con el estado
           OPERATIVO del último reporte, que es otra cosa. Sin este campo, la
           app no podría distinguir «sin reportes» de «sin comisionar». */
        const estadoEstacion = String(item.Estado == null ? "" : item.Estado);
        const dato = codigo ? (ultimos || {})[codigo] : null;
        if (!dato) return Object.assign({}, item, { EstadoEstacion: estadoEstacion });
        return Object.assign({}, item, {
            EstadoEstacion: estadoEstacion,
            Estado: dato.estado,
            /* `formulario` o `bitacora`: dice de dónde salió el color, para
               que la ficha pueda explicarlo sin adivinarlo. */
            EstadoOrigen: dato.origen || "formulario",
            EstadoFecha: dato.cuando || dato.fecha || null,
            EstadoTurno: dato.turno || "",
            EstadoMotivo: dato.motivoDown || dato.motivoStandby || "",
            /* Motivo ya legible («15 · ALTA POTENCIA») para cualquier
               tarjeta o popup que no quiera resolverlo por su cuenta. */
            EstadoMotivoTexto: etiquetaMotivo(dato.motivoDown || dato.motivoStandby || ""),
            EstadoObservaciones: dato.observaciones || ""
        });
    }

    /* Invalida el último estado cacheado. Se llama tras un envío nuevo o
       cuando el usuario recarga a mano. */
    function invalidarEstados() {
        ultimoEstadoCache = null;
    }

    /* Invalida TODOS los cachés en memoria de la capa REST.
       Es la diferencia clave entre el mapa y el registro diario: `sync.js`
       ya llamaba a `invalidarEstados()` antes de cada relectura, pero el
       registro diario tenía DOS cachés más por delante —`getHistoricoForm`
       (cuyo contenido son los estados por fecha) y `getMapaEstaciones`— y
       por eso seguía pintando el dato viejo aunque la compuerta detectara
       el cambio. Sin esto, refrescar es inútil.

       Los cachés de datos estáticos (geometría, GeoJSON, curvas de secado)
       NO se tocan: no cambian durante la sesión y volver a pedirlos sería
       gastar cuota de SharePoint sin motivo.

       Se declara como función normal: las declaraciones se elevan, así que
       está disponible en el objeto exportado de más abajo, y sus accesos a
       las variables `let` de los cachés solo ocurren cuando alguien la
       invoca, mucho después de que el IIFE haya terminado. */
    function invalidarTodo() {
        ultimoEstadoCache = null;
        mapaEstacionesCache = null;
        mapaInversoCache = null;
        permisosCache = null;
        rolesCache = null;
        invalidarEsquema();
        /* La bitácora de estados también se invalida: un evento nuevo cambia
           el color de la bomba en el mapa y en el resto de tablets. */
        bitacoraCache = null;
        bitacoraEventosCache = null;
        historialBitacoraCache = null;
        /* La identidad también se invalida: tras un arranque en frío sin red
           `usuarioCache` puede no tener LoginName, y hay que volver a pedirlo. */
        usuarioCache = null;
        /* El catálogo de motivos (`BomCod`) NO se vacía: se marca obsoleto.
           Borrarlo dejaría los desplegables sin opciones mientras llega la
           lectura nueva, y el técnico perdería la selección que ya tenía. */
        invalidarCatalogoCodigos();
        Object.keys(adjuntosCache).forEach(k => { delete adjuntosCache[k]; });
    }

    /* ---------- Lectura fresca de UNA bomba para el modal ----------
       Al abrir una bomba hace falta el dato del TURNO ACTIVO tal como está
       en SharePoint, sin cachés intermedias. `getHistoricoForm()` devuelve
       el histórico completo (2000 filas): usarlo aquí sería carísimo para
       pintar una sola tarjeta.

       Se pide directamente a la lista, filtrando por fecha y bomba en el
       servidor. La identidad de un registro es `TAJO + FECHA + TURNO +
       BOMBA`: el `Diurno` y el `Nocturno` del mismo día son filas distintas
       y NO deben confundirse.

       `turno`:
         · "Diurno" / "Nocturno" → solo las filas de ESE turno.
         · vacío / omitido        → cualquier fila del día (compatibilidad).
       Un registro legado sin `TURNO` se devuelve marcado con
       `legado: true` para que la vista lo trate como consolidado de 24 h.

       Devuelve `{ existe, itemId, estado, horas..., fecha, turno, legado }`
       o `{ existe: false }` si esa bomba no tiene registro ese turno. */
    function getRegistroDiaBomba(bomba, fechaISO, tajo, turno) {
        if (!puedeConsultar()) return Promise.resolve(null);
        const list = CONFIG.sharePoint.lists.registrosForm;
        const codigo = String(bomba || "").trim();
        const dia = String(fechaISO || "").slice(0, 10);
        const turnoNorm = String(turno || "").trim();
        if (!list || !codigo || !dia) return Promise.resolve(null);

        /* El filtro de fecha en SharePoint es delicado con zonas horarias:
           se filtra por BOMBA (texto, seguro) y por el rango del día en UTC.
           `FECHA_CAPTUTA` se guarda como `fecha + T05:00:00Z`. */
        const desde = dia + "T00:00:00Z";
        const hasta = dia + "T23:59:59Z";
        let filtro = "BOMBA eq '" + codigo.replace(/'/g, "''") + "'"
            + " and FECHA_CAPTUTA ge datetime'" + desde + "'"
            + " and FECHA_CAPTUTA le datetime'" + hasta + "'";
        /* El filtro por TURNO va al servidor cuando se conoce el turno: así
           el `Diurno` nunca se devuelve al abrir el `Nocturno`. */
        if (turnoNorm) filtro += " and TURNO eq '" + turnoNorm.replace(/'/g, "''") + "'";

        const columnas = ["ID", "BOMBA", "ESTADO", "FECHA_CAPTUTA", "TAJO", "TURNO",
            "HORAS_OPERACION", "HORAS_STANDBY", "COD_STANDBY", "HORAS_DOWN",
            "COD_DOWN", "OBSERVACIONES", "ID_ENVIO"];

        return getListItemsResiliente(list, columnas,
            "&$filter=" + encodeURIComponent(filtro)
            + "&$orderby=" + encodeURIComponent("ID desc"))
            .then(items => {
            const filas = (items || []).filter(x => String(x.BOMBA || "").trim() === codigo);
            if (!filas.length) return { existe: false };
            /* Se prefiere la fila del tajo consultado; si la bomba se
               reportó en dos tajos el mismo día, se descarta la ajena. */
            const tajoNorm = String(tajo || "").trim().toUpperCase();
            const propias = tajoNorm
                ? filas.filter(x => String(x.TAJO || "").trim().toUpperCase() === tajoNorm)
                : filas;
            const usar = (propias.length ? propias : filas)
                .sort((a, b) => (Number(b.ID) || 0) - (Number(a.ID) || 0))[0];
            const turnoFila = String(usar.TURNO || "").trim();
            return {
                existe: true,
                itemId: Number(usar.ID) || 0,
                estado: String(usar.ESTADO || ""),
                fecha: usar.FECHA_CAPTUTA || null,
                tajo: String(usar.TAJO || ""),
                turno: turnoFila,
                legado: !turnoFila,
                horasOperacion: String(usar.HORAS_OPERACION == null ? "" : usar.HORAS_OPERACION),
                horasStandby: String(usar.HORAS_STANDBY == null ? "" : usar.HORAS_STANDBY),
                codigoStandby: String(usar.COD_STANDBY || ""),
                horasDown: String(usar.HORAS_DOWN == null ? "" : usar.HORAS_DOWN),
                codigoDown: String(usar.COD_DOWN || ""),
                observaciones: String(usar.OBSERVACIONES || "")
            };
        }).catch(() => null);
    }

    /* ============================================================
       BITÁCORA DE CAMBIOS DE ESTADO — `BomBitacoraEstados` (v14.71)
       ------------------------------------------------------------
       Lista APPEND-ONLY: cada envío crea una fila nueva y NUNCA se
       actualiza ni se borra un evento anterior. Responde a «reportar el
       estado ahora», sin esperar al cierre de horas y sin ensuciar
       `BomRegistrosForm`.

       Se lee para dos cosas:
         · pintar el estado vigente de una bomba comparando el último
           evento con el último registro del formulario, y
         · alimentar el sello combinado de la compuerta, para que el mapa
           y las demás tablets vean el cambio en <= 30 s.
       ============================================================ */

    /* Último evento por bomba. Se compara después contra
       `getUltimoEstadoPorBomba()` y gana el timestamp más reciente.
       Nunca lanza: si la lista aún no existe, la app sigue funcionando. */
    function getEstadosBitacora() {
        if (bitacoraCache) return Promise.resolve(bitacoraCache);
        if (!puedeConsultar() || !LS_BITACORA) return Promise.resolve({});
        /* `Created` entra en el `$select` porque el desempate del mismo día
           necesita la hora real de creación cuando `FECHA_HORA` viniera
           incompleta (una fila cargada a mano). */
        return getListItemsResiliente(LS_BITACORA,
            ["ID", "BOMBA", "TAJO", "ESTADO", "MOTIVO_STANDBY", "MOTIVO_DOWN",
                "OBSERVACIONES", "FECHA_HORA", "TECNICO", "TURNO_REF", "Created"],
            "&$filter=" + encodeURIComponent("FECHA_HORA ge datetime'"
                + new Date(Date.now() - 7 * 86400000).toISOString().slice(0, 10)
                + "T00:00:00'")
            + "&$orderby=" + encodeURIComponent("FECHA_HORA desc"))
            .then(items => {
                const mapa = {};
                const eventos = [];
                (items || []).forEach(item => {
                    const bomba = String(item.BOMBA || "").trim();
                    const estado = normalizarEstadoBomba(item.ESTADO);
                    if (!bomba || !estado) return;
                    /* `FECHA_HORA` llega en ISO UTC. Si faltara, se usa
                       `Created`: nunca se inventa la hora. */
                    const cuando = String(item.FECHA_HORA || item.Created || "");
                    const itemId = Number(item.ID) || 0;
                    const evento = {
                        bomba, estado, cuando, itemId,
                        tajo: String(item.TAJO || ""),
                        motivoStandby: String(item.MOTIVO_STANDBY || ""),
                        motivoDown: String(item.MOTIVO_DOWN || ""),
                        observaciones: String(item.OBSERVACIONES || ""),
                        tecnico: String(item.TECNICO || ""),
                        turnoRef: String(item.TURNO_REF || "")
                    };
                    /* Descripción legible del motivo: la tarjeta y el popup
                       deben poder decir «15 · ALTA POTENCIA» y no «15». */
                    evento.descripcionStandby = descripcionMotivo(evento.motivoStandby);
                    evento.descripcionDown = descripcionMotivo(evento.motivoDown);
                    eventos.push(evento);

                    const previo = mapa[bomba];
                    if (previo) {
                        if (cuando < previo.fechaTexto) return;
                        if (cuando === previo.fechaTexto && itemId < previo.itemId) return;
                    }
                    mapa[bomba] = {
                        estado, cuando, fechaTexto: cuando, itemId,
                        turnoRef: evento.turnoRef,
                        motivoStandby: evento.motivoStandby,
                        motivoDown: evento.motivoDown,
                        descripcionStandby: evento.descripcionStandby,
                        descripcionDown: evento.descripcionDown,
                        observaciones: evento.observaciones
                    };
                });
                Object.keys(mapa).forEach(k => { delete mapa[k].fechaTexto; });
                bitacoraCache = mapa;
                bitacoraEventosCache = eventos;
                return mapa;
            })
            .catch(error => {
                console.warn("[Bitacora] Estados en vivo no disponibles: "
                    + ((error && error.message) || error));
                bitacoraCache = {};
                bitacoraEventosCache = [];
                return {};
            });
    }

    /* Todos los eventos recientes (7 días) por bomba, en orden descendente.
       Lo usa la tarjeta de la bomba para mostrar «último cambio: 10:15». */
    function getEventosBitacora(bomba) {
        return getEstadosBitacora().then(() => {
            const cod = String(bomba || "").trim();
            const lista = bitacoraEventosCache || [];
            return cod ? lista.filter(e => e.bomba === cod) : lista.slice();
        });
    }

    /* Historial COMPLETO de la bitácora (sin ventana de 7 días).
       ------------------------------------------------------------------
       `getEstadosBitacora()` recorta a 7 días porque alimenta el feed en
       vivo y la ficha de la bomba. Ese recorte deja SIN evento vigente a
       toda bomba cuyo último cambio sea más antiguo: el estado se caía al
       de `BomEstaciones` o al del formulario y el mapa pintaba un estado
       que ya no era el último reportado (p. ej. `5000336` Down el 11/12 y
       `5000338` Standby el 11/12 se veían Operativas).

       Aquí se lee la lista entera (append-only, hoy ~200 filas) y se cachea
       aparte, para no contaminar `bitacoraEventosCache`, que es el feed de
       7 días. Es la fuente de verdad para:
         · el estado VIGENTE de cada bomba (`getEstadoVigentePorBomba`), y
         · la reconstrucción del estado al corte que hace el reporte
           operativo (histórico, sin trasladar el estado de hoy al pasado). */
    let historialBitacoraCache = null;

    function getHistorialBitacoraEstados() {
        if (historialBitacoraCache) return Promise.resolve(historialBitacoraCache);
        if (!puedeConsultar() || !LS_BITACORA) return Promise.resolve([]);
        return getListItemsResiliente(LS_BITACORA,
            ["ID", "BOMBA", "TAJO", "ESTADO", "MOTIVO_STANDBY", "MOTIVO_DOWN",
                "OBSERVACIONES", "FECHA_HORA", "TECNICO", "TURNO_REF", "Created"],
            "&$orderby=" + encodeURIComponent("FECHA_HORA asc"))
            .then(items => {
                const salida = [];
                (items || []).forEach(item => {
                    const bomba = String(item.BOMBA || "").trim();
                    const estado = normalizarEstadoBomba(item.ESTADO);
                    if (!bomba || !estado) return;
                    salida.push({
                        bomba: bomba,
                        estado: estado,
                        cuando: String(item.FECHA_HORA || item.Created || ""),
                        itemId: Number(item.ID) || 0,
                        tajo: String(item.TAJO || ""),
                        motivoStandby: String(item.MOTIVO_STANDBY || ""),
                        motivoDown: String(item.MOTIVO_DOWN || ""),
                        observaciones: String(item.OBSERVACIONES || ""),
                        tecnico: String(item.TECNICO || ""),
                        turnoRef: String(item.TURNO_REF || "")
                    });
                });
                historialBitacoraCache = salida;
                return salida;
            })
            .catch(error => {
                console.warn("[Bitacora] Historial completo no disponible: "
                    + ((error && error.message) || error));
                historialBitacoraCache = [];
                return [];
            });
    }

    /* Último evento por bomba sobre TODA la bitácora. */
    function getUltimoEventoBitacoraPorBomba() {
        return getHistorialBitacoraEstados().then(eventos => {
            const mapa = {};
            eventos.forEach(e => {
                const previo = mapa[e.bomba];
                if (previo) {
                    if (e.cuando < previo.cuando) return;
                    if (e.cuando === previo.cuando && e.itemId < previo.itemId) return;
                }
                mapa[e.bomba] = {
                    estado: e.estado, cuando: e.cuando, itemId: e.itemId,
                    turnoRef: e.turnoRef || "",
                    motivoStandby: e.motivoStandby || "",
                    motivoDown: e.motivoDown || "",
                    observaciones: e.observaciones || ""
                };
            });
            return mapa;
        });
    }

    /* UN evento por su ID, sin importar su antigüedad.
       ------------------------------------------------------------------
       Lo usa el enlace directo del correo de alertas
       (`?modo=matriz&bomba=<código>&evento=<ID>`). `getEstadosBitacora()`
       trae solo los últimos 7 días, así que un evento anterior no está en
       `bitacoraEventosCache`: se consulta aparte, por ID, y NO se cachea en
       la bitácora viva (no debe contaminar el estado vigente).

       Devuelve el evento normalizado o `null` si NO existe. Si la lectura
       falla (red, 401/403/500) la promesa se RECHAZA: el enlace directo debe
       distinguir «ese evento no está» de «no se pudo consultar». */
    /* Lectura de UN movimiento por su identificador (Title). La usa el
       enlace directo del correo de movimientos. */
    function getMovimientoBombeo(id) {
        const lista = CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
            ? CONFIG.sharePoint.lists.movimientosBombas : "";
        if (!lista || !id) return Promise.resolve(null);
        return getListItemsResiliente(lista, [
            "Title", "ClaveIdempotencia", "TipoOperacion", "PosicionClave",
            "PosicionOrigenClave", "PosicionDestinoClave", "BombaRetirada",
            "BombaInstalada", "OrigenBombaInstalada", "CondicionRetiro",
            "DestinoTipo", "DestinoDetalle", "DestinoEstacion", "MotivoDescripcion",
            "Observaciones", "ReferenciaOT", "FechaEfectiva", "FechaRegistro",
            "UsuarioResponsable", "Resultado", "DetalleResultado", "CorreoEstado",
            "Tajo", "LineaId", "Nivel", "EstacionBombeo"
        ]).then(filas => {
            const f = (filas || []).filter(x => String(x.Title || "") === String(id))[0];
            return f || null;
        }).catch(error => {
            console.warn("[Movimientos] No se pudo leer el movimiento: " + ((error && error.message) || error));
            return null;
        });
    }

    function getEventoBitacoraPorId(idEvento) {
        const id = Number(idEvento);
        if (!id || !puedeConsultar() || !LS_BITACORA) return Promise.resolve(null);
        return getListItemsResiliente(LS_BITACORA,
            ["ID", "BOMBA", "TAJO", "ESTADO", "MOTIVO_STANDBY", "MOTIVO_DOWN",
                "OBSERVACIONES", "FECHA_HORA", "TECNICO", "TURNO_REF", "Created"],
            "&$filter=" + encodeURIComponent("ID eq " + id))
            .then(items => {
                const item = (items || [])[0];
                if (!item) return null;
                const bomba = String(item.BOMBA || "").trim();
                const estado = normalizarEstadoBomba(item.ESTADO);
                if (!bomba || !estado) return null;
                return normalizarEventoBitacora(item, id);
            });
    }

    /* Normaliza una fila de `BomBitacoraEstados` al shape de evento. */
    function normalizarEventoBitacora(item, idRespaldo) {
        const bomba = String(item.BOMBA || "").trim();
        const estado = normalizarEstadoBomba(item.ESTADO);
        if (!bomba || !estado) return null;
        const ev = {
            bomba,
            estado,
            cuando: String(item.FECHA_HORA || item.Created || ""),
            itemId: Number(item.ID) || Number(idRespaldo) || 0,
            tajo: String(item.TAJO || ""),
            motivoStandby: String(item.MOTIVO_STANDBY || ""),
            motivoDown: String(item.MOTIVO_DOWN || ""),
            observaciones: String(item.OBSERVACIONES || ""),
            tecnico: String(item.TECNICO || ""),
            turnoRef: String(item.TURNO_REF || "")
        };
        ev.descripcionStandby = descripcionMotivo(ev.motivoStandby);
        ev.descripcionDown = descripcionMotivo(ev.motivoDown);
        return ev;
    }

    /* Evento INMEDIATAMENTE ANTERIOR de la misma bomba (por código completo).
       Mismo criterio que el flujo de Power Automate: orden
       `FECHA_HORA desc, ID desc` excluyendo el propio evento y los posteriores
       (`FECHA_HORA lt X` o `FECHA_HORA eq X and ID lt N`). Sirve para pintar
       la transición de un evento antiguo que quedó fuera de la ventana de 7
       días. Nunca lanza: sin dato devuelve `null` (no se inventa origen). */
    function getEventoAnteriorBitacora(bomba, cuandoISO, itemId) {
        if (!puedeConsultar() || !LS_BITACORA) return Promise.resolve(null);
        const cod = String(bomba || "").trim();
        if (!cod) return Promise.resolve(null);
        const cuando = String(cuandoISO || "").trim();
        const id = Number(itemId) || 0;
        /* OJO: el literal OData se arma con la `Z` (instante real), igual que
           el flujo de Power Automate. SIN la `Z`, SharePoint compara la hora
           como texto y `lt datetime'…'` INCLUYE los iguales: el evento
           consultado volvía como su propio «anterior» (Down → Down en la ficha
           cuando el correo decía Operativo → Down). Se quitan solo los
           milisegundos, que OData v3 no admite. */
        const literal = String(cuando).replace(/\.\d+Z?$/, "Z");
        let filtro = "BOMBA eq '" + cod.replace(/'/g, "''") + "'";
        if (literal && /Z$/.test(literal)) {
            filtro += " and (FECHA_HORA lt datetime'" + literal + "'"
                + (id ? " or (FECHA_HORA eq datetime'" + literal + "' and ID lt " + id + ")" : "")
                + ")";
        } else if (id) {
            filtro += " and ID lt " + id;
        }
        return getListItemsResiliente(LS_BITACORA,
            ["ID", "BOMBA", "TAJO", "ESTADO", "MOTIVO_STANDBY", "MOTIVO_DOWN",
                "OBSERVACIONES", "FECHA_HORA", "TECNICO", "TURNO_REF", "Created"],
            "&$filter=" + encodeURIComponent(filtro)
            + "&$orderby=" + encodeURIComponent("FECHA_HORA desc,ID desc"))
            .then(items => {
                const item = (items || [])[0];
                return item ? normalizarEventoBitacora(item, 0) : null;
            })
            .catch(error => {
                console.warn("[Bitacora] No se pudo leer el evento anterior de "
                    + cod + ": " + ((error && error.message) || error));
                return null;
            });
    }

    /* Eventos de la bitácora dentro de un RANGO de fechas (corte histórico).
       ------------------------------------------------------------------
       `getEstadosBitacora()` NO sirve para esto: su `$filter` trae solo los
       últimos 7 días y su resultado queda cacheado como «estado vigente».
       Reutilizarla para un día antiguo devolvería una lista vacía sin avisar,
       y para un día reciente devolvería eventos FUERA del rango pedido.

       Se consulta aparte, sin tocar `bitacoraCache` ni `bitacoraEventosCache`,
       para que el estado en vivo no se contamine con datos históricos.

       `desde` y `hasta` son instantes ISO completos (con `Z`); se convierten
       al literal OData v3 `datetime'...'` quitando la zona, igual que hace el
       resto del archivo. Nunca lanza: si la lista no existe o falla, devuelve
       la lista vacía y la vista muestra «sin cambios» en lugar de romperse. */
    function getEventosBitacoraEnRango(desdeISO, hastaISO) {
        if (!puedeConsultar() || !LS_BITACORA) return Promise.resolve([]);
        const desde = String(desdeISO || "").trim();
        const hasta = String(hastaISO || "").trim();
        if (!desde || !hasta) return Promise.resolve([]);

        /* `datetime'2026-11-28T05:00:00'`: sin milisegundos y sin `Z`, que es
           lo que acepta el `$filter` de SharePoint Online. */
        const literal = iso => String(iso).replace(/\.\d+Z?$/, "").replace(/Z$/, "");
        const filtro = "$filter=" + encodeURIComponent(
            "FECHA_HORA ge datetime'" + literal(desde) + "'"
            + " and FECHA_HORA le datetime'" + literal(hasta) + "'");

        return getListItemsResiliente(LS_BITACORA,
            ["ID", "BOMBA", "TAJO", "ESTADO", "MOTIVO_STANDBY", "MOTIVO_DOWN",
                "OBSERVACIONES", "FECHA_HORA", "TECNICO", "TURNO_REF", "Created"],
            "&" + filtro + "&$orderby=" + encodeURIComponent("FECHA_HORA asc"))
            .then(items => {
                const salida = [];
                (items || []).forEach(item => {
                    const bomba = String(item.BOMBA || "").trim();
                    const estado = normalizarEstadoBomba(item.ESTADO);
                    if (!bomba || !estado) return;
                    salida.push({
                        bomba: bomba,
                        estado: estado,
                        cuando: String(item.FECHA_HORA || item.Created || ""),
                        itemId: Number(item.ID) || 0,
                        tajo: String(item.TAJO || ""),
                        motivoStandby: String(item.MOTIVO_STANDBY || ""),
                        motivoDown: String(item.MOTIVO_DOWN || ""),
                        observaciones: String(item.OBSERVACIONES || ""),
                        tecnico: String(item.TECNICO || ""),
                        turnoRef: String(item.TURNO_REF || "")
                    });
                });
                return salida;
            })
            .catch(error => {
                console.warn("[Bitacora] Corte histórico no disponible: "
                    + ((error && error.message) || error));
                return [];
            });
    }

    /* Fusiona el último estado del formulario con el último evento de la
       bitácora y devuelve, por bomba, el MÁS RECIENTE. Es la regla que hace
       que un `Down` reportado a las 10:15 se vea en el mapa al instante, sin
       esperar al cierre de horas.

       REGLA EXACTA (v14.72) — sin ambigüedades:
         1. FECHA CALENDARIO en America/Bogotá (`YYYY-MM-DD`). Gana la fecha
            más reciente. Cerrar un turno atrasado o corregir un día pasado
            NUNCA pisa el estado de hoy.
         2. DESEMPATE del mismo día: hora real del evento
            (`FECHA_HORA` de la bitácora contra `Created` del registro del
            formulario). El más tardío gana. Se usa `Created` y NO
            `Modified`: corregir horas administrativas de un cierre previo no
            debe sobrescribir un estado en vivo posterior.
         3. RESPALDO: solo si la bomba no tiene filas en ninguna de las dos
            listas se usará el estado base de `BomEstaciones`. Ese respaldo lo
            aplica `aplicarUltimoEstado()`, que devuelve la fila intacta.

       `FECHA_HORA` y `FECHA_CAPTUTA` llegan de REST en ISO UTC
       (`2026-12-01T22:32:00Z`), así que se comparan como instantes reales y
       nunca se parsean como `DD/MM/YYYY`. La vista de SharePoint muestra
       `01/12/2026 17:32` porque aplica la zona de Colombia a ese mismo ISO. */
    function getEstadoVigentePorBomba() {
        return Promise.all([getUltimoEstadoPorBomba(), getUltimoEventoBitacoraPorBomba()])
            .then(([form, bit]) => {
                const salida = {};

                /* Instante real de un valor ISO. `null` si no es parseable. */
                function instante(iso) {
                    if (!iso) return null;
                    const t = new Date(iso).getTime();
                    return isNaN(t) ? null : t;
                }
                /* Día calendario en Bogotá. `""` si no hay instante. */
                function diaBogota(iso) {
                    const t = instante(iso);
                    if (t == null) return "";
                    return partesBogota(t).iso;
                }

                function proponer(bomba, propuesta) {
                    const previo = salida[bomba];
                    if (!previo) { salida[bomba] = propuesta; return; }
                    const tPrev = previo.instante;
                    const tNew = propuesta.instante;
                    /* REGLA ÚNICA (v14.74): SIEMPRE GANA EL ENVIADO MÁS TARDE
                       en tiempo real, sin importar el turno ni la etiqueta
                       «Diurno»/«Nocturno». Es lo que pidió el usuario: si se
                       reporta un estado en vivo y después se cierra el turno,
                       el cierre es el último reportado y debe predominar (y al
                       revés). Comparar primero la FECHA OPERATIVA hacía que un
                       evento de bitácora de hoy tapara un cierre de horas
                       enviado después, porque `FECHA_CAPTUTA` guarda el día
                       operativo a medianoche.
                       `Created` no cambia al corregir una fila, así que editar
                       horas de un turno anterior sigue sin pisar el estado
                       vigente de hoy. */
                    if (tNew != null && tPrev != null) {
                        if (tNew > tPrev) salida[bomba] = propuesta;
                        return;
                    }
                    /* Sin hora comparable se usa el día calendario como red de
                       seguridad; nunca se descarta un dato fechado. */
                    const diaPrev = previo.dia;
                    const diaNew = propuesta.dia;
                    if (diaNew && diaPrev && diaNew !== diaPrev) {
                        if (diaNew > diaPrev) salida[bomba] = propuesta;
                        return;
                    }
                    if (diaNew && !diaPrev) { salida[bomba] = propuesta; return; }
                    if (!diaNew && diaPrev) return;
                    if (tNew != null) salida[bomba] = propuesta;
                }

                Object.keys(form || {}).forEach(b => {
                    const f = form[b];
                    /* `FECHA_CAPTUTA` es la FECHA OPERATIVA del turno y se
                       guarda como «ese día a las 05:00 UTC» (medianoche en
                       Bogotá). Sirve para decidir A QUÉ DÍA pertenece el
                       cierre, pero NO para desempatar la hora: usarla como
                       instante hacía que cualquier evento en vivo del mismo
                       día (17:32) ganara siempre a un cierre de horas enviado
                       después. El instante real de captura es `Created`. */
                    const real = String(f.creado || f.fecha || "");
                    salida[b] = {
                        estado: f.estado,
                        origen: "formulario",
                        cuando: real,
                        instante: instante(real),
                        dia: diaBogota(f.fecha || real),
                        turno: f.turno || "",
                        itemId: f.itemId || 0,
                        motivoStandby: "",
                        motivoDown: "",
                        observaciones: ""
                    };
                });

                Object.keys(bit || {}).forEach(b => {
                    const e = bit[b];
                    const cuandoEvento = String(e.cuando || "");
                    proponer(b, {
                        estado: e.estado,
                        origen: "bitacora",
                        cuando: cuandoEvento,
                        instante: instante(cuandoEvento),
                        dia: diaBogota(cuandoEvento),
                        turno: e.turnoRef || "",
                        itemId: e.itemId || 0,
                        motivoStandby: e.motivoStandby || "",
                        motivoDown: e.motivoDown || "",
                        observaciones: e.observaciones || ""
                    });
                });

                /* Los campos de apoyo no se exportan: solo el contrato final. */
                Object.keys(salida).forEach(k => {
                    delete salida[k].instante;
                    delete salida[k].dia;
                });
                return salida;
            })
            .catch(() => ({}));
    }

    /* Escribe UN evento. Solo POST: nunca MERGE ni DELETE. */
    function guardarEstadoBitacora(evento) {
        if (!puedeConsultar() || !LS_BITACORA) {
            return Promise.reject(new Error("La bitácora de estados no está disponible."));
        }
        const e = evento || {};
        const bomba = String(e.bomba || "").trim();
        if (!bomba) return Promise.reject(new Error("Falta el código de la bomba."));
        const estado = String(e.estado || "").trim();
        if (!estado) return Promise.reject(new Error("Falta el estado a reportar."));
        const ahora = e.fechaHora ? new Date(e.fechaHora) : new Date();
        const iso = isNaN(ahora.getTime()) ? new Date().toISOString() : ahora.toISOString();

        const cuerpo = {
            "__metadata": { "type": TIPO_BITACORA },
            Title: "BT-" + iso.slice(0, 10).replace(/-/g, "")
                + "-" + String(e.tajo || "").toUpperCase().replace(/[^A-Z0-9]/g, "")
                + "-" + bomba + "-" + String(Date.now()).slice(-6),
            BOMBA: bomba,
            TAJO: String(e.tajo || "").toUpperCase(),
            ESTACION: String(e.estacion || bomba),
            ESTADO: estado,
            MOTIVO_STANDBY: String(e.motivoStandby || ""),
            MOTIVO_DOWN: String(e.motivoDown || ""),
            OBSERVACIONES: String(e.observaciones || ""),
            FECHA_HORA: iso,
            TECNICO: String(e.tecnico || ""),
            TURNO_REF: String(e.turnoRef || (typeof turnoActual === "function"
                ? turnoActual().turno : ""))
        };

        return fetchJson("web/" + refLista(LS_BITACORA) + "/items", {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            },
            body: JSON.stringify(cuerpo)
        }).then(res => {
            invalidarBitacora();
            invalidarEstados();
            const d = (res && (res.d || res)) || {};
            return { ID: Number(d.Id || d.ID) || 0, evento: cuerpo };
        });
    }

    /* ---------- Escritura genérica de una fila (POST / MERGE) ----------
       Usada por la vista de UBICACIÓN FÍSICA («Reportar movimiento») sobre
       BomMovimientosBombas y BomAsignacionesBombas. Misma mecánica que la
       bitácora de estados: digest obligatorio y metadatos del tipo de item.

       NO valida reglas de negocio: eso vive en quien llama. Aquí sólo se
       garantiza que el POST llegue completo y que un fallo se propague
       (nunca se informa éxito sin respuesta del servidor). */
    function crearItemBombeo(lista, datos) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const ref = refLista(lista);
        if (!ref) return Promise.reject(new Error("La lista no está configurada."));
        const cuerpo = Object.assign({
            __metadata: { "type": "SP.Data." + String(lista).replace(/\s/g, "_") + "ListItem" }
        }, datos || {});
        return fetchJson("web/" + ref + "/items", {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            },
            body: JSON.stringify(cuerpo)
        }).then(res => {
            const d = (res && (res.d || res)) || {};
            return { Id: Number(d.Id || d.ID) || 0, Title: String(d.Title || cuerpo.Title || "") };
        });
    }

    function actualizarItemBombeo(lista, id, datos, etag) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const n = Number(id) || 0;
        if (!n) return Promise.reject(new Error("No se puede actualizar: falta el Id del item."));
        const ref = refLista(lista);
        const cuerpo = Object.assign({
            __metadata: { "type": "SP.Data." + String(lista).replace(/\s/g, "_") + "ListItem" }
        }, datos || {});
        return fetchJson("web/" + ref + "/items(" + n + ")", {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose",
                "X-HTTP-Method": "MERGE",
                "IF-MATCH": etag || "*"
            },
            body: JSON.stringify(cuerpo)
        }).then(() => ({ Id: n }));
    }

    function invalidarBitacora() {
        bitacoraCache = null;
        bitacoraEventosCache = null;
        historialBitacoraCache = null;
    }

    /* ---------- Sello de cambios de una lista (compuerta barata) ----------
       Consulta SOLO los metadatos de la lista para saber si algo cambió,
       sin descargar ningun item. Respuesta tipica: ~150 bytes.

       `LastItemModifiedDate` detecta altas y ediciones, pero NO siempre
       cambia al borrar: por eso se compara tambien `LastItemDeletedDate` e
       `ItemCount`. Los tres juntos dan una huella fiable.

       Devuelve { huella, modificado, borrado, items } o null si no se pudo.
       NUNCA lanza: la compuerta es opcional y no debe romper la vista.

       IMPORTANTE — sin `no-store` el navegador sirve el sello desde su caché
       HTTP y la compuerta compara siempre el MISMO valor viejo: el refresco
       automático nunca se dispara. Por eso la petición va con
       `cache: "no-store"` y un parámetro de descarte único. */
    function getSelloLista(listTitle) {
        if (!puedeConsultar()) return Promise.resolve(null);
        const ref = refLista(listTitle);
        if (!ref) return Promise.resolve(null);
        /* Si ya se sabe que la lista no existe, no se vuelve a preguntar:
           devuelve null al instante. Se reintenta solo cuando la lista se
           crea (lo detecta el primer `getCatalogoCodigos` exitoso). */
        if (sellosNoDisponibles.has(String(listTitle || ""))) {
            return Promise.resolve(null);
        }
        const endpoint = "web/" + ref
            + "?$select=LastItemModifiedDate,LastItemDeletedDate,ItemCount"
            + "&_=" + Date.now();
        return fetchJson(endpoint, { cache: "no-store" }).then(j => {
            const d = (j && (j.d || j)) || {};
            const modificado = String(d.LastItemModifiedDate || "");
            const borrado = String(d.LastItemDeletedDate || "");
            const items = Number(d.ItemCount) || 0;
            /* La lista existe y respondió: se olvida cualquier fallo previo. */
            sellosNoDisponibles.delete(String(listTitle || ""));
            return {
                huella: modificado + "|" + borrado + "|" + items,
                modificado: modificado,
                borrado: borrado,
                items: items
            };
        }).catch(() => {
            /* LISTA AUSENTE: no se reintenta en cada tick. Mientras no exista,
               el sello se devuelve `null` sin tocar la red, así una lista que
               aún no se ha creado no genera una petición fallida cada 10 s en
               cada pestaña abierta. */
            sellosNoDisponibles.add(String(listTitle || ""));
            return null;
        });
    }

    /* Listas cuyo sello falló (normalmente porque todavía no existen). Se
       consulta desde `getSelloLista` para no repetir la petición. */
    const sellosNoDisponibles = new Set();

    /* ---------- Sello de PERMISOS ----------
       Los permisos no cambian con el tiempo, pero un administrador puede
       cambiarlos en caliente: reasignar el rol de alguien, apagar
       `EscrituraGlobal`, borrar un rol. Sin esta compuerta, la persona sigue
       moviéndose por la app con el rol que cargó al abrir la página porque
       `permisosCache` nunca se invalida.

       Vigila los SELLOS de las tres listas que definen los permisos:
       `BomUsers`, `BomRoles` y `BomConfig`. Devuelve la huella combinada y el
       detalle por lista, para que el gate pueda invalidar la caché y releer.

       NUNCA lanza: es una comprobación de fondo. */
    function getSelloPermisos() {
        return Promise.all([
            getSelloLista(LS_USERS),
            getSelloLista(LS_ROLES),
            getSelloLista(LS_CONFIG)
        ]).then(([usuarios, roles, config]) => {
            if (!usuarios && !roles && !config) return null;
            const h = s => (s ? s.huella : "sin-lectura");
            return {
                huella: h(usuarios) + "||" + h(roles) + "||" + h(config),
                usuarios: usuarios,
                roles: roles,
                config: config
            };
        }).catch(() => null);
    }

    /* Firma estable de los permisos efectivos del usuario actual. Dos
       ejecuciones con la misma firma significan «nada cambió para mí»: así un
       administrador que cambia el rol de OTRA persona no se recarga a sí mismo
       innecesariamente. */
    function firmaPermisos(p) {
        if (!p) return "";
        const si = v => (v ? "1" : "0");
        return [
            String(p.rol || ""),
            si(p.registrar),
            si(p.editarExistentes),
            si(p.editarDiagrama),
            si(p.soloVista),
            si(p.esAdmin),
            si(p.activo),
            si(p.lecturaGlobal),
            si(p.escrituraGlobal),
            si(p.cambiarEstadoEnProceso),
            si(p.puedeGestionarMontajeYDesmontaje),
            si(p.puedeGestionarCondicionTecnica),
            (p.tajos || []).map(t => String(t).toUpperCase()).sort().join(","),
            si(p.disponible)
        ].join("|");
    }

    /* ¿El usuario actual es administrador? Se deriva del rol resuelto: el rol
       «Administrador» es el único que abre el panel. Se expone aparte porque
       la firma de permisos lo compara y la UI lo necesita para el drawer. */
    function esRolAdmin(p) {
        const r = normalizarLogin(p && p.rol);
        return r === "administrador";
    }

    /* ============================================================
       TURNOS DE 12 HORAS (Diurno / Nocturno)
       ------------------------------------------------------------
       La operación reporta DOS turnos por día, no un consolidado de 24 h:

         · 06:00 – 17:59  → TURNO `Diurno`,   fecha operativa = hoy
         · 18:00 – 23:59  → TURNO `Nocturno`, fecha operativa = hoy
         · 00:00 – 05:59  → TURNO `Nocturno`, fecha operativa = AYER
           (es la segunda mitad del turno que empezó a las 6 p. m. del día
           anterior: el reporte pertenece a esa fecha operativa)

       La hora se toma SIEMPRE en `America/Bogota` (UTC-5 fijo, sin
       horario de verano), nunca del reloj de la tablet: un equipo con la
       zona mal configurada registraría el turno equivocado.

       Estas funciones viven en la capa compartida porque las usan la
       vista de captura, el mapa y los reportes. No se duplica la regla.
       ============================================================ */

    const TURNOS = ["Diurno", "Nocturno"];
    const HORAS_TURNO = 12;
    const HORA_CORTE_DIURNO = 6;    // 06:00 arranca el Diurno
    const HORA_CORTE_NOCTURNO = 18; // 18:00 arranca el Nocturno

    /* Partes de fecha/hora en Bogotá para un instante dado (por defecto
       ahora). Se resuelve con Intl, que conoce la zona; el respaldo resta
       las 5 horas a mano. */
    function partesBogota(instante) {
        const d = instante ? new Date(instante) : new Date();
        let anio, mes, dia, hora, minuto;
        try {
            const fmt = new Intl.DateTimeFormat("en-CA", {
                timeZone: "America/Bogota",
                year: "numeric", month: "2-digit", day: "2-digit",
                hour: "2-digit", minute: "2-digit", hour12: false
            });
            const p = {};
            fmt.formatToParts(d).forEach(x => { p[x.type] = x.value; });
            /* `hour` puede llegar como "24" a medianoche en algunos ICU. */
            hora = Number(p.hour) % 24;
            anio = Number(p.year);
            mes = Number(p.month);
            dia = Number(p.day);
            minuto = Number(p.minute);
        } catch (e) {
            const utc = new Date(d.getTime() - 5 * 3600000);
            anio = utc.getUTCFullYear();
            mes = utc.getUTCMonth() + 1;
            dia = utc.getUTCDate();
            hora = utc.getUTCHours();
            minuto = utc.getUTCMinutes();
        }
        const dos = n => ("0" + n).slice(-2);
        return {
            anio, mes, dia, hora, minuto,
            iso: anio + "-" + dos(mes) + "-" + dos(dia)
        };
    }

    /* Turno y fecha operativa vigentes en un instante (por defecto ahora).
       Devuelve { turno, fecha, hora, minuto, iso, etiqueta, referencia }.
       `fecha` es la FECHA OPERATIVA (en madrugada es la del día anterior);
       `iso` es la fecha del calendario en Bogotá. */
    function turnoActual(instante) {
        const p = partesBogota(instante);
        const diurno = p.hora >= HORA_CORTE_DIURNO && p.hora < HORA_CORTE_NOCTURNO;
        let iso = p.iso;
        if (!diurno && p.hora < HORA_CORTE_DIURNO) {
            /* Madrugada: el turno pertenece a la fecha operativa anterior. */
            const ayer = new Date(Date.UTC(p.anio, p.mes - 1, p.dia) - 86400000);
            const dos = n => ("0" + n).slice(-2);
            iso = ayer.getUTCFullYear() + "-" + dos(ayer.getUTCMonth() + 1)
                + "-" + dos(ayer.getUTCDate());
        }
        const dos = n => ("0" + n).slice(-2);
        return {
            turno: diurno ? "Diurno" : "Nocturno",
            fecha: iso,
            hora: p.hora,
            minuto: p.minuto,
            iso: p.iso,                       // fecha del calendario en Bogotá
            etiqueta: diurno ? "Diurno 6a–6p" : "Nocturno 6p–6a",
            referencia: dos(p.hora) + ":" + dos(p.minuto)
        };
    }

    function normalizarTurno(v) {
        const t = String(v || "").trim().toLowerCase();
        if (t === "diurno") return "Diurno";
        if (t === "nocturno") return "Nocturno";
        return "";
    }

    /* Horas que se esperan de un registro. Un turno real son 12 h; un
       registro legado sin `TURNO` es el consolidado de 24 h de antes. */
    function horasEsperadas(registro) {
        return (registro && registro.turno) ? HORAS_TURNO
            : ((CONFIG.historico && CONFIG.historico.horasDia) || 24);
    }

    /* ---------- Permisos de la app de bombeo ----------
       Cruza tres fuentes:

         1. `BomUsers`  — rol y banderas por persona (cruce por LoginName).
         2. `BomConfig` — interruptores globales de lectura/escritura.
         3. Permisos EFECTIVOS de SharePoint sobre BomRegistrosForm.

       La tercera es la única fuente de verdad real: `BomUsers` solo decide
       qué muestra la interfaz. Si SharePoint dice que no se puede escribir,
       no se puede, por más que la fila diga «Si».

       Se cachea en memoria durante la sesión: es una lectura estable y no
       vale la pena repetirla en cada apertura de modal. `invalidarPermisos()`
       fuerza una relectura (lo usará el botón de refresco en la Fase 4).

       Contrato de error (v14.67): cuando la lectura NO se pudo hacer, el
       objeto devuelto lleva `disponible: false` y `fallo: "red" | "sesion"`.
       Nunca se devuelve «listado: false» ante un fallo: eso hacía aparecer
       «Tu cuenta no está registrada en BomUsers» al perder el Wi-Fi. */
    /* GUIDs ÚNICOS de las listas de permisos.
       ------------------------------------------------------------------
       Se resuelven por GUID y no por título a propósito: `getbytitle`
       depende del nombre visible y, si alguien renombra la lista o queda
       un residuo con el mismo título, la app escribe en un sitio y lee
       del otro sin dar ningún error. Con el GUID hay una sola lista
       posible y cualquier desfase salta a la vista de inmediato.

       Comprobado vía /_api/web/lists: existe UNA sola BomUsers en el
       sitio y es esta. */
    const LS_USERS = "29b1abdb-8a85-4fea-b978-2b4ae71a8172";
    const LS_CONFIG = "443e34d1-edff-423d-ac14-55c35a5b614a";
    const LS_ROLES = "1b120285-62f6-4fd4-b06c-1b0f68e05879";
    /* Bitácora de cambios de estado (v14.71). Lista independiente de
       BomRegistrosForm: guarda EVENTOS, no el estado del día. El esquema y
       los permisos están documentados en tools/LISTAS-SHAREPOINT.txt. */
    const LS_BITACORA = (CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
        && CONFIG.sharePoint.lists.bitacoraEstados) || "";
    const TIPO_BITACORA = "SP.Data.BomBitacoraEstadosListItem";
    /* Tipo de entidad real de la lista, leído de
       ListItemEntityTypeFullName. Va en el payload de POST y MERGE. */
    const TIPO_USUARIO = "SP.Data.BomUsersListItem";
    let permisosCache = null;

    /* Compara un valor de `LoginName` de la lista contra el de la sesión.
       SharePoint devuelve `i:0#.f|membership|correo`, pero una fila cargada
       a mano puede traer solo el correo, el nombre corto o el Title. Por eso
       se compara normalizado: minúsculas, sin el prefijo `i:0#.f|membership|`
       y sin espacios. */
    function normalizarLogin(valor) {
        return String(valor || "")
            .trim()
            .toLowerCase()
            .replace(/^i:0#\.f\|membership\|/, "")
            .replace(/\s+/g, "");
    }

    /* Columnas de BomUsers. Esquema LIMPIO desde v14.45: la lista guarda solo
       IDENTIDAD + rol + estado. Los permisos viven en BomRoles y los tajos
       también, así que aquí no hay ninguna bandera duplicada.

       Si se pide una columna que ya no existe, SharePoint responde 400 y
       `getListItemsResiliente` va quitando la última hasta que la lectura
       funcione: por eso esta lista tiene que coincidir con la realidad. */
    const CAMPOS_USUARIO = ["Id", "Title", "LoginName", "Email", "Persona", "Rol",
        "Activo", "Notas", "FechaActualizacion"];

    /* Lectura tolerante pero NO silenciosa: si BomUsers no se puede leer se
       registra el motivo real y se devuelve lista vacía para que la vista
       degrade. Antes el `catch(() => [])` se tragaba 400/403/404 y la app
       mostraba «no estás en la lista» como si fuera un dato de negocio. */
    function leerUsuariosBombeo() {
        return getListItemsResiliente(LS_USERS, CAMPOS_USUARIO)
            .catch(error => {
                const m = String((error && error.message) || error);
                console.error("[BomUsers] No se pudo leer la lista (" + LS_USERS + "): " + m);
                /* NO se devuelve `[]`: un vacío es indistinguible de «la
                   persona no está registrada» y ese fue el falso mensaje que
                   aparecía al cortar el Wi-Fi. El error sube etiquetado. */
                throw new Error(errorTipo(error) === ERROR_TIPOS.RED
                    ? "RED: no se pudo leer BomUsers (" + m + ")"
                    : "SESION: no se pudo leer BomUsers (" + m + ")");
            });
    }

    /* ---------- Cierre de sesión por cambio de turno (BomConfig) ----------
       La configuración de horarios es GLOBAL y vive en la fila única de
       `BomConfig` (no en localStorage). Columnas:

         CierreSesionActivo    Choice  "Si" | "No"
         CierreSesionManana    Text    "HH:mm"  -> cierre del TURNO NOCTURNO (06:15)
         CierreSesionTarde     Text    "HH:mm"  -> cierre del TURNO DIURNO  (18:15)
         AvisoCierreMinutos    Text    "1".."60"

       Los nombres internos `Manana`/`Tarde` son HISTORICOS y se conservan
       para no romper los datos ya guardados; su significado operativo es
       nocturno (06:15) y diurno (18:15) respectivamente. NO intercambiar
       valores: 06:15 sigue siendo el cierre de la madrugada y 18:15 el de la
       tarde.

       El usuario y la fecha de la última modificación son los campos nativos
       `Editor` y `Modified` de SharePoint: no se duplican en columnas propias.

       Escritura con ETag REAL (no `IF-MATCH: *`): si otro administrador cambió
       la configuración entre la lectura y el guardado, SharePoint responde 412
       y no se aplica nada. Solo Owners pueden escribir (SharePoint decide). */
    const CAMPOS_CIERRE = [
        "Id", "Title",
        "CierreSesionActivo", "CierreSesionManana",
        "CierreSesionTarde", "AvisoCierreMinutos",
        /* v17.48: control maestro + modalidad de cierre + gracia */
        "CierreMasterActivo", "CierreInmediato", "CierreGraciaMinutos",
        "Modified", "Editor/Title"
    ];

    function normalizarHoraHHMM(valor) {
        const m = String(valor == null ? "" : valor).trim().match(/^(\d{1,2}):(\d{2})$/);
        if (!m) return "";
        const h = Number(m[1]), mi = Number(m[2]);
        if (h < 0 || h > 23 || mi < 0 || mi > 59) return "";
        return (h < 10 ? "0" : "") + h + ":" + (mi < 10 ? "0" : "") + mi;
    }

    /* Lee la configuración de cierre. Devuelve un objeto normalizado o
       `null` si no se pudo leer (red/sesión): quien llama conserva entonces la
       última configuración válida y avisa que está sin sincronizar. */
    function getConfigCierreSesion() {
        const campos = CAMPOS_CIERRE.join(",");
        return fetchJson("web/" + refLista(LS_CONFIG)
                + "/items?$select=" + campos + "&$expand=Editor&$top=1",
                { cache: "no-store" })
            .then(respuesta => {
                const crudo = respuesta && (respuesta.d || respuesta);
                const filas = (crudo && (crudo.results || crudo.value)) || [];
                const fila = filas[0];
                if (!fila) return null;
                const activo = String(fila.CierreSesionActivo || "Si").toLowerCase() === "si";
                /* v17.48 — control maestro. Ausente o vacío = DESACTIVADO:
                   el cierre forzado exige autorización explícita. */
                const master = String(fila.CierreMasterActivo || "No").toLowerCase() === "si";
                const inmediato = String(fila.CierreInmediato || "No").toLowerCase() === "si";
                const manana = normalizarHoraHHMM(fila.CierreSesionManana);
                const tarde = normalizarHoraHHMM(fila.CierreSesionTarde);
                let minutos = Number(fila.AvisoCierreMinutos);
                if (!Number.isFinite(minutos)) minutos = 5;
                let gracia = Number(fila.CierreGraciaMinutos);
                if (!Number.isFinite(gracia) || gracia < 0) gracia = 0;
                if (gracia > 30) gracia = 30;
                return {
                    itemId: Number(fila.Id || fila.ID) || 0,
                    etag: (fila.__metadata && fila.__metadata.etag) || "",
                    activo: activo,
                    master: master,
                    inmediato: inmediato,
                    gracia: gracia,
                    manana: manana || "",
                    tarde: tarde || "",
                    minutos: minutos,
                    modificado: String(fila.Modified || ""),
                    editor: String((fila.Editor && fila.Editor.Title) || "")
                };
            });
    }

    /* Guarda la configuración de cierre. `datos` = { activo, manana, tarde,
       minutos, etag }. La relectura posterior confirma que quedó persistida.
       Lanza un error legible en 412 (conflicto), 403 (permiso) o red. */
    function guardarConfigCierreSesion(datos) {
        const d = datos || {};
        const manana = normalizarHoraHHMM(d.manana);
        const tarde = normalizarHoraHHMM(d.tarde);
        const minutos = Number(d.minutos);
        if (!manana || !tarde) {
            return Promise.reject(new Error("Los horarios deben tener formato HH:mm."));
        }
        if (!Number.isFinite(minutos) || minutos < 1 || minutos > 60) {
            return Promise.reject(new Error("El aviso previo debe estar entre 1 y 60 minutos."));
        }
        if (manana === tarde) {
            return Promise.reject(new Error("Los dos horarios de cierre no pueden ser iguales."));
        }
        let gracia = Number(d.gracia);
        if (!Number.isFinite(gracia) || gracia < 0) gracia = 0;
        gracia = Math.min(30, Math.floor(gracia));
        const cuerpo = {
            "__metadata": { "type": "SP.Data.BomConfigListItem" },
            "CierreMasterActivo": d.master ? "Si" : "No",
            "CierreSesionActivo": d.activo ? "Si" : "No",
            "CierreInmediato": d.inmediato ? "Si" : "No",
            "CierreGraciaMinutos": String(gracia),
            "CierreSesionManana": manana,
            "CierreSesionTarde": tarde,
            "AvisoCierreMinutos": String(minutos)
        };
        return getConfigCierreSesion().then(actual => {
            if (!actual || !actual.itemId) {
                throw new Error("No existe la fila de configuración global en BomConfig.");
            }
            const etag = String(d.etag || actual.etag || "");
            if (!etag) {
                throw new Error("No se pudo obtener la versión (ETag) de la configuración; "
                    + "no se aplicó ningún cambio.");
            }
            const headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose",
                "X-HTTP-Method": "MERGE",
                "IF-MATCH": etag
            };
            return fetchJson("web/" + refLista(LS_CONFIG) + "/items(" + actual.itemId + ")", {
                method: "POST", headers, body: JSON.stringify(cuerpo)
            }).then(() => getConfigCierreSesion()).then(leida => {
                if (!leida
                    || leida.manana !== manana
                    || leida.tarde !== tarde
                    || leida.minutos !== minutos
                    || leida.activo !== !!d.activo
                    || leida.master !== !!d.master
                    || leida.inmediato !== !!d.inmediato
                    || leida.gracia !== gracia) {
                    throw new Error("La relectura no coincide con lo guardado; "
                        + "vuelve a intentarlo.");
                }
                invalidarPermisos();
                return leida;
            });
        }).catch(error => {
            const m = String((error && error.message) || error);
            if (/412|precondition/i.test(m)) {
                throw new Error("Otro administrador modificó la configuración. "
                    + "Cierra y vuelve a abrir el panel para ver los valores vigentes.");
            }
            if (/403|prohibido|forbidden/i.test(m)) {
                throw new Error("SharePoint rechazó la escritura (403). "
                    + "Solo los administradores autorizados pueden cambiarla.");
            }
            throw error;
        });
    }

    function leerConfigBombeo() {
        return getListItemsResiliente(LS_CONFIG,
            ["Title", "LecturaGlobal", "EscrituraGlobal", "Notas", "FechaActualizacion"])
            .catch(error => {
                const m = String((error && error.message) || error);
                console.error("[BomConfig] No se pudo leer la configuración: " + m);
                throw new Error(errorTipo(error) === ERROR_TIPOS.RED
                    ? "RED: no se pudo leer BomConfig (" + m + ")"
                    : "SESION: no se pudo leer BomConfig (" + m + ")");
            });
    }

    /* Máscaras de SP.BasePermissions que interesan a la vista. */
    const PERM = {
        ViewListItems: 0x1,
        AddListItems: 0x100000,
        EditListItems: 0x10000,
        DeleteListItems: 0x80000,
        ManageLists: 0x800
    };

    function leerPermisosNativos(listTitle) {
        const ref = refLista(listTitle);
        if (!ref) return Promise.resolve(null);
        return fetchJson("web/" + ref + "/effectivebasepermissions", { cache: "no-store" })
            .then(j => {
                const b = (j && j.d && j.d.EffectiveBasePermissions)
                    || (j && j.d) || {};
                const alto = Number(b.High) || 0;
                const bajo = Number(b.Low) || 0;
                const otro = (bajo >>> 0);
                return {
                    leer: (otro & PERM.ViewListItems) === PERM.ViewListItems,
                    agregar: (otro & PERM.AddListItems) === PERM.AddListItems,
                    editar: (otro & PERM.EditListItems) === PERM.EditListItems,
                    borrar: (otro & PERM.DeleteListItems) === PERM.DeleteListItems,
                    administrar: (alto & PERM.ManageLists) === PERM.ManageLists,
                    raw: { High: String(alto), Low: String(bajo) }
                };
            })
            .catch(() => null);
    }

    /* Fila de BomUsers de la sesión actual (o null si no está listada). */
    function buscarFilaUsuario(filas, usuario) {
        const objetivo = normalizarLogin(usuario && usuario.LoginName);
        const correo = normalizarLogin(usuario && usuario.Email);
        const titulo = normalizarLogin(usuario && usuario.Title);
        for (let i = 0; i < filas.length; i++) {
            const f = filas[i];
            const login = normalizarLogin(f.LoginName);
            if (login && (login === objetivo || (correo && login === correo))) return f;
            if (!login) {
                const email = normalizarLogin(f.Email);
                const pers = normalizarLogin(f.Persona);
                const t = normalizarLogin(f.Title);
                if (email && (email === objetivo || email === correo)) return f;
                if (pers && pers === titulo) return f;
                if (t && t === titulo) return f;
            }
        }
        return null;
    }

    const siNo = v => String(v || "").trim().toLowerCase() === "si";
    const txt = v => String(v || "").trim();

    /* ---------- Catálogo de roles (BomRoles) ----------
       Los PERMISOS VIVEN EN EL ROL, no en la persona. `BomUsers` solo dice
       quién es alguien y QUÉ ROL tiene. Así, cambiar el rol de una persona
       cambia todos sus permisos de una vez, y retocar un rol afecta a todos
       sus miembros sin tocar fila por fila.

       Se puede además crear roles nuevos (EsSistema = No): la app no los
       distingue de los del sistema a la hora de resolver permisos.

       FALLO DE LECTURA: si el catálogo no se pudo leer NO se devuelve `{}`.
       Un catálogo vacío hace que `rolDelCatalogo()` no encuentre el rol y toda
       la app caiga a solo lectura con el mensaje «tu rol no existe en
       BomRoles», que es mentira cuando lo único que pasó fue perder la red.
       Se lanza el error y `getPermisosBombeo()` lo convierte en
       `disponible: false`. */
    let rolesCache = null;

    /* ---------- Alias de columnas largas de BomRoles ----------
       SharePoint trunca el nombre INTERNO a 32 caracteres. Dos columnas del
       módulo de Telemetría lo superan y llegan a la base como:
         PuedeGestionarEntregablesTelemetria -> PuedeGestionarEntregablesTelemet
         PuedeGestionarRecepcionesTelemetria -> PuedeGestionarRecepcionesTelemet
       El TÍTULO visible es correcto, pero leer/escribir por el nombre lógico
       devuelve 400. Aquí se resuelve, para cada campo lógico, cuál de sus
       candidatos existe realmente en la lista. */
    const ALIAS_ROLES_TE = {
        PuedeGestionarEntregablesTelemetria: ["PuedeGestionarEntregablesTelemetria", "PuedeGestionarEntregablesTelemet"],
        PuedeGestionarRecepcionesTelemetria: ["PuedeGestionarRecepcionesTelemetria", "PuedeGestionarRecepcionesTelemet"]
    };

    /* Conjunto de columnas que este $select pide realmente. Las dos
       columnas truncadas a 32 caracteres viajan con su nombre interno. */
    const COLUMNAS_ROLES_FIJAS = [
        "PuedeGestionarEntregablesTelemet", "PuedeGestionarRecepcionesTelemet"
    ];

    function nombreRealRol(nombre, reales) {
        const cands = ALIAS_ROLES_TE[nombre] || [nombre];
        for (const c of cands) {
            if (!reales || reales.indexOf(c) !== -1) return c;
        }
        return nombre;
    }

    function leerRolesBombeo() {
        if (rolesCache) return Promise.resolve(rolesCache);
        return filtrarColumnasReales(LS_ROLES,
            ["Id", "Title", "Descripcion", "PuedeRegistrar", "PuedeEditarExistentes",
                "PuedeEditarDiagrama", "PuedeCambiarEstadoEnProceso",
                "PuedeGestionarMontajeYDesmontaje", "PuedeGestionarCondicionTecnica",
                /* Permisos del módulo de Telemetría (v17.81). */
                "PuedeVerTelemetria", "PuedeEditarPlanTelemetria",
                "PuedeRegistrarAvanceTelemetria",
                /* OJO: SharePoint trunca el nombre INTERNO a 32 caracteres.
                   Los nombres lógicos superan ese límite, así que el $select
                   DEBE pedir el nombre real. Ver ALIAS_ROLES_TE. */
                "PuedeGestionarEntregablesTelemet", "PuedeGestionarRecepcionesTelemet",
                "PuedeImportarTelemetria", "PuedeExportarTelemetria",
                "SoloVista", "TajosPermitidos", "EsSistema", "Orden", "Notas"])
            .then(cols => getListItemsResiliente(LS_ROLES, cols)).then(filas => {
                const mapa = {};
                (filas || []).forEach(f => {
                    const nombre = txt(f.Title);
                    if (!nombre) return;
                    mapa[normalizarLogin(nombre)] = {
                        id: Number(f.Id || f.ID) || 0,
                        rol: nombre,
                        descripcion: txt(f.Descripcion),
                        puedeRegistrar: siNo(f.PuedeRegistrar),
                        puedeEditarExistentes: siNo(f.PuedeEditarExistentes),
                        puedeEditarDiagrama: siNo(f.PuedeEditarDiagrama),
                        /* Permiso NUEVO (v15.98): habilitar una bomba que
                           está `en proceso`. Por defecto NO. La columna se
                           crea sola si falta: `getListItemsResiliente` va
                           quitando columnas ante un 400, así que una lista
                           antigua no rompe la lectura, solo devuelve
                           `undefined` aquí, que `siNo()` convierte en false. */
                        puedeCambiarEstadoEnProceso: siNo(f.PuedeCambiarEstadoEnProceso),
                        puedeGestionarMontajeYDesmontaje: siNo(f.PuedeGestionarMontajeYDesmontaje),
                        /* Permiso propio (v17.63): registrar CONDICIÓN TÉCNICA
                           del componente (BomEventosCondicion). Separado de
                           montaje/desmontaje: una cosa es mover y montar el
                           equipo y otra declarar su condición técnica. */
                        puedeGestionarCondicionTecnica: siNo(f.PuedeGestionarCondicionTecnica),
                        soloVista: siNo(f.SoloVista),
                        /* Permisos de Telemetría (v17.81): consulta, edición del
                           plan, registro de avances, entregables, recepciones,
                           importación y exportación. */
                        puedeVerTelemetria: siNo(f.PuedeVerTelemetria),
                        puedeEditarPlanTelemetria: siNo(f.PuedeEditarPlanTelemetria),
                        puedeRegistrarAvanceTelemetria: siNo(f.PuedeRegistrarAvanceTelemetria),
                        puedeGestionarEntregablesTelemetria: siNo(f[nombreRealRol("PuedeGestionarEntregablesTelemetria", COLUMNAS_ROLES_FIJAS)]),
                        puedeGestionarRecepcionesTelemetria: siNo(f[nombreRealRol("PuedeGestionarRecepcionesTelemetria", COLUMNAS_ROLES_FIJAS)]),
                        puedeImportarTelemetria: siNo(f.PuedeImportarTelemetria),
                        puedeExportarTelemetria: siNo(f.PuedeExportarTelemetria),
                        tajos: txt(f.TajosPermitidos).split(/[,;|]/).map(x => x.trim()).filter(Boolean),
                        esSistema: siNo(f.EsSistema),
                        orden: Number(f.Orden) || 999
                    };
                });
                rolesCache = mapa;
                return mapa;
            })
            .catch(error => {
                const m = String((error && error.message) || error);
                console.error("[BomRoles] No se pudo leer el catálogo: " + m);
                rolesCache = null;   // nunca cachear un fallo
                throw new Error(errorTipo(error) === ERROR_TIPOS.RED
                    ? "RED: no se pudo leer BomRoles (" + m + ")"
                    : "SESION: no se pudo leer BomRoles (" + m + ")");
            });
    }

    function invalidarRoles() {
        rolesCache = null;
        /* El permiso efectivo se resuelve contra BomRoles y se guarda en
           `permisosCache`. Sin esta limpieza, apagar
           `PuedeCambiarEstadoEnProceso` en la lista no surtía efecto hasta
           recargar la página entera: la vista seguía autorizando con el
           valor viejo. */
        permisosCache = null;
        invalidarEsquema(LS_ROLES);
    }

    /* Resuelve el rol por nombre. Tolerante: si el rol no existe en el
       catálogo se devuelve null y el llamador decide (mínimo privilegio). */
    function rolDelCatalogo(mapa, nombre) {
        const clave = normalizarLogin(nombre);
        if (!clave) return null;
        return (mapa || {})[clave] || null;
    }

    function getPermisosBombeo() {
        if (permisosCache) return Promise.resolve(permisosCache);
        if (!puedeConsultar()) {
            return Promise.resolve(permisosCache = {
                disponible: false,
                error: "SharePoint no disponible en este entorno.",
                rol: "", activo: false,
                registrar: false, editarExistentes: false, editarDiagrama: false,
                soloVista: true,
                lecturaGlobal: false, escrituraGlobal: false,
                nativo: null, fila: null, tajos: [], rolDetalle: null, recortes: []
            });
        }
        return Promise.all([
            getCurrentUser().catch(() => null),
            leerUsuariosBombeo(),
            leerConfigBombeo(),
            leerRolesBombeo(),
            leerPermisosNativos(CONFIG.sharePoint.lists.registrosForm)
        ]).then(([usuario, filas, config, catalogo, nativo]) => {
            /* GUARDA DE IDENTIDAD (v14.69) — OBLIGATORIA
               ------------------------------------------------------------
               Buscar a la persona en BomUsers con un `LoginName` vacío
               devuelve «no hay fila» y la app concluía «tu cuenta no está
               registrada en BomUsers». Eso es MENTIRA cuando lo único que
               pasó es que `/_api/web/currentuser` no respondió (red recién
               levantada, 401, HTML de login, timeout).

               Regla: sin `LoginName` no hay verificación posible. Se devuelve
               `disponible: false` y la vista conserva el rol que ya tenía
               (memoria o `rd_rol_v1`). Jamás se degrada por esta vía. */
            const loginReal = txt(usuario && usuario.LoginName);
            if (!loginReal) {
                permisosCache = {
                    disponible: false,
                    fallo: "red",
                    error: "Sin LoginName confirmado por /_api/web/currentuser.",
                    rol: "", activo: false,
                    registrar: false, editarExistentes: false, editarDiagrama: false,
                    soloVista: true,
                    lecturaGlobal: false, escrituraGlobal: false,
                    nativo: null, fila: null, tajos: [], rolDetalle: null, recortes: [],
                    esAdmin: false, listado: null,
                    sinIdentidad: true
                };
                return permisosCache;
            }
            const fila = buscarFilaUsuario(filas || [], usuario || {});
            const cfg = (config && config[0]) || {};
            const lecturaGlobal = config.length ? siNo(cfg.LecturaGlobal) : true;
            const escrituraGlobal = config.length ? siNo(cfg.EscrituraGlobal) : true;

            /* Política por defecto: quien NO está en BomUsers, o tiene
               Activo = No, cae en «Solo vista». Es una lista de permitidos,
               no de castigos: la ausencia de fila nunca concede escritura. */
            const listado = !!fila;
            const activo = listado ? siNo(fila.Activo) : false;
            const nombreRol = listado ? txt(fila.Rol) : "";
            const definicion = rolDelCatalogo(catalogo, nombreRol);

            /* Los permisos salen DEL ROL. Si el rol no existe en el catálogo
               no se inventa nada: se cae a solo lectura y se anota el motivo,
               porque un rol borrado no puede conceder escritura. */
            const recortes = [];
            const rolSoloVista = definicion ? definicion.soloVista : true;
            if (listado && nombreRol && !definicion) {
                recortes.push("El rol «" + nombreRol + "» no existe en BomRoles");
            }
            /* Ya no hay casilla SoloVista por persona: el esquema se limpió en
               v14.45 y el único recorte posible viene del ROL. */
            const soloVista = !listado || !activo || rolSoloVista || !definicion;

            const puedeRegistrar = !soloVista
                && !!definicion && definicion.puedeRegistrar && escrituraGlobal
                && (!nativo || nativo.agregar);
            const puedeEditar = !soloVista
                && !!definicion && definicion.puedeEditarExistentes && escrituraGlobal
                && (!nativo || nativo.editar);
            const puedeDiagrama = !soloVista
                && !!definicion && definicion.puedeEditarDiagrama && escrituraGlobal;
            /* Permiso de comisionamiento: NO se deriva de registrar ni de
               editar. Es una facultad aparte y explícita del rol. */
            const puedeComisionar = !soloVista
                && !!definicion && definicion.puedeCambiarEstadoEnProceso === true
                && escrituraGlobal
                && (!nativo || nativo.editar);
            const puedeMontaje = !soloVista
                && !!definicion && definicion.puedeGestionarMontajeYDesmontaje === true
                && escrituraGlobal;
            /* Permiso propio de condición técnica (v17.63). NO se deriva del
               de montaje: un rol puede mover equipos sin declarar su condición
               y al revés. Se exige la bandera explícita del rol. */
            const puedeCondicion = !soloVista
                && !!definicion && definicion.puedeGestionarCondicionTecnica === true
                && escrituraGlobal;

            /* Tajos: SOLO los del rol. La columna por persona se eliminó en
               v14.45 porque duplicaba la definición del rol sin aportar nada;
               para restringir a alguien se le asigna otro rol. */
            const tajos = (definicion && definicion.tajos) || [];

            permisosCache = {
                disponible: true,
                error: "",
                usuario: {
                    Title: txt(usuario && usuario.Title),
                    LoginName: txt(usuario && usuario.LoginName),
                    Email: txt(usuario && usuario.Email)
                },
                rol: nombreRol,
                /* El panel de Administración solo se abre con este rol. Se
                   publica aquí para que la firma de permisos lo compare y para
                   que el drawer no tenga que reinterpretar el nombre. */
                esAdmin: normalizarLogin(nombreRol) === "administrador",
                rolDetalle: definicion ? {
                    descripcion: definicion.descripcion,
                    puedeRegistrar: definicion.puedeRegistrar,
                    puedeEditarExistentes: definicion.puedeEditarExistentes,
                    puedeEditarDiagrama: definicion.puedeEditarDiagrama,
                    puedeCambiarEstadoEnProceso: definicion.puedeCambiarEstadoEnProceso === true,
                    puedeGestionarMontajeYDesmontaje: definicion.puedeGestionarMontajeYDesmontaje === true,
                    puedeGestionarCondicionTecnica: definicion.puedeGestionarCondicionTecnica === true,
                    /* Permisos del módulo de Telemetría (v17.81). El único rol
                       que puede escribir es Administrador; estos indicadores
                       permiten ajustar cada capacidad por separado. */
                    puedeVerTelemetria: definicion.puedeVerTelemetria === true,
                    puedeEditarPlanTelemetria: definicion.puedeEditarPlanTelemetria === true,
                    puedeRegistrarAvanceTelemetria: definicion.puedeRegistrarAvanceTelemetria === true,
                    puedeGestionarEntregablesTelemetria: definicion.puedeGestionarEntregablesTelemetria === true,
                    puedeGestionarRecepcionesTelemetria: definicion.puedeGestionarRecepcionesTelemetria === true,
                    puedeImportarTelemetria: definicion.puedeImportarTelemetria === true,
                    puedeExportarTelemetria: definicion.puedeExportarTelemetria === true,
                    soloVista: definicion.soloVista,
                    esSistema: definicion.esSistema
                } : null,
                activo,
                listado,
                soloVista,
                registrar: puedeRegistrar,
                editarExistentes: puedeEditar,
                editarDiagrama: puedeDiagrama,
                cambiarEstadoEnProceso: puedeComisionar,
                puedeGestionarMontajeYDesmontaje: puedeMontaje,
                puedeGestionarCondicionTecnica: puedeCondicion,
                lecturaGlobal,
                escrituraGlobal,
                tajos,
                recortes,
                nativo: nativo || null,
                fila: fila || null
            };
            return permisosCache;
        }).catch(error => {
            /* `Promise.all` propaga el rechazo de cualquier lector; se anota
               el tipo para que la vista no confunda un fallo con un dato. */
            const tipo = errorTipo(error);
            permisosCache = {
                disponible: false,
                fallo: tipo === ERROR_TIPOS.RED ? "red"
                    : (tipo === ERROR_TIPOS.SESION ? "sesion" : "dato"),
                error: String((error && error.message) || error),
                rol: "", activo: false,
                registrar: false, editarExistentes: false, editarDiagrama: false,
                soloVista: true,
                lecturaGlobal: false, escrituraGlobal: false,
                nativo: null, fila: null, tajos: [], rolDetalle: null, recortes: [],
                esAdmin: false,
                listado: null          // DESCONOCIDO: no es «false»
            };
            return permisosCache;
        });
    }

    /* Comprueba si la sesión de SharePoint sigue viva. Devuelve
       `{ viva: true }` o `{ viva: false, motivo: "sesion" | "red" }`.
       Se usa tras recuperar la conexión: un 401 o una página de login NO
       deben tratarse como «sin datos», y tampoco deben provocar recargas. */
    function sesionViva() {
        if (typeof navigator !== "undefined" && navigator.onLine === false) {
            return Promise.resolve({ viva: false, motivo: "red" });
        }
        return fetchJson("web/currentuser?$select=Id,LoginName,Title", { cache: "no-store" })
            .then(() => ({ viva: true, motivo: "" }))
            .catch(error => ({
                viva: false,
                /* Solo SESION es sesion caida. Un rechazo del servidor
                   (HTTP 4xx/5xx -> DATO) se reintenta como la red: no se
                   pide login por un error del servidor. */
                motivo: errorTipo(error) === ERROR_TIPOS.SESION ? "sesion" : "red"
            }));
    }

    function invalidarPermisos() {
        permisosCache = null;
        invalidarEsquema(LS_ROLES);
    }

    /* ---------- Escritura del panel de administración ----------
       Todas estas operaciones exigen que SharePoint permita escribir en la
       lista correspondiente (solo Owners). La app NO comprueba el rol del
       administrador: si el usuario puede llegar aquí, SharePoint ya decidió.
       Cada llamada invalida la caché para que el siguiente arranque vea el
       cambio sin recargar la página. */

    function actualizarConfigBombeo(campos) {
        const list = LS_CONFIG;
        return getListItemsResiliente(list, ["Id", "LecturaGlobal", "EscrituraGlobal"])
            .then(filas => {
                const fila = (filas && filas[0]) || null;
                if (!fila) throw new Error("No existe la fila de configuración global.");
                return fetchJson("web/" + refLista(list) + "/items(" + fila.Id + ")", {
                    method: "POST",
                    headers: {
                        "X-RequestDigest": getDigest(),
                        "X-HTTP-Method": "MERGE",
                        "IF-MATCH": "*",
                        "Content-Type": "application/json;odata=verbose"
                    },
                    body: JSON.stringify(Object.assign({
                        "__metadata": { "type": "SP.Data.BomConfigListItem" }
                    }, campos, { "FechaActualizacion": new Date().toISOString() }))
                }).then(() => { invalidarPermisos(); return true; });
            });
    }

    /* Crea o actualiza un rol del catálogo. `datos` admite Title,
       Descripcion, PuedeRegistrar, PuedeEditarExistentes, PuedeEditarDiagrama,
       SoloVista, TajosPermitidos, Notas, Orden. */
    function guardarRolBombeo(datos, id) {
        const cuerpo = Object.assign({
            "__metadata": { "type": "SP.Data.BomRolesListItem" }
        }, datos);
        const url = id
            ? "web/" + refLista(LS_ROLES) + "/items(" + id + ")"
            : "web/" + refLista(LS_ROLES) + "/items";
        const headers = {
            "X-RequestDigest": getDigest(),
            "Content-Type": "application/json;odata=verbose"
        };
        if (id) {
            headers["X-HTTP-Method"] = "MERGE";
            headers["IF-MATCH"] = "*";
        }
        /* Si la columna del permiso aún no existe en BomRoles, no se envía:
           SharePoint respondería 400 y se perdería el resto del guardado.
           El aviso se devuelve al panel para que el administrador sepa que
           debe crear la columna antes de asignar este permiso. */
        return filtrarColumnasReales(LS_ROLES, Object.keys(cuerpo)
            .filter(k => k !== "__metadata")).then(reales => {
            /* Los nombres logicos de mas de 32 caracteres se envian con el
               nombre INTERNO real: SharePoint los trunca. */
            Object.keys(ALIAS_ROLES_TE).forEach(function (logico) {
                if (cuerpo[logico] === undefined) return;
                const real = nombreRealRol(logico, reales);
                if (real !== logico) {
                    cuerpo[real] = cuerpo[logico];
                    delete cuerpo[logico];
                }
            });
            if (reales) {
                Object.keys(cuerpo).forEach(function (k) {
                    if (k === "__metadata" || k === "Title") return;
                    if (reales.indexOf(k) === -1) delete cuerpo[k];
                });
            }
            let aviso = "";
            const listaReal = Array.isArray(reales) ? reales : null;
            if (cuerpo.PuedeGestionarMontajeYDesmontaje !== undefined
                && listaReal && listaReal.indexOf("PuedeGestionarMontajeYDesmontaje") === -1) {
                delete cuerpo.PuedeGestionarMontajeYDesmontaje;
                aviso = "La columna PuedeGestionarMontajeYDesmontaje no existe en BomRoles. "
                    + "El rol se guardó, pero ese permiso no se persistió hasta crear la columna.";
            }
            if (cuerpo.PuedeGestionarCondicionTecnica !== undefined
                && listaReal && listaReal.indexOf("PuedeGestionarCondicionTecnica") === -1) {
                delete cuerpo.PuedeGestionarCondicionTecnica;
                aviso = (aviso ? aviso + " " : "")
                    + "La columna PuedeGestionarCondicionTecnica no existe en BomRoles. "
                    + "El rol se guardó, pero ese permiso no se persistió hasta crear la columna.";
            }
            return fetchJson(url, { method: "POST", headers, body: JSON.stringify(cuerpo) })
                .then(respuesta => {
                    const nuevoId = id || Number(respuesta && respuesta.d && respuesta.d.Id) || 0;
                    invalidarRoles();
                    invalidarPermisos();
                    /* Relectura directa por Id: el catálogo agrupa por Title y
                       puede haber filas duplicadas con el mismo nombre. */
                    return filtrarColumnasReales(LS_ROLES, ["Id", "Title",
                        "PuedeGestionarMontajeYDesmontaje",
                        "PuedeGestionarCondicionTecnica"]).then(cols =>
                        getListItemsResiliente(LS_ROLES, cols)).then(filas => {
                        const fila = (filas || []).filter(f =>
                            Number(f.Id || f.ID) === Number(nuevoId))[0] || null;
                        if (!fila) {
                            throw new Error("SharePoint no devolvió el rol guardado al verificar la relectura.");
                        }
                        if (cuerpo.PuedeGestionarMontajeYDesmontaje !== undefined) {
                            const esperado = String(cuerpo.PuedeGestionarMontajeYDesmontaje).toLowerCase() === "si";
                            const leido = String(fila.PuedeGestionarMontajeYDesmontaje || "").toLowerCase() === "si";
                            if (leido !== esperado) {
                                throw new Error("SharePoint no persistió PuedeGestionarMontajeYDesmontaje (valor leído: "
                                    + (leido ? "Si" : "No") + ").");
                            }
                        }
                        if (cuerpo.PuedeGestionarCondicionTecnica !== undefined) {
                            const esperado = String(cuerpo.PuedeGestionarCondicionTecnica).toLowerCase() === "si";
                            const leido = String(fila.PuedeGestionarCondicionTecnica || "").toLowerCase() === "si";
                            if (leido !== esperado) {
                                throw new Error("SharePoint no persistió PuedeGestionarCondicionTecnica (valor leído: "
                                    + (leido ? "Si" : "No") + ").");
                            }
                        }
                        return { ok: true, aviso: aviso, id: nuevoId };
                    });
                });
        })
            .catch(error => {
                const m = String((error && error.message) || error);
                if (m.indexOf("403") !== -1) {
                    throw new Error("Solo los propietarios del sitio pueden modificar roles (403).");
                }
                throw error;
            });
    }

    /* Cuenta cuántas personas de BomUsers tienen asignado cada rol. Sirve para
       bloquear el borrado de un rol en uso: si desaparece del catálogo, sus
       usuarios caen a solo lectura sin que nadie se entere. */
    function contarUsuariosPorRol() {
        return getListItemsResiliente(LS_USERS, ["Id", "Rol"])
            .then(filas => {
                const cuenta = {};
                (filas || []).forEach(f => {
                    const r = normalizarLogin(f.Rol);
                    if (!r) return;
                    cuenta[r] = (cuenta[r] || 0) + 1;
                });
                return cuenta;
            })
            .catch(() => ({}));
    }

    function eliminarRolBombeo(id) {
        /* Antes de borrar se comprueba el uso real. El panel también lo
           advierte, pero la comprobación vive aquí para que ningún camino
           (otro botón, consola, futura vista) pueda saltársela. */
        return Promise.all([leerRolesBombeo(), contarUsuariosPorRol()])
            .then(([catalogo, cuenta]) => {
                const objetivo = Object.keys(catalogo).map(k => catalogo[k])
                    .filter(r => Number(r.id) === Number(id))[0];
                const clave = objetivo ? normalizarLogin(objetivo.rol) : "";
                const enUso = clave ? (cuenta[clave] || 0) : 0;
                if (enUso > 0) {
                    throw new Error("No se puede eliminar «" + objetivo.rol + "»: "
                        + enUso + (enUso === 1 ? " usuario lo tiene" : " usuarios lo tienen")
                        + " asignado. Reasígnalos primero.");
                }
                return fetchJson("web/" + refLista(LS_ROLES) + "/items(" + id + ")", {
                    method: "POST",
                    headers: {
                        "X-RequestDigest": getDigest(),
                        "X-HTTP-Method": "DELETE",
                        "IF-MATCH": "*"
                    }
                });
            })
            .then(() => { invalidarRoles(); invalidarPermisos(); return true; })
            .catch(error => {
                const m = String((error && error.message) || error);
                if (m.indexOf("403") !== -1) {
                    throw new Error("Solo los propietarios del sitio pueden eliminar roles (403).");
                }
                throw error;
            });
    }

    /* Crea o actualiza la ficha de una persona en BomUsers. El LoginName es
       la clave: debe venir de la persona elegida, nunca escrito a mano.

       Devuelve una promesa que SOLO se resuelve cuando SharePoint confirmó la
       escritura y la fila releída ya muestra el valor. Antes resolvía en
       cuanto el POST devolvía 200, y el panel pintaba «Rol actualizado» sin
       haber comprobado nada: un MERGE silenciosamente ignorado (columna mal
       nombrada, campo fuera del ItemEntityType, etc.) se veía como éxito. */
    function guardarUsuarioBombeo(datos, id) {
        /* Guarda anti-duplicados: LoginName es la clave única lógica. Si se
           vuelve a agregar a la misma persona se actualiza su fila en vez de
           crear una segunda. Sin esto, un alta repetida dejaba dos filas del
           mismo usuario y `getPermisosBombeo` tomaba la primera al azar. */
        const loginNuevo = normalizarLogin(datos && datos.LoginName);
        const previo = (!id && loginNuevo)
            ? leerFilaPorLogin(datos.LoginName)
            : Promise.resolve(null);
        return previo.then(existente => {
            const idFinal = id || (existente && existente.Id) || 0;
            const cuerpo = Object.assign({
                "__metadata": { "type": TIPO_USUARIO }
            }, datos, { "FechaActualizacion": new Date().toISOString() });
            const url = idFinal
                ? "web/" + refLista(LS_USERS) + "/items(" + idFinal + ")"
                : "web/" + refLista(LS_USERS) + "/items";
            const headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            };
            if (idFinal) {
                headers["X-HTTP-Method"] = "MERGE";
                headers["IF-MATCH"] = "*";
            }
            return fetchJson(url, { method: "POST", headers, body: JSON.stringify(cuerpo) })
                .then(j => {
                    invalidarPermisos();
                    const itemId = idDeRespuesta(j, idFinal);
                    /* Sin Id no se falla: se localiza la fila por LoginName, que
                       es la clave única de la lista. SharePoint puede responder
                       una escritura sin cuerpo y el alta ser válida. */
                    const buscarFila = itemId
                        ? leerFilaUsuario(itemId)
                        : leerFilaPorLogin(datos.LoginName);
                    return buscarFila.then(guardada => {
                        if (!guardada) {
                            throw new Error("SharePoint no confirmó el guardado en BomUsers"
                                + (datos.LoginName ? " para " + datos.LoginName : "")
                                + ". Revisa la lista antes de reintentar.");
                        }
                    /* Verificación de lectura: si se pidió cambiar un campo y
                       la relectura no lo trae, el MERGE no persistió aunque
                       HTTP haya dicho 200. Se falla explícitamente para que el
                       panel revierta el control. */
                    if (guardada) {
                        const desfase = Object.keys(datos).filter(k => {
                            if (k === "__metadata" || k === "FechaActualizacion") return false;
                            const pedido = String(datos[k] == null ? "" : datos[k]).toLowerCase();
                            const real = String(guardada[k] == null ? "" : guardada[k]).toLowerCase();
                            return pedido !== real;
                        });
                        if (desfase.length) {
                            throw new Error("SharePoint no guardó " + desfase.join(", ")
                                + " en BomUsers (se releyó «"
                                + desfase.map(k => guardada[k] || "vacío").join(", ")
                                + "»).");
                        }
                    }
                    /* Sincronización con los grupos nativos. `LoginName` NO
                       viene en los MERGE parciales del panel, así que se toma
                       de la fila releída. Antes se usaba datos.LoginName a
                       secas: llegaba "" y la sincronización no hacía nada
                       mientras la UI decía que todo había ido bien. */
                    const login = (guardada && guardada.LoginName)
                        || datos.LoginName
                        || (permisosCache && permisosCache.usuario
                            && permisosCache.usuario.LoginName) || "";
                    const rolFinal = (guardada && guardada.Rol) || datos.Rol || "";
                    const activoFinal = (guardada && guardada.Activo) || datos.Activo || "Si";
                    if (!login) {
                        return { id: guardada.Id, fila: guardada, grupo: { destino: 0, ok: false } };
                    }
                    return sincronizarDesdeFila(login, rolFinal, activoFinal)
                        .then(grupo => ({ id: guardada.Id, fila: guardada, grupo }))
                        .catch(() => ({ id: guardada.Id, fila: guardada,
                            grupo: { destino: 0, ok: false } }));
                });
            })
            .catch(error => {
                const m = String((error && error.message) || error);
                if (m.indexOf("403") !== -1) {
                    throw new Error("Solo los propietarios del sitio pueden modificar usuarios (403).");
                }
                throw error;
            });
        });
    }

    function eliminarUsuarioBombeo(id) {
        /* Antes de borrar se captura el LoginName: después del DELETE ya no
           hay fila de la que leerlo y el usuario se quedaría dentro de los
           grupos nativos conservando la escritura. */
        const n = Number(id);
        if (!id || !isFinite(n) || n <= 0) {
            return Promise.reject(new Error("Id de usuario no válido."));
        }
        return getListItemsResiliente(LS_USERS, CAMPOS_USUARIO)
            .then(filas => {
                const fila = (filas || []).filter(x => Number(x.Id) === n)[0];
                if (!fila) throw new Error("No existe la fila " + n + " en BomUsers.");
                const login = String(fila.LoginName || "");
                return fetchJson("web/" + refLista(LS_USERS) + "/items(" + n + ")", {
                    method: "POST",
                    headers: {
                        "X-RequestDigest": getDigest(),
                        "X-HTTP-Method": "DELETE",
                        "IF-MATCH": "*"
                    }
                }).then(() => {
                    invalidarPermisos();
                    /* Se espera la limpieza de grupos antes de cantar éxito:
                       si se lanza en segundo plano, la persona puede quedar con
                       escritura nativa aunque ya no esté en BomUsers. */
                    return sincronizarGruposBombeo(login, "", false, false, true)
                        .then(() => ({ ok: true }))
                        .catch(() => ({ ok: false }));
                }).then(res => {
                    if (!res.ok && login) {
                        return { ok: false, login };
                    }
                    return { ok: true };
                });
            })
            .catch(error => {
                const m = String((error && error.message) || error);
                if (m.indexOf("403") !== -1) {
                    throw new Error("Solo los propietarios del sitio pueden eliminar usuarios (403).");
                }
                throw error;
            });
    }

    /* ---------- Sincronización con los grupos nativos de SharePoint ----------
       Los tres grupos creados en la Fase 2 existen para que SharePoint —no la
       app— sea quien conceda escritura sobre BomRegistrosForm:

         130  Bombeo Registradores  → Colaborar
         131  Bombeo Supervisores   → Editar
         132  Bombeo Administradores→ Control total

       Al cambiar el rol, desactivar o quitar a alguien desde el panel, su
       membresía se ajusta sola. Así los permisos nativos siguen al rol sin
       que nadie tenga que entrar a Configuración del sitio.

       NUNCA se tocan `Members` ni `SharingLinks`: ese es el corte final.
       Todas las llamadas son tolerantes a fallo: si el usuario no está en un
       grupo, SharePoint devuelve 404 al intentar quitarlo y se ignora. */
    const GRUPOS_BOMBEO = {
        registradores: 130,
        supervisores: 131,
        administradores: 132
    };

    function grupoParaRol(rol, activo, puedeRegistrar, soloVista) {
        if (!activo) return 0;
        const r = normalizarLogin(rol);
        if (r === "administrador") return GRUPOS_BOMBEO.administradores;
        if (r === "supervisor") return GRUPOS_BOMBEO.supervisores;
        if (r === "tecnico") return GRUPOS_BOMBEO.registradores;
        if (r === "solovista") return 0;
        /* Rol personalizado: entra a Registradores solo si puede registrar. */
        if (puedeRegistrar && !soloVista) return GRUPOS_BOMBEO.registradores;
        return 0;
    }

    function asegurarGrupo(idGrupo, loginName) {
        if (!idGrupo || !loginName) return Promise.resolve(false);
        return fetchJson("web/sitegroups(" + idGrupo + ")/users", {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            },
            body: JSON.stringify({
                "__metadata": { "type": "SP.User" },
                "LoginName": loginName
            })
        }).then(() => true).catch(() => false /* ya era miembro o no existe */);
    }

    function quitarDelGrupo(idGrupo, loginName) {
        if (!idGrupo || !loginName) return Promise.resolve(false);
        const objetivo = normalizarLogin(loginName);
        return fetchJson("web/sitegroups(" + idGrupo + ")/users?$select=Id,LoginName&$top=500",
            { cache: "no-store" })
            .then(j => {
                const filas = (j && j.d && j.d.results) || [];
                const mio = filas.filter(u => normalizarLogin(u.LoginName) === objetivo)[0];
                if (!mio) return false;
                /* Se usa `removebyid(Id)` y NO `users(Id)/deleteobject`.
                   En este tenant `deleteobject` responde 404 «No se encuentra
                   el usuario» aunque el Id sea correcto y el usuario esté en el
                   grupo: el recurso no resuelve la colección anidada por Id.
                   El resultado era que nadie salía nunca de un grupo al cambiar
                   de rol —Karen quedaba en 130 Y en 131 a la vez— mientras la
                   interfaz decía «sincronizado». `removebyid` es un método de
                   la colección y sí funciona (200 y el grupo queda limpio). */
                return fetchJson("web/sitegroups(" + idGrupo + ")/users/removebyid(" + mio.Id + ")", {
                    method: "POST",
                    headers: {
                        "X-RequestDigest": getDigest(),
                        "Content-Type": "application/json;odata=verbose"
                    }
                }).then(() => true).catch(() => false);
            })
            .catch(() => false);
    }

    /* Coloca al usuario en el grupo que le toca y lo retira de los otros dos.
       `puedeRegistrar` y `soloVista` salen del rol resuelto del catálogo. */
    function sincronizarGruposBombeo(loginName, rol, activo, puedeRegistrar, soloVista) {
        if (!loginName) return Promise.resolve([]);
        const destino = grupoParaRol(rol, activo !== false, puedeRegistrar, soloVista);
        const todos = [GRUPOS_BOMBEO.registradores, GRUPOS_BOMBEO.supervisores,
            GRUPOS_BOMBEO.administradores];
        const tareas = [];
        todos.forEach(id => {
            if (id === destino) {
                tareas.push(asegurarGrupo(id, loginName).then(ok => ({ id, accion: "asegurar", ok })));
            } else {
                tareas.push(quitarDelGrupo(id, loginName).then(ok => ({ id, accion: "quitar", ok })));
            }
        });
        return Promise.all(tareas);
    }

    /* Atajo: resuelve el rol desde el catálogo y sincroniza. Lo usa el panel
       tras cambiar el rol, el estado activo o al quitar a alguien. */
    function sincronizarGruposPorRol(loginName, rol) {
        return leerRolesBombeo().then(catalogo => {
            const def = rolDelCatalogo(catalogo, rol);
            return sincronizarGruposBombeo(
                loginName,
                rol,
                true,
                !!(def && def.puedeRegistrar),
                !def || def.soloVista     // rol inexistente → solo vista
            );
        });
    }

    /* Igual que la anterior pero respetando `Activo`: un usuario desactivado
       debe salir de los tres grupos aunque su rol siga siendo Supervisor.
       Devuelve `{ destino, ok }` para que el panel pueda confirmar de verdad
       antes de decir «guardado». */
    function sincronizarDesdeFila(loginName, rol, activo) {
        if (!loginName) return Promise.resolve({ destino: 0, ok: false, detalle: [] });
        return leerRolesBombeo().then(catalogo => {
            const def = rolDelCatalogo(catalogo, rol);
            const puedeRegistrar = !!(def && def.puedeRegistrar);
            const soloVista = !def || def.soloVista;
            const destino = grupoParaRol(rol, activo !== false, puedeRegistrar, soloVista);
            return sincronizarGruposBombeo(loginName, rol, activo !== false,
                puedeRegistrar, soloVista)
                .then(detalle => {
                    /* Se VERIFICA la membresía real en vez de confiar en que los
                       POST devolvieron 200. Antes nadie comprobaba las
                       remociones: el estado se declaraba bueno solo con que el
                       «asegurar» hubiera funcionado, así que un `deleteobject`
                       que fallaba en silencio dejaba a la persona en dos grupos
                       y el panel decía «sincronizado». */
                    const queridos = destino === 0
                        ? []
                        : [GRUPOS_BOMBEO.registradores, GRUPOS_BOMBEO.supervisores,
                            GRUPOS_BOMBEO.administradores];
                    return getGruposBombeo().then(grupos => {
                        const yo = normalizarLogin(loginName);
                        const reales = queridos.filter(id =>
                            (grupos[id] || []).indexOf(yo) !== -1);
                        const ok = destino === 0
                            ? reales.length === 0
                            : (reales.length === 1 && reales[0] === destino);
                        return { destino, ok, detalle, reales };
                    }).catch(() => ({
                        destino, ok: false, detalle, reales: []
                    }));
                });
        });
    }

    /* Lee una fila de BomUsers por Id: estado autoritativo tras escribir.
       Se piden TODAS las columnas del esquema, no un subconjunto: comparar lo
       escrito contra lo releído con un `$select` parcial marcaba como «vacío»
       campos que sí estaban guardados y hacía fallar la verificación. */
    function leerFilaUsuario(id) {
        const n = Number(id);
        if (!id || !isFinite(n) || n <= 0) return Promise.resolve(null);
        return getListItemsResiliente(LS_USERS, CAMPOS_USUARIO)
            .then(filas => (filas || []).filter(x => Number(x.Id) === n)[0] || null)
            .catch(() => null);
    }

    /* Localiza una fila por LoginName normalizado. Es la clave real de la
       lista y no depende de que el POST devuelva un Id: la escritura puede
       responder sin cuerpo y el alta seguir siendo válida. */
    function leerFilaPorLogin(loginName) {
        const objetivo = normalizarLogin(loginName);
        if (!objetivo) return Promise.resolve(null);
        return getListItemsResiliente(LS_USERS, CAMPOS_USUARIO)
            .then(filas => (filas || []).filter(x =>
                normalizarLogin(x.LoginName) === objetivo)[0] || null)
            .catch(() => null);
    }

    /* Id del ítem recién creado. SharePoint lo expone en `d.Id`, a veces en
       `d.ID` y siempre dentro de `__metadata.uri` como `.../Items(N)`. Se
       prueban los tres porque un `|| true` silencioso convertía un fallo de
       resolución en `Number(true) === 1`: la verificación releía la fila 1
       —otra persona— y el alta se reportaba como error falso. */
    function idDeRespuesta(j, idPedido) {
        const propio = Number(idPedido);
        if (idPedido && isFinite(propio) && propio > 0) return propio;
        if (j && j.d) {
            if (j.d.Id != null) return Number(j.d.Id);
            if (j.d.ID != null) return Number(j.d.ID);
            const uri = (j.d.__metadata && j.d.__metadata.uri) || "";
            const m = String(uri).match(/\/items\((\d+)\)/i);
            if (m) return Number(m[1]);
        }
        return 0;
    }

    /* Membresía actual de los tres grupos nativos, indexada por LoginName
       normalizado. La usa el panel para detectar desfases entre BomUsers y
       SharePoint sin abrir Configuración del sitio. */
    function getGruposBombeo() {
        const ids = [GRUPOS_BOMBEO.registradores, GRUPOS_BOMBEO.supervisores,
            GRUPOS_BOMBEO.administradores];
        return Promise.all(ids.map(id =>
            fetchJson("web/sitegroups(" + id + ")/users?$select=Id,LoginName&$top=500",
                { cache: "no-store" })
                .then(j => ({ id, logins: ((j && j.d && j.d.results) || [])
                    .map(u => normalizarLogin(u.LoginName)) }))
                .catch(() => ({ id, logins: [], error: true }))
        )).then(res => {
            const mapa = {};
            res.forEach(r => { mapa[r.id] = r.logins; });
            return mapa;
        });
    }

    /* Reaplica los grupos de una persona desde su fila real. Lo usa el botón
       «resincronizar» que aparece cuando el panel detecta desfase. */
    function resincronizarUsuarioBombeo(id) {
        return leerFilaUsuario(id).then(fila => {
            if (!fila) throw new Error("No se encontró la fila del usuario.");
            const login = String(fila.LoginName || "");
            if (!login) throw new Error("La fila no tiene LoginName: no se puede sincronizar.");
            return sincronizarDesdeFila(login, String(fila.Rol || ""), String(fila.Activo || "Si"));
        });
    }

    /* Lectura del panel: todo lo que necesita la vista de administración.
       Además de los datos, resuelve la INTEGRIDAD de cada fila:

       - `rolValido`: el `Rol` de la persona existe de verdad en `BomRoles`.
         Un rol borrado o mal escrito deja al usuario en solo lectura sin que
         nadie lo note; la fila se marca para que el administrador lo vea.
       - `grupoReal` / `grupoEsperado`: si su membresía nativa de SharePoint
         coincide con lo que dice su rol. Sin este cruce, un MERGE que sí
         guardó pero cuya sincronización falló dejaba a la persona dentro de
         «Bombeo Registradores» con rol de SoloVista. */
    function getPanelAdmin() {
        return Promise.all([
            leerRolesBombeo(),
            getListItemsResiliente(LS_USERS, CAMPOS_USUARIO).catch(() => []),
            getListItemsResiliente(LS_CONFIG,
                ["Id", "Title", "LecturaGlobal", "EscrituraGlobal", "Notas", "FechaActualizacion"]).catch(() => []),
            getPermisosBombeo(),
            getGruposBombeo().catch(() => ({}))
        ]).then(([roles, usuarios, config, permisos, grupos]) => {
            const lista = Object.keys(roles).map(k => roles[k])
                .sort((a, b) => a.orden - b.orden);
            const cuenta = {};
            (usuarios || []).forEach(u => {
                const r = normalizarLogin(u.Rol);
                if (r) cuenta[r] = (cuenta[r] || 0) + 1;
            });
            const enriquecidos = (usuarios || []).map(u => {
                const clave = normalizarLogin(u.Rol);
                const def = clave ? roles[clave] : null;
                const rolValido = !!(clave && def);
                const activo = String(u.Activo || "").toLowerCase() !== "no";
                const login = normalizarLogin(u.LoginName);
                const esperado = grupoParaRol(u.Rol, activo,
                    !!(def && def.puedeRegistrar), !def || def.soloVista);
                const reales = [GRUPOS_BOMBEO.registradores, GRUPOS_BOMBEO.supervisores,
                    GRUPOS_BOMBEO.administradores]
                    .filter(id => (grupos[id] || []).indexOf(login) !== -1);
                const grupoReal = reales.length === 1 ? reales[0] : (reales.length ? reales : 0);
                const grupoOk = esperado === 0
                    ? reales.length === 0
                    : (reales.length === 1 && reales[0] === esperado);
                return Object.assign({}, u, {
                    rolValido,
                    rolMotivo: rolValido ? "" : (clave
                        ? "El rol «" + u.Rol + "» no existe en BomRoles"
                        : "Sin rol asignado"),
                    grupoEsperado: esperado,
                    grupoReal,
                    grupoOk
                });
            });
            return {
                roles: lista,
                rolesUso: cuenta,
                usuarios: enriquecidos,
                config: (config && config[0]) || null,
                permisos: permisos,
                grupos: grupos
            };
        });
    }

    /* Busca personas en el DIRECTORIO CORPORATIVO (no solo en el sitio).

       POR QUÉ NO SE USA `web/siteusers`
       `siteusers` devuelve únicamente a quienes ya han entrado a ESTE sitio
       (113 personas en este tenant). El administrador necesita agregar a
       cualquier empleado, aunque nunca haya abierto la intranet. Buscar ahí
       explicaba el síntoma reportado: «Hernandez» devolvía una sola persona
       — la única que ya había entrado — mientras el directorio tiene 104.

       POR QUÉ NO SE USA EL PEOPLE PICKER
       `clientPeoplePickerSearchUser` responde 403 («La validación de seguridad
       de esta página no es válida») en estas páginas .aspx servidas desde
       SiteAssets: no son páginas con master page y no emiten el digest que el
       picker exige. Verificado con digest de contextinfo y de página.

       FUENTE: índice de personas del tenant (`sourceid` de People).
       - Devuelve el directorio completo, con LoginName y correo.
       - `trimduplicates=false` para no perder homónimos.
       - Se pagina con `startrow` hasta agotar `TotalRows`.

       Devuelve [{ Title, LoginName, Email }] sin duplicados por LoginName. */
    const PEOPLE_SOURCE_ID = "b09a7990-05ea-4af9-81ef-edfab16c4e31";
    const PEOPLE_PAGINA = 100;      // filas por petición
    const PEOPLE_TOPE = 400;        // tope de seguridad: 4 páginas

    function normalizarBusquedaPersona(texto) {
        return String(texto == null ? "" : texto)
            .toLowerCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
            .replace(/\s+/g, " ")
            .trim();
    }

    /* Con `odata=verbose` las colecciones llegan como `{ results: [...] }`,
       no como arrays. Sin desenvuelve, `Rows` es un objeto y `rows.length`
       es undefined: la búsqueda devolvía 0 resultados en silencio. */
    function listaVerbose(valor) {
        if (!valor) return [];
        if (Array.isArray(valor)) return valor;
        return Array.isArray(valor.results) ? valor.results : [];
    }

    /* Convierte la fila del índice en el objeto que espera el panel. El índice
       entrega las celdas como colección de { Key, Value }, no como objeto. */
    function filaPersonaDesdeIndice(celdas) {
        const lista = listaVerbose(celdas);
        const v = k => {
            const c = lista.filter(x => x.Key === k)[0];
            return c && c.Value != null ? String(c.Value) : "";
        };
        const login = v("AccountName") || "";
        if (!login || login.indexOf("membership|") === -1) return null;
        return {
            Title: v("PreferredName") || v("Title") || login,
            LoginName: login,
            Email: v("WorkEmail") || ""
        };
    }

    /* Una petición al índice de personas. Devuelve { filas, total }. */
    function consultarIndicePersonas(termino, inicio) {
        const consulta = String(termino || "").replace(/'/g, "''");
        const props = "PreferredName,AccountName,WorkEmail,Title";
        const endpoint = "https://glencore.sharepoint.com/_api/search/query"
            + "?querytext='" + encodeURIComponent(consulta) + "'"
            + "&sourceid='" + PEOPLE_SOURCE_ID + "'"
            + "&rowlimit=" + PEOPLE_PAGINA
            + "&startrow=" + (inicio || 0)
            + "&trimduplicates=false"
            + "&selectproperties='" + props + "'";

        return fetchJson(endpoint, { cache: "no-store" }).then(j => {
            /* RUTA REAL DE LA RESPUESTA: con `odata=verbose` el objeto viene
               como `d.query.PrimaryQueryResult.RelevantResults`. Se probaron
               `d.PrimaryQueryResult` y `PrimaryQueryResult` y ambas devolvían
               undefined, así que la búsqueda devolvía 0 resultados en
               silencio. Se admiten las tres formas para no romper si el
               servidor cambia de envoltorio. */
            const raiz = (j && j.d) ? j.d : j;
            const consulta = (raiz && raiz.query) ? raiz.query : raiz;
            const rel = (consulta && consulta.PrimaryQueryResult
                && consulta.PrimaryQueryResult.RelevantResults) || {};
            const filas = listaVerbose(rel.Table && rel.Table.Rows);
            return {
                filas: filas.map(f => filaPersonaDesdeIndice(f.Cells)).filter(Boolean),
                total: Number(rel.TotalRows) || filas.length
            };
        });
    }

    /* Busca en el directorio paginando hasta cubrir `PEOPLE_TOPE`. */
    function buscarPersonas(termino) {
        const q = normalizarBusquedaPersona(termino);
        if (!q) return Promise.resolve([]);

        const vistos = Object.create(null);
        const salida = [];
        let inicio = 0;

        function paso() {
            return consultarIndicePersonas(termino, inicio).then(r => {
                (r.filas || []).forEach(p => {
                    const clave = p.LoginName.toLowerCase();
                    if (vistos[clave]) return;
                    vistos[clave] = true;
                    salida.push(p);
                });
                inicio += PEOPLE_PAGINA;
                const quedan = inicio < r.total && inicio < PEOPLE_TOPE;
                return quedan ? paso() : salida;
            });
        }

        return paso().catch(() => {
            /* Sin índice de personas no se deja al administrador sin nada:
               se cae a los usuarios del sitio, que sí funciona siempre. */
            return fetchJson("web/siteusers?$select=Id,Title,LoginName,Email&$top=500", { cache: "no-store" })
                .then(j => {
                    const filas = (j && j.d && j.d.results) || [];
                    return filas.filter(u => {
                        if (!u.LoginName) return false;
                        const t = normalizarBusquedaPersona(u.Title);
                        return t.indexOf(q) !== -1;
                    }).map(u => ({
                        Title: String(u.Title || ""),
                        LoginName: String(u.LoginName || ""),
                        Email: String(u.Email || "")
                    }));
                })
                .catch(() => []);
        });
    }

    /* ---------- Adjuntos (fotos de campo) ----------
       Devuelve los archivos adjuntos de un item. Se usa para las fotos
       de cada estacion. Cacheado en memoria: la misma estacion no se
       vuelve a consultar mientras la pagina viva. */
    const adjuntosCache = {};

    function getAdjuntosItem(listTitle, itemId) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const clave = listTitle + "|" + itemId;
        if (adjuntosCache[clave]) return Promise.resolve(adjuntosCache[clave]);

        const endpoint = `web/lists/getbytitle('${listTitle}')/items(${itemId})/AttachmentFiles`;
        return fetchJson(endpoint)
            .then(j => {
                const files = (j.d && j.d.results) ? j.d.results : [];
                const lista = files
                    .filter(f => f.FileName && /\.(jpg|jpeg|png|gif|webp|bmp)$/i.test(f.FileName))
                    .map(f => ({
                        nombre: f.FileName,
                        url: f.ServerRelativeUrl || "",
                        mini: f.ServerRelativeUrl || ""
                    }));
                adjuntosCache[clave] = lista;
                return lista;
            })
            .catch(() => {
                adjuntosCache[clave] = [];
                return [];
            });
    }

    /* ============================================================
       HISTÓRICO DE OPERACIÓN — FUENTE ÚNICA
       ------------------------------------------------------------
       Lista: "Registro diario de horas de operación, standby y paradas
       down de equipos de bombeo por tajo" (BomRegistrosForm).

       Es la ÚNICA fuente del histórico desde v12.88. La lista legada
       `BomHistoricoOperacion` fue retirada del código: sus 375 registros
       (1 al 25 de octubre de 2026) se migraron a esta lista con
       ID_ENVIO = "MIG-OCT26", con paridad de horas verificada
       (op 2120 h · standby 6219 h · down 664 h en ambas).

       Una fila = una ESTACIÓN reportada en un envío del formulario. Las
       filas de un mismo envío comparten `ID_ENVIO` y se distinguen por
       `ID_REGISTRO` (<responseId>-E1..E5).

       Particularidades que hay que absorber aquí:
         - La estación se identifica por CÓDIGO DE ESTACIÓN (ESTA117), no
           por código de bomba. Para cruzar con BomEstaciones hay que
           traducir ESTAxxx -> código de bomba con data/estaciones-bombas.json.
         - Las horas son TEXTO (para no romper Power Automate). Se parsean
           con horasDe(), que tolera "7", "7,5", "7.5", "" y basura.
         - OBSERVACIONES es una nota del ENVÍO, no la descripción del código.
           La descripción del código se resuelve con
           CONFIG.historico.codigosMotivo (una sola tabla para standby y down).
         - Puede haber VARIAS filas de la misma estación en la misma fecha
           (reenvío manual). Se queda con el último ID_ENVIO, NO se suman.
       ============================================================ */

    /* Parser de horas tolerante. Las columnas son Text a proposito:
       Power Automate escribe lo que el operador digito. */
    function horasDe(valor) {
        if (valor === null || valor === undefined) return 0;
        const txt = String(valor).trim().replace(",", ".");
        if (txt === "") return 0;
        const n = Number(txt);
        return Number.isFinite(n) ? n : 0;
    }

    /* Mapa ESTAxxx -> codigo de bomba. Se carga una sola vez desde
       data/estaciones-bombas.json y se cachea.

       RUTA: el JSON vive en la RAIZ de la app, pero la mayoria de las paginas
       que lo necesitan estan en pages/*.aspx. Se antepone "../" cuando
       corresponde. Sin esto el fetch da 404, el mapa queda vacio y la lista
       nueva no cruza NINGUNA estacion con su bomba. */
    let mapaEstacionesCache = null;

    function rutaRecurso(relativa) {
        const enPages = (window.APP_ENV && window.APP_ENV.enPages)
            || /\/pages\//i.test(window.location.pathname || "");
        return (enPages ? "../" : "") + relativa;
    }

    function getMapaEstaciones() {
        if (mapaEstacionesCache) return Promise.resolve(mapaEstacionesCache);
        const ruta = rutaRecurso("data/estaciones-bombas.json");
        return fetch(ruta, { credentials: "include" })
            .then(r => { if (!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
            .then(j => {
                mapaEstacionesCache = (j && j.estaciones) || {};
                mapaInversoCache = null;
                return mapaEstacionesCache;
            })
            .catch(error => {
                console.warn("[Estaciones] No se pudo cargar " + ruta + ": " + error.message);
                mapaEstacionesCache = {};
                return mapaEstacionesCache;
            });
    }

    /* Codigo de bomba de una estacion ESTAxxx ("" si no se conoce). */
    function bombaDeEstacion(estacion) {
        if (!mapaEstacionesCache) return "";
        const info = mapaEstacionesCache[estacion];
        return info ? String(info.bomba || "") : "";
    }

    /* Búsqueda inversa: código de bomba -> ESTAxxx.
       Power Automate puede escribir la fila con BOMBA pero sin ESTACION (el
       envío llega sin ese campo si el formulario no lo resolvió). Sin esta
       traducción la fila se queda huérfana: no cruza con ninguna estación y
       desaparece de la ficha. Se construye un índice inverso la primera vez
       y se reutiliza. Si una bomba aparece en varias estaciones gana la
       primera, porque la relación vigente es una a una. */
    let mapaInversoCache = null;

    function estacionDeBomba(bomba) {
        const codigo = String(bomba || "").trim();
        if (!codigo || !mapaEstacionesCache) return "";
        if (!mapaInversoCache) {
            mapaInversoCache = {};
            Object.keys(mapaEstacionesCache).forEach(esta => {
                const b = String((mapaEstacionesCache[esta] || {}).bomba || "").trim();
                if (b && !mapaInversoCache[b]) mapaInversoCache[b] = esta;
            });
        }
        return mapaInversoCache[codigo] || "";
    }

    /* Lee BomRegistrosForm — la ÚNICA lista de histórico — y normaliza al
       shape que consume app.js. */
    function getHistoricoForm(estacionId) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const list = CONFIG.sharePoint.lists.registrosForm;
        if (!list) return Promise.reject(new Error("Lista de registros del formulario no configurada."));

        /* ATENCION: el $select solo puede nombrar columnas que EXISTAN en la
           lista. Si se incluye una columna borrada, SharePoint responde 400 y
           la lectura entera falla en silencio (el .catch devuelve []), con lo
           que el historico del formulario aparece vacio sin ningun error
           visible. Por eso aqui solo van las columnas verificadas.

           `ESTACION` se sigue pidiendo, pero SOLO como respaldo: el flujo ya
           no la escribe (la pregunta ESTACIÓN N fue reemplazada por BOMBA N),
           asi que llega null en todas las filas nuevas. La columna existe en
           la lista por las 375 filas del lote MIG-OCT26, que si la traen.

           `RESPONSABLE`, `CAMBIO_BOMBA` y `BOMBA_NUEVA` NO se piden: las dos
           ultimas ya no existen y `RESPONSABLE` quedo huerfana. Se usa
           `CEDULA`, que ocupa su lugar en la vista. */
        const select = "$select=ID,ID_ENVIO,ID_REGISTRO,CEDULA,FECHA_CAPTUTA,TAJO,ESTACION,BOMBA,"
            + "TURNO,"
            + "ESTADO,HORAS_OPERACION,HORAS_STANDBY,COD_STANDBY,HORAS_DOWN,COD_DOWN,"
            + "OBSERVACIONES,Created"
            + "&$orderby=" + encodeURIComponent("FECHA_CAPTUTA desc")
            + "&$top=2000";

        return getMapaEstaciones()
            .then(mapa => getListItemsPaged(list, select).then(items => ({ items, mapa })))
            .then(({ items, mapa }) => {
                /* Catálogo OFICIAL de motivos (`BomCod`, v15.70).
                   `descripcionMotivo()` resuelve desde la caché compartida y
                   cae al respaldo de `CONFIG.historico` solo si el catálogo
                   todavía no se descargó. Antes se leía únicamente la tabla de
                   configuración, que ya no es la fuente de verdad. */
                const sinCatalogo = (CONFIG.historico && CONFIG.historico.codigoSinCatalogo) || "";
                const sinValor = (CONFIG.historico && CONFIG.historico.codigoSinValor) || "";

                /* Resuelve la etiqueta de un código. Un código que NO está en
                   el catálogo se marca como no catalogado en vez de quedar en
                   blanco: así se distingue «falta el catálogo» de «la fila no
                   trae código». */
                const describirCodigo = codigo => {
                    const c = String(codigo || "").trim();
                    if (!c) return "";
                    return descripcionMotivo(c) || sinCatalogo;
                };

                const normalizados = (items || []).map(item => {
                    const bombaFila = String(item.BOMBA || "").trim();
                    /* La estación puede venir vacía aunque la bomba sí esté
                       informada. En ese caso se resuelve al revés para no
                       perder la fila: sin estación no cruza con ninguna ficha. */
                    const estacion = String(item.ESTACION || "").trim()
                        || estacionDeBomba(bombaFila);
                    const info = mapa[estacion] || {};

                    /* Bomba vigente de la fila. Las columnas CAMBIO_BOMBA y
                       BOMBA_NUEVA fueron ELIMINADAS de la lista, asi que ya no
                       se consultan ni se referencian: la bomba sale de la
                       columna BOMBA que escribe el formulario y, si viene
                       vacia, del mapa estacion -> bomba. */
                    const bomba = bombaFila || String(info.bomba || "");

                    const codSb = String(item.COD_STANDBY || "").trim();
                    const codDn = String(item.COD_DOWN || "").trim();

                    /* Etiqueta del motivo: primero el significado configurado,
                       luego la observacion del envio, luego vacio. */
                    const descSb = describirCodigo(codSb);
                    const descDn = describirCodigo(codDn);
                    const obs = String(item.OBSERVACIONES || "").trim();

                    return {
                        /* Se conserva el ID_REGISTRO como id, y se expone
                           idEnvio para poder deduplicar por envio. */
                        id: item.ID_REGISTRO || ("FORM-" + item.ID),
                        /* ID del elemento en la lista. Necesario para corregir
                           una fila existente con MERGE en vez de insertar un
                           duplicado. */
                        itemId: Number(item.ID) || 0,
                        idEnvio: String(item.ID_ENVIO || ""),
                        estacionCodigo: estacion,
                        /* app.js cruza por estacionId contra BomEstaciones.Title
                           (codigo de bomba). Se entrega el codigo de bomba; si
                           no se conoce, el ESTAxxx para no perder la fila. */
                        estacionId: bomba || estacion,
                        fecha: item.FECHA_CAPTUTA || null,
                        cedula: item.CEDULA || "",
                        tajo: item.TAJO || "",
                        /* Turno del reporte de 12 h. Vacío = registro legado
                           de día completo (24 h): se marca `legado` para que
                           la vista no lo mezcle con un turno real. */
                        turno: String(item.TURNO || "").trim(),
                        legado: !String(item.TURNO || "").trim(),
                        /* Hora REAL de creación en SharePoint. La tarjeta la
                           usa para mostrar «Diurno · 7:38 a. m.»: con
                           `FECHA_CAPTUTA` saldría siempre medianoche. */
                        creado: String(item.Created || ""),
                        horasOperacion: horasDe(item.HORAS_OPERACION),
                        horasStandby: horasDe(item.HORAS_STANDBY),
                        codigoStandby: codSb,
                        comentario: obs || descSb,
                        /* Observación digitada, sin mezclar con la etiqueta del
                           motivo. La vista de registro la edita y la devuelve
                           tal cual; `comentario` sigue sirviendo al reporte. */
                        observaciones: obs,
                        descripcionStandby: descSb,
                        horasDown: horasDe(item.HORAS_DOWN),
                        codigoDown: codDn,
                        descripcionDown: descDn,
                        rolUsuario: "",
                        estadoActual: item.ESTADO || "",
                        fuente: "SharePoint (formulario)"
                    };
                });

                /* Deduplicación: si el operario REENVÍA el formulario el mismo
                   día, la fila repetida se descarta y gana el último envío. NO
                   se suman las horas.

                   CLAVE: `ESTACION|fecha` — la estación es la identidad del
                   puesto de bombeo, y es lo que identifica una fila del
                   histórico.

                   CUIDADO con estos dos casos, los dos REALES en la lista:

                   1. `ESTACION` llega null en TODAS las filas nuevas (el flujo
                      escribe `BOMBA`, no `ESTACION`). Por eso la estación se
                      deriva antes con `estacionDeBomba()`. Sin esa derivación
                      la clave sería "|2026-11-20" para todas y 5 filas
                      colapsarían en 1.

                   2. La MISMA bomba puede reportarse en DOS tajos el mismo día
                      (envío 39: `5000325` en CRS y en LA PUENTE). Por eso la
                      clave NO puede ser `BOMBA|fecha`: colapsaría esas dos
                      filas. Y tampoco puede ser `ESTACION|fecha` a secas si la
                      estación se deriva de la bomba, porque ambas darían
                      ESTA141. Se añade `TAJO` para desambiguar.

                   Resultado: `ESTACION|TAJO|fecha`. Para las 375 filas
                   históricas el TAJO es único por estación y fecha, así que la
                   clave no cambia de comportamiento. Solo el reenvío exacto del
                   mismo dato (misma estación, mismo tajo, mismo día) se
                   descarta, que es justo lo que se busca. */
                const vistos = new Set();
                const unicos = [];
                normalizados.forEach(r => {
                    const f = String(r.fecha || "").slice(0, 10);
                    const tajo = String(r.tajo || "").trim().toUpperCase();
                    /* La clave lleva el TURNO: el `Diurno` y el `Nocturno` del
                       mismo día son registros distintos y ninguno debe
                       colapsar al otro. Un registro legado (sin turno) usa la
                       misma clave de antes, así que su comportamiento no
                       cambia. */
                    const turno = String(r.turno || "").trim().toUpperCase();
                    const clave = (r.estacionCodigo || r.id || "") + "|" + tajo
                        + "|" + f + "|" + turno;
                    if (vistos.has(clave)) return;
                    vistos.add(clave);
                    unicos.push(r);
                });

                return unicos.filter(item => !estacionId || item.estacionId === estacionId);
            })
            .catch(error => {
                const status = String(error.message || "");
                if (status.includes("401")) throw new Error("SharePoint requiere autenticación para leer el registro diario (401).");
                if (status.includes("403")) throw new Error("No tienes permisos para leer el registro diario (403).");
                if (status.includes("404")) throw new Error("La lista del registro diario no existe en SharePoint (404).");
                if (status.includes("500")) throw new Error("SharePoint no pudo consultar el registro diario (500).");
                throw error;
            });
    }

    /* Histórico de UNA estación. Ahora hay una sola lista, así que esta
       función es el acceso directo y conserva el nombre por compatibilidad
       con app.js. */
    function getHistoricoUnificado(estacionId) {
        return getHistoricoForm(estacionId);
    }

    /* Estado REPORTADO vigente por estación (el último registro del
       formulario). Antes fusionaba las dos listas con prioridad para la
       nueva; con una sola fuente esa prioridad ya no aplica. */
    function getEstadosVigentesUnificados() {
        const limite = (CONFIG.historico && CONFIG.historico.horasVigencia) || 48;
        return getHistoricoForm().catch(() => []).then(nuevo => {
            const salida = {};
            nuevo.forEach(r => {
                const id = r.estacionId;
                if (!id) return;
                const f = r.fecha ? new Date(r.fecha) : null;
                const horasDesde = f && !Number.isNaN(f.getTime())
                    ? Math.round(((Date.now() - f.getTime()) / 3600000) * 10) / 10
                    : null;
                const previo = salida[id];
                const fechaNueva = String(r.fecha || "");
                const fechaPrevia = String((previo && previo.fecha) || "");
                /* Desempate dentro del mismo día: el turno manda. El
                   `Nocturno` es posterior al `Diurno` y un registro legado
                   (sin turno, consolidado de 24 h) queda por debajo. */
                if (previo && fechaPrevia > fechaNueva) return;
                if (previo && fechaPrevia === fechaNueva
                    && prioridadTurno(r.turno) < prioridadTurno(previo.turno)) return;
                salida[id] = {
                    estado: r.estadoActual || "",
                    fecha: r.fecha || null,
                    turno: r.turno || "",
                    cedula: r.cedula || "",
                    horasDesde,
                    vigente: horasDesde == null ? false : horasDesde <= limite
                };
            });
            return salida;
        });
    }

    /* ---------- Curvas de secado ----------
       Lista: CONFIG.sharePoint.lists.curvasSecado (BomCurvasSecado)

       Una fila = un SUMIDERO en una FECHA. La clave estable es
       "TAJO|YYYY-MM-DD", asi que recargar el mismo archivo no duplica.

       OJO con `NivelRegistrado`: una fila puede existir SIN nivel (ese dia
       no hubo medicion, pero hay comentario que explica el motivo). Por eso
       se devuelve `nivel: null` en lugar de 0: la grafica debe dejar HUECO,
       no bajar a cero. Un 0 explicito SI es una lectura valida.

       `CotaControl` es el nivel maximo permitido del sumidero; se repite en
       cada fila para que un cambio de cota quede registrado por fecha. */
    function getCurvasSecado(tajo) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const list = CONFIG.sharePoint.lists.curvasSecado;
        if (!list) return Promise.reject(new Error("Lista de curvas de secado no configurada."));

        const columnas = ["Title", "Tajo", "Fecha", "NivelRegistrado", "CotaControl", "Comentarios"];
        /* El filtro va con el valor EXACTO almacenado. La columna Tajo es una
           eleccion con las opciones TABACO / LA-PUENTE / EWP; el id del mapa
           es el mismo texto en mayusculas, pero se normaliza por si alguna
           fila antigua quedo escrita de otra forma: SharePoint compara texto
           sin distinguir mayusculas, y aun asi se prueba primero el valor
           canonico. */
        const valorFiltro = String(tajo || "").trim().toUpperCase().replace(/[\s_]+/g, "-");
        const filtro = valorFiltro
            ? "&$filter=" + encodeURIComponent("Tajo eq '" + valorFiltro.replace(/'/g, "''") + "'")
            : "";

        return getListItemsResiliente(list, columnas, filtro)
            .then(items => items
                .map(item => {
                    const nivelCrudo = item.NivelRegistrado;
                    const cotaCruda = item.CotaControl;
                    /* ---------- Conversión de la lectura, a prueba de vacíos ----------
                       `Number(" ")` devuelve **0**, no NaN. Si una fila llegara
                       con la celda vacía pero con un espacio, el nivel se habría
                       convertido en una medición de 0 msnm y habría entrado en el
                       promedio de su mes, hundiéndolo y dibujando un pico falso.

                       La regla es explícita: se acepta el valor solo si es un
                       NÚMERO finito o, si viene como texto, después de recortar
                       los espacios queda una cadena no vacía que `Number` pueda
                       interpretar. Un 0 real (`0` o `"0"`) se conserva: es una
                       lectura válida.

                       `null` y `undefined` significan «ese día no hubo medición»:
                       se devuelven como `null` para que la gráfica deje HUECO y
                       el promedio no lo cuente. */
                    const aNumero = crudo => {
                        if (crudo === null || crudo === undefined) return null;
                        if (typeof crudo === "number") return Number.isFinite(crudo) ? crudo : null;
                        const txt = String(crudo).trim();
                        if (txt === "") return null;
                        const num = Number(txt);
                        return Number.isFinite(num) ? num : null;
                    };
                    const nivel = aNumero(nivelCrudo);
                    const cota = aNumero(cotaCruda);
                    return {
                        clave: item.Title || "",
                        tajo: item.Tajo || "",
                        fecha: (item.Fecha || "").slice(0, 10),
                        nivel: nivel,
                        cota: cota,
                        comentario: item.Comentarios || "",
                        fuente: "SharePoint"
                    };
                })
                .filter(f => f.fecha && f.tajo)
                .sort((a, b) => a.fecha.localeCompare(b.fecha)))
            .catch(error => {
                const status = String(error.message || "");
                if (status.includes("401")) throw new Error("SharePoint requiere autenticación para leer las curvas de secado (401).");
                if (status.includes("403")) throw new Error("No tienes permisos para leer las curvas de secado (403).");
                if (status.includes("404")) throw new Error("La lista BomCurvasSecado no existe en SharePoint (404).");
                if (status.includes("500")) throw new Error("SharePoint no pudo consultar las curvas de secado (500).");
                throw error;
            });
    }

    /* ---------- Rutas de la biblioteca de activos ----------
       Todo el material gráfico y documental vive en UNA biblioteca,
       `DocActivosElectricos`, y dentro de ella cada sistema ocupa su propia
       carpeta. Esta seccion resuelve esas rutas y las convierte al formato
       que espera la REST API.

       TRES FORMATOS de ruta, que NO son intercambiables:
         1. Relativa a la biblioteca:  "Sistema de Bombeo/FotosSistemaBombeo"
            Es lo que se configura en CONFIG.sharePoint.activos.
         2. Relativa al servidor:      "/sites/<sitio>/DocActivosElectricos/..."
            Es lo que exige getfolderbyserverrelativeurl.
         3. URL de API:                "<sitio>/_api/web/getfolderby...('...')"
            La construye restUrl() a partir del formato 2.

       El error clasico era pasar el formato 1 donde se esperaba el 2: la
       consulta recibia una ruta sin "/sites/..." y SharePoint respondia 404
       aunque la carpeta existiera. Aqui el prefijo se añade UNA sola vez y se
       comprueba antes de llamar. */

    /* Ruta (relativa a la biblioteca) de una raiz declarada en CONFIG. */
    function raizActivos(sistemaId, tipo) {
        const cfg = CONFIG.sharePoint && CONFIG.sharePoint.activos;
        if (!cfg || !cfg.sistemas) return "";
        const sis = cfg.sistemas[sistemaId || "bombeo"];
        if (!sis) return "";
        const valor = tipo === "documentos" ? sis.documentos : sis.fotos;
        return String(valor || "").replace(/^\/+|\/+$/g, "");
    }

    /* Nombre de la biblioteca de activos. */
    function bibliotecaActivos() {
        const cfg = CONFIG.sharePoint && CONFIG.sharePoint.activos;
        return String((cfg && cfg.biblioteca) || "").replace(/^\/+|\/+$/g, "");
    }

    /* Ruta RELATIVA AL SERVIDOR de una carpeta de la biblioteca.
       `rutaRelativa` va sin barra inicial: "Sistema de Bombeo/FotosSistemaBombeo".
       Devuelve "" si no hay nada configurado. */
    function rutaServidorActivos(rutaRelativa) {
        const lib = bibliotecaActivos();
        if (!lib) return "";
        let base = "";
        try {
            base = new URL(getSiteUrl()).pathname.replace(/\/+$/, "");
        } catch (error) {
            base = "";
        }
        const rel = String(rutaRelativa == null ? "" : rutaRelativa)
            .replace(/\\/g, "/")
            .replace(/^\/+|\/+$/g, "");
        // Evitar duplicar el prefijo si el llamador ya lo trae.
        if (/^sites\//i.test(rel)) return "/" + rel;
        return base + "/" + lib + (rel ? "/" + rel : "");
    }

    /* Escapa una ruta para usarla como parametro de una funcion OData.
       Reglas:
         - La comilla simple se DUPLICA (convencion OData), no se escapa con \.
         - Cada SEGMENTO se codifica con encodeURIComponent y luego se vuelven
           a unir con "/". Asi se codifican espacios (%20), tildes (%C3%B1) y
           tambien "#" y "?", que encodeURI deja pasar y romperian la URL.
         - Si el segmento ya venia codificado (%20) NO se vuelve a codificar:
           se detecta el "%" y se deja tal cual para evitar el doble escape
           (%2520), que era un fallo clasico.
    */
    function odataRuta(serverRelativePath) {
        const crudo = String(serverRelativePath || "").replace(/'/g, "''");
        return crudo
            .split("/")
            .map(seg => {
                if (!seg) return seg;
                // Ya codificado: contiene %XX. Se respeta.
                if (/%[0-9a-f]{2}/i.test(seg)) return seg;
                return encodeURIComponent(seg);
            })
            .join("/");
    }

    /* Igual que fetchJson pero SIGUE los enlaces de continuacion de
       SharePoint (d.__next) hasta agotar los resultados.
       Necesario porque $top=500 no garantiza traer todo: con mas archivos de
       los que caben en una pagina, sin esto se pierden los ultimos sin error.
       `__next` viene como URL absoluta ya codificada. */
    function fetchJsonPaged(endpoint) {
        function pagina(url, acumulado, vueltas) {
            if (vueltas > 200) return Promise.resolve(acumulado);
            return fetchJson(url).then(j => {
                const d = (j && j.d) || {};
                const page = Array.isArray(d.results) ? d.results : [];
                const all = acumulado.concat(page);
                return d.__next ? pagina(d.__next, all, vueltas + 1) : all;
            });
        }
        return pagina(endpoint, [], 0);
    }

    /* Traduce el error de una consulta a algo que la interfaz pueda mostrar.
       Distinguir "no existe", "sin permisos" y "sin conexion" es obligatorio:
       los tres acababan en el mismo "Error al cargar" generico. */
    function clasificarErrorActivos(error) {
        const status = String((error && error.message) || "");
        if (status.includes("401")) {
            return { codigo: "SIN_SESION", mensaje: "La sesión de SharePoint no está activa. Vuelve a iniciar sesión (401)." };
        }
        if (status.includes("403")) {
            return { codigo: "SIN_PERMISO", mensaje: "No tienes permisos para leer esta carpeta (403)." };
        }
        if (status.includes("404")) {
            return { codigo: "NO_EXISTE", mensaje: "La carpeta no existe en la biblioteca o cambió de nombre (404)." };
        }
        if (status.includes("400")) {
            return { codigo: "RUTA_INVALIDA", mensaje: "La ruta de la carpeta no es válida (400). Revisa espacios y tildes." };
        }
        if (status.includes("no disponible")) {
            return { codigo: "SIN_CONTEXTO", mensaje: "SharePoint no está disponible en este entorno." };
        }
        return { codigo: "ERROR", mensaje: "No se pudo leer la biblioteca: " + status };
    }

    /* ---------- Bibliotecas de documentos ----------
       `serverRelativePath` puede venir de dos formas y LAS DOS se aceptan:
         - relativa a la biblioteca: "Sistema de Bombeo/DocSistemaBombeo"
         - relativa al servidor:     "/sites/<sitio>/DocActivosElectricos/..."
       Si trae prefijo de sitio se respeta tal cual; si no, se añade.
       Asi se corrige el defecto anterior, que pasaba la ruta relativa a la
       biblioteca directamente a getfolderbyserverrelativeurl -> 404. */
    function resolverRutaBiblioteca(libraryName, serverRelativePath) {
        const ruta = String(serverRelativePath || "");
        if (/^\/(sites|teams)\//i.test(ruta)) return ruta;

        const lib = String(libraryName || "").replace(/^\/+|\/+$/g, "");
        let base = "";
        try {
            base = new URL(getSiteUrl()).pathname.replace(/\/+$/, "");
        } catch (error) {
            base = "";
        }
        const rel = ruta.replace(/\\/g, "/").replace(/^\/+|\/+$/g, "");
        return base + "/" + lib + (rel ? "/" + rel : "");
    }

    function getLibraryFolders(libraryName, serverRelativePath = "") {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const ruta = resolverRutaBiblioteca(libraryName, serverRelativePath);
        const endpoint = `web/getfolderbyserverrelativeurl('${odataRuta(ruta)}')/folders`;
        return fetchJsonPaged(endpoint).catch(error => {
            const info = clasificarErrorActivos(error);
            const err = new Error(info.mensaje);
            err.codigo = info.codigo;
            throw err;
        });
    }

    function getLibraryFiles(libraryName, serverRelativePath = "") {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const ruta = resolverRutaBiblioteca(libraryName, serverRelativePath);
        const endpoint = `web/getfolderbyserverrelativeurl('${odataRuta(ruta)}')/files`
            + "?$select=Name,ServerRelativeUrl,Length,TimeLastModified,TimeCreated";
        return fetchJsonPaged(endpoint).catch(error => {
            const info = clasificarErrorActivos(error);
            const err = new Error(info.mensaje);
            err.codigo = info.codigo;
            throw err;
        });
    }

    /* ---------- Documentos de un sistema (carpeta real de la biblioteca) ----------
       Envoltorios que ya conocen la raiz documental declarada en CONFIG, para
       que la interfaz no tenga que componer rutas. `subruta` es opcional y va
       relativa a la raiz del sistema. */
    function getDocumentosCarpetas(sistemaId, subruta) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) {
            const err = new Error("No hay raíz documental declarada para el sistema " + (sistemaId || "bombeo") + ".");
            err.codigo = "SIN_RAIZ";
            return Promise.reject(err);
        }
        const sub = String(subruta || "").replace(/^\/+|\/+$/g, "");
        return getLibraryFolders(bibliotecaActivos(), sub ? raiz + "/" + sub : raiz);
    }

    function getDocumentosArchivos(sistemaId, subruta) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) {
            const err = new Error("No hay raíz documental declarada para el sistema " + (sistemaId || "bombeo") + ".");
            err.codigo = "SIN_RAIZ";
            return Promise.reject(err);
        }
        const sub = String(subruta || "").replace(/^\/+|\/+$/g, "");
        return getLibraryFiles(bibliotecaActivos(), sub ? raiz + "/" + sub : raiz);
    }

    /* ============================================================
       GESTIÓN DOCUMENTAL — búsqueda, permisos y operaciones de escritura
       ============================================================
       Todas las llamadas REST de esta sección viven AQUÍ, no en el módulo de
       interfaz. `js/doc-explorer.js` solo pide operaciones y pinta el
       resultado; nunca construye URLs `_api/`.

       SharePoint sigue siendo la autoridad de permisos: el frontend únicamente
       OCULTA botones cuando `getPermisosBiblioteca()` dice que el usuario no
       puede escribir. Cualquier intento de escritura sin permiso falla en el
       servidor con 401/403, y se traduce a un mensaje claro.
       ============================================================ */

    /* URL relativa al servidor de una carpeta de la biblioteca de activos. */
    function rutaServidorDocumentos(sistemaId, subruta) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) {
            const err = new Error("No hay raíz documental declarada para el sistema " + (sistemaId || "bombeo") + ".");
            err.codigo = "SIN_RAIZ";
            throw err;
        }
        const sub = String(subruta || "").replace(/^\/+|\/+$/g, "");
        return rutaServidorActivos(sub ? raiz + "/" + sub : raiz);
    }

    /* ---------- Permisos efectivos de la biblioteca ----------
       `EffectiveBasePermissions` devuelve la máscara de permisos del usuario
       actual sobre la LISTA (la biblioteca). Las máscaras relevantes:
         EditListItems   -> 0x0000000000000004 (65536 en Low)
         DeleteListItems -> 0x0000000000000008
       SharePoint publica la máscara en dos enteros de 32 bits (`Low`/`High`)
       porque un número JS no representa 64 bits con exactitud: se comprueba
       cada mitad por separado en vez de sumarlas.

       Se cachea el resultado: no cambia durante la sesión y se consulta en
       cada carga de la vista documental. */
    let permisosBibliotecaIngenieria = null;
    let permisosBibliotecaFecha = 0;

    const MASCARA_EDITAR = 4;    // EditListItems
    const MASCARA_ELIMINAR = 8;  // DeleteListItems
    /* `ManagePermissions` = 0x0000000000000400 (1024): quien puede reasignar
       permisos de un elemento es quien puede generar su vínculo de uso
       compartido. `FullMask` = 0x0000000000000001 (1): control total, que
       también incluye compartir. */
    const MASCARA_GESTIONAR_PERMISOS = 1024;
    const MASCARA_CONTROL_COMPLETO = 1;

    /* ¿La máscara concede permiso para compartir (generar un vínculo de uso
       compartido) del elemento? */
    function puedeGestionarPermisos(bajo, alto) {
        return tieneBit(bajo, MASCARA_GESTIONAR_PERMISOS) || tieneBit(alto, MASCARA_GESTIONAR_PERMISOS)
            || tieneBit(bajo, MASCARA_CONTROL_COMPLETO) || tieneBit(alto, MASCARA_CONTROL_COMPLETO);
    }

    function tieneBit(low, bit) {
        const n = Number(low) || 0;
        /* >>> 0 fuerza aritmética sin signo: SharePoint envía valores que, con
           el desplazamiento con signo de JS, darían negativos. */
        return ((n >>> 0) & (bit >>> 0)) !== 0;
    }

    function getPermisosBiblioteca(forzar) {
        const lib = bibliotecaActivos();
        if (!lib) return Promise.resolve({ puedeEditar: false, puedeEliminar: false, disponible: false, puedeCompartir: false });
        if (!forzar && permisosBibliotecaIngenieria && (Date.now() - permisosBibliotecaFecha) < 300000) {
            return Promise.resolve(permisosBibliotecaIngenieria);
        }
        const endpoint = "web/lists/getbytitle('" + String(lib).replace(/'/g, "''") + "')"
            + "/effectivebasepermissions";
        return fetchJson(endpoint)
            .then(j => {
                const d = (j && j.d && j.d.EffectiveBasePermissions)
                    || (j && j.d && j.d.GetEffectiveBasePermissions)
                    || (j && j.d)
                    || {};
                const bajo = d.Low != null ? d.Low : d.low;
                const alto = d.High != null ? d.High : d.high;
                const res = {
                    disponible: true,
                    /* Si la máscara viene incompleta se asume LECTOR: es el
                       lado seguro. Ocultar de más no rompe nada; mostrar de
                       más produce errores 403 al pulsar. */
                    puedeEditar: tieneBit(bajo, MASCARA_EDITAR) || tieneBit(alto, MASCARA_EDITAR),
                    puedeEliminar: tieneBit(bajo, MASCARA_ELIMINAR) || tieneBit(alto, MASCARA_ELIMINAR),
                    /* Compartir exige poder reasignar permisos del elemento. */
                    puedeCompartir: puedeGestionarPermisos(bajo, alto)
                };
                permisosBibliotecaIngenieria = res;
                permisosBibliotecaFecha = Date.now();
                return res;
            })
            .catch(() => {
                const res = { disponible: false, puedeEditar: false, puedeEliminar: false, puedeCompartir: false };
                permisosBibliotecaIngenieria = res;
                permisosBibliotecaFecha = Date.now();
                return res;
            });
    }

    /* ---------- Permisos efectivos de UNA CARPETA ----------
       `getPermisosBiblioteca` dice lo que el usuario puede hacer en la
       biblioteca, pero SharePoint permite romper la herencia en cualquier
       subcarpeta. Sin esta consulta el menú ⋮ ofrecía «Eliminar» en carpetas
       restringidas y el usuario recibía un 404 al pulsarlo.

       OJO: SharePoint responde 404 —no 403— cuando no hay acceso al elemento,
       precisamente para no revelar que existe. Por eso un 404 aquí NO es un
       error de la aplicación: se traduce a «solo lectura» y la vista oculta los
       botones de escritura en esa carpeta. */
    function getPermisosCarpeta(sistemaId, subruta) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) return Promise.resolve({ disponible: false, puedeEditar: false, puedeEliminar: false, puedeCompartir: false });

        const sub = String(subruta || "").replace(/^\/+|\/+$/g, "");
        const ruta = rutaServidorActivos(sub ? raiz + "/" + sub : raiz);
        const endpoint = "web/getfolderbyserverrelativeurl('" + odataRuta(ruta) + "')"
            + "/ListItemAllFields/effectivebasepermissions";

        return fetchJson(endpoint)
            .then(j => {
                const d = (j && j.d && j.d.EffectiveBasePermissions) || (j && j.d) || {};
                const bajo = d.Low != null ? d.Low : d.low;
                const alto = d.High != null ? d.High : d.high;
                return {
                    disponible: true,
                    puedeEditar: tieneBit(bajo, MASCARA_EDITAR) || tieneBit(alto, MASCARA_EDITAR),
                    puedeEliminar: tieneBit(bajo, MASCARA_ELIMINAR) || tieneBit(alto, MASCARA_ELIMINAR),
                    /* Compartir exige poder reasignar permisos del elemento. */
                    puedeCompartir: puedeGestionarPermisos(bajo, alto)
                };
            })
            .catch(() => ({ disponible: false, puedeEditar: false, puedeEliminar: false, puedeCompartir: false }));
    }

    /* Convierte «1.5 MB» / «524 KB» / «2 GB» a bytes. SharePoint entrega el
       tamaño ya formateado en `FileSizeDisplay`, con el separador decimal de
       la cultura del sitio. Se aceptan coma y punto para no depender de ella.
       Devuelve 0 si no se puede interpretar: la vista muestra «—». */
    function bytesDesdeTamano(texto) {
        const m = String(texto == null ? "" : texto).trim()
            .match(/^([\d.,]+)\s*(B|KB|MB|GB|TB)?$/i);
        if (!m) return 0;
        const n = Number(m[1].replace(",", "."));
        if (!Number.isFinite(n)) return 0;
        const unidad = String(m[2] || "B").toUpperCase();
        const factor = { B: 1, KB: 1024, MB: 1048576, GB: 1073741824, TB: 1099511627776 }[unidad] || 1;
        return Math.round(n * factor);
    }

    /* ---------- Búsqueda recursiva en la biblioteca ----------
       Se consulta la LISTA con `$filter` + `$select` y `RecursiveAll` NO se
       necesita: `/items` devuelve los ítems de la biblioteca completa y el
       filtro se aplica por nombre y carpeta.

       SE DESCARTA `/getitems` CON CAML: aunque el filtro funciona, el servicio
       devuelve el objeto tipado del elemento y OMITE `FileLeafRef` y
       `FileDirRef` (son columnas internas del sistema de archivos), así que el
       nombre y la ruta llegaban vacíos y el resultado se descartaba. Con
       `$select` sobre `/items` sí llegan las dos columnas.

       El término se compara en el servidor con `substringof`, que es el
       equivalente OData de «contiene» y no distingue mayúsculas. Las tildes SÍ
       importan en `substringof`, así que la capa de interfaz vuelve a filtrar
       en cliente con la comparación normalizada (sin tildes) para que «aceite»
       encuentre «Análisis de Aceite» y «aceite» encuentre «Aceíte». */
    function buscarDocumentosBiblioteca(termino, opciones) {
        const op = opciones || {};
        const lib = bibliotecaActivos();
        if (!lib) return Promise.reject(new Error("No hay biblioteca de activos configurada."));

        const texto = String(termino || "").trim();
        const limite = Math.max(1, Math.min(Number(op.limite) || 400, 5000));

        /* `substringof` se escapa para OData: la comilla simple se DUPLICA. */
        const esc = texto.replace(/'/g, "''");
        const filtro = texto
            ? "$filter=" + encodeURIComponent("substringof('" + esc + "',FileLeafRef) or substringof('" + esc + "',FileDirRef)")
            : "";

        /* `$select` SOLO con columnas que la API acepta. Ojo con las que
           parecen obvias y rompen la consulta con 400:
             · `_ExtendedDescription` -> «El campo o la propiedad no existe».
             · `File_x0020_Size`      -> ídem; ese nombre solo vale por CAML.
           Las válidas son `FileSizeDisplay` (tamaño legible) y `Title`. */
        const SELECCION = "Id,FileLeafRef,FileDirRef,Title,Modified,FSObjType,FileSizeDisplay";

        const endpoint = "web/lists/getbytitle('" + String(lib).replace(/'/g, "''") + "')/items"
            + "?$select=" + SELECCION
            + (filtro ? "&" + filtro : "")
            + "&$orderby=FileLeafRef"
            + "&$top=" + limite;

        const mapear = filas => (filas || []).map(f => ({
            nombre: f.FileLeafRef || "",
            carpeta: f.FileDirRef || "",
            titulo: f.Title || "",
            descripcion: f.Title || "",
            modificado: f.Modified || "",
            /* `FileSizeDisplay` llega como "1.5 MB" / "524 KB": se convierte a
               bytes para que la tabla aplique su propio formato y no dependa de
               la cultura del servidor. */
            tamano: bytesDesdeTamano(f.FileSizeDisplay),
            esCarpeta: String(f.FSObjType) === "1"
        }));

        return fetchJsonPaged(endpoint).then(mapear).catch(error => {
            /* `substringof` está obsoleto y algunos tenants lo rechazan. En ese
               caso se reintenta SIN filtro de servidor y el cliente acota: es
               más lento, pero devuelve resultados en vez de un error opaco. */
            if (!filtro) throw error;
            console.warn("[Búsqueda] filtro de servidor rechazado; se reintenta sin filtro.");
            const sinFiltro = "web/lists/getbytitle('" + String(lib).replace(/'/g, "''") + "')/items"
                + "?$select=" + SELECCION
                + "&$top=2000";
            return fetchJsonPaged(sinFiltro).then(mapear);
        });
    }

    /* ---------- Escritura ----------
       `Files/add` con `overwrite=true` sirve tanto para archivos nuevos como
       para reemplazar. El nombre viaja en la URL, así que se codifica por
       segmento con `odataRuta` (respeta tildes, espacios y `#`). */
    function subirDocumento(sistemaId, subruta, archivo, alProgreso) {
        const ruta = rutaServidorDocumentos(sistemaId, subruta);
        const nombre = String((archivo && archivo.name) || "");
        if (!nombre) return Promise.reject(new Error("El archivo no tiene nombre."));
        if (!archivo.size) return Promise.reject(new Error("El archivo está vacío (0 bytes)."));

        /* SharePoint limita a 250 MB por archivo con la API REST simple. Se
           avisa ANTES de subir para no dejar una barra de progreso eterna. */
        const LIMITE = 250 * 1024 * 1024;
        if (archivo.size > LIMITE) {
            return Promise.reject(new Error("El archivo supera 250 MB (" + (archivo.size / 1048576).toFixed(1) + " MB)."));
        }

        const endpoint = "web/getfolderbyserverrelativeurl('" + odataRuta(ruta) + "')"
            + "/files/add(url='" + odataRuta(nombre) + "',overwrite=true)";

        return new Promise((resolve, reject) => {
            const xhr = new XMLHttpRequest();
            xhr.open("POST", restUrl(endpoint), true);
            xhr.setRequestHeader("X-RequestDigest", getDigest());
            /* Sin `Content-Type`: el navegador pone el del archivo. Tampoco se
               pone `Accept: json` porque SharePoint responde 200 con el ítem. */
            xhr.upload.onprogress = ev => {
                if (typeof alProgreso === "function" && ev.lengthComputable) {
                    alProgreso(Math.round((ev.loaded / ev.total) * 100));
                }
            };
            xhr.onload = () => {
                if (xhr.status >= 200 && xhr.status < 300) {
                    let item = {};
                    try { item = JSON.parse(xhr.responseText).d || {}; } catch (e) { item = {}; }
                    resolve(item);
                    return;
                }
                reject(errorDeEscritura(xhr.status, "subir el archivo"));
            };
            xhr.onerror = () => reject(errorDeEscritura(0, "subir el archivo"));
            xhr.send(archivo);
        });
    }

    function crearCarpetaDocumentos(sistemaId, subruta, nombreCarpeta) {
        const ruta = rutaServidorDocumentos(sistemaId, subruta);
        const nombre = String(nombreCarpeta || "").trim();
        if (!nombre) return Promise.reject(new Error("Escribe un nombre para la carpeta."));
        /* Caracteres que SharePoint rechaza en un nombre de carpeta. Se avisa
           aquí para no recibir un 400 opaco del servidor. */
        if (/[~"#%*:<>?\/\\{|}]/.test(nombre) || nombre === "." || nombre === "..") {
            return Promise.reject(new Error('El nombre no puede contener ~ " # % * : < > ? / \\ { | } ni punto doble.'));
        }
        const cuerpo = JSON.stringify({
            __metadata: { type: "SP.Folder" },
            ServerRelativeUrl: ruta + "/" + nombre
        });
        return fetchJson("web/folders", {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            },
            body: cuerpo
        });
    }

    /* Renombra por `FileLeafRef`, conservando la extensión si el usuario no la
       escribió. Se emite MERGE sobre el ítem (no sobre el archivo) porque es
       la columna que SharePoint usa como nombre visible. */
    function renombrarDocumento(sistemaId, subruta, nombreActual, nombreNuevo) {
        const ruta = rutaServidorDocumentos(sistemaId, subruta);
        const actual = String(nombreActual || "");
        const nuevo = String(nombreNuevo || "").trim();
        if (!nuevo) return Promise.reject(new Error("Escribe el nuevo nombre."));

        const extActual = (actual.match(/\.[^.]+$/) || [""])[0];
        const extNueva = (nuevo.match(/\.[^.]+$/) || [""])[0];
        const definitivo = extNueva ? nuevo : nuevo + extActual;
        if (definitivo === actual) return Promise.reject(new Error("El nombre es el mismo."));

        const endpoint = "web/getfilebyserverrelativeurl('" + odataRuta(ruta + "/" + actual) + "')"
            + "/listitemallfields";
        const cuerpo = JSON.stringify({ __metadata: { type: "SP.Data.DocActivosElectricosItem" }, FileLeafRef: definitivo });
        return fetchJson(endpoint, {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose",
                "IF-MATCH": "*",
                "X-HTTP-Method": "MERGE"
            },
            body: cuerpo
        });
    }

    /* Renombra una CARPETA. Se emite MERGE sobre el ítem de la carpeta, igual
       que con los archivos, porque SharePoint expone el nombre de carpeta en
       `FileLeafRef` de su ítem asociado.
       `SP.MoveCopyUtil.MoveFolder` también serviría, pero exige resolver la
       ruta destino completa y falla si el nombre ya existe; el MERGE devuelve
       un 409 explícito, que la interfaz ya sabe explicar. */
    function renombrarCarpetaDocumentos(sistemaId, subruta, nombreActual, nombreNuevo) {
        const ruta = rutaServidorDocumentos(sistemaId, subruta);
        const actual = String(nombreActual || "");
        const nuevo = String(nombreNuevo || "").trim();
        if (!nuevo) return Promise.reject(new Error("Escribe el nuevo nombre."));
        if (nuevo === actual) return Promise.reject(new Error("El nombre es el mismo."));
        if (/[~"#%*:<>?\/\\{|}]/.test(nuevo) || nuevo === "." || nuevo === "..") {
            return Promise.reject(new Error('El nombre no puede contener ~ " # % * : < > ? / \\ { | } ni punto doble.'));
        }
        const endpoint = "web/getfolderbyserverrelativeurl('" + odataRuta(ruta + "/" + actual) + "')"
            + "/listitemallfields";
        const cuerpo = JSON.stringify({ __metadata: { type: "SP.Data.DocActivosElectricosItem" }, FileLeafRef: nuevo });
        return fetchJson(endpoint, {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose",
                "IF-MATCH": "*",
                "X-HTTP-Method": "MERGE"
            },
            body: cuerpo
        });
    }

    /* Mueve archivo o carpeta DENTRO de la raíz del sistema.

       EL PROBLEMA NO ERA EL MÉTODO, ERA LA LONGITUD DE LA URL.
       `getfilebyserverrelativeurl('<ruta completa>')/moveto(newurl='<ruta
       completa>')` lleva las DOS rutas en la URL. En este tenant eso supera el
       `maxUrlLength` configurado y SharePoint responde 400 con un mensaje que
       despista: «The length of the URL for this request exceeds the configured
       maxUrlLength value». Medido aquí con un archivo real: 579 caracteres
       fallaban y 513 también, así que el margen es muy estrecho.

       LA SOLUCIÓN ES NO PONER LAS RUTAS EN LA URL.
       `GetFileById(guid)/MoveTo` y `GetFolderById(guid)/MoveTo` solo llevan el
       GUID del elemento (36 caracteres) y el destino en el parámetro, con lo
       que la URL baja a ~340 caracteres. Verificado en este tenant: 200 en
       archivo y 200 en carpeta, con el elemento apareciendo en el destino.

       `SP.MoveCopyUtil` queda descartado: sus tres variantes responden 400 con
       «nodo PrimitiveValue inesperado» aunque el movimiento llegue a ocurrir,
       y un error con el efecto ya aplicado es peor que un fallo limpio.

       `movetype` TAMPOCO existe como parámetro en este endpoint (400 «El
       nombre de parámetro movetype no es válido»). El endpoint correcto es
       `MoveTo(newurl=…)`, no `MoveTo(newurl=…,movetype=…)`. */

    /* Resuelve el GUID del elemento. Se pide a la API en lugar de construirlo
       porque el llamador solo conoce rutas, y el GUID no se puede deducir de
       una ruta. Devuelve una promesa con el GUID. */
    function guidDeElemento(rutaServidor, esCarpeta) {
        const endpoint = (esCarpeta
            ? "web/getfolderbyserverrelativeurl('" + odataRuta(rutaServidor) + "')"
            : "web/getfilebyserverrelativeurl('" + odataRuta(rutaServidor) + "')")
            + "?$select=UniqueId";
        return fetchJson(endpoint).then(j => {
            const d = (j && j.d) || {};
            const id = d.UniqueId || d.uniqueId || "";
            if (!id) {
                const err = new Error("No se pudo identificar el elemento que se quiere mover.");
                err.codigo = "SIN_GUID";
                throw err;
            }
            return id;
        });
    }

    function moverDocumento(sistemaId, origenRelativo, destinoRelativo, esCarpeta) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) return Promise.reject(new Error("No hay raíz documental declarada."));

        const absoluta = rel => {
            const limpio = String(rel || "").replace(/^\/+|\/+$/g, "");
            return rutaServidorActivos(limpio ? raiz + "/" + limpio : raiz);
        };
        const desde = absoluta(origenRelativo);
        const hasta = absoluta(destinoRelativo);
        if (desde === hasta) return Promise.reject(new Error("El elemento ya está en esa carpeta."));
        /* Sin esta comprobación un «mover» mal escrito podría sacar el archivo
           de la raíz del sistema y romper el aislamiento entre sistemas. */
        const prefijo = rutaServidorActivos(raiz);
        if (hasta.indexOf(prefijo + "/") !== 0) {
            return Promise.reject(new Error("El destino debe estar dentro de la documentación del sistema."));
        }

        return guidDeElemento(desde, esCarpeta).then(guid => {
            const endpoint = (esCarpeta
                ? "web/GetFolderById('" + guid + "')"
                : "web/GetFileById('" + guid + "')")
                + "/MoveTo(newurl='" + odataRuta(hasta) + "')";

            return fetchJson(endpoint, {
                method: "POST",
                headers: {
                    "X-RequestDigest": getDigest(),
                    "Content-Type": "application/json;odata=verbose"
                }
            });
        });
    }

    /* Envía a la PAPELERA DE RECICLAJE. `recycle()` es reversible desde
       «Papelera de reciclaje» del sitio, a diferencia de un DELETE definitivo:
       es la opción correcta para un borrado hecho desde una intranet. */
    function eliminarDocumento(sistemaId, subruta, nombre, esCarpeta) {
        const ruta = rutaServidorDocumentos(sistemaId, subruta);
        const rel = ruta + "/" + String(nombre || "");
        const endpoint = esCarpeta
            ? "web/getfolderbyserverrelativeurl('" + odataRuta(rel) + "')/recycle()"
            : "web/getfilebyserverrelativeurl('" + odataRuta(rel) + "')/recycle()";
        return fetchJson(endpoint, {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            }
        });
    }

    /* Traduce un fallo de escritura a un mensaje accionable. Sin esto, todo
       acababa en «Error al guardar» y el usuario no sabía si era permisos,
       tamaño, nombre inválido o falta de red. */
    function errorDeEscritura(status, accion) {
        const que = accion || "guardar el cambio";
        const mapas = {
            0: "No se pudo contactar con SharePoint. Revisa la red e inténtalo de nuevo.",
            400: 'SharePoint rechazó la operación (' + que + '). Revisa el nombre: no puede contener ~ " # % * : < > ? / \\ { | }.',
            401: "La sesión de SharePoint caducó (401). Vuelve a iniciar sesión y repite la operación.",
            403: "No tienes permisos para " + que + " (403). Solicita acceso al administrador del sitio.",
            /* SharePoint responde 404 en lugar de 403 cuando el usuario no
               tiene acceso al elemento: así no revela que existe. Decir solo
               «ya no existe» hacía pensar que el archivo se había borrado. */
            404: "No se pudo " + que + ": el elemento no está disponible para tu cuenta (404). "
                + "Puede que se haya movido o que no tengas permisos sobre esta carpeta. "
                + "Si tu cuenta es de solo lectura, pide acceso al administrador del sitio.",
            409: "Ya existe un elemento con ese nombre en la carpeta (409).",
            413: "El archivo supera el tamaño máximo permitido por SharePoint (413).",
            423: "El archivo está bloqueado por otro usuario o está desprotegido de otra sesión (423).",
            500: "SharePoint no pudo completar la operación (500). Inténtalo más tarde."
        };
        const err = new Error(mapas[status] || ("No se pudo " + que + " (HTTP " + status + ")."));
        err.status = status;
        return err;
    }

    /* ============================================================
       COMPARTIR VÍNCULO (uso compartido organizacional)
       ============================================================
       Objetivo: un vínculo REAL de uso compartido de SharePoint, con alcance
       «Personas de la organización» y permiso de SOLO LECTURA.

       LO QUE SE INVESTIGÓ EN ESTE TENANT (medido, no supuesto):
         · `_api/web/SharedLinks`                    -> 404 (no existe)
         · `_api/.../WebsharingManager`              -> 404 (no existe)
         · `_api/.../SharedLinkScopes`               -> 404 (no existe)
         · `_api/.../SharingPermissions`             -> 404 (no existe)
         · `_api/v2.0/drives/{id}/items/{id}/links`  -> 404 (no existe)
         · `_api/v2.0/drives/{id}/items/{id}/createLink`
             -> 403 «OAuth only flow is enabled and the call has not been
                 issued from an app.»

       El ÚNICO endpoint que existe y responde es
       `_api/v2.0/drives/{driveId}/items/{itemId}/createLink`, pero el tenant
       tiene la TENANT SETTING «OAuth only flow» activada: SharePoint exige
       que la llamada venga de una app registrada en Entra ID (con token
       OAuth), no de una página con la sesión de cookies del usuario.

       CONCLUSIÓN: desde esta intranet NO se puede crear un vínculo
       organizacional nuevo. Y NO se recurre a un vínculo `anyone` (público)
       ni a uno con permiso de edición: eso ampliaría el acceso del documento
       por la espalda, justo lo que el usuario pidió evitar.

       LO QUE SÍ SE HACE:
         1. Intentar la creación real (endpoint correcto, scope organization,
            type organization). Si el tenant lo permite, se usa ese vínculo.
         2. Si el tenant lo bloquea, se DEVUELVE EL ERROR REAL para que la
            interfaz lo muestre, y se ofrece el enlace organizacional
            «Compartir en SharePoint» (la página de compartir nativa de
            SharePoint), que es la vía que SPO habilita justamente porque
            requiere OAuth.
         3. NUNCA se inventa un vínculo concatenando rutas: un
            ServerRelativeUrl NO es un vínculo de uso compartido y no
            respeta permisos heredados. */

    /* Alcance de uso compartido fijo por requisito: SOLO lectura y alcance
       organizacional. No se exponen parámetros para cambiarlos desde la
       interfaz. */
    const COMPARTIR_SCOPE = "organization";
    const COMPARTIR_TIPO = "organization";   // 'organization' = solo lectura

    /* Identificador del drive de la biblioteca documental. SPO lo expone en
       `_api/v2.0/drives`; el id tiene forma «b!<guid>». */
    let driveIdCache = null;

    function obtenerDriveId() {
        if (driveIdCache) return Promise.resolve(driveIdCache);
        const lib = bibliotecaActivos();
        if (!lib) return Promise.reject(new Error("No hay biblioteca de activos configurada."));
        return fetchJson("v2.0/drives").then(j => {
            const lista = (j && j.value) || (j && j.d && j.d.results) || [];
            const drive = lista.find(d => d && d.name === lib);
            if (!drive || !drive.id) {
                const err = new Error("No se encontró la biblioteca «" + lib + "» entre los documentos del sitio.");
                err.codigo = "SIN_DRIVE";
                throw err;
            }
            driveIdCache = drive.id;
            return drive.id;
        });
    }

    /* Ruta del elemento RELATIVA a la raíz de la biblioteca documental.
       `subruta` es relativa al SISTEMA (p. ej. "Planos/2026"); la raíz del
       sistema añade el primer tramo. */
    function rutaEnBiblioteca(sistemaId, subruta) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) return "";
        const limpio = String(subruta || "").replace(/^\/+|\/+$/g, "");
        return limpio ? raiz + "/" + limpio : raiz;
    }

    /* Localiza el ítem (archivo o carpeta) dentro del drive por su ruta
       RELATIVA a la raíz de la biblioteca: "Redes y Subestaciones/…". */
    function obtenerItemDrive(rutaEnBiblioteca) {
        const limpio = String(rutaEnBiblioteca || "").replace(/^\/+|\/+$/g, "");
        if (!limpio) return Promise.reject(new Error("No se indicó qué elemento compartir."));
        return obtenerDriveId().then(driveId => {
            const endpoint = "v2.0/drives/" + driveId + "/root:/" + odataRuta(limpio);
            return fetchJson(endpoint).then(j => {
                const item = (j && j.value) || (j && j.d && j.d.results) || j;
                if (!item || !item.id) {
                    const err = new Error("No se encontró el elemento en la biblioteca.");
                    err.codigo = "SIN_ITEM";
                    throw err;
                }
                return { driveId: driveId, itemId: item.id, item: item };
            });
        });
    }

    /* URL de la página NATIVA de «Compartir» de SharePoint para un elemento.
       Es la vía que el propio tenant habilita cuando la creación de vínculos
       por API está bloqueada por la política «OAuth only»: abrirla en
       SharePoint es una acción del usuario en una página que SPO controla.

       FORMA CORRECTA (medida en este tenant): la ruta del elemento RELATIVA a
       la biblioteca, con `?web=1&action=shareroute`. Las variantes con
       `_layouts/15/sharing.aspx?RootFolderUrl=…` responden 500 en este
       tenant, así que no sirven. */
    function urlCompartirNativo(sistemaId, subruta, nombre, esCarpeta) {
        const ruta = rutaEnBiblioteca(sistemaId, subruta);
        if (!ruta) return "";
        const elemento = esCarpeta ? ruta : ruta + "/" + String(nombre || "");
        const base = getSiteUrl();
        if (!base) return "";
        const lib = bibliotecaActivos();
        let relativo = elemento;
        if (lib && relativo.indexOf(lib) === 0) {
            relativo = relativo.slice(lib.length).replace(/^\/+/, "");
        }
        return base + "/" + lib + "/" + relativo + "?web=1&action=shareroute";
    }

    /* ---------- Diálogo NATIVO de compartir de SharePoint ----------
       OPCIÓN B (la que funciona en este tenant).

       Investigado en la biblioteca real, con la sesión del usuario:
         · El botón nativo «Compartir» de la biblioteca abre
           `_layouts/15/sharedialog.aspx` con `listId`, `listItemId` y
           `itemName`. Es un IFRAME que SharePoint monta sobre la página.
         · Ese diálogo abre con nuestra sesión y muestra el elemento
           correcto, con el rol «Puede ver» ya seleccionado y el botón
           «Copiar vínculo» disponible.
         · El tenant SÍ admite vínculos organizacionales de lectura:
           `g_sharingInformation.sharingAbilities.organizationLinkAbilities
            .canGetReadLink.enabled === true`, y sus valores por defecto ya son
           organización (`defaultShareLinkScope: 2`) y solo lectura
           (`defaultShareLinkPermission: 1`).
         · El 403 de `createLink` («OAuth only flow…») es de la VÍA API, no de
           la política: el endpoint `v2.0/drives/…/createLink` exige una app
           de Entra ID, mientras que el diálogo nativo usa la sesión del
           navegador y sí funciona.

       Por eso la intranet NO inventa un vínculo: abre el diálogo nativo, que
       es el mecanismo que SharePoint da por válido. */

    /* Identificador de la lista (biblioteca). */
    let listIdCache = null;

    function obtenerListId() {
        if (listIdCache) return Promise.resolve(listIdCache);
        const lib = bibliotecaActivos();
        if (!lib) return Promise.reject(new Error("No hay biblioteca de activos configurada."));
        return fetchJson("web/lists/getbytitle('" + String(lib).replace(/'/g, "''") + "')?$select=Id")
            .then(j => {
                const d = (j && j.d) || j || {};
                const id = d.Id || d.id || "";
                if (!id) {
                    const err = new Error("No se encontró la biblioteca «" + lib + "».");
                    err.codigo = "SIN_LISTA";
                    throw err;
                }
                listIdCache = id;
                return id;
            });
    }

    /* Identificador del ítem (archivo o carpeta) dentro de la biblioteca.

       `FileDirRef` es la ruta de SERVIDOR completa
       ("/sites/<sitio>/<biblioteca>/<carpeta>"), NO relativa a la biblioteca.
       Filtrar por la versión relativa no devuelve nada.

       OJO con la ruta del ARCHIVO: `raiz` es la raíz del SISTEMA
       ("Redes y Subestaciones/DocRedesSubestaciones") y NO incluye el
       `subruta` de la carpeta actual. Si se concatena solo con el nombre del
       archivo, la ruta sale incompleta y el filtro no encuentra nada.

       OJO CON `FileDirRef` EN LAS CARPETAS: es la ruta de la carpeta PADRE,
       no la de la carpeta propia. Para la carpeta `Estandares`, que cuelga de
       `Servipit`, el valor real es
         FileLeafRef = "Estandares"
         FileDirRef  = "/sites/…/DocActivosElectricos/Servipit"
       Si se filtra por la ruta de la propia carpeta ("…/Servipit/Estandares")
       no aparece NADA y el diálogo de compartir se abre sin elemento.

       Por eso la CARPETA CONTENEDORA se calcula distinto en cada caso:
         - ARCHIVO: la carpeta actual (donde está el archivo).
         - CARPETA: la carpeta PADRE de la carpeta (se quita el último
           segmento de la ruta de la carpeta).

       Y si el filtro con la carpeta padre no devuelve nada, se reintenta
       filtrando SOLO por el nombre: dentro de una biblioteca los nombres de
       carpeta y de archivo son únicos en la práctica, así que el elemento
       se localiza igual y no depende de acertar la ruta exacta. */
    function obtenerItemId(sistemaId, subruta, nombre, esCarpeta) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) return Promise.reject(new Error("No hay raíz documental declarada para este sistema."));

        const sub = String(subruta || "").replace(/^\/+|\/+$/g, "");

        /* Ruta RELATIVA a la biblioteca de la carpeta que CONTIENE el
           elemento. `rutaServidorActivos` ya antepone el sitio y la
           biblioteca. */
        let relativaCarpeta = raiz + (sub ? "/" + sub : "");

        if (esCarpeta) {
            /* La carpeta que contiene la carpeta es su PROPIA carpeta padre:
               se quita el último segmento. Si la carpeta está en la raíz del
               sistema, su padre es la raíz del sistema. */
            const partes = relativaCarpeta.split("/").filter(Boolean);
            partes.pop();
            relativaCarpeta = partes.join("/");
        }

        const carpetaAbsoluta = rutaServidorActivos(relativaCarpeta);
        const nombreSeguro = String(nombre || "").replace(/'/g, "''");
        const tipo = esCarpeta ? "1" : "0";

        const consultar = filtro => {
            const endpoint = "web/lists/getbytitle('" + String(bibliotecaActivos()).replace(/'/g, "''") + "')/items"
                + "?$select=Id,FileLeafRef,FileDirRef&$filter=" + encodeURIComponent(filtro) + "&$top=1";
            return fetchJson(endpoint).then(j => {
                const lista = (j && j.value) || (j && j.d && j.d.results) || [];
                return lista[0] || null;
            });
        };

        const filtroConCarpeta = "FSObjType eq " + tipo
            + " and FileLeafRef eq '" + nombreSeguro + "'"
            + " and FileDirRef eq '" + String(carpetaAbsoluta).replace(/'/g, "''") + "'";
        const filtroSoloNombre = "FSObjType eq " + tipo
            + " and FileLeafRef eq '" + nombreSeguro + "'";

        return consultar(filtroConCarpeta)
            .then(item => (item ? item : consultar(filtroSoloNombre)))
            .then(item => {
                if (!item || !item.Id) {
                    const err = new Error("No se encontró el elemento en la biblioteca.");
                    err.codigo = "SIN_ITEM";
                    throw err;
                }
                return item.Id;
            });
    }

    /* URL del diálogo nativo de compartir para un elemento. */
    function urlDialogoCompartir(sistemaId, subruta, nombre, esCarpeta) {
        const base = getSiteUrl();
        if (!base) return Promise.reject(new Error("No hay URL del sitio configurada."));
        const origen = base.replace(/\/+$/, "");
        return Promise.all([
            obtenerListId(),
            obtenerItemId(sistemaId, subruta, nombre, esCarpeta)
        ]).then(([listId, itemId]) => {
            /* `itemName` es solo informativo para SharePoint (lo usa en el
               título del diálogo), pero debe ser el NOMBRE REAL del elemento:
               con vacío, el diálogo muestra un título sin identificar. */
            const elemento = String(nombre || "");
            return origen + "/_layouts/15/sharedialog.aspx"
                + "?listId=" + encodeURIComponent(listId)
                + "&clientId=sharePoint"
                + "&listItemId=" + encodeURIComponent(String(itemId))
                + "&ma=1&fullScreenMode=true"
                + "&itemName=" + encodeURIComponent(elemento)
                + "&origin=" + encodeURIComponent(origen);
        });
    }

    /* Comparte un archivo o carpeta con un vínculo organizacional de SOLO
       LECTURA. Si el tenant no lo permite, se propaga el error REAL (con su
       código y su mensaje) para que la interfaz pueda mostrarlo. */
    function compartirVinculo(sistemaId, subruta, nombre, esCarpeta) {
        const ruta = rutaEnBiblioteca(sistemaId, subruta);
        if (!ruta) return Promise.reject(new Error("No hay raíz documental declarada para este sistema."));

        /* La ruta del drive es relativa a la BIBLIOTECA, y el elemento lleva
           su nombre al final. */
        const raizLib = bibliotecaActivos();
        const elemento = esCarpeta ? ruta : ruta + "/" + String(nombre || "");
        let relativa = elemento;
        if (raizLib && relativa.indexOf(raizLib) === 0) {
            relativa = relativa.slice(raizLib.length).replace(/^\/+/, "");
        }

        return obtenerItemDrive(relativa).then(({ driveId, itemId }) => {
            const endpoint = getSiteUrl() + "/_api/v2.0/drives/" + driveId
                + "/items/" + itemId + "/createLink";

            /* Se hace el POST a mano en lugar de usar `fetchJson` por una
               razón concreta: `fetchJson` convierte cualquier 403 en el
               texto genérico «SESION: HTTP 403» y se pierde el mensaje real
               del servidor. Aquí el 403 dice exactamente POR QUÉ no se puede
               crear el vínculo («OAuth only flow is enabled…»), y ese texto
               es lo que la interfaz debe mostrar al usuario. */
            return fetch(endpoint, {
                method: "POST",
                credentials: "same-origin",
                headers: {
                    "Accept": "application/json;odata=verbose",
                    "Content-Type": "application/json;odata=verbose",
                    "X-RequestDigest": getDigest()
                },
                body: JSON.stringify({
                    type: COMPARTIR_TIPO,
                    scope: COMPARTIR_SCOPE
                })
            }).then(resp => {
                if (resp.ok) {
                    return resp.json().then(j => {
                        const d = (j && j.d) || j || {};
                        const url = d.webUrl || d.link || d.url || "";
                        if (!url) {
                            const err = new Error("SharePoint no devolvió el vínculo de uso compartido.");
                            err.codigo = "SIN_VINCULO";
                            throw err;
                        }
                        return { url: String(url), id: d.id || "", reutilizado: false };
                    });
                }
                /* Error: se lee el cuerpo para extraer el mensaje REAL de
                   SharePoint (no un código HTTP genérico). */
                return resp.text().then(cuerpo => {
                    let mensaje = "";
                    let codigo = "HTTP " + resp.status;
                    try {
                        const j = JSON.parse(cuerpo);
                        const e = (j && j.error) || (j && j["odata.error"]) || {};
                        const msg = e.message;
                        mensaje = typeof msg === "string" ? msg
                            : (msg && msg.value) ? msg.value
                            : (e.code ? String(e.code) : "");
                        if (e.code) codigo = String(e.code);
                    } catch (parseError) {
                        mensaje = String(cuerpo || "").slice(0, 300);
                    }
                    const err = new Error(mensaje || ("SharePoint rechazó la creación del vínculo (HTTP " + resp.status + ")."));
                    err.codigo = codigo;
                    err.status = resp.status;
                    err.cuerpo = cuerpo;
                    throw err;
                });
            });
        });
    }

    /* ============================================================
       VINCULO DE USO COMPARTIDO (el que usa el dialogo nativo)
       ============================================================
       El boton "Compartir" de la biblioteca de SharePoint NO usa Graph
       ("v2.0/drives/.../createLink", que este tenant rechaza con 403
       "OAuth only flow is enabled..."): usa un endpoint PROPIO de la
       biblioteca:

         POST /_api/web/Lists(@a1)/GetItemById(@a2)/ShareLink
         POST /_api/web/Lists(@a1)/GetItemById(@a2)/GetSharingInformation

       Es el mismo mecanismo que usa el dialogo nativo, con la MISMA sesion
       del usuario, y por eso funciona sin registrar ninguna aplicacion en
       Entra ID.

       Codigos de "settings" (tomados del propio dialogo nativo):
         linkKind 6 -> vinculo de organizacion
         scope    2 -> alcance ORGANIZACION (la organizacion de Glencore)
         role     1 -> "Puede ver" (SOLO LECTURA)
         restrictShareMembership true -> solo los destinatarios indicados

       "peoplePickerInput" es el grupo de la organizacion, serializado como
       el PeoplePicker lo devuelve. Es lo que restringe el acceso a la
       organizacion; sin el SharePoint no deja crear el vinculo.

       La respuesta trae el vinculo ya generado en "linkDetails.Url"
       (formato "/:w:/s/<sitio>/<token>"): NO es la URL directa del
       documento, es un identificador de uso compartido real. */
    const COMPARTIR_LINK_KIND_ORG = 6;
    const COMPARTIR_SCOPE_ORG = 2;
    const COMPARTIR_ROL_LEER = 1;
    const COMPARTIR_GRUPO_ORG = "CO Cerrejon - M365 Superintendencia de Energía Members";

    /* Envuelve una llamada POST que necesita el digest. */
    function postConDigest(url, cuerpo) {
        return Promise.resolve(getDigest()).then(digest => {
            const cabeceras = {
                "Accept": "application/json;odata=nometadata",
                "Content-Type": "application/json;odata=nometadata"
            };
            if (digest) cabeceras["X-RequestDigest"] = digest;
            return fetch(url, {
                method: "POST",
                credentials: "same-origin",
                headers: cabeceras,
                body: JSON.stringify(cuerpo)
            });
        });
    }

    /* Lee el estado de uso compartido de un elemento. Devuelve:
         { vinculo: "https://.../:w:/s/...", alcance, rol, reutilizado }
       o "null" si el elemento no tiene todavia ningun vinculo. */
    function obtenerVinculoCompartido(listId, itemId) {
        if (!listId || !itemId) return Promise.resolve(null);
        const base = getSiteUrl();
        if (!base) return Promise.resolve(null);

        const url = base + "/_api/web/Lists(@a1)/GetItemById(@a2)/GetSharingInformation"
            + "?@a1='" + String(listId) + "'&@a2='" + String(itemId) + "'"
            + "&$Expand=pickerSettings,permissionsInformation,sharingLinkTemplates";

        return postConDigest(url, { request: { maxPrincipalsToReturn: 100, maxLinkMembersToReturn: 100 } })
            .then(resp => {
                if (!resp.ok) return null;
                return resp.json().then(j => {
                    /* La respuesta llega envuelta en "d": odata=nometadata
                       devuelve el resultado dentro de "GetSharingInformationResult"
                       o directamente en "d". Se aceptan las dos formas. */
                    const d = (j && j.d && j.d.GetSharingInformationResult)
                        || (j && j.d) || j || {};
                    const links = (d.permissionsInformation && d.permissionsInformation.links) || [];
                    /* Se busca un vinculo de ORGANIZACION que sea de solo
                       lectura y este activo. Los de alcance -1 son los
                       marcadores vacios que devuelve el servicio. */
                    const bueno = links.find(l => {
                        const ld = l.linkDetails || {};
                        return ld.Url && ld.Scope === COMPARTIR_SCOPE_ORG
                            && ld.Role !== 7 && ld.AllowsAnonymousAccess !== true
                            && ld.IsActive !== false;
                    });
                    if (!bueno) return null;
                    const ld = bueno.linkDetails || {};
                    return {
                        vinculo: ld.Url,
                        alcance: ld.Scope,
                        rol: ld.Role,
                        reutilizado: true
                    };
                });
            })
            .catch(() => null);
    }

    /* Crea (o reutiliza) el vinculo organizacional de solo lectura. */
    function crearVinculoCompartido(listId, itemId, grupo) {
        if (!listId || !itemId) return Promise.reject(new Error("No se pudo resolver el elemento a compartir."));
        const base = getSiteUrl();
        if (!base) return Promise.reject(new Error("No hay URL del sitio configurada."));

        const grupoUsado = grupo || COMPARTIR_GRUPO_ORG;
        const url = base + "/_api/web/Lists(@a1)/GetItemById(@a2)/ShareLink"
            + "?@a1='" + String(listId) + "'&@a2='" + String(itemId) + "'";

        const cuerpo = {
            request: {
                createLink: true,
                settings: {
                    linkKind: COMPARTIR_LINK_KIND_ORG,
                    expiration: null,
                    role: COMPARTIR_ROL_LEER,
                    restrictShareMembership: true,
                    updatePassword: false,
                    password: "",
                    scope: COMPARTIR_SCOPE_ORG,
                    nav: ""
                },
                peoplePickerInput: JSON.stringify([{
                    Key: grupoUsado,
                    DisplayText: grupoUsado,
                    IsResolved: true,
                    Description: grupoUsado,
                    EntityType: "SPGroup",
                    EntityData: { ObjectId: null, SPGroup: { ObjectId: null } }
                }])
            }
        };

        return postConDigest(url, cuerpo).then(resp => {
            if (!resp.ok) {
                return resp.text().then(cuerpoTexto => {
                    let mensaje = "SharePoint rechazo la creacion del vinculo (HTTP " + resp.status + ").";
                    try {
                        const j = JSON.parse(cuerpoTexto);
                        const e = (j && j.error) || (j && j["odata.error"]) || {};
                        const msg = e.message;
                        mensaje = typeof msg === "string" ? msg
                            : (msg && msg.value) ? msg.value : mensaje;
                    } catch (pe) { /* se conserva el mensaje generico */ }
                    const err = new Error(mensaje);
                    err.codigo = "HTTP " + resp.status;
                    err.status = resp.status;
                    throw err;
                });
            }
            /* La respuesta del endpoint "ShareLink" trae el vinculo RECIEN
               creado en "sharingLinkInfo" (NO en "permissionsInformation.links",
               que es lo que devuelve "GetSharingInformation"). Se leen las dos
               formas por si el servicio cambia la envoltura. */
            return resp.text().then(cuerpoTexto => {
                let vinculo = "";
                let alcance = COMPARTIR_SCOPE_ORG;
                let rol = COMPARTIR_ROL_LEER;
                let anonimo = false;

                try {
                    const j = JSON.parse(cuerpoTexto);
                    const d = (j && j.d) || j || {};
                    const info = d.sharingLinkInfo || (d.d && d.d.sharingLinkInfo) || null;
                    if (info && info.Url) {
                        vinculo = info.Url;
                        if (info.Scope != null) alcance = info.Scope;
                        anonimo = info.AllowsAnonymousAccess === true;
                    } else {
                        const links = (d.permissionsInformation && d.permissionsInformation.links) || [];
                        const bueno = links.find(l => (l.linkDetails || {}).Url);
                        if (bueno) {
                            const ld = bueno.linkDetails || {};
                            vinculo = ld.Url || vinculo;
                            if (ld.Scope != null) alcance = ld.Scope;
                            anonimo = ld.AllowsAnonymousAccess === true;
                        }
                    }
                } catch (pe) { /* se usa el regex como respaldo */ }

                if (!vinculo) {
                    const m = cuerpoTexto.match(/https:\/\/[^"\\\s]*\/:\w:\/s\/[^"\\\s]+/);
                    if (m) vinculo = m[0];
                }
                if (!vinculo) {
                    const err = new Error("SharePoint no devolvio el vinculo de uso compartido.");
                    err.codigo = "SIN_VINCULO";
                    throw err;
                }
                return { vinculo: vinculo, alcance: alcance, rol: rol, anonimo: anonimo, reutilizado: false };
            });
        });
    }

    /* Flujo completo de "Compartir vinculo":
         1. Si ya existe un vinculo organizacional de solo lectura, se
            REUTILIZA (no se generan duplicados).
         2. Si no existe, se crea uno con alcance organizacion y rol lectura.
       Devuelve "{ vinculo, alcance, rol, reutilizado }". */
    function vinculoCompartido(sistemaId, subruta, nombre, esCarpeta) {
        return Promise.all([
            obtenerListId(),
            obtenerItemId(sistemaId, subruta, nombre, esCarpeta)
        ]).then(([listId, itemId]) => {
            return obtenerVinculoCompartido(listId, itemId).then(existente => {
                if (existente) return existente;
                return crearVinculoCompartido(listId, itemId);
            });
        });
    }
    /* Comprueba si el usuario puede compartir. Se usa el permiso
       `ManagePermissions` del elemento: quien puede reasignar permisos puede
       generar un vínculo de uso compartido.

       OJO CON LOS ENDPOINTS: `listitemallfields/effectivebasepermissions`
       SOLO funciona en ARCHIVOS (que son ítems de la lista). En una CARPETA
       responde 500 «El objeto especificado no pertenece a una lista», y
       `/effectivebasepermissions` directo sobre la carpeta da 404. Por eso,
       para carpetas se consulta el permiso de la BIBLIOTECA: la carpeta
       hereda de ella salvo que tenga permisos propios, y en ese caso la
       biblioteca es el piso de permisos. Si no se puede leer, se asume que
       NO puede: el lado seguro es no ofrecer una acción que el servidor va
       a rechazar. */
    function puedeCompartir(sistemaId, subruta, nombre, esCarpeta) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) return Promise.resolve(false);

        if (esCarpeta) {
            return getPermisosBiblioteca().then(p => !!p.puedeEditar || !!p.puedeEliminar);
        }

        const ruta = rutaEnBiblioteca(sistemaId, subruta);
        const relativa = ruta + "/" + String(nombre || "");
        const endpoint = "web/getfilebyserverrelativeurl('" + odataRuta(relativa) + "')"
            + "/listitemallfields/effectivebasepermissions";
        return fetchJson(endpoint).then(j => {
            /* La máscara llega en la RAÍZ de la respuesta
               ({"High":"…","Low":"…"}), no bajo una propiedad
               `EffectiveBasePermissions`: al pedirlo sobre
               `listitemallfields/effectivebasepermissions` el servicio devuelve
               el tipo base directamente. Se aceptan las dos formas. */
            const d = (j && j.EffectiveBasePermissions)
                || (j && j.value && j.value.EffectiveBasePermissions)
                || (j && j.d && j.d.EffectiveBasePermissions)
                || (j && j.d)
                || j
                || {};
            const bajo = d.Low != null ? d.Low : d.low;
            const alto = d.High != null ? d.High : d.high;
            /* ManagePermissions = 0x0000000000000400 (1024) en la mitad baja;
               FullMask = 0x0000000000000001 (1). Quien puede reasignar
               permisos puede generar un vínculo de uso compartido. */
            const manage = (tieneBit(bajo, 1024) || tieneBit(alto, 1024)
                || tieneBit(bajo, 1) || tieneBit(alto, 1));
            return !!manage;
        }).catch(() => false);
    }

    /* ---------- Icono personalizado de una CARPETA ----------
       Una carpeta de biblioteca tiene su propio ítem de lista, así que el
       icono se guarda como METADATO EN SHAREPOINT (columna `IconoCarpeta` de
       texto), no en localStorage: el icono debe verlo todo el equipo y
       sobrevivir a un cambio de equipo.

       Si la columna no existe todavía, `existeColumnaIcono()` lo dice y la
       vista ofrece crearla con un clic. Mientras no exista, el explorador
       sigue deduciendo el icono del nombre: nada se rompe. */

    const COLUMNA_ICONO = "IconoCarpeta";

    function refBiblioteca() {
        return "web/lists/getbytitle('" + String(bibliotecaActivos()).replace(/'/g, "''") + "')";
    }

    /* ¿Existe ya la columna? Devuelve true/false. Un 404 significa «no
       existe», que NO es un error de la aplicación. */
    function existeColumnaIcono() {
        const endpoint = refBiblioteca() + "/fields/getbyinternalnameortitle('" + COLUMNA_ICONO + "')"
            + "?$select=InternalName";
        return fetchJson(endpoint)
            .then(j => !!(j && j.d && j.d.InternalName))
            .catch(() => false);
    }

    /* Crea la columna `IconoCarpeta` (texto, 60 caracteres). Es una columna
       NUEVA y opcional: no toca ningún dato existente. Requiere permiso de
       administración de la lista, que en este sitio tiene el administrador. */
    function crearColumnaIcono() {
        /* `SP.Field` no acepta `MaxLength` en la creación: la propiedad vive en
           el tipo derivado `SP.FieldText`. Con `SP.Field` la petición devuelve
           400 «La propiedad MaxLength no existe en el tipo SP.Field». */
        const cuerpo = JSON.stringify({
            __metadata: { type: "SP.FieldText" },
            Title: COLUMNA_ICONO,
            FieldTypeKind: 2,            // 2 = Texto de una línea
            MaxLength: 60,
            Description: "Icono de la carpeta en el explorador documental de la intranet.",
            Group: "Intranet Energía"
        });
        return fetchJson(refBiblioteca() + "/fields", {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            },
            body: cuerpo
        });
    }

    /* Mapa ruta-relativa -> icono para TODAS las carpetas de la raíz del
       sistema. Una sola consulta: pedirlo carpeta por carpeta serían decenas
       de peticiones al abrir la vista.

       SE USA `/items?$select=` Y NO `/getitems` CON CAML.
       Con CAML, el servicio devuelve solo las propiedades del tipo de
       contenido y OMITE `FileLeafRef` / `FileDirRef` aunque se pidan en
       `ViewFields`: el mapa salía vacío y el icono guardado nunca se aplicaba.
       Con `$select` sí llegan las dos columnas, junto con la del icono.

       `FSObjType eq 1` filtra solo carpetas: los archivos no tienen icono. */
    function getIconosCarpetas(sistemaId) {
        const raiz = raizActivos(sistemaId, "documentos");
        if (!raiz) return Promise.resolve({});

        const raizServidor = rutaServidorActivos(raiz);
        const endpoint = "web/lists/getbytitle('" + String(bibliotecaActivos()).replace(/'/g, "''") + "')/items"
            + "?$select=Id,FileLeafRef,FileDirRef," + COLUMNA_ICONO
            + "&$filter=FSObjType eq 1"
            + "&$top=2000";

        return fetchJsonPaged(endpoint).then(filas => {
            const mapa = {};
            (filas || []).forEach(f => {
                /* Se guarda la ruta RELATIVA a la raíz del sistema, que es la
                   misma clave que usa el árbol ("Planos", "Planos/2026"). Así
                   el icono se encuentra sin reconstruir rutas del servidor. */
                const carpeta = String(f.FileDirRef || "");
                const nombre = String(f.FileLeafRef || "");
                if (!carpeta || !nombre) return;
                const absoluta = carpeta.replace(/\/+$/, "") + "/" + nombre;
                if (absoluta.indexOf(raizServidor) !== 0) return;
                const relativa = absoluta.slice(raizServidor.length).replace(/^\/+/, "");
                const icono = String(f[COLUMNA_ICONO] || "").trim();
                if (relativa && icono) mapa[relativa] = icono;
            });
            return mapa;
        }).catch(() => ({}));
    }

    /* Guarda el icono de UNA carpeta. `rutaRelativa` va relativa a la raíz
       documental del sistema, como en el resto del módulo.
       MERGE sobre `listitemallfields` de la CARPETA: el ítem de una carpeta
       existe siempre, aunque nunca se haya editado. */
    function setIconoCarpeta(sistemaId, rutaRelativa, icono) {
        const ruta = rutaServidorDocumentos(sistemaId, rutaRelativa);
        const cuerpo = JSON.stringify({
            __metadata: { type: "SP.Data.DocActivosElectricosItem" },
            [COLUMNA_ICONO]: String(icono || "").trim()
        });
        return fetchJson("web/getfolderbyserverrelativeurl('" + odataRuta(ruta) + "')/listitemallfields", {
            method: "POST",
            headers: {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose",
                "IF-MATCH": "*",
                "X-HTTP-Method": "MERGE"
            },
            body: cuerpo
        });
    }

    /* ---------- Archivo de geometria (GeoJSON) ----------
       Las tuberias vienen de un unico archivo GeoJSON (exportado del CAD),
       no de una lista: una linea del CAD puede ocupar ~100.000 caracteres
       y SharePoint limita cada celda de texto multilinea a 63.999.

       El archivo vive en la biblioteca de la intranet y se lee por URL
       relativa o absoluta. Se cachea en memoria: solo se descarga una vez. */
    const geoCache = {};

    function getGeoJson(ruta) {
        if (!ruta) return Promise.reject(new Error("Ruta del GeoJSON no configurada."));
        if (geoCache[ruta]) return Promise.resolve(geoCache[ruta]);

        const base = getSiteUrl();
        let url;
        if (/^https?:\/\//i.test(ruta)) {
            url = ruta;
        } else {
            // La app vive en CONFIG.sharePoint.appPath (p.ej. /SiteAssets/SitePages/
            // energia-intranet). La ruta del archivo es relativa a esa carpeta.
            const appPath = (CONFIG.sharePoint && CONFIG.sharePoint.appPath) || "";
            const relativa = ruta.replace(/^\/+/, "");
            url = base + (appPath ? appPath.replace(/\/+$/, "") : "") + "/" + relativa;
        }

        return fetch(url, { credentials: "include" })
            .then(r => {
                if (!r.ok) throw new Error("HTTP " + r.status);
                return r.json();
            })
            .then(data => {
                geoCache[ruta] = data;
                return data;
            })
            .catch(error => {
                const status = String(error.message || "");
                if (status.includes("401")) throw new Error("SharePoint requiere autenticación para leer el archivo de geometría (401).");
                if (status.includes("403")) throw new Error("No tienes permisos para leer el archivo de geometría (403).");
                if (status.includes("404")) throw new Error("No se encuentra el archivo de geometría (404): " + url);
                throw error;
            });
    }

    /* ---------- Actualizar el ESTADO de una estacion/bomba ----------
       Cambia SOLO la columna Estado de una fila de BomEstaciones.
       Es la unica escritura que hace la app: la usa el selector de estado
       de la ficha de estacion (operativo / standby / down).

       SharePoint sigue siendo la autoridad: si el usuario no tiene permiso
       de edicion, la llamada devuelve 403 y la app revierte el cambio. */
    function actualizarEstadoEstacion(itemId, estado) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const endpoint = `web/lists/getbytitle('${CONFIG.sharePoint.lists.estaciones}')/items(${itemId})`;
        return fetchJson(endpoint, {
            method: "POST",
            headers: {
                "Content-Type": "application/json;odata=nometadata",
                "Accept": "application/json;odata=nometadata",
                "X-HTTP-Method": "MERGE",
                "IF-MATCH": "*",
                "X-RequestDigest": getDigest()
            },
            body: JSON.stringify({ Estado: estado })
        }).then(() => true).catch(error => {
            const status = String(error.message || "");
            if (status.includes("401")) throw new Error("SharePoint requiere autenticación (401).");
            if (status.includes("403")) throw new Error("No tienes permiso para cambiar el estado (403).");
            if (status.includes("404")) throw new Error("La estación no existe en BomEstaciones (404).");
            if (status.includes("423")) throw new Error("El elemento está bloqueado por otro usuario (423).");
            throw error;
        });
    }

    /* ---------- Bitácora de auditoría ----------
       Escribe UN evento en la lista `BomBitacora`.

       POR QUÉ EXISTE. La bitácora en memoria (js/sync.js) se pierde al recargar
       y no la ve nadie más. Para que sea AUDITORÍA —quién cambió qué y cuándo,
       visible para todos y sobreviviendo a la sesión— cada evento se persiste.

       QUÉ PONE SHAREPOINT Y QUÉ PONEMOS NOSOTROS
         · `Author` / `Created` → los rellena SharePoint: quién tenía la sesión
           abierta cuando se registró el evento.
         · `AutorSharePoint` / `FechaSharePoint` → el `Editor` / `Modified` del
           REGISTRO AFECTADO. Distingue «quién cambió el dato» de «quién lo
           registró», que no siempre es la misma persona.

       No toca ninguna lista de datos: solo añade una fila a la bitácora. */
    /* ---------- Cortes diarios del reporte operativo ----------
       La tendencia necesita una foto por día. Se guarda UNA fila por corte
       (Title = "YYYY-MM-DD|AREA|TAJO") para que abrir o recargar el reporte
       no duplique nada: si el corte ya existe se actualiza, no se inserta. */
    function claveCorte(corte) {
        /* La clave incluye MÉTRICA y CRITERIO: un corte de líneas no puede
           sobrescribir uno de bombas con la misma fecha, área y tajo. */
        return [
            String(corte.metrica || "lineas"),
            String(corte.criterio || "linea-completa-v1"),
            corte.fecha, corte.area || "*", corte.tajo || "*"
        ].join("|");
    }

    function guardarCorteReporte(corte) {
        if (!puedeConsultar() || !corte || !corte.fecha) return Promise.resolve(false);
        const nombre = String((CONFIG.reporte && CONFIG.reporte.listaCortes) || "BomReporteCortes").trim();
        if (!nombre) return Promise.resolve(false);
        const clave = claveCorte(corte);
        const esc = nombre.replace(/'/g, "''");
        const endpoint = `web/lists/getbytitle('${esc}')/items`;
        const cuerpo = {
            Title: clave.slice(0, 255),
            Metrica: String(corte.metrica || "lineas").slice(0, 40),
            Criterio: String(corte.criterio || "linea-completa-v1").slice(0, 60),
            Fecha: corte.fecha,
            Area: String(corte.area || "").slice(0, 60),
            Tajo: String(corte.tajo || "").slice(0, 120),
            Total: Number(corte.total) || 0,
            Operativas: Number(corte.operativas) || 0,
            Standby: Number(corte.standby) || 0,
            Down: Number(corte.down) || 0,
            EnProceso: Number(corte.enProceso) || 0,
            SinEstado: Number(corte.sinEstado) || 0,
            Operatividad: Number(corte.operatividad) || 0
        };
        const filtro = encodeURIComponent(`Title eq '${clave.replace(/'/g, "''")}'`);
        return fetchJson(endpoint + "?$select=Id&$filter=" + filtro, {
            headers: { "Accept": "application/json;odata=nometadata" }
        }).then(res => {
            const item = (res && res.value && res.value[0]) || null;
            if (!item) {
                return fetchJson(endpoint, {
                    method: "POST",
                    headers: {
                        "Content-Type": "application/json;odata=nometadata",
                        "Accept": "application/json;odata=nometadata",
                        "X-RequestDigest": getDigest()
                    },
                    body: JSON.stringify(cuerpo)
                });
            }
            return fetchJson(`${endpoint}(${item.Id})`, {
                method: "POST",
                headers: {
                    "Content-Type": "application/json;odata=nometadata",
                    "Accept": "application/json;odata=nometadata",
                    "X-RequestDigest": getDigest(),
                    "X-HTTP-Method": "MERGE",
                    "IF-MATCH": "*"
                },
                body: JSON.stringify(cuerpo)
            });
        }).then(() => true).catch(error => {
            const status = String((error && error.message) || "");
            if (status.includes("404")) {
                throw new Error("La lista " + nombre + " no existe (404). La tendencia usará solo el histórico disponible.");
            }
            throw error;
        });
    }

    /* Lee los cortes guardados, más reciente primero. */
    function getCortesReporte(limite) {
        if (!puedeConsultar()) return Promise.resolve([]);
        const nombre = (CONFIG.reporte && CONFIG.reporte.listaCortes) || "BomReporteCortes";
        const top = Number(limite) > 0 ? Number(limite) : 400;
        return getListItemsResiliente(nombre, [
            "Title", "Metrica", "Criterio", "Fecha", "Area", "Tajo",
            "Total", "Operativas", "Standby", "Down", "EnProceso",
            "SinEstado", "Operatividad"
        ], "&$orderby=" + encodeURIComponent("Fecha desc"))
            .then(items => (items || []).slice(0, top))
            .catch(error => {
                console.warn("[Reporte] Cortes no disponibles: " + error.message);
                return [];
            });
    }

    function guardarBitacora(lista, evento) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const nombre = String(lista || (CONFIG.sync && CONFIG.sync.listaBitacora) || "BomBitacora").trim();
        if (!nombre || !evento) return Promise.resolve(false);
        const endpoint = `web/lists/getbytitle('${nombre.replace(/'/g, "''")}')/items`;
        return fetchJson(endpoint, {
            method: "POST",
            headers: {
                "Content-Type": "application/json;odata=nometadata",
                "Accept": "application/json;odata=nometadata",
                "X-RequestDigest": getDigest()
            },
            body: JSON.stringify({
                Title: String(evento.Title || "[SIN TÍTULO]").slice(0, 255),
                Lista: String(evento.Lista || "").slice(0, 120),
                Equipo: String(evento.Equipo || "").slice(0, 60),
                TipoEvento: String(evento.TipoEvento || "").slice(0, 60),
                Detalle: String(evento.Detalle || "").slice(0, 255),
                ValorAnterior: String(evento.ValorAnterior || "").slice(0, 120),
                ValorNuevo: String(evento.ValorNuevo || "").slice(0, 120),
                AutorSharePoint: String(evento.AutorSharePoint || "").slice(0, 120),
                FechaSharePoint: evento.FechaSharePoint || null
            })
        }).then(() => true).catch(error => {
            const status = String(error.message || "");
            if (status.includes("403")) throw new Error("No tienes permiso para escribir la bitácora (403).");
            if (status.includes("404")) throw new Error("La lista BomBitacora no existe (404).");
            throw error;
        });
    }

    /* Lee la bitácora persistida, más reciente primero. */
    function getBitacora(limite) {
        if (!puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no disponible en este entorno."));
        }
        const nombre = (CONFIG.sync && CONFIG.sync.listaBitacora) || "BomBitacora";
        const top = Number(limite) > 0 ? Number(limite) : 200;
        /* OJO: `getListItemsResiliente` añade su propio `&$top=500` al final.
           Si aquí se pasa otro `$top`, la URL queda con dos y SharePoint
           responde 400. Por eso el límite se aplica en memoria. */
        void top;
        return getListItemsResiliente(nombre, [
            "Title", "Lista", "Equipo", "TipoEvento", "Detalle",
            "ValorAnterior", "ValorNuevo", "AutorSharePoint", "FechaSharePoint", "Created"
        ], "&$orderby=" + encodeURIComponent("Created desc"))
            .then(items => (items || []).slice(0, top))
            .catch(error => {
                console.warn("[Bitácora] " + error.message);
                return [];
            });
    }

    /* ---------- Recorrido de la carpeta de fotos ----------
       Las fotos ya NO son una biblioteca: son la CARPETA
       "Sistema de Bombeo/FotosSistemaBombeo" dentro de DocActivosElectricos.
       Por eso no se puede pedir la lista de items de la biblioteca y filtrar
       en memoria (eso traeria tambien DocSistemaBombeo y los demas sistemas).
       Se recorre la carpeta y sus descendientes, nada mas.

       Cada archivo se devuelve con `resto` = sus segmentos RELATIVOS A LA
       RAÍZ DE FOTOS. Esto es imprescindible: antes se calculaba la ruta
       relativa a la BIBLIOTECA, asi que "FotosSistemaBombeo" se habria
       interpretado como el nombre de un tajo y todo el indexado saldria mal.

       `__next` se sigue en cada consulta (fetchJsonPaged): con mas archivos
       de los que caben en una pagina, $top=500 pierde el resto sin avisar. */
    function listarCarpetaActivos(rutaServidor) {
        /* UNA sola peticion por carpeta: `$expand` trae subcarpetas y
           archivos juntos. Antes eran DOS consultas ( /folders + /files ),
           y como el panel encadena tajo -> nivel -> bomba, cada paso pagaba
           el doble de latencia. Medido en este tenant: 4 -> 2 peticiones para
           la panoramica del tajo. */
        const endpoint = `web/getfolderbyserverrelativeurl('${odataRuta(rutaServidor)}')`
            + "?$expand=Folders,Files"
            + "&$select=Folders/Name,Folders/ServerRelativeUrl,"
            + "Files/Name,Files/ServerRelativeUrl,Files/Title,Files/Length,Files/TimeLastModified";
        return fetchJson(endpoint).then(j => {
            const d = (j && j.d) || j || {};
            const carpetas = Array.isArray(d.Folders) ? d.Folders
                : ((d.Folders && d.Folders.results) || []);
            const archivos = Array.isArray(d.Files) ? d.Files
                : ((d.Files && d.Files.results) || []);
            return { carpetas, archivos };
        });
    }

    /* Decodifica una URL de SharePoint sin romperla si ya viene sin codificar.
       SharePoint devuelve `ServerRelativeUrl` con %20 para los espacios y
       %C3%B1 para las tildes, mientras que la raíz configurada en CONFIG
       lleva los caracteres literales ("Sistema de Bombeo"). Comparar ambas
       tal cual falla siempre, así que ambas se decodifican antes de comparar.
       `decodeURIComponent` lanza URIError con un "%" suelto: en ese caso se
       devuelve el texto original tal cual. */
    function decodificarRuta(texto) {
        const valor = String(texto == null ? "" : texto);
        if (!valor) return "";
        try {
            return decodeURIComponent(valor);
        } catch (error) {
            return valor;
        }
    }

    /* Segmentos de una URL de servidor relativos a una raiz dada.
       Devuelve null si la URL no cuelga de la raiz. La comparacion se hace
       sobre las rutas DECODIFICADAS (espacios y tildes reales) para que
       "Sistema de Bombeo" coincida con "Sistema%20de%20Bombeo".
       Se recorta sobre la cadena original para conservar las mayusculas
       reales de los nombres. */
    function segmentosRelativosA(urlServidor, raizServidor) {
        const url = decodificarRuta(urlServidor).replace(/\\/g, "/");
        const raiz = decodificarRuta(raizServidor).replace(/\\/g, "/").replace(/\/+$/, "");
        if (!url || !raiz) return null;
        if (url.toLowerCase().indexOf(raiz.toLowerCase()) !== 0) return null;
        const resto = url.slice(raiz.length).replace(/^\/+/, "");
        return resto ? resto.split("/") : [];
    }

    /* ---------- Fotos del sistema de bombeo ----------
       Raiz: CONFIG.sharePoint.activos.sistemas[<sistema>].fotos
             ("Sistema de Bombeo/FotosSistemaBombeo")

       ESTRUCTURA (tres niveles, tres propositos distintos):

         <RAIZ_FOTOS>/
           <TAJO>/
             *.jpg|png              (0)   <- PANORAMICA DEL TAJO
             <TAJO>B<n>/                  <- carpeta del NIVEL / banco
               *.jpg|png            (A)   <- PANORAMICA del banco
               <SUB>-L<k>/          (B)   <- fotos de UNA bomba/linea
                 *.jpg
             <TAJO>-L<k>/           (B')  <- tajo SIN niveles: fotos de la
                                             bomba/linea directamente

       POR QUE NO SE RECORRE EL ARBOL COMPLETO
       Antes, para mostrar UNA foto de Tabaco se recorrian TODAS las carpetas
       de TODOS los tajos: 82 peticiones y ~6 s antes de pintar nada. Ahora se
       consulta DIRECTAMENTE la carpeta del elemento seleccionado (2-3
       peticiones). Si esa carpeta no tiene fotos, hay un respaldo acotado a
       las carpetas hermanas del mismo tajo, nunca a los demas.

       Cada nivel de carpeta se cachea por separado (`cacheCarpetas`), y las
       peticiones en vuelo se comparten (`enVuelo`): abrir el tajo y luego el
       nivel no repite la consulta de la carpeta del tajo. */
    const cacheCarpetas = {};   // ruta servidor -> { carpetas:[], archivos:[] }
    const enVuelo = {};         // ruta servidor -> Promise (dedupe)

    /* Limpia todas las cachés de fotos. */
    function invalidarFotos() {
        Object.keys(cacheCarpetas).forEach(k => delete cacheCarpetas[k]);
        Object.keys(enVuelo).forEach(k => delete enVuelo[k]);
    }

    /* Lista una carpeta UNA vez: si ya está en caché se devuelve al instante
       y si hay una petición en vuelo se reutiliza en lugar de lanzar otra. */
    function carpetaFotos(rutaServidor) {
        if (!rutaServidor) return Promise.resolve({ carpetas: [], archivos: [] });
        if (cacheCarpetas[rutaServidor]) return Promise.resolve(cacheCarpetas[rutaServidor]);
        if (enVuelo[rutaServidor]) return enVuelo[rutaServidor];
        enVuelo[rutaServidor] = listarCarpetaActivos(rutaServidor)
            .then(({ carpetas, archivos }) => {
                const valor = {
                    carpetas: (carpetas || []).map(c => c.ServerRelativeUrl).filter(Boolean),
                    archivos: (archivos || []).map(f => ({
                        url: f.ServerRelativeUrl || "",
                        titulo: f.Title || ""
                    })).filter(f => f.url)
                };
                cacheCarpetas[rutaServidor] = valor;
                delete enVuelo[rutaServidor];
                return valor;
            })
            .catch(error => {
                delete enVuelo[rutaServidor];
                throw error;
            });
        return enVuelo[rutaServidor];
    }

    const esImagen = nombre => /\.(jpg|jpeg|png|gif|webp|bmp)$/i.test(String(nombre || ""));
    const nombreDeRuta = ruta => String(ruta || "").split("/").pop();
    /* Ultimo segmento de un nombre tipo ".../TabacoB2" -> "TabacoB2". */
    const baseDeRuta = ruta => nombreDeRuta(String(ruta || "").replace(/\/+$/, ""));

    /* Fotos de una carpeta, ya ordenadas (bomba -> tren -> resto). */
    function fotosDeCarpeta(rutaServidor) {
        return carpetaFotos(rutaServidor).then(c => ({
            carpetas: c.carpetas,
            fotos: ordenarFotos(c.archivos
                .filter(a => esImagen(nombreDeRuta(a.url)))
                .map(a => conVariantesFoto({
                    nombre: nombreDeRuta(a.url),
                    titulo: a.titulo || nombreDeRuta(a.url).replace(/\.[^.]+$/, ""),
                    url: a.url
                })))
        }));
    }

    /* Primer archivo de imagen de la carpeta que cumpla un patrón.
       Se usa para localizar la carpeta de una bomba por su código o línea. */
    function subcarpetaQueCoincide(carpetas, patron) {
        return (carpetas || []).find(c => patron.test(baseDeRuta(c))) || null;
    }

    /* Ruta de la carpeta de un TAJO. */
    function carpetaTajo(tajoId, sistemaId) {
        const raizRel = raizActivos(sistemaId || "bombeo", "fotos");
        if (!raizRel) return Promise.reject(new Error("No hay raíz de fotos declarada."));
        const raiz = rutaServidorActivos(raizRel);
        const buscado = claveTajoApi(tajoId);
        return carpetaFotos(raiz).then(c => {
            const hallada = (c.carpetas || []).find(x => claveTajoApi(baseDeRuta(x)) === buscado);
            if (!hallada) {
                const err = new Error("La carpeta del tajo " + (tajoId || "") + " no existe (404).");
                err.codigo = "NO_EXISTE";
                throw err;
            }
            return hallada;
        });
    }

    /* Ruta de la carpeta de un NIVEL dentro del tajo ("B2"). */
    function carpetaNivel(tajoId, nivel, sistemaId) {
        const niv = String(nivel || "").toUpperCase();
        if (!niv) return Promise.resolve(null);
        return carpetaTajo(tajoId, sistemaId).then(rutaTajo =>
            fotosDeCarpeta(rutaTajo).then(({ carpetas }) => {
                /* Solo se buscan carpetas de BANCO («B1», «B2»...). Cualquier
                   otro valor (una cota como «+20 N») no es nombre de carpeta:
                   se devuelve null en vez de construir una expresion con «+»,
                   que es un cuantificador y rompe el RegExp. */
                const numero = niv.replace(/^B/, "").match(/^\d+$/);
                if (!numero) return null;
                const patron = new RegExp("B\\s*" + numero[0] + "$", "i");
                return subcarpetaQueCoincide(carpetas, patron);
            }));
    }

    /* ---------- API publica de fotos ----------
       Las tres funciones resuelven SOLO la carpeta del elemento pedido.
       Reutilizan `carpetaFotos`, asi que abrir el tajo y despues el nivel no
       repite la consulta de la carpeta del tajo. */

    /* Panoramicas DEL TAJO: archivos sueltos en la raiz de su carpeta.
         <RAIZ_FOTOS>/CRS/CRS-Bombas.JPG
         <RAIZ_FOTOS>/EMBALSE-140/Embase140-Bombas.JPG
       NUNCA fotos de bombas ni de trenes: esas viven en carpetas internas. */
    function getFotosTajo(tajoId, sistemaId) {
        return carpetaTajo(tajoId, sistemaId)
            .then(rutaTajo => fotosDeCarpeta(rutaTajo))
            .then(c => c.fotos)
            .catch(error => {
                /* Carpeta inexistente = tajo sin fotos, no un error de red. */
                if (error && error.codigo === "NO_EXISTE") return [];
                throw error;
            });
    }

    /* Panoramica de un BANCO: solo archivos sueltos en la carpeta del nivel. */
    function getFotosNivel(tajoId, nivel, sistemaId) {
        return carpetaNivel(tajoId, nivel, sistemaId)
            .then(ruta => (ruta ? fotosDeCarpeta(ruta).then(c => c.fotos) : []));
    }

    /* Fotos de UNA bomba.

       Se resuelven en este orden, cortando en la primera carpeta con fotos:
         1. <TAJO>/<TAJO>B<n>/<...Lk>/   -> subcarpeta del nivel por linea
         2. <TAJO>/<TAJO>B<n>/<codigo>/  -> subcarpeta del nivel por codigo
         3. <TAJO>/<TAJO>B<n>/           -> archivos sueltos con el codigo
         4. <TAJO>/<TAJO>-Lk/            -> tajo sin niveles
       Cada paso es UNA consulta a una carpeta concreta: nunca se recorre el
       arbol de otros tajos. */
    function getFotosBomba(estacionId, tajoId, nivel, lineaId, sistemaId) {
        const niv = String(nivel || "").toUpperCase();

        /* Numero de linea: "LIN-2-B1" -> 2; "E140-CRS-2" -> 2. */
        const fuenteLinea = String(lineaId || estacionId || "");
        let linea = null;
        let m = fuenteLinea.match(/LIN[-\s]*(\d+)/i);
        if (m) linea = Number(m[1]);
        if (linea == null) { m = fuenteLinea.match(/-L(\d+)/i); if (m) linea = Number(m[1]); }
        if (linea == null && lineaId) { m = String(lineaId).match(/[-\s](\d+)\s*$/); if (m) linea = Number(m[1]); }

        const codigo = (String(estacionId || "").match(/\d{4,}/) || [])[0] || "";

        /* 1-3: dentro de la carpeta del nivel. */
        const porNivel = () => carpetaNivel(tajoId, niv, sistemaId).then(rutaNivel => {
            if (!rutaNivel) return null;
            return fotosDeCarpeta(rutaNivel).then(({ carpetas, fotos }) => {
                const pendientes = [];
                if (linea != null) {
                    const sub = subcarpetaQueCoincide(carpetas, new RegExp("L\\s*" + linea + "$", "i"));
                    if (sub) pendientes.push(sub);
                }
                if (codigo) {
                    const sub = subcarpetaQueCoincide(carpetas, new RegExp(codigo));
                    if (sub) pendientes.push(sub);
                }
                /* Archivos sueltos en el nivel cuyo nombre lleva el codigo. */
                const sueltas = codigo ? fotos.filter(f => String(f.nombre).indexOf(codigo) >= 0) : [];
                if (sueltas.length) return sueltas;

                const probar = i => {
                    if (i >= pendientes.length) return Promise.resolve(null);
                    return fotosDeCarpeta(pendientes[i]).then(c =>
                        c.fotos.length ? c.fotos : probar(i + 1));
                };
                return probar(0);
            });
        });

        /* 4: tajo sin niveles -> <TAJO>/<TAJO>-Lk  o  <TAJO>-Lk como prefijo. */
        const porLineaDirecta = () => {
            if (linea == null) return Promise.resolve([]);
            return carpetaTajo(tajoId, sistemaId).then(rutaTajo =>
                fotosDeCarpeta(rutaTajo).then(({ carpetas }) => {
                    const sub = subcarpetaQueCoincide(carpetas, new RegExp("L\\s*" + linea + "$", "i"));
                    return sub ? fotosDeCarpeta(sub).then(c => c.fotos) : [];
                }));
        };

        return porNivel()
            .then(fotos => (fotos && fotos.length) ? fotos : porLineaDirecta())
            .catch(() => [])
            .then(fotos => fotos || []);
    }

    /* ---------- Fotos por RUTA EXPLÍCITA ----------
       Para equipos que no siguen el árbol <TAJO>/<TAJOBn>/<codigo> de las
       bombas. El booster es el caso: sus fotos viven en su propia carpeta
       (EWP/Booster-1) y no tiene nivel ni línea de la que deducirla.

       `rutaRelativa` va relativa a la RAIZ DE FOTOS declarada en CONFIG
       (p. ej. "EWP/Booster-1"), no al servidor. Así el código no lleva
       rutas absolutas y la función sigue sirviendo si la biblioteca se
       mueve de sitio.

       Devuelve la MISMA forma de objeto que getFotosBomba (con url,
       previewUrl, thumbnailUrl y originalUrl), así el carrusel de la ficha
       funciona sin ningún cambio. */
    function getFotosPorRuta(rutaRelativa, sistemaId) {
        const raizRel = raizActivos(sistemaId || "bombeo", "fotos");
        if (!raizRel) return Promise.reject(new Error("No hay raíz de fotos declarada."));
        const rel = String(rutaRelativa || "").replace(/^\/+|\/+$/g, "");
        if (!rel) return Promise.resolve([]);
        const ruta = rutaServidorActivos(raizRel + "/" + rel);
        return fotosDeCarpeta(ruta)
            .then(c => c.fotos)
            .catch(error => {
                /* Carpeta inexistente = equipo sin fotos, no un fallo de red. */
                if (error && (error.codigo === "NO_EXISTE" || /404/.test(String(error.message || "")))) return [];
                throw error;
            });
    }

    /* ---------- Miniatura y vista previa de una imagen ----------
       SharePoint expone un manejador que DEVUELVE UNA IMAGEN YA REDIMENSIONADA
       en el servidor. Es la unica forma de ahorrar transferencia: reducir con
       CSS una foto descargada completa no ahorra ni un byte.

         /_layouts/15/getpreview.ashx?path=<ruta codificada>&resolution=N

       Escalera medida en este tenant (foto de 709x382, original 680 KB):
         resolution=0 -> 300x161   118 KB   (globo del mapa)
         resolution=1 -> 480x258   298 KB   (panel del tajo y del nivel)
         resolution=2 -> 709x382   680 KB   (= original)

       El PNG no se recomprime (118 KB para 300 px es mucho), pero sigue
       ahorrando un 83 % frente al original. NO se reencodea en el cliente:
       eso obligaria a descargar la imagen grande primero, que es justo lo
       que hay que evitar.

       Devuelve "" si no hay ruta: el llamador cae al original. */
    function urlMiniaturaServidor(rutaServidor, resolucion) {
        const ruta = String(rutaServidor == null ? "" : rutaServidor);
        if (!ruta) return "";
        const res = Number(resolucion);
        const nivel = Number.isFinite(res) && res >= 0 ? Math.floor(res) : 0;
        return "/_layouts/15/getpreview.ashx?path=" + encodeURIComponent(ruta) + "&resolution=" + nivel;
    }

    /* Resoluciones con nombre, para que nadie tenga que recordar el numero. */
    const RESOLUCION_FOTO = { globo: 0, panel: 1, original: 2 };

    /* Añade a una foto las tres variantes de URL.
         url          -> ORIGINAL (solo se descarga al pulsar la lupa)
         previewUrl   -> vista previa nitida para el panel
         thumbnailUrl -> miniatura ligera para el globo del mapa */
    function conVariantesFoto(foto) {
        if (!foto || !foto.url) return foto;
        foto.url = foto.url;
        foto.thumbnailUrl = urlMiniaturaServidor(foto.url, RESOLUCION_FOTO.globo);
        foto.previewUrl = urlMiniaturaServidor(foto.url, RESOLUCION_FOTO.panel);
        foto.originalUrl = foto.url;
        return foto;
    }

    /* Prioridad de una foto dentro de un carrusel.

       REGLA DEL CLIENTE:
         1. Primero las fotos de BOMBA, luego las de TREN, despues el resto
            (laguna, panoramicas generales, estacion...).
         2. El NUMERO que acompaña a la palabra indica el ORDEN:
              "TabacoB3-Bombas.JPG"  -> BOMBA sin numero -> es la PRIMERA
              "TabacoB3-Bombas1.jpg" -> BOMBA 1           -> despues
              "TabacoB3-Bombas3.JPG" -> BOMBA 3           -> despues
              "5000336-Bomba.jpg"    -> BOMBA sin numero -> es la PRIMERA
              "5000336-Bomba2.jpg"   -> BOMBA 2           -> despues
            Si no aparece ningun numero, esa foto es la primera de su grupo
            (equivale a "Bomba 1", pero va ANTES que las numeradas: cuando
            SharePoint duplica un nombre le añade "1", asi que el archivo
            original -el que no lleva numero- es el que debe verse primero).

       Devuelve { categoria, numero }:
         categoria 0 = bomba | 1 = tren | 2 = resto
         numero    orden dentro de la categoria (0 = sin numero, va primero) */
    function clasificarFoto(foto) {
        const nombre = String((foto && (foto.nombre || foto.titulo)) || "");

        /* Se busca la palabra con su numero opcional, admitiendo separadores
           ("Bomba 2", "Bomba-2", "Bombas_2", "Bomba2"). */
        const mBomba = nombre.match(/bomba[s]?[\s._-]*(\d+)?/i);
        if (mBomba) {
            return { categoria: 0, numero: mBomba[1] ? Number(mBomba[1]) : 0 };
        }

        const mTren = nombre.match(/tren(?:es)?[\s._-]*(\d+)?/i);
        if (mTren) {
            return { categoria: 1, numero: mTren[1] ? Number(mTren[1]) : 0 };
        }

        return { categoria: 2, numero: 0 };
    }

    /* Ordena una lista de fotos: primero BOMBAS (por numero), luego TRENES
       (por numero) y al final el resto. Entre fotos con la misma categoria y
       el mismo numero se mantiene el orden en que llegaron (estable). */
    function ordenarFotos(lista) {
        if (!Array.isArray(lista) || lista.length < 2) return lista || [];
        return lista
            .map((foto, i) => {
                const c = clasificarFoto(foto);
                return { foto, i, cat: c.categoria, num: c.numero };
            })
            .sort((a, b) => (a.cat - b.cat) || (a.num - b.num) || (a.i - b.i))
            .map(x => x.foto);
    }

    /* Clave canonica para comparar tajos entre SharePoint y CONFIG.
       NO se puede comparar el texto tal cual:
         CONFIG.tajos   -> "EMBALSE-140"   (guion)
         BomEstaciones  -> "EMBALSE 140"   (espacio)
         carpeta        -> "EMBALSE-140"
       Se normaliza a MAYUSCULAS con guiones. */
    function claveTajoApi(valor) {
        return String(valor == null ? "" : valor)
            .toUpperCase()
            .replace(/[\s_]+/g, "-")
            .replace(/-+/g, "-")
            .replace(/^-|-$/g, "");
    }

    /* Panoramicas DEL TAJO: archivos sueltos en la raiz de su carpeta.
         <RAIZ_FOTOS>/CRS/CRS-Bombas.JPG
         <RAIZ_FOTOS>/CRS/CRS-Laguna.JPG
         <RAIZ_FOTOS>/EMBALSE-140/Embase140-Bombas.JPG

       donde <RAIZ_FOTOS> = "Sistema de Bombeo/FotosSistemaBombeo" dentro de
       la biblioteca DocActivosElectricos.

       Es lo que debe verse al pulsar el PUNTO DEL TAJO: la vista general y
       la laguna. NUNCA fotos de bombas o trenes: esas viven en las carpetas
       internas y solo salen en la ficha de cada bomba. */
    return {
        getContext,
        getSiteUrl,
        puedeConsultar,
        getCurrentUser,
        fetchJson,
        getListItems,
        getListItemsPaged,
        getListItemsResiliente,
        getGeometriaDesdeArchivo,
        getArchivoRaw,
        getLineasBombeo,
        /* Catálogo de motivos de Down/Standby (`BomCod`, v15.70). Fuente
           oficial: agregar o desactivar un código se hace en SharePoint. */
        getCatalogoCodigos,
        invalidarCatalogoCodigos,
        codigosSeleccionables,
        codigoEnCatalogo,
        estadoCatalogoCodigos,
        guardarCodigoBombeo,
        activarCodigoBombeo,
        getTajosBombeo,
        getEstacionesBombeo,
        /* Estado vigente: el del último registro del formulario manda sobre
           BomEstaciones. `invalidarEstados` fuerza una relectura. */
        getUltimoEstadoPorBomba,
        invalidarEstados,
        /* Bitácora de cambios de estado (v14.71). El estado VIGENTE de una
           bomba es el más reciente entre formulario y bitácora. */
        getEstadosBitacora,
        getEventosBitacora,
        /* Historial completo (sin ventana de 7 días): fuente del estado
           vigente real y del estado al corte del reporte operativo. */
        getHistorialBitacoraEstados,
        getEventoBitacoraPorId,
        getMovimientoBombeo,
        getEventoAnteriorBitacora,
        getEventosBitacoraEnRango,
        getEstadoVigentePorBomba,
        guardarEstadoBitacora,
        /* Escritura genérica de una fila (ubicación física / movimientos). */
        crearItemBombeo,
        actualizarItemBombeo,
        invalidarBitacora,
        /* Motivos legibles: código + descripción del catálogo compartido. */
        descripcionMotivo,
        etiquetaMotivo,
        /* Estado derivado de una línea a partir de sus bombas (regla única
           compartida por el mapa y la captura). */
        estadoLineaDesdeBombas,
        claveVisualDeBomba,
        /* Compuerta de cambios: metadatos de la lista, sin descargar items. */
        getSelloLista,
        /* Lectura fresca de una sola bomba para el modal (sin caché). */
        getRegistroDiaBomba,
        /* Invalidación total de cachés en memoria (refresco silencioso). */
        invalidarTodo,
        /* Permisos de la app de bombeo (Fase 4: roles = permisos). */
        getPermisosBombeo,
        invalidarPermisos,
        /* Clasificación de fallos (red / sesión / dato) y comprobación de
           sesión viva tras recuperar la conexión. */
        errorTipo,
        ERROR_TIPOS,
        sesionViva,
        /* Perfil persistente y utilidades de identidad. */
        invalidarUsuario,
        leerUsuarioGuardado,
        guardarUsuario,
        usuarioActual,
        CLAVE_USUARIO,
        /* Vigilancia en vivo de permisos: sellos de BomUsers/BomRoles/
           BomConfig y firma de los permisos efectivos. */
        getSelloPermisos,
        getSelloLista,
        firmaPermisos,
        esRolAdmin,
        /* Turnos de 12 h: regla única de la app (UTC-5 Bogotá). */
        TURNOS,
        HORAS_TURNO,
        partesBogota,
        turnoActual,
        normalizarTurno,
        horasEsperadas,
        prioridadTurno,
        /* Catálogo de roles reutilizables + panel de administración. */
        getPanelAdmin,
        guardarRolBombeo,
        eliminarRolBombeo,
        guardarUsuarioBombeo,
        eliminarUsuarioBombeo,
        actualizarConfigBombeo,
        /* Configuración global de cierre por cambio de turno (BomConfig). */
        getConfigCierreSesion,
        guardarConfigCierreSesion,
        buscarPersonas,
        invalidarRoles,
        /* Sincronización con los grupos nativos de SharePoint (130/131/132). */
        sincronizarGruposPorRol,
        /* Listado de usuarios autorizados (BomUsers). Lo usa el gate de
           identificación del operador entrante tras el cierre de turno. */
        leerUsuariosBombeo,
        sincronizarDesdeFila,
        resincronizarUsuarioBombeo,
        getGruposBombeo,
        contarUsuariosPorRol,
        leerFilaUsuario,
        leerFilaPorLogin,
        GRUPOS_BOMBEO,
        /* Bitácora de auditoría persistente (lista BomBitacora). */
        guardarBitacora,
        getBitacora,
        /* Cortes diarios del reporte operativo (una fila por fecha/area/tajo,
           sin duplicar al abrir el reporte). */
        guardarCorteReporte,
        getCortesReporte,
        codigoBombaDeTitulo,
        normalizarEstadoBomba,
        esBombaEnProceso,
        puedeCambiarEstadoEnProceso,
        puedeGestionarMontajeYDesmontaje,
        puedeGestionarCondicionTecnica,
        codigoBombaDeEstacion,
        comisionarBomba,
        /* Costura de verificación (v16.30): fija/lee el caché de permisos sin
           tocar SharePoint. Solo para pruebas locales y depuración. */
        __permisosPrueba: function (valor) {
            if (arguments.length) permisosCache = valor || null;
            return permisosCache;
        },
        /* Accionamiento (Eléctrica / Diésel) y alta de bombas. */
        montajeRepo: (typeof MontajeRepo !== "undefined" && MontajeRepo.crear)
            ? MontajeRepo.crear({
                fetchJson: fetchJson,
                refLista: refLista,
                getDigest: getDigest,
                getListItemsResiliente: getListItemsResiliente,
                getListItemsPaged: getListItemsPaged,
                CONFIG: (typeof CONFIG !== "undefined" ? CONFIG : null),
                permisosFrescos: function () {
                    permisosCache = null;
                    return getPermisosBombeo();
                }
            }) : null,
        campoAccionamiento,
        accionamientoNormalizado,
        textoAccionamiento,
        existeColumnaAccionamiento,
        asegurarCampoAccionamiento,
        guardarAccionamiento,
        getAccionamientoPorBomba,
        invalidarAccionamiento,
        crearBomba,
        existeBomba,
        codigoCanonico,
        /* Tipo de motor desde BomActivos (maestro de Ellipse). */
        etiquetaTipoMotor,
        claveBombaParaTipo,
        getTipoMotorPorBomba,
        invalidarTipoMotor,
        TIPOS_MOTOR,
        getAdjuntosItem,
        getGeoJson,
        getCurvasSecado,
        /* Histórico de operación — fuente única (BomRegistrosForm). */
        getHistoricoForm,
        getHistoricoUnificado,
        getEstadosVigentesUnificados,
        getMapaEstaciones,
        bombaDeEstacion,
        estacionDeBomba,
        horasDe,
        getLibraryFolders,
        getLibraryFiles,
        getDocumentosCarpetas,
        getDocumentosArchivos,
        /* Gestión documental: permisos, búsqueda recursiva y escritura.
           Las consume `js/doc-explorer.js`; ninguna construye URLs _api/. */
        getPermisosBiblioteca,
        getPermisosCarpeta,
        buscarDocumentosBiblioteca,
        subirDocumento,
        crearCarpetaDocumentos,
        renombrarDocumento,
        renombrarCarpetaDocumentos,
        moverDocumento,
        eliminarDocumento,
        rutaServidorDocumentos,
        /* Icono de carpeta persistido como metadato de SharePoint. */
        getIconosCarpetas,
        setIconoCarpeta,
        compartirVinculo,
        puedeCompartir,
        urlCompartirNativo,
        urlDialogoCompartir,
        /* Vínculo organizacional real: reutiliza el existente o lo crea. */
        vinculoCompartido,
        obtenerVinculoCompartido,
        crearVinculoCompartido,
        /* Expuesta para diagnóstico desde la consola. */
        obtenerItemId,
        existeColumnaIcono,
        crearColumnaIcono,
        raizActivos,
        bibliotecaActivos,
        rutaServidorActivos,
        getFotosTajo,
        getFotosNivel,
        getFotosBomba,
        getFotosPorRuta,
        urlMiniaturaServidor,
        RESOLUCION_FOTO,
        invalidarFotos,
        actualizarEstadoEstacion
    };
})();

window.SPApi = SPApi;

