/* ============================================================================
   Service Worker EXCLUSIVO del Registro diario de bombeo.
   Ubicado en pages/ para que su scope sea pages/ y NO afecte a Inicio.aspx,
   Bombeo.aspx ni ninguna otra página de la Intranet.

   Reglas de seguridad de SharePoint Online:
   - NUNCA se intercepta nada que no sea GET.
   - NUNCA se interceptan llamadas REST, autenticación ni digests: todo lo que
     toque /_api/, /_layouts/, /_forms/, /_vti_, microsoftonline.com o
     contextinfo va directo a la red sin tocar.
   - El shell de la app (SOLO Registro-Diario.aspx) se cachea para permitir
     el arranque en frío sin Wi-Fi. Ninguna otra .aspx se toca nunca.
   - Estrategia Network-First: la red manda siempre; el caché es únicamente un
     respaldo cuando el dispositivo está sin conexión.

   Nota: la instalación NO precarga nada a propósito. En este tenant las
   peticiones de precarga desde el contexto del service worker pueden
   redirigirse al flujo de autenticación y dejar la instalación colgada en
   estado `installing`. El caché se llena de forma oportunista durante el uso.
   ========================================================================== */

const CACHE_ESTATICOS = 'bombeo-rd-v1';
const CACHE_SHELL = 'bombeo-rd-shell-v1';

/* Cachés que este service worker gestiona. Cualquier otra se borra. */
const CACHES_PROPIOS = [CACHE_ESTATICOS, CACHE_SHELL];

/* Patrones que NUNCA deben pasar por el caché ni ser interceptados. */
const INTOCABLES = [
    '/_api/',
    '/_layouts/',
    '/_forms/',
    '/_vti_',
    '/_catalogs/',
    '/_windows/',
    '/_login',
    'contextinfo',
    'microsoftonline.com',
    'sharepoint.com/_forms',
    'sharepoint.com/_api',
    'sharepoint.com/_layouts'
];

/* Extensiones de activos estáticos del propio proyecto. */
const EXTENSIONES = ['.css', '.js', '.png', '.svg', '.jpg', '.jpeg',
    '.woff', '.woff2', '.ico', '.json', '.webmanifest'];

function esIntocable(texto) {
    for (let i = 0; i < INTOCABLES.length; i++) {
        if (texto.indexOf(INTOCABLES[i]) !== -1) return true;
    }
    return false;
}

/* ¿Es la propia vista? Comparacion EXACTA del ultimo segmento de la ruta,
   ignorando querystring y hash. Bombeo.aspx / Inicio.aspx nunca coinciden. */
function esLaVista(URLobj) {
    const ruta = URLobj.pathname.toLowerCase();
    const partes = ruta.split('/');
    return partes[partes.length - 1] === 'registro-diario.aspx';
}

function dentroDelProyecto(URLobj) {
    return URLobj.origin === self.location.origin
        && URLobj.pathname.toLowerCase().indexOf('/siteassets/sitepages/energia-intranet/') !== -1;
}

/* Solo se consideran cacheables los activos estaticos del propio proyecto.
   Nunca .aspx: la pagina se gestiona aparte, en su propio cache de shell. */
function esActivoEstatico(URLobj) {
    if (!dentroDelProyecto(URLobj)) return false;
    const ruta = URLobj.pathname.toLowerCase();
    if (ruta.indexOf('.aspx') !== -1) return false;
    if (esIntocable(ruta)) return false;
    for (let i = 0; i < EXTENSIONES.length; i++) {
        const ext = EXTENSIONES[i];
        if (ruta.lastIndexOf(ext) === ruta.length - ext.length) return true;
    }
    return false;
}

/* Clave normalizada del shell: sin querystring ni hash, para que
   `?source=pwa` y `?nc=...` compartan la misma entrada. */
function claveShell(URLobj) {
    return URLobj.origin + URLobj.pathname;
}

/* Solo se atiende a clientes que sean la propia vista de Registro Diario.
   Asi el service worker queda realmente aislado: aunque su scope tecnico
   cubra pages/, NO intercepta nada cuando el usuario esta en Bombeo.aspx,
   Inicio.aspx ni en ninguna otra pagina. */
function clienteEsLaVista(clientId) {
    if (!clientId) return false;
    return self.clients.get(clientId).then(function (cliente) {
        if (!cliente || !cliente.url) return false;
        return cliente.url.toLowerCase().indexOf('/registro-diario.aspx') !== -1;
    }).catch(function () { return false; });
}

/* Guarda el HTML de la vista solo si de verdad es la app y no una pantalla
   de login o un error de SharePoint. */
function puedeGuardarShell(respuesta) {
    if (!respuesta) return false;
    if (!respuesta.ok || respuesta.status !== 200) return false;
    if (respuesta.type !== 'basic') return false;
    const tipo = (respuesta.headers.get('content-type') || '').toLowerCase();
    if (tipo.indexOf('text/html') === -1) return false;
    const final = (respuesta.url || '').toLowerCase();
    if (final.indexOf('login.microsoftonline.com') !== -1) return false;
    if (final.indexOf('/_layouts/') !== -1) return false;
    if (final.indexOf('/_forms/') !== -1) return false;
    if (final.indexOf('signin') !== -1) return false;
    return true;
}

self.addEventListener('install', function (evento) {
    // Activacion inmediata, sin precarga bloqueante.
    evento.waitUntil(self.skipWaiting());
});

self.addEventListener('activate', function (evento) {
    evento.waitUntil(
        caches.keys().then(function (nombres) {
            return Promise.all(
                nombres.map(function (n) {
                    return CACHES_PROPIOS.indexOf(n) === -1 ? caches.delete(n) : null;
                })
            );
        }).then(function () { return self.clients.claim(); })
    );
});

/* ----------------------------------------------------------------------------
   MENSAJE `SKIP_WAITING` — activación inmediata de la versión nueva.

   Lo envía la recarga forzada (mantener 3 s el botón ↻) cuando hay un
   service worker en estado `waiting`. Sin esto, en la PWA instalada el SW
   nuevo espera a que se cierren TODAS las pestañas, y una recarga normal
   sigue sirviendo los archivos viejos desde el caché: justo el síntoma que
   el usuario reportaba.

   Al recibirlo se llama a `skipWaiting()` para activar el SW nuevo ya mismo
   y a `clients.claim()` para que tome el control de la vista abierta sin
   esperar a otra navegación.
   -------------------------------------------------------------------------- */
self.addEventListener('message', function (evento) {
    const datos = evento.data || {};
    if (datos.type !== 'SKIP_WAITING') return;
    evento.waitUntil(
        Promise.resolve()
            .then(function () { return self.skipWaiting(); })
            .then(function () { return self.clients.claim(); })
            .catch(function () { return null; })
    );
});

self.addEventListener('fetch', function (evento) {
    const peticion = evento.request;

    // 1. Solo GET. POST/MERGE/DELETE a SharePoint van directo a la red.
    if (peticion.method !== 'GET') return;

    let URLobj;
    try { URLobj = new URL(peticion.url); } catch (e) { return; }

    // 2. Nada de SharePoint, autenticacion ni digests.
    if (esIntocable(peticion.url)) return;

    /* ------------------------------------------------------------------
       3. NAVEGACION AL SHELL DE LA APP (arranque en frio sin Wi-Fi).
       Se atiende ANTES del filtro por `clientId` porque en una navegacion
       inicial -app cerrada y reabierta- todavia no existe cliente.
       Solo para Registro-Diario.aspx: cualquier otra pagina pasa de largo.
       ------------------------------------------------------------------ */
    const esNavegacion = peticion.mode === 'navigate'
        || (peticion.headers.get('accept') || '').indexOf('text/html') !== -1;

    if (esNavegacion && esLaVista(URLobj) && dentroDelProyecto(URLobj)) {
        const clave = claveShell(URLobj);
        evento.respondWith(
            fetch(peticion).then(function (respuesta) {
                if (puedeGuardarShell(respuesta)) {
                    const copia = respuesta.clone();
                    caches.open(CACHE_SHELL).then(function (cache) {
                        cache.put(clave, copia).catch(function () { return null; });
                    }).catch(function () { return null; });
                }
                return respuesta;
            }).catch(function () {
                // Sin red: se sirve el ultimo HTML bueno de la app.
                return caches.open(CACHE_SHELL).then(function (cache) {
                    return cache.match(clave);
                }).then(function (guardada) {
                    return guardada || Response.error();
                }).catch(function () { return Response.error(); });
            })
        );
        return;
    }

    // 4. Estaticos del proyecto.
    if (!esActivoEstatico(URLobj)) return;

    // 5. Solo si el cliente es la vista de Registro Diario.
    evento.respondWith(
        clienteEsLaVista(evento.clientId).then(function (esLaVista) {
            if (!esLaVista) return fetch(peticion);

            // Network-First para activos estaticos locales. La red manda.
            return fetch(peticion).then(function (respuesta) {
                if (respuesta && respuesta.ok && respuesta.type === 'basic') {
                    const copia = respuesta.clone();
                    caches.open(CACHE_ESTATICOS).then(function (cache) {
                        cache.put(peticion, copia).catch(function () { return null; });
                    }).catch(function () { return null; });
                }
                return respuesta;
            }).catch(function () {
                return caches.match(peticion).then(function (guardada) {
                    return guardada || Response.error();
                });
            });
        })
    );
});
