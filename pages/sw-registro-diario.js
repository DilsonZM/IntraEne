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
/* Tiles del mapa (satélite y calles). Cache-first: un tile es INMUTABLE, la
   imagen de un (z,x,y) nunca cambia, así que no hace falta revalidar.
   Se comparte entre Bombeo.aspx y Registro-Diario.aspx: el primero los pide
   para pintar, el segundo no usa mapa, así que no hay conflicto. */
const CACHE_TILES = 'bombeo-tiles-v1';

/* Dominios de tiles permitidos. Cualquier otro host externo pasa de largo:
   no se cachea nada que no esté declarado aquí. */
const DOMINIOS_TILES = [
    'server.arcgisonline.com',
    'tile.openstreetmap.org',
    'tile.openstreetmap.com'
];

/* Cachés que este service worker gestiona. Cualquier otra se borra. */
const CACHES_PROPIOS = [CACHE_ESTATICOS, CACHE_SHELL, CACHE_TILES];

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

/* ¿Es un tile de un proveedor permitido?
   Los tiles son la ÚNICA petición de un host externo que se cachea: son
   inmutables (la imagen de un z/x/y no cambia nunca), así que guardarlos no
   puede servir contenido viejo. */
function esTileDeMapa(URLobj) {
    if (DOMINIOS_TILES.indexOf(URLobj.hostname) === -1) return false;
    /* Los tiles siempre terminan en un número de tres partes /z/x/y.
       ArcGIS invierte a /z/y/x, pero el patrón numérico es el mismo. */
    return /\/\d+\/\d+\/\d+(\.\w+)?$/.test(URLobj.pathname);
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
        /* NO se borran cachés ajenas. Antes este bloque eliminaba toda caché
           del origen que no estuviera en `CACHES_PROPIOS`, y el origen es el
           del sitio de SharePoint: activar esta versión dejaba sin caché a
           cualquier otra app de la Intranet. Las cachés propias las versiona
           el propio nombre de caché; aquí solo se toma el control. */
        self.clients.claim()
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
/* ============================================================================
   DESCARGA DE TILES PARA USO SIN CONEXIÓN
   ----------------------------------------------------------------------------
   La ventana calcula QUÉ tiles necesita (bounds + zooms) y los manda aquí.
   Este bloque solo se encarga de descargarlos con un límite de concurrencia
   y de reportar el progreso.

   POR QUÉ CONCURRENCIA LIMITADA: lanzar 6.000 fetch a la vez satura la red
   del equipo y el navegador empieza a rechazar peticiones. Seis en paralelo
   es el número que usan los navegadores para HTTP/1.1 y va sobrado.

   POR QUÉ SE GUARDA CON `cache.put` Y NO `cache.addAll`: `addAll` es atómico
   (si un tile falla, no guarda ninguno) y además descarga todo a la vez. Aquí
   interesa que un tile caído no invalide los otros 5.999.
   ========================================================================== */

let cancelarTiles = false;
/* Controles en vuelo, para abortarlos al pulsar «Detener». Sin esto, las 6
   peticiones activas seguían descargando hasta 12 s cada una y el botón
   parecía no responder. */
let controlesTiles = [];

/* Quita un control ya terminado de la lista de abortables. Se filtra en el
   sitio para no dejar crecer el array durante una descarga de miles de
   tiles. */
function quitarControl(control) {
    const i = controlesTiles.indexOf(control);
    if (i !== -1) controlesTiles.splice(i, 1);
}

/* Aborta TODAS las peticiones en vuelo. Lo llama el mensaje CANCELAR_TILES. */
function abortarTiles() {
    cancelarTiles = true;
    const enVuelo = controlesTiles.slice();
    controlesTiles.length = 0;
    enVuelo.forEach(function (c) {
        try { c.abort(); } catch (e) { /* ya abortado */ }
    });
}

function contarTilesCache() {
    return caches.open(CACHE_TILES).then(function (cache) {
        return cache.keys();
    }).then(function (claves) {
        return { total: claves.length };
    }).catch(function () {
        return { total: 0 };
    });
}

function descargarTiles(urls, paralelo, cliente) {
    cancelarTiles = false;
    controlesTiles = [];
    const total = urls.length;
    if (!total) {
        avisarCliente(cliente, { type: 'TILES_FIN', ok: 0, fallos: 0, total: 0, cancelado: false });
        return;
    }

    const limite = Math.max(1, Math.min(8, paralelo || 6));
    let siguiente = 0;
    let ok = 0;
    let fallos = 0;
    let terminados = 0;
    let ultimoAviso = 0;
    /* Cola de reintentos: cuando un tile falla por red (no por 404), se
       vuelve a encolar al final en vez de darlo por perdido. Sin esto, un
       parpadeo del Wi-Fi dejaba cientos de tiles sin descargar y el usuario
       tenía que volver a empezar de cero. */
    let pendientesReintento = [];
    let ronda = 0;
    const MAX_RONDAS = 3;

    function avisarProgreso(forzar) {
        const ahora = Date.now();
        /* Se avisa cada 150 ms como mucho: 6.000 postMessage saturarían el
           hilo de la ventana y la barra se vería a tirones. */
        if (!forzar && ahora - ultimoAviso < 150) return;
        ultimoAviso = ahora;
        avisarCliente(cliente, {
            type: 'TILES_PROGRESO',
            terminados: terminados,
            ok: ok,
            fallos: fallos,
            total: total,
            ronda: ronda,
            porcentaje: Math.round((terminados / total) * 100)
        });
    }

    /* Espera progresiva antes de reintentar. Un Wi-Fi que parpadea suele
       volver en menos de un segundo; no tiene sentido machacar el servidor.
       Tras 3 rondas se acepta el fallo para no quedarse en bucle. */
    function esperarReintento() {
        const ms = 800 * Math.pow(2, Math.max(0, ronda - 1));
        return new Promise(function (r) { setTimeout(r, ms); });
    }

    function uno(url, esReintento) {
        if (cancelarTiles) return Promise.resolve();

        return caches.open(CACHE_TILES).then(function (cache) {
            return cache.match(url).then(function (yaEsta) {
                /* Ya descargado: no se vuelve a pedir. Así reanudar una
                   descarga cortada no repite trabajo. */
                if (yaEsta) {
                    ok++;
                    terminados++;
                    avisarProgreso(false);
                    return null;
                }
                /* TIMEOUT OBLIGATORIO. Sin él, un tile que el servidor acepta
                   pero nunca responde (conexión que se cae a medias, proxy
                   corporativo que retiene la petición) deja la promesa
                   colgada PARA SIEMPRE. Como `siguienteTanda()` espera a
                   toda la tanda, la descarga se queda al 89 % sin avanzar y
                   sin error visible: exactamente el síntoma reportado.

                   Con `AbortController` a 12 s, ese tile cuenta como fallo y
                   la tanda continúa. El tile se reintenta en la siguiente
                   pasada porque no quedó en caché. */
                const control = new AbortController();
                controlesTiles.push(control);
                const reloj = setTimeout(function () { control.abort(); }, 12000);

                return fetch(url, {
                    mode: 'cors',
                    credentials: 'omit',
                    signal: control.signal
                })
                    .then(function (respuesta) {
                        clearTimeout(reloj);
                        quitarControl(control);
                        if (!respuesta || !respuesta.ok) {
                            /* 404/403 no se reintentan: el tile no existe o
                               no está permitido, insistir no lo arregla. */
                            const definitivo = respuesta
                                && (respuesta.status === 404 || respuesta.status === 403);
                            if (definitivo) {
                                fallos++;
                                terminados++;
                            } else if (!esReintento) {
                                pendientesReintento.push(url);
                            } else {
                                fallos++;
                                terminados++;
                            }
                            avisarProgreso(false);
                            return null;
                        }
                        return cache.put(url, respuesta.clone()).then(function () {
                            ok++;
                            terminados++;
                            avisarProgreso(false);
                        }).catch(function () {
                            fallos++;
                            terminados++;
                            avisarProgreso(false);
                        });
                    })
                    .catch(function () {
                        clearTimeout(reloj);
                        quitarControl(control);
                        /* Fallo de RED (sin conexión, abortado, DNS). Se
                           reintenta salvo que ya estemos en la última ronda. */
                        if (!esReintento) {
                            pendientesReintento.push(url);
                        } else {
                            fallos++;
                            terminados++;
                        }
                        avisarProgreso(false);
                    });
            });
        }).catch(function () {
            fallos++;
            terminados++;
            avisarProgreso(false);
        });
    }

    function siguienteTanda() {
        /* `cancelarTiles` se comprueba en CADA tanda, no solo al principio.
           Antes solo se miraba al entrar a `uno()`, así que al pulsar
           «Detener» las 6 peticiones en vuelo seguían su curso y la tanda
           siguiente arrancaba igual: el botón parecía no hacer nada. */
        if (cancelarTiles) return Promise.resolve();

        /* ¿Quedan tiles por pedir en esta ronda? */
        const quedanEnRonda = siguiente < total;
        if (!quedanEnRonda) {
            /* Ronda terminada. Si hubo fallos de red y quedan rondas, se
               reprocesan SOLO esos tiles, con una espera progresiva. */
            if (pendientesReintento.length && ronda < MAX_RONDAS) {
                ronda++;
                const enEspera = pendientesReintento.slice();
                pendientesReintento = [];
                avisarCliente(cliente, {
                    type: 'TILES_REINTENTO',
                    ronda: ronda,
                    pendientes: enEspera.length
                });
                return esperarReintento().then(function () {
                    let i = 0;
                    function tandaReintento() {
                        if (cancelarTiles || i >= enEspera.length) return Promise.resolve();
                        const tanda = [];
                        for (let k = 0; k < limite && i < enEspera.length; k++) {
                            tanda.push(uno(enEspera[i++], true));
                        }
                        return Promise.all(tanda).then(function () {
                            return new Promise(function (r) { setTimeout(r, 0); });
                        }).then(tandaReintento);
                    }
                    return tandaReintento();
                }).then(function () {
                    /* Tras la ronda de reintento, se vuelve a evaluar: si
                       quedaron fallos y hay más rondas, se repite. */
                    return siguienteTanda();
                });
            }
            return Promise.resolve();
        }

        const tanda = [];
        for (let i = 0; i < limite && siguiente < total; i++) {
            tanda.push(uno(urls[siguiente++], false));
        }
        return Promise.all(tanda).then(function () {
            /* Se cede el hilo antes de la siguiente tanda para que el mensaje
               CANCELAR_TILES llegue a procesarse: un bucle de promesas
               resueltas puede monopolizar el event loop del service worker y
               dejar los mensajes en cola hasta el final. */
            return new Promise(function (r) { setTimeout(r, 0); });
        }).then(siguienteTanda);
    }

    siguienteTanda().then(function () {
        avisarProgreso(true);
        avisarCliente(cliente, {
            type: 'TILES_FIN',
            ok: ok,
            fallos: fallos,
            total: total,
            cancelado: cancelarTiles
        });
    });
}

/* Responder SOLO a la ventana que pidió la descarga. */
function avisarCliente(cliente, mensaje) {
    try {
        if (cliente && typeof cliente.postMessage === 'function') {
            cliente.postMessage(mensaje);
        }
    } catch (e) { /* una ventana cerrada no debe romper la descarga */ }
}

/* PNG transparente de 1×1, en base64. Se devuelve cuando no hay red ni caché
   para un tile: Leaflet pinta el hueco en gris en vez del icono de imagen
   rota, que daría la impresión de que el mapa está averiado. */
let TILE_VACIO = null;
function tileVacio() {
    if (TILE_VACIO) return TILE_VACIO.clone();
    const b64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk'
        + 'YPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    TILE_VACIO = new Response(bytes, {
        status: 200,
        headers: { 'Content-Type': 'image/png', 'Content-Length': String(bytes.length) }
    });
    return TILE_VACIO.clone();
}

self.addEventListener('message', function (evento) {
    const datos = evento.data || {};

    /* ---------------- DESCARGA MASIVA DE TILES ----------------
       La lanza la ventana con la lista de URLs ya calculada. El service
       worker solo descarga y reporta progreso; el cálculo de qué tiles hacen
       falta lo hace `app.js`, que es quien conoce los bounds y el zoom.

       Se usa `event.source.postMessage` para responder SOLO a la ventana que
       pidió la descarga. Un `clients.matchAll` avisaría también a otras
       pestañas abiertas, que no están esperando nada.

       CANCELACIÓN: la ventana manda `CANCELAR_TILES`; se pone la bandera y el
       bucle corta en el siguiente tile. No se aborta la petición en vuelo
       (fetch no lo permite de forma fiable), pero se deja de descargar. */
    if (datos.type === 'DESCARGAR_TILES') {
        descargarTiles(datos.urls || [], datos.paralelo || 6, evento.source);
        return;
    }

    if (datos.type === 'CANCELAR_TILES') {
        abortarTiles();
        return;
    }

    if (datos.type === 'ESTADO_TILES') {
        contarTilesCache().then(function (info) {
            if (evento.source) {
                evento.source.postMessage({ type: 'ESTADO_TILES', datos: info });
            }
        });
        return;
    }

    if (datos.type === 'BORRAR_TILES') {
        caches.delete(CACHE_TILES).then(function () {
            if (evento.source) {
                evento.source.postMessage({ type: 'TILES_BORRADOS' });
            }
        });
        return;
    }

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
       2b. TILES DEL MAPA — Cache-First.
       Va ANTES del filtro por cliente porque el mapa vive en Bombeo.aspx y
       el shell del service worker se registró desde Registro-Diario.aspx.
       Un tile es inmutable: si está en caché, es la respuesta correcta y no
       hace falta preguntar al servidor. Sin esto, el mapa no funciona sin
       conexión aunque los tiles se hayan descargado.
       ------------------------------------------------------------------ */
    if (esTileDeMapa(URLobj)) {
        evento.respondWith(
            caches.open(CACHE_TILES).then(function (cache) {
                return cache.match(peticion.url).then(function (guardado) {
                    if (guardado) return guardado;
                    return fetch(peticion).then(function (respuesta) {
                        if (respuesta && respuesta.ok) {
                            const copia = respuesta.clone();
                            cache.put(peticion.url, copia).catch(function () { return null; });
                        }
                        return respuesta;
                    });
                });
            }).catch(function () {
                /* CUALQUIER fallo de la cadena (caché no disponible, red
                   caída, cuota llena) termina aquí. Sin este catch externo la
                   promesa de `respondWith` se rechazaba y el navegador
                   registraba «The FetchEvent ... promise was rejected» por
                   cada tile: decenas de errores por segundo y el mapa
                   arrastrándose.

                   Se devuelve un PNG transparente: el hueco se ve gris, no
                   como imagen rota. */
                return tileVacio();
            })
        );
        return;
    }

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
        }).catch(function () {
            /* Si la propia consulta de cliente falla, se va a la red sin
               caché en lugar de dejar la promesa rechazada. */
            return fetch(peticion);
        })
    );
});
