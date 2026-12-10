/* ============================================================================
   DESCARGA DEL MAPA PARA USO SIN CONEXIÓN — capa de ventana.

   El service worker (`pages/sw-registro-diario.js`) sabe descargar y guardar
   tiles, pero NO sabe qué tiles hacen falta: eso depende de los bounds y del
   zoom, que solo conoce el mapa. Este módulo calcula la lista y se la manda.

   FLUJO
     1. `MapaOffline.abrir()`   -> panel con las dos opciones y el estado real
     2. `calcularTiles(zMin,zMax)` -> lista de URLs (matemática de slippy map)
     3. `descargar()`           -> manda la lista al SW y pinta la barra
     4. El SW responde `TILES_PROGRESO` / `TILES_FIN`

   POR QUÉ SE CALCULAN LAS URLs AQUÍ Y NO EN EL SW
     El service worker no tiene acceso a `CONFIG.mapa.bounds` ni al mapa de
     Leaflet. Duplicar esa configuración allí sería tener dos fuentes de
     verdad para el área de descarga.

   POR QUÉ SE DESCARTA EL ZOOM 16+
     Medido sobre la concesión (10.86–11.24 N, -72.92–-72.42 O):
       zoom 13 ->    130 tiles (~3 MB)
       zoom 14 ->    432 tiles (~11 MB)
       zoom 15 ->  1.692 tiles (~41 MB)
       zoom 16 ->  6.624 tiles (~162 MB)
     Hasta 15 son ~56 MB, razonable para una tablet. El 16 multiplica por 4
     y no aporta detalle útil para ubicar tajos y líneas.
   ========================================================================== */

(function (global) {
    "use strict";

    var estado = {
        panel: null,
        descargando: false,
        cancelado: false,
        urls: [],
        total: 0,
        tiles: 0,
        eliminando: false
    };

    /* Mismo nombre que en el service worker. Se lee directamente desde la
       ventana para no depender del ciclo de vida del SW al consultar el
       estado. Si cambia allí, hay que cambiarlo aquí. */
    var CACHE_TILES = 'bombeo-tiles-v1';

    /* ---------------- Matemática de tiles (slippy map) ----------------
       Convierte lat/lon a la coordenada de tile en un zoom dado. Es la
       fórmula estándar de OpenStreetMap; Esri usa el mismo esquema con los
       ejes y/x invertidos, así que se genera una URL para cada proveedor. */
    function lng2tile(lon, z) {
        return Math.floor((lon + 180) / 360 * Math.pow(2, z));
    }

    function lat2tile(lat, z) {
        var rad = lat * Math.PI / 180;
        return Math.floor(
            (1 - Math.log(Math.tan(rad) + 1 / Math.cos(rad)) / Math.PI) / 2 * Math.pow(2, z)
        );
    }

    /* ZONA DE TRABAJO: el corredor donde están los tajos con bombas.
       Descargar el rectángulo COMPLETO de la concesión a zoom 17 son 34.921
       tiles (~850 MB) e incluye media Guajira sin nada que mirar.

       Este recuadro cubre Tabaco, La Puente, EWP, Embalse 140, CRS y Laguna
       de Retención — donde están todas las líneas del sistema:
         zoom 14:     54 tiles (~1,3 MB)
         zoom 15:    187 tiles (~4,6 MB)
         zoom 16:    672 tiles (~16 MB)
         zoom 17:  2.583 tiles (~63 MB)
       Total 9-17 dentro de este recuadro: ~6.500 tiles (~160 MB).

       Se usa SOLO para zooms >= 14. La vista general (9-13) mantiene el
       rectángulo completo de CONFIG.mapa.bounds, porque ahí sí interesa ver
       toda la mina. */
    var ZONA_TRABAJO = {
        sur: 11.06,
        norte: 11.17,
        oeste: -72.69,
        este: -72.52
    };

    /* Lista de URLs de un rango de zooms dentro de los bounds del mapa.
       `proveedor` decide la plantilla:
         satelite -> {z}/{y}/{x}   (Esri)
         calles   -> {z}/{x}/{y}   (OSM) */
    function calcularTiles(zMin, zMax, proveedor) {
        var mapa = (global.CONFIG && CONFIG.mapa) || {};
        var b = mapa.bounds;
        if (!b || !b.length) return [];

        var surTotal = Math.min(b[0][0], b[1][0]);
        var norteTotal = Math.max(b[0][0], b[1][0]);
        var oesteTotal = Math.min(b[0][1], b[1][1]);
        var esteTotal = Math.max(b[0][1], b[1][1]);

        var capas = (mapa.baseLayers || {});
        var capa = capas[proveedor] || capas.satelite;
        if (!capa || !capa.url) return [];
        var plantilla = capa.url;

        var urls = [];
        for (var z = zMin; z <= zMax; z++) {
            /* Hasta zoom 13 se usa la concesión completa; de 14 en adelante,
               solo el corredor de trabajo. Así la descarga no explota. */
            var usarTrabajo = z >= 14;
            var sur = usarTrabajo ? Math.max(surTotal, ZONA_TRABAJO.sur) : surTotal;
            var norte = usarTrabajo ? Math.min(norteTotal, ZONA_TRABAJO.norte) : norteTotal;
            var oeste = usarTrabajo ? Math.max(oesteTotal, ZONA_TRABAJO.oeste) : oesteTotal;
            var este = usarTrabajo ? Math.min(esteTotal, ZONA_TRABAJO.este) : esteTotal;

            var x0 = lng2tile(oeste, z);
            var x1 = lng2tile(este, z);
            /* lat2tile crece hacia el SUR: el norte tiene la y menor. */
            var y0 = lat2tile(norte, z);
            var y1 = lat2tile(sur, z);
            for (var x = x0; x <= x1; x++) {
                for (var y = y0; y <= y1; y++) {
                    var u = plantilla
                        .replace('{z}', z)
                        .replace('{y}', y)
                        .replace('{x}', x)
                        /* OSM usa {s} para el subdominio; se fija en «a»
                           para no multiplicar la descarga por 3. */
                        .replace('{s}', 'a');
                    urls.push(u);
                }
            }
        }
        return urls;
    }

    /* ---------------- Comunicación con el service worker ----------------
       OJO CON `controller`: la PRIMERA vez que se registra un service worker
       vale `null` hasta que este toma el control de la página. Comprobar solo
       `controller` hacía que el panel dijera "sin service worker" en la
       primera visita, aunque el registro estuviera en marcha.

       El orden correcto es:
         1. `navigator.serviceWorker.ready` -> espera a que haya uno ACTIVO
         2. si `controller` sigue siendo null, se fuerza `clients.claim()`
            recargando el control, o se espera a `controllerchange`

       `cuandoHayaSW()` devuelve una promesa que se resuelve con el SW listo
       o con `null` si no hay (navegador sin soporte, modo privado, bloqueo). */
    function cuandoHayaSW() {
        if (!('serviceWorker' in navigator)) return Promise.resolve(null);

        return navigator.serviceWorker.ready.then(function (reg) {
            if (navigator.serviceWorker.controller) return reg.active || true;

            /* Hay registro activo pero la página aún no está controlada.
               `controllerchange` llega en cuanto `clients.claim()` surte
               efecto; se espera con un tope de 3 s para no colgar la UI. */
            return new Promise(function (resolver) {
                var hecho = false;
                function listo() {
                    if (hecho) return;
                    hecho = true;
                    resolver(reg.active || true);
                }
                navigator.serviceWorker.addEventListener('controllerchange', listo, { once: true });
                setTimeout(function () {
                    if (navigator.serviceWorker.controller) { listo(); return; }
                    /* Último recurso: pedir al SW activo que reclame. */
                    try {
                        if (reg.active && reg.active.postMessage) {
                            reg.active.postMessage({ type: 'SKIP_WAITING' });
                        }
                    } catch (e) { /* ignorado */ }
                    setTimeout(listo, 1200);
                }, 1800);
            });
        }).catch(function () {
            return null;
        });
    }

    function enviar(mensaje) {
        /* Se usa el SW activo del registro, no `controller`: tras
           `clients.claim()` ambos apuntan al mismo, pero el registro está
           disponible antes. */
        var reg = navigator.serviceWorker && navigator.serviceWorker.controller;
        if (reg) {
            reg.postMessage(mensaje);
            return true;
        }
        return false;
    }

    function swListo() {
        return !!(navigator.serviceWorker && navigator.serviceWorker.controller);
    }

    /* ---------------- Panel ---------------- */
    function abrir() {
        if (estado.panel) {
            /* En PANTALLA COMPLETA el navegador solo pinta el subárbol del
               elemento que está en fullscreen. Si el panel vive en <body> y
               el mapa está en fullscreen, el panel queda fuera de lo pintado
               y no se ve: el botón parece no hacer nada. */
            reubicarEnFullscreen();
            estado.panel.hidden = false;
            /* Se limpia cualquier estilo en línea que haya dejado el cambio
               de fullscreen; el CSS ya define posición y tamaño. */
            estado.panel.style.position = '';
            estado.panel.style.inset = '';
            estado.panel.style.zIndex = '';
            /* Si se cerró con la confirmación de borrado abierta, no debe
               reaparecer al volver a abrir el panel. */
            var caja = estado.panel.querySelector('[data-mo-confirmar]');
            if (caja) caja.hidden = true;
            preguntarEstado();
            return;
        }
        construirPanel();
        preguntarEstado();
    }

    /* Mueve el panel dentro del elemento en fullscreen (o de vuelta a <body>).
       Se llama al abrir y también al cambiar de modo, porque el usuario puede
       entrar o salir de pantalla completa con el panel ya abierto. */
    function reubicarEnFullscreen() {
        if (!estado.panel) return;
        var destino = document.fullscreenElement || document.body;
        if (estado.panel.parentNode !== destino) {
            destino.appendChild(estado.panel);
        }
    }

    document.addEventListener('fullscreenchange', function () {
        reubicarEnFullscreen();
        /* El contenedor del mapa en fullscreen tiene `transform` y
           `overflow: hidden`, lo que puede recortar un hijo `position: fixed`.
           Se fuerza el panel a la capa superior del elemento en fullscreen. */
        if (estado.panel && !estado.panel.hidden) {
            estado.panel.style.position = 'fixed';
            estado.panel.style.inset = '0';
            estado.panel.style.zIndex = '2147483000';
        }
    });

    function cerrar() {
        if (estado.panel) estado.panel.hidden = true;
    }

    function construirPanel() {
        var cont = document.createElement('div');
        cont.className = 'mapa-offline-panel';
        cont.setAttribute('role', 'dialog');
        cont.setAttribute('aria-modal', 'false');
        cont.setAttribute('aria-labelledby', 'mapa-offline-titulo');

        cont.innerHTML = ''
            + '<div class="mo-caja">'
            + '  <header class="mo-head">'
            + '    <div>'
            + '      <h3 id="mapa-offline-titulo"><i class="fas fa-download" aria-hidden="true"></i> Mapa sin conexión</h3>'
            + '      <p class="mo-sub">Descarga los mapas para que estén disponibles sin red.</p>'
            + '    </div>'
            + '    <button type="button" class="mo-cerrar" data-mo-cerrar aria-label="Cerrar">'
            + '      <i class="fas fa-times" aria-hidden="true"></i></button>'
            + '  </header>'
            + '  <div class="mo-estado" data-mo-estado>Comprobando…</div>'
            + '  <div class="mo-opciones">'
            + '    <label class="mo-op">'
            + '      <input type="checkbox" data-mo-op="base" checked>'
            + '      <span class="mo-op-txt">'
            + '        <b>Vista general <span class="mo-tag mo-tag-ob">incluido</span></b>'
            + '        <em>Zooms 9–13 · ~5 MB · La mina completa</em>'
            + '      </span>'
            + '    </label>'
            + '    <label class="mo-op">'
            + '      <input type="checkbox" data-mo-op="campo">'
            + '      <span class="mo-op-txt">'
            + '        <b>Detalle de trabajo <span class="mo-tag mo-tag-op">opcional</span></b>'
            + '        <em>Zooms 14–15 · ~51 MB · Tajos y líneas en detalle</em>'
            + '      </span>'
            + '    </label>'
            + '    <label class="mo-op">'
            + '      <input type="checkbox" data-mo-op="alta">'
            + '      <span class="mo-op-txt">'
            + '        <b>Alta resolución <span class="mo-tag mo-tag-op">opcional</span></b>'
            + '        <em>Zooms 16–17 · ~79 MB · Calles, equipos y detalle fino</em>'
            + '      </span>'
            + '    </label>'
            + '  </div>'
            + '  <div class="mo-progreso" data-mo-progreso hidden>'
            + '    <div class="mo-barra"><span data-mo-barra></span></div>'
            + '    <div class="mo-datos">'
            + '      <span data-mo-pct>0 %</span>'
            + '      <span data-mo-detalle>Preparando…</span>'
            + '    </div>'
            + '    <div class="mo-tiempo" data-mo-tiempo></div>'
            + '  </div>'
            + '  <div class="mo-almacen" data-mo-almacen hidden>'
            + '    <span class="mo-almacen-txt" data-mo-almacen-txt></span>'
            + '    <button type="button" class="mo-btn mo-btn-peligro" data-mo-borrar>'
            + '      <i class="fas fa-trash-alt" aria-hidden="true"></i> Eliminar mapas</button>'
            + '  </div>'
            + '  <div class="mo-confirmar" data-mo-confirmar hidden>'
            + '    <span class="mo-confirmar-txt">¿Eliminar los mapas guardados en este equipo?</span>'
            + '    <div class="mo-confirmar-btns">'
            + '      <button type="button" class="mo-btn mo-btn-sec" data-mo-borrar-no>Cancelar</button>'
            + '      <button type="button" class="mo-btn mo-btn-peligro" data-mo-borrar-si>'
            + '        <i class="fas fa-trash-alt" aria-hidden="true"></i> Sí, eliminar</button>'
            + '    </div>'
            + '  </div>'
            + '  <footer class="mo-pie">'
            + '    <button type="button" class="mo-btn mo-btn-sec" data-mo-cerrar>Cancelar</button>'
            + '    <button type="button" class="mo-btn mo-btn-pri" data-mo-descargar>'
            + '      <i class="fas fa-download" aria-hidden="true"></i> Descargar</button>'
            + '    <button type="button" class="mo-btn mo-btn-pri" data-mo-cancelar hidden>'
            + '      <i class="fas fa-stop" aria-hidden="true"></i> Detener</button>'
            + '  </footer>'
            + '</div>';

        document.body.appendChild(cont);
        estado.panel = cont;

        cont.addEventListener('click', function (ev) {
            if (ev.target.closest('[data-mo-cerrar]')) { cerrar(); return; }
            if (ev.target.closest('[data-mo-descargar]')) { descargar(); return; }
            if (ev.target.closest('[data-mo-borrar]')) { pedirConfirmacion(); return; }
            if (ev.target.closest('[data-mo-borrar-no]')) { ocultarConfirmacion(); return; }
            if (ev.target.closest('[data-mo-borrar-si]')) { borrarMapas(); return; }
            if (ev.target.closest('[data-mo-cancelar]')) {
                estado.cancelado = true;
                enviar({ type: 'CANCELAR_TILES' });
            }
        });
    }

    /* ---------------- Eliminar los mapas guardados ----------------
       La Cache API se borra DIRECTAMENTE desde la ventana, igual que se lee
       en `preguntarEstado()`. El service worker tiene su propio manejador
       `BORRAR_TILES`, pero pasa por el ciclo de vida del SW y puede no
       responder tras un F5. Borrar la caché no necesita al SW: el nombre es
       el mismo y la operación es idéntica. */
    function pedirConfirmacion() {
        if (estado.descargando) return;
        var caja = estado.panel.querySelector('[data-mo-confirmar]');
        var almacen = estado.panel.querySelector('[data-mo-almacen]');
        if (almacen) almacen.hidden = true;
        if (caja) caja.hidden = false;
    }

    function ocultarConfirmacion() {
        var caja = estado.panel && estado.panel.querySelector('[data-mo-confirmar]');
        if (caja) caja.hidden = true;
        pintarAlmacen(estado.tiles);
    }

    function borrarMapas() {
        if (!estado.panel || estado.eliminando) return;
        if (!('caches' in window)) { ocultarConfirmacion(); return; }

        estado.eliminando = true;
        var caja = estado.panel.querySelector('[data-mo-confirmar]');
        if (caja) caja.hidden = true;
        pintarEstado('Eliminando los mapas guardados…', false);

        caches.delete(CACHE_TILES).then(function (ok) {
            estado.eliminando = false;
            estado.tiles = 0;
            pintarAlmacen(0);
            /* El SW también borra los tiles vacíos de su caché de respaldo;
               se le avisa para que descarte su contador en memoria. */
            enviar({ type: 'BORRAR_TILES' });
            pintarEstado(ok
                ? 'Mapas eliminados. Este equipo ya no guarda el mapa sin conexión.'
                : 'No había mapas guardados que eliminar.', false);
        }).catch(function () {
            estado.eliminando = false;
            pintarEstado('No se pudieron eliminar los mapas. '
                + 'Cierra otras pestañas de la intranet y vuelve a intentarlo.', true);
        });
    }

    /* Bloque inferior con el recuento y el botón de eliminar. Solo aparece
       cuando hay algo descargado: un botón de borrar junto a «Todavía no hay
       mapas» solo confunde. */
    function pintarAlmacen(n) {
        if (!estado.panel) return;
        estado.tiles = n || 0;
        var caja = estado.panel.querySelector('[data-mo-almacen]');
        var txt = estado.panel.querySelector('[data-mo-almacen-txt]');
        if (!caja) return;
        caja.hidden = !estado.tiles || estado.descargando;
        if (txt) {
            txt.textContent = 'Ocupa espacio en este equipo: '
                + estado.tiles.toLocaleString('es-CO') + ' tiles guardados.';
        }
    }

    function preguntarEstado() {
        pintarEstado('Comprobando el almacenamiento del equipo…', false);

        /* LECTURA DIRECTA DE LA CACHÉ, SIN PASAR POR EL SERVICE WORKER.
           Antes se preguntaba al SW con `ESTADO_TILES`. Eso fallaba tras un F5
           porque el SW solo puede responder a la ventana que originó el
           mensaje (`event.source`), y en una recarga esa referencia puede
           haberse perdido: la respuesta nunca llegaba y el panel se quedaba
           con el texto inicial, como si no hubiera nada descargado.

           La Cache API es accesible desde la ventana, así que se cuenta
           directamente. Es más fiable y no depende del ciclo de vida del SW. */
        if (!('caches' in window)) {
            pintarEstado('Este navegador no permite guardar el mapa. '
                + 'Abre la página en una ventana normal (no en modo InPrivate).', true);
            return;
        }

        caches.open(CACHE_TILES).then(function (cache) {
            return cache.keys();
        }).then(function (claves) {
            var n = (claves && claves.length) || 0;
            pintarAlmacen(n);
            pintarEstado(n
                ? 'Ya hay ' + n.toLocaleString('es-CO') + ' tiles guardados en este equipo.'
                : 'Todavía no hay mapas descargados en este equipo.', false);
        }).catch(function () {
            pintarEstado('No se pudo leer el almacenamiento del equipo.', true);
        });
    }

    function pintarEstado(texto, esError) {
        var el = estado.panel && estado.panel.querySelector('[data-mo-estado]');
        if (!el) return;
        el.textContent = texto;
        el.classList.toggle('is-error', !!esError);
    }

    /* ---------------- Descarga ---------------- */
    function descargar() {
        if (estado.descargando) return;

        var opBase = estado.panel.querySelector('[data-mo-op="base"]');
        var opCampo = estado.panel.querySelector('[data-mo-op="campo"]');
        var opAlta = estado.panel.querySelector('[data-mo-op="alta"]');
        var quiereBase = !!(opBase && opBase.checked);
        var quiereCampo = !!(opCampo && opCampo.checked);
        var quiereAlta = !!(opAlta && opAlta.checked);

        if (!quiereBase && !quiereCampo && !quiereAlta) {
            pintarEstado('Selecciona al menos una opción.', true);
            return;
        }

        /* El service worker puede tardar en tomar el control la primera vez.
           En lugar de rechazar la descarga, se espera y se continúa: el
           usuario ya pulsó «Descargar» y no tiene por qué volver a hacerlo. */
        pintarEstado('Preparando la descarga…', false);
        cuandoHayaSW().then(function (sw) {
            if (!sw) {
                pintarEstado('No se puede descargar: este navegador no permite '
                    + 'guardar el mapa. Abre la página en una ventana normal '
                    + '(no en modo InPrivate).', true);
                return;
            }
            lanzarDescarga(quiereBase, quiereCampo, quiereAlta);
        });
    }

    /* Rangos por bloque. Se descargan como bloques CONTIGUOS para que la
       caché quede coherente: si se pide 9-13 y 16-17 sin el 14-15, al hacer
       zoom entre 13 y 16 se verían huecos. Por eso cada opción arrastra las
       anteriores: marcar «alta resolución» implica bajar 9-17 completo. */
    function rangoDeOpciones(quiereBase, quiereCampo, quiereAlta) {
        if (quiereAlta) return { zMin: 9, zMax: 17 };
        if (quiereCampo) return { zMin: 9, zMax: 15 };
        if (quiereBase) return { zMin: 9, zMax: 13 };
        return { zMin: 9, zMax: 13 };
    }

    function lanzarDescarga(quiereBase, quiereCampo, quiereAlta) {
        var rango = rangoDeOpciones(quiereBase, quiereCampo, quiereAlta);
        var urls = calcularTiles(rango.zMin, rango.zMax, 'satelite');

        if (!urls.length) {
            pintarEstado('No se pudieron calcular los tiles. Revisa CONFIG.mapa.bounds.', true);
            return;
        }

        estado.urls = urls;
        estado.total = urls.length;
        estado.descargando = true;
        estado.cancelado = false;

        estado.panel.querySelector('[data-mo-progreso]').hidden = false;
        estado.panel.querySelector('[data-mo-descargar]').hidden = true;
        estado.panel.querySelector('[data-mo-cancelar]').hidden = false;
        estado.panel.querySelector('[data-mo-almacen]').hidden = true;
        estado.panel.querySelector('[data-mo-confirmar]').hidden = true;
        ['base', 'campo', 'alta'].forEach(function (k) {
            var el = estado.panel.querySelector('[data-mo-op="' + k + '"]');
            if (el) el.disabled = true;
        });

        actualizarBarra(0, 0, urls.length);
        pintarEstado('Descargando ' + urls.length.toLocaleString('es-CO')
            + ' tiles (zooms ' + rango.zMin + '–' + rango.zMax
            + '). Puedes seguir usando el mapa mientras baja.', false);
        enviar({ type: 'DESCARGAR_TILES', urls: urls, paralelo: 6 });
    }

    /* Marca de tiempo del inicio, para estimar el tiempo restante con la
       velocidad REAL de esta red en este momento, no con una constante. */
    var inicio = 0;

    function actualizarBarra(hechos, fallos, total) {
        if (!estado.panel) return;
        if (!inicio) inicio = Date.now();

        var pct = total ? Math.round((hechos / total) * 100) : 0;
        estado.panel.querySelector('[data-mo-barra]').style.width = pct + '%';
        estado.panel.querySelector('[data-mo-pct]').textContent = pct + ' %';
        estado.panel.querySelector('[data-mo-detalle]').textContent =
            hechos.toLocaleString('es-CO') + ' de ' + total.toLocaleString('es-CO')
            + ' tiles' + (fallos ? ' · ' + fallos + ' con error' : '');

        var seg = (Date.now() - inicio) / 1000;
        var el = estado.panel.querySelector('[data-mo-tiempo]');
        if (!el) return;
        if (hechos < 5 || seg < 2) {
            el.textContent = 'Calculando tiempo restante…';
            return;
        }
        var porSeg = hechos / seg;
        var restantes = Math.max(0, total - hechos);
        var segRestantes = porSeg > 0 ? restantes / porSeg : 0;
        el.textContent = restantes
            ? 'Quedan ~' + formatoTiempo(segRestantes) + ' · ' + Math.round(porSeg) + ' tiles/s'
            : 'Finalizando…';
    }

    function formatoTiempo(seg) {
        if (seg < 60) return Math.max(1, Math.round(seg)) + ' s';
        var min = Math.floor(seg / 60);
        var s = Math.round(seg % 60);
        return min + ' min' + (s ? ' ' + s + ' s' : '');
    }

    function terminar(datos) {
        estado.descargando = false;
        inicio = 0;
        if (!estado.panel) return;

        estado.panel.querySelector('[data-mo-descargar]').hidden = false;
        estado.panel.querySelector('[data-mo-cancelar]').hidden = true;
        ['base', 'campo', 'alta'].forEach(function (k) {
            var el = estado.panel.querySelector('[data-mo-op="' + k + '"]');
            if (el) el.disabled = false;
        });

        var t = estado.panel.querySelector('[data-mo-tiempo]');
        if (datos.cancelado) {
            if (t) t.textContent = 'Descarga detenida. Puedes reanudarla: '
                + 'lo ya descargado no se vuelve a bajar.';
            pintarEstado('Descarga cancelada.', false);
            preguntarEstado();
            return;
        }
        if (datos.fallos) {
            /* CON FALLOS: se dice cuántos y qué hacer. Volver a pulsar
               «Descargar» reintenta SOLO esos, porque los ya guardados se
               saltan al estar en caché. */
            if (t) {
                t.textContent = 'Quedaron ' + datos.fallos.toLocaleString('es-CO')
                    + ' tiles sin descargar (la conexión se interrumpió). '
                    + 'Pulsa «Descargar» otra vez: solo baja los que faltan.';
            }
            pintarEstado('Descarga incompleta: ' + datos.ok.toLocaleString('es-CO')
                + ' guardados, ' + datos.fallos.toLocaleString('es-CO') + ' pendientes.', false);
            preguntarEstado();
            return;
        }
        if (t) t.textContent = 'Listo. El mapa ya funciona sin conexión.';
        pintarEstado('Mapa guardado: ' + datos.ok.toLocaleString('es-CO') + ' tiles.', false);
        preguntarEstado();
    }

    /* ---------------- Escucha del service worker ---------------- */
    if ('serviceWorker' in navigator) {
        navigator.serviceWorker.addEventListener('message', function (evento) {
            var d = evento.data || {};
            if (d.type === 'TILES_PROGRESO') {
                actualizarBarra(d.terminados, d.fallos, d.total);
                return;
            }
            if (d.type === 'TILES_REINTENTO') {
                pintarEstado('Se perdió la conexión. Reintentando ' +
                    d.pendientes.toLocaleString('es-CO') + ' tiles (intento ' +
                    d.ronda + ' de 3)…', false);
                return;
            }
            if (d.type === 'TILES_FIN') { terminar(d); return; }
            if (d.type === 'TILES_BORRADOS') {
                preguntarEstado();
            }
        });
    }

    /* ---------------- Conexión: aviso al usuario ----------------
       Durante una descarga larga, perder el Wi-Fi no debe dejar el panel mudo
       ni hacer creer que se colgó. Se muestra un aviso y, al volver la
       conexión, se dice que se reanuda. El service worker reintenta solo; el
       panel solo informa. */
    window.addEventListener('offline', function () {
        if (!estado.descargando || !estado.panel) return;
        pintarEstado('Sin conexión. La descarga está en pausa y se reanudará '
            + 'sola cuando vuelva la red.', true);
        var t = estado.panel.querySelector('[data-mo-tiempo]');
        if (t) t.textContent = 'Esperando conexión…';
    });

    window.addEventListener('online', function () {
        if (!estado.descargando || !estado.panel) return;
        pintarEstado('Conexión recuperada. Reanudando la descarga…', false);
    });

    global.MapaOffline = {
        abrir: abrir,
        cerrar: cerrar,
        calcularTiles: calcularTiles,
        disponible: swListo
    };

    /* ---------------- Registro del service worker ----------------
       El mismo SW que ya usa Registro-Diario (`pages/sw-registro-diario.js`),
       registrado desde `pages/` para que su scope cubra esta página sin tocar
       el resto de la Intranet.

       POR QUÉ SE REGISTRA AQUÍ Y NO EN app.js: el SW es la pieza que cachea
       los tiles, así que su registro pertenece al módulo que los descarga.
       `app.js` solo abre el panel.

       SINCRONIZACIÓN INICIAL: al registrarse por primera vez, el SW no
       controla la página hasta la siguiente navegación (`clients.claim()` lo
       resuelve, pero puede tardar). Por eso se escucha `controllerchange`
       para que el botón de descarga se habilite sin obligar a recargar. */
    function registrar() {
        if (!('serviceWorker' in navigator)) return;
        if (!/^https?:/i.test(location.protocol)) return;

        var ruta;
        try {
            ruta = new URL('./sw-registro-diario.js', location.href).href;
        } catch (e) { return; }

        navigator.serviceWorker.register(ruta, {
            scope: './',
            /* SharePoint sirve los .js con caché agresiva: sin esto el
               navegador puede reutilizar un service worker viejo. */
            updateViaCache: 'none'
        }).then(function (reg) {
            /* Si ya hay uno esperando (versión nueva), se activa ya. */
            if (reg && reg.waiting && reg.waiting.postMessage) {
                reg.waiting.postMessage({ type: 'SKIP_WAITING' });
            }
        }).catch(function (error) {
            /* Bloqueo corporativo habitual (MIME no válido para JS en
               SiteAssets). No rompe el mapa: solo deshabilita la descarga. */
            if (window.console && console.info) {
                console.info('[Mapa offline] Service worker no registrado ('
                    + (error && error.message) + ').');
            }
        });
    }

    registrar();

})(window);
