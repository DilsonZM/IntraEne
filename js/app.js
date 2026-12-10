/* ============================================================
   APP — Lógica de aplicación, componentes y carga dinámica
   ============================================================ */

(function () {
    "use strict";

    /* ---------- Spinner ---------- */
    function hideSpinner() {
        const s = document.getElementById("spinner");
        if (s) {
            s.classList.remove("show");
            s.style.display = "none";
        }
    }

    function showSpinner() {
        const s = document.getElementById("spinner");
        if (s) {
            s.style.display = "flex";
            s.classList.add("show");
        }
    }

    /* ---------- Render: Indicadores ---------- */
    /* Tarjeta de indicador en estado esqueleto: misma anatomía y alto que la
       real, sin valor ni fuente. Se usa mientras no hay dato conectado. */
    function indicadorEsqueleto() {
        return `
            <div class="col-md-6 col-lg-4 mb-4">
                <div class="indicator-card" aria-hidden="true">
                    <span class="rd-skeleton rd-esq-label"></span>
                    <span class="rd-skeleton rd-esq-valor"></span>
                    <span class="rd-skeleton rd-esq-pie"></span>
                </div>
            </div>`;
    }

    /* ---------- Render: Indicadores ---------- */
    function renderIndicadores(containerId) {
        /* Los contenedores pueden estar DUPLICADOS (el carrusel clona los
           slides), así que se rellenan todos y no solo el primero. */
        contenedoresPorId(containerId).forEach(function (c) {
            c.innerHTML = CONFIG.indicadores.map(i => `
                <div class="col-md-6 col-lg-4 mb-4">
                    <div class="indicator-card">
                        <div class="label">${i.label}</div>
                        <div class="value placeholder">${i.value}${i.unit ? '<small style="font-size:1rem;color:#999;"> ' + i.unit + '</small>' : ''}</div>
                        <div class="text-muted small">Fuente: SharePoint</div>
                    </div>
                </div>
            `).join("");
        });
    }

    /* ---------- Render: Indicadores dentro del hero (compacto) ---------- */
    function renderHeroIndicadores(containerId) {
        contenedoresPorId(containerId).forEach(function (c) {
            c.innerHTML = CONFIG.indicadores.map(i => `
                <div class="hero-indicador">
                    <div class="hero-indicador-label">${i.label}</div>
                    <div class="hero-indicador-value">${i.value}${i.unit ? '<small> ' + i.unit + '</small>' : ''}</div>
                </div>
            `).join("");
        });
    }

    /* Pinta los esqueletos de indicadores en los dos contenedores de la Home
       (hero y sección). Se llama ANTES de la primera petición, para que el
       hueco esté reservado y no haya salto al llegar el dato.

       OJO: el carrusel de Electra CLONA los slides, así que en el DOM hay más
       de un `#hero-indicadores-container`. Con `getElementById` solo se
       rellenaba el primero y los clones se quedaban con las cajitas animando
       para siempre. Por eso se recorre la lista completa. */
    function contenedoresPorId(id) {
        return Array.prototype.slice.call(document.querySelectorAll('[id="' + id + '"]'));
    }

    function pintarEsqueletosIndicadores() {
        contenedoresPorId("hero-indicadores-container").forEach(function (hero) {
            hero.innerHTML = Array.from({ length: 6 }, () => `
                <div class="hero-indicador" aria-hidden="true">
                    <span class="rd-skeleton rd-esq-label"></span>
                    <span class="rd-skeleton rd-esq-valor"></span>
                </div>`).join("");
        });
        contenedoresPorId("indicadores-container").forEach(function (sec) {
            sec.innerHTML = Array.from({ length: 6 }, indicadorEsqueleto).join("");
        });
    }

    /* ---------- Render: Equipo ---------- */
    function renderEquipo(containerId) {
        const c = document.getElementById(containerId);
        if (!c) return;
        c.innerHTML = CONFIG.equipo.map(p => `
            <div class="col-md-6 col-lg-3 mb-4">
                <div class="team-card">
                    <div class="team-photo"><i class="fas ${p.icono}"></i></div>
                    <div class="team-info">
                        <h5>${p.nombre}</h5>
                        <div class="role">${p.cargo}</div>
                        <div class="area">${p.area}</div>
                    </div>
                </div>
            </div>
        `).join("");
    }

    /* ---------- Render: Noticias ---------- */
    function renderNoticias(containerId) {
        const c = document.getElementById(containerId);
        if (!c) return;
        c.innerHTML = CONFIG.noticias.map(n => `
            <div class="col-md-4 mb-4">
                <div class="news-card">
                    <div class="news-date">${n.fecha}</div>
                    <span class="tag primary">${n.tag}</span>
                    <h5>${n.titulo}</h5>
                    <p>${n.resumen}</p>
                </div>
            </div>
        `).join("");
    }

    /* ---------- Rutas de páginas (.aspx) ----------
       El proyecto usa SOLO .aspx. APP_ENV normaliza la ruta según la
       ubicación actual (raíz o pages/) y corrige los nombres. */
    function pageHref(ruta) {
        return (window.APP_ENV && APP_ENV.pageUrl) ? APP_ENV.pageUrl(ruta) : ruta;
    }

    /* ---------- Rutas de recursos (css/js/lib/img/data) ----------
       Dentro de SharePoint se resuelven contra la app. Si la ruta ya es
       relativa se devuelve tal cual. */
    function resourceUrl(ruta) {
        if (!ruta || typeof ruta !== "string") return ruta;
        if (/^(https?:|\/\/|\/|data:|blob:)/i.test(ruta)) return ruta;
        const sp = (CONFIG.sharePoint && CONFIG.sharePoint.siteUrl) || "";
        const appPath = (CONFIG.sharePoint && CONFIG.sharePoint.appPath) || "";
        if (window.APP_ENV && APP_ENV.esSharePoint && sp && appPath) {
            return sp.replace(/\/+$/, "") + appPath.replace(/\/+$/, "") + "/" + ruta.replace(/^\.?\//, "");
        }
        return ruta;
    }

    /* ---------- Render: Accesos rápidos ---------- */
    /* ============================================================
       ROLES Y PERMISOS DE INTERFAZ
       La app NO es la autoridad de seguridad: SharePoint controla los
       permisos reales de lectura y escritura. Este modulo solo decide que
       controles se muestran, para no ofrecer acciones que SharePoint va a
       rechazar (403). Si el rol dice "puede" pero SharePoint niega, la
       operacion falla y se revierte: SharePoint siempre manda.

       Resolucion del rol (en orden):
         1) ?rol=administrador|operador|visualizador en la URL
         2) CONFIG.rolForzado
         3) CONFIG.rolPorDefecto ("visualizador", minimo privilegio)
       ============================================================ */
    let rolCache = null;

    function getRolActual() {
        if (rolCache) return rolCache;
        const clave = (new URLSearchParams(window.location.search).get("rol") || CONFIG.rolForzado || "").toLowerCase().trim();
        // Alias comodos para escribir la URL a mano.
        const alias = { admin: "administrador", oper: "operador", operador: "operador", view: "visualizador", solo_lectura: "visualizador" };
        const elegido = alias[clave] || clave;
        const nombre = (CONFIG.roles && CONFIG.roles[elegido]) ? elegido : (CONFIG.rolPorDefecto || "visualizador");
        const def = CONFIG.roles[nombre] || { label: nombre, editarEstados: false, editarLineas: false, verHistorico: true };
        rolCache = Object.assign({ id: nombre }, def);
        return rolCache;
    }

    /* ¿El rol activo puede cambiar el estado de una bomba? */
    function puedeEditarEstados() {
        const rol = getRolActual();
        return rol.editarEstados === true;
    }

    /* ¿El rol activo puede ver el historico? */
    function puedeVerHistorico() {
        const rol = getRolActual();
        return rol.verHistorico !== false;
    }

    /* Permite forzar el rol en caliente (util para demostrar los 3 perfiles
       sin recargar). Lo usa el selector de rol del panel del mapa. */
    function setRolActual(nombre) {
        const n = String(nombre || "").toLowerCase().trim();
        if (!CONFIG.roles || !CONFIG.roles[n]) return getRolActual();
        CONFIG.rolForzado = n;
        rolCache = null;
        return getRolActual();
    }

    /* ---------- Render: Accesos rápidos ---------- */
    function renderQuickAccess(containerId) {
        const c = document.getElementById(containerId);
        if (!c) return;
        c.innerHTML = CONFIG.quickAccess.map(q => `
            <div class="col-md-6 col-lg-4 mb-4">
                <a href="${pageHref(q.link)}" class="qa-card d-block text-decoration-none">
                    <i class="fas ${q.icono}"></i>
                    <h5>${q.titulo}</h5>
                    <p>${q.desc}</p>
                </a>
            </div>
        `).join("");
    }

    /* ---------- Render: Categorías documentales ---------- */
    function renderDocCategorias(containerId) {
        const c = document.getElementById(containerId);
        if (!c) return;
        // Ruta relativa según si estamos en /pages o en la raíz
        const base = /\/pages\//.test(window.location.pathname) ? "" : "pages/";
        c.innerHTML = CONFIG.docCategorias.map(d => `
            <div class="col-md-6 col-lg-3 mb-4">
                <a href="${pageHref(base + "Documental.aspx")}?cat=${encodeURIComponent(d.nombre)}" class="doc-category d-block text-decoration-none">
                    <i class="fas ${d.icono}"></i>
                    <h6>${d.nombre}</h6>
                </a>
            </div>
        `).join("");
    }

    /* ============================================================
       SISTEMAS — Árbol documental genérico (sirve a los 4 sistemas)
       ============================================================ */
    let activeSistemaId = "bombeo";

    /* ---------- Estado de navegación documental ----------
       `navDocs.ruta` es la ÚNICA fuente de verdad de dónde estamos:
         []                        -> raíz documental del sistema
         [{...CATEGORIA}]          -> una categoría del árbol
         [{...CATEGORIA}, {...}]   -> carpeta anidada dentro de la categoría

       Cada segmento es { nombre, subruta }:
         nombre  -> lo que se muestra (etiqueta de CONFIG en la categoría,
                    nombre real de la carpeta en los niveles inferiores)
         subruta -> ruta relativa a la raíz documental, tal como existe en
                    SharePoint. Se usa para consultar y para reconstruir el
                    breadcrumb sin volver a pedir nombres.

       `seq` invalida respuestas antiguas: si el usuario cambia de carpeta
       rápido, la respuesta lenta de la anterior NO puede sobrescribir la
       actual. Se compara el número al llegar la promesa. */
    let navDocs = { sistemaId: "bombeo", ruta: [], seq: 0 };

    /* Subcarpetas reales ya consultadas, por sistema + subruta. El árbol se
       expande bajo demanda: no se recorre la documentación al cargar la página.

       LA CLAVE INCLUYE EL SISTEMA. Antes era solo la ruta, así que "Planos" en
       Redes y Subestaciones reutilizaba la caché de "PLANOTECA" de Bombeo (o al
       revés) y el árbol mostraba carpetas de otro sistema.

       `promesasCarpetas` deduplica las peticiones EN VUELO de una misma ruta:
       el panel de contenido y el árbol piden las subcarpetas del mismo nivel,
       y sin esto se lanzarían dos consultas idénticas a SharePoint. */
    const hijosArbol = {};
    const promesasCarpetas = {};

    /* Estructura REAL de la raíz documental, por sistema. La llena
       `cargarEstructuraReal()` a partir de /Folders. Mientras no exista, los
       sistemas dinámicos no tienen categorías fijas que mostrar. */
    const estructuraReal = {};

    function claveCache(sistemaId, ruta) {
        return String(sistemaId || "bombeo") + "|" + String(ruta == null ? "" : ruta);
    }

    /* Normaliza un nombre de carpeta para COMPARAR (nunca para construir
       rutas): minúsculas, sin tildes, espacios/guiones unificados.
       Delegación explícita a `normalizarNombreCarpeta` para que exista UNA
       sola regla de normalización en todo el archivo. */
    function claveCarpeta(texto) {
        return normalizarNombreCarpeta(texto);
    }

    /* Divide un nombre de carpeta en palabras normalizadas. Se usa para
       emparejar iconos por PALABRA y no por subcadena: así "Reducción de
       costos" no recibe el icono de "redes" por contener "red". */
    function palabrasDeCarpeta(nombre) {
        return claveCarpeta(nombre).split(" ").filter(Boolean);
    }

    /* Carpetas internas de SharePoint que NUNCA son categoría ni documento:
       `Forms`, vistas, y todo lo que empieza por `_` (`_catalogs`, `_t`). Sin
       este filtro, `Forms` aparecía como si fuera una carpeta del sistema. */
    function esCarpetaVisible(nombre) {
        const crudo = String(nombre == null ? "" : nombre).trim();
        if (!crudo) return false;
        if (crudo.charAt(0) === "_") return false;
        const cfg = (CONFIG.documental && CONFIG.documental.excluir) || [];
        const clave = claveCarpeta(crudo);
        return cfg.indexOf(clave) === -1;
    }

    /* Icono según el NOMBRE de la carpeta. Se compara por PALABRA completa
       contra las claves de `CONFIG.documental.iconos` y gana la primera regla
       que coincida; si ninguna lo hace, se usa el icono por defecto. Así una
       carpeta nueva en SharePoint nunca queda sin icono ni rompe el render, y
       una palabra que solo CONTIENE una clave no provoca un falso positivo. */
    function iconoDeCarpeta(nombre) {
        const cfg = CONFIG.documental || {};
        const reglas = cfg.iconos || [];
        const palabras = palabrasDeCarpeta(nombre);
        if (!palabras.length) return cfg.porDefecto || "fa-folder";
        for (let i = 0; i < reglas.length; i++) {
            const claves = reglas[i].claves || [];
            for (let j = 0; j < claves.length; j++) {
                if (palabras.indexOf(claves[j]) !== -1) return reglas[i].icono;
            }
        }
        return cfg.porDefecto || "fa-folder";
    }

    function obtenerSubcarpetas(sistemaId, ruta) {
        const clave = claveCache(sistemaId, ruta);
        if (Object.prototype.hasOwnProperty.call(hijosArbol, clave)) {
            return Promise.resolve(hijosArbol[clave]);
        }
        if (promesasCarpetas[clave]) return promesasCarpetas[clave];

        const promesa = SPApi.getDocumentosCarpetas(sistemaId, ruta || "")
            .then(carpetas => {
                const lista = (carpetas || [])
                    .filter(c => c && c.Name && esCarpetaVisible(c.Name))
                    .map(c => ({
                        nombre: c.Name,
                        subruta: ruta ? ruta + "/" + c.Name : c.Name
                    }))
                    /* Orden alfabético en español: "Actividades" antes que
                       "Planos", y las tildes no alteran el resultado. */
                    .sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { numeric: true }));
                hijosArbol[clave] = lista;
                delete promesasCarpetas[clave];
                return lista;
            })
            .catch(err => {
                delete promesasCarpetas[clave];
                throw err;
            });

        promesasCarpetas[clave] = promesa;
        return promesa;
    }

    function getSistema(sistemaId) {
        return CONFIG.sistemas.find(s => s.id === sistemaId) || CONFIG.sistemas[0];
    }

    /* Un sistema es DINÁMICO cuando declara su exploración documental en
       `CONFIG.documental.dinamico`: no tiene categorías fijas y su árbol sale
       entero de /Folders. */
    function esSistemaDinamico(sistemaId) {
        const lista = (CONFIG.documental && CONFIG.documental.dinamico) || [];
        return lista.indexOf(sistemaId) !== -1;
    }

    /* Estructura (categorías de la raíz) que consume el render.
       Prioridad:
         1. La estructura REAL leída de SharePoint (`estructuraReal`).
         2. La declarada en CONFIG (Bombeo, Equipos, Suministro) — sirve de
            pintado inmediato antes de que llegue la respuesta de red.
       Los sistemas dinámicos no tienen paso 2: empiezan vacíos. */
    function getEstructura(sistemaId) {
        if (Object.prototype.hasOwnProperty.call(estructuraReal, sistemaId)) {
            return estructuraReal[sistemaId];
        }
        if (esSistemaDinamico(sistemaId)) return [];
        return CONFIG.estructuras[sistemaId] || [];
    }

    /* Construye la lista de categorías combinando las carpetas REALES con las
       etiquetas e iconos de CONFIG.

       - Una carpeta declarada en CONFIG conserva su `id` estable, su etiqueta
         y su icono, y mantiene el ORDEN de CONFIG.
       - Una carpeta que existe en SharePoint y no está declarada se añade al
         final, en orden alfabético, con su nombre real y un icono deducido del
         nombre. Así COMMISSIONING (o cualquier carpeta nueva) aparece SIEMPRE,
         también en la cuadrícula de tarjetas de la vista de entrada.
       - Los sistemas dinámicos no tienen declaradas: todo va al bloque final,
         es decir, alfabético puro desde SharePoint. */
    function estructuraDesdeCarpetas(sistemaId, carpetas) {
        const declaradas = CONFIG.estructuras[sistemaId] || [];
        const orden = {};
        declaradas.forEach((d, i) => { orden[d.id] = i; });

        const mapeadas = [];
        const extras = [];

        (carpetas || []).forEach(c => {
            const cat = declaradas.find(d => d.carpeta && claveCarpeta(d.carpeta) === claveCarpeta(c.nombre));
            if (cat) {
                mapeadas.push({
                    id: cat.id,
                    nombre: cat.nombre || c.nombre,
                    icono: cat.icono || iconoDeCarpeta(c.nombre),
                    carpeta: c.nombre
                });
            } else {
                extras.push({
                    id: c.nombre,
                    nombre: c.nombre,
                    icono: iconoDeCarpeta(c.nombre),
                    carpeta: c.nombre
                });
            }
        });

        mapeadas.sort((a, b) => orden[a.id] - orden[b.id]);
        extras.sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { numeric: true }));
        return mapeadas.concat(extras);
    }

    /* Lee la raíz documental del sistema y guarda su estructura real.
       Se cachea: el árbol, la cuadrícula de tarjetas y la navegación leen la
       MISMA lista, así no pueden desincronizarse ni duplicar peticiones.
       `promesasEstructura` deduplica las llamadas EN VUELO: el árbol y el panel
       piden la estructura a la vez al abrir la página. */
    const promesasEstructura = {};

    function cargarEstructuraReal(sistemaId) {
        if (Object.prototype.hasOwnProperty.call(estructuraReal, sistemaId)) {
            return Promise.resolve(estructuraReal[sistemaId]);
        }
        if (promesasEstructura[sistemaId]) return promesasEstructura[sistemaId];

        const promesa = obtenerSubcarpetas(sistemaId, "").then(lista => {
            const estructura = estructuraDesdeCarpetas(sistemaId, lista || []);
            estructuraReal[sistemaId] = estructura;
            delete promesasEstructura[sistemaId];
            return estructura;
        }).catch(err => {
            delete promesasEstructura[sistemaId];
            throw err;
        });

        promesasEstructura[sistemaId] = promesa;
        return promesa;
    }

    /* ---------- Render: Sistemas (hub) ----------
       `opciones.contexto` decide qué destino se usa:
         "sistemas"   -> `page` (comportamiento histórico, p. ej. el mapa de Bombeo)
         "documental" -> `pageDocumental` si el sistema lo define; si no, `page`
       Los sistemas que no declaran `pageDocumental` conservan su enlace de
       siempre, sin importar el contexto. */
    function renderSistemas(containerId, opciones) {
        const c = document.getElementById(containerId);
        if (!c) return;
        /* El contexto puede venir por parámetro o declararse en el propio
           contenedor (`data-contexto`). Lo segundo permite que una página
           pida el destino documental sin tocar el código, igual que el árbol
           documental usa `data-sistema`. */
        const contexto = (opciones && opciones.contexto)
            || c.getAttribute("data-contexto")
            || "sistemas";
        c.innerHTML = CONFIG.sistemas.map((s, i) => {
            const destino = (contexto === "documental" && s.pageDocumental) ? s.pageDocumental : s.page;
            return `
            <div class="col-md-6 col-lg-3 mb-4 wow fadeInUp" data-wow-delay="${(i * 0.1).toFixed(1)}s">
                <div class="card-institutional h-100">
                    <div class="icon-circle"><i class="fas ${s.icono}"></i></div>
                    <h4>${s.nombre}</h4>
                    <p>${s.desc}</p>
                    <a href="${pageHref(destino)}" class="btn btn-outline-primary mt-3">Explorar</a>
                </div>
            </div>`;
        }).join("");
    }

    /* ---------- Render: Árbol documental por sistema ----------
       ESTRUCTURA DEL DOM de cada nodo:

         li.bombeo-node[data-carpeta][data-nodo-tipo]
           ├─ span.bombeo-node-header
           │    ├─ button.bombeo-caret-btn[aria-expanded]   <- SOLO expande/contrae
           │    ├─ i.fas (icono)
           │    └─ span.bombeo-node-label                   <- navega
           └─ ul.bombeo-subtree                             <- hijos, bajo demanda

       DOS ESTADOS INDEPENDIENTES (no se derivan uno del otro):
         - `navDocs.ruta`        -> qué carpeta se muestra en el panel.
         - clase `.open` en li   -> qué ramas están desplegadas.

       Esto es deliberado: el usuario puede CONTRAER un ancestro de la carpeta
       actual sin perder su ubicación; en ese caso el ancestro visible se
       resalta con `.ancestro-activo`. Antes la expansión se deducía de la
       selección y por eso no se podía contraer la rama activa.

       Los hijos se cargan BAJO DEMANDA y se guardan en `hijosArbol`: reabrir
       una rama ya cargada no repite peticiones. */
    function renderSistemaTree(containerId, sistemaId) {
        const c = document.getElementById(containerId);
        if (!c) return;
        if (sistemaId) activeSistemaId = sistemaId;

        /* Se captura el sistema REAL que se está pintando: la comparación del
           guard usa esta variable, no el parámetro, porque `sistemaId` puede
           llegar vacío (se usa `activeSistemaId` como respaldo). */
        const sis = activeSistemaId;
        const sistema = getSistema(sis);

        /* Pintado inmediato con lo que haya en memoria. Para Bombeo son sus 5
           categorías declaradas; para Redes y Subestaciones la estructura real
           si ya se consultó, o nada todavía (se rellena al llegar /Folders).
           Así la página no muestra categorías inventadas ni un salto raro: el
           árbol aparece y se completa en el mismo bloque. */
        pintarNodosRaiz(c, sistema, getEstructura(sis));

        /* Un solo oyente en el contenedor: sobrevive a cualquier repintado de
           la lista (el árbol se vuelve a pintar cuando llega la estructura
           real), así que no hace falta re-engancharlo. */
        if (c.getAttribute("data-arbol-oyente") !== "1") {
            c.addEventListener("click", manejarClicArbol);
            c.setAttribute("data-arbol-oyente", "1");
        }

        /* La verdad la tiene SharePoint: se lee la raíz documental y se
           repinta con las carpetas reales. Para Bombeo esto además incorpora
           COMMISSIONING y cualquier carpeta futura, en el árbol Y en las
           tarjetas de entrada. */
        cargarEstructuraReal(sis)
            .then(() => {
                if (!document.contains(c) || activeSistemaId !== sis) return;
                repintarArbolDesdeReal(c);
            })
            .catch(() => {
                /* Sin red o sin permisos: se conserva el pintado inmediato
                   (categorías declaradas). El aviso concreto aparece al abrir
                   una carpeta. No se borra el árbol. */
            });
    }

    /* Pinta la lista raíz del árbol con las categorías indicadas. */
    function pintarNodosRaiz(contenedor, sistema, estructura) {
        contenedor.innerHTML = `
            <h6><i class="fas ${sistema.icono}"></i> ${sistema.nombre}</h6>
            <ul class="bombeo-tree-list" data-arbol-sistema="${sistema.id}">
                ${(estructura || []).map(n => htmlNodoArbol({
                    ruta: n.carpeta || "",
                    etiqueta: n.nombre,
                    icono: n.icono,
                    tipo: "categoria",
                    id: n.id,
                    conCaret: true
                })).join("")}
            </ul>
            <p class="bombeo-tree-vacio" style="display:none;">Leyendo carpetas de SharePoint…</p>
        `;

        /* Categorías sin carpeta declarada: su flecha queda inerte. Ofrecer
           una expansión que no puede cargar nada sería engañoso. */
        Array.prototype.forEach.call(
            contenedor.querySelectorAll('.bombeo-node[data-nodo-tipo="categoria"]'),
            li => { if (!rutaDeNodo(li)) fijarCaretDisponible(li, false); }
        );
    }

    /* Repinta el árbol con la estructura REAL y restaura el estado:
       la rama de la carpeta actual sigue abierta y marcada. */
    function repintarArbolDesdeReal(contenedor) {
        const sistema = getSistema(activeSistemaId);
        const estructura = getEstructura(activeSistemaId);

        pintarNodosRaiz(contenedor, sistema, estructura);

        if (!estructura.length) {
            const aviso = contenedor.querySelector(".bombeo-tree-vacio");
            if (aviso) {
                aviso.textContent = "La raíz documental no tiene carpetas.";
                aviso.style.display = "block";
            }
            marcarActivoEnArbol();
            return;
        }

        /* Se reabre el camino hacia la carpeta actual, si había una. Los hijos
           salen de `hijosArbol`, que ya está poblado, así que no se repiten
           peticiones a SharePoint. */
        const actual = navDocs.ruta.length
            ? navDocs.ruta[navDocs.ruta.length - 1].subruta
            : "";
        if (actual) expandirRutaEnArbol(activeSistemaId, actual);
        else marcarActivoEnArbol();
    }

    /* Marcado de UN nodo del árbol.
       `conCaret` dibuja el botón de expansión; sin él se reserva el hueco para
       que las etiquetas queden alineadas entre niveles. */
    function htmlNodoArbol(opciones) {
        const op = opciones || {};
        const etiqueta = escaparAtributo(op.etiqueta);
        const icono = op.icono || "fa-folder";
        const tipo = op.tipo || "carpeta";
        const idAttr = op.id ? ` data-folder="${escaparAtributo(op.id)}"` : "";
        const caret = op.conCaret
            ? `<button type="button" class="bombeo-caret-btn" aria-expanded="false"
                       aria-label="Expandir ${etiqueta}" title="Expandir">
                   <i class="fas fa-chevron-right bombeo-caret" aria-hidden="true"></i>
               </button>`
            : `<span class="bombeo-caret-hueco" aria-hidden="true"></span>`;
        const clase = tipo === "categoria" ? "bombeo-node" : "bombeo-node bombeo-child";
        return `
            <li class="${clase}" data-carpeta="${escaparAtributo(op.ruta || "")}" data-nodo-tipo="${tipo}"${idAttr}>
                <span class="bombeo-node-header">
                    ${caret}
                    <i class="fas ${icono}" aria-hidden="true"></i>
                    <span class="bombeo-node-label">${etiqueta}</span>
                </span>
                <ul class="bombeo-subtree"></ul>
            </li>`;
    }

    /* ---------- Clic en el árbol ----------
       Dos zonas con comportamiento DISTINTO:
         - flecha: solo expande/contrae (no navega, no propaga)
         - etiqueta: navega; si ya es la carpeta actual, solo expande/contrae */
    function manejarClicArbol(evento) {
        const boton = evento.target.closest(".bombeo-caret-btn");
        if (boton) {
            evento.preventDefault();
            evento.stopPropagation();
            const li = liDeControl(boton);
            if (!li) return;
            if (li.classList.contains("open")) contraerRama(li);
            else abrirRama(li);
            return;
        }

        const header = evento.target.closest(".bombeo-node-header");
        if (!header) return;
        const li = liDeControl(header);
        if (!li) return;

        const ruta = rutaDeNodo(li);
        if (!ruta) {
            /* Categoría sin carpeta declarada: se resuelve por id de CONFIG. */
            const id = li.getAttribute("data-folder");
            if (id) selectFolder(id);
            return;
        }

        const ultimo = navDocs.ruta.length ? navDocs.ruta[navDocs.ruta.length - 1].subruta : "";
        const yaSeleccionada = ultimo && ultimo.toLowerCase() === ruta.toLowerCase();

        if (yaSeleccionada) {
            /* Misma carpeta: la etiqueta solo expande o contrae. NO se vuelve
               a consultar SharePoint ni se repinta el panel. */
            if (li.classList.contains("open")) contraerRama(li);
            else abrirRama(li);
            return;
        }

        /* Otra carpeta: navega. La expansión la resuelve `expandirRutaEnArbol`
           al pintar el panel, para no duplicar trabajo. */
        irARuta(sistemaIdActual(), ruta);
    }

    function sistemaIdActual() {
        return (navDocs && navDocs.sistemaId) || activeSistemaId;
    }

    /* ---------- Utilidades del árbol ---------- */
    function liDeControl(elemento) {
        const li = elemento && elemento.closest ? elemento.closest(".bombeo-node") : null;
        return li || null;
    }

    function rutaDeNodo(li) {
        return (li && li.getAttribute("data-carpeta")) || "";
    }

    function caretDeNodo(li) {
        return li ? li.querySelector(":scope > .bombeo-node-header > .bombeo-caret-btn") : null;
    }

    function fijarEstadoCaret(li, abierto) {
        const btn = caretDeNodo(li);
        if (!btn) return;
        /* Una flecha inerte (carpeta confirmada sin subcarpetas) no anuncia
           estado de expansión: no hay nada que expandir. */
        if (btn.classList.contains("bombeo-caret-btn-inerte")) return;
        btn.setAttribute("aria-expanded", abierto ? "true" : "false");
        const ruta = rutaDeNodo(li);
        if (ruta) {
            btn.setAttribute("aria-label", (abierto ? "Contraer " : "Expandir ") + ultimaEtiqueta(ruta, li));
            btn.setAttribute("title", abierto ? "Contraer" : "Expandir");
        }
    }

    function ultimaEtiqueta(ruta, li) {
        const span = li && li.querySelector(":scope > .bombeo-node-header > .bombeo-node-label");
        if (span && span.textContent.trim()) return span.textContent.trim();
        const partes = String(ruta || "").split("/").filter(Boolean);
        return partes.length ? partes[partes.length - 1] : "";
    }

    /* Marca si una rama tiene (o puede tener) subcarpetas.
       Una carpeta confirmada SIN subcarpetas pierde la flecha funcional: queda
       inerte, no enfocable y sin acción, para no ofrecer una expansión vacía. */
    function fijarCaretDisponible(li, disponible) {
        const btn = caretDeNodo(li);
        if (!btn) return;
        btn.disabled = !disponible;
        btn.setAttribute("tabindex", disponible ? "0" : "-1");
        btn.classList.toggle("bombeo-caret-btn-inerte", !disponible);
        if (disponible) {
            btn.setAttribute("aria-hidden", "false");
        } else {
            btn.removeAttribute("aria-expanded");
            btn.setAttribute("aria-hidden", "true");
        }
    }

    /* ---------- Altura real de las ramas ----------
       El subárbol NO tiene tope fijo en píxeles: `max-height: none` deja que
       crezca con su contenido real, así que ninguna carpeta queda oculta por
       muchas que haya o por muchos niveles anidados. Para conservar la
       animación de apertura se mide la altura, se fija en línea durante la
       transición y se libera a `none` al terminar.

       La liberación es idempotente y tiene dos disparadores (transitionend y
       un temporizador), porque una pestaña en segundo plano puede no entregar
       el evento: así nunca queda un `max-height` residual que recorte. */
    function animarApertura(subarbol) {
        if (!subarbol) return;
        subarbol.style.maxHeight = subarbol.scrollHeight + "px";
        const liberar = () => {
            subarbol.style.maxHeight = "";
            subarbol.removeEventListener("transitionend", liberar);
        };
        subarbol.addEventListener("transitionend", liberar);
        window.setTimeout(liberar, 380);
    }

    /* Limpia cualquier altura en línea de los ancestros abiertos. Con
       `max-height: none` no hay tope, pero un valor residual de una animación
       interrumpida sí podría recortar: se elimina al cambiar el contenido. */
    function recalcularAncestros(li) {
        let padre = li && li.parentElement;
        while (padre) {
            if (padre.classList && padre.classList.contains("bombeo-node")
                && padre.classList.contains("open")) {
                const sub = padre.querySelector(":scope > .bombeo-subtree");
                if (sub && sub.style.maxHeight) sub.style.maxHeight = "";
            }
            padre = padre.parentElement;
        }
    }

    /* ---------- Expandir / contraer ---------- */

    /* Abre UNA rama con comportamiento de acordeón: contrae sus hermanas del
       mismo nivel (y todos sus descendientes), conserva abiertos los ancestros
       y carga los hijos solo si no se habían pedido antes. */
    function abrirRama(li) {
        const subarbol = li.querySelector(":scope > .bombeo-subtree");
        if (!subarbol) return;

        contraerHermanos(li);
        li.classList.add("open");
        fijarEstadoCaret(li, true);
        animarApertura(subarbol);
        recalcularAncestros(li);

        /* Si los hijos ya están en el DOM basta con mostrarlos (la contracción
           solo oculta, no destruye). Si nunca se pidieron, se cargan ahora. */
        if (subarbol.getAttribute("data-cargado") !== "1") {
            cargarHijosNodo(li, rutaDeNodo(li));
        }
        marcarActivoEnArbol();
    }

    /* Contrae una rama. `silencioso` evita repintar el árbol por cada hermana
       cerrada durante un acordeón. NO navega ni consulta SharePoint. */
    function contraerRama(li, silencioso) {
        if (!li) return;
        const propio = li.querySelector(":scope > .bombeo-subtree");
        /* Se retira la altura en línea para que la transición parta de la
           altura real y termine en 0. */
        if (propio) propio.style.maxHeight = "";
        li.classList.remove("open");
        fijarEstadoCaret(li, false);
        Array.prototype.forEach.call(li.querySelectorAll(".bombeo-node.open"), hijo => {
            const sub = hijo.querySelector(":scope > .bombeo-subtree");
            if (sub) sub.style.maxHeight = "";
            hijo.classList.remove("open");
            fijarEstadoCaret(hijo, false);
        });
        recalcularAncestros(li);
        if (!silencioso) marcarActivoEnArbol();
    }

    /* Carga (una sola vez por ruta) las subcarpetas reales de un nodo.
       La respuesta se guarda SIEMPRE en `hijosArbol` (caché compartida con el
       panel, y deduplicada con `promesasCarpetas`), pero solo se inyecta en el
       DOM si la rama sigue abierta: si el usuario la contrajo mientras
       cargaba, permanece contraída y la siguiente apertura usa la caché. */
    function cargarHijosNodo(li, ruta) {
        const subarbol = li.querySelector(":scope > .bombeo-subtree");
        if (!subarbol || !ruta) return;
        if (subarbol.getAttribute("data-cargado") === "1") return;

        /* Ya conocida: pintar desde caché, sin petición. */
        const cache = hijosArbol[claveCache(sistemaIdActual(), ruta)];
        if (cache) {
            aplicarHijos(li, ruta, cache);
            return;
        }

        if (!window.SPApi || !SPApi.puedeConsultar || !SPApi.puedeConsultar()) return;

        /* Ya hay una petición en vuelo para esta rama: no se lanza otra ni se
           cambia el token, porque la respuesta pendiente es la válida y
           pintará los hijos cuando llegue. Contrae y reabre durante la carga
           no debe perder el resultado. */
        if (subarbol.getAttribute("data-cargando") === "1") return;

        /* Token propio del árbol: una respuesta tardía de una rama anterior ya
           no puede repintar ni reabrir el nodo equivocado. Es independiente de
           `navDocs.seq`, porque abrir una rama no cambia la carpeta mostrada. */
        const token = String((parseInt(li.getAttribute("data-token"), 10) || 0) + 1);
        li.setAttribute("data-token", token);

        subarbol.setAttribute("data-cargando", "1");
        subarbol.innerHTML = `<li class="bombeo-cargando"><i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i> Cargando…</li>`;

        obtenerSubcarpetas(sistemaIdActual(), ruta)
            .then(lista => {
                if (!document.contains(li) || li.getAttribute("data-token") !== token) return;
                subarbol.removeAttribute("data-cargando");
                aplicarHijos(li, ruta, lista);
            })
            .catch(() => {
                if (!document.contains(li) || li.getAttribute("data-token") !== token) return;
                subarbol.removeAttribute("data-cargando");
                subarbol.innerHTML = `<li class="bombeo-vacio">No se pudieron leer las subcarpetas</li>`;
                /* No se desactiva la flecha: un fallo de red o de permisos no
                   demuestra que la carpeta esté vacía. Se deja reintentar. */
            });
    }

    /* Inyecta los hijos ya conocidos de `ruta` en el nodo, respetando si la
       rama está contraída en ese momento. */
    function aplicarHijos(li, ruta, lista) {
        const subarbol = li.querySelector(":scope > .bombeo-subtree");
        if (!subarbol) return;
        const abierto = li.classList.contains("open");

        subarbol.setAttribute("data-cargado", "1");

        if (!lista || !lista.length) {
            subarbol.innerHTML = `<li class="bombeo-vacio">Sin subcarpetas</li>`;
            fijarCaretDisponible(li, false);
            subarbol.style.maxHeight = "";
            recalcularAncestros(li);
            if (abierto) marcarActivoEnArbol();
            return;
        }

        subarbol.innerHTML = lista.map(h => htmlNodoArbol({
            ruta: h.subruta,
            etiqueta: h.nombre,
            /* Icono deducido del nombre real de la subcarpeta: "toma de
               muestras aceites" recibe el de laboratorio en vez de una carpeta
               genérica. Es el mismo criterio que usan las tarjetas. */
            icono: iconoDeCarpeta(h.nombre),
            tipo: "carpeta",
            conCaret: h.conCaret !== false
        })).join("");
        fijarCaretDisponible(li, true);

        /* Los hijos acaban de llegar: la rama debe admitir su altura real y
           los ancestros abiertos crecer con ella. */
        if (abierto) animarApertura(subarbol);
        else subarbol.style.maxHeight = "";
        recalcularAncestros(li);

        if (abierto) marcarActivoEnArbol();
    }

    /* Marca en el árbol la carpeta actual. Se compara por `data-carpeta`
       (ruta relativa canónica), no por la etiqueta visible: dos carpetas
       distintas pueden llamarse igual en ramas distintas.

       Si el nivel exacto no está materializado (o el usuario contrajo su
       ancestro), se resalta el ANCESTRO VISIBLE MÁS PROFUNDO con
       `.ancestro-activo`: así siempre hay referencia de posición. */
    function marcarActivoEnArbol() {
        const cont = document.getElementById("bombeo-tree");
        if (!cont) return;
        cont.querySelectorAll(".bombeo-node-header.active, .bombeo-node-header.ancestro-activo")
            .forEach(h => h.classList.remove("active", "ancestro-activo"));

        const actual = navDocs.ruta.length ? navDocs.ruta[navDocs.ruta.length - 1].subruta : "";
        if (!actual) return;

        let exacto = null;
        let ancestro = null;
        let largoAncestro = -1;
        cont.querySelectorAll('.bombeo-node[data-carpeta]').forEach(li => {
            const ruta = li.getAttribute("data-carpeta") || "";
            if (!ruta) return;
            /* Solo cuentan los nodos visibles: si un ancestro está contraído,
               sus descendientes no deben robar la marca. */
            const visible = esNodoVisible(li);
            if (ruta === actual) { if (visible) exacto = li; return; }
            if (!visible) return;
            if (actual.indexOf(ruta + "/") === 0 && ruta.length > largoAncestro) {
                ancestro = li; largoAncestro = ruta.length;
            }
        });

        const objetivo = exacto || ancestro;
        if (!objetivo) return;
        const header = objetivo.querySelector(":scope > .bombeo-node-header");
        if (header) header.classList.add(exacto ? "active" : "ancestro-activo");
    }

    /* Un nodo es visible si TODOS sus ancestros están expandidos. Con
       anidamiento de varios niveles ya no basta con mirar el padre inmediato. */
    function esNodoVisible(li) {
        let padre = li.parentElement;
        while (padre) {
            if (padre.classList && padre.classList.contains("bombeo-node")
                && !padre.classList.contains("open")) return false;
            padre = padre.parentElement;
        }
        return true;
    }

    /* Abre la cadena de ancestros necesaria para mostrar `subruta` y cierra
       las ramas ajenas a ese recorrido. Carga solo los niveles requeridos.
       Se usa al navegar por tarjetas, breadcrumb o "Carpeta superior". */
    function expandirRutaEnArbol(sistemaId, subruta) {
        const cont = document.getElementById("bombeo-tree");
        if (!cont || !subruta) return;
        const segmentos = subruta.split("/").filter(Boolean);
        if (!segmentos.length) return;
        const categoria = categoriaDeCarpeta(sistemaId, segmentos[0]);
        if (!categoria) return;

        const liCat = Array.prototype.find.call(
            cont.querySelectorAll(".bombeo-node[data-folder]"),
            n => n.getAttribute("data-folder") === categoria.id
        );
        if (!liCat) return;

        /* Acordeón a nivel raíz: las demás categorías se contraen para que el
           recorrido actual quede visible sin ruido. */
        contraerHermanos(liCat);
        abrirNodo(liCat);

        /* Recorre el camino abriendo cada nivel. Los ANCESTROS se abren
           siempre; el nodo de DESTINO solo si se sabe que tiene subcarpetas.
           Sus hijos se pintan desde `hijosArbol` (el panel ya los consultó),
           así que no se repite ninguna petición. */
        const ultimoNivel = segmentos.length - 1;
        const abrirCamino = () => {
            let contenedor = liCat;
            for (let i = 1; i <= ultimoNivel; i++) {
                const parcial = segmentos.slice(0, i + 1).join("/").toLowerCase();
                const nodo = Array.prototype.find.call(
                    contenedor.querySelectorAll(".bombeo-node[data-carpeta]"),
                    n => rutaDeNodo(n).toLowerCase() === parcial
                );
                if (!nodo) { marcarActivoEnArbol(); return false; }

                if (i < ultimoNivel) {
                    contraerHermanos(nodo);
                    abrirNodo(nodo);
                } else {
                    const hijos = hijosArbol[claveCache(sistemaId, segmentos.slice(0, i + 1).join("/"))];
                    if (!hijos) { marcarActivoEnArbol(); return false; }
                    if (hijos.length) {
                        contraerHermanos(nodo);
                        abrirNodo(nodo);
                    } else {
                        /* Confirmado sin subcarpetas: sin flecha funcional. */
                        fijarCaretDisponible(nodo, false);
                    }
                }
                contenedor = nodo;
            }
            marcarActivoEnArbol();
            return true;
        };

        /* Los hijos llegan de forma asíncrona: se reintenta mientras la
           categoría siga en el DOM y el destino no esté materializado. */
        let intentos = 0;
        const esperar = () => {
            if (!document.contains(liCat)) return;
            const completo = abrirCamino();
            if (completo || intentos >= 12) {
                if (completo) cerrarRamasAjenas(subruta);
                marcarActivoEnArbol();
                return;
            }
            intentos++;
            window.setTimeout(esperar, 120);
        };
        window.setTimeout(esperar, 60);
    }

    /* Cierra las ramas que no forman parte del recorrido de `destino`.
       Un nodo pertenece al recorrido si es ANCESTRO del destino o el propio
       destino. Así, al navegar por tarjeta, breadcrumb o «Carpeta superior»,
       el árbol queda mostrando únicamente el camino hacia la carpeta actual. */
    function cerrarRamasAjenas(destino) {
        const cont = document.getElementById("bombeo-tree");
        if (!cont || !destino) return;
        const objetivo = String(destino).toLowerCase();
        Array.prototype.forEach.call(cont.querySelectorAll(".bombeo-node.open"), li => {
            const ruta = rutaDeNodo(li).toLowerCase();
            if (!ruta) return;                                  // categoría raíz: se conserva
            const enRecorrido = ruta === objetivo || objetivo.indexOf(ruta + "/") === 0;
            if (enRecorrido) return;
            li.classList.remove("open");
            fijarEstadoCaret(li, false);
        });
    }

    /* Abre un nodo del árbol: clase + aria + carga de hijos si hace falta. */
    function abrirNodo(li) {
        if (!li) return;
        li.classList.add("open");
        fijarEstadoCaret(li, true);
        const subarbol = li.querySelector(":scope > .bombeo-subtree");
        if (subarbol) animarApertura(subarbol);
        recalcularAncestros(li);
        if (subarbol && subarbol.getAttribute("data-cargado") !== "1") {
            cargarHijosNodo(li, rutaDeNodo(li));
        }
    }

    /* Contrae todas las ramas hermanas de `li` en su mismo nivel. */
    function contraerHermanos(li) {
        const padre = li && li.parentElement;
        if (!padre) return;
        Array.prototype.forEach.call(padre.children, hermano => {
            if (hermano === li) return;
            if (!hermano.classList || !hermano.classList.contains("bombeo-node")) return;
            if (hermano.classList.contains("open")) contraerRama(hermano, true);
        });
    }

    /* Contrae el árbol entero. Se usa al volver a la raíz documental: no hay
       recorrido que mostrar, así que no debe quedar ninguna rama abierta. */
    function cerrarTodoElArbol() {
        const cont = document.getElementById("bombeo-tree");
        if (!cont) return;
        Array.prototype.forEach.call(cont.querySelectorAll(".bombeo-node.open"), li => {
            li.classList.remove("open");
            fijarEstadoCaret(li, false);
        });
    }

    /* ---------- Categorías reales sin mapear (OBSOLETO) ----------
       Esta función añadía al final del árbol las carpetas de la raíz que no
       estuvieran declaradas en CONFIG. Ya NO se usa: `renderSistemaTree` pide
       el árbol completo a `estructuraDesdeCarpetas()`, que mezcla declaradas y
       reales en un solo render y evita el duplicado que producía añadir nodos
       sobre un árbol ya pintado. Se conserva la definición vacía por si algún
       enlace externo la invoca; el código vivo está en `renderSistemaTree`. */
    function completarCategoriasSinMapeo() { /* sin efecto — ver renderSistemaTree */ }

    /* ---------- Navegación documental por RUTA ----------
       `irARuta(sistemaId, subruta)` es el ÚNICO punto de entrada: recibe una
       ruta relativa a la raíz documental ("PLANOTECA/Sykes") y pinta el panel.
       El árbol y el breadcrumb se derivan de esa misma ruta, así que los tres
       no pueden desincronizarse.

       `selectFolder(id)` se conserva por compatibilidad (enlaces antiguos y
       App.selectFolder): traduce el id de una categoría de CONFIG a su ruta. */
    function segmentosDeRuta(subruta) {
        return String(subruta || "").split("/").filter(Boolean);
    }

    /* Nombre visible de cada segmento: la ETIQUETA de CONFIG para la primera
       carpeta (categoría) y el nombre real de SharePoint para el resto. */
    function segmentosConNombre(sistemaId, subruta) {
        const partes = segmentosDeRuta(subruta);
        return partes.map((nombre, i) => {
            if (i === 0) {
                const cat = categoriaDeCarpeta(sistemaId, nombre);
                if (cat) return { nombre: cat.nombre, subruta: nombre };
            }
            return { nombre: nombre, subruta: partes.slice(0, i + 1).join("/") };
        });
    }

    function selectFolder(folderId) {
        const estructura = getEstructura(activeSistemaId);
        const cat = estructura.find(n => n.id === folderId);
        if (cat && cat.carpeta) {
            irARuta(activeSistemaId, cat.carpeta);
            return;
        }
        /* Id desconocido: puede ser una subruta directa (nodos sin mapeo). */
        if (folderId) irARuta(activeSistemaId, folderId);
    }

    /* Icono según la EXTENSIÓN del archivo. Se usa en la tabla de documentos
       para que el tipo se reconozca de un vistazo sin abrirlo. */
    function iconoDeArchivo(nombre) {
        const ext = String(nombre || "").split(".").pop().toLowerCase();
        const mapa = {
            pdf: "fa-file-pdf",
            doc: "fa-file-word", docx: "fa-file-word",
            xls: "fa-file-excel", xlsx: "fa-file-excel", csv: "fa-file-excel",
            ppt: "fa-file-powerpoint", pptx: "fa-file-powerpoint",
            zip: "fa-file-archive", rar: "fa-file-archive", "7z": "fa-file-archive",
            png: "fa-file-image", jpg: "fa-file-image", jpeg: "fa-file-image",
            gif: "fa-file-image", bmp: "fa-file-image", svg: "fa-file-image",
            dwg: "fa-drafting-compass", dxf: "fa-drafting-compass",
            txt: "fa-file-alt", log: "fa-file-alt", md: "fa-file-alt"
        };
        return mapa[ext] || "fa-file-alt";
    }

    function irARuta(sistemaId, subruta) {
        const sis = sistemaId || activeSistemaId;
        const ruta = String(subruta || "").replace(/^\/+|\/+$/g, "");

        navDocs = {
            sistemaId: sis,
            ruta: segmentosConNombre(sis, ruta),
            seq: (navDocs.seq || 0) + 1
        };
        const miSeq = navDocs.seq;

        pintarPanelDocumental();

        const target = document.getElementById("bombeo-folder-content");
        if (!target) return;

        if (!CONFIG.sharePoint.siteUrl || (window.SPApi && SPApi.puedeConsultar && !SPApi.puedeConsultar())) {
            target.innerHTML = renderEstadoCarpeta("sin-raiz");
            return;
        }

        /* La RAÍZ se comporta como cualquier carpeta:
             - las categorías/subcarpetas se pintan como tarjetas en
               `pintarPanelDocumental` (por eso aquí no se repiten), y
             - los ARCHIVOS que estén directamente en la raíz se listan aparte.

           Antes la raíz salía siempre vacía, así que un documento guardado en
           la carpeta general no se veía por ningún lado: había que adivinar en
           qué subcarpeta estaba. Ahora se ve en la vista de entrada.

           Se aprovecha la misma promesa para asegurar la estructura real, de
           modo que el árbol y las tarjetas reciban las carpetas de SharePoint
           (incluidas las que no están en CONFIG) sin una petición extra. */
        if (!ruta) {
            const yaTeniaEstructura = Object.prototype.hasOwnProperty.call(estructuraReal, sis);
            target.innerHTML = `<div class="loading-state">
                <div class="spinner-border" role="status"></div>
                <p class="mt-3">Cargando contenido desde SharePoint…</p>
            </div>`;

            Promise.all([
                cargarEstructuraReal(sis),
                SPApi.getDocumentosArchivos(sis, "")
            ])
                .then(([estructura, archivos]) => {
                    if (miSeq !== navDocs.seq) return;
                    if (!document.contains(target)) return;

                    /* Solo se repinta la cabecera si la estructura acaba de
                       llegar: así las tarjetas pasan de "leyendo…" a las
                       carpetas reales sin repintar cuando ya estaban bien. */
                    if (!yaTeniaEstructura) pintarPanelDocumental();
                    const nuevoTarget = document.getElementById("bombeo-folder-content");
                    if (!nuevoTarget) return;

                    /* En la raíz las carpetas YA están pintadas como tarjetas
                       en la cabecera, así que aquí solo se listan los archivos
                       guardados directamente en la raíz. Si no hay ninguno no
                       se pinta estado vacío: la cuadrícula de carpetas ya dice
                       que la raíz tiene contenido. */
                    nuevoTarget.innerHTML = (archivos && archivos.length)
                        ? pintarListadoCarpeta(sis, "", [], archivos, { conTarjetas: false })
                        : "";
                    enlazarSubcarpetas(nuevoTarget, sis, "");
                })
                .catch(err => {
                    if (miSeq !== navDocs.seq) return;
                    /* Se libera el candado de la raíz: el fallo se muestra en
                       el panel y una nueva llamada (cambio de pestaña, enlace)
                       debe poder reintentar en vez de quedarse en error. */
                    raizPedida[sis] = false;
                    if (!document.contains(target)) return;
                    target.innerHTML = renderEstadoCarpeta(estadoDesdeError(err), err && err.message);
                });
            return;
        }

        target.innerHTML = `<div class="loading-state">
            <div class="spinner-border" role="status"></div>
            <p class="mt-3">Cargando contenido desde SharePoint…</p>
        </div>`;

        Promise.all([
            SPApi.getDocumentosArchivos(sis, ruta),
            obtenerSubcarpetas(sis, ruta)
        ])
            .then(([archivos, subcarpetas]) => {
                /* Respuesta vieja: el usuario ya cambió de carpeta. Se descarta
                   para que no sobrescriba la selección actual. */
                if (miSeq !== navDocs.seq) return;
                if (!document.contains(target)) return;

                /* `obtenerSubcarpetas` ya guarda el resultado en `hijosArbol`,
                   la misma caché que usa el árbol: sin consultas duplicadas. */
                target.innerHTML = pintarListadoCarpeta(sis, ruta, subcarpetas, archivos, {
                    /* En la raíz las carpetas ya se pintaron como tarjetas en
                       `pintarPanelDocumental`: repetirlas aquí las duplicaría. */
                    conTarjetas: true
                });

                enlazarSubcarpetas(target, sis, ruta);
            })
            .catch(err => {
                if (miSeq !== navDocs.seq) return;
                if (!document.contains(target)) return;
                target.innerHTML = renderEstadoCarpeta(estadoDesdeError(err), err && err.message);
            });
    }

    /* ---------- Arranque del panel documental ----------
       `Bombeo.aspx` es una página de pestañas: el árbol documental vive dentro
       de `[data-panel="documentos"]`, que arranca oculto. Pedir /Folders y los
       archivos de la raíz al cargar la página gastaba dos consultas que nadie
       veía hasta pulsar «Documentos».

       Esta función pinta el panel sin red y difiere la carga hasta que el panel
       es visible. En las páginas que NO usan pestañas (Redes y Subestaciones,
       Equipos, Suministro) el panel ya está visible, así que la carga ocurre de
       inmediato y el comportamiento es el de siempre. */
    function arrancarPanelDocumental(sistemaId) {
        pintarPanelDocumental();
        const panel = document.querySelector('.sistema-panel[data-panel="documentos"]');
        const visible = !panel || panel.style.display !== "none";
        if (visible) {
            cargarRaizDocumental(sistemaId);
            return;
        }
        /* Se espera a que el panel se muestre. `mostrarPanelDocumentos` lo
           llama desde el cambio de pestaña; este observador cubre cualquier
           otra vía (enlaces, pruebas) sin depender de que se acuerde llamarlo. */
        const esperar = () => {
            const p = document.querySelector('.sistema-panel[data-panel="documentos"]');
            if (!p || p.style.display !== "none") {
                cargarRaizDocumental(sistemaId);
                return true;
            }
            return false;
        };
        if (esperar()) return;
        const intervalo = window.setInterval(() => {
            if (esperar()) window.clearInterval(intervalo);
        }, 250);
        /* Tope de seguridad: si la pestaña nunca se abre no se queda sondeando
           para siempre. */
        window.setTimeout(() => window.clearInterval(intervalo), 120000);
    }

    /* Carga (una sola vez) la estructura real y los archivos de la raíz.
       Idempotente por tres motivos, que se dan los tres en la práctica:
         · `activateTab("documentos")` la llama ANTES de que exista el árbol
           documental (las pestañas se resuelven primero en el arranque);
         · luego la vuelve a llamar `arrancarPanelDocumental`;
         · y el observador de visibilidad puede llamarla una tercera vez.
       Sin este candado, `getDocumentosArchivos("")` se disparaba dos veces. */
    const raizPedida = {};

    function cargarRaizDocumental(sistemaId) {
        const sis = sistemaId || activeSistemaId;
        if (navDocs.ruta && navDocs.ruta.length) return;   // ya se navegó a una carpeta
        /* `initSistemaTabs` corre ANTES de que exista el árbol documental, y su
           `activateTab("documentos")` llega hasta aquí. Sin esta guarda se
           lanzaría la consulta contra un panel que `renderSistemaTree` está a
           punto de reemplazar: la respuesta se descartaría por
           `document.contains(target)` y los archivos de la raíz no saldrían
           nunca. El árbol se pinta primero; después esta función sí carga. */
        if (!document.querySelector("[data-arbol-sistema]")) return;
        if (raizPedida[sis]) return;
        raizPedida[sis] = true;
        irARuta(sis, "");
    }

    /* URL de DESCARGA REAL de un archivo de SharePoint.
       `download.aspx?SourceUrl=…` responde con `Content-Disposition: attachment`
       y sirve para cualquier tipo: PDF, XLSX, PPTX, DWG. El atributo HTML
       `download` no sirve aquí porque SharePoint entrega los documentos de
       Office con su Content-Type propio y el navegador los pasa a la app nativa.

       La ruta se arma sobre el sitio actual (`/sites/<sitio>/_layouts/15/…`),
       no con una URL absoluta: la app funciona igual en cualquier colección. */
    function urlDescarga(serverRelativeUrl) {
        const ruta = String(serverRelativeUrl || "");
        if (!ruta) return "";
        let base = "";
        try {
            if (window.SPApi && SPApi.getSiteUrl) {
                base = new URL(SPApi.getSiteUrl()).pathname.replace(/\/+$/, "");
            }
        } catch (error) {
            base = "";
        }
        if (!base && window._spPageContextInfo && _spPageContextInfo.webServerRelativeUrl) {
            base = String(_spPageContextInfo.webServerRelativeUrl).replace(/\/+$/, "");
        }
        /* `SourceUrl` viaja como parámetro: se codifica UNA vez. El servidor de
           SharePoint ya espera la ruta tal cual, sin doble escape. */
        return base + "/_layouts/15/download.aspx?SourceUrl=" + encodeURIComponent(ruta);
    }

    /* ---------- Listado de una carpeta ----------
       Marcado ÚNICO que comparten la raíz documental y cualquier subcarpeta:
       tarjetas de subcarpetas + tabla de archivos + estados vacíos. Tenerlo en
       un solo sitio evita que la vista de entrada y la navegación interna se
       comporten distinto (era el origen de que un documento nuevo en la carpeta
       general no apareciera). */
    function pintarListadoCarpeta(sis, ruta, subcarpetas, archivos, opciones) {
        const op = opciones || {};
        const listaSub = subcarpetas || [];
        const listaArch = archivos || [];

        const tarjetas = (op.conTarjetas !== false && listaSub.length)
            ? `<div class="row g-3 mb-4">
                ${listaSub.map(c => `
                    <div class="col-md-6 col-lg-4">
                        <a href="#" class="doc-category d-block text-decoration-none"
                           data-subcarpeta="${escaparAtributo(c.nombre)}">
                            <i class="fas ${iconoDeCarpeta(c.nombre)}"></i>
                            <h6>${escaparAtributo(c.nombre)}</h6>
                        </a>
                    </div>`).join("")}
               </div>`
            : "";

        const tabla = listaArch.length
            ? `<table class="doc-table">
                <thead>
                    <tr><th>Documento</th><th>Modificado</th><th>Tamaño</th><th></th></tr>
                </thead>
                <tbody>
                    ${listaArch.map(f => {
                        const bytes = Number(f.Length);
                        const tam = Number.isFinite(bytes) ? (bytes / 1024).toFixed(1) + " KB" : "—";
                        const fecha = f.TimeLastModified
                            ? new Date(f.TimeLastModified).toLocaleDateString("es-CO") : "—";
                        const url = escaparAtributo(f.ServerRelativeUrl || "");
                        /* DESCARGAR EN SHAREPOINT.
                           El atributo HTML `download` solo funciona en el mismo
                           origen y para tipos que el navegador sabe guardar. En
                           SharePoint, un .xlsx/.pptx/.docx se sirve con
                           `Content-Type` de Office y el navegador lo entrega a
                           la aplicación nativa (Excel/PowerPoint), que abre el
                           archivo en vez de guardarlo. Con PDF "funcionaba"
                           solo porque Chrome lo tiene como visor propio.
                           La ruta correcta es `download.aspx?SourceUrl=…`, que
                           responde con `Content-Disposition: attachment`.
                           Se usa `_layouts/15/download.aspx` del sitio actual. */
                        const descarga = escaparAtributo(urlDescarga(f.ServerRelativeUrl));
                        return `<tr>
                            <td><i class="fas ${iconoDeArchivo(f.Name)} doc-icon"></i> ${escaparAtributo(f.Name || "")}</td>
                            <td>${fecha}</td>
                            <td>${tam}</td>
                            <td class="doc-acciones">
                                <a href="${url}" target="_blank" rel="noopener"
                                   class="btn btn-sm btn-outline-primary"
                                   title="Abrir en una pestaña nueva">
                                    <i class="fas fa-external-link-alt me-1"></i>Abrir
                                </a>
                                <a href="${descarga}"
                                   class="btn btn-sm btn-outline-secondary"
                                   title="Descargar una copia"
                                   rel="noopener">
                                    <i class="fas fa-download"></i>
                                </a>
                            </td>
                        </tr>`;
                    }).join("")}
                </tbody>
            </table>`
            : "";

        if (!listaSub.length && !listaArch.length) {
            return renderEstadoCarpeta("vacia");
        }
        if (!listaArch.length) {
            return tarjetas + `<p class="detalle-nota">Esta carpeta no contiene archivos directamente; navega por sus subcarpetas.</p>`;
        }
        return tarjetas + tabla;
    }

    /* Engancha las tarjetas de subcarpeta del bloque recién pintado. Se hace
       aquí y no en `pintarListadoCarpeta` porque esa función devuelve HTML:
       un solo lugar conoce el contenedor y evita listeners huérfanos. */
    function enlazarSubcarpetas(target, sis, ruta) {
        if (!target) return;
        target.querySelectorAll("[data-subcarpeta]").forEach(enlace => {
            enlace.addEventListener("click", evento => {
                evento.preventDefault();
                const nombre = enlace.getAttribute("data-subcarpeta");
                irARuta(sis, ruta ? ruta + "/" + nombre : nombre);
            });
        });
    }

    /* Pinta cabecera del panel: breadcrumb completo, título de la carpeta
       actual y botón «Carpeta superior». Se ejecuta ANTES de pedir datos, así
       el usuario ve de inmediato dónde está aunque la consulta tarde. */
    function pintarPanelDocumental() {
        const content = document.getElementById("bombeo-content");
        if (!content) return;

        const sis = navDocs.sistemaId;
        const sistema = getSistema(sis);
        const ruta = navDocs.ruta || [];
        const actual = ruta.length ? ruta[ruta.length - 1] : null;

        /* Breadcrumb: "Sistema de Bombeo › … › carpeta actual".
           Cada nivel anterior es clicable; el último es texto. */
        const migas = [`<a href="#" data-nav-ruta="">${escaparAtributo(sistema.nombre)}</a>`];
        ruta.forEach((seg, i) => {
            migas.push(`<span class="separator" aria-hidden="true">›</span>`);
            if (i === ruta.length - 1) {
                migas.push(`<span class="miga-actual">${escaparAtributo(seg.nombre)}</span>`);
            } else {
                migas.push(`<a href="#" data-nav-ruta="${escaparAtributo(seg.subruta)}">${escaparAtributo(seg.nombre)}</a>`);
            }
        });

        /* «Carpeta superior» solo si hay algo de donde subir. */
        const padre = ruta.length > 1 ? ruta[ruta.length - 2].subruta : "";
        const botonPadre = ruta.length
            ? `<button type="button" class="btn-carpeta-superior" data-nav-ruta="${escaparAtributo(padre)}">
                   <i class="fas fa-arrow-up" aria-hidden="true"></i>
                   <span>Carpeta superior</span>
               </button>`
            : "";

        const titulo = actual ? actual.nombre : "Documentación de " + sistema.nombre;
        const categoria = actual ? categoriaDeCarpeta(sis, actual.subruta.split("/")[0]) : null;
        /* En la raíz NO se usa un icono fijo de Bombeo: se usa el icono del
           sistema. Antes decía `fa-water` para los cuatro sistemas. */
        const icono = actual
            ? ((categoria && categoria.icono) || iconoDeCarpeta(actual.nombre))
            : sistema.icono;
        const descripcion = actual
            ? "Documentación técnica asociada a esta carpeta."
            : "Selecciona una categoría para explorar la documentación técnica del sistema.";

        /* En la RAÍZ se muestran las categorías como tarjetas: es el punto de
           entrada natural y evita un panel vacío. Se pintan de `getEstructura`,
           que ya devuelve la mezcla de declaradas + carpetas REALES, así que
           una carpeta nueva (p. ej. COMMISSIONING) aparece aquí sin tocar
           código. Si aún no llegó /Folders queda el aviso de carga. */
        const estructura = getEstructura(sis);
        const tarjetasRaiz = actual ? "" : (estructura.length
            ? `<div class="row g-3 mt-2 mb-3">
            ${estructura.map(n => `
                <div class="col-md-6 col-lg-4">
                    <a href="#" class="doc-category d-block text-decoration-none" data-nav-ruta="${escaparAtributo(n.carpeta || n.id)}">
                        <i class="fas ${n.icono}"></i>
                        <h6>${escaparAtributo(n.nombre)}</h6>
                    </a>
                </div>`).join("")}
        </div>`
            : `<p class="detalle-nota"><i class="fas fa-circle-notch fa-spin"></i> Leyendo las carpetas de la raíz documental…</p>`);

        content.innerHTML = `
            <nav class="breadcrumb-custom" aria-label="Ubicación">${migas.join("")}</nav>
            <div class="doc-cabecera">
                <h3 class="doc-titulo"><i class="fas ${icono} text-primary"></i> ${escaparAtributo(titulo)}</h3>
                ${botonPadre}
            </div>
            <p class="text-muted">${escaparAtributo(descripcion)}</p>
            ${tarjetasRaiz}
            <div id="bombeo-folder-content"></div>
        `;

        /* Un solo listener delegado: cubre migas y botón, y sobrevive a
           cualquier repintado del bloque. */
        content.querySelectorAll("[data-nav-ruta]").forEach(el => {
            el.addEventListener("click", evento => {
                evento.preventDefault();
                irARuta(sis, el.getAttribute("data-nav-ruta"));
            });
        });

        /* Sincroniza árbol y título con la ruta recién pintada.
           `marcarActivoEnArbol()` se llama SIEMPRE, no solo cuando se localiza
           el nodo exacto: si no, la marca de una carpeta anterior se quedaba
           pegada al bajar a niveles que el árbol no materializa. */
        if (ruta.length) expandirRutaEnArbol(sis, actual.subruta);
        else cerrarTodoElArbol();
        marcarActivoEnArbol();
    }

    /* ---------- Normalización de nombres de carpeta ----------
       Se usa solo para COMPARAR nombres (asociación lógica), nunca para
       construir URLs: las URLs conservan el nombre original del archivo.
       Quita tildes y unifica espacios, guiones y guiones bajos.
       Necesario para el caso real "INFORMACIÓN DE MOTORES": una comparación
       literal fallaría según cómo se teclee. */
    function normalizarNombreCarpeta(texto) {
        return String(texto == null ? "" : texto)
            .toLowerCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "")   // sin tildes
            .replace(/[\s_-]+/g, " ")
            .trim();
    }

    /* Busca la categoría de CONFIG que corresponde a una carpeta real de la
       raíz. Se usa para poner la ETIQUETA bonita en el breadcrumb y el icono
       en el título. La navegación en sí NO depende de esto: usa la ruta real.
       Devuelve null si la carpeta no está mapeada (categoría descubierta). */
    function categoriaDeCarpeta(sistemaId, nombreCarpeta) {
        const objetivo = normalizarNombreCarpeta(nombreCarpeta);
        const hallada = getEstructura(sistemaId).find(
            n => n.carpeta && normalizarNombreCarpeta(n.carpeta) === objetivo
        );
        if (hallada) return hallada;
        /* Carpetas descubiertas (no declaradas en CONFIG, o cualquier carpeta
           de un sistema dinámico): se devuelve una categoría sintética con el
           icono deducido del nombre, para que el breadcrumb y el título tengan
           icono en vez de caer a un genérico. */
        if (!nombreCarpeta) return null;
        return { id: nombreCarpeta, nombre: nombreCarpeta, icono: iconoDeCarpeta(nombreCarpeta), carpeta: nombreCarpeta };
    }

    /* Mensaje de estado del árbol documental.
       Se distinguen los cuatro casos que antes caían todos en "Error al
       cargar": carpeta vacía, inexistente, sin permisos y error de conexión.
       Cada uno dice qué hacer, no solo que algo falló. */
    function renderEstadoCarpeta(tipo, detalle) {
        const base = { icono: "fa-folder-open", titulo: "", texto: "" };
        /* El detalle es un nombre de carpeta leído de SharePoint: puede traer
           "&", "<" o comillas. Se escapa una sola vez aquí y no se interpola
           crudo en el HTML. */
        const nom = detalle ? "«" + escaparAtributo(detalle) + "» " : "";
        const mapa = {
            vacia: {
                icono: "fa-folder-open",
                titulo: "Carpeta vacía",
                texto: "Esta carpeta existe pero todavía no tiene documentos."
            },
            "no-existe": {
                icono: "fa-folder-minus",
                titulo: "La carpeta no existe",
                texto: (nom || "No se encontró la carpeta ")
                    + "en la raíz documental del sistema. Revisa el nombre en SharePoint."
            },
            ambigua: {
                icono: "fa-exclamation-triangle",
                titulo: "Referencia ambigua",
                texto: (nom ? "Hay varias carpetas que coinciden con " + nom + ". " : "")
                    + "Define la carpeta exacta en la configuración del sistema."
            },
            "sin-permiso": {
                icono: "fa-lock",
                titulo: "Sin permisos",
                texto: "No tienes permisos para leer esta carpeta (403). Solicita acceso al administrador del sitio."
            },
            "sin-sesion": {
                icono: "fa-user-lock",
                titulo: "Sesión no activa",
                texto: "La sesión de SharePoint caducó (401). Vuelve a iniciar sesión y recarga la página."
            },
            "sin-raiz": {
                icono: "fa-cog",
                titulo: "Raíz documental sin configurar",
                texto: "No hay una raíz documental declarada para este sistema en la configuración."
            },
            "sin-carpetas": {
                icono: "fa-folder-minus",
                titulo: "Sin subcarpetas",
                texto: "La raíz documental del sistema no tiene subcarpetas."
            },
            agrupador: {
                icono: "fa-layer-group",
                titulo: "Sección de agrupación",
                texto: "Esta sección agrupa subcarpetas: elige una de las categorías de arriba para ver sus documentos."
            },
            conexion: {
                icono: "fa-plug",
                titulo: "Error de conexión",
                texto: "No se pudo contactar con SharePoint. Comprueba la red y vuelve a intentarlo."
            }
        };
        const cfg = mapa[tipo] || base;
        return `
            <div class="empty-state">
                <i class="fas ${cfg.icono}"></i>
                <h5>${cfg.titulo}</h5>
                <p>${cfg.texto}</p>
            </div>
        `;
    }

    /* Traduce el error tipado de la capa REST a un estado de interfaz. */
    function estadoDesdeError(err) {
        const codigo = String((err && err.codigo) || "");
        if (codigo === "SIN_PERMISO") return "sin-permiso";
        if (codigo === "SIN_SESION") return "sin-sesion";
        if (codigo === "NO_EXISTE") return "no-existe";
        if (codigo === "SIN_RAIZ") return "sin-raiz";
        const t = String((err && err.message) || "");
        if (t.includes("403")) return "sin-permiso";
        if (t.includes("401")) return "sin-sesion";
        return "conexion";
    }

    function renderEmptyState(title, message) {
        return `
            <div class="empty-state">
                <i class="fas fa-folder-open"></i>
                <h5>${title}</h5>
                <p>${message}</p>
            </div>
        `;
    }

    /* ============================================================
       MAPA OPERACIONAL LEAFLET (Sistema de Bombeo)
       CRS.Simple para plano local / GeoJSON. Sin mapa externo por defecto.
       ============================================================ */
    let operationalMapState = null;
    let fullscreenChangeBound = false;
    let activateSistemaTab = null;

    /* Centro de un tajo: usa lat/lng reales si existen; si no, el centroide del
       polígono (cuando se disponga de él). Devuelve null si está pendiente. */
    function tajoCenter(tajo) {
        if (!tajo) return null;
        if (tajo.lat != null && tajo.lng != null) return [tajo.lat, tajo.lng];
        if (tajo.geometry && tajo.geometry.coordinates && tajo.geometry.coordinates[0]) {
            const points = tajo.geometry.coordinates[0];
            const sum = points.reduce((acc, point) => ({ lat: acc.lat + point[1], lng: acc.lng + point[0] }), { lat: 0, lng: 0 });
            return [sum.lat / points.length, sum.lng / points.length];
        }
        return null;
    }

    function tajoBounds(tajo) {
        if (tajo && tajo.geometry) {
            const b = L.geoJSON(tajo.geometry).getBounds();
            if (b && b.isValid()) return b;
        }
        return null;
    }

    /* Zoom necesario para que la barra de escala marque ~`metros`.
       Solo depende de la latitud: en Cerrejón (11°N) los metros por píxel de
       Web Mercator dan el zoom buscado. Se calcula en vez de fijarlo para que
       siga siendo correcto en otra latitud.

       POR QUÉ NO SE REDONDEA A LA BRAVA
         Leaflet no dibuja cualquier longitud: elige de una lista fija
         (100, 200, 500, 1000, 2000, 5000… m) la mayor que cabe en el ancho
         de la barra. Con `Math.round`, pedir 1000 m daba zoom 14, donde la
         barra mide ~938 m y Leaflet acababa rotulando **500 m** — el mapa
         quedaba más cerca de lo pedido pero mostraba la mitad de la escala.
         Ahora se prueban el zoom calculado y sus dos vecinos, se replica la
         elección de Leaflet para cada uno y se devuelve el que rotula el
         valor MÁS CERCANO al pedido. */
    function escalaRotuladaPorLeaflet(metros, anchoBarraPx) {
        const pasos = [1, 2, 5];
        let mejor = 0;
        for (let exp = 0; exp <= 7; exp += 1) {
            for (let k = 0; k < pasos.length; k += 1) {
                const v = pasos[k] * Math.pow(10, exp);
                if (v <= metros) mejor = v;
            }
        }
        return mejor;
    }

    function zoomParaEscalaMetros(metros, lat) {
        const objetivo = Number(metros) || 100;
        const latRad = ((Number(lat) || 11) * Math.PI) / 180;
        /* metros/píxel en el ecuador a zoom 0 = 156543.03392 */
        const mPorPx = 156543.03392 * Math.cos(latRad);
        const anchoBarra = 100; // Leaflet usa ~100 px por defecto
        const zExacto = Math.log2((mPorPx * anchoBarra) / objetivo);
        const candidatos = [
            Math.round(zExacto) - 1,
            Math.round(zExacto),
            Math.round(zExacto) + 1
        ];
        let mejorZ = Math.round(zExacto);
        let mejorDist = Infinity;
        candidatos.forEach(z => {
            const acotado = Math.max(1, Math.min(19, z));
            const barraReal = (mPorPx / Math.pow(2, acotado)) * anchoBarra;
            const rotulo = escalaRotuladaPorLeaflet(barraReal, anchoBarra);
            const dist = Math.abs(rotulo - objetivo);
            if (dist < mejorDist) { mejorDist = dist; mejorZ = acotado; }
        });
        return mejorZ;
    }

    /* Duración del vuelo, en segundos. Se centraliza aquí para que TODOS los
       desplazamientos del mapa (tajo, bomba, filtro, recentrar) tengan el
       mismo ritmo y se puedan ajustar en un solo sitio. */
    function duracionVuelo() {
        const d = Number(CONFIG.mapa && CONFIG.mapa.duracionVuelo);
        return Number.isFinite(d) && d > 0 ? d : 1.8;
    }

    /* Vuela a un tajo con la escala de referencia de CONFIG.mapa.zoomEscalaMetros
       (100 m). Es la MISMA escala que usan los filtros laterales: una sola
       referencia en toda la vista.

       Si el tajo declara varios niveles (Tabaco tiene B1 −180 N, B2 −60 N y
       B3 +60 N, repartidos ~970 m), el mapa se centra en el punto MEDIO de los
       niveles y aplica el zoom de trabajo. NO se usa `flyToBounds` con los
       niveles: eso obliga a alejar el mapa hasta que los tres quepan y el
       acercamiento se pierde (el usuario lo percibía como «el clic no hace
       zoom»).

       Con polígono se centra en su centro y se aplica el mismo zoom: el
       polígono aporta el centro, no el nivel de acercamiento. */
    function flyToTajo(tajo) {
        if (!operationalMapState || !tajo) return;
        const map = operationalMapState.map;
        const center = tajoCenter(tajo);
        if (!center) return;

        const escala = (CONFIG.mapa && CONFIG.mapa.zoomEscalaMetros) || 100;

        /* Niveles del tajo: se centra en su punto medio y se aplica el zoom
           de trabajo. Así el acercamiento SIEMPRE se nota. */
        const niveles = (CONFIG.nivelesTajos || []).filter(n =>
            claveTajo(n.tajo) === claveTajo(tajo.id) && Number.isFinite(n.lat) && Number.isFinite(n.lng)
        );
        if (niveles.length > 1) {
            const latMed = niveles.reduce((a, n) => a + n.lat, 0) / niveles.length;
            const lngMed = niveles.reduce((a, n) => a + n.lng, 0) / niveles.length;
            map.flyTo([latMed, lngMed], zoomParaEscalaMetros(escala, latMed), { duration: duracionVuelo() });
            return;
        }

        const zoomObjetivo = zoomParaEscalaMetros(escala, center[0]);

        const b = tajoBounds(tajo);
        if (b) {
            map.flyTo(b.getCenter(), zoomObjetivo, { duration: duracionVuelo() });
            return;
        }
        map.flyTo(center, zoomObjetivo, { duration: duracionVuelo() });
    }

    function lineLength(line) {
        if (line.longitudM) return Number(line.longitudM);
        const coords = line.geometria && line.geometria.coordinates;
        if (!coords || coords.length < 2) return null;
        return Math.round(polylineLengthM(coords));
    }

    /* ---------- Geometría en metros (WGS84, escala local) ---------- */
    function haversineM(lat1, lng1, lat2, lng2) {
        const toRad = d => (d * Math.PI) / 180;
        const dLat = toRad(lat2 - lat1);
        const dLng = toRad(lng2 - lng1);
        const a = Math.sin(dLat / 2) ** 2 + Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLng / 2) ** 2;
        return 2 * 6371000 * Math.asin(Math.sqrt(a));
    }

    function polylineLengthM(coords) {
        let total = 0;
        for (let i = 1; i < coords.length; i += 1) {
            total += haversineM(coords[i - 1][1], coords[i - 1][0], coords[i][1], coords[i][0]);
        }
        return total;
    }

    /* Proyección local equirectangular (precisión suficiente a escala de tajo). */
    function localProjection(refLat) {
        return { kx: 111320 * Math.cos((refLat * Math.PI) / 180), ky: 110574 };
    }

    /* Punto más cercano de una polilínea (coords [lng, lat]).
       Devuelve { dist (m), lng, lat, posM (m desde el inicio), segmento }. */
    function nearestPointOnPolyline(coords, point) {
        const { kx, ky } = localProjection(point[1]);
        const px = point[0] * kx, py = point[1] * ky;
        let best = { dist: Infinity, lng: point[0], lat: point[1], posM: 0, segmento: 0 };
        let acc = 0;
        for (let i = 1; i < coords.length; i += 1) {
            const ax = coords[i - 1][0] * kx, ay = coords[i - 1][1] * ky;
            const bx = coords[i][0] * kx, by = coords[i][1] * ky;
            const dx = bx - ax, dy = by - ay;
            const len2 = dx * dx + dy * dy;
            let t = len2 === 0 ? 0 : ((px - ax) * dx + (py - ay) * dy) / len2;
            t = Math.max(0, Math.min(1, t));
            const qx = ax + t * dx, qy = ay + t * dy;
            const dist = Math.hypot(px - qx, py - qy);
            const segLen = Math.hypot(dx, dy);
            if (dist < best.dist) {
                best = { dist, lng: qx / kx, lat: qy / ky, posM: acc + t * segLen, segmento: i - 1 };
            }
            acc += segLen;
        }
        return best;
    }

    /* Punto de la polilínea a una distancia dada (m) desde el inicio.
       Se usa para colocar estaciones por lineaId + posicionM. */
    function pointAtDistanceM(coords, meters) {
        if (!coords || coords.length < 2) return null;
        const { kx, ky } = localProjection(coords[0][1]);
        let remaining = Math.max(0, meters);
        let acc = 0;
        for (let i = 1; i < coords.length; i += 1) {
            const ax = coords[i - 1][0] * kx, ay = coords[i - 1][1] * ky;
            const bx = coords[i][0] * kx, by = coords[i][1] * ky;
            const len = Math.hypot(bx - ax, by - ay);
            if (remaining <= len || i === coords.length - 1) {
                const t = len === 0 ? 0 : Math.min(1, remaining / len);
                return { lng: (ax + t * (bx - ax)) / kx, lat: (ay + t * (by - ay)) / ky, posM: acc + t * len };
            }
            remaining -= len;
            acc += len;
        }
        return null;
    }

    /* ---------- Almacenamiento local del borrador (modo trazado) ---------- */
    const MAP_LOCAL_KEY = "energia.mapa.bombeo.v1";

    function validLineShape(line) {
        return !!line && !!line.id && line.geometria && line.geometria.type === "LineString"
            && Array.isArray(line.geometria.coordinates) && line.geometria.coordinates.length >= 2;
    }

    function validStationShape(station) {
        return !!station && !!station.id && typeof station.lat === "number" && typeof station.lng === "number";
    }

    function validGroupShape(grupo) {
        return !!grupo && !!grupo.id && !!grupo.lineaId
            && Array.isArray(grupo.estaciones) && grupo.estaciones.length >= 2;
    }

    function readLocalMapData() {
        try {
            const raw = window.localStorage.getItem(MAP_LOCAL_KEY);
            if (!raw) return null;
            const data = JSON.parse(raw);
            return {
                lineas: (Array.isArray(data.lineas) ? data.lineas : []).filter(validLineShape),
                estaciones: (Array.isArray(data.estaciones) ? data.estaciones : []).filter(validStationShape),
                grupos: (Array.isArray(data.grupos) ? data.grupos : []).filter(validGroupShape)
            };
        } catch (error) {
            return null;
        }
    }

    function writeLocalMapData() {
        if (!operationalMapState) return null;
        // Los [DATO DE EJEMPLO] nunca se guardan en el borrador del usuario.
        const lineas = operationalMapState.lines.filter(line => !isDemoItem(line));
        const estaciones = operationalMapState.stations.filter(station => !isDemoItem(station));
        const grupos = (operationalMapState.grupos || []).filter(grupo => !isDemoItem(grupo));
        try {
            window.localStorage.setItem(MAP_LOCAL_KEY, JSON.stringify({
                guardado: new Date().toISOString(),
                lineas,
                estaciones,
                grupos
            }));
            return { lineas: lineas.length, estaciones: estaciones.length, grupos: grupos.length };
        } catch (error) {
            return { error: error.message, lineas: lineas.length, estaciones: estaciones.length };
        }
    }

    /* ============================================================
       FUENTE DE DATOS DEL MAPA
       Ejemplos ([DATO DE EJEMPLO]) vs borrador local vs SharePoint.
       Compatible sin servidor: los ejemplos viven en js/demo-data.js
       (script local con ruta relativa, sin fetch), y localStorage
       es opcional (todo acceso va protegido con try/catch).
       ============================================================ */
    const MAP_FUENTE_KEY = "energia.mapa.bombeo.fuente";
    let fuenteForzada = null; // se usa cuando SharePoint entrega datos reales

    function isDemoItem(item) {
        return !!item && item.demo === true;
    }

    function readFuentePref() {
        try {
            const value = window.localStorage.getItem(MAP_FUENTE_KEY);
            return value === "local" || value === "ejemplos" ? value : null;
        } catch (error) {
            return null;
        }
    }

    function writeFuentePref(mode) {
        try {
            window.localStorage.setItem(MAP_FUENTE_KEY, mode);
            return true;
        } catch (error) {
            return false;
        }
    }

    /* Carga los ejemplos desde window.DEMO_BOMBEO (js/demo-data.js).
       Las estaciones se calculan sobre su línea con posicionM; los
       grupos paralelos aportan la configuración A/B de cada emplazamiento. */
    function loadDemoBombeo() {
        const demo = window.DEMO_BOMBEO;
        if (!demo || !Array.isArray(demo.lineas)) return { lines: [], stations: [], grupos: [] };
        const lines = demo.lineas.filter(validLineShape).map(line => {
            const copy = JSON.parse(JSON.stringify(line));
            copy.demo = true;
            copy.longitudM = Math.round(polylineLengthM(copy.geometria.coordinates));
            if (!Array.isArray(copy.niveles)) copy.niveles = [];
            return copy;
        });
        const byId = {};
        lines.forEach(line => { byId[line.id] = line; });
        const grupos = (demo.gruposParalelos || []).map(grupo => {
            const line = byId[grupo.lineaId];
            if (!line || !grupo.id || !Array.isArray(grupo.estaciones) || grupo.estaciones.length < 2) return null;
            const total = polylineLengthM(line.geometria.coordinates);
            const pos = Math.max(0, Math.min(Number(grupo.posicionM) || 0, total));
            return {
                id: grupo.id,
                lineaId: grupo.lineaId,
                tajoId: grupo.tajoId || line.tajo,
                posicionM: Math.round(pos),
                configuracion: "paralelo",
                estaciones: grupo.estaciones.slice(),
                geometriaConfirmada: grupo.geometriaConfirmada === true,
                lateralM: Number(grupo.lateralM) || 80,
                retornoM: Number(grupo.retornoM) || 160,
                fuente: grupo.fuente || "[DATO DE EJEMPLO] Conexión funcional de ejemplo",
                demo: true
            };
        }).filter(Boolean);
        const grupoById = {};
        grupos.forEach(grupo => { grupoById[grupo.id] = grupo; });
        const stations = [];
        (demo.estaciones || []).forEach(station => {
            const line = byId[station.lineaId];
            if (!line || station.posicionM == null || !station.id) return;
            const total = polylineLengthM(line.geometria.coordinates);
            const pos = Math.max(0, Math.min(Number(station.posicionM) || 0, total));
            const point = pointAtDistanceM(line.geometria.coordinates, pos);
            if (!point) return;
            const grupo = station.grupoId ? grupoById[station.grupoId] : null;
            stations.push({
                id: station.id,
                lineaId: line.id,
                tajoId: station.tajoId || line.tajo,
                grupoId: grupo ? grupo.id : null,
                paraleloEtiqueta: grupo ? (grupo.estaciones.indexOf(station.id) === 0 ? "A" : "B") : null,
                nombre: station.nombre || station.id,
                estado: station.estado || "operativo",
                tipo: station.tipo === "empalme" || station.tipo === "sumidero" ? station.tipo : "estacion",
                fuente: station.fuente || null,
                lat: point.lat,
                lng: point.lng,
                posicionM: Math.round(pos),
                aproximado: true,
                demo: true
            });
        });
        return { lines, stations, grupos };
    }

    function localDraftHasData() {
        const draft = readLocalMapData();
        return !!(draft && (draft.lineas.length || draft.estaciones.length));
    }

    /* Prioridad de la fuente: SharePoint real > preferencia guardada >
       borrador local con datos > ejemplos. En modo trazado el borrador
       local es la fuente por defecto (los ejemplos no se editan). */
    function resolveFuenteMode() {
        if (fuenteForzada) return fuenteForzada;
        const pref = readFuentePref();
        if (pref) return pref;
        if (isTrazadoMode()) return "local";
        return localDraftHasData() ? "local" : "ejemplos";
    }

    /* Hay datos REALES en SharePoint?
       Si las listas devuelven filas, son la fuente: el mapa no debe
       mostrar los datos de prueba. */
    function datosSharePointPresentes() {
        if (!operationalMapState) return false;
        const conSp = (operationalMapState.stations || []).filter(s => s.sharePointId);
        if (conSp.length) return true;
        return !!(operationalMapState.lines || []).some(l => l.fuente === "SharePoint");
    }
    function buildFuenteData(mode) {
        const baseLines = CONFIG.lineasBombeo || [];
        const baseStations = CONFIG.estaciones || [];
        // Con SharePoint como fuente no se cargan los datos de prueba:
        // el mapa muestra solo lo que viene de las listas.
        if (mode === "ejemplos" && !datosSharePointPresentes()) {
            const demo = loadDemoBombeo();
            return { lines: baseLines.concat(demo.lines), stations: baseStations.concat(demo.stations), grupos: demo.grupos };
        }
        const draft = readLocalMapData();
        return {
            lines: baseLines.concat(draft ? draft.lineas : []),
            stations: baseStations.concat(draft ? draft.estaciones : []),
            grupos: draft ? draft.grupos : []
        };
    }

    function fuenteLabel(mode) {
        if (mode === "sharepoint") return "Fuente: SharePoint";
        if (mode === "local") return "Fuente: borrador local";
        return "Fuente: ejemplos";
    }

    /* Indicador visible + botones «Usar mis trazados» / «Restaurar ejemplos». */
    function updateSourceControls() {
        if (!operationalMapState) return;
        const mode = operationalMapState.fuenteMode;
        const label = document.querySelector(".mapa-source-label");
        if (label) label.textContent = operationalMapState.fuenteError || fuenteLabel(mode);
        const btnLocal = document.getElementById("mapa-usar-local");
        const btnDemo = document.getElementById("mapa-restaurar-ejemplos");
        const hasDraft = localDraftHasData();
        if (btnLocal) {
            btnLocal.hidden = mode !== "ejemplos";
            btnLocal.disabled = !hasDraft;
            btnLocal.title = hasDraft ? "Ver solo tus trazados guardados" : "Aún no hay borrador local guardado";
        }
        if (btnDemo) btnDemo.hidden = mode !== "local";
    }

    /* Cambia la fuente activa y vuelve a renderizar (no borra ni sobrescribe
       nada: el borrador local y los ejemplos se conservan íntegros). */
    function setFuenteMode(mode, options) {
        if (!operationalMapState) return false;
        const opts = options || {};
        if (isTrazadoMode() && operationalMapState.trazadoCancelDraft) {
            if (!opts.confirmado && !window.confirm("Cambiar la fuente de datos descarta la edición en curso (no se borra nada guardado). ¿Continuar?")) {
                return false;
            }
            operationalMapState.trazadoCancelDraft();
        }
        if (!writeFuentePref(mode)) {
            toast("No se pudo guardar la preferencia (localStorage no disponible); se aplica solo en esta sesión.", "error");
        }
        operationalMapState.fuenteMode = mode;
        operationalMapState.fuenteError = null;
        const data = buildFuenteData(mode);
        operationalMapState.lines = data.lines;
        operationalMapState.stations = data.stations;
        operationalMapState.grupos = data.grupos || [];
        operationalMapState.gruposExpandidos = new Set();
        renderLineasOnMap();
        updateSourceControls();
        return true;
    }

    /* Reproyecta sobre la línea todas las estaciones ancladas a ella.
       Si la nueva longitud queda por debajo de posicionM, la estación se
       ajusta al extremo con aviso (nunca queda flotando fuera de la línea). */
    function reprojectStationsOfLine(line) {
        if (!line || !line.geometria) return;
        const total = polylineLengthM(line.geometria.coordinates);
        operationalMapState.stations.forEach(station => {
            if (station.lineaId !== line.id || station.posicionM == null) return;
            let pos = Number(station.posicionM) || 0;
            let clamped = false;
            if (pos > total) {
                pos = total;
                clamped = true;
            }
            const point = pointAtDistanceM(line.geometria.coordinates, pos);
            if (!point) return;
            station.posicionM = Math.round(pos);
            station.lat = point.lat;
            station.lng = point.lng;
            if (clamped) {
                toast(`[AVISO] ${station.id}: su posición (${station.posicionM} m) supera la nueva longitud de ${line.id} (${Math.round(total)} m); se ajustó al extremo.`, "error");
            }
        });
        (operationalMapState.grupos || []).forEach(grupo => {
            if (grupo.lineaId !== line.id || grupo.posicionM == null) return;
            if (grupo.posicionM > total) {
                grupo.posicionM = Math.round(total);
                toast(`[AVISO] El grupo ${grupo.id} supera la nueva longitud de ${line.id} (${Math.round(total)} m); se ajustó al extremo.`, "error");
            }
        });
    }

    /* Normaliza el estado de una LINEA.
       BomLineas y BomEstaciones usan vocabularios distintos:
         BomLineas      -> disponible | standby | down | en proceso | no-disponible | mantenimiento
         BomEstaciones  -> operativo   | standby | down | en proceso | alerta | fuera-servicio
       Si alguien escribe en BomLineas un estado de estacion ("operativo"), la
       linea se pintaba GRIS y sin flujo porque no habia clave en
       CONFIG.estadosLinea. Aqui se traduce antes de consultar la paleta. */
    const ESTADO_ESTACION_A_LINEA = {
        "operativo": "disponible",
        "alerta": "standby",
        "fuera-servicio": "down"
    };

    function estadoLineaNormalizado(estado) {
        if (estado == null) return "down";
        const crudo = String(estado).trim();
        if (!crudo) return "down";
        // 1) Clave valida de linea: se usa tal cual.
        if (CONFIG.estadosLinea[crudo]) return crudo;
        // 2) Clave valida de estacion: se traduce a su equivalente de linea.
        const equivalencia = ESTADO_ESTACION_A_LINEA[crudo.toLowerCase()];
        if (equivalencia) return equivalencia;
        // 3) Alias conocidos (con o sin guion).
        const alias = {
            "disponible": "disponible",
            "standby": "standby",
            "down": "down",
            "en proceso": "en proceso",
            "no-disponible": "no-disponible",
            "no disponible": "no-disponible",
            "mantenimiento": "mantenimiento"
        };
        const clave = alias[crudo.toLowerCase()];
        if (clave) return clave;
        return "down";
    }

    function lineState(line) {
        const clave = estadoLineaNormalizado(line && line.estado);
        return CONFIG.estadosLinea[clave] || CONFIG.estadosLinea.down;
    }

    function diameterWeight(diameter) {
        const value = Number(diameter) || 8;
        /* Minimo 2.6 px: con 1.5 px el halo blanco tapaba el color de estado
           y todas las tuberias se veian como una linea gris clara.
           El color de estado tiene que dominar sobre el halo. */
        return Math.max(2.6, Math.min(4.5, value / 5));
    }

    /* Factor de escala del GROSOR DE LINEA segun el zoom.

       LIMITES APRETADOS A PROPOSITO: solo se afina al acercarse, casi nada
       al alejarse. Con el rango anterior (0.6x a 1.4x) al alejar el zoom la
       tuberia se quedaba en 0.6 del grosor, y en un tramo largo como
       Tabaco -> Embalse 140 (4 km) eso la hacia "flaca" y casi invisible
       frente al trazado del plano. Ahora el rango es 0.9x a 1.3x: la linea
       conserva practicamente su peso en toda la escala, y al acercarse
       gana solo lo justo para que las pistas paralelas se distingan. */
    function mapScaleFactor(zoom) {
        const e = CONFIG.mapa.escala || {};
        const zoomRef = e.zoomRef != null ? e.zoomRef : 14;
        const k = e.k != null ? e.k : 0.4;
        const min = e.factorMin != null ? e.factorMin : 0.9;
        const max = e.factorMax != null ? e.factorMax : 1.3;
        const raw = Math.pow(2, (zoom - zoomRef) * k);
        return Math.max(min, Math.min(max, raw));
    }

    function scaleWeight(basePx, factor) {
        const e = CONFIG.mapa.escala || {};
        const min = e.minPx != null ? e.minPx : 1;
        const max = e.maxPx != null ? e.maxPx : 14;
        return Math.max(min, Math.min(max, basePx * factor));
    }

    /* Aplica la escala a líneas (grosor en px) y publica --map-scale para los divIcon. */
    function applyMapScale(zoom) {
        if (!operationalMapState) return;
        const factor = mapScaleFactor(zoom);
        const container = operationalMapState.map.getContainer();
        const shell = container.closest(".mapa-leaflet-shell");
        if (shell) shell.style.setProperty("--map-scale", factor.toFixed(3));
        Object.values(operationalMapState.lineLayerById).forEach(entry => {
            const base = entry.core.options.baseWeight || diameterWeight(entry.core.options.diameter);
            const coreWeight = scaleWeight(base, factor);
            entry.core.setStyle({ weight: coreWeight });
            /* El halo debe ser SIEMPRE el mismo margen que al crear la capa
               (createLineLayers usa +2). Con +3 el halo crecia mas rapido que
               el trazo de color y a zoom alto tapaba las pistas vecinas. */
            entry.halo.setStyle({ weight: coreWeight + 2 });
            if (entry.flow) entry.flow.setStyle({ weight: Math.max(1, coreWeight * .5) });
        });
    }

    function parseJsonArray(value) {
        if (Array.isArray(value)) return value;
        if (typeof value === "string" && value.trim()) {
            try {
                const parsed = JSON.parse(value);
                return Array.isArray(parsed) ? parsed : [];
            } catch (error) {
                return [];
            }
        }
        return [];
    }

    function normalizeSharePointLine(item) {
        let geometry = item.Geometria;
        if (typeof geometry === "string") {
            try { geometry = JSON.parse(geometry.replace(/\r?\n/g, "")); } catch (error) { geometry = null; }
        }
        /* SharePoint devuelve la columna Note como TEXTO con un array plano
           [[lng,lat],...]. La app trabaja con el objeto GeoJSON
           {type:"LineString", coordinates:[...]}. Se aceptan las dos formas
           para no depender de como se haya escrito el dato. */
        if (Array.isArray(geometry)) {
            geometry = { type: "LineString", coordinates: geometry };
        }
        if (!geometry || geometry.type !== "LineString" || !Array.isArray(geometry.coordinates)) {
            geometry = null;
        }
        return {
            id: item.Title || item.Id || "[ID]",
            title: item.Title || "[Línea sin título]",
            tajo: item.Tajo || "[TAJO]",
            estado: item.Estado || (item.Disponible ? "disponible" : "no-disponible"),
            diametroPulgadas: item.DiametroPulgadas,
            longitudM: item.LongitudM,
            caudalM3h: item.CaudalM3h,
            material: item.Material || "[MATERIAL]",
            disponible: item.Disponible,
            fechaActualizacion: item.FechaActualizacion || "[FECHA]",
            origen: item.Origen || "SharePoint",
            /* Sentido real del flujo. El usuario lo confirmo: el agua SUBE,
               de sumidero (-180 N) hacia el embalse 140 y de ahi hacia arriba.
               "fin-inicio" = el flujo va del ultimo vertice al primero. */
            flujo: { direccion: item.FlujoDireccion || "fin-inicio", confirmada: !!item.FlujoDireccion },
            niveles: parseJsonArray(item.Niveles),
            geometria: geometry
        };
    }

    function normalizeSharePointStation(item) {
        return {
            id: item.Title || item.id || "[ID]",
            lineaId: item.LineaId || item.lineaId || null,
            tajoId: item.Tajo || item.tajoId || null,
            nombre: item.nombre || item.Title || "[POR DEFINIR]",
            estado: item.Estado || item.estado || "operativo",
            tipo: item.TipoEstacion || item.Tipo || item.tipo || "estacion",
            lat: Number(item.Latitud != null ? item.Latitud : item.lat),
            lng: Number(item.Longitud != null ? item.Longitud : item.lng),
            posicionM: item.PosicionM != null ? Number(item.PosicionM) : (item.posicionM != null ? Number(item.posicionM) : null),
            aproximado: item.Aproximado === true || item.aproximado === true
        };
    }

    /* Normaliza una estacion (bomba) de la lista BomEstaciones. */
    function normalizeSharePointStation(item) {
        return {
            id: item.Title || item.id || "[ID]",
            lineaId: item.LineaId || item.lineaId || null,
            tajoId: item.Tajo || item.tajoId || null,
            nombre: item.Nombre || item.nombre || item.Title || "[POR DEFINIR]",
            estado: item.Estado || item.estado || "operativo",
            /* De dónde salió el estado que se está mostrando. El API ya lo
               resolvió con la regla de predominio: si la bitácora en vivo es
               más reciente manda `bitacora`; si no, el cierre del formulario;
               y si la bomba no tiene filas en ninguna de las dos listas, queda
               el estado base de BomEstaciones (`lista`). La ficha lo usa para
               no afirmar "sin reporte" cuando en realidad nunca se reportó. */
            estadoOrigen: item.EstadoOrigen || "lista",
            estadoFecha: item.EstadoFecha || null,
            estadoTurno: item.EstadoTurno || "",
            estadoMotivo: item.EstadoMotivo || "",
            estadoMotivoTexto: item.EstadoMotivoTexto || "",
            estadoObservaciones: item.EstadoObservaciones || "",
            tipo: item.TipoEstacion || item.Tipo || item.tipo || "estacion",
            lat: Number(item.Latitud != null ? item.Latitud : item.lat),
            lng: Number(item.Longitud != null ? item.Longitud : item.lng),
            posicionM: item.PosicionM != null ? Number(item.PosicionM) : (item.posicionM != null ? Number(item.posicionM) : null),
            aproximado: item.Aproximado === true || item.aproximado === true,
            /* Nivel del equipo (-180 N, -60 N, +60 N...) y equipo fisico (B1,
               B2, B3). Una misma coordenada puede tener VARIAS bombas: cada
               bomba es una fila con su propio nivel/equipo. */
            nivel: item.Nivel || null,
            equipoId: item.Equipo || null,
            altitudM: item.AltitudM != null ? Number(item.AltitudM) : null,
            grupoId: item.GrupoId || null,
            paraleloEtiqueta: item.Paralelo || null,
            fechaActualizacion: item.FechaActualizacion || "[FECHA]",
            equipo: {
                bomba: item.Bomba || null,
                estadoBomba: item.EstadoBomba || null,
                modeloBomba: item.ModeloBomba || null,
                motor: item.Motor || null,
                modeloMotor: item.ModeloMotor || null,
                estadoMotor: item.EstadoMotor || null,
                conjunto: item.Conjunto || null,
                estadoConjunto: item.EstadoConjunto || null
            },
            ubicacion: item.Ubicacion || null,
            fechaUltimaRevision: item.FechaUltimaRevision || null,
            observacion: item.Observacion || null,
            /* INDICADOR (Si/No en BomEstaciones): la bomba entra en los
               contadores solo si esta casilla esta MARCADA.
               En SharePoint una casilla sin marcar llega como `null`, no
               como `false`, asi que solo `true` cuenta. Si la columna no
               existe en la lista (listas antiguas) se asume `true` para no
               dejar los indicadores a cero por un campo ausente. */
            indicador: Object.prototype.hasOwnProperty.call(item, "Indicador")
                ? item.Indicador === true
                : true,
            sharePointId: item.Id != null ? item.Id : null,
            fotos: []
        };
    }
    /* Normaliza un tajo de la lista BomTajos.

       Dos columnas Si/No INDEPENDIENTES:
         VisibleFiltros -> aparece en el selector y en el rail
         VisibleMapa    -> se dibuja en el mapa

       IMPORTANTE sobre los valores: en SharePoint una casilla Si/No SIN
       marcar llega como `null`, no como `false`. Comparar con `!== false`
       hacía que TODO apareciera, porque null !== false. Se compara contra el
       valor verdadero: solo `true` cuenta como marcado.
       Si la columna no existe en la lista (listas antiguas), se asume `true`
       para no esconder nada por un campo ausente. */
    function normalizeSharePointTajo(item) {
        const tieneFiltros = Object.prototype.hasOwnProperty.call(item, "VisibleFiltros");
        const tieneMapa = Object.prototype.hasOwnProperty.call(item, "VisibleMapa");
        return {
            id: item.Title || item.Id || "[ID]",
            nombre: item.Nombre || item.Title || "[TAJO]",
            zona: item.Zona || "",
            /* El Tipo de la lista BomTajos distingue tajo, embalse y
               booster. Un booster de demostración se dibuja en el mapa
               pero no entra en los contadores operativos. */
            tipo: item.Tipo || "tajo",
            /* `demo` se deriva del Tipo, no de una columna aparte: así el
               comportamiento se controla desde SharePoint sin tocar código. */
            demo: String(item.Tipo || "").toLowerCase() === "booster",
            lat: item.Latitud != null ? Number(item.Latitud) : null,
            lng: item.Longitud != null ? Number(item.Longitud) : null,
            aproximado: item.Aproximado === true,
            fuente: item.Fuente || "SharePoint",
            fechaActualizacion: item.FechaActualizacion || null,
            /* Solo `true` (casilla marcada) hace visible. null = no marcada. */
            visibleFiltros: tieneFiltros ? item.VisibleFiltros === true : true,
            visibleMapa: tieneMapa ? item.VisibleMapa === true : true
        };
    }

    /* Tajos que deben aparecer en los FILTROS (selector + rail).
       `visibleFiltros` ya viene resuelto a booleano por el normalizador:
       solo `true` (casilla marcada en SharePoint) es visible. */
    function getTajosParaFiltro() {
        return (CONFIG.tajos || []).filter(t => t.visibleFiltros !== false);
    }

    /* Zoom mínimo propio de un tajo.
       Los tajos de operación NO tienen umbral (lod.tajos = 0): se ven desde
       la vista general. El booster de demostración sí lo tiene
       (CONFIG.mapa.lod.booster) porque no es un tajo real.
       Devuelve null cuando el tajo no tiene umbral propio. */
    function zoomMinimoTajo(tajo) {
        if (!tajo || tajo.demo !== true) return null;
        const lod = (CONFIG.mapa && CONFIG.mapa.lod) || {};
        /* Zoom 14 = barra de escala de 500 m en Cerrejón (11° N). Medido en
           el mapa: 13 -> 1 km, 14 -> 500 m, 15 -> 300 m, 16 -> 200 m. */
        return lod.booster != null ? lod.booster : 14;
    }

    /* ¿Este tajo debe estar pintado con el zoom indicado? */
    function tajoVisibleEnZoom(tajo, zoom) {
        const minimo = zoomMinimoTajo(tajo);
        if (minimo == null) return true;
        const z = Number(zoom);
        if (!Number.isFinite(z)) return true;
        return z >= minimo;
    }

    /* Tajos que deben dibujarse en el MAPA. */
    function getTajosParaMapa() {
        return (CONFIG.tajos || []).filter(t => t.visibleMapa !== false);
    }

    /* Tajos que deben aparecer en los FILTROS (selector + rail).
       El mapa NO usa esta lista: dibuja todos los tajos con coordenadas. */
    function getTajosParaFiltro() {
        return (CONFIG.tajos || []).filter(t => t.visibleFiltros !== false);
    }
    /* Exportación con los nombres de columna de la lista SharePoint (Geometria
       como texto GeoJSON). */
    function toSharePointLine(line) {
        return {
            Title: line.id,
            Tajo: line.tajo,
            Estado: line.estado,
            DiametroPulgadas: line.diametroPulgadas != null ? line.diametroPulgadas : null,
            LongitudM: line.longitudM != null ? line.longitudM : lineLength(line),
            CaudalM3h: line.caudalM3h != null ? line.caudalM3h : null,
            Material: line.material || "[POR DEFINIR]",
            Disponible: line.estado === "disponible",
            Geometria: JSON.stringify(line.geometria),
            Niveles: JSON.stringify(line.niveles || []),
            FlujoDireccion: line.flujo ? line.flujo.direccion : null,
            FlujoConfirmada: line.flujo ? line.flujo.confirmada === true : null,
            Explicito: line.fuente || null,
            FechaActualizacion: new Date().toISOString()
        };
    }

    function toSharePointStation(station) {
        return {
            Title: station.id,
            LineaId: station.lineaId || "",
            Tajo: station.tajoId || "",
            Estado: station.estado,
            TipoEstacion: station.tipo || "estacion",
            GrupoId: station.grupoId || null,
            Paralelo: station.paraleloEtiqueta || null,
            PosicionM: station.posicionM != null ? Math.round(station.posicionM) : null,
            Latitud: station.lat,
            Longitud: station.lng,
            Aproximado: station.aproximado === true
        };
    }

    function toSharePointGrupo(grupo) {
        return {
            Title: grupo.id,
            LineaId: grupo.lineaId,
            Tajo: grupo.tajoId || "",
            Configuracion: grupo.configuracion || "paralelo",
            Estaciones: JSON.stringify(grupo.estaciones || []),
            PosicionM: grupo.posicionM != null ? Math.round(grupo.posicionM) : null,
            GeometriaConfirmada: grupo.geometriaConfirmada === true,
            LateralM: grupo.lateralM != null ? grupo.lateralM : null,
            RetornoM: grupo.retornoM != null ? grupo.retornoM : null,
            Nota: grupo.fuente || "[POR DEFINIR]"
        };
    }

    function renderEstacionesMapa(containerId) {
        const c = document.getElementById(containerId);
        if (!c) return;
        if (typeof L === "undefined") {
            c.innerHTML = renderEmptyState("Mapa no disponible", "Leaflet no está cargado localmente.");
            return;
        }

        const estados = CONFIG.estadosEstacion || {};
        const lineStates = CONFIG.estadosLinea || {};
        const tema = CONFIG.tema || {};
        /* Variables CSS del tema: el CSS no lleva colores fijos. */
        const varsTema = [
            `--bm-acento:${tema.acento || "#00AFAA"}`,
            `--bm-pista:${tema.pistaMedidor || "#E2E8F0"}`,
            `--bm-linea:${tema.lineaTenue || "#E2E8F0"}`,
            `--bm-fondo:${tema.fondo || "#EDF1F5"}`,
            `--bm-texto:${tema.texto || "#101C26"}`,
            `--bm-texto-suave:${tema.textoSuave || "#5B6B7A"}`,
            `--bm-radio:${tema.radioTarjeta || "18px"}`,
            `--bm-radio-icono:${tema.radioIcono || "11px"}`,
            `--bm-sombra:${tema.sombraTarjeta || "0 1px 3px rgba(16,28,38,.07)"}`
        ].join(";");

        c.innerHTML = `
            <div class="mapa-header bombeo-encabezado" style="${varsTema}">
                <!-- Acciones del mapa (normalmente ocultas). -->
                <div class="mapa-header-top">
                    <div class="mapa-header-actions">
                        <button type="button" class="btn btn-sm btn-outline-secondary" id="mapa-usar-local" hidden><i class="fas fa-user-edit"></i> Usar mis trazados</button>
                        <button type="button" class="btn btn-sm btn-outline-secondary" id="mapa-restaurar-ejemplos" hidden><i class="fas fa-undo"></i> Restaurar ejemplos</button>
                    </div>
                </div>

                <!-- Rejilla: secciones a la izquierda, cumplimiento a la derecha.
                     ORDEN: primero LÍNEAS, después ESTACIONES (pedido del cliente).
                     El orden es puramente DOM: .bombeo-secciones es un grid de
                     una columna sin "order", así que basta el orden del HTML. -->
                <div class="bombeo-grid">
                    <div class="bombeo-secciones">
                        <section class="bombeo-seccion" data-seccion="lineas">
                            <header class="bombeo-seccion-head">
                                <h3 class="bombeo-seccion-titulo">Líneas</h3>
                                <span class="bombeo-seccion-total" data-total-lineas></span>
                            </header>
                            <div class="bombeo-cards" id="mapa-kpis-lineas" role="list">${Array.from({ length: 4 }, kpiEsqueleto).join("")}</div>
                        </section>
                        <section class="bombeo-seccion" data-seccion="estaciones">
                            <header class="bombeo-seccion-head">
                                <h3 class="bombeo-seccion-titulo">Bombas</h3>
                                <span class="bombeo-seccion-total" data-total-estaciones></span>
                            </header>
                            <div class="bombeo-cards" id="mapa-kpis-estaciones" role="list">${Array.from({ length: 4 }, kpiEsqueleto).join("")}</div>
                        </section>
                    </div>
                    <aside class="mapa-cumplimiento" id="mapa-cumplimiento"></aside>
                </div>
            </div>
            <div class="mapa-leyenda bombeo-leyenda" id="mapa-leyenda"></div>
            <div class="mapa-operacional-grid">
                <div class="mapa-container mapa-leaflet-shell">
                    <div id="leaflet-operational-map" class="leaflet-operational-map"></div>

                    <!-- Rail izquierdo: tajos y estados como botones -->
                    <div class="mapa-rail" id="mapa-rail" aria-label="Seleccion rapida de tajo y estado">
                        <div class="mapa-rail-head">Tajos</div>
                        <div class="mapa-rail-tajos" id="mapa-tajos-btns" role="group" aria-label="Tajos"></div>
                        <button type="button" class="mapa-rail-clear" id="mapa-sel-clear" hidden><i class="fas fa-times"></i> Quitar selección</button>
                        <div class="mapa-rail-head">Estado</div>
                        <div class="mapa-rail-estados" id="mapa-estados-btns" role="group" aria-label="Estado de las líneas"></div>
                    </div>

                    <!-- Selectores ocultos: mantienen la lógica de filtrado existente -->
                    <div class="mapa-filtros-ocultos" aria-hidden="true">
                        <select id="mapa-tajo-filter" tabindex="-1">
                            <option value="">Todos los tajos</option>
                            ${(CONFIG.tajos || []).map(t => `<option value="${t.id}">${t.nombre}</option>`).join("")}
                        </select>
                        <select id="mapa-estado-filter" tabindex="-1">
                            <option value="">Todos los estados</option>
                            ${Object.keys(lineStates).map(k => `<option value="${k}">${lineStates[k].label}</option>`).join("")}
                        </select>
                    </div>

                    <!-- Acciones del mapa: Capas · Reporte.
                         Los tres comparten fila, altura y separación. -->
                    <div class="mapa-acciones-fila" role="group" aria-label="Acciones del mapa">

                    <!-- Capas y flujo -->
                    <div class="mapa-flotante mapa-filtros" id="mapa-filtros">
                        <button type="button" class="mapa-chip" id="mapa-filtros-toggle" aria-expanded="false" aria-controls="mapa-filtros-panel">
                            <i class="fas fa-layer-group" aria-hidden="true"></i> <span class="mapa-chip-txt">Capas</span>
                        </button>
                        <div class="mapa-filtros-panel" id="mapa-filtros-panel" hidden>
                            <div id="mapa-layer-control" class="mapa-layer-control"></div>
                        </div>
                    </div>

                    <!-- Estructura: tajos > líneas completas > bombas -->
                    <button type="button" class="mapa-chip mapa-drawer-toggle" id="mapa-drawer-toggle" aria-expanded="false" aria-controls="mapa-drawer" aria-label="Ver estructura de áreas, tajos, líneas y bombas" title="Estructura: áreas, tajos, líneas y bombas">
                        <i class="fas fa-sitemap" aria-hidden="true"></i>
                    </button>

                    <!-- Reporte operativo de líneas de bombeo: vista previa en
                         modal, sin descargar nada hasta que el usuario lo pida. -->
                    <div class="mapa-flotante mapa-filtros mapa-reporte-flotante">
                        <button type="button" class="mapa-chip" id="mapa-reporte-toggle"
                                title="Ver reporte operativo de líneas de bombeo"
                                aria-label="Ver reporte operativo de líneas de bombeo">
                            <i class="fas fa-file-alt" aria-hidden="true"></i> <span class="mapa-chip-txt">Reporte</span>
                        </button>
                    </div>

                    </div><!-- /mapa-acciones-fila -->

                    <aside class="mapa-drawer" id="mapa-drawer" aria-hidden="true">
                        <div class="mapa-drawer-head">
                            <span><i class="fas fa-sitemap" aria-hidden="true"></i> Áreas · tajos · líneas · bombas</span>
                            <button type="button" id="mapa-drawer-close" aria-label="Cerrar"><i class="fas fa-times" aria-hidden="true"></i></button>
                        </div>
                        <div id="mapa-line-list" class="mapa-line-list"></div>
                    </aside>

                    <!-- Capas de mapa base con miniaturas -->
                    <div class="mapa-baselayers" id="mapa-baselayers" role="radiogroup" aria-label="Mapa base"></div>

                    <!-- Controles (estilo mapa de consumo) -->
                    <div class="mapa-control-stack">
                        <button type="button" class="mapa-ctrl" id="mapa-attr-toggle" aria-label="Créditos del mapa" aria-expanded="false"><i class="fas fa-info"></i></button>
                        <!-- Bitácora: historial de cambios detectados en las listas
                             (equipo, estado anterior → nuevo, origen y hora). -->
                        <button type="button" class="mapa-ctrl" id="mapa-log-toggle" aria-label="Bitácora de cambios" aria-expanded="false" aria-controls="mapa-log-panel"><i class="fas fa-history"></i></button>
                        <button type="button" class="mapa-ctrl" id="mapa-fullscreen" aria-label="Pantalla completa"><i class="fas fa-expand"></i></button>
                        <button type="button" class="mapa-ctrl" id="mapa-recenter" aria-label="Ver toda la mina"><i class="fas fa-crosshairs"></i></button>
                    </div>
                    <div class="mapa-attr-popover" id="mapa-attr-popover" hidden></div>
                    <div class="mapa-log-popover" id="mapa-log-panel" hidden></div>

                    <!-- Detalle (hoja deslizante; el mapa no cambia de tamaño) -->
                    <section class="mapa-sheet" id="mapa-sheet" aria-hidden="true" aria-label="Detalle de bomba o línea de bombeo">
                        <div class="mapa-sheet-head">
                            <span class="mapa-sheet-grip" aria-hidden="true"></span>
                            <button type="button" class="mapa-sheet-close" id="mapa-sheet-close" aria-label="Cerrar detalle"><i class="fas fa-times"></i></button>
                        </div>
                        <div class="mapa-sheet-body" id="linea-detalle"></div>
                    </section>
                </div>
            </div>
        `;

        renderMapLeyenda();

        const mapConfig = CONFIG.mapa;
        const map = L.map("leaflet-operational-map", {
            crs: L.CRS.EPSG3857,
            center: mapConfig.center,
            zoom: mapConfig.zoom,
            minZoom: mapConfig.minZoom,
            maxZoom: mapConfig.maxZoom,
            maxBounds: mapConfig.bounds,
            maxBoundsViscosity: 0.85,
            zoomControl: false,
            attributionControl: false
        });
        const bounds = L.latLngBounds(mapConfig.bounds);
        // Zoom en la pila inferior derecha, junto al resto de controles.
        L.control.zoom({ position: "bottomright", zoomInTitle: "Acercar", zoomOutTitle: "Alejar" }).addTo(map);
        L.control.scale({ imperial: false, position: "bottomleft" }).addTo(map);

        const baseLayers = {};
        let activeBaseLayer = null;
        let activeBaseKey = null;
        const shell = c.querySelector(".mapa-leaflet-shell");
        const mapNotice = document.createElement("div");
        mapNotice.className = "mapa-network-notice";
        mapNotice.hidden = true;
        shell.appendChild(mapNotice);
        const emptyNotice = document.createElement("div");
        emptyNotice.className = "mapa-empty-notice";
        emptyNotice.hidden = true;
        shell.appendChild(emptyNotice);

        // Nota: el crédito de los tiles no se pinta en el mapa (attributionControl
        // desactivado y sin `attribution` en la capa). Por licencia queda accesible
        // en el botón ⓘ -> CONFIG.mapa.atribucion.
        function addBaseLayer(key, label, url) {
            if (!mapConfig.permitirTilesExternos || !url) return;
            const layer = L.tileLayer(url, { maxZoom: 19, maxNativeZoom: 18 });
            baseLayers[key] = layer;
            layer.on("tileerror", () => {
                mapNotice.hidden = false;
                mapNotice.textContent = "No se pudo cargar el mapa base. Revisa conectividad/CSP; se conserva el mapa técnico local.";
                if (activeBaseLayer === layer) {
                    map.removeLayer(layer);
                    activeBaseLayer = null;
                }
            });
        }

        addBaseLayer("satelite", "Satélite", mapConfig.baseLayers.satelite.url);
        addBaseLayer("calles", "Mapa", mapConfig.baseLayers.calles.url);

        /* --- Miniaturas de mapa base (una sola petición de tile por capa) --- */
        function latLngToTile(lat, lng, z) {
            const n = Math.pow(2, z);
            const latRad = lat * Math.PI / 180;
            const x = Math.floor((lng + 180) / 360 * n);
            const y = Math.floor((1 - Math.log(Math.tan(latRad) + 1 / Math.cos(latRad)) / Math.PI) / 2 * n);
            return { x, y };
        }

        function tilePreviewUrl(layerConfig) {
            if (!layerConfig || !layerConfig.url || !mapConfig.permitirTilesExternos) return null;
            const z = 13;
            const tile = latLngToTile(mapConfig.center[0], mapConfig.center[1], z);
            return layerConfig.url
                .replace("{z}", z)
                .replace("{y}", tile.y)
                .replace("{x}", tile.x)
                .replace("{s}", "a");
        }

        function setBaseLayer(key) {
            if (activeBaseLayer) {
                map.removeLayer(activeBaseLayer);
                activeBaseLayer = null;
            }
            activeBaseKey = key;
            shell.classList.toggle("mapa-sin-fondo", key === "ninguno");
            if (key !== "ninguno" && baseLayers[key]) {
                activeBaseLayer = baseLayers[key].addTo(map);
                mapNotice.hidden = true;
            }
            document.querySelectorAll("[data-baselayer]").forEach(btn => {
                const on = btn.dataset.baselayer === key;
                btn.classList.toggle("active", on);
                btn.setAttribute("aria-checked", on ? "true" : "false");
                btn.tabIndex = on ? 0 : -1;
            });
        }

        const baseLayerOptions = [
            { key: "satelite", label: "Satélite", preview: tilePreviewUrl(mapConfig.baseLayers.satelite) },
            { key: "calles", label: "Mapa", preview: tilePreviewUrl(mapConfig.baseLayers.calles) }
        ];
        const baseLayersEl = document.getElementById("mapa-baselayers");
        if (baseLayersEl) {
            baseLayersEl.innerHTML = baseLayerOptions.map(opt => `
                <button type="button" class="mapa-baselayer" data-baselayer="${opt.key}" role="radio" aria-checked="false" tabindex="-1" aria-label="Mapa base: ${opt.label}">
                    <span class="mapa-baselayer-thumb ${opt.preview ? "" : "mapa-baselayer-thumb-none"}" ${opt.preview ? `style="background-image:url('${opt.preview}')"` : ""}></span>
                    <span class="mapa-baselayer-label">${opt.label}</span>
                </button>
            `).join("");
            baseLayersEl.querySelectorAll("[data-baselayer]").forEach(btn => {
                btn.addEventListener("click", () => setBaseLayer(btn.dataset.baselayer));
                btn.addEventListener("keydown", event => {
                    if (event.key !== "ArrowRight" && event.key !== "ArrowLeft") return;
                    event.preventDefault();
                    const items = [...baseLayersEl.querySelectorAll("[data-baselayer]")];
                    const index = items.indexOf(btn);
                    const next = event.key === "ArrowRight" ? (index + 1) % items.length : (index - 1 + items.length) % items.length;
                    items[next].focus();
                    setBaseLayer(items[next].dataset.baselayer);
                });
            });
        }
        setBaseLayer(mapConfig.permitirTilesExternos ? "satelite" : "ninguno");

        /* --- Popover de atribución (obligación de licencia de Esri/OSM) --- */
        const attrToggle = document.getElementById("mapa-attr-toggle");
        const attrPopover = document.getElementById("mapa-attr-popover");
        if (attrPopover) {
            const attr = mapConfig.atribucion || {};
            attrPopover.innerHTML = `<strong>Créditos del mapa</strong><p>${attr.texto || "Tiles © Esri · © OpenStreetMap contributors"}</p>`;
        }
        function closeAttrPopover() {
            if (!attrPopover) return;
            attrPopover.hidden = true;
            if (attrToggle) attrToggle.setAttribute("aria-expanded", "false");
        }
        attrToggle?.addEventListener("click", event => {
            event.stopPropagation();
            if (!attrPopover) return;
            const open = attrPopover.hidden;
            attrPopover.hidden = !open;
            attrToggle.setAttribute("aria-expanded", open ? "true" : "false");
        });
        attrPopover?.addEventListener("click", event => event.stopPropagation());
        document.addEventListener("click", () => closeAttrPopover());
        document.addEventListener("keydown", event => { if (event.key === "Escape") closeAttrPopover(); });
        map.on("mousemove", event => {
            const cursor = document.getElementById("mapa-cursor-coords");
            if (cursor) cursor.textContent = `${event.latlng.lat.toFixed(5)}, ${event.latlng.lng.toFixed(5)}`;
        });
        const cursorLabel = document.createElement("div");
        cursorLabel.id = "mapa-cursor-coords";
        cursorLabel.className = "mapa-cursor-coords";
        cursorLabel.textContent = "Lat, lng";
        shell.appendChild(cursorLabel);

        // Iconos locales de Leaflet: evita solicitudes a CDN.
        L.Icon.Default.imagePath = "../lib/leaflet/images/";

        /* Pane propio para el trazado de referencia del CAD.
           - El trazo verde (linea operativa) va en overlayPane (400).
           - El punteado crema va en lineasBasePane (420): se ve POR ENCIMA
             del verde, para que se distinga el trazado del plano (referencia)
             del tramo que realmente corre el caudal (operativo).
           - El flujo animado se dibuja en lineasFlujoPane (440), por encima
             de todo: es la capa que comunica el caudal. */
        map.createPane("lineasBasePane");
        map.getPane("lineasBasePane").style.zIndex = 420;
        map.createPane("lineasFlujoPane");
        map.getPane("lineasFlujoPane").style.zIndex = 440;

        const layers = {
            tajos: L.layerGroup().addTo(map),
            tajoDetalle: L.layerGroup().addTo(map),
            niveles: L.layerGroup(),
            /* Chinchetas de NIVEL (bancos donde estan las bombas de un tajo).
               No son estaciones: son referencias de ubicacion. */
            nivelesTajos: L.layerGroup().addTo(map),
            bancos: L.layerGroup().addTo(map),
            vias: L.layerGroup().addTo(map),
            botaderos: L.layerGroup().addTo(map),
            sumideros: L.layerGroup().addTo(map),
            estaciones: L.layerGroup().addTo(map),
            lineas: L.layerGroup().addTo(map),
            /* Booster de DEMOSTRACIÓN: capa propia y aislada.
               No forma parte de operationalMapState.stations, así que no
               entra en el clustering, ni en los filtros de estado, ni en
               los contadores y KPI operativos del mapa. */
            boosterDemo: L.layerGroup().addTo(map),
            /* Geometria de referencia del CAD (sin estado ni flujo). */
            /* El trazado de referencia del KML/CAD arranca OCULTO: la app
               pinta primero las tuberias operativas y el usuario activa la
               referencia desde el panel "Capas" si la necesita. */
            lineasBase: L.layerGroup()
        };
        const lineLayerById = {};
        const lineBaseLayerById = {};

        const tajoPoints = L.layerGroup().addTo(map);
        const tajoLayersById = {};
        const stationLayers = [];
        const stationGroups = {};
        const tajoLabels = [];

        function worstTajoState(tajoId) {
            // Usa los datos cargados (ejemplos, borrador o SharePoint), no las
            // plantillas vacías de CONFIG: si no, todos los tajos saldrían grises.
            const lines = (operationalMapState && operationalMapState.lines) || [];
            const stations = (operationalMapState && operationalMapState.stations) || [];
            const related = lines.filter(line => claveTajo(line.tajo) === claveTajo(tajoId)).map(line => line.estado)
                .concat(stations.filter(station => claveTajo(station.tajoId) === claveTajo(tajoId)).map(station => station.estado));
            return worstStateOf(related);
        }

        (CONFIG.tajos || []).forEach(tajo => {
            const center = tajoCenter(tajo);
            // Tajo sin coordenadas (p. ej. Tajo 831): queda pendiente y sin punto.
            if (!center) return;
            /* VisibleMapa = No: el tajo existe (para reportes y fichas) pero
               no se pinta en el mapa. */
            if (tajo.visibleMapa === false) return;
            const state = worstTajoState(tajo.id);
            const coordsText = `${Number(center[0]).toFixed(6)}, ${Number(center[1]).toFixed(6)}`;
            const icon = tajo.demo === true
                ? iconoTajoDemo()
                : L.divIcon({
                    className: "leaflet-tajo-icon",
                    html: `<span class="tajo-dot" style="--tajo-color:${state.color}"></span><b style="--tajo-color:${state.color}">${tajo.nombre}</b>`,
                    iconSize: [32, 32],
                    iconAnchor: [16, 16]
                });
            const marker = L.marker(center, { icon, title: tajo.nombre })
                /* Al pulsar el tajo: PRIMERO el mapa vuela al tajo (escala
                   ~100 m, definida en CONFIG.mapa.zoomEscalaMetros) para ver
                   sus estaciones y tuberias, y DESPUES se abre el PANEL
                   GENERAL en dos columnas. Asi el usuario no tiene que hacer
                   zoom a mano despues de elegir el tajo.
                   El clic vale tanto sobre el PUNTO como sobre el NOMBRE. */
                .on("click", () => {
                    ocultarHoverCard();
                    /* El clic vuela con la MISMA escala de trabajo que los
                       filtros (100 m). Una sola referencia en toda la vista. */
                    flyToTajo(tajo);
                    /* El tajo de demostración tiene su propia ficha con
                       indicadores de mantenimiento: no se abre el panel
                       normal del tajo. */
                    if (tajo.demo === true) showBoosterDemo();
                    else showTajoPanel(tajo.id);
                })
                .on("mouseover", () => setTajoHighlight(tajo.id, true))
                .on("mouseout", () => setTajoHighlight(tajo.id, false));
            /* Hover: globo con el nombre y la primera foto del tajo. */
            engancharHoverPreview(marker, {
                clave: "tajo:" + claveTajo(tajo.id),
                titulo: tajo.nombre,
                subtitulo: (tajo.zona || tajo.tipo || ""),
                fotos: () => hoverFotoTajo(tajo.id)
            });
            marker.tajoId = tajo.id;
            marker.tajoNombre = tajo.nombre;
            marker.tajoEstado = state;
            /* El marcador se registra SIEMPRE en tajoLabels (los estados se
               recalculan desde ahí), pero solo se pinta si el zoom actual
               cumple su umbral. El booster de demostración, por ejemplo,
               aparece únicamente desde 500 m de escala. */
            marker.tajoDemo = tajo.demo === true;
            marker.tajoZoomMinimo = zoomMinimoTajo(tajo);
            if (tajoVisibleEnZoom(tajo, map.getZoom())) marker.addTo(tajoPoints);
            tajoLabels.push(marker);

            // Polígono (solo si el tajo dispone de geometría oficial): relleno muy
            // tenue, sin borde, con resaltado al pasar el cursor.
            if (tajo.geometry) {
                const polygon = L.geoJSON(tajo.geometry, { style: { color: "#00AFAA", weight: 0, opacity: 0, fillColor: "#00AFAA", fillOpacity: 0.04 } });
                polygon.eachLayer(layer => {
                    /* Poligono del tajo: tampoco abre popup; lleva al panel
                       general, igual que el marcador. */
                    layer.on("click", () => showTajoPanel(tajo.id));
                    layer.on("mouseover", () => setTajoHighlight(tajo.id, true));
                    layer.on("mouseout", () => setTajoHighlight(tajo.id, false));
                });
                tajoLayersById[tajo.id] = polygon;
            }
        });

        // Datos iniciales: fuente resuelta = SharePoint (si ya cargó) >
        // preferencia guardada > borrador local con datos > ejemplos.
        // SharePoint, si está configurado, tiene prioridad (loadLineasFromSharePoint).
        const initialMode = resolveFuenteMode();
        const initialData = buildFuenteData(initialMode);
        operationalMapState = { map, layers, lineLayerById, lineBaseLayerById, worstTajoState, lines: initialData.lines, lineasBase: [], baseIdsCoincidentes: {}, offsetAplicado: 0, stations: initialData.stations, grupos: initialData.grupos || [], gruposExpandidos: new Set(), bounds, tajoPoints, tajoLayersById, stationLayers, stationGroups, tajoLabels, spiderGroup: null, spiderKey: null, lineLodActive: null, emptyNoticeEl: emptyNotice, fuenteMode: initialMode, fuenteError: null, trazadoCancelDraft: null, estadoFiltro: "", setBaseLayer, getBaseLayer: () => activeBaseKey };
        buildTajoNiveles();
        /* Booster de demostración: marcador propio, en su capa, sin tocar
           el resto de capas ni los contadores del mapa. */
        renderBoosterDemo();
        /* ---------- Memoria de la vista del mapa ----------
           Al entrar se puede:
           - "vista": recuperar la ultima vista usada (centro + zoom).
           - "3km":   abrir siempre con la escala de 3 km (barra de escala).
           Se guarda en localStorage, en el navegador del usuario: es una
           preferencia personal, no un dato operativo de SharePoint. */
        const VISTA_KEY = "energia.mapa.vista";
        function leerVistaGuardada() {
            try {
                const modo = (CONFIG.mapa && CONFIG.mapa.recordarVista) || "vista";
                if (modo !== "vista") return null;
                const raw = window.localStorage.getItem(VISTA_KEY);
                if (!raw) return null;
                const v = JSON.parse(raw);
                if (!v || !Number.isFinite(v.lat) || !Number.isFinite(v.lng) || !Number.isFinite(v.zoom)) return null;
                return v;
            } catch (error) { return null; }
        }
        function guardarVista() {
            try {
                if ((CONFIG.mapa && CONFIG.mapa.recordarVista) !== "vista") return;
                const c = map.getCenter();
                window.localStorage.setItem(VISTA_KEY, JSON.stringify({
                    lat: c.lat, lng: c.lng, zoom: map.getZoom()
                }));
            } catch (error) { /* localStorage bloqueado: no es critico */ }
        }
        // Se guarda con retardo para no escribir en cada pixel de arrastre.
        let guardarVistaTimer = null;
        map.on("moveend zoomend", () => {
            if (guardarVistaTimer) window.clearTimeout(guardarVistaTimer);
            guardarVistaTimer = window.setTimeout(guardarVista, 600);
        });

        // El panel arranca oculto (display:none) -> el contenedor mide 0 y fitBounds
        // calcularía mal el encuadre. Se encuadra solo cuando hay tamaño real.
        let initialFitDone = false;

        /* Vista por defecto del mapa = vista OPERATIVA.
           Centro: CONFIG.mapa.center, la coordenada fijada por el usuario
           (11.10076, -72.61238). Zoom: CONFIG.mapa.zoomInicial (13), que deja
           la barra de escala en ~1 km. Es la misma vista que devuelve el botón
           de ubicación (⌖), para que "volver" siempre lleve al mismo sitio. */
        function vistaTajos() {
            const zoomInicial = (CONFIG.mapa && CONFIG.mapa.zoomInicial) || 13;
            const zoom = Math.max(mapConfig.minZoom, Math.min(mapConfig.maxZoom, zoomInicial));
            const centro = (mapConfig.center && mapConfig.center.length === 2)
                ? L.latLng(mapConfig.center[0], mapConfig.center[1])
                : L.latLng(11.10076, -72.61238);
            map.setView(centro, zoom);
            return { center: centro, zoom };
        }

        function fitTajosOnce() {
            if (initialFitDone) return;
            const size = map.getSize();
            if (!size || size.x < 60 || size.y < 60) return;
            initialFitDone = true;

            /* 1) El usuario pidió recordar su última vista: se respeta. */
            const modo = (CONFIG.mapa && CONFIG.mapa.recordarVista) || "fit";
            const guardada = modo === "vista" ? leerVistaGuardada() : null;
            if (guardada) {
                map.setView([guardada.lat, guardada.lng],
                    Math.max(mapConfig.minZoom, Math.min(mapConfig.maxZoom, guardada.zoom)));
                return;
            }
            /* 2) Vista por defecto: coordenada operativa, escala ~1 km. */
            vistaTajos();
        }
        operationalMapState.fitTajosOnce = fitTajosOnce;
        operationalMapState.vistaTajos = vistaTajos;
        operationalMapState.guardarVista = guardarVista;
        operationalMapState.leerVistaGuardada = leerVistaGuardada;
        /* El botón de recentrar (⌖) devuelve la vista POR DEFECTO: centrada en
           los tajos con escala ~1 km. Es lo que el operador espera al pulsar
           "volver a la vista inicial". */
        function fitAllMina() {
            vistaTajos();
            guardarVista();
        }
        /* «Ver toda la mina» del encabezado se retiró; el botón de recentrar
           del mapa (.mapa-recenter) hace la vista por defecto desde los controles. */
        document.getElementById("mapa-recenter")?.addEventListener("click", fitAllMina);
        document.getElementById("mapa-usar-local")?.addEventListener("click", () => setFuenteMode("local"));
        document.getElementById("mapa-restaurar-ejemplos")?.addEventListener("click", () => setFuenteMode("ejemplos"));
        updateSourceControls();

        /* --- Capas (chip) --- */
        const filtrosPanel = document.getElementById("mapa-filtros-panel");
        const filtrosToggle = document.getElementById("mapa-filtros-toggle");
        function setFiltrosOpen(open) {
            if (!filtrosPanel || !filtrosToggle) return;
            filtrosPanel.hidden = !open;
            filtrosToggle.setAttribute("aria-expanded", open ? "true" : "false");
            filtrosToggle.classList.toggle("is-open", open);
        }
        filtrosToggle?.addEventListener("click", event => {
            event.stopPropagation();
            setFiltrosOpen(filtrosPanel.hidden);
        });
        filtrosPanel?.addEventListener("click", event => event.stopPropagation());
        document.addEventListener("click", () => setFiltrosOpen(false));
        document.addEventListener("keydown", event => { if (event.key === "Escape") setFiltrosOpen(false); });

        /* --- Rail izquierdo: tajos y estados como botones ---
           Los botones escriben en los <select> ocultos y disparan "change", así
           la lógica de filtrado ya existente sigue siendo la única fuente. */
        const tajoSelect = document.getElementById("mapa-tajo-filter");
        const estadoSelect = document.getElementById("mapa-estado-filter");
        const tajosBtns = document.getElementById("mapa-tajos-btns");
        const estadosBtns = document.getElementById("mapa-estados-btns");
        const selClear = document.getElementById("mapa-sel-clear");

        function applyFilter(selectEl) {
            if (!selectEl) return;
            selectEl.dispatchEvent(new Event("change"));
            syncRailState();
        }

        function syncRailState() {
            const tajo = tajoSelect ? tajoSelect.value : "";
            const estado = estadoSelect ? estadoSelect.value : "";
            if (tajosBtns) {
                tajosBtns.querySelectorAll("[data-tajo]").forEach(btn => {
                    const on = btn.dataset.tajo === tajo;
                    btn.classList.toggle("is-selected", on);
                    // Sin atenuar el resto: el tajo elegido solo resalta y hace
                    // zoom; no filtra ni apaga lo demas en el mapa.
                    btn.classList.remove("is-dim");
                    btn.setAttribute("aria-pressed", on ? "true" : "false");
                });
            }
            if (estadosBtns) {
                estadosBtns.querySelectorAll("[data-estado]").forEach(btn => {
                    const on = btn.dataset.estado === estado;
                    btn.setAttribute("aria-pressed", on ? "true" : "false");
                    btn.classList.toggle("is-selected", on);
                    /* SIN contador en el botón. Se retiró el numero de cada
                       estado: el rail debe leerse como una lista de opciones y
                       el conteo se consulta en las tarjetas KPI del
                       encabezado. Un número junto al nombre se leía como
                       parte de la etiqueta («Operativo 20»). */
                });
            }
            /* El boton "Quitar selección" aparece con CUALQUIER filtro activo
               (tajo o estado), no solo con el de tajo. */
            if (selClear) selClear.hidden = !tajo && !estado;
        }

        if (tajosBtns) {
            /* Tajos en orden ALFABETICO (A-Z) por nombre, sin importar el
               orden en que lleguen de CONFIG o de la lista BomTajos.
               Solo los que tienen VisibleFiltros = Si: el rail es un FILTRO,
               así que respeta la misma regla que el selector. */
            const tajosOrdenados = getTajosParaFiltro().slice().sort((a, b) =>
                String(a.nombre || a.id || "").localeCompare(String(b.nombre || b.id || ""), "es", { sensitivity: "base" })
            );
            tajosBtns.innerHTML = tajosOrdenados.map(t => {
                const center = tajoCenter(t);
                /* El color del punto evalua lineas Y estaciones del tajo.
                   Si el tajo no tiene nada registrado, worstStateOf devuelve
                   DOWN (rojo), no gris: nunca queda neutro. */
                const dot = worstStateOf((operationalMapState.lines || []).filter(l => claveTajo(l.tajo) === claveTajo(t.id)).map(l => l.estado)
                    .concat((operationalMapState.stations || []).filter(s => claveTajo(s.tajoId) === claveTajo(t.id)).map(s => s.estado)));
                const pending = !center;
                return `<button type="button" class="mapa-rail-btn ${pending ? "is-pending" : ""}" data-tajo="${t.id}"
                    aria-pressed="false" ${pending ? "disabled title=\"[POR DEFINIR] Sin coordenadas\"" : ""}>
                    <span class="line-state-dot" style="background:${dot.color}"></span>
                    <span class="mapa-rail-btn-label">${t.nombre}</span>
                </button>`;
            }).join("");
            tajosBtns.querySelectorAll("[data-tajo]").forEach(btn => {
                btn.addEventListener("click", () => {
                    const already = tajoSelect && tajoSelect.value === btn.dataset.tajo;
                    if (tajoSelect) tajoSelect.value = already ? "" : btn.dataset.tajo;
                    // bindMapFilters ya encuadra el tajo al cambiar el select.
                    // NO abre el panel del tajo: el filtro solo lleva a la
                    // ubicacion. La informacion se abre desde el punto del
                    // mapa o desde su etiqueta.
                    applyFilter(tajoSelect);
                });
            });
        }

        const etiquetaEpRail = (CONFIG.estadosEtiquetas && CONFIG.estadosEtiquetas.enProceso) || "En proceso";
        /* Los botones de estado muestran SOLO el nombre. Sin conteo: el número
           junto a «Operativo» se leía como parte de la etiqueta y duplicaba
           las tarjetas KPI del encabezado. El filtrado no cambia. */
        const estadoOpciones = [
            { key: "", label: "Todos", color: "#6c757d" },
            { key: "disponible", label: "Operativo", color: CONFIG.estadosLinea.disponible.color },
            { key: "standby", label: "Standby", color: CONFIG.estadosLinea.standby.color },
            { key: "down", label: "Down", color: CONFIG.estadosLinea.down.color },
            { key: "en proceso", label: etiquetaEpRail, color: CONFIG.colorEnProceso || "#6c757d" }
        ];
        if (estadosBtns) {
            estadosBtns.innerHTML = estadoOpciones.map(o => `
                <button type="button" class="mapa-rail-btn" data-estado="${o.key}" aria-pressed="false">
                    <span class="line-state-dot" style="background:${o.color}"></span>
                    <span class="mapa-rail-btn-label">${o.label}</span>
                </button>`).join("");
            estadosBtns.querySelectorAll("[data-estado]").forEach(btn => {
                btn.addEventListener("click", () => {
                    if (!estadoSelect) return;
                    /* Volver a pulsar el estado ya activo lo QUITA: el rail
                       funciona como interruptor, igual que el de tajos. */
                    const already = estadoSelect.value === btn.dataset.estado;
                    estadoSelect.value = already ? "" : btn.dataset.estado;
                    applyFilter(estadoSelect);
                });
            });
        }

        selClear?.addEventListener("click", () => {
            if (tajoSelect) tajoSelect.value = "";
            if (estadoSelect) estadoSelect.value = "";
            applyFilter(tajoSelect);
            applyFilter(estadoSelect);
            fitAllMina();
        });
        syncRailState();
        operationalMapState.syncRail = syncRailState;

        /* --- Drawer del árbol --- */
        const drawer = document.getElementById("mapa-drawer");
        const drawerToggle = document.getElementById("mapa-drawer-toggle");
        function setDrawerOpen(open) {
            if (!drawer || !drawerToggle) return;
            drawer.classList.toggle("is-open", open);
            drawer.setAttribute("aria-hidden", open ? "false" : "true");
            drawerToggle.setAttribute("aria-expanded", open ? "true" : "false");
            /* Al abrir se REPINTA el árbol: las estaciones llegan de SharePoint
               después del primer render, y sin este refresco las líneas podían
               quedar con «0 bombas» hasta la siguiente carga. */
            if (open) renderMapTree();
        }
        drawerToggle?.addEventListener("click", event => {
            event.stopPropagation();
            setDrawerOpen(!drawer.classList.contains("is-open"));
        });
        document.getElementById("mapa-drawer-close")?.addEventListener("click", () => setDrawerOpen(false));
        drawer?.addEventListener("click", event => event.stopPropagation());
        operationalMapState.setDrawerOpen = setDrawerOpen;

        /* --- Hoja de detalle (bottom sheet) --- */
        document.getElementById("mapa-sheet-close")?.addEventListener("click", () => closeDetalleSheet());

        document.getElementById("mapa-fullscreen")?.addEventListener("click", () => {
            const target = shell;
            if (!document.fullscreenElement) target.requestFullscreen?.(); else document.exitFullscreen?.();
            window.setTimeout(() => map.invalidateSize(), 300);
        });
        if (!fullscreenChangeBound) {
            fullscreenChangeBound = true;
            /* Al entrar o salir de pantalla completa el globo de vista previa
               vive en el arbol equivocado: en fullscreen el navegador SOLO
               pinta el subarbol del elemento en fullscreen, asi que un nodo
               colgado de <body> desaparece. Se cierra el globo y se REUBICA
               en el contenedor que toca, para que el siguiente hover vuelva
               a funcionar. Se escuchan los tres prefijos porque no todos los
               navegadores disparan el estandar. */
            const alCambiarFullscreen = () => {
                ocultarHoverCard();
                if (HOVER.el) {
                    const destino = contenedorHover();
                    if (HOVER.el.parentNode !== destino) destino.appendChild(HOVER.el);
                }
                if (operationalMapState && operationalMapState.map) {
                    window.setTimeout(() => operationalMapState.map.invalidateSize(), 300);
                }
            };
            document.addEventListener("fullscreenchange", alCambiarFullscreen);
            document.addEventListener("webkitfullscreenchange", alCambiarFullscreen);
            document.addEventListener("msfullscreenchange", alCambiarFullscreen);
        }

        // Altura del mapa = viewport menos la altura real del header (sin hardcodear).
        function computeHeaderHeight() {
            const headerTop = document.querySelector(".header-top");
            if (!headerTop) return 0;
            const navBar = headerTop.querySelector(".nav-bar");
            const topbar = headerTop.querySelector(".topbar");
            const scrolled = headerTop.classList.contains("scrolled");
            const navHeight = navBar ? navBar.getBoundingClientRect().height : 0;
            const topHeight = (topbar && !scrolled && window.getComputedStyle(topbar).display !== "none")
                ? topbar.getBoundingClientRect().height : 0;
            return Math.round(navHeight + topHeight);
        }
        let lastHeaderHeight = -1;
        function syncMapHeight() {
            /* Altura real de lo que hay FUERA del mapa (cabecera del sitio +
               pestañas). Se mide, no se estima: si cambia el zoom del
               navegador o el ancho, el mapa sigue encajando. */
            const headerHeight = computeHeaderHeight();
            document.documentElement.style.setProperty("--map-header-h", headerHeight + "px");
            shell.style.setProperty("--map-header-h", headerHeight + "px");

            /* Alto del contenido propio del mapa: SOLO el encabezado de
               tarjetas y la leyenda. Se mide con getBoundingClientRect, que
               YA incluye padding y borde; sumar los márgenes por separado
               inflaba el valor y dejaba el mapa más corto de lo necesario.
               El +34 es el aire fijo de la sección (borde inferior, radios). */
            const headerBlock = c.querySelector(".mapa-header");
            const leyenda = c.querySelector(".mapa-leyenda");
            let chromeHeight = 34;
            if (headerBlock) chromeHeight += headerBlock.getBoundingClientRect().height;
            if (leyenda) chromeHeight += leyenda.getBoundingClientRect().height;
            chromeHeight = Math.round(chromeHeight);

            document.documentElement.style.setProperty("--mapa-chrome-h", chromeHeight + "px");
            shell.style.setProperty("--mapa-chrome-h", chromeHeight + "px");

            if (headerHeight !== lastHeaderHeight) {
                lastHeaderHeight = headerHeight;
                map.invalidateSize();
            }
            fitTajosOnce();
        }

        /* Se expone para que renderMapKpis pueda pedir un recálculo cuando el
           encabezado cambia de alto al pintar las tarjetas. Sin esto, el mapa
           se queda con el alto medido cuando el bloque estaba vacío. */
        window.__recalcularAltoMapa = syncMapHeight;
        syncMapHeight();
        let heightTick = false;
        const onViewportChange = () => {
            if (heightTick) return;
            heightTick = true;
            window.requestAnimationFrame(() => { syncMapHeight(); heightTick = false; });
        };
        window.addEventListener("resize", onViewportChange);
        window.addEventListener("scroll", onViewportChange, { passive: true });
        // Al redimensionar, recalcula el LOD (clustering/etiquetas dependen del tamaño).
        window.addEventListener("resize", () => window.setTimeout(updateOperationalLOD, 250));

        map.on("zoomend moveend", updateOperationalLOD);
        // Des-spiderfy al hacer clic en el mapa (restaura el grupo) o al cambiar de zoom.
        map.on("click", () => {
            if (operationalMapState && operationalMapState.spiderGroup) updateStationLOD(map.getZoom());
        });
        map.on("zoomstart", () => desSpiderfy());
        /* El globo de vista previa esta anclado a un pixel del marcador: si el
           mapa se mueve o cambia el zoom quedaria descolocado. Se cierra. */
        map.on("zoomstart", ocultarHoverCard);
        map.on("movestart", ocultarHoverCard);
        renderNivelesTajos();
        renderLineasOnMap();
        renderMapLayerControls();
        bindMapFilters();
        loadLineasFromSharePoint();
        loadGeometriaBase();

        // Gancho de depuración (solo con ?debug=1): pruebas automatizadas.
        if (new URLSearchParams(window.location.search).get("debug") === "1") {
            window.__mapa = {
                map,
                tajos: CONFIG.tajos,
                get lineas() { return operationalMapState.lines; },
                get estaciones() { return operationalMapState.stations; },
                get fuente() { return operationalMapState.fuenteMode; },
                get grupos() { return operationalMapState.grupos; },
                get gruposExpandidos() { return [...operationalMapState.gruposExpandidos]; },
                getZoom: () => map.getZoom(),
                refresh: renderLineasOnMap,
                /* Inspección del conteo: pistas dibujadas vs líneas reales. */
                get pistasRed() { return getPistasDeRed(); },
                get lineasLogicas() { return getLineasLogicas(); },
                resumenRed: resumenLineasLogicas,
                setFuente: (mode, options) => setFuenteMode(mode, options)
            };
        }

        initTrazadoModo();
    }

    /* Empalmes: estaciones cuyo punto coincide (≤2 m) con el inicio o el fin
       de varias líneas. La topología de ejemplo es demostrativa; no implica
       caudal, capacidad ni continuidad operacional. */
    function linesAtStation(station) {
        if (!station || !Number.isFinite(station.lat)) return [];
        return (operationalMapState.lines || []).filter(line => {
            if (!line.geometria || line.geometria.type !== "LineString") return false;
            const coords = line.geometria.coordinates;
            const first = coords[0], last = coords[coords.length - 1];
            return haversineM(station.lat, station.lng, first[1], first[0]) <= 2
                || haversineM(station.lat, station.lng, last[1], last[0]) <= 2;
        });
    }

    /* Estaciones propias de una línea: una estación pertenece a UNA sola línea
       (lineaId); los empalmes comparten coordenada pero no pertenencia. */
    function stationsOfLine(line) {
        /* Se usa la misma resolución que el árbol: un equipo puede impulsar la
           línea por referencia del RECORRIDO sin tener ese LineaId (EWP L4
           reutiliza 5000284/5000283; L5 y L6 comparten la 231). */
        return estacionesDeLinea(line, operationalMapState.stations || []);
    }

    function stationAtEndpoint(coords) {
        if (!coords || !operationalMapState) return null;
        return (operationalMapState.stations || []).find(s =>
            Number.isFinite(s.lat) && haversineM(s.lat, s.lng, coords[1], coords[0]) <= 2
        ) || null;
    }

    /* ---------- Hoja de detalle (bottom sheet) ----------
       Vive dentro del contenedor del mapa como overlay: al abrirse/cerrarse no
       cambia el tamaño del mapa, así que no hay que reencuadrar ni invalidar. */
    function openDetalleSheet(alta) {
        const sheet = document.getElementById("mapa-sheet");
        const shell = document.querySelector(".mapa-leaflet-shell");
        if (shell) shell.classList.add("mapa-detalle-abierto");
        if (!sheet) return;
        /* La altura ALTA es exclusiva del panel de línea de bombeo: el
           recorrido, la tabla de tramos y las estaciones no caben en la
           altura por defecto. Cualquier otra ficha la retira al abrirse. */
        sheet.classList.toggle("mapa-sheet-alta", !!alta);
        sheet.classList.add("is-open");
        sheet.setAttribute("aria-hidden", "false");
    }

    function closeDetalleSheet() {
        const sheet = document.getElementById("mapa-sheet");
        const detail = document.getElementById("linea-detalle");
        const shell = document.querySelector(".mapa-leaflet-shell");
        if (shell) shell.classList.remove("mapa-detalle-abierto");
        /* Los carruseles de la ficha siguen con su temporizador aunque el
           nodo desaparezca: hay que pararlos antes de vaciar el contenido. */
        detenerCarruseles(detail || document);
        destruirCurvas();
        /* El histórico de la bomba tiene sus propias instancias: si no se
           liberan aquí, cerrar la ficha deja el listener de resize vivo. */
        destruirHistoricos();
        /* Lo mismo con los medidores del booster de demostración. */
        destruirBoosterGraficas();
        if (detail) detail.innerHTML = "";
        if (!sheet) return;
        sheet.classList.remove("is-open");
        sheet.setAttribute("aria-hidden", "true");
    }

    /* ---------- KPIs «cómo estamos bombeando» ----------
       Dos secciones con cuatro tarjetas cada una, en este orden:
       Operativas · Standby · Down · En proceso.
       ORDEN EN PANTALLA: primero LÍNEAS, después ESTACIONES.

       CONTEO DE LÍNEAS: se cuentan las LÍNEAS FÍSICAS REALES, no las pistas
       sueltas. Una "pista" es el tramo que cubre UNA bomba; una "línea" es la
       tubería completa, que puede tener varias bombas en serie.
         - Universo: solo las pistas de CONFIG.geometria.corredores (las filas
           históricas de BomLineas NO cuentan: son geometría de referencia).
         - Agrupación: si el corredor declara `grupos`, cada grupo es una línea
           (Tabaco: 9 pistas -> 3 líneas). Si no, 1 pista = 1 línea.
         - Estado de una línea = PEOR estado de sus pistas: si una de sus
           bombas cae, la línea entera cuenta como afectada.
       El mapa sigue dibujando una pista por bomba: contar 3 y dibujar 9 es
       intencional, así al fallar una bomba solo se pinta rojo su tramo.

       Los totales salen SIEMPRE de los datos: la suma de las cuatro tarjetas
       de cada sección da el total. */

    /* Iconos de línea fina (SVG inline, sin librerías de iconos). */
    const ICONOS_ESTADO = {
        operativo: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
            stroke-linecap="round" stroke-linejoin="round"><path d="M4 12.5l5 5L20 6.5"/></svg>`,
        standby: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
            stroke-linecap="round" stroke-linejoin="round"><path d="M9 5v14M15 5v14"/></svg>`,
        down: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
            stroke-linecap="round" stroke-linejoin="round"><path d="M12 4.5L21 20H3z"/><path d="M12 10v4"/><path d="M12 17.2v.1"/></svg>`,
        enProceso: `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"
            stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/></svg>`
    };

    /* Tarjeta esqueleto: mismo tamaño que una real, sin valores en 0.
       Se muestra mientras los datos no han llegado. */
    function kpiEsqueleto() {
        return `<article class="bombeo-kpi is-esqueleto" role="listitem" aria-hidden="true">
            <div class="bombeo-kpi-top">
                <span class="bombeo-kpi-icono"></span>
                <span class="bombeo-kpi-nombre esq-barra" style="width:64px"></span>
                <span class="bombeo-kpi-chip esq-chip"></span>
            </div>
            <div class="bombeo-kpi-num esq-num"></div>
            <span class="bombeo-kpi-barra"><span class="bombeo-kpi-barra-fill" style="width:0"></span></span>
        </article>`;
    }

    /* Una tarjeta KPI. `clave` es la clave canónica del estado. */
    function kpiTarjeta(clave, etiqueta, valor, total) {
        const paleta = (CONFIG.temaEstados || {});
        const p = paleta[clave === "en proceso" ? "enProceso" : clave] || paleta.enProceso;
        const pct = total ? Math.round((valor / total) * 100) : 0;
        const esDown = clave === "down";
        const esCero = valor === 0;
        const icono = ICONOS_ESTADO[clave === "en proceso" ? "enProceso" : clave] || ICONOS_ESTADO.enProceso;

        /* Lector de pantalla: "Bombas operativas: 13 de 21".
           El aria-label va en la tarjeta; el contenido visual queda oculto
           para no duplicar la lectura. */
        return `<article class="bombeo-kpi${esDown ? " is-down" : ""}${esCero ? " is-cero" : ""}"
            role="listitem"
            aria-label="${etiqueta}: ${valor} de ${total}"
            style="--kpi-texto:${p.texto};--kpi-tinte:${p.tinte};--kpi-relleno:${p.relleno}">
            <div class="bombeo-kpi-top">
                <span class="bombeo-kpi-icono" aria-hidden="true">${icono}</span>
                <span class="bombeo-kpi-nombre">${etiqueta}</span>
                <span class="bombeo-kpi-chip">${pct}%</span>
            </div>
            <div class="bombeo-kpi-num"><b>${valor}</b><span> / ${total}</span></div>
            <span class="bombeo-kpi-barra" aria-hidden="true">
                <span class="bombeo-kpi-barra-fill" style="width:${pct}%"></span>
            </span>
        </article>`;
    }

    function renderMapKpis() {
        const contEst = document.getElementById("mapa-kpis-estaciones");
        const contLin = document.getElementById("mapa-kpis-lineas");
        if (!contEst || !contLin) return;

        const etiquetaEp = (CONFIG.estadosEtiquetas && CONFIG.estadosEtiquetas.enProceso) || "En proceso";

        /* --- 1. Datos todavía no disponibles: esqueletos, nunca ceros --- */
        if (!operationalMapState) {
            contEst.innerHTML = Array.from({ length: 4 }, kpiEsqueleto).join("");
            contLin.innerHTML = Array.from({ length: 4 }, kpiEsqueleto).join("");
            const t1 = document.querySelector("[data-total-estaciones]");
            const t2 = document.querySelector("[data-total-lineas]");
            if (t1) t1.textContent = "";
            if (t2) t2.textContent = "";
            return;
        }

        /* Las estaciones se cuentan sobre lo que se muestra (siempre todas).
           Las líneas, sobre las LÍNEAS FÍSICAS REALES: los grupos de pistas
           declarados en CONFIG.geometria.corredores[].grupos. En Tabaco son
           9 pistas pero solo 3 tuberías (3 bombas en serie por línea), así
           que el contador dice 3, no 9. El mapa sigue dibujando las 9.

           FILTRO Indicador: solo cuentan las bombas con la casilla marcada
           y, por tanto, solo las líneas que tienen al menos una de esas
           bombas. Las que están en proyecto se ven en el mapa pero no
           ensucian el indicador de disponibilidad. */
        const stations = getEstacionesIndicador();
        const idsIndicador = getIdsPistasIndicador();
        const allLines = getLineasLogicas().filter(L =>
            L.pistas.some(p => idsIndicador.has(p.id)));
        const allStations = getEstacionesIndicador();

        /* Conteo por estado CANÓNICO: se normaliza cada fila para que los
           alias heredados (alerta, fuera-servicio, mantenimiento...) cuenten
           en su estado real y la suma de las 4 tarjetas dé el total. */
        const contar = (items, canonico) => (items || [])
            .filter(x => normalizarEstado(x && x.estado) === canonico).length;

        const totalEst = allStations.length;
        const totalLin = allLines.length;

        /* Si no hay datos cargados se muestran esqueletos, no 0. */
        if (!totalEst && !totalLin) {
            contEst.innerHTML = Array.from({ length: 4 }, kpiEsqueleto).join("");
            contLin.innerHTML = Array.from({ length: 4 }, kpiEsqueleto).join("");
            return;
        }

        const orden = [
            { clave: "operativo", etiqueta: "Operativas" },
            { clave: "standby", etiqueta: "Standby" },
            { clave: "down", etiqueta: "Down" },
            { clave: "en proceso", etiqueta: etiquetaEp }
        ];

        contEst.innerHTML = orden.map(o =>
            kpiTarjeta(o.clave, o.etiqueta, contar(stations, o.clave), totalEst)).join("");
        contLin.innerHTML = orden.map(o =>
            kpiTarjeta(o.clave, o.etiqueta, contar(allLines, o.clave), totalLin)).join("");

        /* "N en total" de cada encabezado de sección. */
        const tEst = document.querySelector("[data-total-estaciones]");
        const tLin = document.querySelector("[data-total-lineas]");
        if (tEst) tEst.textContent = `${totalEst} en total`;
        if (tLin) tLin.textContent = `${totalLin} en total`;

        renderCumplimientoDewatering();

        /* El encabezado acaba de CAMBIAR DE ALTO (se pintaron las tarjetas).
           Hay que volver a medirlo y recalcular --mapa-chrome-h, o el mapa
           conserva el alto de cuando el bloque estaba vacío y queda cortado
           (o deja un hueco). Se hace en el siguiente frame para que el
           navegador ya tenga el layout aplicado. */
        if (typeof window.__recalcularAltoMapa === "function") {
            window.requestAnimationFrame(() => {
                window.requestAnimationFrame(window.__recalcularAltoMapa);
            });
        }
    }

    /* ---------- Bombas Dewatering ----------
       Medidor semicircular de 180°. Mide las bombas INSTALADAS frente a las
       que cuentan para el indicador.

       REGLA DE NEGOCIO (definida por el cliente):
         La META es el universo real de bombas que cuentan para el
         indicador (casilla `Indicador` marcada en BomEstaciones).
         De ese universo, las que están "en proceso" todavía no están
         instaladas:

           META       = bombas con Indicador                  (21)
           PENDIENTES = de esas, las "en proceso"              (7)
           INSTALADAS = META − PENDIENTES                      (14)
           %          = INSTALADAS / META                      (67 %)

       Así el medidor mide el avance real de la instalación, no una meta
       estimada. `CONFIG.dewatering.metaEstaciones` queda solo como respaldo
       mientras no han llegado los datos de SharePoint.

       Todo el SVG se calcula a mano (sin librerías, por CSP). Los colores
       salen de CONFIG: nada fijo dentro del SVG ni en el HTML. */
    function renderCumplimientoDewatering() {
        const el = document.getElementById("mapa-cumplimiento");
        if (!el) return;

        const cfg = CONFIG.dewatering || {};
        const tema = CONFIG.tema || {};
        const titulo = cfg.titulo || "Bombas Dewatering";

        /* Colores sobre fondo BLANCO (mismo fondo que las tarjetas de
           Estaciones y Líneas). Ya no hay tarjeta oscura, así que el texto
           pasa a oscuro y el arco al teal corporativo. */
        const acento = tema.acento || "#00AFAA";
        const pista = tema.pistaMedidor || "#E2E8F0";
        const linea = tema.lineaTenue || "#E2E8F0";

        /* CÁLCULO DEL MEDIDOR

           La META ya no es una cifra fija de CONFIG: es el universo real de
           bombas que cuentan para el indicador (casilla `Indicador` marcada).
           Las bombas "en proceso" están dentro de ese universo pero TODAVÍA
           no están instaladas, así que:

             META       = total de bombas con Indicador      (21)
             PENDIENTES = de esas, las que están "en proceso"  (7)
             INSTALADAS = META − PENDIENTES                    (14)
             %          = INSTALADAS / META                    (67 %)

           Antes la meta venía de CONFIG.dewatering.metaEstaciones (28), una
           estimación que ya no refleja la realidad: daba 75 % con 21 de 28.
           Si CONFIG.dewatering.metaEstaciones tiene valor se usa como TOPE
           mínimo para no romper configuraciones antiguas, pero el número real
           manda. */
        const bombasIndicador = operationalMapState ? getEstacionesIndicador() : [];
        const pendientes = bombasIndicador
            .filter(e => normalizarEstado(e && e.estado) === "en proceso").length;
        const metaReal = bombasIndicador.length;
        const instaladas = Math.max(0, metaReal - pendientes);

        /* La meta de CONFIG solo se usa si NO hay datos cargados todavía
           (para no mostrar 0/0 mientras llega la respuesta de SharePoint). */
        const meta = metaReal || Number(cfg.metaEstaciones) || 0;

        /* ---------- ¿QUÉ MIDE EL ARCO? ----------
           El arco y el número central muestran el CUMPLIMIENTO reportado
           (`CONFIG.dewatering.cumplimiento`), que es un dato fijado por el
           usuario y NO se deriva de instaladas/meta.

           Son dos conceptos distintos y por eso se muestran por separado:
             · el PIE de la tarjeta (Instaladas / Meta / Pendientes) describe
               el avance físico de la instalación — hoy 14 de 21 = 67 %;
             · el ARCO mide el cumplimiento — hoy 79 %.
           No se altera ninguna cantidad para que el 67 % "cuadre" con el 79 %:
           forzar eso falsearía el dato.

           Si `cumplimiento` es `null` (sin valor reportado), el medidor vuelve
           al cálculo anterior: instaladas/meta. */
        const cumplimientoReportado = Number(cfg.cumplimiento);
        const hayCumplimiento = Number.isFinite(cumplimientoReportado);
        const etiquetaCump = cfg.etiquetaCumplimiento || "Cumplimiento";

        const ariaBase = "Bombas Dewatering";
        /* Cabecera: solo el título, en UNA sola línea. Antes iba partido en
           dos <span> y el texto se veía como "CumplimientoDewatering" sin
           espacio entre las palabras. */
        const cabecera = `<div class="bm-dw-cab">
            <h3 class="bm-dw-titulo">${titulo}</h3>
        </div>`;

        /* --- Caso meta 0 / inexistente: "—" y sin romper la tarjeta --- */
        if (!meta) {
            el.innerHTML = `<div class="bm-dw" role="img"
                aria-label="${ariaBase}: sin meta definida">
                ${cabecera}
                <div class="bm-dw-medidor">
                    <svg viewBox="0 0 220 122" preserveAspectRatio="xMidYMid meet" aria-hidden="true">
                        <path d="M20 108 A90 90 0 0 1 200 108" fill="none"
                              stroke="${pista}" stroke-width="15" stroke-linecap="round"/>
                    </svg>
                    <span class="bm-dw-pct">—</span>
                </div>
                <div class="bm-dw-pie">
                    <div class="bm-dw-col"><span>Instaladas</span><b>${instaladas}</b></div>
                    <div class="bm-dw-col"><span>Meta</span><b>—</b></div>
                    <div class="bm-dw-col"><span>Pendientes</span><b>—</b></div>
                </div>
            </div>`;
            return;
        }

        const bruto = (instaladas / meta) * 100;
        const pctInstalacion = Math.max(0, Math.min(100, Math.round(bruto)));
        /* El ARCO y el NÚMERO CENTRAL muestran el CUMPLIMIENTO reportado, no
           la instalación. `pctInstalacion` queda solo como referencia para el
           `title` del pie, donde se aclara la diferencia entre ambos datos. */
        const pct = hayCumplimiento
            ? Math.max(0, Math.min(100, Math.round(cumplimientoReportado)))
            : pctInstalacion;
        /* "Pendientes" son las bombas en proceso, NO la resta de la meta. */
        const faltan = pendientes;

        /* --- Geometría exacta del medidor ---
           viewBox 0 0 220 122 · arco base "M20 108 A90 90 0 0 1 200 108".
           Centro (110,108), radio 90, de 180° a 0° pasando por arriba.
           Longitud del semicírculo = π·90 = 282.743... */
        const cx = 110, cy = 108, radio = 90;
        const LONGITUD_ARCO = Math.PI * radio;      // 282.74
        const fraccion = pct / 100;
        const dash = fraccion * LONGITUD_ARCO;

        /* Punto indicador: ángulo = π·(1 − fracción) */
        const ang = Math.PI * (1 - fraccion);
        const px = cx + radio * Math.cos(ang);
        const py = cy - radio * Math.sin(ang);

        el.innerHTML = `<div class="bm-dw" role="img"
            aria-label="${ariaBase}: ${pct}% de ${etiquetaCump.toLowerCase()}">
            ${cabecera}

            <div class="bm-dw-medidor" title="${etiquetaCump}: ${pct}%">
                <svg viewBox="0 0 220 122" preserveAspectRatio="xMidYMid meet" aria-hidden="true">
                    <!-- Arco base: gris claro tenue -->
                    <path d="M20 108 A90 90 0 0 1 200 108" fill="none"
                          stroke="${pista}" stroke-width="15" stroke-linecap="round"/>
                    <!-- Arco de avance: teal corporativo, se revela con stroke-dasharray -->
                    <path class="bm-dw-arco" d="M20 108 A90 90 0 0 1 200 108" fill="none"
                          stroke="${acento}" stroke-width="15" stroke-linecap="round"
                          stroke-dasharray="${dash.toFixed(2)} ${LONGITUD_ARCO.toFixed(2)}"
                          data-dash="${dash.toFixed(2)}" data-len="${LONGITUD_ARCO.toFixed(2)}"/>
                    <!-- Punto indicador en el extremo del avance -->
                    <circle class="bm-dw-punto" cx="${px.toFixed(2)}" cy="${py.toFixed(2)}" r="7"
                            fill="#ffffff" stroke="${acento}" stroke-width="3"/>
                    <!-- Porcentaje central -->
                    <text class="bm-dw-pct-svg" x="110" y="100" text-anchor="middle">0%</text>
                </svg>
                <span class="bm-dw-etiqueta">${etiquetaCump}</span>
            </div>

            <div class="bm-dw-pie">
                <div class="bm-dw-col"><span>Instaladas</span><b>${instaladas}</b></div>
                <div class="bm-dw-col"><span>Meta</span><b>${meta}</b></div>
                <div class="bm-dw-col"><span>Pendientes</span><b>${faltan}</b></div>
            </div>
        </div>`;

        animarMedidor(el, pct);
    }

    /* Anima el medidor: el arco crece de 0 al valor, el punto se mueve con él
       y el número central cuenta de 0 al valor (500 ms, ease-out).
       Usa stroke-dasharray: es la técnica que funciona en todos los navegadores
       sin librerías. Respeta prefers-reduced-motion. */
    function animarMedidor(contenedor, pctFinal) {
        const arco = contenedor.querySelector(".bm-dw-arco");
        const punto = contenedor.querySelector(".bm-dw-punto");
        const numero = contenedor.querySelector(".bm-dw-pct-svg");
        const duracion = 500;

        /* RED DE SEGURIDAD: el valor final se pinta SIEMPRE de inmediato.
           Si requestAnimationFrame no llega a ejecutarse (pestaña en segundo
           plano, contenedor oculto, navegador que throttlea), el medidor se
           quedaba clavado en "0%" aunque el dato fuera 67%. Con esto el
           número, el arco y el punto ya están en su sitio antes de animar;
           la animación solo los hace crecer desde 0 si es posible. */
        const pintarFinal = () => {
            if (numero) numero.textContent = pctFinal + "%";
            if (arco) arco.setAttribute("stroke-dasharray",
                `${Number(arco.dataset.dash || 0).toFixed(2)} ${Number(arco.dataset.len || 1).toFixed(2)}`);
            if (punto) {
                const ang = Math.PI * (1 - pctFinal / 100);
                punto.setAttribute("cx", (110 + 90 * Math.cos(ang)).toFixed(2));
                punto.setAttribute("cy", (108 - 90 * Math.sin(ang)).toFixed(2));
            }
        };

        const reducir = typeof window.matchMedia === "function"
            && window.matchMedia("(prefers-reduced-motion: reduce)").matches
            || typeof requestAnimationFrame !== "function"
            || document.hidden;

        if (reducir) { pintarFinal(); return; }

        /* Posición del punto para un porcentaje dado. */
        const posicionPunto = pct => {
            const ang = Math.PI * (1 - pct / 100);
            return [110 + 90 * Math.cos(ang), 108 - 90 * Math.sin(ang)];
        };

        const inicio = performance.now();
        const dashFinal = arco ? Number(arco.dataset.dash) : 0;
        const len = arco ? Number(arco.dataset.len) : 1;
        let terminado = false;

        const paso = ahora => {
            const t = Math.min(1, (ahora - inicio) / duracion);
            const suave = 1 - Math.pow(1 - t, 3);      // ease-out cúbico
            const pctActual = pctFinal * suave;

            if (arco) arco.setAttribute("stroke-dasharray",
                `${(dashFinal * suave).toFixed(2)} ${len.toFixed(2)}`);
            if (punto) {
                const [x, y] = posicionPunto(pctActual);
                punto.setAttribute("cx", x.toFixed(2));
                punto.setAttribute("cy", y.toFixed(2));
            }
            if (numero) numero.textContent = Math.round(pctActual) + "%";

            if (t < 1) {
                requestAnimationFrame(paso);
            } else {
                terminado = true;
                pintarFinal();
            }
        };
        requestAnimationFrame(paso);

        /* Si en 700 ms la animación no terminó (rAF throttleado), se fuerza
           el valor final. Nunca se queda en 0%. */
        window.setTimeout(() => { if (!terminado) pintarFinal(); }, duracion + 200);
    }

    /* ---------- Universo real de la red hidraulica ----------
       La red NO son las filas de BomLineas: son los corredores declarados en
       CONFIG.geometria.corredores y las pistas de cada uno.
       - getCorredoresConDatos(): corredores cuyas pistas existen en memoria.
       - getPistasDeRed():        las pistas (tuberias) de esos corredores.
       Asi el contador nunca se infla con los 71 trazados historicos del CAD. */
    function getCorredoresConDatos() {
        if (!operationalMapState) return [];
        const corredores = (CONFIG.geometria && CONFIG.geometria.corredores) || [];
        const porId = {};
        (operationalMapState.lines || []).forEach(l => { porId[l.id] = l; });
        return corredores.filter(c => c.lineas.some(id => porId[id]));
    }

    function getPistasDeRed() {
        if (!operationalMapState) return [];
        const porId = {};
        (operationalMapState.lines || []).forEach(l => { porId[l.id] = l; });
        const salida = [];
        getCorredoresConDatos().forEach(c => {
            c.lineas.forEach(id => { if (porId[id]) salida.push(porId[id]); });
        });
        return salida;
    }

    /* ==================================================================
       LÍNEAS DE BOMBEO ÚNICAS (para los contadores del filtro de estado)
       ==================================================================
       PROBLEMA QUE RESOLVÍA EL 91

       El aviso contaba `getFilteredLines().length`, es decir las FILAS de la
       lista BomLineas que pasaban el filtro. Ese número no significa nada
       para el usuario, y su valor salía de mezclar tres cosas distintas:

         1. PISTAS, no líneas. Una tubería física con varias bombas en serie
            está partida en un tramo por bomba: Tabaco son 9 filas
            (LIN-1-B1 … LIN-3-B3) para solo 3 tuberías.
         2. LÍNEAS SIN BOMBA. De las 105 filas, 71 no tienen ninguna bomba
            asignada en BomEstaciones. Su `Estado` es un valor de relleno
            («disponible») que nunca cambia, así que entraban en el filtro
            «Operativo» sin que nadie las hubiera puesto operativas. Son
            trazados sin activo: no hay estado que filtrar en ellas.
         3. TRAZADOS DE REFERENCIA Y CAPAS DERIVADAS. Contornos, guías y
            elementos de animación que se dibujan como líneas pero no son
            tuberías, y que además comparten geometría entre sí.

       Con eso, «Operativo» devolvía 87 sobre un universo de 105, cuando las
       bombas operativas son 20: el aviso hablaba de una red que no existe.

       REGLA DEFINITIVA

       Se cuenta por IDENTIFICADOR ÚNICO de línea de bombeo, partiendo de las
       BOMBAS que cumplen el filtro —que es lo único que el filtro puede
       discriminar de verdad, porque el estado de una línea lo manda su bomba:

         1. Universo = bombas que pasan el filtro de estado.
         2. Cada bomba aporta la línea a la que está anclada (`lineaId`).
            Una línea sin bomba no puede estar «operativa»: no entra.
         3. Las pistas agrupadas en `CONFIG.geometria.corredores[].grupos`
            son UNA sola línea física: cuentan como el id del grupo.
         4. Se deduplica con un `Set`, de modo que ninguna capa auxiliar,
            flecha, contorno ni trazo de referencia puede inflar el total.

       El resultado es el número de tuberías reales afectadas por el estado
       elegido, que es lo que el usuario puede verificar en el mapa. */
    const mapaGruposLinea = (() => {
        let cache = null;
        return () => {
            if (cache) return cache;
            cache = {};
            ((CONFIG.geometria && CONFIG.geometria.corredores) || []).forEach(corredor => {
                /* Prefijo legible para el id del grupo: el tajo del corredor
                   («Tabaco-Emabalse140» -> «TABACO»). Así el contador y el
                   árbol pueden mostrar «TABACO-L1» en vez de «GRUPO-L1». */
                const prefijo = claveTajo(String(corredor.ruta || "").split(/[-_]/)[0]) || "LINEA";
                (corredor.grupos || []).forEach((grupo, indice) => {
                    const ids = Array.isArray(grupo.lineas) ? grupo.lineas : [];
                    if (!ids.length) return;
                    const idGrupo = grupo.id || (prefijo + "-L" + (indice + 1));
                    ids.forEach(id => {
                        cache[String(id).toUpperCase()] = {
                            id: idGrupo,
                            nombre: grupo.nombre || idGrupo
                        };
                    });
                });
            });
            return cache;
        };
    })();

    /* Id de línea física al que pertenece una pista: el del grupo si la pista
       forma parte de una tubería con varias bombas, o el suyo propio. */
    function idLineaFisica(lineaId) {
        const mapa = mapaGruposLinea();
        const clave = String(lineaId || "").toUpperCase();
        const grupo = mapa[clave];
        return grupo ? grupo.id : (lineaId || null);
    }

    /* Líneas de bombeo únicas que cumplen el filtro de estado activo.
       Se derivan de las BOMBAS filtradas (ver el comentario de arriba). */
    function getLineasUnicasPorEstado() {
        const unicas = new Set();
        getBombasFiltradas().forEach(bomba => {
            const id = idLineaFisica(bomba && bomba.lineaId);
            if (id) unicas.add(String(id).toUpperCase());
        });
        return unicas;
    }

    /* Bombas que cumplen el filtro. Se dice «bombas», no «estaciones»: es el
       término que usa la operación y el que figura en la ficha del activo. */
    function getBombasFiltradas() {
        return getFilteredStations();
    }

    /* ---------- LÍNEAS FÍSICAS REALES (grupos de pistas) ----------
       Una "pista" es el tramo de tuberia que cubre UNA bomba. Una "línea" es
       la tuberia fisica completa, que puede tener VARIAS bombas en serie.

       Caso real (Tabaco): 9 pistas pero solo 3 tuberias.
         Línea 1 = LIN-1-B1 + LIN-1-B2 + LIN-1-B3   (una bomba por nivel)
         Línea 2 = LIN-2-B1 + LIN-2-B2 + LIN-2-B3
         Línea 3 = LIN-3-B1 + LIN-3-B2 + LIN-3-B3
       El numero del id es la TUBERIA; el sufijo -B<n> es el NIVEL.

       Esquema: cada corredor puede declarar en CONFIG.geometria.corredores:
         grupos: [{ nombre:"Línea 1", lineas:["LIN-1-B1","LIN-1-B2","LIN-1-B3"] }]
       Si NO lo declara, cada pista cuenta como una línea (regla por defecto).
       Asi los otros 7 corredores no necesitan configuracion.

       DEVUELVE un array de líneas lógicas:
         { id, nombre, corredor, pistas:[line...], cantidad, estado, estadoInfo }
       - id         : "LIN-1-B1" (grupo de 1) o "TABACO-L1" (grupo de varios)
       - estado     : PEOR estado de las bombas/pistas del grupo (string)
       - estadoInfo : { color, label } ya resuelto para pintar
       El MAPA sigue dibujando una pista por bomba: esta funcion es solo para
       CONTAR y para el arbol, nunca para dibujar. */
    function getLineasLogicas() {
        if (!operationalMapState) return [];
        const porId = {};
        (operationalMapState.lines || []).forEach(l => { porId[l.id] = l; });

        const salida = [];
        getCorredoresConDatos().forEach(corredor => {
            const grupos = Array.isArray(corredor.grupos) ? corredor.grupos : null;

            if (!grupos || !grupos.length) {
                /* Sin grupos declarados: 1 pista = 1 línea. */
                (corredor.lineas || []).forEach(id => {
                    const line = porId[id];
                    if (!line) return;
                    salida.push({
                        id: line.id,
                        nombre: line.nombre || line.id,
                        corredor: corredor.ruta,
                        pistas: [line],
                        cantidad: 1,
                        estado: line.estado,
                        estadoInfo: lineState(line)
                    });
                });
                return;
            }

            /* Con grupos: cada grupo es UNA línea física. Se ignoran las
               pistas del grupo que no estén cargadas en memoria. */
            grupos.forEach((grupo, indice) => {
                const ids = Array.isArray(grupo.lineas) ? grupo.lineas : [];
                const pistas = ids.map(id => porId[id]).filter(Boolean);
                if (!pistas.length) return;

                /* Estado = PEOR de las pistas del grupo: si una bomba de la
                   línea cae, la línea entera cuenta como afectada. */
                const peor = worstStateOf(pistas.map(p => p.estado));

                /* Id estable para el grupo: <TAJO>-L<n>. Se toma el tajo de
                   la primera pista y el numero del indice del grupo. */
                const tajo = claveTajo((pistas[0] && pistas[0].tajo) || corredor.ruta);
                const base = tajo || "LINEA";
                const idGrupo = base + "-L" + (indice + 1);

                salida.push({
                    id: idGrupo,
                    nombre: grupo.nombre || idGrupo,
                    corredor: corredor.ruta,
                    pistas: pistas,
                    cantidad: pistas.length,
                    estado: peor.key,
                    estadoInfo: peor
                });
            });
        });

        return salida;
    }

    /* Estados de las líneas lógicas, para saber si la red está completa. */
    function resumenLineasLogicas() {
        const lineas = getLineasLogicas();
        const pistas = getPistasDeRed();
        return {
            lineas: lineas.length,
            pistas: pistas.length,
            agrupadas: lineas.filter(l => l.cantidad > 1).length
        };
    }

    /* ---------- Histórico de operación por estación ----------
       Fuente: lista "Registro diario de horas de operación, standby y
       paradas down de equipos de bombeo por tajo" (BomRegistrosForm), la
       ÚNICA lista de histórico desde v12.88. La alimenta Power Automate
       desde el formulario: una fila por estación reportada.
       Se calcula el acumulado del periodo y la serie diaria para la gráfica.
       Si no hay datos se informa "sin datos": NO se inventan series. */
    let historicoFallido = false;
    const historicoCache = {};

    /* ---------- Consolidación de turnos (12 h + 12 h = 24 h) ----------
       La operación reporta DOS turnos por día. `acumuladoHistorico` y
       `serieDiariaHistorico` deben seguir mostrando el día completo de 24 h
       para no romper la lectura histórica:

         · Si la fecha tiene registros con `TURNO`, se suman las horas del
           `Diurno` + `Nocturno`. Con los dos turnos reportados el día vuelve
           a marcar 24 h; con uno solo, se informa «12 / 24 · Solo Diurno».
         · Si la fecha tiene un registro LEGADO (sin `TURNO`), se usa tal
           cual: ya es un consolidado de 24 h y sumarlo lo duplicaría.

       La consolidación es de LECTURA: no altera la fila de SharePoint, solo
       lo que la ficha y las gráficas muestran. */
    function consolidarRegistrosPorDia(registros) {
        const filas = registros || [];
        const conTurno = filas.some(r => String(r.turno || "").trim());
        if (!conTurno) return filas.slice();   // todo legado: no se toca nada

        const grupos = new Map();
        const legados = [];
        filas.forEach(r => {
            const iso = r.fecha ? String(r.fecha).slice(0, 10) : "";
            const turno = String(r.turno || "").trim();
            if (!iso) { legados.push(r); return; }
            /* Un legado de una fecha que TAMBIÉN tiene turnos no se suma:
               ya representa el día completo y duplicaría las horas. */
            if (!turno) { legados.push(r); return; }
            const clave = iso;
            if (!grupos.has(clave)) {
                grupos.set(clave, {
                    base: r, op: 0, sb: 0, dn: 0, turnos: [], items: []
                });
            }
            const g = grupos.get(clave);
            g.op += Number(r.horasOperacion) || 0;
            g.sb += Number(r.horasStandby) || 0;
            g.dn += Number(r.horasDown) || 0;
            g.turnos.push(turno);
            g.items.push(r);
        });

        /* Un legado solo se conserva si su fecha no quedó cubierta por turnos. */
        const salida = legados.filter(r => {
            const iso = r.fecha ? String(r.fecha).slice(0, 10) : "";
            return !grupos.has(iso);
        });

        grupos.forEach((g, iso) => {
            const turnos = Array.from(new Set(g.turnos.map(t => t.toUpperCase())));
            const esperadas = turnos.length >= 2 ? 24 : 12;
            salida.push(Object.assign({}, g.base, {
                fecha: iso + "T05:00:00Z",
                turno: turnos.length >= 2 ? "" : (g.items[0].turno || ""),
                turnos: g.items.map(x => x.turno).filter(Boolean),
                consolidado: true,
                horasOperacion: Math.round(g.op * 10) / 10,
                horasStandby: Math.round(g.sb * 10) / 10,
                horasDown: Math.round(g.dn * 10) / 10,
                horasEsperadas: esperadas,
                horasCargadas: Math.round((g.op + g.sb + g.dn) * 10) / 10,
                /* Un solo turno cargado: se informa cuál falta. */
                turnoUnico: turnos.length === 1 ? g.items[0].turno : "",
                estadoActual: g.items[g.items.length - 1].estadoActual || g.base.estadoActual,
                comentario: g.items.map(x => x.comentario).filter(Boolean)[0] || g.base.comentario,
                codigoStandby: g.items.map(x => x.codigoStandby).filter(Boolean)[0] || "",
                codigoDown: g.items.map(x => x.codigoDown).filter(Boolean)[0] || ""
            }));
        });

        return salida.sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
    }

    /* Acumulado de horas de un conjunto de registros diarios.
       Antes de sumar se CONSOLIDA por día: Diurno + Nocturno = 24 h. Los
       días legados (sin turno) pasan tal cual. */
    function acumuladoHistorico(registros) {
        const filas = consolidarRegistrosPorDia(registros);
        const horasDia = (CONFIG.historico && CONFIG.historico.horasDia) || 24;
        let op = 0, standby = 0, down = 0;
        const codigosStandby = {};
        const codigosDown = {};
        let inconsistentes = 0;
        /* Etiqueta legible de un motivo.
           El reporte diario tiene UNA sola descripción (columna
           "Descripción código ST") que sirve para los DOS códigos: el de
           standby y el de down. Se guarda en la columna `Comentario` de la
           lista y es lo que debe verse en el panel de causas: "23" o "24"
           no le dicen nada al operador. */
        const etiquetaMotivo = (comentario, descripcion, codigo) => {
            const c = String(comentario || "").trim();
            if (c) return c;
            const d = String(descripcion || "").trim();
            if (d) return d;
            /* Sin observación y sin descripción: si hay código, se marca como
               no catalogado; si no hay ni código, queda «Sin código». Nunca se
               deja vacío, que se leería como un fallo de carga. */
            return String(codigo || "").trim()
                ? (CONFIG.historico.codigoSinCatalogo || "Código no catalogado")
                : "";
        };
        /* Acumula horas por motivo guardando TAMBIÉN el código numérico:
           el panel muestra "23 · POR SISTEMA" para que el operador pueda
           cruzar el número con el formato de campo y, al lado, leer qué
           significa.
           El código "0" se trata como ausencia de código: en el formato de
           campo 0 es el relleno por defecto, no un motivo. */
        const acumular = (mapa, codigo, etiqueta, horas) => {
            const crudo = String(codigo || "").trim();
            const num = crudo === "0" ? "" : crudo;
            const txt = String(etiqueta || "").trim();
            const clave = num + "|" + (txt || "Sin código");
            if (!mapa[clave]) mapa[clave] = { codigo: num, etiqueta: txt || "Sin código", horas: 0 };
            mapa[clave].horas += horas;
        };
        filas.forEach(r => {
            op += Number(r.horasOperacion) || 0;
            standby += Number(r.horasStandby) || 0;
            down += Number(r.horasDown) || 0;
            const total = (Number(r.horasOperacion) || 0) + (Number(r.horasStandby) || 0) + (Number(r.horasDown) || 0);
            /* OBJETIVO POR FILA, nunca 24 h fijo (v14.81).
               Una fila consolidada declara su objetivo en `horasEsperadas`:
                 12 → un solo turno (Diurno o Nocturno) reportado.
                 24 → los dos turnos del día.
               Una fila legada (sin `TURNO`) es el consolidado de 24 h.
               Comparar contra 24 siempre marcaba como «inconsistente» un día
               parcial de 12 h que aún no tenía el segundo turno: eso NO es una
               falla del dato. */
            const objetivo = Number(r.horasEsperadas) > 0
                ? Number(r.horasEsperadas)
                : (String(r.turno || "").trim() ? 12 : horasDia);
            if (Math.abs(total - objetivo) > 0.01) inconsistentes += 1;
            if (Number(r.horasStandby) > 0) {
                acumular(codigosStandby, r.codigoStandby,
                    etiquetaMotivo(r.comentario, r.descripcionStandby, r.codigoStandby),
                    Number(r.horasStandby));
            }
            if (Number(r.horasDown) > 0) {
                /* OJO: aquí va `descripcionDown`. Antes se pasaba
                   `descripcionStandby` y por eso las causas de Down aparecían
                   con el texto del código de standby (o vacías). */
                acumular(codigosDown, r.codigoDown,
                    etiquetaMotivo(r.comentario, r.descripcionDown, r.codigoDown),
                    Number(r.horasDown));
            }
        });
        const totalHoras = op + standby + down;
        const dias = filas.length;
        /* ---------- Indicadores del período ----------
           DOS conceptos distintos, con las fórmulas del área:

             Disponibilidad  (op + standby) / (op + standby + down)
             Uso             op / (op + standby)

           `disponibilidadPct` se conserva porque es la clave que ya usan los
           gráficos; contiene la DISPONIBILIDAD, no el uso. El uso va aparte en
           `usoPct` y es lo que grafica la tendencia y lo que muestra la
           tarjeta «Uso».
           El denominador de cada uno es distinto y por eso NO se deriva uno
           del otro: un período sin horas down da 100 % de disponibilidad
           aunque el equipo haya estado casi todo el tiempo en standby. */
        const horasDisponibles = op + standby;
        const disponibilidad = totalHoras > 0 ? Math.round((horasDisponibles / totalHoras) * 1000) / 10 : null;
        const uso = horasDisponibles > 0 ? Math.round((op / horasDisponibles) * 1000) / 10 : null;
        /* Motivos ordenados por horas. Se devuelve la lista COMPLETA porque
           la torta necesita todas las porciones, no solo las tres primeras;
           los acumulados de cabecera siguen usando las 3 principales. */
        const listaCodigos = obj => Object.keys(obj)
            .map(k => ({
                codigo: obj[k].codigo,
                etiqueta: obj[k].etiqueta,
                horas: Math.round(obj[k].horas * 10) / 10
            }))
            .filter(item => item.horas > 0)
            .sort((a, b) => b.horas - a.horas);
        const completosStandby = listaCodigos(codigosStandby);
        const completosDown = listaCodigos(codigosDown);
        return {
            dias,
            horasOperacion: Math.round(op * 10) / 10,
            horasStandby: Math.round(standby * 10) / 10,
            horasDown: Math.round(down * 10) / 10,
            totalHoras: Math.round(totalHoras * 10) / 10,
            disponibilidadPct: disponibilidad,
            usoPct: uso,
            inconsistente: totalHoras > 0 && Math.abs(totalHoras - dias * horasDia) > 0.01,
            /* `inconsistentes` ya cuenta SOLO las filas que no cuadran con su
               propio objetivo (12 h por turno, 24 h si es legado/consolidado).
               Un día parcial de 12 h deja de ser un falso error. */
            inconsistentes,
            motivosStandby: completosStandby.slice(0, 3),
            motivosDown: completosDown.slice(0, 3),
            /* Desglose completo: alimenta la torta y las barras horizontales. */
            desgloseStandby: completosStandby,
            desgloseDown: completosDown
        };
    }

    /* Serie diaria (para la gráfica): se ordena por fecha ascendente y se
       agrupa por día sumando las horas de esa estación.

       CLAVE UTC: la fecha se toma SIEMPRE del texto ISO en UTC
       ("2026-10-01T00:00:00Z" -> "2026-10-01"), no de la fecha local. Si se
       construyera un Date y se leyera con getDate(), en Bogotá (UTC-5) el
       primer día aparecería como 30/09 y el gráfico se correría un día. Se
       guarda también un Date a mediodía UTC para que el orden y las
       etiquetas no se desplacen. */
    function fechaUtcDe(valor) {
        if (!valor) return null;
        const txt = String(valor);
        const m = txt.match(/^(\d{4})-(\d{2})-(\d{2})/);
        if (m) return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0));
        const d = new Date(valor);
        return Number.isNaN(d.getTime()) ? null : d;
    }

    function serieDiariaHistorico(registros) {
        const porDia = new Map();
        /* Diurno + Nocturno = 24 h por día; un legado pasa tal cual. */
        consolidarRegistrosPorDia(registros).forEach(r => {
            const d = fechaUtcDe(r.fecha);
            if (!d) return;
            const key = d.toISOString().slice(0, 10);
            if (!porDia.has(key)) porDia.set(key, { fecha: d, op: 0, sb: 0, dn: 0, turnos: [], parcial: false });
            const g = porDia.get(key);
            g.op += Number(r.horasOperacion) || 0;
            g.sb += Number(r.horasStandby) || 0;
            g.dn += Number(r.horasDown) || 0;
            /* Marca de turno incompleto: solo se pinta cuando el día tiene
               turnos y no están los dos (12 de 24 h). */
            if (r.turnos && r.turnos.length) {
                r.turnos.forEach(t => { if (g.turnos.indexOf(t.toUpperCase()) === -1) g.turnos.push(t.toUpperCase()); });
            }
            if (r.turnoUnico) g.parcial = true;
        });
        /* Detalle por día para el TOOLTIP: qué turnos están reportados y
           cuántas horas lleva cada uno. Reemplaza el bloque suelto
           «12 / 24 h · Solo Diurno» que rompía la grilla de KPIs. */
        const detallePorDia = new Map();
        consolidarRegistrosPorDia(registros).forEach(r => {
            const d = fechaUtcDe(r.fecha);
            if (!d) return;
            const key = d.toISOString().slice(0, 10);
            if (!detallePorDia.has(key)) detallePorDia.set(key, []);
            const horas = Math.round(((Number(r.horasOperacion) || 0)
                + (Number(r.horasStandby) || 0)
                + (Number(r.horasDown) || 0)) * 10) / 10;
            detallePorDia.get(key).push({
                turno: String(r.turno || "").trim(),
                turnos: (r.turnos || []).slice(),
                horas: horas
            });
        });
        return Array.from(porDia.values())
            .sort((a, b) => a.fecha - b.fecha)
            .map(g => {
                const total = g.op + g.sb + g.dn;
                const disponibles = g.op + g.sb;
                const key = g.fecha.toISOString().slice(0, 10);
                return {
                    fecha: g.fecha,
                    etiqueta: diaCorto(g.fecha),
                    horasOperacion: Math.round(g.op * 10) / 10,
                    horasStandby: Math.round(g.sb * 10) / 10,
                    horasDown: Math.round(g.dn * 10) / 10,
                    parcial: g.parcial,
                    turnos: g.turnos,
                    /* Filas del día con su turno y horas: el tooltip de la
                       barra las usa para explicar el día parcial sin añadir
                       bloques al layout. */
                    detalleTurnos: detallePorDia.get(key) || [],
                    /* `disponibilidadPct` es (op+sb)/total del día; `usoPct` es
                       op/(op+sb), el rendimiento sobre las horas en que el
                       equipo estuvo disponible y lo que dibuja la tendencia.
                       Son denominadores distintos y no se derivan uno del
                       otro. */
                    disponibilidadPct: total > 0 ? Math.round((disponibles / total) * 1000) / 10 : 0,
                    usoPct: disponibles > 0 ? Math.round((g.op / disponibles) * 1000) / 10 : 0
                };
            });
    }

    /* Desglose compacto por turno de la ficha de bomba.
       Con la regla de dos turnos de 12 h, el resumen de 24 h de arriba es la
       suma de `Diurno` + `Nocturno`. Aquí se abre ese total día por día para
       que el operador vea de dónde sale cada hora. Los registros legados
       (sin turno) se listan como «Día completo»: no se inventan turnos. */
    function desgloseTurnosHtml(registros) {
        const filas = registros || [];
        if (!filas.some(r => String(r.turno || "").trim())) return "";

        const porDia = new Map();
        filas.forEach(r => {
            const iso = r.fecha ? String(r.fecha).slice(0, 10) : "";
            if (!iso) return;
            if (!porDia.has(iso)) porDia.set(iso, []);
            porDia.get(iso).push(r);
        });
        const dias = Array.from(porDia.keys()).sort().slice(-6).reverse();
        if (!dias.length) return "";

        const bloqueDia = iso => {
            const items = porDia.get(iso) || [];
            const orden = { nocturno: 0, diurno: 1, "": 2 };
            const filasTurno = items.slice().sort((a, b) => {
                const pa = orden[String(a.turno || "").toLowerCase()];
                const pb = orden[String(b.turno || "").toLowerCase()];
                return (pa == null ? 2 : pa) - (pb == null ? 2 : pb);
            }).map(r => {
                const op = Number(r.horasOperacion) || 0;
                const sb = Number(r.horasStandby) || 0;
                const dn = Number(r.horasDown) || 0;
                const etiqueta = r.turno ? r.turno : "Día completo";
                return `<li class="turno-fila">
                    <span class="turno-nom${r.turno ? "" : " is-legado"}">${etiqueta}</span>
                    <span class="turno-h">${Math.round(op * 10) / 10} op · ${Math.round(sb * 10) / 10} sb · ${Math.round(dn * 10) / 10} dn</span>
                </li>`;
            }).join("");
            return `<li class="turno-dia"><span class="turno-fecha">${iso}</span>
                <ul class="turno-lista">${filasTurno}</ul></li>`;
        };

        return `<div class="causas-bloque turnos-bloque">
            <div class="causas-cab" style="--causas-color:#00649E">
                <span class="causas-punto"></span>Desglose por turno
            </div>
            <ul class="turnos-dias">${dias.map(bloqueDia).join("")}</ul>
        </div>`;
    }

    function getHistorialEstacion(estacionId) {
        if (historicoCache[estacionId]) return Promise.resolve(historicoCache[estacionId]);
        const sinDatos = () => ({
            registros: [], diaria: [], acumulado: acumuladoHistorico([]),
            fuente: "Sin histórico de operación"
        });
        const puedeSharePoint = !!(CONFIG.sharePoint.siteUrl
            && window.SPApi
            && SPApi.getHistoricoUnificado
            && (!SPApi.puedeConsultar || SPApi.puedeConsultar()));
        if (!puedeSharePoint || historicoFallido) {
            const data = sinDatos();
            historicoCache[estacionId] = data;
            return Promise.resolve(data);
        }
        return SPApi.getHistoricoUnificado(estacionId)
            .then(registros => {
                const data = {
                    registros,
                    diaria: serieDiariaHistorico(registros),
                    acumulado: acumuladoHistorico(registros),
                    fuente: "Histórico de operación (SharePoint)"
                };
                historicoCache[estacionId] = data;
                return data;
            })
            .catch(error => {
                historicoFallido = true;
                console.warn("[Histórico] " + error.message);
                const data = sinDatos();
                historicoCache[estacionId] = data;
                return data;
            });
    }

    /* Semana ISO ("2026-W30") -> fecha del lunes de esa semana. */
    function isoWeekToDate(semana) {
        const match = /^(\d{4})-W(\d{2})$/.exec(String(semana || ""));
        if (!match) return null;
        const year = Number(match[1]);
        const week = Number(match[2]);
        const jan4 = new Date(Date.UTC(year, 0, 4));
        const dayOfWeek = (jan4.getUTCDay() + 6) % 7; // lunes = 0
        const week1Monday = new Date(jan4);
        week1Monday.setUTCDate(jan4.getUTCDate() - dayOfWeek);
        const date = new Date(week1Monday);
        date.setUTCDate(week1Monday.getUTCDate() + (week - 1) * 7);
        return date;
    }

    const MESES_CORTOS = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];

    function diaCorto(date) {
        return `${date.getUTCDate()} ${MESES_CORTOS[date.getUTCMonth()]}`;
    }

    /* Agrupa la serie semanal por mes (promedio de disponibilidad, suma de horas). */
    function agregarMensual(serie) {
        const grupos = new Map();
        serie.forEach(r => {
            const d = isoWeekToDate(r.semana);
            if (!d) return;
            const key = `${d.getUTCFullYear()}-${d.getUTCMonth()}`;
            if (!grupos.has(key)) grupos.set(key, { fecha: d, horas: 0, disp: 0, eventos: 0, n: 0 });
            const g = grupos.get(key);
            g.horas += Number(r.horasFueraServicio) || 0;
            g.disp += Number(r.disponibilidadPct) || 0;
            g.eventos += Number(r.eventos) || 0;
            g.n += 1;
        });
        return Array.from(grupos.values()).map(g => ({
            fecha: g.fecha,
            etiqueta: MESES_CORTOS[g.fecha.getUTCMonth()],
            disponibilidadPct: Math.round((g.disp / Math.max(1, g.n)) * 10) / 10,
            horasFueraServicio: Math.round(g.horas * 10) / 10,
            eventos: g.eventos
        }));
    }

    /* ================================================================
       MOTOR DE GRÁFICOS ANALÍTICOS (SVG a mano, sin librerías)
       ----------------------------------------------------------------
       Tres renderizadores genéricos que alimentan los dos paneles de la
       ficha de bomba. No dependen de ninguna librería externa (el CDN
       está prohibido en SharePoint y no hay proceso de build).

       Convenciones comunes:
       - Reciben datos YA preparados y devuelven un string SVG.
       - Todos llevan role="img" y aria-label: nunca una imagen muda.
       - Un conjunto vacío NO rompe la gráfica: se devuelve un mensaje.
       - Los valores 0 se omiten al dibujar (evitan path vacíos y NaN).
       ================================================================ */

    /* Paleta de estados. Un único punto de verdad para las tres gráficas. */
    const CHART_COLORES = {
        operativo: "#30903A",
        standby: "#E8B900",
        down: "#BC3D17"
    };
    /* Paleta categórica para motivos (torta y barras horizontales).
       Teal y azul primero (prioridad de marca), luego el resto. */
    const CHART_PALETA = ["#00AFAA", "#00649E", "#763F84", "#DD0068", "#BEA791",
        "#30903A", "#BC3D17", "#E8B900"];

    /* Etiqueta corta de una fecha según la granularidad de la gráfica. */
    function etiquetaEjeX(registro, indice, total, granularidad) {
        if (granularidad === "mensual") return registro.etiqueta;
        return registro.etiqueta;
    }

    /* Máximo "redondo" para el eje Y de horas: los ticks quedan enteros.
       Replica la escala que ya usaba la gráfica anterior. */
    function maximoRedondoHoras(valor) {
        const escalas = [4, 8, 12, 16, 20, 24, 32, 40, 48, 72, 96, 120, 168];
        const encontrado = escalas.find(v => v >= valor);
        if (encontrado) return encontrado;
        return Math.ceil(valor / 24) * 24;
    }

    /* ----------------------------------------------------------------
       1. BARRAS
       modo "apiladas"    -> series [{clave,color,valores[]}] por periodo
       modo "horizontales"-> filas [{etiqueta,valor,color}]
       ---------------------------------------------------------------- */
    function chartBarras(datos, opciones) {
        const op = opciones || {};
        const modo = op.modo || "apiladas";
        if (!datos || !datos.length) {
            return `<p class="mapa-empty">${op.vacio || "[POR DEFINIR] Sin datos en el periodo."}</p>`;
        }

        /* ---- Barras horizontales (motivos) ---- */
        if (modo === "horizontales") {
            const filas = datos.filter(d => (Number(d.valor) || 0) > 0);
            if (!filas.length) {
                return `<p class="mapa-empty">${op.vacio || "[POR DEFINIR] Sin datos en el periodo."}</p>`;
            }
            const max = Math.max(...filas.map(d => Number(d.valor) || 0));
            const filasHtml = filas.map((d, i) => {
                const pct = max > 0 ? (Number(d.valor) / max) * 100 : 0;
                const color = d.color || CHART_PALETA[i % CHART_PALETA.length];
                const valor = Math.round((Number(d.valor) || 0) * 10) / 10;
                return `<div class="chart-hbar">
                    <span class="chart-hbar-label" title="${d.etiqueta}">${d.etiqueta}</span>
                    <span class="chart-hbar-track"><span class="chart-hbar-fill" style="width:${pct.toFixed(1)}%;background:${color}"></span></span>
                    <span class="chart-hbar-value">${valor} h</span>
                </div>`;
            }).join("");
            return `<div class="chart-hbars" role="img" aria-label="${op.aria || "Horas por motivo"}">${filasHtml}</div>`;
        }

        /* ---- Barras verticales apiladas (tiempo) ---- */
        const series = op.series || [];
        if (!series.length) {
            return `<p class="mapa-empty">${op.vacio || "[POR DEFINIR] Sin series para graficar."}</p>`;
        }
        const W = 720, H = 200;
        const M = { top: 12, right: 14, bottom: 34, left: 34 };
        const innerW = W - M.left - M.right;
        const innerH = H - M.top - M.bottom;
        const n = datos.length;
        const step = innerW / Math.max(1, n);
        const barW = Math.max(2, Math.min(18, step * 0.62));

        /* Máximo apilado de cada periodo. */
        const totales = datos.map((d, i) =>
            series.reduce((acc, s) => acc + (Number(s.valores[i]) || 0), 0));
        const maxHoras = maximoRedondoHoras(Math.max(1, ...totales));

        const x = i => M.left + step * i + step / 2;
        const yH = h => M.top + innerH - (h / maxHoras) * innerH;

        /* Rejilla y eje Y (horas). */
        let grid = "";
        for (let g = 0; g <= 4; g += 1) {
            const y = M.top + (innerH / 4) * g;
            const tick = maxHoras * (4 - g) / 4;
            grid += `<line class="hist-grid" x1="${M.left}" y1="${y.toFixed(1)}" x2="${M.left + innerW}" y2="${y.toFixed(1)}"/>`;
            grid += `<text class="hist-axis hist-axis-left" x="${M.left - 6}" y="${(y + 3).toFixed(1)}">${Number.isInteger(tick) ? tick : tick.toFixed(1)}</text>`;
        }
        grid += `<text class="hist-axis-title hist-axis-left" x="${M.left - 6}" y="${M.top - 3}">h</text>`;

        /* Barras: de abajo hacia arriba, un tramo por serie.
           Cada barra lleva un <title> con las horas y el % de cada estado.

           SEMANAS PARCIALES: la primera y la última semana de la ventana
           suelen estar cortadas por los límites del histórico. Se marcan en
           el tooltip como "semana parcial (N días)" para que una barra más
           baja no se lea como una caída real de la operación.

           Un periodo SIN ningún registro se deja como hueco (sin rect y con
           una marca gris): no se dibuja un 0 % que se lea como "no operó". */
        const ventanaIni = op.ventana ? fechaDeIso(op.ventana.desde) : null;
        const ventanaFin = op.ventana ? fechaDeIso(op.ventana.hasta) : null;
        /* Límites REALES del histórico: una semana es parcial cuando sus
           días se salen de los datos disponibles, no solo de la ventana.
           Ej.: la última semana (26 oct – 1 nov) tiene 7 días en la ventana
           pero solo 2 con datos (26 y 27 oct) -> parcial de 2 días. */
        const datosIni = (op.limiteDatos && op.limiteDatos.min) ? fechaDeIso(op.limiteDatos.min) : ventanaIni;
        const datosFin = (op.limiteDatos && op.limiteDatos.max) ? fechaDeIso(op.limiteDatos.max) : ventanaFin;

        const barras = datos.map((d, i) => {
            const bx = x(i) - barW / 2;
            const totalDia = series.reduce((acc, s) => acc + (Number(s.valores[i]) || 0), 0);
            let cursor = M.top + innerH;
            let partes = "";
            series.forEach(s => {
                const horas = Number(s.valores[i]) || 0;
                if (horas <= 0.01) return;
                const alto = Math.max(0.8, (horas / maxHoras) * innerH);
                cursor -= alto;
                partes += `<rect x="${bx.toFixed(1)}" y="${cursor.toFixed(1)}" width="${barW.toFixed(1)}" height="${alto.toFixed(1)}" fill="${s.color}" fill-opacity="0.9"/>`;
            });

            /* Días reales con datos que cubre este periodo. Se acota por la
               ventana Y por los límites del histórico: la primera y la última
               semana (o el primer y último mes) suelen estar cortados por los
               extremos de los datos. */
            let diasCubiertos = null;
            let diasTeoricos = null;
            const inicioIso = d.inicio || (d.fecha ? isoDe(d.fecha) : null);
            if (inicioIso) {
                const esSemana = op.granularidad === "semanal";
                const esMes = op.granularidad === "mensual";
                if (esSemana || esMes) {
                    const ini = fechaDeIso(inicioIso);
                    let fin;
                    if (esSemana) {
                        fin = sumarDiasFecha(ini, 6);
                    } else {
                        const y = ini.getUTCFullYear(), m = ini.getUTCMonth();
                        fin = new Date(Date.UTC(y, m, diasDelMes(y, m)));
                    }
                    diasTeoricos = esSemana ? 7 : fin.getUTCDate();

                    let desde = ini, hasta = fin;
                    if (ventanaIni && ventanaIni > desde) desde = ventanaIni;
                    if (ventanaFin && ventanaFin < hasta) hasta = ventanaFin;
                    if (datosIni && datosIni > desde) desde = datosIni;
                    if (datosFin && datosFin < hasta) hasta = datosFin;
                    if (hasta >= desde) {
                        diasCubiertos = Math.round((hasta.getTime() - desde.getTime()) / 86400000) + 1;
                    }
                }
            }
            const esParcial = diasCubiertos != null && diasTeoricos != null
                && diasCubiertos > 0 && diasCubiertos < diasTeoricos;
            const unidad = op.granularidad === "mensual" ? "mes" : "semana";
            const marcaParcial = esParcial ? ` · ${unidad} parcial (${diasCubiertos} de ${diasTeoricos} días)` : "";

            /* Hueco: sin registros ese periodo. */
            if (totalDia <= 0.01) {
                return `<g class="hist-bar hist-hueco"><title>${d.etiqueta}: sin reporte${marcaParcial}</title>
                    <rect x="${bx.toFixed(1)}" y="${(M.top + innerH - 2).toFixed(1)}" width="${barW.toFixed(1)}" height="2"
                          fill="#c9c9c9"/></g>`;
            }
            const detalle = series.map(s => {
                const h = Number(s.valores[i]) || 0;
                const pct = totalDia > 0 ? Math.round((h / totalDia) * 100) : 0;
                return `${h} h ${s.clave} (${pct} %)`;
            }).join(" · ");
            return `<g class="hist-bar${esParcial ? " is-parcial" : ""}"><title>${d.etiqueta}: ${detalle}${marcaParcial}</title>${partes}</g>`;
        }).join("");

        /* Etiquetas del eje X sin amontonar. */
        const cada = Math.max(1, Math.ceil(n / 8));
        let etiquetas = "";
        if (op.granularidad === "mensual") {
            etiquetas = datos.map((d, i) =>
                `<text class="hist-month" x="${x(i).toFixed(1)}" y="${H - 10}">${d.etiqueta}</text>`).join("");
        } else {
            etiquetas = datos.map((d, i) => (i % cada === 0 || i === n - 1)
                ? `<text class="hist-month" x="${x(i).toFixed(1)}" y="${H - 10}">${d.etiqueta}</text>` : "").join("");
        }

        return `<svg class="hist-svg chart-svg" viewBox="0 0 ${W} ${H}" role="img" preserveAspectRatio="xMidYMid meet"
            aria-label="${op.aria || "Horas por periodo"}">
            ${grid}${barras}${etiquetas}
        </svg>`;
    }

    /* ----------------------------------------------------------------
       2. TORTA / DONUT
       datos: [{etiqueta, valor, color?}]
       Centro con el total. Arcos calculados a mano.
       ---------------------------------------------------------------- */
    function chartTorta(datos, opciones) {
        const op = opciones || {};
        const filas = (datos || []).filter(d => (Number(d.valor) || 0) > 0);
        if (!filas.length) {
            return `<p class="mapa-empty">${op.vacio || "[POR DEFINIR] Sin datos en el periodo."}</p>`;
        }

        const W = 300, H = 200;
        const cx = 100, cy = H / 2;
        const rExt = 78, rInt = 46;
        const total = filas.reduce((acc, d) => acc + (Number(d.valor) || 0), 0);

        /* Punto sobre la circunferencia. Ángulo 0 = arriba (12 en punto). */
        const punto = (radio, angulo) => [
            cx + radio * Math.sin(angulo),
            cy - radio * Math.cos(angulo)
        ];
        const fmt = v => v.toFixed(2);

        let porciones = "";
        let acumulado = 0;
        filas.forEach((d, i) => {
            const valor = Number(d.valor) || 0;
            const desde = (acumulado / total) * Math.PI * 2;
            acumulado += valor;
            const hasta = (acumulado / total) * Math.PI * 2;
            const color = d.color || CHART_PALETA[i % CHART_PALETA.length];
            const pct = (valor / total) * 100;

            /* Porción única (100 %): el arco se colapsa (inicio == fin), así
               que se dibuja un anillo completo con dos círculos. Es el caso
               más habitual en una bomba que estuvo operando todo el mes. */
            const esCompleta = filas.length === 1 || hasta - desde >= Math.PI * 2 - 0.0001;
            if (esCompleta) {
                porciones += `<circle cx="${cx}" cy="${cy}" r="${rExt}" fill="${color}" fill-opacity="0.92">
                    <title>${d.etiqueta}: ${Math.round(valor * 10) / 10} h (100 %)</title></circle>`;
                return;
            }

            const grande = (hasta - desde) > Math.PI ? 1 : 0;
            const [x1, y1] = punto(rExt, desde);
            const [x2, y2] = punto(rExt, hasta);
            const [x3, y3] = punto(rInt, hasta);
            const [x4, y4] = punto(rInt, desde);
            const path = `M ${fmt(x1)} ${fmt(y1)} A ${rExt} ${rExt} 0 ${grande} 1 ${fmt(x2)} ${fmt(y2)} `
                + `L ${fmt(x3)} ${fmt(y3)} A ${rInt} ${rInt} 0 ${grande} 0 ${fmt(x4)} ${fmt(y4)} Z`;
            porciones += `<path d="${path}" fill="${color}" fill-opacity="0.92" stroke="#fff" stroke-width="1">
                <title>${d.etiqueta}: ${Math.round(valor * 10) / 10} h (${pct.toFixed(1)} %)</title></path>`;
        });

        /* Agujero del donut (solo si hay más de una porción: en el anillo
           completo el centro ya lo tapa el círculo, pero se deja igual). */
        const agujero = `<circle cx="${cx}" cy="${cy}" r="${rInt - 0.5}" fill="#fff"/>`;
        const totalTexto = Math.round(total * 10) / 10;
        const centro = `<text class="chart-donut-total" x="${cx}" y="${cy - 2}">${totalTexto}</text>
            <text class="chart-donut-unit" x="${cx}" y="${cy + 12}">h totales</text>`;

        /* Leyenda a la derecha, con el % de cada porción. */
        const leyenda = filas.map((d, i) => {
            const valor = Number(d.valor) || 0;
            const color = d.color || CHART_PALETA[i % CHART_PALETA.length];
            const pct = total > 0 ? (valor / total) * 100 : 0;
            return `<li><i style="background:${color}"></i><span class="chart-leg-et">${d.etiqueta}</span><b>${pct.toFixed(0)}%</b></li>`;
        }).join("");

        return `<div class="chart-donut-wrap" role="img" aria-label="${op.aria || "Distribución porcentual"}">
            <svg class="chart-donut" viewBox="0 0 ${W} ${H}" preserveAspectRatio="xMidYMid meet">
                ${porciones}${agujero}${centro}
            </svg>
            <ul class="chart-leyenda chart-leyenda-donut">${leyenda}</ul>
        </div>`;
    }

    /* ----------------------------------------------------------------
       GRÁFICA 4. CURVA DE SECADO (Chart.js)
       Serie diaria del nivel de agua de un sumidero frente a su cota de
       control.

       datos: [{fecha, nivel|null, cota|null, comentario}]

       DECISIONES QUE NO SON OBVIAS:

       1. Eje X por DÍA, con `null` en los días sin medición y
          `spanGaps: false`. El hueco es un hueco de verdad: la línea se
          corta y no une dos lecturas lejanas como si fueran consecutivas.
          Una lectura aislada queda como punto suelto.
       2. La cota va en línea DISCONTINUA y se dibuja también a través de
          los huecos (no depende de que ese día haya medición). Si cambia de
          valor, el escalón se ve porque el dato se repite por fecha.
       3. NO se marca "exceso" cuando el nivel supera la cota: en Tabaco
          pasa los 224 días del histórico, y además sería un juicio
          operativo que no está definido.
       4. La escala Y se calcula con cuantiles, no con mínimo/máximo. En La
          Puente hay dos capturas con el signo cambiado (178.93 y 178.96
          frente a un rango normal de -182 a -185); con min/max el eje se
          estiraba 360 m y la curva quedaba plana. Esos valores no se
          dibujan: se avisa "N lectura(s) fuera de escala" y el dato real
          sigue en la tabla de detalle.
       ---------------------------------------------------------------- */
    const curvasGraficas = {};   // id de canvas -> instancia de Chart

    /* Rango Y de la curva de secado.

       MODO AUTOMÁTICO = MIN/MÁX REALES, sin exclusiones silenciosas.

       Antes se calculaba con cuantiles (primero 2 %–98 %, luego el criterio
       de rango intercuartílico). Los dos recortaban valores: con seis cotas
       y cinco lecturas el percentil caía DENTRO de la muestra y el valor más
       bajo quedaba fuera del eje, de ahí el aviso «5 de 6 lecturas visibles»
       sin que hubiera ningún dato atípico.

       Ahora el eje abarca TODOS los valores finitos del período —lecturas
       reales y objetivos, incluidos los objetivos futuros hasta diciembre—
       más un margen del 8 % arriba y abajo para que ningún punto quede
       pegado al borde. Si un valor es realmente anómalo (La Puente tiene una
       captura de −107,14 entre lecturas de −182 a −185) se ve, y el usuario
       puede acotarlo con el control manual de escala.

       Los valores originales NO se tocan: se dibujan tal como están en
       SharePoint. Los registros marcados por Operación se señalan aparte,
       con el aviso de revisión. */
    function limitesEjeCurva(datos) {
        const valores = [];
        (datos || []).forEach(f => {
            if (Number.isFinite(f.nivel)) valores.push(f.nivel);
            if (Number.isFinite(f.cota)) valores.push(f.cota);
        });
        if (!valores.length) return { min: 0, max: 1, vacio: true, datosMin: 0, datosMax: 1 };

        let min = Math.min.apply(null, valores);
        let max = Math.max.apply(null, valores);
        const datosMin = min;
        const datosMax = max;
        if (max === min) max = min + 1;
        const aire = (max - min) * 0.08;
        return {
            min: min - aire,
            max: max + aire,
            vacio: false,
            /* Extremos SIN margen: los necesita el control manual para no
               ofrecer un dominio que deje el gráfico sin datos. */
            datosMin: datosMin,
            datosMax: max === datosMin ? datosMin + 1 : datosMax
        };
    }

    /* Preferencias de escala vertical del gráfico de curvas.

       `auto`   -> el eje se recalcula con los datos del período visible.
       `manual` -> el usuario fijó mínimo y máximo (tiradores o campos).

       Se reinicia a `auto` cada vez que se repinta el panel por un cambio de
       tajo, de granularidad o de fechas: heredar un rango estrecho de otro
       período podría ocultar lecturas sin que el usuario lo notara. */
    const curvaEscala = { modo: "auto", min: null, max: null };

    function chartCurvaSecado(datos, opciones) {
        const op = opciones || {};

        /* ---------- GRANULARIDAD DE LA VISTA ----------
             dia    -> un punto por día, con huecos y marcas de aislada
             semana -> un punto por semana (promedio de las lecturas)
             mes    -> doce posiciones fijas (promedio de las lecturas)

           Se declara ARRIBA, antes de cualquier uso: `hayHueco` la necesita
           y el orden de las declaraciones `const` importa (usarla antes de
           su inicialización lanza "Cannot access 'esDia' before
           initialization").

           En Semana y Mes NO existe un «día intermedio»: cada punto ya es un
           agregado del grupo, así que los tramos punteados de hueco y las
           marcas verticales de medición aislada no aplican. La línea se une
           con normalidad entre grupos y el color pastel sigue comparando
           cada promedio con la cota. */
        const gran = op.granularidad || "dia";
        const esDia = gran === "dia";
        const pluralGrupo = gran === "mes" ? "meses" : (gran === "semana" ? "semanas" : "días");

        const filas = (datos || []).slice().sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
        if (!filas.length) {
            return `<div class="detalle-hueco hueco-curva">
                <i class="fas fa-chart-line"></i>
                <span>Sin datos de curva de secado</span>
                <span class="detalle-hueco-nota">El periodo seleccionado no tiene registros.</span>
            </div>`;
        }

        const rango = limitesEjeCurva(filas);
        if (rango.vacio) {
            /* Sin lecturas NI objetivo no hay nada que dibujar. Pero si hay
               objetivo (2027), `limitesEjeCurva` puede devolver vacío porque
               solo mira `nivel`; en ese caso se fuerza un rango a partir de
               las cotas para que la meta se vea. */
            const cotasSolas = filas.map(f => f.cota).filter(v => Number.isFinite(v));
            if (!cotasSolas.length) {
                return `<div class="detalle-hueco hueco-curva">
                    <i class="fas fa-chart-line"></i>
                    <span>Sin datos de curva de secado</span>
                    <span class="detalle-hueco-nota">El periodo no tiene lecturas ni cota registrada.</span>
                </div>`;
            }
            rango.min = Math.min.apply(null, cotasSolas) - 1;
            rango.max = Math.max.apply(null, cotasSolas) + 1;
            rango.datosMin = Math.min.apply(null, cotasSolas);
            rango.datosMax = Math.max.apply(null, cotasSolas);
            rango.vacio = false;
        }
        const min = rango.min;
        const max = rango.max;
        /* `fueraDeRango` ya NO puede dispararse en modo automático: el eje se
           calcula con el mínimo y el máximo reales del período más un margen.
           Se conserva como red de seguridad por si algún día la serie llegara
           con un valor fuera de los límites calculados. */
        const fueraDeRango = v => v < min || v > max;

        let fueraEscala = 0;
        const puntosNivel = filas.map(f => {
            if (!Number.isFinite(f.nivel)) return null;
            if (fueraDeRango(f.nivel)) { fueraEscala += 1; return null; }
            return f.nivel;
        });
        const puntosCota = filas.map(f => Number.isFinite(f.cota) ? f.cota : null);

        /* ---------- HUECOS: el estilo se decide TRAMO POR TRAMO ----------
           Un unico dataset azul dibuja toda la curva; el estilo de cada
           segmento lo decide `segment` de Chart.js (ver `pintarCurvaSecado`).

           Es importante que NO haya dos datasets (uno solido y otro
           punteado): con dos series, los rellenos pastel de verde/rojo
           seguian dibujandose sobre el tramo punteado y el hueco quedaba
           sombreado como si tuviera datos. Con `segment` el estilo cambia
           en el mismo trazo y el relleno se corta donde se corta el dato.

           `spanGaps: true` + valores null: la curva ATRAVIESA los dias sin
           lectura (el trazo no se parte en dos islas) pero cada tramo que
           cruza un hueco se pinta punteado. Los dias intermedios siguen en
           null: no hay marcador ni valor inventado, ni en la tabla ni en el
           tooltip.

           Ejemplo (Tabaco 7-12 sep: lecturas 7, 8, 9, 10, 12):
             7-8 · 8-9 · 9-10  -> continuo (los dos extremos medidos)
             10-12             -> punteado (el 11 no tiene lectura)

           El tramo punteado va en AMBAR, no en el azul de la serie: un trazo
           azul punteado se lee como "la misma curva" y el hueco pasa
           desapercibido. El ambar es el color de aviso de la paleta y deja
           claro de un vistazo que ahi FALTAN datos, sin confundirlo con el
           gris de la cota (que es una referencia, no un hueco). */

        /* ¿Hay algun hueco entre mediciones? Solo tiene sentido en la vista
           diaria: en Semana/Mes los puntos son promedios y no existen días
           intermedios que marcar. Con `hayHueco = false` la entrada «Sin
           medición» de la leyenda no aparece en esas vistas. */
        const indicesConDato = [];
        puntosNivel.forEach((v, i) => { if (v !== null) indicesConDato.push(i); });
        const hayHueco = esDia && indicesConDato.some((idx, k) =>
            k > 0 && idx - indicesConDato[k - 1] > 1);

        /* ---------- ¿ESTE TAJO TIENE COTA OBJETIVO? ----------
           `CONFIG.curvasSecado.tajosConCota` es la lista CERRADA de tajos con
           cota: Tabaco, La Puente, EWP y Comuneros. En cualquier otro tajo la
           cota no existe como concepto, asi que no se dibuja la linea, ni la
           leyenda, ni el sombreado, ni el campo del tooltip, ni la columna de
           la tabla. Tampoco se escribe "sin cota": el apartado desaparece.

           NOMENCLATURA: en pantalla se dice «Cota objetivo». El campo de
           SharePoint sigue llamandose `CotaControl` y no se toca.

           La decision la toma `montarCurvaSecado` y llega en
           `op.cotaAplica`. Aqui solo se confirma que HAYA un valor: si la
           cota esta pendiente (Comuneros), no se pinta una referencia en
           cero, que seria peor que no pintar nada. */
        const aplicaCota = !!op.cotaAplica
            && filas.some(f => Number.isFinite(f.cota));

        /* ---------- El objetivo NO se arrastra ----------
           Cada posición trae SU objetivo mensual (o null si ese mes no tiene
           meta definida). Antes se rellenaba hacia atrás con el último valor
           conocido —`ultimaCota`— para que un día con medición pero sin cota
           pudiera compararse; con objetivos mensuales eso AFIRMARÍA una meta
           que el proyecto no fijó (por ejemplo, prolongar la de diciembre
           sobre enero del año siguiente). La serie de objetivo se corta donde
           se acaban las metas declaradas y el relleno hace lo mismo. */

        const conLectura = filas.filter(f => Number.isFinite(f.nivel)).length;
        const sinLectura = filas.length - conLectura;
        const id = "curva-" + Math.random().toString(36).slice(2, 9);

        /* ---------- Nombre de la serie de objetivo ----------
           La unidad es `msnm` SOLO cuando la cota esta confirmada; si el
           valor llego marcado como no confirmado se usa `m`, que no afirma
           referencia vertical. Ese dato lo usan el tooltip y la tabla.

           La LEYENDA escribe únicamente el nombre, sin sufijos: el valor de
           cada período está en el tooltip y en la tabla, y el prefijo del
           gráfico ya dice «Curva de secado». */
        const cotaUnidad = op.cotaConfirmada === false ? "m" : "msnm";
        const nombreObjetivo = ((CONFIG.curvasSecado || {}).objetivosMensuales || {}).etiqueta
            || "Cota objetivo";
        const cotaTexto = "";

        /* ---------- Dos avisos que responden a preguntas distintas ----------
           1) FUERA DEL RANGO VISIBLE: el eje deja fuera alguna medicion.
              Depende de la ESCALA del periodo elegido, asi que cambia al
              mover las fechas. Se informa cuantas quedan visibles.
           2) PENDIENTES DE REVISION: el periodo contiene un registro que
              Operacion ya marco para revisar. NO depende de la escala: el
              punto puede estar perfectamente visible y aun asi se avisa,
              porque el problema es el DATO, no el dibujo.
           Se cuentan por separado y se pueden pulsar por separado. */
        const totalLecturas = filas.filter(f => Number.isFinite(f.nivel)).length;
        const visibles = puntosNivel.filter(v => v !== null).length;

        /* Conteo del periodo en una sola frase: "71 lecturas · 22 dias sin
           medicion". Antes eran dos elementos separados de la leyenda, y al
           plegarse cada uno por su cuenta el texto se partia. El plural se
           corrige para que "1 lecturas" no aparezca nunca.

           En Semana/Mes no se habla de dias sin medicion sino de grupos con
           lectura: ahí cada punto ya es un promedio del grupo, no un dia. */
        const conteoTexto = esDia
            ? `${conLectura} ${conLectura === 1 ? "lectura" : "lecturas"}`
                + " · "
                + `${sinLectura} ${sinLectura === 1 ? "día sin medición" : "días sin medición"}`
            : `${conLectura} de ${filas.length} ${pluralGrupo} con lectura`;

        const avisoEscala = fueraEscala
            ? `<button type="button" class="curva-aviso curva-aviso-escala" data-curva-aviso="escala"
                       title="El eje no incluye alguna lectura del periodo. Ábrelo para ver cuáles.">
                   <i class="fas fa-exclamation-triangle"></i>
                   <span>${visibles} de ${totalLecturas} lecturas visibles</span>
               </button>`
            : "";

        /* Registros en revision DENTRO del periodo visible. Se comparan por
           tajo + fecha + valor observado (con tolerancia de centesima). */
        const tajoClave = claveTajo(op.tajo || "");
        const enRevision = filas.filter(f => {
            if (!Number.isFinite(f.nivel)) return false;
            return (CONFIG.curvasSecado.lecturasEnRevision || []).some(r =>
                claveTajo(r.tajo) === tajoClave
                && r.fecha === f.fecha
                && Math.abs(Number(r.valorObservado) - f.nivel) < 0.005
            );
        });
        const avisoRevision = enRevision.length
            ? `<button type="button" class="curva-aviso curva-aviso-revision" data-curva-aviso="revision"
                       title="Registros identificados para revisar. Ábrelo para ver fecha y valor original.">
                   <i class="fas fa-flag"></i>
                   <span>${enRevision.length} lectura(s) pendiente(s) de revisión</span>
               </button>`
            : "";

        /* La serie viaja en el propio canvas: pintarCurvaSecado la dibuja
           después, cuando el nodo ya está en el DOM y Chart.js puede medir
           su contenedor. */
        const serie = {
            etiquetas: filas.map(f => f.fecha),
            nivel: puntosNivel,
            cota: puntosCota,
            /* Marca por posición: el valor de `cota` viene de un ancla mensual
               ORIGINAL o de una interpolación lineal. El tooltip y los puntos
               de la curva lo usan para no presentar una meta deducida como si
               fuera el valor declarado del proyecto. */
            cotaInterpolada: filas.map(f => !!f.cotaInterpolada),
            /* Nombre visible de la serie de objetivo (proyecto FYB27). */
            nombreObjetivo: nombreObjetivo,
            /* Datos del grupo (rango de fechas, nº de MUESTRAS VÁLIDAS y su
               suma) para el tooltip de las vistas Semana y Mes. `lecturas`
               es el DENOMINADOR real del promedio: no cuenta días sin
               medición, ni vacíos, ni valores no numéricos. */
            info: filas.map(f => ({
                rango: f.rango || "",
                lecturas: Number.isFinite(f.lecturas) ? f.lecturas : (esDia ? 1 : 0),
                suma: Number.isFinite(f.suma) ? f.suma : null
            })),
            /* Granularidad: la necesita pintarCurvaSecado para decidir si hay
               tramos punteados y marcas de medición aislada. */
            granularidad: gran,
            /* Objetivo por posición, SIN arrastre. La comparación del relleno
               y la marca de aislamiento usan exactamente el mismo vector que
               dibuja la línea de objetivo, de modo que el color nunca
               contradice a la meta visible. */
            cotaRef: puntosCota,
            min: min,
            max: max,
            /* Extremos SIN margen: el control manual los usa para saber hasta
               dónde puede llegar sin dejar el gráfico vacío. */
            datosMin: rango.datosMin,
            datosMax: rango.datosMax,
            /* Unidad visible de las cotas. `msnm` cuando la cota esta
               confirmada; `m` cuando no lo esta. La usan el tooltip y la
               tabla, que se pintan despuÉs y reciben solo la serie. */
            unidad: cotaUnidad,
            cotaConfirmada: op.cotaConfirmada !== false,
            /* Para los avisos: fechas fuera del eje y registros a revisar. */
            fueraEscala: filas
                .filter(f => Number.isFinite(f.nivel) && fueraDeRango(f.nivel))
                .map(f => ({ fecha: f.fecha, nivel: f.nivel })),
            revision: enRevision.map(f => ({ fecha: f.fecha, nivel: f.nivel })),
            totalLecturas: totalLecturas
        };

        /* ---------- Leyenda del relleno ----------
           El color no se explica solo: verde y rojo sin etiqueta se leen
           como "bien/mal" cuando en realidad significan "por debajo / por
           encima de la cota objetivo". Solo se muestran los rellenos que
           existen en este periodo.

           DEFINICION VIGENTE (sustituye la anterior):
             registrada < objetivo -> VERDE (lectura mas negativa, mas profunda)
             registrada > objetivo -> ROJO  (lectura mayor, hacia cero)
             registrada = objetivo -> en la cota, sin area
           La comparacion es NUMERICA con los valores originales de
           SharePoint, sin transformarlos. */
        /* ---------- Leyenda del relleno, EN LA MISMA LÍNEA ----------
           Verde y rojo no significan «bien/mal»: significan **por debajo** y
           **por encima** de la cota objetivo. Sin el texto, el color se lee
           como un juicio operativo que el proyecto no ha definido.

           Se muestran SOLO los rellenos que existen en este período: si en el
           rango visible no hay ningún tramo verde, la muestra verde sobra. Se
           evalúa con los valores ORIGINALES de SharePoint, sin transformarlos,
           usando la misma comparación que `pluginRelleno` —así la leyenda no
           puede contradecir al área dibujada.

           Va dentro de `.curva-pie` para compartir línea con «Cota registrada»
           y «Cota objetivo», que es donde el usuario espera leerla. */
        let hayRellenoVerde = false;
        let hayRellenoRojo = false;
        filas.forEach(f => {
            if (!Number.isFinite(f.nivel) || !Number.isFinite(f.cota)) return;
            if (f.nivel < f.cota) hayRellenoVerde = true;
            else if (f.nivel > f.cota) hayRellenoRojo = true;
        });

        const muestraRelleno = (clase, texto) => `<span class="curva-leyenda curva-relleno-item">
            <span class="curva-relleno-muestra ${clase}" aria-hidden="true"></span>
            <span class="curva-leyenda-texto">${texto}</span>
        </span>`;

        const leyendaRelleno = !aplicaCota
            ? ""
            : (hayRellenoVerde || hayRellenoRojo)
                ? `<span class="curva-sep" aria-hidden="true">·</span>`
                    + (hayRellenoVerde
                        ? muestraRelleno("curva-relleno-verde", "Bajo la cota objetivo")
                        : "")
                    + (hayRellenoVerde && hayRellenoRojo ? `<span class="curva-sep" aria-hidden="true">·</span>` : "")
                    + (hayRellenoRojo
                        ? muestraRelleno("curva-relleno-rojo", "Sobre la cota objetivo")
                        : "")
                : "";

        return `<figure class="curva-wrap" role="img"
            aria-label="${escaparAtributo(op.aria || (aplicaCota
                ? "Curva de secado: cota registrada y cota objetivo"
                : "Curva de secado: cota registrada"))}">
            <div class="curva-plano">
                <div class="curva-canvas-caja"><canvas id="${id}"
                    data-curva-canvas="${escaparAtributo(JSON.stringify(Object.assign({}, serie, { aplicarCota: aplicaCota })))}"></canvas></div>
                <!-- CONTROL DE ESCALA VERTICAL. Va al costado del lienzo y
                     solo actúa sobre el eje Y: el eje X y sus fechas siguen
                     gobernados por Desde/Hasta. -->
                <div class="curva-escala" data-curva-escala>
                    <div class="curva-escala-modo" role="group" aria-label="Modo de escala vertical">
                        <button type="button" class="curva-escala-btn is-active"
                                data-curva-escala-modo="auto" aria-pressed="true">Auto</button>
                        <button type="button" class="curva-escala-btn"
                                data-curva-escala-modo="manual" aria-pressed="false">Manual</button>
                    </div>
                    <div class="curva-escala-riel" data-curva-escala-riel>
                        <div class="curva-escala-pista" aria-hidden="true"></div>
                        <div class="curva-escala-rango" data-curva-escala-rango aria-hidden="true"></div>
                        <button type="button" class="curva-escala-tirador" data-curva-escala-tirador="max"
                                aria-label="Ajustar límite superior"></button>
                        <button type="button" class="curva-escala-tirador" data-curva-escala-tirador="min"
                                aria-label="Ajustar límite inferior"></button>
                    </div>
                    <div class="curva-escala-campos">
                        <label class="curva-escala-campo">
                            <span>Máx</span>
                            <input type="number" step="0.1" data-curva-escala-valor="max" aria-label="Límite superior en msnm">
                        </label>
                        <label class="curva-escala-campo">
                            <span>Mín</span>
                            <input type="number" step="0.1" data-curva-escala-valor="min" aria-label="Límite inferior en msnm">
                        </label>
                    </div>
                </div>
            </div>
            <figcaption class="curva-pie">
                <span class="curva-leyenda curva-leyenda-nivel">
                    <svg class="curva-muestra" viewBox="0 0 22 12" aria-hidden="true" focusable="false">
                        <line x1="1" y1="6" x2="21" y2="6" stroke="#00649E" stroke-width="2" stroke-linecap="round"/>
                        <circle cx="11" cy="6" r="2.7" fill="#fff" stroke="#00649E" stroke-width="1.7"/>
                    </svg>
                    <span class="curva-leyenda-texto">Cota registrada (msnm)</span>
                </span>
                ${aplicaCota ? `<span class="curva-sep" aria-hidden="true">·</span>
                <span class="curva-leyenda curva-leyenda-cota">
                    <svg class="curva-muestra curva-muestra-cota" viewBox="0 0 16 12" aria-hidden="true" focusable="false">
                        <line x1="1" y1="6" x2="15" y2="6" stroke="#9aa3ab" stroke-width="2" stroke-linecap="round"/>
                    </svg>
                    <span class="curva-leyenda-texto">${escaparAtributo(nombreObjetivo)}${escaparAtributo(cotaTexto)}</span>
                </span>
                ${leyendaRelleno}
                <span class="curva-sep" aria-hidden="true">·</span>` : ""}
                ${hayHueco ? `<span class="curva-leyenda curva-leyenda-hueco">
                    <svg class="curva-muestra curva-muestra-hueco" viewBox="0 0 22 12" aria-hidden="true" focusable="false">
                        <line x1="1" y1="6" x2="21" y2="6" stroke="#C08A2E" stroke-width="1.8"
                              stroke-linecap="round" stroke-dasharray="3 3"/>
                    </svg>
                    <span class="curva-leyenda-texto">Sin medición</span>
                </span>
                <span class="curva-sep" aria-hidden="true">·</span>` : ""}
                <!-- El conteo viaja como UN solo bloque: en pantallas
                     angostas se va entero a la segunda fila en vez de
                     partir "71 lecturas" y "22 dias" en dos lineas. -->
                <span class="curva-conteo">${conteoTexto}</span>
                ${avisoEscala}
                ${avisoRevision}
            </figcaption>
        </figure>`;
    }

    /* Dibuja el canvas que dejó `chartCurvaSecado`. Se llama después de
       insertar el HTML: Chart.js necesita el nodo montado para medir su
       contenedor. */
    function pintarCurvaSecado(raiz) {
        if (!raiz) return;
        const canvas = raiz.querySelector("[data-curva-canvas]");
        if (!canvas) return;
        if (typeof Chart === "undefined") {
            const caja = canvas.parentNode;
            if (caja) {
                caja.innerHTML = `<div class="detalle-hueco hueco-curva">
                    <i class="fas fa-exclamation-triangle"></i>
                    <span>No se pudo dibujar la curva</span>
                    <span class="detalle-hueco-nota">Chart.js no está cargado (lib/chartjs/chart.umd.min.js).</span>
                </div>`;
            }
            return;
        }

        let serie;
        try { serie = JSON.parse(canvas.getAttribute("data-curva-canvas") || "null"); }
        catch (e) { serie = null; }
        if (!serie) return;

        /* Granularidad de la vista. Llega dentro de la serie porque el canvas
           es lo unico que sobrevive entre chartCurvaSecado y este pintor. */
        const gran = serie.granularidad || "dia";
        const esDia = gran === "dia";
        const filasInfo = Array.isArray(serie.info) ? serie.info : [];

        /* ---------- ESCALA VERTICAL ----------
           `serie.min` / `serie.max` son el rango AUTOMÁTICO del período
           (mín/máx reales + 8 % de margen, sin exclusiones por cuantiles).
           El control manual puede sustituirlo, pero no altera ni los datos ni
           el eje X: solo cambia la ventana vertical que se dibuja. */
        const rangoAuto = { min: serie.min, max: serie.max }; 
        let escalaActiva = { min: rangoAuto.min, max: rangoAuto.max };

        /* Extremos del dominio del control manual: el rango automático
           ampliado, para que nunca se pueda dejar fuera de juego el propio
           rango de referencia al arrastrar los tiradores. */
        const dominio = (() => {
            const min = Number.isFinite(serie.datosMin) ? serie.datosMin : rangoAuto.min;
            const max = Number.isFinite(serie.datosMax) ? serie.datosMax : rangoAuto.max;
            const aire = Math.max((max - min) * 0.6, 1);
            return { min: min - aire, max: max + aire };
        })();

        /* NOTA: aquí había un conteo `contarFuera` que alimentaba el aviso
           «N lecturas fuera del rango visible» bajo el riel. El usuario lo
           eliminó: al mover la escala para inspeccionar un tramo concreto,
           el aviso aparecía en cada arrastre y estorbaba más de lo que
           informaba. Los datos NO se eliminan al recortar el eje —siguen
           completos en la tabla— así que el aviso era redundante. */

        /* Una instancia por canvas: sin destruir la anterior, Chart.js deja
           el listener de resize vivo y la memoria crece al cambiar de tajo. */
        const clave = canvas.id;
        if (curvasGraficas[clave]) {
            try { curvasGraficas[clave].destroy(); } catch (e) { /* ya destruida */ }
            delete curvasGraficas[clave];
        }

        const estilo = getComputedStyle(document.documentElement);
        const colorNivel = (estilo.getPropertyValue("--color-secondary") || "").trim() || "#00649E";
        const nombresMes = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
        const etiquetaFecha = iso => {
            const p = String(iso).split("-");
            if (p.length !== 3) return iso;
            return Number(p[2]) + " " + (nombresMes[Number(p[1]) - 1] || "");
        };

        /* Cada vez que se redibuja se RECALCULA el ancho: la nueva
           distribucion del panel (curva a todo el ancho restante) puede
           cambiar entre aperturas y el numero de etiquetas del eje debe
           seguir ajustandose al espacio real. */
        const ancho = canvas.parentNode ? canvas.parentNode.clientWidth : 0;
        /* Menos etiquetas antes que fuente mas pequena: apretar las fechas a
           9 px es lo que las vuelve ilegibles. 96 px por etiqueta deja aire
           suficiente para "28 sep".

           EXCEPCIÓN · vista Mes: son doce nombres de mes de tres letras, no
           fechas. Doce etiquetas cortas caben siempre (≈50 px por etiqueta en
           el panel real), y saltarse una hacía desaparecer DICIEMBRE del eje,
           que es justo el mes que el usuario quiere ver para comprobar la
           proyección. En Mes se muestran las doce. */
        const mostrarCada = gran === "mes"
            ? 1
            : Math.max(1, Math.ceil(serie.etiquetas.length / Math.max(4, Math.floor(Math.max(ancho, 320) / 96))));

        /* ---------- Sombreado entre la cota y las mediciones ----------
           El color depende de la comparacion NUMERICA entre el nivel
           registrado y la cota, con los valores originales (incluido el
           signo). El eje Y es convencional (mayores arriba), asi que:

             nivel < cota  ->  la muestra queda DEBAJO de la linea de control
                               (Tabaco: -182 frente a -180)  -> VERDE
             nivel > cota  ->  queda ENCIMA
                               (Tabaco: -174 frente a -180)  -> ROJO
             nivel = cota  ->  no hay area que rellenar

           ANTES esto se resolvía con dos datasets auxiliares (`fill: 0`
           contra la cota). Ese enfoque tenía tres defectos que el usuario
           reportó: las dos áreas se superponían en los tramos de cruce, el
           cambio de color no caía en el punto exacto de intersección y las
           series auxiliares aparecían en el tooltip.

           AHORA el área la pinta un plugin sobre el MISMO lienzo:

             - recorre los tramos entre posiciones CONSECUTIVAS y solo pinta
               si las dos tienen lectura y las dos tienen objetivo (así no
               se rellena nunca después del último dato real);
             - calcula por interpolación lineal el punto donde `nivel − cota`
               cambia de signo, y CORTA ahí: cada mitad se pinta con su color;
             - al compartir el vértice del cruce, las dos áreas se tocan pero
               no se solapan.

           El resultado no crea datasets: la leyenda y el tooltip quedan
           limpios y el relleno no puede desincronizarse de las líneas. */
        const cotaRef = serie.cotaRef || serie.cota || [];
        /* Un poco más de opacidad que antes (0,16 / 0,14): con curvas muy
           próximas —EWP llega a separarse 0,3 m con un eje de 9 m— el área
           quedaba casi invisible. Sigue siendo un tono pastel que no compite
           con las líneas. */
        const VERDE_RELLENO = "rgba(48, 144, 58, 0.24)";
        const ROJO_RELLENO = "rgba(188, 61, 23, 0.22)";

        const pluginRelleno = {
            id: "rellenoCruce",
            beforeDatasetsDraw(chart) {
                if (!serie.aplicarCota) return;
                const xEscala = chart.scales.x;
                const yEscala = chart.scales.y;
                if (!xEscala || !yEscala) return;
                const ctx = chart.ctx;
                const nivel = serie.nivel;
                const cota = cotaRef;

                /* Posición X de un punto fraccionario del eje (p = índice
                   real; los extremos de un sub-tramo caen entre dos
                   posiciones). Se interpola entre las dos vecinas para no
                   depender de cómo trata CategoryScale los decimales. */
                const xp = p => {
                    const i0 = Math.floor(p);
                    const i1 = Math.min(i0 + 1, nivel.length - 1);
                    const xa = xEscala.getPixelForValue(i0);
                    if (i0 === i1) return xa;
                    const xb = xEscala.getPixelForValue(i1);
                    return xa + (xb - xa) * (p - i0);
                };

                /* 1) Sub-tramos con signo constante. Cada segmento se parte
                      en el cruce (si lo hay) para que el color cambie ahí.

                      REQUISITO: los DOS extremos deben tener lectura. Para la
                      cota basta con que exista en el tramo — se toma el valor
                      de cada extremo y, si a uno le falta (`null`), se usa el
                      del otro extremo porque la meta mensual es constante
                      dentro del mes y no hay ninguna lectura que comparar en
                      el punto vacío.

                      Antes se exigía `Number.isFinite(c0) && Number.isFinite(c1)`
                      y eso CORTABA el relleno en el último tramo con lectura:
                      el mes siguiente ya no tiene meta si queda fuera de la
                      tabla FYB27, así que la última área comparable
                      desaparecía. */
                const tramos = [];
                for (let i = 0; i < nivel.length - 1; i += 1) {
                    const v0 = nivel[i], v1 = nivel[i + 1];
                    if (!Number.isFinite(v0) || !Number.isFinite(v1)) continue;
                    let c0 = cota[i];
                    let c1 = cota[i + 1];
                    if (!Number.isFinite(c0) && !Number.isFinite(c1)) continue;
                    if (!Number.isFinite(c0)) c0 = c1;
                    if (!Number.isFinite(c1)) c1 = c0;
                    const d0 = v0 - c0;
                    const d1 = v1 - c1;
                    if (d0 === 0 && d1 === 0) continue;
                    const cortes = [{ u: 0, d: d0 }];
                    if (d0 * d1 < 0) cortes.push({ u: d0 / (d0 - d1), d: 0 });
                    cortes.push({ u: 1, d: d1 });
                    for (let k = 0; k < cortes.length - 1; k += 1) {
                        const a = cortes[k];
                        const b = cortes[k + 1];
                        if (!(b.u > a.u)) continue;
                        const medio = (a.u + b.u) / 2;
                        const dMedio = d0 + (d1 - d0) * medio;
                        if (Math.abs(dMedio) < 1e-9) continue;
                        tramos.push({
                            p0: i + a.u,
                            p1: i + b.u,
                            i, u0: a.u, u1: b.u,
                            v0, v1, c0, c1,
                            signo: dMedio < 0 ? -1 : 1
                        });
                    }
                }
                if (!tramos.length) return;

                /* 2) Se agrupan los sub-tramos contiguos del mismo signo en
                      una sola figura: pintar cuadro a cuadro dejaría costuras
                      visibles entre segmentos. */
                const figura = (run) => {
                    const puntos = [];
                    run.forEach((t, k) => {
                        const us = k === 0 ? [t.u0, t.u1] : [t.u1];
                        us.forEach(u => {
                            puntos.push({
                                p: t.i + u,
                                nivel: t.v0 + (t.v1 - t.v0) * u,
                                cota: t.c0 + (t.c1 - t.c0) * u
                            });
                        });
                    });
                    if (puntos.length < 2) return;
                    ctx.beginPath();
                    puntos.forEach((pt, k) => {
                        const px = xp(pt.p);
                        const py = yEscala.getPixelForValue(pt.nivel);
                        if (k === 0) ctx.moveTo(px, py);
                        else ctx.lineTo(px, py);
                    });
                    for (let k = puntos.length - 1; k >= 0; k -= 1) {
                        ctx.lineTo(xp(puntos[k].p), yEscala.getPixelForValue(puntos[k].cota));
                    }
                    ctx.closePath();
                    ctx.fillStyle = run[0].signo < 0 ? VERDE_RELLENO : ROJO_RELLENO;
                    ctx.fill();
                };

                ctx.save();
                let run = [];
                tramos.forEach(t => {
                    const ultimo = run[run.length - 1];
                    const contiguo = ultimo
                        && ultimo.signo === t.signo
                        && Math.abs(t.p0 - ultimo.p1) < 1e-6;
                    if (contiguo) { run.push(t); return; }
                    if (run.length) figura(run);
                    run = [t];
                });
                if (run.length) figura(run);
                ctx.restore();
            }
        };

        /* Sin datasets auxiliares: solo la meta y la curva medida. */
        const series = [];
        if (serie.aplicarCota) {
            series.push({
                label: serie.nombreObjetivo || "Cota objetivo",
                data: serie.cota,
                borderColor: "#9aa3ab",
                borderWidth: 1.8,
                /* SÓLIDA, NO DISCONTINUA.
                   Antes el objetivo iba punteado para marcar que no es una
                   medición. Al volverse una curva continua con valores
                   interpolados, el punteado se leía como «hueco de datos» y se
                   confundía con el ámbar de los días sin medición. La línea
                   sólida gris la distingue de la curva azul de medición, que es
                   la que lleva puntos y color propio. */
                borderDash: [],
                /* UN PUNTO EN CADA ANCLA MENSUAL, y un punto también allí
                   donde el objetivo es interpolado y NO hay muestra real.

                   En Mes cada posición ES un ancla, así que se marca siempre.
                   En Día y Semana un punto por posición taparía la curva: solo
                   se marca donde falta la medición, que es justo el hueco que
                   el usuario quiere ver cubierto por la meta. */
                pointRadius: ctx => {
                    const i = ctx.dataIndex;
                    if (gran === "mes") return 2.2;
                    const sinMuestra = serie.nivel[i] === null || serie.nivel[i] === undefined;
                    return sinMuestra ? 2.2 : 0;
                },
                pointHoverRadius: gran === "mes" ? 3.4 : 4,
                pointBackgroundColor: "#fff",
                pointBorderColor: "#9aa3ab",
                pointBorderWidth: 1.4,
                fill: false,
                /* ---------- RECTA CONTINUA, SIN ESCALÓN ----------
                   Las tres vistas (Día, Semana, Mes) dibujan el MISMO modelo:
                   anclas en el día 1 de cada mes con meta declarada y rectas
                   entre ellas. `stepped` se elimina también en Día, porque el
                   salto vertical en la frontera de mes era justo lo que el
                   usuario rechazó.

                   `tension: 0` mantiene los segmentos rectos: nada de curvas
                   suavizadas que insinúen metas que el proyecto no fijó. */
                stepped: false,
                tension: 0,
                /* Sin arrastre más allá del último ancla declarada. Dentro del
                   rango del proyecto no hay huecos: la curva es continua. */
                spanGaps: false
            });
        }

        series.push({
            label: "Cota registrada",
            data: serie.nivel,
            borderColor: colorNivel,
            backgroundColor: colorNivel,
            borderWidth: 2,
            pointRadius: ctx => (ctx.raw === null || ctx.raw === undefined) ? 0 : 2.6,
            pointHoverRadius: 4,
            pointBackgroundColor: "#fff",
            pointBorderColor: colorNivel,
            pointBorderWidth: 1.7,
            fill: false,
            tension: 0,
            /* La curva atraviesa los dias sin lectura en lugar de partirse en
               islas. El estilo del tramo lo decide `segment`, no este flag. */
            spanGaps: true,
            /* ---------- CONTINUO O PUNTEADO, TRAMO POR TRAMO ----------
               Chart.js llama a `segment` una vez por SEGMENTO (par de puntos
               consecutivos en el eje), no por dataset. `ctx.p0` y `ctx.p1`
               son los extremos de ESE tramo, asi que la decision es local:

                 p0 medido y p1 medido  -> continuo (linea normal)
                 cualquier extremo null -> punteado (cruza un hueco)

               `skip` vale true cuando el punto es null. Al devolver
               `undefined` el segmento usa el estilo del dataset, que es
               justo la linea azul continua de siempre.

               Con esto, si la lectura vuelve, el tramo SIGUIENTE ya es
               continuo otra vez: no hace falta recalcular nada ni duplicar
               la serie. Y como el relleno pastel se ancla a los puntos con
               dato, el tramo punteado queda sin sombreado. */
            segment: {
                /* AMBAR para el tramo sin medicion. Solo en la vista DIARIA:
                   en Semana/Mes no hay dias intermedios que cruzar y la
                   linea debe unirse con normalidad entre grupos. */
                borderColor: ctx => (esDia && (ctx.p0.skip || ctx.p1.skip)) ? "#C08A2E" : undefined,
                borderDash: ctx => (esDia && (ctx.p0.skip || ctx.p1.skip)) ? [3, 3] : undefined,
                /* Un poco mas fino que la linea medida: el trazo con datos
                   sigue siendo el protagonista. */
                borderWidth: ctx => (esDia && (ctx.p0.skip || ctx.p1.skip)) ? 1.6 : undefined
            }
        });

        /* ---------- MARCA VERTICAL DE UNA MEDICION AISLADA ----------
           Una muestra rodeada de dias sin lectura (o sola en el periodo, o
           en un extremo cuyo unico vecino visible esta vacio) queda como un
           punto suelto entre dos tramos punteados. Sin ninguna referencia
           vertical es dificil ver que ese dia SI hubo medicion.

           El plugin dibuja, SOLO en la fecha de esa muestra, una linea
           vertical fina desde la cota hasta el punto azul:
             - VERDE si el nivel es INFERIOR a la cota (mas negativo)
             - ROJO  si el nivel es SUPERIOR a la cota (hacia cero)
           Es la misma comparacion numerica que el sombreado pastel, asi que
           el color de la marca nunca contradice el del area.

           Se dibuja en el lienzo y no como dataset porque un dataset con
           `fill` extenderia el relleno a los dias vecinos, que es justo lo
           que hay que evitar: la marca ocupa UNA sola fecha. */
        const marcasAisladas = (() => {
            /* Solo en la vista diaria: en Semana/Mes cada punto es un
               promedio del grupo y no existe «ese día hubo medición». */
            if (!esDia || !serie.aplicarCota) return [];
            const ref = serie.cotaRef || serie.cota || [];
            const out = [];
            serie.nivel.forEach((valor, i) => {
                if (valor === null || valor === undefined) return;
                const cota = ref[i];
                if (cota === null || cota === undefined) return;
                const vecinoIzq = i > 0 && serie.nivel[i - 1] !== null && serie.nivel[i - 1] !== undefined;
                const vecinoDer = i < serie.nivel.length - 1 && serie.nivel[i + 1] !== null && serie.nivel[i + 1] !== undefined;
                /* Aislada = ninguno de sus vecinos visibles tiene lectura.
                   Cubre tambien la unica muestra del periodo y los extremos
                   cuyo unico vecino esta vacio. */
                if (vecinoIzq || vecinoDer) return;
                /* Verde cuando la lectura es INFERIOR a la cota. */
                out.push({ indice: i, cota: cota, nivel: valor, inferior: valor < cota });
            });
            return out;
        })();

        const pluginMarcas = {
            id: "marcasAisladas",
            afterDatasetsDraw(chart) {
                if (!marcasAisladas.length) return;
                const ctx = chart.ctx;
                const x = chart.scales.x;
                const y = chart.scales.y;
                if (!x || !y) return;
                ctx.save();
                marcasAisladas.forEach(m => {
                    const px = x.getPixelForValue(m.indice);
                    const yCota = y.getPixelForValue(m.cota);
                    const yPunto = y.getPixelForValue(m.nivel);
                    if (!Number.isFinite(px) || !Number.isFinite(yPunto)) return;
                    ctx.beginPath();
                    /* PASTEL, igual que el sombreado pastel del area.
                       El tono es el MISMO de las series de relleno
                       (su valor en `rgba`), no el color solido del estado:
                       una linea saturada competia con la curva azul y con
                       los mismos colores de la paleta usados para estados
                       operativos. Al rebajarle la opacidad queda como parte
                       del area, no como un elemento nuevo. */
                    ctx.strokeStyle = m.inferior ? "rgba(48, 144, 58, 0.55)" : "rgba(188, 61, 23, 0.55)";
                    ctx.lineWidth = 1.5;
                    ctx.setLineDash([]);
                    ctx.moveTo(px, yCota);
                    ctx.lineTo(px, yPunto);
                    ctx.stroke();
                });
                ctx.restore();
            }
        };

        curvasGraficas[clave] = new Chart(canvas.getContext("2d"), {
            type: "line",
            data: {
                labels: serie.etiquetas,
                datasets: series
            },
            plugins: [pluginMarcas, pluginRelleno],
            options: {
                responsive: true,
                maintainAspectRatio: false,
                animation: false,
                /* NITIDEZ. Chart.js ajusta el lienzo interno a su tamano en
                   pantalla por el devicePixelRatio. Con dpr 1 (o con el
                   navegador al 100 % en una pantalla escalada) el canvas se
                   dibuja 1:1 y los textos de 10 px salen borrosos. Forzar un
                   minimo de 2x lo sobremuestrea: el CSS sigue midiendo lo
                   mismo, solo hay mas pixeles dentro. */
                devicePixelRatio: Math.max(2, window.devicePixelRatio || 1),
                resizeDelay: 120,
                interaction: { mode: "index", intersect: false },
                layout: { padding: { top: 4, right: 6, bottom: 0, left: 0 } },
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        /* El globo muestra SOLO cuatro cosas: período,
                           cantidad de lecturas, cota registrada y cota
                           objetivo. Ya no hay datasets de relleno que
                           ocultar (el área la pinta `pluginRelleno` sobre el
                           lienzo), pero el filtro se conserva como red de
                           seguridad por si algún día vuelve una serie
                           auxiliar. */
                        filter: item => item.dataset.label === "Cota registrada"
                            || item.dataset.label === (serie.nombreObjetivo || "Cota objetivo"),
                        callbacks: {
                            /* Título del globo: en Semana/Mes se añade el
                               número de MUESTRAS VÁLIDAS que forman el
                               promedio (no el número de filas ni de días del
                               calendario), para que el valor no parezca una
                               medición aislada y el usuario pueda auditar el
                               cálculo que ve en la gráfica. */
                            title: items => {
                                if (!items.length) return "";
                                const i = items[0].dataIndex;
                                const fila = filasInfo[i] || {};
                                /* En Mes el eje X es una categoría («sep»):
                                   el título se completa con el año para que
                                   el globo se lea solo, sin recurrir al eje. */
                                if (!esDia && gran === "mes") {
                                    const p = String(serie.etiquetas[i]).split("-");
                                    const nombre = nombresMes[Number(p[1]) - 1] || "";
                                    const n = Number(fila.lecturas) || 0;
                                    return nombre + " " + p[0] + " · "
                                        + (n ? n + (n === 1 ? " muestra" : " muestras") : "sin muestras");
                                }
                                const base = esDia
                                    ? serie.etiquetas[i]
                                    : (fila.rango || serie.etiquetas[i]);
                                if (esDia) return base;
                                const n = Number(fila.lecturas) || 0;
                                return base + " · "
                                    + (n ? n + (n === 1 ? " muestra" : " muestras") : "sin muestras");
                            },
                            label: ctx => {
                                const unidad = serie.unidad || "m";
                                /* Día sin medición: se dice explícitamente, no
                                   se omite la línea. Un hueco de varios días
                                   debe seguir mostrando sus fechas y la
                                   palabra «Sin lectura», igual que la tabla. */
                                if (ctx.dataset.label === "Cota registrada") {
                                    if (ctx.raw === null || ctx.raw === undefined) {
                                        /* En Semana/Mes el `null` significa
                                           «ninguna muestra válida en el grupo»,
                                           no «ese día no hubo lectura». La
                                           distinción importa: el hueco diario es
                                           un dato esperado, la ausencia de
                                           muestras en un mes es una carencia. */
                                        return esDia
                                            ? "Sin lectura"
                                            : "Sin muestras válidas en el período";
                                    }
                                    const etiquetaNivel = esDia
                                        ? "Cota registrada"
                                        : "Cota registrada (promedio)";
                                    const linea = etiquetaNivel + ": "
                                        + Number(ctx.raw).toFixed(2) + " " + unidad;
                                    /* En Semana/Mes se añade el detalle del
                                       cálculo: suma / nº de muestras. El
                                       denominador son las MUESTRAS VÁLIDAS,
                                       nunca los días del calendario. Así el
                                       usuario puede auditar el promedio que
                                       dibuja la gráfica. */
                                    if (!esDia) {
                                        const fila = filasInfo[ctx.dataIndex] || {};
                                        const n = Number(fila.lecturas) || 0;
                                        const suma = Number(fila.suma);
                                        if (n && Number.isFinite(suma)) {
                                            return [linea,
                                                `  ${n} ${n === 1 ? "muestra" : "muestras"} · suma `
                                                + suma.toFixed(2) + " " + unidad + " ÷ " + n];
                                        }
                                    }
                                    return linea;
                                }
                                /* Serie de objetivo: se muestra el valor de
                                   ESE período, no el antiguo valor fijo. Si
                                   el período no tiene meta declarada se dice,
                                   en lugar de arrastrar la del mes anterior. */
                                if (ctx.raw === null || ctx.raw === undefined) {
                                    return "Cota objetivo: sin objetivo definido";
                                }
                                /* Se distingue una meta MENSUAL declarada de un
                                   valor DEDUCIDO por interpolación lineal. Sin
                                   esta marca, la línea continua sugeriría que el
                                   proyecto fijó esa cota para esa fecha. */
                                const interpolado = !!(serie.cotaInterpolada
                                    && serie.cotaInterpolada[ctx.dataIndex]);
                                return "Cota objetivo"
                                    + (interpolado ? " (interpolada)" : "")
                                    + ": " + Number(ctx.raw).toFixed(2) + " " + unidad;
                            }
                        }
                    }
                },
                scales: {
                    x: {
                        grid: { display: false },
                        ticks: {
                            autoSkip: false,
                            maxRotation: 0,
                            font: { size: 10 },
                            color: "#8a939b",
                            callback: function (valor, indice) {
                                if (indice % mostrarCada !== 0) return "";
                                /* En Mes el eje es el año: se escribe el
                                   NOMBRE DEL MES, no la fecha. «1 jun» obliga a
                                   leer el día (que siempre es 1) y hace más
                                   larga la etiqueta sin aportar nada. */
                                if (gran === "mes") {
                                    const p = String(this.getLabelForValue(valor)).split("-");
                                    return nombresMes[Number(p[1]) - 1] || "";
                                }
                                return etiquetaFecha(this.getLabelForValue(valor));
                            }
                        }
                    },
                    y: {
                        min: escalaActiva.min,
                        max: escalaActiva.max,
                        /* EJE Y CONVENCIONAL (definición vigente del cliente).
                           Valores MAYORES y cercanos a cero arriba; valores
                           mas negativos abajo. Es la lectura de una cota: el
                           borde del banco (cerca de 0) queda arriba y el
                           fondo del sumidero abajo.
                           `reverse: false` deja el eje como Chart.js lo
                           dibuja por defecto, con los valores originales de
                           SharePoint intactos (mismo signo, misma magnitud). */
                        reverse: false,
                        grid: { color: "rgba(0,0,0,.06)" },
                        ticks: {
                            font: { size: 10 },
                            color: "#8a939b",
                            maxTicksLimit: 6,
                            callback: v => Number(v).toFixed(1)
                        },
                        /* SIN título de eje. Antes decía "m" (metros), pero
                           Chart.js lo rota 90° y la «m» minúscula se lee como
                           una «E» suelta, sin significado. Además era
                           redundante: la leyenda ya dice «Cota registrada
                           (msnm)» y las cifras del eje son cotas. */
                        title: { display: false }
                    }
                }
            }
        });

        /* ---------- Control de escala vertical ----------
           Todo el estado vive en `curvaEscala`, fuera de esta función: un
           repintado del gráfico (misma ventana, mismo tajo) conserva el rango
           que el usuario haya fijado, y cualquier cambio de tajo, período o
           granularidad lo devuelve a «Auto».

           IMPORTANTE: aquí NUNCA se consulta SharePoint. Los datos ya están
           en `serie`; mover los tiradores solo cambia `min`/`max` del eje Y y
           llama a `chart.update("none")`, que es síncrono y no repinta el
           resto del panel. */
        montarControlEscala(raiz, {
            chart: curvasGraficas[clave],
            serie: serie,
            rangoAuto: rangoAuto,
            dominio: dominio
        });
    }

    /* Conecta los botones Auto/Manual, los dos tiradores del riel y los
       campos numéricos con el eje Y del gráfico ya construido. */
    function montarControlEscala(raiz, ctx) {
        const caja = raiz.querySelector("[data-curva-escala]");
        if (!caja || !ctx || !ctx.chart) return;
        const chart = ctx.chart;
        const { rangoAuto, dominio } = ctx;

        const btnAuto = caja.querySelector('[data-curva-escala-modo="auto"]');
        const btnManual = caja.querySelector('[data-curva-escala-modo="manual"]');
        const riel = caja.querySelector("[data-curva-escala-riel]");
        const rangoEl = caja.querySelector("[data-curva-escala-rango]");
        const tiradorMax = caja.querySelector('[data-curva-escala-tirador="max"]');
        const tiradorMin = caja.querySelector('[data-curva-escala-tirador="min"]');
        const inputMin = caja.querySelector('[data-curva-escala-valor="min"]');
        const inputMax = caja.querySelector('[data-curva-escala-valor="max"]');

        const redondear = v => Math.round(v * 10) / 10;

        /* Aplica el rango al eje. `garantizar` evita que un mínimo quede por
           encima del máximo: si el usuario cruza los tiradores, el que se
           acaba de mover se detiene a una décima del otro. */
        const aplicar = (min, max, origen) => {
            let lo = Number(min);
            let hi = Number(max);
            if (!Number.isFinite(lo) || !Number.isFinite(hi)) return;
            if (lo >= hi) {
                if (origen === "min") lo = hi - 0.1;
                else hi = lo + 0.1;
            }
            lo = Math.min(Math.max(lo, dominio.min), dominio.max);
            hi = Math.min(Math.max(hi, dominio.min), dominio.max);
            if (lo >= hi) hi = lo + 0.1;

            chart.options.scales.y.min = lo;
            chart.options.scales.y.max = hi;
            chart.update("none");

            if (inputMin) inputMin.value = redondear(lo).toFixed(1);
            if (inputMax) inputMax.value = redondear(hi).toFixed(1);
            pintarRiel(lo, hi);
        };

        /* Posición de los tiradores en el riel: arriba = máximo. */
        const pintarRiel = (lo, hi) => {
            if (!riel) return;
            const alto = riel.clientHeight || 1;
            const pct = v => {
                const t = (v - dominio.min) / (dominio.max - dominio.min);
                return Math.min(1, Math.max(0, 1 - t)) * 100;
            };
            const yMax = pct(hi);
            const yMin = pct(lo);
            if (tiradorMax) tiradorMax.style.top = yMax + "%";
            if (tiradorMin) tiradorMin.style.top = yMin + "%";
            if (rangoEl) {
                rangoEl.style.top = yMax + "%";
                rangoEl.style.height = Math.max(0, yMin - yMax) + "%";
            }
            /* Referencia de altura para el clamp del arrastre. */
            riel.setAttribute("data-alto", String(alto));
        };

        const marcarModo = () => {
            const auto = curvaEscala.modo === "auto";
            if (btnAuto) {
                btnAuto.classList.toggle("is-active", auto);
                btnAuto.setAttribute("aria-pressed", auto ? "true" : "false");
            }
            if (btnManual) {
                btnManual.classList.toggle("is-active", !auto);
                btnManual.setAttribute("aria-pressed", auto ? "false" : "true");
            }
            if (riel) riel.classList.toggle("is-manual", !auto);
        };

        const fijarAuto = () => {
            curvaEscala.modo = "auto";
            curvaEscala.min = null;
            curvaEscala.max = null;
            marcarModo();
            aplicar(rangoAuto.min, rangoAuto.max, "auto");
        };

        const fijarManual = () => {
            if (curvaEscala.modo === "manual") return;
            curvaEscala.modo = "manual";
            /* Si venía de Auto, arranca en el rango automático redondeado:
               así el primer arrastre no da un salto. */
            curvaEscala.min = chart.options.scales.y.min;
            curvaEscala.max = chart.options.scales.y.max;
            marcarModo();
            aplicar(curvaEscala.min, curvaEscala.max, "manual");
        };

        /* Arrastre de un tirador. Se escucha en `window` para que el gesto
           siga activo aunque el puntero salga del riel. */
        const arrastrar = (tirador, extremo) => {
            if (!tirador || !riel) return;
            tirador.addEventListener("pointerdown", ev => {
                ev.preventDefault();
                fijarManual();
                const rect = riel.getBoundingClientRect();
                const mover = e => {
                    const t = 1 - Math.min(1, Math.max(0, (e.clientY - rect.top) / rect.height));
                    const valor = dominio.min + t * (dominio.max - dominio.min);
                    const actual = {
                        min: Number(chart.options.scales.y.min),
                        max: Number(chart.options.scales.y.max)
                    };
                    if (extremo === "max") aplicar(actual.min, Math.max(valor, actual.min + 0.1), "max");
                    else aplicar(Math.min(valor, actual.max - 0.1), actual.max, "min");
                    curvaEscala.min = Number(chart.options.scales.y.min);
                    curvaEscala.max = Number(chart.options.scales.y.max);
                };
                const soltar = () => {
                    window.removeEventListener("pointermove", mover);
                    window.removeEventListener("pointerup", soltar);
                };
                window.addEventListener("pointermove", mover);
                window.addEventListener("pointerup", soltar);
            });
        };
        arrastrar(tiradorMax, "max");
        arrastrar(tiradorMin, "min");

        /* Desplazar el intervalo completo conservando su amplitud: arrastrar
           sobre la pista (no sobre un tirador) mueve las dos orillas. */
        if (riel) {
            riel.addEventListener("pointerdown", ev => {
                if (ev.target === tiradorMax || ev.target === tiradorMin) return;
                ev.preventDefault();
                fijarManual();
                const amplitud = Number(chart.options.scales.y.max) - Number(chart.options.scales.y.min);
                const inicioY = ev.clientY;
                const lo0 = Number(chart.options.scales.y.min);
                const rect = riel.getBoundingClientRect();
                const mover = e => {
                    const delta = (e.clientY - inicioY) / rect.height * (dominio.max - dominio.min);
                    let lo = lo0 - delta;
                    lo = Math.min(Math.max(lo, dominio.min), dominio.max - amplitud);
                    aplicar(lo, lo + amplitud, "pan");
                    curvaEscala.min = lo;
                    curvaEscala.max = lo + amplitud;
                };
                const soltar = () => {
                    window.removeEventListener("pointermove", mover);
                    window.removeEventListener("pointerup", soltar);
                };
                window.addEventListener("pointermove", mover);
                window.addEventListener("pointerup", soltar);
            });
        }

        /* Campos numéricos: ajuste fino. Se aceptan valores fuera del dominio
           de los tiradores para que el usuario pueda ir tan lejos como quiera;
           el clamp solo protege la relación mínimo < máximo. */
        if (inputMax) inputMax.addEventListener("change", () => {
            fijarManual();
            const hi = Number(inputMax.value);
            const lo = Number(chart.options.scales.y.min);
            aplicar(lo, Number.isFinite(hi) ? Math.max(hi, lo + 0.1) : chart.options.scales.y.max, "max");
            curvaEscala.min = Number(chart.options.scales.y.min);
            curvaEscala.max = Number(chart.options.scales.y.max);
        });
        if (inputMin) inputMin.addEventListener("change", () => {
            fijarManual();
            const lo = Number(inputMin.value);
            const hi = Number(chart.options.scales.y.max);
            aplicar(Number.isFinite(lo) ? Math.min(lo, hi - 0.1) : chart.options.scales.y.min, hi, "min");
            curvaEscala.min = Number(chart.options.scales.y.min);
            curvaEscala.max = Number(chart.options.scales.y.max);
        });

        if (btnAuto) btnAuto.addEventListener("click", fijarAuto);
        if (btnManual) btnManual.addEventListener("click", fijarManual);

        /* Estado inicial. `curvaEscala` ya viene resuelto por quien repinta el
           panel: al cambiar de tajo/período/granularidad se fuerza «auto». */
        marcarModo();
        if (curvaEscala.modo === "manual"
            && Number.isFinite(curvaEscala.min) && Number.isFinite(curvaEscala.max)
            && curvaEscala.min < curvaEscala.max) {
            aplicar(curvaEscala.min, curvaEscala.max, "manual");
        } else {
            aplicar(rangoAuto.min, rangoAuto.max, "auto");
        }

        /* El riel tiene alto CSS; si el panel acaba de montarse puede medir 0
           y los tiradores se colocarían todos arriba. Se recoloca al primer
           fotograma estable. */
        requestAnimationFrame(() => {
            pintarRiel(Number(chart.options.scales.y.min), Number(chart.options.scales.y.max));
        });
    }

    /* Destruye las gráficas vivas. Se llama al cerrar el panel y al cambiar
       de tajo, para no acumular instancias sobre nodos que ya no existen. */
    function destruirCurvas() {
        Object.keys(curvasGraficas).forEach(k => {
            try { curvasGraficas[k].destroy(); } catch (e) { /* ya no existe */ }
            delete curvasGraficas[k];
        });
    }

    /* Reajusta la resolucion de los canvas tras la transicion de la hoja.
       La hoja (.mapa-sheet) entra con una animacion de 280 ms. Chart.js mide
       su contenedor al montarse, y si lo hace a mitad de la animacion el
       lienzo interno queda con el tamano equivocado y los textos se ven
       borrosos. Aqui se espera a que el panel este visible y quieto, se
       comprueba la relacion entre el lienzo interno y su tamano en pantalla,
       y solo se redibuja si de verdad no coincide. */
    function reajustarCurvas() {
        const esperar = () => new Promise(r => {
            if (typeof requestAnimationFrame !== "function") { setTimeout(r, 320); return; }
            requestAnimationFrame(() => requestAnimationFrame(r));
        });
        esperar().then(() => {
            Object.keys(curvasGraficas).forEach(k => {
                const inst = curvasGraficas[k];
                if (!inst || !inst.canvas) return;
                const c = inst.canvas;
                if (!document.contains(c)) return;
                const r = c.getBoundingClientRect();
                if (r.width < 2) return;   // panel aun oculto
                /* Se compara el tamano INTERNO (pixeles del lienzo) con el
                   que le corresponde: ancho en pantalla x dpr. Si la nueva
                   distribucion del panel le da mas ancho (o el panel se
                   reabre), el lienzo se reajusta y los textos siguen nitidos
                   en vez de quedar recortados o con trazos residuales. */
                const dpr = Math.max(2, window.devicePixelRatio || 1);
                const esperadoAncho = Math.round(r.width * dpr);
                const esperadoAlto = Math.round(r.height * dpr);
                if (Math.abs(c.width - esperadoAncho) > 2 || Math.abs(c.height - esperadoAlto) > 2) inst.resize();
            });
        });
    }

    /* Fecha "YYYY-MM-DD" -> numero de dia (para posicionar en el eje).
       Se usa UTC para que el cambio de horario no desplace un dia. */
    function fechaADia(iso) {
        const p = String(iso || "").split("-");
        if (p.length !== 3) return 0;
        return Math.round(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2])) / 86400000);
    }

    /* Rellena el eje diario entre dos fechas.
       Devuelve una entrada por dia; los dias sin fila quedan con nivel null
       para que la grafica deje el hueco. La cota se arrastra del ultimo
       valor conocido: no depende de que ese dia haya medicion.

       `desdeIso`/`hastaIso` son OPCIONALES y mandan sobre el rango de los
       datos. Se usan para que la vista de 7 días muestre los SIETE días
       calendario de la ventana aunque solo haya lecturas en tres: antes el
       eje se recortaba al min/max de las filas y el periodo visible no
       coincidia con las fechas de Desde/Hasta. */
    function construirSerieDiaria(registros, desdeIso, hastaIso) {
        const filas = (registros || []).filter(f => f && f.fecha);
        if (!filas.length && !desdeIso && !hastaIso) return [];
        const porFecha = {};
        filas.forEach(f => { porFecha[f.fecha] = f; });

        const ordenadas = Object.keys(porFecha).sort();
        const desde = desdeIso || ordenadas[0];
        const hasta = hastaIso || ordenadas[ordenadas.length - 1];
        if (!desde || !hasta) return [];

        const salida = [];
        let dia = fechaADia(desde);
        const fin = fechaADia(hasta);
        const nombreMes = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];

        /* La cota de cada día sale de la CURVA CONTINUA de objetivo, no del
           objetivo aislado de su mes. `objetivoCurvaEn` interpola linealmente
           en días reales entre las anclas del día 1 de cada mes con meta
           declarada, así que al cruzar de mes la línea ya no salta: sigue una
           recta continua. Fuera del rango declarado devuelve `null` (no se
           extrapola), y ese `null` se conserva para que la línea termine
           donde termina el proyecto en lugar de inventar una meta.

           `objetivoInterpolado` viaja al tooltip para distinguir una meta
           mensual ORIGINAL de un valor deducido por interpolación. */
        while (dia <= fin) {
            const fecha = diaAFecha(dia);
            const fila = porFecha[fecha];
            const mm = Number(fecha.slice(5, 7));
            const dd = Number(fecha.slice(8, 10));
            const objetivoDia = objetivoTajoActual
                ? objetivoCurvaEn(objetivoTajoActual, fecha)
                : { valor: null, interpolado: false };
            salida.push({
                fecha: fecha,
                etiqueta: dd + " " + (nombreMes[mm - 1] || ""),
                nivel: fila && Number.isFinite(fila.nivel) ? fila.nivel : null,
                cota: objetivoDia.valor,
                cotaInterpolada: objetivoDia.interpolado,
                comentario: fila ? (fila.comentario || "") : "",
                tieneFila: !!fila
            });
            dia += 1;
        }
        return salida;
    }

    /* Tajo activo para `construirSerieDiaria`, que se declara fuera de
       `montarCurvaSecado` y no tiene acceso a su closure. Se asigna al
       entrar en `aplicar()`. */
    let objetivoTajoActual = null;

    function diaAFecha(dia) {
        const d = new Date(dia * 86400000);
        const y = d.getUTCFullYear();
        const m = String(d.getUTCMonth() + 1).padStart(2, "0");
        const dd = String(d.getUTCDate()).padStart(2, "0");
        return y + "-" + m + "-" + dd;
    }

    /* ----------------------------------------------------------------
       3. LÍNEA / TENDENCIA
       datos:   [{etiqueta, valor}]
       opciones: min, max (fijos), sufijo, acumulado (suma progresiva)
       ---------------------------------------------------------------- */
    function chartLinea(datos, opciones) {
        const op = opciones || {};
        const filas = (datos || []).filter(d => Number.isFinite(Number(d.valor)));
        if (!filas.length) {
            return `<p class="mapa-empty">${op.vacio || "[POR DEFINIR] Sin datos en el periodo."}</p>`;
        }

        /* Serie acumulada opcional: la curva del daño acumulado. */
        let valores = filas.map(d => Number(d.valor) || 0);
        if (op.acumulado) {
            let suma = 0;
            valores = valores.map(v => { suma += v; return Math.round(suma * 10) / 10; });
        }

        const W = 720, H = 200;
        const M = { top: 14, right: 16, bottom: 34, left: 38 };
        const innerW = W - M.left - M.right;
        const innerH = H - M.top - M.bottom;
        const n = filas.length;
        const step = innerW / Math.max(1, n);

        const minFijo = op.min != null ? Number(op.min) : null;
        const maxFijo = op.max != null ? Number(op.max) : null;
        let min = minFijo != null ? minFijo : Math.min(...valores);
        let max = maxFijo != null ? maxFijo : Math.max(...valores);
        if (max === min) { max = min + 1; }
        /* Un poco de aire arriba y abajo cuando los límites son automáticos. */
        if (maxFijo == null) max += (max - min) * 0.12;
        if (minFijo == null) min = Math.max(0, min - (max - min) * 0.12);

        const x = i => M.left + step * i + step / 2;
        const y = v => M.top + innerH - ((v - min) / (max - min)) * innerH;

        let grid = "";
        for (let g = 0; g <= 4; g += 1) {
            const yy = M.top + (innerH / 4) * g;
            const tick = max - (max - min) * g / 4;
            grid += `<line class="hist-grid" x1="${M.left}" y1="${yy.toFixed(1)}" x2="${M.left + innerW}" y2="${yy.toFixed(1)}"/>`;
            const etiqueta = (max - min) < 6 ? tick.toFixed(1) : String(Math.round(tick));
            grid += `<text class="hist-axis hist-axis-left" x="${M.left - 6}" y="${(yy + 3).toFixed(1)}">${etiqueta}</text>`;
        }
        if (op.sufijo) {
            grid += `<text class="hist-axis-title hist-axis-left" x="${M.left - 6}" y="${M.top - 3}">${op.sufijo}</text>`;
        }

        const puntos = valores.map((v, i) => `${x(i).toFixed(1)},${y(v).toFixed(1)}`).join(" ");
        const area = `${M.left},${(M.top + innerH).toFixed(1)} ${puntos} ${(M.left + innerW).toFixed(1)},${(M.top + innerH).toFixed(1)}`;

        /* Puntos solo si no son demasiados (118 días haría una nube). */
        const dots = n > 30 ? "" : valores.map((v, i) =>
            `<circle class="hist-dot" cx="${x(i).toFixed(1)}" cy="${y(v).toFixed(1)}" r="2.6">
                <title>${filas[i].etiqueta}: ${v}${op.sufijo ? " " + op.sufijo : ""}</title></circle>`).join("");

        const cada = Math.max(1, Math.ceil(n / 8));
        const etiquetas = filas.map((d, i) => (i % cada === 0 || i === n - 1)
            ? `<text class="hist-month" x="${x(i).toFixed(1)}" y="${H - 10}">${d.etiqueta}</text>` : "").join("");

        return `<svg class="hist-svg chart-svg" viewBox="0 0 ${W} ${H}" role="img" preserveAspectRatio="xMidYMid meet"
            aria-label="${op.aria || "Tendencia del periodo"}">
            ${grid}
            <polygon class="hist-area" points="${area}"/>
            <polyline class="hist-line" points="${puntos}"/>
            ${dots}${etiquetas}
        </svg>`;
    }

    /* ================================================================
       HISTÓRICO DE LA BOMBA CON CHART.JS
       ----------------------------------------------------------------
       Sustituye el dibujo SVG de la ficha de bomba por Chart.js, que ya
       se carga para la curva de secado. Los generadores SVG de arriba
       (`chartBarras`, `chartLinea`, `chartTorta`) se CONSERVAN: son el
       respaldo cuando Chart.js no está disponible y otros componentes
       pueden seguirlos usando.

       POR QUÉ NO SE SERIALIZA LA CONFIGURACIÓN COMPLETA
       El patrón es el mismo que usa la curva de secado — el HTML deja un
       <canvas> y el dibujo se hace después, cuando el nodo ya está en el
       DOM — pero el payload es SOLO EL DATO. Una configuración de
       Chart.js lleva callbacks (tooltips, ticks), y JSON.stringify los
       pierde; el tipo viaja en `data-hist-tipo` y la configuración se
       construye aquí.

       MÉTRICAS QUE NO SE MEZCLAN
       `horasOperacion` (horas) y `disponibilidadPct` (porcentaje) son
       series distintas con unidades distintas. La disponibilidad tiene
       siempre escala 0–100 y NO hereda el eje invertido: eso es
       exclusivo de la curva de secado.
       ================================================================ */
    const histGraficas = {};   // id de canvas -> instancia de Chart

    /* Libera todas las instancias vivas. Se llama al cerrar o reemplazar
       la ficha: si no, Chart.js deja el listener de resize apuntando a
       un canvas que ya no está en el documento y se acumulan dibujos
       superpuestos al navegar entre bombas. */
    function destruirHistoricos() {
        Object.keys(histGraficas).forEach(k => {
            try { histGraficas[k].destroy(); } catch (e) { /* ya no existe */ }
            delete histGraficas[k];
        });
    }

    /* Recorta una etiqueta larga para que quepa en el eje. */
    function recortarEtiqueta(texto, maximo) {
        const t = String(texto == null ? "" : texto);
        return t.length > maximo ? t.slice(0, maximo - 1) + "…" : t;
    }

    /* HTML de un canvas del histórico. `alto` va en línea porque Chart.js
       con maintainAspectRatio:false toma la altura de su contenedor y el
       panel de causas necesita crecer con el número de motivos. */
    function histCanvasHtml(tipo, datos, opciones) {
        const op = opciones || {};
        const id = "hist-" + tipo + "-" + Math.random().toString(36).slice(2, 9);
        const alto = op.alto || 210;
        return `<div class="hist-canvas-caja" style="height:${alto}px">
            <canvas id="${id}" data-hist-tipo="${escaparAtributo(tipo)}"
                data-hist-datos="${escaparAtributo(JSON.stringify(datos))}"
                role="img" aria-label="${escaparAtributo(op.aria || "Gráfica del histórico")}"></canvas>
        </div>`;
    }

    /* Leyenda del gráfico de estados. Se escribe en HTML y no con la
       leyenda de Chart.js porque en el ancho real de la ficha la de
       Chart.js se recorta; así el texto y el color son controlables. */
    function leyendaEstadosHtml(hayHuecos) {
        const item = (color, texto, clase) =>
            `<span class="hist-leyenda-item${clase ? " " + clase : ""}"><i style="background:${color}"></i>${texto}</span>`;
        return `<div class="hist-leyenda">
            ${item(CHART_COLORES.operativo, "Operación (h)")}
            ${item(CHART_COLORES.standby, "Standby (h)")}
            ${item(CHART_COLORES.down, "Down (h)")}
            ${hayHuecos ? item("rgba(0,0,0,.10)", "Sin reporte", "hist-leyenda-hueco") : ""}
        </div>`;
    }

    /* Configuración de Chart.js según el tipo de gráfico. */
    function configHistGrafica(tipo, datos) {
        const fuente = { family: "Segoe UI, Arial, sans-serif", size: 10 };
        const colorEje = "#8a939b";

        if (tipo === "estados") {
            const sets = [
                { label: "Operación (h)", data: datos.operacion, backgroundColor: CHART_COLORES.operativo },
                { label: "Standby (h)", data: datos.standby, backgroundColor: CHART_COLORES.standby },
                { label: "Down (h)", data: datos.down, backgroundColor: CHART_COLORES.down }
            ];
            /* Banda gris a toda altura para los periodos SIN registro.
               NO se usa un cero: un día sin reporte y un día reportado con
               cero horas operando son cosas distintas y no pueden verse
               igual. El valor va a la altura del eje y se excluye del
               tooltip. */
            const hayHuecos = (datos.sinReporte || []).some(Boolean);
            if (hayHuecos) {
                sets.push({
                    label: "Sin reporte",
                    data: datos.sinReporte.map(v => (v ? datos.yMax : null)),
                    backgroundColor: "rgba(0,0,0,.045)",
                    borderColor: "rgba(0,0,0,.08)",
                    borderWidth: 1,
                    borderSkipped: false
                });
            }
            return {
                type: "bar",
                data: { labels: datos.etiquetas, datasets: sets },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    animation: false,
                    interaction: { mode: "index", intersect: false },
                    plugins: {
                        legend: { display: false },
                        tooltip: {
                            callbacks: {
                                label: ctx => {
                                    if (ctx.dataset.label === "Sin reporte") return null;
                                    if (ctx.raw === null || ctx.raw === undefined) return null;
                                    return ctx.dataset.label + ": " + Number(ctx.raw).toFixed(1) + " h";
                                },
                                afterBody: items => {
                                    const i = items.length ? items[0].dataIndex : -1;
                                    if (i < 0) return "";
                                    /* Un día sin reporte no tiene disponibilidad
                                       que calcular: se dice eso y no un 0 %, que
                                       se leería como una caída real. */
                                    if (datos.sinReporte && datos.sinReporte[i]) {
                                        return ["Sin reporte en este periodo"];
                                    }
                                    /* Disponibilidad del día con la MISMA
                                       fórmula de la tarjeta de arriba, para que
                                       el tooltip y el KPI no se contradigan:
                                       (operativas + standby) / (operativas +
                                       standby + down). */
                                    const op = Number(datos.operacion[i]) || 0;
                                    const sb = Number(datos.standby[i]) || 0;
                                    const dn = Number(datos.down[i]) || 0;
                                    const total = op + sb + dn;
                                    const lineas = [];
                                    if (total > 0) {
                                        const disp = Math.round(((op + sb) / total) * 1000) / 10;
                                        lineas.push("Disponibilidad: " + disp.toFixed(1) + " %");
                                    }
                                    /* Día con un solo turno de 12 h: se explica
                                       aquí, en la burbuja, y NO con un bloque
                                       suelto que desplace la gráfica. */
                                    const det = (datos.detalleTurnos && datos.detalleTurnos[i]) || [];
                                    if (det.length) {
                                        const hayUnTurno = !(datos.dosTurnos && datos.dosTurnos[i]);
                                        if (hayUnTurno) {
                                            const partes = det.map(x => {
                                                const nombre = x.turno || (x.turnos || []).join("/") || "Día completo";
                                                return nombre + ": " + x.horas + " h";
                                            });
                                            const reportados = det
                                                .map(x => String(x.turno || "").toUpperCase())
                                                .filter(Boolean);
                                            const faltan = ["DIURNO", "NOCTURNO"]
                                                .filter(t => reportados.indexOf(t) === -1)
                                                .map(t => t.charAt(0) + t.slice(1).toLowerCase());
                                            lineas.push("Parcial " + total.toFixed(1) + " / 24 h · "
                                                + partes.join(" · ")
                                                + (faltan.length ? " · " + faltan.join("/") + ": pendiente" : ""));
                                        }
                                    }
                                    return lineas;
                                }
                            }
                        }
                    },
                    scales: {
                        x: {
                            stacked: true,
                            grid: { display: false },
                            ticks: {
                                autoSkip: true, maxRotation: 0, font: fuente, color: colorEje,
                                callback: function (valor, indice) {
                                    return recortarEtiqueta(this.getLabelForValue(valor), 12);
                                }
                            }
                        },
                        y: {
                            stacked: true,
                            min: 0,
                            max: datos.yMax,
                            grid: { color: "rgba(0,0,0,.06)" },
                            ticks: { font: fuente, color: colorEje },
                            title: { display: true, text: "h", font: fuente, color: colorEje }
                        }
                    }
                }
            };
        }

        if (tipo === "disponibilidad") {
            const color = CHART_COLORES.operativo;
            return {
                type: "line",
                data: {
                    labels: datos.etiquetas,
                    datasets: [{
                        label: "Uso (%)",
                        data: datos.valores,
                        borderColor: color,
                        backgroundColor: "rgba(48,144,58,.10)",
                        borderWidth: 2,
                        pointRadius: ctx => (ctx.raw === null || ctx.raw === undefined) ? 0 : 2.6,
                        pointHoverRadius: 4,
                        pointBackgroundColor: "#fff",
                        pointBorderColor: color,
                        pointBorderWidth: 1.7,
                        fill: true,
                        tension: 0,
                        /* Un periodo sin reporte CORTA la línea: no se une
                           con el siguiente como si fueran consecutivos. */
                        spanGaps: false
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    animation: false,
                    interaction: { mode: "index", intersect: false },
                    plugins: {
                        legend: { display: false },
                        tooltip: {
                            callbacks: {
                                label: ctx => {
                                    if (ctx.raw === null || ctx.raw === undefined) return null;
                                    return "Uso: " + Number(ctx.raw).toFixed(1) + " %";
                                }
                            }
                        }
                    },
                    scales: {
                        x: {
                            grid: { display: false },
                            ticks: {
                                autoSkip: true, maxRotation: 0, font: fuente, color: colorEje,
                                callback: function (valor, indice) {
                                    return recortarEtiqueta(this.getLabelForValue(valor), 12);
                                }
                            }
                        },
                        y: {
                            /* Escala NORMAL, fija y sin invertir: 0–100 %. */
                            min: 0,
                            max: 100,
                            grid: { color: "rgba(0,0,0,.06)" },
                            ticks: {
                                font: fuente, color: colorEje, stepSize: 25,
                                callback: v => v + " %"
                            }
                        }
                    }
                }
            };
        }

        if (tipo === "motivos") {
            const filas = datos.filas || [];
            /* Etiqueta de dos líneas: motivo arriba y horas abajo. En una
               sola línea el motivo se recortaba demasiado en el ancho de
               la ficha. */
            const etiquetas = filas.map(f => [recortarEtiqueta(f.texto, 24), f.horas + " h"]);
            return {
                type: "bar",
                data: {
                    labels: etiquetas,
                    datasets: [{
                        label: "Horas",
                        data: filas.map(f => f.horas),
                        backgroundColor: datos.color,
                        borderRadius: 3,
                        barPercentage: 0.78
                    }]
                },
                options: {
                    indexAxis: "y",
                    responsive: true,
                    maintainAspectRatio: false,
                    animation: false,
                    plugins: {
                        legend: { display: false },
                        tooltip: {
                            callbacks: {
                                title: items => {
                                    const i = items.length ? items[0].dataIndex : -1;
                                    return i >= 0 && filas[i] ? filas[i].texto : "";
                                },
                                label: ctx => Number(ctx.raw).toFixed(1) + " h"
                            }
                        }
                    },
                    scales: {
                        x: {
                            beginAtZero: true,
                            grid: { color: "rgba(0,0,0,.06)" },
                            ticks: { font: fuente, color: colorEje, callback: v => v + " h" }
                        },
                        y: {
                            /* Sin `reverse`: en un gráfico de barras
                               horizontales Chart.js ya dibuja la PRIMERA
                               categoría arriba, y la lista llega ordenada de
                               mayor a menor. Invertir el eje pondría el
                               motivo con menos horas en primer lugar. */
                            grid: { display: false },
                            ticks: { font: fuente, color: colorEje, autoSkip: false, padding: 4 }
                        }
                    }
                }
            };
        }

        return null;
    }

    /* Dibuja los canvas que dejó el HTML del histórico. */
    function pintarHistoricos(raiz) {
        if (!raiz || typeof Chart === "undefined") return;
        raiz.querySelectorAll("canvas[data-hist-tipo]").forEach(canvas => {
            let datos = null;
            try { datos = JSON.parse(canvas.getAttribute("data-hist-datos") || "null"); }
            catch (e) { datos = null; }
            if (!datos) return;

            /* Una instancia por canvas. */
            if (histGraficas[canvas.id]) {
                try { histGraficas[canvas.id].destroy(); } catch (e) { /* ya no existe */ }
                delete histGraficas[canvas.id];
            }
            const config = configHistGrafica(canvas.getAttribute("data-hist-tipo"), datos);
            if (!config) return;
            histGraficas[canvas.id] = new Chart(canvas.getContext("2d"), config);
        });
    }

    /* Completa el eje del histórico con los periodos que NO tienen reporte.

       `agruparSerie` devuelve solo periodos con registro, así que un día sin
       reporte desaparecía del eje y su ausencia se leía como si el periodo no
       existiera. Aquí se recorre la ventana completa:

         diaria   -> un elemento por día del rango
         semanal  -> un elemento por semana ISO (lunes) del rango
         mensual  -> un elemento por mes del rango

       Los periodos sin ninguna fila llevan `sinReporte: true` y series a
       `null` (salvo la disponibilidad, que es 0/undefined). El `null` es
       deliberado: un periodo SIN reporte y un periodo reportado con CERO
       horas son cosas distintas y no pueden dibujarse igual.

       La disponibilidad del grupo se recalcula con las MISMAS horas que
       `agruparSerie` (`horasOperacion / (op+sb+dn)`), así que los dos caminos
       no pueden dar porcentajes distintos. */
    function ejeConHuecos(serie, ventana, gran) {
        const filas = serie || [];
        if (!ventana || !ventana.desde || !ventana.hasta) return filas;

        /* Índice por clave de periodo. Coincide con el `inicio` de
           agruparSerie; en la vista diaria, con la fecha ISO del día. */
        const porClave = new Map();
        filas.forEach(r => {
            const clave = r.inicio || (r.fecha ? isoDe(r.fecha) : null);
            if (clave) porClave.set(clave, r);
        });

        const desde = fechaDeIso(ventana.desde);
        const hasta = fechaDeIso(ventana.hasta);
        if (!desde || !hasta || hasta < desde) return filas;

        const salida = [];
        const vacio = (etiqueta, clave) => ({
            fecha: fechaDeIso(clave),
            inicio: clave,
            etiqueta,
            horasOperacion: null,
            horasStandby: null,
            horasDown: null,
            disponibilidadPct: null,
            sinReporte: true
        });

        if (gran === "mensual") {
            let cursor = new Date(Date.UTC(desde.getUTCFullYear(), desde.getUTCMonth(), 1));
            const fin = new Date(Date.UTC(hasta.getUTCFullYear(), hasta.getUTCMonth(), 1));
            while (cursor <= fin) {
                const clave = isoDe(cursor);
                const fila = porClave.get(clave);
                salida.push(fila
                    ? Object.assign({}, fila, { sinReporte: false })
                    : vacio(MESES_CORTOS[cursor.getUTCMonth()], clave));
                cursor = new Date(Date.UTC(cursor.getUTCFullYear(), cursor.getUTCMonth() + 1, 1));
            }
            return salida;
        }

        if (gran === "semanal") {
            let cursor = lunesDeFecha(desde);
            while (cursor <= hasta) {
                const clave = isoDe(cursor);
                const fila = porClave.get(clave);
                if (fila) {
                    salida.push(Object.assign({}, fila, { sinReporte: false }));
                } else {
                    /* Una semana totalmente fuera de la ventana no se agrega
                       (el lunes puede caer antes del `desde`). */
                    const domingo = sumarDias(cursor, 6);
                    if (domingo >= desde) salida.push(vacio(diaCorto(cursor), clave));
                }
                cursor = sumarDias(cursor, 7);
            }
            return salida;
        }

        /* Diaria: un punto por día del rango. */
        let cursor = new Date(desde.getTime());
        while (cursor <= hasta) {
            const clave = isoDe(cursor);
            const fila = porClave.get(clave);
            salida.push(fila
                ? Object.assign({}, fila, { sinReporte: false })
                : vacio(diaCorto(cursor), clave));
            cursor = sumarDias(cursor, 1);
        }
        return salida;
    }

    /* ---------- Sección analítica de la ficha de bomba ----------
       Se organiza en DOS columnas:
         izquierda (34 %) -> tarjetas de KPI apiladas
         derecha   (66 %) -> dos paneles de gráfico, uno sobre otro

       La ventana de tiempo la manda la granularidad:
         Día     -> el mes completo del periodo elegido
         Semana  -> 10 semanas
         Mes     -> los 12 meses del año elegido
       Los KPIs y las causas se recalculan SOLO con esa ventana.

       "Hoy" NO es la fecha del sistema: es la última fecha con datos del
       histórico. Así la ventana por defecto siempre tiene contenido.

       El id="historial-<estacion>" se conserva porque renderHistorial()
       lo usa como raíz de búsqueda. */
    function historialSectionHtml(estacionId) {
        return `<section class="historial" id="historial-${estacionId}">
            <div class="historial-head">
                <strong><i class="fas fa-chart-line"></i> Histórico de operación</strong>
                <span class="historial-badge" data-historial-fuente>[POR DEFINIR]</span>
            </div>

            <!-- Barra de herramientas ÚNICA: granularidad · navegación · fechas.
                 En escritorio todo en una fila; en pantallas angostas los
                 grupos saltan de línea pero sin ocupar filas propias. -->
            <div class="historia-toolbar" data-toolbar>
                <div class="ht-grupo ht-gran" role="tablist" aria-label="Granularidad">
                    <button type="button" class="is-active" data-gran="diaria" role="tab" aria-selected="true">Día</button>
                    <button type="button" data-gran="semanal" role="tab" aria-selected="false">Semana</button>
                    <button type="button" data-gran="mensual" role="tab" aria-selected="false">Mes</button>
                </div>

                <div class="ht-grupo ht-nav" data-ventana-nav>
                    <button type="button" class="ht-flecha" data-nav="prev" aria-label="Periodo anterior"><i class="fas fa-chevron-left"></i></button>
                    <button type="button" class="ht-etiqueta" data-ventana-etiqueta title="Volver a la ventana por defecto">[POR DEFINIR]</button>
                    <button type="button" class="ht-flecha" data-nav="next" aria-label="Periodo siguiente"><i class="fas fa-chevron-right"></i></button>
                </div>

                <div class="ht-grupo ht-rango">
                    <label class="ht-campo">Desde
                        <input type="date" data-rango-desde aria-label="Fecha desde">
                    </label>
                    <label class="ht-campo">Hasta
                        <input type="date" data-rango-hasta aria-label="Fecha hasta">
                    </label>
                    <span class="ht-chip" data-ventana-chip hidden>Rango personalizado</span>
                    <button type="button" class="ht-reset" data-rango-reset title="Volver a la ventana por defecto"><i class="fas fa-undo"></i> Restablecer</button>
                </div>
            </div>

            <div class="ficha-analitica">
                <div class="ficha-analitica-kpis">
                    <div class="historial-resumen" data-historial-resumen></div>
                    <div class="historial-motivos-slot" data-historial-motivos></div>
                </div>
                <!-- El detalle de turno parcial («12 / 24 h · Solo Diurno») NO
                     vive aquí: se muestra solo en el tooltip de la barra del
                     día. Un <p> extra en esta grilla de 2 columnas se robaba
                     el espacio superior derecho y empujaba «Horas por estado»
                     debajo de los KPIs. -->
                <div class="ficha-analitica-charts">
                    <div class="chart-panel" data-panel="A">
                        <div class="chart-panel-head">
                            <strong class="chart-panel-title" data-panel-titulo>Horas por estado</strong>
                            <div class="chart-switch" role="tablist" aria-label="Tipo de gráfico">
                                <button type="button" class="is-active" data-tipo="barras" role="tab" aria-selected="true"><i class="fas fa-chart-bar"></i> Barras</button>
                                <button type="button" data-tipo="linea" role="tab" aria-selected="false"><i class="fas fa-chart-line"></i> Línea</button>
                            </div>
                        </div>
                        <div class="chart-panel-body" data-panel-body></div>
                    </div>
                    <div class="chart-panel" data-panel="B">
                        <div class="chart-panel-head">
                            <strong class="chart-panel-title" data-panel-titulo>Indisponibilidad y causas</strong>
                        </div>
                        <div class="chart-panel-body" data-panel-body></div>
                    </div>
                </div>
            </div>
            <div class="historial-loading" data-historial-loading><span class="spinner-border spinner-border-sm" role="status"></span> Cargando histórico…</div>
        </section>`;
    }

    /* Estado de la vista analÃ­tica. Vive fuera de renderHistorial para
       recordar las preferencias entre fichas. */
    const chartPrefs = { tipo: "barras", gran: "diaria" };

    /* ---------- Utilidades de fecha (UTC, sin depender del sistema) ---------- */
    const MESES_LARGOS = ["enero", "febrero", "marzo", "abril", "mayo", "junio",
        "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];

    function isoDe(fecha) {
        return fecha.toISOString().slice(0, 10);
    }
    function fechaDeIso(iso) {
        if (!iso) return null;
        const d = new Date(iso + "T00:00:00Z");
        return Number.isNaN(d.getTime()) ? null : d;
    }
    function sumarDias(fecha, dias) {
        const d = new Date(fecha.getTime());
        d.setUTCDate(d.getUTCDate() + dias);
        return d;
    }

    /* Variantes con nombre propio para usarlas dentro de los gráficos
       (que no tienen acceso al closure de renderHistorial). */
    function lunesDeFecha(fecha) {
        const d = new Date(fecha.getTime());
        d.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
        return d;
    }
    function sumarDiasFecha(fecha, dias) {
        return sumarDias(fecha, dias);
    }
    function sumarMeses(fecha, meses) {
        const d = new Date(Date.UTC(fecha.getUTCFullYear(), fecha.getUTCMonth() + meses, 1));
        return d;
    }
    function diasDelMes(anio, mes) {
        return new Date(Date.UTC(anio, mes + 1, 0)).getUTCDate();
    }

    /* Agrupa la serie diaria en semanas (lunes) o meses.
       Cada grupo conserva `inicio`: el primer día real del grupo (el lunes
       de la semana, o el día 1 del mes). chartBarras lo necesita para saber
       cuántos días del periodo quedan dentro de los límites de los datos. */
    function agruparSerie(diaria, modo) {
        if (modo === "diaria") {
            return (diaria || []).map(r => {
                return Object.assign({}, r, { inicio: isoDe(r.fecha) });
            });
        }
        const grupos = new Map();
        diaria.forEach(r => {
            const d = r.fecha;
            let key, etiqueta, inicio;
            if (modo === "mensual") {
                key = d.getUTCFullYear() + "-" + d.getUTCMonth();
                etiqueta = MESES_CORTOS[d.getUTCMonth()];
                inicio = isoDe(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1)));
            } else {
                const lunes = new Date(d.getTime());
                lunes.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
                key = isoDe(lunes);
                etiqueta = diaCorto(lunes);
                inicio = key;   // el lunes de la semana
            }
            if (!grupos.has(key)) grupos.set(key, { fecha: d, etiqueta, inicio, op: 0, sb: 0, dn: 0 });
            const g = grupos.get(key);
            g.op += r.horasOperacion;
            g.sb += r.horasStandby;
            g.dn += r.horasDown;
        });
        return Array.from(grupos.values()).map(g => {
            const total = g.op + g.sb + g.dn;
            /* Disponibilidad de la MISMA fórmula que la tarjeta, aplicada a la
               suma del periodo agrupado: (op+sb)/(op+sb+down). Antes dividía
               solo `op`, que es el uso, y por eso el gráfico no cuadraba con
               el KPI de arriba. */
            return {
                fecha: g.fecha,
                inicio: g.inicio,
                etiqueta: g.etiqueta,
                horasOperacion: Math.round(g.op * 10) / 10,
                horasStandby: Math.round(g.sb * 10) / 10,
                horasDown: Math.round(g.dn * 10) / 10,
                disponibilidadPct: total > 0 ? Math.round(((g.op + g.sb) / total) * 1000) / 10 : 0,
                usoPct: (g.op + g.sb) > 0 ? Math.round((g.op / (g.op + g.sb)) * 1000) / 10 : 0
            };
        });
    }

    /* Normaliza los motivos a {etiqueta, valor} y agrupa la cola en "Otros". */
    function motivosParaGrafico(desglose, limite) {
        const lista = (desglose || [])
            .map(m => ({
                etiqueta: m.etiqueta != null ? m.etiqueta : m.codigo,
                valor: Number(m.valor != null ? m.valor : m.horas) || 0
            }))
            .filter(m => m.valor > 0 && m.etiqueta);
        const corte = limite || 6;
        if (lista.length <= corte) return lista;
        const principales = lista.slice(0, corte - 1);
        const resto = lista.slice(corte - 1).reduce((acc, m) => acc + m.valor, 0);
        if (resto > 0) principales.push({ etiqueta: "Otros", valor: Math.round(resto * 10) / 10 });
        return principales;
    }

    function renderHistorial(estacionId) {
        const box = document.getElementById(`historial-${estacionId}`);
        if (!box) return;
        if (!puedeVerHistorico()) { box.remove(); return; }

        const loadingEl = box.querySelector("[data-historial-loading]");
        const resumenEl = box.querySelector("[data-historial-resumen]");
        const motivosEl = box.querySelector("[data-historial-motivos]");
        const badge = box.querySelector("[data-historial-fuente]");
        const analitica = box.querySelector(".ficha-analitica");
        const etiquetaEl = box.querySelector("[data-ventana-etiqueta]");
        const chipEl = box.querySelector("[data-ventana-chip]");
        const btnPrev = box.querySelector('[data-nav="prev"]');
        const btnNext = box.querySelector('[data-nav="next"]');
        const inpDesde = box.querySelector("[data-rango-desde]");
        const inpHasta = box.querySelector("[data-rango-hasta]");
        const btnReset = box.querySelector("[data-rango-reset]");

        let cache = null;      // histórico completo de la estación
        let limites = null;    // {min, max} fechas ISO con datos
        let ventana = null;    // {desde, hasta, etiqueta, modo}
        let ancla = null;      // fecha de referencia de la ventana por defecto

        /* Etiqueta legible de un día: "27 oct". */
        function diaCortoIso(iso) {
            const f = fechaDeIso(iso);
            return f ? diaCorto(f) : iso;
        }
        /* Fecha larga: "Octubre 2026" (con mayúscula inicial). */
        function mesLargo(anio, mes) {
            const nombre = MESES_LARGOS[mes];
            return nombre.charAt(0).toUpperCase() + nombre.slice(1) + " " + anio;
        }
        /* dd/mm/yyyy para mostrar; el input type=date usa yyyy-mm-dd. */
        function aDdMmAaaa(iso) {
            if (!iso) return "";
            const p = String(iso).slice(0, 10).split("-");
            return p.length === 3 ? (p[2] + "/" + p[1] + "/" + p[0]) : iso;
        }

        /* Lunes de la semana ISO de una fecha (semana lunes->domingo). */
        function lunesDe(fecha) {
            const d = new Date(fecha.getTime());
            d.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
            return d;
        }

        /* ---------- 1. Ventanas por defecto ----------
           "Hoy" es la última fecha con datos, nunca la del sistema. */
        function ventanaPorDefecto(gran, fechaAncla) {
            const f = fechaAncla || fechaDeIso(limites.max);
            if (!f) return null;

            if (gran === "diaria") {
                /* Mes calendario completo del ancla. */
                const y = f.getUTCFullYear();
                const m = f.getUTCMonth();
                return {
                    desde: isoDe(new Date(Date.UTC(y, m, 1))),
                    hasta: isoDe(new Date(Date.UTC(y, m, diasDelMes(y, m)))),
                    etiqueta: mesLargo(y, m),
                    modo: "mes"
                };
            }
            if (gran === "semanal") {
                /* 10 semanas completas (lunes a domingo) que terminan en la
                   semana del ancla: 10*7 = 70 días, del lunes de la 10.ª
                   semana atrás hasta el domingo de la semana del ancla. */
                const domingoFin = sumarDias(lunesDe(f), 6);
                const lunesIni = sumarDias(domingoFin, -69);
                return {
                    desde: isoDe(lunesIni),
                    hasta: isoDe(domingoFin),
                    etiqueta: diaCortoIso(isoDe(lunesIni)) + " – " + diaCortoIso(isoDe(domingoFin)),
                    modo: "10-semanas"
                };
            }
            /* Año calendario completo. */
            const y = f.getUTCFullYear();
            return {
                desde: isoDe(new Date(Date.UTC(y, 0, 1))),
                hasta: isoDe(new Date(Date.UTC(y, 11, 31))),
                etiqueta: String(y),
                modo: "anio"
            };
        }

        /* ---------- 2. Navegación con flechas ----------
           Mueve UNA unidad natural de la vista activa:
             Día     -> 1 mes calendario
             Semana  -> 1 semana (7 días)
             Mes     -> 1 año
             Personalizado -> tantos días como dura el rango. */
        function desplazar(direccion) {
            if (!ventana) return null;

            if (ventana.modo === "personalizado") {
                /* Se conserva la duración del rango y se corre completo. */
                const dur = diasEntre(ventana.desde, ventana.hasta);
                const nuevoDesde = sumarDias(fechaDeIso(ventana.desde), direccion * (dur + 1));
                const nuevoHasta = sumarDias(nuevoDesde, dur);
                return {
                    desde: isoDe(nuevoDesde),
                    hasta: isoDe(nuevoHasta),
                    etiqueta: diaCortoIso(isoDe(nuevoDesde)) + " – " + diaCortoIso(isoDe(nuevoHasta)),
                    modo: "personalizado"
                };
            }

            if (chartPrefs.gran === "diaria") {
                /* Mes anterior/siguiente del mes visible. */
                const base = fechaDeIso(ventana.desde);
                const y = base.getUTCFullYear();
                const m = base.getUTCMonth() + direccion;
                const d = new Date(Date.UTC(y, m, 1));
                return ventanaPorDefecto("diaria", d);
            }
            if (chartPrefs.gran === "semanal") {
                /* Una semana (7 días) manteniendo la longitud de 70 días. */
                const ini = sumarDias(fechaDeIso(ventana.desde), direccion * 7);
                const fin = sumarDias(fechaDeIso(ventana.hasta), direccion * 7);
                return {
                    desde: isoDe(ini), hasta: isoDe(fin),
                    etiqueta: diaCortoIso(isoDe(ini)) + " – " + diaCortoIso(isoDe(fin)),
                    modo: "10-semanas"
                };
            }
            /* Un año. */
            const base = fechaDeIso(ventana.desde);
            return ventanaPorDefecto("mensual", new Date(Date.UTC(base.getUTCFullYear() + direccion, 0, 1)));
        }

        /* Días entre dos fechas ISO (inclusive-1). */
        function diasEntre(isoA, isoB) {
            const a = fechaDeIso(isoA), b = fechaDeIso(isoB);
            if (!a || !b) return 0;
            return Math.round((b.getTime() - a.getTime()) / 86400000);
        }

        /* ---------- 3. ¿Hay datos en esa dirección? ----------
           Se compara con los límites REALES del histórico, no con el mes
           visible: por eso la flecha izquierda se apaga en el primer día
           con datos y la derecha en el último. */
        function hayDatos(direccion) {
            if (!ventana || !limites) return false;
            /* La ventana pedida, ya desplazada, ¿tocaría algún dato? */
            const v = desplazar(direccion);
            if (!v) return false;
            if (direccion < 0) return v.hasta >= limites.min && v.desde < ventana.desde;
            return v.desde <= limites.max && v.hasta > ventana.hasta;
        }

        /* ---------- 4. Filtrar registros por ventana ---------- */
        function registrosEnVentana(regs) {
            return (regs || []).filter(r => {
                const iso = r.fecha ? String(r.fecha).slice(0, 10) : "";
                return iso && iso >= ventana.desde && iso <= ventana.hasta;
            });
        }

        /* ---------- 5. Animación breve de carga ---------- */
        let temporizador = null;
        function conAnimacion(fn) {
            clearTimeout(temporizador);
            const paneles = box.querySelectorAll("[data-panel-body]");
            paneles.forEach(p => p.classList.add("is-cargando"));
            if (motivosEl) motivosEl.classList.add("is-cargando");
            temporizador = setTimeout(() => {
                fn();
                paneles.forEach(p => p.classList.remove("is-cargando"));
                if (motivosEl) motivosEl.classList.remove("is-cargando");
            }, 340);
        }

        /* ---------- 6. Sincronizar la barra de herramientas ---------- */
        function sincronizarControles() {
            if (etiquetaEl) etiquetaEl.textContent = ventana.etiqueta;

            /* Chip de rango personalizado: solo si el usuario lo editó. */
            if (chipEl) chipEl.hidden = ventana.modo !== "personalizado";

            /* Los inputs SIEMPRE reflejan la ventana, para que fecha y
               etiqueta no puedan desincronizarse. */
            if (inpDesde) {
                inpDesde.min = limites.min;
                inpDesde.max = limites.max;
                inpDesde.value = ventana.desde;
            }
            if (inpHasta) {
                inpHasta.min = limites.min;
                inpHasta.max = limites.max;
                inpHasta.value = ventana.hasta;
            }

            if (btnPrev) {
                const activo = hayDatos(-1);
                btnPrev.disabled = !activo;
                btnPrev.title = activo ? "Periodo anterior" : "No hay datos anteriores";
            }
            if (btnNext) {
                const activo = hayDatos(1);
                btnNext.disabled = !activo;
                btnNext.title = activo ? "Periodo siguiente" : "No hay datos posteriores";
            }
        }

        /* ---------- 7. Pintar KPIs y paneles ---------- */
        function pintar() {
            if (!cache || !ventana) return;
            const regs = registrosEnVentana(cache.registros);
            const acumulado = acumuladoHistorico(regs);
            const diaria = serieDiariaHistorico(regs);

            /* Cada repintado reemplaza los canvas, así que las instancias
               anteriores se liberan ANTES de tocar el DOM: si no, Chart.js
               queda escuchando el resize de nodos huérfanos y al navegar
               entre bombas se acumulan dibujos superpuestos. */
            destruirHistoricos();

            sincronizarControles();

            /* KPIs de la ventana. Disponibilidad y Uso llevan fórmulas
               distintas y su título COMPLETO en el tooltip para que no se
               confundan: un período sin horas down puede dar 100 % de
               disponibilidad y un uso muy bajo, y eso es correcto. */
            const d = acumulado.disponibilidadPct;
            const u = acumulado.usoPct;
            /* La alerta de filas se pinta SOLO si hay filas que de verdad no
               cuadran con su objetivo (12 h por turno, 24 h legado). Un día
               parcial con un único turno de 12 h ya NO cuenta como fallo. */
            const alerta = acumulado.inconsistentes > 0
                ? `<div class="historial-card is-warn"><span>Filas que no suman las horas del turno</span><strong>${acumulado.inconsistentes}</strong></div>`
                : "";
            /* El detalle de turno parcial («12 / 24 h · Solo Diurno») NO se
               pinta como bloque: vive SOLO en el tooltip de la barra del día
               (ver `serieDiariaHistorico` → `detalleTurnos`). Cuando ese <p>
               existía en la plantilla ocupaba la celda superior derecha de la
               grilla de 2 columnas y empujaba «Horas por estado» debajo de
               los KPIs. */
            if (resumenEl) {
                resumenEl.innerHTML = `
                    <div class="historial-card is-kpi" title="(Operativas + Stand By) / (Operativas + Stand By + Down)">
                        <span>Disponibilidad</span><strong>${d != null ? d + "%" : "--"}</strong></div>
                    <div class="historial-card is-kpi" title="Operativas / (Operativas + Stand By)">
                        <span>Uso</span><strong>${u != null ? u + "%" : "--"}</strong></div>
                    <div class="historial-card is-kpi"><span>Horas operando</span><strong>${acumulado.horasOperacion} h</strong></div>
                    <div class="historial-card is-kpi"><span>Horas standby</span><strong>${acumulado.horasStandby} h</strong></div>
                    <div class="historial-card is-kpi"><span>Horas down</span><strong>${acumulado.horasDown} h</strong></div>
                    <div class="historial-card is-kpi"><span>Días reportados</span><strong>${acumulado.dias}</strong></div>
                    ${alerta}`;
            }

            const pill = (lista, color, titulo) => lista && lista.length
                ? `<div class="historial-motivos"><span class="historial-motivos-title" style="color:${color}">${titulo}</span>
                    ${lista.map(m => `<span class="historial-motivo">${m.codigo ? m.codigo + " · " : ""}${m.etiqueta || "Sin código"} <b>${m.horas} h</b></span>`).join("")}</div>`
                : "";
            if (motivosEl) {
                motivosEl.innerHTML = pill(acumulado.motivosStandby, CHART_COLORES.standby, "Top standby")
                    + pill(acumulado.motivosDown, CHART_COLORES.down, "Top down");
            }

            /* Panel A: barras o línea. Sin datos -> huecos, no ceros. */
            const serie = agruparSerie(diaria, chartPrefs.gran);
            const cuerpoA = box.querySelector('.chart-panel[data-panel="A"] [data-panel-body]');
            const hayChart = typeof Chart !== "undefined";
            const tituloA = box.querySelector('.chart-panel[data-panel="A"] [data-panel-titulo]');
            if (tituloA) {
                tituloA.textContent = chartPrefs.tipo === "barras" ? "Horas por estado" : "Uso";
            }

            /* EJE CON HUECOS. En la vista diaria `agruparSerie` solo devuelve
               los días con registro, así que un día sin reporte desaparecía
               del eje y el hueco se confundía con "no había periodo". Aquí se
               completa el calendario de la ventana: los días ausentes entran
               como `sinReporte` y sus series van a `null`.
               Un periodo CON registro y todo a cero NO es un hueco: es un
               cero real y se dibuja como tal. */
            const eje = ejeConHuecos(serie, ventana, chartPrefs.gran);
            const totales = eje.map(r => (r.sinReporte ? 0
                : (Number(r.horasOperacion) || 0) + (Number(r.horasStandby) || 0) + (Number(r.horasDown) || 0)));
            const hayHuecos = eje.some(r => r.sinReporte);

            if (cuerpoA) {
                if (!serie.length) {
                    cuerpoA.innerHTML = `<p class="mapa-empty">[POR DEFINIR] Sin registros en este periodo.</p>`;
                } else if (!hayChart) {
                    /* Respaldo sin Chart.js: los generadores SVG de siempre. */
                    if (chartPrefs.tipo === "barras") {
                        cuerpoA.innerHTML = chartBarras(serie, {
                            series: [
                                { clave: "operación", color: CHART_COLORES.operativo, valores: serie.map(r => r.horasOperacion) },
                                { clave: "standby", color: CHART_COLORES.standby, valores: serie.map(r => r.horasStandby) },
                                { clave: "down", color: CHART_COLORES.down, valores: serie.map(r => r.horasDown) }
                            ],
                            granularidad: chartPrefs.gran,
                            ventana,
                            limiteDatos: limites,
                            aria: `Horas de operación, standby y down por ${chartPrefs.gran}`
                        });
                    } else {
                        cuerpoA.innerHTML = chartLinea(
                            serie.map(r => ({ etiqueta: r.etiqueta, valor: r.usoPct })),
                            { min: 0, max: 100, sufijo: "%", aria: "Uso porcentual en el tiempo" }
                        );
                    }
                } else if (chartPrefs.tipo === "barras") {
                    cuerpoA.innerHTML = histCanvasHtml("estados", {
                        etiquetas: eje.map(r => r.etiqueta),
                        operacion: eje.map(r => (r.sinReporte ? null : r.horasOperacion)),
                        standby: eje.map(r => (r.sinReporte ? null : r.horasStandby)),
                        down: eje.map(r => (r.sinReporte ? null : r.horasDown)),
                        sinReporte: eje.map(r => !!r.sinReporte),
                        /* Detalle de turnos por día: alimenta la línea
                           «Parcial 12 / 24 h · Diurno: 12 h · Nocturno:
                           pendiente» dentro del tooltip, sin añadir bloques
                           al layout. */
                        detalleTurnos: eje.map(r => r.detalleTurnos || []),
                        dosTurnos: eje.map(r => (r.turnos || []).length >= 2),
                        yMax: maximoRedondoHoras(Math.max(1, ...totales))
                    }, { alto: 220, aria: `Horas de operación, standby y down por ${chartPrefs.gran}` })
                        + leyendaEstadosHtml(hayHuecos);
                } else {
                    cuerpoA.innerHTML = histCanvasHtml("disponibilidad", {
                        etiquetas: eje.map(r => r.etiqueta),
                        valores: eje.map(r => (r.sinReporte ? null : r.usoPct))
                    }, { alto: 220, aria: "Uso porcentual en el tiempo" })
                        + `<div class="hist-leyenda">
                            <span class="hist-leyenda-item"><i style="background:${CHART_COLORES.operativo}"></i>Uso (%)</span>
                            <span class="hist-leyenda-nota">Operativas / (Operativas + Stand By) · un hueco es un periodo sin reporte</span>
                        </div>`;
                }
            }

            /* Panel B: DOS bloques separados, cada uno con su lista de motivos.
               Formato pedido por el cliente:
                 POR STANDBY
                   23 · POR SISTEMA ......... 440 h
                   24 · NIVEL ................ 20 h
                 POR DOWN
                   Falla general de la bomba . 48 h
               Se muestra el CÓDIGO y su DESCRIPCIÓN: el código solo no
               comunica y la descripción sola no permite cruzar con el
               formato de campo. */
            const cuerpoB = box.querySelector('.chart-panel[data-panel="B"] [data-panel-body]');
            if (cuerpoB) {
                const bloque = (titulo, lista, color) => {
                    if (!lista || !lista.length) {
                        return `<div class="causas-bloque">
                            <div class="causas-cab" style="--causas-color:${color}">
                                <span class="causas-punto"></span>${titulo}
                            </div>
                            <p class="mapa-empty">[POR DEFINIR] Sin registros en este periodo.</p>
                        </div>`;
                    }
                    const filas = lista.map(m => {
                        const etiqueta = m.etiqueta && m.etiqueta !== "Sin código" ? m.etiqueta : "";
                        return `<li class="causas-item">
                            ${m.codigo ? `<span class="causas-cod">${m.codigo}</span>` : ""}
                            <span class="causas-desc">${etiqueta || "Sin código"}</span>
                            <span class="causas-horas">${m.horas} h</span>
                        </li>`;
                    }).join("");
                    /* La lista de horas se conserva SIEMPRE bajo la gráfica:
                       el valor exacto alineado en columna es más fácil de
                       comparar que un tooltip, y el ancho de la ficha no
                       siempre permite leer una barra horizontal con su
                       etiqueta dentro. La gráfica aporta la comparación
                       visual; la lista, el número exacto. */
                    const datosGrafica = {
                        color,
                        filas: lista.slice(0, 8).map(m => ({
                            texto: [m.codigo ? m.codigo + " ·" : "", (m.etiqueta && m.etiqueta !== "Sin código") ? m.etiqueta : "Sin código"]
                                .filter(Boolean).join(" ").trim(),
                            horas: Number(m.horas) || 0
                        }))
                    };
                    const grafica = (typeof Chart === "undefined")
                        ? chartBarras(datosGrafica.filas.map(f => ({ etiqueta: f.texto, valor: f.horas })), {
                            modo: "horizontales", aria: `${titulo}: horas por motivo`
                        })
                        : histCanvasHtml("motivos", datosGrafica, {
                            /* Alto proporcional al número de motivos: con una
                               altura fija, dos motivos quedaban flotando en
                               un panel enorme y ocho se aplastaban. */
                            alto: Math.max(96, datosGrafica.filas.length * 34 + 30),
                            aria: `${titulo}: horas por motivo`
                        });
                    return `<div class="causas-bloque">
                        <div class="causas-cab" style="--causas-color:${color}">
                            <span class="causas-punto"></span>${titulo}
                        </div>
                        ${grafica}
                        <ul class="causas-lista">${filas}</ul>
                    </div>`;
                };
                cuerpoB.innerHTML = bloque("Por Standby", acumulado.desgloseStandby, CHART_COLORES.standby)
                    + bloque("Por Down", acumulado.desgloseDown, CHART_COLORES.down)
                    + desgloseTurnosHtml(regs);
            }

            /* Los canvas ya están en el DOM: ahora Chart.js puede medir su
               contenedor y dibujar. */
            pintarHistoricos(box);
        }

        /* ---------- 8. Ir a la ventana por defecto del tab activo ----------
           Descarta cualquier rango personalizado. */
        function irADefecto(conAnimacionActiva) {
            ancla = fechaDeIso(limites.max);
            ventana = ventanaPorDefecto(chartPrefs.gran, ancla);
            if (conAnimacionActiva) conAnimacion(pintar);
            else pintar();
        }

        /* ---------- 9. Controles ---------- */
        box.querySelectorAll("[data-gran]").forEach(tab => {
            tab.addEventListener("click", () => {
                const gran = tab.dataset.gran;
                if (gran === chartPrefs.gran) return;
                chartPrefs.gran = gran;
                box.querySelectorAll("[data-gran]").forEach(t => {
                    const on = t === tab;
                    t.classList.toggle("is-active", on);
                    t.setAttribute("aria-selected", on ? "true" : "false");
                });
                /* Cambiar de tab SIEMPRE descarta el rango personalizado y
                   carga la ventana por defecto del tab nuevo. */
                irADefecto(true);
            });
        });

        box.querySelectorAll('[data-panel="A"] [data-tipo]').forEach(btn => {
            btn.addEventListener("click", () => {
                const tipo = btn.dataset.tipo;
                if (tipo === chartPrefs.tipo) return;
                chartPrefs.tipo = tipo;
                box.querySelectorAll('[data-panel="A"] [data-tipo]').forEach(b => {
                    const on = b === btn;
                    b.classList.toggle("is-active", on);
                    b.setAttribute("aria-selected", on ? "true" : "false");
                });
                conAnimacion(pintar);
            });
        });

        if (btnPrev) {
            btnPrev.addEventListener("click", () => {
                const v = desplazar(-1);
                if (!v) return;
                ventana = v;
                conAnimacion(pintar);
            });
        }
        if (btnNext) {
            btnNext.addEventListener("click", () => {
                const v = desplazar(1);
                if (!v) return;
                ventana = v;
                conAnimacion(pintar);
            });
        }

        /* Etiqueta clicable: vuelve a la ventana por defecto. */
        if (etiquetaEl) {
            etiquetaEl.addEventListener("click", () => irADefecto(true));
        }

        const aplicarRango = () => {
            const d1 = inpDesde ? inpDesde.value : "";
            const d2 = inpHasta ? inpHasta.value : "";
            if (!d1 || !d2) return;
            let desde = d1, hasta = d2;
            /* Si están invertidos se intercambian. */
            if (desde > hasta) { const t = desde; desde = hasta; hasta = t; }
            /* Nunca fuera de los límites del histórico. */
            if (desde < limites.min) desde = limites.min;
            if (hasta > limites.max) hasta = limites.max;
            ventana = {
                desde, hasta,
                etiqueta: diaCortoIso(desde) + " – " + diaCortoIso(hasta),
                modo: "personalizado"
            };
            conAnimacion(pintar);
        };
        if (inpDesde) inpDesde.addEventListener("change", aplicarRango);
        if (inpHasta) inpHasta.addEventListener("change", aplicarRango);

        if (btnReset) {
            btnReset.addEventListener("click", () => irADefecto(true));
        }

        /* ---------- 10. Carga inicial ---------- */
        const ready = getHistorialEstacion(estacionId);
        ready.then(data => {
            cache = data;
            if (loadingEl) loadingEl.remove();
            if (badge) badge.textContent = data.fuente;

            const regs = data.registros || [];
            if (!regs.length) {
                if (analitica) {
                    analitica.outerHTML = `<p class="mapa-empty">[POR DEFINIR] Sin histórico de operación para esta bomba.</p>`;
                }
                if (etiquetaEl) etiquetaEl.textContent = "[POR DEFINIR]";
                return;
            }

            /* Límites reales del histórico. */
            const fechas = regs.map(r => String(r.fecha).slice(0, 10)).filter(Boolean).sort();
            limites = { min: fechas[0], max: fechas[fechas.length - 1] };

            /* Restaurar los tabs al estado guardado. */
            box.querySelectorAll("[data-gran]").forEach(t => {
                const on = t.dataset.gran === chartPrefs.gran;
                t.classList.toggle("is-active", on);
                t.setAttribute("aria-selected", on ? "true" : "false");
            });
            box.querySelectorAll('[data-panel="A"] [data-tipo]').forEach(b => {
                const on = b.dataset.tipo === chartPrefs.tipo;
                b.classList.toggle("is-active", on);
                b.setAttribute("aria-selected", on ? "true" : "false");
            });

            /* Primera carga: ventana por defecto del tab guardado. */
            irADefecto(false);
        });
    }

    /* ---------- Buscador rapido de estaciones (cabecera de la ficha) ----------
       Permite saltar de una bomba a otra sin cerrar la hoja ni volver al mapa.
       Filtra por TAJO o por NOMBRE/CODIGO de estacion (p. ej. "BOM-21",
       "Embalse 140"). Se implementa como combobox accesible:

         - input de texto  -> filtra la lista al escribir
         - lista de opciones -> clic (o Enter/flechas) carga la estacion
         - al elegir, la ficha se re-renderiza en el sitio y el mapa vuela
           al tajo de la estacion elegida.

       No inventa datos: el indice sale de las estaciones ya cargadas
       (SharePoint o fuente activa). */
    function estacionesParaBuscador() {
        const stations = (operationalMapState && operationalMapState.stations) || CONFIG.estaciones || [];
        const tajos = CONFIG.tajos || [];
        const nombreTajo = id => {
            const t = tajos.find(x => x.id === id);
            return t ? t.nombre : (id || "[SIN TAJO]");
        };
        return stations
            .filter(s => s && s.id)
            .map(s => ({
                id: s.id,
                nombre: s.nombre || s.id,
                tajoId: s.tajoId || "",
                tajoNombre: nombreTajo(s.tajoId),
                estado: s.estado || "",
                /* El NIVEL es lo que distingue dos bombas del mismo tajo:
                   en Tabaco hay 3 (uno por nivel) y sin el no se sabe cual
                   es cual. Se muestra en la opcion y se puede buscar por el. */
                nivel: s.nivel || "",
                equipo: s.equipoId || ""
            }))
            .sort((a, b) => String(a.tajoNombre).localeCompare(String(b.tajoNombre), "es", { sensitivity: "base" })
                || String(a.id).localeCompare(String(b.id), "es", { sensitivity: "base", numeric: true }));
    }

    /* Texto normalizado para comparar sin acentos ni mayusculas. */
    function normalizarTextoBusqueda(texto) {
        return String(texto || "")
            .toLowerCase()
            .normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "")
            .trim();
    }

    function buscarEstaciones(consulta, limite) {
        const lista = estacionesParaBuscador();
        const q = normalizarTextoBusqueda(consulta);
        if (!q) return lista.slice(0, limite || 40);
        // Coincidencia por palabras: cada termino debe aparecer en el texto
        // (tajo + nombre + codigo). Asi "embalse 140" y "140 embalse" funcionan.
        const terminos = q.split(/\s+/).filter(Boolean);
        const encontrados = lista.filter(item => {
            const heno = normalizarTextoBusqueda(`${item.id} ${item.nombre} ${item.tajoId} ${item.tajoNombre} ${item.nivel}`);
            return terminos.every(t => heno.indexOf(t) !== -1);
        });
        return encontrados.slice(0, limite || 40);
    }

    /* HTML del buscador. Va en la cabecera de la ficha, alineado a la derecha,
       a la altura del titulo, en formato caja compacta con icono de lupa. */
    function buscadorEstacionesHtml(station) {
        const actual = estacionesParaBuscador().find(s => s.id === station.id);
        const etiqueta = actual ? `${actual.id} · ${actual.tajoNombre}` : station.id;
        return `<div class="detalle-buscador" data-buscador-estaciones>
            <div class="detalle-buscador-campo">
                <i class="fas fa-search detalle-buscador-lupa" aria-hidden="true"></i>
                <input type="text" id="detalle-buscador-input" class="detalle-buscador-input"
                       placeholder="Buscar bomba o tajo" title="Bomba actual: ${etiqueta}"
                       autocomplete="off" spellcheck="false" aria-autocomplete="list"
                       aria-label="Buscar bomba o tajo"
                       role="combobox" aria-expanded="false" aria-controls="detalle-buscador-lista"
                       value="">
                <button type="button" class="detalle-buscador-clear" data-buscador-clear
                        aria-label="Limpiar búsqueda" hidden><i class="fas fa-times"></i></button>
            </div>
            <ul class="detalle-buscador-lista" id="detalle-buscador-lista" role="listbox" hidden></ul>
        </div>`;
    }

    /* Engancha el buscador de la ficha abierta. */
    function bindBuscadorEstaciones() {
        const cont = document.querySelector("[data-buscador-estaciones]");
        if (!cont) return;
        const input = cont.querySelector(".detalle-buscador-input");
        const lista = cont.querySelector(".detalle-buscador-lista");
        const clear = cont.querySelector("[data-buscador-clear]");
        if (!input || !lista) return;

        let indiceActivo = -1;
        let opcionesVisibles = [];

        function cerrar() {
            lista.hidden = true;
            lista.innerHTML = "";
            opcionesVisibles = [];
            indiceActivo = -1;
            input.setAttribute("aria-expanded", "false");
        }

        function pintar(consulta) {
            const resultados = buscarEstaciones(consulta, 40);
            opcionesVisibles = resultados;
            indiceActivo = -1;
            if (!resultados.length) {
                lista.innerHTML = `<li class="detalle-buscador-vacio" role="option" aria-disabled="true">
                    Sin estaciones para «${consulta}»</li>`;
                lista.hidden = false;
                input.setAttribute("aria-expanded", "true");
                return;
            }
            /* Agrupado por tajo, para que se vea de un vistazo el corredor
               al que pertenece cada bomba. */
            let html = "";
            let tajoActual = null;
            resultados.forEach((item, i) => {
                if (item.tajoNombre !== tajoActual) {
                    tajoActual = item.tajoNombre;
                    html += `<li class="detalle-buscador-grupo" role="presentation">${tajoActual}</li>`;
                }
                const st = CONFIG.estadosEstacion[item.estado] || { color: "#6c757d" };
                /* El nivel solo se muestra como chip si el NOMBRE no lo trae
                   ya (muchos nombres son "Estación Tabaco B3 +60 N"). */
                const nivelSuelto = item.nivel
                    && normalizarTextoBusqueda(item.nombre).indexOf(normalizarTextoBusqueda(item.nivel)) === -1
                    ? item.nivel
                    : "";
                html += `<li class="detalle-buscador-opcion" role="option" data-estacion-id="${item.id}"
                            data-indice="${i}" aria-selected="false">
                    <span class="line-state-dot" style="background:${st.color}"></span>
                    <strong>${item.id}</strong>
                    ${nivelSuelto ? `<span class="detalle-buscador-nivel">${nivelSuelto}</span>` : ""}
                    <span class="detalle-buscador-nombre">${item.nombre}</span>
                </li>`;
            });
            lista.innerHTML = html;
            lista.hidden = false;
            input.setAttribute("aria-expanded", "true");
        }

        function resaltar() {
            const nodos = lista.querySelectorAll(".detalle-buscador-opcion");
            nodos.forEach(n => n.setAttribute("aria-selected", "false"));
            if (indiceActivo < 0 || !nodos[indiceActivo]) {
                input.removeAttribute("aria-activedescendant");
                return;
            }
            nodos[indiceActivo].setAttribute("aria-selected", "true");
            nodos[indiceActivo].scrollIntoView({ block: "nearest" });
        }

        function elegir(estacionId) {
            const item = estacionesParaBuscador().find(s => s.id === estacionId);
            cerrar();
            input.value = "";
            if (clear) clear.hidden = true;
            if (!operationalMapState) { showEstacion(estacionId); return; }
            /* 1) Volar a las COORDENADAS DE LA BOMBA (no al centro del tajo).
                  Es imprescindible cuando un tajo tiene varias bombas en
                  niveles distintos: en Tabaco, BOM-01 (nivel -180 N) y la
                  bomba del nivel 3 que va al sumidero estan en puntos
                  distintos, y centrar en el tajo mostraba siempre el mismo.
                  Escala de referencia: ~200 m, igual que al pulsar un tajo. */
            const st = (operationalMapState.stations || []).find(s => s.id === estacionId);
            const tieneCoords = st && Number.isFinite(st.lat) && Number.isFinite(st.lng);
            if (tieneCoords) {
                const zoomBomba = zoomParaEscalaMetros(
                    (CONFIG.mapa && CONFIG.mapa.zoomEscalaMetros) || 100,
                    st.lat
                );
                const zoomObjetivo = Math.min(
                    (CONFIG.mapa && CONFIG.mapa.maxZoom) || 19,
                    Math.max(zoomBomba, 0)
                );
                operationalMapState.map.flyTo([st.lat, st.lng], zoomObjetivo, { duration: duracionVuelo() });
                /* 1b) DESPLEGAR EL CLUSTER. Varias bombas del mismo nivel
                       comparten punto (Tabaco -60 N: BOM-04/05/06 a 0 m;
                       +60 N: BOM-07/08/09 a 0-5 m). A 200 m el umbral de
                       agrupacion las junta en un solo marcador "3" y la
                       bomba buscada no existe como marcador. Tras el vuelo
                       se abre el abanico para que quede visible y resaltada. */
                window.setTimeout(() => {
                    try { enfocarEstacionDesplegando(estacionId); } catch (error) { /* no critico */ }
                }, 1000);
            } else {
                /* Sin coordenadas propias: ultimo recurso, el tajo. */
                const tajo = (CONFIG.tajos || []).find(t => t.id === (item && item.tajoId));
                if (tajo && tajoCenter(tajo)) flyToTajo(tajo);
            }
            /* 2) Cargar la ficha de la nueva estacion sin cerrar la hoja. */
            showEstacion(estacionId);
        }

        input.addEventListener("focus", () => pintar(input.value));
        input.addEventListener("input", () => {
            if (clear) clear.hidden = !input.value;
            pintar(input.value);
        });
        input.addEventListener("keydown", event => {
            const total = opcionesVisibles.length;
            if (event.key === "ArrowDown" || event.key === "ArrowUp") {
                if (lista.hidden) pintar(input.value);
                if (!opcionesVisibles.length) return;
                event.preventDefault();
                indiceActivo = event.key === "ArrowDown"
                    ? (indiceActivo + 1) % opcionesVisibles.length
                    : (indiceActivo - 1 + opcionesVisibles.length) % opcionesVisibles.length;
                resaltar();
                return;
            }
            if (event.key === "Enter") {
                if (indiceActivo >= 0 && opcionesVisibles[indiceActivo]) {
                    event.preventDefault();
                    elegir(opcionesVisibles[indiceActivo].id);
                } else if (total === 1) {
                    event.preventDefault();
                    elegir(opcionesVisibles[0].id);
                }
                return;
            }
            if (event.key === "Escape") {
                if (!lista.hidden) { event.stopPropagation(); cerrar(); }
                return;
            }
        });
        lista.addEventListener("mousedown", event => {
            const opcion = event.target.closest("[data-estacion-id]");
            if (!opcion) return;
            // mousedown: se adelanta al blur del input y evita que se cierre antes.
            event.preventDefault();
            elegir(opcion.getAttribute("data-estacion-id"));
        });
        clear?.addEventListener("click", () => {
            input.value = "";
            clear.hidden = true;
            cerrar();
            input.focus();
        });
        input.addEventListener("blur", () => {
            // Retardo minimo para que el clic en una opcion llegue primero.
            window.setTimeout(() => { if (!cont.contains(document.activeElement)) cerrar(); }, 120);
        });
        cont.addEventListener("keydown", event => { if (event.key === "Escape") cerrar(); });
    }

    /* ---------- Carrusel de fotos (ficha de estacion y panel de nivel) ----------
       Componente unico que sirve en los dos sitios:
         - ficha de estacion: fotos del nivel al que pertenece la bomba
         - panel de nivel:    panoramica del banco

       COMPORTAMIENTO
         - 0 fotos  -> no se pinta nada (el hueco desaparece, sin caja vacia)
         - 1 foto   -> imagen estatica, sin controles ni autoplay
         - N fotos  -> carrusel con slide cada 2 s, puntos de paginacion y
                       navegacion por clic. Se detiene al pasar el cursor o
                       al enfocar (accesibilidad) y respeta
                       prefers-reduced-motion: en ese caso no autoavanza.

       ESTRUCTURA
         <div class="foto-carrusel" data-foto-carrusel>
           <div class="fc-pista">   <- se desplaza con transform
             <img> <img> <img>
           </div>
           <button class="fc-prev"> <button class="fc-next">
           <div class="fc-puntos"> <button>... </div>
         </div> */
    const carruselesMap = new WeakMap();

    function carruselFotosHtml(fotos, opciones) {
        const opts = opciones || {};
        const lista = (fotos || []).filter(f => f && f.url);
        if (!lista.length) return "";
        const id = "fc-" + Math.random().toString(36).slice(2, 9);
        const varias = lista.length > 1;
        /* Sin sufijo especial para "una sola foto": la caja y el recorte son
           los mismos con 1 o con N imagenes. Antes se agregaba .fc-unica, que
           cambiaba a object-fit: contain y dejaba franjas vacias dentro del
           marco. Para ver la foto completa esta el boton de zoom. */
        const clase = opts.clase || "";

        /* DIAPOSITIVAS CON CARGA BAJO DEMANDA.
           Ninguna diapositiva lleva `src` en el HTML: la decision se toma en
           `cargarSlide`, que ya sabe si la miniatura esta en la cache del
           navegador. Las URL viajan en atributos `data-` hasta que el
           usuario navega hasta ellas. Antes se pedian TODAS las vistas
           previas al abrir el panel (4 en B2) y la primera foto competia por
           el ancho de banda con las otras tres; ahora se pide una sola.

           `data-mini` es la MINIATURA (resolution=0). NO se pide siempre:
           solo se pinta si el globo del mapa ya la habia descargado. Si no
           esta en cache, pedirla seria una peticion EXTRA (118 KB) antes de
           la vista previa (298 KB) y la foto tardaria mas. */
        /* ALT VACIO HASTA QUE LA IMAGEN EXISTE.
           Un <img> SIN `src` no es una imagen: el navegador no pinta nada
           salvo el icono de imagen rota y el TEXTO del atributo `alt`, que
           aparecia al costado del marco mientras la vista previa viajaba
           desde SharePoint. Daba la impresion de que la foto estaba rota.

           La solucion: el nombre se guarda en `data-alt` y solo se escribe
           en `alt` cuando la imagen ya se puede mostrar. El nombre accesible
           no se pierde: viaja en `aria-label` de la FIGURA, asi que los
           lectores de pantalla lo anuncian igual desde el primer momento. */
        const slides = lista.map((f, i) => {
            const previa = f.previewUrl || f.url;
            const mini = f.thumbnailUrl || "";
            const nombre = f.titulo || f.nombre || "Foto";
            return `
            <figure class="fc-slide${i === 0 ? " is-cargando" : ""}" data-fc-slide="${i}"
                    role="img" aria-label="${escaparAtributo(nombre)}">
                <img data-src="${escaparAtributo(previa)}"
                     data-mini="${escaparAtributo(mini)}"
                     data-original="${escaparAtributo(f.originalUrl || f.url)}"
                     data-alt="${escaparAtributo(nombre)}"
                     alt=""
                     loading="${i === 0 ? "eager" : "lazy"}"
                     decoding="async" draggable="false">
            </figure>`;
        }).join("");

        const puntos = varias ? `<div class="fc-puntos" role="tablist" aria-label="Fotos">
            ${lista.map((f, i) => `<button type="button" class="fc-punto ${i === 0 ? "is-active" : ""}"
                data-fc-ir="${i}" role="tab" aria-selected="${i === 0 ? "true" : "false"}"
                aria-label="Foto ${i + 1} de ${lista.length}"></button>`).join("")}
        </div>` : "";

        const flechas = varias ? `
            <button type="button" class="fc-flecha fc-prev" data-fc-prev aria-label="Foto anterior">
                <i class="fas fa-chevron-left"></i>
            </button>
            <button type="button" class="fc-flecha fc-next" data-fc-next aria-label="Foto siguiente">
                <i class="fas fa-chevron-right"></i>
            </button>` : "";

        /* Boton de ZOOM: abre la foto actual a tamano real en un visor
           flotante. Va siempre visible (tambien con una sola foto) porque
           su utilidad es justamente ampliar el detalle. */
        const zoomBtn = `<button type="button" class="fc-zoom" data-fc-zoom
                aria-label="Ampliar foto" title="Ampliar foto">
                <i class="fas fa-search-plus"></i>
            </button>`;

        /* URLs en un data-attribute para que el visor sepa que ampliar.
           `previewUrl` es lo que se muestra; `originalUrl` es lo que se
           descarga la lupa. Se guardan las dos porque la lupa debe abrir el
           ORIGINAL de la foto que el usuario esta viendo, no otra. */
        const urls = escaparAtributo(JSON.stringify(lista.map(f => ({
            url: f.originalUrl || f.url,
            previewUrl: f.previewUrl || f.url,
            originalUrl: f.originalUrl || f.url,
            titulo: f.titulo || f.nombre || ""
        }))));

        return `<div class="foto-carrusel ${clase}" id="${id}" data-foto-carrusel
                     data-fc-total="${lista.length}"
                     data-fc-intervalo="${opts.intervalo || 3000}"
                     data-fc-fotos="${urls}">
            <div class="fc-pista">${slides}</div>
            ${flechas}
            ${puntos}
            ${zoomBtn}
        </div>`;
    }

    /* Escapa texto para meterlo en un atributo HTML. */
    function escaparAtributo(texto) {
        return String(texto == null ? "" : texto)
            .replace(/&/g, "&amp;").replace(/"/g, "&quot;")
            .replace(/</g, "&lt;").replace(/>/g, "&gt;");
    }

    /* Engancha todos los carruseles de un contenedor (o del documento). */
    function iniciarCarruseles(raiz) {
        const cont = raiz || document;
        /* Si la vista previa no se puede generar (tipo de archivo no
           soportado por el manejador, archivo renombrado, 404...), la caja
           ofrece «Abrir original» en lugar de una imagen rota.

           NO se descarga el original automáticamente: antes, al fallar la
           vista previa, se pedía el archivo completo (hasta 680 KB) sin que
           el usuario lo hubiera pedido, justo en el peor momento. Ahora el
           archivo completo solo baja si el usuario pulsa «Abrir original»
           o la lupa. */
        (cont.querySelectorAll ? cont.querySelectorAll("[data-foto-carrusel] img[data-original]") : [])
            .forEach(img => {
                if (img.dataset.fcFallback === "1") return;
                img.dataset.fcFallback = "1";
                img.addEventListener("error", () => {
                    /* El fallo de la MINIATURA no es definitivo: la vista
                       previa puede funcionar perfectamente. Se descarta la
                       miniatura rota y se deja el hueco a la espera de la
                       vista previa; solo un fallo de la vista previa (o del
                       original) muestra «Abrir original». */
                    if (img.dataset.fase === "mini") {
                        img.dataset.fase = "";
                        img.removeAttribute("src");
                        return;
                    }
                    img.dataset.fase = "error";
                    const slide = img.closest(".fc-slide");
                    if (slide) slide.classList.remove("is-cargando");
                    if (!slide) return;
                    const original = img.getAttribute("data-original");
                    slide.classList.add("fc-slide-error");
                    slide.innerHTML = `<a class="fc-abrir-original"
                        href="${escaparAtributo(original || "#")}" target="_blank" rel="noopener">
                        <i class="fas fa-external-link-alt"></i> Abrir original</a>`;
                });
            });

        (cont.querySelectorAll ? cont.querySelectorAll("[data-foto-carrusel]") : [])
            .forEach(caja => {
                if (caja.dataset.fcListo === "1") return;
                caja.dataset.fcListo = "1";

                let indice = 0;
                let timer = null;

                const slides = Array.from(caja.querySelectorAll(".fc-slide img"));

                /* Trae la vista previa de UNA diapositiva. Solo se llama para
                   la diapositiva que el usuario va a ver (la activa o la
                   siguiente), nunca para todas de golpe.

                   ORDEN DE PRIORIDAD:
                     1. La vista previa (resolution=1). Es la que se quiere
                        ver y la que se pide primero, siempre.
                     2. Si la MINIATURA de esta misma foto ya esta en la
                        cache del navegador (porque el globo del mapa paso
                        por encima), se pinta de inmediato como relleno y la
                        vista previa la sustituye al llegar. Es el caso
                        hover -> clic del pedido del cliente.
                     3. Si la miniatura NO esta en cache, no se pide: pedirla
                        seria una peticion extra (118 KB) que retrasa la
                        vista previa, que es lo que el usuario realmente
                        necesita ver.

                   Para saber si esta en cache sin descargarla se usa
                   `caches.match`... NO: el navegador no expone "esta en la
                   cache HTTP?". Se usa una marca propia: `HOVER.vistas`
                   registra las miniaturas que el globo ya pinto. */
                /* Marca la diapositiva como lista: quita el esqueleto y
                   escribe el nombre real en `alt` (antes estaba vacio a
                   proposito para que el navegador no pintara el texto). */
                function marcarLista(img) {
                    const slide = img.closest(".fc-slide");
                    if (slide) slide.classList.remove("is-cargando");
                    const nombre = img.getAttribute("data-alt");
                    if (nombre) img.alt = nombre;
                }

                function cargarSlide(i) {
                    const img = slides[i];
                    if (!img) return;
                    if (img.dataset.cargada === "1") return;
                    const final = img.getAttribute("data-src");
                    if (!final) return;
                    img.dataset.cargada = "1";

                    const slide = img.closest(".fc-slide");
                    if (slide) slide.classList.add("is-cargando");

                    const mini = img.getAttribute("data-mini");
                    if (mini && !img.getAttribute("src") && HOVER.vistas[mini]) {
                        img.dataset.fase = "mini";
                        img.onload = () => marcarLista(img);
                        img.src = mini;
                    }
                    if (img.getAttribute("src") === final) {
                        img.dataset.fase = "previa";
                        marcarLista(img);
                        return;
                    }

                    const alta = new Image();
                    alta.decoding = "async";
                    alta.onload = () => {
                        if (!img.isConnected) return;
                        img.dataset.fase = "previa";
                        img.onload = () => marcarLista(img);
                        img.src = final;
                        if (img.complete && img.naturalWidth > 0) marcarLista(img);
                    };
                    /* Falla la vista previa: NO se descarga el original solo.
                       Se deja el hueco y se ofrece «Abrir original», que es
                       el unico camino que descarga el archivo completo. */
                    alta.onerror = () => {
                        if (!img.isConnected) return;
                        img.dispatchEvent(new Event("error"));
                    };
                    alta.src = final;
                }

                /* La diapositiva activa, al instante; la siguiente, en
                   cuanto la primera ya está en camino (segundo plano). */
                cargarSlide(0);

                function abrirZoom() {
                    if (timer) { window.clearInterval(timer); timer = null; }
                    abrirVisorFoto(caja, indice);
                }

                /* El boton de ZOOM se engancha SIEMPRE, tambien cuando hay una
                   sola foto. Antes habia un `return` para total <= 1 y el boton
                   quedaba muerto justo en las fichas con una sola imagen. */
                caja.querySelector("[data-fc-zoom]")?.addEventListener("click", e => {
                    e.stopPropagation();
                    abrirZoom();
                });
                caja.querySelector(".fc-pista")?.addEventListener("click", abrirZoom);

                const total = Number(caja.dataset.fcTotal) || 0;
                if (total <= 1) return;   // sin navegacion: no hay carrusel

                const pista = caja.querySelector(".fc-pista");
                const puntos = Array.from(caja.querySelectorAll("[data-fc-ir]"));
                const intervalo = Number(caja.dataset.fcIntervalo) || 3000;
                const sinMovimiento = window.matchMedia
                    && window.matchMedia("(prefers-reduced-motion: reduce)").matches;

                let pausado = false;

                function pintar() {
                    if (pista) pista.style.transform = `translateX(-${indice * 100}%)`;
                    puntos.forEach((p, i) => {
                        p.classList.toggle("is-active", i === indice);
                        p.setAttribute("aria-selected", i === indice ? "true" : "false");
                    });
                }
                function ir(i) {
                    indice = ((i % total) + total) % total;
                    /* La foto que se va a ver se pide en ESTE momento; la
                       siguiente se adelanta para que el cambio no espere.
                       El resto no se descarga hasta que haga falta. */
                    cargarSlide(indice);
                    cargarSlide((indice + 1) % total);
                    pintar();
                }
                function siguiente() { ir(indice + 1); }

                function arrancar() {
                    if (sinMovimiento || timer) return;
                    timer = window.setInterval(siguiente, intervalo);
                }
                function parar() {
                    if (!timer) return;
                    window.clearInterval(timer);
                    timer = null;
                }

                caja.querySelector("[data-fc-prev]")?.addEventListener("click", e => {
                    e.stopPropagation(); ir(indice - 1);
                });
                caja.querySelector("[data-fc-next]")?.addEventListener("click", e => {
                    e.stopPropagation(); ir(indice + 1);
                });
                puntos.forEach(p => p.addEventListener("click", e => {
                    e.stopPropagation(); ir(Number(p.dataset.fcIr) || 0);
                }));

                /* Pausa al pasar el cursor o al entrar con el teclado: el
                   usuario esta mirando, no hay que moverle la foto. */
                caja.addEventListener("mouseenter", parar);
                caja.addEventListener("mouseleave", arrancar);
                caja.addEventListener("focusin", parar);
                caja.addEventListener("focusout", arrancar);

                /* Gesto tactil basico (swipe horizontal). */
                let x0 = null;
                caja.addEventListener("touchstart", e => {
                    x0 = e.touches && e.touches[0] ? e.touches[0].clientX : null;
                    parar();
                }, { passive: true });
                caja.addEventListener("touchend", e => {
                    if (x0 == null) return;
                    const x1 = e.changedTouches && e.changedTouches[0] ? e.changedTouches[0].clientX : x0;
                    const dx = x1 - x0;
                    if (Math.abs(dx) > 36) ir(dx < 0 ? indice + 1 : indice - 1);
                    x0 = null;
                    arrancar();
                }, { passive: true });

                carruselesMap.set(caja, { ir, parar, arrancar });
                pintar();
                arrancar();
            });
    }

    /* Detiene los temporizadores de los carruseles de un contenedor.
       Necesario al cerrar la hoja de detalle: si no, siguen corriendo en
       segundo plano sobre nodos ya eliminados. */
    function detenerCarruseles(raiz) {
        const cont = raiz || document;
        if (!cont.querySelectorAll) return;
        cont.querySelectorAll("[data-foto-carrusel]").forEach(caja => {
            const ctrl = carruselesMap.get(caja);
            if (ctrl) { ctrl.parar(); carruselesMap.delete(caja); }
        });
    }

    /* ---------- Visor de foto ampliada (lightbox) ----------
       Muestra la imagen a su TAMANO REAL: no se estira ni se recorta. Si la
       foto es mayor que la ventana, se ajusta por `max-width/max-height` con
       `object-fit: contain`, que conserva la proporcion.

       Se crea y se destruye en cada uso (no queda un modal oculto en el DOM).
       Cierra con: boton ✕, clic en el fondo, tecla Escape.
       Con varias fotos permite avanzar con las flechas del teclado. */
    function abrirVisorFoto(caja, indiceInicial) {
        let fotos = [];
        try {
            fotos = JSON.parse(caja.getAttribute("data-fc-fotos") || "[]");
        } catch (error) { fotos = []; }
        if (!fotos.length) return;

        let indice = Math.max(0, Math.min(fotos.length - 1, Number(indiceInicial) || 0));

        const visor = document.createElement("div");
        visor.className = "foto-visor";
        visor.setAttribute("role", "dialog");
        visor.setAttribute("aria-modal", "true");
        visor.setAttribute("aria-label", "Foto ampliada");

        function pintar() {
            const f = fotos[indice];
            const varias = fotos.length > 1;
            /* LUPA: muestra el ORIGINAL. El carrusel ya se vio en vista
               previa; ampliar tiene sentido solo con todos los pixeles.
               `previewUrl` queda de respaldo mientras el original carga, para
               que el visor no aparezca vacio. */
            const original = f.originalUrl || f.url;
            const vista = f.previewUrl || original;
            visor.innerHTML = `
                <button type="button" class="fv-cerrar" data-fv-cerrar aria-label="Cerrar">
                    <i class="fas fa-times"></i>
                </button>
                ${varias ? `<button type="button" class="fv-flecha fv-prev" data-fv-prev aria-label="Anterior">
                    <i class="fas fa-chevron-left"></i></button>` : ""}
                <figure class="fv-marco">
                    <img src="${escaparAtributo(vista)}" data-fv-original="${escaparAtributo(original)}"
                         alt="${escaparAtributo(f.titulo || "Foto ampliada")}">
                </figure>
                ${varias ? `<button type="button" class="fv-flecha fv-next" data-fv-next aria-label="Siguiente">
                    <i class="fas fa-chevron-right"></i></button>` : ""}
                ${varias ? `<div class="fv-contador">${indice + 1} / ${fotos.length}</div>` : ""}`;

            /* El original se pide SOLO al abrir el visor de esa foto. */
            const img = visor.querySelector("img[data-fv-original]");
            if (img && original && original !== vista) {
                const alta = new Image();
                alta.onload = () => { if (img.isConnected) img.src = original; };
                alta.src = original;
            }

            visor.querySelector("[data-fv-cerrar]")?.addEventListener("click", cerrar);
            visor.querySelector("[data-fv-prev]")?.addEventListener("click", e => {
                e.stopPropagation();
                indice = (indice - 1 + fotos.length) % fotos.length;
                pintar();
            });
            visor.querySelector("[data-fv-next]")?.addEventListener("click", e => {
                e.stopPropagation();
                indice = (indice + 1) % fotos.length;
                pintar();
            });
        }

        function alTeclear(event) {
            if (event.key === "Escape") { event.preventDefault(); cerrar(); return; }
            if (fotos.length < 2) return;
            if (event.key === "ArrowLeft") { indice = (indice - 1 + fotos.length) % fotos.length; pintar(); }
            if (event.key === "ArrowRight") { indice = (indice + 1) % fotos.length; pintar(); }
        }

        function cerrar() {
            document.removeEventListener("keydown", alTeclear);
            visor.remove();
        }

        // Clic en el fondo (fuera del marco) cierra.
        visor.addEventListener("click", event => {
            if (event.target === visor) cerrar();
        });
        document.addEventListener("keydown", alTeclear);

        pintar();
        /* DONDE SE MONTA EL VISOR.
           En PANTALLA COMPLETA el navegador solo pinta el subarbol del
           elemento en fullscreen. Si el visor se agregara a <body> y <body>
           no fuera ese elemento, quedaria fuera del subarbol pintado y no se
           veria (era el bug: la imagen "aparecia" al salir de fullscreen).
           Por eso se monta DENTRO del elemento en fullscreen quando existe;
           si no hay fullscreen, va a <body> como siempre. */
        const enFullscreen = document.fullscreenElement
            || document.webkitFullscreenElement
            || document.msFullscreenElement
            || null;
        (enFullscreen || document.body).appendChild(visor);
        visor.querySelector(".fv-cerrar")?.focus();
    }

    /* ---------- Ficha de una estación / bomba ----------
       `opciones` permite REUTILIZAR esta misma ficha para el booster de
       demostración, en lugar de mantener dos maquetas distintas:

         opciones.station   -> objeto ya construido (se usa tal cual)
         opciones.esBooster -> true para el booster simulado
         opciones.extraHtml -> HTML que se inserta DESPUÉS de la cabecera
                               (los indicadores de mantenimiento)

       Con `esBooster` la ficha cambia solo en lo que no aplica:
         - no pide fotos a la biblioteca (no se puede usar la foto de otra
           bomba para representar el booster): muestra el hueco reservado;
         - no pinta el histórico de operación ni el estado reportado,
           porque son datos de SharePoint y este equipo es simulado;
         - el selector de estado se muestra como etiqueta, no editable.
       El resto —cabecera, metadatos, proporción y comportamiento del
       carrusel— es exactamente el mismo componente. */
    function showEstacion(estacionId, opciones) {
        const op = opciones || {};
        const esBooster = op.esBooster === true;
        const station = op.station || (operationalMapState && operationalMapState.stations || CONFIG.estaciones || []).find(item => item.id === estacionId);
        const detail = document.getElementById("linea-detalle");
        if (!station || !detail) return;
        const state = CONFIG.estadosEstacion[station.estado]
            || (esBooster && !station.estado ? null : { label: station.estado || "[ESTADO]", color: "#6c757d" });
        const line = (operationalMapState && operationalMapState.lines || []).find(item => item.id === station.lineaId);
        const grupo = station.grupoId ? (operationalMapState.grupos || []).find(g => g.id === station.grupoId) : null;
        const tajo = (CONFIG.tajos || []).find(t => t.id === station.tajoId);
        const conexiones = station.tipo === "empalme" ? linesAtStation(station) : [];
        const otrasConexiones = conexiones.filter(item => item.id !== station.lineaId);
        const procedencia = station.fuente
            ? `${station.fuente}${isDemoItem(station) ? " ([DATO DE EJEMPLO])" : ""}`
            : isDemoItem(station)
                ? "Trazado manual proporcionado por el usuario ([DATO DE EJEMPLO])"
                : (station.fechaActualizacion || "Borrador local");
        const grupoNota = grupo
            ? `<p class="detalle-nota"><i class="fas fa-project-diagram"></i> Configuración en paralelo (${grupo.id}): la disposición lateral es <strong>esquemática, no la ubicación geográfica real</strong>. Pendiente de validación hidráulica.</p>`
            : "";
        const conexionesHtml = otrasConexiones.length
            ? `<div class="detalle-conexiones">
                   <span class="detalle-conexiones-label"><i class="fas fa-code-branch"></i> Comparte nodo con</span>
                   ${otrasConexiones.map(l => `<span class="conex-chip"><span class="line-state-dot" style="background:${lineState(l).color}"></span>${l.id}</span>`).join("")}
               </div>
               <p class="detalle-nota"><i class="fas fa-code-branch"></i> Esta bomba pertenece solo a ${station.lineaId}; las demás líneas comparten el nodo, no la bomba.</p>`
            : "";
        /* Metadatos de la cabecera. El booster usa los suyos: no tiene
           línea ni tajo asociados, pero sí ubicación, estado y corte. */
        const meta = esBooster
            ? (station.metaBooster || [])
            : [
                { icon: "fa-map-marker-alt", label: "Tajo", value: tajo ? tajo.nombre : (station.tajoId || "[POR DEFINIR]") },
                { icon: "fa-route", label: "Línea", value: station.lineaId || "[POR DEFINIR]" },
                { icon: "fa-clock", label: "Actualización", value: station.fechaActualizacion || "[FECHA]" }
            ];
        /* Nivel del equipo: dato real tomado de las fichas de campo.
           La altitud se retiro de la ficha por decision del cliente.
           El numero de equipo NO se repite aqui: ya va en el titulo. */
        const nivelItems = [];
        if (station.nivel) nivelItems.push({ icon: "fa-layer-group", label: "Nivel", value: station.nivel });
        const metaHtml = meta.concat(nivelItems)
            .map(m => `<div class="detalle-meta-item"><i class="fas ${m.icon}"></i><b>${m.label}</b><em>${m.value}</em></div>`).join("");

        /* Enlace inverso: desde la bomba se puede abrir su línea, igual que
           desde la línea se abre la bomba. Si la línea pertenece a un conjunto
           (EWP L5/L6), el botón lo dice y abre el resumen del conjunto. */
        const conjuntoDeEstaBomba = station.lineaId ? conjuntoDeLinea(station.lineaId) : null;
        const accionLineaHtml = (station.lineaId && !esBooster)
            ? `<button type="button" class="detalle-ver-linea" data-ver-linea="${escaparAtributo(station.lineaId)}"
                    title="Abrir la ficha de la ${conjuntoDeEstaBomba ? "conjunto" : "línea"} ${escaparAtributo(station.lineaId)}">
                   <i class="fas fa-route" aria-hidden="true"></i>
                   <span>${conjuntoDeEstaBomba ? "Ver conjunto" : "Ver línea"} <b>${escaparAtributo(conjuntoDeEstaBomba ? conjuntoDeEstaBomba.nombre : station.lineaId)}</b></span>
               </button>`
            : "";

        /* Selector de estado de la bomba: cambia el color de SU linea en el
           mapa y enciende o apaga el flujo animado de esa pista. */
        const OPciones = [
            { key: "operativo", label: "Operativo", color: CONFIG.estadosEstacion.operativo.color },
            { key: "standby",   label: "Standby",   color: CONFIG.estadosEstacion.standby.color },
            { key: "down",      label: "Down",      color: CONFIG.estadosEstacion.down.color }
        ];
        const estadoActual = ESTADO_BOMBA_A_LINEA[station.estado] ? station.estado :
            (station.estado === "alerta" ? "standby" : station.estado === "fuera-servicio" ? "down" : "operativo");

        /* CONTROL DE ACCESO: solo los roles con editarEstados ven los botones
           como accionables. Un Visualizador ve el estado como etiqueta no
           pulsable, pero SIN avisos de bloqueo: el usuario pidio quitar los
           mensajes de "solo lectura" para que la ficha quede limpia y muestre
           solo la informacion tecnica. El blindaje real sigue en
           cambiarEstadoBomba() y en SharePoint.
           El booster simulado NUNCA es editable: su estado no vive en
           SharePoint y no debe poder cambiarse desde aquí. */
        const puedeEditar = esBooster ? false : puedeEditarEstados();
        const estadoBtns = OPciones.map(o => {
            const activo = o.key === estadoActual;
            return puedeEditar
                ? `<button type="button" class="estado-bomba-btn ${activo ? "is-active" : ""}"
                        data-estado-bomba="${o.key}" data-estacion="${station.id}"
                        style="--estado-btn-color:${o.color}">
                    <span class="line-state-dot" style="background:${o.color}"></span>${o.label}
                </button>`
                // Sin permiso: etiqueta, sin boton ni manejador ni tooltip de rol.
                : `<span class="estado-bomba-btn is-readonly ${activo ? "is-active" : ""}"
                        style="--estado-btn-color:${o.color}">
                    <span class="line-state-dot" style="background:${o.color}"></span>${o.label}
                </span>`;
        }).join("");
        const estadoNota = puedeEditar
            ? `<p class="detalle-nota"><i class="fas fa-route"></i> El color y el flujo de la línea ${station.lineaId || ""} siguen el estado de esta bomba.</p>`
            : "";

        /* Numero de equipo en el titulo. Se omite si el nombre de la estacion
           YA lo contiene (p. ej. "Estación Tabaco B1 -180 N"): repetirlo
           ("... B1 B1") es ruido. */
        const nombreEstacion = String(station.nombre || "");
        const equipoTitulo = station.equipoId
            && !new RegExp(`(^|[\\s\\-·(])${String(station.equipoId).replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}([\\s\\-·)]|$)`, "i").test(nombreEstacion)
            ? station.equipoId
            : "";

        /* CABECERA EN DOS COLUMNAS:
             izquierda -> estado, titulo, metadatos y buscador
             derecha   -> carrusel de fotos de la bomba (380-420 px)
           El carrusel va AL LADO y no encima porque a todo el ancho deformaba
           la proporcion y empujaba los datos hacia abajo, dejando la ficha con
           scroll innecesario. Si la bomba no tiene fotos propias, la columna
           derecha desaparece y el contenido usa todo el ancho (.sin-fotos). */
        /* FICHA DEL BOOSTER: la foto NO comparte el ancho del contenido.
           El bloque de indicadores y la tabla van DESPUÉS de la cabecera, a
           todo el ancho. Si el `extraHtml` viviera dentro de `.detalle-col-datos`,
           la columna de 400 px de la foto le restaría 400 px a las cuatro
           tarjetas y a la tabla, que es justo lo que se veía comprimido.
           La foto se achica (260 px) para que la cabecera no crezca de alto. */
        detail.innerHTML = `<div class="card-institutional detalle-estacion">
            <div class="detalle-cabecera ${esBooster ? "detalle-cabecera-booster" : ""}" data-detalle-cabecera>
                <div class="detalle-col-datos">
                    <header class="detalle-head">
                        ${state ? `<span class="detalle-estado" style="--estado-color:${state.color}">${state.label}</span>` : ""}
                        <div class="detalle-titulo">
                            <h4>${station.nombre}${equipoTitulo ? ` <span class="detalle-titulo-equipo" title="Equipo">${equipoTitulo}</span>` : ""}</h4>
                            <p>${station.id}</p>
                        </div>
                        ${esBooster ? "" : buscadorEstacionesHtml(station)}
                    </header>
                    <div class="detalle-meta">
                        ${metaHtml}
                    </div>
                    ${esBooster ? "" : `<div class="detalle-estado-bomba">
                        <span class="detalle-estado-bomba-label"><i class="fas fa-power-off"></i> Estado de la bomba</span>
                        <div class="estado-bomba-fila">
                            <div class="estado-bomba-btns">${estadoBtns}</div>
                            ${accionLineaHtml}
                        </div>
                        ${estadoNota}
                        <div class="estado-reportado" data-estado-reportado></div>
                    </div>`}
                    ${esBooster ? "" : (op.extraHtml || "")}
                </div>
                <aside class="detalle-col-fotos">
                    <div class="detalle-fotos" data-fotos-estacion></div>
                </aside>
            </div>
            ${esBooster ? (op.extraHtml || "") : ""}
            ${conexionesHtml}
            ${esBooster ? "" : historialSectionHtml(station.id)}
            ${op.ocultarProcedencia ? "" : `<p class="detalle-nota"><i class="fas fa-info-circle"></i> ${procedencia}</p>`}
            ${grupoNota}
        </div>`;
        openDetalleSheet();
        /* Las instancias de Chart.js de la ficha anterior se liberan SIEMPRE
           antes de montar otra: al alternar entre una bomba y el booster no
           deben quedar gráficas del equipo anterior. */
        destruirBoosterGraficas();
        if (!esBooster) renderHistorial(station.id);
        bindEstadoBombaBtns();
        if (!esBooster) bindBuscadorEstaciones();
        bindVerLineaDesdeBomba(detail);
        if (esBooster) renderFotosBooster(); else renderFotosEstacion(station);
        if (!esBooster) renderEstadoReportado(station);
        /* Los medidores del booster se dibujan cuando su bloque ya está en
           el DOM (aquí, no antes de pintar la ficha). */
        if (esBooster && typeof op.alMontar === "function") op.alMontar(detail);
    }

    /* ---------- Fotos del booster ----------
       Usa la MISMA carga optimizada y el MISMO carrusel que una bomba:
       vista previa en la ficha y fotografía original solo al pulsar la
       lupa (el original nunca se descarga solo).

       La carpeta se declara en los datos del equipo
       (`equipo.carpetaFotos`, relativa a la raíz de fotos de CONFIG), no
       se deduce del nombre: el booster no tiene nivel ni línea de la que
       deducirla como una bomba.

       Si la carpeta no existe o está vacía se muestra el hueco reservado
       con "Sin fotografía disponible", manteniendo el espacio y la
       proporción de la columna. */
    function renderFotosBooster() {
        const cont = document.querySelector("[data-fotos-estacion]");
        if (!cont) return;
        const datos = boosterDemoDatos();
        const eq = (datos && datos.equipo) || {};
        const esInspeccion = boosterEsInspeccion(datos);

        /* Fotos ya resueltas (por ejemplo, si algún día se sirven desde
           otra fuente): se usan tal cual. */
        if (Array.isArray(eq.fotos) && eq.fotos.length) {
            cont.innerHTML = carruselFotosHtml(eq.fotos, { clase: "fc-ficha" });
            iniciarCarruseles(cont);
            return;
        }

        const pintarHueco = () => {
            /* La foto del booster SÍ existe (EWP/Booster-1), así que el hueco
               solo aparece si la carpeta no se puede leer o está vacía. Se
               mantiene el espacio reservado para que la cabecera no se
               reacomode al llegar la imagen. */
            cont.innerHTML = `<div class="booster-foto-hueco">
                    <i class="fas fa-camera"></i>
                    <span>Sin fotografía disponible</span>
                </div>`;
        };

        const ruta = eq.carpetaFotos;
        if (!ruta || !window.SPApi || !SPApi.getFotosPorRuta
            || (SPApi.puedeConsultar && !SPApi.puedeConsultar())) {
            pintarHueco();
            return;
        }

        /* Token de selección: si el usuario cambia de equipo antes de que
           lleguen las fotos, esta respuesta se descarta. */
        const seq = nuevaSeleccionFotos();
        SPApi.getFotosPorRuta(ruta)
            .then(fotos => {
                if (seq !== seleccionFotosSeq) return;
                if (!document.contains(cont)) return;
                if (!fotos || !fotos.length) { pintarHueco(); return; }
                cont.innerHTML = carruselFotosHtml(fotos, { clase: "fc-ficha" });
                iniciarCarruseles(cont);
            })
            .catch(() => {
                if (!document.contains(cont)) return;
                pintarHueco();
            });
    }

    /* ---------- Fotos de la ficha de estacion ----------
       Se piden a SPApi.getFotosBomba, que SOLO devuelve las fotos de la
       subcarpeta propia de esa bomba (p. ej. TabacoB2/B2-L1/5000286-BOMBA.jpg).

       Si la bomba no tiene carpeta con fotos, NO se muestra carrusel. Antes
       se reciclaba la panoramica del nivel y eso confundia: una foto general
       del banco no es la foto de la bomba.

       La carga es ASINCRONA y no bloquea la ficha: si la biblioteca tarda o
       falla, la ficha se ve igual y el hueco queda vacio (el CSS lo oculta).
       OJO: "no hay fotos de esta bomba" es normal y no se avisa; un ERROR
       (403/404 de la raíz de fotos) sí se muestra, porque indica un problema
       de configuración o de permisos, no una bomba sin evidencia fotográfica. */
    function renderFotosEstacion(station) {
        const cont = document.querySelector("[data-fotos-estacion]");
        if (!cont) return;
        cont.innerHTML = "";
        if (!station || !window.SPApi || !SPApi.getFotosBomba || !SPApi.puedeConsultar()) {
            marcarSinFotos();
            return;
        }

        const nivel = nivelDeEstacion(station);
        const seqBomba = nuevaSeleccionFotos();
        /* Se pasa tambien el LineaId: la asociacion fiable es POR LINEA
           (LIN-2-B1 -> nivel B1, linea 2 -> subcarpeta B1-L2), no por el
           nombre del archivo. Asi da igual como se llame la foto. */
        SPApi.getFotosBomba(station.id, station.tajoId, nivel, station.lineaId)
            .then(fotos => {
                /* Si el usuario ya abrio otra bomba, esta respuesta llego
                   tarde: no se pinta. */
                if (seqBomba !== seleccionFotosSeq) return;
                // La ficha puede haber cambiado mientras llegaban las fotos.
                if (!document.contains(cont)) return;
                if (!fotos || !fotos.length) {
                    cont.innerHTML = "";
                    marcarSinFotos();
                    return;
                }
                cont.innerHTML = carruselFotosHtml(fotos, { clase: "fc-ficha" });
                iniciarCarruseles(cont);
            })
            .catch(err => {
                if (!document.contains(cont)) return;
                cont.innerHTML = `<p class="mapa-empty">No se pudieron cargar las fotografías.<br>
                    <span class="detalle-nota">${escaparAtributo((err && err.message) || "Error de conexión.")}</span></p>`;
            });
    }

    /* Avisa al contenedor de la ficha de que no hay fotos, para que el bloque
       lateral se retire y la cabecera use todo el ancho. */
    function marcarSinFotos() {
        const head = document.querySelector(".detalle-cabecera");
        if (head) head.classList.add("sin-fotos");
    }

    /* Nivel de una estacion. Se prefiere la columna Nivel ("-180 N") pero se
       normaliza a "B1"/"B2"/"B3" usando el LineaId (LIN-1-B2 -> B2), que es
       lo que nombra las carpetas de la biblioteca. */
    /* Clave canónica de un nivel: el NÚMERO de la cota, sin unidad.
         "-180 N" -> "-180"      "+20 N" -> "+20"
         "-20 (unión 231)" -> "-20"
       Devuelve "" si no hay número. Es la forma en que se comparan niveles
       entre `BomEstaciones.Nivel`, el nombre del tramo y `CONFIG.nivelesTajos`,
       porque cada uno lo escribe distinto. */
    function nivelClave(texto) {
        const s = String(texto == null ? "" : texto).replace(/[−–]/g, "-");
        const m = s.match(/([+-]?\d+(?:[.,]\d+)?)/);
        if (!m) return "";
        return m[1].replace(",", ".").replace(/^(\d)/, "+$1");
    }

    /* Nivel de una estación, en la clave canónica.
       ORDEN: primero la columna `Nivel` (es el dato real del equipo), luego el
       sufijo B<n> del `LineaId` (formato de Tabaco, que se conserva como
       respaldo). Antes SOLO se miraba el patrón B<n>, así que las bombas de La
       Puente —cuyo LineaId es «L1 - LA PUENTE (+20)»— devolvían "" y el panel
       de nivel las listaba TODAS en los tres niveles. */
    function nivelDeEstacion(station) {
        const porCampo = nivelClave(station && station.nivel);
        if (porCampo) return porCampo;
        const id = String(station && station.lineaId || "");
        const m = id.match(/B\s*(\d+)\s*$/i);
        if (m) return "B" + m[1];
        const m2 = String(station && station.nivel || "").match(/B\s*(\d+)/i);
        if (m2) return "B" + m2[1];
        return "";
    }

    /* Estado REPORTADO en el último cierre del formulario de control de
       horas (columna ESTADO de la lista de registro diario).

       No se mezcla con station.estado: son dos hechos distintos.
         - station.estado      -> estado operativo en BomEstaciones (manda el color)
         - estado reportado    -> lo que el operador dejó escrito al cerrar el día
       Si discrepan se avisa en vez de elegir uno en silencio. */
    function renderEstadoReportado(station) {
        const cont = document.querySelector("[data-estado-reportado]");
        if (!cont) return;
        const puede = !!(CONFIG.sharePoint.siteUrl && window.SPApi
            && SPApi.getEstadosVigentesUnificados
            && (!SPApi.puedeConsultar || SPApi.puedeConsultar()));
        if (!puede) { cont.innerHTML = ""; return; }

        SPApi.getEstadosVigentesUnificados().then(mapa => {
            const dato = mapa[station.id];
            if (!dato) { cont.innerHTML = ""; return; }

            const st = CONFIG.estadosEstacion[normalizarEstado(dato.estado)]
                || CONFIG.estadosEstacion.down;
            const frescura = dato.horasDesde == null
                ? "[FECHA]"
                : dato.horasDesde < 24
                    ? `hace ${Math.round(dato.horasDesde)} h`
                    : `hace ${Math.round(dato.horasDesde / 24)} d`;

            /* El reporte de horas es de 12 h por turno y se completa con los
               dos turnos (24 h). Por eso la "diferencia" NO se marca como
               error: mientras el turno en curso no cierre, es lo normal.
               Solo se avisa cuando el ÚLTIMO reporte está viejo, que es un
               dato objetivo. Se eliminó el badge rojo «Diferencia sin
               conciliar», que alarmaba sin motivo. */
            const alerta = !dato.vigente
                ? `<span class="estado-reportado-aviso"><i class="fas fa-clock"></i> Sin reporte reciente</span>`
                : "";

            cont.innerHTML = `<div class="estado-reportado-row">
                <span class="estado-reportado-label"><i class="fas fa-clipboard-check"></i> Último reporte del formulario</span>
                <span class="estado-reportado-valor"><span class="line-state-dot" style="background:${st.color}"></span>${st.label}</span>
                <span class="estado-reportado-fecha">${frescura}</span>
                ${alerta}
            </div>`;
        }).catch(error => {
            cont.innerHTML = `<p class="detalle-nota"><i class="fas fa-info-circle"></i> Estado reportado no disponible: ${error.message}</p>`;
        });
    }

    /* Engancha los botones de estado de la bomba de la ficha abierta.
       Al cambiar el estado se guarda en SharePoint y se repinta SU linea
       (color + flujo) sin recargar el mapa entero. */
    /* Enlace inverso bomba → línea. Desde la ficha de una bomba se abre la
       ficha de su línea (o del conjunto al que pertenece), igual que desde la
       línea se llega a la bomba. */
    function bindVerLineaDesdeBomba(contenedor) {
        if (!contenedor) return;
        contenedor.querySelectorAll("[data-ver-linea]").forEach(btn => {
            btn.addEventListener("click", () => {
                const lineaId = btn.getAttribute("data-ver-linea");
                if (lineaId) showLinea(lineaId);
            });
        });
    }

    function bindEstadoBombaBtns() {
        const cont = document.querySelector(".estado-bomba-btns");
        if (!cont) return;
        cont.querySelectorAll("[data-estado-bomba]").forEach(btn => {
            btn.addEventListener("click", () => {
                const estacionId = btn.getAttribute("data-estacion");
                const nuevo = btn.getAttribute("data-estado-bomba");
                cambiarEstadoBomba(estacionId, nuevo);
            });
        });
    }

    /* Cambia el estado de UNA bomba. SharePoint es la fuente de verdad:
       si falla el guardado se revierte el cambio visual y se avisa.

       Control de acceso: la funcion se blinda aqui tambien, no solo en la
       interfaz. Un rol sin editarEstados no puede cambiar nada aunque
       invoque la funcion desde la consola del navegador. */
    function cambiarEstadoBomba(estacionId, nuevoEstado) {
        if (!operationalMapState) return;
        if (!puedeEditarEstados()) {
            const rol = getRolActual();
            toast(`[ACCESO] Tu rol (${rol.label}) es de solo lectura: no puedes cambiar estados.`, "error");
            return;
        }
        const station = operationalMapState.stations.find(s => s.id === estacionId);
        if (!station) return;
        if (station.estado === nuevoEstado) return;
        const anterior = station.estado;
        station.estado = nuevoEstado;
        // 1) Repintar la ficha y el marcador con el estado nuevo.
        showEstacion(estacionId);
        updateStationLOD(operationalMapState.map ? operationalMapState.map.getZoom() : 0);
        // 2) Propagar a su linea (color + flujo).
        refrescarEstadoLineas();
        renderLineasOnMap();
        renderMapKpis();
        renderFiltroTajos();
        // 3) Persistir en SharePoint.
        if (!station.sharePointId || !window.SPApi || !SPApi.puedeConsultar || !SPApi.puedeConsultar()) {
            toast(`[AVISO] ${estacionId} cambiada a ${nuevoEstado} solo en pantalla: falta el id de SharePoint.`, "error");
            return;
        }
        SPApi.actualizarEstadoEstacion(station.sharePointId, nuevoEstado)
            .then(() => {
                toast(`${estacionId}: estado actualizado a ${nuevoEstado}.`, "ok");
                /* Tras confirmar el guardado, SharePoint manda: se resincroniza
                   de inmediato para que la vista refleje lo persistido, sin
                   recargar ni esperar al siguiente ciclo. */
                if (window.SyncBombeo && typeof window.SyncBombeo.ahora === "function") {
                    window.SyncBombeo.ahora();
                }
            })
            .catch(error => {
                // Revertir: SharePoint manda.
                station.estado = anterior;
                showEstacion(estacionId);
                refrescarEstadoLineas();
                renderLineasOnMap();
                renderMapKpis();
                toast(`[ERROR] No se pudo guardar el estado de ${estacionId}: ${error.message}`, "error");
            });
    }

    /* Ficha del grupo paralelo: estado de la línea separado del estado de las
       estaciones; sin deducir capacidad, redundancia ni continuidad. */
    function showGrupoParalelo(grupoId) {
        if (!operationalMapState) return;
        const grupo = (operationalMapState.grupos || []).find(g => g.id === grupoId);
        const detail = document.getElementById("linea-detalle");
        if (!grupo || !detail) return;
        const line = operationalMapState.lines.find(l => l.id === grupo.lineaId);
        const lineaState = line ? lineState(line) : { label: "[POR DEFINIR]", color: "#6c757d" };
        const members = grupo.estaciones.map(id => operationalMapState.stations.find(s => s.id === id)).filter(Boolean);
        const alerta = worstStationState(members);
        const tajo = (CONFIG.tajos || []).find(t => t.id === grupo.tajoId);
        const memberRows = members.map(s => {
            const st = CONFIG.estadosEstacion[s.estado] || { label: s.estado, color: "#6c757d" };
            return `<span><strong>${s.id}</strong><span class="tag" style="background:${st.color};color:#fff">${st.label}</span> · ${s.posicionM} m</span>`;
        }).join("");
        detail.innerHTML = `<div class="card-institutional"><div class="d-flex justify-content-between align-items-start"><div><span class="tag" style="background:#763F84;color:#fff">Paralelo · 2 estaciones</span><h4 class="mt-2 mb-1"><i class="fas fa-project-diagram text-primary"></i> ${grupo.id}</h4><p class="text-muted mb-0">Emplazamiento sobre ${grupo.lineaId}</p></div></div><div class="line-detail-grid"><span><strong>Tajo</strong>${tajo ? tajo.nombre : grupo.tajoId}</span><span><strong>Línea</strong>${grupo.lineaId}</span><span><strong>Configuración</strong>Paralelo (A/B)</span><span><strong>Posición sobre la ruta</strong>${grupo.posicionM} m</span><span><strong>Estado de la línea</strong>${lineaState.label} <small>(explícito, no depende de las estaciones)</small></span><span><strong>Alerta del grupo</strong>${alerta.label} <small>(demostración)</small></span><span><strong>Geometría confirmada</strong>${grupo.geometriaConfirmada ? "Sí" : "No — [POR DEFINIR] validación de campo"}</span><span><strong>Procedencia</strong>${isDemoItem(grupo) ? "Trazado manual proporcionado por el usuario ([DATO DE EJEMPLO])" : "Borrador local"}</span></div><div class="line-detail-grid line-detail-members">${memberRows}</div><p class="mapa-demo-note"><i class="fas fa-project-diagram"></i> ${grupo.fuente}. La disposición lateral es esquemática; no implica redundancia, capacidad adicional ni continuidad garantizada sin reglas operacionales.</p></div>`;
        openDetalleSheet();
    }

    /* ---------- Geometria de tuberias desde el archivo GeoJSON ----------
       Cada feature del CAD se convierte en una "linea base": el trazado
       real por donde pasa la tuberia. No lleva estado ni diametro (el CAD
       no los trae): se dibuja como REFERENCIA, sin flujo animado.
       El motor de flujo/animacion/estado actual se mantiene aparte
       (lineas operativas de la lista BomLineas), de modo que las lineas
       con flujo no se pierden: se superponen encima. */
    function capaDeFeature(feature) {
        const p = feature.properties || {};
        if (p.capa) return String(p.capa).trim();
        const desc = p.description && p.description.value ? p.description.value : "";
        const m = desc.match(/<td>Layer<\/td>\s*<td>([^<]*)<\/td>/);
        return m ? m[1].trim() : "";
    }

    function normalizarGeoJsonLineas(data) {
        const features = (data && data.features) || [];
        const mapaCapas = (CONFIG.geometria && CONFIG.geometria.capas) || {};
        /* El KML del usuario trae las rutas con nombres como
           "LaPuente-Embalse140" o "Tabaco-Emabalse140" (con el typo del KML).
           Aqui se traduce cada ruta al tajo al que pertenece. */
        const mapaRutas = (CONFIG.geometria && CONFIG.geometria.rutasKmlTajos) || {};
        const lineas = [];
        features.forEach((feature, index) => {
            const geom = feature.geometry;
            if (!geom || geom.type !== "LineString" || !Array.isArray(geom.coordinates)) return;
            const coords = geom.coordinates
                .map(c => (Array.isArray(c) ? [Number(c[0]), Number(c[1])] : null))
                .filter(c => c && Number.isFinite(c[0]) && Number.isFinite(c[1]));
            if (coords.length < 2) return;
            const p = feature.properties || {};
            const capa = capaDeFeature(feature);
            const ruta = p.ruta ? String(p.ruta).trim() : "";
            /* Ruta OBSOLETA: se conserva en el archivo como respaldo historico
               pero NO se dibuja. Sirve para reemplazar un trazado por otro sin
               perder el anterior ni superponer dos punteados sobre la misma
               tuberia (caso LaPuente-Embalse140 -> LAPUENTE-REAL). */
            if (p.obsoleta === true) return;
            const id = feature.id || p.handle || ruta || ("GEO-" + String(index + 1).padStart(3, "0"));

            /* Deteccion de SIMBOLO (circulo) del CAD: el trazo es cerrado y
               cabe en un circulo pequeno (~<=60 m). No es tuberia: es el
               equipo (bomba, valvula, etc.) dibujado como circulo. */
            const mPorGradoLat = 111000;
            const mPorGradoLng = 111000 * Math.cos(coords[0][1] * Math.PI / 180);
            const lngs = coords.map(c => c[0]);
            const lats = coords.map(c => c[1]);
            const anchoM = (Math.max.apply(null, lngs) - Math.min.apply(null, lngs)) * mPorGradoLng;
            const altoM = (Math.max.apply(null, lats) - Math.min.apply(null, lats)) * mPorGradoLat;
            const cerradoM = Math.hypot(
                (coords[coords.length - 1][0] - coords[0][0]) * mPorGradoLng,
                (coords[coords.length - 1][1] - coords[0][1]) * mPorGradoLat
            );
            const esSimbolo = cerradoM <= 5 && anchoM <= 60 && altoM <= 60;

            // Tajo: primero por nombre de ruta del KML, luego por capa del CAD.
            const tajoRuta = ruta && mapaRutas[ruta] ? mapaRutas[ruta] : null;

            lineas.push({
                id: String(id),
                title: ruta || capa || ("Linea " + (index + 1)),
                tajo: tajoRuta || mapaCapas[capa] || "[POR DEFINIR]",
                capa: capa,
                ruta: ruta,
                estado: "",
                esBase: true,
                esSimbolo: esSimbolo,
                radioSimbolo: esSimbolo ? Math.max(8, Math.round(Math.max(anchoM, altoM) / 2)) : null,
                handle: String(p.handle || id),
                diametroPulgadas: null,
                longitudM: polylineLengthM(coords),
                geometria: { type: "LineString", coordinates: coords },
                fuente: ruta ? "Ruta KML (usuario)" : "Geometria de referencia (CAD)",
                fechaActualizacion: "[FECHA]"
            });
        });
        return lineas;
    }

    /* ---------- Coincidencia entre trazado CAD y linea de la lista ----------
       Una linea de BomLineas puede ser EXACTAMENTE el mismo tramo que ya
       aparece en el plano del KMZ. En ese caso no se dibujan dos veces:
       la linea de la lista gana (lleva estado, color y flujo) pero con
       estetica de traz punteado, para que se vea que es la referencia.

       El criterio NO es de identificadores (el CAD no los tiene) sino
       geometrico: se comparan los vertices y se mide cuantos caen muy
       cerca de la polilinea del CAD. */
    function distancePointToPolylineM(lat, lng, coords) {
        if (!coords || coords.length < 2) return Infinity;
        const mPerDegLat = 111000;
        const mPerDegLng = 111000 * Math.cos(lat * Math.PI / 180);
        let mejor = Infinity;
        for (let i = 1; i < coords.length; i++) {
            const ax = coords[i - 1][0] * mPerDegLng, ay = coords[i - 1][1] * mPerDegLat;
            const bx = coords[i][0] * mPerDegLng, by = coords[i][1] * mPerDegLat;
            const px = lng * mPerDegLng, py = lat * mPerDegLat;
            const dx = bx - ax, dy = by - ay;
            const l2 = dx * dx + dy * dy;
            let t = l2 ? ((px - ax) * dx + (py - ay) * dy) / l2 : 0;
            t = Math.max(0, Math.min(1, t));
            const cx = ax + t * dx, cy = ay + t * dy;
            const d = Math.hypot(px - cx, py - cy);
            if (d < mejor) mejor = d;
        }
        return mejor;
    }

    /* Devuelve el conjunto de trazados del CAD con los que coincide la
       linea. Una linea puede abarcar varios tramos del plano (por eso
       devuelve una lista, no un unico id). */
    function lineaCoincideConBase(line, base) {
        const coords = line && line.geometria && line.geometria.coordinates;
        if (!coords || coords.length < 2) return [];
        const umbral = 25; // metros: tolerancia de trazado
        const minimo = (CONFIG.geometria && CONFIG.geometria.coincidenciaMinima) || 0.6;
        const coincidencias = [];
        (base || []).forEach(b => {
            if (!b.geometria || b.geometria.type !== "LineString") return;
            const paso = Math.max(1, Math.floor(coords.length / 40));
            let cerca = 0, total = 0;
            for (let i = 0; i < coords.length; i += paso) {
                total++;
                if (distancePointToPolylineM(coords[i][1], coords[i][0], b.geometria.coordinates) <= umbral) cerca++;
            }
            if (total && cerca / total >= minimo) coincidencias.push(b.id);
        });
        return coincidencias;
    }

    /* Marca las lineas de la lista que coinciden con el trazado del CAD.
       Guarda en baseIdsCoincidentes el conjunto de trazados del plano que
       ya estan representados por una linea de la lista: esos no se dibujan
       aparte, para no superponer la misma tuberia dos veces.

       Hay DOS formas de reconocer la coincidencia:
       1) Por identificador: la linea de la lista se llama "LIN-<handle>" y
          el trazado del plano tiene ese mismo handle. Es exacto.
       2) Por geometria: los vertices de la linea caen sobre la polilinea
          del plano. Sirve cuando los identificadores no coinciden. */
    function normalizarHandleLinea(id) {
        return String(id || "").replace(/^LIN-/i, "").trim().toUpperCase();
    }

    function marcarLineasBase() {
        if (!operationalMapState) return;
        const base = operationalMapState.lineasBase || [];
        const coins = {};
        const porHandle = {};
        base.forEach(b => { porHandle[normalizarHandleLinea(b.handle || b.id)] = b.id; });

        (operationalMapState.lines || []).forEach(line => {
            const ids = lineaCoincideConBase(line, base);
            // Coincidencia por identificador (exacta).
            const exacto = porHandle[normalizarHandleLinea(line.id)];
            if (exacto && ids.indexOf(exacto) === -1) ids.push(exacto);
            line.esBase = ids.length > 0;
            line.baseIds = ids;
            ids.forEach(id => { coins[id] = true; });
        });
        operationalMapState.baseIdsCoincidentes = coins;
    }

    /* Lineas base (geometria de referencia del CAD / trazado del KMZ).
       Estetica: trazo CREMA PUNTEADO, SIN halo. Es la REFERENCIA del plano
       y va en un pane propio (z=380) por DEBAJO de las lineas operativas
       (z=400): el punteado se ve bordeando la linea de color con su flujo.
       Asi se distinguen las dos capas:
         - punteado crema  = trazado del plano (KMZ)
         - solida con color de estado + flujo = linea operativa de SharePoint

       Los CIRCULOS del CAD (simbolos de equipo, ~20 m de diametro) no son
       tuberia: se dibujan como circulo crema solido, no como linea punteada
       (una circunferencia punteada se lee como un defecto de dibujo). */
    function renderLineasBase() {
        if (!operationalMapState || !operationalMapState.layers.lineasBase) return;
        const grupo = operationalMapState.layers.lineasBase;
        grupo.clearLayers();
        Object.keys(operationalMapState.lineBaseLayerById || {}).forEach(id => {
            delete operationalMapState.lineBaseLayerById[id];
        });
        const zoom = operationalMapState.map ? operationalMapState.map.getZoom() : 12;
        if (zoom < (CONFIG.mapa.lod.lineas || 13)) return;

        const estilos = (CONFIG.geometria && CONFIG.geometria.estilo) || {};
        const colorLinea = estilos.color || "#F2E8D5";
        const dash = estilos.dashArray || "10 8";
        const ancho = estilos.weight != null ? estilos.weight : 2.6;

        (operationalMapState.lineasBase || []).forEach(line => {
            if (!line.geometria || line.geometria.type !== "LineString") return;
            /* Los tajos que el usuario pidio NO pintar (Comuneros, Patilla,
               Annex, Tajo 831, Oreganal) tampoco dibujan su trazado de plano.
               Los datos siguen en SharePoint: solo se ocultan del mapa. */
            if (tajoOculto(line.tajo)) return;
            const latLngs = line.geometria.coordinates.map(pair => [pair[1], pair[0]]);
            if (line.esSimbolo) {
                // Simbolo de equipo del CAD: circulo solido crema.
                const simbolo = L.circle(latLngs[0], {
                    radius: line.radioSimbolo || 10,
                    color: colorLinea, weight: 2, opacity: .9,
                    fillColor: colorLinea, fillOpacity: .18,
                    interactive: true, pane: "lineasBasePane"
                })
                    .bindTooltip(line.title + " · símbolo de equipo", { sticky: true })
                    .addTo(grupo);
                operationalMapState.lineBaseLayerById[line.id] = simbolo;
                return;
            }
            const trazo = L.polyline(latLngs, {
                color: colorLinea, weight: ancho, opacity: .85,
                dashArray: dash, lineCap: "butt", lineJoin: "round",
                interactive: true, pane: "lineasBasePane"
            })
                .bindTooltip("Trazado del plano · " + (line.capa || line.title), { sticky: true })
                .addTo(grupo);
            operationalMapState.lineBaseLayerById[line.id] = trazo;
        });
    }

    /* Repuebla el filtro de tajos y el rail de seleccion con los tajos que
       hay en memoria. Los <select> y los botones se generan al inicio del
       mapa (con CONFIG.tajos), pero los tajos de la lista BomTajos llegan
       despues: hay que reconstruirlos para que no falte ninguno
       (por ejemplo CRS, que se creo en SharePoint). */
    function renderFiltroTajos() {
        /* Solo los tajos con VisibleFiltros = Si. Los que tienen "No" se
           siguen pintando en el MAPA (ver renderTajosEnMapa) pero no aparecen
           en el selector ni en el rail: son puntos de referencia internos. */
        const tajos = getTajosParaFiltro().slice().sort((a, b) =>
            String(a.nombre || a.id || "").localeCompare(String(b.nombre || b.id || ""), "es", { sensitivity: "base" })
        );
        const select = document.getElementById("mapa-tajo-filter");
        if (select) {
            const valorActual = select.value;
            select.innerHTML = `<option value="">Todos los tajos</option>` +
                tajos.map(t => `<option value="${t.id}">${t.nombre}</option>`).join("");
            // Se conserva la seleccion si el tajo sigue existiendo y es visible.
            if (valorActual && tajos.some(t => t.id === valorActual)) select.value = valorActual;
            else if (valorActual && !tajos.some(t => t.id === valorActual)) {
                /* El tajo seleccionado pasó a oculto: se limpia la selección
                   para que el filtro no quede apuntando a algo que ya no está. */
                select.value = "";
            }
        }
        /* Los botones del rail se reconstruyen con el MISMO marcado que usa
           el render original (clase .mapa-rail-btn, punto de estado y
           etiqueta), para no perder el estilo del template. */
        const cont = document.getElementById("mapa-tajos-btns");
        if (cont) {
            cont.innerHTML = tajos.map(t => {
                const center = tajoCenter(t);
                const dot = worstStateOf(
                    (operationalMapState.lines || []).filter(l => claveTajo(l.tajo) === claveTajo(t.id)).map(l => l.estado)
                        .concat((operationalMapState.stations || []).filter(s => claveTajo(s.tajoId) === claveTajo(t.id)).map(s => s.estado))
                );
                const pending = !center;
                return `<button type="button" class="mapa-rail-btn ${pending ? "is-pending" : ""}" data-tajo="${t.id}"
                    aria-pressed="false" ${pending ? "disabled title=\"[POR DEFINIR] Sin coordenadas\"" : ""}>
                    <span class="line-state-dot" style="background:${dot.color}"></span>
                    <span class="mapa-rail-btn-label">${t.nombre}</span>
                </button>`;
            }).join("");
            cont.querySelectorAll("[data-tajo]").forEach(btn => {
                btn.addEventListener("click", () => {
                    if (!select) return;
                    const already = select.value === btn.dataset.tajo;
                    select.value = already ? "" : btn.dataset.tajo;
                    // Solo encuadra el tajo: no abre el panel de informacion.
                    select.dispatchEvent(new Event("change"));
                });
            });
        }
    }

    /* ---------- Marcadores de NIVEL (puntos grandes) ----------
       Dibuja los niveles declarados en CONFIG.nivelesTajos. NO son
       estaciones ni bombas: son los bancos donde viven las bombas de un
       tajo (Tabaco tiene tres: -180 N, -60 N y +60 N).

       Estetica: el MISMO lenguaje visual del punto de un tajo (circulo
       blanco con relleno de color y etiqueta al lado), pero MAS GRANDE,
       como el punto de una estacion. Asi se lee como referencia de la red
       y no como un equipo del que se pueda leer estado.

       VISIBILIDAD: solo desde CONFIG.nivelesTajosOpciones.zoomMinimo
       (~500 m de escala). En la vista general estorban y no aportan. */
    function renderNivelesTajos() {
        if (!operationalMapState) return;
        const grupo = operationalMapState.layers.nivelesTajos;
        if (!grupo) return;
        grupo.clearLayers();

        const opciones = CONFIG.nivelesTajosOpciones || {};
        const zoomMinimo = opciones.zoomMinimo != null ? opciones.zoomMinimo : 15;
        const zoom = operationalMapState.map ? operationalMapState.map.getZoom() : 0;
        if (zoom < zoomMinimo) return;

        const lista = (CONFIG.nivelesTajos || []).filter(n =>
            Number.isFinite(n.lat) && Number.isFinite(n.lng)
        );
        if (!lista.length) return;

        lista.forEach(nivel => {
            const icon = L.divIcon({
                className: "leaflet-nivel-punto",
                html: `<span class="nivel-punto" style="--nivel-color:${nivel.color || "#00AFAA"}"></span>
                       <b class="nivel-rotulo">${nivel.nombre}</b>`,
                iconSize: [30, 30],
                iconAnchor: [15, 15]
            });

            const marker = L.marker([nivel.lat, nivel.lng], {
                icon,
                title: nivel.nombre + " · ver panel del nivel",
                keyboard: false
            })
                .bindTooltip(`${nivel.nombre} · clic para ver el nivel`, { direction: "top", offset: [0, -14] })
                /* Clic en el punto o en su etiqueta: abre el panel del nivel
                   (foto panoramica + bombas de ese banco). Es generico: sirve
                   para cualquier tajo que declare niveles en CONFIG. */
                .on("click", () => showNivelTajo(nivel.tajo, nivel.nivel));
            /* Hover: globo con el nombre del banco y su primera foto
               (panoramica del nivel; si no hay, la del tajo). */
            engancharHoverPreview(marker, {
                clave: "nivel:" + claveTajo(nivel.tajo) + "|" + nivelClave(nivel.nivel),
                titulo: nivel.nombre,
                subtitulo: (nivel.nivel || ""),
                fotos: () => hoverFotoNivel(nivel.tajo, nivel.nivel)
            });
            marker.addTo(grupo);
        });
    }

    /* ---------- Panel de un NIVEL / BANCO de un tajo ----------
       Se abre al pulsar el punto de nivel en el mapa. Sirve para CUALQUIER
       tajo que declare entradas en CONFIG.nivelesTajos: no hay nada
       especifico de Tabaco en esta funcion.

       Contenido, todo dinamico:
         1. Panoramica del nivel (carrusel con las fotos de la carpeta del
            nivel en la biblioteca FotosSistemaBombeo).
         2. Ficha tecnica del banco: tajo, nivel, altitud, nº de bombas.
         3. Lista de bombas de ESE nivel. Al pulsar una se abre su ficha
            con su propio carrusel.

       Se reutiliza la hoja de detalle (.mapa-sheet) para no inventar otro
       contenedor: asi el usuario siempre cierra con el mismo boton. */
    function showNivelTajo(tajoId, nivelEtiqueta) {
        const detail = document.getElementById("linea-detalle");
        if (!detail) return;

        const tajo = (CONFIG.tajos || []).find(t => t.id === tajoId);
        const niveles = (CONFIG.nivelesTajos || []).filter(n => claveTajo(n.tajo) === claveTajo(tajoId));
        const nivel = niveles.find(n => n.nivel === nivelEtiqueta) || niveles[0] || {};
        /* Se compara por la CLAVE del nivel (el número de la cota), no por el
           texto: `BomEstaciones.Nivel` puede traer «-180 N» y el marcador
           «−180 N» con otro signo. */
        const claveNivel = nivelClave(nivel.nivel || nivelEtiqueta);

        /* Bombas del nivel: se comparan por la cota del equipo. Para Tabaco
           `Nivel` y el sufijo B<n> del LineaId dicen lo mismo; para La Puente
           la cota es el único dato que distingue los tres niveles.
           El tajo se compara con claveTajo() porque CONFIG.tajos y
           BomEstaciones no siempre escriben igual ("EMBALSE-140" vs
           "EMBALSE 140"). */
        const estaciones = (operationalMapState && operationalMapState.stations) || [];
        const claveBuscada = claveTajo(tajoId);
        const bombas = estaciones.filter(s => {
            if (claveTajo(s.tajoId) !== claveBuscada) return false;
            return nivelDeEstacion(s) === claveNivel;
        }).sort((a, b) => Number(b.lat) - Number(a.lat));

        const filas = bombas.length
            ? bombas.map(s => {
                const st = CONFIG.estadosEstacion[normalizarEstado(s.estado)] || CONFIG.estadosEstacion.down;
                return `<button type="button" class="nivel-bomba" data-nivel-bomba="${s.id}">
                    <span class="line-state-dot" style="background:${st.color}"></span>
                    <strong>${s.id}</strong>
                    <span class="nivel-bomba-nombre">${s.nombre || ""}</span>
                    <span class="nivel-bomba-linea">${s.lineaId || ""}</span>
                </button>`;
            }).join("")
            : `<p class="mapa-empty">Sin bombas registradas en este nivel.</p>`;

        /* El nivel no dibuja curvas ni históricos: cualquier instancia viva
           apunta a nodos que se van a reemplazar. */
        destruirCurvas();
        destruirHistoricos();

        detail.innerHTML = `<div class="card-institutional detalle-nivel">
            <header class="detalle-head">
                <span class="detalle-estado" style="--estado-color:${nivel.color || "#00AFAA"}">${nivel.nombre || nivelEtiqueta}</span>
                <div class="detalle-titulo">
                    <h4>${tajo ? tajo.nombre : tajoId} · ${nivel.nombre || nivelEtiqueta}</h4>
                    <p>Panel del nivel</p>
                </div>
            </header>
            <div class="detalle-meta">
                <div class="detalle-meta-item"><i class="fas fa-map-marker-alt"></i><b>Tajo</b><em>${tajo ? tajo.nombre : tajoId}</em></div>
                <div class="detalle-meta-item"><i class="fas fa-layer-group"></i><b>Nivel</b><em>${nivel.nivel || nivelEtiqueta}</em></div>
                <div class="detalle-meta-item"><i class="fas fa-water"></i><b>Bombas</b><em>${bombas.length}</em></div>
                ${tajo && Number.isFinite(Number(tajo.lat)) ? `<div class="detalle-meta-item"><i class="fas fa-crosshairs"></i><b>Centro</b><em>${Number(tajo.lat).toFixed(5)}, ${Number(tajo.lng).toFixed(5)}</em></div>` : ""}
            </div>
            <div class="detalle-nivel-grid detalle-nivel-grid-nivel">
                <section class="detalle-nivel-bombas">
                    <span class="detalle-estado-bomba-label"><i class="fas fa-water"></i> Bombas de este nivel</span>
                    <div class="nivel-bombas-lista">${filas}</div>
                </section>
                <aside class="detalle-nivel-fotos">
                    <div class="detalle-fotos" data-fotos-nivel></div>
                </aside>
            </div>
            <p class="detalle-nota"><i class="fas fa-info-circle"></i> ${nivel.fuente || ""}</p>
        </div>`;

        openDetalleSheet();
        detenerCarruseles();

        /* Fotos del nivel: SOLO las panoramicas del banco (archivos sueltos
           en la carpeta del nivel). Las carpetas internas contienen fotos de
           las BOMBAS y de los TRENES y solo deben verse en la ficha de cada
           bomba, nunca aqui. Si el banco no tiene panoramica, se avisa.

           La carpeta del banco se llama «B1»/«B2»/«B3» y solo Tabaco la tiene.
           Para un nivel de cota («+20 N») no hay carpeta: se avisa sin
           consultar, porque pedirla construia una expresion invalida. */
        const contFotosNivel = detail.querySelector("[data-fotos-nivel]");
        const seqNivel = nuevaSeleccionFotos();
        const carpetaBanco = nivelCarpeta(nivel.nivel);
        if (contFotosNivel && !carpetaBanco) {
            contFotosNivel.innerHTML = `<p class="mapa-empty">Sin fotografía del banco.<br>
                <span class="detalle-nota">Este nivel no tiene carpeta de banco en la biblioteca de fotos.</span></p>`;
        } else if (contFotosNivel && window.SPApi && SPApi.getFotosNivel && SPApi.puedeConsultar()) {
            SPApi.getFotosNivel(tajoId, carpetaBanco)
                .then(fotos => {
                    /* Si el usuario ya cambio de nivel o de tajo, esta
                       respuesta llego tarde: no se pinta. */
                    if (seqNivel !== seleccionFotosSeq) return;
                    if (!document.contains(contFotosNivel)) return;
                    if (!fotos || !fotos.length) {
                        contFotosNivel.innerHTML = `<p class="mapa-empty">Sin fotografía del banco.<br>
                            <span class="detalle-nota">Las carpetas internas contienen fotos de bombas y trenes.</span></p>`;
                        return;
                    }
                    contFotosNivel.innerHTML = carruselFotosHtml(fotos, { clase: "fc-nivel" });
                    iniciarCarruseles(contFotosNivel);
                })
                .catch(err => {
                    /* Igual que en el panel del tajo: el fallo se muestra.
                       "Sin fotografía del banco" y "no se pudo leer la carpeta"
                       son diagnósticos distintos. */
                    if (document.contains(contFotosNivel)) {
                        contFotosNivel.innerHTML = `<p class="mapa-empty">No se pudieron cargar las fotografías del banco.<br>
                            <span class="detalle-nota">${escaparAtributo((err && err.message) || "Error de conexión.")}</span></p>`;
                    }
                });
        }

        /* Navegacion: pulsar una bomba abre su ficha tecnica. */
        detail.querySelectorAll("[data-nivel-bomba]").forEach(btn => {
            btn.addEventListener("click", () => {
                const id = btn.getAttribute("data-nivel-bomba");
                detenerCarruseles();
                showEstacion(id);
            });
        });
    }

    /* Texto del tooltip de una estación: EQUIPO · LÍNEA · NIVEL.
       El nombre de la estación en `BomEstaciones` suele ser el mismo código
       del equipo (Title), así que pintar `id · nombre` repetía el número dos
       veces («5000154 · 5000154»). Lo útil en el mapa es a qué línea y a qué
       nivel pertenece la bomba.

       SIN DUPLICAR EL NIVEL. El nombre del tramo de La Puente ya lleva la cota
       entre paréntesis —«L1 - LA PUENTE (-90)»—, así que añadir «· -90 N»
       repite el dato. El nivel solo se agrega cuando el tramo NO lo menciona
       (Tabaco: «LIN-1-B1» + «-180 N»; el sumidero de La Puente, cuyo tramo se
       llama «SUMIDERO» pero cuya cota es -180 N). */
    function tooltipEstacion(station) {
        if (!station) return "";
        const partes = [station.id];
        const linea = String(station.lineaId || "").trim();
        if (linea && linea !== String(station.id)) partes.push(linea);

        const nivel = String(station.nivel || "").trim();
        if (nivel) {
            /* Se compara por el número de la cota y también por el texto
               literal, para cubrir «-90», «- 90», «+20» y «Fondo». */
            const clave = nivelClave(nivel);
            const enLinea = (clave && linea.indexOf(clave) !== -1)
                || (linea && linea.toUpperCase().indexOf(nivel.toUpperCase()) !== -1);
            if (!enLinea) partes.push(nivel);
        }
        return partes.join(" · ");
    }

    /* Nombre de CARPETA de fotos de un nivel: "B1"/"B2"/"B3".
       Solo Tabaco organiza sus panorámicas por banco (`TABACOB1`, ...). Para
       los demás tajos devuelve "", y `carpetaNivel()` simplemente no encuentra
       carpeta: es correcto, no hay fotos de banco.
       NO se usa para comparar niveles — para eso está `nivelClave()`. */
    function nivelCarpeta(texto) {
        const crudo = String(texto || "");
        const m = crudo.match(/B\s*(\d+)/i);
        if (m) return "B" + m[1];
        // Cotas de Tabaco.
        if (/-\s*180/.test(crudo)) return "B1";
        if (/-\s*60/.test(crudo)) return "B2";
        if (/\+\s*60/.test(crudo)) return "B3";
        return "";
    }

    /* ---------- Panel GENERAL de un tajo ----------
       Se abre al pulsar el marcador (o el poligono) de cualquier tajo del
       mapa. Sustituye al antiguo popup flotante de coordenadas.

       Estructura IDENTICA al panel de nivel (dos columnas):
         izquierda -> todas las bombas del tajo (clic = ficha de la bomba)
         derecha   -> panoramica del tajo, con su boton de zoom

       Si el tajo tiene NIVELES declarados (Tabaco), se muestran como chips
       arriba y cada uno abre su panel de nivel; la lista de bombas muestra
       todas las del tajo agrupadas por nivel. Si no tiene niveles (CRS,
       EWP...), se lista directamente todo el tajo.

       Es generico: no hay nada especifico de un tajo concreto. */

    /* Clave canonica para comparar tajos. Es IMPRESCINDIBLE porque el id de
       CONFIG.tajos y el Tajo de BomEstaciones NO siempre se escriben igual:
         CONFIG.tajos      -> "EMBALSE-140"   (con guion)
         BomEstaciones     -> "EMBALSE 140"   (con espacio)
       Sin normalizar, el panel de Embalse 140 salia con 0 bombas. */
    function claveTajo(valor) {
        return String(valor == null ? "" : valor)
            .toUpperCase()
            .replace(/[\s_]+/g, "-")      // espacios y guiones bajos -> guion
            .replace(/-+/g, "-")          // guiones repetidos -> uno
            .replace(/^-|-$/g, "");       // sin guiones en los extremos
    }

    /* ---------- Curva de secado habilitada para un tajo ----------
       Devuelve la entrada de CONFIG.curvasSecado.sumideros SOLO si el tajo
       está en la lista cerrada `tajosConCota` (Tabaco, La Puente, EWP y
       Comuneros). Para cualquier otro tajo devuelve null.

       ESTA ES LA ÚNICA FUENTE DE VERDAD: el panel del tajo usa el valor de
       retorno para decidir si pinta la columna de la gráfica (3 columnas) o
       solo bombas + panorámica (2 columnas). Si un tajo nuevo debe tener
       curva, basta con añadirlo a `tajosConCota`; no hay que tocar el panel.

       Se compara con `claveTajo` porque el id del mapa y el valor de la
       columna Tajo no siempre se escriben igual (LA-PUENTE vs La Puente,
       EMBALSE-140 vs EMBALSE 140). */
    function sumideroDeTajo(tajoId) {
        const cfg = CONFIG.curvasSecado;
        if (!cfg || !cfg.sumideros) return null;
        const buscada = claveTajo(tajoId);
        const enLista = (cfg.tajosConCota || []).some(t => claveTajo(t) === buscada);
        if (!enLista) return null;
        const entrada = cfg.sumideros.find(s => claveTajo(s.tajo) === buscada);
        /* Tajo habilitado pero sin entrada declarada: se construye una
           mínima para que la columna exista con su etiqueta genérica. */
        return entrada || { tajo: buscada, nombre: tajoId, etiqueta: "", pendiente: true };
    }

    /* ---------- OBJETIVO MENSUAL DE UN TAJO ----------
       Devuelve la cota objetivo que el proyecto «Level Project. - FYB27»
       define para ese tajo en el mes de la fecha indicada.

       DOS MODOS
         objetivoDeFecha(tajo, "2026-08-14")  -> objetivo de agosto 2026
         objetivoDeMes(tajo, "2026-08")       -> idem, con clave de mes

       Devuelve `null` cuando no hay objetivo definido (mes fuera del rango
       2026-06 .. 2027-12, o tajo sin objetivos como Comuneros). El llamador
       debe mostrar «Sin objetivo definido» y NO caer al valor fijo antiguo
       de `CotaControl`: ese campo ya no representa el objetivo vigente.

       La búsqueda normaliza el tajo con `claveTajo`, así que «Tabaco»,
       «TABACO» y «la_puente» resuelven a la misma entrada. */
    function objetivoMensual(tajo, fechaOMes) {
        const cfg = (CONFIG.curvasSecado && CONFIG.curvasSecado.objetivosMensuales) || null;
        if (!cfg || !cfg.meses) return null;
        const claveMes = String(fechaOMes || "").slice(0, 7);
        if (!/^\d{4}-\d{2}$/.test(claveMes)) return null;
        const fila = cfg.meses[claveMes];
        if (!fila) return null;
        const buscado = claveTajo(tajo || "");
        /* Las claves del objeto están en MAYÚSCULAS con guion. Se comparan
           todas contra `claveTajo` para no depender de cómo se escribió. */
        const nombre = Object.keys(fila).find(k => claveTajo(k) === buscado);
        if (!nombre) return null;
        const valor = Number(fila[nombre]);
        return Number.isFinite(valor) ? valor : null;
    }

    /* ¿El tajo usa objetivos mensuales? Solo EWP, Tabaco y La Puente.
       Comuneros conserva su configuración (cota pendiente). */
    function tajoConObjetivoMensual(tajo) {
        const cfg = (CONFIG.curvasSecado && CONFIG.curvasSecado.objetivosMensuales) || null;
        if (!cfg || !cfg.meses) return false;
        const buscado = claveTajo(tajo || "");
        return Object.keys(cfg.meses).some(m =>
            Object.keys(cfg.meses[m]).some(k => claveTajo(k) === buscado)
        );
    }

    /* Todos los meses con objetivo declarado para un tajo, ordenados.
       Se usa para saber hasta dónde dibujar la serie de objetivo. */
    function mesesConObjetivo(tajo) {
        const cfg = (CONFIG.curvasSecado && CONFIG.curvasSecado.objetivosMensuales) || null;
        if (!cfg || !cfg.meses) return [];
        const buscado = claveTajo(tajo || "");
        return Object.keys(cfg.meses)
            .filter(m => Object.keys(cfg.meses[m]).some(k => claveTajo(k) === buscado))
            .sort();
    }

    /* ==================================================================
       CURVA DE OBJETIVO CONTINUA
       ==================================================================
       Una sola curva para Día, Semana y Mes.

       MODELO
         Los objetivos mensuales se anclan al DÍA 1 de su mes, que es
         exactamente la posición temporal que ya usaba la vista Mes
         (`claveMes + "-01"`). Entre dos anclas consecutivas la curva es
         una RECTA: se interpola linealmente en días reales. Fuera del
         primero y del último ancla no se extrapola; la curva termina donde
         termina el proyecto.

         Ene–jun de 2026 tienen la misma meta, así que su tramo sale
         horizontal sin ningún caso especial. Desde junio la curva empieza a
         inclinarse mes a mes.

       POR QUÉ NO UN ESCALÓN
         El escalón dibujaba un salto vertical en el día 1 de cada mes. El
         usuario lo rechazó: el objetivo es una TRAYECTORIA de descenso, no
         un valor que cambia de golpe. La recta entre anclas es una
         interpolación explícita de la meta, no una medición inventada.

       RECORTE
         El cálculo se hace SIEMPRE contra la lista completa de anclas del
         tajo, no contra las visibles. Así el tramo que se muestra al filtrar
         es un trozo de la misma curva y no cambia de forma al mover fechas. */
    const cacheAnclajesObjetivo = {};

    /* Anclas ordenadas: [{ mes, dia, valor }]. `dia` es un entero de días
       desde la época, para poder interpolar sin volver a parsear fechas. */
    function anclajesObjetivo(tajo) {
        const clave = claveTajo(tajo || "");
        if (cacheAnclajesObjetivo[clave]) return cacheAnclajesObjetivo[clave];
        const lista = [];
        mesesConObjetivo(tajo).forEach(mes => {
            const valor = objetivoMensual(tajo, mes);
            if (!Number.isFinite(valor)) return;
            lista.push({ mes: mes, dia: fechaADia(mes + "-01"), valor: valor });
        });
        lista.sort((a, b) => a.dia - b.dia);
        cacheAnclajesObjetivo[clave] = lista;
        return lista;
    }

    /* Valor de la curva objetivo en una fecha.
       Devuelve { valor, interpolado }:
         - coincidencia exacta con un ancla -> valor ORIGINAL del mes,
           `interpolado: false`;
         - fecha intermedia -> recta entre las dos anclas vecinas,
           `interpolado: true` (es una meta deducida, no una medición);
         - fuera del rango declarado o tajo sin objetivos -> `valor: null`.

       El redondeo a centésimas mantiene el mismo formato que las cotas de
       SharePoint (`-172,71`), así la tabla y el tooltip no muestran colas
       flotantes del tipo `-172,70666666666667`. */
    function objetivoCurvaEn(tajo, fechaIso) {
        const f = String(fechaIso || "");
        if (!/^\d{4}-\d{2}-\d{2}$/.test(f)) return { valor: null, interpolado: false };
        const dia = fechaADia(f);
        const anclas = anclajesObjetivo(tajo);
        if (!anclas.length) return { valor: null, interpolado: false };
        for (let i = 0; i < anclas.length; i += 1) {
            if (anclas[i].dia === dia) return { valor: anclas[i].valor, interpolado: false };
        }
        if (dia < anclas[0].dia || dia > anclas[anclas.length - 1].dia) {
            return { valor: null, interpolado: false };
        }
        for (let i = 0; i < anclas.length - 1; i += 1) {
            const a = anclas[i];
            const b = anclas[i + 1];
            if (dia <= a.dia || dia >= b.dia) continue;
            const u = (dia - a.dia) / (b.dia - a.dia);
            return {
                valor: Math.round((a.valor + (b.valor - a.valor) * u) * 100) / 100,
                interpolado: true
            };
        }
        return { valor: null, interpolado: false };
    }

    /* Fecha mínima visible. Sustituye al borrado de registros: la lista
       conserva todo, pero la curva no mira antes de esta fecha. */
    function fechaMinimaCurva() {
        const f = (CONFIG.curvasSecado && CONFIG.curvasSecado.periodoMinimo) || "";
        return /^\d{4}-\d{2}-\d{2}$/.test(String(f)) ? String(f) : "";
    }

    /* Caché por sumidero: cambiar de tajo y volver no repite la consulta. */
    const curvasCache = {};



    /* Preferencias de la curva. Vive FUERA del closure de montarCurvaSecado
       para que la granularidad y el periodo elegidos se conserven al cambiar
       de tajo, igual que hace `chartPrefs` con el histórico de la ficha de
       bomba.

       SOLO EN MEMORIA (no usa localStorage): al recargar la pagina se vuelve
       a la ventana predeterminada de los ultimos 7 dias, tal como se pidió.

         gran     -> "dia" | "semana" | "mes"
         ventana  -> { desde, hasta, etiqueta, modo } elegida por el usuario.
                     null = usar la ventana por defecto de la granularidad. */
    const curvaPrefs = { gran: "mes", ventana: null };

    /* Pestañas de granularidad de la curva, en orden de la barra.
       Se declaran aquí para poder pintar el HTML con la pestaña activa ya
       marcada y para que la sincronización use UNA sola fuente de verdad. */
    const CURVA_GRANS = [
        { id: "dia", etiqueta: "Día", titulo: "Últimos 7 días calendario, incluido hoy" },
        { id: "semana", etiqueta: "Semana", titulo: "Un punto por semana (promedio)" },
        { id: "mes", etiqueta: "Mes", titulo: "Vista anual: promedio por mes y objetivo FYB27 por mes" }
    ];

    /* Normaliza la granularidad recordada. Si un valor viejo o inválido
       quedara en `curvaPrefs.gran`, la barra no tendría pestaña que marcar. */
    function granCurvaValida(gran) {
        return CURVA_GRANS.some(g => g.id === gran) ? gran : "dia";
    }

    /* Barra de granularidad según el estado recordado.
       Marcar la pestaña activa NO es solo estético: la ventana, las fechas
       Desde/Hasta y la gráfica se calculan con `curvaPrefs.gran`. Si el HTML
       pintara siempre "Día" por defecto, al abrir un tajo con la vista Mes
       heredada la gráfica saldría mensual pero la barra diría "Día". */
    function botonesGranCurva(seccion) {
        const seccionOk = seccion || document;
        seccionOk.querySelectorAll("[data-curva-gran]").forEach(tab => {
            const on = tab.dataset.curvaGran === curvaPrefs.gran;
            tab.classList.toggle("is-active", on);
            tab.setAttribute("aria-selected", on ? "true" : "false");
            tab.tabIndex = on ? 0 : -1;
        });
    }


    /* Ventana elegida por el usuario para una granularidad.
       Devuelve una copia (no la referencia guardada) para que `ventana`
       dentro del closure pueda mutarse sin corromper la preferencia.
       Devuelve null si no hay nada guardado: entonces el llamador aplica la
       ventana predeterminada.

       NOTA: la acción de GUARDAR sí vive dentro de `montarCurvaSecado`
       (como `guardarVentanaSesion`), porque necesita leer la variable
       `ventana` de ese closure. Ponerla aquí fuera lanzaba
       "ventana is not defined". */
    function ventanaRecordada(gran) {
        const v = curvaPrefs.ventana;
        if (!v || !v.desde || !v.hasta) return null;
        if (curvaPrefs.gran !== gran) return null;
        return { desde: v.desde, hasta: v.hasta, etiqueta: v.etiqueta, modo: v.modo };
    }

    /* Monta la curva dentro de la seccion ya pintada.
       Token por contenedor: si el usuario salta de Tabaco a EWP antes de que
       llegue la respuesta, la de Tabaco se descarta y no se dibuja sobre EWP. */
    function montarCurvaSecado(seccion, sumidero) {
        const cuerpo = seccion.querySelector("[data-curva-cuerpo]");
        const tabla = seccion.querySelector("[data-curva-tabla]");
        const desdeInput = seccion.querySelector("[data-curva-desde]");
        const hastaInput = seccion.querySelector("[data-curva-hasta]");
        const detalleBox = seccion.querySelector("[data-curva-detalle]");
        const etiquetaEl = seccion.querySelector("[data-curva-ventana-etiqueta]");
        const chipEl = seccion.querySelector("[data-curva-chip]");
        const btnPrev = seccion.querySelector('[data-curva-nav="prev"]');
        const btnNext = seccion.querySelector('[data-curva-nav="next"]');
        const btnReset = seccion.querySelector("[data-curva-reset]");
        if (!cuerpo) return;

        const clave = sumidero.tajo;
        const token = String((parseInt(seccion.getAttribute("data-token"), 10) || 0) + 1);
        seccion.setAttribute("data-token", token);

        /* Al montar el panel de un tajo se empieza SIEMPRE en escala
           automática: heredar el rango manual de otro tajo podría ocultar
           lecturas sin que el usuario lo notara. El mismo reinicio ocurre en
           cada `aplicarYLimpiar()`, que es donde cambian tajo, granularidad,
           flechas y fechas. */
        curvaEscala.modo = "auto";
        curvaEscala.min = null;
        curvaEscala.max = null;

        /* ---------- Estado de la vista ----------
           `curvaPrefs.gran` se guarda FUERA del closure para conservar la
           granularidad al cambiar de tajo, igual que el histórico de la
           ficha de bomba. Se normaliza aquí para que un valor viejo o
           inválido no deje la barra sin pestaña activa. */
        curvaPrefs.gran = granCurvaValida(curvaPrefs.gran);
        let limites = null;    // {min, max} ISO con datos
        let ventana = null;    // {desde, hasta, etiqueta, modo}
        let ancla = null;      // fecha de referencia para la ventana por defecto
        let regs = [];         // registros completos del sumidero

        /* Guarda la ventana activa como preferencia de la sesión.
           DEBE vivir dentro de este closure: lee la variable `ventana` de
           aquí arriba. Al recargar la página `curvaPrefs` se reinicia, así
           que no hay persistencia entre sesiones (es deliberado). */
        function guardarVentanaSesion() {
            curvaPrefs.ventana = ventana ? {
                desde: ventana.desde, hasta: ventana.hasta,
                etiqueta: ventana.etiqueta, modo: ventana.modo
            } : null;
        }

        /* La barra se marca con el estado heredado ANTES de pedir datos:
           así la pestaña correcta ya está resaltada desde el primer render,
           aunque la consulta tarde o falle. */
        botonesGranCurva(seccion);

        /* Etiqueta larga de mes: "Enero 2026". */
        function mesLargo(anio, mes) {
            const nombre = MESES_LARGOS[mes];
            return nombre.charAt(0).toUpperCase() + nombre.slice(1) + " " + anio;
        }
        function diaCortoIso(iso) {
            const f = fechaDeIso(iso);
            return f ? diaCorto(f) : iso;
        }

        /* ---------- Ventana por defecto de cada granularidad ----------
             Día    -> ULTIMOS 7 DIAS CALENDARIO, incluido hoy
             Semana -> 10 semanas terminando en la semana del ancla
             Mes    -> año calendario del ancla (1 ene .. 31 dic)

           En Día NO se usan «las ultimas 7 mediciones»: son 7 dias de
           calendario. Un dia sin lectura ocupa igual su posicion en el eje y
           queda como hueco, de modo que el periodo siempre abarca la misma
           amplitud temporal. */
        function diasVistaDia() {
            const n = Number((CONFIG.curvasSecado || {}).diasVistaInicial);
            return Number.isFinite(n) && n > 0 ? Math.round(n) : 7;
        }

        function ventanaPorDefecto(gran, fechaAncla) {
            const f = fechaAncla || fechaDeIso(limites.max);
            if (gran === "dia") {
                /* Se ancla en HOY, no en la ultima fecha con datos: el
                   usuario pidio explicitamente «los ultimos 7 dias
                   calendario, incluido hoy». */
                const hoy = new Date();
                const fin = new Date(Date.UTC(hoy.getUTCFullYear(), hoy.getUTCMonth(), hoy.getUTCDate()));
                const ini = sumarDias(fin, -(diasVistaDia() - 1));
                const piso = fechaMinimaCurva();
                return {
                    desde: piso && isoDe(ini) < piso ? piso : isoDe(ini),
                    hasta: isoDe(fin),
                    etiqueta: diaCortoIso(piso && isoDe(ini) < piso ? piso : isoDe(ini)) + " – " + diaCortoIso(isoDe(fin)),
                    modo: "dias-7"
                };
            }
            if (!f) return null;
            if (gran === "semana") {
                /* Misma ventana que el Histórico: 10 semanas lunes-domingo. */
                const domingoFin = sumarDias(lunesDeFecha(f), 6);
                const lunesIni = sumarDias(domingoFin, -69);
                return {
                    desde: isoDe(lunesIni),
                    hasta: isoDe(domingoFin),
                    etiqueta: diaCortoIso(isoDe(lunesIni)) + " – " + diaCortoIso(isoDe(domingoFin)),
                    modo: "10-semanas"
                };
            }
            /* Mes = AÑO CALENDARIO COMPLETO, 1 de enero a 31 de diciembre.

               El eje SIEMPRE tiene las doce posiciones del año, aunque los
               primeros meses no tengan ni lecturas ni objetivo. Cada serie
               decide por su cuenta qué pintar:
                 - la cota registrada termina en su último mes con medición;
                 - la cota objetivo FYB27 llega hasta diciembre del año.

               Antes esta ventana arrancaba en junio de 2026 (el piso del
               proyecto), lo que recortaba el eje y dejaba enero-mayo fuera.
               El piso del proyecto sigue vigente, pero solo para las
               LECTURAS: no recorta el eje ni la proyección.

               Se usa el año de la FECHA ANCLA (la última con datos), no el
               año del sistema: así un sumidero que dejó de medirse en 2026
               sigue abriendo en 2026 y no salta a un 2027 sin lecturas. */
            const y = f.getUTCFullYear();
            const desdeAnio = isoDe(new Date(Date.UTC(y, 0, 1)));
            const hastaAnio = isoDe(new Date(Date.UTC(y, 11, 31)));
            return {
                desde: desdeAnio,
                hasta: hastaAnio,
                etiqueta: String(y),
                modo: "anio"
            };
        }

        /* ---------- Flechas: una unidad natural de la vista activa ----------
             Día    -> 7 días (una ventana completa)
             Semana -> 1 semana (7 días)
             Mes    -> 1 año */
        function desplazar(direccion) {
            if (!ventana) return null;
            if (ventana.modo === "personalizado") {
                const dur = Math.round((fechaDeIso(ventana.hasta) - fechaDeIso(ventana.desde)) / 86400000);
                const nuevoDesde = sumarDias(fechaDeIso(ventana.desde), direccion * (dur + 1));
                const nuevoHasta = sumarDias(nuevoDesde, dur);
                return {
                    desde: isoDe(nuevoDesde),
                    hasta: isoDe(nuevoHasta),
                    etiqueta: diaCortoIso(isoDe(nuevoDesde)) + " – " + diaCortoIso(isoDe(nuevoHasta)),
                    modo: "personalizado"
                };
            }
            if (curvaPrefs.gran === "dia") {
                /* Desplaza la ventana de 7 días entera, conservando su
                   amplitud. Antes saltaba de mes en mes, que ya no aplica. */
                const paso = diasVistaDia();
                const ini = sumarDias(fechaDeIso(ventana.desde), direccion * paso);
                const fin = sumarDias(fechaDeIso(ventana.hasta), direccion * paso);
                return {
                    desde: isoDe(ini), hasta: isoDe(fin),
                    etiqueta: diaCortoIso(isoDe(ini)) + " – " + diaCortoIso(isoDe(fin)),
                    modo: "dias-7"
                };
            }
            if (curvaPrefs.gran === "semana") {
                const ini = sumarDias(fechaDeIso(ventana.desde), direccion * 7);
                const fin = sumarDias(fechaDeIso(ventana.hasta), direccion * 7);
                return {
                    desde: isoDe(ini), hasta: isoDe(fin),
                    etiqueta: diaCortoIso(isoDe(ini)) + " – " + diaCortoIso(isoDe(fin)),
                    modo: "10-semanas"
                };
            }
            const base = fechaDeIso(ventana.desde);
            return ventanaPorDefecto("mes",
                new Date(Date.UTC(base.getUTCFullYear() + direccion, 0, 1)));
        }

        /* ¿Hay datos en esa dirección? Se compara con los límites reales del
           sumidero, no con la ventana visible.

           EXCEPCIÓN: si el tajo tiene objetivos mensuales, la flecha SIGUIENTE
           también se habilita para los años que tengan objetivo aunque no
           tengan mediciones. El usuario pidió poder ver 2027 completo, y ese
           año solo existe como meta: si se condicionara a `limites.max`, la
           vista 2027 sería inalcanzable. La flecha ANTERIOR sigue exigiendo
           datos (no tiene sentido navegar a un pasado vacío). */
        function hayDatos(direccion) {
            if (!ventana || !limites) return false;
            const v = desplazar(direccion);
            if (!v) return false;
            if (direccion < 0) return v.hasta >= limites.min && v.desde < ventana.desde;
            if (v.desde <= limites.max && v.hasta > ventana.hasta) return true;
            /* ¿Hay objetivo mensual en el año destino? */
            if (curvaPrefs.gran === "mes" && tajoConObjetivoMensual(sumidero.tajo)) {
                const anioDestino = String(v.desde).slice(0, 4);
                return mesesConObjetivo(sumidero.tajo).some(m => m.slice(0, 4) === anioDestino);
            }
            return false;
        }

        /* ---------- Agregación por semana o por mes ----------
           PROMEDIO de las lecturas REALES del grupo. Los días sin muestra no
           entran al promedio (no cuentan como cero). */
        function agruparLecturas(lista, gran) {
            if (gran === "dia") return null;
            const grupos = new Map();
            lista.forEach(r => {
                const f = fechaDeIso(r.fecha);
                if (!f) return;
                let key, etiqueta, inicio;
                if (gran === "mes") {
                    /* `key` es 1-based ("2026-01".."2026-12") para que el
                       numero coincida con el MES real. Antes se usaba
                       `getUTCMonth()` (0-based), asi que enero daba "00" y al
                       restarle 1 para indexar los doce meses daba -1:
                       ninguna lectura caia en su mes y la vista anual salia
                       vacia. */
                    const mes1 = f.getUTCMonth() + 1;
                    key = f.getUTCFullYear() + "-" + String(mes1).padStart(2, "0");
                    etiqueta = MESES_CORTOS[f.getUTCMonth()];
                    inicio = key;
                } else {
                    const lunes = lunesDeFecha(f);
                    key = isoDe(lunes);
                    etiqueta = diaCorto(lunes);
                    inicio = key;
                }
                if (!grupos.has(key)) {
                    grupos.set(key, { inicio, etiqueta, suma: 0, n: 0,
                                      cota: Number.isFinite(r.cota) ? r.cota : null,
                                      comentarios: 0, fechaRef: r.fecha });
                }
                const g = grupos.get(key);
                /* ---------- REGLA DE MUESTRAS VÁLIDAS ----------
                   Solo entra en la suma y en el denominador una lectura que
                   sea un NÚMERO finito. Se comprueba el TIPO, no la
                   "veracidad" del valor:

                     - `null` / `undefined`  -> no cuenta (día sin medición)
                     - `""` / `"   "`        -> no cuenta (vacío del CSV/lista)
                     - `"abc"`, NaN          -> no cuenta
                     - `0`                   -> SÍ cuenta (es una lectura real)

                   `Number.isFinite` ya rechaza null, undefined, strings y NaN
                   (no convierte), a diferencia de `Number(x)`, que daba 0 para
                   `" "` y hundía el promedio del mes. El denominador es el
                   número de MUESTRAS VÁLIDAS, nunca el número de días del
                   calendario ni el de filas del grupo: si un mes tiene 31 filas
                   y 10 lecturas, el promedio divide entre 10.

                   Si no queda ninguna muestra válida, `nivel` sale `null`
                   (ver el `.map` de abajo), nunca 0. */
                if (typeof r.nivel === "number" && Number.isFinite(r.nivel)) {
                    g.suma += r.nivel;
                    g.n += 1;
                }
                if (Number.isFinite(r.cota)) g.cota = r.cota;
                if (r.comentario) g.comentarios += 1;
                if (r.fecha < g.fechaRef) g.fechaRef = r.fecha;
            });
            return Array.from(grupos.values())
                .sort((a, b) => a.inicio.localeCompare(b.inicio))
                .map(g => ({
                    /* `inicio` es IMPRESCINDIBLE: los consumidores agrupan por
                       esta clave ("2026-01" en Mes, el lunes ISO en Semana).
                       Al omitirla aqui, `String(undefined).slice(5,7)` daba
                       "de" y `Number("de")` daba NaN: las doce posiciones del
                       año quedaban vacias y la vista Mes salia sin datos. */
                    inicio: g.inicio,
                    fecha: g.inicio,
                    etiqueta: g.etiqueta,
                    /* Promedio sobre muestras VÁLIDAS. `g.n === 0` -> `null`
                       (período sin dato, NUNCA 0). */
                    nivel: g.n ? Math.round((g.suma / g.n) * 100) / 100 : null,
                    lecturas: g.n,
                    /* Suma y denominador viajan en el objeto para que el
                       tooltip y la tabla puedan mostrar el cálculo exacto
                       («10 muestras · suma −1071,36») sin recalcularlo. */
                    suma: g.n ? Math.round(g.suma * 100) / 100 : null,
                    cota: g.cota,
                    /* Un grupo puede tener comentarios y ninguna lectura
                       válida: el comentario se conserva y el nivel queda null. */
                    comentario: g.comentarios ? g.comentarios + " lectura(s)" : "",
                    /* `tieneFila` = el grupo existe en el dato, aunque no tenga
                       medición. Se usa para no inventar posiciones. */
                    tieneFila: true,
                    sinMuestras: g.n === 0
                }));
        }

        /* ---------- OBJETIVO DE UNA POSICIÓN DEL EJE ----------
           Las tres vistas leen la MISMA curva continua (`objetivoCurvaEn`).
           Lo único que cambia es la FECHA donde se evalúa, es decir, el tramo
           que se recorta:

             Mes    -> día 1 del mes (ancla exacta: valor ORIGINAL del mes)
             Semana -> lunes de la semana (valor interpolado de la curva)
             Día    -> la propia fecha (lo resuelve `construirSerieDiaria`)

           Antes Semana promediaba los objetivos de los días con lectura, y eso
           hacía que la meta dependiera de cuántos días tuvieran dato. Ahora se
           evalúa la curva en la fecha de la posición: la forma es idéntica en
           las tres vistas y filtrar fechas solo recorta el tramo. */
        function objetivoDelPeriodo(gran, inicio) {
            if (gran === "mes") return objetivoMensual(sumidero.tajo, inicio);
            return objetivoCurvaEn(sumidero.tajo, inicio).valor;
        }

        function serieDelPeriodo(lista) {
            const gran = curvaPrefs.gran;

            if (gran === "mes") {
                /* POSICIONES DEL RANGO VISIBLE, no las doce fijas del año.

                   La regla «enero–diciembre» corresponde SOLO al rango anual
                   predeterminado. Con un rango personalizado el eje X se
                   ajusta al intervalo y lo distribuye por todo el ancho:

                     01/08/2026 – 31/12/2026 -> ago, sep, oct, nov, dic
                     01/06/2026 – 30/09/2026 -> jun, jul, ago, sep

                   Sin posiciones vacías por fuera del rango. Los meses SIN
                   datos que quedan DENTRO del rango se conservan, incluidos
                   los futuros con objetivo: la proyección llega hasta el
                   final del rango y la serie real termina en su última
                   lectura. `agruparLecturas` devuelve `inicio` "AAAA-MM". */
                const agrupado = agruparLecturas(lista, "mes") || [];
                const porMes = {};
                agrupado.forEach(g => { porMes[String(g.inicio)] = g; });

                const ini = fechaDeIso(ventana.desde);
                const fin = fechaDeIso(ventana.hasta);
                if (!ini || !fin) return [];

                /* Se recorre mes a mes desde el primero del rango hasta el
                   último: el día del mes no importa, solo el mes. */
                let cursor = new Date(Date.UTC(ini.getUTCFullYear(), ini.getUTCMonth(), 1));
                const tope = new Date(Date.UTC(fin.getUTCFullYear(), fin.getUTCMonth(), 1));

                const salida = [];
                while (cursor <= tope) {
                    const y = cursor.getUTCFullYear();
                    const m = cursor.getUTCMonth() + 1;
                    const claveMes = y + "-" + String(m).padStart(2, "0");
                    const g = porMes[claveMes];
                    salida.push({
                        fecha: claveMes + "-01",
                        etiqueta: MESES_CORTOS[m - 1],
                        /* Sin medición -> null. La serie real TERMINA aquí:
                           no se prolonga ni se rellena con ceros. */
                        nivel: g ? g.nivel : null,
                        /* Denominador real del promedio: MUESTRAS VÁLIDAS del
                           mes, no días del calendario ni filas del grupo. */
                        lecturas: g ? g.lecturas : 0,
                        suma: g && Number.isFinite(g.suma) ? g.suma : null,
                        /* Objetivo del mes. `null` = «Sin objetivo definido». */
                        cota: objetivoMensual(sumidero.tajo, claveMes),
                        comentario: g ? g.comentario : "",
                        tieneFila: !!g
                    });
                    cursor = new Date(Date.UTC(y, m, 1));
                }
                return salida;
            }

            if (gran === "semana") {
                const agrupado = agruparLecturas(lista, "semana") || [];
                const porInicio = {};
                agrupado.forEach(g => { porInicio[g.inicio] = g; });

                /* La meta de cada semana es la CURVA CONTINUA evaluada en el
                   lunes de esa semana. Antes se promediaban los objetivos de
                   los días CON LECTURA de la semana: el resultado dependía de
                   cuántos días tuvieran dato y hacía que la línea cambiara de
                   forma al filtrar. Ahora es siempre el mismo tramo de la
                   misma curva, solo recortado al rango. */
                const salida = [];
                let lunes = lunesDeFecha(fechaDeIso(ventana.desde));
                const fin = fechaDeIso(ventana.hasta);
                while (lunes <= fin) {
                    const iso = isoDe(lunes);
                    const g = porInicio[iso];
                    salida.push({
                        fecha: iso,
                        etiqueta: diaCorto(lunes),
                        nivel: g ? g.nivel : null,
                        lecturas: g ? g.lecturas : 0,
                        suma: g && Number.isFinite(g.suma) ? g.suma : null,
                        cota: objetivoDelPeriodo("semana", iso),
                        comentario: g ? g.comentario : "",
                        tieneFila: !!g,
                        rango: diaCorto(lunes) + " – " + diaCorto(sumarDias(lunes, 6))
                    });
                    lunes = sumarDias(lunes, 7);
                }
                return salida;
            }

            /* Día: serie diaria completa. Se pasan los extremos de la
               ventana visible para que el eje abarque EXACTAMENTE el periodo
               elegido, no solo los días que tienen lectura. */
            return construirSerieDiaria(lista, ventana.desde, ventana.hasta);
        }

        const pintar = registros => {
            /* Respuesta obsoleta: el contenedor ya no es el de este tajo o
               ya se pidió otra cosa. La comparacion va con claveTajo porque
               el id del mapa ("TABACO") y el valor de la columna Tajo
               ("Tabaco") no se escriben igual. */
            if (!document.contains(seccion)) return;
            if (seccion.getAttribute("data-token") !== token) return;
            if (claveTajo(seccion.getAttribute("data-tajo")) !== claveTajo(sumidero.tajo)) return;

            if (!registros || !registros.length) {
                /* CONSULTA CORRECTA CON CERO FILAS. No es un error: la lista
                   respondio 200 y este sumidero no tiene registros. Se dice
                   asi, sin mencionar fallos de conexion, porque antes un
                   caso y otro se veian igual y costaba saber donde mirar. */
                cuerpo.innerHTML = `<div class="detalle-hueco hueco-curva">
                    <i class="fas fa-chart-line"></i>
                    <span>Sin datos de curva de secado</span>
                    <span class="detalle-hueco-nota">La lista ${escaparAtributo(CONFIG.sharePoint.lists.curvasSecado || "BomCurvasSecado")} no tiene registros de ${escaparAtributo(sumidero.nombre || clave)}.</span>
                </div>`;
                if (tabla) tabla.innerHTML = "";
                if (detalleBox) detalleBox.style.display = "none";
                return;
            }

            /* Límites reales del sumidero (nunca "hoy").
               El mínimo se recorta al período del proyecto: las lecturas
               anteriores a `periodoMinimo` no cuentan para el eje, el rango
               de fechas ni los promedios. Los registros siguen en SharePoint. */
            const pisoPeriodo = fechaMinimaCurva();
            regs = pisoPeriodo
                ? registros.filter(r => r.fecha >= pisoPeriodo)
                : registros;
            const fechas = regs.map(r => r.fecha).sort();
            limites = { min: fechas[0], max: fechas[fechas.length - 1] };
            ancla = fechaDeIso(limites.max);

            /* Sincroniza la barra con la ventana activa. Se vuelve a marcar
               la pestaña porque este método corre en cada `aplicar()`: si la
               granularidad cambió, la barra queda alineada con la ventana y
               con la gráfica en el mismo paso. */
            function sincronizarControles() {
                botonesGranCurva(seccion);
                if (etiquetaEl) etiquetaEl.textContent = ventana.etiqueta;
                if (chipEl) chipEl.hidden = ventana.modo !== "personalizado";
                /* Los topes del input NO pueden recortar la ventana activa:
                   en Mes el año empieza en enero, pero `limites.min` es la
                   primera lectura (junio). Si el `min` quedara en junio, un
                   input con value "2026-01-01" aparecería marcado como
                   inválido y el navegador podría limpiarlo. */
                const topeMin = ventana.desde < limites.min ? ventana.desde : limites.min;
                const topeMax = ventana.hasta > limites.max ? ventana.hasta : limites.max;
                if (desdeInput) {
                    desdeInput.min = topeMin; desdeInput.max = topeMax;
                    desdeInput.value = ventana.desde;
                }
                if (hastaInput) {
                    hastaInput.min = topeMin; hastaInput.max = topeMax;
                    hastaInput.value = ventana.hasta;
                }
                if (btnPrev) {
                    const ok = hayDatos(-1);
                    btnPrev.disabled = !ok;
                    btnPrev.title = ok ? "Periodo anterior" : "No hay datos anteriores en el período del proyecto";
                }
                if (btnNext) {
                    const ok = hayDatos(1);
                    btnNext.disabled = !ok;
                    btnNext.title = ok ? "Periodo siguiente" : "No hay datos posteriores";
                }
            }

            const aplicar = () => {
                if (!ventana) return;
                /* Toda ventana que se muestra queda recordada para la
                   sesion: si el usuario cambia de tajo, vuelve a ella. */
                guardarVentanaSesion();
                /* Tajo activo para `construirSerieDiaria` (vista Día). Se
                   asigna aquí porque esa función vive fuera del closure. */
                objetivoTajoActual = sumidero.tajo;
                /* Doble filtro: ventana visible Y período del proyecto. Lo
                   segundo es defensa en profundidad: aunque alguien escriba
                   una fecha a mano anterior a junio, no se pinta ni se
                   promedia. */
                const piso = fechaMinimaCurva();
                const filtrados = regs.filter(r =>
                    r.fecha >= ventana.desde && r.fecha <= ventana.hasta
                    && (!piso || r.fecha >= piso)
                );
                sincronizarControles();

                /* ¿Este período tiene objetivo aunque no tenga lecturas?
                   Es el caso de 2027: cero mediciones, pero doce metas del
                   proyecto FYB27. Se debe DIBUJAR la serie de objetivo, no un
                   hueco: el usuario pidió ver el objetivo hasta diciembre del
                   año seleccionado. La serie real quedará vacía (sin puntos,
                   sin valores inventados), pero el eje y la meta se ven. */
                const hayObjetivoEnPeriodo = tajoConObjetivoMensual(sumidero.tajo)
                    && mesesConObjetivo(sumidero.tajo).some(m =>
                        m + "-01" >= ventana.desde && m + "-01" <= ventana.hasta);

                if (!filtrados.length && !hayObjetivoEnPeriodo) {
                    /* Sin lecturas en el periodo visible. Cuando el periodo
                       es el predeterminado de 7 días se dice EXACTAMENTE eso
                       y NO se retrocede a fechas anteriores ni se rellenan
                       datos: el usuario pidio ver ese rango, no otro. */
                    const esVentana7 = ventana.modo === "dias-7";
                    cuerpo.innerHTML = `<div class="detalle-hueco hueco-curva">
                        <i class="fas fa-chart-line"></i>
                        <span>${esVentana7 ? `Sin mediciones en los últimos ${diasVistaDia()} días` : "Sin datos de curva de secado"}</span>
                        <span class="detalle-hueco-nota">${esVentana7
                            ? "El rango predeterminado no tiene lecturas registradas. Usa las flechas o cambia las fechas para consultar otro periodo."
                            : `No hay registros entre ${escaparAtributo(ventana.desde)} y ${escaparAtributo(ventana.hasta)}.`}</span>
                    </div>`;
                    if (tabla) tabla.innerHTML = "";
                    return;
                }

                const serie = serieDelPeriodo(filtrados);
                /* En Día la serie ya abarca la ventana completa aunque haya
                   huecos: solo se considera vacía si NINGUNA posición tiene
                   lectura. En Semana/Mes la serie conserva todas las
                   posiciones del rango, así que puede haber serie sin
                   lecturas pero CON objetivo (2027). */
                const hayAlgunaLectura = serie.some(d => Number.isFinite(d.nivel));
                const hayAlgúnObjetivo = serie.some(d => Number.isFinite(d.cota));
                if (!serie.length || (!hayAlgunaLectura && !hayAlgúnObjetivo)) {
                    const esVentana7 = ventana.modo === "dias-7";
                    cuerpo.innerHTML = `<div class="detalle-hueco hueco-curva">
                        <i class="fas fa-chart-line"></i>
                        <span>${esVentana7 ? `Sin mediciones en los últimos ${diasVistaDia()} días` : "Sin datos de curva de secado"}</span>
                        <span class="detalle-hueco-nota">${esVentana7
                            ? "El rango predeterminado no tiene lecturas registradas. Usa las flechas o cambia las fechas para consultar otro periodo."
                            : "El período no tiene lecturas registradas."}</span>
                    </div>`;
                    if (tabla) tabla.innerHTML = "";
                    if (detalleBox) detalleBox.style.display = "none";
                    return;
                }

                /* `fueraDeEje` lo marca la propia gráfica: el eje se calcula
                   con cuantiles y deja fuera los valores extremos. La tabla y
                   el aviso necesitan la MISMA marca, así que se propaga aquí
                   y no se recalcula por su lado. */
                const extremos = limitesEjeCurva(serie);
                serie.forEach(d => {
                    d.fueraDeEje = Number.isFinite(d.nivel)
                        && (d.nivel < extremos.min || d.nivel > extremos.max);
                });

                /* ¿La cota existe en este periodo? Con objetivos mensuales la
                   respuesta es «sí» si algún mes del rango tiene objetivo,
                   aunque no haya lecturas (caso 2027). El objetivo ya viene
                   resuelto en `d.cota` por `serieDelPeriodo`, así que la
                   comprobación es la misma en los dos modos. */
                const enListaCota = (CONFIG.curvasSecado.tajosConCota || [])
                    .some(t => claveTajo(t) === claveTajo(sumidero.tajo));
                const aplicaCota = enListaCota
                    && !sumidero.pendiente
                    && serie.some(d => Number.isFinite(d.cota));

                cuerpo.innerHTML = chartCurvaSecado(serie, {
                    tajo: sumidero.tajo,
                    cotaAplica: aplicaCota,
                    /* `CotaControl` está confirmada por Operación en los cuatro
                       tajos de la lista cerrada. Si algún día llega marcada
                       como no confirmada, la unidad visible vuelve a «m». */
                    cotaConfirmada: true,
                    /* En Semana y Mes no se dibujan tramos punteados de hueco
                       ni marcas de medición aislada: cada punto ya es un
                       agregado y no existe un "día intermedio" que marcar. */
                    granularidad: curvaPrefs.gran,
                    aria: aplicaCota
                        ? `Curva de secado de ${sumidero.nombre || clave}: cota registrada y cota objetivo`
                        : `Curva de secado de ${sumidero.nombre || clave}: cota registrada`
                });
                pintarCurvaSecado(cuerpo);
                reajustarCurvas();

                if (tabla) tabla.innerHTML = tablaCurvaSecado(serie, {
                    tajo: sumidero.tajo,
                    recurso: "curva-detalle",
                    cotaAplica: aplicaCota,
                    cotaConfirmada: true,
                    granularidad: curvaPrefs.gran
                });
                if (detalleBox) detalleBox.style.display = "";

                cuerpo.querySelectorAll("[data-curva-aviso]").forEach(btn => {
                    btn.addEventListener("click", () => enfocarFilasCurva(btn));
                });
            };

            /* Redibujar cambia el canvas: la instancia anterior se destruye
               para no dejar el listener de resize apuntando a un nodo
               huerfano. Además se vuelve a escala automática: el eje Y debe
               recalcularse con los datos del NUEVO intervalo, sin heredar un
               rango manual que podría ocultar puntos. */
            const aplicarYLimpiar = () => {
                curvaEscala.modo = "auto";
                curvaEscala.min = null;
                curvaEscala.max = null;
                destruirCurvas();
                aplicar();
            };

            /* Ventana inicial.
               Se usa la que el usuario tenia activa en la sesion (si la hay)
               respetando su granularidad; si no, la predeterminada. Al
               recargar la pagina `curvaPrefs` nace limpio, asi que se vuelve
               a los ultimos 7 dias. */
            const heredada = ventanaRecordada(curvaPrefs.gran);
            ventana = heredada || ventanaPorDefecto(curvaPrefs.gran, ancla);
            aplicar();

            /* ---------- Controles ---------- */
            seccion.querySelectorAll("[data-curva-gran]").forEach(tab => {
                tab.addEventListener("click", () => {
                    const gran = granCurvaValida(tab.dataset.curvaGran);
                    if (gran === curvaPrefs.gran) return;
                    curvaPrefs.gran = gran;
                    botonesGranCurva(seccion);
                    /* Cambiar de pestaña descarta el rango manual SOLO si la
                       granularidad cambia: la ventana guardada pertenece a la
                       granularidad anterior y no seria coherente reusarla. */
                    curvaPrefs.ventana = null;
                    ventana = ventanaPorDefecto(gran, ancla);
                    aplicarYLimpiar();
                });
            });

            if (btnPrev) btnPrev.addEventListener("click", () => {
                const v = desplazar(-1);
                if (!v) return;
                ventana = v;
                aplicarYLimpiar();
            });
            if (btnNext) btnNext.addEventListener("click", () => {
                const v = desplazar(1);
                if (!v) return;
                ventana = v;
                aplicarYLimpiar();
            });
            if (etiquetaEl) etiquetaEl.addEventListener("click", () => {
                curvaPrefs.ventana = null;
                ventana = ventanaPorDefecto(curvaPrefs.gran, ancla);
                aplicarYLimpiar();
            });
            if (btnReset) btnReset.addEventListener("click", () => {
                /* Restablecer devuelve SIEMPRE a la ventana predeterminada de
                   la granularidad activa: en Día, los últimos 7 días
                   calendario incluido hoy. También descarta el rango manual
                   recordado para que no reaparezca al cambiar de tajo. */
                curvaPrefs.ventana = null;
                ventana = ventanaPorDefecto(curvaPrefs.gran, ancla);
                aplicarYLimpiar();
            });

            /* Edición manual de fechas: pasa a modo personalizado. */
            const rangoManual = () => {
                const d = desdeInput && desdeInput.value ? desdeInput.value : limites.min;
                const h = hastaInput && hastaInput.value ? hastaInput.value : limites.max;
                if (!d || !h) return;
                ventana = {
                    desde: d, hasta: h,
                    etiqueta: diaCortoIso(d) + " – " + diaCortoIso(h),
                    modo: "personalizado"
                };
                aplicarYLimpiar();
            };
            if (desdeInput) desdeInput.addEventListener("change", rangoManual);
            if (hastaInput) hastaInput.addEventListener("change", rangoManual);
        };

        /* Caché: cambiar de tajo y volver no repite la consulta. */
        if (curvasCache[clave]) { pintar(curvasCache[clave]); return; }

        if (!window.SPApi || !SPApi.puedeConsultar || !SPApi.puedeConsultar()) {
            cuerpo.innerHTML = `<div class="detalle-hueco hueco-curva">
                <i class="fas fa-plug"></i>
                <span>Sin conexión con SharePoint</span>
                <span class="detalle-hueco-nota">No se pueden leer las curvas de secado.</span>
            </div>`;
            if (detalleBox) detalleBox.style.display = "none";
            return;
        }

        SPApi.getCurvasSecado(clave)
            .then(registros => {
                curvasCache[clave] = registros || [];
                pintar(curvasCache[clave]);
            })
            .catch(err => {
                /* ERROR DE CARGA. Se distingue del caso vacio: aqui la
                   consulta NO se completo, asi que se muestra el mensaje
                   real de SharePoint (404, 401, 403...). */
                if (!document.contains(seccion) || seccion.getAttribute("data-token") !== token) return;
                cuerpo.innerHTML = `<div class="detalle-hueco hueco-curva hueco-error">
                    <i class="fas fa-exclamation-triangle"></i>
                    <span>No se pudo cargar la curva de secado</span>
                    <span class="detalle-hueco-nota">${escaparAtributo((err && err.message) || "Error de conexión.")}</span>
                </div>`;
                if (detalleBox) detalleBox.style.display = "none";
            });
    }

    /* "YYYY-MM-DD" menos N meses, sin bajar de `piso`. Se evita Date para no
       depender de la zona horaria: se opera con anio/mes/dia por separado. */
    function restarMeses(iso, meses, piso) {
        const p = String(iso || "").split("-");
        if (p.length !== 3) return piso || iso;
        let anio = Number(p[0]);
        let mes = Number(p[1]) - Number(meses || 0);
        while (mes < 1) { mes += 12; anio -= 1; }
        const dia = Math.min(Number(p[2]), diasDelMes(anio, mes));
        const calc = anio + "-" + String(mes).padStart(2, "0") + "-" + String(dia).padStart(2, "0");
        return (piso && calc < piso) ? piso : calc;
    }

    function diasDelMes(anio, mes) {
        const bisiesto = (anio % 4 === 0 && anio % 100 !== 0) || (anio % 400 === 0);
        const dias = [31, bisiesto ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        return dias[mes - 1] || 30;
    }

    /* Registros del periodo que Operación marcó para revisar.
       Se comparan por TAJO + FECHA + VALOR observado (tolerancia de una
       centésima). No hay ninguna regla del tipo "todo valor positivo": si
       se corrige el dato en SharePoint, deja de coincidir y el aviso
       desaparece solo. */
    function lecturasEnRevisionDe(tajo, filas) {
        const buscado = claveTajo(tajo || "");
        const marcadas = (CONFIG.curvasSecado && CONFIG.curvasSecado.lecturasEnRevision) || [];
        return (filas || []).filter(f => {
            if (!Number.isFinite(f.nivel)) return false;
            return marcadas.some(r =>
                claveTajo(r.tajo) === buscado
                && r.fecha === f.fecha
                && Math.abs(Number(r.valorObservado) - f.nivel) < 0.005
            );
        });
    }

    /* Tabla de detalle. Se muestran SOLO los dias con algo que contar:
       lectura, comentario o hueco dentro del rango. `Sin lectura` con su
       comentario es el dato que explica el hueco de la grafica.
       No se colorea la fila por superar la cota: ese juicio operativo no
       esta definido y en Tabaco lo superarian todas las lecturas.

       La unidad (m) va SOLO en el encabezado: repetirla en cada celda hacia
       que las cifras no se pudieran comparar de un vistazo.

       opciones: { tajo, recurso, cotaAplica }
         - `tajo` identifica los registros pendientes de revisión.
         - `recurso` es el data-atributo que los avisos de la gráfica usan
           para señalar filas concretas al abrirse (ver `enfocarFilasCurva`).
         - `cotaAplica` decide si la columna Cota existe. Cuando el tajo no
           tiene cota, la columna se OMITE por completo: no se deja una
           columna de guiones ni un "no aplica". */
    function tablaCurvaSecado(serie, opciones) {
        const op = opciones || {};
        const esMes = op.granularidad === "mes";
        /* En Mes el eje siempre tiene las doce posiciones del año. Las filas
           que no aportan nada —ni lectura, ni objetivo, ni comentario— se
           omiten para no llenar la tabla de «Sin lectura / Sin objetivo» en
           los meses previos al arranque del proyecto (enero a mayo de 2026).
           Esas posiciones siguen en la gráfica: solo se ahorran en el
           detalle. En Día y Semana se mantiene el criterio anterior, porque
           ahí el hueco ES el dato que explica la curva. */
        const filas = (serie || []).filter(d => esMes
            ? (d.nivel !== null || d.comentario || Number.isFinite(d.cota))
            : (d.nivel !== null || d.comentario || !d.tieneFila));
        if (!filas.length) return `<p class="mapa-empty">Sin lecturas ni comentarios en el periodo.</p>`;

        const conCota = op.cotaAplica === true;
        /* Unidad de los encabezados. `msnm` solo si la cota esta confirmada;
           si no, se conserva «m», que no afirma referencia vertical. */
        const unidadCota = op.cotaConfirmada === false ? "m" : "msnm";
        const revision = lecturasEnRevisionDe(op.tajo, filas);
        const revisionPorFecha = {};
        revision.forEach(r => { revisionPorFecha[r.fecha] = true; });
        const recurso = op.recurso || "curva-detalle";

        const cuerpo = filas.slice().reverse().map(d => {
            /* Dia sin medicion: texto gris legible, sin cursiva. */
            const nivel = d.nivel === null
                ? `<span class="curva-sin-lectura">Sin lectura</span>`
                : `<span class="curva-cifra">${d.nivel.toFixed(2)}</span>`;
            /* En Día y Semana casi toda fila es un valor INTERPOLADO, así que
               marcar cada una con un asterisco no distinguiría nada. La
               identificación del valor deducido se hace en el TOOLTIP, donde
               se compara contra la meta mensual concreta que el usuario está
               mirando. En Mes la columna es siempre el valor declarado. */
            const cota = Number.isFinite(d.cota)
                ? `<span class="curva-cifra">${d.cota.toFixed(2)}</span>`
                : `<span class="curva-sin-objetivo">Sin objetivo definido</span>`;
            /* Si hay comentario se muestra tal cual; si la celda queda vacia,
               guion largo en vez de un hueco en blanco. El recorte a dos
               lineas va en un div interno: el `td` debe seguir siendo celda. */
            const comentario = d.comentario
                ? `<div class="curva-comentario-texto">${escaparAtributo(d.comentario)}</div>`
                : `<span class="curva-guion">—</span>`;
            const enRevision = revisionPorFecha[d.fecha];
            return `<tr${enRevision ? ` class="curva-fila-revision" data-fila-revision="1"` : ""}>
                <td class="curva-celda-fecha">${escaparAtributo(d.fecha)}</td>
                <td class="curva-celda-num">${nivel}</td>
                ${conCota ? `<td class="curva-celda-num">${cota}</td>` : ""}
                <td class="curva-celda-comentario">${comentario}</td>
            </tr>`;
        }).join("");

        /* Vista de "lecturas fuera del rango visible": SOLO las que el eje
           dejo fuera. Se marca igual para que el usuario vea que es una
           lista filtrada y no el detalle completo. */
        const filasVisibles = filas.slice().reverse()
            .filter(d => d.nivel !== null && d.fueraDeEje);
        const vistas = {
            revision: revision.map(r => ({ fecha: r.fecha, nivel: r.nivel })),
            escala: filasVisibles.map(d => ({ fecha: d.fecha, nivel: d.nivel }))
        };

        return `<div class="curva-tabla-vistas" data-curva-vistas
                    data-vistas="${escaparAtributo(JSON.stringify(vistas))}"
                    data-recurso="${escaparAtributo(recurso)}"></div>
            <table class="doc-table curva-tabla">
            <thead><tr>
                <th class="curva-celda-fecha">Fecha</th>
                <th class="curva-celda-num">Cota registrada (${unidadCota})</th>
                ${conCota ? `<th class="curva-celda-num">Cota objetivo (${unidadCota})</th>` : ""}
                <th class="curva-celda-comentario">Comentario</th>            </tr></thead>
            <tbody>${cuerpo}</tbody>
        </table>`;
    }

    /* Abre el detalle y enfoca las filas que pide un aviso de la gráfica.
       `tipo` = "escala" | "revision". Se ejecuta en el mismo panel que el
       botón, así que no hace falta buscar nada fuera de él. */
    function enfocarFilasCurva(boton) {
        const seccion = boton.closest("[data-curva-secado]");
        if (!seccion) return;
        const tipo = boton.getAttribute("data-curva-aviso");
        const detalle = seccion.querySelector("[data-curva-detalle]");
        const vistasEl = seccion.querySelector("[data-curva-vistas]");

        if (detalle) detalle.open = true;

        if (!vistasEl) return;
        let vistas = null;
        try { vistas = JSON.parse(vistasEl.getAttribute("data-vistas") || "null"); } catch (e) { vistas = null; }
        const lista = vistas && vistas[tipo] ? vistas[tipo] : [];

        /* Se quita el resaltado anterior: el aviso describe SOLO el periodo
           y el tipo activos. */
        seccion.querySelectorAll(".curva-fila-enfocada").forEach(tr => tr.classList.remove("curva-fila-enfocada"));
        seccion.querySelectorAll("[data-curva-filtro-nota]").forEach(n => n.remove());

        if (!lista.length) return;

        const fechas = new Set(lista.map(x => x.fecha));
        const filasTabla = [...seccion.querySelectorAll(".curva-tabla tbody tr")];
        const enfocadas = filasTabla.filter(tr => fechas.has((tr.querySelector(".curva-celda-fecha") || {}).textContent));
        enfocadas.forEach(tr => tr.classList.add("curva-fila-enfocada"));

        /* Nota con el criterio: sin ella, el usuario ve unas filas marcadas
           sin saber por qué. */
        const nota = document.createElement("p");
        nota.setAttribute("data-curva-filtro-nota", "");
        nota.className = "curva-filtro-nota";
        const titulo = tipo === "escala"
            ? `${lista.length} lectura(s) fuera del rango visible del eje`
            : `${lista.length} lectura(s) pendiente(s) de revisión`;
        nota.innerHTML = `<i class="fas fa-${tipo === "escala" ? "exclamation-triangle" : "flag"}"></i>
            <strong>${titulo}</strong>
            <span>${lista.map(x => escaparAtributo(x.fecha) + " · " + Number(x.nivel).toFixed(2) + " m").join(" — ")}</span>
            <button type="button" class="curva-filtro-quitar">Ver todas</button>`;
        const tabla = seccion.querySelector(".curva-tabla");
        if (tabla) tabla.parentNode.insertBefore(nota, tabla);

        nota.querySelector(".curva-filtro-quitar").addEventListener("click", () => {
            enfocadas.forEach(tr => tr.classList.remove("curva-fila-enfocada"));
            nota.remove();
        });

        if (enfocadas.length && enfocadas[0].scrollIntoView) {
            enfocadas[0].scrollIntoView({ block: "nearest" });
        }
    }

    function showTajoPanel(tajoId) {
        const detail = document.getElementById("linea-detalle");
        if (!detail) return;

        /* El globo del hover puede seguir visible (o con la foto en vuelo)
           cuando se pulsa el tajo, y quedaria flotando ENCIMA del panel
           recien abierto. Se cierra aqui, en la primera linea y de forma
           incondicional: `ocultarHoverCard` cancela el temporizador de
           apertura, el de cierre y el carrusel, y sube el epoch para que
           una respuesta pendiente no lo vuelva a mostrar. */
        ocultarHoverCard();

        /* Las graficas del panel anterior apuntan a nodos que estan a punto
           de desaparecer: se destruyen antes de repintar. */
        destruirCurvas();
        destruirHistoricos();

        const tajo = (CONFIG.tajos || []).find(t => t.id === tajoId);
        const claveBuscada = claveTajo(tajoId);
        const estaciones = (operationalMapState && operationalMapState.stations) || [];
        const bombas = estaciones
            .filter(s => claveTajo(s.tajoId) === claveBuscada)
            .sort((a, b) => String(a.id).localeCompare(String(b.id), "es", { numeric: true }));

        /* Niveles declarados de ESTE tajo (puede no haber ninguno). */
        const niveles = (CONFIG.nivelesTajos || []).filter(n =>
            claveTajo(n.tajo) === claveBuscada && Number.isFinite(n.lat) && Number.isFinite(n.lng)
        );

        const filaBomba = s => {
            const st = CONFIG.estadosEstacion[normalizarEstado(s.estado)] || CONFIG.estadosEstacion.down;
            /* Fila compacta: punto de estado, codigo de la bomba y etiqueta
               de la linea. NADA MAS.

               Antes se pintaba tambien `s.nombre` ("Estacion Tabaco B1 -180
               N"), que en la columna estrecha del panel se recortaba a
               "Estacion Ta...". El nombre NO se pierde: sigue en
               BomEstaciones y se muestra completo en la ficha de la bomba.
               Aqui solo estorba: los tres datos utiles ya identifican el
               equipo sin ambiguedad. */
            return `<button type="button" class="nivel-bomba" data-tajo-bomba="${s.id}">
                <span class="line-state-dot" style="background:${st.color}"></span>
                <span class="nivel-bomba-id">
                    <strong>${s.id}</strong>
                    ${s.lineaId ? `<span class="nivel-bomba-linea">${s.lineaId}</span>` : ""}
                </span>
            </button>`;
        };

        let filas = "";
        if (niveles.length) {
            niveles.forEach(n => {
                const corto = nivelClave(n.nivel);
                const delNivel = bombas.filter(s => nivelDeEstacion(s) === corto);
                filas += `<div class="tajo-grupo-nivel">
                    <span class="tajo-grupo-titulo">${n.nombre}</span>
                    ${delNivel.length ? delNivel.map(filaBomba).join("") : `<p class="detalle-nota">Sin bombas en este nivel.</p>`}
                </div>`;
            });
            const sueltas = bombas.filter(s => !niveles.some(n => nivelClave(n.nivel) === nivelDeEstacion(s)));
            if (sueltas.length) {
                filas += `<div class="tajo-grupo-nivel">
                    <span class="tajo-grupo-titulo">Sin nivel asignado</span>
                    ${sueltas.map(filaBomba).join("")}
                </div>`;
            }
        } else {
            filas = bombas.length
                ? bombas.map(filaBomba).join("")
                : `<p class="mapa-empty">Sin bombas registradas en este tajo.</p>`;
        }

        const chipsNivel = niveles.length
            ? `<div class="tajo-niveles-chips">
                   ${niveles.map(n => `<button type="button" class="tajo-nivel-chip"
                        data-tajo-nivel="${n.nivel}" style="--chip-color:${n.color || "#00AFAA"}">
                        ${n.nombre}
                   </button>`).join("")}
               </div>`
            : "";

        /* ¿Este tajo tiene CURVA DE SECADO?
           `sumideroDeTajo` devuelve entrada SOLO para los cuatro tajos de
           `CONFIG.curvasSecado.tajosConCota`. Si devuelve null:
             - no se pinta la columna de la gráfica (ni titulo, ni filtros,
               ni mensaje "sin datos"),
             - el panel usa DOS columnas reales: bombas + panorámica,
             - no se consulta `BomCurvasSecado`.
           Así el panel del tajo queda igual que el del nivel en esos casos:
           nada de hueco central reservado. */
        const sumidero = sumideroDeTajo(tajoId);

        /* La rejilla cambia de forma segun haya curva o no.
           CON curva: la foto sube al encabezado (arriba a la derecha) y el
           cuerpo son DOS columnas, bombas a la izquierda y curva ocupando
           todo el ancho restante. Antes eran tres columnas con la foto en
           una lateral de 380 px, que le quitaba a la grafica justo el ancho
           que necesita para las fechas y el detalle.
           SIN curva: se conserva la distribucion anterior (bombas + foto). */

        /* Recuadro de reserva del encabezado: mantiene el hueco de la foto
           aunque no haya imagen, para que el panel no cambie de alto entre
           tajos. */
        const huecoFoto = (nota) => `<div class="detalle-hueco detalle-hueco-foto">
                <i class="fas fa-image"></i>
                <span>Sin fotografía disponible</span>
                <span class="detalle-hueco-nota">${nota || ""}</span>
            </div>`;

        const cabeceraDatosHtml = `<div class="detalle-col-datos">
                <header class="detalle-head">
                    <span class="detalle-estado" style="--estado-color:#00649E">Tajo</span>
                    <div class="detalle-titulo">
                        <h4>${tajo ? tajo.nombre : tajoId}</h4>
                        <p>Panel del tajo</p>
                    </div>
                </header>
                <div class="detalle-meta">
                    <div class="detalle-meta-item"><i class="fas fa-map-marker-alt"></i><b>Tajo</b><em>${tajo ? tajo.nombre : tajoId}</em></div>
                    <div class="detalle-meta-item"><i class="fas fa-water"></i><b>Bombas</b><em>${bombas.length}</em></div>
                    <div class="detalle-meta-item"><i class="fas fa-layer-group"></i><b>Niveles</b><em>${niveles.length || "—"}</em></div>
                    ${tajo && Number.isFinite(Number(tajo.lat)) ? `<div class="detalle-meta-item"><i class="fas fa-crosshairs"></i><b>Centro</b><em>${Number(tajo.lat).toFixed(5)}, ${Number(tajo.lng).toFixed(5)}</em></div>` : ""}
                </div>
                ${chipsNivel}
            </div>`;

        const bombasHtml = `<section class="detalle-nivel-bombas">
                    <span class="detalle-estado-bomba-label"><i class="fas fa-water"></i> Bombas de este tajo</span>
                    <div class="nivel-bombas-lista">${filas}</div>
                </section>`;

        const notaHtml = `<p class="detalle-nota"><i class="fas fa-info-circle"></i> ${tajo ? (tajo.fuente || "") : ""}</p>`;

        /* `columnaCurva` y el pintado del panel se declaran despues, en este
           orden: el HTML del cuerpo necesita `columnaCurva` ya construida. */
        const columnaCurva = sumidero
            ? `<section class="detalle-nivel-curva" data-curva-secado data-tajo="${escaparAtributo(tajoId)}">
                    <div class="curva-cab">
                        <span class="curva-titulo"><i class="fas fa-chart-line"></i> Curva de secado<span class="curva-subtitulo"> · ${escaparAtributo(sumidero.etiqueta || "")}</span></span>
                    </div>

                    <!-- MISMA barra que el Histórico de operación:
                         granularidad · navegación · fechas · restablecer.
                         Se reutilizan las clases .historia-toolbar / .ht-*
                         para que la curva y el histórico se lean como una
                         sola familia de componentes.
                         Mes NO tiene botón «Año» aparte: es la vista anual. -->
                    <div class="historia-toolbar curva-toolbar" data-curva-toolbar>
                        <div class="ht-grupo ht-gran" role="tablist" aria-label="Granularidad">
                            ${CURVA_GRANS.map(g => `<button type="button"${g.id === curvaPrefs.gran ? ' class="is-active"' : ""} data-curva-gran="${g.id}" role="tab" aria-selected="${g.id === curvaPrefs.gran ? "true" : "false"}" title="${escaparAtributo(g.titulo)}" tabindex="${g.id === curvaPrefs.gran ? 0 : -1}">${g.etiqueta}</button>`).join("")}
                        </div>

                        <div class="ht-grupo ht-nav">
                            <button type="button" class="ht-flecha" data-curva-nav="prev" aria-label="Periodo anterior"><i class="fas fa-chevron-left"></i></button>
                            <button type="button" class="ht-etiqueta" data-curva-ventana-etiqueta title="Volver a la ventana por defecto">…</button>
                            <button type="button" class="ht-flecha" data-curva-nav="next" aria-label="Periodo siguiente"><i class="fas fa-chevron-right"></i></button>
                        </div>

                        <div class="ht-grupo ht-rango">
                            <label class="ht-campo">Desde
                                <input type="date" data-curva-desde aria-label="Fecha inicial">
                            </label>
                            <label class="ht-campo">Hasta
                                <input type="date" data-curva-hasta aria-label="Fecha final">
                            </label>
                            <span class="ht-chip" data-curva-chip hidden>Rango personalizado</span>
                            <button type="button" class="ht-reset" data-curva-reset title="Volver a la ventana por defecto"><i class="fas fa-undo"></i> Restablecer</button>
                        </div>
                    </div>
                    <div class="curva-cuerpo" data-curva-cuerpo>
                        <div class="curva-cargando"><i class="fas fa-circle-notch fa-spin"></i> Consultando curvas de secado…</div>
                    </div>
                    <details class="curva-detalle" data-curva-detalle>
                        <summary><span class="curva-detalle-texto">Detalle de lecturas y comentarios</span><i class="fas fa-chevron-down curva-detalle-flecha" aria-hidden="true"></i></summary>
                        <div data-curva-tabla></div>
                    </details>
                </section>`
            : "";

        /* ---------- Pintado del panel ----------
           CON curva: cabecera (datos + foto compacta a la derecha) y cuerpo
           en DOS columnas, bombas | curva. La foto NO se repite en el
           cuerpo: vive en el encabezado para que la grafica se quede con
           todo el ancho restante.
           SIN curva: se conserva la distribucion anterior (bombas + foto). */
        if (sumidero) {
            detail.innerHTML = `<div class="card-institutional detalle-nivel">
                <div class="detalle-cabecera detalle-cabecera-tajo">
                    ${cabeceraDatosHtml}
                    <aside class="detalle-col-fotos detalle-col-fotos-tajo">
                        <div class="detalle-fotos" data-fotos-tajo></div>
                    </aside>
                </div>
                <div class="detalle-nivel-grid detalle-nivel-grid-curva">
                    ${bombasHtml}
                    ${columnaCurva}
                </div>
                ${notaHtml}
            </div>`;
        } else {
            detail.innerHTML = `<div class="card-institutional detalle-nivel">
                ${cabeceraDatosHtml}
                <div class="detalle-nivel-grid detalle-nivel-grid-nivel">
                    ${bombasHtml}
                    <aside class="detalle-nivel-fotos">
                        <div class="detalle-fotos" data-fotos-tajo></div>
                    </aside>
                </div>
                ${notaHtml}
            </div>`;
        }

        openDetalleSheet();
        detenerCarruseles();

        /* Curva de secado: se pide DESPUES de pintar el panel, para que las
           bombas y la foto no esperen a la red. Si el usuario cambia de tajo
           mientras carga, `montarCurvaSecado` compara el tajo del contenedor
           con el solicitado y descarta la respuesta vieja. */
        if (sumidero) {
            const seccionCurva = detail.querySelector("[data-curva-secado]");
            if (seccionCurva) montarCurvaSecado(seccionCurva, sumidero);
        }

        /* Panoramica GENERAL del tajo.

           Se leen EXCLUSIVAMENTE los archivos sueltos en la RAIZ de la
           carpeta del tajo:
             <RAIZ_FOTOS>/CRS/CRS-Bombas.JPG
             <RAIZ_FOTOS>/CRS/CRS-Laguna.JPG
             <RAIZ_FOTOS>/EMBALSE-140/Embase140-Bombas.JPG

           donde <RAIZ_FOTOS> es la carpeta de fotografías del sistema
           (CONFIG.sharePoint.activos.sistemas[bombeo].fotos).

           NO se usan las carpetas internas (L1/L2/L3, B1/B2/B3): esas fotos
           son de las BOMBAS y de los TRENES y solo deben salir en la ficha
           de cada bomba. Antes habia un respaldo que, al no encontrar
           panoramica, ponia la foto de la primera bomba; eso es justo lo
           que el cliente no quiere. Si no hay panoramica, se avisa. */
        const contFotos = detail.querySelector("[data-fotos-tajo]");
        if (contFotos) {
            if (!(window.SPApi && SPApi.puedeConsultar && SPApi.puedeConsultar() && SPApi.getFotosTajo)) {
                contFotos.innerHTML = huecoFoto("SharePoint no está disponible en este entorno.");
            } else {
            const seqTajo = nuevaSeleccionFotos();
            SPApi.getFotosTajo(tajoId)
                .then(fotos => {
                    if (fotos && fotos.length) return fotos;
                    /* Respaldo SOLO con panoramicas de banco. Se usa cuando
                       el tajo tiene niveles declarados pero todavia no tiene
                       imagen en su carpeta raiz (caso Tabaco). Nunca se usan
                       aqui las fotos de bombas ni de trenes. */
                    const claves = niveles.map(n => nivelCarpeta(n.nivel) || nivelClave(n.nivel)).filter(Boolean);
                    const probar = i => {
                        if (i >= claves.length) return Promise.resolve([]);
                        return SPApi.getFotosNivel(tajoId, claves[i]).then(f => {
                            if (f && f.length) return f;
                            return probar(i + 1);
                        });
                    };
                    return probar(0);
                })
                .then(fotos => {
                    /* Respuesta tardía: el usuario ya abrió otro tajo. */
                    if (seqTajo !== seleccionFotosSeq) return;
                    if (!document.contains(contFotos)) return;
                    if (!fotos || !fotos.length) {
                        contFotos.innerHTML = huecoFoto("Agrega una imagen en la carpeta raíz del tajo.");
                        return;
                    }
                    contFotos.innerHTML = carruselFotosHtml(fotos, {
                        clase: sumidero ? "fc-ficha" : "fc-nivel"
                    });
                    iniciarCarruseles(contFotos);
                    /* La curva ya está montada: al llegar la foto el
                       encabezado cambia de alto y el lienzo debe recuperar
                       su ancho real. */
                    reajustarCurvas();
                })
                .catch(err => {
                    /* El error SÍ se muestra: un 403 o una carpeta inexistente
                       no son "no hay fotos". Silenciarlo dejaría al usuario sin
                       saber si falta la imagen o falta el permiso. */
                    if (document.contains(contFotos)) {
                        contFotos.innerHTML = `<p class="mapa-empty">No se pudieron cargar las fotografías del tajo.<br>
                            <span class="detalle-nota">${escaparAtributo((err && err.message) || "Error de conexión.")}</span></p>`;
                    }
                });
            }
        }

        detail.querySelectorAll("[data-tajo-bomba]").forEach(btn => {
            btn.addEventListener("click", () => {
                detenerCarruseles();
                showEstacion(btn.getAttribute("data-tajo-bomba"));
            });
        });
        detail.querySelectorAll("[data-tajo-nivel]").forEach(btn => {
            btn.addEventListener("click", () => {
                detenerCarruseles();
                showNivelTajo(tajoId, btn.getAttribute("data-tajo-nivel"));
            });
        });
    }

    /* Redibuja los marcadores de tajo.
       Los de CONFIG.tajos se crean al iniciar el mapa, pero los de la lista
       BomTajos llegan despues: hay que repintarlos con sus coordenadas. */
    function renderTajosEnMapa() {
        if (!operationalMapState) return;
        const grupo = operationalMapState.tajoPoints;
        if (!grupo) return;
        grupo.clearLayers();
        (operationalMapState.tajoLabels || []).length = 0;

        /* Solo los tajos con VisibleMapa marcado. Es INDEPENDIENTE de
           VisibleFiltros: un tajo puede estar en el mapa y oculto del filtro. */
        getTajosParaMapa().forEach(tajo => {
            const center = tajoCenter(tajo);
            if (!center) return;
            const state = (operationalMapState.worstTajoState || worstStateOf)(tajo.id);
            const coordsText = `${Number(center[0]).toFixed(6)}, ${Number(center[1]).toFixed(6)}`;
            const icon = tajo.demo === true
                ? iconoTajoDemo()
                : L.divIcon({
                    className: "leaflet-tajo-icon",
                    html: `<span class="tajo-dot" style="--tajo-color:${state.color}"></span><b style="--tajo-color:${state.color}">${tajo.nombre}</b>`,
                    iconSize: [32, 32],
                    iconAnchor: [16, 16]
                });
            const marker = L.marker(center, { icon, title: tajo.nombre })
                /* Al pulsar el tajo: PRIMERO el mapa vuela al tajo (escala
                   ~100 m, definida en CONFIG.mapa.zoomEscalaMetros) y DESPUES
                   se abre el PANEL GENERAL del tajo (dos columnas).
                   El clic vale tanto sobre el PUNTO como sobre el NOMBRE. */
                .on("click", () => {
                    ocultarHoverCard();
                    /* El clic vuela con la MISMA escala de trabajo que los
                       filtros (100 m). */
                    flyToTajo(tajo);
                    /* El tajo con Tipo = booster tiene su propia ficha, que
                       reutiliza la de bomba y añade los indicadores. */
                    if (tajo.demo === true) showBoosterDemo(tajo.id);
                    else showTajoPanel(tajo.id);
                })
                .on("mouseover", () => setTajoHighlight(tajo.id, true))
                .on("mouseout", () => setTajoHighlight(tajo.id, false));
            /* Hover: globo con el nombre y la primera foto del tajo. */
            engancharHoverPreview(marker, {
                clave: "tajo:" + claveTajo(tajo.id),
                titulo: tajo.nombre,
                subtitulo: (tajo.zona || tajo.tipo || ""),
                fotos: () => hoverFotoTajo(tajo.id)
            });
            marker.tajoId = tajo.id;
            marker.tajoNombre = tajo.nombre;
            marker.tajoEstado = state;
            /* Igual que en el render inicial: se registra siempre, se pinta
               solo si el zoom cumple el umbral del tajo. */
            marker.tajoDemo = tajo.demo === true;
            marker.tajoZoomMinimo = zoomMinimoTajo(tajo);
            if (tajoVisibleEnZoom(tajo, operationalMapState.map ? operationalMapState.map.getZoom() : 0)) {
                marker.addTo(grupo);
            }
            operationalMapState.tajoLabels.push(marker);
        });

        refreshTajoStates();
        renderMapTree();
        renderMapKpis();
    }

    /* Carga la geometria base de las tuberias desde el archivo GeoJSON.
       Ahora se usa el KML/KMZ del usuario (data/KmlRutas.geojson), que trae
       el trazado real de los 6 tramos de la red principal:
         LaPuente-Embalse140 | Tabaco-Emabalse140 | Emablse140-CRS
         CRS-Retencion | EWP-Retencion | Retencion-Tajo100
       El KMZ viejo (Tuberia.geojson) ya no se usa como fuente de trazado.
       Si el archivo no existe, el mapa sigue con las lineas operativas. */
    function loadGeometriaBase() {
        const ruta = (CONFIG.geometria && CONFIG.geometria.rutasKml) ||
                     (CONFIG.geometria && CONFIG.geometria.tubo);
        if (!ruta || !window.SPApi || !operationalMapState) return;
        if (SPApi.puedeConsultar && !SPApi.puedeConsultar()) return;
        SPApi.getGeoJson(ruta)
            .then(data => {
                const lineas = normalizarGeoJsonLineas(data);
                if (!lineas.length) return;
                operationalMapState.lineasBase = lineas;
                // Las lineas de la lista pueden ser el mismo trazado: se
                // marcan para dibujarlas punteadas y evitar duplicados.
                marcarLineasBase();
                renderLineasOnMap();
                renderLineasBase();
                renderMapLayerControls();
                updateSourceControls();
            })
            .catch(error => {
                console.warn("[Geometria] " + error.message);
            });
    }
    function renderLineasOnMap() {
        if (!operationalMapState) return;
        /* El estado de CADA línea se deriva de sus bombas ANTES de pintar
           nada: el color del trazado, el marcador del tajo y los KPIs tienen
           que salir del mismo cálculo (regla única, ver
           `aplicarEstadoDesdeBomba`). Sin esto, el marcador del tajo se
           calculaba con el estado crudo de BomLineas. */
        (operationalMapState.lines || []).forEach(aplicarEstadoDesdeBomba);
        refreshTajoStates();
        Object.keys(operationalMapState.lineLayerById).forEach(removeLineLayers);
        /* Se dibujan TODAS las pistas de los corredores (el filtro de tajo no
           las apaga) y del resto solo las que pasen el filtro. */
        const filtered = getLineasParaDibujar();
        if (operationalMapState.map.getZoom() < CONFIG.mapa.lod.lineas) {
            renderMapTree();
            renderMapKpis();
            updateOperationalLOD();
            return;
        }
        filtered.forEach(line => {
            if (!line.geometria || line.geometria.type !== "LineString") return;
            /* REGLA DE LA RED PRINCIPAL: solo los tajos de la red de bombeo
               llevan linea operativa con flujo animado. En el resto del
               plano NO se dibuja linea: queda solo el trazado punteado,
               como referencia geografica. */
            if (!tajoTieneFlujo(line.tajo)) return;
            /* Tampoco se pinta nada de los tajos ocultos. */
            if (tajoOculto(line.tajo)) return;

            /* Geometria a dibujar. Dos modos segun el corredor:
                 - "pistas": se DERIVA del trazo guia del KML (tuberias
                   paralelas sobre el mismo corredor).
                 - "tramos": se usa la geometria PROPIA de BomLineas (cada
                   bomba cubre su tramo; si una cae, las demas siguen). */
            const pista = geometriaDePista(line.id);
            if (!pista) return;

            /* El estado del trazado SIEMPRE se deriva de las bombas (regla
               única): verde solo si el 100 % de sus bombas están operativas.
               Así el dibujo nunca arranca con el estado crudo de BomLineas. */
            aplicarEstadoDesdeBomba(line);

            const latLngs = pista.coords.map(pair => [pair[1], pair[0]]);
            operationalMapState.lineLayerById[line.id] = createLineLayers(line, latLngs, {
                esPistaDeBomba: true,
                sentido: pista.sentido,
                origen: pista.origen
            });
        });
        renderMapTree();
        renderMapKpis();
        if (operationalMapState.syncRail) operationalMapState.syncRail();
        updateOperationalLOD();
    }

    function removeLineLayers(lineId) {
        const entry = operationalMapState.lineLayerById[lineId];
        if (!entry) return;
        [entry.halo, entry.core, entry.flow].forEach(layer => {
            if (layer) operationalMapState.layers.lineas.removeLayer(layer);
        });
        delete operationalMapState.lineLayerById[lineId];
    }

    /* ---------- Linea operativa al LADO del trazado del plano ----------
       El trazado del KMZ (punteado crema) y la linea operativa (solida, con
       color de estado y flujo animado) son la MISMA tuberia. Si se dibujan
       superpuestos, el punteado queda tapado y no se ve. Por eso la linea
       operativa se desplaza lateralmente del trazado, dejando el punteado
       limpio a un lado.

       La separacion se define en PIXELES DE PANTALLA (no en metros): asi
       se ve igual en todos los niveles de zoom. A zoom 13 un desplazamiento
       de 14 m seria < 1 px (invisible); 7 px siempre se notan. */
    function desplazarLineaLateral(coords, metros) {
        if (!coords || coords.length < 2 || !metros) return coords;
        const mPorGradoLat = 111000;
        const deltaLat = metros / mPorGradoLat;
        const salida = [];
        for (let i = 0; i < coords.length; i++) {
            const anterior = coords[Math.max(0, i - 1)];
            const siguiente = coords[Math.min(coords.length - 1, i + 1)];
            // Direccion del tramo (vector tangente) en grados.
            const dx = siguiente[0] - anterior[0];
            const dy = siguiente[1] - anterior[1];
            // Normal perpendicular: (-dy, dx). Se normaliza.
            const largo = Math.sqrt(dx * dx + dy * dy) || 1;
            const nx = -dy / largo;
            const ny = dx / largo;
            // El desplazamiento en longitud se corrige por el coseno de la latitud
            // para que la separacion sea igual de metros en ambas direcciones.
            const cosLat = Math.max(0.2, Math.cos(coords[i][1] * Math.PI / 180));
            const dLng = (nx * deltaLat) / cosLat;
            const dLat = ny * deltaLat;
            salida.push([coords[i][0] + dLng, coords[i][1] + dLat]);
        }
        return salida;
    }

    /* Separacion lateral en metros segun el zoom actual, para que el trazo
       operativo quede siempre a la misma distancia (en pantalla) del
       trazado del plano. */
    function offsetLateralEnMetros() {
        const cfg = CONFIG.geometria || {};
        const px = cfg.offsetOperativoPx != null ? cfg.offsetOperativoPx : 7;
        if (!px) return 0;
        const map = operationalMapState && operationalMapState.map;
        if (!map) return 0;
        const lat = map.getCenter().lat;
        // Metros por pixel en el ecuador, ajustado por la latitud.
        const mPorPx = 156543.03392 * Math.cos(lat * Math.PI / 180) / Math.pow(2, map.getZoom());
        return px * mPorPx;
    }

    /* Desplaza una polilinea perpendicularmente para separarla de sus
       vecinas paralelas.

       DEGRADADO EN LOS EXTREMOS (campo `extremosFijos`):
       cuando varias pistas comparten el mismo nodo en un extremo (las 3 de
       Tabaco +60 N terminan exactamente en el mismo punto del Embalse 140),
       desplazar TODO el trazado aleja el extremo del nodo real y la tuberia
       "flota" fuera de su conexion. Con el degradado, el desplazamiento es
       completo en el centro del recorrido y se reduce en los extremos, de
       modo que las pistas se abren en el medio y se acercan al nodo.

       PESO MINIMO EN LOS EXTREMOS (`pesoMinimo`):
       si el peso llega a 0 las pistas se APILAN en el nodo y a zoom alto se
       ve una sola linea gruesa: no se distingue de donde sale cada una. Con
       un minimo (0.45 por defecto) cada pista conserva algo menos de la
       mitad de su separacion tambien en el extremo, asi se ve el abanico
       completo sin que la tuberia se despegue del nodo real. */
    function desplazarPolilinea(coords, metros, opciones) {
        if (!coords || coords.length < 2 || !metros) return coords;
        const opts = opciones || {};
        const fijarInicio = opts.fijarInicio !== false;
        const fijarFin = opts.fijarFin !== false;
        const pesoMinimo = opts.pesoMinimo != null ? Math.max(0, Math.min(1, opts.pesoMinimo)) : 0;
        const mPorGradoLat = 111000;
        const salida = [];
        const n = coords.length;
        for (let i = 0; i < n; i++) {
            const prev = coords[Math.max(0, i - 1)];
            const next = coords[Math.min(n - 1, i + 1)];
            const dx = next[0] - prev[0];
            const dy = next[1] - prev[1];
            const largo = Math.sqrt(dx * dx + dy * dy) || 1;
            // Normal perpendicular al segmento, normalizada.
            const nx = -dy / largo;
            const ny = dx / largo;

            /* Peso del desplazamiento segun la posicion en el recorrido.
               Curva suave: `pesoMinimo` en los extremos fijos, 1 en el
               centro. La rampa ocupa el primer y ultimo 8 % del trazado:
               el abanico se abre enseguida y no se nota el quiebre. */
            let peso = 1;
            if (fijarInicio || fijarFin) {
                const t = n > 1 ? i / (n - 1) : 0.5;
                const rampa = 0.08;
                let wIni = 1, wFin = 1;
                if (fijarInicio && t < rampa) wIni = pesoMinimo + (1 - pesoMinimo) * (t / rampa);
                if (fijarFin && t > 1 - rampa) wFin = pesoMinimo + (1 - pesoMinimo) * ((1 - t) / rampa);
                peso = Math.max(pesoMinimo, Math.min(wIni, wFin));
                // Suavizado (smoothstep) para que la union no tenga arista.
                peso = peso * peso * (3 - 2 * peso);
                peso = Math.max(pesoMinimo, peso);
            }

            const metrosEf = metros * peso;
            const cosLat = Math.max(0.2, Math.cos(coords[i][1] * Math.PI / 180));
            const dLat = (metrosEf / mPorGradoLat) * ny;
            const dLng = ((metrosEf / mPorGradoLat) * nx) / cosLat;
            salida.push([coords[i][0] + dLng, coords[i][1] + dLat]);
        }
        return salida;
    }

    /* Devuelve el multiplicador de offset de cada pista del corredor:
       con 3 pistas -> [-1, 0, +1]; con 2 pistas -> [-0.5, +0.5]. */
    function multiplicadoresOffset(n) {
        if (n <= 1) return [0];
        if (n === 2) return [-0.5, 0.5];
        const out = [];
        const centro = (n - 1) / 2;
        for (let i = 0; i < n; i++) out.push(i - centro);
        return out;
    }

    /* Punto de una polilinea a una fraccion de su recorrido (0 a 1).
       Trabajar por FRACCION y no por indice es imprescindible: las lineas
       de un mismo corredor pueden tener distinto numero de vertices y muy
       distinta longitud (Tabaco -180 N tiene 8 vertices/531 m y +60 N tiene
       38 vertices/4.027 m). Comparar vertice 0 con vertice 0 esta bien,
       pero comparar el indice 20 de una con el 20 de la otra compara puntos
       que estan en lugares muy distintos del recorrido. */
    function puntoEnFraccion(coords, t) {
        if (!coords || !coords.length) return null;
        if (coords.length === 1) return coords[0];
        // Longitudes acumuladas en grados (suficiente para interpolar).
        const acumulado = [0];
        for (let i = 1; i < coords.length; i++) {
            const dx = coords[i][0] - coords[i - 1][0];
            const dy = coords[i][1] - coords[i - 1][1];
            acumulado.push(acumulado[i - 1] + Math.hypot(dx, dy));
        }
        const total = acumulado[acumulado.length - 1];
        if (!total) return coords[0];
        const objetivo = Math.max(0, Math.min(1, t)) * total;
        for (let i = 1; i < coords.length; i++) {
            if (acumulado[i] < objetivo) continue;
            const tramo = acumulado[i] - acumulado[i - 1] || 1;
            const f = (objetivo - acumulado[i - 1]) / tramo;
            return [
                coords[i - 1][0] + (coords[i][0] - coords[i - 1][0]) * f,
                coords[i - 1][1] + (coords[i][1] - coords[i - 1][1]) * f
            ];
        }
        return coords[coords.length - 1];
    }

    /* ¿Dos polilineas estan TAN CERCA que el ojo no las distingue?
       No basta con comparar la firma exacta: dos tuberias pueden estar a
       3 m una de otra (caso real del nivel +60 N de Tabaco) y seguir siendo
       geometricamente distintas, pero en pantalla se ve UNA sola linea
       gruesa porque el halo blanco de cada una tapa el color de la vecina.

       Se muestrean AMBAS lineas en las mismas fracciones de su recorrido
       (10 %, 25 %, 40 %...) y se mide la distancia entre puntos
       correspondientes. Se usa la MEDIANA:
         - el MINIMO siempre daria 0 en los extremos (todas las pistas del
           corredor terminan en el mismo nodo del Embalse 140) y separaria
           lineas que en realidad discurren lejos una de otra;
         - la MEDIA se dispara con un solo punto mal alineado. */
    function lineasDemasiadoCercanas(coordsA, coordsB, umbralM) {
        if (!coordsA || !coordsB || coordsA.length < 2 || coordsB.length < 2) return false;
        const umbral = umbralM != null ? umbralM : 15;
        const mPorGradoLat = 111000;
        const fracciones = [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9];
        const distancias = [];
        fracciones.forEach(t => {
            const a = puntoEnFraccion(coordsA, t);
            const b = puntoEnFraccion(coordsB, t);
            if (!a || !b) return;
            const cosLat = Math.cos(a[1] * Math.PI / 180);
            distancias.push(Math.hypot((a[0] - b[0]) * mPorGradoLat * cosLat, (a[1] - b[1]) * mPorGradoLat));
        });
        if (!distancias.length) return false;
        distancias.sort((x, y) => x - y);
        const mediana = distancias[Math.floor(distancias.length / 2)];
        return mediana < umbral;
    }

    /* Busca el trazo guia de una pista en los corredores configurados y
       devuelve su geometria ya desplazada, o null si la pista no pertenece
       a ningun corredor.

       DOS MODOS (campo `modo` del corredor):
         - "pistas" (por defecto): la linea NO tiene geometria propia util;
           se DERIVA del trazo guia del KML desplazandola lateralmente. Las
           pistas del corredor quedan paralelas y aledanas al punteado.
         - "tramos": la linea SI tiene su propia geometria en BomLineas y se
           dibuja TAL CUAL, sin derivar nada. Se usa cuando cada bomba tiene
           su tramo y una puede caer sin afectar a las demas: el dano de una
           estacion afecta solo al tramo hacia donde bombea, no a la red.
           Aqui no hay desplazamiento: la geometria de la lista es la buena. */
    function geometriaDePista(lineId) {
        const corredores = (CONFIG.geometria && CONFIG.geometria.corredores) || [];
        const base = operationalMapState && operationalMapState.lineasBase;
        const lines = (operationalMapState && operationalMapState.lines) || [];
        const sep = separacionPistasEnMetros();
        /* Peso del desplazamiento en los EXTREMOS del trazado.
           Con 0 las pistas se apilan en el nodo y a zoom alto parecen una
           sola tuberia gruesa: no se distingue de donde sale cada ramal.
           Con ~0.45 cada pista conserva casi la mitad de su separacion en
           el extremo, se ve el abanico completo y la tuberia sigue pegada
           al nodo real (no "flota" fuera de la conexion). */
        const pesoExtremos = (CONFIG.geometria && CONFIG.geometria.pistasPesoExtremos != null)
            ? CONFIG.geometria.pistasPesoExtremos
            : 0.45;
        for (let c = 0; c < corredores.length; c++) {
            const corr = corredores[c];
            const idx = corr.lineas.indexOf(lineId);
            if (idx === -1) continue;

            /* --- MODO CARRILES (EWP) ---------------------------------------
               Las seis líneas de EWP comparten el MISMO trazado base: se
               comprobó que L1, L2 y L3 tienen sus vértices 1..N idénticos al
               milímetro. Desplazar cada copia por separado con una normal
               perpendicular produce dos problemas:

                 · en una curva, una normal fija no mantiene la distancia
                   entre curvas paralelas: el carril interior se abre y los
                   carriles se cruzan;
                 · el lado del desplazamiento se invierte donde la tangente
                   cambia de sentido, así que el orden lateral NO es estable.

               Aquí los carriles se construyen como un CONJUNTO: se calcula
               una sola vez la normal suavizada del trazado base y cada línea
               toma su `carril` declarado (en píxeles, con signo). El orden es
               el de `CONFIG.geometria.corredores`: nunca se reordena por id,
               estado ni posición del arreglo.

               El primer vértice se FIJA a su bomba: el tramo nace exactamente
               en el marcador y el desplazamiento entra con una rampa corta,
               para que no aparezca el abanico de segmentos cruzados junto a
               B1-EWP. */
            if (corr.modo === "carriles") {
                const propia = lines.find(l => l.id === lineId);
                if (!propia || !propia.geometria
                    || propia.geometria.type !== "LineString"
                    || !propia.geometria.coordinates
                    || propia.geometria.coordinates.length < 2) return null;
                const carril = corr.carril != null ? corr.carril : 0;
                /* `soloOrigenEnBomba`: el trazado base de L1/L2/L3 comparte su
                   vértice 1 con el punto general B1-EWP. Si se dejara fijo el
                   desplazamiento en la entrada, las tres líneas pasarían por
                   ESE punto y aparecería el abanico de segmentos cruzados
                   junto a B1 que se veía en pantalla.

                   En su lugar el carril se aplica COMPLETO desde el primer
                   vértice del corredor y solo el vértice 0 se sustituye por la
                   bomba de origen. Así el segmento bomba → carril es la salida
                   individual de cada línea y no hay ningún nodo compartido.

                   `fijarFin` se mantiene para la unión confirmada L5/L6 en la
                   bomba 231: esos dos ramales SÍ deben llegar al mismo punto. */
                const base = corr.union != null
                    ? carrilAPolilinea(propia.geometria.coordinates, carril * sep, {
                        fijarInicio: false, fijarFin: true, rampa: 0.06
                    })
                    : carrilAPolilinea(propia.geometria.coordinates, carril * sep, {
                        fijarInicio: false, fijarFin: false
                    });
                /* La bomba de origen manda: el trazo nace exactamente en ella.
                   El vértice 1 del trazado base es un punto COMPARTIDO por
                   L1/L2/L3 (B1-EWP). Al sustituir solo el vértice 0, el primer
                   segmento es una diagonal bomba → B1, y las seis diagonales se
                   cruzan en el fondo.

                   Se sustituyen los DOS primeros vértices: el 0 por la bomba y
                   el 1 por un punto propio sobre el carril, de modo que cada
                   línea salga de su bomba directamente a SU carril sin pasar
                   por ningún nodo compartido. */
                const dibujo = base.slice();
                dibujo[0] = [propia.geometria.coordinates[0][0], propia.geometria.coordinates[0][1]];
                if (dibujo.length > 2 && corr.union == null) {
                    /* Vértice 1 propio: se toma el punto del carril a la
                       distancia del vértice 1 del base, avanzando por la propia
                       línea. Al no ser el vértice base, dos ramales nunca
                       comparten ese nodo y las diagonales de salida no se
                       cruzan. */
                    const p0 = propia.geometria.coordinates[0];
                    const p1 = propia.geometria.coordinates[1];
                    const dLat = (p1[1] - p0[1]) * 111000;
                    const dLng = (p1[0] - p0[0]) * 111000 * Math.cos(p0[1] * Math.PI / 180);
                    const dist = Math.sqrt(dLat * dLat + dLng * dLng) || 1;
                    const propio = pointAtDistanceM(base, dist);
                    if (propio) dibujo[1] = [propio.lng, propio.lat];
                }
                return {
                    coords: dibujo,
                    sentido: corr.sentido || "inicio-fin",
                    origen: corr.origen || "inicio",
                    ruta: corr.ruta,
                    propia: true,
                    carril: carril
                };
            }

            /* --- MODO TRAMOS: geometria propia, sin derivar --- */
            if (corr.modo === "tramos") {
                const propia = lines.find(l => l.id === lineId);
                if (!propia || !propia.geometria
                    || propia.geometria.type !== "LineString"
                    || !propia.geometria.coordinates
                    || propia.geometria.coordinates.length < 2) return null;
                let coords = propia.geometria.coordinates;

                /* --- CONECTAR LOS EXTREMOS CON SU BOMBA --------------------
                   El KML V5 trae cada tramo dibujado por separado y el extremo
                   del trazo queda a 15–30 m del centro del marcador de su
                   bomba (el simbolo del KML no esta exactamente en el vertice
                   de la linea). El usuario pidio ajustar UNICAMENTE ese extremo
                   para que la linea toque su bomba, conservando el resto del
                   recorrido y SIN mover la bomba.

                   El nombre del tramo ya dice a que bomba pertenece cada
                   extremo: `<origen>-<destino>`. Si el token es numerico, el
                   codigo del equipo es 5000 + ese numero. */
                coords = conectarExtremosABomba(coords, lineId);

                /* AGRUPAR POR PROXIMIDAD, no por firma exacta.
                   Dos tuberias pueden estar a 0-3 m (caso real de Tabaco:
                   LIN-1-B1/B2 a 0 m, LIN-1-B3/B2/B3 a 3 m) y seguir siendo
                   geometrias DISTINTAS en la base, pero en pantalla se ven
                   como UNA sola linea gruesa porque el halo de cada una tapa
                   el color de la vecina.

                   Se buscan todas las lineas del corredor cuyo trazado este
                   a menos de `pistasUmbralCercaniaM` del de esta, y se
                   reparten en abanico. Las que discurren lejos se dibujan
                   en su sitio exacto, sin tocar. */
                const umbral = (CONFIG.geometria && CONFIG.geometria.pistasUmbralCercaniaM) || 15;
                const vecinas = corr.lineas.filter(id => {
                    if (id === lineId) return true;
                    const otra = lines.find(l => l.id === id);
                    return otra && otra.geometria && otra.geometria.coordinates
                        && lineasDemasiadoCercanas(coords, otra.geometria.coordinates, umbral);
                });

                let dibujo = coords;
                /* --- SEPARACION VISUAL DECLARADA POR CORREDOR ---
                   `offsetLateral` (px, con signo) desplaza TODO el recorrido,
                   incluidas curvas y cambios de direccion, para que las lineas
                   de un mismo eje se vean aledanas y paralelas. Es lo que
                   resuelve el caso de EWP, donde cada corredor declara UNA
                   sola linea y el abanico de abajo (`vecinas.length > 1`)
                   nunca se activa: sin esto las seis se montaban sobre el
                   mismo trazo.

                   Se aplica ANTES del abanico; si luego el abanico actua, su
                   separacion se suma. Extremos NO fijados: el trazado debe
                   seguir naciendo en su bomba, no flotando al lado. */
                if (corr.offsetLateral) {
                    /* El PRIMER vertice del trazado es la bomba de origen: se
                       fija para que el conector no deje hueco entre el
                       marcador y la linea. El resto del recorrido toma el
                       desplazamiento completo, de modo que las lineas quedan
                       separadas hasta su destino. */
                    dibujo = desplazarPolilinea(dibujo, corr.offsetLateral * sep, {
                        fijarInicio: true,
                        fijarFin: false,
                        pesoMinimo: 0
                    });
                }
                if (vecinas.length > 1) {
                    /* Se ordena por id para que el abanico sea ESTABLE: sin
                       esto, el orden dependia de como vinieran las filas y
                       las pistas saltaban de lado al repintar. */
                    const ordenadas = vecinas.slice().sort((x, y) => String(x).localeCompare(String(y), "es", { numeric: true }));
                    const pos = ordenadas.indexOf(lineId);
                    const mult = multiplicadoresOffset(ordenadas.length);
                    /* SENTIDO DEL ABANICO (v13.4).
                       El signo del multiplicador decide de que lado del eje
                       cae cada pista. Con +1 la pista se iba al lado contrario
                       del abanico y L3 terminaba ARRIBA de L1, al reves de
                       como se lee la operacion (L1 en el nivel -180, mas al
                       norte). Se invierte SOLO en este modo: en "pistas" el
                       signo mantiene su comportamiento anterior.

                       Asi el orden visual del paquete es L1 · L2 · L3, que es
                       el mismo orden en que se cuentan las lineas. */
                    const signo = -1;
                    /* Extremos FIJOS: las pistas de un tramo comparten nodo
                       en la estacion y en el destino (Embalse 140). Si se
                       desplazara todo el trazado, el extremo se saldria del
                       nodo real y la tuberia quedaria "flotando" fuera de su
                       conexion. Con extremosFijos las pistas se abren en el
                       recorrido y vuelven a su punto exacto en los nodos. */
                    dibujo = desplazarPolilinea(coords, signo * (mult[pos] || 0) * sep, {
                        fijarInicio: true,
                        fijarFin: true,
                        pesoMinimo: pesoExtremos
                    });
                }
                return {
                    coords: dibujo,
                    sentido: corr.sentido || "inicio-fin",
                    origen: corr.origen || "inicio",
                    ruta: corr.ruta,
                    propia: true
                };
            }

            /* --- MODO PISTAS: derivar del trazo guia --- */
            if (!base || !base.length) return null;
            const guia = base.find(b => b.ruta === corr.ruta || b.title === corr.ruta);
            if (!guia || !guia.geometria) return null;
            const mult = multiplicadoresOffset(corr.lineas.length);
            const coords = guia.geometria.coordinates;
            /* El paquete de pistas se separa del trazado punteado del plano
               (offsetOperativoPx) y, dentro del paquete, cada pista se separa
               de la siguiente (pistasParalelasPx).
               Extremos fijos: las pistas deben nacer y morir en el mismo nodo
               que el trazo guia; si no, en los tajos con estaciones en los
               extremos la tuberia se saldria del punto real. */
            const corrimiento = offsetLateralEnMetros();
            return {
                coords: desplazarPolilinea(coords, (mult[idx] || 0) * sep + corrimiento, {
                    fijarInicio: true,
                    fijarFin: true,
                    pesoMinimo: pesoExtremos
                }),
                sentido: corr.sentido || "inicio-fin",
                origen: corr.origen || "inicio",
                ruta: corr.ruta
            };
        }
        return null;
    }

    /* ---------- ASIGNACIÓN DE CARRIL POR LÍNEA ----------
       Una sola fuente de verdad para el carril de cada línea de EWP: la misma
       que usa el dibujo y la que usa la colocación de sus bombas. Si se
       calculara por separado, el marcador y su trazo podrían no coincidir.

       El carril se declara en `CONFIG.geometria.corredores` (`carril`, en
       píxeles con signo) y se convierte a metros con el zoom actual, igual que
       el resto de separaciones del mapa.

       El orden es SIEMPRE el declarado (L1 el más al norte … L6 el más al
       sur). No se reordena por id, estado ni posición en el arreglo. */
    function carrilDeLinea(lineId) {
        const corredores = (CONFIG.geometria && CONFIG.geometria.corredores) || [];
        for (let i = 0; i < corredores.length; i++) {
            const corr = corredores[i];
            if (corr.modo !== "carriles") continue;
            if ((corr.lineas || []).indexOf(lineId) === -1) continue;
            const px = corr.carril != null ? corr.carril : 0;
            if (!px) return 0;
            const sep = separacionPistasEnMetros();
            /* El primer carril (L1) es el más negativo: queda al norte. */
            return px * sep;
        }
        return 0;
    }

    /* ---------- CONECTAR EL EXTREMO DE UN TRAMO CON SU BOMBA ----------
       El KmlRutasV5.kml trae cada tramo dibujado por separado y el vértice de
       su extremo queda a 15-30 m del centro del marcador de la bomba: el
       símbolo del KML no cae exactamente sobre el vértice de la línea. El
       resultado es un hueco visible entre la tubería y el equipo.

       Aquí se ajusta ÚNICAMENTE ese vértice extremo para que coincida con la
       coordenada de la bomba. No se mueve la bomba, no se toca el resto del
       recorrido y no se conecta con ninguna línea cercana.

       El nombre del tramo ya declara a qué bomba pertenece cada extremo:
       `<origen>-<destino>`. Si el token es numérico, el código del equipo es
       `5000` + ese número (270 -> 5000270). Los destinos que no son bomba
       (CRS, RETENCION) no se tocan. */
    function conectarExtremosABomba(coords, lineId) {
        if (!coords || coords.length < 2) return coords;
        const partes = String(lineId || "").split("-");
        if (partes.length < 2) return coords;
        const estaciones = (operationalMapState && operationalMapState.stations) || [];
        const buscar = token => {
            if (!/^\d+$/.test(token)) return null;
            const codigo = "5000" + token;
            const eq = estaciones.find(s => String(s.id).trim() === codigo);
            if (!eq) return null;
            const lat = Number.isFinite(eq.lat) ? eq.lat : null;
            const lng = Number.isFinite(eq.lng) ? eq.lng : null;
            if (lat == null || lng == null) return null;
            return [lng, lat];
        };
        const origen = buscar(partes[0]);
        const destino = buscar(partes[partes.length - 1]);
        if (!origen && !destino) return coords;
        const salida = coords.map(c => [c[0], c[1]]);
        /* Solo se sustituye el vértice EXTREMO: el resto del trazado del KML
           se conserva tal cual. */
        if (origen) salida[0] = origen;
        if (destino) salida[salida.length - 1] = destino;
        return salida;
    }

    /* ---------- CARRIL DE UNA LÍNEA SOBRE UN TRAZADO BASE ----------
       Desplaza una polilínea lateralmente USANDO UNA NORMAL SUAVIZADA, de modo
       que un carril desplazado siga siendo paralelo al base también en las
       curvas.

       POR QUÉ NO BASTA CON LA NORMAL DE CADA VÉRTICE:
       Calculada vértice a vértice, la normal salta en los quiebres y el carril
       se abre por dentro de la curva; dos carriles con signo opuesto terminan
       cruzándose. Aquí la normal de cada vértice se promedia con sus vecinas
       (ventana de 3, ponderada) y se renormaliza, así el campo de normales es
       continuo y los carriles nunca se invierten.

       El PRIMER vértice se deja en su sitio: es la bomba de origen y el trazo
       debe nacer exactamente en el marcador. El desplazamiento entra con una
       rampa corta (`rampa`) para que no quede un quiebre visible. */
    function carrilAPolilinea(coords, metros, opciones) {
        if (!coords || coords.length < 2 || !metros) return coords.slice();
        const opts = opciones || {};
        const fijarInicio = opts.fijarInicio !== false;
        const fijarFin = opts.fijarFin === true;
        const rampa = opts.rampa != null ? opts.rampa : 0.06;
        const n = coords.length;

        /* 1) Normal por vértice, desde la dirección local del trazado. */
        const normales = [];
        for (let i = 0; i < n; i++) {
            const prev = coords[Math.max(0, i - 1)];
            const next = coords[Math.min(n - 1, i + 1)];
            const dx = next[0] - prev[0];
            const dy = next[1] - prev[1];
            const largo = Math.sqrt(dx * dx + dy * dy) || 1;
            normales.push([-dy / largo, dx / largo]);
        }

        /* 2) Suavizado simétrico (ventana 3) + renormalización. Sin esto la
           normal cambia de dirección de golpe en los quiebres del trazado y
           el carril hace un pico. */
        const suaves = [];
        for (let i = 0; i < n; i++) {
            let sx = 0, sy = 0, pesoTotal = 0;
            for (let k = -1; k <= 1; k++) {
                const j = i + k;
                if (j < 0 || j >= n) continue;
                const peso = k === 0 ? 2 : 1;
                sx += normales[j][0] * peso;
                sy += normales[j][1] * peso;
                pesoTotal += peso;
            }
            const largo = Math.sqrt(sx * sx + sy * sy) || 1;
            suaves.push([sx / largo, sy / largo]);
        }

        /* 3) Aplicar el desplazamiento con rampa de entrada y de salida. */
        const mPorGradoLat = 111000;
        const salida = [];
        for (let i = 0; i < n; i++) {
            let peso = 1;
            if (rampa > 0) {
                const t = i / Math.max(1, n - 1);
                let wIni = 1, wFin = 1;
                if (fijarInicio && t < rampa) {
                    wIni = t / rampa;
                    wIni = wIni * wIni * (3 - 2 * wIni);
                }
                /* La rampa de salida solo se aplica cuando el extremo final es
                   un punto COMPARTIDO (la unión de L5 y L6 en la 231): ahí los
                   dos ramales deben llegar al mismo marcador. */
                if (fijarFin && t > 1 - rampa) {
                    wFin = (1 - t) / rampa;
                    wFin = wFin * wFin * (3 - 2 * wFin);
                }
                peso = Math.min(wIni, wFin);
            }
            const metrosEf = metros * peso;
            const cosLat = Math.max(0.2, Math.cos(coords[i][1] * Math.PI / 180));
            const dLat = (metrosEf / mPorGradoLat) * suaves[i][1];
            const dLng = ((metrosEf / mPorGradoLat) * suaves[i][0]) / cosLat;
            salida.push([coords[i][0] + dLng, coords[i][1] + dLat]);
        }
        /* Los extremos son datos, no dibujo: se restituyen exactos. */
        if (fijarInicio) salida[0] = [coords[0][0], coords[0][1]];
        if (fijarFin) salida[n - 1] = [coords[n - 1][0], coords[n - 1][1]];
        return salida;
    }

    /* Separacion lateral entre pistas paralelas, expresada en METROS pero
       calculada a partir de PIXELES de pantalla, y escalada segun el zoom.

       POR QUE ESCALA CON EL ZOOM:
       El grosor de cada tuberia NO es constante: mapScaleFactor() lo agranda
       al acercarse (x0.6 a zoom 13, x1.4 desde zoom 17). El halo blanco mide
       ademas +2 px. Con una separacion FIJA de 5 px, a zoom 17 el halo (5.6 px
       de ancho) era MAS GRANDE que la separacion entre centros, asi que el
       halo de una pista tapaba la siguiente y las 5 lineas de Comuneros se
       veian como una sola tuberia gruesa.

       REGLA: la separacion crece con el zoom (2^((z-zref)*k)) y NUNCA queda
       por debajo del ancho del halo + un margen. Asi:
         - zoom 13 (vista general): paquete compacto, no se dispara del corredor.
         - zoom 17-18 (200 m y menos): las pistas se ABREN y se distinguen. */
    function separacionPistasEnMetros() {
        const cfg = CONFIG.geometria || {};
        const basePx = cfg.pistasParalelasPx != null ? cfg.pistasParalelasPx : 5;
        const map = operationalMapState && operationalMapState.map;
        if (!map) return cfg.separacionPistasM || 14;

        const zoom = map.getZoom();
        const zRef = cfg.pistasZoomRef != null ? cfg.pistasZoomRef : 13;
        const k = cfg.pistasFactorK != null ? cfg.pistasFactorK : 0.45;
        const fMin = cfg.pistasFactorMin != null ? cfg.pistasFactorMin : 1.0;
        const fMax = cfg.pistasFactorMax != null ? cfg.pistasFactorMax : 5.0;
        const factorZoom = Math.max(fMin, Math.min(fMax, Math.pow(2, (zoom - zRef) * k)));

        /* PISO DE SEGURIDAD: ancho del halo de la tuberia MAS GRUESA posible
           con el zoom actual, mas un margen. Si la separacion bajara de ahi,
           el halo de una pista taparia el trazo de color de la vecina y las
           lineas volverian a verse como una sola tuberia gruesa.
           Se usa el diametro maximo (24" -> peso 4.5) para que el piso sirva
           para cualquier linea de la red, no solo para las delgadas. */
        const escalaLinea = mapScaleFactor(zoom);
        const anchoMaxColor = scaleWeight(diameterWeight(24), escalaLinea);
        const anchoMaxHalo = anchoMaxColor + 2;
        const margenPx = cfg.pistasMargenPx != null ? cfg.pistasMargenPx : 3;
        const px = Math.max(basePx * factorZoom, anchoMaxHalo + margenPx);

        const lat = map.getCenter().lat;
        const mPorPx = 156543.03392 * Math.cos(lat * Math.PI / 180) / Math.pow(2, zoom);
        return Math.max(1, px * mPorPx);
    }

    /* ¿Este tajo pertenece a la red principal de bombeo (la unica con
       linea de flujo animada)? Si NO, la linea no se dibuja: solo queda
       el trazado del plano (KMZ) punteado. */
    function tajoTieneFlujo(tajo) {
        const lista = (CONFIG.geometria && CONFIG.geometria.tajosConFlujo) || [];
        if (!lista.length) return true;
        return lista.indexOf(tajo) !== -1;
    }

    /* ¿Este tajo esta OCULTO en el mapa?
       El usuario pidio NO pintar Comuneros, Patilla, Annex, Tajo 831 ni
       Oreganal hasta que entregue el KML de esas zonas. Sus datos siguen
       en SharePoint (no se borran), simplemente no se dibujan. */
    function tajoOculto(tajo) {
        const lista = (CONFIG.geometria && CONFIG.geometria.tajosOcultos) || [];
        return lista.indexOf(tajo) !== -1;
    }

    /* Doble trazo: borde exterior blanco semitransparente + trazo interior del
       color de estado. Las líneas disponibles llevan además una capa de flujo
       animada (CSS, respeta prefers-reduced-motion).

       Este es el trazo OPERATIVO (viene de la lista SharePoint): siempre
       sólido y con su color de estado. El trazado del plano CAD se dibuja
       aparte, punteado crema y por debajo (ver renderLineasBase), y la
       linea operativa se separa de el con un desplazamiento lateral.

       FLUJO: solo lo llevan las PISTAS DE BOMBA (LIN-<n>-<equipo>), que son
       las 3 tuberias que salen de un punto de bombas. Las lineas del plano
       CAD no llevan flujo: si lo llevaran, se veria verde toda la red en vez
       de solo los tramos que van de estacion a estacion. */
    function createLineLayers(line, latLngs, opciones) {
        const opts = opciones || {};
        const state = lineState(line);
        const baseWeight = diameterWeight(line.diametroPulgadas);
        const coreWeight = scaleWeight(baseWeight, mapScaleFactor(operationalMapState.map.getZoom()));
        const halo = L.polyline(latLngs, { color: "#ffffff", weight: coreWeight + 2, opacity: .45, interactive: false })
            .addTo(operationalMapState.layers.lineas);
        const core = L.polyline(latLngs, { color: state.color, weight: coreWeight, opacity: .95 })
            .bindTooltip(etiquetaDeLinea(line) + (line.tajo && line.tajo !== "[POR DEFINIR]" ? " · " + line.tajo : ""))
            .on("click", () => {
                if (operationalMapState.lineClickInterceptor && operationalMapState.lineClickInterceptor(line)) return;
                showLinea(line.id);
            })
            .addTo(operationalMapState.layers.lineas);
        core.options.baseWeight = baseWeight;
        core.options.diameter = line.diametroPulgadas;
        core.options.esBase = !!line.esBase;
        let flow = null;
        let coordsFlujo = null;
        let flowReverse = false;
        const esPista = opts.esPistaDeBomba === true;
        /* FLUJO: solo las pistas de bomba lo llevan, y solo si la línea está
           OPERATIVA (100 % de sus bombas operativas, ver
           `aplicarEstadoDesdeBomba`). Una línea en standby o down no mueve
           caudal: se queda quieta y sin animación.
           El estado se NORMALIZA antes de consultar la paleta: en BomLineas
           puede venir escrito con el vocabulario de estación ("operativo"),
           que no existe como clave de línea. */
        const estadoClaveLinea = estadoLineaNormalizado(line.estado);
        const estadoInfo = CONFIG.estadosLinea[estadoClaveLinea] || {};
        const flujoActivo = esPista && estadoInfo.flujo === true;
        if (flujoActivo) {
            coordsFlujo = tramoDesdeEstacion(line, latLngs, opts);
            if (coordsFlujo && coordsFlujo.length >= 2) {
                /* Sentido real del bombeo: lo define el corredor.
                   "fin-inicio" dibuja el flujo del ultimo vertice al primero. */
                flowReverse = (opts.sentido || "inicio-fin") === "fin-inicio";
                flow = L.polyline(coordsFlujo, { color: "#ffffff", weight: Math.max(1, coreWeight * .5), opacity: .85, dashArray: "5 9", className: "linea-flujo" + (flowReverse ? " linea-flujo-reversa" : ""), interactive: false, pane: "lineasFlujoPane" })
                    .addTo(operationalMapState.layers.lineas);
            }
        }
        /* `coordsFlujo` se guarda para que `refrescarEstadoLineas()` pueda
           recrear el flujo animado cuando la línea vuelve a estar operativa,
           sin recalcular la geometría ni duplicar el trazo. */
        return { halo, core, flow, coordsFlujo, flowReverse, esPista };
    }

    /* Recorta la linea para que el flujo arranque en la bomba que empuja.
       El corredor dice en que extremo esta esa bomba (origen: "inicio" o
       "fin"), asi no hace falta adivinar por proximidad. */
    function tramoDesdeEstacion(line, latLngs, opciones) {
        const opts = opciones || {};
        const origen = opts.origen || "inicio";
        // La bomba esta al inicio: el flujo recorre toda la linea.
        if (origen === "inicio") return latLngs;
        // La bomba esta al final: el flujo va del final hacia el inicio.
        return latLngs.slice().reverse();
    }

    /* ---------- Estado "peor" de un conjunto ----------
       SOLO existen tres estados en la interfaz: operativo, standby y down.
       Cualquier valor heredado de SharePoint (alerta, fuera-servicio,
       no-disponible, mantenimiento) se NORMALIZA antes de comparar, y una
       lista vacia se considera DOWN (no gris): un tajo sin estaciones
       registradas no es "sin datos", es un sistema sin operacion.
       Prioridad: down (3) > standby (2) > en proceso (1) > operativo (0). */
    const PRIORIDAD_ESTADO = { "down": 3, "standby": 2, "en proceso": 1, "operativo": 0 };

    /* Mapeo EXPLÍCITO de estados y sus alias. Los alias heredados se traducen
       a la clave canónica; nada se decide por defecto.
       OJO: se comparan las cadenas tal cual (en minúsculas solo los alias
       heredados conocidos). SharePoint distingue "en proceso" de "En proceso":
         - BomEstaciones.Estado   -> "en proceso"
         - Histórico / formulario -> "En proceso"
       Por eso "en proceso" se reconoce en ambas formas (ver normalizarEstado),
       pero nunca se fuerza un estado desconocido a operativo. */
    const ESTADOS_ALIAS = {
        "operativo": "operativo",
        "disponible": "operativo",
        "standby": "standby",
        "alerta": "standby",
        "mantenimiento": "standby",
        "down": "down",
        "fuera-servicio": "down",
        "no-disponible": "down",
        "en proceso": "en proceso"
    };

    /* Estados que NO se reconocen: se informan una sola vez por sesión en vez
       de pintarse como operativo (que daría una falsa sensación de normalidad). */
    const estadosDesconocidos = {};
    function avisarEstadoDesconocido(valor) {
        const clave = String(valor).trim();
        if (!clave || estadosDesconocidos[clave]) return;
        estadosDesconocidos[clave] = true;
        console.warn(`[Estado] Valor no reconocido: "${clave}". No se pinta como operativo. ` +
            `Valores válidos: operativo · standby · down · en proceso. ` +
            `Revisa la columna Estado en SharePoint.`);
        if (typeof toast === "function") {
            toast(`[ESTADO] Valor no reconocido: "${clave}". Revísalo en SharePoint.`, "error");
        }
    }

    /* Traduce cualquier estado al canónico: operativo | standby | down | en proceso.
       Devuelve "down" cuando el valor falta (nunca gris por defecto). */
    function normalizarEstado(estado) {
        if (estado == null) return "down";
        const crudo = String(estado).trim();
        if (!crudo) return "down";

        /* "En proceso" se acepta capitalizado (histórico/formulario) y en
           minúsculas (BomEstaciones.Estado). Es el ÚNICO caso que se compara
           sin distinguir mayúsculas, porque SharePoint usa las dos formas. */
        if (crudo === "En proceso" || crudo === "en proceso") return "en proceso";

        const e = crudo.toLowerCase();
        const canonico = ESTADOS_ALIAS[e];
        if (canonico) return canonico;

        // Valores de relleno conocidos: sin registro -> down.
        if (/^\[.*\]$/.test(crudo) || crudo === "-" || crudo === "(vacío)") return "down";

        // Desconocido: se avisa y se trata como down, NUNCA como operativo.
        avisarEstadoDesconocido(crudo);
        return "down";
    }

    /* Devuelve {key,label,color} del peor estado del conjunto. */
    function worstStateOf(states) {
        // Se normaliza cada estado y se descartan los vacios.
        const limpios = (states || []).map(normalizarEstado).filter(Boolean);
        // Sin elementos NO es gris: el conjunto se considera caido.
        if (!limpios.length) {
            const st = CONFIG.estadosLinea.down;
            return { key: "down", label: st.label, color: st.color };
        }
        const key = limpios.slice().sort((a, b) => (PRIORIDAD_ESTADO[b] || 0) - (PRIORIDAD_ESTADO[a] || 0))[0];
        const state = CONFIG.estadosLinea[key] || CONFIG.estadosEstacion[key] || CONFIG.estadosLinea.down;
        return { key, label: state.label, color: state.color };
    }

    function worstStationState(stations) {
        const limpios = (stations || []).map(s => normalizarEstado(s && s.estado));
        if (!limpios.length) {
            const st = CONFIG.estadosEstacion.down;
            return { key: "down", label: st.label, color: st.color };
        }
        const worst = limpios.slice().sort((a, b) => (PRIORIDAD_ESTADO[b] || 0) - (PRIORIDAD_ESTADO[a] || 0))[0];
        return CONFIG.estadosEstacion[worst] || CONFIG.estadosEstacion.down;
    }

    /* ---------- Estado de la linea segun su bomba ----------
       Cada linea de la red principal pertenece a UNA bomba: si esa bomba
       cambia de estado, su linea cambia de color y las otras siguen igual.

       La bomba y la linea usan escalas de estado distintas:
         - bomba:    operativo | standby | down | en proceso  (+ alias)
         - linea:    disponible | standby | down | en proceso (+ alias)
       Se traducen entre si para que el color del mapa refleje el estado real.
       "en proceso" se pinta en gris y SIN flujo animado. */
    const ESTADO_BOMBA_A_LINEA = {
        "operativo": "disponible",
        "standby": "standby",
        "down": "down",
        "en proceso": "en proceso",
        // Alias heredados de filas antiguas.
        "alerta": "mantenimiento",
        "fuera-servicio": "no-disponible"
    };

    /* ---------- ESTADO GENERAL DE LA LÍNEA vs. ESTADO DE CADA BOMBA ----------
       La regla es una sola y vale para CUALQUIER línea con bombas en serie (no
       solo EWP):

         si AL MENOS UNA bomba del recorrido está Down
             -> la línea entera es Down y TODO su trazado se pinta rojo,
                incluidos los tramos anteriores y posteriores a la bomba caída.

       POR QUÉ NO SE PROPAGA TRAMO A TRAMO. Antes se copiaba el estado de UNA
       bomba (la primera con ese `lineaId`) y solo se pintaba rojo el tramo
       inmediato. En una línea en serie eso es incorrecto: si la bomba
       intermedia cae, el agua no llega ni antes ni después, así que el
       recorrido completo queda no disponible.

       LA OTRA MITAD DE LA REGLA. El estado general Down NO se escribe sobre
       las bombas: cada marcador conserva su color real (operativo verde,
       standby ámbar, down rojo, en proceso gris). Aquí solo se decide el
       color del TRAZADO y la etiqueta de la línea.

       DE DÓNDE SALEN LAS BOMBAS DE UNA LÍNEA. De su recorrido confirmado
       cuando lo tiene (`bombasDeRecorrido`), porque un recorrido puede estar
       dibujado en varios segmentos y las bombas no siempre comparten el
       `LineaId` del segmento pulsado (EWP L4/L5/L6 reutilizan equipos). Si la
       línea no está modelada se cae al `LineaId` directo, que es el
       comportamiento anterior.

       Las líneas de un CONJUNTO (EWP L5/L6) comparten estado general: la
       caída de un ramal deja el conjunto no disponible, y las etapas comunes
       afectan a los dos ramales. Eso lo resuelve `estadoGeneralDeLinea()`
       incluyendo los recorridos del conjunto. */
    function estacionesDeRecorridoSeguro(lineId) {
        const ref = recorridoDeLinea(lineId);
        if (!ref || !ref.recorrido) return [];
        return bombasDeRecorrido(ref.recorrido)
            .map(f => f.estacion)
            .filter(Boolean);
    }

    /* Recorridos cuyo estado general incide en esta línea: el propio y, si la
       línea pertenece a un conjunto, los de las demás líneas del conjunto. */
    function recorridosDelConjuntoDeLinea(lineId) {
        const conjunto = conjuntoDeLinea(lineId);
        const salida = [];
        if (conjunto) {
            const lista = (CONFIG.geometria && CONFIG.geometria.recorridos) || [];
            lista.forEach(rec => {
                if (String(rec.sistema) !== String(conjunto.sistema)) return;
                const delConjunto = (rec.lineas || []).some(id => conjunto.lineas.indexOf(id) !== -1);
                if (delConjunto) salida.push(rec);
            });
        }
        return salida;
    }

    /* ¿Alguna de las bombas asignadas HOY a la línea está Down?
       Devuelve el equipo que disparó la condición (o null). Nunca usa códigos
       fijos: se recalcula con la lista vigente de BomEstaciones. */
    function bombaDownDeLinea(line) {
        if (!line) return null;
        const vistos = new Set();
        const candidatas = [];

        const propios = estacionesDeRecorridoSeguro(line.id);
        if (propios.length) {
            propios.forEach(s => candidatas.push(s));
        } else {
            (operationalMapState.stations || [])
                .filter(s => s.lineaId === line.id)
                .forEach(s => candidatas.push(s));
        }
        /* Conjunto: las bombas de los recorridos hermanos también cuentan. */
        const hermanos = recorridosDelConjuntoDeLinea(line.id);
        for (let h = 0; h < hermanos.length; h++) {
            bombasDeRecorrido(hermanos[h])
                .map(f => f.estacion)
                .filter(Boolean)
                .forEach(s => candidatas.push(s));
        }

        for (let i = 0; i < candidatas.length; i++) {
            const s = candidatas[i];
            const codigo = String(s && s.id != null ? s.id : "").trim();
            if (!codigo || vistos.has(codigo)) continue;
            vistos.add(codigo);
            if (!s.estado || String(s.estado).trim() === "") continue;
            if (normalizarEstado(s.estado) === "down") return s;
        }
        return null;
    }

    /* ---------- ESTADO DERIVADO DE LA LÍNEA (regla única, v14.85) ----------
       Una línea NO tiene estado propio en la interfaz: se DERIVA de los
       estados vigentes de sus bombas con la MISMA función que usa la captura
       (`SPApi.estadoLineaDesdeBombas`), para que el mapa y `Registro-Diario`
       nunca discrepen.

       Jerarquía estricta:
         1. ≥1 bomba `Down`            -> línea `Down` (roja, sin flujo).
         2. sin Down y ≥1 `Standby`    -> línea `Standby` (ámbar, sin flujo).
         3. alguna `En proceso`/sin dato -> línea `En proceso` (gris, sin flujo).
         4. 100 % de sus bombas operativas -> línea `Operativo` (verde, CON flujo).
         5. línea sin bombas            -> se respeta el estado de BomLineas.

       SEPARACIÓN ESTRICTA: el estado de la línea NUNCA se escribe sobre las
       bombas. Cada marcador conserva su propio color y estado; aquí solo se
       decide el color y la animación del TRAZADO y la etiqueta de la línea. */
    function bombasDeLineaParaEstado(line) {
        if (!line) return [];
        const vistos = new Set();
        const salida = [];
        const empujar = lista => (lista || []).forEach(s => {
            const codigo = String(s && s.id != null ? s.id : "").trim();
            if (!codigo || vistos.has(codigo)) return;
            vistos.add(codigo);
            salida.push(s);
        });

        empujar(estacionesDeRecorridoSeguro(line.id));

        /* Recorridos hermanos del mismo conjunto (EWP L5/L6): un ramal
           caído deja el conjunto no disponible, y las etapas comunes
           afectan a los dos ramales. */
        const hermanos = recorridosDelConjuntoDeLinea(line.id);
        hermanos.forEach(rec => {
            empujar(bombasDeRecorrido(rec).map(f => f.estacion).filter(Boolean));
        });

        /* Respaldo: el `LineaId` directo de la lista de estaciones. */
        if (!salida.length) {
            empujar((operationalMapState.stations || []).filter(s => s.lineaId === line.id));
        }
        return salida;
    }

    function aplicarEstadoDesdeBomba(line) {
        if (!line) return line;

        /* Estado registrado en BomLineas. Se guarda una sola vez, antes de
           cualquier derivación, para el caso 5 (línea sin bombas). */
        if (line.estadoPropio == null) {
            line.estadoPropio = line.estado != null ? String(line.estado) : "";
        }

        const bombas = bombasDeLineaParaEstado(line);
        let derivado;

        const api = window.SPApi;
        if (api && typeof api.estadoLineaDesdeBombas === "function") {
            derivado = api.estadoLineaDesdeBombas(
                bombas.map(s => ({ estado: s && s.estado })),
                line.estadoPropio
            );
            /* La capa compartida devuelve claves visuales; el mapa trabaja con
               las claves de `CONFIG.estadosLinea`. */
            const equivalencia = {
                operativo: "disponible",
                standby: "standby",
                down: "down",
                proceso: "en proceso",
                sin: "en proceso"
            };
            line.estadoClaveDerivado = equivalencia[derivado.clave] || "en proceso";
            line.composicionBombas = derivado.composicion || "";
            line.totalBombasLinea = derivado.total || 0;
            line.flujoDerivado = derivado.flujo === true;
        } else {
            /* Respaldo local con la misma jerarquía. */
            const claves = bombas
                .map(s => normalizarEstado(s && s.estado))
                .filter(t => String(t || "").trim() !== "");
            const hayDown = claves.indexOf("down") !== -1;
            const hayStandby = claves.indexOf("standby") !== -1;
            const todasOperativas = claves.length > 0
                && claves.every(t => t === "operativo" || t === "disponible");
            const clave = hayDown ? "down"
                : hayStandby ? "standby"
                    : todasOperativas ? "disponible" : "en proceso";
            line.estadoClaveDerivado = clave;
            line.composicionBombas = "";
            line.totalBombasLinea = claves.length;
            line.flujoDerivado = clave === "disponible";
        }

        /* Caso 5: sin bombas -> se conserva lo que diga BomLineas. */
        if (!line.totalBombasLinea) {
            line.estadoClaveDerivado = estadoLineaNormalizado(line.estadoPropio);
            line.flujoDerivado = (CONFIG.estadosLinea[line.estadoClaveDerivado] || {}).flujo === true;
        }

        const previo = line.estado;
        line.estado = line.estadoClaveDerivado;
        line.estadoPorBombaDown = line.estado === "down" && line.totalBombasLinea > 0;
        /* Bomba que disparó el Down, para la ficha de la línea. */
        line.estadoBombaDown = line.estadoPorBombaDown
            ? String(((bombas.find(s => normalizarEstado(s && s.estado) === "down")) || {}).id || "")
            : null;
        if (previo !== line.estado) line.estadoBomba = line.estado;
        return line;
    }

    function refrescarEstadoLineas() {
        let cambio = false;
        (operationalMapState.lines || []).forEach(line => {
            const previo = line.estado;
            aplicarEstadoDesdeBomba(line);
            const entry = operationalMapState.lineLayerById[line.id];
            if (!entry || !entry.core) {
                if (line.estado !== previo) cambio = true;
                return;
            }

            const info = lineState(line);
            entry.core.setStyle({ color: info.color });

            /* Flujo: se AÑADE si la línea quedó 100 % operativa y todavía no
               lo tenía; se RETIRA si dejó de estar operativa. Antes solo se
               retiraba, así que una línea que volvía a operar se quedaba sin
               animación hasta recargar. */
            const debeFlujo = entry.esPista === true
                && line.flujoDerivado === true
                && line.estado === "disponible";
            if (debeFlujo && !entry.flow) {
                const coords = entry.coordsFlujo;
                if (coords && coords.length >= 2) {
                    const peso = Math.max(1, (entry.core.options.weight || 3) * .5);
                    entry.flow = L.polyline(coords, {
                        color: "#ffffff",
                        weight: peso,
                        opacity: .85,
                        dashArray: "5 9",
                        className: "linea-flujo" + (entry.flowReverse ? " linea-flujo-reversa" : ""),
                        interactive: false,
                        pane: "lineasFlujoPane"
                    }).addTo(operationalMapState.layers.lineas);
                    cambio = true;
                }
            } else if (!debeFlujo && entry.flow) {
                operationalMapState.layers.lineas.removeLayer(entry.flow);
                entry.flow = null;
                cambio = true;
            }

            if (line.estado !== previo) {
                cambio = true;
                // Leaflet 1.9 no tiene setTooltip: se reemplaza el tooltip.
                entry.core.unbindTooltip();
                entry.core.bindTooltip(etiquetaDeLineaConComposicion(line));
            }
        });
        if (cambio && typeof renderMapKpis === "function") {
            try { renderMapKpis(); } catch (e) { /* el KPI no debe romper el repintado */ }
        }
    }

    /* Etiqueta de línea con el resumen discreto de composición cuando NO está
       100 % operativa: «L1 · TABACO · Down · 1 Down, 1 Standby, 1 Operativa». */
    function etiquetaDeLineaConComposicion(line) {
        let txt = etiquetaDeLinea(line) + (line.tajo && line.tajo !== "[POR DEFINIR]" ? " · " + line.tajo : "");
        if (line && line.estado !== "disponible" && line.composicionBombas) {
            txt += " · " + (CONFIG.estadosLinea[line.estado] || {}).label
                + " · " + line.composicionBombas;
        }
        return txt;
    }

    /* Marca de estación: punto base 14 px a zoomRef, escala 0.6x-1.4x con
       --map-scale (máx. 20 px), ícono interior solo desde zoom 16.
       innerText: letra A/B para estaciones de un grupo paralelo.

       COLOR: el punto de la estacion se pinta con el color del trazado del
       plano (crema), para que se lea como parte de la misma tuberia y no
       compita con la linea operativa de color por estado. El estado real
       (operativo / alerta / fuera de servicio) NO se pierde: se muestra en
       el anillo del punto y en la ficha. */
    /* Lado de la etiqueta de una bomba.
       El usuario pidió que las SEIS bombas del fondo de EWP muestren su código
       a la IZQUIERDA del marcador: están alineadas de norte a sur y sus
       etiquetas, a la derecha, se pisaban entre sí y con el trazado.

       Se declara por tajo en CONFIG (`etiquetaIzquierda`) para no fijar en el
       código una lista de códigos: cambiar el criterio es editar config.js. */
    function ladoEtiquetaEstacion(station) {
        /* Un grupo disperso puede decidir el lado de cada etiqueta para evitar
           que se pisen entre sí (ver `aplicarDispersionNivel`). */
        if (station && station.displayLabelSide) return station.displayLabelSide;
        /* Vive dentro de `CONFIG.geometria` (junto al resto de claves del
           mapa). Se acepta también en la raíz por compatibilidad. */
        const cfg = (CONFIG && (CONFIG.etiquetasMapa || (CONFIG.geometria && CONFIG.geometria.etiquetasMapa))) || {};
        const porTajo = cfg.tajoEtiquetaIzquierda || [];
        const tajo = station && station.tajoId ? String(station.tajoId) : "";
        if (porTajo.indexOf(tajo) === -1) return "";
        const nivel = station && station.nivel != null ? String(station.nivel).trim() : "";
        const niveles = cfg.nivelesEtiquetaIzquierda || [];
        if (niveles.length && niveles.indexOf(nivel) === -1) return "";
        return "izquierda";
    }

    function stationIcon(state, stationId, count = 1, showLabel = true, zoom = 0, tipo = "estacion", innerText = "", ladoEtiqueta = "") {
        const estilos = (CONFIG.geometria && CONFIG.geometria.estilo) || {};
        const color = estilos.colorEstacion || estilos.color || "#F2E8D5";
        const colorEstado = (state && state.color) || "#6c757d";
        const anillo = `box-shadow:0 0 0 calc(2px * var(--map-scale, 1)) ${colorEstado},0 1px 5px rgba(0,0,0,.4);`;
        let html;
        if (count > 1) {
            html = `<span class="leaflet-station-count ${tipo === "grupo" ? "is-paralelo" : ""}" style="--station-color:${color};${anillo}">${count}</span>`;
        } else {
            const inner = innerText
                ? `<i class="leaflet-station-letter">${innerText}</i>`
                : (zoom >= 16 ? `<i class="fas ${tipo === "sumidero" ? "fa-arrow-circle-down" : tipo === "empalme" ? "fa-code-branch" : "fa-water"}"></i>` : "");
            const label = (showLabel && stationId)
                ? `<b class="${ladoEtiqueta === "izquierda" ? "is-izquierda" : (ladoEtiqueta === "derecha" ? "is-derecha" : "")}">${stationId}</b>`
                : "";
            const extra = [tipo === "sumidero" ? "is-sumidero" : "", tipo === "empalme" ? "is-empalme" : "", innerText ? "is-paralelo" : ""].filter(Boolean).join(" ");
            html = `<span class="leaflet-station-dot ${extra}" style="--station-color:${color};${anillo}">${inner}</span>${label}`;
        }
        return L.divIcon({ className: "leaflet-station-icon", html, iconSize: [0, 0], iconAnchor: [0, 0] });
    }

    /* ---------- Agrupación por proximidad en píxeles + spiderfy ---------- */
    function pixelDistance(a, b) {
        const map = operationalMapState.map;
        const pa = map.latLngToContainerPoint(coordenadaVisibleEstacion(a) || [a.lat, a.lng]);
        const pb = map.latLngToContainerPoint(coordenadaVisibleEstacion(b) || [b.lat, b.lng]);
        return pa.distanceTo(pb);
    }

    function clusterByProximity(stations, thresholdPx) {
        const clusters = [];
        stations.forEach(station => {
            const found = clusters.find(cluster => pixelDistance(cluster.points[0], station) <= thresholdPx);
            if (found) found.points.push(station);
            else clusters.push({ points: [station] });
        });
        return clusters;
    }

    function clusterCenter(stations) {
        const pts = stations.map(s => coordenadaVisibleEstacion(s) || [s.lat, s.lng]);
        return [
            pts.reduce((sum, p) => sum + p[0], 0) / pts.length,
            pts.reduce((sum, p) => sum + p[1], 0) / pts.length
        ];
    }

    function desSpiderfy() {
        if (operationalMapState && operationalMapState.spiderGroup) {
            operationalMapState.map.removeLayer(operationalMapState.spiderGroup);
            operationalMapState.spiderGroup = null;
            operationalMapState.spiderKey = null;
        }
    }

    function spiderfyCluster(groupKey, stations) {
        if (!operationalMapState) return;
        const map = operationalMapState.map;
        const group = operationalMapState.stationGroups[groupKey];
        if (group) operationalMapState.layers.estaciones.removeLayer(group);
        desSpiderfy();

        const center = clusterCenter(stations);
        const centerPoint = map.latLngToContainerPoint(center);
        const radius = Math.min(72, 26 + stations.length * 9);
        const showLabel = map.getZoom() >= CONFIG.mapa.lod.etiquetasEstacion;
        const spiderGroup = L.layerGroup();

        stations.forEach((station, index) => {
            const angle = (Math.PI * 2 * index) / stations.length - Math.PI / 2;
            const offset = L.point(centerPoint.x + Math.cos(angle) * radius, centerPoint.y + Math.sin(angle) * radius);
                const marker = L.marker(map.containerPointToLatLng(offset), {
                    icon: stationIcon(CONFIG.estadosEstacion[station.estado] || { color: "#6c757d" }, station.id, 1, showLabel, map.getZoom(), station.tipo, "", ladoEtiquetaEstacion(station)),
                    bubblingMouseEvents: false
                })
                .bindTooltip(tooltipEstacion(station))
                .on("click", () => {
                    if (operationalMapState.stationClickInterceptor && operationalMapState.stationClickInterceptor(station)) return;
                    showEstacion(station.id);
                });
            marker.addTo(spiderGroup);
        });
        spiderGroup.addLayer(L.circleMarker(center, { radius: 3, color: "#fff", weight: 2, fillColor: "#00AFAA", fillOpacity: 1 }));
        spiderGroup.addTo(map);
        operationalMapState.spiderGroup = spiderGroup;
        operationalMapState.spiderKey = groupKey;
    }

    /* ---------- Enfocar una estacion concreta desde el buscador ----------
       Cuando se busca una bomba y esta agrupada (varias comparten punto:
       Tabaco -60 N tiene BOM-04/05/06 a 0 m), el marcador individual no
       existe. Esta funcion:
         1) busca el cluster que la contiene,
         2) lo despliega (abanico) para que su marcador sea visible,
         3) resalta ese marcador unos segundos.
       Asi el buscador SIEMPRE lleva a la bomba concreta, no al grupo. */
    function enfocarEstacionDesplegando(estacionId) {
        if (!operationalMapState) return;
        const st = (operationalMapState.stations || []).find(s => s.id === estacionId);
        if (!st) return;

        /* Ya desplegado (cluster abierto): solo resaltar. */
        if (operationalMapState.spiderGroup) {
            resaltarMarcadorEstacion(estacionId);
            return;
        }

        /* Buscar en los clusters actuales el que contiene la estacion. */
        const grupos = operationalMapState.stationGroups || {};
        let hallado = null;
        Object.keys(grupos).forEach(key => {
            if (key.split("+").indexOf(estacionId) === -1) return;
            hallado = key;
        });
        if (!hallado) {
            /* No esta agrupada: su marcador ya existe, solo se resalta. */
            resaltarMarcadorEstacion(estacionId);
            return;
        }
        const miembros = hallado.split("+")
            .map(id => (operationalMapState.stations || []).find(s => s.id === id))
            .filter(Boolean);
        if (miembros.length < 2) { resaltarMarcadorEstacion(estacionId); return; }

        spiderfyCluster(hallado, miembros);
        window.setTimeout(() => resaltarMarcadorEstacion(estacionId), 120);
    }

    /* Anillo de resaltado temporal sobre el marcador de una estacion. */
    function resaltarMarcadorEstacion(estacionId) {
        if (!operationalMapState) return;
        const map = operationalMapState.map;
        const st = (operationalMapState.stations || []).find(s => s.id === estacionId);
        if (!st || !Number.isFinite(st.lat)) return;
        /* Posicion real del marcador: si esta en un abanico, se busca por
           el icono que lleva su id en el tooltip. */
        let punto = [st.lat, st.lng];
        const iconos = Array.from(document.querySelectorAll(".leaflet-marker-icon"));
        const el = iconos.find(nodo => (nodo.textContent || "").trim() === estacionId);
        if (el) {
            const r = el.getBoundingClientRect();
            const cont = map.getContainer().getBoundingClientRect();
            punto = map.containerPointToLatLng(
                L.point(r.left + r.width / 2 - cont.left, r.top + r.height / 2 - cont.top)
            );
        }
        const anillo = L.circleMarker(punto, {
            radius: 22, color: "#00AFAA", weight: 3, opacity: 1,
            fillColor: "#00AFAA", fillOpacity: .16, interactive: false
        }).addTo(map);
        let n = 0;
        const timer = window.setInterval(() => {
            n += 1;
            anillo.setStyle({ opacity: n % 2 ? .25 : 1 });
            if (n > 5) {
                window.clearInterval(timer);
                map.removeLayer(anillo);
            }
        }, 320);
    }

    /* ---------- DISPERSION VISUAL DE BOMBAS QUE COMPARTEN NIVEL ----------
       Las bombas intermedias de EWP usan como coordenada BASE el punto del
       nivel del KML: 5000169, 5000110, 5000214, 5000284 y 5000231 están las
       cinco en `-20-EWP`; 5000183, 5000193 y 5000269 en `+80-EWP`.

       Con la misma coordenada, el agrupador las colapsaba en un marcador «5»
       y no se podía ni leer el código ni seguir su línea. Aquí se calcula una
       posición de PANTALLA separada para cada una, respetando el orden de las
       líneas, y se guarda en `station.displayLat/displayLng`.

       REGLAS:
         · La coordenada base (`lat`/`lng`) NO se toca: es el dato del equipo.
         · El desplazamiento se mide en PÍXELES y se convierte a grados con el
           zoom actual, así la separación se mantiene al acercar o alejar.
         · El orden lateral sigue el número de línea (L1 arriba ... L6 abajo).
         · Las bombas que NO comparten coordenada no se desplazan. */
    function estacionesDeNivel(stations) {
        /* Agrupa por PROXIMIDAD EN PANTALLA, no por coordenada idéntica.
           Dos bombas de líneas distintas pueden quedar a pocos metros (sus
           `PosicionM` difieren en ~10 m), lo que a zoom de detalle es menos de
           un píxel: se veían superpuestas aunque el dato fuera distinto.
           Con proximidad se reparten igual que si compartieran el punto. */
        const movibles = (stations || []).filter(s => esEstacionEWP(s) && !bombaDePosicionFija(s) && anclaEstacion(s));
        if (!movibles.length) return [];
        const cfg = (CONFIG.geometria && CONFIG.geometria.dispersionNivel) || {};
        const umbralPx = cfg.colisionPx != null ? cfg.colisionPx : 34;
        const map = operationalMapState && operationalMapState.map;
        if (!map) return [];
        const punto = s => {
            const a = anclaEstacion(s);
            return map.latLngToContainerPoint([a.lat, a.lng]);
        };
        const grupos = [];
        movibles.forEach(s => {
            const p = punto(s);
            const g = grupos.find(grupo => punto(grupo[0]).distanceTo(p) <= umbralPx);
            if (g) g.push(s);
            else grupos.push([s]);
        });
        return grupos.filter(g => g.length > 1);
    }

    /* ¿La vista del mapa está enfocada en el tajo EWP?
       La personalización de presentación de EWP (dispersión de bombas, anclaje
       al nivel, umbral reducido de agrupación, lado de etiqueta) solo debe
       aplicarse cuando la vista está en EWP. En la vista general y en
       cualquier otro tajo se conserva la representación anterior.

       Se considera enfocado cuando el filtro de tajo es EWP o cuando el
       encuadre actual está dentro del área de EWP. Al cambiar de tajo, el
       filtro o el encuadre, las funciones de abajo dejan de tocar los
       marcadores automáticamente en el siguiente renderizado. */
    function vistaEnfocadaEnEWP() {
        if (!operationalMapState) return false;
        const sel = document.getElementById("mapa-tajo-filter");
        const filtro = sel ? String(sel.value || "").trim().toUpperCase() : "";
        if (filtro === "EWP") return true;
        if (filtro && filtro !== "EWP") return false;
        const map = operationalMapState.map;
        if (!map) return false;
        const centro = map.getCenter();
        const niveles = (CONFIG.nivelesTajos || []).filter(n =>
            String(n.tajo || "").trim().toUpperCase() === "EWP" &&
            Number.isFinite(n.lat) && Number.isFinite(n.lng)
        );
        if (!niveles.length) return false;
        const latMin = Math.min.apply(null, niveles.map(n => n.lat));
        const latMax = Math.max.apply(null, niveles.map(n => n.lat));
        const lngMin = Math.min.apply(null, niveles.map(n => n.lng));
        const lngMax = Math.max.apply(null, niveles.map(n => n.lng));
        /* Margen generoso: el encuadre de detalle de EWP abarca los cuatro
           niveles con holgura, y así no se activa desde la vista general. */
        const margenLat = 0.02;
        const margenLng = 0.02;
        return centro.lat >= latMin - margenLat && centro.lat <= latMax + margenLat
            && centro.lng >= lngMin - margenLng && centro.lng <= lngMax + margenLng;
    }

    /* ¿Esta estación pertenece al alcance EWP?
       La personalización de presentación de EWP (dispersión de bombas
       intermedias, anclaje al nivel, lado de etiqueta) es EXCLUSIVA de ese
       tajo. El resto de los tajos conserva su representación anterior intacta:
       ninguna de las funciones de abajo debe tocar sus marcadores. */
    function esEstacionEWP(station) {
        if (!station) return false;
        const tajo = String(station.tajoId == null ? "" : station.tajoId).trim().toUpperCase();
        if (tajo === "EWP") return true;
        const linea = String(station.lineaId == null ? "" : station.lineaId).trim().toUpperCase();
        return linea.indexOf("EWP") === 0;
    }

    /* ¿La bomba tiene posición FIJA (coordenada propia del KML)?
       Estas bombas NO se desplazan visualmente: su símbolo debe caer
       exactamente sobre su punto. Es el caso de las seis bombas del fondo de
       EWP (270, 113, 216, 235, 221, 247), que el croquis sitúa una a una. */
    function bombaDePosicionFija(station) {
        if (!station) return false;
        const cfg = (CONFIG.geometria && CONFIG.geometria.dispersionNivel) || {};
        const fijas = cfg.bombasFijas || [];
        const cod = String(station.id == null ? "" : station.id).trim();
        if (fijas.indexOf(cod) !== -1) return true;
        /* Solo dentro de EWP: fuera de ese tajo el valor de `aproximado` no
           cambia el comportamiento histórico del marcador. */
        return esEstacionEWP(station) && station.aproximado === false;
    }

    function anclaEstacion(s) {
        if (!s) return null;
        /* Las coordenadas de presentación SOLO existen dentro de EWP. Para
           cualquier otra estación la función devuelve su Latitud/Longitud de
           siempre, que es lo que hacía antes de este ajuste. */
        if (!esEstacionEWP(s)) {
            if (Number.isFinite(s.lat) && Number.isFinite(s.lng)) return { lat: s.lat, lng: s.lng };
            return null;
        }
        if (bombaDePosicionFija(s)) {
            if (Number.isFinite(s.lat) && Number.isFinite(s.lng)) return { lat: s.lat, lng: s.lng };
        }
        if (Number.isFinite(s.latNivel) && Number.isFinite(s.lngNivel)) {
            return { lat: s.latNivel, lng: s.lngNivel };
        }
        if (Number.isFinite(s.lat) && Number.isFinite(s.lng)) {
            return { lat: s.lat, lng: s.lng };
        }
        return null;
    }

    function aplicarDispersionNivel(stations, zoom) {
        /* Limpieza SIEMPRE: al cambiar de tajo o de encuadre no debe quedar
           ningún desplazamiento acumulado de EWP. Los objetos de estación son
           compartidos entre renderizados, así que se borran sus campos de
           presentación antes de decidir si se vuelven a calcular. */
        (stations || []).forEach(s => {
            s.displayLat = null;
            s.displayLng = null;
            s.displayLabelSide = null;
        });
        if (!stations || !stations.length) return;
        anclarAproximadasANivel(stations);
        const cfg = (CONFIG.geometria && CONFIG.geometria.dispersionNivel) || {};
        if (cfg.activo === false) return;
        /* Alcance: SOLO cuando la vista está en EWP. En cualquier otro tajo la
           representación es la de siempre. */
        if (!vistaEnfocadaEnEWP()) return;
        const sepPx = cfg.separacionPx != null ? cfg.separacionPx : 26;
        const grupos = estacionesDeNivel(stations);
        if (!grupos.length) return;
        const map = operationalMapState && operationalMapState.map;
        const lat0 = map ? map.getCenter().lat : 11.097;
        const z = zoom != null ? zoom : (map ? map.getZoom() : 15);
        const mPorPx = 156543.03392 * Math.cos(lat0 * Math.PI / 180) / Math.pow(2, z);
        const metros = sepPx * mPorPx;
        const mPorGradoLat = 111000;
        const cosLat = Math.max(0.2, Math.cos(lat0 * Math.PI / 180));

        grupos.forEach(grupo => {
            /* Aquí solo hay bombas movibles: las de posición fija quedaron
               fuera en `estacionesDeNivel`. */
            const movibles = grupo;
            if (!movibles.length) return;
            /* Orden estable: por número de línea y, si no se resuelve, por id.
               Así L1 queda arriba y L6 abajo, igual que sus bombas del fondo. */
            const ordenadas = movibles.slice().sort((a, b) => {
                const na = numeroLineaDeId(a.lineaId), nb = numeroLineaDeId(b.lineaId);
                const va = parseInt(String(na).replace(/\D/g, ""), 10);
                const vb = parseInt(String(nb).replace(/\D/g, ""), 10);
                if (Number.isFinite(va) && Number.isFinite(vb) && va !== vb) return va - vb;
                return String(a.id).localeCompare(String(b.id), "es", { numeric: true });
            });
            /* El reparto es HORIZONTAL (en longitud): las líneas de EWP
               discurren de sur a norte y se separan a los lados del eje, no
               hacia arriba o abajo. Así cada bomba queda sobre su carril.
               El lado de la ETIQUETA alterna (izquierda/derecha) dentro del
               grupo: si todas fueran al mismo lado, los códigos se pisarían
               aunque los símbolos estuvieran separados. */
            const mult = multiplicadoresOffset(ordenadas.length);
            ordenadas.forEach((s, i) => {
                const anchor = anclaEstacion(s);
                if (!anchor) return;
                const off = (mult[i] || 0) * metros;
                const cos = Math.max(0.2, Math.cos(anchor.lat * Math.PI / 180));
                s.displayLat = anchor.lat;
                s.displayLng = anchor.lng + (off / (mPorGradoLat * cos));
                s.displayLabelSide = (i % 2 === 0) ? "izquierda" : "derecha";
            });
        });
    }

    /* Ancla de las bombas INTERMEDIAS: sobre su propia línea, en su
       `PosicionM`.

       El croquis solo da coordenadas individuales de las seis bombas
       iniciales. Para las intermedias se conoce su NIVEL y la posición que
       ocupan dentro de su recorrido (`PosicionM`, calculada proyectando el
       punto del nivel sobre el trazado). Anclarlas ahí las deja conectadas a
       su propio trazo, en vez de convertirlas en una lista flotante sobre el
       punto del nivel.

       `lat`/`lng` NO se tocan nunca: son la coordenada base del registro y su
       procedencia. Lo calculado aquí es solo posición de presentación. */
    function anclarAproximadasANivel(stations) {
        (stations || []).forEach(s => {
            s.latNivel = null;
            s.lngNivel = null;
            /* SOLO EWP y solo con la vista enfocada en ese tajo. Ningún otro
               tajo se reancla: fuera de EWP el marcador usa su Latitud y
               Longitud de siempre. */
            if (!esEstacionEWP(s)) return;
            if (!vistaEnfocadaEnEWP()) return;
            if (!s || s.aproximado !== true) return;
            if (bombaDePosicionFija(s)) return;
            /* Las bombas REUTILIZADAS (5000283 y 5000284) conservan su
               coordenada individual y su LineaId histórico EWP-RET-*. No se
               reanclan: su registro es el original y no debe moverse. */
            const linea = String(s.lineaId == null ? "" : s.lineaId).toUpperCase();
            if (linea.indexOf("EWP-RET") === 0) return;
            const lineaObj = (operationalMapState && operationalMapState.lines || [])
                .find(l => l.id === s.lineaId);
            const coords = lineaObj && lineaObj.geometria ? lineaObj.geometria.coordinates : null;
            const pos = Number.isFinite(s.posicionM) ? s.posicionM : null;
            if (coords && pos != null) {
                /* El marcador debe caer sobre EL CARRIL de su línea, no sobre
                   el eje del corredor: si se usara la geometría base, la bomba
                   quedaría flotando al lado del trazo que la conecta. */
                const carril = carrilDeLinea(s.lineaId);
                const trazo = carrilAPolilinea(coords, carril, { fijarInicio: false, fijarFin: false });
                const p = pointAtDistanceM(trazo, pos);
                if (p) { s.latNivel = p.lat; s.lngNivel = p.lng; return; }
            }
            /* Sin geometría propia (tramo compartido) se usa el punto del nivel
               como referencia declarada, no como coordenada verificada. */
            const p2 = puntoDeNivel(s.tajoId, s.nivel);
            if (!p2) return;
            s.latNivel = p2.lat;
            s.lngNivel = p2.lng;
        });
    }

    function coordenadaVisibleEstacion(station) {
        if (!station) return null;
        if (Number.isFinite(station.displayLat) && Number.isFinite(station.displayLng)) {
            return [station.displayLat, station.displayLng];
        }
        const anchor = anclaEstacion(station);
        return anchor ? [anchor.lat, anchor.lng] : null;
    }

    /* Punto de REFERENCIA de un nivel declarado en CONFIG.nivelesTajos.
       Devuelve {lat,lng} o null si el tajo/nivel no está declarado. */
    function puntoDeNivel(tajoId, nivel) {
        if (nivel == null || String(nivel).trim() === "") return null;
        const norm = s => String(s == null ? "" : s).trim().toLowerCase().replace(/\s+/g, "");
        const t = norm(tajoId), n = norm(nivel);
        const lista = CONFIG.nivelesTajos || [];
        for (let i = 0; i < lista.length; i++) {
            const it = lista[i];
            if (norm(it.tajo) !== t) continue;
            if (norm(it.nivel) !== n) continue;
            if (Number.isFinite(it.lat) && Number.isFinite(it.lng)) return { lat: it.lat, lng: it.lng };
        }
        return null;
    }

    function updateStationLOD(zoom) {
        if (!operationalMapState) return;
        desSpiderfy();        operationalMapState.layers.estaciones.clearLayers();
        operationalMapState.stationLayers = [];
        operationalMapState.stationGroups = {};
        if (zoom < CONFIG.mapa.lod.lineas) return;

        const showLabel = zoom >= CONFIG.mapa.lod.etiquetasEstacion;
        const stations = getFilteredStations();
        /* Antes de agrupar: separar en pantalla las bombas que comparten la
           coordenada base de un nivel. Sin esto se colapsaban en un marcador
           con conteo y no se podía leer su código ni seguir su línea. */
        aplicarDispersionNivel(stations, zoom);
        const visibleIds = new Set(stations.map(s => s.id));
        const grupoIds = new Set((operationalMapState.grupos || []).map(g => g.id));
        // Las estaciones de grupos paralelos válidos no participan del clustering
        // genérico: se dibujan como grupo compacto o desplegado.
        const singles = stations.filter(s => !s.grupoId || !grupoIds.has(s.grupoId));
        /* Umbral de agrupacion. Las bombas de un mismo punto (p.ej. las 3 de
           Tabaco en -180 N) están separadas ~11 m: a zoom de lectura (14-16)
           eso son pocos pixeles, asi que se agrupan en un solo marcador con
           el conteo (2, 3...). A zoom alto se separan para verlas una a una.

           EWP: sus bombas intermedias comparten la coordenada del nivel y ya
           se reparten con `aplicarDispersionNivel`. El umbral se reduce para
           que ese reparto NO se vuelva a colapsar en un marcador con conteo:
           con 14 px cualquier par separado se dibuja individualmente. */
        const umbralCfg = (CONFIG.geometria && CONFIG.geometria.dispersionNivel) || {};
        const umbralDetalle = umbralCfg.umbralAgrupacionPx != null ? umbralCfg.umbralAgrupacionPx : 14;
        /* El umbral reducido aplica SOLO cuando la vista está enfocada en EWP.
           En cualquier otro tajo se conserva el umbral histórico (60), de modo
           que su agrupación de bombas no cambia. */
        const enVistaEWP = vistaEnfocadaEnEWP();
        const dispersionActiva = umbralCfg.activo !== false && enVistaEWP;
        /* Con la dispersión activa NO se agrupa: las bombas ya vienen separadas
           por `aplicarDispersionNivel` y agruparlas otra vez anularía el
           reparto (eran los marcadores «2» que quedaban). */
        const threshold = dispersionActiva
            ? 1
            : (zoom >= CONFIG.mapa.lod.estaciones ? umbralDetalle : 60);
        /* --- EWP: TODAS LAS BOMBAS VISIBLES, SIN AGRUPAR -----------------
           Con el KmlRutasV5.kml cada bomba tiene coordenada INDIVIDUAL: no hay
           dos equipos en el mismo punto, así que agruparlas en un marcador con
           conteo («2», «3») oculta equipos que sí deben verse por separado.

           Por eso, con la vista enfocada en EWP las bombas de EWP se sacan del
           agrupamiento genérico y se dibujan una a una, en cualquier zoom de
           detalle. En los demás tajos el agrupamiento sigue igual. */
        const esBombaEWPSuelta = s => enVistaEWP && esEstacionEWP(s);
        const sueltas = singles.filter(esBombaEWPSuelta);
        const agrupables = singles.filter(s => !esBombaEWPSuelta(s));
        const clusters = clusterByProximity(agrupables, threshold)
            .concat(sueltas.map(s => ({ points: [s] })));
        clusters.forEach(cluster => {
            const clusterStations = cluster.points;
            if (clusterStations.length === 1) {
                const station = clusterStations[0];
                const posicion = coordenadaVisibleEstacion(station);
                if (!posicion) return;
                const marker = L.marker(posicion, {
                    icon: stationIcon(CONFIG.estadosEstacion[station.estado] || { color: "#6c757d" }, station.id, 1, showLabel, zoom, station.tipo, "", ladoEtiquetaEstacion(station)),
                    bubblingMouseEvents: false
                })
                    .bindTooltip(tooltipEstacion(station))
                    .on("click", () => {
                        if (operationalMapState.stationClickInterceptor && operationalMapState.stationClickInterceptor(station)) return;
                        showEstacion(station.id);
                    });
                marker.addTo(operationalMapState.layers.estaciones);
                operationalMapState.stationLayers.push(marker);
            } else {
                const key = clusterStations.map(s => s.id).join("+");
                const marker = L.marker(clusterCenter(clusterStations), {
                    icon: stationIcon(worstStationState(clusterStations), null, clusterStations.length),
                    bubblingMouseEvents: false
                })
                    .bindTooltip(`${clusterStations.length} estaciones · clic para separar`)
                    .on("click", () => spiderfyCluster(key, clusterStations));
                marker.addTo(operationalMapState.layers.estaciones);
                operationalMapState.stationGroups[key] = marker;
            }
        });
        renderGruposParalelos(zoom, visibleIds);
    }

    /* ---------- Grupos paralelos (2 estaciones A/B por emplazamiento) ----------
       La ubicación base vive en los datos (lineaId + posicionM). El desplazamiento
       lateral de los ramales es SOLO visual y se recalcula en cada render, de modo
       que cambiar el zoom no modifica posicionM ni las geometrías exportadas. */
    function parallelDisplayGeometry(grupo, line) {
        const coords = line.geometria.coordinates;
        const total = polylineLengthM(coords);
        const pos = Math.min(grupo.posicionM, total);
        const conn = pointAtDistanceM(coords, pos);
        if (!conn) return null;
        const retro = Math.max(20, Math.min(grupo.retornoM || 160, total));
        const inPoint = pointAtDistanceM(coords, Math.max(0, pos - retro / 2));
        const outPoint = pointAtDistanceM(coords, Math.min(total, pos + retro / 2));
        // Perpendicular local (metros) a la dirección de la línea en el punto.
        const a = pointAtDistanceM(coords, Math.max(0, pos - 15));
        const b = pointAtDistanceM(coords, Math.min(total, pos + 15));
        const { kx, ky } = localProjection(conn.lat);
        let dx = (b.lng - a.lng) * kx;
        let dy = (b.lat - a.lat) * ky;
        const dl = Math.hypot(dx, dy) || 1;
        const perp = { x: -dy / dl, y: dx / dl };
        const lateral = grupo.lateralM || 80;
        return { conn, inPoint, outPoint, perp, lateral, kx, ky, total };
    }

    function expandGrupo(grupoId, options) {
        if (!operationalMapState || !grupoId) return;
        operationalMapState.gruposExpandidos.add(grupoId);
        updateStationLOD(operationalMapState.map.getZoom());
        const grupo = (operationalMapState.grupos || []).find(g => g.id === grupoId);
        const line = grupo && operationalMapState.lines.find(l => l.id === grupo.lineaId);
        if (grupo && line && !(options && options.sinVuelo)) {
            const geom = parallelDisplayGeometry(grupo, line);
            if (geom) operationalMapState.map.flyTo([geom.conn.lat, geom.conn.lng], Math.max(operationalMapState.map.getZoom(), 16));
        }
        showGrupoParalelo(grupoId);
    }

    function renderGruposParalelos(zoom, visibleIds) {
        const grupos = operationalMapState.grupos || [];
        if (!grupos.length) return;
        const lineById = {};
        operationalMapState.lines.forEach(line => { lineById[line.id] = line; });
        const autoExpandido = zoom >= (CONFIG.mapa.lod.paralelo != null ? CONFIG.mapa.lod.paralelo : 16);
        grupos.forEach(grupo => {
            const line = lineById[grupo.lineaId];
            if (!line || !line.geometria) return;
            /* Con filtro de estado activo, un grupo A/B puede quedar con una
               sola estacion visible. Se muestran SOLO las que coinciden en
               lugar de ocultar el grupo entero. */
            const members = grupo.estaciones
                .map(id => operationalMapState.stations.find(s => s.id === id))
                .filter(Boolean)
                .filter(m => visibleIds.has(m.id));
            if (!members.length) return;
            const expanded = autoExpandido || operationalMapState.gruposExpandidos.has(grupo.id);
            if (!expanded) {
                const base = pointAtDistanceM(line.geometria.coordinates, grupo.posicionM);
                if (!base) return;
                const marker = L.marker([base.lat, base.lng], {
                    icon: stationIcon(worstStationState(members), null, members.length, false, zoom, "grupo"),
                    bubblingMouseEvents: false
                })
                    .bindTooltip(`${members.length} estaciones en paralelo · clic para ver A/B`)
                    .on("click", () => {
                        if (operationalMapState.grupoClickInterceptor && operationalMapState.grupoClickInterceptor(grupo)) return;
                        expandGrupo(grupo.id, { sinVuelo: false });
                    });
                marker.addTo(operationalMapState.layers.estaciones);
                operationalMapState.stationGroups[grupo.id] = marker;
                return;
            }
            const geom = parallelDisplayGeometry(grupo, line);
            if (!geom) return;
            const salida = geom.conn;
            // Conexiones funcionales de ejemplo (punteadas, moradas): se
            // distinguen de las líneas del mapa y del fan del spiderfy.
            [geom.inPoint, geom.outPoint].forEach(tap => {
                if (!tap) return;
                operationalMapState.layers.estaciones.addLayer(L.circleMarker([tap.lat, tap.lng], {
                    radius: 2.5, color: "#763F84", weight: 2, fillColor: "#ffffff", fillOpacity: 1, interactive: false
                }));
            });
            const branchStyle = { color: "#763F84", weight: 1.8, opacity: .9, dashArray: "3 4", interactive: false };
            const displays = members.map(station => {
                const base = pointAtDistanceM(line.geometria.coordinates, Math.min(station.posicionM, geom.total)) || salida;
                return {
                    station,
                    lat: (base.lat * geom.ky + geom.perp.y * geom.lateral) / geom.ky,
                    lng: (base.lng * geom.kx + geom.perp.x * geom.lateral) / geom.kx
                };
            });
            displays.forEach(d => {
                if (geom.inPoint) operationalMapState.layers.estaciones.addLayer(L.polyline([[geom.inPoint.lat, geom.inPoint.lng], [d.lat, d.lng]], branchStyle));
                if (geom.outPoint) operationalMapState.layers.estaciones.addLayer(L.polyline([[d.lat, d.lng], [geom.outPoint.lat, geom.outPoint.lng]], branchStyle));
            });
            displays.forEach(d => {
                const state = CONFIG.estadosEstacion[d.station.estado] || { color: "#6c757d" };
                // Sin etiqueta larga: la letra interior A/B identifica la estación
                // (el ID completo está en el tooltip y en la ficha).
                const marker = L.marker([d.lat, d.lng], {
                    icon: stationIcon(state, d.station.id, 1, false, zoom, d.station.tipo, d.station.paraleloEtiqueta || "?"),
                    bubblingMouseEvents: false
                })
                    .bindTooltip(tooltipEstacion(d.station))
                    .on("click", () => {
                        if (operationalMapState.stationClickInterceptor && operationalMapState.stationClickInterceptor(d.station)) return;
                        showEstacion(d.station.id);
                    });
                marker.addTo(operationalMapState.layers.estaciones);
                operationalMapState.stationLayers.push(marker);
            });
            // Punto de conexión clicable: abre la ficha del grupo.
            const connMarker = L.circleMarker([salida.lat, salida.lng], {
                radius: 4, color: "#763F84", weight: 2, fillColor: "#763F84", fillOpacity: .85
            })
                .bindTooltip(`Grupo ${grupo.id} · ficha`)
                .on("click", () => {
                    if (operationalMapState.grupoClickInterceptor && operationalMapState.grupoClickInterceptor(grupo)) return;
                    showGrupoParalelo(grupo.id);
                });
            connMarker.addTo(operationalMapState.layers.estaciones);
        });
    }

    /* ---------- Filtro por ESTADO ----------
       Dos filtros distintos, con efectos distintos:
         - TAJO:   SOLO navega (zoom/pan). No oculta nada.
         - ESTADO: SI filtra. Deja en el mapa y en el arbol unicamente las
                   lineas y estaciones cuyo estado canonico coincide.
       El estado elegido se guarda en operationalMapState.estadoFiltro ya
       normalizado (operativo | standby | down | en proceso) o "" si no hay
       filtro. La cadena vacia significa "Todos". */
    function estadoFiltroActivo() {
        if (!operationalMapState) return "";
        return operationalMapState.estadoFiltro || "";
    }

    /* ¿El estado de este elemento coincide con el filtro activo? */
    function pasaFiltroEstado(estado) {
        const filtro = estadoFiltroActivo();
        if (!filtro) return true;
        return normalizarEstado(estado) === filtro;
    }

    /* Estaciones visibles. Sin filtro de estado se muestran TODAS; con filtro
       activo, solo las que estan en ese estado. */
    function getFilteredStations() {
        if (!operationalMapState) return [];
        const todas = operationalMapState.stations.slice();
        if (!estadoFiltroActivo()) return todas;
        return todas.filter(s => pasaFiltroEstado(s && s.estado));
    }

    /* ---------- COLUMNA Indicador: que entra en los contadores ----------
       BomEstaciones tiene una casilla "Indicador". Solo las bombas con esa
       casilla MARCADA cuentan para los KPIs (estaciones y lineas). Lo mismo
       vale para sus pistas: si la bomba de una pista no cuenta, esa pista
       tampoco.

       Por que existe: no todas las lineas/bombas estan implementadas o en
       operacion. Las que aun estan en proyecto se dejan SIN marcar para que
       no distorsionen el indicador de disponibilidad, aunque SI se sigan
       dibujando en el mapa.

       IMPORTANTE: esto afecta SOLO a los contadores. El mapa sigue mostrando
       todas las bombas y todas las tuberias. */
    function estacionCuentaParaIndicador(est) {
        return !!(est && est.indicador === true);
    }

    /* Estaciones que entran en los contadores. */
    function getEstacionesIndicador() {
        if (!operationalMapState) return [];
        return (operationalMapState.stations || []).filter(estacionCuentaParaIndicador);
    }

    /* IDs de las pistas cuya bomba cuenta para el indicador. Una pista sin
       ninguna bomba asignada NO cuenta: no hay nada que medir en ella. */
    function getIdsPistasIndicador() {
        const ids = new Set();
        getEstacionesIndicador().forEach(e => {
            if (e.lineaId) ids.add(e.lineaId);
        });
        return ids;
    }

    /* Aviso visible cuando el mapa no tiene ninguna línea ni estación cargada. */
    function updateEmptyNotice() {
        if (!operationalMapState || !operationalMapState.emptyNoticeEl) return;
        const el = operationalMapState.emptyNoticeEl;
        if (isTrazadoMode()) {
            el.hidden = true;
            return;
        }
        const empty = (operationalMapState.lines || []).length === 0 && (operationalMapState.stations || []).length === 0;
        el.hidden = !empty;
        if (empty) {
            if (operationalMapState.fuenteMode === "local") {
                el.innerHTML = `<i class="fas fa-info-circle"></i> Fuente: <strong>borrador local</strong> (sin datos guardados). Restaura los <strong>ejemplos</strong> con el botón «Restaurar ejemplos» o traza con <code>?trazar=1</code>.`;
            } else {
                el.innerHTML = `<i class="fas fa-info-circle"></i> Sin líneas ni estaciones cargadas [POR DEFINIR]. Se cargan desde la lista <strong>LineasBombeo</strong> de SharePoint o se trazan con el modo <code>?trazar=1</code>.`;
            }
        }
    }

    /* Muestra u oculta los marcadores de tajo que tienen umbral propio de
       zoom. Hoy solo aplica al booster de demostración (lod.booster = 14,
       es decir barra de escala de 500 m en Cerrejón). Los tajos de
       operación no entran aquí: no tienen umbral y se ven siempre.

       No se destruye ni se recrea el marcador: solo se añade o se quita del
       grupo, así que el clic, el hover y el estado siguen intactos. */
    function updateTajoLOD(zoom) {
        if (!operationalMapState) return;
        const grupo = operationalMapState.tajoPoints;
        if (!grupo) return;
        const z = Number.isFinite(Number(zoom)) ? Number(zoom) : operationalMapState.map.getZoom();
        (operationalMapState.tajoLabels || []).forEach(marker => {
            if (marker.tajoZoomMinimo == null) return;
            const debeverse = z >= marker.tajoZoomMinimo;
            const esta = grupo.hasLayer(marker);
            if (debeverse && !esta) {
                marker.addTo(grupo);
                /* El DOM del icono se crea al añadirlo: hay que repintar el
                   color de estado, porque refreshTajoStates lo aplica sobre
                   el elemento y este acaba de nacer. El estado se toma del
                   último calculado (refreshTajoStates corre en cada
                   renderLineasOnMap, antes que este LOD). */
                const estadoPrevio = marker.tajoEstado || (marker.tajoDemo === true
                    ? { key: "operativo", label: "Operativo", color: (CONFIG.estadosEstacion.operativo || {}).color || "#30903A" }
                    : worstStateOf([]));
                aplicarEstadoMarcadorTajo(marker, estadoPrevio);
            } else if (!debeverse && esta) {
                grupo.removeLayer(marker);
            }
        });
    }

    function updateOperationalLOD() {
        if (!operationalMapState) return;
        updateEmptyNotice();
        const zoom = operationalMapState.map.getZoom();

        /* Marcadores de tajo con umbral propio (hoy: solo el booster de
           demostración). Se añaden o quitan del grupo según el zoom, sin
           tocar los tajos de operación, que no tienen umbral. */
        updateTajoLOD(zoom);

        /* Los marcadores de NIVEL (Tabaco B1/B2/B3) solo se dibujan a partir
           de ~500 m de escala. Al cruzar ese umbral hay que crearlos o
           quitarlos, asi que se comprueba en cada cambio de zoom. */
        const zoomNiveles = (CONFIG.nivelesTajosOpciones || {}).zoomMinimo;
        const umbralNiveles = zoomNiveles != null ? zoomNiveles : 15;
        const quiereNiveles = zoom >= umbralNiveles;
        if (quiereNiveles !== operationalMapState.nivelesVisibles) {
            operationalMapState.nivelesVisibles = quiereNiveles;
            renderNivelesTajos();
        }

        // Al cruzar el LOD de líneas hay que crearlas/eliminarlas: renderLineasOnMap
        // vuelve a llamar a este método ya con el flag actualizado.
        const showLines = zoom >= CONFIG.mapa.lod.lineas;
        if (showLines !== operationalMapState.lineLodActive) {
            operationalMapState.lineLodActive = showLines;
            renderLineasOnMap();
            renderLineasBase();
            return;
        }
        /* La separacion lateral entre la linea operativa y el trazado del
           plano se mide en pixeles de pantalla: al cambiar de zoom hay que
           recalcularla y repintar las dos capas. */
        if (showLines) {
            const offset = offsetLateralEnMetros();
            const actual = operationalMapState.offsetAplicado || 0;
            /* Tambien hay que repintar cuando cambia el zoom aunque el offset
               relativo varie poco: la separacion ENTRE PISTAS (calculada en
               pixeles) necesita recalcularse en cada nivel. */
            const zoomCambio = operationalMapState.zoomPistasAplicado !== zoom;
            if (zoomCambio || Math.abs(offset - actual) > (actual * 0.12) + 0.5) {
                operationalMapState.offsetAplicado = offset;
                operationalMapState.zoomPistasAplicado = zoom;
                renderLineasOnMap();
                renderLineasBase();
                return;
            }
        }
        const showDetail = zoom >= CONFIG.mapa.lod.niveles;
        // En el detalle del tajo (niveles visibles) el punto de tajo se atenúa.
        operationalMapState.map.getContainer().classList.toggle("mapa-tajo-detalle", showDetail);
        Object.values(operationalMapState.tajoLayersById).forEach(layer => {
            if (showDetail) layer.addTo(operationalMapState.layers.tajoDetalle);
            else operationalMapState.layers.tajoDetalle.removeLayer(layer);
        });
        // Niveles (bancos): visibles solo desde lod.niveles.
        const niveles = operationalMapState.layers.niveles;
        if (showDetail && !operationalMapState.map.hasLayer(niveles)) niveles.addTo(operationalMapState.map);
        else if (!showDetail && operationalMapState.map.hasLayer(niveles)) operationalMapState.map.removeLayer(niveles);
        updateStationLOD(zoom);
        applyMapScale(zoom);
        Object.values(operationalMapState.lineLayerById).forEach(entry => {
            entry.core.setStyle({ opacity: showLines ? .95 : 0 });
            entry.halo.setStyle({ opacity: showLines ? .55 : 0 });
            if (entry.flow) entry.flow.setStyle({ opacity: showLines ? .85 : 0 });
        });
        resolveTajoLabelCollisions();
    }

    /* ---------- Niveles (bancos) aproximados por tajo ---------- */
    /* Centro de los ANILLOS de nivel de un tajo.
       Por defecto es el mismo centro del marcador (tajoCenter). Si en
       CONFIG.mapa.niveles.centros hay una coordenada para ese tajo, se usa
       esa: permite que los aros queden sobre un punto distinto al del
       marcador sin mover el punto, el zoom ni el filtro del mapa. */
    function centroNiveles(tajo, cfg) {
        if (!tajo) return null;
        const centros = (cfg && cfg.centros) || {};
        const propio = centros[tajo.id] || centros[claveTajo(tajo.id)];
        if (propio && propio.lat != null && propio.lng != null) {
            return [Number(propio.lat), Number(propio.lng)];
        }
        return tajoCenter(tajo);
    }

    function buildTajoNiveles() {
        if (!operationalMapState) return;
        const cfg = CONFIG.mapa.niveles || {};
        if (cfg.geojson) { loadNivelesFromGeojson(cfg.geojson); return; }
        const cantidad = Math.max(3, Math.min(5, cfg.cantidad || 4));
        operationalMapState.layers.niveles.clearLayers();
        (CONFIG.tajos || []).forEach(tajo => {
            if (tajo.geometry && tajo.geometry.type === "Polygon") {
                const ring = tajo.geometry.coordinates[0];
                const cx = ring.reduce((sum, p) => sum + p[0], 0) / ring.length;
                const cy = ring.reduce((sum, p) => sum + p[1], 0) / ring.length;
                for (let i = 1; i <= cantidad; i += 1) {
                    const factor = i / (cantidad + 1);
                    const shrunk = ring.map(([lng, lat]) => [cx + (lng - cx) * factor, cy + (lat - cy) * factor]);
                    const nivel = L.polygon(shrunk, { color: "#BEA791", weight: 1, dashArray: "4 4", fill: false, opacity: 0.75 });
                    nivel.bindTooltip(`Nivel ilustrativo ${i} · [DATO DE EJEMPLO]`, { className: "nivel-label", sticky: true });
                    nivel.bindPopup(`<strong>${tajo.nombre}</strong><br>Nivel ilustrativo ${i}<br><span class="tag error">Geometría aproximada</span><br><small>[DATO DE EJEMPLO] Banco aproximado por offset del polígono; reemplazar por curvas reales.</small>`);
                    nivel.addTo(operationalMapState.layers.niveles);
                }
                return;
            }
            // Sin polígono oficial: anillos esquemáticos ilustrativos alrededor
            // de la coordenada del tajo (solo demostración; sin cotas reales).
            const center = centroNiveles(tajo, cfg);
            if (!center) return;
            for (let i = 1; i <= cantidad; i += 1) {
                const nivel = L.circle(center, { radius: i * 150, color: "#BEA791", weight: 1, dashArray: "4 4", fill: false, opacity: 0.55 });
                nivel.bindTooltip(`Nivel ilustrativo ${i} · [DATO DE EJEMPLO]`, { className: "nivel-label", sticky: true });
                nivel.bindPopup(`<strong>${tajo.nombre}</strong><br>Nivel ilustrativo ${i}<br><span class="tag error">Geometría ilustrativa</span><br><small>[DATO DE EJEMPLO] Anillo esquemático de demostración (no es una cota ni un banco real); reemplazar por curvas reales en CONFIG.mapa.niveles.geojson.</small>`);
                nivel.addTo(operationalMapState.layers.niveles);
            }
        });
    }

    /* Carga curvas de nivel reales desde un GeoJSON (CONFIG.mapa.niveles.geojson).
       La ruta se resuelve con APP_ENV: en SharePoint el <base> apunta a /Pages,
       donde no vive data/, así que se usa la ruta absoluta de SiteAssets. */
    function loadNivelesFromGeojson(path) {
        fetch(resourceUrl(path)).then(r => r.json()).then(data => {
            if (!operationalMapState) return;
            operationalMapState.layers.niveles.clearLayers();
            L.geoJSON(data, {
                style: { color: "#BEA791", weight: 1, dashArray: "4 4", fill: false, opacity: 0.85 },
                onEachFeature: (feature, layer) => {
                    const n = (feature.properties && (feature.properties.nivel || feature.properties.name)) || "";
                    layer.bindTooltip(`Nivel ${n} · Geometría aproximada`, { className: "nivel-label", sticky: true });
                }
            }).addTo(operationalMapState.layers.niveles);
        }).catch(() => {
            // Sin curvas reales: se conservan los niveles aproximados ya generados.
        });
    }

    /* Resaltado suave del tajo al pasar el cursor por su punto o su polígono. */
    function setTajoHighlight(tajoId, on) {
        if (!operationalMapState) return;
        const polygon = operationalMapState.tajoLayersById[tajoId];
        if (!polygon) return;
        const detail = operationalMapState.layers.tajoDetalle;
        if (on) {
            polygon.setStyle({ fillOpacity: 0.16 });
            if (!detail.hasLayer(polygon)) detail.addLayer(polygon);
        } else {
            polygon.setStyle({ fillOpacity: 0.04 });
            if (operationalMapState.map.getZoom() < CONFIG.mapa.lod.niveles) detail.removeLayer(polygon);
        }
    }

    /* ---------- Tooltip con VISTA PREVIA de la foto (hover) ----------
       Al pasar el cursor sobre el punto de un tajo o de un nivel aparece un
       globo flotante con su nombre y una foto, SIN hacer clic. Es la forma
       mas rapida de reconocer un tajo en el mapa.

       TIEMPOS (pedido del cliente):
         - Aparece tras `delayMs` de hover sostenido (180 ms). Si el cursor
           solo pasa de largo no se dispara: no parpadea al arrastrar el mapa.
         - Se OCULTA al instante al salir del marcador.
         - Se desvanece solo tras `maxMs` (10 s) aunque el cursor siga encima,
           para no tapar el mapa indefinidamente.

       CARRUSEL INTERNO:
         - Con UNA sola foto se muestra estatica.
         - Con VARIAS, rota automaticamente cada `intervalo` (3 s) mientras el
           globo esta visible. Son dos tiempos independientes: el globo vive
           10 s y dentro de esos 10 s las fotos cambian cada 3 s.

       El globo se ancla al marcador (no sigue al cursor): asi no "huye" si el
       usuario mueve el raton un poco y se puede leer con calma.

       Las fotos se piden a SPApi y se cachean por tajo/nivel: pasar el cursor
       dos veces no vuelve a consultar SharePoint. */
    const HOVER = {
        delayMs: 180,        // retardo antes de mostrar
        /* Vida del globo: 10 s desde que aparece (o hasta que el cursor
           salga, lo que ocurra antes). */
        maxMs: 10000,
        /* Rotacion del carrusel interno: cada 3 s cambia de foto. Es
           independiente de maxMs: el globo vive 10 s y dentro de ese tiempo
           las fotos se van sucediendo cada 3 s. */
        intervalo: 3000,
        cacheFotos: {},      // "tajo:CRS" / "nivel:TABACO|B1" -> [fotos]
        /* Miniaturas que el globo YA PINTO alguna vez. Sirve para saber si
           una miniatura esta en la cache del navegador sin volver a pedirla:
           el panel la usa como relleno instantaneo solo en ese caso. */
        vistas: {},
        timerMostrar: null,
        timerOcultar: null,
        timerCarrusel: null,
        fotos: [],
        indice: 0,
        el: null,            // nodo .mapa-hover-card en el DOM
        claveActiva: null,
        /* Generacion del globo. Se incrementa CADA VEZ que se oculta.
           Motivo: la foto se pide a SharePoint de forma asincrona. Si el
           usuario pasa el cursor y hace clic antes de que llegue la
           respuesta, al resolver la promesa el globo reaparecia sobre el
           panel recien abierto. Cada apertura captura el valor y solo pinta
           si sigue siendo el mismo. */
        epoch: 0
    };

    /* ---------- Carga bajo demanda de las fotos de los paneles ----------
       Cada vez que se abre un panel (tajo, nivel o bomba) se incrementa este
       contador. La promesa de fotos captura el valor al salir y solo pinta
       si sigue siendo el mismo: si el usuario cambia de tajo, nivel o bomba
       mientras cargaba, la respuesta vieja se descarta y no aparece una foto
       que ya no corresponde a la seleccion actual.

       Se usa un contador propio y no `document.contains(contenedor)` porque el
       contenedor puede seguir existiendo (misma ficha) con otra foto dentro. */
    let seleccionFotosSeq = 0;
    function nuevaSeleccionFotos() {
        seleccionFotosSeq += 1;
        return seleccionFotosSeq;
    }

    /* Devuelve la primera foto de un tajo (o [] si no hay). Cachea el
       resultado, incluido el caso "no hay fotos", para no repetir la consulta. */
    function hoverFotoTajo(tajoId) {
        const clave = "tajo:" + claveTajo(tajoId);
        if (HOVER.cacheFotos[clave]) return Promise.resolve(HOVER.cacheFotos[clave]);
        if (!window.SPApi || !SPApi.puedeConsultar || !SPApi.puedeConsultar() || !SPApi.getFotosTajo) {
            HOVER.cacheFotos[clave] = [];
            return Promise.resolve([]);
        }
        return SPApi.getFotosTajo(tajoId)
            .then(fotos => {
                const lista = (fotos && fotos.length) ? fotos : [];
                HOVER.cacheFotos[clave] = lista;
                return lista;
            })
            .catch(() => { HOVER.cacheFotos[clave] = []; return []; });
    }

    /* Primera foto de un nivel. Se prueba la panoramica del banco y, si no
       hay, la del tajo: nunca una foto de bomba (esas viven en las carpetas
       internas y solo salen en la ficha de la bomba). */
    function hoverFotoNivel(tajoId, nivelEtiqueta) {
        /* La carpeta usa el nombre de banco (B1/B2/B3) cuando existe; la
           clave de caché usa la cota, que es única para cualquier tajo. */
        const carpeta = nivelCarpeta(nivelEtiqueta) || nivelClave(nivelEtiqueta);
        const clave = "nivel:" + claveTajo(tajoId) + "|" + nivelClave(nivelEtiqueta);
        if (HOVER.cacheFotos[clave]) return Promise.resolve(HOVER.cacheFotos[clave]);
        if (!window.SPApi || !SPApi.puedeConsultar || !SPApi.puedeConsultar()) {
            HOVER.cacheFotos[clave] = [];
            return Promise.resolve([]);
        }
        const pedirNivel = (SPApi.getFotosNivel && carpeta)
            ? SPApi.getFotosNivel(tajoId, carpeta).catch(() => [])
            : Promise.resolve([]);
        return pedirNivel
            .then(fotos => (fotos && fotos.length) ? fotos : hoverFotoTajo(tajoId))
            .then(fotos => {
                const lista = (fotos && fotos.length) ? fotos : [];
                HOVER.cacheFotos[clave] = lista;
                return lista;
            })
            .catch(() => { HOVER.cacheFotos[clave] = []; return []; });
    }

    /* Contenedor donde debe vivir el globo en este momento.

       En pantalla completa el navegador SOLO pinta el subarbol del elemento
       en fullscreen: un nodo colgado de document.body queda invisible. Por
       eso el destino cambia segun el estado: el elemento en fullscreen si lo
       hay, document.body si no. */
    function contenedorHover() {
        return document.fullscreenElement
            || document.webkitFullscreenElement
            || document.msFullscreenElement
            || document.body;
    }

    /* Crea el contenedor del globo, o lo MUEVE al contenedor correcto.

       BUG CORREGIDO: antes solo se comprobaba `document.contains(el)`. Si el
       globo se habia creado antes de entrar a pantalla completa, seguia
       existiendo (dentro de body) y se reutilizaba tal cual: en fullscreen
       el navegador no pinta body, asi que el tooltip desaparecia. Ahora se
       compara el PADRE real con el contenedor que toca y, si no coinciden,
       el nodo se mueve. */
    function asegurarHoverCard() {
        const destino = contenedorHover();

        if (HOVER.el) {
            if (HOVER.el.parentNode !== destino) {
                /* Se mueve (appendChild lo reubica) al contenedor correcto. */
                destino.appendChild(HOVER.el);
            }
            return HOVER.el;
        }

        const el = document.createElement("div");
        el.className = "mapa-hover-card";
        el.setAttribute("aria-hidden", "true");
        el.innerHTML = `<div class="mhc-foto"><img alt="" loading="lazy"></div>
            <div class="mhc-texto">
                <b class="mhc-titulo"></b>
                <span class="mhc-sub"></span>
                <span class="mhc-contador"></span>
            </div>`;
        destino.appendChild(el);
        HOVER.el = el;
        return el;
    }

    /* Pinta una foto concreta del carrusel interno. */
    function pintarFotoHover(indice) {
        if (!HOVER.el) return;
        const fotos = HOVER.fotos || [];
        if (!fotos.length) return;
        const i = ((indice % fotos.length) + fotos.length) % fotos.length;
        HOVER.indice = i;
        const foto = fotos[i];
        const img = HOVER.el.querySelector("img");
        const contador = HOVER.el.querySelector(".mhc-contador");
        if (img && foto) {
            /* MINIATURA, no el original: el globo mide 286x182 px, asi que
               resolution=0 (300 px) es suficiente y pesa una fraccion. Si la
               miniatura no se puede generar, se cae al original UNA vez para
               que el globo nunca quede en blanco. */
            const mini = foto.thumbnailUrl || foto.previewUrl || foto.url;
            /* Se anota la miniatura mostrada: si el usuario hace clic para
               abrir el panel, esa misma imagen ya esta en la cache del
               navegador y el panel la puede usar como relleno instantaneo
               sin pedirla de nuevo (ver `cargarSlide`). */
            if (mini) HOVER.vistas[mini] = true;
            img.onerror = () => {
                img.onerror = null;
                if (foto.url && img.src !== foto.url) img.src = foto.url;
            };
            img.src = mini;
            img.alt = foto.titulo || foto.nombre || "";
        }
        /* Contador solo cuando hay mas de una foto. */
        if (contador) {
            contador.textContent = fotos.length > 1
                ? (i + 1) + " / " + fotos.length
                : "";
        }
    }

    /* Muestra el globo junto al marcador.

       `fotos` es el array completo: si tiene mas de una imagen se activa el
       carrusel interno (10 s por foto); con una sola se muestra estatica. */
    function pintarHoverCard(marker, titulo, subtitulo, fotos) {
        const el = asegurarHoverCard();
        const lista = Array.isArray(fotos) ? fotos : [];
        const cajaFoto = el.querySelector(".mhc-foto");
        el.querySelector(".mhc-titulo").textContent = titulo || "";
        el.querySelector(".mhc-sub").textContent = subtitulo || "";

        HOVER.fotos = lista;
        HOVER.indice = 0;
        if (HOVER.timerCarrusel) { window.clearInterval(HOVER.timerCarrusel); HOVER.timerCarrusel = null; }

        if (lista.length) {
            cajaFoto.style.display = "";
            pintarFotoHover(0);
            /* Rotacion automatica SOLO si hay mas de una foto. */
            if (lista.length > 1) {
                HOVER.timerCarrusel = window.setInterval(() => {
                    pintarFotoHover(HOVER.indice + 1);
                }, HOVER.intervalo);
            }
        } else {
            const img = el.querySelector("img");
            if (img) img.removeAttribute("src");
            cajaFoto.style.display = "none";
            const contador = el.querySelector(".mhc-contador");
            if (contador) contador.textContent = "";
        }

        /* Posicion: encima del marcador y centrado; se corrige si se sale
           de la ventana para que nunca quede cortado. */
        const r = marker.getElement ? marker.getElement().getBoundingClientRect() : null;
        if (!r) return;
        el.classList.add("is-visible");
        el.setAttribute("aria-hidden", "false");

        const ancho = el.offsetWidth || 286;
        const alto = el.offsetHeight || 250;
        let x = r.left + r.width / 2 - ancho / 2;
        let y = r.top - alto - 12;
        if (y < 8) y = r.bottom + 12;                       // no cabe arriba: va abajo
        x = Math.max(8, Math.min(x, window.innerWidth - ancho - 8));
        el.style.left = x + "px";
        el.style.top = y + "px";
    }

    function ocultarHoverCard() {
        if (HOVER.timerMostrar) { window.clearTimeout(HOVER.timerMostrar); HOVER.timerMostrar = null; }
        if (HOVER.timerOcultar) { window.clearTimeout(HOVER.timerOcultar); HOVER.timerOcultar = null; }
        if (HOVER.timerCarrusel) { window.clearInterval(HOVER.timerCarrusel); HOVER.timerCarrusel = null; }
        HOVER.claveActiva = null;
        HOVER.fotos = [];
        HOVER.indice = 0;
        /* Corta las aperturas pendientes: cualquier promesa de fotos que
           todavia este en vuelo vera un epoch distinto y no pintara nada. */
        HOVER.epoch += 1;
        if (!HOVER.el) return;
        HOVER.el.classList.remove("is-visible");
        HOVER.el.setAttribute("aria-hidden", "true");
    }

    /* Engancha el hover a un marcador de tajo o de nivel.

       opciones: { clave, titulo, subtitulo, fotos:() => Promise<[foto]> } */
    function engancharHoverPreview(marker, opciones) {
        const opts = opciones || {};
        marker.on("mouseover", () => {
            if (HOVER.claveActiva === opts.clave) return;              // ya visible
            if (HOVER.timerMostrar) window.clearTimeout(HOVER.timerMostrar);
            if (HOVER.timerOcultar) { window.clearTimeout(HOVER.timerOcultar); HOVER.timerOcultar = null; }

            /* Generacion vigente al pasar el cursor. Si algo cierra el globo
               mientras se piden las fotos, este numero deja de coincidir. */
            const epochApertura = HOVER.epoch;

            /* Retardo: si el cursor solo cruza el marcador no se muestra nada. */
            HOVER.timerMostrar = window.setTimeout(() => {
                HOVER.timerMostrar = null;
                if (epochApertura !== HOVER.epoch) return;             // cerrado mientras esperaba
                if (!operationalMapState || !document.contains(marker.getElement && marker.getElement())) return;
                const pedir = typeof opts.fotos === "function" ? opts.fotos() : Promise.resolve([]);
                pedir.then(fotos => {
                    /* La foto puede tardar mas que el clic: si el globo se
                       cerro (o se abrio el panel) mientras cargaba, NO se
                       vuelve a mostrar. */
                    if (epochApertura !== HOVER.epoch) return;
                    const lista = (fotos && fotos.length) ? fotos : [];
                    if (!lista.length) return;                          // sin foto: no se muestra
                    HOVER.claveActiva = opts.clave;
                    pintarHoverCard(marker, opts.titulo, opts.subtitulo, lista);
                    /* Vida del globo: SIEMPRE `maxMs` (10 s), tenga una foto
                       o varias. El carrusel interno rota cada `intervalo`
                       (3 s) dentro de esos 10 s. */
                    HOVER.timerOcultar = window.setTimeout(() => {
                        HOVER.timerOcultar = null;
                        ocultarHoverCard();
                    }, HOVER.maxMs);
                }).catch(() => { /* sin foto: no se muestra nada */ });
            }, HOVER.delayMs);
        });

        marker.on("mouseout", () => {
            /* Al salir se oculta AL INSTANTE, sin esperas. */
            ocultarHoverCard();
        });

        /* CLIC = el usuario ya eligio. El globo se cancela AQUI, antes de que
           el panel empiece a pedir sus fotos, y `ocultarHoverCard` sube el
           epoch: cualquier consulta de fotos del globo que siga en vuelo se
           descarta al responder y NO compite con la foto del panel.

           Antes solo se cerraba el globo, pero la peticion de la panoramica
           ya habia salido (mouseover + 180 ms) y bloqueaba uno de los pocos
           huecos de conexion justo cuando el panel necesitaba el suyo. */
        marker.on("mousedown", ocultarHoverCard);
        marker.on("click", ocultarHoverCard);
    }

    function tajoPriorityScore(marker) {
        const priority = { "no-disponible": 3, "fuera-servicio": 3, "alerta": 2, "mantenimiento": 2, "disponible": 1, "operativo": 1 };
        return priority[(marker.tajoEstado || {}).key] || 0;
    }

    function rectsOverlap(a, b) {
        return !(a.x2 <= b.x1 || a.x1 >= b.x2 || a.y2 <= b.y1 || a.y1 >= b.y2);
    }

    function labelTransform(dir, offset) {
        switch (dir) {
            case "left":   return `translate(calc(-100% - ${offset}px), -50%)`;
            case "top":    return `translate(-50%, calc(-100% - ${offset}px))`;
            case "bottom": return `translate(-50%, ${offset}px)`;
            default:       return `translate(${offset}px, -50%)`;
        }
    }

    /* Colisiones de etiquetas de tajo: prueba derecha/izquierda/arriba/abajo y,
       si ninguna cabe, oculta solo la etiqueta (el punto permanece visible). */
    function resolveTajoLabelCollisions() {
        if (!operationalMapState || !operationalMapState.tajoLabels) return;
        const map = operationalMapState.map;
        const orden = CONFIG.mapa.prioridadTajos || [];
        const ordered = operationalMapState.tajoLabels.slice().sort((a, b) => {
            const diff = tajoPriorityScore(b) - tajoPriorityScore(a);
            if (diff !== 0) return diff;
            const ia = orden.indexOf(a.tajoId);
            const ib = orden.indexOf(b.tajoId);
            return (ia < 0 ? 999 : ia) - (ib < 0 ? 999 : ib);
        });
        const placed = [];
        const OFFSET = 14;
        ordered.forEach(marker => {
            /* Un marcador con umbral de zoom que no está en el mapa tampoco
               debe reservar espacio con su etiqueta: sin este filtro, el
               booster oculto seguía "tapando" etiquetas de tajos visibles. */
            if (marker.tajoZoomMinimo != null && !map.hasLayer(marker)) return;
            const el = marker.getElement();
            if (!el) return;
            const labelEl = el.querySelector("b");
            if (!labelEl) return;
            labelEl.style.display = "";
            const pt = map.latLngToContainerPoint(marker.getLatLng());
            const w = labelEl.offsetWidth || Math.max(34, (marker.tajoNombre || "").length * 7);
            const h = labelEl.offsetHeight || 16;
            const candidates = [
                { dir: "right",  rect: { x1: pt.x + OFFSET, y1: pt.y - h / 2, x2: pt.x + OFFSET + w, y2: pt.y + h / 2 } },
                { dir: "left",   rect: { x1: pt.x - OFFSET - w, y1: pt.y - h / 2, x2: pt.x - OFFSET, y2: pt.y + h / 2 } },
                { dir: "top",    rect: { x1: pt.x - w / 2, y1: pt.y - OFFSET - h, x2: pt.x + w / 2, y2: pt.y - OFFSET } },
                { dir: "bottom", rect: { x1: pt.x - w / 2, y1: pt.y + OFFSET, x2: pt.x + w / 2, y2: pt.y + OFFSET + h } }
            ];
            // Evita además tapar el punto de otro tajo (solo los que se ven).
            const dots = ordered
                .filter(m => m.tajoZoomMinimo == null || map.hasLayer(m))
                .map(m => map.latLngToContainerPoint(m.getLatLng()));
            const fits = candidates.find(c =>
                !placed.some(r => rectsOverlap(c.rect, r)) &&
                !dots.some(p => p.x > c.rect.x1 - 6 && p.x < c.rect.x2 + 6 && p.y > c.rect.y1 - 6 && p.y < c.rect.y2 + 6)
            );
            if (fits) {
                placed.push(fits.rect);
                labelEl.style.transform = labelTransform(fits.dir, OFFSET);
                labelEl.style.display = "";
            } else {
                labelEl.style.display = "none";
            }
        });
    }

    /* Lineas visibles en el mapa.
       El filtro de TAJO no oculta nada (solo navega). El filtro de ESTADO si
       reduce el universo: se queda con las pistas cuyo estado normalizado
       coincide. "disponible" (vocabulario de linea) se normaliza a
       "operativo", asi que el boton Operativo tambien encuentra esas lineas. */
    function getFilteredLines() {
        if (!operationalMapState) return [];
        const todas = operationalMapState.lines.slice();
        if (!estadoFiltroActivo()) return todas;
        return todas.filter(l => pasaFiltroEstado(l && l.estado));
    }

    /* Nombre historico: devuelve exactamente lo mismo que getFilteredLines().
       Se conserva para no tocar los llamadores existentes. */
    function getLineasParaDibujar() {
        return getFilteredLines();
    }

    /* ¿Esta linea es una de las pistas declaradas en CONFIG.geometria.corredores? */
    function esPistaDeCorredor(lineId) {
        const corredores = (CONFIG.geometria && CONFIG.geometria.corredores) || [];
        for (let i = 0; i < corredores.length; i++) {
            if (corredores[i].lineas.indexOf(lineId) !== -1) return true;
        }
        return false;
    }

    /* Recupera el color del punto de cada tajo.
       IMPORTANTE: usa SIEMPRE el universo completo, NO el filtrado. El punto
       del tajo es referencia de navegacion y su color debe reflejar el estado
       real del tajo; si se usara el universo filtrado, al filtrar por
       "Operativo" todos los tajos con bombas standby quedarian en rojo. */
    /* Pinta el estado de UN marcador de tajo sobre su icono ya creado en el
       DOM. Se separó de refreshTajoStates porque updateTajoLOD necesita
       repintar el icono justo después de añadir un marcador oculto (el
       elemento nace vacío y sin color). */
    function aplicarEstadoMarcadorTajo(marker, state) {
        if (!marker) return;
        const el = marker.getElement();
        if (!el) return;
        if (marker.tajoDemo === true) {
            el.classList.remove("tajo-falla", "tajo-alerta");
            const dotDemo = el.querySelector(".booster-dot");
            if (dotDemo) dotDemo.style.setProperty("--booster-color", state.color);
            return;
        }
        el.classList.toggle("tajo-falla", state.key === "down");
        el.classList.toggle("tajo-alerta", state.key === "standby");
        const dot = el.querySelector(".tajo-dot");
        if (dot) dot.style.setProperty("--tajo-color", state.color);
    }

    function refreshTajoStates() {
        if (!operationalMapState) return;
        const lines = operationalMapState.lines || [];
        const stations = operationalMapState.stations || [];
        operationalMapState.tajoLabels.forEach(marker => {
            /* El tajo de DEMOSTRACIÓN no tiene líneas ni estaciones asociadas,
               así que `worstStateOf([])` lo dejaría en DOWN y el punto
               parpadearía en rojo como si el equipo estuviera caído. Su
               estado es simulado: se fija en operativo y no se toca. */
            const tajo = (CONFIG.tajos || []).find(t => t.id === marker.tajoId);
            if (tajo && tajo.demo === true) {
                const demoState = { key: "operativo", label: "Operativo", color: (CONFIG.estadosEstacion.operativo || {}).color || "#30903A" };
                marker.tajoEstado = demoState;
                aplicarEstadoMarcadorTajo(marker, demoState);
                return;
            }
            const states = lines.filter(l => claveTajo(l.tajo) === claveTajo(marker.tajoId)).map(l => l.estado)
                .concat(stations.filter(s => claveTajo(s.tajoId) === claveTajo(marker.tajoId)).map(s => s.estado));
            /* worstStateOf ya normaliza los estados heredados y devuelve
               DOWN cuando no hay nada registrado, asi que el marcador nunca
               se queda gris: siempre verde, amarillo o rojo. */
            const state = worstStateOf(states);
            marker.tajoEstado = state;
            aplicarEstadoMarcadorTajo(marker, state);
        });
    }

    /* Bombas que pertenecen a una línea.
       Normalmente basta con `LineaId === line.id`. Pero un equipo puede estar
       declarado en un RECORRIDO sin tener ese LineaId:
         · EWP L4 reutiliza 5000284/5000283, que conservan su LineaId anterior
           (EWP-RET-2 / EWP-RET-1) para no vaciar esas líneas.
         · EWP L6 comparte la 231 con L5, y una bomba solo puede tener un
           LineaId; se resuelve por la referencia del recorrido.
       `recorridoDeLinea` ya declara qué bombas impulsan cada línea, así que se
       usa como fuente complementaria: nunca se duplica un equipo (se filtra
       por `id`) y el orden es el del recorrido. */
    function estacionesDeLinea(line, stations) {
        const lista = (stations || []).filter(s => s.lineaId === line.id).slice();
        const ref = recorridoDeLinea(line.id);
        if (!ref || !ref.recorrido) {
            return lista.sort((a, b) => (a.posicionM || 0) - (b.posicionM || 0));
        }
        const declaradas = ((ref.recorrido.bombas || []).filter(b => b.linea === line.id));
        if (!declaradas.length) {
            return lista.sort((a, b) => (a.posicionM || 0) - (b.posicionM || 0));
        }
        const presentes = {};
        lista.forEach(s => { presentes[s.id] = true; });
        const extra = [];
        declaradas.forEach(b => {
            const st = (stations || []).find(s => coincideCodigoBomba(s, b.codigo));
            if (!st || presentes[st.id]) return;
            presentes[st.id] = true;
            extra.push(st);
        });
        return lista.concat(extra).sort((a, b) => (a.posicionM || 0) - (b.posicionM || 0));
    }

    /* Panel en árbol: tajo > línea > estaciones (colapsable). */
    /* Panel de ESTRUCTURA: Área → Tajo → Línea completa → Bombas.
       La unidad es la LÍNEA COMPLETA (CONFIG.lineasCompletas), no la pista ni
       el tramo: Tabaco son 3 líneas aunque tenga 9 tramos, y EWP L5/L6 es UN
       conjunto con 4 bombas únicas. Las bombas se resuelven por posición, así
       reemplazar un equipo no cambia la identidad ni la cantidad de líneas. */
    function renderMapTree() {
        const list = document.getElementById("mapa-line-list");
        if (!list || !operationalMapState) return;

        const tajoFilter = (document.getElementById("mapa-tajo-filter") || {}).value || "";
        const cfg = (window.CONFIG && CONFIG.reporte) || {};
        const areas = cfg.areas || [];
        const sinClasificar = cfg.areaSinClasificar || "Por clasificar";

        /* 1. Líneas completas con sus equipos vigentes resueltos. */
        const lineas = (window.ReporteBombeo && typeof ReporteBombeo.lineasCompletas === "function")
            ? ReporteBombeo.lineasCompletas()
            : [];

        /* 2. Agrupar: área → tajo → líneas. */
        const porArea = new Map();
        lineas.forEach(l => {
            if (tajoFilter && l.tajoOrigen !== tajoFilter) return;
            const claveArea = l.areaId || "SIN";
            if (!porArea.has(claveArea)) porArea.set(claveArea, { nombre: l.area, tajos: new Map() });
            const a = porArea.get(claveArea);
            if (!a.tajos.has(l.tajoOrigen)) a.tajos.set(l.tajoOrigen, { nombre: l.tajo, lineas: [] });
            a.tajos.get(l.tajoOrigen).lineas.push(l);
        });

        const colorDe = clave => (CONFIG.estadosEstacion[clave] || {}).color || "#b9c2c9";
        /* Estado representativo de un grupo. Se resuelve con un mapa propio y
           NO con `worstStateOf`: ese helper avisa por consola ante cualquier
           valor no reconocido, y «sin estado» es un valor VÁLIDO del reporte
           (una línea sin información no es un dato corrupto). */
        const prioridad = ["down", "en proceso", "standby", "operativo", "sin estado"];
        const peorDe = claves => {
            const lista = (claves || []).filter(Boolean);
            for (const p of prioridad) {
                if (lista.indexOf(p) !== -1) return p;
            }
            return lista[0] || "sin estado";
        };

        /* Nodo de una LÍNEA COMPLETA: estado + etiqueta + nº de bombas. */
        const lineaNodeHtml = l => {
            const color = colorDe(l.estado);
            const bombas = l.equipos || [];
            const etiquetaConteo = bombas.length === 1 ? "1 bomba" : bombas.length + " bombas";
            const compartidas = (l.bombasCompartidas || []).length;
            const nota = l.conjunto
                ? `${etiquetaConteo} · ${(l.entradas || []).length} entradas + ${compartidas} compartidas`
                : etiquetaConteo;

            const bombasHtml = bombas.map(b => {
                const bc = colorDe(b.estadoNorm);
                const marca = b.compartida ? ' <small class="is-compartida">compartida</small>' : "";
                return `<button class="mapa-tree-leaf" type="button" data-station="${escaparAtributo(b.codigo)}">
                    <span class="line-state-dot" style="background:${bc}"></span>
                    <span>${escaparAtributo(b.codigo)}</span>
                    <small>${escaparAtributo(b.nivel || "")}</small>${marca}
                </button>`;
            }).join("");

            return `<div class="mapa-tree-node">
                <button class="mapa-tree-toggle" type="button" data-toggle="linea:${escaparAtributo(l.id)}"
                        data-linea-completa="${escaparAtributo(l.id)}">
                    <span class="line-state-dot" style="background:${color}"></span>
                    <span>${escaparAtributo(l.nombre)}</span>
                    <small>${escaparAtributo(nota)}</small>
                    <i class="fas fa-chevron-right mapa-tree-caret" aria-hidden="true"></i>
                </button>
                <div class="mapa-tree-children">
                    ${bombasHtml || `<div class="mapa-empty">Sin bombas asignadas.</div>`}
                </div>
            </div>`;
        };

        /* Árbol: por área, sus tajos y dentro sus líneas. */
        let html = "";
        areas.forEach(area => {
            const grupo = porArea.get(area.id);
            if (!grupo) return;
            const tajos = Array.from(grupo.tajos.entries())
                .sort((a, b) => a[1].nombre.localeCompare(b[1].nombre, "es", { sensitivity: "base" }));

            const todasClaves = [];
            tajos.forEach(([, t]) => t.lineas.forEach(l => todasClaves.push(l.estado)));
            const colorArea = colorDe(peorDe(todasClaves));
            const nLineas = tajos.reduce((n, [, t]) => n + t.lineas.length, 0);

            const tajosHtml = tajos.map(([tajoId, t]) => {
                const colorTajo = colorDe(peorDe(t.lineas.map(l => l.estado)));
                const n = t.lineas.length;
                return `<div class="mapa-tree-node">
                    <button class="mapa-tree-toggle" type="button" data-toggle="tajo:${escaparAtributo(tajoId)}">
                        <span class="line-state-dot" style="background:${colorTajo}"></span>
                        <span>${escaparAtributo(t.nombre)}</span>
                        <small>${n === 1 ? "1 línea" : n + " líneas"}</small>
                        <i class="fas fa-chevron-right mapa-tree-caret" aria-hidden="true"></i>
                    </button>
                    <div class="mapa-tree-children">
                        ${t.lineas.map(lineaNodeHtml).join("")}
                    </div>
                </div>`;
            }).join("");

            html += `<div class="mapa-tree-node">
                <button class="mapa-tree-toggle" type="button" data-toggle="area:${escaparAtributo(area.id)}">
                    <span class="line-state-dot" style="background:${colorArea}"></span>
                    <strong>${escaparAtributo(grupo.nombre)}</strong>
                    <small>${nLineas === 1 ? "1 línea" : nLineas + " líneas"}</small>
                    <i class="fas fa-chevron-right mapa-tree-caret" aria-hidden="true"></i>
                </button>
                <div class="mapa-tree-children">${tajosHtml}</div>
            </div>`;
        });

        /* Tajo cuya línea no cae en ninguna área configurada. */
        const huerfanas = porArea.get("SIN");
        if (huerfanas) {
            const tajosHtml = Array.from(huerfanas.tajos.entries()).map(([tajoId, t]) =>
                `<div class="mapa-tree-node">
                    <button class="mapa-tree-toggle" type="button" data-toggle="tajo:${escaparAtributo(tajoId)}">
                        <span class="line-state-dot" style="background:${colorDe(peorDe(t.lineas.map(l => l.estado)))}"></span>
                        <span>${escaparAtributo(t.nombre)}</span>
                        <small>${t.lineas.length} líneas</small>
                        <i class="fas fa-chevron-right mapa-tree-caret" aria-hidden="true"></i>
                    </button>
                    <div class="mapa-tree-children">${t.lineas.map(lineaNodeHtml).join("")}</div>
                </div>`).join("");
            html += `<div class="mapa-tree-node">
                <button class="mapa-tree-toggle" type="button" data-toggle="area:SIN">
                    <span class="line-state-dot" style="background:#b9c2c9"></span>
                    <strong>${escaparAtributo(sinClasificar)}</strong>
                    <i class="fas fa-chevron-right mapa-tree-caret" aria-hidden="true"></i>
                </button>
                <div class="mapa-tree-children">${tajosHtml}</div>
            </div>`;
        }

        list.innerHTML = html || `<div class="mapa-empty">No hay líneas con estos filtros.</div>`;

        /* Interacción: expandir, seleccionar línea completa y abrir bomba. */
        list.querySelectorAll("[data-toggle]").forEach(btn => {
            btn.addEventListener("click", () => {
                const kind = (btn.dataset.toggle || "").split(":")[0];
                if (kind === "linea") {
                    /* Seleccionar una LÍNEA COMPLETA resalta su recorrido; en
                       un conjunto abre el resumen con la unión dibujada. */
                    const idLinea = btn.dataset.lineaCompleta;
                    seleccionarLineaCompleta(idLinea);
                    return;
                }
                const node = btn.closest(".mapa-tree-node");
                if (node) node.classList.toggle("open");
            });
        });
        list.querySelectorAll("[data-station]").forEach(btn => {
            btn.addEventListener("click", () => {
                const id = btn.getAttribute("data-station");
                if (id) {
                    if (operationalMapState.setDrawerOpen) operationalMapState.setDrawerOpen(false);
                    showEstacion(id);
                }
            });
        });
    }

    /* Resalta en el mapa el recorrido completo de una línea y abre su ficha.
       Para el conjunto L5/L6 se resaltan las dos entradas y la continuación. */
    function seleccionarLineaCompleta(idLinea) {
        if (!operationalMapState) return;
        const defs = (window.CONFIG && CONFIG.lineasCompletas) || [];
        const def = defs.find(d => d.id === idLinea);
        if (!def) return;

        /* Tramos que componen el recorrido completo (entradas + compartidos). */
        const tramos = [];
        (def.tramos || []).forEach(t => tramos.push(t));
        (def.entradas || []).forEach(e => (e.tramos || []).forEach(t => tramos.push(t)));
        (def.tramosCompartidos || []).forEach(t => tramos.push(t));
        const unicos = Array.from(new Set(tramos));

        if (operationalMapState.setDrawerOpen) operationalMapState.setDrawerOpen(false);

        /* Se abre la ficha del conjunto si lo tiene; si no, la del primer tramo. */
        const idApertura = def.conjunto
            ? (unicos[0] || def.tramos[0])
            : (def.tramos && def.tramos[0]);
        if (idApertura && typeof showLinea === "function") showLinea(idApertura);

        /* El resto de tramos se resaltan sobre el mapa sin mover la cámara. */
        resaltarTramosEnMapa(unicos);
    }

    /* Aplica un resaltado temporal a los trazados indicados. */
    function resaltarTramosEnMapa(idsTramos) {
        if (!operationalMapState || !operationalMapState.lineLayerById) return;
        const previos = operationalMapState.__resaltados || [];
        previos.forEach(entry => {
            if (entry && entry.core && entry.core.setStyle) {
                entry.core.setStyle({ weight: entry.pesoPrevio, opacity: entry.opacidadPrevia });
            }
        });
        const nuevos = [];
        (idsTramos || []).forEach(id => {
            const entry = operationalMapState.lineLayerById[id];
            if (!entry || !entry.core || !entry.core.setStyle) return;
            nuevos.push({ core: entry.core, pesoPrevio: 5, opacidadPrevia: 1 });
            entry.core.setStyle({ weight: 9, opacity: 1 });
            if (entry.core.bringToFront) entry.core.bringToFront();
        });
        operationalMapState.__resaltados = nuevos;
    }

    function renderMapLeyenda() {
        const el = document.getElementById("mapa-leyenda");
        if (!el) return;
        const estilos = (CONFIG.geometria && CONFIG.geometria.estilo) || {};
        const paleta = CONFIG.temaEstados || {};
        const etiquetaEp = (CONFIG.estadosEtiquetas && CONFIG.estadosEtiquetas.enProceso) || "En proceso";

        /* Una sola línea: punto de color + nombre. Sin textos entre paréntesis.
           Se usa el color de RELLENO de cada estado (el mismo de la barra),
           para que la leyenda coincida con las tarjetas. */
        const items = [
            { label: "Operativo", color: (paleta.operativo || {}).relleno || "#2E9B5C" },
            { label: "Standby", color: (paleta.standby || {}).relleno || "#E0A41A" },
            { label: "Down", color: (paleta.down || {}).relleno || "#D4483A" },
            { label: etiquetaEp, color: (paleta.enProceso || {}).relleno || "#8793A0" }
        ];
        const estados = items.map(i =>
            `<span class="bm-leyenda-item"><span class="bm-leyenda-dot" style="background:${i.color}"></span>${i.label}</span>`
        ).join("");

        /* Trazado de referencia del plano CAD: línea discontinua. */
        const referencia = `<span class="bm-leyenda-item">
            <span class="bm-leyenda-linea" style="background-image:repeating-linear-gradient(90deg,${estilos.color || "#BEA791"} 0 5px,transparent 5px 10px)"></span>
            Trazado de referencia (plano)</span>`;

        el.innerHTML = estados + referencia;
    }

    /* ================================================================
       BOOSTER EWP · DEMOSTRACIÓN
       ================================================================

       QUÉ ES
       Una demostración de indicadores de mantenimiento sobre un equipo
       booster ficticio ubicado cerca de EWP. El objetivo es validar la
       PRESENTACIÓN antes de conectar la fuente real.

       AISLAMIENTO (requisito, no detalle)
       El booster NO vive en operationalMapState.stations. Tiene su propia
       capa (`layers.boosterDemo`) y su propio panel. Por eso:
         - no entra en el clustering de estaciones,
         - no lo tocan los filtros de tajo ni de estado,
         - no suma en los contadores ni en los KPI del mapa,
         - no aparece en el árbol ni en la leyenda de estaciones.
       Los datos vienen de js/booster-inspeccion.js (window.BOOSTER_INSPECCION),
       el informe real del equipo.
       es el único lugar donde hay cifras simuladas.

       GRÁFICAS
       La ficha del booster documentado: resumen de inspección, calificación
       por componente, intervenciones recomendadas y mediciones de espesor.
       Los medidores de la antigua demostración ya no existen.
       ================================================================ */

    /* Instancias de Chart.js del panel del booster. Clave = id del canvas. */
    const boosterGraficas = {};

    /* Tooltips flotantes de rangos vivos. Cada entrada guarda la burbuja, el
       elemento que la abre y la función que retira sus listeners, para poder
       desmontarlos sin dejar basura en el documento. */
    let boosterTippsVivos = [];

    /* Retira las burbujas flotantes y sus listeners. Se llama al destruir las
       gráficas y al cerrar la ficha: sin esto, cada apertura del booster
       dejaría un nodo huérfano en el `body`. */
    function destruirBoosterTooltips() {
        boosterTippsVivos.forEach(t => {
            try { t.desmontar(); } catch (e) { /* ya no existe */ }
        });
        boosterTippsVivos = [];
    }

    /* Libera las instancias vivas del booster. Se llama al cerrar la hoja
       y al volver a montar el panel: si no, Chart.js deja el listener de
       resize apuntando a un canvas que ya no está en el documento. */
    function destruirBoosterGraficas() {
        Object.keys(boosterGraficas).forEach(k => {
            try { boosterGraficas[k].destroy(); } catch (e) { /* ya no existe */ }
            delete boosterGraficas[k];
        });
        destruirBoosterTooltips();
    }

    /* ¿Está disponible el conjunto de datos del booster? Si el archivo no
       se cargó, el mapa sigue funcionando y simplemente no se pinta.

       Se aceptan DOS orígenes:
         window.BOOSTER_INSPECCION -> informe real (vigente)
         window.BOOSTER_DEMO       -> demostración antigua (obsoleto)
       El de inspección tiene prioridad. */
    function boosterDemoDatos() {
        const insp = window.BOOSTER_INSPECCION;
        if (insp && insp.equipo && Number.isFinite(insp.equipo.lat) && Number.isFinite(insp.equipo.lng)) {
            return insp;
        }
        const d = window.BOOSTER_DEMO;
        if (!d || d.demo !== true || !d.equipo) return null;
        if (!Number.isFinite(d.equipo.lat) || !Number.isFinite(d.equipo.lng)) return null;
        return d;
    }

    /* ¿Los datos vienen del informe de inspección? */
    function boosterEsInspeccion(datos) {
        return !!datos && datos.origen === "informe-inspeccion";
    }

    /* ---------- Icono del tajo del BOOSTER ----------
       El booster es un tajo más de CONFIG.tajos, así que lo dibuja el
       mismo render que el resto (renderTajosEnMapa). Lo único que cambia
       es el icono: un marcador de equipo con la referencia documental.
       Ya NO lleva la etiqueta «Demo»: el dato viene de un informe real.

       `iconAnchor: [16, 16]` e `iconSize: [32, 32]` son los mismos del
       marcador normal: el punto queda exactamente sobre la coordenada. */
    function iconoTajoDemo() {
        const estado = (CONFIG.estadosEstacion || {}).operativo || { color: "#00649E" };
        const insp = window.BOOSTER_INSPECCION;
        const etiqueta = insp && insp.equipo ? insp.equipo.nombre : "Booster EWP";
        return L.divIcon({
            className: "leaflet-tajo-icon leaflet-booster-icon",
            html: `<span class="booster-dot" style="--booster-color:${estado.color}"><i class="fas fa-compress-arrows-alt"></i></span>
                   <b class="booster-label">${escaparAtributo(etiqueta)}</b>`,
            iconSize: [32, 32],
            iconAnchor: [16, 16]
        });
    }

    /* ---------- Marcador del booster ----------
       Ya NO se dibuja aparte: el booster vive en CONFIG.tajos y lo pinta
       renderTajosEnMapa como cualquier otro tajo. Esta función solo
       limpia la capa antigua para que no quede un marcador duplicado si
       la página venía de una versión anterior. */
    function renderBoosterDemo() {
        if (!operationalMapState || !operationalMapState.layers.boosterDemo) return;
        operationalMapState.layers.boosterDemo.clearLayers();
    }

    /* Formato de miles con punto, como se escribe en Colombia. */
    function formatoMiles(n) {
        const num = Number(n);
        if (!Number.isFinite(num)) return "--";
        return String(Math.round(num)).replace(/\B(?=(\d{3})+(?!\d))/g, ".");
    }

    /* Fecha ISO -> "6 nov 2026" (legible, sin depender del locale). */
    function fechaLarga(iso) {
        const f = fechaDeIso(iso);
        if (!f) return iso || "[FECHA]";
        return `${f.getUTCDate()} ${MESES_CORTOS[f.getUTCMonth()]} ${f.getUTCFullYear()}`;
    }

    /* Número con dos decimales y coma decimal, como en la captura. */
    function decimalComa(n, dec) {
        const num = Number(n);
        if (!Number.isFinite(num)) return "--";
        return num.toFixed(dec == null ? 2 : dec).replace(".", ",");
    }

    /* ---------- Color por rangos ----------
       Devuelve el color del PRIMER rango cuyo `hasta` alcanza el valor. Un
       rango con `hasta: null` (o no numérico) es el ABIERTO: recoge todo lo
       que supere al anterior.

       Los límites son INCLUSIVOS por arriba, tal como se especificaron para
       el backlog: ≤ 2, > 2 y ≤ 3, > 3 y ≤ 6, > 6. Por eso 2 cae en el primer
       rango y 2,1 en el segundo.

       Los rangos y los colores llegan de `CONFIG`: aquí no hay umbrales
       escritos a mano, así que el tooltip no puede contradecir al arco. */
    function colorPorRangos(valor, rangos, porDefecto) {
        const colorBase = porDefecto || "#00649E";
        if (!Array.isArray(rangos) || !rangos.length) return colorBase;
        const n = Number(valor);
        if (!Number.isFinite(n)) return colorBase;
        for (let i = 0; i < rangos.length; i += 1) {
            const r = rangos[i] || {};
            const hasta = (r.hasta === null || r.hasta === undefined) ? NaN : Number(r.hasta);
            if (!Number.isFinite(hasta)) return r.color || colorBase;
            if (n <= hasta) return r.color || colorBase;
        }
        const ultimo = rangos[rangos.length - 1] || {};
        return ultimo.color || colorBase;
    }

    /* ---------- Ficha del BOOSTER de demostración ----------
       REUTILIZA la ficha de bomba (showEstacion) en vez de tener una
       maqueta propia. Así el booster se ve como cualquier equipo del
       mapa: misma cabecera con nombre/código/estado, mismos metadatos,
       mismo sitio y misma proporción para la fotografía.

       Lo que se AÑADE es un bloque `extraHtml` que va DEBAJO de la
       información principal y de la fotografía, con:
         1. Resumen: última OT realizada + cumplimiento semanal.
         2. Indicadores de mantenimiento (medidores y barras).
         3. Programación y órdenes de trabajo.

       Lo que se OMITE, porque es información de SharePoint y este equipo
       es simulado: histórico de operación, estado reportado y edición de
       estado. Las fichas de las demás bombas no cambian.

       El booster NO entra en los contadores ni en los KPI del mapa: sus
       datos viven en js/booster-inspeccion.js y se abren por `Tipo = booster`. */
    function showBoosterDemo(tajoId) {
        const datos = boosterDemoDatos();
        if (!datos) return;
        const eq = datos.equipo;
        const esInspeccion = boosterEsInspeccion(datos);

        /* El tajo del booster se busca en CONFIG.tajos (viene de la lista
           BomTajos con Tipo = booster) para tomar de allí nombre y
           coordenada reales. Si aún no llegó de SharePoint, se usa el
           conjunto de datos local. */
        const tajo = (CONFIG.tajos || []).find(t => t.id === (tajoId || eq.id))
            || (CONFIG.tajos || []).find(t => t.tipo === "booster")
            || null;

        /* Metadatos de la cabecera. Con el informe real se muestran los
           datos DOCUMENTALES: tajo, ubicación, fecha, referencia y centro.
           El estado operativo NO se muestra porque el informe no lo
           declara.
           La fecha va SIN asterisco: la marca remitía a una nota sobre la
           discrepancia de fecha (encabezado 6 nov 2026 frente a junio de
           2026 en las evaluaciones) que ya no se muestra en la ficha. */
        const metaBooster = esInspeccion
            ? [
                { icon: "fa-map-marker-alt", label: "Tajo", value: eq.tajo || "[POR DEFINIR]" },
                { icon: "fa-crosshairs", label: "Ubicación", value: eq.ubicacion || "[POR DEFINIR]" },
                {
                    icon: "fa-calendar-alt",
                    label: "Inspección",
                    value: fechaLarga(eq.fechaInspeccion)
                },
                { icon: "fa-file-signature", label: "Informe", value: eq.codigoDocumental || "[POR DEFINIR]" },
                { icon: "fa-crosshairs", label: "Centro", value: `${Number(eq.lat).toFixed(5)}, ${Number(eq.lng).toFixed(5)}` }
            ]
            : [
                { icon: "fa-map-marker-alt", label: "Ubicación", value: eq.ubicacion },
                { icon: "fa-power-off", label: "Estado", value: eq.estado },
                { icon: "fa-calendar-alt", label: "Corte", value: fechaLarga(eq.fechaCorte) },
                { icon: "fa-crosshairs", label: "Centro", value: `${Number(eq.lat).toFixed(5)}, ${Number(eq.lng).toFixed(5)}` }
            ];

        /* Identificador que se pinta bajo el título de la ficha.
           Con el informe real se usa la REFERENCIA del equipo documentado.
           El tajo de la lista BomTajos conserva el identificador de la
           antigua demostración; mostrarlo aquí haría que una ficha
           documentada pareciera un prototipo. */
        const idMostrado = esInspeccion
            ? (eq.referencia || eq.id)
            : (tajo ? tajo.id : eq.id);

        /* Se construye un objeto con la MISMA forma que una estación para
           poder pasarlo a showEstacion sin ramas especiales dentro.
           El estado: el informe no lo declara, así que la cabecera no pinta
           una etiqueta de estado inventada. */
        const station = {
            id: idMostrado,
            nombre: eq.nombre || (tajo ? tajo.nombre : eq.id),
            /* El informe de inspección NO declara estado operativo. Se deja
               en null para que la cabecera no pinte una etiqueta inventada. */
            estado: eq.estadoClave || null,
            tipo: "booster",
            lat: tajo && Number.isFinite(Number(tajo.lat)) ? Number(tajo.lat) : eq.lat,
            lng: tajo && Number.isFinite(Number(tajo.lng)) ? Number(tajo.lng) : eq.lng,
            aproximado: false,
            /* La procedencia se toma del INFORME cuando lo hay: la del tajo
               de la lista todavía dice «[DATO SIMULADO] Prototipo…». */
            fuente: esInspeccion ? eq.fuente : ((tajo && tajo.fuente) || eq.fuente),
            /* ID documental: se muestra junto al nombre en la cabecera. */
            equipoId: esInspeccion ? eq.referencia : "",
            metaBooster
        };

        showEstacion(station.id, {
            station,
            esBooster: true,
            /* La ficha documentada no repite la procedencia al pie: el
               informe y su referencia ya están en la cabecera. */
            ocultarProcedencia: esInspeccion,
            selloBooster: null,
            extraHtml: esInspeccion ? boosterInspeccionHtml(datos) : boosterIndicadoresHtml(datos),
            alMontar: raiz => esInspeccion
                ? boosterInspeccionMontar(raiz, datos)
                : boosterMontarGraficas(raiz, datos)
        });
    }

    /* ---------- HTML del bloque de indicadores del booster ----------
       Es el `extraHtml` que se inyecta dentro de la ficha de bomba, justo
       debajo de la cabecera con la fotografía. */
    /* ---------- Ficha del booster: INFORME DE INSPECCIÓN ----------
       Sustituye por completo la demostración. Todo el contenido sale del
       PDF 2922-183-LMN01-ST-EST-01-ANX-02-002-R0 (ver
       js/booster-inspeccion.js).

       ESTRUCTURA
         A. Tres medidores semicirculares: trabajo pendiente, avance de
            ejecución y backlog (semanas).
         B. Componentes con intervención pendiente por prioridad (barras).
         C. Tabla de los 10 componentes, desplegable uno a uno.
         D. Mediciones de espesor (11 zonas), desplegable.

       LO QUE NO INCLUYE
         - Tarjetas de calificación global, prioridad global, componentes
           evaluados, P0/P1 y pérdida de espesor: esos datos siguen en la
           tabla de componentes y en el bloque de espesores, donde se leen
           con su contexto. Repetirlos arriba duplicaba el mismo número.
         - Proyección a futuro: es una estimación, no una medición.
         - Bloque «Documento de origen» ni pie de transcripción.

       LO QUE NO HACE
         - No convierte la calificación en % de disponibilidad.
         - No presenta las recomendaciones como OT ejecutadas ni como horas.
         - No llama «vencido» a nada sin fecha límite registrada.
         - No calcula Forward Log ni backlog sin programación y capacidad.
         - No rellena con cero lo que el informe no trae. */
    function boosterInspeccionHtml(datos) {
        const eq = datos.equipo;
        const r = datos.resumen;

        /* ---------- A. Cuatro tarjetas de indicadores ----------
           Composición de referencia: cuatro tarjetas contiguas de IGUAL
           altura, cada una con

             cabecera azul grisáceo (texto blanco)
             cuerpo blanco
             pie separado por una línea

           La unidad de seguimiento es el COMPONENTE con intervención
           recomendada, no la orden de trabajo ni la hora-hombre: un
           componente puede contener varias actividades.

           BACKLOG: valor SUMINISTRADO POR EL USUARIO (3,2 semanas), guardado
           en `CONFIG.booster.backlog`. NO se deriva de las horas-hombre ni
           de la capacidad semanal porque esos datos no existen para este
           equipo, y el número de componentes tampoco es una medida de tiempo.
           La tarjeta solo vuelve a «Por calcular», sin medidor, si el valor
           configurado falta: un arco vacío se leería como un 0 real. */
        const seg = datos.seguimiento || {};
        const eje = seg.ejecucion || {};
        const base = Number(seg.componentesConIntervencion) || 0;
        const pendientes = Number.isFinite(eje.pendientes) ? eje.pendientes : base;
        const completados = Number.isFinite(eje.completados) ? eje.completados : 0;
        const totalSeguimiento = pendientes + completados;

        const pctPendiente = totalSeguimiento > 0 ? (pendientes / totalSeguimiento) * 100 : null;
        const pctAvance = totalSeguimiento > 0 ? (completados / totalSeguimiento) * 100 : null;

        /* Backlog en semanas = horas-hombre pendientes / capacidad semanal.
           Ambos datos deben existir y la capacidad ser mayor que cero. */
        const horasPend = Number.isFinite(eje.horasHombrePendientes) ? eje.horasHombrePendientes : null;
        const capacidad = Number.isFinite(eje.capacidadSemanal) ? eje.capacidadSemanal : null;
        const backlogCalculado = (horasPend !== null && capacidad !== null && capacidad > 0)
            ? horasPend / capacidad
            : null;

        /* Cada medidor necesita un id de canvas propio. */
        const idMed = prefijo => prefijo + "-" + Math.random().toString(36).slice(2, 9);

        /* `tope` es el fondo de escala del medidor (100 para porcentajes,
           10 para el backlog) y `sufijo`/`dec` describen cómo se lee el
           tooltip. Se pasan al canvas en `data-*` y los usa el montaje.

           `tipHtml` es el contenido del tooltip de rangos. Va DENTRO del
           bloque del valor, no en la cabecera: se abre al pasar el cursor
           sobre «3,2 semanas» y al tocarlo en pantalla táctil. */
        const tarjetaMedidor = (titulo, valorTexto, unidad, pie, valor, color, tope, sufijo, dec, tipHtml) => {
            const id = idMed("booster-med");
            const topeFinal = Number.isFinite(Number(tope)) && Number(tope) > 0 ? Number(tope) : 100;
            const decFinal = Number.isFinite(Number(dec)) ? Number(dec) : 0;

            const valorInterior = `<b>${valorTexto}</b>${unidad ? `<span>${escaparAtributo(unidad)}</span>` : ""}`;

            /* Sin tooltip, el valor es texto normal. Con tooltip, pasa a ser un
               control enfocable para que también se abra con el teclado. */
            const bloqueValor = tipHtml
                ? `<button type="button" class="booster-ind-valor booster-ind-valor-dato" aria-label="${escaparAtributo(titulo + ": " + valorTexto + (unidad ? " " + unidad : ""))}">${valorInterior}</button>`
                : `<div class="booster-ind-valor">${valorInterior}</div>`;

            return `<article class="booster-ind">
                <header class="booster-ind-head">${escaparAtributo(titulo)}</header>
                <div class="booster-ind-body">
                    <div class="booster-ind-medidor">
                        <canvas id="${id}" role="img"
                            aria-label="${escaparAtributo(titulo + ": " + valorTexto + (unidad ? " " + unidad : ""))}"
                            data-booster-medidor-valor="${valor}"
                            data-booster-medidor-color="${color}"
                            data-booster-medidor-tope="${topeFinal}"
                            data-booster-medidor-sufijo="${escaparAtributo(sufijo || "%")}"
                            data-booster-medidor-dec="${decFinal}"></canvas>
                        ${bloqueValor}
                    </div>
                    ${tipHtml || ""}
                </div>
                <footer class="booster-ind-pie">${escaparAtributo(pie)}</footer>
            </article>`;
        };

        /* ---------- Pendientes por prioridad (datos para la 4.ª tarjeta) ----------
           CONTEO de componentes con intervención PENDIENTE por código de
           prioridad. La base son los 9 componentes con intervención, así que
           el total suma 9: «Suelo soporte» queda fuera porque el informe no
           requiere intervenciones de mejoramiento en su ubicación actual.

           Solo se muestran los códigos con al menos un pendiente, en orden
           P0 -> PL. Los nombres viajan en `data-*` para el tooltip. */
        const sinIntervencion = seg.componentesSinIntervencion || [];
        /* Solo cuenta los PENDIENTES: un P0 ya intervenido no es un pendiente
           P0. El conteo viene calculado en los datos a partir del estado de
           intervención de cada componente. */
        const compsSeguimiento = (datos.componentes || [])
            .filter(c => sinIntervencion.indexOf(c.nombre) === -1)
            .filter(c => !c.intervencion || c.intervencion.estado === "pendiente");
        const ordenPrio = ["P0", "P1", "P2", "P3", "P4", "P5", "PL"];
        const porPrioridad = ordenPrio
            .map(p => ({
                prioridad: p,
                componentes: compsSeguimiento.filter(c => c.prioridad === p)
            }))
            .filter(g => g.componentes.length > 0);
        const conteoPrios = porPrioridad.map(g => g.prioridad);
        const conteoValores = porPrioridad.map(g => g.componentes.length);
        const conteoNombres = porPrioridad.map(g => g.componentes.map(c => c.nombre));
        const totalPendientes = conteoValores.reduce((a, v) => a + v, 0);
        const barrasId = "booster-prio-" + Math.random().toString(36).slice(2, 9);

        /* La gráfica de prioridades vive DENTRO de la cuarta tarjeta: antes
           ocupaba una sección a todo el ancho y repetía la misma cifra. */
        const tarjetaPrioridad = `<article class="booster-ind booster-ind-prio">
            <header class="booster-ind-head">Pendientes por prioridad</header>
            <div class="booster-ind-body">
                <div class="booster-ind-barras">
                    <canvas id="${barrasId}" role="img" aria-label="Cantidad de componentes con intervención pendiente en cada código de prioridad"></canvas>
                </div>
                <div data-booster-prio-id="${barrasId}"
                     data-booster-prio-codigos="${escaparAtributo(JSON.stringify(conteoPrios))}"
                     data-booster-prio-valores="${escaparAtributo(JSON.stringify(conteoValores))}"
                     data-booster-prio-nombres="${escaparAtributo(JSON.stringify(conteoNombres))}" hidden></div>
            </div>
            <footer class="booster-ind-pie">${totalPendientes} componentes pendientes</footer>
        </article>`;

        /* ---------- Cola de trabajo (BACKLOG) ----------
           VALOR SUMINISTRADO POR EL USUARIO, no calculado. Vive en
           `CONFIG.booster.backlog.valorSemanas` y no se deriva del número de
           componentes: un componente puede contener varias actividades, así
           que el conteo no es una medida de tiempo. Tampoco se inventan
           horas-hombre ni capacidad semanal para «cuadrar» la cifra.

           Si el valor configurado falta, se conserva el camino anterior
           (horas pendientes ÷ capacidad semanal); sin ninguno de los dos, la
           tarjeta vuelve a «Por calcular» y NO dibuja medidor. */
        const cfgBacklog = (CONFIG.booster && CONFIG.booster.backlog) || {};
        const brutoBacklog = cfgBacklog.valorSemanas;
        const backlogConfigurado = (brutoBacklog === null || brutoBacklog === undefined ||
            !Number.isFinite(Number(brutoBacklog))) ? null : Number(brutoBacklog);
        const backlogSemanas = backlogConfigurado !== null ? backlogConfigurado : backlogCalculado;

        const topeBacklog = Number.isFinite(Number(cfgBacklog.topeSemanas)) && Number(cfgBacklog.topeSemanas) > 0
            ? Number(cfgBacklog.topeSemanas) : 10;

        /* El color sale de los RANGOS configurados, no de un umbral escrito
           aquí: así el arco, el tooltip y la documentación no pueden
           contradecirse. Con 3,2 semanas toca el rango «> 3 y <= 6» (verde). */
        const colorBacklog = colorPorRangos(backlogSemanas, cfgBacklog.rangos, "#00649E");

        /* Tooltip de RANGOS, anclado al VALOR.
           El contenido se deja en el HTML oculto (`hidden`) y el montaje lo
           copia a una burbuja flotante colgada del `body`. Se hace así por dos
           razones:
             · la tarjeta tiene `overflow: hidden`, así que una burbuja hija
               saldría recortada por el borde inferior;
             · una capa en el `body` no altera el flujo ni empuja el contenido.

           Cada fila lleva su CUADRO DE COLOR y el rango escrito, sin nombrar
           el color en el texto: el color ya lo dice el cuadro. */
        const filasRangos = (Array.isArray(cfgBacklog.rangos) ? cfgBacklog.rangos : [])
            .map(r => `<span class="booster-tip-fila"><i class="booster-tip-color" style="background:${escaparAtributo(r.color || "#BEA791")}"></i><span>${escaparAtributo(r.etiqueta || "")}</span></span>`)
            .join("");

        const tipBacklog = filasRangos
            ? `<div class="booster-tip-fuente" data-booster-tip-fuente hidden>
                    <span class="booster-tip-titulo">Rangos (semanas)</span>
                    ${filasRangos}
                </div>`
            : "";

        /* Backlog sin datos: tarjeta de texto, sin medidor. */
        const tarjetaBacklog = backlogSemanas === null
            ? `<article class="booster-ind booster-ind-sinvalor">
                <header class="booster-ind-head">${escaparAtributo(cfgBacklog.titulo || "Backlog (semanas)")}</header>
                <div class="booster-ind-body">
                    <b class="booster-ind-valor-texto">Por calcular</b>
                </div>
                <footer class="booster-ind-pie">Sin valor suministrado</footer>
            </article>`
            : tarjetaMedidor(cfgBacklog.titulo || "Backlog (semanas)",
                decimalComa(backlogSemanas, 1), cfgBacklog.unidad || "semanas",
                cfgBacklog.pie || "Semanas de Backlogs",
                backlogSemanas, colorBacklog, topeBacklog, cfgBacklog.unidad || "semanas", 1, tipBacklog);

        const medidoresHtml = `<div class="booster-grid-indicadores">
            ${tarjetaMedidor("Trabajo pendiente",
                pctPendiente === null ? "--" : decimalComa(pctPendiente, 1), "%",
                `${pendientes} de ${totalSeguimiento} componentes pendientes`,
                pctPendiente === null ? "null" : pctPendiente, "#BC3D17")}
            ${tarjetaMedidor("Avance de ejecución",
                pctAvance === null ? "--" : decimalComa(pctAvance, 1), "%",
                `${completados} de ${totalSeguimiento} componentes intervenidos`,
                pctAvance === null ? "null" : pctAvance, "#30903A")}
            ${tarjetaBacklog}
            ${tarjetaPrioridad}
        </div>
        <p class="booster-medidor-fecha"><i class="fas fa-clock" aria-hidden="true"></i>
            Actualizado: ${escaparAtributo(eje.fechaCorta || "[FECHA]")} · ${escaparAtributo(eje.fuente || "Confirmado por el usuario")}</p>`;

        /* ---------- A2. ANTES Y DESPUÉS ----------
           Dos tarjetas del mismo tamaño, una frente a otra. Las imágenes son
           las del material adjunto, servidas desde la carpeta del equipo con
           `getpreview.ashx` (miniatura del servidor, no el original).

           LOS ENCUADRES SON DISTINTOS (la de antes es horizontal y la de
           después vertical), así que se usa `object-fit: cover` con la misma
           altura en las dos: se recorta el sobrante pero se conserva el
           detalle que documenta la evidencia (peldaño y rejilla).

           La ruta de la foto NO se resuelve aquí: el HTML solo declara el
           NOMBRE del archivo con `data-evidencia-archivo`, y
           `boosterInspeccionMontar` pide la carpeta con `SPApi.getFotosPorRuta`
           y rellena el `src`. Así el HTML no depende de que exista la carpeta y
           una foto ausente se ve como hueco, no como imagen rota.

           Bloque PLEGADO por defecto, como el detalle de la última OT. */
        const evid = seg.evidencia || null;
        const carpetaEvid = seg.carpetaEvidencia || "EWP/Booster-1";

        const tarjetaEvidencia = (titulo, clase, foto) => `<figure class="booster-evidencia ${clase}">
                <figcaption class="booster-evidencia-titulo">${escaparAtributo(titulo)}</figcaption>
                <div class="booster-evidencia-foto" data-evidencia-caja="${escaparAtributo(foto.archivo)}">
                    <button type="button" class="booster-evidencia-btn" data-evidencia-archivo="${escaparAtributo(foto.archivo)}"
                            data-evidencia-titulo="${escaparAtributo(titulo + " · " + foto.archivo)}"
                            aria-label="Ampliar ${escaparAtributo(titulo)}" disabled>
                        <img alt="${escaparAtributo(titulo + ": " + foto.nota)}" loading="lazy">
                        <span class="booster-evidencia-lupa"><i class="fas fa-search-plus" aria-hidden="true"></i></span>
                    </button>
                    <div class="booster-evidencia-hueco"><i class="fas fa-image" aria-hidden="true"></i>
                        <span>Sin fotografía</span></div>
                </div>
                <p class="booster-evidencia-nota">${escaparAtributo(foto.nota)}</p>
            </figure>`;

        const antesDespuesHtml = evid ? `<details class="booster-bloque booster-plegable">
            <summary class="booster-bloque-head">
                <h4 class="booster-bloque-titulo"><i class="fas fa-columns"></i> Antes y después</h4>
                <span class="booster-chip">${escaparAtributo(evid.alcance)}</span>
                <span class="booster-plegable-icono" aria-hidden="true"><i class="fas fa-chevron-down"></i></span>
            </summary>
            <div class="booster-evidencia-grid" data-evidencia-carpeta="${escaparAtributo(carpetaEvid)}">
                ${tarjetaEvidencia("Antes", "is-antes", evid.antes)}
                ${tarjetaEvidencia("Después", "is-despues", evid.despues)}
            </div>
            <p class="booster-banda"><i class="fas fa-info-circle" aria-hidden="true"></i>
                <span>Evidencia fotográfica de <strong>${escaparAtributo(evid.alcance.toLowerCase())}</strong>.
                No documenta la reparación de la estructura.</span></p>
        </details>` : "";

        /* ---------- A3. ÚLTIMA INTERVENCIÓN REPORTADA ----------
           Mismo diseño que la antigua tarjeta de «Última OT», con el título
           cambiado: NO hay número de orden de trabajo ni fecha de ejecución,
           así que no se muestran esos campos. La fecha visible es la de
           REGISTRO de la actualización, que se dice explícitamente. */
        const uir = seg.ultimaIntervencion || null;
        const ultimaHtml = uir ? `<details class="booster-bloque booster-plegable">
            <summary class="booster-bloque-head">
                <h4 class="booster-bloque-titulo"><i class="fas fa-history"></i> Última intervención reportada</h4>
                <span class="booster-chip booster-chip-ambito">${escaparAtributo(uir.componente)}</span>
                <span class="booster-plegable-icono" aria-hidden="true"><i class="fas fa-chevron-down"></i></span>
            </summary>
            <div class="booster-ultima">
                <div class="booster-ultima-meta">
                    <div><span>Componente</span><b>${escaparAtributo(uir.componente)}</b></div>
                    <div><span>Prioridad original</span><b><span class="booster-prio booster-prio-${escaparAtributo(uir.prioridadOriginal)}">${escaparAtributo(uir.prioridadOriginal)}</span></b></div>
                    <div><span>Estado de intervención</span><b class="booster-ultima-ok"><i class="fas fa-check-circle" aria-hidden="true"></i> Intervención realizada</b></div>
                    <div><span>Alcance</span><b>${escaparAtributo(uir.alcance)}</b></div>
                    <div><span>Registro de la actualización</span><b>${escaparAtributo(fechaLarga(uir.registro))}</b></div>
                </div>
                <div class="booster-ultima-acciones">
                    <span class="booster-ultima-etiqueta">Acciones reportadas</span>
                    <ul>${uir.acciones.map(a => `<li><i class="fas fa-check" aria-hidden="true"></i> ${escaparAtributo(a)}</li>`).join("")}</ul>
                </div>
            </div>
            <p class="booster-banda"><i class="fas fa-info-circle" aria-hidden="true"></i>
                <span>Datos no disponibles y por tanto omitidos: número de orden de trabajo, fecha de ejecución,
                responsable y horas trabajadas. La fecha mostrada es la del <strong>registro</strong> de esta
                actualización, no la de ejecución de los trabajos.</span></p>
            ${eje.antecedente ? `<p class="booster-banda booster-banda-antecedente">
                <i class="fas fa-history" aria-hidden="true"></i>
                <span>Antecedente (${escaparAtributo(eje.antecedente.fechaCorta)}): ${escaparAtributo(eje.antecedente.texto)}</span></p>` : ""}
        </details>` : "";

        /* ---------- D. Tabla de componentes ----------
           CUATRO columnas que separan los dos conceptos:

             Componente · Prioridad original · Estado de intervención · Hallazgo

           «Prioridad original» conserva el valor del informe y NO cambia
           cuando la intervención se ejecuta. «Estado de intervención» es el
           dato del usuario. Así se ve de un golpe qué P0 ya se atendió sin
           borrar la prioridad que asignó la inspección.

           La columna de estado lleva el acceso a la evidencia cuando existe.
           Estructura muestra «Evidencia pendiente»: la intervención está
           confirmada pero no hay fotografía que la respalde, y no se reutilizan
           las fotos de la escalera.

           El hallazgo se recorta a dos líneas para que las diez filas quepan
           sin scroll interno. */
        const celdaEstado = c => {
            const inv = c.intervencion || { estado: "pendiente", etiqueta: "Pendiente" };
            const realizada = inv.estado === "realizada";
            const archivoEv = inv.evidencia && inv.evidencia.despues
                ? inv.evidencia.despues.archivo
                : null;

            const marca = realizada
                ? `<span class="booster-estado is-realizada"><i class="fas fa-check-circle" aria-hidden="true"></i> ${escaparAtributo(inv.etiqueta || "Intervenida")}</span>`
                : inv.estado === "no-aplica"
                    ? `<span class="booster-estado is-no-aplica"><i class="fas fa-minus-circle" aria-hidden="true"></i> ${escaparAtributo(inv.etiqueta || "No requiere")}</span>`
                    : `<span class="booster-estado is-pendiente"><i class="fas fa-clock" aria-hidden="true"></i> ${escaparAtributo(inv.etiqueta || "Pendiente")}</span>`;

            let acceso = "";
            if (realizada && archivoEv) {
                acceso = `<button type="button" class="booster-evidencia-link" data-evidencia-archivo="${escaparAtributo(archivoEv)}"
                            data-evidencia-titulo="${escaparAtributo(c.nombre + " · evidencia")}" disabled>
                            <i class="fas fa-image" aria-hidden="true"></i> Ver evidencia</button>`;
            } else if (realizada && inv.evidenciaPendiente) {
                /* Intervención confirmada sin soporte fotográfico. NO se
                   reutilizan las fotos de la escalera: mostrar aquí una imagen
                   de otra parte del equipo falsearía la evidencia. */
                acceso = `<span class="booster-evidencia-pend"><i class="fas fa-exclamation-circle" aria-hidden="true"></i> Evidencia pendiente</span>`;
            }

            return `<span class="booster-estado-caja">${marca}${acceso}</span>`;
        };

        const filasComp = (datos.componentes || []).map((c, i) => `<tr class="booster-comp-fila" data-comp-fila="${i}">
                <td class="booster-comp-nombre">${escaparAtributo(c.nombre)}</td>
                <td class="booster-comp-prio"><span class="booster-prio booster-prio-${escaparAtributo(c.prioridad)}">${escaparAtributo(c.prioridad)}</span></td>
                <td class="booster-comp-estado">${celdaEstado(c)}</td>
                <td class="booster-comp-desc"><span class="booster-comp-hallazgo">${escaparAtributo(c.hallazgo)}</span></td>
            </tr>`).join("");

        const tablaHtml = `<section class="booster-bloque">
            <header class="booster-bloque-head">
                <h4 class="booster-bloque-titulo"><i class="fas fa-clipboard-list"></i> Intervenciones recomendadas por componente</h4>
                <span class="booster-chip">${(datos.componentes || []).length} componentes</span>
            </header>
            <div class="booster-tabla-caja" role="region" aria-label="Componentes evaluados" tabindex="0">
                <table class="booster-tabla booster-tabla-comp">
                    <colgroup>
                        <col class="booster-col-nombre">
                        <col class="booster-col-prio">
                        <col class="booster-col-estado">
                        <col class="booster-col-desc">
                    </colgroup>
                    <thead>
                        <tr>
                            <th scope="col">Componente</th>
                            <th scope="col" class="booster-comp-prio">Prioridad original</th>
                            <th scope="col" class="booster-comp-estado">Estado de intervención</th>
                            <th scope="col">Hallazgo</th>
                        </tr>
                    </thead>
                    <tbody>${filasComp}</tbody>
                </table>
            </div>
        </section>`;

        /* ---------- E. Mediciones de espesor ---------- */
        const esp = datos.espesores;
        const filasEsp = (esp.zonas || []).map(z => `<tr${z.critica ? ' class="booster-esp-critica"' : ""}>
                <td class="booster-esp-zona">${escaparAtributo(z.zona)}${z.critica ? ' <span class="booster-esp-marca">mínima</span>' : ""}</td>
                <td class="booster-comp-num">${decimalComa(z.lecturas[0], 2)}</td>
                <td class="booster-comp-num">${decimalComa(z.lecturas[1], 2)}</td>
                <td class="booster-comp-num">${decimalComa(z.lecturas[2], 2)}</td>
                <td class="booster-comp-num">${decimalComa(z.promedio, 2)}</td>
                <td class="booster-comp-num">${decimalComa(z.perdidaNominal, 2)}</td>
                <td class="booster-comp-num">${decimalComa(z.perdidaPromedio, 2)}</td>
                <td class="booster-comp-num booster-esp-pct">${decimalComa(z.perdidaPct, 2)} %</td>
            </tr>`).join("");

        const espesoresHtml = `<section class="booster-bloque">
            <header class="booster-bloque-head">
                <h4 class="booster-bloque-titulo"><i class="fas fa-ruler-combined"></i> Mediciones de espesor</h4>
                <span class="booster-chip">${(esp.zonas || []).length} zonas · nominal ${decimalComa(esp.nominal, 2)} mm</span>
            </header>
            <details class="booster-desplegable" data-booster-espesores>
                <summary>
                    <span>Ver las ${(esp.zonas || []).length} zonas de medición</span>
                    <i class="fas fa-chevron-down" aria-hidden="true"></i>
                </summary>
                <div class="booster-tabla-caja" role="region" aria-label="Mediciones de espesor por zona" tabindex="0">
                    <table class="booster-tabla booster-tabla-esp">
                        <thead>
                            <tr>
                                <th scope="col">Zona</th>
                                <th scope="col" class="booster-comp-num">Lectura 1 (mm)</th>
                                <th scope="col" class="booster-comp-num">Lectura 2 (mm)</th>
                                <th scope="col" class="booster-comp-num">Lectura 3 (mm)</th>
                                <th scope="col" class="booster-comp-num">Promedio (mm)</th>
                                <th scope="col" class="booster-comp-num">Pérdida nominal (mm)</th>
                                <th scope="col" class="booster-comp-num">Pérdida promedio (mm)</th>
                                <th scope="col" class="booster-comp-num">% pérdida</th>
                            </tr>
                        </thead>
                        <tbody>${filasEsp}</tbody>
                    </table>
                </div>
                <p class="booster-banda"><i class="fas fa-info-circle" aria-hidden="true"></i> Toma por ultrasonido. Los valores y los porcentajes se transcriben del informe.</p>
            </details>
        </section>`;

        /* La ficha termina en las mediciones de espesor: no se añaden la
           proyección a futuro, el bloque «Documento de origen» ni el pie de
           transcripción. La referencia documental ya está en la cabecera.

           ORDEN: indicadores → última intervención → antes y después →
           tabla por componente → espesores. Los dos bloques de intervención
           van PLEGADOS para que la ficha siga abriéndose con los indicadores
           a la vista y no con una galería de fotos. */
        return `<section class="booster-bloque">
                <header class="booster-bloque-head">
                    <h4 class="booster-bloque-titulo"><i class="fas fa-tools"></i> Gestión de mantenimiento</h4>
                </header>
                ${medidoresHtml}
            </section>`
            + ultimaHtml
            + antesDespuesHtml
            + tablaHtml
            + espesoresHtml;
    }

    /* ---------- Montaje del bloque de inspección ----------
       Tres medidores semicirculares, el conteo por prioridad y los
       desplegables. */
    function boosterInspeccionMontar(raiz, datos) {
        if (!raiz) return;

        /* ---------- Medidores semicirculares ----------
           Un doughnut con `circumference: 180` y `rotation: 270` dibuja
           MEDIO anillo: el arco arranca a la izquierda (9 en punto) y
           termina a la derecha (3 en punto), con el hueco hacia arriba.

           Valor, color, FONDO DE ESCALA y UNIDAD llegan en `data-*` desde el
           HTML, para que el mismo montaje sirva a los porcentajes (0-100, «%»)
           y al backlog (0-10, «semanas»). */
        raiz.querySelectorAll("[data-booster-medidor-valor]").forEach(canvas => {
            if (typeof Chart === "undefined") return;
            const bruto = canvas.getAttribute("data-booster-medidor-valor");
            const valor = bruto === "null" ? null : Number(bruto);
            const color = canvas.getAttribute("data-booster-medidor-color") || "#00649E";

            /* FONDO DE ESCALA por tarjeta. Los dos medidores de porcentaje
               siguen en 0-100; el backlog usa 0-10 semanas. Antes estaba
               fijo en 100 y un backlog de 3,2 habría dibujado un 3 % de
               arco, que no dice nada. */
            const topeBruto = Number(canvas.getAttribute("data-booster-medidor-tope"));
            const tope = Number.isFinite(topeBruto) && topeBruto > 0 ? topeBruto : 100;
            const relleno = valor === null ? 0 : Math.max(0, Math.min(valor, tope));

            /* El tooltip habla en la unidad de la tarjeta: «%» o «semanas».
               Antes estaba fijo en «%», así que el backlog se anunciaba como
               porcentaje. */
            const sufijo = canvas.getAttribute("data-booster-medidor-sufijo") || "%";
            const decimales = Number(canvas.getAttribute("data-booster-medidor-dec"));
            const dec = Number.isFinite(decimales) ? decimales : 0;

            boosterGraficas[canvas.id] = new Chart(canvas.getContext("2d"), {
                type: "doughnut",
                data: {
                    labels: ["Valor", "Resto"],
                    datasets: [{
                        data: [relleno, Math.max(tope - relleno, 0)],
                        backgroundColor: [color, "#eceff2"],
                        borderWidth: 0,
                        spacing: 0
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    /* MEDIO ANILLO: 180° de arco, empezando en 270° (9 en
                       punto) para que el hueco quede arriba. */
                    circumference: 180,
                    rotation: 270,
                    cutout: "70%",
                    layout: { padding: 0 },
                    plugins: {
                        legend: { display: false },
                        tooltip: {
                            filter: item => item.dataIndex === 0,
                            callbacks: {
                                label: ctx => {
                                    const v = Number(ctx.raw);
                                    const n = Number.isFinite(v) ? v.toFixed(dec) : "--";
                                    const texto = dec > 0 ? n.replace(".", ",") : n;
                                    return texto + " " + sufijo;
                                }
                            }
                        }
                    },
                    animation: { duration: 380 }
                }
            });
        });

        /* ---------- Tooltips de rangos anclados al valor ----------
           La burbuja NO vive dentro de la tarjeta: se cuelga del `body` y se
           posiciona en coordenadas de pantalla sobre el valor. Motivos:

             · la tarjeta tiene `overflow: hidden` para recortar el arco, así
               que una burbuja hija quedaría cortada por el borde;
             · al ser `position: fixed` no empuja el contenido ni deforma la
               rejilla de tarjetas;
             · colocada por encima del valor, no lo tapa.

           Interacción:
             · ratón   -> `mouseenter` abre, `mouseleave` cierra;
             · táctil   -> `click` sobre el valor alterna, y un toque fuera o
                          un scroll la cierran;
             · teclado  -> el valor es un <button>, así que `focus` la abre y
                          `blur` la cierra; Escape también la cierra.

           Todas las burbujas comparten un único manejador de «toque fuera»,
           y el desmontaje retira los listeners uno por uno: abrir y cerrar la
           ficha varias veces no acumula nodos ni escuchas. */
        const fuentes = Array.from(raiz.querySelectorAll("[data-booster-tip-fuente]"));
        fuentes.forEach(fuente => {
            /* El valor se busca DENTRO de la misma tarjeta, no en todo el
               bloque: si mañana otra tarjeta lleva su propio tooltip, cada
               burbuja queda anclada a su cifra y no a la primera que
               aparezca. */
            const tarjeta = fuente.closest(".booster-ind") || raiz;
            const valor = tarjeta.querySelector(".booster-ind-valor-dato");
            if (!valor) return;

            /* La burbuja se construye copiando el contenido de la fuente y se
               deja oculta hasta que haga falta. */
            const burbuja = document.createElement("div");
            burbuja.className = "booster-tip-flotante";
            burbuja.setAttribute("role", "tooltip");
            burbuja.hidden = true;
            burbuja.innerHTML = fuente.innerHTML;
            document.body.appendChild(burbuja);

            let visible = false;

            /* Coloca la burbuja CENTRADA sobre el valor y por encima de él.
               Si no cabe arriba, se pasa debajo; si se sale por un lado, se
               empuja hacia dentro. Así nunca queda recortada por la tarjeta
               ni por el borde de la ventana. */
            const colocar = () => {
                const r = valor.getBoundingClientRect();
                const b = burbuja.getBoundingClientRect();
                const margen = 8;
                let top = r.top - b.height - margen;
                if (top < margen) top = r.bottom + margen;
                let left = r.left + (r.width - b.width) / 2;
                const maxLeft = window.innerWidth - b.width - margen;
                if (left < margen) left = margen;
                if (left > maxLeft) left = Math.max(margen, maxLeft);
                const maxTop = window.innerHeight - b.height - margen;
                if (top > maxTop) top = Math.max(margen, maxTop);
                burbuja.style.top = Math.round(top) + "px";
                burbuja.style.left = Math.round(left) + "px";
            };

            const abrir = () => {
                if (visible) return;
                visible = true;
                burbuja.hidden = false;
                colocar();
            };
            const cerrar = () => {
                if (!visible) return;
                visible = false;
                burbuja.hidden = true;
            };
            const alternar = () => { (visible ? cerrar : abrir)(); };

            /* Toque fuera: cualquier clic que no sea sobre el valor ni sobre
               la burbuja la cierra. Se registra en fase de captura para que
               funcione aunque otro manejador detenga la propagación. */
            const alTocarFuera = ev => {
                if (!visible) return;
                if (valor.contains(ev.target) || burbuja.contains(ev.target)) return;
                cerrar();
            };
            const alTecla = ev => {
                if (ev.key === "Escape") cerrar();
            };
            const alRedimensionar = () => { if (visible) colocar(); };

            /* El TOQUE se detecta por el TIPO DE PUNTERO del propio evento, no
               por una media query: una tableta con ratón conectado responde
               «hover: hover» y, aun así, el dedo debe abrir la burbuja.
               Con `pointerup` se distingue dedo de ratón de forma fiable, y
               en navegadores sin PointerEvent se cae a `touchstart`.
               Con ratón el clic se ignora: cerraría la burbuja que el propio
               `mouseenter` acaba de abrir. */
            const alPulsar = ev => {
                const tipo = ev.pointerType || (ev.type === "touchstart" ? "touch" : "mouse");
                if (tipo === "mouse") return;
                alternar();
            };
            const hayPointer = typeof window.PointerEvent !== "undefined";
            const esTactil = window.matchMedia
                ? window.matchMedia("(hover: none)").matches
                : false;

            valor.addEventListener("mouseenter", abrir);
            valor.addEventListener("mouseleave", cerrar);
            /* En táctil NO se engancha `focus`: el toque dispara `focus` antes
               de `pointerup`, así que la burbuja ya estaría abierta y el toque
               la cerraría en el mismo gesto. */
            if (!esTactil) valor.addEventListener("focus", abrir);
            valor.addEventListener("blur", cerrar);
            if (hayPointer) valor.addEventListener("pointerup", alPulsar);
            else valor.addEventListener("touchstart", alPulsar, { passive: true });
            document.addEventListener("pointerdown", alTocarFuera, true);
            document.addEventListener("keydown", alTecla);
            window.addEventListener("resize", alRedimensionar);
            window.addEventListener("scroll", cerrar, true);

            boosterTippsVivos.push({
                desmontar() {
                    cerrar();
                    valor.removeEventListener("mouseenter", abrir);
                    valor.removeEventListener("mouseleave", cerrar);
                    if (!esTactil) valor.removeEventListener("focus", abrir);
                    valor.removeEventListener("blur", cerrar);
                    if (hayPointer) valor.removeEventListener("pointerup", alPulsar);
                    else valor.removeEventListener("touchstart", alPulsar);
                    document.removeEventListener("pointerdown", alTocarFuera, true);
                    document.removeEventListener("keydown", alTecla);
                    window.removeEventListener("resize", alRedimensionar);
                    window.removeEventListener("scroll", cerrar, true);
                    if (burbuja.parentNode) burbuja.parentNode.removeChild(burbuja);
                }
            });
        });

        /* ---------- Pendientes por prioridad ----------
           BARRAS HORIZONTALES compactas: una por código de prioridad, con el
           conteo escrito al final de la barra y el nombre completo de los
           componentes en el tooltip.

           Decisiones:
             - El dato graficado es un CONTEO, no la calificación: la
               calificación de cada componente ya está en la tabla.
             - El color solo identifica el código de prioridad, tal como
               aparece impreso, sin umbrales ni rangos inventados.
             - Altura proporcional al número de barras: cinco barras no
               necesitan 260 px de alto. */
        const contPrio = raiz.querySelector("[data-booster-prio-id]");
        if (contPrio && typeof Chart !== "undefined") {
            const canvas = raiz.querySelector("#" + CSS.escape(contPrio.getAttribute("data-booster-prio-id")));
            if (canvas) {
                let codigos = [], valores = [], nombres = [];
                try {
                    codigos = JSON.parse(contPrio.getAttribute("data-booster-prio-codigos") || "[]");
                    valores = JSON.parse(contPrio.getAttribute("data-booster-prio-valores") || "[]");
                    nombres = JSON.parse(contPrio.getAttribute("data-booster-prio-nombres") || "[]");
                } catch (e) { codigos = []; valores = []; nombres = []; }

                if (codigos.length) {
                    const colorPrio = {
                        P0: "#BC3D17", P1: "#DD0068", P2: "#763F84",
                        P3: "#00649E", P4: "#8a939b", P5: "#b9c2c9", PL: "#30903A"
                    };
                    const maxConteo = Math.max.apply(null, valores.concat([1]));

                    /* El conteo se escribe AL FINAL de cada barra: es una
                       cifra pequeña y pegada al extremo, no una etiqueta
                       grande encima. */
                    const etiquetasBarra = {
                        id: "boosterEtiquetasConteo",
                        afterDatasetsDraw(chart) {
                            const ctx = chart.ctx;
                            const meta = chart.getDatasetMeta(0);
                            if (!meta || !meta.data) return;
                            ctx.save();
                            ctx.font = '700 11px "Segoe UI", Arial, sans-serif';
                            ctx.fillStyle = "#101C26";
                            ctx.textAlign = "left";
                            ctx.textBaseline = "middle";
                            meta.data.forEach((barra, i) => {
                                const v = valores[i];
                                if (v == null || !Number.isFinite(v)) return;
                                ctx.fillText(String(v), barra.x + 7, barra.y);
                            });
                            ctx.restore();
                        }
                    };

                    boosterGraficas[canvas.id] = new Chart(canvas.getContext("2d"), {
                        type: "bar",
                        data: {
                            labels: codigos,
                            datasets: [{
                                label: "Componentes",
                                data: valores,
                                backgroundColor: codigos.map(p => colorPrio[p] || "#00649E"),
                                borderRadius: 3,
                                barThickness: 15
                            }]
                        },
                        options: {
                            /* indexAxis "y" = barras HORIZONTALES. La
                               prioridad se lee en el eje vertical y el
                               conteo crece hacia la derecha. */
                            indexAxis: "y",
                            responsive: true,
                            maintainAspectRatio: false,
                            layout: { padding: { right: 26 } },
                            scales: {
                                x: {
                                    beginAtZero: true,
                                    /* Solo conteos enteros: medio paso no
                                       existe. El techo deja aire al número
                                       del extremo. */
                                    suggestedMax: maxConteo + 1,
                                    grid: { color: "rgba(0,0,0,.06)" },
                                    ticks: {
                                        stepSize: 1,
                                        precision: 0,
                                        font: { size: 10, family: "Segoe UI, Arial, sans-serif" },
                                        color: "#8a939b"
                                    }
                                },
                                y: {
                                    grid: { display: false },
                                    ticks: {
                                        autoSkip: false,
                                        font: { size: 11, weight: "700", family: "Segoe UI, Arial, sans-serif" },
                                        color: "#101C26"
                                    }
                                }
                            },
                            plugins: {
                                legend: { display: false },
                                tooltip: {
                                    callbacks: {
                                        title: items => "Prioridad " + (codigos[items[0].dataIndex] || "—"),
                                        label: ctx => {
                                            const n = ctx.parsed.x;
                                            return n + (n === 1 ? " componente" : " componentes");
                                        },
                                        afterLabel: ctx => {
                                            const lista = nombres[ctx.dataIndex] || [];
                                            return lista.length ? ["", ...lista.map(t => "· " + t)] : [];
                                        }
                                    }
                                }
                            },
                            animation: { duration: 320 }
                        },
                        plugins: [etiquetasBarra]
                    });
                }
            }
        }

        /* ---------- Antes y después + evidencia de la tabla ----------
           Las rutas NO vienen en el HTML: solo el NOMBRE del archivo. Aquí se
           pide la carpeta del equipo UNA vez y se pintan todas las imágenes
           con la vista previa del servidor.

           Por qué así:
             - El HTML queda independiente de la existencia de la carpeta; si
               falta, se ven los huecos y no imágenes rotas.
             - Una sola llamada REST sirve para la galería comparativa y para
               el enlace «Ver evidencia» de cada fila.
             - `getpreview.ashx` (resolution=2) entrega la imagen ya
               redimensionada: no se descarga el original para la miniatura. */
        montarEvidenciaBooster(raiz, datos);
    }

    /* ---------- Evidencia fotográfica de la intervención ----------
       Pinta la galería «Antes y después» y los enlaces «Ver evidencia» de la
       tabla con las fotos reales de la carpeta del equipo.

       La lupa reutiliza `abrirVisorFoto`, el mismo visor del carrusel, así que
       la navegación con teclado y el cierre con Escape ya funcionan. */
    function montarEvidenciaBooster(raiz, datos) {
        const seg = (datos && datos.seguimiento) || {};
        const grid = raiz.querySelector("[data-evidencia-carpeta]");
        const enlaces = raiz.querySelectorAll("[data-evidencia-archivo]");
        if (!grid && !enlaces.length) return;
        if (!window.SPApi || typeof SPApi.getFotosPorRuta !== "function") return;

        const carpeta = grid ? grid.getAttribute("data-evidencia-carpeta") : "";
        if (!carpeta) return;

        SPApi.getFotosPorRuta(carpeta)
            .then(fotos => {
                if (!raiz.isConnected) return;
                const porNombre = {};
                (fotos || []).forEach(f => {
                    if (f && f.nombre) porNombre[String(f.nombre).toLowerCase()] = f;
                });

                const resolver = archivo => porNombre[String(archivo || "").toLowerCase()] || null;

                /* Galería comparativa. */
                if (grid) {
                    grid.querySelectorAll("[data-evidencia-archivo]").forEach(btn => {
                        const archivo = btn.getAttribute("data-evidencia-archivo");
                        const foto = resolver(archivo);
                        const caja = btn.closest(".booster-evidencia-foto");
                        if (!foto) {
                            if (caja) caja.classList.add("is-vacia");
                            return;
                        }
                        const img = btn.querySelector("img");
                        if (img) {
                            /* Vista previa nítida para el panel; el original
                               solo se pide al abrir la lupa. */
                            img.src = foto.previewUrl || foto.url;
                        }
                        btn.disabled = false;
                        btn.setAttribute("data-evidencia-foto", JSON.stringify([{
                            url: foto.url,
                            previewUrl: foto.previewUrl || foto.url,
                            originalUrl: foto.originalUrl || foto.url,
                            titulo: btn.getAttribute("data-evidencia-titulo") || archivo
                        }]));
                        if (caja) caja.classList.remove("is-vacia");
                    });
                }

                /* Enlaces de la tabla: solo se habilitan si la foto existe.
                   Los botones de la galería ya se resolvieron arriba, así que
                   se descartan por estar dentro de la caja de la carpeta. */
                enlaces.forEach(btn => {
                    if (btn.closest("[data-evidencia-carpeta]")) return;
                    const foto = resolver(btn.getAttribute("data-evidencia-archivo"));
                    if (!foto) return;
                    btn.disabled = false;
                    btn.setAttribute("data-evidencia-foto", JSON.stringify([{
                        url: foto.url,
                        previewUrl: foto.previewUrl || foto.url,
                        originalUrl: foto.originalUrl || foto.url,
                        titulo: btn.getAttribute("data-evidencia-titulo") || foto.nombre
                    }]));
                });
            })
            .catch(() => {
                /* Sin evidencia accesible: los huecos ya se ven. No se rompe
                   la ficha por un fallo de la carpeta de fotos. */
                if (grid) {
                    grid.querySelectorAll(".booster-evidencia-foto").forEach(c => c.classList.add("is-vacia"));
                }
            });

        /* Delegación: un solo manejador para todos los disparadores.
           La marca `data-evidencia-delegado` evita registrar el listener dos
           veces si la ficha se vuelve a montar sobre el mismo contenedor: con
           dos listeners, un clic abría DOS visores y el Escape solo cerraba
           uno, dejando la foto ampliada encima de la ficha. */
        if (!raiz.hasAttribute("data-evidencia-delegado")) {
            raiz.setAttribute("data-evidencia-delegado", "1");
            raiz.addEventListener("click", event => {
                const btn = event.target.closest("[data-evidencia-foto]");
                if (!btn || btn.disabled) return;
                event.preventDefault();
                const caja = document.createElement("div");
                caja.setAttribute("data-fc-fotos", btn.getAttribute("data-evidencia-foto"));
                abrirVisorFoto(caja, 0);
            });
        }
    }

    /* ---------- Dibujo e interacciones del bloque del booster ----------
       Se llama desde showEstacion con `alMontar`, cuando el HTML ya está
       en el DOM. Aquí se crean las gráficas y se enlazan los clics. */
    function renderMapLayerControls() {
        const control = document.getElementById("mapa-layer-control");
        if (!control || !operationalMapState) return;

        /* ---------- Menú de capas: CINCO controles ----------
           Se retiraron «Niveles», «Vías», «Botaderos» y «Sumideros»: no
           tienen fuente de datos, así que aparecían deshabilitados con
           «[POR DEFINIR]» y solo alargaban el panel con ruido.

           Los niveles y los sumideros NO desaparecen del mapa: siguen en
           `layers.niveles`, `layers.nivelesTajos`, `layers.sumideros` y en
           sus fichas. Lo que se quitó es la CASILLA, no la capa.

           `flujo` es un control de animación, no una capa de Leaflet: la
           clase `mapa-flujo-pausado` se aplica al contenedor del mapa y el
           CSS detiene la animación de `.linea-flujo`. */
        const controles = [
            { key: "tajos", label: "Tajos", tipo: "capa" },
            { key: "estaciones", label: "Bombas", tipo: "capa" },
            { key: "lineas", label: "Líneas de bombeo", tipo: "capa" },
            { key: "lineasBase", label: "Trazado de referencia (KML/CAD)", tipo: "capa" },
            { key: "flujo", label: "Flujo animado", tipo: "flujo" }
        ];

        const map = operationalMapState.map;
        /* Estado del flujo: si NO está pausado, la casilla va marcada. Se lee
           de la clase del contenedor, que es la fuente de verdad. */
        const flujoActivo = map ? !map.getContainer().classList.contains("mapa-flujo-pausado") : true;

        control.innerHTML = controles.map(c => {
            let deshabilitado = false;
            let checked = false;

            if (c.tipo === "flujo") {
                checked = flujoActivo;
            } else {
                const layer = c.key === "tajos"
                    ? operationalMapState.tajoPoints
                    : operationalMapState.layers[c.key];
                /* El trazado de referencia queda deshabilitado mientras no
                   haya archivo KML/CAD cargado: sin geometría no hay nada que
                   encender. Es el único caso que conserva el estado apagado. */
                const sinBase = c.key === "lineasBase" && !(operationalMapState.lineasBase || []).length;
                deshabilitado = sinBase || !layer;
                checked = !deshabilitado && !!layer && !!map && map.hasLayer(layer);
            }

            return `<label class="mapa-layer-check${deshabilitado ? " is-pending" : ""}">
                <input type="checkbox" data-layer="${c.key}"
                    ${deshabilitado ? "disabled" : ""} ${checked ? "checked" : ""}>
                <span>${c.label}${deshabilitado && c.key === "lineasBase" ? " [sin archivo]" : ""}</span>
            </label>`;
        }).join("");

        control.querySelectorAll("input[data-layer]").forEach(input => input.addEventListener("change", () => {
            const key = input.dataset.layer;

            /* Flujo animado: no toca capas, solo pausa o reanuda la
               animación de las pistas de bomba. */
            if (key === "flujo") {
                if (!operationalMapState.map) return;
                operationalMapState.map.getContainer()
                    .classList.toggle("mapa-flujo-pausado", !input.checked);
                return;
            }

            // Los marcadores de tajo viven en su propio grupo (tajoPoints), no en
            // layers.tajos: sin este mapeo la casilla "Tajos" no hacía nada.
            const layer = key === "tajos"
                ? operationalMapState.tajoPoints
                : operationalMapState.layers[key];
            if (!layer) return;
            if (input.checked) layer.addTo(operationalMapState.map);
            else operationalMapState.map.removeLayer(layer);
        }));
    }

    /* Selector lateral = SOLO navegacion.
       Al elegir un tajo NO se oculta ni se apaga nada: solo se hace zoom/pan
       (flyTo) a su zona. Todas las estaciones, tuberias y flujos siguen
       visibles. Por eso NO se llama a renderLineasOnMap() aqui: repintar
       borraba las capas y daba la sensacion de que el filtro ocultaba. */
    function bindMapFilters() {
        document.getElementById("mapa-tajo-filter")?.addEventListener("change", event => {
            const tajo = (CONFIG.tajos || []).find(t => t.id === event.target.value);
            if (tajo) flyToTajo(tajo);
            if (operationalMapState.syncRail) operationalMapState.syncRail();
        });
        /* Filtro de ESTADO: a diferencia del de tajo, este SI reduce lo que se
           dibuja. Se repinta el mapa y se encuadra lo que coincide para que el
           efecto sea visible al instante. */
        document.getElementById("mapa-estado-filter")?.addEventListener("change", event => {
            aplicarFiltroEstado(event.target.value);
        });
    }

    /* Aplica (o quita, con "") el filtro de estado sobre el mapa.
       Pasos: normalizar -> guardar -> repintar lineas/estaciones/arbol ->
       encuadrar los elementos que coinciden. */
    function aplicarFiltroEstado(valorCrudo) {
        if (!operationalMapState) return;
        const canonico = valorCrudo ? normalizarEstado(valorCrudo) : "";
        operationalMapState.estadoFiltro = canonico;

        /* Cerrar el spiderfy abierto: sus marcadores quedarian huerfanos. */
        if (typeof desSpiderfy === "function") desSpiderfy();

        /* renderLineasOnMap repinta lineas, arbol, KPIs y rail. Las estaciones
           se repintan aparte de forma explicita: updateOperationalLOD puede
           salir antes por un cambio de offset/zoom y dejarlas sin actualizar,
           y aqui el filtro debe verse SIEMPRE. La funcion es idempotente. */
        renderLineasOnMap();
        updateStationLOD(operationalMapState.map.getZoom());

        if (!canonico) {
            if (typeof operationalMapState.vistaTajos === "function") operationalMapState.vistaTajos();
            return;
        }

        /* ---------- SIN AVISO EMERGENTE ----------
           Aquí se mostraba un toast con el conteo de bombas y líneas del
           filtro. Se retiró a petición del usuario: el aviso tapaba el mapa y
           el recuento ya está en las tarjetas KPI del encabezado, que se
           actualizan con el mismo filtro. El encuadre se conserva: al elegir
           un estado, el mapa vuela a lo que coincide. */
        const bombas = getBombasFiltradas();

        /* Encuadre: el filtro no solo oculta, tambien lleva a los elementos.
           El rectángulo se arma con los puntos de las bombas filtradas Y con
           la geometría COMPLETA de las líneas filtradas: si solo se usaran los
           extremos, una tubería larga quedaría recortada por el borde. */
        const bounds = L.latLngBounds([]);
        bombas.forEach(s => {
            if (Number.isFinite(s.lat) && Number.isFinite(s.lng)) bounds.extend([s.lat, s.lng]);
        });
        /* El encuadre sí usa TODAS las geometrías de las líneas filtradas:
           agrupar pistas para CONTAR no debe recortar el área que se encuadra. */
        getFilteredLines().forEach(l => {
            const coords = l.geometria && l.geometria.coordinates;
            if (!Array.isArray(coords)) return;
            coords.forEach(pair => {
                if (Array.isArray(pair) && pair.length >= 2) bounds.extend([pair[1], pair[0]]);
            });
        });
        if (!bounds.isValid()) return;

        /* ---------- ENCUADRE DEL FILTRO DE ESTADO ----------
           El rectángulo del conjunto filtrado se arma aparte (`boundsDelFiltro`)
           porque hay dos modos de decidir el CENTRO:

             "conjunto" -> centro del rectángulo de lo filtrado (por defecto).
             "fijo"     -> el MISMO centro para todos los estados, tomado de
                           `CONFIG.mapa.filtroEstado.centroCompartido`. Así
                           Disponible, Standby y En proceso se miran desde el
                           mismo punto y el cambio de filtro solo altera el
                           zoom, no la posición: la vista no salta de un extremo
                           de la mina al otro al comparar estados.

           El ZOOM sí se calcula siempre con el rectángulo real de cada estado:
           si se usara el rectángulo del centro compartido, el encuadre dejaría
           de cubrir lo filtrado. */
        const map = operationalMapState.map;
        const cfg = (CONFIG.mapa && CONFIG.mapa.filtroEstado) || {};

        /* ---------- Centro compartido ----------
           Si está configurado, TODOS los estados se centran en el mismo punto;
           el zoom sigue siendo el de cada conjunto. El centro se toma del
           rectángulo de «En proceso», que es el más representativo de la
           distribución real de las bombas (ver README).

           `centroCompartido.soloEstados` permite excluir estados concretos:
           Down queda fuera porque su conjunto es pequeño y localizado, y
           llevarlo al centro general lo dejaría descentrado. */
        const centroCfg = cfg.centroCompartido || null;
        let centroFinal = bounds.getCenter();
        if (centroCfg && Number.isFinite(Number(centroCfg.lat)) && Number.isFinite(Number(centroCfg.lng))) {
            const excluidos = Array.isArray(centroCfg.soloEstados) ? centroCfg.soloEstados : null;
            const aplica = !excluidos || excluidos.indexOf(canonico) !== -1;

            /* ---------- CONJUNTO LOCALIZADO ----------
               El centro compartido solo tiene sentido cuando lo filtrado está
               REPARTIDO. Si el conjunto es pequeño —un único tramo en standby,
               o una sola bomba en «En proceso»— llevarlo al centro general lo
               dejaría perdido dentro de una vista amplia y con menos zoom del
               que necesita.

               La prueba es la DIAGONAL del rectángulo: por debajo de
               `spanMinMetros` se considera localizado y se centra en él mismo,
               exactamente igual que hace Down. Así un solo tramo standby se
               enfoca de cerca en lugar de quedar diluido. */
            const spanMin = Number(centroCfg.spanMinMetros);
            let localizado = false;
            if (Number.isFinite(spanMin) && spanMin > 0) {
                const ne = bounds.getNorthEast();
                const sw = bounds.getSouthWest();
                const diagonal = map.distance(ne, sw);
                localizado = Number.isFinite(diagonal) && diagonal < spanMin;
            }

            if (aplica && !localizado) centroFinal = L.latLng(Number(centroCfg.lat), Number(centroCfg.lng));
        }
        const centro = centroFinal;

        /* ---------- MODO ESCALA (comportamiento anterior) ----------
           Centra el conjunto y aplica la escala fija de trabajo (100 m). Se
           conserva para poder revertir el cambio de un solo ajuste en
           `CONFIG.mapa.filtroEstado.modo`. */
        if (cfg.modo === "escala") {
            const escala = (CONFIG.mapa && CONFIG.mapa.zoomEscalaMetros) || 100;
            map.flyTo(centro, zoomParaEscalaMetros(escala, centro.lat), { duration: duracionVuelo() });
            return;
        }

        /* ---------- MODO ENCUADRAR (vigente) ----------
           El zoom lo decide el TAMAÑO del conjunto filtrado, no una escala
           fija: lo filtrado llena la vista lo máximo posible.

           El zoom se calcula con la propia proyección del mapa, sin mover la
           vista:
             1. se proyecta el rectángulo a zoom 0 para conocer su tamaño en
                píxeles,
             2. se despeja el zoom que lo hace caber con el relleno pedido,
             3. se acota entre un PISO de alejamiento y un TECHO de
                acercamiento.
           No se usa `flyToBounds` porque no permite acotar el resultado antes
           de volar. */
        const pad = Number.isFinite(Number(cfg.paddingPx)) ? Number(cfg.paddingPx) : 48;
        const techo = Number.isFinite(Number(cfg.zoomMax)) ? Number(cfg.zoomMax) : 17;
        const topeMapa = Number.isFinite(Number(CONFIG.mapa && CONFIG.mapa.maxZoom))
            ? Number(CONFIG.mapa.maxZoom) : 18;
        const zoomTecho = Math.min(techo, topeMapa);
        const dur = Number.isFinite(Number(cfg.duracion)) && Number(cfg.duracion) > 0
            ? Number(cfg.duracion) : duracionVuelo();

        /* Zoom que deja caber el conjunto con el relleno pedido. Se obtiene
           con la propia proyección del mapa, sin mover la vista: el tamaño en
           píxeles del rectángulo a zoom 0 permite despejar el zoom. */
        const tam = map.getSize();
        const anchoUtil = Math.max(1, tam.x - pad * 2);
        const altoUtil = Math.max(1, tam.y - pad * 2);
        const nw = map.project(bounds.getNorthWest(), 0);
        const se = map.project(bounds.getSouthEast(), 0);
        const anchoPx0 = Math.abs(se.x - nw.x);
        const altoPx0 = Math.abs(se.y - nw.y);

        /* A zoom 0 el rectángulo mide `anchoPx0`. Cada nivel de zoom duplica
           el tamaño en pantalla, así que el zoom que lo hace caber es el
           logaritmo en base 2 del cociente. Se toma el más restrictivo de los
           dos ejes: si uno no cabe, el conjunto no cabe. */
        let zoomAjuste = 18;
        if (anchoPx0 > 0 || altoPx0 > 0) {
            const porAncho = anchoPx0 > 0 ? Math.log2(anchoUtil / anchoPx0) : Infinity;
            const porAlto = altoPx0 > 0 ? Math.log2(altoUtil / altoPx0) : Infinity;
            zoomAjuste = Math.min(porAncho, porAlto);
        }

        /* Se redondea HACIA ABAJO: con el techo en el entero superior el
           conjunto podría quedar rozando el borde. */
        let zoomFinal = Math.floor(zoomAjuste);
        if (!Number.isFinite(zoomFinal)) zoomFinal = zoomTecho;

        /* ---------- TECHO DE ACERCAMIENTO ----------
           Una sola bomba o una tubería corta no deben ampliarse hasta que el
           satélite se pixele. */
        zoomFinal = Math.min(zoomFinal, zoomTecho);

        /* ---------- PISO DE ALEJAMIENTO ----------
           `escalaMaxMetros` limita cuánto puede ALEJARSE el encuadre, y se
           expresa en METROS de la barra de escala, igual que se lee en el
           mapa: con 1000, el filtro nunca deja la barra por encima de 1 km.

           Por qué existe: «Operativo» son bombas repartidas por toda la mina,
           así que encuadrarlas de verdad obligaba a alejar hasta 3 km y lo
           filtrado se perdía de vista. Con este piso el acercamiento se
           conserva; lo que quede fuera se alcanza desplazando el mapa.

           Se traduce a zoom con `zoomParaEscalaMetros()`, que ya replica cómo
           rotula Leaflet su barra, para que el límite y la barra coincidan. */
        const escalaMax = Number(cfg.escalaMaxMetros);
        if (Number.isFinite(escalaMax) && escalaMax > 0) {
            const zoomPiso = zoomParaEscalaMetros(escalaMax, centro.lat);
            if (Number.isFinite(zoomPiso)) zoomFinal = Math.max(zoomFinal, zoomPiso);
        }

        /* Nunca por debajo del mínimo del mapa. */
        const piso = Number.isFinite(Number(CONFIG.mapa && CONFIG.mapa.minZoom))
            ? Number(CONFIG.mapa.minZoom) : 9;
        zoomFinal = Math.max(zoomFinal, piso);

        map.flyTo(centro, zoomFinal, { duration: dur });
    }

    /* ---------- RECORRIDO CONFIRMADO DE UNA LÍNEA ----------
       Busca en CONFIG.geometria.recorridos el recorrido al que pertenece la
       línea. Devuelve null si la línea no está modelada (las de OREGANAL,
       PATILLA, COMUNEROS, etc. conservan su comportamiento anterior).

       Un recorrido puede estar dibujado como VARIOS segmentos: las líneas de
       Tabaco son tres (B1, B2, B3) y forman un solo recorrido. Por eso se
       devuelve también el tramo concreto que representa esta línea. */
    function recorridoDeLinea(lineId) {
        const lista = (CONFIG.geometria && CONFIG.geometria.recorridos) || [];
        for (let i = 0; i < lista.length; i++) {
            const rec = lista[i];
            if ((rec.lineas || []).indexOf(lineId) !== -1) {
                const idx = rec.lineas.indexOf(lineId);
                const tramo = rec.tramos ? (rec.tramos[idx] || null) : null;
                return { recorrido: rec, index: idx, tramo: tramo };
            }
        }
        return null;
    }

    /* Etiqueta de un tramo: "B1 → B2". Solo se usa cuando el recorrido está
       dibujado en segmentos; si no, el tramo es el recorrido completo. */
    function etiquetaTramo(rec, tramo) {
        if (!tramo) return rec.origen + " → " + rec.destino;
        return tramo.desde + " → " + tramo.hasta;
    }

    /* ================== CONJUNTOS DE BOMBEO ==================
       Un conjunto es un grupo de líneas que forman UNA sola unidad de bombeo
       y deben abrir UNA sola ficha (EWP L5 + L6 → Laguna de Retención).

       Se declara en `CONFIG.geometria.conjuntos`; aquí solo se resuelve. */
    function conjuntoDeLinea(lineId) {
        const lista = (CONFIG.geometria && CONFIG.geometria.conjuntos) || [];
        const id = String(lineId == null ? "" : lineId).trim();
        if (!id) return null;
        for (let i = 0; i < lista.length; i++) {
            if ((lista[i].lineas || []).indexOf(id) !== -1) return lista[i];
        }
        return null;
    }

    /* Recorrido de una línea concreta dentro de un conjunto. */
    function recorridoDeEsquema(sistema, esquema) {
        const lista = (CONFIG.geometria && CONFIG.geometria.recorridos) || [];
        for (let i = 0; i < lista.length; i++) {
            const rec = lista[i];
            if (String(rec.sistema) !== String(sistema)) continue;
            if (String(rec.esquema) !== String(esquema)) continue;
            return rec;
        }
        return null;
    }

    /* Ramales de alimentación de un conjunto, en el orden declarado.
       Cada ramal trae su recorrido, sus filas (bombas resueltas HOY) y la
       posición compartida donde converge, para poder dibujar el abanico. */
    function ramalesDeConjunto(conjunto) {
        if (!conjunto) return [];
        return ((conjunto.ramales || [])).map(ramal => {
            const esquema = ramal.esquema || (ramal.lineas && ramal.lineas[0]);
            const rec = recorridoDeEsquema(conjunto.sistema, esquema);
            if (!rec) return null;
            /* Solo el PRIMER tramo es exclusivo del ramal: el resto pertenece
               a la continuación común y se cuenta una sola vez. */
            const tramo = (rec.tramos || [])[0] || null;
            const fila = tramo ? bombaImpulsoraDeTramo(rec, bombasDeRecorrido(rec), 0) : null;
            return {
                esquema: esquema,
                lineaId: tramo ? tramo.linea : ((rec.lineas || [])[0] || ""),
                recorrido: rec,
                tramo: tramo,
                fila: fila,
                estacion: fila ? fila.estacion : null,
                nombreBase: nombreBaseTramo(esquema, tramo && tramo.desde)
            };
        }).filter(Boolean);
    }

    /* Etapas COMUNES de un conjunto: la continuación que comparten los
       ramales después de la unión, cada tramo contado UNA vez aunque las dos
       líneas lo declaren. */
    function etapasComunesDeConjunto(conjunto) {
        if (!conjunto) return [];
        const lista = (CONFIG.geometria && CONFIG.geometria.recorridos) || [];
        const etapas = [];
        const vistas = {};
        lista.forEach(rec => {
            if (String(rec.sistema) !== String(conjunto.sistema)) return;
            const delConjunto = (rec.lineas || []).some(id => conjunto.lineas.indexOf(id) !== -1);
            if (!delConjunto) return;
            const filas = bombasDeRecorrido(rec);
            (rec.tramos || []).forEach((tramo, i) => {
                if (tramo.compartido !== true) return;
                if (vistas[tramo.linea]) return;
                vistas[tramo.linea] = true;
                const fila = bombaImpulsoraDeTramo(rec, filas, i);
                etapas.push({
                    lineaId: tramo.linea,
                    desde: tramo.desde,
                    hasta: tramo.hasta,
                    fila: fila,
                    estacion: fila ? fila.estacion : null,
                    presentacion: estadoDeTramo(fila),
                    nombreBase: nombreBaseTramo(
                        lineasCortasDeRecorrido(rec).join(((CONFIG.nomenclatura || {}).separadorLinea || "/")),
                        tramo.desde
                    )
                });
            });
        });
        return etapas;
    }

    /* ================== NOMENCLATURA DINÁMICA DE TRAMOS ==================
       El nombre de un tramo se DERIVA de su LÍNEA y su NIVEL, y nunca del
       código de bomba. Ver `CONFIG.nomenclatura`.

       POR QUÉ NO SE GUARDA EL CÓDIGO EN EL NOMBRE
       Los códigos del croquis son la ASIGNACIÓN ACTUAL, no la identidad del
       tramo. Si el nombre llevara el código (como los ids del KML V5,
       «270-169»), reemplazar una bomba obligaría a renombrar el tramo y con
       ello su geometría y sus conexiones. Aquí la identidad del tramo
       (`270-169`, estable) y la identidad del equipo instalado (`5000270`,
       variable) se resuelven por separado y se combinan solo al pintar. */

    /* Normaliza un nivel para el nombre: "Fondo" -> "FONDO", "-20" -> "20",
       "+80" -> "+80". El signo menos se omite porque el nivel -20 se lee
       «20» en la nomenclatura del croquis (L1-20); el más sí se conserva
       porque distingue +80 de 80. */
    function nivelParaNombre(nivel) {
        const cfg = (CONFIG && CONFIG.nomenclatura) || {};
        const nombres = cfg.nombresDeNivel || {};
        const crudo = nivelLimpio(nivel);
        if (!crudo) return "";
        const clave = crudo.toLowerCase();
        if (nombres[clave]) return nombres[clave];
        /* "-20" -> "20"; "+80" -> "+80"; "-180 N" -> "180"; "−20" -> "20" */
        return crudo.replace(/^[-–]\s*/, "").replace(/\s*N$/i, "").trim();
    }

    /* Quita paréntesis y texto accesorio del nivel para el nombre:
       "-20 (unión 231)" -> "-20". El nombre del tramo no debe arrastrar
       anotaciones del recorrido. */
    function nivelLimpio(nivel) {
        return String(nivel == null ? "" : nivel).replace(/\s*\([^)]*\)/g, "").trim();
    }

    /* NOMBRE BASE de un tramo: línea + nivel de origen.
         ("L1", "Fondo") -> "L1-FONDO"
         ("L1", "-20")   -> "L1-20"
         ("L1", "+80")   -> "L1+80"
         ("L5/L6", "-20")-> "L5/L6-20"
       Es estable: no depende de qué bomba esté instalada. */
    function nombreBaseTramo(lineaCorta, nivel) {
        const cfg = (CONFIG && CONFIG.nomenclatura) || {};
        const linea = String(lineaCorta == null ? "" : lineaCorta).trim();
        const niv = nivelParaNombre(nivel);
        if (!linea && !niv) return "";
        if (!niv) return linea;
        /* El "+" ya viene en el nivel; el "-" solo si el nivel no lo trae. */
        const sep = cfg.separadorNivel != null ? cfg.separadorNivel : "-";
        if (!linea) return niv;
        return niv.charAt(0) === "+" ? linea + niv : linea + sep + niv;
    }

    /* ¿Este equipo es la bomba vigente de esta posición?
       Cuenta como asignada si la lista la tiene (existe en BomEstaciones),
       sin importar su estado: una bomba en Down sigue INSTALADA. */
    function equipoDePosicion(estacion) {
        if (!estacion) return null;
        const codigo = String(estacion.id == null ? "" : estacion.id).trim();
        if (!codigo || codigo === "null" || codigo === "undefined") return null;
        return codigo;
    }

    /* Nombre corto de línea ("L1") a partir del `esquema` del recorrido o de
       un `LineaId`.

       MANDA EL ESQUEMA. Un `LineaId` de tramo del KML V5 se llama «270-169»,
       y el patrón genérico `-(\d+)$` lo interpretaría como «línea 169». El
       esquema del recorrido («L1») es el único que dice a qué línea pertenece
       la posición, así que se resuelve primero. `numeroLineaDeId` queda como
       respaldo cuando el esquema falta. */
    function lineaCortaDeEsquema(esquema, lineaId) {
        const esq = String(esquema == null ? "" : esquema).trim();
        if (/^L\d+$/i.test(esq)) return esq.toUpperCase();
        if (/^\d+$/.test(esq)) return "L" + esq;
        return numeroLineaDeId(lineaId) || "";
    }

    /* Líneas cortas ("L5","L6") de un recorrido, para las posiciones
       compartidas. Se leen de `posicionesCompartidas` si está declarado; si
       no, de las líneas del propio recorrido. Siempre ordenadas L1..Ln. */
    function lineasCortasDeRecorrido(rec) {
        if (!rec) return [];
        const fuente = Array.isArray(rec.posicionesCompartidas) && rec.posicionesCompartidas.length
            ? rec.posicionesCompartidas
            : (rec.lineas || []);
        const cortas = [];
        fuente.forEach(id => {
            const s = String(id == null ? "" : id).trim();
            const c = /^L\d+$/i.test(s) ? s.toUpperCase() : numeroLineaDeId(s);
            if (c && cortas.indexOf(c) === -1) cortas.push(c);
        });
        cortas.sort((a, b) => {
            const na = parseInt(String(a).replace(/\D/g, ""), 10);
            const nb = parseInt(String(b).replace(/\D/g, ""), 10);
            if (Number.isFinite(na) && Number.isFinite(nb) && na !== nb) return na - nb;
            return String(a).localeCompare(String(b), "es");
        });
        return cortas;
    }

    /* Recorre TODAS las posiciones declaradas en `recorridos` y devuelve un
       índice estable: clave -> { lineas, lineaCorta, nivel, nombreBase }.
       La clave es la identidad del tramo (su conjunto de líneas + nivel), no
       el código de la bomba. */
    function posicionesDeTramo() {
        const lista = (CONFIG.geometria && CONFIG.geometria.recorridos) || [];
        const cfg = (CONFIG && CONFIG.nomenclatura) || {};
        const sepLinea = cfg.separadorLinea != null ? cfg.separadorLinea : "/";
        const indice = {};

        lista.forEach(rec => {
            const corta = lineaCortaDeEsquema(rec.esquema, (rec.lineas || [])[0]);
            (rec.tramos || []).forEach(tramo => {
                const nivel = tramo && tramo.desde ? tramo.desde : null;
                if (!nivel) return;
                /* Posición compartida: los tramos marcados `compartido` los
                   usan varias líneas del MISMO recorrido. Se agrupan por
                   nivel para producir una sola entrada «L5/L6-20». */
                const compartido = tramo.compartido === true;
                const lineaTramo = tramo.linea || "";
                /* La línea de la posición la manda el recorrido (esquema), no
                   el nombre del tramo: «270-169» no dice a qué línea pertenece. */
                const lineaCorta = corta;

                /* Clave: las líneas que comparten la posición, ordenadas. */
                let clavesLinea = [lineaCorta];
                if (compartido) {
                    const otras = lineasCortasDeRecorrido(rec);
                    clavesLinea = otras.length ? otras : [lineaCorta];
                }
                clavesLinea.sort((a, b) => {
                    const na = parseInt(String(a).replace(/\D/g, ""), 10);
                    const nb = parseInt(String(b).replace(/\D/g, ""), 10);
                    if (Number.isFinite(na) && Number.isFinite(nb) && na !== nb) return na - nb;
                    return String(a).localeCompare(String(b), "es");
                });
                const lineaNombre = clavesLinea.join(sepLinea);
                const nombreBase = nombreBaseTramo(lineaNombre, nivel);
                const clave = nombreBase;
                if (!clave) return;
                if (!indice[clave]) {
                    indice[clave] = {
                        clave: clave,
                        nombreBase: nombreBase,
                        lineas: clavesLinea,
                        nivel: nivel,
                        sistema: rec.sistema || "",
                        esquema: rec.esquema || "",
                        /* Se conserva la referencia al recorrido para poder
                           resolver después el equipo declarado en esa fila. */
                        referencias: []
                    };
                }
                indice[clave].referencias.push({
                    recorrido: rec,
                    tramo: tramo,
                    linea: lineaTramo,
                    lineaCorta: lineaCorta
                });
            });
        });
        return indice;
    }

    /* Etiqueta COMPLETA de una posición de tramo, con el equipo VIGENTE:
         con bomba:    "L1-FONDO · Bomba 5000270"
         sin bomba:    "L1-FONDO"
         compartida:   "L5/L6-20 · Bomba 5000231"
       El código se resuelve en cada llamada contra `BomEstaciones`; si el
       equipo cambia, la etiqueta lo refleja sin tocar nada más. */
    function etiquetaTramoDinamica(posicion) {
        if (!posicion) return "";
        const cfg = (CONFIG && CONFIG.nomenclatura) || {};
        const texto = cfg.textoBomba != null ? cfg.textoBomba : "Bomba";
        const sep = cfg.separadorBomba != null ? cfg.separadorBomba : " · ";
        const codigo = equipoDePosicion(posicion.estacion);
        if (!codigo) return posicion.nombreBase;
        return posicion.nombreBase + sep + texto + " " + codigo;
    }

    /* ---------- EQUIPO VIGENTE DE UNA POSICIÓN DE TRAMO ----------
       Devuelve la estación INSTALADA hoy en una posición, para que la etiqueta
       muestre su código actual. El orden de resolución importa:

         1) El equipo que HOY tiene ese tramo como `LineaId`. Es la asignación
            vigente y manda: si se reemplaza la bomba y la nueva se asigna al
            tramo, la etiqueta la toma automáticamente sin tocar `config.js`.
         2) El equipo que el recorrido DECLARA para esa posición, si sigue en
            `BomEstaciones`. Respaldo para equipos cuyo `LineaId` es histórico
            (EWP-RET-*, antes de reasignarlos al tramo del KML V5).
         3) `null`. La posición existe pero no tiene equipo: la etiqueta queda
            solo con el nombre base, sin códigos anteriores.

       Nunca devuelve un código inventado ni el de una bomba que ya no está. */
    function equipoVigenteDePosicion(nombreBase) {
        return equipoVigenteEnPosicion(nombreBase, (operationalMapState && operationalMapState.stations) || []);
    }

    /* Versión PURA del resolvedor: recibe la lista de estaciones. Sirve para
       verificar los tres casos (equipo asignado, equipo reemplazado, posición
       sin equipo) sin depender del estado del mapa ni modificar datos.

       POR QUÉ SE FILTRA TAMBIÉN POR NIVEL. Una misma línea tiene varias
       posiciones y todas comparten sus tramos: en L5, el tramo `231-294`
       incide en -20 (donde está la 231) y en +40 (donde está la 294). Buscar
       solo por `LineaId` devolvía la 294 para la posición -20. El nivel de la
       estación es el que dice a qué posición pertenece realmente. */
    function equipoVigenteEnPosicion(nombreBase, estaciones) {
        const lista = estaciones || [];
        if (!nombreBase || !lista.length) return null;
        const indice = posicionesDeTramo();
        const posicion = indice[nombreBase];
        if (!posicion) return null;

        const nivelPosicion = nivelParaNombre(posicion.nivel);
        const esDelNivel = st => {
            if (!nivelPosicion) return true;
            const n = nivelParaNombre(st && st.nivel);
            if (!n) return true;
            return n === nivelPosicion;
        };

        /* 1) Asignación VIGENTE: el equipo que declara alguno de los tramos de
              la posición como `LineaId`, en el NIVEL de la posición. Cubre el
              reemplazo de bomba y el alta de una posición nueva. */
        const lineasTramo = [];
        posicion.referencias.forEach(ref => {
            if (ref.linea && lineasTramo.indexOf(ref.linea) === -1) lineasTramo.push(ref.linea);
        });
        for (let i = 0; i < lineasTramo.length; i++) {
            const st = lista.find(s => String(s.lineaId || "") === lineasTramo[i] && esDelNivel(s));
            if (st) return st;
        }

        /* 2) Respaldo: equipo declarado por el recorrido para esta posición,
              siempre que siga estando en la lista. */
        for (let i = 0; i < posicion.referencias.length; i++) {
            const ref = posicion.referencias[i];
            const codigo = ref.tramo && ref.tramo.bomba ? String(ref.tramo.bomba).trim() : "";
            if (!codigo) continue;
            const st = lista.find(s => coincideCodigoBomba(s, codigo) && esDelNivel(s));
            if (st) return st;
        }
        return null;
    }

    /* Texto de la posición de tramo con su equipo vigente resuelto. Es la
       función que deben usar etiquetas, tooltips y fichas para que las tres
       muestren SIEMPRE lo mismo. */
    function textoPosicionDeTramo(nombreBase) {
        if (!nombreBase) return "";
        const cfg = (CONFIG && CONFIG.nomenclatura) || {};
        const texto = cfg.textoBomba != null ? cfg.textoBomba : "Bomba";
        const sep = cfg.separadorBomba != null ? cfg.separadorBomba : " · ";
        const equipo = equipoDePosicion(equipoVigenteDePosicion(nombreBase));
        return equipo ? nombreBase + sep + texto + " " + equipo : nombreBase;
    }

    /* Igual que `textoPosicionDeTramo` pero con una lista de estaciones dada.
       Permite verificar los tres casos sin tocar el estado del mapa. */
    function textoPosicionConEstaciones(nombreBase, estaciones) {
        if (!nombreBase) return "";
        const cfg = (CONFIG && CONFIG.nomenclatura) || {};
        const texto = cfg.textoBomba != null ? cfg.textoBomba : "Bomba";
        const sep = cfg.separadorBomba != null ? cfg.separadorBomba : " · ";
        const equipo = equipoDePosicion(equipoVigenteEnPosicion(nombreBase, estaciones));
        return equipo ? nombreBase + sep + texto + " " + equipo : nombreBase;
    }

    /* Nombre base del tramo al que pertenece una línea de `BomLineas`.
       Se usa para etiquetas: nunca incluye el código de la bomba.
       Devuelve "" cuando la línea no está modelada como posición de un
       recorrido confirmado. */
    function nombreBaseDeLinea(lineId) {
        const ref = recorridoDeLinea(lineId);
        if (!ref || !ref.recorrido) return "";
        const rec = ref.recorrido;
        const tramo = ref.tramo;
        const nivel = tramo && tramo.desde ? tramo.desde : (rec.origen || "");
        let nombreLinea = lineaCortaDeEsquema(rec.esquema, lineId);
        if (tramo && tramo.compartido === true) {
            const cfg = (CONFIG && CONFIG.nomenclatura) || {};
            const sep = cfg.separadorLinea != null ? cfg.separadorLinea : "/";
            const otras = lineasCortasDeRecorrido(rec);
            if (otras.length) nombreLinea = otras.join(sep);
        }
        return nombreBaseTramo(nombreLinea, nivel);
    }

    /* Etiqueta VISIBLE de una línea en el mapa: nombre dinámico del tramo
       (línea + nivel de origen) más el equipo vigente. Nunca el código fijo
       escrito en el croquis.

       Si la línea no participa en un recorrido declarado se cae al título de
       `BomLineas`. */
    function etiquetaDeLinea(line) {
        if (!line) return "";
        const base = nombreBaseDeLinea(line.id);
        if (base) return textoPosicionDeTramo(base);
        const nombre = String(line.title || line.id || "").trim();
        return nombre || String(line.id || "");
    }

    function etiquetaDeFilaRecorrido(fila, rec) {
        if (!fila) return "";
        const pedido = fila.pedido || {};
        const nivel = pedido.nivel || (fila.estacion && fila.estacion.nivel) || null;
        const lineaId = pedido.linea || (fila.estacion && fila.estacion.lineaId) || null;
        /* La línea la manda el ESQUEMA del recorrido: el `lineaId` de la fila
           puede ser un nombre de tramo del KML («270-169»), que no dice a qué
           línea pertenece. */
        const corta = lineaCortaDeEsquema(rec ? rec.esquema : null, lineaId);
        const compartido = fila.compartido === true || pedido.compartido === true;
        let nombreLinea = corta;
        if (compartido && rec) {
            const cfg = (CONFIG && CONFIG.nomenclatura) || {};
            const sep = cfg.separadorLinea != null ? cfg.separadorLinea : "/";
            const otras = lineasCortasDeRecorrido(rec);
            if (otras.length) nombreLinea = otras.join(sep);
        }
        const posicion = {
            nombreBase: nombreBaseTramo(nombreLinea, nivel),
            estacion: fila.estacion || null
        };
        return etiquetaTramoDinamica(posicion);
    }

    /* ¿El código que declara el recorrido identifica a esta bomba?
       `BomEstaciones` usa dos columnas para el código y cada sistema rellena
       una distinta:
         Tabaco      Title = "5000333"  · Equipo = "B1-5000333"
         La Puente   Title = "BOM-30"   · Equipo = "B1"
       Comparar solo `id` (Title) dejaba fuera a las 9 bombas de Tabaco, que
       son justo las que usan `Equipo`. Se aceptan las dos. */
    function coincideCodigoBomba(st, codigo) {
        const c = String(codigo == null ? "" : codigo).trim();
        if (!c) return false;
        return String(st.id == null ? "" : st.id).trim() === c
            || String(st.equipoId == null ? "" : st.equipoId).trim() === c;
    }

    /* Número de línea de un `LineaId`, resuelto con `CONFIG.identificadorBomba`.
       Devuelve "L1", "L2"... o "" si el formato es desconocido.

       NO se escribe ningún formato en el código: los patrones viven en
       `CONFIG.identificadorBomba.patrones`, y las excepciones a mano en
       `lineaPorId`. Añadir un formato nuevo es editar config.js, no app.js. */
    function numeroLineaDeId(lineaId) {
        const cfg = (CONFIG && CONFIG.identificadorBomba) || {};
        const id = String(lineaId == null ? "" : lineaId).trim();
        if (!id) return "";

        const prefijo = cfg.prefijoLinea || "L";

        /* GUARDA: los tramos del KML V5 se llaman «270-169», «294-RETENCION».
           Son NOMBRE DE TRAMO, no identificadores de línea: los dos números son
           bombas, no números de línea. Sin esta guarda el patrón genérico
           `-(\d+)$` los leería como «línea 169» y las etiquetas saldrían como
           «L169-FONDO». */
        if (/^\d+-(\d+|[A-ZÁÉÍÓÚÑ]+)$/i.test(id)) return "";

        /* 1) Excepciones declaradas a mano (mandan sobre los patrones). */
        const manual = (cfg.lineaPorId || {})[id];
        if (manual != null && String(manual).trim() !== "") return prefijo + String(manual).trim();

        /* 2) Patrones, en orden. */
        const patrones = cfg.patrones || [];
        for (let i = 0; i < patrones.length; i++) {
            const p = patrones[i];
            if (!p || !p.regex) continue;
            let re;
            try { re = new RegExp(p.regex, "i"); } catch (e) { continue; }
            const m = re.exec(id);
            if (!m) continue;
            const grupo = p.grupo === 0 ? m.length - 1 : (p.grupo || 1);
            const valor = m[grupo];
            if (valor != null && String(valor).trim() !== "") return prefijo + String(valor).trim();
        }
        return "";
    }

    /* Etiqueta corta de la línea a la que pertenece una bomba (L1, L2, L3...). */
    function etiquetaLineaCorta(lineaId) {
        return numeroLineaDeId(lineaId);
    }

    /* IDENTIFICADOR VISIBLE de una bomba: el ID limpio con su línea pegada.

         5000304 + L1  ->  5000304-L1
         BOM-30  + L1  ->  BOM-30-L1

       Se DERIVA del `LineaId`, no se guarda: la lista sigue teniendo el
       número limpio en `Title`/`Equipo`. Si una bomba cambia de línea, basta
       con actualizar su `LineaId` y el identificador se recalcula al pintar.

       Si el `LineaId` no se reconoce y `mostrarSiDesconocida` es false, se
       devuelve el ID limpio: mejor sin sufijo que con uno inventado. */
    function identificadorVisibleBomba(codigo, lineaId) {
        const base = String(codigo == null ? "" : codigo).trim();
        if (!base) return "";
        const cfg = (CONFIG && CONFIG.identificadorBomba) || {};
        const corta = numeroLineaDeId(lineaId);
        /* Sin línea reconocida se devuelve el ID limpio: mejor sin sufijo que
           con uno inventado. */
        if (!corta) return base;
        const sufijo = (cfg.separador != null ? cfg.separador : "-") + corta;
        /* El sufijo ya está pegado (p. ej. Title = "5000304-L1"): no se
           duplica. */
        if (base.toUpperCase().endsWith(sufijo.toUpperCase())) return base;
        return base + sufijo;
    }

    /* Datos de etiqueta de una bomba del recorrido.
       `fila` viene de `bombasDeRecorrido()`: `{pedido, estacion}`.

       TÍTULO: el ID de la bomba con su LÍNEA PEGADA, derivada del `LineaId`:
         5000304 + LIN-1-B1  ->  5000304-L1
       La lista NO se toca: `Title` y `Equipo` siguen limpios. Si la bomba
       cambia de línea se actualiza su `LineaId` y el sufijo se recalcula.
       Si la bomba ya no está en la lista se usa el código declarado y se
       marca `fuera` para que el panel lo diga. Nunca se inventa un estado.

       NIVEL: la columna `Nivel` de la lista manda sobre el recorrido; el
       recorrido solo aporta el valor cuando la bomba no está.

       LÍNEA: la etiqueta corta («L1») se conserva aparte solo para
       diagnósticos y para `data-linea-id`; NO se pinta como badge, porque ya
       viaja dentro del título. */
    function datosEtiquetaBomba(fila) {
        const est = fila ? fila.estacion : null;
        const pedido = (fila && fila.pedido) || {};
        const nivel = (est && est.nivel) || pedido.nivel || null;
        const lineaId = (est && est.lineaId) || pedido.linea || null;
        const corta = etiquetaLineaCorta(lineaId);
        const codigo = est ? est.id : (pedido.codigo || "[SIN CÓDIGO]");
        return {
            titulo: identificadorVisibleBomba(codigo, lineaId) || codigo,
            codigoLimpio: codigo,
            nivel: nivel ? " · " + nivel : "",
            linea: "",
            lineaCorta: corta,
            lineaId: lineaId,
            fuera: !est,
            agregada: !!(fila && fila.agregada)
        };
    }

    /* Estaciones de un recorrido, en el ORDEN DE FLUJO que declara la
       configuración. Se resuelven DINÁMICAMENTE contra la lista: la relación
       fiable es `LineaId`, que hoy es 1:1 (34 bombas, 34 valores distintos).

       POR QUÉ NO SE BUSCA POR POSICIÓN. Las líneas paralelas de un tramo
       nacen en el mismo nodo (3-4 m de separación), así que «la bomba más
       cercana al inicio» elige la vecina equivocada: en E140-CRS-1 la más
       cercana es 5000281 y la real es 5000272.

       ENTRADAS Y SALIDAS. El recorrido declara qué bombas lo componen, pero
       la lista es la que manda:
         · una bomba declarada que ya no está en la lista  -> sale (estacion null)
         · una bomba de la lista con LineaId del recorrido  -> entra (agregada)
       Las que entran se insertan junto a su propia línea para no romper el
       orden de flujo. */
    function bombasDeRecorrido(rec) {
        const stations = operationalMapState.stations || [];
        const declaradas = rec.bombas || [];
        const usadas = new Set();

        /* 1) Resolver cada bomba declarada. Prioridad: LineaId + código,
              después SOLO el código, y como último respaldo SOLO LineaId.

              El código (`Title`/`Equipo`) es la identidad real del equipo;
              `LineaId` es una pertenencia que puede ser histórica. EWP L4
              reutiliza 5000284 y 5000283, que conservan su LineaId anterior
              (EWP-RET-2 / EWP-RET-1), y L5/L6 comparten la 231, que solo
              puede tener UN LineaId. Sin esta prioridad el respaldo por
              LineaId devolvía otra bomba ya usada del mismo recorrido.

              El respaldo por LineaId excluye las bombas ya asignadas: nunca
              debe robar la posición de un equipo que ya resolvió otra fila. */
        const resolver = b => {
            let st = stations.find(s => s.lineaId === b.linea && coincideCodigoBomba(s, b.codigo));
            if (st) { usadas.add(st.id); return st; }
            st = stations.find(s => coincideCodigoBomba(s, b.codigo) && !usadas.has(s.id));
            if (st) { usadas.add(st.id); return st; }
            st = stations.find(s => s.lineaId === b.linea && !usadas.has(s.id));
            if (st) { usadas.add(st.id); return st; }
            return null;
        };

        const filas = declaradas.map(b => ({ pedido: b, estacion: resolver(b) }));

        /* 2) Bombas que la lista tiene con un LineaId del recorrido y que la
              configuración no declara: entraron después. */
        const lineasDelRecorrido = (rec.lineas || []).slice();
        declaradas.forEach(b => {
            if (b.linea && lineasDelRecorrido.indexOf(b.linea) === -1) lineasDelRecorrido.push(b.linea);
        });

        const entrantes = [];
        stations.forEach(s => {
            if (!s.lineaId || usadas.has(s.id)) return;
            if (lineasDelRecorrido.indexOf(s.lineaId) === -1) return;
            usadas.add(s.id);
            entrantes.push({
                pedido: { linea: s.lineaId, codigo: s.id, nivel: s.nivel || null },
                estacion: s,
                agregada: true
            });
        });

        entrantes.forEach(nueva => {
            const idx = filas.findIndex(f => f.pedido && f.pedido.linea === nueva.pedido.linea);
            if (idx === -1) filas.push(nueva);
            else filas.splice(idx + 1, 0, nueva);
        });

        return filas;
    }

    /* ---------- ESTADO DE CADA TRAMO DEL RECORRIDO ----------
       Cada tramo lo impulsa UNA bomba: la que declara `tramos[i].linea`. El
       estado del tramo es el de ESA bomba, no el de la línea entera, así que
       un tramo Down NO arrastra a los demás ni a las líneas hermanas del
       mismo tajo.

       Mapa estado -> presentación, con los colores de la paleta:

         operativo   verde   animado
         down        rojo    DETENIDO (sin animación)
         standby     ámbar   sin animación
         en proceso  gris    sin animación
         sin dato    gris    sin animación

       La animación describe el ESTADO REPORTADO del tramo. No es una medición
       de caudal ni confirma continuidad hidráulica hasta el destino. */
    const TRAMO_PRESENTACION = {
        "operativo":  { color: "#30903A", anima: true,  etiqueta: "Operativo" },
        "down":       { color: "#BC3D17", anima: false, etiqueta: "Down" },
        "standby":    { color: "#E8B900", anima: false, etiqueta: "Standby" },
        "en proceso": { color: "#6c757d", anima: false, etiqueta: "En proceso" },
        "sin-dato":   { color: "#6c757d", anima: false, etiqueta: "Sin información" }
    };

    /* Bomba que impulsa el tramo `i` de un recorrido.
       PRIORIDAD:
         1) `tramo.bomba`  -> código explícito del equipo que impulsa ESE
            tramo. Es lo único fiable cuando el recorrido tiene más tramos que
            bombas (EWP L1/L2/L3 tienen 4 tramos y 3 bombas: el nivel +40 no
            lleva bomba). Sin esto, `tramos[2]` caía sobre la primera bomba de
            la misma línea y atribuía el tramo +40 -> +80 a la bomba del fondo.
         2) `tramo.linea`  -> primera bomba declarada en esa línea.
         3) el orden de flujo (comportamiento anterior).
       Un tramo marcado `sinBomba` devuelve null: se dibuja sin bomba
       impulsora, no se le presta la de otro tramo. */
    function bombaImpulsoraDeTramo(rec, filas, i) {
        const tramo = rec.tramos ? rec.tramos[i] : null;
        if (tramo) {
            if (tramo.sinBomba === true) return null;
            const codigo = tramo.bomba ? String(tramo.bomba).trim() : "";
            if (codigo) {
                const porCodigo = filas.find(f => f.pedido
                    && String(f.pedido.codigo == null ? "" : f.pedido.codigo).trim() === codigo);
                if (porCodigo) return porCodigo;
            }
            if (tramo.linea) {
                const porLinea = filas.find(f => f.pedido && f.pedido.linea === tramo.linea);
                if (porLinea) return porLinea;
            }
            return null;
        }
        return filas[i] || null;
    }

    /* Estado presentable de un tramo: { clave, color, anima, etiqueta }. */
    function estadoDeTramo(fila) {
        const est = fila && fila.estacion ? fila.estacion : null;
        if (!est || est.estado == null || String(est.estado).trim() === "") {
            return Object.assign({ clave: "sin-dato" }, TRAMO_PRESENTACION["sin-dato"]);
        }
        const clave = normalizarEstado(est.estado);
        const p = TRAMO_PRESENTACION[clave] || TRAMO_PRESENTACION["en proceso"];
        return Object.assign({ clave: clave }, p);
    }

    /* ¿El recorrido tiene algún tramo Down? La cabecera lo declara como
       «Recorrido interrumpido» aunque otros tramos estén operativos. */
    function recorridoInterrumpido(tramos) {
        return (tramos || []).some(t => t.presentacion.clave === "down");
    }

    /* ---------- FALLA EN UN TRAMO COMPARTIDO ----------
       EWP L5 y L6 son dos ramales que confluyen en la MISMA bomba (231) y de
       ahí comparten la continuación (231 → 294 → Retención). La consecuencia
       operativa es asimétrica:

         · cae 221 -> se corta SOLO el ramal L5
         · cae 247 -> se corta SOLO el ramal L6
         · cae 231 o 294 -> se corta la continuidad de AMBOS hacia Retención

       Los tramos compartidos se declaran con `compartido: true`. Cuando el
       equipo que impulsa uno de esos tramos está Down, se marca también la
       continuación compartida del recorrido hermano, para que la ficha de las
       dos líneas diga lo mismo y no se anime flujo por una tubería detenida.

       No se toca el estado PROPIO de ninguna bomba: solo se propaga la
       afectación del recorrido. */
    function equipoDownDeCompartido(rec, filas) {
        const tramos = (rec && rec.tramos) || [];
        for (let i = 0; i < tramos.length; i++) {
            if (!tramos[i].compartido) continue;
            const fila = bombaImpulsoraDeTramo(rec, filas, i);
            if (estadoDeTramo(fila).clave === "down") return tramos[i];
        }
        return null;
    }

    /* Tramos compartidos que quedan interrumpidos en ESTE recorrido por una
       falla en el recorrido HERMANO que comparte la misma tubería. Devuelve
       la lista de índices afectados (vacía si no hay afección). */
    function tramosCompartidosAfectados(rec, filas) {
        const afectados = [];
        const lista = (CONFIG.geometria && CONFIG.geometria.recorridos) || [];
        const propios = (rec && rec.tramos) || [];
        for (let h = 0; h < lista.length; h++) {
            const hermano = lista[h];
            if (hermano === rec) continue;
            if (String(hermano.sistema) !== String(rec.sistema)) continue;
            /* El hermano se evalúa con SUS propias filas: reutilizar las de
               este recorrido le atribuiría bombas que no le pertenecen. */
            const caido = equipoDownDeCompartido(hermano, bombasDeRecorrido(hermano));
            if (!caido) continue;
            for (let i = 0; i < propios.length; i++) {
                if (!propios[i].compartido) continue;
                if (String(propios[i].linea) !== String(caido.linea)) continue;
                afectados.push(i);
            }
        }
        return afectados;
    }

    /* ---------- DISPONIBILIDAD DE UNA LÍNEA CON BOMBAS EN SERIE ----------
       Las bombas de una línea van UNA DETRÁS DE OTRA: el agua no pasa si una
       falla. Por eso la disponibilidad de la línea NO es el promedio sino la
       probabilidad de que TODAS estén disponibles, que en series es:

           D_linea = Σ D_i − (k − 1)

       donde k es el número de bombas y D_i la disponibilidad de cada una en
       el período consultado. Con k = 1 la fórmula devuelve D_1, así que sirve
       igual para las líneas de una sola bomba.

       Se acota a [0, 100]: con k grande y bombas mediocres la resta puede dar
       negativo, y un porcentaje negativo no significa nada para el operador.

       DEVUELVE null —no 0— cuando no hay datos suficientes. Un 0 se leería
       como «la línea está caída» y aquí lo único que pasa es que falta el
       histórico de alguna bomba. */
    /* ================== DISPONIBILIDAD POR TOPOLOGÍA ==================
       Metodología del indicador. Trabaja SIEMPRE con valores entre 0 y 1 y
       convierte a porcentaje solo al presentar.

       LAS TRES CANTIDADES QUE NO SE DEBEN MEZCLAR
         · D_i  disponibilidad diaria, de las HORAS del reporte:
                (op + standby) / (op + standby + down).
         · V_i  capacidad/aporte de referencia: solo PESA en paralelo.
         · estado actual de la bomba: solo COLOR y alerta. NO es un 0 %.

       Una bomba actualmente Down puede tener 75 % de disponibilidad en su
       último reporte. Por eso el porcentaje se calcula aparte del color, y un
       estado Down NUNCA convierte el histórico en 0 %. */

    function fechaUltimoRegistro(regs) {
        let max = "";
        (regs || []).forEach(r => {
            const iso = r && r.fecha ? String(r.fecha).slice(0, 10) : "";
            if (iso && iso > max) max = iso;
        });
        return max || null;
    }

    /* Disponibilidad a partir del acumulado de horas: (op + sb) / total.
       Los campos del acumulado son `horasOperacion`, `horasStandby` y
       `horasDown` (en singular: así los nombra `acumuladoHistorico`). */
    function disponibilidadDeHoras(acc) {
        if (!acc) return { valor: null, motivo: "sin datos" };
        const op = Number(acc.horasOperacion) || 0;
        const sb = Number(acc.horasStandby) || 0;
        const dn = Number(acc.horasDown) || 0;
        const total = op + sb + dn;
        if (!(total > 0)) return { valor: null, motivo: "horas totales en cero" };
        return { valor: (op + sb) / total, motivo: "" };
    }

    /* SERIE.
       Metodología aprobada: Ds_bruto = suma(D_i) - (k - 1).

       Esa expresión es la APROXIMACIÓN LINEAL del producto Π D_i, válida
       mientras las indisponibilidades sean pequeñas:
           D_i = 1 - q_i  =>  Π D_i ≈ 1 - Σ q_i = Σ D_i - (k - 1)
       Cuando Σ D_i < (k - 1) el bruto sale negativo y la aproximación deja
       de representar la cadena: no existe una disponibilidad negativa.

       Por eso:
         · si el bruto es >= 0 se informa el valor de la metodología;
         · si el bruto es < 0 se informa el PRODUCTO Π D_i, que siempre es
           válido y nunca negativo, y se declara el cambio en `motivo`.
       Nunca se recorta en silencio: `bruto` y `producto` viajan siempre en
       el resultado para poder auditarlos. */
    function disponibilidadSerie(valores) {
        const vals = (valores || []).filter(v => v != null && Number.isFinite(Number(v)));
        if (!vals.length) return { valor: null, bruto: null, producto: null, k: 0, motivo: "sin etapas con dato" };
        const k = vals.length;
        const suma = vals.reduce((a, v) => a + Number(v), 0);
        const bruto = suma - (k - 1);
        const producto = vals.reduce((a, v) => a * Number(v), 1);
        /* Un producto de etapas en serie no puede superar ninguna de ellas:
           se acota a 1 por coherencia física si los datos lo excedieran. */
        const prodAcotado = Math.min(1, Math.max(0, producto));
        if (bruto < 0) {
            return {
                valor: prodAcotado,
                bruto: bruto,
                producto: producto,
                k: k,
                metodo: "producto",
                linealFueraDeRango: true,
                motivo: "La aproximación lineal de serie dio negativo ("
                    + (bruto * 100).toFixed(1) + " %); se aplica el producto de las etapas ("
                    + (prodAcotado * 100).toFixed(1) + " %)"
            };
        }
        return {
            valor: Math.max(0, bruto),
            bruto: bruto,
            producto: producto,
            k: k,
            metodo: "lineal",
            linealFueraDeRango: false,
            motivo: ""
        };
    }

    /* PARALELO: D_pa = suma(D_i x V_i) / V_sis.
       V_sis debe ser > 0 y NO se sustituye por la suma de V_i salvo que la
       configuracion lo declare (`derivarReferencia: true`). */
    function disponibilidadParalelo(entradas, referencia, derivarReferencia) {
        const conDato = (entradas || []).filter(e => e && e.valor != null && Number.isFinite(Number(e.valor)));
        if (!conDato.length) return { valor: null, motivo: "sin entradas con disponibilidad" };

        const pesos = conDato.map(e => Number(e.peso) || 0);
        const sumaPesos = pesos.reduce((a, v) => a + v, 0);
        if (!(sumaPesos > 0)) return { valor: null, motivo: "los pesos suman cero" };

        let den = Number(referencia);
        if (!(den > 0)) {
            if (derivarReferencia === true) den = sumaPesos;
            else return { valor: null, motivo: "V_sis debe ser mayor que cero" };
        }

        const numerador = conDato.reduce((a, e) => a + Number(e.valor) * (Number(e.peso) || 0), 0);
        const valor = numerador / den;
        return {
            valor: valor,
            numerador: numerador,
            denominador: den,
            detalle: conDato.map(e => `${e.nombre} ${(Number(e.valor) * 100).toFixed(1)}% x ${e.peso}`),
            excede: valor > 1.0001,
            motivo: valor > 1.0001 ? "Resultado superior a 100 %: revisar capacidades, denominador o duplicados" : ""
        };
    }

    /* Disponibilidad de una POSICION en un rango. Resuelve el equipo VIGENTE
       (dinamico, nunca por codigo fijo) y usa el MISMO rango que el resto. */
    function disponibilidadDePosicion(nombreBase, historicosPorBomba, rango) {
        const estacion = equipoVigenteDePosicion(nombreBase);
        if (!estacion) return { posicion: nombreBase, estacion: null, valor: null, motivo: "la posicion no tiene equipo asignado" };
        const codigo = String(estacion.id);
        const regs = registrosEnRango((historicosPorBomba && historicosPorBomba[codigo]) || [], rango);
        if (!regs.length) return { posicion: nombreBase, estacion: codigo, valor: null, motivo: "sin registros en el periodo" };
        const d = disponibilidadDeHoras(acumuladoHistorico(regs));
        return {
            posicion: nombreBase,
            estacion: codigo,
            valor: d.valor,
            motivo: d.motivo,
            fecha: fechaUltimoRegistro(regs),
            registros: regs.length
        };
    }

    /* Evalua una TOPOLOGIA completa: las etapas se recorren como cadena en
       SERIE; cada bloque en paralelo se resuelve ANTES y entra como UNA etapa. */
    function evaluarTopologia(topologia, historicosPorBomba, rango) {
        const cfg = (CONFIG && CONFIG.disponibilidad) || {};
        const bloques = cfg.bloques || {};
        const etapasResueltas = [];
        const faltantes = [];
        const advertencias = [];

        ((topologia && topologia.etapas) || []).forEach(etapa => {
            if (etapa.tipo === "paralelo") {
                const bloque = bloques[etapa.bloque];
                if (!bloque) {
                    faltantes.push("El bloque " + etapa.bloque + " no esta configurado");
                    return;
                }
                const entradas = (bloque.entradas || []).map(e => {
                    const r = disponibilidadDePosicion(e.posicion, historicosPorBomba, rango);
                    if (r.valor == null) faltantes.push(e.posicion + ": " + r.motivo);
                    return { nombre: e.posicion, peso: e.peso, valor: r.valor, estacion: r.estacion, motivo: r.motivo };
                });
                const p = disponibilidadParalelo(entradas, bloque.referenciaCapacidad, bloque.derivarReferencia);
                if (p.motivo) advertencias.push(p.motivo);
                etapasResueltas.push({
                    tipo: "paralelo",
                    nombre: bloque.nombre || etapa.bloque,
                    bloque: etapa.bloque,
                    valor: p.valor,
                    detalle: p.detalle || [],
                    entradas: entradas,
                    excede: p.excede,
                    motivo: p.motivo
                });
                return;
            }
            const r = disponibilidadDePosicion(etapa.posicion, historicosPorBomba, rango);
            if (r.valor == null) faltantes.push(etapa.posicion + ": " + r.motivo);
            etapasResueltas.push({
                tipo: "bomba",
                nombre: etapa.posicion,
                posicion: etapa.posicion,
                valor: r.valor,
                estacion: r.estacion,
                fecha: r.fecha,
                motivo: r.motivo
            });
        });

        const conDato = etapasResueltas.filter(e => e.valor != null);
        const serie = disponibilidadSerie(conDato.map(e => e.valor));
        if (serie.motivo) advertencias.push(serie.motivo);

        return {
            valor: serie.valor,
            bruto: serie.bruto,
            producto: serie.producto,
            metodo: serie.metodo,
            linealFueraDeRango: serie.linealFueraDeRango === true,
            k: serie.k,
            porcentaje: serie.valor != null ? Math.round(serie.valor * 1000) / 10 : null,
            etapas: etapasResueltas,
            faltantes: faltantes,
            advertencias: advertencias,
            insuficiente: faltantes.length > 0
        };
    }

    /* Topologia aplicable a un conjunto/recorrido, o null si no esta modelada. */
    function topologiaDe(clave) {
        const cfg = (CONFIG && CONFIG.disponibilidad) || {};
        return (cfg.topologias || {})[clave] || null;
    }

    /* Texto legible de un resultado de topología, con las formulas aplicadas.
       No recorta ni maquilla: si el bruto de serie fue negativo, lo dice. */
    function descripcionTopologia(res) {
        if (!res) return "";
        if (res.valor == null) {
            return res.faltantes && res.faltantes.length
                ? "Datos insuficientes: " + res.faltantes.join("; ")
                : "Datos insuficientes";
        }
        const partes = [];
        (res.etapas || []).forEach(e => {
            if (e.valor == null) return;
            const pct = (e.valor * 100).toFixed(1) + "%";
            if (e.tipo === "paralelo") {
                partes.push(`${e.nombre} (paralelo) ${pct}` + (e.detalle && e.detalle.length ? ` = Σ(Di×Vi)/Vsis con ${e.detalle.join(" + ")}` : ""));
            } else {
                partes.push(`${e.nombre} ${pct}`);
            }
        });
        let txt = partes.join(" → ") +
            ` → serie con k=${res.k} = ${(res.valor * 100).toFixed(1)}%`;
        if (res.linealFueraDeRango) {
            txt += ` (Σ D_i − (k−1) = ${(res.bruto * 100).toFixed(1)}%, fuera de rango; `
                + `se usa Π D_i = ${(res.valor * 100).toFixed(1)}%)`;
        }
        if (res.advertencias && res.advertencias.length) txt += " · " + res.advertencias.join(" · ");
        return txt;
    }

    function disponibilidadSerieLinea(disponibilidades) {
        const vals = (disponibilidades || []).filter(v => v != null && Number.isFinite(Number(v)));
        if (!vals.length) return null;
        const suma = vals.reduce((acc, v) => acc + Number(v), 0);
        const k = vals.length;
        const d = suma - (k - 1) * 100;
        return Math.round(Math.max(0, Math.min(100, d)) * 10) / 10;
    }

    /* ---------- DISPONIBILIDAD DE UNA LÍNEA DE BOMBEO ----------
       Dos cifras DISTINTAS que conviven en el resumen y no deben confundirse:

         · AHORA      estado instantáneo de las bombas del recorrido. Se
                      calcula SIEMPRE con el estado vigente, sin importar el
                      rango de fechas elegido.
         · PERÍODO    (op+sb)/(op+sb+down) de cada bomba en el rango elegido,
                      combinadas en serie con Σ D_i − (k−1)·100.

       El período arrastra las horas Down acumuladas, así que puede ser 85.8 %
       mientras el estado de ahora es DISPONIBLE. Por eso cada tarjeta dice
       explícitamente a qué responde.

       El selector de fechas es el MISMO componente de la ficha de bomba
       (`.historia-toolbar`: Día/Semana/Mes, flechas, etiqueta, Desde/Hasta y
       Restablecer). No se duplica: se reutilizan sus clases y su semántica, y
       las funciones de ventana de fecha que ya existen. */

    /* Período elegido en la línea. null = todavía sin inicializar.
       { desde, hasta, etiqueta, modo } — misma forma que la ficha de bomba. */
    let rangoLinea = null;
    /* Granularidad del selector. Vive fuera para recordarse entre líneas. */
    let granLinea = "diaria";

    /* Persistencia de los filtros de fecha de las fichas (línea/conjunto y
       bomba). Se guarda en localStorage del navegador: es una preferencia de
       lectura, no un dato de negocio. Si el almacenamiento está bloqueado el
       fallo no es crítico y se sigue trabajando en memoria. */
    const PREF_FILTROS_KEY = "energia.bombeo.filtros.v1";

    function leerPrefFiltros() {
        try {
            const raw = window.localStorage.getItem(PREF_FILTROS_KEY);
            if (!raw) return {};
            const obj = JSON.parse(raw);
            return obj && typeof obj === "object" ? obj : {};
        } catch (error) { return {}; }
    }

    function guardarPrefFiltros(parcial) {
        try {
            const actual = leerPrefFiltros();
            const nuevo = Object.assign({}, actual, parcial || {});
            window.localStorage.setItem(PREF_FILTROS_KEY, JSON.stringify(nuevo));
        } catch (error) { /* localStorage bloqueado: no es crítico */ }
    }

    /* Última fecha con histórico, para no ofrecer días futuros. */
    function fechaTopeHistorico(registrosPorBomba) {
        let max = "";
        (registrosPorBomba || []).forEach(regs => (regs || []).forEach(r => {
            const iso = r.fecha ? String(r.fecha).slice(0, 10) : "";
            if (iso && iso > max) max = iso;
        }));
        return max;
    }

    /* Tope de datos del panel abierto. Lo usan las ventanas por defecto para
       recortar el mes/año al último reporte real. */
    let topeLinea = "";

    /* Filtra los registros de una bomba al rango [desde, hasta] inclusive. */
    function registrosEnRango(regs, rango) {
        if (!rango) return regs || [];
        return (regs || []).filter(r => {
            const iso = r.fecha ? String(r.fecha).slice(0, 10) : "";
            return iso && iso >= rango.desde && iso <= rango.hasta;
        });
    }

    /* Ventana por defecto de la línea según la granularidad, replicando la de
       la ficha de bomba:
         Día     -> mes calendario del ancla, RECORTADO al último dato real
         Semana  -> 10 semanas (lunes a domingo) que terminan en el ancla
         Mes     -> año calendario del ancla, RECORTADO al último dato real
       «Ancla» es la última fecha CON datos, nunca la del sistema.
       `tope` es el último día con datos: el mes/año no se dibuja hasta fin de
       mes si todavía no hay registros, porque eso haría creer que el período
       está vacío. */
    function ventanaLineaPorDefecto(gran, ancla, tope) {
        const f = ancla ? fechaDeIso(ancla) : null;
        if (!f) return null;
        /* Nunca se ofrece un «hasta» posterior al último dato disponible. */
        const finReal = tope ? fechaDeIso(String(tope).slice(0, 10)) : f;

        if (gran === "semanal") {
            const lunes = lunesDeFecha(f);
            const domingoFin = sumarDiasFecha(lunes, 6);
            const lunesIni = sumarDiasFecha(domingoFin, -69);
            const finSemana = finReal && finReal < domingoFin ? finReal : domingoFin;
            return {
                desde: isoDe(lunesIni),
                hasta: isoDe(finSemana),
                etiqueta: diaCorto(lunesIni) + " – " + diaCorto(finSemana),
                modo: "10-semanas"
            };
        }
        if (gran === "mensual") {
            const y = f.getUTCFullYear();
            const ini = new Date(Date.UTC(y, 0, 1));
            const finAnio = new Date(Date.UTC(y, 11, 31));
            const fin = finReal && finReal < finAnio ? finReal : finAnio;
            return {
                desde: isoDe(ini),
                hasta: isoDe(fin),
                etiqueta: String(y),
                modo: "anio"
            };
        }
        /* diaria */
        const y = f.getUTCFullYear();
        const m = f.getUTCMonth();
        const nombre = MESES_LARGOS[m];
        const ini = new Date(Date.UTC(y, m, 1));
        const finMes = new Date(Date.UTC(y, m, diasDelMes(y, m)));
        const fin = finReal && finReal < finMes ? finReal : finMes;
        return {
            desde: isoDe(ini),
            hasta: isoDe(fin),
            etiqueta: nombre.charAt(0).toUpperCase() + nombre.slice(1) + " " + y,
            modo: "mes"
        };
    }

    /* Mueve el período UNA unidad natural de la granularidad activa:
         Día     -> 1 mes calendario
         Semana  -> 1 semana (manteniendo la ventana de 10 semanas)
         Mes     -> 1 año
       Un rango personalizado se corre completo, conservando su duración. */
    function desplazarVentanaLinea(direccion) {
        if (!rangoLinea) return null;

        if (rangoLinea.modo === "personalizado") {
            const ini = fechaDeIso(rangoLinea.desde);
            const fin = fechaDeIso(rangoLinea.hasta);
            if (!ini || !fin) return null;
            const dur = Math.round((fin - ini) / 86400000);
            const nuevoIni = sumarDiasFecha(ini, direccion * (dur + 1));
            const nuevoFin = sumarDiasFecha(nuevoIni, dur);
            return {
                desde: isoDe(nuevoIni),
                hasta: isoDe(nuevoFin),
                etiqueta: diaCorto(nuevoIni) + " – " + diaCorto(nuevoFin),
                modo: "personalizado"
            };
        }
        if (granLinea === "semanal") {
            const ini = sumarDiasFecha(fechaDeIso(rangoLinea.desde), direccion * 7);
            const fin = sumarDiasFecha(fechaDeIso(rangoLinea.hasta), direccion * 7);
            if (!ini || !fin) return null;
            return {
                desde: isoDe(ini),
                hasta: isoDe(fin),
                etiqueta: diaCorto(ini) + " – " + diaCorto(fin),
                modo: "10-semanas"
            };
        }
        if (granLinea === "mensual") {
            const base = fechaDeIso(rangoLinea.desde);
            if (!base) return null;
            return ventanaLineaPorDefecto("mensual",
                isoDe(new Date(Date.UTC(base.getUTCFullYear() + direccion, 0, 1))), topeLinea);
        }
        const base = fechaDeIso(rangoLinea.desde);
        if (!base) return null;
        return ventanaLineaPorDefecto("diaria",
            isoDe(new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + direccion, 1))), topeLinea);
    }

    /* Recorta cada bomba a SU último día con reporte. Es la base del «último
       turno»: la misma para la tarjeta, las píldoras por bomba y la cajita del
       paralelo. NO depende del rango elegido en el selector. */
    function historicosDeUltimoTurno(porBomba) {
        const historicos = {};
        const fechas = [];
        Object.keys(porBomba || {}).forEach(cod => {
            const regs = porBomba[cod] || [];
            const dia = fechaUltimoRegistro(regs);
            if (!dia) { historicos[cod] = []; return; }
            fechas.push(dia);
            historicos[cod] = regs.filter(r => String(r.fecha || "").slice(0, 10) === dia);
        });
        return { historicos: historicos, fechas: fechas };
    }

    /* Calcula ambas cifras y repinta SOLO las tarjetas, sin reconstruir el
       panel: así la barra de fechas no pierde el foco mientras se edita. */
    function refrescarDisponibilidadLinea(idsBombas, historicos) {
        const panel = document.querySelector("#linea-detalle [data-linea-panel]");
        if (!panel) return;
        const ids = (idsBombas || []).filter(Boolean);
        const hist = historicos || [];

        /* --- AHORA ---
           El COLOR del conjunto sigue saliendo del estado vigente (una bomba
           Down pinta rojo todo el conjunto). El PORCENTAJE, en cambio, es
           disponibilidad y sale de las HORAS: un estado Down no debe convertir
           el histórico en 0 %.

           Dos cifras distintas y complementarias:
             · "Disponibilidad actual"  -> disponibilidad del ÚLTIMO reporte
                                           diario de cada posición (las horas
                                           mandan; el estado solo colorea).
             · "Disponibilidad del período" -> mismo cálculo sobre el rango
                                           elegido, con la topología aplicada.
           Ambas usan la MISMA metodología (serie/paralelo/mixto). */
        const estaciones = (operationalMapState && operationalMapState.stations) || [];
        const estados = ids.map(id => {
            const s = estaciones.find(x => coincideCodigoBomba(x, id));
            return s && s.estado ? normalizarEstado(s.estado) : null;
        });
        const conEstado = estados.filter(Boolean);
        let ahoraColor = null;
        if (conEstado.length) {
            const disponibles = conEstado.filter(e => e === "operativo" || e === "standby").length;
            ahoraColor = disponibles === conEstado.length ? 100 : 0;
        }

        const topologia = panel.__topologia || null;
        const posiciones = panel.__posiciones || null;
        const porBomba = panel.__historicosPorBomba || {};
        if (!Object.keys(porBomba).length && ids.length) {
            /* Respaldo: si la topología no dejó el mapa, se arma aquí. */
            ids.forEach((id, i) => { porBomba[String(id)] = hist[i] || []; });
        }

        /* --- PORCENTAJE DEL ÚLTIMO REPORTE ---
           Para cada posición se toma su ÚLTIMO día con datos. Si las bombas
           tienen fechas distintas, se avisa del desfase: el resultado no es
           una medición simultánea.
           IMPORTANTE: este cálculo NO depende del rango elegido. El selector
           de fechas solo mueve «Disponibilidad del período». */
        const ultimoTurno = historicosDeUltimoTurno(porBomba);
        const ahoraFechas = ultimoTurno.fechas;
        let ahoraPct = null;
        let ahoraDetalle = "";
        if (topologia) {
            const res = evaluarTopologia(topologia, ultimoTurno.historicos, null);
            ahoraPct = res.porcentaje;
            ahoraDetalle = descripcionTopologia(res);
        } else {
            /* Sin topología declarada: serie simple sobre el último reporte. */
            const valores = [];
            ids.forEach(id => {
                const regs = ultimoTurno.historicos[String(id)] || [];
                const d = disponibilidadDeHoras(acumuladoHistorico(regs));
                if (d.valor != null) valores.push(d.valor);
            });
            const serie = disponibilidadSerie(valores);
            ahoraPct = serie.valor != null ? Math.round(serie.valor * 1000) / 10 : null;
            ahoraDetalle = serie.valor != null
                ? `${valores.length} bomba(s) en serie · ${valores.map(v => (v * 100).toFixed(1) + "%").join(" + ")} − ${valores.length - 1}`
                : "";
        }

        /* --- PORCENTAJE DEL PERÍODO ---
           Igual que el de «ahora», pero con TODOS los registros del rango
           elegido. Nunca se reemplaza por el del último día. */
        let periodo = null;
        let detallePeriodo = "Sin histórico en el rango elegido";
        if (topologia) {
            const res = evaluarTopologia(topologia, porBomba, rangoLinea);
            periodo = res.porcentaje;
            detallePeriodo = descripcionTopologia(res);
        } else {
            const porBombaRango = ids.map((id, i) => {
                const regs = registrosEnRango(porBomba[String(id)] || hist[i] || [], rangoLinea);
                const d = disponibilidadDeHoras(acumuladoHistorico(regs));
                return { id, registros: regs.length, disp: d.valor };
            });
            const conDatos = porBombaRango.filter(b => b.disp != null);
            const serie = disponibilidadSerie(conDatos.map(b => b.disp));
            periodo = serie.valor != null ? Math.round(serie.valor * 1000) / 10 : null;
            detallePeriodo = conDatos.length
                ? conDatos.map(b => `${b.id} ${(b.disp * 100).toFixed(1)}%`).join(" · ") +
                  ` → Σ D_i − (k−1) con k=${conDatos.length}`
                : "Sin histórico en el rango elegido";
        }

        const valor = (sel, v) => {
            const b = panel.querySelector(`${sel} .linea-indicador-valor`);
            if (b) b.textContent = v != null ? v + "%" : "Datos insuficientes";
        };
        const fijarTitulo = (sel, titulo) => {
            const card = panel.querySelector(sel);
            if (card) card.title = titulo;
        };

        valor("[data-disp-ahora]", ahoraPct);
        const fechasUnicas = Array.from(new Set(ahoraFechas)).sort();
        const desfase = fechasUnicas.length > 1
            ? ` Fechas distintas (${fechasUnicas.join(", ")}): no es una medición simultánea.`
            : (fechasUnicas.length === 1 ? ` Último reporte: ${fechasUnicas[0]}.` : "");
        /* La nota bajo el porcentaje dice de qué turno sale el dato: es lo que
           el usuario necesita para saber si está viendo el día vigente. */
        const notaAhora = panel.querySelector("[data-disp-nota-ahora]");
        if (notaAhora) {
            if (!fechasUnicas.length) {
                notaAhora.textContent = "Sin reportes";
            } else if (fechasUnicas.length === 1) {
                notaAhora.textContent = "Último reporte " + fechasUnicas[0];
            } else {
                notaAhora.textContent = "Reportes del " + fechasUnicas[0] + " al " + fechasUnicas[fechasUnicas.length - 1];
            }
        }
        fijarTitulo("[data-disp-ahora]",
            ahoraPct != null
                ? `Disponibilidad del último reporte diario: (operativas + standby) / total de horas. ` +
                  `El estado actual (${ahoraColor === 100 ? "operativo" : "con alguna bomba Down"}) solo determina el color.` +
                  desfase + (ahoraDetalle ? " " + ahoraDetalle : "")
                : "Datos insuficientes: falta el reporte diario de alguna posición.");

        valor("[data-disp-periodo]", periodo);
        fijarTitulo("[data-disp-periodo]",
            periodo != null
                ? `Disponibilidad del período elegido, con la topología del recorrido. ${detallePeriodo}`
                : detallePeriodo);

        /* Referencia breve al rango bajo el porcentaje, para que se sepa sobre
           qué fechas se calculó sin tener que leer los inputs. */
        const ref = panel.querySelector("[data-disp-rango]");
        if (ref) {
            ref.textContent = rangoLinea
                ? diaCorto(fechaDeIso(rangoLinea.desde)) + " – " + diaCorto(fechaDeIso(rangoLinea.hasta))
                : "Sin fechas con histórico";
        }

        /* --- DISPONIBILIDAD POR BOMBA (último dato registrado) ---
           Cada bomba del conjunto muestra su propia disponibilidad diaria,
           calculada con las horas de SU último reporte. Es el dato que entra
           a la fórmula; el porcentaje del conjunto no lo reemplaza. */
        pintarDisponibilidadPorBomba(panel, porBomba);

        /* --- BLOQUE EN PARALELO ---
           El resultado de Σ(Di×Vi)/Vsis se muestra AL FINAL del paralelo, que
           es donde nace: es la entrada de la cadena en serie, no un dato del
           conjunto completo.
           Se calcula con el ÚLTIMO TURNO REPORTADO, no con el rango elegido:
           el selector de fechas solo afecta a «Disponibilidad del período». */
        pintarBloqueParalelo(panel, topologia, porBomba);
    }

    /* Escribe el valor del bloque en paralelo junto a la marca de unión.
       Usa el último reporte de cada posición, igual que las píldoras por
       bomba y la tarjeta de «último turno». */
    function pintarBloqueParalelo(panel, topologia, porBomba) {
        const caja = panel.querySelector("[data-disp-paralelo]");
        if (!caja) return;
        const etq = caja.querySelector(".linea-bloque-disp-valor");
        if (!etq) return;
        const etapaParalelo = ((topologia && topologia.etapas) || [])
            .find(e => e.tipo === "paralelo");
        if (!etapaParalelo) { caja.hidden = true; return; }
        caja.hidden = false;
        const ultimo = historicosDeUltimoTurno(porBomba);
        const res = evaluarTopologia({ etapas: [etapaParalelo] }, ultimo.historicos, null);
        if (res.valor == null) {
            etq.textContent = "Sin datos";
            etq.classList.add("is-sin-dato");
            caja.title = "Datos insuficientes: " + (res.faltantes || []).join("; ");
            return;
        }
        etq.classList.remove("is-sin-dato");
        etq.textContent = res.porcentaje + "%";
        /* El bloque se evalúa solo, así que el texto útil es su propia fórmula:
           no hace falta la coletilla de «serie con k=1». */
        const etapa = (res.etapas || [])[0] || {};
        const fechasUnicas = Array.from(new Set(ultimo.fechas)).sort();
        caja.title = `Disponibilidad del bloque en paralelo: Σ(Di×Vi)/Vsis`
            + (etapa.detalle && etapa.detalle.length ? ` con ${etapa.detalle.join(" + ")}` : "")
            + ` = ${etapa.valor != null ? (etapa.valor * 100).toFixed(1) : "--"}%`
            + (fechasUnicas.length ? ` · Último reporte: ${fechasUnicas.join(", ")}` : "");
    }

    /* Pinta la disponibilidad individual de cada bomba del panel, tanto en la
       lista como en los nodos del recorrido (mismo `data-disp-bomba`).
       Se usa el último reporte de cada una: si faltan horas, «Sin reporte»
       en lugar de 0 %. El color acompaña al valor, no al estado de la bomba. */
    function pintarDisponibilidadPorBomba(panel, porBomba) {
        const mapa = historicosDeUltimoTurno(porBomba).historicos;
        const colorDe = pct => {
            if (pct == null) return "#8a939b";
            if (pct >= 90) return "#30903A";
            if (pct >= 70) return "#00649E";
            if (pct >= 50) return "#BEA791";
            return "#BC3D17";
        };
        panel.querySelectorAll("[data-disp-bomba]").forEach(el => {
            const id = el.getAttribute("data-disp-bomba");
            const delDia = mapa[String(id)] || [];
            const dia = delDia.length ? fechaUltimoRegistro(delDia) : null;
            if (!dia) {
                el.textContent = "Sin reporte";
                el.classList.add("is-sin-dato");
                el.style.removeProperty("color");
                el.style.removeProperty("border-color");
                el.style.removeProperty("background");
                el.title = "No hay reporte diario para esta bomba.";
                return;
            }
            const acc = acumuladoHistorico(delDia);
            const d = disponibilidadDeHoras(acc);
            el.classList.remove("is-sin-dato");
            if (d.valor == null) {
                el.textContent = "Datos insuficientes";
                el.classList.add("is-sin-dato");
                el.title = `Último reporte ${dia}: ${d.motivo || "sin horas"}.`;
                return;
            }
            const pct = Math.round(d.valor * 1000) / 10;
            const color = colorDe(pct);
            el.textContent = pct + "%";
            el.style.color = color;
            el.style.borderColor = color + "59";
            el.style.background = color + "14";
            el.title = `Último reporte ${dia}: (${acc.horasOperacion} op + ${acc.horasStandby} sb) / ${acc.totalHoras} h = ${pct}%`;
        });
    }

    /* Carga los históricos de las bombas y refresca las tarjetas. */
    function cargarDisponibilidadLinea(lineaId, idsBombas, opciones) {
        const ids = (idsBombas || []).filter(Boolean);
        const panel = document.querySelector("#linea-detalle [data-linea-panel]");
        if (!panel) return;
        const opts = opciones || {};
        /* Topología: si el conjunto declara una, el porcentaje se calcula por
           bloques (paralelo primero, luego serie). Si no, se mantiene el
           cálculo anterior en serie simple. */
        panel.__topologia = opts.topologia || null;
        panel.__posiciones = opts.posiciones || null;
        if (!ids.length) { refrescarDisponibilidadLinea([], []); return; }

        Promise.all(ids.map(id =>
            getHistorialEstacion(id)
                .then(data => (data && data.registros) || [])
                .catch(() => [])
        )).then(historicos => {
            /* El panel pudo cerrarse o cambiar de línea mientras llegaban las
               respuestas: solo se escribe si sigue mostrando la misma. */
            const vivo = document.querySelector("#linea-detalle [data-linea-panel]");
            if (!vivo || vivo.getAttribute("data-linea-panel") !== String(lineaId)) return;

            /* Mapa código -> registros, para que la topología consulte por
               posición sin depender del orden de los ids. */
            const porBomba = {};
            ids.forEach((id, i) => { porBomba[String(id)] = historicos[i] || []; });
            vivo.__historicosPorBomba = porBomba;
            vivo.__idsBombas = ids;

            const tope = fechaTopeHistorico(historicos);
            topeLinea = tope;
            const fondo = historicos.reduce((min, regs) => {
                (regs || []).forEach(r => {
                    const iso = r.fecha ? String(r.fecha).slice(0, 10) : "";
                    if (iso && (!min || iso < min)) min = iso;
                });
                return min;
            }, "");

            /* Período inicial: se RESTAURA el último filtro usado (persiste
               entre líneas, conjuntos y bombas). Solo si no hay preferencia
               guardada, o si quedó fuera de los datos de este panel, se usa la
               ventana por defecto recortada al último reporte real. */
            if (!rangoLinea) {
                const pref = leerPrefFiltros();
                const guardado = pref.linea;
                const valido = guardado && guardado.desde && guardado.hasta
                    && (!fondo || guardado.desde >= fondo)
                    && (!tope || guardado.desde <= tope);
                if (valido) {
                    rangoLinea = {
                        desde: guardado.desde,
                        hasta: (!tope || guardado.hasta > tope) ? tope : guardado.hasta,
                        etiqueta: guardado.etiqueta || (diaCorto(fechaDeIso(guardado.desde)) + " – " + diaCorto(fechaDeIso(guardado.hasta))),
                        modo: guardado.modo || "personalizado"
                    };
                } else {
                    rangoLinea = ventanaLineaPorDefecto(granLinea, tope, tope);
                }
                if (pref.gran) granLinea = pref.gran;
            }

            const inpD = vivo.querySelector("[data-disp-desde]");
            const inpH = vivo.querySelector("[data-disp-hasta]");
            const etq = vivo.querySelector("[data-disp-etiqueta]");
            const chip = vivo.querySelector("[data-disp-chip]");
            const btnPrev = vivo.querySelector('[data-disp-nav="prev"]');
            const btnNext = vivo.querySelector('[data-disp-nav="next"]');

            /* Toda ventana elegida se guarda: así al pasar de la ficha de una
               línea a otra (o a una bomba) no hay que volver a escribir las
               fechas. */
            const persistir = () => {
                guardarPrefFiltros({
                    linea: rangoLinea ? { desde: rangoLinea.desde, hasta: rangoLinea.hasta, etiqueta: rangoLinea.etiqueta, modo: rangoLinea.modo } : null,
                    gran: granLinea
                });
            };

            /* Los inputs SIEMPRE reflejan el período: así etiqueta, fechas y
               botones no pueden desincronizarse. Se limpia `editado` porque
               el valor ya lo manda el estado, no el usuario. */
            const sincronizar = () => {
                if (etq) etq.textContent = rangoLinea ? rangoLinea.etiqueta : "[POR DEFINIR]";
                if (chip) chip.hidden = !rangoLinea || rangoLinea.modo !== "personalizado";
                if (inpD) {
                    if (fondo) inpD.min = fondo;
                    if (tope) inpD.max = tope;
                    inpD.value = rangoLinea ? rangoLinea.desde : "";
                    delete inpD.dataset.editado;
                }
                if (inpH) {
                    if (fondo) inpH.min = fondo;
                    if (tope) inpH.max = tope;
                    inpH.value = rangoLinea ? rangoLinea.hasta : "";
                    delete inpH.dataset.editado;
                }
                /* Flechas: se deshabilitan cuando el período vecino ya no
                   tocaría datos del histórico. */
                if (btnPrev && rangoLinea) {
                    const v = desplazarVentanaLinea(-1);
                    const activo = !!v && !!fondo && v.hasta >= fondo;
                    btnPrev.disabled = !activo;
                    btnPrev.title = activo ? "Periodo anterior" : "No hay datos anteriores";
                }
                if (btnNext && rangoLinea) {
                    const v = desplazarVentanaLinea(1);
                    const activo = !!v && !!tope && v.desde <= tope;
                    btnNext.disabled = !activo;
                    btnNext.title = activo ? "Periodo siguiente" : "No hay datos posteriores";
                }
            };

            const repintar = () => {
                sincronizar();
                persistir();
                refrescarDisponibilidadLinea(ids, historicos);
            };

            /* Granularidad: Día / Semana / Mes. Al cambiarla se recalcula la
               ventana por defecto de esa unidad, anclada en la última fecha
               con datos, igual que en la ficha de bomba. */
            vivo.querySelectorAll("[data-disp-gran]").forEach(tab => {
                tab.classList.toggle("is-active", tab.dataset.dispGran === granLinea);
                tab.setAttribute("aria-selected", tab.dataset.dispGran === granLinea ? "true" : "false");
                tab.addEventListener("click", () => {
                    const gran = tab.dataset.dispGran;
                    if (gran === granLinea) return;
                    granLinea = gran;
                    vivo.querySelectorAll("[data-disp-gran]").forEach(t => {
                        const on = t.dataset.dispGran === gran;
                        t.classList.toggle("is-active", on);
                        t.setAttribute("aria-selected", on ? "true" : "false");
                    });
                    rangoLinea = ventanaLineaPorDefecto(granLinea, tope, tope);
                    repintar();
                });
            });

            if (btnPrev) {
                btnPrev.addEventListener("click", () => {
                    const v = desplazarVentanaLinea(-1);
                    if (!v) return;
                    rangoLinea = v;
                    repintar();
                });
            }
            if (btnNext) {
                btnNext.addEventListener("click", () => {
                    const v = desplazarVentanaLinea(1);
                    if (!v) return;
                    rangoLinea = v;
                    repintar();
                });
            }

            /* La etiqueta vuelve al período por defecto de la granularidad. */
            if (etq) {
                etq.addEventListener("click", () => {
                    rangoLinea = ventanaLineaPorDefecto(granLinea, tope);
                    repintar();
                });
            }

            /* Desde / Hasta personalizados. Se acotan al histórico real. */
            const aplicar = () => {
                if (!inpD || !inpH) return;
                let d1 = inpD.value;
                let d2 = inpH.value;
                if (!d1 || !d2) return;
                if (d1 > d2) { const t = d1; d1 = d2; d2 = t; }
                if (fondo && d1 < fondo) d1 = fondo;
                if (tope && d2 > tope) d2 = tope;
                rangoLinea = {
                    desde: d1, hasta: d2,
                    etiqueta: diaCorto(fechaDeIso(d1)) + " – " + diaCorto(fechaDeIso(d2)),
                    modo: "personalizado"
                };
                repintar();
            };
            if (inpD) inpD.addEventListener("change", aplicar);
            if (inpH) inpH.addEventListener("change", aplicar);

            if (vivo.querySelector("[data-disp-reset]")) {
                vivo.querySelector("[data-disp-reset]").addEventListener("click", () => {
                    rangoLinea = ventanaLineaPorDefecto(granLinea, tope);
                    repintar();
                });
            }

            repintar();
        });
    }

    /* ---------- PANEL DE UNA LÍNEA DE BOMBEO ----------
       Orden pedido: encabezado → resumen → recorrido → tramos afectados →
       estaciones y bombas.

       QUÉ SE RETIRÓ Y POR QUÉ
         - El ID repetido bajo el nombre: el título ya lo es.
         - Las tarjetas de diámetro, caudal, material y actualización: son
           campos del registro, no información de operación, y varios llegan
           vacíos («-- in», «[MATERIAL]», «[FECHA]»).
         - La nota de `flujo.direccion`: era una referencia al código.
         - Las distancias «0 m» de cada estación: se pintaban aunque no
           hubiera distancia registrada.

       LO QUE NO SE INVENTA
         - Las conexiones hidráulicas. «Bombas en serie» solo dice SÍ cuando
           el corredor declara `grupos` en CONFIG.geometria.corredores; si no,
           dice «Sin confirmar».
         - El motivo de una indisponibilidad. Solo se escribe lo que respalde
           un dato: el estado de la bomba y su pertenencia a la línea.
         - El estado global. Si la línea no trae estado propio y no hay bomba
           de la que derivarlo, se muestra «Sin información», no «Down». */

    /* ---------- FICHA DE UN CONJUNTO DE BOMBEO ----------
       EWP L5 y L6 son dos ramales de fondo que confluyen en la misma posición
       del nivel −20 y desde ahí comparten la continuación hacia Retención.

       Pulsar CUALQUIER tramo del conjunto (los dos ramales, la continuación
       común o el tramo final) abre este mismo resumen: dos entradas en
       paralelo, una unión y una sola salida. Los equipos se resuelven contra
       BomEstaciones en cada render, así que reemplazar una bomba cambia el
       código mostrado sin tocar la geometría ni las conexiones. */
    function showConjunto(conjunto, lineId) {
        const detail = document.getElementById("linea-detalle");
        if (!detail) return;

        const propias = conjunto.lineas || [];
        const miLinea = (operationalMapState.lines || []).find(l => l.id === lineId);
        const ramales = ramalesDeConjunto(conjunto);
        const etapas = etapasComunesDeConjunto(conjunto);
        const nom = (CONFIG && CONFIG.nomenclatura) || {};
        const sepBomba = nom.separadorBomba != null ? nom.separadorBomba : " · ";
        const textoBomba = nom.textoBomba != null ? nom.textoBomba : "Bomba";

        /* ---- Equipos únicos del conjunto: los de origen y las etapas comunes. */
        const equipos = [];
        const agregarEquipo = est => {
            if (!est) return;
            const cod = String(est.id == null ? "" : est.id).trim();
            if (!cod || equipos.indexOf(cod) !== -1) return;
            equipos.push(cod);
        };
        ramales.forEach(r => agregarEquipo(r.estacion));
        etapas.forEach(e => agregarEquipo(e.estacion));

        /* ---- Longitud del conjunto: ambos ramales + UNA copia de la
           continuación común. Contar los tramos compartidos dos veces
           duplicaría la longitud real de la tubería. */
        const longitudDeTramo = idTramo => {
            const l = (operationalMapState.lines || []).find(x => x.id === idTramo);
            return l ? (lineLength(l) || 0) : 0;
        };
        let longitudTotal = 0;
        ramales.forEach(r => { longitudTotal += longitudDeTramo(r.lineaId); });
        etapas.forEach(e => { longitudTotal += longitudDeTramo(e.lineaId); });
        const longitud = longitudTotal > 0 ? Math.round(longitudTotal) : null;

        /* ---- Estado general: basta una bomba Down, evaluada con las bombas
           vigentes (nunca con códigos fijos). */
        const down = equipos
            .map(cod => (operationalMapState.stations || []).find(s => coincideCodigoBomba(s, cod)) || null)
            .find(s => s && s.estado && normalizarEstado(s.estado) === "down") || null;
        const tajo = (miLinea && miLinea.tajo)
            || (operationalMapState.lines || [])
                .filter(l => propias.indexOf(l.id) !== -1)
                .map(l => l.tajo)
                .find(t => t && t !== "[POR DEFINIR]")
            || "[TAJO]";

        const posicionUnion = etapas.length
            ? etapas[0].nombreBase
            : nombreBaseTramo(conjunto.nombre, "-20");

        /* ---- Nodo y conector, con las mismas clases que la ficha de línea.
           Cada nodo de bomba lleva un hueco para su disponibilidad: se rellena
           después con `pintarDisponibilidadPorBomba`, cuando llegan las horas. */
        const nodoConjunto = (nombre, papel, est, extra) => {
            const clave = est ? normalizarEstado(est.estado) : null;
            const info = clave ? (CONFIG.estadosEstacion[clave] || {}) : {};
            const color = info.color || "#b9c2c9";
            const clase = "linea-nodo" + (extra ? " " + extra : "") + (est ? "" : " is-sin-dato");
            const disp = est
                ? `<span class="linea-nodo-disp" data-disp-bomba="${escaparAtributo(est.id)}">--</span>`
                : "";
            const cuerpo = `<span class="linea-nodo-punto" style="--nodo-color:${color}"></span>
                       <span class="linea-nodo-txt"><b>${escaparAtributo(nombre)}</b><em>${escaparAtributo(papel)}</em></span>${disp}`;
            return est
                ? `<button type="button" class="${clase}" data-linea-estacion="${escaparAtributo(est.id)}"
                        title="Abrir la ficha de ${escaparAtributo(est.id)}">${cuerpo}</button>`
                : `<span class="${clase}">${cuerpo}</span>`;
        };
        const conector = pres => {
            const clases = ["linea-conector"];
            if (pres) {
                clases.push("is-" + String(pres.clave || "sin-dato").replace(/\s+/g, "-"));
                if (pres.anima) clases.push("is-animado");
            }
            const color = pres ? pres.color : "#c8d0d6";
            return `<span class="${clases.join(" ")}" style="--conector-color:${color}" aria-hidden="true"></span>`;
        };

        /* ---- Abanico: un renglón por ramal de alimentación. */
        const filasRamal = ramales.map(r => {
            const pres = estadoDeTramo(r.fila);
            const etiquetaBomba = r.nombreBase
                ? etiquetaTramoDinamica({ nombreBase: r.nombreBase, estacion: r.estacion })
                : (r.estacion ? String(r.estacion.id) : r.esquema);
            const origen = (r.recorrido && r.recorrido.origen) || ("Fondo " + conjunto.nombre);
            const afectado = pres.clave === "down";
            return `<div class="linea-ramal${afectado ? " is-afectado" : ""}">
                ${nodoConjunto(origen, "Origen", null, "is-extremo")}
                ${conector(pres)}
                ${nodoConjunto(etiquetaBomba, "Bomba de fondo · " + r.esquema, r.estacion, "is-bomba")}
                ${conector(pres)}
            </div>`;
        }).join("");

        /* ---- Unión y continuación común, dibujadas UNA sola vez.
           El nodo de unión YA representa la primera etapa común (−20), así que
           la continuación solo añade los tramos siguientes: conector de la
           etapa i → posición de la etapa i+1, y el destino al final. */
        const nodoUnion = nodoConjunto(
            posicionUnion + (etapas[0] && etapas[0].estacion ? sepBomba + textoBomba + " " + etapas[0].estacion.id : ""),
            "Unión y etapa común", etapas[0] ? etapas[0].estacion : null, "is-bomba is-union"
        );
        const continuacionHtml = etapas.length
            ? etapas.map((e, i) => {
                const pres = e.presentacion;
                const esUltima = i === etapas.length - 1;
                const salida = conector(pres);
                if (esUltima) {
                    return salida + nodoConjunto(conjunto.destino, "Destino", null, "is-extremo");
                }
                const siguiente = etapas[i + 1];
                const etiqueta = siguiente.nombreBase + (siguiente.estacion
                    ? sepBomba + textoBomba + " " + siguiente.estacion.id
                    : "");
                return salida + nodoConjunto(etiqueta, "Etapa común posterior", siguiente.estacion, "is-bomba");
            }).join("")
            : "";

        const recorridoConjuntoHtml = `<div class="linea-recorrido is-conjunto">
            <div class="linea-ramales">${filasRamal}</div>
            <div class="linea-union-marca">
                <div class="linea-bloque-disp" data-disp-paralelo title="Disponibilidad del bloque en paralelo">
                    <span class="linea-bloque-disp-etq">Paralelo</span>
                    <b class="linea-bloque-disp-valor">--</b>
                </div>
            </div>
            <div class="linea-continuacion">
                ${nodoUnion}
                ${continuacionHtml}
            </div>
        </div>`;

        /* ---- Tramos afectados: cada tramo del conjunto UNA vez. */
        const filasAfectadas = [];
        const agregarAfectado = (desde, hasta, fila, pres) => {
            if (!pres || pres.clave === "operativo") return;
            const est = fila ? fila.estacion : null;
            const motivoRegistrado = est ? (est.motivoEstado || est.motivo || null) : null;
            const codigo = est ? String(est.id) : "[POR DEFINIR]";
            filasAfectadas.push({
                tramo: `${desde} → ${hasta}`,
                estado: pres.etiqueta,
                color: pres.color,
                equipo: codigo + (est && est.nivel ? " · " + est.nivel : ""),
                motivo: motivoRegistrado || (est
                    ? `Motivo no registrado. Estado reportado de la bomba: «${pres.etiqueta}».`
                    : "La posición no tiene bomba asignada. Motivo no registrado.")
            });
        };
        ramales.forEach(r => agregarAfectado(
            (r.recorrido && r.recorrido.origen) || "Fondo",
            (r.tramo && r.tramo.hasta) || "-20",
            r.fila, estadoDeTramo(r.fila)
        ));
        etapas.forEach(e => agregarAfectado(e.desde, e.hasta, e.fila, e.presentacion));

        const tramosHtml = filasAfectadas.length
            ? `<div class="linea-tabla-caja">
                   <table class="linea-tabla">
                       <thead><tr><th scope="col">Tramo</th><th scope="col">Estado</th><th scope="col">Bomba asociada</th><th scope="col">Motivo</th></tr></thead>
                       <tbody>${filasAfectadas.map(f => `<tr>
                           <td data-label="Tramo">${escaparAtributo(f.tramo)}</td>
                           <td data-label="Estado"><span class="linea-estado-pillo" style="--pill-color:${f.color}">${escaparAtributo(f.estado)}</span></td>
                           <td data-label="Bomba">${escaparAtributo(f.equipo)}</td>
                           <td data-label="Motivo">${escaparAtributo(f.motivo)}</td>
                       </tr>`).join("")}</tbody>
                   </table>
               </div>`
            : `<p class="linea-nota linea-nota-ok"><i class="fas fa-check-circle" aria-hidden="true"></i>
                   Con los datos disponibles no hay tramos afectados en este conjunto.</p>`;

        /* ---- Bombas del conjunto, cada una UNA vez, con su estado real. */
        const filasBombas = [];
        ramales.forEach(r => {
            if (r.estacion) filasBombas.push({ est: r.estacion, papel: "Alimentación " + r.esquema + " · en paralelo" });
        });
        etapas.forEach((e, i) => {
            if (e.estacion) filasBombas.push({ est: e.estacion, papel: i === 0 ? "Etapa común · unión" : "Etapa común posterior" });
        });

        const estacionesHtml = filasBombas.length
            ? `<ul class="linea-estaciones">
                   ${filasBombas.map(b => {
                       const est = b.est;
                       const clave = est.estado ? normalizarEstado(est.estado) : null;
                       const info = clave ? (CONFIG.estadosEstacion[clave] || {}) : {};
                       const pill = est.estado
                           ? `<span class="linea-estacion-estado" style="--pill-color:${info.color || "#6c757d"}">${escaparAtributo(info.label || est.estado)}</span>`
                           : `<span class="linea-estacion-estado is-sin-dato">Sin información</span>`;
                       return `<li class="linea-estacion" data-linea-id="${escaparAtributo(est.lineaId || "")}">
                              <button type="button" class="linea-estacion-btn" data-linea-estacion="${escaparAtributo(est.id)}">
                                  <span class="linea-estacion-punto" style="--punto-color:${info.color || "#6c757d"}"></span>
                                  <span class="linea-estacion-txt">
                                      <b>${escaparAtributo(est.id)}</b>
                                      <em>${escaparAtributo(b.papel)}${est.nivel ? " · " + escaparAtributo(est.nivel) : ""}</em>
                                  </span>
                                  <span class="linea-estacion-disp" data-disp-bomba="${escaparAtributo(est.id)}">--</span>
                                  ${pill}
                              </button>
                          </li>`;
                   }).join("")}
               </ul>`
            : `<p class="linea-nota"><i class="fas fa-exclamation-triangle" aria-hidden="true"></i>
                   Este conjunto no tiene bombas asignadas en la lista de estaciones.</p>`;

        /* ---- Configuración: «N bombas en serie» no describe este arreglo. */
        const etapasComunesN = etapas.filter(e => e.estacion).length;
        const serieHtml = `<div class="linea-serie is-si">
            <span class="linea-serie-etiqueta">Configuración</span>
            <b class="linea-serie-valor">Paralelo + serie</b>
            <span class="linea-serie-detalle">${escaparAtributo(
                `${ramales.length} bombas de alimentación en paralelo` +
                (etapasComunesN ? ` + ${etapasComunesN} etapas comunes posteriores` : "")
            )}</span>
        </div>`;

        const barraPeriodoIndicadoresHtml = `<div class="historia-toolbar linea-toolbar" data-toolbar>
                <div class="ht-grupo ht-gran" role="tablist" aria-label="Granularidad del período">
                    <button type="button" class="is-active" data-disp-gran="diaria" role="tab" aria-selected="true">Día</button>
                    <button type="button" data-disp-gran="semanal" role="tab" aria-selected="false">Semana</button>
                    <button type="button" data-disp-gran="mensual" role="tab" aria-selected="false">Mes</button>
                </div>
                <div class="ht-grupo ht-nav">
                    <button type="button" class="ht-flecha" data-disp-nav="prev" aria-label="Periodo anterior"><i class="fas fa-chevron-left"></i></button>
                    <button type="button" class="ht-etiqueta" data-disp-etiqueta title="Volver al período por defecto">[POR DEFINIR]</button>
                    <button type="button" class="ht-flecha" data-disp-nav="next" aria-label="Periodo siguiente"><i class="fas fa-chevron-right"></i></button>
                </div>
                <div class="ht-grupo ht-rango">
                    <label class="ht-campo">Desde
                        <input type="date" data-disp-desde aria-label="Fecha desde">
                    </label>
                    <label class="ht-campo">Hasta
                        <input type="date" data-disp-hasta aria-label="Fecha hasta">
                    </label>
                    <span class="ht-chip" data-disp-chip hidden>Rango personalizado</span>
                    <button type="button" class="ht-reset" data-disp-reset title="Volver al período por defecto"><i class="fas fa-undo"></i> Restablecer</button>
                </div>
            </div>

            <div class="linea-indicadores">
                <div class="linea-indicador" data-disp-ahora>
                    <span class="linea-indicador-etq" title="Disponibilidad del último turno reportado: (operativas + standby) / total de horas">Disponibilidad último turno</span>
                    <b class="linea-indicador-valor">--</b>
                    <small class="linea-indicador-nota" data-disp-nota-ahora>Según el último reporte</small>
                </div>
                <div class="linea-indicador" data-disp-periodo>
                    <span class="linea-indicador-etq" title="Disponibilidad del período elegido, combinada en serie">Disponibilidad del período</span>
                    <b class="linea-indicador-valor">--</b>
                    <small class="linea-indicador-nota" data-disp-rango>--</small>
                </div>
            </div>`;

        /* ---- Nota de alimentación. Describe la configuración, no calcula
           caudal ni disponibilidad; solo añade el aviso si un ramal queda
           afectado. */
        const ramalesAfectados = ramales.filter(r => estadoDeTramo(r.fila).clave === "down");
        const notaAlimentacionHtml = `<p class="linea-nota">
                   <i class="fas fa-info-circle" aria-hidden="true"></i>
                   L5 y L6 alimentan una continuación común. Según la configuración indicada,
                   cada bomba del fondo aporta la mitad de la capacidad prevista de alimentación.
               </p>`
            + (ramalesAfectados.length
                ? `<p class="linea-nota linea-nota-alerta">
                   <i class="fas fa-exclamation-triangle" aria-hidden="true"></i>
                   ${escaparAtributo(ramalesAfectados.map(r => r.esquema).join(" y "))}
                   ${ramalesAfectados.length === 1 ? "está afectado" : "están afectados"}: la alimentación queda reducida.
               </p>`
                : "");

        const tituloConjunto = `${conjunto.sistema} · ${conjunto.nombre} → ${conjunto.destino}`;

        detail.innerHTML = `<div class="card-institutional linea-panel" data-linea-panel="${escaparAtributo(conjunto.id)}">
            <header class="linea-head">
                <div class="linea-head-txt">
                    <h4 class="linea-titulo">${escaparAtributo(tituloConjunto)}</h4>
                    <p class="linea-subtitulo">${escaparAtributo(conjunto.nombre)} · conjunto de bombeo</p>
                </div>
                <span class="linea-estado-grande" style="--estado-bg:${down ? "#BC3D17" : "#30903A"}">${escaparAtributo(down ? "Down" : "Operativo")}</span>
            </header>

            <div class="linea-datos">
                <div class="linea-dato"><span>Tajo</span><b>${escaparAtributo(tajo)}</b></div>
                <div class="linea-dato"><span>Longitud</span><b>${longitud != null ? longitud + " m" : "[POR DEFINIR]"}</b></div>
                <div class="linea-dato"><span>Bombas del conjunto</span><b>${equipos.length}</b></div>
            </div>

            ${barraPeriodoIndicadoresHtml}

            <section class="linea-seccion">
                <h5 class="linea-seccion-titulo"><i class="fas fa-route" aria-hidden="true"></i> Recorrido</h5>
                ${recorridoConjuntoHtml}
                ${notaAlimentacionHtml}
            </section>

            <section class="linea-seccion">
                <h5 class="linea-seccion-titulo"><i class="fas fa-exclamation-triangle" aria-hidden="true"></i> Tramos afectados</h5>
                ${tramosHtml}
            </section>

            <section class="linea-seccion">
                <h5 class="linea-seccion-titulo"><i class="fas fa-water" aria-hidden="true"></i> Bombas del conjunto</h5>
                ${serieHtml}
                ${estacionesHtml}
            </section>
        </div>`;

        /* Posiciones estables del conjunto para el cálculo por topología: las
           entradas del bloque en paralelo y las etapas comunes. */
        const topoConjunto = topologiaDe(conjunto.id);
        const posicionesConjunto = [];
        ((topoConjunto && topoConjunto.etapas) || []).forEach(et => {
            if (et.tipo === "paralelo") {
                const b = ((CONFIG.disponibilidad || {}).bloques || {})[et.bloque];
                ((b && b.entradas) || []).forEach(e => posicionesConjunto.push(e.posicion));
            } else if (et.posicion) {
                posicionesConjunto.push(et.posicion);
            }
        });

        conectarPanelLinea(detail, conjunto.id, equipos, {
            topologia: topoConjunto,
            posiciones: posicionesConjunto
        });

        const bounds = L.latLngBounds([]);
        (operationalMapState.lines || [])
            .filter(l => propias.indexOf(l.id) !== -1 && l.geometria)
            .forEach(l => { bounds.extend(L.geoJSON(l.geometria).getBounds()); });
        openDetalleSheet(true);
        if (bounds.isValid()) operationalMapState.map.flyToBounds(bounds, { padding: [24, 24], maxZoom: 16 });
    }

    /* Enlaza los nodos/píldoras de bomba del panel y lanza la disponibilidad.
       Se usa igual en la ficha de una línea y en la del conjunto. */
    function conectarPanelLinea(detail, lineaId, idsBombas, opciones) {
        if (!detail) return;
        detail.querySelectorAll("[data-linea-estacion]").forEach(btn => {
            btn.addEventListener("click", () => {
                const id = btn.getAttribute("data-linea-estacion");
                if (id) showEstacion(id);
            });
        });
        cargarDisponibilidadLinea(lineaId, idsBombas, opciones);
    }

    /* Códigos únicos de bomba de una lista de filas, en orden. */
    function idsBombasDePanel(bombasLista) {
        const ids = [];
        (bombasLista || []).forEach(b => {
            const cod = b.codigoLimpio || b.id;
            if (cod && ids.indexOf(String(cod)) === -1) ids.push(String(cod));
        });
        return ids;
    }

    function showLinea(lineId) {
        if (!operationalMapState) return;
        const line = operationalMapState.lines.find(item => item.id === lineId);
        if (!line) return;

        /* Conjunto de bombeo (EWP L5 + L6): cualquier tramo del conjunto abre
           el MISMO resumen, no una ficha por línea. */
        const conjunto = conjuntoDeLinea(lineId);
        if (conjunto) { showConjunto(conjunto, lineId); return; }

        const entry = operationalMapState.lineLayerById[lineId];
        const detail = document.getElementById("linea-detalle");
        if (!detail) return;

        const length = lineLength(line);
        const propias = stationsOfLine(line);

        /* ---------- 1. Estado de la línea DERIVADO de sus bombas ----------
           La ficha muestra exactamente el mismo estado que el trazado y que
           la captura, porque sale de `aplicarEstadoDesdeBomba()` (regla
           única: Down > Standby > En proceso > Operativo solo si el 100 % de
           las bombas están operativas). Si la línea no tiene bombas se
           respeta lo registrado en BomLineas. */
        aplicarEstadoDesdeBomba(line);
        const claveDerivada = estadoLineaNormalizado(line.estado);
        const infoDerivada = CONFIG.estadosLinea[claveDerivada] || {};
        const estadoGlobal = {
            etiqueta: claveDerivada === "disponible" ? "Disponible"
                : (claveDerivada === "standby") ? "Standby"
                    : (claveDerivada === "down" || claveDerivada === "no-disponible") ? "No disponible"
                        : (infoDerivada.label || "Sin información"),
            color: infoDerivada.color || "#6c757d",
            composicion: line.composicionBombas || "",
            totalBombas: line.totalBombasLinea || 0,
            respaldo: line.totalBombasLinea
                ? `Derivado de ${line.totalBombasLinea} bomba(s) de la línea`
                : "La línea no tiene bombas asociadas: se muestra su estado registrado"
        };

        /* ---------- 2. Recorrido ----------
           DOS CASOS:

           a) La línea pertenece a un recorrido CONFIRMADO (CONFIG.geometria
              .recorridos). Entonces el recorrido se pinta tal como lo
              confirma el usuario: Origen → bombas en orden → Destino. Los
              extremos NO se deducen de la geometría ni del nombre de la
              línea; son datos.

           b) La línea no está modelada. Se cae al comportamiento anterior:
              los extremos salen de los vértices de la geometría y, si no
              coinciden con ninguna bomba, se dice «Por identificar».

           Un recorrido puede estar dibujado en VARIOS segmentos (las tres
           líneas de Tabaco). En ese caso el nodo del tramo se marca y se
           conserva visible el recorrido completo al que pertenece. */
        /* Extremos por GEOMETRÍA. Solo se usan cuando la línea NO pertenece a
           un recorrido confirmado; con recorrido confirmado los extremos son
           datos y no se deducen de los vértices. */
        const coords = line.geometria ? line.geometria.coordinates : null;
        const stInicio = coords ? stationAtEndpoint(coords[0]) : null;
        const stFin = coords ? stationAtEndpoint(coords[coords.length - 1]) : null;

        /* Orden de las estaciones a lo largo del recorrido. Se usa
           `posicionM` cuando existe; si no, el orden de la lista. */
        const ordenadas = propias.slice().sort((a, b) => {
            const pa = Number.isFinite(a.posicionM) ? a.posicionM : null;
            const pb = Number.isFinite(b.posicionM) ? b.posicionM : null;
            if (pa != null && pb != null) return pa - pb;
            return 0;
        });

        const ref = recorridoDeLinea(line.id);
        const rec = ref ? ref.recorrido : null;
        const esRecorridoConfirmado = !!rec;

        const nombreNodo = st => st ? st.id : "Por identificar";

        /* Construye el HTML de un nodo del recorrido. El hueco
           `data-disp-bomba` lo rellena después `pintarDisponibilidadPorBomba`
           con el último reporte de esa bomba. */
        const nodoHtml = (nombre, papel, est, extraClase) => {
            const clave = est ? normalizarEstado(est.estado) : null;
            const info = clave ? (CONFIG.estadosEstacion[clave] || {}) : {};
            const color = info.color || "#b9c2c9";
            const idClase = est ? escaparAtributo(est.id) : "";
            const clase = "linea-nodo" + (extraClase ? " " + extraClase : "") + (est ? "" : " is-sin-dato");
            const disp = est
                ? `<span class="linea-nodo-disp" data-disp-bomba="${idClase}">--</span>`
                : "";
            const cuerpo = `<span class="linea-nodo-punto" style="--nodo-color:${color}"></span>
                       <span class="linea-nodo-txt"><b>${escaparAtributo(nombre)}</b><em>${escaparAtributo(papel)}</em></span>${disp}`;
            return est
                ? `<button type="button" class="${clase}" data-linea-estacion="${idClase}"
                        title="Abrir la ficha de ${idClase}">${cuerpo}</button>`
                : `<span class="${clase}">${cuerpo}</span>`;
        };

        /* ---- Recorrido confirmado: origen → bombas en orden → destino ---- */
        const filasRecorrido = esRecorridoConfirmado ? bombasDeRecorrido(rec) : [];

        /* ---------- Flujo animado: se respeta el interruptor del mapa ----------
           «Flujo animado» ya existe en el panel de capas del mapa y pausa la
           animación con la clase `mapa-flujo-pausado`. La ficha lee ese mismo
           estado para no contradecirlo: si el mapa está pausado, aquí quedan
           solo las flechas estáticas. */
        const contenedorMapa = operationalMapState.map ? operationalMapState.map.getContainer() : null;
        const flujoAnimado = contenedorMapa
            ? !contenedorMapa.classList.contains("mapa-flujo-pausado")
            : true;

        /* ---------- Estado de CADA tramo ----------
           Un tramo por bomba, en el orden de flujo. Cada conector lleva el
           estado de la bomba que lo impulsa, NO el de la línea entera: un
           tramo Down detiene solo su animación y no arrastra a los demás ni a
           las líneas hermanas del mismo tajo.

           EXCEPCIÓN: los tramos COMPARTIDOS (EWP L5/L6). Si la bomba que
           impulsa la continuación compartida está Down en el recorrido
           hermano, este recorrido también queda interrumpido en esos tramos:
           la tubería es la misma y no se puede animar. */
        const tramosAfectadosCompartidos = esRecorridoConfirmado
            ? tramosCompartidosAfectados(rec, filasRecorrido)
            : [];
        const tramosFlujo = esRecorridoConfirmado
            ? filasRecorrido.map((f, i) => {
                const tramo = rec.tramos ? (rec.tramos[i] || null) : null;
                const propio = estadoDeTramo(bombaImpulsoraDeTramo(rec, filasRecorrido, i));
                const afectadoPorHermano = tramosAfectadosCompartidos.indexOf(i) !== -1;
                const presentacion = (afectadoPorHermano && propio.clave !== "down")
                    ? Object.assign({ clave: "down", heredado: true }, TRAMO_PRESENTACION["down"])
                    : propio;
                return {
                    i: i,
                    desde: tramo ? tramo.desde : rec.origen,
                    hasta: tramo ? tramo.hasta : rec.destino,
                    linea: tramo ? tramo.linea : ((f.pedido && f.pedido.linea) || null),
                    compartido: !!(tramo && tramo.compartido),
                    afectadoPorHermano: afectadoPorHermano,
                    fila: f,
                    estacion: f.estacion,
                    presentacion: presentacion
                };
            })
            : [];

        /* HTML de un conector. La clase lleva el estado y el color viaja en
           `--conector-color`, así el CSS no repite la paleta. `is-animado` solo
           se añade cuando el tramo está operativo Y el flujo no está pausado:
           el resto conserva la flecha estática. */
        const conectorHtml = (pres, etiqueta) => {
            const clases = ["linea-conector"];
            if (pres) {
                clases.push("is-" + String(pres.clave || "sin-dato").replace(/\s+/g, "-"));
                if (pres.anima && flujoAnimado) clases.push("is-animado");
            }
            const color = pres ? pres.color : "#c8d0d6";
            const titulo = (pres && etiqueta)
                ? ` title="${escaparAtributo(etiqueta + " · " + pres.etiqueta)}"`
                : "";
            return `<span class="${clases.join(" ")}" style="--conector-color:${color}"${titulo} aria-hidden="true"></span>`;
        };

        /* ¿Hay algún tramo Down? La cabecera lo declara aunque otros tramos
           sigan operativos: el recorrido no está completo. */
        const hayTramoDown = recorridoInterrumpido(tramosFlujo);

        /* Nodo del ORIGEN. La primera bomba del recorrido es la de captación y
           se rotula «Bomba de origen» cuando el esquema la sitúa junto al
           punto de captación; las siguientes son «Bomba intermedia» solo si
           de verdad van en medio de la secuencia. */
        const nodoOrigenHtml = esRecorridoConfirmado
            ? `<div class="linea-nodo-bloque">
                   ${nodoHtml(rec.origen, "Origen", null, "is-extremo")}
               </div>`
            : nodoHtml(nombreNodo(stInicio), "Origen", stInicio);

        /* Nodos de bomba en el orden de flujo declarado. Cada bomba lleva su
           conector DETRÁS, así la cadena queda
           Origen → Bomba → conector → Bomba → conector … y el destino cierra
           el último conector.

           El conector i es el TRAMO i, impulsado por la bomba i: en Tabaco,
           el conector tras B1 es el tramo B1→B2 y lo manda la bomba de B1.
           Por eso un tramo Down pinta su conector en rojo y detiene su
           animación sin afectar a los demás. */
        const nodosBombasHtml = esRecorridoConfirmado
            ? filasRecorrido.map((f, i) => {
                const esPrimera = i === 0;
                const esUltima = i === filasRecorrido.length - 1;
                const papel = esPrimera ? "Bomba de origen"
                    : (esUltima && filasRecorrido.length === 2 ? "Bomba de impulsión" : "Bomba intermedia");
                const el = datosEtiquetaBomba(f);
                const tramo = tramosFlujo[i] || null;
                const etiquetaTramoFlujo = tramo ? tramo.desde + " → " + tramo.hasta : null;
                /* El rótulo de la posición es DINÁMICO: línea + nivel de
                   origen y el equipo instalado hoy. El código no forma parte
                   de la identidad del tramo. */
                const tituloNodo = etiquetaDeFilaRecorrido(f, rec) || el.titulo;
                return `${nodoHtml(tituloNodo, papel + el.nivel + el.linea, f.estacion, "is-bomba")}
                        ${conectorHtml(tramo ? tramo.presentacion : null, etiquetaTramoFlujo)}`;
            }).join("")
            : "";

        const nodoDestinoHtml = esRecorridoConfirmado
            ? `<div class="linea-nodo-bloque">
                   ${nodoHtml(rec.destino, "Destino", null, "is-extremo")}
               </div>`
            : nodoHtml(nombreNodo(stFin), "Destino", stFin);

        /* ---- Recorrido no modelado: comportamiento anterior ---- */
        const idsExtremos = esRecorridoConfirmado
            ? new Set()
            : new Set([stInicio && stInicio.id, stFin && stFin.id].filter(Boolean));
        const intermedias = esRecorridoConfirmado
            ? []
            : ordenadas.filter(s => !idsExtremos.has(s.id));

        const recorridoHtml = `<div class="linea-recorrido">
            ${nodoOrigenHtml}
            ${esRecorridoConfirmado
                ? nodosBombasHtml
                : `<span class="linea-conector" aria-hidden="true"></span>` + intermedias.map(s => `<span class="linea-nodo is-intermedio">
                    <span class="linea-nodo-punto" style="--nodo-color:${(CONFIG.estadosEstacion[normalizarEstado(s.estado)] || {}).color || "#b9c2c9"}"></span>
                    <span class="linea-nodo-txt"><b>${escaparAtributo(s.id)}</b><em>Bomba intermedia</em></span>
                    <span class="linea-nodo-disp" data-disp-bomba="${escaparAtributo(s.id)}">--</span>
                </span>
                <span class="linea-conector" aria-hidden="true"></span>`).join("")}
            ${nodoDestinoHtml}
        </div>`;

        /* Contexto del recorrido completo cuando esta línea es solo un tramo.
           Sin esto, abrir LIN-2-B1 mostraría «B1 → B2» y se perdería que en
           realidad es parte de Sumidero → Embalse 140. */
        const contextoRecorridoHtml = (esRecorridoConfirmado && rec.tramos)
            ? `<p class="linea-contexto">
                   <i class="fas fa-route" aria-hidden="true"></i>
                   <span>Tramo <strong>${escaparAtributo(etiquetaTramo(rec, ref.tramo))}</strong>
                   del recorrido <strong>${escaparAtributo(rec.sistema)} ${escaparAtributo(rec.esquema)}</strong>:
                   ${escaparAtributo(rec.origen)} → ${escaparAtributo(rec.destino)}.</span>
               </p>`
            : "";

        /* ---------- 3. Tramos afectados ----------
           Un tramo es el par (extremo A → extremo B). Con recorrido
           confirmado, el tramo es el que declara la configuración B1→B2,
           B2→B3 o B3→Embalse 140, NO el recorrido completo: si el trazado
           pulsado representa un solo segmento, el detalle debe hablar de ese
           segmento.

           SE LISTAN TODOS LOS TRAMOS DEL RECORRIDO QUE NO ESTÉN OPERATIVOS,
           cada uno con:
             · sus extremos EXACTOS (los del esquema, no los del recorrido),
             · la bomba que lo impulsa,
             · su estado y su color,
             · el motivo REGISTRADO.

           EL MOTIVO NO SE DEDUCE DEL ESQUEMA. El esquema dice por dónde va
           la tubería y qué bombas la impulsan; no dice por qué una bomba
           está caída. Si el registro no trae motivo, se escribe
           «Motivo no registrado».

           Un tramo Down NO se propaga: se listan los demás tramos con su
           propio estado, no el peor del recorrido. */
        const filasAfectadas = [];

        if (esRecorridoConfirmado) {
            /* Un renglón por tramo no operativo, con SU bomba y SU estado. */
            tramosFlujo.forEach(t => {
                const pres = t.presentacion;
                if (pres.clave === "operativo") return;
                const est = t.estacion;
                const motivoRegistrado = est ? (est.motivoEstado || est.motivo || null) : null;
                const etiqueta = datosEtiquetaBomba(t.fila);
                /* El equipo listado es el que reporta el estado HOY, pero el
                   nombre del tramo no lo lleva: se usa la posición dinámica. */
                const codigoBomba = etiqueta.codigoLimpio || etiqueta.titulo;
                const nivel = est && est.nivel ? est.nivel : (t.fila && t.fila.pedido && t.fila.pedido.nivel) || "";
                filasAfectadas.push({
                    tramo: `${t.desde} → ${t.hasta}`,
                    estado: pres.etiqueta,
                    color: pres.color,
                    equipo: codigoBomba + (nivel ? " · " + nivel : ""),
                    motivo: motivoRegistrado
                        || (est
                            ? `Motivo no registrado. Estado reportado de la bomba: «${pres.etiqueta}».`
                            : `La bomba ${codigoBomba} ya no está en la lista de estaciones: el tramo queda sin estado hasta que se registre. Motivo no registrado.`)
                });
            });
        } else {
            /* Recorrido NO modelado: comportamiento anterior, con el estado
               global de la línea y las bombas detenidas que tenga. */
            const tramoA = nombreNodo(stInicio);
            const tramoB = nombreNodo(stFin);
            const etiquetaTramoActual = `${tramoA} → ${tramoB}`;

            const bombasDetenidas = propias.filter(s => {
                const clave = normalizarEstado(s.estado);
                return clave === "down" || clave === "fuera-servicio";
            });

            const estadoTramo = estadoGlobal.etiqueta === "Sin información"
                ? "Sin información"
                : (estadoGlobal.etiqueta === "Disponible" ? "Disponible" : estadoGlobal.etiqueta);

            if (estadoTramo !== "Disponible" || bombasDetenidas.length) {
                bombasDetenidas.forEach(b => {
                    const motivoRegistrado = b.motivoEstado || b.motivo || null;
                    filasAfectadas.push({
                        tramo: etiquetaTramoActual,
                        estado: "No disponible",
                        color: estadoGlobal.color,
                        equipo: `${b.id}${b.nivel ? " · " + b.nivel : ""}`,
                        motivo: motivoRegistrado
                            || `Motivo no registrado. Estado de la bomba: «${(CONFIG.estadosEstacion[normalizarEstado(b.estado)] || {}).label || b.estado}».`
                    });
                });
                if (!bombasDetenidas.length) {
                    filasAfectadas.push({
                        tramo: etiquetaTramoActual,
                        estado: estadoTramo,
                        color: estadoGlobal.color,
                        equipo: "[POR DEFINIR]",
                        motivo: "Motivo no registrado. " + estadoGlobal.respaldo
                    });
                }
            }
        }

        const tramosHtml = filasAfectadas.length
            ? `<div class="linea-tabla-caja">
                   <table class="linea-tabla">
                       <thead><tr><th scope="col">Tramo</th><th scope="col">Estado</th><th scope="col">Bomba asociada</th><th scope="col">Motivo</th></tr></thead>
                       <tbody>${filasAfectadas.map(f => `<tr>
                           <td data-label="Tramo">${escaparAtributo(f.tramo)}</td>
                           <td data-label="Estado"><span class="linea-estado-pillo" style="--pill-color:${f.color || estadoGlobal.color}">${escaparAtributo(f.estado)}</span></td>
                           <td data-label="Bomba">${escaparAtributo(f.equipo)}</td>
                           <td data-label="Motivo">${escaparAtributo(f.motivo)}</td>
                       </tr>`).join("")}</tbody>
                   </table>
               </div>`
            : `<p class="linea-nota linea-nota-ok"><i class="fas fa-check-circle" aria-hidden="true"></i>
                   Con los datos disponibles no hay tramos afectados en este recorrido.</p>`;

        /* ---------- 4. Bombas en serie ----------
           Con recorrido confirmado el dato es explícito: `serie` dice si hay
           bombeo en serie y cuántas bombas. Solo Tabaco lleva 3 en serie (una
           por nivel); La Puente, Embalse 140, CRS y EWP llevan 1.

           Sin recorrido confirmado se mantiene la regla anterior: «Sí» solo
           cuando el corredor declara `grupos`. Varias bombas en la misma
           línea NO son serie por sí mismas. */
        const corredor = ((CONFIG.geometria && CONFIG.geometria.corredores) || [])
            .find(c => (c.lineas || []).indexOf(line.id) !== -1) || null;
        const gruposCorredor = corredor && Array.isArray(corredor.grupos) ? corredor.grupos : null;
        let serieEstado = "Sin confirmar";
        let serieDetalle = "Las listas de SharePoint no registran la conexión hidráulica entre bombas.";
        let serieClase = "is-sin-dato";

        if (esRecorridoConfirmado && rec.serie) {
            serieEstado = rec.serie.si ? "Sí" : "No";
            serieClase = rec.serie.si ? "is-si" : "is-no";
            /* Formato pedido: «Sí · 3 bombas» / «No · 1 bomba». El detalle
               añade el recorrido y los códigos reales para no perder de vista
               qué equipos forman la serie. */
            serieDetalle = rec.serie.si
                ? `${rec.serie.bombas} bombas · ${rec.sistema} ${rec.esquema} · ${filasRecorrido.map(f => etiquetaDeFilaRecorrido(f, rec)).join("  ")}`
                : `${rec.serie.bombas} bomba · ${rec.sistema} ${rec.esquema} · ${filasRecorrido.map(f => etiquetaDeFilaRecorrido(f, rec)).join(", ")}`;
        } else if (gruposCorredor && gruposCorredor.length) {
            const grupo = gruposCorredor.find(g => (g.lineas || []).indexOf(line.id) !== -1);
            const idsGrupo = grupo ? grupo.lineas || [] : [];
            const bombasGrupo = idsGrupo
                .map(id => (operationalMapState.lines || []).find(l => l.id === id))
                .filter(Boolean)
                .map(l => (operationalMapState.stations || []).find(s => s.lineaId === l.id))
                .filter(Boolean);
            serieEstado = "Sí";
            serieClase = "is-si";
            serieDetalle = grupo
                ? `Tubería física ${grupo.nombre}: ${idsGrupo.join(" → ")}${
                    bombasGrupo.length ? " · Bombas: " + bombasGrupo.map(b => b.id).join(" → ") : ""
                }`
                : `Corredor ${corredor.ruta} declara bombas en serie.`;
        } else if (propias.length > 1) {
            serieDetalle = `${propias.length} bombas comparten esta línea, pero no hay conexión hidráulica documentada.`;
        } else if (!propias.length) {
            serieDetalle = "La línea no tiene bombas asociadas.";
        }

        const serieHtml = `<div class="linea-serie ${serieClase}">
            <span class="linea-serie-etiqueta">Bombas en serie</span>
            <b class="linea-serie-valor">${escaparAtributo(serieEstado)} · ${escaparAtributo(
                (esRecorridoConfirmado && rec.serie ? rec.serie.bombas : propias.length) +
                ((esRecorridoConfirmado && rec.serie ? rec.serie.bombas : propias.length) === 1 ? " bomba" : " bombas")
            )}</b>
            <span class="linea-serie-detalle">${escaparAtributo(serieDetalle)}</span>
        </div>`;

        /* ---------- 5. Bombas del recorrido, en orden de flujo ----------
           Con recorrido confirmado se listan las bombas de la configuración
           en su orden (incluidas las de los otros tramos del mismo
           recorrido, marcando cuál corresponde a esta línea). Sin recorrido
           confirmado se mantiene la lista por `posicionM`.

           El contador del resumen cuenta EQUIPOS ÚNICOS del recorrido
           mostrado, no filas: una misma bomba puede aparecer en un tramo y en
           el recorrido completo. */
        let bombasLista = [];
        if (esRecorridoConfirmado) {
            bombasLista = filasRecorrido.map((f, i) => {
                const est = f.estacion;
                const esPrimera = i === 0;
                const esUltima = i === filasRecorrido.length - 1;
                const papel = esPrimera ? "Bomba de origen"
                    : (esUltima && filasRecorrido.length === 2 ? "Bomba de impulsión" : "Bomba intermedia");
                const enEsteTramo = !ref.tramo || f.pedido.linea === ref.tramo.linea;
                const el = datosEtiquetaBomba(f);
                return {
                    id: el.titulo,
                    codigoLimpio: el.codigoLimpio,
                    nivel: (est && est.nivel) || (f.pedido && f.pedido.nivel) || null,
                    linea: f.pedido.linea,
                    lineaId: el.lineaId,
                    lineaCorta: el.lineaCorta,
                    papel: papel,
                    estado: est ? est.estado : null,
                    estacion: est,
                    fuera: el.fuera,
                    agregada: el.agregada,
                    enEsteTramo: enEsteTramo
                };
            });
        } else {
            bombasLista = ordenadas.map(s => {
                const papel = s.id === (stInicio && stInicio.id) ? "Bomba de origen"
                    : s.id === (stFin && stFin.id) ? "Bomba de destino" : "Bomba intermedia";
                const corta = etiquetaLineaCorta(s.lineaId);
                return {
                    id: identificadorVisibleBomba(s.id, s.lineaId) || s.id,
                    codigoLimpio: s.id,
                    nivel: s.nivel,
                    papel: papel,
                    estado: s.estado,
                    estacion: s,
                    linea: s.lineaId,
                    lineaId: s.lineaId,
                    lineaCorta: corta,
                    enEsteTramo: true
                };
            });
        }

        /* Equipos ÚNICOS del recorrido mostrado (para el contador). */
        const bombasUnicas = new Set(bombasLista.map(b => String(b.id)));

        const estacionesHtml = bombasLista.length
            ? `<ul class="linea-estaciones">
                   ${bombasLista.map(b => {
                       const s = b.estacion;
                       const clave = b.estado ? normalizarEstado(b.estado) : null;
                       const info = clave ? (CONFIG.estadosEstacion[clave] || {}) : {};
                       /* Una bomba que la lista ya no tiene no puede tener
                          estado: se dice «Fuera de la lista», no «Sin
                          información», porque sí sabemos qué pasó. */
                       const pill = b.estado
                           ? `<span class="linea-estacion-estado" style="--pill-color:${info.color || "#6c757d"}">${escaparAtributo(info.label || b.estado)}</span>`
                           : (b.fuera
                               ? `<span class="linea-estacion-estado is-sin-dato">Fuera de la lista</span>`
                               : `<span class="linea-estacion-estado is-sin-dato">Sin información</span>`);
                       /* El sufijo de línea ya viaja DENTRO del ID
                          (5000304-L1), así que no se repite como badge. Solo
                          se marcan las excepciones: nueva en la lista u otro
                          tramo. */
                       const marcas = [];
                       if (b.agregada) marcas.push(`<span class="linea-estacion-otro is-nueva">Nueva en la lista</span>`);
                       if (esRecorridoConfirmado && !b.enEsteTramo) {
                           marcas.push(`<span class="linea-estacion-otro">Otro tramo · ${escaparAtributo(b.linea)}</span>`);
                       }
                       const marcasHtml = marcas.length
                           ? `<span class="linea-estacion-marcas">${marcas.join("")}</span>` : "";
                       const contenido = `<span class="linea-estacion-punto" style="--punto-color:${info.color || "#6c757d"}"></span>
                               <span class="linea-estacion-txt">
                                   <b>${escaparAtributo(b.id)}</b>
                                   <em>${escaparAtributo(b.papel)}${b.nivel ? " · " + escaparAtributo(b.nivel) : ""}</em>
                                   ${marcasHtml}
                               </span>
                               <span class="linea-estacion-disp" data-disp-bomba="${escaparAtributo(b.codigoLimpio || b.id)}">--</span>
                               ${pill}`;
                       const claveLinea = escaparAtributo(b.lineaId || b.linea || "");
                       const claveBomba = escaparAtributo(b.codigoLimpio || b.id);
                       return s
                           ? `<li class="linea-estacion${b.enEsteTramo ? "" : " is-otro-tramo"}" data-linea-id="${claveLinea}">
                                  <button type="button" class="linea-estacion-btn" data-linea-estacion="${claveBomba}">${contenido}</button>
                              </li>`
                           : `<li class="linea-estacion is-fuera${b.enEsteTramo ? "" : " is-otro-tramo"}" data-linea-id="${claveLinea}">
                                  <span class="linea-estacion-btn is-sin-dato">${contenido}</span>
                              </li>`;
                   }).join("")}
               </ul>`
            : `<p class="linea-nota"><i class="fas fa-exclamation-triangle" aria-hidden="true"></i>
                   Esta línea no tiene bombas asociadas en la lista de estaciones.</p>`;

        /* ---------- Montaje ----------
           El estado «Recorrido interrumpido» vive SOLO en la píldora de la
           cabecera. Se retiró el banner que lo repetía bajo el resumen: con el
           color de cada conector y la tabla de «Tramos afectados» el mensaje
           ya se entiende, y el banner alargaba la ficha sin añadir dato. */

        /* Leyenda del flujo: los cuatro colores del tramo, con su nombre. Solo
           se pinta con recorrido confirmado.

           La coletilla «· sin animación» se RETIRÓ en v12.77: el hecho de que
           un conector no se mueva ya se ve, y repetirlo en los tres estados
           ensuciaba la leyenda. Solo queda el nombre del estado.

           La nota de alcance se RETIRÓ en v12.76 («No es una medición de
           caudal ni confirma continuidad hidráulica hasta el destino»): con el
           color y la animación de cada conector, más la tabla de «Tramos
           afectados», el mensaje ya se entiende. */
        const leyendaFlujoHtml = esRecorridoConfirmado
            ? `<ul class="linea-flujo-leyenda">
                   ${["operativo", "down", "standby", "en proceso"].map(k => {
                       const p = TRAMO_PRESENTACION[k];
                       return `<li><span class="linea-flujo-muestra${p.anima && flujoAnimado ? " is-animado" : ""}"
                               style="--conector-color:${p.color}"></span>${escaparAtributo(p.etiqueta)}</li>`;
                   }).join("")}
               </ul>`
            : "";

        /* Barra de período + tarjetas de disponibilidad. Se define aparte para
           que la ficha de un CONJUNTO (EWP L5/L6) use exactamente la misma, sin
           duplicar marcado ni comportamiento. */
        const barraPeriodoIndicadoresHtml = `<div class="historia-toolbar linea-toolbar" data-toolbar>
                <div class="ht-grupo ht-gran" role="tablist" aria-label="Granularidad del período">
                    <button type="button" class="is-active" data-disp-gran="diaria" role="tab" aria-selected="true">Día</button>
                    <button type="button" data-disp-gran="semanal" role="tab" aria-selected="false">Semana</button>
                    <button type="button" data-disp-gran="mensual" role="tab" aria-selected="false">Mes</button>
                </div>

                <div class="ht-grupo ht-nav">
                    <button type="button" class="ht-flecha" data-disp-nav="prev" aria-label="Periodo anterior"><i class="fas fa-chevron-left"></i></button>
                    <button type="button" class="ht-etiqueta" data-disp-etiqueta title="Volver al período por defecto">[POR DEFINIR]</button>
                    <button type="button" class="ht-flecha" data-disp-nav="next" aria-label="Periodo siguiente"><i class="fas fa-chevron-right"></i></button>
                </div>

                <div class="ht-grupo ht-rango">
                    <label class="ht-campo">Desde
                        <input type="date" data-disp-desde aria-label="Fecha desde">
                    </label>
                    <label class="ht-campo">Hasta
                        <input type="date" data-disp-hasta aria-label="Fecha hasta">
                    </label>
                    <span class="ht-chip" data-disp-chip hidden>Rango personalizado</span>
                    <button type="button" class="ht-reset" data-disp-reset title="Volver al período por defecto"><i class="fas fa-undo"></i> Restablecer</button>
                </div>
            </div>

            <div class="linea-indicadores">
                <div class="linea-indicador" data-disp-ahora>
                    <span class="linea-indicador-etq" title="Disponibilidad del último turno reportado: (operativas + standby) / total de horas">Disponibilidad último turno</span>
                    <b class="linea-indicador-valor">--</b>
                    <small class="linea-indicador-nota" data-disp-nota-ahora>Según el último reporte</small>
                </div>
                <div class="linea-indicador" data-disp-periodo>
                    <span class="linea-indicador-etq" title="Disponibilidad del período elegido, combinada en serie">Disponibilidad del período</span>
                    <b class="linea-indicador-valor">--</b>
                    <small class="linea-indicador-nota" data-disp-rango>--</small>
                </div>
            </div>`;

        const lineaEnDown = hayTramoDown || estadoGlobal.etiqueta === "No disponible";
        detail.innerHTML = `<div class="card-institutional linea-panel" data-linea-panel="${escaparAtributo(lineId)}">
            <header class="linea-head">
                <div class="linea-head-txt">
                    <h4 class="linea-titulo">${escaparAtributo(etiquetaDeLinea(line))}</h4>
                    ${esRecorridoConfirmado ? `<p class="linea-subtitulo">${escaparAtributo(rec.sistema)} ${escaparAtributo(rec.esquema)}</p>` : ""}
                </div>
                <span class="linea-estado-grande" style="--estado-bg:${estadoGlobal.color}">${escaparAtributo(estadoGlobal.etiqueta)}</span>
            </header>

            <div class="linea-datos">
                <div class="linea-dato"><span>Tajo</span><b>${escaparAtributo(line.tajo || "[TAJO]")}</b></div>
                <div class="linea-dato"><span>Longitud</span><b>${length ? length + " m" : "[POR DEFINIR]"}</b></div>
                <div class="linea-dato"><span>Bombas del recorrido</span><b>${bombasUnicas.size}</b></div>
                ${(estadoGlobal.etiqueta !== "Disponible" && estadoGlobal.composicion)
                ? `<div class="linea-dato"><span>Composición</span><b>${escaparAtributo(estadoGlobal.composicion)}</b></div>`
                : ""}
            </div>

            ${barraPeriodoIndicadoresHtml}

            <section class="linea-seccion">
                <h5 class="linea-seccion-titulo"><i class="fas fa-route" aria-hidden="true"></i> Recorrido</h5>
                ${recorridoHtml}
                ${leyendaFlujoHtml}
                ${contextoRecorridoHtml}
            </section>

            <section class="linea-seccion">
                <h5 class="linea-seccion-titulo"><i class="fas fa-exclamation-triangle" aria-hidden="true"></i> Tramos afectados</h5>
                ${tramosHtml}
            </section>

            <section class="linea-seccion">
                <h5 class="linea-seccion-titulo"><i class="fas fa-water" aria-hidden="true"></i> Bombas del recorrido</h5>
                ${serieHtml}
                ${estacionesHtml}
            </section>
        </div>`;

        /* Enlaces a la ficha de cada bomba y carga de disponibilidad: igual en
           la ficha de línea y en la del conjunto. */
        conectarPanelLinea(detail, line.id, idsBombasDePanel(bombasLista));

        const bounds = entry ? entry.core.getBounds() : (line.geometria ? L.geoJSON(line.geometria).getBounds() : null);
        openDetalleSheet(true);
        if (bounds && bounds.isValid()) operationalMapState.map.flyToBounds(bounds, { padding: [24, 24], maxZoom: 16 });
    }

    function loadLineasFromSharePoint() {
        if (!CONFIG.sharePoint.siteUrl || !window.SPApi || !operationalMapState) return;
        if (SPApi.puedeConsultar && !SPApi.puedeConsultar()) return;
        SPApi.getLineasBombeo().then(items => {
            if (!items.length) return;
            fuenteForzada = "sharepoint";
            operationalMapState.fuenteMode = "sharepoint";
            operationalMapState.fuenteError = null;
            operationalMapState.lines = items.map(normalizeSharePointLine).filter(line => line.geometria);
            renderLineasOnMap();
            updateSourceControls();
        }).catch(error => {
            operationalMapState.fuenteError = error.message;
            updateSourceControls();
        });
    }

    /* ---------- Sincronización en vivo (js/sync.js) ----------
       Vuelve a leer las listas y repinta SOLO lo que cambió, sin recargar la
       página y sin perder tajo, zoom, filtros ni período.

       QUÉ NO TOCA
         - La cámara del mapa (no se llama flyTo ni fitBounds).
         - El filtro de tajo/estado ni el período de la ficha.
         - Un formulario en edición.

       QUÉ REPINTA
         - Marcadores y estados de bomba.
         - Color y flujo de cada línea, con el estado derivado recalculado.
         - KPIs, rail de tajos y la ficha abierta, en su sitio.

       Devuelve un resumen para el módulo de sincronización. */
    function aplicarSincronizacion(datos) {
        if (!operationalMapState || !window.SPApi || !SPApi.puedeConsultar || !SPApi.puedeConsultar()) {
            return null;
        }
        /* Un formulario con cambios sin guardar manda: no se refresca nada
           que pueda pisar lo que el usuario está escribiendo. */
        if (document.querySelector("[data-form-sucio='1'], .is-editing")) {
            return { omitido: "edicion-en-curso" };
        }

        const panelPrevio = document.querySelector("#linea-detalle [data-linea-panel]");
        const panelClave = panelPrevio ? panelPrevio.getAttribute("data-linea-panel") : null;
        const scrollPrevio = panelPrevio ? panelPrevio.scrollTop : 0;
        const zoom = operationalMapState.map ? operationalMapState.map.getZoom() : 0;

        /* Los datos llegan YA leídos desde `js/sync.js` (una sola lectura por
           ciclo, compartida con la comparación de avisos). Si no llegan, se
           leen aquí: la función también sirve llamada por su cuenta. */
        const fuente = datos || {};
        const pedirEstaciones = Array.isArray(fuente.estaciones)
            ? Promise.resolve(fuente.estaciones)
            : SPApi.getEstacionesBombeo().catch(() => null);
        const pedirLineas = Array.isArray(fuente.lineas)
            ? Promise.resolve(fuente.lineas)
            : SPApi.getLineasBombeo().catch(() => null);

        return Promise.all([pedirEstaciones, pedirLineas]).then(([estaciones, lineas]) => {
            let cambio = false;

            if (estaciones && estaciones.length) {
                const nuevas = estaciones.map(normalizeSharePointStation)
                    .filter(st => Number.isFinite(st.lat) && Number.isFinite(st.lng));
                if (nuevas.length) {
                    /* El estado que ve el usuario es el VIGENTE (el del último
                       reporte si existe). La huella usa ese campo, no el crudo
                       de BomEstaciones, para que el aviso y el color no se
                       contradigan. */
                    const estadosDe = lista => (lista || [])
                        .map(s => String(s.id) + ":" + String(s.estado)).join("|");
                    if (estadosDe(operationalMapState.stations) !== estadosDe(nuevas)) cambio = true;
                    operationalMapState.stations = nuevas;
                    operationalMapState.fuenteError = null;
                }
            }

            if (lineas && lineas.length) {
                const nuevasLineas = lineas.map(normalizeSharePointLine).filter(l => l.geometria);
                if (nuevasLineas.length) {
                    cambio = true;
                    operationalMapState.lines = nuevasLineas;
                    marcarLineasBase();
                }
            }

            /* El estado general depende de las bombas: se recalcula siempre
               antes de pintar. */
            try { refrescarEstadoLineas(); } catch (error) { console.warn("[Estado lineas] " + error.message); }

            if (cambio) {
                updateStationLOD(zoom);
                renderMapKpis();
                renderFiltroTajos();
            }

            /* La ficha abierta se repinta en su sitio, conservando el scroll.
               El período y la granularidad son variables de módulo: se
               mantienen sin hacer nada. */
            if (panelClave) {
                try {
                    const conjunto = conjuntoDeLinea(panelClave)
                        || (CONFIG.geometria.conjuntos || []).find(c => c.id === panelClave);
                    if (conjunto) showConjunto(conjunto, panelClave);
                    else showLinea(panelClave);
                    const panelNuevo = document.querySelector("#linea-detalle [data-linea-panel]");
                    if (panelNuevo && scrollPrevio) panelNuevo.scrollTop = scrollPrevio;
                } catch (error) {
                    console.warn("[Sync] Ficha no actualizada: " + error.message);
                }
            }

            return { actualizado: cambio, ficha: panelClave };
        });
    }

    /* ---------- Carga de datos desde SharePoint ----------
       Tres listas: BomTajos, BomLineas, BomEstaciones.
       Cada una es opcional: si falta o falla, la app sigue con lo que
       tenga (los tajos de CONFIG y los datos de ejemplo). */
    function loadLineasFromSharePoint() {
        if (!CONFIG.sharePoint.siteUrl || !window.SPApi || !operationalMapState) return;
        if (SPApi.puedeConsultar && !SPApi.puedeConsultar()) return;

        // --- Tajos: reemplazan CONFIG.tajos si la lista tiene datos ---
        SPApi.getTajosBombeo().then(items => {
            if (!items || !items.length) return;
            const tajos = items.map(normalizeSharePointTajo);
            if (!tajos.length) return;
            /* La lista BomTajos es la fuente de verdad, INCLUIDO el booster
               de demostración (Tipo = booster). No se añade ningún tajo
               local: si el booster no está en la lista, no aparece. */
            CONFIG.tajos = tajos;
            renderFiltroTajos();
            renderTajosEnMapa();
            updateSourceControls();
        }).catch(error => {
            console.warn("[BomTajos] " + error.message);
        });
        // --- Estaciones: puntos del mapa (se suman a las ya cargadas) ---
        SPApi.getEstacionesBombeo().then(items => {
            if (!items || !items.length) return;
            const nuevas = items.map(normalizeSharePointStation)
                .filter(st => Number.isFinite(st.lat) && Number.isFinite(st.lng));
            if (!nuevas.length) return;
            const spIds = new Set(nuevas.map(s => s.id));
            const resto = (operationalMapState.stations || [])
                .filter(s => !s.sharePointId || !spIds.has(s.id));
            operationalMapState.stations = resto.concat(nuevas);
            fuenteForzada = "sharepoint";
            operationalMapState.fuenteMode = "sharepoint";
            operationalMapState.fuenteError = null;
            /* El estado de cada linea lo manda su bomba: se aplica antes de
               pintar para que el color en el mapa sea el correcto. */
            try { refrescarEstadoLineas(); } catch (error) { console.warn("[Estado lineas] " + error.message); }
            updateStationLOD(operationalMapState.map ? operationalMapState.map.getZoom() : 0);
            renderMapKpis();
            // Los puntos de estado del rail dependen de las estaciones.
            renderFiltroTajos();
            updateSourceControls();
        }).catch(error => {
            operationalMapState.fuenteError = error.message;
            updateSourceControls();
        });

        // --- Lineas: tramo de tuberia ---
        SPApi.getLineasBombeo().then(items => {
            if (!items || !items.length) return;
            const lineas = items.map(normalizeSharePointLine).filter(line => line.geometria);
            if (!lineas.length) return;
            fuenteForzada = "sharepoint";
            operationalMapState.fuenteMode = "sharepoint";
            operationalMapState.fuenteError = null;
            operationalMapState.lines = lineas;
            marcarLineasBase();
            /* El estado de cada linea lo manda su bomba. Se aplica DESPUES
               de cargar las lineas (las estaciones y las lineas llegan en
               llamadas independientes y en cualquier orden) y ANTES de
               pintar, para que el color en el mapa ya sea el correcto. */
            try { refrescarEstadoLineas(); } catch (error) { console.warn("[Estado lineas] " + error.message); }
            renderLineasOnMap();
            // Los puntos de estado del rail se calculan con las lineas: hay
            // que repintarlos cuando ya hay datos.
            renderFiltroTajos();
            updateSourceControls();
        }).catch(error => {
            operationalMapState.fuenteError = error.message;
            updateSourceControls();
        });
    }
    /* ============================================================
       MODO TRAZADO (?trazar=1)
       Dibujo/captura de líneas, estaciones y sumideros como borrador
       local. Exportar/Importar usa los nombres de columna SharePoint.
       ============================================================ */
    function isTrazadoMode() {
        return new URLSearchParams(window.location.search).get("trazar") === "1";
    }

    function buildTrazadoBar() {
        const anchor = document.getElementById("mapa-leyenda");
        if (!anchor) return null;
        const bar = document.createElement("div");
        bar.className = "mapa-trazado-bar";
        bar.id = "mapa-trazado-bar";
        bar.innerHTML = `
            <div class="mapa-trazado-actions">
                <button type="button" class="btn btn-sm btn-outline-primary" id="trazo-nueva-linea"><i class="fas fa-draw-polygon"></i> Nueva línea</button>
                <button type="button" class="btn btn-sm btn-outline-primary" id="trazo-agregar-estacion"><i class="fas fa-water"></i> Agregar estación</button>
                <button type="button" class="btn btn-sm btn-outline-primary" id="trazo-agregar-sumidero"><i class="fas fa-arrow-circle-down"></i> Agregar sumidero</button>
                <button type="button" class="btn btn-sm btn-outline-primary" id="trazo-editar"><i class="fas fa-edit"></i> Editar</button>
                <button type="button" class="btn btn-sm btn-outline-primary" id="trazo-borrar"><i class="fas fa-trash-alt"></i> Borrar</button>
                <button type="button" class="btn btn-sm btn-outline-secondary" id="trazo-exportar"><i class="fas fa-file-export"></i> Exportar JSON</button>
                <button type="button" class="btn btn-sm btn-outline-secondary" id="trazo-importar"><i class="fas fa-file-import"></i> Importar JSON</button>
                <button type="button" class="btn btn-sm btn-primary" id="trazo-guardar"><i class="fas fa-save"></i> Guardar en localStorage</button>
            </div>
            <div class="mapa-trazado-form" id="trazo-form" hidden></div>
            <div class="mapa-trazado-hint" id="trazo-hint">[POR DEFINIR]</div>
            <input type="file" id="trazo-import-file" accept=".json,.geojson,application/json" hidden>
        `;
        anchor.insertAdjacentElement("afterend", bar);
        return bar;
    }

    /* Normaliza cualquier JSON importable (formato SharePoint, formato interno
       o GeoJSON FeatureCollection). */
    function importMapData(raw) {
        const lines = [];
        const stations = [];
        const pushLineItem = item => {
            if (!item) return;
            if (item.geometria && item.geometria.type === "LineString" && Array.isArray(item.geometria.coordinates)) {
                lines.push(item);
                return;
            }
            if (item.Geometria) {
                const line = normalizeSharePointLine(item);
                if (line.geometria && line.geometria.type === "LineString") lines.push(line);
            }
        };
        const pushStationItem = item => {
            if (!item) return;
            if (typeof item.lat === "number" && typeof item.lng === "number") {
                stations.push(item);
                return;
            }
            const station = normalizeSharePointStation(item);
            if (Number.isFinite(station.lat) && Number.isFinite(station.lng)) stations.push(station);
        };
        if (raw && raw.type === "FeatureCollection" && Array.isArray(raw.features)) {
            raw.features.forEach(feature => {
                const props = feature.properties || {};
                if (!feature.geometry) return;
                if (feature.geometry.type === "LineString") {
                    pushLineItem({
                        id: props.Title || props.id || "[ID]",
                        title: props.Title || props.id || "[Línea sin título]",
                        tajo: props.Tajo || "[TAJO]",
                        estado: props.Estado || "disponible",
                        diametroPulgadas: props.DiametroPulgadas != null ? props.DiametroPulgadas : null,
                        longitudM: null,
                        caudalM3h: null,
                        material: props.Material || "[POR DEFINIR]",
                        disponible: (props.Estado || "disponible") === "disponible",
                        fechaActualizacion: new Date().toISOString(),
                        niveles: parseJsonArray(props.Niveles),
                        geometria: feature.geometry
                    });
                } else if (feature.geometry.type === "Point") {
                    pushStationItem({
                        id: props.Title || props.id || "[ID]",
                        lineaId: props.LineaId || null,
                        tajoId: props.Tajo || null,
                        nombre: props.Title || props.id || "[POR DEFINIR]",
                        estado: props.Estado || "operativo",
                        tipo: props.Tipo || "estacion",
                        lat: feature.geometry.coordinates[1],
                        lng: feature.geometry.coordinates[0],
                        posicionM: props.PosicionM != null ? Number(props.PosicionM) : null,
                        aproximado: props.Aproximado === true
                    });
                }
            });
            return { lines, stations, grupos: [] };
        }
        const rawLines = raw && Array.isArray(raw.lineas) ? raw.lineas : (Array.isArray(raw) ? raw : []);
        const rawStations = raw && Array.isArray(raw.estaciones) ? raw.estaciones : [];
        const rawGroups = raw && Array.isArray(raw.gruposParalelos) ? raw.gruposParalelos : (raw && Array.isArray(raw.grupos) ? raw.grupos : []);
        rawLines.forEach(pushLineItem);
        rawStations.forEach(pushStationItem);
        const grupos = [];
        rawGroups.forEach(item => {
            if (!item) return;
            const grupo = {
                id: item.Title || item.id,
                lineaId: item.LineaId || item.lineaId,
                tajoId: item.Tajo || item.tajoId || null,
                posicionM: item.PosicionM != null ? Number(item.PosicionM) : (item.posicionM != null ? Number(item.posicionM) : null),
                configuracion: item.Configuracion || item.configuracion || "paralelo",
                estaciones: parseJsonArray(item.Estaciones || item.estaciones || []),
                geometriaConfirmada: item.GeometriaConfirmada === true || item.geometriaConfirmada === true,
                lateralM: item.LateralM != null ? Number(item.LateralM) : (item.lateralM != null ? Number(item.lateralM) : 80),
                retornoM: item.RetornoM != null ? Number(item.RetornoM) : (item.retornoM != null ? Number(item.retornoM) : 160),
                fuente: item.Nota || item.fuente || "Grupo paralelo importado"
            };
            if (grupo.id && grupo.lineaId && grupo.estaciones.length >= 2) grupos.push(grupo);
        });
        return { lines, stations, grupos };
    }

    function initTrazadoModo() {
        if (!isTrazadoMode() || !operationalMapState) return;
        const bar = buildTrazadoBar();
        if (!bar) return;

        const map = operationalMapState.map;
        const form = bar.querySelector("#trazo-form");
        const hint = bar.querySelector("#trazo-hint");
        const fileInput = bar.querySelector("#trazo-import-file");
        const state = { mode: null, draft: null, editingLineId: null };
        // Cancelar edición en curso si se cambia la fuente de datos.
        operationalMapState.trazadoCancelDraft = () => exitMode();
        // Solo para pruebas automatizadas: inspeccionar el borrador dibujado.
        if (window.__mapa) window.__mapa.getDraftCoords = () => (state.draft ? state.draft.coords : []);

        const tajoOptions = (CONFIG.tajos || []).map(t => `<option value="${t.id}">${t.nombre}${(t.lat == null && t.lng == null) ? " [POR DEFINIR]" : ""}</option>`).join("");
        const estadoLineaOptions = Object.keys(CONFIG.estadosLinea || {}).map(k => `<option value="${k}">${CONFIG.estadosLinea[k].label}</option>`).join("");
        const estadoEstacionOptions = Object.keys(CONFIG.estadosEstacion || {}).map(k => `<option value="${k}">${CONFIG.estadosEstacion[k].label}</option>`).join("");

        function setHint(text) { hint.textContent = text; }
        function setActive(buttonId) {
            bar.querySelectorAll(".mapa-trazado-actions button").forEach(btn => btn.classList.toggle("active", !!buttonId && btn.id === buttonId));
        }
        function nextId(prefix, items) {
            let n = (items || []).length + 1;
            let id = `${prefix}-${String(n).padStart(2, "0")}`;
            while ((items || []).some(item => item.id === id)) {
                n += 1;
                id = `${prefix}-${String(n).padStart(2, "0")}`;
            }
            return id;
        }
        function lineBeingEdited() {
            if (!state.editingLineId) return null;
            return operationalMapState.lines.find(line => line.id === state.editingLineId) || null;
        }
        function syncNiveles(line, segmentCount) {
            if (!line) return;
            const current = Array.isArray(line.niveles) ? line.niveles : [];
            line.niveles = Array.from({ length: segmentCount }, (unused, i) => current[i] || "[POR DEFINIR]");
        }

        /* En los modos borrar/editar, el clic sobre una estación o línea no
           debe abrir su ficha: se intercepta para borrar o no hacer nada. */
        operationalMapState.stationClickInterceptor = station => {
            if (state.mode === "erase") { confirmEraseStation(station); return true; }
            if (state.mode === "edit") return true;
            return false;
        };
        operationalMapState.lineClickInterceptor = line => {
            if (state.mode === "erase") { confirmEraseLine(line); return true; }
            if (state.mode === "edit") return true;
            return false;
        };
        operationalMapState.grupoClickInterceptor = grupo => {
            if (state.mode === "erase") {
                toast(`[DATO DE EJEMPLO] El grupo ${grupo.id} no se borra: los ejemplos se restauran al recargar.`, "error");
                return true;
            }
            if (state.mode === "edit") return true;
            return false;
        };

        /* ---------- Formularios ---------- */
        function showLineForm() {
            form.hidden = false;
            form.innerHTML = `
                <div class="trazo-field"><label for="trazo-line-id">ID</label><input id="trazo-line-id" class="form-control form-control-sm" value="${nextId("LB", operationalMapState.lines)}"></div>
                <div class="trazo-field"><label for="trazo-line-tajo">Tajo</label><select id="trazo-line-tajo" class="form-select form-select-sm">${tajoOptions}</select></div>
                <div class="trazo-field"><label for="trazo-line-diametro">Diámetro (in)</label><select id="trazo-line-diametro" class="form-select form-select-sm"><option>8</option><option>10</option><option selected>12</option></select></div>
                <div class="trazo-field"><label for="trazo-line-material">Material</label><input id="trazo-line-material" class="form-control form-control-sm" value="[POR DEFINIR]"></div>
                <div class="trazo-field"><label for="trazo-line-estado">Estado</label><select id="trazo-line-estado" class="form-select form-select-sm">${estadoLineaOptions}</select></div>
                <div class="trazo-field"><label for="trazo-line-nivel">Nivel (todos los tramos)</label><input id="trazo-line-nivel" class="form-control form-control-sm" value="[POR DEFINIR]" placeholder="N+40"></div>
            `;
        }

        function showStationForm(tipo) {
            form.hidden = false;
            form.innerHTML = `
                <div class="trazo-field"><label for="trazo-st-id">ID</label><input id="trazo-st-id" class="form-control form-control-sm" value="${nextId(tipo === "sumidero" ? "SM" : "EB", operationalMapState.stations)}"></div>
                <div class="trazo-field"><label for="trazo-st-estado">Estado</label><select id="trazo-st-estado" class="form-select form-select-sm">${estadoEstacionOptions}</select></div>
            `;
        }

        /* ---------- Borrador (dibujo) ---------- */
        function vertexIcon() {
            return L.divIcon({ className: "trazo-vertex", html: "<span></span>", iconSize: [0, 0], iconAnchor: [0, 0] });
        }

        function clearDraft() {
            if (state.draft && state.draft.group) map.removeLayer(state.draft.group);
            state.draft = null;
            state.editingLineId = null;
            map.doubleClickZoom.enable();
        }

        function exitMode() {
            state.mode = null;
            clearDraft();
            form.hidden = true;
            form.innerHTML = "";
            setActive(null);
            setHint("Modo normal. Elige una herramienta del trazado.");
        }

        function renderDraft() {
            const d = state.draft;
            if (!d) return;
            if (d.group) map.removeLayer(d.group);
            d.group = L.layerGroup().addTo(map);
            d.markers = [];
            const latlngs = d.coords.map(coord => [coord[1], coord[0]]);
            d.halo = null;
            d.core = null;
            if (latlngs.length >= 2) {
                d.halo = L.polyline(latlngs, { color: "#ffffff", weight: 5, opacity: .7, interactive: false }).addTo(d.group);
            }
            if (latlngs.length >= 1) {
                d.core = L.polyline(latlngs, { color: "#00AFAA", weight: 2, dashArray: "6 4" }).addTo(d.group);
                d.core.on("contextmenu", event => insertDraftVertex(event.latlng));
                d.core.on("click", event => { if (d.line) promptTramoNivel(d.line, event.latlng); });
            }
            d.coords.forEach((coord, index) => {
                const marker = L.marker([coord[1], coord[0]], { draggable: true, icon: vertexIcon() }).addTo(d.group);
                marker.on("drag", event => {
                    const ll = event.target.getLatLng();
                    d.coords[index] = [ll.lng, ll.lat];
                    const updated = d.coords.map(c => [c[1], c[0]]);
                    if (d.halo) d.halo.setLatLngs(updated);
                    if (d.core) d.core.setLatLngs(updated);
                });
                marker.on("contextmenu", () => {
                    if (d.coords.length <= 2) { toast("La línea necesita al menos 2 vértices.", "error"); return; }
                    d.coords.splice(index, 1);
                    renderDraft();
                });
                d.markers.push(marker);
            });
        }

        function insertDraftVertex(latlng) {
            const d = state.draft;
            if (!d) return;
            const near = nearestPointOnPolyline(d.coords, [latlng.lng, latlng.lat]);
            d.coords.splice(near.segmento + 1, 0, [near.lng, near.lat]);
            renderDraft();
        }

        function promptTramoNivel(line, latlng) {
            if (!line || !line.geometria) return;
            const near = nearestPointOnPolyline(line.geometria.coordinates, [latlng.lng, latlng.lat]);
            syncNiveles(line, line.geometria.coordinates.length - 1);
            const actual = line.niveles[near.segmento] || "[POR DEFINIR]";
            const value = window.prompt(`Nivel del tramo ${near.segmento + 1} de ${line.id} (ej. N+40, N+110). Vacío = [POR DEFINIR]`, actual);
            if (value === null) return;
            line.niveles[near.segmento] = value.trim() || "[POR DEFINIR]";
            toast(`Tramo ${near.segmento + 1}: ${line.niveles[near.segmento]}`, "success");
        }

        function startNewLine() {
            clearDraft();
            state.mode = "draw";
            state.draft = { coords: [], line: null, group: null, halo: null, core: null, markers: [] };
            showLineForm();
            setActive("trazo-nueva-linea");
            setHint("Clic en el mapa: agrega vértices. Doble clic o Enter: termina y crea la línea. Esc: cancela. Clic derecho sobre la línea: inserta vértice; sobre un vértice: lo elimina.");
            map.doubleClickZoom.disable();
        }

        function finishDraft() {
            const d = state.draft;
            if (!d) return;
            const cleaned = [];
            d.coords.forEach(coord => {
                const last = cleaned[cleaned.length - 1];
                if (!last || haversineM(last[1], last[0], coord[1], coord[0]) > 1.5) cleaned.push(coord);
            });
            d.coords = cleaned;
            if (d.coords.length < 2) { toast("La línea necesita al menos 2 vértices.", "error"); return; }
            if (state.editingLineId) {
                const line = lineBeingEdited();
                if (line) {
                    line.geometria = { type: "LineString", coordinates: d.coords.slice() };
                    line.longitudM = Math.round(polylineLengthM(d.coords));
                    line.fechaActualizacion = new Date().toISOString();
                    syncNiveles(line, d.coords.length - 1);
                    // Las estaciones ancladas a esta línea se reproyectan sobre el
                    // nuevo recorrido (se ajustan al extremo si la línea se acortó).
                    reprojectStationsOfLine(line);
                    toast(`Línea ${line.id} actualizada (recuerda Guardar).`, "success");
                }
            } else {
                const id = (form.querySelector("#trazo-line-id")?.value || "").trim();
                if (!id) { toast("La línea necesita un ID.", "error"); return; }
                if (operationalMapState.lines.some(line => line.id === id)) { toast(`Ya existe una línea con el ID ${id}.`, "error"); return; }
                const tajoId = form.querySelector("#trazo-line-tajo")?.value || "";
                const tajo = (CONFIG.tajos || []).find(t => t.id === tajoId);
                const estado = form.querySelector("#trazo-line-estado")?.value || "disponible";
                const nivel = (form.querySelector("#trazo-line-nivel")?.value || "").trim() || "[POR DEFINIR]";
                const line = {
                    id,
                    title: `${id} · ${tajo ? tajo.nombre : tajoId}`,
                    tajo: tajoId,
                    estado,
                    diametroPulgadas: Number(form.querySelector("#trazo-line-diametro")?.value) || null,
                    longitudM: Math.round(polylineLengthM(d.coords)),
                    caudalM3h: null,
                    material: (form.querySelector("#trazo-line-material")?.value || "").trim() || "[POR DEFINIR]",
                    disponible: estado === "disponible",
                    fechaActualizacion: new Date().toISOString(),
                    niveles: d.coords.slice(0, -1).map(() => nivel),
                    geometria: { type: "LineString", coordinates: d.coords.slice() }
                };
                operationalMapState.lines.push(line);
                toast(`Línea ${id} creada (recuerda Guardar).`, "success");
            }
            exitMode();
            renderLineasOnMap();
        }

        /* ---------- Estaciones y sumideros ---------- */
        function startStations(tipo) {
            clearDraft();
            state.mode = tipo === "sumidero" ? "sumidero" : "station";
            showStationForm(tipo);
            setActive(tipo === "sumidero" ? "trazo-agregar-sumidero" : "trazo-agregar-estacion");
            setHint(tipo === "sumidero"
                ? "Clic en el mapa: crea un sumidero como punto libre (se asocia al tajo más cercano). Enter/Esc: salir."
                : "Clic cerca de una línea: la estación se ajusta al punto más cercano (guardando su posición en metros desde el inicio). Enter/Esc: salir.");
        }

        /* Verificaciones de integridad (reemplazan la antigua tolerancia de
           400 m al centro del tajo, que no representa el tamaño real de los
           tajos): coordenadas válidas dentro de la concesión, tajo asignado y
           estaciones conectadas a su ruta. */
        function verifyStationIntegrity(station) {
            const bounds = (CONFIG.mapa && CONFIG.mapa.bounds) || [[-90, -180], [90, 180]];
            const validCoords = Number.isFinite(station.lat) && Number.isFinite(station.lng)
                && station.lat >= bounds[0][0] && station.lat <= bounds[1][0]
                && station.lng >= bounds[0][1] && station.lng <= bounds[1][1];
            if (!validCoords) {
                toast(`[AVISO] ${station.id}: coordenadas fuera del área de la concesión ([lat, lng] inválidas).`, "error");
            }
            if (!station.tajoId) {
                toast(`[AVISO] ${station.id}: sin tajo asignado.`, "error");
            }
            if (station.tipo === "estacion") {
                const line = operationalMapState.lines.find(l => l.id === station.lineaId);
                if (!line || !line.geometria) {
                    toast(`[AVISO] ${station.id}: no está conectada a una línea (lineaId sin geometría).`, "error");
                } else if (station.posicionM != null && station.posicionM > Math.round(polylineLengthM(line.geometria.coordinates)) + 1) {
                    toast(`[AVISO] ${station.id}: posicionM (${station.posicionM} m) supera la longitud de ${line.id}.`, "error");
                }
            }
        }

        function addStationAt(latlng, tipo) {
            const idInput = form.querySelector("#trazo-st-id");
            const id = (idInput?.value || "").trim();
            if (!id) { toast("Asigna un ID a la estación.", "error"); return; }
            if (operationalMapState.stations.some(station => station.id === id)) { toast(`Ya existe una estación con el ID ${id}.`, "error"); return; }
            const estado = form.querySelector("#trazo-st-estado")?.value || "operativo";
            let station;
            if (tipo === "estacion") {
                let best = null;
                operationalMapState.lines.forEach(line => {
                    if (!line.geometria || isDemoItem(line)) return;
                    const near = nearestPointOnPolyline(line.geometria.coordinates, [latlng.lng, latlng.lat]);
                    if (!best || near.dist < best.dist) best = { dist: near.dist, near, line };
                });
                if (!best) { toast("No hay líneas propias para asociar la estación. Crea una con «Nueva línea» (los recorridos [DATO DE EJEMPLO] no admiten estaciones propias).", "error"); return; }
                station = {
                    id,
                    lineaId: best.line.id,
                    tajoId: best.line.tajo,
                    nombre: `${id} · ${best.line.tajo}`,
                    estado,
                    tipo: "estacion",
                    lat: best.near.lat,
                    lng: best.near.lng,
                    posicionM: Math.round(best.near.posM),
                    aproximado: false
                };
            } else {
                let nearestTajo = null;
                let nearestDist = Infinity;
                (CONFIG.tajos || []).forEach(tajo => {
                    const center = tajoCenter(tajo);
                    if (!center) return;
                    const dist = haversineM(latlng.lat, latlng.lng, center[0], center[1]);
                    if (dist < nearestDist) { nearestDist = dist; nearestTajo = tajo; }
                });
                station = {
                    id,
                    lineaId: null,
                    tajoId: nearestTajo ? nearestTajo.id : null,
                    nombre: `${id} · ${nearestTajo ? nearestTajo.nombre : "[POR DEFINIR]"}`,
                    estado,
                    tipo: "sumidero",
                    lat: latlng.lat,
                    lng: latlng.lng,
                    posicionM: null,
                    aproximado: false
                };
            }
            operationalMapState.stations.push(station);
            verifyStationIntegrity(station);
            if (tipo === "estacion") toast(`Estación ${id} sobre ${station.lineaId} (${station.posicionM} m desde el inicio).`, "success");
            else toast(`Sumidero ${id} creado (tajo ${station.tajoId || "[POR DEFINIR]"}).`, "success");
            if (idInput) {
                const match = id.match(/^(.*?)(\d+)\s*$/);
                if (match) idInput.value = match[1] + String(Number(match[2]) + 1).padStart(match[2].length, "0");
            }
            renderMapTree();
            updateOperationalLOD();
        }

        /* ---------- Editar / borrar ---------- */
        function pickLineToEdit(latlng) {
            const point = map.latLngToContainerPoint(latlng);
            let best = null;
            let bestDist = 20;
            operationalMapState.lines.forEach(line => {
                if (!line.geometria) return;
                const near = nearestPointOnPolyline(line.geometria.coordinates, [latlng.lng, latlng.lat]);
                const dist = point.distanceTo(map.latLngToContainerPoint([near.lat, near.lng]));
                if (dist < bestDist) { bestDist = dist; best = line; }
            });
            if (!best) { toast("Haz clic sobre una línea para editarla.", "error"); return; }
            if (isDemoItem(best)) {
                toast(`[DATO DE EJEMPLO] ${best.id} es un recorrido ilustrativo y no se edita. Traza tu propia línea o usa «Usar mis trazados».`, "error");
                return;
            }
            state.editingLineId = best.id;
            state.draft = { coords: best.geometria.coordinates.map(coord => [coord[0], coord[1]]), line: best, group: null, halo: null, core: null, markers: [] };
            renderDraft();
            setHint(`Editando ${best.id}: arrastra vértices; clic sobre un tramo edita su nivel; clic derecho sobre la línea inserta vértice y sobre un vértice lo elimina. Enter: termina. Esc: cancela.`);
        }

        function confirmEraseStation(station) {
            if (isDemoItem(station)) {
                toast(`[DATO DE EJEMPLO] ${station.id} no se borra: los ejemplos se restauran al recargar. Cambia a «Usar mis trazados» para borrar datos propios.`, "error");
                return;
            }
            if (!window.confirm(`¿Borrar la estación ${station.id}?`)) return;
            operationalMapState.stations = operationalMapState.stations.filter(item => item !== station);
            toast("Estación borrada (recuerda Guardar).", "success");
            renderLineasOnMap();
        }

        function confirmEraseLine(line) {
            if (isDemoItem(line)) {
                toast(`[DATO DE EJEMPLO] ${line.id} no se borra: los ejemplos se restauran al recargar. Cambia a «Usar mis trazados» para borrar datos propios.`, "error");
                return;
            }
            const count = operationalMapState.stations.filter(station => station.lineaId === line.id).length;
            if (!window.confirm(`¿Borrar la línea ${line.id}${count ? ` y sus ${count} estaciones` : ""}?`)) return;
            operationalMapState.lines = operationalMapState.lines.filter(item => item !== line);
            operationalMapState.stations = operationalMapState.stations.filter(station => station.lineaId !== line.id);
            toast("Línea borrada (recuerda Guardar).", "success");
            renderLineasOnMap();
        }

        function eraseAt(latlng) {
            const point = map.latLngToContainerPoint(latlng);
            let pick = null;
            let bestDist = 24;
            operationalMapState.stations.forEach(station => {
                const dist = point.distanceTo(map.latLngToContainerPoint([station.lat, station.lng]));
                if (dist < bestDist) { bestDist = dist; pick = { kind: "station", item: station }; }
            });
            if (!pick) {
                bestDist = 20;
                operationalMapState.lines.forEach(line => {
                    if (!line.geometria) return;
                    const near = nearestPointOnPolyline(line.geometria.coordinates, [latlng.lng, latlng.lat]);
                    const dist = point.distanceTo(map.latLngToContainerPoint([near.lat, near.lng]));
                    if (dist < bestDist) { bestDist = dist; pick = { kind: "line", item: line }; }
                });
            }
            if (!pick) { toast("No hay una línea o estación cerca del clic.", "error"); return; }
            if (pick.kind === "station") confirmEraseStation(pick.item);
            else confirmEraseLine(pick.item);
        }

        /* ---------- Exportar / importar / guardar ---------- */
        function exportJson() {
            // El export incluye los recorridos manuales y sus grupos paralelos
            // (base): las posicionM y geometrías son las mismas que en pantalla,
            // independientes del zoom.
            const payload = {
                exportado: new Date().toISOString(),
                fuente: "Trazado manual proporcionado por el usuario / borrador local",
                lineas: operationalMapState.lines.map(toSharePointLine),
                estaciones: operationalMapState.stations.map(toSharePointStation),
                gruposParalelos: (operationalMapState.grupos || []).map(toSharePointGrupo)
            };
            const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
            const url = URL.createObjectURL(blob);
            const link = document.createElement("a");
            link.href = url;
            link.download = "mapa-bombeo-trazo.json";
            document.body.appendChild(link);
            link.click();
            link.remove();
            URL.revokeObjectURL(url);
            toast(`JSON exportado: ${payload.lineas.length} rutas, ${payload.estaciones.length} estaciones y ${payload.gruposParalelos.length} grupos paralelos (estructura de la lista SharePoint).`, "success");
        }

        function importData(raw) {
            const data = importMapData(raw);
            data.lines.forEach(line => {
                const index = operationalMapState.lines.findIndex(item => item.id === line.id);
                if (index >= 0) operationalMapState.lines[index] = line;
                else operationalMapState.lines.push(line);
            });
            data.stations.forEach(station => {
                const index = operationalMapState.stations.findIndex(item => item.id === station.id);
                if (index >= 0) operationalMapState.stations[index] = station;
                else operationalMapState.stations.push(station);
            });
            (data.grupos || []).forEach(grupo => {
                const index = operationalMapState.grupos.findIndex(item => item.id === grupo.id);
                if (index >= 0) operationalMapState.grupos[index] = grupo;
                else operationalMapState.grupos.push(grupo);
            });
            renderLineasOnMap();
            toast(`Importadas ${data.lines.length} líneas, ${data.stations.length} estaciones${(data.grupos || []).length ? ` y ${data.grupos.length} grupos paralelos` : ""} (recuerda Guardar).`, "success");
        }

        function snapDraftVertex(latlng) {
            // Ajusta un vértice dibujado al extremo de una línea PROPIA si está a
            // ≤14 px: así los empalmes comparten coordenadas exactas (2→1, 3→1...).
            if (!operationalMapState || !operationalMapState.lines.length) return latlng;
            const point = map.latLngToContainerPoint(latlng);
            let best = null, bestDist = 14;
            operationalMapState.lines.forEach(line => {
                if (isDemoItem(line) || !line.geometria || line.geometria.type !== "LineString") return;
                const coords = line.geometria.coordinates;
                [coords[0], coords[coords.length - 1]].forEach(pair => {
                    const candidate = L.latLng(pair[1], pair[0]);
                    const dist = point.distanceTo(map.latLngToContainerPoint(candidate));
                    if (dist < bestDist) { bestDist = dist; best = candidate; }
                });
            });
            return best || latlng;
        }

        /* ---------- Eventos ---------- */
        map.on("click", event => {
            if (state.mode === "draw") {
                const snapped = snapDraftVertex(event.latlng);
                state.draft.coords.push([snapped.lng, snapped.lat]);
                renderDraft();
            } else if (state.mode === "station" || state.mode === "sumidero") {
                addStationAt(event.latlng, state.mode === "sumidero" ? "sumidero" : "estacion");
            } else if (state.mode === "erase") {
                eraseAt(event.latlng);
            } else if (state.mode === "edit" && !state.editingLineId) {
                pickLineToEdit(event.latlng);
            }
        });
        map.on("dblclick", () => { if (state.mode === "draw") finishDraft(); });

        document.addEventListener("keydown", event => {
            const tag = (event.target && event.target.tagName) || "";
            if (tag === "INPUT" || tag === "SELECT" || tag === "TEXTAREA") return;
            if (event.key === "Escape") exitMode();
            if (event.key === "Enter" && (state.mode === "draw" || state.mode === "edit")) finishDraft();
        });

        bar.querySelector("#trazo-nueva-linea").addEventListener("click", startNewLine);
        bar.querySelector("#trazo-agregar-estacion").addEventListener("click", () => startStations("estacion"));
        bar.querySelector("#trazo-agregar-sumidero").addEventListener("click", () => startStations("sumidero"));
        bar.querySelector("#trazo-editar").addEventListener("click", () => {
            clearDraft();
            state.mode = "edit";
            form.hidden = true;
            setActive("trazo-editar");
            setHint("Clic sobre una línea para editarla. Luego: arrastra vértices, clic en un tramo para su nivel, clic derecho inserta/elimina vértices. Enter: termina. Esc: cancela.");
        });
        bar.querySelector("#trazo-borrar").addEventListener("click", () => {
            clearDraft();
            state.mode = "erase";
            form.hidden = true;
            setActive("trazo-borrar");
            setHint("Clic sobre una línea o estación para borrarla (pide confirmación). Esc: salir.");
        });
        bar.querySelector("#trazo-guardar").addEventListener("click", () => {
            const sinEstaciones = (operationalMapState.lines || []).filter(line =>
                !isDemoItem(line) && !(operationalMapState.stations || []).some(s => s.lineaId === line.id)
            );
            const result = writeLocalMapData();
            if (!result || result.error) {
                toast("No se pudo guardar en localStorage: " + (result ? result.error : "sin estado") + ". Los datos siguen en pantalla; usa Exportar JSON.", "error");
                return;
            }
            if (sinEstaciones.length) {
                toast(`[AVISO] Líneas sin estaciones propias: ${sinEstaciones.map(l => l.id).join(", ")}. Una línea debe tener al menos una estación (cada estación pertenece a una sola línea).`, "error");
            }
            const demoCount = operationalMapState.lines.filter(isDemoItem).length + operationalMapState.stations.filter(isDemoItem).length;
            toast(`Borrador guardado: ${result.lineas} líneas y ${result.estaciones} estaciones propias${demoCount ? ` (${demoCount} elementos [DATO DE EJEMPLO] no se guardan)` : ""}.`, "success");
        });
        bar.querySelector("#trazo-exportar").addEventListener("click", exportJson);
        bar.querySelector("#trazo-importar").addEventListener("click", () => fileInput.click());
        fileInput.addEventListener("change", () => {
            const file = fileInput.files && fileInput.files[0];
            if (!file) return;
            const reader = new FileReader();
            reader.onload = () => {
                try {
                    importData(JSON.parse(String(reader.result)));
                } catch (error) {
                    toast("No se pudo leer el JSON: " + error.message, "error");
                }
            };
            reader.readAsText(file);
            fileInput.value = "";
        });

        setHint("Modo trazado activo (?trazar=1). Los cambios son un borrador local: Guarda, Exporta o Importa JSON.");
    }

    /* ---------- Desplazamiento compensado bajo el menú fijo ----------
       Al hacer scroll, el navbar pasa a `position: fixed` (ver
       `.header-top.scrolled .nav-bar`), así que deja de ocupar espacio en el
       flujo y se SUPERPONE al contenido. Un `scrollIntoView({block:"start"})`
       deja el destino pegado al borde superior del viewport y el menú tapa las
       primeras decenas de píxeles: exactamente lo que ocultaba el título y la
       fila de tarjetas de Torres de llenado.

       Aquí se calcula la posición a mano:

         destino = topDelBloque + scrollActual − altoDelMenuFijo − margen

       La altura del menú NO se estima: se mide con `getBoundingClientRect()`,
       de modo que sigue siendo correcta con otro zoom del navegador, con la
       topbar visible o con el menú ya colapsado. El margen da aire para que el
       título no quede rozando el borde.

       Se usa `behavior: "smooth"` pero SIN depender de él para el resultado: si
       el navegador no anima (o el usuario pidió movimiento reducido), la
       posición final es la misma. */
    function desplazarAIndicadores(bloque) {
        const destino = bloque || document.getElementById("torres-mapa");
        if (!destino) return;

        const ir = () => {
            const margen = 12;
            /* ALTURA DEL MENÚ: se mide SIEMPRE, no solo cuando ya está fijo.
               Ese era el error anterior: al pulsar la pestaña la página
               todavía está arriba, el navbar es `relative` y devolvía 0, así
               que no se compensaba nada; al desplazarse, el navbar pasa a
               `fixed`, se superpone y tapa el título. La altura del menú es la
               misma antes y después de fijarse (74 px), así que se usa la
               medición actual para prever el estado FINAL del scroll. */
            const navBar = document.querySelector(".header-top .nav-bar");
            const altoMenu = navBar ? Math.round(navBar.getBoundingClientRect().height) : 0;

            const topDocumento = destino.getBoundingClientRect().top + window.pageYOffset;
            /* El navbar solo se fija cuando el scroll pasa el umbral del
               header sticky (50 px). Por debajo de eso sigue en el flujo y ya
               ocupa su espacio: restarlo otra vez dejaría el bloque demasiado
               arriba. */
            const umbralFijado = 50;
            const y = topDocumento > umbralFijado
                ? topDocumento - altoMenu - margen
                : topDocumento - margen;

            const reducido = window.matchMedia
                && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
            window.scrollTo({
                top: Math.max(0, Math.round(y)),
                behavior: reducido ? "auto" : "smooth"
            });

            /* ---------- CORRECCIÓN DE ASENTAMIENTO ----------
               Al pasar de 50 px de scroll, `.header-top.scrolled .topbar`
               cambia a `display:none` y el body recibe `padding-top` igual a
               la altura del navbar: el contenido se DESPLAZA respecto al
               cálculo previo (la topbar deja de ocupar su hueco). Por eso el
               destino calculado antes de fijarse queda unas decenas de píxeles
               por encima de lo previsto y el título sigue bajo el menú.

               En vez de modelar ese efecto (que depende del CSS), se mide el
               resultado y se corrige la diferencia. Converge en una o dos
               pasadas de ~120 ms, ocurre SOLO al pulsar la pestaña y antes de
               que el mapa termine de cargar, así que no hay saltos tardíos.
               Se usa `behavior:"auto"` en la corrección para que la página no
               se quede «persiguiendo» una animación. */
            let intentos = 0;
            const asentar = () => {
                intentos += 1;
                const nav2 = document.querySelector(".header-top .nav-bar");
                const limite = nav2 ? Math.round(nav2.getBoundingClientRect().bottom) : 0;
                const caja = destino.querySelector(".bombeo-seccion-titulo") || destino;
                const arribaReal = Math.round(caja.getBoundingClientRect().top);
                const delta = arribaReal - (limite + margen);
                /* Tolerancia de 2 px: por debajo de eso ya está donde debe y
                   seguir moviendo produciría micro-saltos. */
                if (Math.abs(delta) <= 2) return;
                window.scrollTo({ top: Math.max(0, Math.round(window.pageYOffset + delta)), behavior: "auto" });
                if (intentos < 3) window.setTimeout(asentar, 120);
            };
            window.setTimeout(asentar, 260);
        };

        /* El panel acaba de pasar de `display:none` a `block`. Si se mide en el
           mismo tick, el navegador puede devolver la caja del layout anterior
           (alto 0 o posición heredada). Se fuerza un reflow leyendo una
           propiedad y se ejecuta en el siguiente frame, cuando el bloque ya
           tiene su altura definitiva. */
        void destino.offsetHeight;
        if (typeof requestAnimationFrame === "function") {
            requestAnimationFrame(() => requestAnimationFrame(ir));
        } else {
            window.setTimeout(ir, 32);
        }
    }

    /* ---------- Tabs (Documentos / Disponibilidad) ---------- */
    function initSistemaTabs(sistemaId) {
        activeSistemaId = sistemaId || activeSistemaId;
        /* Pestañas en píldora (.bombeo-tab). Se mantiene el soporte del
           marcado antiguo (.sistema-tab) por si otra página aún lo usa.
           `:not(.bombeo-tab-enlace)` excluye el acceso a la app: comparte la
           clase por estilo, pero es un ENLACE de salida, no un panel. Sin esta
           exclusión el conmutador lo marcaría como pestaña activa y le pondría
           `aria-current` a una salida. */
        const tabs = document.querySelectorAll(".bombeo-tab:not(.bombeo-tab-enlace), .sistema-tab:not(.bombeo-tab-enlace)");
        if (!tabs.length) return;

        function activateTab(tab, options) {
            const opts = options || {};
            tabs.forEach(x => {
                const activo = x.getAttribute("data-tab") === tab;
                x.classList.toggle("active", activo);
                /* Accesibilidad: la pestaña activa se anuncia como página actual. */
                if (x.tagName === "BUTTON") {
                    if (activo) x.setAttribute("aria-current", "page");
                    else x.removeAttribute("aria-current");
                }
            });
            document.querySelectorAll(".sistema-panel").forEach(p => { p.style.display = "none"; });
            const panel = document.querySelector(`.sistema-panel[data-panel="${tab}"]`);
            if (panel) panel.style.display = "block";
            // El botón «volver arriba» tapaba los controles del mapa.
            document.body.classList.toggle("mapa-disponibilidad-activo", tab === "disponibilidad");

            /* ---------- AISLAMIENTO ENTRE VISTAS ----------
               Torres de llenado y el mapa de bombeo no comparten estado. Al
               SALIR del mapa de bombeo se cierra la ficha abierta (la hoja
               deslizante #mapa-sheet) y se ocultan los tooltips de Leaflet, de
               modo que al volver no reaparezca un detalle que ya no
               corresponde. No se destruyen datos ni filtros: al regresar, el
               mapa sigue con su selección y sus capas.
               Los tooltips se cierran sobre TODAS las instancias conocidas
               porque cada vista tiene su propio objeto `map` de Leaflet. */
            if (tab !== "disponibilidad") {
                if (typeof closeDetalleSheet === "function") closeDetalleSheet();
                [operationalMapState, torresMapState].forEach(st => {
                    if (!st || !st.map) return;
                    try { st.map.closeTooltip(); } catch (e) { /* sin tooltip abierto */ }
                });
            }

            /* Documentos: el explorador documental compartido (js/doc-explorer.js)
               difiere su propia carga hasta que esta pestaña se muestra. No se
               vuelve a arrancar desde aquí para no duplicar peticiones. */

            if (tab === "disponibilidad") {
                const mapSection = document.getElementById("estaciones-mapa");
                // Solo se desplaza cuando el usuario cambia de pestaña, no al cargar.
                if (opts.scroll !== false && mapSection) mapSection.scrollIntoView({ behavior: "smooth", block: "start" });
                window.setTimeout(() => {
                    if (!operationalMapState || !operationalMapState.map) return;
                    operationalMapState.map.invalidateSize();
                    // Primer encuadre válido (por si el panel estaba oculto al crear el mapa).
                    if (operationalMapState.fitTajosOnce) operationalMapState.fitTajosOnce();
                    // Recalcula clustering/etiquetas: dependen del tamaño real del mapa.
                    updateOperationalLOD();
                }, 60);
            }

            /* Torres de llenado: la vista se construye la PRIMERA vez que se
               entra (así la página no paga el coste de un mapa que quizá nadie
               abra) y después solo se recalcula el tamaño del lienzo. */
            if (tab === "torres") {
                const host = document.getElementById("torres-mapa");
                const vacio = host && !host.querySelector(".mapa-header");
                if (vacio) renderTorresLlenado("torres-mapa");
                /* DESPLAZAMIENTO AL BLOQUE DE INDICADORES.
                   `scrollIntoView({block:"start"})` ponía el borde superior de
                   #torres-mapa pegado al borde del viewport, y el menú fijo
                   (.header-top.scrolled .nav-bar, position:fixed) tapaba el
                   título y la fila de tarjetas. Ahora se calcula la posición y
                   se resta la altura REAL del menú más un margen, de modo que
                   lo primero que se ve son los indicadores completos y, justo
                   debajo, el mapa.
                   Se ejecuta SOLO al pulsar la pestaña (respeta opts.scroll) y
                   una sola vez: el `invalidateSize` posterior no vuelve a
                   desplazar, así no hay saltos cuando el mapa termina de
                   cargar. */
                if (opts.scroll !== false) desplazarAIndicadores(host);
                window.setTimeout(() => {
                    if (torresMapState && torresMapState.map) torresMapState.map.invalidateSize();
                }, 60);
            }
        }

        tabs.forEach(t => {
            t.addEventListener("click", function () { activateTab(this.getAttribute("data-tab")); });
        });

        /* Estado inicial: `?tab=` en la URL manda sobre la pestaña marcada en
           el HTML. Así un enlace puede abrir directamente Documentos y el
           estado sobrevive a recargar o abrir en otra pestaña. Sin parámetro
           (o con un valor desconocido) se respeta el `active` del marcado,
           que en Bombeo.aspx es el mapa. */
        const pedida = String(new URLSearchParams(window.location.search).get("tab") || "")
            .toLowerCase().trim();
        let inicial = pedida;
        if (pedida) {
            const existe = Array.prototype.some.call(
                tabs, t => String(t.getAttribute("data-tab") || "").toLowerCase() === pedida
            );
            if (!existe) inicial = "";
        }
        if (!inicial) {
            const marcada = document.querySelector(".bombeo-tab.active, .sistema-tab.active");
            inicial = marcada ? marcada.getAttribute("data-tab") : "disponibilidad";
        }
        activateTab(inicial, { scroll: false });
        activateSistemaTab = activateTab;
    }

    /* ==================================================================
       TORRES DE LLENADO · vista independiente
       ==================================================================
       Pestaña propia en Bombeo.aspx (`data-panel="torres"`). Reproduce la
       ESTRUCTURA visual del mapa de bombeo —fila de indicadores + mapa base
       con sus controles— pero SIN datos operativos: no hereda bombas, líneas,
       filtros, contadores ni capas del sistema de bombeo.

       ESTADO ACTUAL: estructura creada, pendiente de conectar a su fuente de
       datos. Por eso los indicadores muestran «—» y no ceros: un 0 se leería
       como una medición real de «ninguna torre operativa» y no es eso.

       MAPA SEPARADO: se crea su propia instancia de Leaflet sobre
       `#leaflet-torres-map`, con su propio estado en `torresMapState`. No
       comparte nada con `operationalMapState`, así que entrar o salir de esta
       pestaña no puede alterar el mapa de bombeo. */
    let torresMapState = null;

    function renderTorresLlenado(containerId) {
        const c = document.getElementById(containerId);
        if (!c) return;
        if (typeof L === "undefined") {
            c.innerHTML = renderEmptyState("Mapa no disponible", "Leaflet no está cargado localmente.");
            return;
        }

        const tema = CONFIG.tema || {};
        const varsTema = [
            `--bm-acento:${tema.acento || "#00AFAA"}`,
            `--bm-pista:${tema.pistaMedidor || "#E2E8F0"}`,
            `--bm-linea:${tema.lineaTenue || "#E2E8F0"}`,
            `--bm-fondo:${tema.fondo || "#EDF1F5"}`,
            `--bm-texto:${tema.texto || "#101C26"}`,
            `--bm-texto-suave:${tema.textoSuave || "#5B6B7A"}`,
            `--bm-radio:${tema.radioTarjeta || "18px"}`,
            `--bm-radio-icono:${tema.radioIcono || "11px"}`,
            `--bm-sombra:${tema.sombraTarjeta || "0 1px 3px rgba(16,28,38,.07)"}`
        ].join(";");

        /* UNA sola sección, a todo el ancho: se retiraron las filas «Líneas» y
           «Bombas» y el medidor semicircular «Bombas Dewatering», así que la
           rejilla de dos columnas dejaría 330 px vacíos. */
        c.innerHTML = `
            <div class="mapa-header bombeo-encabezado" style="${varsTema}">
                <div class="bombeo-grid bombeo-grid-torres">
                    <div class="bombeo-secciones">
                        <section class="bombeo-seccion" data-seccion="torres">
                            <header class="bombeo-seccion-head">
                                <h3 class="bombeo-seccion-titulo">Torres de llenado</h3>
                                <span class="bombeo-seccion-total" data-total-torres></span>
                            </header>
                            <div class="bombeo-cards" id="torres-kpis" role="list"></div>
                        </section>
                    </div>
                </div>
            </div>
            <div class="mapa-leyenda bombeo-leyenda" id="torres-leyenda"></div>
            <div class="mapa-operacional-grid">
                <div class="mapa-container mapa-leaflet-shell">
                    <div id="leaflet-torres-map" class="leaflet-operational-map"></div>

                    <!-- Sin rail de tajos ni de estados: esas listas son del
                         sistema de bombeo. Los controles propios de torres se
                         añadirán aquí cuando exista su fuente de datos. -->

                    <div class="mapa-baselayers" id="torres-baselayers" role="radiogroup" aria-label="Mapa base"></div>

                    <div class="mapa-control-stack">
                        <button type="button" class="mapa-ctrl" id="torres-fullscreen" aria-label="Pantalla completa"><i class="fas fa-expand"></i></button>
                        <button type="button" class="mapa-ctrl" id="torres-recenter" aria-label="Ver toda la mina"><i class="fas fa-crosshairs"></i></button>
                    </div>
                </div>
            </div>
        `;

        renderTorresKpis();
        montarMapaTorres();
    }

    /* Fila única de indicadores. Cuatro tarjetas con el MISMO diseño y los
       mismos colores que las del sistema de bombeo, pero sin valores: «—» en
       número y porcentaje. No se pinta barra de progreso porque no hay
       proporción que representar. */
    function renderTorresKpis() {
        const cont = document.getElementById("torres-kpis");
        if (!cont) return;
        const etiquetaEp = (CONFIG.estadosEtiquetas && CONFIG.estadosEtiquetas.enProceso) || "En proceso";
        const paleta = CONFIG.temaEstados || {};
        const orden = [
            { clave: "operativo", etiqueta: "Operativas", icono: "fa-check-circle" },
            { clave: "standby", etiqueta: "Standby", icono: "fa-pause-circle" },
            { clave: "down", etiqueta: "Down", icono: "fa-times-circle" },
            { clave: "enProceso", etiqueta: etiquetaEp, icono: "fa-clock" }
        ];
        cont.innerHTML = orden.map(o => {
            const p = paleta[o.clave] || paleta.enProceso || { texto: "#5B6B7A", tinte: "#EDF1F5", relleno: "#CBD5E1" };
            return `<article class="bombeo-kpi is-pendiente" role="listitem"
                aria-label="${o.etiqueta}: sin datos"
                style="--kpi-texto:${p.texto};--kpi-tinte:${p.tinte};--kpi-relleno:${p.relleno}">
                <div class="bombeo-kpi-top">
                    <span class="bombeo-kpi-icono" aria-hidden="true"><i class="fas ${o.icono}"></i></span>
                    <span class="bombeo-kpi-nombre">${o.etiqueta}</span>
                    <span class="bombeo-kpi-chip">—</span>
                </div>
                <div class="bombeo-kpi-num"><b>—</b><span> / —</span></div>
            </article>`;
        }).join("");

        const total = document.querySelector("[data-total-torres]");
        if (total) total.textContent = "";
    }

    /* Mapa base de torres: SOLO fondo y navegación. Sin bombas, líneas,
       marcadores, etiquetas, trazados de referencia ni animaciones. */
    function montarMapaTorres() {
        const host = document.getElementById("leaflet-torres-map");
        if (!host) return;
        /* Si ya existe, solo se recalcula el tamaño: recrear la instancia en
           cada entrada a la pestaña dejaría listeners huérfanos. */
        if (torresMapState && torresMapState.map) {
            window.setTimeout(() => torresMapState.map.invalidateSize(), 60);
            return;
        }

        const mapConfig = CONFIG.mapa;
        const map = L.map("leaflet-torres-map", {
            crs: L.CRS.EPSG3857,
            center: mapConfig.center,
            zoom: mapConfig.zoomInicial || mapConfig.zoom,
            minZoom: mapConfig.minZoom,
            maxZoom: mapConfig.maxZoom,
            maxBounds: mapConfig.bounds,
            maxBoundsViscosity: 0.85,
            zoomControl: false,
            attributionControl: false
        });
        L.control.zoom({ position: "bottomright", zoomInTitle: "Acercar", zoomOutTitle: "Alejar" }).addTo(map);
        L.control.scale({ imperial: false, position: "bottomleft" }).addTo(map);

        /* Capas base: misma configuración y mismo comportamiento que el mapa
           de bombeo, pero instancias propias. */
        const baseLayers = {};
        let activeBase = null;
        const shell = host.closest(".mapa-leaflet-shell");

        const setBaseLayer = key => {
            if (activeBase) { map.removeLayer(activeBase); activeBase = null; }
            if (shell) shell.classList.toggle("mapa-sin-fondo", key === "ninguno");
            if (key !== "ninguno" && baseLayers[key]) activeBase = baseLayers[key].addTo(map);
            document.querySelectorAll("#torres-baselayers [data-baselayer]").forEach(btn => {
                const on = btn.dataset.baselayer === key;
                btn.classList.toggle("active", on);
                btn.setAttribute("aria-checked", on ? "true" : "false");
                btn.tabIndex = on ? 0 : -1;
            });
        };

        if (mapConfig.baseLayers && mapConfig.baseLayers.satelite && mapConfig.baseLayers.satelite.url) {
            baseLayers.satelite = L.tileLayer(mapConfig.baseLayers.satelite.url, { maxZoom: mapConfig.maxZoom });
        }
        if (mapConfig.baseLayers && mapConfig.baseLayers.calles && mapConfig.baseLayers.calles.url) {
            baseLayers.calles = L.tileLayer(mapConfig.baseLayers.calles.url, { maxZoom: mapConfig.maxZoom });
        }

        const preview = cfg => {
            if (!cfg || !cfg.url || !mapConfig.permitirTilesExternos) return null;
            const z = 13;
            const n = Math.pow(2, z);
            const latRad = mapConfig.center[0] * Math.PI / 180;
            const x = Math.floor((mapConfig.center[1] + 180) / 360 * n);
            const y = Math.floor((1 - Math.log(Math.tan(latRad) + 1 / Math.cos(latRad)) / Math.PI) / 2 * n);
            return cfg.url.replace("{z}", z).replace("{y}", y).replace("{x}", x).replace("{s}", "a");
        };

        const cont = document.getElementById("torres-baselayers");
        if (cont) {
            const opciones = [
                { key: "satelite", label: "Satélite", prev: preview(mapConfig.baseLayers.satelite) },
                { key: "calles", label: "Mapa", prev: preview(mapConfig.baseLayers.calles) }
            ];
            cont.innerHTML = opciones.map(o => `
                <button type="button" class="mapa-baselayer" data-baselayer="${o.key}" role="radio" aria-checked="false" tabindex="-1" aria-label="Mapa base: ${o.label}">
                    <span class="mapa-baselayer-thumb ${o.prev ? "" : "mapa-baselayer-thumb-none"}" ${o.prev ? `style="background-image:url('${o.prev}')"` : ""}></span>
                    <span class="mapa-baselayer-label">${o.label}</span>
                </button>`).join("");
            cont.querySelectorAll("[data-baselayer]").forEach(btn => {
                btn.addEventListener("click", () => setBaseLayer(btn.dataset.baselayer));
            });
        }
        setBaseLayer("satelite");

        document.getElementById("torres-recenter")?.addEventListener("click", () => {
            map.flyTo(mapConfig.center, mapConfig.zoomInicial || mapConfig.zoom, { duration: duracionVuelo() });
        });
        document.getElementById("torres-fullscreen")?.addEventListener("click", () => {
            if (!shell) return;
            if (document.fullscreenElement) document.exitFullscreen();
            else if (shell.requestFullscreen) shell.requestFullscreen();
        });

        torresMapState = { map, baseLayers };
    }

    /* ---------- Toast ---------- */
    function toast(message, type = "info") {
        let container = document.querySelector(".toast-container");
        if (!container) {
            container = document.createElement("div");
            container.className = "toast-container";
            document.body.appendChild(container);
        }
        const el = document.createElement("div");
        el.className = "toast-custom " + type;
        el.textContent = message;
        container.appendChild(el);
        setTimeout(() => el.remove(), 4000);
    }

    /* ---------- Init carousel (solo si existe jQuery + Owl) ---------- */
    function initCarousel() {
        if (typeof jQuery === "undefined" || typeof jQuery.fn.owlCarousel === "undefined") return;
        var $carousel = jQuery(".header-carousel");
        if ($carousel.length && !$carousel.hasClass("owl-loaded")) {
            $carousel.owlCarousel({
                animateOut: "fadeOut",
                items: 1,
                margin: 0,
                stagePadding: 0,
                autoplay: true,
                smartSpeed: 1000,
                dots: false,
                loop: true,
                nav: true,
                navText: ['<i class="bi bi-arrow-left"></i>', '<i class="bi bi-arrow-right"></i>']
            });
        }

        // Carrusel de línea de tiempo (iniciativas estratégicas)
        var $timeline = jQuery(".timeline-carousel");
        if ($timeline.length && !$timeline.hasClass("owl-loaded")) {
            $timeline.owlCarousel({
                items: 3,
                margin: 24,
                loop: false,
                dots: true,
                nav: true,
                navText: ['<i class="fas fa-chevron-left"></i>', '<i class="fas fa-chevron-right"></i>'],
                smartSpeed: 600,
                responsiveClass: true,
                responsive: {
                    0:   { items: 1, margin: 16 },
                    768: { items: 2, margin: 20 },
                    992: { items: 3, margin: 24 }
                }
            });
        }

        // Galería del equipo (Nosotros)
        var $equipoGaleria = jQuery(".equipo-galeria");
        if ($equipoGaleria.length && !$equipoGaleria.hasClass("owl-loaded")) {
            $equipoGaleria.owlCarousel({
                items: 1,
                margin: 16,
                loop: true,
                autoplay: true,
                autoplayTimeout: 4000,
                autoplayHoverPause: true,
                dots: true,
                nav: true,
                navText: ['<i class="fas fa-chevron-left"></i>', '<i class="fas fa-chevron-right"></i>'],
                smartSpeed: 700,
                responsiveClass: true,
                responsive: {
                    0:   { items: 1, margin: 12 },
                    768: { items: 2, margin: 16 },
                    992: { items: 3, margin: 20 }
                }
            });
        }
    }

    /* ---------- Lightbox (ventana emergente de imágenes) ---------- */
    function initLightbox() {
        // Crear el contenedor si no existe
        let lb = document.getElementById("lightbox");
        if (!lb) {
            lb = document.createElement("div");
            lb.id = "lightbox";
            lb.className = "lightbox";
            lb.innerHTML = `
                <button class="lightbox-close" aria-label="Cerrar"><i class="fas fa-times"></i></button>
                <button class="lightbox-nav lightbox-prev" aria-label="Anterior"><i class="fas fa-chevron-left"></i></button>
                <button class="lightbox-nav lightbox-next" aria-label="Siguiente"><i class="fas fa-chevron-right"></i></button>
                <div class="lightbox-content">
                    <img class="lightbox-img" src="" alt="">
                    <div class="lightbox-caption"></div>
                </div>
            `;
            document.body.appendChild(lb);
        }

        const imgEl = lb.querySelector(".lightbox-img");
        const captionEl = lb.querySelector(".lightbox-caption");
        let images = [];
        let currentIndex = 0;

        function getAllImages() {
            return Array.from(document.querySelectorAll(".img-lightbox"));
        }

        function show(index) {
            images = getAllImages();
            if (!images.length) return;
            currentIndex = (index + images.length) % images.length;
            const target = images[currentIndex];
            imgEl.src = target.getAttribute("src");
            imgEl.alt = target.getAttribute("alt") || "";
            const caption = target.getAttribute("data-lightbox-caption") || target.getAttribute("alt") || "";
            captionEl.textContent = caption;
            captionEl.style.display = caption ? "block" : "none";
            lb.classList.add("show");
            document.body.style.overflow = "hidden";
        }

        function close() {
            lb.classList.remove("show");
            document.body.style.overflow = "";
        }

        function next() { show(currentIndex + 1); }
        function prev() { show(currentIndex - 1); }

        // Eventos (delegación: funciona para imágenes dinámicas)
        document.addEventListener("click", function (e) {
            const img = e.target.closest(".img-lightbox");
            if (img) {
                e.preventDefault();
                const all = getAllImages();
                const idx = all.indexOf(img);
                show(idx >= 0 ? idx : 0);
            }
        });

        lb.querySelector(".lightbox-close").addEventListener("click", close);
        lb.querySelector(".lightbox-next").addEventListener("click", next);
        lb.querySelector(".lightbox-prev").addEventListener("click", prev);
        lb.addEventListener("click", function (e) {
            if (e.target === lb) close();
        });
        document.addEventListener("keydown", function (e) {
            if (!lb.classList.contains("show")) return;
            if (e.key === "Escape") close();
            if (e.key === "ArrowRight") next();
            if (e.key === "ArrowLeft") prev();
        });
    }

    /* ---------- Sticky header: ocultar topbar al hacer scroll ---------- */
    function initStickyHeader() {
        var headerTop = document.querySelector(".header-top");
        if (!headerTop) return;

        var scrollThreshold = 50;
        var navBar = headerTop.querySelector(".nav-bar");
        var topbar = headerTop.querySelector(".topbar");
        var navBarHeight = navBar ? navBar.offsetHeight : 74;

        function updateHeader() {
            var currentScrollY = window.scrollY || window.pageYOffset || 0;

            if (currentScrollY > scrollThreshold) {
                // Scroll hacia abajo: navbar fijo, topbar oculto
                if (!headerTop.classList.contains("scrolled")) {
                    headerTop.classList.add("scrolled");
                    document.body.style.paddingTop = navBarHeight + "px";
                }
            } else {
                // Scroll hacia arriba (cerca del top): navbar normal, topbar visible
                if (headerTop.classList.contains("scrolled")) {
                    headerTop.classList.remove("scrolled");
                    document.body.style.paddingTop = "0";
                }
            }
        }

        // Throttle scroll events con requestAnimationFrame
        var ticking = false;
        window.addEventListener("scroll", function () {
            if (!ticking) {
                window.requestAnimationFrame(function () {
                    updateHeader();
                    ticking = false;
                });
                ticking = true;
            }
        }, { passive: true });

        // Initial check
        updateHeader();
    }

    /* ---------- Bitácora de cambios del mapa ----------
       Botón «reloj» del stack de controles. Muestra los cambios DETECTADOS en
       las listas (bombas, líneas, curvas y reportes) con hora, equipo, estado
       anterior → nuevo, lista de origen y autor.

       DE DÓNDE SALE CADA DATO
         · hora    → la del momento en que la sincronización detectó el cambio.
         · autor   → el de la sesión solo para cambios hechos desde esta web.
                     Un cambio hecho por otra persona en la lista llega sin
                     autor y se rotula «Origen externo»: NO se le atribuye a
                     quien tiene la página abierta.
         · detalle → se construye con los valores anteriores y nuevos, nunca
                     con textos fijos.

       Es una bitácora de SESIÓN (memoria). No escribe en SharePoint ni es un
       registro de auditoría del sitio. */
    function renderBitacora(eventos) {
        const panel = document.getElementById("mapa-log-panel");
        if (!panel) return;
        const lista = Array.isArray(eventos) ? eventos : [];
        const usuario = (window.__usuarioActual && (window.__usuarioActual.Title || window.__usuarioActual.LoginName)) || "Origen externo";

        const fechaHora = iso => {
            if (!iso) return "";
            const d = new Date(iso);
            if (isNaN(d.getTime())) return "";
            const dos = n => String(n).padStart(2, "0");
            return `${dos(d.getDate())}/${dos(d.getMonth() + 1)} ${dos(d.getHours())}:${dos(d.getMinutes())}:${dos(d.getSeconds())}`;
        };
        const icono = k => k === "error" ? "fa-circle-exclamation"
            : k === "success" ? "fa-circle-check"
            : k === "warning" ? "fa-triangle-exclamation"
            : "fa-circle-info";
        const color = k => k === "error" ? "#BC3D17"
            : k === "success" ? "#30903A"
            : k === "warning" ? "#E8B900"
            : "#00649E";

        const filas = lista.length
            ? lista.map(e => {
                /* «Quién hizo qué»: el autor con su acción y, si hay valores,
                   el antes → después en una línea aparte. */
                const antes = String(e.valorAnterior || "").trim();
                const despues = String(e.valorNuevo || "").trim();
                const cambio = (antes || despues)
                    ? `<span class="log-cambio">
                           <span class="log-antes">${escaparAtributo(antes || "—")}</span>
                           <i class="fas fa-arrow-right" aria-hidden="true"></i>
                           <span class="log-despues">${escaparAtributo(despues || "—")}</span>
                       </span>`
                    : "";
                return `<li class="log-item">
                   <span class="log-icono" style="--log-color:${color(e.icono)}"><i class="fas ${icono(e.icono)}" aria-hidden="true"></i></span>
                   <div class="log-cuerpo">
                       <b class="log-titulo">${escaparAtributo(e.titulo)}</b>
                       ${cambio}
                       ${e.detalle && !cambio ? `<span class="log-detalle">${escaparAtributo(e.detalle)}</span>` : ""}
                       <span class="log-meta">
                           <span class="log-autor-real" title="Quién hizo el cambio"><i class="fas fa-user" aria-hidden="true"></i> ${escaparAtributo(e.autor || "Origen externo")}</span>
                           <span class="log-hora"><i class="fas fa-clock" aria-hidden="true"></i> ${escaparAtributo(fechaHora(e.hora))}</span>
                           ${e.lista ? `<span class="log-fuente">${escaparAtributo(e.lista)}</span>` : ""}
                       </span>
                   </div>
               </li>`;
            }).join("")
            : `<li class="log-vacia">
                   <i class="fas fa-hourglass-half" aria-hidden="true"></i>
                   <strong>Aún no hay cambios registrados.</strong><br>
                   La bitácora se llena sola cuando una fila de las listas vigiladas
                   cambia y la sincronización lo detecta (cada 30 s; los reportes
                   operativos cada 2 min).<br>
                   <span class="log-vacia-sub">Los eventos se guardan en la lista <code>BomBitacora</code>, así que se conservan al recargar.</span>
               </li>`;

        panel.innerHTML = `<div class="log-head">
                <span class="log-titulo-caja"><i class="fas fa-history" aria-hidden="true"></i> Bitácora de cambios</span>
                <button type="button" class="log-cerrar" id="mapa-log-close" aria-label="Cerrar bitácora"><i class="fas fa-times"></i></button>
            </div>
            <div class="log-filtros" role="group" aria-label="Filtrar por lista">
                <button type="button" class="log-chip is-active" data-log-filtro="">Todo (${lista.length})</button>
                ${["BomEstaciones", "BomLineas", "BomCurvasSecado", "registrosForm", "Sistema"].map(l => {
                    const n = lista.filter(e => e.lista === l).length;
                    if (!n) return "";
                    return `<button type="button" class="log-chip" data-log-filtro="${l}">${l} (${n})</button>`;
                }).join("")}
            </div>
            <ul class="log-eventos" data-log-lista>${filas}</ul>
            <p class="log-pie">
                <i class="fas fa-shield-alt" aria-hidden="true"></i>
                Auditoría guardada en <strong>BomBitacora</strong>: se conserva al recargar
                y la ve todo el equipo. Autor = <em>Editor</em> real del registro modificado.
            </p>`;

        const cerrar = () => {
            panel.hidden = true;
            const b = document.getElementById("mapa-log-toggle");
            if (b) b.setAttribute("aria-expanded", "false");
        };
        const btnCerrar = panel.querySelector("#mapa-log-close");
        if (btnCerrar) btnCerrar.addEventListener("click", cerrar);

        panel.querySelectorAll("[data-log-filtro]").forEach(chip => {
            chip.addEventListener("click", () => {
                panel.querySelectorAll("[data-log-filtro]").forEach(c => c.classList.remove("is-active"));
                chip.classList.add("is-active");
                const filtro = chip.getAttribute("data-log-filtro");
                panel.querySelectorAll(".log-item").forEach(li => {
                    const et = li.querySelector(".log-fuente");
                    const valor = et ? et.textContent.trim() : "";
                    li.hidden = !!filtro && valor !== filtro;
                });
            });
        });
    }

    /* Carga la auditoría persistida (lista BomBitacora) y la mezcla con la de
       la sesión. Así el panel muestra el historial completo —quién cambió qué
       y cuándo— aunque se haya recargado la página, y no solo lo de esta
       sesión. Si la lista no existe o no hay permiso, se queda con lo local. */
    function cargarBitacoraPersistida() {
        if (!window.SPApi || typeof SPApi.getBitacora !== "function") return;
        if (!SPApi.puedeConsultar || !SPApi.puedeConsultar()) return;

        SPApi.getBitacora(200).then(items => {
            const panel = document.getElementById("mapa-log-panel");
            if (!panel || panel.hidden) return;
            const persistidos = (items || []).map(it => ({
                hora: it.FechaSharePoint || it.Created || null,
                icono: /down/i.test(it.ValorNuevo || "") ? "error"
                    : /operativo|disponible/i.test(it.ValorNuevo || "") ? "success"
                    : "info",
                titulo: it.Title || "",
                detalle: it.Detalle || "",
                lista: it.Lista || "",
                equipo: it.Equipo || "",
                valorAnterior: it.ValorAnterior || "",
                valorNuevo: it.ValorNuevo || "",
                autor: it.AutorSharePoint || ""
            }));
            if (!persistidos.length) return;
            /* Se combinan sin duplicar: la clave es título + hora. */
            const vistos = {};
            const locales = (window.SyncBombeo && SyncBombeo.bitacora()) || [];
            const todos = [];
            locales.concat(persistidos).forEach(e => {
                const k = String(e.titulo) + "|" + String(e.hora || "").slice(0, 16);
                if (vistos[k]) return;
                vistos[k] = true;
                todos.push(e);
            });
            todos.sort((a, b) => String(b.hora || "").localeCompare(String(a.hora || "")));
            renderBitacora(todos);
            panel.hidden = false;
            /* La lista creció: se recoloca para no salirse de la vista. */
            if (typeof window.__reposicionarBitacora === "function") window.__reposicionarBitacora();
        }).catch(error => console.warn("[Bitácora] " + error.message));
    }

    function initBitacoraMapa() {
        const btn = document.getElementById("mapa-log-toggle");
        const panel = document.getElementById("mapa-log-panel");
        if (!btn || !panel) return;

        /* GUARDA DE DOBLE INICIALIZACIÓN. Si el mapa se vuelve a montar y esta
           función se llama otra vez, quedarían DOS listeners sobre el mismo
           botón: el primero abriría y el segundo cerraría en el mismo clic, y
           el panel parecería «no hacer nada». */
        if (btn.dataset.logIniciado === "1") return;
        btn.dataset.logIniciado = "1";

        /* El panel se ancla al BOTÓN, no a una coordenada fija: el mapa se
           mueve con el scroll de la página y con el panel de capas, así que
           una posición fija podía dejarlo fuera de la vista (era el motivo de
           «no me sale nada»). Se recalcula al abrir, al redimensionar y al
           hacer scroll. */
        const posicionar = () => {
            if (panel.hidden) return;
            const vista = { w: window.innerWidth, h: window.innerHeight };
            const margen = 8;
            const ancho = Math.min(430, vista.w - 2 * margen);

            /* PRIMERO el alto máximo: la lista crece al llegar la auditoría
               de SharePoint, y sin tope el panel se salía por abajo. */
            const topBotón = btn.getBoundingClientRect().top;
            panel.style.maxHeight = Math.max(200, vista.h - 2 * margen) + "px";

            /* Se abre a la IZQUIERDA del botón; si no cabe, contra el borde. */
            let left = btn.getBoundingClientRect().left - ancho - margen;
            if (left < margen) left = margen;
            if (left + ancho > vista.w - margen) left = vista.w - ancho - margen;

            /* Vertical: alineado con el botón, sin pasarse del borde. */
            const alto = Math.min(panel.offsetHeight || 320, vista.h - 2 * margen);
            let top = topBotón;
            const topeInferior = vista.h - alto - margen;
            if (top > topeInferior) top = topeInferior;
            if (top < margen) top = margen;

            panel.style.width = ancho + "px";
            panel.style.left = Math.round(left) + "px";
            panel.style.top = Math.round(top) + "px";
            panel.style.right = "auto";
            panel.style.bottom = "auto";
        };

        const abrir = () => {
            panel.hidden = false;
            btn.setAttribute("aria-expanded", "true");
            const eventos = window.SyncBombeo && typeof window.SyncBombeo.bitacora === "function"
                ? window.SyncBombeo.bitacora()
                : [];
            renderBitacora(eventos);
            panel.hidden = false;
            posicionar();
            /* Segundo ajuste tras el reflow del contenido. */
            requestAnimationFrame(posicionar);
            /* Auditoría persistida: se completa con lo que hay en SharePoint,
               que sobrevive a la recarga y es común a todo el equipo. */
            cargarBitacoraPersistida();
        };
        const cerrar = () => {
            panel.hidden = true;
            btn.setAttribute("aria-expanded", "false");
        };

        btn.addEventListener("click", ev => {
            ev.stopPropagation();
            ev.preventDefault();
            if (panel.hidden) abrir();
            else cerrar();
        });

        window.addEventListener("resize", posicionar);
        window.addEventListener("scroll", posicionar, { passive: true });
        /* Expuesto para que la carga de la auditoría pueda recolocar el panel
           cuando la lista crece. */
        window.__reposicionarBitacora = posicionar;

        /* El cierre por clic externo se registra en la fase de CAPTURA y se
           ignora si el clic nació en el botón o dentro del panel. Sin aislar
           esto, el mismo clic que abre puede cerrar (burbujeo hasta document),
           y el panel parecería no responder. */
        document.addEventListener("click", ev => {
            if (panel.hidden) return;
            if (panel.contains(ev.target) || btn.contains(ev.target)) return;
            cerrar();
        }, true);
        document.addEventListener("keydown", ev => {
            if (ev.key === "Escape" && !panel.hidden) cerrar();
        });
    }

    /* ---------- Aviso de entorno ----------
       Solo se muestra cuando la app corre dentro de SharePoint pero no
       puede consultar las listas (siteUrl vacía o error de permisos).
       En modo local nunca aparece: ahí los ejemplos son lo esperado. */
    function renderAvisoEntorno() {
        const env = window.APP_ENV;
        if (!env || !env.esSharePoint) return;
        if (window.SPApi && SPApi.puedeConsultar && SPApi.puedeConsultar()) return;

        const siteUrl = (CONFIG.sharePoint && CONFIG.sharePoint.siteUrl) || "";
        const mensaje = siteUrl
            ? 'La intranet está abierta en SharePoint, pero no se pudo consultar el sitio configurado. Revisa permisos o la URL en <code>js/config.js</code>.'
            : 'La intranet está abierta en SharePoint sin <code>siteUrl</code> configurada. Los datos mostrados son de ejemplo.';

        const aviso = document.createElement("div");
        aviso.className = "env-aviso";
        aviso.innerHTML = `<i class="fas fa-info-circle"></i><div><strong>Modo SharePoint</strong><br>${mensaje}</div>`;

        const header = document.querySelector(".header-top");
        if (header && header.parentNode) {
            header.parentNode.insertBefore(aviso, header.nextSibling);
        }
    }

    /* ---------- Usuario de la sesión en la barra superior ----------
       SharePoint entrega en currentuser.Title el nombre corporativo ya
       formateado, por ejemplo: "Zuleta, Dilson (Hambings S.A.S.)".
       Si no hay nombre disponible NO se fabrica uno a partir del login:
       se conserva el texto institucional por defecto. */
    function nombreCorporativoUsuario(usuario) {
        return String((usuario && usuario.Title) || "").trim();
    }

    function renderUsuarioHeader() {
        const destinos = document.querySelectorAll("[data-usuario-header]");
        if (!destinos.length) return;
        if (!window.SPApi || typeof SPApi.getCurrentUser !== "function") return;

        SPApi.getCurrentUser()
            .then(function (usuario) {
                /* Se guarda el usuario de la sesión para la bitácora: solo los
                   cambios hechos desde esta web se le atribuyen. */
                window.__usuarioActual = usuario || null;
                const nombre = nombreCorporativoUsuario(usuario);
                if (!nombre) return;
                destinos.forEach(function (el) {
                    let texto = el.querySelector("[data-usuario-nombre]");
                    if (!texto) {
                        texto = document.createElement("span");
                        texto.setAttribute("data-usuario-nombre", "");
                        el.appendChild(texto);
                    }
                    texto.textContent = nombre;
                    if (usuario && usuario.Email) el.setAttribute("title", usuario.Email);
                });
            })
            .catch(function () {
                // Sin sesión disponible: se mantiene el texto institucional por defecto.
            });
    }

    /* ---------- Init ---------- */
    document.addEventListener("DOMContentLoaded", function () {
        hideSpinner();
        renderAvisoEntorno();
        renderUsuarioHeader();

        /* Las pestañas se resuelven ANTES de crear el mapa. Con
           `Bombeo.aspx?tab=documentos` el panel del mapa queda oculto desde el
           primer pintado, así que no se muestra ni un instante. */
        const treeEl = document.getElementById("bombeo-tree");
        const sistemaId = treeEl ? (treeEl.getAttribute("data-sistema") || "bombeo") : "bombeo";
        initSistemaTabs(sistemaId);

        /* ESQUELETOS PRIMERO. Los contenedores de indicadores se pintan con
           cajas grises antes de escribir su contenido real, de modo que el
           hueco queda reservado desde el primer frame y no hay salto cuando
           llega el dato. El contenido real entra en el MISMO frame de pintado
           (`requestAnimationFrame`), así que el ojo ve una sola transición. */
        const tieneIndicadores = !!document.getElementById("indicadores-container")
            || !!document.getElementById("hero-indicadores-container");
        if (tieneIndicadores) pintarEsqueletosIndicadores();

        const pintaContenido = function () {
            renderIndicadores("indicadores-container");
            renderHeroIndicadores("hero-indicadores-container");
            renderEquipo("equipo-container");
            renderNoticias("noticias-container");
            renderQuickAccess("quick-access-container");
            renderDocCategorias("doc-categorias-container");
            renderSistemas("sistemas-container");
        };
        if (tieneIndicadores && typeof window.requestAnimationFrame === "function") {
            window.requestAnimationFrame(pintaContenido);
        } else {
            pintaContenido();
        }

        /* ÁRBOL DOCUMENTAL — lo pinta js/doc-explorer.js.
           Aquí ya NO se arranca: el módulo compartido es el único motor
           documental (lo usan Bombeo, Redes y Subestaciones, Equipos y
           Suministro). Mantener dos motores producía dos árboles y dos
           peticiones a /Folders sobre el mismo contenedor.

           app.js conserva `renderSistemaTree` y compañía solo como
           compatibilidad: ninguna página los invoca ya. */

        // Bitácora de cambios del mapa (botón «reloj» del stack de controles)
        /* VA DESPUÉS de `renderEstacionesMapa`: el botón #mapa-log-toggle se
           crea junto con el HTML del mapa, así que inicializarlo antes deja el
           panel sin listener y el botón «no hace nada». */

        // Mapa de estaciones (solo Sistema de Bombeo)
        renderEstacionesMapa("estaciones-mapa");

        /* La bitácora se engancha cuando el HTML del mapa ya existe: su botón
           se crea dentro de `renderEstacionesMapa`. */
        initBitacoraMapa();

        if (typeof WOW !== "undefined") new WOW().init();
        initCarousel();
        initStickyHeader();
        initLightbox();
    });

    /* ---------- Exponer ---------- */
    window.App = {
        renderIndicadores,
        renderHeroIndicadores,
        /* Punto único de aplicación de la sincronización en vivo (js/sync.js):
           refresca datos y repinta sin recargar ni mover la cámara. */
        aplicarSincronizacion,
        sincronizarAhora: () => (window.SyncBombeo ? window.SyncBombeo.ahora() : null),
        renderEquipo,
        renderNoticias,
        renderQuickAccess,
        renderDocCategorias,
        renderSistemas,
        renderSistemaTree,
        selectFolder,
        irARuta,
        /* Exploración documental dinámica: se exponen para poder verificar el
           mapeo de iconos y la clasificación de carpetas sin abrir la vista. */
        iconoDeCarpeta,
        iconoDeArchivo,
        esCarpetaVisible,
        cargarEstructuraReal,
        /* URL de descarga real (download.aspx): la usan la tabla de documentos
           y cualquier vista que necesite guardar una copia. */
        urlDescarga,
        renderEstacionesMapa,
        showEstacion,
        /* Panel del tajo y curva de secado: se exponen para poder abrirlos
           sin clic en el mapa (depuracion y pruebas de aceptacion) y para
           que la vista previa local pinte el panel con datos de ejemplo. */
        showTajoPanel,
        showNivelTajo,
        /* Ficha del booster de demostración: se expone para poder abrirla
           sin clic en el mapa (pruebas de aceptación y capturas). */
        showBoosterDemo,
        /* Panel de una línea de bombeo: se expone por el mismo motivo. */
        showLinea,
        /* Bitácora de cambios (botón «reloj» del mapa) */
        renderBitacora,
        /* Nomenclatura dinámica de tramos: se expone para poder verificar los
           tres casos (equipo asignado, equipo reemplazado, posición sin
           equipo) sin depender de la interfaz. */
        etiquetaDeLinea,
        nombreBaseDeLinea,
        textoPosicionDeTramo,
        textoPosicionConEstaciones,
        posicionesDeTramo,
        equipoVigenteDePosicion,
        chartCurvaSecado,
        pintarCurvaSecado,
        tablaCurvaSecado,
        closeDetalle: closeDetalleSheet,
        /* Vista de Torres de llenado: se expone para poder abrirla sin clic
           (pruebas de aceptación y capturas) y para repintarla cuando exista
           su fuente de datos. */
        renderTorresLlenado,
        renderTorresKpis,
        initSistemaTabs,
        renderUsuarioHeader,
        toast,
        /* Puente para el reporte operativo (js/reporte.js): evita duplicar
           normalizacion de estados y clasificacion de areas. */
        puenteReporte: () => ({
            stations: (operationalMapState && operationalMapState.stations) || [],
            normalizarEstado,
            contarEstados: estado => normalizarEstado(estado),
            /* Resolución por posición: la identidad de una línea completa no
               depende de qué bomba esté instalada hoy. */
            equipoVigenteDePosicion
        }),
        escaparAtributo,
        escaparHtml: escaparAtributo
    };
})();
