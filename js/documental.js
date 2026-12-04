/* ============================================================
   DOCUMENTAL — Buscador y directorio global (SOLO LECTURA)
   ============================================================
   Alimenta `pages/Documental.aspx`. Es la capa transversal: busca en TODA la
   biblioteca `DocActivosElectricos` (los cuatro sistemas a la vez) y presenta
   los resultados con el sistema al que pertenece cada documento.

   REGLA DE ORO DE ESTA VISTA
     Aquí NO se sube, renombra, mueve ni elimina nada. Las acciones de
     escritura viven en la vista de cada sistema (js/doc-explorer.js), que
     además comprueba los permisos reales de SharePoint. Esta página solo
     busca, abre y descarga.

   MOTOR
     `SPApi.buscarDocumentosBiblioteca()` ejecuta CAML con
     `<View Scope="RecursiveAll">` sobre la biblioteca. Se eligió CAML y no la
     API de búsqueda porque el índice tarda minutos en reflejar un archivo
     recién subido: en una intranet operativa eso se lee como «no aparece».
   ============================================================ */
(function () {
    "use strict";

    const estado = {
        termino: "",
        categoria: "",        // atajo de las 7 tarjetas, p. ej. "Planos"
        resultados: [],
        buscando: false,
        seq: 0,
        /* Autocompletado */
        sugerencias: [],
        indice: -1,
        temporizador: 0,
        seqSugerencias: 0
    };

    /* Mínimo de caracteres para pedir sugerencias. Con menos, cada pulsación
       lanzaría una consulta a SharePoint y el ruido de resultados es mayor que
       la ayuda. */
    const MIN_SUGERENCIAS = 3;
    const MAX_SUGERENCIAS = 8;

    /* Raíces documentales por sistema, tal como están declaradas en CONFIG.
       Se usa la RUTA REAL de cada archivo para deducir a qué sistema
       pertenece, en vez de una lista de nombres fijos: si mañana se añade un
       sistema a CONFIG, sus documentos se etiquetan solos. */
    function sistemasConRaiz() {
        const activos = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.activos) || {};
        const sistemas = activos.sistemas || {};
        const catalogo = (window.CONFIG && CONFIG.sistemas) || [];
        return Object.keys(sistemas).map(id => {
            const def = sistemas[id] || {};
            const meta = catalogo.find(s => s.id === id) || {};
            return {
                id: id,
                nombre: meta.nombre || def.raiz || id,
                icono: meta.icono || "fa-folder-open",
                page: meta.pageDocumental || meta.page || "",
                raiz: String(def.documentos || "").replace(/^\/+|\/+$/g, "")
            };
        }).filter(s => s.raiz);
    }

    /* Deduce el sistema por la CARPETA del archivo.
       La carpeta llega como ruta de SERVIDOR
       ("/sites/<sitio>/DocActivosElectricos/Redes y Subestaciones/DocRedesSubestaciones/…"),
       mientras que `raiz` en CONFIG es relativa a la biblioteca
       ("Redes y Subestaciones/DocRedesSubestaciones"). Comparar la una contra
       la otra nunca coincidía y todos los resultados salían como «sistema no
       identificado». Se compara contra la ruta que contiene la RAÍZ. */
    function sistemaDeRuta(carpeta) {
        const ruta = String(carpeta || "").replace(/^\/+|\/+$/g, "");
        const lista = sistemasConRaiz();
        let hallado = null;
        let largo = -1;
        lista.forEach(s => {
            const marca = "/" + s.raiz;
            const pos = ruta.indexOf(marca);
            if (pos === -1) return;
            /* La raíz debe terminar en un límite de carpeta: «/Redes» no debe
               casar con «/Redes y Subestaciones». */
            const fin = pos + marca.length;
            if (fin < ruta.length && ruta.charAt(fin) !== "/") return;
            if (s.raiz.length > largo) { hallado = s; largo = s.raiz.length; }
        });
        return hallado;
    }

    function esc(texto) {
        return String(texto == null ? "" : texto)
            .replace(/&/g, "&amp;").replace(/"/g, "&quot;")
            .replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/'/g, "&#39;");
    }

    function normalizar(texto) {
        return String(texto == null ? "" : texto)
            .toLowerCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
            .replace(/[\s_-]+/g, " ")
            .trim();
    }

    function iconoDeArchivo(nombre) {
        return (window.DocExplorer && typeof DocExplorer.iconoDeArchivo === "function")
            ? DocExplorer.iconoDeArchivo(nombre)
            : "fa-file-alt";
    }

    function urlDescarga(url) {
        return (window.DocExplorer && typeof DocExplorer.urlDescarga === "function")
            ? DocExplorer.urlDescarga(url)
            : url;
    }

    function formatoTamano(bytes) {
        const n = Number(bytes);
        if (!Number.isFinite(n) || n <= 0) return "—";
        if (n < 1024) return n + " B";
        if (n < 1048576) return (n / 1024).toFixed(1) + " KB";
        return (n / 1048576).toFixed(1) + " MB";
    }

    function formatoFecha(valor) {
        if (!valor) return "—";
        const d = new Date(valor);
        return Number.isNaN(d.getTime()) ? "—" : d.toLocaleDateString("es-CO");
    }

    /* ---------- Filtro de pertenencia ----------
       Solo se muestra lo que vive DENTRO de alguno de los sistemas declarados
       en CONFIG. La biblioteca `DocActivosElectricos` puede contener carpetas
       sueltas (fotos, borradores, pruebas) que no son documentación de ningún
       sistema: esas no deben aparecer en el buscador global. */
    function soloDeSistemas(filas) {
        return (filas || []).filter(f => !!sistemaDeRuta(f.carpeta));
    }

    /* ---------- Render ---------- */

    function aviso(icono, titulo, texto) {
        return `<div class="dx-estado"><i class="fas ${icono}"></i>
                    <h5>${esc(titulo)}</h5><p>${esc(texto)}</p></div>`;
    }

    function urlSistema(sis, carpeta) {
        if (!sis || !sis.page) return "";
        /* El destino SIEMPRE es la página del sistema, nunca la carpeta de la
           biblioteca. `sis.page` viene de CONFIG como "pages/Equipos-Electricos.aspx",
           ruta relativa a la RAÍZ de la app; esta vista vive en `pages/`, así
           que usarla tal cual producía ".../pages/pages/Equipos-Electricos.aspx".
           `APP_ENV.pageUrl` es el único punto que resuelve esa diferencia. */
        const base = (window.APP_ENV && typeof APP_ENV.pageUrl === "function")
            ? APP_ENV.pageUrl(sis.page)
            : String(sis.page).replace(/^pages\//i, "");
        /* Se ancla la carpeta para que la vista del sistema pueda abrirla. */
        const sub = rutaRelativaSistema(sis, carpeta);
        if (!sub) return base;
        const sep = base.indexOf("?") === -1 ? "?" : "&";
        return base + sep + "dx-carpeta=" + encodeURIComponent(sub);
    }

    /* Convierte la ruta de SERVIDOR del archivo en la ruta RELATIVA al sistema,
       que es la que entiende el explorador ("Actividades no rutinarias/Toma de
       muestras aceites"). Devuelve "" si el archivo está en la raíz. */
    function rutaRelativaSistema(sis, carpeta) {
        if (!sis || !carpeta) return "";
        const ruta = String(carpeta).replace(/\\/g, "/").replace(/\/+$/, "");
        const marca = "/" + sis.raiz;
        const pos = ruta.indexOf(marca);
        if (pos === -1) return "";
        let resto = ruta.slice(pos + marca.length).replace(/^\/+/, "");
        /* Algunos sistemas guardan un nivel propio bajo la raíz
           ("Redes y Subestaciones/DocRedesSubestaciones"): ese salto no forma
           parte de la navegación del explorador. */
        const partes = sis.raiz.split("/").filter(Boolean);
        const primero = resto.split("/")[0] || "";
        if (partes.length > 1 && normalizar(primero) === normalizar(partes[1])) {
            resto = resto.split("/").slice(1).join("/");
        }
        return resto;
    }

    /* Ruta que se muestra en la tabla: la del SISTEMA, no la de la galería.
       Ver "…/DocActivosElectricos/Sistema de Bombeo/DocSistemaBombeo/Planos"
       obliga al lector a filtrar mentalmente el prefijo del sitio, que además
       cambia entre tenants. Se muestra "Planos" y, si está en la raíz, el
       nombre del sistema. */
    function carpetaVisible(sis, carpeta) {
        const rel = rutaRelativaSistema(sis, carpeta);
        return rel || (sis ? sis.nombre + " · raíz" : "Raíz de la biblioteca");
    }

    function filaResultado(r, sis) {
        /* Solo se listan documentos que pertenecen a un sistema, así que `sis`
           siempre existe; el respaldo evita romper el render si CONFIG cambia
           mientras la página está abierta. */
        const badge = `<span class="dx-badge-sistema"><i class="fas ${sis.icono}"></i> ${esc(sis.nombre)}</span>`;
        const descripcion = r.descripcion || r.titulo || "";
        const enlaceSistema = `<a href="${esc(urlSistema(sis, r.carpeta))}" class="dx-btn dx-btn-mini-sec"
                  title="Ir a la vista documental de ${esc(sis.nombre)}">
                   <i class="fas fa-arrow-right"></i> Ir al sistema
               </a>`;
        return `<tr>
            <td>
                <i class="fas ${iconoDeArchivo(r.nombre)} dx-icono"></i>
                <span class="dx-nombre-doc">${esc(r.nombre)}</span>
                ${descripcion ? `<p class="dx-desc-doc">${esc(descripcion)}</p>` : ""}
            </td>
            <td>${badge}</td>
            <td class="dx-ruta">${esc(carpetaVisible(sis, r.carpeta))}</td>
            <td>${formatoFecha(r.modificado)}</td>
            <td>${formatoTamano(r.tamano)}</td>
            <td class="dx-acciones">
                <a href="${esc(r.url)}" target="_blank" rel="noopener" class="dx-btn dx-btn-mini"
                   title="Abrir en una pestaña nueva">
                    <i class="fas fa-external-link-alt me-1"></i>Abrir
                </a>
                <a href="${esc(urlDescarga(r.url))}" class="dx-btn dx-btn-mini-sec" rel="noopener"
                   title="Descargar una copia">
                    <i class="fas fa-download"></i>
                </a>
                ${enlaceSistema}
            </td>
        </tr>`;
    }

    function pintarResultados() {
        const cont = document.getElementById("doc-search-results");
        if (!cont) return;

        if (estado.buscando) {
            cont.innerHTML = `<div class="dx-estado"><i class="fas fa-circle-notch fa-spin"></i>
                <h5>Buscando…</h5><p>Consultando la biblioteca completa.</p></div>`;
            return;
        }
        if (!estado.termino && !estado.categoria) {
            cont.innerHTML = "";
            return;
        }
        if (!estado.resultados.length) {
            const que = estado.categoria && !estado.termino
                ? "la categoría «" + estado.categoria + "»"
                : "«" + estado.termino + "»";
            cont.innerHTML = aviso("fa-search", "Sin resultados",
                "Ningún documento coincide con " + que + ".");
            return;
        }

        const etiqueta = estado.categoria && !estado.termino
            ? `documento(s) de la categoría <strong>${esc(estado.categoria)}</strong>`
            : `<strong>${estado.resultados.length}</strong> documento(s) con «${esc(estado.termino)}»`;

        cont.innerHTML = `
            <div class="dx-resultados-cab">
                ${etiqueta} en toda la biblioteca
                <button type="button" class="dx-btn dx-btn-mini" id="doc-search-limpiar">
                    <i class="fas fa-times"></i> Limpiar filtro
                </button>
            </div>
            <table class="dx-tabla">
                <thead>
                    <tr>
                        <th>Documento</th><th>Sistema</th><th>Carpeta</th>
                        <th>Modificado</th><th>Tamaño</th><th></th>
                    </tr>
                </thead>
                <tbody>
                    ${estado.resultados.map(r => filaResultado(r, sistemaDeRuta(r.carpeta))).join("")}
                </tbody>
            </table>`;

        const limpiar = document.getElementById("doc-search-limpiar");
        if (limpiar) limpiar.addEventListener("click", limpiarTodo);
    }

    /* ---------- Autocompletado ----------
       A partir de 3 caracteres se piden coincidencias a SharePoint y se
       muestran bajo el campo. Cada consulta lleva número de secuencia para que
       una respuesta lenta de una pulsación anterior no pise a la más reciente.
       Al elegir una sugerencia se ejecuta la búsqueda completa. */

    function listaSugerencias() {
        return document.getElementById("doc-sugerencias");
    }

    function cerrarSugerencias() {
        estado.sugerencias = [];
        estado.indice = -1;
        const caja = listaSugerencias();
        if (caja) {
            caja.innerHTML = "";
            caja.hidden = true;
        }
    }

    function pintarSugerencias() {
        const caja = listaSugerencias();
        if (!caja) return;

        if (!estado.sugerencias.length) {
            cerrarSugerencias();
            return;
        }

        caja.innerHTML = estado.sugerencias.map((s, i) => {
            const sis = sistemaDeRuta(s.carpeta);
            const badge = sis
                ? `<span class="dx-sug-sistema"><i class="fas ${sis.icono}"></i> ${esc(sis.nombre)}</span>`
                : "";
            return `<button type="button" class="dx-sug" role="option"
                            data-dx-sug="${i}" aria-selected="${i === estado.indice ? "true" : "false"}">
                        <i class="fas ${iconoDeArchivo(s.nombre)} dx-sug-icono"></i>
                        <span class="dx-sug-texto">
                            <span class="dx-sug-nombre">${esc(s.nombre)}</span>
                            <span class="dx-sug-carpeta">${esc(carpetaCorta(s.carpeta))}</span>
                        </span>
                        ${badge}
                    </button>`;
        }).join("");
        caja.hidden = false;

        caja.querySelectorAll("[data-dx-sug]").forEach(btn => {
            /* `mousedown` en lugar de `click`: el blur del campo dispara antes
               que el click y cerraba la lista justo antes de seleccionar. */
            btn.addEventListener("mousedown", ev => {
                ev.preventDefault();
                elegirSugerencia(Number(btn.getAttribute("data-dx-sug")));
            });
        });
    }

    /* Última carpeta útil de la ruta, para que la sugerencia muestre contexto
       ("… /Toma de muestras aceites") sin repetir el prefijo del sitio. */
    function carpetaCorta(carpeta) {
        const partes = String(carpeta || "").split("/").filter(Boolean);
        return partes.length ? partes[partes.length - 1] : "Raíz";
    }

    function elegirSugerencia(i) {
        const s = estado.sugerencias[i];
        if (!s) return;
        const campo = document.getElementById("doc-search");
        const limpiar = document.getElementById("doc-search-clear");
        if (campo) campo.value = s.nombre;
        if (limpiar) limpiar.style.display = "inline-flex";
        estado.termino = s.nombre;
        cerrarSugerencias();
        ejecutar();
    }

    function pedirSugerencias(texto) {
        if (!window.SPApi || !SPApi.puedeConsultar || !SPApi.puedeConsultar()) return;
        if (String(texto).length < MIN_SUGERENCIAS) {
            cerrarSugerencias();
            return;
        }

        estado.seqSugerencias++;
        const miSeq = estado.seqSugerencias;

        SPApi.buscarDocumentosBiblioteca(texto, { limite: 60 })
            .then(filas => {
                if (miSeq !== estado.seqSugerencias) return;
                const campo = document.getElementById("doc-search");
                /* Si el usuario siguió escribiendo, la respuesta ya no aplica. */
                if (!campo || campo.value.trim() !== texto) return;

                const objetivo = normalizar(texto);
                const vistos = {};
                estado.sugerencias = soloDeSistemas(filas)
                    .filter(f => !f.esCarpeta)
                    .filter(f => normalizar(f.nombre).indexOf(objetivo) !== -1
                        || normalizar(f.carpeta).indexOf(objetivo) !== -1)
                    .filter(f => {
                        const k = normalizar(f.nombre) + "|" + normalizar(f.carpeta);
                        if (vistos[k]) return false;
                        vistos[k] = 1;
                        return true;
                    })
                    .slice(0, MAX_SUGERENCIAS);
                estado.indice = -1;
                pintarSugerencias();
            })
            .catch(() => cerrarSugerencias());
    }

    /* ---------- Búsqueda ---------- */

    function ejecutar() {
        const cont = document.getElementById("doc-search-results");
        if (!cont) return;

        if (!window.SPApi || !SPApi.puedeConsultar || !SPApi.puedeConsultar()) {
            cont.innerHTML = aviso("fa-plug", "SharePoint no disponible",
                "Abre la intranet desde el sitio corporativo para buscar en la documentación.");
            return;
        }

        const termino = estado.categoria && !estado.termino
            ? estado.categoria
            : estado.termino;

        if (!String(termino).trim()) {
            cont.innerHTML = aviso("fa-search", "Escribe un término",
                "Busca por nombre de archivo, descripción o carpeta.");
            return;
        }

        estado.buscando = true;
        estado.seq++;
        const miSeq = estado.seq;
        pintarResultados();

        SPApi.buscarDocumentosBiblioteca(termino, { limite: 400 })
            .then(filas => {
                if (miSeq !== estado.seq) return;

                /* Filtro en CLIENTE sobre las columnas de texto libre: CAML ya
                   acotó por nombre y carpeta, pero `Title` y
                   `_ExtendedDescription` son columnas Note y su `Contains` no
                   es fiable en todos los modos de la biblioteca. Se comparan
                   sin tildes ni mayúsculas. */
                const objetivo = normalizar(termino);
                const filtradas = soloDeSistemas(filas).filter(f => {
                    if (f.esCarpeta) return false;      // solo documentos
                    const enNombre = normalizar(f.nombre).indexOf(objetivo) !== -1;
                    const enCarpeta = normalizar(f.carpeta).indexOf(objetivo) !== -1;
                    const enTitulo = normalizar(f.titulo).indexOf(objetivo) !== -1;
                    const enDesc = normalizar(f.descripcion).indexOf(objetivo) !== -1;
                    return enNombre || enCarpeta || enTitulo || enDesc;
                });

                estado.resultados = filtradas.map(f => ({
                    nombre: f.nombre,
                    carpeta: f.carpeta,
                    titulo: f.titulo,
                    descripcion: f.descripcion,
                    modificado: f.modificado,
                    tamano: f.tamano,
                    /* ServerRelativeUrl no viene en el CAML: se reconstruye con
                       la carpeta y el nombre, que sí llegan. */
                    url: String(f.carpeta || "").replace(/\/+$/, "") + "/" + f.nombre
                }));

                estado.buscando = false;
                pintarResultados();
            })
            .catch(err => {
                if (miSeq !== estado.seq) return;
                estado.buscando = false;
                estado.resultados = [];
                const msg = String((err && err.message) || "");
                const sinPermiso = msg.indexOf("403") !== -1;
                cont.innerHTML = aviso(
                    sinPermiso ? "fa-lock" : "fa-plug",
                    sinPermiso ? "Sin permisos" : "No se pudo completar la búsqueda",
                    msg || "Revisa la conexión e inténtalo de nuevo."
                );
            });
    }

    function limpiarTodo() {
        estado.termino = "";
        estado.categoria = "";
        estado.resultados = [];
        estado.buscando = false;
        estado.seq++;
        window.clearTimeout(estado.temporizador);
        cerrarSugerencias();

        const campo = document.getElementById("doc-search");
        if (campo) campo.value = "";
        const limpiar = document.getElementById("doc-search-clear");
        if (limpiar) limpiar.style.display = "none";
        marcarCategoriaActiva("");
        pintarResultados();
    }

    /* ---------- Atajos transversales: RETIRADOS de esta vista ----------
       La sección «Explora el repositorio documental» se eliminó a petición del
       usuario: la cuadrícula de 7 categorías no aportaba navegación real (las
       carpetas de cada sistema no se llaman igual) y alargaba la página antes
       de llegar a «Documentación por sistema».

       Si en el futuro se quiere recuperar el filtro por categoría, el motor ya
       está en `estado.categoria` y en `ejecutar()`: basta con volver a pintar
       las tarjetas sobre un contenedor y llamar a `marcarCategoriaActiva()`.
       Se conserva `marcarCategoriaActiva` por el enlace `?cat=` de la URL. */

    function marcarCategoriaActiva(cat) {
        const cont = document.getElementById("doc-categorias-container");
        if (!cont) return;
        cont.querySelectorAll("[data-cat]").forEach(btn => {
            const activa = btn.getAttribute("data-cat") === cat;
            btn.classList.toggle("activa", activa);
            btn.setAttribute("aria-pressed", activa ? "true" : "false");
        });
    }

    /* ---------- Arranque ---------- */
    function init() {
        const form = document.getElementById("doc-search-form");
        const campo = document.getElementById("doc-search");
        const limpiar = document.getElementById("doc-search-clear");

        if (form) {
            form.addEventListener("submit", ev => {
                ev.preventDefault();
                window.clearTimeout(estado.temporizador);
                cerrarSugerencias();
                estado.termino = campo ? campo.value.trim() : "";
                estado.categoria = "";
                marcarCategoriaActiva("");
                ejecutar();
            });
        }

        if (campo) {
            campo.addEventListener("input", () => {
                if (limpiar) limpiar.style.display = campo.value ? "inline-flex" : "none";

                /* Sugerencias con retardo: escribir rápido no debe disparar una
                   consulta REST por pulsación. 260 ms es suficiente para que la
                   escritura se sienta inmediata sin saturar SharePoint. */
                window.clearTimeout(estado.temporizador);
                const texto = campo.value.trim();
                if (texto.length < MIN_SUGERENCIAS) {
                    cerrarSugerencias();
                    return;
                }
                estado.temporizador = window.setTimeout(() => pedirSugerencias(texto), 260);
            });

            /* Navegación por teclado dentro de la lista de sugerencias. */
            campo.addEventListener("keydown", ev => {
                if (ev.key === "Escape") {
                    cerrarSugerencias();
                    return;
                }
                if (!estado.sugerencias.length) return;

                if (ev.key === "ArrowDown" || ev.key === "ArrowUp") {
                    ev.preventDefault();
                    const paso = ev.key === "ArrowDown" ? 1 : -1;
                    const total = estado.sugerencias.length;
                    estado.indice = (estado.indice + paso + total) % total;
                    pintarSugerencias();
                    const activo = listaSugerencias() && listaSugerencias().querySelector('[aria-selected="true"]');
                    if (activo && activo.scrollIntoView) activo.scrollIntoView({ block: "nearest" });
                    return;
                }
                if (ev.key === "Enter" && estado.indice > -1) {
                    ev.preventDefault();
                    elegirSugerencia(estado.indice);
                }
            });

            /* Al salir del campo se cierra la lista, salvo que el foco se haya
               ido a la propia lista (se evita con `mousedown`+preventDefault). */
            campo.addEventListener("blur", () => window.setTimeout(cerrarSugerencias, 120));
            /* Enter dentro de un `type=search` dispara submit; se cubre con el
               listener del form. Aquí solo se atiende el borrado nativo (×). */
            campo.addEventListener("search", () => {
                if (!campo.value) limpiarTodo();
            });
        }

        if (limpiar) limpiar.addEventListener("click", limpiarTodo);

        /* Enlace directo: Documental.aspx?q=planos o ?cat=Planos */
        const params = new URLSearchParams(window.location.search);
        const q = params.get("q");
        const cat = params.get("cat");
        if (q) {
            estado.termino = q;
            if (campo) campo.value = q;
            if (limpiar) limpiar.style.display = "inline-flex";
            ejecutar();
        } else if (cat) {
            estado.categoria = cat;
            marcarCategoriaActiva(cat);
            ejecutar();
        }
    }

    window.Documental = { init, ejecutar, limpiarTodo, estado, sistemaDeRuta };
})();
