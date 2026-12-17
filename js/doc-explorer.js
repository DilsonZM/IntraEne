/* ============================================================
   DOC EXPLORER — Explorador documental compartido por los sistemas
   ============================================================
   Un solo motor para las vistas de Bombeo, Redes y Subestaciones y las que
   vengan. Sustituye la lógica duplicada que vivía en `app.js`: allí el árbol,
   la navegación, las tarjetas y la tabla estaban mezclados con el mapa, la
   curva de secado y la captura de horómetros.

   QUÉ HACE
     · Lee la raíz documental del sistema desde SharePoint (/Folders y /Files).
     · Pinta el árbol lateral y la cuadrícula de tarjetas con las carpetas
       REALES: una carpeta nueva aparece sin tocar código.
     · Navega por subcarpetas con migas de pan y botón «Carpeta superior».
     · Busca en la carpeta actual (instantáneo) y de forma recursiva.
     · Si el usuario tiene permiso de escritura: subir, crear carpeta,
       renombrar, mover y eliminar (a la papelera).

   QUÉ NO HACE
     · No construye URLs `_api/`: todo pasa por `window.SPApi`.
     · No decide permisos: SharePoint es la autoridad. Aquí solo se ocultan
       botones cuando `SPApi.getPermisosBiblioteca()` dice que no hay escritura.

   USO DESDE UNA PÁGINA
     <aside id="doc-tree" data-doc-sistema="redes-subestaciones"></aside>
     <main id="doc-content"></main>
     ...
     DocExplorer.init({ sistema: "redes-subestaciones" });

   Los `id` por defecto son `doc-tree` / `doc-content`; si la página conserva
   los antiguos (`bombeo-tree` / `bombeo-content`) se aceptan igual, para no
   romper el marcado existente.
   ============================================================ */
(function () {
    "use strict";

    /* ---------- Estado ---------- */
    const estado = {
        sistemaId: "",
        ruta: [],              // [{ nombre, subruta }]
        seq: 0,                // invalida respuestas tardías
        estructura: [],        // categorías de la raíz: [{ id, nombre, icono, carpeta }]
        cacheCarpetas: {},     // "sistema|ruta" -> [{ nombre, subruta }]
        cacheArchivos: {},     // "sistema|ruta" -> [archivo]
        permisos: { puedeEditar: false, puedeEliminar: false, disponible: false, puedeCompartir: false },
        /* ¿El usuario puede compartir el elemento? Se consulta el permiso
           `ManagePermissions` del propio elemento (quien puede reasignar
           permisos puede generar un vínculo). No se concede ningún privilegio
           desde JavaScript: si no se puede comprobar, la opción se oculta. */
        compartir: false,
        /* Iconos personalizados de carpeta, por ruta relativa. Los llena
           `cargarIconos()` desde SharePoint; mientras no lleguen se deduce el
           icono del nombre. */
        iconos: {},
        iconosDisponibles: null,   // null = no se ha comprobado la columna
        busqueda: "",          // filtro instantáneo de la carpeta actual
        busquedaGlobal: "",    // término de la búsqueda recursiva
        resultados: null,      // null = no hay búsqueda recursiva activa
        buscando: false,
        montado: false
    };

    const ID_ARBOL_DEFECTO = "doc-tree";
    const ID_CONTENIDO_DEFECTO = "doc-content";
    const IDS_LEGADOS = { arbol: ["doc-tree", "bombeo-tree"], contenido: ["doc-content", "bombeo-content"] };

    function $(id) { return document.getElementById(id); }

    function primerElemento(ids) {
        for (let i = 0; i < ids.length; i++) {
            const el = $(ids[i]);
            if (el) return el;
        }
        return null;
    }

    const contenedorArbol = () => primerElemento(IDS_LEGADOS.arbol);
    const contenedorContenido = () => primerElemento(IDS_LEGADOS.contenido);

    /* ---------- Utilidades ---------- */

    /* Escapa para ATRIBUTO y para TEXTO. Se usa en los dos casos porque un
       nombre de carpeta leído de SharePoint puede traer comillas, `&` o `<`. */
    function esc(texto) {
        return String(texto == null ? "" : texto)
            .replace(/&/g, "&amp;").replace(/"/g, "&quot;")
            .replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/'/g, "&#39;");
    }

    /* Normaliza para COMPARAR: minúsculas, sin tildes, espacios unificados. */
    function normalizar(texto) {
        return String(texto == null ? "" : texto)
            .toLowerCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
            .replace(/[\s_-]+/g, " ")
            .trim();
    }

    function palabras(texto) {
        return normalizar(texto).split(" ").filter(Boolean);
    }

    function clave(sistemaId, ruta) {
        return String(sistemaId || "") + "|" + String(ruta == null ? "" : ruta);
    }

    function segmentos(ruta) {
        return String(ruta || "").split("/").filter(Boolean);
    }

    function sistemaActual() {
        const lista = (window.CONFIG && CONFIG.sistemas) || [];
        const sis = lista.find(s => s.id === estado.sistemaId);
        if (!sis) return { nombre: "Documentación", icono: "fa-folder-open", id: estado.sistemaId };
        /* `nombreLargo` es el rótulo extendido del sistema (p. ej. «Servipit —
           Servicios al PIT»): se usa en el encabezado del panel y en el árbol.
           `nombre` sigue siendo el corto, para las tarjetas del hub. */
        return Object.assign({}, sis, { nombre: sis.nombreLargo || sis.nombre });
    }

    /* Carpetas internas de SharePoint que nunca son categoría: `Forms`, vistas
       y todo lo que empieza por `_` (`_catalogs`, `_t`). */
    const EXCLUIR_DEFECTO = ["forms", "forms(2)", "sitepages", "siteassets", "style library", "shared documents"];

    function esCarpetaVisible(nombre) {
        const crudo = String(nombre == null ? "" : nombre).trim();
        if (!crudo) return false;
        if (crudo.charAt(0) === "_") return false;
        const cfg = (window.CONFIG && CONFIG.documental && CONFIG.documental.excluir) || EXCLUIR_DEFECTO;
        return cfg.indexOf(normalizar(crudo)) === -1;
    }

    /* Icono de una CARPETA: primero el metadato guardado en SharePoint, y si
       no hay, el deducido del nombre. La firma acepta (nombre, ruta) porque
       las tarjetas conocen la ruta y así respetan el icono elegido. */
    function iconoDeCarpeta(nombre, rutaRelativa) {
        if (rutaRelativa && estado.iconos[rutaRelativa]) return estado.iconos[rutaRelativa];
        const cfg = (window.CONFIG && CONFIG.documental) || {};
        const reglas = cfg.iconos || [];
        const p = palabras(nombre);
        if (!p.length) return cfg.porDefecto || "fa-folder";
        for (let i = 0; i < reglas.length; i++) {
            const claves = reglas[i].claves || [];
            for (let j = 0; j < claves.length; j++) {
                if (p.indexOf(claves[j]) !== -1) return reglas[i].icono;
            }
        }
        return cfg.porDefecto || "fa-folder";
    }

    /* Carga los iconos guardados.
       Primero se comprueba si la COLUMNA existe: consultar iconos con un CAML
       que referencia una columna inexistente devuelve un error del servidor
       (no un mapa vacío) y ensuciaría la consola en cada carga. Si no existe,
       se marca `iconosDisponibles = false` y la interfaz ofrece crearla. */
    function cargarIconos() {
        if (!SPApi.getIconosCarpetas || !SPApi.existeColumnaIcono) return Promise.resolve({});
        return SPApi.existeColumnaIcono().then(existe => {
            estado.iconosDisponibles = !!existe;
            if (!existe) {
                estado.iconos = {};
                return {};
            }
            return SPApi.getIconosCarpetas(estado.sistemaId).then(mapa => {
                estado.iconos = mapa || {};
                return estado.iconos;
            });
        }).catch(() => {
            estado.iconos = {};
            estado.iconosDisponibles = false;
            return {};
        });
    }

    /* Icono por EXTENSIÓN. */
    function iconoDeArchivo(nombre) {
        const ext = String(nombre || "").split(".").pop().toLowerCase();
        const mapa = {
            pdf: "fa-file-pdf",
            doc: "fa-file-word", docx: "fa-file-word", rtf: "fa-file-word",
            xls: "fa-file-excel", xlsx: "fa-file-excel", csv: "fa-file-excel",
            ppt: "fa-file-powerpoint", pptx: "fa-file-powerpoint",
            zip: "fa-file-archive", rar: "fa-file-archive", "7z": "fa-file-archive",
            png: "fa-file-image", jpg: "fa-file-image", jpeg: "fa-file-image",
            gif: "fa-file-image", bmp: "fa-file-image", svg: "fa-file-image",
            dwg: "fa-drafting-compass", dxf: "fa-drafting-compass",
            txt: "fa-file-alt", log: "fa-file-alt", md: "fa-file-alt", msg: "fa-file-alt"
        };
        return mapa[ext] || "fa-file-alt";
    }

    /* La descarga se resuelve con `download.aspx`: el atributo HTML `download`
       no sirve en SharePoint (entrega Office con su Content-Type y el
       navegador abre la app nativa). */
    function urlDescarga(serverRelativeUrl) {
        if (window.App && typeof App.urlDescarga === "function") return App.urlDescarga(serverRelativeUrl);
        const ruta = String(serverRelativeUrl || "");
        if (!ruta) return "";
        let base = "";
        try {
            if (window.SPApi && SPApi.getSiteUrl) base = new URL(SPApi.getSiteUrl()).pathname.replace(/\/+$/, "");
        } catch (e) { base = ""; }
        return base + "/_layouts/15/download.aspx?SourceUrl=" + encodeURIComponent(ruta);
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

    /* ---------- Capa de datos (siempre a través de SPApi) ---------- */

    function puedeConsultar() {
        return !!(window.SPApi && SPApi.puedeConsultar && SPApi.puedeConsultar());
    }

    function carpetasDe(sistemaId, ruta) {
        const k = clave(sistemaId, ruta);
        if (estado.cacheCarpetas[k]) return Promise.resolve(estado.cacheCarpetas[k]);
        return SPApi.getDocumentosCarpetas(sistemaId, ruta || "").then(lista => {
            const normalizada = (lista || [])
                .filter(c => c && c.Name && esCarpetaVisible(c.Name))
                .map(c => ({
                    nombre: c.Name,
                    subruta: ruta ? ruta + "/" + c.Name : c.Name
                }))
                /* Orden alfabético en español: `localeCompare` con "es" coloca
                   «Actividades» antes que «Planos» y respeta tildes. */
                .sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { numeric: true }));
            estado.cacheCarpetas[k] = normalizada;
            return normalizada;
        });
    }

    function archivosDe(sistemaId, ruta) {
        const k = clave(sistemaId, ruta);
        if (estado.cacheArchivos[k]) return Promise.resolve(estado.cacheArchivos[k]);
        return SPApi.getDocumentosArchivos(sistemaId, ruta || "").then(lista => {
            const normalizada = (lista || [])
                .filter(f => f && f.Name)
                .map(f => ({
                    nombre: f.Name,
                    url: f.ServerRelativeUrl || "",
                    tamano: Number(f.Length) || 0,
                    modificado: f.TimeLastModified || ""
                }))
                .sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { numeric: true }));
            estado.cacheArchivos[k] = normalizada;
            return normalizada;
        });
    }

    /* La estructura de la raíz: mezcla las categorías declaradas en CONFIG
       (Bombeo) con las carpetas reales que no lo están (COMMISSIONING y
       cualquier carpeta futura), y para los sistemas dinámicos es 100 %
       SharePoint. */
    function construirEstructura(sistemaId, carpetas) {
        const declaradas = (window.CONFIG && CONFIG.estructuras && CONFIG.estructuras[sistemaId]) || [];
        const orden = {};
        declaradas.forEach((d, i) => { orden[d.id] = i; });

        /* Rótulo visible de una carpeta. SharePoint guarda el nombre REAL del
           servidor (`Estandares`, sin tilde) y la API lo necesita tal cual
           para resolver la ruta; lo que se cambia es solo lo que se MUESTRA.
           El mapa vive en CONFIG (`activos.sistemas.<id>.rotulos`). */
        const rotulos = rotulosDe(sistemaId);

        const mapeadas = [];
        const extras = [];

        (carpetas || []).forEach(c => {
            const visible = rotulos[c.nombre] || c.nombre;
            const cat = declaradas.find(d => d.carpeta && normalizar(d.carpeta) === normalizar(c.nombre));
            if (cat) {
                mapeadas.push({
                    id: cat.id,
                    nombre: cat.nombre || visible,
                    icono: iconoDeCarpeta(c.nombre, c.nombre),
                    carpeta: c.nombre
                });
            } else {
                extras.push({
                    id: c.nombre,
                    nombre: visible,
                    icono: iconoDeCarpeta(c.nombre, c.nombre),
                    carpeta: c.nombre
                });
            }
        });

        mapeadas.sort((a, b) => (orden[a.id] || 0) - (orden[b.id] || 0));
        extras.sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { numeric: true }));
        return mapeadas.concat(extras);
    }

    /* Mapa de rótulos visibles de un sistema (nombre real -> nombre que se
       muestra). Vive en CONFIG: `sharePoint.activos.sistemas.<id>.rotulos`. */
    function rotulosDe(sistemaId) {
        const activos = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.activos) || {};
        const def = (activos.sistemas || {})[sistemaId] || {};
        return def.rotulos || {};
    }

    function cargarEstructura() {
        return carpetasDe(estado.sistemaId, "").then(lista => {
            estado.estructura = construirEstructura(estado.sistemaId, lista);
            return estado.estructura;
        });
    }

    function categoriaDe(nombreCarpeta) {
        const objetivo = normalizar(nombreCarpeta);
        const cat = estado.estructura.find(n => n.carpeta && normalizar(n.carpeta) === objetivo);
        if (cat) return cat;
        if (!nombreCarpeta) return null;
        return {
            id: nombreCarpeta,
            nombre: nombreCarpeta,
            icono: iconoDeCarpeta(nombreCarpeta, nombreCarpeta),
            carpeta: nombreCarpeta
        };
    }

    function limpiarCache() {
        estado.cacheCarpetas = {};
        estado.cacheArchivos = {};
        estado.estructura = [];
    }

    /* ============================================================
       RENDER — ÁRBOL LATERAL
       ============================================================ */

    function nodoHtml(op) {
        const etiqueta = esc(op.etiqueta);
        const icono = op.icono || "fa-folder";
        const idAttr = op.id ? ` data-folder="${esc(op.id)}"` : "";
        /* Nivel de profundidad. La raíz es 0 y cada subcarpeta suma uno.
           La sangría y el tamaño de fuente los resuelve el CSS con el
           anidamiento real (`.dx-child` + margen del `.dx-subtree`), así que
           este atributo NO se usa para pintar: queda como dato de diagnóstico
           y para consultas puntuales desde la consola (`[data-nivel="2"]`). */
        const nivel = Number(op.nivel) || 0;
        const caret = op.conCaret
            ? `<button type="button" class="dx-caret" aria-expanded="false"
                       aria-label="Expandir ${etiqueta}" title="Expandir">
                   <i class="fas fa-chevron-right" aria-hidden="true"></i>
               </button>`
            : `<span class="dx-caret-hueco" aria-hidden="true"></span>`;
        return `<li class="dx-node${op.hijo ? " dx-child" : ""}"
                    data-ruta="${esc(op.ruta || "")}"
                    data-nivel="${nivel}"
                    data-tipo="${esc(op.tipo || "carpeta")}"${idAttr}>
                    <div class="dx-node-row">
                        ${caret}
                        <i class="fas ${icono}" aria-hidden="true"></i>
                        <span class="dx-label">${etiqueta}</span>
                    </div>
                    <ul class="dx-subtree" data-cargado="0"></ul>
                </li>`;
    }

    function pintarArbol() {
        const cont = contenedorArbol();
        if (!cont) return;
        const sis = sistemaActual();

        cont.innerHTML = `
            <h6><i class="fas ${sis.icono}"></i> ${esc(sis.nombre)}</h6>
            <ul class="dx-tree-list">
                ${estado.estructura.map(n => nodoHtml({
                    ruta: n.carpeta || "",
                    etiqueta: n.nombre,
                    /* El icono se resuelve AQUÍ y no al construir la estructura:
                       los iconos guardados en SharePoint llegan en paralelo, y
                       si se fijaran en `estado.estructura` el árbol mostraría
                       el icono deducido del nombre aunque hubiera uno elegido. */
                    icono: iconoDeCarpeta(n.carpeta || n.nombre, n.carpeta || n.nombre),
                    tipo: "categoria",
                    id: n.id,
                    conCaret: true
                })).join("")}
            </ul>
            <p class="dx-tree-aviso" style="display:none;"></p>
        `;

        if (cont.getAttribute("data-dx-oyente") !== "1") {
            cont.addEventListener("click", manejarClicArbol);
            cont.setAttribute("data-dx-oyente", "1");
        }
        marcarActivo();
        enlazarArrastre(cont);
    }

    function avisoArbol(texto) {
        const cont = contenedorArbol();
        if (!cont) return;
        const aviso = cont.querySelector(".dx-tree-aviso");
        if (!aviso) return;
        aviso.textContent = texto || "";
        aviso.style.display = texto ? "block" : "none";
    }

    function liDe(elemento) {
        return elemento && elemento.closest ? elemento.closest(".dx-node") : null;
    }

    function rutaDeNodo(li) {
        return (li && li.getAttribute("data-ruta")) || "";
    }

    function caretDe(li) {
        return li ? li.querySelector(":scope > .dx-node-row > .dx-caret") : null;
    }

    function fijarCaret(li, abierto) {
        const btn = caretDe(li);
        if (!btn || btn.classList.contains("dx-caret-inerte")) return;
        btn.setAttribute("aria-expanded", abierto ? "true" : "false");
        btn.setAttribute("title", abierto ? "Contraer" : "Expandir");
    }

    /* Marca la carpeta como «último nivel»: ya se consultó y NO tiene hijas.
       En ese caso el chevron desaparece y queda un punto sutil, que comunica
       «aquí termina la rama» sin dejar un hueco vacío que parezca un fallo. */
    function fijarCaretDisponible(li, disponible) {
        const btn = caretDe(li);
        if (!btn) return;
        btn.disabled = !disponible;
        btn.setAttribute("tabindex", disponible ? "0" : "-1");
        btn.classList.toggle("dx-caret-inerte", !disponible);
        if (li) li.classList.toggle("dx-hoja", !disponible);
    }

    function contraerRama(li) {
        if (!li) return;
        li.classList.remove("open");
        fijarCaret(li, false);
        li.querySelectorAll(".dx-node.open").forEach(hijo => {
            hijo.classList.remove("open");
            fijarCaret(hijo, false);
        });
    }

    function abrirRama(li) {
        if (!li) return;
        li.classList.add("open");
        fijarCaret(li, true);
        const sub = li.querySelector(":scope > .dx-subtree");
        if (sub && sub.getAttribute("data-cargado") !== "1") cargarHijos(li);
        marcarActivo();
    }

    function contraerHermanos(li) {
        const padre = li && li.parentElement;
        if (!padre) return;
        Array.prototype.forEach.call(padre.children, hermano => {
            if (hermano === li || !hermano.classList || !hermano.classList.contains("dx-node")) return;
            if (hermano.classList.contains("open")) contraerRama(hermano);
        });
    }

    function cargarHijos(li) {
        const ruta = rutaDeNodo(li);
        const sub = li.querySelector(":scope > .dx-subtree");
        if (!sub || !ruta) return;
        const k = clave(estado.sistemaId, ruta);
        if (estado.cacheCarpetas[k]) {
            aplicarHijos(li, estado.cacheCarpetas[k]);
            return;
        }
        sub.innerHTML = `<li class="dx-cargando"><i class="fas fa-circle-notch fa-spin"></i> Cargando…</li>`;
        carpetasDe(estado.sistemaId, ruta)
            .then(lista => {
                if (!document.contains(li)) return;
                aplicarHijos(li, lista);
            })
            .catch(() => {
                if (!document.contains(li)) return;
                sub.innerHTML = `<li class="dx-vacio">No se pudieron leer las subcarpetas</li>`;
            });
    }

    function aplicarHijos(li, lista) {
        const sub = li.querySelector(":scope > .dx-subtree");
        if (!sub) return;
        sub.setAttribute("data-cargado", "1");
        if (!lista || !lista.length) {
            sub.innerHTML = `<li class="dx-vacio">Sin subcarpetas</li>`;
            fijarCaretDisponible(li, false);
            return;
        }
        sub.innerHTML = lista.map(h => nodoHtml({
            ruta: h.subruta,
            /* Se muestra el rótulo visible (p. ej. «Estándares» en vez de
               «Estandares»), pero la RUTA sigue siendo la real del servidor:
               es la que se usa para consultar y renombrar. */
            etiqueta: rotulosDe(estado.sistemaId)[h.nombre] || h.nombre,
            icono: iconoDeCarpeta(h.nombre, h.subruta),
            tipo: "carpeta",
            hijo: true,
            conCaret: true,
            /* El nivel del padre + 1. Se lee del DOM porque `aplicarHijos` no
               recibe la profundidad y recalcularla por la ruta obligaría a
               partir el nombre otra vez. */
            nivel: nivelDeNodo(li) + 1
        })).join("");
        fijarCaretDisponible(li, true);
        /* Los hijos se crean DESPUÉS del pintado del árbol: sin esto las
           subcarpetas recién expandidas no aceptarían un soltar. */
        const arbol = contenedorArbol();
        if (arbol) enlazarArrastre(arbol);
    }

    function nivelDeNodo(li) {
        const n = Number(li && li.getAttribute("data-nivel"));
        return Number.isFinite(n) ? n : 0;
    }

    function manejarClicArbol(evento) {
        const boton = evento.target.closest(".dx-caret");
        if (boton) {
            evento.preventDefault();
            evento.stopPropagation();
            const li = liDe(boton);
            if (!li) return;
            if (li.classList.contains("open")) contraerRama(li);
            else { contraerHermanos(li); abrirRama(li); }
            return;
        }
        const fila = evento.target.closest(".dx-node-row");
        if (!fila) return;
        const li = liDe(fila);
        if (!li) return;
        const ruta = rutaDeNodo(li);
        if (!ruta) return;

        const actual = estado.ruta.length ? estado.ruta[estado.ruta.length - 1].subruta : "";
        if (actual && actual.toLowerCase() === ruta.toLowerCase()) {
            if (li.classList.contains("open")) contraerRama(li);
            else { contraerHermanos(li); abrirRama(li); }
            return;
        }
        irARuta(ruta);
    }

    function marcarActivo() {
        const cont = contenedorArbol();
        if (!cont) return;
        cont.querySelectorAll(".dx-node-row.active, .dx-node-row.ancestro-activo")
            .forEach(r => r.classList.remove("active", "ancestro-activo"));

        const actual = estado.ruta.length ? estado.ruta[estado.ruta.length - 1].subruta : "";
        if (!actual) return;

        let exacto = null;
        let ancestro = null;
        let largo = -1;
        cont.querySelectorAll(".dx-node[data-ruta]").forEach(li => {
            const ruta = li.getAttribute("data-ruta") || "";
            if (!ruta || !visible(li)) return;
            if (ruta === actual) { exacto = li; return; }
            if (actual.indexOf(ruta + "/") === 0 && ruta.length > largo) {
                ancestro = li; largo = ruta.length;
            }
        });

        const objetivo = exacto || ancestro;
        if (!objetivo) return;
        const fila = objetivo.querySelector(":scope > .dx-node-row");
        if (fila) fila.classList.add(exacto ? "active" : "ancestro-activo");
    }

    function visible(li) {
        let padre = li.parentElement;
        while (padre) {
            if (padre.classList && padre.classList.contains("dx-node") && !padre.classList.contains("open")) return false;
            padre = padre.parentElement;
        }
        return true;
    }

    /* Abre el camino del árbol hasta `subruta`. Se reintenta porque los hijos
       llegan de forma asíncrona y en el primer intento puede no estar. */
    function expandirRuta(subruta) {
        const cont = contenedorArbol();
        if (!cont || !subruta) return;
        const partes = segmentos(subruta);
        if (!partes.length) return;

        const cat = categoriaDe(partes[0]);
        if (!cat) return;
        const liCat = Array.prototype.find.call(
            cont.querySelectorAll(".dx-node[data-folder]"),
            n => n.getAttribute("data-folder") === cat.id
        );
        if (!liCat) return;

        contraerHermanos(liCat);
        abrirRama(liCat);

        const ultimo = partes.length - 1;
        const recorrer = () => {
            let contenedor = liCat;
            for (let i = 1; i <= ultimo; i++) {
                const parcial = partes.slice(0, i + 1).join("/").toLowerCase();
                const nodo = Array.prototype.find.call(
                    contenedor.querySelectorAll(".dx-node[data-ruta]"),
                    n => rutaDeNodo(n).toLowerCase() === parcial
                );
                if (!nodo) { marcarActivo(); return false; }
                if (i < ultimo) { contraerHermanos(nodo); abrirRama(nodo); }
                else {
                    const hijos = estado.cacheCarpetas[clave(estado.sistemaId, partes.slice(0, i + 1).join("/"))];
                    if (!hijos) { marcarActivo(); return false; }
                    if (hijos.length) { contraerHermanos(nodo); abrirRama(nodo); }
                    else fijarCaretDisponible(nodo, false);
                }
                contenedor = nodo;
            }
            marcarActivo();
            return true;
        };

        let intentos = 0;
        const esperar = () => {
            if (!document.contains(liCat)) return;
            if (recorrer() || intentos >= 12) { marcarActivo(); return; }
            intentos++;
            window.setTimeout(esperar, 120);
        };
        window.setTimeout(esperar, 60);
    }

    /* ============================================================
       RENDER — PANEL DE CONTENIDO
       ============================================================ */

    function migasHtml() {
        const sis = sistemaActual();
        const partes = [`<a href="#" data-dx-nav="">${esc(sis.nombre)}</a>`];
        estado.ruta.forEach((seg, i) => {
            partes.push(`<span class="dx-sep" aria-hidden="true">›</span>`);
            if (i === estado.ruta.length - 1) {
                partes.push(`<span class="dx-miga-actual">${esc(seg.nombre)}</span>`);
            } else {
                partes.push(`<a href="#" data-dx-nav="${esc(seg.subruta)}">${esc(seg.nombre)}</a>`);
            }
        });
        return `<nav class="dx-breadcrumb" aria-label="Ubicación">${partes.join("")}</nav>`;
    }

    function botonesGestion() {
        if (!estado.permisos.puedeEditar) return "";
        return `
            <div class="dx-gestion">
                <button type="button" class="dx-btn dx-btn-primary" data-dx-accion="nueva-carpeta">
                    <i class="fas fa-folder-plus"></i> Nueva carpeta
                </button>
                <label class="dx-btn dx-btn-primary">
                    <i class="fas fa-upload"></i> Subir archivos
                    <input type="file" multiple hidden data-dx-subir>
                </label>
            </div>`;
    }

    function barraBusqueda() {
        return `
            <div class="dx-busqueda">
                <div class="dx-busqueda-campo">
                    <i class="fas fa-search" aria-hidden="true"></i>
                    <input type="search" data-dx-filtro placeholder="Filtrar en esta carpeta…"
                           value="${esc(estado.busqueda)}" aria-label="Filtrar en esta carpeta">
                    ${estado.busqueda ? `<button type="button" class="dx-limpiar" data-dx-limpiar aria-label="Limpiar filtro"><i class="fas fa-times"></i></button>` : ""}
                </div>
                <button type="button" class="dx-btn dx-btn-secundario" data-dx-buscar-global
                        title="Buscar en todas las subcarpetas de este sistema">
                    <i class="fas fa-search-plus"></i> Buscar en todo el sistema
                </button>
            </div>`;
    }

    function tarjetasHtml(carpetas, baseRuta) {
        if (!carpetas || !carpetas.length) return "";
        const base = baseRuta || "";
        const rotulos = rotulosDe(estado.sistemaId);
        return `<div class="row g-3 mb-4">
            ${carpetas.map(c => {
                /* NOMBRE REAL del servidor: es el que usa la API para resolver
                   la ruta. En la RAÍZ del sistema las entradas de
                   `estado.estructura` traen `carpeta` = nombre real y `nombre`
                   = etiqueta visible; en las SUBCARPETAS del cuerpo el
                   `nombre` ya es el real. Confundir los dos hacía que la
                   tarjeta navegara a una carpeta inexistente («Estándares» en
                   vez de «Estandares») y llegara vacía. */
                const real = c.carpeta || c.nombre;
                /* Etiqueta VISIBLE: la del sistema si la hay, y si no el
                   rótulo declarado para ese nombre real. */
                const visible = c.nombre !== real ? c.nombre : (rotulos[real] || real);
                const rel = c.subruta || (base ? base + "/" + real : real);
                /* El menú ⋮ de la CARPETA se pinta aquí para que se pueda
                   cambiar el icono, renombrar, mover o eliminar sin tener que
                   entrar en ella. Opera SIEMPRE sobre el nombre real. */
                const arrastrable = estado.permisos.puedeEditar
                    ? ` draggable="true" data-dx-arrastra="1" data-dx-arrastra-nombre="${esc(real)}" data-dx-arrastra-carpeta="1"`
                    : "";
                return `
                <div class="col-md-6 col-lg-4">
                    <div class="dx-tarjeta-wrap"${arrastrable}>
                        <span class="dx-asidero" aria-hidden="true"><i class="fas fa-grip-vertical"></i></span>
                        <a href="#" class="dx-tarjeta d-block text-decoration-none dx-drop-carpeta"
                           data-dx-carpeta="${esc(real)}" data-dx-ruta="${esc(rel)}">
                            <i class="fas ${iconoDeCarpeta(real, rel)}"></i>
                            <h6>${esc(visible)}</h6>
                        </a>
                        ${menuHtml(real, true)}
                    </div>
                </div>`;
            }).join("")}
        </div>`;
    }

    function tablaHtml(archivos) {
        if (!archivos || !archivos.length) return "";
        return `<table class="dx-tabla">
            <thead><tr><th>Documento</th><th>Modificado</th><th>Tamaño</th><th></th></tr></thead>
            <tbody>
            ${archivos.map(f => {
                const arrastrable = estado.permisos.puedeEditar
                    ? ` draggable="true" data-dx-arrastra="1" data-dx-arrastra-nombre="${esc(f.nombre)}" data-dx-arrastra-carpeta="0"`
                    : "";
                return `
                <tr${arrastrable}>
                    <td class="dx-celda-nombre">
                        <span class="dx-asidero" aria-hidden="true"><i class="fas fa-grip-vertical"></i></span>
                        <i class="fas ${iconoDeArchivo(f.nombre)} dx-icono"></i>
                        <span class="dx-nombre-archivo">${esc(f.nombre)}</span>
                    </td>
                    <td>${formatoFecha(f.modificado)}</td>
                    <td>${formatoTamano(f.tamano)}</td>
                    <td class="dx-acciones">
                        <a href="${esc(f.url)}" target="_blank" rel="noopener"
                           class="dx-btn dx-btn-mini" title="Abrir en una pestaña nueva">
                            <i class="fas fa-external-link-alt me-1"></i>Abrir
                        </a>
                        <a href="${esc(urlDescarga(f.url))}" class="dx-btn dx-btn-mini-sec"
                           title="Descargar una copia" rel="noopener">
                            <i class="fas fa-download"></i>
                        </a>
                        ${menuHtml(f.nombre, false)}
                    </td>
                </tr>`;
            }).join("")}
            </tbody>
        </table>`;
    }

    /* Menú ⋮. Solo aparece si hay permiso de escritura; «Eliminar» requiere
       además permiso de borrado.
       «Compartir vínculo» va PRIMERO: es la acción que más se usa y así se
       encuentra en la misma posición en todas las vistas documentales. */
    function menuHtml(nombre, esCarpeta) {
        if (!estado.permisos.puedeEditar) return "";
        const borrar = estado.permisos.puedeEliminar
            ? `<button type="button" class="dx-menu-item dx-peligro" data-dx-menu="eliminar"
                       data-dx-nombre="${esc(nombre)}" data-dx-es-carpeta="${esCarpeta ? "1" : "0"}">
                   <i class="fas fa-trash-alt"></i> Eliminar
               </button>`
            : "";
        const detalle = esCarpeta
            ? `<button type="button" class="dx-menu-item" data-dx-menu="icono"
                       data-dx-nombre="${esc(nombre)}">
                   <i class="fas fa-palette"></i> Cambiar icono
               </button>`
            : "";
        const compartir = estado.compartir
            ? `<button type="button" class="dx-menu-item" data-dx-menu="compartir"
                       data-dx-nombre="${esc(nombre)}" data-dx-es-carpeta="${esCarpeta ? "1" : "0"}">
                   <i class="fas fa-share-alt"></i> Compartir vínculo
               </button>`
            : "";
        return `<span class="dx-menu">
            <button type="button" class="dx-btn dx-btn-mini-sec dx-menu-boton"
                    data-dx-menu-boton aria-haspopup="true" aria-expanded="false" title="Más acciones">
                <i class="fas fa-ellipsis-v"></i>
            </button>
            <span class="dx-menu-lista" hidden>
                ${compartir}
                ${detalle}
                ${esCarpeta
                    ? `<button type="button" class="dx-menu-item" data-dx-menu="renombrar-carpeta"
                               data-dx-nombre="${esc(nombre)}">
                           <i class="fas fa-pen"></i> Renombrar
                       </button>`
                    : `<button type="button" class="dx-menu-item" data-dx-menu="renombrar"
                               data-dx-nombre="${esc(nombre)}" data-dx-es-carpeta="0">
                           <i class="fas fa-pen"></i> Renombrar
                       </button>`}
                <button type="button" class="dx-menu-item" data-dx-menu="mover"
                        data-dx-nombre="${esc(nombre)}" data-dx-es-carpeta="${esCarpeta ? "1" : "0"}">
                    <i class="fas fa-arrows-alt"></i> Mover
                </button>
                ${borrar}
            </span>
        </span>`;
    }

    function estadoVacio(icono, titulo, texto) {
        return `<div class="dx-estado"><i class="fas ${icono}"></i><h5>${esc(titulo)}</h5><p>${esc(texto)}</p></div>`;
    }

    function estadoDesdeError(err) {
        const codigo = String((err && err.codigo) || "");
        const msg = String((err && err.message) || "");
        /* Sistema declarado pero SIN carpeta todavía en SharePoint. No es un
           fallo de configuración ni de permisos: la carpeta aún no se ha
           creado. Se dice tal cual, sin tecnicismos ni códigos HTTP. */
        if (codigo === "NO_EXISTE" && sistemaPendiente()) {
            return ["fa-folder-plus", "Documentación pendiente",
                "La carpeta de este sistema todavía no se ha creado en SharePoint. En cuanto exista, aparecerá aquí automáticamente."];
        }
        if (codigo === "SIN_PERMISO" || msg.includes("403")) return ["fa-lock", "Sin permisos", msg || "No tienes permisos para leer esta carpeta (403)."];
        if (codigo === "SIN_SESION" || msg.includes("401")) return ["fa-user-lock", "Sesión no activa", msg || "La sesión caducó (401). Vuelve a iniciar sesión."];
        if (codigo === "NO_EXISTE" || msg.includes("404")) return ["fa-folder-minus", "La carpeta no existe", msg || "La carpeta cambió de nombre o fue movida (404)."];
        if (codigo === "SIN_RAIZ") return ["fa-cog", "Raíz documental sin configurar", "No hay una raíz documental declarada para este sistema."];
        return ["fa-plug", "Error de conexión", msg || "No se pudo contactar con SharePoint."];
    }

    /* Un sistema es «pendiente» cuando CONFIG declara `pendiente: true` en su
       entrada de activos: se sabe dónde vivirá su documentación, pero la
       carpeta aún no está creada. */
    function sistemaPendiente() {
        const activos = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.activos) || {};
        const def = (activos.sistemas || {})[estado.sistemaId] || {};
        return def.pendiente === true;
    }

    function pintarPanel() {
        const cont = contenedorContenido();
        if (!cont) return;

        const actual = estado.ruta.length ? estado.ruta[estado.ruta.length - 1] : null;
        const categoria = actual ? categoriaDe(segmentos(actual.subruta)[0]) : null;
        const titulo = actual ? actual.nombre : "Documentación de " + sistemaActual().nombre;
        const icono = actual
            ? ((categoria && categoria.icono) || iconoDeCarpeta(actual.nombre))
            : sistemaActual().icono;
        const descripcion = actual
            ? "Documentación técnica asociada a esta carpeta."
            : "Selecciona una carpeta para explorar la documentación técnica del sistema.";

        const padre = estado.ruta.length > 1 ? estado.ruta[estado.ruta.length - 2].subruta : "";
        const botonPadre = estado.ruta.length
            ? `<button type="button" class="dx-btn dx-btn-sep" data-dx-nav="${esc(padre)}">
                   <i class="fas fa-arrow-up"></i><span>Carpeta superior</span>
               </button>`
            : "";

        const tarjetasRaiz = actual ? "" : tarjetasHtml(estado.estructura, "");

        cont.innerHTML = `
            ${migasHtml()}
            <div class="dx-cabecera">
                <h3 class="dx-titulo"><i class="fas ${icono}"></i> ${esc(titulo)}</h3>
                <div class="dx-cabecera-acciones">
                    ${botonPadre}
                    ${botonesGestion()}
                </div>
            </div>
            <p class="dx-descripcion">${esc(descripcion)}</p>
            ${barraBusqueda()}
            ${tarjetasRaiz}
            <div id="dx-carpeta-cuerpo"></div>
        `;

        cont.querySelectorAll("[data-dx-nav]").forEach(el => {
            el.addEventListener("click", ev => {
                ev.preventDefault();
                irARuta(el.getAttribute("data-dx-nav"));
            });
        });
        cont.querySelectorAll("[data-dx-carpeta]").forEach(el => {
            el.addEventListener("click", ev => {
                ev.preventDefault();
                /* `data-dx-carpeta` lleva el NOMBRE REAL del servidor (el que
                   usa la API). Si se usara la etiqueta visible («Estándares»
                   en vez de «Estandares») la navegación apuntaría a una
                   carpeta inexistente y llegaría vacía. */
                const nombre = el.getAttribute("data-dx-carpeta");
                const base = actual ? actual.subruta : "";
                irARuta(base ? base + "/" + nombre : nombre);
            });
        });
        enlazarGestion(cont);
        enlazarBusqueda(cont);
        /* Las tarjetas de la RAÍZ también llevan menú ⋮ (cambiar icono,
           renombrar, mover, eliminar). Sin esto sus botones se pintaban pero
           no respondían: solo se enlazaban los del cuerpo de la carpeta. */
        enlazarMenu(cont);
        enlazarTarjetasCarpeta(cont, "");
        enlazarArrastre(cont);
    }

    /* Engancha las tarjetas de subcarpeta pintadas dentro del cuerpo de la
       carpeta. `pintarPanel` solo engancha las de la raíz; estas se crean
       después, al repintar el cuerpo, y sin listener un clic no hacía nada:
       era la causa de que «Toma de muestras aceites» no abriera. */
    function enlazarTarjetasCarpeta(cont, rutaBase) {
        if (!cont) return;
        cont.querySelectorAll("[data-dx-carpeta]").forEach(el => {
            if (el.getAttribute("data-dx-enganchada") === "1") return;
            el.setAttribute("data-dx-enganchada", "1");
            el.addEventListener("click", ev => {
                ev.preventDefault();
                const nombre = el.getAttribute("data-dx-carpeta");
                if (!nombre) return;
                irARuta(rutaBase ? rutaBase + "/" + nombre : nombre);
            });
        });
    }

    function pintarCuerpoCarpeta() {
        const cuerpo = $("dx-carpeta-cuerpo");
        if (!cuerpo) return;
        const actual = estado.ruta.length ? estado.ruta[estado.ruta.length - 1].subruta : "";
        const filtro = normalizar(estado.busqueda);

        Promise.all([
            carpetasDe(estado.sistemaId, actual),
            archivosDe(estado.sistemaId, actual)
        ]).then(([carpetas, archivos]) => {
            const sub = filtro
                ? carpetas.filter(c => normalizar(c.nombre).indexOf(filtro) !== -1)
                : carpetas;
            const arch = filtro
                ? archivos.filter(f => normalizar(f.nombre).indexOf(filtro) !== -1)
                : archivos;

            /* En la raíz las carpetas ya se pintaron como tarjetas arriba: aquí
               solo se listan los archivos que estén directamente en ella. */
            const cuerpoCarpetas = actual ? tarjetasHtml(sub, actual) : "";
            const cuerpoArchivos = tablaHtml(arch);

            if (!sub.length && !arch.length) {
                if (filtro) {
                    cuerpo.innerHTML = estadoVacio("fa-search", "Sin coincidencias", 'Nada coincide con «' + estado.busqueda + '» en esta carpeta.');
                } else if (actual) {
                    cuerpo.innerHTML = estadoVacio("fa-folder-open", "Carpeta vacía", "Esta carpeta existe pero todavía no tiene documentos.");
                } else {
                    /* Raíz sin carpetas ni archivos: es el caso de los sistemas
                       cuya carpeta ya existe en SharePoint pero aún no se ha
                       organizado. Se invita a crearla desde aquí mismo. */
                    cuerpo.innerHTML = estadoVacio("fa-folder-plus", "Todavía no hay documentación",
                        "La carpeta del sistema existe en SharePoint pero aún no tiene contenido. Usa «Nueva carpeta» o «Subir archivos» para empezar.");
                }
                return;
            }
            cuerpo.innerHTML = cuerpoCarpetas + cuerpoArchivos;
            enlazarMenu(cuerpo);
            /* Las tarjetas de subcarpeta que se pintan AQUÍ (dentro del cuerpo)
               necesitan su propio listener: los de `pintarPanel` solo cubren
               las de la raíz. Sin esto, hacer clic en una subcarpeta no
               navegaba y el usuario se quedaba en el nivel anterior. */
            enlazarTarjetasCarpeta(cuerpo, actual);
            enlazarArrastre(cuerpo);
        }).catch(err => {
            const [icono, titulo, texto] = estadoDesdeError(err);
            cuerpo.innerHTML = estadoVacio(icono, titulo, texto);
        });
    }

    /* ---------- Navegación ---------- */

    function segmentosConNombre(ruta) {
        const rotulos = rotulosDe(estado.sistemaId);
        return segmentos(ruta).map((nombre, i, arr) => {
            if (i === 0) {
                const cat = categoriaDe(nombre);
                if (cat) return { nombre: cat.nombre, subruta: nombre };
            }
            /* El rótulo visible se aplica a cualquier nivel: el nombre del
               servidor puede no llevar tilde («Estandares») y el que se
               muestra sí («Estándares»). */
            return { nombre: rotulos[nombre] || nombre, subruta: arr.slice(0, i + 1).join("/") };
        });
    }

    function irARuta(ruta) {
        const limpia = String(ruta || "").replace(/^\/+|\/+$/g, "");
        estado.ruta = segmentosConNombre(limpia);
        estado.seq++;
        estado.busqueda = "";
        estado.resultados = null;
        estado.busquedaGlobal = "";

        pintarPanel();
        pintarCuerpoCarpeta();
        const actual = estado.ruta.length ? estado.ruta[estado.ruta.length - 1].subruta : "";
        if (actual) expandirRuta(actual);
        else marcarActivo();
        /* Los permisos pueden variar POR CARPETA (una subcarpeta puede estar
           restringida aunque la biblioteca sea editable). Se comprueban en cada
           navegación para no ofrecer botones que acabarían en 404/403. */
        refrescarPermisosCarpeta(actual);
    }

    /* Permiso efectivo sobre el elemento de la carpeta actual. SharePoint
       devuelve 404 —no 403— cuando no se tiene acceso a un elemento, así que
       sin esta comprobación el menú ⋮ seguía mostrando «Eliminar» y el usuario
       recibía un 404 desconcertante al pulsarlo. */
    function refrescarPermisosCarpeta(ruta) {
        if (!puedeConsultar() || !SPApi.getPermisosCarpeta) return;
        const miSeq = estado.seq;
        SPApi.getPermisosCarpeta(estado.sistemaId, ruta || "")
            .then(p => {
                if (miSeq !== estado.seq) return;
                estado.permisos = Object.assign({}, estado.permisos, p);
                /* Compartir exige poder reasignar permisos: si el permiso
                   efectivo de esta carpeta no lo concede, la opción se oculta
                   en vez de fallar al pulsarla. */
                estado.compartir = !!estado.permisos.puedeCompartir;
                /* Solo se repinta si el cuerpo ya está montado: así los botones
                   aparecen o desaparecen sin recargar la carpeta. */
                if (estado.montado) {
                    pintarPanel();
                    pintarCuerpoCarpeta();
                }
            })
            .catch(() => { /* Se conservan los permisos de la biblioteca. */ });
    }

    /* ---------- Búsqueda ---------- */

    function enlazarBusqueda(cont) {
        const campo = cont.querySelector("[data-dx-filtro]");
        if (campo) {
            let t = null;
            campo.addEventListener("input", () => {
                window.clearTimeout(t);
                t = window.setTimeout(() => {
                    estado.busqueda = campo.value;
                    pintarCuerpoCarpeta();
                }, 160);
            });
        }
        const limpiar = cont.querySelector("[data-dx-limpiar]");
        if (limpiar) {
            limpiar.addEventListener("click", () => irARuta(estado.ruta.length ? estado.ruta[estado.ruta.length - 1].subruta : ""));
        }
        const global = cont.querySelector("[data-dx-buscar-global]");
        if (global) {
            global.addEventListener("click", () => {
                const termino = (cont.querySelector("[data-dx-filtro]") || {}).value || "";
                if (!termino.trim()) {
                    if (window.App && App.toast) App.toast("Escribe algo para buscar en todo el sistema.", "info");
                    else window.alert("Escribe algo para buscar en todo el sistema.");
                    return;
                }
                buscarEnSistema(termino.trim());
            });
        }
    }

    function buscarEnSistema(termino) {
        const cuerpo = $("dx-carpeta-cuerpo");
        if (!cuerpo) return;
        estado.buscando = true;
        estado.busquedaGlobal = termino;
        cuerpo.innerHTML = `<div class="dx-estado"><i class="fas fa-circle-notch fa-spin"></i><h5>Buscando…</h5><p>Recorriendo las subcarpetas del sistema.</p></div>`;

        /* La búsqueda recorre TODAS las carpetas del sistema, desde la raíz
           documental (`""`), aunque el usuario esté dentro de una subcarpeta.
           «Buscar en todo el sistema» debe encontrar lo de las otras carpetas
           también, no solo lo que cuelga de la actual. */
        const base = "";
        const encontrados = [];
        const visitadas = {};
        const terminoNorm = normalizar(termino);

        const visitar = ruta => new Promise(resolve => {
            if (visitadas[ruta]) return resolve();
            visitadas[ruta] = true;
            Promise.all([carpetasDe(estado.sistemaId, ruta), archivosDe(estado.sistemaId, ruta)])
                .then(([subs, archs]) => {
                    archs.forEach(f => {
                        if (normalizar(f.nombre).indexOf(terminoNorm) !== -1) {
                            encontrados.push({ archivo: f, ruta });
                        }
                    });
                    return subs.reduce((cadena, s) => cadena.then(() => visitar(s.subruta)), Promise.resolve());
                })
                .then(() => resolve())
                .catch(() => resolve());
        });

        visitar(base).then(() => {
            if (!document.contains(cuerpo)) return;
            estado.buscando = false;
            estado.resultados = encontrados;
            if (!encontrados.length) {
                cuerpo.innerHTML = estadoVacio("fa-search", "Sin resultados", 'Ningún documento del sistema coincide con «' + termino + '».');
                return;
            }
            cuerpo.innerHTML = `
                <div class="dx-resultados-cab">
                    <strong>${encontrados.length}</strong> documento(s) con «${esc(termino)}» en todo el sistema
                    <button type="button" class="dx-btn dx-btn-mini" data-dx-volver>Limpiar búsqueda</button>
                </div>
                <table class="dx-tabla">
                    <thead><tr><th>Documento</th><th>Carpeta</th><th>Modificado</th><th>Tamaño</th><th></th></tr></thead>
                    <tbody>
                    ${encontrados.map(r => `
                        <tr>
                            <td><i class="fas ${iconoDeArchivo(r.archivo.nombre)} dx-icono"></i> ${esc(r.archivo.nombre)}</td>
                            <td class="dx-ruta">${esc(r.ruta || "Raíz")}</td>
                            <td>${formatoFecha(r.archivo.modificado)}</td>
                            <td>${formatoTamano(r.archivo.tamano)}</td>
                            <td class="dx-acciones">
                                <a href="${esc(r.archivo.url)}" target="_blank" rel="noopener" class="dx-btn dx-btn-mini">
                                    <i class="fas fa-external-link-alt me-1"></i>Abrir
                                </a>
                                <a href="${esc(urlDescarga(r.archivo.url))}" class="dx-btn dx-btn-mini-sec" rel="noopener">
                                    <i class="fas fa-download"></i>
                                </a>
                            </td>
                        </tr>`).join("")}
                    </tbody>
                </table>`;
            const volver = cuerpo.querySelector("[data-dx-volver]");
            if (volver) volver.addEventListener("click", () => irARuta(base));
        });
    }

    /* ============================================================
       GESTIÓN — menús, subir, crear, renombrar, mover, eliminar
       ============================================================ */

    /* ---------- Paleta de iconos ----------
       Todos verificados contra Font Awesome 5.15.4 local: un icono inexistente
       se renderiza en BLANCO, sin error, y la cuadrícula quedaría con huecos.

       Están agrupados por uso para que sea fácil encontrar el que se busca:
       carpetas, documentación, eléctrico, operación y gestión. */
    const PALETA_ICONOS = [
        /* --- Carpetas --- */
        { icono: "fa-folder", nombre: "Carpeta" },
        { icono: "fa-folder-open", nombre: "Carpeta abierta" },
        { icono: "fa-archive", nombre: "Archivo" },
        { icono: "fa-cube", nombre: "Contenedor" },
        { icono: "fa-dice-d6", nombre: "Varios" },
        { icono: "fa-layer-group", nombre: "Agrupado" },
        { icono: "fa-th-large", nombre: "Cuadrícula" },

        /* --- Documentación --- */
        { icono: "fa-drafting-compass", nombre: "Planos" },
        { icono: "fa-list-ol", nombre: "Procedimientos" },
        { icono: "fa-clipboard-check", nombre: "Inspecciones" },
        { icono: "fa-clipboard-list", nombre: "Registros" },
        { icono: "fa-book", nombre: "Manuales" },
        { icono: "fa-file-alt", nombre: "Documentos" },
        { icono: "fa-file-signature", nombre: "Contratos" },
        { icono: "fa-file-contract", nombre: "Formatos" },
        { icono: "fa-file-csv", nombre: "Datos" },
        { icono: "fa-file-invoice", nombre: "Informes" },
        { icono: "fa-folder-open", nombre: "Expedientes" },
        { icono: "fa-newspaper", nombre: "Boletines" },
        { icono: "fa-print", nombre: "Impresos" },
        { icono: "fa-paperclip", nombre: "Anexos" },
        { icono: "fa-edit", nombre: "Borradores" },

        /* --- Eléctrico e infraestructura --- */
        { icono: "fa-sitemap", nombre: "Redes" },
        { icono: "fa-server", nombre: "Subestaciones" },
        { icono: "fa-bolt", nombre: "Eléctrico" },
        { icono: "fa-plug", nombre: "Suministro" },
        { icono: "fa-power-off", nombre: "Energía" },
        { icono: "fa-broadcast-tower", nombre: "Transmisión" },
        { icono: "fa-network-wired", nombre: "Cableado" },
        { icono: "fa-project-diagram", nombre: "Diagramas" },
        { icono: "fa-solar-panel", nombre: "Solar" },
        { icono: "fa-satellite-dish", nombre: "Comunicaciones" },
        { icono: "fa-signal", nombre: "Señal" },
        { icono: "fa-lightbulb", nombre: "Iluminación" },
        { icono: "fa-tachometer-alt", nombre: "Tableros" },

        /* --- Equipos y operación --- */
        { icono: "fa-cogs", nombre: "Equipos" },
        { icono: "fa-tools", nombre: "Mantenimiento" },
        { icono: "fa-wrench", nombre: "Herramientas" },
        { icono: "fa-hammer", nombre: "Intervención" },
        { icono: "fa-water", nombre: "Bombeo" },
        { icono: "fa-oil-can", nombre: "Lubricación" },
        { icono: "fa-gas-pump", nombre: "Combustible" },
        { icono: "fa-thermometer-half", nombre: "Temperatura" },
        { icono: "fa-temperature-high", nombre: "Térmico" },
        { icono: "fa-tint", nombre: "Fluidos" },
        { icono: "fa-wind", nombre: "Ventilación" },
        { icono: "fa-snowflake", nombre: "Refrigeración" },
        { icono: "fa-magnet", nombre: "Motores" },
        { icono: "fa-industry", nombre: "Operación" },
        { icono: "fa-play-circle", nombre: "Commissioning" },
        { icono: "fa-sync-alt", nombre: "Ciclos" },
        { icono: "fa-recycle", nombre: "Reutilización" },

        /* --- Seguridad y cumplimiento --- */
        { icono: "fa-hard-hat", nombre: "Seguridad" },
        { icono: "fa-shield-alt", nombre: "Estándares" },
        { icono: "fa-fire-extinguisher", nombre: "Emergencias" },
        { icono: "fa-exclamation-triangle", nombre: "Riesgos" },
        { icono: "fa-life-ring", nombre: "Soporte" },
        { icono: "fa-lock", nombre: "Restringido" },
        { icono: "fa-unlock", nombre: "Público" },
        { icono: "fa-gavel", nombre: "Normativo" },
        { icono: "fa-certificate", nombre: "Certificación" },
        { icono: "fa-balance-scale", nombre: "Legal" },
        { icono: "fa-eye", nombre: "Vigilancia" },

        /* --- Gestión y análisis --- */
        { icono: "fa-chart-line", nombre: "Indicadores" },
        { icono: "fa-chart-bar", nombre: "Estadísticas" },
        { icono: "fa-chart-pie", nombre: "Distribución" },
        { icono: "fa-poll", nombre: "Encuestas" },
        { icono: "fa-bullseye", nombre: "Objetivos" },
        { icono: "fa-tachometer-alt", nombre: "Desempeño" },
        { icono: "fa-history", nombre: "Histórico" },
        { icono: "fa-calendar-alt", nombre: "Programación" },
        { icono: "fa-clock", nombre: "Tiempos" },
        { icono: "fa-hourglass", nombre: "Pendientes" },
        { icono: "fa-tasks", nombre: "Actividades" },
        { icono: "fa-flag", nombre: "Hitos" },
        { icono: "fa-star", nombre: "Destacado" },
        { icono: "fa-check-circle", nombre: "Aprobado" },

        /* --- Personas, lugares y recursos --- */
        { icono: "fa-users-cog", nombre: "Equipo" },
        { icono: "fa-user-cog", nombre: "Responsables" },
        { icono: "fa-user-shield", nombre: "Autorizaciones" },
        { icono: "fa-id-card", nombre: "Credenciales" },
        { icono: "fa-graduation-cap", nombre: "Formación" },
        { icono: "fa-headset", nombre: "Soporte técnico" },
        { icono: "fa-phone", nombre: "Contactos" },
        { icono: "fa-envelope", nombre: "Correspondencia" },
        { icono: "fa-map", nombre: "Mapas" },
        { icono: "fa-map-marked-alt", nombre: "Ubicaciones" },
        { icono: "fa-globe", nombre: "General" },
        { icono: "fa-info-circle", nombre: "Información" },
        { icono: "fa-building", nombre: "Instalaciones" },
        { icono: "fa-warehouse", nombre: "Almacén" },
        { icono: "fa-truck", nombre: "Logística" },
        { icono: "fa-people-carry", nombre: "Traslados" },
        { icono: "fa-flask", nombre: "Laboratorio" },
        { icono: "fa-microscope", nombre: "Análisis" },
        { icono: "fa-database", nombre: "Base de datos" },
        { icono: "fa-laptop", nombre: "Sistemas" },
        { icono: "fa-image", nombre: "Fotografías" },
        { icono: "fa-video", nombre: "Videos" }
    ];

    /* Diálogo para elegir el icono de una carpeta. Devuelve el icono elegido,
       o null si se cancela. Usa SweetAlert2 con HTML propio para la cuadrícula;
       si no está disponible, cae a un `prompt` para no dejar la función
       inutilizable. */
    function pedirIcono(nombreCarpeta, iconoActual) {
        /* El icono elegido se guarda en una variable del CIERRE, no en un
           atributo del DOM: `preConfirm` se ejecuta después de que
           SweetAlert2 empieza a desmontar el popup, y `Swal.getHtmlContainer()`
           ya puede devolver null. Ese era el motivo de que el diálogo cerrara
           pero no guardara nada. */
        let elegido = iconoActual || "fa-folder";

        const cuadricula = PALETA_ICONOS.map(pi => `
            <button type="button" class="dx-icono-opcion${pi.icono === elegido ? " activa" : ""}"
                    data-icono="${pi.icono}" title="${esc(pi.nombre)}"
                    aria-label="${esc(pi.nombre)}" aria-pressed="${pi.icono === elegido}">
                <i class="fas ${pi.icono}"></i>
            </button>`).join("");

        /* Sin SweetAlert2 no hay forma de pintar la cuadrícula. Antes se caía a
           un `window.prompt()` pidiendo el nombre técnico del icono, que era
           inusable. Ahora simplemente no se ofrece el cambio: la carpeta
           conserva el icono deducido de su nombre y no se rompe nada. */
        if (!window.Swal) return Promise.resolve(null);

        return Swal.fire({
            title: "Icono de la carpeta",
            width: 640,
            html: `<p class="dx-icono-sub">${esc(nombreCarpeta)}</p>
                   <div class="dx-icono-filtro">
                       <i class="fas fa-search" aria-hidden="true"></i>
                       <input type="text" id="dx-icono-buscar" autocomplete="off"
                              placeholder="Filtrar iconos por nombre…" aria-label="Filtrar iconos">
                   </div>
                   <div class="dx-icono-grid" role="group" aria-label="Elige un icono">${cuadricula}</div>`,
            showCancelButton: true,
            confirmButtonText: "Guardar",
            cancelButtonText: "Cancelar",
            confirmButtonColor: "#00AFAA",
            cancelButtonColor: "#6b7280",
            reverseButtons: true,
            focusConfirm: false,
            didOpen: () => {
                const contenedor = Swal.getHtmlContainer();
                if (!contenedor) return;
                contenedor.querySelectorAll("[data-icono]").forEach(btn => {
                    btn.addEventListener("click", () => {
                        contenedor.querySelectorAll("[data-icono]").forEach(b => {
                            b.classList.remove("activa");
                            b.setAttribute("aria-pressed", "false");
                        });
                        btn.classList.add("activa");
                        btn.setAttribute("aria-pressed", "true");
                        elegido = btn.getAttribute("data-icono") || elegido;
                    });
                });

                /* Filtro de la cuadrícula. Con ~90 iconos, buscar por nombre es
                   más rápido que recorrer la lista a ojo. Se deshace el filtro
                   normalizando el texto: "electrico" encuentra "Eléctrico". */
                const filtro = contenedor.querySelector("#dx-icono-buscar");
                if (filtro) {
                    filtro.addEventListener("input", () => {
                        const q = String(filtro.value || "").toLowerCase()
                            .normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
                        contenedor.querySelectorAll(".dx-icono-opcion").forEach(btn => {
                            const nombre = String(btn.getAttribute("aria-label") || "")
                                .toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
                            const visible = !q || nombre.indexOf(q) !== -1;
                            btn.style.display = visible ? "" : "none";
                        });
                    });
                    filtro.focus();
                }
            },
            preConfirm: () => elegido
        }).then(r => (r.isConfirmed ? r.value : null));
    }

    function cambiarIcono(nombre) {
        if (!estado.permisos.puedeEditar) return;

        const rel = rutaActual() ? rutaActual() + "/" + nombre : nombre;
        const actual = estado.iconos[rel] || iconoDeCarpeta(nombre, rel);

        const elegirYGuardar = () => pedirIcono(nombre, actual).then(icono => {
            if (!icono) return;
            SPApi.setIconoCarpeta(estado.sistemaId, rel, icono)
                .then(() => {
                    estado.iconos[rel] = icono;
                    avisar("Icono de la carpeta actualizado.", "success");
                    /* Los datos no cambian, solo el icono: se repinta en el
                       sitio, sin volver a consultar SharePoint. */
                    pintarArbol();
                    pintarPanel();
                    pintarCuerpoCarpeta();
                })
                .catch(err => avisar(err.message || "No se pudo guardar el icono.", "error"));
        });

        /* Si la columna no existe se ofrece crearla. Es una columna NUEVA y
           opcional: no modifica ningún dato de la biblioteca. Crearla requiere
           permiso de administración de la lista, que en este sitio tiene el
           administrador; si el usuario no lo tiene, SharePoint responde 403 y
           se le indica que la pida. */
        if (estado.iconosDisponibles) {
            elegirYGuardar();
            return;
        }

        confirmar({
            titulo: "Falta la columna «IconoCarpeta»",
            texto: "Para recordar el icono de cada carpeta hay que añadir una columna de texto a la biblioteca. "
                + "Se crea vacía y no modifica ningún documento. ¿Crearla ahora?",
            confirmar: "Crear columna"
        }).then(ok => {
            if (!ok) return;
            SPApi.crearColumnaIcono()
                .then(() => {
                    estado.iconosDisponibles = true;
                    avisar("Columna creada. Elige el icono de la carpeta.", "success");
                    elegirYGuardar();
                })
                .catch(err => {
                    const msg = String((err && err.message) || "");
                    avisar(msg.indexOf("403") !== -1
                        ? "No tienes permisos para crear columnas. Pídesela al administrador del sitio."
                        : (msg || "No se pudo crear la columna."), "error");
                });
        });
    }

    /* ============================================================
       ARRASTRAR Y SOLTAR
       ============================================================
       Se arrastra un archivo/carpeta del listado y se suelta sobre una carpeta
       del árbol lateral o sobre un segmento del breadcrumb. Es la forma rápida
       de mover sin abrir el modal.

       DOS TIPOS DE ARRASTRE QUE NO SE PUEDEN CONFUNDIR:
         · Interno (`application/x-dx-item`): mover dentro de SharePoint.
         · Externo (archivos de Windows): subir. Lo maneja `enlazarGestion` y
           solo se activa cuando `dataTransfer.types` trae "Files".
       Sin esta distinción, soltar un archivo de Windows sobre una carpeta del
       árbol intentaría un «mover» de algo que aún no existe. */

    const TIPO_ARRASTRE = "application/x-dx-item";
    let arrastreActual = null;

    function soltarEn(destinoRel) {
        const datos = arrastreActual;
        if (!datos) return;
        /* El evento puede llegar al elemento y a su contenedor: sin esta guarda
           se lanzarían dos movimientos idénticos. */
        if (soltarEn.enCurso) return;
        soltarEn.enCurso = true;
        window.setTimeout(() => { soltarEn.enCurso = false; }, 800);

        /* `origen` es la ruta COMPLETA (carpeta + nombre). Para comparar con el
           destino hay que quedarse con la carpeta que lo contiene. */
        const partes = segmentos(datos.origen);
        partes.pop();
        const carpetaOrigen = partes.join("/");

        if (normalizar(carpetaOrigen) === normalizar(destinoRel)) {
            avisar("El elemento ya está en esa carpeta.", "info");
            soltarEn.enCurso = false;
            return;
        }
        /* Mover una carpeta dentro de sí misma (o de una descendiente) la
           haría desaparecer: SharePoint respondería con un error opaco. */
        if (datos.esCarpeta && destinoRel
            && normalizar(destinoRel).indexOf(normalizar(datos.origen) + "/") === 0) {
            avisar("No puedes mover una carpeta dentro de sí misma.", "error");
            soltarEn.enCurso = false;
            return;
        }

        const hasta = destinoRel ? destinoRel + "/" + datos.nombre : datos.nombre;
        SPApi.moverDocumento(estado.sistemaId, datos.origen, hasta, datos.esCarpeta)
            .then(() => {
                avisar('Movido a "' + nombreFinal(destinoRel) + '".', "success");
                refrescar();
            })
            .catch(err => avisar(err.message || "No se pudo mover.", "error"));
    }

    /* Prepara un elemento como destino: ilumina al pasar por encima y mueve al
       soltar. Devuelve la función para desenganchar. */
    function hacerDestino(el, rutaDe) {
        if (!el || el.getAttribute("data-dx-destino") === "1") return;
        el.setAttribute("data-dx-destino", "1");

        /* Solo se activa con un arrastre INTERNO. Si viene de Windows,
           `arrastreActual` es null y el evento sigue su curso hasta la zona de
           subida del panel. */
        const entrar = ev => {
            if (!arrastreActual) return;
            ev.preventDefault();
            ev.stopPropagation();
            if (ev.dataTransfer) ev.dataTransfer.dropEffect = "move";
            el.classList.add("dx-soltar-aqui");
        };
        const salir = () => el.classList.remove("dx-soltar-aqui");
        const soltar = ev => {
            if (!arrastreActual) return;
            ev.preventDefault();
            ev.stopPropagation();
            salir();
            soltarEn(rutaDe());
        };

        el.addEventListener("dragenter", entrar);
        el.addEventListener("dragover", entrar);
        el.addEventListener("dragleave", salir);
        el.addEventListener("drop", soltar);
    }

    /* Engancha las filas arrastrables y los destinos del panel y del árbol.
       Idempotente: se puede llamar tras cada repintado. */
    function enlazarArrastre(cont) {
        if (!estado.permisos.puedeEditar) return;

        /* --- Origen: filas y tarjetas del listado --- */
        cont.querySelectorAll("[data-dx-arrastra]").forEach(el => {
            if (el.getAttribute("data-dx-arrastre-ok") === "1") return;
            el.setAttribute("data-dx-arrastre-ok", "1");

            el.addEventListener("dragstart", ev => {
                const nombreItem = el.getAttribute("data-dx-arrastra-nombre") || "";
                if (!nombreItem) return;
                /* `origen` debe ser la ruta COMPLETA del elemento (carpeta +
                   nombre), no solo la carpeta. Guardar únicamente la carpeta
                   hacía que SharePoint recibiera
                   `getfilebyserverrelativeurl('…/Toma de muestras aceites')`
                   —la carpeta, sin el archivo— y respondiera 400. */
                const base = rutaActual();
                arrastreActual = {
                    nombre: nombreItem,
                    esCarpeta: el.getAttribute("data-dx-arrastra-carpeta") === "1",
                    origen: base ? base + "/" + nombreItem : nombreItem
                };
                el.classList.add("dx-arrastrando-item");
                try {
                    ev.dataTransfer.effectAllowed = "move";
                    ev.dataTransfer.setData(TIPO_ARRASTRE, JSON.stringify(arrastreActual));
                    /* Texto plano como respaldo: si el navegador ignora el tipo
                       propio, al menos se marca que es un arrastre interno. */
                    ev.dataTransfer.setData("text/plain", arrastreActual.nombre);
                } catch (e) { /* algunos navegadores restringen setData */ }
            });

            el.addEventListener("dragend", () => {
                el.classList.remove("dx-arrastrando-item");
                /* `drop` se dispara antes que `dragend` según la especificación,
                   pero el orden no es fiable cuando el destino es un elemento
                   fuera del arrastrado (el árbol lateral lo es). Se retrasa la
                   limpieza para no borrar los datos antes de que `soltarEn` los
                   lea; si no hubo drop, se limpian igual. */
                window.setTimeout(() => { arrastreActual = null; }, 150);
                document.querySelectorAll(".dx-soltar-aqui")
                    .forEach(n => n.classList.remove("dx-soltar-aqui"));
            });
        });

        /* --- Destino: tarjetas de carpeta del cuerpo --- */
        cont.querySelectorAll(".dx-tarjeta[data-dx-ruta]").forEach(card => {
            hacerDestino(card, () => card.getAttribute("data-dx-ruta") || "");
        });

        /* --- Destino: árbol lateral --- */
        const arbol = contenedorArbol();
        if (arbol) {
            arbol.querySelectorAll(".dx-node[data-ruta]").forEach(li => {
                const fila = li.querySelector(":scope > .dx-node-row");
                if (!fila) return;
                hacerDestino(fila, () => li.getAttribute("data-ruta") || "");
            });
        }

        /* --- Destino: segmentos del breadcrumb (subir de nivel rápido) --- */
        cont.querySelectorAll(".dx-breadcrumb [data-dx-nav]").forEach(seg => {
            hacerDestino(seg, () => seg.getAttribute("data-dx-nav") || "");
        });
    }

    function enlazarGestion(cont) {
        const nueva = cont.querySelector('[data-dx-accion="nueva-carpeta"]');
        if (nueva) nueva.addEventListener("click", pedirNuevaCarpeta);

        const subir = cont.querySelector("[data-dx-subir]");
        if (subir) {
            subir.addEventListener("change", () => {
                const archivos = Array.prototype.slice.call(subir.files || []);
                subir.value = "";
                if (archivos.length) subirArchivos(archivos);
            });
        }

        /* Drag & drop sobre el contenedor de la carpeta. */
        const cuerpo = cont.querySelector("#dx-carpeta-cuerpo");
        const zona = cuerpo || cont;

        /* Un arrastre INTERNO (mover una fila) no debe iluminar la zona de
           subida: son gestos distintos y confundirlos hace creer que se va a
           copiar un archivo. Se comprueba `dataTransfer.types`, que es lo único
           fiable durante `dragover` (los datos aún no son legibles). */
        const esExterno = ev => {
            const tipos = (ev.dataTransfer && ev.dataTransfer.types) || [];
            return Array.prototype.indexOf.call(tipos, "Files") !== -1;
        };

        if (estado.permisos.puedeEditar && zona && zona.getAttribute("data-dx-drop") !== "1") {
            zona.setAttribute("data-dx-drop", "1");
            ["dragenter", "dragover"].forEach(ev => zona.addEventListener(ev, e => {
                if (!esExterno(e)) return;
                e.preventDefault();
                zona.classList.add("dx-arrastrando");
            }));
            ["dragleave", "drop"].forEach(ev => zona.addEventListener(ev, e => {
                if (!esExterno(e)) return;
                e.preventDefault();
                if (ev === "dragleave" && zona.contains(e.relatedTarget)) return;
                zona.classList.remove("dx-arrastrando");
            }));
            zona.addEventListener("drop", e => {
                if (!esExterno(e)) return;
                const archivos = Array.prototype.slice.call((e.dataTransfer && e.dataTransfer.files) || []);
                if (archivos.length) subirArchivos(archivos);
            });
        }
    }

    function enlazarMenu(cont) {
        cont.querySelectorAll("[data-dx-menu-boton]").forEach(btn => {
            if (btn.getAttribute("data-dx-menu-enganchado") === "1") return;
            btn.setAttribute("data-dx-menu-enganchado", "1");
            btn.addEventListener("click", ev => {
                ev.preventDefault();
                ev.stopPropagation();
                const lista = btn.parentElement.querySelector(".dx-menu-lista");
                const abierto = !lista.hasAttribute("hidden");
                cont.querySelectorAll(".dx-menu-lista").forEach(l => l.setAttribute("hidden", ""));
                cont.querySelectorAll("[data-dx-menu-boton]").forEach(b => b.setAttribute("aria-expanded", "false"));
                if (!abierto) {
                    lista.removeAttribute("hidden");
                    btn.setAttribute("aria-expanded", "true");
                }
            });
        });

        cont.querySelectorAll("[data-dx-menu]").forEach(item => {
            if (item.getAttribute("data-dx-menu-enganchado") === "1") return;
            item.setAttribute("data-dx-menu-enganchado", "1");
            item.addEventListener("click", ev => {
                ev.preventDefault();
                const accion = item.getAttribute("data-dx-menu");
                const nombre = item.getAttribute("data-dx-nombre");
                const esCarpeta = item.getAttribute("data-dx-es-carpeta") === "1";
                cont.querySelectorAll(".dx-menu-lista").forEach(l => l.setAttribute("hidden", ""));
                if (accion === "renombrar") pedirRenombrar(nombre, esCarpeta);
                if (accion === "renombrar-carpeta") pedirRenombrar(nombre, true);
                if (accion === "icono") cambiarIcono(nombre);
                if (accion === "mover") pedirMover(nombre, esCarpeta);
                if (accion === "eliminar") pedirEliminar(nombre, esCarpeta);
                if (accion === "compartir") pedirCompartir(nombre, esCarpeta);
            });
        });

        /* Cerrar menús al hacer clic fuera. */
        if (!document.body.getAttribute("data-dx-menu-fuera")) {
            document.body.setAttribute("data-dx-menu-fuera", "1");
            document.addEventListener("click", () => {
                document.querySelectorAll(".dx-menu-lista").forEach(l => l.setAttribute("hidden", ""));
            });
        }
    }

    function rutaActual() {
        return estado.ruta.length ? estado.ruta[estado.ruta.length - 1].subruta : "";
    }

    function refrescar() {
        limpiarCache();
        Promise.all([cargarEstructura(), cargarIconos()])
            .then(() => { pintarArbol(); irARuta(rutaActual()); })
            .catch(() => { irARuta(rutaActual()); });
    }

    function avisar(mensaje, tipo) {
        if (window.App && typeof App.toast === "function") App.toast(mensaje, tipo || "info");
        else window.alert(mensaje);
    }

    /* ============================================================
       MODALES PROPIOS
       ============================================================
       Antes, «Mover» abría un `window.prompt()` gris del navegador —el que se
       ve en la captura del usuario— y «Renombrar» / «Nueva carpeta» /
       «Eliminar» usaban SweetAlert2 o directamente `window.confirm`. Eso daba
       cuatro experiencias distintas, ninguna con la paleta de la intranet y
       ninguna capaz de mostrar la ruta actual del elemento.

       Aquí hay UN armazón (`crearModal`) y tres diálogos construidos encima:
         · modalTexto     -> renombrar y nueva carpeta
         · modalConfirmar -> eliminar y avisos de permiso
         · modalMover     -> selector de carpeta destino en árbol

       Todos: se montan en <body> (el panel puede tener overflow), cierran con
       Escape, confirman con Enter y enfocan el primer campo al abrir.
       ============================================================ */

    let secuenciaModal = 0;
    const modalesAbiertos = [];

    const CARACTERES_INVALIDOS = /[~"#%*:<>?\/\\{|}]/;

    /* Devuelve el mensaje de error, o null si el nombre es válido. */
    function validarNombre(valor) {
        const t = String(valor == null ? "" : valor).trim();
        if (!t) return "Escribe un nombre.";
        if (CARACTERES_INVALIDOS.test(t)) return 'El nombre no puede contener ~ " # % * : < > ? / \\ { | }';
        if (t === "." || t === "..") return "Ese nombre no es válido.";
        return null;
    }

    /* Convierte una ruta relativa ("Planos/2026") en texto legible
       ("Planos › 2026") respetando los nombres de categoría de CONFIG. */
    function rutaLegible(rel) {
        if (!rel) return "Raíz del sistema";
        return segmentosConNombre(rel).map(s => s.nombre).join(" › ");
    }

    function nombreFinal(rel) {
        const partes = segmentos(rel);
        return partes.length ? partes[partes.length - 1] : "Raíz del sistema";
    }

    /* Rutas que NO pueden ser destino: la carpeta donde ya está el elemento y,
       si se mueve una carpeta, ella misma. Los descendientes se comprueban en
       `crearFilaDestino` porque todavía no se conocen. */
    function rutasBloqueadas(nombre, esCarpeta) {
        const actual = rutaActual();
        const bloq = {};
        bloq[normalizar(actual)] = "Aquí ya está";
        if (esCarpeta) {
            bloq[normalizar(actual ? actual + "/" + nombre : nombre)] = "Es la carpeta que mueves";
        }
        return bloq;
    }

    function crearModal(opciones) {
        const op = opciones || {};
        const id = op.id || ("de-modal-" + (++secuenciaModal));

        const overlay = document.createElement("div");
        overlay.className = "de-overlay";
        overlay.id = id;
        overlay.innerHTML = `
            <div class="de-modal${op.ancho === "ancho" ? " de-modal-ancho" : ""}"
                 role="dialog" aria-modal="true" aria-labelledby="${esc(id)}-titulo">
                <header class="de-modal-head">
                    <span class="de-modal-icono"><i class="fas ${esc(op.icono || "fa-folder-open")}"></i></span>
                    <div class="de-modal-titulos">
                        <h5 id="${esc(id)}-titulo">${esc(op.titulo || "")}</h5>
                        ${op.subtitulo ? `<p>${esc(op.subtitulo)}</p>` : ""}
                    </div>
                    <button type="button" class="de-modal-x" data-de-cerrar aria-label="Cerrar">
                        <i class="fas fa-times"></i>
                    </button>
                </header>
                <div class="de-modal-body">${op.cuerpo || ""}</div>
                <footer class="de-modal-foot">${op.pie || ""}</footer>
            </div>`;

        document.body.appendChild(overlay);
        modalesAbiertos.push(overlay);
        document.body.classList.add("de-con-modal");

        const caja = overlay.querySelector(".de-modal");
        const cuerpo = overlay.querySelector(".de-modal-body");

        return new Promise(resolve => {
            let resuelto = false;

            const cerrar = valor => {
                if (resuelto) return;
                resuelto = true;
                overlay.classList.remove("de-visible");
                document.removeEventListener("keydown", alTeclear, true);
                window.setTimeout(() => {
                    overlay.remove();
                    const i = modalesAbiertos.indexOf(overlay);
                    if (i !== -1) modalesAbiertos.splice(i, 1);
                    if (!modalesAbiertos.length) document.body.classList.remove("de-con-modal");
                }, 170);
                if (typeof op.alCerrar === "function") op.alCerrar(valor);
                resolve(valor);
            };

            const alTeclear = ev => {
                if (ev.key === "Escape") {
                    ev.preventDefault();
                    ev.stopPropagation();
                    cerrar(null);
                    return;
                }
                if (ev.key !== "Enter" || typeof op.alConfirmar !== "function") return;
                const activo = document.activeElement;
                /* Si el foco está en un botón, Enter ya dispara su clic: dejarlo
                   pasar aquí lo ejecutaría dos veces. */
                if (activo && /^(BUTTON|A|TEXTAREA)$/.test(activo.tagName)) return;
                /* Campos que tienen su propio Enter (la subcarpeta al vuelo del
                   modal «Mover»). Este listener va en fase de CAPTURA, así que
                   se ejecuta ANTES que el keydown del input: sin esta guarda,
                   escribir el nombre y pulsar Enter dispararía el movimiento en
                   lugar de crear la carpeta. */
                if (activo && activo.hasAttribute && activo.hasAttribute("data-de-enter-propio")) return;
                ev.preventDefault();
                op.alConfirmar();
            };

            document.addEventListener("keydown", alTeclear, true);

            overlay.querySelectorAll("[data-de-cerrar]").forEach(b => {
                b.addEventListener("click", ev => { ev.preventDefault(); cerrar(null); });
            });

            /* Solo el fondo cierra: un clic dentro del cuadro no. */
            overlay.addEventListener("mousedown", ev => {
                if (ev.target === overlay) cerrar(null);
            });

            /* Se muestra en el frame siguiente para que la transición CSS tenga
               un estado inicial del que partir. */
            window.requestAnimationFrame(() => overlay.classList.add("de-visible"));

            if (typeof op.alAbrir === "function") op.alAbrir({ overlay, caja, cuerpo, cerrar });

            const foco = cuerpo.querySelector("[data-de-foco]")
                || caja.querySelector(".de-modal-foot .de-btn-primario");
            if (foco) window.setTimeout(() => { try { foco.focus(); } catch (e) { /* sin foco */ } }, 70);
        });
    }

    /* Diálogo de un solo campo. Devuelve el texto, o null si se cancela. */
    function modalTexto(opciones) {
        const op = opciones || {};
        let confirmarRef = null;

        return crearModal({
            icono: op.icono || "fa-pen",
            titulo: op.titulo || "",
            subtitulo: op.subtitulo || "",
            cuerpo: `
                <label class="de-campo">
                    <span>${esc(op.etiqueta || "Nombre")}</span>
                    <input type="text" data-de-foco data-de-valor autocomplete="off"
                           value="${esc(op.valor || "")}" placeholder="${esc(op.placeholder || "")}">
                </label>
                <p class="de-error" data-de-error hidden></p>`,
            pie: `
                <button type="button" class="de-btn de-btn-sec" data-de-cerrar>Cancelar</button>
                <button type="button" class="de-btn de-btn-primario" data-de-ok>
                    <i class="fas ${esc(op.iconoBoton || "fa-check")}"></i> ${esc(op.confirmar || "Aceptar")}
                </button>`,
            alConfirmar: () => { if (confirmarRef) confirmarRef(); },
            alAbrir: ({ caja, cuerpo, cerrar }) => {
                const campo = cuerpo.querySelector("[data-de-valor]");
                const cajaError = cuerpo.querySelector("[data-de-error]");
                const boton = caja.querySelector("[data-de-ok]");
                if (!campo) return;

                const confirmar = () => {
                    const valor = String(campo.value || "").trim();
                    const fallo = typeof op.validar === "function" ? op.validar(valor) : validarNombre(valor);
                    if (fallo) {
                        cajaError.textContent = fallo;
                        cajaError.hidden = false;
                        campo.focus();
                        return;
                    }
                    cerrar(valor);
                };
                confirmarRef = confirmar;

                if (boton) boton.addEventListener("click", confirmar);
                campo.addEventListener("input", () => { cajaError.hidden = true; });

                /* Al renombrar un archivo se selecciona el nombre SIN la
                   extensión: es lo que se suele querer cambiar, y así no se
                   pierde el ".pdf" por descuido. */
                if (op.seleccion === "nombre") {
                    const punto = campo.value.lastIndexOf(".");
                    const fin = punto > 0 ? punto : campo.value.length;
                    try { campo.setSelectionRange(0, fin); } catch (e) { /* sin selección */ }
                } else {
                    try { campo.select(); } catch (e) { /* sin selección */ }
                }
            }
        });
    }

    /* Confirmación. Devuelve true/false. */
    function modalConfirmar(opciones) {
        const op = opciones || {};
        let confirmarRef = null;
        return crearModal({
            icono: op.icono || (op.peligro ? "fa-trash-alt" : "fa-question-circle"),
            titulo: op.titulo || "",
            subtitulo: op.subtitulo || "",
            cuerpo: `<p class="de-texto">${op.textoHtml || esc(op.texto || "")}</p>`,
            pie: `
                <button type="button" class="de-btn de-btn-sec" data-de-cerrar>Cancelar</button>
                <button type="button" class="de-btn ${op.peligro ? "de-btn-peligro" : "de-btn-primario"}" data-de-ok>
                    ${esc(op.confirmar || "Confirmar")}
                </button>`,
            alConfirmar: () => {
                /* Se resuelve dentro de `alAbrir`, que sí tiene la referencia
                   directa al diálogo: buscar por selector global podía acertar
                   en OTRO modal si había dos abiertos. */
                if (confirmarRef) confirmarRef();
            },
            alAbrir: ({ caja, cerrar }) => {
                const b = caja.querySelector("[data-de-ok]");
                const confirmar = () => cerrar(true);
                confirmarRef = confirmar;
                if (b) b.addEventListener("click", confirmar);
            }
        }).then(v => v === true);
    }

    /* Compatibilidad: el resto del módulo sigue llamando a estas dos. */
    function pedirTexto(opciones) {
        return modalTexto(opciones);
    }

    function confirmar(opciones) {
        return modalConfirmar(opciones);
    }

    /* ============================================================
       MODAL «MOVER A…»
       ============================================================
       Árbol navegable de carpetas reales. La raíz del sistema es un destino
       válido y las subcarpetas se piden a SharePoint solo al expandirlas: en
       una biblioteca con cientos de carpetas, recorrerla entera antes de
       mostrar el diálogo lo haría inusable. */

    function modalMover(nombre, esCarpeta) {
        if (!estado.permisos.puedeEditar) return Promise.resolve(false);

        const actual = rutaActual();
        const origenRel = actual ? actual + "/" + nombre : nombre;
        const bloqueadas = rutasBloqueadas(nombre, esCarpeta);
        const prefijoProhibido = esCarpeta ? normalizar(origenRel) : "";

        let destino = "";
        let confirmarRef = null;

        return crearModal({
            id: "de-modal-mover",
            ancho: "ancho",
            icono: esCarpeta ? "fa-folder" : iconoDeArchivo(nombre),
            titulo: "Mover a…",
            subtitulo: nombre,
            cuerpo: `
                <p class="de-mover-ubicacion">
                    <i class="fas fa-location-arrow" aria-hidden="true"></i>
                    Ubicación actual: <strong>${esc(rutaLegible(actual))}</strong>
                </p>
                <div class="de-buscador">
                    <i class="fas fa-search" aria-hidden="true"></i>
                    <input type="text" data-de-foco data-de-filtro autocomplete="off"
                           placeholder="Buscar carpeta de destino…" aria-label="Buscar carpeta">
                </div>
                <div class="de-mover-barra">
                    <span class="de-mover-etiqueta">Carpetas del sistema</span>
                    <button type="button" class="de-btn de-btn-mini" data-de-nueva-toggle>
                        <i class="fas fa-folder-plus"></i> Nueva carpeta aquí
                    </button>
                </div>
                <div class="de-nueva-sub" data-de-nueva hidden>
                    <input type="text" data-de-nueva-campo data-de-enter-propio autocomplete="off"
                           placeholder="Nombre de la nueva carpeta">
                    <button type="button" class="de-btn de-btn-primario de-btn-mini" data-de-nueva-ok>
                        Crear
                    </button>
                    <button type="button" class="de-btn de-btn-sec de-btn-mini" data-de-nueva-cancelar>
                        Cancelar
                    </button>
                </div>
                <div class="de-arbol-destino" data-de-arbol role="tree"
                     aria-label="Carpetas de destino"></div>
                <p class="de-error" data-de-error hidden></p>`,
            pie: `
                <span class="de-destino" data-de-destino>
                    <i class="fas fa-folder" aria-hidden="true"></i>
                    Destino: <strong>Raíz del sistema</strong>
                </span>
                <button type="button" class="de-btn de-btn-sec" data-de-cerrar>Cancelar</button>
                <button type="button" class="de-btn de-btn-primario" data-de-ok>
                    <i class="fas fa-arrow-right"></i> Mover aquí
                </button>`,
            alConfirmar: () => { if (confirmarRef) confirmarRef(); },
            alAbrir: ({ caja, cuerpo, cerrar }) => {
                const arbol = cuerpo.querySelector("[data-de-arbol]");
                const cajaError = cuerpo.querySelector("[data-de-error]");
                const filtro = cuerpo.querySelector("[data-de-filtro]");
                const etiquetaDestino = caja.querySelector("[data-de-destino]");
                const botonOk = caja.querySelector("[data-de-ok]");
                const cajaNueva = cuerpo.querySelector("[data-de-nueva]");
                const campoNueva = cuerpo.querySelector("[data-de-nueva-campo]");

                const mostrarError = texto => {
                    if (!cajaError) return;
                    cajaError.textContent = texto || "";
                    cajaError.hidden = !texto;
                };

                /* --- Construcción de nodos --- */
                const crearFilaDestino = (etiqueta, ruta, icono, conCaret) => {
                    const nodo = document.createElement("div");
                    nodo.className = "de-nodo";
                    nodo.dataset.ruta = ruta;
                    nodo.setAttribute("role", "treeitem");

                    let motivo = bloqueadas[normalizar(ruta)] || "";
                    /* Una carpeta no puede moverse dentro de sí misma ni de sus
                       descendientes: el movimiento crearía un ciclo. */
                    if (!motivo && prefijoProhibido
                        && normalizar(ruta).indexOf(prefijoProhibido + "/") === 0) {
                        motivo = "Está dentro de la carpeta que mueves";
                    }

                    nodo.innerHTML = `
                        <div class="de-nodo-fila${motivo ? " de-nodo-bloq" : ""}">
                            ${conCaret
                                ? `<button type="button" class="de-caret" aria-expanded="false"
                                           aria-label="Expandir ${esc(etiqueta)}">
                                       <i class="fas fa-chevron-right"></i>
                                   </button>`
                                : `<span class="de-caret-hueco" aria-hidden="true"></span>`}
                            <i class="fas ${esc(icono)} de-nodo-icono" aria-hidden="true"></i>
                            <span class="de-nodo-texto">${esc(etiqueta)}</span>
                            ${motivo ? `<span class="de-nodo-nota">${esc(motivo)}</span>` : ""}
                        </div>
                        <div class="de-subarbol" hidden></div>`;

                    const fila = nodo.querySelector(".de-nodo-fila");
                    const caret = nodo.querySelector(".de-caret");

                    if (caret) {
                        caret.addEventListener("click", ev => {
                            ev.preventDefault();
                            ev.stopPropagation();
                            if (nodo.classList.contains("abierto")) cerrarNodo(nodo);
                            else abrirNodo(nodo);
                        });
                    }
                    if (!motivo) {
                        fila.addEventListener("click", () => seleccionar(ruta, etiqueta));
                    }
                    return nodo;
                };

                const cargarHijos = nodo => {
                    const ruta = nodo.dataset.ruta || "";
                    const sub = nodo.querySelector(":scope > .de-subarbol");
                    if (!sub) return Promise.resolve();
                    if (sub.dataset.cargado === "1") return Promise.resolve();

                    sub.innerHTML = `<p class="de-cargando"><i class="fas fa-circle-notch fa-spin"></i> Cargando…</p>`;
                    return carpetasDe(estado.sistemaId, ruta)
                        .then(lista => {
                            sub.innerHTML = "";
                            if (!lista || !lista.length) {
                                sub.innerHTML = `<p class="de-sin-sub">Sin subcarpetas</p>`;
                            } else {
                                lista.forEach(h => sub.appendChild(crearFilaDestino(
                                    h.nombre, h.subruta, iconoDeCarpeta(h.nombre, h.subruta), true
                                )));
                            }
                            sub.dataset.cargado = "1";
                            if (filtro && filtro.value.trim()) filtrar(filtro.value);
                        })
                        .catch(() => {
                            sub.innerHTML = `<p class="de-sin-sub">No se pudieron leer las subcarpetas</p>`;
                        });
                };

                const abrirNodo = nodo => {
                    const sub = nodo.querySelector(":scope > .de-subarbol");
                    if (!sub) return Promise.resolve();
                    sub.hidden = false;
                    nodo.classList.add("abierto");
                    const caret = nodo.querySelector(":scope > .de-nodo-fila > .de-caret");
                    if (caret) caret.setAttribute("aria-expanded", "true");
                    return cargarHijos(nodo);
                };

                const cerrarNodo = nodo => {
                    const sub = nodo.querySelector(":scope > .de-subarbol");
                    if (sub) sub.hidden = true;
                    nodo.classList.remove("abierto");
                    const caret = nodo.querySelector(":scope > .de-nodo-fila > .de-caret");
                    if (caret) caret.setAttribute("aria-expanded", "false");
                };

                const nodoDe = ruta => Array.prototype.find.call(
                    arbol.querySelectorAll(".de-nodo"),
                    n => n.dataset.ruta === ruta
                );

                /* --- Selección --- */
                const actualizarPie = () => {
                    if (etiquetaDestino) {
                        etiquetaDestino.innerHTML = `<i class="fas fa-folder" aria-hidden="true"></i> `
                            + `Destino: <strong>${esc(rutaLegible(destino))}</strong>`;
                    }
                    if (botonOk) botonOk.disabled = normalizar(destino) === normalizar(actual);
                };

                const seleccionar = (ruta, etiqueta) => {
                    destino = ruta || "";
                    arbol.querySelectorAll(".de-nodo-fila.seleccionado")
                        .forEach(f => f.classList.remove("seleccionado"));
                    const nodo = nodoDe(destino);
                    if (nodo) {
                        const fila = nodo.querySelector(":scope > .de-nodo-fila");
                        if (fila) fila.classList.add("seleccionado");
                    }
                    mostrarError("");
                    actualizarPie();
                    /* Marca accesible: el lector de pantalla anuncia el destino
                       aunque el texto esté en el pie. Se usa aria-label y no
                       aria-activedescendant porque las rutas contienen barras y
                       espacios, que no son válidos como id. */
                    arbol.setAttribute("aria-label", "Carpetas de destino. Seleccionada: " + rutaLegible(destino));
                    return etiqueta;
                };

                /* --- Filtro --- */
                const filtrar = texto => {
                    const buscar = normalizar(texto);
                    const visitar = nodo => {
                        const textoNodo = nodo.querySelector(":scope > .de-nodo-fila .de-nodo-texto");
                        const propio = !buscar
                            || normalizar(textoNodo ? textoNodo.textContent : "").indexOf(buscar) !== -1;
                        const hijos = Array.prototype.slice.call(
                            nodo.querySelectorAll(":scope > .de-subarbol > .de-nodo")
                        );
                        const algunHijo = hijos.map(visitar).some(Boolean);
                        const visible = propio || algunHijo;
                        nodo.hidden = buscar ? !visible : false;
                        if (buscar && algunHijo) {
                            const sub = nodo.querySelector(":scope > .de-subarbol");
                            if (sub) sub.hidden = false;
                        }
                        return visible;
                    };
                    Array.prototype.forEach.call(arbol.children, visitar);
                };

                /* --- Crear subcarpeta al vuelo --- */
                const cerrarCajaNueva = () => {
                    if (cajaNueva) cajaNueva.hidden = true;
                    if (campoNueva) campoNueva.value = "";
                };

                const crearSubcarpeta = () => {
                    const nombreNuevo = String((campoNueva && campoNueva.value) || "").trim();
                    const fallo = validarNombre(nombreNuevo);
                    if (fallo) { mostrarError(fallo); return; }

                    mostrarError("");
                    const boton = cuerpo.querySelector("[data-de-nueva-ok]");
                    if (boton) boton.disabled = true;

                    SPApi.crearCarpetaDocumentos(estado.sistemaId, destino, nombreNuevo)
                        .then(() => {
                            const rutaNueva = destino ? destino + "/" + nombreNuevo : nombreNuevo;
                            /* El cache guarda las subcarpetas del padre: sin
                               borrarlo, la nueva no aparecería al recargar. */
                            delete estado.cacheCarpetas[clave(estado.sistemaId, destino)];

                            const padre = nodoDe(destino);
                            if (padre) {
                                const sub = padre.querySelector(":scope > .de-subarbol");
                                if (sub) { sub.dataset.cargado = "0"; sub.innerHTML = ""; }
                                abrirNodo(padre).then(() => seleccionar(rutaNueva, nombreNuevo));
                            } else {
                                seleccionar(rutaNueva, nombreNuevo);
                            }
                            cerrarCajaNueva();
                            avisar("Carpeta «" + nombreNuevo + "» creada.", "success");
                        })
                        .catch(err => mostrarError(err.message || "No se pudo crear la carpeta."))
                        .then(() => { if (boton) boton.disabled = false; });
                };

                const toggleNueva = cuerpo.querySelector("[data-de-nueva-toggle]");
                if (toggleNueva) {
                    toggleNueva.addEventListener("click", () => {
                        if (!cajaNueva) return;
                        cajaNueva.hidden = !cajaNueva.hidden;
                        if (!cajaNueva.hidden && campoNueva) { campoNueva.value = ""; campoNueva.focus(); }
                    });
                }
                const btnNuevaOk = cuerpo.querySelector("[data-de-nueva-ok]");
                if (btnNuevaOk) btnNuevaOk.addEventListener("click", ev => { ev.preventDefault(); crearSubcarpeta(); });
                const btnNuevaNo = cuerpo.querySelector("[data-de-nueva-cancelar]");
                if (btnNuevaNo) btnNuevaNo.addEventListener("click", ev => { ev.preventDefault(); cerrarCajaNueva(); });
                if (campoNueva) {
                    campoNueva.addEventListener("keydown", ev => {
                        if (ev.key !== "Enter") return;
                        ev.preventDefault();
                        ev.stopPropagation();
                        crearSubcarpeta();
                    });
                }

                /* --- Árbol inicial: raíz del sistema + categorías --- */
                const raiz = crearFilaDestino("Raíz del sistema", "", "fa-server", true);
                raiz.id = "raiz";
                arbol.appendChild(raiz);
                abrirNodo(raiz);

                /* --- Filtro en vivo --- */
                if (filtro) {
                    filtro.addEventListener("input", () => filtrar(filtro.value));
                }

                /* --- Ejecutar el movimiento --- */
                const mover = () => {
                    if (normalizar(destino) === normalizar(actual)) {
                        mostrarError("El elemento ya está en esa carpeta.");
                        return;
                    }
                    const hasta = destino ? destino + "/" + nombre : nombre;

                    botonOk.disabled = true;
                    botonOk.innerHTML = `<i class="fas fa-circle-notch fa-spin"></i> Moviendo…`;

                    SPApi.moverDocumento(estado.sistemaId, origenRel, hasta, esCarpeta)
                        .then(() => {
                            cerrar(true);
                            avisar('Movido a "' + nombreFinal(destino) + '".', "success");
                            refrescar();
                        })
                        .catch(err => {
                            botonOk.disabled = false;
                            botonOk.innerHTML = `<i class="fas fa-arrow-right"></i> Mover aquí`;
                            mostrarError(err.message || "No se pudo mover.");
                        });
                };
                confirmarRef = mover;
                if (botonOk) botonOk.addEventListener("click", mover);

                actualizarPie();
            }
        }).then(v => v === true);
    }

    function pedirNuevaCarpeta() {
        if (!estado.permisos.puedeEditar) return;
        modalTexto({
            icono: "fa-folder-plus",
            titulo: "Nueva carpeta",
            subtitulo: rutaLegible(rutaActual()),
            etiqueta: "Nombre de la carpeta",
            placeholder: "Ej.: Planos de detalle",
            confirmar: "Crear carpeta",
            iconoBoton: "fa-folder-plus"
        })
            .then(nombre => {
                if (!nombre) return;
                const rel = rutaActual() ? rutaActual() + "/" + nombre : nombre;
                return SPApi.crearCarpetaDocumentos(estado.sistemaId, rutaActual(), nombre)
                    .then(() => {
                        avisar("Carpeta «" + nombre + "» creada.", "success");
                        /* Se pregunta el icono justo después de crear: es el
                           momento en que el usuario tiene la carpeta en mente.
                           Si cancela, queda el icono deducido del nombre. */
                        return pedirIcono(nombre, iconoDeCarpeta(nombre, rel)).then(icono => {
                            if (!icono) return null;
                            return SPApi.setIconoCarpeta(estado.sistemaId, rel, icono)
                                .then(() => { estado.iconos[rel] = icono; })
                                .catch(() => { /* sin columna: se usa el deducido */ });
                        });
                    })
                    .then(() => refrescar())
                    .catch(err => avisar(err.message || "No se pudo crear la carpeta.", "error"));
            });
    }

    function pedirRenombrar(nombre, esCarpeta) {
        if (!estado.permisos.puedeEditar) return;

        /* Renombrar una CARPETA usa el nombre de la carpeta completa, no el
           ítem de archivo: son operaciones distintas en SharePoint. */
        if (esCarpeta) {
            modalTexto({
                icono: "fa-folder",
                titulo: "Renombrar carpeta",
                subtitulo: rutaLegible(rutaActual()),
                etiqueta: "Nuevo nombre",
                valor: nombre,
                confirmar: "Renombrar"
            })
                .then(nuevo => {
                    if (!nuevo || nuevo === nombre) return;
                    return SPApi.renombrarCarpetaDocumentos(estado.sistemaId, rutaActual(), nombre, nuevo)
                        .then(() => { avisar("Carpeta renombrada.", "success"); refrescar(); })
                        .catch(err => avisar(err.message || "No se pudo renombrar la carpeta.", "error"));
                });
            return;
        }

        modalTexto({
            icono: iconoDeArchivo(nombre),
            titulo: "Renombrar archivo",
            subtitulo: rutaLegible(rutaActual()),
            etiqueta: "Nuevo nombre (conserva la extensión)",
            valor: nombre,
            seleccion: "nombre",
            confirmar: "Renombrar"
        })
            .then(nuevo => {
                if (!nuevo || nuevo === nombre) return;
                return SPApi.renombrarDocumento(estado.sistemaId, rutaActual(), nombre, nuevo)
                    .then(() => { avisar("Documento renombrado.", "success"); refrescar(); })
                    .catch(err => avisar(err.message || "No se pudo renombrar.", "error"));
            });
    }

    function pedirMover(nombre, esCarpeta) {
        modalMover(nombre, esCarpeta);
    }

    /* ============================================================
       COMPARTIR VÍNCULO
       ============================================================
       Genera el VÍNCULO ORGANIZACIONAL REAL desde la propia intranet, con el
       endpoint que usa el propio botón «Compartir» de la biblioteca
       (`Lists/GetItemById/ShareLink`), y lo copia al portapapeles.

       Qué se investigó en la biblioteca real (con la sesión del usuario, sin
       tocar políticas del tenant):
         · El botón nativo «Compartir» NO usa Graph: usa
           `_api/web/Lists(@a1)/GetItemById(@a2)/ShareLink` con
           `settings: { linkKind: 6, scope: 2, role: 1 }`
           (organización, solo lectura) y el grupo de la organización en
           `peoplePickerInput`.
         · Ese endpoint responde 200 con la sesión del usuario: funciona sin
           registrar ninguna aplicación en Entra ID.
         · El 403 de `v2.0/drives/…/createLink` («OAuth only flow…») es de la
           VÍA GRAPH (exige una app de Entra ID), no de la política del tenant:
           el tenant sí admite vínculos organizacionales de lectura.
         · La respuesta trae el vínculo en `linkDetails.Url`, con formato
           `/:w:/s/<sitio>/<token>`: es un identificador de uso compartido real,
           NO la URL directa del documento.

       Antes se abría el diálogo nativo de SharePoint en un iframe, pero
       SharePoint registra manejadores `unload` en su marco y el navegador los
       bloquea («Permissions policy violation: unload is not allowed in this
       document»): «Copiar vínculo» no completaba. Ahora no hace falta el
       iframe: el vínculo se genera por REST y se copia con un clic real del
       usuario (obligatorio: el portapapeles exige activación del usuario).

       Si ya existe un vínculo organizacional de solo lectura, se REUTILIZA:
       no se generan duplicados. */
    function pedirCompartir(nombre, esCarpeta) {
        /* La subruta que se envía NO es siempre la carpeta actual:
           - un ARCHIVO vive DENTRO de la carpeta actual → subruta = actual;
           - una CARPETA está DENTRO de la carpeta actual → subruta = actual + nombre.
           En `obtenerItemId` la carpeta se busca por `FileDirRef` (la ruta de
           la carpeta PADRE) y el archivo por `FileLeafRef` + `FileDirRef` de su
           carpeta padre. */
        const subruta = esCarpeta
            ? (rutaActual() ? rutaActual() + "/" + nombre : nombre)
            : rutaActual();

        if (!window.SPApi || typeof SPApi.vinculoCompartido !== "function") {
            modalCompartir(nombre, esCarpeta, "");
            return;
        }

        /* Se genera (o se reutiliza) el VÍNCULO ORGANIZACIONAL REAL con el
           endpoint que usa el propio diálogo nativo de SharePoint
           (`Lists/GetItemById/ShareLink`). La respuesta trae la URL del
           vínculo en formato `/:w:/s/…`: no es la URL directa del documento,
           es un identificador de uso compartido de verdad, con alcance de
           organización y permiso de solo lectura. */
        SPApi.vinculoCompartido(estado.sistemaId, subruta, nombre, esCarpeta)
            .then(info => {
                if (!info || !info.vinculo) {
                    modalCompartir(nombre, esCarpeta, "", "SharePoint no devolvió un vínculo de uso compartido.");
                    return;
                }
                /* El modal se abre con el vínculo YA generado. La copia no se
                   hace aquí sino con un clic del usuario en «Copiar vínculo»:
                   `navigator.clipboard.writeText` exige que el documento esté
                   bajo activación del usuario, y esa activación se pierde
                   cuando la promesa REST se resuelve (las llamadas tardan más
                   que la ventana de activación del navegador). */
                modalCompartir(nombre, esCarpeta, info.vinculo, "", false, info);
            })
            .catch(err => {
                modalCompartir(nombre, esCarpeta, "", (err && err.message) || "No se pudo generar el vínculo.");
            });
    }

    /* Copia un texto al portapapeles. Devuelve una promesa booleana.
       Se usa la API asíncrona cuando está disponible y, si el navegador la
       bloquea (permiso del usuario), se recurre al portapapeles heredado. */
    function copiarTexto(texto) {
        const valor = String(texto || "");
        if (!valor) return Promise.resolve(false);
        if (navigator.clipboard && navigator.clipboard.writeText) {
            return navigator.clipboard.writeText(valor)
                .then(() => true)
                .catch(() => copiarTextoLegado(valor));
        }
        return Promise.resolve(copiarTextoLegado(valor));
    }

    function copiarTextoLegado(valor) {
        try {
            const campo = document.createElement("textarea");
            campo.value = valor;
            campo.setAttribute("readonly", "readonly");
            campo.style.position = "fixed";
            campo.style.opacity = "0";
            campo.style.pointerEvents = "none";
            document.body.appendChild(campo);
            campo.select();
            const ok = document.execCommand("copy");
            document.body.removeChild(campo);
            return !!ok;
        } catch (e) {
            return false;
        }
    }

    /* Modal breve de respaldo: se usa solo cuando no se puede abrir la
       pestaña nativa. Muestra el elemento, las personas, el permiso y el
       enlace para abrir el diálogo nativo a mano. */
    function modalCompartir(nombre, esCarpeta, urlResuelta, error, copiado, info) {
        const icono = esCarpeta ? "fa-folder" : (nombre ? iconoDeArchivo(nombre) : "fa-share-alt");
        const reutilizado = info && info.reutilizado;

        return crearModal({
            id: "de-modal-compartir",
            icono: icono,
            titulo: "Compartir vínculo",
            subtitulo: "",
            cuerpo: `
                ${nombre ? `
                <div class="de-compartir-elemento">
                    <i class="fas ${icono}" aria-hidden="true"></i>
                    <span class="de-compartir-nombre">${esc(nombre)}</span>
                </div>` : ""}
                ${error ? `
                <p class="de-compartir-nota de-compartir-error">
                    <i class="fas fa-exclamation-triangle" aria-hidden="true"></i>
                    ${esc(error)}
                </p>` : ""}
                <div class="de-compartir-linea">
                    <i class="fas fa-users" aria-hidden="true"></i>
                    <span>Personas de Glencore</span>
                </div>
                <div class="de-compartir-linea">
                    <i class="fas fa-eye" aria-hidden="true"></i>
                    <span>Puede ver · Solo lectura</span>
                </div>
                ${copiado ? `
                <p class="de-compartir-nota de-compartir-ok">
                    <i class="fas fa-check-circle" aria-hidden="true"></i>
                    Vínculo copiado al portapapeles
                </p>` : ""}
                ${!copiado && !error && urlResuelta ? `
                <p class="de-compartir-nota">
                    Copia el vínculo con el botón para usarlo en otros documentos.
                </p>` : ""}
                ${urlResuelta ? `
                    <a class="de-compartir-enlace" href="${esc(urlResuelta)}" target="_blank" rel="noopener">
                        <i class="fas fa-external-link-alt" aria-hidden="true"></i>
                        Abrir en SharePoint
                    </a>` : ""}`,
            pie: `
                ${urlResuelta ? `
                <button type="button" class="de-btn de-btn-sec" data-de-cerrar>Cancelar</button>
                <button type="button" class="de-btn de-btn-primario" data-de-copiar="${esc(urlResuelta)}">
                    <i class="fas fa-copy"></i> Copiar vínculo
                </button>` : `
                <button type="button" class="de-btn de-btn-primario" data-de-cerrar>Entendido</button>`}
                ${reutilizado && urlResuelta ? `<span class="de-compartir-reutilizado">Vínculo ya existente</span>` : ""}`,
            /* El botón «Copiar vínculo» se enlaza con `alAbrir` para que la
               copia ocurra DENTRO del clic del usuario: es lo que permite
               que el navegador conceda el permiso al portapapeles. */
            alAbrir: ({ overlay, cuerpo }) => {
                /* El botón vive en el PIE del modal, no en el cuerpo. */
                const btn = overlay.querySelector("[data-de-copiar]");
                if (!btn) return;
                btn.addEventListener("click", ev => {
                    ev.preventDefault();
                    const valor = btn.getAttribute("data-de-copiar") || "";
                    copiarTexto(valor).then(ok => {
                        if (!ok) {
                            avisar("El navegador no permitió copiar. Copia el enlace manualmente.", "error");
                            return;
                        }
                        btn.innerHTML = '<i class="fas fa-check"></i> Vínculo copiado';
                        btn.disabled = true;
                        const nota = cuerpo.querySelector(".de-compartir-nota");
                        if (nota) {
                            nota.classList.add("de-compartir-ok");
                            nota.innerHTML = '<i class="fas fa-check-circle" aria-hidden="true"></i> Vínculo copiado al portapapeles';
                        }
                    });
                });
            }
        });
    }

    function pedirEliminar(nombre, esCarpeta) {
        if (!estado.permisos.puedeEliminar) return;
        modalConfirmar({
            icono: "fa-trash-alt",
            titulo: "¿Eliminar " + (esCarpeta ? "la carpeta" : "el documento") + "?",
            subtitulo: nombre,
            textoHtml: `<strong>${esc(nombre)}</strong> se enviará a la papelera de reciclaje. `
                + `Podrás restaurarlo desde SharePoint.`,
            confirmar: "Eliminar",
            peligro: true
        }).then(ok => {
            if (!ok) return;
            return SPApi.eliminarDocumento(estado.sistemaId, rutaActual(), nombre, esCarpeta)
                .then(() => { avisar("Enviado a la papelera de reciclaje.", "success"); refrescar(); })
                .catch(err => avisar(err.message || "No se pudo eliminar.", "error"));
        });
    }

    function subirArchivos(archivos) {
        if (!estado.permisos.puedeEditar) return;
        const ruta = rutaActual();
        const total = archivos.length;
        let hechos = 0;
        let fallos = 0;

        const progreso = document.createElement("div");
        progreso.className = "dx-progreso";
        progreso.innerHTML = `<div class="dx-progreso-barra"><span style="width:0%"></span></div>
                               <p class="dx-progreso-texto">Preparando…</p>`;
        const cuerpo = $("dx-carpeta-cuerpo");
        if (cuerpo) cuerpo.parentNode.insertBefore(progreso, cuerpo);

        const barra = progreso.querySelector("span");
        const texto = progreso.querySelector(".dx-progreso-texto");

        const siguiente = i => {
            if (i >= total) {
                progreso.remove();
                if (fallos) avisar(hechos + " de " + total + " archivo(s) subido(s). " + fallos + " con error.", "error");
                else avisar(hechos === 1 ? "Archivo subido." : hechos + " archivos subidos.", "success");
                refrescar();
                return;
            }
            const archivo = archivos[i];
            texto.textContent = "Subiendo " + archivo.name + " (" + (i + 1) + " de " + total + ")…";
            SPApi.subirDocumento(estado.sistemaId, ruta, archivo, pct => {
                const global = ((i + pct / 100) / total) * 100;
                barra.style.width = global.toFixed(1) + "%";
            })
                .then(() => { hechos++; })
                .catch(err => { fallos++; avisar(archivo.name + ": " + (err.message || "error al subir"), "error"); })
                .then(() => siguiente(i + 1));
        };
        siguiente(0);
    }

    /* ============================================================
       API PÚBLICA
       ============================================================ */

    function init(opciones) {
        const op = opciones || {};
        const arbol = contenedorArbol();
        const sistema = op.sistema
            || (arbol && arbol.getAttribute("data-sistema"))
            || (arbol && arbol.getAttribute("data-doc-sistema"))
            || "bombeo";

        /* IDEMPOTENTE. La página llama a `init` en su DOMContentLoaded y el
           arranque de app.js puede volver a pedirlo; sin esta guarda se
           lanzarían dos veces las mismas consultas a /Folders. */
        if (estado.montado && estado.sistemaId === sistema) return Promise.resolve(estado);

        estado.sistemaId = sistema;
        estado.ruta = [];
        estado.seq = 0;
        estado.montado = true;
        limpiarCache();

        if (!puedeConsultar()) {
            pintarArbol();
            avisoArbol("SharePoint no está disponible en este entorno.");
            const cont = contenedorContenido();
            if (cont) cont.innerHTML = estadoVacio("fa-plug", "SharePoint no disponible", "Abre la intranet desde el sitio corporativo para consultar la documentación.");
            return Promise.resolve();
        }

        /* El panel se pinta primero sin red: breadcrumb, título y estructura
           vacía. La red llega después y rellena árbol, tarjetas y archivos. */
        pintarPanel();
        diferirHastaVisible(sistema);

        return Promise.all([
            cargarEstructura(),
            cargarIconos(),
            SPApi.getPermisosBiblioteca()
        ]).then(([estructura, , permisos]) => {
            estado.permisos = permisos || estado.permisos;
            estado.compartir = !!estado.permisos.puedeCompartir;
            pintarArbol();
            if (!estructura.length) avisoArbol("Esta carpeta aún no tiene subcarpetas.");
            /* Si se llegó desde el buscador global con `?dx-carpeta=…`, se abre
               esa carpeta directamente. El buscador global solo enlaza a la
               vista del sistema, nunca a la ruta de la galería. */
            irARuta(carpetaInicial());
            return estado;
        }).catch(err => {
            pintarArbol();
            const [icono, titulo, texto] = estadoDesdeError(err);
            avisoArbol(titulo + ": " + texto);
            const cont = contenedorContenido();
            if (cont) cont.innerHTML = estadoVacio(icono, titulo, texto);
        });
    }

    /* ---------- Arranque de la carpeta ----------
       El buscador global enlaza a la vista del sistema con `?dx-carpeta=<ruta
       relativa>`. Así el usuario cae en la carpeta del documento en lugar de la
       raíz. Si el parámetro falta o la carpeta ya no existe, se abre la raíz y
       `irARuta` muestra su estado vacío sin romper la página. */
    function carpetaInicial() {
        let crudo = "";
        try {
            crudo = new URLSearchParams(window.location.search).get("dx-carpeta") || "";
        } catch (error) {
            crudo = "";
        }
        return String(crudo).replace(/^\/+|\/+$/g, "");
    }

    /* ---------- Páginas con pestañas ----------
       `Bombeo.aspx` arranca en la pestaña «Disponibilidad» y el panel de
       documentos está `display:none`. Cargar el árbol y las carpetas en ese
       momento gasta dos consultas REST que nadie está viendo.

       Esta función deja el panel PINTADO (breadcrumb + título, sin red) y
       difiere la lectura de datos a la primera vez que el panel se hace
       visible. En las páginas sin pestañas el panel ya es visible, así que
       carga de inmediato y el comportamiento es el de siempre. */
    function diferirHastaVisible(sistemaId) {
        const panel = document.querySelector('.sistema-panel[data-panel="documentos"]');
        if (!panel) return;
        if (panel.style.display !== "none") return;

        let intervalo = null;
        const comprobar = () => {
            if (panel.style.display === "none") return false;
            window.clearInterval(intervalo);
            if (window.SPApi && SPApi.puedeConsultar && SPApi.puedeConsultar()) {
                cargarEstructura()
                    .then(() => { pintarArbol(); irARuta(rutaActual()); })
                    .catch(() => irARuta(rutaActual()));
            }
            return true;
        };
        intervalo = window.setInterval(comprobar, 250);
        /* Tope de seguridad para no sondear indefinidamente una pestaña que
           nadie abre. */
        window.setTimeout(() => window.clearInterval(intervalo), 120000);
    }

    window.DocExplorer = {
        init,
        irARuta,
        refrescar,
        estado,
        /* Utilidades expuestas para reutilizarlas fuera de este módulo (la
           vista global de Documental.aspx las necesita para pintar badges). */
        iconoDeCarpeta,
        iconoDeArchivo,
        urlDescarga,
        formatoTamano,
        formatoFecha,
        normalizar,
        esCarpetaVisible
    };
})();
