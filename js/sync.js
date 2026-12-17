/* ==================== SINCRONIZACIÓN EN VIVO DEL SISTEMA DE BOMBEO ====================
   Mantiene la vista al día sin recargar la página: consulta SharePoint cada
   `CONFIG.sync.intervaloMs` y aplica SOLO los componentes afectados.

   POR QUÉ NO SE RECARGA NADA
   `location.reload()` perdería el tajo seleccionado, el zoom, el filtro de
   estado, el período de la ficha y el scroll. Aquí se comparan los datos
   nuevos con los anteriores, se actualizan las estructuras en memoria y se
   repintan únicamente el mapa, los indicadores y la ficha abierta.

   TOKENS DE CAMBIO
   Las listas de este sitio no tienen la columna `Modified` expuesta de forma
   fiable en todas las consultas, así que la detección se hace con una HUELLA
   por registro (los campos que importan), más un token `__sync`. Si en el
   futuro se habilita ChangeToken, basta cambiar `leerLista()`.

   QUÉ NO HACE
   No escribe en SharePoint. El estado derivado de una línea (Down porque una
   bomba cayó) se calcula en memoria y NUNCA se guarda sobre las bombas ni
   sobre BomLineas: SharePoint sigue siendo la fuente de verdad. */

(function () {
    "use strict";

    if (typeof window === "undefined") return;

    const cfgSync = () => (window.CONFIG && CONFIG.sync) || {};

    /* ---------- Estado interno del ciclo ---------- */
    const sync = {
        iniciado: false,
        timer: null,
        enCurso: false,
        referencia: {},          // lista -> { huellas: Map, cargada: bool }
        fallosSeguidos: 0,
        avisoPerdido: false,
        eventos: [],             // cola de avisos pendientes
        canal: null,             // BroadcastChannel entre pestañas
        mostrandoEvento: false
    };

    /* ---------- SweetAlert2: instancia reutilizable ----------
       Se crea una sola vez. Si la librería no está disponible (por ejemplo en
       una página que no la carga) se degrada al toast propio de la intranet,
       para no perder el aviso. */
    let Toast = null;
    function toastMixin() {
        if (Toast) return Toast;
        if (typeof Swal === "undefined" || !Swal.mixin) return null;
        Toast = Swal.mixin({
            toast: true,
            position: "top-end",
            showConfirmButton: false,
            timer: 3000,
            timerProgressBar: true,
            didOpen: (t) => {
                t.onmouseenter = Swal.stopTimer;
                t.onmouseleave = Swal.resumeTimer;
            }
        });
        return Toast;
    }

    /* ---------- Cola de avisos ----------
       Si hay un diálogo modal abierto se ENCOLA en vez de reemplazarlo: el
       usuario puede estar confirmando algo y no debe perderlo. */
    function hayDialogoModal() {
        if (typeof Swal === "undefined" || !Swal.isVisible) return false;
        const popup = document.querySelector(".swal2-popup.swal2-modal");
        return !!popup;
    }

    /* ---------- Bitácora de cambios ----------
       Cada evento REAL detectado se guarda además de avisarse, para que el
       botón «Bitácora» del mapa muestre qué cambió, de qué a qué, en qué
       lista y a qué hora. Se conserva en memoria de la sesión: no escribe en
       SharePoint ni inventa autores (el autor real de un cambio hecho por otra
       persona no lo expone la huella; el de esta sesión sí se conoce). */
    const bitacora = [];
    const MAX_BITACORA = 300;

    function registrarEvento(evento, persistir) {
        if (!evento) return;
        const entrada = {
            hora: evento.hora || new Date().toISOString(),
            detectado: new Date().toISOString(),
            icono: evento.icono || "info",
            titulo: String(evento.titulo || ""),
            detalle: String(evento.detalle || ""),
            lista: String(evento.lista || ""),
            equipo: String(evento.equipo || ""),
            tipo: String(evento.tipo || ""),
            valorAnterior: String(evento.valorAnterior || ""),
            valorNuevo: String(evento.valorNuevo || ""),
            autor: String(evento.autor || autorActual())
        };
        bitacora.unshift(entrada);
        if (bitacora.length > MAX_BITACORA) bitacora.length = MAX_BITACORA;
        notificarBitacora();
        /* Persistencia: es lo que convierte la bitácora en auditoría. Los
           eventos de ARRANQUE no se guardan (no son un cambio de dato y se
           repetirían en cada recarga). */
        if (persistir !== false) encolarEnBitacora(entrada);
    }

    /* Autor de los cambios hechos DESDE esta sesión. Los cambios hechos por
       otra persona en la lista llegan sin autor: se marca «Origen externo» en
       vez de atribuírselos a quien tiene la página abierta. */
    let autorCache = null;
    function autorActual() {
        if (autorCache) return autorCache;
        try {
            const u = window.__usuarioActual;
            if (u && (u.Title || u.LoginName)) { autorCache = String(u.Title || u.LoginName); return autorCache; }
        } catch (e) { /* sin usuario */ }
        return "Origen externo";
    }

    function notificarBitacora() {
        try {
            if (window.App && typeof window.App.renderBitacora === "function") {
                window.App.renderBitacora(bitacora);
            }
        } catch (error) {
            console.warn("[Bitácora] " + error.message);
        }
    }

    function listarBitacora() {
        return bitacora.slice();
    }

    /* Publica un aviso Y lo registra en la bitácora.
       `detalle.autor` y `detalle.hora` se resuelven contra la auditoría real
       de SharePoint cuando existe; si no, se cae al autor de la sesión y a la
       hora de detección. */
    function publicarConDetalle(icon, titleText, detalle) {
        const d = detalle || {};
        const real = autorDeCambio(d.grupo || "estaciones", d.equipo);
        publicar(icon, titleText);
        registrarEvento({
            icono: icon,
            titulo: titleText,
            detalle: d.detalle,
            lista: d.lista,
            equipo: d.equipo,
            tipo: d.tipo || d.grupo || "",
            valorAnterior: d.valorAnterior || "",
            valorNuevo: d.valorNuevo || "",
            autor: d.autor || real.autor || "",
            hora: real.fecha || null
        });
    }

    function publicar(icon, titleText) {
        if (!titleText) return;
        sync.eventos.push({ icon: icon, titleText: String(titleText) });
        drenarEventos();
    }

    function drenarEventos() {
        if (sync.mostrandoEvento) return;
        if (hayDialogoModal()) return;
        const evento = sync.eventos.shift();
        if (!evento) return;
        sync.mostrandoEvento = true;
        const mixin = toastMixin();
        const terminar = () => { sync.mostrandoEvento = false; setTimeout(drenarEventos, 120); };

        if (mixin) {
            mixin.fire({ icon: evento.icon, titleText: evento.titleText })
                .then(terminar)
                .catch(terminar);
            return;
        }
        if (typeof window.App === "object" && typeof window.App.toast === "function") {
            const tipo = evento.icon === "error" ? "error" : (evento.icon === "success" ? "ok" : "info");
            try { window.App.toast(evento.titleText, tipo); } catch (e) { /* silencioso */ }
        }
        terminar();
    }

    /* ---------- Utilidades ---------- */

    function intervalo() {
        const ms = Number(cfgSync().intervaloMs);
        return Number.isFinite(ms) && ms >= 5000 ? ms : 30000;
    }

    function huellaDe(item, campos) {
        const partes = [];
        (campos || []).forEach(c => {
            const v = item && item[c] != null ? item[c] : "";
            partes.push(String(v).trim());
        });
        return partes.join("\u0001");
    }

    /* Etiqueta legible de una bomba: el código es la identidad del equipo. */
    function codigoDe(item) {
        const t = String((item && (item.Title || item.Bomba || item.id)) || "").trim();
        const m = t.match(/\d{7}(?:-\d)?/);
        return m ? m[0] : t;
    }

    function etiquetaEstado(valor) {
        const crudo = String(valor == null ? "" : valor).trim();
        if (!crudo) return "Sin información";
        const mapa = {
            "operativo": "Operativo", "disponible": "Operativo",
            "standby": "Standby", "alerta": "Standby", "mantenimiento": "Standby",
            "down": "Down", "fuera-servicio": "Down", "no-disponible": "Down",
            "en proceso": "En proceso"
        };
        return mapa[crudo.toLowerCase()] || crudo;
    }

    function iconoDeEstado(valor) {
        const e = String(valor == null ? "" : valor).trim().toLowerCase();
        if (e === "down" || e === "fuera-servicio" || e === "no-disponible") return "error";
        if (e === "operativo" || e === "disponible") return "success";
        if (e === "standby" || e === "alerta" || e === "mantenimiento") return "warning";
        return "info";
    }

    /* Nombre visible de una línea. Se apoya en la nomenclatura dinámica de la
       app cuando está disponible; si no, cae al título del registro. */
    function nombreDeLinea(lineId, porDefecto) {
        try {
            if (window.App && typeof window.App.etiquetaDeLinea === "function") {
                const et = window.App.etiquetaDeLinea({ id: lineId, title: porDefecto, tajo: "EWP" });
                if (et) return et;
            }
        } catch (e) { /* se usa el respaldo */ }
        return porDefecto || lineId;
    }

    /* ---------- BITÁCORA PERSISTENTE (auditoría real) ----------
       La bitácora en memoria se pierde al recargar. Para que sirva como
       AUDITORÍA —quién cambió qué y cuándo, sobreviviendo a recargas y visible
       para todos— cada evento se escribe además en la lista `BomBitacora`.

       QUÉ SE GUARDA
         Title            → resumen del cambio
         Lista / Equipo   → de dónde viene y a qué equipo afecta
         TipoEvento       → estado | linea | curvas | reportes | sistema
         ValorAnterior / ValorNuevo → el antes y el después
         AutorSharePoint  → Editor real del registro modificado
         FechaSharePoint  → Modified real del registro modificado
       `Creado por` y `Creado` los pone SharePoint solo, con el usuario que
       tiene la sesión abierta: eso completa la auditoría (quién lo registró y
       cuándo), sin que el código lo invente.

       NO BLOQUEA. La escritura es en segundo plano y con reintento: si falla,
       el aviso y la bitácora en memoria siguen funcionando. Un fallo de
       escritura nunca detiene el ciclo de sincronización. */
    const colaBitacora = [];
    let escribiendoBitacora = false;
    const MAX_COLA_BITACORA = 200;

    function listaBitacora() {
        return (window.CONFIG && CONFIG.sync && CONFIG.sync.listaBitacora) || "BomBitacora";
    }

    function encolarEnBitacora(evento) {
        if (!evento) return;
        if (!(window.CONFIG && CONFIG.sync && CONFIG.sync.guardarBitacora)) return;
        colaBitacora.push(evento);
        if (colaBitacora.length > MAX_COLA_BITACORA) colaBitacora.shift();
        drenarBitacora();
    }

    function drenarBitacora() {
        if (escribiendoBitacora) return;
        const siguiente = colaBitacora.shift();
        if (!siguiente) return;
        const api = window.SPApi;
        if (!api || typeof api.guardarBitacora !== "function") return;

        escribiendoBitacora = true;
        api.guardarBitacora(listaBitacora(), {
            Title: siguiente.titulo,
            Lista: siguiente.lista || "",
            Equipo: siguiente.equipo || "",
            TipoEvento: siguiente.tipo || "",
            Detalle: siguiente.detalle || "",
            ValorAnterior: siguiente.valorAnterior || "",
            ValorNuevo: siguiente.valorNuevo || "",
            AutorSharePoint: siguiente.autor || "",
            FechaSharePoint: siguiente.hora || null
        })
            .catch(error => console.warn("[Bitácora] No se pudo guardar el evento: " + error.message))
            .then(() => { escribiendoBitacora = false; setTimeout(drenarBitacora, 120); });
    }


    /* Autor y fecha REALES de la última modificación de cada fila.
       `Modified` y `Editor` existen en las listas de este sitio (verificado:
       «Zuleta, Dilson (Hambings - CO)», 2026-11-25T13:08:58Z), así que la
       bitácora puede decir quién tocó el dato y cuándo, no solo cuándo lo
       detectó la web.

       OJO CON `Editor`: en `$select` NO se puede pedir suelto —SharePoint
       responde 400 «El campo de consulta 'Editor' no es válido»—; hay que
       pedir `Editor/Title` y añadir `$expand=Editor`. Y `getListItemsResiliente`
       no sirve aquí: quita columnas por el FINAL, así que nunca eliminaría el
       par que rompe la consulta. Por eso se usa `$select` acotado + `$expand`.

       Es una consulta APARTE y opcional: si falla (columna ausente, permisos),
       la bitácora sigue funcionando con la hora de detección y el autor de la
       sesión. Nunca bloquea el ciclo. */
    const auditoria = { estaciones: {}, lineas: {}, curvas: {}, reportes: {} };

    function leerAuditoria(lista, clave) {
        const base = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.siteUrl || "").replace(/\/$/, "");
        if (!base) return Promise.resolve({});
        const RE_GUID = /^\{?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\}?$/;
        const t = String(lista || "").trim();
        if (!t) return Promise.resolve({});
        const ref = RE_GUID.test(t)
            ? "lists(guid'" + t.replace(/[{}]/g, "") + "')"
            : "lists/getbytitle('" + t.replace(/'/g, "''") + "')";
        const select = ["Title", "Modified", "Editor/Title", "Editor/Name"].join(",");
        const url = base + "/_api/web/" + ref + "/items?$select=" + select + "&$expand=Editor&$top=500";

        /* Paginado: una lista puede pasar de 500 filas y las últimas son las
           que interesan. Se corta a las 20 páginas por prudencia. */
        function leerPagina(endpoint, acumulado, pagina) {
            return fetch(endpoint, { headers: { Accept: "application/json;odata=nometadata" }, credentials: "same-origin" })
                .then(res => (res.ok ? res.json() : Promise.reject(new Error("HTTP " + res.status))))
                .then(j => {
                    const items = (j && j.value) || [];
                    const todos = acumulado.concat(items);
                    const next = j && j["odata.nextLink"];
                    if (next && pagina < 20) return leerPagina(next, todos, pagina + 1);
                    return todos;
                });
        }

        return leerPagina(url, [], 0)
            .then(items => {
                const mapa = {};
                (items || []).forEach(it => {
                    const id = String(clave(it) || it.Title || "").trim();
                    if (!id) return;
                    const editor = it.Editor && (it.Editor.Title || it.Editor.Name)
                        ? String(it.Editor.Title || it.Editor.Name)
                        : "";
                    mapa[id] = { modified: it.Modified || null, editor: editor };
                });
                return mapa;
            })
            .catch(() => ({}));
    }

    function consultarAuditoria() {
        const lists = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
        return Promise.all([
            lists.estaciones ? leerAuditoria(lists.estaciones, idEstacion) : Promise.resolve({}),
            lists.lineasBombeo ? leerAuditoria(lists.lineasBombeo, idLinea) : Promise.resolve({}),
            lists.curvasSecado ? leerAuditoria(lists.curvasSecado, idCurva) : Promise.resolve({})
        ]).then(([e, l, c]) => {
            auditoria.estaciones = e || {};
            auditoria.lineas = l || {};
            auditoria.curvas = c || {};
        });
    }

    /* Autor/fecha de un cambio, con respaldo explícito. */
    function autorDeCambio(grupo, id) {
        const fuente = auditoria[grupo] || {};
        const dato = fuente[String(id || "").trim()];
        if (!dato) return { autor: "", fecha: null };
        return { autor: dato.editor || "", fecha: dato.modified || null };
    }


    /* Columnas que determinan un cambio OPERATIVO. Cambiar una observación o
       un metadato no debe generar alarma. */
    const CAMPOS_ESTACION = ["Title", "LineaId", "Tajo", "Estado", "Nivel", "Equipo", "Latitud", "Longitud", "Aproximado"];
    const CAMPOS_LINEA = ["Title", "Tajo", "Estado", "DiametroPulgadas"];
    const CAMPOS_CURVA = ["Title", "Tajo", "Fecha", "NivelRegistrado", "CotaControl", "Comentarios"];

    function leerLista(lista, columnas) {
        const api = window.SPApi;
        if (!api) return Promise.reject(new Error("SPApi no disponible."));
        if (typeof api.getListItemsResiliente === "function") {
            return api.getListItemsResiliente(lista, columnas);
        }
        if (typeof api.getListItems === "function") {
            return api.getListItems(lista, "$top=500");
        }
        return Promise.reject(new Error("SPApi no expone lectura de listas."));
    }

    /* Bombas y líneas se leen con los MISMOS métodos que usa la vista
       (`getEstacionesBombeo` / `getLineasBombeo`), no con una consulta cruda.

       POR QUÉ. El estado vigente de una bomba no es `BomEstaciones.Estado`:
       manda el último registro del formulario. Si la sincronización comparara
       el campo crudo, avisaría de un cambio que la vista no aplica (o al
       revés), y el color de la bomba contradiría el mensaje. Con los métodos
       de la app, el aviso y la vista hablan siempre del mismo dato. */
    function leerEstaciones() {
        const api = window.SPApi;
        if (!api || typeof api.getEstacionesBombeo !== "function") {
            const lists = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
            return leerLista(lists.estaciones, CAMPOS_ESTACION);
        }
        return api.getEstacionesBombeo();
    }

    function leerLineas() {
        const api = window.SPApi;
        if (!api || typeof api.getLineasBombeo !== "function") {
            const lists = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
            return leerLista(lists.lineasBombeo, CAMPOS_LINEA);
        }
        return api.getLineasBombeo();
    }

    /* El estado vigente de una bomba NO es `BomEstaciones.Estado`: manda el
       más reciente entre el último registro de `BomRegistrosForm` y el último
       evento de `BomBitacoraEstados`, y las dos lecturas se cachean en
       memoria.

       SIN ESTO LA VISTA SE QUEDA VIEJA. Si las cachés no se invalidan, cada
       ciclo devuelve el estado antiguo y el cambio hecho en SharePoint nunca
       se ve. Se invalidan UNA vez por ciclo, no por lista. */
    function invalidarCachesDeEstado() {
        try {
            if (window.SPApi && typeof window.SPApi.invalidarEstados === "function") {
                window.SPApi.invalidarEstados();
            }
            /* La bitácora en vivo tiene su propia caché: sin limpiarla, un
               `Down` reportado desde otra tablet no cambia el color hasta que
               alguien recarga a mano. */
            if (window.SPApi && typeof window.SPApi.invalidarBitacora === "function") {
                window.SPApi.invalidarBitacora();
            }
        } catch (error) {
            console.warn("[Sync] No se pudo invalidar la caché de estados: " + error.message);
        }
    }

    /* Compara una lista con su referencia y devuelve los cambios.
       La PRIMERA lectura solo establece la referencia: no genera avisos por
       los registros que ya existían. */
    function diferencias(claveLista, items, campos, idDe) {
        const previo = sync.referencia[claveLista];
        const actual = new Map();
        (items || []).forEach(item => {
            const id = String(idDe(item) || "").trim();
            if (!id) return;
            actual.set(id, { item: item, huella: huellaDe(item, campos) });
        });

        if (!previo || !previo.cargada) {
            sync.referencia[claveLista] = { huellas: actual, cargada: true };
            return { inicial: true, altas: [], bajas: [], cambios: [] };
        }

        const altas = [];
        const bajas = [];
        const cambios = [];
        actual.forEach((nuevo, id) => {
            const antes = previo.huellas.get(id);
            if (!antes) { altas.push({ id: id, nuevo: nuevo.item }); return; }
            if (antes.huella !== nuevo.huella) {
                cambios.push({ id: id, antes: antes.item, nuevo: nuevo.item });
            }
        });
        previo.huellas.forEach((antes, id) => {
            if (!actual.has(id)) bajas.push({ id: id, antes: antes.item });
        });

        sync.referencia[claveLista] = { huellas: actual, cargada: true };
        return { inicial: false, altas: altas, bajas: bajas, cambios: cambios };
    }

    function idEstacion(item) {
        return codigoDe(item) || String(item && item.ID != null ? item.ID : "");
    }

    function idLinea(item) {
        return String((item && item.Title) || (item && item.ID) || "").trim();
    }

    function idCurva(item) {
        return String((item && (item.Title || item.ID)) || "").trim();
    }

    /* ---------- Avisos de bombas ---------- */

    /* Agrupa los cambios de bomba por línea afectada, para que una caída y su
       consecuencia en la línea se lean como UN solo aviso. */
    function avisarBombas(dif) {
        if (dif.inicial) return;
        const porLinea = new Map();

        dif.cambios.forEach(c => {
            const antes = String(c.antes.Estado || "").trim();
            const ahora = String(c.nuevo.Estado || "").trim();
            if (antes.toLowerCase() === ahora.toLowerCase()) return;
            const codigo = codigoDe(c.nuevo) || c.id;
            const titulo = `Bomba ${codigo}: ${etiquetaEstado(antes)} → ${etiquetaEstado(ahora)}`;
            publicarConDetalle(iconoDeEstado(ahora), titulo, {
                grupo: "estaciones",
                tipo: "estado",
                lista: "BomEstaciones",
                equipo: codigo,
                valorAnterior: etiquetaEstado(antes),
                valorNuevo: etiquetaEstado(ahora),
                detalle: `${etiquetaEstado(antes)} → ${etiquetaEstado(ahora)}`
            });

            const linea = String(c.nuevo.LineaId || c.antes.LineaId || "").trim();
            if (!linea) return;
            if (!porLinea.has(linea)) porLinea.set(linea, []);
            porLinea.get(linea).push({ codigo: codigo, estado: ahora });
        });

        dif.altas.forEach(a => {
            const codigo = codigoDe(a.nuevo) || a.id;
            publicarConDetalle("info", `Bomba ${codigo} agregada a la lista de estaciones`, {
                grupo: "estaciones", lista: "BomEstaciones", equipo: codigo, detalle: "Alta de equipo"
            });
        });
        dif.bajas.forEach(b => {
            const codigo = codigoDe(b.antes) || b.id;
            publicarConDetalle("warning", `Bomba ${codigo} retirada de la lista de estaciones`, {
                grupo: "estaciones", lista: "BomEstaciones", equipo: codigo, detalle: "Baja de equipo"
            });
        });

        /* Estado general de la línea. Solo se avisa del paso a Down o de la
           recuperación real, no de cada cambio intermedio. */
        porLinea.forEach((lista, lineaId) => {
            const aDown = lista.filter(x => /down|fuera-servicio|no-disponible/i.test(x.estado));
            if (!aDown.length) return;
            const nombre = nombreDeLinea(lineaId, lineaId);
            const detalle = aDown.map(x => x.codigo).join(", ");
            publicarConDetalle("error", `${nombre} pasó a Down por la bomba ${detalle}`, {
                grupo: "lineas",
                lista: "BomLineas",
                equipo: lineaId,
                detalle: `Estado general de ${nombre}: Down`
            });
        });
    }

    function avisarLineas(dif) {
        if (dif.inicial) return;
        dif.cambios.forEach(c => {
            const antes = String(c.antes.Estado || "").trim();
            const ahora = String(c.nuevo.Estado || "").trim();
            if (antes.toLowerCase() === ahora.toLowerCase()) return;
            const nombre = nombreDeLinea(c.id, c.id);
            publicarConDetalle(iconoDeEstado(ahora), `Línea ${nombre}: ${etiquetaEstado(antes)} → ${etiquetaEstado(ahora)}`, {
                grupo: "lineas", lista: "BomLineas", equipo: c.id,
                detalle: `${etiquetaEstado(antes)} → ${etiquetaEstado(ahora)}`
            });
        });
    }

    function avisarCurvas(dif) {
        if (dif.inicial) return;
        const tajos = new Set();
        dif.altas.forEach(a => { if (a.nuevo.Tajo) tajos.add(String(a.nuevo.Tajo)); });
        dif.cambios.forEach(c => {
            const t = String(c.nuevo.Tajo || c.antes.Tajo || "").trim();
            if (t) tajos.add(t);
        });
        tajos.forEach(t => publicarConDetalle("info", `Curva de secado de ${t} actualizada`, {
            grupo: "curvas", lista: "BomCurvasSecado",
            detalle: `Nueva lectura o corrección de cota en ${t}`
        }));
    }

    function avisarReportes(dif) {
        if (dif.inicial) return;
        const tajos = new Map();
        dif.cambios.forEach(c => {
            const t = String(c.nuevo.TAJO || c.antes.TAJO || "").trim() || "General";
            tajos.set(t, (tajos.get(t) || 0) + 1);
        });
        dif.altas.forEach(a => {
            const t = String(a.nuevo.TAJO || "").trim() || "General";
            tajos.set(t, (tajos.get(t) || 0) + 1);
        });
        dif.bajas.forEach(b => {
            const t = String(b.antes.TAJO || "").trim() || "General";
            tajos.set(t, (tajos.get(t) || 0) + 1);
        });
        if (!tajos.size) return;
        /* Resumen cuando el volumen es alto: no se generan decenas de avisos. */
        const total = Array.from(tajos.values()).reduce((a, b) => a + b, 0);
        if (total > 8) {
            publicarConDetalle("info", `Reportes operativos actualizados en ${tajos.size} tajo(s) afectados`, {
                grupo: "reportes", lista: "registrosForm",
                detalle: `${total} registro(s) con horas o estado modificados`
            });
            return;
        }
        tajos.forEach((n, t) => publicarConDetalle("info", `Reporte operativo actualizado: ${t}`, {
            grupo: "reportes", lista: "registrosForm", detalle: `${n} registro(s) modificado(s)`
        }));
    }

    /* ---------- Aplicación a la vista ----------
       La app expone un punto único (`App.aplicarSincronizacion`) que refresca
       en memoria y repinta solo lo necesario. Si esa función no existe, el
       módulo no fuerza un repintado completo: se limita a avisar. */
    function aplicarALaVista(datos) {
        try {
            if (window.App && typeof window.App.aplicarSincronizacion === "function") {
                const res = window.App.aplicarSincronizacion(datos);
                /* El reporte abierto se repinta con los datos nuevos sin
                   cerrarse ni perder los filtros elegidos. */
                if (window.ReporteBombeo && typeof window.ReporteBombeo.alSincronizar === "function") {
                    try { window.ReporteBombeo.alSincronizar(); } catch (e) { /* no critico */ }
                }
                return res;
            }
        } catch (error) {
            console.warn("[Sync] No se pudo aplicar a la vista: " + error.message);
        }
        return null;
    }

    /* ---------- Ciclo ---------- */

    /* ---------- Compuerta de cambios ----------
       Releer BomEstaciones + BomLineas + auditoría cada minuto es innecesario
       si nada cambió. El sello de cada lista (fechas + número de ítems) es una
       petición de ~150 bytes; solo si cambia se hace la lectura completa.
       Si `CONFIG.sync.compuerta` está en false, se comporta como antes. */
    const sellos = Object.create(null);
    let compuertaLista = false;

    function selloDe(lista) {
        const api = window.SPApi;
        if (!api || typeof api.getSelloLista !== "function") return Promise.resolve(null);
        return api.getSelloLista(lista);
    }

    /* Devuelve true si hay que releer. La primera vez solo memoriza. */
    function compuerta(clave, lista) {
        if (!lista) return Promise.resolve(true);   // lista no configurada
        return selloDe(lista).then(info => {
            if (!info) return true;            // sin sello no se arriesga: se relee
            return cambioEn(clave, info);
        }).catch(() => true);
    }

    /* Compara un sello YA obtenido contra la referencia guardada y la
       actualiza. Se usa cuando el sello se pidió aparte (por ejemplo para
       decidir con dos listas a la vez sin pedirlo dos veces). */
    function cambioEn(clave, info) {
        if (!info) return true;
        const previo = sellos[clave];
        sellos[clave] = info.huella;
        if (!previo) return !compuertaLista;
        return previo !== info.huella;
    }

    /* Siembra los sellos al arrancar, sin forzar relecturas. A partir de aquí
       la compuerta ya distingue «no cambió» de «cambió». */
    function sembrarSellos() {
        const lists = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
        const pares = [
            ["estaciones", lists.estaciones],
            ["lineas", lists.lineasBombeo],
            ["curvas", lists.curvasSecado],
            /* Los cambios de estado en vivo mueven el color de la bomba: la
               compuerta de 60 s debe verlos aunque nadie cierre horas. */
            ["bitacora", lists.bitacoraEstados]
        ].filter(p => p[1]);
        return Promise.all(pares.map(p => selloDe(p[1]).then(info => {
            if (info) sellos[p[0]] = info.huella;
        }).catch(() => null))).then(() => {
            compuertaLista = true;
        });
    }

    function compuertaActiva() {
        return cfgSync().compuerta !== false;
    }

    function listasActivas() {
        const lists = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
        const activas = [];
        if (lists.estaciones) activas.push({ clave: "estaciones", lista: lists.estaciones, campos: CAMPOS_ESTACION, id: idEstacion, avisar: avisarBombas });
        if (lists.lineasBombeo) activas.push({ clave: "lineas", lista: lists.lineasBombeo, campos: CAMPOS_LINEA, id: idLinea, avisar: avisarLineas });
        if (lists.curvasSecado) activas.push({ clave: "curvas", lista: lists.curvasSecado, campos: CAMPOS_CURVA, id: idCurva, avisar: avisarCurvas });
        return activas;
    }

    /* Reportes: lista grande y con GUID. Se consulta aparte para no bloquear
       el resto si tarda o falla. */
    function listasReportes() {
        const lists = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
        if (!lists.registrosForm) return [];
        return [{
            clave: "reportes",
            lista: lists.registrosForm,
            campos: ["Title", "ID_REGISTRO", "BOMBA", "TAJO", "HORAS_OPERACION", "HORAS_STANDBY", "HORAS_DOWN", "ESTADO"],
            id: (item) => String((item && (item.ID_REGISTRO || item.ID || item.Title)) || "").trim(),
            avisar: avisarReportes
        }];
    }

    function ciclo() {
        if (sync.enCurso) return Promise.resolve();
        /* Pausa SOLO si la pestaña está realmente oculta. Una pestaña en
           segundo plano de un navegador embebido (o una vista previa) puede
           reportar `hidden = true` sin estarlo para el usuario: en ese caso
           pausar dejaría la bitácora siempre vacía. Se exige además que
           `visibilityState` diga «hidden». */
        if (typeof document !== "undefined"
            && document.hidden === true
            && document.visibilityState === "hidden") {
            return Promise.resolve();
        }
        const api = window.SPApi;
        if (!api || typeof api.puedeConsultar !== "function" || !api.puedeConsultar()) return Promise.resolve();

        sync.enCurso = true;

        /* ---- COMPUERTA ----
           Antes de descargar nada: ¿cambiaron las listas que vigilamos?
           El sello es ~150 bytes por lista. Si ninguna cambió, el ciclo
           termina aquí y no se descarga ni un ítem. */
        const lists = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
        const gate = compuertaActiva()
            ? Promise.all([
                compuerta("estaciones", lists.estaciones),
                compuerta("lineas", lists.lineasBombeo),
                /* Un cambio de estado en vivo mueve el color de la bomba sin
                   tocar BomEstaciones: la compuerta tiene que verlo. */
                compuerta("bitacora", lists.bitacoraEstados),
                /* Un CIERRE DE HORAS (BomRegistrosForm) también cambia el
                   estado vigente. Antes solo lo miraba `cicloConReportes`,
                   que está limitado a 2 min: por eso guardar horas en
                   «Registro diario» tardaba una eternidad en verse en el
                   mapa. El sello son ~150 bytes. */
                compuerta("reportes", lists.registrosForm)
            ]).then(([cEst, cLin, cBit, cReg]) => ({
                cEst: cEst || cBit || cReg,
                cLin: cLin || cBit,
                saltar: !cEst && !cLin && !cBit && !cReg
            }))
            : Promise.resolve({ cEst: true, cLin: true, saltar: false });

        return gate.then(g => {
            if (g.saltar) {
                /* Nada cambió: se mantienen los datos y la bitácora como están.
                   Se devuelve sin tocar la vista para no repintar en vano. */
                sync.fallosSeguidos = 0;
                return Promise.resolve(null);
            }

            /* La vista se refresca con el estado VIGENTE: invalidar la caché
               antes de releer es lo que hace que un cambio en SharePoint se
               vea en el siguiente ciclo. */
            invalidarCachesDeEstado();

            /* UNA sola lectura por ciclo de bombas y líneas: el resultado se
               usa tanto para decidir la vista como para comparar y avisar, así
               el mensaje nunca puede contradecir el color. Si la compuerta ya
               dijo que una lista no cambió, se reutiliza la lectura previa. */
            const estaciones = g.cEst
                ? leerEstaciones().catch(() => null)
                : Promise.resolve(sync.ultimaEstaciones || null);
            const lineas = g.cLin
                ? leerLineas().catch(() => null)
                : Promise.resolve(sync.ultimasLineas || null);

            return Promise.all([estaciones, lineas]).then(([est, lin]) => {
                if (est) sync.ultimaEstaciones = est;
                if (lin) sync.ultimasLineas = lin;
                /* Auditoría real (autor/fecha de SharePoint) ANTES de avisar:
                   la bitácora debe decir quién cambió el dato, no solo cuándo
                   se detectó. Si falla, no bloquea nada. */
                return consultarAuditoria().then(() => {
                    const aplicado = aplicarALaVista({ estaciones: est, lineas: lin });
                    return Promise.resolve(aplicado).then(() => ({ est, lin }));
                });
            }).then(({ est, lin }) => {
                const tareas = listasActivas().map(def => {
                    /* Bombas y líneas ya se leyeron: aquí solo se comparan. */
                    const fuente = def.clave === "estaciones" ? Promise.resolve(est)
                        : def.clave === "lineas" ? Promise.resolve(lin)
                        : leerLista(def.lista, def.campos);
                    return fuente.then(items => {
                        if (!items) return null;
                        const dif = diferencias(def.clave, items, def.campos, def.id);
                        if (def.avisar) def.avisar(dif);
                        return dif;
                    }).catch(() => null);
                });
                return Promise.all(tareas);
            });
        })
            .then(() => {
                sync.fallosSeguidos = 0;
                if (sync.avisoPerdido) {
                    sync.avisoPerdido = false;
                    publicar("success", "Sincronización con SharePoint restablecida");
                }
            })
            .catch(error => {
                sync.fallosSeguidos += 1;
                /* No se interpreta un fallo como eliminación: la referencia
                   anterior se conserva intacta. */
                if (!sync.avisoPerdido && sync.fallosSeguidos >= 2) {
                    sync.avisoPerdido = true;
                    publicar("warning", "Sin conexión con SharePoint: se mantienen los últimos datos");
                }
                console.warn("[Sync] " + (error && error.message ? error.message : error));
            })
            .then(() => { sync.enCurso = false; });
    }

    /* Reportes se sincroniza con menos frecuencia: es la lista más grande y
       cambia por lotes. */
    let ultimoReporte = 0;
    function cicloConReportes() {
        ciclo().then(() => {
            const ahora = Date.now();
            const cada = Number(cfgSync().intervaloReportesMs) || 120000;
            if (ahora - ultimoReporte < cada) return;
            ultimoReporte = ahora;

            /* ¿Cambió algo que defina el estado de una bomba? Se miran los dos
               sellos: el formulario de horas (por GUID) y la bitácora en vivo.
               Es la compuerta: ~150 bytes por lista y, si nada cambió, no se
               descarga ni se repinta nada. */
            const lists = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
            return Promise.all([
                selloDe(lists.registrosForm),
                selloDe(lists.bitacoraEstados)
            ]).then(([reg, bit]) => {
                const cambioReg = reg ? cambioEn("reportes", reg) : false;
                const cambioBit = bit ? cambioEn("bitacora", bit) : false;

                /* Un cierre de horas o un evento de estado mueven el color de
                   la bomba. Antes este ciclo releía la lista pero NUNCA
                   repintaba: el mapa se quedaba con el estado viejo hasta
                   refrescar a mano. */
                if (!cambioReg && !cambioBit) return null;

                invalidarCachesDeEstado();
                return Promise.resolve(aplicarALaVista({})).catch(() => null);
            }).catch(error => {
                console.warn("[Sync reportes] " + ((error && error.message) || error));
                return null;
            });
        }).catch(() => { /* el ciclo base ya avisa de sus propios fallos */ });
    }

    function arrancar() {
        if (sync.iniciado) return;
        if (!cfgSync().activo) return;
        sync.iniciado = true;
        registrarEvento({
            icono: "info",
            titulo: "Sincronización iniciada",
            detalle: "Vigilando BomEstaciones, BomLineas, BomCurvasSecado y reportes operativos",
            lista: "Sistema"
        }, false);
        /* Siembra de sellos: la primera pasada establece la referencia y NO
           avisa. Después de sembrar, el primer ciclo ya puede saltarse la
           descarga si nada cambió. */
        sembrarSellos().then(() => {
            cicloConReportes();
            sync.timer = setInterval(cicloConReportes, intervalo());
        });

        /* Pausa al ocultar la pestaña y sincronización inmediata al volver. */
        document.addEventListener("visibilitychange", () => {
            if (document.hidden) return;
            cicloConReportes();
        });

        /* Aviso entre pestañas del MISMO navegador. `BroadcastChannel` llega
           al instante: si el técnico guarda horas en «Registro diario», el
           mapa abierto en otra pestaña no espera al siguiente tick. El evento
           `storage` es el respaldo para navegadores sin canal. */
        try {
            const canal = (typeof BroadcastChannel === "function")
                ? new BroadcastChannel("bombeo-estado-sync") : null;
            if (canal) {
                canal.onmessage = (ev) => {
                    const d = ev && ev.data ? ev.data : {};
                    if (!d || d.tipo !== "datos-cambiados") return;
                    invalidarCachesDeEstado();
                    cicloConReportes();
                };
            }
            sync.canal = canal;
        } catch (e) {
            console.warn("[Sync] Sin canal entre pestañas: " + e.message);
        }
        window.addEventListener("storage", (ev) => {
            if (!ev || ev.key !== "bombeo-sync-aviso") return;
            invalidarCachesDeEstado();
            cicloConReportes();
        });
    }

    function detener() {
        if (sync.timer) clearInterval(sync.timer);
        sync.timer = null;
        sync.iniciado = false;
    }

    /* Fuerza una sincronización inmediata (después de guardar un cambio desde
       la propia web). */
    function ahora() {
        return cicloConReportes();
    }

    /* Avisa a las DEMÁS pestañas del mismo navegador que un dato de estado
       cambió. Se llama justo después de guardar horas o un evento de estado,
       para que el mapa no espere al siguiente tick. */
    function avisarCambio() {
        const mensaje = { tipo: "datos-cambiados", hora: new Date().toISOString() };
        try {
            if (sync.canal && typeof sync.canal.postMessage === "function") {
                sync.canal.postMessage(mensaje);
            }
        } catch (e) { /* sin canal no pasa nada */ }
        try {
            /* Respaldo: el evento `storage` solo se dispara en OTRAS pestañas. */
            localStorage.setItem("bombeo-sync-aviso", String(Date.now()));
        } catch (e) { /* almacenamiento lleno o bloqueado */ }
        return cicloConReportes();
    }

    window.SyncBombeo = {
        arrancar: arrancar,
        detener: detener,
        ahora: ahora,
        avisarCambio: avisarCambio,
        publicar: publicar,
        bitacora: listarBitacora,
        registrar: registrarEvento,
        estado: () => ({
            iniciado: sync.iniciado,
            intervaloMs: intervalo(),
            compuerta: cfgSync().compuerta !== false,
            sellos: Object.keys(sellos),
            fallosSeguidos: sync.fallosSeguidos,
            listas: Object.keys(sync.referencia),
            eventos: bitacora.length
        })
    };

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", () => setTimeout(arrancar, 1500));
    } else {
        setTimeout(arrancar, 1500);
    }
})();
