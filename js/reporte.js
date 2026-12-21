/* ============================================================
   REPORTE OPERATIVO DE BOMBAS — Mina Cerrejón
   ------------------------------------------------------------
   Vista previa en modal + exportación a PNG/PDF sin dependencias externas.

   FUENTES DE DATOS
     · Bombas y su estado vigente: el MISMO objeto que alimenta el mapa
       (`operationalMapState.stations`, ya cruzado con el formulario de
       reportes por la capa SharePoint). No se consulta nada aparte: si el
       mapa está actualizado, el reporte también.
     · Cortes históricos: lista `CONFIG.reporte.listaCortes` (una fila por
       fecha/área/tajo). Se escribe sin duplicar al abrir el reporte.

   CRITERIO DE CONTEO
     · Una bomba física cuenta UNA vez, por su `id` (código de equipo).
       Aunque participe en varios recorridos, es el mismo registro.
     · Los puntos de nivel, empalmes y sumideros NO son equipos: se excluyen.
     · El estado es el INDIVIDUAL de cada bomba. Una línea Down no convierte
       sus bombas en Down.
     · Uso (%) = operativas / total × 100. Conserva la fórmula anterior; solo
       cambió el nombre (antes «Operatividad»).
     · Disponibilidad (%) = Σ D_i − (k − 1), con
           D_i = (horas operativas + horas standby) / (op + sb + down)
       del último reporte diario válido de cada bomba y k = bombas físicas
       únicas. Es un cálculo por HORAS, no por estados: una bomba hoy Down
       puede tener 0,95 de disponibilidad ese día. Si el bruto es negativo se
       conserva para trazabilidad y el porcentaje presentado se limita a 0 %.
     · Uso y Disponibilidad son indicadores distintos y no se sustituyen
       entre sí.

   EXPORTACIÓN
     · No hay html2canvas ni jsPDF: no se permite añadir dependencias.
     · PNG: se redibuja el reporte en un <canvas> a 2× de resolución a partir
       de una COPIA CONGELADA de los datos, así una sincronización en vivo no
       mezcla valores a mitad de la exportación.
     · PDF: se genera un PDF 1.4 válido a mano; la misma imagen va embebida
       como JPEG en una página por bloque, con paginación correcta.
   ============================================================ */
(function () {
    "use strict";

    const CFG = () => (window.CONFIG && CONFIG.reporte) || {};
    const COLORES = {
        operativo: "#30903A",
        standby: "#E8B900",
        down: "#BC3D17",
        "en proceso": "#6c757d",
        sinEstado: "#B0B8BF",
        texto: "#101C26",
        suave: "#5d6f7d",
        borde: "#D6DEE4",
        panel: "#F7F9FA",
        teal: "#00AFAA",
        azul: "#00649E",
        fondo: "#FFFFFF"
    };

    /* ---------- Estado del módulo ---------- */
    let modal = null;
    let datosActuales = null;
    /* `tajos` es una lista: vacía = todos. Se usa un array porque el filtro es
       de selección múltiple; `tajo` se conserva como compatibilidad de lectura. */
    let filtros = { area: "TODOS", tajos: [], lineas: [] };
    /* Período de la TENDENCIA. Es independiente de la fecha de corte del
       estado actual: uno es histórico, el otro es el último dato vigente. */
    let periodo = { gran: "dia", desde: "", hasta: "", modo: "auto" };
    /* Indicador que dibuja la GRÁFICA de tendencia. No afecta a las cinco
       tarjetas ni a las tablas, que siempre muestran el estado actual con sus
       dos indicadores. Valores: "disponibilidad" | "uso" | "ambos". */
    let indicadorGrafica = "disponibilidad";
    const INDICADORES_GRAFICA = [
        { id: "disponibilidad", etiqueta: "Disponibilidad" },
        { id: "uso", etiqueta: "Uso" },
        { id: "ambos", etiqueta: "Ambos" }
    ];
    /* Identidad visual fija de cada serie: color + forma de marcador. Se
       mantiene en los modos individuales, en «Ambos» y en las exportaciones. */
    const SERIES_GRAFICA = {
        disponibilidad: { color: COLORES.teal, forma: "circle", etiqueta: "Disponibilidad" },
        uso: { color: COLORES.azul, forma: "rect", etiqueta: "Uso" }
    };
    let cargando = false;
    let peticion = 0;

    /* ------------------------------------------------------------
       1. NORMALIZACIÓN Y CLASIFICACIÓN
       ------------------------------------------------------------ */

    /* Clave tolerante: sin acentos, sin mayúsculas, sin separadores.
       Así "TAJO-831", "Tajo 831" y "tajo831" son la misma área. */
    function normalizarClaveArea(valor) {
        return String(valor == null ? "" : valor)
            .normalize ? String(valor).normalize("NFD").replace(/[\u0300-\u036f]/g, "")
                       : String(valor)
            .toLowerCase()
            .replace(/[^a-z0-9]/g, "");
    }

    /* Mapa alias → área, construido desde CONFIG.reporte.areas. */
    function mapaDeAreas() {
        const cfg = CFG();
        const mapa = new Map();
        (cfg.areas || []).forEach(area => {
            (area.tajos || []).forEach(tajo => {
                mapa.set(normalizarClaveArea(tajo), area);
            });
        });
        return mapa;
    }

    function areaDeTajo(tajo, mapa) {
        if (!tajo) return null;
        return mapa.get(normalizarClaveArea(tajo)) || null;
    }

    /* Nombre legible del tajo: usa CONFIG.tajos si existe el id; si no,
       aplica un título legible para los IDs en mayúsculas de BomEstaciones
       (RETENCION → Laguna Retención, EJEMPLO → El Ejemplo…). */
    const NOMBRES_TAJO = {
        RETENCION: "Laguna Retención",
        EJEMPLO: "El Ejemplo",
        "EMBALSE 140": "Embalse 140",
        "LA-PUENTE": "La Puente",
        TABACO: "Tabaco",
        COMUNEROS: "Comuneros",
        PATILLA: "Patilla",
        OREGANAL: "Oreganal",
        "TAJO-100": "Tajo 100",
        "TAJO-831": "Tajo 831",
        ANNEX: "Annex",
        EWP: "EWP",
        CRS: "CRS"
    };

    function nombreDeTajo(tajoId) {
        if (!tajoId) return "[SIN TAJO]";
        const crudo = String(tajoId).trim();
        const t = (window.CONFIG && CONFIG.tajos || []).find(x =>
            x.id === crudo ||
            normalizarClaveArea(x.id) === normalizarClaveArea(crudo) ||
            normalizarClaveArea(x.nombre) === normalizarClaveArea(crudo));
        if (t) return t.nombre;
        const clave = crudo.toUpperCase();
        if (NOMBRES_TAJO[clave]) return NOMBRES_TAJO[clave];
        return crudo;
    }

    /* Un punto sin equipo (nivel, empalme, sumidero) no es una bomba. */
    function esBombaFisica(est) {
        if (!est || !est.id) return false;
        const tipo = String(est.tipo || "").toLowerCase();
        if (tipo === "empalme" || tipo === "sumidero" || tipo === "nivel") return false;
        const id = String(est.id).trim();
        if (!id || /^\[.*\]$/.test(id)) return false;
        return true;
    }

    /* ID canónico de la bomba física.
       OJO: `equipoId` NO sirve como identificador — en BomEstaciones trae el
       código de NIVEL ("1", "2", "B1", "B2", "B3") en varias filas, y usarlo
       fusionaría bombas distintas en una sola. El identificador real es
       `est.id` (el código 5000xxx). Solo si `id` no es un código válido se
       cae a `equipoId`.
       El sufijo de línea se elimina: "5000304-L3" y "5000304" son el MISMO
       equipo, no dos. */
    function idFisico(est) {
        const propio = String(est.id || "").trim();
        const eq = String(est.equipoId || "").trim();
        const base = propio || eq;
        if (!base) return "";
        const m = base.match(/^(\d{5,})/);
        if (m) return m[1];
        /* Sin código numérico: se usa el id tal cual, nunca el nivel. */
        return propio || "";
    }

    /* ------------------------------------------------------------
       2. LÍNEA COMPLETA — definición compartida
       ------------------------------------------------------------
       La unidad del informe es la LÍNEA COMPLETA (recorrido origen→destino),
       no la bomba. Su identidad viene de `CONFIG.lineasCompletas[].id` y es
       estable: no contiene códigos de bomba, así que reemplazar un equipo no
       crea ni elimina líneas.

       Las bombas se resuelven POR POSICIÓN (`equipoVigenteDePosicion`), nunca
       por código fijo. Los tramos solo se usan para geometría y flujo.
       ------------------------------------------------------------ */

    /* Equipos de una línea completa.
       Dos vías, según cómo esté declarada:
         · Conjunto (L5/L6): posiciones únicas (`L5-FONDO`, `L5/L6-20`…), que
           se resuelven con `equipoVigenteDePosicion`.
         · Línea simple: se buscan las estaciones cuyo `lineaId` sea uno de sus
           TRAMOS. Así no hay colisión entre sistemas: `L1-FONDO` de La Puente
           y `L1-FONDO` de CRS son posiciones distintas porque su tramo no es
           el mismo. El código de bomba nunca se fija aquí.

       Solo cuentan las estaciones del MAPA operativo. `BomMapaEstaciones`
       contiene estaciones adicionales que no están en el mapa; esas no se
       incorporan al informe. */
    function equiposDeDefinicion(def, estaciones, resolver) {
        const clavePos = new Set((def.bombasCompartidas || []).slice());
        (def.entradas || []).forEach(e => { if (e.bomba) clavePos.add(e.bomba); });

        const equipos = [];
        const vistos = new Set();
        const agregar = (est, posicion, compartida) => {
            if (!est || !est.id) return;
            const cod = String(est.id);
            if (vistos.has(cod)) return;
            vistos.add(cod);
            equipos.push({
                posicion: posicion || est.nivel || "",
                codigo: cod,
                estado: est.estado || "",
                estadoNorm: normalizarEstadoBomba(est.estado),
                estadoFecha: est.estadoFecha || null,
                nivel: est.nivel || "",
                compartida: compartida === true
            });
        };

        if (clavePos.size) {
            /* Conjunto: orden de recorrido (entradas y luego compartidas). */
            (def.entradas || []).forEach(e => {
                agregar(resolver(e.bomba), e.bomba, false);
            });
            (def.bombasCompartidas || []).forEach(pos => {
                agregar(resolver(pos), pos, true);
            });
            return equipos;
        }

        /* Línea simple: por los tramos declarados. */
        const tramos = new Set(def.tramos || []);
        const deLaLinea = (estaciones || []).filter(e =>
            e && e.lineaId && tramos.has(String(e.lineaId)));
        deLaLinea.sort((a, b) => (a.posicionM || 0) - (b.posicionM || 0));
        deLaLinea.forEach(est => agregar(est, est.nivel || "", false));
        return equipos;
    }

    function lineasCompletas() {
        const cfg = CFG();
        const habilitados = (cfg.tajosHabilitados || []).map(normalizarClaveArea);
        const defs = ((window.CONFIG && CONFIG.lineasCompletas) || [])
            /* Las líneas marcadas `inactiva: true` (p. ej. `PUENTE-L3`, que el
               KMZ 6.0 ya no trae) se conservan en la configuración para no
               perder su fila histórica, pero NO cuentan en el reporte ni en los
               KPIs: quedarían siempre «sin estado» y ensuciarían los totales. */
            .filter(def => def && def.inactiva !== true)
            /* Lista blanca: el reporte solo cubre los tajos del mapa operativo.
               Si `tajosHabilitados` está vacío no se filtra nada (compatibilidad). */
            .filter(def => !habilitados.length
                || habilitados.indexOf(normalizarClaveArea(def.tajoOrigen)) !== -1);
        const puente = window.App && typeof App.puenteReporte === "function"
            ? App.puenteReporte() : null;
        const resolver = (puente && typeof puente.equipoVigenteDePosicion === "function")
            ? puente.equipoVigenteDePosicion
            : (window.App && typeof App.equipoVigenteDePosicion === "function"
                ? App.equipoVigenteDePosicion
                : () => null);
        const estaciones = (puente && Array.isArray(puente.stations))
            ? puente.stations
            : ((window.operationalMapState && operationalMapState.stations) || []);

        return defs.map(def => {
            const equipos = equiposDeDefinicion(def, estaciones, resolver);

            /* Estado consolidado de la LÍNEA COMPLETA.
               Regla vigente: cualquier bomba Down ⇒ línea Down. Si no hay Down
               se agrega el resto (peor estado). Sin datos ⇒ «sin estado». */
            const estadoLinea = consolidarEstadoLinea(equipos.map(e => e.estadoNorm));

            const mapa = mapaDeAreas();
            const area = areaDeTajo(def.tajoOrigen, mapa);

            return {
                id: def.id,
                nombre: def.nombre,
                tajoOrigen: def.tajoOrigen,
                tajo: nombreDeTajo(def.tajoOrigen),
                sistema: def.sistema,
                esquema: def.esquema,
                origen: def.origen,
                destino: def.destino,
                conjunto: def.conjunto || null,
                tramos: (def.tramos || []).slice(),
                entradas: def.entradas || null,
                bombasCompartidas: def.bombasCompartidas || null,
                equipos,
                totalBombas: equipos.length,
                /* Causa INTERNA de la ausencia de estado. Se conserva para
                   poder explicar por qué una línea queda «Sin reporte» sin
                   inventar un estado ni bajarla a 0 %: hoy las 7 líneas sin
                   bombas son las que el KMZ declara sin estación asignada. */
                causaSinEstado: equipos.length ? "" : "Sin bombas asociadas",
                estado: estadoLinea,
                areaId: area ? area.id : "SIN",
                area: area ? area.nombre : (CFG().areaSinClasificar || "Por clasificar")
            };
        });
    }

    /* Estado consolidado de una línea completa a partir de sus bombas.
       Se respeta el estado INDIVIDUAL de cada bomba; esto solo deriva el de
       la línea, sin escribir nada sobre las bombas.
       «sin estado» es un valor legítimo (falta de información), no un error:
       se conserva tal cual y NUNCA se convierte en Down ni en Operativo. */
    function consolidarEstadoLinea(estados) {
        const lista = (estados || []).filter(Boolean);
        if (!lista.length) return "sin estado";
        if (lista.indexOf("down") !== -1) return "down";
        if (lista.indexOf("standby") !== -1) return "standby";
        if (lista.indexOf("operativo") !== -1 && lista.every(e => e === "operativo")) return "operativo";
        if (lista.indexOf("en proceso") !== -1) return "en proceso";
        if (lista.indexOf("sin estado") !== -1) return "sin estado";
        return lista[0] || "sin estado";
    }

    /* Estaciones del mapa. `operationalMapState` vive en el closure de app.js,
       así que no se puede leer desde `window`: se pide por el puente. */
    function estacionesDelMapa() {
        if (window.App && typeof App.puenteReporte === "function") {
            const p = App.puenteReporte();
            if (p && Array.isArray(p.stations)) return p.stations;
        }
        const st = window.operationalMapState;
        return (st && Array.isArray(st.stations)) ? st.stations : [];
    }

    /* Toma los datos del mapa y arma la lista única de bombas. */
    function recolectar() {
        const estaciones = estacionesDelMapa();
        const mapa = mapaDeAreas();
        const cfg = CFG();
        const sinClasificar = cfg.areaSinClasificar || "Por clasificar";
        const porId = new Map();

        estaciones.forEach(est => {
            if (!esBombaFisica(est)) return;
            const id = idFisico(est);
            if (!id) return;

            const area = areaDeTajo(est.tajoId, mapa);
            const nombreArea = area ? area.nombre : sinClasificar;
            const idArea = area ? area.id : "SIN";

            /* Si el mismo equipo aparece en dos filas (dos recorridos), gana
               la primera: es el mismo registro y duplicarlo inflaría el total. */
            if (porId.has(id)) return;

            porId.set(id, {
                id,
                nombre: est.nombre || id,
                tajoId: est.tajoId || null,
                tajo: nombreDeTajo(est.tajoId),
                areaId: idArea,
                area: nombreArea,
                estado: est.estado || "",
                estadoNorm: normalizarEstadoBomba(est.estado),
                lineaId: est.lineaId || null,
                nivel: est.nivel || null
            });
        });

        return Array.from(porId.values());
    }

    function normalizarEstadoBomba(estado) {
        const puente = window.App && window.App.puenteReporte ? window.App.puenteReporte() : null;
        if (puente && typeof puente.normalizarEstado === "function") {
            return puente.normalizarEstado(estado);
        }
        const crudo = String(estado == null ? "" : estado).trim().toLowerCase();
        if (!crudo) return "sin estado";
        if (crudo === "en proceso") return "en proceso";
        if (crudo.startsWith("operativ") || crudo === "disponible") return "operativo";
        if (crudo.startsWith("standby")) return "standby";
        if (crudo.startsWith("down") || crudo.includes("fuera")) return "down";
        if (crudo.startsWith("alerta")) return "standby";
        return "sin estado";
    }

    /* ------------------------------------------------------------
       3. AGREGACIÓN POR LÍNEA COMPLETA
       ------------------------------------------------------------ */

    function filaVacia(etiqueta, extra) {
        return Object.assign({
            etiqueta: etiqueta,
            total: 0,
            operativas: 0,
            standby: 0,
            down: 0,
            enProceso: 0,
            sinEstado: 0,
            operatividad: null,
            /* Bombas FÍSICAS únicas del alcance (Set de códigos 5000xxx). Se
               conserva para el detalle del cálculo, pero NO es el k del
               agregado. */
            bombas: new Set(),
            /* Disponibilidad de CADA LÍNEA del alcance. El agregado se hace
               sobre estas cifras, así que k se cuenta en LÍNEAS COMPLETAS, no
               en bombas. */
            disponibilidadesLinea: [],
            disponibilidad: null,
            disponibilidadBruto: null,
            disponibilidadDetalle: null
        }, extra || {});
    }

    function sumarEnFila(fila, linea) {
        fila.total += 1;
        switch (linea.estado) {
            case "operativo": fila.operativas += 1; break;
            case "standby": fila.standby += 1; break;
            case "down": fila.down += 1; break;
            case "en proceso": fila.enProceso += 1; break;
            default: fila.sinEstado += 1; break;
        }
        /* Una bomba compartida entre varias líneas del mismo alcance se cuenta
           UNA sola vez: el Set lo garantiza. */
        (linea.equipos || []).forEach(e => {
            if (e && e.codigo) fila.bombas.add(String(e.codigo));
        });
        /* Aporte de la línea al agregado: su propia disponibilidad, que es la
           misma que muestra la ficha de la línea en el mapa. */
        const d = disponibilidadDeLinea(linea);
        fila.disponibilidadesLinea.push({
            codigo: linea.id || linea.nombre || ("L" + fila.total),
            nombre: linea.nombre || linea.id || "",
            valor: d.valor,
            completa: d.completa === true,
            metodo: d.metodo,
            k: d.k
        });
    }

    function cerrarFila(fila) {
        fila.operatividad = fila.total > 0
            ? Math.round((fila.operativas / fila.total) * 1000) / 10
            : null;

        /* DISPONIBILIDAD AGREGADA — PROMEDIO ARITMÉTICO DE LÍNEAS
           El cálculo de cada línea ya está hecho (`disponibilidadDeLinea`, con
           su topología serie/paralelo y sus horas). Aquí NO se vuelve a tocar:
           solo se promedian los resultados ya obtenidos.

               D_tajo/zona/total = Σ D_linea_i / n

           Reglas:
             · Cada línea pesa 1, sin importar cuántas bombas tenga.
             · El conjunto L5/L6 aporta UNA sola disponibilidad (una línea).
             · Un 0 % real entra al promedio; un valor ausente NO se convierte
               en 0 ni en 100: se excluye y el resultado se marca como parcial.
             · Se promedia con precisión completa y se redondea al mostrar. */
        const todas = fila.disponibilidadesLinea || [];
        const conDato = todas.filter(l => l.valor != null);
        const incompletas = todas.filter(l => l.valor != null && !l.completa);
        const sinDato = todas.filter(l => l.valor == null);

        fila.disponibilidad = null;
        fila.disponibilidadBruto = null;

        if (!todas.length || !conDato.length) {
            fila.disponibilidadDetalle = {
                n: 0, unidad: "lineas", metodo: "sin-datos",
                total: todas.length, conDato: 0, cobertura: 0,
                parcial: todas.length > 0,
                lineas: [],
                sinDato: sinDato.map(l => l.codigo),
                incompletas: incompletas.map(l => l.codigo),
                motivo: todas.length
                    ? "Ninguna de las " + todas.length + " línea(s) del alcance tiene horas reportadas"
                    : "Sin líneas en el alcance"
            };
            return fila;
        }

        const suma = conDato.reduce((a, l) => a + l.valor, 0);
        const n = conDato.length;
        const promedio = suma / n;

        fila.disponibilidad = Math.round(promedio * 1000) / 10;
        fila.disponibilidadBruto = promedio;
        fila.disponibilidadDetalle = {
            n,
            unidad: "lineas",
            metodo: "promedio",
            suma: Math.round(suma * 1000) / 1000,
            promedio: Math.round(promedio * 10000) / 10000,
            total: todas.length,
            conDato: n,
            cobertura: todas.length ? Math.round((n / todas.length) * 1000) / 10 : 0,
            /* Parcial = no todas las líneas del alcance aportaron. */
            parcial: n < todas.length,
            lineas: conDato.map(l => l.codigo + " " + (l.valor * 100).toFixed(1) + " %"),
            sinDato: sinDato.map(l => l.codigo),
            incompletas: incompletas.map(l => l.codigo),
            motivo: ""
        };
        return fila;
    }

    /* ------------------------------------------------------------
       DISPONIBILIDAD: TRES NIVELES SEPARADOS
       ------------------------------------------------------------
       El cálculo tiene tres escalones y cada uno usa una fórmula distinta.
       Confundirlos fue la causa de los valores extraños anteriores.

       1. BOMBA → proporción por horas
              D_i = (op + standby) / (op + standby + down)
          Se toma el ÚLTIMO DÍA con reporte de cada bomba y se ACUMULAN todas
          las filas de ese día. Es una proporción entre 0 y 1, no el estado
          actual: una bomba hoy Down puede tener 0,95 por las horas que alcanzó
          a operar.

       2. LÍNEA → topología serie/paralelo
          `disponibilidadDeLinea` combina las D_i de las bombas de la línea con
          la misma metodología que la ficha del mapa:

              D = Σ D_i − (k − 1)      si el bruto queda en rango
              D = Π D_i                si Σ D_i − (k − 1) < 0

          Aquí k SÍ cuenta bombas, porque son las etapas de la cadena. El
          conjunto L5/L6 aporta una sola disponibilidad, no dos.

       3. TAJO / ZONA / TOTAL → PROMEDIO ARITMÉTICO DE LÍNEAS
              D = Σ D_linea_i / n
          Aquí NO se vuelve a aplicar la fórmula de serie: las líneas no están
          en serie entre sí. Cada línea pesa 1 sin importar cuántas bombas
          tenga. Un 0 % real entra al promedio; un valor ausente se excluye y
          el resultado se marca como parcial («Calculado sobre N de M líneas»).

       Si se selecciona una sola línea, el agregado es exactamente su
       disponibilidad (promedio de un elemento).
       ------------------------------------------------------------ */

    /* Mapa código de bomba → disponibilidad de su ÚLTIMO TURNO. Se construye
       una sola vez por carga y se guarda en `datosActuales.dispPorBomba`.

       MISMA METODOLOGÍA QUE LA FICHA DE LÍNEA DEL MAPA
       (`historicosDeUltimoTurno` + `acumuladoHistorico` + `disponibilidadDeHoras`):

         · Se toma el ÚLTIMO DÍA con reporte de cada bomba, y se ACUMULAN
           TODAS las filas de ese día (no una sola fila). Un turno puede llegar
           partido en varios envíos y sumarlos es lo correcto.
         · D_i = (op + sb) / (op + sb + dn) sobre ese acumulado.

       Antes se tomaba una única fila, lo que daba 100 % casi siempre y rompía
       la comparación con el mapa. */
    function disponibilidadPorBomba(registros) {
        /* 1) Acumulado de horas por bomba y por fecha. */
        const porBombaFecha = new Map();
        (registros || []).forEach(r => {
            const codigo = String(r.estacionId || r.estacionCodigo || "").trim();
            if (!codigo) return;
            const fecha = String(r.fecha || "").slice(0, 10);
            if (!partesIso(fecha)) return;

            if (!porBombaFecha.has(codigo)) porBombaFecha.set(codigo, new Map());
            const porFecha = porBombaFecha.get(codigo);
            if (!porFecha.has(fecha)) {
                porFecha.set(fecha, { op: 0, sb: 0, dn: 0, filas: 0 });
            }
            const acc = porFecha.get(fecha);
            acc.op += Number(r.horasOperacion) || 0;
            acc.sb += Number(r.horasStandby) || 0;
            acc.dn += Number(r.horasDown) || 0;
            acc.filas += 1;
        });

        /* 2) Para cada bomba, su último día con reporte (el acumulado de ese
              día es su «último turno»). */
        const porBomba = new Map();
        porBombaFecha.forEach((porFecha, codigo) => {
            const fechas = Array.from(porFecha.keys()).sort();
            const fecha = fechas[fechas.length - 1];
            const acc = porFecha.get(fecha);
            const total = acc.op + acc.sb + acc.dn;
            porBomba.set(codigo, {
                fecha,
                horasOperacion: acc.op,
                horasStandby: acc.sb,
                horasDown: acc.dn,
                totalHoras: total,
                filas: acc.filas,
                /* Sin horas no hay proporción posible: NO se inventa. */
                valor: total > 0 ? (acc.op + acc.sb) / total : null,
                motivo: total > 0 ? "" : "horas totales en cero"
            });
        });
        return porBomba;
    }

    /* Combina una lista de proporciones con la metodología de la ficha de
       línea del mapa (`disponibilidadSerie`):

           bruto = Σ D_i − (k − 1)

       Cuando el bruto se sale de rango negativo (pasa con muchas etapas, el
       término −(k − 1) se come la suma) se cae al producto Π D_i, que es la
       forma correcta de componer etapas independientes en serie. NUNCA se
       fuerza 0 %: el mapa tampoco lo hace.

       `metodo` queda disponible para poder explicar la cifra en pantalla. */
    function combinarSerie(valores) {
        const vals = (valores || []).filter(v => v != null && isFinite(v));
        if (!vals.length) {
            return { valor: null, porcentaje: null, k: 0, bruto: null, producto: null, metodo: "sin-datos" };
        }
        const k = vals.length;
        const suma = vals.reduce((a, v) => a + Number(v), 0);
        const bruto = suma - (k - 1);
        const producto = vals.reduce((a, v) => a * Number(v), 1);

        let valor;
        let metodo;
        if (bruto < 0) {
            valor = Math.min(1, Math.max(0, producto));
            metodo = "producto";
        } else {
            valor = Math.max(0, Math.min(1, bruto));
            metodo = "lineal";
        }

        return {
            valor,
            porcentaje: Math.round(valor * 1000) / 10,
            k,
            suma: Math.round(suma * 1000) / 1000,
            bruto: Math.round(bruto * 1000) / 1000,
            producto: Math.round(producto * 1000) / 1000,
            metodo,
            linealFueraDeRango: bruto < 0
        };
    }

    /* Disponibilidad de UNA LÍNEA COMPLETA.
       Es la misma cifra que muestra la ficha de la línea en el mapa: se toma la
       disponibilidad por bomba (horas de su último turno) y se combinan en
       serie/paralelo según los equipos declarados en la línea. */
    function disponibilidadDeLinea(linea) {
        if (!linea) return { valor: null, porcentaje: null, k: 0, metodo: "sin-datos" };
        if (linea.__disp) return linea.__disp;

        const mapa = (datosActuales && datosActuales.dispPorBomba) || new Map();
        const valores = [];
        const faltantes = [];

        (linea.equipos || []).forEach(e => {
            if (!e || !e.codigo) return;
            const codigo = String(e.codigo);
            const d = mapa.get(codigo);
            if (!d) { faltantes.push(codigo + ": sin reporte diario"); return; }
            if (d.valor == null) { faltantes.push(codigo + ": " + d.motivo); return; }
            valores.push(d.valor);
        });

        const res = combinarSerie(valores);
        res.metodo = valores.length ? res.metodo : "sin-datos";
        res.faltantes = faltantes;
        /* Una línea solo es concluyente si TODAS sus bombas tienen horas: con
           una bomba sin dato la disponibilidad de la línea no está sustentada. */
        res.completa = valores.length > 0 && faltantes.length === 0;
        linea.__disp = res;
        return res;
    }

    /* Disponibilidad de un conjunto de BOMBAS (se conserva para el detalle por
       bomba de la ficha y para depuración). No se usa para los agregados: a
       nivel de tajo/zona/total el k se cuenta en LÍNEAS. */
    function disponibilidadDeBombas(codigos) {
        const mapa = (datosActuales && datosActuales.dispPorBomba) || new Map();
        const lista = Array.from(codigos || []);
        if (!lista.length) {
            return { porcentaje: null, bruto: null, k: 0, detalle: "Sin equipos" };
        }

        const valores = [];
        const faltantes = [];
        const fechas = new Set();
        const usadas = [];
        lista.forEach(codigo => {
            const d = mapa.get(String(codigo));
            if (!d) { faltantes.push(codigo + ": sin reporte diario"); return; }
            if (d.valor == null) { faltantes.push(codigo + ": " + d.motivo); return; }
            valores.push(d.valor);
            fechas.add(d.fecha);
            usadas.push(codigo + " " + (d.valor * 100).toFixed(1) + " %");
        });

        if (!valores.length) {
            return {
                porcentaje: null, bruto: null, k: 0,
                detalle: "Sin disponibilidad calculable: " + faltantes.join("; ")
            };
        }

        const res = combinarSerie(valores);
        const fechasOrd = Array.from(fechas).sort();
        const detalle = {
            k: res.k,
            suma: res.suma,
            bruto: res.bruto,
            producto: res.producto,
            metodo: res.metodo,
            negativo: res.linealFueraDeRango,
            fechas: fechasOrd,
            fechasDistintas: fechasOrd.length > 1,
            faltantes,
            bombas: usadas
        };
        return { porcentaje: res.porcentaje, bruto: res.bruto, k: res.k, detalle };
    }

    /* Formato uniforme de porcentaje: hasta un decimal, con coma decimal
       (es-CO). 43.5 → «43,5 %». */
    function pct(v) {
        if (v == null) return "—";
        return String(v).replace(".", ",") + " %";
    }

    /* Aplica los filtros de área, tajos y líneas (selección múltiple) sobre
       las LÍNEAS COMPLETAS. `tajos` vacío significa «sin filtro de tajo» y
       `lineas` vacío significa «sin filtro de línea»: en ambos casos se usan
       todas las del alcance anterior. El área se evalúa primero, así que nunca
       quedan tajos ni líneas ocultas de otra área.
       «Solo con datos» deja únicamente las líneas cuya disponibilidad pudo
       calcularse con horas reportadas. */
    function filtrar(lineas, f) {
        const selTajos = (f.tajos || []).filter(Boolean);
        const selLineas = (f.lineas || []).filter(Boolean);
        const soloDatos = f.soloConDatos === true;
        return lineas.filter(l => {
            if (f.area && f.area !== "TODOS" && l.areaId !== f.area) return false;
            if (selTajos.length && selTajos.indexOf(l.tajoOrigen) === -1) return false;
            if (selLineas.length && selLineas.indexOf(l.id) === -1) return false;
            if (soloDatos) {
                const d = disponibilidadDeLinea(l);
                if (d.valor == null) return false;
            }
            return true;
        });
    }

    /* Líneas candidatas según el ÁREA y los TAJOS ya elegidos. Es el amarrado:
       el desplegable de líneas solo ofrece lo que cae dentro de los tajos
       activos, y al cambiar de tajo se depura la selección de líneas. */
    function lineasDelAlcance(f) {
        const lineas = (datosActuales && datosActuales.lineas) || [];
        const selTajos = (f.tajos || []).filter(Boolean);
        return lineas
            .filter(l => {
                if (f.area && f.area !== "TODOS" && l.areaId !== f.area) return false;
                if (selTajos.length && selTajos.indexOf(l.tajoOrigen) === -1) return false;
                return true;
            })
            .map(l => ({ id: l.id, nombre: l.nombre || l.id, tajo: l.tajo, tajoId: l.tajoOrigen }))
            .sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { sensitivity: "base" }));
    }

    /* Tajos EFECTIVOS del reporte: la selección explícita o, si no hay
       ninguna, todos los del área activa. Una sola fuente para indicadores,
       tablas, tendencia y exportaciones. */
    function tajosEfectivos(f) {
        const seleccion = (f.tajos || []).filter(Boolean);
        if (seleccion.length) return seleccion;
        return tajosDelArea((datosActuales && datosActuales.lineas) || [], f.area).map(t => t.id);
    }

    /* Tajos visibles según el área activa: alimenta el desplegable y sirve para
       depurar selecciones que quedaron fuera del área. */
    function tajosDelArea(lineas, area) {
        const vistos = new Map();
        (lineas || []).forEach(l => {
            if (area && area !== "TODOS" && l.areaId !== area) return;
            const clave = l.tajoOrigen || "";
            if (!clave || vistos.has(clave)) return;
            vistos.set(clave, { id: clave, nombre: l.tajo || clave });
        });
        return Array.from(vistos.values())
            .sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { sensitivity: "base" }));
    }

    /* Construye tarjetas, tabla y subtotales a partir de las líneas YA
       filtradas. Los subtotales se calculan con las cantidades acumuladas,
       nunca promediando porcentajes de tajos. */
    function agregar(lineas) {
        const cfg = CFG();
        const areas = (cfg.areas || []).slice();
        const sinClasificar = cfg.areaSinClasificar || "Por clasificar";

        const global = filaVacia("Total general");
        const porArea = new Map();
        areas.forEach(a => porArea.set(a.id, { area: a, filas: new Map(), total: filaVacia(a.nombre) }));
        const huerfanas = { filas: new Map(), total: filaVacia(sinClasificar) };

        lineas.forEach(l => {
            sumarEnFila(global, l);
            const grupo = porArea.get(l.areaId) || huerfanas;
            const clave = l.tajoOrigen || "[SIN TAJO]";
            if (!grupo.filas.has(clave)) {
                grupo.filas.set(clave, filaVacia(l.tajo, { tajoId: l.tajoOrigen, area: l.area }));
            }
            sumarEnFila(grupo.filas.get(clave), l);
            sumarEnFila(grupo.total, l);
        });

        cerrarFila(global);
        const secciones = [];
        areas.forEach(a => {
            const g = porArea.get(a.id);
            if (!g || !g.total.total) return;
            cerrarFila(g.total);
            const filas = Array.from(g.filas.values())
                .map(cerrarFila)
                .sort((x, y) => x.etiqueta.localeCompare(y.etiqueta, "es", { sensitivity: "base" }));
            secciones.push({ nombre: a.nombre, id: a.id, total: g.total, filas });
        });
        if (huerfanas.total.total) {
            cerrarFila(huerfanas.total);
            secciones.push({
                nombre: sinClasificar,
                id: "SIN",
                total: huerfanas.total,
                filas: Array.from(huerfanas.filas.values())
                    .map(cerrarFila)
                    .sort((x, y) => x.etiqueta.localeCompare(y.etiqueta, "es", { sensitivity: "base" }))
            });
        }

        return { global, secciones };
    }

    /* ------------------------------------------------------------
       3.1 INDICADORES DEL PERIODO (dos criterios temporales)
       ------------------------------------------------------------
       El cliente definio DOS criterios distintos dentro del mismo reporte:

         GRUPO A - ponderados del periodo (rango Desde/Hasta):
           Uso %          = SUM(operativas del dia) / SUM(lineas del dia) * 100
           Disponibilidad = SUM(disponibilidad_linea-dia) / SUM(lineas con
                            disponibilidad) * 100
           Numeradores y denominadores son los MISMOS que usa la tendencia
           (`tendenciaDeSerie`): NO se promedian porcentajes diarios,
           mensuales, de tajos ni de zonas.

         GRUPO B - fotografia operativa al ULTIMO CORTE DISPONIBLE dentro
         del rango (el dia mas reciente con informacion valida):
           Lineas, Operativas, Standby, Down, En proceso, Sin reporte.
           NO se suman ni promedian cantidades entre dias.

       La serie historica ya trae, por fecha y por linea, su estado
       consolidado y su disponibilidad de ESE dia, con el mismo alcance
       (area, tajos, lineas y "solo con datos"). Aqui solo se acumula.
       ------------------------------------------------------------ */

    /* ¿La linea del corte pertenece al alcance de filtros? Misma regla que
       `tendenciaDeSerie` y `filtrar`. */
    function lineaDelCorteEnAlcance(l, f) {
        const selTajos = (f.tajos || []).filter(Boolean);
        const selLineas = (f.lineas || []).filter(Boolean);
        if (f.area && f.area !== "TODOS" && l.areaId !== f.area) return false;
        if (selTajos.length && selTajos.indexOf(l.tajoOrigen) === -1) return false;
        if (selLineas.length && selLineas.indexOf(l.id) === -1) return false;
        return true;
    }

    /* Acumulador vacio de una fila (tajo, zona o total). */
    function acumuladorVacio(etiqueta, extra) {
        return Object.assign({
            etiqueta: etiqueta,
            /* Grupo B: fotografia del ultimo corte. */
            total: 0, operativas: 0, standby: 0, down: 0, enProceso: 0, sinEstado: 0,
            /* Grupo A: numeradores y denominadores del periodo. */
            usoNum: 0, usoDen: 0,
            dispNum: 0, dispDen: 0,
            diasConDato: 0,
            /* Resultado final. */
            operatividad: null,
            disponibilidad: null,
            disponibilidadDetalle: null
        }, extra || {});
    }

    /* Cierra un acumulador: los porcentajes salen SIEMPRE de sus propios
       numeradores y denominadores. Denominador 0 -> null ("—"). */
    function cerrarAcumulador(acc, conDato) {
        acc.operatividad = acc.usoDen > 0
            ? Math.round((acc.usoNum / acc.usoDen) * 1000) / 10
            : null;
        /* `l.disponibilidad` de la serie historica YA es un porcentaje
           (0-100), igual que lo usa la tendencia. Solo el Uso se calcula como
           proporcion y se multiplica por 100. */
        acc.disponibilidad = acc.dispDen > 0
            ? Math.round((acc.dispNum / acc.dispDen) * 10) / 10
            : null;
        acc.disponibilidadDetalle = {
            n: acc.dispDen,
            unidad: "lineas",
            metodo: acc.dispDen > 0 ? "ponderado-periodo" : "sin-datos",
            suma: Math.round(acc.dispNum * 1000) / 1000,
            total: acc.usoDen,
            conDato: acc.dispDen,
            cobertura: acc.usoDen
                ? Math.round((acc.dispDen / acc.usoDen) * 1000) / 10 : 0,
            parcial: acc.dispDen > 0 && acc.dispDen < acc.usoDen,
            diasConDato: acc.diasConDato,
            motivo: acc.dispDen > 0 ? "" : (conDato
                ? "Ninguna linea del alcance tiene horas reportadas en el periodo"
                : "Sin dias con informacion en el periodo")
        };
        return acc;
    }

    /* ------------------------------------------------------------
       3.1.b ESTADO OPERATIVO AL CORTE — fuente de VERDAD
       ------------------------------------------------------------
       El estado de una linea NO sale de `BomRegistrosForm`. Ese registro
       solo existe cuando alguien cierra el turno de horas, asi que una
       bomba que cambia de estado hoy (evento en `BomBitacoraEstados`) no
       aparecia en el reporte hasta que se cerraran las horas: el corte se
       quedaba congelado en la ultima fecha con horas (16/12) mientras el
       mapa ya mostraba el estado del 21/12.

       Fuentes, por orden de evidencia:
         1. `BomBitacoraEstados` — eventos de estado, append-only, con
            FECHA_HORA. Es el registro del cambio real.
         2. `BomRegistrosForm` — el cierre del turno TAMBIEN es un reporte de
            estado; su instante real de captura es `Created`.
         3. `BomEstaciones.Estado` — la condicion administrativa de la fila.
            Se usa SOLO cuando no hay ninguna evidencia fechada de la bomba
            (p. ej. `en proceso`, que no se reporta en la bitacora). Asi una
            bomba con historico no «revive» con el estado base de la lista.

       Para un corte historico se toma, por bomba, la evidencia mas reciente
       cuya FECHA EN BOGOTA sea <= corte. Si el ultimo evento es anterior al
       rango, se usa como ANTECEDENTE para reconstruir el estado al corte
       (no entra en los ponderados de Uso y Disponibilidad del periodo, que
       siguen saliendo de la serie de horas).

       El corte operativo efectivo es `min(Hasta, hoy)`: nunca se reconstruye
       un estado con fechas que todavia no existen.
       ------------------------------------------------------------ */

    /* Día calendario en Bogotá de un instante ISO. "" si no es parseable. */
    function diaBogotaDe(iso) {
        const t = new Date(String(iso || "")).getTime();
        if (isNaN(t)) return "";
        try {
            return new Intl.DateTimeFormat("en-CA", {
                timeZone: "America/Bogota",
                year: "numeric", month: "2-digit", day: "2-digit"
            }).format(new Date(t));
        } catch (e) {
            return "";
        }
    }

    /* Corte operativo efectivo del rango: min(Hasta, hoy) en fecha Bogotá. */
    function corteOperativoEfectivo(ventana) {
        const hoy = hoyBogota();
        const hasta = String((ventana && ventana.hasta) || "").slice(0, 10);
        if (!hasta) return hoy;
        return hasta < hoy ? hasta : hoy;
    }

    /* Evidencia de estado por bomba, acumulada en `estadosAlCorte`:
         { porBomba: { <codigo>: [{ estado, dia, ts }] }, baseLista: {...} }
       Se construye UNA vez por carga (no por render). */
    let evidenciasEstado = null;

    function construirEvidenciasEstado(registros, eventosBitacora) {
        const porBomba = new Map();
        const push = (codigo, estado, instante) => {
            const cod = String(codigo || "").trim();
            const est = normalizarEstadoBomba(estado);
            const ts = new Date(String(instante || "")).getTime();
            if (!cod || !est || est === "sin estado" || isNaN(ts)) return;
            const dia = diaBogotaDe(instante);
            if (!dia) return;
            if (!porBomba.has(cod)) porBomba.set(cod, []);
            porBomba.get(cod).push({ estado: est, dia: dia, ts: ts });
        };

        /* 1) Bitácora: el cambio de estado reportado. */
        (eventosBitacora || []).forEach(e => push(e.bomba, e.estado, e.cuando));

        /* 2) Formulario: el cierre de turno también fija estado. */
        (registros || []).forEach(r => {
            const instante = r.creado || r.fecha;
            push(r.estacionId, r.estadoActual, instante);
        });

        porBomba.forEach(lista => lista.sort((a, b) => a.ts - b.ts));

        /* 3) Condición administrativa de BomEstaciones (solo respaldo sin
              evidencia fechada). `EstadoEstacion` es el `Estado` ORIGINAL de
              la fila; `est.estado` ya viene pisado con el estado operativo
              vigente, así que usarlo aquí convertiría el respaldo en circular
              (una bomba «en proceso» sin reportes parecería operativa). */
        const baseLista = {};
        estacionesDelMapa().forEach(est => {
            const cod = String(est.id || "").trim();
            if (!cod) return;
            const crudo = est.estadoLista != null && String(est.estadoLista).trim() !== ""
                ? est.estadoLista : est.estado;
            baseLista[cod] = normalizarEstadoBomba(crudo);
        });

        return { porBomba, baseLista };
    }

    /* Estado de una bomba al corte. "" cuando no hay ninguna evidencia. */
    function estadoBombaAlCorte(codigo, corte) {
        if (!evidenciasEstado) return "";
        const cod = String(codigo || "").trim();
        const lista = evidenciasEstado.porBomba.get(cod) || [];
        let pick = null;
        for (let k = 0; k < lista.length; k++) {
            if (lista[k].dia <= corte) pick = lista[k];
        }
        if (pick) return pick.estado;
        /* Sin evidencia fechada se usa la condición vigente de `BomEstaciones`
           SOLO cuando el corte es el actual: es una foto de hoy, no un dato
           histórico, y aplicarla a un periodo pasado inventaría un estado que
           entonces no se conocía. */
        const corteActual = corte >= hoyBogota();
        if (!corteActual) return "";
        /* El corte histórico no cambia: cuando hay evidencia fechada, esa
           manda (ver `pick` arriba). */
        const base = evidenciasEstado.baseLista[cod] || "";
        return base && base !== "sin estado" ? base : "";
    }

    /* Estado consolidado de la línea al corte, con la MISMA regla que usa el
       Inicio y el resto de la app (`consolidarEstadoLinea`). */
    function estadoLineaAlCorte(linea, corte) {
        if (!linea || !linea.equipos || !linea.equipos.length) return "sin estado";
        const estados = linea.equipos.map(e => estadoBombaAlCorte(e.codigo, corte));
        return consolidarEstadoLinea(estados);
    }

    /* Construye la tabla completa (por zona/tajo y total) para el periodo
       filtrado. Devuelve la MISMA forma que `agregar(lineas)` para que la
       vista y la exportacion no necesiten dos caminos. */
    function agregarPeriodo(serie, f, ventana) {
        const cfg = CFG();
        const areas = (cfg.areas || []).slice();
        const sinClasificar = cfg.areaSinClasificar || "Por clasificar";
        const desde = (ventana && ventana.desde) || "";
        const hasta = (ventana && ventana.hasta) || "";

        const selLineas = (f.lineas || []).filter(Boolean);
        const soloDatos = f.soloConDatos === true;
        /* Con «solo con datos» se congela el universo de lineas que hoy tiene
           horas reportadas, igual que en la tendencia. */
        const conDatos = soloDatos
            ? new Set(((datosActuales && datosActuales.lineas) || [])
                .filter(l => disponibilidadDeLinea(l).valor != null)
                .map(l => l.id))
            : null;

        /* UNIVERSO DE LINEAS: el mismo que la tabla de siempre (las lineas
           completas que pasan los filtros). El corte historico NO recorta el
           universo: una linea sin reporte en ese dia sigue existiendo y se
           clasifica como «Sin reporte». */
        const universo = filtrar((datosActuales && datosActuales.lineas) || [], f);
        const indiceLinea = new Map();
        universo.forEach(l => indiceLinea.set(l.id, l));

        const global = acumuladorVacio("Total general");
        const porArea = new Map();
        areas.forEach(a => porArea.set(a.id, {
            area: a, filas: new Map(), total: acumuladorVacio(a.nombre)
        }));
        const huerfanas = { filas: new Map(), total: acumuladorVacio(sinClasificar) };

        const grupoDe = l => porArea.get(l.areaId) || huerfanas;
        const filaDe = l => {
            const grupo = grupoDe(l);
            const clave = l.tajoOrigen || "[SIN TAJO]";
            if (!grupo.filas.has(clave)) {
                grupo.filas.set(clave, acumuladorVacio(l.tajo || clave, {
                    tajoId: l.tajoOrigen, areaId: l.areaId
                }));
            }
            return grupo.filas.get(clave);
        };
        universo.forEach(l => filaDe(l));

        /* 1) Cortes del rango con su aporte al alcance (solo lineas del
              universo y con datos ese dia). */
        const cortes = [];
        (serie || []).forEach(corte => {
            if (desde && corte.fecha < desde) return;
            if (hasta && corte.fecha > hasta) return;
            const lineas = corte.lineas.filter(l => {
                if (!lineaDelCorteEnAlcance(l, f)) return false;
                if (!indiceLinea.has(l.id)) return false;
                if (conDatos && !conDatos.has(l.id)) return false;
                return true;
            });
            if (!lineas.length) return;
            cortes.push({ fecha: corte.fecha, lineas });
        });

        /* 2) Grupo A: numeradores y denominadores de TODOS los dias. */
        cortes.forEach(c => {
            global.diasConDato += 1;
            const vistas = new Set();
            c.lineas.forEach(l => {
                const fila = filaDe(l);
                const grupo = grupoDe(l);
                const esOp = l.estado === "operativo" ? 1 : 0;
                [global, grupo.total, fila].forEach(acc => {
                    acc.usoNum += esOp;
                    acc.usoDen += 1;
                    if (l.disponibilidad != null) {
                        acc.dispNum += l.disponibilidad;
                        acc.dispDen += 1;
                    }
                });
                const k = (l.areaId || "SIN") + "|" + (l.tajoOrigen || "");
                if (!vistas.has(k)) {
                    vistas.add(k);
                    fila.diasConDato += 1;
                    grupo.total.diasConDato += 1;
                }
            });
        });

        /* 3) Grupo B: ESTADO OPERATIVO AL CORTE EFECTIVO.
              Ya NO se toma de la serie de horas (`BomRegistrosForm`): esa
              fuente solo tiene filas cuando alguien cierra el turno, así que
              el corte quedaba congelado en la última fecha con horas
              (16/12) mientras la bitácora ya tenía movimientos del 21/12.

              El corte operativo efectivo es `min(Hasta, hoy)`. Cada línea
              toma el estado consolidado de sus bombas con la evidencia más
              reciente con fecha <= corte (bitácora → formulario → condición
              administrativa «en proceso»). Si el último evento es anterior a
              `Desde`, se usa como ANTECEDENTE: reconstruye el estado al corte
              sin entrar en los ponderados del periodo.
              Una línea sin ninguna evidencia hasta el corte queda «Sin
              reporte» (y las que no tienen bombas asociadas, también). */
        const corteOperativo = corteOperativoEfectivo(ventana);
        let fechaUltimoCorte = "";
        universo.forEach(l => {
            const estado = estadoLineaAlCorte(l, corteOperativo);
            const fila = filaDe(l);
            const grupo = grupoDe(l);
            [global, grupo.total, fila].forEach(acc => {
                acc.total += 1;
                switch (estado) {
                    case "operativo": acc.operativas += 1; break;
                    case "standby": acc.standby += 1; break;
                    case "down": acc.down += 1; break;
                    case "en proceso": acc.enProceso += 1; break;
                    default: acc.sinEstado += 1; break;
                }
            });
        });
        /* Fecha visible del corte: el movimiento más reciente que realmente
           se usó para reconstruir el estado, acotado al corte efectivo. */
        if (evidenciasEstado) {
            universo.forEach(l => {
                (l.equipos || []).forEach(e => {
                    const lista = evidenciasEstado.porBomba.get(String(e.codigo || "")) || [];
                    for (let k = lista.length - 1; k >= 0; k--) {
                        if (lista[k].dia <= corteOperativo) {
                            if (lista[k].dia > fechaUltimoCorte) fechaUltimoCorte = lista[k].dia;
                            break;
                        }
                    }
                });
            });
        }

        /* 4) Cierre: porcentajes desde sus propios numeradores.
              Las zonas y los tajos se conservan por su UNIVERSO de lineas, no
              por tener datos: un tajo sin reporte en el periodo sigue en la
              tabla con sus conteos del ultimo corte y «—» en los indicadores. */
        cerrarAcumulador(global, cortes.length > 0);
        const secciones = [];
        areas.forEach(a => {
            const g = porArea.get(a.id);
            if (!g || !g.filas.size) return;
            cerrarAcumulador(g.total, cortes.length > 0);
            const filas = Array.from(g.filas.values())
                .map(x => cerrarAcumulador(x, cortes.length > 0))
                .sort((x, y) => x.etiqueta.localeCompare(y.etiqueta, "es", { sensitivity: "base" }));
            secciones.push({ nombre: a.nombre, id: a.id, total: g.total, filas });
        });
        if (huerfanas.filas.size) {
            cerrarAcumulador(huerfanas.total, cortes.length > 0);
            secciones.push({
                nombre: sinClasificar,
                id: "SIN",
                total: huerfanas.total,
                filas: Array.from(huerfanas.filas.values())
                    .map(x => cerrarAcumulador(x, cortes.length > 0))
                    .sort((x, y) => x.etiqueta.localeCompare(y.etiqueta, "es", { sensitivity: "base" }))
            });
        }

        return {
            global, secciones,
            fechaUltimoCorte,
            diasConDato: cortes.length,
            hayDatos: cortes.length > 0
        };
    }

    /* ------------------------------------------------------------
       4. TENDENCIA
       ------------------------------------------------------------ */

    /* Agrupa los cortes guardados según el filtro activo y devuelve los
       últimos N. SOLO se aceptan cortes de la métrica «lineas»: los antiguos
       de bombas no se reinterpretan como líneas. */
    /* ------------------------------------------------------------
       4. TENDENCIA: calendario completo, agrupación y huecos
       ------------------------------------------------------------
       La gráfica NO se construye solo con las fechas que tienen registro: eso
       escondería los huecos y uniría días que no son consecutivos. Se genera el
       calendario completo del rango y cada casilla es:

         · con dato   → { operatividad, operativas, total, ... }  (azul)
         · sin dato   → { operatividad: null, sinDatos: true }    (rojo en base)
         · futuro     → { operatividad: null, futuro: true }      (sin marca)

       Agrupar por semana/mes/año suma líneas operativas y líneas totales de los
       cortes diarios válidos del grupo. Nunca se promedian porcentajes ni se
       pondera un día por tener más envíos. Los ceros gráficos de la capa de
       ausencia no entran en ningún cálculo.
       ------------------------------------------------------------ */

    /* Fecha de hoy en Bogotá, ya disponible; aquí solo se comparan cadenas. */
    function esFuturo(iso) {
        return iso > hoyBogota();
    }

    /* Número de semana ISO-8601 y año ISO de una fecha. Un año puede tener 53
       semanas: se deduce del jueves de esa semana. */
    function semanaIso(iso) {
        const p = partesIso(iso);
        if (!p) return null;
        const f = new Date(Date.UTC(p.y, p.m - 1, p.d));
        const dow = (f.getUTCDay() + 6) % 7;              // 0 = lunes
        /* Jueves de la semana en curso: define a qué año ISO pertenece. */
        const jueves = new Date(f.getTime() + (3 - dow) * 86400000);
        const anioIso = jueves.getUTCFullYear();
        const unoEne = new Date(Date.UTC(anioIso, 0, 1));
        const dowEne = (unoEne.getUTCDay() + 6) % 7;
        const primerJueves = new Date(unoEne.getTime() + (3 - dowEne) * 86400000);
        const semana = Math.round((jueves - primerJueves) / (7 * 86400000)) + 1;
        return { anio: anioIso, semana, lunes: lunesDeIso(iso) };
    }

    /* Rótulo corto «S07». */
    function etiquetaSemana(iso) {
        const s = semanaIso(iso);
        return s ? "S" + String(s.semana).padStart(2, "0") : "";
    }

    /* Lista de días del rango, ambos inclusive. */
    function diasDelRango(desde, hasta) {
        const dias = [];
        if (!partesIso(desde) || !partesIso(hasta) || desde > hasta) return dias;
        let cursor = desde;
        let guarda = 0;
        while (cursor <= hasta && guarda++ < 4000) {
            dias.push(cursor);
            cursor = sumarDiasIso(cursor, 1);
        }
        return dias;
    }

    /* Clave de agrupación de una fecha según la granularidad. */
    function claveDeGrupo(iso, gran) {
        const p = partesIso(iso);
        if (!p) return null;
        if (gran === "semana") {
            const s = semanaIso(iso);
            return s ? "S" + s.anio + "-" + String(s.semana).padStart(2, "0") : null;
        }
        if (gran === "mes") return iso.slice(0, 7);
        if (gran === "anio") return String(p.y);
        return iso;                                       // día
    }

    /* Etiqueta del eje para una clave de grupo. */
    function etiquetaDeGrupo(clave, gran, isoRepresentativo) {
        if (gran === "semana") {
            const m = /^S(\d{4})-(\d{2})$/.exec(clave);
            return m ? "S" + m[2] : clave;
        }
        if (gran === "mes") return mesCorto(clave + "-01");
        if (gran === "anio") return clave;
        return diaCorto(isoRepresentativo);
    }

    /* Construye el calendario completo y agrupa. Devuelve una casilla por
       unidad del rango, con los puntos REALES y los huecos marcados. */
    function calendarioDeTendencia(diarios, desde, hasta, gran) {
        const porFecha = new Map();
        (diarios || []).forEach(d => porFecha.set(d.fecha, d));

        const hoy = hoyBogota();
        const grupos = new Map();     // clave → { claves, orden, dias, reales }

        diasDelRango(desde, hasta).forEach(fecha => {
            const clave = claveDeGrupo(fecha, gran);
            if (!clave) return;
            if (!grupos.has(clave)) {
                grupos.set(clave, {
                    clave, orden: fecha, dias: 0, diasConDato: 0,
                    operativas: 0, total: 0, futuros: 0,
                    sumaDisp: 0, nDisp: 0, diasConDisp: 0
                });
            }
            const g = grupos.get(clave);
            g.dias += 1;
            const dia = porFecha.get(fecha);
            if (dia) {
                g.diasConDato += 1;
                g.operativas += dia.operativas;
                g.total += dia.total;
                /* La disponibilidad se agrega sumando los acumulados de
                   líneas-día de los cortes válidos del grupo, no promediando
                   promedios: así una semana con días de 5 y de 20 líneas pesa
                   correctamente. */
                if (dia.sumaDisp != null && dia.nDisp) {
                    g.sumaDisp += dia.sumaDisp;
                    g.nDisp += dia.nDisp;
                }
            } else if (esFuturo(fecha)) {
                g.futuros += 1;
            }
        });

        return Array.from(grupos.values())
            .sort((a, b) => a.orden.localeCompare(b.orden))
            .map(g => {
                const conDato = g.diasConDato > 0 && g.total > 0;
                const todoFuturo = g.futuros === g.dias;
                return {
                    clave: g.clave,
                    fecha: g.orden,
                    etiqueta: etiquetaDeGrupo(g.clave, gran, g.orden),
                    dias: g.dias,
                    diasConDato: g.diasConDato,
                    total: conDato ? g.total : 0,
                    operativas: conDato ? g.operativas : 0,
                    operatividad: conDato
                        ? Math.round((g.operativas / g.total) * 1000) / 10
                        : null,
                    /* Disponibilidad del intervalo: promedio sobre TODAS las
                       líneas-día válidas del grupo. null = sin información de
                       horas en todo el intervalo. */
                    disponibilidad: g.nDisp
                        ? Math.round((g.sumaDisp / g.nDisp) * 10) / 10
                        : null,
                    lineasConDisp: g.nDisp,
                    sinDatos: !conDato && !todoFuturo,
                    futuro: todoFuturo,
                    parcial: conDato && g.diasConDato < g.dias,
                    futuros: g.futuros
                };
            });
    }

    /* Tendencia del período seleccionado sobre la serie histórica REAL. */
    function construirTendencia(serie, f, ventana) {
        const serieOk = serie || [];
        const gran = (ventana && ventana.gran) || periodo.gran;
        const rango = rangoDisponible(serieOk);
        const desde = (ventana && ventana.desde) || "";
        const hasta = (ventana && ventana.hasta) || "";

        const diarios = tendenciaDeSerie(serieOk, f, desde, hasta);
        const puntos = calendarioDeTendencia(diarios, desde, hasta, gran);
        const conDato = puntos.filter(p => p.operatividad != null);

        return {
            puntos,
            gran,
            desde,
            hasta,
            rango,
            diasConDato: conDato.length,
            diasSinDato: puntos.filter(p => p.sinDatos).length,
            etiqueta: etiquetaPeriodo(desde, hasta),
            hayDatos: conDato.length > 0,
            nota: notaPeriodo(puntos, gran, desde, hasta, rango)
        };
    }

    /* Explica la cobertura sin inventar valores ni presentarla como falla.
       Se separan tres cosas distintas:
         · intervalos con información,
         · intervalos transcurridos SIN información (huecos reales),
         · intervalos futuros (todavía no medibles, no son fallas).
       En «Día» se informa además el conteo de días, que es lo que el usuario
       pidió ver («21 de 26 días transcurridos con información»). */
    function notaPeriodo(puntos, gran, desde, hasta, rango) {
        const conDato = puntos.filter(p => p.operatividad != null).length;
        const sinDato = puntos.filter(p => p.sinDatos).length;
        const futuros = puntos.filter(p => p.futuro).length;
        const total = puntos.length;

        if (!rango) {
            return "No hay registro diario disponible para reconstruir la tendencia.";
        }
        if (!conDato) {
            return "Ningún " + unidadDeGran(gran) + " del período tiene registro. " +
                "El registro diario cubre del " + diaCorto(rango.desde) +
                " al " + diaCorto(rango.hasta) + ".";
        }

        const u = total === 1 ? unidadDeGran(gran) : unidadDeGran(gran, true);
        const partes = [];

        if (!sinDato && !futuros) return "";

        partes.push(conDato + " de " + (conDato + sinDato) + " " + u +
            " transcurridos con información");
        if (sinDato) {
            partes.push(sinDato + " sin registro");
        }
        if (futuros) {
            partes.push(futuros + (futuros === 1 ? " futuro" : " futuros") +
                ", todavía no medibles");
        }
        return "Cobertura: " + partes.join(" · ") +
            ". Las marcas rojas de la base son ausencia de datos, no 0 %.";
    }

    function unidadDeGran(gran, plural) {
        const u = gran === "dia" ? "día" : gran === "semana" ? "semana"
            : gran === "mes" ? "mes" : "año";
        if (!plural) return u;
        return u === "mes" ? "meses" : u + "s";
    }

    /* Traduce el nombre escrito en un corte al id de CONFIG.tajos. */
    function nombreATajoId(nombre) {
        const clave = normalizarClaveArea(nombre);
        const t = (window.CONFIG && CONFIG.tajos || []).find(x =>
            normalizarClaveArea(x.id) === clave || normalizarClaveArea(x.nombre) === clave);
        return t ? t.id : null;
    }

    function hoyIso() {
        const d = new Date();
        const p = n => String(n).padStart(2, "0");
        return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate());
    }

    function ahoraTexto() {
        const d = new Date();
        const p = n => String(n).padStart(2, "0");
        return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()) +
            " " + p(d.getHours()) + ":" + p(d.getMinutes());
    }

    /* ============================================================
       SERIE HISTÓRICA REAL DE LÍNEAS COMPLETAS
       ============================================================
       La tendencia NO se limita a los cortes que genera este reporte: se
       reconstruye desde BomRegistrosForm, que es la fuente operativa real.

       Cada fila del formulario es una POSICIÓN reportada en una fecha. La
       posición se identifica con `ESTACION` (ESTAxxx), no con el código de la
       bomba: así se respeta qué equipo estaba instalado cada día y no se
       aplican las asignaciones actuales a fechas pasadas.

       Cadena de resolución:
         ESTACION (ESTAxxx) → BomEstaciones.bomba → estación del mapa → tramo
       Si la posición no se puede resolver se intenta el código de bomba como
       respaldo; si tampoco, la fila se descarta (no se inventa un estado).
       ============================================================ */

    /* Fecha de HOY en la zona horaria de Colombia (UTC−5, sin horario de
       verano). No se usan literales de año ni de mes. */
    function hoyBogota() {
        try {
            return new Intl.DateTimeFormat("en-CA", {
                timeZone: "America/Bogota",
                year: "numeric", month: "2-digit", day: "2-digit"
            }).format(new Date());
        } catch (e) {
            return hoyIso();
        }
    }

    function partesIso(iso) {
        const m = String(iso || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
        return m ? { y: +m[1], m: +m[2], d: +m[3] } : null;
    }

    function isoDePartes(y, m, d) {
        /* Date.UTC normaliza los desbordes (día 0, mes 13…). */
        const f = new Date(Date.UTC(y, m - 1, d));
        const p = n => String(n).padStart(2, "0");
        return f.getUTCFullYear() + "-" + p(f.getUTCMonth() + 1) + "-" + p(f.getUTCDate());
    }

    function sumarDiasIso(iso, n) {
        const p = partesIso(iso);
        if (!p) return iso;
        return isoDePartes(p.y, p.m, p.d + n);
    }

    /* Lunes de la semana de una fecha. Misma definición que el filtro de las
       otras vistas del mapa: semana ISO (lunes a domingo). */
    function lunesDeIso(iso) {
        const p = partesIso(iso);
        if (!p) return iso;
        const f = new Date(Date.UTC(p.y, p.m - 1, p.d));
        const dow = (f.getUTCDay() + 6) % 7;   // 0 = lunes
        return sumarDiasIso(iso, -dow);
    }

    function mesCorto(iso) {
        const MESES = ["ene", "feb", "mar", "abr", "may", "jun",
            "jul", "ago", "sep", "oct", "nov", "dic"];
        const p = partesIso(iso);
        return p ? MESES[p.m - 1] : "";
    }

    function diaCorto(iso) {
        const p = partesIso(iso);
        return p ? String(p.d).padStart(2, "0") + "/" + String(p.m).padStart(2, "0") : "";
    }

    /* Etiqueta larga para la cabecera del período. */
    function etiquetaPeriodo(desde, hasta) {
        const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio",
            "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
        const a = partesIso(desde), b = partesIso(hasta);
        if (!a || !b) return "";
        if (desde === hasta) return diaCorto(desde) + " de " + MESES[a.m - 1] + " de " + a.y;
        if (a.y === b.y && a.m === b.m) {
            return diaCorto(desde) + " – " + diaCorto(hasta) + " de " + MESES[a.m - 1] + " de " + a.y;
        }
        if (a.y === b.y) {
            return diaCorto(desde) + " " + mesCorto(desde) + " – " +
                diaCorto(hasta) + " " + mesCorto(hasta) + " de " + a.y;
        }
        return diaCorto(desde) + " " + mesCorto(desde) + " " + a.y + " – " +
            diaCorto(hasta) + " " + mesCorto(hasta) + " " + b.y;
    }

    /* ------------------------------------------------------------
       Ventanas por granularidad
       ------------------------------------------------------------
       Cada pestaña abre SIEMPRE un contexto previsible, sin importar de
       qué pestaña se venga (antes, al volver a «Día» desde «Año» se abría
       enero del año y la gráfica quedaba vacía):

         Día    → el último mes con datos (el mes actual si hay datos de hoy)
         Semana → las últimas 10 semanas ISO
         Mes    → todos los meses del año del ancla, ene .. dic
         Año    → los años con registros hasta el año del ancla

       El «hasta» puede caer en el futuro: esos días se marcan como FUTUROS,
       nunca como ausencia de información ni como 0 %.
       ------------------------------------------------------------ */
    /* Las pestañas controlan la AGRUPACIÓN real de los datos, no solo la
       ventana: cada punto es un día, una semana ISO, un mes o un año. */
    const GRANS_REPORTE = [
        { id: "dia", etiqueta: "Día", titulo: "Un punto por día del mes seleccionado" },
        { id: "semana", etiqueta: "Semana", titulo: "Un punto por semana ISO; se muestran las últimas 10" },
        { id: "mes", etiqueta: "Mes", titulo: "Un punto por mes del año seleccionado" },
        { id: "anio", etiqueta: "Año", titulo: "Un punto por año del rango consultado" }
    ];

    /* Semanas ISO visibles en la pestaña «Semana». */
    const SEMANAS_VISIBLES = 10;
    /* Años hacia atrás que se abren en la vista «Año» cuando se quiere un
       mínimo de contexto. Se calcula desde los datos: no inventa mediciones. */
    const ANIOS_MINIMOS = 1;

    function ventanaDeGran(gran, ancla) {
        /* `p` siempre es válido: si el ancla no es una fecha ISO se usa hoy.
           Antes la rama de semana usaba `ancla` en crudo y podía fallar con
           una cadena vacía. */
        const p = partesIso(ancla) || partesIso(hoyBogota());
        let desde, hasta;

        if (gran === "dia") {
            /* Día → el mes del ancla completo. Los días posteriores a hoy se
               marcan como futuros, NO como ausencia de información. */
            desde = isoDePartes(p.y, p.m, 1);
            hasta = isoDePartes(p.y, p.m + 1, 0);
        } else if (gran === "semana") {
            /* Semana → las últimas 10 semanas ISO, cerrando en la del ancla. */
            const lunesAncla = semanaIso(isoDePartes(p.y, p.m, p.d)).lunes;
            desde = sumarDiasIso(lunesAncla, -7 * (SEMANAS_VISIBLES - 1));
            hasta = sumarDiasIso(lunesAncla, 6);
        } else if (gran === "mes") {
            /* Mes → el año del ancla completo, de enero a diciembre. */
            desde = isoDePartes(p.y, 1, 1);
            hasta = isoDePartes(p.y, 12, 31);
        } else {
            /* Año → un punto por año con registros, hasta el año del ancla. */
            const r = rangoDisponible((datosActuales && datosActuales.serie) || []);
            const anioDato = r ? partesIso(r.desde).y : p.y;
            desde = isoDePartes(Math.min(anioDato, p.y - (ANIOS_MINIMOS - 1)), 1, 1);
            hasta = isoDePartes(p.y, 12, 31);
        }

        return { desde, hasta };
    }

    /* ------------------------------------------------------------
       Reconstrucción de la serie histórica
       ------------------------------------------------------------ */

    /* Todos los tramos de una definición, incluida la agrupación L5/L6. */
    function tramosDeDefinicion(def) {
        const set = new Set(def.tramos || []);
        (def.entradas || []).forEach(e => (e.tramos || []).forEach(t => set.add(t)));
        (def.tramosCompartidos || []).forEach(t => set.add(t));
        return set;
    }

    /* Índices para pasar de una fila del formulario a su línea completa. */
    function indicesHistoricos(estaciones, mapaEstaciones) {
        const defs = (window.CONFIG && CONFIG.lineasCompletas) || [];
        const lineasPorTramo = new Map();
        defs.forEach(def => {
            tramosDeDefinicion(def).forEach(tramo => {
                if (!lineasPorTramo.has(tramo)) lineasPorTramo.set(tramo, []);
                lineasPorTramo.get(tramo).push(def);
            });
        });

        /* Bomba → tramo, a través de la estación actual del mapa. */
        const tramoPorBomba = new Map();
        const estacionPorBomba = new Map();
        (estaciones || []).forEach(est => {
            const id = String(est.id || "");
            if (!id || !est.lineaId) return;
            tramoPorBomba.set(id, String(est.lineaId));
            estacionPorBomba.set(id, est);
        });

        /* Bomba → TODAS las líneas que la usan, resuelto con la MISMA función
           que el indicador actual (`equiposDeDefinicion`). Es imprescindible:
           una bomba compartida entre dos líneas se asigna por tramo a una sola,
           y entonces el corte histórico de la otra línea perdía la bomba y su
           disponibilidad no coincidía con la del indicador actual. */
        const lineasPorBomba = new Map();
        const resolver = (window.App && typeof App.equipoVigenteDePosicion === "function"
            ? App.equipoVigenteDePosicion
            : () => null);
        defs.forEach(def => {
            let equipos = [];
            try {
                equipos = equiposDeDefinicion(def, estaciones, resolver) || [];
            } catch (e) {
                equipos = [];
            }
            equipos.forEach(e => {
                const codigo = String((e && e.codigo) || "").trim();
                if (!codigo) return;
                if (!lineasPorBomba.has(codigo)) lineasPorBomba.set(codigo, []);
                const lista = lineasPorBomba.get(codigo);
                if (lista.indexOf(def) === -1) lista.push(def);
            });
        });

        /* ESTACION (ESTAxxx) → tramo. La posición es lo estable: una bomba
           puede cambiar, el puesto no. */
        const tramoPorEstacion = new Map();
        Object.keys(mapaEstaciones || {}).forEach(esta => {
            const bomba = String((mapaEstaciones[esta] || {}).bomba || "");
            const tramo = tramoPorBomba.get(bomba);
            if (tramo) tramoPorEstacion.set(esta, tramo);
        });

        /* Vía CATÁLOGO: se conserva únicamente para estaciones que SÍ están en
           el mapa. Las que solo existen en `BomMapaEstaciones` no forman parte
           del informe, por eso no se indexan aquí. */
        Object.keys(mapaEstaciones || {}).forEach(esta => {
            const fila = mapaEstaciones[esta] || {};
            const tramo = String(fila.linea || "").trim();
            if (!tramo) return;
            if (!lineasPorTramo.has(tramo)) return;
            const bomba = String(fila.bomba || "").trim();
            /* Solo si la bomba ya es una estación del mapa. */
            if (!bomba || !tramoPorBomba.has(bomba)) return;
            if (!tramoPorEstacion.has(esta)) tramoPorEstacion.set(esta, tramo);
        });

        return { lineasPorTramo, tramoPorBomba, tramoPorEstacion, lineasPorBomba, defs };
    }

    /* Serie por fecha: { fecha, lineas: [{ id, tajoOrigen, areaId, estado }] }.
       Solo se incluye una línea el día que tiene al menos una posición
       reportada; sin datos no hay punto. */
    function seriesHistoricas(registros, indices) {
        const { lineasPorTramo, tramoPorBomba, tramoPorEstacion, lineasPorBomba } = indices;
        const mapa = mapaDeAreas();
        const porFecha = new Map();

        (registros || []).forEach(r => {
            const fecha = String(r.fecha || "").slice(0, 10);
            if (!partesIso(fecha)) return;

            const estacion = String(r.estacionCodigo || "").trim();
            const bomba = String(r.estacionId || "").trim();

            /* Resolución de la línea, en orden de preferencia:
               1. Bomba en el mapa → TODAS las líneas que la usan (misma vía que
                  el indicador actual, `equiposDeDefinicion`).
               2. Posición (ESTAxxx) → tramo.
               3. Bomba → tramo.
               El paso 1 es el que hace que una bomba compartida entre dos
               líneas alimente a las dos, en vez de a una sola. */
            let defs = (bomba && lineasPorBomba && lineasPorBomba.get(bomba)) || null;
            if (!defs || !defs.length) {
                const tramo = (estacion && tramoPorEstacion.get(estacion))
                    || (bomba && tramoPorBomba.get(bomba));
                if (!tramo) return;                   // posición no resoluble
                defs = lineasPorTramo.get(tramo);
            }
            if (!defs || !defs.length) return;

            if (!porFecha.has(fecha)) porFecha.set(fecha, new Map());
            const delDia = porFecha.get(fecha);

            const estado = normalizarEstadoBomba(r.estadoActual);
            const posicion = (r.estacionCodigo || r.estacionId || "");
            /* Horas del reenvío. Se conservan para poder recalcular la
               disponibilidad de cada fecha con SUS propios datos; usar el
               estado o el valor actual repetiría la cifra de hoy en todo el
               histórico. */
            const horas = {
                op: Number(r.horasOperacion) || 0,
                sb: Number(r.horasStandby) || 0,
                dn: Number(r.horasDown) || 0
            };
            defs.forEach(def => {
                if (!delDia.has(def.id)) {
                    const area = areaDeTajo(def.tajoOrigen, mapa);
                    delDia.set(def.id, {
                        id: def.id,
                        tajoOrigen: def.tajoOrigen,
                        areaId: area ? area.id : "SIN",
                        porPosicion: new Map(),
                        horasPorPosicion: new Map()
                    });
                }
                /* Un reenvío del mismo día para la misma posición reemplaza el
                   estado anterior: nunca se suman dos estados de la misma
                   posición. */
                const linea = delDia.get(def.id);
                linea.porPosicion.set(posicion, estado);
                /* Las HORAS sí se acumulan, igual que en `disponibilidadPorBomba`:
                   un turno puede llegar partido en varios envíos y sumarlos es
                   lo correcto. Sobrescribirlas daría una disponibilidad
                   distinta a la del indicador actual para el mismo corte. */
                const acc = linea.horasPorPosicion.get(posicion);
                if (acc) {
                    acc.op += horas.op;
                    acc.sb += horas.sb;
                    acc.dn += horas.dn;
                } else {
                    linea.horasPorPosicion.set(posicion, { op: horas.op, sb: horas.sb, dn: horas.dn });
                }
            });
        });

        return Array.from(porFecha.entries())
            .map(([fecha, mapaLineas]) => ({
                fecha,
                lineas: Array.from(mapaLineas.values()).map(l => {
                    /* Disponibilidad de la línea EN ESA FECHA: se combinan las
                       horas de sus posiciones con la topología de la línea
                       (serie/paralelo), igual que la ficha del mapa. Se calcula
                       aquí, una vez por corte, para que el histórico use sus
                       propios datos y no el valor de hoy. */
                    const disponibilidadesPosicion = [];
                    l.horasPorPosicion.forEach(h => {
                        const total = h.op + h.sb + h.dn;
                        if (total > 0) disponibilidadesPosicion.push((h.op + h.sb) / total);
                    });
                    const serie = combinarSerie(disponibilidadesPosicion);
                    return {
                        id: l.id,
                        tajoOrigen: l.tajoOrigen,
                        areaId: l.areaId,
                        estado: consolidarEstadoLinea(Array.from(l.porPosicion.values())),
                        /* null cuando esa línea no tiene horas reportadas ese
                           día. Es ausencia, no 0 %. */
                        disponibilidad: serie.valor == null ? null : serie.porcentaje
                    };
                })
            }))
            .sort((a, b) => a.fecha.localeCompare(b.fecha));
    }

    /* Agrega la serie al rango y filtros activos.
       Devuelve los CORTES DIARIOS válidos del rango, con líneas totales,
       operativas y porcentaje. Un día sin registros NO se rellena: la ausencia
       se representa en la capa visual, nunca como un 0 %. */
    function tendenciaDeSerie(serie, f, desde, hasta) {
        const selTajos = (f.tajos || []).filter(Boolean);
        const selLineas = (f.lineas || []).filter(Boolean);
        const soloDatos = f.soloConDatos === true;
        /* Con «solo con datos» se congelan las líneas que hoy tienen horas
           reportadas: el corte histórico se arma con esas, no con el estado
           actual de las bombas. */
        const conDatos = soloDatos
            ? new Set(((datosActuales && datosActuales.lineas) || [])
                .filter(l => disponibilidadDeLinea(l).valor != null)
                .map(l => l.id))
            : null;
        const puntos = [];

        (serie || []).forEach(corte => {
            if (desde && corte.fecha < desde) return;
            if (hasta && corte.fecha > hasta) return;

            let total = 0, operativas = 0;
            /* Disponibilidad del corte: promedio aritmético de las
               disponibilidades de las líneas que SÍ tienen horas ese día.
               Un 0 % real entra; una línea sin horas no se convierte en 0. */
            let sumaDisp = 0;
            let nDisp = 0;
            corte.lineas.forEach(l => {
                if (f.area && f.area !== "TODOS" && l.areaId !== f.area) return;
                if (selTajos.length && selTajos.indexOf(l.tajoOrigen) === -1) return;
                if (selLineas.length && selLineas.indexOf(l.id) === -1) return;
                if (conDatos && !conDatos.has(l.id)) return;
                total += 1;
                if (l.estado === "operativo") operativas += 1;
                if (l.disponibilidad != null) {
                    sumaDisp += l.disponibilidad;
                    nDisp += 1;
                }
            });
            if (!total) return;                       // sin líneas ⇒ sin punto
            puntos.push({
                fecha: corte.fecha,
                total,
                operativas,
                operatividad: Math.round((operativas / total) * 1000) / 10,
                /* null cuando ninguna línea del alcance tiene horas en esa
                   fecha: es ausencia de información, no 0 %. */
                disponibilidad: nDisp
                    ? Math.round((sumaDisp / nDisp) * 10) / 10
                    : null,
                /* Se conservan los acumulados crudos para que las agrupaciones
                   semanales/mensuales promedien sobre TODAS las líneas-día y no
                   sobre promedios ya promediados. */
                sumaDisp: sumaDisp,
                nDisp: nDisp
            });
        });

        return puntos;
    }

    /* Rango real disponible en la fuente, para recortar y para informar. */
    function rangoDisponible(serie) {
        if (!serie || !serie.length) return null;
        return { desde: serie[0].fecha, hasta: serie[serie.length - 1].fecha };
    }

    /* ------------------------------------------------------------
       Período de la tendencia: ventana inicial y navegación
       ------------------------------------------------------------ */

    /* Ancla del período: hoy en Colombia, recortado al último dato real. Se
       usa el último dato porque no tiene sentido abrir un mes vacío. */
    function anclaPeriodo() {
        const hoy = hoyBogota();
        const rango = rangoDisponible((datosActuales && datosActuales.serie) || []);
        if (!rango) return hoy;
        if (rango.hasta > hoy) return hoy;
        /* Si hoy ya tiene datos, se abre en hoy; si no, en el último dato. */
        const tieneHoy = (datosActuales.serie || []).some(d => d.fecha === hoy);
        return tieneHoy ? hoy : rango.hasta;
    }

    /* Ventana por defecto de la granularidad activa. */
    function ventanaPeriodo(gran, ancla) {
        const a = ancla || anclaPeriodo();
        return ventanaDeGran(gran || periodo.gran, a);
    }

    /* Al abrir: agrupación «Día» y mes actual. */
    function fijarVentanaInicial() {
        const gran = "dia";
        const v = ventanaPeriodo(gran, hoyBogota());
        periodo.gran = gran;
        periodo.desde = v.desde;
        periodo.hasta = v.hasta;
        periodo.modo = "auto";
    }

    /* Flechas: en Día cambian de mes; en Semana, de bloque de 10 semanas; en
       Mes y Año, de año. Siempre se recoloca la ventana completa para que la
       pestaña activa siga mostrando su contexto previsible. */
    function desplazarPeriodo(direccion) {
        const p = partesIso(periodo.modo === "personalizado"
            ? periodo.desde
            : (periodo.gran === "semana" ? periodo.hasta : periodo.desde));
        if (!p) return;

        let ancla;
        if (periodo.gran === "dia") {
            ancla = isoDePartes(p.y, p.m + direccion, 1);
        } else if (periodo.gran === "semana") {
            ancla = sumarDiasIso(periodo.desde, 7 * SEMANAS_VISIBLES * direccion);
        } else {
            ancla = isoDePartes(p.y + direccion, 1, 1);
        }
        const v = ventanaPeriodo(periodo.gran, ancla);
        periodo.desde = v.desde;
        periodo.hasta = v.hasta;
        periodo.modo = direccion < 0 ? "atras" : "adelante";
        render();
    }

    /* Cambio de agrupación. Se ancla en el ÚLTIMO dato visible para que al
       volver a «Día» nunca se aterrice en un mes vacío: el ancla es el fin del
       rango actual, recortado a hoy. */
    function cambiarGranularidad(gran) {
        if (!GRANS_REPORTE.some(g => g.id === gran)) return;
        const hoy = hoyBogota();
        let ancla = periodo.hasta || hoy;
        if (ancla > hoy) ancla = hoy;
        if (!partesIso(ancla)) ancla = hoy;

        periodo.gran = gran;
        const v = ventanaPeriodo(gran, ancla);
        periodo.desde = v.desde;
        periodo.hasta = v.hasta;
        periodo.modo = "auto";
        render();
    }

    /* Rango escrito a mano. Marca «personalizado» para que las flechas sepan
       que deben desplazar la misma amplitud. */
    function aplicarRangoManual(desde, hasta) {
        if (!partesIso(desde) || !partesIso(hasta)) return;
        let d = desde, h = hasta;
        if (d > h) { const t = d; d = h; h = t; }
        periodo.desde = d;
        periodo.hasta = h;
        periodo.modo = "personalizado";
        render();
    }

    /* «Restablecer» vuelve a «Día» con el mes actual, sin tocar área ni tajos. */
    function restablecerPeriodo() {
        periodo.gran = "dia";
        const v = ventanaPeriodo("dia", hoyBogota());
        periodo.desde = v.desde;
        periodo.hasta = v.hasta;
        periodo.modo = "auto";
        render();
    }

    /* Rótulo del período activo. */
    function etiquetaPeriodoActivo() {
        if (periodo.modo === "personalizado") {
            return "Personalizado · " + etiquetaPeriodo(periodo.desde, periodo.hasta);
        }
        if (periodo.gran === "dia") return etiquetaMes(periodo.desde);
        if (periodo.gran === "semana") {
            return "Últimas " + SEMANAS_VISIBLES + " semanas · "
                + etiquetaSemana(periodo.desde) + " – " + etiquetaSemana(periodo.hasta);
        }
        if (periodo.gran === "mes") return "Año " + periodo.desde.slice(0, 4);
        if (periodo.gran === "anio") {
            const a = periodo.desde.slice(0, 4), b = periodo.hasta.slice(0, 4);
            return a === b ? "Año " + a : a + " – " + b;
        }
    }

    /* ------------------------------------------------------------
       5. CARGA
       ------------------------------------------------------------ */

    function cargar() {
        const miPeticion = ++peticion;
        cargando = true;

        /* Copia congelada: todo lo que se pinta y se exporta sale de aquí.
           Una sincronización en vivo no cambia los números a mitad de la
           exportación. Las líneas se resuelven DESPUÉS de tener el catálogo,
           porque las que no están en el mapa solo existen en
           `BomMapaEstaciones`. */
        const generado = ahoraTexto();

        const terminar = (serie, aviso, dispPorBomba, fechaDisp, fechaHoras) => {
            if (miPeticion !== peticion) return;
            cargando = false;
            /* Se resuelven aquí, con `catalogo` ya construido. */
            const lineas = lineasCompletas();
            const fechaCorte = fechaDeCorte(lineas);
            datosActuales = {
                lineas,
                generado,
                fechaCorte,
                /* Última fecha con REGISTRO DE HORAS. Es una fecha distinta
                   del corte operativo (que sale de los eventos de estado):
                   el encabezado las muestra por separado para no dar a
                   entender que el estado de las líneas es de ese día. */
                fechaRegistroHoras: fechaHoras || "",
                serie: serie || [],
                dispPorBomba: dispPorBomba || new Map(),
                fechaDisponibilidad: fechaDisp || "",
                avisoTendencia: aviso || ""
            };
            fijarVentanaInicial();
            guardarCortesDelDia(lineas, fechaCorte);
            render();
        };

        const api = window.SPApi;
        if (!api || typeof api.getHistoricoForm !== "function" || !api.puedeConsultar || !api.puedeConsultar()) {
            evidenciasEstado = construirEvidenciasEstado([], []);
            terminar([], "Sin conexión con SharePoint: la tendencia no puede reconstruirse.", null, "", "");
            return;
        }

        /* La serie histórica sale del registro diario real, NO de los cortes
           que genera este reporte. Así octubre y noviembre aparecen sin que
           nadie tenga que haber abierto el informe antes.

           La BITÁCORA DE ESTADOS se lee en paralelo: es la fuente del estado
           operativo al corte (ver 3.1.b). Si falla, el reporte sigue
           funcionando con el formulario y la condición de BomEstaciones. */
        const leerBitacora = (typeof api.getHistorialBitacoraEstados === "function")
            ? api.getHistorialBitacoraEstados().catch(() => [])
            : Promise.resolve([]);
        Promise.all([
            api.getHistoricoForm().catch(error => ({ error })),
            (typeof api.getMapaEstaciones === "function"
                ? api.getMapaEstaciones().catch(() => ({}))
                : Promise.resolve({})),
            leerBitacora
        ]).then(([registros, mapaEstaciones, bitacora]) => {
            if (miPeticion !== peticion) return;
            if (registros && registros.error) {
                terminar([], "No se pudo leer el registro diario: " +
                    (registros.error.message || "error desconocido") +
                    ". La tendencia no está disponible.", null, "", "");
                return;
            }
            const indices = indicesHistoricos(estacionesDelMapa(), mapaEstaciones || {});
            const serie = seriesHistoricas(registros, indices);

            /* Evidencia de estado por bomba: bitácora + formulario + base. */
            evidenciasEstado = construirEvidenciasEstado(registros, bitacora);

            /* Disponibilidad por bomba: sale de las HORAS del último reporte
               diario válido de cada bomba física. Es independiente del estado
               actual y del histórico usado para la tendencia. */
            const dispPorBomba = disponibilidadPorBomba(registros);
            const fechasDisp = Array.from(dispPorBomba.values()).map(d => d.fecha).sort();
            const fechaDisp = fechasDisp.length ? fechasDisp[fechasDisp.length - 1] : "";

            const rango = rangoDisponible(serie);
            let aviso = "";
            if (!serie.length) {
                /* Sin mensaje técnico al usuario: se informa en lenguaje llano
                   y el detalle queda en la consola. */
                console.warn("[Reporte] La serie histórica quedó vacía: las posiciones del registro diario no cruzan con CONFIG.lineasCompletas.");
                aviso = "Todavía no hay historial suficiente para dibujar la tendencia.";
            } else {
                const meses = new Set(serie.map(s => s.fecha.slice(0, 7)));
                if (meses.size < 2) {
                    aviso = "Solo hay registros de " + etiquetaMes(serie[0].fecha) +
                        ". La tendencia se irá completando con los meses siguientes.";
                }
                if (rango && rango.hasta < hoyBogota()) {
                    aviso = (aviso ? aviso + " " : "") +
                        "El último dato disponible es del " + diaCorto(rango.hasta) + ".";
                }
            }
            terminar(serie, aviso, dispPorBomba, fechaDisp,
                rango && rango.hasta ? rango.hasta : "");
        }).catch(error => {
            console.warn("[Reporte] Serie histórica: " + (error && error.message ? error.message : error));
            terminar([], "No se pudo consultar el registro diario. La tendencia no está disponible.", null, "", "");
        });
    }

    /* Nombre largo del mes de una fecha ISO. */
    function etiquetaMes(iso) {
        const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio",
            "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
        const p = partesIso(iso);
        return p ? MESES[p.m - 1] + " de " + p.y : "";
    }

    /* Fecha de corte: el último día con datos. Se distingue de la fecha de
       generación del documento, que es siempre "ahora". */
    function fechaDeCorte(lineas) {
        let max = "";
        (lineas || []).forEach(l => {
            (l.equipos || []).forEach(e => {
                const f = String(e.estadoFecha || "").slice(0, 10);
                if (f && f > max) max = f;
            });
        });
        return max || hoyIso();
    }

    /* Guarda el corte del día (una fila por área/tajo) sin duplicar.
       La clave incluye la MÉTRICA y la VERSIÓN del criterio, así un corte de
       líneas nunca sobrescribe uno de bombas con la misma fecha/área/tajo. */
    function guardarCortesDelDia(lineas, fecha) {
        const cfg = CFG();
        const api = window.SPApi;
        if (!cfg.guardarCortes) return;
        if (!api || typeof api.guardarCorteReporte !== "function") return;
        if (!api.puedeConsultar || !api.puedeConsultar()) return;

        /* Se guarda el desglose completo, sin filtros: el filtro se aplica al
           leer. Así un mismo corte sirve para cualquier combinación. */
        const agregado = agregar(lineas);
        const filas = [];
        agregado.secciones.forEach(sec => {
            sec.filas.forEach(f => {
                filas.push({
                    metrica: "lineas",
                    criterio: "linea-completa-v1",
                    fecha,
                    area: sec.id === "SIN" ? "" : sec.nombre,
                    tajo: f.tajoId || "",
                    total: f.total,
                    operativas: f.operativas,
                    standby: f.standby,
                    down: f.down,
                    enProceso: f.enProceso,
                    sinEstado: f.sinEstado,
                    operatividad: f.operatividad == null ? 0 : f.operatividad
                });
            });
        });

        filas.forEach(fila => {
            api.guardarCorteReporte(fila).catch(error => {
                console.warn("[Reporte] No se pudo guardar el corte: " + error.message);
            });
        });
    }

    /* ------------------------------------------------------------
       6. RENDER DEL MODAL
       ------------------------------------------------------------ */

    function crearModal() {
        if (modal) return modal;
        const el = document.createElement("div");
        el.className = "reporte-overlay";
        el.setAttribute("role", "dialog");
        el.setAttribute("aria-modal", "true");
        el.setAttribute("aria-label", "Reporte operativo de líneas de bombeo");
        el.hidden = true;
        el.innerHTML = `
            <div class="reporte-modal" role="document">
                <header class="reporte-head" data-reporte-head>
                    <div class="reporte-head-txt">
                        <h2 id="reporte-titulo">Reporte operativo de líneas de bombeo</h2>
                        <p class="reporte-meta">
                            <span class="reporte-meta-sub">Superintendencia de Energía · Mina Cerrejón</span>
                        </p>
                        <p class="reporte-rango" data-reporte-rango></p>
                        <p class="reporte-cortes" data-reporte-corte></p>
                    </div>
                    <div class="reporte-head-acciones">
                        <button type="button" class="reporte-btn reporte-btn-ico" data-reporte-png
                                title="Descargar PNG" aria-label="Descargar PNG">
                            <i class="fas fa-image" aria-hidden="true"></i><span class="reporte-btn-txt">PNG</span>
                        </button>
                        <button type="button" class="reporte-btn reporte-btn-ico" data-reporte-pdf
                                title="Descargar PDF" aria-label="Descargar PDF">
                            <i class="fas fa-file-pdf" aria-hidden="true"></i><span class="reporte-btn-txt">PDF</span>
                        </button>
                        <button type="button" class="reporte-cerrar" data-reporte-cerrar title="Cerrar" aria-label="Cerrar reporte">
                            <i class="fas fa-times" aria-hidden="true"></i>
                        </button>
                    </div>
                </header>
                <div class="reporte-barra" role="group" aria-label="Filtros del reporte">
                    <button type="button" class="reporte-filtros-toggle" data-reporte-toggle-filtros
                            aria-expanded="false">
                        <i class="fas fa-sliders-h" aria-hidden="true"></i>
                        <span data-reporte-filtros-n>Filtros</span>
                    </button>
                    <div class="reporte-barra-campos" data-reporte-barra-campos>
                        <div class="reporte-campo">
                            <span class="reporte-campo-etq">Área</span>
                            <div class="reporte-chips" data-reporte-areas role="group" aria-label="Filtro de área"></div>
                        </div>
                        <div class="reporte-campo">
                            <span class="reporte-campo-etq">Tajos</span>
                            <div class="reporte-multi" data-reporte-tajos></div>
                        </div>
                        <div class="reporte-campo">
                            <span class="reporte-campo-etq">Líneas</span>
                            <div class="reporte-multi" data-reporte-lineas></div>
                        </div>
                        <div class="reporte-campo">
                            <span class="reporte-campo-etq">Desde</span>
                            <input type="date" class="reporte-fecha" data-rep-desde
                                   aria-label="Período desde">
                        </div>
                        <div class="reporte-campo">
                            <span class="reporte-campo-etq">Hasta</span>
                            <input type="date" class="reporte-fecha" data-rep-hasta
                                   aria-label="Período hasta">
                        </div>
                        <div class="reporte-campo">
                            <span class="reporte-campo-etq">Periodo</span>
                            <div class="reporte-grans" role="tablist" aria-label="Granularidad del período"
                                 data-rep-gran-caja></div>
                        </div>
                        <div class="reporte-campo reporte-campo-nav">
                            <span class="reporte-campo-etq">Ventana</span>
                            <div class="reporte-nav" role="group" aria-label="Navegar el período">
                                <button type="button" class="reporte-nav-btn" data-rep-nav="prev"
                                        aria-label="Período anterior" title="Período anterior">
                                    <i class="fas fa-chevron-left" aria-hidden="true"></i>
                                </button>
                                <span class="reporte-nav-etq" data-rep-nav-etq aria-live="polite"></span>
                                <button type="button" class="reporte-nav-btn" data-rep-nav="next"
                                        aria-label="Período siguiente" title="Período siguiente">
                                    <i class="fas fa-chevron-right" aria-hidden="true"></i>
                                </button>
                            </div>
                        </div>
                        <div class="reporte-campo reporte-campo-reset">
                            <button type="button" class="reporte-btn reporte-btn-ghost reporte-btn-reset" data-rep-reset
                                    title="Volver a los valores por defecto">
                                <i class="fas fa-undo" aria-hidden="true"></i><span>Restablecer</span>
                            </button>
                        </div>
                    </div>
                </div>
                <div class="reporte-cuerpo" data-reporte-cuerpo>
                    <div class="reporte-cargando" data-reporte-cargando>
                        <i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i>
                        <span>Cargando datos del reporte…</span>
                    </div>
                </div>
            </div>`;        document.body.appendChild(el);

        el.querySelectorAll("[data-reporte-cerrar]").forEach(b =>
            b.addEventListener("click", cerrar));
        el.addEventListener("click", ev => { if (ev.target === el) cerrar(); });
        document.addEventListener("keydown", ev => {
            if (ev.key === "Escape" && !el.hidden) cerrar();
        });
        el.querySelector("[data-reporte-png]").addEventListener("click", exportarPNG);
        el.querySelector("[data-reporte-pdf]").addEventListener("click", exportarPDF);

        modal = el;
        return el;
    }

    function abrir() {
        const el = crearModal();
        /* En pantalla completa el navegador solo pinta el subárbol del
           elemento en fullscreen. Si el modal vive en <body>, queda invisible
           aunque el z-index sea alto: se MUEVE al contenedor en fullscreen. */
        const fs = document.fullscreenElement || document.webkitFullscreenElement;
        const destino = fs || document.body;
        if (el.parentNode !== destino) destino.appendChild(el);
        el.hidden = false;
        document.body.classList.add("reporte-abierto");
        datosActuales = null;
        renderCargando();
        cargar();
    }

    function cerrar() {
        if (!modal || modal.hidden) return;
        if (graficaVisible) {
            graficaVisible.destroy();
            graficaVisible = null;
        }
        if (typeof destruirSecado === "function") destruirSecado();
        modal.hidden = true;
        document.body.classList.remove("reporte-abierto");
        /* Se devuelve el modal a <body> para no dejarlo dentro del shell del
           mapa si se salió de pantalla completa con el reporte abierto. */
        const fs = document.fullscreenElement || document.webkitFullscreenElement;
        if (!fs && modal.parentNode && modal.parentNode !== document.body) {
            document.body.appendChild(modal);
        }
        /* No se toca el mapa: zoom, centro, selección y modo de visualización
           se conservan porque nunca se modificaron al abrir el reporte. */
    }

    function renderCargando() {
        const cuerpo = modal.querySelector("[data-reporte-cuerpo]");
        cuerpo.innerHTML = `
            <div class="reporte-cargando">
                <i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i>
                <span>Cargando datos del reporte…</span>
            </div>`;
    }

    function renderError(mensaje) {
        const cuerpo = modal.querySelector("[data-reporte-cuerpo]");
        cuerpo.innerHTML = `
            <div class="reporte-error">
                <i class="fas fa-exclamation-triangle" aria-hidden="true"></i>
                <p>${escapar(mensaje)}</p>
                <button type="button" class="btn btn-sm btn-primary" data-reporte-reintentar>
                    <i class="fas fa-redo" aria-hidden="true"></i> Reintentar
                </button>
            </div>`;
        const btn = cuerpo.querySelector("[data-reporte-reintentar]");
        if (btn) btn.addEventListener("click", () => { renderCargando(); cargar(); });
    }

    function escapar(texto) {
        return String(texto == null ? "" : texto)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }

    /* Cuenta los filtros que modifican el alcance respecto al estado por
       defecto. Se usa para el boton «Filtros (n)» del movil. */
    function contarFiltrosActivos() {
        let n = 0;
        if (filtros.area && filtros.area !== "TODOS") n += 1;
        if ((filtros.tajos || []).length) n += 1;
        if ((filtros.lineas || []).length) n += 1;
        return n;
    }

    /* Texto corto con el alcance vigente, para el boton «Filtros» cuando el
       panel esta colapsado. No altera los filtros: solo los describe. */
    function resumenFiltrosActivos() {
        const partes = [];
        if (filtros.area && filtros.area !== "TODOS") partes.push(textoArea(filtros.area));
        const tajos = filtros.tajos || [];
        if (tajos.length === 1) partes.push(nombreDeTajo(tajos[0]));
        else if (tajos.length > 1) partes.push(tajos.length + " tajos");
        const lineas = (filtros.lineas || []).filter(Boolean);
        if (lineas.length === 1) partes.push(lineas[0]);
        else if (lineas.length > 1) partes.push(lineas.length + " líneas");
        if (!partes.length) return "Todos los datos";
        return partes.join(" · ");
    }

    function pintarFiltros() {
        const cfg = CFG();

        /* --- Chips de área --- */
        const cont = modal.querySelector("[data-reporte-areas]");
        const opciones = [{ id: "TODOS", nombre: "Todos" }].concat(
            (cfg.areas || []).map(a => ({ id: a.id, nombre: a.nombre }))
        );
        /* El rotulo visible se abrevia a N / S para que los tres chips quepan
           en una fila tambien en movil. El nombre completo sigue en aria-label
           y title, y en la tabla/subtotales se conserva «Zona Norte»/«Zona Sur». */
        const siglaArea = o => {
            if (o.id === "TODOS") return o.nombre;
            const n = String(o.nombre || "").trim();
            if (/^norte$/i.test(n)) return "N";
            if (/^sur$/i.test(n)) return "S";
            return n;
        };
        cont.innerHTML = opciones.map(o => `
            <button type="button" class="reporte-chip${filtros.area === o.id ? " is-active" : ""}"
                    data-reporte-area="${escapar(o.id)}"
                    aria-label="${escapar(o.nombre)}" title="${escapar(o.nombre)}"
                    aria-pressed="${filtros.area === o.id ? "true" : "false"}">${escapar(siglaArea(o))}</button>`
        ).join("");
        cont.querySelectorAll("[data-reporte-area]").forEach(btn => {
            btn.addEventListener("click", () => {
                filtros.area = btn.getAttribute("data-reporte-area");
                /* Los tajos del área anterior se descartan: no deben quedar
                   seleccionados de forma oculta fuera del área visible. */
                depurarTajosDelArea();
                renderPronto();
            });
        });

        /* --- Desplegables de tajo y de línea, amarrados entre sí --- */
        enlazarCierreDesplegables();
        pintarDesplegables();

        /* --- [BARRA-SUPERIOR] Desde / Hasta: controles de la barra ---
           Los valores viven en `periodo`. Se sincronizan aqui y se enlazan
           UNA sola vez por nodo (guarda __enlazado), igual que el check. */
        const inpDesde = modal.querySelector("[data-rep-desde]");
        const inpHasta = modal.querySelector("[data-rep-hasta]");
        if (inpDesde) {
            inpDesde.value = periodo.desde || "";
            if (!inpDesde.__enlazado) {
                inpDesde.__enlazado = true;
                inpDesde.addEventListener("change", () => {
                    if (inpDesde.value && inpHasta && inpHasta.value) {
                        aplicarRangoManual(inpDesde.value, inpHasta.value);
                    }
                });
            }
        }
        if (inpHasta) {
            inpHasta.value = periodo.hasta || "";
            if (!inpHasta.__enlazado) {
                inpHasta.__enlazado = true;
                inpHasta.addEventListener("change", () => {
                    if (inpDesde && inpDesde.value && inpHasta.value) {
                        aplicarRangoManual(inpDesde.value, inpHasta.value);
                    }
                });
            }
        }

        /* --- [BARRA-SUPERIOR] Granularidad (Dia/Semana/Mes/Anio) --- */
        const cajaGran = modal.querySelector("[data-rep-gran-caja]");
        if (cajaGran) {
            cajaGran.innerHTML = GRANS_REPORTE.map(g => `
                <button type="button" class="reporte-gran${g.id === periodo.gran ? " is-active" : ""}"
                        data-rep-gran="${g.id}" role="tab"
                        aria-selected="${g.id === periodo.gran ? "true" : "false"}"
                        title="${escapar(g.titulo)}">${escapar(g.etiqueta)}</button>`).join("");
            cajaGran.querySelectorAll("[data-rep-gran]").forEach(b => {
                b.addEventListener("click", () => cambiarGranularidad(b.getAttribute("data-rep-gran")));
            });
        }

        /* --- [BARRA-SUPERIOR] Navegador de período (‹ Octubre 2026 ›) ---
           Reutiliza `desplazarPeriodo`, que ya existia sin botones. El rotulo
           es el de la ventana activa; en «Año» muestra el año. */
        const navEtq = modal.querySelector("[data-rep-nav-etq]");
        if (navEtq) navEtq.textContent = etiquetaPeriodoActivo() || "";
        modal.querySelectorAll("[data-rep-nav]").forEach(btn => {
            if (btn.__enlazado) return;
            btn.__enlazado = true;
            btn.addEventListener("click", () => {
                desplazarPeriodo(btn.getAttribute("data-rep-nav") === "prev" ? -1 : 1);
            });
        });

        /* --- [BARRA-SUPERIOR] Restablecer --- */
        const reset = modal.querySelector("[data-rep-reset]");
        if (reset && !reset.__enlazado) {
            reset.__enlazado = true;
            reset.addEventListener("click", () => {
                restablecerPeriodo();
                renderPronto();
            });
        }

        /* --- [BARRA-SUPERIOR] Toggle de filtros en movil --- */
        const toggleF = modal.querySelector("[data-reporte-toggle-filtros]");
        if (toggleF && !toggleF.__enlazado) {
            toggleF.__enlazado = true;
            toggleF.addEventListener("click", () => {
                const on = toggleF.getAttribute("aria-expanded") !== "true";
                toggleF.setAttribute("aria-expanded", on ? "true" : "false");
                const caja = modal.querySelector("[data-reporte-barra-campos]");
                if (caja) caja.classList.toggle("is-abierto", on);
            });
        }
        if (toggleF) {
            const n = contarFiltrosActivos();
            const etq = toggleF.querySelector("[data-reporte-filtros-n]");
            if (etq) etq.textContent = n ? ("Filtros (" + n + ")") : "Filtros";
            /* Resumen de los filtros activos: al colapsar el panel el usuario
               sigue viendo el alcance vigente sin desplegarlo. */
            let res = toggleF.querySelector(".reporte-filtros-resumen");
            if (!res) {
                res = document.createElement("span");
                res.className = "reporte-filtros-resumen";
                toggleF.appendChild(res);
            }
            res.textContent = resumenFiltrosActivos();
        }

    }

    /* Render coalescido: varios eventos seguidos (clic rápido, teclas
       mantenidas en un filtro) producen UN solo repintado. Sin esto, cada
       evento encadena un render completo con su Chart.js y la interfaz se
       siente colgada. */
    let renderPendiente = null;
    function renderPronto() {
        if (renderPendiente) return;
        renderPendiente = window.requestAnimationFrame(() => {
            renderPendiente = null;
            render();
        });
    }

    /* Dibuja los dos desplegables. El de LÍNEAS se recalcula siempre a partir
       del área y de los TAJOS activos: así el amarrado es real y no queda una
       línea seleccionada fuera de los tajos visibles. */
    function pintarDesplegables() {
        const lineas = (datosActuales && datosActuales.lineas) || [];
        const tajos = tajosDelArea(lineas, filtros.area);

        montarMulti("[data-reporte-tajos]", tajos, "tajos",
            "Todos los tajos", "tajo", "tajos",
            /* Al cambiar los tajos, la selección de líneas que quedó fuera se
               descarta antes de repintar. */
            depurarLineasDelAlcance);

        const opcionesLineas = lineasDelAlcance(filtros);
        montarMulti("[data-reporte-lineas]", opcionesLineas, "lineas",
            "Todas las líneas", "línea", "líneas", null);
    }

    /* Quita de la selección los tajos que no existen en el área activa. */
    function depurarTajosDelArea() {
        const lineas = (datosActuales && datosActuales.lineas) || [];
        const validos = tajosDelArea(lineas, filtros.area).map(t => t.id);
        filtros.tajos = (filtros.tajos || []).filter(id => validos.indexOf(id) !== -1);
        depurarLineasDelAlcance();
    }

    /* Quita de la selección de líneas las que quedaron fuera del área o de los
       tajos activos. Se llama al cambiar de área o de tajo. */
    function depurarLineasDelAlcance() {
        const validas = lineasDelAlcance({
            area: filtros.area,
            tajos: filtros.tajos
        }).map(l => l.id);
        filtros.lineas = (filtros.lineas || []).filter(id => validas.indexOf(id) !== -1);
    }

    /* Desplegable de tajos con casillas. Se construye a mano porque un
       <select multiple> nativo obligaría a mantener Ctrl. */
    /* Desplegable de tajos con casillas.
       Semántica: la SELECCIÓN EXPLÍCITA son las casillas marcadas. Cero
       casillas = sin filtro de tajo (todos los del área activa), nunca un
       estado de error. «Limpiar selección» solo existe mientras haya algo
       marcado. */
    /* Desplegable de seleccion multiple con casillas.
       Lo usan TAJOS y LÍNEAS: el mismo comportamiento, distinto alcance.
       Semántica: la SELECCIÓN EXPLÍCITA son las casillas marcadas. Cero
       casillas = sin filtro (se usan todos los del alcance), nunca un estado
       de error. «Limpiar selección» solo existe mientras haya algo marcado. */
    function montarMulti(sel, opciones, clave, etiquetaVacio, singular, plural, alCambiar) {
        const caja = modal.querySelector(sel);
        if (!caja) return;

        const ids = opciones.map(o => o.id);
        const seleccion = (filtros[clave] || []).filter(id => ids.indexOf(id) !== -1);
        filtros[clave] = seleccion;
        const hay = seleccion.length > 0;
        const abierto = caja.classList.contains("is-abierto");

        caja.innerHTML = `
            <button type="button" class="reporte-multi-boton" data-multi-toggle
                    aria-haspopup="listbox" aria-expanded="${abierto ? "true" : "false"}">
                <span class="reporte-multi-resumen">${escapar(resumenMulti(opciones, seleccion, etiquetaVacio, singular, plural))}</span>
                <i class="fas fa-chevron-down reporte-select-icono" aria-hidden="true"></i>
            </button>
            <div class="reporte-multi-panel" data-multi-panel role="listbox"
                 aria-multiselectable="true" aria-label="${escapar(plural)}">
                <div class="reporte-multi-acciones">
                    <button type="button" class="reporte-multi-accion" data-multi-todos>Seleccionar todos</button>
                    <button type="button" class="reporte-multi-accion" data-multi-limpiar
                            ${hay ? "" : "hidden"}>Limpiar selección</button>
                </div>
                ${opciones.map(o => `
                    <label class="reporte-multi-opcion" role="option"
                           aria-selected="${seleccion.indexOf(o.id) !== -1 ? "true" : "false"}">
                        <input type="checkbox" value="${escapar(o.id)}"
                               ${seleccion.indexOf(o.id) !== -1 ? "checked" : ""}>
                        <span class="reporte-multi-marca" aria-hidden="true"></span>
                        <span class="reporte-multi-nombre">${escapar(o.nombre)}</span>
                        ${o.tajo && !hay ? `<span class="reporte-multi-sub">${escapar(o.tajo)}</span>` : ""}
                    </label>`).join("")}
            </div>`;

        const toggle = caja.querySelector("[data-multi-toggle]");
        const panel = caja.querySelector("[data-multi-panel]");

        toggle.addEventListener("click", ev => {
            ev.stopPropagation();
            /* Cierra el otro desplegable: solo uno abierto a la vez. */
            if (modal) {
                modal.querySelectorAll(".reporte-multi.is-abierto").forEach(otro => {
                    if (otro === caja) return;
                    otro.classList.remove("is-abierto");
                    const b = otro.querySelector("[data-multi-toggle]");
                    if (b) b.setAttribute("aria-expanded", "false");
                });
            }
            const on = caja.classList.toggle("is-abierto");
            toggle.setAttribute("aria-expanded", on ? "true" : "false");
        });
        panel.addEventListener("click", ev => ev.stopPropagation());

        const reabrir = () => {
            const nueva = modal.querySelector(sel);
            if (!nueva) return;
            nueva.classList.add("is-abierto");
            const b = nueva.querySelector("[data-multi-toggle]");
            if (b) b.setAttribute("aria-expanded", "true");
        };

        /* Repintado diferido: al marcar varias casillas seguidas se hace UN
           solo render en lugar de uno por casilla. Sin esto, un uso rápido del
           teclado o varios clics encadenan renders completos con Chart.js y la
           interfaz se siente bloqueada. */
        const pedirRender = () => renderPronto();

        /* Cada casilla actualiza la selección explícita y repinta UNA vez. */
        panel.querySelectorAll('input[type="checkbox"]').forEach(chk => {
            chk.addEventListener("change", () => {
                const marcados = Array.from(panel.querySelectorAll("input:checked")).map(i => i.value);
                filtros[clave] = marcados;
                if (alCambiar) alCambiar();
                pedirRender();
                /* Desmarcar el último devuelve el panel a «sin filtro»: no se
                   reabre porque ya no hay selección activa. */
                if (marcados.length) reabrir();
            });
        });

        caja.querySelector("[data-multi-todos]").addEventListener("click", ev => {
            ev.stopPropagation();
            filtros[clave] = opciones.map(o => o.id);
            if (alCambiar) alCambiar();
            pedirRender();
            reabrir();
        });

        const limpiar = caja.querySelector("[data-multi-limpiar]");
        if (limpiar) {
            limpiar.addEventListener("click", ev => {
                ev.stopPropagation();
                filtros[clave] = [];
                if (alCambiar) alCambiar();
                pedirRender();
                reabrir();
            });
        }
    }

    /* Cierre al pulsar fuera o con Escape. Se registra una sola vez y sirve
       para cualquier desplegable del modal. */
    function enlazarCierreDesplegables() {
        if (modal.__cierreMulti) return;
        modal.__cierreMulti = true;
        document.addEventListener("click", () => {
            if (!modal) return;
            modal.querySelectorAll(".reporte-multi.is-abierto").forEach(caja => {
                caja.classList.remove("is-abierto");
                const b = caja.querySelector("[data-multi-toggle]");
                if (b) b.setAttribute("aria-expanded", "false");
            });
        });
        document.addEventListener("keydown", ev => {
            if (ev.key !== "Escape" || !modal) return;
            const abierta = modal.querySelector(".reporte-multi.is-abierto");
            if (!abierta) return;
            abierta.classList.remove("is-abierto");
            const b = abierta.querySelector("[data-multi-toggle]");
            if (b) {
                b.setAttribute("aria-expanded", "false");
                b.focus();
            }
        });
    }

    /* Texto compacto del botón, parametrizado por singular/plural. */
    function resumenMulti(opciones, seleccion, vacio, singular, plural) {
        const sel = (seleccion || []).filter(Boolean);
        if (!sel.length) return vacio;
        if (sel.length === 1) {
            const o = (opciones || []).find(x => x.id === sel[0]);
            return o ? o.nombre : "1 " + singular + " seleccionado";
        }
        if (opciones && sel.length === opciones.length) return sel.length + " " + plural + " (todos)";
        return sel.length + " " + plural + " seleccionados";
    }

    function render() {
        if (!datosActuales || !modal) return;
        const el = modal;
        /* El encabezado del modal ya no repite fechas: el documento interior
           muestra corte y generación una sola vez. */

        pintarFiltros();

        /* Selección vacía: es un estado válido de la interfaz, pero no hay nada
           que reportar. Se bloquean las exportaciones en lugar de generar un
           archivo sin datos. */
        /* Cero casillas marcadas NO es un error: significa «sin filtro de
           tajo», así que se usan todos los tajos del área activa. */
        /* Dos criterios temporales (ver 3.1): Uso y Disponibilidad son el
           ponderado del PERIODO filtrado; los conteos por estado son la
           fotografia del ULTIMO CORTE disponible dentro del rango. */
        const periodoDatos = agregarPeriodo(datosActuales.serie || [], filtros, periodo);
        const global = periodoDatos.global;
        const secciones = periodoDatos.secciones;
        const tendencia = construirTendencia(datosActuales.serie || [], filtros, periodo);

        /* Las descargas se deshabilitan solo si de verdad no hay datos. */
        const puedeExportar = global.usoDen > 0;
        el.querySelectorAll("[data-reporte-png],[data-reporte-pdf]").forEach(b => {
            b.disabled = !puedeExportar;
            b.setAttribute("aria-disabled", puedeExportar ? "false" : "true");
        });

        const cuerpo = el.querySelector("[data-reporte-cuerpo]");
        const corteEl = el.querySelector("[data-reporte-corte]");
        const rangoEl = el.querySelector("[data-reporte-rango]");
        const corteOperativo = corteOperativoEfectivo(periodo);
        const fechaHoras = datosActuales.fechaRegistroHoras || "";
        /* Rango exacto consultado (filtros Desde/Hasta). Un solo día se
           imprime una sola vez, no «21/12/2026 – 21/12/2026». */
        if (rangoEl) {
            const desde = diaCompletoReporte(periodo.desde);
            const hasta = diaCompletoReporte(periodo.hasta);
            const texto = (desde === hasta) ? desde : (desde + " – " + hasta);
            rangoEl.innerHTML = `<i class="far fa-calendar-alt" aria-hidden="true"></i>`
                + `<span>${escapar(texto)}</span>`;
        }
        /* Las dos fechas de corte, en la misma línea del encabezado y con
           etiquetas CORTAS (sin «efectivo» ni «de horas»). */
        if (corteEl) {
            corteEl.innerHTML = `
                <span class="reporte-corte-item" data-rep-fecha-corte>
                    <span class="reporte-corte-etq">Corte operativo:</span>
                    <b>${escapar(corteOperativo ? diaCompletoReporte(corteOperativo) : "—")}</b>
                </span>
                <span class="reporte-corte-item" data-rep-fecha-horas>
                    <span class="reporte-corte-etq">Último registro:</span>
                    <b>${escapar(fechaHoras ? diaCompletoReporte(fechaHoras) : "—")}</b>
                </span>`;
        }
        /* TRES fechas distintas que NO deben confundirse (pedido del
           cliente): el periodo consultado (rango), el corte operativo y el
           último registro de horas. Antes una sola fecha («última toma
           registrada») representaba a las tres, y por eso el encabezado decía
           16/12 mientras la bitácora ya tenía el 21/12. */
        cuerpo.innerHTML = datosActuales.lineas.length
            ? vistaHtml(global, secciones, tendencia, filtros, periodoDatos)
            : `<p class="reporte-vacio">[POR DEFINIR] No hay líneas completas configuradas.</p>`;

        /* La gráfica se monta después de insertar el marcado: el canvas debe
           existir ya en el DOM. */
        enlazarBarraPeriodo();
        pintarGrafica(tendencia);
        pintarSecado();
    }

    /* Conecta la barra de período recién insertada. Se vuelve a enlazar en cada
       render porque el marcado se regenera. */
    function enlazarBarraPeriodo() {
        if (!modal) return;
        /* La barra de periodo (granularidad, Desde/Hasta, Restablecer) vive
           ahora en la barra SUPERIOR y se enlaza en `pintarFiltros()`.
           Aqui solo queda el selector de indicador de la grafica. */

        /* Selector de indicador: solo repinta la gráfica, no reconstruye el
           modal. Así no se pierde el foco ni se acumulan instancias. */
        const selector = modal.querySelector("[data-rep-indicadores]");
        if (selector && !selector.__enlazado) {
            selector.__enlazado = true;
            selector.addEventListener("click", ev => {
                const btn = ev.target.closest("[data-rep-indicador]");
                if (!btn) return;
                const id = btn.getAttribute("data-rep-indicador");
                if (!id || id === indicadorGrafica) return;
                indicadorGrafica = id;
                /* Se actualiza el título, el tooltip y los botones activos. */
                const caja = modal.querySelector(".reporte-grafica-head");
                if (caja) {
                    const h4 = caja.querySelector(".reporte-grafica-titulo");
                    if (h4) h4.textContent = tituloGrafica();
                    const info = caja.querySelector(".reporte-grafica-info");
                    if (info) {
                        info.setAttribute("aria-label", infoGrafica());
                        const tip = info.querySelector(".reporte-grafica-tip");
                        if (tip) tip.textContent = infoGrafica();
                    }
                    caja.querySelectorAll("[data-rep-indicador]").forEach(b => {
                        const activo = b.getAttribute("data-rep-indicador") === id;
                        b.classList.toggle("is-active", activo);
                        b.setAttribute("aria-selected", activo ? "true" : "false");
                    });
                }
                const t = window.ReporteBombeo && window.ReporteBombeo._tendencia
                    ? window.ReporteBombeo._tendencia()
                    : null;
                if (t) {
                    pintarGrafica(t);
                    /* El aria-label del canvas depende del indicador: se
                       actualiza para que lectores de pantalla anuncien el
                       título correcto tras el cambio. */
                    const lienzo = modal.querySelector("[data-reporte-chart]");
                    if (lienzo) {
                        const verD = id === "disponibilidad" || id === "ambos";
                        const verU = id === "uso" || id === "ambos";
                        const n = (t.puntos || []).filter(p =>
                            (verD && p.disponibilidad != null) || (verU && p.operatividad != null)).length;
                        lienzo.setAttribute("aria-label",
                            tituloGrafica() + ": " + n + " de " + (t.puntos || []).length
                            + " intervalos con registro");
                    }
                }
            });
        }
    }

    /* ------------------------------------------------------------
       7. MARCADO DE LA VISTA
       ------------------------------------------------------------ */

    let graficaVisible = null;

    /* Clase de color según la meta: rojo pastel por debajo, verde pastel igual
       o por encima, neutro cuando el indicador no se pudo calcular. */
    function claseMeta(valor, meta) {
        if (valor == null) return "is-neutro";
        return valor >= meta ? "is-cumple" : "is-bajo";
    }

    /* ---------- INDICADORES EJECUTIVOS (3 bloques) ----------
       Distribucion 1fr | 1fr | 1.8fr:
         1) Disponibilidad   2) Uso   3) Estado de las lineas.
       Los VALORES y la nota de cobertura son los mismos que calculaba
       `tarjetasHtml` cinco-tarjetas: no cambia ninguna formula. */
    function tarjetasHtml(global, periodoDatos) {
        const meta = Number(CFG().metaOperatividad) > 0 ? Number(CFG().metaOperatividad) : 90;
        const uso = global.operatividad;
        const disp = global.disponibilidad;
        const dias = periodoDatos ? periodoDatos.diasConDato : 0;

        const detalleDisp = global.disponibilidadDetalle;
        /* La nota de la tarjeta NO mezcla bases: el KPI de disponibilidad es
           el ponderado del periodo, asi que se informa sobre cuantas
           lineas-dia se calculo y cuantos dias aportaron. */
        const notaDisp = !detalleDisp ? ""
            : (disp == null
                ? "Sin líneas con horas en el periodo"
                : (detalleDisp.parcial
                    ? "Calculado sobre " + detalleDisp.conDato + " de " + detalleDisp.total
                        + " líneas-día" + (dias ? " · " + dias + (dias === 1 ? " día" : " días") : "")
                    : (dias ? (dias === 1 ? "1 día" : dias + " días") : "Sin días con datos")));
        const titleDisp = escapar(
            "Disponibilidad ponderada del periodo seleccionado"
            + (detalleDisp && disp != null
                ? " · " + detalleDisp.conDato + " de " + detalleDisp.total + " línea(s)-día"
                    + " · suma " + pct((detalleDisp.suma || 0) * 100) + " ÷ " + detalleDisp.n
                    + " = " + pct(disp)
                : "")
            + (detalleDisp && detalleDisp.motivo ? " · " + detalleDisp.motivo : ""));

        const dif = v => {
            if (v == null) return "\u2014";
            const d = Math.round((Number(v) - meta) * 10) / 10;
            return (d >= 0 ? "+" : "") + String(d).replace(".", ",") + " pts";
        };

        const barra = (v, titulo) => {
            const ancho = v == null ? 0 : Math.max(0, Math.min(100, Number(v)));
            return `<div class="rep-kpi-barra" title="${escapar(titulo || "")}">
                <div class="rep-kpi-barra-r" style="width:${ancho}%"></div>
                <span class="rep-kpi-meta-marca" style="left:${meta}%"><i></i></span>
            </div>`;
        };

        /* --- Barra apilada de estados ---
           Los segmentos suman el total de lineas del universo seleccionado.
           El segmento «Sin reporte» se imprime SOLO si hay lineas en ese
           estado: cuando todas tienen reporte la leyenda quedaba con un
           «Sin reporte 0» que no aportaba nada. */
        const segs = [
            { id: "operativo", etq: "Operativas", val: global.operativas, color: COLORES.operativo },
            { id: "standby", etq: "Standby", val: global.standby, color: COLORES.standby },
            { id: "down", etq: "Down", val: global.down, color: COLORES.down },
            { id: "en proceso", etq: "En proceso", val: global.enProceso, color: COLORES["en proceso"] },
            { id: "sin informe", etq: "Sin reporte", val: global.sinEstado, color: "#DCE4EA", soloSiHay: true }
        ].filter(s => !s.soloSiHay || s.val > 0);
        const total = Number(global.total) || 0;

        return `
        <div class="rep-kpis">
            <section class="rep-kpi rep-kpi--disp ${claseMeta(disp, meta)}" title="${titleDisp}">
                <header class="rep-kpi-head">
                    <span class="rep-kpi-etq">Disponibilidad</span>
                </header>
                <div class="rep-kpi-valor">${pct(disp)}</div>
                <div class="rep-kpi-meta">${escapar(dif(disp))} <span class="rep-kpi-meta-sep">vs meta ${meta} %</span></div>
                ${barra(disp, "Disponibilidad sobre la meta")}
                <small class="rep-kpi-nota">${escapar(notaDisp || "Sin reporte de horas")}</small>
            </section>

            <section class="rep-kpi rep-kpi--uso ${claseMeta(uso, meta)}"
                     title="Uso ponderado del periodo: líneas operativas-día / líneas-día × 100">
                <header class="rep-kpi-head">
                    <span class="rep-kpi-etq">Uso</span>
                </header>
                <div class="rep-kpi-valor">${pct(uso)}</div>
                <div class="rep-kpi-meta">${escapar(dif(uso))} <span class="rep-kpi-meta-sep">vs meta ${meta} %</span></div>
                ${barra(uso, "Uso sobre la meta")}
            </section>

            <section class="rep-kpi rep-kpi--estados" aria-label="Distribución de estados de las líneas">
                <header class="rep-kpi-head">
                    <span class="rep-kpi-etq">Estado de las líneas</span>
                    <span class="rep-kpi-total">${total} ${total === 1 ? "línea" : "líneas"}</span>
                </header>
                <div class="rep-kpi-corte">Estado al corte operativo${periodoDatos && periodoDatos.fechaUltimoCorte
                    ? " · último movimiento " + escapar(diaCortoReporte(periodoDatos.fechaUltimoCorte)) : ""}</div>
                <div class="rep-estados-barra" role="list" aria-label="Distribución por estado">
                    ${segs.filter(s => s.val > 0).map(s => `
                        <span class="rep-estados-seg" role="listitem"
                              style="flex:${s.val};background:${s.color}"
                              title="${escapar(s.etq)}: ${s.val}"></span>`).join("")}
                </div>
                <ul class="rep-estados-leyenda" aria-label="Leyenda de estados">
                    ${segs.map(s => `
                        <li class="rep-estados-item${s.val ? "" : " is-cero"}">
                            <i style="background:${s.color}" aria-hidden="true"></i>
                            <span class="rep-estados-etq">${escapar(s.etq)}</span>
                            <b class="rep-estados-valor">${s.val}</b>
                        </li>`).join("")}
                </ul>
            </section>
        </div>`;
    }

    /* ---------- TABLA CONSOLIDADA (zona / tajo) ----------
       UNA sola tabla semantica con thead/tbody/tfoot y th scope. Cada fila de
       zona lleva su SUBTOTAL; los tajos van con sangria; al final, la fila
       Total general destacada.

       Las OCHO columnas se conservan siempre, en este orden: Tajo, Lineas,
       Operativas, Standby, Down, En proceso, Uso y Disponibilidad. Uso y
       Disponibilidad se muestran como porcentaje NUMERICO (sin mini-barra);
       el color por meta se mantiene y sin dato -> "—". */
    function tablaConsolidadaHtml(secciones, global, periodoDatos) {
        const meta = Number(CFG().metaOperatividad) > 0 ? Number(CFG().metaOperatividad) : 90;
        const pctBarra = (valor, titulo) => {
            if (valor == null) return `<span class="rep-pct is-neutro" title="${escapar(titulo || "")}">—</span>`;
            return `<span class="rep-pct ${claseMeta(valor, meta)}" title="${escapar((titulo || "") + " " + pct(valor))}">
                <span class="rep-pct-n">${escapar(String(valor).replace(".", ","))}<span class="rep-pct-u">%</span></span>
            </span>`;
        };
        const celda = (f, esZona) => `<tr${esZona ? ' class="rep-fila-zona"' : ""}>
            <th scope="row" class="rep-col-tajo${esZona ? " is-zona" : " is-tajo"}">${escapar(f.etiqueta)}</th>
            <td class="is-num">${f.total}</td>
            <td class="is-num">${f.operativas}</td>
            <td class="is-num">${f.standby}</td>
            <td class="is-num">${f.down}</td>
            <td class="is-num">${f.enProceso}</td>
            <td class="is-num is-pct">${pctBarra(f.operatividad, "Uso")}</td>
            <td class="is-num is-pct">${pctBarra(f.disponibilidad, "Disponibilidad")}</td>
        </tr>`;

        const cuerpo = (secciones || []).map(sec => {
            const nTajos = sec.filas.length;
            const filaZona = `<tr class="rep-fila-zona">
                <th scope="rowgroup" class="rep-col-tajo is-zona">
                    ZONA ${escapar(String(sec.nombre || "").toUpperCase())}
                    <span class="rep-fila-zona-sub">&middot; ${nTajos} ${nTajos === 1 ? "tajo" : "tajos"}</span>
                </th>
                <td class="is-num">${sec.total.total}</td>
                <td class="is-num">${sec.total.operativas}</td>
                <td class="is-num">${sec.total.standby}</td>
                <td class="is-num">${sec.total.down}</td>
                <td class="is-num">${sec.total.enProceso}</td>
                <td class="is-num is-pct">${pctBarra(sec.total.operatividad, "Uso")}</td>
                <td class="is-num is-pct">${pctBarra(sec.total.disponibilidad, "Disponibilidad")}</td>
            </tr>`;
            return filaZona + (sec.filas || []).map(f => celda(f, false)).join("");
        }).join("");

        const fechaCortePeriodo = (periodoDatos && periodoDatos.fechaUltimoCorte) || "";
        return `<section class="rep-bloque rep-bloque--tabla" aria-label="Detalle por zona y tajo">
            <header class="rep-bloque-head">
                <h3 class="rep-bloque-titulo">Detalle por zona y tajo</h3>
                <span class="rep-bloque-nota" data-rep-corte-tabla>Último movimiento: ${escapar(
                    fechaCortePeriodo ? diaCortoReporte(fechaCortePeriodo) : "—")}</span>
            </header>
            <p class="rep-tabla-aclaracion" data-rep-aclaracion>Estados: estado operativo al corte
                (bitácora de estados, no el registro de horas) · Uso y disponibilidad: ponderados del
                periodo seleccionado
                <span class="rep-tabla-periodo">· Periodo: ${escapar(etiquetaPeriodoActivo())}</span></p>
            <div class="rep-tabla-caja">
                <table class="rep-tabla">
                    <thead>
                        <tr>
                            <th scope="col" class="rep-col-tajo">Tajo</th>
                            <th scope="col" class="is-num">Líneas</th>
                            <th scope="col" class="is-num">Operativas</th>
                            <th scope="col" class="is-num">Standby</th>
                            <th scope="col" class="is-num">Down</th>
                            <th scope="col" class="is-num">En proceso</th>
                            <th scope="col" class="is-num">Uso</th>
                            <th scope="col" class="is-num">Disponibilidad</th>
                        </tr>
                    </thead>
                    <tbody>${cuerpo || `<tr><td colspan="8" class="rep-tabla-vacia">Sin líneas para los filtros elegidos.</td></tr>`}</tbody>
                    <tfoot>
                        <tr class="rep-fila-total">
                            <th scope="row" class="rep-col-tajo">Total general</th>
                            <td class="is-num">${global.total}</td>
                            <td class="is-num">${global.operativas}</td>
                            <td class="is-num">${global.standby}</td>
                            <td class="is-num">${global.down}</td>
                            <td class="is-num">${global.enProceso}</td>
                            <td class="is-num is-pct">${pctBarra(global.operatividad, "Uso")}</td>
                            <td class="is-num is-pct">${pctBarra(global.disponibilidad, "Disponibilidad")}</td>
                        </tr>
                    </tfoot>
                </table>
            </div>
        </section>`;
    }

    /* Día/mes corto para la nota «Último dato disponible». */
    function diaCortoReporte(iso) {
        const p = String(iso || "").split("-");
        if (p.length !== 3) return "—";
        return p[2] + "/" + p[1];
    }

    /* Fecha completa dd/mm/aaaa para la cabecera del reporte y su exportación. */
    function diaCompletoReporte(iso) {
        const p = String(iso || "").split("-");
        if (p.length !== 3) return "—";
        return p[2] + "/" + p[1] + "/" + p[0];
    }

    /* ------------------------------------------------------------
       GRÁFICA DE TENDENCIA (Chart.js, ya incluido en el sitio)
       ------------------------------------------------------------ */

    /* Título de la gráfica según el indicador elegido. */
    function tituloGrafica() {
        if (indicadorGrafica === "uso") return "Tendencia de uso";
        if (indicadorGrafica === "ambos") return "Tendencia de disponibilidad y uso";
        return "Tendencia de disponibilidad";
    }

    /* Descripción del indicador para el tooltip de información. */
    function infoGrafica() {
        const base = "La gráfica muestra el indicador elegido. ";
        const uso = "Uso = líneas operativas / total de líneas completas × 100. ";
        const disp = "Disponibilidad = promedio de las disponibilidades de las "
            + "líneas completas incluidas, calculada cada una con las horas de sus bombas. ";
        if (indicadorGrafica === "uso") return base + uso;
        if (indicadorGrafica === "ambos") return base + disp + uso;
        return base + disp;
    }

    function cabeceraGrafica() {
        const botones = INDICADORES_GRAFICA.map(o => `
            <button type="button" class="reporte-ind-boton${o.id === indicadorGrafica ? " is-active" : ""}"
                    data-rep-indicador="${o.id}" role="tab"
                    aria-selected="${o.id === indicadorGrafica ? "true" : "false"}">${escapar(o.etiqueta)}</button>`).join("");

        return `<div class="reporte-grafica-head">
            <div class="reporte-grafica-titulo-caja">
                <h4 class="reporte-grafica-titulo">${escapar(tituloGrafica())}</h4>
                <span class="reporte-grafica-info" tabindex="0" aria-label="${escapar(infoGrafica())}">
                    <i class="fas fa-info-circle" aria-hidden="true"></i>
                    <span class="reporte-grafica-tip" role="tooltip">${escapar(infoGrafica())}</span>
                </span>
            </div>
            <div class="reporte-ind" role="tablist" aria-label="Indicador de la gráfica" data-rep-indicadores>
                ${botones}
            </div>
        </div>`;
    }

    /* Barra de período: misma estructura y clases que la barra del histórico
       del mapa (`.historia-toolbar` / `.ht-*`), para que el usuario encuentre
       el mismo componente. */
    function barraPeriodoHtml() {
        const gran = periodo.gran;
        const tabs = GRANS_REPORTE.map(g => `
            <button type="button"${g.id === gran ? ' class="is-active"' : ""}
                    data-rep-gran="${g.id}" role="tab"
                    aria-selected="${g.id === gran ? "true" : "false"}"
                    title="${escapar(g.titulo)}">${escapar(g.etiqueta)}</button>`).join("");

        return `<div class="historia-toolbar reporte-periodo-barra" data-rep-toolbar>
            <div class="ht-grupo ht-gran" role="tablist" aria-label="Granularidad del período">
                ${tabs}
            </div>
            <div class="ht-grupo ht-nav">
                <button type="button" class="ht-flecha" data-rep-nav="prev"
                        aria-label="Período anterior"><i class="fas fa-chevron-left"></i></button>
                <button type="button" class="ht-etiqueta" data-rep-etiqueta
                        title="Volver al período por defecto">${escapar(etiquetaPeriodoActivo())}</button>
                <button type="button" class="ht-flecha" data-rep-nav="next"
                        aria-label="Período siguiente"><i class="fas fa-chevron-right"></i></button>
            </div>
            <div class="ht-grupo ht-rango">
                <label class="ht-campo">Desde
                    <input type="date" data-rep-desde value="${escapar(periodo.desde)}"
                           aria-label="Período desde">
                </label>
                <label class="ht-campo">Hasta
                    <input type="date" data-rep-hasta value="${escapar(periodo.hasta)}"
                           aria-label="Período hasta">
                </label>
                <span class="ht-chip" data-rep-chip
                      ${periodo.modo === "personalizado" ? "" : "hidden"}>Rango personalizado</span>
                <button type="button" class="ht-reset" data-rep-reset
                        title="Volver a los días del mes actual"><i class="fas fa-undo"></i> Restablecer</button>
            </div>
        </div>`;
    }

    /* Valor del indicador elegido en un punto, para el mensaje de «un solo
       intervalo». */
    function valorIndicador(punto, indicador) {
        if (!punto) return null;
        return indicador === "disponibilidad" ? punto.disponibilidad : punto.operatividad;
    }

    function tendenciaHtml(tendencia) {
        const puntos = (tendencia && tendencia.puntos) || [];
        const nota = (tendencia && tendencia.nota) || "";
        const aviso = nota ? `<p class="reporte-grafica-vacia">${escapar(nota)}</p>` : "";
        /* Cuántos intervalos tienen dato del indicador que se está dibujando.
           Se evalúa por indicador: puede haber Uso sin Disponibilidad. */
        const verDisp = indicadorGrafica === "disponibilidad" || indicadorGrafica === "ambos";
        const verUso = indicadorGrafica === "uso" || indicadorGrafica === "ambos";
        const conDato = puntos.filter(p =>
            (verDisp && p.disponibilidad != null) || (verUso && p.operatividad != null)
        ).length;

        if (!conDato) {
            return `<div class="reporte-grafica">
                ${cabeceraGrafica()}
                ${aviso || `<p class="reporte-grafica-vacia">Ningún intervalo del período seleccionado tiene registro de ${escapar(nombreIndicador())}.</p>`}
            </div>`;
        }
        /* Un intervalo con un solo punto SÍ se dibuja: la especificación pide
           representarlo como punto (por ejemplo «Año» con un único año, o
           «Día» cuando solo hay un corte). Antes se reemplazaba por un texto y
           la pestaña parecía rota. Solo se informa cuando no hay NINGÚN dato. */
        if (puntos.length < 1) {
            return `<div class="reporte-grafica">
                ${cabeceraGrafica()}
                ${aviso || `<p class="reporte-grafica-vacia">Ningún intervalo del período seleccionado tiene registro de ${escapar(nombreIndicador())}.</p>`}
            </div>`;
        }
        return `<div class="reporte-grafica">
            ${cabeceraGrafica()}
            ${aviso}
            <div class="reporte-grafica-lienzo">
                <canvas data-reporte-chart role="img"
                            aria-label="${escapar(tituloGrafica())}: ${conDato} de ${puntos.length} intervalos con registro"></canvas>
            </div>
        </div>`;
    }

    /* Nombre legible del indicador activo, para mensajes. */
    function nombreIndicador() {
        if (indicadorGrafica === "ambos") return "disponibilidad y uso";
        if (indicadorGrafica === "uso") return "uso";
        return "disponibilidad";
    }

    /* ¿El punto alcanza la meta? Un punto sin dato no «cumple» ni «incumple»:
       no colorea el segmento. */
    function puntoSobreMeta(punto, meta, indicador) {
        if (!punto) return false;
        const valor = indicador === "disponibilidad"
            ? punto.disponibilidad
            : punto.operatividad;
        if (valor == null) return false;
        return valor >= meta;
    }

    /* Etiquetas numéricas sobre cada punto, mínimas y sin cajas. Se dibuja en
       el canvas para que también salgan en el PNG/PDF.

       Etiqueta TODAS las series de indicador visibles (una en los modos
       individuales, dos en «Ambos»). Nunca rotula los puntos rojos de ausencia
       ni las fechas futuras. El apiñamiento se resuelve con autoajuste de
       tipografía y colocación con detección de colisión en dos dimensiones. */
    const pluginEtiquetas = {
        id: "reporteEtiquetas",
        afterDatasetsDraw(chart, args, opciones) {
            const cfg = opciones || {};
            const futuros = Array.isArray(cfg.futuros) ? cfg.futuros : [];
            const nPuntos = (chart.data.datasets[0] && chart.data.datasets[0].data.length) || 0;
            if (!nPuntos) return;
            if (!chart.scales || !chart.scales.y) return;

            const metaVal = cfg.meta == null ? 90 : cfg.meta;
            const ctx = chart.ctx;
            const tam = cfg.tamano || 9;
            const familia = '"Segoe UI", Arial, sans-serif';

            /* Qué series llevar y con qué huecos. Cada indicador evalúa su
               ausencia por separado. */
            const series = [];
            if (cfg.sinDatosDisp && cfg.sinDatosDisp.some !== undefined) {
                const idxUso = cfg.indiceUso == null ? 1 : cfg.indiceUso;
                const verDisp = cfg.modo !== "uso";
                const verUso = cfg.modo !== "disponibilidad";
                if (verDisp) {
                    series.push({ idx: 0, huecos: cfg.sinDatosDisp || [] });
                }
                if (verUso) {
                    series.push({ idx: verDisp ? idxUso : 0, huecos: cfg.sinDatosUso || [] });
                }
            }
            if (!series.length) return;

            ctx.save();
            ctx.textAlign = "center";

            /* Recopilar todas las etiquetas de todas las series visibles. */
            const items = [];
            series.forEach(s => {
                const ds = chart.data.datasets[s.idx];
                const metaDs = chart.getDatasetMeta(s.idx);
                if (!ds || !ds.data || !metaDs || !metaDs.data) return;
                ds.data.forEach((v, i) => {
                    if (v == null) return;
                    if (s.huecos[i] || futuros[i]) return;
                    const p = metaDs.data[i];
                    if (!p || p.skip) return;
                    items.push({
                        x: p.x, y: p.y, v: Number(v),
                        txt: String(Math.round(Number(v) * 10) / 10).replace(".", ",") + " %",
                        color: s.idx === 0 && cfg.modo === "disponibilidad"
                            ? (Number(v) >= metaVal ? "#1F7A7A" : "#A2401F")
                            : (Number(v) >= metaVal ? "#2C7A36" : "#A2401F")
                    });
                });
            });
            if (!items.length) { ctx.restore(); return; }

            /* Ranura horizontal: menor separación entre x consecutivas. */
            const xs = items.map(t => t.x).sort((a, b) => a - b);
            let ranura = Infinity;
            for (let i = 1; i < xs.length; i++) {
                const d = xs[i] - xs[i - 1];
                if (d > 0.5) ranura = Math.min(ranura, d);
            }
            if (!isFinite(ranura) || ranura <= 0) ranura = chart.chartArea.right - chart.chartArea.left;

            /* Autoajuste: la etiqueta más ancha debe caber en la ranura. */
            let tamFinal = tam;
            for (let t = tam; t >= 5.5; t -= 0.5) {
                ctx.font = "600 " + t + "px " + familia;
                const ancho = Math.max(...items.map(it => ctx.measureText(it.txt).width));
                tamFinal = t;
                if (ancho <= ranura - 3) break;
            }
            ctx.font = "600 " + tamFinal + "px " + familia;

            const alto = tamFinal + 3;
            const subida = 7;
            const areaTop = chart.chartArea.top;
            const areaBottom = chart.chartArea.bottom;

            /* Colocación con detección de colisión real en 2D. Alternar niveles
               por paridad no basta: la altura del punto varía con el valor y el
               desplazamiento alterno puede cancelarse. */
            const colocadas = [];
            const choca = (x, y, w, base) => {
                const izq = x - w / 2 - 2;
                const der = x + w / 2 + 2;
                const arriba = base === "bottom" ? y - alto : y;
                const abajo = base === "bottom" ? y : y + alto;
                return colocadas.some(c => izq < c.der && der > c.izq && arriba < c.abajo && abajo > c.arriba);
            };

            const escalones = [0, 1, 2, 3, 4, 5];

            items.forEach(it => {
                const w = ctx.measureText(it.txt).width;
                let elegido = null;

                for (const e of escalones) {
                    const y = it.y - subida - e * alto;
                    if (y - alto < areaTop) break;
                    if (!choca(it.x, y, w, "bottom")) { elegido = { y, base: "bottom" }; break; }
                }
                if (!elegido) {
                    for (const e of escalones) {
                        const y = it.y + subida + e * alto;
                        if (y + alto > areaBottom) break;
                        if (!choca(it.x, y, w, "top")) { elegido = { y, base: "top" }; break; }
                    }
                }
                if (!elegido) {
                    for (const e of escalones) {
                        const y = areaTop + alto * (e + 1);
                        if (y > areaBottom) break;
                        if (!choca(it.x, y, w, "bottom")) { elegido = { y, base: "bottom" }; break; }
                    }
                }
                if (!elegido) return;   // sin hueco: se omite antes que encimar

                colocadas.push({
                    izq: it.x - w / 2,
                    der: it.x + w / 2,
                    arriba: elegido.base === "bottom" ? elegido.y - alto : elegido.y,
                    abajo: elegido.base === "bottom" ? elegido.y : elegido.y + alto
                });

                ctx.textBaseline = elegido.base;

                /* Halo blanco: el texto se lee sobre el relleno pastel y sobre
                   las curvas sin competir con ellas. */
                ctx.lineWidth = 3;
                ctx.strokeStyle = "rgba(255,255,255,.92)";
                ctx.lineJoin = "round";
                ctx.strokeText(it.txt, it.x, elegido.y);

                ctx.fillStyle = it.color;
                ctx.fillText(it.txt, it.x, elegido.y);
            });

            ctx.restore();
        }
    };

    /* Configuración de la gráfica según el indicador elegido.
       El eje Y siempre va de 0 a 100 %. Los datasets de serie van SIEMPRE
       primero, porque `pluginEtiquetas` etiqueta el índice 0 y necesita saber
       cuántos valores hay por serie.

       Identidad fija por indicador, igual en los modos individuales, en
       «Ambos» y en las exportaciones:
         · Disponibilidad → teal (#00AFAA), marcador circular.
         · Uso            → azul (#00649E), marcador cuadrado. */
    function configGrafica(puntos, escala, responsive) {
        const meta = Number(CFG().metaOperatividad) > 0 ? Number(CFG().metaOperatividad) : 90;
        const k = escala > 0 ? escala : 1;
        const modo = indicadorGrafica;
        const verDisp = modo === "disponibilidad" || modo === "ambos";
        const verUso = modo === "uso" || modo === "ambos";
        const ambos = modo === "ambos";

        const etiquetas = puntos.map(p => p.etiqueta || diaCorto(p.fecha));
        const futuros = puntos.map(p => p.futuro === true);

        /* Valores por indicador. null = sin información para ESE indicador en
           ese intervalo; se evalúa por separado, así un intervalo puede tener
           Uso y carecer de Disponibilidad. */
        const valDisp = puntos.map(p => (p.disponibilidad == null ? null : p.disponibilidad));
        const valUso = puntos.map(p => (p.operatividad == null ? null : p.operatividad));

        const esHuecoDisp = puntos.map(p => !p.futuro && p.disponibilidad == null);
        const esHuecoUso = puntos.map(p => !p.futuro && p.operatividad == null);

        /* Capa de ausencia: 0 en el hueco; el valor real solo en los puntos
           válidos que hacen de borde con un hueco, para que la punteada baje y
           suba. En «Ambos» se dibuja sobre la serie que sí falta. */
        const capaAusencia = (valores, huecos) => puntos.map((p, i) => {
            if (huecos[i]) return 0;
            if (valores[i] == null) return null;
            const prev = i > 0 && huecos[i - 1];
            const next = i < puntos.length - 1 && huecos[i + 1];
            return (prev || next) ? valores[i] : null;
        });

        const datasets = [];

        if (verDisp) {
            datasets.push({
                label: SERIES_GRAFICA.disponibilidad.etiqueta,
                data: valDisp,
                borderColor: SERIES_GRAFICA.disponibilidad.color,
                backgroundColor: ambos ? "transparent" : "rgba(0,175,170,.10)",
                borderWidth: 2.4 * k,
                fill: !ambos,
                spanGaps: false,
                tension: 0.28,
                pointStyle: SERIES_GRAFICA.disponibilidad.forma,
                pointRadius: ctx => (ctx.raw == null ? 0 : 4 * k),
                pointHoverRadius: 6 * k,
                pointBackgroundColor: "#FFFFFF",
                pointBorderColor: SERIES_GRAFICA.disponibilidad.color,
                pointBorderWidth: 2 * k,
                /* Fade por segmento solo en modo individual: en «Ambos» los
                   rellenos se mezclarían y taparían las curvas. */
                segment: ambos ? undefined : {
                    backgroundColor: seg =>
                        puntoSobreMeta(puntos[seg.p1DataIndex], meta, "disponibilidad")
                            ? "rgba(48,144,58,.14)"
                            : "rgba(188,61,23,.13)"
                }
            });
        }

        if (verUso) {
            datasets.push({
                label: SERIES_GRAFICA.uso.etiqueta,
                data: valUso,
                borderColor: SERIES_GRAFICA.uso.color,
                backgroundColor: ambos ? "transparent" : "rgba(0,100,158,.08)",
                borderWidth: 2.4 * k,
                fill: !ambos,
                spanGaps: false,
                tension: 0.28,
                pointStyle: SERIES_GRAFICA.uso.forma,
                pointRadius: ctx => (ctx.raw == null ? 0 : 4 * k),
                pointHoverRadius: 6 * k,
                pointBackgroundColor: "#FFFFFF",
                pointBorderColor: SERIES_GRAFICA.uso.color,
                pointBorderWidth: 2 * k,
                segment: ambos ? undefined : {
                    backgroundColor: seg =>
                        puntoSobreMeta(puntos[seg.p1DataIndex], meta, "uso")
                            ? "rgba(48,144,58,.14)"
                            : "rgba(188,61,23,.13)"
                }
            });
        }

        /* Capa de ausencia. Se dibuja una sola vez, sobre el indicador que
           corresponda: en modo individual sobre el elegido; en «Ambos» sobre
           Uso si el que falta es Uso, y sobre Disponibilidad si falta
           Disponibilidad. */
        const huecos = modo === "disponibilidad" ? esHuecoDisp
            : modo === "uso" ? esHuecoUso
                : esHuecoUso;
        const valoresAusencia = modo === "disponibilidad" ? valDisp
            : modo === "uso" ? valUso
                : valUso;

        datasets.push({
            label: "Sin datos",
            data: capaAusencia(valoresAusencia, huecos),
            borderColor: COLORES.down,
            backgroundColor: COLORES.down,
            borderWidth: 1.6 * k,
            borderDash: [5 * k, 4 * k],
            spanGaps: false,
            fill: false,
            tension: 0,
            pointStyle: "circle",
            pointRadius: ctx => (huecos[ctx.dataIndex] ? 3.6 * k : 0),
            pointHoverRadius: 0,
            pointBackgroundColor: COLORES.down,
            pointBorderColor: COLORES.down,
            pointBorderWidth: 0
        });

        datasets.push({
            label: "Meta " + meta + " %",
            data: puntos.map(() => meta),
            borderColor: "#9AA7B0",
            borderWidth: 1.5 * k,
            borderDash: [6 * k, 4 * k],
            pointRadius: 0,
            pointHoverRadius: 0,
            fill: false
        });

        return {
            type: "line",
            data: { labels: etiquetas, datasets: datasets },
            options: {
                responsive: responsive !== false,
                maintainAspectRatio: false,
                animation: false,
                devicePixelRatio: window.devicePixelRatio || 1,
                interaction: { mode: "index", intersect: false },
                layout: { padding: { top: 26 * k, right: 10 * k, left: 0, bottom: 0 } },
                plugins: {
                    reporteEtiquetas: {
                        meta: meta,
                        tamano: 9 * k,
                        /* Qué series etiquetar y cuáles son ausencia. */
                        modo: modo,
                        indiceUso: verDisp ? 1 : 0,
                        sinDatosDisp: esHuecoDisp,
                        sinDatosUso: esHuecoUso,
                        futuros: futuros
                    },
                    legend: {
                        display: true,
                        position: "bottom",
                        labels: {
                            boxWidth: 10 * k,
                            boxHeight: 10 * k,
                            usePointStyle: true,
                            padding: 12 * k,
                            font: { size: 10 * k, family: '"Segoe UI", Arial, sans-serif' },
                            color: "#4D6070",
                            /* La leyenda nombra cada indicador y explica la
                               ausencia como cobertura temporal, nunca como
                               0 % de uso.

                               Cada ítem lleva `datasetIndex` y `hidden`: sin
                               ellos, el `onClick` de la leyenda intenta ocultar
                               un dataset inexistente y Chart.js falla con
                               «Cannot read properties of null
                               (_resolveAnimations)». */
                            generateLabels: () => {
                                const items = [];
                                if (verDisp) {
                                    items.push({
                                        text: "Disponibilidad",
                                        fillStyle: SERIES_GRAFICA.disponibilidad.color,
                                        strokeStyle: SERIES_GRAFICA.disponibilidad.color,
                                        pointStyle: SERIES_GRAFICA.disponibilidad.forma,
                                        lineWidth: 2,
                                        datasetIndex: 0,
                                        hidden: false
                                    });
                                }
                                if (verUso) {
                                    items.push({
                                        text: "Uso",
                                        fillStyle: SERIES_GRAFICA.uso.color,
                                        strokeStyle: SERIES_GRAFICA.uso.color,
                                        pointStyle: SERIES_GRAFICA.uso.forma,
                                        lineWidth: 2,
                                        datasetIndex: verDisp ? 1 : 0,
                                        hidden: false
                                    });
                                }
                                items.push({
                                    text: "Sin datos",
                                    fillStyle: COLORES.down,
                                    strokeStyle: COLORES.down,
                                    lineWidth: 1.6,
                                    pointStyle: "line",
                                    lineDash: [5, 4],
                                    /* `datasetIndex: -1` indica a Chart.js que
                                       este ítem NO esconde ningún dataset.
                                       Con un índice válido, el clic intentaría
                                       ocultar una capa auxiliar y la gráfica se
                                       rompería. */
                                    datasetIndex: -1,
                                    hidden: false
                                });
                                items.push({
                                    text: "Meta " + meta + " %",
                                    fillStyle: "#9AA7B0",
                                    strokeStyle: "#9AA7B0",
                                    lineWidth: 1.5,
                                    pointStyle: "line",
                                    lineDash: [6, 4],
                                    datasetIndex: -1,
                                    hidden: false
                                });
                                return items;
                            }
                        }
                    },
                    tooltip: {
                        callbacks: {
                            title: items => {
                                const i = items[0] && items[0].dataIndex;
                                const p = puntos[i];
                                if (!p) return "";
                                return (p.etiqueta || diaCorto(p.fecha)) + (p.fecha ? " · " + p.fecha : "");
                            },
                            label: ctx => {
                                const i = ctx.dataIndex;
                                const p = puntos[i];
                                if (!p) return "";
                                const ds = ctx.dataset;
                                /* Solo las series de indicador llevan nombre y
                                   porcentaje; las auxiliares se omiten. */
                                if (ds.label === SERIES_GRAFICA.disponibilidad.etiqueta
                                    || ds.label === SERIES_GRAFICA.uso.etiqueta) {
                                    const esDisp = ds.label === SERIES_GRAFICA.disponibilidad.etiqueta;
                                    const valor = esDisp ? p.disponibilidad : p.operatividad;
                                    if (valor == null) {
                                        return ds.label + ": sin datos para este intervalo";
                                    }
                                    let txt = ds.label + ": " + pct(valor);
                                    if (!esDisp) {
                                        txt += " (" + p.operativas + " de " + p.total + " líneas operativas)";
                                    } else if (p.lineasConDisp) {
                                        txt += " (promedio de " + p.lineasConDisp
                                            + (p.lineasConDisp === 1 ? " línea" : " líneas") + " con horas)";
                                    }
                                    if (p.parcial) {
                                        txt += " · cobertura parcial: " + p.diasConDato
                                            + " de " + p.dias + " días";
                                    }
                                    return txt;
                                }
                                if (ds.label === "Sin datos") {
                                    if (p.futuro) return null;
                                    const falta = esHuecoDisp[i] && esHuecoUso[i] ? "ningún indicador"
                                        : esHuecoDisp[i] ? "Disponibilidad"
                                            : esHuecoUso[i] ? "Uso" : "";
                                    return falta
                                        ? "Sin datos: " + falta
                                        : null;
                                }
                                if (ds.label.indexOf("Meta") === 0) return null;
                                return null;
                            }
                        }
                    }
                },
                scales: {
                    x: {
                        grid: { display: false },
                        ticks: {
                            font: { size: 10 * k, family: '"Segoe UI", Arial, sans-serif' },
                            color: "#6b7c8a",
                            autoSkip: true,
                            maxRotation: 0
                        }
                    },
                    y: {
                        min: 0,
                        max: 100,
                        grid: { color: "#EDEDED" },
                        ticks: {
                            stepSize: 25,
                            font: { size: 10 * k, family: '"Segoe UI", Arial, sans-serif' },
                            color: "#6b7c8a",
                            callback: v => v + " %"
                        }
                    }
                }
            }
        };
    }

    /* Instancia visible. Se destruye antes de repintar para no acumular
       gráficas sobre el mismo canvas. */
    function pintarGrafica(tendencia) {
        if (graficaVisible) {
            graficaVisible.destroy();
            graficaVisible = null;
        }
        const puntos = (tendencia && tendencia.puntos) || [];
        const hayDisp = puntos.some(p => p.disponibilidad != null);
        const hayUso = puntos.some(p => p.operatividad != null);
        const conDato = (indicadorGrafica === "disponibilidad" && hayDisp)
            || (indicadorGrafica === "uso" && hayUso)
            || (indicadorGrafica === "ambos" && (hayDisp || hayUso));
        if (!modal || !conDato || !puntos.length) return;
        if (typeof window.Chart !== "function") return;
        const lienzo = modal.querySelector("[data-reporte-chart]");
        if (!lienzo) return;
        const conf = configGrafica(puntos, 1, true);
        conf.plugins = [pluginEtiquetas];
        graficaVisible = new window.Chart(lienzo, conf);
    }

    /* Copia a 2× para la exportación: misma configuración, sin animación y
       sin interacción, para que el PNG/PDF sea nítido. */
    function graficaParaExportar(puntos, ancho, alto) {
        if (typeof window.Chart !== "function" || !puntos || !puntos.length) return null;
        const hayDisp = puntos.some(p => p.disponibilidad != null);
        const hayUso = puntos.some(p => p.operatividad != null);
        const alguno = (indicadorGrafica === "disponibilidad" && hayDisp)
            || (indicadorGrafica === "uso" && hayUso)
            || (indicadorGrafica === "ambos" && (hayDisp || hayUso));
        if (!alguno) return null;
        const S = 2;
        const cv = document.createElement("canvas");
        cv.width = Math.round(ancho * S);
        cv.height = Math.round(alto * S);
        const conf = configGrafica(puntos, S, false);
        conf.options.responsive = false;
        conf.options.devicePixelRatio = 1;
        conf.options.plugins.legend.labels.padding = 8 * S;
        conf.options.plugins.reporteEtiquetas.tamano = 9 * S;
        conf.plugins = [pluginEtiquetas];
        const chart = new window.Chart(cv.getContext("2d"), conf);
        chart.update("none");
        chart.draw();
        return { canvas: cv, chart, escala: S };
    }

    /* Documento del reporte: indicadores, luego Zona Norte y Zona Sur a todo
       el ancho, total general y la tendencia debajo. Sin columna lateral. */
    function vistaHtml(global, secciones, tendencia, f, periodoDatos) {
        /* El banner amarillo repetía «último dato disponible» con una fecha
           distinta de la del corte real. El corte se muestra ya en el
           encabezado y en la aclaración de la tabla, así que solo se conserva
           el aviso cuando aporta algo distinto (serie corta o vacía). */
        const avisoTexto = String(datosActuales.avisoTendencia || "");
        const avisoRedundante = /^El último dato disponible es del /.test(avisoTexto);
        const aviso = (avisoTexto && !avisoRedundante)
            ? `<p class="reporte-aviso"><i class="fas fa-info-circle" aria-hidden="true"></i> ${escapar(avisoTexto)}</p>`
            : "";

        return `
            <div class="reporte-doc" data-reporte-doc>
                ${tarjetasHtml(global, periodoDatos)}
                ${tablaConsolidadaHtml(secciones, global, periodoDatos)}
                ${aviso}
                ${tendenciaHtml(tendencia)}
                ${secadoHtml()}
            </div>`;
    }

    /* Seccion de curvas de secado del reporte ejecutivo.
       Se omite entera si el alcance no contiene ningun tajo habilitado.
       Dentro: UNA sola curva a ancho completo y, cuando hay mas de un tajo
       habilitado en el alcance, un selector local para cambiarla sin tocar
       los filtros generales ni los KPIs. */
    function secadoHtml() {
        /* La seccion existe SIEMPRE: cuando el filtro deja tajos sin curva
           autorizada se muestra un mensaje compacto en lugar de una tarjeta
           vacia por tajo. */
        return `
            <section class="rep-bloque rep-bloque--secado" data-rep-secado
                     aria-label="Curvas de secado">
                <header class="rep-bloque-head rep-secado-head">
                    <div class="rep-secado-titulo-caja">
                        <h3 class="rep-bloque-titulo">Curvas de secado por tajo</h3>
                        <p class="rep-bloque-sub" data-rep-secado-sub></p>
                    </div>
                </header>
                <div class="rep-secado-grid" data-rep-secado-grid>
                    <div class="rep-secado-cargando">
                        <i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i>
                        <span>Cargando curvas de secado…</span>
                    </div>
                </div>
                <!-- Leyenda COMPARTIDA: una sola, centrada bajo el conjunto de
                     graficas. Reutiliza exactamente los simbolos y colores del
                     componente de curvas (mismas clases .curva-leyenda). -->
                <ul class="rep-secado-leyenda" data-rep-secado-leyenda
                    aria-label="Leyenda de las curvas de secado">
                    <li><span class="curva-leyenda curva-leyenda-nivel">
                        <svg class="curva-muestra" viewBox="0 0 22 12" aria-hidden="true" focusable="false">
                            <line x1="1" y1="6" x2="21" y2="6" stroke="#00649E" stroke-width="2" stroke-linecap="round"/>
                            <circle cx="11" cy="6" r="2.7" fill="#fff" stroke="#00649E" stroke-width="1.7"/>
                        </svg>
                        <span class="curva-leyenda-texto">Cota registrada (msnm)</span></span></li>
                    <li><span class="curva-leyenda curva-leyenda-cota">
                        <svg class="curva-muestra curva-muestra-cota" viewBox="0 0 16 12" aria-hidden="true" focusable="false">
                            <line x1="1" y1="6" x2="15" y2="6" stroke="#9aa3ab" stroke-width="2" stroke-linecap="round"/>
                        </svg>
                        <span class="curva-leyenda-texto">Cota objetivo</span></span></li>
                    <li><span class="curva-leyenda curva-relleno-item">
                        <span class="curva-relleno-muestra curva-relleno-verde" aria-hidden="true"></span>
                        <span class="curva-leyenda-texto">Bajo la cota objetivo</span></span></li>
                    <li><span class="curva-leyenda curva-relleno-item">
                        <span class="curva-relleno-muestra curva-relleno-rojo" aria-hidden="true"></span>
                        <span class="curva-leyenda-texto">Sobre la cota objetivo</span></span></li>
                </ul>
            </section>`;
    }


    /* ------------------------------------------------------------
       CURVAS DE SECADO — reutiliza el componente REAL del mapa
       ------------------------------------------------------------
       La grafica NO se reimplementa: se usan App.chartCurvaSecado() (HTML
       de la figura con su escala Auto/Manual, leyenda y controles),
       App.pintarCurvaSecado() (construye el Chart.js) y App.tablaCurvaSecado()
       (detalle de lecturas). Asi el reporte muestra EXACTAMENTE la misma curva
       que el detalle del tajo del mapa: mismos colores, sombreado, escalas y
       reglas de agregacion.

       Datos: BomCurvasSecado via SPApi.getCurvasSecado(tajo), ya cacheado por
       el componente. NO se inventan mediciones, planes ni proyecciones. */

    /* Tajos con curva habilitada EN EL REPORTE (CONFIG.reporte.curvasSecado). */
    function clavesCurvaHabilitadas() {
        const r = (CFG().curvasSecado && CFG().curvasSecado.tajos) || [];
        return r.map(t => String(t).trim().toUpperCase());
    }

    /* Clave normalizada de tajo (MAYUSCULAS con guion), igual que BomCurvasSecado. */
    function claveCurva(valor) {
        const cs = window.CurvasSecado;
        if (cs && typeof cs.claveTajo === "function") return cs.claveTajo(valor);
        return String(valor == null ? "" : valor).trim().toUpperCase().replace(/[\s_]+/g, "-");
    }

    /* Tajos habilitados que caen dentro del alcance activo (area + tajos). */
    function tajosCurvaEnAlcance() {
        const habilitadas = clavesCurvaHabilitadas();
        const alcance = tajosEfectivos(filtros).map(claveCurva);
        return habilitadas.filter(h => alcance.indexOf(h) !== -1);
    }

    /* Nombre legible de un tajo clave (TABACO -> Tabaco). */
    function nombreCurvaTajo(clave) {
        const nombres = (CFG().curvasSecado && CFG().curvasSecado.nombres) || {};
        if (nombres[clave]) return nombres[clave];
        return nombreDeTajo(clave);
    }

    /* Año de la curva: el del filtro Hasta. La curva de secado es MENSUAL
       (enero a diciembre de ese año) aunque el rango general sea otro. */
    function anioCurva() {
        const p = partesIso(String(periodo.hasta || ""));
        if (p) return p.y;
        return Number(String(periodo.hasta || "").slice(0, 4)) || new Date().getFullYear();
    }

    /* Estado LOCAL de la seccion: no toca el filtro de tajos ni los KPIs.
       `secadoInstancias` y `secadoExportCache` son mapas POR TAJO: cada curva
       tiene su canvas, su escala Auto/Manual, su detalle y sus eventos. */
    let secadoPeticion = 0;
    let secadoInstancias = {};
    let secadoExportCache = {};

    /* Registros del año de la curva. */
    function registrosDelAnio(regs, anio) {
        const sufijo = String(anio);
        return (regs || []).filter(r => r && String(r.fecha || "").slice(0, 4) === sufijo);
    }

    /* Serie MENSUAL del año (ene..dic) con la regla REAL del mapa: promedio de
       las muestras VALIDAS del mes (no de los dias del mes) y cota objetivo
       mensual declarada. Los meses sin lecturas quedan null: sin ceros ni
       interpolaciones inventadas. */
    function serieMensualAnio(regs, tajoClave, anio) {
        const filas = registrosDelAnio(regs, anio);
        const porMes = {};
        filas.forEach(r => {
            const mes = String(r.fecha || "").slice(0, 7);
            if (!/^\d{4}-\d{2}$/.test(mes)) return;
            if (!porMes[mes]) porMes[mes] = { suma: 0, n: 0, comentarios: 0 };
            const g = porMes[mes];
            if (typeof r.nivel === "number" && Number.isFinite(r.nivel)) {
                g.suma += r.nivel;
                g.n += 1;
            }
            if (r.comentario) g.comentarios += 1;
        });
        const MESES = ["ene", "feb", "mar", "abr", "may", "jun",
            "jul", "ago", "sep", "oct", "nov", "dic"];
        const cs = window.CurvasSecado;
        const salida = [];
        for (let m = 1; m <= 12; m += 1) {
            const claveMes = anio + "-" + String(m).padStart(2, "0");
            const g = porMes[claveMes];
            const cota = (cs && typeof cs.objetivoMensual === "function")
                ? cs.objetivoMensual(tajoClave, claveMes) : null;
            salida.push({
                fecha: claveMes + "-01",
                etiqueta: MESES[m - 1],
                nivel: g && g.n ? Math.round((g.suma / g.n) * 100) / 100 : null,
                lecturas: g ? g.n : 0,
                suma: g && g.n ? Math.round(g.suma * 100) / 100 : null,
                cota: Number.isFinite(cota) ? cota : null,
                comentario: g && g.comentarios ? g.comentarios + " lectura(s)" : "",
                tieneFila: !!g,
                sinMuestras: !g || g.n === 0
            });
        }
        return salida;
    }

    /* ¿Este tajo dibuja cota objetivo? Lista CERRADA del proyecto y al menos
       un mes con meta declarada. */
    function cotaAplicaEn(serie, tajoClave) {
        const lista = (window.CONFIG && CONFIG.curvasSecado
            && CONFIG.curvasSecado.tajosConCota) || [];
        const enLista = lista.some(t => claveCurva(t) === claveCurva(tajoClave));
        return enLista && (serie || []).some(d => Number.isFinite(d.cota));
    }

    /* Destruye TODAS las instancias de Chart.js de la seccion. Se llama antes
       de repintar: si no, al cambiar filtros quedaban graficas huerfanas. */
    function destruirSecado() {
        if (!modal) return;
        if (typeof window.Chart !== "function" || !window.Chart.getChart) return;
        modal.querySelectorAll("[data-rep-secado-grid] canvas").forEach(canvas => {
            try {
                const ch = window.Chart.getChart(canvas);
                if (ch) ch.destroy();
            } catch (e) { /* ya destruida */ }
        });
    }

    /* Escala vertical activa del Chart de UNA instancia (Auto o Manual). Se usa
       para congelar la escala al exportar: cada tajo puede estar en un rango
       distinto. */
    function escalaCurvaDe(raiz) {
        const canvas = raiz ? raiz.querySelector("[data-curva-canvas]") : null;
        if (!canvas || typeof window.Chart !== "function" || !window.Chart.getChart) {
            return { min: null, max: null };
        }
        try {
            const ch = window.Chart.getChart(canvas);
            if (!ch || !ch.options || !ch.options.scales || !ch.options.scales.y) {
                return { min: null, max: null };
            }
            return { min: ch.options.scales.y.min, max: ch.options.scales.y.max };
        } catch (e) { return { min: null, max: null }; }
    }

    /* Pinta la seccion: selector local + UNA curva a ancho completo (componente
       real del mapa) + detalle desplegable de lecturas. */
    function pintarSecado() {
        if (!modal) return;
        const cont = modal.querySelector("[data-rep-secado-grid]");
        if (!cont) return;
        const seccion = modal.querySelector("[data-rep-secado]");
        const sub = modal.querySelector("[data-rep-secado-sub]");

        const disponibles = tajosCurvaEnAlcance();
        const anio = anioCurva();

        if (sub) {
            sub.textContent = "Cota registrada vs cota objetivo (msnm) · "
                + (disponibles.length
                    ? disponibles.map(nombreCurvaTajo).join(" · ")
                    : "sin tajos con curva autorizada")
                + " · " + anio;
        }

        /* Sin tajos autorizados en el alcance: mensaje compacto, no una
           tarjeta vacia por tajo. */
        const leyenda = modal.querySelector("[data-rep-secado-leyenda]");
        if (!disponibles.length) {
            destruirSecado();
            secadoInstancias = {};
            secadoExportCache = {};
            cont.innerHTML = '<p class="rep-secado-vacio">No hay curvas de secado '
                + 'disponibles para los tajos seleccionados.</p>';
            cont.setAttribute("data-cols", "0");
            if (leyenda) leyenda.hidden = true;
            return;
        }
        if (leyenda) leyenda.hidden = false;

        const cs = window.CurvasSecado;
        if (!cs) {
            cont.innerHTML = '<div class="rep-secado-vacio">El componente de curvas de secado no está cargado.</div>';
            return;
        }
        const api = window.SPApi;
        if (!api || !api.puedeConsultar || !api.puedeConsultar()) {
            cont.innerHTML = '<div class="rep-secado-vacio">Sin conexión con SharePoint: no se pueden leer las curvas de secado.</div>';
            return;
        }

        /* Una tarjeta por tajo autorizado, con id DOM propio. */
        cont.innerHTML = disponibles.map((clave, i) => {
            const nombre = nombreCurvaTajo(clave);
            const idCaja = "rep-curva-" + clave.toLowerCase().replace(/[^a-z0-9]+/g, "-");
            return `<article class="rep-secado-card" data-rep-curva="${escapar(clave)}"
                        id="${escapar(idCaja)}" aria-label="Curva de secado de ${escapar(nombre)}">
                    <header class="rep-secado-card-head">
                        <h4>${escapar(nombre)}</h4>
                        <span class="rep-secado-meta">${escapar(anio)}</span>
                    </header>
                    <div class="rep-secado-cuerpo" data-rep-curva-cuerpo="${escapar(clave)}">
                        <div class="rep-secado-cargando">
                            <i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i>
                            <span>Cargando…</span>
                        </div>
                    </div>
                </article>`;
        }).join("");

        /* La rejilla se adapta al ANCHO REAL del contenedor (no al viewport):
           hasta 3 columnas si caben 3 curvas legibles, 2 si no, 1 en estrecho.
           Con 1 o 2 tajos se evitan columnas vacias. */
        ajustarRejillaSecado(cont, disponibles.length);
        /* Al cambiar el tamano de la ventana (o girar la tablet) la rejilla se
           recalcula: sin esto quedaba con las columnas del primer render. */
        if (!window.__rdSecadoResize) {
            window.__rdSecadoResize = true;
            let tResize = 0;
            window.addEventListener("resize", () => {
                clearTimeout(tResize);
                tResize = setTimeout(() => {
                    const g = document.querySelector("[data-rep-secado-grid]");
                    if (!g || !g.offsetParent) return;
                    const n = g.querySelectorAll("[data-rep-curva]").length;
                    if (!n) return;
                    ajustarRejillaSecado(g, n);
                    if (window.App && typeof App.reajustarCurvas === "function") {
                        try { App.reajustarCurvas(); } catch (e) { /* nada */ }
                    }
                }, 180);
            });
        }

        secadoPeticion += 1;
        const miPeticion = secadoPeticion;

        disponibles.forEach(clave => {
            const nombre = nombreCurvaTajo(clave);
            const cuerpo = cont.querySelector('[data-rep-curva-cuerpo="' + clave + '"]');
            if (!cuerpo) return;
            cs.cargar(clave).then(regs => {
                if (miPeticion !== secadoPeticion) return;
                const serie = serieMensualAnio(regs, clave, anio);
                const conNivel = serie.filter(d => Number.isFinite(d.nivel));
                if (!conNivel.length) {
                    cuerpo.innerHTML = `<div class="rep-secado-vacio">Sin lecturas de cota para `
                        + `${escapar(nombre)} en ${escapar(String(anio))}.</div>`;
                    return;
                }

                const aplicaCota = cotaAplicaEn(serie, clave);
                const App = window.App;
                if (!App || typeof App.chartCurvaSecado !== "function"
                    || typeof App.pintarCurvaSecado !== "function") {
                    cuerpo.innerHTML = '<div class="rep-secado-vacio">El componente gráfico de curvas de secado no está disponible.</div>';
                    return;
                }

                /* Componente REAL (mismo HTML, leyenda, ejes y controles que la
                   ficha del tajo del mapa). Cada instancia vive en su propio
                   contenedor: su canvas, su escala Auto/Manual, sus tooltips y
                   su detalle son independientes. */
                cuerpo.innerHTML = App.chartCurvaSecado(serie, {
                    tajo: clave,
                    cotaAplica: aplicaCota,
                    cotaConfirmada: true,
                    granularidad: "mes",
                    /* En el reporte no van los controles de escala ni la
                       leyenda repetida: la leyenda es COMPARTIDA. */
                    mostrarEscala: false,
                    mostrarLeyenda: false,
                    aria: "Curva de secado de " + nombre + ": cota registrada"
                        + (aplicaCota ? " y cota objetivo" : "")
                });

                try { App.pintarCurvaSecado(cuerpo); } catch (e) { /* se conserva el resto */ }

                /* Detalle de lecturas y comentarios, COLAPSADO inicialmente. */
                const tabla = typeof App.tablaCurvaSecado === "function"
                    ? App.tablaCurvaSecado(serie, {
                        tajo: clave, cotaAplica: aplicaCota,
                        cotaConfirmada: true, granularidad: "mes",
                        recurso: "rep-curva-detalle-" + clave
                    }) : "";
                if (tabla) {
                    const det = document.createElement("details");
                    det.className = "curva-detalle rep-secado-detalle";
                    det.innerHTML = '<summary><span class="curva-detalle-texto">'
                        + "Detalle de lecturas y comentarios"
                        + '</span><i class="fas fa-chevron-down curva-detalle-flecha" aria-hidden="true"></i></summary>'
                        + '<div class="rep-secado-tabla">' + tabla + "</div>";
                    cuerpo.appendChild(det);
                }

                /* Copia congelada por tajo: se guarda la escala ACTIVA de ESA
                   instancia (Auto/Manual) para que la exportacion respete el
                   rango visible. */
                const esc = escalaCurvaDe(cuerpo);
                secadoExportCache[clave] = {
                    clave: clave,
                    anio: anio,
                    item: {
                        clave: clave, nombre: nombre, anio: anio, serie: serie,
                        cotaAplica: aplicaCota, min: esc.min, max: esc.max
                    }
                };
                secadoInstancias[clave] = { clave, nombre, anio, serie };
            }).catch(err => {
                if (miPeticion !== secadoPeticion) return;
                cuerpo.innerHTML = `<div class="rep-secado-vacio">No se pudo cargar la curva: `
                    + `${escapar(err && err.message || "error")}</div>`;
            });
        });
    }

    /* Reparte las tarjetas segun el ANCHO REAL del contenedor. `data-cols`
       queda disponible para las pruebas y para el CSS. */
    function ajustarRejillaSecado(cont, n) {
        if (!cont) return;
        const ancho = cont.clientWidth || (modal ? modal.clientWidth - 40 : 0) || 0;
        let cols = 1;
        if (ancho >= 860) cols = 3;
        else if (ancho >= 560) cols = 2;
        cols = Math.max(1, Math.min(cols, n || 1));
        cont.setAttribute("data-cols", String(cols));
        cont.style.gridTemplateColumns = "repeat(" + cols + ", minmax(0, 1fr))";
    }

    /* ------------------------------------------------------------
       8. EXPORTACIÓN
       ------------------------------------------------------------ */

    function descargar(blob, nombre) {
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = nombre;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 4000);
    }

    function nombreArchivo(ext) {
        const d = instantanea();
        const f = (d && d.fechaUltimoCorte) || (datosActuales ? datosActuales.fechaCorte : hoyIso());
        return `reporte-operativo-lineas_${f}.${ext}`;
    }

    /* Dibuja el reporte completo en un canvas 2×. Se usa la copia congelada
       (`datosActuales`), no el estado vivo. */
    /* ============================================================
       EXPORTACIÓN
       ============================================================ */

    /* Datos congelados de una vez para que la captura, el PNG y el PDF no
       mezclen valores si el reporte se refresca a mitad de la exportación. */
    function instantanea() {
        const periodoDatos = agregarPeriodo(datosActuales.serie || [], filtros, periodo);
        const global = periodoDatos.global;
        const secciones = periodoDatos.secciones;
        const tendencia = construirTendencia(datosActuales.serie || [], filtros, periodo);
        const cfg = CFG();
        return {
            global, secciones, tendencia,
            fechaUltimoCorte: periodoDatos.fechaUltimoCorte,
            diasConDato: periodoDatos.diasConDato,
            titulo: cfg.tituloLineas || "Reporte operativo de líneas de bombeo",
            meta: Number(cfg.metaOperatividad) > 0 ? Number(cfg.metaOperatividad) : 90,
            fechaCorte: datosActuales.fechaCorte,
            /* Las tres fechas del encabezado, para que el PNG/PDF diga
               exactamente lo mismo que la pantalla. */
            fechaPeriodo: etiquetaPeriodoActivo(),
            fechaCorteOperativo: corteOperativoEfectivo(periodo),
            fechaRegistroHoras: datosActuales.fechaRegistroHoras || "",
            /* Rango exacto de fechas consultado (Desde – Hasta), en
               dd/mm/aaaa, para la cabecera del PNG/PDF. */
            rangoDesde: periodo.desde || "",
            rangoHasta: periodo.hasta || "",
            rangoTexto: (periodo.desde ? diaCompletoReporte(periodo.desde) : "—")
                + " – " + (periodo.hasta ? diaCompletoReporte(periodo.hasta) : "—"),
            area: textoArea(filtros.area),
            tajos: textoTajos(),
            lineas: textoLineas(),
            periodo: etiquetaPeriodoActivo()
        };
    }

    function textoArea(f) {
        if (!f || f === "TODOS") return "Todas";
        const a = (CFG().areas || []).find(x => x.id === f);
        return a ? a.nombre : f;
    }

    /* Tajos incluidos en el documento exportado. Sin controles interactivos,
       pero con la selección explícita para que el papel sea autoexplicativo. */
    function textoTajos() {
        const seleccion = filtros.tajos;
        if (seleccion === null) return "Sin selección";
        if (!seleccion || !seleccion.length) return "Todos";
        const nombres = seleccion.map(id => nombreDeTajo(id));
        if (nombres.length <= 3) return nombres.join(", ");
        return nombres.length + " tajos: " + nombres.slice(0, 4).join(", ") + "…";
    }

    /* Líneas incluidas en el documento exportado. */
    function textoLineas() {
        const sel = (filtros.lineas || []).filter(Boolean);
        const extra = filtros.soloConDatos ? " (solo con datos)" : "";
        if (!sel.length) return "Todas" + extra;
        if (sel.length <= 3) return sel.join(", ") + extra;
        return sel.length + " líneas: " + sel.slice(0, 3).join(", ") + "…" + extra;
    }

    function redondear(ctx, x, y, w, h, r) {
        ctx.beginPath();
        ctx.moveTo(x + r, y);
        ctx.arcTo(x + w, y, x + w, y + h, r);
        ctx.arcTo(x + w, y + h, x, y + h, r);
        ctx.arcTo(x, y + h, x, y, r);
        ctx.arcTo(x, y, x + w, y, r);
        ctx.closePath();
    }

    /* Dibuja el reporte completo en un canvas 2×. Se usa la instantánea, no el
       estado vivo, para que la exportación sea coherente consigo misma. */
    /* ------------------------------------------------------------
       CURVAS DE SECADO PARA LA EXPORTACIÓN
       ------------------------------------------------------------
       Reutiliza el MISMO componente del mapa: `App.chartCurvaSecado` construye
       el HTML de la figura (leyenda, ejes, escalas) y la exportacion la
       convierte a imagen en un clon oculto con el ancho de escritorio. No hay
       una segunda implementacion grafica.

       Se excluyen de la exportacion los elementos interactivos: selector
       Auto/Manual, riel, campos Max/Min y el detalle desplegable. Se conserva
       la escala activa (si el usuario esta en Manual, se respetan SUS Max y
       Min) y el nombre del tajo en lugar del selector. */

    function secadoParaExportar() {
        /* Un item por tajo autorizado del alcance, en el orden de la seccion.
           Antes solo se exportaba UNA curva; ahora salen todas las visibles. */
        const lista = tajosCurvaEnAlcance()
            .map(clave => secadoExportCache[clave] && secadoExportCache[clave].item)
            .filter(Boolean);
        return Promise.resolve(lista);
    }

    /* Rasteriza el HTML de la curva (componente real) en un canvas 2x, con la
       escala activa congelada. Devuelve el canvas o null. */
    function rasterizarCurvaSecado(item, anchoCss, altoCss) {
        const App = window.App;
        const cs = window.CurvasSecado;
        if (!App || typeof App.chartCurvaSecado !== "function"
            || typeof App.pintarCurvaSecado !== "function"
            || typeof window.Chart !== "function") return null;

        const S = 2;
        const caja = document.createElement("div");
        caja.style.cssText = "position:fixed;left:-10000px;top:0;width:"
            + anchoCss + "px;background:#fff;";
        caja.innerHTML = App.chartCurvaSecado(item.serie, {
            tajo: item.clave,
            cotaAplica: !!item.cotaAplica,
            cotaConfirmada: true,
            granularidad: "mes",
            /* Sin controles de escala ni leyenda por grafica: la exportacion
               usa la misma composicion que la pantalla (leyenda compartida). */
            mostrarEscala: false,
            mostrarLeyenda: false,
            aria: "Curva de secado de " + item.nombre
        });
        document.body.appendChild(caja);
        try {
            App.pintarCurvaSecado(caja);
            const canvas = caja.querySelector("canvas");
            if (!canvas) return null;
            const ch = window.Chart.getChart ? window.Chart.getChart(canvas) : null;
            if (!ch) return null;
            /* Escala activa (Manual respetado al exportar). */
            if (Number.isFinite(item.min) && Number.isFinite(item.max)
                && item.min < item.max) {
                ch.options.scales.y.min = item.min;
                ch.options.scales.y.max = item.max;
            }
            ch.update("none");
            ch.draw();

            const copia = document.createElement("canvas");
            copia.width = Math.round(anchoCss * S);
            copia.height = Math.round(altoCss * S);
            copia.getContext("2d").drawImage(canvas, 0, 0, copia.width, copia.height);

            /* Leyenda: la del componente, en texto limpio (el canvas solo trae
               la gráfica). Se conserva para que el papel se lea solo. */
            return { canvas: copia, leyenda: leyendaCurvaExport(item) };
        } catch (e) {
            return null;
        } finally {
            try {
                const c2 = caja.querySelector("canvas");
                if (c2 && window.Chart.getChart) {
                    const inst = window.Chart.getChart(c2);
                    if (inst) inst.destroy();
                }
            } catch (e) { /* nada */ }
            caja.remove();
        }
    }

    function leyendaCurvaExport(item) {
        const cs = window.CurvasSecado;
        const serie = item.serie || [];
        const conLectura = serie.filter(d => Number.isFinite(d.nivel)).length;
        let verde = false, rojo = false;
        if (item.cotaAplica) {
            serie.forEach(f => {
                if (!Number.isFinite(f.nivel) || !Number.isFinite(f.cota)) return;
                if (f.nivel < f.cota) verde = true;
                else if (f.nivel > f.cota) rojo = true;
            });
        }
        const partes = ["Cota registrada (msnm)"];
        if (item.cotaAplica) {
            partes.push("Cota objetivo");
            if (verde) partes.push("Bajo la cota objetivo");
            if (rojo) partes.push("Sobre la cota objetivo");
        }
        partes.push(conLectura + " de 12 meses con lectura");
        return partes.join("  ·  ");
    }

    /* Dibuja la curva en la banda completa del documento exportado. */
    /* Curvas de secado en la exportacion: cuadricula de hasta 3 columnas por
       fila, igual que en escritorio. Cada tajo conserva su escala activa. */
    function pintarSecadoExport(ctx, items, y, ancho, PAD, W, FUENTE) {
        const lista = Array.isArray(items) ? items.filter(Boolean) : (items ? [items] : []);
        if (!lista.length) return y;

        const ALTO_TIT = 22;
        const ALTO_CAB = 16;
        const ALTO_GRAF = 230;
        const ALTO_PIE = 30;
        const FILA_SEC = ALTO_CAB + ALTO_GRAF + ALTO_PIE + 16;
        const GAP = 14;

        /* Corte de pagina: la seccion nunca se parte entre hojas. */
        ctx.canvas.__cortes = ctx.canvas.__cortes || [];
        ctx.canvas.__cortes.push({ y: y - 4, minimo: ALTO_TIT + 40 });

        ctx.fillStyle = COLORES.texto;
        ctx.font = "700 13px " + FUENTE;
        ctx.fillText("Curvas de secado por tajo", PAD, y + 6);
        ctx.fillStyle = COLORES.suave;
        ctx.font = "400 9.5px " + FUENTE;
        ctx.textAlign = "right";
        ctx.fillText("Cota registrada vs cota objetivo (msnm) · "
            + lista.map(it => it.nombre + " " + it.anio).join(" · "), W - PAD, y + 6);
        ctx.textAlign = "left";
        y += ALTO_TIT;

        const cols = Math.min(3, lista.length);
        const anchoCol = (ancho - GAP * (cols - 1)) / cols;

        for (let i = 0; i < lista.length; i += cols) {
            const fila = lista.slice(i, i + cols);
            fila.forEach((item, c) => {
                const x = PAD + c * (anchoCol + GAP);
                ctx.fillStyle = COLORES.texto;
                ctx.font = "700 11.5px " + FUENTE;
                ctx.fillText(item.nombre + " · " + item.anio, x, y + 8);
                const r = rasterizarCurvaSecado(item, anchoCol, ALTO_GRAF);
                if (r && r.canvas) {
                    ctx.drawImage(r.canvas, x, y + ALTO_CAB, anchoCol, ALTO_GRAF);
                } else {
                    ctx.fillStyle = COLORES.suave;
                    ctx.font = "400 10px " + FUENTE;
                    ctx.fillText("No se pudo dibujar la curva.", x, y + ALTO_CAB + ALTO_GRAF / 2);
                }
                /* Pie de cada tarjeta: solo el conteo de meses con lectura
                   (propio de cada tajo). La leyenda va una sola vez debajo. */
                const conLectura = (item.serie || []).filter(d => Number.isFinite(d.nivel)).length;
                ctx.fillStyle = COLORES.suave;
                ctx.font = "400 8.5px " + FUENTE;
                ctx.textAlign = "center";
                ctx.fillText(conLectura + " de 12 meses con lectura",
                    x + anchoCol / 2, y + ALTO_CAB + ALTO_GRAF + 16);
                ctx.textAlign = "left";
            });
            y += FILA_SEC;
        }

        /* Leyenda compartida, centrada bajo el conjunto de graficas. */
        const leyenda = [
            { t: "Cota registrada (msnm)", tipo: "nivel" },
            { t: "Cota objetivo", tipo: "cota" },
            { t: "Bajo la cota objetivo", tipo: "verde" },
            { t: "Sobre la cota objetivo", tipo: "rojo" }
        ];
        ctx.font = "400 9.5px " + FUENTE;
        const anchos = leyenda.map(l => 26 + ctx.measureText(l.t).width);
        const anchoTotal = anchos.reduce((a, b) => a + b, 0) + 18 * (leyenda.length - 1);
        let lx = PAD + (ancho - anchoTotal) / 2;
        const ly = y + 2;
        leyenda.forEach((l, i) => {
            if (l.tipo === "nivel") {
                ctx.strokeStyle = "#00649E"; ctx.lineWidth = 2;
                ctx.beginPath(); ctx.moveTo(lx, ly); ctx.lineTo(lx + 20, ly); ctx.stroke();
                ctx.beginPath(); ctx.arc(lx + 10, ly, 2.7, 0, Math.PI * 2);
                ctx.fillStyle = "#fff"; ctx.fill();
                ctx.strokeStyle = "#00649E"; ctx.lineWidth = 1.7; ctx.stroke();
            } else if (l.tipo === "cota") {
                ctx.strokeStyle = "#9aa3ab"; ctx.lineWidth = 2;
                ctx.beginPath(); ctx.moveTo(lx, ly); ctx.lineTo(lx + 20, ly); ctx.stroke();
            } else {
                ctx.fillStyle = l.tipo === "verde" ? "#DCEFE2" : "#F7DCD4";
                ctx.strokeStyle = l.tipo === "verde" ? "#7FB98C" : "#D79B8B";
                ctx.lineWidth = 1;
                ctx.fillRect(lx + 2, ly - 5, 16, 10);
                ctx.strokeRect(lx + 2, ly - 5, 16, 10);
            }
            ctx.fillStyle = COLORES.suave;
            ctx.font = "400 9.5px " + FUENTE;
            ctx.fillText(l.t, lx + 26, ly);
            lx += anchos[i] + 18;
        });
        return y + 22;
    }

    function dibujarCanvas(secadoItem) {
        const d = instantanea();
        const S = 2;
        const W = 1180;
        const PAD = 44;
        const FILA = 30;              // filas legibles de 30 px
        const GRUPO = 36;             // cabecera de zona 36 px
        const FUENTE = '"Segoe UI", Arial, sans-serif';

        /* Tabla UNICA: cabecera de columnas + (zona + filas + subtotal) por
           seccion + fila de total general. Las ocho columnas van siempre. */
        const altoZonas = FILA
            + d.secciones.reduce((n, s) => n + GRUPO + (s.filas.length + 1) * FILA, 0)
            + FILA + 12;
        const altoGrafica = d.tendencia.puntos.length >= 2 ? 300 : 74;
        const itemsSecado = Array.isArray(secadoItem)
            ? secadoItem.filter(Boolean)
            : (secadoItem ? [secadoItem] : []);
        /* Una sola curva a ancho completo: 20 (titulo) + 230 (grafica)
           + 18 (leyenda) + 14 (margen). */
        /* En la exportacion las curvas van en cuadricula de 3 columnas por
           fila (igual que en escritorio), una fila por cada 3 tajos. */
        const filasSecado = itemsSecado.length ? Math.ceil(itemsSecado.length / 3) : 0;
        /* 16 cab + 230 grafica + 30 pie + 16 margen + 22 leyenda compartida. */
        const altoSecado = filasSecado ? (filasSecado * 292 + 24) : 0;
        const H = PAD * 2 + 96 + 92 + 46 + altoZonas + 70 + altoGrafica + altoSecado + 26;

        const cv = document.createElement("canvas");
        cv.width = W * S;
        cv.height = H * S;
        const ctx = cv.getContext("2d");
        ctx.scale(S, S);
        ctx.fillStyle = "#FFFFFF";
        ctx.fillRect(0, 0, W, H);
        ctx.textBaseline = "middle";

        const derecha = (txt, x, yy) => {
            ctx.textAlign = "right";
            ctx.fillText(txt, x, yy);
            ctx.textAlign = "left";
        };

        /* --- Cabecera corporativa (misma identidad que la pantalla) ---
           Fondo blanco, título en el turquesa del botón Mapa y textos
           oscuros. Debajo: subtítulo, rango consultado y, en la misma línea,
           el corte operativo y el último registro. Sin fondos de color. */
        const ACENTO = "#00AFAA";
        const altoBanda = 92;
        ctx.fillStyle = "#FFFFFF";
        ctx.fillRect(0, 0, W, altoBanda);

        let y = PAD - 22;
        ctx.fillStyle = ACENTO;
        ctx.font = "700 21px " + FUENTE;
        ctx.fillText(d.titulo, PAD, y);
        y += 20;
        ctx.font = "400 11.5px " + FUENTE;
        ctx.fillStyle = "#4D6070";
        ctx.fillText("Superintendencia de Energía · Mina Cerrejón", PAD, y);
        y += 21;
        ctx.font = "700 12.5px " + FUENTE;
        ctx.fillStyle = "#101C26";
        ctx.fillText(d.rangoTexto, PAD, y);
        y += 18;

        /* Corte operativo y último registro en la misma línea, etiquetas
           cortas como en pantalla. */
        const etqCorte = "Corte operativo:";
        ctx.font = "400 10.5px " + FUENTE;
        ctx.fillStyle = "#6b7c8a";
        ctx.fillText(etqCorte, PAD, y);
        const anchoCorte = ctx.measureText(etqCorte).width;
        const txtCorte = d.fechaCorteOperativo ? diaCompletoReporte(d.fechaCorteOperativo) : "—";
        ctx.font = "700 11px " + FUENTE;
        ctx.fillStyle = "#101C26";
        ctx.fillText(txtCorte, PAD + anchoCorte + 5, y);
        const anchoFechaCorte = ctx.measureText(txtCorte).width;

        const xHoras = PAD + anchoCorte + anchoFechaCorte + 26;
        const etqHoras = "Último registro:";
        ctx.font = "400 10.5px " + FUENTE;
        ctx.fillStyle = "#6b7c8a";
        ctx.fillText(etqHoras, xHoras, y);
        const anchoHoras = ctx.measureText(etqHoras).width;
        ctx.font = "700 11px " + FUENTE;
        ctx.fillStyle = "#101C26";
        ctx.fillText(d.fechaRegistroHoras ? diaCompletoReporte(d.fechaRegistroHoras) : "—",
            xHoras + anchoHoras + 5, y);

        /* Línea divisoria gris claro debajo del encabezado. */
        ctx.strokeStyle = "#DDE4E9";
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(PAD, altoBanda);
        ctx.lineTo(W - PAD, altoBanda);
        ctx.stroke();

        y = altoBanda + 18;

        /* Filtros aplicados: se imprimen porque el visor no los exporta. */
        ctx.font = "400 10.5px " + FUENTE;
        ctx.fillStyle = COLORES.suave;
        ctx.fillText("Área: " + d.area + "     ·     Tajos: " + d.tajos, PAD, y);
        derecha("Generado: " + datosActuales.generado, W - PAD, y);
        y += 14;
        ctx.fillStyle = COLORES.suave;
        ctx.font = "400 10.5px " + FUENTE;
        ctx.fillText("Líneas: " + d.lineas, PAD, y);
        y += 16;

        /* --- Cinco tarjetas: totales, operativas, standby, uso y disponibilidad --- */
        const principales = [
            ["LÍNEAS TOTALES", String(d.global.total), COLORES.texto, null, null],
            ["LÍNEAS OPERATIVAS", String(d.global.operativas), COLORES.operativo, null, null],
            ["LÍNEAS EN STANDBY", String(d.global.standby), COLORES.standby, null, null],
            ["USO", pct(d.global.operatividad), COLORES.azul,
                "Ponderado · meta " + d.meta + " %",
                claseMeta(d.global.operatividad, d.meta)],
            ["DISPONIBILIDAD", pct(d.global.disponibilidad), COLORES.teal,
                d.global.disponibilidadDetalle
                    ? (d.global.disponibilidadDetalle.parcial
                        ? "Ponderado · " + d.global.disponibilidadDetalle.conDato
                            + " de " + d.global.disponibilidadDetalle.total + " líneas-día"
                        : (d.diasConDato
                            ? (d.diasConDato === 1 ? "1 día" : d.diasConDato + " días")
                            : "Sin días con datos"))
                    : "Sin reporte de horas",
                claseMeta(d.global.disponibilidad, d.meta)]
        ];
        const tw5 = (W - PAD * 2 - 10 * 4) / 5;
        const fondoPastel = {
            "is-bajo": ["#FCEDE9", "#E9BFB3", "#8E3418"],
            "is-cumple": ["#EAF5EB", "#B6D9BA", "#276B30"],
            "is-neutro": ["#F4F6F7", "#DCE3E7", "#6b7c8a"]
        };
        principales.forEach((t, i) => {
            const x = PAD + i * (tw5 + 10);
            const pastel = t[4] ? fondoPastel[t[4]] : null;
            const colorValor = pastel ? pastel[2] : t[2];

            ctx.fillStyle = pastel ? pastel[0] : COLORES.panel;
            ctx.strokeStyle = pastel ? pastel[1] : COLORES.borde;
            ctx.lineWidth = 1;
            redondear(ctx, x, y, tw5, 76, 10);
            ctx.fill();
            ctx.stroke();
            ctx.fillStyle = COLORES.suave;
            ctx.font = "700 8.5px " + FUENTE;
            ctx.fillText(t[0], x + 12, y + 19);
            ctx.fillStyle = colorValor;
            ctx.font = "700 24px " + FUENTE;
            ctx.fillText(t[1], x + 12, y + 45);
            if (t[3]) {
                ctx.fillStyle = COLORES.suave;
                ctx.font = "600 9px " + FUENTE;
                ctx.fillText(t[3].length > 22 ? t[3].slice(0, 21) + "…" : t[3], x + 12, y + 63);
            }
        });
        y += 76 + 12;

        /* --- Franja compacta: los estados del ultimo corte ---
           Se imprime el mismo conteo que la tarjeta «Estado de las lineas» de
           pantalla. «Sin reporte» solo aparece si hay lineas en ese estado. */
        const estados = [
            ["Operativas", d.global.operativas, COLORES.operativo],
            ["Standby", d.global.standby, COLORES.standby],
            ["Down", d.global.down, COLORES.down],
            ["En proceso", d.global.enProceso, COLORES["en proceso"]],
            ["Sin reporte", d.global.sinEstado, "#DCE4EA"]
        ].filter(e => e[0] !== "Sin reporte" || e[1] > 0);
        let ex = PAD;
        ctx.font = "600 11px " + FUENTE;
        estados.forEach(e => {
            const anchoTxt = ctx.measureText(e[0] + " " + e[1]).width;
            const ancho = anchoTxt + 40;
            ctx.fillStyle = "#F6F8F9";
            redondear(ctx, ex, y, ancho, 28, 7);
            ctx.fill();
            ctx.fillStyle = e[2];
            redondear(ctx, ex + 12, y + 11, 6, 6, 3);
            ctx.fill();
            ctx.fillStyle = "#4D6070";
            ctx.font = "600 11px " + FUENTE;
            ctx.fillText(e[0], ex + 26, y + 15);
            ctx.fillStyle = COLORES.texto;
            ctx.font = "700 11.5px " + FUENTE;
            ctx.fillText(String(e[1]), ex + 26 + ctx.measureText(e[0]).width + 6, y + 15);
            ex += ancho + 8;
        });
        y += 28 + 18;

        /* --- Tabla unica (zona / tajo) con las OCHO columnas ---
           Misma informacion que la tabla en pantalla: Tajo, Lineas,
           Operativas, Standby, Down, En proceso, Uso y Disponibilidad.
           Por zona: cabecera con su subtotal y cantidad de tajos; debajo sus
           tajos; al final, Total general. Uso y Disponibilidad son numeros. */
        const cols = [
            { t: "Tajo", w: 300, al: "left" },
            { t: "Lineas", w: 74, al: "right" },
            { t: "Operativas", w: 92, al: "right" },
            { t: "Standby", w: 82, al: "right" },
            { t: "Down", w: 68, al: "right" },
            { t: "En proceso", w: 92, al: "right" },
            { t: "Uso", w: 82, al: "right" },
            { t: "Disponibilidad", w: 122, al: "right" }
        ];
        const anchoTabla = W - PAD * 2;
        const totalCols = cols.reduce((n, c) => n + c.w, 0);
        const escalaCols = anchoTabla / totalCols;
        const bordeDer = [];
        let acc = PAD;
        cols.forEach(c => { acc += c.w * escalaCols; bordeDer.push(acc - 14); });

        cv.__cortes = [];

        /* Encabezado de columnas: color nativo de la tabla (#F4F7F9). */
        ctx.fillStyle = "#F4F7F9";
        ctx.fillRect(PAD, y, anchoTabla, FILA);
        ctx.fillStyle = "#4D6070";
        ctx.font = "700 9.5px " + FUENTE;
        ctx.fillText(cols[0].t.toUpperCase(), PAD + 14, y + FILA / 2);
        cols.forEach((c, i) => {
            if (i === 0) return;
            derecha(c.t.toUpperCase(), bordeDer[i], y + FILA / 2);
        });
        y += FILA;

        /* Color del porcentaje segun la meta, igual que en pantalla. */
        const colorMeta = valor => {
            if (valor == null) return "#7A8696";
            return Number(valor) >= d.meta ? "#1E8E5A" : "#D64545";
        };

        const filaTabla = (valores, opciones) => {
            const op = opciones || {};
            if (op.fondo) { ctx.fillStyle = op.fondo; ctx.fillRect(PAD, y, anchoTabla, FILA); }
            ctx.strokeStyle = "#EEF1F3";
            ctx.lineWidth = 1;
            ctx.beginPath();
            ctx.moveTo(PAD, y + FILA - 0.5);
            ctx.lineTo(PAD + anchoTabla, y + FILA - 0.5);
            ctx.stroke();

            /* Primera columna (Tajo) con sangria propia. */
            ctx.font = (op.negrita ? "700 " : "400 ") + "12px " + FUENTE;
            ctx.fillStyle = op.color || COLORES.texto;
            ctx.fillText(String(valores[0]), PAD + (op.sangria ? 26 : 14), y + FILA / 2);

            valores.forEach((v, i) => {
                if (i === 0) return;
                /* Las dos ultimas columnas (Uso y Disponibilidad) se pintan con
                   el color de la meta; el resto, con el color de la fila. */
                const esPct = i >= valores.length - 2;
                ctx.fillStyle = esPct
                    ? (op.colorPct || colorMeta(op.valoresPct ? op.valoresPct[i - (valores.length - 2)] : null))
                    : (op.color || COLORES.texto);
                ctx.font = (esPct || op.negrita ? "700 " : "400 ") + "12px " + FUENTE;
                derecha(String(v == null ? "—" : v), bordeDer[i], y + FILA / 2);
            });
            y += FILA;
        };

        d.secciones.forEach(sec => {
            const nTajos = sec.filas.length;
            const t = sec.total;
            /* Fila de ZONA = su subtotal y la cantidad de tajos, igual que en
               pantalla. Nunca se parte de su primera fila de tajo. */
            cv.__cortes.push({ y: y - 4, minimo: GRUPO + FILA * 2 + 10 });

            ctx.fillStyle = "#F5F8FA";
            ctx.fillRect(PAD, y, anchoTabla, GRUPO);
            ctx.fillStyle = "#C9D6DF";
            ctx.fillRect(PAD, y + GRUPO - 1, anchoTabla, 1);

            ctx.font = "700 11.5px " + FUENTE;
            ctx.fillStyle = COLORES.azul;
            const nombreZona = "ZONA " + sec.nombre.toUpperCase();
            /* El ancho se mide con la MISMA fuente del nombre; si se mide
               despues de cambiar la fuente, la etiqueta de tajos se monta
               encima del nombre de la zona. */
            const anchoZona = ctx.measureText(nombreZona).width;
            ctx.fillText(nombreZona, PAD + 14, y + GRUPO / 2);
            ctx.font = "600 10px " + FUENTE;
            ctx.fillStyle = COLORES.suave;
            ctx.fillText("· " + nTajos + (nTajos === 1 ? " tajo" : " tajos"),
                PAD + 14 + anchoZona + 8, y + GRUPO / 2);

            const subtotal = [
                t.total, t.operativas, t.standby, t.down, t.enProceso,
                pct(t.operatividad), pct(t.disponibilidad)
            ];
            subtotal.forEach((v, i) => {
                const col = i + 1;
                ctx.fillStyle = col >= 6
                    ? colorMeta(col === 6 ? t.operatividad : t.disponibilidad)
                    : COLORES.texto;
                ctx.font = "700 12px " + FUENTE;
                derecha(String(v == null ? "—" : v), bordeDer[col], y + GRUPO / 2);
            });
            y += GRUPO;

            sec.filas.forEach(f => filaTabla([
                f.etiqueta, f.total, f.operativas, f.standby, f.down, f.enProceso,
                pct(f.operatividad), pct(f.disponibilidad)
            ], { sangria: true, valoresPct: [f.operatividad, f.disponibilidad] }));

            y += 10;
        });

        /* --- Total general, con las ocho columnas --- */
        ctx.fillStyle = "rgba(0,100,158,.09)";
        redondear(ctx, PAD, y, anchoTabla, FILA + 6, 8);
        ctx.fill();
        ctx.strokeStyle = COLORES.azul;
        ctx.lineWidth = 2;
        ctx.beginPath();
        ctx.moveTo(PAD, y);
        ctx.lineTo(PAD + anchoTabla, y);
        ctx.stroke();

        const gt = d.global;
        ctx.fillStyle = COLORES.azul;
        ctx.font = "700 12px " + FUENTE;
        ctx.fillText("TOTAL GENERAL", PAD + 14, y + (FILA + 6) / 2);
        const totales = [
            gt.total, gt.operativas, gt.standby, gt.down, gt.enProceso,
            pct(gt.operatividad), pct(gt.disponibilidad)
        ];
        totales.forEach((v, i) => {
            const col = i + 1;
            const esPct = col >= 6;
            ctx.fillStyle = esPct ? colorMeta(col === 6 ? gt.operatividad : gt.disponibilidad)
                : COLORES.texto;
            ctx.font = "700 12px " + FUENTE;
            derecha(String(v == null ? "—" : v), bordeDer[col], y + (FILA + 6) / 2);
        });
        y += FILA + 6 + 16;

        /* --- Tendencia: Chart.js dibujado aparte y compuesto aquí --- */
        const serieDisp = d.tendencia.puntos.filter(p => p.disponibilidad != null).length;
        const serieUso = d.tendencia.puntos.filter(p => p.operatividad != null).length;
        const conDato = Math.max(serieDisp, serieUso);
        ctx.fillStyle = COLORES.texto;
        ctx.font = "700 13px " + FUENTE;
        ctx.fillText(tituloGrafica(), PAD, y + 6);
        ctx.fillStyle = COLORES.suave;
        ctx.font = "400 9.5px " + FUENTE;
        derecha("Meta " + d.meta + " % (discontinua gris)     ·     " + d.periodo, W - PAD, y + 6);
        y += 18;

        if (conDato >= 1 && d.tendencia.puntos.length >= 1) {
            const altoLienzo = 236;
            const anchoLienzo = anchoTabla;
            const graf = graficaParaExportar(d.tendencia.puntos, anchoLienzo, altoLienzo);
            if (graf) {
                ctx.drawImage(graf.canvas, PAD, y, anchoLienzo, altoLienzo);
                graf.chart.destroy();
                y += altoLienzo + 10;
            } else {
                pintarTendenciaManual(ctx, d.tendencia.puntos, PAD, y, anchoTabla, 200, d.meta, FUENTE);
                y += 210;
            }
        } else {
            ctx.fillStyle = COLORES.suave;
            ctx.font = "400 11px " + FUENTE;
            ctx.fillText("Ningún intervalo del período seleccionado tiene registro.", PAD, y + 12);
            y += 40;
        }

        ctx.fillStyle = COLORES.suave;
        ctx.font = "400 9.5px " + FUENTE;
        /* Pie de la gráfica exportada. La leyenda del gráfico ya nombra cada
           serie y la meta; aquí solo se documenta la fórmula del indicador
           visible, sin repetir el texto de la leyenda. */
        const pieSeries = indicadorGrafica === "ambos"
            ? "Disponibilidad: promedio de las líneas completas con horas · Uso: líneas operativas / total"
            : (indicadorGrafica === "uso"
                ? "Uso = líneas operativas / total de líneas completas × 100"
                : "Disponibilidad = promedio de las disponibilidades de las líneas completas incluidas");
        ctx.fillText(pieSeries + " · Rojo en la base: sin datos.", PAD, y + 10);
        y += 26;

        /* Curvas de secado: requisito 12 del reporte ejecutivo. Se imprimen
           todas las del alcance activo, con los datos ya consultados. */
        if (itemsSecado.length) {
            y = pintarSecadoExport(ctx, itemsSecado, y, anchoTabla, PAD, W, FUENTE);
        }
        cv.__cortes = cv.__cortes || [];

        cv.__alto = y + 26;

        /* Recorte al alto realmente dibujado: `H` es una estimación y dejaba
           una franja blanca al final que se notaba en el PDF. */
        const altoFinal = Math.min(H, Math.ceil(cv.__alto));
        if (altoFinal < H) {
            const recorte = document.createElement("canvas");
            recorte.width = cv.width;
            recorte.height = altoFinal * S;
            const rctx = recorte.getContext("2d");
            rctx.fillStyle = "#FFFFFF";
            rctx.fillRect(0, 0, recorte.width, recorte.height);
            rctx.drawImage(cv, 0, 0);
            recorte.__alto = cv.__alto;
            recorte.__cortes = cv.__cortes || [];
            return recorte;
        }
        return cv;
    }

    /* Respaldo sin Chart.js: misma lectura de la tendencia, dibujada a mano.
       Solo se usa si la librería no está disponible. Respeta los huecos: la
       línea azul se corta y la ausencia se marca en rojo sobre la base. */
    function pintarTendenciaManual(ctx, puntos, x0, y0, ancho, alto, meta, FUENTE) {
        const ML = 44, MB = 26, MT = 10;
        const iw = ancho - ML - 10, ih = alto - MT - MB;
        const base = y0 + MT + ih;
        /* Con un solo punto se dibuja centrado: `puntos.length - 1` sería 0 y
           la división daría NaN. */
        const gx = i => x0 + ML + (puntos.length <= 1 ? iw / 2 : (i * iw) / (puntos.length - 1));
        const gy = v => base - (Math.max(0, Math.min(100, v)) / 100) * ih;

        ctx.strokeStyle = "#EDEDED";
        ctx.lineWidth = 1;
        [0, 25, 50, 75, 100].forEach(v => {
            ctx.beginPath();
            ctx.moveTo(x0 + ML, gy(v));
            ctx.lineTo(x0 + ML + iw, gy(v));
            ctx.stroke();
            ctx.fillStyle = "#8a939b";
            ctx.font = "400 9px " + FUENTE;
            ctx.textAlign = "right";
            ctx.fillText(v + " %", x0 + ML - 6, gy(v));
        });
        ctx.textAlign = "left";

        /* Meta: gris discontinua, distinta de la ausencia. */
        ctx.strokeStyle = "#9AA7B0";
        ctx.setLineDash([6, 4]);
        ctx.beginPath();
        ctx.moveTo(x0 + ML, gy(meta));
        ctx.lineTo(x0 + ML + iw, gy(meta));
        ctx.stroke();
        ctx.setLineDash([]);

        /* Capa de ausencia: puntos rojos en la base unidos por punteada, con
           las verticales hacia el último dato válido. */
        ctx.strokeStyle = COLORES.down;
        ctx.setLineDash([5, 4]);
        let anterior = null;
        puntos.forEach((p, i) => {
            if (p.operatividad != null) { anterior = { i, v: p.operatividad }; return; }
            if (p.futuro) return;
            const px = gx(i);
            if (anterior) {
                ctx.beginPath();
                ctx.moveTo(gx(anterior.i), gy(anterior.v));
                ctx.lineTo(px, base);
                ctx.stroke();
                anterior = null;
            } else {
                const prev = gx(Math.max(0, i - 1));
                ctx.beginPath();
                ctx.moveTo(prev, base);
                ctx.lineTo(px, base);
                ctx.stroke();
            }
        });
        ctx.setLineDash([]);

        /* Línea azul: se dibuja por tramos continuos. */
        ctx.strokeStyle = COLORES.azul;
        ctx.lineWidth = 2.2;
        let tramo = [];
        const cerrarTramo = () => {
            if (tramo.length > 1) {
                ctx.beginPath();
                tramo.forEach((pt, n) => { if (n === 0) ctx.moveTo(pt.x, pt.y); else ctx.lineTo(pt.x, pt.y); });
                ctx.stroke();
            }
            tramo = [];
        };
        puntos.forEach((p, i) => {
            if (p.operatividad == null) { cerrarTramo(); return; }
            tramo.push({ x: gx(i), y: gy(p.operatividad) });
        });
        cerrarTramo();

        /* Puntos y rótulos numéricos. Solo se rotulan si caben. */
        const rotular = puntos.length <= 14;
        puntos.forEach((p, i) => {
            const px = gx(i);
            if (p.operatividad == null) {
                if (!p.futuro) {
                    ctx.fillStyle = COLORES.down;
                    ctx.beginPath();
                    ctx.arc(px, base, 3.6, 0, Math.PI * 2);
                    ctx.fill();
                }
            } else {
                const py = gy(p.operatividad);
                ctx.fillStyle = "#fff";
                ctx.strokeStyle = COLORES.azul;
                ctx.lineWidth = 2;
                ctx.beginPath();
                ctx.arc(px, py, 4, 0, Math.PI * 2);
                ctx.fill();
                ctx.stroke();
                if (rotular) {
                    ctx.fillStyle = p.operatividad >= meta ? "#2C7A36" : "#A2401F";
                    ctx.font = "600 9px " + FUENTE;
                    ctx.textAlign = "center";
                    ctx.fillText(pct(p.operatividad), px, py - 11);
                }
            }
            ctx.fillStyle = "#8a939b";
            ctx.font = "400 9.5px " + FUENTE;
            ctx.textAlign = "center";
            ctx.fillText(p.etiqueta || p.fecha.slice(5), px, base + 14);
        });
        ctx.textAlign = "left";
    }

    function exportarPNG() {
        if (!datosActuales) return;
        esperarRender()
            .then(() => secadoParaExportar())
            .then(items => {
                const cv = dibujarCanvas(items);
                if (!cv || !cv.width || !cv.height) throw new Error("el lienzo del reporte quedó vacío");
                validarCaptura(cv);
                return new Promise((res, rej) => {
                    cv.toBlob(blob => {
                        if (!blob || blob.size < 2000) {
                            rej(new Error("la imagen generada quedó vacía"));
                            return;
                        }
                        descargar(blob, nombreArchivo("png"));
                        res();
                    }, "image/png", 1);
                });
            })
            .catch(error => {
                if (window.App && App.toast) App.toast("[ERROR] No se pudo generar la imagen: " + error.message, "error");
            });
    }

    /* PDF 1.4 armado a mano. Cada página coloca la MISMA imagen en el espacio
       de página (utilW × altoEscalado) y la recorta por MediaBox; así cada hoja
       muestra la franja que le corresponde sin reescalados anómalos. */
    function exportarPDF() {
        if (!datosActuales) return;
        esperarRender()
            .then(() => secadoParaExportar())
            .then(items => {
                try {
                    generarPDF(items);
                } catch (error) {
                    if (window.App && App.toast) {
                        App.toast("[ERROR] No se pudo generar el PDF: " + error.message, "error");
                    }
                }
            });
    }

    function generarPDF(secadoItems) {
        const cv = dibujarCanvas(secadoItems);
        if (!cv || !cv.width || !cv.height) {
            throw new Error("el lienzo del reporte quedó vacío");
        }
        validarCaptura(cv);

        const jpeg = cv.toDataURL("image/jpeg", 0.94);
        const comilla = jpeg.indexOf(",");
        if (comilla < 0 || jpeg.length < 2000) {
            throw new Error("no se pudo codificar la imagen del reporte");
        }
        const bytes = base64ABinario(jpeg.slice(comilla + 1));
        if (!bytes.length) throw new Error("la imagen codificada quedó vacía");

        const A4 = { w: 595.28, h: 841.89 };
        const margen = 24;
        const utilW = A4.w - margen * 2;
        const utilH = A4.h - margen * 2;
        const escala = utilW / cv.width;
        const altoEscalado = cv.height * escala;
        const paginas = Math.max(1, Math.ceil(altoEscalado / utilH));

        const objetos = [];
        const push = contenido => { objetos.push(contenido); return objetos.length; };
        const idCatalogo = push(null);
        const idPaginas = push(null);
        const idFont = push("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
        const idImagen = push({
            dict: `<< /Type /XObject /Subtype /Image /Width ${cv.width} /Height ${cv.height} `
                + `/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${bytes.length} >>`,
            stream: bytes
        });

        const cortes = (cv.__cortes || []).map(c => ({
            y: c.y * escala,
            minimo: (c.minimo || 40) * escala
        }));

        const idsPaginas = [];
        let offset = 0;
        for (let p = 0; p < paginas; p++) {
            let altoPag = Math.min(utilH, altoEscalado - offset);
            if (p < paginas - 1) {
                const fin = offset + altoPag;
                const conflicto = cortes.find(c => c.y > offset + 40 && c.y + c.minimo > fin);
                if (conflicto) altoPag = Math.max(200, conflicto.y - offset - 4);
            }

            /* La imagen completa se sitúa de modo que su borde superior
               coincida con el borde superior de ESTA página desplazado por
               el alto ya consumido. El MediaBox recorta el resto. */
            const yImagen = A4.h - margen - altoEscalado + offset;
            const contenido = [
                "q",
                `${utilW.toFixed(3)} 0 0 ${altoEscalado.toFixed(3)} `
                    + `${margen.toFixed(3)} ${yImagen.toFixed(3)} cm`,
                "/Im0 Do",
                "Q"
            ].join("\n");

            const idContenido = push({
                dict: `<< /Length ${contenido.length} >>`,
                stream: contenido
            });
            const idPagina = push(
                `<< /Type /Page /Parent ${idPaginas} 0 R /MediaBox [0 0 ${A4.w} ${A4.h}] `
                + `/Resources << /XObject << /Im0 ${idImagen} 0 R >> /Font << /F1 ${idFont} 0 R >> >> `
                + `/Contents ${idContenido} 0 R >>`
            );
            idsPaginas.push(idPagina);
            offset += altoPag;
        }

        objetos[idCatalogo - 1] = `<< /Type /Catalog /Pages ${idPaginas} 0 R >>`;
        objetos[idPaginas - 1] = `<< /Type /Pages /Count ${idsPaginas.length} `
            + `/Kids [${idsPaginas.map(i => i + " 0 R").join(" ")}] >>`;

        const pdf = construirPDF(objetos, idCatalogo);
        const blob = new Blob([pdf], { type: "application/pdf" });
        if (blob.size < 5000) throw new Error("el PDF generado quedó vacío");
        descargar(blob, nombreArchivo("pdf"));
    }

    /* Comprueba que la captura tenga contenido real. Evita descargar un archivo
       en blanco cuando la gráfica o el documento no llegaron a pintarse. */
    function validarCaptura(cv) {
        const ctx = cv.getContext("2d");
        const muestra = ctx.getImageData(0, 0, cv.width, Math.min(cv.height, 600));
        const datos = muestra.data;
        let distintos = 0;
        for (let i = 0; i < datos.length; i += 40) {
            if (datos[i] < 245 || datos[i + 1] < 245 || datos[i + 2] < 245) distintos++;
        }
        if (distintos < 20) {
            throw new Error("la captura del reporte salió en blanco");
        }
    }

    /* Espera fuentes y un cuadro de animación: garantiza que Chart.js y la
       tipografía estén pintados antes de capturar. */
    function esperarRender() {
        const fuentes = document.fonts && document.fonts.ready
            ? document.fonts.ready.catch(() => null)
            : Promise.resolve();
        return fuentes.then(() => new Promise(res => {
            requestAnimationFrame(() => requestAnimationFrame(res));
        }));
    }


    function base64ABinario(b64) {
        const limpio = String(b64).replace(/[^A-Za-z0-9+/=]/g, "");
        const bin = atob(limpio);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        return bytes;
    }

    /* Ensambla el archivo PDF con su tabla de referencias. */
    function construirPDF(objetos, idRaiz) {
        const enc = new TextEncoder();
        const partes = [];
        let offset = 0;
        const offsets = [];

        const escribir = datos => {
            const bytes = typeof datos === "string" ? enc.encode(datos) : datos;
            partes.push(bytes);
            offset += bytes.length;
        };

        escribir("%PDF-1.4\n%\u00E2\u00E3\u00CF\u00D3\n");

        objetos.forEach((obj, i) => {
            offsets[i] = offset;
            escribir(`${i + 1} 0 obj\n`);
            if (obj && typeof obj === "object") {
                escribir(obj.dict + "\nstream\n");
                escribir(obj.stream);
                escribir("\nendstream\n");
            } else {
                escribir(String(obj == null ? "<< >>" : obj) + "\n");
            }
            escribir("endobj\n");
        });

        const inicioXref = offset;
        let xref = `xref\n0 ${objetos.length + 1}\n0000000000 65535 f \n`;
        offsets.forEach(o => {
            xref += String(o).padStart(10, "0") + " 00000 n \n";
        });
        escribir(xref);
        escribir(`trailer\n<< /Size ${objetos.length + 1} /Root ${idRaiz} 0 R >>\nstartxref\n${inicioXref}\n%%EOF\n`);

        const total = partes.reduce((n, p) => n + p.length, 0);
        const salida = new Uint8Array(total);
        let pos = 0;
        partes.forEach(p => { salida.set(p, pos); pos += p.length; });
        return salida;
    }

    /* ------------------------------------------------------------
       9. ARRANQUE
       ------------------------------------------------------------ */

    function init() {
        /* El botón #mapa-reporte-toggle lo crea `renderEstacionesMapa()`, que
           corre DESPUÉS de DOMContentLoaded (este módulo se carga antes de
           app.js). Por eso se usa delegación: el listener vive en document y
           encuentra el botón cuando exista, sin depender del orden. */
        if (document.__reporteDelegado) return;
        document.__reporteDelegado = true;
        document.addEventListener("click", ev => {
            const btn = ev.target.closest && ev.target.closest("#mapa-reporte-toggle");
            if (btn) abrir();
        });
    }

    /* Hook de sincronización: si el reporte está abierto, se repinta con los
       datos nuevos sin cerrar el modal ni perder los filtros. */
    function alSincronizar() {
        if (modal && !modal.hidden) cargar();
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", init);
    } else {
        init();
    }

    window.ReporteBombeo = {
        abrir,
        cerrar,
        alSincronizar,
        /* Expuesto para pruebas de aceptación. */
        lineasCompletas,
        recolectar: lineasCompletas,
        agregar,
        construirTendencia,
        consolidarEstadoLinea,
        normalizarClaveArea,
        areaDeTajo: tajo => areaDeTajo(tajo, mapaDeAreas()),
        filtros: () => Object.assign({}, filtros),
        periodo: () => Object.assign({}, periodo),
        datos: () => datosActuales,
        _dibujar: dibujarCanvas,
        _secado: secadoParaExportar,
        _serie: () => (datosActuales && datosActuales.serie) || [],
        _tendencia: f => construirTendencia((datosActuales && datosActuales.serie) || [], f || filtros, periodo)
    };
})();
