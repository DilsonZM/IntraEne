/* ============================================================================
   CURVAS DE SECADO — componente compartido (reporte.js + app.js)
   ----------------------------------------------------------------------------
   Lógica PURA y reutilizable para las curvas de nivel de agua por tajo.
   No crea listas ni datos: todo sale de `SPApi.getCurvasSecado(tajo)`
   (lista BomCurvasSecado) y de `CONFIG.curvasSecado`.

   Lo que se extrae aquí es EXACTAMENTE la lógica que ya usa el mapa:
     · claveTajo()        normaliza tajo a MAYÚSCULAS con guion.
     · anclajesObjetivo   objetivos mensuales FYB27 anclados al día 1.
     · objetivoCurvaEn    interpolación lineal entre anclas (no extrapola).
     · fechaMinimaCurva   período del proyecto: antes no se dibuja.
     · construirSerie    serie diaria del rango con huecos reales.
     · resumenSerie      último nivel, cota, diferencia y fecha.
   El mapa sigue siendo la autoridad de su propio render: si este módulo no
   está cargado, `app.js` mantiene su implementación intacta.
   ============================================================================ */
(function (root) {
    "use strict";

    const CFG = () => (root.CONFIG && root.CONFIG.curvasSecado) || {};

    /* ---------- utilidades de fecha (sin Date para no depender de la TZ) ---------- */
    function claveTajo(valor) {
        return String(valor == null ? "" : valor)
            .trim().toUpperCase().replace(/[\s_]+/g, "-");
    }

    function fechaADia(iso) {
        const p = String(iso || "").split("-");
        if (p.length !== 3) return NaN;
        return Math.floor(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2])) / 86400000);
    }

    function diaAFecha(dia) {
        const d = new Date(dia * 86400000);
        const y = d.getUTCFullYear();
        const m = String(d.getUTCMonth() + 1).padStart(2, "0");
        const dd = String(d.getUTCDate()).padStart(2, "0");
        return y + "-" + m + "-" + dd;
    }

    function sumarDias(iso, n) {
        const d = fechaADia(iso);
        if (!isFinite(d)) return iso;
        return diaAFecha(d + n);
    }

    function diasDelMes(anio, mes) {
        const bisiesto = (anio % 4 === 0 && anio % 100 !== 0) || (anio % 400 === 0);
        const dias = [31, bisiesto ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        return dias[mes - 1] || 30;
    }

    /* ---------- objetivos (cota) ---------- */
    const cacheAnclajes = {};

    function objetivoMensual(tajo, fechaOMes) {
        const cfg = (CFG().objetivosMensuales) || null;
        if (!cfg || !cfg.meses) return null;
        const claveMes = String(fechaOMes || "").slice(0, 7);
        if (!/^\d{4}-\d{2}$/.test(claveMes)) return null;
        const fila = cfg.meses[claveMes];
        if (!fila) return null;
        const buscado = claveTajo(tajo || "");
        const nombre = Object.keys(fila).find(k => claveTajo(k) === buscado);
        if (!nombre) return null;
        const valor = Number(fila[nombre]);
        return Number.isFinite(valor) ? valor : null;
    }

    function tajoConObjetivoMensual(tajo) {
        const cfg = (CFG().objetivosMensuales) || null;
        if (!cfg || !cfg.meses) return false;
        const buscado = claveTajo(tajo || "");
        return Object.keys(cfg.meses).some(m =>
            Object.keys(cfg.meses[m]).some(k => claveTajo(k) === buscado));
    }

    function mesesConObjetivo(tajo) {
        const cfg = (CFG().objetivosMensuales) || null;
        if (!cfg || !cfg.meses) return [];
        const buscado = claveTajo(tajo || "");
        return Object.keys(cfg.meses)
            .filter(m => Object.keys(cfg.meses[m]).some(k => claveTajo(k) === buscado))
            .sort();
    }

    function anclajesObjetivo(tajo) {
        const clave = claveTajo(tajo || "");
        if (cacheAnclajes[clave]) return cacheAnclajes[clave];
        const lista = [];
        mesesConObjetivo(tajo).forEach(mes => {
            const valor = objetivoMensual(tajo, mes);
            if (!Number.isFinite(valor)) return;
            lista.push({ mes: mes, dia: fechaADia(mes + "-01"), valor: valor });
        });
        lista.sort((a, b) => a.dia - b.dia);
        cacheAnclajes[clave] = lista;
        return lista;
    }

    /* Valor de la cota objetivo en una fecha.
       { valor, interpolado }. Fuera del rango: null (no extrapola). */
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
            const a = anclas[i], b = anclas[i + 1];
            if (dia <= a.dia || dia >= b.dia) continue;
            const u = (dia - a.dia) / (b.dia - a.dia);
            return {
                valor: Math.round((a.valor + (b.valor - a.valor) * u) * 100) / 100,
                interpolado: true
            };
        }
        return { valor: null, interpolado: false };
    }

    /* Cota "de panel" para un tajo: la del mes de la fecha si existe, si no
       la última conocida. Devuelve null si el tajo no tiene objetivos. */
    function cotaDelDia(tajo, fecha) {
        const r = objetivoCurvaEn(tajo, fecha);
        return r.valor;
    }

    function fechaMinimaCurva() {
        const f = (CFG().periodoMinimo) || "";
        return /^\d{4}-\d{2}-\d{2}$/.test(String(f)) ? String(f) : "";
    }

    /* ---------- serie diaria ----------
       Construye TODOS los días del rango (con hueco real donde no hay
       medición). `registros` viene de SPApi.getCurvasSecado(tajo). */
    function construirSerie(registros, tajo, desdeIso, hastaIso) {
        const filas = (registros || []).filter(f => f && f.fecha);
        const porFecha = {};
        filas.forEach(f => { porFecha[f.fecha] = f; });

        const ordenadas = Object.keys(porFecha).sort();
        const desde = desdeIso || ordenadas[0];
        const hasta = hastaIso || ordenadas[ordenadas.length - 1];
        if (!desde || !hasta) return [];

        const piso = fechaMinimaCurva();
        const inicio = piso && desde < piso ? piso : desde;

        const salida = [];
        let dia = fechaADia(inicio);
        const fin = fechaADia(hasta);
        const MES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];

        while (dia <= fin) {
            const fecha = diaAFecha(dia);
            const fila = porFecha[fecha];
            const mm = Number(fecha.slice(5, 7));
            const dd = Number(fecha.slice(8, 10));
            const cota = objetivoCurvaEn(tajo, fecha);
            salida.push({
                fecha: fecha,
                etiqueta: dd + " " + (MES[mm - 1] || ""),
                nivel: fila && Number.isFinite(fila.nivel) ? fila.nivel : null,
                cota: cota.valor,
                cotaInterpolada: cota.interpolado,
                comentario: fila ? (fila.comentario || "") : "",
                tieneFila: !!fila
            });
            dia += 1;
        }
        return salida;
    }

    /* ---------- resumen para la cabecera de la curva ----------
       Último nivel, cota vigente, diferencia y fecha de la última medición.
       NO inventa: si no hay medición, devuelve null en los campos. */
    function resumenSerie(serie, tajo) {
        const filas = (serie || []).filter(d => Number.isFinite(d.nivel));
        const ultima = filas.length ? filas[filas.length - 1] : null;
        const cota = ultima ? (Number.isFinite(ultima.cota) ? ultima.cota : cotaDelDia(tajo, ultima.fecha)) : null;
        return {
            ultimoNivel: ultima ? ultima.nivel : null,
            fechaUltima: ultima ? ultima.fecha : "",
            cota: Number.isFinite(cota) ? cota : null,
            diferencia: (ultima && Number.isFinite(cota)) ? (ultima.nivel - cota) : null,
            mediciones: filas.length,
            hayCota: tajoConObjetivoMensual(tajo)
        };
    }

    /* ---------- consulta con caché ----------
       Una sola llamada REST por tajo y sesión. */
    const cache = {};

    function cargar(tajo) {
        const clave = claveTajo(tajo);
        if (cache[clave]) return Promise.resolve(cache[clave]);
        const api = root.SPApi;
        if (!api || typeof api.getCurvasSecado !== "function") {
            return Promise.reject(new Error("El servicio de curvas de secado no está disponible."));
        }
        return api.getCurvasSecado(clave).then(regs => {
            cache[clave] = regs || [];
            return cache[clave];
        });
    }

    function limpiarCache() {
        Object.keys(cache).forEach(k => { delete cache[k]; });
    }

    /* ---------- configuración Chart.js (línea de nivel + cota) ----------
       Eje Y invertido (más profundo = más abajo), sombreado bajo la cota.
       `datasets` reutiliza el aspecto que ya usa el mapa. */
    function configGrafica(serie, opciones) {
        const o = opciones || {};
        const k = o.escala || 1;
        const etiquetas = serie.map(d => d.etiqueta);
        const niveles = serie.map(d => (Number.isFinite(d.nivel) ? d.nivel : null));
        const cotas = serie.map(d => (Number.isFinite(d.cota) ? d.cota : null));
        const hayCota = cotas.some(v => v != null);

        const datasets = [{
            label: "Nivel",
            data: niveles,
            borderColor: "#00649E",
            backgroundColor: "rgba(0,100,158,.08)",
            borderWidth: 2.2 * k,
            pointRadius: ctx => (ctx.raw == null ? 0 : 3.2 * k),
            pointHoverRadius: 5 * k,
            pointBackgroundColor: "#FFFFFF",
            pointBorderColor: "#00649E",
            pointBorderWidth: 1.8 * k,
            spanGaps: false,
            tension: 0.2,
            fill: false
        }];

        if (hayCota) {
            datasets.push({
                label: "Cota objetivo",
                data: cotas,
                borderColor: "#DD0068",
                borderWidth: 1.8 * k,
                borderDash: [6 * k, 4 * k],
                pointRadius: 0,
                pointHoverRadius: 0,
                spanGaps: false,
                fill: false
            });
        }

        return {
            type: "line",
            data: { labels: etiquetas, datasets: datasets },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                animation: false,
                devicePixelRatio: (root.devicePixelRatio || 1),
                interaction: { mode: "index", intersect: false },
                plugins: {
                    legend: {
                        display: true,
                        position: "bottom",
                        labels: {
                            boxWidth: 10 * k, boxHeight: 10 * k,
                            usePointStyle: true,
                            font: { size: 9.5 * k, family: '"Segoe UI", Arial, sans-serif' },
                            color: "#5B6675"
                        }
                    },
                    tooltip: {
                        callbacks: {
                            title: items => {
                                const i = items[0] && items[0].dataIndex;
                                const d = serie[i];
                                return d ? d.fecha : "";
                            },
                            label: ctx => {
                                const i = ctx.dataIndex;
                                const d = serie[i];
                                if (!d) return "";
                                if (ctx.dataset.label === "Nivel") {
                                    if (!Number.isFinite(d.nivel)) return "Nivel: sin medición";
                                    return "Nivel: " + fmtNivel(d.nivel) + " m";
                                }
                                if (ctx.dataset.label === "Cota objetivo") {
                                    if (!Number.isFinite(d.cota)) return null;
                                    return "Cota objetivo: " + fmtNivel(d.cota) + " m"
                                        + (d.cotaInterpolada ? " (interpolada)" : "");
                                }
                                return null;
                            }
                        }
                    }
                },
                scales: {
                    x: {
                        grid: { display: false },
                        ticks: {
                            maxRotation: 0, autoSkip: true,
                            font: { size: 9 * k, family: '"Segoe UI", Arial, sans-serif' },
                            color: "#8794A3"
                        }
                    },
                    y: {
                        reverse: true,
                        grid: { color: "#E3E8EF" },
                        ticks: {
                            font: { size: 9 * k, family: '"Segoe UI", Arial, sans-serif' },
                            color: "#8794A3",
                            callback: v => fmtNivel(v)
                        }
                    }
                }
            }
        };
    }

    function fmtNivel(v) {
        if (!Number.isFinite(v)) return "—";
        return String(Math.round(v * 100) / 100).replace(".", ",");
    }

    /* ---------- resumen legible para la cabecera de la tarjeta ---------- */
    function textoResumen(r) {
        if (!r || !r.mediciones) return "";
        return "Último nivel: " + fmtNivel(r.ultimoNivel) + " m"
            + (r.cota != null ? " · Cota: " + fmtNivel(r.cota) + " m" : "")
            + (r.diferencia != null
                ? " · " + (r.diferencia >= 0 ? "+" : "") + fmtNivel(r.diferencia) + " m"
                : "")
            + " · " + (r.fechaUltima || "");
    }

    root.CurvasSecado = {
        claveTajo: claveTajo,
        fechaADia: fechaADia,
        diaAFecha: diaAFecha,
        sumarDias: sumarDias,
        diasDelMes: diasDelMes,
        objetivoMensual: objetivoMensual,
        tajoConObjetivoMensual: tajoConObjetivoMensual,
        mesesConObjetivo: mesesConObjetivo,
        anclajesObjetivo: anclajesObjetivo,
        objetivoCurvaEn: objetivoCurvaEn,
        cotaDelDia: cotaDelDia,
        fechaMinimaCurva: fechaMinimaCurva,
        construirSerie: construirSerie,
        resumenSerie: resumenSerie,
        cargar: cargar,
        limpiarCache: limpiarCache,
        configGrafica: configGrafica,
        textoResumen: textoResumen,
        fmtNivel: fmtNivel
    };
})(window);
