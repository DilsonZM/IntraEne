/* ============================================================================
   ESTADO DE ACTIVOS — vista general + ficha de trazabilidad (v17.61)
   ----------------------------------------------------------------------------
   Dos niveles:
     A. Vista general de la flota (indicadores = filtros, tabla, exportación)
     B. Ficha individual del componente (4 tarjetas, recorrido, indicadores de
        tiempo e historial consolidado)

   Sólo lee de SharePoint. La escritura ocurre únicamente al registrar un
   evento de CONDICIÓN TÉCNICA (BomEventosCondicion), nunca en ubicación,
   montaje, estaciones, horas ni estado operativo.
   ============================================================================ */
(function (root) {
    "use strict";

    function $(s, c) { return (c || document).querySelector(s); }
    function $$(s, c) { return Array.prototype.slice.call((c || document).querySelectorAll(s)); }
    function txt(v) { return String(v == null ? "" : v).trim(); }
    function esc(s) {
        return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
            return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" })[c];
        });
    }
    function cmp(s) {
        var t = txt(s);
        if (t.normalize) t = t.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        return t.toUpperCase().replace(/\s+/g, " ").trim();
    }

    /* Fecha a hora de Colombia, formato DD/MM/AAAA · hh:mm a. m. */
    function fechaCol(iso) {
        var s = txt(iso);
        if (!s) return "";
        var d = new Date(s);
        if (isNaN(d.getTime())) return s;
        try {
            var f = new Intl.DateTimeFormat("es-CO", {
                timeZone: "America/Bogota", day: "2-digit", month: "2-digit",
                year: "numeric", hour: "2-digit", minute: "2-digit", hour12: true
            }).formatToParts(d).reduce(function (acc, p) { acc[p.type] = p.value; return acc; }, {});
            var hh = String(f.hour || "00").replace(/\D/g, "");
            var suf = (f.dayPeriod || "").toLowerCase().indexOf("p") === 0 ? "p. m." : "a. m.";
            return f.day + "/" + f.month + "/" + f.year + " · " + hh + ":" + f.minute + " " + suf;
        } catch (e) { return s; }
    }
    function valorFechaLocal(d) {
        if (!d) return "";
        var p = function (n) { return String(n).padStart(2, "0"); };
        return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate())
            + "T" + p(d.getHours()) + ":" + p(d.getMinutes());
    }
    function isoLocalAUtc(v) {
        var s = txt(v);
        if (!s) return "";
        /* El input datetime-local se interpreta en hora local del navegador;
           se convierte a ISO UTC para SharePoint. */
        var d = new Date(s);
        return isNaN(d.getTime()) ? "" : d.toISOString();
    }

    var EA = root.SituacionEquipo;
    var EC = root.EventosCondicion;
    var TZ = root.Trazabilidad;
    var api = root.SPApi;

    var ui = {
        datos: null,
        fichas: [],
        filtros: { q: "", tajo: "", ubic: "", cond: "", mont: "", tipo: "", op: "", ind: "" },
        codigo: "",
        recorrido: [],
        filtroHist: "Todos",
        permiso: { disponible: false, puede: false },
        registrando: false,
        cargando: false
    };

    var ICONOS = {
        ubic: "<i class='fas fa-map-marker-alt' aria-hidden='true'></i>",
        cond: "<i class='fas fa-tools' aria-hidden='true'></i>",
        mont: "<i class='fas fa-cogs' aria-hidden='true'></i>",
        op: "<i class='fas fa-bolt' aria-hidden='true'></i>"
    };

    /* ---------- Mensajes -------------------------------------------------- */
    function msg(texto, tipo, id) {
        var el = $(id || "#ea-msg");
        if (!el) return;
        if (!texto) { el.hidden = true; el.textContent = ""; return; }
        el.hidden = false;
        el.className = "ea-msg is-" + (tipo || "info");
        el.textContent = texto;
    }

    /* ---------- Chip de montaje ------------------------------------------- */
    function chipMontaje(estado) {
        var t = cmp(estado);
        var clase = "is-sin";
        if (t === "MONTADA") clase = "is-montada";
        else if (t === "REPUESTO EN ESTACION") clase = "is-repuesto";
        else if (t === "PENDIENTE DE VERIFICACION") clase = "is-pendiente";
        else if (t === "INCONSISTENCIA DETECTADA") clase = "is-conflicto";
        else if (t === "SIN MONTAR") clase = "is-libre";
        return "<span class='ea-chip " + clase + "'>" + esc(estado) + "</span>";
    }
    function chipCondicion(c) {
        var t = cmp(c);
        if (!t) return "<span class='ea-chip is-sin'>Sin información suficiente</span>";
        var clase = "is-sin";
        if (EC.esEnReparacion(c)) clase = "is-rep";
        else if (EC.esDisponible(c)) clase = "is-disp";
        else if (EC.esPreservacion(c)) clase = "is-pres";
        else if (EC.esFuera(c)) clase = "is-conflicto";
        return "<span class='ea-chip " + clase + "'>" + esc(c) + "</span>";
    }
    function chipOperativo(op, aplicable) {
        if (!op) return "<span class='ea-chip is-sin'>Sin información suficiente</span>";
        if (!aplicable) {
            return "<span class='ea-chip is-sin'>" + esc(op.estado) + " · histórico</span>";
        }
        var t = cmp(op.estado);
        var clase = t === "DOWN" ? "is-conflicto" : (t === "EN PROCESO" ? "is-pendiente" : "is-op");
        return "<span class='ea-chip " + clase + "'>" + esc(op.estado) + "</span>";
    }

    /* ---------- Permiso --------------------------------------------------- */
    function resolverPermiso() {
        if (!api || !api.getPermisosBombeo) {
            ui.permiso = { disponible: false, puede: false };
            return Promise.resolve(ui.permiso);
        }
        return api.getPermisosBombeo().then(function (p) {
            ui.permiso = {
                disponible: !!(p && p.disponible !== false),
                puede: !!(p && EC.permisoValido(p)),
                rol: (p && p.rol) || "",
                soloVista: !!(p && p.soloVista),
                escrituraGlobal: !(p && p.escrituraGlobal === false),
                puedeGestionarMontajeYDesmontaje: !!(p && p.puedeGestionarMontajeYDesmontaje),
                puedeGestionarCondicionTecnica: !!(p && p.puedeGestionarCondicionTecnica),
                usuario: (p && p.usuario) || {}
            };
            return ui.permiso;
        }).catch(function () {
            ui.permiso = { disponible: false, puede: false };
            return ui.permiso;
        });
    }

    /* ---------- Carga de la flota ---------------------------------------- */
    function cargar() {
        /* La carga puede dispararse desde dos módulos (la vista de flota y el
           enlace profundo de trazabilidad): quien llegue mientras hay una en
           curso espera la MISMA promesa, no recibe un resolved inmediato con
           los datos aún vacíos. */
        if (ui.promesaCarga) return ui.promesaCarga;
        ui.cargando = true;
        msg("Leyendo el inventario y las fuentes…", "info");
        ui.promesaCarga = TZ.leerFlota().then(function (d) {
            ui.cargando = false;
            ui.promesaCarga = null;
            if (!d.ok) {
                msg("No se pudo leer la flota: " + (d.error || "error de lectura") + ". Reintenta.", "error");
                return;
            }
            ui.datos = d;
            construirFichas();
            pintarFiltros();
            pintarIndicadores();
            pintarTabla();
            msg("", "info");
            if (!d.bitacoraOk) {
                msg("La bitácora de estados no se pudo leer: el estado operativo dirá «Sin información suficiente».", "info");
            }
        }).catch(function (err) {
            ui.cargando = false;
            ui.promesaCarga = null;
            msg("No se pudo leer la flota: " + ((err && err.message) || err), "error");
        });
        return ui.promesaCarga;
    }

    function construirFichas() {
        /* Un renglón por bomba del maestro técnico. */
        var codigos = {};
        (ui.datos.activos || []).forEach(function (a) {
            var norm = EA.normalizarActivo ? EA.normalizarActivo(a) : a;
            var c = txt(norm.codigo);
            if (c) codigos[cmp(c)] = c;
        });
        ui.fichas = Object.keys(codigos).sort().map(function (k) {
            return TZ.ficha(codigos[k], ui.datos);
        });
    }

    /* ---------- Indicadores (filtros interactivos) ----------------------- */
    function pintarIndicadores() {
        var cont = $("#ea-ind");
        if (!cont) return;
        var t = TZ.totalesfiltros(ui.fichas);
        var defs = [
            { id: "", n: t.total, t: "Total de bombas", s: "Inventario maestro" },
            { id: "montada", n: t.montadas, t: "Montadas", s: "Con posición" },
            { id: "sin_montar", n: t.sinMontar, t: "Sin montar", s: "Sin posición activa" },
            { id: "repuesto", n: t.repuesto, t: "Repuesto en estación", s: "Sin ocupar la posición" },
            { id: "reparacion", n: t.enReparacion, t: "En reparación / reconstrucción", s: "Por condición técnica" },
            { id: "disponible", n: t.disponibles, t: "Disponibles para montaje", s: "Reparada, liberada o disponible" },
            { id: "preservacion", n: t.enPreservacion, t: "En preservación", s: "Patio o preservación" },
            { id: "pendiente", n: t.pendientes, t: "Pendientes de verificación", s: "Operación sin cerrar" }
        ];
        cont.innerHTML = defs.map(function (d) {
            return "<button type='button' data-ind='" + esc(d.id) + "'"
                + " aria-pressed='" + (ui.filtros.ind === d.id ? "true" : "false") + "'>"
                + "<span class='ea-ind-n'>" + d.n + "</span>"
                + "<span class='ea-ind-t'>" + esc(d.t) + "</span>"
                + "<span class='ea-ind-s'>" + esc(d.s) + "</span>"
                + "</button>";
        }).join("");
    }

    /* ---------- Catálogos de filtro -------------------------------------- */
    function valoresUnicos(lista) {
        var vistos = {}, out = [];
        lista.forEach(function (v) {
            var s = txt(v);
            if (!s || vistos[cmp(s)]) return;
            vistos[cmp(s)] = true;
            out.push(s);
        });
        return out.sort();
    }
    function llenarSelect(sel, valores, etiqueta) {
        if (!sel) return;
        sel.innerHTML = "<option value=''>" + esc(etiqueta) + "</option>"
            + valores.map(function (v) {
                return "<option value='" + esc(v) + "'>" + esc(v) + "</option>";
            }).join("");
    }
    function pintarFiltros() {
        var tajos = [], ubics = [], conds = [], monts = [], tipos = [], ops = [];
        ui.fichas.forEach(function (f) {
            var p = f.situacion && f.situacion.posicion;
            if (p && txt(p.tajo)) tajos.push(txt(p.tajo));
            if (f.montaje && f.montaje.posicion && txt(f.montaje.posicion.Tajo)) {
                tajos.push(txt(f.montaje.posicion.Tajo));
            }
            if (f.situacion && txt(f.situacion.ubicacionTexto)) ubics.push(f.situacion.ubicacionTexto);
            if (txt(f.condicionTexto)) conds.push(f.condicionTexto);
            if (f.montaje) monts.push(f.montaje.estado);
            var act = f.activo || {};
            var tipo = txt(act.tipoMotor);
            if (tipo) tipos.push(tipo);
            if (f.operativo) ops.push(f.operativo.estado);
        });
        /* La lista de condiciones incluye siempre el catálogo completo, más
           los valores heredados que existan en los datos. */
        var catalogo = EC.CONDICIONES.slice().concat(conds);
        llenarSelect($("#ea-f-tajo"), valoresUnicos(tajos), "Todos los tajos");
        llenarSelect($("#ea-f-ubic"), valoresUnicos(ubics), "Todas las ubicaciones");
        llenarSelect($("#ea-f-cond"), valoresUnicos(catalogo), "Todas las condiciones");
        llenarSelect($("#ea-f-mont"), valoresUnicos(monts), "Todas las situaciones");
        llenarSelect($("#ea-f-tipo"), valoresUnicos(tipos), "Todos los tipos");
        var opsBase = valoresUnicos(ops);
        ["Operativo", "Standby", "Down", "En proceso"].forEach(function (x) {
            if (opsBase.indexOf(x) === -1) opsBase.push(x);
        });
        llenarSelect($("#ea-f-op"), opsBase, "Todos los estados");
        ["tajo", "ubic", "cond", "mont", "tipo", "op"].forEach(function (k) {
            var el = $("#ea-f-" + k);
            if (el && ui.filtros[k]) el.value = ui.filtros[k];
        });
    }

    /* ---------- Filtrado -------------------------------------------------- */
    function coincide(f) {
        var q = cmp(ui.filtros.q);
        if (q) {
            var t = cmp([f.codigo, (f.activo && (f.activo.modelo || f.activo.ModeloBomba)) || "",
                f.montaje && f.montaje.posicion ? (f.montaje.posicion.Nombre || f.montaje.posicion.nombre) : "",
                f.situacion && f.situacion.ubicacionTexto].join(" "));
            if (t.indexOf(q) === -1) return false;
        }
        if (ui.filtros.tajo) {
            var p = f.montaje && f.montaje.posicion;
            var tajo = p ? (p.Tajo || p.tajo) : "";
            if (cmp(tajo) !== cmp(ui.filtros.tajo)) return false;
        }
        if (ui.filtros.ubic) {
            var u = f.situacion ? txt(f.situacion.ubicacionTexto) : "";
            if (cmp(u) !== cmp(ui.filtros.ubic)) return false;
        }
        if (ui.filtros.cond) {
            if (cmp(f.condicionTexto) !== cmp(ui.filtros.cond)) return false;
        }
        if (ui.filtros.mont) {
            if (cmp(f.montaje && f.montaje.estado) !== cmp(ui.filtros.mont)) return false;
        }
        if (ui.filtros.tipo) {
            var act = f.activo || {};
            if (cmp(txt(act.tipoMotor)) !== cmp(ui.filtros.tipo)) return false;
        }
        if (ui.filtros.op) {
            if (!f.operativo || cmp(f.operativo.estado) !== cmp(ui.filtros.op)) return false;
        }
        /* Indicador como filtro (no se suman dimensiones distintas: cada
           indicador filtra por SU dimensión). */
        var ind = ui.filtros.ind;
        if (ind) {
            var m = cmp(f.montaje && f.montaje.estado);
            if (ind === "montada" && m !== "MONTADA") return false;
            if (ind === "repuesto" && m !== "REPUESTO EN ESTACION") return false;
            if (ind === "pendiente" && m !== "PENDIENTE DE VERIFICACION") return false;
            if (ind === "sin_montar" && (m === "MONTADA" || m === "REPUESTO EN ESTACION")) return false;
            if (ind === "reparacion" && !EC.esEnReparacion(f.condicionTexto)) return false;
            if (ind === "disponible" && !EC.esDisponible(f.condicionTexto)) return false;
            if (ind === "preservacion" && !EC.esPreservacion(f.condicionTexto)) return false;
        }
        return true;
    }
    function filtradas() { return ui.fichas.filter(coincide); }

    /* ---------- Tabla ---------------------------------------------------- */
    function diasEnUbicacion(f) {
        var asig = f.situacion && f.situacion.asignacion;
        if (!asig || !txt(asig.fechaEfectiva)) return null;
        var d = new Date(txt(asig.fechaEfectiva));
        if (isNaN(d.getTime())) return null;
        var ms = Date.now() - d.getTime();
        return ms < 0 ? 0 : Math.floor(ms / 86400000);
    }
    function ultimaActualizacion(f) {
        var fechas = [];
        if (f.situacion && f.situacion.asignacion) {
            fechas.push(txt(f.situacion.asignacion.fechaEfectiva));
        }
        if (f.condicionVigente) fechas.push(txt(f.condicionVigente.fechaEfectiva));
        if (f.operativo) fechas.push(txt(f.operativo.fechaHora));
        fechas = fechas.filter(function (x) { return !!x && !isNaN(new Date(x).getTime()); });
        if (!fechas.length) return "";
        fechas.sort(function (a, b) { return new Date(a) - new Date(b); });
        return fechas[fechas.length - 1];
    }

    function pintarTabla() {
        var tbody = $("#ea-tbody");
        if (!tbody) return;
        var lista = filtradas();
        tbody.innerHTML = lista.map(function (f) {
            var m = f.montaje || {};
            var pos = m.posicion;
            var estacion = pos ? (txt(pos.Nombre || pos.nombre) || txt(pos.ClavePosicion || pos.clavePosicion)) : "";
            var act = f.activo || {};
            var dias = diasEnUbicacion(f);
            var ult = ultimaActualizacion(f);
            return "<tr>"
                + "<td class='cod'>" + esc(f.codigo) + "</td>"
                + "<td>" + esc(txt(act.modelo || act.ModeloBomba)) + "</td>"
                + "<td>" + esc(txt(act.tipoMotor) || "—") + "</td>"
                + "<td class='wrap'>" + esc(txt(f.situacion && f.situacion.ubicacionTexto) || "Sin ubicación registrada") + "</td>"
                + "<td>" + chipCondicion(f.condicionTexto) + "</td>"
                + "<td>" + chipMontaje(m.estado || "Sin montar") + "</td>"
                + "<td class='wrap'>" + esc(estacion || "—") + "</td>"
                + "<td>" + chipOperativo(f.operativo, f.operativoAplicable) + "</td>"
                + "<td>" + (dias == null ? "—" : (dias + " día" + (dias === 1 ? "" : "s"))) + "</td>"
                + "<td class='ea-tz'>" + esc(fechaCol(ult) || "—") + "</td>"
                + "<td><button type='button' class='ea-btn' data-traz='" + esc(f.codigo) + "'>"
                + "Ver trazabilidad</button></td>"
                + "</tr>";
        }).join("");
        var vacio = $("#ea-vacio");
        if (vacio) {
            vacio.hidden = lista.length > 0;
            vacio.textContent = lista.length ? "" : "Sin resultados con los filtros aplicados.";
        }
        var tot = $("#ea-resumen-tot");
        if (tot) tot.textContent = "Mostrando " + lista.length + " de " + ui.fichas.length + " bombas.";
    }

    /* ---------- Exportar a Excel (libro .xlsx real, respeta filtros) ------- */
    function filaExport(f) {
        var m = f.montaje || {};
        var pos = m.posicion;
        var estacion = pos ? (txt(pos.Nombre || pos.nombre) || txt(pos.ClavePosicion || pos.clavePosicion)) : "";
        var act = f.activo || {};
        var dias = diasEnUbicacion(f);
        return [f.codigo, txt(act.modelo || act.ModeloBomba), txt(act.tipoMotor),
            txt(act.motor), txt(f.situacion && f.situacion.ubicacionTexto),
            txt(f.condicionTexto), txt(m.estado) || "Sin montar", estacion,
            txt(pos && (pos.Tajo || pos.tajo)), txt(pos && (pos.LineaId || pos.lineaId)),
            txt(pos && (pos.Nivel || pos.nivel)),
            f.operativo ? f.operativo.estado : "",
            dias == null ? "" : dias, fechaCol(ultimaActualizacion(f))];
    }
    function exportar() {
        var lista = filtradas();
        var cab = ["Código", "Modelo", "Tipo de bomba", "Motor", "Ubicación actual",
            "Condición técnica", "Montaje", "Estación", "Tajo", "Línea", "Nivel",
            "Estado operativo", "Días en ubicación", "Última actualización"];
        var filas = [cab].concat(lista.map(filaExport));
        var nombre = "Estado-Activos-" + new Date().toISOString().slice(0, 10) + ".xlsx";
        if (root.XlsxEscritor && root.XlsxEscritor.descargar) {
            var hojas = [{ nombre: "Estado de activos", filas: filas }];
            try {
                root.XlsxEscritor.descargar(nombre, hojas);
                msg("Se exportaron " + lista.length + " bombas a Excel (respeta los filtros aplicados).", "ok");
                return;
            } catch (e) {
                msg("No se pudo generar el Excel: " + ((e && e.message) || e)
                    + ". Se exportó CSV como respaldo.", "info");
            }
        }
        /* Respaldo: CSV con BOM si el escritor XLSX no está cargado. */
        var csv = "\ufeff" + filas.map(function (fila) {
            return fila.map(function (c) {
                return "\"" + String(c == null ? "" : c).replace(/"/g, "\"\"") + "\"";
            }).join(",");
        }).join("\r\n");
        var blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
        var url = URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url;
        a.download = nombre.replace(/\.xlsx$/, ".csv");
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(function () { URL.revokeObjectURL(url); }, 1500);
        msg("Se exportó CSV (el escritor XLSX no está disponible).", "info");
    }

    /* ---------- Ficha individual ----------------------------------------- */
    function abrirFicha(codigo) {
        ui.codigo = codigo;
        var f = ui.fichas.filter(function (x) { return cmp(x.codigo) === cmp(codigo); })[0];
        if (!f) { msg("No se encontró la bomba " + codigo + ".", "error"); return; }
        /* El recorrido se calcula una vez y lo comparten el timeline, los
           indicadores de tiempo y el historial. */
        ui.recorridoActual = TZ.recorrido(f.codigo, ui.datos);
        var otUlt = "";
        ui.recorridoActual.slice().reverse().some(function (e) {
            if (txt(e.ot)) { otUlt = txt(e.ot); return true; }
            return false;
        });
        ui.ultimaOt = otUlt;
        var vista = $("#ea-vista");
        if (vista) vista.hidden = true;
        var flota = $("#fleet-app-v1");
        if (flota) flota.hidden = true;
        if (document.body) document.body.classList.add("ea-ficha-abierta");
        $("#ea-ficha").hidden = false;

        var act = f.activo || {};
        $("#ea-f-cod").textContent = f.codigo;
        $("#ea-f-tipo").textContent = [txt(act.modelo || act.ModeloBomba),
            txt(act.tipoMotor), txt(act.motor) ? ("Motor " + txt(act.motor)) : ""]
            .filter(Boolean).join(" · ");

        var ult = ultimaActualizacion(f);
        $("#ea-f-actualizado").textContent = ult
            ? ("Última actualización de las fuentes: " + fechaCol(ult))
            : "Última actualización: sin información suficiente.";

        /* Tarjeta 1: ubicación */
        var m = f.montaje || {};
        $("#ea-f4-ubic").textContent = txt(f.situacion && f.situacion.ubicacionTexto)
            || "Sin ubicación registrada";
        $("#ea-f4-ubic-s").textContent = m.estado === "Montada" && m.posicion
            ? ("Posición " + (txt(m.posicion.clavePosicion) || "—"))
            : "Sin montaje vigente";

        /* Tarjeta 2: condición técnica */
        $("#ea-f4-cond").textContent = txt(f.condicionTexto) || "Sin información suficiente";
        $("#ea-f4-cond-s").textContent = f.condicionVigente
            ? ("Desde " + fechaCol(f.condicionVigente.fechaEfectiva))
            : (f.condicionOrigen ? ("Fuente: " + f.condicionOrigen) : "Sin eventos de condición registrados");

        /* Tarjeta 3: montaje */
        $("#ea-f4-mont").textContent = m.estado || "Sin montar";
        $("#ea-f4-mont-s").textContent = m.posicion
            ? [txt(m.posicion.Tajo || m.posicion.tajo),
                txt(m.posicion.LineaId || m.posicion.lineaId),
                txt(m.posicion.Nivel || m.posicion.nivel)].filter(Boolean).join(" · ")
            : (m.detalle || "Sin estación asignada");

        /* Tarjeta 4: estado operativo */
        $("#ea-f4-op").textContent = f.operativo ? f.operativo.estado : "Sin información suficiente";
        $("#ea-f4-op-s").textContent = f.operativo
            ? (fechaCol(f.operativo.fechaHora) || "") + (f.operativoAplicable ? "" : " · sin montaje vigente")
            : "No hay reporte operativo en BomBitacoraEstados";

        /* Botón de registrar condición: permiso PROPIO de condición técnica
           (v17.63). No basta con el permiso de montaje. */
        var btn = $("#ea-f-cond-btn");
        if (btn) btn.hidden = !ui.permiso.puede;

        pintarRecorrido(f);
        pintarTiempos(f);
        pintarHistorial(f);
    }

    /* ---------- Recorrido (timeline) ------------------------------------- */
    function pintarRecorrido(f) {
        var rec = ui.recorridoActual || TZ.recorrido(f.codigo, ui.datos);
        ui.recorrido = rec;
        var cont = $("#ea-rec");
        var foco = $("#ea-foco");

        if (!rec.length) {
            cont.innerHTML = "";
            foco.innerHTML = "<b>Sin información suficiente</b><br>No hay eventos registrados para este componente."
                + " No se infiere recorrido a partir de otros datos.";
            return;
        }

        /* Hitos: los eventos de condición y de montaje/ubicación forman el
           recorrido. Los reportes operativos no son hitos del recorrido
           físico pero sí del historial. */
        var hitos = rec.filter(function (e) { return e.filtro !== "Estados operativos"; });
        if (!hitos.length) hitos = rec;

        cont.innerHTML = "<div class='ea-rec'>" + hitos.map(function (e, i) {
            var cls = "ea-nodo"
                + (e.pendiente ? " ea-nodo-pend" : "")
                + (e.correccion ? " ea-nodo-corrig" : "")
                + (i === hitos.length - 1 ? " is-ultimo" : "");
            return "<div class='" + cls + "'><button type='button' data-nodo='" + i + "'"
                + " data-num='" + (i + 1) + "' aria-pressed='false'>"
                + esc(e.titulo) + "<time>" + esc(fechaCol(e.fechaEfectiva) || "—") + "</time>"
                + "</button></div>";
        }).join("") + "</div>";

        function pintarFoco(i) {
            var e = hitos[i];
            if (!e) return;
            $$("#ea-rec [data-nodo]").forEach(function (b, n) {
                b.setAttribute("aria-pressed", n === i ? "true" : "false");
            });
            /* Tiempo transcurrido desde el hito anterior (en días completos).
               Si no hay anterior o falta alguna fecha, se dice. */
            var transcurrido = "—";
            if (i > 0) {
                var prev = hitos[i - 1];
                var fa = new Date(txt(prev.fechaEfectiva) || txt(prev.fechaRegistro));
                var fb = new Date(txt(e.fechaEfectiva) || txt(e.fechaRegistro));
                if (!isNaN(fa.getTime()) && !isNaN(fb.getTime()) && fb >= fa) {
                    var d = Math.floor((fb - fa) / 86400000);
                    transcurrido = "desde el hito anterior: " + d + " día" + (d === 1 ? "" : "s");
                }
            }
            var filas = [
                ["Fecha y hora", fechaCol(e.fechaEfectiva) || "—"],
                ["Responsable", e.responsable || "No registrado"],
                ["Tipo de evento", e.tipoEvento || e.titulo],
                ["Ubicación", (e.ubicacionAntes ? (e.ubicacionAntes + " → ") : "")
                    + (e.ubicacionDespues || (e.ubicacionAntes ? "" : "—"))],
                ["Condición", (e.condicionAntes ? (e.condicionAntes + " → ") : "")
                    + (e.condicionDespues || (e.condicionAntes ? "" : "—"))],
                ["Orden de trabajo", e.ot || "—"],
                ["Observaciones", e.observaciones || "—"],
                ["Resultado", e.resultado || "—"],
                ["Tiempo transcurrido", transcurrido],
                ["Identificador", "Id " + e.idRegistro + (e.claveIdem ? " · " + e.claveIdem : "")],
                ["Fuente", e.fuente]
            ];
            foco.innerHTML = "<b>" + esc(e.titulo) + " · " + esc(fechaCol(e.fechaEfectiva) || "—")
                + "</b><dl>" + filas.map(function (p) {
                    return "<dt>" + esc(p[0]) + "</dt><dd>" + esc(p[1]) + "</dd>";
                }).join("") + "</dl>";
        }

        cont.onclick = function (ev) {
            var b = ev.target.closest("[data-nodo]");
            if (!b) return;
            pintarFoco(Number(b.getAttribute("data-nodo")));
        };
        pintarFoco(hitos.length - 1);
    }

    /* ---------- Indicadores de tiempo ------------------------------------ */
    function pintarTiempos(f) {
        var cont = $("#ea-ind-tiempos");
        if (!cont) return;
        var i = f.indicadores || {};
        /* Los indicadores de desmontaje/montaje se calculan sobre el recorrido
           ya consolidado: no se relee SharePoint ni se duplica la unificación. */
        var mov = (EC.indicadoresMovimiento ? EC.indicadoresMovimiento(ui.recorridoActual || []) : {});
        var diasUbic = diasEnUbicacion(f);
        var d = function (n) {
            return (n == null) ? "Sin información suficiente" : (n + " día" + (n === 1 ? "" : "s"));
        };
        var defs = [
            ["Días en ubicación actual", d(diasUbic)],
            ["Días en condición actual", d(i.diasCondicionActual)],
            ["Tiempo desde desmontaje", d(mov.diasDesdeDesmontaje)],
            ["Espera antes de reparación", d(i.diasFallaHastaReparacion)],
            ["Duración de reparación", d(i.duracionReparacion)],
            ["Reparación en curso", d(i.diasReparacionEnCurso)],
            ["Entre reparación y liberación", d(i.diasReparacionALiberacion)],
            ["Tiempo en preservación", d(i.diasEnPreservacion)],
            ["Entre desmontaje y nuevo montaje", d(mov.diasDesmontajeAMontaje)],
            ["Ciclos de reparación", (i.ciclosReparacion == null ? "Sin información suficiente" : String(i.ciclosReparacion))],
            ["Última reparación", i.ultimaReparacion ? fechaCol(i.ultimaReparacion) : "Sin información suficiente"],
            ["Última orden de trabajo", txt(ui.ultimaOt) || "Sin información suficiente"]
        ];
        cont.innerHTML = defs.map(function (p) {
            return "<div class='ea-f4'><div class='ea-f4-k'>" + esc(p[0]) + "</div>"
                + "<div class='ea-f4-v' style='font-size:13.5px'>" + esc(p[1]) + "</div></div>";
        }).join("");
    }

    /* ---------- Historial consolidado ------------------------------------ */
    var FILTROS_HIST = ["Todos", "Movimientos físicos", "Montajes", "Desmontajes",
        "Reemplazos", "Condición técnica", "Estados operativos", "Correcciones administrativas"];

    function pintarHistorial(f) {
        var cont = $("#ea-hist-filtros");
        var lista = $("#ea-hist");
        if (!cont || !lista) return;
        cont.innerHTML = FILTROS_HIST.map(function (k) {
            return "<button type='button' data-fh='" + esc(k) + "' aria-pressed='"
                + (ui.filtroHist === k ? "true" : "false") + "'>" + esc(k) + "</button>";
        }).join("");
        cont.onclick = function (ev) {
            var b = ev.target.closest("[data-fh]");
            if (!b) return;
            ui.filtroHist = b.getAttribute("data-fh");
            pintarHistorial(f);
        };
        pintarListaHistorial(f);
    }
    function pintarListaHistorial(f) {
        var lista = $("#ea-hist");
        var rec = ui.recorridoActual || TZ.recorrido(f.codigo, ui.datos);
        var vis = rec.slice().reverse().filter(function (e) {
            return ui.filtroHist === "Todos" || e.filtro === ui.filtroHist;
        });
        lista.innerHTML = vis.map(function (e) {
            var pill = e.filtro === "Condición técnica" ? "is-cond"
                : (e.filtro === "Estados operativos" ? "is-op"
                    : (e.filtro === "Correcciones administrativas" ? "is-corrig" : "is-ub"));
            var cls = "ea-ev" + (e.pendiente ? " is-pendiente" : "") + (e.cancelado ? " is-cancelado" : "");
            return "<article class='" + cls + "'>"
                + "<div><time>" + esc(fechaCol(e.fechaEfectiva) || "—") + "</time>"
                + "<small>Registrado: " + esc(fechaCol(e.fechaRegistro) || "—") + "</small></div>"
                + "<div><h3>" + esc(e.titulo) + "</h3>"
                + (e.ubicacionDespues ? "<p>Ubicación: " + esc(e.ubicacionAntes || "—") + " → "
                    + esc(e.ubicacionDespues) + "</p>" : "")
                + (e.condicionDespues ? "<p>Condición: " + esc(e.condicionAntes || "—") + " → "
                    + esc(e.condicionDespues) + "</p>" : "")
                + (e.observaciones ? "<p>" + esc(e.observaciones) + "</p>" : "")
                + (e.detalle ? "<p>" + esc(e.detalle) + "</p>" : "")
                + "<details><summary>Ver soporte</summary>"
                + "<p>Fuente: " + esc(e.fuente) + " · Id " + esc(e.idRegistro)
                + (e.claveIdem ? " · " + esc(e.claveIdem) : "") + "</p>"
                + (e.ot ? "<p>OT: " + esc(e.ot) + "</p>" : "")
                + "<p>Responsable: " + esc(e.responsable || "No registrado") + "</p>"
                + "</details></div>"
                + "<div><span class='ea-ev-pill " + pill + "'>" + esc(e.filtro) + "</span>"
                + "<p>Resultado: " + esc(e.resultado || "—") + "</p>"
                + "<p>Responsable: " + esc(e.responsable || "No registrado") + "</p></div>"
                + "</article>";
        }).join("");
        var vacio = $("#ea-hist-vacio");
        if (vacio) vacio.hidden = vis.length > 0;
    }

    /* ---------- Diálogo de condición técnica ----------------------------- */
    function abrirDialogo() {
        var f = ui.fichas.filter(function (x) { return cmp(x.codigo) === cmp(ui.codigo); })[0];
        if (!f) return;
        $("#ea-d-equipo").value = f.codigo;
        $("#ea-d-ant").value = txt(f.condicionTexto) || "(sin condición registrada)";
        $("#ea-dlg-ubic").textContent = "Ubicación actual: "
            + (txt(f.situacion && f.situacion.ubicacionTexto) || "sin ubicación registrada")
            + ". Esta acción NO cambia ubicación, montaje, ocupación ni estado operativo.";
        $("#ea-d-evento").innerHTML = "<option value=''>Selecciona el evento…</option>"
            + EC.EVENTOS.map(function (e) { return "<option value='" + esc(e) + "'>" + esc(e) + "</option>"; }).join("");
        $("#ea-d-cond").innerHTML = "<option value=''>Selecciona la condición…</option>"
            + EC.CONDICIONES.map(function (c) { return "<option value='" + esc(c) + "'>" + esc(c) + "</option>"; }).join("");
        $("#ea-d-fecha").value = valorFechaLocal(new Date());
        $("#ea-d-ot").value = "";
        $("#ea-d-obs").value = "";
        msg("", "info", "#ea-dlg-msg");
        var dlg = $("#ea-dlg");
        if (dlg && dlg.showModal) { try { dlg.showModal(); } catch (e) { dlg.setAttribute("open", ""); } }
    }
    function cerrarDialogo() {
        var dlg = $("#ea-dlg");
        if (!dlg) return;
        if (dlg.close) { try { dlg.close(); } catch (e) { dlg.removeAttribute("open"); } }
        else dlg.removeAttribute("open");
    }
    function sugerirCondicion() {
        var ev = $("#ea-d-evento").value;
        var sug = EC.SUGIERE[ev];
        if (sug) $("#ea-d-cond").value = sug;
    }
    function registrarCondicion() {
        if (ui.registrando) return;
        var cmd = {
            equipo: $("#ea-d-equipo").value,
            tipoEvento: $("#ea-d-evento").value,
            condicionNueva: $("#ea-d-cond").value,
            fechaEfectiva: isoLocalAUtc($("#ea-d-fecha").value),
            referenciaOt: txt($("#ea-d-ot").value),
            observaciones: txt($("#ea-d-obs").value),
            usuario: (ui.permiso.usuario && ui.permiso.usuario.Title) || "",
            usuarioId: (ui.permiso.usuario && ui.permiso.usuario.Id) || 0,
            fuente: "Estado-Activos"
        };
        if (!cmd.tipoEvento) { msg("Selecciona el tipo de evento.", "error", "#ea-dlg-msg"); return; }
        if (!cmd.condicionNueva) { msg("Selecciona la condición resultante.", "error", "#ea-dlg-msg"); return; }
        if (!cmd.fechaEfectiva) { msg("La fecha y hora no es válida.", "error", "#ea-dlg-msg"); return; }

        ui.registrando = true;
        var btn = $("#ea-d-guardar");
        if (btn) { btn.disabled = true; btn.setAttribute("aria-busy", "true"); }
        msg("Verificando con SharePoint…", "info", "#ea-dlg-msg");

        EC.registrar(cmd, ui.permiso).then(function (r) {
            ui.registrando = false;
            if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
            if (!r || !r.ok) {
                msg((r && r.error) || "No se pudo registrar el evento.", "error", "#ea-dlg-msg");
                return;
            }
            if (r.repetido) {
                msg("Ese evento ya estaba registrado; no se duplicó.", "info", "#ea-dlg-msg");
                return;
            }
            cerrarDialogo();
            return cargar().then(function () {
                abrirFicha(ui.codigo);
                msg("Evento de condición registrado y verificado por relectura.", "ok");
            });
        }).catch(function (err) {
            ui.registrando = false;
            if (btn) { btn.disabled = false; btn.removeAttribute("aria-busy"); }
            msg("Error al registrar: " + ((err && err.message) || err), "error", "#ea-dlg-msg");
        });
    }

    /* ---------- Eventos de la UI ----------------------------------------- */
    function init() {
        if (!api || !EA || !EC || !TZ) {
            msg("No se cargó la capa de datos. Recarga la página.", "error");
            return;
        }
        resolverPermiso().then(function () { return cargar(); }).then(function () {
            /* Enlace contextual desde la ficha de Reportar movimiento:
               ?equipo=<código> abre directamente su trazabilidad. */
            var m = /[?&]equipo=([^&#]+)/i.exec(String((root.location && root.location.search) || ""));
            if (m) {
                var cod = "";
                try { cod = decodeURIComponent(m[1].replace(/\+/g, " ")); } catch (e) { cod = m[1]; }
                if (cod) abrirFicha(cod);
            }
        });

        var btnRef = $("#ea-refrescar");
        if (btnRef) btnRef.addEventListener("click", function () { cargar(); });
        var btnExp = $("#ea-exportar");
        if (btnExp) btnExp.addEventListener("click", exportar);

        var q = $("#ea-q");
        if (q) q.addEventListener("input", function () { ui.filtros.q = q.value; pintarTabla(); });
        [["#ea-f-tajo", "tajo"], ["#ea-f-ubic", "ubic"], ["#ea-f-cond", "cond"],
            ["#ea-f-mont", "mont"], ["#ea-f-tipo", "tipo"], ["#ea-f-op", "op"]].forEach(function (p) {
            var el = $(p[0]);
            if (el) el.addEventListener("change", function () {
                ui.filtros[p[1]] = el.value; pintarTabla();
            });
        });

        var ind = $("#ea-ind");
        if (ind) ind.addEventListener("click", function (ev) {
            var b = ev.target.closest("[data-ind]");
            if (!b) return;
            var id = b.getAttribute("data-ind");
            ui.filtros.ind = (ui.filtros.ind === id) ? "" : id;
            pintarIndicadores();
            pintarTabla();
        });

        var tbody = $("#ea-tbody");
        if (tbody) tbody.addEventListener("click", function (ev) {
            var b = ev.target.closest("[data-traz]");
            if (!b) return;
            abrirFicha(b.getAttribute("data-traz"));
        });

        var volver = $("#ea-volver-lista");
        if (volver) volver.addEventListener("click", function () {
            $("#ea-ficha").hidden = true;
            if (document.body) document.body.classList.remove("ea-ficha-abierta");
            var vista = $("#ea-vista");
            var flota = $("#fleet-app-v1");
            if (flota) flota.hidden = false;
            else if (vista) vista.hidden = false;
            pintarIndicadores();
            pintarTabla();
        });

        var btnCond = $("#ea-f-cond-btn");
        if (btnCond) btnCond.addEventListener("click", abrirDialogo);
        var evSel = $("#ea-d-evento");
        if (evSel) evSel.addEventListener("change", sugerirCondicion);
        var dGuardar = $("#ea-d-guardar");
        if (dGuardar) dGuardar.addEventListener("click", registrarCondicion);
        var dCancelar = $("#ea-d-cancelar");
        if (dCancelar) dCancelar.addEventListener("click", cerrarDialogo);
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", init);
    } else { init(); }

    root.EstadoActivos = {
        _ui: function () { return ui; },
        abrirFicha: abrirFicha,
        cargar: cargar,
        exportar: exportar,
        _fechaCol: fechaCol
    };
})(typeof window !== "undefined" ? window : globalThis);
