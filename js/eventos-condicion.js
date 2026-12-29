/* ============================================================================
   EVENTOS DE CONDICIÓN TÉCNICA — BomEventosCondicion (v17.61)
   ----------------------------------------------------------------------------
   Registra la CONDICIÓN técnica de un componente SIN tocar:
     · BomEstaciones            (montaje / ocupación de posiciones)
     · BomAsignacionesBombas    (ubicación física)
     · BomMovimientosBombas     (histórico de ubicación)
     · BomBitacoraEstados       (estado operativo)
     · horas operativas

   REGLAS
     · Append-only: no se borra. Una corrección crea un evento nuevo con
       EventoCorregidoId y deja el original marcado con MotivoAnulacion.
     · La condición vigente es el evento CONFIRMADO más reciente por
       FechaEfectiva (desempate FechaRegistro).
     · El catálogo de condiciones es único y centralizado.
     · Un evento de condición NO es un traslado ni una reparación por sí solo:
       el tipo de evento y la condición resultante se guardan por separado.
   ============================================================================ */
(function (root) {
    "use strict";

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function cmp(s) {
        var t = txt(s);
        if (t.normalize) t = t.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        return t.toUpperCase().replace(/\s+/g, " ").trim();
    }
    function api() { return root.SPApi || {}; }
    function lista() {
        var L = ((root.CONFIG || {}).sharePoint || {}).lists || {};
        return L.eventosCondicion || "BomEventosCondicion";
    }
    function huella(t) {
        var s = txt(t), h = 5381;
        for (var i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
        return Math.abs(h).toString(36).toUpperCase();
    }
    function diaBogota(iso) {
        var s = txt(iso);
        if (!s) return "";
        var d = new Date(s);
        if (isNaN(d.getTime())) return "";
        try {
            return new Intl.DateTimeFormat("en-CA", { timeZone: "America/Bogota",
                year: "numeric", month: "2-digit", day: "2-digit" }).format(d);
        } catch (e) { return s.slice(0, 10); }
    }

    /* ---------- Catálogo único de condiciones técnicas -------------------- */
    var CONDICIONES = [
        "Pendiente de diagnóstico",
        "Con falla",
        "En diagnóstico",
        "Pendiente de reparación",
        "En reparación",
        "En reconstrucción",
        "Reparada",
        "Pendiente de pruebas",
        "En pruebas",
        "Liberada por calidad",
        "Disponible para montaje",
        "En preservación",
        "Fuera de servicio",
        "Baja definitiva"
    ];

    /* Tipo de evento ≠ condición resultante. Entregar a RECO es un evento;
       no dice por sí solo que la reparación haya empezado. */
    var EVENTOS = [
        "Recepción en taller",
        "Entrega a RECO",
        "Inicio de diagnóstico",
        "Inicio de reparación",
        "Reparación terminada",
        "Inicio de pruebas",
        "Pruebas aprobadas",
        "Liberación de calidad",
        "Entrega a preservación",
        "Falla detectada",
        "Cambio de condición",
        "Corrección administrativa"
    ];

    /* Condición sugerida por cada evento (el usuario puede cambiarla). */
    var SUGIERE = {
        "Recepción en taller": "Pendiente de diagnóstico",
        "Entrega a RECO": "Pendiente de reparación",
        "Inicio de diagnóstico": "En diagnóstico",
        "Inicio de reparación": "En reparación",
        "Reparación terminada": "Reparada",
        "Inicio de pruebas": "En pruebas",
        "Pruebas aprobadas": "Pendiente de pruebas",
        "Liberación de calidad": "Liberada por calidad",
        "Entrega a preservación": "En preservación",
        "Falla detectada": "Con falla",
        "Cambio de condición": ""
    };

    /* Tipos de componente admitidos (v17.63). Hoy se registran BOMBAS; el
       campo queda preparado para motores, skid, barcazas y boosters. */
    var COMPONENTES = ["Bomba", "Motor", "Skid", "Barcaza", "Booster", "Otro"];

    var EN_REPARACION = ["EN REPARACION", "EN RECONSTRUCCION", "PENDIENTE DE REPARACION"];
    var DISPONIBLES = ["DISPONIBLE PARA MONTAJE", "LIBERADA POR CALIDAD", "REPARADA"];
    var PRESERVACION = ["EN PRESERVACION"];
    var FUERA = ["FUERA DE SERVICIO", "BAJA DEFINITIVA", "CON FALLA"];

    function esEnReparacion(c) { return EN_REPARACION.indexOf(cmp(c)) >= 0; }
    function esDisponible(c) { return DISPONIBLES.indexOf(cmp(c)) >= 0; }
    function esPreservacion(c) { return PRESERVACION.indexOf(cmp(c)) >= 0; }
    function esFuera(c) { return FUERA.indexOf(cmp(c)) >= 0; }

    /* ---------- Clave de idempotencia ------------------------------------ */
    /* La fecha efectiva entra completa (no por día): en un mismo día puede
       haber varios hitos de reparación. Un reintento con los mismos datos
       reutiliza la clave; dos hitos distintos no colisionan. */
    function claveDe(c) {
        var x = c || {};
        if (txt(x.claveIdempotencia)) return txt(x.claveIdempotencia);
        return "EVT-" + txt(x.equipo || x.codigoEquipo).toUpperCase().replace(/[^A-Z0-9]/g, "")
            + "-" + huella([
                cmp(x.equipo || x.codigoEquipo),
                cmp(x.tipoEvento),
                cmp(x.condicionNueva),
                txt(x.fechaEfectiva),
                cmp(x.usuario || x.responsable)
            ].join("|"));
    }

    /* ---------- Permiso para registrar condición ------------------------- */
    /* v17.63: la facultad de declarar condición técnica tiene bandera propia
       en BomRoles (`PuedeGestionarCondicionTecnica`). Se acepta también la de
       montaje/desmontaje para no romper a los roles que ya la tenían mientras
       se migra la columna; el permiso específico es el preferente. */
    function permisoValido(p) {
        if (!p || p.disponible === false || p.soloVista || p.escrituraGlobal === false) return false;
        var d = p.rolDetalle || {};
        return p.puedeGestionarCondicionTecnica === true
            || d.puedeGestionarCondicionTecnica === true
            || p.puedeGestionarMontajeYDesmontaje === true;
    }

    /* ---------- Lectura --------------------------------------------------- */
    var COL = ["Id", "Title", "CodigoEquipo", "TipoComponente", "TipoEvento",
        "CondicionAnterior", "CondicionNueva", "FechaEfectiva", "FechaRegistro",
        "Responsable", "ResponsableId", "TipoOT", "ReferenciaOT", "Observaciones",
        "Fuente", "MovimientoRelacionadoId", "CicloReparacionId", "ClaveIdempotencia",
        "Resultado", "MotivoAnulacion", "EventoCorregidoId", "RegistroOriginal",
        "Modified", "Created"];

    function normalizar(f) {
        return {
            id: Number(f.Id) || 0,
            title: txt(f.Title),
            codigo: txt(f.CodigoEquipo),
            componente: txt(f.TipoComponente) || "Bomba",
            tipoEvento: txt(f.TipoEvento),
            condicionAnterior: txt(f.CondicionAnterior),
            condicionNueva: txt(f.CondicionNueva),
            fechaEfectiva: txt(f.FechaEfectiva),
            fechaRegistro: txt(f.FechaRegistro || f.Created),
            responsable: txt(f.Responsable),
            responsableId: Number(f.ResponsableId) || 0,
            tipoOt: txt(f.TipoOT),
            referenciaOt: txt(f.ReferenciaOT),
            observaciones: txt(f.Observaciones),
            fuente: txt(f.Fuente) || "BomEventosCondicion",
            movimientoId: txt(f.MovimientoRelacionadoId),
            cicloId: txt(f.CicloReparacionId),
            clave: txt(f.ClaveIdempotencia),
            resultado: txt(f.Resultado) || "Completado",
            motivoAnulacion: txt(f.MotivoAnulacion),
            eventoCorregidoId: Number(f.EventoCorregidoId) || 0,
            registroOriginal: txt(f.RegistroOriginal),
            modified: txt(f.Modified),
            creado: txt(f.Created),
            etag: txt(f.__etag || (f.__metadata && f.__metadata.etag))
        };
    }

    function leerTodos() {
        if (!api().getListItemsResiliente) {
            return Promise.resolve({ ok: false, items: [], error: "Capa REST no disponible." });
        }
        return api().getListItemsResiliente(lista(), COL).then(function (filas) {
            return { ok: true, items: (filas || []).map(normalizar) };
        }).catch(function (err) {
            return { ok: false, items: [], error: String((err && err.message) || err) };
        });
    }

    /* Eventos de un equipo en orden cronológico por fecha efectiva.
       Acepta filas ya normalizadas o crudas de SharePoint. */
    function deEquipo(codigo, todos) {
        var k = cmp(codigo);
        return (todos || []).map(function (e) {
            return (e && e.codigo !== undefined) ? e : normalizar(e);
        }).filter(function (e) { return cmp(e.codigo) === k; })
            .sort(function (a, b) {
                var fa = txt(a.fechaEfectiva) || txt(a.fechaRegistro);
                var fb = txt(b.fechaEfectiva) || txt(b.fechaRegistro);
                if (fa !== fb) return fa < fb ? -1 : 1;
                var ra = txt(a.fechaRegistro), rb = txt(b.fechaRegistro);
                if (ra !== rb) return ra < rb ? -1 : 1;
                return (a.id || 0) - (b.id || 0);
            });
    }

    /* Condición vigente: el evento confirmado más reciente que NO esté
       corregido ni anulado. El evento de corrección (EventoCorregidoId)
       sustituye al original: se evalua con la fecha del original para que la
       cadena temporal no se rompa, pero manda sobre él. */
    function vigente(listaEquipo) {
        var vivos = (listaEquipo || []).filter(function (e) {
            return cmp(e.resultado) !== "CANCELADO" && !e.motivoAnulacion;
        });
        if (!vivos.length) return null;
        /* Un evento con EventoCorregidoId hereda la fecha efectiva del
           corregido (el original queda anulado y fuera del cálculo). */
        var porId = {};
        (listaEquipo || []).forEach(function (e) { if (e.id) porId[e.id] = e; });
        vivos.forEach(function (e) {
            if (e.eventoCorregidoId && porId[e.eventoCorregidoId]) {
                if (!e.fechaEfectiva || e.fechaEfectiva === porId[e.eventoCorregidoId].fechaEfectiva) {
                    e._fechaOrden = porId[e.eventoCorregidoId].fechaEfectiva;
                }
            }
        });
        vivos.sort(function (a, b) {
            var fa = txt(a._fechaOrden || a.fechaEfectiva) || txt(a.fechaRegistro);
            var fb = txt(b._fechaOrden || b.fechaEfectiva) || txt(b.fechaRegistro);
            if (fa !== fb) return fa < fb ? -1 : 1;
            var ra = txt(a.fechaRegistro), rb = txt(b.fechaRegistro);
            if (ra !== rb) return ra < rb ? -1 : 1;
            return (a.id || 0) - (b.id || 0);
        });
        vivos.forEach(function (e) { delete e._fechaOrden; });
        return vivos[vivos.length - 1];
    }

    /* ---------- Indicadores de tiempo ------------------------------------ */
    function diasEntre(a, b) {
        var d1 = new Date(txt(a)), d2 = new Date(txt(b));
        if (isNaN(d1.getTime()) || isNaN(d2.getTime())) return null;
        var ms = d2.getTime() - d1.getTime();
        if (ms < 0) return null;
        return Math.floor(ms / 86400000);
    }
    function ahoraIso() { return new Date().toISOString(); }

    /* Devuelve null cuando no hay datos suficientes: NUNCA inventa fechas ni
       asume que un traslado equivale a una reparación. */
    function indicadores(listaEquipo) {
        var ev = (listaEquipo || []).filter(function (e) {
            return cmp(e.resultado) !== "CANCELADO" && !e.motivoAnulacion;
        });
        /* Un evento de corrección hereda la fecha del original para que la
           cadena temporal no se rompa (mismo criterio que `vigente`). */
        var porId = {};
        ev.forEach(function (e) { if (e.id) porId[e.id] = e; });
        var fechaDe = function (e) {
            if (!e) return "";
            var orig = e.eventoCorregidoId && porId[e.eventoCorregidoId];
            return txt(e.fechaEfectiva) || (orig ? txt(orig.fechaEfectiva) : "");
        };
        /* Los eventos se ordenan por fecha efectiva antes de buscar el
           último: la fuente no garantiza el orden de lectura. */
        ev = ev.slice().sort(function (a, b) {
            var fa = fechaDe(a) || txt(a.fechaRegistro);
            var fb = fechaDe(b) || txt(b.fechaRegistro);
            if (fa !== fb) return fa < fb ? -1 : 1;
            return (a.id || 0) - (b.id || 0);
        });
        function ultimo(pred) {
            for (var i = ev.length - 1; i >= 0; i--) if (pred(ev[i])) return ev[i];
            return null;
        }
        var hoy = ahoraIso();
        var cond = vigente(ev);
        var iniciarRep = function (e) { return cmp(e.tipoEvento) === "INICIO DE REPARACION"; };
        var terminarRep = function (e) { return cmp(e.condicionNueva) === "REPARADA"; };
        var liberar = function (e) { return cmp(e.condicionNueva) === "LIBERADA POR CALIDAD"; };
        var senal = function (e) {
            var c = cmp(e.condicionNueva), te = cmp(e.tipoEvento);
            return c === "CON FALLA" || te === "FALLA DETECTADA" || te === "ENTREGA A RECO"
                || te === "RECEPCION EN TALLER" || c === "PENDIENTE DE REPARACION"
                || c === "PENDIENTE DE DIAGNOSTICO";
        };
        var idxInicios = [];
        ev.forEach(function (e, i) { if (iniciarRep(e)) idxInicios.push(i); });
        var ciclos = idxInicios.length;

        /* Un ciclo de reparación va del INICIO hasta la REPARACIÓN TERMINADA
           (o el siguiente INICIO si quedó abierto). Todo par se calcula DENTRO
           del mismo ciclo: nunca se cruza una reparación con la liberación de
           un ciclo anterior. */
        function parDentroDelCiclo(ini, hasta, pred) {
            for (var i = ini; i < hasta; i++) if (pred(ev[i])) return ev[i];
            return null;
        }
        var duracionRep = null, repALiberacion = null, esperaRep = null;
        var ultimaRep = null;
        idxInicios.forEach(function (ini, k) {
            var finCiclo = (k + 1 < idxInicios.length) ? idxInicios[k + 1] : ev.length;
            var fin = parDentroDelCiclo(ini, finCiclo, terminarRep);
            if (fin) {
                var d = diasEntre(fechaDe(ev[ini]), fechaDe(fin));
                if (d != null) { duracionRep = d; ultimaRep = fechaDe(fin); }
                var lib = parDentroDelCiclo(ev.indexOf(fin) + 1, finCiclo, liberar);
                if (lib) {
                    var d2 = diasEntre(fechaDe(fin), fechaDe(lib));
                    if (d2 != null) repALiberacion = d2;
                }
            }
            /* Espera: desde la señal más reciente del mismo ciclo (la que dejó
               el equipo en cola de reparación) hasta el inicio de ESTA
               reparación. */
            var desde = 0;
            for (var j = 0; j < ini; j++) {
                if (terminarRep(ev[j]) || liberar(ev[j]) || iniciarRep(ev[j])) desde = j + 1;
            }
            for (var s = ini - 1; s >= desde; s--) {
                if (senal(ev[s])) {
                    var d3 = diasEntre(fechaDe(ev[s]), fechaDe(ev[ini]));
                    if (d3 != null) esperaRep = d3;
                    break;
                }
            }
        });
        /* Si hay un «Reparación terminada» sin ciclo de inicio asociado (datos
           heredados), se usa al menos para la fecha de última reparación. */
        if (!ultimaRep) {
            var finSuelto = ultimo(terminarRep);
            if (finSuelto) ultimaRep = fechaDe(finSuelto);
        }
        var recepcion = ultimo(function (e) { return cmp(e.tipoEvento) === "ENTREGA A RECO"; });
        /* Reparación EN CURSO: el último ciclo iniciado no tiene «Reparación
           terminada» posterior. Devuelve los días transcurridos o null. */
        var repEnCurso = null;
        if (idxInicios.length) {
            var ultIni = idxInicios[idxInicios.length - 1];
            var cerrado = false;
            for (var q = ultIni; q < ev.length; q++) {
                if (terminarRep(ev[q])) { cerrado = true; break; }
            }
            if (!cerrado) repEnCurso = diasEntre(fechaDe(ev[ultIni]), hoy);
        }
        /* Tiempo en patio de preservación: desde la entrada vigente hasta la
           salida (un evento que ya no es preservación) y, si sigue ahí, hasta
           hoy. */
        var patioDias = null;
        var patio = ultimo(function (e) { return esPreservacion(e.condicionNueva); });
        if (patio) {
            var idxPatio = ev.indexOf(patio);
            var salida = null;
            for (var j = idxPatio + 1; j < ev.length; j++) {
                if (!esPreservacion(ev[j].condicionNueva)) { salida = ev[j]; break; }
            }
            patioDias = diasEntre(fechaDe(patio), salida ? fechaDe(salida) : hoy);
        }
        return {
            diasCondicionActual: cond ? diasEntre(fechaDe(cond), hoy) : null,
            diasFallaHastaReparacion: esperaRep,
            duracionReparacion: duracionRep,
            diasReparacionALiberacion: repALiberacion,
            diasEnPreservacion: patioDias,
            ciclosReparacion: ciclos,
            ultimaReparacion: ultimaRep,
            diasReparacionEnCurso: repEnCurso,
            fechaEntregaReco: recepcion ? fechaDe(recepcion) : null
        };
    }

    /* Indicadores que además exigen los movimientos de ubicación/montaje
       (v17.63): «tiempo desde desmontaje» y «entre desmontaje y nuevo
       montaje». Reciben el recorrido ya consolidado (`Trazabilidad.recorrido`)
       para no releer SharePoint ni duplicar la unificación de fuentes. */
    function indicadoresMovimiento(recorrido, ahoraIsoArg) {
        var rec = (recorrido || []).slice().sort(function (a, b) {
            var fa = txt(a.fechaEfectiva) || txt(a.fechaRegistro);
            var fb = txt(b.fechaEfectiva) || txt(b.fechaRegistro);
            return fa < fb ? -1 : (fa > fb ? 1 : 0);
        });
        var hoy = txt(ahoraIsoArg) || ahoraIso();
        function esDesmontaje(e) {
            var r = cmp(e.resultado);
            if (r === "PENDIENTE" || r === "CANCELADO") return false;
            return e.filtro === "Desmontajes";
        }
        function esMontaje(e) {
            var r = cmp(e.resultado);
            if (r === "PENDIENTE" || r === "CANCELADO") return false;
            return e.filtro === "Montajes";
        }
        var desmontajes = rec.filter(esDesmontaje);
        var montajes = rec.filter(esMontaje);
        var ultDesm = desmontajes.length ? desmontajes[desmontajes.length - 1] : null;
        var diasDesdeDesmontaje = null;
        var diasDesmontajeAMontaje = null;
        if (ultDesm) {
            var fDesm = txt(ultDesm.fechaEfectiva) || txt(ultDesm.fechaRegistro);
            /* ¿Hay un montaje posterior al último desmontaje? */
            var montajePost = null;
            for (var i = 0; i < montajes.length; i++) {
                var fm = txt(montajes[i].fechaEfectiva) || txt(montajes[i].fechaRegistro);
                if (fm && fDesm && fm > fDesm) { montajePost = montajes[i]; break; }
            }
            if (montajePost) {
                diasDesmontajeAMontaje = diasEntre(fDesm,
                    txt(montajePost.fechaEfectiva) || txt(montajePost.fechaRegistro));
            }
            /* Sigue desmontada: no hay montaje posterior. */
            if (!montajePost) diasDesdeDesmontaje = diasEntre(fDesm, hoy);
        }
        return {
            diasDesdeDesmontaje: diasDesdeDesmontaje,
            diasDesmontajeAMontaje: diasDesmontajeAMontaje
        };
    }

    /* Agrupa en ciclos de reparación desde «Entrega a RECO» o «Inicio de
       reparación» hasta el siguiente. */
    function ciclos(listaEquipo) {
        var out = [];
        var actual = null;
        (listaEquipo || []).forEach(function (e) {
            if (cmp(e.resultado) === "CANCELADO" || e.motivoAnulacion) return;
            if (cmp(e.tipoEvento) === "INICIO DE REPARACION" || cmp(e.tipoEvento) === "ENTREGA A RECO") {
                if (!actual) {
                    actual = { id: e.cicloId || ("CICLO-" + (out.length + 1)), eventos: [] };
                    out.push(actual);
                }
            }
            if (actual) actual.eventos.push(e);
        });
        return out;
    }

    /* ---------- Registro --------------------------------------------------- */
    function registrar(cmd, permisos, opciones) {
        var c = cmd || {};
        var o = opciones || {};
        if (!permisoValido(permisos)) {
            return Promise.resolve({ ok: false, codigo: "SIN_PERMISO",
                error: "Tu rol no permite registrar cambios de condición técnica." });
        }
        var equipo = txt(c.equipo || c.codigoEquipo);
        if (!equipo) {
            return Promise.resolve({ ok: false, codigo: "FALTA_EQUIPO",
                error: "Falta el código del equipo." });
        }
        if (!txt(c.tipoEvento)) {
            return Promise.resolve({ ok: false, codigo: "FALTA_EVENTO",
                error: "Selecciona el tipo de evento." });
        }
        if (EVENTOS.indexOf(txt(c.tipoEvento)) === -1) {
            return Promise.resolve({ ok: false, codigo: "EVENTO_INVALIDO",
                error: "El tipo de evento no está en el catálogo." });
        }
        if (!txt(c.condicionNueva)) {
            return Promise.resolve({ ok: false, codigo: "FALTA_CONDICION",
                error: "Selecciona la condición resultante." });
        }
        if (CONDICIONES.indexOf(txt(c.condicionNueva)) === -1) {
            return Promise.resolve({ ok: false, codigo: "CONDICION_INVALIDA",
                error: "La condición no está en el catálogo de condiciones técnicas." });
        }
        var iso = txt(c.fechaEfectiva);
        if (!iso || isNaN(new Date(iso).getTime())) {
            return Promise.resolve({ ok: false, codigo: "FECHA_INVALIDA",
                error: "La fecha y hora no es válida." });
        }
        var clave = claveDe(c);
        if (!o.forzar) return procesar(clave);

        function procesar(clv) {
            return leerTodos().then(function (r) {
                if (!r.ok) {
                    return { ok: false, codigo: "LECTURA",
                        error: "No se pudo leer BomEventosCondicion: " + r.error
                            + ". No se escribió nada." };
                }
                var prev = r.items.filter(function (e) { return cmp(e.clave) === cmp(clv); })[0];
                if (prev) {
                    return { ok: true, repetido: true, evento: prev,
                        mensaje: "Ese evento ya estaba registrado; no se duplicó." };
                }
                var listaEq = deEquipo(equipo, r.items);
                var vig = vigente(listaEq);
                var condAnterior = vig ? vig.condicionNueva : "";
                var cuerpo = {
                    Title: "EVT-" + txt(iso).replace(/[-:T.Z]/g, "").slice(0, 14)
                        + "-" + equipo.replace(/[^A-Z0-9]/gi, "") + "-" + huella(clv),
                    CodigoEquipo: equipo,
                    TipoComponente: txt(c.tipoComponente) || "Bomba",
                    TipoEvento: txt(c.tipoEvento),
                    CondicionAnterior: condAnterior,
                    CondicionNueva: txt(c.condicionNueva),
                    FechaEfectiva: iso,
                    FechaRegistro: ahoraIso(),
                    Responsable: txt(c.usuario || c.responsable
                        || (permisos && permisos.usuario && permisos.usuario.Title)),
                    ResponsableId: Number(c.usuarioId
                        || (permisos && permisos.usuario && permisos.usuario.Id)) || 0,
                    TipoOT: txt(c.tipoOt),
                    ReferenciaOT: txt(c.referenciaOt),
                    Observaciones: txt(c.observaciones),
                    Fuente: txt(c.fuente) || "Reportar-Movimiento",
                    MovimientoRelacionadoId: txt(c.movimientoId),
                    CicloReparacionId: txt(c.cicloId),
                    ClaveIdempotencia: clv,
                    Resultado: "Completado",
                    MotivoAnulacion: "",
                    EventoCorregidoId: Number(c.eventoCorregidoId) || 0,
                    RegistroOriginal: txt(c.registroOriginal)
                };
                return api().crearItemBombeo(lista(), cuerpo).then(function (creado) {
                    if (!creado || !creado.Id) {
                        return { ok: false, codigo: "SIN_ID",
                            error: "SharePoint no devolvió el Id del evento. Verifica el historial." };
                    }
                    return api().getListItemsResiliente(lista(), COL).then(function (filas) {
                        var leido = (filas || []).map(normalizar).filter(function (e) {
                            return e.id === Number(creado.Id);
                        })[0];
                        if (!leido || cmp(leido.clave) !== cmp(clv)
                            || cmp(leido.resultado) !== "COMPLETADO") {
                            return { ok: false, codigo: "RELECTURA",
                                error: "El evento no se pudo confirmar por relectura." };
                        }
                        return { ok: true, evento: leido, repetido: false,
                            mensaje: "Evento de condición registrado y verificado." };
                    });
                });
            }).catch(function (err) {
                return { ok: false, codigo: "ERROR", error: String((err && err.message) || err) };
            });
        }
    }

    /* ---------- Corrección administrativa --------------------------------- */
    /* No borra: crea un evento de corrección y marca el original. Si el
       original no trae ETag se rechaza: nunca se escribe a ciegas. */
    function corregir(idOriginal, cmd, permisos) {
        var c = cmd || {};
        if (!permisoValido(permisos)) {
            return Promise.resolve({ ok: false, codigo: "SIN_PERMISO",
                error: "Solo un gestor autorizado puede corregir eventos de condición." });
        }
        if (!idOriginal) {
            return Promise.resolve({ ok: false, codigo: "SIN_ID",
                error: "Falta el identificador del evento a corregir." });
        }
        if (!txt(c.motivo)) {
            return Promise.resolve({ ok: false, codigo: "FALTA_MOTIVO",
                error: "Indica el motivo de la corrección." });
        }
        return leerTodos().then(function (r) {
            if (!r.ok) return { ok: false, codigo: "LECTURA", error: r.error };
            var orig = r.items.filter(function (e) { return e.id === Number(idOriginal); })[0];
            if (!orig) return { ok: false, codigo: "NO_EXISTE", error: "No se encontró el evento." };
            if (orig.eventoCorregidoId || orig.motivoAnulacion) {
                return { ok: false, codigo: "YA_CORREGIDO",
                    error: "Ese evento ya fue corregido o anulado por otro." };
            }
            var etag = txt(orig.etag);
            if (!etag) {
                return { ok: false, codigo: "SIN_ETAG",
                    error: "No se pudo obtener el ETag del evento; no se escribió nada." };
            }
            var cuerpo = {
                CodigoEquipo: orig.codigo,
                TipoComponente: orig.componente,
                TipoEvento: "Corrección administrativa",
                CondicionAnterior: orig.condicionAnterior,
                CondicionNueva: txt(c.condicionNueva) || orig.condicionNueva,
                FechaEfectiva: txt(c.fechaEfectiva) || orig.fechaEfectiva,
                FechaRegistro: ahoraIso(),
                Responsable: txt(c.usuario || (permisos.usuario && permisos.usuario.Title)),
                ResponsableId: Number(c.usuarioId || (permisos.usuario && permisos.usuario.Id)) || 0,
                ReferenciaOT: txt(c.referenciaOt) || orig.referenciaOt,
                Observaciones: txt(c.observaciones) || ("Corrección del evento " + orig.title),
                Fuente: "Corrección administrativa",
                ClaveIdempotencia: "EVTC-" + orig.id + "-" + huella(
                    txt(c.fechaEfectiva || orig.fechaEfectiva) + txt(c.condicionNueva)
                    + txt(c.usuario || "")),
                Resultado: "Completado",
                EventoCorregidoId: orig.id,
                RegistroOriginal: orig.title
            };
            return api().crearItemBombeo(lista(), cuerpo).then(function () {
                return api().actualizarItemBombeo(lista(), orig.id, {
                    MotivoAnulacion: "Corregido por evento posterior: " + txt(c.motivo)
                }, etag).then(function () {
                    return api().getListItemsResiliente(lista(), COL).then(function (filas) {
                        var items = (filas || []).map(normalizar);
                        var nuevo = items.filter(function (e) {
                            return e.eventoCorregidoId === orig.id
                                && txt(e.clave) === cuerpo.ClaveIdempotencia;
                        })[0];
                        var viejo = items.filter(function (e) { return e.id === orig.id; })[0];
                        if (!nuevo || !viejo || !viejo.motivoAnulacion) {
                            return { ok: false, codigo: "RELECTURA",
                                error: "La corrección no se pudo confirmar por relectura." };
                        }
                        return { ok: true, evento: nuevo, original: viejo,
                            mensaje: "Corrección registrada con evidencia del evento original." };
                    });
                });
            });
        }).catch(function (err) {
            return { ok: false, codigo: "ERROR", error: String((err && err.message) || err) };
        });
    }

    root.EventosCondicion = {
        CONDICIONES: CONDICIONES,
        EVENTOS: EVENTOS,
        SUGIERE: SUGIERE,
        COMPONENTES: COMPONENTES,
        COL: COL,
        lista: lista,
        permisoValido: permisoValido,
        claveDe: claveDe,
        normalizar: normalizar,
        leerTodos: leerTodos,
        deEquipo: deEquipo,
        vigente: vigente,
        indicadores: indicadores,
        indicadoresMovimiento: indicadoresMovimiento,
        ciclos: ciclos,
        registrar: registrar,
        corregir: corregir,
        esEnReparacion: esEnReparacion,
        esDisponible: esDisponible,
        esPreservacion: esPreservacion,
        esFuera: esFuera,
        _diaBogota: diaBogota
    };
})(typeof window !== "undefined" ? window : globalThis);
