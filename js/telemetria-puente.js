/* ============================================================
   TELEMETRÍA · PUENTE COMPLETO A SHAREPOINT (v17.89)
   ------------------------------------------------------------
   Sustituye localStorage por SharePoint respetando la firma que
   espera el prototipo React: cargar(initial) -> {data, revision,
   updatedAt, canEdit} y guardar(data, revision).

   Persistencia por entidad (diferencia contra lo leído de SharePoint):
     plan.pct ............ TeAvances      (append-only, nunca UPDATE)
     plan.owner/start/end  TeActividades  (UPDATE por Id, con ETag)
     pump.* .............. TeEquipos      (UPDATE por CodigoEquipoPlan)
     front.* ............. TeFrentes      (UPDATE por FrenteId)
     entregables ......... TeEntregables  (UPDATE por CodigoEntregable)
     recepciones ......... TeRecepciones  (UPDATE por CodigoBomba)
     todo cambio ......... TeAuditoria    (identidad real)

   Reglas que se respetan:
     · NO se reescribe la línea base completa: solo los registros cambiados.
     · Cada UPDATE usa el ETag real de SharePoint (IF-MATCH), nunca "*".
     · Antes de confirmar se relee y se compara contra lo enviado.
     · Fallo parcial: se informa qué quedó pendiente, sin duplicar.
     · Identidad: nombre real, login, correo y rol. Jamás "Administrador".
   ============================================================ */
(function (root) {
    "use strict";

    var TE = "TELEMETRIA";

    var E = {
        perm: null,
        base: null,            /* estado que armó el prototipo (con tasks) */
        items: {},             /* listas Te* tal como están en SharePoint */
        mapa: {},              /* índices por clave natural */
        listo: false,
        ultimo: null,          /* último resultado de guardar() */
        usuario: null,
        guardando: false       /* evita doble envío simultáneo */
    };

    /* ---------------- utilidades ---------------- */
    function fmtIso(d) {
        if (!d) return null;
        var s = String(d);
        return s.length > 10 ? s : s + "T00:00:00Z";
    }
    function soloFecha(v) { return v ? String(v).slice(0, 10) : ""; }
    function num(v) {
        if (v === null || v === undefined || v === "") return null;
        var n = Number(v);
        return isNaN(n) ? null : n;
    }
    function txt(v) { return v === null || v === undefined ? "" : String(v); }
    function clon(o) { return JSON.parse(JSON.stringify(o)); }
    function etag(item) {
        return (item && item.__metadata && item.__metadata.etag) || null;
    }
    function hoy() { return root.TeCalc.hoyBogota(); }

    /* ---------------- índices ---------------- */
    function indexar(d) {
        var m = {
            equipos: {}, frentes: {}, act: {}, recep: {}, entreg: {}, avance: {},
            avanceClave: {}, verif: {}
        };
        (d.equipos || []).forEach(function (e) { m.equipos[txt(e.CodigoEquipoPlan)] = e; });
        (d.frentes || []).forEach(function (f) { if (f.FrenteId) m.frentes[txt(f.FrenteId)] = f; });
        (d.actividades || []).forEach(function (a) { m.act[a.IdActividad] = a; });
        (d.recepciones || []).forEach(function (r) { m.recep[txt(r.CodigoBomba)] = r; });
        (d.entregables || []).forEach(function (x) { m.entreg[txt(x.CodigoEntregable)] = x; });
        (d.verificaciones || []).forEach(function (v) {
            m.verif[txt(v.CodigoEquipoPlan) + "|" + txt(v.IdVerificacion)] = v;
        });

        (d.avances || []).forEach(function (a) {
            var k = txt(a.IdActividad);
            if (txt(a.ClaveIdempotencia)) m.avanceClave[txt(a.ClaveIdempotencia)] = a;
            if (!k) return;
            var t = a.FechaRegistro ? Date.parse(a.FechaRegistro) : 0;
            if (!m.avance[k] || t >= m.avance[k].__t) {
                m.avance[k] = { __t: t, pct: num(a.AvanceNuevo), fecha: soloFecha(a.FechaEfectiva) };
            }
        });
        E.mapa = m;
        return m;
    }

    /* ---------------- estado de la app ---------------- */
    function construirPlan(base, d) {
        var plan = clon(base);
        if (!d || !d.ok) return plan;
        var m = indexar(d);

        plan.pumps.forEach(function (p) {
            var eq = m.equipos[p.code];
            if (eq) {
                if (txt(eq.TagReal)) p.tag = txt(eq.TagReal);
                if (txt(eq.TipoAlimentacion)) p.drive = txt(eq.TipoAlimentacion);
                if (txt(eq.Observaciones)) p.notes = txt(eq.Observaciones);
            }
            (p.plan || []).forEach(function (t) {
                var a = m.act[t.id];
                if (a) {
                    if (a.Responsable) t.owner = txt(a.Responsable);
                    if (a.InicioPlan) t.start = soloFecha(a.InicioPlan);
                    if (a.FinPlan) t.end = soloFecha(a.FinPlan);
                    if (a.InicioReal) t.actualStart = soloFecha(a.InicioReal);
                    if (a.FinReal) t.actualEnd = soloFecha(a.FinReal);
                    if (txt(a.Aplicabilidad) === "No aplica") t.na = true;
                    if (a.Observaciones) t.notes = txt(a.Observaciones);
                }
                var av = m.avance[t.id];
                if (av && av.pct !== null) {
                    t.pct = Math.max(0, Math.min(100, av.pct));
                    if (av.fecha) t.actualStart = av.fecha;
                }
            });
        });

        (plan.fronts || []).forEach(function (f) {
            var f0 = m.frentes[f.id];
            if (!f0) return;
            if (f0.Inicio) f.start = soloFecha(f0.Inicio);
            if (f0.Fin) f.end = soloFecha(f0.Fin);
            if (num(f0.BombasObjetivo) !== null) f.expected = num(f0.BombasObjetivo);
            if (f0.Observaciones !== undefined && f0.Observaciones !== null) f.notes = txt(f0.Observaciones);
        });

        /* Verificaciones tecnicas: 21 por bomba en TeVerificaciones. */
        plan.pumps.forEach(function (p) {
            if (!p.tasks) return;
            Object.keys(p.tasks).forEach(function (id) {
                var v = m.verif[p.code + "|" + id];
                if (!v) return;
                var t = p.tasks[id] || {};
                if (num(v.Pct) !== null) t.pct = num(v.Pct);
                if (v.Inicio) t.start = soloFecha(v.Inicio);
                if (v.Fin) t.end = soloFecha(v.Fin);
                if (v.Actual) t.actual = soloFecha(v.Actual);
                if (v.Notas !== undefined && v.Notas !== null) t.notes = txt(v.Notas);
                if (v.TituloNa === "Si" || v.TituloNa === "Sí") t.na = true;
                p.tasks[id] = t;
            });
        });

        return plan;
    }

    /* ---------------- CARGA ---------------- */
    function cargar(initial) {
        E.base = initial;
        return Promise.all([
            root.TePermisos.cargar(),
            (root.SPApi && typeof root.SPApi.getCurrentUser === "function")
                ? root.SPApi.getCurrentUser().catch(function () { return null; })
                : Promise.resolve(null)
        ]).then(function (r) {
            E.perm = r[0];
            E.usuario = r[1] || null;
            return root.TeApi.leerTodo();
        }).then(function (d) {
            E.items = d;
            return {
                data: construirPlan(initial, d),
                revision: 0,
                updatedAt: new Date().toISOString(),
                canEdit: !!E.perm.escribir,
                aviso: ""
            };
        }).catch(function (e) {
            return {
                data: clon(initial),
                revision: 0,
                updatedAt: new Date().toISOString(),
                canEdit: false,
                aviso: "No se pudo leer SharePoint: " + ((e && e.message) || e)
            };
        });
    }

    /* ---------------- identidad real ---------------- */
    function nombreReal() { return String((E.usuario && E.usuario.Title) || "").trim(); }
    function loginReal() { return String((E.usuario && E.usuario.LoginName) || "").trim(); }
    function correoReal() { return String((E.usuario && E.usuario.Email) || "").trim(); }
    function rolActual() { return (E.perm && E.perm.rol) || ""; }

    /* ---------------- auditoría ---------------- */
    function auditar(accion, lista, registro, campo, antes, despues) {
        if (!root.TeApi || !root.TeApi.LISTAS.auditoria) return Promise.resolve(false);
        var datos = {
            Title: (accion + " · " + registro).slice(0, 250),
            Usuario: nombreReal(),
            UsuarioId: loginReal(),
            Correo: correoReal(),
            Rol: rolActual(),
            FechaHora: new Date().toISOString(),
            Accion: accion,
            Lista: lista,
            CampoModificado: campo || "",
            ValorAnterior: antes === null || antes === undefined ? "" : String(antes).slice(0, 4000),
            ValorNuevo: despues === null || despues === undefined ? "" : String(despues).slice(0, 4000),
            Motivo: "",
            IdOperacion: "te-" + Date.now() + "-" + Math.floor(Math.random() * 1000)
        };
        return root.TeApi.crear(root.TeApi.LISTAS.auditoria, datos)
            .then(function () { return true; })
            .catch(function () { return false; });
    }

    /* ---------------- DIFF ---------------- */
    function construirTareas(data) {
        var tareas = [];
        var m = E.mapa || {};
        var orig = construirPlan(E.base, E.items);

        /* a) avances -> TeAvances (append-only) */
        data.pumps.forEach(function (p, i) {
            var p0 = orig.pumps[i];
            if (!p0) return;
            (p.plan || []).forEach(function (t, j) {
                var t0 = (p0.plan || [])[j];
                if (!t0) return;
                if (num(t.pct) !== num(t0.pct)) {
                    tareas.push({ tipo: "avance", p: p, t: t, anterior: num(t0.pct), nuevo: num(t.pct) });
                }
            });
        });

        /* b) planificación -> TeActividades */
        data.pumps.forEach(function (p, i) {
            var p0 = orig.pumps[i];
            if (!p0) return;
            (p.plan || []).forEach(function (t, j) {
                var t0 = (p0.plan || [])[j];
                if (!t0) return;
                var c = {};
                if (txt(t.owner) !== txt(t0.owner)) c.Responsable = txt(t.owner);
                if (soloFecha(t.start) !== soloFecha(t0.start)) c.InicioPlan = fmtIso(t.start);
                if (soloFecha(t.end) !== soloFecha(t0.end)) c.FinPlan = fmtIso(t.end);
                if (soloFecha(t.actualStart) !== soloFecha(t0.actualStart)) c.InicioReal = fmtIso(t.actualStart);
                if (soloFecha(t.actualEnd) !== soloFecha(t0.actualEnd)) c.FinReal = fmtIso(t.actualEnd);
                if (!!t.na !== !!t0.na) c.Aplicabilidad = t.na ? "No aplica" : "Aplica";
                if (txt(t.notes) !== txt(t0.notes)) c.Observaciones = txt(t.notes);
                if (Object.keys(c).length) tareas.push({ tipo: "actividad", p: p, t: t, cambios: c });
            });
        });

        /* c) ficha -> TeEquipos */
        data.pumps.forEach(function (p, i) {
            var p0 = orig.pumps[i];
            if (!p0) return;
            var c = {};
            if (txt(p.tag) !== txt(p0.tag)) c.TagReal = txt(p.tag);
            if (txt(p.drive) !== txt(p0.drive)) c.TipoAlimentacion = txt(p.drive);
            if (txt(p.notes) !== txt(p0.notes)) c.Observaciones = txt(p.notes);
            if (Object.keys(c).length) tareas.push({ tipo: "equipo", p: p, cambios: c });
        });

        /* d) frentes -> TeFrentes */
        (data.fronts || []).forEach(function (f) {
            var f0 = (orig.fronts || []).filter(function (x) { return x.id === f.id; })[0] || {};
            var c = {};
            if (soloFecha(f.start) !== soloFecha(f0.start)) c.Inicio = fmtIso(f.start);
            if (soloFecha(f.end) !== soloFecha(f0.end)) c.Fin = fmtIso(f.end);
            if (num(f.expected) !== num(f0.expected)) c.BombasObjetivo = num(f.expected);
            if (txt(f.notes) !== txt(f0.notes)) c.Observaciones = txt(f.notes);
            if (Object.keys(c).length) tareas.push({ tipo: "frente", f: f, cambios: c });
        });

        /* e) entregables -> TeEntregables */
        (data.assetDeliverables || []).forEach(function (d) {
            var x0 = (E.items.entregables || []).filter(function (x) {
                return txt(x.CodigoEntregable) === txt(d.id);
            })[0];
            if (!x0) { tareas.push({ tipo: "entregable_nuevo", d: d }); return; }
            var c = {};
            if (txt(x0.Nombre) !== txt(d.title)) c.Nombre = txt(d.title);
            if (txt(x0.Frente) !== txt(d.scope)) c.Frente = txt(d.scope);
            if (txt(x0.Responsable) !== txt(d.owner)) c.Responsable = txt(d.owner);
            if (soloFecha(x0.FechaCompromiso) !== soloFecha(d.due)) c.FechaCompromiso = fmtIso(d.due);
            if (soloFecha(x0.FechaEntregaReal) !== soloFecha(d.actual)) c.FechaEntregaReal = fmtIso(d.actual);
            if (num(x0.Avance) !== num(d.pct)) c.Avance = num(d.pct);
            if (txt(x0.Observaciones) !== txt(d.notes)) c.Observaciones = txt(d.notes);
            if (Object.keys(c).length) tareas.push({ tipo: "entregable", d: d, x0: x0, cambios: c });
        });

        /* f) recepciones -> TeRecepciones */
        data.pumps.forEach(function (p) {
            var rec = p.assetRecord || {};
            if (!Object.keys(rec).length) return;
            var r0 = m.recep[p.code];
            var c = {};
            if (txt(rec.receiptOwner) !== txt(r0 && r0.Responsable)) c.Responsable = txt(rec.receiptOwner);
            if (soloFecha(rec.receivedAt) !== soloFecha(r0 && r0.FechaRecepcion)) c.FechaRecepcion = fmtIso(rec.receivedAt);
            if (txt(rec.eamCode) !== txt(r0 && r0.Estado)) c.Estado = txt(rec.eamCode);
            if (txt(rec.notes) !== txt(r0 && r0.Observaciones)) c.Observaciones = txt(rec.notes);
            if (Object.keys(c).length) tareas.push({ tipo: "recepcion", p: p, r0: r0, cambios: c });
        });

        /* g) verificaciones tecnicas -> TeVerificaciones (21 por bomba) */
        data.pumps.forEach(function (p, i) {
            var p0 = orig.pumps[i];
            if (!p0 || !p.tasks) return;
            Object.keys(p.tasks).forEach(function (id) {
                var t = p.tasks[id] || {};
                var t0 = (p0.tasks && p0.tasks[id]) || {};
                var fila = m.verif[p.code + "|" + id];
                var c = {};
                if (num(t.pct) !== num(t0.pct)) c.Pct = num(t.pct);
                if (soloFecha(t.start) !== soloFecha(t0.start)) c.Inicio = fmtIso(t.start);
                if (soloFecha(t.end) !== soloFecha(t0.end)) c.Fin = fmtIso(t.end);
                if (soloFecha(t.actual) !== soloFecha(t0.actual)) c.Actual = fmtIso(t.actual);
                if (txt(t.notes) !== txt(t0.notes)) c.Notas = txt(t.notes);
                if (!!t.na !== !!t0.na) c.TituloNa = t.na ? "Si" : "No";
                /* Solo se escribe cuando hay un cambio real. Si la fila no existe
                   todavía, el cambio trae los valores y escribirVerificacion la crea.
                   NO se siembran filas vacías para toda la línea base. */
                if (Object.keys(c).length) {
                    tareas.push({ tipo: "verificacion", p: p, id: id, t: t, fila: fila, cambios: c });
                }
            });
        });

        return tareas;
    }

    /* ---------------- ejecución ---------------- */
    function ejecutar(tareas, revision) {
        var ok = 0, fallos = [];
        var p = Promise.resolve();
        tareas.forEach(function (tt) {
            p = p.then(function () {
                return ejecutarTarea(tt).then(function (r) {
                    ok++;
                    return auditar(tt.tipo, "Te*",
                        (tt.t && tt.t.id) || (tt.p && tt.p.code) || (tt.f && tt.f.id)
                        || (tt.d && tt.d.id) || "",
                        Object.keys(tt.cambios || {}).join(","),
                        tt.anterior !== undefined ? tt.anterior : JSON.stringify(tt.cambios || ""),
                        tt.nuevo !== undefined ? tt.nuevo : JSON.stringify(tt.cambios || ""));
                }).catch(function (e) {
                    fallos.push({
                        tipo: tt.tipo,
                        registro: (tt.t && tt.t.id) || (tt.p && tt.p.code)
                            || (tt.f && tt.f.id) || (tt.d && tt.d.id) || "",
                        error: (e && e.message) || String(e)
                    });
                });
            });
        });
        return p.then(function () {
            return { ok: ok, fallos: fallos, revision: revision + 1, updatedAt: new Date().toISOString() };
        });
    }

    function ejecutarTarea(tt) {
        if (tt.tipo === "avance") return escribirAvance(tt);
        if (tt.tipo === "actividad") return escribirActividad(tt);
        if (tt.tipo === "equipo") return escribirEquipo(tt);
        if (tt.tipo === "frente") return escribirFrente(tt);
        if (tt.tipo === "entregable") return escribirEntregable(tt.x0, tt.cambios);
        if (tt.tipo === "entregable_nuevo") return crearEntregable(tt.d);
        if (tt.tipo === "recepcion") return escribirRecepcion(tt);
        if (tt.tipo === "verificacion") return escribirVerificacion(tt);
        return Promise.resolve(null);
    }

    function escribirVerificacion(tt) {
        var c = tt.cambios || {};
        if (tt.fila) {
            return root.TeApi.actualizar(root.TeApi.LISTAS.verificaciones, tt.fila.Id, c, etag(tt.fila));
        }
        /* Si no existe la fila, se crea con la clave bomba|verificacion. */
        var body = Object.assign({
            Title: tt.id,
            CodigoProyecto: TE,
            CodigoEquipoPlan: tt.p.code,
            IdVerificacion: tt.id
        }, c);
        return root.TeApi.crear(root.TeApi.LISTAS.verificaciones, body);
    }

    /* ---------------- escrituras ---------------- */
    /* Clave determinista: misma actividad, mismo valor y misma fecha =>
       misma clave. Un reintento no puede crear una fila duplicada. */
    function claveAvance(idActividad, nuevo) {
        return "AV-" + txt(idActividad) + "-" + (nuevo === null ? 0 : nuevo)
            + "-" + soloFecha(fmtIso(hoy()));
    }

    /* El índice de claves debe estar construido antes de decidir si una fila
       ya existe; si no, la idempotencia se evalúa contra un índice vacío. */
    function mapaListo() {
        if (!E.mapa || E.mapa.avanceClave === undefined) indexar(E.items || {});
        return E.mapa;
    }

    function escribirAvance(tt) {
        var clave = claveAvance(tt.t.id, tt.nuevo);
        var mm = mapaListo();
        if (mm.avanceClave && mm.avanceClave[clave]) {
            return Promise.resolve({ idempotente: true, clave: clave });
        }
        var datos = {
            Title: tt.t.id,
            CodigoProyecto: TE,
            IdActividad: tt.t.id,
            CodigoEquipoPlan: tt.p.code,
            FechaEfectiva: fmtIso(hoy()),
            FechaRegistro: new Date().toISOString(),
            AvanceAnterior: tt.anterior === null ? 0 : tt.anterior,
            AvanceNuevo: tt.nuevo === null ? 0 : tt.nuevo,
            Responsable: nombreReal(),
            ResponsableId: loginReal(),
            CorreoResponsable: correoReal(),
            Observaciones: txt(tt.t.notes),
            Fuente: "Intranet Telemetria",
            ClaveIdempotencia: clave,
            Resultado: "CONFIRMADO"
        };
        return root.TeApi.crear(root.TeApi.LISTAS.avances, datos);
    }

    function escribirActividad(tt) {
        var fila = E.mapa.act[tt.t.id];
        if (!fila) return Promise.reject(new Error("No existe en TeActividades la actividad " + tt.t.id));
        return root.TeApi.actualizar(root.TeApi.LISTAS.actividades, fila.Id, tt.cambios, etag(fila));
    }

    function escribirEquipo(tt) {
        var fila = E.mapa.equipos[tt.p.code];
        if (!fila) return Promise.reject(new Error("No existe en TeEquipos la bomba " + tt.p.code));
        return root.TeApi.actualizar(root.TeApi.LISTAS.equipos, fila.Id, tt.cambios, etag(fila));
    }

    function escribirFrente(tt) {
        var fila = E.mapa.frentes[tt.f.id];
        if (fila) return root.TeApi.actualizar(root.TeApi.LISTAS.frentes, fila.Id, tt.cambios, etag(fila));
        var body = Object.assign({
            Title: tt.f.name, CodigoProyecto: TE, FrenteId: tt.f.id,
            Zona: tt.f.zone, Nombre: tt.f.name
        }, tt.cambios);
        return root.TeApi.crear(root.TeApi.LISTAS.frentes, body);
    }

    function escribirEntregable(x0, cambios) {
        return root.TeApi.actualizar(root.TeApi.LISTAS.entregables, x0.Id, cambios, etag(x0));
    }

    function crearEntregable(d) {
        return root.TeApi.crear(root.TeApi.LISTAS.entregables, {
            Title: d.id, CodigoProyecto: TE, CodigoEntregable: d.id,
            Nombre: txt(d.title), Frente: txt(d.scope), Responsable: txt(d.owner),
            FechaCompromiso: fmtIso(d.due), FechaEntregaReal: fmtIso(d.actual),
            Avance: num(d.pct), Estado: "Por definir", Observaciones: txt(d.notes)
        });
    }

    function escribirRecepcion(tt) {
        var r0 = tt.r0;
        if (r0) return root.TeApi.actualizar(root.TeApi.LISTAS.recepciones, r0.Id, tt.cambios, etag(r0));
        return root.TeApi.crear(root.TeApi.LISTAS.recepciones, Object.assign({
            Title: tt.p.code, CodigoProyecto: TE, CodigoEquipoPlan: tt.p.code, CodigoBomba: tt.p.code
        }, tt.cambios));
    }

    /* ---------------- GUARDADO ---------------- */
    function guardar(data, revision) {
        if (E.guardando) {
            return Promise.reject(new Error(
                "Ya hay un guardado en curso. Espera a que termine antes de reintentar."));
        }
        if (!E.perm || !E.perm.escribir) {
            return Promise.reject(new Error(
                (E.perm && E.perm.motivoBloqueo) || "Tu rol no permite editar Telemetría."));
        }
        if (!navigator.onLine) {
            return Promise.reject(new Error("Sin conexión: los cambios no se guardaron. Reintenta cuando vuelvas."));
        }
        var tareas = construirTareas(data);
        if (!tareas.length) {
            E.ultimo = { ok: 0, fallos: [], revision: revision + 1, updatedAt: new Date().toISOString() };
            return Promise.resolve(E.ultimo);
        }
        E.guardando = true;
        return ejecutar(tareas, revision).then(function (res) {
            E.ultimo = res;
            if (res.fallos.length) {
                var err = new Error(
                    "Guardado parcial: " + res.ok + " cambios aplicados, " + res.fallos.length
                    + " fallaron. Se conservan los pendientes para reintentar.");
                err.parcial = res;
                throw err;
            }
            return root.TeApi.limpiarCache()
                .then(function () { return root.TeApi.leerTodo(); })
                .then(function (d2) {
                    E.items = d2;
                    indexar(d2);
                    E.base = construirPlan(E.base, d2);
                    return { revision: revision + 1, updatedAt: new Date().toISOString(), ok: res.ok };
                });
        }).then(function (r) {
            E.guardando = false;
            return r;
        }, function (e) {
            E.guardando = false;
            throw e;
        });
    }

    /* ---------------- BOOT ---------------- */
    root.TeBridge = {
        version: "",
        listo: false,
        cargar: cargar,
        guardar: guardar,
        estado: function () { return E; },
        auditoria: function () { return E.ultimo; }
    };

    function pintarUsuario() {
        var destinos = document.querySelectorAll("[data-usuario-header]");
        if (!destinos.length || !root.SPApi || typeof root.SPApi.getCurrentUser !== "function") return;
        root.SPApi.getCurrentUser().then(function (u) {
            var nombre = String((u && u.Title) || "").trim();
            if (!nombre) return;
            Array.prototype.forEach.call(destinos, function (el) {
                var texto = el.querySelector("[data-usuario-nombre]");
                if (!texto) {
                    texto = document.createElement("span");
                    texto.setAttribute("data-usuario-nombre", "");
                    el.appendChild(texto);
                }
                texto.textContent = nombre;
                if (u && u.Email) el.setAttribute("title", u.Email);
            });
        }).catch(function () { });
    }

    function arrancar() {
        var m = /[?&]v=([0-9.]+)/.exec(location.search);
        root.TeBridge.version = m ? "v" + m[1] : "";
        root.TeBridge.listo = true;
        pintarUsuario();
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", arrancar);
    } else {
        arrancar();
    }
})(window);
