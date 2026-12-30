/* ============================================================
   TELEMETRÍA · ARRANQUE Y PUENTE A SHAREPOINT (v17.85)
   ------------------------------------------------------------
   Orden de carga en Telemetria.aspx:
     1. sharepoint-api.js, sync.js
     2. telemetria-plan.js   -> línea base (solo si SharePoint está vacío)
     3. telemetria-api.js    -> capa REST
     4. telemetria-permisos.js
     5. telemetria-exportacion.js
     6. este archivo         -> arma `window.TeBridge`
     7. telemetria-react.js  -> monta la app original en #te-app

   El prototipo original espera `loadLocalState`/`saveLocalState` con la
   firma `(initial) => {data, revision, updatedAt}` y `(data, revision)`.
   Aquí se sustituye localStorage por SharePoint respetando esa firma.

   Mapeo con las listas Te (las mismas que creó v17.84, sin duplicar):
     pumps   <- TeEquipos + TeActividades + TeAvances
     fronts  <- TeFrentes (nueva, una fila por frente)
     entregables <- TeEntregables
     recepción   <- TeRecepciones
     avances nuevos -> TeAvances (append-only)
     auditoría   -> TeAuditoria
   ============================================================ */
(function (root) {
    "use strict";

    var TE = "TELEMETRIA";
    var CACHE_KEY = "te_borrador_v1";

    var E = {
        plan: null,            /* línea base del prototipo */
        perm: null,
        etags: {},             /* lista|Id -> etag para concurrencia */
        items: {},             /* listas */
        cargando: true,
        listo: false
    };

    function fmtIso(d) {
        if (!d) return null;
        return String(d).length > 10 ? d : String(d) + "T00:00:00Z";
    }
    function soloFecha(v) {
        if (!v) return "";
        return String(v).slice(0, 10);
    }
    function num(v) {
        if (v === null || v === undefined || v === "") return null;
        var n = Number(v);
        return isNaN(n) ? null : n;
    }
    function txt(v) { return v === null || v === undefined ? "" : String(v); }

    /* ------------------------------------------------------------------
       IDA Y VUELTA CON SHAREPOINT
       ------------------------------------------------------------------ */

    /* Las actividades se guardan una fila por actividad en TeActividades
       (1.196 filas). Su porcentaje vive en TeAvances (append-only), así que
       para reconstruir el plan se toma el último avance por IdActividad. */
    function ultimoAvance(avances) {
        var out = {};
        (avances || []).forEach(function (a) {
            var k = txt(a.IdActividad);
            if (!k) return;
            var t = a.FechaRegistro ? Date.parse(a.FechaRegistro) : 0;
            if (!out[k] || t >= out[k].__t) {
                out[k] = { __t: t, pct: num(a.AvanceNuevo), fecha: soloFecha(a.FechaEfectiva) };
            }
        });
        return out;
    }

    function construirPlan(base, d) {
        /* Si SharePoint no responde, se usa la linea base tal cual. */
        var plan = JSON.parse(JSON.stringify(base));
        if (!d || !d.ok) return plan;

        var av = ultimoAvance(d.avances);
        var equiposPorPlan = {};
        (d.equipos || []).forEach(function (e) { equiposPorPlan[txt(e.CodigoEquipoPlan)] = e; });

        plan.pumps.forEach(function (p) {
            var eq = equiposPorPlan[p.code];
            if (eq) {
                p.tag = txt(eq.TagReal) || p.tag;
                p.drive = txt(eq.TipoAlimentacion) || p.drive;
                p.model = txt(eq.Modelo) || p.model;
            }
            (p.plan || []).forEach(function (t) {
                var a = av[t.id];
                if (!a) return;
                if (a.pct === null) return;
                t.pct = Math.max(0, Math.min(100, a.pct));
                t.actual = a.fecha || t.actual;
            });
        });
        return plan;
    }

    /* ------------------------------------------------------------------
       CARGA
       ------------------------------------------------------------------ */
    function cargar(initial) {
        E.base = initial;
        return root.TePermisos.cargar().then(function (perm) {
            E.perm = perm;
            return root.TeApi.leerTodo();
        }).then(function (d) {
            E.items = d;
            /* La base es el estado que arma el propio prototipo (trae `tasks`,
               `drive`, `location`, `model`, `notes`, `assetRecord`), no el JSON
               plano del Excel. Así `isComplete()` y las etapas funcionan. */
            var revision = 0;
            var data = construirPlan(initial, d);
            var aviso = "";
            try {
                var crudo = window.localStorage.getItem(CACHE_KEY);
                if (crudo) {
                    revision = Number(JSON.parse(crudo).revision) || 0;
                }
            } catch (e) { /* sin almacenamiento: seguimos */ }
            return {
                data: data,
                revision: revision,
                updatedAt: new Date().toISOString(),
                canEdit: !!E.perm.escribir,
                aviso: aviso
            };
        });
    }

    /* ------------------------------------------------------------------
       GUARDADO (diff contra SharePoint)
       ------------------------------------------------------------------ */
    function guardar(data, revision) {
        if (!E.perm || !E.perm.escribir) {
            return Promise.reject(new Error(
                (E.perm && E.perm.motivoBloqueo) || "Tu rol no permite editar Telemetría."));
        }
        if (!navigator.onLine) {
            return Promise.reject(new Error("Sin conexión: los cambios no se guardaron. Reintenta cuando vuelvas."));
        }
        var tareas = [];

        /* 6.1 Avances (actividades del plan detallado) */
        var orig = construirPlan(E.base, E.items);
        data.pumps.forEach(function (p, i) {
            var p0 = orig.pumps[i];
            if (!p0) return;
            (p.plan || []).forEach(function (t, j) {
                var t0 = (p0.plan || [])[j];
                if (!t0) return;
                if (num(t.pct) !== num(t0.pct)) {
                    tareas.push({
                        tipo: "avance", p: p, t: t, anterior: num(t0.pct), nuevo: num(t.pct)
                    });
                }
            });
        });
        /* 6.2 Frentes */
        (data.fronts || []).forEach(function (f) {
            var f0 = ((E.base && E.base.fronts) || []).filter(function (x) { return x.id === f.id; })[0] || {};
            if (f.start !== f0.start || f.end !== f0.end || f.expected !== f0.expected || f.notes !== f0.notes) {
                tareas.push({ tipo: "frente", f: f });
            }
        });

        if (!tareas.length) {
            return Promise.resolve({ revision: revision + 1, updatedAt: new Date().toISOString() });
        }

        var avances = [];
        var frentes = [];
        tareas.forEach(function (x) { if (x.tipo === "avance") avances.push(x); else if (x.tipo === "frente") frentes.push(x); });

        return secuencial(avances.map(function (a) {
            return function () {
                return escribirAvance(a);
            };
        }).concat(frentes.map(function (fr) {
            return function () { return escribirFrente(fr.f); };
        }))).then(function () {
            /* Relectura real de lo persistido. */
            return root.TeApi.limpiarCache();
        }).then(function () {
            return root.TeApi.leerTodo();
        }).then(function (d2) {
            E.items = d2;
            return { revision: revision + 1, updatedAt: new Date().toISOString() };
        });
    }

    function secuencial(tareas) {
        var p = Promise.resolve();
        tareas.forEach(function (fn) {
            p = p.then(fn);
        });
        return p;
    }

    function escribirAvance(a) {
        var datos = {
            Title: a.t.id,
            CodigoProyecto: TE,
            IdActividad: a.t.id,
            CodigoEquipoPlan: a.p.code,
            FechaEfectiva: fmtIso(root.TeCalc.hoyBogota()),
            FechaRegistro: new Date().toISOString(),
            AvanceAnterior: a.anterior === null ? 0 : a.anterior,
            AvanceNuevo: a.nuevo === null ? 0 : a.nuevo,
            Responsable: (E.perm.rol || ""),
            Observaciones: a.t.notes || "",
            Fuente: "Intranet Telemetria"
        };
        return root.TeApi.crear(root.TeApi.LISTAS.avances, datos).then(function () {
            /* Auditoría best-effort: si falla no invalida el avance. */
            return escribirAuditoria("Avance", "TeAvances", a.t.id, "pct", a.anterior, a.nuevo);
        });
    }

    function escribirFrente(f) {
        return root.TeApi.crear(root.TeApi.LISTAS.frentes, {
            Title: f.name,
            CodigoProyecto: TE,
            FrenteId: f.id,
            Zona: f.zone,
            Nombre: f.name,
            Inicio: fmtIso(f.start),
            Fin: fmtIso(f.end),
            BombasObjetivo: f.expected === null ? null : Number(f.expected),
            Observaciones: f.notes || ""
        });
    }

    function escribirAuditoria(accion, lista, registro, campo, antes, despues) {
        try {
            return root.TeApi.crear(root.TeApi.LISTAS.auditoria, {
                Title: accion + " · " + registro,
                Usuario: (E.perm.usuario && E.perm.usuario.Title) || E.perm.rol || "",
                Correo: (E.perm.usuario && E.perm.usuario.Email) || "",
                FechaHora: new Date().toISOString(),
                Accion: accion,
                Lista: lista,
                RegistroId: null,
                CampoModificado: campo,
                ValorAnterior: antes === null || antes === undefined ? "" : String(antes),
                ValorNuevo: despues === null || despues === undefined ? "" : String(despues),
                IdOperacion: "te-" + Date.now()
            }).catch(function () { return null; });
        } catch (e) {
            return Promise.resolve(null);
        }
    }

    /* ------------------------------------------------------------------
       BOOT
       ------------------------------------------------------------------ */
    root.TeBridge = {
        version: "",
        listo: false,
        cargar: cargar,
        guardar: guardar,
        estado: function () { return E; }
    };

    /* El encabezado corporativo heredado de Bombeo.aspx trae
       `<span data-usuario-nombre>Intranet corporativa</span>`. Este módulo no
       carga app.js, así que rellenamos el nombre real de la sesión aquí. */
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
        }).catch(function () { /* sin sesión: se conserva el texto institucional */ });
    }

    function arrancar() {
        E.plan = JSON.parse(JSON.stringify(root.TE_PLAN_BASE));
        E.versionTexto = "";
        /* La versión real sale del ?v= con el que se sirvió la página. */
        var m = /[?&]v=([0-9.]+)/.exec(location.search);
        root.TeBridge.version = m ? "v" + m[1] : "";
        root.TeBridge.listo = true;
        pintarUsuario();
    }

    /* TeApi.leerTodo no conoce TeFrentes todavía: lo añadimos aquí sin
       redefinir la capa REST. */
    function extenderApi() {
        var orig = root.TeApi.leerTodo;
        root.TeApi.leerTodo = function () {
            return orig().then(function (d) {
                return root.TeApi.leerLista(root.TeApi.LISTAS.frentes, ["Id", "Title", "CodigoProyecto", "FrenteId", "Zona", "Nombre", "Inicio", "Fin", "BombasObjetivo", "Observaciones"])
                    .then(function (r) {
                        d.frentes = r.items || [];
                        return d;
                    });
            });
        };
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", arrancar);
    } else {
        arrancar();
    }
})(window);
