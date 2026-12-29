/* ============================================================================
   COMANDOS DE MOVIMIENTO — entrada única (v17.57)
   ----------------------------------------------------------------------------
   TODA escritura de «Reportar movimiento» pasa por aquí. La vista no escribe
   nunca directamente.

        clasificar(equipo)        → situación + acciones permitidas
        previsualizar(comando)    → plan + efectos + validaciones
        confirmar(comando)        → una clave, un plan, verificación
        recuperar(operacionId)    → reanuda o informa «pendiente de verificar»

   OPERACIONES
     asignacion_inicial   primera ubicación de una bomba sin ubicación comprobada
     movimiento_fisico    cambia la ubicación física; NO toca ocupación
     repuesto             guarda la estación como referencia SIN ocupar la posición
     fitment              monta en una posición vacante
     defitment            desmonta y deja el destino físico
     reemplazo            saliente + entrante en la misma posición
     traslado_estaciones  mueve la instalación de A a B vacante

   MAPEO AL MOTOR DE MONTAJE EXISTENTE (montaje-core.js / montaje-repo.js)
     fitment             → TIPOS.MONTAJE        (BomEstaciones + asignación)
     defitment           → TIPOS.DESMONTAJE     (libera origen + asignación)
     reemplazo           → TIPOS.REEMPLAZO      (misma posición, dos bombas)
     traslado_estaciones → TIPOS.TRASLADO       (libera A, ocupa B)
     movimiento_fisico   → BomMovimientosBombas + BomAsignacionesBombas
     repuesto            → BomMovimientosBombas + BomAsignacionesBombas
     asignacion_inicial  → BomMovimientosBombas + BomAsignacionesBombas

   NINGUNA operación escribe BomBitacoraEstados, horas, correos ni notificaciones.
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
    function listas() { return ((root.CONFIG || {}).sharePoint || {}).lists || {}; }
    function situacion() { return root.SituacionEquipo || {}; }
    function core() { return root.MontajeCore || {}; }

    /* ---------- Catálogos de destino (seis categorías) ------------------- */
    var CATEGORIAS = [
        { id: "taller-bombas", etiqueta: "Taller de bombas", destinoTipo: "Taller" },
        { id: "taller-recon", etiqueta: "Taller de reconstrucción", destinoTipo: "Taller" },
        { id: "patio", etiqueta: "Patio de preservación", destinoTipo: "Taller" },
        { id: "estacion", etiqueta: "Estación de bombeo", destinoTipo: "Otra linea o posicion" },
        { id: "mina", etiqueta: "Mina", destinoTipo: "Otra linea o posicion" },
        { id: "bodega", etiqueta: "Bodega", destinoTipo: "Almacen" }
    ];
    function categoriaPorId(id) {
        return CATEGORIAS.filter(function (c) { return c.id === id; })[0] || null;
    }

    /* ---------- Permisos ------------------------------------------------ */
    function permisoValido(p) {
        return !!(p && p.disponible !== false && !p.soloVista
            && p.puedeGestionarMontajeYDesmontaje === true
            && p.escrituraGlobal !== false);
    }

    /* ---------- Situación → acciones permitidas ------------------------- */
    function accionesDe(sit) {
        var out = [];
        if (!sit || !sit.lecturaCompleta) return out;
        if (sit.conflicto) return out;              // bloquea TODO
        if (sit.pendiente) return out;              // hay operación sin verificar
        if (sit.situacion === "montada") {
            out.push({ id: "defitment", texto: "Desmontar", sub: "Defitment",
                destinoTipo: "Taller", requiereDestino: true });
            out.push({ id: "reemplazo", texto: "Reemplazar", sub: "Cambio de bomba",
                requiereDestino: true });
            out.push({ id: "traslado_estaciones", texto: "Trasladar",
                sub: "Entre estaciones", requiereDestino: true });
        } else if (sit.situacion === "libre_ubicada" || sit.situacion === "libre_sin_ubicacion") {
            out.push({ id: "fitment", texto: "Montar", sub: "Fitment",
                requiereDestino: true });
            out.push({ id: "movimiento_fisico", texto: "Mover equipo",
                sub: "Cambiar ubicación", requiereDestino: true });
            if (sit.situacion === "libre_ubicada") {
                out.push({ id: "repuesto", texto: "Dejar como repuesto",
                    sub: "Referencia física en estación", requiereDestino: true });
            } else {
                out.push({ id: "asignacion_inicial", texto: "Asignar ubicación",
                    sub: "Primera ubicación", requiereDestino: true });
            }
        }
        return out;
    }

    /* ---------- Clasificación pública ----------------------------------- */
    function clasificar(codigo, opciones) {
        return Promise.resolve(situacion().resolver(codigo, opciones)).then(function (sit) {
            sit.acciones = accionesDe(sit);
            return sit;
        });
    }

    function buscar(texto, limite) {
        return Promise.resolve(situacion().buscar(texto, limite));
    }

    /* ---------- Clasificación de objetivos no canónicos -----------------
       Un destino de «movimiento físico» tiene que poder releerse igual. El
       catálogo de seis categorías se conserva: se traduce al vocabulario
       real de DestinoTipo (Taller / Almacen / Otra linea o posicion) y se
       guarda el detalle legible que lo distingue. */
    function destinoTipoAsig(ub) {
        if (!ub) return "";
        if (ub.categoriaId === "estacion") return "Otra linea o posicion";
        if (ub.categoriaId === "mina") return "Otra linea o posicion";
        if (ub.categoriaId === "bodega") return "Almacen";
        return "Taller";
    }
    function destinoDetalleAsig(ub) {
        if (!ub) return "";
        if (ub.categoriaId === "estacion") {
            return [ub.detalle || ub.texto, ub.estacionBombeo, ub.clavePosicion].filter(Boolean).join(" · ");
        }
        if (ub.categoriaId === "mina") return ub.texto || ub.detalle || "";
        return ub.detalle || ub.texto || "";
    }
    /* Envuelve la categoría en el detalle para que patio/taller/repuesto no
       se vuelvan indistinguibles al releer. */
    function detalleConCategoria(ub) {
        var cat = categoriaPorId(ub && ub.categoriaId);
        var base = destinoDetalleAsig(ub);
        if (!cat) return base;
        if (ub.categoriaId === "estacion") return base;
        return base ? (cat.etiqueta + " · " + base) : cat.etiqueta;
    }

    /* ---------- Clave de idempotencia ---------------------------------- */
    /* Una clave por INTENCIÓN: se compone del contenido confirmado y del
       usuario, no del instante. Dos operaciones independientes del mismo
       minuto se distinguen por su contenido; un reintento conserva la misma
       clave aunque cambie el minuto o se recargue la página. */
    function huella(txtIn) {
        var s = txt(txtIn);
        var h = 0;
        for (var i = 0; i < s.length; i++) {
            h = ((h << 5) - h + s.charCodeAt(i)) | 0;
        }
        return Math.abs(h).toString(36).toUpperCase();
    }
    function claveDe(cmd) {
        if (cmd && txt(cmd.claveIdempotencia)) return txt(cmd.claveIdempotencia);
        var c = cmd || {};
        var partes = [
            c.operacion,
            cmp(c.bombaRetirada || c.bomba || ""),
            cmp(c.bombaEntrante || ""),
            cmp(c.posicionClave || ""),
            cmp(c.destinoCategoria || ""),
            cmp(c.destinoDetalle || ""),
            cmp(c.condicionRetiro || ""),
            cmp(c.usuario || "")
        ].join("|");
        /* En ubicación física se conserva la fecha efectiva elegida en la revisión.
           Un reintento de la misma intención reutiliza el comando original. */
        if (["movimiento_fisico", "asignacion_inicial", "repuesto"].indexOf(c.operacion) >= 0) {
            partes += "|" + txt(c.origenRevisado) + "|" + txt(c.fechaEfectiva);
        }
        var fecha = fechaBogotaDia(c.fechaEfectiva);
        return "MOV-" + txt(c.operacion || "op").toUpperCase().slice(0, 6)
            + "-" + huella(partes + "|" + fecha);
    }

    /* Día calendario en America/Bogota (YYYY-MM-DD). Un valor inválido o
       ausente devuelve cadena vacía: la clave sigue siendo estable. */
    function fechaBogotaDia(iso) {
        var s = txt(iso);
        if (!s) return "";
        var d = new Date(s);
        if (isNaN(d.getTime())) return "";
        try {
            var f = new Intl.DateTimeFormat("en-CA", {
                timeZone: "America/Bogota", year: "numeric",
                month: "2-digit", day: "2-digit"
            }).formatToParts(d);
            var o = {};
            (f || []).forEach(function (p) { o[p.type] = p.value; });
            return o.year + "-" + o.month + "-" + o.day;
        } catch (e) { return d.toISOString().slice(0, 10); }
    }

    /* ---------- Validación de destino (seis categorías) ---------------- */
    function validarDestino(catId, datos) {
        var d = datos || {};
        var cat = categoriaPorId(catId);
        if (!cat) return { ok: false, error: "Tipo de ubicación no reconocido.", campo: "categoria" };
        var ub = {
            categoriaId: cat.id, etiqueta: cat.etiqueta,
            destinoTipo: cat.destinoTipo,
            tajo: "", linea: "", nivel: "", clavePosicion: "",
            estacionBombeo: "", estacionNombre: "", detalle: "", texto: ""
        };
        if (cat.id === "estacion") {
            ub.tajo = txt(d.tajo);
            ub.linea = txt(d.linea);
            ub.nivel = txt(d.nivel);
            ub.clavePosicion = txt(d.clavePosicion);
            ub.estacionBombeo = txt(d.estacionBombeo);
            ub.estacionNombre = txt(d.estacionNombre);
            var nombre = ub.estacionNombre;
            if (!ub.tajo && !nombre) return { ok: false, error: "Falta el tajo o la estación.", campo: "tajo" };
            if (!ub.linea && !nombre) return { ok: false, error: "Falta la línea.", campo: "linea" };
            if (!ub.nivel && !nombre && d.permitirSinNivel !== true) {
                return { ok: false, error: "Falta el nivel.", campo: "nivel" };
            }
            if (!ub.clavePosicion && !ub.estacionBombeo && !nombre) {
                return { ok: false, error: "Falta la posición o estación.", campo: "clavePosicion" };
            }
            ub.detalle = ub.clavePosicion
                ? [ub.tajo, ub.linea, ub.nivel].filter(Boolean).join(" · ")
                : (nombre || [ub.tajo, ub.linea, ub.nivel].filter(Boolean).join(" · "));
            ub.texto = ub.detalle;
        } else if (cat.id === "mina") {
            ub.tajo = txt(d.tajo);
            ub.detalle = txt(d.referencia || d.detalle);
            if (!ub.tajo) return { ok: false, error: "Falta la zona o tajo.", campo: "tajo" };
            if (!ub.detalle) return { ok: false, error: "Falta el punto de referencia.", campo: "detalle" };
            ub.texto = ub.tajo + " · " + ub.detalle;
        } else {
            ub.detalle = txt(d.detalle);
            if (!ub.detalle) return { ok: false, error: "Falta la ubicación.", campo: "detalle" };
            ub.texto = ub.detalle;
        }
        return { ok: true, ubicacion: ub };
    }

    /* ---------- Efectos esperados (se muestran ANTES de confirmar) ----- */
    function efectosDe(cmd) {
        var e = [];
        switch (txt(cmd && cmd.operacion)) {
            case "asignacion_inicial":
                e.push("Se registra la primera ubicación de la bomba.");
                e.push("No crea otro activo ni inventa un montaje.");
                e.push("La ocupación de la estación se conserva.");
                break;
            case "movimiento_fisico":
                e.push("Cambia la ubicación vigente y conserva origen y destino.");
                e.push("No toca la ocupación, la condición operativa, las horas ni los estados.");
                break;
            case "repuesto":
                e.push("Guarda la estación como referencia física.");
                e.push("No ocupa la posición ni sustituye a la bomba instalada.");
                break;
            case "fitment":
                e.push("La posición pasa a «en proceso».");
                e.push("La bomba queda instalada y vinculada a la asignación.");
                break;
            case "defitment":
                e.push("Se libera exactamente su posición (queda vacante).");
                e.push("La bomba queda en el destino físico indicado.");
                e.push("La condición de retiro queda registrada.");
                break;
            case "reemplazo":
                e.push("Una sola confirmación para la salida y la entrada.");
                e.push("La bomba entrante queda «operativo» en la misma posición.");
                e.push("La saliente queda en el destino indicado.");
                break;
            case "traslado_estaciones":
                e.push("Se libera la posición de origen y se ocupa la de destino.");
                e.push("La posición destino pasa a «en proceso».");
                break;
        }
        return e;
    }

    /* ---------- Plan de escritura -------------------------------------- */
    /* Traduce el comando a `datos` del motor de montaje (para las cuatro
       operaciones que tocan BomEstaciones) o al plan de ubicación física. */
    function planDeMontaje(cmd, sit) {
        var pos = sit.posicion || {};
        var posClave = txt(pos.clavePosicion);
        var datos = {
            tipoOperacion: "",
            posicionClave: posClave,
            posicionOrigenClave: posClave,
            bombaRetirada: "",
            bombaInstalada: "",
            destinoTipo: "",
            destinoDetalle: "",
            condicionRetiro: txt(cmd.condicionRetiro),
            condicionEntrante: txt(cmd.condicionEntrante),
            observaciones: txt(cmd.observaciones),
            fechaEfectiva: txt(cmd.fechaEfectiva),
            tajo: txt(pos.tajo),
            lineaId: txt(pos.lineaId),
            nivel: txt(pos.nivel),
            estacionBombeo: txt(pos.estacionBombeo),
            motivoDescripcion: txt(cmd.motivoDescripcion),
            claveIdempotencia: txt(cmd.claveIdempotencia),
            usuarioRegistro: txt(cmd.usuario),
            usuarioRegistroId: txt(cmd.usuarioId)
        };

        if (cmd.operacion === "fitment") {
            datos.tipoOperacion = "Montaje";
            datos.bombaInstalada = txt(cmd.bomba);
            datos.posicionClave = txt(cmd.posicionDestinoClave);
            datos.posicionOrigenClave = datos.posicionClave;
            datos.posicionDestinoClave = txt(cmd.posicionDestinoClave);
            datos.bombaRetirada = "";
            datos.destinoTipo = "";
            datos.destinoDetalle = "";
        } else if (cmd.operacion === "defitment") {
            datos.tipoOperacion = "Desmontaje";
            datos.bombaRetirada = txt(cmd.bomba);
            datos.bombaInstalada = "";
            datos.destinoTipo = txt(cmd.destinoTipo) || "Taller";
            datos.destinoDetalle = txt(cmd.destinoDetalle);
        } else if (cmd.operacion === "reemplazo") {
            datos.tipoOperacion = "Reemplazo";
            datos.bombaRetirada = txt(cmd.bomba);
            datos.bombaInstalada = txt(cmd.bombaEntrante);
            datos.destinoTipo = txt(cmd.destinoTipo) || "Taller";
            datos.destinoDetalle = txt(cmd.destinoDetalle);
        } else if (cmd.operacion === "traslado_estaciones") {
            datos.tipoOperacion = "Traslado";
            datos.bombaInstalada = txt(cmd.bomba);
            datos.bombaRetirada = "";
            datos.posicionClave = posClave;
            datos.posicionOrigenClave = posClave;
            datos.posicionDestinoClave = txt(cmd.posicionDestinoClave);
            var pd = (sit.datos.estaciones || []).filter(function (p) {
                return cmp(p.clavePosicion) === cmp(cmd.posicionDestinoClave);
            })[0] || {};
            datos.tajo = txt(pd.tajo) || datos.tajo;
            datos.lineaId = txt(pd.lineaId) || datos.lineaId;
            datos.nivel = txt(pd.nivel) || datos.nivel;
            datos.estacionBombeo = txt(pd.estacionBombeo) || datos.estacionBombeo;
        }
        return datos;
    }

    /* Operación de UBICACIÓN FÍSICA: nunca invoca la rama «Traslado» del
       motor que libera y ocupa posiciones. */
    function planDeUbicacion(cmd, sit) {
        var cat = cmd.destinoCategoria;
        var ub = cmd.ubicacion;
        return {
            bomba: txt(cmd.bomba),
            ubicacion: ub,
            categoriaId: cat,
            fechaHora: txt(cmd.fechaEfectiva),
            usuario: txt(cmd.usuario),
            observaciones: txt(cmd.observaciones),
            claveIdempotencia: txt(cmd.claveIdempotencia),
            antes: sit.asignacion ? {
                id: sit.asignacion.id,
                bomba: sit.asignacion.bomba,
                posicionClave: sit.asignacion.posicionClave,
                estacionBombeo: sit.asignacion.estacionBombeo,
                destinoTipo: sit.asignacion.destinoTipo,
                destinoDetalle: sit.asignacion.destinoDetalle
            } : null,
            origenClave: sit.asignacion ? sit.asignacion.posicionClave : "",
            esAsignacionInicial: cmd.operacion === "asignacion_inicial",
            esRepuesto: cmd.operacion === "repuesto",
            posicionReferencia: cmd.operacion === "repuesto" ? txt(cmd.posicionReferencia) : ""
        };
    }

    /* ---------- Previsualización --------------------------------------- */
    function previsualizar(cmd) {
        var c = cmd || {};
        if (!txt(c.operacion)) return Promise.reject(new Error("Falta la operación."));
        if (!txt(c.bomba)) return Promise.reject(new Error("Falta el código del equipo."));
        return Promise.resolve(situacion().resolver(c.bomba)).then(function (sit) {
            sit.acciones = accionesDe(sit);
            var errores = [];
            if (!sit.lecturaCompleta) {
                errores.push("No se pudo leer la situación del equipo: "
                    + (sit.errorLectura || "error de lectura")
                    + ". No se permite escribir sin verificar.");
            }
            if (sit.conflicto) {
                errores.push(sit.conflicto.titulo + ": " + sit.conflicto.detalle
                    + " Concordar los registros antes de mover este equipo.");
            }
            if (sit.pendiente) {
                errores.push("Existe una operación sin terminar sobre este equipo ("
                    + txt(sit.pendiente.Title) + ", resultado "
                    + txt(sit.pendiente.Resultado) + "). Consulta su resultado antes de reintentar.");
            }
            var permitidas = sit.acciones.map(function (a) { return a.id; });
            if (permitidas.indexOf(txt(c.operacion)) === -1) {
                errores.push("La operación «" + txt(c.operacion)
                    + "» no está permitida en la situación actual ("
                    + txt(sit.situacion) + ").");
            }
            /* Validación del destino */
            if (c.operacion === "movimiento_fisico" || c.operacion === "asignacion_inicial"
                || c.operacion === "repuesto") {
                var v = validarDestino(c.destinoCategoria, c.destinoDatos || {});
                if (!v.ok) errores.push(v.error);
                else c.ubicacion = v.ubicacion;
            }
            if (c.operacion === "asignacion_inicial" && sit.situacion !== "libre_sin_ubicacion") {
                errores.push("Este equipo tiene una ubicación registrada: no corresponde una asignación inicial.");
            }
            if (c.operacion === "fitment") {
                var pf = (sit.datos.estaciones || []).filter(function (p) {
                    return cmp(p.clavePosicion) === cmp(c.posicionDestinoClave);
                })[0];
                if (!txt(c.posicionDestinoClave)) errores.push("Falta la posición de destino.");
                else if (!pf) errores.push("La posición " + txt(c.posicionDestinoClave) + " no existe.");
                else if (!txt(pf.clavePosicion)) errores.push("Posición no migrada: no se habilitan movimientos sobre ella.");
                else if (txt(pf.bombaInstalada)) {
                    errores.push("La posición " + pf.clavePosicion + " está ocupada por la bomba "
                        + pf.bombaInstalada + ". Usa un reemplazo explícito.");
                }
            }
            if (c.operacion === "traslado_estaciones") {
                var pd2 = (sit.datos.estaciones || []).filter(function (p) {
                    return cmp(p.clavePosicion) === cmp(c.posicionDestinoClave);
                })[0];
                if (!txt(c.posicionDestinoClave)) errores.push("Falta la posición de destino.");
                else if (!pd2) errores.push("La posición " + txt(c.posicionDestinoClave) + " no existe.");
                else if (!txt(pd2.clavePosicion)) errores.push("Posición no migrada: no se habilitan movimientos sobre ella.");
                else if (txt(pd2.bombaInstalada)) {
                    errores.push("La posición destino está ocupada por " + pd2.bombaInstalada + ".");
                }
                if (txt(c.posicionDestinoClave) && cmp(c.posicionDestinoClave) === cmp(sit.posicion
                    && sit.posicion.clavePosicion)) {
                    errores.push("El destino es la misma posición de origen.");
                }
            }
            if (c.operacion === "reemplazo") {
                var ent = txt(c.bombaEntrante);
                if (!ent) errores.push("Falta la bomba entrante.");
                else if (cmp(ent) === cmp(c.bomba)) errores.push("La entrante debe ser distinta de la saliente.");
                else {
                    var rEnt = situacion().clasificar(ent, sit.datos);
                    if (!rEnt.maestro) errores.push("La bomba " + ent + " no existe en el inventario maestro.");
                    else if (rEnt.hayMontaje) {
                        errores.push("La bomba " + ent + " ya está montada en "
                            + (rEnt.posicion.clavePosicion || "otra posición")
                            + ". Registra primero su desmontaje.");
                    }
                }
            }
            if (c.operacion === "defitment") {
                if (!txt(c.destinoCategoria)) errores.push("Falta el destino del equipo.");
                else if (!txt(c.destinoDetalle) && !(c.destinoCategoria === "estacion" && txt(c.posicionDestinoClave))) {
                    errores.push("Falta el detalle del destino.");
                }
                if (!txt(c.condicionRetiro)) errores.push("Falta la condición de retiro.");
            }
            if (!txt(c.fechaEfectiva)) errores.push("Falta la fecha y hora del movimiento.");

            c.claveIdempotencia = claveDe(c);
            return {
                ok: errores.length === 0,
                errores: errores,
                situacion: sit,
                claveIdempotencia: c.claveIdempotencia,
                efectos: efectosDe(c)
            };
        });
    }

    /* ---------- Repo mínimo --------------------------------------------
       Sólo hace falta para movimiento_fisico / repuesto / asignacion_inicial,
       que no tocan BomEstaciones y por eso NO usan el motor de montaje.      */
    var enVuelo = Object.create(null);

    function getMovPorClave(clave) {
        var L = listas();
        return api().getListItemsResiliente(L.movimientosBombas || "BomMovimientosBombas",
            ["Id", "Title", "ClaveIdempotencia", "Resultado", "TipoOperacion",
                "BombaInstalada", "BombaRetirada", "PosicionClave", "DestinoTipo",
                "DestinoDetalle", "FechaEfectiva", "FechaRegistro", "UsuarioResponsable"])
            .then(function (filas) {
                var matches = (filas || []).filter(function (x) {
                    return txt(x.ClaveIdempotencia) === txt(clave);
                });
                if (matches.length > 1) throw new Error("Clave duplicada. Revisa el historial.");
                return matches[0] || null;
            });
    }

    function guardarUbicacion(cmd, sit) {
        var L = listas();
        var listaAsig = L.asignacionesBombas || "BomAsignacionesBombas";
        var listaMov = L.movimientosBombas || "BomMovimientosBombas";
        var plan = planDeUbicacion(cmd, sit);
        var clave = plan.claveIdempotencia || claveDe(cmd);
        var iso = new Date(plan.fechaHora).toISOString();
        var bomba = plan.bomba;
        var ub = plan.ubicacion;

        /* confirmar() es el único dueño de la promesa en curso. */
        return interno();

        function interno() {
            return getMovPorClave(clave).then(function (prev) {
                if (prev) {
                    var mismo = cmp(prev.BombaRetirada || prev.BombaInstalada) === cmp(bomba)
                        && cmp(prev.DestinoTipo) === cmp(destinoTipoAsig(ub))
                        && cmp(prev.DestinoDetalle) === cmp(detalleConCategoria(ub))
                        && Date.parse(prev.FechaEfectiva) === Date.parse(iso)
                        && sit.asignacion && sit.asignacion.movimientoVigente === txt(prev.Title)
                        && cmp(sit.asignacion.destinoDetalle) === cmp(prev.DestinoDetalle)
                        && cmp(sit.asignacion.destinoTipo) === cmp(prev.DestinoTipo);
                    if (mismo && cmp(prev.Resultado) === "COMPLETADO") {
                        return { ok: true, repetido: true, movimiento: prev };
                    }
                    return { ok: false, pendienteVerificacion: true,
                        error: "Ya existe una operación con esa clave. Consulta el historial antes de continuar." };
                }
                if (!sit.maestro) throw new Error("No se encontró la bomba.");
                if (cmd.origenRevisado !== undefined
                    && (txt(cmd.origenRevisado) !== txt(sit.asignacion && sit.asignacion.movimientoVigente)
                    || txt(cmd.etagRevisado) !== txt(sit.asignacion && sit.asignacion.etag))) {
                    throw new Error("La asignación cambió tras seleccionar la bomba. Vuelve a consultar.");
                }
                var filasBomba = sit.datos.asignaciones.filter(function (a) {
                    return cmp(a.bomba) === cmp(bomba);
                });
                if (filasBomba.length > 1 || filasBomba.some(function (a) { return /^RESERVA[|]/i.test(a.version); })) {
                    throw new Error("La bomba tiene una reserva o asignaciones duplicadas.");
                }
                if (plan.antes && (!plan.antes.id || !sit.asignacion.etag || sit.asignacion.etag === "*")) {
                    throw new Error("No se obtuvo la versión de la asignación. Vuelve a consultar.");
                }
                if (plan.esRepuesto && (ub.categoriaId !== "estacion" || !ub.clavePosicion)) {
                    throw new Error("Selecciona una estación y posición para el repuesto.");
                }
                if (ub.categoriaId === "estacion" && !sit.datos.estaciones.some(function (p) {
                    return ub.clavePosicion && cmp(p.clavePosicion) === cmp(ub.clavePosicion)
                        && cmp(p.estacionBombeo) === cmp(ub.estacionBombeo) && !p.reservaOperacion;
                })) throw new Error("Estación no verificada o reservada.");
                if (plan.antes && cmp(plan.antes.destinoTipo) === cmp(destinoTipoAsig(ub))
                    && [cmp(detalleConCategoria(ub)), cmp(destinoDetalleAsig(ub))].indexOf(cmp(plan.antes.destinoDetalle)) >= 0) {
                    throw new Error("La bomba ya se encuentra en ese destino.");
                }
                if (plan.antes && sit.asignacion.fechaEfectiva
                    && Date.parse(sit.asignacion.fechaEfectiva) > Date.parse(iso)) {
                    throw new Error("Hay una ubicación vigente posterior a la fecha indicada.");
                }
                var tipoOperacion = plan.esAsignacionInicial ? "Incorporacion"
                    : (plan.esRepuesto ? "Repuesto" : "MovimientoFisico");
                /* Validar el catálogo de TipoOperacion antes del despliegue. */
                var titulo = "MOVF-" + iso.replace(/[-:T.Z]/g, "").slice(0, 14)
                    + "-" + bomba.replace(/[^A-Z0-9]/gi, "") + "-" + huella(clave);
                var cabecera = {
                    Title: titulo,
                    ClaveIdempotencia: clave,
                    TipoOperacion: tipoOperacion,
                    PosicionClave: "",
                    PosicionOrigenClave: plan.origenClave || "",
                    PosicionDestinoClave: "",
                    BombaInstalada: "",
                    BombaRetirada: bomba,
                    CondicionRetiro: "",
                    DestinoTipo: destinoTipoAsig(ub),
                    DestinoDetalle: detalleConCategoria(ub),
                    Observaciones: plan.observaciones,
                    UsuarioResponsable: plan.usuario,
                    Resultado: "Pendiente",
                    DetalleResultado: "",
                    FechaEfectiva: iso,
                    FechaRegistro: new Date().toISOString(),
                    Tajo: ub.tajo || "",
                    LineaId: ub.linea || "",
                    Nivel: ub.nivel || "",
                    EstacionBombeo: ub.estacionBombeo || ""
                };
                return api().crearItemBombeo(listaMov, cabecera).then(function (creada) {
                    if (!creada || !creada.Id) throw new Error("Sin Id de movimiento. Verifica el historial.");
                    var datosAsig = {
                        Bomba: bomba,
                        PosicionClave: "",
                        EstacionBombeo: ub.estacionBombeo || "",
                        DestinoTipo: destinoTipoAsig(ub),
                        DestinoDetalle: detalleConCategoria(ub),
                        MovimientoVigenteId: titulo,
                        FechaEfectiva: iso
                    };
                    /* MERGE parcial. La condición existente no se modifica. */
                    var act = plan.antes && plan.antes.id
                        ? api().actualizarItemBombeo(listaAsig, plan.antes.id, datosAsig, sit.asignacion.etag)
                        : api().crearItemBombeo(listaAsig, Object.assign({ Title: bomba }, datosAsig));
                    return act.then(function (actualizada) {
                        /* Relectura: se confirma contra SharePoint. */
                        return api().getListItemsResiliente(listaAsig,
                            ["Id", "Bomba", "PosicionClave", "EstacionBombeo",
                                "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva", "Version"])
                            .then(function (filas) {
                                var candidatas = (filas || []).filter(function (x) {
                                    return cmp(x.Bomba) === cmp(bomba);
                                });
                                var leida = candidatas.length === 1 && candidatas[0];
                                var coincide = !!leida && actualizada && leida.Id === actualizada.Id
                                    && !/^RESERVA[|]/i.test(txt(leida.Version))
                                    && txt(leida.MovimientoVigenteId) === titulo
                                    && Date.parse(leida.FechaEfectiva) === Date.parse(iso)
                                    && !txt(leida.PosicionClave)
                                    && cmp(leida.EstacionBombeo) === cmp(ub.estacionBombeo)
                                    && cmp(leida.DestinoTipo) === cmp(destinoTipoAsig(ub))
                                    && cmp(leida.DestinoDetalle) === cmp(detalleConCategoria(ub));
                                if (!coincide) {
                                    var e2 = new Error("La ubicación no quedó guardada: la relectura no coincide.");
                                    e2.codigo = "NO_CONFIRMADO";
                                    e2.operacionId = titulo;
                                    throw e2;
                                }
                                /* Sólo tras verificar se marca Completado. */
                                return completarMovimiento(creada.Id, cabecera)
                                    .then(function () {
                                        return { ok: true, movimientoId: titulo, confirmado: true,
                                            asignacionId: leida.Id || 0 };
                                    });
                            });
                    });
                });
            }).catch(function (error) {
                return { ok: false, pendienteVerificacion: true,
                    error: String((error && error.message) || error),
                    codigo: (error && error.codigo) || "VERIFICAR", operacionId: (error && error.operacionId) || "" };
            });
        }
    }

    /* Cierra el movimiento marcándolo Completado DESPUÉS de verificar. */
    function completarMovimiento(id, cabecera) {
        var lista = listas().movimientosBombas || "BomMovimientosBombas";
        function leer(estado) {
            return api().getListItemsResiliente(lista, ["Id", "Title", "ClaveIdempotencia", "Resultado",
                "BombaRetirada", "DestinoTipo", "DestinoDetalle", "FechaEfectiva", "TipoOperacion"])
                .then(function (filas) {
                    var candidatas = filas.filter(function (x) {
                        return x.Id === id || x.Title === cabecera.Title || x.ClaveIdempotencia === cabecera.ClaveIdempotencia;
                    });
                    var f = candidatas.length === 1 && candidatas[0];
                    if (!f || f.Id !== id || f.Resultado !== estado
                        || f.Title !== cabecera.Title || f.ClaveIdempotencia !== cabecera.ClaveIdempotencia
                        || cmp(f.BombaRetirada) !== cmp(cabecera.BombaRetirada)
                        || cmp(f.TipoOperacion) !== cmp(cabecera.TipoOperacion)
                        || cmp(f.DestinoTipo) !== cmp(cabecera.DestinoTipo)
                        || cmp(f.DestinoDetalle) !== cmp(cabecera.DestinoDetalle)
                        || Date.parse(f.FechaEfectiva) !== Date.parse(cabecera.FechaEfectiva)) {
                        throw new Error("El histórico no coincide con el movimiento esperado.");
                    }
                    return f;
                });
        }
        return leer("Pendiente").then(function (f) {
            var etag = txt(f.__etag || (f.__metadata && f.__metadata.etag));
            if (!etag || etag === "*") throw new Error("No se pudo verificar la versión del histórico.");
            return api().actualizarItemBombeo(lista, id, {
                Resultado: "Completado", DetalleResultado: "Asignación verificada por relectura"
            }, etag);
        }).then(function () { return leer("Completado"); }).catch(function (err) {
            var e = new Error("Asignación aplicada. Cierre del histórico sin verificar. "
                + cabecera.Title + ". " + err.message);
            e.codigo = "HISTORICO_SIN_CERRAR";
            e.operacionId = cabecera.Title;
            throw e;
        });
    }

    function repoMontaje() {
        var r = api().montajeRepo;
        if (!r) throw new Error("El repositorio de montaje no está disponible.");
        return r;
    }

    function contexto(cmd, permisos) {
        return {
            enLinea: (typeof navigator === "undefined" || navigator.onLine !== false),
            usuario: txt(cmd.usuario),
            migracionCompletada: true,
            permisos: {
                disponible: permisos && permisos.disponible !== false,
                puedeGestionarMontajeYDesmontaje: !!(permisos && permisos.puedeGestionarMontajeYDesmontaje),
                escrituraGlobal: !(permisos && permisos.escrituraGlobal === false),
                soloVista: !!(permisos && permisos.soloVista)
            }
        };
    }

    /* ---------- Confirmación ------------------------------------------- */
    function confirmar(cmd, permisos) {
        var c = cmd || {};
        if (!permisoValido(permisos)) {
            return Promise.resolve({ ok: false, error: "Tu rol no tiene permiso para gestionar movimientos." });
        }
        if (typeof navigator !== "undefined" && navigator.onLine === false) {
            return Promise.resolve({ ok: false,
                error: "Sin conexión: los movimientos solo se ejecutan en línea." });
        }
        c.claveIdempotencia = claveDe(c);
        if (enVuelo[c.claveIdempotencia]) return enVuelo[c.claveIdempotencia];

        var ejec;
        if (["movimiento_fisico", "asignacion_inicial", "repuesto"].indexOf(c.operacion) !== -1) {
            ejec = previsualizar(c).then(function (pv) {
                if (!pv.ok) return { ok: false, errores: pv.errores,
                    error: pv.errores[0] || "El comando no es válido." };
                return guardarUbicacion(c, pv.situacion);
            });
        } else {
            ejec = Promise.resolve(situacion().resolver(c.bomba)).then(function (sit) {
                return previsualizar(c).then(function (pv) {
                    if (!pv.ok) return { ok: false, errores: pv.errores,
                        error: pv.errores[0] || "El comando no es válido." };
                    var datos = planDeMontaje(c, sit);
                    var eng = core().crearEngine(repoMontaje());
                    return eng.ejecutar(datos, contexto(c, permisos)).then(function (res) {
                        if (res && res.repetido) {
                            return { ok: res.ok, repetido: true, movimiento: res.movimiento,
                                pendienteVerificacion: !res.ok,
                                error: res.ok ? "" : "La operación ya existía y no está verificada." };
                        }
                        if (!res || res.ok === false) {
                            return { ok: false, pendienteVerificacion: true,
                                movimiento: res && res.movimiento,
                                error: (res && res.movimiento && res.movimiento.DetalleResultado)
                                    || "El movimiento no quedó verificado." };
                        }
                        return { ok: true, confirmado: true, movimiento: res.movimiento };
                    });
                });
            }).catch(function (err) {
                return { ok: false, pendienteVerificacion: true,
                    error: String((err && err.message) || err) };
            });
        }

        var claveEnCurso = c.claveIdempotencia;
        enVuelo[claveEnCurso] = ejec;
        ejec.then(function () { delete enVuelo[claveEnCurso]; },
            function () { delete enVuelo[claveEnCurso]; });
        return ejec;
    }

    /* ---------- Recuperación ------------------------------------------- */
    function recuperar(operacionId) {
        var id = txt(operacionId);
        if (!id) return Promise.resolve({ ok: false, error: "Falta el identificador de la operación." });
        return getMovPorClave(id).then(function (mov) {
            if (!mov) return { ok: false, error: "No se encontró la operación " + id + "." };
            if (cmp(mov.Resultado) === "COMPLETADO") {
                return { ok: true, yaCompletado: true, movimiento: mov };
            }
            return { ok: false, pendienteVerificacion: true, movimiento: mov,
                error: "La operación " + id + " está en estado «" + txt(mov.Resultado)
                    + "». No se reintenta automáticamente." };
        }).catch(function (err) {
            return { ok: false, error: String((err && err.message) || err) };
        });
    }

    root.MovimientoComandos = {
        CATEGORIAS: CATEGORIAS,
        categoriaPorId: categoriaPorId,
        permisoValido: permisoValido,
        accionesDe: accionesDe,
        clasificar: clasificar,
        buscar: buscar,
        previsualizar: previsualizar,
        confirmar: confirmar,
        recuperar: recuperar,
        validarDestino: validarDestino,
        claveDe: claveDe,
        efectosDe: efectosDe,
        destinoTipoAsig: destinoTipoAsig,
        destinoDetalleAsig: destinoDetalleAsig,
        detalleConCategoria: detalleConCategoria,
        _enVuelo: function () { return Object.keys(enVuelo); }
    };
})(typeof window !== "undefined" ? window : globalThis);
