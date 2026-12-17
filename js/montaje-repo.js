/* ============================================================================
   REPOSITORIO REST DE MONTAJE / DESMONTAJE
   ----------------------------------------------------------------------------
   Adaptador entre el nucleo (MontajeCore) y SharePoint. Se inyecta en
   SPApi.montajeRepo. Usa las listas propuestas:
     - BomEstaciones        (posiciones: ClavePosicion, EstacionBombeo, BombaInstalada, ReservaOperacionId)
     - BomAsignacionesBombas (una fila por bomba fisica)
     - BomMovimientosBombas  (cabecera de auditoria)
     - BomMovimientosIntentos (append-only de intentos)
     - BomActivos           (solo lectura)
   No se publica ni se activa en produccion sin aprobacion.
   ============================================================================ */
(function (root) {
    "use strict";

    function crear(deps) {
        var fetchJson = deps.fetchJson;
        var refLista = deps.refLista;
        var getDigest = deps.getDigest;
        var getListItemsResiliente = deps.getListItemsResiliente;
        var CONFIG = deps.CONFIG || (root.CONFIG || {});
        function lista(nombre) {
            var l = (CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
            /* La clave de configuracion puede ser un GUID o un titulo. Se
               devuelve TAL CUAL: es el nombre real de la lista en
               SharePoint y el que usan las URLs y los tipos de item. */
            return l[nombre] || "";
        }
        function txt(v) { return String(v == null ? "" : v).trim(); }
        /* ---------- NORMALIZACION DEL Id DE SHAREPOINT ----------
           SharePoint devuelve el identificador del elemento como "Id" o
           como "ID" segun el verbo REST y el $select, y SOLO lo incluye si
           se pide explicitamente. Sin el, `f.Id` queda undefined y toda
           actualizacion posterior falla con "No se puede actualizar un item
           sin Id".
           `idDe(fila)` resuelve las dos variantes y devuelve 0 si de verdad
           no vino. */
        function idDe(fila) {
            if (!fila) return 0;
            var crudo = fila.Id != null ? fila.Id : (fila.ID != null ? fila.ID : 0);
            var n = Number(crudo);
            return isFinite(n) && n > 0 ? n : 0;
        }


        function esc(v) { return String(v == null ? "" : v).replace(/'/g, "''"); }
        function codigoBomba(v) {
            var s = txt(v);
            var m = s.match(/(\d{7}(?:-\d)?)/);
            return m ? m[1] : s;
        }
        function claveDeFila(f) {
            f = f || {};
            var c = txt(f.ClavePosicion || f.clavePosicion);
            if (c) return c;
            var id = f.Id || f.id || f.ID;
            return id ? "POS-" + id : "";
        }
        function esActiva(f) {
            return !!txt(f && f.ClavePosicion);
        }

        var camposCache = Object.create(null);
        function leerCamposLista(nombreLista) {
            var l = lista(nombreLista);
            if (!l && nombreLista === "config") l = "BomConfig";
            if (!l) return Promise.resolve(null);
            if (Object.prototype.hasOwnProperty.call(camposCache, l)) {
                return Promise.resolve(camposCache[l]);
            }
            return fetchJson("web/" + refLista(l) + "/fields?$select=InternalName", { cache: "no-store" })
                .then(function (j) {
                    var arr = (j && j.d && j.d.results) || [];
                    var set = Object.create(null);
                    arr.forEach(function (f) {
                        if (f && f.InternalName) set[String(f.InternalName)] = true;
                    });
                    if (!Object.keys(set).length) return null;
                    camposCache[l] = set;
                    return set;
                }).catch(function () { return null; });
        }

        function postItem(nombreLista, cuerpo, etagOpcional) {
            var headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            };
            var url = "web/" + refLista(lista(nombreLista)) + "/items";
            if (etagOpcional !== undefined) {
                headers["X-HTTP-Method"] = "MERGE";
                headers["IF-MATCH"] = etagOpcional || "*";
                url += "(0)";
            }
            return fetchJson(url, { method: "POST", headers: headers, body: JSON.stringify(cuerpo) });
        }

        /* `nombreLista` es el nombre REAL de la lista en SharePoint (lo que
           devuelve `lista()`), no la clave de configuracion: aqu? ya no se
           vuelve a traducir. */
        function actualizarItem(nombreLista, id, datos, etagOpcional) {
            if (!id || !Number(id)) {
                return Promise.reject(new Error("No se puede actualizar el item de "
                    + (nombreLista || "la lista") + ": SharePoint no devolvio el Id numerico."));
            }
            var cuerpo = Object.assign({
                "__metadata": { "type": "SP.Data." + String(nombreLista).replace(/\s/g, "_") + "ListItem" }
            }, datos);
            var headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose",
                "X-HTTP-Method": "MERGE",
                "IF-MATCH": etagOpcional || "*"
            };
            var url = "web/" + refLista(nombreLista) + "/items(" + id + ")";
            return fetchJson(url, { method: "POST", headers: headers, body: JSON.stringify(cuerpo) });
        }

        function eliminarItem(nombreLista, id) {
            if (!id) return Promise.resolve({ ok: true });
            return fetchJson("web/" + refLista(lista(nombreLista)) + "/items(" + id + ")", {
                method: "POST",
                headers: {
                    "X-RequestDigest": getDigest(),
                    "X-HTTP-Method": "DELETE",
                    "IF-MATCH": "*"
                }
            });
        }

        function esConflictoEtag(error) {
            var m = String((error && error.message) || error || "");
            return !!(error && Number(error.status) === 412) || /HTTP\s*412|412\b/.test(m);
        }

        function crearItem(nombreLista, datos) {
            var cuerpo = Object.assign({
                "__metadata": { "type": "SP.Data." + String(nombreLista).replace(/\s/g, "_") + "ListItem" }
            }, datos);
            var headers = {
                "X-RequestDigest": getDigest(),
                "Content-Type": "application/json;odata=verbose"
            };
            var url = "web/" + refLista(nombreLista) + "/items";
            return fetchJson(url, { method: "POST", headers: headers, body: JSON.stringify(cuerpo) })
                .then(function (r) {
                    var d = (r && r.d) || r || {};
                    /* La respuesta de alta puede traer "Id" o "ID" segun el
                       verbo. Si no trae ninguno, NO se inventa: se devuelve 0 y
                       el llamador se detiene con un diagnostico concreto. */
                    var id = idDe(d);
                    return { Id: id, Title: d.Title || datos.Title || "" };
                });
        }

        function getMaster(codigo) {
            var activos = lista("activos") || "BomActivos";
            return getListItemsResiliente(activos,
                ["Id", "Title", "Linea", "Posicion", "Referencia", "Bomba",
                    "EstadoBomba", "ModeloBomba", "Motor", "Estacion", "Ubicacion",
                    "TipoMotor", "Activo", "TieneEstacion"])
                .then(function (filas) {
                    var c = String(codigo || "").trim();
                    var f = (filas || []).filter(function (x) {
                        return String(x.Bomba || "").trim() === c
                            || String(x.Title || "").trim() === c;
                    })[0];
                    if (!f) return null;
                    return {
                        bomba: txt(f.Bomba),
                        modelo: txt(f.ModeloBomba),
                        motor: txt(f.Motor),
                        tipoMotor: txt(f.TipoMotor),
                        estacion: txt(f.Estacion),
                        linea: txt(f.Linea),
                        posicion: txt(f.Posicion),
                        ubicacion: txt(f.Ubicacion),
                        referencia: txt(f.Referencia),
                        estadoBomba: txt(f.EstadoBomba)
                    };
                });
        }

        function getPosicion(clave) {
            var est = lista("estaciones") || "BomEstaciones";
            return getListItemsResiliente(est,
                ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                    "Tajo", "LineaId", "Nivel", "Estado", "ReservaOperacionId", "Equipo"])
                .then(function (filas) {
                    var c = txt(clave);
                    if (!c) return null;
                    var f = (filas || []).filter(function (x) {
                        if (txt(x.ClavePosicion) === c) return true;
                        return String(x.Id) === String(c).replace(/^POS-/i, "");
                    })[0];
                    if (!f) return null;
                    return normalizarFilaPosicion(f);
                });
        }

        function getAsignacion(bomba) {
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            return getListItemsResiliente(l,
                ["Id", "Title", "Bomba", "PosicionClave", "EstacionBombeo", "CondicionActual",
                    "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva",
                    "Version"])
                .then(function (filas) {
                    var b = txt(bomba);
                    var f = (filas || []).filter(function (x) {
                        return txt(x.Bomba) === b || txt(x.Title) === b;
                    }).sort(function (x, y) { return idDe(x) - idDe(y); })[0];
                    if (!f) return null;
                    return {
                        id: idDe(f), Bomba: txt(f.Bomba) || txt(f.Title),
                        PosicionClave: txt(f.PosicionClave), EstacionBombeo: txt(f.EstacionBombeo),
                        CondicionActual: txt(f.CondicionActual), DestinoTipo: txt(f.DestinoTipo),
                        DestinoDetalle: txt(f.DestinoDetalle), MovimientoVigenteId: txt(f.MovimientoVigenteId),
                        FechaEfectiva: txt(f.FechaEfectiva), Version: txt(f.Version),
                        __etag: (f.__metadata && f.__metadata.etag) || ""
                    };
                });
        }

        /* Consulta SOLO LECTURA de la reserva vigente de una bomba.
           Devuelve { reservada, operacion } sin escribir nada: permite
           avisar al usuario en el momento de elegir la entrante y evita
           crear una cabecera de movimiento para un conflicto ya conocido. */
        function consultarReserva(bomba) {
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            return getListItemsResiliente(l, ["Id", "Title", "Bomba", "Version"])
                .then(function (filas) {
                    var b = txt(bomba);
                    var f = (filas || []).filter(function (x) {
                        return txt(x.Bomba) === b || txt(x.Title) === b;
                    }).sort(function (x, y) { return idDe(x) - idDe(y); })[0];
                    var v = txt(f && f.Version);
                    if (!f || !/^RESERVA\|/i.test(v)) {
                        return { reservada: false, operacion: "", bomba: b };
                    }
                    return { reservada: true, operacion: v.split("|")[1] || "", bomba: b };
                }).catch(function () {
                    return { reservada: false, operacion: "", bomba: txt(bomba), desconocido: true };
                });
        }

        function getMovimientoPorClave(clave) {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            if (!txt(clave)) return Promise.resolve(null);
            return getListItemsResiliente(l,
                ["Id", "Title", "ClaveIdempotencia", "Resultado", "TipoOperacion", "BombaRetirada", "BombaInstalada"])
                .then(function (filas) {
                    var f = (filas || []).filter(function (x) {
                        return txt(x.ClaveIdempotencia) === txt(clave);
                    })[0];
                    return f || null;
                });
        }

        function crearMovimiento(cabecera) {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            return crearItem(l, cabecera).then(function (r) {
                if (!r.Id) {
                    var e = new Error("La cabecera del movimiento se creo pero SharePoint no "
                        + "devolvió el Id numérico: no se puede continuar la operación.");
                    e.codigo = "SIN_ID"; throw e;
                }
                return { Title: r.Title || cabecera.Title, Id: r.Id };
            });
        }

        function actualizarMovimiento(id, datos) {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            return getListItemsResiliente(l, ["Id", "Title"]).then(function (filas) {
                var f = (filas || []).filter(function (x) { return txt(x.Title) === txt(id); })[0];
                if (!f) throw new Error("Movimiento no encontrado: " + id);
                var real = idDe(f);
                if (!real) throw new Error("El movimiento " + id + " no devolvio su Id numerico: "
                    + "no se puede actualizar la auditoria.");
                return actualizarItem(l, real, datos);
            });
        }

        function getMovimiento(id) {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            return getListItemsResiliente(l, [
                "Title", "ClaveIdempotencia", "TipoOperacion", "PosicionClave",
                "PosicionOrigenClave", "PosicionDestinoClave", "BombaRetirada", "BombaInstalada",
                "OrigenBombaInstalada", "CondicionRetiro", "DestinoTipo", "DestinoDetalle",
                "DestinoEstacion", "MotivoCodigo", "MotivoDescripcion", "Observaciones",
                "ReferenciaOT", "FechaEfectiva", "FechaRegistro", "UsuarioResponsable",
                "AsignacionAntes", "AsignacionDespues", "SnapshotRetirada", "SnapshotInstalada",
                "Resultado", "DetalleResultado", "CorreoEstado"
            ]).then(function (filas) {
                return (filas || []).filter(function (x) { return txt(x.Title) === txt(id); })[0] || null;
            });
        }

        function normalizarFilaPosicion(f) {
            var migrada = esActiva(f);
            return {
                id: idDe(f), titulo: txt(f.Title),
                clavePosicion: claveDeFila(f),
                claveGuardada: txt(f.ClavePosicion),
                migrada: migrada,
                validada: migrada,
                estacionBombeo: txt(f.EstacionBombeo),
                bombaInstalada: migrada ? txt(f.BombaInstalada)
                    : codigoBomba(txt(f.Title) || txt(f.Equipo)),
                tieneCampoBomba: true,
                origen: txt(f.Tajo),
                tajo: txt(f.Tajo), lineaId: txt(f.LineaId), nivel: txt(f.Nivel),
                estado: txt(f.Estado), reservaOperacion: txt(f.ReservaOperacionId),
                nombre: txt(f.Nombre),
                __etag: (f.__metadata && f.__metadata.etag) || "",
                crudo: f,
                _raw: f
            };
        }

        /* Posiciones movibles: solo filas migradas (con ClavePosicion). Una
           fila sin ClavePosicion conserva su identidad legacy y sus
           movimientos quedan bloqueados. */
        function listarPosiciones() {
            var est = lista("estaciones") || "BomEstaciones";
            return getListItemsResiliente(est,
                ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                    "Tajo", "LineaId", "Nivel", "Estado", "ReservaOperacionId", "Equipo"])
                .then(function (filas) {
                    return (filas || []).filter(function (f) {
                        return !!txt(f.ClavePosicion);
                    }).map(normalizarFilaPosicion);
                });
        }

        /* Todas las filas (migradas y no migradas) para diagnostico y para
           resolver la posicion de una bomba legacy sin habilitar escrituras
           sobre posiciones sin validar. */
        function listarPosicionesTodas() {
            var est = lista("estaciones") || "BomEstaciones";
            return getListItemsResiliente(est,
                ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo", "BombaInstalada",
                    "Tajo", "LineaId", "Nivel", "Estado", "ReservaOperacionId", "Equipo"])
                .then(function (filas) {
                    return (filas || []).map(normalizarFilaPosicion);
                });
        }

        function listarMaestros() {
            var activos = lista("activos") || "BomActivos";
            return getListItemsResiliente(activos,
                ["Id", "Title", "Linea", "Posicion", "Referencia", "Bomba",
                    "EstadoBomba", "ModeloBomba", "Motor", "Estacion", "Ubicacion", "TipoMotor",
                    "Activo", "TieneEstacion"])
                .then(function (filas) { return filas || []; });
        }

        function listarLineas() {
            var l = lista("lineasBombeo") || "BomLineas";
            return getListItemsResiliente(l, ["Title", "Nombre", "Tajo"])
                .then(function (filas) { return filas || []; });
        }

        function listarMovimientos() {
            var l = lista("movimientosBombas") || "BomMovimientosBombas";
            return getListItemsResiliente(l, [
                "Title", "TipoOperacion", "PosicionClave", "BombaRetirada", "BombaInstalada",
                "CondicionRetiro", "DestinoTipo", "DestinoDetalle", "MotivoDescripcion",
                "FechaEfectiva", "FechaRegistro", "UsuarioResponsable", "Resultado",
                "DetalleResultado", "Tajo", "LineaId", "Nivel"
            ]).then(function (filas) { return filas || []; });
        }

        function listarIntentos(operacionId) {
            var l = lista("movimientosIntentos") || "BomMovimientosIntentos";
            return getListItemsResiliente(l, [
                "OperacionId", "Secuencia", "Accion", "Resultado", "Detalle", "Usuario", "FechaHora"
            ]).then(function (filas) {
                return (filas || []).filter(function (f) {
                    return txt(f.OperacionId) === txt(operacionId);
                });
            });
        }

        function listarAsignaciones() {
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            return getListItemsResiliente(l, [
                "Title", "Bomba", "PosicionClave", "EstacionBombeo", "CondicionActual",
                "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva", "Version"
            ]);
        }

        /* Reservas por recurso:
           - POS: ReservaOperacionId de la posicion en BomEstaciones.
           - BOM: Version de la fila unica en BomAsignacionesBombas con el
             formato RESERVA|<operacionId>. El ETag de la fila impide que dos
             operaciones tomen la misma bomba a la vez. La reserva se libera
             solo si sigue perteneciendo a la misma operacion. */
        function reservar(recurso, operacionId, usuario) {
            var partes = String(recurso).split(":");
            var tipo = partes[0], valor = partes.slice(1).join(":");
            if (tipo === "POS") {
                return getPosicion(valor).then(function (p) {
                    if (!p) throw new Error("Posición no encontrada: " + valor);
                    if (p.reservaOperacion && p.reservaOperacion !== operacionId) {
                        return { ok: false, operacion: p.reservaOperacion };
                    }
                    return actualizarItem(lista("estaciones"), p.id, {
                        ReservaOperacionId: operacionId
                    }, p.__etag || "*").then(function () { return { ok: true }; })
                        .catch(function (err) {
                            if (esConflictoEtag(err)) return { ok: false, operacion: "" };
                            throw err;
                        });
                });
            }
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            var marca = "RESERVA|" + operacionId;
            function tomarFila(a) {
                var v = txt(a.Version);
                if (/^RESERVA\|/i.test(v) && v !== marca) {
                    return { ok: false, operacion: v.split("|")[1] || "" };
                }
                return actualizarItem(l, a.id, { Version: marca }, a.__etag || "*")
                    .then(function () { return { ok: true }; })
                    .catch(function (err) {
                        if (esConflictoEtag(err)) return { ok: false, operacion: "" };
                        throw err;
                    });
            }
            return getAsignacion(valor).then(function (a) {
                if (a) return tomarFila(a);
                return crearItem(l, {
                    Title: valor, Bomba: valor,
                    PosicionClave: "", MovimientoVigenteId: "", Version: marca
                }).then(function (nuevo) {
                    if (!nuevo.Id) return { ok: false, operacion: "" };
                    return getListItemsResiliente(l, ["Id", "Title", "Bomba", "Version"])
                        .then(function (filas) {
                            var mismas = (filas || []).filter(function (x) {
                                return txt(x.Bomba) === valor || txt(x.Title) === valor;
                            }).sort(function (x, y) { return idDe(x) - idDe(y); });
                            if (mismas.length && idDe(mismas[0]) !== Number(nuevo.Id)) {
                                return eliminarItem(l, nuevo.Id).then(function () {
                                    var v = txt(mismas[0].Version);
                                    return {
                                        ok: false,
                                        operacion: /^RESERVA\|/i.test(v) ? (v.split("|")[1] || "") : ""
                                    };
                                });
                            }
                            return { ok: true };
                        });
                });
            });
        }

        function liberar(recurso, operacionId) {
            var partes = String(recurso).split(":");
            var tipo = partes[0], valor = partes.slice(1).join(":");
            if (tipo === "POS") {
                return getPosicion(valor).then(function (p) {
                    if (!p || p.reservaOperacion !== operacionId) return { ok: true };
                    return actualizarItem(lista("estaciones"), p.id, { ReservaOperacionId: "" },
                        p.__etag || "*").then(function () { return { ok: true }; })
                        .catch(function () { return { ok: true }; });
                });
            }
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            var marca = "RESERVA|" + operacionId;
            return getAsignacion(valor).then(function (a) {
                if (!a || txt(a.Version) !== marca) return { ok: true };
                return actualizarItem(l, a.id, { Version: "" }, a.__etag || "*")
                    .then(function () { return { ok: true }; })
                    .catch(function () { return { ok: true }; });
            });
        }

        /* ---------- DETALLE DE UN REGISTRO DE INTENTO ----------
           `BomMovimientosIntentos.Detalle` es Text(255) en SharePoint. Un
           objeto (por ejemplo la fila cruda de una posicion, con su
           `__metadata`) serializa a 300-700 caracteres y SharePoint lo
           rechaza con HTTP 500 "Valor de texto no valido".

           `compactarDetalleIntentos` deja el detalle en 240 caracteres:
             - quita `__metadata` (uri firmada, etag, id interno)
             - quita cadenas absurdamente largas
             - recorta y marca el recorte
           Es idempotente: si ya es un texto corto, lo devuelve igual. */
        function compactarDetalleIntentos(v) {
            var MAX = 240;
            var MARCA = "...[recortado]";
            /* Quita las claves `__metadata`, `__deferred`, etc. de un objeto
               y conserva solo valores primitivos: el JSON que resulta es
               corto e identifica la fila (clave, bomba, estado). */
            function limpiar(o) {
                var out = {};
                Object.keys(o || {}).forEach(function (k) {
                    if (/^__/.test(k)) return;
                    var val = o[k];
                    if (val != null && typeof val === "object") return;
                    out[k] = val;
                });
                return out;
            }
            function texto(x) {
                if (x == null) return "";
                if (typeof x === "object") {
                    try { return JSON.stringify(limpiar(x)); } catch (e) { return String(x); }
                }
                var s = String(x);
                /* El flujo real llega YA como texto JSON (`detallex` en
                   core.js). Si es JSON de una fila de SharePoint, se limpia
                   igual: sin `__metadata` ni uris firmadas. */
                if (/^[{[]/.test(s.trim())) {
                    try {
                        var j = JSON.parse(s);
                        if (j && typeof j === "object" && !Array.isArray(j)) {
                            s = JSON.stringify(limpiar(j));
                        }
                    } catch (e) { /* no era JSON: se deja tal cual */ }
                }
                return s;
            }
            var t = texto(v).replace(/\s+/g, " ").trim();
            if (t.length <= MAX) return t;
            return t.slice(0, MAX - MARCA.length) + MARCA;
        }

        function registrarIntento(intento) {
            var l = lista("movimientosIntentos") || "BomMovimientosIntentos";
            return crearItem(l, {
                Title: intento.operacionId + "-" + (intento.secuencia || 0) + "-" + (intento.accion || "OK"),
                OperacionId: intento.operacionId,
                Secuencia: String(intento.secuencia || 0),
                Accion: intento.accion || "",
                Resultado: intento.resultado || "",
                /* `Detalle` es Text(255): se acota SIEMPRE antes de enviar.
                   Ninguna ruta puede volver a mandar un JSON de 355
                   caracteres a esta columna. */
                Detalle: compactarDetalleIntentos(intento.detalle || ""),
                Usuario: intento.usuario || "",
                FechaHora: intento.fechaHora || new Date().toISOString()
            });
        }

        function commitirOperacion(args) {
            var op = args.operacion, plan = args.plan;
            return aplicarCambios(op, plan);
        }

        function estadoVacante() {
            /* `vacante` no es un valor del Choice BomEstaciones.Estado.
               Escribirlo produciria HTTP 400. La posicion vacante se
               representa con BombaInstalada vacia y Estado vacio (choice
               admite vacio), nunca Down. */
            return "";
        }

        function aplicarCambios(op, plan) {
            /* `actualizarItem` espera la CLAVE de configuracion de la lista
               (no su nombre): "estaciones" -> CONFIG.sharePoint.lists.estaciones.
               Pasar el nombre de la lista producia una URL vacia y el
               movimiento no se guardaba. */
            /* `est` es el NOMBRE real de la lista (lo que devuelve `lista()`),
               no la clave de configuracion: `actualizarItem` ya no traduce y
               lo usa para armar la URL y el tipo del item. */
            var est = lista("estaciones") || "BomEstaciones";
            var asi = lista("asignacionesBombas") || "BomAsignacionesBombas";
            var posOrigen = plan.posOrigen || {};
            var posDestino = plan.posDestino || {};
            var retiradaClave = op.posicionRetiradaDestino || plan.posRetiradaDestinoClave || "";
            var vacante = estadoVacante();
            var tareas = [];

            function liberarOrigen(extraCondicion) {
                if (!posOrigen.id) return;
                tareas.push(actualizarItem(est, posOrigen.id, Object.assign({
                    BombaInstalada: "", Estado: vacante
                }, extraCondicion || {})));
            }
            function ocuparDestino(pos, bombaInstalada, estadoNuevo) {
                if (!pos || !pos.id) return;
                tareas.push(actualizarItem(est, pos.id, {
                    BombaInstalada: bombaInstalada, Estado: estadoNuevo || "en proceso"
                }));
            }

            if (op.tipoOperacion === "Desmontaje") {
                liberarOrigen();
                tareas.push(guardarAsignacion(op.bombaRetirada || posOrigen.bombaInstalada, {
                    PosicionClave: "", EstacionBombeo: posOrigen.estacionBombeo || "",
                    CondicionActual: op.condicionRetiro || "",
                    DestinoTipo: op.destinoTipo || "",
                    DestinoDetalle: op.destinoDetalle || op.destinoEstacion || "",
                    MovimientoVigenteId: op.id
                }, op.id));
                if (retiradaClave && posDestino && posDestino.id) {
                    tareas.push(actualizarItem(est, posDestino.id, {
                        BombaInstalada: op.bombaRetirada, Estado: "en proceso"
                    }));
                    tareas.push(guardarAsignacion(op.bombaRetirada, {
                        PosicionClave: retiradaClave,
                        EstacionBombeo: posDestino.estacionBombeo || "",
                        CondicionActual: op.condicionEntrante || op.condicionRetiro || "",
                        DestinoTipo: "", DestinoDetalle: "",
                        MovimientoVigenteId: op.id
                    }, op.id));
                }
            } else if (op.tipoOperacion === "Traslado") {
                if (!op.origenExterno && posOrigen.id) liberarOrigen();
                ocuparDestino(posDestino, op.bombaInstalada);
                tareas.push(guardarAsignacion(op.bombaInstalada, {
                    PosicionClave: posDestino.clavePosicion || posDestino.titulo,
                    EstacionBombeo: posDestino.estacionBombeo || "",
                    CondicionActual: op.condicionEntrante || "Operativa",
                    DestinoTipo: "", DestinoDetalle: "",
                    MovimientoVigenteId: op.id
                }, op.id));
                if (txt(op.bombaRetiradaDestino)) {
                    tareas.push(guardarAsignacion(op.bombaRetiradaDestino, {
                        PosicionClave: "",
                        EstacionBombeo: posDestino.estacionBombeo || "",
                        CondicionActual: op.condicionRetiro || "",
                        DestinoTipo: op.destinoTipo || "",
                        DestinoDetalle: op.destinoDetalle || op.destinoEstacion || "",
                        MovimientoVigenteId: op.id
                    }, op.id));
                }
            } else {
                /* Montaje / Incorporacion / Reemplazo: entra en la posicion
                   seleccionada. Si la retirada se envia a otra posicion
                   confirmada, esa posicion se ocupa con la retirada. */
                if (plan.posOrigenEntrante && plan.posOrigenEntrante.id
                    && !plan.origenEntranteExterno) {
                    tareas.push(actualizarItem(est, plan.posOrigenEntrante.id, {
                        BombaInstalada: "", Estado: vacante
                    }));
                }
                /* REGLA v16.46: en un REEMPLAZO la entrante queda OPERATIVA.
                   Se escribe "operativo", que es el valor REAL del Choice
                   BomEstaciones.Estado; "disponible" NO existe en ese
                   catalogo (es vocabulario de linea) y dejaba la posicion
                   con un estado que la app mostraba como «Sin estado».
                   En un montaje sigue "en proceso" porque requiere el
                   comisionamiento de siempre. */
                ocuparDestino(posOrigen, op.bombaInstalada,
                    op.tipoOperacion === "Reemplazo" ? "operativo" : "en proceso");
                if (op.bombaRetirada) {
                    tareas.push(guardarAsignacion(op.bombaRetirada, {
                        PosicionClave: retiradaClave || "",
                        EstacionBombeo: retiradaClave && posDestino
                            ? (posDestino.estacionBombeo || "")
                            : (posOrigen.estacionBombeo || ""),
                        CondicionActual: op.condicionRetiro || "",
                        DestinoTipo: retiradaClave ? "" : (op.destinoTipo || ""),
                        DestinoDetalle: retiradaClave ? "" : (op.destinoDetalle || op.destinoEstacion || ""),
                        MovimientoVigenteId: op.id
                    }, op.id));
                }
                tareas.push(guardarAsignacion(op.bombaInstalada, {
                    PosicionClave: posOrigen.clavePosicion || posOrigen.titulo,
                    EstacionBombeo: posOrigen.estacionBombeo || "",
                    CondicionActual: op.condicionEntrante || "Operativa",
                    DestinoTipo: "", DestinoDetalle: "",
                    MovimientoVigenteId: op.id
                }, op.id));
                if (retiradaClave && posDestino && posDestino.id) {
                    tareas.push(actualizarItem(est, posDestino.id, {
                        BombaInstalada: op.bombaRetirada, Estado: "en proceso"
                    }));
                }
            }
            return secuencial(tareas).then(function () { return { ok: true }; });
        }

        function secuencial(tareas) {
            return tareas.reduce(function (p, t) {
                return p.then(function () { return t; });
            }, Promise.resolve());
        }

        /* Detalle COMPACTO para la verificacion: en vez de la fila cruda
           (con `__metadata`, que rompe la columna Text(255) de los
           intentos), se resume a lo que importa: clave, bomba y estado. */
        function resumirDetalleVerificacion(f) {
            if (!f) return "";
            return {
                clave: txt(f.ClavePosicion || f.clavePosicion),
                bomba: txt(f.BombaInstalada || f.bombaInstalada),
                estado: txt(f.Estado || f.estado)
            };
        }

        function verificarOperacion(args) {
            var op = args.operacion, plan = args.plan || {};
            var est = lista("estaciones");
            return getListItemsResiliente(est, ["Title", "ClavePosicion", "BombaInstalada", "Estado"])
                .then(function (filas) {
                    function porClave(c) {
                        c = txt(c);
                        return (filas || []).filter(function (x) {
                            return txt(x.ClavePosicion) === c;
                        })[0];
                    }
                    function validarRetirada() {
                        if (!txt(op.bombaRetirada)) return Promise.resolve(true);
                        return getAsignacion(op.bombaRetirada).then(function (a) {
                            if (!a) return true;
                            return !txt(a.PosicionClave);
                        });
                    }
                    function validarInstalada() {
                        if (!txt(op.bombaInstalada)) return Promise.resolve(true);
                        return getAsignacion(op.bombaInstalada).then(function (a) {
                            return !!a && !!txt(a.PosicionClave);
                        });
                    }
                    var retiradaClave = op.posicionRetiradaDestino || plan.posRetiradaDestinoClave || "";
                    var verificado = false, detalle = null;
                    if (op.tipoOperacion === "Desmontaje") {
                        var p = porClave(op.posicionClave);
                        verificado = !!p && txt(p.BombaInstalada) === "";
                        detalle = resumirDetalleVerificacion(p);
                        if (retiradaClave) {
                            var pr = porClave(retiradaClave);
                            verificado = verificado && !!pr && txt(pr.BombaInstalada) === op.bombaRetirada;
                            detalle = { origen: resumirDetalleVerificacion(p), destino: resumirDetalleVerificacion(pr) };
                        }
                    } else if (op.tipoOperacion === "Traslado") {
                        var po = porClave(op.posicionOrigenClave);
                        var pd = porClave(op.posicionDestinoClave);
                        verificado = !!pd && txt(pd.BombaInstalada) === op.bombaInstalada
                            && (op.origenExterno || (!!po && txt(po.BombaInstalada) === ""));
                        detalle = { po: resumirDetalleVerificacion(po), pd: resumirDetalleVerificacion(pd) };
                    } else {
                        var px = porClave(op.posicionClave);
                        verificado = !!px && txt(px.BombaInstalada) === op.bombaInstalada;
                        detalle = resumirDetalleVerificacion(px);
                        if (retiradaClave) {
                            var p2 = porClave(retiradaClave);
                            verificado = verificado && !!p2 && txt(p2.BombaInstalada) === op.bombaRetirada;
                            detalle = { origen: resumirDetalleVerificacion(px), destino: resumirDetalleVerificacion(p2) };
                        }
                    }
                    if (plan.posOrigenEntrante && !plan.origenEntranteExterno
                        && txt(plan.origenEntranteClave)) {
                        var poe = porClave(plan.origenEntranteClave);
                        verificado = verificado && !!poe && txt(poe.BombaInstalada) === "";
                        detalle = { origen: detalle, origenEntrante: resumirDetalleVerificacion(poe) };
                    }
                    if (!verificado) return { ok: false, detalle: detalle };
                    return validarRetirada().then(function (okRet) {
                        return validarInstalada().then(function (okIns) {
                            return { ok: okRet && okIns, detalle: detalle };
                        });
                    });
                });
        }

        /* Reserva persistente de notificacion: se registra en BomAlertasEnviadas
           con clave MOV-{operacionId} ANTES de que un flujo externo envie; el
           flujo de estados usa IDs numericos de BomBitacoraEstados, que no
           colisionan con el prefijo MOV-. No envia correo por si mismo. */
        function reservarNotificacionMovimiento(args) {
            var l = "BomAlertasEnviadas";
            var opId = txt(args && args.operacionId);
            if (!opId || !CONFIG) return Promise.resolve({ ok: false });
            var clave = "MOV-" + opId;
            return getListItemsResiliente(l, ["Title", "Resultado", "EnviadoEl", "Destinatario", "Asunto"])
                .then(function (filas) {
                    if ((filas || []).some(function (f) { return txt(f.Title) === clave; })) {
                        return { ok: true, yaReservada: true, clave: clave };
                    }
                    var mov = (args && args.movimiento) || {};
                    var dest = (CONFIG.montaje && CONFIG.montaje.destinatarioCorreo)
                        || (CONFIG.sharePoint && CONFIG.sharePoint.montaje
                            && CONFIG.sharePoint.montaje.destinatarioCorreo) || "";
                    var asunto = "Movimiento de bomba | " + (mov.Title || opId) + " | "
                        + (mov.tipoOperacion || "") + " | " + (mov.bombaRetirada ? "sale " + mov.bombaRetirada + " " : "")
                        + (mov.bombaInstalada ? "entra " + mov.bombaInstalada : "");
                    /* Enlace al detalle REAL en la app: el correo lleva a la
                       ficha del movimiento, no a una pagina generica. */
                    var base = (CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.siteUrl) || "";
                    var enlace = base
                        ? base.replace(/\/+$/, "") + "/SiteAssets/SitePages/energia-intranet/pages/Registro-Diario.aspx?modo=estado&movimiento="
                            + encodeURIComponent(opId) + (mov.bombaInstalada || mov.bombaRetirada ? "&bomba=" + encodeURIComponent(mov.bombaInstalada || mov.bombaRetirada) : "")
                        : "";
                    if (enlace) asunto = asunto + " | " + enlace;
                    return crearItem(l, {
                        Title: clave,
                        EnviadoEl: new Date().toISOString(),
                        Resultado: "Pendiente",
                        Destinatario: dest,
                        Asunto: asunto
                    }).then(function (r) { return { ok: true, clave: clave, Id: r.Id }; });
                }).catch(function (err) {
                    return { ok: false, error: (err && err.message) || String(err) };
                });
        }

        /* Alta o actualizacion de la fila de asignacion vigente de una
           bomba. Si la fila está reservada por OTRA operacion, se aborta:
           el conflicto se detecta ANTES de escribir nada. */
        function guardarAsignacion(bomba, datos, operacionId) {
            /* Clave de configuracion (no nombre): la usan crearItem y
               actualizarItem para armar la URL y el tipo del item. */
            var l = lista("asignacionesBombas") || "BomAsignacionesBombas";
            return getAsignacion(bomba).then(function (a) {
                var marca = "RESERVA|" + txt(operacionId);
                if (a && /RESERVA\|/i.test(txt(a.Version)) && txt(a.Version) !== marca) {
                    var e = new Error("La bomba " + bomba + " está reservada por la operación "
                        + (txt(a.Version).split("|")[1] || "") + ". No se aplico el movimiento.");
                    e.codigo = "CONFLICTO";
                    throw e;
                }
                var cuerpo = Object.assign({
                    Title: bomba, Bomba: bomba, Version: "",
                    FechaEfectiva: new Date().toISOString()
                }, datos);
                if (a && a.id) {
                    var cambios = Object.assign({}, cuerpo);
                    delete cambios.Title;
                    return actualizarItem(l, a.id, cambios);
                }
                return crearItem(l, cuerpo);
            });
        }

        /* Bandera de despliegue. Si BomConfig tiene ControlMontajeActivo, ese
           valor decide; si la columna no existe (esquema autorizado sin ella),
           manda CONFIG.montaje.activo. El modulo solo se considera activo si
           ademas las listas y columnas de movimientos existen realmente. */
        function leerBanderaActiva() {
            var l = "BomConfig";
            var clave = (CONFIG.montaje && CONFIG.montaje.claveConfig) || "ControlMontajeActivo";
            var cfg = configMontaje();
            return leerCamposLista("config").then(function (set) {
                if (!set || !set[clave]) return cfg.activo === true;
                return getListItemsResiliente(l, ["Title", clave]).then(function (filas) {
                    var f = (filas || [])[0] || {};
                    return String(f[clave] || "").toLowerCase() === "si";
                });
            }).catch(function () { return cfg.activo === true; });
        }

        function configMontaje() {
            return CONFIG.montaje || (CONFIG.sharePoint && CONFIG.sharePoint.montaje) || {};
        }

        var esquemaMontaje = null;
        function verificarEsquemaMontaje() {
            if (esquemaMontaje === true) return Promise.resolve(true);
            return Promise.all([
                leerCamposLista("estaciones"),
                leerCamposLista("asignacionesBombas"),
                leerCamposLista("movimientosBombas"),
                leerCamposLista("movimientosIntentos")
            ]).then(function (sets) {
                if (sets.some(function (s) { return !s; })) return false;
                var est = sets[0], asi = sets[1], mov = sets[2], intent = sets[3];
                var ok = ["ClavePosicion", "EstacionBombeo", "BombaInstalada", "ReservaOperacionId"]
                    .every(function (c) { return !!est[c]; })
                    && ["Title", "Bomba", "PosicionClave", "Version", "MovimientoVigenteId",
                        "CondicionActual", "DestinoTipo", "DestinoDetalle"]
                        .every(function (c) { return !!asi[c] || c === "Title"; })
                    && ["Title", "ClaveIdempotencia", "Resultado", "TipoOperacion",
                        "PosicionClave", "BombaRetirada", "BombaInstalada", "AsignacionAntes",
                        "AsignacionDespues", "Observaciones"]
                        .every(function (c) { return !!mov[c]; })
                    && ["OperacionId", "Secuencia", "Accion", "Resultado"]
                        .every(function (c) { return !!intent[c]; });
                if (ok) esquemaMontaje = true;
                return ok;
            }).catch(function () { return false; });
        }

        function moduloActivo() {
            if (configMontaje().activo !== true) return Promise.resolve(false);
            return leerBanderaActiva().then(function (activa) {
                if (!activa) return false;
                return verificarEsquemaMontaje();
            });
        }

        function revalidarAntesDeEscribir(ctx) {
            return Promise.resolve().then(function () {
                if (configMontaje().activo !== true) return false;
                return moduloActivo().then(function (activa) {
                    if (!activa) return false;
                    if (deps.permisosFrescos) {
                        return Promise.resolve(deps.permisosFrescos()).then(function (p) {
                            return !!(p && p.puedeGestionarMontajeYDesmontaje === true
                                && p.escrituraGlobal !== false && !p.soloVista);
                        });
                    }
                    return true;
                });
            });
        }

        return {
            moduloActivo: moduloActivo,
            listarPosiciones: listarPosiciones,
            listarPosicionesTodas: listarPosicionesTodas,
            listarMaestros: listarMaestros,
            listarLineas: listarLineas,
            listarMovimientos: listarMovimientos,
            listarIntentos: listarIntentos,
            revalidarAntesDeEscribir: revalidarAntesDeEscribir,
            leerBanderaActiva: leerBanderaActiva,
            getMaster: getMaster,
            getPosicion: getPosicion,
            getAsignacion: getAsignacion,
            getMovimiento: getMovimiento,
            getMovimientoPorClave: getMovimientoPorClave,
            consultarReserva: consultarReserva,
            crearMovimiento: crearMovimiento,
            actualizarMovimiento: actualizarMovimiento,
            listarAsignaciones: listarAsignaciones,
            reservar: reservar,
            liberar: liberar,
            registrarIntento: registrarIntento,
            commitirOperacion: commitirOperacion,
            reanudarCommit: function (args) { return commitirOperacion(args); },
            verificarOperacion: verificarOperacion,
            compactarDetalleIntentos: compactarDetalleIntentos,
            resumirDetalleVerificacion: resumirDetalleVerificacion,
            reservarNotificacionMovimiento: reservarNotificacionMovimiento
        };
    }

    root.MontajeRepo = { crear: crear };
    if (typeof module !== "undefined" && module.exports) module.exports = root.MontajeRepo;
})(typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : this));
