/* ============================================================================
   SITUACIÓN DEL EQUIPO — resolvedor único (v17.57)
   ----------------------------------------------------------------------------
   Una sola lectura, sin caché al confirmar, que clasifica a una bomba en una
   de estas situaciones y NO confunde conceptos:

     · montada       → ocupa una PosicionClave en BomEstaciones (montaje vigente)
     · libre_ubicada → no ocupa posición; tiene ubicación física confirmada
     · libre_sin_ub  → no ocupa posición y la ausencia está comprobada
     · conflicto     → dos fuentes se contradicen
     · fallo         → lectura incompleta / error de red / sin permisos
     · pendiente     → hay una operación no terminada sobre ese equipo

   FUENTES (todas se leen paginadas; SharePoint es la verdad):
     BomActivos               identidad, tipo, compatibilidad
     BomEstaciones            BombaInstalada, ClavePosicion, Tajo, LineaId, Nivel
     BomAsignacionesBombas    PosicionClave, EstacionBombeo, DestinoTipo,
                              DestinoDetalle, CondicionActual, MovimientoVigenteId
     BomMovimientosBombas     último evento aplicable, Resultado y reservas

   REGLAS DE ORO
     · «Sin ubicación» exige que la ausencia esté comprobada en TODAS las
       fuentes. Un error de red, falta de permiso o catálogo parcial NUNCA
       se convierte en asignación inicial.
     · Si dos fuentes discrepan, se devuelve `conflicto` y se bloquean las
       escrituras sobre ese equipo. No se corrige nada automáticamente.
     · Una bomba montada no se retira cambiando sólo su ubicación.
   ============================================================================ */
(function (root) {
    "use strict";

    function txt(v) { return String(v == null ? "" : v).trim(); }
    function cmp(s) {
        var t = txt(s);
        if (t.normalize) {
            t = t.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        }
        return t.toUpperCase().replace(/\s+/g, " ").trim();
    }
    /* El código se compara como TEXTO COMPLETO: nunca por los 3 dígitos
       finales ni por prefijos. */
    function claveBomba(v) { return cmp(v); }
    function api() { return root.SPApi || {}; }
    function listas() { return ((root.CONFIG || {}).sharePoint || {}).lists || {}; }

    var COL_ACTIVOS = ["Id", "Title", "Bomba", "Estacion", "Linea", "Posicion", "Ubicacion",
        "Referencia", "EstadoBomba", "ModeloBomba", "Motor", "TipoMotor", "Activo",
        "TieneEstacion", "Flota", "ClaseEstacion", "DescripcionEstacion", "FechaMovimiento",
        "UltimaAccion", "LineaUltimoMovimiento", "PosicionUltimoMovimiento"];
    var COL_ESTACIONES = ["Id", "Title", "Nombre", "ClavePosicion", "EstacionBombeo",
        "BombaInstalada", "Tajo", "LineaId", "Nivel", "Estado", "TipoEstacion", "Equipo",
        "ReservaOperacionId"];
    var COL_ASIG = ["Id", "Title", "Bomba", "PosicionClave", "EstacionBombeo", "CondicionActual",
        "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "FechaEfectiva", "Version"];
    var COL_MOV = ["Id", "Title", "ClaveIdempotencia", "TipoOperacion", "PosicionClave",
        "PosicionOrigenClave", "PosicionDestinoClave", "BombaInstalada", "BombaRetirada",
        "CondicionRetiro", "DestinoTipo", "DestinoDetalle", "DestinoEstacion", "Tajo",
        "LineaId", "Nivel", "EstacionBombeo", "UsuarioResponsable", "Resultado",
        "DetalleResultado", "FechaEfectiva", "FechaRegistro", "Observaciones"];

    /* ---------- Clasificación de la bomba maestra -------------------------
       Los 19 activos con TieneEstacion=false traen en `Bomba` un estado
       («DO»/«DI») y el código real en `Referencia` o en `Title`. */
    function esCodigoTexto(v) {
        var t = txt(v);
        return !!t && /^[A-Z0-9][A-Z0-9\-\.]*$/i.test(t) && /\d/.test(t);
    }
    function codigoDeActivo(f) {
        var tieneEst = f.TieneEstacion !== false;
        var nombreBomba = txt(f.Bomba);
        var refCodigo = txt(f.Referencia);
        var tituloCodigo = txt(f.Title).replace(/^BOMBA-/i, "");
        var esEstado = /^(DO|DI|N\/A|)$/i.test(nombreBomba);
        if (tieneEst) return nombreBomba || tituloCodigo;
        if (esCodigoTexto(refCodigo)) return refCodigo;
        if (esCodigoTexto(tituloCodigo)) return tituloCodigo;
        return esEstado ? "" : nombreBomba;
    }

    function normalizarActivo(f) {
        var tieneEst = f.TieneEstacion !== false;
        var cod = codigoDeActivo(f);
        return {
            id: Number(f.Id) || 0,
            codigo: cod,
            titulo: txt(f.Title),
            estacion: txt(f.Estacion),
            linea: txt(f.Linea),
            posicion: txt(f.Posicion),
            ubicacion: txt(f.Ubicacion),
            referencia: tieneEst ? txt(f.Referencia) : (esCodigoTexto(f.Referencia) ? "" : txt(f.Referencia)),
            estadoBomba: txt(f.EstadoBomba),
            modelo: txt(f.ModeloBomba),
            motor: txt(f.Motor),
            tipoMotor: txt(f.TipoMotor),
            tieneEstacion: tieneEst,
            flota: txt(f.Flota),
            claseEstacion: txt(f.ClaseEstacion),
            descripcion: txt(f.DescripcionEstacion),
            fechaMovimiento: txt(f.FechaMovimiento),
            ultimaAccion: txt(f.UltimaAccion),
            lineaUltimoMov: txt(f.LineaUltimoMovimiento),
            posicionUltimoMov: txt(f.PosicionUltimoMovimiento)
        };
    }

    function normalizarEstacion(f) {
        return {
            id: Number(f.Id) || 0,
            titulo: txt(f.Title),
            nombre: txt(f.Nombre) || txt(f.Title),
            clavePosicion: txt(f.ClavePosicion),
            estacionBombeo: txt(f.EstacionBombeo),
            bombaInstalada: txt(f.BombaInstalada),
            equipo: txt(f.Equipo),
            tajo: txt(f.Tajo),
            lineaId: txt(f.LineaId),
            nivel: txt(f.Nivel),
            estado: txt(f.Estado),
            tipoEstacion: txt(f.TipoEstacion),
            reservaOperacion: txt(f.ReservaOperacionId)
        };
    }

    function normalizarAsignacion(f) {
        return {
            id: Number(f.Id) || 0,
            bomba: txt(f.Bomba) || txt(f.Title),
            posicionClave: txt(f.PosicionClave),
            estacionBombeo: txt(f.EstacionBombeo),
            condicion: txt(f.CondicionActual),
            destinoTipo: txt(f.DestinoTipo),
            destinoDetalle: txt(f.DestinoDetalle),
            movimientoVigente: txt(f.MovimientoVigenteId),
            fechaEfectiva: txt(f.FechaEfectiva),
            etag: txt(f.__etag || (f.__metadata && f.__metadata.etag)),
            version: txt(f.Version)
        };
    }

    /* ---------- Lectura completa (sin caché al confirmar) ---------------- */
    function leerTodo(opciones) {
        var o = opciones || {};
        var L = listas();
        var peticiones = [
            api().getListItemsResiliente(L.activos || "BomActivos", COL_ACTIVOS),
            api().getListItemsResiliente(L.estaciones || "BomEstaciones", COL_ESTACIONES),
            api().getListItemsResiliente(L.asignacionesBombas || "BomAsignacionesBombas", COL_ASIG)
        ];
        if (o.incluirMovimientos !== false) {
            peticiones.push(api().getListItemsResiliente(
                L.movimientosBombas || "BomMovimientosBombas", COL_MOV));
        }
        return Promise.all(peticiones).then(function (r) {
            return {
                activos: (r[0] || []).map(normalizarActivo),
                estaciones: (r[1] || []).map(normalizarEstacion),
                asignaciones: (r[2] || []).map(normalizarAsignacion),
                movimientos: (r[3] || []),
                lecturaCompleta: true
            };
        }).catch(function (err) {
            return {
                activos: [], estaciones: [], asignaciones: [], movimientos: [],
                lecturaCompleta: false,
                errorLectura: String((err && err.message) || err)
            };
        });
    }

    /* ---------- Clasificación -------------------------------------------------
       Devuelve { situacion, hayMontaje, posicion, maestro, asignacion,
                  ubicacionTexto, detalle, conflicto:{...}, pendiente:{...} }     */
    /* Regla de identidad de una fila de BomEstaciones, idéntica a la que usa
       Registro Diario (`bombaDeFilaEstacion`):
         · fila MIGRADA (con ClavePosicion) → BombaInstalada
         · fila LEGACY  (sin ClavePosicion) → Title o Equipo            */
    function bombaDeFila(p) {
        if (txt(p.clavePosicion)) return txt(p.bombaInstalada);
        return txt(p.titulo) || txt(p.equipo);
    }
    function codigoDeFila(p) {
        var v = bombaDeFila(p);
        /* «B1-5000304» y «5000304» son el mismo equipo; «1» o «2» no son un
           código de bomba válido y se descartan. */
        var m = v.match(/(\d{6,7}(?:-\d+)?)/);
        return m ? m[1] : v;
    }

    function clasificar(codigo, datos) {
        var d = datos || {};
        var k = claveBomba(codigo);
        var maestro = (d.activos || []).filter(function (a) { return claveBomba(a.codigo) === k; })[0] || null;

        /* 1) Montaje confirmado: BombaInstalada en una fila migrada. */
        var puestas = (d.estaciones || []).filter(function (p) {
            return claveBomba(p.bombaInstalada) === k;
        });
        /* 2) Vínculo legacy: fila sin migrar cuya identidad apunta a la bomba.
              No es un montaje válido (no hay ClavePosicion), pero tampoco se
              puede ignorar: significa que la estación la sigue teniendo
              asociada. Se marca como conflicto a conciliar. */
        var legacy = (d.estaciones || []).filter(function (p) {
            if (txt(p.clavePosicion)) return false;
            if (puestas.indexOf(p) !== -1) return false;
            return claveBomba(codigoDeFila(p)) === k;
        });
        /* Asignación vigente (una fila por bomba). Se ignoran las reservas. */
        var asig = (d.asignaciones || []).filter(function (a) {
            return claveBomba(a.bomba) === k && !/^RESERVA\|/i.test(txt(a.version));
        })[0] || null;

        var posicionesConClave = puestas.filter(function (p) { return txt(p.clavePosicion); });
        var posicion = posicionesConClave[0] || puestas[0] || null;

        /* Asignación que apunta a una posición (montaje declarado). */
        var asigPos = asig ? txt(asig.posicionClave) : "";
        var asigTaller = asig && !asigPos && (txt(asig.destinoTipo) || txt(asig.destinoDetalle));

        /* Operaciones del equipo que NO están en Completado (ni Cancelado).
           «Pendiente» viene del campo Text Resultado: incluye las creadas por
           el formulario anterior (MOVUI-…) que nunca se cerraron. */
        var movEquipo = (d.movimientos || []).filter(function (m) {
            return claveBomba(m.BombaInstalada) === k || claveBomba(m.BombaRetirada) === k;
        });
        var pendiente = movEquipo.filter(function (m) {
            var r = cmp(m.Resultado);
            if (r === "COMPLETADO" || r === "CANCELADO") return false;
            return !!r;
        })[0] || null;

        /* Último movimiento CONFIRMADO: el Completado más reciente. */
        var confirmados = movEquipo.filter(function (m) {
            return cmp(m.Resultado) === "COMPLETADO";
        });
        confirmados.sort(function (a, b) {
            var fa = txt(a.FechaEfectiva || a.FechaRegistro);
            var fb = txt(b.FechaEfectiva || b.FechaRegistro);
            return fb.localeCompare(fa);
        });
        var ultimoConfirmado = confirmados[0] || null;

        var conflicto = null;

        /* 0) Fila legacy (sin ClavePosicion) que identifica a esta bomba.
              No se puede tratar como «sin ubicación» ni como montaje válido:
              es una inconsistencia que hay que conciliar. */
        if (legacy.length && !posicion) {
            conflicto = {
                codigo: "FILA_LEGACY_SIN_CLAVE",
                titulo: "La estación figura asociada a esta bomba pero la fila no está migrada",
                detalle: "BomEstaciones Id " + legacy[0].id
                    + " («" + (legacy[0].nombre || legacy[0].titulo) + "», "
                    + [legacy[0].tajo, legacy[0].lineaId, legacy[0].nivel].filter(Boolean).join(" · ")
                    + ") no tiene ClavePosicion. BombaInstalada está vacía. "
                    + "Sin migración no se puede conciliar ni escribir."
            };
        }

        /* 1) Dos posiciones reclaman la misma bomba instalada. */
        if (!conflicto && posicionesConClave.length > 1) {
            conflicto = {
                codigo: "DOS_POSICIONES",
                titulo: "La bomba figura instalada en dos posiciones",
                detalle: posicionesConClave.map(function (p) {
                    return txt(p.clavePosicion) + " (" + [p.tajo, p.lineaId, p.nivel].filter(Boolean).join(" · ") + ")";
                }).join("  |  ")
            };
        }

        /* 2) BomEstaciones dice instalada en A y la asignación apunta a B. */
        if (!conflicto && posicion && asigPos && claveBomba(asigPos) !== claveBomba(posicion.clavePosicion)) {
            conflicto = {
                codigo: "ASIGNACION_NO_COINCIDE",
                titulo: "La estación y la asignación no coinciden",
                detalle: "BomEstaciones.BombaInstalada = " + (txt(posicion.clavePosicion) || "(sin clave)")
                    + "  ·  BomAsignacionesBombas.PosicionClave = " + asigPos
            };
        }

        /* 3) La asignación declara posición, pero BomEstaciones no la tiene
              como instalada (posición inexistente o vacía). */
        if (!conflicto && asigPos && !posicion) {
            var filaAsig = (d.estaciones || []).filter(function (p) {
                return claveBomba(p.clavePosicion) === claveBomba(asigPos);
            })[0] || null;
            if (!filaAsig) {
                conflicto = {
                    codigo: "POSICION_INEXISTENTE",
                    titulo: "La asignación apunta a una posición que no existe",
                    detalle: "BomAsignacionesBombas.PosicionClave = " + asigPos
                        + " no está en BomEstaciones."
                };
            } else if (claveBomba(filaAsig.bombaInstalada) !== k) {
                conflicto = {
                    codigo: "POSICION_OCUPADA_POR_OTRA",
                    titulo: "La posición asignada está ocupada por otra bomba",
                    detalle: "Posición " + asigPos + " → BombaInstalada = "
                        + (txt(filaAsig.bombaInstalada) || "(vacía)")
                };
            }
        }

        /* 4) BomEstaciones la reporta instalada pero la asignación dice taller
              o bodega (el caso 5000304: 2026-12-28). */
        /* 6) Fila legacy CON montaje real: la estación la reporta instalada en
              una fila migrada y además existe una fila sin migrar con su
              código antiguo. Se avisa porque al conciliar puede duplicarse. */
        if (!conflicto && legacy.length && posicion) {
            conflicto = {
                codigo: "FILA_LEGACY_DUPLICADA",
                titulo: "La bomba aparece montada y también en una fila sin migrar",
                detalle: "Montada en " + (txt(posicion.clavePosicion) || ("Id " + posicion.id))
                    + " y además en BomEstaciones Id " + legacy[0].id
                    + " («" + (legacy[0].nombre || legacy[0].titulo) + "», sin ClavePosicion)."
            };
        }

        /* 5-bis) El maestro ubica la bomba y la fila legacy también: se
              conserva el conflicto anterior como aviso único. */
        if (!conflicto && posicion && asigTaller) {
            conflicto = {
                codigo: "ESTACION_DICE_INSTALADA_ASIG_DICE_TALLER",
                titulo: "La estación la reporta instalada; la asignación dice otra ubicación",
                detalle: "BomEstaciones " + (txt(posicion.clavePosicion) || ("Id " + posicion.id))
                    + " (" + [posicion.tajo, posicion.lineaId, posicion.nivel].filter(Boolean).join(" · ") + ")"
                    + "  ·  BomAsignacionesBombas.DestinoTipo = " + txt(asig.destinoTipo)
                    + (txt(asig.destinoDetalle) ? " / " + txt(asig.destinoDetalle) : "")
            };
        }

        /* 5) El maestro dice taller/patio/bodega y BomEstaciones la da por
              instalada igualmente. */
        if (!conflicto && posicion && maestro
            && /TALLER|BODEGA|PATIO|RECONSTRUCC/i.test(txt(maestro.ubicacion))
            && !asig) {
            conflicto = {
                codigo: "MAESTRO_DICE_TALLER_ESTACION_LA_REPORTA",
                titulo: "El inventario maestro y la estación se contradicen",
                detalle: "BomActivos.Ubicacion = " + txt(maestro.ubicacion)
                    + (txt(maestro.referencia) ? " / " + txt(maestro.referencia) : "")
                    + "  ·  BomEstaciones.BombaInstalada = " + (txt(posicion.clavePosicion) || ("Id " + posicion.id))
            };
        }

        var hayMontaje = !!posicion && !conflicto;
        var situacion;
        if (!d.lecturaCompleta) situacion = "fallo";
        else if (conflicto) situacion = "conflicto";
        else if (hayMontaje) situacion = "montada";
        else if (asig && (asig.posicionClave || asig.destinoTipo || asig.destinoDetalle)) situacion = "libre_ubicada";
        else if (maestro && (txt(maestro.ubicacion) || txt(maestro.referencia))) situacion = "libre_ubicada";
        else situacion = "libre_sin_ubicacion";

        var ubicacionTexto = "";
        if (hayMontaje && posicion) {
            ubicacionTexto = [posicion.tajo, posicion.lineaId, posicion.nivel].filter(Boolean).join(" · ");
        } else if (asig && (asig.destinoDetalle || asig.destinoTipo)) {
            ubicacionTexto = asig.destinoDetalle || asig.destinoTipo;
        } else if (maestro) {
            ubicacionTexto = [maestro.ubicacion, maestro.referencia].filter(Boolean).join(" · ");
        }

        return {
            codigo: maestro ? maestro.codigo : txt(codigo),
            situacion: situacion,
            hayMontaje: hayMontaje,
            posicion: posicion,
            maestro: maestro,
            asignacion: asig,
            conflicto: conflicto,
            pendiente: pendiente,
            ultimoConfirmado: ultimoConfirmado,
            ubicacionTexto: ubicacionTexto,
            lecturaCompleta: !!d.lecturaCompleta,
            errorLectura: d.errorLectura || ""
        };
    }

    /* Resuelve un solo equipo con lectura fresca. */
    function resolver(codigo, opciones) {
        return leerTodo(opciones).then(function (datos) {
            var r = clasificar(codigo, datos);
            r.datos = datos;
            return r;
        });
    }

    /* ---------- Búsqueda sobre el inventario maestro ---------------------- */
    function buscar(texto, limite, opciones) {
        var q = cmp(texto);
        var tope = Number(limite) || 30;
        return leerTodo(Object.assign({ incluirMovimientos: false }, opciones || {})).then(function (datos) {
            var out = [];
            (datos.activos || []).forEach(function (a) {
                if (!a.codigo) return;
                var texto2 = cmp([a.codigo, a.titulo, a.modelo, a.ubicacion, a.referencia,
                    a.tipoMotor, a.estacion].join(" "));
                if (q && texto2.indexOf(q) === -1) return;
                var r = clasificar(a.codigo, datos);
                out.push({
                    codigo: a.codigo,
                    modelo: a.modelo,
                    tipoMotor: a.tipoMotor,
                    situacion: r.situacion,
                    ubicacionTexto: r.ubicacionTexto,
                    detalleConflicto: r.conflicto ? r.conflicto.titulo : "",
                    detalle: r.conflicto ? r.conflicto.detalle : "",
                    pendiente: !!r.pendiente
                });
            });
            out.sort(function (x, y) {
                if (q) {
                    var ex = cmp(x.codigo) === q ? 0 : 1;
                    var ey = cmp(y.codigo) === q ? 0 : 1;
                    if (ex !== ey) return ex - ey;
                }
                return cmp(x.codigo).localeCompare(cmp(y.codigo));
            });
            return { items: out.slice(0, tope), total: out.length, lecturaCompleta: datos.lecturaCompleta,
                errorLectura: datos.errorLectura || "", datos: datos };
        });
    }

    root.SituacionEquipo = {
        leerTodo: leerTodo,
        clasificar: clasificar,
        resolver: resolver,
        buscar: buscar,
        bombaDeFila: bombaDeFila,
        codigoDeFila: codigoDeFila,
        normalizarActivo: normalizarActivo,
        normalizarEstacion: normalizarEstacion,
        normalizarAsignacion: normalizarAsignacion,
        codigoDeActivo: codigoDeActivo,
        COL_ACTIVOS: COL_ACTIVOS,
        COL_ESTACIONES: COL_ESTACIONES,
        COL_ASIG: COL_ASIG,
        COL_MOV: COL_MOV
    };
})(typeof window !== "undefined" ? window : globalThis);
