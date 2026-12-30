/* ============================================================================
   PANEL DE ADMINISTRACIÓN DEL SISTEMA DE BOMBEO
   ----------------------------------------------------------------------------
   Tres pestañas, tal como se pidió:

     1. Acceso global  — interruptores LecturaGlobal / EscrituraGlobal.
     2. Roles y permisos — catálogo reutilizable. Se pueden crear roles NUEVOS
        además de los del sistema, y editar sus cuatro permisos.
     3. Usuarios — quién entra a la app y con qué rol.

   REGLA DE ORO: los permisos viven en el ROL, no en la persona. Cambiar el
   rol de alguien cambia todos sus permisos de una vez. Ver
   SPApi.getPermisosBombeo().

   Todo el archivo es aditivo: se carga solo en Registro-Diario.aspx y no
   toca ninguna otra vista de la Intranet.

   Seguridad: esta capa NO decide nada. Si alguien sin permiso llega aquí,
   SharePoint devuelve 403 al escribir en BomUsers / BomRoles / BomConfig y
   la interfaz muestra el error. La autoridad es siempre el servidor.
   ============================================================================ */

(function () {
    "use strict";

    var API = null;

    var ui = {
        abierto: false,
        pestana: "global",
        datos: null,
        cargando: false,
        rolEditando: null,      // { id, Title, ... } o null para rol nuevo
        usuarioEditando: null,
        busquedaPersonas: "",
        /* Catálogo de códigos: lista completa, filtros y borrador de edición. */
        codigos: null,
        codigosCargando: false,
        codigosFiltro: "",
        codigosTipo: "todos",
        codigosEstado: "todos",
        codigoEditando: null,
        /* Bombas: alta y accionamiento. `bombas` es null mientras no se haya
           leído; se recarga tras crear una bomba. */
        bombas: null,
        bombasCargando: false,
        bombasFiltro: ""
    };

    function $(sel, raiz) {
        return (raiz || document).querySelector(sel);
    }

    function esc(v) {
        return String(v == null ? "" : v)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }

    function toast(msg, tipo) {
        if (window.RegistroDiario && typeof window.RegistroDiario.toast === "function") {
            window.RegistroDiario.toast(msg, tipo);
            return;
        }
        /* Respaldo: el toast propio de la vista. */
        var caja = document.getElementById("rd-toast");
        var txt = document.querySelector("[data-rd-toast-txt]");
        if (!caja || !txt) { console.log("[Admin] " + msg); return; }
        txt.textContent = msg;
        caja.className = "rd-toast is-visible" + (tipo ? " is-" + tipo : "");
        clearTimeout(caja.__timer);
        caja.__timer = setTimeout(function () {
            caja.classList.remove("is-visible");
        }, 3800);
    }

    /* Confirmación con la identidad de la intranet.
       Sustituye a `window.confirm()`, que en Edge aparece como una caja gris
       del navegador («glencore.sharepoint.com says») flotando sobre el modal.
       Usa SweetAlert2 si está disponible; si no, cae al confirm nativo para
       que la acción nunca quede inaccesible. Devuelve Promise<boolean>. */
    function confirmar(opciones) {
        if (window.Confirmar && typeof window.Confirmar.pedir === "function") {
            return window.Confirmar.pedir(opciones);
        }
        var o = opciones || {};
        var texto = o.titulo + "\n\n" + String(o.texto || "").replace(/<[^>]*>/g, "");
        return Promise.resolve(window.confirm(texto));
    }

    /* ------------------------------------------------------------------
       Carga de datos
       ------------------------------------------------------------------ */

    function cargar() {
        ui.cargando = true;
        pintar();
        return API.getPanelAdmin().then(function (datos) {
            ui.datos = datos;
            ui.cargando = false;
            pintar();
            return datos;
        }).catch(function (error) {
            ui.cargando = false;
            pintar();
            toast("No se pudo cargar el panel: " + ((error && error.message) || error), "error");
        });
    }

    /* ------------------------------------------------------------------
       Pintado principal
       ------------------------------------------------------------------ */

    function pintar() {
        var cont = document.getElementById("rd-admin-cuerpo");
        if (!cont) return;
        var nav = document.getElementById("rd-admin-tabs");
        if (nav) nav.innerHTML = navHtml();
        if (ui.cargando && !ui.datos) {
            cont.innerHTML = cabeceraSeccionHtml()
                + '<div class="rd-admin-cargando">'
                + '<i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i>'
                + "<span>Cargando configuración…</span></div>";
            return;
        }
        if (!ui.datos) {
            cont.innerHTML = cabeceraSeccionHtml()
                + '<div class="rd-admin-cargando"><span>Sin datos. '
                + 'Cierra y vuelve a abrir el panel.</span></div>';
            return;
        }
        var cuerpoHtml = "";
        if (ui.pestana === "global") cuerpoHtml = vistaGlobal();
        else if (ui.pestana === "roles") cuerpoHtml = vistaRoles();
        else if (ui.pestana === "codigos") cuerpoHtml = vistaCodigos();
        else if (ui.pestana === "bombas") cuerpoHtml = vistaBombas();
        else if (ui.pestana === "cierre") cuerpoHtml = vistaCierre();
        else cuerpoHtml = vistaUsuarios();
        cont.innerHTML = cabeceraSeccionHtml() + cuerpoHtml;
        /* Los avatares necesitan el DOM ya insertado para medir la imagen. */
        hidratarAvatares(cont);
        if (ui.pestana === "usuarios") enlazarAgregar();
        if (ui.pestana === "bombas") enlazarBombas();
        if (ui.pestana === "cierre") {
            enlazarCierre();
            if (!ui.cierreCargado) { ui.cierreCargado = true; cargarCierre(); }
        }
        if (ui.pestana === "codigos" && ui.codigos === null && !ui.codigosCargando) {
            cargarCodigos();
        }
        if (ui.pestana === "codigos") {
            iniciarAria();
            /* Estado inicial: ningún campo inválido antes de interactuar. */
            Array.prototype.forEach.call(
                cont.querySelectorAll("[data-admin-cod-f]"),
                sincronizarAria
            );
        }
    }

    /* Secciones del centro de administración, agrupadas por propósito.
       Estructura preparada para añadir secciones nuevas sin tocar el layout:
       basta agregar una entrada a un grupo y su `vista*()`. */
    var GRUPOS_ADMIN = [
        {
            titulo: "Control de acceso",
            secciones: [
                ["global", "Acceso global", "fa-toggle-on"],
                ["roles", "Roles y permisos", "fa-user-shield"],
                ["usuarios", "Usuarios", "fa-users"]
            ]
        },
        {
            titulo: "Operación",
            secciones: [
                ["codigos", "Códigos Down y Standby", "fa-tags"],
                ["bombas", "Bombas", "fa-water"]
            ]
        },
        {
            titulo: "Configuración",
            secciones: [
                ["cierre", "Cambio de turno", "fa-clock"]
            ]
        }
    ];

    function seccionActual() {
        var p = ui.pestana;
        var out = null;
        GRUPOS_ADMIN.forEach(function (g) {
            g.secciones.forEach(function (s) { if (s[0] === p) out = s; });
        });
        return out || GRUPOS_ADMIN[0].secciones[0];
    }

    function navHtml() {
        var p = ui.pestana;
        return GRUPOS_ADMIN.map(function (g) {
            var items = g.secciones.map(function (s) {
                var activo = p === s[0];
                return '<button type="button" class="rd-admin-nav-item'
                    + (activo ? " is-activa" : "") + '"'
                    + ' data-admin-tab="' + s[0] + '"'
                    + (activo ? ' aria-current="page"' : "")
                    + ' role="tab" aria-selected="' + (activo ? "true" : "false") + '">'
                    + '<i class="fas ' + s[2] + '" aria-hidden="true"></i>'
                    + "<span>" + s[1] + "</span></button>";
            }).join("");
            return '<div class="rd-admin-nav-grupo">'
                + '<p class="rd-admin-nav-grupo-tit">' + g.titulo + "</p>"
                + items + "</div>";
        }).join("");
    }

    /* El área de contenido arranca con el encabezado de la sección activa. */
    function cabeceraSeccionHtml() {
        var s = seccionActual();
        var desc = {
            global: "Controla la disponibilidad general del sistema para todos los usuarios",
            roles: "Define qué puede hacer cada rol en la aplicación",
            usuarios: "Personas con acceso al sistema y el rol que tienen asignado",
            codigos: "Catálogo de motivos de Down y Standby",
            bombas: "Alta de bombas y tipo de accionamiento",
            cierre: "Cierre automático de sesión por cambio de turno"
        }[s[0]] || "";
        return '<div class="rd-admin-seccion-head">'
            + "<h3>" + esc(s[1]) + "</h3>"
            + (desc ? "<p>" + esc(desc) + "</p>" : "")
            + "</div>";
    }

    /* ------------------------------------------------------------------
       Pestaña 5: Bombas — alta y accionamiento
       ------------------------------------------------------------------

       ALTA: crea una fila en `BomEstaciones`. No toca topología, geometría ni
       históricos. La bomba aparece en las vistas cuando su `Tajo` y su
       `LineaId` la resuelven.

       ACCIONAMIENTO: se edita sobre las bombas ya existentes. Es un dato
       administrable; sin valor se muestra «Sin definir» y NUNCA se deduce del
       nombre ni del código.

       VALIDACIÓN: el identificador único y los obligatorios se comprueban en
       la capa REST (`SPApi.crearBomba`), no solo aquí. Este formulario
       duplica las comprobaciones básicas para dar respuesta inmediata, pero
       el servidor es la autoridad. */

    var ESTADOS_ALTA = ["en proceso", "operativo", "standby", "down"];

    function bombasDeUi() {
        return (ui.bombas || []).slice();
    }

    function tajosDisponibles() {
        /* Los tajos salen de CONFIG, que ya es la fuente de la app. Se
           deduplican y se ordenan para que el desplegable sea estable. */
        var vistos = Object.create(null);
        var out = [];
        ((CONFIG && CONFIG.tajos) || []).forEach(function (t) {
            var id = String((t && t.id) || "").trim();
            if (!id || vistos[id]) return;
            vistos[id] = 1;
            out.push(id);
        });
        return out.sort();
    }

    function vistaBombas() {
        var defs = (CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
        var lista = bombasDeUi();
        var q = normalizarTexto(ui.bombasFiltro || "");
        var partes = q ? q.split(" ") : [];
        var filtradas = lista.filter(function (b) {
            if (!partes.length) return true;
            var texto = normalizarTexto((b.codigo || "") + " " + (b.nombre || "")
                + " " + (b.tajo || "") + " " + (b.lineaId || ""));
            return partes.every(function (p) { return texto.indexOf(p) !== -1; });
        });

        var opcionesEstado = ESTADOS_ALTA.map(function (e) {
            return '<option value="' + esc(e) + '"' + (e === "en proceso" ? " selected" : "")
                + ">" + esc(e.charAt(0).toUpperCase() + e.slice(1)) + "</option>";
        }).join("");

        var opcionesTajo = tajosDisponibles().map(function (t) {
            return '<option value="' + esc(t) + '">' + esc(t) + "</option>";
        }).join("");

        var filas = filtradas.map(function (b) {

            return "<tr data-admin-bomba-row>"
                + "<td><b>" + esc(b.codigo) + "</b>"
                + (b.nombre ? '<br><span class="rd-admin-sub">' + esc(b.nombre) + "</span>" : "")
                + "</td>"
                + "<td>" + esc(b.tajo || "[POR DEFINIR]") + "</td>"
                + "<td>" + esc(b.lineaId || "[POR DEFINIR]") + "</td>"
                + "<td>" + esc(b.tipoMotor || "Sin dato") + "</td>"
                + "</tr>";
        }).join("");

        return ''
            + '<p class="rd-admin-intro">Da de alta bombas nuevas en <b>'
            + esc(defs.estaciones || "BomEstaciones") + "</b>. El alta <b>no</b> modifica topología, geometría "
            + "ni históricos: la bomba aparece donde su tajo y su línea la resuelvan.</p>"

            + '<section class="rd-admin-bloque">'
            + '  <h3 class="rd-admin-h3"><i class="fas fa-plus" aria-hidden="true"></i>'
            + " Nueva bomba</h3>"
            + '  <div class="rd-admin-form-bomba">'
            + '    <label class="rd-admin-campo">'
            + "      <span>Código <em>*</em></span>"
            + '      <input type="text" id="rd-admin-b-codigo" autocomplete="off"'
            + '        placeholder="Ej. 5000345" maxlength="40"'
            + '        aria-describedby="rd-admin-b-codigo-err">'
            + '      <small class="rd-admin-err" id="rd-admin-b-codigo-err" hidden></small>'
            + "    </label>"
            + '    <label class="rd-admin-campo">'
            + "      <span>Nombre <em>*</em></span>"
            + '      <input type="text" id="rd-admin-b-nombre" autocomplete="off"'
            + '        placeholder="Ej. Estación Tabaco B1 -60 N" maxlength="120"'
            + '        aria-describedby="rd-admin-b-nombre-err">'
            + '      <small class="rd-admin-err" id="rd-admin-b-nombre-err" hidden></small>'
            + "    </label>"
            + '    <label class="rd-admin-campo">'
            + "      <span>Tajo <em>*</em></span>"
            + '      <select id="rd-admin-b-tajo" aria-describedby="rd-admin-b-tajo-err">'
            + '        <option value="">Selecciona un tajo…</option>' + opcionesTajo
            + "      </select>"
            + '      <small class="rd-admin-err" id="rd-admin-b-tajo-err" hidden></small>'
            + "    </label>"
            + '    <label class="rd-admin-campo">'
            + "      <span>Línea</span>"
            + '      <input type="text" id="rd-admin-b-linea" autocomplete="off"'
            + '        placeholder="Ej. LIN-1-B1" maxlength="60">'
            + '      <small class="rd-admin-hint">Opcional. Sin línea la bomba queda '
            + "fuera de las matrices hasta asignarla.</small>"
            + "    </label>"
            + '    <label class="rd-admin-campo">'
            + "      <span>Estado inicial</span>"
            + '      <select id="rd-admin-b-estado">' + opcionesEstado + "</select>"
            + '      <small class="rd-admin-hint">Por defecto <b>En proceso</b>: una '
            + "bomba nueva no puede registrar horas hasta comisionarse.</small>"
            + "    </label>"
            + "  </div>"
            + '  <div class="rd-admin-acciones">'
            + '    <button type="button" class="rd-admin-btn" id="rd-admin-b-guardar">'
            + '      <i class="fas fa-save" aria-hidden="true"></i> Crear bomba</button>'
            + '    <button type="button" class="rd-admin-btn-sec" id="rd-admin-b-limpiar">'
            + "Cancelar</button>"
            + "  </div>"
            + "</section>"

            + '<section class="rd-admin-bloque">'
            + '  <h3 class="rd-admin-h3"><i class="fas fa-sliders-h" aria-hidden="true"></i>'
            + " Tipo de motor (BomActivos.TipoMotor)</h3>"
            + '  <div class="rd-admin-usuarios-top">'
            + '    <span class="rd-admin-contador">' + filtradas.length
            + (filtradas.length === 1 ? " bomba" : " bombas") + "</span>"
            + '    <input type="search" class="rd-admin-buscar" id="rd-admin-b-buscar"'
            + '      placeholder="Filtrar por código, nombre, tajo o línea…"'
            + '      value="' + esc(ui.bombasFiltro || "") + '">'
            + "  </div>"
            + '<table class="rd-admin-tabla"><thead><tr>'
            + "<th>Código</th><th>Tajo</th><th>Línea</th><th>Tipo de motor</th>"
            + "</tr></thead><tbody>"
            + (filas || '<tr><td colspan="4"><em>Sin bombas que coincidan</em></td></tr>')
            + "</tbody></table>"
            + "</section>";
    }

    /* Carga las bombas desde BomEstaciones. Se guardan con su `etag` para que
       el MERGE del accionamiento no sobrescriba un cambio ajeno. */
    function cargarBombas() {
        if (ui.bombasCargando) return;
        ui.bombasCargando = true;
        pintar();
        var pMotor = (API && typeof API.getTipoMotorPorBomba === "function")
            ? API.getTipoMotorPorBomba().catch(function () { return { mapa: {} }; })
            : Promise.resolve({ mapa: {} });
        pMotor.then(function (cache) {
            var mapa = (cache && cache.mapa) || {};
            return API.getEstacionesBombeo().then(function (lista) {
                var arr = Array.isArray(lista) ? lista : [];
                ui.bombas = arr.map(function (f) {
                    var cod = (API && typeof API.codigoBombaDeEstacion === "function")
                        ? API.codigoBombaDeEstacion(f)
                        : API.codigoBombaDeTitulo(f.Title || f.Equipo || "");
                    var mt = mapa[cod] || {};
                    return {
                        codigo: cod || String(f.Title || "").trim(),
                        nombre: String(f.Nombre || "").trim(),
                        tajo: String(f.Tajo || "").trim(),
                        lineaId: String(f.LineaId || "").trim(),
                        estado: String(f.Estado || "").trim(),
                        tipoMotor: mt.etiqueta || "Sin dato"
                    };
                }).filter(function (b) { return !!b.codigo; })
                  .sort(function (a, b) { return a.codigo.localeCompare(b.codigo); });
                ui.bombasCargando = false;
                pintar();
            });
        }).catch(function () {
            ui.bombasCargando = false;
            pintar();
        });
    }

    function enlazarBombas() {
        var btn = document.getElementById("rd-admin-b-guardar");
        if (btn) btn.addEventListener("click", crearBombaDesdePanel);
        var limpiar = document.getElementById("rd-admin-b-limpiar");
        if (limpiar) {
            limpiar.addEventListener("click", function () {
                ["rd-admin-b-codigo", "rd-admin-b-nombre", "rd-admin-b-linea"].forEach(function (id) {
                    var el = document.getElementById(id);
                    if (el) el.value = "";
                });
                ["rd-admin-b-tajo", "rd-admin-b-estado"].forEach(function (id) {
                    var el = document.getElementById(id);
                    if (el) el.selectedIndex = 0;
                });
                limpiarErroresBomba();
            });
        }
        var buscar = document.getElementById("rd-admin-b-buscar");
        if (buscar) {
            buscar.addEventListener("input", function () {
                ui.bombasFiltro = buscar.value;
                pintar();
                var n = document.getElementById("rd-admin-b-buscar");
                if (n) { n.focus(); try { n.setSelectionRange(n.value.length, n.value.length); } catch (e) { } }
            });
        }
        if (ui.bombas === null && !ui.bombasCargando) cargarBombas();
    }

    function limpiarErroresBomba() {
        ["codigo", "nombre", "tajo"].forEach(function (k) {
            var e = document.getElementById("rd-admin-b-" + k + "-err");
            if (e) { e.hidden = true; e.textContent = ""; }
            var f = document.getElementById("rd-admin-b-" + k);
            if (f) f.removeAttribute("aria-invalid");
        });
    }

    function marcarErrorBomba(campo, mensaje) {
        var e = document.getElementById("rd-admin-b-" + campo + "-err");
        var f = document.getElementById("rd-admin-b-" + campo);
        if (e) { e.hidden = false; e.textContent = mensaje; }
        if (f) { f.setAttribute("aria-invalid", "true"); f.focus(); }
    }

    function crearBombaDesdePanel() {
        limpiarErroresBomba();
        var codigo = String((document.getElementById("rd-admin-b-codigo") || {}).value || "").trim();
        var nombre = String((document.getElementById("rd-admin-b-nombre") || {}).value || "").trim();
        var tajo = String((document.getElementById("rd-admin-b-tajo") || {}).value || "").trim();
        var lineaId = String((document.getElementById("rd-admin-b-linea") || {}).value || "").trim();
        var estado = String((document.getElementById("rd-admin-b-estado") || {}).value || "en proceso");

        if (!codigo) return marcarErrorBomba("codigo", "El código es obligatorio.");
        if (!nombre) return marcarErrorBomba("nombre", "El nombre es obligatorio.");
        if (!tajo) return marcarErrorBomba("tajo", "Selecciona un tajo.");

        var btn = document.getElementById("rd-admin-b-guardar");
        if (btn) { btn.disabled = true; btn.classList.add("is-cargando"); }

        API.crearBomba({
            codigo: codigo, nombre: nombre, tajo: tajo,
            lineaId: lineaId, estado: estado
        }).then(function (res) {
            if (btn) { btn.disabled = false; btn.classList.remove("is-cargando"); }
            toast("Bomba " + res.codigo + " creada en " + tajo, "ok");
            ui.bombas = null;
            pintar();
        }).catch(function (error) {
            if (btn) { btn.disabled = false; btn.classList.remove("is-cargando"); }
            var m = String((error && error.message) || error);
            if (/duplicad|ya existe/i.test(m)) marcarErrorBomba("codigo", m);
            toast(m, "error");
        });
    }

    /* ---------- Pestaña 6: Cierre de sesión por cambio de turno ----------
       Configuración GLOBAL en la fila única de `BomConfig`. Solo los
       administradores pueden escribir (SharePoint decide; aquí se oculta el
       guardado si el rol no es Administrador, pero NO es la medida de
       seguridad). Los cambios se aplican sin publicar: los demás dispositivos
       los reciben por el sondeo de la configuración. */

    function cierreAdmin() {
        return ui.cierre || {
            /* v17.48: por defecto DESACTIVADO hasta leer SharePoint. Antes
               era `true` y, si la lectura fallaba, el panel mostraba el
               cierre habilitado sin serlo. */
            master: false, activo: false, inmediato: false, gracia: 2,
            manana: "06:15", tarde: "18:15", minutos: 5,
            etag: "", editor: "", modificado: "", cargando: true,
            guardando: false, error: "", errores: {}, sinConexion: false
        };
    }

    function horaMenosMinutos(hhmm, minutos) {
        var m = String(hhmm || "").match(/^(\d{1,2}):(\d{2})$/);
        if (!m) return "";
        var total = (Number(m[1]) * 60 + Number(m[2]) - Number(minutos) + 1440) % 1440;
        var h = Math.floor(total / 60), mi = total % 60;
        return (h < 10 ? "0" : "") + h + ":" + (mi < 10 ? "0" : "") + mi;
    }

    function validarCierre(c) {
        var err = {};
        /* v17.48: los horarios se validan siempre que el cierre automático
           esté marcado (aunque el master esté desactivado, el valor se
           conserva y debe ser coherente si luego se habilita). */
        if (c.activo) {
            if (!/^\d{2}:\d{2}$/.test(String(c.manana || ""))) {
                err.manana = "Indica una hora válida en formato HH:mm.";
            }
            if (!/^\d{2}:\d{2}$/.test(String(c.tarde || ""))) {
                err.tarde = "Indica una hora válida en formato HH:mm.";
            }
            if (err.manana || err.tarde) { c.errores = err; return false; }
            if (c.manana === c.tarde) {
                err.tarde = "El cierre del turno nocturno no puede ser igual al del turno diurno.";
            }
        }
        var n = Number(c.minutos);
        if (!Number.isFinite(n) || Math.floor(n) !== n || n < 1 || n > 60) {
            err.minutos = "El aviso previo debe ser un número entero entre 1 y 60 minutos.";
        }
        var g = Number(c.gracia);
        if (!Number.isFinite(g) || Math.floor(g) !== g || g < 0 || g > 30) {
            err.gracia = "El tiempo de gracia debe ser un número entero entre 0 y 30 minutos.";
        }
        if (!err.manana && !err.tarde && !err.minutos) {
            var avisoManana = horaMenosMinutos(c.manana, n);
            var avisoTarde = horaMenosMinutos(c.tarde, n);
            if (avisoManana && avisoTarde && avisoManana === avisoTarde) {
                err.minutos = "Con estos horarios las ventanas de aviso se superponen. "
                    + "Aumenta la separación entre los dos cierres o reduce el aviso previo.";
            }
        }
        c.errores = err;
        return Object.keys(err).length === 0;
    }

    /* Hora de cierre en texto de 24 h (18:15 / 06:15). El control nativo
       `input type=time` pinta AM/PM segun la configuracion regional del
       dispositivo, lo que chocaba con el resto de la interfaz (24 h). Se usa
       un campo de texto HH:mm para que la presentacion sea coherente; el
       valor interno y el guardado siguen siendo HH:mm. */
    function textoHoraCierre(hhmm) {
        var m = String(hhmm || "").match(/^(\d{1,2}):(\d{2})$/);
        if (!m) return "--:--";
        var h = Number(m[1]), mi = Number(m[2]);
        return (h < 10 ? "0" : "") + h + ":" + (mi < 10 ? "0" : "") + mi;
    }

    /* Normaliza lo que escribe el usuario a HH:mm. Acepta 6:5, 06:05, 1805. */
    function normalizarHoraInput(valor) {
        var s = String(valor == null ? "" : valor).trim();
        var m = s.match(/^(\d{1,2})[:.]?(\d{2})$/);
        if (!m) return "";
        var h = Number(m[1]), mi = Number(m[2]);
        if (h < 0 || h > 23 || mi < 0 || mi > 59) return "";
        return (h < 10 ? "0" : "") + h + ":" + (mi < 10 ? "0" : "") + mi;
    }

    function vistaCierre() {
        var c = cierreAdmin();
        var p = (window.RegistroDiario && window.RegistroDiario.permisos)
            ? window.RegistroDiario.permisos() : null;
        var esAdmin = !!p && String(p.rol || "").toLowerCase() === "administrador"
            && !p.soloVista;
        var errores = c.errores || {};
        /* `tarde` (columna de SharePoint) = cierre del TURNO DIURNO (18:15).
           `manana` (columna de SharePoint) = cierre del TURNO NOCTURNO (06:15).
           Se muestran diurno primero y nocturno despues. */
        var cierreDiurno = c.tarde || "";
        var cierreNocturno = c.manana || "";
        var avisoDiurno = horaMenosMinutos(cierreDiurno, c.minutos);
        var avisoNocturno = horaMenosMinutos(cierreNocturno, c.minutos);

        if (c.cargando) {
            return '<div class="rd-admin-cargando">'
                + '<i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i>'
                + "<span>Cargando la configuración de cierre…</span></div>";
        }

        var estadoSync = c.sinConexion
            ? '<p class="rd-admin-nota rd-admin-nota-aviso">'
              + '<i class="fas fa-wifi" aria-hidden="true"></i>'
              + " Sin conexión con SharePoint: se está usando la última configuración "
              + "válida conocida. No se puede modificar hasta recuperar la conexión.</p>"
            : (c.respaldo
                ? '<p class="rd-admin-nota rd-admin-nota-aviso">'
                  + '<i class="fas fa-info-circle" aria-hidden="true"></i>'
                  + " Se está usando el respaldo de CONFIG.sesion: todavía no se obtuvo "
                  + "una configuración válida de SharePoint.</p>"
                : "");

        var ultima = c.modificado
            ? "Última modificación: " + esc(c.editor || "—") + " · "
              + esc(formatearFechaCorta(c.modificado))
            : "";
        /* v17.48 — TRES NIVELES INDEPENDIENTES:
             · master  → habilita la funcionalidad de cierre forzado.
             · activo  → habilita el cierre programado por cambio de turno.
             · inmediato → modalidad (cierre directo vs. aviso + gracia).
           El estado real de SharePoint manda la vista. */
        var master = c.master === true;
        var activo = c.activo === true;
        var inmediato = c.inmediato === true;
        var cierreActivoReal = master && activo;
        var gracia = Number(c.gracia);
        if (!Number.isFinite(gracia) || gracia < 0) gracia = 0;
        gracia = Math.min(30, Math.floor(gracia));
        var diag = (window.RegistroDiario && typeof window.RegistroDiario.cierreDiagnostico === "function")
            ? window.RegistroDiario.cierreDiagnostico() : null;

        /* --- Interruptor reutilizable (mismo patrón en los tres) --- */
        function filaSwitch(id, etiqueta, estado, extraCls) {
            return ''
                + '<div class="rd-admin-cierre-switch-fila' + (extraCls ? " " + extraCls : "") + '">'
                + '  <label class="rd-admin-cierre-switch-tit" for="' + id + '">'
                + esc(etiqueta) + '</label>'
                + '  <label class="rd-admin-switch">'
                + '    <input type="checkbox" id="' + id + '"' + (estado ? " checked" : "")
                + '      role="switch" aria-checked="' + (estado ? "true" : "false") + '"'
                + '      aria-label="' + esc(etiqueta) + '">'
                + '    <span class="rd-admin-switch-pista" aria-hidden="true">'
                + '      <span class="rd-admin-switch-bola"></span></span>'
                + '  </label>'
                + '  <span class="rd-admin-switch-etq">' + (estado ? "ON" : "OFF") + "</span>"
                + "</div>";
        }

        return ''
            + '<div class="rd-admin-cierre' + (cierreActivoReal ? "" : " is-inactivo") + '">'
            + '  <div class="rd-admin-cierre-head">'
            + '    <i class="fas fa-clock" aria-hidden="true"></i>'
            + '    <div><h3>Gestión de sesión y cambio de turno</h3>'
            + '      <p>Configuración global de la aplicación</p></div>'
            + '  </div>'
            + estadoSync

            /* ============ A. CONTROL GENERAL ============ */
            + '  <section class="rd-admin-cierre-sec">'
            + '    <h4 class="rd-admin-cierre-sec-tit">A · Control general</h4>'
            + filaSwitch("rd-cierre-master", "Habilitar función de cierre de sesión", master)
            + '    <p class="rd-admin-cierre-explica">Permite que la aplicación fuerce el '
            + 'cierre de las sesiones operativas según las condiciones configuradas.</p>'
            + '    <p class="rd-admin-cierre-estado" data-rd-cierre-estado>'
            + (cierreActivoReal
                ? '<i class="fas fa-clock" aria-hidden="true"></i> Cierre automático programado'
                : '<i class="fas fa-circle rd-admin-cierre-dot" aria-hidden="true"></i> '
                  + 'Sesión operativa continua')
            + '    </p>'
            + (!cierreActivoReal
                ? '<p class="rd-admin-cierre-explica">La aplicación no ejecutará cierres '
                  + 'forzados por cambio de turno.</p>'
                : "")
            + '  </section>'

            /* ============ B. PROGRAMACIÓN AUTOMÁTICA ============ */
            + '  <section class="rd-admin-cierre-sec">'
            + '    <h4 class="rd-admin-cierre-sec-tit">B · Programación automática</h4>'
            + filaSwitch("rd-cierre-activo", "Activar cierre automático de sesión por cambio de turno",
                activo, master ? "" : " is-bloqueado")
            + (master ? "" : '<p class="rd-admin-cierre-explica">Activa primero el control '
                + 'general para poder usar el cierre programado.</p>')
            + '    <div class="rd-admin-cierre-grid' + (activo && master ? "" : " is-inactivo") + '">'
            + '      <div class="rd-admin-campo">'
            + '        <label for="rd-cierre-tarde">'
            + '          <i class="fas fa-sun rd-admin-cierre-ico-sol" aria-hidden="true"></i>'
            + '          Cierre turno diurno</label>'
            + '        <input id="rd-cierre-tarde" type="text" inputmode="numeric"'
            + '          maxlength="5" placeholder="18:15" autocomplete="off"'
            + '          value="' + esc(textoHoraCierre(cierreDiurno)) + '"'
            + '          ' + (activo && master ? "" : "disabled")
            + '          aria-invalid="' + (errores.tarde ? "true" : "false") + '">'
            + '        <span class="rd-admin-hint">Jornada 06:00 – 18:00 · '
            + 'cierre de sesión 15 minutos después del fin de jornada</span>'
            + (errores.tarde ? '<span class="rd-admin-campo-err" role="alert">'
                + esc(errores.tarde) + "</span>" : "")
            + '      </div>'
            + '      <div class="rd-admin-campo">'
            + '        <label for="rd-cierre-manana">'
            + '          <i class="fas fa-moon rd-admin-cierre-ico-luna" aria-hidden="true"></i>'
            + '          Cierre turno nocturno</label>'
            + '        <input id="rd-cierre-manana" type="text" inputmode="numeric"'
            + '          maxlength="5" placeholder="06:15" autocomplete="off"'
            + '          value="' + esc(textoHoraCierre(cierreNocturno)) + '"'
            + '          ' + (activo && master ? "" : "disabled")
            + '          aria-invalid="' + (errores.manana ? "true" : "false") + '">'
            + '        <span class="rd-admin-hint">Jornada 18:00 – 06:00 del día siguiente · '
            + 'cierre de sesión 15 minutos después del fin de jornada</span>'
            + (errores.manana ? '<span class="rd-admin-campo-err" role="alert">'
                + esc(errores.manana) + "</span>" : "")
            + '      </div>'
            + '      <div class="rd-admin-campo">'
            + '        <label for="rd-cierre-zona">Zona horaria</label>'
            + '        <input id="rd-cierre-zona" type="text" value="Colombia · UTC−5" readonly>'
            + '      </div>'
            + '    </div>'
            + '  </section>'

            /* ============ C. MODALIDAD DE CIERRE ============ */
            + '  <section class="rd-admin-cierre-sec">'
            + '    <h4 class="rd-admin-cierre-sec-tit">C · Modalidad de cierre</h4>'
            + filaSwitch("rd-cierre-inmediato", "Forzar cierre inmediato sin aviso",
                inmediato, (master && activo) ? "" : " is-bloqueado")
            + '    <p class="rd-admin-cierre-explica">'
            + (inmediato
                ? "Al llegar la hora programada se ejecuta el cierre directamente, sin "
                  + "cuenta regresiva ni confirmación. Los reportes pendientes y borradores "
                  + "se protegen antes."
                : "Se muestra aviso anticipado y cuenta regresiva para finalizar el trabajo "
                  + "pendiente. El cierre definitivo ocurre al terminar el tiempo de gracia.")
            + '    </p>'
            + '    <div class="rd-admin-cierre-grid"'
            + ((inmediato || !(master && activo)) ? ' is-inactivo' : '') + '>'
            + '      <div class="rd-admin-campo">'
            + '        <label for="rd-cierre-minutos">Tiempo de aviso anticipado</label>'
            + '        <select id="rd-cierre-minutos"'
            + (inmediato || !(master && activo) ? " disabled" : "") + '>'
            + [1, 2, 5, 10, 15, 20, 30, 45, 60].map(function (m) {
                return '<option value="' + m + '"' + (Number(c.minutos) === m ? " selected" : "")
                    + ">" + m + (m === 1 ? " minuto" : " minutos") + "</option>";
            }).join("")
            + "        </select>"
            + (errores.minutos ? '<span class="rd-admin-campo-err" role="alert">'
                + esc(errores.minutos) + "</span>" : "")
            + '      </div>'
            + '      <div class="rd-admin-campo">'
            + '        <label for="rd-cierre-gracia">Tiempo de gracia antes del cierre definitivo</label>'
            + '        <select id="rd-cierre-gracia"'
            + (inmediato || !(master && activo) ? " disabled" : "") + '>'
            + [0, 1, 2, 3, 5, 10, 15].map(function (g) {
                return '<option value="' + g + '"' + (gracia === g ? " selected" : "")
                    + ">" + g + (g === 1 ? " minuto" : " minutos") + "</option>";
            }).join("")
            + "        </select>"
            + (errores.gracia ? '<span class="rd-admin-campo-err" role="alert">'
                + esc(errores.gracia) + "</span>" : "")
            + '      </div>'
            + '    </div>'
            + '  </section>'

            /* ============ PREVIEW (solo si hay cierre activo) ============ */
            + (cierreActivoReal ? ''
                + '<div class="rd-admin-cierre-preview" aria-live="polite">'
                + '  <b>Programación diaria</b>'
                + '  <div class="rd-admin-cierre-fila">'
                + '    <span><i class="fas fa-sun" aria-hidden="true"></i> Turno diurno'
                + '      <em class="rd-admin-cierre-jornada">06:00 – 18:00</em></span>'
                + '    <strong>' + esc(textoHoraCierre(cierreDiurno)) + "</strong></div>"
                + '  <div class="rd-admin-cierre-aviso">Aviso: '
                + esc(inmediato ? "sin aviso" : (avisoDiurno || "--:--"))
                + " · Cierre definitivo: " + esc(textoHoraCierre(cierreDiurno))
                + (inmediato ? "" : (" + " + gracia + " min de gracia")) + "</div>"
                + '  <div class="rd-admin-cierre-fila">'
                + '    <span><i class="fas fa-moon" aria-hidden="true"></i> Turno nocturno'
                + '      <em class="rd-admin-cierre-jornada">18:00 – 06:00</em></span>'
                + '    <strong>' + esc(textoHoraCierre(cierreNocturno)) + "</strong></div>"
                + '  <div class="rd-admin-cierre-aviso">Aviso: '
                + esc(inmediato ? "sin aviso" : (avisoNocturno || "--:--"))
                + " · Cierre definitivo: " + esc(textoHoraCierre(cierreNocturno))
                + (inmediato ? "" : (" + " + gracia + " min de gracia")) + "</div>"
                + "</div>"
                : "")

            + (cierreActivoReal ? ''
                + '<p class="rd-admin-nota rd-admin-nota-tablet">'
                + '<i class="fas fa-tablet-alt" aria-hidden="true"></i>'
                + " El cierre automático de sesión se aplica únicamente a las tablets "
                + "operativas. Los ordenadores corporativos no se ven afectados.</p>"
                + '<p class="rd-admin-nota rd-admin-nota-tablet">'
                + '<i class="fas fa-sign-out-alt" aria-hidden="true"></i>'
                + " Al vencer el turno en una tablet se ejecuta el cierre de sesión "
                + "nativo de SharePoint Online, que termina la sesión de Microsoft 365 "
                + "en el navegador de la tablet para que el operador entrante inicie "
                + "con su cuenta corporativa.</p>"
                : "")

            /* ============ D. ESTADO Y DIAGNÓSTICO ============ */
            + '  <section class="rd-admin-cierre-sec">'
            + '    <h4 class="rd-admin-cierre-sec-tit">D · Estado y diagnóstico</h4>'
            + '    <div class="rd-admin-cierre-diag">'
            + '      <p><b>Configuración vigente:</b> '
            + (master ? "función habilitada" : "función deshabilitada")
            + (activo ? " · cierre automático activo" : " · cierre automático inactivo")
            + (inmediato ? " · modalidad inmediata" : (" · aviso + " + gracia + " min de gracia"))
            + "</p>"
            + '      <p><b>Última sincronización:</b> '
            + (c.sinConexion ? "sin conexión (usando última válida)" :
               (c.modificado ? esc(formatearFechaCorta(c.modificado)) : "pendiente"))
            + "</p>"
            + (diag
                ? '      <p><b>Próximo cierre autorizado:</b> '
                  + (diag.proximo ? esc(diag.proximo) : "ninguno") + "</p>"
                  + '      <p><b>Último cierre ejecutado:</b> '
                  + (diag.ultimoCierre ? esc(diag.ultimoCierre) + " · " + esc(diag.motivoUltimo)
                      : "ninguno") + "</p>"
                : "")
            + '    </div>'
            + "  </section>"

            + '  <p class="rd-admin-nota"><i class="fas fa-info-circle" aria-hidden="true"></i>'
            + " Los cambios se aplicarán a todos los operadores y dispositivos.</p>"
            + (ultima ? '<p class="rd-admin-cierre-ultima">' + ultima + "</p>" : "")
            + '  <div class="rd-admin-cierre-acciones">'
            + '    <button type="button" class="rd-admin-btn-sec" id="rd-cierre-restablecer"'
            + (esAdmin && !c.sinConexion && !c.guardando ? "" : " disabled") + '>'
            + '      Restablecer valores predeterminados</button>'
            + '    <button type="button" class="rd-admin-btn" id="rd-cierre-guardar"'
            + (esAdmin && !c.sinConexion && !c.guardando ? "" : " disabled") + '>'
            + (c.guardando ? "Guardando…" : "Guardar configuración") + "</button>"
            + "  </div>"
            + (esAdmin ? "" : '<p class="rd-admin-hint">Solo un administrador autorizado '
                + "puede modificar esta configuración.</p>")
            + "</div>";
    }

    function formatearFechaCorta(iso) {
        if (!iso) return "";
        try {
            var d = new Date(iso);
            if (isNaN(d.getTime())) return String(iso);
            return d.toLocaleString("es-CO", {
                day: "2-digit", month: "2-digit", year: "numeric",
                hour: "numeric", minute: "2-digit", hour12: true,
                timeZone: "America/Bogota"
            });
        } catch (e) { return String(iso); }
    }

    function cargarCierre() {
        var c = cierreAdmin();
        if (!ui.cierre) ui.cierre = c;
        ui.cierre.cargando = true;
        pintar();
        API.getConfigCierreSesion().then(function (d) {
            ui.cierre = {
                /* v17.48: el valor de SharePoint es la ÚNICA verdad.
                   Antes `d && d.activo !== false` devolvía `true` cuando
                   SharePoint no traía fila (`d` null), y el hidden box
                   mostraba activo por defecto. */
                master: !!(d && d.master === true),
                activo: !!(d && d.activo === true),
                inmediato: !!(d && d.inmediato === true),
                gracia: (d && Number.isFinite(Number(d.gracia))) ? Number(d.gracia) : 0,
                manana: (d && d.manana) || "06:15",
                tarde: (d && d.tarde) || "18:15",
                minutos: (d && d.minutos) || 5,
                etag: (d && d.etag) || "",
                editor: (d && d.editor) || "",
                modificado: (d && d.modificado) || "",
                cargando: false, guardando: false, error: "", errores: {},
                sinConexion: false, respaldo: !d,
                confirmadoEn: 0, confirmadoPor: "", confirmadoEstado: ""
            };
            pintar();
        }).catch(function (error) {
            ui.cierre.cargando = false;
            ui.cierre.sinConexion = true;
            ui.cierre.errores = {};
            toast("No se pudo leer la configuración de cierre: "
                + ((error && error.message) || error), "error");
            pintar();
        });
    }

    function guardarCierre() {
        var c = cierreAdmin();
        if (c.guardando) return;
        if (!validarCierre(c)) { pintar(); return; }
        c.guardando = true;
        c.error = "";
        pintar();
        API.guardarConfigCierreSesion({
            master: c.master === true,
            activo: c.activo === true,
            inmediato: c.inmediato === true,
            gracia: Number(c.gracia) || 0,
            manana: c.manana, tarde: c.tarde,
            minutos: Number(c.minutos), etag: c.etag
        }).then(function (d) {
            ui.cierre.guardando = false;
            ui.cierre.master = !!(d && d.master === true);
            ui.cierre.activo = !!(d && d.activo === true);
            ui.cierre.inmediato = !!(d && d.inmediato === true);
            ui.cierre.gracia = (d && Number.isFinite(Number(d.gracia))) ? Number(d.gracia) : 0;
            ui.cierre.manana = (d && d.manana) || ui.cierre.manana;
            ui.cierre.tarde = (d && d.tarde) || ui.cierre.tarde;
            ui.cierre.minutos = Number((d && d.minutos) || ui.cierre.minutos) || 5;
            ui.cierre.etag = (d && d.etag) || ui.cierre.etag;
            ui.cierre.editor = (d && d.editor) || ui.cierre.editor;
            ui.cierre.modificado = (d && d.modificado) || ui.cierre.modificado;
            ui.cierre.errores = {};
            ui.cierre.sinConexion = false;
            ui.cierre.confirmadoEn = Date.now();
            ui.cierre.confirmadoPor = (d && d.editor) || ui.cierre.editor || "";
            ui.cierre.confirmadoEstado = (ui.cierre.master && ui.cierre.activo)
                ? "habilitado" : "deshabilitado";
            /* Aplicar en caliente en esta pestaña (y avisar a las demás). */
            if (window.RegistroDiario && typeof window.RegistroDiario.cierreAplicarConfig === "function") {
                window.RegistroDiario.cierreAplicarConfig(d);
            }
            /* v17.48: confirmación que refleja el estado REAL persistido. */
            var habilitado = ui.cierre.master === true && ui.cierre.activo === true;
            var msgExito = habilitado
                ? "Configuración guardada. El cierre automático de sesión se encuentra habilitado."
                : "Configuración guardada. El cierre automático de sesión se encuentra deshabilitado.";
            toast(msgExito, "ok");
            pintar();
        }).catch(function (error) {
            ui.cierre.guardando = false;
            ui.cierre.error = String((error && error.message) || error);
            toast(ui.cierre.error, "error");
            pintar();
        });
    }

    function restablecerCierre() {
        var c = cierreAdmin();
        if (c.guardando) return;
        confirmar({
            titulo: "¿Restablecer los valores predeterminados?",
            texto: "Se guardará en SharePoint el cierre del turno diurno a las 18:15 y "
                + "del turno nocturno a las 06:15, con aviso previo de 5 minutos. "
                + "Esta acción afecta a todos los dispositivos.",
            confirmar: "Restablecer",
            cancelar: "Cancelar",
            peligro: true
        }).then(function (ok) {
            if (!ok) return;
            ui.cierre.master = true;
            ui.cierre.activo = true;
            ui.cierre.inmediato = false;
            ui.cierre.gracia = 2;
            ui.cierre.manana = "06:15";
            ui.cierre.tarde = "18:15";
            ui.cierre.minutos = 5;
            guardarCierre();
        });
    }

    function enlazarCierre() {
        var master = document.getElementById("rd-cierre-master");
        if (master) {
            master.addEventListener("change", function () {
                var c = cierreAdmin();
                c.master = !!master.checked;
                /* El control maestro NO cierra nada al activarse. */
                pintar();
            });
        }
        var activo = document.getElementById("rd-cierre-activo");
        if (activo) {
            activo.addEventListener("change", function () {
                var c = cierreAdmin();
                c.activo = !!activo.checked;
                pintar();
            });
        }
        var inmediato = document.getElementById("rd-cierre-inmediato");
        if (inmediato) {
            inmediato.addEventListener("change", function () {
                var c = cierreAdmin();
                c.inmediato = !!inmediato.checked;
                pintar();
            });
        }
        var gracia = document.getElementById("rd-cierre-gracia");
        if (gracia) {
            gracia.addEventListener("change", function () {
                cierreAdmin().gracia = Number(gracia.value) || 0;
                pintar();
            });
        }
        var manana = document.getElementById("rd-cierre-manana");
        if (manana) {
            manana.addEventListener("input", function () {
                cierreAdmin().manana = normalizarHoraInput(manana.value)
                    || String(manana.value || "").trim();
                pintarCierrePreview();
            });
            manana.addEventListener("blur", function () {
                var v = normalizarHoraInput(manana.value);
                if (v) { manana.value = v; cierreAdmin().manana = v; }
                pintarCierrePreview();
            });
        }
        var tarde = document.getElementById("rd-cierre-tarde");
        if (tarde) {
            tarde.addEventListener("input", function () {
                cierreAdmin().tarde = normalizarHoraInput(tarde.value)
                    || String(tarde.value || "").trim();
                pintarCierrePreview();
            });
            tarde.addEventListener("blur", function () {
                var v = normalizarHoraInput(tarde.value);
                if (v) { tarde.value = v; cierreAdmin().tarde = v; }
                pintarCierrePreview();
            });
        }
        var minutos = document.getElementById("rd-cierre-minutos");
        if (minutos) {
            minutos.addEventListener("change", function () {
                cierreAdmin().minutos = Number(minutos.value) || 5;
                pintarCierrePreview();
            });
        }
        var guardar = document.getElementById("rd-cierre-guardar");
        if (guardar) guardar.addEventListener("click", guardarCierre);
        var rest = document.getElementById("rd-cierre-restablecer");
        if (rest) rest.addEventListener("click", restablecerCierre);
    }

    /* Actualiza SOLO la vista previa mientras se edita: repintar todo el
       formulario haría perder el foco en los controles nativos de hora. */
    function pintarCierrePreview() {
        var c = cierreAdmin();
        var cont = document.querySelector(".rd-admin-cierre-preview");
        if (!cont) return;
        /* Diurno (18:15) primero, nocturno (06:15) despues. */
        var diurno = c.tarde || "";
        var nocturno = c.manana || "";
        var avisoDiurno = horaMenosMinutos(diurno, c.minutos);
        var avisoNocturno = horaMenosMinutos(nocturno, c.minutos);
        var filas = cont.querySelectorAll(".rd-admin-cierre-fila strong");
        if (filas[0]) filas[0].textContent = textoHoraCierre(diurno);
        if (filas[1]) filas[1].textContent = textoHoraCierre(nocturno);
        var avisos = cont.querySelectorAll(".rd-admin-cierre-aviso");
        if (avisos[0]) {
            avisos[0].textContent = "Aviso: " + (avisoDiurno || "--:--")
                + " · Cierre de sesión: " + textoHoraCierre(diurno);
        }
        if (avisos[1]) {
            avisos[1].textContent = "Aviso: " + (avisoNocturno || "--:--")
                + " · Cierre de sesión: " + textoHoraCierre(nocturno);
        }
    }

    /* ---------- Pestaña 1: acceso global ---------- */

    function vistaGlobal() {
        var cfg = ui.datos.config || {};
        var lec = String(cfg.LecturaGlobal || "Si").toLowerCase() === "si";
        var esc_ = String(cfg.EscrituraGlobal || "Si").toLowerCase() === "si";
        return ''
            + '<p class="rd-admin-intro">Estos interruptores afectan a <b>toda la app</b>, '
            + 'sin importar el rol de cada persona.</p>'
            + '<div class="rd-admin-tarjetas">'
            + tarjetaSwitch("Lectura global", "Permite abrir la vista y consultar el diagrama.",
                "lectura", lec)
            + tarjetaSwitch("Escritura global", "Permite registrar y corregir. Si se apaga, "
                + "toda la app pasa a solo lectura aunque el rol diga lo contrario.",
                "escritura", esc_)
            + "</div>"
            + '<p class="rd-admin-nota"><i class="fas fa-info-circle" aria-hidden="true"></i>'
            + " «Escritura global» es el botón de pánico: apágalo para congelar la captura "
            + "en una contingencia y vuelve a encenderlo cuando termine.</p>";
    }

    function tarjetaSwitch(titulo, desc, clave, activo) {
        return '<div class="rd-admin-tarjeta">'
            + '<div class="rd-admin-tarjeta-txt">'
            + "<b>" + esc(titulo) + "</b>"
            + "<span>" + esc(desc) + "</span></div>"
            + '<button type="button" class="rd-admin-switch' + (activo ? " is-on" : "")
            + '" data-admin-switch="' + clave + '"'
            + ' role="switch" aria-checked="' + (activo ? "true" : "false") + '">'
            + '<span class="rd-admin-switch-bola"></span>'
            + '<span class="rd-admin-switch-txt">' + (activo ? "Activado" : "Desactivado")
            + "</span></button></div>";
    }

    /* ---------- Pestaña 2: roles y permisos ---------- */

    function vistaRoles() {
        var roles = (ui.datos.roles || []);
        var uso = ui.datos.rolesUso || {};
        var lista = roles.map(function (r) {
            var activo = ui.rolEditando && ui.rolEditando.id === r.id;
            var n = Number(uso[String(r.rol || "").toLowerCase()] || 0);
            return '<button type="button" class="rd-admin-rol-item'
                + (activo ? " is-activa" : "") + '" data-admin-rol="' + esc(r.rol) + '">'
                + '<span class="rd-admin-rol-nombre">' + esc(r.rol)
                + (r.esSistema ? ' <i class="rd-admin-badge-sis" title="Rol del sistema">sistema</i>' : "")
                + (n ? ' <i class="rd-admin-badge-uso" title="' + n
                    + (n === 1 ? " usuario con este rol" : " usuarios con este rol") + '">'
                    + n + "</i>" : "")
                + "</span>"
                + '<span class="rd-admin-rol-desc">' + esc(r.descripcion || "Sin descripción")
                + "</span></button>";
        }).join("");

        return ''
            + '<div class="rd-admin-dos-columnas">'
            + '  <div class="rd-admin-col-izq">'
            + '    <div class="rd-admin-col-head">'
            + '      <span>Roles</span>'
            + '      <button type="button" class="rd-admin-btn-mini" data-admin-rol-nuevo'
            + ' title="Crear rol"><i class="fas fa-plus" aria-hidden="true"></i></button>'
            + "    </div>"
            + '    <div class="rd-admin-rol-lista">' + (lista || "<em>Sin roles</em>") + "</div>"
            + "  </div>"
            + '  <div class="rd-admin-col-der">' + detalleRol() + "</div>"
            + "</div>";
    }

    function detalleRol() {
        var r = ui.rolEditando;
        if (!r) {
            return '<div class="rd-admin-vacio"><i class="fas fa-hand-pointer" aria-hidden="true"></i>'
                + "<p>Elige un rol para ver y editar sus permisos, o crea uno nuevo con <b>+</b>.</p></div>";
        }
        /* `esNuevo` = todavía no existe en BomRoles (id 0). Solo en ese caso el
           botón crea; si ya existe, guarda. Antes bastaba con tener `id` para
           saberlo, pero un rol del sistema también tiene id y el botón decía
           «Crear rol» al editarlo. */
        var esNuevo = !r.id;
        return ''
            + '<div class="rd-admin-campo">'
            + '<label for="rd-admin-rol-nombre">Nombre del rol</label>'
            + '<input id="rd-admin-rol-nombre" type="text" data-admin-f="rol" maxlength="60"'
            + ' value="' + esc(r.rol || "") + '"'
            + (r.esSistema ? " readonly" : "") + ' placeholder="Ej. Técnico de turno">'
            + (r.esSistema ? '<span class="rd-admin-hint">Los roles del sistema no se renombran.</span>' : "")
            + "</div>"
            + '<div class="rd-admin-campo">'
            + '<label for="rd-admin-rol-desc">Descripción</label>'
            + '<textarea id="rd-admin-rol-desc" rows="2" data-admin-f="descripcion"'
            + ' maxlength="300" placeholder="Para qué sirve este rol">'
            + esc(r.descripcion || "") + "</textarea></div>"
            + '<div class="rd-admin-tarjetas rd-admin-tarjetas-perm">'
            + tarjetaPermiso("Registrar", "Crear registros nuevos del día.", "puedeRegistrar", r.puedeRegistrar)
            + tarjetaPermiso("Cambiar estado de bombas en proceso",
                "Permite habilitar una bomba pendiente de comisionamiento "
                + "mediante un cambio de estado autorizado.",
                "puedeCambiarEstadoEnProceso", !!r.puedeCambiarEstadoEnProceso)
            + tarjetaPermiso("Gestionar montaje y desmontaje de bombas",
                "Autoriza montar, desmontar, reemplazar, trasladar e incorporar "
                + "bombas en el desarrollo. Independiente del comisionamiento.",
                "puedeGestionarMontajeYDesmontaje", !!r.puedeGestionarMontajeYDesmontaje)
            + tarjetaPermiso("Gestionar condición técnica",
                "Autoriza registrar eventos de condición técnica (reparación, pruebas, "
                + "liberación, preservación) sin mover ni desmontar el equipo.",
                "puedeGestionarCondicionTecnica", !!r.puedeGestionarCondicionTecnica)
            + tarjetaPermiso("Editar existentes", "Corregir registros ya reportados a SharePoint.",
                "puedeEditarExistentes", r.puedeEditarExistentes)
            + tarjetaPermiso("Editar diagrama", "Modificar la configuración del diagrama.", "puedeEditarDiagrama", r.puedeEditarDiagrama)
            + tarjetaPermiso("Solo vista", "Anula todo lo anterior: el rol solo consulta.",
                "soloVista", r.soloVista)
            + "</div>"
            + bloqueTelemetria(r)
            + '<div class="rd-admin-campo">'
            + '<label for="rd-admin-rol-tajos">Tajos permitidos</label>'
            + '<input id="rd-admin-rol-tajos" type="text" data-admin-f="tajos"'
            + ' value="' + esc((r.tajos || []).join(", ")) + '"'
            + ' placeholder="Vacío = todos. Ej. TABACO, EWP">'
            + '<span class="rd-admin-hint">Separados por coma. Si se deja vacío, el rol aplica a todos los tajos.</span>'
            + "</div>"
            + '<div class="rd-admin-acciones">'
            + '<button type="button" class="rd-btn rd-btn-primario" data-admin-rol-guardar>'
            + '<i class="fas fa-save" aria-hidden="true"></i> '
            + (esNuevo ? "Crear rol" : "Guardar cambios") + "</button>"
            + (esNuevo ? "" : '<button type="button" class="rd-btn rd-btn-secundario" data-admin-rol-eliminar>'
                + '<i class="fas fa-trash" aria-hidden="true"></i> Eliminar</button>')
            + "</div>";
    }

    /* Sección independiente de Telemetría dentro de Roles y permisos (v17.81).
       Los permisos de EDICIÓN solo se muestran cuando el rol es Administrador:
       regla del módulo, únicamente Administración puede escribir Telemetría. */
    function bloqueTelemetria(r) {
        var esAdmin = String(r.rol || "").trim().toLowerCase() === "administrador";
        var consulta = tarjetaPermiso("Telemetría · Consultar",
            "Ver el plan, cronograma, avances y fichas del módulo de Telemetría.",
            "puedeVerTelemetria", !!r.puedeVerTelemetria)
            + tarjetaPermiso("Telemetría · Exportar",
                "Descargar el plan y los reportes en Excel (.xlsx).",
                "puedeExportarTelemetria", !!r.puedeExportarTelemetria);
        var edicion = esAdmin
            ? tarjetaPermiso("Telemetría · Editar planificación",
                "Modificar fechas, responsables y actividades del plan.",
                "puedeEditarPlanTelemetria", !!r.puedeEditarPlanTelemetria)
            + tarjetaPermiso("Telemetría · Registrar avances",
                "Reportar porcentajes de avance; quedan en TeAvances con histórico.",
                "puedeRegistrarAvanceTelemetria", !!r.puedeRegistrarAvanceTelemetria)
            + tarjetaPermiso("Telemetría · Gestionar entregables",
                "Crear y actualizar entregables transversales.",
                "puedeGestionarEntregablesTelemetria", !!r.puedeGestionarEntregablesTelemetria)
            + tarjetaPermiso("Telemetría · Gestionar recepciones",
                "Registrar recepción técnica e incorporación a activos.",
                "puedeGestionarRecepcionesTelemetria", !!r.puedeGestionarRecepcionesTelemetria)
            + tarjetaPermiso("Telemetría · Importar planificación",
                "Cargar o reimportar el plan desde Excel.",
                "puedeImportarTelemetria", !!r.puedeImportarTelemetria)
            : '<p class="rd-admin-hint">La edición de Telemetría está reservada al rol Administrador. '
              + 'Este rol solo consulta y exporta.</p>';
        return '<div class="rd-admin-campo" data-admin-bloque="telemetria">'
            + '<label>Telemetría</label>'
            + '<div class="rd-admin-tarjetas rd-admin-tarjetas-perm">'
            + consulta + edicion
            + '</div></div>';
    }

    function tarjetaPermiso(titulo, desc, clave, activo) {
        return '<div class="rd-admin-tarjeta rd-admin-tarjeta-perm">'
            + '<div class="rd-admin-tarjeta-txt"><b>' + esc(titulo) + "</b>"
            + "<span>" + esc(desc) + "</span></div>"
            + '<button type="button" class="rd-admin-switch' + (activo ? " is-on" : "")
            + '" data-admin-perm="' + clave + '"'
            + ' role="switch" aria-checked="' + (activo ? "true" : "false") + '">'
            + '<span class="rd-admin-switch-bola"></span></button></div>';
    }

    /* ---------- Pestaña 3: usuarios ---------- */

    /* Avatar circular con foto corporativa y respaldo de iniciales.
       `userphoto.aspx` devuelve 200 con una silueta genérica cuando la persona
       no tiene foto, así que no basta con `onerror`: se compara el ancho
       natural para detectar la imagen por defecto y caer a las iniciales.

       La ruta es ABSOLUTA desde la raíz del sitio. Con `../_layouts/...` el
       navegador resuelve contra la carpeta de la página:
         /SiteAssets/SitePages/energia-intranet/pages/../_layouts/...  → 404
       `_layouts` vive en la raíz del sitio, no dentro de SiteAssets. */
    function raizSitio() {
        var s = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.siteUrl) || "";
        if (s) return String(s).replace(/\/+$/, "");
        try {
            if (window.APP_ENV && APP_ENV.siteUrl) {
                return String(APP_ENV.siteUrl).replace(/\/+$/, "");
            }
            var p = window.APP_ENV && APP_ENV.ruta;
            if (p) {
                var m = String(p).match(/^(\/sites\/[^\/]+)/i);
                if (m) return location.origin + m[1];
            }
        } catch (e) { /* se usa el origen como último recurso */ }
        return location.origin;
    }

    function avatarHtml(nombre, email, login, tam) {
        var semilla = String(email || login || nombre || "?");
        var iniciales = inicialesDe(nombre || email || login);
        var color = colorDe(semilla);
        var cuenta = encodeURIComponent(email || login || "");
        var src = raizSitio() + "/_layouts/15/userphoto.aspx?size=S&accountname=" + cuenta;
        var t = tam || 34;
        return '<span class="rd-avatar" style="--rd-av-size:' + t + 'px;'
            + "--rd-av-bg:" + color.fondo + ";--rd-av-fg:" + color.texto + '">'
            + '<span class="rd-avatar-ini" aria-hidden="true">' + esc(iniciales) + "</span>"
            + (cuenta
                ? '<img class="rd-avatar-img" src="' + esc(src) + '" alt="" loading="lazy"'
                    + ' referrerpolicy="no-referrer-when-downgrade"'
                    + ' data-avatar="' + esc(semilla) + '">'
                : "")
            + "</span>";
    }

    function inicialesDe(texto) {
        var t = String(texto || "").trim();
        if (!t) return "?";
        /* El tenant devuelve "Apellido, Nombre (Empresa)". Se toman la primera
           letra del apellido y la del nombre, en ese orden. */
        var limpio = t.replace(/\(.*?\)/g, "").trim();
        var partes = limpio.split(",").map(function (x) { return x.trim(); }).filter(Boolean);
        if (partes.length >= 2) {
            return (partes[0].charAt(0) + partes[1].charAt(0)).toUpperCase();
        }
        var palabras = limpio.split(/\s+/).filter(Boolean);
        if (palabras.length >= 2) {
            return (palabras[0].charAt(0) + palabras[1].charAt(0)).toUpperCase();
        }
        return limpio.slice(0, 2).toUpperCase();
    }

    /* Color estable derivado del identificador: la misma persona siempre
       tiene el mismo color, sin tabla que mantener. */
    function colorDe(semilla) {
        var paleta = [
            { fondo: "#E6F4F3", texto: "#0d6b68" },
            { fondo: "#E8F0F8", texto: "#1d4f7c" },
            { fondo: "#F2ECF6", texto: "#5b3570" },
            { fondo: "#FBEDF2", texto: "#8f1f4b" },
            { fondo: "#EAF5EB", texto: "#2C7A34" },
            { fondo: "#FDF2EC", texto: "#9A3B1B" }
        ];
        var h = 0;
        String(semilla || "?").split("").forEach(function (c) {
            h = (h * 31 + c.charCodeAt(0)) % 9973;
        });
        return paleta[h % paleta.length];
    }

    /* Etiqueta legible del grupo nativo, para los avisos de desfase. */
    function nombreGrupo(id) {
        var G = (API && API.GRUPOS_BOMBEO) || {};
        if (Number(id) === Number(G.registradores)) return "Bombeo Registradores";
        if (Number(id) === Number(G.supervisores)) return "Bombeo Supervisores";
        if (Number(id) === Number(G.administradores)) return "Bombeo Administradores";
        return "";
    }

    /* Marca visual cuando BomUsers y BomRoles/grupos no cuadran. Son avisos
       discretos: no impiden operar, pero el administrador los ve. */
    function alertasFila(u) {
        var html = "";
        if (!u.rolValido) {
            html += '<span class="rd-admin-alerta rd-admin-alerta-rol" title="'
                + esc(u.rolMotivo || "Rol no válido") + '">'
                + '<i class="fas fa-exclamation-triangle" aria-hidden="true"></i> Rol no válido</span>';
        }
        if (!u.grupoOk) {
            var real = u.grupoReal;
            var esperado = u.grupoEsperado;
            var detalle = "BomUsers dice «" + (u.Rol || "sin rol") + "» (esperado en "
                + (nombreGrupo(esperado) || "ningún grupo") + ") pero SharePoint tiene a la persona en "
                + (Array.isArray(real)
                    ? real.map(nombreGrupo).join(" y ")
                    : (nombreGrupo(real) || "ningún grupo"));
            html += '<button type="button" class="rd-admin-alerta rd-admin-alerta-grupo"'
                + ' data-admin-user-resync="' + esc(u.Id) + '" title="' + esc(detalle) + '">'
                + '<i class="fas fa-sync" aria-hidden="true"></i> Resincronizar</button>';
        }
        return html;
    }

    /* ---------- Pestaña 4: códigos Down y Standby ----------
       Administra la lista `BomCod`. Es independiente de usuarios, roles y
       permisos: no lee ni escribe BomUsers, BomRoles ni BomConfig.

       Los formularios operativos consumen esta lista por
       `SPApi.codigosSeleccionables()`, que solo devuelve ACTIVOS y del tipo
       pedido. Desactivar un código lo retira de las selecciones nuevas sin
       romper los registros históricos que ya lo usan. */

    var ETIQUETA_TIPO = {
        down: "Down",
        standby: "Standby",
        operativa: "Operativa",
        fuera: "Fuera de operación",
        ambos: "Ambos"
    };

    function cargarCodigos() {
        if (ui.codigosCargando) return;
        ui.codigosCargando = true;
        pintar();
        API.getCatalogoCodigos(true).then(function (cache) {
            ui.codigos = (cache && cache.lista) || [];
            ui.codigosCargando = false;
            pintar();
        }).catch(function (error) {
            ui.codigosCargando = false;
            ui.codigos = [];
            pintar();
            toast("No se pudo leer el catálogo: " + ((error && error.message) || error), "error");
        });
    }

    function codigosFiltrados() {
        var lista = ui.codigos || [];
        var q = normalizarTexto(ui.codigosFiltro);
        var partes = q ? q.split(" ") : [];
        return lista.filter(function (c) {
            if (ui.codigosTipo !== "todos" && c.tipo !== ui.codigosTipo) return false;
            if (ui.codigosEstado === "activos" && !c.activo) return false;
            if (ui.codigosEstado === "inactivos" && c.activo) return false;
            if (!partes.length) return true;
            var texto = normalizarTexto(c.codigo + " " + c.descripcion);
            return partes.every(function (p) { return texto.indexOf(p) !== -1; });
        });
    }

    function vistaCodigos() {
        if (ui.codigosCargando && ui.codigos === null) {
            return '<div class="rd-admin-cargando">'
                + '<i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i>'
                + "<span>Cargando el catálogo de códigos…</span></div>";
        }
        var todos = ui.codigos || [];
        var activos = todos.filter(function (c) { return c.activo; }).length;
        var inactivos = todos.length - activos;
        var filtrados = codigosFiltrados();

        var filas = filtrados.map(function (c) {
            var id = Number(c.itemId) || 0;
            return '<tr data-admin-cod-row="' + id + '"'
                + (c.activo ? "" : ' class="is-inactivo"') + ">"
                + '<td><code class="rd-admin-cod">' + esc(c.codigo) + "</code></td>"
                + "<td>" + esc(c.descripcion || "—") + "</td>"
                + '<td><span class="rd-admin-tag rd-admin-tag-' + esc(c.tipo) + '">'
                + esc(ETIQUETA_TIPO[c.tipo] || c.tipo) + "</span></td>"
                + '<td><button type="button" class="rd-admin-switch rd-admin-switch-mini'
                + (c.activo ? " is-on" : "") + '" data-admin-cod-activo="' + id + '"'
                + ' role="switch" aria-checked="' + (c.activo ? "true" : "false") + '"'
                + ' title="' + (c.activo ? "Desactivar" : "Activar") + '">'
                + '<span class="rd-admin-switch-bola"></span></button></td>'
                + '<td><button type="button" class="rd-admin-btn-mini"'
                + ' data-admin-cod-editar="' + id + '" title="Editar">'
                + '<i class="fas fa-pen" aria-hidden="true"></i></button></td>'
                + "</tr>";
        }).join("");

        var sinFilas = filtrados.length ? "" :
            '<tr><td colspan="5"><em>'
                + (todos.length ? "Ningún código coincide con el filtro."
                    : "El catálogo está vacío. Crea el primer código.")
                + "</em></td></tr>";

        var opcionesTipo = ["todos", "down", "standby", "operativa", "fuera"]
            .map(function (t) {
                return '<option value="' + t + '"'
                    + (ui.codigosTipo === t ? " selected" : "") + ">"
                    + (t === "todos" ? "Todos los tipos" : ETIQUETA_TIPO[t]) + "</option>";
            }).join("");

        var opcionesEstado = [["todos", "Todos"], ["activos", "Activos"],
            ["inactivos", "Inactivos"]].map(function (e) {
                return '<option value="' + e[0] + '"'
                    + (ui.codigosEstado === e[0] ? " selected" : "") + ">"
                    + e[1] + "</option>";
            }).join("");

        return ''
            + '<div class="rd-admin-usuarios-top">'
            + '  <span class="rd-admin-contador">' + activos + " activos · "
            + inactivos + " inactivos · " + todos.length + " en total</span>"
            + '  <div class="rd-admin-agregar rd-admin-buscar-cod">'
            + '    <i class="fas fa-search" aria-hidden="true"></i>'
            + '    <input type="text" id="rd-admin-cod-buscar" autocomplete="off"'
            + '      placeholder="Buscar por código o descripción…"'
            + '      value="' + esc(ui.codigosFiltro) + '"'
            + '      aria-label="Buscar código">'
            + "  </div>"
            + "</div>"
            + '<div class="rd-admin-cod-filtros">'
            + '  <select id="rd-admin-cod-tipo" aria-label="Filtrar por tipo">'
            + opcionesTipo + "</select>"
            + '  <select id="rd-admin-cod-estado" aria-label="Filtrar por estado">'
            + opcionesEstado + "</select>"
            + '  <button type="button" class="rd-admin-btn-mini rd-admin-btn-texto rd-admin-btn-nuevo"'
            + ' data-admin-cod-nuevo><i class="fas fa-plus" aria-hidden="true"></i>'
            + " Nuevo código</button>"
            + "</div>"
            + (ui.codigoEditando ? formularioCodigo() : "")
            + '<div class="rd-admin-tabla-wrap"><table class="rd-admin-tabla">'
            + "<thead><tr><th>Código</th><th>Descripción</th><th>Tipo</th>"
            + "<th>Estado</th><th>Acciones</th></tr></thead>"
            + "<tbody>" + filas + sinFilas + "</tbody></table></div>"
            + '<p class="rd-admin-nota"><i class="fas fa-info-circle" aria-hidden="true"></i>'
            + " Los códigos inactivos no aparecen en los formularios nuevos, pero se"
            + " conservan para interpretar los registros históricos. No se eliminan.</p>";
    }

    function formularioCodigo() {
        var c = ui.codigoEditando || {};
        var esNuevo = !c.itemId;
        var opciones = ["down", "standby", "operativa", "fuera", "ambos"]
            .map(function (t) {
                return '<option value="' + t + '"'
                    + (String(c.tipo || "down") === t ? " selected" : "") + ">"
                    + ETIQUETA_TIPO[t] + "</option>";
            }).join("");
        /* Formulario real: <form novalidate> para que el navegador no muestre
           su burbuja nativa (queda fuera de la identidad de la intranet) y
           `required` para que `:user-invalid` marque el campo SOLO después de
           que el usuario interactuó. El botón Guardar nunca se deshabilita:
           si está vacío, el envío mueve el foco al primer campo inválido.

           ALINEACIÓN: el texto del label va SIEMPRE dentro de un único
           `<span class="rd-admin-cod-lbl">`. El `label` es flex-column, así que
           un nodo de texto suelto y el `<span>*</span>` se convertían en DOS
           ítems flex: el asterisco caía a una segunda línea y empujaba el
           input a la tercera. Por eso los campos quedaban desalineados. */
        return ''
            + '<form class="rd-admin-cod-form" data-admin-cod-form novalidate'
            + ' aria-labelledby="rd-cod-form-titulo">'
            + '  <h4 id="rd-cod-form-titulo">'
            + (esNuevo ? "Nuevo código" : "Editar código") + "</h4>"
            + '  <div class="rd-admin-cod-form-filas">'

            + '    <label class="rd-admin-cod-campo" for="rd-cod-codigo">'
            + '      <span class="rd-admin-cod-lbl">Código'
            + '        <span aria-hidden="true">*</span></span>'
            + '      <input type="text" id="rd-cod-codigo" name="codigo" maxlength="20"'
            + '        value="' + esc(c.codigo || "") + '" required'
            + '        data-admin-cod-f="codigo" data-error="rd-cod-codigo-error"'
            + (esNuevo ? "" : " readonly") + ' placeholder="Ej. 6101"'
            + '        autocomplete="off" spellcheck="false" enterkeyhint="next">'
            + '      <span class="rd-admin-cod-error" id="rd-cod-codigo-error">'
            + '        <span role="img" aria-label="Error">&#10060;</span>'
            + "        El código es obligatorio.</span></label>"

            + '    <label class="rd-admin-cod-campo" for="rd-cod-desc">'
            + '      <span class="rd-admin-cod-lbl">Descripción'
            + '        <span aria-hidden="true">*</span></span>'
            + '      <input type="text" id="rd-cod-desc" name="descripcion" maxlength="255"'
            + '        value="' + esc(c.descripcion || "") + '" required'
            + '        data-admin-cod-f="descripcion" data-error="rd-cod-desc-error"'
            + '        placeholder="Falla eléctrica · disparo MCC"'
            + '        autocomplete="off" enterkeyhint="next">'
            + '      <span class="rd-admin-cod-error" id="rd-cod-desc-error">'
            + '        <span role="img" aria-label="Error">&#10060;</span>'
            + "        La descripción es obligatoria.</span></label>"

            + '    <label class="rd-admin-cod-campo" for="rd-cod-tipo">'
            + '      <span class="rd-admin-cod-lbl">Tipo</span>'
            + '      <select id="rd-cod-tipo" name="tipo" data-admin-cod-f="tipo">'
            + opciones + "</select></label>"

            + '    <label class="rd-admin-cod-campo" for="rd-cod-orden">'
            + '      <span class="rd-admin-cod-lbl">Orden</span>'
            + '      <input type="number" id="rd-cod-orden" name="orden" min="0" max="9999"'
            + '        data-admin-cod-f="orden" inputmode="numeric"'
            + '        value="' + esc(c.orden == null ? "" : c.orden) + '"></label>'

            + "  </div>"
            + '  <p class="rd-admin-cod-ayuda">Los campos marcados con '
            + '<span aria-hidden="true">*</span> son obligatorios.</p>'
            + '  <label class="rd-admin-cod-check" for="rd-cod-activo">'
            + '    <input type="checkbox" id="rd-cod-activo" name="activo"'
            + '      data-admin-cod-f="activo"'
            + (c.activo !== false ? " checked" : "") + ">"
            + "    <span>Activo (disponible en registros nuevos)</span></label>"
            + '  <div class="rd-admin-cod-form-btns">'
            + '    <button type="button" class="rd-admin-btn-mini rd-admin-btn-texto"'
            + '      data-admin-cod-cancelar>Cancelar</button>'
            + '    <button type="submit" class="rd-admin-btn-mini rd-admin-btn-texto'
            + ' rd-admin-btn-primario" data-admin-cod-guardar>'
            + '<i class="fas fa-check" aria-hidden="true"></i> Guardar</button>'
            + "  </div></form>";
    }

    function vistaUsuarios() {
        var users = (ui.datos.usuarios || []);
        var roles = (ui.datos.roles || []);
        var yo = (ui.datos.permisos && ui.datos.permisos.usuario
            && ui.datos.permisos.usuario.LoginName) || "";
        var yoNorm = String(yo).toLowerCase().replace(/^i:0#\.f\|membership\|/, "");

        var filas = users.map(function (u) {
            var rol = String(u.Rol || "");
            var esYo = String(u.LoginName || "").toLowerCase()
                .replace(/^i:0#\.f\|membership\|/, "") === yoNorm && yoNorm !== "";
            /* Si el Rol guardado no existe en BomRoles se ofrece igualmente
               como opción: quitarlo del <select> haría que el control mostrara
               otro valor y el administrador creyera que ya está corregido. */
            var rolEnCatalogo = roles.filter(function (r) {
                return String(r.rol).toLowerCase() === rol.toLowerCase();
            })[0];
            var opciones = '<option value=""' + (!rol ? " selected" : "") + ">(sin rol)</option>"
                + (rol && !rolEnCatalogo
                    ? '<option value="' + esc(rol) + '" selected disabled>'
                        + esc(rol) + " (no existe)</option>"
                    : "")
                + roles.map(function (r) {
                    var sel = String(r.rol).toLowerCase() === rol.toLowerCase();
                    /* En mi propia fila el rol Administrador queda fijo: quitármelo
                       me dejaría fuera del panel sin forma de volver. */
                    var bloq = esYo && !sel;
                    return '<option value="' + esc(r.rol) + '"' + (sel ? " selected" : "")
                        + (bloq ? " disabled" : "") + ">" + esc(r.rol) + "</option>";
                }).join("");
            var activo = String(u.Activo || "").toLowerCase() !== "no";
            var tip = esYo ? ' title="No puedes quitarte tu propio acceso"' : "";
            return '<tr data-admin-user-row="' + esc(u.Id) + '"'
                + (u.rolValido && u.grupoOk ? "" : ' class="is-inconsistente"') + ">"
                + '<td><div class="rd-admin-persona">'
                + avatarHtml(u.Persona || u.Title, u.Email, u.LoginName, 34)
                + '<div class="rd-admin-persona-txt">'
                + "<b>" + esc(u.Title || u.Persona || "—")
                + (esYo ? ' <span class="rd-admin-yo">tú</span>' : "") + "</b>"
                + '<span class="rd-admin-mail">' + esc(u.Email || "") + "</span>"
                + alertasFila(u)
                + "</div></div></td>"
                + '<td><select data-admin-user-rol="' + esc(u.Id) + '"'
                + (esYo ? ' aria-describedby="rd-admin-tip-yo"' : "") + ">"
                + opciones + "</select></td>"
                + '<td><button type="button" class="rd-admin-switch rd-admin-switch-mini'
                + (activo ? " is-on" : "") + '" data-admin-user-activo="' + esc(u.Id) + '"'
                + ' role="switch" aria-checked="' + (activo ? "true" : "false") + '"'
                + (esYo ? " disabled" : "") + tip + ">"
                + '<span class="rd-admin-switch-bola"></span></button></td>'
                + '<td><button type="button" class="rd-admin-btn-mini rd-admin-btn-peligro"'
                + ' data-admin-user-borrar="' + esc(u.Id) + '"'
                + (esYo ? ' disabled title="No puedes quitarte tu propio acceso"' : ' title="Quitar acceso"')
                + ">"
                + '<i class="fas fa-user-minus" aria-hidden="true"></i></button></td>'
                + "</tr>";
        }).join("");

        var n = users.length;
        return ''
            + '<div class="rd-admin-usuarios-top">'
            + '  <span class="rd-admin-contador">' + n
            + (n === 1 ? " usuario registrado" : " usuarios registrados") + "</span>"
            + '  <div class="rd-admin-agregar">'
            + '    <i class="fas fa-search" aria-hidden="true"></i>'
            + '    <input type="text" id="rd-admin-agregar-input" autocomplete="off"'
            + '      placeholder="Buscar o agregar persona…"'
            + '      aria-label="Buscar persona en la lista o agregarla desde el directorio"'
            + '      aria-autocomplete="list" aria-expanded="false">'
            + '    <div class="rd-admin-dropdown" data-admin-dropdown hidden></div>'
            + "  </div>"
            + "</div>"
            + '<p class="rd-admin-intro rd-admin-intro-compacta">Filtra la lista escribiendo un '
            + "nombre o correo. Con <b>3 letras</b> también busca en el directorio para "
            + "agregar a quien falte (entra como <b>SoloVista</b>). Quien <b>no</b> esté "
            + "en esta lista entra en <b>solo lectura</b>.</p>"
            + '<table class="rd-admin-tabla"><thead><tr>'
            + "<th>Persona</th><th>Rol</th><th>Activo</th><th></th>"
            + "</tr></thead><tbody>"
            + (filas || '<tr><td colspan="4"><em>Sin usuarios registrados</em></td></tr>')
            + "</tbody></table>";
    }

    /* ------------------------------------------------------------------
       Interacción
       ------------------------------------------------------------------ */

    function enlazar(raiz) {
        raiz.addEventListener("click", function (ev) {
            var t = ev.target;

            var tab = t.closest("[data-admin-tab]");
            if (tab) { seleccionarSeccion(tab.getAttribute("data-admin-tab")); return; }

            var sw = t.closest("[data-admin-switch]");
            if (sw) { alternarGlobal(sw.getAttribute("data-admin-switch")); return; }

            var perm = t.closest("[data-admin-perm]");
            if (perm) { alternarPermiso(perm.getAttribute("data-admin-perm")); return; }

            var rolItem = t.closest("[data-admin-rol]");
            if (rolItem) { seleccionarRol(rolItem.getAttribute("data-admin-rol")); return; }

            if (t.closest("[data-admin-rol-nuevo]")) {
                ui.rolEditando = {
                    id: 0, rol: "", descripcion: "", puedeRegistrar: true,
                    puedeEditarExistentes: false, puedeEditarDiagrama: false,
                    puedeCambiarEstadoEnProceso: false,
                    puedeGestionarMontajeYDesmontaje: false,
                    puedeGestionarCondicionTecnica: false,
                    soloVista: false, tajos: [], esSistema: false
                };
                pintar();
                var n = document.getElementById("rd-admin-rol-nombre");
                if (n) n.focus();
                return;
            }

            if (t.closest("[data-admin-rol-guardar]")) { guardarRol(); return; }
            if (t.closest("[data-admin-rol-eliminar]")) { eliminarRol(); return; }

            var uAct = t.closest("[data-admin-user-activo]");
            if (uAct) {
                alternarUsuarioActivo(uAct.getAttribute("data-admin-user-activo"), uAct);
                return;
            }

            var uResync = t.closest("[data-admin-user-resync]");
            if (uResync) {
                resincronizarUsuario(uResync.getAttribute("data-admin-user-resync"), uResync);
                return;
            }

            var uDel = t.closest("[data-admin-user-borrar]");
            if (uDel) { borrarUsuario(uDel.getAttribute("data-admin-user-borrar")); return; }

            var uAdd = t.closest("[data-admin-add-persona]");
            if (uAdd) { agregarPersona(uAdd); return; }

            if (t.closest("[data-admin-cod-nuevo]")) {
                ui.codigoEditando = {
                    itemId: 0, codigo: "", descripcion: "", tipo: "down",
                    activo: true, orden: null
                };
                pintar();
                var ci = document.getElementById("rd-cod-codigo");
                if (ci) ci.focus();
                return;
            }
            if (t.closest("[data-admin-cod-cancelar]")) {
                ui.codigoEditando = null; pintar(); return;
            }
            if (t.closest("[data-admin-cod-guardar]")) { guardarCodigo(); return; }

            var cEd = t.closest("[data-admin-cod-editar]");
            if (cEd) { editarCodigo(Number(cEd.getAttribute("data-admin-cod-editar"))); return; }

            var cAct = t.closest("[data-admin-cod-activo]");
            if (cAct) {
                alternarCodigoActivo(Number(cAct.getAttribute("data-admin-cod-activo")), cAct);
                return;
            }
        });

        /* Los cambios de texto del rol se guardan en el borrador en memoria. */
        raiz.addEventListener("input", function (ev) {
            /* Buscador de códigos: filtra en vivo sobre la lista ya cargada. */
            if (ev.target.id === "rd-admin-cod-buscar") {
                ui.codigosFiltro = String(ev.target.value || "");
                pintar();
                var vuelta = document.getElementById("rd-admin-cod-buscar");
                if (vuelta) {
                    vuelta.focus();
                    try { vuelta.setSelectionRange(vuelta.value.length, vuelta.value.length); }
                    catch (e) { /* type=search en algunos navegadores */ }
                }
                return;
            }
            var cf = ev.target.getAttribute && ev.target.getAttribute("data-admin-cod-f");
            if (cf && ui.codigoEditando) {
                if (cf === "activo") ui.codigoEditando.activo = !!ev.target.checked;
                else ui.codigoEditando[cf] = ev.target.value;
                return;
            }
            var f = ev.target.getAttribute && ev.target.getAttribute("data-admin-f");
            if (!f || !ui.rolEditando) return;
            if (f === "tajos") {
                ui.rolEditando.tajos = String(ev.target.value || "")
                    .split(",").map(function (x) { return x.trim(); }).filter(Boolean);
            } else {
                ui.rolEditando[f] = ev.target.value;
            }
        });

        raiz.addEventListener("change", function (ev) {
            /* Filtros del catálogo de códigos. */
            if (ev.target.id === "rd-admin-cod-tipo") {
                ui.codigosTipo = ev.target.value; pintar(); return;
            }
            if (ev.target.id === "rd-admin-cod-estado") {
                ui.codigosEstado = ev.target.value; pintar(); return;
            }
            var cf = ev.target.getAttribute && ev.target.getAttribute("data-admin-cod-f");
            if (cf && ui.codigoEditando) {
                if (cf === "activo") ui.codigoEditando.activo = !!ev.target.checked;
                else ui.codigoEditando[cf] = ev.target.value;
                return;
            }
            var sel = ev.target.getAttribute && ev.target.getAttribute("data-admin-user-rol");
            if (sel) { cambiarRolUsuario(sel, ev.target.value, ev.target); return; }
        });

        raiz.addEventListener("keydown", function (ev) {
            if (ev.target.id === "rd-admin-agregar-input" && ev.key === "Enter") {
                ev.preventDefault();
            }
            /* Enter en un campo del formulario de códigos envía el formulario;
               Escape lo cancela sin guardar. */
            if (ev.target.closest && ev.target.closest("[data-admin-cod-form]")) {
                if (ev.key === "Escape") {
                    ev.preventDefault();
                    ui.codigoEditando = null;
                    pintar();
                }
            }
        });

        /* El formulario de códigos se envía con Enter o con el botón Guardar.
           `novalidate` evita la burbuja nativa del navegador; la validez se
           comprueba aquí y se enfoca el primer campo inválido para que su
           mensaje se anuncie. */
        raiz.addEventListener("submit", function (ev) {
            var form = ev.target.closest && ev.target.closest("[data-admin-cod-form]");
            if (!form) return;
            ev.preventDefault();
            guardarCodigo();
        });
    }

    /* ------------------------------------------------------------------
       Acciones del catálogo de códigos
       ------------------------------------------------------------------ */

    function editarCodigo(itemId) {
        var c = (ui.codigos || []).filter(function (x) {
            return Number(x.itemId) === Number(itemId);
        })[0];
        if (!c) { toast("Ese código ya no está en el catálogo.", "aviso"); return; }
        ui.codigoEditando = {
            itemId: c.itemId, codigo: c.codigo, descripcion: c.descripcion,
            tipo: c.tipo, activo: c.activo, orden: c.orden
        };
        pintar();
    }

    function guardarCodigo() {
        var c = ui.codigoEditando;
        if (!c) return;
        var codigo = String(c.codigo || "").trim();
        var desc = String(c.descripcion || "").trim();

        /* Validación con la API nativa del formulario: marca `:user-invalid`
           en los campos vacíos (el CSS los resalta y muestra el mensaje) y
           enfoca el primero, para que el lector de pantalla lo anuncie. */
        var form = document.querySelector("[data-admin-cod-form]");
        if (form && typeof form.reportValidity === "function") {
            if (!form.checkValidity()) {
                form.reportValidity();
                var malo = form.querySelector(":user-invalid, :invalid");
                if (malo && malo.focus) malo.focus();
                return;
            }
        }
        if (!codigo) { toast("El código no puede estar vacío.", "aviso"); return; }
        if (!desc) { toast("La descripción no puede estar vacía.", "aviso"); return; }

        /* Duplicado ANTES de llamar a SharePoint: el aviso es inmediato y no
           gasta una petición. La capa REST lo vuelve a comprobar, así que un
           cambio hecho por otra persona entre medias tampoco se cuela. */
        var clave = codigo.toLowerCase();
        var choque = (ui.codigos || []).filter(function (x) {
            return String(x.codigo).trim().toLowerCase() === clave
                && Number(x.itemId) !== Number(c.itemId || 0);
        })[0];
        if (choque) {
            toast("Ya existe el código «" + choque.codigo + "» ("
                + (ETIQUETA_TIPO[choque.tipo] || choque.tipo) + "). "
                + "No se permiten duplicados.", "error");
            var campoCodigo = document.getElementById("rd-cod-codigo");
            if (campoCodigo) { campoCodigo.focus(); campoCodigo.select(); }
            return;
        }

        var btn = document.querySelector("[data-admin-cod-guardar]");
        if (btn) {
            btn.disabled = true;
            btn.setAttribute("aria-busy", "true");
            btn.innerHTML = '<i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i> Guardando…';
        }

        API.guardarCodigoBombeo({
            codigo: codigo, descripcion: desc, tipo: c.tipo,
            activo: c.activo !== false, orden: c.orden
        }, c.itemId || 0).then(function () {
            ui.codigoEditando = null;
            ui.codigos = null;
            toast(c.itemId ? "Código actualizado." : "Código creado.", "ok");
            cargarCodigos();
            /* Los desplegables del formulario operativo abierto se refrescan
               solos: escuchan el evento `bomcod:cambio`. */
        }).catch(function (error) {
            toast(String((error && error.message) || error), "error");
            if (btn) {
                btn.disabled = false;
                btn.removeAttribute("aria-busy");
                btn.innerHTML = '<i class="fas fa-check" aria-hidden="true"></i> Guardar';
            }
        });
    }

    function alternarCodigoActivo(itemId, control) {
        var c = (ui.codigos || []).filter(function (x) {
            return Number(x.itemId) === Number(itemId);
        })[0];
        if (!c) return;
        var nuevo = !c.activo;

        /* Desactivar un código en uso no rompe históricos, pero conviene
           avisar: deja de estar disponible para registros nuevos. */
        var pregunta = nuevo
            ? "¿Reactivar el código «" + c.codigo + "»? Volverá a aparecer en los formularios."
            : "¿Desactivar el código «" + c.codigo + "»? Dejará de aparecer en los "
                + "formularios nuevos, pero los registros históricos que lo usan se conservan.";

        confirmar({
            titulo: nuevo ? "Reactivar código" : "Desactivar código",
            texto: pregunta,
            confirmar: nuevo ? "Reactivar" : "Desactivar",
            tipo: nuevo ? "ok" : "aviso"
        }).then(function (ok) {
            if (!ok) return;
            if (control) control.disabled = true;
            API.activarCodigoBombeo(itemId, nuevo).then(function () {
                c.activo = nuevo;
                ui.codigos = null;
                toast(nuevo ? "Código reactivado." : "Código desactivado.", "ok");
                cargarCodigos();
            }).catch(function (error) {
                if (control) control.disabled = false;
                toast("No se pudo cambiar el estado: "
                    + ((error && error.message) || error), "error");
            });
        });
    }

    /* ------------------------------------------------------------------
       Sincronización de aria-invalid con :user-invalid
       ------------------------------------------------------------------
       `:user-invalid` es un estado visual: el lector de pantalla no lo ve.
       Este puente copia ese estado a `aria-invalid` y enlaza el mensaje de
       error con `aria-describedby` SOLO mientras el campo es inválido — si
       se referenciara siempre en el marcado, el lector leería el error desde
       la carga de la página, cuando el campo aún no se ha tocado.

       Se inicializa una vez y se engancha a nivel de documento para que
       siga funcionando aunque el panel se repinte entero. */
    var invalidFlagged = typeof WeakSet === "function" ? new WeakSet() : null;

    function enlazarError(el, mostrar) {
        var id = el.getAttribute("data-error");
        if (!id) return;
        var ids = String(el.getAttribute("aria-describedby") || "")
            .split(/\s+/).filter(function (x) { return x && x !== id; });
        if (mostrar) ids.push(id);
        if (ids.length) el.setAttribute("aria-describedby", ids.join(" "));
        else el.removeAttribute("aria-describedby");
    }

    function sincronizarAria(el) {
        if (!el || !el.matches) return;
        if (!el.matches("[data-admin-cod-f]")) return;
        if (!el.matches("input, select, textarea")) return;
        var invalido = false;
        try { invalido = el.matches(":user-invalid"); } catch (e) { invalido = false; }
        if (invalido) {
            el.setAttribute("aria-invalid", "true");
            enlazarError(el, true);
            if (invalidFlagged) invalidFlagged.add(el);
        } else {
            el.setAttribute("aria-invalid", "false");
            enlazarError(el, false);
            if (invalidFlagged) invalidFlagged.delete(el);
        }
    }

    function iniciarAria() {
        if (iniciarAria.hecho) return;
        iniciarAria.hecho = true;
        document.addEventListener("blur", function (e) {
            if (e.target && e.target.closest && e.target.closest("[data-admin-cod-form]")) {
                sincronizarAria(e.target);
            }
        }, true);
        document.addEventListener("input", function (e) {
            if (e.target && e.target.getAttribute && e.target.getAttribute("aria-invalid")) {
                sincronizarAria(e.target);
            }
        });
        document.addEventListener("invalid", function (e) {
            sincronizarAria(e.target);
        }, true);
    }

    function alternarGlobal(clave) {
        var cfg = ui.datos.config || {};
        var campo = clave === "lectura" ? "LecturaGlobal" : "EscrituraGlobal";
        var actual = String(cfg[campo] || "Si").toLowerCase() === "si";
        var nuevo = actual ? "No" : "Si";
        var cuerpo = {};
        cuerpo[campo] = nuevo;
        API.actualizarConfigBombeo(cuerpo).then(function () {
            if (!ui.datos.config) ui.datos.config = {};
            ui.datos.config[campo] = nuevo;
            pintar();
            toast(campo === "EscrituraGlobal"
                ? (nuevo === "Si" ? "Escritura habilitada en toda la app." : "Escritura pausada en toda la app.")
                : (nuevo === "Si" ? "Lectura habilitada." : "Lectura restringida."), "ok");
        }).catch(function (error) {
            toast("No se pudo cambiar: " + ((error && error.message) || error), "error");
        });
    }

    function alternarPermiso(clave) {
        if (!ui.rolEditando) return;
        /* «Solo vista» es excluyente: al encenderlo se apagan los demás. */
        if (clave === "soloVista") {
            ui.rolEditando.soloVista = !ui.rolEditando.soloVista;
            if (ui.rolEditando.soloVista) {
                ui.rolEditando.puedeRegistrar = false;
                ui.rolEditando.puedeEditarExistentes = false;
                ui.rolEditando.puedeEditarDiagrama = false;
                ui.rolEditando.puedeGestionarMontajeYDesmontaje = false;
                ui.rolEditando.puedeGestionarCondicionTecnica = false;
                ui.rolEditando.puedeEditarPlanTelemetria = false;
                ui.rolEditando.puedeRegistrarAvanceTelemetria = false;
                ui.rolEditando.puedeGestionarEntregablesTelemetria = false;
                ui.rolEditando.puedeGestionarRecepcionesTelemetria = false;
                ui.rolEditando.puedeImportarTelemetria = false;
            }
        } else {
            ui.rolEditando[clave] = !ui.rolEditando[clave];
            if (ui.rolEditando[clave]) ui.rolEditando.soloVista = false;
        }
        pintar();
    }

    function seleccionarRol(nombre) {
        var r = (ui.datos.roles || []).filter(function (x) {
            return String(x.rol).toLowerCase() === String(nombre).toLowerCase();
        })[0];
        if (!r) return;
        var fila = (ui.datos.usuarios || []).filter(function (u) {
            return String(u.Rol || "").toLowerCase() === String(nombre).toLowerCase();
        }).length;
        ui.rolEditando = {
            id: r.id || 0,
            rol: r.rol,
            descripcion: r.descripcion,
            puedeRegistrar: !!r.puedeRegistrar,
            puedeEditarExistentes: !!r.puedeEditarExistentes,
            puedeEditarDiagrama: !!r.puedeEditarDiagrama,
            puedeCambiarEstadoEnProceso: !!r.puedeCambiarEstadoEnProceso,
            puedeGestionarMontajeYDesmontaje: !!r.puedeGestionarMontajeYDesmontaje,
            puedeGestionarCondicionTecnica: !!r.puedeGestionarCondicionTecnica,
            puedeVerTelemetria: !!r.puedeVerTelemetria,
            puedeEditarPlanTelemetria: !!r.puedeEditarPlanTelemetria,
            puedeRegistrarAvanceTelemetria: !!r.puedeRegistrarAvanceTelemetria,
            puedeGestionarEntregablesTelemetria: !!r.puedeGestionarEntregablesTelemetria,
            puedeGestionarRecepcionesTelemetria: !!r.puedeGestionarRecepcionesTelemetria,
            puedeImportarTelemetria: !!r.puedeImportarTelemetria,
            puedeExportarTelemetria: !!r.puedeExportarTelemetria,
            soloVista: !!r.soloVista,
            tajos: (r.tajos || []).slice(),
            esSistema: !!r.esSistema
        };
        ui.rolEditando.__usuarios = fila;
        pintar();
    }

    function guardarRol() {
        var r = ui.rolEditando;
        if (!r) return;
        var nombre = String(r.rol || "").trim();
        if (!nombre) { toast("El rol necesita un nombre.", "aviso"); return; }
        /* El nombre es la clave que BomUsers.Rol referencia: un duplicado
           dejaría a dos roles con permisos distintos y el mismo nombre, y la
           resolución de getPermisosBombeo() tomaría uno al azar. */
        var duplicado = (ui.datos.roles || []).filter(function (x) {
            return String(x.rol || "").trim().toLowerCase() === nombre.toLowerCase()
                && Number(x.id) !== Number(r.id || 0);
        })[0];
        if (duplicado) {
            toast("Ya existe un rol llamado «" + duplicado.rol + "». Usa otro nombre.", "error");
            return;
        }
        var si = function (v) { return v ? "Si" : "No"; };
        var datos = {
            "Title": nombre,
            "Descripcion": String(r.descripcion || ""),
            "PuedeRegistrar": si(r.puedeRegistrar),
            "PuedeEditarExistentes": si(r.puedeEditarExistentes),
            "PuedeEditarDiagrama": si(r.puedeEditarDiagrama),
            "PuedeCambiarEstadoEnProceso": si(r.puedeCambiarEstadoEnProceso),
            "PuedeGestionarMontajeYDesmontaje": si(r.puedeGestionarMontajeYDesmontaje),
            "PuedeGestionarCondicionTecnica": si(r.puedeGestionarCondicionTecnica),
            /* Permisos del módulo de Telemetría (v17.81). */
            "PuedeVerTelemetria": si(r.puedeVerTelemetria),
            "PuedeEditarPlanTelemetria": si(r.puedeEditarPlanTelemetria),
            "PuedeRegistrarAvanceTelemetria": si(r.puedeRegistrarAvanceTelemetria),
            "PuedeGestionarEntregablesTelemetria": si(r.puedeGestionarEntregablesTelemetria),
            "PuedeGestionarRecepcionesTelemetria": si(r.puedeGestionarRecepcionesTelemetria),
            "PuedeImportarTelemetria": si(r.puedeImportarTelemetria),
            "PuedeExportarTelemetria": si(r.puedeExportarTelemetria),
            "SoloVista": si(r.soloVista),
            "TajosPermitidos": (r.tajos || []).join(","),
            "EsSistema": r.id ? undefined : "No"
        };
        if (!r.id) delete datos.EsSistema;
        API.guardarRolBombeo(datos, r.id || 0).then(function (res) {
            if (res && res.aviso) setTimeout(function () { toast(res.aviso, "aviso"); }, 80);
            toast(r.id ? "Rol actualizado." : "Rol «" + nombre + "» creado.", "ok");
            ui.rolEditando = null;
            return cargar();
        }).catch(function (error) {
            toast("No se pudo guardar el rol: " + ((error && error.message) || error), "error");
            /* No dejar el borrador como si el permiso hubiera quedado
               persistido: se descarta la edición y se relee SharePoint. */
            ui.rolEditando = null;
            return cargar();
        });
    }

    function eliminarRol() {
        var r = ui.rolEditando;
        if (!r || !r.id) return;
        if (r.esSistema) { toast("Los roles del sistema no se eliminan.", "aviso"); return; }
        /* Se cuenta el uso real antes de preguntar: si hay gente asignada, el
           borrado dejaría a esas personas en solo lectura sin aviso. La misma
           comprobación vive en SPApi.eliminarRolBombeo(), así que ni la consola
           puede saltársela. */
        var clave = String(r.rol || "").toLowerCase();
        var enUso = Number((ui.datos.rolesUso || {})[clave] || 0);
        if (enUso > 0) {
            toast("No se puede eliminar «" + r.rol + "»: " + enUso
                + (enUso === 1 ? " usuario lo tiene" : " usuarios lo tienen")
                + " asignado. Reasígnalos primero.", "error");
            return;
        }
        confirmar({
            titulo: "¿Eliminar el rol «" + r.rol + "»?",
            texto: "Nadie lo tiene asignado. Esta acción no se puede deshacer.",
            aceptar: "Eliminar rol",
            cancelar: "Cancelar",
            peligro: true,
            icono: "fa-trash"
        }).then(function (ok) {
            if (!ok) return;
            API.eliminarRolBombeo(r.id).then(function () {
                toast("Rol eliminado.", "ok");
                ui.rolEditando = null;
                return cargar();
            }).catch(function (error) {
                toast("No se pudo eliminar: " + ((error && error.message) || error), "error");
            });
        });
    }

    /* ------------------------------------------------------------------
       Guardado estricto de usuarios
       ------------------------------------------------------------------
       Regla: la UI NO se adelanta a SharePoint. El control queda bloqueado
       con un indicador mientras se escribe, y solo se confirma cuando la
       relectura de BomUsers trae el valor Y la membresía nativa quedó en el
       grupo que toca. Si algo falla se REVIERTE al valor anterior con el
       detalle técnico real.

       Antes, `cambiarRolUsuario` pintaba «Rol actualizado» en el `.then` del
       POST: un MERGE que SharePoint aceptaba pero no persistía (o cuya
       sincronización de grupos no llegaba ni a ejecutarse porque el
       LoginName iba vacío) se mostraba como éxito. Ese era el falso positivo.
       ------------------------------------------------------------------ */

    /* Valida que el rol exista de verdad en el catálogo cargado. Se compara
       contra la clave del rol, no contra texto libre: un alias o una errata
       dejaría al usuario en solo lectura sin que nadie lo supiera. */
    function validarRol(rol) {
        if (!rol) return { ok: true, motivo: "" };
        var existe = (ui.datos.roles || []).some(function (r) {
            return String(r.rol) === String(rol);
        });
        return existe
            ? { ok: true, motivo: "" }
            : { ok: false, motivo: "El rol «" + rol + "» no existe en BomRoles." };
    }

    function marcarGuardando(control, activo) {
        if (!control) return;
        if (activo) {
            control.__prevDisabled = control.disabled;
            control.disabled = true;
            control.classList.add("is-guardando");
            var padre = control.parentNode;
            if (padre && !padre.querySelector(".rd-admin-guardando")) {
                var s = document.createElement("span");
                s.className = "rd-admin-guardando";
                s.innerHTML = '<i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i>';
                padre.appendChild(s);
            }
        } else {
            control.disabled = !!control.__prevDisabled;
            control.classList.remove("is-guardando");
            var p2 = control.parentNode;
            var sp = p2 && p2.querySelector(".rd-admin-guardando");
            if (sp) sp.parentNode.removeChild(sp);
        }
    }

    function cambiarRolUsuario(id, rol, control) {
        var u = (ui.datos.usuarios || []).filter(function (x) {
            return Number(x.Id) === Number(id);
        })[0];
        if (!u) return;
        var anterior = String(u.Rol || "");

        var v = validarRol(rol);
        if (!v.ok) {
            if (control) control.value = anterior;
            toast(v.motivo + " Elige un rol del catálogo.", "error");
            return;
        }
        if (String(rol) === anterior) return;

        marcarGuardando(control, true);
        API.guardarUsuarioBombeo({ "Rol": rol }, Number(id) || 0).then(function (res) {
            var fila = (res && res.fila) || {};
            var real = String(fila.Rol || "");
            var grupo = (res && res.grupo) || {};
            u.Rol = real || rol;
            apiInvalidarTodo();
            /* El grupo nativo es parte del contrato: si no cuajó, el dato
               está guardado pero la persona conserva (o pierde) escritura
               nativa. Se avisa en vez de decir «listo». */
            if (!grupo.ok && grupo.destino !== 0) {
                toast("Rol guardado, pero los grupos no quedaron como corresponde"
                    + " (esperado: " + (nombreGrupo(grupo.destino) || "") + "). Usa «Resincronizar».", "aviso");
            } else if (!grupo.ok) {
                toast("Rol guardado a «" + u.Rol + "», pero la persona sigue en "
                    + ((grupo.reales || []).map(nombreGrupo).filter(Boolean).join(" y ") || "un grupo")
                    + ". Usa «Resincronizar».", "aviso");
            } else {
                toast("Rol actualizado a «" + u.Rol + "». Verificado en SharePoint.", "ok");
            }
            return cargar();
        }).catch(function (error) {
            /* La escritura pudo llegar a SharePoint aunque la lectura de
               verificación fallara. Antes de revertir se relee la fila: si el
               rol real ya es el pedido, no hay nada que revertir. */
            return API.leerFilaUsuario(Number(id) || 0).then(function (filaReal) {
                var aplicado = filaReal
                    && String(filaReal.Rol || "").toLowerCase() === String(rol).toLowerCase();
                if (aplicado) {
                    u.Rol = String(filaReal.Rol || rol);
                    apiInvalidarTodo();
                    toast("Rol actualizado a «" + u.Rol + "».", "ok");
                    return cargar();
                }
                u.Rol = anterior;
                if (control) control.value = anterior;
                toast("No se guardó el rol: " + ((error && error.message) || error)
                    + " Se revirtió a «" + (anterior || "sin rol") + "».", "error");
                return cargar();
            }).catch(function () {
                u.Rol = anterior;
                if (control) control.value = anterior;
                toast("No se guardó el rol: " + ((error && error.message) || error)
                    + " Se revirtió a «" + (anterior || "sin rol") + "».", "error");
                return cargar();
            });
        }).then(function () {
            if (control) marcarGuardando(control, false);
        });
    }

    function alternarUsuarioActivo(id, control) {
        var u = (ui.datos.usuarios || []).filter(function (x) {
            return Number(x.Id) === Number(id);
        })[0];
        if (!u) return;
        var previo = String(u.Activo || "Si");
        var activo = previo.toLowerCase() !== "no";
        var nuevo = activo ? "No" : "Si";

        marcarGuardando(control, true);
        API.guardarUsuarioBombeo({ "Activo": nuevo }, Number(id) || 0).then(function (res) {
            var fila = (res && res.fila) || {};
            var real = String(fila.Activo || "");
            var grupo = (res && res.grupo) || {};
            u.Activo = real || nuevo;
            apiInvalidarTodo();
            if (!grupo.ok) {
                toast("Cambio guardado, pero los grupos no quedaron como corresponde"
                    + (grupo.destino ? " (esperado: " + (nombreGrupo(grupo.destino) || "") + ")" : "")
                    + ". Usa «Resincronizar».", "aviso");
            } else {
                toast(real === "Si" ? "Acceso activado." : "Acceso desactivado: entra en solo lectura.", "ok");
            }
            return cargar();
        }).catch(function (error) {
            u.Activo = previo;
            toast("No se pudo cambiar el acceso: " + ((error && error.message) || error)
                + " Se revirtió a «" + previo + "».", "error");
            cargar();
        }).then(function () {
            if (control) marcarGuardando(control, false);
        });
    }

    /* Resincroniza los grupos nativos de una persona desde su fila real. */
    function resincronizarUsuario(id, boton) {
        if (boton) { boton.disabled = true; boton.classList.add("is-guardando"); }
        API.resincronizarUsuarioBombeo(Number(id) || 0).then(function (r) {
            apiInvalidarTodo();
            if (r && r.ok) toast("Grupos sincronizados con el rol en BomUsers.", "ok");
            else toast("No se pudo confirmar la sincronización del grupo. Revisa «"
                + (nombreGrupo(r && r.destino) || "sin grupo") + "».", "aviso");
            return cargar();
        }).catch(function (error) {
            toast("No se pudo resincronizar: " + ((error && error.message) || error), "error");
            if (boton) { boton.disabled = false; boton.classList.remove("is-guardando"); }
        });
    }

    function apiInvalidarTodo() {
        try {
            if (API && typeof API.invalidarTodo === "function") API.invalidarTodo();
            if (API && typeof API.invalidarPermisos === "function") API.invalidarPermisos();
        } catch (e) { /* la caché no debe romper el guardado */ }
    }

    function borrarUsuario(id) {
        var u = (ui.datos.usuarios || []).filter(function (x) { return Number(x.Id) === Number(id); })[0];
        if (!u) return;
        var nombre = u.Title || u.Persona || ("usuario " + id);
        confirmar({
            titulo: "¿Quitar el acceso de «" + nombre + "»?",
            texto: "Dejará de poder registrar y pasará a <b>solo lectura</b>. "
                + "También se le retirará de los grupos de SharePoint del sistema de bombeo.",
            aceptar: "Quitar acceso",
            cancelar: "Cancelar",
            peligro: true,
            icono: "fa-user-minus"
        }).then(function (ok) {
            if (!ok) return;
            API.eliminarUsuarioBombeo(Number(id) || 0).then(function (res) {
                if (res && res.ok === false) {
                    toast("Acceso retirado, pero los grupos de SharePoint no se limpiaron. "
                        + "Revisa los grupos 130/131/132.", "aviso");
                } else {
                    toast("Acceso retirado.", "ok");
                }
                apiInvalidarTodo();
                return cargar();
            }).catch(function (error) {
                toast("No se pudo retirar: " + ((error && error.message) || error), "error");
            });
        });
    }

    /* ---------- Añadir personas desde el directorio ----------
       La búsqueda vive ahora en el autocompletado (buscarSugerencias), que
       despliega un dropdown pegado al input. Se eliminó el buscador de ancho
       completo con botón aparte. */

    function agregarPersona(boton) {
        var login = boton.getAttribute("data-admin-add-persona");
        var titulo = boton.getAttribute("data-admin-add-titulo") || "";
        var email = boton.getAttribute("data-admin-add-email") || "";
        if (!login) return;
        var rolDefecto = (ui.datos.roles || []).filter(function (r) {
            return String(r.rol).toLowerCase() === "solovista";
        })[0];
        /* Se añade SIEMPRE como SoloVista: conceder escritura es una decisión
           aparte y explícita. Mínimo privilegio por defecto. */
        var datos = {
            "Title": titulo,
            "LoginName": login,
            "Email": email,
            "Persona": titulo,
            "Rol": rolDefecto ? rolDefecto.rol : "SoloVista",
            "Activo": "Si",
            "Notas": "Añadido desde el panel de administración."
        };
        /* Si el rol por defecto no existe en el catálogo se usa el primero
           disponible: un rol inexistente dejaría al usuario en solo lectura
           sin que nadie lo supiera. */
        var catalogo = ui.datos.roles || [];
        var existeDefecto = catalogo.some(function (r) {
            return String(r.rol) === String(datos.Rol);
        });
        if (!existeDefecto && catalogo.length) {
            var sv = catalogo.filter(function (r) { return r.soloVista; })[0];
            datos.Rol = (sv || catalogo[0]).rol;
        }
        var drop = document.querySelector("[data-admin-dropdown]");
        if (drop) drop.innerHTML = '<div class="rd-admin-dd-estado">'
            + '<i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i> Agregando…</div>';
        API.guardarUsuarioBombeo(datos, 0).then(function (res) {
            var input = document.getElementById("rd-admin-agregar-input");
            if (input) input.value = "";
            /* Se confirma el rol REALMENTE guardado (validado por relectura),
               no el que se quiso escribir. */
            var rolReal = (res && res.fila && res.fila.Rol) || datos.Rol;
            toast("Persona añadida con rol «" + rolReal + "».", "ok");
            apiInvalidarTodo();
            return cargar();
        }).catch(function (error) {
            /* Si el alta llegó a escribirse, no se muestra error: solo se
               recarga la tabla. Decir «no se pudo añadir» cuando la persona ya
               está en la lista es el peor de los mensajes posibles. */
            return cargar().then(function (datos) {
                var loginN = String(login || "").toLowerCase()
                    .replace(/^i:0#\.f\|membership\|/, "");
                var filaNueva = (datos && datos.usuarios || []).filter(function (u) {
                    return String(u.LoginName || "").toLowerCase()
                        .replace(/^i:0#\.f\|membership\|/, "") === loginN;
                })[0];
                if (filaNueva) {
                    var input2 = document.getElementById("rd-admin-agregar-input");
                    if (input2) input2.value = "";
                    toast("Persona añadida con rol «" + (filaNueva.Rol || datos.Rol)
                        + "». Ya aparece en la lista.", "ok");
                    apiInvalidarTodo();
                    return null;
                }
                toast("No se pudo añadir: " + ((error && error.message) || error), "error");
                if (drop) cerrarDropdown(drop, document.getElementById("rd-admin-agregar-input"));
                return null;
            }).catch(function () {
                toast("No se pudo añadir: " + ((error && error.message) || error), "error");
                if (drop) cerrarDropdown(drop, document.getElementById("rd-admin-agregar-input"));
                return null;
            });
        });
    }

    /* ---------- Autocompletado de personas (≥3 letras, debounce 300 ms) ---------- */

    var buscarTimer = 0;

    /* El mismo campo hace dos cosas a la vez:
         1. FILTRA la tabla en vivo (a partir de 1 letra). Así, con 40
            personas, escribir «moya» deja solo esa fila.
         2. AGREGAR: a partir de 3 letras consulta el directorio y ofrece a
            quien todavía no está en la lista.

       Esto se pidió explícitamente: un solo buscador que sirva tanto para
       encontrar a alguien ya registrado como para añadir a quien falta. */
    var filtroUsuarios = "";

    function normalizarTexto(v) {
        return String(v == null ? "" : v)
            .toLowerCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "")   // quita tildes
            .replace(/\s+/g, " ")                              // normaliza espacios
            .trim();
    }

    /* Filtro de la tabla. Admite VARIAS PALABRAS en cualquier orden: «garcia
       luis» encuentra «Luis García» y «García, Luis». Antes se comparaba la
       frase completa como subcadena y «Hernandez Gary» no encontraba nada. */
    function coincideFiltro(u, q) {
        var qn = normalizarTexto(q);
        if (!qn) return true;
        var texto = normalizarTexto([u.Title, u.Persona, u.Email, u.LoginName, u.Rol].join(" "));
        return qn.split(" ").every(function (parte) {
            return !parte || texto.indexOf(parte) !== -1;
        });
    }

    function enlazarAgregar() {
        var input = document.getElementById("rd-admin-agregar-input");
        var drop = document.querySelector("[data-admin-dropdown]");
        if (!input || !drop) return;
        /* Se conserva el texto al repintar (la tabla se redibuja al filtrar). */
        if (input.value !== filtroUsuarios) input.value = filtroUsuarios;
        if (input.__enlazado) return;
        input.__enlazado = true;

        input.addEventListener("input", function () {
            var q = String(input.value || "").trim();
            filtroUsuarios = q;
            clearTimeout(buscarTimer);

            /* 1) Filtrado inmediato de la tabla, desde la primera letra. */
            aplicarFiltroTabla(q);

            /* 2) Sugerencias del directorio, desde 2 letras. Antes eran 3 y el
               usuario que escribía «Ru» no veía nada. */
            if (q.length < 2) {
                cerrarDropdown(drop, input);
                drop.innerHTML = q.length
                    ? '<div class="rd-admin-dd-estado">Escribe 2 letras para buscar en el directorio…</div>'
                    : "";
                if (q.length) abrirDropdown(drop, input);
                return;
            }
            drop.innerHTML = '<div class="rd-admin-dd-estado">'
                + '<i class="fas fa-circle-notch fa-spin" aria-hidden="true"></i> Buscando en el directorio…</div>';
            abrirDropdown(drop, input);
            buscarTimer = setTimeout(function () { buscarSugerencias(q); }, 280);
        });

        input.addEventListener("keydown", function (ev) {
            if (ev.key === "Escape") {
                cerrarDropdown(drop, input);
                if (input.value) {
                    input.value = "";
                    filtroUsuarios = "";
                    aplicarFiltroTabla("");
                }
                return;
            }
            var items = Array.prototype.slice.call(drop.querySelectorAll("[data-admin-add-persona]"));
            if (!items.length) return;
            var idx = items.indexOf(document.activeElement);
            if (ev.key === "ArrowDown") {
                ev.preventDefault();
                (items[idx + 1] || items[0]).focus();
            } else if (ev.key === "ArrowUp") {
                ev.preventDefault();
                (items[idx - 1] || items[items.length - 1]).focus();
            }
        });

        document.addEventListener("click", function (ev) {
            if (!ev.target.closest(".rd-admin-agregar")) cerrarDropdown(drop, input);
        });

        /* Refleja el filtro vigente si se vuelve a abrir el panel. */
        aplicarFiltroTabla(filtroUsuarios);
    }

    /* Muestra u oculta filas de la tabla según el texto. No vuelve a pedir
       datos: trabaja sobre el DOM ya pintado para que sea instantáneo. */
    function aplicarFiltroTabla(q) {
        var tabla = document.querySelector(".rd-admin-tabla");
        if (!tabla) return;
        var filas = Array.prototype.slice.call(tabla.querySelectorAll("[data-admin-user-row]"));
        if (!filas.length) return;
        var qn = normalizarTexto(q);
        var visibles = 0;
        /* Varias palabras en cualquier orden, igual que coincideFiltro(). */
        var partes = qn ? qn.split(" ") : [];
        filas.forEach(function (tr) {
            var texto = normalizarTexto(tr.textContent);
            var coincide = !qn || partes.every(function (p) {
                return !p || texto.indexOf(p) !== -1;
            });
            tr.hidden = !coincide;
            tr.style.display = coincide ? "" : "none";
            if (coincide) visibles += 1;
        });

        /* Mensaje de «sin coincidencias» y contador dinámico. */
        var tbody = tabla.querySelector("tbody");
        var vacio = tbody && tbody.querySelector("[data-admin-sin-filtro]");
        if (!visibles && qn) {
            if (!vacio && tbody) {
                vacio = document.createElement("tr");
                vacio.setAttribute("data-admin-sin-filtro", "1");
                vacio.innerHTML = '<td colspan="4"><em>Ninguna persona coincide con «'
                    + esc(q) + "».</em></td>";
                tbody.appendChild(vacio);
            } else if (vacio) {
                vacio.hidden = false;
                vacio.querySelector("td").innerHTML = '<em>Ninguna persona coincide con «'
                    + esc(q) + "».</em>";
            }
        } else if (vacio) {
            vacio.hidden = true;
        }

        var contador = document.querySelector(".rd-admin-contador");
        if (contador) {
            var total = filas.length;
            contador.textContent = qn
                ? visibles + " de " + total + (total === 1 ? " usuario" : " usuarios")
                : total + (total === 1 ? " usuario registrado" : " usuarios registrados");
        }
    }

    function abrirDropdown(drop, input) {
        drop.hidden = false;
        input.setAttribute("aria-expanded", "true");
    }

    function cerrarDropdown(drop, input) {
        drop.hidden = true;
        input.setAttribute("aria-expanded", "false");
    }

    /* Marca de la última búsqueda lanzada. Si llega una respuesta de una
       consulta anterior después de que el usuario siga escribiendo, se
       descarta: sin esto, teclear rápido dejaba en pantalla los resultados
       de un término ya obsoleto. */
    var busquedaSeq = 0;

    function buscarSugerencias(q) {
        var drop = document.querySelector("[data-admin-dropdown]");
        if (!drop) return;
        var miSeq = ++busquedaSeq;

        API.buscarPersonas(q).then(function (personas) {
            if (miSeq !== busquedaSeq) return;   // respuesta vieja: se ignora
            var ya = {};
            (ui.datos.usuarios || []).forEach(function (u) {
                ya[String(u.LoginName || "").toLowerCase()] = true;
            });
            /* Se muestran hasta 20: con 8 el administrador no veía homónimos
               del mismo apellido y creía que la búsqueda estaba rota. */
            var lista = personas.slice(0, 20);
            var extra = personas.length > lista.length
                ? '<div class="rd-admin-dd-estado">Mostrando ' + lista.length
                    + " de " + personas.length + " coincidencias. Afina la búsqueda.</div>"
                : "";
            if (!lista.length) {
                drop.innerHTML = '<div class="rd-admin-dd-estado">Sin coincidencias en el directorio. '
                    + "Prueba con el apellido o con el correo.</div>";
                return;
            }
            drop.innerHTML = '<div class="rd-admin-dd-cuenta">' + personas.length
                + (personas.length === 1 ? " coincidencia" : " coincidencias") + "</div>"
                + lista.map(function (p) {
                    var agregado = ya[String(p.LoginName || "").toLowerCase()];
                    return '<button type="button" class="rd-admin-dd-item'
                        + (agregado ? " is-agregado" : "") + '"'
                        + ' data-admin-add-persona="' + esc(p.LoginName) + '"'
                        + ' data-admin-add-titulo="' + esc(p.Title) + '"'
                        + ' data-admin-add-email="' + esc(p.Email) + '"'
                        + (agregado ? " disabled" : "") + ">"
                        + avatarHtml(p.Title, p.Email, p.LoginName, 30)
                        + '<span class="rd-admin-dd-txt">'
                        + '<span class="rd-admin-dd-nombre">' + esc(p.Title) + "</span>"
                        + '<span class="rd-admin-dd-mail">' + esc(p.Email) + "</span></span>"
                        + (agregado ? '<span class="rd-admin-dd-tag">Ya agregado</span>' : "")
                        + "</button>";
                }).join("") + extra;
            hidratarAvatares(drop);
            var input = document.getElementById("rd-admin-agregar-input");
            if (input) abrirDropdown(drop, input);
        });
    }

    /* Sustituye las iniciales por la foto real cuando existe. Se hace después
       de insertar el HTML porque `naturalWidth` necesita la imagen cargada. */
    function hidratarAvatares(raiz) {
        Array.prototype.forEach.call(raiz.querySelectorAll("img.rd-avatar-img"), function (img) {
            if (img.__listo) return;
            img.__listo = true;
            var marcar = function (ok) {
                img.classList.toggle("is-visible", !!ok);
            };
            img.addEventListener("load", function () {
                /* SharePoint devuelve una silueta de ~10 px cuando no hay foto
                   real: si es diminuta se descarta y quedan las iniciales. */
                marcar(img.naturalWidth > 20);
            });
            img.addEventListener("error", function () { marcar(false); });
            if (img.complete) marcar(img.naturalWidth > 20);
        });
    }

    /* ------------------------------------------------------------------
       Montaje del panel
       ------------------------------------------------------------------ */

    function abrir() {
        var modal = document.getElementById("rd-admin-modal");
        if (!modal) return;
        ui.disparador = document.activeElement;
        modal.hidden = false;
        document.body.style.overflow = "hidden";
        ui.abierto = true;
        /* Las notificaciones operativas de monitoreo nunca se apilan sobre
           Administración: se ocultan mientras el panel esté abierto y se
           restauran al cerrar SOLO si seguimos en Reporte Base Monitoreo. */
        try {
            if (window.RegistroDiario && typeof window.RegistroDiario.notifSincronizarVisibilidad === "function") {
                window.RegistroDiario.notifSincronizarVisibilidad();
            }
        } catch (e) { /* la visibilidad se resincroniza igual al cerrar */ }
        /* En tablet vertical y móvil el menú arranca plegado. */
        var nav = document.getElementById("rd-admin-tabs");
        if (nav) nav.classList.toggle("is-plegado", !!ui.navPlegadaInicial());
        sincronizarNavToggle();
        cargar();
    }

    function cerrar() {
        var modal = document.getElementById("rd-admin-modal");
        if (!modal) return;
        modal.hidden = true;
        document.body.style.overflow = "";
        ui.abierto = false;
        try {
            if (window.RegistroDiario && typeof window.RegistroDiario.notifSincronizarVisibilidad === "function") {
                window.RegistroDiario.notifSincronizarVisibilidad();
            }
        } catch (e) { /* nada */ }
        var nav = document.getElementById("rd-admin-tabs");
        if (nav) nav.classList.remove("is-plegado");
        /* Restaurar el foco al elemento que abrió el modal. */
        try {
            if (ui.disparador && ui.disparador.focus) ui.disparador.focus();
        } catch (e) { /* nada */ }
    }

    /* ¿El menú lateral arranca plegado? Solo en pantallas angostas. */
    ui.navPlegadaInicial = function () {
        try {
            if (window.matchMedia && window.matchMedia("(max-width: 899px)").matches) return true;
        } catch (e) { /* nada */ }
        return false;
    };

    function sincronizarNavToggle() {
        var nav = document.getElementById("rd-admin-tabs");
        var btn = document.getElementById("rd-admin-nav-toggle");
        var txt = document.getElementById("rd-admin-nav-toggle-txt");
        if (!nav || !btn) return;
        var plegado = nav.classList.contains("is-plegado");
        btn.setAttribute("aria-expanded", plegado ? "false" : "true");
        if (txt) txt.textContent = plegado ? seccionActual()[1] : "Secciones";
    }

    /* En móvil/tablet, tras elegir sección el menú se pliega. */
    function seleccionarSeccion(clave) {
        if (!clave) return;
        ui.pestana = clave;
        var nav = document.getElementById("rd-admin-tabs");
        if (nav && ui.navPlegadaInicial()) nav.classList.add("is-plegado");
        sincronizarNavToggle();
        pintar();
    }

    /* v17.79.1 — el modal vivía solo en Registro-Diario.aspx. Para que
       Administración funcione desde CUALQUIER módulo (Estado-Activos,
       Reportar movimiento...) se inyecta su markup si la página no lo trae.
       Es exactamente el mismo componente y los mismos IDs. */
    function asegurarModal() {
        if (document.getElementById("rd-admin-modal")) return true;
        if (!document.body) return false;
        var cont = document.createElement("div");
        cont.innerHTML = "<div class='rd-admin-modal' id='rd-admin-modal' hidden role='dialog'"
            + " aria-modal='true' aria-labelledby='rd-admin-titulo'>"
            + "<div class='rd-admin-caja'>"
            + "<header class='rd-admin-head'><div class='rd-admin-head-txt'>"
            + "<span class='rd-admin-head-ico' aria-hidden='true'><i class='fas fa-cog'></i></span>"
            + "<div><h2 id='rd-admin-titulo'>Administraci\u00f3n</h2>"
            + "<p>Sistema de Bombeo \u00b7 Centro de configuraci\u00f3n</p></div></div>"
            + "<button type='button' class='rd-admin-cerrar' data-admin-cerrar"
            + " aria-label='Cerrar administraci\u00f3n'><i class='fas fa-times' aria-hidden='true'></i></button>"
            + "</header>"
            + "<div class='rd-admin-shell'>"
            + "<button type='button' class='rd-admin-nav-toggle' id='rd-admin-nav-toggle'"
            + " aria-controls='rd-admin-tabs' aria-expanded='true'"
            + " aria-label='Mostrar u ocultar secciones de administraci\u00f3n'>"
            + "<i class='fas fa-bars' aria-hidden='true'></i>"
            + "<span class='rd-admin-nav-toggle-txt' id='rd-admin-nav-toggle-txt'>Secciones</span></button>"
            + "<nav class='rd-admin-nav' id='rd-admin-tabs' aria-label='Secciones de administraci\u00f3n'></nav>"
            + "<div class='rd-admin-cuerpo' id='rd-admin-cuerpo'></div>"
            + "</div></div></div>";
        document.body.appendChild(cont.firstChild);
        return true;
    }

    function montar() {
        if (!asegurarModal()) return;
        var modal = document.getElementById("rd-admin-modal");
        if (!modal || modal.__montado) return;
        modal.__montado = true;

        modal.addEventListener("click", function (ev) {
            if (ev.target === modal || ev.target.closest("[data-admin-cerrar]")) cerrar();
        });
        document.addEventListener("keydown", function (ev) {
            if (ev.key === "Escape" && ui.abierto) cerrar();
        });

        var nav = document.getElementById("rd-admin-tabs");
        if (nav) {
            nav.innerHTML = navHtml();
            nav.addEventListener("click", function (ev) {
                var b = ev.target.closest("[data-admin-tab]");
                if (!b) return;
                seleccionarSeccion(b.getAttribute("data-admin-tab"));
            });
        }

        var toggle = document.getElementById("rd-admin-nav-toggle");
        if (toggle) {
            toggle.addEventListener("click", function () {
                var n = document.getElementById("rd-admin-tabs");
                if (!n) return;
                n.classList.toggle("is-plegado");
                sincronizarNavToggle();
                /* Al desplegar en tablet/movil la lista puede superar su carril
                   y dejar la seccion activa fuera de vista: se lleva a la vista. */
                if (!n.classList.contains("is-plegado")) {
                    var act = n.querySelector(".is-activa");
                    if (act && act.scrollIntoView) {
                        try { act.scrollIntoView({ block: "nearest" }); } catch (e) { act.scrollIntoView(false); }
                    }
                }
            });
        }

        var cuerpo = document.getElementById("rd-admin-cuerpo");
        if (cuerpo) enlazar(cuerpo);

        /* Botón de acceso en el drawer, visible solo si el rol es Administrador. */
        var btn = document.getElementById("rd-drawer-admin");
        if (btn) btn.addEventListener("click", function () { cerrar(); abrir(); });
    }

    /* El acceso al panel se ofrece solo cuando el rol resuelto es
       Administrador. No es una medida de seguridad —SharePoint decide al
       escribir— sino de coherencia: no se muestra una puerta que va a dar 403. */
    function reflejarAcceso() {
        var btn = document.getElementById("rd-drawer-admin");
        if (!btn) return;
        var p = (window.RegistroDiario && window.RegistroDiario.permisos)
            ? window.RegistroDiario.permisos() : null;
        var esAdmin = !!p && String(p.rol || "").toLowerCase() === "administrador"
            && !p.soloVista;
        btn.hidden = !esAdmin;
        /* La sección GESTIÓN solo se ve si queda algún botón activo. */
        if (window.RegistroDiario && typeof window.RegistroDiario.reflejarGestion === "function") {
            window.RegistroDiario.reflejarGestion();
        }
    }

    function iniciar() {
        API = window.SPApi;
        if (!API || typeof API.getPanelAdmin !== "function") return;
        montar();
        reflejarAcceso();
        /* v17.79.1 — apertura por URL (?admin=1). Permite que cualquier
           módulo (o un enlace externo) abra el panel en la vista que esté.
           Sólo abre si el rol resultó Administrador. */
        try {
            var q = new URL(window.location.href).searchParams;
            if (q.get("admin") === "1") {
                var intentosAdmin = 0;
                var tAdmin = setInterval(function () {
                    intentosAdmin += 1;
                    var p = (window.RegistroDiario && window.RegistroDiario.permisos)
                        ? window.RegistroDiario.permisos() : (window.SPApi && window.SPApi.permsAdmin
                            ? window.SPApi.permsAdmin() : null);
                    var esAdmin = p && String(p.rol || "").toLowerCase() === "administrador" && !p.soloVista;
                    if (esAdmin) {
                        clearInterval(tAdmin);
                        if (!ui.abierto) abrir();
                        return;
                    }
                    if (intentosAdmin > 40) clearInterval(tAdmin);
                }, 350);
            }
        } catch (e) { /* sin URL no pasa nada */ }
        /* El rol se resuelve de forma asíncrona: se reintenta un par de veces
           hasta que esté cargado, sin bloquear nada. */
        var intentos = 0;
        var t = setInterval(function () {
            intentos += 1;
            reflejarAcceso();
            var p = window.RegistroDiario && window.RegistroDiario.permisos
                ? window.RegistroDiario.permisos() : null;
            if ((p && p.cargado) || intentos > 30) clearInterval(t);
        }, 400);
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", iniciar);
    } else {
        iniciar();
    }

    window.PanelAdmin = {
        abrir: abrir,
        cerrar: cerrar,
        cargar: cargar,
        estado: function () { return ui; }
    };
})();

