/* ============================================================
   REGISTRO DIARIO DE BOMBEO — vista de captura
   ------------------------------------------------------------
   Página independiente (pages/Registro-Diario.aspx). NO se enlaza
   desde el menú, el mapa ni ninguna otra página.

   QUÉ HACE
     1. El técnico elige TAJO y FECHA.
     2. Se dibuja un esquema SVG con las LÍNEAS COMPLETAS del tajo, sus
        bombas en orden de recorrido, los niveles y el sentido del flujo.
     3. Al pulsar una bomba se abre la ventana de registro con los campos
        reales de BomRegistrosForm.
     4. Al guardar se escribe en BomRegistrosForm, la MISMA lista que
        consumen el mapa, las fichas, los indicadores y los reportes.

   AISLAMIENTO
     · El script solo lo carga Registro-Diario.aspx.
     · Todo el estado vive en un IIFE propio: no hay variables globales
       salvo `window.RegistroDiario`, expuesto solo para depuración.
     · Los estilos van prefijados con `.rd-` en css/registro-diario.css.

   FUENTES DE DATOS (todas existentes, no se creó ninguna lista)
     · CONFIG.lineasCompletas  → definición de líneas y bombas
     · SPApi.getMapaEstaciones → posición (estación) ↔ bomba, nivel, tajo
     · SPApi.getHistoricoForm  → registros existentes por bomba y fecha
     · BomRegistrosForm        → destino del guardado
   ============================================================ */

(function () {
    "use strict";

    /* ---------- Constantes ---------- */

    var LISTA_REGISTROS = null;      // se resuelve desde CONFIG al iniciar

    /* Categorías de estado admitidas por la lista (columna ESTADO, Choice).
       Son EXACTAMENTE las del catálogo de SharePoint: no se inventan. */
    var ESTADOS = ["Operativo", "Standby", "Down"];

    /* Horas de un TURNO. La operación reporta dos turnos de 12 h por día
       (Diurno y Nocturno); el consolidado de 24 h solo existe en las filas
       históricas anteriores a esta regla. Se toma de la capa compartida
       para que no haya dos definiciones distintas. */
    var HORAS_TURNO = (window.SPApi && window.SPApi.HORAS_TURNO) || 12;
    var TURNOS = (window.SPApi && window.SPApi.TURNOS) || ["Diurno", "Nocturno"];

    /* Prefijo del identificador de envío de ESTA vista. No reutiliza
       MIG-OCT26 / MIG-NOV26: esos son lotes históricos migrados. */
    var PREFIJO_ENVIO = "RD";

    var COLORES = {
        operativo: "#30903A",
        standby: "#E8B900",
        down: "#BC3D17",
        "en proceso": "#6c757d",
        "sin estado": "#B0B8BF"
    };

    /* ---------- Estado del módulo ---------- */

    var estado = {
        tajo: "",
        fecha: "",
        turno: "Diurno",          // turno activo de la captura
        /* Modo de captura (v14.71):
             "horas"  → cierre de turno de 12 h (comportamiento histórico).
             "estado" → reporte en vivo de Operativo/Standby/Down, sin horas
                        ni turno; cada envío crea un evento en BomBitacoraEstados. */
        modo: "horas",
        tecnico: "",
        loginName: "",            // identidad de la sesión (para revalidar sin red)
        mapa: {},                 // ESTAxxx → { bomba, nivel, tajo, linea }
        estaciones: [],           // estaciones del mapa operativo
        definiciones: [],         // CONFIG.lineasCompletas del tajo
        lineas: [],               // líneas resueltas con sus equipos
        bombas: [],               // bombas únicas del tajo
        registros: {},            // bomba → fila existente de la fecha
        estadosPorBomba: {},      // bomba → { estado, fecha, idEnvio, itemId }
        cargando: false,
        peticion: 0,              // guardia contra respuestas cruzadas
        bombaAbierta: null,
        sucio: false              // hay cambios sin guardar en el modal
    };

    /* ============================================================
       PERMISOS RESUELTOS (Fase 4 + Fase 7)
       ------------------------------------------------------------
       `SPApi.getPermisosBombeo()` ya devuelve el cruce de las tres fuentes
       (BomUsers + BomConfig + EffectiveBasePermissions). Aquí se aplica la
       precedencia de MÍNIMO PRIVILEGIO y se decide qué puede hacer el
       usuario en esta vista.

       Regla de precedencia, de más fuerte a más débil:
         1. BomConfig.EscrituraGlobal = No  → Solo vista en TODA la app.
         2. Sin AddListItems en la lista    → Solo vista (SharePoint manda).
         3. Sin fila / Activo = No / SoloVista = Sí / Rol = SoloVista
                                            → Solo vista.
         4. Tajo activo fuera de TajosPermitidos
                                            → Solo vista SOLO en ese tajo.

       Este objeto es el ÚNICO que decide. Ningún botón se muestra ni se
       oculta mirando otra cosa: SharePoint ya validó el rol en el servidor.
       ============================================================ */

    var CLAVE_ROL = "rd_rol_v1";
    var ROL_TTL_HORAS = 24;

    var permisos = {
        cargado: false,
        soloVista: true,
        motivo: "cargando",
        rol: "",
        detalle: "",
        tajos: [],
        editarExistentes: false,
        registrar: false,
        puedeEscribir: false,
        tajoRestringido: false,   // solo este tajo está en solo vista
        origen: "",               // "servidor" | "cache" | "sin-permiso"
        sinRed: false,            // trabajando sin conexión
        sinVerificar: false,      // el rol vigente NO viene de una lectura 200
        esAdmin: false,
        activo: true,
        lecturaGlobal: true,
        escrituraGlobal: true,
        puedeEscribirLista: true, // EffectiveBasePermissions.AddListItems
        nativo: null
    };

    /* Un tajo concreto está permitido si no hay lista, o si está incluida.
       Se compara con `normalizarClaveTajo` para tolerar alias y tildes. */
    function tajoPermitido(tajo) {
        if (!permisos.tajos.length) return true;
        var clave = normalizarClaveTajo(tajo);
        return permisos.tajos.some(function (t) { return normalizarClaveTajo(t) === clave; });
    }

    function etiquetaRol(rol) {
        var r = String(rol || "").trim().toLowerCase();
        if (r === "administrador") return "Administrador";
        if (r === "supervisor") return "Supervisor";
        if (r === "tecnico" || r === "técnico") return "Técnico";
        if (r === "solovista") return "Solo vista";
        return "Solo vista";
    }

    /* ---------- Caché del rol para trabajar sin red (Fase 7) ---------- */

    function leerRolGuardado() {
        try {
            var raw = window.localStorage.getItem(CLAVE_ROL);
            if (!raw) return null;
            var dato = JSON.parse(raw);
            if (!dato || typeof dato !== "object") return null;
            return dato;
        } catch (e) {
            return null;
        }
    }

    function guardarRolResuelto(p) {
        if (!p) return;
        try {
            var login = String((p.usuario && p.usuario.LoginName)
                || (p.fila && p.fila.LoginName) || estado.loginName || "").toLowerCase();
            if (!login) return;
            /* Se guarda la identidad COMPLETA: en un arranque en frío sin red
               `getCurrentUser()` devuelve `LoginName: ""` (esta vista no tiene
               `_spPageContextInfo`), así que el nombre corporativo y el login
               viajan en el propio registro para poder revalidar sin red. */
            var tecnico = String((p.usuario && p.usuario.Title)
                || (p.fila && p.fila.Persona) || estado.tecnico || "");
            window.localStorage.setItem(CLAVE_ROL, JSON.stringify({
                loginName: login,
                tecnico: tecnico,
                /* Se guarda el resultado YA resuelto, no la fila cruda: al
                   arrancar sin red no hay forma de reevaluar BomUsers ni
                   BomConfig, así que se conserva la conclusión. */
                soloVista: !!p.soloVista,
                rol: String(p.rol || ""),
                registrar: !!p.registrar,
                editarExistentes: !!p.editarExistentes,
                editarDiagrama: !!p.editarDiagrama,
                /* Propiedades que consumen `abrirModal`, `guardarRegistro`,
                   `encolarRegistro` y el panel. Se persisten TODAS para que la
                   hidratación en frío no deje huecos que bloqueen la edición. */
                esAdmin: !!p.esAdmin,
                activo: p.activo !== false,
                lecturaGlobal: p.lecturaGlobal !== false,
                escrituraGlobal: p.escrituraGlobal !== false,
                puedeEscribirLista: !(p.nativo && p.nativo.agregar === false),
                nativo: p.nativo || null,
                tajos: (p.tajos || []).slice(),
                verificadoEn: new Date().toISOString(),
                ttlHoras: ROL_TTL_HORAS
            }));
        } catch (e) { /* sin localStorage la app sigue con el rol del servidor */ }
    }

    function descartarRolGuardado() {
        try { window.localStorage.removeItem(CLAVE_ROL); } catch (e) { }
    }

    /* Devuelve el rol cacheado SOLO si es utilizable:
         · existe
         · el LoginName coincide con el de la sesión (tablet compartida)
         · tiene menos de 24 h

       ARRANQUE EN FRÍO OFFLINE (v14.68) — CORRECCIÓN CRÍTICA
       ------------------------------------------------------
       En esta vista NO existe `_spPageContextInfo` (es un archivo estático
       dentro de SiteAssets, no una página con master de SharePoint). Por eso,
       sin red, `getCurrentUser()` cae a su respaldo y devuelve
       `LoginName: ""`. La comparación anterior era:

           if (!loginSesion || dato.loginName !== loginSesion) descartar...

       y con `loginSesion === ""` SIEMPRE entraba en el descarte: al cerrar la
       app sin Wi-Fi y volverla a abrir, `rd_rol_v1` se BORRABA en el primer
       arranque. Sin rol cacheado, `aplicarPermisos()` degradaba a solo vista
       pero con el mensaje «se trabaja con los permisos ya verificados», que es
       exactamente el síntoma reportado.

       Regla nueva: el TTL y la identidad se validan contra el CADENAS
       CONOCIDAS (usuario de la sesión, técnico del contexto guardado). Si no
       hay NINGUNA identidad disponible —porque no hay red para preguntarla—
       se CONSERVA el rol guardado en lugar de destruirlo. Solo se descarta
       ante una identidad real DISTINTA o un TTL vencido. */
    function rolCacheadoValido(usuario) {
        var dato = leerRolGuardado();
        if (!dato) return null;

        /* Identidades de tipo LOGIN, de la más fiable a la más débil. Solo
           estas se pueden comparar con `dato.loginName`; un nombre corporativo
           ("Zuleta, Dilson (Hambings - CO)") no es comparable y por tanto no
           sirve para decidir si el rol es de otra persona. */
        var logins = [];
        function addLogin(v) {
            var s = String(v || "").toLowerCase().trim();
            if (s && s.indexOf("@") !== -1) logins.push(s);
        }
        addLogin(usuario && usuario.LoginName);
        addLogin(estado && estado.loginName);
        var cache = leerCacheContexto();
        addLogin(cache && cache.loginName);

        /* Solo se descarta si hay al menos un LOGIN conocido y NINGUNO
           coincide. Sin login conocido —arranque en frío sin red, o una fila
           guardada por una versión anterior que no persistía `loginName`— se
           conserva: destruirlo dejaría al técnico en solo vista por un dato
           que la app no puede comprobar. */
        if (logins.length) {
            var guardado = String(dato.loginName || "").toLowerCase().trim();
            var coincide = logins.some(function (c) { return c === guardado; });
            /* Compatibilidad: si el guardado no es un login (versión vieja
               guardó el nombre), tampoco se puede comparar. */
            if (!coincide && guardado.indexOf("@") !== -1) {
                console.warn("[Registro diario] rd_rol_v1 pertenece a otra "
                    + "persona; se descarta.");
                descartarRolGuardado();
                return null;
            }
        }
        /* Sin identidad conocida (sin red y sin caché de contexto) NO se
           descarta: es precisamente el arranque en frío que hay que soportar. */

        var cuando = Date.parse(dato.verificadoEn || "");
        if (!isFinite(cuando)) { descartarRolGuardado(); return null; }
        var horas = (Date.now() - cuando) / 3600000;
        if (horas > ROL_TTL_HORAS) {
            console.warn("[Registro diario] rd_rol_v1 venció ("
                + Math.round(horas * 10) / 10 + " h); se descarta.");
            descartarRolGuardado();
            return null;
        }
        return dato;
    }

    /* ---------- Aplicar el resultado de getPermisosBombeo() ---------- */

    function aplicarPermisos(p, origen) {
        var previo = permisos.soloVista;
        permisos.cargado = true;
        permisos.origen = origen || "servidor";

        if (!p || !p.disponible) {
            /* NO hay dato sobre la persona: solo un fallo. Se distinguen DOS
               situaciones que antes se trataban igual y por eso el arranque en
               frío quedaba bloqueado como solo vista:

                 A) APP ABIERTA que perdió el Wi-Fi → ya hay permisos
                    verificados en memoria (`permisos.rol` con
                    `sinVerificar === false`). Se conservan tal cual.
                 B) ARRANQUE EN FRÍO sin red → la memoria está recién iniciada.
                    Se HIDRATA el objeto completo desde `rd_rol_v1`.
               */
            var fallo = (p && p.fallo) || "red";
            var teniaPermisos = previo === false && !!permisos.rol && !permisos.sinVerificar;
            /* Rol cacheado vigente (`rd_rol_v1`). Es la fuente del arranque en
               frío: incluye rol, banderas y tajos. */
            var cache = (p && p.cache) || rolCacheadoValido(p && p.usuario);

            if (!teniaPermisos && cache) {
                /* Hidratación COMPLETA: se copian todas las propiedades que
                   consultan `abrirModal`, `guardarRegistro`,
                   `encolarRegistro` y el panel admin. Ninguna guarda mira
                   `disponible` cuando el origen es `rd_rol_v1` válido. */
                permisos.rol = String(cache.rol || "");
                permisos.tajos = (cache.tajos || []).slice();
                permisos.registrar = cache.registrar !== false;
                permisos.editarExistentes = !!cache.editarExistentes;
                permisos.editarDiagrama = !!cache.editarDiagrama;
                permisos.soloVista = !!cache.soloVista;
                permisos.esAdmin = cache.esAdmin != null
                    ? !!cache.esAdmin
                    : String(cache.rol || "").toLowerCase() === "administrador";
                permisos.activo = cache.activo !== false;
                permisos.lecturaGlobal = cache.lecturaGlobal !== false;
                permisos.escrituraGlobal = cache.escrituraGlobal !== false;
                permisos.puedeEscribirLista = cache.puedeEscribirLista !== false;
                permisos.nativo = cache.nativo || null;
                permisos.sinRed = true;
                permisos.sinVerificar = true;
                permisos.origen = "cache";
                permisos.motivo = "sin-red";
                permisos.detalle = "Sin conexión · Trabajando con permisos guardados ("
                    + (permisos.rol || "sin rol") + ").";
                permisos.tajoRestringido = false;
                permisos.puedeEscribir = !permisos.soloVista && permisos.registrar
                    && permisos.puedeEscribirLista && tajoPermitido(estado.tajo);
                pintarPermisos();
                if (previo !== permisos.soloVista) pintarDiagrama();
                return permisos;
            }

            if (fallo === "red" && teniaPermisos) {
                /* Permisos válidos en memoria + pérdida de red: no se toca
                   nada. El usuario sigue como estaba hasta que vuelva la red. */
                permisos.soloVista = false;
                permisos.motivo = "";
                permisos.detalle = "";
                permisos.puedeEscribir = permisos.registrar && !permisos.tajoRestringido
                    && tajoPermitido(estado.tajo);
                permisos.sinRed = true;
                permisos.sinVerificar = false;
            } else {
                /* Sin permisos en memoria Y sin caché válido: aquí SÍ es
                   honesto degradar a solo vista. El mensaje no promete nada
                   que no se cumpla. */
                permisos.soloVista = true;
                permisos.sinRed = fallo === "red";
                permisos.sinVerificar = true;
                permisos.motivo = fallo === "red" ? "sin-red-sin-cache" : "sesion-expirada";
                permisos.detalle = fallo === "red"
                    ? "Sin conexión y sin permisos guardados en esta tablet. "
                        + "Conéctate a la red para verificar tu rol."
                    : "Sesión de SharePoint expirada. Toca «Reconectar» para iniciar sesión sin perder tu cola local.";
                permisos.puedeEscribir = false;
                permisos.registrar = false;
                permisos.editarExistentes = false;
                permisos.tajos = [];
            }
            permisos.tajoRestringido = false;
        } else {
            permisos.rol = String(p.rol || "");
            permisos.tajos = (p.tajos || []).slice();
            permisos.editarExistentes = !!p.editarExistentes;
            permisos.registrar = !!p.registrar;
            permisos.editarDiagrama = !!p.editarDiagrama;
            permisos.esAdmin = !!p.esAdmin;
            permisos.activo = p.activo !== false;
            permisos.lecturaGlobal = p.lecturaGlobal !== false;
            permisos.escrituraGlobal = p.escrituraGlobal !== false;
            permisos.puedeEscribirLista = !(p.nativo && p.nativo.agregar === false);
            permisos.nativo = p.nativo || null;
            permisos.sinRed = false;
            permisos.sinVerificar = false;

            if (p.escrituraGlobal === false) {
                permisos.soloVista = true;
                permisos.motivo = "escritura-global";
                permisos.detalle = "El registro está pausado temporalmente por la Superintendencia (modo solo lectura).";
            } else if (p.nativo && p.nativo.agregar === false) {
                permisos.soloVista = true;
                permisos.motivo = "permiso-lista";
                permisos.detalle = "Tu cuenta no tiene permiso para crear registros en esta lista.";
            } else if (p.soloVista) {
                permisos.soloVista = true;
                permisos.motivo = !p.listado ? "sin-fila"
                    : !p.activo ? "inactivo"
                        : "solo-vista-rol";
                permisos.detalle = !p.listado
                    /* Este mensaje es el único legítimo: viene de una lectura
                       REAL con 200 OK y 0 coincidencias (o de un Activo = No). */
                    ? "Tu cuenta no está registrada en BomUsers."
                    : !p.activo
                        ? "Tu cuenta está desactivada en BomUsers."
                        : "Tu perfil está configurado como solo lectura.";
            } else {
                permisos.soloVista = false;
                permisos.motivo = "";
                permisos.detalle = "";
            }
            permisos.puedeEscribir = !permisos.soloVista && permisos.registrar;
        }

        /* Restricción por tajo: es independiente del resto. Si el usuario
           puede escribir pero este tajo no está en su lista, aquí se
           convierte en solo vista SOLO para el tajo activo. */
        permisos.tajoRestringido = !permisos.soloVista && !tajoPermitido(estado.tajo);
        if (permisos.tajoRestringido) permisos.puedeEscribir = false;

        pintarPermisos();
        if (previo !== permisos.soloVista) pintarDiagrama();

        /* Firma de los permisos vigentes. La compuerta la compara cada 30 s
           contra la que devuelve el servidor: si cambia, la sesión se recarga
           con el rol real. Se captura aquí para que cualquier origen —arranque,
           caché offline o recarga manual— deje la referencia actualizada. */
        try {
            if (window.SPApi && typeof window.SPApi.firmaPermisos === "function") {
                gate.firma = window.SPApi.firmaPermisos(p);
            }
        } catch (e) { /* la firma no debe romper el arranque */ }
        return permisos;
    }

    /* Recalcula la parte que depende del tajo activo (al cambiar el selector). */
    function recalcularTajoPermitido() {
        if (!permisos.cargado || permisos.soloVista) return;
        var restringido = !tajoPermitido(estado.tajo);
        if (restringido === permisos.tajoRestringido) return;
        permisos.tajoRestringido = restringido;
        permisos.puedeEscribir = !restringido && permisos.registrar;
        pintarPermisos();
        pintarDiagrama();
    }

    /* ¿Este usuario puede escribir AHORA, en este tajo?
       Con rol hidratado desde `rd_rol_v1` (arranque en frío sin red) esta
       función debe responder que SÍ: no consulta `disponible` ni la red, solo
       el estado resuelto de permisos. */
    function puedeEscribirAhora() {
        if (!permisos.cargado) return false;
        if (permisos.soloVista) return false;
        if (!permisos.registrar) return false;
        if (permisos.puedeEscribirLista === false) return false;
        if (permisos.escrituraGlobal === false) return false;
        if (permisos.tajoRestringido) return false;
        return tajoPermitido(estado.tajo);
    }

    /* ---------- Pintar el estado de permisos ---------- */

    function pintarPermisos() {
        /* Rol en el drawer */
        var elRol = document.querySelector("[data-rd-rol]");
        if (elRol) {
            var nombre = permisos.cargado
                ? etiquetaRol(permisos.rol || (permisos.soloVista ? "SoloVista" : ""))
                : "Verificando…";
            elRol.textContent = nombre;
            elRol.classList.toggle("is-solo-vista", permisos.soloVista);
            elRol.classList.toggle("is-escritura", !permisos.soloVista);
        }

        /* Banner bajo la cabecera. Solo cuando hay algo que decir. */
        var banner = document.getElementById("rd-permiso-aviso");
        if (banner) {
            var mostrar = permisos.cargado && (permisos.soloVista || permisos.tajoRestringido);
            banner.hidden = !mostrar;
            if (mostrar) {
                var txt = document.querySelector("[data-rd-permiso-txt]", banner);
                var mensaje = permisos.tajoRestringido && !permisos.soloVista
                    ? "Solo lectura en " + nombreTajo(estado.tajo) + ": tu perfil no incluye este tajo."
                    : permisos.detalle;
                if (txt) txt.textContent = mensaje;
                banner.classList.toggle("is-global", permisos.motivo === "escritura-global");
            }
        }

        /* Marca discreta de solo lectura en la barra de contexto. */
        var chip = document.querySelector("[data-rd-modo-chip]");
        if (chip) chip.hidden = !(permisos.cargado && (permisos.soloVista || permisos.tajoRestringido));
    }

    /* Carga y aplica los permisos. Con red consulta el servidor y refresca
       `rd_rol_v1`; sin red usa el rol cacheado válido.

       REGLA DE ORO: un fallo de lectura NUNCA degrada a nadie ni dice «no
       estás registrado». Si no hay dato, se conserva lo que ya estaba
       verificado en esta sesión; el mensaje de «sin fila» solo puede venir de
       una respuesta 200 OK real con 0 coincidencias. */
    function cargarPermisos() {
        var api = window.SPApi;
        if (!api || typeof api.getPermisosBombeo !== "function") {
            return Promise.resolve(aplicarPermisos(
                { disponible: false, fallo: "red" }, "sin-permiso"));
        }
        return api.getPermisosBombeo().then(function (p) {
            /* Sin dato (red o sesión): aplicar la degradación controlada, que
               conserva los permisos vigentes cuando ya estaban verificados. */
            if (!p || !p.disponible) {
                var cache = rolCacheadoValido(p && p.usuario);
                return aplicarPermisos({
                    disponible: false,
                    fallo: (p && p.fallo) || "red",
                    usuario: p && p.usuario,
                    cache: cache || null
                }, cache ? "cache" : "sin-permiso");
            }
            guardarRolResuelto(p);
            /* Identidad de la sesión: se memoriza para poder revalidar en un
               arranque en frío sin red, donde `getCurrentUser()` no la da. */
            if (p.usuario && p.usuario.LoginName) {
                estado.loginName = String(p.usuario.LoginName).toLowerCase();
            }
            if (!estado.tecnico && p.usuario && p.usuario.Title) {
                estado.tecnico = String(p.usuario.Title);
            }
            /* Sello inicial de las listas de permisos: así el primer tick no
               confunde «nunca leído» con «cambió» y no dispara una relectura
               innecesaria al arrancar. */
            if (api && typeof api.getSelloPermisos === "function") {
                api.getSelloPermisos().then(function (sp) {
                    if (sp && !gate.selloPermisos) gate.selloPermisos = sp.huella;
                }).catch(function () { /* opcional */ });
            }
            return aplicarPermisos(p, "servidor");
        }).catch(function (error) {
            var tipo = api && typeof api.errorTipo === "function"
                ? api.errorTipo(error) : "red";
            var cache = rolCacheadoValido(null);
            return aplicarPermisos({
                disponible: false,
                fallo: tipo === "sesion" ? "sesion" : "red",
                cache: cache || null
            }, cache ? "cache" : "sin-permiso");
        });
    }

    /* ---------- Utilidades ---------- */

    function $(sel, raiz) { return (raiz || document).querySelector(sel); }
    function $$(sel, raiz) {
        return Array.prototype.slice.call((raiz || document).querySelectorAll(sel));
    }

    function escapar(v) {
        return String(v == null ? "" : v)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }

    function num(v) {
        var n = parseFloat(String(v == null ? "" : v).replace(",", "."));
        return isFinite(n) ? n : 0;
    }

    /* Fecha de HOY en Colombia, independiente de la zona del navegador.
       Se usa `en-CA` porque devuelve directamente YYYY-MM-DD. */
    function hoyBogota() {
        try {
            return new Intl.DateTimeFormat("en-CA", {
                timeZone: "America/Bogota",
                year: "numeric", month: "2-digit", day: "2-digit"
            }).format(new Date());
        } catch (e) {
            var d = new Date();
            var off = 5 * 60;                       // UTC-5 sin DST
            var local = new Date(d.getTime() - (off - (-d.getTimezoneOffset())) * 60000);
            return local.toISOString().slice(0, 10);
        }
    }

    /* ---------- Turno activo (regla única, UTC-5) ----------
       La operación reporta dos turnos de 12 h. La regla vive en la capa
       compartida (`SPApi.turnoActual`) para que el mapa y los reportes usen
       exactamente el mismo cálculo que esta vista:

         06:00 – 17:59  → Diurno,   fecha operativa = hoy
         18:00 – 23:59  → Nocturno, fecha operativa = hoy
         00:00 – 05:59  → Nocturno, fecha operativa = ayer

       Si la capa compartida no estuviera disponible (arranque sin red con
       el script a medias) se replica el cálculo aquí, nunca se inventa el
       turno a partir del reloj local. */
    function turnoActual() {
        var api = window.SPApi;
        if (api && typeof api.turnoActual === "function") {
            try {
                var t = api.turnoActual();
                if (t && t.turno) return t;
            } catch (e) { /* se usa el respaldo de abajo */ }
        }
        var d = new Date();
        var partes;
        try {
            var fmt = new Intl.DateTimeFormat("en-CA", {
                timeZone: "America/Bogota", year: "numeric", month: "2-digit",
                day: "2-digit", hour: "2-digit", hour12: false
            });
            var p = {};
            fmt.formatToParts(d).forEach(function (x) { p[x.type] = x.value; });
            partes = {
                anio: Number(p.year), mes: Number(p.month), dia: Number(p.day),
                hora: Number(p.hour) % 24
            };
        } catch (e2) {
            var utc = new Date(d.getTime() - 5 * 3600000);
            partes = {
                anio: utc.getUTCFullYear(), mes: utc.getUTCMonth() + 1,
                dia: utc.getUTCDate(), hora: utc.getUTCHours()
            };
        }
        var dos = function (n) { return ("0" + n).slice(-2); };
        var diurno = partes.hora >= 6 && partes.hora < 18;
        var iso = partes.anio + "-" + dos(partes.mes) + "-" + dos(partes.dia);
        if (!diurno && partes.hora < 6) {
            var ayer = new Date(Date.UTC(partes.anio, partes.mes - 1, partes.dia) - 86400000);
            iso = ayer.getUTCFullYear() + "-" + dos(ayer.getUTCMonth() + 1)
                + "-" + dos(ayer.getUTCDate());
        }
        return { turno: diurno ? "Diurno" : "Nocturno", fecha: iso, iso: iso };
    }

    function normalizarTurno(v) {
        var t = String(v || "").trim().toLowerCase();
        if (t === "diurno") return "Diurno";
        if (t === "nocturno") return "Nocturno";
        return "";
    }

    function etiquetaTurno(t) {
        var n = normalizarTurno(t);
        if (n === "Diurno") return "Diurno · 6a–6p";
        if (n === "Nocturno") return "Nocturno · 6p–6a";
        return "Día completo · 24 h";
    }

    function fechaLarga(iso) {
        var p = String(iso || "").split("-");
        if (p.length !== 3) return iso || "";
        var meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio",
            "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
        var m = parseInt(p[1], 10) - 1;
        return parseInt(p[2], 10) + " de " + (meses[m] || p[1]) + " de " + p[0];
    }

    /* Normaliza el estado a la clave interna usada para el color. */
    function normalizarEstado(v) {
        var c = String(v == null ? "" : v).trim().toLowerCase();
        if (!c) return "sin estado";
        if (c === "en proceso") return "en proceso";
        if (c.indexOf("operativ") === 0 || c === "disponible") return "operativo";
        if (c.indexOf("standby") === 0) return "standby";
        if (c.indexOf("down") === 0) return "down";
        return "sin estado";
    }

    /* Etiqueta visible del estado, en la grafía del catálogo. */
    function etiquetaEstado(v) {
        var n = normalizarEstado(v);
        if (n === "operativo") return "Operativo";
        if (n === "standby") return "Standby";
        if (n === "down") return "Down";
        if (n === "en proceso") return "En proceso";
        return "Sin estado";
    }

    /* Códigos de motivo: MISMA tabla que usa el resto del sistema
       (CONFIG.historico.codigosMotivo). No se crea una lista paralela. */
    function catalogoCodigos() {
        var cfg = (window.CONFIG && CONFIG.historico && CONFIG.historico.codigosMotivo) || {};
        return Object.keys(cfg).map(function (k) {
            return { codigo: String(k), texto: cfg[k] };
        }).sort(function (a, b) { return Number(a.codigo) - Number(b.codigo); });
    }

    function descripcionCodigo(codigo) {
        var cfg = (window.CONFIG && CONFIG.historico && CONFIG.historico.codigosMotivo) || {};
        return cfg[String(codigo || "").trim()] || "";
    }

    /* ---------- Puente con la configuración existente ---------- */

    /* Estaciones del mapa operativo.
       FUENTE: `SPApi.getMapaEstaciones()`, la MISMA que usa el resto del
       sistema. No se usa `App.puenteReporte()` porque `app.js` solo se carga
       en la página del mapa: esta vista es independiente y no debe depender de
       él. La relación posición ↔ bomba vigente sale de aquí, así que un cambio
       de equipo se refleja sin tocar la definición de la línea. */
    function estacionesDelMapa() {
        /* 1) Si el mapa estuviera cargado en la misma página, se reutiliza. */
        if (window.App && typeof App.puenteReporte === "function") {
            var p = App.puenteReporte();
            if (p && Array.isArray(p.stations) && p.stations.length) return p.stations;
        }
        /* 2) Vía directa a SharePoint (camino normal de esta vista). */
        var api = window.SPApi;
        if (!api || typeof api.getMapaEstaciones !== "function") return [];
        var crudo = api.getMapaEstaciones();
        if (Array.isArray(crudo)) return normalizarEstaciones(crudo);
        if (crudo && crudo.__resuelto) return crudo.__resuelto;
        return [];
    }

    /* Convierte el objeto ESTAxxx → { bomba, linea, nivel, ... } que devuelve
       SharePoint al shape que consume esta vista. `nivel` y `tajo` no vienen en
       el catálogo: se derivan del nombre de la estación, que es donde el
       sistema los escribe («Estación Tabaco B1 -180 N»). */
    function normalizarEstaciones(mapaEst) {
        var salida = [];
        Object.keys(mapaEst || {}).forEach(function (esta) {
            var f = mapaEst[esta] || {};
            var bomba = String(f.bomba || "").trim();
            if (!bomba) return;
            var nombre = String(f.nombre || f.ubicacion || esta);
            var nivel = String(f.nivel || "").trim();
            if (!nivel) {
                var m = nombre.match(/([+-]\s*\d+(?:[.,]\d+)?(?:\s*[A-Z])?)\s*$/);
                if (m) nivel = m[1].replace(/\s+/g, " ").trim();
            }
            salida.push({
                id: bomba,                       // la identidad es el CÓDIGO
                nombre: bomba,
                estacion: esta,
                lineaId: String(f.linea || "").trim(),
                nivel: nivel,
                tajoId: String(f.tajo || "").trim(),
                ubicacion: nombre,
                estado: f.estado || "",
                posicion: String(f.posicion || "").trim()
            });
        });
        return salida;
    }

    /* ---------- Fuente de la configuración ----------
       `CONFIG.geometria.recorridos` es la fuente REAL de la relación
       línea → bombas → nivel, y es la misma que usa el mapa. Cada recorrido
       declara su sistema (tajo), su esquema y sus bombas con nivel:

         { sistema: "Tabaco", esquema: "L1",
           lineas: ["LIN-1-B1","LIN-1-B2","LIN-1-B3"],
           origen: "Sumidero Tabaco B1, nivel −180 N",
           destino: "Embalse 140",
           bombas: [ { linea:"LIN-1-B1", codigo:"B1-5000304", nivel:"-180 N" }, … ],
           tramos: [ { desde:"B1", hasta:"B2", linea:"LIN-1-B1" }, … ] }

       Se usa esa estructura y NO `lineasCompletas`, que declara posiciones
       abstractas (L1-20, L5/L6+40) que solo resuelven las líneas EWP.

       `CONFIG.lineasCompletas` sí se usa como COMPLEMENTO: aporta el conjunto
       L5/L6 (dos entradas que se unen en el nivel −20 y comparten la
       continuación), información que en `recorridos` está partida en L5 y L6. */
    function recorridosDe(tajo) {
        var rec = (window.CONFIG && CONFIG.geometria && CONFIG.geometria.recorridos) || [];
        var clave = normalizarClaveTajo(tajo);
        return rec.filter(function (r) {
            return normalizarClaveTajo(r.sistema) === clave;
        });
    }

    /* Código de bomba sin el prefijo de posición: "B1-5000304" → "5000304".
       El prefijo (B1, B2, L1-20…) describe la POSICIÓN; el código numérico
       es la identidad del equipo y es lo que se guarda en la lista. */
    function codigoNumerico(codigo) {
        var s = String(codigo || "").trim();
        var m = s.match(/(\d{5,})/);
        return m ? m[1] : s;
    }

    /* Nivel de un recorrido. El de las bombas es el que manda. */
    function nivelDeRecorrido(r) {
        return (r.bombas && r.bombas[0] && r.bombas[0].nivel) || "";
    }

    /* Nombre legible del tajo. Los alias vienen del sistema: LA-PUENTE y
       LA PUENTE son el mismo tajo, igual que RETENCION y Laguna Retención. */
    var ALIAS_TAJO = {
        "EWP": "EWP",
        "TABACO": "Tabaco",
        "EMBALSE 140": "Embalse 140",
        "CRS": "CRS",
        "LA-PUENTE": "La Puente",
        "LA PUENTE": "La Puente",
        "RETENCION": "Laguna Retención",
        "COMUNEROS": "Comuneros",
        "EJEMPLO": "El Ejemplo"
    };

    /* Nombre legible del tajo, respetando los alias del sistema. */
    function nombreTajo(t) {
        var s = String(t || "").trim();
        var clave = normalizarClaveTajo(s);
        for (var k in ALIAS_TAJO) {
            if (normalizarClaveTajo(k) === clave) return ALIAS_TAJO[k];
        }
        return s;
    }

    /* Tajos que tienen configuración: los `sistema` de los recorridos. Se
       derivan de CONFIG, no de una lista escrita a mano. */
    function tajosDisponibles() {
        var rec = (window.CONFIG && CONFIG.geometria && CONFIG.geometria.recorridos) || [];
        var vistos = Object.create(null);
        var lista = [];
        rec.forEach(function (r) {
            var s = String(r.sistema || "").trim();
            if (!s) return;
            var k = normalizarClaveTajo(s);
            if (vistos[k]) return;
            vistos[k] = true;
            lista.push(s);
        });
        return lista.sort(function (a, b) {
            return nombreTajo(a).localeCompare(nombreTajo(b), "es", { sensitivity: "base" });
        });
    }

    /* Convierte un nivel textual ("-180 N", "+60 N", "-20", "+40", "Fondo")
       en un número comparable. «Fondo» es el origen del bombeo, así que va
       ANTES que cualquier nivel numérico: recibe el valor más bajo. Sin nivel,
       se va al final. */
    function nivelOrden(nivel) {
        var s = String(nivel == null ? "" : nivel).trim();
        if (/fondo/i.test(s)) return -99999;
        s = s.replace(/\s+/g, "").replace(",", ".");
        var m = s.match(/^([+-]?\d+(?:\.\d+)?)/);
        if (!m) return 9999;
        return parseFloat(m[1]);
    }

    function nivelTexto(nivel, posicion) {
        var s = String(nivel == null ? "" : nivel).trim();
        if (s) return s;
        /* Sin nivel declarado, la bomba se ubica en el FONDO del recorrido:
           es donde nace la línea, y así no queda fuera del eje de niveles. */
        return "Fondo";
    }

    /* Construye el modelo del tajo desde los recorridos: líneas con sus
       equipos y la lista de bombas ÚNICAS (una bomba compartida aparece una
       sola vez, aunque la usen dos recorridos). */
    function construirModelo(tajo) {
        var recs = recorridosDe(tajo);

        /* Estado vigente = el más reciente entre `BomRegistrosForm` y
           `BomBitacoraEstados`, resuelto por `getEstadoVigentePorBomba()`.
           Se aplica sobre el código numérico. */
        var est = estado.estadosPorBomba || {};

        var lineas = recs.map(function (r) {
            var equipos = (r.bombas || []).map(function (b) {
                var cod = codigoNumerico(b.codigo);
                var e = est[cod] || {};
                var codMotivo = e.motivoDown || e.motivoStandby || "";
                var api = window.SPApi;
                return {
                    codigo: cod,
                    codigoCompleto: String(b.codigo || ""),
                    posicion: String(b.codigo || "").split("-")[0] || "",
                    nivel: b.nivel || "",
                    lineaTramo: b.linea || "",
                    estado: e.estado || "sin estado",
                    estadoNorm: normalizarEstado(e.estado),
                    /* `cuando` es el contrato nuevo; `fecha` se conserva por
                       compatibilidad con los consumidores antiguos. */
                    estadoFecha: e.cuando || e.fecha || null,
                    estadoOrigen: e.origen || "",
                    estadoMotivo: codMotivo,
                    estadoMotivoTexto: codMotivo && api
                        && typeof api.etiquetaMotivo === "function"
                        ? api.etiquetaMotivo(codMotivo) : "",
                    compartida: false
                };
            });
            return {
                id: (String(tajo) + "-" + (r.esquema || "")).toUpperCase(),
                esquema: r.esquema || "",
                nombre: (r.esquema || "") + " · " + (r.origen || "") + " → " + (r.destino || ""),
                origen: r.origen || "",
                destino: r.destino || "",
                conjunto: null,
                equipos: equipos,
                serie: r.serie || null,
                compartida: false
            };
        });

        /* Un recorrido sin bombas no aporta nada al diagrama: se descarta en
           lugar de dibujar un riel vacío. No se inventan conexiones. */
        lineas = lineas.filter(function (l) { return l.equipos.length > 0; });

        /* Recorridos redundantes: si TODAS sus bombas ya aparecen en otro
           recorrido del mismo tajo y ninguna aporta un nivel nuevo, no se
           dibuja un riel extra. Ocurre en EWP, donde EWP-RET-1/EWP-RET-2
           repiten 5000283/5000284 que ya están en L4 con su nivel. */
        lineas = lineas.filter(function (l) {
            var sinNivel = l.equipos.every(function (e) {
                return String(e.nivel || "").trim() === "";
            });
            if (!sinNivel) return true;
            return !lineas.some(function (otra) {
                if (otra === l) return false;
                var codigos = otra.equipos.map(function (e) { return e.codigo; });
                return l.equipos.every(function (e) { return codigos.indexOf(e.codigo) !== -1; });
            });
        });

        /* Caso EWP L5/L6: en `recorridos` son dos recorridos con tramos
           compartidos. Se documenta en el modelo que comparten continuación,
           pero NO se fusionan: la bomba del nivel −20 ya aparece una sola vez
           gracias a la deduplicación por código. */
        var l5 = lineas.filter(function (l) { return l.esquema === "L5"; })[0];
        var l6 = lineas.filter(function (l) { return l.esquema === "L6"; })[0];
        if (l5 && l6) {
            var codigosL5 = l5.equipos.map(function (e) { return e.codigo; });
            l6.equipos.forEach(function (e) {
                if (codigosL5.indexOf(e.codigo) !== -1) {
                    e.compartida = true;
                    l5.equipos.forEach(function (x) {
                        if (x.codigo === e.codigo) x.compartida = true;
                    });
                }
            });
            l5.conjunto = "L5/L6";
            l6.conjunto = "L5/L6";
            l5.compartida = true;
            l6.compartida = true;
        }

        /* Bombas únicas: la identidad es el CÓDIGO del equipo, no la posición
           ni la línea. Una bomba que sirve a dos recorridos se cuenta UNA vez. */
        var porCodigo = Object.create(null);
        var bombas = [];
        lineas.forEach(function (l) {
            l.equipos.forEach(function (e) {
                if (!porCodigo[e.codigo]) {
                    porCodigo[e.codigo] = {
                        codigo: e.codigo,
                        nivel: e.nivel,
                        estado: e.estado,
                        estadoNorm: e.estadoNorm,
                        lineas: [],
                        compartida: false,
                        orden: nivelOrden(e.nivel)
                    };
                    bombas.push(porCodigo[e.codigo]);
                }
                var b = porCodigo[e.codigo];
                var etq = l.esquema || l.id;
                if (b.lineas.indexOf(etq) === -1) b.lineas.push(etq);
                if (e.compartida) b.compartida = true;
            });
        });

        bombas.sort(function (a, b) { return a.orden - b.orden; });

        return { lineas: lineas, bombas: bombas };
    }

    /* ---------- Lectura de registros existentes ---------- */

    /* Estados vigentes por bomba: los del ÚLTIMO registro del formulario.
       Es lo que pinta el mapa, así que la vista muestra el mismo color. */
    function cargarEstados() {
        var api = window.SPApi;
        if (!api || typeof api.getUltimoEstadoPorBomba !== "function") {
            return Promise.resolve({});
        }
        /* REGLA ÚNICA (v14.72): el estado vigente de cada bomba es el más
           reciente entre `BomRegistrosForm` y `BomBitacoraEstados`, comparando
           primero la fecha calendario en Bogotá y después la hora real. Sin
           esto, en modo `horas` una bomba aún `○ Pendiente` mostraba el estado
           del turno anterior aunque alguien hubiera reportado `Down` en vivo
           hace diez minutos. */
        var fuente = typeof api.getEstadoVigentePorBomba === "function"
            ? api.getEstadoVigentePorBomba()
            : api.getUltimoEstadoPorBomba();
        return fuente.then(function (obj) {
            return obj || {};
        }).catch(function () { return {}; });
    }

    /* Una fila por BOMBA, FECHA y TURNO. Se consulta la MISMA lista que usa
       el sistema, filtrando por TAJO y fecha, y se indexa por código de
       bomba. El `Diurno` y el `Nocturno` del mismo día son registros
       distintos: nunca se pisan.

       Un registro LEGADO (sin `TURNO`, consolidado de 24 h de antes) sí se
       toma como referencia para cualquier turno de esa fecha, pero queda
       marcado `legado: true` para que la vista lo muestre como histórico y
       no lo sobrescriba con una fila de 12 h.

       Si hubiera más de una fila para la misma bomba y turno se conserva la
       de ID más alto (la corrección más reciente) y se avisa en consola:
       no se sobrescribe a ciegas. */
    function cargarRegistros(tajo, fecha) {
        var api = window.SPApi;
        if (!api || typeof api.getHistoricoForm !== "function" || !api.puedeConsultar()) {
            return Promise.reject(new Error("SharePoint no está disponible en este entorno."));
        }
        var turnoActivo = normalizarTurno(estado.turno);
        return api.getHistoricoForm().then(function (filas) {
            var idx = Object.create(null);
            var duplicados = [];
            (filas || []).forEach(function (f) {
                var dia = String(f.fecha || "").slice(0, 10);
                if (dia !== fecha) return;
                /* El histórico trae el tajo en mayúsculas tal como lo escribe
                   el formulario. Se compara normalizado para tolerar alias. */
                if (normalizarClaveTajo(f.tajo) !== normalizarClaveTajo(tajo)) return;
                var cod = String(f.estacionId || "").trim();
                if (!cod) return;
                var turnoFila = normalizarTurno(f.turno);
                /* Solo el turno activo. Un legado (sin turno) se admite como
                   referencia histórica de 24 h de esa fecha. */
                if (turnoFila !== turnoActivo && turnoFila !== "") return;
                if (turnoFila === "" && idx[cod]) return;   // manda el turno real
                if (idx[cod]) {
                    duplicados.push(cod);
                    var previo = idx[cod];
                    /* Gana la fila con ID de elemento más reciente. */
                    if ((f.itemId || 0) < (previo.itemId || 0)) return;
                }
                idx[cod] = f;
            });
            if (duplicados.length) {
                console.warn("[Registro diario] Filas duplicadas para la misma bomba, fecha y turno: "
                    + duplicados.join(", ") + ". Se usa la más reciente.");
            }
            return idx;
        });
    }

    /* Clave de comparación de tajo: mayúsculas, sin tildes y con los alias
       que ya usa el sistema (LA-PUENTE ≡ LA PUENTE, RETENCION ≡ Laguna
       Retención). No se inventan equivalencias nuevas. */
    function normalizarClaveTajo(t) {
        var s = String(t || "").trim().toUpperCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        if (s === "LA-PUENTE" || s === "LA PUENTE") return "LA PUENTE";
        if (s === "RETENCION" || s === "LAGUNA RETENCION") return "RETENCION";
        if (s === "EMBALSE 140" || s === "E-140") return "EMBALSE 140";
        return s;
    }

    /* ---------- Render: barra de contexto ---------- */

    function pintarBarra() {
        var t = $("[data-rd-tecnico]");
        if (t) t.textContent = estado.tecnico || "—";

        var sel = $("[data-rd-tajo]");
        if (sel && !sel.options.length) {
            var tajos = tajosDisponibles();
            sel.innerHTML = tajos.map(function (x) {
                return '<option value="' + escapar(x) + '">' + escapar(nombreTajo(x)) + "</option>";
            }).join("");
        }
        if (sel) sel.value = estado.tajo;

        var fecha = $("[data-rd-fecha]");
        if (fecha) fecha.value = estado.fecha;

        pintarTurno();
        pintarAvance();
    }

    /* Refleja el turno activo en el selector compacto y en la referencia
       discreta de horario (6a–6p / 6p–6a). */
    function pintarTurno() {
        var sel = $("[data-rd-turno]");
        if (sel) {
            if (!sel.options.length) {
                sel.innerHTML = TURNOS.map(function (x) {
                    return '<option value="' + escapar(x) + '">' + escapar(x) + "</option>";
                }).join("");
            }
            sel.value = normalizarTurno(estado.turno) || "Diurno";
        }
        var ref = $("[data-rd-turno-ref]");
        if (ref) {
            var n = normalizarTurno(estado.turno);
            ref.textContent = n === "Nocturno" ? "6p–6a" : "6a–6p";
        }
        var chip = $("[data-rd-turno-chip]");
        if (chip) {
            var nn = normalizarTurno(estado.turno);
            chip.textContent = nn || "—";
        }
        /* El selector del modal refleja el turno del contexto en el momento
           de abrirlo (lista deshabilitada: el turno se cambia en la barra). */
        var inModal = $("[data-rd-modal] [data-rd-turno-modal]");
        if (inModal) inModal.value = nn || "—";
    }

    function pintarAvance() {
        /* En modo «estado» no hay cierre de turno: el avance «X de 9» y la
           fecha/turno no aplican. Se oculta y manda el resumen en vivo. */
        var cajaAvance = $("[data-rd-avance]");
        if (estado.modo === "estado") {
            if (cajaAvance) cajaAvance.hidden = true;
            pintarResumenVivo();
            return;
        }
        if (cajaAvance) cajaAvance.hidden = false;

        var total = estado.bombas.length;
        /* "Reportada" = confirmada por SharePoint para el TURNO ACTIVO. Los
           registros que solo están en la cola local NO cuentan como
           reportados: suman al contador de envíos en cola, no al avance. */
        var hechas = estado.bombas.filter(function (b) {
            return !!estado.registros[b.codigo] && !estaEnCola(b.codigo);
        }).length;
        var num1 = $("[data-rd-avance-num]");
        var fill = $("[data-rd-avance-fill]");
        var etq = $("[data-rd-avance-etq]");
        if (num1) num1.textContent = hechas + " de " + total;
        if (etq) {
            etq.textContent = "bombas reportadas · "
                + (normalizarTurno(estado.turno) || "Diurno");
        }
        if (fill) {
            var pct = total ? Math.round((hechas / total) * 100) : 0;
            fill.style.width = pct + "%";
            fill.classList.toggle("is-completo", total > 0 && hechas === total);
        }
    }

    function mostrarEstado(tipo, mensaje) {
        var cargando = $("[data-rd-cargando]");
        var error = $("[data-rd-error]");
        var vacio = $("[data-rd-vacio]");
        var diag = $("[data-rd-diagrama]");
        if (cargando) cargando.hidden = tipo !== "cargando";
        if (error) {
            error.hidden = tipo !== "error";
            if (tipo === "error") {
                error.innerHTML = '<i class="fas fa-triangle-exclamation" aria-hidden="true"></i><span>'
                    + escapar(mensaje) + "</span>";
            }
        }
        if (vacio) {
            vacio.hidden = tipo !== "vacio";
            if (tipo === "vacio") {
                vacio.innerHTML = '<i class="fas fa-circle-info" aria-hidden="true"></i><span>'
                    + escapar(mensaje) + "</span>";
            }
        }
        if (diag) diag.hidden = tipo !== "ok";
    }

    /* ---------- Render: diagrama operativo ----------
       GRAFO DE FLUJO DIRIGIDO. No hay carriles ni contenedores: cada bomba
       ÚNICA es un nodo situado en (nivel, carril) y las conexiones son curvas
       Bézier con color semántico por línea, flujo animado y punta de flecha.

       - x = columna del nivel (Fondo, -20, +40, +80 …).
       - y = carril de la línea. Una bomba compartida por varias líneas se
         dibuja UNA sola vez, en el promedio de los carriles que pasan por ella:
         así L5 y L6 convergen visualmente en 5000231 y siguen como un único
         tramo grueso hacia 5000294 y el destino.
       - Sumideros a la izquierda, agrupados por destino real del recorrido.
       - Destinos a la derecha, alineados con su grupo de líneas.
       - El flujo se lee de izquierda a derecha. Una tubería puede cruzar una
         columna de nivel sin nodo cuando esa línea no tiene bomba allí. */

    var ANCHO = 1180;             // unidad de dibujo del viewBox
    var TOPE_LBL = 30;            // franja de pastillas de nivel
    var LANE_Y0 = 64;             // inicio de los carriles
    var LANE_H = 112;             // alto de carril
    var TARJETA_W = 168;
    var TARJETA_H = 92;

    var SUM_X = 20, SUM_W = 128, SUM_H = 88;
    var DEST_W = 166, DEST_H = 88, DEST_X = 1052;
    var COL_X0 = 292, COL_X1 = 862;   // rango de columnas de nivel

    /* Paleta de líneas. Se repite si el tajo tiene más líneas que colores. */
    var COLORES_LINEA = ["#0284c7", "#0ea5e9", "#6366f1", "#0891b2"];

    var CLAVE_DESTINO = "__DESTINO__";

    function colorLinea(i) {
        return COLORES_LINEA[i % COLORES_LINEA.length];
    }

    function idMarcador(color) {
        return "rd-arr-" + String(color).replace("#", "");
    }

    function pintarDiagrama() {
        var svg = $("[data-rd-svg]");
        if (!svg) return;

        var modelos = estado.lineas;
        var bombas = estado.bombas;
        if (!modelos.length) {
            mostrarEstado("vacio", "El tajo " + nombreTajo(estado.tajo)
                + " no tiene líneas completas configuradas.");
            return;
        }

        /* ---- Columnas: niveles presentes, de Fondo hacia arriba ---- */
        var niveles = [];
        bombas.forEach(function (b) {
            var n = nivelTexto(b.nivel, "");
            if (n && niveles.indexOf(n) === -1) niveles.push(n);
        });
        niveles.sort(function (a, b) { return nivelOrden(a) - nivelOrden(b); });

        var colX = Object.create(null);
        var paso = niveles.length > 1
            ? Math.min(190, (COL_X1 - COL_X0) / (niveles.length - 1))
            : 0;
        niveles.forEach(function (n, i) { colX[n] = COL_X0 + paso * i; });

        /* ---- Carriles: una fila por línea completa ---- */
        var carrilY = modelos.map(function (m, i) {
            return LANE_Y0 + i * LANE_H + LANE_H / 2;
        });

        var altoTotal = LANE_Y0 + modelos.length * LANE_H + 28;

        /* ---- Nodos: una entrada por bomba ÚNICA ---- */
        var nodos = Object.create(null);
        modelos.forEach(function (m, i) {
            m.equipos.forEach(function (e) {
                var nivel = nivelTexto(e.nivel, e.posicion);
                var n = nodos[e.codigo];
                if (!n) {
                    n = nodos[e.codigo] = {
                        codigo: e.codigo,
                        nivel: nivel,
                        x: colX[nivel] != null ? colX[nivel] : COL_X0,
                        y: carrilY[i],
                        lineas: [],
                        equipo: e,
                        compartida: false
                    };
                }
                if (n.lineas.indexOf(i) === -1) n.lineas.push(i);
            });
        });
        Object.keys(nodos).forEach(function (k) {
            var n = nodos[k];
            if (n.lineas.length > 1) {
                var suma = 0;
                n.lineas.forEach(function (i) { suma += carrilY[i]; });
                n.y = suma / n.lineas.length;
                n.compartida = true;
            }
        });

        /* ---- Grupos por destino: sumidero y bloque de destino a la derecha ---- */
        var destinos = [];
        var grupos = Object.create(null);
        modelos.forEach(function (m, i) {
            var nombre = String(m.destino || "Destino").trim() || "Destino";
            if (!grupos[nombre]) {
                grupos[nombre] = { nombre: nombre, lineas: [], y: 0 };
                destinos.push(nombre);
            }
            grupos[nombre].lineas.push(i);
        });
        destinos.forEach(function (nombre) {
            var g = grupos[nombre];
            var suma = 0;
            g.lineas.forEach(function (i) { suma += carrilY[i]; });
            g.y = suma / g.lineas.length;
        });

        /* ---- Secuencia ordenada de nodos por línea ---- */
        var secuencias = modelos.map(function (m) {
            var seq = [];
            m.equipos.forEach(function (e) {
                if (seq.length && seq[seq.length - 1] === e.codigo) return;
                seq.push(e.codigo);
            });
            return seq;
        });

        /* ---- Aristas dirigidas, sin duplicar tramos compartidos ---- */
        var aristas = [];
        var indiceAristas = Object.create(null);

        function arista(a, b, i) {
            if (!b) return;
            var k = a + ">" + b;
            if (!indiceAristas[k]) {
                indiceAristas[k] = { a: a, b: b, lineas: [] };
                aristas.push(indiceAristas[k]);
            }
            if (indiceAristas[k].lineas.indexOf(i) === -1) indiceAristas[k].lineas.push(i);
        }

        modelos.forEach(function (m, i) {
            var destino = String(m.destino || "Destino").trim() || "Destino";
            var claveSum = "SUM:" + destino;
            var claveDest = "DEST:" + destino;
            var seq = secuencias[i];
            if (!seq.length) return;
            arista(claveSum, seq[0], i);
            for (var k = 0; k < seq.length - 1; k++) arista(seq[k], seq[k + 1], i);
            arista(seq[seq.length - 1], claveDest, i);
        });

        /* ---- Posición y borde de cada extremo de tramo ---- */
        function extremo(clave, salida) {
            if (clave.indexOf("SUM:") === 0) {
                var gn = grupos[clave.slice(4)];
                return { x: SUM_X + SUM_W, y: gn ? gn.y : TOPE_LBL + 40, tipo: "sum" };
            }
            if (clave.indexOf("DEST:") === 0) {
                var gd = grupos[clave.slice(5)];
                return { x: DEST_X - DEST_W / 2, y: gd ? gd.y : TOPE_LBL + 40, tipo: "dest" };
            }
            var n = nodos[clave];
            if (!n) return null;
            return salida
                ? { x: n.x + TARJETA_W / 2, y: n.y, tipo: "bomba" }
                : { x: n.x - TARJETA_W / 2 - 2, y: n.y, tipo: "bomba" };
        }

        function dTramo(x1, y1, x2, y2) {
            if (Math.abs(y2 - y1) < 1) {
                return "M" + x1 + "," + y1 + " L" + x2 + "," + y2;
            }
            var mx = (x1 + x2) / 2;
            return "M" + x1 + "," + y1 + " C" + mx + "," + y1
                + " " + mx + "," + y2 + " " + x2 + "," + y2;
        }

        /* Una línea está quieta (sin animación) cuando TODAS sus bombas están
           Down: no tiene sentido animar un flujo que no ocurre. */
        function lineaQuieta(i) {
            var m = modelos[i];
            if (!m || !m.equipos.length) return false;
            return m.equipos.every(function (e) {
                return normalizarEstado(e.estado) === "down";
            });
        }

        var partes = [];

        /* ---- defs: una punta de flecha por color + degradados ---- */
        var defs = ['<defs>'];
        COLORES_LINEA.forEach(function (c) {
            defs.push('<marker id="' + idMarcador(c) + '" markerUnits="userSpaceOnUse" '
                + 'markerWidth="12" markerHeight="12" refX="10" refY="6" '
                + 'orient="auto"><path d="M0,1 L11,6 L0,11 Z" fill="' + c + '"/></marker>');
        });
        defs.push('<linearGradient id="rd-agua" x1="0" y1="0" x2="0" y2="1">'
            + '<stop offset="0%" stop-color="#38bdf8" stop-opacity="0.34"/>'
            + '<stop offset="100%" stop-color="#00649E" stop-opacity="0.62"/>'
            + '</linearGradient>');
        defs.push('<linearGradient id="rd-laguna" x1="0" y1="0" x2="1" y2="1">'
            + '<stop offset="0%" stop-color="#00AFAA" stop-opacity="0.28"/>'
            + '<stop offset="100%" stop-color="#00649E" stop-opacity="0.55"/>'
            + '</linearGradient>');
        defs.push("</defs>");
        partes.push(defs.join(""));

        /* ---- Guías verticales punteadas y pastillas de nivel ---- */
        var columnas = niveles.map(function (n) { return { etq: n, x: colX[n] }; });
        columnas.push({ etq: "Destino Final", x: DEST_X });

        columnas.forEach(function (c) {
            var anchoEtq = Math.max(56, c.etq.length * 6.6 + 22);
            partes.push('<line class="rd-nivel-linea" x1="' + c.x + '" y1="' + (TOPE_LBL + 14)
                + '" x2="' + c.x + '" y2="' + (altoTotal - 10) + '"/>');
            partes.push('<rect class="rd-nivel-pastilla" x="' + (c.x - anchoEtq / 2)
                + '" y="6" width="' + anchoEtq + '" height="20" rx="10"/>');
            partes.push('<text class="rd-nivel-etq" x="' + c.x + '" y="20" '
                + 'text-anchor="middle">' + escapar(c.etq) + "</text>");
        });

        /* ---- Tuberías: halo tenue + línea principal + flujo + flecha ---- */
        aristas.forEach(function (ar) {
            var a = extremo(ar.a, true);
            var b = extremo(ar.b, false);
            if (!a || !b) return;

            var compartido = ar.lineas.length > 1;
            var color = colorLinea(ar.lineas[0]);
            var d = dTramo(a.x, a.y, b.x, b.y);
            var quieto = ar.lineas.every(lineaQuieta);

            partes.push('<path class="rd-tramo-halo" d="' + d + '" stroke="' + color
                + '" stroke-width="' + (compartido ? 10 : 8)
                + '" stroke-opacity="0.22" fill="none" stroke-linecap="round"/>');
            partes.push('<path class="rd-tuberia" d="' + d + '" stroke="' + color
                + '" stroke-width="' + (compartido ? 5 : 3.5)
                + '" fill="none" stroke-linecap="round"/>');
            partes.push('<path class="rd-flujo' + (quieto ? " is-quieto" : "") + '" d="' + d
                + '" stroke="' + color + '" stroke-width="' + (compartido ? 3 : 2.2)
                + '" fill="none" stroke-linecap="round" marker-end="url(#'
                + idMarcador(color) + ')"/>');

            /* Pastilla con el identificador de la línea en el punto medio. */
            if (b.x - a.x > 84) {
                var etq = compartido
                    ? ar.lineas.map(function (i) {
                        return modelos[i].esquema || modelos[i].id;
                    }).join(" / ")
                    : (modelos[ar.lineas[0]].esquema || modelos[ar.lineas[0]].id);
                var mx = (a.x + b.x) / 2;
                var my = (a.y + b.y) / 2;
                var w = Math.max(26, String(etq).length * 5.6 + 16);
                partes.push('<g class="rd-etq-tramo" pointer-events="none">'
                    + '<rect x="' + (mx - w / 2) + '" y="' + (my - 20) + '" width="' + w
                    + '" height="16" rx="8"/>'
                    + '<text x="' + mx + '" y="' + (my - 8.5) + '" text-anchor="middle">'
                    + escapar(etq) + "</text></g>");
            }
        });

        /* ---- Bloques de sumidero, uno por grupo de destino ---- */
        destinos.forEach(function (nombre) {
            var g = grupos[nombre];
            partes.push(bloqueSumidero(SUM_X, g.y - SUM_H / 2, SUM_W, SUM_H,
                nombreGrupo(g.lineas, modelos)));
        });

        /* ---- Bloques de destino final ---- */
        destinos.forEach(function (nombre) {
            var g = grupos[nombre];
            partes.push(bloqueDestino(DEST_X - DEST_W / 2, g.y - DEST_H / 2,
                DEST_W, DEST_H, nombre));
        });

        /* ---- Tarjetas de bomba, al final para quedar sobre la tubería ---- */
        Object.keys(nodos).forEach(function (k) {
            var n = nodos[k];
            partes.push(tarjetaBomba(n));
        });

        svg.setAttribute("viewBox", "0 0 " + ANCHO + " " + altoTotal);
        svg.innerHTML = partes.join("");

        aplicarZoom();
        enlazarLienzo(svg);

        mostrarEstado("ok", "");
        pintarAvance();
    }

    /* Rótulo del grupo: "L1 – L3" si las líneas del grupo son consecutivas en
       el diagrama, si no "L1 · L4". No se inventan nombres de sector. */
    function nombreGrupo(indices, modelos) {
        var ids = [];
        indices.forEach(function (i) {
            var m = modelos[i];
            if (!m) return;
            var nombre = m.esquema || m.id;
            if (ids.indexOf(nombre) === -1) ids.push(nombre);
        });
        if (!ids.length) return "";
        if (ids.length === 1) return ids[0];
        var consecutivas = indices.every(function (i, k) {
            return k === 0 || i === indices[k - 1] + 1;
        });
        return consecutivas
            ? ids[0] + " – " + ids[ids.length - 1]
            : ids.join(" · ");
    }

    /* Acorta un texto sin partir palabras a la mitad. */
    function acortar(txt, max) {
        var s = String(txt == null ? "" : txt).trim();
        if (s.length <= max) return s;
        return s.slice(0, max - 1).replace(/[\s,.]+\S*$/, "") + "…";
    }

    /* Sumidero: pileta con espejo de agua y el grupo de líneas que alimenta. */
    function bloqueSumidero(x, y, w, h, grupo) {
        return '<g class="rd-sup" pointer-events="none">'
            + '<title>' + escapar("Sumidero · sector " + grupo) + "</title>"
            + '<rect class="rd-sup-caja" x="' + x + '" y="' + y + '" width="' + w
            + '" height="' + h + '" rx="14"/>'
            + '<path d="M' + (x + 12) + "," + (y + 44) + " Q" + (x + 30) + "," + (y + 34)
            + " " + (x + 48) + "," + (y + 44) + " T" + (x + w - 12) + "," + (y + 44)
            + " L" + (x + w - 12) + "," + (y + h - 12) + " Q" + (x + w - 12) + ","
            + (y + h - 6) + " " + (x + w - 18) + "," + (y + h - 6)
            + " L" + (x + 18) + "," + (y + h - 6) + " Q" + (x + 12) + "," + (y + h - 6)
            + " " + (x + 12) + "," + (y + h - 12) + ' Z" fill="url(#rd-agua)"/>'
            + '<path d="M' + (x + 14) + "," + (y + 46) + " Q" + (x + 32) + "," + (y + 38)
            + " " + (x + 50) + "," + (y + 46) + " T" + (x + w - 14) + "," + (y + 46)
            + '" fill="none" stroke="#00649E" stroke-width="2" stroke-linecap="round"/>'
            + '<text class="rd-sup-nombre" x="' + (x + w / 2) + '" y="' + (y + 22)
            + '" text-anchor="middle">Sumidero</text>'
            + '<text class="rd-sup-grupo" x="' + (x + w / 2) + '" y="' + (y + 34)
            + '" text-anchor="middle">' + escapar(grupo) + "</text>"
            + "</g>";
    }

    /* Destino final: laguna / embalse / punto de entrega con su nombre.
       El nombre largo se parte en dos líneas en lugar de truncarse: perder el
       final de "Laguna de Retención" haría irreconocible el destino. */
    function bloqueDestino(x, y, w, h, nombre) {
        var lineas = partirNombre(nombre, 16);
        var textoNombre = lineas.map(function (ln, i) {
            return '<text class="rd-sup-nombre" x="' + (x + w / 2) + '" y="'
                + (y + 22 + i * 12) + '" text-anchor="middle">' + escapar(ln) + "</text>";
        }).join("");
        var ySub = y + 22 + lineas.length * 12 + 4;

        return '<g class="rd-sup" pointer-events="none">'
            + '<title>' + escapar("Destino: " + nombre) + "</title>"
            + '<rect class="rd-sup-caja" x="' + x + '" y="' + y + '" width="' + w
            + '" height="' + h + '" rx="14"/>'
            + '<ellipse cx="' + (x + w / 2) + '" cy="' + (y + 62) + '" rx="' + (w / 2 - 14)
            + '" ry="20" fill="url(#rd-laguna)" stroke="#00649E" stroke-width="1.5"/>'
            + '<path d="M' + (x + 24) + "," + (y + 58) + " Q" + (x + w / 2) + ","
            + (y + 52) + " " + (x + w - 24) + "," + (y + 58)
            + '" fill="none" stroke="#fff" stroke-width="1.6" stroke-opacity="0.85" '
            + 'stroke-linecap="round"/>'
            + '<path d="M' + (x + 32) + "," + (y + 68) + " Q" + (x + w / 2) + ","
            + (y + 63) + " " + (x + w - 32) + "," + (y + 68)
            + '" fill="none" stroke="#fff" stroke-width="1.3" stroke-opacity="0.7" '
            + 'stroke-linecap="round"/>'
            + textoNombre
            + '<text class="rd-sup-grupo" x="' + (x + w / 2) + '" y="' + ySub
            + '" text-anchor="middle">Descarga final</text>'
            + "</g>";
    }

    /* Parte un nombre en varias líneas respetando los espacios. No corta
       palabras: si una palabra sola excede el ancho, se deja entera. */
    function partirNombre(nombre, maxPorLinea) {
        var palabras = String(nombre == null ? "" : nombre).trim().split(/\s+/);
        var lineas = [];
        var actual = "";
        palabras.forEach(function (p) {
            if (!actual) { actual = p; return; }
            if ((actual + " " + p).length <= maxPorLinea) {
                actual += " " + p;
            } else {
                lineas.push(actual);
                actual = p;
            }
        });
        if (actual) lineas.push(actual);
        return lineas.length ? lineas.slice(0, 2) : [""];
    }

    /* Tarjeta de bomba. Señales SEPARADAS:
         · estado operativo  -> barra lateral, banda interna y color del icono;
         · avance de captura -> badge del pie (Reportada / Pendiente).
       Una bomba Down puede estar correctamente reportada y viceversa. */
    function tarjetaBomba(n) {
        var e = n.equipo;
        /* Si está en cola, `estado.registros` puede tener una fila vieja de
           SharePoint; manda la cola: aún no está reportada. */
        var enCola = estaEnCola(n.codigo);
        var reg = enCola ? null : estado.registros[n.codigo];
        var nEstado = normalizarEstado(e.estado);
        var color = COLORES[nEstado] || COLORES["sin estado"];
        var compartida = n.compartida && e.compartida !== false && n.lineas.length > 1;

        var x = n.x - TARJETA_W / 2;
        var y = n.y - TARJETA_H / 2;

        var nombres = modelos_esquemas(n.lineas);
        var lineaTxt = nombres.join(" / ");

        var partes = [];
        partes.push('<g class="rd-bomba" data-bomba="' + escapar(n.codigo) + '" '
            + 'tabindex="0" role="button" '
            + 'aria-label="' + escapar("Bomba " + n.codigo + ", " + etiquetaEstado(e.estado)
                + (reg ? ", ya reportada" : ", pendiente de registro")) + '">');
        partes.push("<title>" + escapar("Bomba " + n.codigo + " · " + lineaTxt
            + " · Nivel " + n.nivel + " · " + etiquetaEstado(e.estado)
            + (reg
                ? " · " + (normalizarTurno(reg.turno) || "Día completo")
                : " · Pendiente de registro")) + "</title>");

        /* Cuerpo limpio */
        partes.push('<rect class="rd-tarjeta" x="' + x + '" y="' + y + '" width="'
            + TARJETA_W + '" height="' + TARJETA_H + '" rx="16"/>');

        /* Barra lateral de estado */
        partes.push('<rect class="rd-tarjeta-barra" x="' + (x + 1) + '" y="' + (y + 14)
            + '" width="4" height="' + (TARJETA_H - 28) + '" rx="2" fill="'
            + escapar(color) + '"/>');

        /* Ícono cuadrado tintado con glifo de bomba */
        partes.push('<rect x="' + (x + 14) + '" y="' + (y + 13) + '" width="26" '
            + 'height="26" rx="8" fill="' + escapar(color) + '" fill-opacity="0.12" '
            + 'stroke="' + escapar(color) + '" stroke-width="1"/>');
        partes.push('<g fill="none" stroke="' + escapar(color) + '" stroke-width="1.7" '
            + 'stroke-linecap="round" pointer-events="none">'
            + '<circle cx="' + (x + 27) + '" cy="' + (y + 27) + '" r="6"/>'
            + '<path d="M' + (x + 27) + "," + (y + 21) + " L" + (x + 33) + ","
            + (y + 21) + " L" + (x + 33) + "," + (y + 24) + '"/>'
            + '<circle cx="' + (x + 27) + '" cy="' + (y + 27) + '" r="1.9" fill="'
            + escapar(color) + '" stroke="none"/>'
            + "</g>");

        /* Código en negrita y subtítulo de línea */
        partes.push('<text class="rd-tarjeta-codigo" x="' + (x + 48) + '" y="'
            + (y + 28) + '">' + escapar(n.codigo) + "</text>");
        partes.push('<text class="rd-tarjeta-linea' + (compartida ? " is-compartida" : "")
            + '" x="' + (x + 48) + '" y="' + (y + 42) + '">'
            + escapar(compartida
                ? lineaTxt + " • Compartida"
                : "Línea " + acortar(lineaTxt, 14)) + "</text>");

        /* Banda interna: estado + origen del dato.
           En modo «estado» el dato de la derecha es la HORA del último
           cambio (no el turno): es un reporte en vivo y lo que importa es
           cuándo se reportó. */
        partes.push('<rect x="' + (x + 12) + '" y="' + (y + 50) + '" width="'
            + (TARJETA_W - 24) + '" height="20" rx="6" fill="' + escapar(color)
            + '" fill-opacity="0.12"/>');
        partes.push('<circle cx="' + (x + 22) + '" cy="' + (y + 60) + '" r="3.2" fill="'
            + escapar(color) + '"/>');
        partes.push('<text class="rd-tarjeta-estado-txt" x="' + (x + 31) + '" y="'
            + (y + 63.5) + '" fill="' + escapar(color) + '">'
            + escapar(etiquetaEstado(e.estado)) + "</text>");
        var txtDerecha = reg
            ? (estado.modo === "estado" ? horaCorta(reg.fecha) : (reg.turno || "24 h"))
            : "Vigente ref.";
        partes.push('<text class="rd-tarjeta-fuente" x="' + (x + TARJETA_W - 14)
            + '" y="' + (y + 63.5) + '" text-anchor="end">'
            + escapar(txtDerecha) + "</text>");

        /* Pie: nivel a la izquierda, badge de captura a la derecha.
           En modo «estado» el badge NO habla de cierre de turno: habla del
           último evento en vivo, que es lo que el técnico viene a reportar.
           3 estados distintos, no 2:
             ✓ Reportada  → SharePoint confirmó 200/201.
             ⏳ En cola    → guardado en la tablet, esperando Wi-Fi.
             ○ Pendiente  → sin nada guardado aún. */
        partes.push('<text class="rd-tarjeta-nivel" x="' + (x + 12) + '" y="'
            + (y + 84) + '">' + escapar(n.nivel) + "</text>");

        var bw = TARJETA_W - 90;
        var bx = x + 78;
        /* En modo estado «reportada» significa «este turno ya tiene cierre de
           horas». El evento en vivo se ve en la banda superior con su hora,
           así que el badge sigue siendo válido y no hace falta cambiarlo. */
        if (reg) {
            partes.push('<rect x="' + bx + '" y="' + (y + 73) + '" width="' + bw
                + '" height="17" rx="8.5" fill="#EAF5EB" stroke="#30903A" stroke-width="1"/>');
            partes.push('<text class="rd-captura-txt" x="' + (bx + bw / 2) + '" y="'
                + (y + 84.5) + '" text-anchor="middle" fill="#2C7A34">✓ Reportada</text>');
        } else if (enCola) {
            partes.push('<rect x="' + bx + '" y="' + (y + 73) + '" width="' + bw
                + '" height="17" rx="8.5" fill="#FEF3C7" stroke="#E8B900" stroke-width="1"/>');
            partes.push('<text class="rd-captura-txt" x="' + (bx + bw / 2) + '" y="'
                + (y + 84.5) + '" text-anchor="middle" fill="#8A6D00">⏳ En cola</text>');
        } else {
            partes.push('<rect x="' + bx + '" y="' + (y + 73) + '" width="' + bw
                + '" height="17" rx="8.5" fill="#F7FAFB" stroke="#8b9aa6" stroke-width="1" '
                + 'stroke-dasharray="3 2"/>');
            partes.push('<text class="rd-captura-txt" x="' + (bx + bw / 2) + '" y="'
                + (y + 84.5) + '" text-anchor="middle" fill="#55636f">○ Pendiente</text>');
        }

        partes.push("</g>");
        return partes.join("");
    }

    /* Nombres de esquema de las líneas de un nodo. */
    function modelos_esquemas(indices) {
        var salida = [];
        indices.forEach(function (i) {
            var m = estado.lineas[i];
            if (!m) return;
            var nombre = m.esquema || m.id;
            if (salida.indexOf(nombre) === -1) salida.push(nombre);
        });
        return salida;
    }

    /* ---------- Zoom y arrastre del diagrama ----------
       El encuadre inicial (zoom 1) ya muestra el recorrido completo porque el
       SVG se escala al ancho del contenedor. Los controles permiten acercar
       para leer cómodo en tableta sin perder el conjunto. */

    var vista = { zoom: 1, x: 0, y: 0 };

    function aplicarZoom() {
        var svg = $("[data-rd-svg]");
        if (!svg) return;
        svg.style.transform = "translate(" + vista.x + "px," + vista.y + "px) scale("
            + vista.zoom + ")";
        var etq = $("[data-rd-zoom-nivel]");
        if (etq) etq.textContent = Math.round(vista.zoom * 100) + "%";
    }

    function fijarZoom(z) {
        vista.zoom = Math.min(2.4, Math.max(1, z));
        if (vista.zoom === 1) { vista.x = 0; vista.y = 0; }
        aplicarZoom();
    }

    function enlazarLienzo(svg) {
        var lienzo = svg.parentNode;
        if (!lienzo.__lienzo) {
            lienzo.__lienzo = true;

            var arrastrando = false, ini = { x: 0, y: 0 };

            lienzo.addEventListener("pointerdown", function (ev) {
                if (ev.target.closest("[data-bomba]")) return;
                if (ev.target.closest(".rd-zoom-float")) return;
                if (vista.zoom <= 1) return;             // sin zoom no hay nada que mover
                // Solo se captura el gesto cuando de verdad se va a arrastrar un
                // diagrama ampliado. En zoom 1 el navegador conserva el
                // pull-to-refresh y el scroll vertical nativos.
                arrastrando = true;
                ini = { x: ev.clientX - vista.x, y: ev.clientY - vista.y };
                lienzo.classList.add("is-arrastrando");
            });
            lienzo.addEventListener("pointermove", function (ev) {
                if (!arrastrando) return;
                vista.x = ev.clientX - ini.x;
                vista.y = ev.clientY - ini.y;
                aplicarZoom();
            });
            var soltar = function () {
                arrastrando = false;
                lienzo.classList.remove("is-arrastrando");
            };
            lienzo.addEventListener("pointerup", soltar);
            lienzo.addEventListener("pointercancel", soltar);
            lienzo.addEventListener("pointerleave", soltar);
        }

        /* Un solo listener delegado: no se acumulan al repintar. */
        if (!svg.__clics) {
            svg.__clics = true;
            svg.addEventListener("click", function (ev) {
                var g = ev.target.closest ? ev.target.closest("[data-bomba]") : null;
                if (!g) return;
                abrirModal(g.getAttribute("data-bomba"));
            });
            svg.addEventListener("keydown", function (ev) {
                if (ev.key !== "Enter" && ev.key !== " ") return;
                var g = ev.target.closest ? ev.target.closest("[data-bomba]") : null;
                if (!g) return;
                ev.preventDefault();
                abrirModal(g.getAttribute("data-bomba"));
            });
        }

        /* Controles de zoom flotantes. Viven fuera del SVG, asi que se
           enlazan una sola vez por boton. */
        $$("[data-rd-zoom]").forEach(function (btn) {
            if (btn.__zoom) return;
            btn.__zoom = true;
            btn.addEventListener("click", function () {
                var accion = btn.getAttribute("data-rd-zoom");
                if (accion === "in") fijarZoom(vista.zoom + 0.2);
                else if (accion === "out") fijarZoom(vista.zoom - 0.2);
                else centrarDiagrama();
            });
        });
    }

    /* Boton de centrado: restablece zoom 1 y devuelve el encuadre al origen.
       No hace scroll de la pagina, solo recentra el diagrama. */
    function centrarDiagrama() {
        vista.zoom = 1;
        vista.x = 0;
        vista.y = 0;
        aplicarZoom();
    }

    /* ---------- Visor 3D del conjunto de bombeo (Three.js) ----------
       Se carga solo cuando hay una bomba abierta: no consume recursos en el
       diagrama. La cámara arranca LEJOS para que el patín completo ”patín,
       bomba, motor y tren de válvulas” entre con aire alrededor, y los presets
       mantienen esa distancia amplia.

       La animación de ensamblaje se ejecuta al abrir una bomba: cada módulo
       entra desde fuera y se acopla en secuencia. */

    var T3 = {
        listo: false,
        escena: null, camara: null, render: null, raiz: null,
        patin: null, bomba: null, motor: null, valvulas: null, pulso: null,
        animId: 0,
        objetivo: null, objetivoDeseado: null,
        esf: null, esfDeseado: null,
        arrastrando: false, prevP: { x: 0, y: 0 },
        progreso: 1, inicioAnim: 0, tPulso: 0
    };

    var DURACION_ENSAMBLE = 950;

    /* Radios ampliados respecto al demo: el conjunto se ve más de lejos. */
    var ENFOQUES = {
        bomba: {
            titulo: "Bomba centrífuga",
            desc: "Voluta espiral, bridas de succión y descarga, caja de rodamientos.",
            foco: [0.1, 0.95, 0],
            esf: { theta: 0.55, phi: 1.14, radio: 6.4 }
        },
        motor: {
            titulo: "Motor eléctrico y acople",
            desc: "Carcasa aleteada, caja de bornes y guarda-acople.",
            foco: [-1.85, 0.98, 0],
            esf: { theta: -0.75, phi: 1.10, radio: 6.6 }
        },
        valvulas: {
            titulo: "Tren de válvulas y descarga",
            desc: "Válvula de compuerta, cheque, codos y manómetro.",
            foco: [1.45, 1.75, 0],
            esf: { theta: 0.85, phi: 1.08, radio: 6.9 }
        },
        completa: {
            titulo: "Vista completa del conjunto",
            desc: "Patín, bomba, motor y tren de válvulas ensamblados.",
            foco: [-0.2, 1.05, 0],
            esf: { theta: 0.68, phi: 1.13, radio: 11.2 }
        }
    };

    var ENFOQUE_ACTUAL = "bomba";

    function montarVisor3D(contenedor, estadoBomba) {
        if (typeof window.THREE !== "object") {
            contenedor.innerHTML = '<div class="rd-visor-sin3d">'
                + "El visor 3D no está disponible.</div>";
            return;
        }
        var THREE = window.THREE;

        T3.escena = new THREE.Scene();
        T3.camara = new THREE.PerspectiveCamera(45,
            Math.max(1, contenedor.clientWidth) / Math.max(1, contenedor.clientHeight),
            0.1, 200);

        T3.render = new THREE.WebGLRenderer({ antialias: true, alpha: true });
        T3.render.setPixelRatio(Math.min(window.devicePixelRatio, 2));
        T3.render.setSize(contenedor.clientWidth, contenedor.clientHeight);
        contenedor.appendChild(T3.render.domElement);

        T3.escena.add(new THREE.AmbientLight(0xdbeafe, 0.6));
        var key = new THREE.DirectionalLight(0xffffff, 1.1);
        key.position.set(5, 8, 6);
        T3.escena.add(key);
        var rim = new THREE.DirectionalLight(0x00AFAA, 0.8);
        rim.position.set(-6, 4, -5);
        T3.escena.add(rim);
        var relleno = new THREE.PointLight(0x00649E, 0.5, 18);
        relleno.position.set(3, 2, -4);
        T3.escena.add(relleno);

        var rejilla = new THREE.GridHelper(18, 26, 0x00AFAA, 0x1e293b);
        rejilla.position.y = -0.02;
        rejilla.material.opacity = 0.32;
        rejilla.material.transparent = true;
        T3.escena.add(rejilla);

        var acero = new THREE.MeshStandardMaterial({ color: 0x334155, metalness: 0.7, roughness: 0.4 });
        var azul = new THREE.MeshStandardMaterial({ color: 0x00649E, metalness: 0.55, roughness: 0.32 });
        var cromo = new THREE.MeshStandardMaterial({ color: 0xe2e8f0, metalness: 0.9, roughness: 0.18 });
        var motorMat = new THREE.MeshStandardMaterial({ color: 0x1e3a5f, metalness: 0.6, roughness: 0.35 });
        var amarillo = new THREE.MeshStandardMaterial({ color: 0xe8b900, metalness: 0.35, roughness: 0.4 });
        var tuberia = new THREE.MeshStandardMaterial({ color: 0x64748b, metalness: 0.78, roughness: 0.28 });
        var rojo = new THREE.MeshStandardMaterial({ color: 0xBC3D17, metalness: 0.4, roughness: 0.35 });

        T3.raiz = new THREE.Group();
        T3.escena.add(T3.raiz);

        /* 1. Patín estructural */
        T3.patin = new THREE.Group();
        [-0.78, 0.78].forEach(function (z) {
            var viga = new THREE.Mesh(new THREE.BoxGeometry(5.4, 0.18, 0.24), acero);
            viga.position.set(-0.2, 0.09, z);
            T3.patin.add(viga);
        });
        var cubierta = new THREE.Mesh(new THREE.BoxGeometry(5.1, 0.08, 1.6), acero);
        cubierta.position.set(-0.2, 0.2, 0);
        T3.patin.add(cubierta);
        [[-2.5, 0.78], [2.1, 0.78], [-2.5, -0.78], [2.1, -0.78]].forEach(function (p) {
            var perno = new THREE.Mesh(new THREE.CylinderGeometry(0.05, 0.05, 0.09, 6), cromo);
            perno.position.set(p[0], 0.25, p[1]);
            T3.patin.add(perno);
        });
        T3.raiz.add(T3.patin);

        /* 2. Bomba centrífuga (componente prioritario) */
        T3.bomba = new THREE.Group();
        var pedestal = new THREE.Mesh(new THREE.BoxGeometry(0.95, 0.46, 0.78), azul);
        pedestal.position.set(-0.2, 0.47, 0);
        var voluta = new THREE.Mesh(new THREE.CylinderGeometry(0.64, 0.64, 0.48, 30), azul);
        voluta.rotation.z = Math.PI / 2;
        voluta.position.set(0.28, 0.98, 0);
        var tapa = new THREE.Mesh(new THREE.CylinderGeometry(0.58, 0.58, 0.08, 26), cromo);
        tapa.rotation.z = Math.PI / 2;
        tapa.position.set(0.54, 0.98, 0);
        T3.bomba.add(pedestal, voluta, tapa);
        for (var i = 0; i < 10; i++) {
            var ang = (i / 10) * Math.PI * 2;
            var perno = new THREE.Mesh(new THREE.CylinderGeometry(0.032, 0.032, 0.13, 6), acero);
            perno.rotation.z = Math.PI / 2;
            perno.position.set(0.56, 0.98 + Math.cos(ang) * 0.5, Math.sin(ang) * 0.5);
            T3.bomba.add(perno);
        }
        var rodamientos = new THREE.Mesh(new THREE.CylinderGeometry(0.27, 0.31, 0.8, 22), azul);
        rodamientos.rotation.z = Math.PI / 2;
        rodamientos.position.set(-0.32, 0.98, 0);
        var eje = new THREE.Mesh(new THREE.CylinderGeometry(0.095, 0.095, 0.58, 18), cromo);
        eje.rotation.z = Math.PI / 2;
        eje.position.set(-0.86, 0.98, 0);
        var descarga = new THREE.Mesh(new THREE.CylinderGeometry(0.19, 0.21, 0.46, 20), azul);
        descarga.position.set(0.28, 1.55, 0);
        var brida = new THREE.Mesh(new THREE.CylinderGeometry(0.29, 0.29, 0.08, 20), cromo);
        brida.position.set(0.28, 1.79, 0);
        var succion = new THREE.Mesh(new THREE.CylinderGeometry(0.21, 0.23, 0.44, 20), azul);
        succion.rotation.z = Math.PI / 2;
        succion.position.set(0.76, 0.98, 0);
        T3.bomba.add(rodamientos, eje, descarga, brida, succion);
        T3.raiz.add(T3.bomba);

        /* 3. Motor eléctrico */
        T3.motor = new THREE.Group();
        var base = new THREE.Mesh(new THREE.BoxGeometry(1.2, 0.34, 0.88), motorMat);
        base.position.set(-1.9, 0.41, 0);
        var cuerpo = new THREE.Mesh(new THREE.CylinderGeometry(0.5, 0.5, 1.3, 26), motorMat);
        cuerpo.rotation.z = Math.PI / 2;
        cuerpo.position.set(-1.9, 0.98, 0);
        T3.motor.add(base, cuerpo);
        for (var j = 0; j < 12; j++) {
            var a2 = (j / 12) * Math.PI * 2;
            var aleta = new THREE.Mesh(new THREE.BoxGeometry(1.1, 0.04, 0.09), motorMat);
            aleta.position.set(-1.9, 0.98 + Math.cos(a2) * 0.51, Math.sin(a2) * 0.51);
            aleta.rotation.x = -a2;
            T3.motor.add(aleta);
        }
        var tapaVent = new THREE.Mesh(new THREE.CylinderGeometry(0.46, 0.5, 0.28, 20), acero);
        tapaVent.rotation.z = Math.PI / 2;
        tapaVent.position.set(-2.62, 0.98, 0);
        var bornes = new THREE.Mesh(new THREE.BoxGeometry(0.4, 0.27, 0.36), acero);
        bornes.position.set(-1.8, 1.58, 0);
        var guarda = new THREE.Mesh(
            new THREE.CylinderGeometry(0.25, 0.25, 0.5, 18, 1, false, 0, Math.PI), amarillo);
        guarda.rotation.z = Math.PI / 2;
        guarda.rotation.x = -Math.PI / 2;
        guarda.position.set(-0.98, 0.98, 0);
        var guardaBase = new THREE.Mesh(new THREE.BoxGeometry(0.5, 0.42, 0.5), amarillo);
        guardaBase.position.set(-0.98, 0.77, 0);
        T3.motor.add(tapaVent, bornes, guarda, guardaBase);
        T3.raiz.add(T3.motor);

        /* 4. Tren de válvulas y descarga */
        T3.valvulas = new THREE.Group();
        var vertical = new THREE.Mesh(new THREE.CylinderGeometry(0.16, 0.16, 0.58, 18), tuberia);
        vertical.position.set(0.28, 2.09, 0);
        var codo = new THREE.Mesh(new THREE.TorusGeometry(0.25, 0.16, 14, 18, Math.PI / 2), tuberia);
        codo.position.set(0.53, 2.34, 0);
        codo.rotation.z = Math.PI / 2;
        var horizontal = new THREE.Mesh(new THREE.CylinderGeometry(0.16, 0.16, 1.7, 18), tuberia);
        horizontal.rotation.z = Math.PI / 2;
        horizontal.position.set(1.36, 2.59, 0);
        var cheque = new THREE.Mesh(new THREE.CylinderGeometry(0.25, 0.25, 0.38, 18), acero);
        cheque.rotation.z = Math.PI / 2;
        cheque.position.set(0.97, 2.59, 0);
        var cuerpoV = new THREE.Mesh(new THREE.BoxGeometry(0.34, 0.44, 0.34), acero);
        cuerpoV.position.set(1.65, 2.59, 0);
        var vastago = new THREE.Mesh(new THREE.CylinderGeometry(0.038, 0.038, 0.48, 12), cromo);
        vastago.position.set(1.65, 2.94, 0);
        var volante = new THREE.Mesh(new THREE.TorusGeometry(0.25, 0.038, 10, 22), rojo);
        volante.rotation.x = Math.PI / 2;
        volante.position.set(1.65, 3.17, 0);
        var vastagoMan = new THREE.Mesh(new THREE.CylinderGeometry(0.022, 0.022, 0.24, 8), cromo);
        vastagoMan.position.set(0.53, 2.8, 0);
        var esfera = new THREE.Mesh(new THREE.CylinderGeometry(0.12, 0.12, 0.05, 18), cromo);
        esfera.rotation.x = Math.PI / 2;
        esfera.position.set(0.53, 2.94, 0);
        var tubSucc = new THREE.Mesh(new THREE.CylinderGeometry(0.18, 0.18, 1.2, 18), tuberia);
        tubSucc.rotation.z = Math.PI / 2;
        tubSucc.position.set(1.56, 0.98, 0);
        var bridaSucc = new THREE.Mesh(new THREE.CylinderGeometry(0.28, 0.28, 0.08, 18), cromo);
        bridaSucc.rotation.z = Math.PI / 2;
        bridaSucc.position.set(0.98, 0.98, 0);
        var soporte = new THREE.Mesh(new THREE.CylinderGeometry(0.065, 0.085, 0.74, 10), acero);
        soporte.position.set(1.8, 0.61, 0);
        T3.valvulas.add(vertical, codo, horizontal, cheque, cuerpoV, vastago, volante,
            vastagoMan, esfera, tubSucc, bridaSucc, soporte);
        T3.raiz.add(T3.valvulas);

        /* Anillo de acople: pulso al terminar el ensamblaje. */
        var anillo = new THREE.Mesh(
            new THREE.RingGeometry(0.2, 0.36, 36),
            new THREE.MeshBasicMaterial({
                color: 0x00AFAA, side: THREE.DoubleSide,
                transparent: true, opacity: 0
            }));
        anillo.rotation.x = -Math.PI / 2;
        anillo.position.set(0, 0.32, 0);
        T3.pulso = anillo;
        T3.escena.add(anillo);

        /* “rbita manual. */
        var dom = T3.render.domElement;
        dom.addEventListener("pointerdown", function (ev) {
            T3.arrastrando = true;
            T3.prevP = { x: ev.clientX, y: ev.clientY };
        });
        dom.addEventListener("pointermove", function (ev) {
            if (!T3.arrastrando) return;
            var dx = ev.clientX - T3.prevP.x;
            var dy = ev.clientY - T3.prevP.y;
            T3.prevP = { x: ev.clientX, y: ev.clientY };
            T3.esfDeseado.theta -= dx * 0.008;
            T3.esfDeseado.phi = Math.max(0.3, Math.min(1.5, T3.esfDeseado.phi - dy * 0.008));
        });
        var fin = function () { T3.arrastrando = false; };
        dom.addEventListener("pointerup", fin);
        dom.addEventListener("pointercancel", fin);
        dom.addEventListener("pointerleave", fin);
        dom.addEventListener("wheel", function (ev) {
            ev.preventDefault();
            T3.esfDeseado.radio = Math.max(3.4, Math.min(14, T3.esfDeseado.radio + ev.deltaY * 0.005));
        }, { passive: false });

        T3.listo = true;
        T3.objetivo = new THREE.Vector3(0, 0.95, 0);
        T3.objetivoDeseado = new THREE.Vector3(0, 0.95, 0);
        aplicarEnfoque3D("bomba");
        animar3D();
    }

    function redimensionar3D(contenedor) {
        if (!T3.listo || !contenedor) return;
        var w = contenedor.clientWidth, h = contenedor.clientHeight;
        if (w <= 0 || h <= 0) return;
        T3.camara.aspect = w / h;
        T3.camara.updateProjectionMatrix();
        T3.render.setSize(w, h);
    }

    function aplicarEnfoque3D(clave) {
        if (!T3.listo) return;
        var THREE = window.THREE;
        var p = ENFOQUES[clave] || ENFOQUES.bomba;
        ENFOQUE_ACTUAL = clave;
        T3.objetivoDeseado.set(p.foco[0], p.foco[1], p.foco[2]);
        T3.esfDeseado = { theta: p.esf.theta, phi: p.esf.phi, radio: p.esf.radio };
        if (!T3.esf) T3.esf = { theta: p.esf.theta, phi: p.esf.phi, radio: p.esf.radio };

        var t = $("[data-rd-visor-titulo]");
        if (t) t.textContent = p.titulo;
        var d = $("[data-rd-visor-desc]");
        if (d) d.textContent = p.desc;

        $$("[data-rd-enfoque]").forEach(function (btn) {
            btn.classList.toggle("is-activo", btn.getAttribute("data-rd-enfoque") === clave);
        });
    }

    function dispararEnsamblaje() {
        var reducido = window.matchMedia
            && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
        if (reducido) {
            [T3.patin, T3.bomba, T3.motor, T3.valvulas].forEach(function (g) {
                if (g) g.position.set(0, 0, 0);
            });
            T3.progreso = 1;
            return;
        }
        T3.progreso = 0;
        T3.inicioAnim = (window.performance || Date).now();
        T3.tPulso = 0;
    }

    function easeOutBack(x) {
        var c1 = 1.45, c3 = c1 + 1;
        return 1 + c3 * Math.pow(x - 1, 3) + c1 * Math.pow(x - 1, 2);
    }

    function animar3D() {
        if (!T3.listo) return;
        T3.animId = window.requestAnimationFrame(animar3D);
        var ahora = (window.performance || Date).now();

        if (T3.progreso < 1) {
            T3.progreso = Math.min(1, (ahora - T3.inicioAnim) / DURACION_ENSAMBLE);
            var g = T3.progreso;
            var pPatin = Math.min(1, g / 0.45);
            var pBomba = Math.max(0, Math.min(1, (g - 0.12) / 0.55));
            var pMotor = Math.max(0, Math.min(1, (g - 0.25) / 0.55));
            var pValv = Math.max(0, Math.min(1, (g - 0.38) / 0.62));

            T3.patin.position.set(0, (1 - easeOutBack(pPatin)) * -2.4, 0);
            T3.bomba.position.set(0, (1 - easeOutBack(pBomba)) * 2.6,
                (1 - easeOutBack(pBomba)) * 2.0);
            T3.motor.position.set((1 - easeOutBack(pMotor)) * -3.4,
                (1 - easeOutBack(pMotor)) * 0.9, 0);
            T3.valvulas.position.set((1 - easeOutBack(pValv)) * 2.8,
                (1 - easeOutBack(pValv)) * 2.6, 0);

            if (g >= 0.88 && !T3.tPulso) T3.tPulso = ahora;
        }

        if (T3.tPulso) {
            var pt = (ahora - T3.tPulso) / 480;
            if (pt < 1) {
                var s = 1 + pt * 12;
                T3.pulso.scale.set(s, s, 1);
                T3.pulso.material.opacity = (1 - pt) * 0.7;
            } else {
                T3.pulso.material.opacity = 0;
                T3.tPulso = 0;
            }
        }

        T3.esf.theta += (T3.esfDeseado.theta - T3.esf.theta) * 0.1;
        T3.esf.phi += (T3.esfDeseado.phi - T3.esf.phi) * 0.1;
        T3.esf.radio += (T3.esfDeseado.radio - T3.esf.radio) * 0.1;
        T3.objetivo.lerp(T3.objetivoDeseado, 0.1);

        var e = T3.esf;
        T3.camara.position.set(
            T3.objetivo.x + e.radio * Math.sin(e.phi) * Math.sin(e.theta),
            T3.objetivo.y + e.radio * Math.cos(e.phi),
            T3.objetivo.z + e.radio * Math.sin(e.phi) * Math.cos(e.theta)
        );
        T3.camara.lookAt(T3.objetivo);
        T3.render.render(T3.escena, T3.camara);
    }

    function destruir3D() {
        if (T3.animId) window.cancelAnimationFrame(T3.animId);
        if (T3.render) {
            var dom = T3.render.domElement;
            if (dom && dom.parentNode) dom.parentNode.removeChild(dom);
            T3.render.dispose();
        }
        T3 = {
            listo: false, escena: null, camara: null, render: null, raiz: null,
            patin: null, bomba: null, motor: null, valvulas: null, pulso: null,
            animId: 0, objetivo: null, objetivoDeseado: null,
            esf: null, esfDeseado: null,
            arrastrando: false, prevP: { x: 0, y: 0 },
            progreso: 1, inicioAnim: 0, tPulso: 0
        };
    }

    /* ---------- Ventana de registro ---------- */

    /* ============================================================
       MODO «REPORTAR ESTADO DE BOMBA» (v14.71)
       ------------------------------------------------------------
       Mismo diagrama, mismos permisos y misma sincronización, pero cambia
       lo que se hace al tocar una bomba:

         · No hay horas, ni turno, ni fecha operativa, ni barra de 12 h.
         · El modal son tres botones (Operativo / Standby / Down), el motivo
           del catálogo existente y un comentario opcional.
         · Cada envío CREA UNA FILA NUEVA en `BomBitacoraEstados`. Nunca
           actualiza la anterior: es un libro de eventos.
         · Se confirma con `confirmar.js` antes de escribir o encolar.

       El modo se detecta por `?modo=estado` / `?modo=horas` y se puede
       cambiar en caliente desde el drawer con `history.replaceState`, sin
       recargar la página y conservando tajo, zoom y pan.
       ============================================================ */

    var CLAVE_COLA_ESTADOS = "rd_cola_estados_v1";

    function modoDesdeUrl() {
        try {
            var m = new URL(window.location.href).searchParams.get("modo");
            return String(m || "").toLowerCase() === "estado" ? "estado" : "horas";
        } catch (e) { return "horas"; }
    }

    /* La URL se actualiza sin recargar: así el QR, el botón Atrás y un
       marcador siguen apuntando al modo correcto. */
    function escribirModoEnUrl(modo) {
        try {
            var u = new URL(window.location.href);
            if (modo === "estado") u.searchParams.set("modo", "estado");
            else u.searchParams.delete("modo");
            window.history.replaceState({}, document.title, u.toString());
        } catch (e) { /* sin URL/history no pasa nada */ }
    }

    /* Aplica el modo a la interfaz. Idempotente y barato: se puede llamar
       al arrancar y en cada cambio en caliente. */
    function aplicarModo(sinRepintar) {
        var esEstado = estado.modo === "estado";

        document.body.classList.toggle("rd-modo-estado", esEstado);

        /* Campos que solo existen para el cierre de horas. */
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-rd-solo-horas]"),
            function (el) { el.hidden = esEstado; });

        var resumen = $("[data-rd-resumen-vivo]");
        if (resumen) resumen.hidden = !esEstado;

        var marca = $("[data-rd-marca-txt]");
        if (marca) marca.textContent = esEstado
            ? "Sistema de bombeo · En vivo"
            : "Sistema de bombeo";

        /* Botón del drawer: ofrece SIEMPRE el OTRO modo. */
        var btn = document.getElementById("rd-btn-cambiar-modo");
        if (btn) {
            var txt = btn.querySelector("[data-rd-modo-btn-txt]");
            var ico = btn.querySelector("i");
            if (txt) {
                txt.textContent = esEstado
                    ? "Reportar horas operativas"
                    : "Reportar estado de bomba";
            }
            if (ico) ico.className = esEstado ? "fas fa-clock" : "fas fa-bolt";
            btn.setAttribute("data-modo-destino", esEstado ? "horas" : "estado");
        }

        try { document.title = esEstado
            ? "Estado de Bombas · En vivo — Sistema de Bombeo"
            : "Sistema de Bombeo - Superintendencia de Energía | Mina Cerrejón"; }
        catch (e) { /* sin title no pasa nada */ }

        if (!sinRepintar) {
            pintarAvance();
            pintarResumenVivo();
            pintarDiagrama();
        }
    }

    /* El modal rápido de estado se cierra con Escape, igual que el largo. */
    function cerrarModalesActivos() {
        var modal = $("[data-rd-modal]");
        if (modal && typeof modal.__rdCerrarEstado === "function") {
            modal.__rdCerrarEstado();
            return true;
        }
        return false;
    }

    /* Cambio de modo EN CALIENTE: sin recargar, conservando tajo, zoom y pan.
       Funciona igual con red y sin ella (la cola local no se toca). */
    function cambiarModo(destino) {
        var nuevo = String(destino || "").toLowerCase() === "estado" ? "estado" : "horas";
        if (nuevo === estado.modo) { cerrarDrawer(); return; }
        estado.modo = nuevo;
        escribirModoEnUrl(nuevo);
        cerrarDrawer();
        aplicarModo();
        mostrarToast(nuevo === "estado"
            ? "Modo «Reportar estado de bomba»: toca una bomba para reportar su estado."
            : "Modo «Reportar horas operativas»: cierre de turno de 12 h.",
            "info");
    }

    function enlazarModo() {
        var btn = document.getElementById("rd-btn-cambiar-modo");
        if (btn && !btn.__rdModo) {
            btn.__rdModo = true;
            btn.addEventListener("click", function () {
                cambiarModo(btn.getAttribute("data-modo-destino")
                    || (estado.modo === "estado" ? "horas" : "estado"));
            });
        }
        /* Atrás/Adelante del navegador también cambia de modo sin recargar. */
        if (!window.__rdModoPop) {
            window.__rdModoPop = true;
            window.addEventListener("popstate", function () {
                var m = modoDesdeUrl();
                if (m === estado.modo) return;
                estado.modo = m;
                aplicarModo();
            });
        }
    }

    /* Resumen compacto del tajo activo en modo estado: «6 Operativas ·
       2 Standby · 1 Down». Se calcula del estado VIGENTE en memoria. */
    function pintarResumenVivo() {
        var cont = $("[data-rd-resumen-vivo]");
        if (!cont) return;
        if (estado.modo !== "estado") { cont.hidden = true; return; }
        cont.hidden = false;

        /* Fuente ÚNICA: `estado.estadosPorBomba`, que viene de
           `getEstadoVigentePorBomba()` (el más reciente entre formulario y
           bitácora). Así el resumen nunca contradice al color de la tarjeta
           aunque el registro del turno sea de horas y la bitácora más nueva. */
        var vigentes = estado.estadosPorBomba || {};
        var cuenta = { operativo: 0, standby: 0, down: 0, otro: 0 };
        (estado.bombas || []).forEach(function (b) {
            var v = vigentes[b.codigo];
            var vigente = v && v.estado ? v.estado : b.estado;
            var n = normalizarEstado(vigente);
            if (n === "operativo") cuenta.operativo++;
            else if (n === "standby") cuenta.standby++;
            else if (n === "down") cuenta.down++;
            else cuenta.otro++;
        });
        cont.innerHTML = '<span class="rd-rv-op"><i class="rd-dot rd-dot-operativo"></i>'
            + cuenta.operativo + " Operativa" + (cuenta.operativo === 1 ? "" : "s") + "</span>"
            + '<span class="rd-rv-sb"><i class="rd-dot rd-dot-standby"></i>'
            + cuenta.standby + " Standby</span>"
            + '<span class="rd-rv-dn"><i class="rd-dot rd-dot-down"></i>'
            + cuenta.down + " Down</span>";
    }

    /* Cola offline de eventos de estado. Es una clave DISTINTA de la de
       horas (`rd_cola_offline_v1`) a propósito: la llave única de un evento
       no es tajo|fecha|turno|bomba, así que mezclarlas corrompería ambas. */
    function leerColaEstados() {
        try {
            var bruto = window.localStorage.getItem(CLAVE_COLA_ESTADOS);
            var arr = bruto ? JSON.parse(bruto) : [];
            if (!Array.isArray(arr)) return [];
            return arr.filter(function (it) { return it && it.bomba && it.estado; });
        } catch (e) { return []; }
    }

    function escribirColaEstados(items) {
        try {
            window.localStorage.setItem(CLAVE_COLA_ESTADOS, JSON.stringify(items || []));
            pintarCola();
            return true;
        } catch (e) {
            mostrarToast("No se pudo guardar el estado en el dispositivo.", "error");
            return false;
        }
    }

    /* ¿Esta bomba tiene un evento de estado esperando envío? */
    function estadoEnCola(codigo) {
        var cod = String(codigo || "");
        return leerColaEstados().some(function (it) { return it.bomba === cod; });
    }

    /* Las horas que se muestran en el modal rápido y en la tarjeta: la hora
       del último cambio, formateada corta («10:15 a. m.»). */
    function horaCorta(iso) {
        if (!iso) return "";
        try {
            var d = new Date(iso);
            if (isNaN(d.getTime())) return "";
            return d.toLocaleTimeString("es-CO", {
                hour: "numeric", minute: "2-digit", hour12: true
            });
        } catch (e) { return ""; }
    }

    /* ---------- Modal rápido de ESTADO ---------- */
    function abrirModalEstado(b) {
        var modal = $("[data-rd-modal]");
        if (!modal) return;

        var reg = estado.registros[b.codigo] || null;
        /* Estado VIGENTE por la regla única (`estado.estadosPorBomba` viene de
           `getEstadoVigentePorBomba`): puede ganar la bitácora sobre el
           formulario del turno. `b.estado` ya se construye desde ahí, así que
           sirve de respaldo cuando la fila de presentación no existe. */
        var vigentes = estado.estadosPorBomba || {};
        var v = vigentes[b.codigo];
        var vigente = v && v.estado ? v.estado : (reg ? reg.estadoActual : b.estado);
        var nVigente = normalizarEstado(vigente);
        var enCola = estadoEnCola(b.codigo);
        /* Motivo legible y hora del veredicto ganador. */
        var motivoVigente = "";
        try {
            var apiMot = window.SPApi;
            var codMot = (v && (v.motivoDown || v.motivoStandby))
                || (reg && (reg.codigoDown || reg.codigoStandby)) || "";
            motivoVigente = codMot && apiMot && typeof apiMot.etiquetaMotivo === "function"
                ? apiMot.etiquetaMotivo(codMot)
                : (codMot ? String(codMot) : "");
        } catch (e) { motivoVigente = ""; }
        var horaVigente = horaCorta((v && v.cuando) || (reg && reg.fecha) || "");
        var esVivo = !!(v && v.origen === "bitacora");

        /* Se puede reportar si el perfil escribe; si no, el modal es de
           consulta. En modo estado NO existe el bloqueo por «ya reportada»:
           un Supervisor o Técnico puede reportar N cambios al día. */
        var puedeReportar = permisos.cargado && !permisos.soloVista
            && permisos.registrar && permisos.puedeEscribirLista !== false
            && permisos.escrituraGlobal !== false && tajoPermitido(estado.tajo);

        var codigos = catalogoCodigos();
        var opciones = function (seleccion) {
            return '<option value="">(sin motivo)</option>' + codigos.map(function (c) {
                return '<option value="' + escapar(c.codigo) + '"'
                    + (c.codigo === seleccion ? " selected" : "") + ">"
                    + escapar(c.codigo + " · " + acortar(c.texto, 40)) + "</option>";
            }).join("");
        };

        var claseVigente = nVigente === "operativo" ? "is-operativo"
            : nVigente === "standby" ? "is-standby"
                : nVigente === "down" ? "is-down" : "";

        modal.innerHTML = ''
            + '<div class="rd-modal-caja rd-modal-caja-estado" role="document">'
            + '  <div class="rd-modal-head">'
            + '    <div class="rd-modal-head-txt">'
            + '      <h2 class="rd-modal-titulo">Bomba ' + escapar(b.codigo) + '</h2>'
            + '      <p class="rd-modal-meta">' + escapar(nombreTajo(estado.tajo))
            + " · " + escapar(b.lineas.join(" / "))
            + (nivelTexto(b.nivel, "") ? " · " + escapar(nivelTexto(b.nivel, "")) : "")
            + (horaVigente
                ? " · " + (esVivo ? "En vivo " : "") + escapar(horaVigente)
                : "")
            + (motivoVigente ? " · " + escapar(motivoVigente) : "")
            + "</p>"
            + '    </div>'
            + '    <span class="rd-modal-estado ' + claseVigente + '">'
            + escapar(etiquetaEstado(vigente)) + "</span>"
            + '    <button type="button" class="rd-modal-cerrar" data-rd-cerrar '
            + '            aria-label="Cerrar"><i class="fas fa-times" aria-hidden="true"></i></button>'
            + '  </div>'
            + '  <div class="rd-modal-cuerpo rd-cuerpo-estado">'
            + '    <p class="rd-estado-hist-nota"><i class="fas fa-clock-rotate-left" '
            + '        aria-hidden="true"></i> Cada envío crea un <b>registro nuevo</b> '
            + 'en la bitácora: la bomba puede tener varios estados durante el día.</p>'
            + (enCola
                ? '<div class="rd-estado-en-cola"><i class="fas fa-clock" aria-hidden="true"></i>'
                    + " Hay un reporte de estado en cola para esta bomba: se enviará"
                    + " automáticamente al recuperar la conexión.</div>"
                : "")
            + '    <div class="rd-estado-botones" role="group" aria-label="Estado de la bomba">'
            + '      <button type="button" class="rd-eb is-operativo" data-rd-estado-opcion="Operativo">'
            + '        <i class="fas fa-power-off" aria-hidden="true"></i><span>Operativo</span></button>'
            + '      <button type="button" class="rd-eb is-standby" data-rd-estado-opcion="Standby">'
            + '        <i class="fas fa-pause-circle" aria-hidden="true"></i><span>Standby</span></button>'
            + '      <button type="button" class="rd-eb is-down" data-rd-estado-opcion="Down">'
            + '        <i class="fas fa-exclamation-triangle" aria-hidden="true"></i><span>Down</span></button>'
            + '    </div>'
            + '    <label class="rd-campo-estado" data-rd-motivo-caja hidden>'
            + '      <span class="rd-etq" data-rd-motivo-etq>Motivo</span>'            + '      <select class="rd-select" data-rd-motivo>' + opciones("") + "</select>"
            + '    </label>'
            + '    <label class="rd-campo-estado">'
            + '      <span class="rd-etq">Comentario (opcional)</span>'
            + '      <textarea class="rd-obs rd-obs-estado" data-rd-comentario rows="2"'
            + '                placeholder="Detalle breve del cambio de estado"></textarea>'
            + '    </label>'
            + (puedeReportar ? ""
                : '<div class="rd-aviso-consulta"><i class="fas fa-lock" aria-hidden="true"></i>'
                    + " Tu perfil no puede reportar estados: el modal es de consulta.</div>")
            + '  </div>'
            + '  <div class="rd-modal-pie">'
            + '    <button type="button" class="rd-btn rd-btn-secundario" data-rd-cerrar>Cancelar</button>'
            + (puedeReportar
                ? '<button type="button" class="rd-btn rd-btn-primario" data-rd-enviar-estado>'
                    + '<i class="fas fa-paper-plane" aria-hidden="true"></i> Enviar estado</button>'
                : "")
            + '  </div>'
            + "</div>";

        modal.hidden = false;
        modal.removeAttribute("aria-hidden");
        document.body.classList.add("rd-modal-abierto");

        var sel = { estado: nVigente === "down" ? "Down"
            : nVigente === "standby" ? "Standby"
                : nVigente === "operativo" ? "Operativo" : "" };

        function pintarSeleccion() {
            Array.prototype.forEach.call(
                modal.querySelectorAll("[data-rd-estado-opcion]"),
                function (el) {
                    var v = el.getAttribute("data-rd-estado-opcion");
                    el.classList.toggle("is-activo", v === sel.estado);
                    el.setAttribute("aria-pressed", v === sel.estado ? "true" : "false");
                });
            var caja = modal.querySelector("[data-rd-motivo-caja]");
            var etq = modal.querySelector("[data-rd-motivo-etq]");
            if (caja) caja.hidden = sel.estado === "Operativo" || !sel.estado;
            if (etq) etq.textContent = sel.estado === "Down"
                ? "Motivo Down" : "Motivo de Standby";
        }
        pintarSeleccion();

        modal.addEventListener("click", function (ev) {
            var op = ev.target.closest("[data-rd-estado-opcion]");
            if (op) {
                sel.estado = op.getAttribute("data-rd-estado-opcion");
                pintarSeleccion();
                return;
            }
            if (ev.target.closest("[data-rd-cerrar]")) { cerrarModalEstado(); return; }
            if (ev.target.closest("[data-rd-enviar-estado]")) {
                enviarEstadoDesdeModal(modal, b, sel);
            }
        });
        /* Tocar el velo (fuera de la caja) cierra, como en el modal largo. */
        modal.addEventListener("mousedown", function (ev) {
            if (ev.target === modal) cerrarModalEstado();
        });
        modal.__rdCerrarEstado = cerrarModalEstado;

        setTimeout(function () {
            var foco = modal.querySelector("[data-rd-estado-opcion]");
            if (foco) foco.focus();
        }, 40);
    }

    function cerrarModalEstado() {
        var modal = $("[data-rd-modal]");
        if (!modal) return;
        modal.hidden = true;
        modal.setAttribute("aria-hidden", "true");
        modal.innerHTML = "";
        modal.__rdCerrarEstado = null;
        document.body.classList.remove("rd-modal-abierto");
    }

    /* Confirmación + escritura (o encolado) de un evento de estado. */
    function enviarEstadoDesdeModal(modal, b, sel) {
        var elegido = String(sel.estado || "").trim();
        if (!elegido) {
            mostrarToast("Selecciona el estado de la bomba antes de enviar.", "aviso");
            return Promise.resolve();
        }
        var motivoSel = modal.querySelector("[data-rd-motivo]");
        var comentarioEl = modal.querySelector("[data-rd-comentario]");
        var motivo = elegido === "Operativo" ? "" : String((motivoSel && motivoSel.value) || "");
        var comentario = String((comentarioEl && comentarioEl.value) || "").trim();

        var descripcionMotivo = elegido === "Operativo" ? ""
            : elegido === "Down" ? descripcionCodigo(motivo)
                : descripcionCodigo(motivo);

        /* confirmar.js cuando está disponible; si no, confirmación nativa.
           Se pide SIEMPRE, tanto para escribir en línea como para encolar. */
        var detalle = "Bomba " + b.codigo + " · " + nombreTajo(estado.tajo)
            + " · " + b.lineas.join(" / ")
            + "\nNuevo estado: " + elegido
            + (motivo ? "\nMotivo: " + motivo + (descripcionMotivo ? " · " + descripcionMotivo : "") : "")
            + (comentario ? "\nComentario: " + comentario : "");

        var promesaConfirmar;
        if (window.Confirmar && typeof window.Confirmar.pedir === "function") {
            promesaConfirmar = window.Confirmar.pedir({
                titulo: "¿Estás seguro de reportar este estado?",
                texto: detalle.replace(/\n/g, "<br>"),
                aceptar: "Sí, enviar estado",
                cancelar: "Cancelar"
            });
        } else if (window.Swal) {
            promesaConfirmar = window.Swal.fire({
                title: "¿Estás seguro de reportar este estado?",
                text: detalle,
                icon: "question",
                showCancelButton: true,
                confirmButtonText: "Sí, enviar estado",
                cancelButtonText: "Cancelar",
                confirmButtonColor: "#00AFAA"
            }).then(function (r) { return !!(r && r.isConfirmed); });
        } else {
            promesaConfirmar = Promise.resolve(window.confirm(
                "¿Estás seguro de reportar este estado?\n\n" + detalle));
        }

        return promesaConfirmar.then(function (ok) {
            if (!ok) return false;   // canceló: se queda en el modal, sin perder nada

            var evento = {
                bomba: b.codigo,
                tajo: estado.tajo,
                estacion: b.codigo,
                estado: elegido,
                motivoStandby: elegido === "Standby" ? motivo : "",
                motivoDown: elegido === "Down" ? motivo : "",
                observaciones: comentario,
                tecnico: estado.tecnico || "",
                turnoRef: turnoActual().turno,
                fechaHora: new Date().toISOString()
            };

            cerrarModalEstado();
            return guardarEventoEstado(evento);
        });
    }

    /* Escribe el evento. Con red va directo a SharePoint; sin red (o si la
       sesión está caída) se encola y se envía al reconectar. NUNCA descarta. */
    function guardarEventoEstado(evento) {
        var api = window.SPApi;
        var sinRed = navigator.onLine === false || permisos.sinRed
            || cola.sesionExpirada || !api || typeof api.guardarEstadoBitacora !== "function";

        if (sinRed) return encolarEventoEstado(evento);

        /* Reflejo inmediato en memoria: el color cambia ya, sin esperar la
           relectura. Si el POST falla, se revierte al encolar. */
        aplicarEstadoEnModelo(evento.bomba, evento.estado);
        var previsual = {            id: "local-" + Date.now(),
            itemId: 0,
            idEnvio: "BT-LOCAL",
            estacionCodigo: evento.bomba,
            estacionId: evento.bomba,
            fecha: evento.fechaHora,
            cedula: evento.tecnico,
            tajo: tajoParaLista(evento.tajo),
            turno: evento.turnoRef,
            legado: false,
            estadoActual: evento.estado,
            codigoStandby: evento.motivoStandby,
            codigoDown: evento.motivoDown,
            descripcionStandby: descripcionCodigo(evento.motivoStandby),
            descripcionDown: descripcionCodigo(evento.motivoDown),
            comentario: evento.observaciones,
            observaciones: evento.observaciones,
            fuente: "Bitácora de estados"
        };
        estado.registros[evento.bomba] = previsual;
        pintarDiagrama();
        pintarResumenVivo();
        mostrarGuardando("Reportando estado · bomba " + evento.bomba + "…");

        return api.guardarEstadoBitacora(evento).then(function (res) {
            if (res && res.ID) previsual.itemId = res.ID;
            estado.registros[evento.bomba] = previsual;
            pintarDiagrama();
            pintarResumenVivo();
            ocultarGuardando();
            mostrarToast("Estado reportado · " + evento.bomba + " · "
                + evento.estado, "ok");
            return res;
        }).catch(function (error) {
            /* El POST no confirmó: se revierte el reflejo optimista y el
               evento pasa a la cola local. Nada se pierde. */
            ocultarGuardando();
            delete estado.registros[evento.bomba];
            pintarDiagrama();
            mostrarToast("No se pudo enviar el estado. Se guardó en cola.", "aviso");
            encolarEventoEstado(evento);
            return null;
        });
    }

    function encolarEventoEstado(evento) {
        var items = leerColaEstados();
        items.push(Object.assign({}, evento, {
            clave: "BT|" + evento.bomba + "|" + evento.fechaHora,
            guardadoEn: new Date().toISOString(),
            sync: "esperando"
        }));
        escribirColaEstados(items);
        mostrarToast("Estado en cola: se enviará al recuperar la conexión.", "aviso");
        return Promise.resolve(null);
    }

    /* Envía la cola de estados en orden cronológico. Respeta permisos y
       revalidación: si el perfil perdió la escritura, los ítems quedan. */
    function sincronizarColaEstados() {
        var api = window.SPApi;
        if (!api || typeof api.guardarEstadoBitacora !== "function") return Promise.resolve(0);
        if (navigator.onLine === false) return Promise.resolve(0);
        if (permisos.disponible === false || permisos.sinVerificar) return Promise.resolve(0);
        if (!puedeEscribirAhora()) return Promise.resolve(0);

        var items = leerColaEstados();
        if (!items.length) return Promise.resolve(0);

        items.sort(function (a, b) {
            return String(a.fechaHora || "").localeCompare(String(b.fechaHora || ""));
        });

        var enviados = 0;
        var cadena = Promise.resolve();
        items.forEach(function (it) {
            cadena = cadena.then(function () {
                var actual = leerColaEstados().filter(function (x) { return x.clave === it.clave; });
                if (!actual.length) return null;
                return api.guardarEstadoBitacora({
                    bomba: it.bomba, tajo: it.tajo, estacion: it.estacion,
                    estado: it.estado, motivoStandby: it.motivoStandby,
                    motivoDown: it.motivoDown, observaciones: it.observaciones,
                    tecnico: it.tecnico, turnoRef: it.turnoRef, fechaHora: it.fechaHora
                }).then(function () {
                    enviados++;
                    escribirColaEstados(leerColaEstados().filter(function (x) {
                        return x.clave !== it.clave;
                    }));
                }).catch(function () { return null; });
            });
        });
        return cadena.then(function () {
            if (enviados) {
                mostrarToast(enviados + (enviados === 1
                    ? " estado sincronizado." : " estados sincronizados."), "ok");
            }
            return enviados;
        });
    }

    function abrirModal(codigo) {
        var b = null;
        for (var i = 0; i < estado.bombas.length; i++) {
            if (estado.bombas[i].codigo === codigo) { b = estado.bombas[i]; break; }
        }
        if (!b) return;

        /* En modo «estado» el modal es otro: compacto, sin horas, sin turno
           y sin panel 3D. Se delega antes de construir el formulario largo. */
        if (estado.modo === "estado") { abrirModalEstado(b); return; }

        estado.bombaAbierta = b;
        estado.sucio = false;

        var reg = estado.registros[codigo] || null;
        var modal = $("[data-rd-modal]");
        if (!modal) return;

        var codigos = catalogoCodigos();
        var opciones = function (seleccion) {
            return '<option value="">(sin motivo)</option>' + codigos.map(function (c) {
                return '<option value="' + escapar(c.codigo) + '"'
                    + (c.codigo === seleccion ? " selected" : "") + ">"
                    + escapar(c.codigo + " · " + acortar(c.texto, 42)) + "</option>";
            }).join("");
        };

        var hOp = reg ? num(reg.horasOperacion) : "";
        var hSb = reg ? num(reg.horasStandby) : "";
        var hDn = reg ? num(reg.horasDown) : "";
        var cSb = reg ? String(reg.codigoStandby || "") : "";
        var cDn = reg ? String(reg.codigoDown || "") : "";
        var obs = reg ? String(reg.observaciones || "") : "";

        var nEstado = reg ? normalizarEstado(reg.estadoActual) : normalizarEstado(b.estado);
        var claseEstado = nEstado === "operativo" ? "is-operativo"
            : nEstado === "standby" ? "is-standby"
                : nEstado === "down" ? "is-down" : "";
        var textoEstado = reg ? etiquetaEstado(reg.estadoActual) : etiquetaEstado(b.estado);

        var nivel = nivelTexto(b.nivel, "");
        var lineaTxt = b.lineas.join(" / ");
        var esCompartida = b.lineas.length > 1;

        /* ------------------------------------------------------------
           ¿Este modal se abre en SOLO LECTURA?
           Tres motivos independientes, de más fuerte a más débil:

           1. El perfil no puede escribir nada (solo vista global o por tajo).
           2. La bomba ya tiene registro confirmado del día y el perfil no
              puede corregir existentes (Técnico). Regla pedida por el
              cliente: «solo un Supervisor o Administrador puede corregirlo».
           3. La bomba está en cola local: manda el borrador del técnico, no
              el servidor, pero si no puede escribir tampoco lo edita.

           El aviso cambia según el motivo: no es lo mismo «no tienes
           permiso» que «este registro ya fue reportado».
           ------------------------------------------------------------ */
        var enColaEsta = estaEnCola(codigo);
        var tieneRegistro = !!reg && !enColaEsta;
        /* Un registro LEGADO (sin TURNO) es el consolidado de 24 h de una
           regla anterior. NO se edita desde un turno de 12 h: se muestra como
           consulta histórica. Así el formulario nunca mezcla las dos reglas y
           las horas digitadas siempre suman 12. */
        var esLegado = tieneRegistro && !normalizarTurno(reg.turno);
        var sinEscrituraGlobal = !puedeEscribirAhora();
        /* CANDADO ANTI-EVASIÓN OFFLINE (v14.67)
           ----------------------------------------------------------
           Si la bomba ya tiene registro CONFIRMADO del servidor en la caché
           local (`✓ Reportada`), el rol sin `PuedeEditarExistentes` no puede
           editarla aunque apague el Wi-Fi. Antes el bloqueo dependía de una
           lectura en vivo y, sin red, el modal se abría editable: bastaba
           cortar la conexión para saltarse la restricción. */
        var bloqueadaPorRol = tieneRegistro && !permisos.editarExistentes;
        var soloLectura = sinEscrituraGlobal || bloqueadaPorRol || esLegado;

        var avisoLectura = "";
        if (sinEscrituraGlobal) {
            avisoLectura = permisos.detalle
                || "Tu perfil no permite modificar registros en esta vista.";
        } else if (esLegado) {
            avisoLectura = "Registro histórico de 24 h, anterior a los turnos. "
                + "Se muestra solo como referencia y no se modifica desde aquí.";
        } else if (bloqueadaPorRol) {
            avisoLectura = "Este registro del turno " + (normalizarTurno(estado.turno) || "")
                + " ya fue reportado. Solo un Supervisor o Administrador puede corregirlo.";
        }

        /* Estado previo = el último reportado para esta bomba hoy (si hay
           registro del día) o el estado vigente de referencia. Se guarda para
           la barra de contexto y el aviso de transición.
           "Sin estado" NO es un estado del catálogo: significa que la bomba
           nunca tuvo un reporte previo y debe mostrarse el placeholder.

           ORIGEN Y HORA (v14.72): si el estado vigente viene de
           `BomBitacoraEstados` y es más reciente que el cierre del turno, la
           franja lo dice —«down · reportado en vivo 17:32»— para que el
           técnico no pierda el hilo al cerrar horas. */
        var vigenteEquipo = null;
        (estado.bombas || []).forEach(function (x) {
            if (x.codigo === codigo) vigenteEquipo = x;
        });
        var previoEstado = reg ? etiquetaEstado(reg.estadoActual) : etiquetaEstado(b.estado);
        var previoTiene = normalizarEstado(previoEstado) !== "sin estado";
        var origenPrevio = vigenteEquipo && vigenteEquipo.estadoOrigen === "bitacora"
            ? "bitacora"
            : (reg ? "formulario" : (vigenteEquipo && vigenteEquipo.estadoOrigen) || "lista");
        var textoOrigenPrevio = "";
        if (previoTiene && origenPrevio === "bitacora") {
            var horaVivo = horaCorta(vigenteEquipo && vigenteEquipo.estadoFecha);
            textoOrigenPrevio = "reportado en vivo" + (horaVivo ? " " + horaVivo : "");
        } else if (previoTiene && origenPrevio === "formulario") {
            textoOrigenPrevio = "cierre de turno";
        }
        /* Motivo legible del evento en vivo, si lo hay. */
        var motivoPrevio = vigenteEquipo && vigenteEquipo.estadoOrigen === "bitacora"
            ? String(vigenteEquipo.estadoMotivoTexto || "")
            : "";

        /* Botones de estado TOGGLE. No usan <input type=radio> para poder
           desmarcarse al pulsar de nuevo el que ya estaba activo. El valor
           que se envía a SharePoint sigue siendo exactamente el mismo:
           Operativo / Standby / Down. */
        var estadosHtml = ESTADOS.map(function (e) {
            var clave = normalizarEstado(e).replace(/\s+/g, "");
            var marcado = reg ? normalizarEstado(reg.estadoActual) === normalizarEstado(e) : false;
            return '<button type="button" class="rd-estado-op is-' + clave
                + (marcado ? " is-marcado" : "") + '"'
                + ' data-rd-estado="' + escapar(e) + '"'
                + (soloLectura ? " disabled" : "")
                + ' aria-pressed="' + (marcado ? "true" : "false") + '">'
                + "<span>" + escapar(e) + "</span></button>";
        }).join("");
        var haySeleccion = ESTADOS.some(function (e) {
            return reg && normalizarEstado(reg.estadoActual) === normalizarEstado(e);
        });

        /* Atributos de solo lectura para los campos. `disabled` en los
           <select> y `readonly` en los de texto: así no se pueden cambiar ni
           con teclado ni con autocompletar, y el navegador no los envía. */
        var roInput = soloLectura ? ' readonly aria-readonly="true"' : "";
        var roSelect = soloLectura ? ' disabled aria-disabled="true"' : "";

        modal.innerHTML = ''
            + '<div class="rd-modal-caja' + (soloLectura ? " is-solo-lectura" : "") + '" role="document">'

            + '  <div class="rd-modal-head">'
            + '    <div class="rd-modal-head-txt">'
            + '      <h2 class="rd-modal-titulo" id="rd-modal-titulo">Bomba '
            + escapar(b.codigo) + "</h2>"
            + '      <p class="rd-modal-meta">' + escapar(nombreTajo(estado.tajo))
            + " · Línea " + escapar(lineaTxt) + " · Nivel " + escapar(nivel || "”")
            + " · " + escapar(fechaLarga(estado.fecha))
            + (normalizarTurno(estado.turno)
                ? " · <b>" + escapar(normalizarTurno(estado.turno)) + "</b>"
                : "")
            + "</p>"
            + "    </div>"
            + '    <button type="button" class="rd-modal-cerrar" data-rd-cerrar '
            + 'aria-label="Cerrar"><i class="fas fa-times" aria-hidden="true"></i></button>'
            + "  </div>"

            + (esCompartida ? '<p class="rd-aviso-compartida">'
                + "Equipo compartido entre " + escapar(b.lineas.join(" y "))
                + ": este registro único cubre ambos recorridos y no se duplica.</p>" : "")

            + '  <div class="rd-modal-cuerpo">'

            /* --- Visor 3D --- */
            + '    <div class="rd-visor">'
            + '      <span class="rd-visor-estado ' + claseEstado + '">'
            + '<i></i>' + escapar(textoEstado)
            + (reg ? " · registro del día" : " · referencia vigente") + "</span>"
            + '      <div class="rd-visor-canvas" data-rd-visor></div>'
            + '      <div class="rd-visor-ficha">'
            + '        <b data-rd-visor-titulo>Bomba centrífuga</b>'
            + '        <span data-rd-visor-desc></span>'
            + "      </div>"
            + '      <div class="rd-visor-nav">'
            + '        <button type="button" class="rd-visor-pill" data-rd-enfoque="bomba">Bomba</button>'
            + '        <button type="button" class="rd-visor-pill" data-rd-enfoque="motor">Motor</button>'
            + '        <button type="button" class="rd-visor-pill" data-rd-enfoque="valvulas">Tren de válvulas</button>'
            + '        <button type="button" class="rd-visor-pill" data-rd-enfoque="completa">Vista completa</button>'
            + '        <button type="button" class="rd-visor-pill" data-rd-reensamblar>Reensamblar</button>'
            + "      </div>"
            + "    </div>"

            /* --- Formulario --- */
            + '    <div class="rd-form-col">'
            + '      <form class="rd-form" data-rd-form novalidate>'
            + (soloLectura
                ? '<div class="rd-aviso-lectura"><i class="fas fa-lock" aria-hidden="true"></i>'
                    + "<span>" + escapar(avisoLectura) + "</span></div>"
                : "")
            + (reg && !soloLectura ? '<div class="rd-aviso-existente"><i class="fas fa-pen-to-square" '
                + 'aria-hidden="true"></i><span>Ya existe un registro para esta bomba en este turno'
                + (reg.turno ? " (" + escapar(reg.turno) + ")" : " (registro de 24 h)")
                + (reg.cedula ? " de " + escapar(reg.cedula) : "")
                + ". Estás corrigiendo el registro existente.</span></div>" : "")

            /* ============ BLOQUE 1: TIEMPOS ============ */
            /* Orden del formulario (de arriba abajo, 3 columnas):
                 1. barra de avance del turno (12 h)
                 2. Horas operación | Horas standby | Horas Down
                 3. Turno | Motivo de standby | Motivo Down
                 4. Observaciones (2 columnas) | Total de horas
               Los <select> y el textarea miden lo mismo de alto para que la
               fila quede nivelada por el borde inferior. */

            + '        <div class="rd-campo-ancho"><div class="rd-horas-barra">'
            + '          <span class="rd-horas-txt" data-rd-total-num>0 / ' + HORAS_TURNO + " h</span>"
            + '          <span class="rd-horas-track">'
            + '            <span class="rd-h-op" data-rd-bar-op style="width:0%"></span>'
            + '            <span class="rd-h-sb" data-rd-bar-sb style="width:0%"></span>'
            + '            <span class="rd-h-dn" data-rd-bar-dn style="width:0%"></span>'
            + "          </span>"
            + "        </div></div>"

            + '        <div><label class="rd-etq" for="rd-hop">Horas operación'
            + ' <span class="rd-obligatorio">*</span></label>'
            + '          <input id="rd-hop" name="horasOperacion" type="number" inputmode="decimal"'
            + ' min="0" max="' + HORAS_TURNO + '" step="0.5" placeholder="0 a ' + HORAS_TURNO
            + '" value="' + escapar(hOp) + '"' + roInput + '>'
            + '          <span class="rd-msg-error" data-err="horasOperacion"></span></div>'

            + '        <div><label class="rd-etq" for="rd-hsb">Horas standby'
            + ' <span class="rd-obligatorio">*</span></label>'
            + '          <input id="rd-hsb" name="horasStandby" type="number" inputmode="decimal"'
            + ' min="0" max="' + HORAS_TURNO + '" step="0.5" placeholder="0 a ' + HORAS_TURNO
            + '" value="' + escapar(hSb) + '"' + roInput + '>'
            + '          <span class="rd-msg-error" data-err="horasStandby"></span></div>'

            + '        <div><label class="rd-etq" for="rd-hdn">Horas Down'
            + ' <span class="rd-obligatorio">*</span></label>'
            + '          <input id="rd-hdn" name="horasDown" type="number" inputmode="decimal"'
            + ' min="0" max="' + HORAS_TURNO + '" step="0.5" placeholder="0 a ' + HORAS_TURNO
            + '" value="' + escapar(hDn) + '"' + roInput + '>'
            + '          <span class="rd-msg-error" data-err="horasDown"></span></div>'

            /* Fila 3 (diseño aprobado): Turno | Motivo standby | Motivo Down.
               El Turno va PRIMERO: es el dato de contexto del registro y se
               precarga solo con el cálculo UTC-5. Se muestra como lista
               (deshabilitada) para que se lea igual que los demás campos,
               pero no se pueda cambiar desde aquí. */
            + '        <div><label class="rd-etq" for="rd-turno">Turno</label>'
            + '          <select id="rd-turno" name="turno" class="rd-turno-input"'
            + ' data-rd-turno-modal disabled aria-disabled="true">'
            + TURNOS.map(function (t) {
                return '<option value="' + escapar(t) + '"'
                    + (normalizarTurno(estado.turno) === t ? " selected" : "")
                    + ">" + escapar(t) + "</option>";
            }).join("")
            + "          </select>"
            + '          <span class="rd-msg-error" data-err="turno"></span></div>'

            + '        <div><label class="rd-etq" for="rd-csb">Motivo de standby</label>'
            + '          <select id="rd-csb" name="codigoStandby"' + roSelect + '>' + opciones(cSb) + "</select>"
            + '          <span class="rd-msg-error" data-err="codigoStandby"></span></div>'

            + '        <div><label class="rd-etq" for="rd-cdn">Motivo Down</label>'
            + '          <select id="rd-cdn" name="codigoDown"' + roSelect + '>' + opciones(cDn) + "</select>"
            + '          <span class="rd-msg-error" data-err="codigoDown"></span></div>'

            /* Fila 4: Observaciones ocupa DOS columnas y la caja de totales
               cierra a la derecha. rows="1" + resize:none para que mida
               exactamente lo mismo que los <select> y la fila quede nivelada.
               El rótulo del total es un <label> vacío real (no un span) para
               heredar el mismo margen inferior que los demás y no dejar el
               desnivel que se veía antes. */
            + '        <div class="rd-obs-campo"><label class="rd-etq" for="rd-obs">Observaciones</label>'
            + '          <textarea id="rd-obs" name="observaciones" rows="1" maxlength="255"'
            + ' class="rd-obs" placeholder="Opcional"' + roInput + '>' + escapar(obs) + "</textarea>"
            + '          <span class="rd-msg-error" data-err="observaciones"></span></div>'

            + '        <div class="rd-total-campo"><label class="rd-etq" aria-hidden="true">&nbsp;</label>'
            + '          <div class="rd-total-horas" data-rd-total>'
            + '            <span>Total</span>'
            + '            <b data-rd-total-val>0</b>'
            + '            <span class="rd-total-hint" data-rd-total-hint>Faltan ' + HORAS_TURNO
            + " h</span>"
            + "          </div></div>"

            /* ============ BLOQUE 2: ESTADO FINAL ============ */

            + '        <div class="rd-campo-ancho">'
            + '          <div class="rd-estado-ctx" data-rd-estado-ctx>'
            + '            <span class="rd-estado-ctx-prev">'
            + '<i class="' + (previoTiene
                ? "is-" + normalizarEstado(previoEstado).replace(/\s+/g, "")
                : "is-sin") + '" aria-hidden="true"></i>'
            + (previoTiene
                ? "Último estado reportado: <b>" + escapar(previoEstado) + "</b>"
                    + (textoOrigenPrevio
                        ? ' <span class="rd-estado-ctx-origen">· '
                            + escapar(textoOrigenPrevio) + "</span>" : "")
                    + (motivoPrevio
                        ? ' <span class="rd-estado-ctx-motivo">· '
                            + escapar(motivoPrevio) + "</span>" : "")
                : "Sin estado previo registrado")
            + "            </span>"
            + '            <span class="rd-estado-ctx-msg" data-rd-estado-msg>'
            + "Selecciona el estado actual de la bomba</span>"
            + "          </div>"
            + "        </div>"

            + '        <div class="rd-campo-ancho">'
            + '          <label class="rd-etq">Estado final de la bomba <span class="rd-obligatorio">*</span></label>'
            + '          <div class="rd-estados-grupo' + (haySeleccion ? " is-activo" : "")
            + '" data-rd-estados>' + estadosHtml + "</div>"
            + '          <span class="rd-msg-error" data-err="estado"></span>'
            + "        </div>"

            + "      </form>"
            + '      <div class="rd-modal-pie">'
            + (soloLectura
                ? '<button type="button" class="rd-btn rd-btn-primario" data-rd-cancelar>Cerrar</button>'
                : '<button type="button" class="rd-btn rd-btn-secundario" data-rd-cancelar>Cancelar</button>'
                    + '<button type="button" class="rd-btn rd-btn-primario" data-rd-guardar>'
                    + '<i class="fas fa-floppy-disk" aria-hidden="true"></i> Guardar registro</button>')
            + "      </div>"
            + "    </div>"
            + "  </div>"
            + "</div>";

        modal.hidden = false;
        document.body.style.overflow = "hidden";

        /* Estado previo al registro actual: se conserva en el nodo para que
           el aviso de transición no dependa de volver a leer el modelo. */
        modal.__rdEstadoPrevio = previoTiene ? previoEstado : "";
        /* Meta de horas del formulario: SIEMPRE 12 h. Un registro legado de
           24 h se abre en solo lectura como consulta histórica, así que el
           formulario nunca llega a pedir 24 h ni a mostrar «0 / 24 h». */
        modal.__rdMetaHoras = HORAS_TURNO;

        enlazarModal(modal);
        recalcTotal(modal);

        /* El visor se monta tras insertar el DOM: necesita medidas reales. */
        var cont = $("[data-rd-visor]", modal);
        window.setTimeout(function () {
            if (!cont || !document.body.contains(cont)) return;
            montarVisor3D(cont, b);
            window.setTimeout(function () {
                redimensionar3D(cont);
                dispararEnsamblaje();
            }, 30);
        }, 20);

        if (!window.__rdResize3D) {
            window.__rdResize3D = function () {
                redimensionar3D($("[data-rd-visor]"));
            };
            window.addEventListener("resize", window.__rdResize3D);
        }

        /* Foco de accesibilidad SIN abrir el teclado virtual.
           Antes se hacía `.focus()` en el primer input, lo que en tablet
           desplegaba el teclado y tapaba el visor 3D y los botones de estado.
           Ahora se enfoca la caja del modal (tabindex="-1", sin outline) y se
           descarta cualquier input que el navegador hubiera enfocado solo. */
        var caja = $(".rd-modal-caja", modal);
        if (caja) {
            caja.setAttribute("tabindex", "-1");
            caja.style.outline = "none";
            try { caja.focus({ preventScroll: true }); } catch (e) { caja.focus(); }
        }
        var act = document.activeElement;
        if (act && act !== caja && /^(INPUT|TEXTAREA|SELECT)$/.test(act.tagName || "")) {
            act.blur();
        }

        actualizarCtxEstado(modal);

        /* Instantánea del formulario tal como se abrió. Todo cambio posterior
           se compara contra ella para el aviso de "cambios sin confirmar".
           En solo lectura no hay borrador posible: no se toma instantánea. */
        modal.__rdSoloLectura = soloLectura;
        modal.__rdInstantanea = soloLectura ? null : instantaneaFormulario(modal);
        estado.sucio = false;

        /* Verificación EN VIVO de esa bomba: si otra tablet la registró o
           cambió hace un momento, la tarjeta y el modal pueden estar
           mostrando el dato viejo. Se pide a SharePoint el registro de HOY de
           esa bomba (GET directo, sin caché, una sola fila) y, si difiere, se
           actualizan el contexto de estado y la tarjeta de fondo —solo si el
           técnico todavía no ha tocado nada. */
        refrescarBombaDesdeSharePoint(codigo, modal);
    }

    function refrescarBombaDesdeSharePoint(codigo, modal) {
        var api = window.SPApi;
        if (!api || typeof api.getRegistroDiaBomba !== "function") return;
        if (navigator.onLine === false) return;
        if (estaEnCola(codigo)) return;   // manda el borrador local

        var mi = estado.peticion;
        api.getRegistroDiaBomba(codigo, estado.fecha, estado.tajo, estado.turno).then(function (fila) {
            if (!fila || !fila.existe) return;
            if (mi !== estado.peticion) return;              // cambió el tajo
            if (!modal || modal.hidden) return;              // ya se cerró
            if (hayCambiosSinGuardar(modal)) return;         // el técnico empezó

            var estadoNuevo = normalizarEstado(fila.estado);
            var estadoPrevio = normalizarEstado(modal.__rdEstadoPrevio);
            var yaReportada = !!estado.registros[codigo];
            var mismoDato = estadoNuevo === estadoPrevio && yaReportada
                && !!estado.registros[codigo]
                && Number(estado.registros[codigo].itemId || 0) === Number(fila.itemId || 0);
            if (mismoDato) return;

            /* El estado vigente del modal y de la tarjeta se sincronizan. */
            if (estadoNuevo) {
                modal.__rdEstadoPrevio = estadoNuevo;
                var etq = $("[data-rd-estado-previo-txt]", modal);
                if (etq) etq.textContent = etiquetaEstado(estadoNuevo);
            }
            /* Horas y motivos solo se pintan si el técnico no escribió nada:
               nunca se pisa lo que está digitando. */
            pintarFilaEnModal(modal, fila);
            actualizarCtxEstado(modal);
            modal.__rdInstantanea = instantaneaFormulario(modal);

            /* Y la tarjeta del diagrama, en silencio. */
            aplicarFilaEnModelo(codigo, fila);
            mostrarEstado("ok", "");
            pintarDiagrama();
            pintarAvance();
            mostrarToast("Estado actualizado desde SharePoint.", "info");
        }).catch(function () { /* la verificación en vivo nunca bloquea */ });
    }

    /* Refleja en el formulario la fila fresca de SharePoint. Solo se pinta
       si el técnico NO ha escrito nada (la comprobación la hace quien llama).
       El estado NO se marca aquí a propósito: marcarlo por él sería decidir
       un registro que aún no ha confirmado. */
    function pintarFilaEnModal(modal, fila) {
        if (!modal || !fila || !fila.existe) return;
        var set = function (nombre, valor) {
            var el = modal.querySelector('[name="' + nombre + '"]');
            if (!el) return;
            el.value = valor == null ? "" : String(valor);
        };
        set("horasOperacion", fila.horasOperacion);
        set("horasStandby", fila.horasStandby);
        set("horasDown", fila.horasDown);
        set("codigoStandby", fila.codigoStandby);
        set("codigoDown", fila.codigoDown);
        set("observaciones", fila.observaciones);
        recalcTotal(modal);
    }

    /* Refleja en el modelo la fila fresca de UNA bomba. No toca la cola ni
       las demás bombas. */
    function aplicarFilaEnModelo(codigo, fila) {
        if (!fila || !fila.existe) {
            delete estado.registros[codigo];
            return;
        }
        var previo = estado.registros[codigo] || {};
        estado.registros[codigo] = Object.assign({}, previo, {
            itemId: fila.itemId,
            estado: fila.estado,
            fecha: fila.fecha,
            tajo: fila.tajo,
            turno: fila.turno || "",
            legado: !!fila.legado,
            horasOperacion: fila.horasOperacion,
            horasStandby: fila.horasStandby,
            codigoStandby: fila.codigoStandby,
            horasDown: fila.horasDown,
            codigoDown: fila.codigoDown,
            observaciones: fila.observaciones
        });
        var e = normalizarEstado(fila.estado);
        if (e) aplicarEstadoEnModelo(codigo, e);
    }

    /* Sincroniza la barra de contexto (último estado vs. seleccionado) y el
       aviso de transición. Se llama al abrir y en cada clic de estado. */
    function actualizarCtxEstado(modal) {
        var ctx = $("[data-rd-estado-ctx]", modal);
        if (!ctx) return;
        var msg = $("[data-rd-estado-msg]", modal);
        var grupo = $("[data-rd-estados]", modal);
        if (!msg || !grupo) return;

        var previo = modal.__rdEstadoPrevio || "";
        var marcado = grupo.querySelector(".rd-estado-op.is-marcado");
        var elegido = marcado ? marcado.getAttribute("data-rd-estado") : "";

        grupo.classList.toggle("is-activo", !!elegido);

        msg.classList.remove("is-cambio", "is-igual", "is-nuevo");
        if (!elegido) {
            msg.textContent = "Selecciona el estado actual de la bomba.";
        } else if (!previo) {
            msg.classList.add("is-nuevo");
            msg.textContent = "Estado a registrar: " + elegido + ".";
        } else if (normalizarEstado(previo) === normalizarEstado(elegido)) {
            msg.classList.add("is-igual");
            msg.textContent = "La bomba mantiene el mismo estado (" + elegido + ").";
        } else {
            msg.classList.add("is-cambio");
            msg.textContent = "La bomba pasará de " + previo + " a " + elegido + ".";
        }
    }

    /* Instantánea del formulario al abrir. Se compara contra ella para saber
       si hay cambios reales sin guardar. */
    function instantaneaFormulario(modal) {
        var leer = function (sel) {
            var el = modal.querySelector(sel);
            return el ? String(el.value == null ? "" : el.value).trim() : "";
        };
        var marcado = modal.querySelector(".rd-estado-op.is-marcado");
        return {
            estado: marcado ? (marcado.getAttribute("data-rd-estado") || "") : "",
            horasOperacion: leer('[name="horasOperacion"]'),
            horasStandby: leer('[name="horasStandby"]'),
            horasDown: leer('[name="horasDown"]'),
            codigoStandby: leer('[name="codigoStandby"]'),
            codigoDown: leer('[name="codigoDown"]'),
            observaciones: leer('[name="observaciones"]')
        };
    }

    function hayCambiosSinGuardar(modal) {
        /* En solo lectura no hay nada que perder: no se intercepta el cierre. */
        if (modal && modal.__rdSoloLectura) return false;
        var base = modal.__rdInstantanea;
        if (!base) return false;
        var ahora = instantaneaFormulario(modal);
        var claves = Object.keys(base);
        for (var i = 0; i < claves.length; i++) {
            var k = claves[i];
            if (String(base[k] || "") !== String(ahora[k] || "")) return true;
        }
        return false;
    }

    /* Cierre con confirmación cuando hay borrador sin guardar.
       `forzar = true` salta la pregunta (lo usa el guardado exitoso). */
    function cerrarModal(forzar) {
        var modal = $("[data-rd-modal]");
        if (!modal) return;

        if (!forzar && hayCambiosSinGuardar(modal)) {
            pedirConfirmacionSalida(modal);
            return;
        }
        descartarBorradorYcerrar();
    }

    function descartarBorradorYcerrar() {
        var modal = $("[data-rd-modal]");
        if (!modal) return;
        destruir3D();
        modal.hidden = true;
        modal.innerHTML = "";
        document.body.style.overflow = "";
        modal.__rdInstantanea = null;
        /* El borrador muere aquí: `estado.registros` y `estado.estadosPorBomba`
           nunca se tocaron, así que la tarjeta del diagrama sigue intacta. */
        estado.bombaAbierta = null;
        estado.sucio = false;
    }

    /* Modal encima del modal: título, mensaje con el código de bomba y dos
       salidas claras. Nada destructivo por defecto. */
    function pedirConfirmacionSalida(modal) {
        if (modal.querySelector(".rd-confirma")) return;   // ya está abierto

        var codigo = (estado.bombaAbierta && estado.bombaAbierta.codigo) || "";
        var capa = document.createElement("div");
        capa.className = "rd-confirma";
        capa.setAttribute("role", "dialog");
        capa.setAttribute("aria-modal", "true");
        capa.setAttribute("aria-labelledby", "rd-confirma-tit");
        capa.innerHTML = ''
            + '<div class="rd-confirma-caja">'
            + '  <h3 class="rd-confirma-tit" id="rd-confirma-tit">'
            + '    Tienes cambios sin confirmar</h3>'
            + '  <p class="rd-confirma-txt">Vas a salir sin guardar el registro de la '
            + 'bomba <b>' + escapar(codigo) + '</b>. Si sales ahora, los cambios no se '
            + 'aplicarán y la bomba conservará su estado actual.</p>'
            + '  <div class="rd-confirma-pie">'
            + '    <button type="button" class="rd-btn rd-btn-secundario" data-rd-seguir>'
            + '      Seguir editando</button>'
            + '    <button type="button" class="rd-btn rd-btn-peligro" data-rd-salir>'
            + '      Salir sin guardar</button>'
            + '  </div>'
            + '</div>';

        modal.appendChild(capa);

        var seguir = capa.querySelector("[data-rd-seguir]");
        var salir = capa.querySelector("[data-rd-salir]");
        if (seguir) {
            seguir.addEventListener("click", function () {
                capa.parentNode && capa.parentNode.removeChild(capa);
                var caja = $(".rd-modal-caja", modal);
                if (caja) { try { caja.focus({ preventScroll: true }); } catch (e) { } }
            });
            seguir.focus();
        }
        if (salir) {
            salir.addEventListener("click", function () {
                descartarBorradorYcerrar();
            });
        }
        capa.addEventListener("keydown", function (ev) {
            if (ev.key === "Escape") {
                ev.preventDefault();
                ev.stopPropagation();
                if (seguir) seguir.click();
            }
        });
    }

    function enlazarModal(modal) {
        var cerrar = $("[data-rd-cerrar]", modal);
        var cancelar = $("[data-rd-cancelar]", modal);
        var guardar = $("[data-rd-guardar]", modal);
        var form = $("[data-rd-form]", modal);

        if (cerrar) cerrar.addEventListener("click", function () { cerrarModal(false); });
        if (cancelar) cancelar.addEventListener("click", function () { cerrarModal(false); });

        modal.addEventListener("mousedown", function (ev) {
            if (ev.target === modal) cerrarModal(false);
        });

        /* Navegación 3D entre componentes. */
        $$("[data-rd-enfoque]", modal).forEach(function (btn) {
            btn.addEventListener("click", function () {
                aplicarEnfoque3D(btn.getAttribute("data-rd-enfoque"));
            });
        });
        var reens = $("[data-rd-reensamblar]", modal);
        if (reens) reens.addEventListener("click", dispararEnsamblaje);

        /* Botones de estado: TOGGLE real. Pulsar el que ya está marcado lo
           desmarca (queda sin selección y la validación vuelve a exigirlo). */
        var grupo = $("[data-rd-estados]", modal);
        if (grupo) {
            grupo.addEventListener("click", function (ev) {
                var btn = ev.target.closest("[data-rd-estado]");
                if (!btn || !grupo.contains(btn)) return;
                ev.preventDefault();
                var yaMarcado = btn.classList.contains("is-marcado");

                $$(".rd-estado-op", grupo).forEach(function (b) {
                    b.classList.remove("is-marcado");
                    b.setAttribute("aria-pressed", "false");
                });
                if (!yaMarcado) {
                    btn.classList.add("is-marcado");
                    btn.setAttribute("aria-pressed", "true");
                }

                estado.sucio = true;
                actualizarCtxEstado(modal);
                reflejarEstadoEnVisor(modal, yaMarcado ? "" : btn.getAttribute("data-rd-estado"));
            });
        }

        if (form) {
            form.addEventListener("input", function () {
                estado.sucio = true;
                recalcTotal(modal);
            });
            form.addEventListener("change", function () {
                estado.sucio = true;
                recalcTotal(modal);
            });
            form.addEventListener("submit", function (ev) { ev.preventDefault(); });
        }

        if (guardar) guardar.addEventListener("click", function () { guardarRegistro(modal, guardar); });

        modal.addEventListener("keydown", function (ev) {
            if (ev.key === "Escape") { ev.preventDefault(); cerrarModal(false); }
        });
    }

    /* Etiqueta visible del estado: la del catálogo de la lista. */
    function etiquetaVisible(v) {
        var n = normalizarEstado(v);
        if (n === "operativo") return "Operativo";
        if (n === "standby") return "Standby";
        if (n === "down") return "Down";
        return String(v || "");
    }

    /* Refleja el estado elegido en la píldora del visor 3D. Con selección
       vacía vuelve al estado de referencia, sin inventar nada. */
    function reflejarEstadoEnVisor(modal, valor) {
        var p = $(".rd-visor-estado", modal);
        if (!p) return;
        var previo = modal.__rdEstadoPrevio || "";
        var texto = valor || previo;
        if (!texto) {
            p.className = "rd-visor-estado";
            p.innerHTML = "<i></i>Sin estado seleccionado";
            return;
        }
        p.className = "rd-visor-estado is-"
            + normalizarEstado(texto).replace(/\s+/g, "");
        p.innerHTML = "<i></i>" + escapar(etiquetaVisible(texto))
            + (valor ? " · registro del día" : " · referencia vigente");
    }

    /* Total de horas en vivo: barra segmentada + caja de total.
       El objetivo es el TURNO (12 h). Un registro legado abierto para
       corrección conserva la meta de 24 h: se detecta por `esLegado`.

       Además de los totales, actualiza el PLACEHOLDER de cada campo de horas
       con lo que falta para completar el turno: si Operación ya tiene 5, los
       otros dos invitan a «0 a 7»; si Standby suma 5 más, el último invita a
       «0 a 2». Es una ayuda visual: nunca escribe nada en el campo. */
    function recalcTotal(modal) {
        var caja = $("[data-rd-total]", modal);
        if (!caja) return;
        var meta = (modal && modal.__rdMetaHoras) || HORAS_TURNO;
        var vOp = num(($('#rd-hop', modal) || {}).value);
        var vSb = num(($('#rd-hsb', modal) || {}).value);
        var vDn = num(($('#rd-hdn', modal) || {}).value);
        var t = vOp + vSb + vDn;

        /* Placeholder dinámico: para cada campo, las horas que quedan si se
           suman SOLO las otras dos. El valor ya digitado no cuenta contra sí
           mismo, así el campo que se está editando no cambia su propio aviso
           mientras se escribe. */
        var invitar = function (nombre, otros) {
            var el = modal.querySelector('[name="' + nombre + '"]');
            if (!el || el.readOnly || el.disabled) return;
            var usado = otros.reduce(function (a, n) {
                var x = modal.querySelector('[name="' + n + '"]');
                return a + num(x ? x.value : "");
            }, 0);
            var queda = Math.round((meta - usado) * 10) / 10;
            if (queda < 0) queda = 0;
            var txt = String(queda).replace(".", ",");
            el.placeholder = queda > 0 ? "0 a " + txt : "0";
        };
        invitar("horasOperacion", ["horasStandby", "horasDown"]);
        invitar("horasStandby", ["horasOperacion", "horasDown"]);
        invitar("horasDown", ["horasOperacion", "horasStandby"]);

        var barra = $("[data-rd-total-num]", modal);
        if (barra) {
            barra.textContent = (Math.round(t * 10) / 10).toString().replace(".", ",")
                + " / " + meta + " h";
        }
        var pct = function (v) { return Math.min(100, (v / meta) * 100); };
        var bOp = $("[data-rd-bar-op]", modal);
        var bSb = $("[data-rd-bar-sb]", modal);
        var bDn = $("[data-rd-bar-dn]", modal);
        if (bOp) bOp.style.width = pct(vOp) + "%";
        if (bSb) bSb.style.width = pct(vSb) + "%";
        if (bDn) bDn.style.width = pct(vDn) + "%";

        var val = $("[data-rd-total-val]", modal);
        if (val) val.textContent = (Math.round(t * 10) / 10).toString().replace(".", ",");
        var hint = $("[data-rd-total-hint]", modal);
        caja.classList.remove("is-ok", "is-error");
        if (Math.abs(t - meta) < 0.001) {
            caja.classList.add("is-ok");
            if (hint) hint.textContent = "✓ Turno completo";
        } else if (t > meta) {
            caja.classList.add("is-error");
            if (hint) {
                hint.textContent = "Excede " + (Math.round((t - meta) * 10) / 10)
                    .toString().replace(".", ",") + " h";
            }
        } else if (hint) {
            /* Texto corto: la caja comparte fila con otros dos campos y no
               puede crecer sin empujar la rejilla. */
            hint.textContent = "Faltan " + (Math.round((meta - t) * 10) / 10)
                .toString().replace(".", ",") + " h";
        }
    }

    /* ---------- Validación ---------- */

    /* Devuelve { ok, datos, errores }. NO borra lo digitado: los errores se
       muestran junto a cada campo y el formulario queda tal cual.

       Un campo vacío y un 0 confirmado son distintos... salvo cuando la suma
       ya completó las horas del turno (12 h): en ese caso los vacíos se
       asumen como 0 y no se molesta al técnico pidiéndole ceros redundantes.
       El estado operativo NO se deduce de las horas: es una pregunta
       independiente. */
    function validar(modal) {
        var errores = {};
        var meta = (modal && modal.__rdMetaHoras) || HORAS_TURNO;
        var datos = {
            estado: "",
            turno: normalizarTurno(estado.turno),
            horasOperacion: 0, horasStandby: 0, horasDown: 0,
            codigoStandby: "", codigoDown: "", observaciones: ""
        };

        var marcado = modal.querySelector(".rd-estado-op.is-marcado");
        if (marcado) datos.estado = marcado.getAttribute("data-rd-estado") || "";
        if (!datos.estado) errores.estado = "Selecciona el estado de la bomba.";

        /* Primera pasada: leer qué escribió el técnico sin decidir todavía
           si un vacío es error. */
        var crudos = {};
        ["horasOperacion", "horasStandby", "horasDown"].forEach(function (n) {
            var el = modal.querySelector('[name="' + n + '"]');
            crudos[n] = el ? String(el.value).trim() : "";
        });

        /* Suma de lo efectivamente digitado, para saber si ya llegó a la
           meta del turno. */
        var sumaDigitada = 0;
        Object.keys(crudos).forEach(function (n) {
            if (crudos[n] === "") return;
            if (!/^\d+(?:[.,]\d+)?$/.test(crudos[n])) return;
            sumaDigitada += num(crudos[n]);
        });
        var completa = Math.abs(sumaDigitada - meta) < 0.001;

        var leerHoras = function (nombre, errKey) {
            var crudo = crudos[nombre];
            if (crudo === "") {
                if (completa) return 0;          // vacío + suma exacta => 0 asumido
                errores[errKey] = "Ingresa las horas (usa 0 si no aplica).";
                return 0;
            }
            if (!/^\d+(?:[.,]\d+)?$/.test(crudo)) {
                errores[errKey] = "Escribe un número, puede tener decimales.";
                return 0;
            }
            var v = num(crudo);
            if (v < 0) errores[errKey] = "Las horas no pueden ser negativas.";
            else if (v > meta) errores[errKey] = "No puede superar " + meta + " horas.";
            return v;
        };

        datos.horasOperacion = leerHoras("horasOperacion", "horasOperacion");
        datos.horasStandby = leerHoras("horasStandby", "horasStandby");
        datos.horasDown = leerHoras("horasDown", "horasDown");

        var total = datos.horasOperacion + datos.horasStandby + datos.horasDown;
        if (Math.abs(total - meta) > 0.001) {
            errores.total = "Las horas deben sumar " + meta + " (van "
                + (Math.round(total * 10) / 10).toString().replace(".", ",") + ").";
        }

        var selSb = modal.querySelector('[name="codigoStandby"]');
        var selDn = modal.querySelector('[name="codigoDown"]');
        datos.codigoStandby = selSb ? String(selSb.value || "").trim() : "";
        datos.codigoDown = selDn ? String(selDn.value || "").trim() : "";
        datos.observaciones = String(((modal.querySelector('[name="observaciones"]') || {}).value) || "").trim();

        if (datos.horasStandby > 0 && !datos.codigoStandby) {
            errores.codigoStandby = "Indica el motivo del standby.";
        }
        if (datos.horasDown > 0 && !datos.codigoDown) {
            errores.codigoDown = "Indica el motivo del Down.";
        }

        /* Si la categoría queda en cero el código NO se envía: evita arrastrar
           un motivo oculto de una corrección anterior. */
        if (datos.horasStandby <= 0) datos.codigoStandby = "";
        if (datos.horasDown <= 0) datos.codigoDown = "";

        return { ok: !Object.keys(errores).length, datos: datos, errores: errores, total: total };
    }

    function pintarErrores(modal, errores) {
        $$(".rd-msg-error", modal).forEach(function (s) { s.textContent = ""; });
        $$(".is-error", modal).forEach(function (s) { s.classList.remove("is-error"); });
        $$("[data-rd-estados]", modal).forEach(function (g) { g.classList.remove("is-error"); });

        Object.keys(errores).forEach(function (k) {
            var slot = modal.querySelector('[data-err="' + k + '"]');
            if (slot) slot.textContent = errores[k];
            if (k === "total") return;
            /* El estado ya no es un input con `name`: se resalta el grupo. */
            if (k === "estado") {
                var grupo = modal.querySelector("[data-rd-estados]");
                if (grupo) grupo.classList.add("is-error");
                return;
            }
            var campo = modal.querySelector('[name="' + k + '"]');
            if (campo) campo.classList.add("is-error");
        });

        if (errores.total) {
            var caja = modal.querySelector("[data-rd-total]");
            if (caja) {
                caja.classList.remove("is-ok");
                caja.classList.add("is-error");
                var hint = caja.querySelector("[data-rd-total-hint]");
                if (hint) hint.textContent = errores.total;
            }
        }
    }

    /* ---------- Guardado ---------- */

    /* Identificador de envío de esta vista. Determinista por día, tajo y
       TURNO para que dos sesiones simultáneas del mismo turno compartan
       lote, y único por corrección. NO reutiliza los lotes históricos MIG-*. */
    function idEnvio(fecha, tajo, turno) {
        var f = String(fecha || "").replace(/-/g, "");
        var t = String(tajo || "").replace(/[^A-Za-z0-9]/g, "").toUpperCase().slice(0, 8);
        var tn = normalizarTurno(turno || estado.turno);
        var sufijo = tn === "Nocturno" ? "NOCT" : (tn === "Diurno" ? "DIUR" : "");
        return PREFIJO_ENVIO + "-" + f + "-" + t + (sufijo ? "-" + sufijo : "");
    }

    /* ==========================================================================
       COLA OFFLINE Y SINCRONIZACIÓN SEGURA CON SHAREPOINT
       ==========================================================================
       El técnico en campo pierde Wi-Fi en medio de un tajo. Lo que registre
       en ese momento NO puede perderse ni marcar como «Reportada» algo que
       SharePoint no ha confirmado.

       Reglas:
       - La cola vive en localStorage bajo `rd_cola_offline_v1`, indexada por
         `tajo|fecha|bomba`. Si el técnico corrige la misma bomba sin conexión,
         se SOBRESCRIBE la misma entrada: nunca se duplica.
       - Solo se retira un ítem tras 200/201 del servidor.
       - Ante 401/403 o redirección al login, NUNCA se borra nada: se pausa la
         sincronización y se avisa.
       - Antes de subir se pide SIEMPRE un digest nuevo: los tokens caducan y
         reutilizarlos produce 403 en cadena.
       ========================================================================== */

    var CLAVE_COLA = "rd_cola_offline_v1";
    var CLAVE_CACHE_CONTEXTO = "rd_cache_contexto_v1";

    var cola = {
        items: [],          // [{ clave, tajo, fecha, bomba, estado, horas..., guardadoEn, sync }]
        sincronizando: false,
        sesionExpirada: false,
        ultimoError: ""
    };

    /* Clave de negocio única: TAJO + FECHA + TURNO + BOMBA.
       El turno forma parte de la identidad: un `Nocturno` nunca sobrescribe
       ni colisiona con el `Diurno` del mismo día, ni en SharePoint ni en la
       cola offline. Un registro legado (sin turno) usa "" y por tanto no
       colisiona con ninguna fila de turno real. */
    function claveCola(tajo, fecha, bomba, turno) {
        var tn = normalizarTurno(turno);
        return [normalizarClaveTajo(tajo), String(fecha || ""), tn, String(bomba || "")]
            .join("|");
    }

    function leerCola() {
        try {
            var bruto = window.localStorage.getItem(CLAVE_COLA);
            var arr = bruto ? JSON.parse(bruto) : [];
            if (!Array.isArray(arr)) return [];
            return arr.filter(function (it) {
                return it && it.bomba && it.tajo && it.fecha;
            });
        } catch (e) {
            // localStorage bloqueado o JSON corrupto: se arranca vacío, sin romper.
            return [];
        }
    }

    function escribirCola(items) {
        try {
            window.localStorage.setItem(CLAVE_COLA, JSON.stringify(items || []));
            return true;
        } catch (e) {
            mostrarToast("No se pudo guardar en el dispositivo (almacenamiento "
                + "lleno o bloqueado).", "error");
            return false;
        }
    }

    /* Caché ligera del contexto de trabajo: catálogo de motivos y últimos
       estados conocidos. Permite abrir formularios completos si se cae la red. */
    function guardarCacheContexto() {
        try {
            var datos = {
                guardadoEn: new Date().toISOString(),
                tajo: estado.tajo,
                fecha: estado.fecha,
                turno: estado.turno,
                tecnico: estado.tecnico || "",
                /* Identidad persistida: es lo que permite revalidar `rd_rol_v1`
                   en un arranque en frío sin red, donde `getCurrentUser()`
                   devuelve LoginName vacío porque esta vista no tiene
                   `_spPageContextInfo`. */
                loginName: estado.loginName || "",
                /* Tajos disponibles: sin esto, abrir la app en frío sin red
                   dejaría el selector vacío y no se podría elegir tajo. */
                tajos: tajosDisponibles(),
                estadosPorBomba: estado.estadosPorBomba || {},
                registros: {}
            };
            // Solo lo imprescindible: evita llenar el localStorage con detalle.
            Object.keys(estado.registros || {}).forEach(function (k) {
                var f = estado.registros[k] || {};
                datos.registros[k] = {
                    itemId: f.itemId || 0,
                    estadoActual: f.estadoActual || "",
                    fecha: f.fecha || "",
                    turno: f.turno || "",
                    idEnvio: f.idEnvio || "",
                    cedula: f.cedula || "",
                    tajo: f.tajo || "",
                    horasOperacion: f.horasOperacion,
                    horasStandby: f.horasStandby,
                    horasDown: f.horasDown,
                    codigoStandby: f.codigoStandby || "",
                    codigoDown: f.codigoDown || "",
                    observaciones: f.observaciones || ""
                };
            });
            window.localStorage.setItem(CLAVE_CACHE_CONTEXTO, JSON.stringify(datos));
            return true;
        } catch (e) { return false; /* sin caché la vista sigue funcionando */ }
    }

    function leerCacheContexto() {
        try {
            var bruto = window.localStorage.getItem(CLAVE_CACHE_CONTEXTO);
            return bruto ? JSON.parse(bruto) : null;
        } catch (e) { return null; }
    }

    /* ¿Esta bomba está en la cola para el tajo, fecha y TURNO activos? */
    function estaEnCola(codigo) {
        var k = claveCola(estado.tajo, estado.fecha, codigo, estado.turno);
        return (cola.items || []).some(function (it) { return it.clave === k; });
    }

    function itemEnCola(codigo) {
        var k = claveCola(estado.tajo, estado.fecha, codigo, estado.turno);
        for (var i = 0; i < cola.items.length; i++) {
            if (cola.items[i].clave === k) return cola.items[i];
        }
        return null;
    }

    /* Encola (o reemplaza) un registro y repinta. No toca SharePoint. */
    function encolarRegistro(codigo, datos, bomba) {
        /* El permiso se valida AQUÍ también, no solo en la interfaz: la cola
           es el último punto antes de que un dato quede en el dispositivo, y
           un perfil degradado (o con el tajo fuera de su alcance) no debe
           poder escribir ni siquiera localmente. */
        if (!puedeEscribirAhora()) {
            console.warn("[Registro diario] Encolado rechazado: el perfil no tiene "
                + "permiso de escritura (" + (permisos.detalle || permisos.motivo) + ").");
            mostrarToast("Tu perfil es de solo lectura: no se guardó el registro.", "aviso");
            return null;
        }
        var clave = claveCola(estado.tajo, estado.fecha, codigo, estado.turno);
        var previo = null;
        cola.items.forEach(function (it) { if (it.clave === clave) previo = it; });

        var item = {
            clave: clave,
            tajo: estado.tajo,
            tajoLista: tajoParaLista(estado.tajo),
            fecha: estado.fecha,
            turno: normalizarTurno(estado.turno),
            bomba: String(codigo),
            estado: datos.estado,
            horasOperacion: datos.horasOperacion,
            horasStandby: datos.horasStandby,
            horasDown: datos.horasDown,
            codigoStandby: datos.codigoStandby || "",
            codigoDown: datos.codigoDown || "",
            observaciones: datos.observaciones || "",
            tecnico: estado.tecnico || "",
            // Se conserva la hora del primer encolado: es cuando el técnico
            // realmente capturó el dato, no cuando se sincronizó.
            guardadoEn: (previo && previo.guardadoEn) || new Date().toISOString(),
            actualizadoEn: new Date().toISOString(),
            sync: "esperando",
            error: ""
        };

        var lista = cola.items.filter(function (it) { return it.clave !== clave; });
        lista.push(item);
        cola.items = lista;
        escribirCola(cola.items);
        pintarCola();

        // `estado.registros` NO se toca: sigue vacío para que la tarjeta
        // muestre "En cola" y no "Reportada".
        aplicarEstadoEnModelo(codigo, datos.estado);
        pintarDiagrama();
        return item;
    }

    function quitarDeCola(clave) {
        cola.items = cola.items.filter(function (it) { return it.clave !== clave; });
        escribirCola(cola.items);
        pintarCola();
    }

    /* ---------- Interfaz de la cola ---------- */

    function pintarCola() {
        var n = cola.items.length;
        var badge = $("[data-rd-cola-badge]");
        var punto = $("#rd-menu-punto");
        var btnSync = $("[data-rd-sincronizar]");
        var lista = $("[data-rd-cola-lista]");
        var nota = $("[data-rd-cola-nota]");

        if (badge) {
            badge.textContent = String(n);
            badge.classList.toggle("is-pendiente", n > 0);
        }
        if (punto) punto.hidden = n === 0;

        /* Mientras hay un envío en vuelo se bloquea el pull-to-refresh nativo
           (`overscroll-behavior-y: contain`). Si el gesto recargara la página
           a media subida, se perdería el hilo del envío y la tarjeta no
           alcanzaría a repintarse. Fuera de ese momento el gesto nativo queda
           intacto, como hasta ahora. */
        try {
            if (document.body) {
                document.body.classList.toggle("is-sincronizando", !!cola.sincronizando);
            }
        } catch (e) { /* no crítico */ }

        if (btnSync) {
            btnSync.disabled = !n || !navigator.onLine || cola.sincronizando;
            var txt = btnSync.querySelector("span");
            if (txt) {
                txt.textContent = cola.sincronizando
                    ? "Sincronizando…"
                    : "Sincronizar ahora";
            }
        }

        if (nota) {
            if (cola.sesionExpirada) {
                nota.textContent = "Sesión de SharePoint expirada. Recarga o inicia "
                    + "sesión para enviar los " + n + " registros en cola.";
                nota.classList.add("is-alerta");
            } else if (n === 0) {
                nota.textContent = "No hay envíos en cola. Todo está sincronizado con SharePoint.";
                nota.classList.remove("is-alerta");
            } else {
                nota.textContent = n + (n === 1 ? " registro" : " registros")
                    + " guardado" + (n === 1 ? "" : "s")
                    + " en el dispositivo. Se enviarán solos al recuperar Wi-Fi.";
                nota.classList.remove("is-alerta");
            }
        }

        if (!lista) return;

        /* Los eventos de estado viven en su propia cola (`rd_cola_estados_v1`)
           porque su llave no es tajo|fecha|turno|bomba. Se muestran en este
           mismo panel con la etiqueta «Estado» para que el técnico vea todo
           lo pendiente en un solo lugar. */
        var estados = leerColaEstados();
        var htmlEstados = estados.map(function (it) {
            return '<div class="rd-cola-item is-estado">'
                + '<div class="rd-cola-item-top">'
                + '<span class="rd-cola-bomba">' + escapar(it.bomba) + "</span>"
                + '<span class="rd-cola-estado-op">' + escapar(etiquetaEstado(it.estado))
                + "</span></div>"
                + '<div class="rd-cola-meta">' + escapar(nombreTajo(it.tajo))
                + " · <b>Estado</b> · " + escapar(horaLocal(it.guardadoEn)) + "</div>"
                + '<div class="rd-cola-pie">'
                + '<span class="rd-cola-sync">Esperando Wi-Fi</span>'
                + '<button type="button" class="rd-cola-descartar" '
                + 'data-rd-descartar-estado="' + escapar(it.clave) + '">Descartar</button>'
                + "</div></div>";
        }).join("");

        if (!n && !estados.length) {
            lista.innerHTML = '<div class="rd-cola-vacia">No hay envíos en cola. '
                + "Todo está sincronizado con SharePoint</div>";
            return;
        }
        if (!n) {
            lista.innerHTML = htmlEstados;
            return;
        }

        /* Orden: cuarentena primero (requiere decisión humana), luego lo que
           falló, lo pendiente y por último lo que ya se está enviando. */
        var orden = { cuarentena: 0, error: 1, esperando: 2, enviando: 3 };
        var items = cola.items.slice().sort(function (a, b) {
            var d = (orden[a.sync] == null ? 2 : orden[a.sync])
                - (orden[b.sync] == null ? 2 : orden[b.sync]);
            if (d !== 0) return d;
            return String(a.guardadoEn).localeCompare(String(b.guardadoEn));
        });

        lista.innerHTML = items.map(function (it) {
            var esCuarentena = it.sync === "cuarentena";
            var clase = esCuarentena ? " is-cuarentena"
                : it.sync === "error" ? " is-error"
                    : (it.sync === "enviando" ? " is-enviando" : "");
            var etiquetaSync = esCuarentena ? "En cuarentena"
                : it.sync === "error" ? "Error / Sesión requerida"
                    : (it.sync === "enviando" ? "Enviando…" : "Esperando Wi-Fi");
            var hora = horaLocal(it.guardadoEn);
            return '<div class="rd-cola-item' + clase + '">'
                + '<div class="rd-cola-item-top">'
                + '<span class="rd-cola-bomba">' + escapar(it.bomba) + "</span>"
                + '<span class="rd-cola-estado-op">' + escapar(etiquetaEstado(it.estado))
                + "</span></div>"
                + '<div class="rd-cola-meta">' + escapar(nombreTajo(it.tajo)) + " · "
                + escapar(fechaLarga(it.fecha))
                + (normalizarTurno(it.turno)
                    ? " · <b>" + escapar(normalizarTurno(it.turno)) + "</b>"
                    : " · Día completo")
                + "</div>"
                + '<div class="rd-cola-horas">Op <b>' + num(it.horasOperacion)
                + "</b> · Stby <b>" + num(it.horasStandby)
                + "</b> · Down <b>" + num(it.horasDown) + "</b> h</div>"
                + '<div class="rd-cola-pie">'
                + '<span class="rd-cola-sync">' + escapar(etiquetaSync) + "</span>"
                + '<span class="rd-cola-meta">' + escapar(hora) + "</span>"
                + (esCuarentena || it.sync === "error"
                    ? '<button type="button" class="rd-cola-reintentar" data-rd-reintentar="'
                        + escapar(it.clave) + '">Reintentar</button>'
                    : "")
                + '<button type="button" class="rd-cola-descartar" data-rd-descartar="'
                + escapar(it.clave) + '">' + (esCuarentena ? "Descartar" : "Descartar")
                + "</button>"
                + "</div>"
                + (it.error ? '<div class="rd-cola-meta">' + escapar(it.error) + "</div>" : "")
                + (esCuarentena
                    ? '<div class="rd-cola-meta">'
                        + escapar(it.motivoCuarentena === "conflicto"
                            ? "Ya existe un registro en SharePoint y tu rol no permite editarlo. "
                            : "En cuarentena: tus permisos actuales no permiten enviarlo. ")
                        + "Se conserva tu trabajo; puedes reintentar o descartarlo tú mismo.</div>"
                    : "")
                + "</div>";
        }).join("") + htmlEstados;
    }

    function horaLocal(iso) {
        if (!iso) return "";
        try {
            var d = new Date(iso);
            if (isNaN(d.getTime())) return "";
            var hh = ("0" + d.getHours()).slice(-2);
            var mm = ("0" + d.getMinutes()).slice(-2);
            return hh + ":" + mm;
        } catch (e) { return ""; }
    }

    /* ---------- Indicador de conexión ---------- */

    function pintarConexion() {
        var enLinea = navigator.onLine !== false;
        var pill = $("#rd-conexion");
        var txt = $("[data-rd-conexion-txt]");
        var detalle = $("[data-rd-conexion-detalle]");
        var aviso = $("#rd-offline-aviso");

        if (txt) txt.textContent = enLinea ? "En línea" : "Sin conexión";
        if (pill) {
            pill.classList.toggle("is-offline", !enLinea);
            pill.setAttribute("title", enLinea
                ? "Conectado a la red corporativa"
                : "Sin red: los registros se guardan en cola");
        }
        if (detalle) {
            detalle.textContent = enLinea ? "En línea" : "Sin conexión";
            detalle.classList.toggle("is-offline", !enLinea);
        }
        /* El banner amarillo de «sin conexión» SOLO depende de la red. Antes
           se quedaba pegado al reconectar porque nadie volvía a llamar a esta
           función: `online` sí lo hacía, pero `revalidarTrasReconectar()` no
           cuando la revalidación fallaba. Ahora se pinta desde todos los
           caminos (online, offline, sesión, tick de la compuerta). */
        if (aviso) aviso.hidden = enLinea;

        pintarCola();
    }

    function pintarSesion() {
        var aviso = $("#rd-sesion-aviso");
        var txt = $("[data-rd-sesion-txt]");
        if (!aviso) return;
        if (!cola.sesionExpirada) { aviso.hidden = true; return; }
        aviso.hidden = false;
        if (txt) {
            txt.textContent = "Sesión expirada: recarga o inicia sesión para enviar "
                + cola.items.length + " registro"
                + (cola.items.length === 1 ? "" : "s") + " en cola.";
        }
    }

    /* ---------- Sincronización ---------- */

    /* Un 401/403 no es un fallo del registro: es una sesión caducada. Se
       distingue del error de red para no borrar nunca datos del técnico. */
    function esErrorDeSesion(error) {
        var m = String((error && error.message) || error);
        return m.indexOf("401") !== -1 || m.indexOf("403") !== -1
            || m.indexOf("login") !== -1 || m.indexOf("signin") !== -1;
    }

    /* Marca un ítem en cuarentena. NO se borra jamás: el trabajo del técnico
       se conserva y solo él puede descartarlo con el botón manual. */
    /* Cuarentena: el ítem se CONSERVA en `localStorage` con el motivo exacto.
       `tipo` distingue «conflicto» (ya existe en SharePoint y el rol no puede
       editarlo) de una revocación de permisos. Nunca se borra solo. */
    function ponerEnCuarentena(item, motivo, tipo) {
        if (!item) return;
        item.sync = "cuarentena";
        item.error = motivo || "Permiso revocado o insuficiente para enviar";
        item.motivoCuarentena = String(tipo || "permiso");
        item.cuarentenaEn = new Date().toISOString();
        escribirCola(cola.items);
        pintarCola();
        mostrarToast("1 registro en cuarentena: " + item.error, "aviso");
    }

    function sincronizarCola() {
        if (cola.sincronizando) return Promise.resolve();
        if (!navigator.onLine) return Promise.resolve();
        if (!cola.items.length) return Promise.resolve();

        var api = window.SPApi;
        if (!api || !api.puedeConsultar || !api.puedeConsultar()) return Promise.resolve();

        cola.sincronizando = true;
        cola.sesionExpirada = false;
        pintarCola();
        pintarSesion();

        /* Digest FRESCO antes de procesar la cola. Reutilizar el cacheado
           puede dar 403 si la pestaña lleva horas abierta en campo. */
        digestCache = { valor: "", expira: 0 };

        var pendientes = cola.items.slice();

        /* Permiso revocado ANTES de intentar subir: si el perfil ya no puede
           escribir (o este tajo quedó fuera), los ítems pasan a cuarentena
           sin intentar el envío y SIN borrarse. Nunca se destruye trabajo. */
        var motivoRevocacion = "";
        if (!puedeEscribirAhora()) {
            motivoRevocacion = permisos.detalle
                || "Permiso revocado o insuficiente para enviar";
        }

        var cadena = Promise.resolve();
        pendientes.forEach(function (item) {
            cadena = cadena.then(function () {
                if (cola.sesionExpirada) return null;
                var actual = null;
                cola.items.forEach(function (x) { if (x.clave === item.clave) actual = x; });
                if (!actual) return null;   // el técnico lo descartó mientras esperaba

                if (motivoRevocacion) {
                    ponerEnCuarentena(actual, motivoRevocacion);
                    return null;
                }

                /* El tajo de ESTE ítem pudo quedar fuera del alcance aunque el
                   tajo activo no: se comprueba también. */
                if (!tajoPermitido(actual.tajo)) {
                    ponerEnCuarentena(actual,
                        "Tu perfil no incluye el tajo " + nombreTajo(actual.tajo));
                    return null;
                }

                actual.sync = "enviando";
                actual.error = "";
                pintarCola();

                return sincronizarItem(actual).then(function (itemId) {
                    /* Éxito confirmado (200/201/204): recién ahora se retira
                       de la cola. Nunca antes. */
                    quitarDeCola(actual.clave);

                    /* REFRESCO ATÓMICO (v14.69)
                       Se actualiza la memoria con el dato recién confirmado
                       ANTES de consultar SharePoint. Así la tarjeta cambia de
                       color y pasa a «✓ Reportada» en el mismo instante, sin
                       depender de que el índice de lectura del servidor ya
                       refleje la escritura (que tarda milisegundos). Antes se
                       pintaba con la lectura y por eso hacía falta un segundo
                       refresco manual.

                       Solo se refleja si el ítem pertenece al contexto que se
                       está viendo: `reflejarRegistroGuardado` escribe en
                       `estado.registros` usando `estado.tajo`/`estado.fecha`,
                       y aplicarlo con otro tajo/día/turno contaminaría la
                       vista activa. */
                    var coincide = normalizarClaveTajo(actual.tajo) === normalizarClaveTajo(estado.tajo)
                        && actual.fecha === estado.fecha
                        && normalizarTurno(actual.turno) === normalizarTurno(estado.turno);

                    if (coincide) {
                        reflejarRegistroGuardado(actual.bomba, {
                            estado: actual.estado,
                            turno: actual.turno,
                            horasOperacion: actual.horasOperacion,
                            horasStandby: actual.horasStandby,
                            horasDown: actual.horasDown,
                            codigoStandby: actual.codigoStandby,
                            codigoDown: actual.codigoDown,
                            observaciones: actual.observaciones
                        }, { itemId: itemId });
                        pintarDiagrama();
                        pintarAvance();
                    } else {
                        /* Otro contexto: basta con invalidar la capa REST para
                           que el próximo repintado lea el dato nuevo. */
                        try {
                            if (api && typeof api.invalidarEstados === "function") {
                                api.invalidarEstados();
                            }
                        } catch (e) { /* no crítico */ }
                    }
                    return itemId;
                }).catch(function (error) {
                    /* Conflicto de rol: el ítem ya se descartó de la cola y se
                       avisó al usuario. No es un fallo de envío que deba
                       reintentarse: se ignora y se sigue con el resto. */
                    if (error && error.conflicto) return null;
                    var msg = String((error && error.message) || error);
                    /* 403: el permiso cambió en el servidor mientras la cola
                       estaba pendiente. A cuarentena, no a la basura. */
                    if (msg.indexOf("403") !== -1) {
                        ponerEnCuarentena(actual,
                            "Permiso revocado o insuficiente para enviar (403)");
                        return null;
                    }
                    actual.sync = "error";
                    actual.error = msg;
                    if (esErrorDeSesion(error)) {
                        cola.sesionExpirada = true;
                        actual.error = "Sesión de SharePoint expirada (401/403)";
                        pintarCola();
                        pintarSesion();
                        // Se detiene la cadena: no tiene sentido intentar el resto.
                        throw new Error("SESION");
                    }
                    pintarCola();
                });
            });
        });

        return cadena.catch(function () {
            /* La sesión caducó o se cortó la red: la cola queda intacta. */
        }).then(function () {
            cola.sincronizando = false;
            escribirCola(cola.items);
            pintarCola();
            pintarSesion();

            /* PASO FINAL DEL REFRESCO ATÓMICO
               Con todo lo confirmado ya en memoria, se repinta el diagrama y
               el avance. El toast de «Sincronizado» se emite DESPUÉS de este
               repintado, así que la tarjeta ya muestra el estado nuevo cuando
               el mensaje aparece: no hace falta un segundo refresco. */
            var confirmados = pendientes.length - cola.items.length;
            if (confirmados > 0) {
                pintarDiagrama();
                pintarAvance();
            }
            sincronizarSello();

            if (!cola.sesionExpirada && !cola.items.length) {
                mostrarToast(confirmados > 0
                    ? "Sincronizado: " + confirmados
                        + (confirmados === 1 ? " registro subido" : " registros subidos")
                        + " y vista actualizada."
                    : "Todos los registros en cola se sincronizaron con SharePoint.",
                    "ok");
            }
            return confirmados;
        });
    }

    /* Sube UN ítem. Verifica existencia para no duplicar:
       - Si ya hay fila para tajo+fecha+bomba → MERGE sobre su ID.
       - Si no → POST.
       Devuelve el itemId confirmado por el servidor. */
    function sincronizarItem(item) {
        var datos = {
            estado: item.estado,
            horasOperacion: item.horasOperacion,
            horasStandby: item.horasStandby,
            horasDown: item.horasDown,
            codigoStandby: item.codigoStandby,
            codigoDown: item.codigoDown,
            observaciones: item.observaciones
        };
        var bomba = { codigo: item.bomba };

        /* `construirCuerpo` lee el contexto global. Se cambia temporalmente
           para que un ítem de otro tajo/fecha/turno se construya con SUS
           datos y no con los de la pantalla actual. */
        var tajoPrev = estado.tajo;
        var fechaPrev = estado.fecha;
        var turnoPrev = estado.turno;
        estado.tajo = item.tajo;
        estado.fecha = item.fecha;
        estado.turno = normalizarTurno(item.turno) || turnoPrev;
        if (!estado.tecnico && item.tecnico) estado.tecnico = item.tecnico;

        var cuerpo;
        try {
            cuerpo = construirCuerpo(bomba, datos);
        } finally {
            estado.tajo = tajoPrev;
            estado.fecha = fechaPrev;
            estado.turno = turnoPrev;
        }

        /* ---------------- CONFLICTO AL RECONECTAR (v14.67) ----------------
           Antes de escribir se comprueba con un GET fresco si SharePoint ya
           tiene un registro para esa bomba/día/turno. El caso importa:

             · No existe  → POST normal.
             · Existe + el rol puede editar existentes → MERGE (el técnico o
               supervisor venía corrigiendo sin red y su ajuste es el bueno).
             · Existe + el rol NO puede editar existentes → NO se sobrescribe
               SharePoint. El ítem se DESCARTA de la cola y se avisa con el
               código de bomba afectado. Sin esta guarda, apagar el Wi-Fi era
               una forma de saltarse la restricción del rol `Tecnico`.
           ------------------------------------------------------------------ */
        return existeFila(item.bomba, item.tajo, item.fecha, item.turno).then(function (idExistente) {
            if (!idExistente) {
                return insertarFila(cuerpo).then(function (res) {
                    return (res && res.ID) || 0;
                });
            }
            if (permisos.editarExistentes) {
                return actualizarFila(idExistente, cuerpo).then(function () {
                    return Number(idExistente);
                });
            }
            /* CONFLICTO: existe en el servidor y el rol no puede editar.
               CERO PÉRDIDA DE DATOS (v14.69): el ítem NO se borra. Se marca
               en cuarentena en `localStorage`, con el motivo exacto, y queda
               visible en «Envíos en cola» hasta que la persona pulse
               «Descartar». Antes se eliminaba automáticamente y el técnico
               perdía su trabajo sin poder recuperarlo. */
            var motivo = "Envío descartado para bomba " + item.bomba
                + ": ya existe un registro previo en SharePoint y tu rol no "
                + "permite editar reportes existentes.";
            ponerEnCuarentena(item, motivo, "conflicto");
            mostrarToast("Bomba " + item.bomba
                + ": ya existe un registro en SharePoint y tu rol no permite "
                + "editarlo. Se guardó en cuarentena; revísalo en «Envíos en cola».",
                "error");
            try { console.warn("[Registro diario] " + motivo); } catch (e) { }
            /* La vista se refresca con el dato OFICIAL de SharePoint. */
            setTimeout(function () { cargarContexto(true).catch(function () { }); }, 300);
            var conflicto = new Error("CONFLICTO:" + item.bomba);
            conflicto.conflicto = true;
            throw conflicto;
        });
    }

    /* Chequeo al abrir y al recuperar la conexión. La bandera
       `cola.sincronizando` evita envíos simultáneos duplicados. */
    function intentarSincronizacion() {
        if (!cola.items.length) return;
        if (!navigator.onLine) return;
        sincronizarCola();
    }

    /* ---------- Drawer ---------- */

    function abrirDrawer() {
        var d = $("#rd-drawer");
        var v = $("#rd-drawer-velo");
        var b = $("#rd-btn-menu");
        if (!d) return;
        pintarCola();
        d.classList.add("is-abierto");
        d.setAttribute("aria-hidden", "false");
        if (v) { v.hidden = false; requestAnimationFrame(function () { v.classList.add("is-visible"); }); }
        if (b) b.setAttribute("aria-expanded", "true");
        var cerrar = $("#rd-drawer-cerrar");
        if (cerrar) cerrar.focus();
    }

    function cerrarDrawer() {
        var d = $("#rd-drawer");
        var v = $("#rd-drawer-velo");
        var b = $("#rd-btn-menu");
        if (!d) return;
        d.classList.remove("is-abierto");
        d.setAttribute("aria-hidden", "true");
        if (v) {
            v.classList.remove("is-visible");
            setTimeout(function () { v.hidden = true; }, 200);
        }
        if (b) { b.setAttribute("aria-expanded", "false"); b.focus(); }
    }

    function enlazarDrawer() {
        var btn = $("#rd-btn-menu");
        var cerrar = $("#rd-drawer-cerrar");
        var velo = $("#rd-drawer-velo");
        if (btn) btn.addEventListener("click", abrirDrawer);
        if (cerrar) cerrar.addEventListener("click", cerrarDrawer);
        if (velo) velo.addEventListener("click", cerrarDrawer);
        document.addEventListener("keydown", function (ev) {
            if (ev.key === "Escape") cerrarDrawer();
        });

        var sync = $("[data-rd-sincronizar]");
        if (sync) {
            sync.addEventListener("click", function () {
                if (!navigator.onLine) {
                    mostrarToast("Sin conexión: los registros se enviarán al "
                        + "recuperar Wi-Fi.", "aviso");
                    return;
                }
                sincronizarCola();
            });
        }

        var lista = $("[data-rd-cola-lista]");
        if (lista) {
            lista.addEventListener("click", function (ev) {
                var de = ev.target.closest("[data-rd-descartar-estado]");
                if (de) {
                    var claveE = de.getAttribute("data-rd-descartar-estado");
                    escribirColaEstados(leerColaEstados().filter(function (x) {
                        return x.clave !== claveE;
                    }));
                    mostrarToast("Reporte de estado descartado.", "aviso");
                    return;
                }
                var re = ev.target.closest("[data-rd-reintentar]");
                if (re) {
                    reintentarDeCola(re.getAttribute("data-rd-reintentar"));
                    return;
                }
                var b = ev.target.closest("[data-rd-descartar]");
                if (!b) return;
                descartarDeCola(b.getAttribute("data-rd-descartar"));
            });
        }
    }

    /* Reintento manual de un ítem en cuarentena o con error. Solo limpia el
       estado de cuarentena y devuelve el ítem a la cola; el envío real lo
       decide `sincronizarItem` (que vuelve a verificar permisos y conflicto).
       Nunca se pierde ni se modifica el registro guardado. */
    function reintentarDeCola(clave) {
        var item = null;
        cola.items.forEach(function (it) { if (it.clave === clave) item = it; });
        if (!item) return;

        if (!navigator.onLine) {
            mostrarToast("Sin conexión: el envío se reintentará al recuperar Wi-Fi.",
                "aviso");
            return;
        }

        item.sync = "esperando";
        item.error = "";
        item.motivoCuarentena = "";
        escribirCola(cola.items);
        pintarCola();
        mostrarToast("Reintentando el envío de la bomba " + item.bomba + "…", "aviso");
        sincronizarCola();
    }

    function descartarDeCola(clave) {
        var item = null;
        cola.items.forEach(function (it) { if (it.clave === clave) item = it; });
        if (!item) return;
        var msg = "¿Descartar el registro de la bomba " + item.bomba + " del "
            + fechaLarga(item.fecha) + "? Se perderá y no se enviará a SharePoint.";
        var confirmado = false;
        if (window.Swal) {
            window.Swal.fire({
                title: "Descartar registro en cola",
                text: msg,
                icon: "warning",
                showCancelButton: true,
                confirmButtonText: "Descartar",
                cancelButtonText: "Conservar",
                confirmButtonColor: "#BC3D17"
            }).then(function (r) { if (r && r.isConfirmed) hacerDescarte(); });
            return;
        }
        confirmado = window.confirm(msg);
        if (confirmado) hacerDescarte();

        function hacerDescarte() {
            quitarDeCola(clave);
            /* La tarjeta vuelve a "Pendiente" si era de la vista activa. */
            if (normalizarClaveTajo(item.tajo) === normalizarClaveTajo(estado.tajo)
                && item.fecha === estado.fecha
                && normalizarTurno(item.turno) === normalizarTurno(estado.turno)) {
                pintarDiagrama();
            }
            mostrarToast("Registro descartado de la cola.", "ok");
        }
    }

    /* ==========================================================================
       GUARDAR REGISTRO
       ==========================================================================
       Orden estricto:
       1. Validación LOCAL (24 h, estado, motivos condicionales). Siempre.
       2. Si no hay red, o el fetch falla por red/timeout (no por validación),
          se ENCOLA localmente, se repinta el diagrama como «En cola» y se
          avisa con un toast. Nunca se marca «Reportada» sin confirmación.
       3. Si hay red, se intenta SharePoint directo como siempre.
       ========================================================================== */

    function guardarRegistro(modal, boton) {
        var v = validar(modal);
        pintarErrores(modal, v.errores);
        if (!v.ok) {
            var primer = modal.querySelector(".is-error");
            if (primer) primer.focus();
            return;
        }

        var b = estado.bombaAbierta;
        if (!b) return;

        /* CONFIRMACIÓN PREVIA (v14.71). Se pregunta SIEMPRE —con red y sin
           ella— antes de escribir o encolar, usando `confirmar.js`. Si la
           persona cancela, el modal queda abierto con todo lo digitado
           intacto: no se pierde nada. */
        pedirConfirmacionHoras(b, v.datos).then(function (ok) {
            if (!ok) return null;
            /* Se pasa el objeto COMPLETO `v`: `ejecutarGuardadoHoras` lee
               `v.datos`. Pasar `v.datos` dejaba `d` como undefined y
               `construirCuerpo` reventaba al leer `d.turno`. */
            return ejecutarGuardadoHoras(modal, boton, b, v);
        });
    }

    /* Resumen compacto para el diálogo: bomba, fecha, desglose y estado. */
    function pedirConfirmacionHoras(b, datos) {
        var detalle = "Bomba " + b.codigo + " · " + nombreTajo(estado.tajo)
            + "\n" + fechaLarga(estado.fecha)
            + (normalizarTurno(estado.turno) ? " · " + normalizarTurno(estado.turno) : "")
            + "\nHoras: Op " + num(datos.horasOperacion)
            + " · Standby " + num(datos.horasStandby)
            + " · Down " + num(datos.horasDown)
            + "\nEstado final: " + etiquetaEstado(datos.estado);

        var previo = estado.registros[b.codigo] || null;
        var titulo = previo && previo.itemId
            ? "¿Confirmas corregir este reporte?"
            : "¿Confirmas enviar este reporte de horas?";

        if (window.Confirmar && typeof window.Confirmar.pedir === "function") {
            return Promise.resolve(window.Confirmar.pedir({
                titulo: titulo,
                texto: detalle.replace(/\n/g, "<br>"),
                aceptar: "Sí, guardar",
                cancelar: "Cancelar"
            })).then(function (r) { return !!r; });
        }
        if (window.Swal) {
            return window.Swal.fire({
                title: titulo,
                text: detalle,
                icon: "question",
                showCancelButton: true,
                confirmButtonText: "Sí, guardar",
                cancelButtonText: "Cancelar",
                confirmButtonColor: "#00AFAA"
            }).then(function (r) { return !!(r && r.isConfirmed); });
        }
        return Promise.resolve(window.confirm(titulo + "\n\n" + detalle));
    }

    function ejecutarGuardadoHoras(modal, boton, b, v) {
        /* Sin conexión: no se intenta red. Se encola directamente.
           ARRANQUE EN FRÍO OFFLINE (v14.68): esta rama es la que debe
           alcanzarse tras cerrar y reabrir la app sin Wi-Fi. Antes no se
           llegaba aquí porque `permisos.soloVista` quedaba en true al
           descartarse `rd_rol_v1`; con la hidratación corregida el flujo
           llega a `encolarRegistro()` sin ninguna guarda de red pendiente. */
        if (navigator.onLine === false) {
            cerrarTrasEncolar(modal, b, v.datos);
            return;
        }

        var api = window.SPApi;
        if (!api || !api.puedeConsultar()) {
            /* Sin capa de SharePoint disponible también se encola: el trabajo
               del técnico no se pierde por un fallo de contexto. */
            cerrarTrasEncolar(modal, b, v.datos);
            return;
        }

        /* Si la sesión está caída (401 / HTML de login) o la última lectura
           falló por red, NO se intenta escribir: se encola. Así el técnico no
           pierde el registro ni ve un error técnico en medio de la captura. */
        if (permisos.sinRed || cola.sesionExpirada) {
            cerrarTrasEncolar(modal, b, v.datos);
            return;
        }

        /* Anti doble clic / reintento: el botón se deshabilita mientras
           hay una escritura en curso. */
        if (boton) { boton.disabled = true; boton.dataset.original = boton.innerHTML; boton.innerHTML = "Guardando…"; }

        var previo = estado.registros[b.codigo] || null;
        var cuerpo = construirCuerpo(b, v.datos);

        /* Velo de progreso mientras SharePoint confirma: bloquea el doble
           toque y deja claro que el envío está en curso. Se retira SIEMPRE al
           final de la cadena, también en el error. */
        mostrarGuardando("Guardando horas · bomba " + b.codigo + "…");

        var operacion;
        if (previo && previo.itemId) {
            /* CORRECCIÓN: se actualiza la fila existente. Se conserva su
               ID_ENVIO e ID_REGISTRO para no romper la trazabilidad del lote
               al que pertenece. */
            operacion = actualizarFila(previo.itemId, cuerpo).then(function () {
                return { ID: previo.itemId };
            });
        } else {
            /* ALTA: se comprueba una vez más que no exista (otra pestaña pudo
               crearla) antes de insertar. La comprobación es por TURNO: un
               Diurno confirmado no impide crear el Nocturno. */
            operacion = existeFila(b.codigo, estado.tajo, estado.fecha, estado.turno).then(function (existe) {
                if (existe) {
                    throw new Error("DUPLICADO:" + existe);
                }
                return insertarFila(cuerpo);
            });
        }

        operacion.then(function (res) {
            /* Éxito SOLO tras la respuesta del servidor. Se actualiza la memoria
               y se redibuja sin recargar la lista ni la página, conservando el
               zoom y el pan actuales. */
            reflejarRegistroGuardado(b.codigo, v.datos, { itemId: res && res.ID });

            /* Ya se guardó: se cierra sin preguntar nada. */
            destruir3D();
            if (modal) {
                modal.hidden = true;
                modal.innerHTML = "";
                modal.__rdInstantanea = null;
                document.body.style.overflow = "";
            }
            estado.bombaAbierta = null;
            estado.sucio = false;

            /* `pintarDiagrama` no toca `vista.zoom` ni `vista.x/y`: el encuadre
               elegido por el usuario se mantiene. */
            pintarDiagrama();
            pintarAvance();
            sincronizarSello();

            /* El velo se retira ANTES del toast: así la confirmación aparece
               cuando la pantalla ya está limpia y el color de la bomba ya
               cambió. Un solo paso, sin segundo refresco. */
            ocultarGuardando();
            mostrarToast("Registro guardado · bomba " + b.codigo
                + " · " + etiquetaEstado(v.datos.estado), "ok");

            /* Y en segundo plano se trae cualquier cambio reciente de OTRAS
               tablets en el mismo tajo. Sin bloquear: si tarda o falla, el
               registro ya está guardado y el modal ya se cerró. */
            window.setTimeout(function () {
                cargarContexto(true).catch(function () { });
            }, 600);
            return res;
        }).catch(function (error) {
            ocultarGuardando();
            var msg = String((error && error.message) || error);
            /* Se conserva TODO lo digitado: no se cierra el modal. */
            if (boton) { boton.disabled = false; boton.innerHTML = boton.dataset.original || "Guardar registro"; }
            if (msg.indexOf("DUPLICADO:") === 0) {
                var id = msg.split(":")[1];
                mostrarToast("Ya existe un registro para esta bomba y fecha (ID " + id
                    + "). Se recargó para que lo corrijas.", "error");
                recargarRegistros().then(function () {
                    if (estado.bombaAbierta) abrirModal(estado.bombaAbierta.codigo);
                });
                return;
            }
            if (msg.indexOf("403") !== -1) {
                mostrarToast("No tienes permiso para guardar en esta lista (403).", "error");
            } else if (msg.indexOf("401") !== -1) {
                mostrarToast("La sesión de SharePoint expiró (401). Vuelve a iniciar sesión.", "error");
            } else if (msg.indexOf("409") !== -1 || msg.indexOf("412") !== -1) {
                mostrarToast("El registro fue modificado por otra persona. Recarga y vuelve a intentar.", "error");
            } else if (esFalloDeRed(error, msg)) {
                /* Fallo de RED, no de validación ni de negocio: el trabajo del
                   técnico se conserva en la cola local. */
                if (boton) { boton.disabled = false; boton.innerHTML = boton.dataset.original || "Guardar registro"; }
                cerrarTrasEncolar(modal, b, v.datos);
            } else {
                mostrarToast("No se pudo guardar: " + msg, "error");
            }
        });
    }

    /* Distingue un problema de red de un error del servidor. Solo los fallos
       de red deben terminar en la cola local: un 400/409 es un problema de
       datos que el técnico debe corregir. */
    function esFalloDeRed(error, msg) {
        if (navigator.onLine === false) return true;
        var m = String(msg || "");
        if (/^(401|403|409|412|400|500)\b/.test(m)) return false;
        if (m.indexOf("HTTP 4") !== -1 || m.indexOf("HTTP 5") !== -1) return false;
        return /Failed to fetch|NetworkError|network|timeout|TIMEOUT|ERR_INTERNET|ERR_NETWORK|no se pudo completar|Load failed|aborted/i.test(m)
            || (error && error.name === "TypeError");
    }

    /* Cierra el modal del registro y lo deja EN COLA, con el diagrama
       actualizado a «⏳ En cola». Se reutiliza en el arranque offline y en el
       fallback por error de red. */
    function cerrarTrasEncolar(modal, bomba, datos) {
        var item = encolarRegistro(bomba.codigo, datos, bomba);

        /* El velo de guardado se retira SIEMPRE: si el envío cayó a la cola,
           el modal se cierra igual y la confirmación aparece limpia. */
        ocultarGuardando();

        if (modal) {
            modal.hidden = true;
            modal.innerHTML = "";
            document.body.style.overflow = "";
        }
        estado.bombaAbierta = null;
        estado.sucio = false;

        pintarDiagrama();
        pintarAvance();
        mostrarToast("Sin conexión: bomba " + bomba.codigo + " guardada en cola. "
            + "Se enviará automáticamente al recuperar Wi-Fi.", "aviso");

        /* Un solo reintento inmediato si la red volvió mientras se guardaba. */
        if (navigator.onLine !== false && item) setTimeout(intentarSincronizacion, 1200);
        return item;
    }

    /* ---------- Actualización en caliente tras guardar ----------
       Cuando SharePoint confirma la escritura, NO se recarga toda la lista (dos
       llamadas REST y un parpadeo). La fila se refleja en memoria con la misma
       forma que devuelve `getHistoricoForm`, se invalida el estado vigente
       cacheado de esa bomba y se redibuja respetando el zoom y el pan actuales.

       Así cambian al instante la barra lateral, el ícono, la pastilla de estado,
       «Registro del día», el badge `✓ Reportada` y la animación de flujo. */

    var CAMPOS_ESTADO = ["estado", "horasOperacion", "horasStandby", "horasDown",
        "codigoStandby", "codigoDown", "comentario", "observaciones"];

    function reflejarRegistroGuardado(codigo, datos, info) {
        var turno = normalizarTurno(datos.turno || estado.turno);
        var envio = idEnvio(estado.fecha, estado.tajo, turno);
        var registro = envio + "-" + String(codigo).replace(/\D/g, "").slice(-10);
        var previo = estado.registros[codigo] || {};
        var nuevoId = (info && info.itemId) || previo.itemId || 0;

        var fila = {
            id: previo.id || registro,
            itemId: nuevoId,
            idEnvio: previo.idEnvio || envio,
            estacionCodigo: previo.estacionCodigo || "",
            estacionId: previo.estacionId || String(codigo),
            fecha: estado.fecha + "T05:00:00Z",
            cedula: previo.cedula || estado.tecnico || "",
            tajo: previo.tajo || tajoParaLista(estado.tajo),
            turno: turno,
            legado: false,
            horasOperacion: datos.horasOperacion,
            horasStandby: datos.horasStandby,
            horasDown: datos.horasDown,
            codigoStandby: datos.codigoStandby || "",
            codigoDown: datos.codigoDown || "",
            descripcionStandby: descripcionCodigo(datos.codigoStandby),
            descripcionDown: descripcionCodigo(datos.codigoDown),
            comentario: datos.observaciones || descripcionCodigo(datos.codigoStandby),
            observaciones: datos.observaciones || "",
            rolUsuario: previo.rolUsuario || "",
            estadoActual: datos.estado,
            fuente: "SharePoint (formulario)"
        };

        estado.registros[codigo] = fila;

        /* Cachés locales que el diagrama consulta para pintar el estado. */
        if (!estado.estadosPorBomba) estado.estadosPorBomba = {};
        estado.estadosPorBomba[codigo] = {
            estado: datos.estado,
            fecha: fila.fecha,
            turno: turno,
            idEnvio: fila.idEnvio,
            itemId: nuevoId
        };

        /* Caché de la capa SharePoint: el próximo repintado no debe traer el
           estado viejo. */
        var api = window.SPApi;
        if (api && typeof api.invalidarEstados === "function") {
            try { api.invalidarEstados(); } catch (e) { /* no crítico */ }
        }

        /* Se refresca el equipo en el modelo en memoria para que el color y la
           etiqueta salgan del dato recién guardado. */
        aplicarEstadoEnModelo(codigo, datos.estado);
        return fila;
    }

    function aplicarEstadoEnModelo(codigo, nuevoEstado) {
        (estado.lineas || []).forEach(function (l) {
            (l.equipos || []).forEach(function (e) {
                if (e.codigo === codigo) {
                    e.estado = nuevoEstado;
                    e.estadoNorm = normalizarEstado(nuevoEstado);
                }
            });
        });
        (estado.bombas || []).forEach(function (b) {
            if (b.codigo === codigo) {
                b.estado = nuevoEstado;
                b.estadoNorm = normalizarEstado(nuevoEstado);
            }
        });
    }

    /* Cuerpo del POST/MERGE. Usa SOLO columnas verificadas de la lista.
       `d` es obligatorio: si llega vacío se lanza un error CLARO en vez de un
       `TypeError` opaco, para que el catch del guardado muestre un mensaje
       útil y no deje el modal colgado. */
    function construirCuerpo(bomba, d) {
        if (!d || typeof d !== "object") {
            throw new Error("Datos del formulario incompletos.");
        }
        var n = function (x) { return Number(x) || 0; };
        var turno = normalizarTurno(d.turno || estado.turno);
        var envio = idEnvio(estado.fecha, estado.tajo, turno);
        var registro = envio + "-" + String(bomba.codigo).replace(/\D/g, "").slice(-10);
        return {
            Title: registro.slice(0, 255),
            TAJO: tajoParaLista(estado.tajo),
            BOMBA: String(bomba.codigo),
            TURNO: turno || null,
            ESTADO: d.estado,
            HORAS_OPERACION: String(Math.round(n(d.horasOperacion) * 10) / 10),
            HORAS_STANDBY: String(Math.round(n(d.horasStandby) * 10) / 10),
            COD_STANDBY: d.codigoStandby || null,
            HORAS_DOWN: String(Math.round(n(d.horasDown) * 10) / 10),
            COD_DOWN: d.codigoDown || null,
            OBSERVACIONES: d.observaciones || null,
            FECHA_CAPTUTA: estado.fecha + "T05:00:00Z",
            ID_ENVIO: envio,
            ID_REGISTRO: registro,
            CEDULA: estado.tecnico ? String(estado.tecnico).slice(0, 255) : null
        };
    }

    /* La columna TAJO es un Choice con valores fijos. Se mapea el tajo de
       CONFIG al valor EXACTO del catálogo de la lista.
       OJO: RETENCION y EJEMPLO NO figuran en el Choice de la lista. Sus
       bombas se reportan bajo CRS y COMUNEROS respectivamente, que es el
       tajo que ya usan los registros existentes. Si no se mapearan, SharePoint
       rechazaría el valor con un error de opción no válida.
       Si un tajo no está en el mapa, se envía en mayúsculas y SharePoint
       responderá con el error real en vez de guardar algo incorrecto. */
    var TAJO_A_LISTA = {
        "EWP": "EWP",
        "TABACO": "TABACO",
        "EMBALSE 140": "EMBALSE 140",
        "CRS": "CRS",
        "LA-PUENTE": "LA PUENTE",
        "LA PUENTE": "LA PUENTE",
        "RETENCION": "CRS",
        "COMUNEROS": "COMUNEROS",
        "EJEMPLO": "COMUNEROS"
    };
    function tajoParaLista(t) {
        return TAJO_A_LISTA[String(t || "").toUpperCase()] || String(t || "").toUpperCase();
    }

    /* ---------- Escritura en SharePoint ----------
       El digest es IMPRESCINDIBLE: sin él SharePoint responde 403. `SPApi` lo
       usa internamente pero no lo expone, así que esta vista obtiene el suyo
       con /_api/contextinfo y lo cachea hasta poco antes de caducar.
       No se modifica la capa existente: `SPApi.fetchJson` sí es público y se
       reutiliza para todas las peticiones. */
    var digestCache = { valor: "", expira: 0 };

    function obtenerDigest() {
        if (digestCache.valor && Date.now() < digestCache.expira) {
            return Promise.resolve(digestCache.valor);
        }
        var base = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.siteUrl) || "";
        if (!base) return Promise.reject(new Error("siteUrl no configurada en CONFIG."));
        return fetch(base.replace(/\/+$/, "") + "/_api/contextinfo", {
            method: "POST",
            headers: {
                "Accept": "application/json;odata=verbose",
                "Content-Type": "application/json;odata=verbose"
            },
            credentials: "include"
        }).then(function (r) {
            if (!r.ok) throw new Error("HTTP " + r.status + " al pedir el token de seguridad");
            return r.json();
        }).then(function (j) {
            var info = (j && j.d && j.d.GetContextWebInformation) || {};
            var valor = info.FormDigestValue || "";
            if (!valor) throw new Error("SharePoint no devolvió el token de seguridad.");
            var vida = Number(info.FormDigestTimeoutSeconds) || 1800;
            digestCache = {
                valor: valor,
                expira: Date.now() + Math.max(60, vida - 120) * 1000
            };
            return valor;
        });
    }

    /* POST/PATCH con digest. Reintenta UNA vez si el token caducó (403):
       se descarta el cache, se pide uno nuevo y se repite. */
    function escribir(endpoint, cuerpo, opciones) {
        var api = window.SPApi;
        if (!api || typeof api.fetchJson !== "function") {
            return Promise.reject(new Error("La capa de SharePoint no está disponible."));
        }
        var opt = opciones || {};
        function intento(reintentar) {
            return obtenerDigest().then(function (digest) {
                var headers = {
                    "Content-Type": "application/json;odata=nometadata",
                    "Accept": "application/json;odata=nometadata",
                    "X-RequestDigest": digest
                };
                if (opt.merge) {
                    headers["X-HTTP-Method"] = "MERGE";
                    headers["IF-MATCH"] = opt.etag || "*";
                }
                return api.fetchJson(endpoint, {
                    method: "POST",
                    headers: headers,
                    body: JSON.stringify(cuerpo)
                }).catch(function (error) {
                    var msg = String((error && error.message) || error);
                    if (reintentar && msg.indexOf("403") !== -1) {
                        digestCache = { valor: "", expira: 0 };
                        return intento(false);
                    }
                    throw error;
                });
            });
        }
        return intento(true);
    }

    /* Inserta una fila nueva. */
    function insertarFila(cuerpo) {
        return escribir("web/lists(guid'" + listaRegistros() + "')/items", cuerpo, { merge: false })
            .then(function (res) {
                /* El POST devuelve la fila creada con su ID. Se normaliza para
                   que el llamador pueda registrar el itemId sin otra consulta. */
                var fila = (res && (res.d && res.d) || res || {});
                return { ID: Number(fila.ID) || 0, fila: fila };
            });
    }

    /* Actualiza una fila existente. MERGE + IF-MATCH para concurrencia
       optimista: si otra persona la cambió, el servidor responde 412 y no se
       sobrescribe el trabajo ajeno. */
    function actualizarFila(itemId, cuerpo) {
        return escribir("web/lists(guid'" + listaRegistros() + "')/items(" + Number(itemId) + ")",
            cuerpo, { merge: true, etag: "*" });
    }

    /* Comprueba si ya existe la fila del TURNO consultado. Devuelve el ID o
       "" si no hay. La llave es TAJO + FECHA + TURNO + BOMBA: un `Diurno`
       confirmado no bloquea el registro del `Nocturno`.

       Un registro legado (sin `TURNO`) de esa fecha SÍ se devuelve: es el
       consolidado de 24 h y no debe sobrescribirse con una fila de 12 h. */
    function existeFila(codigo, tajo, fecha, turno) {
        var api = window.SPApi;
        var lista = listaRegistros();
        var tn = normalizarTurno(turno || estado.turno);
        var filtro = "BOMBA eq '" + String(codigo).replace(/'/g, "''") + "'"
            + " and TAJO eq '" + tajoParaLista(tajo).replace(/'/g, "''") + "'"
            + " and FECHA_CAPTUTA ge '" + fecha + "T00:00:00Z'"
            + " and FECHA_CAPTUTA lt '" + fecha + "T23:59:59Z'";
        if (tn) filtro += " and (TURNO eq '" + tn + "' or TURNO eq null)";
        var endpoint = "web/lists(guid'" + lista + "')/items?$select=ID,TURNO&$filter="
            + encodeURIComponent(filtro);
        return api.fetchJson(endpoint).then(function (j) {
            var filas = (j && ((j.d && j.d.results) || j.value)) || [];
            if (!filas.length) return "";
            /* Preferencia: la fila del MISMO turno; si solo hay legado, esa. */
            var misma = filas.filter(function (x) {
                return normalizarTurno(x.TURNO) === tn;
            });
            if (misma.length) {
                return misma.sort(function (a, b) {
                    return (Number(b.ID) || 0) - (Number(a.ID) || 0);
                })[0].ID;
            }
            var legado = filas.filter(function (x) { return !normalizarTurno(x.TURNO); });
            if (legado.length) {
                return legado.sort(function (a, b) {
                    return (Number(b.ID) || 0) - (Number(a.ID) || 0);
                })[0].ID;
            }
            return "";
        });
    }

    function listaRegistros() {
        if (!LISTA_REGISTROS) {
            LISTA_REGISTROS = String(
                (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists
                    && CONFIG.sharePoint.lists.registrosForm) || ""
            ).replace(/[{}]/g, "");
        }
        return LISTA_REGISTROS;
    }

    /* ---------- Avisos ----------
       Toast PROPIO (no Swal): funciona sin conexión, respeta el área segura
       inferior y está aislado del resto de la Intranet. */

    var toastTimer = 0;
    /* Velo de progreso del guardado: temporizador y marca de inicio. */
    var guardandoTimer = 0;
    var guardandoDesde = 0;

    function mostrarToast(mensaje, tipo) {
        var caja = $("#rd-toast");
        var txt = $("[data-rd-toast-txt]");
        var ico = caja ? caja.querySelector(".rd-toast-icono") : null;
        if (!caja || !txt) {
            console[tipo === "error" ? "warn" : "log"]("[Registro diario] " + mensaje);
            return;
        }
        caja.classList.toggle("is-error", tipo === "error");
        caja.classList.toggle("is-aviso", tipo === "aviso");
        caja.classList.toggle("is-confirmacion", tipo === "ok");
        if (ico) {
            ico.className = "rd-toast-icono "
                + (tipo === "error" ? "fas fa-exclamation-circle"
                    : (tipo === "aviso" ? "fas fa-cloud-upload-alt" : "fas fa-check-circle"));
        }
        txt.textContent = mensaje;
        caja.hidden = false;

        /* Barra de progreso: se reinicia en cada aviso para que el usuario vea
           cuánto falta para que se cierre solo. */
        var barra = caja.querySelector(".rd-toast-progreso");
        if (barra) {
            barra.style.animation = "none";
            /* Forzar reflow antes de relanzar la animación, si no el navegador
               la agrupa y la barra no se reinicia. */
            void barra.offsetWidth;
            var ms = tipo === "error" ? 6000 : (tipo === "ok" ? 3000 : 3800);
            barra.style.animation = "rd-toast-progreso " + ms + "ms linear forwards";
        }

        if (toastTimer) clearTimeout(toastTimer);
        toastTimer = setTimeout(function () { caja.hidden = true; },
            tipo === "error" ? 6000 : (tipo === "ok" ? 3000 : 3800));
    }

    function cerrarToast() {
        var caja = $("#rd-toast");
        if (caja) caja.hidden = true;
        if (toastTimer) { clearTimeout(toastTimer); toastTimer = 0; }
    }

    /* Velo de progreso del guardado. Se pinta mientras SharePoint confirma y
       se retira SIEMPRE en el `finally`, para que el modal nunca quede
       "pensando" si la petición falla o expira la sesión. */
    function mostrarGuardando(texto) {
        var velo = document.getElementById("rd-guardando");
        if (!velo) return;
        var txt = velo.querySelector("[data-rd-guardando-txt]");
        if (txt && texto) txt.textContent = texto;
        velo.hidden = false;
        guardandoDesde = Date.now();
        /* Red de seguridad: si por cualquier motivo la promesa nunca se
           resolviera, el velo se retira solo a los 25 s en vez de quedarse
           pegado tapando la vista. */
        if (guardandoTimer) clearTimeout(guardandoTimer);
        guardandoTimer = setTimeout(function () { ocultarGuardando(); }, 25000);
    }

    function ocultarGuardando() {
        var velo = document.getElementById("rd-guardando");
        if (velo) velo.hidden = true;
        if (guardandoTimer) { clearTimeout(guardandoTimer); guardandoTimer = 0; }
        guardandoDesde = 0;
    }

    /* ---------- Carga del contexto ---------- */

    function recargarRegistros() {
        return cargarRegistros(estado.tajo, estado.fecha).then(function (idx) {
            estado.registros = idx;
            pintarAvance();
            return idx;
        });
    }

    /* Carga completa al cambiar de tajo o de fecha.
       La guardia `peticion` descarta respuestas de un contexto anterior: si
       se cambia de tajo muy rápido, la respuesta lenta no pisa el diagrama
       nuevo.

       `silencioso = true` lo usa la compuerta de refresco automático: hace
       exactamente la misma lectura y repintado, pero SIN pasar por el estado
       «Cargando…» y sin mostrar errores bloqueantes. Así el refresco de fondo
       no produce parpadeos ni borra el encuadre (zoom/pan) que el técnico
       tenga puesto. */

    /* Un fallo de red se reconoce por el mensaje del navegador o porque el
       propio `navigator.onLine` ya dice que no hay red. Playwright, los
       cortafuegos y el Wi-Fi de la mina producen variantes distintas. */
    function esFalloDeRed(error) {
        if (navigator.onLine === false) return true;
        var m = String((error && error.message) || error || "").toLowerCase();
        return m.indexOf("failed to fetch") !== -1
            || m.indexOf("networkerror") !== -1
            || m.indexOf("network request failed") !== -1
            || m.indexOf("load failed") !== -1
            || m.indexOf("err_internet_disconnected") !== -1;
    }

    /* Arranque y refresco SIN red: se construye el modelo con CONFIG y se
       hidrata con la caché ligera guardada en el dispositivo. Así el técnico
       puede seguir abriendo bombas y encolando registros. */
    function cargarContextoOffline(callado) {
        var cache = leerCacheContexto();
        estado.estadosPorBomba = (cache && cache.estadosPorBomba) || {};
        estado.registros = {};
        if (cache && cache.registros && cache.tajo
            && normalizarClaveTajo(cache.tajo) === normalizarClaveTajo(estado.tajo)
            && cache.fecha === estado.fecha
            && normalizarTurno(cache.turno || "") === normalizarTurno(estado.turno)) {
            estado.registros = cache.registros;
        }
        var mOff = construirModelo(estado.tajo);
        estado.lineas = mOff.lineas;
        estado.bombas = mOff.bombas;
        estado.cargando = false;
        pintarBarra();

        if (!mOff.bombas.length) {
            if (!callado) {
                mostrarEstado("vacio", "El tajo " + nombreTajo(estado.tajo)
                    + " no tiene bombas configuradas en CONFIG.geometria.recorridos.");
            }
            return;
        }

        /* La cola manda: cualquier bomba pendiente de envío NO cuenta como
           reportada aunque la caché tuviera una fila vieja. */
        Object.keys(estado.registros).forEach(function (cod) {
            if (estaEnCola(cod)) delete estado.registros[cod];
        });

        /* Y al revés: si hay ítems en cola para este tajo y fecha que no
           estaban en la caché, se reflejan como "en cola" igual. */
        (cola.items || []).forEach(function (it) {
            if (normalizarClaveTajo(it.tajo) !== normalizarClaveTajo(estado.tajo)) return;
            if (it.fecha !== estado.fecha) return;
            if (normalizarTurno(it.turno) !== normalizarTurno(estado.turno)) return;
            aplicarEstadoEnModelo(it.bomba, it.estado);
        });

        /* `mostrarEstado("ok")` es obligatorio: sin él el contenedor del
           diagrama sigue oculto tras un fallo de red y el técnico ve la
           pantalla vacía. Se muestra el diagrama y no un error bloqueante. */
        mostrarEstado("ok", "");
        pintarDiagrama();
        pintarCola();
        if (!callado) {
            mostrarToast("Sin conexión: trabajando con los datos guardados en el "
                + "dispositivo. Lo que registres quedará en cola.", "aviso");
        }
    }

    function cargarContexto(silencioso) {
        var callado = silencioso === true;
        var mi = ++estado.peticion;
        if (!callado) {
            estado.cargando = true;
            mostrarEstado("cargando", "");
        }

        /* Sin red declarada no se intenta SharePoint. */
        if (navigator.onLine === false) {
            cargarContextoOffline(callado);
            return Promise.resolve();
        }

        /* CLAVE DEL REFRESCO ENTRE TABLETS: vaciar TODOS los cachés en
           memoria antes de preguntar. Solo con `invalidarEstados()` quedaban
           dos cachés vivas —el histórico por fecha de `getHistoricoForm` y el
           mapa de estaciones— y la vista repintaba exactamente lo mismo
           aunque SharePoint ya tuviera el dato nuevo. También se pide sin
           caché HTTP (lo hace `fetchJson` para todo GET). */
        var api = window.SPApi;
        try {
            if (api && typeof api.invalidarTodo === "function") api.invalidarTodo();
            else if (api && typeof api.invalidarEstados === "function") api.invalidarEstados();
        } catch (e) { /* la invalidación nunca debe romper la carga */ }

        return Promise.all([cargarEstados(), cargarRegistros(estado.tajo, estado.fecha).catch(function (e) {
            return { __error: e };
        })]).then(function (res) {
            if (mi !== estado.peticion) return;         // respuesta obsoleta
            estado.estadosPorBomba = res[0] || {};
            var idx = res[1];
            var errorRegs = idx && idx.__error ? idx.__error : null;
            estado.registros = errorRegs ? {} : (idx || {});

            /* MODO ESTADO (v14.72): el badge y la hora salen del MISMO
               veredicto que pinta el color (`estado.estadosPorBomba`), que ya
               está dentro de cada equipo del modelo (`estadoFecha`,
               `estadoOrigen`). NO se escribe en `estado.registros`: ese mapa es
               exclusivo de los cierres de horas de `BomRegistrosForm`, y meter
               ahí un evento de bitácora haría que el modal de horas creyera
               que «ya existe un registro» y bloqueara al Técnico. */
            if (estado.modo === "estado" && api
                && typeof api.getEstadosBitacora === "function") {
                try {
                    api.getEstadosBitacora().then(function () {
                        pintarDiagrama();
                        pintarResumenVivo();
                    }).catch(function () { /* la bitácora es opcional */ });
                } catch (e) { /* nunca rompe la carga */ }
            }

            /* Un registro en curso de envío NUNCA se sobrescribe con lo que
               devuelva SharePoint: el ítem en cola manda hasta que su POST
               confirme 200/201. Esto mantiene la insignia «⏳ En cola». */
            (cola.items || []).forEach(function (it) {
                if (normalizarClaveTajo(it.tajo) !== normalizarClaveTajo(estado.tajo)) return;
                if (it.fecha !== estado.fecha) return;
                if (normalizarTurno(it.turno) !== normalizarTurno(estado.turno)) return;
                delete estado.registros[it.bomba];
            });

            var modelo = construirModelo(estado.tajo);
            estado.lineas = modelo.lineas;
            estado.bombas = modelo.bombas;
            estado.cargando = false;
            pintarBarra();

            if (!modelo.bombas.length) {
                if (!callado) {
                    mostrarEstado("vacio", "El tajo " + nombreTajo(estado.tajo)
                        + " no tiene bombas configuradas en CONFIG.geometria.recorridos.");
                }
                return;
            }

            // Se hidrata la caché ligera para el próximo arranque sin red.
            guardarCacheContexto();

            /* `pintarDiagrama` no toca `vista.zoom` ni `vista.x/y`: el
               encuadre elegido por el usuario se conserva también aquí.
               `mostrarEstado("ok")` es imprescindible: sin él el diagrama
               seguiría oculto si veníamos de un «Cargando…» o de un error. */
            mostrarEstado("ok", "");
            pintarDiagrama();

            /* Los registros pueden fallar sin impedir la captura: el diagrama
               se dibuja igual y se avisa que el avance no pudo calcularse.
               Si el fallo es de RED se degrada en silencio a la caché local:
               el técnico sigue viendo el diagrama y puede encolar. */
            if (errorRegs) {
                if (callado || esFalloDeRed(errorRegs)) {
                    console.warn("[Registro diario] Refresco sin registros frescos: "
                        + (errorRegs.message || errorRegs));
                } else {
                    mostrarEstado("error", "No se pudieron leer los registros de "
                        + fechaLarga(estado.fecha) + ": " + (errorRegs.message || errorRegs)
                        + ". El diagrama se muestra sin el avance de captura.");
                }
            }
        }).catch(function (error) {
            if (mi !== estado.peticion) return;
            /* Un fallo de RED no es un error de la vista: `navigator.onLine`
               puede seguir diciendo «true» cuando la Wi-Fi de la mina se cae,
               el proxy corta o SharePoint no responde. En ese caso se cae a la
               caché local y se permite seguir capturando en cola, en lugar de
               ocultar el diagrama con un mensaje de error bloqueante. */
            if (esFalloDeRed(error)) {
                cargarContextoOffline(callado);
                return;
            }
            estado.cargando = false;
            pintarBarra();
            if (callado) {
                console.warn("[Registro diario] Refresco silencioso fallido: "
                    + ((error && error.message) || error));
                return;
            }
            mostrarEstado("error", "No se pudo cargar la vista: "
                + ((error && error.message) || error));
        });
    }

    /* ---------- Arranque ---------- */

    function identificarTecnico() {
        var api = window.SPApi;
        if (api && typeof api.getCurrentUser === "function") {
            /* UNA sola llamada. Sin red `getCurrentUser()` NO devuelve una
               promesa rechazada: el `fetch` interno lanza de forma SÍNCRONA
               («Failed to fetch»), así que hay que envolverla en try/catch y
               no volver a invocarla después: la segunda llamada escapaba del
               try y rompía el arranque offline. */
            var u = null;
            try {
                u = api.getCurrentUser();
            } catch (e) {
                u = null;
            }
            if (u && u.Title) return u.Title;
            if (typeof u === "string" && u) return u;
            if (u && typeof u.then === "function") {
                u.then(function (u2) {
                    if (u2 && u2.Title) {
                        estado.tecnico = u2.Title;
                        pintarBarra();
                    }
                }).catch(function () { });
            }
        }
        var el = document.querySelector("[data-usuario-nombre]");
        var texto = el ? String(el.textContent || "").trim() : "";
        return texto && texto !== "Intranet corporativa" ? texto : "";
    }

    function iniciar() {
        if (!document.querySelector("[data-rd-svg]")) return;

        /* Contexto guardado en el dispositivo: es la única fuente cuando la
           app se abre en frío y sin red. */
        var cache = leerCacheContexto();

        /* ORDEN CRÍTICO DEL ARRANQUE EN FRÍO (v14.68/v14.69)
           ------------------------------------------------------------
           1. PERFIL desde `localStorage` (`rd_usuario_v1`) — sobrevive al
              cierre total de la app; ni sessionStorage ni memoria sirven.
           2. Identidad del técnico (sesión → perfil guardado → caché).
           3. `loginName` normalizado.
           4. SOLO ENTONCES se valida `rd_rol_v1`, que compara contra esos
              valores. Antes se validaba con `estado.loginName` vacío y el rol
              guardado se descartaba por comparar contra "" — el arranque en
              frío caía a solo vista mientras el mensaje decía lo contrario. */
        var api = window.SPApi;
        var perfil = null;
        try {
            perfil = api && typeof api.usuarioActual === "function" ? api.usuarioActual() : null;
        } catch (e) { perfil = null; }

        estado.tecnico = identificarTecnico()
            || (perfil && perfil.Title)
            || (cache && cache.tecnico) || "";
        estado.loginName = String((perfil && perfil.LoginName)
            || estado.loginName || (cache && cache.loginName) || "").toLowerCase();

        /* Repaso del rol cacheado: si `cargarPermisos()` ya se resolvió antes
           de que hubiera identidad, ahora sí se puede hidratar. Es idempotente
           y no vuelve a pedir nada al servidor. */
        if (!navigator.onLine || permisos.sinRed) {
            var cacheRol = rolCacheadoValido(null);
            if (cacheRol && (!permisos.cargado || permisos.origen === "sin-permiso"
                || (permisos.sinVerificar && !permisos.rol))) {
                aplicarPermisos({
                    disponible: false, fallo: "red", usuario: null, cache: cacheRol
                }, "cache");
            }
        }

        /* Turno y fecha operativa se calculan juntos en UTC-5: en madrugada
           el turno es `Nocturno` y la fecha operativa es la de ayer. */
        var ahora = turnoActual();
        estado.turno = ahora.turno;
        estado.fecha = ahora.fecha;

        var tajos = tajosDisponibles();
        if (!tajos.length && cache && cache.tajos && cache.tajos.length) {
            tajos = cache.tajos.slice();
        }
        var prefiere = ["TABACO", "EWP"];
        estado.tajo = "";
        for (var i = 0; i < prefiere.length && !estado.tajo; i++) {
            for (var j = 0; j < tajos.length; j++) {
                if (normalizarClaveTajo(tajos[j]) === prefiere[i]) { estado.tajo = tajos[j]; break; }
            }
        }
        if (!estado.tajo) estado.tajo = tajos[0] || "";
        /* Si la caché apunta a un tajo que ya no está en la lista, se respeta
           el de la caché para no dejar el diagrama vacío sin red. */
        if (!estado.tajo && cache && cache.tajo) estado.tajo = cache.tajo;

        /* `estado.estaciones` YA viene resuelto desde arrancar(): no se
           vuelve a asignar aquí con la versión síncrona, que devolvía [] y
           dejaba el diagrama sin bombas. */
        pintarBarra();

        var selTajo = $("[data-rd-tajo]");
        var inputFecha = $("[data-rd-fecha]");

        if (selTajo) {
            selTajo.addEventListener("change", function () {
                var nuevo = selTajo.value;
                if (nuevo === estado.tajo) return;
                if (!confirmarCambioContexto()) {
                    selTajo.value = estado.tajo;
                    return;
                }
                estado.tajo = nuevo;
                recalcularTajoPermitido();
                cargarContexto();
            });
        }

        if (inputFecha) {
            inputFecha.max = hoyBogota();
            inputFecha.addEventListener("change", function () {
                var f = String(inputFecha.value || "").trim();
                if (!/^\d{4}-\d{2}-\d{2}$/.test(f)) return;
                if (!confirmarCambioContexto()) {
                    inputFecha.value = estado.fecha;
                    return;
                }
                estado.fecha = f;
                cargarContexto();
            });
        }

        /* Selector compacto de turno. Al cambiarlo se recarga el contexto
           (registros, avance, diagrama) sin tocar la compuerta de 30 s, que
           sigue viva y sigue vigilando permisos. */
        var selTurno = $("[data-rd-turno]");
        if (selTurno) {
            selTurno.addEventListener("change", function () {
                var nuevo = normalizarTurno(selTurno.value);
                if (!nuevo || nuevo === normalizarTurno(estado.turno)) return;
                if (!confirmarCambioContexto()) {
                    selTurno.value = normalizarTurno(estado.turno) || "Diurno";
                    return;
                }
                estado.turno = nuevo;
                pintarTurno();
                cargarContexto();
            });
        }

        cargarContexto();
    }

    /* Al cambiar de tajo o fecha con el modal abierto y con cambios, se
       pregunta antes de descartar el borrador. */
    function confirmarCambioContexto() {
        var modal = $("[data-rd-modal]");
        if (!modal || modal.hidden) return true;
        if (!estado.bombaAbierta) return true;
        if (!hayCambiosSinGuardar(modal)) return true;
        return window.confirm("Hay cambios sin guardar en la bomba "
            + estado.bombaAbierta.codigo + ". ¿Descartarlos y cambiar de contexto?");
    }

    /* Reintento de carga si las estaciones no estaban listas al arrancar.
       `SPApi.getMapaEstaciones()` devuelve una promesa; se resuelve UNA vez y
       el resultado se reutiliza en todo el módulo. */
    function esperarEstaciones() {
        var api = window.SPApi;
        if (!api || typeof api.getMapaEstaciones !== "function") {
            return Promise.resolve([]);
        }
        var p;
        try {
            p = api.getMapaEstaciones();
        } catch (e) {
            return Promise.resolve([]);
        }
        if (p && typeof p.then === "function") {
            return p.then(function (mapa) {
                return normalizarEstaciones(mapa || {});
            }).catch(function (error) {
                console.warn("[Registro diario] No se pudo leer el mapa de estaciones: "
                    + (error && error.message));
                return [];
            });
        }
        return Promise.resolve(normalizarEstaciones(p || {}));
    }

    function arrancar() {
        limpiarParametroRecarga();
        /* El modo se resuelve ANTES de pintar nada: `?modo=estado` oculta la
           fecha y el turno desde el primer fotograma, sin parpadeo. */
        estado.modo = modoDesdeUrl();
        aplicarModo(true);
        pintarConexion();
        pintarVersion();
        pintarUltimoChequeo();
        enlazarDrawer();
        enlazarEventosRed();
        enlazarGate();
        enlazarRefresco();
        enlazarModo();
        cargarColaGuardada();

        /* Diagnóstico de permisos + Fase 4: el resultado YA manda en la UI.
           Se lanza en paralelo y, mientras no llegue, la vista arranca en
           solo lectura: el mínimo privilegio como estado inicial evita que
           un clic rápido alcance un botón antes de saber el rol. */
        cargarPermisos();

        /* Sin red NO se espera a las estaciones: ese `getMapaEstaciones` puede
           tardar o colgarse y dejaría la pantalla en "Cargando…". Se arranca
           de inmediato con la topología de CONFIG y la caché local. */
        if (navigator.onLine === false) {
            estado.estaciones = [];
            iniciar();
            iniciarPwa();
            return;
        }

        /* Con red, pero con un límite: si SharePoint no responde en 9 s se
           arranca igual en modo degradado con lo que haya en caché. */
        var resuelto = false;
        var limite = setTimeout(function () {
            if (resuelto) return;
            resuelto = true;
            if (!estado.tajo) { estado.estaciones = []; iniciar(); }
        }, 9000);

        esperarEstaciones().then(function (est) {
            if (resuelto) return;
            resuelto = true;
            clearTimeout(limite);
            estado.estaciones = est;
            iniciar();
            setTimeout(intentarSincronizacion, 900);
            /* La compuerta arranca cuando ya hay datos: su primer tick solo
               memoriza el sello, no recarga nada. */
            setTimeout(arrancarGate, 2500);
        }).catch(function () {
            if (resuelto) return;
            resuelto = true;
            clearTimeout(limite);
            estado.estaciones = [];
            iniciar();
            setTimeout(arrancarGate, 2500);
        });

        iniciarPwa();
    }

    /* Carga la cola persistida y refresca la interfaz. */
    function cargarColaGuardada() {
        cola.items = leerCola();
        cola.items.forEach(function (it) {
            // Tras recargar la página ningún envío está realmente en curso.
            if (it.sync === "enviando") it.sync = "esperando";
        });
        pintarCola();
        pintarSesion();
    }

    /* ============================================================
       COMPUERTA DE REFRESCO (60 s)
       ------------------------------------------------------------
       Consultar la lista completa cada minuto saturaria SharePoint sin
       necesidad. Aquí solo se pide el SELLO de la lista —fechas de
       modificación/borrado y número de ítems— que son ~150 bytes. Solo si
       el sello cambió se dispara la relectura real, y esa relectura es
       silenciosa: ni «Cargando…», ni parpadeo, ni pérdida de zoom/pan.

       Guardas obligatorias antes de cada ping:
         · pestaña visible
         · con red
         · modal de bomba cerrado
         · sin cambios sin guardar en el modal
       Nunca se toca `rd_cola_offline_v1`: los ítems «⏳ En cola» mandan.
       ============================================================ */

    /* 30 s: la mitad que el mapa. Dos tablets en el mismo tajo deben
       converger en menos de medio minuto, y el sello son ~440 bytes por
       lista: dos listas cada 30 s sigue siendo nada frente a releer 2800
       filas. */
    var TICK_MS = 30000;          // cadencia de la compuerta
    var MAX_FALLOS = 2;           // fallos seguidos antes de aplicar backoff

    var gate = {
        timer: 0,
        sello: "",                // último sello conocido (AMBAS listas)
        selloPermisos: "",        // sello BomUsers/BomRoles/BomConfig
        firma: "",                // firma de los permisos efectivos vigentes
        fallos: 0,
        detenido: false,          // true tras un 401: no se reintenta solo
        enCurso: false,
        ultimoChequeo: 0          // marca de tiempo del último ping exitoso
    };

    function gatePuedeCorrer() {
        if (gate.detenido) return false;
        if (gate.enCurso) return false;
        if (navigator.onLine === false) return false;
        try {
            if (document.visibilityState && document.visibilityState !== "visible") return false;
        } catch (e) { /* sin visibilityState se asume visible */ }
        var modal = $("[data-rd-modal]");
        if (modal && !modal.hidden) return false;              // modal abierto
        if (modal && hayCambiosSinGuardar(modal)) return false; // borrador vivo
        if (typeof estado.cargando !== "undefined" && estado.cargando) return false;
        return true;
    }

    function gateTick() {
        if (!gatePuedeCorrer()) return Promise.resolve();
        var api = window.SPApi;
        if (!api || typeof api.getSelloLista !== "function") return Promise.resolve();
        if (!api.puedeConsultar || !api.puedeConsultar()) return Promise.resolve();

        gate.enCurso = true;
        return leerSellos().then(function (s) {
            gate.enCurso = false;
            if (!s) {
                gate.fallos += 1;
                return;
            }
            gate.fallos = 0;
            gate.ultimoChequeo = Date.now();
            pintarUltimoChequeo();
            /* La vigilancia de PERMISOS va aparte y primero: si a esta persona
               le cambiaron el rol, no tiene sentido refrescar el diagrama para
               luego descubrir que ya no puede escribir. */
            return vigilarPermisos().then(function () {
                /* Primer sello: solo se memoriza, no se recarga (acabamos de
                   cargar el contexto de todas formas). */
                if (!gate.sello) {
                    gate.sello = s.huella;
                    return;
                }
                if (s.huella === gate.sello) return;   // nada cambió
                gate.sello = s.huella;
                /* Cambió: relectura silenciosa, conservando zoom y pan, y aviso
                   discreto con el detalle de qué se movió. */
                return refrescarSilenciosoConAviso();
            });
        })
            .catch(function (error) {
                gate.enCurso = false;
                var msg = String((error && error.message) || error);
                /* Un 401 no se reintenta en bucle: se detiene hasta que la
                   sesión vuelva (evento online o recarga). */
                if (msg.indexOf("401") !== -1) {
                    gate.detenido = true;
                    detenerGate();
                    console.warn("[Registro diario] Compuerta detenida: sesión expirada (401).");
                    return;
                }
                gate.fallos += 1;
                console.warn("[Registro diario] Compuerta sin respuesta: " + msg);
            });
    }

    /* Sello combinado de las DOS listas que pueden cambiar el diagrama:
         · BomRegistrosForm — altas, correcciones y borrados del día.
         · BomEstaciones    — cambios de estado hechos desde el mapa
                              (`Bombeo.aspx`), que también mueven el color.
       Vigilar solo la primera era el motivo de que un cambio hecho desde el
       mapa no apareciera nunca aquí. */
    function leerSellos() {
        var api = window.SPApi;
        if (!api || typeof api.getSelloLista !== "function") return Promise.resolve(null);
        if (!api.puedeConsultar || !api.puedeConsultar()) return Promise.resolve(null);
        var listas = (window.CONFIG && CONFIG.sharePoint && CONFIG.sharePoint.lists) || {};
        var estaciones = listas.estaciones || "";
        var bitacora = listas.bitacoraEstados || "";
        var tareas = [api.getSelloLista(listaRegistros())];
        if (estaciones) tareas.push(api.getSelloLista(estaciones));
        /* La compuerta de 30 s también vigila los cambios de estado en vivo:
           sin esto un `Down` reportado desde otro celular no cambia el color
           hasta que alguien recarga a mano. */
        if (bitacora) tareas.push(api.getSelloLista(bitacora));
        return Promise.all(tareas).then(function (r) {
            if (!r[0]) return null;
            var huella = "REG:" + r[0].huella;
            if (r[1]) huella += "|EST:" + r[1].huella;
            if (r[2]) huella += "|BIT:" + r[2].huella;
            return {
                huella: huella,
                registros: r[0],
                estaciones: r[1] || null,
                bitacora: r[2] || null
            };
        });
    }

    /* Vigilancia EN VIVO de los permisos.
       ---------------------------------------------------------------
       Un administrador puede cambiarte el rol, apagarte `EscrituraGlobal` o
       borrar el rol que tenías mientras la página está abierta. Como los
       permisos se cachean en memoria durante la sesión, sin esto la persona
       sigue operando con el rol viejo hasta que recarga a mano.

       Se comparan DOS cosas, en este orden:

         1. Los sellos de `BomUsers`, `BomRoles` y `BomConfig`. Si ninguno
            cambió, no hay nada que releer: cero peticiones de más.
         2. La FIRMA de los permisos efectivos del usuario actual. Esto es lo
            que evita recargas innecesarias: si otro administrador cambia el
            rol de OTRA persona, el sello de BomUsers se mueve pero mi firma
            no, así que mi sesión no se toca.

       Cuando mi firma cambia: se cierra el panel de administración al
       instante (no puede ejecutar un clic más con el rol viejo), se
       reescribe `rd_rol_v1` con los permisos nuevos y se recarga la página
       para reconstruir toda la UI con el rol real. */
    function vigilarPermisos() {
        var api = window.SPApi;
        if (!api || typeof api.getSelloPermisos !== "function") return Promise.resolve();
        if (!api.puedeConsultar || !api.puedeConsultar()) return Promise.resolve();

        return api.getSelloPermisos().then(function (sp) {
            if (!sp) return;
            /* Primer sello: se memoriza sin forzar relectura. La firma vigente
               ya se capturó al arrancar con cargarPermisos(). */
            if (!gate.selloPermisos) {
                gate.selloPermisos = sp.huella;
                return;
            }
            if (sp.huella === gate.selloPermisos) return;   // permisos quietos
            gate.selloPermisos = sp.huella;

            /* Alguien tocó BomUsers / BomRoles / BomConfig: se invalida la
               caché y se relee del servidor. */
            if (typeof api.invalidarPermisos === "function") api.invalidarPermisos();
            return api.getPermisosBombeo().then(function (nuevos) {
                /* GUARDA DE SEGURIDAD (v14.67): un cambio de rol solo se
                   aplica con una RESPUESTA REAL del servidor. Si la lectura
                   falló (red o sesión), `disponible` es false y no se toca
                   nada: ni recarga, ni degradación, ni aviso. */
                if (!nuevos || !nuevos.disponible) {
                    console.warn("[Registro diario] Relectura de permisos sin dato "
                        + "válido; se conserva el rol vigente.");
                    return;
                }
                var firmaNueva = typeof api.firmaPermisos === "function"
                    ? api.firmaPermisos(nuevos) : "";
                if (!firmaNueva) return;
                if (!gate.firma) { gate.firma = firmaNueva; return; }
                if (firmaNueva === gate.firma) return;   // mis permisos no cambiaron

                var antes = String(permisos.rol || "");
                gate.firma = firmaNueva;
                aplicarPermisoNuevoEnCaliente(nuevos, antes);
            });
        }).catch(function () { /* el tick nunca debe romper la vista */ });
    }

    /* Bloqueo inmediato + aviso, SIN recargar la página.
       ------------------------------------------------------------
       Antes se hacía `location.reload()` a los 1.2 s. Ese reload automático
       era uno de los puntos que podía terminar en el login de Microsoft si la
       sesión estaba a medio renovar, y además perdía el zoom y el estado de la
       vista. Ahora la UI se reconstruye EN CALIENTE con el rol nuevo:

         1. Se corta toda capacidad de escribir con el rol viejo (panel y
            permisos en memoria).
         2. Se reescribe `rd_rol_v1` para que una recarga posterior no herede
            nada del rol anterior.
         3. Se repinta la UI con los permisos nuevos y se avisa.

       La recarga solo se permite si hubo DOS respuestas 200 OK JSON reales
       confirmando el cambio; eso se comprueba en `vigilarPermisos()` antes de
       llamar aquí, que exige `nuevos.disponible === true`. */
    function aplicarPermisoNuevoEnCaliente(nuevos, rolAnterior) {
        var rolNuevo = String((nuevos && nuevos.rol) || "") || "sin rol";

        /* Guarda: sin respuesta REAL del servidor no se toca nada. */
        if (!nuevos || !nuevos.disponible) {
            console.warn("[Registro diario] Cambio de rol ignorado: la lectura "
                + "de permisos no fue una respuesta válida del servidor.");
            return;
        }

        /* 1) Bloqueo inmediato en memoria. */
        try {
            if (window.PanelAdmin && typeof window.PanelAdmin.cerrar === "function") {
                window.PanelAdmin.cerrar();
            }
        } catch (e) { /* el panel puede no estar cargado */ }
        try {
            var capa = document.querySelector("[data-rd-admin]");
            if (capa) { capa.hidden = true; capa.setAttribute("aria-hidden", "true"); }
        } catch (e) { /* idem */ }
        aplicarPermisos(nuevos, "servidor");
        pintarPermisos();

        /* 2) `rd_rol_v1` con los permisos nuevos. */
        if (!nuevos.soloVista) {
            guardarRolResuelto(nuevos);
        } else {
            try { localStorage.removeItem("rd_rol_v1"); } catch (e) { /* modo privado */ }
        }

        /* 3) Aviso y repintado en caliente. NO se recarga la página. */
        var mensaje = "Tus permisos cambiaron (" + (rolAnterior || "sin rol")
            + " → " + rolNuevo + "). La vista ya está actualizada.";
        try { mostrarToast(mensaje, "aviso"); } catch (e) { /* sin toast se sigue */ }
        try { avisarPermisos(mensaje); } catch (e) { /* idem */ }

        /* 4) Repintar el diagrama con los permisos nuevos (los botones de
              estado y el candado dependen de ellos). */
        pintarDiagrama();
        pintarAvance();

        /* El aviso persistente se retira solo: no hay recarga que lo limpie. */
        setTimeout(function () {
            var capa2 = document.getElementById("rd-aviso-permisos");
            if (capa2) capa2.classList.remove("is-visible");
        }, 6000);
    }


    /* Aviso persistente sobre la vista durante unos segundos. */
    function avisarPermisos(texto) {
        var capa = document.getElementById("rd-aviso-permisos");
        if (!capa) {
            capa = document.createElement("div");
            capa.id = "rd-aviso-permisos";
            capa.className = "rd-aviso-permisos";
            capa.setAttribute("role", "alert");
            document.body.appendChild(capa);
        }
        capa.innerHTML = '<i class="fas fa-user-shield" aria-hidden="true"></i>'
            + "<span>" + escapar(texto) + "</span>";
        capa.classList.add("is-visible");
    }


    /* Refresco con aviso: compara lo que había con lo que llega y dice qué
       cambió. Se ejecuta en silencio (sin «Cargando…», sin parpadeo) y deja
       intactos el zoom, el pan y los ítems en cola. */
    function refrescarSilenciosoConAviso() {
        var antes = instantaneaDiagrama();
        return cargarContexto(true).then(function () {
            avisarCambios(antes);
        }).catch(function () { /* el tick nunca debe romper la vista */ });
    }

    /* Foto mínima del diagrama para saber qué se movió después de refrescar. */
    function instantaneaDiagrama() {
        var foto = { codigos: {}, estado: {}, reportadas: {} };
        (estado.bombas || []).forEach(function (b) {
            foto.codigos[b.codigo] = true;
            foto.estado[b.codigo] = normalizarEstado(b.estado);
            foto.reportadas[b.codigo] = !!estado.registros[b.codigo];
        });
        return foto;
    }

    function avisarCambios(antes) {
        var nuevos = [];
        var cambiados = [];
        var corregidos = [];
        (estado.bombas || []).forEach(function (b) {
            var previoEstado = antes.estado[b.codigo];
            var ahoraEstado = normalizarEstado(b.estado);
            var antesReportada = antes.reportadas[b.codigo];
            var ahoraReportada = !!estado.registros[b.codigo];
            if (!antes.codigos[b.codigo]) { nuevos.push(b.codigo); return; }
            if (previoEstado && ahoraEstado && previoEstado !== ahoraEstado
                && !estaEnCola(b.codigo)) {
                cambiados.push(b.codigo);
                return;
            }
            if (!antesReportada && ahoraReportada) corregidos.push(b.codigo);
        });

        var total = nuevos.length + cambiados.length + corregidos.length;
        if (!total) return;
        var mensaje;
        if (total === 1) {
            var cod = nuevos[0] || cambiados[0] || corregidos[0];
            mensaje = "Actualizado: cambio detectado en bomba " + cod;
        } else {
            mensaje = "Actualizado: " + total + " cambios en el tajo";
        }
        mostrarToast(mensaje, "info");
    }

    /* El backoff se aplica sobre el intervalo, no dentro del tick: si hay
       dos fallos seguidos se espacian los pings a 3×. */
    function gateProgramar() {
        if (gate.detenido) return;
        if (gate.timer) clearTimeout(gate.timer);
        var espera = TICK_MS * (gate.fallos >= MAX_FALLOS ? 3 : 1);
        gate.timer = setTimeout(function () {
            gateTick().then(gateProgramar).catch(gateProgramar);
        }, espera);
    }

    function arrancarGate() {
        if (gate.timer || gate.detenido) return;
        gateProgramar();
    }

    function detenerGate() {
        if (gate.timer) clearTimeout(gate.timer);
        gate.timer = 0;
    }

    /* Cualquier guardado o encolado con éxito reinicia la referencia: el
       próximo tick no debe interpretar el propio cambio como ajeno. */
    function sincronizarSello() {
        return leerSellos().then(function (s) {
            if (s) { gate.sello = s.huella; gate.fallos = 0; }
        }).catch(function () { /* no crítico */ });
    }

    /* Al volver a primer plano se comprueba de inmediato: la pestaña pudo
       estar oculta mientras otro turno registraba. Se escuchan los dos
       caminos porque `visibilitychange` no dispara en todos los casos (una
       app instalada que vuelve del conmutador de apps a veces solo emite
       `focus`). */
    function enlazarGate() {
        function comprobarYa() {
            if (gate.detenido) return;
            if (navigator.onLine === false) return;
            gate.fallos = 0;
            gateProgramar();
            gateTick();
        }
        document.addEventListener("visibilitychange", function () {
            if (document.visibilityState !== "visible") return;
            comprobarYa();
        });
        window.addEventListener("focus", comprobarYa);
        /* Un 401 deja la compuerta detenida; al recuperar red se reintenta. */
        window.addEventListener("online", function () {
            gate.detenido = false;
            gate.fallos = 0;
            arrancarGate();
        });
    }

    /* Escuchas de red: el indicador cambia al instante y, al volver el Wi-Fi,
       la reconexión se programa sola (permisos + cola), sin recargar. */
    /* ============================================================
       RECONEXIÓN LIMPIA (sin recargar la página)
       ------------------------------------------------------------
       Al volver el Wi-Fi NO se recarga nada: se revalidan permisos y se
       repinta en caliente. Reglas que se respetan:

         · Nunca `location.reload()` por un fallo de red, un 401 o una
           respuesta HTML de login. Eso era lo que sacaba a la tablet al
           login de Microsoft a mitad de la captura.
         · Se espera a que la red se estabilice (DNS/proxy recién
           reconectado) y se reintenta UNA vez si el primer ping falla.
         · Si el fallo es de SESIÓN (401 / HTML de login), se pausa la
           compuerta y se muestra un banner con botón manual «Reconectar»;
           la cola offline y el diagrama quedan intactos.
       ============================================================ */

    var reconexion = { enCurso: false, temporizador: 0 };

    function programarReconexion(demora) {
        if (reconexion.temporizador) clearTimeout(reconexion.temporizador);
        reconexion.temporizador = setTimeout(function () {
            reconexion.temporizador = 0;
            revalidarTrasReconectar(0);
        }, demora == null ? 2500 : demora);
    }

    function revalidarTrasReconectar(intento) {
        var api = window.SPApi;
        if (reconexion.enCurso) return Promise.resolve();
        if (navigator.onLine === false) return Promise.resolve();
        reconexion.enCurso = true;

        /* Se invalida TODO antes de preguntar —incluida la identidad—: si no,
           `usuarioCache` puede seguir siendo el objeto vacío del arranque en
           frío y `getPermisosBombeo()` acabaría buscando a "" en BomUsers. */
        try {
            if (api && typeof api.invalidarTodo === "function") api.invalidarTodo();
            if (api && typeof api.invalidarUsuario === "function") api.invalidarUsuario();
            if (api && typeof api.invalidarPermisos === "function") api.invalidarPermisos();
        } catch (e) { /* la invalidación nunca debe romper */ }

        /* ORDEN ESTRICTO (v14.69)
             1. Confirmar sesión e IDENTIDAD con `/_api/web/currentuser`.
             2. Solo con un LoginName real se consultan permisos y BomUsers.
             3. Solo con `disponible: true` se procesa la cola.
           Reintentos suaves 2 s / 4 s / 6 s si la red recién levantada falla. */
        var comprobar = api && typeof api.getCurrentUser === "function"
            ? Promise.resolve().then(function () { return api.getCurrentUser(); })
                .then(function (u) {
                    var login = String((u && u.LoginName) || "").trim();
                    return { viva: !!login, motivo: login ? "" : "red" };
                })
                .catch(function (error) {
                    var tipo = typeof api.errorTipo === "function" ? api.errorTipo(error) : "red";
                    return { viva: false, motivo: tipo === "sesion" ? "sesion" : "red" };
                })
            : Promise.resolve({ viva: true, motivo: "" });

        return comprobar.then(function (estadoSesion) {
            /* Red aún inestable: reintento suave espaciado. */
            if (!estadoSesion.viva && estadoSesion.motivo === "red") {
                var esperas = [2000, 4000, 6000];
                reconexion.enCurso = false;
                ocultarAvisoSesion();
                pintarConexion();
                if (intento < esperas.length) {
                    programarReconexion(esperas[intento]);
                }
                return null;
            }
            if (!estadoSesion.viva) {
                /* Sesión caída: NO se recarga ni se pide login automático. */
                reconexion.enCurso = false;
                mostrarAvisoSesion();
                detenerGate();
                pintarConexion();
                return null;
            }
            /* Identidad confirmada: revalidar permisos y repintar en caliente. */
            ocultarAvisoSesion();
            return cargarPermisos().then(function () {
                aplicarPermisosEnCaliente();
                pintarConexion();
                gate.detenido = false;
                gate.fallos = 0;
                return cargarContexto(true).catch(function () { });
            }).then(function () {
                reconexion.enCurso = false;
                /* La cola SOLO se procesa con el rol confirmado por el
                   servidor. Si `cargarPermisos` no pudo confirmarlo, se deja
                   intacta para el siguiente intento. */
                if (permisos.disponible === false || permisos.sinVerificar) {
                    console.warn("[Registro diario] Cola en espera: el rol aún no "
                        + "está confirmado por el servidor.");
                    return null;
                }
                if (cola.items.length) {
                    mostrarToast("Conexión restablecida. Enviando registros en cola…", "ok");
                    intentarSincronizacion();
                } else if (leerColaEstados().length) {
                    mostrarToast("Conexión restablecida. Enviando estados en cola…", "ok");
                } else {
                    mostrarToast("Conexión restablecida.", "ok");
                }
                /* Los eventos de estado se envían en cualquier caso: viven en
                   su propia cola y no compiten por la llave única de horas. */
                sincronizarColaEstados().catch(function () { });
                return null;
            });
        }).catch(function () {
            reconexion.enCurso = false;
            if (intento < 3) programarReconexion(3000);
        });
    }

    /* Reaplica la UI con los permisos vigentes sin recargar la página:
       quita el banner temporal de solo lectura si ya no aplica, restaura el
       rol del drawer y rehabilita los controles. */
    function aplicarPermisosEnCaliente() {
        pintarPermisos();
        var banner = document.getElementById("rd-permiso-aviso");
        if (banner && !permisos.soloVista && !permisos.tajoRestringido) {
            banner.hidden = true;
        }
        pintarDiagrama();
        pintarAvance();
    }

    /* Aviso controlado de sesión expirada, con botón MANUAL. Nunca redirige
       solo: el técnico decide cuándo autenticarse y no pierde la cola. */
    function mostrarAvisoSesion() {
        var capa = document.getElementById("rd-sesion-aviso");
        if (!capa) return;
        capa.hidden = false;
        var txt = capa.querySelector("[data-rd-sesion-txt]");
        if (txt) {
            txt.textContent = "Sesión de SharePoint expirada. Toca «Reconectar» "
                + "para iniciar sesión sin perder tu cola local.";
        }
        var btn = capa.querySelector("[data-rd-sesion-btn]");
        if (btn && !btn.__rdEnlazado) {
            btn.__rdEnlazado = true;
            btn.addEventListener("click", function () {
                /* Recarga MANUAL: único punto donde se recarga por sesión, y
                   siempre a petición de la persona. */
                try { window.location.reload(); } catch (e) { /* sin recarga */ }
            });
        }
    }

    function ocultarAvisoSesion() {
        var capa = document.getElementById("rd-sesion-aviso");
        if (capa) capa.hidden = true;
    }

    function enlazarEventosRed() {
        window.addEventListener("online", function () {
            pintarConexion();
            cola.sesionExpirada = false;
            pintarSesion();
            /* Sin recarga y con estabilización. */
            programarReconexion();
        });
        window.addEventListener("offline", function () {
            pintarConexion();
            if (reconexion.temporizador) {
                clearTimeout(reconexion.temporizador);
                reconexion.temporizador = 0;
            }
        });
        /* La tablet puede recuperar la red sin emitir «online» (cambio de
           Wi-Fi a datos, o el evento perdido al bloquear la pantalla). */
        document.addEventListener("visibilitychange", function () {
            if (document.visibilityState !== "visible") return;
            if (navigator.onLine === false) return;
            if (!permisos.sinRed && !permisos.sinVerificar) return;
            programarReconexion(1200);
        });
    }

    /* ============================================================
       BOTÓN DE REFRESCO MANUAL (solo PWA)
       ------------------------------------------------------------
       En la app instalada el técnico no tiene la barra del navegador: si
       quiere forzar una lectura fresca no tiene el botón de recargar. Este
       botón hace exactamente lo mismo pero sin `location.reload()`:
       invalida la caché REST y vuelve a cargar el contexto en modo
       silencioso, conservando tajo, fecha, zoom y pan.

       En el navegador web NO se muestra: la compuerta de 60 s ya refresca
       sola y un botón más solo añadiría ruido.
       ============================================================ */

    /* El botón ↻ se muestra SIEMPRE, también en escritorio: soporte lo usa
       para el refresco manual y para la recarga forzada de 3 s. Antes solo
       aparecía en la PWA instalada y en soporte no había forma de forzarla. */
    function pintarBotonRefresco() {
        var btn = document.getElementById("rd-btn-refrescar");
        if (!btn) return;
        btn.removeAttribute("hidden");
        btn.classList.add("is-visible");
        if (!btn.getAttribute("title")) btn.setAttribute("title", "Actualizar datos");
    }

    function refrescarAhora() {
        var btn = document.getElementById("rd-btn-refrescar");
        if (btn && btn.disabled) return Promise.resolve();
        if (btn) {
            btn.disabled = true;
            btn.classList.add("is-girando");
        }

        /* Sin red no hay nada que leer: se avisa y se mantiene la caché. */
        if (navigator.onLine === false) {
            if (btn) {
                btn.disabled = false;
                btn.classList.remove("is-girando");
            }
            mostrarToast("Sin conexión: mostrando datos en caché.", "aviso");
            return Promise.resolve();
        }

        var api = window.SPApi;

        /* Se invalida TODA la caché REST para que la relectura sea de verdad
           fresca: sin esto `getUltimoEstadoPorBomba` y `getHistoricoForm`
           devolverían exactamente lo mismo. La identidad también se invalida
           para no arrastrar el objeto vacío de un arranque en frío. */
        try {
            if (api && typeof api.invalidarTodo === "function") api.invalidarTodo();
            if (api && typeof api.invalidarUsuario === "function") api.invalidarUsuario();
            if (api && typeof api.invalidarEstados === "function") api.invalidarEstados();
            if (api && typeof api.invalidarFotos === "function") api.invalidarFotos();
        } catch (e) { /* la invalidación es opcional */ }

        /* Primero la cola (si hay algo pendiente) y después la lectura, para
           que el refresco ya incluya lo recién confirmado. */
        var habiaCola = cola.items.length > 0;
        var tarea = Promise.resolve();
        if (habiaCola) tarea = sincronizarCola().catch(function () { });

        return tarea.then(function () {
            return cargarContexto(true);
        }).then(function () {
            /* La compuerta debe partir del sello nuevo: si no, el próximo
               tick vería "cambio" en su propio refresco y repetiría. */
            return sincronizarSello();
        }).then(function () {
            /* El diagrama ya está repintado con el estado nuevo cuando este
               mensaje aparece: una sola acción basta, sin segundo refresco.
               Si la cola ya avisó «Sincronizado», no se duplica el mensaje. */
            pintarDiagrama();
            pintarAvance();
            pintarCola();
            if (!habiaCola) mostrarToast("Datos actualizados.", "ok");
        }).catch(function (error) {
            console.warn("[Registro diario] Refresco manual fallido: "
                + ((error && error.message) || error));
            mostrarToast("No se pudo actualizar. Se muestran los datos guardados.", "aviso");
        }).then(function () {
            if (btn) {
                btn.disabled = false;
                btn.classList.remove("is-girando");
            }
        });
    }

    /* ============================================================
       RECARGA FORZADA (Ctrl+F5 simulado) — mantener 3 s el botón ↻
       ------------------------------------------------------------
       Toque corto → `refrescarAhora()` (sincroniza cola + relee + repinta).
       Mantener 3 s → recarga dura controlada:
         · Sin conexión: avisa y NO recarga (no se pierde la pantalla).
         · Nunca borra `rd_cola_offline_v1`, `rd_usuario_v1` ni `rd_rol_v1`.
         · Borra las cachés del Service Worker, pide `registration.update()`,
           limpia los cachés en memoria de SPApi y recarga desde la red con
           un parámetro `_reload` que se limpia con `history.replaceState`.
       ============================================================ */

    var MS_RECARGA_FORZADA = 3000;
    /* Un toque de hasta 900 ms cuenta como toque corto (refresco rápido). */
    var MS_TOQUE_CORTO = 900;
    var mantener = { timer: 0, inicio: 0, activo: false, disparado: false, pista: 0, ultimoToque: 0 };

    function cancelarMantener() {
        if (mantener.timer) clearTimeout(mantener.timer);
        if (mantener.pista) clearTimeout(mantener.pista);
        mantener.timer = 0;
        mantener.pista = 0;
        mantener.activo = false;
        var btn = document.getElementById("rd-btn-refrescar");
        if (btn) {
            btn.classList.remove("is-cargando-largo");
            btn.style.removeProperty("--rd-progreso");
        }
    }

    function recargaForzada() {
        if (mantener.disparado) return;
        mantener.disparado = true;

        if (navigator.onLine === false) {
            cancelarMantener();
            mostrarToast("Sin conexión: la recarga forzada necesita red para "
                + "descargar archivos nuevos. No se recargó para no perder la vista.",
                "aviso");
            setTimeout(function () { mantener.disparado = false; }, 1200);
            return;
        }

        var api = window.SPApi;
        try {
            if (api && typeof api.invalidarTodo === "function") api.invalidarTodo();
        } catch (e) { /* opcional */ }

        /* Cachés del Service Worker. NUNCA se toca localStorage. */
        var limpieza = Promise.resolve();
        try {
            if (window.caches && typeof window.caches.keys === "function") {
                limpieza = window.caches.keys().then(function (nombres) {
                    return Promise.all(nombres.map(function (n) {
                        return window.caches.delete(n).catch(function () { return false; });
                    }));
                }).catch(function () { return null; });
            }
        } catch (e) { /* sin Cache API se sigue igual */ }

        limpieza.then(function () {
            return navigator.serviceWorker && navigator.serviceWorker.getRegistration
                ? navigator.serviceWorker.getRegistration().then(function (reg) {
                    return reg && reg.update ? reg.update().catch(function () { }) : null;
                }).catch(function () { return null; })
                : null;
        }).then(function () {
            /* Se conservan ruta y parámetros; solo se añade `_reload`. */
            try {
                var u = new URL(window.location.href);
                u.searchParams.set("_reload", String(Date.now()));
                window.location.replace(u.toString());
            } catch (e) {
                window.location.reload();
            }
        });
    }

    /* Al arrancar, si la URL trae `_reload`, se limpia para que recargar
       normalmente no arrastre el parámetro. */
    function limpiarParametroRecarga() {
        try {
            var u = new URL(window.location.href);
            if (!u.searchParams.has("_reload")) return;
            u.searchParams.delete("_reload");
            window.history.replaceState({}, document.title, u.toString());
        } catch (e) { /* sin URL/history no pasa nada */ }
    }

    function pulsarRefresco(btn) {
        if (mantener.disparado) return;
        mantener.activo = true;
        mantener.inicio = Date.now();
        btn.classList.add("is-cargando-largo");
        btn.style.setProperty("--rd-progreso", "0%");

        /* La pista de «mantén 3 s» no se lanza al instante: en un toque corto
           normal (el caso habitual) aparecería un aviso innecesario. Se lanza
           a los 600 ms, cuando ya se nota que el usuario está sosteniendo. */
        mantener.pista = setTimeout(function () {
            if (!mantener.activo) return;
            mostrarToast("Mantén 3 s para recarga forzada (Ctrl+F5)…", "aviso");
        }, 600);

        /* Progreso visual: se actualiza cada 60 ms para que el anillo llene. */
        var paso = setInterval(function () {
            if (!mantener.activo) { clearInterval(paso); return; }
            var pct = Math.min(100, ((Date.now() - mantener.inicio) / MS_RECARGA_FORZADA) * 100);
            btn.style.setProperty("--rd-progreso", pct.toFixed(1) + "%");
        }, 60);
        btn.__rdPaso = paso;

        mantener.timer = setTimeout(function () {
            clearInterval(paso);
            btn.__rdPaso = 0;
            mantener.activo = false;
            btn.style.removeProperty("--rd-progreso");
            btn.classList.remove("is-cargando-largo");
            recargaForzada();
        }, MS_RECARGA_FORZADA);
    }

    function soltarRefresco(btn, cancelado) {
        if (btn && btn.__rdPaso) { clearInterval(btn.__rdPaso); btn.__rdPaso = 0; }
        var transcurrido = mantener.activo ? (Date.now() - mantener.inicio) : 0;
        var estabaActivo = mantener.activo;
        var cumplido = estabaActivo && transcurrido >= MS_RECARGA_FORZADA - 40;
        mantener.activo = false;
        if (mantener.timer) clearTimeout(mantener.timer);
        if (mantener.pista) clearTimeout(mantener.pista);
        mantener.timer = 0;
        mantener.pista = 0;
        if (btn) {
            btn.classList.remove("is-cargando-largo");
            btn.style.removeProperty("--rd-progreso");
        }
        if (mantener.disparado) return;

        /* Soltó antes de los 3 s: se cancela la recarga forzada. Solo un toque
           realmente corto (< 900 ms) ejecuta el refresco rápido; una pulsación
           media se interpreta como «me arrepentí» y no hace nada, para no
           disparar acciones que el usuario no quería.

           El refresco se lanza aquí y no en `click` porque `preventDefault()`
           en `pointerdown` suprime los eventos de compatibilidad —incluido
           `click`— en los navegadores táctiles. */
        if (cumplido) { recargaForzada(); return; }
        if (!estabaActivo) return;
        /* Cualquier pulsación gestionada por puntero marca el sello: el
           `click` de compatibilidad que algunos navegadores emiten después
           debe ignorarse, o un toque medio cancelado acabaría refrescando
           igual sin que el usuario lo pidiera. */
        mantener.ultimoToque = Date.now();
        if (cancelado) return;
        if (transcurrido > MS_TOQUE_CORTO) return;
        refrescarAhora();
    }

    function enlazarRefresco() {
        var btn = document.getElementById("rd-btn-refrescar");
        pintarBotonRefresco();

        /* Cerrar el toast a mano: la confirmación no debe quedar pegada si el
           usuario quiere seguir trabajando. */
        var cerrarToastBtn = document.querySelector("[data-rd-toast-cerrar]");
        if (cerrarToastBtn && !cerrarToastBtn.__rdEnlazado) {
            cerrarToastBtn.__rdEnlazado = true;
            cerrarToastBtn.addEventListener("click", function (ev) {
                ev.preventDefault();
                cerrarToast();
            });
        }

        if (!btn || btn.__refresco) return;
        btn.__refresco = true;

        /* Pulsación larga (táctil y ratón) con Pointer Events: cubre dedo,
           lápiz y mouse con el mismo código y evita el menú contextual. */
        btn.addEventListener("pointerdown", function (ev) {
            if (ev.button != null && ev.button !== 0) return;
            ev.preventDefault();
            try { btn.setPointerCapture(ev.pointerId); } catch (e) { /* opcional */ }
            pulsarRefresco(btn);
        });
        btn.addEventListener("pointerup", function (ev) {
            ev.preventDefault();
            soltarRefresco(btn, false);
        });
        btn.addEventListener("pointerleave", function () { soltarRefresco(btn, true); });
        btn.addEventListener("pointercancel", function () { soltarRefresco(btn, true); });
        btn.addEventListener("contextmenu", function (ev) { ev.preventDefault(); });

        /* Respaldo por teclado (Enter/Espacio) y para navegadores sin Pointer
           Events. Se ignora si el puntero ya lanzó el refresco hace un
           instante: si no, el ratón dispararía dos veces la misma acción. */
        btn.addEventListener("click", function (ev) {
            ev.preventDefault();
            if (mantener.disparado) return;
            if (mantener.activo) return;      // lo gestiona pointerup
            if (Date.now() - (mantener.ultimoToque || 0) < 800) return;
            refrescarAhora();
        });
        /* Si el navegador cambia a standalone con la app ya abierta (raro,
           pero ocurre al instalar desde el propio menú), el botón aparece. */
        try {
            var mq = window.matchMedia("(display-mode: standalone)");
            if (mq && typeof mq.addEventListener === "function") {
                mq.addEventListener("change", pintarBotonRefresco);
            }
        } catch (e) { /* sin matchMedia no pasa nada */ }
    }

    /* ============================================================
       PIE DE DIAGNÓSTICO DEL DRAWER
       ------------------------------------------------------------
       Muestra la versión activa (leída del propio `?v=` del script, así
       nunca miente) y la hora del último chequeo real de la compuerta.
       En una tablet física es la forma más rápida de confirmar que bajó la
       versión nueva y que el ciclo está corriendo.
       ============================================================ */

    function versionActiva() {
        try {
            var s = document.querySelector('script[src*="registro-diario.js"]');
            var m = s && /[?&]v=([0-9][0-9.]*)/.exec(s.getAttribute("src") || "");
            if (m) return "v" + m[1].replace(/\.$/, "");
        } catch (e) { /* sin pista de versión */ }
        return "v—";
    }

    function pintarVersion() {
        var el = document.querySelector("[data-rd-version]");
        if (el) el.textContent = versionActiva();
    }

    function dosDigitos(n) {
        return (n < 10 ? "0" : "") + n;
    }

    function pintarUltimoChequeo() {
        var el = document.querySelector("[data-rd-chequeo]");
        if (!el) return;
        el.classList.remove("is-fresco", "is-viejo", "is-detenido");
        if (!gate.ultimoChequeo) {
            el.textContent = gate.detenido ? "Verificación detenida" : "Sin verificar";
            if (gate.detenido) el.classList.add("is-detenido");
            return;
        }
        var d = new Date(gate.ultimoChequeo);
        el.textContent = "Última verificación: " + dosDigitos(d.getHours()) + ":"
            + dosDigitos(d.getMinutes()) + ":" + dosDigitos(d.getSeconds());
        var edad = Date.now() - gate.ultimoChequeo;
        el.classList.add(edad > TICK_MS * 3 ? "is-viejo" : "is-fresco");
    }

    /* ============================================================
       PWA — Registro diario de bombeo
       ------------------------------------------------------------
       Todo aislado a esta vista. El service worker vive en pages/ y su
       scope es ./pages/, de modo que no puede interceptar Inicio.aspx,
       Bombeo.aspx ni ninguna otra página de la Intranet.

       Los fallos son silenciosos a propósito: si la política del tenant
       bloquea el registro del service worker (MIME de SiteAssets), la
       vista debe seguir funcionando exactamente igual y sin ruido en
       consola.

       La instalación se ofrece con un modal inferior (solo en navegador
       web). En modo app instalada NO aparece nunca.
       ============================================================ */

    var pwa = {
        eventoInstalacion: null,
        registrado: false
    };

    var CLAVE_NO_INSTALAR = "rd_no_instalar_sesion";

    /* iPad moderno se reporta como MacIntel con pantalla táctil. */
    function esIOS() {
        var ua = navigator.userAgent || "";
        if (/iPad|iPhone|iPod/.test(ua)) return true;
        return navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1;
    }

    function estaInstalada() {
        if (window.navigator.standalone === true) return true;
        try {
            return window.matchMedia("(display-mode: standalone)").matches
                || window.matchMedia("(display-mode: minimal-ui)").matches;
        } catch (e) {
            return false;
        }
    }

    /* "Ahora no" se recuerda solo durante ESTA sesión del navegador: al
       volver a abrir la app el técnico ve de nuevo la invitación. La opción
       queda disponible en el menú lateral. */
    function descartadoEnSesion() {
        try { return window.sessionStorage.getItem(CLAVE_NO_INSTALAR) === "1"; }
        catch (e) { return false; }
    }
    function marcarDescartado() {
        try { window.sessionStorage.setItem(CLAVE_NO_INSTALAR, "1"); } catch (e) { }
    }

    function mostrarModalInstalar(mostrar) {
        var m = document.getElementById("rd-instalar-modal");
        if (!m) return;
        // Refuerzo: en modo app nunca se muestra, aunque llegue un evento.
        m.hidden = !mostrar || estaInstalada();
    }

    /* La opción del menú lateral solo aparece si la app NO está instalada. */
    function mostrarInstalarEnDrawer(mostrar) {
        var sec = document.getElementById("rd-drawer-instalar-sec");
        if (!sec) return;
        sec.hidden = !mostrar || estaInstalada();
    }

    function registrarServiceWorker() {
        if (!("serviceWorker" in navigator)) return;
        // El registro solo tiene sentido por http(s): en file:// falla.
        if (!/^https?:/i.test(location.protocol)) return;

        var ruta;
        try {
            ruta = new URL("./sw-registro-diario.js", location.href).href;
        } catch (e) {
            return;
        }

        try {
            navigator.serviceWorker.register(ruta, {
                scope: "./",
                // SharePoint cachea .js con fuerza: se evita que el navegador
                // reutilice una version vieja del service worker.
                updateViaCache: "none"
            })
                .then(function () {
                    pwa.registrado = true;
                })
                .catch(function (error) {
                    // Bloqueo corporativo habitual: MIME no válido para JS en
                    // SiteAssets, o política del tenant. No es un fallo de la
                    // vista: la app sigue funcionando sin service worker.
                    if (window.console && console.info) {
                        console.info("[Registro diario] Service worker no registrado ("
                            + (error && error.message) + "). La vista funciona igual.");
                    }
                });
        } catch (e) {
            /* Registro síncrono bloqueado: se ignora. */
        }
    }

    /* Diálogo breve para iPad/iPhone: Safari no dispara beforeinstallprompt. */
    function dialogoInstalacionIOS() {
        var html = ""
            + "<div style=\"text-align:left;font-family:'Segoe UI',Arial,sans-serif;"
            + "font-size:.88rem;line-height:1.55;color:#101C26\">"
            + "<p style=\"margin:0 0 10px\">Para instalar esta vista como app:</p>"
            + "<ol style=\"margin:0 0 10px 18px;padding:0\">"
            + "<li>Toca el botón <strong>Compartir</strong> del navegador "
            + "(el cuadro con la flecha hacia arriba).</li>"
            + "<li>Desliza y selecciona <strong>«Agregar a pantalla de inicio»</strong>.</li>"
            + "<li>Confirma con <strong>Agregar</strong>.</li>"
            + "</ol>"
            + "<p style=\"margin:0;color:#5d6f7d;font-size:.8rem\">"
            + "Se abrirá a pantalla completa, como una app.</p>"
            + "</div>";

        if (window.Swal && typeof window.Swal.fire === "function") {
            window.Swal.fire({
                title: "Instalar Bombeo RD",
                html: html,
                icon: "info",
                confirmButtonText: "Entendido",
                confirmButtonColor: "#00AFAA",
                width: 420
            });
            return;
        }
        window.alert("Para instalar: toca Compartir y elige «Agregar a pantalla de inicio».");
    }

    function iniciarPwa() {
        registrarServiceWorker();

        var modal = document.getElementById("rd-instalar-modal");
        if (!modal) return;

        // Ya instalada: ni modal ni opción en el menú. Punto.
        if (estaInstalada()) {
            mostrarModalInstalar(false);
            mostrarInstalarEnDrawer(false);
            return;
        }

        var btnSi = modal.querySelector("[data-rd-instalar-si]");
        var btnNo = modal.querySelector("[data-rd-instalar-no]");

        function ofrecerInstalacion() {
            if (estaInstalada()) return;
            if (descartadoEnSesion()) return;
            mostrarModalInstalar(true);
        }

        function instalar() {
            if (pwa.eventoInstalacion) {
                var evento = pwa.eventoInstalacion;
                pwa.eventoInstalacion = null;
                mostrarModalInstalar(false);
                try {
                    evento.prompt();
                    if (evento.userChoice && typeof evento.userChoice.then === "function") {
                        evento.userChoice.then(function (eleccion) {
                            if (eleccion && eleccion.outcome === "accepted") {
                                mostrarModalInstalar(false);
                                mostrarInstalarEnDrawer(false);
                            }
                        });
                    }
                } catch (e) {
                    dialogoInstalacionIOS();
                }
                return;
            }
            // iOS/iPadOS: Safari no tiene prompt programático.
            dialogoInstalacionIOS();
        }

        if (btnSi) btnSi.addEventListener("click", instalar);
        if (btnNo) {
            btnNo.addEventListener("click", function () {
                marcarDescartado();
                mostrarModalInstalar(false);
            });
        }

        // Chrome / Edge (Android, tabletas Windows, PC)
        window.addEventListener("beforeinstallprompt", function (evento) {
            evento.preventDefault();
            pwa.eventoInstalacion = evento;
            mostrarInstalarEnDrawer(true);
            ofrecerInstalacion();
        });

        window.addEventListener("appinstalled", function () {
            pwa.eventoInstalacion = null;
            mostrarModalInstalar(false);
            mostrarInstalarEnDrawer(false);
        });

        // Safari iPad/iPhone: no hay beforeinstallprompt.
        if (esIOS()) {
            mostrarInstalarEnDrawer(true);
            setTimeout(ofrecerInstalacion, 1500);
        }

        // El botón del menú lateral usa la misma lógica de instalación.
        var btnDrawer = document.getElementById("rd-btn-instalar");
        if (btnDrawer) {
            btnDrawer.addEventListener("click", function () {
                cerrarDrawer();
                instalar();
            });
        }
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", arrancar);
    } else {
        arrancar();
    }

    /* API mínima para depuración en consola. No se usa desde otras páginas. */
    window.RegistroDiario = {
        estado: function () { return estado; },
        recargar: function () { return cargarContexto(); },
        validar: function () { return validar($("[data-rd-form]")); },
        pwa: function () { return pwa; },
        esInstalada: estaInstalada,
        cola: function () { return cola; },
        sincronizar: sincronizarCola,
        encolar: encolarRegistro,
        /* Turnos de 12 h: cálculo vigente y utilidades, para depuración. */
        turnoActual: turnoActual,
        normalizarTurno: normalizarTurno,
        etiquetaTurno: etiquetaTurno,
        cambiarTurno: function (t) {
            var n = normalizarTurno(t);
            if (!n || n === normalizarTurno(estado.turno)) return false;
            estado.turno = n;
            pintarTurno();
            cargarContexto();
            return true;
        },
        /* Permisos resueltos (Fase 4). Describe qué puede hacer el usuario
           AHORA: soloVista, rol, tajos permitidos y el motivo. */
        permisos: function () {
            return {
                cargado: permisos.cargado,
                soloVista: permisos.soloVista,
                motivo: permisos.motivo,
                detalle: permisos.detalle,
                rol: permisos.rol,
                tajos: permisos.tajos,
                tajoRestringido: permisos.tajoRestringido,
                registrar: permisos.registrar,
                editarExistentes: permisos.editarExistentes,
                puedeEscribir: puedeEscribirAhora(),
                origen: permisos.origen
            };
        },
        /* Fuerza una relectura del rol (útil en pruebas y tras cambiar la
           fila de BomUsers). */
        recargarPermisos: cargarPermisos,
        /* Toast propio de la vista, para que el panel de administración use
           exactamente el mismo aviso y no un duplicado. */
        toast: mostrarToast
    };
})();

