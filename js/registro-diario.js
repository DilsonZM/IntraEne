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
        /* Código de bomba → `Nivel` de BomEstaciones. Se llena al arrancar; el
           pintado es síncrono y no puede esperar a SharePoint. */
        nivelesPorBomba: Object.create(null),
        /* Código de bomba → `Accionamiento` (Eléctrica / Diésel) de
           BomEstaciones. Se llena al arrancar; sin dato la ficha dice «Sin
           definir» y la celda no pinta etiqueta. */
        accionamientoPorBomba: Object.create(null),
        /* Código de bomba → { tipo, etiqueta, clave } del maestro `BomActivos`.
           `tipoMotorEstado` distingue "", cargando, listo y error: un fallo de
           lectura NO se puede presentar como «sin motor identificado». */
        tipoMotorPorBomba: Object.create(null),
        tipoMotorEstado: "",
        definiciones: [],         // CONFIG.lineasCompletas del tajo
        lineas: [],               // líneas resueltas con sus equipos
        bombas: [],               // bombas únicas del tajo
        registros: {},            // bomba → fila existente de la fecha
        estadosPorBomba: {},      // bomba → { estado, fecha, idEnvio, itemId }
        /* Reportes de ESTADO en vivo hechos desde esta tablet en la fecha
           operativa. Es un mapa APARTE de `registros` a propósito:
           `registros` es exclusivo de los cierres de horas de
           `BomRegistrosForm`. Mezclarlos hacía que el modal de horas creyera
           que «ya existe un registro del turno» y bloqueara al Técnico con un
           registro fantasma. */
        reportesEstado: {},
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
        nativo: null,
        /* Permiso EFECTIVO del rol para habilitar una bomba pendiente de
           comisionamiento. Se resuelve desde
           `BomRoles.PuedeCambiarEstadoEnProceso` en la capa REST y se aplana
           aquí porque el resto de la vista no conoce `rolDetalle`. */
        cambiarEstadoEnProceso: false,
        /* Permiso EFECTIVO del rol para montaje/desmontaje (BomRoles.
           PuedeGestionarMontajeYDesmontaje). Independiente del anterior. */
        puedeGestionarMontajeYDesmontaje: false
    };

    /* Un tajo concreto está permitido si no hay lista, o si está incluida.
       Se compara con `normalizarClaveTajo` para tolerar alias y tildes. */
    function tajoPermitido(tajo) {
        if (!permisos.tajos.length) return true;
        return permisos.tajos.some(function (t) { return mismoTajoLista(t, tajo); });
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
                cambiarEstadoEnProceso: p.cambiarEstadoEnProceso === true,
                puedeGestionarMontajeYDesmontaje: p.puedeGestionarMontajeYDesmontaje === true,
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
                /* El permiso de comisionamiento SÍ se cachea: es del rol, no
                   del estado de la red, y sin él un supervisor no podría
                   habilitar una bomba durante un corte. La escritura real
                   sigue exigiendo conexión. */
                permisos.cambiarEstadoEnProceso = cache.cambiarEstadoEnProceso === true;
                permisos.puedeGestionarMontajeYDesmontaje = cache.puedeGestionarMontajeYDesmontaje === true;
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
                /* `dato` = SharePoint respondió con un rechazo del servidor
                   (HTTP 4xx/5xx). No es «sin conexión» ni «sesión expirada»:
                   el mensaje lo dice tal cual. */
                permisos.motivo = fallo === "red" ? "sin-red-sin-cache"
                    : (fallo === "dato" ? "error-servidor" : "sesion-expirada");
                permisos.detalle = fallo === "red"
                    ? "Sin conexión y sin permisos guardados en esta tablet. "
                        + "Conéctate a la red para verificar tu rol."
                    : (fallo === "dato"
                        ? "SharePoint rechazó la consulta de permisos (error del servidor). "
                            + "Reintenta en unos segundos o avisa al administrador."
                        : "Sesión de SharePoint expirada. Toca «Reconectar» para iniciar sesión sin perder tu cola local.");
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
            permisos.cambiarEstadoEnProceso = p.cambiarEstadoEnProceso === true;
            permisos.puedeGestionarMontajeYDesmontaje = p.puedeGestionarMontajeYDesmontaje === true;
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

        /* Un perfil que aún no puede escribir no debe recibir el menú de
           montaje/desmontaje aunque el rol tenga la bandera. */
        permisos.montajeHabilitado = permisos.cargado === true && !permisos.soloVista
            && permisos.puedeGestionarMontajeYDesmontaje === true
            && permisos.escrituraGlobal !== false && permisos.tajoRestringido !== true
            && moduloMontajeActivoAhora();
        pintarPermisos();
        if (typeof reflejarMontajeAcciones === "function") {
            try { reflejarMontajeAcciones(); } catch (e) { /* noop */ }
        }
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
        if (!escrituraPermitidaPorTurno()) return false;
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
        /* Chip del rol REAL en el drawer. Antes la cabecera decía «Técnico»
           fijo para todos; ahora el único texto de rol es este chip, que
           sale de `permisos.rol` resuelto contra BomUsers/BomRoles. */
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
                fallo: tipo === "sesion" ? "sesion" : (tipo === "dato" ? "dato" : "red"),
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

    /* ---------- Catálogo de motivos (BomCod, v15.70) ----------
       FUENTE OFICIAL: la lista `BomCod` de SharePoint, leída por
       `SPApi.getCatalogoCodigos()`. Aquí solo se CONSULTA la caché ya
       normalizada: estas funciones son síncronas porque las usan los
       pintados, que no pueden esperar una promesa.

       `CONFIG.historico.codigosMotivo` queda únicamente como respaldo de
       lectura dentro de `SPApi.descripcionMotivo()` mientras el catálogo
       todavía no ha llegado. No se mantiene un segundo catálogo activo. */
    function catalogoCodigos() {
        var api = window.SPApi;
        if (api && typeof api.codigosSeleccionables === "function") {
            /* Sin estado se devuelve el catálogo completo, que es lo que
               necesitan los consumidores que solo quieren listar códigos. */
            var todos = [];
            ["down", "standby"].forEach(function (k) {
                api.codigosSeleccionables(k).forEach(function (c) {
                    if (!todos.some(function (x) { return x.codigo === c.codigo; })) {
                        todos.push({ codigo: c.codigo, texto: c.descripcion });
                    }
                });
            });
            if (todos.length) {
                todos.sort(function (a, b) {
                    return String(a.codigo).localeCompare(String(b.codigo), "es", { numeric: true });
                });
                return todos;
            }
        }
        /* Respaldo mientras no hay catálogo: la tabla de la configuración. */
        var cfg = (window.CONFIG && CONFIG.historico && CONFIG.historico.codigosMotivo) || {};
        return Object.keys(cfg).map(function (k) {
            return { codigo: String(k), texto: cfg[k] };
        }).sort(function (a, b) { return Number(a.codigo) - Number(b.codigo); });
    }

    /* Códigos SELECCIONABLES para un estado ('Down' | 'Standby').
       Solo activos y del tipo correspondiente (o Ambos), con el formato
       «Código · Descripción» que se pinta en el `<option>`.

       RESPALDO: sin `BomCod` disponible (lista aún inexistente, primer arranque
       sin red), `SPApi.codigosSeleccionables()` ya devuelve la tabla de
       `CONFIG` separada por estado. Aquí queda un respaldo propio —también
       separado por estado— solo por si la capa REST no estuviera cargada.

       IMPORTANTE: nunca se ofrece la tabla completa sin filtrar. Mezclar los
       códigos de Down con los de Standby hacía que el técnico pudiera reportar
       un motivo que no corresponde al estado. */
    function codigosParaEstado(estadoVisible) {
        var api = window.SPApi;
        var clave = normalizarEstado(estadoVisible);
        var salida = [];
        if (api && typeof api.codigosSeleccionables === "function") {
            salida = api.codigosSeleccionables(clave).map(function (c) {
                return {
                    codigo: c.codigo,
                    texto: c.descripcion,
                    etiqueta: c.codigo + " · " + (c.descripcion || "")
                };
            });
        }
        if (salida.length) return salida;

        /* Respaldos propios: la tabla de configuración, filtrada por estado. */
        var h = (window.CONFIG && CONFIG.historico) || {};
        var cfg = h.codigosMotivo || {};
        var tipos = h.codigosPorTipo || null;
        var claves;
        if (tipos) {
            var permitidos = (Array.isArray(tipos[clave]) ? tipos[clave] : [])
                .concat(Array.isArray(tipos.ambos) ? tipos.ambos : []);
            claves = Object.keys(cfg).filter(function (k) {
                return permitidos.indexOf(k) !== -1;
            });
        } else {
            /* Configuración sin clasificación: se ofrece todo, como antes. */
            claves = Object.keys(cfg);
        }
        return claves.map(function (k) {
            return {
                codigo: String(k),
                texto: cfg[k],
                etiqueta: k + " · " + cfg[k]
            };
        });
    }

    /* Busca un código en el catálogo COMPLETO (incluye inactivos). */
    function codigoDelCatalogo(codigo) {
        var api = window.SPApi;
        if (!api || typeof api.codigoEnCatalogo !== "function") return null;
        return api.codigoEnCatalogo(codigo);
    }

    function descripcionCodigo(codigo) {
        var api = window.SPApi;
        if (api && typeof api.descripcionMotivo === "function") {
            return api.descripcionMotivo(codigo);
        }
        var cfg = (window.CONFIG && CONFIG.historico && CONFIG.historico.codigosMotivo) || {};
        return cfg[String(codigo || "").trim()] || "";
    }

    /* Estado de la caché del catálogo, para poder avisar en la interfaz:
       «catálogo local», «sin catálogo», etc. */
    function estadoCatalogo() {
        var api = window.SPApi;
        if (api && typeof api.estadoCatalogoCodigos === "function") {
            return api.estadoCatalogoCodigos();
        }
        return { cargado: false, origen: "", cuando: "", total: 0, respaldo: false };
    }

    /* Arranque del catálogo de motivos. Idempotente: si ya está cargado no
       vuelve a pedir nada. Deja el catálogo listo antes de que el técnico
       abra un modal. */
    function cargarCatalogoInicial() {
        var api = window.SPApi;
        if (!api || typeof api.getCatalogoCodigos !== "function") return;
        api.getCatalogoCodigos(false).then(function (cat) {
            if (!cat || !cat.cargado) {
                console.warn("[Codigos] Sin catálogo de motivos disponible "
                    + "(ni SharePoint ni copia local).");
            }
        }).catch(function () { /* nunca rompe el arranque */ });
    }

    /* Aviso cuando no hay NINGÚN catálogo ni respaldo: sin motivos no se puede
       reportar Standby ni Down, así que se dice claro en lugar de dejar un
       desplegable vacío sin explicación. */
    function avisarCatalogoVacio() {
        var est = estadoCatalogo();
        if (est && (est.cargado && est.total > 0 || est.respaldo)) return false;
        mostrarToast("Los motivos no están disponibles: no se ha descargado el "
            + "catálogo de códigos y no hay copia local. Conéctate a la red "
            + "corporativa para cargarlo.", "error");
        return true;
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
                /* Condición administrativa de la fila de BomEstaciones. `en
                   proceso` = pendiente de comisionamiento. Se propaga aparte
                   porque `estado` de la estación es el operativo y la app los
                   confunde si solo viaja uno. */
                estadoEstacion: f.estado || "",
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

    /* Claves de bomba VÁLIDAS de una fila de BomEstaciones.
       `Title` es el código real; `Equipo` lo repite con prefijo en algunas
       filas, pero en otras trae basura de carga manual (`"1"`, `"2"`,
       `"Bomba EWP 110"`, `"B1"`). Antes se indexaba por `Equipo` primero, así
       que esas filas quedaban invisibles: la bomba 5000110 aparecía en la
       matriz por su recorrido, pero su nivel no se encontraba aquí y la ficha
       decía «Nivel no configurado».

       Ahora se aceptan SOLO claves con forma de código de bomba:
       `\d{7}(-\d+)?` o `BOM-\d+`. Se devuelven sin duplicados y `Title`
       siempre primero, porque es la fuente más fiable. */
    function clavesDeFilaEstacion(f) {
        if (!f) return [];
        var out = [];
        var vistos = Object.create(null);
        var agregar = function (crudo) {
            var s = String(crudo == null ? "" : crudo).trim();
            if (!s) return;
            var cand = [s, codigoNumerico(s)];
            for (var i = 0; i < cand.length; i++) {
                var c = String(cand[i] || "").trim();
                if (!c || vistos[c]) continue;
                if (!/^\d{7}(-\d+)?$/.test(c) && !/^BOM-\d+$/i.test(c)) continue;
                vistos[c] = 1;
                out.push(c);
            }
        };
        /* v16.31 (montaje): si la fila ya trae `BombaInstalada`, ese campo
           manda. Un valor vacío explícito significa POSICIÓN VACANTE y no se
           rellena con Title (que conserva el código anterior tras desmontar). */
        var migrada = !!String(f.ClavePosicion || "").trim();
        if (Object.prototype.hasOwnProperty.call(f, "BombaInstalada") && migrada) {
            var instalada = String(f.BombaInstalada || "").trim();
            if (!instalada) return out;
            agregar(instalada);
            return out;
        }
        agregar(f.Title);
        agregar(f.Equipo);
        return out;
    }

    /* ---------- Resolucion de POSICION REAL (v16.35) ----------
       El diagrama identifica una bomba por codigo; la posicion fisica es la
       fila de BomEstaciones. La clave estable es ClavePosicion (migrada) o,
       si aun no se ha migrado, POS-<Id> SOLO para lectura. Para movimientos
       se exige ClavePosicion real (migracion completada). */
    function clavePosicionDeFilaEstacion(f) {
        if (!f) return "";
        var c = String(f.ClavePosicion || "").trim();
        if (c) return c;
        return f.Id != null ? ("POS-" + f.Id) : "";
    }
    function filaEstacionMigrada(f) {
        return !!(f && String(f.ClavePosicion || "").trim());
    }
    function bombaDeFilaEstacion(f) {
        if (!f) return "";
        if (filaEstacionMigrada(f)) return String(f.BombaInstalada == null ? "" : f.BombaInstalada).trim();
        return String(f.Title || f.Equipo || "").trim();
    }
    function estacionesBombeoFilas() { return estacionesBombeoCache || []; }
    function filasEstacionPorBomba(codigo) {
        var cod = codigoNumerico(codigo);
        if (!cod) return [];
        return estacionesBombeoFilas().filter(function (f) {
            var b = codigoNumerico(bombaDeFilaEstacion(f));
            return b === cod;
        });
    }
    /* Resuelve la posicion real de una bomba del diagrama.
       Prioridad:
         1) ClavePosicion estable que traiga el equipo del modelo (`b.posicionClave`).
         2) Fila migrada cuya BombaInstalada coincide con el codigo.
         3) Fila legacy cuyo Title/Equipo coincide (solo lectura; no habilitada
            para movimientos porque no tiene ClavePosicion).
       Si hay mas de una fila candidata (p.ej. 5000228 en CRS y RETENCION)
       devuelve `{ambigua:true, candidatas}` sin elegir a ciegas: la
       seleccion exige tajo/linea/nivel del diagrama. */
    function resolverPosicionEstacion(b) {
        if (!b) return { ok: false, motivo: "Bomba no indicada." };
        var cod = codigoNumerico(b.codigo);
        var filas = estacionesBombeoFilas();
        var clave = String(b.posicionClave || "").trim();
        if (clave) {
            var porClave = filas.filter(function (f) { return clavePosicionDeFilaEstacion(f) === clave; })[0];
            if (porClave) return { ok: true, fila: porClave, migrada: filaEstacionMigrada(porClave) };
        }
        var cands = filasEstacionPorBomba(cod);
        if (!cands.length) {
            return { ok: false, motivo: "No hay fila en BomEstaciones para la bomba " + cod + "." };
        }
        if (cands.length > 1) {
            var tajo = claveTajoLista(estado.tajo || "");
            var linea = String(b.lineaTramo || "").trim().toUpperCase();
            var nivel = String(b.nivel || "").trim().toUpperCase();
            var porContexto = cands.filter(function (f) {
                var ft = claveTajoLista(f.Tajo || "");
                var fl = String(f.LineaId || "").trim().toUpperCase();
                var fn = String(f.Nivel == null ? "" : f.Nivel).trim().toUpperCase();
                if (tajo && ft && ft !== tajo) return false;
                if (linea && fl && fl !== linea) return false;
                if (nivel && fn && fn !== nivel) return false;
                return true;
            });
            if (porContexto.length === 1) return { ok: true, fila: porContexto[0], migrada: filaEstacionMigrada(porContexto[0]) };
            return { ok: false, ambigua: true, candidatas: cands,
                motivo: "La bomba " + cod + " aparece en " + cands.length + " filas de BomEstaciones y el contexto del diagrama no permite elegir una sola." };
        }
        return { ok: true, fila: cands[0], migrada: filaEstacionMigrada(cands[0]) };
    }
    function posicionActualDeFila(f) {
        var clave = clavePosicionDeFilaEstacion(f);
        return { clavePosicion: clave, claveGuardada: String(f.ClavePosicion || "").trim(),
            migrada: filaEstacionMigrada(f),
            tajo: String(f.Tajo || "").trim(), lineaId: String(f.LineaId || "").trim(),
            nivel: f.Nivel == null ? "" : String(f.Nivel), estado: String(f.Estado || "").trim(),
            estacionBombeo: String(f.EstacionBombeo || "").trim(),
            bombaInstalada: bombaDeFilaEstacion(f) };
    }
    function clavePosicionDeBomba(b) {
        var r = resolverPosicionEstacion(b);
        return r && r.ok ? clavePosicionDeFilaEstacion(r.fila) : "";
    }
    /* Posicion que el diagrama declara para una bomba del modelo: la clave
       de la fila real si existe; si no, la posicion abstracta (linea/nivel)
       que usa CONFIG. */
    function posicionAbstractaDeBomba(b) {
        return [String(b.lineaTramo || "").trim(), String(b.nivel || "").trim()]
            .filter(Boolean).join("|");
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
        "EJEMPLO": "El Ejemplo",
        "ANNEX": "Annex",
        "PATILLA": "Patilla",
        "PATILLA NORTE": "Patilla Norte",
        "PATILLA SUR": "Patilla Sur"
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
    /* Orden de un nivel en el eje del diagrama: de FONDO hacia arriba.
       `nivelOrden` solo devuelve un número comparable; el signo ya ordena
       bien los niveles numéricos (−180 < −90 < +20).

       NIVELES NO NUMÉRICOS. Antes solo se reconocía «fondo», así que
       «Sumidero» caía en el 9999 final y el eje quedaba −90 → +20 → Sumidero.
       Ahora se reconoce cualquier sinónimo de fondo/sumidero y se le da el
       mismo valor que a «Fondo», que es lo que es: el punto más bajo. */
    function nivelOrden(nivel) {
        var s = String(nivel == null ? "" : nivel).trim();
        if (!s) return 9999;
        /* Sinónimos del nivel más bajo. */
        if (/fondo|sumidero|embalse|sif[oó]n|bajo/i.test(s)) return -99999;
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

    /* Condición ADMINISTRATIVA de cada bomba según BomEstaciones.Estado
       (`en proceso` = pendiente de comisionamiento, `disponible`/`operativo`
       = habilitada).

       FUENTE: `SPApi.getEstacionesBombeo()`, la lista real. NO sirve
       `getMapaEstaciones()`: ese JSON estático trae un campo `estado` con
       códigos operativos («DI», «NO») que NO es el estado de la fila y hacía
       que la 5000339 pareciera comisionada.

       Se carga una vez y se memoriza: los recorridos de CONFIG no declaran
       esta condición y el pintado es síncrono. */
    var estadoEstacionPorBomba = Object.create(null);
    var estadoEstacionCargado = false;
    var estadoEstacionCargando = null;
    /* Filas completas de BomEstaciones de la ultima lectura. Las usan la
       resolucion de posicion, los consumidores y la vista previa de montaje.
       Una fila migrada (ClavePosicion presente) manda con BombaInstalada:
       vacia = posicion vacante. Sin ClavePosicion es fila legacy. */
    var estacionesBombeoCache = [];

    function indiceEstadoEstacion() {
        return estadoEstacionPorBomba;
    }

    /* Carga el mapa código → Estado de BomEstaciones. Idempotente: las
       llamadas concurrentes comparten la misma promesa. */
    function cargarEstadoEstacion() {
        if (estadoEstacionCargado) return Promise.resolve(estadoEstacionPorBomba);
        if (estadoEstacionCargando) return estadoEstacionCargando;
        var api = window.SPApi;
        if (!api || typeof api.getEstacionesBombeo !== "function") {
            return Promise.resolve(estadoEstacionPorBomba);
        }
        estadoEstacionCargando = api.getEstacionesBombeo().then(function (lista) {
            var arr = Array.isArray(lista) ? lista : (lista && lista.value) || [];
            estacionesBombeoCache = arr.slice();
            var idx = Object.create(null);
            arr.forEach(function (f) {
                if (!f) return;
                var crudo = String(f.EstadoEstacion || f.Estado || "").trim();
                if (!crudo) return;
                /* Mismo criterio que en los niveles: todas las claves válidas
                   de la fila, no solo `Equipo` (que en 18 filas es "1",
                   "Bomba EWP 110"… y dejaba la bomba sin estado). */
                clavesDeFilaEstacion(f).forEach(function (cod) {
                    if (!idx[cod]) idx[cod] = crudo;
                });
            });
            estadoEstacionPorBomba = idx;
            estadoEstacionCargado = true;
            estadoEstacionCargando = null;
            return idx;
        }).catch(function (error) {
            /* Sin dato no se bloquea: un falso bloqueo impediría capturar
               bombas válidas. Se reintenta en el próximo refresco. */
            estadoEstacionCargando = null;
            console.warn("[Registro diario] No se pudo leer BomEstaciones.Estado: "
                + (error && error.message));
            return estadoEstacionPorBomba;
        });
        return estadoEstacionCargando;
    }

    /* Fuerza una relectura (tras comisionar o al refrescar datos). */
    function invalidarEstadoEstacion() {
        estadoEstacionCargado = false;
        estadoEstacionCargando = null;
        estadoEstacionPorBomba = Object.create(null);
        estacionesBombeoCache = [];
    }

    /* Fija en el índice el estado ya CONFIRMADO por relectura en SharePoint
       (v16.28). Invalidar no sirve aquí: dejaría el índice vacío hasta la
       próxima carga y `comisionamientoDe` devolvería «sin verificar»,
       bloqueando horas de una bomba recién habilitada. Se escribe el valor
       confirmado en todas las claves de la bomba. */
    function marcarEstadoEstacionLocal(codigo, estadoConfirmado) {
        var cod = codigoNumerico(codigo);
        var valor = String(estadoConfirmado || "").trim();
        if (!cod || !valor) return;
        if (!estadoEstacionPorBomba) estadoEstacionPorBomba = Object.create(null);
        estadoEstacionPorBomba[cod] = valor;
        /* El índice se indexa por todas las claves válidas de la fila
           (código numérico y, a veces, `BOM-n`). Se replica en las claves
           presentes que apunten al mismo código para no dejar una entrada
           vieja con «en proceso». */
        Object.keys(estadoEstacionPorBomba).forEach(function (k) {
            if (k === cod) return;
            if (codigoNumerico(k) === cod) estadoEstacionPorBomba[k] = valor;
        });
        estadoEstacionCargado = true;
    }

    /* Nivel configurado de una bomba. FUENTE: `BomEstaciones.Nivel`, que es el
       dato administrable. Antes se leía solo de `CONFIG.geometria.recorridos`,
       donde la mayoría de bombas no declara nivel, así que la vista de
       monitoreo mostraba celdas sin nivel aunque la lista sí lo tuviera.

       Devuelve "" cuando no hay nivel configurado: NUNCA se inventa uno. */
    function nivelConfiguradoBomba(codigo, nivelModelo) {
        var propio = String(nivelModelo || "").trim();
        if (propio) return propio;
        var cod = codigoNumerico(codigo);
        if (!cod) return "";
        var mapa = estado.nivelesPorBomba;
        if (!mapa) return "";
        return String(mapa[cod] || "").trim();
    }

    /* Índice código de bomba → `Nivel` de BomEstaciones. Se carga una vez y se
       reutiliza; el pintado de la matriz es síncrono y no puede esperar. */
    var NIVELES_CARGADOS = false;

    function cargarNivelesBomba() {
        if (NIVELES_CARGADOS) return Promise.resolve(estado.nivelesPorBomba || {});
        var api = window.SPApi;
        if (!api || typeof api.getEstacionesBombeo !== "function") {
            return Promise.resolve({});
        }
        return api.getEstacionesBombeo().then(function (lista) {
            var arr = Array.isArray(lista) ? lista : (lista && lista.value) || [];
            var idx = Object.create(null);
            arr.forEach(function (f) {
                if (!f) return;
                var nv = String(f.Nivel == null ? "" : f.Nivel).trim();
                if (!nv) return;
                /* Se indexa por TODAS las claves válidas de la fila (Title y,
                   si tiene forma de código, Equipo). Antes solo se usaba
                   `Equipo`, y las 18 filas cuyo Equipo es "1", "Bomba EWP 110",
                   etc. nunca entraban en el índice. */
                clavesDeFilaEstacion(f).forEach(function (cod) {
                    if (!idx[cod]) idx[cod] = nv;
                });
            });
            estado.nivelesPorBomba = idx;
            NIVELES_CARGADOS = true;
            return idx;
        }).catch(function (error) {
            /* Sin dato no se bloquea la vista: las celdas dirán «Nivel no
               configurado», que es la verdad disponible. */
            console.warn("[Registro diario] No se pudo leer BomEstaciones.Nivel: "
                + (error && error.message));
            return estado.nivelesPorBomba || {};
        });
    }

    /* Texto de nivel para una celda o ficha. Sin nivel → «Nivel no
       configurado», nunca un valor inventado ni vacío. */
    function textoNivelBomba(codigo, nivelModelo) {
        var nv = nivelConfiguradoBomba(codigo, nivelModelo);
        return nv || "Nivel no configurado";
    }

    /* ---------- ACCIONAMIENTO (Eléctrica / Diésel) ----------
       Dato administrable de `BomEstaciones`. Se lee una vez y se guarda en
       `estado.accionamientoPorBomba`, porque la matriz se pinta de forma
       síncrona y no puede esperar a la red. Sin dato → «Sin definir»: NUNCA
       se deduce del nombre ni del código de la bomba. */

    function accionamientoDeBomba(codigo) {
        /* FUENTE UNICA: BomActivos.TipoMotor (ya cargado en tipoMotorPorBomba).
           No se lee ninguna columna Accionamiento de BomEstaciones. */
        var etq = etiquetaTipoMotorBomba(codigo);
        if (etq === "El\u00e9ctrica" || etq === "Electrosumergible") return "El\u00e9ctrica";
        if (etq === "Di\u00e9sel") return "Di\u00e9sel";
        return "";
    }

    /* Texto para la ficha. Sin dato → «Sin definir», no un valor inventado. */
    function textoAccionamientoBomba(codigo) {
        return accionamientoDeBomba(codigo) || "Sin definir";
    }

    /* Etiqueta corta para la celda: E / D. Vacío si no hay dato, para no
       pintar una marca que no significa nada. */
    function textoAccionamientoCorto(codigo) {
        var a = accionamientoDeBomba(codigo);
        if (a === "Eléctrica") return "E";
        if (a === "Diésel") return "D";
        return "";
    }

    function cargarAccionamientoBomba() {
        return Promise.resolve(estado.accionamientoPorBomba || {});
    }

    function invalidarAccionamientoBomba() {
        estado.accionamientoPorBomba = Object.create(null);
        if (window.SPApi && typeof SPApi.invalidarAccionamiento === "function") {
            try { SPApi.invalidarAccionamiento(); } catch (e) { /* sin caso */ }
        }
    }

    /* Etiqueta discreta para los encabezados de formulario. Solo dos valores:
       Eléctrica (incluye electrosumergible) y Diésel. Si el tipo está vacío,
       sin identificar o sin coincidencia devuelve "" y NO se pinta nada: ni
       interrogación, ni guion, ni «Sin definir». No se deduce el tipo. */
    function etiquetaMotorFormulario(codigo) {
        var etq = etiquetaTipoMotorBomba(codigo);
        if (etq === "Eléctrica" || etq === "Electrosumergible") return "Eléctrica";
        if (etq === "Diésel") return "Diésel";
        return "";
    }

    function htmlEtiquetaMotor(codigo) {
        var t = etiquetaMotorFormulario(codigo);
        if (!t) return "";
        var clase = t === "Diésel" ? "is-diesel" : "is-electrica";
        return '<span class="rd-etq-motor ' + clase + '">' + escapar(t) + "</span>";
    }


    /* ---------- TIPO DE MOTOR (maestro `BomActivos`) ----------
       Tres estados distintos que NO se deben confundir:

         · etiqueta con valor   → Eléctrica / Diésel / Electrosumergible /
                                  Sin motor identificado (dato real de Ellipse)
         · campo vacío          → el maestro dice «SIN MOTOR IDENTIFICADO»
         · sin coincidencia     → la bomba no está en `BomActivos`
         · error de carga       → la lectura falló

       `estado.tipoMotorEstado` guarda cuál de los cuatro escenarios ocurrió. */

    var TIPO_MOTOR_CARGADO = false;

    function tipoMotorDeBomba(codigo) {
        var api = window.SPApi;
        if (!api || typeof api.claveBombaParaTipo !== "function") return null;
        var clave = api.claveBombaParaTipo(codigo);
        if (!clave) return null;
        var mapa = estado.tipoMotorPorBomba;
        if (!mapa) return null;
        return mapa[clave] || null;
    }

    /* Texto para la ficha. Distingue cada escenario; no inventa el tipo. */
    function textoTipoMotorBomba(codigo) {
        if (estado.tipoMotorEstado === "error") return "No se pudo verificar";
        if (estado.tipoMotorEstado === "cargando") return "Verificando…";
        var fila = tipoMotorDeBomba(codigo);
        if (!fila) return "Sin coincidencia en el maestro";
        /* El maestro tiene la fila pero sin clasificación legible. */
        return fila.etiqueta || "Sin motor identificado";
    }

    /* ¿Hay una etiqueta mostrable? Solo entonces se pinta el indicador. */
    function etiquetaTipoMotorBomba(codigo) {
        if (estado.tipoMotorEstado === "error") return "";
        var fila = tipoMotorDeBomba(codigo);
        return fila && fila.etiqueta ? fila.etiqueta : "";
    }

    /* Forma corta para el indicador discreto: una letra y un color.
       Devuelve null cuando no hay nada que mostrar (sin coincidencia o error):
       pintar un guion haría creer que la bomba no tiene motor. */
    function marcaTipoMotorBomba(codigo) {
        var etq = etiquetaTipoMotorBomba(codigo);
        if (!etq) return null;
        if (etq === "Eléctrica") return { letra: "E", clase: "is-electrica", titulo: "Motor eléctrico" };
        if (etq === "Diésel") return { letra: "D", clase: "is-diesel", titulo: "Motor diésel" };
        if (etq === "Electrosumergible") return { letra: "S", clase: "is-sumergible", titulo: "Motor electrosumergible" };
        /* «Sin motor identificado» NO lleva marca: el espacio queda vacío para
           no insinuar un tipo que el maestro no declara. */
        return null;
    }

    function cargarTipoMotorBomba() {
        if (TIPO_MOTOR_CARGADO) return Promise.resolve(estado.tipoMotorPorBomba || {});
        var api = window.SPApi;
        if (!api || typeof api.getTipoMotorPorBomba !== "function") {
            estado.tipoMotorEstado = "error";
            return Promise.resolve({});
        }
        estado.tipoMotorEstado = "cargando";
        return api.getTipoMotorPorBomba().then(function (cache) {
            estado.tipoMotorPorBomba = (cache && cache.mapa) || Object.create(null);
            estado.tipoMotorEstado = "listo";
            TIPO_MOTOR_CARGADO = true;
            return estado.tipoMotorPorBomba;
        }).catch(function (error) {
            /* Se dice que no se pudo verificar. NUNCA se asume un tipo. */
            estado.tipoMotorEstado = "error";
            TIPO_MOTOR_CARGADO = false;
            console.warn("[Registro diario] No se pudo leer BomActivos.TipoMotor: "
                + (error && error.message));
            return {};
        });
    }

    function invalidarTipoMotorBomba() {
        TIPO_MOTOR_CARGADO = false;
        estado.tipoMotorEstado = "";
        estado.tipoMotorPorBomba = Object.create(null);
        if (window.SPApi && typeof SPApi.invalidarTipoMotor === "function") {
            try { SPApi.invalidarTipoMotor(); } catch (e) { /* sin caso */ }
        }
    }

    /* Construye el modelo del tajo desde los recorridos: líneas con sus
       equipos y la lista de bombas ÚNICAS (una bomba compartida aparece una
       sola vez, aunque la usen dos recorridos). */
    function construirModelo(tajo) {
        var recs = recorridosDe(tajo);
        var estadoEstaciones = indiceEstadoEstacion();
        /* Estado vigente = el más reciente entre `BomRegistrosForm` y
           `BomBitacoraEstados`, resuelto por `getEstadoVigentePorBomba()`.
           Se aplica sobre el código numérico.

           CON UNA FECHA HISTÓRICA en el filtro de `Horas operativas` /
           `Reportar estado` (o el de Reporte Base Monitoreo, que comparten la misma
           regla) el estado sale de `resolverEstadoBombaEnFecha()`: el último
           registro de ESE día o «No reportado». Nunca el de hoy. */
        var est = estado.estadosPorBomba || {};
        var fechaHistorica = esFechaHistorica(estado.fecha) ? fechaOperativaISO(estado.fecha) : "";
        /* En `?modo=horas` el cierre de horas es ESTRICTO por turno: un
           `Diurno` no se filtra hacia `Nocturno`. En `?modo=matriz` y
           `?modo=estado` no se pasa turno y entran ambos. */
        var turnoModelo = (estado.modo === "horas")
            ? normalizarTurno(estado.turno) : "";

        /* Posicion real de cada bomba configurada en la geometria. Una fila
           migrada manda: si BombaInstalada esta vacia, la posicion es
           VACANTE y no se pinta la bomba anterior. Una fila no migrada
           conserva la lectura legacy. Las filas se leen una sola vez para
           todo el modelo. */
        var filasEst = estacionesBombeoFilas();
        function filaDePunto(b) {
            var codGeo = codigoNumerico(b.codigo);
            var linea = String(b.linea || "").trim().toUpperCase();
            var nivel = String(b.nivel || "").trim().toUpperCase();
            var tajoClave = claveTajoLista(tajo);
            function coincidePosicion(f) {
                var ft = normalizarClaveTajo(f.Tajo || "");
                var fl = String(f.LineaId || "").trim().toUpperCase();
                var fn = String(f.Nivel == null ? "" : f.Nivel).trim().toUpperCase();
                if (tajoClave && ft && ft !== tajoClave) return false;
                if (linea && fl && fl !== linea) return false;
                if (nivel && fn && fn !== nivel) return false;
                return true;
            }
            /* 1) Fila migrada: manda la posicion fisica (tajo/linea/nivel),
               NO el codigo de la geometria. Si la posicion fue reemplazada,
               la fila trae la bomba actual; si esta vacia, es vacante. */
            var migradas = filasEst.filter(function (f) {
                return filaEstacionMigrada(f) && coincidePosicion(f);
            });
            if (migradas.length) {
                /* Si hay varias coincidencias (p.ej. EWP L5/L6 comparten
                   posicion fisica), se prefiere la que tenga la bomba
                   codificada en la geometria; si no, la primera. */
                var porCodigo = migradas.filter(function (f) {
                    return codigoNumerico(bombaDeFilaEstacion(f)) === codGeo;
                })[0];
                return porCodigo || migradas[0];
            }
            /* 2) Fila legacy: se conserva la identidad por Title/Equipo. */
            return filasEst.filter(function (f) {
                if (filaEstacionMigrada(f)) return false;
                var fb = codigoNumerico(bombaDeFilaEstacion(f));
                return fb && fb === codGeo && coincidePosicion(f);
            })[0] || filasEst.filter(function (f) {
                if (filaEstacionMigrada(f)) return false;
                return codigoNumerico(bombaDeFilaEstacion(f)) === codGeo;
            })[0] || null;
        }
        var lineas = recs.map(function (r) {
            var equipos = (r.bombas || []).map(function (b) {
                var filaPos = filaDePunto(b);
                var posClave = filaPos ? clavePosicionDeFilaEstacion(filaPos) : "";
                var vacante = !!(filaPos && filaEstacionMigrada(filaPos)
                    && !String(filaPos.BombaInstalada || "").trim());
                var codigoActual = filaPos && filaEstacionMigrada(filaPos)
                    ? String(filaPos.BombaInstalada || "").trim()
                    : String(b.codigo || "");
                var cod = vacante ? codigoNumerico(b.codigo) : codigoNumerico(codigoActual);
                if (fechaHistorica) {
                    var res = resolverEstadoBombaEnFecha(cod, fechaHistorica, turnoModelo);
                    var api = window.SPApi;
                    var codMotivoH = res.motivo || "";
                    return {
                        codigo: cod,
                        codigoCompleto: codigoActual,
                        posicion: String(b.codigo || "").split("-")[0] || "",
                        posicionClave: posClave,
                        filaEstacionId: filaPos ? filaPos.Id : null,
                        vacante: vacante,
                        nivel: b.nivel || "",
                        /* Nivel DECLARADO por el recorrido en `CONFIG`, sin el
                           enriquecido de `BomEstaciones`. Lo usa el filtro de
                           recorridos redundantes para no confundir «el
                           recorrido no declara nivel» con «la lista no tenía
                           nivel para esa bomba». */
                        nivelDeclarado: String(b.nivel || "").trim(),
                        lineaTramo: b.linea || "",
                        estado: vacante ? "" : (res.etiqueta || ETQ_NO_REPORTADO),
                        estadoNorm: vacante ? "" : res.norm,
                        /* La condición de comisionamiento es ADMINISTRATIVA y
                           vigente, no histórica: una bomba en proceso sigue
                           sin poder capturar horas aunque se consulte una
                           fecha anterior. */
                        estadoEstacion: estadoEstaciones[cod] || "",
                        estadoFecha: res.cuando || null,
                        estadoOrigen: res.origen || "",
                        estadoMotivo: codMotivoH,
                        estadoMotivoTexto: codMotivoH && api
                            && typeof api.etiquetaMotivo === "function"
                            ? api.etiquetaMotivo(codMotivoH) : "",
                        noReportado: !!res.noReportado,
                        /* Solo un cierre de horas del turno enciende
                           «✓ Reportada» y el contador «X de Y». Un mero
                           reporte de estado NO cuenta como turno capturado. */
                        reportadoTurno: !!res.tieneHorasTurno,
                        compartida: false
                    };
                }
                var e = est[cod] || {};
                var codMotivo = e.motivoDown || e.motivoStandby || "";
                var api2 = window.SPApi;
                return {
                    codigo: cod,
                    codigoCompleto: codigoActual,
                    posicion: String(b.codigo || "").split("-")[0] || "",
                    posicionClave: posClave,
                    filaEstacionId: filaPos ? filaPos.Id : null,
                    vacante: vacante,
                    nivel: nivelConfiguradoBomba(cod, b.nivel),
                    /* Nivel DECLARADO por el recorrido en `CONFIG` (sin el
                       enriquecido de `BomEstaciones`). El filtro de recorridos
                       redundantes debe mirar ESTE: si mira el enriquecido,
                       `EWP-RET-1`/`EWP-RET-2` dejan de ser descartables y
                       EWP pasa de 6 a 8 columnas. */
                    nivelDeclarado: String(b.nivel || "").trim(),
                    lineaTramo: b.linea || "",
                    estado: vacante ? "" : (e.estado || "sin estado"),
                    estadoNorm: vacante ? "" : normalizarEstado(e.estado),
                    /* Condición administrativa de BomEstaciones: `en proceso`
                       significa pendiente de comisionamiento. Se acepta tanto
                       la clave normalizada (`EstadoEstacion`) como el `Estado`
                       crudo de la fila, porque el mapeo intermedio no siempre
                       la propaga. */
                    estadoEstacion: estadoEstaciones[cod]
                        || b.EstadoEstacion || b.Estado || "",
                    /* `cuando` es el contrato nuevo; `fecha` se conserva por
                       compatibilidad con los consumidores antiguos. */
                    estadoFecha: e.cuando || e.fecha || null,
                    estadoOrigen: e.origen || "",
                    estadoMotivo: codMotivo,
                    estadoMotivoTexto: codMotivo && api2
                        && typeof api2.etiquetaMotivo === "function"
                        ? api2.etiquetaMotivo(codMotivo) : "",
                    noReportado: false,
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
                compartida: false,
                /* NODO DE CONVERGENCIA (ANNEX en Laguna Norte). Es un punto
                   hidráulico, no un equipo: las dos líneas llegan a él y desde
                   ahí sale una sola conexión hacia la bomba compartida. */
                hito: r.hito && r.hito.nombre ? {
                    nombre: String(r.hito.nombre).trim(),
                    antesDe: String(r.hito.antesDe || "").trim(),
                    orden: r.hito.orden != null ? Number(r.hito.orden) : null
                } : null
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
                return String(e.nivelDeclarado || "").trim() === "";
            });
            if (!sinNivel) return true;
            return !lineas.some(function (otra) {
                if (otra === l) return false;
                var codigos = otra.equipos.map(function (e) { return e.codigo; });
                return l.equipos.every(function (e) { return codigos.indexOf(e.codigo) !== -1; });
            });
        });

        /* Bombas COMPARTIDAS entre líneas del mismo conjunto.
           Dos casos reales:
             · EWP L5/L6: confluyen en la bomba 231 y siguen por 231→294.
             · ANNEX L1/L2: confluyen en Laguna Norte (hito) y comparten la
               bomba 185 y el tramo ANNEX-CRS.
           Se marca `compartida` en la bomba y en la línea, pero NO se fusionan
           los recorridos: la bomba se dibuja y se cuenta UNA sola vez gracias
           a la deduplicación por código. */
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

        /* Conjuntos con HITO común (ANNEX L1/L2 en Laguna Norte). */
        var porHito = Object.create(null);
        lineas.forEach(function (l) {
            if (!l.hito || !l.hito.nombre) return;
            if (!porHito[l.hito.nombre]) porHito[l.hito.nombre] = [];
            porHito[l.hito.nombre].push(l);
        });
        Object.keys(porHito).forEach(function (nombreHito) {
            var grupo = porHito[nombreHito];
            if (grupo.length < 2) return;
            var conteo = Object.create(null);
            grupo.forEach(function (l) {
                l.equipos.forEach(function (e) {
                    conteo[e.codigo] = (conteo[e.codigo] || 0) + 1;
                });
            });
            grupo.forEach(function (l) {
                l.equipos.forEach(function (e) {
                    if (conteo[e.codigo] > 1) e.compartida = true;
                });
                l.conjunto = grupo.map(function (x) { return x.esquema || x.id; }).join("/");
                l.compartida = true;
            });
        });

        /* Bombas únicas: la identidad es el CÓDIGO del equipo, no la posición
           ni la línea. Una bomba que sirve a dos recorridos se cuenta UNA vez. */
        var porCodigo = Object.create(null);
        var bombas = [];
        lineas.forEach(function (l) {
            l.equipos.forEach(function (e) {
                /* Una posicion VACANTE no es una bomba: se dibuja en el
                   diagrama/matriz, pero no entra en `bombas` (horas,
                   reportes, indicadores y conteos no deben incluirla). */
                if (e.vacante) return;
                if (!porCodigo[e.codigo]) {
                    porCodigo[e.codigo] = {
                        codigo: e.codigo,
                        posicionClave: e.posicionClave || "",
                        filaEstacionId: e.filaEstacionId != null ? e.filaEstacionId : null,
                        vacante: !!e.vacante,
                        nivel: e.nivel,
                        estado: e.estado,
                        estadoNorm: e.estadoNorm,
                        /* El modal de horas y el resumen leen de `bombas`, no
                           de `lineas[i].equipos`. Sin estos campos la franja
                           «Último estado reportado» perdía el origen, la hora
                           y el motivo legible del evento en vivo. */
                        estadoFecha: e.estadoFecha,
                        estadoOrigen: e.estadoOrigen,
                        estadoMotivo: e.estadoMotivo,
                        estadoMotivoTexto: e.estadoMotivoTexto,
                        /* Condición ADMINISTRATIVA de la fila de BomEstaciones
                           (`en proceso` = pendiente de comisionamiento,
                           `disponible` = habilitada). Es distinta de `estado`,
                           que es el estado operativo del último reporte. */
                        estadoEstacion: e.estadoEstacion || e.estadoEstacionCrudo || "",
                        noReportado: !!e.noReportado,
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
                if (!mismoTajoLista(f.tajo, tajo)) return;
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

    /* Vistas del diagrama que comparten el MISMO tajo en SharePoint.
       Patilla Norte y Patilla Sur son dos vistas independientes del módulo de
       registro, pero en las listas (`BomRegistrosForm.TAJO`,
       `BomEstaciones.Tajo` y `TajosPermitidos`) el tajo es uno solo: PATILLA.
       Se usa para leer, escribir y validar permisos; el diagrama se elige con
       el nombre de la vista, no con esta clave. */
    var VISTA_A_TAJO = {
        "PATILLA NORTE": "PATILLA",
        "PATILLA SUR": "PATILLA"
    };

    /* Tajo REAL de SharePoint al que pertenece una vista del diagrama. */
    function claveTajoLista(t) {
        var clave = normalizarClaveTajo(t);
        return VISTA_A_TAJO[clave] || clave;
    }

    /* ¿La vista `a` y la vista `b` son el MISMO tajo persistido? Compara la
       clave de lista, no el nombre de la vista: Patilla Norte y Patilla Sur
       comparten filas en SharePoint, y EWP/Tabaco conservan su comparación
       de siempre. Se usa donde se cruzan datos guardados (permisos, histórico,
       cola y caché), NUNCA para elegir el diagrama. */
    function mismoTajoLista(a, b) {
        return claveTajoLista(a) === claveTajoLista(b);
    }

    /* ---------- Render: barra de contexto ---------- */

    function pintarBarra() {
        var t = $("[data-rd-tecnico]");
        if (t) t.textContent = estado.tecnico || "—";
        pintarAvatar();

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

    /* ---------- Avatar del perfil ----------
       Iniciales como respaldo SIEMPRE presentes; encima se intenta cargar la
       foto corporativa de SharePoint (`/_layouts/15/userphoto.aspx`).
       Si la tablet está offline o el servicio no responde, `onerror` deja la
       imagen oculta y se ven las iniciales: nunca aparece un ícono de imagen
       rota. La foto se pide una sola vez por sesión y solo si hay datos de
       usuario. */
    function inicialesDe(nombre) {
        var txt = String(nombre || "").trim();
        if (!txt) return "—";
        /* Formato corporativo «Zuleta, Dilson (Hambings - CO)»: apellido antes
           de la coma y nombre de pila después. Se descarta el paréntesis. */
        var limpio = txt.replace(/\([^)]*\)/g, " ").trim();
        var partes = limpio.split(",");
        var apellido = (partes[0] || "").trim();
        var pila = (partes[1] || "").trim();
        var primeraApellido = apellido.charAt(0);
        var primeraPila = pila.charAt(0);
        var res = (primeraApellido + primeraPila).toUpperCase();
        return res.trim() || primeraApellido.toUpperCase() || "—";
    }

    /* La sección GESTIÓN solo se muestra si hay al menos un botón activo.
       `panel-admin.js` decide `rd-drawer-admin`; el instalador PWA decide
       `rd-btn-instalar`. Esta función la llama todo lo que puede cambiar
       esos dos estados. */
    function reflejarGestion() {
        var sec = document.getElementById("rd-drawer-gestion");
        if (!sec) return;
        var admin = document.getElementById("rd-drawer-admin");
        var instalar = document.getElementById("rd-btn-instalar");
        var hayAdmin = !!admin && !admin.hidden;
        var hayInstalar = !!instalar && !instalar.hidden;
        sec.hidden = !(hayAdmin || hayInstalar);
    }

    function pintarAvatar() {
        var ini = document.querySelector("[data-rd-avatar-iniciales]");
        if (ini) ini.textContent = inicialesDe(estado.tecnico);

        var img = document.querySelector("[data-rd-avatar-foto]");
        if (!img || img.__rdPedida) return;

        var email = (permisos && permisos.email) || "";
        if (!email) {
            try {
                var cache = JSON.parse(window.localStorage.getItem("rd_usuario_v1") || "null");
                if (cache && cache.email) email = cache.email;
            } catch (e) { /* sin caché de usuario */ }
        }
        if (!email) return;

        img.__rdPedida = true;
        /* `onerror` ANTES de asignar `src`: si la petición falla mientras la
           tablet está sin red, la imagen queda oculta desde el primer intento. */
        img.addEventListener("error", function () {
            img.hidden = true;
            img.removeAttribute("src");
        });
        img.addEventListener("load", function () {
            if (img.naturalWidth > 0) img.hidden = false;
        });
        var url = "/_layouts/15/userphoto.aspx?size=M&username=" + encodeURIComponent(email);
        img.src = url;
    }

    /* ---------- Navegación del drawer ----------
       Marca con `is-activo` el ítem del modo en curso. Al tocar el modo ya
       activo solo se cierra el drawer; al tocar el otro se cambia en caliente
       (sin recargar) a través de `cambiarModo()`, que ya conserva el tajo. */
    function pintarNavModo() {
        if (window.MenuGlobal && typeof window.MenuGlobal.marcarActivo === "function") {
            window.MenuGlobal.marcarActivo(document.getElementById("rd-drawer"), estado.modo);
        }
        var items = document.querySelectorAll("[data-rd-nav-modo]");
        for (var i = 0; i < items.length; i++) {
            var it = items[i];
            var suyo = it.getAttribute("data-rd-nav-modo");
            var activo = suyo === estado.modo;
            it.classList.toggle("is-activo", activo);
            it.setAttribute("aria-current", activo ? "page" : "false");
        }
    }
    function enlazarNavModo() {
        var items = document.querySelectorAll("[data-rd-nav-modo]");
        for (var i = 0; i < items.length; i++) {
            (function (it) {
                if (it.__rdNavModo) return;
                it.__rdNavModo = true;
                it.addEventListener("click", function () {
                    cambiarModo(it.getAttribute("data-rd-nav-modo"));
                });
            })(items[i]);
        }
        pintarNavModo();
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
        reflejarMontajeAcciones();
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
           reportados: suman al contador de envíos en cola, no al avance.

           FECHA HISTÓRICA: solo cuenta el cierre de horas de `BomRegistrosForm`
           para ESA fecha y ESE turno (`reportadoTurno`). Un reporte de estado
           de la bitácora no es una captura de horas: si contara, el contador
           diría «9 de 9» con los turnos sin cerrar. */
        var historico = esFechaHistorica(estado.fecha);
        var hechas = estado.bombas.filter(function (b) {
            if (estaEnCola(b.codigo)) return false;
            if (historico) {
                /* FECHA HISTÓRICA: se pregunta al resolutor con el turno
                   activo, no al flag del modelo. `construirModelo` se ejecuta
                   antes de que el corte termine de cargar y puede traer el
                   flag en falso; el resolutor consulta `histCache` en el
                   momento del pintado. */
                var r = resolverEstadoBombaEnFecha(b.codigo, fechaOperativaISO(estado.fecha),
                    normalizarTurno(estado.turno));
                return !!r.tieneHorasTurno;
            }
            return !!estado.registros[b.codigo];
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

    /* ---------- Esqueleto del diagrama ----------
       Se muestra mientras llega la primera lectura. Se retira en el MISMO
       frame en que el SVG real se pinta, así no hay salto de layout (el
       esqueleto es `position: absolute` dentro de `.rd-lienzo`, que ya tiene
       alto propio). */
    function ocultarEsqueletoDiagrama() {
        var esq = $("[data-rd-esq-diagrama]");
        if (esq && !esq.hidden) esq.hidden = true;
        var lienzo = $("[data-rd-lienzo]");
        if (lienzo) {
            lienzo.classList.remove("is-esqueleto", "is-cargando");
            lienzo.removeAttribute("aria-busy");
        }
    }

    function pintarEsqueletoDiagrama() {
        var esq = $("[data-rd-esq-diagrama]");
        if (esq) {
            /* El esqueleto se AJUSTA al tajo que se va a cargar: así el salto
               al contenido real es mínimo y se intuye que tiene 6 líneas (EWP)
               o 3 (Tabaco). Se leen los recorridos de CONFIG, que ya están en
               memoria: no hay ninguna petición de por medio. */
            var n = 3;
            try {
                var recs = recorridosDe(estado.tajo) || [];
                if (recs.length) n = Math.max(1, Math.min(6, recs.length));
            } catch (e) { n = 3; }
            var cols = esq.querySelector(".rd-esq-cols");
            if (cols && cols.getAttribute("data-cols") !== String(n)) {
                cols.setAttribute("data-cols", String(n));
                cols.innerHTML = Array.from({ length: n }, function () {
                    return '<div class="rd-esq-bomba">'
                        + '<div class="rd-esq-bomba-top">'
                        + '<span class="rd-skeleton rd-esq-pill"></span>'
                        + "</div>"
                        + '<span class="rd-skeleton rd-esq-linea"></span>'
                        + '<span class="rd-skeleton rd-esq-linea is-corta"></span>'
                        + "</div>";
                }).join("");
            }
            esq.hidden = false;
        }
        /* El SVG aún está vacío, así que el lienzo no tiene alto propio: la
           clase le reserva el alto del esqueleto para que las cajitas se vean
           y la página no salte al llegar el diagrama real. */
        var lienzo = $("[data-rd-lienzo]");
        if (lienzo) {
            lienzo.classList.add("is-esqueleto");
            lienzo.setAttribute("aria-busy", "true");
        }
    }

    /* Al cambiar de contexto el SVG anterior se RETIRA. Dejarlo atenuado
       producía un fundido de la estructura vieja conviviendo con las cajitas
       nuevas: dos diagramas superpuestos. Se queda solo el shimmer. */
    function limpiarDiagramaParaCarga() {
        var svg = $("[data-rd-svg]");
        if (svg) svg.innerHTML = "";
        /* Se restablece el encuadre: el nuevo tajo puede tener otros niveles y
           conservar el zoom anterior dejaría el esquema fuera de vista. */
        vista.zoom = 1;
        vista.x = 0;
        vista.y = 0;
        aplicarZoom();
    }

    function mostrarEstado(tipo, mensaje) {
        var cargando = $("[data-rd-cargando]");
        var error = $("[data-rd-error]");
        var vacio = $("[data-rd-vacio]");
        var diag = $("[data-rd-diagrama]");

        /* El banner «Cargando configuración y registros…» se retiró: era una
           caja de texto que empujaba el contenido y volvía a desaparecer.
           `data-rd-cargando` queda solo como marcador invisible. */
        if (cargando) cargando.hidden = true;

        /* MIENTRAS CARGA NO SE AVISA DE NADA. Antes, en el primer frame,
           `mostrarEstado("vacio", …)` mostraba «El tajo Tabaco no tiene líneas
           completas configuradas» porque el modelo todavía estaba vacío.
           Ese aviso solo tiene sentido con la carga TERMINADA. */
        var listo = estado.cargando !== true;
        if (error) {
            var verError = tipo === "error" && listo && estado.modo !== "matriz";
            error.hidden = !verError;
            if (verError) {
                error.innerHTML = '<i class="fas fa-triangle-exclamation" aria-hidden="true"></i><span>'
                    + escapar(mensaje) + "</span>";
            }
        }
        if (vacio) {
            /* Nunca en el Reporte Base Monitoreo: allí el mensaje habla de las
               líneas del tajo activo y la vista muestra todos los tajos. */
            var verVacio = tipo === "vacio" && listo && estado.modo !== "matriz";
            vacio.hidden = !verVacio;
            if (verVacio) {
                vacio.innerHTML = '<i class="fas fa-circle-info" aria-hidden="true"></i><span>'
                    + escapar(mensaje) + "</span>";
            } else if (!listo) {
                /* Al ocultarse, el texto se vacía: si quedara, un lector de
                   pantalla o una inspección vería un aviso que ya no aplica
                   (por ejemplo «El tajo  no tiene líneas…» con el tajo vacío
                   de un primer intento antes de resolver el contexto). */
                vacio.innerHTML = "";
            }
        }
        /* El diagrama solo se muestra si el modo activo NO es la matriz: en
           matriz, `mostrarEstado("ok")` des-ocultaba el diagrama por detrás y
           se veían las dos vistas superpuestas.
           En «cargando» SÍ se muestra el contenedor: dentro va el esqueleto
           del diagrama, y ocultarlo dejaría la pantalla en blanco hasta que
           llegaran los datos. */
        if (diag) {
            var verDiag = estado.modo !== "matriz" && (tipo === "ok" || tipo === "cargando");
            diag.hidden = !verDiag;
        }

        /* Bandera de arranque: el CSS la usa para no mostrar vacíos ni errores
           antes de que la primera lectura haya terminado. */
        try {
            if (listo) document.documentElement.setAttribute("data-rd-cargando-listo", "1");
            else document.documentElement.removeAttribute("data-rd-cargando-listo");
        } catch (e) { /* sin documentElement no pasa nada */ }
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
    var HITO_W = 96;
    var HITO_H = 44;

    var SUM_X = 20, SUM_W = 138, SUM_H = 96;
    var DEST_W = 166, DEST_H = 88, DEST_X = 1052;
    var COL_X0 = 292, COL_X1 = 862;   // rango de columnas de nivel

    /* Paleta SEMÁNTICA de estado de línea (v14.85). Sustituye a la paleta
       decorativa anterior (azul/cian/morado): el color ya no identifica la
       tubería sino su ESTADO DERIVADO de las bombas, igual que en el mapa.
       La identidad de la línea la da el pill `L1` / `L2` / `L3`, que siempre
       queda visible y se tiñe suavemente con el color de ese estado. */
    var COLORES_ESTADO_LINEA = {
        operativo: "#30903A",
        standby: "#E8B900",
        down: "#BC3D17",
        proceso: "#6C757D",
        sin: "#6C757D"
    };

    /* Orden de mando al combinar varias líneas que comparten un mismo tramo:
       un tramo por el que pasa una línea Down no puede pintarse verde. */
    var RANGO_ESTADO_LINEA = { down: 0, standby: 1, proceso: 2, sin: 3, operativo: 4 };

    function peorEstadoLinea(claves) {
        var peor = "operativo";
        (claves || []).forEach(function (c) {
            if ((RANGO_ESTADO_LINEA[c] == null ? 9 : RANGO_ESTADO_LINEA[c])
                < RANGO_ESTADO_LINEA[peor]) { peor = c; }
        });
        return peor;
    }

    var CLAVE_DESTINO = "__DESTINO__";

    /* Color de una línea según su estado derivado (no decorativo). */
    function colorLinea(i) {
        var e = estadosLineaActuales[i];
        return (e && e.color) || COLORES_ESTADO_LINEA.sin;
    }

    /* Estado derivado de la línea `i` en el último pintado. */
    function estadoLineaActual(i) {
        return estadosLineaActuales[i] || { clave: "sin", color: COLORES_ESTADO_LINEA.sin, flujo: false };
    }

    /* Estado de una línea del diagrama a partir de sus bombas. Es la regla
       única compartida con el mapa (`SPApi.estadoLineaDesdeBombas`). */
    var estadosLineaActuales = [];
    function estadoDeLineaModelo(m) {
        if (!m) {
            return { clave: "sin", color: COLORES_ESTADO_LINEA.sin, flujo: false, composicion: "", total: 0 };
        }
        var api = window.SPApi;
        if (api && typeof api.estadoLineaDesdeBombas === "function") {
            var r = api.estadoLineaDesdeBombas((m.equipos || []).filter(function (e) {
                return !e.vacante;
            }).map(function (e) {
                return { estado: e.estado };
            }), m.estadoBase);
            return {
                clave: r.clave,
                color: COLORES_ESTADO_LINEA[r.clave] || COLORES_ESTADO_LINEA.sin,
                flujo: r.flujo === true,
                composicion: r.composicion,
                total: r.total
            };
        }
        /* Respaldo local si la capa compartida no está disponible. */
        var cuenta = { down: 0, standby: 0, operativo: 0, otro: 0 };
        (m.equipos || []).forEach(function (e) {
            if (e.vacante) return;
            var n = normalizarEstado(e.estado);
            if (n === "down") cuenta.down++;
            else if (n === "standby") cuenta.standby++;
            else if (n === "operativo") cuenta.operativo++;
            else cuenta.otro++;
        });
        var clave = cuenta.down ? "down"
            : cuenta.standby ? "standby"
                : (cuenta.otro || !cuenta.operativo) ? "proceso" : "operativo";
        var total = cuenta.down + cuenta.standby + cuenta.operativo + cuenta.otro;
        return {
            clave: clave,
            color: COLORES_ESTADO_LINEA[clave],
            flujo: clave === "operativo",
            composicion: "",
            total: total
        };
    }

    function idMarcador(color) {
        return "rd-arr-" + String(color).replace("#", "");
    }

    /* ---------- Aviso a las demás pestañas ----------
       Guardar horas o un estado aquí debe verse ya en el mapa abierto en otra
       pestaña, sin esperar al tick. `SyncBombeo.avisarCambio()` publica en el
       BroadcastChannel y fuerza un ciclo. Si no está disponible (página sin
       sync.js), se emite directamente el aviso por `localStorage`. */
    function avisarOtrasPestanas() {
        try {
            if (window.SyncBombeo && typeof window.SyncBombeo.avisarCambio === "function") {
                window.SyncBombeo.avisarCambio();
                return;
            }
            localStorage.setItem("bombeo-sync-aviso", String(Date.now()));
        } catch (e) { /* el aviso nunca debe romper el guardado */ }
    }

    function pintarDiagrama() {
        var svg = $("[data-rd-svg]");
        if (!svg) return;

        /* En el Reporte Base Monitoreo el diagrama no se pinta ni se evalúa: su
           aviso de «líneas no configuradas» habla de un tajo concreto y aquí
           se muestran todos. Antes se colaba y aparecía bajo la barra. */
        if (estado.modo === "matriz") return;

        var modelos = estado.lineas;
        var bombas = estado.bombas;
        if (!modelos.length) {
            /* Carga en curso: NO se avisa. El modelo está vacío porque aún no
               llegaron los datos, no porque falten líneas. */
            if (estado.cargando) { pintarEsqueletoDiagrama(); return; }
            ocultarEsqueletoDiagrama();
            mostrarEstado("vacio", "El tajo " + nombreTajo(estado.tajo)
                + " no tiene líneas completas configuradas.");
            return;
        }

        /* ---- Columnas: niveles presentes, de Fondo hacia arriba ----
           Un `hito` (Laguna Norte en ANNEX) es una COLUMNA más del eje, sin
           bomba: la colocan las dos líneas que convergen en él. Su orden lo
           declara la configuración (`hito.orden`), porque el nombre no es
           numérico y `nivelOrden` lo mandaría al final. */
        var niveles = [];
        var ordenNivel = Object.create(null);
        bombas.forEach(function (b) {
            var n = nivelTexto(b.nivel, "");
            if (n && niveles.indexOf(n) === -1) {
                niveles.push(n);
                ordenNivel[n] = nivelOrden(n);
            }
        });
        modelos.forEach(function (m) {
            var h = m.hito;
            if (!h || !h.nombre) return;
            if (niveles.indexOf(h.nombre) === -1) {
                niveles.push(h.nombre);
                ordenNivel[h.nombre] = h.orden != null ? h.orden : 9998;
            }
        });
        niveles.sort(function (a, b) { return ordenNivel[a] - ordenNivel[b]; });

        var colX = Object.create(null);
        var paso = niveles.length > 1
            ? Math.min(190, (COL_X1 - COL_X0) / (niveles.length - 1))
            : 0;
        niveles.forEach(function (n, i) { colX[n] = COL_X0 + paso * i; });

        /* VISTA DE UN SOLO NIVEL (Patilla Norte / Patilla Sur).
           Con una sola columna, `paso` es 0 y la tarjeta quedaba pegada al
           sumidero, con todo el lienzo vacío a la derecha. Se centra la
           columna en el espacio real entre el sumidero y el destino. */
        if (niveles.length === 1) {
            var xSumidero = SUM_X + SUM_W;
            var xDestino = DEST_X - DEST_W / 2;
            colX[niveles[0]] = xSumidero + (xDestino - xSumidero) / 2;
        }

        /* ---- Carriles: una fila por línea completa ---- */
        var carrilY = modelos.map(function (m, i) {
            return LANE_Y0 + i * LANE_H + LANE_H / 2;
        });

        var altoTotal = LANE_Y0 + modelos.length * LANE_H + 28;

        /* ---- Nodos: una entrada por bomba ÚNICA ---- */
        var nodos = Object.create(null);
        /* Clave de nodo: codigo de bomba, salvo POSICION VACANTE, que usa la
           clave estable de posicion para no colisionar con la bomba anterior
           ni con otra posicion vacante. */
        function claveNodoEquipo(e) {
            return e.vacante ? ("VAC:" + (e.posicionClave || (e.lineaTramo || "") + "|" + (e.nivel || ""))) : e.codigo;
        }
        modelos.forEach(function (m, i) {
            m.equipos.forEach(function (e) {
                var nivel = nivelTexto(e.nivel, e.posicion);
                var claveN = claveNodoEquipo(e);
                var n = nodos[claveN];
                if (!n) {
                    n = nodos[claveN] = {
                        codigo: e.codigo,
                        claveNodo: claveN,
                        vacante: !!e.vacante,
                        posicionClave: e.posicionClave || "",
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

        /* ---- NODOS DE CONVERGENCIA (`hito`) ----
           Laguna Norte en ANNEX: es un punto hidráulico, no un equipo. Se
           dibuja UNA vez en la columna de su nombre y en el promedio de los
           carriles que llegan a él, igual que una bomba compartida. Su clave
           va con prefijo para no colisionar con ningún código de bomba. */
        modelos.forEach(function (m, i) {
            var h = m.hito;
            if (!h || !h.nombre) return;
            var claveH = "HITO:" + h.nombre;
            var n = nodos[claveH];
            if (!n) {
                n = nodos[claveH] = {
                    codigo: "",
                    claveNodo: claveH,
                    esHito: true,
                    nombreHito: h.nombre,
                    vacante: false,
                    posicionClave: "",
                    nivel: h.nombre,
                    x: colX[h.nombre] != null ? colX[h.nombre] : COL_X0,
                    y: carrilY[i],
                    lineas: [],
                    equipo: null,
                    compartida: false
                };
            }
            if (n.lineas.indexOf(i) === -1) n.lineas.push(i);
        });
        Object.keys(nodos).forEach(function (k) {
            var n = nodos[k];
            if (!n.esHito) return;
            if (n.lineas.length > 1) {
                var sumaH = 0;
                n.lineas.forEach(function (i) { sumaH += carrilY[i]; });
                n.y = sumaH / n.lineas.length;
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

        /* ---- Secuencia ordenada de nodos por línea ----
           El hito se intercala ANTES de la bomba que declara `antesDe`: así la
           tubería de L1 y L2 llega a Laguna Norte y desde Laguna Norte sale una
           sola conexión hacia la bomba compartida (185). */
        var secuencias = modelos.map(function (m) {
            var seq = [];
            var claveHito = m.hito && m.hito.nombre ? ("HITO:" + m.hito.nombre) : "";
            var puestoHito = false;
            m.equipos.forEach(function (e) {
                var k = claveNodoEquipo(e);
                if (claveHito && !puestoHito && m.hito.antesDe
                    && String(e.codigo) === String(m.hito.antesDe)) {
                    if (!seq.length || seq[seq.length - 1] !== claveHito) seq.push(claveHito);
                    puestoHito = true;
                }
                if (seq.length && seq[seq.length - 1] === k) return;
                seq.push(k);
            });
            /* Si `antesDe` no coincide con ninguna bomba, el hito va al final:
               es el punto de convergencia antes del destino. */
            if (claveHito && !puestoHito && (!seq.length || seq[seq.length - 1] !== claveHito)) {
                seq.push(claveHito);
            }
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
            /* El hito no tiene tarjeta: es una pastilla estrecha. Su borde se
               calcula con su propio ancho para que la tubería no quede
               flotando a 84 px del nodo. */
            var ancho = n.esHito ? HITO_W : TARJETA_W;
            return salida
                ? { x: n.x + ancho / 2, y: n.y, tipo: n.esHito ? "hito" : "bomba" }
                : { x: n.x - ancho / 2 - 2, y: n.y, tipo: n.esHito ? "hito" : "bomba" };
        }

        function dTramo(x1, y1, x2, y2) {
            if (Math.abs(y2 - y1) < 1) {
                return "M" + x1 + "," + y1 + " L" + x2 + "," + y2;
            }
            var mx = (x1 + x2) / 2;
            return "M" + x1 + "," + y1 + " C" + mx + "," + y1
                + " " + mx + "," + y2 + " " + x2 + "," + y2;
        }

        /* ---- Estado DERIVADO de cada línea (v14.85) ----
           El color de la tubería ya no es decorativo: sale del estado de la
           línea, calculado con `SPApi.estadoLineaDesdeBombas()` — la MISMA
           regla que usa el mapa. Verde solo si el 100 % de sus bombas están
           operativas; ámbar si alguna está en Standby; rojo si alguna está en
           Down. La indentidad de la tubería la da el pill `L1`/`L2`/`L3`.
           OJO: este estado es de la LÍNEA y no se propaga a las bombas. */
        estadosLineaActuales = modelos.map(function (m) { return estadoDeLineaModelo(m); });

        var partes = [];

        /* ---- defs: una punta de flecha por color de estado + degradados ---- */
        var defs = ['<defs>'];
        Object.keys(COLORES_ESTADO_LINEA).forEach(function (k) {
            var c = COLORES_ESTADO_LINEA[k];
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

            /* Estado del tramo = el PEOR de las líneas que lo comparten: una
               tubería por la que pasa una línea Down no puede verse verde.
               El flujo solo se anima si TODAS las líneas del tramo están
               operativas (agua circulando de verdad). */
            var claveTramo = peorEstadoLinea(ar.lineas.map(function (i) {
                return estadoLineaActual(i).clave;
            }));
            var color = COLORES_ESTADO_LINEA[claveTramo] || COLORES_ESTADO_LINEA.sin;
            var enFlujo = ar.lineas.every(function (i) { return estadoLineaActual(i).flujo === true; });

            var d = dTramo(a.x, a.y, b.x, b.y);

            partes.push('<path class="rd-tramo-halo" d="' + d + '" stroke="' + color
                + '" stroke-width="' + (compartido ? 10 : 8)
                + '" stroke-opacity="0.22" fill="none" stroke-linecap="round"/>');
            partes.push('<path class="rd-tuberia" d="' + d + '" stroke="' + color
                + '" stroke-width="' + (compartido ? 5 : 3.5)
                + '" fill="none" stroke-linecap="round"/>');

            /* Capa de flujo: animada solo en Operativo; en Standby queda un
               punteado suave inmóvil (disponible en espera) y en Down un
               trazo de alerta discontinuo bien contrastado (paro). */
            var claseFlujo = "rd-flujo is-" + claveTramo
                + (enFlujo ? " is-flujo" : " is-quieto");
            partes.push('<path class="' + claseFlujo + '" d="' + d
                + '" stroke="' + color + '" stroke-width="' + (compartido ? 3 : 2.2)
                + '" fill="none" stroke-linecap="round" marker-end="url(#'
                + idMarcador(color) + ')"/>');

            /* Pastilla con el identificador de la línea en el punto medio.
               Se tiñe suavemente con el color de su estado para no perder la
               identidad `L1` / `L2` / `L3` cuando varias comparten color. */
            if (b.x - a.x > 84) {
                var etq = compartido
                    ? ar.lineas.map(function (i) {
                        return modelos[i].esquema || modelos[i].id;
                    }).join(" / ")
                    : (modelos[ar.lineas[0]].esquema || modelos[ar.lineas[0]].id);
                var mx = (a.x + b.x) / 2;
                var my = (a.y + b.y) / 2;
                var w = Math.max(26, String(etq).length * 5.6 + 16);
                partes.push('<g class="rd-etq-tramo" pointer-events="none" data-estado="'
                    + claveTramo + '">'
                    + '<rect x="' + (mx - w / 2) + '" y="' + (my - 20) + '" width="' + w
                    + '" height="16" rx="8" fill="' + color + '" fill-opacity="0.14" stroke="'
                    + color + '" stroke-width="1"/>'
                    + '<text x="' + mx + '" y="' + (my - 8.5) + '" text-anchor="middle" fill="'
                    + color + '">'
                    + escapar(etq) + "</text></g>");
            }
        });

        /* ---- Bloques de sumidero, uno por grupo de destino ---- */
        destinos.forEach(function (nombre) {
            var g = grupos[nombre];
            partes.push(bloqueSumidero(SUM_X, g.y - SUM_H / 2, SUM_W, SUM_H,
                nombreGrupo(g.lineas, modelos), nombreTajo(estado.tajo)));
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
            if (n.esHito) { partes.push(nodoHito(n)); return; }
            partes.push(tarjetaBomba(n));
        });

        svg.setAttribute("viewBox", "0 0 " + ANCHO + " " + altoTotal);
        svg.innerHTML = partes.join("");

        /* El SVG real ya está en el DOM: se retira el esqueleto en el MISMO
           frame para que el ojo no vea ni un parpadeo intermedio. */
        ocultarEsqueletoDiagrama();

        aplicarZoom();
        enlazarLienzo(svg);

        mostrarEstado("ok", "");
        pintarAvance();
    }

    /* Rótulo del grupo: TODAS las líneas del sector, separadas por «·».
       Antes se colapsaba un rango consecutivo en «L1 – L3», lo que ocultaba
       L4, L5 y L6 de EWP y daba la impresión de que el tajo tenía menos líneas
       de las reales. Ahora se enumeran una por una. */
    function nombreGrupo(indices, modelos) {
        var ids = [];
        indices.forEach(function (i) {
            var m = modelos[i];
            if (!m) return;
            var nombre = m.esquema || m.id;
            if (nombre && ids.indexOf(nombre) === -1) ids.push(nombre);
        });
        return ids.join(" · ");
    }

    /* Acorta un texto sin partir palabras a la mitad. */
    function acortar(txt, max) {
        var s = String(txt == null ? "" : txt).trim();
        if (s.length <= max) return s;
        return s.slice(0, max - 1).replace(/[\s,.]+\S*$/, "") + "…";
    }

    /* Nodo de CONVERGENCIA (hito): Laguna Norte en ANNEX.
       No es un equipo y no se puede reportar: es el punto donde las dos
       líneas se unen y desde el cual sale una sola tubería hacia la bomba
       compartida. Se dibuja como una pileta compacta, con el mismo lenguaje
       visual del sumidero pero sin líneas asociadas. */
    function nodoHito(n) {
        var w = HITO_W;
        var h = HITO_H;
        var x = n.x - w / 2;
        var y = n.y - h / 2;
        return '<g class="rd-hito" pointer-events="none">'
            + '<title>' + escapar("Convergencia · " + n.nombreHito) + "</title>"
            + '<rect class="rd-sup-caja" x="' + x + '" y="' + y + '" width="' + w
            + '" height="' + h + '" rx="12"/>'
            + '<ellipse cx="' + (x + w / 2) + '" cy="' + (y + h - 14) + '" rx="'
            + (w / 2 - 10) + '" ry="11" fill="url(#rd-laguna)" stroke="#00649E" '
            + 'stroke-width="1.2"/>'
            + '<text class="rd-sup-nombre" x="' + (x + w / 2) + '" y="' + (y + 18)
            + '" text-anchor="middle">' + escapar(acortar(n.nombreHito, 15)) + "</text>"
            + "</g>";
    }

    /* Sumidero: pileta con espejo de agua, el NOMBRE DEL TAJO y TODAS las
       líneas que alimentan ese grupo.

       Antes el rótulo era «Sumidero / L1 – L3», lo que hacía pensar que el tajo
       solo tenía dos o tres líneas (el rango ocultaba L4, L5 y L6 de EWP). Con
       muchas líneas el texto se reparte en dos renglones para no salirse de la
       caja; el nombre del tajo va arriba y en negrita porque es el dato que
       identifica el conjunto. */
    function bloqueSumidero(x, y, w, h, grupo, tajo) {
        var lineas = String(grupo == null ? "" : grupo).split(/\s*·\s*/)
            .filter(function (s) { return !!s; });
        /* Se prueba primero la disposición en UN renglón; si el texto no cabe,
           se reparte en dos, y si tampoco, en tres. */
        var renglones;
        var anchoMax = w - 16;
        var intentos = [lineas.length,
            Math.ceil(lineas.length / 2),
            Math.ceil(lineas.length / 3)];
        for (var t = 0; t < intentos.length; t++) {
            var por = Math.max(1, intentos[t]);
            var prueba = [];
            for (var i = 0; i < lineas.length; i += por) {
                prueba.push(lineas.slice(i, i + por).join(" · "));
            }
            /* Ancho aproximado del texto en px de dibujo: la fuente del grupo
               es de 7.5 px y cada carácter ronda 4.1 px. */
            var cabe = prueba.every(function (r) { return r.length * 4.1 <= anchoMax; });
            if (cabe || t === intentos.length - 1) { renglones = prueba; break; }
        }
        if (!renglones) renglones = [];

        var nombreTajoTxt = String(tajo == null ? "" : tajo).trim();

        var yNombre = y + 18;
        var ySub = yNombre + 11;
        var yAgua = ySub + Math.max(0, renglones.length - 1) * 9 + 8;
        var textoGrupo = renglones.map(function (r, k) {
            return '<text class="rd-sup-grupo" x="' + (x + w / 2) + '" y="'
                + (ySub + k * 9) + '" text-anchor="middle">' + escapar(r) + "</text>";
        }).join("");

        return '<g class="rd-sup" pointer-events="none">'
            + '<title>' + escapar("Sumidero · " + (nombreTajoTxt || "sin tajo")
                + (grupo ? " · líneas " + grupo : "")) + "</title>"
            + '<rect class="rd-sup-caja" x="' + x + '" y="' + y + '" width="' + w
            + '" height="' + h + '" rx="14"/>'
            + '<path d="M' + (x + 12) + "," + yAgua + " Q" + (x + 30) + "," + (yAgua - 10)
            + " " + (x + 48) + "," + yAgua + " T" + (x + w - 12) + "," + yAgua
            + " L" + (x + w - 12) + "," + (y + h - 12) + " Q" + (x + w - 12) + ","
            + (y + h - 6) + " " + (x + w - 18) + "," + (y + h - 6)
            + " L" + (x + 18) + "," + (y + h - 6) + " Q" + (x + 12) + "," + (y + h - 6)
            + " " + (x + 12) + "," + (y + h - 12) + ' Z" fill="url(#rd-agua)"/>'
            + '<path d="M' + (x + 14) + "," + (yAgua + 2) + " Q" + (x + 32) + ","
            + (yAgua - 6) + " " + (x + 50) + "," + (yAgua + 2) + " T" + (x + w - 14)
            + "," + (yAgua + 2)
            + '" fill="none" stroke="#00649E" stroke-width="2" stroke-linecap="round"/>'
            + '<text class="rd-sup-nombre" x="' + (x + w / 2) + '" y="' + yNombre
            + '" text-anchor="middle">' + escapar(nombreTajoTxt || "Sumidero") + "</text>"
            + textoGrupo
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
           SharePoint; manda la cola: aún no está reportada.
           En modo «estado» también cuenta un reporte en vivo de esta tablet
           (`reportesEstado`), que vive en un mapa aparte para no simular un
           cierre de horas inexistente. */
        var enCola = estaEnCola(n.codigo);
        /* FECHA HISTÓRICA: `reg` es el cierre de horas del turno. Solo existe
           si `resolverEstadoBombaEnFecha` encontró una fila de
           `BomRegistrosForm` para esa fecha Y ese turno. Un mero reporte de
           estado NO enciende «✓ Reportada»: la captura de horas del turno
           sigue pendiente aunque el equipo tenga estado. */
        var fechaHist = esFechaHistorica(estado.fecha) ? fechaOperativaISO(estado.fecha) : "";
        var reg = enCola ? null
            : (fechaHist
                ? (e.reportadoTurno ? { turno: normalizarTurno(estado.turno) || "Turno" } : null)
                : (estado.registros[n.codigo]
                    || (estado.modo === "estado"
                        ? (estado.reportesEstado || {})[n.codigo] : null) || null));
        var nEstado = normalizarEstado(e.estado);
        var color = COLORES[nEstado] || COLORES["sin estado"];
        /* «No reportado»: la bomba no tiene NINGÚN registro en la fecha
           histórica consultada. Se pinta en gris muy claro tirando a blanco y
           el badge dice «No reportado», nunca el estado de hoy ni «Pendiente»
           (que significa «aún no lo has guardado tú»). */
        var esNoRep = !!e.noReportado;
        if (esNoRep) color = COLOR_NO_REPORTADO.fg;
        /* CONDICIÓN ADMINISTRATIVA: una bomba en proceso no está «sin
           estado». Presentarla así hacía creer que solo faltaba reportarla,
           cuando en realidad no puede capturar horas todavía. */
        var esProceso = !!(e.estadoEstacion && window.SPApi
            && typeof SPApi.esBombaEnProceso === "function"
            && SPApi.esBombaEnProceso(e.estadoEstacion));
        if (esProceso) {
            color = COLORES["en proceso"] || color;
        }
        /* La banda de la tarjeta mide ~136 px: ahí no cabe la etiqueta
           completa. El nombre largo va en el title y el aria-label. */
        var etqEstado = esProceso
            ? "Pendiente de comisionamiento"
            : (esNoRep ? ETQ_NO_REPORTADO : etiquetaEstado(e.estado));
        var etqCorta = esProceso ? "Sin comisionar" : etqEstado;
        var compartida = n.compartida && e.compartida !== false && n.lineas.length > 1;

        var x = n.x - TARJETA_W / 2;
        var y = n.y - TARJETA_H / 2;

        var nombres = modelos_esquemas(n.lineas);
        var lineaTxt = nombres.join(" / ");

        var partes = [];
        partes.push('<g class="rd-bomba" data-bomba="' + escapar(n.codigo) + '" '
            + 'tabindex="0" role="button" '
            + 'aria-label="' + escapar("Bomba " + n.codigo + ", "
                + etqEstado
                + (reg ? ", ya reportada" : ", pendiente de registro")) + '">');
        partes.push("<title>" + escapar("Bomba " + n.codigo + " · " + lineaTxt
            + " · Nivel " + n.nivel + " · "
            + etqEstado
            + (reg
                ? " · " + (normalizarTurno(reg.turno) || "Día completo")
                : " · Pendiente de registro")) + "</title>");

        /* Cuerpo limpio. Con «No reportado» el fondo va en gris muy claro
           tirando a blanco, para que la tarjeta no compita con las que sí
           tienen estado ese día. */
        partes.push('<rect class="rd-tarjeta' + (esNoRep ? " is-noreportado" : "")
            + '" x="' + x + '" y="' + y + '" width="'
            + TARJETA_W + '" height="' + TARJETA_H + '" rx="16"'
            + (esNoRep ? ' fill="' + COLOR_NO_REPORTADO.bg
                + '" stroke="' + COLOR_NO_REPORTADO.borde + '" stroke-width="1"' : "")
            + "/>");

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
        /* TIPO DE MOTOR en la tarjeta del diagrama: etiqueta discreta arriba a
           la derecha, junto al código, para verse SIN abrir la bomba. Solo se
           pinta si hay tipo identificado (Eléctrica o Diésel); si no, el espacio
           queda vacío: nada de interrogación, guion ni «Sin definir». */
        (function () {
            var etqMot = etiquetaMotorFormulario(n.codigo);
            if (!etqMot) return;
            partes.push('<text class="rd-tarjeta-motor '
                + (etqMot === "Diésel" ? "is-diesel" : "is-electrica")
                + '" x="' + (x + TARJETA_W - 12) + '" y="' + (y + 17)
                + '" text-anchor="end">' + escapar(etqMot) + "</text>");
        })();
        partes.push('<text class="rd-tarjeta-linea' + (compartida ? " is-compartida" : "")
            + '" x="' + (x + 48) + '" y="' + (y + 42) + '">'
            + escapar(compartida
                ? lineaTxt + " • Compartida"
                : "Línea " + acortar(lineaTxt, 14)) + "</text>");

        /* Banda interna: estado + origen del dato.
           En modo «estado» el dato de la derecha es la HORA REAL del último
           cambio (no el turno): es un reporte en vivo y lo que importa es
           cuándo se reportó.
           OJO: la hora NO se toma de `reg.fecha` (`FECHA_CAPTUTA`), porque esa
           columna guarda la FECHA OPERATIVA a las 05:00 UTC —medianoche en
           Bogotá— y la tarjeta mostraba siempre «12 a. m.». La hora real del
           veredicto vigente está en `e.estadoFecha`. */
        partes.push('<rect x="' + (x + 12) + '" y="' + (y + 50) + '" width="'
            + (TARJETA_W - 24) + '" height="20" rx="6" fill="' + escapar(color)
            + '" fill-opacity="0.12"/>');
        partes.push('<circle cx="' + (x + 22) + '" cy="' + (y + 60) + '" r="3.2" fill="'
            + escapar(color) + '"/>');
        partes.push('<text class="rd-tarjeta-estado-txt" x="' + (x + 31) + '" y="'
            + (y + 63.5) + '" fill="' + escapar(color) + '">'
            + escapar(etqCorta) + "</text>");
        /* Etiqueta DERECHA de la franja de estado. Regla estricta (v14.80):
             · Nunca se muestra «Vigente ref.»: sin dato, el espacio queda en
               blanco.
             · Solo se muestra hora si el reporte es del DÍA ACTIVO (la fecha
               operativa seleccionada en `America/Bogota`). Una bomba sin
               reporte hoy deja el espacio en blanco aunque herede el color de
               un día anterior.
             · Cierre de horas (`BomRegistrosForm`): «Turno · HH:MM».
             · Estado en vivo (`BomBitacoraEstados`): en modo horas
               «En vivo · HH:MM»; en modo estado solo «HH:MM».
           `e.estadoFecha` es la hora REAL del veredicto vigente (no
           `FECHA_CAPTUTA`, que guarda la fecha operativa a medianoche). */
        var txtDerecha = "";
        var fechaHistTxt = esFechaHistorica(estado.fecha) ? fechaOperativaISO(estado.fecha) : "";
        var diaActivo = fechaCorteActiva() || fechaHistTxt || estado.fecha || hoyBogota();
        var diaVigente = diaBogotaDe(e.estadoFecha);
        var esDeHoy = !!diaVigente && diaVigente === diaActivo;

        if (esNoRep) {
            /* Sin registro en la fecha histórica: la derecha queda vacía. */
            txtDerecha = "";
        } else if (fechaHistTxt) {
            /* FECHA HISTÓRICA: PROHIBIDO «En vivo».
               Si el evento cayó en la madrugada del día siguiente (turno
               nocturno) se antepone la fecha corta para no confundirlo con la
               tarde del mismo día operativo. */
            if (reg) {
                var turnoTxtH = reg.turno || "Turno";
                txtDerecha = turnoTxtH;
            } else if (e.estadoFecha) {
                var diaEv = diaBogotaDe(e.estadoFecha);
                var horaEv = horaCorta(e.estadoFecha);
                if (diaEv && diaEv > fechaHistTxt && horaEv) {
                    var pd = diaEv.split("-");
                    txtDerecha = pd[2] + "/" + pd[1] + " · " + horaEv;
                } else {
                    txtDerecha = horaEv || "";
                }
            } else {
                txtDerecha = "";
            }
            /* REPORTADO FUERA DE TURNO. Se está capturando sobre una fecha ya
               cerrada: el dato es válido pero no pertenece al turno en curso.
               Se dice explícitamente para que nadie lo confunda con una
               captura extemporánea ni con el estado vivo de la bomba. La
               franja mide ~136 px, así que va el texto corto; el turno y la
               hora siguen en el `title` de la tarjeta. */
            if (reg || e.estadoFecha) {
                txtDerecha = "Fuera de turno";
            }
        } else if (!esDeHoy && !reg) {
            /* Sin nada de hoy: espacio en blanco. NUNCA «Vigente ref.». */
            txtDerecha = "";
        } else if (e.estadoOrigen === "bitacora" && esDeHoy) {
            var horaVivo = horaCorta(e.estadoFecha);
            txtDerecha = estado.modo === "estado"
                ? horaVivo
                : (horaVivo ? "En vivo · " + horaVivo : "");
        } else if (reg) {
            var turnoTxt = reg.turno || "24 h";
            var horaCierre = esDeHoy && reg.creado ? horaCorta(reg.creado) : "";
            txtDerecha = horaCierre ? turnoTxt + " · " + horaCierre : turnoTxt;
            if (estado.modo === "estado") {
                txtDerecha = esDeHoy
                    ? horaCorta(e.estadoFecha || reg.creado) : "";
            }
        }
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
        /* Badge de CAPTURA: ✓ Reportada / ⏳ En cola / ○ Pendiente.
           Se mantiene en los DOS modos: en «Reportar estado» sirve para saber
           si el cierre del turno ya se reportó. */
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
        } else if (fechaHist) {
            /* FECHA HISTÓRICA sin cierre de horas de ese turno: la captura NO
               existe. Se dice «No reportado» aunque el equipo sí tenga un
               estado de bitácora: el estado del equipo y la captura de horas
               del turno son dos cosas distintas. Nunca «Pendiente» (que
               significa «aún no lo has guardado hoy»). */
            partes.push('<rect x="' + bx + '" y="' + (y + 73) + '" width="' + bw
                + '" height="17" rx="8.5" fill="' + COLOR_NO_REPORTADO.bg
                + '" stroke="' + COLOR_NO_REPORTADO.borde + '" stroke-width="1"/>');
            partes.push('<text class="rd-captura-txt" x="' + (bx + bw / 2) + '" y="'
                + (y + 84.5) + '" text-anchor="middle" fill="'
                + COLOR_NO_REPORTADO.fg + '">' + ETQ_NO_REPORTADO + '</text>');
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
                var gv = ev.target.closest ? ev.target.closest("[data-bomba-vacante]") : null;
                if (gv) { abrirMontajeVacantePorClave(gv.getAttribute("data-bomba-vacante")); return; }
                var g = ev.target.closest ? ev.target.closest("[data-bomba]") : null;
                if (!g) return;
                abrirModal(g.getAttribute("data-bomba"));
            });
            svg.addEventListener("keydown", function (ev) {
                if (ev.key !== "Enter" && ev.key !== " ") return;
                var gv = ev.target.closest ? ev.target.closest("[data-bomba-vacante]") : null;
                if (gv) { ev.preventDefault(); abrirMontajeVacantePorClave(gv.getAttribute("data-bomba-vacante")); return; }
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
    var canalPestanas = null;     // BroadcastChannel con las demás pestañas

    /* Modo desde la URL. Tres valores válidos:
         ?modo=estado -> reporte de estado en vivo
         ?modo=matriz -> panorámica de todos los tajos
         (ausente)    -> cierre de horas (modo por defecto)
       Cualquier otro valor cae en «horas», nunca en una vista rota. */
    function modoDesdeUrl() {
        try {
            var url = new URL(window.location.href);
            /* ENLACE DIRECTO del correo de alertas: `?bomba=<código>` y/o
               `?evento=<ID>` abren el Reporte Base de Monitoreo, que es donde
               vive la ficha de la bomba con su historial. Manda sobre
               cualquier otro modo. */
            if (url.searchParams.get("bomba") || url.searchParams.get("evento")) {
                return "matriz";
            }
            var m = String(url.searchParams.get("modo") || "").toLowerCase();
            if (m === "estado") return "estado";
            if (m === "matriz") return "matriz";
            return "horas";
        } catch (e) { return "horas"; }
    }

    /* ENLACE DIRECTO AL REPORTE BASE DE MONITOREO
       ------------------------------------------------------------
       Parámetros admitidos (los añade el botón del correo de alertas):
         ?modo=matriz&bomba=<código completo>&evento=<ID de BomBitacoraEstados>
       `bomba` y `evento` son opcionales; si solo viene `bomba` se abre su
       ficha sin destacar ningún evento. Se leen UNA vez al arrancar: no se
       re-resuelven en cada repintado (el usuario puede seguir navegando). */
    var enlaceDirecto = null;

    function leerEnlaceDirecto() {
        try {
            var u = new URL(window.location.href);
            var bomba = String(u.searchParams.get("bomba") || "").trim();
            var evento = Number(u.searchParams.get("evento") || 0);
            /* Enlace de un MOVIMIENTO (correo de montaje/desmontaje):
               `?movimiento=<ID>&bomba=<codigo>`. El movimiento vive en
               BomMovimientosBombas y se muestra en una ficha propia. */
            var movimiento = String(u.searchParams.get("movimiento") || "").trim();
            if (!bomba && !evento && !movimiento) return null;
            return {
                bomba: bomba,
                eventoId: evento > 0 ? evento : 0,
                movimientoId: movimiento,
                /* Ficha abierta y tajo aplicado: se hace una sola vez. */
                aplicado: false,
                cargando: !!evento,
                evento: null,
                previo: null,
                previoTexto: "",
                error: ""
            };
        } catch (e) { return null; }
    }

    /* Introduce en el feed el evento del enlace directo aunque quede fuera de
       la ventana del panel (7 días / hoy / corte). Solo se añade si no está ya
       en la lectura normal; así nunca se duplica. */
    function inyectarEventoEnlace() {
        if (!enlaceDirecto || !enlaceDirecto.evento) return;
        var ev = enlaceDirecto.evento;
        var clave = ev.bomba + "|" + ev.cuando + "|" + ev.estado;
        var existe = bitEventos.some(function (e) {
            if (ev.itemId && Number(e.itemId) === Number(ev.itemId)) return true;
            return e.clave === clave;
        });
        if (!existe) {
            var nuevo = {
                clave: clave,
                bomba: ev.bomba,
                tajo: String(enlaceDirecto.tajo || ev.tajo || ""),
                estado: ev.estado,
                clase: claseMatriz(normalizarEstado(ev.estado)),
                cuando: String(ev.cuando || ""),
                tipo: "estado",
                turno: "",
                horas: null,
                motivoDown: String(ev.motivoDown || ""),
                motivoStandby: String(ev.motivoStandby || ""),
                motivo: "",
                causa: "",
                linea: "",
                observaciones: String(ev.observaciones || ""),
                tecnico: String(ev.tecnico || ""),
                itemId: Number(ev.itemId) || 0,
                enCola: false,
                pendiente: false,
                previo: String(enlaceDirecto.previoTexto || "")
            };
            nuevo.motivo = motivoBitacora(nuevo);
            bitEventos.push(nuevo);
            bitEventos.sort(function (a, b) {
                var ta = instanteDeBit(a.cuando), tb = instanteDeBit(b.cuando);
                if (ta !== tb) return ta - tb;
                return (a.itemId || 0) - (b.itemId || 0);
            });
        }
        /* La marca se recalcula SIEMPRE: solo el evento señalado es el
           destacado, aunque el feed traiga otros de la misma bomba. */
        bitEventos.forEach(function (e) {
            e.destacadoEnlace = !!(ev.itemId && Number(e.itemId) === Number(ev.itemId));
        });
        /* El evento que llega por el enlace es HISTÓRICO: no debe disparar el
           aviso sonoro ni la tarjeta flotante de «cambio nuevo». Se registra
           como ya visto para que `nuevosSinAvisar()` lo ignore. */
        var idEv = Number(ev.itemId) || 0;
        if (idEv) {
            idsNotificados[idEv] = true;
            if (idsVistosBitacora) idsVistosBitacora.add(idEv);
        }
    }

    /* Aviso del panel de historial (bajo el encabezado). */
    function pintarAvisoEnlace(mensaje, ok) {
        var caja = $("[data-rd-bit-aviso]");
        if (!caja) return;
        if (!mensaje) {
            caja.hidden = true;
            caja.textContent = "";
            caja.classList.remove("is-ok");
            return;
        }
        caja.hidden = false;
        caja.textContent = mensaje;
        caja.classList.toggle("is-ok", !!ok);
    }

    /* Tajo al que pertenece una bomba según la topología del mapa. */
    function tajoDeBombaConfig(codigo) {
        var cod = codigoNumerico(codigo);
        var lista = bombasDeTodosLosTajos();
        for (var i = 0; i < lista.length; i++) {
            if (String(lista[i].codigo) === String(cod)) return lista[i].tajo;
        }
        return "";
    }

    /* Resuelve el enlace directo del correo. Se llama UNA vez, cuando ya hay
       datos de SharePoint en memoria (contexto cargado).
         · Fija tajo + bomba en los filtros del panel.
         · Lee el evento por ID (fuera de la ventana de 7 días si hace falta).
         · Resuelve su estado ANTERIOR con el mismo criterio del flujo de
           Power Automate, para no mostrar una transición inventada.
         · Abre la ficha de la bomba y destaca el evento en el historial.
       Si el evento no existe o no se puede leer, se muestra un mensaje claro
       y NO se abre el registro de otra bomba. */
    /* ---------- FICHA DE MOVIMIENTO (enlace directo del correo) ----------
       El correo de movimientos lleva a `Registro-Diario.aspx?movimiento=<ID>`.
       Aqui se lee el movimiento de BomMovimientosBombas y se muestra su
       ficha real: posicion, bomba que sale, bomba que entra, condicion,
       destino, motivo, observaciones, OT, fechas, usuario y resultado. */
    function pintarFichaMovimiento(mov) {
        var modal = $("[data-rd-modal]");
        if (!modal) return;
        if (!mov) {
            modal.innerHTML = '<div class="rd-modal-caja rd-modal-caja-estado" role="document">'
                + '  <div class="rd-modal-head"><div class="rd-modal-head-txt">'
                + '    <h2 class="rd-modal-titulo">Movimiento no disponible</h2>'
                + '    <p class="rd-modal-meta">El movimiento no existe o no se pudo leer.</p>'
                + '  </div><button type="button" class="rd-modal-cerrar" data-rd-cerrar aria-label="Cerrar">'
                + '<i class="fas fa-times" aria-hidden="true"></i></button></div>'
                + '  <div class="rd-modal-pie"><button type="button" class="rd-btn rd-btn-secundario" data-rd-cerrar>Cerrar</button></div>'
                + "</div>";
            modal.hidden = false;
            cerrarDrawerSiAbierto();
            document.body.classList.add("rd-modal-abierto");
            sincronizarCapas();
            return;
        }
        var d = [
            ["Identificador", mov.Title],
            ["Operacion", mov.TipoOperacion],
            ["Posicion", mov.PosicionClave],
            ["Tajo / Linea / Nivel", [mov.Tajo, mov.LineaId, mov.Nivel].filter(Boolean).join(" / ")],
            ["Estacion de bombeo", mov.EstacionBombeo],
            ["Bomba que sale", mov.BombaRetirada],
            ["Bomba que entra", mov.BombaInstalada],
            ["Origen de la entrante", mov.OrigenBombaInstalada],
            ["Condicion al retirar", mov.CondicionRetiro],
            ["Destino", [mov.DestinoTipo, mov.DestinoDetalle || mov.DestinoEstacion].filter(Boolean).join(" | ")],
            ["Motivo", mov.MotivoDescripcion],
            ["Observaciones", mov.Observaciones],
            ["Referencia OT", mov.ReferenciaOT],
            ["Fecha efectiva", mov.FechaEfectiva],
            ["Fecha de registro", mov.FechaRegistro],
            ["Usuario responsable", mov.UsuarioResponsable],
            ["Resultado", mov.Resultado],
            ["Detalle", mov.DetalleResultado],
            ["Correo", mov.CorreoEstado]
        ].filter(function (x) { return x[1]; });
        modal.innerHTML = '<div class="rd-modal-caja rd-modal-caja-estado" role="document">'
            + '  <div class="rd-modal-head"><div class="rd-modal-head-txt">'
            + '    <h2 class="rd-modal-titulo">Movimiento ' + escapar(mov.Title) + '</h2>'
            + '    <p class="rd-modal-meta">' + escapar(mov.TipoOperacion || "") + " ? "
            + escapar(mov.Resultado || "") + '</p>'
            + '  </div><button type="button" class="rd-modal-cerrar" data-rd-cerrar aria-label="Cerrar">'
            + '<i class="fas fa-times" aria-hidden="true"></i></button></div>'
            + '  <div class="rd-modal-cuerpo"><div class="rd-montaje-ficha">'
            + d.map(function (x) {
                return "<div><span>" + escapar(x[0]) + "</span><b>" + escapar(x[1]) + "</b></div>";
            }).join("")
            + "</div></div>"
            + '  <div class="rd-modal-pie"><button type="button" class="rd-btn rd-btn-secundario" data-rd-cerrar>Cerrar</button></div>'
            + "</div>";
        modal.hidden = false;
        modal.removeAttribute("aria-hidden");
        cerrarDrawerSiAbierto();
        document.body.classList.add("rd-modal-abierto");
        sincronizarCapas();
    }

    function resolverEnlaceMovimiento() {
        if (!enlaceDirecto || !enlaceDirecto.movimientoId) return Promise.resolve();
        var api = window.SPApi;
        if (!api || typeof api.getMovimientoBombeo !== "function") return Promise.resolve();
        return api.getMovimientoBombeo(enlaceDirecto.movimientoId).then(function (mov) {
            if (!mov) {
                pintarAvisoEnlace("El movimiento " + enlaceDirecto.movimientoId
                    + " no esta disponible. No se abrio ningun registro.", false);
                return;
            }
            enlaceDirecto.movimiento = mov;
            pintarFichaMovimiento(mov);
        });
    }

    function resolverEnlaceDirecto() {
        if (!enlaceDirecto || enlaceDirecto.aplicado) return Promise.resolve();
        enlaceDirecto.aplicado = true;

        var api = window.SPApi;
        var codigo = String(enlaceDirecto.bomba || "");
        var idEvento = Number(enlaceDirecto.eventoId) || 0;

        var buscarEvento = function () {
            if (!idEvento || !api || typeof api.getEventoBitacoraPorId !== "function") {
                return Promise.resolve(null);
            }
            return api.getEventoBitacoraPorId(idEvento).catch(function (error) {
                enlaceDirecto.error = "No se pudo consultar el evento #" + idEvento
                    + " (" + ((error && error.message) || "sin detalle")
                    + "). Intenta de nuevo en unos segundos.";
                return null;
            });
        };

        /* Enlace de MOVIMIENTO: se resuelve la ficha del movimiento y NO se
           toca el historial de estados. */
        if (enlaceDirecto.movimientoId) {
            return resolverEnlaceMovimiento();
        }

        return buscarEvento().then(function (ev) {
            if (enlaceDirecto.error) {
                pintarAvisoEnlace(enlaceDirecto.error, false);
                return;
            }
            if (idEvento && !ev) {
                pintarAvisoEnlace("El evento #" + idEvento + " ya no está disponible "
                    + "en la bitácora de estados. No se abrió ningún registro.", false);
                return;
            }
            /* El código del EVENTO es la fuente de verdad: si el enlace trae
               una bomba distinta, manda el evento. */
            var cod = codigoNumerico(ev ? String(ev.bomba) : codigo);
            /* El tajo canónico sale de la topología (CONFIG). El `TAJO` de la
               bitácora solo se usa si la bomba no estuviera en el mapa. */
            var tajoConfig = tajoDeBombaConfig(cod);
            if (!cod || !tajoConfig) {
                pintarAvisoEnlace("La bomba " + (cod || "del enlace")
                    + " no está en la topología de bombeo. No se abrió ningún registro.", false);
                return;
            }
            var tajo = tajoConfig;

            enlaceDirecto.evento = ev || null;
            enlaceDirecto.bomba = cod;
            enlaceDirecto.tajo = tajo;

            /* Filtros: tajo + bomba. La fecha se deja en vivo para que el
               evento destacado se vea sin depender del día de hoy. */
            matrizFilTajo = tajo;
            matrizFilBomba = cod;
            matrizFilFecha = "";

            var resolverPrevio = ev
                ? (api && typeof api.getEventoAnteriorBitacora === "function"
                    ? api.getEventoAnteriorBitacora(ev.bomba, ev.cuando, ev.itemId)
                    : Promise.resolve(null))
                : Promise.resolve(null);

            return resolverPrevio.then(function (previo) {
                enlaceDirecto.previo = previo || null;
                enlaceDirecto.previoTexto = previo && previo.estado ? previo.estado : "";

                pintarFiltrosPanel();
                pintarMatriz();
                /* El evento destacado entra YA al feed (aunque la lectura en
                   vivo siga en vuelo) y se vuelve a pintar para que quede
                   visible antes de abrir la ficha. */
                inyectarEventoEnlace();
                if (bitListo) pintarFeedBitacora();
                refrescarBitacora().then(function () {
                    inyectarEventoEnlace();
                    if (bitListo) pintarFeedBitacora();
                    mostrarEventoEnlace(cod, tajo);
                });
            });
        }).catch(function (error) {
            pintarAvisoEnlace("No se pudo resolver el enlace: "
                + ((error && error.message) || error), false);
        });
    }

    /* Pinta la ficha de la bomba con su evento destacado y lleva la vista a
       ella. No roba el foco a la matriz ni recarga la página. */
    function mostrarEventoEnlace(codigo, tajo) {
        var info = buscarBombaDeTajo(tajo, codigo);
        var linea = info && info.lineas && info.lineas.length ? info.lineas[0] : "";
        bitBomba = String(codigo);
        resaltarCeldaMatriz(codigo);
        abrirPopMatriz(codigo, tajo, linea);
        if (enlaceDirecto && enlaceDirecto.evento) {
            pintarAvisoEnlace("Evento #" + enlaceDirecto.evento.itemId
                + " de la bomba " + codigo + " abierto desde el correo.", true);
        }
    }

    /* La URL se actualiza sin recargar: así el QR, el botón Atrás y un
       marcador siguen apuntando al modo correcto. */
    function escribirModoEnUrl(modo) {
        try {
            var u = new URL(window.location.href);
            /* Al cambiar de modo a mano, el enlace directo del correo ya no
               aplica: si se dejaran `bomba`/`evento`, recargar volvería a la
               matriz contra la voluntad del usuario. */
            u.searchParams.delete("bomba");
            u.searchParams.delete("evento");
            if (modo === "estado" || modo === "matriz") u.searchParams.set("modo", modo);
            else u.searchParams.delete("modo");
            window.history.replaceState({}, document.title, u.toString());
        } catch (e) { /* sin URL/history no pasa nada */ }
    }

    /* Aplica el modo a la interfaz. Idempotente y barato: se puede llamar
       al arrancar y en cada cambio en caliente. */
    function aplicarModo(sinRepintar) {
        var esEstado = estado.modo === "estado";
        var esMatriz = estado.modo === "matriz";

        document.body.classList.toggle("rd-modo-estado", esEstado);
        document.body.classList.toggle("rd-modo-matriz", esMatriz);
        /* `<html data-modo>` lo fija el script del <head> antes del primer
           pintado. Se reafirma aquí para que CSS y JS nunca discrepen (por
           ejemplo, si alguien cambia de modo en caliente). */
        try {
            document.documentElement.setAttribute("data-modo", estado.modo);
        } catch (e) { /* sin documentElement no pasa nada */ }

        /* La barra de contexto (tajo / fecha / turno / avance) solo tiene
           sentido en las vistas de captura. En la matriz sobra: es una
           panorámica de TODOS los tajos, no de uno. */
        var barra = document.querySelector(".rd-barra");
        if (barra) barra.hidden = esMatriz;

        /* Campos que solo existen para el cierre de horas. */
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-rd-solo-horas]"),
            function (el) { el.hidden = esEstado || esMatriz; });

        var resumen = $("[data-rd-resumen-vivo]");
        if (resumen) resumen.hidden = !esEstado;

        /* Montaje en vacante: solo en cambio de estado y solo si el perfil
           tiene el permiso. Sin permiso no se crea el boton ni se muestra
           mensaje alguno. */
        reflejarMontajeAcciones();

        /* El diagrama se oculta en matriz; la matriz se oculta fuera de ella. */
        var diagrama = $("[data-rd-diagrama]");
        if (diagrama && esMatriz) diagrama.hidden = true;
        var matriz = $("[data-rd-matriz]");
        if (matriz) matriz.hidden = !esMatriz;

        var marca = $("[data-rd-marca-txt]");
        if (marca) marca.textContent = esMatriz
            ? "Reporte Base Monitoreo"
            : (esEstado
                ? "Registro de estado sistema de bombeo"
                : "Reporte diario de horómetros del sistema de Bombeo");

        /* Navegación del drawer: marca el ítem del modo en curso. Antes había
           un botón único que alternaba texto («Reportar horas operativas» /
           «Reportar estado de bomba») y costaba saber en qué modo estabas. */
        pintarNavModo();

        try { document.title = esMatriz
            ? "Reporte Base Monitoreo — Sistema de Bombeo"
            : (esEstado
                ? "Estado de Bombas · En vivo — Sistema de Bombeo"
                : "Sistema de Bombeo - Superintendencia de Energía | Mina Cerrejón"); }
        catch (e) { /* sin title no pasa nada */ }

        if (!sinRepintar) {
            if (esMatriz) {
                /* Al entrar al panel los selects deben existir ya poblados:
                   primera vez que se abre, `pintarFiltrosPanel` los llena. */
                pintarFiltrosPanel();
                pintarMatriz();
                pintarActualizado();
                refrescarBitacora();
            } else {
                pintarAvance();
                pintarResumenVivo();
                pintarDiagrama();
            }
        }
        /* La pila de notificaciones operativas solo pertenece a matriz:
           se aplica SIN importar de dónde venga el cambio de modo (menú,
           URL, recarga) y sin tocar las pendientes. v17.51: al volver a
           matriz se REPINTA el contenido (no solo la visibilidad), porque
           los eventos que llegaron desde otra vista se registraron en la
           colección de pendientes pero no se reconstruyeron en el DOM. */
        if (esMatriz) {
            try { notifPintar(); } catch (e) { /* se sincroniza abajo */ }
        }
        sincronizarVisibilidadNotificaciones();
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
        var d = String(destino || "").toLowerCase();
        var nuevo = d === "estado" ? "estado" : (d === "matriz" ? "matriz" : "horas");
        if (nuevo === estado.modo) { cerrarDrawer(); return; }

        /* Cortina premium: marca el cambio de modo mientras se repinta. Se
           retira sola al terminar, así que nunca bloquea. */
        mostrarCortina(nuevo === "estado"
            ? "Cambiando a Reportar estado"
            : (nuevo === "matriz"
                ? "Abriendo Reporte Base Monitoreo"
                : "Cambiando a Horas operativas"));

        estado.modo = nuevo;
        escribirModoEnUrl(nuevo);
        cerrarDrawer();
        aplicarModo();

        /* El repintado es sincrónico. `ocultarCortina` aplica un piso de
           220 ms para que la transición se perciba; aquí solo se le cede el
           turno al siguiente frame para no bloquear el pintado. */
        var espera = window.requestAnimationFrame
            ? window.requestAnimationFrame.bind(window)
            : function (fn) { return setTimeout(fn, 16); };
        espera(function () { ocultarCortina(); });

        if (nuevo === "matriz") return;   // la matriz no usa toast de captura
        mostrarToast(nuevo === "estado"
            ? "Modo «Reportar estado»: toca una bomba para reportar su estado."
            : "Modo «Horas operativas»: cierre de turno de 12 h.",
            "info");
    }

    /* ---------- Cortina de cambio de modo ----------
       Una capa translúcida con indicador girando, para que el cambio entre
       «Horas operativas» y «Reportar estado» se sienta como una transición y
       no como un parpadeo. Se mantiene un mínimo visible (220 ms) porque el
       repintado del diagrama es sincrónico y, sin ese piso, la cortina se
       retiraba antes de que el ojo la registrara. Respeta
       `prefers-reduced-motion` desde el CSS. */
    var cortinaTimer = 0;
    var cortinaDesde = 0;
    var MS_CORTINA_MIN = 220;

    function obtenerCortina() {
        var c = document.getElementById("rd-cortina");
        if (c) return c;
        c = document.createElement("div");
        c.className = "rd-cortina";
        c.id = "rd-cortina";
        c.hidden = true;
        c.setAttribute("role", "status");
        c.setAttribute("aria-live", "polite");
        c.innerHTML = '<div class="rd-cortina-caja">'
            + '<span class="rd-cortina-aro" aria-hidden="true"></span>'
            + '<span class="rd-cortina-txt" data-rd-cortina-txt>Cargando…</span>'
            + "</div>";
        document.body.appendChild(c);
        return c;
    }

    function mostrarCortina(texto) {
        try {
            var c = obtenerCortina();
            var t = c.querySelector("[data-rd-cortina-txt]");
            if (t) t.textContent = texto || "Cargando…";
            cortinaDesde = Date.now();
            c.hidden = false;
            if (cortinaTimer) clearTimeout(cortinaTimer);
            /* Red de seguridad: si algo impidiera llegar a `ocultarCortina`,
               la cortina no debe quedarse pegada tapando la app. */
            cortinaTimer = setTimeout(ocultarCortina, 3000);
            /* Doble rAF para que el navegador aplique `hidden = false` antes
               de la transición de opacidad; con un solo frame el navegador
               colapsa ambos estados y no se ve el fundido. */
            var raf = window.requestAnimationFrame
                ? window.requestAnimationFrame.bind(window)
                : function (fn) { return setTimeout(fn, 16); };
            raf(function () { raf(function () { c.classList.add("is-visible"); }); });
        } catch (e) { /* la cortina nunca debe romper el cambio de modo */ }
    }

    function ocultarCortina() {
        try {
            var c = document.getElementById("rd-cortina");
            if (!c) return;
            /* Piso de visibilidad: si el repintado fue instantáneo se espera
               lo que falta para que la transición se perciba. */
            var transcurrido = Date.now() - cortinaDesde;
            if (transcurrido < MS_CORTINA_MIN) {
                if (cortinaTimer) clearTimeout(cortinaTimer);
                cortinaTimer = setTimeout(ocultarCortina, MS_CORTINA_MIN - transcurrido);
                return;
            }
            if (cortinaTimer) { clearTimeout(cortinaTimer); cortinaTimer = 0; }
            c.classList.remove("is-visible");
            setTimeout(function () {
                if (c && !c.classList.contains("is-visible")) c.hidden = true;
                /* v17.51: al TERMINAR la transición se resincroniza la pila de
                   notificaciones operativas. Al volver a Reporte Base Monitoreo
                   la cortina sigue visible durante este tramo, y
                   `puedeMostrarNotificacionesOperativas()` la considera una
                   transición activa: si no se resincroniza aquí, la
                   notificación permanecía oculta después de que la cortina
                   desaparecía. `notifPintar()` repinta contador/tarjetas y
                   conserva el estado minimizado; no suena nada. */
                if (!c || c.hidden) {
                    try {
                        if (typeof notifPintar === "function") notifPintar();
                        else if (typeof sincronizarVisibilidadNotificaciones === "function") {
                            sincronizarVisibilidadNotificaciones();
                        }
                    } catch (e) { /* la pila nunca debe romper el cierre de la cortina */ }
                }
            }, 200);
        } catch (e) { /* idem */ }
    }

    function enlazarModo() {
        /* v17.77 — el cajón usa la navegación agrupada del componente único
           (MenuGlobal). Si el componente está cargado, se sustituye la lista
           plana por los grupos; los modos en caliente siguen siendo los mismos
           botones con `data-rd-nav-modo`. */
        var drawer = document.getElementById("rd-drawer");
        if (drawer && window.MenuGlobal && typeof window.MenuGlobal.prepararDrawer === "function") {
            window.MenuGlobal.prepararDrawer(drawer, estado.modo || "horas");
        }
        /* Los ítems de NAVEGACIÓN manejan el cambio en caliente. */
        enlazarNavModo();
        if (window.MenuGlobal && typeof window.MenuGlobal.marcarActivo === "function") {
            window.MenuGlobal.marcarActivo(document.getElementById("rd-drawer"), estado.modo || "horas");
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
        var cuenta = { operativo: 0, standby: 0, down: 0, otro: 0, noreportado: 0 };
        (estado.bombas || []).forEach(function (b) {
            /* Con fecha histórica manda el resolutor único: una bomba sin
               registros ese día cuenta como «No reportado», no como el estado
               de hoy. */
            if (b.noReportado) { cuenta.noreportado++; return; }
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
            + cuenta.down + " Down</span>"
            + (cuenta.noreportado
                ? '<span class="rd-rv-nr"><i class="rd-dot rd-dot-sin"></i>'
                    + cuenta.noreportado + " " + ETQ_NO_REPORTADO + "</span>"
                : "");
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
                hour: "numeric", minute: "2-digit", hour12: true,
                timeZone: "America/Bogota"
            });
        } catch (e) { return ""; }
    }

    /* Día calendario (YYYY-MM-DD) en America/Bogotá de un instante ISO.
       Se usa para NO mostrar horas de días pasados en la tarjeta: si el
       estado vigente viene de ayer, el espacio de la hora queda en blanco. */
    function diaBogotaDe(iso) {
        if (!iso) return "";
        var t = new Date(iso).getTime();
        if (isNaN(t)) return "";
        try {
            return new Intl.DateTimeFormat("en-CA", {
                timeZone: "America/Bogota",
                year: "numeric", month: "2-digit", day: "2-digit"
            }).format(new Date(t));
        } catch (e) { return ""; }
    }

    /* ============================================================
       FECHA LOCAL (America/Bogota, UTC-5)
       ------------------------------------------------------------
       Un reporte guardado a las 8:00 p. m. de ayer en Colombia ya es
       `01:00Z` del día siguiente en UTC. Comparar por el día UTC lo
       asignaba al día equivocado: al filtrar ayer la bomba no aparecía, y
       al filtrar hoy aparecía con un estado que aún no se había reportado.

       `fechaLocalISO()` normaliza CUALQUIER valor (`Created`, `FECHA`,
       `FECHA_OPERATIVA`, `FechaHora`, un `Date` o un ISO completo) al día
       calendario de Colombia. Si ya llega como `YYYY-MM-DD` se devuelve tal
       cual: es el contrato del filtro y evita reinterpretarlo.
       ============================================================ */
    function fechaLocalISO(valor) {
        if (valor == null || valor === "") return "";
        if (valor instanceof Date) {
            return isNaN(valor.getTime()) ? "" : diaBogotaDe(valor.toISOString());
        }
        var s = String(valor).trim();
        if (!s) return "";
        /* Ya es un día calendario: no se reinterpreta con zona horaria. */
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
        var t = new Date(s).getTime();
        if (isNaN(t)) return "";
        return diaBogotaDe(new Date(t).toISOString());
    }

    /* Día de HOY en Colombia. Se calcula en cada llamada (no se cachea) para
       que la app no se quede «en ayer» si la tablet pasa la medianoche
       encendida. */
    function hoyLocalISO() {
        return fechaLocalISO(new Date().toISOString());
    }

    /* ============================================================
       DÍA OPERATIVO (06:00 a. m. → 05:59:59 a. m. del día siguiente)
       ------------------------------------------------------------
       La operación no cierra a medianoche: un turno `Nocturno` empieza a las
       18:00 y termina a las 05:59 del día calendario siguiente. Si se agrupa
       por día calendario, la madrugada se parte en dos fechas y un reporte de
       las 02:15 del 03/12 cae en un día operativo distinto del turno al que
       pertenece.

       `fechaOperativaISO()` resta 6 horas a la hora de Bogotá y toma la
       fecha: así todo lo ocurrido entre las 06:00:00 de `D` y las 05:59:59 de
       `D+1` devuelve `D`. Cubre exactamente un `Diurno` (06:00–17:59) más un
       `Nocturno` (18:00–05:59) sin cortar la madrugada.
       ============================================================ */
    function fechaOperativaISO(valorFecha) {
        if (valorFecha == null || valorFecha === "") return "";
        var s = (valorFecha instanceof Date)
            ? valorFecha.toISOString() : String(valorFecha).trim();
        if (!s) return "";

        /* Ya es un día operativo (`YYYY-MM-DD`): no se reinterpreta. */
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

        var t = new Date(s).getTime();
        if (isNaN(t)) return "";

        /* Se obtiene la hora local de Bogotá como si fuera UTC para poder
           restar 6 h sin saltos de zona horaria. */
        var partes = null;
        try {
            var fmt = new Intl.DateTimeFormat("en-CA", {
                timeZone: "America/Bogota",
                year: "numeric", month: "2-digit", day: "2-digit",
                hour: "2-digit", minute: "2-digit", second: "2-digit",
                hour12: false
            }).formatToParts(new Date(t));
            partes = {};
            fmt.forEach(function (x) { partes[x.type] = x.value; });
        } catch (e) { return fechaLocalISO(s); }
        if (!partes || !partes.year) return fechaLocalISO(s);

        var hh = Number(partes.hour) % 24;
        var comoUtc = Date.UTC(Number(partes.year), Number(partes.month) - 1,
            Number(partes.day), hh, Number(partes.minute), Number(partes.second));
        return new Date(comoUtc - 6 * 3600000).toISOString().slice(0, 10);
    }

    /* Día operativo actual. */
    function hoyOperativoISO() {
        return fechaOperativaISO(new Date().toISOString());
    }

    /* Ventana real de un día operativo, en instantes UTC. `desde` es
       `D 06:00:00-05:00` y `hasta` es `D+1 05:59:59.999-05:00`. Se usa tanto
       para el `$filter` REST como para validar cada fila en cliente. */
    function ventanaOperativa(fechaISO) {
        var f = fechaOperativaISO(fechaISO);
        if (!/^\d{4}-\d{2}-\d{2}$/.test(f)) return null;
        var p = f.split("-");
        var y = Number(p[0]), m = Number(p[1]), d = Number(p[2]);
        /* 06:00 en Bogotá = 11:00 UTC del mismo día (UTC-5 sin DST). */
        var inicioMs = Date.UTC(y, m - 1, d, 11, 0, 0);
        /* 05:59:59.999 del día siguiente en Bogotá = 10:59:59.999 UTC. */
        var finMs = Date.UTC(y, m - 1, d + 1, 10, 59, 59, 999);
        return {
            desde: new Date(inicioMs).toISOString(),
            hasta: new Date(finMs).toISOString(),
            inicioMs: inicioMs,
            finMs: finMs
        };
    }

    /* ¿La fecha consultada es HISTÓRICA (anterior a hoy)? Es la única
       condición que activa el modo corte: con la fecha de hoy o sin fecha se
       mantiene el comportamiento en vivo. */
    /* ¿La fecha es histórica? Se compara por DÍA OPERATIVO: durante la
       madrugada (00:00–05:59) la fecha operativa sigue siendo la de ayer,
       así que consultar «ayer» a las 03:00 sigue siendo el día en curso y no
       un corte histórico. */
    function esFechaHistorica(fecha) {
        var f = fechaOperativaISO(fecha);
        if (!f) return false;
        return f < hoyOperativoISO();
    }

    /* Nombre del estado «no reportado». Se usa una sola cadena en toda la app
       para que la vista y los indicadores digan exactamente lo mismo. */
    var ETQ_NO_REPORTADO = "No reportado";

    /* Color de la celda/tarjeta sin dato en una fecha histórica. Gris muy
       claro tirando a blanco: no compite con el gris de «sin estado» del modo
       en vivo ni se confunde con un estado operativo. */
    var COLOR_NO_REPORTADO = { bg: "#f8fafc", fg: "#94a3b8", borde: "#e2e8f0" };

    /* ============================================================
       MODO MATRIZ (?modo=matriz)
       Panorámica de TODOS los tajos en una sola pantalla, estilo tablero de
       monitoreo. No inventa datos: reutiliza exactamente la misma fuente que
       el diagrama —`estado.estadosPorBomba`, resuelto por
       `getEstadoVigentePorBomba()`— y la MISMA función de estado derivado de
       línea (`SPApi.estadoLineaDesdeBombas`), así que el color de una celda
       nunca contradice al del diagrama ni al del mapa.

       Estructura de cada tarjeta de tajo:
         cabecera  → nombre del tajo + mini-conteo «6 · 2 · 1»
         columnas  → una por línea, con su encabezado teñido por estado
         celdas    → bombas apiladas, solo los 3 últimos dígitos
       ============================================================ */

    /* Color de relleno por estado de BOMBA. v17.53 — paleta del rediseño
       (colores suaves con texto oscuro de alto contraste; Down mantiene el
       rojo intenso con texto blanco como máxima prioridad visual). */
    var MATRIZ_COLOR = {
        operativo: { bg: "#E1F5ED", fg: "#005D44" },
        standby: { bg: "#FFF1CD", fg: "#7A5B00" },
        down: { bg: "#C73143", fg: "#FFFFFF" },
        otro: { bg: "#E9EFF4", fg: "#4E677D" }
    };

    /* Color del encabezado de LÍNEA (estado derivado, regla Down > Standby >
       Operativo). Se usan los tonos de la paleta semántica de la app para que
       el encabezado se distinga del bloque de la bomba sin competir con él. */
    var MATRIZ_COLOR_LINEA = {
        down: "#BC3D17",
        standby: "#E8B900",
        operativo: "#30903A",
        proceso: "#6C757D",
        sin: "#6C757D"
    };

    var matrizFiltro = "";       // "" | "operativo" | "standby" | "down"

    /* Filtros de la barra superior del panel.
         matrizFilTajo  → tajo seleccionado ("" = todos)
         matrizFilBomba → código completo de bomba ("" = todas)
         matrizFilFecha → YYYY-MM-DD. Con valor activa el CORTE HISTÓRICO:
                          la matriz muestra el estado de cada bomba al cierre
                          de ese día y el historial, solo los cambios de ese
                          día. Vacío = monitoreo en vivo. */
    var matrizFilTajo = "";
    var matrizFilBomba = "";
    var matrizFilFecha = "";

    /* ---------- CORTE HISTÓRICO (filtro FECHA) ----------
       `histCache` guarda el resultado ya resuelto para la fecha activa:
         porBomba → bomba → { estado, cuando, origen, motivoDown, motivoStandby }
         eventos  → cambios de ese día, en orden ascendente
         fecha    → fecha a la que corresponde ("" = nada cargado)
         cargando → hay una consulta en vuelo

       Se resuelve UNA vez por fecha y se reutiliza en cada repintado: la
       matriz y el historial se pintan muchas veces (filtros, resize, tick) y
       recalcular el corte en cada una sería trabajo tirado. */
    var histCache = { fecha: "", porBomba: {}, eventos: [], cargando: false };
    var histEnCurso = null;      // promesa de la consulta en vuelo

    /* Filas de `BomRegistrosForm` normalizadas como eventos de cierre de
       turno. La lectura es única por sesión (hasta 2000 filas paginadas) y
       se reutiliza para el feed en vivo y para el corte histórico. */
    var histFormCache = null;
    var histFormEnCurso = null;

    /* ---------- Eventos de CIERRE DE HORAS (BomRegistrosForm) ----------
       El historial no debe limitarse a los cambios de estado: en la misma
       bomba también se capturan las horas del turno (Operación / Standby /
       Down), y eso explica igual de bien «qué pasó» con el equipo.

       Se normalizan al MISMO shape que los eventos de bitácora para que el
       feed los pinte sin ramas nuevas. Un cierre lleva `tipo: "horas"` y el
       detalle de las horas; el estado (`estadoActual`) es el que el técnico
       declaró al cerrar, así que también entra en el cálculo del corte.

       `desdeMs`/`hastaMs` acotan por la HORA REAL de captura (`Created`). Se
       usa `Created` y no `FECHA_CAPTUTA` porque la segunda guarda el día
       operativo a medianoche y ordenaría mal las capturas de la madrugada. */
    function cargarFilasFormulario() {
        if (histFormCache) return Promise.resolve(histFormCache);
        if (histFormEnCurso) return histFormEnCurso;
        var api = window.SPApi;
        if (!api || typeof api.getHistoricoForm !== "function" || !api.puedeConsultar()) {
            histFormCache = [];
            return Promise.resolve([]);
        }
        histFormEnCurso = api.getHistoricoForm().then(function (filas) {
            histFormCache = filas || [];
            histFormEnCurso = null;
            return histFormCache;
        }).catch(function () {
            histFormEnCurso = null;
            histFormCache = [];
            return [];
        });
        return histFormEnCurso;
    }

    /* Convierte una fila de `BomRegistrosForm` en un evento del feed.
       Devuelve `null` si la fila no aporta nada (sin bomba o sin estado).

       HORA DEL EVENTO: se usa `Created` (la hora real de captura) SOLO cuando
       cae dentro del día operativo de la fila. Las filas antiguas se cargaron
       en BLOQUE desde un consolidado: en ellas `Created` es la fecha de la
       importación y no la del turno. Para esas se usa el mediodía del día
       operativo (`FECHA_CAPTUTA`), que es un instante dentro del día correcto
       y no inventa una hora que no existe. */
    function eventoDeFormulario(f) {
        var bomba = String(f.estacionId || "").trim();
        if (!bomba) return null;
        var estado = String(f.estadoActual || "").trim();
        var dia = String(f.fecha || "").slice(0, 10);
        var cuando = String(f.creado || "").trim();
        var importada = false;
        if (cuando && dia) {
            var msReal = new Date(cuando).getTime();
            var msDia = new Date(dia + "T12:00:00Z").getTime();
            if (!isNaN(msReal) && !isNaN(msDia)
                && Math.abs(msReal - msDia) > 12 * 3600000) {
                /* El `Created` no pertenece al día operativo: fila importada. */
                cuando = dia + "T12:00:00Z";
                importada = true;
            }
        }
        if (!cuando) cuando = dia ? dia + "T12:00:00Z" : "";
        if (!cuando) return null;
        return {
            clave: "H|" + bomba + "|" + cuando + "|" + (f.turno || ""),
            bomba: bomba,
            tajo: String(f.tajo || ""),
            estado: estado || "sin estado",
            clase: claseMatriz(normalizarEstado(estado)),
            cuando: cuando,
            tipo: "horas",
            turno: String(f.turno || ""),
            legado: !!f.legado,
            importada: importada,
            diaOperativo: dia,
            horas: {
                operacion: f.horasOperacion,
                standby: f.horasStandby,
                down: f.horasDown
            },
            motivoDown: String(f.codigoDown || ""),
            motivoStandby: String(f.codigoStandby || ""),
            motivo: "",
            observaciones: String(f.observaciones || ""),
            tecnico: String(f.cedula || ""),
            itemId: Number(f.itemId) || 0,
            enCola: false,
            pendiente: false,
            previo: ""
        };
    }

    /* Filas del formulario dentro de un rango de instantes. Sin rango
       devuelve las de la ventana reciente (7 días), que es lo que muestra el
       feed en vivo.

       `diaOperativo` (YYYY-MM-DD) acota por el DÍA OPERATIVO de la fila
       (`FECHA_CAPTUTA`), no por la hora real de creación. Es lo correcto para
       el corte histórico: las filas antiguas se cargaron en BLOQUE desde un
       consolidado, así que su `Created` es la fecha de la importación
       (24/11/2026) y no la del turno. Filtrar por hora real metía veinte días
       de cierres dentro del 24/11. */
    function eventosFormularioEn(desdeMs, hastaMs, diaOperativo) {
        return cargarFilasFormulario().then(function (filas) {
            var salida = [];
            (filas || []).forEach(function (f) {
                var ev = eventoDeFormulario(f);
                if (!ev) return;
                var diaOp = String(f.fecha || "").slice(0, 10);
                if (diaOperativo) {
                    if (diaOp !== diaOperativo) return;
                    salida.push(ev);
                    return;
                }
                var ms = new Date(ev.cuando).getTime();
                if (isNaN(ms)) return;
                if (desdeMs != null && ms < desdeMs) return;
                if (hastaMs != null && ms > hastaMs) return;
                salida.push(ev);
            });
            return salida;
        });
    }
    /* Cargados una sola vez: `pintarMatriz` se llama en cada ciclo de 15 s y
       recalcular la lista de bombas de los 5 tajos en cada tick es trabajo
       tirado. */
    var matrizBombasCache = null;

    function bombasDeTodosLosTajos() {
        if (matrizBombasCache) return matrizBombasCache;
        var lista = [];
        var vistos = Object.create(null);
        tajosDisponibles().forEach(function (tajo) {
            var modelo;
            try { modelo = construirModelo(tajo); } catch (e) { return; }
            modelo.bombas.forEach(function (b) {
                var cod = String(b.codigo);
                if (vistos[cod]) return;
                vistos[cod] = true;
                lista.push({ codigo: cod, tajo: tajo });
            });
        });
        lista.sort(function (a, b) {
            return a.codigo.localeCompare(b.codigo, "es", { numeric: true });
        });
        matrizBombasCache = lista;
        return lista;
    }

    /* Etiqueta corta de una celda: SOLO los 3 últimos dígitos, sin guiones ni
       restos de prefijo. Cubre los códigos numéricos (`5000304` → `304`) y los
       que llevan prefijo de posición (`BOM-30` → `30`), donde un `slice(-3)`
       devolvería `-30` con el guion incluido. */
    function cortoCodigo(codigo) {
        var digitos = String(codigo == null ? "" : codigo).replace(/\D/g, "");
        if (digitos) return digitos.slice(-3);
        /* Sin dígitos: se recorta y se limpian los guiones iniciales. */
        return String(codigo == null ? "" : codigo).slice(-3).replace(/^-+/, "");
    }

    function claseMatriz(estadoNorm) {
        if (estadoNorm === "operativo") return "operativo";
        if (estadoNorm === "standby") return "standby";
        if (estadoNorm === "down") return "down";
        return "otro";
    }

    /* ---------- Ventana de historia del REPORTE BASE MONITOREO ----------
       Desde diciembre de 2026 la operación se captura en turnos de 12 h con
       hora real. Todo lo anterior (turnos de 24 h cargados a mano, en bloque
       el 24/11) queda FUERA del Reporte Base Monitoreo: no hay certeza de cuándo se
       ingresó el último dato de cada bomba, así que una celda de noviembre no
       se puede afirmar.

       ALCANCE: solo la matriz y el historial de este panel. El mapa
       (`Bombeo.aspx`), las fichas y los indicadores conservan la historia
       completa, que ahí sí es válida. La fecha vive en
       `CONFIG.registroDiario.panelHistoricoDesde`; con "" se desactiva. */
    function cortePanel() {
        var cfg = window.CONFIG || {};
        var v = String((cfg.registroDiario || {}).panelHistoricoDesde || "").trim();
        return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : "";
    }

    /* ¿El instante ISO cae dentro de la ventana del panel? Sin fecha legible
       no se descarta: es preferible mostrar un dato dudoso que ocultar uno
       bueno por un formato inesperado. */
    function dentroPanel(iso) {
        var corte = cortePanel();
        if (!corte) return true;
        var dia = diaBogotaDe(iso);
        if (!dia) return true;
        return dia >= corte;
    }

    function fechaCorteTexto() {
        var corte = cortePanel();
        if (!corte) return "";
        var p = corte.split("-");
        return p[2] + "/" + p[1] + "/" + p[0];
    }

    /* Estado de una bomba según la fuente ÚNICA. `b` es el equipo del modelo
       de su tajo; se prefiere `estado.estadosPorBomba` porque es el veredicto
       vigente global y no depende de que el tajo esté abierto.

       CON CORTE HISTÓRICO (`matrizFilFecha` con valor) se usa en cambio
       `histCache.porBomba`, resuelto al cierre de esa fecha. El respaldo
       `b.estado` NUNCA se usa en modo histórico: mostraría el estado de hoy
       como si fuera el de un día pasado, que es justo el error que este filtro
       debe evitar. Sin dato histórico la celda queda en gris («sin dato»). */
    function estadoDeBombaMatriz(codigo, respaldo) {
        /* REGLA ÚNICA: la misma función que usan `Horas operativas` y
           `Reportar estado`. Con fecha histórica devuelve el último estado de
           ESE día o «No reportado»; nunca el estado de hoy. */
        if (matrizFilFecha) return resolverEstadoBombaEnFecha(codigo, matrizFilFecha);
        var v = (estado.estadosPorBomba || {})[codigo];
        var crudo = (v && v.estado) || respaldo || "";
        /* FUERA DE LA VENTANA DEL PANEL: el veredicto vigente viene del
           consolidado manual anterior a diciembre, así que no se puede afirmar
           como estado de hoy. En su lugar se muestra el ÚLTIMO ESTADO
           REPORTADO de la bomba (aunque sea antiguo) marcado como tal, en vez
           de dejar un hueco gris: el panel debe leerse de un vistazo y una
           celda vacía no dice nada. Si ni siquiera hay histórico, se devuelve
           vacío y la celda queda como «sin dato». */
        if (v && v.estado && !dentroPanel(v.cuando || v.fecha || "")) {
            var ult = ultimoReportado(codigo);
            if (ult && ult.estado) {
                return {
                    etiqueta: ult.estado,
                    norm: normalizarEstado(ult.estado),
                    cuando: ult.cuando || "",
                    origen: "historico",
                    motivo: ult.motivoDown || ult.motivoStandby || ""
                };
            }
            return { etiqueta: "", norm: normalizarEstado(""), cuando: "",
                origen: "", motivo: "" };
        }
        return {
            etiqueta: crudo,
            norm: normalizarEstado(crudo),
            cuando: (v && v.cuando) || "",
            origen: (v && v.origen) || "",
            motivo: (v && (v.motivoDown || v.motivoStandby)) || ""
        };
    }

    /* Último estado reportado de una bomba FUERA de la ventana del panel.
       Se busca en las dos fuentes que ya están en memoria —bitácora e
       histórico del formulario— y gana el instante más reciente.

       El índice se construye UNA vez para todas las bombas: recorrer las ~2.700
       filas del histórico por cada celda sería O(bombas × filas) en cada
       repintado. Se invalida con `invalidarCachesVista()`. */
    var ultimoReportadoCache = null;

    function ultimoReportado(codigo) {
        var cod = String(codigo || "");
        if (!cod) return null;

        if (!ultimoReportadoCache) {
            var mapa = Object.create(null);
            var considerar = function (bomba, estado, cuando, motivoDown, motivoStandby) {
                var b = String(bomba || "").trim();
                if (!b || !estado) return;
                var ms = new Date(cuando || "").getTime();
                if (isNaN(ms)) ms = 0;
                var previo = mapa[b];
                if (previo && ms <= previo.ms) return;
                mapa[b] = {
                    estado: estado, cuando: cuando || "", ms: ms,
                    motivoDown: motivoDown || "", motivoStandby: motivoStandby || ""
                };
            };
            (bitEventos || []).forEach(function (e) {
                considerar(e.bomba, e.estado, e.cuando, e.motivoDown, e.motivoStandby);
            });
            (histFormCache || []).forEach(function (f) {
                considerar(f.estacionId, f.estadoActual,
                    f.creado || f.fecha, f.codigoDown, f.codigoStandby);
            });
            ultimoReportadoCache = mapa;
        }

        return ultimoReportadoCache[cod] || null;
    }

    /* Nombre del nivel de una bomba para la MATRIZ de monitoreo.
       Devuelve "" cuando no hay nivel Y el tajo no declara sumidero, para que
       el llamador muestre «Nivel no configurado».

       Configuración: `CONFIG.geometria.matrizMonitoreo.nivelSumidero`. Solo
       los tajos listados ahí convierten la ausencia de nivel en «Sumidero»;
       nunca se aplica de forma global ni se inventa una cota. */
    function nivelFilaMatriz(tajo, codigo, nivelModelo) {
        var propio = String(nivelModelo || "").trim();
        if (!propio) propio = nivelConfiguradoBomba(codigo, "");
        /* 1) Nivel específico: se conserva exactamente. */
        if (propio && nivelEsEspecifico(propio)) return propio;
        /* 2) Sin nivel específico: clasificación Sumidero/Embalse del tajo. */
        var clase = clasificarTajo(tajo);
        if (clase) return clase;
        /* 3) Tajo fuera de la clasificación: comportamiento actual. */
        if (propio) return propio;
        var cfg = (window.CONFIG && CONFIG.geometria
            && CONFIG.geometria.matrizMonitoreo
            && CONFIG.geometria.matrizMonitoreo.nivelSumidero) || {};
        var clave = normalizarClaveTajo(tajo);
        for (var k in cfg) {
            if (normalizarClaveTajo(k) === clave) return String(cfg[k]);
        }
        return "";
    }

    /* ---------- CLASIFICACIÓN SUMIDERO / EMBALSE (Base Monitoreo) ----------
       `CONFIG.geometria.matrizMonitoreo.clasificacion` es la única fuente.
       Se compara con `normalizarClaveTajo`, que ya resuelve los alias del
       proyecto (LA-PUENTE/LA PUENTE, RETENCION/LAGUNA RETENCION...).
       Es SOLO presentación: no inventa tajos ni niveles. */
    var NIVEL_GENERICO = /^(fondo|embalse|sumidero)$/i;
    var NIVEL_POR_DEFINIR = /^\[por definir\]$/i;

    function clasificacionMonitoreo() {
        return (window.CONFIG && CONFIG.geometria
            && CONFIG.geometria.matrizMonitoreo
            && CONFIG.geometria.matrizMonitoreo.clasificacion) || null;
    }

    /* Clasificación (Sumidero/Embalse) del tajo, o "" si no está listado. */
    function clasificarTajo(tajo) {
        var cls = clasificacionMonitoreo();
        if (!cls) return "";
        var clave = normalizarClaveTajo(tajo);
        if (!clave) return "";
        var esSumidero = (cls.sumideros || []).some(function (t) {
            return normalizarClaveTajo(t) === clave;
        });
        if (esSumidero) return String(cls.etiquetaSumidero || "Sumidero");
        var esEmbalse = (cls.embalses || []).some(function (t) {
            return normalizarClaveTajo(t) === clave;
        });
        if (esEmbalse) return String(cls.etiquetaEmbalse || "Embalse");
        return "";
    }

    /* ¿El nivel es ESPECÍFICO? Un número con signo opcional (o texto libre
       que no sea genérico ni placeholder). */
    function nivelEsEspecifico(valor) {
        var t = String(valor == null ? "" : valor).trim();
        if (!t) return false;
        if (NIVEL_GENERICO.test(t)) return false;
        if (NIVEL_POR_DEFINIR.test(t)) return false;
        return true;
    }

    /* Etiqueta de nivel que se MUESTRA en Base Monitoreo (regla de prioridad). */
    function etiquetaNivelMonitoreo(tajo, nivel) {
        var s = String(nivel == null ? "" : nivel).trim();
        if (nivelEsEspecifico(s)) return s;
        var clase = clasificarTajo(tajo);
        if (clase) return clase;
        return s;
    }

    /* Agrupa las bombas de un tajo en FILAS por nivel.
       - Columnas: las líneas del tajo, en su orden de flujo.
       - Filas: los niveles presentes, ordenados de Fondo hacia arriba.
       - Una celda sin bomba NO es un estado: es un hueco (`vacia: true`) que
         se pinta neutro, no es interactivo y no cuenta.
       - Un equipo COMPARTIDO (misma bomba en dos líneas del mismo nivel) ocupa
         una sola celda que abarca las dos columnas y se cuenta UNA vez. */
    function filasPorNivelMatriz(t, tajo) {
        var lineas = t.lineas;
        var colIndex = Object.create(null);
        lineas.forEach(function (l, i) { colIndex[l.esquema] = i; });

        /* Mapa nivel → { celdas: [ {col, span, equipo} ] }. Se recorre en el
           orden de las líneas para que la cuadrícula quede alineada. */
        var filas = [];
        var porNivel = Object.create(null);

        var filaDe = function (nivel) {
            if (porNivel[nivel]) return porNivel[nivel];
            var f = { nivel: nivel, celdas: [], orden: nivelOrden(nivel) };
            porNivel[nivel] = f;
            filas.push(f);
            return f;
        };

        lineas.forEach(function (l) {
            var i = colIndex[l.esquema];
            l.equipos.forEach(function (e) {
                var nivel = nivelFilaMatriz(tajo, e.codigo, e.nivel);
                var etiqueta = nivel || "Nivel no configurado";
                var f = filaDe(etiqueta);
                /* ¿Ya hay una celda de este equipo en ESTA fila? Entonces es
                   compartido: se amplía el span en vez de duplicarlo. */
                var previa = null;
                f.celdas.forEach(function (c) {
                    if (!c.vacia && String(c.equipo.codigo) === String(e.codigo)) previa = c;
                });
                if (previa) {
                    previa.span = Math.max(previa.span, i - previa.col + 1);
                    previa.compartida = true;
                    /* v17.53: la etiqueta de la bomba compartida se DERIVA de
                       las líneas reales que la contienen en el mismo nivel
                       (Annex → L1/L2; EWP → L5/L6). Antes se escribía «L5/L6»
                       fijo para cualquier tajo. */
                    var esqComp = String(l.esquema || l.id || "").trim();
                    if (!previa.etqComp) previa.etqComp = [];
                    if (esqComp && previa.etqComp.indexOf(esqComp) === -1) {
                        previa.etqComp.push(esqComp);
                    }
                    return;
                }
                f.celdas.push({ col: i, span: 1, equipo: e, vacia: false,
                    etqComp: [String(l.esquema || l.id || "").trim()] });
            });
        });

        /* Orden de filas: Fondo primero (nivelOrden lo lleva a −∞), luego los
           numéricos de menor a mayor, y «Nivel no configurado» al final. */
        filas.sort(function (a, b) {
            if (a.orden !== b.orden) return a.orden - b.orden;
            return String(a.nivel).localeCompare(String(b.nivel), "es", { sensitivity: "base" });
        });

        /* Se rellenan los HUECOS: cada fila debe tener una celda por columna
           del tajo, para que la cuadrícula quede alineada y el hueco conserve
           su espacio. Un hueco no es un estado ni permite captura. */
        filas.forEach(function (f) {
            var ocupadas = Object.create(null);
            f.celdas.forEach(function (c) {
                for (var k = 0; k < c.span; k++) ocupadas[c.col + k] = true;
            });
            for (var i = 0; i < lineas.length; i++) {
                if (ocupadas[i]) continue;
                /* Con filtro de bomba, los huecos de otras columnas no aportan:
                   se omiten para no dibujar una cuadrícula casi vacía. */
                if (matrizFilBomba) continue;
                f.celdas.push({ col: i, span: 1, equipo: null, vacia: true });
            }
            f.celdas.sort(function (a, b) { return a.col - b.col; });
        });

        return filas;
    }

    /* Esquema de línea de una celda del cuerpo. Una celda compartida abarca
       varias columnas: se informa el esquema de su PRIMERA línea, que es lo que
       usa `data-rd-matriz-linea` para filtros y depuración. */
    function l0EsquemaPara(celda, t) {
        var i = celda && typeof celda.col === "number" ? celda.col : 0;
        var l = t && t.lineas && t.lineas[i];
        return l ? (l.esquema || l.id || "") : "";
    }

    /* Construye el panorama: una entrada por tajo con sus líneas y bombas. */
    function construirMatriz() {
        var tajos = tajosDisponibles();
        var api = window.SPApi;
        var salida = [];
        var global = { operativo: 0, standby: 0, down: 0, otro: 0 };

        /* Filtros de la barra superior. Tajo y Bomba recortan el panorama. La
           FECHA no recorta las tarjetas, pero SÍ cambia de dónde sale el
           estado de cada bomba: con una fecha histórica cada celda usa
           `resolverEstadoBombaEnFecha()` y las bombas sin registros ese día
           quedan en «No reportado». */
        if (matrizFilTajo) {
            tajos = tajos.filter(function (t) {
                /* Exacto, no por clave de lista: Patilla Norte y Patilla Sur son
                   dos VISTAS distintas y el filtro debe separarlas. */
                return normalizarClaveTajo(t) === normalizarClaveTajo(matrizFilTajo);
            });
        }

        tajos.forEach(function (tajo) {
            var modelo = construirModelo(tajo);
            if (!modelo.lineas.length) return;

            /* `noreportado` se cuenta aparte: no es un estado operativo y no
               debe sumarse a `otro` en las píldoras de resumen. */
            var cuenta = { operativo: 0, standby: 0, down: 0, otro: 0, noreportado: 0 };
            /* Los equipos compartidos aparecen en varias líneas (L5 y L6), pero
               son UN solo equipo: se cuentan una única vez por código. */
            var contados = Object.create(null);
            var lineas = modelo.lineas.map(function (l) {
                var equipos = l.equipos.filter(function (e) {
                    if (e.vacante) return false;
                    if (!matrizFilBomba) return true;
                    return String(e.codigo) === String(matrizFilBomba);
                }).map(function (e) {
                    if (e.vacante) {
                        return { codigo: e.codigo, corto: cortoCodigo(e.codigo),
                            vacante: true, posicionClave: e.posicionClave || "",
                            nivel: e.nivel, estado: { etiqueta: "", norm: "" }, clase: "vacante",
                            noReportado: false, enCola: false };
                    }
                    var est = estadoDeBombaMatriz(e.codigo, e.estado);
                    var noRep = !!est.noReportado;
                    var yaContado = !!contados[String(e.codigo)];
                    contados[String(e.codigo)] = true;
                    /* Una celda «en carga» no se cuenta todavía: el corte aún
                       no ha llegado y contarla como «No reportado» daría una
                       cifra que luego cambia sola. */
                    if (est.cargando) {
                        return { codigo: e.codigo, corto: cortoCodigo(e.codigo),
                            nivel: nivelConfiguradoBomba(e.codigo, e.nivel),
                            estado: est, clase: "otro",
                            noReportado: false, cargando: true,
                            enCola: estadoEnCola(e.codigo) };
                    }
                    var clase = noRep ? "noreportado" : claseMatriz(est.norm);
                    if (!yaContado) cuenta[clase] += 1;
                    return {
                        codigo: e.codigo,
                        corto: cortoCodigo(e.codigo),
                        /* El nivel sale de BomEstaciones (administrable) y solo
                           cae al de CONFIG si la lista no lo tiene. */
                        nivel: nivelConfiguradoBomba(e.codigo, e.nivel),
                        estado: est,
                        clase: clase,
                        noReportado: noRep,
                        enCola: estadoEnCola(e.codigo)
                    };
                });
                return { linea: l, equipos: equipos };
            }).filter(function (x) {
                /* Con filtro de bomba se descartan las líneas donde no está. */
                return x.equipos.length > 0;
            }).map(function (x) {
                var l = x.linea;
                var equipos = x.equipos;

                /* Estado DERIVADO de la línea. Con fecha histórica solo cuentan
                   las bombas que SÍ tuvieron registro ese día: si todas están
                   «No reportado», el encabezado de la línea queda neutro en
                   lugar de mostrar un color de estado que ese día no existió. */
                var conDato = equipos.filter(function (y) { return !y.noReportado && !y.vacante; });
                var derivado;
                if (!conDato.length) {
                    derivado = { clave: "sin", label: "No reportado" };
                } else if (api && typeof api.estadoLineaDesdeBombas === "function") {
                    derivado = api.estadoLineaDesdeBombas(
                        conDato.map(function (y) { return { estado: y.estado.etiqueta }; }),
                        l.estadoBase
                    );
                } else {
                    var hayDown = conDato.some(function (y) { return y.clase === "down"; });
                    var hayStb = conDato.some(function (y) { return y.clase === "standby"; });
                    var todoOp = conDato.length > 0
                        && conDato.every(function (y) { return y.clase === "operativo"; });
                    var clave = hayDown ? "down" : hayStb ? "standby"
                        : todoOp ? "operativo" : "proceso";
                    derivado = { clave: clave, label: clave };
                }

                return {
                    esquema: l.esquema || l.id,
                    id: l.id || l.esquema,
                    origen: l.origen || "",
                    destino: l.destino || "",
                    clave: derivado.clave,
                    etiqueta: derivado.label || derivado.clave,
                    /* v17.62: el color sale de la MISMA autoridad que usa el
                       mapa (`estadoLineaDesdeBombas`), para que mapa y matriz
                       no puedan divergir. */
                    color: derivado.color
                        || MATRIZ_COLOR_LINEA[derivado.clave] || MATRIZ_COLOR_LINEA.sin,
                    /* Conteo real de la línea para el tooltip accesible.
                       Se cuentan sus bombas propias (incluidas las
                       compartidas, que participan en ambas líneas). */
                    conteo: equipos.reduce(function (acc, y) {
                        if (y.vacante) return acc;
                        if (y.noReportado || y.clase === "noreportado") acc.noreportado++;
                        else if (y.clase === "down") acc.down++;
                        else if (y.clase === "standby") acc.standby++;
                        else if (y.clase === "operativo") acc.operativo++;
                        else acc.otro++;
                        return acc;
                    }, { operativo: 0, standby: 0, down: 0, otro: 0, noreportado: 0 }),
                    equipos: equipos
                };
            });

            if (!lineas.length) return;

            /* Filas por nivel: es lo que da la distribución solicitada
               (columnas = líneas, filas = niveles, 1.ª columna = nombre del
               nivel). Los conteos y los estados no cambian. */
            var tajoDatos = {
                tajo: tajo,
                nombre: nombreTajo(tajo),
                cuenta: cuenta,
                total: cuenta.operativo + cuenta.standby + cuenta.down
                    + cuenta.otro + cuenta.noreportado,
                /* Ancho: los tajos con 5+ líneas (EWP) necesitan más espacio.
                   Se expone para que la grilla les dé 2 columnas. */
                ancho: lineas.length >= 5 ? 2 : 1,
                lineas: lineas
            };
            /* v17.53: un tajo de UNA sola bomba (Patilla Norte/Sur) no se
               dibuja como rejilla Nivel/L1: se presenta como una fila
               descriptiva (nombre, línea · nivel, destino → bomba). */
            tajoDatos.filas = filasPorNivelMatriz(tajoDatos, tajo);
            tajoDatos.simple = lineas.length === 1
                && tajoDatos.filas.reduce(function (n, f) {
                    return n + f.celdas.filter(function (c) { return !c.vacia; }).length;
                }, 0) === 1;
            if (tajoDatos.simple) {
                var f0 = tajoDatos.filas[0];
                var c0 = f0.celdas.filter(function (c) { return !c.vacia; })[0];
                if (c0) {
                    tajoDatos.simpleFila = {
                        nombre: tajoDatos.nombre,
                        linea: lineas[0].esquema || "",
                        nivel: f0.nivel || nivelTexto(c0.equipo.nivel, ""),
                        destino: lineas[0].destino || "",
                        /* v17.62: el estado de la línea también viaja a la fila
                           descriptiva (Patilla Norte/Sur) para pintar el
                           indicador junto al identificador. */
                        clave: lineas[0].clave,
                        etiqueta: lineas[0].etiqueta,
                        color: lineas[0].color,
                        id: lineas[0].id,
                        conteo: lineas[0].conteo,
                        c: c0
                    };
                } else {
                    tajoDatos.simple = false;
                }
            }
            salida.push(tajoDatos);

            global.operativo += cuenta.operativo;
            global.standby += cuenta.standby;
            global.down += cuenta.down;
            global.otro += cuenta.otro;
            global.noreportado = (global.noreportado || 0) + cuenta.noreportado;
        });

        /* Con filtro de bomba el panorama se reduce a su tajo: una sola
           tarjeta ocupando el ancho completo se lee mejor que una tarjeta
           diminuta perdida en la grilla. */
        if (matrizFilBomba && salida.length === 1) salida[0].ancho = 3;

        return { tajos: salida, global: global };
    }

    /* ---------- Filtros MD3 de la barra del panel ----------
       Tajo y Bomba recortan el panorama Y el historial; Fecha recorta solo el
       historial. Los `<option>` se generan desde `CONFIG` (tajos) y desde el
       modelo de cada tajo (bombas), nunca desde una lista escrita a mano. */

    /* Rellena el selector de tajos respetando la selección actual. */
    function pintarFiltrosPanel() {
        var selTajo = $("[data-rd-fil-tajo]");
        if (selTajo) {
            var tajos = tajosDisponibles().slice().sort(function (a, b) {
                return nombreTajo(a).localeCompare(nombreTajo(b), "es",
                    { sensitivity: "base" });
            });
            /* La etiqueta «TAJO» ya está encima del control, así que la opción
               por defecto dice solo «Todos»: repetir «Tajo: Todos» dentro de
               la caja era ruido. */
            var opciones = ['<option value="">Todos</option>'];
            tajos.forEach(function (t) {
                opciones.push('<option value="' + escapar(t) + '"'
                    + (mismoTajoLista(t, matrizFilTajo)
                        ? " selected" : "")
                    + ">" + escapar(nombreTajo(t)) + "</option>");
            });
            selTajo.innerHTML = opciones.join("");
        }
        pintarFiltroBombas();
        pintarBotonLimpiarFiltros();
    }

    /* Bombas disponibles: si hay tajo elegido, solo las de ese tajo. Se
       ordenan por código completo para que sea fácil encontrar una. */
    function pintarFiltroBombas() {
        var sel = $("[data-rd-fil-bomba]");
        if (!sel) return;

        var todas = bombasDeTodosLosTajos();
        var lista = todas.filter(function (b) {
            if (!matrizFilTajo) return true;
            /* Exacto por VISTA: al filtrar Patilla Norte solo deben quedar sus
               bombas, no las de Patilla Sur (que comparten el tajo PATILLA en
               SharePoint pero son otro diagrama). */
            return normalizarClaveTajo(b.tajo) === normalizarClaveTajo(matrizFilTajo);
        });

        var opciones = ['<option value="">Todas</option>'];
        lista.forEach(function (b) {
            opciones.push('<option value="' + escapar(b.codigo) + '"'
                + (String(b.codigo) === String(matrizFilBomba) ? " selected" : "")
                + ">" + escapar(cortoCodigo(b.codigo)) + " · "
                + escapar(nombreTajo(b.tajo)) + "</option>");
        });
        sel.innerHTML = opciones.join("");

        /* Si la bomba elegida ya no pertenece al tajo filtrado, se suelta
           para no dejar un filtro imposible (cruce tajo/bomba). */
        if (matrizFilBomba) {
            var existe = lista.some(function (b) {
                return String(b.codigo) === String(matrizFilBomba);
            });
            if (!existe) {
                matrizFilBomba = "";
                sel.value = "";
            }
        }
    }

    function hayFiltrosPanel() {
        return !!(matrizFilTajo || matrizFilBomba || matrizFilFecha);
    }

    /* ¿La fecha elegida es un corte histórico? Solo cuando hay valor. */
    /* ¿La vista está mostrando un CORTE HISTÓRICO? Lo determina cualquiera de
       los dos filtros de fecha: el `FECHA` del Reporte Base Monitoreo y el `FECHA
       OPERATIVA` de Horas operativas / Reportar estado. Antes solo miraba el
       primero, así que al filtrar una fecha en modo horas `cargarContexto()`
       daba el corte por inactivo y borraba `histCache`: las tarjetas volvían
       al estado de hoy o quedaban «Sin estado». */
    function modoCorte() {
        return !!matrizFilFecha || esFechaHistorica(estado.fecha);
    }

    /* Fecha del corte activo, sea del panel o de la captura. `""` si la vista
       está en vivo. */
    function fechaCorteActiva() {
        if (matrizFilFecha) return matrizFilFecha;
        return esFechaHistorica(estado.fecha) ? fechaLocalISO(estado.fecha) : "";
    }

    /* Rótulo legible del corte: `Corte al 28/11/2026`. */
    function textoCorte(fecha) {
        var d = String(fecha || "").split("-");
        if (d.length !== 3) return "Corte al " + (fecha || "—");
        return "Corte al " + d[2] + "/" + d[1] + "/" + d[0];
    }

    /* Instantes UTC que abarcan un día OPERATIVO en Bogotá (UTC-5, sin DST
       en Colombia). Un evento de las 20:00 del 28 en Bogotá es `2026-11-29T01`
       en UTC: filtrar por el día calendario UTC partiría el día en dos y
       dejaría fuera la tarde-noche, que es justo cuando se reportan las
       fallas. Se calcula con el desplazamiento real de la zona. */
    function rangoDiaBogota(fecha) {
        var f = String(fecha || "").trim();
        if (!/^\d{4}-\d{2}-\d{2}$/.test(f)) return null;
        var p = f.split("-");
        var y = Number(p[0]), m = Number(p[1]), d = Number(p[2]);
        /* Desplazamiento de Bogotá en ese instante concreto (por si algún día
           cambiara): se obtiene del propio navegador, no se asume -5 fijo. */
        var off = -300;
        try {
            var sonda = new Date(Date.UTC(y, m - 1, d, 12, 0, 0));
            var fmt = new Intl.DateTimeFormat("en-US", {
                timeZone: "America/Bogota", hour12: false,
                year: "numeric", month: "2-digit", day: "2-digit",
                hour: "2-digit", minute: "2-digit"
            }).formatToParts(sonda);
            var partes = {};
            fmt.forEach(function (x) { partes[x.type] = x.value; });
            var horaLocal = Number(partes.hour) % 24;
            var minLocal = Number(partes.minute);
            off = ((horaLocal * 60 + minLocal) - (12 * 60)) * 60 * 1000;
        } catch (e) { off = -300 * 60000; }

        var inicioMs = Date.UTC(y, m - 1, d, 0, 0, 0) - off;
        var finMs = Date.UTC(y, m - 1, d, 23, 59, 59, 999) - off;
        return {
            desde: new Date(inicioMs).toISOString(),
            hasta: new Date(finMs).toISOString(),
            inicioMs: inicioMs,
            finMs: finMs
        };
    }

    /* Resuelve el corte histórico de la fecha activa.
       ORDEN DE PRECEDENCIA por bomba, acotado al cierre del día:
         a) último evento de `BomBitacoraEstados` con FECHA_HORA <= cierre,
         b) si no hubo ninguno, la fila de `BomRegistrosForm` de ese día (o la
            más reciente anterior), leída de `getHistoricoForm()`,
         c) sin registros previos queda sin dato (gris), NUNCA el estado de hoy.

       Devuelve una promesa que siempre se resuelve (nunca rechaza): un corte
       histórico fallido deja la vista en «sin dato» en vez de romperla. */
    function cargarCorteHistorico(fecha) {
        /* VENTANA OPERATIVA de 24 h: `D 06:00` → `D+1 05:59:59` en Bogotá.
           Cubre exactamente un `Diurno` más un `Nocturno` sin partir la
           madrugada en dos fechas. */
        var rango = ventanaOperativa(fecha);
        if (!rango) return Promise.resolve();
        fecha = fechaOperativaISO(fecha);

        /* Antes del inicio de la ventana del panel no hay historia que
           consultar: el consolidado de 24 h cargado en bloque no permite
           afirmar cuál fue el último estado de una bomba. Se resuelve al
           instante con todo «sin dato», sin gastar peticiones. */
        var inicioVentana = cortePanel();
        if (inicioVentana && fecha < inicioVentana) {
            histCache = { fecha: fecha, porBomba: {}, eventos: [],
                cargando: false, antesDeVentana: true };
            histEnCurso = null;
            pintarEstadoCorte(false);
            pintarMatriz();
            refrescarBitacora();
            return Promise.resolve();
        }

        /* Caché caliente: misma fecha y ya resuelta. */
        if (histCache.fecha === fecha && !histCache.cargando
            && Object.keys(histCache.porBomba).length) {
            return Promise.resolve();
        }

        var api = window.SPApi;

        /* Cambió la fecha consultada: el registro guardado en esta sesión
           pertenece a la anterior y ya no puede pisar el corte nuevo. */
        if (registroLocalReciente
            && fechaOperativaISO(registroLocalReciente.fecha) !== fecha) {
            registroLocalReciente = null;
        }

        /* Esqueletos: la matriz y el historial muestran shimmer mientras
           llega el corte. `bitListo` se pone en false para que el feed no
           pinte «sin cambios» antes de tiempo. */
        histCache.cargando = true;
        pintarEstadoCorte(true);

        var pedirBitacora = (api && typeof api.getEventosBitacoraEnRango === "function")
            ? api.getEventosBitacoraEnRango(rango.desde, rango.hasta)
            : Promise.resolve([]);

        /* Cierres de horas del día (y anteriores, para poder resolver el
           último estado). Salen de la caché de `BomRegistrosForm`. */
        var pedirHoras = eventosFormularioEn(null, rango.finMs, fecha);

        histEnCurso = Promise.all([pedirBitacora, pedirHoras]).then(function (res) {
            var eventosBitacora = res[0] || [];
            var eventosHoras = res[1] || [];
            /* `resolverCorte` recibe las dos fuentes por separado: necesita
               TODAS las filas del formulario (también las anteriores al día)
               para decidir el estado de una bomba sin eventos ese día. */
            return cargarFilasFormulario().then(function (filas) {
                return resolverCorte(fecha, rango, eventosBitacora, filas,
                    eventosHoras);
            });
        }).catch(function (error) {
            console.warn("[Registro diario] Corte histórico no disponible: "
                + ((error && error.message) || error));
            return resolverCorte(fecha, rango, [], [], []);
        }).then(function (resultado) {
            /* Una respuesta que llega tarde, cuando el usuario ya cambió de
               fecha o limpió el filtro, NO debe pisar la vista. Se compara
               contra la fecha del corte ACTIVO (panel o captura). */
            if (fechaCorteActiva() !== fecha) return;
            histCache = {
                fecha: fecha,
                porBomba: resultado.porBomba,
                /* HISTORIAL = SOLO bitácora. `resolverCorte` devuelve en
                   `eventos` una lista mezclada (estado + cierres) porque la
                   NECESITA para calcular transiciones; aquí se filtra a los
                   eventos de estado para que el feed no muestre «Cierre …». */
                eventos: (resultado.eventos || []).filter(function (e) {
                    return e.tipo !== "horas";
                }),
                ventana: resultado.ventana,
                cargando: false
            };
            histEnCurso = null;
            pintarEstadoCorte(false);
            pintarMatriz();
            refrescarBitacora();
        });

        return histEnCurso;
    }

    /* Resuelve el estado de una bomba desde el registro guardado en esta
       sesión, cuando el corte histórico todavía no lo trae. Devuelve `null` si
       no aplica (otra bomba, otra fecha u otro turno). */
    function registroLocalRecientePara(cod, fecha, turnoPedido) {
        var r = registroLocalReciente;
        if (!r) return null;
        if (String(r.codigo) !== String(cod)) return null;
        var fechaR = fechaOperativaISO(r.fecha);
        if (fechaR !== fecha) return null;
        if (turnoPedido && r.turno !== turnoPedido) return null;
        var norm = normalizarEstado(r.estado);
        return {
            etiqueta: r.estado,
            norm: norm,
            clase: claseMatriz(norm),
            cuando: r.guardadoEn || "",
            origen: "formulario",
            motivo: r.codigoDown || r.codigoStandby || "",
            noReportado: false,
            reportadoTurno: true,
            tieneHorasTurno: true,
            /* Marca para la tarjeta: el dato se capturó con una fecha
               anterior al día operativo en curso. */
            fueraDeTurno: esFechaHistorica(fecha)
        };
    }

    /* Cruza bitácora y formulario para obtener el estado de cada bomba al
       cierre del día. Separado de la carga para poder probarlo y para que la
       precedencia quede en un solo sitio legible. */
    function resolverCorte(fecha, rango, eventosBitacora, filasForm, eventosHoras) {
        var ventana = rango || ventanaOperativa(fecha);

        /* Instante real de un valor ISO; `null` si no es comparable. */
        var instante = function (iso) {
            if (!iso) return null;
            var t = new Date(iso).getTime();
            return isNaN(t) ? null : t;
        };

        var dentro = function (iso) {
            var ms = instante(iso);
            if (ms == null || !ventana) return false;
            return ms >= ventana.inicioMs && ms <= ventana.finMs;
        };

        /* Crudos por bomba: cada uno guarda de qué LISTA viene, porque la
           regla de resolución los trata distinto (ver
           `resolverEstadoBombaEnFecha`). */
        var crudos = Object.create(null);
        var agregar = function (bomba, dato) {
            if (!bomba) return;
            if (!crudos[bomba]) crudos[bomba] = [];
            crudos[bomba].push(dato);
        };

        /* ---- A) Bitácora de estados: válida las 24 h operativas ----
           No distingue turno. Se valida por instante real dentro de la ventana
           `D 06:00 → D+1 05:59` en Bogotá, que es lo mismo que comparar
           `fechaOperativaISO() === fecha` pero inmune a un reloj desfasado. */
        (eventosBitacora || []).forEach(function (e) {
            if (!dentro(e.cuando)) return;
            agregar(String(e.bomba || "").trim(), {
                tipo: "estado",
                estado: e.estado,
                cuando: e.cuando,
                turno: "",
                motivoDown: e.motivoDown || "",
                motivoStandby: e.motivoStandby || "",
                instanteMs: instante(e.cuando) || ventana.inicioMs
            });
        });

        /* ---- B) Formulario: por FECHA OPERATIVA y por TURNO ----
           `fecha` es el día operativo al que el técnico imputó las horas.
           El turno se guarda aparte para que la vista pueda filtrarlo
           (`Diurno` / `Nocturno`) sin volver a consultar SharePoint. */
        (filasForm || []).forEach(function (f) {
            var bomba = String(f.estacionId || "").trim();
            if (!bomba) return;
            /* OJO: `FECHA_CAPTUTA` NO es un instante de captura, es el DÍA
               OPERATIVO guardado a las 05:00 UTC (= medianoche en Bogotá).
               Aplicarle `fechaOperativaISO()` lo desplazaría un día hacia
               atrás; aquí basta con tomar la fecha tal cual. */
            var diaOperativo = String(f.fecha || "").slice(0, 10);
            if (diaOperativo !== fecha) return;

            var estado = String(f.estadoActual || "").trim();
            if (!estado) return;

            var msReal = instante(f.creado);
            var msDia = instante(fecha + "T17:00:00Z");   // mediodía Bogotá
            /* Filas importadas en bloque: su `Created` es la fecha de la
               importación. Solo se usa la hora real si cae en la ventana. */
            var ms = (msReal != null && ventana
                && msReal >= ventana.inicioMs && msReal <= ventana.finMs)
                ? msReal : (msDia != null ? msDia : ventana.inicioMs);

            agregar(bomba, {
                tipo: "horas",
                estado: estado,
                cuando: f.creado || diaOperativo,
                turno: normalizarTurno(f.turno),
                legado: !normalizarTurno(f.turno),
                motivoDown: String(f.codigoDown || ""),
                motivoStandby: String(f.codigoStandby || ""),
                itemId: Number(f.itemId) || 0,
                instanteMs: ms
            });
        });

        /* ---- Eventos del día para el feed del historial ----
           Mezcla los dos tipos, ordenados, con la transición calculada contra
           el evento anterior de la MISMA bomba. */
        var delDia = [];
        (eventosBitacora || []).forEach(function (e) {
            if (!dentro(e.cuando)) return;
            var ms = instante(e.cuando);
            if (ms == null) ms = ventana.inicioMs;
            var cod = String(e.bomba || "").trim();
            delDia.push({
                clave: "E|" + cod + "|" + e.cuando + "|" + e.estado,
                bomba: cod,
                tajo: String(e.tajo || ""),
                estado: e.estado,
                clase: claseMatriz(normalizarEstado(e.estado)),
                cuando: e.cuando,
                tipo: "estado",
                motivoDown: String(e.motivoDown || ""),
                motivoStandby: String(e.motivoStandby || ""),
                motivo: "",
                linea: "",
                observaciones: String(e.observaciones || ""),
                tecnico: String(e.tecnico || ""),
                itemId: Number(e.itemId) || 0,
                enCola: false,
                pendiente: false,
                previo: "",
                ms: ms
            });
        });
        (eventosHoras || []).forEach(function (h) {
            /* Ya vienen acotados por día operativo desde `eventosFormularioEn`;
               no se vuelve a filtrar por hora real porque en las filas
               importadas el `Created` no es la hora del turno. */
            var ms = instante(h.cuando);
            if (ms == null) ms = ventana.inicioMs;
            var copia = {};
            Object.keys(h).forEach(function (k) { copia[k] = h[k]; });
            copia.tipo = "horas";
            copia.previo = "";
            copia.ms = ms;
            delDia.push(copia);
        });

        delDia.sort(function (a, b) {
            if (a.ms !== b.ms) return a.ms - b.ms;
            return (a.itemId || 0) - (b.itemId || 0);
        });

        var ultimo = Object.create(null);
        var eventos = delDia.map(function (e) {
            var previo = e.previo || ultimo[e.bomba] || "";
            ultimo[e.bomba] = e.estado;
            e.previo = previo;
            e.motivo = motivoBitacora(e);
            delete e.ms;
            return e;
        });

        return { porBomba: crudos, eventos: eventos, ventana: ventana };
    }

    /* ============================================================
       REGLA ÚNICA DE RESOLUCIÓN POR BOMBA Y FECHA
       ------------------------------------------------------------
       Las TRES vistas (Reporte Base Monitoreo, Horas operativas y Reportar estado)
       resuelven el estado con esta misma función, para que una bomba nunca se
       pinte distinta según el modo.

       Devuelve:
         { etiqueta, norm, clase, cuando, origen, motivo, noReportado }

       · Fecha HISTÓRICA con al menos un registro ese día
             → último estado de ESA fecha (Down / Standby / Operativo).
         Fecha HISTÓRICA sin ningún registro ese día
             → `noReportado: true` con etiqueta «No reportado». NUNCA hereda
               el estado de hoy ni de otro día.
         Hoy o sin fecha
             → el veredicto vigente en vivo (`estado.estadosPorBomba`).

       La fuente histórica es `histCache`, que `cargarCorteHistorico()` llena
       consultando SharePoint con el rango local del día.
       ============================================================ */
    function resolverEstadoBombaEnFecha(codigo, fechaISO, turno) {
        var cod = String(codigo || "").trim();
        var fecha = fechaOperativaISO(fechaISO);
        var turnoPedido = turno ? normalizarTurno(turno) : "";

        /* MODO EN VIVO: fecha operativa en curso o sin filtro. Se mantiene el
           comportamiento normal, incluido el fallback al último estado
           reportado del panel. */
        if (!fecha || !esFechaHistorica(fecha)) {
            var vivo = estadoDeBombaMatriz(cod, "");
            vivo.clase = claseMatriz(vivo.norm);
            vivo.noReportado = false;
            vivo.reportadoTurno = !!estado.registros[cod];
            vivo.tieneHorasTurno = !!estado.registros[cod];
            return vivo;
        }

        /* CORTE HISTÓRICO: se consulta `histCache`. Si aún no está cargado
           para esa fecha, se devuelve «cargando» para que la vista muestre el
           shimmer en lugar de un estado inventado. */
        if (histCache.fecha !== fecha || histCache.cargando) {
            return {
                etiqueta: "", norm: normalizarEstado(""), clase: "otro",
                cuando: "", origen: "", motivo: "",
                noReportado: false, cargando: true,
                reportadoTurno: false, tieneHorasTurno: false
            };
        }

        /* REGLA DIFERENCIADA POR TIPO DE REPORTE
           ------------------------------------------------------------
           · Estado (`BomBitacoraEstados`): válido las 24 h operativas. No se
             filtra por turno: un `Down` reportado a las 02:15 pertenece al
             día operativo en curso, y la tablet puede estar en `Nocturno`.
           · Horas (`BomRegistrosForm`): ESTRICTO por turno. Un cierre `Diurno`
             no se filtra hacia `Nocturno`; sería presentar como reportado un
             turno que nunca se capturó.
           Si no se pide turno (`?modo=matriz`, `?modo=estado`) entran ambos. */
        var lista = (histCache.porBomba || {})[cod] || [];
        var candidatos = lista.filter(function (d) {
            if (d.tipo === "estado") return true;
            if (!turnoPedido) return true;
            return d.turno === turnoPedido;
        });

        /* ¿Hubo cierre de horas en el turno pedido? Es lo que enciende la
           píldora «✓ Reportada» y el contador «X de Y» de `?modo=horas`. */
        var tieneHorasTurno = lista.some(function (d) {
            if (d.tipo !== "horas") return false;
            if (!turnoPedido) return true;
            return d.turno === turnoPedido;
        });

        if (!candidatos.length) {
            /* CASO B: sin registros utilizables para esta fecha (y turno).
               ANTES de rendirse, se mira el registro recién guardado en esta
               sesión: SharePoint tarda unos segundos en devolver la fila
               recién insertada y, sin esto, la tarjeta seguía en «No
               reportado» justo después de guardar. */
            var reciente = registroLocalRecientePara(cod, fecha, turnoPedido);
            if (reciente) return reciente;
            return {
                etiqueta: ETQ_NO_REPORTADO,
                norm: normalizarEstado(""),
                clase: "noreportado",
                cuando: "",
                origen: "",
                motivo: "",
                noReportado: true,
                reportadoTurno: false,
                tieneHorasTurno: false
            };
        }

        /* Gana el más reciente por instante real. */
        var mejor = null;
        candidatos.forEach(function (d) {
            if (!mejor || (d.instanteMs || 0) > (mejor.instanteMs || 0)) mejor = d;
        });

        var norm = normalizarEstado(mejor.estado);
        return {
            etiqueta: mejor.estado,
            norm: norm,
            clase: claseMatriz(norm),
            cuando: mejor.cuando || "",
            origen: mejor.tipo === "horas" ? "formulario" : "bitacora",
            motivo: mejor.motivoDown || mejor.motivoStandby || "",
            noReportado: false,
            reportadoTurno: tieneHorasTurno,
            tieneHorasTurno: tieneHorasTurno
        };
    }

    /* Esqueletos del corte histórico: matriz y feed. Se reutiliza el mismo
       sistema `rd-skeleton` del arranque para no inventar otro lenguaje
       visual. */
    function pintarEstadoCorte(cargando) {
        /* El chip «Corte al dd/mm/aaaa» se retiró: la fecha ya se ve en el
           propio filtro FECHA que está al lado, y el chip solo duplicaba el
           dato ocupando una fila. El estado de corte se sigue comunicando con
           el color de las celdas y con el mensaje del historial. */
        var chip = $("[data-rd-corte-chip]");
        if (chip) chip.hidden = true;

        if (!cargando) return;

        /* Matriz: 5 tarjetas skeleton mientras se resuelve el día. */
        var cont = $("[data-rd-matriz-grid]");
        if (cont && !cont.querySelector(".rd-esq-tajo")) {
            cont.innerHTML = Array.from({ length: 5 }, function (_, i) {
                return '<article class="rd-matriz-tajo rd-esq-tajo"'
                    + (i === 4 ? ' data-ancho="2"' : "") + ' aria-hidden="true">'
                    + '<header class="rd-matriz-tajo-head">'
                    + '<span class="rd-skeleton rd-esq-titulo"></span>'
                    + '<span class="rd-skeleton rd-esq-mini"></span></header>'
                    + '<div class="rd-matriz-matriz" style="--cols:3">'
                    + '<div class="rd-matriz-heads">'
                    + '<span class="rd-skeleton rd-esq-lhead"></span>'
                    + '<span class="rd-skeleton rd-esq-lhead"></span>'
                    + '<span class="rd-skeleton rd-esq-lhead"></span></div>'
                    + '<div class="rd-matriz-cols">'
                    + Array.from({ length: 3 }, function () {
                        return '<div class="rd-matriz-col">'
                            + '<span class="rd-skeleton rd-esq-celda"></span>'
                            + '<span class="rd-skeleton rd-esq-celda"></span></div>';
                    }).join("")
                    + "</div></div></article>";
            }).join("");
        }

        /* Historial: 4 eventos skeleton. */
        var feed = $("[data-rd-bit-feed]");
        if (feed && !feed.querySelector(".rd-esq-ev")) {
            var anchos = [[72, 48], [64, 56], [80, 40], [58, 66]];
            feed.innerHTML = anchos.map(function (w) {
                return '<div class="rd-esq-ev" aria-hidden="true">'
                    + '<span class="rd-skeleton" style="width:' + w[0] + '%;height:11px"></span>'
                    + '<span class="rd-skeleton" style="width:' + w[1] + '%;height:11px"></span>'
                    + "</div>";
            }).join("");
        }
    }

    function pintarBotonLimpiarFiltros() {
        var btn = $("[data-rd-fil-limpiar]");
        if (btn) btn.hidden = !hayFiltrosPanel();
        var fecha = $("[data-rd-fil-fecha]");
        if (fecha && fecha.value !== matrizFilFecha) fecha.value = matrizFilFecha;
    }

    function limpiarFiltrosPanel() {
        matrizFilTajo = "";
        matrizFilBomba = "";
        matrizFilFecha = "";
        /* El aviso del enlace del correo describe el filtro que se acaba de
           quitar: se retira con él. */
        pintarAvisoEnlace("");
        /* El corte se descarta por completo: la vista vuelve al estado en vivo
           y el ciclo de 15 s vuelve a mandar. */
        histCache = { fecha: "", porBomba: {}, eventos: [], cargando: false };
        histEnCurso = null;
        pintarFiltrosPanel();
        pintarEstadoCorte(false);
        pintarMatriz();
        refrescarBitacora();
    }

    /* Aplica la fecha elegida. `""` vuelve al modo en vivo. */
    function aplicarFiltroFecha(valor) {
        var fecha = String(valor || "").trim();
        if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) fecha = "";
        if (fecha === matrizFilFecha) return;
        matrizFilFecha = fecha;

        if (!fecha) {
            /* Volver a vivo: se limpia el corte y se repinta con el estado
               vigente que ya está en memoria. Sin peticiones. */
            histCache = { fecha: "", porBomba: {}, eventos: [], cargando: false };
            histEnCurso = null;
            pintarFiltrosPanel();
            pintarEstadoCorte(false);
            pintarMatriz();
            refrescarBitacora();
            repintarDiagramaSiAplica();
            return;
        }

        pintarFiltrosPanel();
        pintarEstadoCorte(true);
        /* La matriz se repinta ya: con el corte aún vacío las celdas quedan en
           «No reportado» gris durante un frame, y enseguida llegan los
           esqueletos y el dato real. Esto evita que se vean por un instante
           los colores del día de hoy como si fueran del día consultado. */
        pintarMatriz();
        cargarCorteHistorico(fecha).then(repintarDiagramaSiAplica);
    }

    /* Repinta el diagrama de `?modo=horas` / `?modo=estado` cuando cambia el
       corte histórico. Esas vistas comparten la MISMA regla de resolución
       (`resolverEstadoBombaEnFecha`), pero no tienen filtro de fecha propio:
       el corte llega desde el panel y debe reflejarse aquí también. */
    function repintarDiagramaSiAplica() {
        if (estado.modo === "matriz") return;
        try {
            if (estado.modo === "horas") {
                pintarDiagrama();
                pintarAvance();
            } else if (estado.modo === "estado") {
                pintarDiagrama();
                pintarResumenVivo();
            }
        } catch (e) { /* un repintado fallido nunca rompe la captura */ }
    }

    function enlazarFiltrosPanel() {
        var selTajo = $("[data-rd-fil-tajo]");
        if (selTajo && !selTajo.__rdFil) {
            selTajo.__rdFil = true;
            selTajo.addEventListener("change", function () {
                matrizFilTajo = String(selTajo.value || "");
                pintarAvisoEnlace("");
                /* Al cambiar de tajo, la bomba elegida puede no existir ahí:
                   `pintarFiltroBombas` la suelta sola. */
                pintarFiltroBombas();
                pintarBotonLimpiarFiltros();
                pintarMatriz();
                refrescarBitacora();
            });
        }

        var selBomba = $("[data-rd-fil-bomba]");
        if (selBomba && !selBomba.__rdFil) {
            selBomba.__rdFil = true;
            selBomba.addEventListener("change", function () {
                matrizFilBomba = String(selBomba.value || "");
                pintarAvisoEnlace("");
                pintarBotonLimpiarFiltros();
                pintarMatriz();
                refrescarBitacora();
            });
        }

        var fecha = $("[data-rd-fil-fecha]");
        if (fecha && !fecha.__rdFil) {
            fecha.__rdFil = true;
            fecha.addEventListener("change", function () {
                aplicarFiltroFecha(fecha.value);
            });
        }

        var limpiar = $("[data-rd-fil-limpiar]");
        if (limpiar && !limpiar.__rdFil) {
            limpiar.__rdFil = true;
            limpiar.addEventListener("click", limpiarFiltrosPanel);
        }
    }

    /* Pinta la matriz completa. Idempotente: se puede llamar en cada refresco
       (compuerta de 15 s, BroadcastChannel, visibilitychange) sin recargar.
       El reparto de columnas se decide por ANCHO REAL disponible, no por el
       ancho de la ventana: al ceder el 20 % derecho a la bitácora la matriz
       se queda con menos espacio y `auto-fit` colaría una columna de más,
       recortando la última tarjeta. */
    /* ============================================================
       DISTRIBUCIÓN DE TARJETAS (v17.53)
       ------------------------------------------------------------
       Las tarjetas se agrupan en FILAS según la estructura operativa:

         Escritorio / tablet horizontal (>= 1024 px):
           1) Annex · La Puente · Tabaco
           2) CRS (55 %) · Embalse 140 (45 %)
           3) Patilla (1/3) · EWP (2/3)

         Tablet vertical / móvil (< 1024 px):
           1) Annex · La Puente
           2) Tabaco · Patilla
           3) CRS · Embalse 140
           4) EWP (ancho completo)

       La preferencia vive en CONFIG.geometria.matrizMonitoreo.distribucion
       y `proporciones`. Si un tajo no aparece en la distribución (o hay un
       filtro activo), se recalculan las filas con lo que quede: nunca se
       pierde información ni se deja hueco al final.
       ============================================================ */

    function confMatriz() {
        return (window.CONFIG && CONFIG.geometria && CONFIG.geometria.matrizMonitoreo) || {};
    }

    /* Suma las cuentas de varios tajos (Patilla = Norte + Sur). */
    function sumarCuentas(lista) {
        var c = { operativo: 0, standby: 0, down: 0, otro: 0, noreportado: 0 };
        (lista || []).forEach(function (t) {
            ["operativo", "standby", "down", "otro", "noreportado"].forEach(function (k) {
                c[k] += Number((t.cuenta || {})[k]) || 0;
            });
        });
        return c;
    }

    /* Construye las TARJETAS visuales: un grupo (Patilla) o un tajo suelto. */
    function tarjetasDeMatriz(tajos) {
        var cfg = confMatriz();
        var porClave = Object.create(null);
        (tajos || []).forEach(function (t) {
            porClave[normalizarClaveTajo(t.tajo)] = t;
        });
        var usados = Object.create(null);
        var salida = [];
        (cfg.tajosAgrupados || []).forEach(function (g) {
            var miembros = (g.miembros || []).map(function (m) {
                return porClave[normalizarClaveTajo(m)];
            }).filter(Boolean);
            if (!miembros.length) return;
            miembros.forEach(function (m) {
                usados[normalizarClaveTajo(m.tajo)] = true;
            });
            salida.push({
                clave: normalizarClaveTajo(g.titulo || miembros[0].tajo),
                titulo: g.titulo || miembros[0].tajo,
                grupo: miembros.length > 1,
                tajos: miembros,
                cuenta: sumarCuentas(miembros)
            });
        });
        (tajos || []).forEach(function (t) {
            var clave = normalizarClaveTajo(t.tajo);
            if (usados[clave]) return;
            salida.push({
                clave: clave,
                titulo: t.nombre,
                grupo: false,
                tajos: [t],
                cuenta: t.cuenta
            });
        });
        return salida;
    }

    /* Reparte las tarjetas en filas según el ancho real. */
    function filasDeTarjetas(tarjetas, vertical) {
        var cfg = confMatriz();
        var plan = vertical ? (cfg.distribucion || {}).vertical
            : (cfg.distribucion || {}).horizontal;
        var mapa = Object.create(null);
        tarjetas.forEach(function (c) { mapa[c.clave] = c; });
        var usados = Object.create(null);
        var filas = [];

        (plan || []).forEach(function (fila) {
            var keys = (fila || []).map(normalizarClaveTajo).filter(function (k) {
                return mapa[k] && !usados[k];
            });
            if (!keys.length) return;
            keys.forEach(function (k) { usados[k] = true; });
            filas.push(keys.map(function (k) { return mapa[k]; }));
        });

        /* Tarjetas fuera de plan (o filas vacías por un filtro): se añaden
           al final en filas de hasta 3 (horizontal) o 2 (vertical). */
        var resto = tarjetas.filter(function (c) { return !usados[c.clave]; });
        var porFila = vertical ? 2 : 3;
        while (resto.length) {
            filas.push(resto.splice(0, porFila));
        }
        /* Una tarjeta suelta no debe quedar a media fila si puede compartir:
           se compacta la última fila con la anterior cuando sobra una sola. */
        if (filas.length >= 2 && filas[filas.length - 1].length === 1
            && filas[filas.length - 2].length < porFila) {
            filas[filas.length - 2].push(filas[filas.length - 1][0]);
            filas.pop();
        }
        return filas;
    }

    /* Anchos (fr) de una fila: proporciones declaradas si coinciden en número
       de tarjetas; si no, columnas iguales. */
    function proporcionesDeFila(fila, indiceFila, vertical) {
        var cfg = confMatriz();
        var props = !vertical && (cfg.proporciones || {}).horizontal;
        var p = props && props[indiceFila];
        if (p && p.length === fila.length) return p;
        return fila.map(function () { return 1; });
    }

    /* Tarjeta HTML. `simple`: fila descriptiva; `grupo`: varias vistas. */
    function pintarMatriz() {
        var cont = $("[data-rd-matriz-grid]");
        if (!cont) return;

        var datos = construirMatriz();
        var g = datos.global;
        var total = g.operativo + g.standby + g.down + g.otro + (g.noreportado || 0);

        var setNum = function (sel, v) {
            var el = document.querySelector(sel);
            if (!el) return;
            /* Mientras no haya datos, el hueco del número queda VACÍO: el CSS
               dibuja ahí una cajita skeleton en lugar de un «0» que parecería
               una medición real. */
            if (!listo) { el.textContent = ""; return; }
            el.textContent = String(v);
        };
        /* `listo` = la primera lectura terminó. Si aún no, el esqueleto
           estático del HTML se conserva intacto. Con un corte histórico en
           vuelo tampoco se pinta: los números del día anterior pisarían los
           esqueletos y se leerían como si fueran de la fecha consultada. */
        var listo = estado.cargando !== true && (estado.__lecturaHecha === true);

        setNum("[data-rd-matriz-total]", total);
        setNum("[data-rd-matriz-num-operativo]", g.operativo);
        setNum("[data-rd-matriz-num-standby]", g.standby);
        setNum("[data-rd-matriz-num-down]", g.down);

        /* Conteo de «No reportado»: solo tiene sentido con una fecha
           histórica filtrada. En vivo se oculta para no añadir ruido. */
        var pildoraNoRep = document.querySelector("[data-rd-matriz-chip-noreportado]");
        if (pildoraNoRep) {
            var mostrarNoRep = esFechaHistorica(matrizFilFecha);
            pildoraNoRep.hidden = !mostrarNoRep;
            if (mostrarNoRep) {
                var numNoRep = document.querySelector("[data-rd-matriz-num-noreportado]");
                if (numNoRep) numNoRep.textContent = String(g.noreportado || 0);
            }
        }

        /* Refleja el filtro activo en los chips. */
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-rd-matriz-filtro]"),
            function (ch) {
                ch.classList.toggle("is-activo",
                    String(ch.getAttribute("data-rd-matriz-filtro") || "") === matrizFiltro);
            });

        /* SIN DATOS TODAVÍA: se deja el esqueleto del HTML. Pintar «No hay
           tajos con líneas configuradas» en el primer frame era uno de los
           falsos avisos de arranque. Lo mismo con un corte histórico que aún
           se está consultando.

           Y también se espera al histórico del formulario: si se pinta sin él,
           las bombas cuyo único estado vive en `BomRegistrosForm` salen grises
           y un instante después se recolorean. Un doble pintado gris → color
           es justo lo que el usuario percibe como «primero carga mal y luego
           carga bien». Con el esqueleto visible hasta tener las dos fuentes, el
           cambio a color es único. */
        if (!listo || (modoCorte() && histCache.cargando && !histCache.fecha)) return;
        /* ESPERA DE LA PRIMERA LECTURA del histórico del formulario.
           Solo aplica al ARRANQUE: si se pinta antes de tener esta fuente, las
           bombas cuyo único estado vive en `BomRegistrosForm` salen grises y un
           instante después se recolorean (doble pintado gris → color).
           Un `histFormCache` vacío (`[]`) es una lectura YA HECHA sin filas y
           NO debe bloquear: usarlo como condición congelaba el panel en cada
           tick de 10 s, porque `invalidarCachesVista()` lo pone en `null` cada
           vez y el refesco silencioso nunca llegaba a pintar. */
        if (!modoCorte() && histFormCache === null) {
            if (!histFormEnCurso) {
                cargarFilasFormulario().then(function () {
                    ultimoReportadoCache = null;
                    if (estado.modo === "matriz") requestAnimationFrame(pintarMatriz);
                }).catch(function () { /* sin cierres se pinta igual */ });
            }
            return;
        }

        if (!datos.tajos.length) {
            cont.innerHTML = '<p class="rd-matriz-vacia">No hay tajos con líneas '
                + "configuradas.</p>";
            return;
        }

        /* Texto de la leyenda del pie: cuántos tajos y bombas únicas. */
        pintarPieMatriz(datos);

        /* v17.53: «Sin clasificar» cierra la suma de los indicadores. */
        setNum("[data-rd-matriz-num-otro]", g.otro || 0);

        /* Tarjetas visuales (Patilla agrupada) repartidas en filas según el
           ancho real disponible. */
        /* v17.53: la orientación del reparto la decide el VIEWPORT, no el
           ancho del contenedor. En tablet horizontal (1024×768) la matriz
           recibe todo el ancho y cabe en el plan horizontal de 3/2/2; la
           tablet vertical (768×1024, 820×1180) usa el plan de 2 columnas. */
        var tarjetas = tarjetasDeMatriz(datos.tajos);
        var vertical = (window.innerWidth || 0) < 900;
        var filas = filasDeTarjetas(tarjetas, vertical);

        cont.classList.toggle("is-vertical", vertical);

        var htmlFilas = filas.map(function (fila, iFila) {
            var props = proporcionesDeFila(fila, iFila, vertical);
            var cols = props.map(function (p) { return (Number(p) || 1) + "fr"; }).join(" ");
            return '<div class="rd-matriz-row" style="grid-template-columns:' + cols + '">'
                + fila.map(function (card) {
                    return tarjetaMatrizHtml(card);
                }).join("")
                + "</div>";
        }).join("");

        cont.innerHTML = htmlFilas || '<p class="rd-matriz-vacia">No hay tajos con líneas '
            + "configuradas.</p>";

        aplicarFiltroMatriz();
        ajustarPadronEncabezados(cont);
    }

    /* v17.62: el título del tajo debe quedar CENTRADO geométricamente en la
       tarjeta. Los contadores están en absoluto a la derecha; para que el
       texto no se les meta debajo se reserva a ambos lados el ancho del bloque
       de contadores (`--rd-head-pad`). Se mide tras pintar y se repite al
       cambiar el tamaño: el valor es el MAYOR de la tarjeta, así todas las
       tarjetas de una fila comparten centrado. */
    var __rdPadRO = null;
    function ajustarPadronEncabezados(cont) {
        var raiz = cont || document;
        var cabeceras = raiz.querySelectorAll
            ? raiz.querySelectorAll(".rd-matriz-tajo-head")
            : [];
        if (!cabeceras.length) return;
        var mayor = 0;
        Array.prototype.forEach.call(cabeceras, function (h) {
            var mini = h.querySelector(".rd-matriz-mini");
            if (!mini) return;
            var w = Math.ceil(mini.getBoundingClientRect().width) || 0;
            if (w > mayor) mayor = w;
        });
        if (!mayor) return;
        var valor = mayor + 6; /* 6 px de aire */
        Array.prototype.forEach.call(cabeceras, function (h) {
            h.style.setProperty("--rd-head-pad", valor + "px");
        });
        /* Recalcular al redimensionar (una sola vez, sin acumular listeners). */
        if (!__rdPadRO && typeof ResizeObserver === "function") {
            var objetivo = cont && cont.nodeType === 1 ? cont : document.body;
            __rdPadRO = new ResizeObserver(function () {
                ajustarPadronEncabezados(cont);
            });
            __rdPadRO.observe(objetivo);
        }
    }

    /* Leyenda y totales del pie de la matriz (solo con datos reales). */
    function pintarPieMatriz(datos) {
        var pie = $("[data-rd-matriz-pie]");
        if (!pie) return;
        var tajos = (datos.tajos || []).length;
        var codigos = Object.create(null);
        var sinPos = 0;
        (datos.tajos || []).forEach(function (t) {
            (t.lineas || []).forEach(function (l) {
                (l.equipos || []).forEach(function (e) {
                    if (e.vacante || !e.codigo) return;
                    if (codigos[e.codigo]) return;
                    codigos[e.codigo] = true;
                    if (!marcaTipoMotorBomba(e.codigo)) sinPos += 1;
                });
            });
        });
        var total = Object.keys(codigos).length;
        var txt = $("[data-rd-matriz-pie-totales]");
        if (txt) {
            txt.textContent = tajos + (tajos === 1 ? " tajo · " : " tajos · ")
                + total + (total === 1 ? " bomba única" : " bombas únicas");
        }
        var sp = $("[data-rd-matriz-pie-sinpos]");
        if (sp) {
            sp.hidden = sinPos === 0;
            sp.textContent = "— Sin posición (" + sinPos + ")";
        }
        pie.hidden = false;
    }

    /* Celda de bomba (o hueco, o vacante). Devuelve el botón HTML. */
    function celdaMatrizHtml(t, c, f) {
        if (c.vacia) {
            return '<div class="rd-matriz-hueco" aria-hidden="true"'
                + ' style="grid-column:' + (c.col + 2) + '">'
                + escapar((CONFIG.geometria && CONFIG.geometria.matrizMonitoreo
                    && CONFIG.geometria.matrizMonitoreo.etiquetaSinBomba) || "—")
                + "</div>";
        }
        var e = c.equipo;
        if (e.vacante) {
            return '<button type="button" class="rd-matriz-celda rd-matriz-vacante"'
                + ' data-rd-matriz-vacante="' + escapar(e.posicionClave || "") + '"'
                + ' data-rd-matriz-tajo="' + escapar(t.tajo) + '"'
                + ' data-rd-matriz-linea="' + escapar(l0EsquemaPara(c, t)) + '"'
                + ' style="grid-column:' + (c.col + 2) + " / span " + c.span + '"'
                + ' title="' + escapar("Posición vacante · sin bomba instalada · " + (e.posicionClave || "")) + '">'
                + "Sin bomba instalada</button>";
        }        var esNoRep = e.clase === "noreportado";
        var col = esNoRep ? COLOR_NO_REPORTADO : MATRIZ_COLOR[e.clase];
        var esHistorico = !esNoRep && !e.cargando && e.estado.origen === "historico";
        var sinDato = !esNoRep && !(e.estado && e.estado.etiqueta);
        var etqCelda = esNoRep ? ETQ_NO_REPORTADO : etiquetaEstado(e.estado.etiqueta);
        /* v17.53: etiqueta de compartida DERIVADA de las líneas reales
           (Annex → L1/L2; EWP → L5/L6), nunca un texto fijo. */
        var etqComp = (c.etqComp && c.etqComp.length > 1)
            ? c.etqComp.join("/")
            : (c.compartida ? "L1/L2" : "");
        var titulo = e.codigo + " · " + etqCelda
            + " · " + textoNivelBomba(e.codigo, e.nivel)
            + (c.compartida ? " · compartida (" + etqComp + ")" : "")
            + (esHistorico
                ? " · último estado reportado"
                    + (e.estado.cuando ? " " + horaBitacora(e.estado.cuando) : "")
                : "");
        var boton = '<button type="button" class="rd-matriz-celda"'
            + ' data-rd-matriz-celda="' + escapar(e.codigo) + '"'
            + ' data-rd-matriz-tajo="' + escapar(t.tajo) + '"'
            + ' data-rd-matriz-linea="' + escapar(l0EsquemaPara(c, t)) + '"'
            + (c.span > 1 ? ' data-rd-matriz-span="' + c.span + '"' : "")
            + (c.compartida ? ' data-rd-matriz-compartida="1"' : "")
            + (sinDato ? ' data-rd-matriz-sin-dato="1"' : "")
            + (esNoRep ? ' data-rd-matriz-noreportado="1"' : "")
            + (esHistorico ? ' data-rd-matriz-historico="1"' : "")
            + ' data-rd-matriz-estado="' + e.clase + '"'
            + ' style="background:' + col.bg + ';color:' + col.fg
            + (esNoRep ? ";border:1px solid " + col.borde : "") + '"'
            + ' title="' + escapar(titulo) + '">'
            + escapar(e.corto)
            + (e.enCola ? '<i class="rd-matriz-cola" aria-hidden="true"></i>' : "")
            + (function () {
                var mk = marcaTipoMotorBomba(e.codigo);
                if (!mk) return "";
                return '<span class="rd-matriz-acc ' + mk.clase + '" title="'
                    + escapar(mk.titulo) + '" aria-hidden="true">' + mk.letra + "</span>";
            })()
            + "</button>";

        /* v17.53: una bomba COMPARTIDA ocupa las dos columnas pero la BOMBA
           conserva el MISMO tamaño y queda CENTRADA entre ellas; la etiqueta
           «L1/L2» / «L5/L6» va discreta al lado. Antes la celda se estiraba a
           lo ancho de las dos columnas. */
        if (c.span > 1 || c.compartida) {
            return '<div class="rd-matriz-shared"'
                + ' style="grid-column:' + (c.col + 2) + " / span " + c.span + '">'
                + boton
                + (etqComp ? '<span class="rd-matriz-comp">' + escapar(etqComp) + "</span>" : "")
                + "</div>";
        }
        return '<div class="rd-matriz-cellwrap" style="grid-column:' + (c.col + 2) + '">'
            + boton + "</div>";
    }

    /* Indicadores compactos del encabezado de una tarjeta. */
    function cabeceraCuentaHtml(cuenta) {
        var c = cuenta || {};
        return '<span class="rd-matriz-mini">'
            + (c.operativo ? '<span class="rd-matriz-mini-it" data-estado="operativo">'
                + '<i class="rd-matriz-punto" aria-hidden="true"></i>' + c.operativo + "</span>" : "")
            + (c.standby ? '<span class="rd-matriz-mini-it" data-estado="standby">'
                + '<i class="rd-matriz-punto" aria-hidden="true"></i>' + c.standby + "</span>" : "")
            + (c.down ? '<span class="rd-matriz-mini-it" data-estado="down">'
                + '<i class="rd-matriz-punto" aria-hidden="true"></i>' + c.down + "</span>" : "")
            + (c.otro ? '<span class="rd-matriz-mini-it" data-estado="otro">'
                + '<i class="rd-matriz-punto" aria-hidden="true"></i>' + c.otro + "</span>" : "")
            + "</span>";
    }

    /* Tarjeta visual: un tajo (rejilla o fila simple) o un grupo (Patilla). */
    function tarjetaMatrizHtml(card) {
        /* ---- Grupo (Patilla): una fila por vista, con línea separadora. ---- */
        if (card.grupo) {
            var filasGrupo = card.tajos.map(function (t) {
                var sf = t.simpleFila;
                if (!sf) {
                    /* Una vista del grupo que no es «simple» no debería pasar;
                       se muestra igual como rejilla compacta. */
                    return '<div class="rd-matriz-grupo-fila">'
                        + '<div class="rd-matriz-grupo-txt"><p class="rd-matriz-grupo-nom">'
                        + escapar(t.nombre) + "</p></div>"
                        + rejillaTajoHtml(t) + "</div>";
                }
                return '<div class="rd-matriz-grupo-fila" data-matriz-tajo="' + escapar(t.tajo) + '">'
                    + '<div class="rd-matriz-grupo-txt">'
                    + '  <p class="rd-matriz-grupo-nom">' + escapar(sf.nombre) + "</p>"
                    + '  <p class="rd-matriz-grupo-meta">'
                    + '<i class="rd-matriz-ldot" style="background:' + escapar(sf.color || MATRIZ_COLOR_LINEA.sin) + '"'
                    + ' data-linea-clave="' + escapar(sf.clave || "sin") + '"'
                    + ' role="img" aria-label="' + escapar("Estado de " + (sf.linea || "la línea") + ": "
                        + (sf.etiqueta || "Sin estado")) + '"'
                    + ' title="' + escapar(tooltipLinea(sf)) + '"></i>'
                    + escapar(sf.linea) + " · " + escapar(sf.nivel) + "</p>"
                    + (sf.destino
                        ? '  <p class="rd-matriz-grupo-dest">'
                            + '<span aria-hidden="true">&rarr;</span> '
                            + escapar(sf.destino) + "</p>"
                        : "")
                    + "</div>"
                    + '<div class="rd-matriz-grupo-bomba">'
                    + celdaMatrizHtml(t, Object.assign({}, sf.c, { col: 0, span: 1 }), null)
                    + "</div>"
                    + "</div>";
            }).join("");
            return '<article class="rd-matriz-tajo rd-matriz-grupo"'
                + ' data-matriz-grupo="' + escapar(card.clave) + '"'
                + ' data-matriz-tajo="' + escapar(card.tajos[0].tajo) + '">'
                + '<header class="rd-matriz-tajo-head">'
                + '<h3 class="rd-matriz-tajo-nom">' + escapar(String(card.titulo).toUpperCase()) + "</h3>"
                + cabeceraCuentaHtml(card.cuenta)
                + "</header>"
                + '<div class="rd-matriz-grupo-filas">' + filasGrupo + "</div>"
                + "</article>";
        }

        /* ---- Tajo simple: una sola bomba → fila descriptiva. ---- */
        var t = card.tajos[0];
        if (t.simple && t.simpleFila) {
            var sf2 = t.simpleFila;
            return '<article class="rd-matriz-tajo rd-matriz-tajo-simple"'
                + ' data-matriz-tajo="' + escapar(t.tajo) + '"'
                + ' data-lineas="' + t.lineas.length + '"'
                + ' data-filas="' + t.filas.length + '">'
                + '<header class="rd-matriz-tajo-head">'
                + '<h3 class="rd-matriz-tajo-nom">' + escapar(t.nombre.toUpperCase()) + "</h3>"
                + cabeceraCuentaHtml(t.cuenta)
                + "</header>"
                + '<div class="rd-matriz-simple-fila">'
                + '  <div class="rd-matriz-grupo-txt">'
                + '    <p class="rd-matriz-grupo-nom">' + escapar(sf2.nombre) + "</p>"
                + '    <p class="rd-matriz-grupo-meta">'
                + '<i class="rd-matriz-ldot" style="background:' + escapar(sf2.color || MATRIZ_COLOR_LINEA.sin) + '"'
                + ' data-linea-clave="' + escapar(sf2.clave || "sin") + '"'
                + ' role="img" aria-label="' + escapar("Estado de " + (sf2.linea || "la línea") + ": "
                    + (sf2.etiqueta || "Sin estado")) + '"'
                + ' title="' + escapar(tooltipLinea(sf2)) + '"></i>'
                + escapar(sf2.linea) + " · "
                + escapar(sf2.nivel) + "</p>"
                + (sf2.destino
                    ? '    <p class="rd-matriz-grupo-dest"><span aria-hidden="true">&rarr;</span> '
                        + escapar(sf2.destino) + "</p>" : "")
                + "  </div>"
                + '  <div class="rd-matriz-grupo-bomba">'
                + celdaMatrizHtml(t, Object.assign({}, sf2.c, { col: 0, span: 1 }), null)
                + "  </div>"
                + "</div>"
                + "</article>";
        }

        /* ---- Tajo con rejilla ---- */
        return '<article class="rd-matriz-tajo" data-matriz-tajo="' + escapar(t.tajo) + '"'
            + ' data-lineas="' + t.lineas.length + '"'
            + ' data-filas="' + t.filas.length + '"'
            + '>'
            + '<header class="rd-matriz-tajo-head">'
            + '<h3 class="rd-matriz-tajo-nom">' + escapar(t.nombre.toUpperCase()) + "</h3>"
            + cabeceraCuentaHtml(t.cuenta)
            + "</header>"
            + rejillaTajoHtml(t)
            + "</article>";
    }

    /* Tooltip + etiqueta accesible del encabezado de una línea (v17.62).
       Los conteos salen del estado REAL de las bombas de esa línea en el corte
       consultado; participan las compartidas (185, 231, 294) en ambas líneas. */
    function tooltipLinea(l) {
        var c = l.conteo || { operativo: 0, standby: 0, down: 0, otro: 0, noreportado: 0 };
        var partes = [
            l.esquema + " · Línea " + (String(l.id || "").replace(/^L/i, "") || "—"),
            "Estado: " + (l.etiqueta || l.clave || "Sin estado"),
            "Bombas operativas: " + (c.operativo || 0),
            "Bombas Standby: " + (c.standby || 0),
            "Bombas Down: " + (c.down || 0)
        ];
        if (c.otro) partes.push("Bombas sin clasificar: " + c.otro);
        if (c.noreportado) partes.push("Bombas sin reporte en el corte: " + c.noreportado);
        if (l.destino) partes.push("Destino: " + l.destino);
        return partes.join(" · ");
    }

    /* Rejilla Nivel × líneas de un tajo. */
    function rejillaTajoHtml(t) {
        var heads = '<div class="rd-matriz-lhead rd-matriz-lhead-nivel">'
            + '<span class="rd-matriz-lnom">Nivel</span></div>'
            + t.lineas.map(function (l) {
                var sinDatoLinea = l.clave === "sin" ? ' data-sin-dato="1"' : "";
                /* v17.62: círculo de estado antes del identificador (recupera
                   el `.rd-matriz-ldot` que se perdió en el rediseño v17.53).
                   El color lo manda la MISMA autoridad que el mapa. */
                return '<div class="rd-matriz-lhead"' + sinDatoLinea
                    + ' data-linea-clave="' + escapar(l.clave) + '"'
                    + ' title="' + escapar(tooltipLinea(l)) + '"'
                    + ' aria-label="' + escapar(tooltipLinea(l)) + '"'
                    + ' tabindex="0" role="group">'
                    + '<i class="rd-matriz-ldot" style="background:' + escapar(l.color) + '"'
                    + ' aria-hidden="true"></i>'
                    + '<span class="rd-matriz-lnom">' + escapar(l.esquema) + "</span>"
                    + "</div>";
            }).join("");

        var filasHtml = t.filas.map(function (f) {
            var celdas = f.celdas.map(function (c) {
                return celdaMatrizHtml(t, c, f);
            }).join("");
            return '<div class="rd-matriz-fila">'
                + '<div class="rd-matriz-nivelcelda" title="'
                + escapar(f.nivel) + '">' + escapar(f.nivel) + "</div>"
                + celdas
                + "</div>";
        }).join("");

        return '<div class="rd-matriz-matriz" style="--cols:' + t.lineas.length + '">'
            + '  <div class="rd-matriz-heads">' + heads + "</div>"
            + '  <div class="rd-matriz-filas">' + filasHtml + "</div>"
            + "</div>";
    }

    /* Atenúa las celdas que no coinciden con el filtro y resalta las que sí.
       Con el filtro vacío se ve todo sin atenuación. */
    function aplicarFiltroMatriz() {
        var celdas = document.querySelectorAll("[data-rd-matriz-celda]");
        var hay = !!matrizFiltro;
        Array.prototype.forEach.call(celdas, function (c) {
            var coincide = !hay || c.getAttribute("data-rd-matriz-estado") === matrizFiltro;
            c.classList.toggle("is-atenuada", hay && !coincide);
            c.classList.toggle("is-resaltada", hay && coincide);
        });
        Array.prototype.forEach.call(
            document.querySelectorAll(".rd-matriz-tajo"),
            function (art) {
                var visibles = art.querySelectorAll(
                    "[data-rd-matriz-celda].is-resaltada, [data-rd-matriz-celda]:not(.is-atenuada)");
                art.classList.toggle("is-sin-coincidencias", hay && visibles.length === 0);
            });
    }

    function enlazarMatriz() {
        /* Filtros rápidos: tocar el activo lo quita (vuelve a «Todas»). */
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-rd-matriz-filtro]"),
            function (ch) {
                if (ch.__rdMatriz) return;
                ch.__rdMatriz = true;
                ch.addEventListener("click", function () {
                    var f = String(ch.getAttribute("data-rd-matriz-filtro") || "");
                    matrizFiltro = (matrizFiltro === f) ? "" : f;
                    Array.prototype.forEach.call(
                        document.querySelectorAll("[data-rd-matriz-filtro]"),
                        function (x) { x.classList.remove("is-activo"); });
                    if (!matrizFiltro) {
                        var todas = document.querySelector('[data-rd-matriz-filtro=""]');
                        if (todas) todas.classList.add("is-activo");
                    } else {
                        ch.classList.add("is-activo");
                    }
                    aplicarFiltroMatriz();
                });
            });

        /* Delegación: las celdas se recrean en cada repintado. */
        var grid = $("[data-rd-matriz-grid]");
        if (grid && !grid.__rdMatriz) {
            grid.__rdMatriz = true;
            grid.addEventListener("click", function (ev) {
                var vac = ev.target.closest
                    ? ev.target.closest("[data-rd-matriz-vacante]") : null;
                if (vac) {
                    if (estado.modo === "estado") {
                        abrirMontajeVacantePorClave(vac.getAttribute("data-rd-matriz-vacante"));
                    }
                    return;
                }
                var celda = ev.target.closest
                    ? ev.target.closest("[data-rd-matriz-celda]") : null;
                if (!celda) return;
                abrirPopMatriz(celda.getAttribute("data-rd-matriz-celda"),
                    celda.getAttribute("data-rd-matriz-tajo"),
                    celda.getAttribute("data-rd-matriz-linea"));
            });
        }

        /* Cerrar el popover: fondo, Escape o botón.
           `.rd-matriz-pop-verhist` NO debe cerrar el popover: su handler ya
           cierra y filtra en el orden correcto. Sin esta exclusión, el clic
           burbujeaba hasta aquí y el velo se cerraba antes de leer el código,
           dejando la tarjeta visible pero sin efecto aparente. */
        var pop = $("[data-rd-matriz-pop]");
        if (pop && !pop.__rdMatriz) {
            pop.__rdMatriz = true;
            pop.addEventListener("click", function (ev) {
                if (ev.target.closest && ev.target.closest("[data-rd-matriz-verbita]")) return;
                if (ev.target === pop) cerrarPopMatriz();
            });
            document.addEventListener("keydown", function (ev) {
                if (ev.key === "Escape" && pop && !pop.hidden) cerrarPopMatriz();
            });
        }

        /* El número de columnas depende del ANCHO REAL de la grilla. Al
           rotar la tablet o redimensionar, se recalcula sin recargar. */
        if (!window.__rdMatrizResize) {
            window.__rdMatrizResize = true;
            var pendiente = 0;
            var recalcular = function () {
                if (estado.modo !== "matriz") return;
                pintarMatriz();
            };
            window.addEventListener("resize", function () {
                if (pendiente) clearTimeout(pendiente);
                pendiente = setTimeout(function () {
                    pendiente = 0;
                    recalcular();
                }, 160);
            });
            /* El ancho real solo se conoce cuando el panel ya tiene layout.
               Sin este segundo pase, abrir `?modo=matriz` desde otra vista
               podía fijar las columnas con `clientWidth = 0`. */
            setTimeout(recalcular, 120);
        }
    }

    function cerrarPopMatriz() {
        var pop = $("[data-rd-matriz-pop]");
        if (!pop) return;
        pop.hidden = true;
        var caja = $("[data-rd-matriz-pop-caja]");
        if (caja) caja.innerHTML = "";
        quitarResaltadoMatriz();
        sincronizarVisibilidadNotificaciones();
    }

    /* Mini-sección «Historial reciente de esta bomba» dentro del detalle de la
       celda. Sale del feed YA cargado (sin peticiones extra) para diagnosticar
       fallas repetitivas sin salir de la pantalla. */
    function historialPopHtml(codigo) {
        var props = historialBomba(codigo, 6);
        /* EVENTO DEL ENLACE DIRECTO: si el correo apuntó a un evento
           concreto, se antepone y se destaca SIEMPRE (aunque quede fuera de
           la ventana de 7 días o de los 6 movimientos recientes). Su estado es
           el del EVENTO, no el estado actual de la bomba: la ficha muestra los
           dos por separado. */
        var destacado = "";
        if (enlaceDirecto && enlaceDirecto.evento
            && String(enlaceDirecto.evento.bomba) === String(codigo)) {
            destacado = eventoDestacadoHtml(enlaceDirecto.evento, enlaceDirecto.previo);
            /* El evento destacado no se repite en la lista de recientes. */
            var idDest = Number(enlaceDirecto.evento.itemId) || 0;
            props = props.filter(function (e) {
                return !(idDest && Number(e.itemId) === idDest);
            });
        }
        var filas = props.map(function (e) {
            /* FILA 1: qué cambió + cuándo. La transición usa el mismo lenguaje
               que el panel derecho (badge del estado nuevo) y la hora queda a
               la derecha en tipografía discreta. */
            var clase = e.clase || "otro";
            var transicion = (e.previo
                ? '<span class="rd-matriz-hp-prev">' + escapar(etiquetaEstado(e.previo))
                    + "</span>"
                    + '<span class="rd-matriz-hp-arrow" aria-hidden="true">&rarr;</span>'
                : '<span class="rd-matriz-hp-arrow" aria-hidden="true">&rarr;</span>')
                + '<span class="rd-matriz-hp-pill" data-estado="' + clase + '">'
                + escapar(etiquetaEstado(e.estado)) + "</span>";

            /* FILA 2: solo en Down y Standby. Un Operativo no tiene causa que
               explicar y las cadenas técnicas crudas («Horas 12/0/0») se
               retiraron: no aportaban y ensuciaban la tarjeta. El historial
               solo trae eventos de `BomBitacoraEstados`, así que todos son
               cambios de estado declarados. */
            var detalle = "";
            if ((clase === "down" || clase === "standby") && e.motivo) {
                detalle += '<span class="rd-matriz-hp-causa">Causa: '
                    + escapar(e.motivo) + "</span>";
            }
            if (e.observaciones) {
                detalle += '<span class="rd-matriz-hp-obs">'
                    + escapar(e.observaciones) + "</span>";
            }

            /* FILA 3: responsable, al pie y en gris, igual que el panel. */
            var tecnico = e.tecnico
                ? '<span class="rd-matriz-hp-tec">' + escapar(e.tecnico) + "</span>"
                : "";

            return '<li class="rd-matriz-hp-ev" data-estado="' + clase + '">'
                + '<span class="rd-matriz-hp-f1">'
                + '<span class="rd-matriz-hp-tx">' + transicion + "</span>"
                + '<span class="rd-matriz-hp-hora">' + escapar(horaBitacora(e.cuando))
                + (e.enCola ? " &middot; en cola" : "") + "</span>"
                + "</span>"
                + detalle
                + tecnico
                + "</li>";
        }).join("");

        return '<section class="rd-matriz-hp">'
            + '<header class="rd-matriz-hp-head">'
            + "<h4>Historial reciente de esta bomba</h4>"
            + "</header>"
            + destacado
            + (filas
                ? '<ul class="rd-matriz-hp-list">' + filas + "</ul>"
                : (destacado ? "" : '<p class="rd-matriz-hp-vacia">Sin cambios registrados.</p>'))
            + "</section>";
    }

    /* Fila del evento señalado por el enlace del correo. Se pinta aparte del
       historial reciente, con el rótulo del evento, la transición histórica
       (estado anterior → estado del evento) y sus datos propios. */
    function eventoDestacadoHtml(ev, previo) {
        if (!ev) return "";
        var clase = claseMatriz(normalizarEstado(ev.estado));
        var etqPrevio = previo ? (typeof previo === "string" ? previo : (previo.estado || "")) : "";
        var transicion = (etqPrevio
            ? '<span class="rd-matriz-hp-prev">' + escapar(etiquetaEstado(etqPrevio))
                + "</span>"
                + '<span class="rd-matriz-hp-arrow" aria-hidden="true">&rarr;</span>'
            : "")
            + '<span class="rd-matriz-hp-pill" data-estado="' + clase + '">'
            + escapar(etiquetaEstado(ev.estado)) + "</span>";

        var motivo = "";
        if (clase === "down" || clase === "standby") {
            var api = window.SPApi;
            var cod = clase === "down" ? ev.motivoDown : ev.motivoStandby;
            motivo = cod
                ? (api && typeof api.etiquetaMotivo === "function"
                    ? api.etiquetaMotivo(cod) : String(cod))
                : "";
        }

        return '<div class="rd-matriz-hp-dest" data-rd-hp-destacado>'
            + '<span class="rd-matriz-hp-dest-tag">Evento del correo · #'
            + escapar(String(ev.itemId || "")) + "</span>"
            + '<span class="rd-matriz-hp-f1">'
            + '<span class="rd-matriz-hp-tx">' + transicion + "</span>"
            + '<span class="rd-matriz-hp-hora">' + escapar(horaBitacora(ev.cuando))
            + "</span></span>"
            + (motivo ? '<span class="rd-matriz-hp-causa">Causa: ' + escapar(motivo) + "</span>" : "")
            + (ev.observaciones ? '<span class="rd-matriz-hp-obs">'
                + escapar(ev.observaciones) + "</span>" : "")
            + (ev.tecnico ? '<span class="rd-matriz-hp-tec">' + escapar(ev.tecnico) + "</span>" : "")
            + "</div>";
    }

    /* Detalle rápido de una celda. Muestra el código COMPLETO, tajo, línea,
       estado vigente, motivo legible y la hora si el reporte es de hoy. */
    function abrirPopMatriz(codigo, tajo, linea) {
        var pop = $("[data-rd-matriz-pop]");
        var caja = $("[data-rd-matriz-pop-caja]");
        if (!pop || !caja) return;

        var est = estadoDeBombaMatriz(codigo, "");
        var destacaEvento = !!(enlaceDirecto && enlaceDirecto.evento
            && String(enlaceDirecto.evento.bomba) === String(codigo));
        var noRep = !!est.noReportado;
        var clase = noRep ? "noreportado" : claseMatriz(est.norm);
        var color = noRep ? COLOR_NO_REPORTADO : MATRIZ_COLOR[clase];

        var api = window.SPApi;
        var motivo = est.motivo && api && typeof api.etiquetaMotivo === "function"
            ? api.etiquetaMotivo(est.motivo)
            : (est.motivo ? String(est.motivo) : "");

        /* REGLA DE CAUSAS: solo Standby y Down tienen motivo que explicar. Si
           la bomba está Operativa o «No reportado», la fila MOTIVO se omite
           por completo. */
        var estadoNorm = normalizarEstado(est.etiqueta);
        var conCausa = estadoNorm === "down" || estadoNorm === "standby";
        if (!conCausa || noRep) motivo = "";

        /* Observaciones del último reporte de esta bomba: contexto útil que
           antes no se veía en el detalle. Se toma el evento más reciente que
           las tenga. */
        var ultObs = "";
        var recientes = historialBomba(codigo, 8);
        for (var oi = 0; oi < recientes.length; oi++) {
            var ob = String(recientes[oi].observaciones || "").trim();
            if (ob) { ultObs = ob; break; }
        }

        /* Solo se muestra la hora si el reporte es de HOY en Bogotá. En corte
           histórico la hora que importa es la del último cambio de ESE día, y
           se etiqueta con el día del corte para que no se confunda con hoy. */
        var hoy = diaBogotaDe(new Date().toISOString());
        var dia = diaBogotaDe(est.cuando);
        var hora = "";
        if (noRep) {
            hora = "";
        } else if (fechaCorteActiva()) {
            /* Con fecha filtrada, la hora solo tiene sentido si el veredicto
               pertenece a ese mismo día. */
            hora = dia === fechaCorteActiva() ? horaCorta(est.cuando) : "";
        } else if (hoy && dia === hoy) {
            hora = horaCorta(est.cuando);
        } else if (est.cuando) {
            /* MODO VIVO: se muestra el último estado reportado aunque NO sea
               de hoy, con su día. Un hueco no dice nada; la fecha deja claro
               que el dato es antiguo. */
            hora = horaBitacora(est.cuando);
        }
        var esVivo = est.origen === "bitacora" && !modoCorte();

        var puede = permisos.cargado && !permisos.soloVista && permisos.registrar
            && permisos.puedeEscribirLista !== false
            && permisos.escrituraGlobal !== false;

        caja.innerHTML = ''
            + '<div class="rd-matriz-pop-head">'
            + '  <span class="rd-matriz-pop-ico" style="background:' + color.bg
            + ';color:' + color.fg + '">' + escapar(cortoCodigo(codigo)) + "</span>"
            + '  <div class="rd-matriz-pop-id">'
            + '    <h3 id="rd-matriz-pop-tit">Bomba ' + escapar(codigo) + "</h3>"
            + '    <p class="rd-matriz-pop-meta">' + escapar(nombreTajo(tajo))
            + " · " + escapar(linea) + "</p>"
            + "  </div>"
            + '  <button type="button" class="rd-matriz-pop-cerrar" data-rd-matriz-cerrar'
            + '          aria-label="Cerrar">'
            + '    <svg viewBox="0 0 24 24" width="18" height="18" fill="none"'
            + '         stroke="currentColor" stroke-width="2" stroke-linecap="round">'
            + '      <path d="M6 6l12 12M18 6L6 18"/></svg>'
            + "  </button>"
            + "</div>"
            + '<dl class="rd-matriz-pop-datos">'
            /* Con un evento del correo destacado, esta fila es el estado
               VIGENTE de la bomba y el evento es un estado histórico: el
               rótulo lo dice para que no se lean como el mismo dato. */
            + "  <div><dt>" + (destacaEvento ? "Estado actual" : "Estado") + "</dt><dd><span class=\"rd-matriz-pop-pill\" style=\"background:"
            + color.bg + ";color:" + color.fg + '">' + escapar(etiquetaEstado(est.etiqueta)) + "</span></dd></div>"
            /* NIVEL: dato administrable de BomEstaciones. Sin configurar se
               dice explícitamente; no se omite la fila ni se inventa valor. */
            + "  <div><dt>Nivel</dt><dd"
            + (nivelConfiguradoBomba(codigo, "") ? "" : ' class="is-sin-nivel"') + ">"
            + escapar(textoNivelBomba(codigo, "")) + "</dd></div>"
            /* ACCIONAMIENTO: dato administrable. Sin definir se dice
               explícitamente y no se deduce del nombre ni del código. */
            /* TIPO DE MOTOR: dato de Ellipse vía BomActivos. Se distinguen
               cuatro escenarios (valor, sin motor identificado, sin
               coincidencia y error de carga) para no inventar el tipo.
               La fila «Accionamiento» se retiró de la ficha (v16.22): el
               accionamiento se edita en el panel de administración y aquí solo
               se muestra el tipo de motor, que es el dato de Ellipse. */
            + "  <div><dt>Tipo de motor</dt><dd"
            + (("Eléctrica|Diésel|Electrosumergible").indexOf(etiquetaTipoMotorBomba(codigo)) !== -1
                ? "" : ' class="is-sin-nivel"') + ">"
            + escapar(textoTipoMotorBomba(codigo)) + "</dd></div>"
            + (motivo ? "  <div><dt>Motivo</dt><dd>" + escapar(motivo) + "</dd></div>" : "")
            + (hora ? "  <div><dt>Reportado</dt><dd>" + (esVivo ? "En vivo · " : "") + escapar(hora) + "</dd></div>" : "")
            + (ultObs ? "  <div class=\"rd-matriz-pop-obs\"><dt>Observaciones</dt><dd>"
                + escapar(ultObs) + "</dd></div>" : "")
            + "</dl>"
            + historialPopHtml(codigo)
            /* El salto al historial vive al PIE del detalle, no en la cabecera
               del bloque de historial: ahí competía con el título. Así cierra
               la tarjeta como una acción más, después de revisar las filas. */
            + '<button type="button" class="rd-matriz-pop-verhist"'
            + '        data-rd-matriz-verbita>'
            + '  <svg viewBox="0 0 24 24" width="15" height="15" fill="none"'
            + '       stroke="currentColor" stroke-width="2" stroke-linecap="round">'
            + '    <path d="M4 6h16M4 12h16M4 18h10"/></svg>'
            + "  Ver esta bomba en el historial"
            + "</button>";

        pop.hidden = false;
        /* v17.51: el detalle tapa con su velo y las notificaciones
           operativas no deben quedar flotando encima del fondo. */
        sincronizarVisibilidadNotificaciones();

        var cerrar = caja.querySelector("[data-rd-matriz-cerrar]");
        if (cerrar) cerrar.addEventListener("click", cerrarPopMatriz);

        /* Salto cruzado: filtra el historial por esta bomba y lleva el foco al
           panel. Se CIERRA el detalle antes de filtrar: si la tarjeta se queda
           abierta, tapa la columna del historial justo cuando el usuario quiere
           verla. El resaltado se aplica DESPUÉS del cierre porque
           `cerrarPopMatriz()` lo retira al limpiar el popover. */
        var verBita = caja.querySelector("[data-rd-matriz-verbita]");
        if (verBita) {
            verBita.addEventListener("click", function () {
                bitBomba = String(codigo || "");
                cerrarPopMatriz();
                pintarFeedBitacora();
                resaltarCeldaMatriz(codigo);
                var panel = $("[data-rd-bitacora]");
                try {
                    if (panel && panel.scrollIntoView) {
                        panel.scrollIntoView({ block: "nearest", behavior: "smooth" });
                    }
                } catch (e) { /* sin scroll suave no pasa nada */ }
            });
        }
    }

    /* Busca la representación de la bomba en el modelo de SU tajo, con la
       forma que espera `abrirModalEstado` (código, líneas, nivel, estado). */
    function buscarBombaDeTajo(tajo, codigo) {
        var modelo = construirModelo(tajo);
        var cod = codigoNumerico(codigo);
        var encontrada = null;
        modelo.lineas.forEach(function (l) {
            l.equipos.forEach(function (e) {
                if (encontrada) return;
                if (e.codigo !== cod) return;
                encontrada = {
                    codigo: e.codigo,
                    lineas: [l.esquema || l.id],
                    nivel: e.nivel || "",
                    estado: e.estado
                };
            });
        });
        return encontrada;
    }

    /* Salta al diagrama del tajo en el modo pedido. Se prefiere «Reportar
       estado» (es el flujo natural tras mirar la matriz); si el usuario no
       puede reportar, cae a «Horas operativas». */
    function irAlTajoDesdeMatriz(tajo, codigo) {
        var puedeEstado = permisos.cargado && !permisos.soloVista && permisos.registrar;
        mostrarCortina("Abriendo " + nombreTajo(tajo));

        estado.tajo = tajo;
        estado.modo = puedeEstado ? "estado" : "horas";
        try {
            var sel = $("[data-rd-tajo]");
            if (sel) {
                if (!sel.options.length) {
                    sel.innerHTML = tajosDisponibles().map(function (x) {
                        return '<option value="' + escapar(x) + '">' + escapar(nombreTajo(x)) + "</option>";
                    }).join("");
                }
                sel.value = tajo;
            }
        } catch (e) { /* la barra puede no existir todavía */ }

        escribirModoEnUrl(estado.modo);
        aplicarModo();

        var espera = window.requestAnimationFrame
            ? window.requestAnimationFrame.bind(window)
            : function (fn) { return setTimeout(fn, 16); };
        espera(function () { ocultarCortina(); });

        /* Recargar el contexto del tajo nuevo es lo que trae sus registros.
           Se hace después de pintar para no bloquear la transición. */
        Promise.resolve()
            .then(function () { return cargarContexto(true); })
            .then(function () {
                if (codigo && puedeEstado) {
                    var b = buscarBombaDeTajo(tajo, codigo);
                    if (b) abrirModalEstado(b);
                }
            })
            .catch(function () { /* la carga ya avisa por su cuenta */ });
    }

    /* ============================================================
       HISTORIAL DE ESTADOS (columna derecha de la matriz)
       ------------------------------------------------------------
       Responde a «qué cambió y por qué» sin salir de la vista. Se alimenta de
       las DOS fuentes que ya existen, sin listas nuevas:

         · `BomBitacoraEstados` (append-only) vía `SPApi.getEventosBitacora()`
         · la cola offline `rd_cola_estados_v1`, marcada «En cola»

       La causa se resuelve SIEMPRE con `SPApi.etiquetaMotivo()` sobre el
       catálogo compartido (`CONFIG.historico.codigosMotivo`), así que se lee
       «15 · BAJA POTENCIA» y nunca el número suelto.

       La transición (`Operativo → Down`) se deduce del evento inmediatamente
       anterior de la MISMA bomba dentro de la ventana de 7 días: la lista es
       append-only, así que el anterior es fiable. Si no hay anterior se pinta
       «Estado: Down», sin inventar el origen.
       ============================================================ */

    var bitFiltro = "";          // "" | "down" | "standby"
    var bitBomba = "";           // código completo, filtro por bomba
    var bitEventos = [];         // ascendente (más antiguo primero)
    var bitPendientes = [];      // reflejo optimista hasta que el POST confirma
    var bitFirmas = null;        // claves ya vistas, para animar solo lo nuevo
    var bitEnCurso = null;       // guardia contra lecturas simultáneas
    var bitListo = false;        // la primera lectura del historial ya terminó
    var bitRepetir = false;      // hubo un cambio mientras se leía

    /* Estado ANTERIOR por evento. SharePoint no guarda la transición: la lista
       es append-only y solo conserva el estado NUEVO. Para poder pintar
       «Operativo → Down» en el primer cambio de una bomba (sin eventos previos
       en la ventana de 7 días) se recuerda aquí el vigente al momento del
       envío, indexado por bomba+instante+estado. Se persiste en localStorage
       para que sobreviva a una recarga de la tablet. */
    var CLAVE_PREVIOS = "rd_bit_previos_v1";

    function leerPreviosLocales() {
        try {
            var bruto = window.localStorage.getItem(CLAVE_PREVIOS);
            var obj = bruto ? JSON.parse(bruto) : {};
            return obj && typeof obj === "object" ? obj : {};
        } catch (e) { return {}; }
    }

    function guardarPrevioLocal(clave, previo) {
        if (!clave || !previo) return;
        try {
            var obj = leerPreviosLocales();
            obj[clavePrevioNorm(clave)] = String(previo);
            /* Tope defensivo: la ventana de la bitácora es de 7 días, así que
               no hace falta acumular cientos de entradas. */
            var claves = Object.keys(obj);
            if (claves.length > 400) {
                claves.slice(0, claves.length - 400).forEach(function (k) { delete obj[k]; });
            }
            window.localStorage.setItem(CLAVE_PREVIOS, JSON.stringify(obj));
        } catch (e) { /* sin almacenamiento simplemente no se recuerda */ }
    }

    /* Clave estable de una transición. SharePoint devuelve `FECHA_HORA` sin
       los milisegundos que sí lleva el instante del evento recién creado, así
       que se compara solo hasta el minuto: nunca falla por un `.123`. */
    function clavePrevio(bomba, cuando, estado) {
        return clavePrevioNorm(String(bomba || "") + "|" + String(cuando || "")
            + "|" + String(estado || ""));
    }

    function clavePrevioNorm(clave) {
        var partes = String(clave || "").split("|");
        if (partes.length < 3) return clave;
        var iso = partes[1].replace(/\.\d+Z?$/, "Z");
        return partes[0] + "|" + iso.slice(0, 16) + "|" + partes[2];
    }

    function instanteDeBit(iso) {
        var t = new Date(iso || "").getTime();
        return isNaN(t) ? 0 : t;
    }

    /* Hora del evento: solo la hora si es de hoy, «Ayer 6:10 p. m.» si es del
       día anterior y fecha corta para lo demás. Nunca se inventa la hora. */
    function horaBitacora(iso) {
        if (!instanteDeBit(iso)) return "";
        var hoy = diaBogotaDe(new Date().toISOString());
        var dia = diaBogotaDe(iso);
        var hora = horaCorta(iso);
        if (dia && dia === hoy) return hora;
        var ayer = diaBogotaDe(new Date(Date.now() - 86400000).toISOString());
        if (dia && dia === ayer) return "Ayer " + hora;
        var fecha = "";
        try {
            fecha = new Date(iso).toLocaleDateString("es-CO", {
                day: "numeric", month: "short", timeZone: "America/Bogota"
            });
        } catch (e) { fecha = dia; }
        return (fecha ? fecha + " " : "") + hora;
    }

    /* Causa legible del evento según su estado: el `Down` usa `MOTIVO_DOWN`
       y el `Standby` usa `MOTIVO_STANDBY`. Operativo no lleva motivo. Se
       prefiere `CAUSA`/`MOTIVO` (columnas alternativas de la lista) cuando
       las dos primeras vienen vacías, para no perder el dato real. */
    function motivoBitacora(ev) {
        var cod = ev.clase === "down"
            ? (ev.motivoDown || ev.motivo || ev.causa)
            : ev.clase === "standby"
                ? (ev.motivoStandby || ev.motivo || ev.causa)
                : "";
        if (!cod) return "";
        var api = window.SPApi;
        return api && typeof api.etiquetaMotivo === "function"
            ? api.etiquetaMotivo(cod) : String(cod);
    }

    /* Combina las tres fuentes y resuelve la transición de cada evento.
       Orden de mezcla = prioridad de deduplicación: la cola offline manda
       sobre la fila ya guardada, y la fila real manda sobre el reflejo
       optimista. La clave es bomba + instante + estado, así que el mismo
       evento nunca se cuenta dos veces. */
    function mezclarEventosBitacora(guardados) {
        var crudos = [];
        var vistos = Object.create(null);

        function agregar(e, enCola, pendiente) {
            var cod = String(e.bomba || "").trim();
            var est = String(e.estado || "").trim();
            if (!cod || !est) return;
            var cuando = String(e.cuando || e.fechaHora || "");
            /* VENTANA DEL PANEL: el historial en vivo tampoco muestra el
               consolidado de 24 h anterior a diciembre. Las filas de la cola
               offline son de esta sesión y siempre entran. */
            if (!enCola && !pendiente && !dentroPanel(cuando)) return;
            var clave = cod + "|" + cuando + "|" + est;
            if (vistos[clave]) return;
            vistos[clave] = true;
            var clase = claseMatriz(normalizarEstado(est));
            var ev = {
                clave: clave,
                bomba: cod,
                tajo: String(e.tajo || ""),
                estado: est,
                clase: clase,
                cuando: cuando,
                /* El feed es SIEMPRE de eventos de estado: los cierres de
                   `BomRegistrosForm` ya no entran aquí. */
                tipo: "estado",
                turno: String(e.turno || ""),
                horas: e.horas || null,
                motivoDown: String(e.motivoDown || ""),
                motivoStandby: String(e.motivoStandby || ""),
                /* Columnas alternativas (`MOTIVO`, `CAUSA`) y la línea, por si
                   la lista no usa exactamente `MOTIVO_DOWN/MOTIVO_STANDBY`. */
                motivo: String(e.motivo || e.MOTIVO || ""),
                causa: String(e.causa || e.CAUSA || ""),
                linea: String(e.linea || e.LINEA || ""),
                observaciones: String(e.observaciones || ""),
                tecnico: String(e.tecnico || ""),
                itemId: Number(e.itemId) || 0,
                enCola: !!enCola,
                pendiente: !!pendiente,
                previo: String(e.previo || "")
            };
            ev.motivo = motivoBitacora(ev);
            crudos.push(ev);
        }

        leerColaEstados().forEach(function (it) {
            agregar({ bomba: it.bomba, tajo: it.tajo, estado: it.estado,
                cuando: it.fechaHora || it.guardadoEn, motivoDown: it.motivoDown,
                motivoStandby: it.motivoStandby, observaciones: it.observaciones,
                tecnico: it.tecnico, linea: it.linea }, true, false);
        });
        bitPendientes.forEach(function (e) { agregar(e, false, true); });
        (guardados || []).forEach(function (e) { agregar(e, false, false); });

        crudos.sort(function (a, b) {
            var ta = instanteDeBit(a.cuando);
            var tb = instanteDeBit(b.cuando);
            if (ta !== tb) return ta - tb;
            return a.itemId - b.itemId;
        });

        /* Transición: el estado inmediatamente anterior de la MISMA bomba.
           Prioridad de la fuente:
             1. `previo` que trajo el evento o que se recordó al enviarlo
                (fiable incluso si la bomba es nueva en la bitácora).
             2. el estado del evento anterior de esa bomba en la ventana. */
        var previos = leerPreviosLocales();
        var ultimo = Object.create(null);
        crudos.forEach(function (e) {
            if (!e.previo) e.previo = previos[clavePrevio(e.bomba, e.cuando, e.estado)]
                || ultimo[e.bomba] || "";
            ultimo[e.bomba] = e.estado;
        });
        return crudos;
    }

    /* Lee la bitácora y repinta el feed. La caché de la capa REST hace que
       llamarlo en cada tick de 10 s no cueste ninguna petición extra. */
    function refrescarBitacora() {
        var feed = $("[data-rd-bit-feed]");
        if (!feed) return Promise.resolve();
        /* Si ya hay una lectura en vuelo (tick + guardado propio + aviso de
           otra tablet), el aviso se anota y se relanza al terminar: nunca se
           pierde el último cambio por una carrera de lecturas. */
        if (bitEnCurso) {
            bitRepetir = true;
            return bitEnCurso;
        }

        var api = window.SPApi;
        var lectura = (api && typeof api.getEventosBitacora === "function")
            ? api.getEventosBitacora("").catch(function () { return null; })
            : Promise.resolve(null);

        var terminar = function () {
            bitEnCurso = null;
            if (!bitRepetir) return;
            bitRepetir = false;
            /* 300 ms: da tiempo a SharePoint a indexar dos escrituras que
               llegaron casi al mismo tiempo antes de volver a preguntar. */
            window.setTimeout(function () { refrescarBitacora(); }, 300);
        };

        if (modoCorte()) {
            bitEnCurso = lectura.then(function () {
                bitEventos = (histCache.eventos || []).slice();
                bitListo = true;
                pintarFeedBitacora();
                /* El aviso de cambio nuevo también debe dispararse con el
                   filtro de fecha puesto: el `Id` recién llegado es igual de
                   urgente se esté mirando el día que se esté mirando. */
                evaluarAlertasBitacora();
            }).catch(function () {
                bitEventos = (histCache.eventos || []).slice();
                pintarFeedBitacora();
            }).then(terminar, terminar);
            return bitEnCurso;
        }

        bitEnCurso = lectura.then(function (lista) {
            /* HISTORIAL DE ESTADOS = SOLO `BomBitacoraEstados`.
               Antes se fusionaban aquí los cierres de `BomRegistrosForm` para
               que el feed contara «qué pasó» con las horas del turno. El
               efecto secundario era malo: un cierre rutinario
               `Operativo → Operativo` aparecía como evento, y un cambio real
               hecho desde Horas operativas se veía DOS veces (la fila de la
               bitácora y su «Cierre …»). El historial es ahora un libro de
               cambios de estado, nada más. */
            bitEventos = mezclarEventosBitacora(lista || []);
            inyectarEventoEnlace();
            ultimoReportadoCache = null;   // el memo se apoya en bitEventos
            bitListo = true;
            pintarFeedBitacora();
            /* Motor de alertas: se evalúa aquí porque este es el único punto
               por el que pasan TODAS las lecturas. */
            evaluarAlertasBitacora();
        }).catch(function () {
            bitEventos = mezclarEventosBitacora(null);
            pintarFeedBitacora();
        }).then(terminar, terminar);
        return bitEnCurso;
    }

    /* Pinta el feed aplicando los filtros activos. Idempotente. */
    function pintarFeedBitacora() {
        var feed = $("[data-rd-bit-feed]");
        if (!feed) return;

        /* PRIMERA LECTURA EN CURSO: se conserva el esqueleto del HTML. Sin
           esta guarda se pintaba «Sin cambios de estado registrados» en el
           primer frame, cuando en realidad aún no se había consultado nada. */
        if (!bitListo) return;

        sincronizarChipsBit();

        /* v17.53: contador del botón «Historial» de la cabecera (solo tablet). */
        var hN = $("[data-rd-historial-n]");
        if (hN) hN.textContent = String(bitEventos.length);

        var visibles = bitEventos.filter(function (e) {
            /* El evento señalado por el enlace del correo SIEMPRE se muestra:
               es lo que el usuario vino a ver. */
            if (e.destacadoEnlace) return true;
            if (bitBomba && e.bomba !== bitBomba) return false;
            if (bitFiltro && e.clase !== bitFiltro) return false;
            /* Filtros de la barra del panel: se combinan con los del historial
               (píldoras de estado y filtro por bomba). */
            if (matrizFilTajo && !mismoTajoLista(e.tajo, matrizFilTajo)) return false;
            if (matrizFilBomba && String(e.bomba) !== String(matrizFilBomba)) return false;
            if (matrizFilFecha && diaBogotaDe(e.cuando) !== matrizFilFecha) return false;
            /* SIN FECHA ELEGIDA: el historial muestra SOLO los movimientos de
               hoy. Antes listaba los últimos 7 días y el panel se leía como un
               archivo; ahora el panel es el tablero del día en curso, y el
               pasado se consulta eligiendo la fecha. La cola offline (aún sin
               confirmar) siempre entra: es trabajo de esta sesión. */
            if (!matrizFilFecha && !e.enCola && !e.pendiente) {
                var hoyPanel = diaBogotaDe(new Date().toISOString());
                if (hoyPanel && diaBogotaDe(e.cuando) !== hoyPanel) return false;
            }
            return true;
        });

        var cuenta = $("[data-rd-bit-cuenta]");
        if (cuenta) cuenta.textContent = String(visibles.length);

        if (!visibles.length) {
            /* El mensaje distingue «no hay eventos» de «el filtro no deja ver
               ninguno». Con fecha activa se dice explícitamente que ese día no
               hubo cambios, salvo que el corte siga cargando: ahí no se afirma
               nada, porque todavía no se sabe. */
            var msg;
            if (matrizFilFecha && histCache.cargando) {
                msg = "Consultando los cambios del "
                    + textoCorte(matrizFilFecha).replace("Corte al ", "") + "…";
            } else if (matrizFilFecha && histCache.antesDeVentana) {
                /* Fecha anterior al inicio de la captura en turnos de 12 h: no
                   se afirma «sin cambios», porque el histórico de esa época se
                   cargó a mano y no hay certeza de sus datos. */
                msg = "El historial del panel comienza el " + fechaCorteTexto()
                    + ", cuando se empezó a capturar en turnos de 12 h con hora real.";
            } else if (matrizFilFecha) {
                var d = matrizFilFecha.split("-");
                msg = "Sin cambios de estado del " + (d.length === 3
                    ? d[2] + "/" + d[1] + "/" + d[0] : matrizFilFecha) + ".";
            } else if (bitEventos.length) {
                msg = "Ningún cambio coincide con el filtro.";
            } else {
                msg = "Sin cambios de estado registrados hoy.";
            }
            feed.innerHTML = '<p class="rd-bit-vacia">' + escapar(msg) + "</p>";
            return;
        }

        /* Se animan SOLO los eventos nuevos: en el primer pintado no hay
           firmas previas y no debe parpadear todo el feed. Las firmas se
           calculan sobre TODOS los eventos (no solo los visibles) para que
           cambiar de filtro no re-anime lo que ya estaba. */
        var previas = bitFirmas || Object.create(null);
        var nuevas = Object.create(null);
        bitEventos.forEach(function (e) { nuevas[e.clave] = true; });

        /* Índice bomba → línea por tajo, construido UNA sola vez por pintado:
           la matriz puede tener decenas de eventos y reconstruir el modelo de
           cada tajo por evento sería costoso. */
        var indiceLineas = indiceLineasPorBomba(visibles);

        var html = visibles.slice().reverse().map(function (e) {
            var animar = bitFirmas && !previas[e.clave];

            /* Ubicación: tajo + línea. Se prefiere la `LINEA` real de la lista;
               si no viene, se resuelve desde el modelo del tajo y si tampoco
               se conoce se omite en lugar de inventarla. */
            var linea = e.linea || lineaDeBomba(e.tajo, e.bomba, indiceLineas);
            var ubi = [];
            if (e.tajo) ubi.push(escapar(nombreTajo(e.tajo)));
            if (linea) ubi.push(escapar(linea));

            /* Transición explícita. El primer registro de una bomba se muestra
               como «Estado: Down» (no hay origen que comparar). El historial
               es exclusivamente de `BomBitacoraEstados`, así que toda tarjeta
               es un cambio de estado declarado: no hay rama de «Cierre». */
            var ahora = '<span class="rd-bit-pill" data-estado="' + e.clase + '">'
                + escapar(etiquetaEstado(e.estado)) + "</span>";
            var transicion = e.previo
                ? '<span class="rd-bit-prev">' + escapar(etiquetaEstado(e.previo))
                    + "</span>"
                    + '<span class="rd-bit-arrow" aria-hidden="true">&rarr;</span>' + ahora
                : '<span class="rd-bit-prev">Estado:</span> ' + ahora;

            /* Causa: SOLO en Standby y Down. Un evento Operativo no tiene
               causa que explicar (volver a servicio no es una falla), así que
               la tarjeta se queda limpia y compacta, sin «Sin causa
               registrada». En Standby/Down el bloque sí es obligatorio: si un
               registro antiguo no trae motivo se dice explícitamente. */
            var conCausa = e.clase === "down" || e.clase === "standby";
            var etiquetaCausa = e.motivo
                ? "Causa: " + e.motivo
                : "Sin causa registrada";
            var bloqueCausa = conCausa
                ? '<span class="rd-bit-causa' + (e.motivo ? "" : " is-vacia") + '">'
                    + escapar(etiquetaCausa) + "</span>"
                : "";

            return '<button type="button" class="rd-bit-ev'
                + (animar ? " is-nuevo" : "")
                + (e.destacadoEnlace ? " is-destacado" : "") + '"'
                + ' data-bit-bomba="' + escapar(e.bomba) + '"'
                + ' data-bit-tajo="' + escapar(e.tajo) + '"'
                + ' data-estado="' + e.clase + '"'
                + ' data-tipo="' + (e.tipo || "estado") + '"'
                + ' title="Ver esta bomba en la matriz">'
                + (e.destacadoEnlace
                    ? '<span class="rd-bit-tag-dest">Evento del correo</span>' : "")
                + '<span class="rd-bit-fila1">'
                + '  <span class="rd-bit-eq">' + escapar(e.bomba)
                + (ubi.length ? ' <span class="rd-bit-ubi">· ' + ubi.join(" · ") + "</span>" : "")
                + "  </span>"
                + '  <span class="rd-bit-hora">' + escapar(horaBitacora(e.cuando))
                + (e.enCola ? '<span class="rd-bit-cola-badge">&#9203; En cola</span>' : "")
                + "  </span>"
                + "</span>"
                + '<span class="rd-bit-fila2">' + transicion + "</span>"
                + bloqueCausa
                + (e.observaciones ? '<span class="rd-bit-obs">'
                    + escapar(e.observaciones) + "</span>" : "")
                + (e.tecnico ? '<span class="rd-bit-fila4">' + escapar(e.tecnico) + "</span>" : "")
                + "</button>";
        }).join("");

        feed.innerHTML = html;
        bitFirmas = nuevas;
    }

    /* Índice «tajo|código → línea» para los eventos visibles. Se construye una
       vez por pintado, así una lista larga no reconstruye el modelo del tajo
       una vez por evento. */
    function indiceLineasPorBomba(eventos) {
        var indice = Object.create(null);
        var porTajo = Object.create(null);
        (eventos || []).forEach(function (e) {
            if (!e.tajo || !e.bomba) return;
            if (porTajo[e.tajo]) return;
            porTajo[e.tajo] = true;
            try {
                var modelo = construirModelo(e.tajo);
                modelo.lineas.forEach(function (l) {
                    l.equipos.forEach(function (x) {
                        var k = e.tajo + "|" + x.codigo;
                        if (!indice[k]) indice[k] = l.esquema || l.id || "";
                    });
                });
            } catch (err) { /* un tajo sin modelo simplemente no aporta líneas */ }
        });
        return indice;
    }

    /* Línea de una bomba dentro de su tajo. `""` si no se conoce: nunca se
       inventa una línea. */
    function lineaDeBomba(tajo, codigo, indice) {
        if (!tajo || !codigo || !indice) return "";
        return indice[tajo + "|" + codigo] || "";
    }

    /* ============================================================
       REFRESCO DEL CATÁLOGO DE MOTIVOS EN VIVO (v15.70)
       ------------------------------------------------------------
       Cuando alguien agrega, edita o desactiva un código en `BomCod`, la
       compuerta detecta el cambio de sello y llama aquí.

       QUÉ HACE
         · Relee el catálogo (`getCatalogoCodigos(true)`), sin tocar la matriz
           ni el diagrama.
         · Repuebla los DOS desplegables del formulario de horas y el del modal
           de estado SI están abiertos, CONSERVANDO lo que el técnico ya
           digitó: horas, observaciones y selección de estado no se tocan.
         · Si el motivo elegido dejó de ser válido (código desactivado o
           cambiado de tipo), lo conserva visible marcado como inactivo y avisa
           antes de guardar. Nunca borra una selección por su cuenta.

       QUÉ NO HACE
         · No cierra el modal, no recarga la página, no pierde el borrador.
       ============================================================ */
    function refrescarCatalogoEnVivo() {
        var api = window.SPApi;
        if (!api || typeof api.getCatalogoCodigos !== "function") return Promise.resolve();

        var modal = $("[data-rd-modal]");
        var habiaModal = !!(modal && !modal.hidden && estado.bombaAbierta);
        /* Qué está digitado ahora, para restaurarlo tras repoblar. */
        var instantanea = null;
        if (habiaModal) {
            instantanea = {
                estado: estado.bombaAbierta.codigo,
                codigoStandby: valorDe(modal, "codigoStandby"),
                codigoDown: valorDe(modal, "codigoDown"),
                horasOperacion: valorDe(modal, "horasOperacion"),
                horasStandby: valorDe(modal, "horasStandby"),
                horasDown: valorDe(modal, "horasDown"),
                observaciones: valorDe(modal, "observaciones")
            };
        }

        return api.getCatalogoCodigos(true).then(function () {
            /* 1) Modal de estado: repoblar el motivo del estado elegido. */
            if (habiaModal && estado.modo === "estado") {
                repoblarMotivoEstado(modal);
                avisarSiSeleccionInvalida(modal);
                return;
            }
            /* 2) Modal de horas: repoblar los dos selectores de motivo. */
            if (habiaModal) {
                repoblarMotivosHoras(modal, instantanea);
                avisarSiSeleccionInvalida(modal);
            }
            /* 3) Sin modal abierto: no hay nada que repintar. El próximo
               modal que se abra ya leerá el catálogo nuevo. */
        }).catch(function () { /* el refresco del catálogo nunca rompe la vista */ });
    }

    /* Valor de un campo del modal, sin asumir que exista. */
    function valorDe(modal, nombre) {
        var el = modal.querySelector('[name="' + nombre + '"]');
        return el ? String(el.value == null ? "" : el.value) : "";
    }

    /* Repuebla `[data-rd-motivo]` conservando el valor si sigue siendo válido.
       Un código que ya no es seleccionable se conserva como opción marcada. */
    function repoblarMotivoEstado(modal) {
        var selEstado = modal.querySelector("[data-rd-estado-opcion].is-activo");
        var estadoVisible = selEstado ? selEstado.getAttribute("data-rd-estado-opcion") : "";
        var el = modal.querySelector("[data-rd-motivo]");
        if (!el || !estadoVisible) return;
        var actual = String(el.value || "");
        el.innerHTML = opcionesMotivoHtml(estadoVisible, actual);
        if (actual) el.value = actual;
    }

    /* Repuebla los dos selectores del modal de horas. `foto` trae lo digitado
       para no perderlo: solo se reconstruye el HTML de las opciones. */
    function repoblarMotivosHoras(modal, foto) {
        var csb = modal.querySelector('[name="codigoStandby"]');
        var cdn = modal.querySelector('[name="codigoDown"]');
        if (csb) {
            var vSb = foto ? foto.codigoStandby : String(csb.value || "");
            csb.innerHTML = opcionesMotivoHtml("Standby", vSb);
            if (vSb) csb.value = vSb;
        }
        if (cdn) {
            var vDn = foto ? foto.codigoDown : String(cdn.value || "");
            cdn.innerHTML = opcionesMotivoHtml("Down", vDn);
            if (vDn) cdn.value = vDn;
        }
        /* Las horas y observaciones NO se tocan: siguen en el DOM. */
    }

    /* HTML de opciones «Código · Descripción» para un estado, incluyendo el
       código guardado aunque ya no sea seleccionable (marcado como inactivo). */
    function opcionesMotivoHtml(estadoVisible, seleccion) {
        var validos = codigosParaEstado(estadoVisible);
        var html = '<option value="">(sin motivo)</option>';
        html += validos.map(function (c) {
            return '<option value="' + escapar(c.codigo) + '"'
                + (c.codigo === seleccion ? " selected" : "") + ">"
                + escapar(c.codigo + " · " + acortar(c.texto, 40)) + "</option>";
        }).join("");
        if (seleccion && !validos.some(function (c) { return c.codigo === seleccion; })) {
            var enCat = codigoDelCatalogo(seleccion);
            var texto = enCat
                ? (enCat.descripcion || "Descripción no disponible")
                : "Descripción no disponible";
            var nota = enCat && enCat.activo === false ? " (inactivo)" : "";
            html += '<option value="' + escapar(seleccion) + '" selected>'
                + escapar(seleccion + " · " + acortar(texto, 36) + nota) + "</option>";
        }
        return html;
    }

    /* Avisa si el motivo elegido ya no es válido para su estado. No borra
       nada: el técnico decide. El guardado volverá a validar. */
    function avisarSiSeleccionInvalida(modal) {
        var casos = [
            { campo: "codigoDown", estado: "Down", sel: '[name="codigoDown"]' },
            { campo: "codigoStandby", estado: "Standby", sel: '[name="codigoStandby"]' }
        ];
        casos.forEach(function (c) {
            var el = modal.querySelector(c.sel);
            if (!el || !el.value) return;
            var valido = codigosParaEstado(c.estado).some(function (x) {
                return x.codigo === el.value;
            });
            if (valido) return;
            mostrarToast("El motivo " + el.value + " ya no está activo para "
                + c.estado + ". Corrígelo antes de guardar o consérvalo tal cual.", "aviso");
        });
    }


    /* ============================================================
       ALERTAS EN PRIMER PLANO (sonido + aviso visual)
       ------------------------------------------------------------
       Reglas anti-spam, en este orden:

         1. La PRIMERA lectura solo memoriza el `Id` más alto: abrir la vista
            nunca dispara sonido ni popup.
         2. Cada `Id` avisa UNA sola vez (`Set` en memoria), aunque el ciclo
            vuelva a leer la misma fila.
         3. Un envío propio se registra como notificado antes del POST, así que
            la propia tablet no se auto-interrumpe; el cambio hecho en OTRA
            tablet sí avisa cuando llega por BroadcastChannel o por el ciclo.

       El sonido se sintetiza con Web Audio API: cero archivos, cero CDN. El
       `AudioContext` se crea/reanuda en el primer gesto del usuario para
       cumplir la política de autoplay de Edge, Chrome y Safari iOS.
       ============================================================ */

    var CLAVE_SONIDO = "rd_matriz_sonido_v1";
    var CLAVE_ALERTAS = "rd_matriz_alertas_v1";
    var audioCtx = null;
    var audioDesbloqueado = false;
    var sonidoActivo = true;           // hidratado desde localStorage
    var alertasActivas = true;         // tarjeta flotante de cambios

    /* Ids ya PROCESADOS en esta sesión. `null` en `ultimoIdNotificado`
       significa «todavía no hubo lectura»: la primera solo memoriza. */
    var ultimoIdNotificado = null;
    var idsNotificados = Object.create(null);

    /* CONJUNTO DE REFERENCIA (`Set`), no un umbral. Con `Id > ultimoId` dos
       escrituras simultáneas de técnicos distintos se pisaban: si SharePoint
       indexaba primero el 72 y después el 71, el 71 quedaba definitivamente
       saltado y su cambio nunca aparecía ni alertaba. El `Set` recuerda los
       `Id` vistos uno por uno, así que el orden de indexación deja de
       importar. */
    var idsVistosBitacora = (typeof Set !== "undefined") ? new Set() : null;

    /* Ids que ESTA pestaña acaba de crear. Vive solo en memoria (nunca en
       localStorage): sirve para que la tablet que reportó no se auto-avise,
       pero cualquier otra pestaña —aunque comparta equipo— sí reciba el
       aviso cuando el `Id` aparezca por BroadcastChannel o por el ciclo. */
    var idsPropiosPestana = (typeof Set !== "undefined") ? new Set() : null;

    var PESO_ESTADO = { down: 3, standby: 2, operativo: 1, otro: 0 };

    function leerPreferencia(clave, porDefecto) {
        try {
            var v = window.localStorage.getItem(clave);
            if (v === "0") return false;
            if (v === "1") return true;
        } catch (e) { /* sin almacenamiento se queda el valor por defecto */ }
        return porDefecto;
    }

    function guardarPreferencia(clave, v) {
        try { window.localStorage.setItem(clave, v ? "1" : "0"); } catch (e) { /* noop */ }
    }

    /* Contexto de audio compartido. Se crea la primera vez que hace falta y
       se reanuda si el navegador lo suspendió (iOS/Edge lo hacen al cambiar
       de pestaña o tras inactividad). Se guarda en `window._rdAudioCtx` para
       que sea UNA sola instancia en toda la página: crear varios contextos
       agota el límite del navegador y deja el audio mudo sin dar error. */
    function contextoAudio() {
        try {
            var ctx = window._rdAudioCtx;
            if (!ctx) {
                var Ctor = window.AudioContext || window.webkitAudioContext;
                if (!Ctor) return null;
                ctx = new Ctor();
                window._rdAudioCtx = ctx;
                audioCtx = ctx;          // espejo local para las guardas
            }
            if (ctx.state === "suspended" && typeof ctx.resume === "function") {
                ctx.resume();
            }
            return ctx;
        } catch (e) { return null; }
    }

    /* Desbloqueo silencioso: un buffer de 1 muestra a volumen 0 dentro del
       gesto del usuario deja el contexto en `running`. En tablets con Edge o
       Chrome hace falta un gesto REAL (touch/click/tecla): por eso los tres
       listeners de `enlazarAlertas` llaman aquí sin `once`. */
    function desbloquearAudio() {
        var ctx = contextoAudio();
        if (!ctx) return;
        /* Ya está corriendo: no hace falta volver a inyectar el buffer en
           cada clic de la página. */
        if (audioDesbloqueado && ctx.state === "running") return;
        try {
            if (typeof ctx.resume === "function" && ctx.state !== "running") {
                ctx.resume();
            }
            var buf = ctx.createBuffer(1, 1, 22050);
            var src = ctx.createBufferSource();
            src.buffer = buf;
            src.connect(ctx.destination);
            if (typeof src.start === "function") src.start(0);
            else if (typeof src.noteOn === "function") src.noteOn(0);
            audioDesbloqueado = ctx.state === "running";
        } catch (e) { /* el desbloqueo es best-effort */ }
    }

    /* Un tono limpio: envolvente corta para evitar el "click" del corte.
       Se suman dos formas de onda (triángulo + seno) porque el seno puro al
       volumen necesario para una tablet resulta chillón en frecuencias
       altas, y el triángulo da cuerpo sin saturar. */
    function emitirTono(ctx, frecuencia, inicio, duracion, volumen) {
        var vol = volumen == null ? 0.45 : volumen;
        var envolvente = function (tipo, peso) {
            var osc = ctx.createOscillator();
            var gan = ctx.createGain();
            osc.type = tipo;
            osc.frequency.setValueAtTime(frecuencia, inicio);
            gan.gain.setValueAtTime(0.0001, inicio);
            gan.gain.exponentialRampToValueAtTime(
                Math.max(0.0002, vol * peso), inicio + 0.012);
            gan.gain.exponentialRampToValueAtTime(0.0001, inicio + duracion);
            osc.connect(gan);
            gan.connect(ctx.destination);
            osc.start(inicio);
            osc.stop(inicio + duracion + 0.02);
        };
        envolvente("triangle", 0.75);
        envolvente("sine", 0.35);
    }

    /* Down → 880 Hz cae a 659 Hz (~350 ms): alarma inconfundible.
       Standby / Operativo → 587 Hz sube a 784 Hz (~240 ms): confirmación. */
    function sonarAlerta(clase) {
        if (!sonidoActivo) return;
        var ctx = contextoAudio();
        if (!ctx) return;
        try {
            var t = ctx.currentTime + 0.02;
            if (clase === "down") {
                emitirTono(ctx, 880, t, 0.17);
                emitirTono(ctx, 659, t + 0.18, 0.17);
            } else {
                emitirTono(ctx, 587, t, 0.12);
                emitirTono(ctx, 784, t + 0.12, 0.12);
            }
        } catch (e) { /* un fallo de audio nunca debe romper el refresco */ }
    }

    /* Refleja el estado de los dos interruptores de Ajustes. */
    function pintarAjustes() {
        var btnSon = document.getElementById("rd-ajuste-sonido");
        if (btnSon) {
            btnSon.setAttribute("aria-pressed", sonidoActivo ? "true" : "false");
            var txtSon = document.querySelector("[data-rd-matriz-sonido-txt]");
            if (txtSon) txtSon.textContent = sonidoActivo
                ? "Sonido activado" : "Sonido silenciado";
            var icoSon = document.querySelector("[data-rd-matriz-sonido-ico]");
            if (icoSon) {
                icoSon.innerHTML = sonidoActivo
                    ? '<path d="M11 5L6.5 9H3v6h3.5L11 19V5z"/>'
                        + '<path d="M15.5 8.5a5 5 0 010 7"/>'
                        + '<path d="M18.5 6a8.5 8.5 0 010 12"/>'
                    : '<path d="M11 5L6.5 9H3v6h3.5L11 19V5z"/>'
                        + '<path d="M16 10l4 4M20 10l-4 4"/>';
            }
        }

        var btnAle = document.getElementById("rd-ajuste-alertas");
        if (btnAle) btnAle.setAttribute("aria-pressed", alertasActivas ? "true" : "false");
        var txtAle = document.querySelector("[data-rd-ajuste-alertas-txt]");
        if (txtAle) {
            txtAle.textContent = alertasActivas
                ? "Alertas visuales activadas" : "Alertas visuales desactivadas";
        }
        if (!alertasActivas) notifPintar();
    }

    function alternarSonido() {
        sonidoActivo = !sonidoActivo;
        guardarPreferencia(CLAVE_SONIDO, sonidoActivo);
        pintarAjustes();
        /* TIMBRE DE PRUEBA: el clic en el interruptor es un gesto de usuario
           legítimo, así que aquí se desbloquea el hardware y se suena el
           timbre en el acto. Es la única forma de que el técnico compruebe
           en la tablet que el volumen no está en cero antes de confiar en la
           alerta de verdad. */
        if (sonidoActivo) {
            desbloquearAudio();
            sonarAlerta("standby");
        }
    }

    function alternarAlertas() {
        alertasActivas = !alertasActivas;
        guardarPreferencia(CLAVE_ALERTAS, alertasActivas);
        pintarAjustes();
        /* Con alertas visuales apagadas la pila operativa deja de mostrarse
           de inmediato; al encenderlas vuelve solo si estamos en matriz. */
        sincronizarVisibilidadNotificaciones();
    }

    /* Hora de la última lectura correcta (formato 12 h de Colombia). */
    function pintarActualizado() {
        var el = $("[data-rd-matriz-actualizado]");
        if (!el) return;
        if (!gate.ultimoChequeo) { el.textContent = "Sin lectura"; return; }
        var hora = "";
        try {
            hora = new Date(gate.ultimoChequeo).toLocaleTimeString("es-CO", {
                hour: "numeric", minute: "2-digit", hour12: true,
                timeZone: "America/Bogota"
            });
        } catch (e) { hora = horaCorta(new Date(gate.ultimoChequeo).toISOString()); }
        el.textContent = "Actualizado " + hora;
        var edad = Date.now() - gate.ultimoChequeo;
        el.classList.toggle("is-viejo", edad > TICK_MS * 4);
        el.classList.toggle("is-fresco", edad <= TICK_MS * 4);
    }

    /* Texto del aviso según el estado más crítico. */
    function tituloAlerta(clase) {
        if (clase === "down") return "¡Bomba en Down!";
        if (clase === "standby") return "Cambio a Standby";
        return "Bomba Operativa";
    }

    function icoAlerta(clase) {
        if (clase === "down") return "!";
        if (clase === "standby") return "!";
        return "&#10003;";
    }



    /* ============================================================
       CIERRE DE SESIÓN POR CAMBIO DE TURNO (Etapa 1)
       ------------------------------------------------------------
       Horarios: CONFIG.sesion.horariosCierre en America/Bogota (UTC-5).
       - 5 minutos antes: aviso con cuenta regresiva real y el usuario.
       - Al vencer: se invalida la SESIÓN INTERNA de la app (permisos,
         rol cacheado, identidad y estado en memoria), se bloquean las
         escrituras y se pide una nueva autenticación.
       - NO se cierra la sesión de Microsoft 365 / SharePoint / Teams:
         la app NO tiene sesión interna independiente de M365, así que el
         cierre es local (permisos + rol + identidad) y obliga a revalidar
         contra SharePoint para volver a escribir.

       Se valida por RELOJ en cada punto de reanudación (abrir, recargar,
       foco, visibilityState, online, suspensión) para no depender de
       temporizadores que el navegador suspende en segundo plano. */
    /* ------------------------------------------------------------
       ¿ES UNA TABLET OPERATIVA? El cierre por cambio de turno aplica SOLO a
       tablets. En ordenadores corporativos la sesion depende del usuario del
       equipo y no se interrumpe.

       NO se decide por el ancho de la ventana: una ventana pequena en un
       portatil NO es una tablet. Senales reales:
         - iPadOS 13+ se anuncia como MacIntel; se detecta por
           `maxTouchPoints > 1` (Mac con pantalla tactil no existe).
         - iPad clasico: /iPad/ en el userAgent.
         - Android tablet: /Android/ sin /Mobile/ (los telefonos llevan Mobile).
         - Windows/Linux tactiles: `navigator.maxTouchPoints > 1` + tipo de
           puntero grueso y ausencia de teclado fisico detectable -> NO se
           asume tablet (podria ser un portatil tactil corporativo); se exige
           la marca explicita de plataforma.
       `esTabletOperativa()` devuelve true/false; `dispositivoTablet()` expone
       el motivo para diagnostico. */
    function dispositivoTablet() {
        try {
            var nav = window.navigator || {};
            var ua = String(nav.userAgent || "");
            var plat = String(nav.platform || "");
            var touch = Number(nav.maxTouchPoints || nav.msMaxTouchPoints || 0);
            /* iPadOS 13+ (Safari de iPad se presenta como Mac). */
            if (/Macintosh/i.test(ua) && touch > 1) {
                return { tablet: true, motivo: "ipados-macintel-touch" };
            }
            if (/iPad/i.test(ua) || /iPad/i.test(plat)) {
                return { tablet: true, motivo: "ipad-ua" };
            }
            /* Android tablet: sin "Mobile" en el UA. */
            if (/Android/i.test(ua) && !/Mobile/i.test(ua)) {
                return { tablet: true, motivo: "android-tablet" };
            }
            if (/Android/i.test(ua) && touch > 1 && /Tablet/i.test(ua)) {
                return { tablet: true, motivo: "android-tablet-ua" };
            }
            /* Kindle / Silk / PlayBook (tablets no Android/iPad). */
            if (/Silk|Kindle|PlayBook/i.test(ua)) {
                return { tablet: true, motivo: "tablet-otra" };
            }
            return { tablet: false, motivo: "escritorio" };
        } catch (e) {
            return { tablet: false, motivo: "error" };
        }
    }

    /* Override manual para pruebas y para configuracion explicita del
       dispositivo. No hay control visible para operadores: solo el arnes de
       pruebas lo fija (`RegistroDiario.__tabletPrueba(true|false|null)`). */
    var tabletPrueba = null;

    function esTabletOperativa() {
        if (tabletPrueba != null) return tabletPrueba;
        return dispositivoTablet().tablet;
    }

    var cierre = {
        avisoVisible: false,
        minimizado: false,
        timer: 0,
        ultimoMinuto: -1,
        vencido: false,
        /* Operador que inicio la sesion operativa vigente (nombre mostrado). */
        operadorSesion: ""
    };

    /* ------------------------------------------------------------
       INVALIDACION PERSISTENTE DE LA SESION OPERATIVA
       ------------------------------------------------------------
       Antes el cierre llamaba `location.reload()`: al recargar se perdia el
       estado en memoria (`cierre.vencido`) y la app volvia a entrar con el
       MISMO usuario. Ahora la invalidacion se persiste en localStorage y se
       comprueba al arrancar: la sesion sigue invalidada tras recargar hasta
       que un operador entrante se identifique.

       Se guarda: { ms, login, operador, motivo }.
       `rd_sesion_inicio_v1` marca el arranque de la sesion operativa; al
       identificarse el entrante se re-estampa y se borra la invalidacion. */
    var CLAVE_INVALIDADA = "rd_sesion_invalidada_v1";

    function leerInvalidacion() {
        try {
            var bruto = window.localStorage.getItem(CLAVE_INVALIDADA);
            if (!bruto) return null;
            var d = JSON.parse(bruto);
            return (d && d.ms) ? d : null;
        } catch (e) { return null; }
    }

    function escribirInvalidacion(datos) {
        try {
            window.localStorage.setItem(CLAVE_INVALIDADA, JSON.stringify(datos || {}));
        } catch (e) { /* sin almacenamiento la invalidacion dura la pestana */ }
    }

    function limpiarInvalidacion() {
        try { window.localStorage.removeItem(CLAVE_INVALIDADA); } catch (e) { }
    }

    function sesionOperativaInvalida() {
        return !!leerInvalidacion();
    }

    /* ------------------------------------------------------------
       HISTORIAL TÉCNICO DE CIERRES (v17.48)
       ------------------------------------------------------------
       Anillo de los últimos cierres de sesión (máx. 30). Sirve para
       diagnosticar cierres inesperados sin guardar información sensible:
       solo fecha/hora, motivo, función que lo originó, si el cierre
       automático estaba configurado, conectividad, versión de la app y
       tipo de dispositivo. NUNCA credenciales, tokens ni datos de
       navegación. Se consulta desde Administración → Cambio de turno. */
    var CLAVE_HIST_CIERRES = "rd_historial_cierres_v1";
    var MAX_HIST_CIERRES = 30;

    function leerHistorialCierres() {
        try {
            var bruto = window.localStorage.getItem(CLAVE_HIST_CIERRES);
            var arr = bruto ? JSON.parse(bruto) : [];
            return Array.isArray(arr) ? arr : [];
        } catch (e) { return []; }
    }

    function registrarCierreSesion(motivo, funcion) {
        try {
            var cfg = cierreRemoto.datos;
            var version = "";
            try {
                var s = document.querySelector('script[src*="registro-diario.js"]');
                var m = s && /[?&]v=([0-9][0-9.]*)/.exec(s.getAttribute("src") || "");
                if (m) version = "v" + m[1].replace(/\.$/, "");
            } catch (e) { /* sin versión */ }
            var disp = dispositivoTablet();
            var entrada = {
                ms: Date.now(),
                motivo: String(motivo || ""),
                funcion: String(funcion || ""),
                configActiva: cfg ? cfg.activo === true : null,
                configConfirmada: cierreRemoto.confirmado === true,
                enLinea: navigator.onLine !== false,
                version: version || "v—",
                dispositivo: disp && disp.tablet ? "tablet" : "escritorio",
                dispositivoMotivo: (disp && disp.motivo) || ""
            };
            var lista = leerHistorialCierres();
            lista.push(entrada);
            if (lista.length > MAX_HIST_CIERRES) lista = lista.slice(-MAX_HIST_CIERRES);
            window.localStorage.setItem(CLAVE_HIST_CIERRES, JSON.stringify(lista));
        } catch (e) { /* el historial nunca debe romper el cierre */ }
    }

    /* Cuando el administrador DESACTIVA el cierre automático, se libera una
       invalidación por turno que ese propio cierre hubiera dejado pendiente.
       NO toca un cierre manual ni uno corporativo: solo el de cambio de
       turno generado por esta función. */
    function liberarInvalidacionPorTurno() {
        var inv = leerInvalidacion();
        if (!inv || String(inv.motivo || "") !== "cambio-de-turno") return false;
        /* Un cierre que YA disparó el logout corporativo de SharePoint/M365
           no se deshace desde aquí: la sesión de M365 ya terminó y la
           revalidación de identidad debe seguir su cauce. */
        if (inv.cierreCorporativo === true) return false;
        limpiarInvalidacion();
        cierre.vencido = false;
        var bloq = document.getElementById("rd-bloqueo");
        if (bloq) bloq.hidden = true;
        try {
            if (window.SPApi && typeof window.SPApi.invalidarPermisos === "function") {
                window.SPApi.invalidarPermisos();
            }
        } catch (e) { /* opcional */ }
        try { cargarPermisos(); } catch (e) { /* se reintenta solo */ }
        return true;
    }

    /* Configuración de cierre VIGENTE.
       ------------------------------------------------------------
       Fuente principal: la fila única de `BomConfig` (global, administrable
       desde el panel de Administración). Respaldo: los valores
       predeterminados de `CONFIG.sesion`.

       `cierreRemoto` guarda la última configuración VÁLIDA conocida. Si
       SharePoint no responde se conserva esa programación (NO se desactiva el
       cierre) y se marca `sinSincronizar`. Si nunca se obtuvo una respuesta
       válida se usan los valores de CONFIG y se marca `respaldo`. */
    var cierreRemoto = {
        datos: null,          // { activo, manana, tarde, minutos, ... }
        obtenidoEn: 0,        // ms de la última lectura válida
        fallo: false,         // última lectura falló
        respaldo: true,       // aún no se ha leído nada válido
        confirmado: false     // hay una config válida (de SharePoint o persistida)
    };

    /* ÚLTIMA CONFIGURACIÓN VÁLIDA CONFIRMADA (v17.48)
       ------------------------------------------------------------
       Se persiste en localStorage cada vez que `aplicarConfigCierre()`
       recibe una configuración válida (lectura remota o guardado desde
       Administración). Al arrancar se usa ANTES de pedir red, de modo que
       un fallo de comunicación, una recarga o cerrar la pestaña NO
       reactivan una característica que el administrador deshabilitó ni
       aplican los valores por defecto de CONFIG mientras SharePoint aún
       responde.

       Solo contiene datos NO sensibles de presentación/programación:
       `activo`, horarios, minutos, fecha, editor. Nunca credenciales. */
    var CLAVE_CONFIG_CIERRE = "rd_cierre_config_v1";

    function leerConfigCierreGuardada() {
        try {
            var bruto = window.localStorage.getItem(CLAVE_CONFIG_CIERRE);
            if (!bruto) return null;
            var d = JSON.parse(bruto);
            if (!d || typeof d !== "object") return null;
            if (!d.manana && !d.tarde) return null;
            if (typeof d.activo !== "boolean") return null;
            if (typeof d.master !== "boolean") d.master = false;
            if (typeof d.inmediato !== "boolean") d.inmediato = false;
            if (!Number.isFinite(Number(d.gracia))) d.gracia = 0;
            return d;
        } catch (e) { return null; }
    }

    function guardarConfigCierreGuardada(d) {
        if (!d || typeof d.activo !== "boolean") return;
        try {
            window.localStorage.setItem(CLAVE_CONFIG_CIERRE, JSON.stringify({
                activo: d.activo === true,
                master: d.master === true,
                inmediato: d.inmediato === true,
                gracia: Number(d.gracia) || 0,
                manana: String(d.manana || ""),
                tarde: String(d.tarde || ""),
                minutos: Number(d.minutos) || 5,
                modificado: String(d.modificado || ""),
                editor: String(d.editor || ""),
                obtenidoEn: Number(d.obtenidoEn) || Date.now()
            }));
        } catch (e) { /* sin almacenamiento se conserva en memoria */ }
    }

    /* Hidrata `cierreRemoto` con la última configuración válida persistida.
       Se llama UNA vez al arrancar, antes de cualquier revisión de cierre.

       v17.51: esta configuración es SOLO LOCAL y NO queda CONFIRMADA en la
       sesión actual. Antes se marcaba `confirmado = true`, así que una tablet
       apagada durante días podía conservar `master: true` de un guardado
       viejo y ejecutar un cierre antes de que SharePoint respondiera que el
       administrador ya lo desactivó. Con `confirmado = false`,
       `cierreAutorizado()` es falso hasta que llega la lectura remota (o el
       mensaje de otra pestaña que la confirmó). Se conserva como información
       de respaldo/visualización, pero NO autoriza cierres. */
    function cargarConfigCierreGuardada() {
        if (cierreRemoto.datos) return cierreRemoto.datos;
        var d = leerConfigCierreGuardada();
        if (!d) return null;
        cierreRemoto.datos = {
            activo: d.activo === true,
            master: d.master === true,
            inmediato: d.inmediato === true,
            gracia: Number(d.gracia) || 0,
            manana: d.manana || "",
            tarde: d.tarde || "",
            minutos: Number(d.minutos) || 5,
            modificado: d.modificado || "",
            editor: d.editor || "",
            obtenidoEn: Number(d.obtenidoEn) || 0,
            origen: "local"
        };
        cierreRemoto.confirmado = false;
        cierreRemoto.respaldo = false;
        cierreRemoto.obtenidoEn = Number(d.obtenidoEn) || 0;
        return cierreRemoto.datos;
    }

    function cfgSesionRespaldo() {
        var c = (window.CONFIG && CONFIG.sesion) || {};
        var horas = (c.horariosCierre && c.horariosCierre.length)
            ? c.horariosCierre : ["06:15", "18:15"];
        var minutos = Number(c.minutosAviso);
        if (!Number.isFinite(minutos) || minutos < 1) minutos = 5;
        /* `manana`/`tarde` son los nombres HISTORICOS de las columnas de
           SharePoint y NO cambian: `manana` = 06:15 y `tarde` = 18:15.
           Semantica correcta de los turnos (ver `turnoDeCierre`):
             - Turno DIURNO   (jornada 06:00-18:00) cierra a las 18:15 -> `tarde`
             - Turno NOCTURNO (jornada 18:00-06:00) cierra a las 06:15 -> `manana`

           v17.48 — `activo: false` por defecto. Antes era `true`: mientras la
           lectura de SharePoint estaba pendiente (o si fallaba) la app
           asumía el cierre ACTIVADO y podía ejecutar un cierre retroactivo
           aunque el administrador lo hubiera deshabilitado. Sin configuración
           confirmada no se cierra nada. */
        return {
            zona: c.zonaHoraria || "America/Bogota",
            activo: false,
            master: false,
            inmediato: false,
            gracia: 0,
            manana: minutosDeHora(horas[0]) != null ? horas[0] : "06:15",
            tarde: minutosDeHora(horas[1]) != null ? horas[1] : "18:15",
            diurno: minutosDeHora(horas[1]) != null ? horas[1] : "18:15",
            nocturno: minutosDeHora(horas[0]) != null ? horas[0] : "06:15",
            horas: horas,
            minutosAviso: minutos,
            respaldo: true,
            sinConfirmar: true,
            sinSincronizar: false,
            origen: "respaldo"
        };
    }

    /* Configuración vigente en el instante actual (fuente única para el
       aviso y el cierre). Nunca devuelve algo sin horas utilizables. */
    function cfgSesion() {
        var d = cierreRemoto.datos;
        if (!d) return cfgSesionRespaldo();
        var minutos = Number(d.minutos);
        if (!Number.isFinite(minutos) || minutos < 1) minutos = 5;
        var horas = [];
        if (d.manana) horas.push(d.manana);
        if (d.tarde) horas.push(d.tarde);
        if (!horas.length) return cfgSesionRespaldo();
        return {
            zona: "America/Bogota",
            activo: d.activo === true,
            master: d.master === true,
            inmediato: d.inmediato === true,
            gracia: Number(d.gracia) || 0,
            /* Nombres historicos de columna: manana = 06:15, tarde = 18:15. */
            manana: d.manana || "",
            tarde: d.tarde || "",
            /* Identidad operativa de cada cierre. */
            diurno: d.tarde || "",
            nocturno: d.manana || "",
            horas: horas,
            minutosAviso: minutos,
            respaldo: false,
            sinConfirmar: cierreRemoto.confirmado !== true,
            sinSincronizar: !!cierreRemoto.fallo,
            origen: d.origen || "remoto"
        };
    }

    /* ¿A que turno corresponde un cierre? El cierre de las 18:15 es el del
       TURNO DIURNO y el de las 06:15 el del TURNO NOCTURNO: los 15 minutos
       posteriores al fin de jornada son el margen de cambio de turno. */
    function turnoDeCierre(ms) {
        if (!ms) return "";
        try {
            var h = new Date(ms).toLocaleTimeString("en-GB", {
                hour: "2-digit", minute: "2-digit", hour12: false,
                timeZone: "America/Bogota"
            });
            var cfg = cfgSesion();
            if (cfg.tarde && h === cfg.tarde) return "diurno";
            if (cfg.manana && h === cfg.manana) return "nocturno";
        } catch (e) { /* sin Intl se queda sin turno */ }
        return "";
    }

    function etiquetaTurnoCierre(ms) {
        var t = turnoDeCierre(ms);
        return t === "diurno" ? "turno diurno"
            : t === "nocturno" ? "turno nocturno" : "";
    }

    /* Aplica una configuración leída de SharePoint y recalcula el aviso.
       `desdeCanal` = viene de otra pestaña: no se reemite (evita bucles). */
    function aplicarConfigCierre(datos, desdeCanal) {
        if (!datos || (!datos.manana && !datos.tarde)) return;
        var antes = cierreRemoto.datos;
        cierreRemoto.datos = {
            activo: datos.activo === true,
            master: datos.master === true,
            inmediato: datos.inmediato === true,
            gracia: Math.max(0, Number(datos.gracia) || 0),
            manana: datos.manana || "",
            tarde: datos.tarde || "",
            minutos: Number(datos.minutos) || 5,
            modificado: datos.modificado || "",
            editor: datos.editor || "",
            origen: "remoto"
        };
        cierreRemoto.fallo = false;
        cierreRemoto.respaldo = false;
        cierreRemoto.confirmado = true;
        cierreRemoto.obtenidoEn = Date.now();
        /* Persistir la última configuración VÁLIDA confirmada: sobrevive a
           recargas, cierre de pestaña, reinicio del dispositivo y fallos de
           red. Una falla de comunicación NO puede reactivar el cierre si el
           administrador lo dejó deshabilitado. */
        guardarConfigCierreGuardada(cierreRemoto.datos);
        /* Si el administrador DESACTIVÓ el control maestro o el cierre
           automático, se detiene todo: temporizadores, avisos y cualquier
           invalidación pendiente generada por cambio de turno. La sesión
           queda persistente. */
        if (!cierreAutorizado()) {
            var capaCierre = document.getElementById("rd-cierre");
            if (capaCierre) capaCierre.hidden = true;
            if (cierre.timer) { clearTimeout(cierre.timer); cierre.timer = 0; }
            try { liberarInvalidacionPorTurno(); } catch (e) { /* opcional */ }
        }
        /* Un cambio de horario NO provoca cierres retroactivos: si el nuevo
           "ultimo cierre" quedo DESPUES del inicio de la sesion vigente, se
           re-estampa el inicio para que la programacion nueva rija solo el
           proximo cierre futuro. */
        var cambio = !antes || antes.manana !== cierreRemoto.datos.manana
            || antes.tarde !== cierreRemoto.datos.tarde
            || antes.minutos !== cierreRemoto.datos.minutos
            || antes.activo !== cierreRemoto.datos.activo
            || antes.master !== cierreRemoto.datos.master
            || antes.inmediato !== cierreRemoto.datos.inmediato
            || antes.gracia !== cierreRemoto.datos.gracia;
        if (cambio && cierreAutorizado() && !cierre.vencido) {
            var stAhora = estadoCierre();
            var inicio = leerInicioSesion();
            if (stAhora && inicio && inicio < stAhora.ultimoCierreMs) {
                escribirInicioSesion(Date.now());
            }
        }
        var ahora = estadoCierre();
        if (!ahora || !ahora.enVentanaAviso || !cierreAutorizado()) {
            var capa = document.getElementById("rd-cierre");
            if (capa) capa.hidden = true;
        }
        pintarAvisoCierre();
        if (cierreAutorizado()) programarRevisacionCierre();
        else if (cierre.timer) { clearTimeout(cierre.timer); cierre.timer = 0; }
        /* Propagar a las demas pestanas del mismo navegador. */
        if (cambio && !desdeCanal) {
            try {
                if (typeof BroadcastChannel === "function") {
                    var canalCfg = new BroadcastChannel("rd-cierre-config");
                    canalCfg.postMessage({ tipo: "config", config: cierreRemoto.datos });
                    canalCfg.close();
                }
            } catch (e) { /* sin canal no pasa nada */ }
        }
        try {
            if (typeof window.dispatchEvent === "function") {
                window.dispatchEvent(new CustomEvent("rd:cierre-config", {
                    detail: { config: cfgSesion() }
                }));
            }
        } catch (e) { /* sin CustomEvent no pasa nada */ }
    }

    /* Control de CARRERAS: cada lectura remota lleva un número de secuencia.
       Si una respuesta más vieja llega DESPUÉS de una más reciente (dos
       lecturas en vuelo, un guardado en Administración y un sondeo que se
       cruzan), la vieja se DESCARTA: no puede revertir la configuración
       vigente ni volver a activar el cierre. */
    var seqConfigRemota = 0;
    var aplicadaSeqRemota = 0;

    /* Lee la configuración global de SharePoint. No pisa la vigente si la
       lectura falla: solo marca `fallo` para avisar que está sin sincronizar. */
    function leerConfigCierreRemota() {
        var api = window.SPApi;
        if (!api || typeof api.getConfigCierreSesion !== "function") {
            return Promise.resolve(null);
        }
        if (api.puedeConsultar && !api.puedeConsultar()) return Promise.resolve(null);
        /* Antes de consultar: si aún no hay configuración en memoria, se
           hidrata la última válida persistida SOLO como respaldo NO
           confirmado. Mientras SharePoint no responda, `cierreAutorizado()`
           es falso: esta tablet no ejecuta cierres con configuración local
           potencialmente desactualizada (v17.51). */
        if (!cierreRemoto.datos) cargarConfigCierreGuardada();
        var miSeq = ++seqConfigRemota;
        return api.getConfigCierreSesion().then(function (d) {
            if (miSeq < aplicadaSeqRemota) return null;   // respuesta fuera de orden
            if (!d || (!d.manana && !d.tarde)) {
                cierreRemoto.fallo = true;
                return null;
            }
            aplicadaSeqRemota = miSeq;
            aplicarConfigCierre(d);
            return d;
        }).catch(function () {
            if (miSeq < aplicadaSeqRemota) return null;
            /* Fallo de comunicación: se conserva la última configuración
               válida confirmada (memoria). Si solo existe la hidratación
               local NO confirmada, se conserva `confirmado = false`: no se
               autoriza ningún cierre hasta volver a leer del servidor. */
            cierreRemoto.fallo = true;
            if (!cierreRemoto.datos) {
                var guardada = cargarConfigCierreGuardada();
                if (guardada) {
                    cierreRemoto.fallo = true;
                    var capa = document.getElementById("rd-cierre");
                    if (capa) capa.hidden = true;
                    pintarAvisoCierre();
                }
            }
            return null;
        });
    }

    /* Si el cierre está desactivado no se avisa ni se cierra. */
    /* AUTORIZACIÓN CENTRALIZADA (v17.48) — ÚNICO lugar que decide si el
       cierre automático puede ejecutarse. Requisitos simultáneos:
         1. Configuración CONFIRMADA (leída de SharePoint o persistida de una
            lectura válida anterior).
         2. Control maestro HABILITADO (`CierreMasterActivo = Si`).
         3. Cierre automático HABILITADO (`CierreSesionActivo = Si`).
       Si falta cualquiera, la sesión permanece activa y no se programa nada.
       Ningún temporizador, evento ni mensaje entre pestañas puede saltar
       esta comprobación: `ejecutarCierreTurno()` también la exige. */
    function cierreAutorizado() {
        if (!cierreRemoto.confirmado) return false;
        var c = cfgSesion();
        return c.master === true && c.activo === true;
    }

    /* Se conserva el nombre por compatibilidad con los llamadores y las
       pruebas existentes: ahora exige también el control maestro. */
    function cierreActivo() {
        return cierreAutorizado();
    }

    /* Reloj inyectable EXCLUSIVO para pruebas.
       ------------------------------------------------------------
       No es una opción de operador: no hay control en la interfaz y no se
       puede activar desde la UI. Solo el arnés de pruebas lo fija mediante
       `RegistroDiario.__relojPrueba(ms)` y lo limpia con `null`. Mientras
       esté activo, `ahoraBogota()` usa ese instante; el reloj de producción
       no se altera. */
    var relojPruebaMs = null;

    function relojPrueba(ms) {
        relojPruebaMs = (ms == null) ? null : Number(ms);
        if (relojPruebaMs != null && !Number.isFinite(relojPruebaMs)) relojPruebaMs = null;
        return relojPruebaMs;
    }

    function instanteAhora() {
        if (relojPruebaMs != null) return new Date(relojPruebaMs);
        return new Date();
    }

    /* Minutos del día en UTC-5 (Colombia no tiene horario de verano). */
    function ahoraBogota() {
        var ahora = instanteAhora();
        var utcMs = ahora.getTime() + ahora.getTimezoneOffset() * 60000;
        var bogota = new Date(utcMs - 5 * 3600000);
        return {
            fecha: bogota,
            anio: bogota.getFullYear(),
            mes: bogota.getMonth() + 1,
            dia: bogota.getDate(),
            hora: bogota.getHours(),
            minuto: bogota.getMinutes(),
            segundo: bogota.getSeconds(),
            minutosDia: bogota.getHours() * 60 + bogota.getMinutes()
                + bogota.getSeconds() / 60,
            ms: bogota.getTime()
        };
    }

    function minutosDeHora(txt) {
        var m = String(txt || "").match(/^(\d{1,2}):(\d{2})$/);
        if (!m) return null;
        var h = Number(m[1]), mi = Number(m[2]);
        if (h < 0 || h > 23 || mi < 0 || mi > 59) return null;
        return h * 60 + mi;
    }

    /* Próximo cierre y estado del turno actual.

       v17.48 — AUTORIZACIÓN CENTRALIZADA. Un único lugar decide si el
       cierre automático está autorizado: `cierreAutorizado()`. `estadoCierre()`
       no devuelve nada si no hay autorización, de modo que ningún consumidor
       (aviso, cuenta regresiva, temporizador) puede actuar "a medias". */
    function estadoCierre() {
        if (!cierreAutorizado()) return null;
        var cfg = cfgSesion();
        /* El cierre por cambio de turno es SOLO para tablets operativas. */
        if (!esTabletOperativa()) return null;
        var b = ahoraBogota();
        var marcas = cfg.horas.map(minutosDeHora)
            .filter(function (v) { return v != null; })
            .sort(function (a, c) { return a - c; });
        if (!marcas.length) return null;

        /* Último cierre ocurrido hoy (o el de ayer si aún no ha pasado). */
        var ultima = null;
        marcas.forEach(function (v) { if (v <= b.minutosDia) ultima = v; });
        var ultimaMs;
        if (ultima != null) {
            ultimaMs = b.ms - (b.minutosDia - ultima) * 60000;
        } else {
            var ult = marcas[marcas.length - 1];
            ultimaMs = b.ms - (b.minutosDia + 1440 - ult) * 60000;
        }

        /* Próximo cierre (hoy o mañana). */
        var siguiente = null;
        marcas.forEach(function (v) { if (v > b.minutosDia && siguiente == null) siguiente = v; });
        var siguienteMs;
        if (siguiente != null) {
            siguienteMs = b.ms + (siguiente - b.minutosDia) * 60000;
        } else {
            var sig = marcas[0];
            siguienteMs = b.ms + (1440 - b.minutosDia + sig) * 60000;
        }

        var restanteMs = siguienteMs - b.ms;
        /* v17.48 — TIEMPO DE GRACIA y modalidad INMEDIATA.
           El cierre DEFINITIVO se ancla en el ÚLTIMO cierre programado
           (`ultimaMs`), no en el próximo: si no, a las 18:15:30 el "próximo"
           ya sería el de las 06:15 del día siguiente y la ventana se
           perdería por completo (síntoma detectado en pruebas).
             · Inmediato: definitivo = ultimaMs            (18:15).
             · Con aviso: definitivo = ultimaMs + gracia   (18:15 + 2 = 18:17).
           `vencido` = ya corresponde cerrar. */
        var graciaMs = Math.max(0, Number(cfg.gracia) || 0) * 60000;
        var avisoMs = Math.max(0, Number(cfg.minutosAviso) || 0) * 60000;
        var cierreDefinitivoMs = ultimaMs + (cfg.inmediato ? 0 : graciaMs);
        /* El AVISO mira hacia ADELANTE: empieza `avisoMs` antes del PRÓXIMO
           cierre programado (`siguienteMs`). La GRACIA mira hacia ATRÁS: corre
           desde el último cierre ya alcanzado (`ultimaMs`) hasta el definitivo.
           Antes ambos se anclaban en `ultimaMs`, así que a las 18:10 (5 min
           antes de las 18:15) no había aviso: el "último" cierre era el de las
           06:15 y su ventana ya había expirado. */
        var inicioAvisoMs = siguienteMs - avisoMs;
        var enAvisoProximo = cfg.inmediato !== true
            && b.ms >= inicioAvisoMs && b.ms < siguienteMs;
        var enGracia = !cfg.inmediato && b.ms >= ultimaMs && b.ms < cierreDefinitivoMs;
        var enVentana = enAvisoProximo || enGracia;
        return {
            ultimoCierreMs: ultimaMs,
            proximoCierreMs: siguienteMs,
            cierreDefinitivoMs: cierreDefinitivoMs,
            inicioAvisoMs: inicioAvisoMs,
            restanteMs: restanteMs,
            restanteDefinitivoMs: cierreDefinitivoMs - b.ms,
            inmediato: cfg.inmediato === true,
            graciaMinutos: Math.max(0, Number(cfg.gracia) || 0),
            enVentanaAviso: enVentana,
            enGracia: enGracia,
            /* Vencido: el cierre PROGRAMADO (el último que ya pasó) y su
               tiempo de gracia ya se cumplieron. Quien decide si corresponde
               cerrar es `sesionVencidaPorTurno()`, que exige además que la
               sesión haya empezado ANTES de ese cierre. */
            vencido: b.ms >= cierreDefinitivoMs
        };
    }

    /* Marca del inicio de sesión actual (persistida entre pestañas). */
    var CLAVE_SESION = "rd_sesion_inicio_v1";

    function leerInicioSesion() {
        try {
            var v = Number(window.localStorage.getItem(CLAVE_SESION) || 0);
            return Number.isFinite(v) && v > 0 ? v : 0;
        } catch (e) { return 0; }
    }

    function escribirInicioSesion(ms) {
        try { window.localStorage.setItem(CLAVE_SESION, String(ms || Date.now())); }
        catch (e) { /* sin almacenamiento la sesión dura lo que dure la pestaña */ }
    }

    function limpiarInicioSesion() {
        try { window.localStorage.removeItem(CLAVE_SESION); } catch (e) { }
    }

    /* ¿La sesión actual está vencida? Dos vías:
       - Invalidación persistente (ya se cerró y no se ha identificado nadie).
       - Reloj: la sesión se inició antes del último cierre.

       v17.48 — PROTECCIÓN CONTRA CIERRES INDEBIDOS:
         · Solo con `cierreAutorizado()` (master + automático + config
           confirmada). Si no, nunca hay vencimiento.
         · Una sesión iniciada DESPUÉS del último cierre no se cierra jamás
           por esa programación: `inicio < st.ultimoCierreMs` es estricto y
           el arranque de sesión se re-estampa al recibir config nueva.
         · Idempotencia: si este reloj ya consumió el cierre `st.ultimoCierreMs`
           se registra el identificador y no se repite (evita dobles cierres
           por eventos/pestañas). */
    var cierresProcesados = Object.create(null);

    function idCierreDeTurno(st) {
        if (!st) return "";
        /* Identificador ESTABLE: anclado en el minuto del cierre programado
           (`ultimaMs` redondeado al minuto) y en ambos horarios. No incluye
           fracciones de milisegundos del reloj ni `Date.now()`, así que dos
           pestañas o dos instantes dentro del mismo turno producen el mismo
           id y el cierre no se duplica ni se pierde por diferencias de ms. */
        var marcaMin = Math.floor(Number(st.ultimoCierreMs) / 60000);
        if (!Number.isFinite(marcaMin) || marcaMin <= 0) return "";
        var cfg = cfgSesion();
        return "TURNO-" + String(marcaMin) + "-" + String(cfg.tarde || "")
            + "-" + String(cfg.manana || "");
    }

    function sesionVencidaPorTurno() {
        if (!cierreAutorizado()) return false;
        if (sesionOperativaInvalida()) return true;
        var st = estadoCierre();
        if (!st) return false;
        /* v17.48: el cierre SOLO puede ejecutarse cuando el reloj ya alcanzó
           el definitivo (ultimaMs + gracia). Antes bastaba con que `inicio <
           ultimoCierreMs`: en cuanto pasaba un horario, cualquier sesión
           anterior quedaba "vencida" aunque fuera por segundos. */
        if (!st.vencido) return false;
        var id = idCierreDeTurno(st);
        if (id && cierresProcesados[id]) return false;
        var inicio = leerInicioSesion();
        /* Sin marca de inicio, se toma el arranque de esta pestaña. */
        if (!inicio) { escribirInicioSesion(Date.now()); return false; }
        if (inicio >= st.ultimoCierreMs) return false;
        /* El cierre de este turno aún no ha sido consumido por una sesión
           posterior: corresponde cerrar. Se marca al ejecutar. */
        return true;
    }

    /* Texto de cuenta regresiva mm:ss. */
    function relojTexto(ms) {
        var s = Math.max(0, Math.ceil(ms / 1000));
        var m = Math.floor(s / 60);
        var r = s % 60;
        return (m < 10 ? "0" : "") + m + ":" + (r < 10 ? "0" : "") + r;
    }

    function horaTextoBogota() {
        var b = ahoraBogota();
        var h = b.hora % 12; if (h === 0) h = 12;
        return (h < 10 ? "0" : "") + h + ":" + (b.minuto < 10 ? "0" : "") + b.minuto
            + (b.hora >= 12 ? " p. m." : " a. m.");
    }

    /* Hora corta de un instante en Bogota (para el texto del aviso). */
    function horaTextoDeMs(ms) {
        if (!ms) return horaTextoBogota();
        try {
            return new Date(ms).toLocaleTimeString("es-CO", {
                hour: "numeric", minute: "2-digit", hour12: true,
                timeZone: "America/Bogota"
            });
        } catch (e) { return horaTextoBogota(); }
    }

    /* Nombre real del usuario conectado. */
    function nombreUsuarioCierre() {
        var n = String(estado.tecnico || "").trim();
        if (n) return n.split("(")[0].trim();
        try {
            var u = JSON.parse(window.localStorage.getItem("rd_usuario_v1") || "null");
            if (u && u.title) return String(u.title).split("(")[0].trim();
        } catch (e) { /* nada */ }
        return "—";
    }

    function pintarAvisoCierre() {
        var st = estadoCierre();
        if (!st) return;
        var capa = document.getElementById("rd-cierre");
        if (!capa) return;

        if (!st.enVentanaAviso) {
            capa.hidden = true;
            cierre.avisoVisible = false;
            return;
        }
        capa.hidden = false;
        cierre.avisoVisible = true;

        var cfg = cfgSesion();
        var uEl = capa.querySelector("[data-rd-cierre-usuario]");
        if (uEl) uEl.textContent = nombreUsuarioCierre();

        var msg = capa.querySelector("[data-rd-cierre-msg]");
        if (msg) {
            var cierreMs = estadoCierre();
            var msCierre = cierreMs ? cierreMs.proximoCierreMs : null;
            var horaCierre = horaTextoDeMs(msCierre);
            var turno = etiquetaTurnoCierre(msCierre);
            var graciaTxt = cierreMs && cierreMs.graciaMinutos > 0
                ? (" · cierre definitivo en " + cierreMs.graciaMinutos
                    + (cierreMs.graciaMinutos === 1 ? " minuto" : " minutos"))
                : "";
            /* Durante la gracia el horario programado ya pasó: el mensaje no
               puede seguir diciendo «finalizará en N minutos» ni citar una
               hora anterior a la actual. */
            msg.textContent = st.enGracia
                ? ("El turno ya cambió. Tu sesión se cerrará definitivamente al "
                    + "terminar el tiempo de gracia. Guarda los cambios pendientes.")
                : ("Tu sesión finalizará automáticamente en "
                    + (cfg.minutosAviso === 1 ? "1 minuto" : cfg.minutosAviso + " minutos")
                    + " por cambio de " + (turno || "turno")
                    + ". Guarda los cambios pendientes antes de las "
                    + horaCierre + graciaTxt);
        }
        var rel = capa.querySelector("[data-rd-cierre-reloj]");
        if (rel) {
            /* En la ventana de aviso la cuenta regresiva apunta al cierre
               PROGRAMADO (18:15); durante la gracia apunta al DEFINITIVO
               (18:17). Antes siempre mostraba el definitivo, así que el
               reloj y el texto del aviso no coincidían. */
            var msMostrar = st.enGracia
                ? (st.restanteDefinitivoMs != null ? st.restanteDefinitivoMs : st.restanteMs)
                : st.restanteMs;
            rel.textContent = relojTexto(msMostrar);
        }
    }

    /* Cierre EFECTIVO: invalida la sesion operativa de forma PERSISTENTE,
       bloquea escrituras y exige la identificacion del operador entrante.
       NO recarga la pagina: recargar devolvia al mismo usuario con la sesion
       activa porque el estado en memoria se perdia.

       v17.51 — AUTORIZACION ÚNICA Y COMPLETA DE EJECUCIÓN.
       `puedeEjecutarCierreTurno()` es la ÚNICA autoridad que decide si
       corresponde ejecutar el cierre AHORA. Se exige SIEMPRE, sin importar
       quién llame (reloj, focus, visibilitychange, evento storage o mensaje
       del BroadcastChannel). Antes los eventos entre pestañas solo miraban
       `cierreActivo()` —que únicamente valida los controles habilitados— y
       un mensaje viejo podía ejecutar el cierre durante la GRACIA (18:16,
       cierre definitivo 18:17) o de un turno anterior. */
    function puedeEjecutarCierreTurno() {
        /* 1. Controles y configuración confirmada (master + automático). */
        if (!cierreAutorizado()) return false;
        /* 2. Reloj: debe existir estado de cierre válido. */
        var st = estadoCierre();
        if (!st) return false;
        /* 3. Vencimiento efectivo: el cierre DEFINITIVO ya se alcanzó
           (ultimaMs + gracia, o ultimaMs si es inmediato). */
        if (st.vencido !== true) return false;
        /* 4. Ya se cerró en esta pestaña. */
        if (cierre.vencido) return false;
        /* 5. Idempotencia: este cierre ya se procesó. */
        var id = idCierreDeTurno(st);
        if (!id || cierresProcesados[id]) return false;
        /* 6. La sesión vigente debe haber comenzado ANTES del cierre
           definitivo (no cerrar sesiones iniciadas después). */
        var inicio = leerInicioSesion();
        if (inicio && inicio >= st.ultimoCierreMs) return false;
        /* 7. Sin invalidación previa de otra pestaña no se repite. */
        if (sesionOperativaInvalida()) return false;
        return true;
    }

    function ejecutarCierreTurno(esRemoto) {
        /* Guarda final: ningún camino (reloj, focus, storage, BroadcastChannel)
           puede ejecutar el cierre sin superar TODAS las validaciones. */
        if (!puedeEjecutarCierreTurno()) return;
        var stCierre = estadoCierre();
        /* Idempotencia: identificador estable del turno (anclado en el cierre
           programado, no en fracciones de ms). Se registra SOLO después de
           superar todas las validaciones. */
        var idCierre = idCierreDeTurno(stCierre);
        if (!idCierre) return;
        cierresProcesados[idCierre] = true;
        registrarCierreSesion("cambio-de-turno", "ejecutarCierreTurno");
        cierre.vencido = true;
        if (cierre.timer) { clearTimeout(cierre.timer); cierre.timer = 0; }

        var capa = document.getElementById("rd-cierre");
        if (capa) capa.hidden = true;

        /* 1) Persistir la invalidacion ANTES de cualquier otra cosa: es la
           que sobrevive a una recarga y a un reinicio de la app.
           Si YA existe una invalidacion (por ejemplo al recargar despues del
           cierre), se CONSERVA su `login` y su `operador`: en un arranque en
           frio `estado.loginName` todavia no se ha resuelto y sobrescribirlo
           con vacio haria que la revalidacion no reconociera al saliente y
           desbloqueara la sesion. */
        var invPrevia = leerInvalidacion();
        escribirInvalidacion({
            ms: (invPrevia && invPrevia.ms) || Date.now(),
            login: (invPrevia && invPrevia.login) || estado.loginName || "",
            operador: (invPrevia && invPrevia.operador) || nombreUsuarioCierre(),
            motivo: (invPrevia && invPrevia.motivo) || "cambio-de-turno",
            cierreCorporativo: !!(invPrevia && invPrevia.cierreCorporativo)
        });

        /* 2) Invalidar la sesion interna de la APP. NO toca M365. */
        try { permisos.puedeEscribir = false; } catch (e) { }
        try { permisos.registrar = false; } catch (e) { }
        try { permisos.cargado = false; } catch (e) { }
        try { permisos.sinVerificar = true; } catch (e) { }
        try { descartarRolGuardado(); } catch (e) { }
        try {
            if (window.SPApi && typeof window.SPApi.invalidarUsuario === "function") {
                window.SPApi.invalidarUsuario();
            }
            if (window.SPApi && typeof window.SPApi.invalidarPermisos === "function") {
                window.SPApi.invalidarPermisos();
            }
        } catch (e) { /* la invalidación nunca debe romper */ }
        limpiarInicioSesion();

        /* 3) Detener la compuerta y los refrescos (no escribir mas). */
        try { detenerGate(); } catch (e) { }

        /* 4) Bloquear escrituras en la UI. */
        try { pintarPermisos(); } catch (e) { }
        try { pintarDiagrama(); } catch (e) { }
        try { pintarAvance(); } catch (e) { }

        /* 5) Mostrar el gate de identificacion. */
        abrirGateOperador();

        /* 6) Sincronizar el cierre con las demas pestanas.
           Un mensaje RECIBIDO de otra pestana (`esRemoto`) NO se re-propaga:
           así un evento no entra en bucle entre pestañas. El aviso lleva el
           identificador ESTABLE del turno; la pestaña receptora lo contrasta
           con el suyo antes de decidir. */
        if (!esRemoto) {
            try {
                var aviso = JSON.stringify({
                    tipo: "cierre",
                    id: idCierre,
                    ms: stCierre.ultimoCierreMs
                });
                window.localStorage.setItem("rd_cierre_turno_v1", aviso);
                if (typeof BroadcastChannel === "function") {
                    var canal = new BroadcastChannel("rd-cierre-turno");
                    canal.postMessage({ tipo: "cierre", id: idCierre, ms: stCierre.ultimoCierreMs });
                    canal.close();
                }
            } catch (e) { /* sin almacenamiento/canal no pasa nada */ }
        }
    }

    /* ------------------------------------------------------------
       GATE DE IDENTIFICACION DEL OPERADOR ENTRANTE
       ------------------------------------------------------------
       La autenticacion real de esta intranet es la de Microsoft 365/Entra ID:
       SharePoint no expone un cierre de sesion por aplicacion y la app NO
       puede pedir credenciales corporativas (politica + no se capturan
       secretos aqui). Lo que SI puede hacer la app es invalidar su sesion
       OPERATIVA y exigir que el operador entrante se identifique contra la
       lista de usuarios autorizados (`BomUsers`) antes de volver a escribir.

       Se selecciona la persona del listado y se confirma. Si el nombre
       seleccionado coincide con una fila ACTIVA de BomUsers se limpia la
       invalidacion, se re-estampa el inicio de sesion y se revalida contra
       SharePoint. Si no hay coincidencia, no se habilita la escritura.
       NO se guardan credenciales ni tokens. */
    /* URL del cierre de sesion NATIVO de SharePoint Online.
       `_layouts/15/SignOut.aspx` es la pagina oficial del producto: borra las
       cookies de SharePoint (FedAuth / rtFA) y redirige al endpoint de logout
       de Microsoft Entra ID con el client_id publico de SharePoint
       (00000003-0000-0ff1-ce00-000000000000), que es el mecanismo soportado
       para terminar la sesion de Microsoft 365 en este navegador. No se
       inventan endpoints ni identificadores: es el flujo que usa SharePoint.
       Ese logout es GLOBAL para el navegador (afecta a las demas apps web de
       M365 abiertas en el), por eso solo se usa en tablets operativas y con
       autorizacion expresa. */
    function urlCierreSesionSharePoint() {
        try {
            var origen = String(window.location.origin || "");
            if (!/\.sharepoint\.(com|us|de|cn)$/i.test(String(window.location.hostname || ""))) {
                return "";
            }
            /* Raiz del host: SignOut.aspx es de la aplicacion web, no del sitio. */
            return origen + "/_layouts/15/SignOut.aspx";
        } catch (e) { return ""; }
    }

    /* Ejecuta el cierre de sesion corporativo (solo tablet operativa).
       La invalidacion operativa ya quedo persistida por `ejecutarCierreTurno`,
       de modo que si el navegador vuelve atras o se cancela el login la app
       sigue bloqueada. */
    function iniciarCierreSesionCorporativo() {
        if (!esTabletOperativa()) return false;
        var url = urlCierreSesionSharePoint();
        if (!url) return false;
        /* Se marca que el bloqueo viene de un cierre de turno con salida al
           logout de Microsoft 365, CONSERVANDO el login y el operador que ya
           habia registrado `ejecutarCierreTurno`. Si se sobrescribieran con
           `estado.loginName` (ya vacio tras invalidar), al volver desde el
           login la revalidacion no reconoceria al saliente y desbloquearia la
           sesion con la misma cuenta. */
        try {
            var invCierre = leerInvalidacion() || {};
            escribirInvalidacion({
                ms: invCierre.ms || Date.now(),
                login: invCierre.login || estado.loginName || "",
                operador: invCierre.operador || nombreUsuarioCierre(),
                motivo: invCierre.motivo || "cambio-de-turno",
                cierreCorporativo: true
            });
        } catch (e) { /* la invalidacion ya estaba escrita */ }
        window.location.assign(url);
        return true;
    }

    /* Muestra el bloqueo tras el cierre de turno. */
    function abrirGateOperador() {
        var bloq = document.getElementById("rd-bloqueo");
        if (!bloq) return;
        bloq.hidden = false;

        var inv = leerInvalidacion() || {};
        var saliente = inv.operador || nombreUsuarioCierre() || "";
        var tit = bloq.querySelector("[data-rd-bloqueo-tit]");
        if (tit) tit.textContent = "Tu turno ha finalizado";
        var msg = bloq.querySelector("[data-rd-bloqueo-msg]");
        if (msg) {
            msg.textContent = "La sesión operativa ha terminado. El operador entrante "
                + "debe iniciar sesión con su cuenta corporativa para continuar.";
        }
        var quien = bloq.querySelector("[data-rd-bloqueo-saliente]");
        if (quien) quien.textContent = saliente || "—";

        var err = bloq.querySelector("[data-rd-bloqueo-err]");
        if (err) { err.hidden = true; err.textContent = ""; }

        var btn = bloq.querySelector("[data-rd-bloqueo-btn]");
        if (btn) {
            btn.disabled = false;
            btn.classList.remove("is-cargando");
            /* El boton solo tiene sentido si hay un mecanismo oficial al que
               llevar. En escritorio (o si la pagina no esta en SharePoint) se
               deja el aviso sin accion de cierre global. */
            var url = urlCierreSesionSharePoint();
            btn.hidden = !(esTabletOperativa() && url);
        }
    }

    /* Identidad autenticada real de la sesion de Microsoft 365.
       Se consulta a SharePoint (`getPermisosBombeo` trae el LoginName que
       resuelve el servidor). No se selecciona ni se simula: es la que manda. */
    function identidadAutenticada() {
        var api = window.SPApi;
        if (!api || typeof api.getPermisosBombeo !== "function") {
            return Promise.resolve(null);
        }
        return api.getPermisosBombeo().then(function (p) {
            var login = String((p && p.usuario && p.usuario.LoginName)
                || (p && p.fila && p.fila.LoginName) || "").toLowerCase();
            var nombre = String((p && p.usuario && p.usuario.Title)
                || (p && p.fila && (p.fila.Persona || p.fila.Title)) || "");
            return { login: login, nombre: nombre, permisos: p };
        }).catch(function () { return null; });
    }

    /* Comprueba si la sesion operativa ya puede habilitarse tras el cierre.
       Unica senal valida: la IDENTIDAD REAL que responde SharePoint. El
       bloqueo se levanta solo cuando el LoginName autenticado es DISTINTO del
       operador saliente; asi una recarga o un login cancelado (que devuelven
       la misma sesion de Microsoft 365) NO desbloquean. Al habilitar se
       recargan los permisos del operador que realmente entro. */
    function revalidarSesionTrasAutenticacion() {
        return identidadAutenticada().then(function (id) {
            if (!id || !id.login) return false;
            var inv = leerInvalidacion() || {};
            var saliente = String(inv.login || "").toLowerCase();
            /* Si el bloqueo se produjo DESPUES de ejecutar el cierre de sesion
               corporativo (`cierreCorporativo`), que SharePoint responda con
               una identidad autenticada significa que la persona volvio a
               pasar por el inicio de sesion de Microsoft 365: la sesion
               operativa puede habilitarse aunque sea la misma cuenta (p. ej.
               un operador que se queda en el turno). Sin ese cierre previo,
               una simple recarga no puede desbloquear. */
            if (!inv.cierreCorporativo && saliente && id.login === saliente) {
                /* Misma sesion de Microsoft 365: sigue bloqueado. */
                var err = document.querySelector("[data-rd-bloqueo-err]");
                if (err) {
                    err.hidden = false;
                    err.textContent = "La sesión de Microsoft 365 sigue siendo la del "
                        + "operador saliente. Usa «Iniciar sesión» para cerrarla e "
                        + "iniciar con tu cuenta corporativa.";
                }
                return false;
            }
            estado.loginName = id.login;
            if (!estado.tecnico && id.nombre) estado.tecnico = id.nombre;
            escribirInicioSesion(Date.now());
            limpiarInvalidacion();
            cierre.vencido = false;
            cierre.operadorSesion = id.login;
            var bloq = document.getElementById("rd-bloqueo");
            if (bloq) bloq.hidden = true;
            try {
                if (window.SPApi && typeof window.SPApi.invalidarPermisos === "function") {
                    window.SPApi.invalidarPermisos();
                }
            } catch (e) { }
            cargarPermisos();
            revisarCierreTurno();
            return true;
        });
    }

    /* Verifica el reloj y actúa: aviso, cierre o nada. */
    function revisarCierreTurno() {
        /* Si el cierre automático NO está autorizado (master o automático
           desactivados, o configuración sin confirmar), se retira el aviso,
           no se programa nada y se libera una invalidación pendiente por
           turno que ese mismo mecanismo hubiera dejado. La sesión queda
           persistente. NO desbloquea un cierre manual ni uno corporativo.
           v17.48: esta comprobación va ANTES de `cierre.vencido`, para que
           desactivar la función libere también el bloqueo por turno que
           ella misma hubiera dejado. */
        if (!cierreAutorizado()) {
            var capaOff = document.getElementById("rd-cierre");
            if (capaOff) capaOff.hidden = true;
            if (cierre.timer) { clearTimeout(cierre.timer); cierre.timer = 0; }
            try { liberarInvalidacionPorTurno(); } catch (e) { /* opcional */ }
            return;
        }
        if (cierre.vencido) return;
        if (sesionVencidaPorTurno()) { ejecutarCierreTurno(); return; }
        pintarAvisoCierre();
        programarRevisacionCierre();
    }

    function programarRevisacionCierre() {
        if (cierre.timer) clearTimeout(cierre.timer);
        cierre.timer = setTimeout(function () {
            cierre.timer = 0;
            revisarCierreTurno();
        }, 1000);
    }

    function enlazarCierreTurno() {
        var btnMin = document.querySelector("[data-rd-cierre-min]");
        if (btnMin && !btnMin.__rdCierre) {
            btnMin.__rdCierre = true;
            btnMin.addEventListener("click", function (ev) {
                ev.preventDefault();
                var capa = document.getElementById("rd-cierre");
                if (!capa) return;
                var min = !capa.classList.contains("is-min");
                capa.classList.toggle("is-min", min);
                btnMin.setAttribute("aria-expanded", min ? "false" : "true");
                btnMin.setAttribute("aria-label",
                    min ? "Maximizar aviso de cierre" : "Minimizar aviso de cierre");
                var ico = btnMin.querySelector("i");
                if (ico) ico.className = min ? "fas fa-chevron-down" : "fas fa-chevron-up";
            });
        }
        var btnBloq = document.querySelector("[data-rd-bloqueo-btn]");
        if (btnBloq && !btnBloq.__rdCierre) {
            btnBloq.__rdCierre = true;
            btnBloq.addEventListener("click", function () {
                /* Lleva al cierre de sesion nativo de SharePoint Online:
                   es el mecanismo oficial que permite que el operador entrante
                   se autentique con SU cuenta corporativa. No recarga la app
                   ni desbloquea por seleccionar un nombre. */
                if (!iniciarCierreSesionCorporativo()) {
                    var err = document.querySelector("[data-rd-bloqueo-err]");
                    if (err) {
                        err.hidden = false;
                        err.textContent = "No se pudo iniciar el cierre de sesión de "
                            + "Microsoft 365 en este dispositivo. Cierra sesión en el "
                            + "equipo e inicia con tu cuenta corporativa.";
                    }
                }
            });
        }
        /* Revalidación por reloj en los puntos de reanudación. */
        window.addEventListener("focus", revisarCierreTurno);
        window.addEventListener("online", revisarCierreTurno);
        document.addEventListener("visibilitychange", function () {
            if (document.visibilityState === "visible") revisarCierreTurno();
        });
        /* Sincronización entre pestañas. */
        if (typeof BroadcastChannel === "function" && !window.__rdCanalCierre) {
            window.__rdCanalCierre = true;
            try {
                var canal = new BroadcastChannel("rd-cierre-turno");
                canal.addEventListener("message", function (ev) {
                    if (ev && ev.data && ev.data.tipo === "cierre") {
                        /* v17.51: la validación completa (vencimiento efectivo,
                           gracia, turno, idempotencia) vive en
                           `puedeEjecutarCierreTurno`. Un mensaje entre
                           pestañas de un cierre atrasado ya NO cierra durante
                           la gracia ni de un turno anterior. */
                        if (puedeEjecutarCierreTurno()) ejecutarCierreTurno(true);
                    }
                });
                var canalCfg = new BroadcastChannel("rd-cierre-config");
                canalCfg.addEventListener("message", function (ev) {
                    if (ev && ev.data && ev.data.tipo === "config" && ev.data.config) {
                        aplicarConfigCierre(ev.data.config, true);
                    }
                });
            } catch (e) { /* sin canal */ }
        }
        window.addEventListener("storage", function (ev) {
            if (ev && ev.key === "rd_cierre_turno_v1" && ev.newValue) {
                /* Solo se ejecuta si la configuración vigente tiene el cierre
                   ACTIVO. Un aviso de cierre atrasado de otra pestaña no puede
                   cerrar una sesión cuando el administrador ya lo desactivó.
                   v17.51: la validación completa (`puedeEjecutarCierreTurno`)
                   exige además vencimiento efectivo, gracia cumplida, turno e
                   idempotencia: un aviso viejo durante la gracia ya no cierra. */
                if (!puedeEjecutarCierreTurno()) return;
                /* Si el aviso trae id de turno, debe coincidir con el vigente. */
                try {
                    var dato = JSON.parse(String(ev.newValue));
                    if (dato && dato.id) {
                        var vigente = idCierreDeTurno(estadoCierre());
                        if (vigente && dato.id !== vigente) return;
                    }
                } catch (e) { /* formato antiguo: bastan las demás guardas */ }
                ejecutarCierreTurno(true);
            }
        });
        /* Configuración global: se lee al arrancar y se sondea para que los
           demás dispositivos reciban los cambios sin publicar ni recargar.
           El sondeo usa el mismo intervalo que el refresco de la vista, que
           ya está dentro del límite de 60 s. */
        if (!window.__rdSondeoCierre) {
            window.__rdSondeoCierre = true;
            leerConfigCierreRemota();
            setInterval(leerConfigCierreRemota, 45000);
        }
    }

    /* ¿Puede esta pestaña escribir? Se suma al bloqueo por cierre de turno. */
    function escrituraPermitidaPorTurno() {
        return !cierre.vencido;
    }

    /* ============================================================
       NOTIFICACIONES OPERATIVAS PERSISTENTES (Base Monitoreo)
       ------------------------------------------------------------
       Cada cambio de estado entra como una notificacion INDEPENDIENTE:

         - Se apilan en orden cronologico (la mas antigua arriba).
         - Una nueva NUNCA reemplaza, sobrescribe ni elimina otra.
         - NO hay autocierre: solo se cierran con «Entendido» o la X.
         - Persisten en localStorage POR USUARIO autenticado, de modo que
           sobreviven a recargas, navegacion y cierre de la app, y no se
           muestran a otro usuario que inicie sesion en la misma tablet.
         - El id estable es el `Id` del evento en SharePoint
           (`BomBitacoraEstados`): un refresco, una relectura o una
           reentrega del mismo evento NO duplica la notificacion, y una ya
           confirmada no vuelve a aparecer.
         - NO se toca el evento original de SharePoint ni se crean listas
           de auditoria: la confirmacion es local.

       La confirmacion demuestra que el operador realizo una accion sobre la
       notificacion; NO afirma que haya leido o comprendido todo su contenido.
       ============================================================ */
    var CLAVE_NOTIF = "rd_notif_monitoreo_v1";
    var notifEstado = { pendientes: [], atendidas: [] };
    var notifCargadoPara = null;     // login con el que se hidrato el estado

    /* v17.52 — CLASIFICACIÓN DE AVISOS.
       Solo un evento con estado NUEVO Down queda ANCLADO en la pila
       persistente y exige confirmación. Cualquier otro estado (Operativo,
       Standby, En proceso, sin estado...) es un aviso INFORMATIVO temporal:
       se muestra unos segundos y desaparece, sin almacenarse. */
    function notifClaseDe(ev) {
        var c = String((ev && ev.clase) || "").toLowerCase();
        if (c === "down") return "down";
        /* Defensa: si no trae clase pero el estado normaliza a down. */
        try {
            var n = normalizarEstado(ev && ev.estado);
            if (n === "down") return "down";
            if (n === "en proceso") return "proceso";
        } catch (e) { /* sin normalizador no se reclasifica */ }
        return c === "standby" ? "standby"
            : c === "operativo" ? "operativo"
                : c === "proceso" ? "proceso" : "otro";
    }

    function notifEsDown(ev) {
        return notifClaseDe(ev) === "down";
    }

    /* Login del usuario autenticado (clave de la persistencia). */
    function loginNotif() {
        var login = String(estado.loginName || "").trim().toLowerCase();
        if (login) return login;
        try {
            var u = JSON.parse(window.localStorage.getItem("rd_usuario_v1") || "null");
            login = String((u && u.loginName) || "").trim().toLowerCase();
        } catch (e) { login = ""; }
        return login || "anon";
    }

    function claveStorageNotif() {
        var cfg = cfgNotif();
        if (!cfg.persistenciaPorUsuario) return CLAVE_NOTIF;
        return CLAVE_NOTIF + ":" + loginNotif();
    }

    /* Id ESTABLE de la notificacion: el Id del evento real de SharePoint.
       Solo si el evento aun no tiene Id (reflejo optimista de la cola) se
       usa su clave local bomba|instante|estado. */
    function notifIdDe(ev) {
        var id = Number(ev && ev.itemId) || 0;
        if (id) return "ev-" + id;
        return "loc-" + String((ev && ev.clave) || "");
    }

    function notifCargar() {
        var clave = claveStorageNotif();
        var bruto = null;
        try { bruto = window.localStorage.getItem(clave); } catch (e) { bruto = null; }
        var datos = null;
        try { datos = bruto ? JSON.parse(bruto) : null; } catch (e) { datos = null; }
        var cargados = (datos && Array.isArray(datos.pendientes)) ? datos.pendientes : [];
        /* v17.52 — MIGRACIÓN IDEMPOTENTE. En la v17.51 se guardaban como
           pendientes TODOS los estados (Operativo, Standby...). Ahora solo los
           Down quedan anclados. Se retiran de la pila los demás SIN perder el
           historial de atendidas ni tocar la bitácora de SharePoint. Es
           idempotente: en una segunda carga no queda nada que filtrar. */
        var soloDown = cargados.filter(function (n) {
            return notifClaseDe(n) === "down";
        });
        var huboMigracion = soloDown.length !== cargados.length;
        notifEstado = {
            pendientes: soloDown,
            atendidas: (datos && Array.isArray(datos.atendidas)) ? datos.atendidas : []
        };
        /* Tope defensivo: nunca crece sin control en la tablet. */
        if (notifEstado.atendidas.length > 500) {
            notifEstado.atendidas = notifEstado.atendidas.slice(-500);
        }
        notifCargadoPara = loginNotif();
        if (huboMigracion) {
            try { notifGuardar(); } catch (e) { /* la pila ya quedó limpia en memoria */ }
        }
        return notifEstado;
    }

    function notifGuardar() {
        try {
            window.localStorage.setItem(claveStorageNotif(), JSON.stringify(notifEstado));
        } catch (e) { /* sin almacenamiento la pila sigue en memoria */ }
    }

    /* Hidrata si cambio el usuario autenticado (o si aun no se cargo). */
    function notifAsegurarCargado() {
        if (notifCargadoPara !== loginNotif()) notifCargar();
        return notifEstado;
    }

    function notifYaAtendida(id) {
        return notifEstado.atendidas.indexOf(id) !== -1;
    }

    function notifExistePendiente(id) {
        return notifEstado.pendientes.some(function (n) { return n.id === id; });
    }

    /* Datos que viajan a la notificacion: solo lo que el evento ya trae.
       NO se inventan campos. */
    function notifDeEvento(ev) {
        var linea = String(ev.linea || "").trim();
        if (!linea) {
            try { linea = lineaDeBombaPop(ev.tajo, ev.bomba) || ""; } catch (e) { linea = ""; }
        }
        return {
            id: notifIdDe(ev),
            bomba: String(ev.bomba || ""),
            tajo: String(ev.tajo || ""),
            linea: linea,
            previo: String(ev.previo || ""),
            estado: String(ev.estado || ""),
            clase: notifClaseDe(ev),
            motivo: String(ev.motivo || ""),
            cuando: String(ev.cuando || ""),
            usuario: String(ev.tecnico || ""),
            itemId: Number(ev.itemId) || 0
        };
    }

    /* Agrega un evento a la pila PERSISTENTE. v17.52: SOLO los Down quedan
       anclados; el resto se gestiona con avisos temporales (no se guarda).
       Devuelve true si entro como nueva. */
    function notifAgregar(ev) {
        if (!ev) return false;
        if (!notifEsDown(ev)) return false;
        notifAsegurarCargado();
        var n = notifDeEvento(ev);
        if (!n.id || n.id === "loc-") return false;
        if (notifYaAtendida(n.id)) return false;
        if (notifExistePendiente(n.id)) return false;
        notifEstado.pendientes.push(n);
        notifGuardar();
        return true;
    }

    /* Retira una notificacion (accion explicita del operador). */
    function notifCerrar(id) {
        var antes = notifEstado.pendientes.length;
        notifEstado.pendientes = notifEstado.pendientes.filter(function (n) {
            return n.id !== id;
        });
        if (notifEstado.pendientes.length === antes) return false;
        if (notifEstado.atendidas.indexOf(id) === -1) notifEstado.atendidas.push(id);
        notifGuardar();
        notifPintar();
        return true;
    }

    function notifFechaTexto(iso) {
        var t = instanteDeBit(iso);
        if (!t) return "";
        try {
            return new Date(t).toLocaleString("es-CO", {
                day: "2-digit", month: "2-digit", year: "numeric",
                hour: "numeric", minute: "2-digit", hour12: true,
                timeZone: "America/Bogota"
            });
        } catch (e) { return String(iso || ""); }
    }

    /* v17.52 — ESTADO POSTERIOR DE LA BOMBA. Si después del evento Down la
       misma bomba tiene un evento MÁS RECIENTE en la bitácora (por ejemplo
       vuelve a Operativo), se devuelve su etiqueta para anotar en la tarjeta
       que la falla pudo superarse. El Down NO se elimina: la confirmación es
       la lectura del evento, no la resolución de la falla. */
    function notifPosteriorDe(n) {
        if (!n || !n.bomba) return null;
        var tDown = instanteDeBit(n.cuando);
        var mejor = null;
        (bitEventos || []).forEach(function (e) {
            if (String(e.bomba || "") !== String(n.bomba)) return;
            var id = Number(e.itemId) || 0;
            if (id && n.itemId && id === Number(n.itemId)) return;   // el propio Down
            var t = instanteDeBit(e.cuando);
            /* Posterior por hora; a igual hora, por Id mayor. */
            if (tDown && t && t < tDown) return;
            if (tDown && t && t === tDown) {
                if (!n.itemId || !id || id <= Number(n.itemId)) return;
            }
            if (!mejor) { mejor = e; return; }
            var tm = instanteDeBit(mejor.cuando);
            if ((t || 0) > (tm || 0)
                || ((t || 0) === (tm || 0) && id > (Number(mejor.itemId) || 0))) {
                mejor = e;
            }
        });
        if (!mejor) return null;
        /* Solo interesa si el estado posterior es DISTINTO de Down. */
        if (notifClaseDe(mejor) === "down") return null;
        return {
            etiqueta: etiquetaEstado(mejor.estado || ""),
            cuando: String(mejor.cuando || "")
        };
    }

    /* Tarjeta HTML de UNA notificacion (flotante, estilo SweetAlert2).
       Blanca y elevada: el color vive en el icono, el titulo y los detalles. */
    function notifTarjetaHtml(n) {
        var clase = n.clase === "down" ? "down"
            : n.clase === "standby" ? "standby"
                : n.clase === "operativo" ? "operativo" : "otro";
        var estadoNuevo = etiquetaEstado(n.estado || "");
        var titulo = clase === "down" ? "Bomba en Down"
            : clase === "standby" ? "Bomba en Standby"
                : clase === "operativo" ? "Bomba operativa"
                    : "Cambio de estado";
        var ubi = [];
        if (n.tajo) ubi.push(nombreTajo(n.tajo));
        if (n.linea) ubi.push(n.linea);
        var motivo = String(n.motivo || "").trim();
        var usuario = String(n.usuario || "").split("(")[0].trim();

        var trans = "";
        if (n.previo) {
            trans = '<span class="rd-alerta-prev">' + escapar(etiquetaEstado(n.previo))
                + '</span><span class="rd-alerta-arrow" aria-hidden="true">&rarr;</span>'
                + '<span>' + escapar(estadoNuevo) + '</span>';
        } else if (estadoNuevo) {
            trans = '<span class="rd-alerta-prev">Estado:</span> '
                + '<span>' + escapar(estadoNuevo) + '</span>';
        }

        return ''
            + '<article class="rd-alerta-caja' + (n.__nueva ? " is-nueva" : "") + '"'
            + '         data-notif-id="' + escapar(n.id) + '"'
            + '         data-estado="' + clase + '" role="group"'
            + '         aria-label="' + escapar(titulo + " " + n.bomba) + '">'
            /* Fila 1: icono circular, titulo del estado y hora del evento. */
            + '  <div class="rd-alerta-f1">'
            + '    <span class="rd-alerta-ico" aria-hidden="true">' + icoAlerta(clase) + '</span>'
            + '    <span class="rd-alerta-tit">' + escapar(titulo) + '</span>'
            + '    <span class="rd-alerta-hora">' + escapar(notifFechaCorta(n.cuando)) + '</span>'
            + '  </div>'
            /* Codigo de bomba: protagonista. */
            + '  <p class="rd-alerta-eq">' + escapar(n.bomba) + '</p>'
            /* Tajo y linea. */
            + (ubi.length ? '  <p class="rd-alerta-ubi">' + escapar(ubi.join(" · ")) + '</p>' : '')
            /* Transicion de estado. */
            + (trans ? '  <div class="rd-alerta-det">' + trans + '</div>' : '')
            /* Motivo, cuando existe. */
            + (motivo ? '  <p class="rd-alerta-motivo">' + escapar(motivo) + '</p>' : '')
            /* v17.52: estado posterior de la misma bomba, si existe. */
            + (n.__posterior
                ? '  <p class="rd-alerta-posterior">Ahora: '
                    + escapar(n.__posterior.etiqueta) + '</p>'
                : '')
            /* Usuario + boton Entendido en la misma fila. */
            + '  <div class="rd-alerta-f4">'
            + '    <span class="rd-alerta-meta">' + escapar(usuario) + '</span>'
            + '    <button type="button" class="rd-alerta-entendido" data-notif-entendido'
            + '            aria-label="Entendido: ' + escapar(titulo + " " + n.bomba) + '">'
            + '      <i class="fas fa-check" aria-hidden="true"></i><span>Entendido</span>'
            + '    </button>'
            + '  </div>'
            + '</article>';
    }

    /* Hora corta (HH:MM a. m./p. m.) para la fila 1 de la tarjeta. */
    function notifFechaCorta(iso) {
        var t = instanteDeBit(iso);
        if (!t) return "";
        try {
            return new Date(t).toLocaleTimeString("es-CO", {
                hour: "numeric", minute: "2-digit", hour12: true,
                timeZone: "America/Bogota"
            });
        } catch (e) { return ""; }
    }

    /* Ids que ya estaban pintados: evita re-animar lo ya mostrado en cada
       refresco de datos. */
    var notifPintados = Object.create(null);

    /* El panel flota arriba a la derecha, DEBAJO del encabezado y los filtros
       del monitoreo, para no tapar «Actualizado» ni los chips de estado. */
    function notifAjustarTop() {
        var panel = document.getElementById("rd-alerta");
        if (!panel) return;
        var base = 64;
        try {
            var cab = document.querySelector(".rd-matriz-head");
            if (cab) {
                var r = cab.getBoundingClientRect();
                if (r.height > 0) base = Math.max(base, Math.round(r.bottom) + 8);
            }
        } catch (e) { /* sin cabecera se queda la posicion base */ }
        panel.style.top = base + "px";
        /* Alto disponible real: nunca debe quedar nada fuera del viewport. */
        var alto = Math.max(220, Math.floor(window.innerHeight - base - 16));
        panel.style.maxHeight = alto + "px";
    }

    /* v17.52: los avisos temporales viven en un contenedor propio, abajo a la
       derecha, para no superponerse con la pila Down (arriba) ni con el
       historial. Se apilan desde abajo; nunca cubren toda la pantalla. */
    function notifTempAjustarTop() {
        var cont = document.getElementById("rd-alerta-temp");
        if (!cont) return;
        var alto = Math.max(140, Math.floor(window.innerHeight * 0.42));
        cont.style.maxHeight = alto + "px";
    }

    /* Comportamiento de la pila, leído de CONFIG.notificacionesMonitoreo.
       Si el bloque no existe se usan los valores aprobados. */
    function cfgNotif() {
        var c = (window.CONFIG && CONFIG.notificacionesMonitoreo) || {};
        var tempMs = Number(c.temporalesMs);
        if (!Number.isFinite(tempMs) || tempMs < 1000) tempMs = 5000;
        var maxTemp = Number(c.maxTemporales);
        if (!Number.isFinite(maxTemp) || maxTemp < 1) maxTemp = 4;
        return {
            persistentes: c.persistentes !== false,
            cierreAutomatico: c.cierreAutomatico === true,
            confirmacionIndividual: c.confirmacionIndividual !== false,
            orden: (String(c.orden || "descendente").toLowerCase() === "ascendente")
                ? "ascendente" : "descendente",
            persistenciaPorUsuario: c.persistenciaPorUsuario !== false,
            animacionEntradaMs: Number(c.animacionEntradaMs) || 250,
            animacionSalidaMs: Number(c.animacionSalidaMs) || 180,
            temporalesMs: tempMs,
            maxTemporales: Math.floor(maxTemp)
        };
    }

    /* Aplica las duraciones configuradas a las variables CSS de la pila. */
    function notifAplicarDuraciones() {
        var cfg = cfgNotif();
        var panel = document.getElementById("rd-alerta");
        if (!panel) return;
        panel.style.setProperty("--rd-notif-entra-ms", cfg.animacionEntradaMs + "ms");
        panel.style.setProperty("--rd-notif-sale-ms", cfg.animacionSalidaMs + "ms");
    }

    /* ============================================================
       VISIBILIDAD CENTRALIZADA DE NOTIFICACIONES OPERATIVAS (v17.48)
       ------------------------------------------------------------
       Las notificaciones de cambios de estado pertenecen EXCLUSIVAMENTE a
       Reporte Base Monitoreo (modo matriz). Antes `notifPintar()` hacía
       `panel.hidden = false` sin mirar la vista activa: la pila y la burbuja
       minimizada seguían flotando sobre Reportar estado, Horas operativas y
       por encima del fondo del menú lateral (z-index 9999 vs 60).

       `puedeMostrarNotificacionesOperativas()` es la ÚNICA autoridad para la
       PILA PERSISTENTE de Down. v17.52: el contador y la pila contabilizan
       EXCLUSIVAMENTE las notificaciones Down sin confirmar; los avisos
       informativos (Operativo, Standby, En proceso, otros) tienen su propia
       compuerta `puedeMostrarAvisosTemporales()`, que NO exige que existan
       Down pendientes.

       Las pendientes y su estado (minimizado/expandido) NO se alteran: al
       volver a matriz reaparecen tal cual. */
    function puedeMostrarNotificacionesOperativas() {
        /* 1. Solo en Reporte Base Monitoreo. */
        if (estado.modo !== "matriz") return false;
        /* 2. Alertas visuales habilitadas por el operador. */
        if (!alertasActivas) return false;
        /* 3. Hay notificaciones Down pendientes. */
        if (!notifEstado.pendientes || !notifEstado.pendientes.length) return false;
        /* 4. El menú lateral debe estar CERRADO. */
        if (drawerEstaAbierto()) return false;
        /* 5. Ningún emergente/modal abierto. */
        if (hayModalAbierto()) return false;
        /* 6. Sin pantalla de bloqueo por cierre de turno. */
        if (cierre.vencido) return false;
        var bloq = document.getElementById("rd-bloqueo");
        if (bloq && !bloq.hidden) return false;
        /* 7. Sin transición entre vistas (cortina visible). */
        var cortina = document.getElementById("rd-cortina");
        if (cortina && !cortina.hidden) return false;
        /* 8. El panel de administración cerrado. */
        var admin = document.getElementById("rd-admin-modal");
        if (admin && !admin.hidden) return false;
        return true;
    }

    /* El SONIDO operativo comparte la regla de visibilidad (solo en modo
       matriz, sin menú lateral, sin modal/admin, sin bloqueo ni transición)
       pero es independiente de `alertasActivas`: silenciar las alertas
       visuales no apaga el sonido y viceversa. Solo depende de la
       preferencia de sonido (`sonidoActivo`) y del contexto de vista. */
    function puedeSonarAlertaOperativa() {
        if (!sonidoActivo) return false;
        if (estado.modo !== "matriz") return false;
        if (drawerEstaAbierto()) return false;
        if (hayModalAbierto()) return false;
        if (cierre.vencido) return false;
        var bloq = document.getElementById("rd-bloqueo");
        if (bloq && !bloq.hidden) return false;
        var cortina = document.getElementById("rd-cortina");
        if (cortina && !cortina.hidden) return false;
        var admin = document.getElementById("rd-admin-modal");
        if (admin && !admin.hidden) return false;
        return true;
    }

    /* Aplica la autoridad de visibilidad al DOM, sin recalcular el contenido.
       Se llama desde: notifPintar, cambiarModo/aplicarModo, abrirDrawer,
       cerrarDrawer, sincronizarCapas, apertura/cierre de modales y
       actualizaciones asíncronas. */
    function sincronizarVisibilidadNotificaciones() {
        var panel = document.getElementById("rd-alerta");
        if (!panel) return;
        /* v17.51: la clase `rd-modal-abierto` del <body> es parte del cinturón
           CSS (`body.rd-modal-abierto .rd-alerta`). Varias rutas de cierre
           ponen `modal.hidden = true` sin retirarla (guardar el registro,
           descartar borrador), y entonces la pila quedaba oculta con CSS
           aunque la compuerta JS ya la permitiera. Se normaliza aquí: si
           ningún emergente está visible, la clase no debe quedar puesta. */
        if (!hayModalAbierto()) document.body.classList.remove("rd-modal-abierto");
        var permitido = puedeMostrarNotificacionesOperativas();
        panel.hidden = !permitido;
        /* `aria-hidden` y `inert`-like: no debe recibir interacción táctil
           mientras está oculto. La clase `is-oculto` refuerza el CSS. */
        if (permitido) {
            panel.removeAttribute("aria-hidden");
            panel.classList.remove("is-oculto");
        } else {
            panel.setAttribute("aria-hidden", "true");
            panel.classList.add("is-oculto");
        }
        /* v17.52: los avisos temporales tienen su propia compuerta (no exige
           Down pendientes) y se sincronizan junto con la pila. */
        try { notifTempSincronizar(); } catch (e) { /* nunca rompe la sincronizacion */ }
    }

    /* Repinta la pila: contador, tarjetas y visibilidad.
       El orden por defecto es DESCENDENTE: la mas reciente va ARRIBA. */
    function notifPintar() {
        var panel = document.getElementById("rd-alerta");
        var lista = $("[data-rd-alerta-lista]");
        if (!panel || !lista) return;
        var cfg = cfgNotif();
        notifAplicarDuraciones();

        var pend = notifEstado.pendientes || [];
        if (!pend.length) {
            panel.hidden = true;
            lista.innerHTML = "";
            notifPintados = Object.create(null);
            /* v17.52: el botón masivo se oculta con el contador en 0. */
            var btnTodasVacio = panel.querySelector("[data-rd-alerta-todas]");
            if (btnTodasVacio) btnTodasVacio.hidden = true;
            return;
        }
        /* Mas reciente arriba: la que llega toma el primer lugar. */
        var orden = pend.slice().sort(function (a, b) {
            var ta = instanteDeBit(a.cuando), tb = instanteDeBit(b.cuando);
            if (ta !== tb) return cfg.orden === "ascendente" ? ta - tb : tb - ta;
            return cfg.orden === "ascendente"
                ? (a.itemId || 0) - (b.itemId || 0)
                : (b.itemId || 0) - (a.itemId || 0);
        });
        orden.forEach(function (n) {
            n.__nueva = !notifPintados[n.id];
            notifPintados[n.id] = true;
            /* v17.52: si la bomba volvió a cambiar DESPUÉS del Down, se anota
               en la tarjeta para que el operador sepa que la falla pudo
               resolverse; el Down sigue pendiente hasta su confirmación. */
            n.__posterior = notifPosteriorDe(n);
        });
        lista.innerHTML = orden.map(notifTarjetaHtml).join("");
        var cont = $("[data-rd-alerta-contador]");
        if (cont) {
            cont.textContent = "Down pendientes (" + orden.length + ")";
        }
        /* v17.52: botón «Marcar todas como vistas» con la cantidad. */
        var btnTodas = panel.querySelector("[data-rd-alerta-todas]");
        if (btnTodas) {
            btnTodas.hidden = false;
            var nTxt = panel.querySelector("[data-rd-alerta-todas-n]");
            if (nTxt) nTxt.textContent = String(orden.length);
        }
        /* La VISIBILIDAD no se decide aquí: la autoridad es
           `puedeMostrarNotificacionesOperativas()`. Se pinta el contenido y
           enseguida se aplica la visibilidad real (matriz + sin menú/modal). */
        sincronizarVisibilidadNotificaciones();
        if (!panel.hidden) notifAjustarTop();
    }

    /* Carga y pinta al arrancar (pendientes de la sesion anterior). */
    function notifIniciar() {
        notifCargar();
        notifAplicarDuraciones();
        notifPintar();
    }

    /* Accion del operador sobre UNA notificacion. `id` = id estable.
       Se anima la salida (200 ms) y despues se retira del DOM. */
    function notifConfirmar(id) {        var tarjeta = null;
        try {
            tarjeta = document.querySelector('[data-notif-id="'
                + String(id).replace(/"/g, '\\"') + '"]');
        } catch (e) { tarjeta = null; }
        if (!tarjeta) return notifCerrar(id);
        if (tarjeta.classList.contains("is-saliendo")) return true;

        /* Se marca como atendida YA (para que un refresco no la resucite),
           pero el repintado se hace cuando termina la animacion de salida. */
        notifEstado.pendientes = notifEstado.pendientes.filter(function (n) {
            return n.id !== id;
        });
        if (notifEstado.atendidas.indexOf(id) === -1) notifEstado.atendidas.push(id);
        notifGuardar();
        delete notifPintados[id];

        tarjeta.classList.add("is-saliendo");
        var msSalida = cfgNotif().animacionSalidaMs;
        setTimeout(function () {
            try { tarjeta.remove(); } catch (e) { /* ya retirada */ }
            notifPintar();
        }, msSalida + 30);
        return true;
    }

    /* ============================================================
       CONFIRMACIÓN MASIVA DE DOWN PENDIENTES (v17.52)
       ------------------------------------------------------------
       Una sola operación: toma los ids pendientes de ESE instante, los marca
       como atendidos, guarda una vez y repinta. NO simula clics individuales
       ni llama `notifConfirmar()` en un bucle. Una notificación que llegue
       durante la operación no está en la instantánea y permanece pendiente. */
    function notifConfirmarTodas() {
        notifAsegurarCargado();
        var ids = notifEstado.pendientes.map(function (n) { return n.id; });
        if (!ids.length) return 0;
        notifEstado.pendientes = [];
        ids.forEach(function (id) {
            if (notifEstado.atendidas.indexOf(id) === -1) notifEstado.atendidas.push(id);
            delete notifPintados[id];
        });
        if (notifEstado.atendidas.length > 500) {
            notifEstado.atendidas = notifEstado.atendidas.slice(-500);
        }
        notifGuardar();
        notifPintar();
        return ids.length;
    }

    /* ============================================================
       AVISOS INFORMATIVOS TEMPORALES (v17.52)
       ------------------------------------------------------------
       Los cambios que NO son Down (Operativo, Standby, En proceso, otros) se
       muestran como tarjetas flotantes breves que desaparecen solas. NO se
       anclan, NO incrementan el contador de Down, NO se guardan en
       localStorage y NO reaparecen al recargar. Conviven con la pila Down:
       el panel Down es persistente y estos avisos viven en un contenedor
       aparte para no superponerse ni alterar su estado minimizado. */
    var notifTemp = [];               // { id, html, timer, saliendo }

    function notifTempContenedor() {
        return document.getElementById("rd-alerta-temp");
    }

    /* Un aviso temporal solo se muestra si la vista está despejada. Usa la
       misma compuerta que la pila Down, pero SIN exigir que existan Down
       pendientes (esa era la limitación que se corrige en v17.52). */
    function puedeMostrarAvisosTemporales() {
        if (estado.modo !== "matriz") return false;
        if (!alertasActivas) return false;
        if (drawerEstaAbierto()) return false;
        if (hayModalAbierto()) return false;
        if (cierre.vencido) return false;
        var bloq = document.getElementById("rd-bloqueo");
        if (bloq && !bloq.hidden) return false;
        var cortina = document.getElementById("rd-cortina");
        if (cortina && !cortina.hidden) return false;
        var admin = document.getElementById("rd-admin-modal");
        if (admin && !admin.hidden) return false;
        return true;
    }

    /* Tarjeta HTML de un aviso temporal: mismo lenguaje visual que la tarjeta
       Down (bomba, tajo, línea, hora, transición, motivo, técnico) pero SIN
       botón Entendido y CON una barra de progreso de su duración. */
    function notifTempTarjetaHtml(n, duracionMs) {
        var clase = n.clase === "standby" ? "standby"
            : n.clase === "operativo" ? "operativo"
                : n.clase === "proceso" ? "proceso" : "otro";
        var estadoNuevo = etiquetaEstado(n.estado || "");
        var titulo = clase === "standby" ? "Bomba en Standby"
            : clase === "operativo" ? "Bomba operativa"
                : clase === "proceso" ? "Bomba en proceso"
                    : "Cambio de estado";
        var ubi = [];
        if (n.tajo) ubi.push(nombreTajo(n.tajo));
        if (n.linea) ubi.push(n.linea);
        var motivo = String(n.motivo || "").trim();
        var usuario = String(n.usuario || "").split("(")[0].trim();
        var trans = "";
        if (n.previo) {
            trans = '<span class="rd-alerta-prev">' + escapar(etiquetaEstado(n.previo))
                + '</span><span class="rd-alerta-arrow" aria-hidden="true">&rarr;</span>'
                + '<span>' + escapar(estadoNuevo) + '</span>';
        } else if (estadoNuevo) {
            trans = '<span class="rd-alerta-prev">Estado:</span> '
                + '<span>' + escapar(estadoNuevo) + '</span>';
        }
        return ''
            + '<article class="rd-alerta-caja rd-alerta-caja-temp"'
            + '         data-notif-temp-id="' + escapar(n.id) + '"'
            + '         data-estado="' + clase + '" role="group"'
            + '         aria-label="' + escapar(titulo + " " + n.bomba) + '">'
            + '  <button type="button" class="rd-alerta-cerrar" data-notif-temp-cerrar'
            + '          aria-label="Cerrar aviso"><i class="fas fa-times" aria-hidden="true"></i></button>'
            + '  <div class="rd-alerta-f1">'
            + '    <span class="rd-alerta-ico" aria-hidden="true">' + icoAlerta(clase) + '</span>'
            + '    <span class="rd-alerta-tit">' + escapar(titulo) + '</span>'
            + '    <span class="rd-alerta-hora">' + escapar(notifFechaCorta(n.cuando)) + '</span>'
            + '  </div>'
            + '  <p class="rd-alerta-eq">' + escapar(n.bomba) + '</p>'
            + (ubi.length ? '  <p class="rd-alerta-ubi">' + escapar(ubi.join(" · ")) + '</p>' : '')
            + (trans ? '  <div class="rd-alerta-det">' + trans + '</div>' : '')
            + (motivo ? '  <p class="rd-alerta-motivo">' + escapar(motivo) + '</p>' : '')
            + (usuario ? '  <div class="rd-alerta-f4"><span class="rd-alerta-meta">'
                + escapar(usuario) + '</span></div>' : '')
            + '  <span class="rd-alerta-progreso" style="animation-duration:'
            + Number(duracionMs) + 'ms" aria-hidden="true"></span>'
            + '</article>';
    }

    /* Pinta/actualiza el contenedor temporal de forma INCREMENTAL: solo añade
       las tarjetas nuevas y retira las cerradas. Rehacer todo el innerHTML
       reiniciaría la animación de la barra de progreso de las que ya están. */
    function notifTempPintar() {
        var cont = notifTempContenedor();
        if (!cont) return;
        var vivas = notifTemp.filter(function (t) { return !t.saliendo; });
        if (!vivas.length) { cont.innerHTML = ""; cont.hidden = true; return; }
        /* Retira nodos que ya no están en la lista. */
        var ids = Object.create(null);
        vivas.forEach(function (t) { ids[t.id] = true; });
        Array.prototype.slice.call(cont.children).forEach(function (nodo) {
            var id = nodo.getAttribute("data-notif-temp-id") || "";
            if (!ids[id]) nodo.remove();
        });
        /* Añade las que faltan, respetando el orden de llegada (antiguas
           arriba, nuevas abajo). No re-crea las existentes. */
        vivas.forEach(function (t) {
            if (cont.querySelector('[data-notif-temp-id="' + t.id.replace(/"/g, '\\"') + '"]')) return;
            var tmp = document.createElement("div");
            tmp.innerHTML = t.html;
            var nodo = tmp.firstElementChild;
            if (nodo) cont.appendChild(nodo);
        });
        cont.hidden = !puedeMostrarAvisosTemporales();
        if (!cont.hidden) notifTempAjustarTop();
    }

    /* Sincroniza visibilidad de los avisos temporales (sin borrarlos: si se
       ocultan por menú/modal, al reanudar siguen su temporizador vivo). */
    function notifTempSincronizar() {
        var cont = notifTempContenedor();
        if (!cont) return;
        var hay = notifTemp.some(function (t) { return !t.saliendo; });
        if (!hay) { cont.hidden = true; return; }
        var permitido = puedeMostrarAvisosTemporales();
        cont.hidden = !permitido;
        cont.classList.toggle("is-oculto", !permitido);
        if (permitido && typeof notifTempAjustarTop === "function") notifTempAjustarTop();
    }

    /* Retira un aviso temporal (por su id o por cierre del operador).
       Si la tarjeta está en el DOM, se anima su salida antes de quitarla. */
    function notifTempRetirar(id) {
        var idx = -1;
        for (var i = 0; i < notifTemp.length; i++) {
            if (notifTemp[i].id === id) { idx = i; break; }
        }
        if (idx === -1) return false;
        var t = notifTemp[idx];
        if (t.timer) { clearTimeout(t.timer); t.timer = 0; }
        notifTemp.splice(idx, 1);
        var nodo = null;
        try {
            nodo = document.querySelector(
                '[data-notif-temp-id="' + String(id).replace(/"/g, '\\"') + '"]');
        } catch (e) { nodo = null; }
        if (nodo && !nodo.classList.contains("is-saliendo")) {
            nodo.classList.add("is-saliendo");
            var ms = cfgNotif().animacionSalidaMs;
            setTimeout(function () {
                try { nodo.remove(); } catch (e) { /* ya retirada */ }
                notifTempPintar();
            }, ms + 30);
        } else {
            notifTempPintar();
        }
        return true;
    }

    /* Agrega un aviso informativo temporal. Desaparece solo tras la duración
       configurada. `n` es el shape de notificación ya normalizado.
       Una ráfaga de varios eventos se apila en la cola visual (con scroll
       interno del contenedor): no se descarta ninguno ni cubre la pantalla. */
    function notifTempAgregar(n) {
        if (!n || !n.id) return false;
        if (notifEsDown(n)) return false;            // Down va a la pila anclada
        if (notifYaAtendida(n.id)) return false;
        /* Un evento informativo recibido en OTRA vista no se muestra atrasado
           al volver (no es un pendiente): solo se avisa en el momento. */
        if (!puedeMostrarAvisosTemporales()) return false;
        if (notifTemp.some(function (t) { return t.id === n.id; })) return false;
        var cfg = cfgNotif();
        var reg = { id: n.id, html: notifTempTarjetaHtml(n, cfg.temporalesMs), timer: 0, saliendo: false };
        notifTemp.push(reg);
        notifTempPintar();
        reg.timer = setTimeout(function () { notifTempRetirar(reg.id); }, cfg.temporalesMs + 50);
        return true;
    }

    /* Delegación de clics de los avisos temporales (una sola vez). */
    function notifTempEnlazar() {
        var cont = notifTempContenedor();
        if (!cont || cont.__rdTemp) return;
        cont.__rdTemp = true;
        cont.addEventListener("click", function (ev) {
            var objetivo = ev.target;
            if (objetivo.closest && objetivo.closest("[data-notif-temp-cerrar]")) {
                ev.stopPropagation();
                var tarjeta = objetivo.closest("[data-notif-temp-id]");
                if (tarjeta) notifTempRetirar(tarjeta.getAttribute("data-notif-temp-id"));
            }
        });
    }

    /* Delegacion de clics de la pila (una sola vez). */
    function notifEnlazar() {
        var panel = document.getElementById("rd-alerta");
        if (!panel || panel.__rdNotif) return;
        panel.__rdNotif = true;

        panel.addEventListener("click", function (ev) {
            var objetivo = ev.target;
            var tarjeta = objetivo.closest ? objetivo.closest("[data-notif-id]") : null;

            /* v17.52: «Marcar todas como vistas» — confirmación masiva en una
               sola operación (sin simular clics individuales). */
            if (objetivo.closest && objetivo.closest("[data-rd-alerta-todas]")) {
                ev.stopPropagation();
                notifConfirmarTodas();
                return;
            }
            /* X: cierra solo esa notificacion. */
            if (objetivo.closest && objetivo.closest("[data-notif-cerrar]")) {
                ev.stopPropagation();
                if (tarjeta) notifConfirmar(tarjeta.getAttribute("data-notif-id"));
                return;
            }
            /* «Entendido»: cierra solo esa notificacion. */
            if (objetivo.closest && objetivo.closest("[data-notif-entendido]")) {
                ev.stopPropagation();
                if (tarjeta) notifConfirmar(tarjeta.getAttribute("data-notif-id"));
                return;
            }
            /* Tocar el cuerpo enfoca la bomba, SIN cerrar la notificacion. */
            if (tarjeta) {
                var cod = tarjeta.querySelector(".rd-alerta-eq");
                var texto = cod ? String(cod.textContent || "").replace(/^Bomba\s+/i, "") : "";
                if (texto && typeof abrirModal === "function") abrirModal(texto);
            }
        });

        /* Minimizar: conserva visible el contador. NO cierra ni confirma. */
        var btnMin = panel.querySelector("[data-rd-alerta-min]");
        if (btnMin) {
            btnMin.addEventListener("click", function (ev) {
                ev.preventDefault();
                var min = !panel.classList.contains("is-min");
                panel.classList.toggle("is-min", min);
                btnMin.setAttribute("aria-expanded", min ? "false" : "true");
                btnMin.setAttribute("aria-label",
                    min ? "Maximizar notificaciones" : "Minimizar notificaciones");
                var ico = btnMin.querySelector("i");
                if (ico) {
                    ico.className = min ? "fas fa-chevron-down" : "fas fa-chevron-up";
                }
                notifAjustarTop();
            });
        }

        /* Reajuste del panel al redimensionar o girar la tablet. */
        if (!window.__rdNotifResize) {
            window.__rdNotifResize = true;
            window.addEventListener("resize", notifAjustarTop);
            window.addEventListener("orientationchange", function () {
                setTimeout(notifAjustarTop, 260);
            });
            /* La cabecera del monitoreo cambia de alto al cargar y al filtrar:
               el panel debe seguir quedando justo debajo. */
            try {
                var cab = document.querySelector(".rd-matriz-head");
                if (cab && typeof ResizeObserver === "function") {
                    new ResizeObserver(notifAjustarTop).observe(cab);
                }
            } catch (e) { /* sin ResizeObserver queda el ajuste por resize */ }
        }
    }

    /* Eventos nuevos no avisados, del más antiguo al más nuevo.
       La deduplicación es EXCLUSIVAMENTE por `Id` de SharePoint: no existe
       ninguna llave por `BOMBA` + fecha, así que varios cambios de la misma
       bomba en el mismo día entran todos. `idsVistosBitacora` (el `Set`) es la
       autoridad: si un `Id` ya se procesó, no vuelve a entrar, y si es nuevo
       entra aunque su número sea MENOR que otro ya visto (dos técnicos
       escribiendo a la vez pueden indexarse 72 → 71). */
    function nuevosSinAvisar() {
        var pendientes = [];
        bitEventos.forEach(function (e) {
            var id = Number(e.itemId) || 0;
            if (!id) return;                          // reflejo local sin Id aún
            var procesado = idsNotificados[id]
                || (idsVistosBitacora && typeof idsVistosBitacora.has === "function"
                    && idsVistosBitacora.has(id));
            if (procesado) return;
            /* Los creados en esta misma pestaña no se auto-avisan. */
            if (idsPropiosPestana && typeof idsPropiosPestana.has === "function"
                && idsPropiosPestana.has(id)) {
                idsNotificados[id] = true;
                if (idsVistosBitacora && typeof idsVistosBitacora.add === "function") {
                    idsVistosBitacora.add(id);
                }
                return;
            }
            pendientes.push(e);
        });
        return pendientes;
    }

    /* Compara con la lectura anterior y decide si hay que avisar.
       AGRUPACIÓN ANTI-RÁFAGA: un solo sonido y una sola tarjeta por lote,
       aunque lleguen N eventos en el mismo refresco (dos técnicos a la misma
       hora, o la sincronización masiva de la cola offline). */
    function evaluarAlertasBitacora() {
        var maxId = 0;
        bitEventos.forEach(function (e) {
            var id = Number(e.itemId) || 0;
            if (id > maxId) maxId = id;
        });

        /* Primera lectura: solo se memoriza. Abrir la vista nunca alerta. */
        if (ultimoIdNotificado === null) {
            ultimoIdNotificado = maxId;
            bitEventos.forEach(function (e) {
                var id = Number(e.itemId) || 0;
                if (!id) return;
                idsNotificados[id] = true;
                if (idsVistosBitacora && typeof idsVistosBitacora.add === "function") {
                    idsVistosBitacora.add(id);
                }
            });
            return;
        }

        var nuevos = nuevosSinAvisar();
        if (!nuevos.length) {
            if (maxId > ultimoIdNotificado) ultimoIdNotificado = maxId;
            return;
        }

        /* El lote se marca como procesado de una vez: si el pintado siguiente
           llega antes de que termine el aviso, no se repite el sonido. */
        nuevos.forEach(function (e) {
            var id = Number(e.itemId) || 0;
            idsNotificados[id] = true;
            if (idsVistosBitacora && typeof idsVistosBitacora.add === "function") {
                idsVistosBitacora.add(id);
            }
        });
        if (maxId > ultimoIdNotificado) ultimoIdNotificado = maxId;

        nuevos.sort(function (a, b) {
            var ta = instanteDeBit(a.cuando);
            var tb = instanteDeBit(b.cuando);
            if (ta !== tb) return ta - tb;
            return (Number(a.itemId) || 0) - (Number(b.itemId) || 0);
        });

        /* El más crítico manda en el título, el color y el sonido. */
        var critico = nuevos[nuevos.length - 1];
        nuevos.forEach(function (e) {
            if ((PESO_ESTADO[e.clase] || 0) >= (PESO_ESTADO[critico.clase] || 0)) critico = e;
        });

        /* BLINDAJE: el aviso es accesorio. Si formatear la causa de un
           `Operativo` (sin motivo, sin técnico) lanzara una excepción, esa
           excepción subía al `.catch` de `refrescarBitacora` y BORRABA el feed
           —el síntoma exacto de «se bloquea al pasar a Operativo»—. Aquí se
           contiene: el historial y la matriz ya están pintados. */
        try {
            /* v17.52 — CLASIFICACIÓN:
                 · DOWN  → pila PERSISTENTE anclada (exige confirmación).
                 · resto → aviso INFORMATIVO temporal (5 s, sin guardar).
               Solo Reporte Base Monitoreo es dueño de estos avisos: el sonido
               y las alertas visuales exigen la vista despejada. Si el evento
               llega en otra vista, el Down se guarda pendiente (para verlo al
               volver) y el informativo se registra en la bitácora pero NO se
               muestra atrasado. */
            var enMatriz = estado.modo === "matriz";
            if (puedeSonarAlertaOperativa()) sonarAlerta(critico.clase);
            notifAsegurarCargado();
            var downNuevos = 0;
            var infoNuevos = [];
            nuevos.forEach(function (e) {
                if (notifEsDown(e)) {
                    if (notifAgregar(e)) downNuevos++;
                } else {
                    infoNuevos.push(e);
                }
            });
            /* Avisos informativos: solo se muestran en el momento si la vista
               está despejada. Nunca se guardan ni se reproducen al volver. */
            if (enMatriz) {
                if (downNuevos > 0 || (notifEstado.pendientes || []).length) notifPintar();
                infoNuevos.forEach(function (e) { notifTempAgregar(notifDeEvento(e)); });
            }
            sincronizarVisibilidadNotificaciones();
        } catch (error) {
            console.warn("[Registro diario] Aviso de cambio no mostrado: "
                + ((error && error.message) || error));
        }
    }

    /* Línea de la bomba para el aviso, tolerante a que el tajo no exista. */
    function lineaDeBombaPop(tajo, codigo) {
        if (!tajo || !codigo) return "";
        try {
            var info = buscarBombaDeTajo(tajo, codigo);
            return info && info.lineas && info.lineas.length ? info.lineas[0] : "";
        } catch (e) { return ""; }
    }

    /* Marca un `Id` como propio para que no se auto-alerte. Se llama tras un
       guardado correcto desde esta pestaña. */
    function marcarIdPropio(id) {
        var n = Number(id) || 0;
        if (!n) return;
        idsNotificados[n] = true;
        /* Se recuerda que este `Id` lo creó ESTA pestaña: así el aviso
           SweetAlert solo suena para cambios ajenos. El `Set` es de sesión
           (nunca `localStorage`), porque en la tablet que reporta la
           confirmación ya la da el propio formulario. */
        if (idsPropiosPestana && typeof idsPropiosPestana.add === "function") {
            idsPropiosPestana.add(n);
        }
        if (ultimoIdNotificado === null || n > ultimoIdNotificado) {
            ultimoIdNotificado = n;
        }
    }

    /* Enlaza el botón de sonido, el cierre del aviso y el desbloqueo de audio
       en el primer gesto. */
    function enlazarAlertas() {
        var btnSon = document.getElementById("rd-ajuste-sonido");
        if (btnSon && !btnSon.__rdSonido) {
            btnSon.__rdSonido = true;
            btnSon.addEventListener("click", function (ev) {
                ev.preventDefault();
                alternarSonido();
            });
        }

        var btnAle = document.getElementById("rd-ajuste-alertas");
        if (btnAle && !btnAle.__rdAlertas) {
            btnAle.__rdAlertas = true;
            btnAle.addEventListener("click", function (ev) {
                ev.preventDefault();
                alternarAlertas();
            });
        }

        /* Pila de notificaciones persistentes (Etapa 4). */
        notifEnlazar();
        /* v17.52: avisos informativos temporales (cierre con la X). */
        notifTempEnlazar();

        /* Desbloqueo del hardware de audio. En tablets con Edge/Chrome el
           contexto nace `suspended` y solo se activa con un gesto REAL:
           `pointerdown` cubre ratón y lápiz, `touchstart` cubre el dedo en
           Android/iPad y `keydown` cubre teclado. Se registran los tres y SIN
           `once`, porque el navegador puede suspender el contexto otra vez al
           cambiar de pestaña o al volver de segundo plano; volver a llamar a
           `desbloquearAudio()` es barato e idempotente. */
        if (!window.__rdAudioGesto) {
            window.__rdAudioGesto = true;
            var desbloquear = function () { desbloquearAudio(); };
            var opcionesGesto = { capture: true, passive: true };
            document.addEventListener("pointerdown", desbloquear, opcionesGesto);
            document.addEventListener("touchstart", desbloquear, opcionesGesto);
            document.addEventListener("keydown", desbloquear, opcionesGesto);
        }
    }

    /* Refleja el filtro activo en los chips y muestra/oculta el chip de bomba. */
    function sincronizarChipsBit() {
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-rd-bit-filtro]"),
            function (ch) {
                var f = String(ch.getAttribute("data-rd-bit-filtro") || "");
                ch.classList.toggle("is-activo", f === bitFiltro);
            });
        var chipBomba = $("[data-rd-bit-bomba]");
        if (chipBomba) {
            chipBomba.hidden = !bitBomba;
            var txt = $("[data-rd-bit-bomba-txt]");
            if (txt) txt.textContent = bitBomba ? "Bomba " + bitBomba : "";
        }
        /* El panel entero se marca cuando hay un filtro por bomba: así se
           distingue «estoy viendo una sola bomba» de «no hay más eventos». */
        var panel = $("[data-rd-bitacora]");
        if (panel) panel.classList.toggle("is-filtrado", !!bitBomba);
    }

    /* Resalta la celda de una bomba en la matriz. El resaltado se mantiene
       mientras esté abierta la tarjeta de detalle y se retira al cerrarla. */
    function resaltarCeldaMatriz(codigo) {
        var cod = String(codigo || "");
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-rd-matriz-celda].is-flash"),
            function (c) { c.classList.remove("is-flash"); });
        if (!cod) return;
        var celda = document.querySelector(
            '[data-rd-matriz-celda="' + cod.replace(/"/g, '\\"') + '"]');
        if (!celda) return;
        celda.classList.add("is-flash");
        try {
            if (celda.scrollIntoView) celda.scrollIntoView({ block: "nearest", inline: "nearest" });
        } catch (e) { /* navegadores antiguos: sin desplazamiento */ }
        setTimeout(function () { celda.classList.remove("is-flash"); }, 4000);
    }

    function quitarResaltadoMatriz() {
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-rd-matriz-celda].is-flash"),
            function (c) { c.classList.remove("is-flash"); });
    }

    /* Últimos `n` cambios de una bomba, del más reciente al más antiguo. Se
       lee del feed ya cargado para no disparar ninguna petición al abrir el
       detalle de una celda. */
    function historialBomba(codigo, n) {
        var cod = String(codigo || "");
        var limite = Number(n) || 5;
        /* CON FECHA HISTÓRICA el popover muestra los eventos del DÍA OPERATIVO
           (06:00 → 05:59 del día siguiente), no los últimos del feed en vivo:
           si no, al abrir ayer se listaban cambios de hoy. */
        var fuente = esFechaHistorica(fechaCorteActiva() || matrizFilFecha)
            ? (histCache.eventos || [])
            : bitEventos;
        var propios = fuente.filter(function (e) { return e.bomba === cod; });
        return propios.slice(-limite).reverse();
    }

    /* Enlaza la bitácora con la matriz: al tocar un evento se resalta su celda
       y se abre su tarjeta de detalle; dentro de la tarjeta se puede filtrar
       la bitácora por esa bomba. */
    function enlazarBitacora() {
        Array.prototype.forEach.call(
            document.querySelectorAll("[data-rd-bit-filtro]"),
            function (ch) {
                if (ch.__rdBit) return;
                ch.__rdBit = true;
                ch.addEventListener("click", function () {
                    var f = String(ch.getAttribute("data-rd-bit-filtro") || "");
                    bitFiltro = (bitFiltro === f) ? "" : f;
                    pintarFeedBitacora();
                });
            });

        var chipBomba = $("[data-rd-bit-bomba]");
        if (chipBomba && !chipBomba.__rdBit) {
            chipBomba.__rdBit = true;
            chipBomba.addEventListener("click", function () {
                bitBomba = "";
                pintarFeedBitacora();
            });
        }

        var feed = $("[data-rd-bit-feed]");
        if (feed && !feed.__rdBit) {
            feed.__rdBit = true;
            feed.addEventListener("click", function (ev) {
                var boton = ev.target.closest
                    ? ev.target.closest("[data-bit-bomba]") : null;
                if (!boton) return;
                var cod = boton.getAttribute("data-bit-bomba");
                var tajo = boton.getAttribute("data-bit-tajo");
                resaltarCeldaMatriz(cod);
                var info = tajo ? buscarBombaDeTajo(tajo, cod) : null;
                var linea = info && info.lineas && info.lineas.length
                    ? info.lineas[0] : "";
                abrirPopMatriz(cod, tajo, linea);
            });
        }
    }

    /* Punto ÚNICO de repintado tras un cambio de datos. Antes cada guardado
       llamaba a `pintarDiagrama()` directamente, lo que en modo matriz
       des-ocultaba el diagrama y dejaba la tarjeta con el color viejo.
       Ahora se decide según `estado.modo`: la matriz repinta sus celdas y sus
       KPIs; los modos de captura repintan el diagrama como siempre. */
    function repintarVistaActiva() {
        if (estado.modo === "matriz") {
            pintarMatriz();
            refrescarBitacora();
            return;
        }
        pintarDiagrama();
        pintarResumenVivo();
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

        /* MOTIVO del modal de estado: solo los códigos válidos para el estado
           elegido. El selector se repuebla cada vez que el técnico cambia de
           estado, así un Standby nunca ofrece códigos de Down y viceversa.
           La construcción del HTML vive en `opcionesMotivoHtml()` para que el
           refresco en vivo y este primer pintado no diverjan. */
        var opciones = opcionesMotivoHtml;

        var claseVigente = nVigente === "operativo" ? "is-operativo"
            : nVigente === "standby" ? "is-standby"
                : nVigente === "down" ? "is-down" : "";

        /* Estado que el modal trae seleccionado al abrir: el vigente de la
           bomba. Se usa para poblar el motivo ANTES del primer pintado; si no
           se hiciera, el desplegable llegaría vacío y `pintarSeleccion()` lo
           repoblaría un instante después, con un parpadeo visible. */
        var sel0 = nVigente === "down" ? "Down"
            : nVigente === "standby" ? "Standby"
                : nVigente === "operativo" ? "Operativo" : "";

        modal.innerHTML = ''
            + '<div class="rd-modal-caja rd-modal-caja-estado" role="document">'
            + '  <div class="rd-modal-head">'
            + '    <div class="rd-modal-head-txt">'
            + '      <h2 class="rd-modal-titulo">Bomba ' + escapar(b.codigo)
            + htmlEtiquetaMotor(b.codigo) + '</h2>'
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
            + bloqueoComisionamientoHtml(b, "estado")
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
            + '      <span class="rd-etq" data-rd-motivo-etq>Motivo</span>'
            + '      <select class="rd-select" data-rd-motivo>' + opciones(sel0, "") + "</select>"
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
            + (puedeGestionarMontajeAhora()
                ? '<button type="button" class="rd-btn rd-btn-secundario" data-rd-gestionar-movimiento>'
                    + '<i class="fas fa-exchange-alt" aria-hidden="true"></i> Gestionar movimiento</button>'
                : "")
            + (puedeReportar
                ? '<button type="button" class="rd-btn rd-btn-primario" data-rd-enviar-estado>'
                    + '<i class="fas fa-paper-plane" aria-hidden="true"></i> Enviar estado</button>'
                : "")
            + '  </div>'
            + "</div>";

        modal.hidden = false;
        modal.removeAttribute("aria-hidden");
        cerrarDrawerSiAbierto();
        document.body.classList.add("rd-modal-abierto");
        sincronizarCapas();

        var sel = { estado: sel0 };

        /* Repuebla el selector de motivo según el estado elegido. Al cambiar
           de estado se LIMPIA la selección anterior: un código de Down no vale
           para Standby y dejarlo seleccionado guardaría un motivo inválido. */
        function repoblarMotivos(conservar) {
            var el = modal.querySelector("[data-rd-motivo]");
            if (!el) return;
            var actual = conservar ? String(el.value || "") : "";
            el.innerHTML = opciones(sel.estado, actual);
            if (!conservar) el.value = "";
        }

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
                ? "Motivo Down · obligatorio" : "Motivo de Standby · obligatorio";
            /* Al cambiar de estado se limpia el error: el aviso pertenece al
               intento anterior, no al estado recién elegido. */
            limpiarMotivoObligatorio(modal);
        }
        pintarSeleccion();
        repoblarMotivos(false);

        modal.addEventListener("click", function (ev) {
            var op = ev.target.closest("[data-rd-estado-opcion]");
            if (op) {
                var antes = sel.estado;
                sel.estado = op.getAttribute("data-rd-estado-opcion");
                pintarSeleccion();
                /* Solo se limpia el motivo si el estado realmente cambió: un
                   toque en el estado ya elegido no debe borrar la selección. */
                if (antes !== sel.estado) repoblarMotivos(false);
                return;
            }
            if (ev.target.closest("[data-rd-cerrar]")) { cerrarModalEstado(); return; }
            /* v17.57 · Enlace secundario a «Reportar movimiento» con el equipo
               preseleccionado. NO ejecuta nada: sólo navega. */
            if (ev.target.closest("[data-rd-gestionar-movimiento]")) {
                irAGestionarMovimiento(b);
                return;
            }
            if (ev.target.closest("[data-rd-enviar-estado]")) {
                /* BLOQUEO POR COMISIONAMIENTO (v15.98). Se revalida AQUÍ, en
                   el único camino al POST, y no solo al pintar el aviso: si
                   los permisos cambiaron con el modal abierto, o si la bomba
                   pasó a `en proceso` entre medias, no se escribe. */
                var com = comisionamientoDe(b);
                if (com.pendiente && !puedeComisionarAhora()) {
                    mostrarToast("No tienes permiso para cambiar el estado de una "
                        + "bomba pendiente de comisionamiento. Solicita la "
                        + "intervención de un supervisor autorizado.", "error");
                    return;
                }
                if (com.pendiente) {
                    /* Con permiso: confirmación explícita + observación
                       obligatoria del comisionamiento. */
                    confirmarComisionamiento(b, com.estadoEstacion, function (obs) {
                        enviarEstadoDesdeModal(modal, b, sel, obs);
                    });
                    return;
                }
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

    /* ---------- MONTAJE / DESMONTAJE (v16.31) ----------
       Acciones exclusivas del modo cambio de estado. Con el permiso
       `PuedeGestionarMontajeYDesmontaje` se ofrece el selector de acciones
       (Cambiar estado / Reemplazar bomba / Desmontar bomba). Sin permiso se
       conserva EXACTAMENTE el flujo actual: abre directo el formulario de
       estado. La autoridad real sigue siendo SharePoint. */
    function moduloMontajeActivoAhora() {
        var cfg = (window.CONFIG || {});
        var m = cfg.montaje || (cfg.sharePoint && cfg.sharePoint.montaje) || {};
        return m.activo === true && m.migracionCompletada === true;
    }

    function puedeGestionarMontajeAhora() {
        /* El permiso persistido habilita el menu y las vistas previas. La
           escritura real sigue apagada por `moduloMontajeActivoAhora()` en
           PanelMontaje.ejecutar() mientras falte migracion/activacion. */
        return permisos.cargado === true && !permisos.soloVista
            && permisos.puedeGestionarMontajeYDesmontaje === true
            && permisos.escrituraGlobal !== false && tajoPermitido(estado.tajo);
    }

    /* v17.57 · Enlace secundario «Gestionar movimiento».
       Abre Reportar-Movimiento.aspx con la bomba preseleccionada y conserva
       el retorno al tajo/vista. No ejecuta NINGUNA acción: la vista revalida
       equipo y permisos y pide confirmación explícita. */
    function irAGestionarMovimiento(b) {
        if (!b || !b.codigo) return;
        if (!puedeGestionarMontajeAhora()) {
            mostrarToast("Tu rol no tiene permiso para gestionar movimientos.", "error");
            return;
        }
        var tajo = String(estado.tajo || "").trim();
        var url = "Reportar-Movimiento.aspx?bomba=" + encodeURIComponent(b.codigo)
            + (tajo ? "&tajo=" + encodeURIComponent(tajo) : "")
            + "&retorno=" + encodeURIComponent("Registro-Diario.aspx?modo=estado"
                + (tajo ? "&tajo=" + encodeURIComponent(tajo) : ""));
        cerrarModalEstado();
        window.location.href = url;
    }

    function abrirAccionesMontaje(b) {
        var modal = $("[data-rd-modal]");
        if (!modal) return;
        modal.innerHTML = ''
            + '<div class="rd-modal-caja rd-modal-caja-estado rd-montaje-acciones-modal" role="document">'
            + '  <div class="rd-modal-head">'
            + '    <div class="rd-modal-head-txt">'
            + '      <h2 class="rd-modal-titulo">Bomba ' + escapar(b.codigo) + '</h2>'
            + '      <p class="rd-modal-meta">' + escapar(nombreTajo(estado.tajo))
            + (b.lineas && b.lineas.length ? " · " + escapar(b.lineas.join(" / ")) : "")
            + (nivelTexto(b.nivel, "") ? " · " + escapar(nivelTexto(b.nivel, "")) : "")
            + (function () {
                var rp = resolverPosicionEstacion(b);
                if (rp && rp.ok) {
                    var cl = clavePosicionDeFilaEstacion(rp.fila);
                    return " · " + escapar(cl + (rp.migrada ? "" : " (sin migrar)"));
                }
                return " · " + escapar((rp && rp.motivo) || "Posición sin verificar");
            })()
            + "</p>"
            + "    </div>"
            + '    <button type="button" class="rd-modal-cerrar" data-rd-cerrar aria-label="Cerrar">'
            + '<i class="fas fa-times" aria-hidden="true"></i></button>'
            + "  </div>"
            + '  <div class="rd-modal-cuerpo">'
            + '   <div class="rd-montaje-acciones">'
            + '    <button type="button" class="rd-montaje-accion" data-rd-accion="estado">'
            + '      <i class="fas fa-exchange-alt" aria-hidden="true"></i><span>Cambiar estado</span></button>'
            + '    <button type="button" class="rd-montaje-accion" data-rd-accion="reemplazo">'
            + '      <i class="fas fa-sync-alt" aria-hidden="true"></i><span>Reemplazar bomba</span></button>'
            + '    <button type="button" class="rd-montaje-accion" data-rd-accion="desmontaje">'
            + '      <i class="fas fa-minus-circle" aria-hidden="true"></i><span>Desmontar bomba</span></button>'
            + "   </div>"
            + "  </div>"
            + '  <div class="rd-modal-pie">'
            + '    <button type="button" class="rd-btn rd-btn-secundario" data-rd-cerrar>Cancelar</button>'
            + "  </div>"
            + "</div>";
        modal.hidden = false;
        modal.removeAttribute("aria-hidden");
        cerrarDrawerSiAbierto();
        document.body.classList.add("rd-modal-abierto");
        sincronizarCapas();
        if (!modal.__rdAcciones) {
            modal.__rdAcciones = true;
            modal.addEventListener("click", function (ev) {
                if (ev.target === modal) { cerrarModalEstado(); return; }
                if (ev.target.closest("[data-rd-cerrar]")) { cerrarModalEstado(); return; }
                var acc = ev.target.closest("[data-rd-accion]");
                if (!acc) return;
                var tipo = acc.getAttribute("data-rd-accion");
                var codigo = modal.__bombaAcciones;
                var b2 = null;
                for (var i = 0; i < estado.bombas.length; i++) {
                    if (estado.bombas[i].codigo === codigo) { b2 = estado.bombas[i]; break; }
                }
                if (!b2) return;
                if (tipo === "estado") { modal.innerHTML = ""; abrirModalEstado(b2); return; }
                if (!puedeGestionarMontajeAhora()) {
                    mostrarToast("Tu rol no tiene permiso para gestionar montaje y desmontaje.", "error");
                    cerrarModalEstado(); return;
                }
                if (!window.PanelMontaje || typeof window.PanelMontaje.abrir !== "function") {
                    mostrarToast("El módulo de montaje no está cargado.", "error"); return;
                }
                if (ev.stopPropagation) ev.stopPropagation();
                var posReal = resolverPosicionEstacion(b2);
                window.PanelMontaje.abrir({
                    modo: tipo, bomba: b2,
                    posicion: posReal && posReal.ok ? Object.assign(posicionActualDeFila(posReal.fila), {
                        id: posReal.fila.Id, titulo: posReal.fila.Title,
                        _fila: posReal.fila
                    }) : null,
                    contextoPosicion: posReal && !posReal.ok ? posReal : null,
                    tajoActual: estado.tajo
                });
            });
        }
        modal.__bombaAcciones = b.codigo;
    }

    function abrirMontajeVacantePorClave(clavePosicion) {
        if (!clavePosicion) return;
        var fila = estacionesBombeoFilas().filter(function (f) {
            return clavePosicionDeFilaEstacion(f) === clavePosicion;
        })[0];
        if (!fila) {
            mostrarToast("No se encontró la posición " + clavePosicion + " en BomEstaciones.", "error");
            return;
        }
        if (!filaEstacionMigrada(fila)) {
            mostrarToast("Posición no migrada: no se habilitan movimientos sobre ella.", "error");
            return;
        }
        if (String(fila.BombaInstalada || "").trim()) {
            mostrarToast("La posición ya tiene una bomba instalada. Actualiza la vista.", "error");
            return;
        }
        if (!puedeGestionarMontajeAhora()) {
            mostrarToast("Tu rol no tiene permiso para gestionar montaje y desmontaje.", "error");
            return;
        }
        if (!window.PanelMontaje || typeof window.PanelMontaje.abrir !== "function") {
            mostrarToast("El módulo de montaje no está cargado.", "error"); return;
        }
        var pos = Object.assign(posicionActualDeFila(fila), {
            id: fila.Id, titulo: fila.Title,
            nombre: fila.Nombre || "", lineaId: fila.LineaId || "",
            nivel: fila.Nivel == null ? "" : String(fila.Nivel),
            _fila: fila
        });
        window.PanelMontaje.abrir({ modo: "montaje", posicion: pos });
    }

    function abrirMontajeEnVacante() {
        if (!puedeGestionarMontajeAhora() || !moduloMontajeActivoAhora()) return;
        var api = window.SPApi;
        var repo = api && api.montajeRepo;
        if (!repo || !window.PanelMontaje) {
            mostrarToast("El módulo de montaje no está disponible.", "error"); return;
        }
        repo.listarPosiciones().then(function (pos) {
            var vacantes = (pos || []).filter(function (p) { return !String(p.bombaInstalada || "").trim(); });
            var modal = $("[data-rd-modal]");
            if (!modal) return;
            modal.innerHTML = ''
                + '<div class="rd-modal-caja rd-modal-caja-estado rd-montaje-acciones-modal" role="document">'
                + '  <div class="rd-modal-head"><div class="rd-modal-head-txt">'
                + '    <h2 class="rd-modal-titulo">Montar bomba en posición vacante</h2>'
                + '    <p class="rd-modal-meta">Selecciona la posición destino</p></div>'
                + '    <button type="button" class="rd-modal-cerrar" data-rd-cerrar aria-label="Cerrar">'
                + '<i class="fas fa-times" aria-hidden="true"></i></button></div>'
                + '  <div class="rd-modal-cuerpo">'
                + '   <div class="rd-montaje-acciones">'
                + (vacantes.length ? vacantes.map(function (p) {
                    return '<button type="button" class="rd-montaje-accion" data-rd-vacante="'
                        + escapar(p.clavePosicion || ("POS-" + p.titulo)) + '">'
                        + '<i class="fas fa-plus-circle" aria-hidden="true"></i>'
                        + "<span>" + escapar(p.clavePosicion || p.titulo)
                        + (p.tajo ? " · " + escapar(p.tajo) : "")
                        + (p.lineaId ? " · " + escapar(p.lineaId) : "") + "</span></button>";
                }).join("") : '<div class="rd-montaje-vacio">No hay posiciones vacantes registradas.</div>')
                + "   </div>"
                + "  </div>"
                + '  <div class="rd-modal-pie"><button type="button" class="rd-btn rd-btn-secundario" data-rd-cerrar>Cancelar</button></div>'
                + "</div>";
            modal.hidden = false;
            modal.removeAttribute("aria-hidden");
            cerrarDrawerSiAbierto();
            document.body.classList.add("rd-modal-abierto");
            sincronizarCapas();
            modal.__vacantes = vacantes;
            if (!modal.__rdVacantes) {
                modal.__rdVacantes = true;
                modal.addEventListener("click", function (ev) {
                    if (ev.target === modal) { cerrarModalEstado(); return; }
                    if (ev.target.closest("[data-rd-cerrar]")) { cerrarModalEstado(); return; }
                    var btn = ev.target.closest("[data-rd-vacante]");
                    if (!btn) return;
                    var clave = btn.getAttribute("data-rd-vacante");
                    var p = (modal.__vacantes || []).filter(function (x) {
                        return (x.clavePosicion || ("POS-" + x.titulo)) === clave;
                    })[0];
                    if (!p) return;
                    if (!puedeGestionarMontajeAhora()) {
                        mostrarToast("Tu rol no tiene permiso para gestionar montaje y desmontaje.", "error");
                        cerrarModalEstado(); return;
                    }
                    window.PanelMontaje.abrir({ modo: "montaje", posicion: p });
                });
            }
        }).catch(function (err) {
            mostrarToast("No se pudieron leer las posiciones: " + ((err && err.message) || err), "error");
        });
    }

    function reflejarMontajeAcciones() {
        var accionesVac = $("[data-rd-montaje-acciones]");
        if (!accionesVac) return;
        accionesVac.hidden = !(estado.modo === "estado" && puedeGestionarMontajeAhora()
            && moduloMontajeActivoAhora());
    }

    function cerrarModalEstado() {
        var modal = $("[data-rd-modal]");
        if (!modal) return;
        /* El aviso de comisionamiento registra un listener de Escape en
           `document`; si no se retira queda vivo y cerraría modales futuros. */
        if (modal.__rdEscBloqueo) {
            document.removeEventListener("keydown", modal.__rdEscBloqueo);
            modal.__rdEscBloqueo = null;
        }
        modal.__rdBloqueoComision = false;
        modal.hidden = true;
        modal.setAttribute("aria-hidden", "true");
        modal.innerHTML = "";
        modal.__rdCerrarEstado = null;
        document.body.classList.remove("rd-modal-abierto");
        sincronizarCapas();
    }

    /* Confirmación + escritura (o encolado) de un evento de estado. */
    /* ---------- Motivo obligatorio (Standby / Down) ----------
       Marca visualmente el selector y su etiqueta cuando falta el motivo. Es
       solo presentación: la decisión de bloquear el envío vive en
       `enviarEstadoDesdeModal`, que es el único camino al POST. */
    function marcarMotivoObligatorio(modal, estadoElegido) {
        var caja = modal.querySelector("[data-rd-motivo-caja]");
        var etq = modal.querySelector("[data-rd-motivo-etq]");
        var sel = modal.querySelector("[data-rd-motivo]");
        if (caja) caja.classList.add("is-error");
        if (etq) {
            etq.textContent = (estadoElegido === "Down" ? "Motivo Down" : "Motivo de Standby")
                + " · obligatorio";
            etq.classList.add("is-error");
        }
        if (sel) {
            sel.setAttribute("aria-invalid", "true");
            sel.classList.add("is-error");
        }
    }

    function limpiarMotivoObligatorio(modal) {
        var caja = modal.querySelector("[data-rd-motivo-caja]");
        var etq = modal.querySelector("[data-rd-motivo-etq]");
        var sel = modal.querySelector("[data-rd-motivo]");
        if (caja) caja.classList.remove("is-error");
        if (etq) etq.classList.remove("is-error");
        if (sel) {
            sel.removeAttribute("aria-invalid");
            sel.classList.remove("is-error");
        }
    }

    /* Confirmación específica del COMISIONAMIENTO.
       Pide una observación (obligatoria) y avisa de la consecuencia: al
       guardar, la bomba deja de estar bloqueada para captura de horas.
       Solo se llega aquí con el permiso efectivo ya comprobado. */
    function confirmarComisionamiento(b, estadoEstacion, alConfirmar) {
        var api = window.SPApi;
        var obsPrevia = "";
        var campo = document.querySelector("[data-rd-comentario]");
        if (campo) obsPrevia = String(campo.value || "").trim();

        if (!(window.Confirmar && typeof window.Confirmar.pedir === "function")) {
            /* Sin el componente de confirmación no se inventa un flujo
               silencioso: se usa el confirm nativo y se exige observación. */
            var txt = "Bomba " + b.codigo + " · " + nombreTajo(estado.tajo)
                + "\n\nEsta bomba está pendiente de comisionamiento "
                + "(BomEstaciones.Estado = " + (estadoEstacion || "en proceso") + ").\n"
                + "Al confirmar se HABILITARÁ la captura de horas.\n\n"
                + "Observación del comisionamiento: " + (obsPrevia || "(sin observación)");
            if (!window.confirm(txt)) return;
            alConfirmar(obsPrevia);
            return;
        }

        window.Confirmar.pedir({
            titulo: "Habilitar bomba para captura de horas",
            texto: "La bomba <b>" + escapar(b.codigo) + "</b> está pendiente de "
                + "comisionamiento (<code>" + escapar(estadoEstacion || "en proceso")
                + "</code>).<br><br>Al guardar el estado se <b>habilitará la captura "
                + "de horas</b> para esta bomba y quedará registrado tu usuario y la "
                + "fecha de habilitación.<br><br>"
                + (obsPrevia
                    ? "Observación: <i>" + escapar(obsPrevia) + "</i>"
                    : "Escribe el motivo del comisionamiento en «Comentario» antes de continuar."),
            confirmar: "Habilitar bomba",
            tipo: "aviso"
        }).then(function (ok) {
            if (!ok) return;

            if (obsPrevia) { alConfirmar(obsPrevia); return; }

            /* Sin observación: se pide en un prompt simple, porque el
               comisionamiento debe quedar trazado y no se puede inventar. */
            var obs = window.prompt("Observación del comisionamiento (obligatoria):", "");
            obs = String(obs == null ? "" : obs).trim();
            if (!obs) {
                mostrarToast("El comisionamiento necesita una observación para "
                    + "quedar trazado. No se envió nada.", "aviso");
                return;
            }
            alConfirmar(obs);
        });
    }

    function enviarEstadoDesdeModal(modal, b, sel, observacionComision) {
        var elegido = String(sel.estado || "").trim();
        if (!elegido) {
            mostrarToast("Selecciona el estado de la bomba antes de enviar.", "aviso");
            return Promise.resolve();
        }
        var motivoSel = modal.querySelector("[data-rd-motivo]");
        var comentarioEl = modal.querySelector("[data-rd-comentario]");
        var motivo = elegido === "Operativo" ? "" : String((motivoSel && motivoSel.value) || "");
        var comentario = String((comentarioEl && comentarioEl.value) || "").trim();
        /* En un comisionamiento manda la observación confirmada: es la que
           queda en la bitácora como motivo de la habilitación. */
        if (observacionComision) {
            comentario = "[COMISIONAMIENTO] " + observacionComision
                + (comentario ? " · " + comentario : "");
        }

        /* MOTIVO OBLIGATORIO en Standby y Down. Un cambio a Standby o Down sin
           causa no se puede analizar después (ni en el historial ni en los
           indicadores), así que el envío se detiene aquí. El foco se lleva al
           propio selector para que corregirlo sea un solo toque. */
        if (elegido !== "Operativo" && !motivo) {
            marcarMotivoObligatorio(modal, elegido);
            mostrarToast("Indica el motivo de " + (elegido === "Down" ? "Down" : "Standby")
                + ": es obligatorio para reportar ese estado.", "error");
            if (motivoSel && typeof motivoSel.focus === "function") motivoSel.focus();
            return Promise.resolve();
        }
        limpiarMotivoObligatorio(modal);

        /* SIN CONEXIÓN NO SE COMISIONA (v16.28). Habilitar la bomba es una
           escritura en BomEstaciones y la cola de estados NO conserva la
           intención de comisionar: encolarla la descartaría en silencio. Se
           detiene ANTES de confirmar y de cerrar el modal, así lo digitado se
           conserva y el usuario puede reintentar al reconectar. */
        if (observacionComision
            && (navigator.onLine === false || permisos.sinRed)) {
            mostrarToast("Sin conexión: el comisionamiento requiere conexión "
                + "para confirmarse en SharePoint. Lo digitado se conserva; "
                + "reconecta y guarda de nuevo.", "error");
            return Promise.resolve();
        }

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
                /* Estado VIGENTE antes del envío. Viaja con el evento para que
                   la bitácora pueda pintar «Operativo → Down» sin depender de
                   que exista un evento previo en los 7 días. */
                previo: (function () {
                    var v = (estado.estadosPorBomba || {})[b.codigo];
                    return (v && v.estado) || b.estado || "";
                })(),
                motivoStandby: elegido === "Standby" ? motivo : "",
                motivoDown: elegido === "Down" ? motivo : "",
                observaciones: comentario,
                tecnico: estado.tecnico || "",
                turnoRef: turnoActual().turno,
                /* Intención de comisionar: la decide AQUÍ, que es donde existe
                   la observación de comisionamiento. `guardarEventoEstado` no
                   tiene acceso a ella y antes la leía por nombre, lo que
                   lanzaba un ReferenceError tras el POST. */
                comisionar: !!observacionComision,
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

        /* Reflejo inmediato en memoria: el color y la HORA cambian ya, sin
           esperar la relectura. Si el POST falla, se revierte al encolar. */
        aplicarEstadoEnModelo(evento.bomba, evento.estado, evento.fechaHora,
            "bitacora", evento.motivoDown || evento.motivoStandby || "");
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
        if (!estado.reportesEstado) estado.reportesEstado = {};
        estado.reportesEstado[evento.bomba] = previsual;
        /* El veredicto en memoria que lee la tarjeta también se actualiza:
           así la HORA que se pinta es la real del evento y no la fecha
           operativa del turno. */
        if (!estado.estadosPorBomba) estado.estadosPorBomba = {};
        estado.estadosPorBomba[evento.bomba] = {
            estado: evento.estado,
            origen: "bitacora",
            cuando: evento.fechaHora,
            turno: evento.turnoRef,
            itemId: 0,
            motivoStandby: evento.motivoStandby,
            motivoDown: evento.motivoDown,
            observaciones: evento.observaciones
        };
        bitPendientes.unshift({
            bomba: evento.bomba,
            tajo: evento.tajo,
            estado: evento.estado,
            cuando: evento.fechaHora,
            previo: evento.previo || "",
            motivoDown: evento.motivoDown,
            motivoStandby: evento.motivoStandby,
            observaciones: evento.observaciones,
            tecnico: evento.tecnico
        });
        /* Se recuerda la transición ANTES de releer: al confirmar el POST la
           caché se invalida y el evento vuelve de SharePoint sin `previo`. */
        guardarPrevioLocal(
            clavePrevio(evento.bomba, evento.fechaHora, evento.estado),
            evento.previo);
        repintarVistaActiva();
        /* El envío propio se recuerda como notificado ANTES del POST: al
           confirmar SharePoint su Id real, `marcarIdPropio` lo consolida y la
           lectura siguiente no lo considera ajeno. */
        if (bitPendientes[0]) bitPendientes[0].propio = true;
        mostrarGuardando("Reportando estado · bomba " + evento.bomba + "…");

        return api.guardarEstadoBitacora(evento).then(function (res) {
            if (res && res.ID) previsual.itemId = res.ID;
            /* El Id propio se marca como avisado: esta tablet no debe
               interrumpir a quien acaba de reportar. El cambio hecho en otra
               tablet sí alertará cuando llegue por canal o por el ciclo. */
            if (res && res.ID) marcarIdPropio(res.ID);
            estado.reportesEstado[evento.bomba] = previsual;
            if (estado.estadosPorBomba && estado.estadosPorBomba[evento.bomba]) {
                estado.estadosPorBomba[evento.bomba].itemId = (res && res.ID) || 0;
            }

            /* COMISIONAMIENTO (v16.28). Solo tras el POST confirmado: si
               falla, no se habilita nada. Se hace DESPUÉS de la bitácora para
               que la transición desde «en proceso» quede registrada aunque el
               segundo paso falle; en ese caso se avisa QUÉ quedó guardado y
               QUÉ falta, sin reintentos automáticos (no se duplica el evento
               ni la notificación). La intención viaja en el propio evento.

               ANTES (bug): se llamaba `comisionamientoDe(evento)` dentro de
               esta función. Esa función espera la bomba del diagrama
               (`{codigo, estadoEstacion}`) y `evento` solo trae `bomba`, así
               que devolvía `{pendiente:false, sinVerificar:true}` SIEMPRE y
               `api.comisionarBomba()` nunca llegaba a ejecutarse. Ahora la
               identidad se resuelve por `evento.bomba` y el estado se lee
               PERSISTIDO de `BomEstaciones`. */
            var comision = evento.comisionar
                ? comisionarTrasBitacora(evento)
                : Promise.resolve(null);

            return comision.then(function (resComision) {
            /* Relectura confirmada: el índice local pasa a «disponible» para
               que un nuevo clic ya no muestre el bloqueo. No se invalida el
               índice: si se vaciara, la siguiente lectura del modelo daría
               «sin dato» y bloquearía horas de una bomba ya habilitada. */
            if (resComision && resComision.ok && !resComision.yaEstaba) {
                /* Solo se fija local cuando la escritura se hizo AQUÍ y la
                   relectura la confirmó. Si ya estaba habilitada, el índice ya
                   lo dice y se deja como está. */
                marcarEstadoEstacionLocal(evento.bomba,
                    resComision.estadoNuevo || "disponible");
            }
            /* El evento real ya viaja a la caché de la bitácora. Al soltar el
               pendiente y releer, el feed muestra la fila de SharePoint (con
               su ID) sin duplicar. */
            bitPendientes = bitPendientes.filter(function (p) {
                return p.bomba !== evento.bomba || p.cuando !== evento.fechaHora;
            });
            /* El aviso a las demás pestañas se emite AQUÍ, con el POST ya
               confirmado y el Id real en la mano: avisar antes hacía que la
               otra tablet releyera con la escritura a medio indexar y se
               quedara con el dato viejo. */
            avisarOtrasPestanas();
            if (estado.modo === "matriz") refrescarBitacora();
            repintarVistaActiva();
            ocultarGuardando();
            if (resComision && resComision.ok) {
                mostrarToast(resComision.yaEstaba
                    ? "Bomba " + evento.bomba + " ya estaba habilitada · "
                        + "ya permite registrar horas."
                    : "Bomba " + evento.bomba + " habilitada · ya permite "
                        + "registrar horas.", "ok");
            } else if (resComision && resComision.intentado && !resComision.ok) {
                /* FALLO PARCIAL HONESTO (v16.30): la bitácora quedó guardada y
                   la habilitación no. Se guarda la habilitación pendiente
                   asociada al evento ya creado para reintentar SOLO eso, sin
                   repetir el reporte ni generar otra bitácora. */
                var idEvento = (res && res.ID) || 0;
                guardarComisionPendiente(evento, idEvento, resComision.motivo);
                var accionReintento = {
                    etiqueta: "Reintentar habilitación",
                    fn: function () { reintentarComisionPendiente(evento.bomba); }
                };
                if (resComision.incierto) {
                    /* El MERGE pudo aplicarse: «No se pudo confirmar», NUNCA
                       «NO quedó habilitada». Se consulta antes de reescribir. */
                    mostrarToast("Estado «" + evento.estado + "» guardado (evento #"
                        + (idEvento || "s/d") + "). No se pudo confirmar la "
                        + "habilitación de la bomba " + evento.bomba
                        + ". No hace falta repetir el reporte.", "aviso",
                        accionReintento);
                } else {
                    mostrarToast("Estado «" + evento.estado + "» guardado (evento #"
                        + (idEvento || "s/d") + "), pero la bomba "
                        + evento.bomba + " NO quedó habilitada: "
                        + (resComision.motivo || "motivo desconocido")
                        + ". No hace falta repetir el reporte.", "error",
                        accionReintento);
                }
            } else {
                mostrarToast("Estado reportado · " + evento.bomba + " · "
                    + evento.estado, "ok");
            }
            return res;
            });
        }).catch(function (error) {
            /* El POST no confirmó: se revierte el reflejo optimista y el
               evento pasa a la cola local. Nada se pierde.
               DISTINCIÓN CRÍTICA: si SharePoint ya confirmó el POST y el fallo
               ocurrió DESPUÉS (por ejemplo un error de pintado), encolar
               duplicaría el evento y mentiría al decir «en cola». En ese caso
               solo se avisa; el estado ya está guardado. */
            ocultarGuardando();
            if (previsual.itemId) {
                console.error("[Registro diario] El estado se guardó (Id "
                    + previsual.itemId + ") pero falló la actualización de la "
                    + "vista: " + (error && error.message));
                repintarVistaActiva();
                mostrarToast("Estado reportado · " + evento.bomba + " · "
                    + evento.estado + ". Actualiza para ver los cambios.", "aviso");
                return null;
            }
            delete estado.reportesEstado[evento.bomba];
            delete estado.estadosPorBomba[evento.bomba];
            repintarVistaActiva();
            mostrarToast("No se pudo enviar el estado. Se guardó en cola.", "aviso");
            encolarEventoEstado(evento);
            return null;
        });
    }

    function encolarEventoEstado(evento) {
        var items = leerColaEstados();
        /* DEDUPLICACIÓN. El puente desde Horas operativas trae `claveEvento`
           (bomba + día operativo + turno): si el técnico edita dos veces sin
           señal, la segunda edición REEMPLAZA a la primera en vez de encolar
           un evento repetido. Un reporte manual de estado sigue usando su
           propia clave por instante, porque cada toque sí es un evento. */
        var clave = evento.claveEvento
            || ("BT|" + evento.bomba + "|" + evento.fechaHora);
        var previo = null;
        items.forEach(function (it) { if (it.clave === clave) previo = it; });
        var conservar = (previo && previo.guardadoEn) || new Date().toISOString();

        items = items.filter(function (it) { return it.clave !== clave; });
        items.push(Object.assign({}, evento, {
            clave: clave,
            guardadoEn: conservar,
            actualizadoEn: new Date().toISOString(),
            sync: "esperando"
        }));
        escribirColaEstados(items);
        guardarPrevioLocal(
            clavePrevio(evento.bomba, evento.fechaHora, evento.estado),
            evento.previo);
        /* El pendiente ya es una fila de la cola: `leerColaEstados()` lo
           devuelve y el feed lo pinta con el badge «⏳ En cola». */
        bitPendientes = bitPendientes.filter(function (p) {
            return p.bomba !== evento.bomba || p.cuando !== evento.fechaHora;
        });
        if (estado.modo === "matriz") refrescarBitacora();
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

                /* COMISIONAMIENTO ENCOLADO (v16.28). Un ítem con
                   `comisionar:true` no se sincroniza parcialmente: enviar solo
                   la bitácora dejaría la bomba «en proceso» sin avisar, y
                   quitarlo de la cola perdería la intención. La cola no se
                   rediseña: se conserva el ítem marcado como bloqueado para
                   que el supervisor repita el reporte con conexión. */
                if (it.comisionar === true) {
                    var motivoComision = "Comisionamiento pendiente de "
                        + "sincronización manual: requiere conexión y el permiso "
                        + "PuedeCambiarEstadoEnProceso. El reporte se conserva "
                        + "en la cola; repítelo desde la bomba con conexión.";
                    if (it.sync !== "bloqueado" || it.error !== motivoComision) {
                        var colaC = leerColaEstados();
                        colaC.forEach(function (x) {
                            if (x.clave === it.clave) {
                                x.sync = "bloqueado";
                                x.error = motivoComision;
                            }
                        });
                        escribirColaEstados(colaC);
                    }
                    return null;
                }
                /* REVALIDACIÓN AL SINCRONIZAR (obligatoria).
                   Un evento encolado con un código de parada sobre una bomba
                   que sigue pendiente de comisionamiento NO debe llegar a
                   SharePoint: cambiar su estado es la vía de habilitación y
                   exige `PuedeCambiarEstadoEnProceso`. Se conserva en la cola
                   con el motivo explicado, sin descartarlo. */
                var crudo = (indiceEstadoEstacion() || {})[codigoNumerico(it.bomba)];
                if (crudo && api.esBombaEnProceso && api.esBombaEnProceso(crudo)) {
                    if (!puedeComisionarAhora()) {
                        var motivoBloqueo = "Bomba " + it.bomba + " pendiente de "
                            + "comisionamiento: se requiere un supervisor autorizado "
                            + "para habilitarla. El reporte se conserva en la cola.";
                        if (it.error !== motivoBloqueo) {
                            var colaAct = leerColaEstados();
                            colaAct.forEach(function (x) {
                                if (x.clave === it.clave) {
                                    x.sync = "bloqueado";
                                    x.error = motivoBloqueo;
                                }
                            });
                            escribirColaEstados(colaAct);
                        }
                        return null;
                    }
                }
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

    /* ============================================================
       BOMBAS PENDIENTES DE COMISIONAMIENTO (v15.98)
       ------------------------------------------------------------
       Una bomba está pendiente de comisionamiento cuando
       `BomEstaciones.Estado` es `en proceso`. Es un dato persistido, no una
       deducción: no se mira si tiene reportes, ni si se pinta gris, ni si
       aparece como «Sin estado».

       REGLAS
         · HORAS: nadie registra horas, ni técnicos ni supervisores. Primero
           hay que habilitarla cambiando su estado.
         · ESTADO: solo quien tenga `PuedeCambiarEstadoEnProceso` en su rol
           (permiso efectivo, no el nombre del rol).

       La comprobación vive aquí, en el punto único de apertura, para que
       valga para el clic del diagrama, el teclado y cualquier futura entrada. */
    function comisionamientoDe(bomba) {
        var api = window.SPApi;
        if (!bomba || !api || typeof api.esBombaEnProceso !== "function") {
            return { pendiente: false };
        }
        /* `b.estadoEstacion` es el valor CRUDO de BomEstaciones.Estado que
           publica `getEstacionesBombeo()`. No es `b.estado`, que es el estado
           OPERATIVO vigente y puede ser «sin estado». */
        var crudo = bomba.estadoEstacion;
        if (crudo == null || crudo === "") {
            var cod = codigoNumerico(bomba.codigo);
            var enLista = (indiceEstadoEstacion() || {})[cod];
            if (enLista) crudo = enLista;
        }
        if (crudo == null || crudo === "") {
            /* SIN DATO. No se puede afirmar que esté pendiente NI que esté
               habilitada. La regla pedida es explícita: no asumir habilitada.
               Se marca `sinVerificar` para que el llamador avise y conserve lo
               digitado en vez de escribir a ciegas. */
            return { pendiente: false, sinVerificar: true, estadoEstacion: "" };
        }
        return { pendiente: api.esBombaEnProceso(crudo), estadoEstacion: crudo };
    }

    function puedeComisionarAhora() {
        var api = window.SPApi;
        if (!api || typeof api.puedeCambiarEstadoEnProceso !== "function") return false;
        return api.puedeCambiarEstadoEnProceso(permisos);
    }

    /* COMISIONAMIENTO POR CÓDIGO (v16.28).
       Resuelve el estado PERSISTIDO de una bomba a partir de su código, no de
       la tarjeta del diagrama. Es lo que necesita `guardarEventoEstado`, que
       solo dispone de `evento.bomba`.

       ANTES: se llamaba `comisionamientoDe(evento)`, que espera
       `{codigo, estadoEstacion}`. `evento` no trae ninguno de los dos, así que
       devolvía siempre `{pendiente:false, sinVerificar:true}` y la
       habilitación nunca se intentaba.

       Devuelve { pendiente, sinVerificar, estadoEstacion }:
         · pendiente:true  → BomEstaciones.Estado es «en proceso».
         · sinVerificar    → no hay dato en el índice (no se asume nada).
         · pendiente:false → tiene estado y NO está en proceso. */
    function comisionamientoPorCodigo(codigo) {
        var api = window.SPApi;
        if (!api || typeof api.esBombaEnProceso !== "function") {
            return { pendiente: false, sinVerificar: true, estadoEstacion: "" };
        }
        var idx = indiceEstadoEstacion() || {};
        var cod = codigoNumerico(codigo);
        /* Coincidencia EXACTA de clave: antes se encadenaba `idx[cod]` con
           `idx[codigo]` y un código como «5000339-X» (que normaliza al mismo
           número) heredaba el estado de otra bomba. */
        var crudo = Object.prototype.hasOwnProperty.call(idx, cod) ? idx[cod] : "";
        if (!crudo) {
            var clave = String(codigo || "").trim();
            if (clave !== cod && Object.prototype.hasOwnProperty.call(idx, clave)) {
                crudo = idx[clave];
            }
        }
        if (!crudo) {
            return { pendiente: false, sinVerificar: true, estadoEstacion: "" };
        }
        return {
            pendiente: api.esBombaEnProceso(crudo),
            sinVerificar: false,
            estadoEstacion: String(crudo)
        };
    }

    /* ============================================================
       REINTENTO DE UNA HABILITACIÓN PENDIENTE (v16.30)
       ------------------------------------------------------------
       Cuando la bitácora se guarda pero falla la habilitación, NO se pide
       repetir el reporte: se guarda la intención asociada al evento ya creado
       (ID de bitácora + bomba + tajo) y se ofrece reintentar ÚNICAMENTE la
       habilitación. Nunca se crea otra bitácora ni se reenvía notificación. */
    var CLAVE_COMISION_PENDIENTE = "rd_comision_pendiente_v1";

    function leerComisionesPendientes() {
        try {
            var bruto = window.localStorage.getItem(CLAVE_COMISION_PENDIENTE);
            var arr = bruto ? JSON.parse(bruto) : [];
            return Array.isArray(arr) ? arr.filter(function (x) {
                return x && x.bomba;
            }) : [];
        } catch (e) { return []; }
    }

    function escribirComisionesPendientes(items) {
        try {
            window.localStorage.setItem(CLAVE_COMISION_PENDIENTE,
                JSON.stringify(items || []));
            return true;
        } catch (e) { return false; }
    }

    function guardarComisionPendiente(evento, itemId, motivo) {
        var lista = leerComisionesPendientes().filter(function (x) {
            return x.bomba !== evento.bomba;
        });
        lista.push({
            bomba: evento.bomba,
            tajo: evento.tajo,
            eventoId: itemId || 0,
            fechaEvento: evento.fechaHora || "",
            motivo: motivo || "",
            guardadoEn: new Date().toISOString()
        });
        escribirComisionesPendientes(lista);
    }

    function quitarComisionPendiente(bomba) {
        escribirComisionesPendientes(leerComisionesPendientes().filter(function (x) {
            return x.bomba !== bomba;
        }));
    }

    /* Reintenta SOLO la habilitación de una bomba con comisionamiento
       pendiente. No escribe bitácora ni dispara notificación. */
    function reintentarComisionPendiente(codigo) {
        var api = window.SPApi;
        var bomba = String(codigo || "").trim();
        if (!api || typeof api.comisionarBomba !== "function") {
            return Promise.resolve({ ok: false, motivo: "SharePoint no disponible" });
        }
        if (navigator.onLine === false) {
            return Promise.resolve({
                ok: false, motivo: "sin conexión: el comisionamiento requiere red"
            });
        }
        if (api.puedeConsultar && !api.puedeConsultar()) {
            return Promise.resolve({ ok: false, motivo: "SharePoint no disponible" });
        }
        /* REVALIDACIÓN DEL PERMISO antes de reintentar. */
        if (!puedeComisionarAhora()) {
            return Promise.resolve({
                ok: false,
                motivo: "tu rol no tiene el permiso PuedeCambiarEstadoEnProceso"
            });
        }
        var pendiente = leerComisionesPendientes().filter(function (x) {
            return String(x.bomba) === bomba;
        })[0];
        var tajo = pendiente ? pendiente.tajo : estado.tajo;
        return api.comisionarBomba(tajo, bomba).then(function (r) {
            if (r && r.ok && r.verificado) {
                if (!r.yaEstaba) {
                    marcarEstadoEstacionLocal(bomba, r.estadoNuevo || "disponible");
                }
                quitarComisionPendiente(bomba);
                repintarVistaActiva();
                mostrarToast("Bomba " + bomba + " habilitada · ya permite "
                    + "registrar horas.", "ok");
                return { ok: true, estadoNuevo: r.estadoNuevo || "disponible" };
            }
            /* Incierto: el MERGE se envió pero la relectura falló. */
            if (r && r.incierto) {
                mostrarToast(r.motivo || "No se pudo confirmar la habilitación.",
                    "aviso");
                return { ok: false, incierto: true, motivo: r.motivo || "" };
            }
            var motivo2 = (r && r.motivo)
                || "SharePoint no confirmó el cambio de estado de la bomba";
            mostrarToast("No se pudo habilitar " + bomba + ": " + motivo2, "error");
            return { ok: false, motivo: motivo2 };
        }).catch(function (err) {
            var motivo3 = String((err && err.message) || err || "error desconocido");
            mostrarToast("No se pudo habilitar " + bomba + ": " + motivo3, "error");
            return { ok: false, motivo: motivo3 };
        });
    }

    /* Segundo paso del reporte de estado: habilita la bomba en BomEstaciones
       SOLO si el evento lo pide, el estado elegido es Operativo/Disponible y
       la bomba estaba realmente «en proceso» en el dato persistido.

       NO se reintenta solo: la bitácora ya se escribió y su notificación ya
       salió. Reintentar aquí duplicaría el evento y el correo. Por eso los
       fallos se devuelven como datos ({ intentado, ok, motivo }) y se guarda
       la habilitación pendiente para un reintento EXCLUSIVO de la habilitación
       (v16.30), que no crea otra bitácora.

       Devuelve Promise<null | { intentado, ok, yaEstaba, incierto, motivo,
       estadoNuevo }>. */
    function comisionarTrasBitacora(evento) {
        var api = window.SPApi;
        if (!api || typeof api.comisionarBomba !== "function") return Promise.resolve(null);

        /* Solo tiene sentido comisionar si el nuevo estado es operativo. */
        var estadoNuevo = normalizarEstado(evento.estado);
        if (estadoNuevo !== "operativo") return Promise.resolve(null);

        var c = comisionamientoPorCodigo(evento.bomba);
        /* Sin dato persistido: no se inventa una habilitación. Se avisa, sin
           bloquear (no se confunde «Sin dato» con «En proceso»). */
        if (c.sinVerificar) {
            return Promise.resolve({
                intentado: true, ok: false, yaEstaba: false,
                motivo: "no se pudo verificar el estado de la bomba en BomEstaciones"
            });
        }
        /* Ya no está en proceso: nada que habilitar. */
        if (!c.pendiente) {
            return Promise.resolve({
                intentado: false, ok: true, yaEstaba: true,
                estadoNuevo: c.estadoEstacion
            });
        }
        /* REVALIDACIÓN DEL PERMISO justo antes de escribir. Si se perdió el
           permiso entre abrir el modal y guardar, no se intenta siquiera. */
        if (!puedeComisionarAhora()) {
            return Promise.resolve({
                intentado: true, ok: false, yaEstaba: false,
                motivo: "tu rol no tiene el permiso PuedeCambiarEstadoEnProceso"
            });
        }

        return api.comisionarBomba(evento.tajo, evento.bomba).then(function (r) {
            if (r && r.ok && r.verificado) {
                return {
                    intentado: true, ok: true, yaEstaba: false,
                    incierto: false,
                    estadoNuevo: r.estadoNuevo || "disponible",
                    itemId: r.itemId || 0
                };
            }
            if (r && r.incierto) {
                /* El MERGE pudo aplicarse pero la relectura falló: se informa
                   como incierto, NO como «no quedó habilitada». */
                return {
                    intentado: true, ok: false, yaEstaba: false, incierto: true,
                    motivo: r.motivo || "No se pudo confirmar la habilitación."
                };
            }
            return {
                intentado: true, ok: false, yaEstaba: false, incierto: false,
                motivo: (r && r.motivo)
                    || "SharePoint no confirmó el cambio de estado de la bomba"
            };
        }).catch(function (err) {
            return {
                intentado: true, ok: false, yaEstaba: false, incierto: false,
                motivo: String((err && err.message) || err || "error desconocido")
            };
        });
    }

    /* Aviso de bloqueo de HORAS. Devuelve el HTML o "" si no aplica. */
    function bloqueoComisionamientoHtml(b, modo) {
        var c = comisionamientoDe(b);
        if (!c.pendiente) return "";

        if (modo === "estado") {
            var puede = puedeComisionarAhora();
            if (puede) {
                /* Con permiso: se explica QUÉ va a pasar antes de enviar. */
                return '<div class="rd-aviso-comision is-autorizado" role="status">'
                    + '<i class="fas fa-circle-check" aria-hidden="true"></i>'
                    + '<div><b>Bomba pendiente de comisionamiento</b>'
                    + "<span>Al guardar el estado se HABILITARÁ la captura de horas "
                    + "para esta bomba. La habilitación queda registrada con su "
                    + "usuario y la fecha.</span></div></div>";
            }
            return '<div class="rd-aviso-comision is-bloqueado" role="alert">'
                + '<i class="fas fa-lock" aria-hidden="true"></i>'
                + '<div><b>Sin permiso para comisionar</b>'
                + "<span>No tienes permiso para cambiar el estado de una bomba "
                + "pendiente de comisionamiento. Solicita la intervención de un "
                + "supervisor autorizado.</span></div></div>";
        }

        /* Modo horas: bloqueo total, con o sin permiso de comisionar. */
        return '<div class="rd-aviso-comision is-bloqueado" role="alert">'
            + '<i class="fas fa-hourglass-half" aria-hidden="true"></i>'
            + '<div><b>Bomba pendiente de comisionamiento</b>'
            + "<span>Esta bomba aún no ha sido comisionada. No es posible registrar "
            + "horas hasta que un supervisor autorizado habilite su operación.</span>"
            + '<span class="rd-aviso-comision-accion">Usa <b>Reportar estado</b> '
            + "para habilitarla.</span></div></div>";
    }

    /* Modal informativo de SOLO LECTURA para una bomba pendiente de
       comisionamiento pulsada desde «Horas operativas». No construye ningún
       control de captura: es imposible crear un registro desde aquí. */
    function mostrarBloqueoComisionamiento(b, estadoEstacion) {
        var modal = $("[data-rd-modal]");
        if (!modal) return;
        estado.bombaAbierta = null;
        estado.sucio = false;

        var api = window.SPApi;
        var conPermiso = puedeComisionarAhora();
        var etiqueta = (estadoEstacion || "en proceso");
        var nivel = nivelTexto(b.nivel, "");
        var lineaTxt = (b.lineas || []).join(" / ");

        modal.innerHTML = ''
            + '<div class="rd-modal-caja rd-modal-caja-estado" role="document">'
            + '  <div class="rd-modal-head">'
            + '    <div class="rd-modal-head-txt">'
            + '      <h2 class="rd-modal-titulo">Bomba ' + escapar(b.codigo)
            + htmlEtiquetaMotor(b.codigo) + "</h2>"
            + '      <p class="rd-modal-meta">' + escapar(nombreTajo(estado.tajo))
            + (lineaTxt ? " · " + escapar(lineaTxt) : "")
            + (nivel ? " · " + escapar(nivel) : "")
            + "</p>"
            + "    </div>"
            + '    <span class="rd-modal-estado is-proceso">'
            + '<i class="fas fa-hourglass-half" aria-hidden="true"></i> En proceso</span>'
            + '    <button type="button" class="rd-modal-cerrar" data-rd-cerrar '
            + '            aria-label="Cerrar"><i class="fas fa-times" aria-hidden="true"></i></button>'
            + "  </div>"
            + '  <div class="rd-modal-cuerpo rd-cuerpo-estado">'
            + '    <div class="rd-aviso-comision is-bloqueado" role="alert">'
            + '      <i class="fas fa-hourglass-half" aria-hidden="true"></i>'
            + '      <div>'
            + "        <b>Bomba pendiente de comisionamiento</b>"
            + "        <span>Esta bomba aún no ha sido comisionada. No es posible "
            + "registrar horas hasta que un supervisor autorizado habilite su "
            + "operación.</span>"
            + '        <span class="rd-aviso-comision-accion">Estado en BomEstaciones: '
            + escapar(etiqueta) + ".</span>"
            + "      </div>"
            + "    </div>"
            + (conPermiso
                ? '<p class="rd-aviso-comision-pie">Tienes permiso para habilitarla. '
                    + "Cambia a <b>Reportar estado</b> y guarda el estado de la bomba.</p>"
                : '<p class="rd-aviso-comision-pie">Solicita la intervención de un '
                    + "supervisor autorizado para habilitar esta bomba.</p>")
            + "  </div>"
            + '  <div class="rd-modal-pie">'
            + '    <button type="button" class="rd-btn rd-btn-primario" data-rd-cerrar>'
            + "Entendido</button>"
            + "  </div>"
            + "</div>";

        modal.hidden = false;
        modal.removeAttribute("aria-hidden");
        cerrarDrawerSiAbierto();
        document.body.classList.add("rd-modal-abierto");
        sincronizarCapas();

        /* CIERRE DEL AVISO. Este modal se construye aquí y NO pasa por
           `abrirModal`, que es el único sitio donde se llamaba a
           `enlazarModal`. Sin este enlace los botones «×» y «Entendido»
           quedaban inertes: no había ningún listener. Se usa
           `cerrarModalEstado()` porque no hay formulario ni borrador que
           confirmar. */
        modal.__rdBloqueoComision = true;
        $$("[data-rd-cerrar]", modal).forEach(function (btn) {
            btn.addEventListener("click", function (ev) {
                ev.preventDefault();
                cerrarModalEstado();
            });
        });
        /* Escape y toque en el fondo: mismas salidas que la «×». */
        modal.__rdEscBloqueo = function (ev) {
            if (ev.key !== "Escape") return;
            ev.preventDefault();
            cerrarModalEstado();
        };
        document.addEventListener("keydown", modal.__rdEscBloqueo);
        modal.addEventListener("mousedown", function (ev) {
            if (ev.target === modal) cerrarModalEstado();
        });
        /* El foco entra en el diálogo: el aviso es lo único que hay. */
        var cajaBloqueo = modal.querySelector(".rd-modal-caja");
        if (cajaBloqueo) {
            try { cajaBloqueo.focus({ preventScroll: true }); } catch (e) { }
        }
    }

    function abrirModal(codigo) {
        var b = null;
        for (var i = 0; i < estado.bombas.length; i++) {
            if (estado.bombas[i].codigo === codigo) { b = estado.bombas[i]; break; }
        }
        if (!b) return;

        /* En modo «horas» una bomba pendiente de comisionamiento NO abre el
           formulario editable: no se crea ningún registro en BomRegistrosForm.
           Se muestra el aviso en un modal de solo lectura. */
        if (estado.modo !== "estado") {
            var cHoras = comisionamientoDe(b);
            if (cHoras.pendiente) {
                if (typeof mostrarBloqueoComisionamiento === "function") {
                    mostrarBloqueoComisionamiento(b, cHoras.estadoEstacion);
                }
                return;
            }
        }

        /* En modo «estado» el modal es otro: compacto, sin horas, sin turno
           y sin panel 3D. Se delega antes de construir el formulario largo. */
        if (estado.modo === "estado") {
            /* v17.57: al tocar la bomba se abre DIRECTO el formulario de
               estado. Las operaciones de montaje/desmontaje/reemplazo se
               gestionan en «Reportar movimiento», que se ofrece como enlace
               secundario («Gestionar movimiento») sólo a quien tiene permiso.
               Se elimina el selector intermedio de acciones. */
            abrirModalEstado(b); return;
        }

        estado.bombaAbierta = b;
        estado.sucio = false;

        /* Sin catálogo no hay motivos: se avisa antes de abrir el formulario
           para que el desplegable vacío no parezca un error de la app. */
        avisarCatalogoVacio();

        var reg = estado.registros[codigo] || null;
        var modal = $("[data-rd-modal]");
        if (!modal) return;

        /* MOTIVOS: cada selector muestra SOLO los códigos válidos para su
           estado (activos, tipo Down/Standby/Ambos). Si el registro trae un
           código que ya no es seleccionable —inactivo o de otro tipo—, se
           AÑADE como opción marcada para no perderlo al editar: se identifica
           como inactivo y el técnico decide si lo conserva.
           La construcción vive en `opcionesMotivoHtml()` para que el refresco
           en vivo y este primer pintado no diverjan. */
        var opcionesSb = function (seleccion) { return opcionesMotivoHtml("Standby", seleccion); };
        var opcionesDn = function (seleccion) { return opcionesMotivoHtml("Down", seleccion); };

        var hOp = reg ? num(reg.horasOperacion) : "";
        var hSb = reg ? num(reg.horasStandby) : "";
        var hDn = reg ? num(reg.horasDown) : "";
        var cSb = reg ? String(reg.codigoStandby || "") : "";
        var cDn = reg ? String(reg.codigoDown || "") : "";
        var obs = reg ? String(reg.observaciones || "") : "";

        /* El chip del visor 3D dice el estado VIGENTE (el mismo que pinta la
           tarjeta), no el del cierre de horas: si la bitácora reportó `Down`
           a las 16:13 y el cierre de las 08:00 decía `Operativo`, el visor
           mostraba `Operativo` mientras la tarjeta de fondo ya estaba en
           `Down`. Dos estados distintos en la misma pantalla. */
        var veredicto = (estado.estadosPorBomba || {})[codigo];
        var estadoVigor = (veredicto && veredicto.estado)
            ? veredicto.estado : (reg ? reg.estadoActual : b.estado);
        var nEstado = normalizarEstado(estadoVigor);
        var claseEstado = nEstado === "operativo" ? "is-operativo"
            : nEstado === "standby" ? "is-standby"
                : nEstado === "down" ? "is-down" : "";
        var textoEstado = etiquetaEstado(estadoVigor);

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

        /* Franja «Último estado reportado».
           REGLA (v14.74): la franja muestra SIEMPRE el veredicto VIGENTE de
           `getEstadoVigentePorBomba()`, no el cierre del turno. Antes, si
           existía un registro de horas, la franja se quedaba con el estado de
           ese cierre aunque hubiera un evento de bitácora POSTERIOR; el
           usuario veía «predomina el de estado nada más» y era correcto.
           Si el vigente viene de la bitácora, se dice «reportado en vivo
           17:32» con su motivo legible; si viene del cierre, «cierre de turno». */
        var vigenteEquipo = null;
        (estado.bombas || []).forEach(function (x) {
            if (x.codigo === codigo) vigenteEquipo = x;
        });
        var origenVigente = (vigenteEquipo && vigenteEquipo.estadoOrigen) || "";
        var estadoVigenteTxt = vigenteEquipo && vigenteEquipo.estado
            ? vigenteEquipo.estado
            : (reg ? reg.estadoActual : b.estado);
        var previoEstado = etiquetaEstado(estadoVigenteTxt);
        var previoTiene = normalizarEstado(previoEstado) !== "sin estado";
        var origenPrevio = origenVigente === "bitacora" ? "bitacora"
            : origenVigente === "formulario" ? "formulario"
                : (reg ? "formulario" : "lista");
        var textoOrigenPrevio = "";
        if (previoTiene && origenPrevio === "bitacora") {
            var horaVivo = horaCorta(vigenteEquipo && vigenteEquipo.estadoFecha);
            textoOrigenPrevio = "reportado en vivo" + (horaVivo ? " " + horaVivo : "");
        } else if (previoTiene && origenPrevio === "formulario") {
            textoOrigenPrevio = "cierre de turno";
        }
        /* Motivo legible del evento vigente, si lo hay. */
        var motivoPrevio = String(
            (vigenteEquipo && vigenteEquipo.estadoMotivoTexto) || "");

        /* Botones de estado TOGGLE. No usan <input type=radio> para poder
           desmarcarse al pulsar de nuevo el que ya estaba activo. El valor
           que se envía a SharePoint sigue siendo exactamente el mismo:
           Operativo / Standby / Down.

           PRESELECCIÓN (v14.74): si la bomba aún no tiene cierre de horas del
           turno (`○ Pendiente`), se marca el ESTADO VIGENTE de referencia —el
           que salió de `BomBitacoraEstados` o del último reporte—. Así el
           técnico no repite el estado que alguien ya reportó en vivo hace
           media hora ni deja el bloque en blanco. */
        /* BUG CORREGIDO: antes, con registro del turno, se prefería SIEMPRE
           `reg.estadoActual` aunque el veredicto vigente viniera de la
           bitácora. Una bomba en `Down` en vivo (bitácora 16:13) reaparecía
           como `Operativo` (su cierre de horas de la mañana) al abrir el
           formulario de tiempos. `getEstadoVigentePorBomba()` ya decidió por
           instante real cuál manda: se usa ESE valor. */
        var estadoBase = estadoVigenteTxt;
        var nBase = normalizarEstado(estadoBase);
        var estadosHtml = ESTADOS.map(function (e) {
            var clave = normalizarEstado(e).replace(/\s+/g, "");
            var marcado = nBase === normalizarEstado(e);
            return '<button type="button" class="rd-estado-op is-' + clave
                + (marcado ? " is-marcado" : "") + '"'
                + ' data-rd-estado="' + escapar(e) + '"'
                + (soloLectura ? " disabled" : "")
                + ' aria-pressed="' + (marcado ? "true" : "false") + '">'
                + "<span>" + escapar(e) + "</span></button>";
        }).join("");
        var haySeleccion = ESTADOS.some(function (e) {
            return nBase === normalizarEstado(e);
        });

        /* Si no hay registro del turno, los motivos se sugieren desde el
           evento vigente: el motivo del `Down`/`Standby` ya reportado. Es solo
           una PRESELECCIÓN: el técnico puede cambiarla, y si el código
           sugerido ya no está activo se mostrará marcado como inactivo. */
        var esReferencia = !reg;
        if (esReferencia && nBase === "standby" && !cSb) {
            cSb = String((vigenteEquipo && vigenteEquipo.estadoMotivo) || "");
        }
        if (esReferencia && nBase === "down" && !cDn) {
            cDn = String((vigenteEquipo && vigenteEquipo.estadoMotivo) || "");
        }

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
            + escapar(b.codigo) + htmlEtiquetaMotor(b.codigo) + "</h2>"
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
            + (veredicto && veredicto.origen === "bitacora"
                ? " · reportado en vivo"
                : (reg ? " · registro del día" : " · referencia vigente")) + "</span>"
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

            + '        <div data-rd-motivo-cell="sb"><label class="rd-etq" for="rd-csb">Cod. Standby</label>'
            + '          <select id="rd-csb" name="codigoStandby"' + roSelect + '>' + opcionesSb(cSb) + "</select>"
            + '          <span class="rd-msg-error" data-err="codigoStandby"></span></div>'

            + '        <div data-rd-motivo-cell="dn"><label class="rd-etq" for="rd-cdn">Cod. Down</label>'
            + '          <select id="rd-cdn" name="codigoDown"' + roSelect + '>' + opcionesDn(cDn) + "</select>"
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
        cerrarDrawerSiAbierto();
        sincronizarVisibilidadNotificaciones();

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

            /* La franja «último estado reportado» solo se sincroniza si la
               fila del cierre es MÁS RECIENTE que el veredicto vigente. Si
               gana la bitácora (un `Down` de las 16:13 frente al cierre de
               las 08:00), pisarla aquí mostraría el estado equivocado y
               además haría que el envío registrara un `previo` falso. */
            var vigenteAhora = (estado.estadosPorBomba || {})[codigo];
            var instanteVigente = vigenteAhora && vigenteAhora.cuando
                ? new Date(vigenteAhora.cuando).getTime() : 0;
            var instanteFila = fila.fecha ? new Date(fila.fecha).getTime() : 0;
            var filaManda = !vigenteAhora || instanteFila >= instanteVigente;
            if (estadoNuevo && filaManda) {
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
        /* El ESTADO del modelo NO se pisa aquí. `fila.estado` es el cierre de
           horas del turno (p. ej. 08:00), pero puede existir un evento de
           bitácora MÁS RECIENTE (16:13) que es el vigente real. Antes se
           llamaba a `aplicarEstadoEnModelo()` sin comparar y, al abrir y
           cerrar el modal de una bomba, la tarjeta pasaba de `Down` a
           `Operativo` aunque nada se hubiera enviado: bastaba con que la
           verificación en vivo leyera la fila del cierre.
           Solo se acepta la fila del formulario cuando NO hay veredicto o
           cuando el suyo es más antiguo. */
        var vigenteAhora = (estado.estadosPorBomba || {})[codigo];
        var instanteVigente = vigenteAhora && vigenteAhora.cuando
            ? new Date(vigenteAhora.cuando).getTime() : 0;
        var instanteFila = fila.fecha ? new Date(fila.fecha).getTime() : 0;
        var e = normalizarEstado(fila.estado);
        if (e && (!vigenteAhora || instanteFila >= instanteVigente)) {
            aplicarEstadoEnModelo(codigo, e, fila.fecha,
                vigenteAhora && vigenteAhora.origen === "bitacora" ? "bitacora" : "formulario");
        }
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
        /* Un modal normal toma el relevo del aviso de comisionamiento: si el
           flag quedara encendido, sus botones de cierre no responderían. */
        if (modal.__rdEscBloqueo) {
            document.removeEventListener("keydown", modal.__rdEscBloqueo);
            modal.__rdEscBloqueo = null;
        }
        modal.__rdBloqueoComision = false;
        destruir3D();
        modal.hidden = true;
        modal.innerHTML = "";
        document.body.style.overflow = "";
        modal.__rdInstantanea = null;
        sincronizarVisibilidadNotificaciones();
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
        var cancelar = $("[data-rd-cancelar]", modal);
        var guardar = $("[data-rd-guardar]", modal);
        var form = $("[data-rd-form]", modal);

        /* TODOS los botones de cierre. Antes se usaba `querySelector`, así que
           solo el primero (la «×») respondía y «Cancelar» quedaba inerte.
           Se enlazan por delegación sobre el modal: el contenido se reconstruye
           en cada apertura y los botones inyectados después también funcionan.
           El nodo del modal se reutiliza entre aperturas, así que el listener
           se instala UNA sola vez (si no, se acumularía uno por apertura).
           Si el modal es el aviso de comisionamiento, el cierre lo maneja
           `mostrarBloqueoComisionamiento`: aquí se ignora para no competir. */
        if (!modal.__rdCerrarDelegado) {
            modal.__rdCerrarDelegado = true;
            modal.addEventListener("click", function (ev) {
                var btnCerrar = ev.target.closest("[data-rd-cerrar]");
                if (!btnCerrar || !modal.contains(btnCerrar)) return;
                if (modal.__rdBloqueoComision) return;
                ev.preventDefault();
                cerrarModal(false);
            });
        }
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

        /* MOTIVOS QUE YA NO APLICAN
           ------------------------------------------------------------
           Si el turno ya quedó completo con UN solo estado, el motivo del
           otro estado no se puede usar: pedirlo obligaría a inventar una
           causa de un estado que no ocurrió. Ejemplos reales:
             · Op 12 h          → Standby y Down sobran.
             · Sb 12 h          → Down sobra (y Operativo no aplica).
             · Op 8 + Sb 4      → Down sobra; ambos motivos siguen válidos.
           Se deshabilitan y se vacían (un `select` deshabilitado no se envía,
           así que tampoco viaja un código huérfano al POST). */
        var lleno = function (v) { return Math.abs(v - meta) < 0.001; };
        var turnoCompleto = lleno(t);
        var sobraSb = turnoCompleto && vSb === 0;
        var sobraDn = turnoCompleto && vDn === 0;
        var apagar = function (nombre, celda, sobra, horasPropias) {
            var el = modal.querySelector('[name="' + nombre + '"]');
            var cajaCelda = celda ? modal.querySelector('[data-rd-motivo-cell="' + celda + '"]') : null;
            if (!el) return;
            /* Un registro en solo lectura nunca se altera: solo se atenúa. */
            if (soloLecturaModal(modal)) {
                if (cajaCelda) cajaCelda.classList.toggle("is-inhabilitado",
                    !!sobra && !horasPropias);
                return;
            }
            el.disabled = !!sobra;
            if (sobra) el.value = "";
            if (cajaCelda) {
                cajaCelda.classList.toggle("is-inhabilitado", !!sobra);
                var etq = cajaCelda.querySelector(".rd-etq");
                if (etq) {
                    var base = celda === "sb" ? "Cod. Standby" : "Cod. Down";
                    etq.textContent = sobra
                        ? base + " · no aplica" : base;
                }
            }
        };
        apagar("codigoStandby", "sb", sobraSb, vSb > 0);
        apagar("codigoDown", "dn", sobraDn, vDn > 0);
    }

    /* El modal está en modo consulta (perfil sin escritura, registro ya
       reportado o registro legado). Se lee de la clase que se pinta en el
       propio HTML (`.rd-modal-caja.is-solo-lectura`), disponible desde el
       primer frame; `modal.__rdSoloLectura` se asigna después y aquí no
       sirve. Evita re-habilitar campos que deben seguir deshabilitados. */
    function soloLecturaModal(modal) {
        return !!(modal && modal.querySelector(".rd-modal-caja.is-solo-lectura"));
    }

    /* ---------- Validación ---------- */

    /* Devuelve { ok, datos, errores }. NO borra lo digitado: los errores se
       muestran junto a cada campo y el formulario queda tal cual.

       Un campo vacío y un 0 confirmado son distintos... salvo cuando la suma
       ya completó las horas del turno (12 h): en ese caso los vacíos se
       asumen como 0 y no se molesta al técnico pidiéndole ceros redundantes.
       El estado operativo NO se deduce de las horas: es una pregunta
       independiente. */
    /* Código de la bomba cuyo modal está abierto. `validar()` lo necesita para
       saber si el motivo elegido viene del registro previo (y por tanto puede
       conservarse aunque el código esté inactivo). */
    function codigoDeModal(modal) {
        if (estado.bombaAbierta && estado.bombaAbierta.codigo) {
            return String(estado.bombaAbierta.codigo);
        }
        var el = modal && modal.querySelector("[data-rd-modal-bomba]");
        return el ? String(el.getAttribute("data-rd-modal-bomba") || "") : "";
    }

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

        /* VALIDEZ CONTRA EL CATÁLOGO (`BomCod`, v15.70).
           Un código desactivado NO se puede ELEGIR de nuevo, pero sí se puede
           CONSERVAR en un registro que ya lo tenía: si el técnico no cambió el
           motivo, se respeta. Solo se bloquea cuando es un código nuevo que no
           existe en el catálogo (un valor manipulado a mano). */
        var previoReg = estado.registros[codigoDeModal(modal)] || null;
        var validarCodigo = function (cod, estadoVisible, previo, claveError) {
            if (!cod) return;
            var esElMismo = previo && String(previo[claveError === "codigoStandby"
                ? "codigoStandby" : "codigoDown"] || "") === cod;
            if (esElMismo) return;                 // conservar el histórico: válido
            var ok = codigosParaEstado(estadoVisible).some(function (c) {
                return c.codigo === cod;
            });
            if (ok) return;
            var enCat = codigoDelCatalogo(cod);
            errores[claveError] = enCat
                ? "Este código está inactivo y no puede usarse en un registro nuevo."
                : "El código " + cod + " no existe en el catálogo de motivos.";
        };
        if (datos.horasStandby > 0) {
            validarCodigo(datos.codigoStandby, "Standby", previoReg, "codigoStandby");
        }
        if (datos.horasDown > 0) {
            validarCodigo(datos.codigoDown, "Down", previoReg, "codigoDown");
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
        /* Clave de LISTA: Patilla Norte y Patilla Sur son el mismo tajo
           PATILLA en SharePoint, así que el lote debe ser el mismo. */
        var t = String(claveTajoLista(tajo) || "").replace(/[^A-Za-z0-9]/g, "").toUpperCase().slice(0, 8);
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
        return [claveTajoLista(tajo), String(fecha || ""), tn, String(bomba || "")]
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
        /* ÚLTIMA GUARDA antes de persistir. La cola es el punto donde un dato
           queda en el dispositivo; una bomba sin comisionar no debe entrar ni
           siquiera aquí, aunque la llamada venga de un modal abierto antes del
           cambio de estado. */
        var comisionCola = comisionamientoDe(bomba || { codigo: codigo,
            estadoEstacion: indiceEstadoEstacion()[codigoNumerico(codigo)] || "" });
        if (comisionCola.pendiente) {
            mostrarToast("Bomba " + codigo + " pendiente de comisionamiento: "
                + "no se registran horas hasta que un supervisor autorizado "
                + "habilite su operación.", "error");
            return null;
        }
        /* Condición no verificable: no se persiste nada a ciegas. */
        if (comisionCola.sinVerificar) {
            mostrarToast("No fue posible verificar el comisionamiento de la bomba "
                + codigo + ". Lo digitado no se guardó; revisa la conexión e "
                + "inténtalo de nuevo.", "error");
            return null;
        }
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
        var ok = $("[data-rd-sync-ok]");
        var pend = $("[data-rd-sync-pend]");
        var okSub = $("[data-rd-sync-ok-sub]");

        /* Hay trabajo pendiente si queda algo en la cola de horas O en la de
           estados (`rd_cola_estados_v1`). Las dos se pintan en este panel. */
        var estadosPend = leerColaEstados();
        var totalPend = n + estadosPend.length;

        /* ---- Dos estados visuales, nunca los dos a la vez ----
           0 pendientes  -> UNA tarjeta compacta «Todo sincronizado».
           ≥1 pendiente  -> badge + nota + lista + botón «Sincronizar ahora».
           Antes se mostraba siempre la caja punteada vacía más el botón grande
           deshabilitado, y el mismo texto aparecía dos veces. */
        if (ok) ok.hidden = totalPend > 0;
        if (pend) pend.hidden = totalPend === 0;
        if (badge) {
            badge.hidden = totalPend === 0;
            badge.textContent = String(totalPend);
            badge.classList.toggle("is-pendiente", totalPend > 0);
        }
        if (okSub && totalPend === 0) okSub.textContent = "Sin envíos pendientes";
        if (punto) punto.hidden = totalPend === 0;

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
            btnSync.disabled = !totalPend || !navigator.onLine || cola.sincronizando;
            var txt = btnSync.querySelector("span:not(.rd-btn-ico)");
            if (txt) {
                txt.textContent = cola.sincronizando
                    ? "Sincronizando…"
                    : "Sincronizar ahora";
            }
        }

        if (nota) {
            if (cola.sesionExpirada) {
                nota.textContent = "Sesión de SharePoint expirada. Recarga o inicia "
                    + "sesión para enviar los " + totalPend + " registros en cola.";
                nota.classList.add("is-alerta");
            } else if (totalPend === 0) {
                nota.textContent = "";
                nota.classList.remove("is-alerta");
            } else if (totalPend === 1) {
                nota.textContent = "1 registro guardado en el dispositivo. "
                    + "Se envía solo al recuperar Wi-Fi.";
                nota.classList.remove("is-alerta");
            } else {
                nota.textContent = totalPend + " registros guardados en el dispositivo. "
                    + "Se envían solos al recuperar Wi-Fi.";
                nota.classList.remove("is-alerta");
            }
        }

        if (!lista) return;

        /* Los eventos de estado viven en su propia cola (`rd_cola_estados_v1`)
           porque su llave no es tajo|fecha|turno|bomba. Se muestran en este
           mismo panel con la etiqueta «Estado» para que el técnico vea todo
           lo pendiente en un solo lugar. */
        var estados = estadosPend;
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

        /* Con la cola vacía no se pinta NADA dentro de la lista: la tarjeta
           compacta de «Todo sincronizado» ya comunica el estado. Antes se
           dibujaba una caja punteada que repetía el mismo mensaje. */
        if (!n && !estados.length) {
            lista.innerHTML = "";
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
            detalle.classList.toggle("is-offline", !enLinea);
            detalle.classList.toggle("is-online", enLinea);
            var txtChip = detalle.querySelector("[data-rd-conexion-chip-txt]");
            if (txtChip) txtChip.textContent = enLinea ? "En línea" : "Sin conexión";
            detalle.setAttribute("title", enLinea
                ? "Conectado a la red corporativa"
                : "Sin red: los registros se guardan en cola");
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
                    var coincide = mismoTajoLista(actual.tajo, estado.tajo)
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
                        repintarVistaActiva();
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
                repintarVistaActiva();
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

    /* ============================================================
       GESTIÓN CENTRALIZADA DE CAPAS (v17.47)
       ------------------------------------------------------------
       En la tablet podían quedar abiertos a la vez el menú lateral, un
       emergente de bomba y el aviso de instalación PWA, cada uno con su
       propio fondo. No se resuelve subiendo z-index: se resuelve con una
       única compuerta que decide QUÉ capa puede estar visible.

       Reglas:
         · Al abrir un emergente se cierra el menú lateral.
         · Con un emergente activo no se abre el menú ni el aviso PWA.
         · El aviso PWA se oculta mientras haya menú o emergente abierto.
         · `capasActivas()` es la única fuente de verdad; el resto de la
           interfaz consulta aquí en lugar de mirar el DOM por su cuenta.
       ============================================================ */

    /* ¿Hay algún emergente abierto? Se leen TODOS los contenedores de
       emergente de la vista, no solo el principal: el aviso de instalación
       y el panel de administración tienen su propio contenedor. */
    function hayModalAbierto() {
        var modal = $("[data-rd-modal]");
        if (modal && !modal.hidden) return true;
        var instalar = document.getElementById("rd-instalar-modal");
        if (instalar && !instalar.hidden) return true;
        var admin = document.getElementById("rd-admin-modal");
        if (admin && !admin.hidden) return true;
        /* v17.51: el detalle rápido de una celda de la matriz también es un
           emergente («Detalle de una bomba»). Las notificaciones operativas
           no deben quedar flotando por encima de su fondo. */
        var pop = $("[data-rd-matriz-pop]");
        if (pop && !pop.hidden) return true;
        /* v17.53: en tablet el historial es un panel deslizante con fondo
           oscuro. Mientras esté abierto las notificaciones se ocultan y no
           suenan (los Down quedan pendientes y se recuperan al cerrar). */
        if (bitPanelAbierto()) return true;
        return false;
    }

    /* ============================================================
       HISTORIAL COMO PANEL DESLIZANTE (v17.53, tablets)
       ------------------------------------------------------------
       En escritorio el historial es una columna fija (`>= 1200 px`). En
       tablet/móvil ocupa una hoja lateral que se abre desde el botón
       «Historial» de la cabecera, con fondo oscuro e interacción bloqueada
       mientras está abierto.
       El corte es 1200 px (y no 1024): la tablet horizontal 1024×768
       necesita todo el ancho para la matriz y usa el panel, igual que la
       tablet vertical. Debe coincidir con el media query del CSS.
       ============================================================ */
    function bitPanelModo() {
        try {
            return window.matchMedia("(max-width: 1199px)").matches;
        } catch (e) { return (window.innerWidth || 0) < 1200; }
    }

    function bitPanelAbierto() {
        return !!(bitPanelModo()
            && document.body.classList.contains("rd-bit-panel-abierto"));
    }

    function abrirBitPanel() {
        if (!bitPanelModo()) return;
        var velo = $("[data-rd-bit-velo]");
        if (velo) velo.hidden = false;
        document.body.classList.add("rd-bit-panel-abierto");
        var btn = document.getElementById("rd-btn-historial");
        if (btn) btn.setAttribute("aria-expanded", "true");
        var cerrar = $("[data-rd-bit-cerrar]");
        if (cerrar) { try { cerrar.focus(); } catch (e) { } }
        sincronizarCapas();
    }

    function cerrarBitPanel() {
        var velo = $("[data-rd-bit-velo]");
        if (velo) velo.hidden = true;
        document.body.classList.remove("rd-bit-panel-abierto");
        var btn = document.getElementById("rd-btn-historial");
        if (btn) btn.setAttribute("aria-expanded", "false");
        sincronizarCapas();
    }

    function enlazarBitPanel() {
        var btn = document.getElementById("rd-btn-historial");
        if (btn && !btn.__rdBitPanel) {
            btn.__rdBitPanel = true;
            btn.addEventListener("click", function (ev) {
                ev.preventDefault();
                if (bitPanelAbierto()) cerrarBitPanel(); else abrirBitPanel();
            });
        }
        var velo = $("[data-rd-bit-velo]");
        if (velo && !velo.__rdBitPanel) {
            velo.__rdBitPanel = true;
            velo.addEventListener("click", cerrarBitPanel);
        }
        var cerrar = $("[data-rd-bit-cerrar]");
        if (cerrar && !cerrar.__rdBitPanel) {
            cerrar.__rdBitPanel = true;
            cerrar.addEventListener("click", cerrarBitPanel);
        }
        if (!window.__rdBitPanelEsc) {
            window.__rdBitPanelEsc = true;
            document.addEventListener("keydown", function (ev) {
                if (ev.key === "Escape" && bitPanelAbierto()) cerrarBitPanel();
            });
            window.addEventListener("resize", function () {
                var b = document.getElementById("rd-btn-historial");
                if (b) b.hidden = !bitPanelModo();
                if (!bitPanelModo() && document.body.classList.contains("rd-bit-panel-abierto")) {
                    cerrarBitPanel();
                }
            });
            var b0 = document.getElementById("rd-btn-historial");
            if (b0) b0.hidden = !bitPanelModo();
        }
    }

    function drawerEstaAbierto() {
        var d = $("#rd-drawer");
        return !!(d && d.classList.contains("is-abierto"));
    }

    /* Oculta el aviso de instalación mientras otra capa esté encima.
       No lo descarta ni lo marca como rechazado: al cerrar el menú o el
       emergente vuelve a estar disponible si corresponde. */
    function sincronizarCapas() {
        var instalar = document.getElementById("rd-instalar-modal");
        /* v17.53: si el aviso de instalación no existe en esta página, la
           sincronización de notificaciones DEBE correr igual. Antes el
           `return` temprano también la saltaba y las notificaciones podían
           volver a mostrarse con el menú o un modal abiertos. */
        if (instalar) {
            var tapado = hayModalAbierto() || drawerEstaAbierto();
            if (tapado) {
                if (!instalar.hidden) {
                    instalar.hidden = true;
                    instalar.__rdOcultoPorCapa = true;
                }
            } else if (instalar.__rdOcultoPorCapa) {
                /* Se reabre SOLO si fue la capa la que lo escondió y la app no
                   está instalada. Nunca se reabre si el usuario lo descartó. */
                instalar.__rdOcultoPorCapa = false;
                if (!estaInstalada() && !descartadoEnSesion()) {
                    mostrarModalInstalar(true);
                }
            }
        }
        /* Misma compuerta para las notificaciones operativas: al abrir menú
           o modal quedan ocultas (también la burbuja minimizada). */
        sincronizarVisibilidadNotificaciones();
    }

    function abrirDrawer() {
        var d = $("#rd-drawer");
        var v = $("#rd-drawer-velo");
        var b = $("#rd-btn-menu");
        if (!d) return;
        /* Con un emergente abierto, el menú NO se abre: el emergente manda.
           Antes ambos podían estar visibles a la vez y se apilaban los fondos. */
        if (hayModalAbierto()) return;
        pintarCola();
        d.classList.add("is-abierto");
        d.setAttribute("aria-hidden", "false");
        document.body.classList.add("rd-drawer-abierto");
        if (v) { v.hidden = false; requestAnimationFrame(function () { v.classList.add("is-visible"); }); }
        if (b) b.setAttribute("aria-expanded", "true");
        sincronizarCapas();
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
        document.body.classList.remove("rd-drawer-abierto");
        if (v) {
            v.classList.remove("is-visible");
            setTimeout(function () { v.hidden = true; }, 200);
        }
        if (b) { b.setAttribute("aria-expanded", "false"); b.focus(); }
        sincronizarCapas();
    }

    /* Cierra el menú solo si está abierto. Se llama al abrir un emergente:
       antes el menú y el emergente podían quedar visibles a la vez. No mueve
       el foco (lo toma el propio emergente). */
    function cerrarDrawerSiAbierto() {
        if (!drawerEstaAbierto()) return;
        var d = $("#rd-drawer");
        var v = $("#rd-drawer-velo");
        var b = $("#rd-btn-menu");
        if (d) {
            d.classList.remove("is-abierto");
            d.setAttribute("aria-hidden", "true");
        }
        document.body.classList.remove("rd-drawer-abierto");
        if (v) {
            v.classList.remove("is-visible");
            setTimeout(function () { v.hidden = true; }, 200);
        }
        if (b) b.setAttribute("aria-expanded", "false");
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
                /* DOS colas independientes. `sincronizarCola()` solo procesa la
                   de HORAS y retorna de inmediato si está vacía, así que pulsar
                   «Sincronizar ahora» con estados pendientes no hacía NADA
                   aunque el panel mostrara el badge «En cola». La de estados se
                   envía aparte, en cualquier caso. */
                sincronizarCola();
                sincronizarColaEstados().catch(function (error) {
                    console.warn("[Registro diario] No se pudo sincronizar la cola "
                        + "de estados: " + (error && error.message));
                });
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
            if (mismoTajoLista(item.tajo, estado.tajo)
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

    /* ============================================================
       PUENTE «HORAS OPERATIVAS» → BITÁCORA + ESTACIONES
       ------------------------------------------------------------
       Al cerrar un turno en `?modo=horas` el técnico declara el estado final
       del equipo. Ese dato tiene que llegar a `BomBitacoraEstados` (libro de
       eventos) y a `BomEstaciones` (estado vivo del mapa), pero SOLO cuando
       aporta algo nuevo.

       POR QUÉ NO SIEMPRE. Corregir un horómetro o un comentario del mismo
       turno no es un cambio de estado: si cada MERGE insertara un evento, el
       Historial de estados se llenaría de filas «Operativo → Operativo» sin
       significado y el mapa dispararía avisos por nada.

       TRES CASOS (ver `decidirPuenteEstadoHoras`):
         A) Sin cambio real            → solo `BomRegistrosForm`.
         B) Cambio real, día en curso  → registro + 1 evento append-only.
         C) Sin red                    → cola local consolidada por clave.

       COMPUERTA DE FECHA. Editar un turno pasado NO toca el estado vivo: el
       estado de `BomEstaciones` describe la operación de HOY, y reescribirlo
       con un dato de ayer dejaría el mapa mintiendo. En fechas históricas se
       guarda únicamente en `BomRegistrosForm`.
       ============================================================ */

    /* Estado vigente de una bomba para comparar: memoria viva + cola local.
       La cola manda porque es el último dato que el técnico declaró y aún no
       ha viajado a SharePoint. */
    function estadoVigenteParaDelta(codigo) {
        var cod = String(codigo || "").trim();

        /* 1) Cola offline de estados: si hay algo pendiente, es lo último. */
        var pendientes = leerColaEstados();
        var masNuevo = null;
        pendientes.forEach(function (it) {
            if (String(it.bomba) !== cod) return;
            var ms = new Date(it.fechaHora || it.guardadoEn || 0).getTime();
            if (isNaN(ms)) ms = 0;
            if (!masNuevo || ms >= masNuevo.ms) {
                masNuevo = { ms: ms, estado: it.estado,
                    motivo: it.motivoDown || it.motivoStandby || "" };
            }
        });
        if (masNuevo) return masNuevo;

        /* 2) Cola de horas: un cierre sin enviar también declaró un estado. */
        var masNuevoHoras = null;
        (cola.items || []).forEach(function (it) {
            if (String(it.bomba) !== cod) return;
            var ms = new Date(it.actualizadoEn || it.guardadoEn || 0).getTime();
            if (isNaN(ms)) ms = 0;
            if (!masNuevoHoras || ms >= masNuevoHoras.ms) {
                masNuevoHoras = { ms: ms, estado: it.estado,
                    motivo: it.codigoDown || it.codigoStandby || "" };
            }
        });
        if (masNuevoHoras) return masNuevoHoras;

        /* 3) Veredicto vigente en memoria (`BomEstaciones` + bitácora +
              formulario, ya fusionados por `getEstadoVigentePorBomba`). */
        var v = (estado.estadosPorBomba || {})[cod];
        if (v && v.estado) {
            return {
                ms: new Date(v.cuando || 0).getTime() || 0,
                estado: v.estado,
                motivo: v.motivoDown || v.motivoStandby || ""
            };
        }

        /* 4) Respaldo: el equipo del modelo del tajo activo. */
        var equipo = null;
        (estado.bombas || []).forEach(function (x) {
            if (x.codigo === cod) equipo = x;
        });
        if (equipo && normalizarEstado(equipo.estado) !== "sin estado") {
            return { ms: 0, estado: equipo.estado, motivo: equipo.estadoMotivo || "" };
        }

        return { ms: 0, estado: "", motivo: "" };
    }

    /* Motivo normalizado: en Operativo no hay causa que comparar. */
    function motivoNormalizado(estadoTxt, motivo) {
        var n = normalizarEstado(estadoTxt);
        if (n !== "down" && n !== "standby") return "";
        return String(motivo == null ? "" : motivo).trim();
    }

    /* Decide si hay algo que puentear. Devuelve el motivo de la decisión para
       poder registrar por consola sin adivinar. */
    function decidirPuenteEstadoHoras(codigo, datos, fechaOperativa) {
        var historica = esFechaHistorica(fechaOperativa);
        var nuevoEstado = String(datos.estado || "").trim();
        var nuevoMotivo = motivoNormalizado(nuevoEstado,
            datos.codigoDown || datos.codigoStandby || "");

        var vig = estadoVigenteParaDelta(codigo);
        var vigEstado = String(vig.estado || "").trim();
        var vigMotivo = motivoNormalizado(vigEstado, vig.motivo);

        var nNuevo = normalizarEstado(nuevoEstado);
        var nVig = normalizarEstado(vigEstado);

        /* Regla pedida: cambia si el estado es distinto, o si —siendo
           Standby/Down— la causa también cambió. Un `Operativo` nunca cambia
           por motivo: no tiene causa que explicar. */
        var huboCambio = (nNuevo !== nVig)
            || (nNuevo !== "operativo" && nuevoMotivo !== vigMotivo);

        return {
            huboCambio: huboCambio,
            historica: historica,
            /* El puente solo aplica al día operativo EN CURSO. */
            puente: huboCambio && !historica,
            estadoVigente: vigEstado,
            motivoVigente: vigMotivo,
            estadoNuevo: nuevoEstado,
            motivoNuevo: nuevoMotivo,
            nVigente: nVig,
            nNuevo: nNuevo
        };
    }

    /* Clave de deduplicación del evento de bitácora del puente: una sola por
       bomba, día operativo y turno. Dos ediciones offline del mismo turno se
       consolidan en un único evento. */
    function claveEventoPuente(codigo, fechaOperativa, turno) {
        return "BT-H|" + String(codigo) + "|" + String(fechaOperativa || "")
            + "|" + normalizarTurno(turno);
    }

    /* Texto de observaciones del evento de bitácora. Si el técnico no escribió
       nada y venimos de un MERGE, se deja una nota discreta que explique por
       qué existe ese evento. */
    function observacionesEventoPuente(datos, esEdicion) {
        var obs = String(datos.observaciones || "").trim();
        if (obs) return obs;
        return esEdicion ? "Actualizado desde Horas operativas" : "";
    }

    /* Escribe el evento en `BomBitacoraEstados`. Reutiliza el mismo camino que
       «Reportar estado» (`guardarEventoEstado`) para no duplicar lógica de
       cola, avisos, transición y notificación entre pestañas. */
    function puentearEstadoDesdeHoras(codigo, datos, decision, esEdicion, bomba) {
        var cod = String(codigo);
        var ahora = new Date().toISOString();
        var turno = normalizarTurno(datos.turno || estado.turno);
        var tajoNombre = estado.tajo;

        var evento = {
            bomba: cod,
            tajo: tajoNombre,
            estacion: cod,
            estado: decision.estadoNuevo,
            /* Transición real para el Historial: el estado que tenía ANTES
               de este cierre de turno. */
            previo: decision.estadoVigente || "",
            motivoStandby: decision.nNuevo === "standby" ? decision.motivoNuevo : "",
            motivoDown: decision.nNuevo === "down" ? decision.motivoNuevo : "",
            observaciones: observacionesEventoPuente(datos, esEdicion),
            tecnico: estado.tecnico || "",
            turnoRef: turno,
            fechaHora: ahora,
            /* Marca de origen: el evento nació de un cierre de horas, no de un
               botón de «Reportar estado». El historial lo muestra igual. */
            origenEvento: "horas",
            claveEvento: claveEventoPuente(cod, fechaOperativaDeCaptura(), turno)
        };

        /* `guardarEventoEstado` ya resuelve: reflejo optimista, cola si no hay
           red, `rd_bit_previos_v1` y aviso a otras pestañas. */
        return guardarEventoEstado(evento).then(function (res) {
            /* Se espera TAMBIÉN al `MERGE` de `BomEstaciones` antes de dejar
               correr el flujo: si el aviso a las otras pestañas sale antes de
               que el estado vivo esté escrito, la relectura trae la fila con
               el estado anterior y el Reporte Base Monitoreo se queda pintando el
               color viejo. */
            return sincronizarEstadoEstacionPromise(cod, decision.estadoNuevo,
                decision.motivoNuevo).then(function () { return res; });
        });
    }

    /* Fecha operativa de la captura en curso (la que el técnico tiene en el
       selector), no la de hoy: es la que da la clave de deduplicación. */
    function fechaOperativaDeCaptura() {
        return fechaOperativaISO(estado.fecha);
    }

    /* Actualiza `BomEstaciones.Estado` de la bomba. Se busca el Id real de la
       fila cruzando el código contra `Title` con el mismo extractor que usa
       la app, para no depender de una caché de geometría.
       Devuelve SIEMPRE una promesa que resuelve (nunca rechaza): el estado
       vivo es contexto, no debe tumbar el cierre de horas. */
    function sincronizarEstadoEstacionPromise(codigo, estadoNuevo, motivo) {
        var api = window.SPApi;
        var cod = String(codigo || "").trim();
        if (!api || !cod || typeof api.getEstacionesBombeo !== "function"
            || typeof api.actualizarEstadoEstacion !== "function") {
            return Promise.resolve(false);
        }
        if (navigator.onLine === false) return Promise.resolve(false);

        var nEstado = normalizarEstado(estadoNuevo);
        /* `BomEstaciones` usa minúsculas: operativo | standby | down. */
        if (!nEstado || nEstado === "sin estado") return Promise.resolve(false);

        return api.getEstacionesBombeo().then(function (lista) {
            var fila = (lista || []).filter(function (it) {
                var extraido = typeof api.codigoBombaDeEstacion === "function"
                    ? api.codigoBombaDeEstacion(it)
                    : (typeof api.codigoBombaDeTitulo === "function"
                        ? api.codigoBombaDeTitulo(it.Title)
                        : String(it.Title || "").replace(/\D/g, "").slice(-7));
                return String(extraido) === cod;
            })[0];
            if (!fila || fila.Id == null) return false;
            return api.actualizarEstadoEstacion(fila.Id, nEstado)
                .then(function () { return true; });
        }).catch(function (error) {
            /* El estado vivo es contexto: un fallo aquí no invalida el cierre
               de horas, que ya está guardado en su lista. */
            console.warn("[Registro diario] No se pudo sincronizar BomEstaciones: "
                + ((error && error.message) || error));
            return false;
        });
    }

    function ejecutarGuardadoHoras(modal, boton, b, v) {
        /* REVALIDACIÓN AL GUARDAR (obligatoria).
           La guarda de `abrirModal` protege el clic, pero no cubre: un modal
           que quedó abierto de antes, un cambio de rol en caliente, ni una
           llamada directa. Si la bomba está pendiente de comisionamiento no se
           escribe ni se encola: se avisa y se corta aquí. */
        var comisionHoras = comisionamientoDe(b);
        if (comisionHoras.pendiente) {
            mostrarBloqueoComisionamiento(b, comisionHoras.estadoEstacion);
            return;
        }
        /* CONDICIÓN NO VERIFICABLE. No se asume habilitada: se avisa y se
           conserva TODO lo digitado (no se cierra el modal ni se encola). */
        if (comisionHoras.sinVerificar) {
            mostrarToast("No fue posible verificar el comisionamiento de la bomba "
                + b.codigo + ". Revisa la conexión y vuelve a guardar; lo digitado "
                + "se conserva.", "error");
            return;
        }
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

        /* DECISIÓN DEL PUENTE hacia bitácora y estado vivo.
           Se calcula ANTES de escribir: compara el estado declarado ahora con
           el vigente en memoria + cola. Solo se puentea el día operativo en
           curso y solo si hay cambio real de estado o de causa. */
        var fechaOp = fechaOperativaDeCaptura();
        var decision = decidirPuenteEstadoHoras(b.codigo, v.datos, fechaOp);
        var esEdicion = !!(previo && previo.itemId);

        /* Bandera de confirmación: la pone el `.then` JUSTO al recibir la
           respuesta del servidor. El `.catch` la consulta para distinguir un
           fallo real de escritura de un error ocurrido DESPUÉS de guardar. */
        var guardadoConfirmado = false;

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
            /* MARCA DE ÉXITO, lo primero. Si algo de lo que sigue falla (un
               pintado, el puente, una función ausente), el `.catch` de abajo
               DEBE saber que SharePoint ya confirmó y no puede encolar ni
               decir «no se pudo guardar»: el dato ya está escrito. */
            guardadoConfirmado = true;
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
            sincronizarVisibilidadNotificaciones();

            /* `pintarDiagrama` no toca `vista.zoom` ni `vista.x/y`: el encuadre
               elegido por el usuario se mantiene. `repintarVistaActiva` respeta
               el modo matriz. */
            repintarVistaActiva();
            pintarAvance();
            sincronizarSello();

            /* FECHA HISTÓRICA: el diagrama lee `histCache`, no
               `estado.registros`. Sin releer el corte, el registro recién
               guardado no aparecía hasta recargar la página. Se relee y se
               conserva el registro local mientras SharePoint indexa. */
            if (esFechaHistorica(estado.fecha)) {
                refrescarCorteTrasGuardado({
                    codigo: b.codigo,
                    fecha: estado.fecha,
                    turno: normalizarTurno(estado.turno),
                    estado: v.datos.estado,
                    codigoDown: v.datos.codigoDown || "",
                    codigoStandby: v.datos.codigoStandby || "",
                    guardadoEn: new Date().toISOString()
                });
            }

            /* PUENTE: solo con cambio real y día operativo en curso. Va en
               segundo plano —el cierre de horas ya está confirmado— para no
               retrasar el cierre del modal ni el toast. */
            var puente = Promise.resolve(null);
            if (decision.puente) {
                puente = puentearEstadoDesdeHoras(b.codigo, v.datos, decision, esEdicion, b)
                    .catch(function (error) {
                        console.warn("[Registro diario] No se pudo puentear el estado: "
                            + ((error && error.message) || error));
                        return null;
                    });
            }

            /* El aviso a las demás pestañas sale DESPUÉS del puente: así la
               otra tablet relee cuando el evento de bitácora y el estado vivo
               de `BomEstaciones` ya están escritos, y no con la escritura a
               medio indexar (que la dejaba pintando el color anterior). */
            puente.then(function () { avisarOtrasPestanas(); });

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
            /* YA GUARDADO. El POST se confirmó y el fallo vino después (un
               pintado, el puente, una función ausente). Encolar aquí duplicaría
               el registro y diría «no se pudo guardar» sobre un dato que SÍ
               está en SharePoint. */
            if (guardadoConfirmado) {
                console.error("[Registro diario] Registro guardado, pero falló la "
                    + "actualización de la vista: " + msg);
                repintarVistaActiva();
                mostrarToast("Registro guardado · bomba " + b.codigo
                    + ". Actualiza para ver los cambios.", "ok");
                return;
            }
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

        /* CASO C — sin red: el cierre de horas va a la cola. Si además hubo un
           cambio real de estado en el día operativo en curso, el evento de
           bitácora se encola TAMBIÉN para que `Reporte Base Monitoreo` e `Historial
           de estados` reflejen el cambio ya, con su badge «⏳ En cola».

           `guardarEventoEstado` detecta la falta de red y encola por su cuenta
           con clave por bomba+día+turno: dos ediciones offline del mismo turno
           consolidan un único evento en lugar de duplicarlo al sincronizar. */
        try {
            var fechaOp = fechaOperativaDeCaptura();
            var decision = decidirPuenteEstadoHoras(bomba.codigo, datos, fechaOp);
            if (decision.puente) {
                var esEdicion = !!(estado.registros[bomba.codigo]
                    && estado.registros[bomba.codigo].itemId);
                puentearEstadoDesdeHoras(bomba.codigo, datos, decision, esEdicion, bomba);
            }
        } catch (e) {
            console.warn("[Registro diario] Puente offline no aplicado: " + e.message);
        }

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
        sincronizarVisibilidadNotificaciones();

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

        /* Caché local que el diagrama consulta para pintar el estado.
           `origen: "formulario"` y la hora REAL del envío son
           imprescindibles: con solo `fecha` (la fecha operativa) esta fila
           parecía de medianoche y cualquier evento de bitácora del mismo día
           la tapaba, aunque el cierre de horas fuera posterior.
           OJO: NO se escribe en `estado.estadosPorBomba`. Este mapa es el
           veredicto EN VIVO que compara `decidirPuenteEstadoHoras()` para
           saber si hubo cambio real; sobrescribirlo aquí hacía que el delta se
           midiera contra el estado recién guardado y el puente a bitácora
           nunca detectara el cambio. El veredicto lo actualiza
           `guardarEventoEstado()` cuando el evento se escribe de verdad. */
        var api = window.SPApi;
        if (api && typeof api.invalidarEstados === "function") {
            try { api.invalidarEstados(); } catch (e) { /* no crítico */ }
        }

        /* Se refresca el equipo en el modelo en memoria para que el color, la
           etiqueta y la HORA salgan del dato recién guardado. */
        aplicarEstadoEnModelo(codigo, datos.estado, new Date().toISOString(),
            "formulario", datos.codigoDown || datos.codigoStandby || "");

        /* INVALIDAR EL CORTE HISTÓRICO.
           Con una fecha histórica seleccionada (`esFechaHistorica`), el
           diagrama NO lee `estado.registros`: lee `histCache.porBomba`, que se
           cargó ANTES de este guardado. Sin invalidarlo, el registro recién
           escrito no aparecía hasta refrescar la página entera: el dato estaba
           en SharePoint y el diagrama seguía diciendo «No reportado».
           Se marca la caché como obsoleta y `histEnCurso` se reinicia para que
           la próxima lectura no reutilice una respuesta en vuelo anterior al
           guardado. */
        invalidarCorteHistorico();
        return fila;
    }

    /* Fila recién guardada que el corte todavía no trae. Vive solo en memoria
       y se descarta en cuanto cambia la fecha consultada. */
    var registroLocalReciente = null;

    /* Marca el corte histórico como obsoleto sin borrar la fecha activa: el
       llamador decide cuándo recargar. `cargando: true` evita que el resolutor
       entregue datos viejos mientras la recarga está en curso. */
    function invalidarCorteHistorico() {
        if (!histCache || !histCache.fecha) return;
        histCache.porBomba = {};
        histCache.eventos = [];
        histCache.cargando = true;
        histEnCurso = null;
    }

    /* Relee el corte de la fecha activa y repinta. Se llama TRAS guardar un
       registro con fecha histórica, para que la tarjeta muestre el dato sin
       que el usuario tenga que recargar. `incluirRecienGuardado` permite que
       el guardado local pise al corte mientras SharePoint termina de indexar
       (`BomRegistrosForm` puede tardar unos segundos en devolver la fila). */
    function refrescarCorteTrasGuardado(registroLocal) {
        var fecha = esFechaHistorica(estado.fecha) ? fechaOperativaISO(estado.fecha) : "";
        if (!fecha) {
            repintarVistaActiva();
            return Promise.resolve();
        }
        /* El registro recién guardado se conserva aparte: si la relectura aún
           no lo trae, la tarjeta igual lo muestra. */
        if (registroLocal) registroLocalReciente = registroLocal;
        invalidarCorteHistorico();
        return cargarCorteHistorico(fecha).catch(function () { }).then(function () {
            repintarVistaActiva();
        });
    }

    /* Refleja el estado recién guardado en el modelo en memoria.
       AUDITORÍA v14.75: antes solo se copiaban `estado` y `estadoNorm`, así
       que la tarjeta cambiaba de color pero seguía mostrando la HORA del
       reporte anterior (`estadoFecha` del modelo). Ahora se copian también
       la hora y el origen, para que el sello de tiempo de la tarjeta sea el
       del envío real. */
    function aplicarEstadoEnModelo(codigo, nuevoEstado, cuando, origen, motivo) {
        var tocar = function (x) {
            x.estado = nuevoEstado;
            x.estadoNorm = normalizarEstado(nuevoEstado);
            if (cuando) x.estadoFecha = cuando;
            if (origen) x.estadoOrigen = origen;
            if (motivo != null) {
                x.estadoMotivo = motivo;
                var api = window.SPApi;
                x.estadoMotivoTexto = motivo && api
                    && typeof api.etiquetaMotivo === "function"
                    ? api.etiquetaMotivo(motivo) : "";
            }
        };
        (estado.lineas || []).forEach(function (l) {
            (l.equipos || []).forEach(function (e) {
                if (e.codigo === codigo) tocar(e);
            });
        });
        (estado.bombas || []).forEach(function (b) {
            if (b.codigo === codigo) tocar(b);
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
        "EJEMPLO": "COMUNEROS",
        "ANNEX": "ANNEX",
        /* Patilla Norte y Patilla Sur son dos vistas del MISMO tajo en la
           lista: el Choice de `BomRegistrosForm.TAJO` solo admite PATILLA. */
        "PATILLA": "PATILLA",
        "PATILLA NORTE": "PATILLA",
        "PATILLA SUR": "PATILLA"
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

    function mostrarToast(mensaje, tipo, accion) {
        var caja = $("#rd-toast");
        var txt = $("[data-rd-toast-txt]");
        var ico = caja ? caja.querySelector(".rd-toast-icono") : null;
        if (!caja || !txt) {
            console[tipo === "error" ? "warn" : "log"]("[Registro diario] " + mensaje);
            return;
        }
        /* Acción opcional dentro del toast (v16.30): botón «Reintentar
           habilitación». Se reutiliza un único botón propio para no acumular. */
        var btnAccion = caja.querySelector("[data-rd-toast-accion]");
        if (accion && accion.etiqueta && typeof accion.fn === "function") {
            if (!btnAccion) {
                btnAccion = document.createElement("button");
                btnAccion.type = "button";
                btnAccion.setAttribute("data-rd-toast-accion", "1");
                btnAccion.className = "rd-toast-accion";
                caja.appendChild(btnAccion);
            }
            btnAccion.textContent = accion.etiqueta;
            btnAccion.hidden = false;
            btnAccion.onclick = function (ev) {
                if (ev && ev.stopPropagation) ev.stopPropagation();
                accion.fn();
                cerrarToast();
            };
        } else if (btnAccion) {
            btnAccion.hidden = true;
            btnAccion.onclick = null;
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
            && mismoTajoLista(cache.tajo, estado.tajo)
            && cache.fecha === estado.fecha
            && normalizarTurno(cache.turno || "") === normalizarTurno(estado.turno)) {
            estado.registros = cache.registros;
        }
        var mOff = construirModelo(estado.tajo);
        estado.lineas = mOff.lineas;
        estado.bombas = mOff.bombas;
        estado.cargando = false;
        estado.__lecturaHecha = true;
        pintarBarra();

        if (!mOff.bombas.length) {
            if (!callado) {
                mostrarEstado("vacio", "El tajo " + nombreTajo(estado.tajo)
                    + " no tiene bombas configuradas en CONFIG.geometria.recorridos.");
            }
            /* Sin bombas no habrá diagrama: el esqueleto se retira para no
               dejar cajitas animando indefinidamente. */
            ocultarEsqueletoDiagrama();
            if (estado.modo === "matriz") {
                pintarMatriz();
                refrescarBitacora();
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
            if (!mismoTajoLista(it.tajo, estado.tajo)) return;
            if (it.fecha !== estado.fecha) return;
            if (normalizarTurno(it.turno) !== normalizarTurno(estado.turno)) return;
            aplicarEstadoEnModelo(it.bomba, it.estado);
        });

        /* `mostrarEstado("ok")` es obligatorio: sin él el contenedor del
           diagrama sigue oculto tras un fallo de red y el técnico ve la
           pantalla vacía. Se muestra el diagrama y no un error bloqueante.
           En modo matriz se repinta la matriz para no des-ocultar el
           diagrama por detrás. */
        mostrarEstado("ok", "");
        repintarVistaActiva();
        pintarCola();
        if (!callado) {
            mostrarToast("Sin conexión: trabajando con los datos guardados en el "
                + "dispositivo. Lo que registres quedará en cola.", "aviso");
        }
    }

    /* Descarta las cachés propias de la VISTA (no las de SPApi). Se llama
       cuando se guarda algo: el próximo pintado debe releer.
       `histCache` se conserva si hay un corte histórico activo, porque su
       contenido pertenece a la fecha filtrada y no a «hoy». */
    function invalidarCachesVista() {
        histFormCache = null;
        histFormEnCurso = null;
        /* `histCache` guarda el corte de la FECHA consultada, no el estado en
           vivo: se conserva mientras haya una fecha histórica activa, venga
           del Reporte Base Monitoreo o de la fecha operativa de la captura. */
        if (!modoCorte()) {
            histCache = { fecha: "", porBomba: {}, eventos: [], cargando: false };
        }
        matrizBombasCache = null;
        /* El «último estado reportado» de cada bomba se memoiza sobre las dos
           fuentes de arriba: si alguna cambia, el memo queda obsoleto. Se pone
           en `null` (no en `{}`) para que `ultimoReportado()` lo reconstruya;
           un objeto vacío es truthy y dejaría todas las bombas sin estado. */
        ultimoReportadoCache = null;
    }
    /* Se expone para que el guardado de horas (y de estado) invalide la caché
       de la vista y el próximo pintado relea el cierre recién creado. */
    window.__rdInvalidarVista = invalidarCachesVista;

    function cargarContexto(silencioso) {
        var callado = silencioso === true;
        var mi = ++estado.peticion;
        if (!callado) {
            estado.cargando = true;
            mostrarEstado("cargando", "");
        }

        /* ARRANQUE EN FRÍO: el esqueleto del diagrama se muestra solo si aún
           no hay NADA que enseñar. Con caché hidratada se pinta el dato real
           desde el primer frame y el esqueleto nunca aparece. */
        if (!callado && estado.modo !== "matriz"
            && !estado.lineas.length && !estado.__lecturaHecha) {
            pintarEsqueletoDiagrama();
        }

        /* ESQUELETO AL CAMBIAR DE CONTEXTO (tajo, fecha o turno).
           Antes la pantalla se quedaba «fría» con el diagrama del tajo anterior
           durante 5–7 s hasta que llegaban los datos nuevos, sin ninguna señal
           de que algo estaba pasando. Ahora:
             · se atenúa el diagrama anterior (no se borra: si la lectura falla,
               el técnico sigue viendo el esquema previo),
             · se pone el esqueleto de cajas animadas con la forma del nuevo
               tajo, y
             · se marca el lienzo como «cargando» para lectores de pantalla.
           En un refresco silencioso (tick de 15 s) esto NO se hace: el usuario
           está viendo datos válidos y no hay que parpadear. */
        if (!callado && estado.modo !== "matriz") {
            estado.lineas = [];
            estado.bombas = [];
            mostrarEstado("cargando", "");
            limpiarDiagramaParaCarga();
            pintarEsqueletoDiagrama();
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
            /* Las cachés propias de la VISTA también se tiran: el cierre de
               horas recién guardado debe aparecer en el historial sin esperar
               al siguiente tick, y los conteos de bombas pueden haber
               cambiado. */
            invalidarCachesVista();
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
                        repintarVistaActiva();
                    }).catch(function () { /* la bitácora es opcional */ });
                } catch (e) { /* nunca rompe la carga */ }
            }

            /* Un registro en curso de envío NUNCA se sobrescribe con lo que
               devuelva SharePoint: el ítem en cola manda hasta que su POST
               confirme 200/201. Esto mantiene la insignia «⏳ En cola». */
            (cola.items || []).forEach(function (it) {
                if (!mismoTajoLista(it.tajo, estado.tajo)) return;
                if (it.fecha !== estado.fecha) return;
                if (normalizarTurno(it.turno) !== normalizarTurno(estado.turno)) return;
                delete estado.registros[it.bomba];
            });

            var modelo = construirModelo(estado.tajo);
            estado.lineas = modelo.lineas;
            estado.bombas = modelo.bombas;
            estado.cargando = false;
            /* La primera lectura REAL ya terminó: desde aquí sí se pueden
               mostrar vacíos y errores, y los esqueletos se sustituyen por el
               contenido definitivo en el mismo frame. */
            estado.__lecturaHecha = true;
            pintarBarra();

            /* En modo matriz NO se exige que el tajo activo tenga bombas: la
               matriz muestra todos los tajos. Se pinta y se termina aquí. */
            if (estado.modo === "matriz") {
                guardarCacheContexto();
                mostrarEstado("ok", "");
                /* Lectura exitosa de datos: es la hora que muestra la barra
                   superior, independiente del ciclo de sellos. */
                gate.ultimoChequeo = Date.now();
                pintarFiltrosPanel();
                pintarMatriz();
                pintarActualizado();
                refrescarBitacora().then(function () {
                    resolverEnlaceDirecto();
                });
                return;
            }

            if (!modelo.bombas.length) {
                if (!callado) {
                    mostrarEstado("vacio", "El tajo " + nombreTajo(estado.tajo)
                        + " no tiene bombas configuradas en CONFIG.geometria.recorridos.");
                }
                /* Sin bombas no habrá SVG: el esqueleto se retira para no
                   dejar cajitas animando bajo un aviso de vacío. */
                ocultarEsqueletoDiagrama();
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
            /* Si el fallo ocurre con el esqueleto de cambio de contexto en
               pantalla, hay que retirarlo: dejar cajas animando indefinidamente
               bajo un mensaje de error confunde. */
            ocultarEsqueletoDiagrama();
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

        var btnMontajeVac = $("[data-rd-montaje-acciones]");
        if (btnMontajeVac) {
            btnMontajeVac.addEventListener("click", function () { abrirMontajeEnVacante(); });
        }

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
                /* FECHA HISTÓRICA: además de recargar el contexto, hay que
                   traer a SharePoint los registros de ESE día para que el
                   diagrama resuelva con `resolverEstadoBombaEnFecha()`. Sin
                   esta carga las tarjetas se quedarían con el estado de hoy.
                   Con la fecha de hoy o sin red se mantiene el flujo normal. */
                if (esFechaHistorica(f)) {
                    histCache = { fecha: "", porBomba: {}, eventos: [], cargando: false };
                    histEnCurso = null;
                    cargarCorteHistorico(f).then(function () {
                        cargarContexto();
                        repintarDiagramaSiAplica();
                    });
                } else {
                    histCache = { fecha: "", porBomba: {}, eventos: [], cargando: false };
                    histEnCurso = null;
                    cargarContexto();
                }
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
        /* ENLACE DIRECTO del correo de alertas: `?bomba=<código>&evento=<ID>`.
           Se lee aquí, antes de los primeros pintados, y se resuelve cuando
           el contexto ya tiene datos (ver `cargarContexto`). Solo aplica en
           el Reporte Base de Monitoreo (matriz): es donde vive la ficha. */
        enlaceDirecto = estado.modo === "matriz" ? leerEnlaceDirecto() : null;
        aplicarModo(true);
        pintarConexion();
        pintarVersion();
        pintarUltimoChequeo();
        enlazarDrawer();
        enlazarEventosRed();
        enlazarGate();
        enlazarPestanas();
        enlazarRefresco();
        enlazarLimpieza();
        enlazarModo();
        enlazarMatriz();
        enlazarBitacora();
        enlazarBitPanel();
        enlazarFiltrosPanel();
        pintarFiltrosPanel();
        sonidoActivo = leerPreferencia(CLAVE_SONIDO, true);
        alertasActivas = leerPreferencia(CLAVE_ALERTAS, true);
        pintarAjustes();
        pintarActualizado();
        enlazarAlertas();
        notifIniciar();
        enlazarCierreTurno();
        /* ORDEN CRÍTICO (v17.48): primero se hidrata la última configuración
           CONFIRMADA y solo después se revisa el turno. Antes `revisarCierreTurno()`
           corría con el respaldo (`activo: true`) mientras SharePoint aún no
           había respondido: una tablet podía ejecutar un cierre por turno
           aunque el administrador lo hubiera deshabilitado. */
        cargarConfigCierreGuardada();
        revisarCierreTurno();
        /* v17.51: la configuración local NO confirma la sesión. Se pide de
           inmediato la lectura real de SharePoint; hasta que llegue (o un
           mensaje de otra pestaña que ya la confirmó), `cierreAutorizado()`
           es falso. Así una tablet apagada con `master: true` desactualizado
           no ejecuta ningún cierre antes de la respuesta del servidor. */
        if (!cierreRemoto.confirmado) {
            try { leerConfigCierreRemota(); } catch (e) { /* sin API queda sin confirmar */ }
        }
        /* Si el arranque encuentra una invalidacion activa (por ejemplo
           despues del cierre de sesion de Microsoft 365 y un nuevo inicio de
           sesion con otra cuenta), se comprueba la identidad REAL del
           servidor y, si ya es otro operador, se habilita la operacion. */
        if (sesionOperativaInvalida()) {
            revalidarSesionTrasAutenticacion();
        }
        cargarColaGuardada();

        /* CATÁLOGO DE MOTIVOS (`BomCod`, v15.70).
           Se hidrata PRIMERO desde localStorage (si hay copia) para que los
           desplegables tengan opciones desde el primer instante, incluso sin
           red, y en paralelo se pide la versión de SharePoint. Cuando llega la
           buena, `refrescarCatalogoEnVivo()` repuebla lo que esté abierto sin
           perder lo digitado. */
        cargarCatalogoInicial();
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
            /* El comisionamiento vive en BomEstaciones, no en el JSON del
               mapa: se espera su lectura ANTES del primer pintado para que una
               bomba en proceso no aparezca como comisionada. Si falla, el
               arranque sigue igual. */
            cargarEstadoEstacion().then(function () {
                iniciar();
                setTimeout(intentarSincronizacion, 900);
                setTimeout(arrancarGate, 2500);
            });
            /* Los niveles se leen de BomEstaciones y se repinta cuando llegan:
               la matriz y el diagrama los necesitan y son síncronos. El
               accionamiento sigue el mismo camino. */
            cargarNivelesBomba().then(function () { repintarVistaActiva(); });
            /* Tipo de motor: también se pinta síncrono, así que se repinta al
               llegar. Una sola lectura de BomActivos para todas las bombas. */
            cargarTipoMotorBomba().then(function () { repintarVistaActiva(); });
            return;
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
    var TICK_MS = 10000;          // cadencia de la compuerta
    var MAX_FALLOS = 2;           // fallos seguidos antes de aplicar backoff

    var gate = {
        timer: 0,
        sello: "",                // último sello conocido (AMBAS listas)
        selloPermisos: "",        // sello BomUsers/BomRoles/BomConfig
        firma: "",                // firma de los permisos efectivos vigentes
        fallos: 0,
        detenido: false,          // true tras un 401: no se reintenta solo
        enCurso: false,
        selloCodigos: "",         // sello propio de BomCod (catálogo de motivos)
        ultimoChequeo: 0          // marca de tiempo del último ping exitoso
    };

    /* Cola de re-ejecución del refresco en vivo. `refrescoEnVuelo` es la
       promesa activa; `refrescoPendiente` anota que llegó otra señal mientras
       tanto (dos técnicos escribiendo a la vez, BroadcastChannel + tick). */
    var refrescoEnVuelo = null;
    var refrescoPendiente = false;

    function gatePuedeCorrer() {
        if (gate.detenido) return false;
        if (gate.enCurso) return false;
        if (navigator.onLine === false) return false;
        /* CORTE HISTÓRICO: con una fecha filtrada la vista NO debe refrescarse
           sola. Un tick de 15 s repintaría la matriz con el estado de hoy y
           borraría el día que el usuario está consultando. Se reanuda en
           cuanto se limpia el filtro. */
        if (modoCorte()) return false;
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
        /* PROTECCIÓN try/finally: cualquier excepción —de red, de pintado o
           de un `then` intermedio— debe liberar `enCurso` y reprogramar el
           ciclo. Sin esto, un solo error dejaba el polling congelado hasta
           que alguien pulsara F5. */
        return leerSellos().then(function (s) {
            if (!s) {
                gate.fallos += 1;
                return;
            }
            gate.fallos = 0;
            gate.ultimoChequeo = Date.now();
            pintarUltimoChequeo();
            pintarActualizado();
            /* La vigilancia de PERMISOS va aparte y primero: si a esta persona
               le cambiaron el rol, no tiene sentido refrescar el diagrama para
               luego descubrir que ya no puede escribir. */
            return vigilarPermisos().then(function () {
                /* Primer sello: solo se memoriza, no se recarga (acabamos de
                   cargar el contexto de todas formas). */
                if (!gate.sello) {
                    gate.sello = s.huella;
                    gate.selloCodigos = (s.codigos && s.codigos.huella) || "";
                    return;
                }

                /* CATÁLOGO DE MOTIVOS (`BomCod`, v15.70).
                   Se compara SU sello por separado: agregar o desactivar un
                   código solo debe recargar el catálogo y repoblar los
                   desplegables, NO la matriz, el mapa ni el diagrama. Así el
                   técnico no pierde lo que está digitando. */
                var selloCod = (s.codigos && s.codigos.huella) || "";
                var codigosCambiaron = !!selloCod && selloCod !== (gate.selloCodigos || "");
                if (selloCod) gate.selloCodigos = selloCod;
                if (codigosCambiaron) refrescarCatalogoEnVivo();

                if (s.huella === gate.sello) return;   // nada más cambió
                gate.sello = s.huella;
                /* Cambió: relectura silenciosa, conservando zoom y pan, y aviso
                   discreto con el detalle de qué se movió. */
                return refrescarSilenciosoConAviso();
            });
        })
            .catch(function (error) {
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
            })
            .then(function () {
                gate.enCurso = false;
            }, function () {
                gate.enCurso = false;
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
        var codigos = listas.codigos || "";
        var tareas = [api.getSelloLista(listaRegistros())];
        if (estaciones) tareas.push(api.getSelloLista(estaciones));
        /* La compuerta de 30 s también vigila los cambios de estado en vivo:
           sin esto un `Down` reportado desde otro celular no cambia el color
           hasta que alguien recarga a mano. */
        if (bitacora) tareas.push(api.getSelloLista(bitacora));
        /* v15.70: el catálogo de motivos (`BomCod`) también se vigila. Agregar
           o desactivar un código en SharePoint debe reflejarse sin recargar la
           página y sin publicar la aplicación. */
        if (codigos) tareas.push(api.getSelloLista(codigos));
        return Promise.all(tareas).then(function (r) {
            if (!r[0]) return null;
            var huella = "REG:" + r[0].huella;
            if (r[1]) huella += "|EST:" + r[1].huella;
            if (r[2]) huella += "|BIT:" + r[2].huella;
            if (r[3]) huella += "|COD:" + r[3].huella;
            return {
                huella: huella,
                registros: r[0],
                estaciones: r[1] || null,
                bitacora: r[2] || null,
                codigos: r[3] || null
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
        /* COLA DE RE-EJECUCIÓN: si llega otra señal (BroadcastChannel,
           visibilitychange, botón refrescar) mientras hay una lectura en
           vuelo, NO se descarta: se anota y se relanza al terminar. Descartarla
           con `return` perdía el segundo cambio cuando dos técnicos escribían
           casi al mismo tiempo. */
        if (refrescoEnVuelo) {
            refrescoPendiente = true;
            return refrescoEnVuelo;
        }
        var antes = instantaneaDiagrama();
        refrescoEnVuelo = cargarContexto(true).then(function () {
            avisarCambios(antes);
            /* En modo matriz, cualquier refresco (compuerta de 10 s,
               BroadcastChannel o visibilitychange) repinta las celdas y los
               KPIs sin recargar. `cargarContexto` ya dejó `estadosPorBomba`
               fresco, así que el color sale del veredicto vigente. */
            if (estado.modo === "matriz") {
                pintarMatriz();
                refrescarBitacora();
                pintarActualizado();
            }
        }).catch(function () {
            /* el tick nunca debe romper la vista */
        }).then(function () {
            refrescoEnVuelo = null;
            if (!refrescoPendiente) return;
            refrescoPendiente = false;
            /* 300 ms: SharePoint necesita un instante para indexar dos
               escrituras simultáneas antes de que la relectura las vea. */
            return new Promise(function (resolver) {
                window.setTimeout(function () {
                    refrescarSilenciosoConAviso().then(resolver, resolver);
                }, 300);
            });
        }, function () {
            refrescoEnVuelo = null;
        });
        return refrescoEnVuelo;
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
        /* Con la capa de alertas disponible, el aviso lo da la tarjeta
           flotante estilo SweetAlert desde `evaluarAlertasBitacora()` (borde
           semántico, causa, transición y autocierre). Este toast genérico
           solo queda como respaldo cuando las alertas están desactivadas o
           el HTML no trae la capa. */
        var capaAlerta = document.getElementById("rd-alerta");
        if (alertasActivas && capaAlerta) return;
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
    /* El ciclo automático SOLO corre en primer plano. Con la pestaña oculta o
       la app minimizada no se pide nada a SharePoint: evita el HTTP 429 por
       límite de peticiones y el gasto de batería de las tablets. Al volver,
       `visibilitychange` / `online` disparan la comprobación inmediata. */
    function gateProgramar() {
        if (gate.detenido) return;
        if (gate.timer) clearTimeout(gate.timer);
        var espera = TICK_MS * (gate.fallos >= MAX_FALLOS ? 3 : 1);
        gate.timer = setTimeout(function () {
            gate.timer = 0;
            /* Cada vuelta se revalida el estado de visibilidad: si está
               oculta, se reprograma sin hacer ninguna petición. */
            if (document.hidden === true) {
                gateProgramar();
                return;
            }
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

    /* Aviso cruzado entre pestañas del mismo navegador.
       Si se guarda en «Reportar estado» o en «Horas operativas», la otra
       pestaña (o el mapa) no debe esperar al tick: al recibir el aviso se
       invalidan los cachés y se recalcula el estado vigente sin recargar.
       Se escuchan los dos caminos: `storage` (lo emite otra pestaña) y el
       `BroadcastChannel` cuando existe. */
    function alCambiarDatosExternos() {
        try {
            var api = window.SPApi;
            if (api && typeof api.invalidarTodo === "function") api.invalidarTodo();
        } catch (e) { /* la invalidación nunca debe romper la vista */ }
        gate.sello = "";
        gate.fallos = 0;
        refrescarSilenciosoConAviso();
        if (gate.detenido) return;
        gateProgramar();
    }

    function enlazarPestanas() {
        if (window.__rdPestanas) return;
        window.__rdPestanas = true;
        window.addEventListener("storage", function (ev) {
            if (!ev || ev.key !== "bombeo-sync-aviso") return;
            alCambiarDatosExternos();
        });
        /* v17.51: otra pestaña agregó/confirmó una notificación operativa.
           Esta pestaña NO debe sonar ni mostrar el aviso (belongs a la vista
           matriz activa y despejada, que es la que origina el evento); solo
           recarga su propia pila y, si está en matriz, repinta sin sonido.
           Se evita además el bucle en una segunda pestaña que solo escucha. */
        window.addEventListener("storage", function (ev) {
            if (!ev || !ev.key) return;
            try {
                if (ev.key.indexOf(CLAVE_NOTIF) !== 0) return;
                if (ev.key !== claveStorageNotif()) return;
                notifCargar();
                if (estado.modo === "matriz") notifPintar();
                else sincronizarVisibilidadNotificaciones();
            } catch (e) { /* sin almacenamiento no hay sincronización que hacer */ }
        });
        try {
            if (typeof BroadcastChannel === "function" && !canalPestanas) {
                canalPestanas = new BroadcastChannel("bombeo-estado-sync");
                canalPestanas.onmessage = function (ev) {
                    var d = ev && ev.data ? ev.data : {};
                    if (!d || d.tipo !== "datos-cambiados") return;
                    alCambiarDatosExternos();
                };
            }
        } catch (e) { /* sin canal se queda el evento storage */ }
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
            /* Al volver a primer plano el ciclo estaba en pausa: se relanza
               de inmediato para que las celdas y el historial no se queden con
               el dato de hace minutos. */
            if (document.hidden === true) return;
            gate.fallos = 0;
            gateProgramar();
            gateTick();
        }
        document.addEventListener("visibilitychange", function () {
            if (document.visibilityState !== "visible") {
                /* Oculta: se cancela el temporizador pendiente. Se reprograma
                   sola al volver. */
                detenerGate();
                return;
            }
            comprobarYa();
        });
        window.addEventListener("focus", comprobarYa);
        /* Un 401 deja la compuerta detenida; al recuperar red se reintenta. */
        window.addEventListener("online", function () {
            gate.detenido = false;
            gate.fallos = 0;
            arrancarGate();
            if (document.hidden !== true) gateTick();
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
                    /* `dato` (error del servidor) se reintenta como la red:
                       no se muestra «sesión expirada» por un HTTP 4xx/5xx. */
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

    /* Claves de localStorage que NUNCA deben borrarse: cola de envíos
       pendientes, identidad y rol del usuario. La recarga forzada no las toca
       en ningún punto (solo cachés y Service Worker), pero se toma una copia
       antes por si otro código del arranque hiciera un `clear()` accidental:
       en ese caso se restauran tal cual estaban. */
    var LS_INTOCABLES = ["rd_cola_offline_v1", "rd_usuario_v1", "rd_rol_v1"];

    /* Copia (solo lectura) de las claves intocables. */
    function capturarDatosCriticos() {
        var copia = {};
        try {
            if (!window.localStorage) return copia;
            LS_INTOCABLES.forEach(function (k) {
                var v = null;
                try { v = window.localStorage.getItem(k); } catch (e) { v = null; }
                if (v !== null && v !== undefined) copia[k] = v;
            });
        } catch (e) { /* sin localStorage no hay nada que proteger */ }
        return copia;
    }

    /* Restaura las claves que hubieran desaparecido. Solo escribe si el valor
       actual difiere, así que es idempotente y nunca pisa cambios legítimos. */
    function restaurarDatosCriticos(copia) {
        if (!copia) return;
        try {
            if (!window.localStorage) return;
            Object.keys(copia).forEach(function (k) {
                var actual = null;
                try { actual = window.localStorage.getItem(k); } catch (e) { actual = null; }
                if (actual === null || actual === undefined || actual === "") {
                    try { window.localStorage.setItem(k, copia[k]); } catch (e) { /* cuota/privado */ }
                }
            });
        } catch (e) { /* nada que hacer */ }
    }

    /* Borra SOLO las cachés de esta aplicación (Cache API).
       Devuelve una promesa que resuelve con el número de cachés eliminadas.

       v17.47 — ANTES borraba TODAS las cachés del origen (`caches.keys()` sin
       filtrar). El origen es el del sitio de SharePoint: cualquier otra app
       de la Intranet con Service Worker veía su caché destruida por abrir
       Registro Diario y pulsar recargar. Ahora solo se tocan las tres cachés
       propias y, de las de teselas del mapa, SOLO se eliminan si se pide
       explícitamente (`incluirTiles`), porque son descargas caras que el
       técnico necesita sin conexión.

       `localStorage` y `sessionStorage` NO se tocan nunca: la cola offline
       (`rd_cola_offline_v1`), el usuario (`rd_usuario_v1`) y el rol
       (`rd_rol_v1`) sobreviven. */
    var CACHES_PROPIAS_RD = ["bombeo-rd-v1", "bombeo-rd-shell-v1"];
    var CACHE_TILES_RD = "bombeo-tiles-v1";

    function borrarTodasLasCaches(incluirTiles) {
        try {
            if (!window.caches || typeof window.caches.keys !== "function") {
                return Promise.resolve(0);
            }
            var permitidas = CACHES_PROPIAS_RD.slice();
            if (incluirTiles === true) permitidas.push(CACHE_TILES_RD);
            return window.caches.keys().then(function (nombres) {
                if (!nombres || !nombres.length) return 0;
                var objetivo = nombres.filter(function (n) {
                    return permitidas.indexOf(n) !== -1;
                });
                if (!objetivo.length) return 0;
                return Promise.all(objetivo.map(function (n) {
                    return window.caches.delete(n).then(function (ok) { return ok ? 1 : 0; })
                        .catch(function () { return 0; });
                })).then(function (res) {
                    return res.reduce(function (a, b) { return a + b; }, 0);
                });
            }).catch(function () { return 0; });
        } catch (e) {
            return Promise.resolve(0);
        }
    }

    /* Fuerza la actualización del Service Worker:
         1. `getRegistrations()` + `reg.update()` en CADA registro, para que el
            navegador vuelva a bajar el `sw-*.js` del servidor.
         2. Si queda un SW en estado `waiting` (versión nueva instalada pero
            retenida), se le envía `{type:'SKIP_WAITING'}`. El SW escucha ese
            mensaje y ejecuta `skipWaiting()` + `clients.claim()`, así la
            versión nueva toma el control sin cerrar la PWA.
       Devuelve cuántos registros se actualizaron. */
    function forzarActualizacionSW() {
        try {
            if (!navigator.serviceWorker
                || typeof navigator.serviceWorker.getRegistrations !== "function") {
                return Promise.resolve(0);
            }
            return navigator.serviceWorker.getRegistrations().then(function (regs) {
                if (!regs || !regs.length) return 0;
                return Promise.all(regs.map(function (reg) {
                    /* El `waiting` se avisa ANTES del update: si el navegador lo
                       promueve durante el update, el mensaje ya está enviado. */
                    try {
                        if (reg.waiting && typeof reg.waiting.postMessage === "function") {
                            reg.waiting.postMessage({ type: "SKIP_WAITING" });
                        }
                    } catch (e) { /* un registro ajeno no debe romper el bucle */ }

                    const upd = (reg && typeof reg.update === "function")
                        ? reg.update().catch(function () { return null; })
                        : Promise.resolve(null);

                    return upd.then(function () {
                        /* Tras el update puede aparecer un `waiting` nuevo. */
                        try {
                            if (reg.waiting && typeof reg.waiting.postMessage === "function") {
                                reg.waiting.postMessage({ type: "SKIP_WAITING" });
                            }
                        } catch (e) { /* idem */ }
                        return 1;
                    });
                })).then(function (res) {
                    return res.reduce(function (a, b) { return a + b; }, 0);
                });
            }).catch(function () { return 0; });
        } catch (e) {
            return Promise.resolve(0);
        }
    }

    function recargaForzada() {
        if (mantener.disparado) return;
        mantener.disparado = true;

        if (navigator.onLine === false) {
            cancelarMantener();
            mostrarToast("Sin conexión: la actualización necesita red para "
                + "descargar archivos nuevos. No se recargó para no perder la vista.",
                "aviso");
            setTimeout(function () { mantener.disparado = false; }, 1200);
            return;
        }

        /* Cachés en memoria de la capa REST (no toca localStorage). */
        var api = window.SPApi;
        try {
            if (api && typeof api.invalidarTodo === "function") api.invalidarTodo();
        } catch (e) { /* opcional */ }
        /* Las filas de `BomRegistrosForm` también se releen: una recarga
           forzada debe traer los cierres recién creados. */
        histFormCache = null;
        histFormEnCurso = null;

        mostrarToast("Actualizando a la última versión…", "aviso");

        /* Blindaje: copia de la cola offline, el usuario y el rol ANTES de
           empezar. Si algo del proceso los perdiera, se restauran al volver. */
        var copiaCritica = capturarDatosCriticos();

        /* Secuencia: cachés → Service Worker → recarga limpia desde red.
           En NINGÚN paso se toca `localStorage`: la cola offline
           (`rd_cola_offline_v1`), el usuario (`rd_usuario_v1`) y el rol
           (`rd_rol_v1`) sobreviven intactos a la recarga forzada. */
        borrarTodasLasCaches()
            .then(function () { return forzarActualizacionSW(); })
            .then(function () {
                restaurarDatosCriticos(copiaCritica);
                /* Recarga limpia conservando la ruta y los parámetros actuales
                   (`?modo=estado`, `?modo=horas`). El parámetro temporal `_v`
                   obliga a la PWA a pedir HTML, JS y CSS frescos al servidor y
                   se limpia al arrancar con `history.replaceState`. */
                try {
                    var u = new URL(window.location.href);
                    u.searchParams.set("_v", String(Date.now()));
                    window.location.replace(u.toString());
                } catch (e) {
                    window.location.reload();
                }
            })
            .catch(function () {
                /* Ante cualquier fallo de la secuencia, nunca se deja la vista
                   colgada: se recarga igual. */
                try { window.location.reload(); } catch (e) { /* sin acción */ }
            });
    }

    /* ============================================================
       LIMPIAR CACHÉ Y ACTUALIZAR (v17.47)
       ------------------------------------------------------------
       Acción explícita, con UN toque, dentro de Ajustes del menú. Antes
       solo existía la pulsación de 3 s del botón de la cabecera, que en
       la tablet no era fiable.

       Pasos REALES (no simulados): cada uno espera a que la operación
       termine antes de marcar el siguiente. Si algo falla, se informa y
       se permite reintentar; nunca se muestra un éxito falso.

       DATOS: no se toca localStorage ni sessionStorage. La cola offline
       (`rd_cola_offline_v1`), el usuario (`rd_usuario_v1`) y el rol
       (`rd_rol_v1`) sobreviven. Solo se borran las cachés PROPIAS de esta
       app (ver `borrarTodasLasCaches`).
       ============================================================ */

    var limpieza = { enCurso: false };

    function pasoLimpieza(txt, detalle) {
        var el = document.getElementById("rd-limpieza-paso");
        if (el) {
            el.textContent = txt;
            el.setAttribute("data-paso", txt);
        }
        var d = document.getElementById("rd-limpieza-detalle");
        if (d && detalle != null) d.textContent = detalle;
    }

    function pintarProgresoLimpieza(n) {
        var barra = document.getElementById("rd-limpieza-barra");
        if (barra) barra.style.width = Math.max(0, Math.min(100, n)) + "%";
    }

    function abrirModalLimpieza() {
        var modal = $("[data-rd-modal]");
        if (!modal) return;
        cerrarDrawerSiAbierto();
        modal.innerHTML = ''
            + '<div class="rd-modal-caja rd-modal-caja-estado rd-modal-caja-limpieza" role="document">'
            + '  <div class="rd-modal-head">'
            + '    <div class="rd-modal-head-txt">'
            + '      <h2 class="rd-modal-titulo">Limpiar caché y actualizar</h2>'
            + '      <p class="rd-modal-meta">Se descargarán nuevamente los archivos de la aplicación. '
            + 'Tus reportes pendientes y configuraciones se conservarán.</p>'
            + '    </div>'
            + '    <button type="button" class="rd-modal-cerrar" data-rd-limpieza-cerrar '
            + 'aria-label="Cerrar"><i class="fas fa-times" aria-hidden="true"></i></button>'
            + '  </div>'
            + '  <div class="rd-modal-cuerpo">'
            + '    <div class="rd-limpieza-cuerpo">'
            + '      <p class="rd-limpieza-paso" id="rd-limpieza-paso">Listo para actualizar</p>'
            + '      <div class="rd-limpieza-pista"><span class="rd-limpieza-barra" '
            + 'id="rd-limpieza-barra"></span></div>'
            + '      <p class="rd-limpieza-detalle" id="rd-limpieza-detalle"></p>'
            + '    </div>'
            + '  </div>'
            + '  <div class="rd-modal-pie">'
            + '    <button type="button" class="rd-btn rd-btn-secundario" '
            + 'data-rd-limpieza-cancelar>Cancelar</button>'
            + '    <button type="button" class="rd-btn rd-btn-primario" '
            + 'id="rd-limpieza-aceptar" data-rd-limpieza-aceptar>Limpiar y actualizar</button>'
            + '  </div>'
            + '</div>';
        modal.hidden = false;
        modal.removeAttribute("aria-hidden");
        cerrarDrawerSiAbierto();
        document.body.classList.add("rd-modal-abierto");
        sincronizarCapas();
        var aceptar = document.getElementById("rd-limpieza-aceptar");
        if (aceptar) aceptar.focus();
    }

    function cerrarModalLimpieza() {
        if (limpieza.enCurso) return;
        cerrarModalEstado();
    }

    /* Ejecuta la secuencia REAL. Cada paso espera a su operación. */
    function ejecutarLimpieza() {
        if (limpieza.enCurso) return;
        limpieza.enCurso = true;
        var aceptar = document.getElementById("rd-limpieza-aceptar");
        var cancelar = document.querySelector("[data-rd-limpieza-cancelar]");
        if (aceptar) { aceptar.disabled = true; aceptar.textContent = "Actualizando…"; }
        if (cancelar) cancelar.disabled = true;

        pintarProgresoLimpieza(4);
        pasoLimpieza("Verificando conexión", "");

        /* 1) Conexión. Sin red no se puede descargar nada: se informa y se
           conserva la app operativa con los archivos disponibles. */
        if (navigator.onLine === false) {
            return falloLimpieza("Sin conexión: no se pueden descargar archivos nuevos. "
                + "La aplicación sigue disponible con lo que ya está en el dispositivo.");
        }

        /* 2) Versión disponible en el servidor. Se lee el HTML actual sin
           caché y se extrae el `?v=` del script de la vista. */
        pasoLimpieza("Comprobando versión disponible", "");
        pintarProgresoLimpieza(18);
        var versionAntes = versionActiva();
        var urlHtml = window.location.href.split("#")[0]
            .replace(/[?&]_v=\d+/, "");
        return fetch(urlHtml, { cache: "no-store", credentials: "include" })
            .then(function (r) {
                if (!r.ok) throw new Error("HTTP " + r.status);
                return r.text();
            })
            .then(function (html) {
                var m = /registro-diario\.js\?v=([0-9][0-9.]*)/.exec(html || "");
                var versionServidor = m ? "v" + m[1].replace(/\.$/, "") : "";
                pasoLimpieza("Actualizando archivos",
                    versionServidor
                        ? ("Instalada " + versionAntes + " · disponible " + versionServidor)
                        : "");
                pintarProgresoLimpieza(38);

                /* 3) Archivos: se invalidan las cachés de la capa REST y se
                   borran SOLO las cachés propias de esta app. */
                var api = window.SPApi;
                try {
                    if (api && typeof api.invalidarTodo === "function") api.invalidarTodo();
                } catch (e) { /* opcional */ }
                histFormCache = null;
                histFormEnCurso = null;

                return borrarTodasLasCaches(false);
            })
            .then(function (nCaches) {
                pasoLimpieza("Actualizando caché de la aplicación",
                    nCaches ? (nCaches + " caché(s) propia(s) renovada(s)") : "Sin cachés propias");
                pintarProgresoLimpieza(60);

                /* 4) Service Worker. Si el tenant lo bloquea, el paso no
                   falla: la app sigue funcionando sin SW. */
                return forzarActualizacionSW().catch(function () { return 0; });
            })
            .then(function () {
                pintarProgresoLimpieza(82);
                pasoLimpieza("Recargando aplicación", "");
                /* Copia de seguridad de lo crítico antes de recargar. */
                var copia = capturarDatosCriticos();
                restaurarDatosCriticos(copia);
                setTimeout(function () {
                    try {
                        var u = new URL(window.location.href);
                        u.searchParams.set("_v", String(Date.now()));
                        window.location.replace(u.toString());
                    } catch (e) {
                        try { window.location.reload(); } catch (e2) { /* sin acción */ }
                    }
                }, 320);
            })
            .catch(function (error) {
                falloLimpieza("No se pudo completar la actualización: "
                    + ((error && error.message) || "error de red")
                    + ". La aplicación sigue operativa con los archivos disponibles.");
            });
    }

    function falloLimpieza(mensaje) {
        limpieza.enCurso = false;
        pasoLimpieza("Actualización no completada", mensaje);
        pintarProgresoLimpieza(0);
        var aceptar = document.getElementById("rd-limpieza-aceptar");
        var cancelar = document.querySelector("[data-rd-limpieza-cancelar]");
        if (aceptar) { aceptar.disabled = false; aceptar.textContent = "Reintentar"; }
        if (cancelar) cancelar.disabled = false;
        mostrarToast(mensaje, "error");
    }

    function enlazarLimpieza() {
        var btn = document.getElementById("rd-btn-limpiar-cache");
        if (btn && !btn.__rdEnlazado) {
            btn.__rdEnlazado = true;
            btn.addEventListener("click", function (ev) {
                ev.preventDefault();
                abrirModalLimpieza();
            });
        }
        var modal = $("[data-rd-modal]");
        if (!modal || modal.__rdLimpiezaEnlazada) return;
        modal.__rdLimpiezaEnlazada = true;
        modal.addEventListener("click", function (ev) {
            if (ev.target.closest("[data-rd-limpieza-aceptar]")) {
                ev.preventDefault();
                ejecutarLimpieza();
                return;
            }
            if (ev.target.closest("[data-rd-limpieza-cancelar]")
                || ev.target.closest("[data-rd-limpieza-cerrar]")) {
                ev.preventDefault();
                cerrarModalLimpieza();
            }
        });
    }

    /* Al arrancar, si la URL trae `_v` o `_reload`, se limpian para que
       recargar normalmente no arrastre el parámetro. */
    function limpiarParametroRecarga() {
        try {
            var u = new URL(window.location.href);
            var habia = false;
            if (u.searchParams.has("_v")) { u.searchParams.delete("_v"); habia = true; }
            if (u.searchParams.has("_reload")) { u.searchParams.delete("_reload"); habia = true; }
            if (!habia) return;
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
            var s2 = document.querySelector('script[src*="menu-global.js"]');
            var m2 = s2 && /[?&]v=([0-9][0-9.]*)/.exec(s2.getAttribute("src") || "");
            if (m2) return "v" + m2[1].replace(/\.$/, "");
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
        /* v17.77 — la marca se comparte con el pie del menú global para las
           vistas que no cargan este script (Estado-Activos). */
        if (gate.ultimoChequeo) {
            try {
                window.localStorage.setItem("rd_ultima_verificacion_v1", String(gate.ultimoChequeo));
            } catch (e) { /* sin almacenamiento */ }
        }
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
        // Y nunca encima de otro emergente ni del menú lateral (v17.47).
        var bloqueado = mostrar && (hayModalAbierto() || drawerEstaAbierto());
        m.hidden = !mostrar || estaInstalada() || bloqueado;
    }

    /* La opción del menú lateral solo aparece si la app NO está instalada.
       El botón vive ahora dentro de la sección GESTIÓN, así que esta función
       solo alterna el botón y deja que `reflejarGestion()` decida si la
       sección completa se ve. */
    function mostrarInstalarEnDrawer(mostrar) {
        var btn = document.getElementById("rd-btn-instalar");
        if (!btn) return;
        btn.hidden = !mostrar || estaInstalada();
        reflejarGestion();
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
        /* Cierre por cambio de turno: configuración vigente y reloj de
           pruebas. `__relojPrueba` NO es una opción de operador: no hay
           ningún control en la interfaz que lo use; solo el arnés de pruebas
           lo fija y lo limpia con `null`. */
        cierreConfig: function () { return cfgSesion(); },
        cierreEstado: function () { return estadoCierre(); },
        cierreAutorizado: cierreAutorizado,
        cierreRecargarConfig: leerConfigCierreRemota,
        cierreAplicarConfig: aplicarConfigCierre,
        cierreHistorial: leerHistorialCierres,
        notifSincronizarVisibilidad: sincronizarVisibilidadNotificaciones,
        puedeEjecutarCierreTurno: puedeEjecutarCierreTurno,
        puedeMostrarNotificaciones: puedeMostrarNotificacionesOperativas,
        puedeSonarAlerta: puedeSonarAlertaOperativa,
        cierreProcesarEventoTurno: function () {
            if (!puedeEjecutarCierreTurno()) return false;
            ejecutarCierreTurno(true);
            return cierre.vencido === true;
        },
        cierreDiagnostico: function () {
            var st = estadoCierre();
            var hist = leerHistorialCierres();
            var ult = hist.length ? hist[hist.length - 1] : null;
            var c = cfgSesion();
            return {
                autorizado: cierreAutorizado(),
                master: c.master === true,
                activo: c.activo === true,
                inmediato: c.inmediato === true,
                gracia: c.gracia,
                proximo: (cierreAutorizado() && st)
                    ? ("Turno " + (etiquetaTurnoCierre(st.cierreDefinitivoMs) || "—")
                        + " · " + horaTextoDeMs(st.cierreDefinitivoMs))
                    : "",
                ultimoCierre: ult ? horaTextoDeMs(ult.ms) + " (" + new Date(ult.ms).toLocaleDateString("es-CO", { timeZone: "America/Bogota" }) + ")" : "",
                motivoUltimo: ult ? ult.motivo : ""
            };
        },
        /* Diagnóstico del dispositivo y override para pruebas. */
        dispositivoTablet: dispositivoTablet,
        __tabletPrueba: function (v) {
            tabletPrueba = (v == null) ? null : !!v;
            return tabletPrueba;
        },
        sesionInvalida: sesionOperativaInvalida,
        __relojPrueba: relojPrueba,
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
                origen: permisos.origen,
                cambiarEstadoEnProceso: permisos.cambiarEstadoEnProceso,
                puedeGestionarMontajeYDesmontaje: permisos.puedeGestionarMontajeYDesmontaje === true
            };
        },
        /* ---------- Comisionamiento: verificación en consola ----------
           Permite comprobar la regla completa sin alterar BomUsers:
           `RegistroDiario.comisionamiento("5000339")` devuelve la condición
           persistida, si el usuario actual puede habilitarla y si el
           diagrama la está tratando como pendiente. */
        comisionamiento: function (codigo) {
            var cod = codigoNumerico(codigo);
            var ocupado = null;
            (estado.bombas || []).forEach(function (b) {
                if (codigoNumerico(b.codigo) === cod) ocupado = b;
            });
            var crudo = ocupado ? ocupado.estadoEstacion : "";
            var api = window.SPApi || {};
            return {
                codigo: cod,
                estadoEstacion: crudo || "",
                pendiente: typeof api.esBombaEnProceso === "function"
                    ? api.esBombaEnProceso(crudo) : false,
                puedeComisionar: puedeComisionarAhora(),
                rol: permisos.rol || "",
                enDiagrama: !!ocupado,
                bloqueoHoras: ocupado
                    ? bloqueoComisionamientoHtml(ocupado, "horas") !== "" : false
            };
        },
        /* ---------- Comisionamiento: costura de verificación (v16.28) ----------
           Expone las piezas nuevas para comprobarlas sin tocar SharePoint ni
           bombas reales. Solo lectura/llamada explícita desde consola. */
        comisionamientoPorCodigo: comisionamientoPorCodigo,
        comisionarTrasBitacora: comisionarTrasBitacora,
        sincronizarColaEstados: sincronizarColaEstados,
        reintentarComisionPendiente: reintentarComisionPendiente,
        comisionesPendientes: leerComisionesPendientes,
        estadoEstacionBomba: function (codigo) {
            return (indiceEstadoEstacion() || {})[codigoNumerico(codigo)] || "";
        },
        fijarEstadoEstacion: function (codigo, valor) {
            marcarEstadoEstacionLocal(codigo, valor);
            return (indiceEstadoEstacion() || {})[codigoNumerico(codigo)] || "";
        },
        /* Simula el rol para pruebas de aceptación SIN tocar SharePoint.
           `origen` en el resultado indica si se aplicó en caliente. */
        simularPermisoComision: function (valor) {
            permisos.cambiarEstadoEnProceso = valor === true;
            pintarDiagrama();
            return permisos.cambiarEstadoEnProceso;
        },
        /* Fuerza una relectura del rol (útil en pruebas y tras cambiar la
           fila de BomUsers). */
        recargarPermisos: cargarPermisos,
        /* Igual para el permiso de montaje/desmontaje: permite COMPROBAR el
           recorrido sin permiso (formulario habitual) sin cambiar el rol
           real de SharePoint ni el rol guardado en el dispositivo. */
        simularPermisoMontaje: function (valor) {
            permisos.puedeGestionarMontajeYDesmontaje = valor === true;
            try { reflejarMontajeAcciones(); } catch (e) { /* noop */ }
            return permisos.puedeGestionarMontajeYDesmontaje;
        },
        /* GESTIÓN del drawer: `panel-admin.js` la llama tras decidir si el
           botón de Administración se ve, para ocultar la sección entera
           cuando no queda ningún botón activo. */
        reflejarGestion: reflejarGestion,
        /* Modo matriz: repintado manual (pruebas) y datos del panorama. */
        pintarMatriz: pintarMatriz,
        matriz: function () { return construirMatriz(); },
        /* Toast propio de la vista, para que el panel de administración use
           exactamente el mismo aviso y no un duplicado. */
        toast: mostrarToast,
        /* Notificaciones operativas persistentes (solo lectura/llamada
           explicita desde consola para pruebas). */
        notificaciones: function () {
            notifAsegurarCargado();
            return {
                pendientes: notifEstado.pendientes.slice(),
                atendidas: notifEstado.atendidas.slice(),
                clave: claveStorageNotif()
            };
        },
        notificacionesConfirmar: notifConfirmar,
        notificacionesConfirmarTodas: notifConfirmarTodas,
        notificacionesTemp: function () {
            return notifTemp.filter(function (t) { return !t.saliendo; }).map(function (t) { return t.id; });
        },
        notificacionesTempAgregar: notifTempAgregar,
        notificacionesIniciar: notifIniciar,
        /* Integrales del panel contextual de montaje/desmontaje. */
        modalEstadoAbierto: function () {
            var m = $("[data-rd-modal]");
            return !!(m && !m.hidden);
        },
        refrescarAsignaciones: function () {
            invalidarEstadoEstacion();
            var api = window.SPApi;
            if (api && typeof api.invalidarTodo === "function") api.invalidarTodo();
            invalidarCachesVista();
            /* Relee BomEstaciones (posiciones y vacantes) antes de reconstruir
               el modelo: sin esto, tras un movimiento el diagrama seguia
               usando la bomba anterior. */
            return cargarEstadoEstacion().catch(function () { return {}; })
                .then(function () { return cargarContexto(true); });
        },
        /* Costura de verificacion de posiciones y montaje (solo lectura). */
        posicionDeBomba: function (codigo) {
            var b = null;
            (estado.bombas || []).forEach(function (x) {
                if (String(x.codigo) === String(codigo)) b = x;
            });
            return b ? resolverPosicionEstacion(b) : { ok: false, motivo: "Bomba no encontrada en el diagrama." };
        },
        estacionesFilas: function () { return estacionesBombeoFilas().slice(); },
        abrirMontajeVacante: abrirMontajeVacantePorClave,
        cerrarModalEstado: cerrarModalEstado,
        prepararModalMontaje: function () {
            var m = $("[data-rd-modal]");
            if (!m) return;
            m.innerHTML = "";
            m.hidden = false;
            cerrarDrawerSiAbierto();
            document.body.classList.add("rd-modal-abierto");
            sincronizarCapas();
        }
    };
})();

