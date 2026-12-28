/* ============================================================================
   ACCESO-BOMBEO — selector de tareas del Sistema de Bombeo
   ----------------------------------------------------------------------------
   Página: pages/Acceso-Bombeo.aspx

   Presenta los SEIS accesos (Consultar / Reportar) y navega cada uno a su
   vista REAL. La página no consulta listas ni datos operativos: solo lee el
   permiso del rol para no ofrecer tareas de escritura a un perfil limitado.
   Ese permiso se REEVALUA en la vista de destino (SharePoint es la
   autoridad); aquí solo se adapta la UX.

   Los enlaces son rutas RELATIVAS, como exige el proyecto:
     pages/Acceso-Bombeo.aspx -> misma carpeta (Bombeo.aspx, Registro-Diario.aspx,
     Reportar-Movimiento.aspx, Estado-Activos.aspx).
   ============================================================================ */
(function (root) {
    "use strict";

    function $(sel, ctx) { return (ctx || document).querySelector(sel); }
    function $$(sel, ctx) { return Array.prototype.slice.call((ctx || document).querySelectorAll(sel)); }
    function txt(v) { return String(v == null ? "" : v).trim(); }

    var estado = {
        permisos: null
    };

    /* ---------- Clave de escritura de estados (Reportar estado) ----------
       Misma regla que `SPApi.getPermisosBombeo()`: el rol debe permitir
       registrar. No se inventa: los roles son de solo lectura por catálogo. */
    function puedeReportar(p) {
        return !!(p && p.disponible && !p.soloVista
            && (p.registrar === true || p.editarExistentes === true)
            && p.escrituraGlobal !== false);
    }
    function puedeMoverEquipos(p) {
        return !!(p && p.disponible && !p.soloVista
            && p.puedeGestionarMontajeYDesmontaje === true
            && p.escrituraGlobal !== false);
    }

    /* ---------- Ajuste de accesos según el rol ----------
       Reglas:
         · Toda tarea de CONSULTA (Mapa, Reporte Base, Estado de Activos) se
           ofrece siempre: el acceso a la vista lo controla SharePoint.
         · «Reportar fin de turno» SIEMPRE se ofrece: es la tarea principal
           del turno y la vista de horas ya bloquea el guardado cuando el rol
           no puede escribir. Ocultarla dejaría al operador sin su cierre.
         · «Reportar cambio de estado» solo se muestra al rol que puede
           registrar. Un perfil limitado no debe ver un flujo que no puede
           guardar.
         · «Reportar movimiento» solo se muestra al rol que puede gestionar
           movimientos (PuedeGestionarMontajeYDesmontaje).
       Las restricciones reales siguen estando en la vista de destino. */
    function aplicarPermisos() {
        var p = estado.permisos;
        if (!p) return;   /* sin permiso resuelto: no se oculta nada */
        if (p.disponible !== true) return;
        var est = $("[data-ac-toggle='estado']");
        if (est) est.hidden = !puedeReportar(p);
        var mov = $("[data-ac-toggle='movimiento']");
        if (mov) mov.hidden = !puedeMoverEquipos(p);
        /* Nota de perfil limitado: explica por qué no aparecen las tareas de
           escritura que el rol no puede ejecutar. */
        var nota = $("#ac-nota-perfil");
        if (nota) {
            var soloVista = !!p.soloVista;
            nota.hidden = !soloVista;
            if (soloVista) {
                nota.textContent = "Tu perfil es de solo consulta: las tareas de registro "
                    + "quedan ocultas y el guardado de las demás está deshabilitado.";
            }
        }
    }

    function resolverPermisos() {
        if (!root.SPApi || typeof root.SPApi.getPermisosBombeo !== "function") {
            return Promise.resolve(null);
        }
        return root.SPApi.getPermisosBombeo().then(function (p) {
            estado.permisos = p || null;
            aplicarPermisos();
            return p;
        }).catch(function () {
            /* Si falla la lectura de permisos NO se oculta nada: la seguridad
               real está en SharePoint y sería peor esconder un acceso al
               usuario legítimo por un corte de red. */
            return null;
        });
    }

    /* ---------- Foco visible y navegación por teclado ----------
       Cada tarjeta es un ENLACE (`<a>`): ya se activa con Enter, foco y
       toque. Si el destino no existe todavía (páginas provisionales), un clic
       directo lo explica sin romper la navegación. */
    function enlazarMensajes() {
        $$("[data-ac-soon]").forEach(function (a) {
            a.addEventListener("click", function (ev) {
                var msg = a.getAttribute("data-ac-soon") || "Vista en construcción.";
                ev.preventDefault();
                var box = $("#ac-toast");
                if (box) {
                    box.textContent = msg;
                    box.hidden = false;
                    box.classList.add("is-visible");
                    clearTimeout(enlazarMensajes._t);
                    enlazarMensajes._t = setTimeout(function () {
                        box.classList.remove("is-visible");
                        setTimeout(function () { box.hidden = true; }, 220);
                    }, 3600);
                }
            });
        });
    }

    /* ---------- Arranque ---------- */
    function init() {
        /* Un solo bloque con los seis accesos: el orden lo fija el HTML. */
        var toast = document.createElement("div");
        toast.id = "ac-toast";
        toast.className = "ac-toast";
        toast.hidden = true;
        toast.setAttribute("role", "status");
        toast.setAttribute("aria-live", "polite");
        document.body.appendChild(toast);

        enlazarMensajes();
        resolverPermisos();
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", init);
    } else {
        init();
    }

    /* API mínima para pruebas locales. */
    root.AccesoBombeo = {
        _estado: function () { return estado; },
        _aplicar: aplicarPermisos
    };
})(typeof window !== "undefined" ? window : globalThis);
