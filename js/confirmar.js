/* ============================================================================
   CONFIRMACIONES DE LA INTRANET
   ----------------------------------------------------------------------------
   Sustituye los `window.confirm()` nativos —que en Edge salen como una caja
   gris del navegador («glencore.sharepoint.com says») y se ven por encima del
   modal de administración— por SweetAlert2 con la identidad de la intranet.

   Se carga en Registro-Diario.aspx después de sweetalert2.all.min.js.

   Uso:
     Confirmar.pedir({ titulo, texto, aceptar, peligro: true })
       .then(ok => { ... })

   Si SweetAlert2 no cargó, cae al `confirm` nativo: nunca deja la acción
   inaccesible.
   ============================================================================ */

(function () {
    "use strict";

    /* Paleta corporativa (AGENTS.md). */
    var TEAL = "#00AFAA";
    var ROJO = "#BC3D17";
    var AZUL = "#00649E";
    var NEGRO = "#000000";

    function haySwal() {
        return typeof window.Swal === "function" && typeof window.Swal.fire === "function";
    }

    /* Plantilla base: sin animaciones llamativas, tipografía del sistema y
       bordes de 12 px como el resto de la app. */
    function base(peligro) {
        return {
            customClass: {
                popup: "rd-swal-popup",
                title: "rd-swal-titulo",
                htmlContainer: "rd-swal-texto",
                confirmButton: "rd-swal-btn rd-swal-btn-ok",
                cancelButton: "rd-swal-btn rd-swal-btn-cancelar",
                icon: "rd-swal-icono",
                actions: "rd-swal-acciones"
            },
            buttonsStyling: false,
            reverseButtons: true,
            focusCancel: true,
            allowOutsideClick: false,
            allowEscapeKey: true,
            heightAuto: false,
            backdrop: "rgba(16, 28, 38, .62)",
            confirmButtonColor: peligro ? ROJO : TEAL,
            cancelButtonColor: "#5b6b78"
        };
    }

    function fusionar(destino, fuente) {
        var out = {};
        Object.keys(destino).forEach(function (k) { out[k] = destino[k]; });
        Object.keys(fuente || {}).forEach(function (k) {
            if (k === "customClass") {
                var cc = {};
                Object.keys(destino.customClass || {}).forEach(function (x) { cc[x] = destino.customClass[x]; });
                Object.keys(fuente.customClass || {}).forEach(function (x) { cc[x] = fuente.customClass[x]; });
                out.customClass = cc;
            } else {
                out[k] = fuente[k];
            }
        });
        return out;
    }

    /**
     * Pide confirmación.
     * @param {Object} opciones
     * @param {string} opciones.titulo     Título corto.
     * @param {string} opciones.texto      Detalle en texto (admite HTML simple).
     * @param {string} [opciones.aceptar]  Texto del botón de aceptar.
     * @param {string} [opciones.cancelar] Texto del botón de cancelar.
     * @param {boolean} [opciones.peligro] Pinta el botón en rojo (acción destructiva).
     * @param {string} [opciones.icono]    Nombre del icono Font Awesome.
     * @returns {Promise<boolean>} true si el usuario confirma.
     */
    function pedir(opciones) {
        var o = opciones || {};
        var peligro = !!o.peligro;

        if (!haySwal()) {
            /* Respaldo: si el CDN local no cargó, la acción sigue disponible. */
            return Promise.resolve(window.confirm(o.titulo + "\n\n" + String(o.texto || "").replace(/<[^>]*>/g, "")));
        }

        var cfg = fusionar(base(peligro), {
            title: o.titulo || "¿Confirmar?",
            /* La clase `--peligro` en el popup es la que pinta el botón de
               aceptar en rojo: SweetAlert aplica su color en línea y sin esto
               ganaría el azul por defecto. */
            customClass: { popup: "rd-swal-popup" + (peligro ? " rd-swal-popup--peligro" : "") },
            html: o.texto
                ? '<div class="rd-swal-cuerpo">' + (o.icono
                    ? '<i class="fas ' + o.icono + ' rd-swal-glifo" aria-hidden="true"></i>'
                    : "")
                    + "<div>" + o.texto + "</div></div>"
                : undefined,
            showCancelButton: true,
            confirmButtonText: o.aceptar || "Confirmar",
            cancelButtonText: o.cancelar || "Cancelar",
            icon: undefined
        });

        return window.Swal.fire(cfg).then(function (r) {
            return !!(r && r.isConfirmed);
        });
    }

    /**
     * Aviso con un solo botón. Se usa para errores que el usuario debe leer.
     */
    function avisar(titulo, texto, tipo) {
        if (!haySwal()) {
            window.alert(titulo + "\n\n" + String(texto || "").replace(/<[^>]*>/g, ""));
            return Promise.resolve();
        }
        var peligro = tipo === "error";
        return window.Swal.fire(fusionar(base(peligro), {
            title: titulo,
            html: texto || undefined,
            icon: tipo === "error" ? "error" : (tipo === "ok" ? "success" : "info"),
            showCancelButton: false,
            confirmButtonText: "Entendido",
            customClass: { confirmButton: "rd-swal-btn rd-swal-btn-ok" }
        })).then(function () { return undefined; });
    }

    window.Confirmar = {
        pedir: pedir,
        avisar: avisar,
        /* Compatibilidad: true si SweetAlert2 está disponible. */
        disponible: haySwal
    };
})();
