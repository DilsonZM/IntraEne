/* ============================================================
   PRUEBAS DE REGRESIÓN — v17.51
   Sistema de Bombeo · Registro Diario
   ------------------------------------------------------------
   Ejecutar en la consola de la PÁGINA real (Registro-Diario.aspx),
   no en Node: las funciones bajo prueba son el código de la app
   cargado en el navegador. El script expone `regresionV1751()`
   y devuelve un informe con PASS/FAIL por escenario.

   Uso recomendado (DevTools):
     - pegar este archivo o cargarlo con una etiqueta <script>;
     - ejecutar  await regresionV1751()
     - al terminar llama a la limpieza y deja localStorage como estaba.
   ============================================================ */
(function (global) {
  "use strict";

  function esperar(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function dispararStorage(key, value) {
    try {
      global.dispatchEvent(new StorageEvent("storage", { key: key, newValue: value }));
    } catch (e) {
      var ev = document.createEvent("StorageEvent");
      ev.initStorageEvent("storage", true, true, key, null, value, global.location.href);
      global.dispatchEvent(ev);
    }
  }

  function regresionV1751() {
    var RD = global.RegistroDiario;
    if (!RD) return Promise.resolve({ error: "RegistroDiario no disponible" });
    var LS = global.localStorage;
    var resultados = [];
    var clavePrev = {
      sesion: LS.getItem("rd_sesion_inicio_v1"),
      invalida: LS.getItem("rd_sesion_invalidada_v1"),
      historial: LS.getItem("rd_historial_cierres_v1"),
      turno: LS.getItem("rd_cierre_turno_v1")
    };

    function caso(nombre, ok, detalle) {
      resultados.push({ caso: nombre, resultado: ok ? "PASS" : "FAIL", detalle: detalle || "" });
    }

    function reiniciarCierre(ms) {
      LS.removeItem("rd_sesion_invalidada_v1");
      LS.removeItem("rd_historial_cierres_v1");
      LS.setItem("rd_sesion_inicio_v1", String(ms));
      var bloq = document.getElementById("rd-bloqueo");
      if (bloq) bloq.hidden = true;
    }

    var fin = function () {
      /* Restaura el estado del usuario y la configuración real. */
      RD.cierreAplicarConfig({ master: false, activo: false, inmediato: false,
        gracia: 0, manana: "06:15", tarde: "18:15", minutos: 5 }, true);
      RD.__relojPrueba(null);
      RD.__tabletPrueba(null);
      ["rd_sesion_inicio_v1", "rd_sesion_invalidada_v1", "rd_historial_cierres_v1", "rd_cierre_turno_v1"]
        .forEach(function (k) { LS.removeItem(k); });
      Object.keys(clavePrev).forEach(function (k) {
        var v = clavePrev[k];
        var key = k === "sesion" ? "rd_sesion_inicio_v1"
          : k === "invalida" ? "rd_sesion_invalidada_v1"
          : k === "historial" ? "rd_historial_cierres_v1" : "rd_cierre_turno_v1";
        if (v === null) LS.removeItem(key); else LS.setItem(key, v);
      });
      var bloq = document.getElementById("rd-bloqueo");
      if (bloq) bloq.hidden = true;
      return { ok: resultados.every(function (x) { return x.resultado === "PASS"; }), resultados: resultados };
    };

    /* ---------- Escenarios de cierre por turno ---------- */
    RD.__tabletPrueba(true);
    /* 18:16 hora Bogotá del 2026-12-23 (gracia abierta, cierre definitivo 18:17). */
    RD.__relojPrueba(Date.parse("2026-12-23T23:16:00Z"));
    reiniciarCierre(Date.parse("2026-12-23T15:00:00Z")); /* inicio 10:00 */
    RD.cierreAplicarConfig({ master: true, activo: true, inmediato: false,
      gracia: 2, manana: "06:15", tarde: "18:15", minutos: 5 }, true);

    /* 1. Evento atrasado/antiguo durante la gracia: no debe cerrar. */
    dispararStorage("rd_cierre_turno_v1", String(Date.parse("2026-12-23T11:17:00Z")));
    caso("Evento atrasado durante tiempo de gracia",
      RD.sesionInvalida() === false && RD.cierreHistorial().length === 0,
      "invalida=" + RD.sesionInvalida() + " hist=" + RD.cierreHistorial().length);

    /* 2. Puede ejecutar cierre en gracia = false; vencido = true. */
    caso("puedeEjecutarCierreTurno() durante gracia", RD.puedeEjecutarCierreTurno() === false,
      String(RD.puedeEjecutarCierreTurno()));

    /* 3. Evento de un turno anterior (id distinto): no cierra. */
    dispararStorage("rd_cierre_turno_v1", JSON.stringify({ tipo: "cierre", id: "TURNO-111-18:15-06:15", ms: 1 }));
    caso("Evento de un turno anterior", RD.sesionInvalida() === false,
      "invalida=" + RD.sesionInvalida());

    /* 4. Sesión iniciada después del cierre: no cierra. */
    RD.__relojPrueba(Date.parse("2026-12-23T23:17:30Z"));
    LS.setItem("rd_sesion_inicio_v1", String(Date.parse("2026-12-23T23:20:00Z")));
    caso("Sesión iniciada después del cierre", RD.puedeEjecutarCierreTurno() === false,
      String(RD.puedeEjecutarCierreTurno()));

    /* 5. Control maestro desactivado: no cierra. */
    LS.setItem("rd_sesion_inicio_v1", String(Date.parse("2026-12-23T15:00:00Z")));
    RD.cierreAplicarConfig({ master: false, activo: true, inmediato: false,
      gracia: 2, manana: "06:15", tarde: "18:15", minutos: 5 }, true);
    caso("Control maestro desactivado", RD.cierreAutorizado() === false && RD.puedeEjecutarCierreTurno() === false,
      "autorizado=" + RD.cierreAutorizado());

    /* 6. Vencimiento efectivo: ejecuta UNA vez y es idempotente. */
    RD.cierreAplicarConfig({ master: true, activo: true, inmediato: false,
      gracia: 2, manana: "06:15", tarde: "18:15", minutos: 5 }, true);
    reiniciarCierre(Date.parse("2026-12-23T15:00:00Z"));
    var ok1 = RD.cierreProcesarEventoTurno();
    var hist1 = RD.cierreHistorial().length;
    var ok2 = RD.cierreProcesarEventoTurno();   /* duplicado */
    caso("Cierre definitivo ejecuta una sola vez (idempotente)",
      ok1 === true && ok2 === false && hist1 === 1 && RD.cierreHistorial().length === 1,
      "ok1=" + ok1 + " ok2=" + ok2 + " hist=" + RD.cierreHistorial().length);

    /* ---------- Escenarios de notificaciones ---------- */
    reiniciarCierre(Date.parse("2026-12-23T15:00:00Z"));
    RD.cierreAplicarConfig({ master: false, activo: false, inmediato: false,
      gracia: 0, manana: "06:15", tarde: "18:15", minutos: 5 }, true);
    RD.__relojPrueba(null);

    var panel = document.getElementById("rd-alerta");
    var visible = function () { return !!(panel && !panel.hidden); };

    /* 7. Sonido con menú lateral abierto: NO debe sonar. */
    var btnMenu = document.getElementById("rd-btn-menu");
    if (btnMenu) btnMenu.click();
    caso("Sonido con menú lateral abierto", RD.puedeSonarAlerta() === false,
      String(RD.puedeSonarAlerta()));
    var cerrar = document.getElementById("rd-drawer-cerrar");
    if (cerrar) cerrar.click();

    /* 8. Sonido con Administración abierta: NO debe sonar. */
    var adminModal = document.getElementById("rd-admin-modal");
    var adminAbierto = false;
    if (adminModal) { adminModal.hidden = false; adminAbierto = true; }
    caso("Sonido con Administración abierta", RD.puedeSonarAlerta() === false,
      String(RD.puedeSonarAlerta()));
    if (adminAbierto) { adminModal.hidden = true; RD.notifSincronizarVisibilidad(); }

    /* 9. Notificación pendiente visible en matriz; oculta al cambiar de vista;
          restaurar al volver (incluida la burbuja minimizada). */
    var clave = RD.notificaciones().clave;
    var semilla = [{
      id: "ev-990001", bomba: "5000354", tajo: "tabaco", linea: "L3",
      previo: "Operativo", estado: "Down", clase: "down",
      motivo: "Regresión v17.51", cuando: new Date().toISOString(),
      usuario: "Prueba", itemId: 990001
    }];
    LS.setItem(clave, JSON.stringify({ pendientes: semilla, atendidas: [] }));
    RD.notificacionesIniciar();
    caso("Notificación visible en Reporte Base Monitoreo (matriz)", visible() === true);

    /* Minimizar y cambiar a Reportar estado. */
    var btnMin = document.querySelector("[data-rd-alerta-min]");
    if (btnMin) btnMin.click();
    var minimizada = panel && panel.classList.contains("is-min");
    if (btnMenu) btnMenu.click();
    return esperar(120).then(function () {
      var navEstado = document.querySelector('[data-rd-nav-modo="estado"]');
      if (navEstado) navEstado.click();
      return esperar(1200);
    }).then(function () {
      caso("Al cambiar a Reportar estado la notificación se oculta",
        visible() === false && RD.puedeMostrarNotificaciones() === false,
        "visible=" + visible());
      caso("Burbuja minimizada no aparece fuera de matriz",
        visible() === false && minimizada === true, "min=" + minimizada);

      /* 10. Notificación recibida desde otra vista: se registra sin sonar
             ni mostrarse, y al regresar a matriz se pinta sin sonidos.
             v17.52: la segunda pendiente debe ser DOWN (solo los Down se
             anclan) porque un Standby ahora es aviso informativo temporal. */
      var pend2 = semilla.concat([{
        id: "ev-990002", bomba: "5000299", tajo: "tabaco", linea: "L1",
        previo: "Operativo", estado: "Down", clase: "down",
        motivo: "Regresión v17.51", cuando: new Date().toISOString(),
        usuario: "Prueba", itemId: 990002
      }]);
      LS.setItem(clave, JSON.stringify({ pendientes: pend2, atendidas: [] }));
      dispararStorage(clave, "x");
      return esperar(300).then(function () {
        caso("Evento desde otra vista se registra sin mostrarse ni sonar",
          RD.notificaciones().pendientes.length === 2 && visible() === false && RD.puedeSonarAlerta() === false,
          "pend=" + RD.notificaciones().pendientes.length);

        /* Volver a matriz */
        var ctx = document.getElementById("rd-btn-menu");
        if (ctx) ctx.click();
        return esperar(150).then(function () {
          var navMatriz = document.querySelector('[data-rd-nav-modo="matriz"]');
          if (navMatriz) navMatriz.click();
          return esperar(900);
        });
      });
    }).then(function () {
      var tarjetas = document.querySelectorAll("[data-notif-id]").length;
      caso("Al regresar a matriz reaparecen las notificaciones pendientes",
        visible() === true && tarjetas === 2, "visible=" + visible() + " tarjetas=" + tarjetas);
      caso("Burbuja minimizada se restaura minimizada",
        panel.classList.contains("is-min") === true, "isMin=" + panel.classList.contains("is-min"));
      caso("Al regresar a matriz no suena un histórico",
        RD.puedeSonarAlerta() === true, "puedeSonar=" + RD.puedeSonarAlerta());

      /* 11. Confirmar con Entendido retira solo esa y marca atendida. */
      var b = document.querySelector("[data-notif-entendido]");
      if (b) b.click();
      return esperar(450);
    }).then(function () {
      caso("Entendido elimina la notificación y la marca como atendida",
        RD.notificaciones().pendientes.length === 1 && RD.notificaciones().atendidas.length === 1,
        "pend=" + RD.notificaciones().pendientes.length + " atend=" + RD.notificaciones().atendidas.length);
      /* Limpiar pendientes de prueba sin bucle sincrónico: cada clic anima
         180 ms antes de retirar la tarjeta del DOM. */
      return esperar(300).then(function () {
        var cur = {};
        try { cur = JSON.parse(LS.getItem(clave) || "{}"); } catch (e) { cur = {}; }
        var pend = (cur.pendientes || []).filter(function (n) { return !/^ev-99/.test(n.id); });
        var at = (cur.atendidas || []).filter(function (id) { return !/^ev-99/.test(id); });
        LS.setItem(clave, JSON.stringify({ pendientes: pend, atendidas: at }));
        RD.notificacionesIniciar();
        return fin();
      });
    });
  }

  global.regresionV1751 = regresionV1751;
  if (typeof module !== "undefined" && module.exports) module.exports = { regresionV1751: regresionV1751 };
})(typeof window !== "undefined" ? window : globalThis);
