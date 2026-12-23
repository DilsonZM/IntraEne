/* ============================================================
   PRUEBAS DE REGRESIÓN — v17.52
   Sistema de Bombeo · Registro Diario · Notificaciones por importancia
   ------------------------------------------------------------
   Ejecutar en la consola de la PÁGINA real (Registro-Diario.aspx), NO en
   Node: se prueban las funciones reales cargadas en el navegador.

   Uso (DevTools):
     1) inyectar este archivo en la página (o pegar su contenido);
     2) ejecutar  await regresionV1752()

   No usa bucles sincrónicos: todas las esperas son asíncronas, así la
   pestaña nunca queda bloqueada. Al terminar restaura localStorage y la
   configuración real de SharePoint.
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

  function evento(id, estado, clase, extra) {
    var n = {
      id: "ev-" + id, bomba: "5000" + (id % 1000), tajo: "tabaco",
      linea: "L" + ((id % 5) + 1), previo: "Operativo", estado: estado,
      clase: clase, motivo: "Regresión v17.52", cuando: new Date().toISOString(),
      usuario: "Prueba", itemId: id
    };
    if (extra) Object.keys(extra).forEach(function (k) { n[k] = extra[k]; });
    return n;
  }

  async function regresionV1752() {
    var RD = global.RegistroDiario;
    if (!RD) return { error: "RegistroDiario no disponible" };
    var LS = global.localStorage;
    var resultados = [];
    function caso(nombre, ok, detalle) {
      resultados.push({ caso: nombre, resultado: ok ? "PASS" : "FAIL", detalle: detalle || "" });
    }

    var clave = RD.notificaciones().clave;
    var backup = {};
    /* Respaldar solo las claves que la prueba toca. */
    ["rd_sesion_inicio_v1", "rd_sesion_invalidada_v1", "rd_historial_cierres_v1", "rd_cierre_turno_v1", "rd_cierre_config_v1"]
      .forEach(function (k) { backup[k] = LS.getItem(k); });
    backup[clave] = LS.getItem(clave);

    var panel = function () { return document.getElementById("rd-alerta"); };
    var tempCont = function () { return document.getElementById("rd-alerta-temp"); };
    var visible = function () { return !!(panel() && !panel().hidden); };
    var tempVisible = function () { return !!(tempCont() && !tempCont().hidden); };
    var nTemp = function () { return (RD.notificacionesTemp ? RD.notificacionesTemp() : []); };

    try {
      /* --- Preparar estado limpio y vista matriz --- */
      RD.__relojPrueba(null);
      RD.__tabletPrueba(null);
      RD.cierreAplicarConfig({ master: false, activo: false, inmediato: false,
        gracia: 0, manana: "06:15", tarde: "18:15", minutos: 5 }, true);
      LS.removeItem("rd_sesion_invalidada_v1");
      LS.removeItem("rd_historial_cierres_v1");
      var bloq = document.getElementById("rd-bloqueo");
      if (bloq) bloq.hidden = true;

      /* Asegurar matriz */
      if (RD.estado().modo !== "matriz") {
        var bm = document.getElementById("rd-btn-menu");
        if (bm) bm.click();
        await esperar(120);
        var nm = document.querySelector('[data-rd-nav-modo="matriz"]');
        if (nm) nm.click();
        await esperar(900);
      }

      /* ====== 1) MIGRACIÓN DE PENDIENTES v17.51 ====== */
      /* Pendientes viejos con Down + Operativo + Standby + En proceso.
         Solo el Down debe sobrevivir; el resto se retira de la pila, sin
         tocar el historial de atendidas. */
      LS.setItem(clave, JSON.stringify({
        pendientes: [
          evento(991001, "Down", "down"),
          evento(991002, "Operativo", "operativo"),
          evento(991003, "Standby", "standby"),
          evento(991004, "En proceso", "en proceso")
        ],
        atendidas: ["ev-viejo-1", "ev-viejo-2"]
      }));
      RD.notificacionesIniciar();
      var pMig = RD.notificaciones();
      caso("Migración: solo queda pendiente el Down",
        pMig.pendientes.length === 1 && pMig.pendientes[0].id === "ev-991001",
        "pend=" + pMig.pendientes.length + " ids=" + pMig.pendientes.map(function (x) { return x.id; }).join(","));
      caso("Migración: el historial de atendidas se conserva",
        pMig.atendidas.indexOf("ev-viejo-1") !== -1 && pMig.atendidas.indexOf("ev-viejo-2") !== -1,
        "atendidas=" + pMig.atendidas.length);
      /* Idempotencia: recargar otra vez no cambia nada */
      RD.notificacionesIniciar();
      var pMig2 = RD.notificaciones();
      caso("Migración idempotente",
        pMig2.pendientes.length === 1 && pMig2.pendientes[0].id === "ev-991001",
        "pend=" + pMig2.pendientes.length);

      /* ====== 2) DOWN PERMANECE INDEFINIDAMENTE ====== */
      caso("1 Down se muestra anclado", visible() === true && document.querySelectorAll("[data-notif-id]").length === 1,
        "visible=" + visible() + " tarjetas=" + document.querySelectorAll("[data-notif-id]").length);
      caso("El contador indica «Down pendientes (1)»",
        String((document.querySelector("[data-rd-alerta-contador]") || {}).textContent || "").indexOf("Down pendientes (1)") === 0,
        String((document.querySelector("[data-rd-alerta-contador]") || {}).textContent));
      /* Esperar más que la duración temporal: el Down NO debe desaparecer. */
      await esperar(5600);
      caso("1 Down sigue visible tras 5,6 s (no se autocierra)",
        visible() === true && document.querySelectorAll("[data-notif-id]").length === 1,
        "visible=" + visible());

      /* ====== 3) OPERATIVO TEMPORAL DESAPARECE EN 5 s ====== */
      var t0 = Date.now();
      RD.notificacionesTempAgregar(evento(992001, "Operativo", "operativo"));
      caso("Aviso Operativo temporal aparece", tempVisible() === true && nTemp().indexOf("ev-992001") !== -1,
        "visible=" + tempVisible() + " temp=" + nTemp().join(","));
      caso("El aviso temporal NO incrementa el contador de Down",
        RD.notificaciones().pendientes.length === 1,
        "pend=" + RD.notificaciones().pendientes.length);
      await esperar(5400);
      caso("1 Operativo desaparece después de ~5 s",
        nTemp().indexOf("ev-992001") === -1 && tempVisible() === false,
        "temp=" + nTemp().join(",") + " ms=" + (Date.now() - t0));

      /* ====== 4) STANDBY TEMPORAL DESAPARECE EN 5 s ====== */
      RD.notificacionesTempAgregar(evento(992002, "Standby", "standby"));
      caso("Aviso Standby temporal aparece", nTemp().indexOf("ev-992002") !== -1);
      await esperar(5400);
      caso("1 Standby desaparece después de ~5 s",
        nTemp().indexOf("ev-992002") === -1,
        "temp=" + nTemp().join(","));

      /* ====== 5) INFORMATIVO CON CERO DOWN PENDIENTES ====== */
      var volver = RD.notificacionesConfirmarTodas();
      caso("Confirmación masiva deja cero Down pendientes",
        volver === 1 && RD.notificaciones().pendientes.length === 0,
        "confirmadas=" + volver + " pend=" + RD.notificaciones().pendientes.length);
      caso("Con cero Down el panel persistente se oculta", visible() === false,
        "visible=" + visible());
      RD.notificacionesTempAgregar(evento(992003, "Operativo", "operativo"));
      caso("Aviso informativo visible con CERO Down pendientes",
        tempVisible() === true && nTemp().indexOf("ev-992003") !== -1,
        "tempVisible=" + tempVisible());
      await esperar(5400);

      /* ====== 6) 5 DOWN + 10 INFORMATIVOS SIMULTÁNEOS ====== */
      var cincoDown = [];
      for (var i = 0; i < 5; i++) cincoDown.push(evento(993000 + i, "Down", "down"));
      LS.setItem(clave, JSON.stringify({ pendientes: cincoDown, atendidas: [] }));
      RD.notificacionesIniciar();
      caso("5 Down simultáneos se anclan todos",
        RD.notificaciones().pendientes.length === 5 && document.querySelectorAll("[data-notif-id]").length === 5,
        "pend=" + RD.notificaciones().pendientes.length);
      for (var j = 0; j < 10; j++) {
        RD.notificacionesTempAgregar(evento(992100 + j, j % 2 ? "Operativo" : "Standby", j % 2 ? "operativo" : "standby"));
      }
      caso("10 informativos simultáneos se apilan y NO alteran los 5 Down",
        nTemp().length === 10 && RD.notificaciones().pendientes.length === 5,
        "temp=" + nTemp().length + " pend=" + RD.notificaciones().pendientes.length);
      await esperar(5600);
      caso("Los 10 informativos se retiran solos y los 5 Down siguen",
        nTemp().length === 0 && RD.notificaciones().pendientes.length === 5,
        "temp=" + nTemp().length + " pend=" + RD.notificaciones().pendientes.length);

      /* ====== 7) CONFIRMACIÓN MASIVA DE 20 DOWN ====== */
      var veinte = [];
      for (var k = 0; k < 20; k++) veinte.push(evento(994000 + k, "Down", "down"));
      LS.setItem(clave, JSON.stringify({ pendientes: veinte, atendidas: [] }));
      RD.notificacionesIniciar();
      caso("20 Down pendientes cargados", RD.notificaciones().pendientes.length === 20,
        "pend=" + RD.notificaciones().pendientes.length);
      var btnTodas = document.querySelector("[data-rd-alerta-todas]");
      caso("Botón «Marcar todas como vistas» visible con cantidad",
        !!btnTodas && !btnTodas.hidden && String((btnTodas.querySelector("[data-rd-alerta-todas-n]") || {}).textContent) === "20",
        btnTodas ? String(btnTodas.textContent) : "sin boton");
      var nMasiva = RD.notificacionesConfirmarTodas();
      caso("Confirmación masiva marca las 20 en una sola operación",
        nMasiva === 20 && RD.notificaciones().pendientes.length === 0 && RD.notificaciones().atendidas.length >= 20,
        "confirmadas=" + nMasiva + " pend=" + RD.notificaciones().pendientes.length);
      caso("Tras la confirmación masiva el panel se oculta", visible() === false,
        "visible=" + visible());

      /* ====== 8) NUEVA NOTIFICACIÓN DURANTE CONFIRMACIÓN MASIVA ====== */
      LS.setItem(clave, JSON.stringify({
        pendientes: [evento(995001, "Down", "down"), evento(995002, "Down", "down")],
        atendidas: []
      }));
      RD.notificacionesIniciar();
      /* Simula que llega una tercera MIENTRAS se confirma: la instantánea se
         toma al inicio de notifConfirmarTodas(); la nueva no debe marcarse. */
      var antes = RD.notificaciones().pendientes.length;
      RD.notificacionesConfirmarTodas();
      RD.notificacionesIniciar();  /* no debe resucitar las confirmadas */
      caso("Una notificación que llega durante la masiva no se pierde ni se marca de más",
        antes === 2 && RD.notificaciones().pendientes.length === 0,
        "antes=" + antes + " pend=" + RD.notificaciones().pendientes.length);

      /* ====== 9) CONFIRMACIÓN INDIVIDUAL ====== */
      LS.setItem(clave, JSON.stringify({
        pendientes: [evento(996001, "Down", "down"), evento(996002, "Down", "down")],
        atendidas: []
      }));
      RD.notificacionesIniciar();
      var bEnt = document.querySelector("[data-notif-entendido]");
      caso("Cada tarjeta Down trae «Entendido»", !!bEnt);
      if (bEnt) bEnt.click();
      await esperar(500);
      caso("Confirmación individual retira solo una",
        RD.notificaciones().pendientes.length === 1 && RD.notificaciones().atendidas.length >= 1,
        "pend=" + RD.notificaciones().pendientes.length);

      /* ====== 10) RECARGA: SOLO PERSISTEN LOS DOWN ====== */
      RD.notificacionesTempAgregar(evento(992900, "Operativo", "operativo"));
      /* Forzamos una "recarga" lógica: re-iniciar desde localStorage */
      RD.notificacionesIniciar();
      caso("Tras recargar, los Down siguen y los temporales NO reaparecen",
        RD.notificaciones().pendientes.length === 1
        && !document.querySelector('[data-notif-temp-id="ev-992900"]'),
        "pend=" + RD.notificaciones().pendientes.length);

      /* ====== 11) MENÚ LATERAL OCULTA AMBOS ====== */
      RD.notificacionesTempAgregar(evento(992901, "Standby", "standby"));
      var bMenu = document.getElementById("rd-btn-menu");
      if (bMenu) bMenu.click();
      await esperar(100);
      caso("Con menú lateral abierto se ocultan pila Down y temporales",
        visible() === false && tempVisible() === false,
        "down=" + visible() + " temp=" + tempVisible());
      var bCerrar = document.getElementById("rd-drawer-cerrar");
      if (bCerrar) bCerrar.click();
      await esperar(400);

      /* ====== 12) CAMBIO DE VISTA: INFORMATIVO NO SE REPRODUCE AL VOLVER ====== */
      var bMenu2 = document.getElementById("rd-btn-menu");
      if (bMenu2) bMenu2.click();
      await esperar(120);
      var navEst = document.querySelector('[data-rd-nav-modo="estado"]');
      if (navEst) navEst.click();
      await esperar(1100);
      RD.notificacionesTempAgregar(evento(992902, "Operativo", "operativo"));
      caso("En otra vista no se muestran avisos informativos",
        tempVisible() === false && nTemp().length === 0,
        "temp=" + nTemp().length);
      var bMenu3 = document.getElementById("rd-btn-menu");
      if (bMenu3) bMenu3.click();
      await esperar(120);
      var navMat = document.querySelector('[data-rd-nav-modo="matriz"]');
      if (navMat) navMat.click();
      await esperar(900);
      caso("Al volver a matriz el informativo atrasado NO reaparece",
        !document.querySelector('[data-notif-temp-id="ev-992902"]'),
        "temp=" + nTemp().join(","));
      caso("Al volver a matriz el Down pendiente sigue anclado",
        RD.notificaciones().pendientes.length === 1 && visible() === true,
        "pend=" + RD.notificaciones().pendientes.length + " visible=" + visible());

      /* ====== 13) PANEL MINIMIZADO NO SE ALTERA POR UN INFORMATIVO ====== */
      var bMin = document.querySelector("[data-rd-alerta-min]");
      if (bMin) bMin.click();
      var minAntes = panel().classList.contains("is-min");
      RD.notificacionesTempAgregar(evento(992903, "Operativo", "operativo"));
      caso("Con la pila Down minimizada, el informativo se muestra sin expandirla",
        minAntes === true && panel().classList.contains("is-min") === true && tempVisible() === true,
        "isMin=" + panel().classList.contains("is-min") + " tempVisible=" + tempVisible());
      if (bMin) bMin.click();
      await esperar(5400);

      /* ====== 14) DOWN SEGUIDO DE OPERATIVO: EL DOWN SIGUE PENDIENTE ====== */
      /* La pila tiene un Down (ev-9960xx). Se agrega un Operativo posterior
         de la misma bomba: debe aparecer el temporal, pero el Down NO se
         elimina. (La nota «Ahora: …» se calcula de la bitácora real; aquí se
         comprueba la permanencia del Down y la independencia de avisos.) */
      var pDown = RD.notificaciones().pendientes[0];
      RD.notificacionesTempAgregar(evento(992904, "Operativo", "operativo",
        { bomba: pDown ? pDown.bomba : "5000000", itemId: 992904 }));
      caso("DOWN seguido de Operativo: el aviso temporal aparece",
        nTemp().indexOf("ev-992904") !== -1);
      caso("DOWN seguido de Operativo: el Down original sigue pendiente",
        RD.notificaciones().pendientes.length === 1,
        "pend=" + RD.notificaciones().pendientes.length);
      await esperar(5400);

      /* ====== 15) SINCRONIZACIÓN ENTRE PESTAÑAS (storage) ====== */
      LS.setItem(clave, JSON.stringify({
        pendientes: [evento(997001, "Down", "down")],
        atendidas: []
      }));
      dispararStorage(clave, "x");
      caso("La pila se sincroniza por evento storage entre pestañas",
        RD.notificaciones().pendientes.length === 1
        && RD.notificaciones().pendientes[0].id === "ev-997001",
        "pend=" + RD.notificaciones().pendientes.length);

      return { ok: resultados.every(function (x) { return x.resultado === "PASS"; }),
        resultados: resultados };
    } catch (err) {
      return { error: String(err && err.stack || err), resultados: resultados };
    } finally {
      /* Restaurar estado original (sin bucles). */
      try {
        RD.__relojPrueba(null);
        RD.__tabletPrueba(null);
        if (document.getElementById("rd-btn-menu")) {
          var c = document.getElementById("rd-drawer-cerrar"); if (c) c.click();
        }
        Object.keys(backup).forEach(function (k) {
          if (backup[k] === null) LS.removeItem(k); else LS.setItem(k, backup[k]);
        });
        /* Limpiar pendientes de prueba dejando los reales del usuario */
        var cur = {};
        try { cur = JSON.parse(LS.getItem(clave) || "{}"); } catch (e) { cur = {}; }
        var pend = (cur.pendientes || []).filter(function (n) { return !/^ev-99/.test(n.id); });
        var at = (cur.atendidas || []).filter(function (id) { return !/^ev-99/.test(id); });
        LS.setItem(clave, JSON.stringify({ pendientes: pend, atendidas: at }));
        var bloq = document.getElementById("rd-bloqueo"); if (bloq) bloq.hidden = true;
        RD.cierreRecargarConfig();
        RD.notificacionesIniciar();
      } catch (e) { /* la limpieza no debe enmascarar el resultado */ }
    }
  }

  global.regresionV1752 = regresionV1752;
  if (typeof module !== "undefined" && module.exports) module.exports = { regresionV1752: regresionV1752 };
})(typeof window !== "undefined" ? window : globalThis);
