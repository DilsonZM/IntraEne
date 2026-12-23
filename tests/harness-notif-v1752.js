/* ============================================================
   Arnés Node para la lógica de notificaciones de registro-diario.js (v17.52)
   ------------------------------------------------------------
   Carga el archivo REAL js/registro-diario.js con un DOM mínimo simulado para
   ejecutar las pruebas de clasificación, migración, avisos temporales y
   confirmación masiva SIN navegador. No sustituye la prueba en la página,
   pero valida la lógica pura y las transiciones de estado.

   Uso:  node tests/harness-notif-v1752.js
   ============================================================ */
"use strict";

const fs = require("fs");
const path = require("path");

/* ---------- DOM mínimo ---------- */
function crearClase() {
  const set = new Set();
  return {
    _set: set,
    add: (...c) => c.forEach(x => set.add(x)),
    remove: (...c) => c.forEach(x => set.delete(x)),
    toggle: (c, f) => {
      if (f === undefined) { if (set.has(c)) set.delete(c); else set.add(c); }
      else if (f) set.add(c); else set.delete(c);
    },
    contains: c => set.has(c)
  };
}

function crearElemento(id) {
  const el = {
    id: id || "",
    hidden: true,
    className: "",
    innerHTML: "",
    textContent: "",
    style: { setProperty() { }, removeProperty() { } },
    attrs: {},
    children: [],
    classList: crearClase(),
    addEventListener() { },
    removeEventListener() { },
    setAttribute(k, v) { this.attrs[k] = String(v); },
    getAttribute(k) { return Object.prototype.hasOwnProperty.call(this.attrs, k) ? this.attrs[k] : null; },
    removeAttribute(k) { delete this.attrs[k]; },
    querySelector() { return null; },
    querySelectorAll() { return []; },
    appendChild(n) { this.children.push(n); return n; },
    remove() { },
    closest() { return null; },
    focus() { },
    getBoundingClientRect() { return { height: 0, bottom: 0 }; },
    get firstElementChild() { return this.children[0] || null; }
  };
  return el;
}

const elementos = new Map();
function el(id) {
  if (!elementos.has(id)) elementos.set(id, crearElemento(id));
  return elementos.get(id);
}

/* Elementos que usa la lógica de notificaciones. */
el("rd-alerta").hidden = true;
el("rd-alerta-temp").hidden = true;
el("rd-bloqueo").hidden = true;
el("rd-cortina").hidden = true;
el("rd-admin-modal").hidden = true;
el("rd-modal");

const documento = {
  readyState: "loading",                    // no dispara arrancar()
  documentElement: crearElemento("html"),
  body: crearElemento("body"),
  getElementById: id => el(id),
  querySelector: sel => {
    if (sel.indexOf("data-rd-alerta-lista") !== -1) return el("__lista");
    if (sel.indexOf("data-rd-alerta-contador") !== -1) return el("__contador");
    if (sel.indexOf("data-rd-alerta-todas") !== -1) return el("__todas");
    if (sel.indexOf("data-rd-alerta-min") !== -1) return el("__min");
    if (sel.indexOf("rd-alerta") !== -1) return el("rd-alerta");
    return null;
  },
  querySelectorAll: () => [],
  createElement: () => crearElemento(""),
  addEventListener() { },
  removeEventListener() { }
};

/* Elementos internos del panel (búsquedas por atributo). */
const lista = el("__lista");
const contador = el("__contador");
const botonTodas = el("__todas");
const botonMin = el("__min");
botonTodas.hidden = true;
const botonTodasN = crearElemento("__todasN");
/* `notifPintar()` busca `[data-rd-alerta-todas-n]` DENTRO del botón: se
   responde a cualquiera de los selectores de ambos. */
botonTodas.querySelector = sel => {
  if (sel.indexOf("todas-n") !== -1) return botonTodasN;
  return null;
};
const panel = el("rd-alerta");
panel.querySelector = sel => {
  if (sel.indexOf("alerta-todas-n") !== -1) return botonTodasN;
  if (sel.indexOf("alerta-todas") !== -1) return botonTodas;
  if (sel.indexOf("alerta-min") !== -1) return botonMin;
  return null;
};
panel.querySelectorAll = () => [];

/* ---------- Almacenamiento ---------- */
const store = new Map();
const localStorage = {
  getItem: k => (store.has(k) ? store.get(k) : null),
  setItem: (k, v) => { store.set(k, String(v)); },
  removeItem: k => { store.delete(k); },
  clear: () => store.clear(),
  key: i => Array.from(store.keys())[i] || null,
  get length() { return store.size; }
};

/* ---------- Globals del navegador ---------- */
const eventos = [];
function CuadroCanal(nombre) {
  this.nombre = nombre;
  this.listeners = [];
  this.addEventListener = (t, fn) => this.listeners.push(fn);
  this.postMessage = () => { };
  this.close = () => { };
  this.onmessage = null;
}
const ventana = {
  localStorage,
  document: documento,
  location: { href: "https://x/Registro-Diario.aspx", origin: "https://x", search: "?modo=matriz", hostname: "x.sharepoint.com", assign() { } },
  history: { replaceState() { }, pushState() { } },
  navigator: { onLine: true, serviceWorker: null, userAgent: "node", platform: "Win32", maxTouchPoints: 0 },
  innerWidth: 1280, innerHeight: 800,
  matchMedia: () => ({ matches: false, addListener() { }, addEventListener() { } }),
  addEventListener: (t, fn) => eventos.push({ t, fn }),
  removeEventListener: () => { },
  dispatchEvent: () => { },
  setTimeout, clearTimeout, setInterval: () => 0, clearInterval() { },
  requestAnimationFrame: fn => setTimeout(fn, 16),
  BroadcastChannel: CuadroCanal,
  CustomEvent: function (t, o) { this.type = t; this.detail = o && o.detail; },
  StorageEvent: function () { },
  Intl, Date, Math, JSON, Object, Array, Number, String, Boolean, RegExp, Error, Promise, parseInt, parseFloat, isNaN, isFinite, encodeURIComponent, decodeURIComponent, console
};
ventana.window = ventana;
ventana.self = ventana;

const vm = require("vm");
const contexto = vm.createContext(ventana);

/* Cargar config.js y registro-diario.js REALES. */
const raiz = path.join(__dirname, "..");
function cargar(rel) {
  const src = fs.readFileSync(path.join(raiz, rel), "utf8");
  vm.runInContext(src, contexto, { filename: rel });
}
cargar("js/config.js");
cargar("js/registro-diario.js");

const RD = ventana.RegistroDiario;
if (!RD) { console.error("No se expuso window.RegistroDiario"); process.exit(1); }

/* FORZAR modo matriz (el DOM simulado no ejecuta arrancar()). */
ventana.RegistroDiario.estado().modo = "matriz";
/* alertasActivas se lee de preferencia en arrancar(); forzar en localStorage. */
localStorage.setItem("rd_alertas_visuales", "1");
localStorage.setItem("rd_sonido_alerta", "1");

/* ---------- Mini aserción ---------- */
let pass = 0, fail = 0;
function caso(nombre, ok, detalle) {
  if (ok) { pass++; console.log("  PASS  " + nombre); }
  else { fail++; console.log("  FAIL  " + nombre + (detalle ? "  [" + detalle + "]" : "")); }
}
const esperar = ms => new Promise(r => setTimeout(r, ms));
function evento(id, estado, clase, extra) {
  const n = {
    id: "ev-" + id, bomba: "5000" + (id % 1000), tajo: "tabaco",
    linea: "L1", previo: "Operativo", estado, clase,
    motivo: "Prueba", cuando: new Date().toISOString(), usuario: "Prueba", itemId: id
  };
  if (extra) Object.assign(n, extra);
  return n;
}

(async function () {
  const clave = RD.notificaciones().clave;
  console.log("Clave de notificaciones: " + clave);

  /* 1) Migración: solo Down sobrevive */
  localStorage.setItem(clave, JSON.stringify({
    pendientes: [
      evento(991001, "Down", "down"),
      evento(991002, "Operativo", "operativo"),
      evento(991003, "Standby", "standby"),
      evento(991004, "En proceso", "en proceso")
    ],
    atendidas: ["ev-viejo-1", "ev-viejo-2"]
  }));
  RD.notificacionesIniciar();
  let p = RD.notificaciones();
  caso("Migración: solo queda el Down", p.pendientes.length === 1 && p.pendientes[0].id === "ev-991001",
    "pend=" + p.pendientes.length);
  caso("Migración: conserva historial de atendidas",
    p.atendidas.includes("ev-viejo-1") && p.atendidas.includes("ev-viejo-2"), "atend=" + p.atendidas.length);
  RD.notificacionesIniciar();
  p = RD.notificaciones();
  caso("Migración idempotente", p.pendientes.length === 1 && p.pendientes[0].id === "ev-991001",
    "pend=" + p.pendientes.length);

  /* 2) Aviso temporal informativo con CERO Down pendientes */
  RD.notificacionesConfirmarTodas();
  caso("Confirmación masiva marca Down y deja 0",
    RD.notificaciones().pendientes.length === 0, "pend=" + RD.notificaciones().pendientes.length);
  const agregadoOp = RD.notificacionesTempAgregar(evento(992001, "Operativo", "operativo"));
  caso("Informativo visible con 0 Down pendientes",
    agregadoOp === true && RD.notificacionesTemp().includes("ev-992001"), "temp=" + RD.notificacionesTemp().join(","));
  caso("El informativo no altera el contador de Down",
    RD.notificaciones().pendientes.length === 0);

  /* 3) Temporales desaparecen en ~5 s (usar la duración configurada) */
  const cfgMs = (ventana.CONFIG.notificacionesMonitoreo && ventana.CONFIG.notificacionesMonitoreo.temporalesMs) || 5000;
  caso("Duración configurada = 5000 ms", cfgMs === 5000, "cfg=" + cfgMs);
  await esperar(cfgMs + 400);
  caso("El aviso Operativo se retira tras ~5 s",
    !RD.notificacionesTemp().includes("ev-992001") && RD.notificacionesTemp().length === 0,
    "temp=" + RD.notificacionesTemp().join(","));

  /* 4) 5 Down + 10 informativos simultáneos */
  const cinco = [];
  for (let i = 0; i < 5; i++) cinco.push(evento(993000 + i, "Down", "down"));
  localStorage.setItem(clave, JSON.stringify({ pendientes: cinco, atendidas: [] }));
  RD.notificacionesIniciar();
  caso("5 Down se anclan", RD.notificaciones().pendientes.length === 5);
  for (let j = 0; j < 10; j++) {
    RD.notificacionesTempAgregar(evento(992100 + j, j % 2 ? "Operativo" : "Standby", j % 2 ? "operativo" : "standby"));
  }
  caso("10 informativos simultáneos se apilan sin alterar los 5 Down",
    RD.notificacionesTemp().length === 10 && RD.notificaciones().pendientes.length === 5,
    "temp=" + RD.notificacionesTemp().length);
  await esperar(cfgMs + 400);
  caso("Los 10 informativos se retiran solos y los 5 Down prevalecen",
    RD.notificacionesTemp().length === 0 && RD.notificaciones().pendientes.length === 5,
    "temp=" + RD.notificacionesTemp().length + " pend=" + RD.notificaciones().pendientes.length);

  /* 5) Confirmación masiva de 20 Down en una operación */
  const veinte = [];
  for (let k = 0; k < 20; k++) veinte.push(evento(994000 + k, "Down", "down"));
  localStorage.setItem(clave, JSON.stringify({ pendientes: veinte, atendidas: [] }));
  RD.notificacionesIniciar();
  caso("20 Down pendientes", RD.notificaciones().pendientes.length === 20);
  caso("Botón masivo visible con contador 20",
    botonTodas.hidden === false && String(botonTodasN.textContent) === "20",
    "hidden=" + botonTodas.hidden + " n=" + botonTodasN.textContent);
  const nConf = RD.notificacionesConfirmarTodas();
  caso("Confirmación masiva marca las 20 y vacía la pila",
    nConf === 20 && RD.notificaciones().pendientes.length === 0,
    "conf=" + nConf + " pend=" + RD.notificaciones().pendientes.length);
  caso("Las 20 quedan como atendidas", RD.notificaciones().atendidas.length >= 20,
    "atend=" + RD.notificaciones().atendidas.length);

  /* 6) Confirmación individual */
  localStorage.setItem(clave, JSON.stringify({
    pendientes: [evento(996001, "Down", "down"), evento(996002, "Down", "down")],
    atendidas: []
  }));
  RD.notificacionesIniciar();
  RD.notificacionesConfirmar("ev-996001");
  await esperar(300);
  caso("Confirmación individual retira solo una",
    RD.notificaciones().pendientes.length === 1 && RD.notificaciones().pendientes[0].id === "ev-996002",
    "pend=" + RD.notificaciones().pendientes.map(x => x.id).join(","));

  /* 7) Down seguido de Operativo: ambos coexisten; el Down se conserva */
  const pDown = RD.notificaciones().pendientes[0];
  RD.notificacionesTempAgregar(evento(992900, "Operativo", "operativo", { bomba: pDown.bomba }));
  caso("DOWN + Operativo posterior coexisten (temporal y Down)",
    RD.notificacionesTemp().includes("ev-992900") && RD.notificaciones().pendientes.length === 1,
    "temp=" + RD.notificacionesTemp().join(",") + " pend=" + RD.notificaciones().pendientes.length);
  await esperar(cfgMs + 400);
  caso("El temporal se retira y el Down original sigue pendiente",
    !RD.notificacionesTemp().includes("ev-992900") && RD.notificaciones().pendientes.length === 1,
    "pend=" + RD.notificaciones().pendientes.length);

  /* 8) Avisos fuera de matriz no se muestran */
  RD.estado().modo = "estado";
  const enEstado = RD.notificacionesTempAgregar(evento(992950, "Operativo", "operativo"));
  caso("En otra vista no se agrega aviso temporal", enEstado === false && RD.notificacionesTemp().length === 0,
    "temp=" + RD.notificacionesTemp().length);
  RD.estado().modo = "matriz";

  console.log("\nRESULTADO: " + pass + " PASS / " + fail + " FAIL");
  process.exit(fail ? 1 : 0);
})().catch(e => { console.error("ERROR:", e); process.exit(1); });
