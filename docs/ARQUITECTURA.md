# Arquitectura

Cómo está construida la intranet por dentro: capas, módulos, flujo de datos y las
decisiones que la hacen funcionar dentro de SharePoint sin backend.

---

## Índice

1. [Vista general](#1-vista-general)
2. [Capas](#2-capas)
3. [Jerarquía de carga de scripts](#3-jerarquía-de-carga-de-scripts)
4. [El módulo `config.js`](#4-el-módulo-configjs)
5. [El módulo `env.js`](#5-el-módulo-envjs)
6. [El módulo `sharepoint-api.js`](#6-el-módulo-sharepoint-apijs)
7. [El módulo `app.js`](#7-el-módulo-appjs)
8. [Flujo de datos de una lectura](#8-flujo-de-datos-de-una-lectura)
9. [Flujo de datos de una escritura](#9-flujo-de-datos-de-una-escritura)
10. [Cachés y su invalidación](#10-cachés-y-su-invalidación)
11. [Sincronización entre pestañas](#11-sincronización-entre-pestañas)
12. [PWA y funcionamiento offline](#12-pwa-y-funcionamiento-offline)
13. [Restricciones que condicionan el diseño](#13-restricciones-que-condicionan-el-diseño)

---

## 1. Vista general

La aplicación es un conjunto de páginas `.aspx` estáticas que SharePoint sirve
como si fueran HTML. No hay ejecución de código en el servidor: el bloque
`<%@ Page Language="C#" %>` es solo un marcador que SharePoint necesita para
tratar el archivo como página.

```
┌──────────────────────────────────────────────────────────┐
│  NAVEGADOR (Edge / Chrome / Safari móvil)                │
│                                                          │
│  Inicio.aspx ─── app.js ──── config.js                   │
│  pages/*.aspx ── env.js ──── sharepoint-api.js           │
│                  registro-diario.js                       │
│                  doc-explorer.js                          │
│                  lib/*  (bootstrap, leaflet, chartjs…)    │
└────────────────────────┬─────────────────────────────────┘
                         │  fetch + X-RequestDigest
                         ▼
┌──────────────────────────────────────────────────────────┐
│  SHAREPOINT ONLINE                                       │
│                                                          │
│  /_api/web/lists/getbytitle(...)/items                   │
│  /_api/web/GetFileByServerRelativeUrl(...)               │
│  Bibliotecas de documentos                               │
└──────────────────────────────────────────────────────────┘
```

**No hay estado compartido en el cliente.** Todo lo que el usuario ve proviene de
SharePoint o de `localStorage` (solo para la cola offline y preferencias de
interfaz).

---

## 2. Capas

El código está separado en cuatro capas con una regla estricta: **cada capa solo
habla con la inmediatamente inferior**.

| Capa | Archivos | Responsabilidad |
|---|---|---|
| **Presentación** | `*.aspx`, `css/*` | Estructura y estilo. Sin lógica |
| **Orquestación** | `app.js`, `registro-diario.js`, `documental.js`, `reporte.js` | Estado de la vista, render, interacción |
| **Acceso a datos** | `sharepoint-api.js` | **Única** capa que hace `fetch` |
| **Configuración** | `config.js`, `env.js` | Datos estáticos y resolución de rutas |

### Regla que nunca se rompe

> Ningún archivo de presentación ni de orquestación llama a `fetch` directamente.

Si una vista necesita un dato nuevo, se añade un método a `sharepoint-api.js` y se
exporta en el objeto `SPApi`. Esto permite:

- Invalidar cachés de forma centralizada.
- Manejar 401/403/404/500 en un solo sitio.
- Probar la lógica de datos sin tocar la UI.

---

## 3. Jerarquía de carga de scripts

El orden importa: cada módulo asume que el anterior ya existe.

```html
<!-- 1. Dependencias locales -->
<script src="../lib/jquery/jquery.min.js"></script>
<script src="../lib/bootstrap/bootstrap.bundle.min.js"></script>
<script src="../lib/sweetalert2/sweetalert2.all.min.js"></script>

<!-- 2. Configuración (no depende de nada) -->
<script src="../js/config.js"></script>

<!-- 3. Resolución de rutas (depende de CONFIG) -->
<script src="../js/env.js"></script>

<!-- 4. Capa REST (depende de CONFIG) -->
<script src="../js/sharepoint-api.js"></script>

<!-- 5. Módulos de vista (dependen de todo lo anterior) -->
<script src="../js/app.js"></script>
<script src="../js/sync.js"></script>
<script src="../js/confirmar.js"></script>
<script src="../js/panel-admin.js"></script>
<script src="../js/registro-diario.js"></script>
```

`Registro-Diario.aspx` es la única página que carga **todos** los módulos. Las
demás cargan solo lo que necesitan.

---

## 4. El módulo `config.js`

Es la **única fuente de datos estática**. No contiene lógica, solo el objeto
`CONFIG` y utilidades de consulta.

### Estructura de `CONFIG`

```javascript
CONFIG = {
    siteTitle:    "Gerencia de Energía",
    siteSubtitle: "Mina Cerrejón",

    sharePoint: {
        siteUrl: "https://glencore.sharepoint.com/sites/...",
        documentLibrary: "SistemaBombeo",
        lists: {
            estaciones:       "BomEstaciones",
            registrosForm:    "BomRegistrosForm",
            bitacoraEstados:  "BomBitacoraEstados",
            lineas:           "BomLineas",
            users:            "BomUsers",
            roles:            "BomRoles",
            config:           "BomConfig"
        }
    },

    jerarquia: { ... },       // Gerencia → Superintendencia → Sistemas
    sistemas: [ ... ],        // los cuatro sistemas monitoreados
    estructuras: { ... },     // árbol documental por sistema
    geometria: {
        recorridos: { ... }   // TAJO → líneas → bombas → nivel
    },
    mapa: { ... },            // centro, bounds, capas, tiles
    tajos: [ ... ],           // polígonos aproximados
    estaciones: [ ... ],      // estaciones de bombeo
    lineasBombeo: [ ... ],    // polilíneas

    registroDiario: {
        turnos: ["Diurno", "Nocturno"],
        horasTurno: 12,
        panelHistoricoDesde: "2026-12-01"
    },

    historico: {
        codigosMotivo: { ... }  // "15" → "ALTA POTENCIA"
    }
};
```

### Por qué todo está centralizado

Al principio los nombres de listas y las URLs estaban dispersos por el código. Un
cambio de nombre en SharePoint obligaba a buscar en 12 archivos. Ahora se cambia
una línea.

> **Regla:** si necesitas una URL, un nombre de lista o un valor de negocio,
> va en `CONFIG`. Nunca escrito directamente en un módulo.

### Los recorridos (`CONFIG.geometria.recorridos`)

Es la pieza más delicada. Define la topología de cada tajo: qué bombas hay, en qué
línea y en qué nivel.

```javascript
"TABACO": {
    esquema: "TABACO",
    origen: "Tajo Tabaco",
    destino: "Embalse 140",
    bombas: [
        { codigo: "5000304", nivel: "Nivel 1", linea: "L1" },
        { codigo: "5000305", nivel: "Nivel 1", linea: "L1" },
        ...
    ]
}
```

De aquí salen el diagrama del tajo, la matriz del Reporte Base Monitoreo y los
conteos de avance. **Si un recorrido está mal, la vista entera miente.**

---

## 5. El módulo `env.js`

Resuelve rutas y detecta el entorno de ejecución. No tiene datos de negocio.

### Qué resuelve

1. **¿Dónde estoy ejecutando?** — SharePoint directo, dentro de un iframe o
   servidor estático.
2. **¿Cómo se llama la página destino?** — traduce claves a archivos `.aspx`.

### Mapas internos

```javascript
var RAIZ  = { "index": "Inicio", "inicio": "Inicio" };

var PAGES = {
    "nosotros":               "Nosotros",
    "sistemas":               "Sistemas",
    "bombeo":                 "Bombeo",
    "equipos-electricos":     "Equipos-Electricos",
    "redes-y-subestaciones":  "Redes-y-Subestaciones",
    "suministro-de-energia":  "Suministro-de-Energia",
    "documental":             "Documental",
    "indicadores":            "Indicadores",
    "seguridad":              "Seguridad",
    "contactos":              "Contactos",
    "registro-diario":        "Registro-Diario"
};
```

### API pública

```javascript
APP_ENV.pageUrl("bombeo")     // → "../pages/Bombeo.aspx"
APP_ENV.esSharePoint()        // → true si el host termina en .sharepoint.com
APP_ENV.detalle()             // → objeto de diagnóstico (usar en consola)
```

> Cuando se añade una página hay que registrarla **aquí** y en
> `tools/generar-aspx.ps1`, o los enlaces darán 404.

---

## 6. El módulo `sharepoint-api.js`

La capa REST. Es el archivo más crítico del proyecto. Expone el objeto global
`SPApi`.

### Núcleo: `fetchJson()`

Toda petición pasa por aquí. Hace cinco cosas:

```javascript
function fetchJson(endpoint, options = {}) {
    // 1. Resuelve URL absoluta desde siteUrl
    // 2. Rechaza si no hay red declarada
    // 3. Añade Accept: application/json;odata=verbose
    // 4. En GET: cache "no-store" + parámetros _= y _ts=
    // 5. Traduce la respuesta a errores tipados
}
```

### Clasificación de errores

Los fallos se etiquetan para que la vista decida sin mirar cadenas de texto:

| Tipo | Cuándo | Consecuencia |
|---|---|---|
| `RED` | `!navigator.onLine`, `Failed to fetch`, DNS, timeout, 5xx | Se conservan los permisos vigentes, no se acusa al usuario |
| `SESION` | `401`/`403`, `opaqueredirect`, redirección a login, HTML de login | Compuerta en pausa, banner «Reconectar», cola intacta |
| `DATO` | `200 OK` con JSON válido | **Único** caso en que «0 filas» significa algo real |

> Este contrato es la razón por la que un fallo de red ya no se lee como «tu
> cuenta no está registrada en BomUsers».

### Anti-caché

```javascript
function conDescache(url) {
    const ahora = Date.now();
    return url + sep + "_=" + ahora + "&_ts=" + ahora + aleatorio;
}
```

Se añaden **dos** parámetros únicos. Además de `cache: "no-store"`, se envían
`Cache-Control: no-cache` y `Pragma: no-cache` para que un Service Worker o un
proxy corporativo no devuelva la versión anterior.

### Digest de SharePoint

Escribir en SharePoint exige `X-RequestDigest`. Se pide a `/_api/contextinfo`
(solo responde a `POST`) y se cachea hasta poco antes de caducar:

```javascript
let digestCache = { valor: "", expira: 0 };
```

Sin él, todo `POST` devuelve 403.

### Funciones destacadas

| Función | Qué hace |
|---|---|
| `getEstacionesBombeo()` | Lee `BomEstaciones` y aplica el estado vigente |
| `getEstadoVigentePorBomba()` | Fusiona formulario + bitácora, gana el más reciente |
| `getEventosBitacora(bomba)` | Eventos de los últimos 7 días |
| `getEventosBitacoraEnRango(desde, hasta)` | Para el corte histórico |
| `guardarEstadoBitacora(evento)` | **Solo POST**, nunca MERGE ni DELETE |
| `estadoLineaDesdeBombas(bombas, respaldo)` | Regla de estado derivado de línea |
| `getSelloLista(nombre)` | Huella `LastItemModifiedDate` + `ItemCount` |

---

## 7. El módulo `app.js`

El más grande del proyecto (~19 000 líneas). Cubre:

- Render del portal institucional (componentes reutilizables).
- Mapa de Leaflet con tajos, estaciones y líneas.
- Paneles de tajo, nivel, línea y estación.
- Curvas de secado con Chart.js.
- Carruseles de fotos.
- Árbol documental (`renderSistemaTree`).

### Componentes clave

```javascript
App.renderSistemaTree(containerId, sistemaId)
App.selectFolder(folderId)
App.toggleFolder(event, folderId)
App.renderEstacionesMapa(containerId)
App.showEstacion(estacionId)
```

Toda la lógica es **parametrizada**: no hay funciones separadas por sistema, se
usa `data-sistema` sobre el mismo componente.

---

## 8. Flujo de datos de una lectura

Ejemplo: se abre `Registro-Diario.aspx?modo=matriz`.

```
1. <head> inline script     → resuelve ?modo=matriz, deja clase en <html>
2. registro-diario.js       → arranque, lee CONFIG y URL
3. cargarContexto(silencioso=false)
   ├─ invalidarTodo()       → bota TODOS los cachés de la capa REST
   ├─ invalidarCachesVista()→ bota cachés propias de la vista
   └─ Promise.all([
        cargarEstados()      → getEstacionesBombeo()
        cargarRegistros()    → getHistoricoForm() filtrado por tajo/fecha
      ])
4. construirModelo(tajo)    → aplica el estado vigente a cada bomba
5. pintarMatriz()           → 9 tarjetas de tajo, celdas por línea
6. refrescarBitacora()      → getEventosBitacora() → feed lateral
7. evaluarAlertasBitacora() → detecta Ids nuevos y dispara alerta
```

### Invalidación antes de leer

Fíjate en el paso 3: **cada lectura empieza botando los cachés**. Suena
ineficiente, pero es lo que garantiza que un refresco muestre el dato real. Sin
esto, la vista repintaba exactamente lo mismo aunque SharePoint ya tuviera el dato
nuevo, y el refresco automático parecía no funcionar.

Las peticiones se agrupan por lo que se necesita, no por caché: una lectura de la
matriz son 3 peticiones, no 30.

---

## 9. Flujo de datos de una escritura

Ejemplo: se cierra un turno en `?modo=horas` con un cambio de estado.

```
1. validar(modal)                → horas suman 12, motivos presentes
2. pedirConfirmacionHoras()      → diálogo con resumen
3. decidirPuenteEstadoHoras()    → ¿hubo cambio real de estado o causa?
4. POST / MERGE en BomRegistrosForm
5. reflejarRegistroGuardado()    → actualiza estado.registros en memoria
6. SI huboCambioReal Y día operativo en curso:
     ├─ POST en BomBitacoraEstados         (evento append-only)
     ├─ MERGE en BomEstaciones             (estado vivo)
     └─ guardarPrevioLocal()               (transición para el historial)
7. avisarOtrasPestanas()         → BroadcastChannel + localStorage
8. Toast de confirmación
```

### Orden crítico

El aviso a otras pestañas (paso 7) ocurre **después** de que el `POST` y el `MERGE`
hayan terminado. Si se emite antes, la otra tablet relee con la escritura a medio
indexar y se queda con el color anterior.

### La compuerta del puente

```javascript
huboCambio = (estadoNuevo !== estadoVigente)
          || (estadoNuevo !== "Operativo" && motivoNuevo !== motivoVigente);

puente = huboCambio && !esFechaHistorica(fechaOperativa);
```

- Un cierre `Operativo → Operativo` con las mismas horas **no** genera evento.
- Editar un día pasado **nunca** altera el estado vivo ni la bitácora.

---

## 10. Cachés y su invalidación

Hay dos familias. Confundirlas fue la causa de varios bugs.

### Cachés de la capa REST (`sharepoint-api.js`)

| Variable | Contenido | Se invalida con |
|---|---|---|
| `ultimoEstadoCache` | Último estado por bomba (formulario) | `invalidarEstados()` |
| `bitacoraCache` | Último evento por bomba | `invalidarBitacora()` |
| `bitacoraEventosCache` | Lista completa de eventos | `invalidarBitacora()` |
| `mapaEstacionesCache` | Filas de `BomEstaciones` | `invalidarTodo()` |
| `permisosCache` / `rolesCache` | Permisos del usuario | `invalidarPermisos()` |
| `usuarioCache` | Identidad de SharePoint | `invalidarTodo()` |

`invalidarTodo()` bota todas. **No** toca geometría ni GeoJSON: esos no cambian
durante la sesión.

### Cachés de la vista (`registro-diario.js`)

| Variable | Contenido |
|---|---|
| `histFormCache` | Histórico del formulario por fecha |
| `histCache` | Corte histórico resuelto de una fecha |
| `matrizBombasCache` | Modelo de la matriz |
| `ultimoReportadoCache` | Último estado reportado por bomba |

### La trampa de `histCache`

`histCache` guarda el corte **de una fecha concreta**, no el estado en vivo. Por
eso `invalidarCachesVista()` lo conserva cuando hay un corte activo:

```javascript
if (!modoCorte()) {
    histCache = { fecha: "", porBomba: {}, eventos: [], cargando: false };
}
```

Y `modoCorte()` debe mirar **ambos** filtros (`matrizFilFecha` y `estado.fecha`).
Si solo mira uno, recargar el contexto borra el corte y todas las tarjetas caen en
«Sin estado».

---

## 11. Sincronización entre pestañas

Dos mecanismos en paralelo, porque ninguno funciona en todos los casos:

```javascript
// 1. BroadcastChannel (moderno, entre pestañas del mismo origen)
canalPestanas = new BroadcastChannel("bombeo-estado-sync");

// 2. localStorage + evento "storage" (respaldo)
localStorage.setItem("bombeo-sync-aviso", String(Date.now()));
```

Al recibir un aviso se llama `alCambiarDatosExternos()`:

```javascript
1. api.invalidarTodo()
2. gate.sello = ""           // fuerza relectura
3. refrescarSilenciosoConAviso()
4. gateProgramar()           // reinicia el ciclo
```

### Cola de re-ejecución

Si llega un aviso mientras hay una lectura en vuelo, **no se descarta**:

```javascript
if (refrescoEnVuelo) {
    refrescoPendiente = true;   // se anota
    return refrescoEnVuelo;
}
```

Al terminar la lectura en curso, si `refrescoPendiente` está en `true`, se relanza
una nueva lectura tras 300 ms (para dar tiempo a SharePoint a indexar dos
escrituras simultáneas).

### Compuerta de 10 s

No descarga filas: pide solo el sello de tres listas.

```
cada 10 s:
  ├─ leerSellos()          → 3 peticiones de ~150 bytes
  ├─ si la huella cambió   → refrescarSilenciosoConAviso()
  └─ SIEMPRE liberar enCurso en el finally
```

La liberación en `finally` es lo que impide que un error congele el polling hasta
que alguien pulse F5.

---

## 12. PWA y funcionamiento offline

`Registro-Diario.aspx` es instalable como app en tablet y móvil.

| Archivo | Función |
|---|---|
| `pages/manifest-registro-diario.json` | Nombre, íconos, `start_url`, `display: standalone` |
| `pages/sw-registro-diario.js` | Service Worker: cachea el shell de la app |

### Qué se cachea y qué no

Se cachea **solo el shell** (HTML, CSS, JS, íconos) para que la app abra sin red.
Los datos **nunca** se cachean por el Service Worker: siempre van con `no-store`.

### Cola offline

`localStorage` bajo `rd_cola_offline_v1`:

```
clave = tajo|fecha|bomba
```

- Corregir el mismo registro sin conexión **sobrescribe** la misma entrada.
- Solo se retira un ítem tras recibir `200`/`201` del servidor.
- Ante `401`/`403` o redirección al login **no se borra nada**: se pausa la
  sincronización.

### Desbloqueo de audio

Los navegadores móviles suspenden el audio hasta un gesto real del usuario. Por eso
hay listeners en `pointerdown`, `touchstart` y `keydown` que crean y reanudan
`window._rdAudioCtx` y reproducen un buffer silencioso de 1 muestra.

---

## 13. Restricciones que condicionan el diseño

Cada restricción explica una decisión que de otro modo parece arbitraria.

| Restricción | Consecuencia en el código |
|---|---|
| Sin build | Todo en ES5 con `var` y `function`; nada de módulos ES |
| Sin CDN | 13 librerías copiadas a `lib/`, ~4 MB versionados |
| SharePoint como único backend | Toda escritura pasa por `X-RequestDigest` |
| GPO con `ConstrainedLanguage` | Los `.ps1` evitan `[IO.File]`, `Add-Type`, `Stack` |
| Sin `node` en el equipo | `tools/check-js-balance.ps1` valida sintaxis |
| Tablets con Wi-Fi intermitente | Cola offline + clasificación `RED`/`SESION`/`DATO` |
| Sesión de SharePoint caduca | Ningún error de red recarga la página; solo el botón manual |
| Móviles bloquean autoplay | Desbloqueo de audio en el primer gesto |
| `.aspx` con BOM obligatorio | Sin BOM, «Energía» se ve «EnergÃa» |

---

## Ver también

- [MODELO-DE-DATOS.md](MODELO-DE-DATOS.md) — listas, columnas y contratos
- [CAPTURA-DIARIA.md](CAPTURA-DIARIA.md) — los tres modos en detalle
- [PUBLICACION.md](PUBLICACION.md) — sincronización y verificación
