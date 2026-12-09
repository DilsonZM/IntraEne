# IntraEne — Intranet Superintendencia de Energía

Intranet corporativa de la **Superintendencia de Energía** de **Mina Cerrejón**
(Glencore). No es una web comercial: es el portal interno desde el que se opera y
se consulta el **Sistema de Bombeo** de la mina.

> **Energía que impulsa la operación.**

---

## Índice

1. [Qué es esto](#1-qué-es-esto)
2. [Stack y restricciones](#2-stack-y-restricciones)
3. [Cómo está organizado el repositorio](#3-cómo-está-organizado-el-repositorio)
4. [Las páginas](#4-las-páginas)
5. [Los tres modos de la captura diaria](#5-los-tres-modos-de-la-captura-diaria)
6. [Arquitectura de datos: SharePoint es la fuente de verdad](#6-arquitectura-de-datos-sharepoint-es-la-fuente-de-verdad)
7. [Cómo se publica](#7-cómo-se-publica)
8. [Cómo trabajar en el código](#8-cómo-trabajar-en-el-código)
9. [Reglas de negocio que no se deben romper](#9-reglas-de-negocio-que-no-se-deben-romper)
10. [Herramientas de `tools/`](#10-herramientas-de-tools)
11. [Documentación adicional](#11-documentación-adicional)
12. [Glosario](#12-glosario)

---

## 1. Qué es esto

La Superintendencia de Energía opera el sistema de bombeo de agua de la mina:
bombas, líneas, subestaciones y suministro eléctrico. Este portal cubre:

| Área | Qué resuelve |
|---|---|
| **Portal institucional** | Quiénes somos, organización, sistemas, seguridad, contactos |
| **Captura diaria de bombeo** | Horas de operación/standby/down por bomba y turno |
| **Reporte Base Monitoreo** | Panorámica en vivo de todos los tajos con historial de cambios de estado |
| **Mapa operacional** | Tajos, estaciones y líneas de bombeo georreferenciados |
| **Gestión documental** | Árbol de carpetas y archivos de la biblioteca `SistemaBombeo` |
| **Indicadores** | Disponibilidad, cumplimiento, confiabilidad |

Todo corre **dentro de SharePoint Online**, sin servidor propio.

---

## 2. Stack y restricciones

La restricción manda el diseño. Es deliberadamente conservador:

| Se usa | No se usa |
|---|---|
| HTML5 + CSS3 | Node.js, npm, yarn, pnpm |
| JavaScript ES5/ES6 vanilla | React, Vue, Angular |
| Bootstrap local (`lib/bootstrap/`) | Webpack, Vite, cualquier build |
| `.aspx` servidas por SharePoint | PHP, Express, backend propio |
| SharePoint REST API | Firebase, Supabase, bases externas |
| `fetch` + digest de SharePoint | CDN externos |

**Consecuencias prácticas:**

- No hay `npm install`. El proyecto se abre y se edita el archivo directamente.
- **Ninguna librería se carga por CDN.** Todo vive en `lib/` y se publica junto al sitio.
- El JavaScript se escribe en **ES5 con `var` y `function`** en los módulos grandes
  (`app.js`, `registro-diario.js`) para no requerir transpilación.
- Los `.aspx` se guardan en **UTF-8 con BOM**. Sin BOM se rompen los acentos.

---

## 3. Cómo está organizado el repositorio

```
energia-intranet/
│
├── Inicio.aspx                 ← PORTADA (raíz de la app)
├── AGENTS.md                   ← reglas de diseño y contenido
├── README.md                   ← este archivo
│
├── pages/                      ← una .aspx por vista
│   ├── Nosotros.aspx
│   ├── Sistemas.aspx
│   ├── Bombeo.aspx
│   ├── Equipos-Electricos.aspx
│   ├── Redes-y-Subestaciones.aspx
│   ├── Suministro-de-Energia.aspx
│   ├── Documental.aspx
│   ├── Indicadores.aspx
│   ├── Seguridad.aspx
│   ├── Contactos.aspx
│   ├── Registro-Diario.aspx    ← app de captura (los 3 modos)
│   ├── Acceso-Bombeo.aspx      ← página padre del QR
│   ├── manifest-registro-diario.json
│   └── sw-registro-diario.js   ← service worker (PWA)
│
├── css/
│   ├── bootstrap.min.css
│   ├── energia.css             ← estilos del portal
│   ├── registro-diario.css     ← estilos de la app de captura
│   ├── doc-explorer.css
│   ├── confirmar.css
│   └── panel-admin.css
│
├── js/
│   ├── config.js               ← TODA la configuración (tajos, recorridos, rutas)
│   ├── env.js                  ← resolución de rutas .aspx
│   ├── sharepoint-api.js       ← ÚNICA capa REST
│   ├── app.js                  ← portal, mapa, componentes
│   ├── registro-diario.js      ← lógica de los 3 modos de captura
│   ├── doc-explorer.js         ← explorador documental
│   ├── documental.js
│   ├── reporte.js
│   ├── panel-admin.js          ← administración de roles
│   ├── sync.js                 ← sincronización entre pestañas
│   ├── confirmar.js
│   └── booster-inspeccion.js
│
├── lib/                        ← dependencias locales (nunca CDN)
│   ├── bootstrap/  fontawesome/  leaflet/  chartjs/
│   ├── jquery/  owlcarousel/  three/  sweetalert2/
│   └── animate/  waypoints/  wow/  easing/  bootstrap-icons/
│
├── data/                       ← datos de respaldo y semillas
│   ├── estaciones-bombas.json
│   ├── curvas-secado.json
│   ├── historico-operacion.json
│   ├── KmlRutas.geojson
│   └── lote-01..15.json        ← migración del histórico
│
├── img/                        ← íconos, favicons, imágenes PWA
│
├── tools/                      ← scripts PowerShell de mantenimiento
│   ├── subir-version.ps1       ← publica el ?v= en las 13 páginas
│   ├── generar-aspx.ps1        ← regenera las páginas
│   ├── check-js-balance.ps1    ← valida sintaxis JS sin Node
│   └── ...
│
├── DocExt/                     ← documentos fuente del negocio
│   ├── Reporte_Actividades_Intranet_Bombeo.md
│   ├── KmlRutas*.kml/.kmz
│   ├── HorasBombas_Octubre_2026-Dewatering.xlsx
│   ├── Seguimiento Estaciones de Bombeo.xlsx
│   └── ListadoCodigosDown&StandBy.xlsx
│
└── docs/                       ← documentación técnica
    ├── ARQUITECTURA.md
    ├── MODELO-DE-DATOS.md
    ├── CAPTURA-DIARIA.md
    ├── PUBLICACION.md
    └── HISTORIAL-TECNICO.md    ← bitácora de correcciones v14 → v15
```

---

## 4. Las páginas

Todas las páginas son `.aspx`, viven en `pages/` (salvo `Inicio.aspx`) y usan
**rutas relativas**. Nunca `/sites/...` absolutas: la app debe funcionar en
cualquier subcarpeta de SharePoint.

| Página | Para qué |
|---|---|
| `Inicio.aspx` | Portada institucional con Hero, sistemas, indicadores, equipo |
| `Nosotros.aspx` | Quiénes somos y estructura organizacional |
| `Sistemas.aspx` | Hub de los cuatro sistemas monitoreados |
| `Bombeo.aspx` | Sistema de bombeo: mapa, disponibilidad y documentos |
| `Equipos-Electricos.aspx` | Equipos eléctricos |
| `Redes-y-Subestaciones.aspx` | Redes y subestaciones |
| `Suministro-de-Energia.aspx` | Suministro de energía |
| `Documental.aspx` | Gestión documental de la biblioteca `SistemaBombeo` |
| `Indicadores.aspx` | Indicadores de gestión |
| `Seguridad.aspx` | HSE y procedimientos |
| `Contactos.aspx` | Directorio de la Superintendencia |
| `Registro-Diario.aspx` | **App de captura** con tres modos (ver §5) |
| `Acceso-Bombeo.aspx` | Pantalla que se abre al escanear el QR de campo |

### `Acceso-Bombeo.aspx` — la entrada por QR

Es lo primero que ve un técnico que escanea el código QR. **No carga JavaScript
de datos ni toca SharePoint**: solo presenta tres tarjetas y navega. Así abre al
instante incluso con señal débil en la mina.

---

## 5. Los tres modos de la captura diaria

Todo vive en `pages/Registro-Diario.aspx` y se selecciona con `?modo=`:

| URL | Modo | Qué hace |
|---|---|---|
| `?modo=horas` | **Horas operativas** | Cierre de turno: horas de operación, standby y down por bomba. Suma obligatoria = 12 h. |
| `?modo=estado` | **Reportar estado** | Reporte puntual de estado (Operativo/Standby/Down) sin horas. |
| `?modo=matriz` | **Reporte Base Monitoreo** | Panorámica de todos los tajos en una pantalla, con historial de cambios en vivo. |

El modo se resuelve **antes del primer pintado** (script inline en el `<head>`
que deja una clase en `<html>`), así no hay salto de layout.

### Día operativo: 06:00 → 05:59

No se agrupa por día calendario. Un turno `Nocturno` empieza a las 18:00 y
termina a las 05:59 del día siguiente; agrupar por calendario partiría la
madrugada en dos fechas. La regla implementada:

```
fechaOperativaISO(t) = (hora de Bogotá de t) - 6 horas  →  YYYY-MM-DD
```

Cubre exactamente un `Diurno` (06:00–17:59) más un `Nocturno` (18:00–05:59).
La ventana UTC equivalente es `D 11:00:00Z` → `D+1 10:59:59.999Z`.

### Cola offline

Si se cae el Wi-Fi de la mina, los registros se encolan en `localStorage`
(`rd_cola_offline_v1`) y se sincronizan al recuperar señal. Un registro **nunca**
se marca como guardado sin confirmación del servidor.

---

## 6. Arquitectura de datos: SharePoint es la fuente de verdad

```
Usuario
   ↓
Intranet (HTML/CSS/JS vanilla)
   ↓
SharePoint Online
   ↓
Listas y bibliotecas
```

El frontend **no es una base de datos**. Los cachés en memoria existen solo para
evitar peticiones repetidas y se invalidan en cada escritura.

### Listas principales

| Lista | Contenido |
|---|---|
| `BomRegistrosForm` | Cierres de turno (horas por bomba y turno) |
| `BomBitacoraEstados` | **Append-only**: cada cambio de estado es una fila nueva |
| `BomEstaciones` | Estado vivo actual de cada estación |
| `BomLineas` | Líneas de bombeo con geometría |
| `BomCod` | **Catálogo de motivos** Down/Standby (ver [`docs/MODELO-DE-DATOS.md`](docs/MODELO-DE-DATOS.md#61-bomcod--catálogo-de-motivos)) |
| `BomUsers` / `BomRoles` / `BomConfig` | Permisos y configuración |
| `SistemaBombeo` (biblioteca) | Documentos: planos, manuales, procedimientos |

### Regla de estado vigente

Cuando `BomRegistrosForm` y `BomBitacoraEstados` discrepan, **gana el enviado más
tarde en tiempo real** (`FECHA_HORA` de la bitácora contra `Created` del
formulario). No se compara la fecha operativa primero: eso hacía que un evento de
bitácora de hoy tapara un cierre de horas enviado después.

### Estado derivado de una línea

No se almacena. Se calcula con `SPApi.estadoLineaDesdeBombas()`:

1. Si **al menos una** bomba está `Down` → la línea es `Down`
2. Si no hay `Down` y hay `Standby` → `Standby`
3. `Operativo` **solo** si el 100 % están operativas

---

## 7. Cómo se publica

**No hay comando de subida.** La carpeta del proyecto vive dentro de OneDrive, y
OneDrive sincroniza los cambios a `SiteAssets/SitePages/energia-intranet/` en
SharePoint.

```
Editar archivo  →  OneDrive sincroniza (30 s – 5 min)  →  Recargar con ?nc= nuevo
```

### Publicar una nueva versión

```powershell
powershell -File tools\subir-version.ps1 -Version 15.40
```

Eso reescribe el `?v=` en las 13 páginas para forzar el refresco del caché del
navegador. Salida esperada:

```
 Paginas actualizadas: 13
 Assets PWA presentes: 7
 Verificadas OK: 13   con problemas: 0
```

### Verificar que llegó

**Nunca asumas que falló por no verlo al instante.** OneDrive puede tardar
minutos. Añade un `?nc=` distinto en cada intento y mira el `?v=` del `<script>`
en el código fuente de la página.

---

## 8. Cómo trabajar en el código

### Validar sintaxis JavaScript

No hay `node` en el entorno corporativo, así que el proyecto trae su propio
verificador:

```powershell
powershell -File tools\check-js-balance.ps1 -Ruta js\registro-diario.js
# OK registro-diario.js · 11149 lineas · delimitadores balanceados
```

Comprueba que `{ } ( ) [ ]` cierren en orden, ignorando cadenas, comentarios,
regex y template literals. Detecta los errores introducidos al editar bloques
grandes a mano.

### Reglas de edición

| Archivo | Codificación |
|---|---|
| `*.aspx` | UTF-8 **con** BOM |
| `js/`, `css/` | UTF-8 sin BOM |

Sin BOM en un `.aspx`, los acentos se ven como «EnergÃa».

### Si añades una página

Hay que registrarla en **tres** sitios o no funcionará:

1. Crear `pages/Nueva.aspx`
2. Registrarla en `js/env.js` (mapa `PAGES`)
3. Registrarla en `tools/generar-aspx.ps1` y en `tools/subir-version.ps1`

### PowerShell en este entorno

El equipo corre en `ConstrainedLanguage`. No funcionan:

- `[IO.File]::*`, `[Text.StringBuilder]`, `Add-Type`
- `.Count` sobre `[regex]::Matches`, invocación de métodos sobre objetos

Sí funcionan: `Get-Content`, `Set-Content`, `Select-String`, `setx`.

---

## 9. Reglas de negocio que no se deben romper

Estas reglas costaron bugs reales. Están documentadas para que nadie las
«simplifique»:

| Regla | Por qué |
|---|---|
| El día operativo empieza a las **06:00**, no a medianoche | Un `Nocturno` de 02:15 pertenece al día anterior |
| **Nunca** aplicar `fechaOperativaISO()` a `FECHA_CAPTUTA` | Ya guarda el día operativo a las `05:00:00Z`; se desplazaría un día |
| `BomBitacoraEstados` **no tiene** columna `LINEA` | Un POST con esa columna da 400 silencioso |
| La bitácora es **append-only** | Sobrescribir borraría la transición que se muestra en el historial |
| Un cierre `Operativo → Operativo` **no** genera evento de bitácora | Evita ruido y correos innecesarios |
| Solo se puentea a bitácora en el **día operativo en curso** | Editar un día pasado no debe alterar el estado vivo |
| `credentials: "same-origin"`, nunca `"include"` | Con `"include"` la tablet acaba pidiendo credenciales a Entra ID |
| Los GET llevan `cache: "no-store"` + `_ts=` | Sin esto el Service Worker devuelve datos viejos |
| La compuerta de refresco se libera en `finally` | Un error congelaba el polling hasta hacer F5 |
| El historial de estados es **solo** `BomBitacoraEstados` | Mezclar cierres duplicaba cada cambio |
| El catálogo de motivos vive en **`BomCod`**, no en el código | Agregar o desactivar un código no debe requerir publicar la app |
| Los motivos se guardan como **código de texto**, nunca como Id ni descripción | `004` y `029` conservan el cero inicial; el Id cambiaría el significado |
| Un código se retira con `Activo = No`, **nunca** borrando la fila | Borrarlo dejaría los registros históricos sin interpretación |

---

## 10. Herramientas de `tools/`

Scripts PowerShell de mantenimiento. Se ejecutan desde la raíz del proyecto.

| Script | Qué hace |
|---|---|
| `subir-version.ps1` | Publica el `?v=` nuevo en las 13 páginas |
| `generar-aspx.ps1` | Regenera las `.aspx` desde las plantillas |
| `check-js-balance.ps1` | Valida delimitadores JS sin Node |
| `verificar-versiones.ps1` | Comprueba que todas las páginas tengan la misma versión |
| `hacer-snapshot.ps1` | Copia de seguridad local del árbol |
| `kml-a-geojson.ps1` | Convierte los KML de `DocExt/` a GeoJSON |
| `migrar-historico.ps1` | Carga el histórico en lotes (`data/lote-*.json`) |
| `fix-mojibake.ps1` | Repara acentos rotos por codificación |
| `limpiar-snapshots.ps1` | Purga copias de seguridad antiguas |

> Los `.ps1` son de **mantenimiento**, no forman parte del sitio publicado.

---

## 11. Documentación adicional

| Documento | Contenido |
|---|---|
| [`AGENTS.md`](AGENTS.md) | Reglas de diseño, contenido, paleta y jerarquía organizacional |
| [`docs/ARQUITECTURA.md`](docs/ARQUITECTURA.md) | Capas, módulos y flujo de datos |
| [`docs/MODELO-DE-DATOS.md`](docs/MODELO-DE-DATOS.md) | Listas de SharePoint, columnas y contratos |
| [`docs/CAPTURA-DIARIA.md`](docs/CAPTURA-DIARIA.md) | Los tres modos en detalle, día operativo y offline |
| [`docs/PUBLICACION.md`](docs/PUBLICACION.md) | Sincronización de OneDrive y verificación |
| [`docs/HISTORIAL-TECNICO.md`](docs/HISTORIAL-TECNICO.md) | Bitácora de correcciones por versión |
| [`DocExt/Reporte_Actividades_Intranet_Bombeo.md`](DocExt/Reporte_Actividades_Intranet_Bombeo.md) | Reporte de actividades del proyecto |

---

## 12. Glosario

| Término | Significado |
|---|---|
| **Tajo** | Área de excavación de la mina. Nueve en este proyecto: Tabaco, EWP, Embalse 140, CRS, Comuneros, Retención, entre otros |
| **Línea** | Conjunto de bombas que comparten un recorrido hidráulico |
| **Down** | Bomba fuera de servicio |
| **Standby** | Bomba disponible pero detenida |
| **Operativo** | Bomba en operación |
| **Día operativo** | Ventana de 06:00 a 05:59 del día siguiente |
| **Puente** | Sincronización automática de un cambio de estado hecho en «Horas operativas» hacia `BomBitacoraEstados` |
| **Sello** | Huella de `LastItemModifiedDate` + `ItemCount` que dice si una lista cambió, sin descargar sus filas |
| **Compuerta** | Ciclo de 10 s que pide solo el sello y, si cambió, relee |

---

## Autor

**Dilson Zuleta** — Superintendencia de Energía, Mina Cerrejón.

Repositorio privado. Uso interno.
