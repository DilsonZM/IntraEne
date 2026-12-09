# Paquete de contexto — IntraEne

> **Qué es este archivo:** guía para que un chat externo entienda el proyecto
> sin acceso al repositorio ni a SharePoint.
>
> **Qué adjuntar:** `energia-intranet-contexto.zip` (1,0 MB, 74 archivos).

---

## Qué contiene el ZIP

Solo **texto**: código, documentación y herramientas. **Sin binarios.**

```
energia-intranet/
├── AGENTS.md          29 KB  ← reglas de diseño, contenido y paleta
├── README.md          16 KB  ← punto de entrada del proyecto
├── .gitignore / .gitattributes
├── js/                2,3 MB ← 12 módulos: TODO el comportamiento
├── css/               658 KB ← 6 hojas de estilo
├── pages/             209 KB ← 14 archivos (.aspx + PWA)
├── docs/              341 KB ← 6 documentos técnicos
└── tools/             173 KB ← 32 scripts PowerShell + payload KMZ
```

### Qué NO incluye (a propósito)

| Excluido | Tamaño | Motivo |
|---|---|---|
| `lib/` | 1,7 MB | Librerías de terceros (Bootstrap, Leaflet, jQuery…). Se descargan de su fuente original |
| `img/` | 3,1 MB | Fotografías y logos corporativos |
| `data/` | 4,2 MB | JSON de histórico operativo y Excel de respaldo |
| `DocExt/` | 1,3 MB | PDF, XLSX y KML fuente del negocio |
| `.git/` | — | Historia de Git |

---

## Los 5 archivos que hay que leer primero

Si el otro chat solo va a leer cinco, que sean estos:

| Orden | Archivo | Por qué |
|---|---|---|
| 1 | `README.md` | Qué es el proyecto, stack, cómo se publica |
| 2 | `AGENTS.md` | Reglas de diseño, paleta corporativa, jerarquía organizacional |
| 3 | `docs/ARQUITECTURA.md` | Capas, flujo de datos, cachés, compuerta de refresco |
| 4 | `docs/MODELO-DE-DATOS.md` | Listas de SharePoint con sus columnas reales |
| 5 | `docs/CAPTURA-DIARIA.md` | Los 3 modos de captura y el día operativo |

---

## Resumen ejecutivo para pegar en el chat

```markdown
Intranet corporativa de la Superintendencia de Energía de Mina Cerrejón (Glencore).

STACK: HTML5 + CSS3 + JavaScript vanilla (ES5 con var/function). Sin build, sin
npm, sin backend, sin CDN. Se sirve como páginas .aspx desde SharePoint Online.
Las 13 librerías de terceros viven en lib/ y se publican junto al sitio.

ARQUITECTURA EN 4 CAPAS (una capa solo habla con la inferior):
  · Presentación   → *.aspx + css/
  · Orquestación   → app.js, registro-diario.js, documental.js, reporte.js
  · Datos          → sharepoint-api.js  ← ÚNICA que hace fetch
  · Configuración  → config.js, env.js

REGLA QUE NUNCA SE ROMPE: ningún archivo de presentación ni de orquestación
llama a fetch directamente. Todo pasa por SPApi.

SHAREPOINT ES LA FUENTE DE VERDAD. El frontend no es una base de datos; los
objetos en memoria son cachés que se invalidan en cada escritura.

LISTAS PRINCIPALES:
  BomRegistrosForm    → cierres de turno (horas por bomba y turno)
  BomBitacoraEstados  → cambios de estado, APPEND-ONLY
  BomEstaciones       → estado vivo de cada estación
  BomLineas           → líneas con geometría
  BomUsers/Roles/Config → permisos propios
  SistemaBombeo       → biblioteca documental

LA APP DE CAPTURA tiene 3 modos, en pages/Registro-Diario.aspx?modo=...
  ?modo=horas   Horas operativas: cierre de turno, suma obligatoria 12 h
  ?modo=estado  Reportar estado: cambio puntual sin horas
  ?modo=matriz  Reporte Base Monitoreo: panorama en vivo de todos los tajos

DÍA OPERATIVO: 06:00 → 05:59 del día siguiente (hora Bogotá, UTC-5).
No es el día calendario. Un Nocturno de las 02:15 pertenece al día anterior.
fechaOperativaISO(t) = (hora Bogotá de t) - 6 horas → YYYY-MM-DD

PUBLICACIÓN: no hay comando de subida. La carpeta vive en OneDrive y OneDrive
sincroniza a SiteAssets/SitePages/energia-intranet/. Luego se ejecuta
tools/subir-version.ps1 para cambiar el ?v= de las 13 páginas y romper el caché.
Latencia real: 30 s a 5 min. Nunca asumir que falló por no verlo al instante.
```

---

## Reglas de negocio que no se deben romper

Están en `README.md` §9 y en `docs/MODELO-DE-DATOS.md`. Las cinco más críticas:

| Regla | Consecuencia si se rompe |
|---|---|
| El día operativo empieza a las **06:00**, no a medianoche | La madrugada se parte en dos fechas |
| **Nunca** aplicar `fechaOperativaISO()` a `FECHA_CAPTUTA` | Esa columna ya guarda el día operativo; se desplazaría un día |
| `BomBitacoraEstados` **no tiene** columna `LINEA` | Un POST con esa columna da 400 silencioso |
| La bitácora es **append-only** | Se perdería la transición que muestra el historial |
| `credentials: "same-origin"`, nunca `"include"` | La tablet acaba pidiendo credenciales a Entra ID |

---

## Trampas del entorno (si el otro chat va a ejecutar algo)

- **PowerShell 5.1 en `ConstrainedLanguage`**: no funcionan `[IO.File]::*`,
  `Add-Type`, `[Text.StringBuilder]`, `.Count` sobre `[regex]::Matches`.
- **No hay `npm`** en el proyecto. El sitio no lo necesita.
- **Los `.aspx` van en UTF-8 CON BOM.** Sin BOM, «Energía» se ve «EnergÃa».
- **Validar JS**: `tools/check-js-balance.ps1` comprueba que `{ } ( ) [ ]`
  cierren en orden, ignorando cadenas, comentarios, regex y template literals.
  Si hay Node disponible, `node --check archivo.js` es más directo.

---

## Estado actual (2026-12-09)

- Versión publicada: **v15.41**
- Repositorio: `github.com/DilsonZM/IntraEne` (privado)
- Pendiente: cargar en la lista `BomLineas` de SharePoint el payload
  `tools/kmz6-payload.json` (15 geometrías: 6 tramos de La Puente + 9 de EWP
  corregidos). Sin esa carga, las líneas de La Puente aparecen sin dibujo.

---

## Si el otro chat necesita más

Puedo generar paquetes adicionales por separado:

| Paquete | Contenido | Peso aproximado |
|---|---|---|
| `data/` | JSON de histórico y Excel de respaldo | 4,2 MB |
| `DocExt/` | PDF, XLSX y KML fuente del negocio | 1,3 MB |
| `img/` | Fotografías y logos | 3,1 MB |
| `lib/` | Librerías locales completas | 1,7 MB |

Solo hay que pedirlo.
