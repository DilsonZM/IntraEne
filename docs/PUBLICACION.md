# Publicación y despliegue

Cómo los cambios llegan a SharePoint y cómo verificar que llegaron. **No hay
comando de subida**: OneDrive hace el trabajo.

---

## Índice

1. [El modelo de despliegue](#1-el-modelo-de-despliegue)
2. [Publicar una versión](#2-publicar-una-versión)
3. [Verificar que llegó](#3-verificar-que-llegó)
4. [Actualizar el proyecto desde otro equipo](#4-actualizar-el-proyecto-desde-otro-equipo)
5. [Codificación de archivos](#5-codificación-de-archivos)
6. [Añadir una página nueva](#6-añadir-una-página-nueva)
7. [Problemas frecuentes](#7-problemas-frecuentes)

---

## 1. El modelo de despliegue

La carpeta del proyecto vive **dentro de OneDrive**, sincronizada con la carpeta de
assets de SharePoint:

```
Equipo local
  C:\Users\<usuario>\OneDrive - GLENCORE\...\energia-intranet\
        │
        │  OneDrive sincroniza (30 s – 5 min)
        ▼
SharePoint Online
  SiteAssets/SitePages/energia-intranet/
```

Consecuencias directas:

| Implicación | Detalle |
|---|---|
| **No hay `git push` para publicar** | Guardar el archivo es desplegar |
| **No hay rollback automático** | Para volver atrás hay que restaurar el archivo |
| **La latencia es variable** | De 30 segundos a 5 minutos |
| **El caché del navegador miente** | Por eso existe el `?v=` |

### Por qué existe el `?v=`

SharePoint sirve los assets con cabeceras de caché agresivas. Sin un parámetro de
versión, el navegador sigue ejecutando el JavaScript viejo aunque el archivo haya
cambiado en el servidor.

```html
<script src="../js/registro-diario.js?v=15.40"></script>
```

`tools/subir-version.ps1` reescribe ese `?v=` en las 13 páginas de una vez.

---

## 2. Publicar una versión

### El comando

```powershell
powershell -File tools\subir-version.ps1 -Version 15.40
```

Se ejecuta desde la **raíz del proyecto**.

### Salida esperada

```
SUBIENDO VERSION A ?v=15.40
==============================================================
 Paginas actualizadas: 13
================================================================

 Assets PWA presentes: 7
================================================================

 Verificadas OK: 13   con problemas: 0
```

Si `con problemas` es mayor que `0`, **no des el despliegue por bueno**: alguna
página no quedó actualizada.

### Qué hace el script

1. Recorre `Inicio.aspx` y `pages/*.aspx` (13 archivos).
2. Colapsa duplicados previos (`?v=?v=`).
3. Reemplaza el `?v=` de cada `<script>` y `<link>` local.
4. Verifica el resultado leyendo el archivo otra vez.
5. Comprueba que los 7 assets de PWA estén presentes.

> Las librerías de `lib/` **no** llevan `?v=`: son estáticas y no cambian. Solo los
> archivos propios (`js/`, `css/`) se versionan.

### Convención de numeración

| Salto | Cuándo |
|---|---|
| `15.38 → 15.39` | Cambio funcional, corrección de bug |
| `15.39 → 16.00` | Cambio de arquitectura o rediseño mayor |

El número **no** aparece en la interfaz: es solo para invalidar caché y para poder
decir «estamos en la 15.40».

---

## 3. Verificar que llegó

### Regla de oro

> **Nunca asumas que falló por no verlo al instante.** OneDrive puede tardar
> minutos.

### Procedimiento

1. Abre la página con un `?nc=` **nuevo** cada vez:

   ```
   .../pages/Registro-Diario.aspx?nc=p40&modo=horas
   ```

   El `nc` es «no cache». Si usas el mismo valor, el navegador sirve su copia.

2. Ver el código fuente (`Ctrl+U`) y buscar `?v=`:

   ```html
   <script src="../js/registro-diario.js?v=15.40"></script>
   ```

3. Si el `?v=` es el viejo, **espera y reintenta** con otro `?nc=`. No vuelvas a
   ejecutar `subir-version.ps1`: el archivo local ya está bien, lo que falta es la
   sincronización.

### Comprobar que todas las páginas coinciden

```powershell
powershell -File tools\verificar-versiones.ps1
```

Detecta páginas que quedaron en una versión anterior (típico cuando OneDrive
sincroniza de forma parcial).

---

## 4. Actualizar el proyecto desde otro equipo

Cuando el proyecto se mueve a otro equipo (o a otro bot) hay que restaurar las
dependencias locales.

### Lo que viene en el repositorio

- Todo el código (`js/`, `css/`, `pages/`, `tools/`, `data/`, `img/`)
- Las librerías locales (`lib/`), ~4 MB
- La documentación (`docs/`, `DocExt/`)

### Lo que NO viene (y está en `.gitignore`)

| Excluido | Por qué |
|---|---|
| `IntranetEnergia.zip` | 63 MB, duplica el contenido ya versionado |
| `snapshots/` | Copias de seguridad locales, no son historia |
| `DocExt/_magnex/` | Extracción de un `.xlsx`; se regenera |

### Herramientas externas necesarias

El proyecto **no** las necesita para funcionar, pero sí para mantenerlo:

| Herramienta | Para qué | Nota |
|---|---|---|
| PowerShell 5.1 | Ejecutar `tools/*.ps1` | Viene con Windows |
| Git | Versionado | Sin instalador: ver abajo |

> **Importante:** el sitio publicado **no ejecuta Node, npm ni Python**. Solo el
> navegador. Las herramientas de `tools/` son para el mantenedor, no para el
> usuario final.

---

## 5. Codificación de archivos

Es la fuente de errores más frecuente y más confusa.

| Archivo | Codificación | Sin esto… |
|---|---|---|
| `*.aspx` | UTF-8 **con BOM** | «Energía» se ve «EnergÃa» |
| `js/*.js` | UTF-8 sin BOM | — |
| `css/*.css` | UTF-8 sin BOM | — |
| `*.md` | UTF-8 | — |

### Cómo verificar el BOM

```powershell
Get-Content pages\Registro-Diario.aspx -Encoding Byte -TotalCount 3
# 239,187,191  →  tiene BOM (EF BB BF)
# otra cosa    →  NO tiene BOM
```

### Cómo reparar acentos rotos

```powershell
powershell -File tools\fix-mojibake.ps1
```

Detecta y corrige el doble-encoding típico (`Ã©`, `Ã³`, `Ã±`).

### Cuidado con `Set-Content`

`Set-Content -Encoding UTF8` en PowerShell 5.1 **añade** BOM. Para archivos que no
deben llevarlo:

```powershell
$t = [string](Get-Content $f -Raw -Encoding UTF8)
Set-Content -Path $f -Value $t -Encoding UTF8 -NoNewline
```

En la práctica, la mayoría de los `.js` del proyecto ya llevan BOM y funcionan
igual: el navegador lo tolera. El requisito estricto es solo para los `.aspx`.

---

## 6. Añadir una página nueva

Hay que tocar **cuatro** sitios o no funcionará. Es fácil olvidar uno.

### 1. Crear el archivo

```
pages/Nueva-Vista.aspx
```

Debe empezar con `<%@ Page Language="C#" %>` y guardarse en **UTF-8 con BOM**.

### 2. Registrar en `js/env.js`

```javascript
var PAGES = {
    ...
    "nueva-vista": "Nueva-Vista"    // clave en minúsculas → archivo real
};
```

Sin esto, `APP_ENV.pageUrl("nueva-vista")` devuelve vacío y los enlaces fallan.

### 3. Registrar en `tools/subir-version.ps1`

El script recorre `pages/*.aspx` automáticamente, así que normalmente **no** hace
falta tocarlo. Solo si la página vive fuera de `pages/`.

### 4. Añadir el enlace en la navegación

En el menú de las demás páginas, o en `CONFIG.sistemas` / `CONFIG.quickAccess` si
debe aparecer en los componentes generados.

### Verificar

```powershell
powershell -File tools\subir-version.ps1 -Version 15.41
# Debe decir: Paginas actualizadas: 14
```

---

## 7. Problemas frecuentes

| Síntoma | Causa probable | Solución |
|---|---|---|
| Los cambios no aparecen | OneDrive aún no sincronizó | Esperar, reintentar con `?nc=` nuevo |
| Aparece código viejo | `?v=` no se actualizó | Ejecutar `subir-version.ps1` |
| Una sola página desactualizada | Sincronización parcial | `verificar-versiones.ps1` y volver a publicar |
| Acentos rotos | Archivo guardado sin BOM | Verificar y regrabar con BOM |
| «No tienes permisos» en consola | Sesión de SharePoint caducada | Recargar la página (`401`) |
| El audio no suena en tablet | Contexto suspendido | Tocar la pantalla una vez (gesto real) |
| El polling se detuvo | Se recibió un `401` | Recargar; la compuerta se reanuda sola |
| `429 Too Many Requests` | Demasiadas peticiones | Esperar; el backoff se aplica tras 2 fallos |
| La página carga en blanco | Error de sintaxis JS | `check-js-balance.ps1` sobre el archivo tocado |
| El `.ps1` falla con «method invocation» | `ConstrainedLanguage` | Evitar `[IO.File]`, `Add-Type`, `Stack` |

### Depurar en el navegador

Consola (`F12`) → comandos útiles:

```javascript
APP_ENV.detalle()          // entorno y rutas resueltas
CONFIG.sharePoint.siteUrl   // URL del sitio
SPApi.puedeConsultar()      // ¿hay contexto de SharePoint?
```

> `window.RegistroDiario` se expone solo para depuración. No lo uses como API
> estable.

---

## Ver también

- [ARQUITECTURA.md](ARQUITECTURA.md) — capas y flujo de datos
- [CAPTURA-DIARIA.md](CAPTURA-DIARIA.md) — los tres modos
- [HISTORIAL-TECNICO.md](HISTORIAL-TECNICO.md) — correcciones por versión
