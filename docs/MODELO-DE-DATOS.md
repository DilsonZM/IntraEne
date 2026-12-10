# Modelo de datos

Listas de SharePoint, columnas reales y los contratos que la aplicación asume.
**Todo lo aquí descrito se verificó contra el código**, no contra documentación
teórica.

---

## Índice

1. [Principio general](#1-principio-general)
2. [Sitio y biblioteca](#2-sitio-y-biblioteca)
3. [`BomRegistrosForm`](#3-bomregistrosform)
4. [`BomBitacoraEstados`](#4-bombitacoraestados)
5. [`BomEstaciones`](#5-bomestaciones)
6. [`BomLineas`](#6-bomlineas)
6.1 [`BomCod` — catálogo de motivos](#61-bomcod--catálogo-de-motivos)
7. [Permisos: `BomUsers`, `BomRoles`, `BomConfig`](#7-permisos-bomusers-bomroles-bomconfig)
8. [Biblioteca `SistemaBombeo`](#8-biblioteca-sistemabombeo)
9. [Reglas de resolución entre listas](#9-reglas-de-resolución-entre-listas)
10. [Errores que ya ocurrieron](#10-errores-que-ya-ocurrieron)

---

## 1. Principio general

> **SharePoint es la única fuente de verdad. El frontend no es una base de datos.**

Los objetos en memoria (`estado.estadosPorBomba`, `histCache`, `ultimoEstadoCache`)
son **cachés** con una vida útil corta. Se invalidan en cada escritura y en cada
refresco. Nada que el usuario vea proviene solo del cliente, salvo:

- La cola offline (`localStorage`), que es trabajo pendiente de enviar.
- Las preferencias de interfaz (sonido, alertas).

### Nombres de lista en un solo sitio

Todos los nombres viven en `CONFIG.sharePoint.lists` (`js/config.js`). Ningún
módulo escribe un nombre de lista directamente.

---

## 2. Sitio y biblioteca

| Dato | Valor |
|---|---|
| **Sitio** | `https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia` |
| **Carpeta de assets** | `SiteAssets/SitePages/energia-intranet/` |
| **Biblioteca documental** | `SistemaBombeo` |

### Estructura de la biblioteca

```
SistemaBombeo/
├── 01_Información_General
├── 02_Planos
├── 03_Manuales
├── 04_Mantenimiento
├── 05_Inspecciones
├── 06_Operación
└── 07_Seguridad
```

---

## 3. `BomRegistrosForm`

El cierre de turno: cuántas horas estuvo cada bomba en cada estado.

| Columna | Tipo | Contenido |
|---|---|---|
| `Title` | Texto | `RD-YYYYMMDD-TAJO-DIUR-<últimos10 del código>` |
| `TAJO` | Choice | Tajo del catálogo (mayúsculas) |
| `BOMBA` | Texto | Código numérico de la bomba, ej. `5000304` |
| `TURNO` | Choice | `Diurno` \| `Nocturno` |
| `ESTADO` | Choice | `Operativo` \| `Standby` \| `Down` |
| `HORAS_OPERACION` | Texto numérico | 0–12, un decimal |
| `HORAS_STANDBY` | Texto numérico | 0–12, un decimal |
| `HORAS_DOWN` | Texto numérico | 0–12, un decimal |
| `COD_STANDBY` | Texto | Código de motivo (solo si `HORAS_STANDBY > 0`) |
| `COD_DOWN` | Texto | Código de motivo (solo si `HORAS_DOWN > 0`) |
| `OBSERVACIONES` | Nota | Texto libre del técnico |
| `FECHA_CAPTUTA` | Fecha | **Día operativo a las `05:00:00Z`** |
| `ID_ENVIO` | Texto | Lote del envío: `RD-<fecha>-<tajo>-<turno>` |
| `ID_REGISTRO` | Texto | Identificador único de la fila |
| `CEDULA` | Texto | Usuario que capturó |

### ⚠️ `FECHA_CAPTUTA` no es un timestamp

Se guarda como «el día operativo a las 05:00:00 UTC», que en Bogotá (UTC-5) es
**medianoche**.

**Nunca** le apliques `fechaOperativaISO()`: la desplazarías un día. Para leer el
día operativo, corta la cadena:

```javascript
const diaOperativo = String(fila.FECHA_CAPTUTA).slice(0, 10);
```

### Regla de la suma

`HORAS_OPERACION + HORAS_STANDBY + HORAS_DOWN = 12` exactamente. La validación es
en cliente y bloquea el envío si no cuadra.

### Motivos condicionales

| Situación | `COD_STANDBY` | `COD_DOWN` |
|---|---|---|
| `HORAS_STANDBY > 0` | **Obligatorio** | — |
| `HORAS_DOWN > 0` | — | **Obligatorio** |
| Categoría en 0 | Se envía vacío | Se envía vacío |

Si la categoría queda en cero el código **se limpia** antes de enviar. Así no se
arrastra un motivo oculto de una corrección anterior.

---

## 4. `BomBitacoraEstados`

Registro de cambios de estado, **append-only**. Cada cambio es una fila nueva; una
fila existente jamás se actualiza ni se borra.

| Columna | Tipo | Contenido |
|---|---|---|
| `Title` | Texto | `BT-YYYYMMDD-TAJO-<bomba>-<6 últimos dígitos de Date.now()>` |
| `BOMBA` | Texto | Código numérico |
| `TAJO` | Texto | Tajo en mayúsculas |
| `ESTACION` | Texto | Igual que `BOMBA` |
| `ESTADO` | Choice | `Operativo` \| `Standby` \| `Down` |
| `MOTIVO_STANDBY` | Texto | Vacío si no es Standby |
| `MOTIVO_DOWN` | Texto | Vacío si no es Down |
| `OBSERVACIONES` | Nota | Texto libre |
| `FECHA_HORA` | Fecha | **Instante real del evento** (ISO UTC) |
| `TECNICO` | Texto | Usuario, formato `Apellido, Nombre (Sitio)` |
| `TURNO_REF` | Texto | Turno de referencia: `Diurno` \| `Nocturno` |

### ⚠️ NO existe columna `LINEA`

Es el error más costoso del proyecto: un `POST` con una columna inexistente devuelve
**400 silencioso**. La fila no se crea y la interfaz no muestra nada raro, porque el
reflejo optimista ya pintó el cambio.

Si necesitas la línea de una bomba, derívala de
`CONFIG.geometria.recorridos[tajo]`, no la escribas en la lista.

### Por qué append-only

El historial muestra transiciones (`Operativo → Down`). Si se sobrescribiera la
fila, la transición se perdería: solo quedaría el estado final. El estado anterior
se reconstruye así:

1. El campo `previo` que se recuerda al enviar (`rd_bit_previos_v1`), o
2. el evento anterior de la misma bomba dentro de la ventana de 7 días.

### Qué NO genera fila

| Situación | Resultado |
|---|---|
| Cierre `Operativo → Operativo` sin cambio de causa | **Sin** fila en bitácora |
| Cambio de horas o comentarios en el mismo turno | **Sin** fila en bitácora |
| Edición de una fecha histórica | **Sin** fila en bitácora |
| Cambio real de estado en día operativo en curso | **1 fila** |
| Cambio de causa en Standby/Down, día en curso | **1 fila** |

---

## 5. `BomEstaciones`

Estado **vivo** actual de cada estación. Es la lista que alimenta el mapa.

| Columna | Tipo | Contenido |
|---|---|---|
| `Title` | Texto | Código o prefijo + código (`B1-5000333`, `5000281`) |
| `Estado` | Choice | `operativo` \| `standby` \| `down` (**minúsculas**) |
| … | — | Coordenadas, tajo, línea (según configuración) |

### ⚠️ `Title` no es el código limpio

Formatos reales que conviven:

| `Title` | Código extraído |
|---|---|
| `B1-5000333` | `5000333` |
| `5000281` | `5000281` |
| `BOM-22` | `""` (marcador de ejemplo) |

Se extrae con `SPApi.codigoBombaDeTitulo()`:

```javascript
/(\d{7}(?:-\d)?)/    // el guion de 5000018-1 se conserva
```

### `Estado` usa minúsculas

`BomRegistrosForm` y `BomBitacoraEstados` usan `Operativo`/`Standby`/`Down` con
inicial mayúscula. `BomEstaciones` usa `operativo`/`standby`/`down`. Si no se
homologa, el color del mapa no encuentra la clave y la bomba se pinta gris.

`normalizarEstadoBomba()` hace la homologación y además traduce:

| Valor en la lista | Se interpreta como |
|---|---|
| `no disponible`, `fuera de servicio` | `down` |
| `alerta` | `standby` |

---

## 6. `BomLineas`

Líneas de bombeo con geometría. Alimenta el mapa cuando `siteUrl` está configurado.

| Columna | Tipo | Contenido |
|---|---|---|
| `Title` | Texto | Nombre de la línea |
| `Tajo` | Texto | Tajo al que pertenece |
| `Estado` | Choice | Estado base (solo se usa si la línea **no tiene bombas**) |
| `DiametroPulgadas` | Número | Diámetro |
| `LongitudM` | Número | Longitud en metros |
| `CaudalM3h` | Número | Caudal |
| `Material` | Texto | Material |
| `Disponible` | Booleano | — |
| `Geometria` | Nota | GeoJSON de la polilínea |
| `FechaActualizacion` | Fecha | — |

### El estado de la línea NO se guarda

Se **deriva** de sus bombas con `SPApi.estadoLineaDesdeBombas()`:

```javascript
1. ¿Alguna bomba Down?          → línea Down
2. ¿Alguna Standby?             → línea Standby
3. ¿Todas Operativas?           → línea Operativo
4. ¿Alguna sin estado?          → línea "En proceso"
5. ¿Sin bombas asociadas?       → se respeta BomLineas.Estado (respaldo)
```

Guardar el estado de la línea obligaría a sincronizarlo cada vez que cambia una
bomba. Derivarlo garantiza que nunca contradiga el color de sus bombas.

### La Puente: modelo oficial (KMZ 6.1)

Las filas de prueba `PUENTE-E140-1/2/3` quedaron fuera del modelo activo. Las
oficiales son **dos líneas × tres niveles**, cada nivel con su propia geometría
en `BomLineas`:

| Tramo en `BomLineas` | Nivel | Bomba |
|---|---|---|
| `L1 - LA PUENTE - SUMIDERO` | −180 N | `5000266` |
| `L1 - LA PUENTE (-90)` | −90 N | `5000139` |
| `L1 - LA PUENTE (+20)` | +20 N | `5000119` |
| `L2 - LA PUENTE - SUMIDERO` | −180 N | `5000154` |
| `L2 - LA PUENTE (-90)` | −90 N | `5000117` |
| `L2 - LA PUENTE (+20)` | +20 N | `5000109` |

Flujo: **La Puente → Embalse 140**, de −180 N hacia +20 N.

> **Las bombas NO coinciden con las del KMZ.** El KMZ 6.1 rotula los puntos con
> la línea equivocada (asigna las de `L2` a `L1` y viceversa). La tabla de arriba
> es la corregida por operación el 2026-12-10. Los **nombres de los tramos sí se
> conservan** porque son la clave de `BomLineas` y renombrarlos rompería el
> vínculo con los registros históricos.

> **5000139:** el KMZ trae el punto como «129 - L2 (-90)». El equipo correcto es
> `5000139`.

**El nivel se llama «SUMIDERO» en el nombre del tramo, pero su cota es −180 N.**
Se declara así para que el eje del diagrama ordene de fondo hacia arriba. Si se
dejara el texto, `nivelOrden()` lo mandaría al final del eje.

### Regenerar el payload desde el KMZ

```powershell
python tools\kmz61-a-payload.py
```

Produce `tools/kmz61-payload.json` con las **22 filas** (6 de La Puente + 16 de
EWP con la geometría corregida) y las **6 bombas**. Se copia a `data/` para
poder cargarlo desde la página autenticada, porque `tools/` no se publica en
SharePoint.

---

## 6.1 `BomCod` — catálogo de motivos

Fuente **oficial** de los códigos de motivo de **Down** y **Standby**. Agregar,
editar, desactivar o reordenar un código se hace **en SharePoint** o desde la
pestaña **Códigos Down y Standby** del panel de administración, sin tocar ni
publicar la aplicación.

URL: `https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia/Lists/BomCod`

> **Estado: CREADA y POBLADA el 2026-12-10 (v15.95).** 29 filas verificadas.
> La lista no existía: se creó por REST y se cargaron los códigos del documento
> oficial. Antes de eso los formularios usaban el respaldo de `config.js`.

| Nombre interno | Tipo | Uso |
|---|---|---|
| `Title` | Texto, obligatorio y único | El **código**. Se muestra como «Código» |
| `Descripcion` | Texto, obligatorio | Descripción legible del motivo |
| `Tipo` | Elección: `Down` \| `Standby` \| `Operativa` \| `Fuera de operacion` \| `Ambos` | A qué estado aplica |
| `Activo` | Sí/No (predeterminado **Sí**) | Si puede elegirse en registros nuevos |
| `Orden` | Número, opcional | Orden de presentación |

### Reglas

| Regla | Por qué |
|---|---|
| El código es **texto** | `004`, `029`, `033`, `037`, `039` conservan el cero inicial |
| Un código para los dos estados va en **una fila** con `Tipo = Ambos` | Evita duplicados y descripciones divergentes |
| El código se guarda en `COD_STANDBY` / `COD_DOWN` / `MOTIVO_STANDBY` / `MOTIVO_DOWN` | **Nunca** el `Id` de la fila ni la descripción |
| Retirar = `Activo = No` | Sigue disponible para interpretar registros históricos |
| Un código inexistente se muestra como «Descripción no disponible» | No se borra ni se reemplaza automáticamente |
| `Operativa` y `Fuera de operacion` **no** son motivos de parada | Existen en el catálogo pero no se ofrecen en los desplegables de Down ni Standby |

> **Sobre `Operativa` y `Fuera de operacion`:** hasta v15.94
> `tipoCodigoNormalizado()` mandaba cualquier valor desconocido a `ambos`. Al
> añadir esos dos tipos, los 3 códigos nuevos (`8001`, `9001`, `9002`) se habrían
> ofrecido como motivo válido en ambos formularios. Ahora se reconocen como tipos
> propios y `codigosSeleccionables()` los excluye con `tipoEsMotivoDeParada()`.

### Catálogo inicial (29 códigos)

Origen: «Estados operacionales y códigos de reporte — Definiciones del Gobierno
del TUM (PRO-TE-059, v.5, p. 3)».

**Down — 11:** `6101` `6102` `6103` `6034` `941` `2030` `6105` `6106` `903` `004` `6109`

**Standby — 15:** `029` `033` `037` `039` `2029` `7002` `7003` `7004` `7006` `7007` `7008` `7009` `7010` `7011` `7012`

**Operativa — 1:** `8001`

**Fuera de operación — 2:** `9001` `9002`

> Los códigos de OPERATIVA y FUERA DE OPERACIÓN **sí están en la lista** (se
> administran como cualquier otro), pero **no se ofrecen** en los desplegables de
> Down ni de Standby: `codigosSeleccionables()` los excluye con
> `tipoEsMotivoDeParada()`. «Operativo» no lleva motivo de parada, y «Fuera de
> operación» es un estado administrativo, no una causa.

### Lectura central

`SPApi.getCatalogoCodigos()` — paginada, con caché compartida y persistida en
`localStorage` para funcionar sin conexión. Funciones relacionadas:

| Función | Devuelve |
|---|---|
| `getCatalogoCodigos(forzar)` | Caché completa `{ mapa, lista, cargado, origen }` |
| `codigosSeleccionables(estado)` | Solo activos del tipo pedido + `Ambos` |
| `codigoEnCatalogo(codigo)` | El código aunque esté inactivo (para editar histórico) |
| `descripcionMotivo(codigo)` | Descripción, con respaldo de lectura si no cargó |
| `estadoCatalogoCodigos()` | `{ cargado, origen, cuando, total, respaldo }` |
| `invalidarCatalogoCodigos()` | Marca obsoleto sin vaciar (no pierde la selección) |
| `codigosRespaldo(estado)` | Tabla de `CONFIG` **ya filtrada** por estado |

### Respaldo mientras `BomCod` no existe

`CONFIG.historico.codigosMotivo` es solo un **respaldo de lectura**. Como no son
filas, la clasificación por estado se declara aparte en
`CONFIG.historico.codigosPorTipo`:

```javascript
codigosPorTipo: {
    down:    ["6101", "6102", ...],   // 11
    standby: ["029", "033", ...],     // 15
    ambos:   []
}
```

`SPApi.codigosSeleccionables(estado)` devuelve el catálogo de `BomCod` cuando
está cargado y, si no, el respaldo **ya separado**. `codigosParaEstado()` en
`registro-diario.js` filtra igual por su cuenta por si la capa REST no estuviera
disponible.

| Situación | `cargado` | `respaldo` | Desplegables |
|---|---|---|---|
| `BomCod` existe y respondió | `true` | `false` | Códigos de SharePoint |
| `BomCod` no existe / sin red, con `CONFIG` | `false` | `true` | Respaldo separado por estado |
| Sin catálogo ni `CONFIG` | `false` | `false` | Vacíos + aviso |

> **Regla:** nunca se ofrece la tabla de `codigosMotivo` sin filtrar. Volcarla
> completa metía los códigos de Down en el desplegable de Standby y al revés.
> Una configuración sin `codigosPorTipo` (copia antigua) sí ofrece todo, que es
> el comportamiento previo, para no dejar el formulario sin opciones.


### Actualización en vivo

`BomCod` entra en la compuerta de 10 s junto a `BomRegistrosForm`,
`BomEstaciones` y `BomBitacoraEstados`. Cuando cambia su sello, se relee el
catálogo y se repueblan los desplegables abiertos **sin recargar la página ni
perder lo digitado**. Si el motivo elegido dejó de ser válido, se conserva
visible marcado como `(inactivo)` y se avisa.

---

## 7. Permisos: `BomUsers`, `BomRoles`, `BomConfig`

Sistema de roles propio, porque SharePoint no distingue «Técnico que captura» de
«Técnico que corrige».

### `BomRoles`

| Columna | Contenido |
|---|---|
| `Title` | Nombre del rol |
| Permisos booleanos | `PuedeCapturar`, `PuedeEditarExistentes`, `EscrituraGlobal`, `EsAdministrador` |

### `BomUsers`

| Columna | Contenido |
|---|---|
| `Title` | Nombre visible |
| `LoginName` | Cuenta corporativa |
| `Rol` | Referencia a `BomRoles` |

### `BomConfig`

Pares clave/valor de configuración en caliente.

### Reglas de seguridad

> **SharePoint es la autoridad real. JavaScript solo adapta la UX.**

El frontend puede ocultar o deshabilitar botones, pero quien impide una escritura es
SharePoint. Un usuario que manipule el DOM no obtiene permisos.

Aun así, el cliente **revalida** al sincronizar: si vas offline con un borrador y al
volver tu rol ya no permite editar, el ítem se descarta con aviso explícito.

### Vigilancia en caliente

Cada 10 s se compara el sello de `BomUsers`, `BomRoles` y `BomConfig`. Si cambió, se
relee; si además cambió **tu** firma de permisos, se recarga la UI en caliente. Si
cambió el rol de **otra** persona, tu sesión no se toca.

---

## 8. Biblioteca `SistemaBombeo`

Documentos: planos, manuales, procedimientos, inspecciones, seguridad.

### Metadatos previstos

```
Código de equipo · Equipo · Sistema · Tipo de documento
Disciplina · Año · Estado · Revisión
Responsable · Fecha de vigencia
```

> Estos metadatos deben existir en SharePoint. **No** se simulan con JavaScript: si
> no están en la lista, no están.

### Rendimiento

El explorador documental **no** recorre la biblioteca al abrir. Carga bajo demanda:

| Técnica | Uso |
|---|---|
| `$select` | Solo las columnas que se van a pintar |
| `$filter` | Filtrado en servidor |
| Paginación | `$top` + `__next` |
| Carga por carpeta | Se pide el árbol al expandir, no al cargar |
| Caché en memoria | Se conserva mientras dure la sesión |

Recorrer recursivamente 7 carpetas con cientos de archivos dispararía cientos de
peticiones y SharePoint respondería `429`.

---

## 9. Reglas de resolución entre listas

### Estado vigente de una bomba

`getEstadoVigentePorBomba()` fusiona dos fuentes. La regla es una sola:

> **Gana el enviado más tarde en tiempo real.**

| Fuente | Timestamp usado | Por qué ese |
|---|---|---|
| `BomRegistrosForm` | `Created` | `FECHA_CAPTUTA` es el día operativo, no el instante del envío |
| `BomBitacoraEstados` | `FECHA_HORA` | Es el instante real del evento |

```javascript
if (instanteNuevo > instantePrevio) gana el nuevo;
```

### Por qué NO se compara la fecha operativa primero

Comparar la fecha operativa antes que el instante hacía que un evento de bitácora de
hoy tapara un cierre de horas **enviado después**, porque `FECHA_CAPTUTA` guarda el
día operativo a medianoche y siempre «parece» anterior.

### Por qué se usa `Created` y no `Modified`

Corregir administrativamente las horas de un cierre previo **no debe** pisar el
estado en vivo de hoy. `Created` no cambia al editar; `Modified` sí.

### Estado por fecha histórica

Cuando el usuario filtra una fecha pasada, se usa
`resolverEstadoBombaEnFecha(codigo, fechaISO, turno)` con esta regla diferenciada:

| Fuente | Filtro |
|---|---|
| `BomBitacoraEstados` | **24 h operativas**, sin filtrar por turno |
| `BomRegistrosForm` | **Estricto por turno**, si se pasa `turno` |

Se ordenan cronológicamente y gana el último. Si no hay ninguno: `No reportado`
(gris `#f8fafc`), nunca «Pendiente» ni «En vivo».

---

## 10. Errores que ya ocurrieron

Documentados para que nadie los repita.

| Síntoma | Causa | Corrección |
|---|---|---|
| «Tu cuenta no está registrada» sin Wi-Fi | `catch(() => [])` convertía un fallo de red en «0 usuarios» | Los lectores propagan el error con su tipo; solo `200 OK` con 0 filas significa «no existe» |
| Cada cambio se veía dos veces en el historial | Se fusionaban cierres de `BomRegistrosForm` con la bitácora | El historial es **solo** `BomBitacoraEstados` |
| Un cambio desde «Horas operativas» no llegaba a la bitácora | `reflejarRegistroGuardado()` escribía el estado antes de evaluar el delta | Ese mapa no se toca; solo lo actualiza `guardarEventoEstado()` |
| Un evento con `Id` menor se perdía | Deduplicación por `Id > ultimoId` | `Set` de `Id` vistos: el orden de indexación deja de importar |
| El refresco se congelaba | `gate.enCurso` no se liberaba si algo fallaba | Liberación en `finally` |
| Al volver a `Operativo` se rompía la alerta | Formatear la causa de un `Operativo` lanzaba excepción con `motivo` nulo | Se valida `motivo != null`; el aviso va en `try/catch` |
| La tablet pedía credenciales a Entra ID | `credentials: "include"` en peticiones ajenas | `credentials: "same-origin"` |
| Datos viejos tras una escritura | El Service Worker servía GET cacheados | `no-store` + `_ts=` + `Cache-Control: no-cache` |
| Los acentos se veían «EnergÃa» | `.aspx` guardado sin BOM | UTF-8 con BOM obligatorio |

---

## Ver también

- [ARQUITECTURA.md](ARQUITECTURA.md) — capas y flujo de datos
- [CAPTURA-DIARIA.md](CAPTURA-DIARIA.md) — los tres modos en detalle
