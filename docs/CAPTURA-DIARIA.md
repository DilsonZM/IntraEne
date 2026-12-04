# Captura diaria de bombeo

Detalle de los tres modos de `Registro-Diario.aspx`, el día operativo, la cola
offline y las alertas en vivo.

---

## Índice

1. [Los tres modos](#1-los-tres-modos)
2. [Día operativo: 06:00 → 05:59](#2-día-operativo-0600--0559)
3. [Modo `horas` — Horas operativas](#3-modo-horas--horas-operativas)
4. [Modo `estado` — Reportar estado](#4-modo-estado--reportar-estado)
5. [Modo `matriz` — Reporte Base Monitoreo](#5-modo-matriz--reporte-base-monitoreo)
6. [El puente: de horas a bitácora](#6-el-puente-de-horas-a-bitácora)
7. [Cola offline](#7-cola-offline)
8. [Alertas en vivo](#8-alertas-en-vivo)
9. [Resolución de estado por fecha](#9-resolución-de-estado-por-fecha)
10. [Permisos en la captura](#10-permisos-en-la-captura)

---

## 1. Los tres modos

Se eligen por URL. El modo se resuelve **antes del primer pintado**, con un script
inline en el `<head>` que deja una clase en `<html>`, así no hay salto de layout.

| URL | Modo | Propósito |
|---|---|---|
| `?modo=horas` | Horas operativas | Cierre de turno con horas |
| `?modo=estado` | Reportar estado | Cambio de estado sin horas |
| `?modo=matriz` | Reporte Base Monitoreo | Panorámica en vivo de todos los tajos |

Cambiar de modo es **en caliente**: sin recargar, conservando tajo, zoom y pan.

### Cómo se entra

- **Desde el QR de campo** → `Acceso-Bombeo.aspx` → tres tarjetas
- **Desde el menú lateral** de la propia página → `data-rd-nav-modo`
- **Por URL directa** → compartida o guardada

---

## 2. Día operativo: 06:00 → 05:59

La operación no cierra a medianoche. Un turno `Nocturno` empieza a las 18:00 y
termina a las 05:59 del día calendario siguiente.

Si se agrupara por día calendario, un reporte de las **02:15 del 03/12** caería en
un día operativo distinto del turno al que pertenece y el `Nocturno` del 02/12
aparecería incompleto.

### La fórmula

```javascript
function fechaOperativaISO(valorFecha) {
    // 1. Convertir a hora de Bogotá (UTC-5, sin DST)
    // 2. Restar 6 horas
    // 3. Extraer YYYY-MM-DD
}
```

Equivalentemente:

```
fechaOperativa(t) = fecha_calendario_Bogotá(t) - 6 horas
```

| Instante (Bogotá) | Día operativo |
|---|---|
| 2026-12-03 05:59 | 2026-12-02 |
| 2026-12-03 06:00 | 2026-12-03 |
| 2026-12-03 23:59 | 2026-12-03 |
| 2026-12-04 02:15 | 2026-12-03 |

Cubre exactamente un `Diurno` (06:00–17:59) más un `Nocturno` (18:00–05:59).

### La ventana UTC equivalente

```javascript
function ventanaOperativa(fechaISO) {
    // 06:00 en Bogotá  = 11:00 UTC del mismo día
    // 05:59:59 del día siguiente en Bogotá = 10:59:59.999 UTC
    return {
        desde: `${D}T11:00:00.000Z`,
        hasta: `${D+1}T10:59:59.999Z`
    };
}
```

Se usa tanto para el `$filter` REST como para validar cada fila en cliente.

### Helpers relacionados

| Función | Devuelve |
|---|---|
| `fechaOperativaISO(valor)` | Día operativo de un timestamp |
| `hoyOperativoISO()` | Día operativo en curso |
| `esFechaHistorica(fecha)` | `true` si es anterior al día operativo en curso |
| `ventanaOperativa(fechaISO)` | `{ desde, hasta, inicioMs, finMs }` |

> `esFechaHistorica()` compara por **día operativo**, no por calendario. Consultar
> «ayer» a las 03:00 sigue siendo el día en curso, no un corte histórico.

---

## 3. Modo `horas` — Horas operativas

El cierre de turno. Es el modo que alimenta `BomRegistrosForm`.

### Qué captura

| Campo | Regla |
|---|---|
| Estado | `Operativo` \| `Standby` \| `Down` (obligatorio) |
| Horas de operación | 0–12 |
| Horas de standby | 0–12 |
| Horas de down | 0–12 |
| Código de standby | **Obligatorio** si `horasStandby > 0` |
| Código de down | **Obligatorio** si `horasDown > 0` |
| Observaciones | Libre |

### Validación

```
HORAS_OPERACION + HORAS_STANDBY + HORAS_DOWN = 12 exactamente
```

Si la suma no cuadra, el envío se bloquea y se marca el campo de total.
Si una categoría queda en 0, su código se envía vacío (no se arrastra un motivo
anterior).

### Flujo de guardado

```
1. validar()                    → errores de campo, suma, motivos
2. pintarErrores()              → si hay errores, no se envía
3. pedirConfirmacionHoras()     → diálogo con resumen
4. decidirPuenteEstadoHoras()   → ¿hubo cambio real de estado?
5. POST (nuevo) o MERGE (existente) en BomRegistrosForm
6. reflejarRegistroGuardado()   → memoria y repintado
7. Si hubo cambio real Y día en curso → puente (ver §6)
8. avisarOtrasPestanas()
9. Toast de confirmación
```

### Alta vs. corrección

| Situación | Operación |
|---|---|
| No existe fila para esa bomba+turno | `POST` (con verificación previa anti-duplicado) |
| Ya existe fila (misma bomba+turno+fecha) | `MERGE` conservando `ID_ENVIO` e `ID_REGISTRO` |

Antes de insertar se comprueba una vez más que no exista, por si otra pestaña la
creó. La comprobación es **por turno**: un `Diurno` confirmado no impide crear el
`Nocturno`.

### El indicador «X de Y BOMBAS REPORTADAS»

Solo cuenta si existe fila en `BomRegistrosForm` para esa **fecha + turno**. Un
mero reporte de estado **no** cuenta como turno capturado: si contara, el contador
diría «9 de 9» con los turnos sin cerrar.

### Fecha histórica

Si el usuario edita un día pasado:

- Se guarda **solo** en `BomRegistrosForm`.
- **Nunca** se escribe en `BomBitacoraEstados`.
- **Nunca** se altera `BomEstaciones`.

El estado vigente de hoy no se toca, porque editar el pasado no cambia el presente.

---

## 4. Modo `estado` — Reportar estado

Reporte puntual, sin horas. Escribe directamente en `BomBitacoraEstados`.

### Qué captura

| Campo | Regla |
|---|---|
| Estado | Obligatorio |
| Motivo | **Obligatorio** si es `Standby` o `Down` |
| Observaciones | Libre |

### Flujo

```
1. Modal compacto (sin horas, sin turno)
2. guardarEventoEstado(evento)
   ├─ Reflejo optimista en memoria (color y hora cambian ya)
   ├─ POST en BomBitacoraEstados
   ├─ marcarIdPropio(res.ID)          → esta tablet no se auto-alerta
   ├─ avisarOtrasPestanas()
   └─ Toast de confirmación
```

### Por qué funciona siempre

Este modo **no pasa** por `reflejarRegistroGuardado()`, así que no hay riesgo de
que se pise el estado vigente antes de comparar. Es la ruta limpia.

---

## 5. Modo `matriz` — Reporte Base Monitoreo

No captura: **monitorea**. Muestra todos los tajos en una pantalla.

### Estructura de cada tarjeta de tajo

```
┌─ Cabecera: nombre del tajo + mini-conteo «6 · 2 · 1»
├─ Columnas: una por línea, encabezado teñido por estado DERIVADO
└─ Celdas: bombas apiladas, solo los 3 últimos dígitos
```

### Los tres subpaneles

| Zona | Contenido |
|---|---|
| Filtros | Tajo, fecha, turno, chips de estado |
| Matriz | Tarjetas de tajo con celdas por línea |
| Historial | Feed de cambios de estado (solo `BomBitacoraEstados`) |

### El historial es exclusivo de la bitácora

Se renderizan **única y exclusivamente** filas de `BomBitacoraEstados`. Intentar
fusionar los cierres de `BomRegistrosForm` producía dos problemas:

1. Un cierre rutinario `Operativo → Operativo` aparecía como si fuera un evento.
2. Un cambio real hecho desde «Horas operativas» se veía **dos veces**: la fila de
   la bitácora y su «Cierre …».

### Refresco en vivo

| Mecanismo | Cadencia | Qué hace |
|---|---|---|
| Compuerta de sello | 10 s | Pide solo el sello de 3 listas (~450 bytes) |
| `BroadcastChannel` | Inmediato | Otra pestaña escribió |
| `storage` event | Inmediato | Respaldo del anterior |
| `visibilitychange` | Al volver | La pestaña estuvo oculta |
| Botón refrescar | Manual | Fuerza relectura |

### Cola de re-ejecución

Si llega una señal mientras hay una lectura en vuelo, **no se descarta**:

```javascript
if (refrescoEnVuelo) {
    refrescoPendiente = true;
    return refrescoEnVuelo;
}
```

Al terminar, si `refrescoPendiente` está activo, se relanza tras **300 ms** (tiempo
para que SharePoint indexe dos escrituras simultáneas).

### Detección de eventos nuevos

Por **`Set` de `Id`**, no por umbral:

```javascript
var idsVistosBitacora = new Set();
```

Con `Id > ultimoId` dos escrituras simultáneas se pisaban: si SharePoint indexaba
primero el `72` y luego el `71`, el `71` quedaba saltado para siempre. El `Set`
recuerda los `Id` uno por uno, así que el orden de indexación deja de importar.

### Fecha histórica en la matriz

Al filtrar una fecha pasada:

- Se consulta con la ventana operativa de 24 h.
- Las bombas sin reporte quedan en gris `#f8fafc` con «No reportado».
- **Cero** «En vivo» en fechas pasadas; solo la hora del evento.
- La madrugada se muestra como `04/12 · 2:15 a. m.`.

---

## 6. El puente: de horas a bitácora

Un cambio de estado hecho desde «Horas operativas» debe quedar registrado en la
bitácora como cualquier otro. Pero **solo si el cambio es real**.

### La regla

```javascript
huboCambio = (estadoNuevo !== estadoVigente)
          || (estadoNuevo !== "Operativo" && motivoNuevo !== motivoVigente);

puente = huboCambio && !esFechaHistorica(fechaOperativa);
```

Dos condiciones, ambas obligatorias:

1. **Cambio real** de estado o de causa.
2. **Día operativo en curso** (no histórico).

### Los tres casos

| Caso | Situación | Qué se escribe |
|---|---|---|
| **A** | Sin cambio de estado ni causa (incluye corregir horas) | Solo `BomRegistrosForm` |
| **B** | Con cambio real, día en curso | `BomRegistrosForm` + 1 fila en bitácora + `MERGE` en `BomEstaciones` |
| **C** | Sin red, con cambio real, día en curso | Todo encolado con `claveEvento` para consolidar |

### Verificación de los tres casos

| Prueba | Resultado esperado |
|---|---|
| Guardar horas sin cambiar estado | Registro guardado, **0** filas nuevas en bitácora |
| Cambiar a `Down` con causa | Registro guardado, **1** fila nueva, matriz y historial actualizados |
| Editar solo las horas (sigue `Down`) | Registro actualizado, **0** filas nuevas |
| Cambiar `Down → Operativo` | Registro actualizado, **1** fila nueva con la transición |
| Editar fecha pasada | Bitácora y estado vivo **intactos** |

### Deduplicación offline

`claveEvento = "BT-H|<bomba>|<díaOperativo>|<turno>"`

Si el técnico edita dos veces sin señal, la segunda edición **reemplaza** a la
primera en la cola. No se envían eventos repetidos al sincronizar.

### Orden de las operaciones

```
POST BomBitacoraEstados  →  MERGE BomEstaciones  →  avisarOtrasPestanas()
```

El aviso va al final. Si se emitiera antes, la otra tablet releería con el `MERGE`
a medio aplicar y se quedaría pintando el color anterior.

---

## 7. Cola offline

`localStorage` bajo `rd_cola_offline_v1`.

### Clave de cada ítem

```
tajo|fecha|bomba          ← cola de horas
BT-H|bomba|día|turno      ← cola de estados (con claveEvento)
```

### Reglas

| Regla | Motivo |
|---|---|
| Corregir sin conexión **sobrescribe** la misma entrada | Nunca se duplica |
| Solo se retira tras `200`/`201` del servidor | Nunca se marca «guardado» sin confirmación |
| Ante `401`/`403` **no se borra nada** | El trabajo del técnico no se pierde |
| Antes de subir se pide digest nuevo | Los tokens caducan; reutilizarlos da 403 en cadena |

### Insignia «⏳ En cola»

La celda muestra el badge mientras el ítem esté en la cola. El estado es
**optimista**: el técnico ve su trabajo reflejado de inmediato.

### Sincronización

Al recuperar la conexión:

```
1. revalidarTrasReconectar()      → espera 2.5 s de estabilización
2. sesionViva()                   → comprueba que la sesión siga válida
3. Reaplica permisos en caliente
4. sincronizarCola()              → envía en orden cronológico
```

---

## 8. Alertas en vivo

En modo matriz, cada evento nuevo de otra tablet dispara:

- Un **sonido** sintetizado con Web Audio API (sin archivos).
- Una **tarjeta flotante** estilo SweetAlert, arriba a la derecha.

### Sonido

| Evento | Tono | Duración |
|---|---|---|
| `Down` | `880 Hz → 659 Hz` | ~350 ms |
| `Standby` / `Operativo` | `587 Hz → 784 Hz` | ~240 ms |

Se suman dos formas de onda (`triangle` 0.75 + `sine` 0.35) con ganancia `0.45`:
el seno puro resultaba chillón en tablet.

**Un solo sonido por refresco**, aunque lleguen N eventos.

### Agrupación anti-ráfaga

| Eventos nuevos | Visualización |
|---|---|
| 1 | Tarjeta detallada de esa bomba |
| > 1 | **1 tarjeta consolidada** con severidad máxima, conteo total y desglose `Down / Standby / Operativo` |

Nunca N pitidos superpuestos ni N tarjetas apiladas.

### Anti-spam

| Regla | Implementación |
|---|---|
| Abrir la vista no alerta | La primera lectura solo memoriza el `Id` más alto |
| Cada `Id` avisa una vez | `Set` de `Id` procesados |
| No auto-alertarse | `idsPropiosPestana` (Set en memoria, nunca en localStorage) |
| Se puede silenciar | `rd_matriz_sonido_v1 = '0'` |
| Se pueden desactivar tarjetas | `rd_matriz_alertas_v1 = '0'` |

### Desbloqueo de audio en tablets

Los navegadores móviles suspenden el audio hasta un gesto real. Se registran
listeners en `pointerdown`, `touchstart` y `keydown` con
`{ capture: true, passive: true }` que crean y reanudan `window._rdAudioCtx` y
reproducen un buffer silencioso de 1 muestra.

Al activar el interruptor **Sonido** en Ajustes se reproduce un timbre de prueba
inmediato: es la única forma de comprobar en la tablet que el volumen no está en
cero antes de confiar en la alerta de verdad.

---

## 9. Resolución de estado por fecha

`resolverEstadoBombaEnFecha(codigo, fechaISO, turno = null)` es la función única
que usan las tres vistas.

### Regla diferenciada por tipo de reporte

| Fuente | Filtro |
|---|---|
| `BomBitacoraEstados` (solo estado) | **24 h operativas completas**, sin importar el turno |
| `BomRegistrosForm` (horas) | **Estricto por turno** si se pasa `turno` |

Razón: un reporte de estado declara «la bomba está así ahora», y eso vale para todo
el día operativo. Un cierre de horas pertenece a **un turno concreto**: un `Diurno`
no se filtra hacia `Nocturno`.

### Resolución combinada

```
1. Unir bitácora (24 h) + formulario (turno)
2. Ordenar cronológicamente por timestamp real
3. Tomar el último estado registrado + su motivo + su hora
```

### Estados posibles

| Situación | Resultado |
|---|---|
| Hay registros | Último estado con su color y hora |
| Sin registros, fecha pasada | `No reportado` gris `#f8fafc` |
| Sin registros, fecha en curso | Sin estado |

### Prohibiciones en fecha pasada

- **Nunca** el texto «En vivo».
- **Nunca** «Pendiente»: se dice «No reportado».
- Solo la hora del evento, o `Turno · hora` si vino de `BomRegistrosForm`.

---

## 10. Permisos en la captura

| Permiso | Efecto en la UI |
|---|---|
| `PuedeCapturar` | Puede abrir el modal y guardar registros nuevos |
| `PuedeEditarExistentes` | El modal abre editable si ya existe fila |
| `EscrituraGlobal` | Puede editar cualquier registro, de cualquier fecha |
| `EsAdministrador` | Acceso al panel de administración |

### Bloqueo sin red

El bloqueo por `PuedeEditarExistentes` se decide con `estado.registros` (caché
local), no con una lectura en vivo. Así **resiste sin red**: apagar el Wi-Fi no es
una forma de saltarse la restricción.

### Revalidación al sincronizar

Al subir un ítem de la cola se consulta con `GET` fresco si ya existe la fila. Si
existe y el rol actual no puede editar, el ítem **se descarta con aviso explícito**
y SharePoint no se toca.

---

## Ver también

- [ARQUITECTURA.md](ARQUITECTURA.md) — capas y flujo de datos
- [MODELO-DE-DATOS.md](MODELO-DE-DATOS.md) — columnas y contratos
- [PUBLICACION.md](PUBLICACION.md) — cómo se publica
