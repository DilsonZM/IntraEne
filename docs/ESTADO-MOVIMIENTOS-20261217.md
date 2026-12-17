# Estado de las operaciones de prueba y de la reserva de 5000230

Fecha de cierre: 2026-12-17
Publicacion: v16.58 (SharePoint `colmnm365superintendenciaenergia`)

---

## 1. Operaciones de prueba (cerradas)

Ambas operaciones eran **datos de prueba** introducidos por el usuario, no
movimientos operativos autorizados. Se cerraron sin completar ningun
reemplazo.

### MOV-20261217151954-3959

| Campo | Valor |
|---|---|
| Id numerico (SharePoint) | `1` |
| Title / clave del movimiento | `MOV-20261217151954-3959` |
| TipoOperacion | Reemplazo |
| BombaRetirada / BombaInstalada | 5000299 / 5000230 |
| Resultado | `Fallido` |
| CorreoEstado | `No` |

`DetalleResultado`:

> Prueba cancelada: la reserva de 5000230 se libero (Version vacia) y no se
> alcanzo a escribir ninguna posicion ni asignacion. | Resultado anterior:
> No se puede actualizar un item sin Id.

Intentos conservados (append-only, **no se borro ninguno**):

| Id | Accion | Resultado | Detalle |
|---|---|---|---|
| 1 | PLANIFICAR | OK | plan con `estadoPosicion: en proceso` |
| 2 | FALLO | PARCIAL | `No se puede actualizar un item sin Id.` |
| 5 | **RECUPERAR** | **OK** | registro de la recuperacion |

### MOV-20261217162615-8618

| Campo | Valor |
|---|---|
| Id numerico (SharePoint) | `2` |
| Title | `MOV-20261217162615-8618` |
| TipoOperacion | Reemplazo |
| BombaRetirada / BombaInstalada | 5000299 / 5000230 |
| Resultado | `Fallido` |
| CorreoEstado | `No` |

`DetalleResultado`:

> Prueba cancelada: fallida por conflicto con la reserva de
> MOV-20261217151954-3959. Reserva liberada; no se escribio nada. |
> Resultado anterior: Recurso BOM:5000230 reservado por otra operacion
> (MOV-20261217151954-3959).

Intentos conservados:

| Id | Accion | Resultado | Detalle |
|---|---|---|---|
| 3 | PLANIFICAR | OK | plan con `estadoPosicion: disponible` |
| 4 | RECHAZAR | RECHAZADO | conflicto de reserva con la operacion anterior |
| 6 | **RECUPERAR** | **OK** | registro de la recuperacion |

---

## 2. Reserva de la bomba 5000230

Fila `BomAsignacionesBombas` **Id 33** (Title `5000230`):

| Campo | Antes | Ahora |
|---|---|---|
| `Version` | `RESERVA\|MOV-20261217151954-3959` | *(vacio)* |
| `PosicionClave` | *(vacio)* | *(vacio)* |
| `MovimientoVigenteId` | *(vacio)* | *(vacio)* |
| `DestinoTipo` | *(vacio)* | *(vacio)* |

Liberacion hecha con `MERGE` + `IF-MATCH: "1"` (ETag leido antes de
escribir) -> HTTP **204**. Verificado por relectura posterior.

**5000230 ya no queda bloqueada por estas pruebas.**

---

## 3. Lo que NO se toco

- `BomEstaciones` Id 18 (`POS-18`, bomba 5000299): sin cambios.
  `BombaInstalada = 5000299`, `Estado = down`, `ReservaOperacionId` vacio.
- Estados operativos de ninguna bomba.
- Auditoria existente: **no se borro ningun intento**.
- No se envio ningun correo (`BomAlertasEnviadas`: 35 filas, 0 con clave
  `MOV-`).
- No se completo ningun reemplazo.

---

## 4. Causa del fallo «No se puede actualizar un item sin Id»

`getAsignacion()` pedia el `$select` **sin `Id`**. SharePoint solo devuelve
el identificador si se pide explicitamente (verificado en vivo:
`$select=Title,Bomba` -> sin `Id`). `f.Id` quedaba `undefined` y
`actualizarItem` fallaba.

El texto `MOV-20261217151954-3959` es el **Title** del movimiento, no el
Id numerico del elemento (que es `1`).

Arreglo aplicado: helper `idDe(fila)` que normaliza `Id`/`ID` y devuelve 0
si no vino; todas las lecturas piden `Id`; `actualizarItem` informa el
nombre de la lista; `crearMovimiento` se detiene con codigo `SIN_ID`.

Ver detalle completo en `docs/DIAGNOSTICO-MOV-20261217151954-3959.md`.

---

## 5. Caracteres danados y etiquetas visibles (punto 1)

**Causa**: los bytes `?` (0x3F) estaban escritos **en el archivo fuente**,
no eran U+FFFD ni un problema de decodificacion. SharePoint sirve los `.js`
sin cabecera `charset`, asi que sin BOM los acentos se ven como `?`; con
BOM en el archivo fuente se muestran bien.

Reparado:

| Donde | Antes | Ahora |
|---|---|---|
| Etiqueta de ubicacion | `En taller o almac?n (maestro)` | `En taller o almac\u00e9n` |
| Etiqueta de ubicacion | `Ubicaci?n sin verificar` | `Ubicaci\u00f3n sin verificar` |
| Tarjeta de la entrante | `Codigo` / `Ubicacion` / `Posicion` | `C\u00f3digo` / `Ubicaci\u00f3n` / `Posici\u00f3n` |
| Aviso de la entrante | `Asignacion por verificar` | `Asignaci\u00f3n por verificar` |
| Selector de destino | `\u00bfDonde queda la retirada?` | `\u00bfD\u00f3nde queda la retirada?` |
| Aviso de reserva | `Actualizar comprobacion` / `desde aqui` | `Actualizar comprobaci\u00f3n` / `desde aqu\u00ed` |
| Separador | `Posicion vacante ? sin bomba instalada ? ` | `Posici\u00f3n vacante \u00b7 sin bomba instalada \u00b7 ` |

**Etiquetas visibles eliminadas**: `Maestro: ` y `(maestro)`. La fuente del
dato se conserva internamente en `fuente` (`local` / `maestro`) y en
`ubicacionMaestro`, para auditoria.

**No se tocaron** los valores de dominio ya persistidos en SharePoint:
`Almacen`, `Sin asignacion`, `Otra linea o posicion`, `Taller`,
`Ubicacion pendiente de confirmar`, `PosicionClave`, `PosicionOrigenClave`,
`PosicionDestinoClave`, `DestinoTipo` y los nombres de columna de
`BomEstaciones`/`BomAsignacionesBombas`.

Regla permanente aplicada: **todos los `.js` se guardan con BOM**.

---

## 6. Punto 3: prevencion de reservas

Nueva funcion `SPApi.montajeRepo.consultarReserva(bomba)`: consulta **solo
lectura** de la reserva vigente (`RESERVA|<operacionId>`).

- **Al seleccionar la entrante** el panel consulta la reserva y muestra el
  aviso de inmediato, con boton «Actualizar comprobacion».
- **Antes de guardar** el nucleo vuelve a comprobarla en `ejecutar()`,
  **antes** de crear la cabecera del movimiento.
- Si la reserva es **ajena** se aborta con codigo `RESERVA_BLOQUEANTE`:
  no se crea cabecera, no se registra intento y **la reserva ajena no se
  libera**.
- Si la reserva apunta a una operacion ya cerrada se informa como
  **reserva colgada**, sin liberarla (exige el procedimiento de
  recuperacion).
- La reserva de la **propia** operacion en curso no bloquea: esa operacion
  se reanuda, no se duplica.

Pruebas anadidas: 30, 31, 32, 33, 34 en `tests/test-montaje-flujo.js`
(34 en verde) y las 14 de `tests/test-repo-sharepoint.js` en verde.
