# Intranet — Superintendencia de Energía · Mina Cerrejón

Intranet institucional de la **Superintendencia de Energía** de Mina Cerrejón, construida
sobre la base visual del template Electra y adaptada a un entorno corporativo industrial.

> **«Energía que impulsa la operación.»**

---

## 🔌 Resiliencia offline y reconexión (v14.66 → v14.67)

Tres fallos detectados en tablet física, con su causa raíz y su corrección.

### 1. Falso «Tu cuenta no está registrada en BomUsers» sin Wi-Fi

**Causa.** `leerUsuariosBombeo()`, `leerConfigBombeo()` y `leerRolesBombeo()` terminaban en
`catch(() => [])` / `.catch(() => ({}))`. Cualquier fallo —red caída, `401`, página HTML de
login— devolvía una colección **vacía**, y `getPermisosBombeo()` leía ese vacío como «la
persona no figura en la lista». Un fallo técnico se convertía en un dato de negocio.

**Corrección.** Los lectores propagan el error con su tipo; `getPermisosBombeo()` devuelve
`disponible: false`, `fallo: "red" | "sesion"` y `listado: null`. El mensaje «no está
registrada» solo puede originarse en una respuesta **200 OK real con 0 coincidencias**.

### 2. Banner pegado y expulsión al login al reconectar

**Causa.** (a) el evento `online` recargaba datos sin revalidar permisos, así que el estado
degradado persistía hasta una recarga manual; (b) `fetchJson` usaba `credentials: "include"`
y trataba una redirección al login como «respuesta sin JSON» = «0 filas»; (c) el cambio de
rol en caliente ejecutaba `location.reload()` a los 1.2 s, que con la sesión a medio renovar
terminaba en el login de Microsoft.

**Corrección.** `revalidarTrasReconectar()` espera 2.5 s de estabilización, reintenta una vez
a los 3 s, invalida cachés, comprueba `sesionViva()`, reaplica los permisos **en caliente** y
después sincroniza la cola. `fetchJson` usa `credentials: "same-origin"` y detecta
`opaqueredirect`, redirecciones a `login.microsoftonline…` y `Content-Type: text/html`.

### 3. Edición offline y evasión del rol `Tecnico`

**Causa.** El bloqueo por `PuedeEditarExistentes` se decidía con una lectura en vivo; sin red
el modal abría editable. Y la cola hacía `MERGE` sobre cualquier fila existente sin mirar el
rol: apagar el Wi-Fi era una forma de saltarse la restricción.

**Corrección.** El bloqueo se decide con `estado.registros` (caché local), así que resiste sin
red. Al sincronizar se consulta con `GET` fresco si ya existe fila: si existe y el rol no
puede editar, el ítem **se descarta con aviso explícito** y SharePoint no se toca.

### Contrato de `errorTipo()`

| Tipo | Cuándo | Consecuencia |
|---|---|---|
| `RED` | `!navigator.onLine`, `Failed to fetch`, DNS/proxy, timeout, 5xx | Se conservan los permisos vigentes; sin banner de «no registrado» |
| `SESION` | `401`/`403`, `opaqueredirect`, redirección a login, HTML de login | Gate en pausa + banner con botón manual «Reconectar»; cola intacta |
| `DATO` | `200 OK` JSON válido | Único caso en que «0 filas» significa algo real |

> **Regla anti-recarga.** El único `location.reload()` de la aplicación es el botón manual
> «Reconectar». Ningún error de red, `401`, HTML ni degradación offline recarga la página.

---

## 📌 Estado actual (2026-11-24)

| | |
|---|---|
| **Qué es** | Intranet + mapa operativo del Sistema de Bombeo |
| **Stack** | HTML5 + CSS3 + JavaScript ES6 vanilla. Sin build, sin Node, sin backend |
| **Formato de páginas** | **`.aspx` exclusivamente.** Ya no existen `.html` |
| **Dónde se publica** | SharePoint: `SiteAssets/SitePages/energia-intranet/` |
| **Portada** | `Inicio.aspx` |
| **Versión publicada** | **13.46** — 11 páginas `.aspx` verificadas |
| **Estado** | ✅ Recorridos con bombas dinámicas · identificador `5000304-L1` · histórico unificado · curva «cota objetivo» · booster con seguimiento · disponibilidad «ahora» y «del período» por línea · **topología EWP L1–L6 con unión L5/L6** |

### Indicadores de un equipo y de una línea (v12.94–v12.99)

Las dos cifras **no son intercambiables**: tienen denominadores distintos y una
no se puede derivar de la otra. Por eso van separadas, cada una con su fórmula
completa en el tooltip.

| Indicador | Fórmula | Qué responde |
|---|---|---|
| **Disponibilidad** | `(Operativas + Stand By) / (Operativas + Stand By + Down)` | ¿Qué tanto del tiempo el equipo estuvo en condiciones de operar? |
| **Uso / Utilización** | `Operativas / (Operativas + Stand By)` | De ese tiempo disponible, ¿cuánto se usó realmente? |

> Un período **sin horas Down** da **100 % de disponibilidad** aunque el uso sea
> bajo. No es un error: el equipo estuvo siempre disponible y casi nunca se
> encendió. Interpretar el uso como disponibilidad (o al revés) invierte la
> lectura de la gestión.

**Dónde se ven**

| Ubicación | Qué muestra |
|---|---|
| Ficha de una bomba → tarjetas | **Disponibilidad** (arriba) y **Uso** del período filtrado (día / semana / mes y rango desde–hasta) |
| Panel de una línea de bombeo → dos tarjetas | **Disponibilidad actual** y **Disponibilidad del período**, bajo la barra de fechas |

> El **gráfico** de tendencia sigue mostrando **Uso (%)**, no disponibilidad: el
> cliente pidió añadir el indicador como tarjeta, no graficarlo.

**Orden de la parte superior del panel de línea (v13.1)**

```
encabezado (ID · nombre · estado)
datos      → Tajo · Longitud · Bombas del recorrido   (3 tarjetas, misma altura)
fechas     → .historia-toolbar (el mismo componente de la ficha de bomba)
indicadores→ Disponibilidad actual · Disponibilidad del período (2 tarjetas)
contenido  → Recorrido · Tramos afectados · Bombas del recorrido
```

La barra de fechas **no se duplica**: se reutiliza `.historia-toolbar` con su
mismo diseño (`ht-gran`, `ht-nav`, `ht-flecha`, `ht-etiqueta`, `ht-campo`,
`ht-chip`, `ht-reset`) y su misma semántica —Día/Semana/Mes, flechas, etiqueta
clicable, Desde/Hasta y Restablecer—, alimentada por las funciones de ventana de
fecha que ya existían. La tarjeta «Período» que había antes se **retiró**.

El rango y la granularidad se conservan al cambiar de línea dentro de la misma
página. Las flechas se deshabilitan cuando el período vecino ya no toca datos.
La **disponibilidad actual** y el badge de estado NO dependen del rango: siguen
mostrando la situación vigente.

Responsive: 3 + 2 columnas en escritorio; 2 + 2 en tablet (≤ 767 px); una por
fila en móvil (≤ 575 px). Sin desbordes ni textos cortados.

**«Ahora» vs «del período»: por qué pueden diferir**

Es la confusión más natural y no es un error. `LIN-2-B2` mostraba `DISPONIBLE`
en la cabecera y `85.8 %` en el resumen; las dos cifras eran correctas.

| | Qué mide | Cómo se obtiene |
|---|---|---|
| **Disponibilidad ahora** | Estado instantáneo | Lee el `Estado` vigente de cada bomba. **Disponible = no estar Down** (operativo *o* standby), la misma definición que la fórmula. En serie basta una Down para que la línea marque `0 %`. |
| **Disponibilidad del período** | Desempeño acumulado | `(op+sb)/(op+sb+down)` de cada bomba en el rango de fechas, combinadas con `Σ D_i − (k−1)·100`. |

El período arrastra las horas Down ya ocurridas: con las 3 bombas operativas
ahora, el histórico de octubre–noviembre seguía dando 85.8 %. Antes se mostraba
solo esa cifra **sin rotularla**, y por eso parecía un fallo.

**Rango del período en la línea**

Se calcula sobre los **días corridos del mes en curso**, hasta la última fecha
con datos (nunca la del sistema). Tiene dos inputs `type="date"` y un botón
`Restablecer` que vuelve al mes en curso. Al cambiar una fecha se recalcula en el
sitio, sin recargar el panel, y el rango elegido se conserva al pasar de una
línea a otra mientras dure la página. Las fechas se acotan al histórico real de
las bombas de esa línea.

### Renombrar una línea: el nombre NO mueve bombas (v13.4, 25/11/2026)

**Regla de oro:** el nombre `L1` / `L2` / `L3` es solo una **etiqueta**. Renombrar
una línea **nunca** cambia a qué línea pertenece una bomba.

> ⚠️ **Error cometido y corregido en v13.3 → v13.4.** En un primer intento se
> intercambiaron los nombres **y** se movieron las bombas de `LineaId` a la vez.
> Resultado: `5000304` (que es L1) apareció como L3. **Incorrecto.** Se revirtió:
> las bombas volvieron a su línea original y solo se mantuvo el rótulo.

**Reparto vigente** (confirmado con el diagrama de campo del cliente):

| Línea | B1 (−180 N) | B2 (−60 N) | B3 (+60 N) |
|---|---|---|---|
| **L1** | `5000304` | `5000286` | `5000299` |
| **L2** | `5000329` | `5000335` | `5000340` |
| **L3** | `5000333` | `5000341` | `5000354` |

Cada línea conserva sus **3 tramos**: `B1→B2`, `B2→B3` y `B3→Embalse 140`.

**Dónde vive el nombre** — dos listas que deben ir juntas:

| Lista | Columna | Ejemplo |
|---|---|---|
| `BomLineas` | `Title` | `LIN-1-B1` ← lo que se ve en el mapa |
| `BomEstaciones` | `LineaId` | Amarra la bomba `5000304` a `LIN-1-B1` |

Y `CONFIG.geometria.recorridos` debe reflejar el mismo reparto: es la **única
fuente de verdad** de qué bomba va en cada línea. `corredores.grupos` solo agrupa
ids para contar 3 líneas y no 9.

**Un `MERGE` que intercambia dos `Title` choca con el índice único.** Se hace en
tres pasos por tramo:

```
1) L1 -> TMP-<tramo>   (libera el nombre)
2) L3 -> L1-<tramo>    (ocupa el hueco)
3) TMP -> L3-<tramo>   (cierra el intercambio)
```

**Orden visual en el mapa (L1 arriba)**

En B1 y B2 las tres pistas comparten **exactamente la misma geometría** en
`BomLineas`, así que se separan artificialmente en abanico. El sentido del
desplazamiento lo fija `multiplicadoresOffset` → `[-1, 0, +1]` tras ordenar por
id, y el signo se aplica en `geometriaDePista`.

Verificado con la geometría real de `LIN-1-B1` (`dx = +0.000697`,
`dy = −0.000348` → `ny = +0.8948`):

| | multiplicador | con `signo = −1` | resultado |
|---|---|---|---|
| **L1** | `−1` | `+1` → metros **positivos** | **NORTE (arriba)** ✅ |
| **L2** | `0` | `0` | eje central |
| **L3** | `+1` | `−1` → metros negativos | SUR (abajo) |

El `signo` se aplica **solo en modo `tramos`** (hoy únicamente Tabaco), así que no
altera ningún otro corredor.

> **Verificado en producción (v13.4).** Ficha de `5000304`: `LÍNEA LIN-1-B1`,
> nivel `−180 N`. Reparto en `CONFIG`: L1 = 5000304/5000286/5000299,
> L2 = 5000329/5000335/5000340, L3 = 5000333/5000341/5000354.



El nombre `L1` / `L2` / `L3` es **intercambiable** y no mueve ninguna bomba. La
razón es geométrica, y conviene tenerla clara antes de tocar nada:

| Tramo | Vértices | ¿Las 3 pistas son idénticas? |
|---|---|---|
| **B1** | 8 | ✅ **Sí**, las tres exactamente iguales |
| **B2** | 9 | ✅ **Sí**, las tres exactamente iguales |
| **B3** | 38 | ❌ No: 2 m de separación entre pistas |

En B1 y B2 las tres tuberías comparten **la misma geometría** en `BomLineas`. Por
eso el mapa solo puede mostrar una etiqueta: la de la línea que se dibuja última.
No es que L3 esté «arriba» físicamente — es orden de dibujo. Como el tooltip es
`sticky` (al pasar el ratón), intercambiar el nombre es limpio y no altera nada
visible más que la etiqueta.

**El nombre vive en dos listas que deben ir siempre juntas:**

| Lista | Columna | Ejemplo |
|---|---|---|
| `BomLineas` | `Title` | `LIN-1-B1` ← **esto es lo que se ve en el mapa** |
| `BomEstaciones` | `LineaId` | Amarra la bomba `5000304` a `LIN-1-B1` |

Si solo se cambia `Title`, la bomba se queda huérfana y su tramo aparece como
«Fuera de la lista».

El agua no pasa si una bomba falla, así que la disponibilidad de la línea **no es
el promedio** de sus bombas sino la probabilidad de que **todas** estén
disponibles:

$$D_{linea} = \sum_{i=1}^{k} D_i - (k-1) \cdot 100$$

con $k$ = número de bombas del recorrido. Se acota a `[0, 100]` y se redondea a
un decimal. Con $k = 1$ degenera en la disponibilidad de esa única bomba, así que
sirve igual para las líneas de un solo equipo.

Si falta el histórico de alguna bomba se calcula con las que sí tienen datos y el
tooltip lista la disponibilidad de cada una. Si no hay ninguna, se muestra `--`,
**no `0`**: un cero se leería como «la línea está caída».

> **Verificado en producción (v12.99), `LIN-1-B2` (Tabaco L1).**
> · Rango `01/11/2026 → 21/11/2026` → las 3 bombas al 100 % → **100 %**.
> · Ampliando el rango a `01/10/2026 → 21/11/2026` → `5000304` 95.7 %,
>   `5000286` 93.5 %, `5000299` 100 % → `95.7 + 93.5 + 100 − 200 = 89.2` →
>   panel **89.2 %**, mientras «ahora» sigue en **100 %** (las 3 no están Down).
> Ficha de `5000304` en noviembre: 0 h operando, 504 h standby, 0 h down →
> **100 % disponibilidad**, **0 % uso**.


### Identificador visible de una bomba (v12.92–v12.93)

En `BomEstaciones` las bombas están **limpias**: `Title` es solo el número
(`5000304`) y `Equipo` también. La línea vive en `LineaId`, pero **ningún registro
la escribió con un formato único**; hay 8 variantes:

| `LineaId` real | Línea | Patrón |
|---|---|---|
| `LIN-1-B1` · `LIN-2-B3` | L1 · L2 | número tras `LIN-` |
| `PUENTE-E140-2` | L2 | número final |
| `E140-CRS-2` | L2 | número final |
| `CRS-RET-4` | L4 | número final |
| `EWP-RET-1` | L1 | número final |
| `RET-T100-5` | L5 | número final |
| `COM-EJE-3` | L3 | número final |
| `EJE-T100-2` | L2 | número final |

**La lista NO se modifica.** El sufijo se **deriva al pintar** con
`CONFIG.identificadorBomba`, así que:

- `Title` y `Equipo` siguen guardando el número limpio → las integraciones no se rompen.
- Si una bomba cambia de línea, basta actualizar su `LineaId`; el sufijo se
  recalcula solo en la siguiente carga.
- Añadir un formato nuevo es editar `CONFIG.identificadorBomba.patrones` o
  declararlo en `lineaPorId`. **No se toca `app.js`.**

```javascript
CONFIG.identificadorBomba = {
    separador: "-",        // 5000304 + "-" + L1
    prefijoLinea: "L",
    patrones: [            // se prueban en orden; gana el primero
        { regex: "^LIN-(\\d+)-", grupo: 1 },
        { regex: "-(\\d+)$",     grupo: 1 }
    ],
    lineaPorId: {},        // excepciones a mano: { "LineaId": "2" }
    mostrarSiDesconocida: false
};
```

Resultado en pantalla: `5000304-L1`, `5000286-L1`, `5000299-L1`, `BOM-30-L1`,
`5000272-L1`. El badge azul «L1» que se añadió en v12.91 **se retiró**: repetía
lo que ya lleva el identificador.

> **Verificado en producción (v12.93).** Apertura de `LIN-1-B2`: nodos del
> recorrido `5000304-L1 → 5000286-L1 → 5000299-L1`, serie con los mismos IDs,
> tabla de tramos `5000304-L1 · -180 N`, y los 14 formatos de `LineaId`
> resuelven a su línea correcta.

### Historial de versiones de la curva de secado

| Versión | Cambio |
|---|---|
| **12.02** | Booster reutiliza la ficha de bomba; foto real desde SharePoint |
| **12.04** | Marcador del booster visible solo desde 500 m (zoom 14) |
| **12.06** | Nueva distribución del panel + regla de color definitiva + eje Y convencional |
| **12.07** | «Cota de control» → **«Cota objetivo»** · rango de 7 días · persistencia de sesión |
| **12.08** | Corrección del closure `ventana` (`ventana is not defined`) |
| **12.09** | El eje de la vista Día abarca los 7 días calendario completos, no solo los días con lectura |
| **12.10** | Se quita el título `m` del eje Y (se leía como una «E» al rotarse 90°) |
| **12.17** | Booster: gráfica de conteo por prioridad; se sanea el id y la procedencia |
| **12.19** | Booster: se retiran proyección, bloque documental y pie de transcripción |
| **12.20** | Curva: «Cota de control» → **«Cota objetivo»** · «Nivel registrado» → **«Cota registrada»** · unidad `msnm` |
| **12.21** | Booster: medidores semicirculares (pendiente, avance, backlog) y pendientes por prioridad |
| **12.27** | Booster: restaurada la foto del equipo en la cabecera (ancho 260 px, alto 150 px) |
| **12.34** | Mapa: panel de línea (`showLinea`) con estado, recorrido, tramos afectados y estaciones |
| **12.38** | Booster: seguimiento de intervenciones, «Última intervención reportada», antes/después y evidencia por componente |
| **12.41** | Mapa: 15 recorridos de bombeo confirmados (origen, bombas en orden de flujo, destino, serie) · panel de línea reescrito · terminología «Bombas» / «Líneas de bombeo» |

### Recorridos de bombeo confirmados (v12.41)

Los esquemas de ingeniería rotulan las bombas **Bom1, Bom2…**, pero son
**referencias locales de cada esquema**, no identificadores del sistema. La
equivalencia se resuelve con la asociación que ya existe en `BomEstaciones`:
cada bomba es una fila con su `LineaId`, y su código real es el `Title`.

Los 15 recorridos viven en `CONFIG.geometria.recorridos`. No se renombró ningún
activo ni se asignó un código por semejanza numérica.

| Sistema | Esquema | Líneas (`BomLineas`) | Bombas reales (orden de flujo) | Origen | Destino |
|---|---|---|---|---|---|
| Tabaco | L1 | `LIN-1-B1` → `LIN-1-B2` → `LIN-1-B3` | `B1-5000304` → `B2-5000286` → `B3-5000299` | Sumidero Tabaco B1, −180 N | Embalse 140 |
| Tabaco | L2 | `LIN-2-B1` → `LIN-2-B2` → `LIN-2-B3` | `B1-5000329` → `B2-5000335` → `B3-5000340` | Sumidero Tabaco B1, −180 N | Embalse 140 |
| Tabaco | L3 | `LIN-3-B1` → `LIN-3-B2` → `LIN-3-B3` | `B1-5000333` → `B2-5000341` → `B3-5000354` | Sumidero Tabaco B1, −180 N | Embalse 140 |
| La Puente | L1 | `PUENTE-E140-1` | `BOM-30` | Sumidero La Puente | Embalse 140 |
| La Puente | L2 | `PUENTE-E140-2` | `BOM-31` | Sumidero La Puente | Embalse 140 |
| La Puente | L3 | `PUENTE-E140-3` | `BOM-32` | Sumidero La Puente | Embalse 140 |
| Embalse 140 | L1 | `E140-CRS-1` | `5000272` | Embalse 140 | CRS |
| Embalse 140 | L2 | `E140-CRS-2` | `5000281` | Embalse 140 | CRS |
| Embalse 140 | L3 | `E140-CRS-3` | `5000282` | Embalse 140 | CRS |
| CRS | L1 | `CRS-RET-1` | `5000336` | CRS | Laguna Retención |
| CRS | L2 | `CRS-RET-2` | `5000228` | CRS | Laguna Retención |
| CRS | L3 | `CRS-RET-3` | `5000338` | CRS | Laguna Retención |
| CRS | L4 | `CRS-RET-4` | `5000339` | CRS | Laguna Retención |
| EWP | L1 | `EWP-L1` | `5000270` → `5000169` → `5000183` | Fondo EWP (bomba 270) | CRS |
| EWP | L2 | `EWP-L2` | `5000113` → `5000110` → `5000193` | Fondo EWP (bomba 113) | CRS |
| EWP | L3 | `EWP-L3` | `5000216` → `5000214` → `5000269` | Fondo EWP (bomba 216) | CRS |
| EWP | L4 | `EWP-L4` | `5000235` → `5000284` → `5000283` | Fondo EWP (bomba 235) | Laguna Retención |
| EWP | L5 | `EWP-L5` + tramos compartidos | `5000221` → `5000231` → `5000294` | Fondo EWP (bomba 221) | Laguna Retención |
| EWP | L6 | `EWP-L6` + tramos compartidos | `5000247` → `5000231` → `5000294` | Fondo EWP (bomba 247) | Laguna Retención |

#### EWP: topología L1–L6 y unión L5/L6 (v13.7)

EWP **no** es un recorrido único partido en tramos: son **seis ramales con
origen propio**. Cada uno arranca en su bomba del fondo (B1-EWP es solo una
referencia del fondo, **no** un origen común) y sube por los niveles −20, +40
y +80.

| Línea | Recorrido confirmado |
|---|---|
| L1 | Fondo `5000270` → −20 `5000169` → +40 *(sin bomba)* → +80 `5000183` → CRS |
| L2 | Fondo `5000113` → −20 `5000110` → +40 *(sin bomba)* → +80 `5000193` → CRS |
| L3 | Fondo `5000216` → −20 `5000214` → +40 *(sin bomba)* → +80 `5000269` → CRS |
| L4 | Fondo `5000235` → −20 `5000284` → +40 `5000283` → Laguna de Retención |
| L5 | Fondo `5000221` → −20 `5000231` → +40 `5000294` → Laguna de Retención |
| L6 | Fondo `5000247` → −20 `5000231` → +40 `5000294` → Laguna de Retención |

**Unión de L5 y L6.** Dos bombas de origen (221 y 247) alimentan **una misma**
bomba aguas abajo (231, nivel −20). Desde la 231 sale **una sola** línea hacia
la 294 (+40) y desde allí **una sola** hacia Retención. En consecuencia:

- Ramal exclusivo L5: `221 → 231`.
- Ramal exclusivo L6: `247 → 231`.
- Tramo compartido: `231 → 294` (`EWP-L5-L6-COM-1`).
- Tramo compartido: `294 → Retención` (`EWP-L5-L6-COM-2`).

Los tramos compartidos se dibujan **una sola vez** y se referencian desde los
dos recorridos. La 231 y la 294 tienen **un único registro** en `BomEstaciones`.

**Compartir un nivel no es compartir una bomba.** `169`, `110`, `214`, `284`
y `231` están todas en −20, pero son cinco equipos distintos. La única unión
confirmada es la de L5 y L6 en la 231.

**Efecto de una falla.** Una falla de `221` corta solo L5. Una falla de `247`
corta solo L6. Una falla de `231` o de `294` corta la continuidad de **ambos**
recorridos hacia Retención. No se asume capacidad completa porque quede
operativo uno de los dos ramales.

**Bombas de L1–L3 en +40.** El nivel +40 de L1, L2 y L3 **no tiene bomba**: es
un punto del recorrido (`tramo.sinBomba = true`), no un equipo caído.

**Equipos reutilizados.** `5000283` y `5000284` ya existían con su propio
historial; se reutilizan en L4 sin crear variantes `-L4` y sin vaciar
`EWP-RET-1` / `EWP-RET-2`. La pertenencia a L4 se declara por **referencia en
`recorridos`**, no cambiando su `LineaId`.

#### Criterio de ubicación de las bombas de EWP (v13.7)

- Las **seis bombas iniciales** (`270`, `113`, `216`, `235`, `221`, `247`)
  conservan sus coordenadas individuales del KML. `Aproximado = false`.
- Las **diez bombas intermedias** usan como coordenada base **el punto de nivel
  del KML** (`-20-EWP`, `+40-EWP`, `+80-EWP`). `Aproximado = true`.
- La separación entre bombas que comparten nivel es un **desplazamiento visual
  del renderizador**. La coordenada base (`Latitud`/`Longitud`) **no** se
  modifica: una coordenada desplazada es una referencia aproximada, nunca una
  ubicación GPS verificada.
- La cota es la del **nombre del nivel** (`−20`, `+40`, `+80`), no la tercera
  coordenada del KML.

#### Alcance de la personalización visual de EWP (v13.17)

La distribución especial de EWP (dispersión de bombas intermedias, anclaje al
nivel, umbral reducido de agrupación, lado de etiqueta) es **exclusiva de EWP**.
Se aplica solo cuando la vista está enfocada en ese tajo: el filtro de tajo vale
`EWP` o el encuadre actual cae dentro del área de sus cuatro niveles.

Fuera de EWP —vista general y resto de tajos— se conserva la representación
anterior sin cambios. Cada renderizado **borra primero** los campos de
presentación (`displayLat`, `displayLng`, `displayLabelSide`, `latNivel`,
`lngNivel`) de todas las estaciones, así que al cambiar de tajo o de encuadre no
queda ningún desplazamiento acumulado.

**Regresión corregida (v13.17).** Una versión intermedia declaró `const linea`
dos veces dentro de la misma función (`anclarAproximadasANivel`). El archivo no
compilaba (`Identifier 'linea' has already been declared`) y la sección del mapa
dejó de renderizarse por completo. Se corrigió renombrando la segunda variable.
Además, las funciones de dispersión y anclaje se habían escrito como globales:
afectaban a las bombas de todos los tajos. Ahora están condicionadas por
`esEstacionEWP()` y `vistaEnfocadaEnEWP()`.

**Posición fija frente a posición aproximada.**

| Tipo | Bombas | Tratamiento |
|---|---|---|
| Iniciales | `5000270`, `5000113`, `5000216`, `5000235`, `5000221`, `5000247` | Coordenada individual del KML. `Aproximado = false`. Excluidas de toda redistribución: el símbolo cae exactamente en su punto; solo la etiqueta se acomoda a la izquierda. |
| Intermedias | `169`, `110`, `214`, `231`, `283`, `294`, `183`, `193`, `269` | Ubicación aproximada alrededor de su nivel. Se dibujan sobre su propio trazado en `PosicionM` y se separan lateralmente para que se distingan. |
| Reutilizadas | `5000283`, `5000284` | Conservan su coordenada individual y su `LineaId` histórico `EWP-RET-*`. No se reanclan. |

Los campos `Latitud` y `Longitud` de `BomEstaciones` **nunca** se sobrescriben
con aproximaciones: lo que cambia es únicamente la posición de dibujo.



#### Nomenclatura dinámica de tramos (v13.26-v13.31)

El nombre de un tramo se **deriva** de dos datos estables —la línea y el nivel
de origen— y **nunca** del código de la bomba. Los códigos del croquis
representan la asignación actual, no la identidad permanente del tramo.

| Caso | Salida |
|---|---|
| Posición normal | `L1-FONDO · Bomba 5000270` |
| Posición compartida | `L5/L6-20 · Bomba 5000231` |
| Sin equipo asignado | `L1-FONDO` |

**Identidad separada.** El id de la fila en `BomLineas` (`270-169`) es la
identidad **estable** del tramo: no cambia si se reemplaza la bomba. El código
del equipo (`5000270`) es la identidad del **equipo instalado** y se resuelve en
cada render. Reemplazar una bomba no cambia la línea, el nivel, la geometría ni
las conexiones.

**Reglas de formación** (`CONFIG.nomenclatura`):

- `"Fondo"` → `FONDO`; `"-20"` → `20`; `"+80"` → `+80` (el signo `+` distingue).
- Línea + nivel: `L1` + `FONDO` → `L1-FONDO`; `L1` + `+80` → `L1+80`
  (el `+` ya viene en el nivel, no se duplica el separador).
- Posiciones compartidas: se declaran en `posicionesCompartidas: ["L5","L6"]`
  del recorrido; el nombre resultante es `L5/L6-<nivel>` y es **una sola**
  posición ligada a ambas líneas.

**Resolución del equipo vigente** (`equipoVigenteEnPosicion`), en este orden:

1. El equipo que **hoy** tiene ese tramo como `LineaId`, **en el nivel de la
   posición**. Es la asignación vigente y manda.
2. El equipo que el recorrido declara para esa posición, si sigue en
   `BomEstaciones`. Respaldo para equipos con `LineaId` histórico.
3. `null`. La posición no tiene equipo y la etiqueta queda solo con el nombre
   base, sin códigos anteriores, sin `null` y sin `undefined`.

El **filtro por nivel** es imprescindible: una línea tiene varias posiciones y
todas comparten sus tramos. En L5 el tramo `231-294` incide en −20 (bomba 231)
y en +40 (bomba 294); buscar solo por `LineaId` devolvía la 294 para la
posición −20.

**Superficies que usan la misma etiqueta.** Tooltip de la línea en el mapa,
nombre de la pista en el árbol lateral, título de la ficha, nodos del recorrido
y resumen de «Bombas en serie». Todas pasan por `etiquetaDeLinea()` o
`etiquetaDeFilaRecorrido()`, así que no pueden desincronizarse.

**El clic resuelve por identificador estable.** `showLinea(lineId)` busca la
línea por su id (`270-169`), no por el código de bomba. El clic sigue
funcionando aunque la bomba cambie o la posición quede sin asignación.

**Causa del fallo corregido en v13.30.** La ficha se quedó sin datos porque
`${unionHtml}` se interpolaba dentro de `recorridoHtml` **antes** de que la
constante estuviera declarada (`ReferenceError: Cannot access 'unionHtml'
before initialization`). El bloque se movió a la plantilla principal, después
de las declaraciones.

**Verificación de los tres casos (v13.31):**

| Caso | Entrada | Salida |
|---|---|---|
| 1. Bomba asignada | lista real | `L1-FONDO · Bomba 5000270`, `L1-20 · Bomba 5000169`, `L1+80 · Bomba 5000183`, `L5/L6-20 · Bomba 5000231`, `L5/L6+40 · Bomba 5000294` |
| 2. Bomba reemplazada | `5000270` → `5000999` | `L1-FONDO · Bomba 5000999` |
| 3. Posición sin bomba | sin fila para `270-169` | `L1-FONDO` |

Comprobado además con clic real en el mapa: la ficha abre con
«L1-FONDO · Bomba 5000270», los nodos del recorrido, la tabla de tramos
afectados, la disponibilidad en serie y las bombas del recorrido. Tabaco
conserva su ficha completa (`L1-B1`, `L3-B1`, …) con tabla de tramos afectados.

#### Reconstrucción de EWP desde `KmlRutasV5.kml` (v13.22-v13.24)

Esta sección **reemplaza** el criterio anterior de carriles derivados. El mapa
de EWP ya no calcula ninguna separación: usa las 16 geometrías reales del KML,
una por tramo.

### Archivo utilizado

`DocExt/KmlRutasV5.kml` — versión corregida y definitiva para EWP (47 231
bytes, 50 placemarks). Contiene **16 bombas** con coordenada individual,
**4 referencias de nivel** (`B1-EWP`, `-20-EWP`, `+40-EWP`, `+80-EWP`) y
**16 tramos individuales** ya dibujados y separados, nombrados
`origen-destino`.

#### Mapeo de recorridos

| Línea | Tramos en orden | Bombas |
|---|---|---|
| L1 | `270-169` → `169-183` → `183-CRS` | 270 → 169 → 183 → CRS |
| L2 | `113-110` → `110-193` → `193-CRS` | 113 → 110 → 193 → CRS |
| L3 | `216-214` → `214-269` → `269-CRS` | 216 → 214 → 269 → CRS |
| L4 | `235-284` → `284-283` → `283-RETENCION` | 235 → 284 → 283 → Retención |
| L5 | `221-231` + compartidos | 221 → 231 → … |
| L6 | `247-231` + compartidos | 247 → 231 → … |
| L5+L6 | `231-294` → `294-RETENCION` | 231 → 294 → Retención |

Totales: **16 bombas únicas**, **16 tramos únicos**, **6 ramales iniciales**,
**5 salidas finales** (3 a CRS + 2 a Retención).

`231-294` y `294-RETENCION` se declaran **una sola vez** y se referencian desde
L5 y L6 con `compartido: ["221-231","247-231"]`. No se duplica la geometría.

#### Qué cambió y por qué

| Antes (v13.18-13.21) | Ahora (v13.22+) |
|---|---|
| Un trazado base por corredor, con carriles derivados | 16 geometrías reales, una por tramo |
| `modo: "carriles"` + `carril` en px con signo | `modo: "tramos"`, sin desplazamiento |
| Bombas intermedias reancladas con `PosicionM` | Bombas en su coordenada individual del KML |
| Dispersión en pantalla + `umbralAgrupacionPx: 14` | Sin dispersión; EWP no se agrupa |

Con el KML V5 ya no hay que derivar nada: los 16 tramos vienen dibujados y
separados. Cualquier desplazamiento automático **deformaba** las líneas y
despegaba las bombas de su punto, que es exactamente lo que el usuario pidió
eliminar.

#### Conexión de extremos con la bomba

El KML dibuja cada tramo por separado y el vértice de su extremo queda a
**15-30 m** del centro del marcador de la bomba (el símbolo del KML no cae
exactamente sobre el vértice de la línea). Eso dejaba un hueco visible.

`conectarExtremosABomba()` ajusta **únicamente el vértice extremo** para que
coincida con la coordenada de la bomba:

- No mueve la bomba.
- No toca el resto del recorrido.
- No conecta con ninguna línea cercana.
- Toma la bomba del propio nombre del tramo: `<origen>-<destino>`, donde un
  token numérico `N` corresponde al equipo `5000N` (270 → `5000270`). Los
  destinos que no son bomba (`CRS`, `RETENCION`) no se tocan.

#### Bombs visibles sin agrupar

Con coordenada individual no hay dos equipos en el mismo punto, así que el
agrupamiento genérico solo servía para **ocultar** bombas bajo marcadores de
conteo («2», «3»). En `updateStationLOD()` las bombas de EWP se sacan del
agrupamiento cuando la vista está enfocada en EWP y se dibujan una a una en
cualquier zoom de detalle. En los demás tajos el agrupamiento sigue igual.

#### Verificaciones realizadas (v13.24)

| Comprobación | Resultado |
|---|---|
| Errores de página | 0 (`app.js?v=13.24` cargado) |
| Bombas de EWP visibles | **16** (270, 113, 216, 235, 221, 247, 169, 110, 214, 284, 231, 283, 294, 183, 193, 269) |
| Tramos en `BomLineas` | **16**, todos con `Origen = KmlRutasV5.kml` y geometría |
| Extremos conectados a su bomba | 16 de 16 (huecos de 15-30 m eliminados) |
| Referencias de nivel | 4, en las coordenadas del KML V5 |
| Etiquetas del fondo | 6 a la izquierda, alineadas a la derecha |
| Otros tajos | Tabaco, La Puente, Embalse 140, CRS — sin cambios |

#### Estado de SharePoint

- `BomLineas`: se añadieron 16 filas nuevas (`270-169` … `294-RETENCION`) con
  `Tajo = EWP`, `Origen = KmlRutasV5.kml` y su geometría. Las filas históricas
  `EWP-L1…L6`, `EWP-L5-L6-COM-1/2`, `EWP-RET-1/2` y `LIN-B4…B9` **se conservan**
  como registro, pero ya no se dibujan: sus rutas se retiraron de
  `CONFIG.geometria.corredores`.
- `BomEstaciones`: las 16 bombas quedaron con su `Latitud`/`Longitud`
  individual del KML y `Aproximado = false`.

#### Enrutamiento de EWP: causa y solución (v13.18-v13.19) — SUPERADO

> El modo `carriles` descrito en esta sección **ya no se usa**: el KML V5 trae
> los 16 tramos dibujados y separados, así que EWP pasó a `modo: "tramos"` sin
> desplazamiento. Se conserva aquí como registro del diagnóstico (las
> geometrías L1/L2/L3 eran idénticas) y de por qué se abandonó esa vía.

**Causa raíz medida.** Con `SPApi.getGeoJson("data/KmlRutas.geojson")` se
comprobó que **L1, L2 y L3 comparten sus vértices 1–20 exactamente** (delta
< 1e-9). No son tres trazados paralelos: son la MISMA polilínea, y solo difiere
el vértice 0 (su propia bomba).

Eso rompía el dibujo por dos motivos:

1. **Normal perpendicular sobre copias idénticas.** Al desplazar cada copia con
   la normal de cada vértice, en una curva una normal fija no mantiene la
   distancia entre curvas paralelas: el carril interior se abre y los carriles
   se cruzan.
2. **Nodo compartido en la entrada.** El vértice 1 es el punto general
   `B1-EWP` para las tres líneas. Al fijar el desplazamiento en la entrada, las
   seis líneas pasaban por ese mismo punto y aparecía el abanico de segmentos
   cruzados junto a B1.

**Solución.** Se añadió el modo `carriles` (`CONFIG.geometria.corredores`) con
una función nueva, `carrilAPolilinea()`:

- Calcula la normal de cada vértice y la **suaviza con ventana de 3**
  (ponderada) antes de renormalizar. El campo de normales es continuo, así que
  los carriles no se abren en las curvas ni se invierten.
- El carril se declara una sola vez por línea (`carril`, en píxeles con signo)
  y se aplica **igual en todos los vértices**: el orden lateral nunca cambia.
- El desplazamiento **no se fija en la entrada**: se aplica completo desde el
  vértice 0 y luego se restituye el vértice 0 a la bomba. Así el segmento
  bomba → carril es la salida individual de cada línea y no hay un nodo común.
- `fijarFin` se usa **solo** cuando el corredor declara `union` (L5 y L6 en la
  bomba 231): esos dos ramales sí deben llegar al mismo marcador.

**Una sola fuente para dibujo y marcador.** `carrilDeLinea(lineId)` resuelve el
carril a metros con el zoom actual, y tanto `geometriaDePista()` (el trazo, el
contorno, la animación y la zona de clic) como `anclarAproximadasANivel()`
(la posición de la bomba intermedia) usan esa misma función. La bomba cae sobre
su propio carril, no sobre el eje del corredor.

**Estado verificado (v13.21, modo `carriles`).** Sin errores de página.

| Comprobación | Resultado |
|---|---|
| Errores de página | 0 |
| Bombas de EWP dibujadas | **16**, en 0 grupos |
| Bombas iniciales en su punto del KML | 6 de 6, sin desplazamiento |
| Separación entre carriles | constante (≈24–34 px en el tramo medio) |
| Orden lateral | L1 … L6 estable, sin inversión en curvas |
| Unión L5/L6 | `L5.fin` = `L6.fin` = `COM-1.ini` (0 m de diferencia) |
| Continuación compartida | `COM-1.fin` = `COM-2.ini` (0 m); una sola representación |
| Otros tajos | Tabaco 9 bombas, La Puente 3, CRS 3 — sin cambios |

Medido con `getPointAtLength` sobre los `path` renderizados (posiciones de
pantalla reales, no del dato) y con `getGeoJson` para los extremos de la
geometría.

#### Limitaciones geográficas del KML (v13.7)

- `EWP A CRS` y `EWP-RETENCION` contienen **dos trazados generales**, no seis
  geometrías individuales completas. Las de L1–L6 son trazados derivados que
  salen de la bomba de origen y siguen el corredor correspondiente.
- Los primeros vértices de `EWP A CRS` y `EWP-RETENCION` **no son idénticos**:
  recorren corredores próximos (5–15 m de diferencia). Recorrer corredores
  próximos **no** demuestra unión hidráulica.
- Para situar un nivel sobre un trazado se usa el **segmento más cercano y su
  proyección**, no el vértice más cercano.
- Las bombas intermedias solo tienen una ubicación de referencia por nivel. No
  se presentan posiciones individuales inventadas como coordenadas verificadas.
- Los enlaces añadidos que no están trazados en el KML se identifican como
  **esquemáticos**.

**Bombas en serie.** Tabaco lleva **Sí · 3 bombas** (una por nivel, B1→B2→B3);
La Puente, Embalse 140, CRS y EWP llevan **No · 1 bomba**.

**Recorrido completo vs. tramo.** Las tres líneas de Tabaco son un solo
recorrido dibujado en segmentos. Al abrir `LIN-1-B1` el panel rotula el tramo
(`B1 → B2`) y conserva visible el recorrido completo (Sumidero → Embalse 140).
Las bombas de los otros tramos se muestran atenuadas con la marca «Otro tramo».

**Motivos.** El esquema dice por dónde va la tubería y qué bombas la impulsan,
no por qué una bomba está caída. Si el registro no trae motivo se escribe
**«Motivo no registrado»**.

**Terminología del mapa.** «Estaciones» → **«Bombas»** en el menú Capas,
secciones y contadores; «Estaciones y bombas» → **«Bombas del recorrido»**.
Los nombres internos de listas y campos (`BomEstaciones`, `LineaId`,
`estaciones`) se conservan para no romper las integraciones.

### Seguimiento de intervenciones del Booster (v12.38)

La ficha del booster **5000920021** separa dos conceptos que antes iban juntos:

| Concepto | Origen | ¿Cambia al ejecutar? |
|---|---|---|
| **Prioridad original** (`P0`…`P4`, `PL`) | Informe de inspección | **No.** Es el antecedente técnico |
| **Estado de intervención** | Confirmación del usuario | Sí: `Pendiente` → `Intervenida` |

Por eso la tabla tiene **cuatro columnas**: `Componente · Prioridad original · Estado de intervención · Hallazgo`.
Un componente conserva «Prioridad original: P0» aunque su intervención esté realizada; recalcular la
prioridad borraría el hallazgo del informe.

**Base de seguimiento** — 9 de los 10 componentes evaluados. «Suelo soporte» no requiere intervención
según el informe, así que se muestra como **No requiere** y no cuenta como pendiente.

**Estado vigente**

| Indicador | Valor |
|---|---|
| Pendientes | **7 de 9 → 77,8 %** |
| Intervenidos | **2 de 9 → 22,2 %** |
| Pendientes por prioridad original | **P0: 0 · P1: 2 · P2: 1 · P3: 3 · P4: 1** |

Los porcentajes se **calculan** desde el estado de cada componente, no se escriben a mano.

**Bloques nuevos (ambos plegados por defecto)**

1. **Última intervención reportada** — componente, prioridad original, estado, alcance, fecha de
   **registro** y acciones reportadas. Se rotula «intervención reportada» y no «última OT» porque no
existe número de orden de trabajo. Tampoco se muestran fecha de ejecución, responsable ni horas:
   no fueron aportados.
2. **Antes y después** — dos tarjetas de igual tamaño con `BoosterAntes.jpg` y `BoosterEscaleras.jpg`,
   servidas con `getpreview.ashx?resolution=1` y ampliables con lupa al original. En móvil se apilan.
3. **Antecedente (11/11/2026)** — dentro del bloque plegado se conserva que en esa fecha no había
   ninguna intervención ejecutada. Ya **no** se muestra como estado vigente.

**Alcance de la evidencia** — las dos fotos documentan **escalera y barandas**. No son prueba de
reparación de la estructura, así que la fila «Estructura» indica **«Evidencia pendiente»** en lugar
de reutilizarlas.

**Procedencia de las fotos** — `DocActivosElectricos/Sistema de Bombeo/FotosSistemaBombeo/EWP/Booster-1/`.
La ruta no viaja en el HTML: cada tarjeta declara solo el **nombre del archivo** y `montarEvidenciaBooster`
resuelve la carpeta una vez con `SPApi.getFotosPorRuta`.

---

## 🏢 Jerarquía organizacional

```
Gerencia Activos Eléctricos
   └── Superintendencia de Energía
          └── Unidad de Proceso: Sistemas de Bombeo
                 ├── Sistema de Bombeo
                 ├── Equipos Eléctricos
                 ├── Redes y Subestaciones
                 └── Suministro de Energía
```

---

## 📁 Estructura del proyecto

```
energia-intranet/                  ← sincronizado con SiteAssets/SitePages/energia-intranet/
│
├── Inicio.aspx                    ← PORTADA (raíz)
├── README.md                      ← documentación única del proyecto
├── AGENTS.md                      ← reglas del proyecto
│
├── pages/                         ← las 10 páginas interiores
│   ├── Nosotros.aspx
│   ├── Sistemas.aspx
│   ├── Bombeo.aspx                ← mapa operativo + documentos
│   ├── Equipos-Electricos.aspx
│   ├── Redes-y-Subestaciones.aspx
│   ├── Suministro-de-Energia.aspx
│   ├── Documental.aspx
│   ├── Indicadores.aspx
│   ├── Seguridad.aspx
│   └── Contactos.aspx
│
├── css/
│   ├── bootstrap.min.css
│   └── energia.css                ← estilos institucionales
│
├── js/                            ← ÚNICA carpeta de código de la aplicación
│   ├── config.js                  ← configuración centralizada
│   ├── env.js                     ← rutas y entorno (.aspx)
│   ├── booster-inspeccion.js      ← inspección real del Booster 5000920021
│   ├── sharepoint-api.js          ← ÚNICA capa REST
│   └── app.js                     ← lógica, mapa, curva de secado, componentes
│
├── img/                           ← logos, favicons y fotos del equipo
│   ├── favicon.svg                ← icono de la pestaña (E de Energía)
│   ├── favicon-32.png / -180.png
│   ├── LOGO_wrhite.jpg            ← logo de cabecera y pie
│   ├── EquipoEnergia.jpg / EquipoEnergia2.jpg
│   ├── Tajo.jpeg · Foto electricidad_article_header.jpg   ← hero (CSS)
│   └── <Nombre><Cargo>.jpg        ← retratos de Nosotros.aspx
│
├── data/                          ← datos de entrada de la aplicación
│   ├── Tuberia.geojson            ← trazado del plano (lo carga app.js)
│   ├── KmlRutas.geojson           ← rutas del KML convertidas
│   ├── mapa-bombeo-ejemplo.geojson
│   ├── curvas-secado.json         ← generado por tools/curvas-secado-json.ps1
│   ├── historico-operacion.json   ← generado por tools/excel-historico-json.ps1
│   └── HistoricoBombas.xlsx       ← libro fuente de ese JSON
│
├── DocExt/                        ← material fuente que NO se carga en la web
│   ├── 5000920021 (1).pdf         ← informe del Booster (SÍ se enlaza)
│   ├── KmlRutas.kmz · .kml
│   ├── NivelesConsolidado.csv     ← entrada de curvas-secado-json.ps1
│   ├── HorasBombas_Octubre_2026-Dewatering.xlsx
│   └── Tuberia.geojson            ← original sin optimizar
│
├── lib/                           ← librerías locales (sin CDN)
│   ├── animate/animate.min.css
│   ├── bootstrap/bootstrap.bundle.min.js
│   ├── bootstrap-icons/bootstrap-icons.css
│   ├── chartjs/chart.umd.min.js
│   ├── easing/easing.min.js
│   ├── fontawesome/all.css + webfonts/
│   ├── jquery/jquery.min.js
│   ├── leaflet/leaflet.css · leaflet.js
│   ├── owlcarousel/owl.carousel.min.js + assets/owl.carousel.min.css
│   ├── waypoints/waypoints.min.js
│   └── wow/wow.min.js
│
├── tools/                         ← desarrollo, NO se despliega
│   ├── generar-aspx.ps1           ← regenera las páginas .aspx
│   ├── subir-version.ps1          ← sube el ?v= de las 11 páginas
│   ├── hacer-snapshot.ps1         ← copia de seguridad en un .zip
│   └── snapshot.bat · snapshots.ps1 · snapshots.sh · vigilar-cambios.bat
│
├── DocExt/  ·  img/  ·  data/     ← ver detalle arriba
└── snapshots/                     ← copias de seguridad .zip (no se despliega)
```

### Regla de una sola copia del código

**Solo existe `js/app.js`, `js/config.js` y `js/sharepoint-api.js`.** Las páginas
`Inicio.aspx` y `pages/*.aspx` los cargan **siempre** desde `js/`. En la raíz del
proyecto no debe haber copias de esos archivos: no las referencia nadie y se quedan
viejas en silencio (la versión de la raíz llegó a estar ~240 KB por detrás de la vigente).

Lo mismo vale para `DocExt/`: contiene **material fuente** (PDF del informe, KML,
CSV, XLSX) que se usa para regenerar datos, pero **no** se carga en la web, salvo el
PDF del Booster, que se enlaza desde su ficha.

### Limpieza de archivos (v12.80, 17/11/2026)

Ver la sección «Limpieza del repositorio local» al final del README.

---

## 🧭 Módulos y navegación

| Módulo | Página | Descripción |
|---|---|---|
| **Inicio** | `Inicio.aspx` | Home institucional (dashboard) |
| **Nosotros** | `pages/Nosotros.aspx` | Información, organización y equipo |
| **Sistemas** | `pages/Sistemas.aspx` | Hub con jerarquía y los 4 sistemas |
| **Sistema de Bombeo** | `pages/Bombeo.aspx` | Mapa del sistema (por defecto) + Documentos |
| **Equipos Eléctricos** | `pages/Equipos-Electricos.aspx` | Árbol documental |
| **Redes y Subestaciones** | `pages/Redes-y-Subestaciones.aspx` | Árbol documental |
| **Suministro de Energía** | `pages/Suministro-de-Energia.aspx` | Árbol documental |
| **Gestión Documental** | `pages/Documental.aspx` | Índice documental de los 4 sistemas |
| **Indicadores** | `pages/Indicadores.aspx` | Tablero de indicadores |
| **Seguridad** | `pages/Seguridad.aspx` | Gestión de seguridad |
| **Contactos** | `pages/Contactos.aspx` | Directorio |

> «Bombeo» no está en el menú principal: queda dentro del dropdown **Sistemas**.

---

## 🌳 Navegación del árbol documental

El árbol de cada sistema sirve a los cuatro sistemas con el mismo código; solo cambia
`CONFIG.estructuras[sistemaId]`. En **Sistema de Bombeo** las cinco categorías apuntan a
las carpetas reales de `DocSistemaBombeo`.

### Dos estados independientes

| Estado | Dónde vive | Qué controla |
|---|---|---|
| **Ubicación** | `navDocs.ruta` (`[{ nombre, subruta }]`) | Qué carpeta se muestra en el panel |
| **Expansión** | clase `.open` en cada `<li>` | Qué ramas están desplegadas |

No se derivan uno del otro: se puede **contraer un ancestro de la carpeta actual** sin
perder la ubicación. En ese caso el ancestro visible se marca con `.ancestro-activo`.

### Etiqueta y flecha hacen cosas distintas

```
li.bombeo-node[data-carpeta][data-nodo-tipo]
  ├─ span.bombeo-node-header
  │    ├─ button.bombeo-caret-btn[aria-expanded]  <- SOLO expande/contrae
  │    ├─ i.fas (icono)
  │    └─ span.bombeo-node-label                  <- navega
  └─ ul.bombeo-subtree                            <- hijos, bajo demanda
```

- **Flecha**: `stopPropagation`; no cambia la carpeta mostrada. Es un `<button>` real con
  `aria-expanded`, `aria-label` («Expandir/Contraer …»), `title` y `:focus-visible`;
  funciona con **Enter y Espacio**.
- **Etiqueta**: navega a esa carpeta. Si ya es la carpeta actual, solo expande o contrae,
  **sin consultar SharePoint ni repintar** el panel.
- **Carpeta sin subcarpetas confirmadas**: la flecha queda inerte (`bombeo-caret-btn-inerte`),
  no enfocable y sin `aria-expanded`. Un error de red o permisos **no** la desactiva.

### Comportamiento de acordeón

- Abrir una rama contrae sus **hermanas del mismo nivel** y todos sus descendientes.
- Los **ancestros** necesarios se conservan abiertos.
- Al navegar por **tarjeta, breadcrumb o «Carpeta superior»** se abre solo la cadena de
  ancestros del destino y se cierran las ramas ajenas (`cerrarRamasAjenas`).

### Carga y caché

| Recurso | Función |
|---|---|
| `hijosArbol[ruta]` | Subcarpetas ya consultadas (caché compartida con el panel) |
| `promesasCarpetas[ruta]` | Deduplica peticiones **en vuelo** panel ↔ árbol |
| `data-token` del nodo | Descarta respuestas tardías de otra rama (independiente de `navDocs.seq`) |

- Reabrir una rama ya cargada **no** repite solicitudes.
- Si se contrae **durante** la carga, la respuesta se guarda en caché pero **no** reabre la rama.
- La navegación del panel se protege con `navDocs.seq`; el árbol con su propio token.

### Altura de las ramas

`max-height` **no** usa un tope fijo en píxeles: contraída vale `0`, expandida vale `none`
(altura real del contenido). Para mantener la animación, al abrir se fija un `max-height`
medido con `scrollHeight` y se libera a `none` en `transitionend` (con respaldo por
temporizador). Al cargar hijos nuevos o expandir descendientes se limpian las alturas en
línea de los ancestros (`recalcularAncestros`), de modo que una rama grande nunca recorta
carpetas.

> Regla: **no** volver a introducir un `max-height` en píxeles. Con 40 carpetas un nivel
> mide ~1520 px, así que cualquier tope concreto acaba ocultando elementos.

---

## 🔗 Destino de las tarjetas de sistema

Una misma tarjeta puede llevar a dos sitios distintos según desde dónde se pulse.
Se resuelve en `CONFIG.sistemas` con dos destinos opcionales:

```javascript
{
    id: "bombeo",
    page: "pages/Bombeo.aspx",              // destino por defecto (mapa)
    pageDocumental: "pages/Bombeo.aspx?tab=documentos"  // alternativa documental
}
```

**Quién elige el destino:** la función `renderSistemas()` lee el contexto, en este orden:

1. `options.contexto` (parámetro de la función)
2. `data-contexto` del contenedor en el HTML
3. `"sistemas"` por defecto

| Página | Contenedor | Destino de Bombeo |
|---|---|---|
| `pages/Sistemas.aspx` | `#sistemas-container` (sin atributo) | `pages/Bombeo.aspx` → mapa |
| `pages/Documental.aspx` | `#sistemas-container` con `data-contexto="documental"` | `pages/Bombeo.aspx?tab=documentos` |
| `Inicio.aspx` (accesos rápidos) | `quickAccess` | sin cambios |

Los sistemas que **no** declaran `pageDocumental` conservan su enlace habitual en
cualquier contexto, así que agregar el parámetro a un solo sistema no altera al resto.

### Parámetro `?tab=`

`initSistemaTabs()` interpreta `?tab=` con estos valores: `disponibilidad` (mapa),
`torres` (Torres de llenado) y `documentos`.

- Tiene **prioridad sobre la pestaña marcada** con `active` en el HTML.
- Se resuelve en `DOMContentLoaded` **antes** de crear el mapa, así que el panel
  correcto se pinta desde el inicio (no hay destello del mapa).
- Sin parámetro, o con un valor desconocido, se respeta el `active` del marcado → **mapa**.
- Como vive en la URL, sobrevive a recargar y a abrir en otra pestaña.

### Torres de llenado (v12.63)

Tercera pestaña de `pages/Bombeo.aspx`, entre «Mapa del Sistema de Bombeo» y «Documentos».
Creada y **pendiente de conectar a su fuente de datos**.

**Estructura, no datos**

| Elemento | Estado |
|---|---|
| Título «Torres de llenado» | Fila única, a todo el ancho |
| Cuatro tarjetas (Operativas, Standby, Down, En proceso) | Mismo diseño y colores que el mapa de bombeo |
| Valores, totales y porcentajes | **«—»**, no ceros: un `0` aparentaría una medición real |
| Filas «Líneas» y «Bombas» | **No existen** en esta vista |
| Medidor «Bombas Dewatering» | **No existe** en esta vista |
| Mapa base, zoom, escala, baselayers, pantalla completa, recentrar | Idénticos en tamaño y estilo |
| Bombas, líneas, marcadores, etiquetas, trazados, animaciones | **Ninguno** |

La rejilla usa `.bombeo-grid-torres` (`grid-template-columns: minmax(0,1fr)`), de modo que
la única fila ocupa todo el ancho: no queda espacio reservado para la columna de 330 px del
medidor retirado.

**Aislamiento respecto al mapa de bombeo**

Dos instancias de Leaflet totalmente separadas:

| Vista | Contenedor | Estado |
|---|---|---|
| Mapa de bombeo | `#estaciones-mapa` | `operationalMapState` |
| Torres de llenado | `#torres-mapa` | `torresMapState` |

- La vista de torres se **construye la primera vez que se entra** (la página no paga el
  coste de un mapa que quizá nadie abra) y después solo recalcula el tamaño del lienzo.
- Al **salir** del mapa de bombeo se cierra la ficha abierta (`#mapa-sheet`) y se ocultan
  los tooltips de ambas instancias, para que al volver no reaparezca un detalle obsoleto.
- **No se destruyen datos ni filtros**: al regresar a «Mapa del Sistema de Bombeo» todo
  sigue como estaba (verificado: 4 tarjetas KPI y 22 marcadores tras el recorrido
  bombeo → torres → documentos → bombeo).
- «Documentos» no cambió.

**Para conectarla** cuando exista la lista de torres: renderizar en `renderTorresKpis()`
(quitar `is-pendiente` y poner número/porcentaje) y añadir las capas en `montarMapaTorres()`.
No hay que tocar nada del mapa de bombeo.

### Desplazamiento al pulsar «Torres de llenado» (v12.66)

Al activar la pestaña, la vista debe empezar mostrando **el título y la fila completa de
indicadores**, con el mapa justo debajo. Antes se desplazaba de más y las tarjetas quedaban
cortadas detrás del menú superior fijo.

**Cómo se calcula la posición** (`desplazarAIndicadores()` en `js/app.js`)

```
destino = topDelBloque + scrollActual − altoDelMenú − 12 px
```

Cuatro decisiones que importan:

| Punto | Por qué |
|---|---|
| **Se mide el alto del menú** con `getBoundingClientRect()` | No se estima: sigue siendo correcto con otro zoom del navegador o si cambia el contenido del navbar |
| **Se mide SIEMPRE**, no solo cuando el navbar ya es `fixed` | Ese fue el primer error: al pulsar la pestaña la página está arriba, el navbar es `relative` y devolvía 0, así que no se compensaba nada; al desplazarse pasa a `fixed` y tapa el título. La altura (74 px) es la misma antes y después |
| **Umbral de 50 px**: por debajo no se resta el menú | Ahí el navbar sigue en el flujo y ya ocupa su espacio; restarlo otra vez dejaría el bloque demasiado arriba |
| **Corrección de asentamiento** (hasta 3 pasadas de 120 ms) | Al pasar de 50 px de scroll, `.header-top.scrolled .topbar` cambia a `display:none` y el body recibe `padding-top`: el contenido se desplaza ~19 px respecto al cálculo previo. En vez de modelar ese efecto CSS, se mide el resultado y se corrige la diferencia |

Se espera al **siguiente frame** (`requestAnimationFrame` doble) y se fuerza un reflow con
`void destino.offsetHeight`, porque el panel acaba de pasar de `display:none` a `block` y una
medición en el mismo tick devolvería el layout anterior.

**Solo al pulsar la pestaña.** Respeta `opts.scroll` (que ya era `false` en la carga inicial
desde `?tab=`), y el `invalidateSize()` posterior del mapa **no** vuelve a desplazar: después
del asentamiento la página se mueve libremente, sin saltos cuando el mapa termina de cargar.

Respeta `prefers-reduced-motion`: con movimiento reducido usa `behavior:"auto"`.

**Verificación**

| Vista | Menú termina en | Título | Tarjetas | Mapa | ¿Cortado? |
|---|---:|---:|---|---:|:---:|
| Escritorio 1440×900 | 74 px | **84 px** | 116–196 px | 234 px | **No** |
| Móvil 390×844 | 74 px | **86 px** | 118–290 px | 328 px | **No** |

Entrar dos veces seguidas deja la misma posición (430 px, título en 86 px): el ajuste es
idempotente y no acumula desplazamiento. Las pestañas «Mapa del Sistema de Bombeo» y
«Documentos» conservan su comportamiento (22 marcadores y 4 tarjetas al volver).

La ruta la construye `pageHref()` → `APP_ENV.pageUrl()` (`js/env.js`), que **conserva el
query string** y trabaja siempre con rutas relativas. La navegación documental interna
(`irARuta`) carga la raíz configurada de `DocSistemaBombeo`; nunca se abre la biblioteca
de SharePoint directamente.

---

## 🚀 Publicación en SharePoint

La carpeta del proyecto **está sincronizada por OneDrive** con:

```
https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia/SiteAssets/SitePages/energia-intranet/
```

Guardar un archivo aquí se refleja en SharePoint en unos segundos. No hay que subir nada a mano.

### URL de la portada

```
https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia/SiteAssets/SitePages/energia-intranet/Inicio.aspx
```

### Qué debe estar activo

- Las páginas se sirven desde una biblioteca que **ejecuta `.aspx`** (sitio clásico con
  publicación o biblioteca de páginas). Si un `.aspx` se **descarga** en lugar de
  renderizarse, ese sitio no ejecuta ASP.NET y hay que publicar en una biblioteca de páginas.
- `sharePoint.siteUrl` configurada en `js/config.js` (obligatorio: dentro del iframe
  `_spPageContextInfo` puede no existir).

---

## ✅ Lo que quedó resuelto en la migración

| Problema | Causa | Solución aplicada |
|---|---|---|
| **«Sale sin estilos»** | Rutas absolutas `/SiteAssets/...` que no existían | Todas las rutas son **relativas**, igual que en el desarrollo |
| **«EnergÃ­a» (mojibake)** | Sin BOM, SharePoint servía el archivo como Latin-1 | `.aspx` guardados en **UTF-8 con BOM** |
| **Enlaces rotos** | Los 240 enlaces apuntaban a `.html` | Reescalados a `.aspx`; `js/env.js` normaliza los dinámicos |
| **Menú con nombres en minúscula** | El reemplazo no cubría la carpeta `pages/` | Patrones corregidos: `pages/Bombeo.aspx`, etc. |
| **REST devolvía 403** | Con `siteUrl` puesta se llamaba a `_api/` fuera de SharePoint | `SPApi.puedeConsultar()` bloquea esos casos |
| **Sin icono en la pestaña** | Nunca se declaró un favicon | `img/favicon.svg` + PNG de respaldo, enlazado en las 11 páginas |

### Cómo funciona `js/env.js`

Es el único punto que decide rutas. Traduce cualquier referencia antigua a la real:

```
pages/bombeo.html   →  pages/Bombeo.aspx
index.html          →  Inicio.aspx
../index.html       →  ../Inicio.aspx
pages/Documental.aspx  →  pages/Documental.aspx   (sin doble extensión)
```

Al cargar, reescribe los enlaces del DOM y aplica las clases `sp-env` / `sp-iframe`, que
ajustan la interfaz cuando la app corre dentro de SharePoint.

**Diagnóstico** (consola del navegador):

```javascript
APP_ENV.detalle()      // { modo, iframe, enPages, host, ruta }
SPApi.puedeConsultar() // true solo si está en SharePoint con siteUrl
```

---

## 🔧 Regenerar las páginas

Las páginas `.aspx` se generan desde una plantilla común con:

```powershell
powershell -ExecutionPolicy Bypass -File tools\generar-aspx.ps1
```

Requisitos que aplica el generador (no cambiar sin revisar):

1. **Rutas relativas** — no usa `<base>` ni rutas absolutas.
2. **UTF-8 con BOM** — sin BOM se rompen los acentos.
3. **Sin `.html`** — todos los `href` internos quedan en `.aspx`.

Si se agrega una página nueva: registrarla en `tools/generar-aspx.ps1` **y** en el mapa de
`js/env.js`. Ambos deben coincidir.

---

## 💾 Copias de seguridad (sin Git)

El equipo no tiene Git. Las copias viven en `snapshots/` como `.zip` fechados.

| Acción | Cómo |
|---|---|
| Copia rápida | `tools\snapshot.bat` (doble clic) |
| Copia completa (con `lib/` e `img/`) | `tools\snapshot.bat completo` |
| Ver copias | `tools\snapshot.bat list` |
| Copia automática al guardar | `tools\vigilar-cambios.bat` (dejar abierto) |

> ⚠️ En este equipo PowerShell está en **modo de lenguaje restringido** (política
> AppLocker): los scripts que usan métodos .NET (`New-Object`, `[System.IO.File]`,
> `Add-Type`, `[System.IO.Compression.ZipFile]`) **fallan**, incluido `tools/snapshots.ps1`.
> Alternativa que sí funciona (solo cmdlets):
>
> ```powershell
> $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
> $stage = Join-Path $env:TEMP ("snap_" + (Get-Random))
> New-Item -ItemType Directory -Path $stage | Out-Null
> foreach ($d in @('css','data','img','js','lib','pages','tools','DocExt')) {
>     if (Test-Path $d) { Copy-Item -LiteralPath $d -Destination $stage -Recurse -Force }
> }
> Get-ChildItem -File | Where-Object {
>     $_.Name -notmatch '\.zip$' -and $_.Name -ne 'desktop.ini' -and $_.Name -notlike 'tmp_*'
> } | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $stage -Force }
> Compress-Archive -Path (Join-Path $stage '*') `
>     -DestinationPath "snapshots\energia_${stamp}_v11.60.zip" -CompressionLevel Optimal -Force
> Remove-Item -LiteralPath $stage -Recurse -Force
> ```

**Snapshots disponibles** (esta migración):

| Archivo | Contenido |
|---|---|
| `energia_20261022-141336-antes-aspx.zip` | Código, antes de convertirlo a `.aspx` |
| `energia_20261022-141920-COMPLETO-antes-borrar-html.zip` | Completo, con los `.html` |
| `energia_20261022-143817-COMPLETO-antes-limpiar-docs.zip` | Completo, con los 4 documentos de contexto |
| `energia_20261104-110901-antes-migracion-DocActivosElectricos.zip` | Código, antes de migrar a `DocActivosElectricos` |
| `energia_20261104-131701_v11.61-post-arbol-documental-altura-real.zip` | **Completo** (115 archivos: código + `lib/` + `img/`), árbol documental cerrado en v11.61 |

> `snapshots/` **no** debe subirse a SharePoint: es respaldo de desarrollo.

---

## ⚙️ Configuración

Editar `js/config.js`:

```javascript
const CONFIG = {
    siteTitle: "Superintendencia de Energía",
    siteSubtitle: "Mina Cerrejón",

    entorno: {
        modo: "auto",              // "auto" | "local" | "sharepoint"
        paginaInicio: "Inicio.aspx"
    },

    sharePoint: {
        siteUrl: "https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia",
        appPath: "/SiteAssets/SitePages/energia-intranet",

        /* Biblioteca ÚNICA de activos: fotos + documentos.
           Dentro de ella cada sistema ocupa su propia carpeta. */
        activos: {
            biblioteca: "DocActivosElectricos",
            sistemas: {
                bombeo: {
                    raiz:       "Sistema de Bombeo",
                    fotos:      "Sistema de Bombeo/FotosSistemaBombeo",
                    documentos: "Sistema de Bombeo/DocSistemaBombeo"
                }
            },
            profundidadFotos: 4,
            concurrenciaFotos: 6
        },

        lists: {
            tajos: "BomTajos",
            lineasBombeo: "BomLineas",
            estaciones: "BomEstaciones",
            historialBombeo: "BomHistoricoOperacion",
            registrosForm: "738699cc-df7d-441e-b006-605bc9ad6137",
            curvasSecado: "BomCurvasSecado",
            noticias: "Actualidad",
            indicadores: "Indicadores",
            equipo: "Equipo",
            contactos: "Contactos",
            organigrama: "Organigrama"
        }
    },

    /* Curva de secado: rango por defecto y tajos con cota objetivo. */
    curvasSecado: {
        diasVistaInicial: 7,        // Día: últimos 7 días calendario, incluido hoy
        mesesVistaInicial: 3,
        sumideros: [ /* TABACO · LA-PUENTE · EWP · COMUNEROS */ ],
        tajosConCota: ["TABACO", "LA-PUENTE", "EWP", "COMUNEROS"]
    },

    mapa: { /* CRS, centro, LOD, escala, capas */ },
    sistemas: [ /* 4 sistemas, con page en .aspx */ ],
    quickAccess: [ /* accesos rápidos en .aspx */ ],
    tajos: [ /* 9 tajos; 8 con coordenada real WGS84 */ ],
    lineasBombeo: [ /* vacío: en producción manda BomLineas (SharePoint) */ ],
    estaciones: [ /* vacío: en producción manda BomEstaciones (SharePoint) */ ],
    geometria: {
        /* 15 recorridos confirmados: origen, bombas en orden de flujo y destino.
           Resuelven la correspondencia entre los esquemas (Bom1, Bom2…) y los
           códigos reales de BomEstaciones. */
        recorridos: [ /* TABACO ×3 · LA PUENTE ×3 · EMBALSE 140 ×3 · CRS ×4 · EWP ×2 */ ],
        corredores: [ /* trazos guía del KML y pistas paralelas */ ]
    }
};
```

---

## 🔌 Integración con SharePoint

### Listas

> Los nombres reales están en `CONFIG.sharePoint.lists`. Las columnas verificadas de
> `BomLineas` y `BomEstaciones` están más abajo, en el bloque del sistema de bombeo.

| Lista | Estado |
|---|---|
| `BomLineas` | ✅ **Creada y leída** — 105 filas verificadas (2026-11-12) — `SPApi.getLineasBombeo()` |
| `BomEstaciones` | ✅ **Creada y leída** — 34 bombas verificadas (2026-11-12) |
| `BomTajos` | ✅ Leída — define coordenadas y centro de cada tajo |
| `BomHistoricoOperacion` | ✅ Leída — histórico diario **legado** (octubre 2026 y anteriores) |
| `BomRegistrosForm` | ✅ Leída — registro diario **nuevo** (noviembre 2026+), lo alimenta Power Automate |
| `BomCurvasSecado` | ✅ Leída — curvas de secado por sumidero y fecha |
| `DocActivosElectricos` (biblioteca) | ✅ Implementada — fotos y documentos |
| `Actualidad`, `Indicadores`, `Equipo`, `Contactos`, `Organigrama` | ⚠️ Declaradas, sin implementar |

> ⚠️ **Nombres obsoletos que ya NO existen:** `LineasBombeo`,
> `EstacionesBombeo`, `HistorialDisponibilidadBombeo`, `BomHistorial`.
> Las listas vigentes usan el prefijo `Bom` (`BomLineas`, `BomEstaciones`) y
> `BomHistoricoOperacion` para el histórico legado. Si se encuentra una referencia
> a los nombres antiguos en documentación externa, es anterior a la migración.

### Doble fuente del histórico (v12.85)

El histórico de operación se lee de **dos listas** y se fusiona en `js/sharepoint-api.js`:

| Lista | Periodo | Identifica la estación por | Origen |
|---|---|---|---|
| `BomHistoricoOperacion` | ≤ 2026-10-31 | **código de bomba** (`B1-5000333`) | formulario anterior |
| `BomRegistrosForm` | ≥ 2026-11-01 | **código de estación** (`ESTA149`) | Power Automate + Forms |

La frontera está en `CONFIG.historico.corteListaNueva` (`"2026-11-01"`).

```
getHistoricoUnificado(estacionId)      getEstadosVigentesUnificados()
        ├── getHistoricoOperacion()            ├── getEstadosVigentes()
        └── getHistoricoForm()                 └── getHistoricoForm()
                    ↓
        mismo shape → app.js sin cambios
```

**Por qué no se migraron los 375 registros legados:** el histórico de octubre usa
tajos `CRS` y `EMBALSE 140` (que el catálogo del formulario no tenía) y dos de esas
bombas hoy están en taller, así que asignarles la estación de hoy reescribiría la
historia. Se optó por lectura doble y cero pérdida de datos.

> **Hallazgo operativo:** la lista nueva **no responde a `getbytitle`** (404) porque
> su nombre visible contiene una errata sin tilde (`operacin`). En `CONFIG` se
> referencia por **GUID** y `getListItemsPaged` detecta el GUID con `RE_GUID`,
> construyendo `lists(guid'…')` en lugar de `lists/getbytitle('…')`.

**Traducción estación → bomba:** `data/estaciones-bombas.json` (generado desde
`EstacionesBombas.csv`, 171 estaciones). `getHistoricoForm()` traduce `ESTA149` →
`5000333` para que el cruce con `BomEstaciones.Title` siga funcionando.

**Deduplicación:** si hay dos filas de la misma estación en la misma fecha (reenvío
manual del formulario), gana el `ID_ENVIO` más reciente. Las horas **no se suman**.

**Horas como texto:** `HORAS_OPERACION`, `HORAS_STANDBY` y `HORAS_DOWN` son `Text`
en SharePoint para no romper el flujo de Power Automate. Se parsean con `horasDe()`,
que acepta `"7"`, `"7,5"`, `"7.5"`, `""` y descarta basura devolviendo `0`.

**Significado de los códigos:** se documenta una sola vez en
`CONFIG.historico.codigosMotivo`, con los 16 códigos de la hoja «Códigos ST» del
reporte operativo. **Es una sola tabla**, no dos: en el formato de campo el
mismo número significa lo mismo en Standby y en Down (`23` = POR SISTEMA en
ambos). Mantener copias separadas fue justo lo que dejó media tabla vacía.

| Código | Descripción |
|---|---|
| 3 | Código no catalogado |
| 13 | IMPELER SUELTO |
| 14 | FALLA EN EL SISTEMA VENTURI |
| 15 | BAJA POTENCIA |
| 16 | NO ENCIENDE |
| 17 | ALTA TEMPERATURA |
| 18 | DAÑO EN CORREAS |
| 19 | ALTA VIBRACION |
| 20 | NO BOMBEA |
| 21 | BAJA PRESION |
| 22 | BOMBA NO ARRANCA |
| 23 | POR SISTEMA |
| 24 | NIVEL |
| 26 | INSTALACIÓN |
| 30 | ACCESO |
| 31 | COMBUSTIBLE |

Tres reglas de presentación (v13.2):

| Caso | Qué se muestra | Por qué |
|---|---|---|
| Código en la tabla | Su descripción | Es el dato útil para el operador |
| Código **no** catalogado | `Código no catalogado` | Se ve que falta el catálogo, en vez de quedar en blanco y parecer un fallo de carga |
| Sin código (vacío o `0`) | `Sin código` | `0` es el relleno por defecto del formato, no un motivo |

> **Bug corregido (v13.2):** las causas de **Down** se pintaban con
> `descripcionStandby` en vez de `descripcionDown`. Con `COD_DOWN` vacío el
> resultado era una fila de Down sin ninguna descripción. Corregido en
> `acumuladoHistorico`.

> **Dato pendiente del origen, no del código:** `COD_DOWN` llega **vacío en
> todas las filas** del histórico cargado (octubre y noviembre). Las horas Down
> existen, el código no. Mientras el formulario no lo capture, esas causas se
> verán como `Sin código`; no es un problema del catálogo.

### El histórico manda el estado de las bombas (v12.89, 23/11/2026)

`BomEstaciones.Estado` era un dato **manual que se quedaba viejo**: nadie lo
actualizaba cuando el operario reportaba. Ahora el registro diario manda y la
lista es solo el respaldo.

```
             ¿BomRegistrosForm tiene registro para esta bomba?
                            │
              ┌─────────────┴─────────────┐
             sí                          no
              │                           │
   se usa ESE estado          se respeta BomEstaciones.Estado
   (+ EstadoFecha)                    (respaldo)
```

La regla vive en `getEstacionesBombeo()`, que combina las dos lecturas:

```javascript
Promise.all([
    getListItemsResiliente(CONFIG.sharePoint.lists.estaciones, select),
    getUltimoEstadoPorBomba()          // última fila por BOMBA
]).then(([items, ultimos]) =>
    items.filter(...).map(item => aplicarUltimoEstado(item, ultimos))
);
```

**`getUltimoEstadoPorBomba()`** devuelve `{ "5000325": { estado, fecha, idEnvio, itemId } }`.
Se queda la primera aparición por bomba con el orden `FECHA_CAPTUTA desc` y, si
hay dos envíos el mismo día, gana el `ID` mayor — así el resultado no depende del
orden de llegada.

**Homologación de estados.** Las dos listas no hablan igual:

| `BomRegistrosForm` (Choice) | `BomEstaciones` (texto) | Clave interna |
|---|---|---|
| `Operativo` | `operativo` | `operativo` |
| `Down` | `down`, `fuera-servicio`, `no disponible` | `down` |
| `Standby` | `standby`, `alerta` | `standby` |
| — | `en proceso`, `disponible` | igual |

Sin `normalizarEstadoBomba()` el color del mapa no encontraría la clave, porque
`"Operativo"` ≠ `"operativo"`.

**Código de bomba desde el `Title`.** `BomEstaciones` mezcla tres formatos y
`codigoBombaDeTitulo()` los resuelve todos:

```
B1-5000333  -> 5000333     (prefijo de nivel)
5000281     -> 5000281     (código limpio)
5000018-1   -> 5000018-1   (guion del código compuesto, se conserva)
BOM-22      -> ""          (marcador de ejemplo, sin código)
```

**Degradación segura.** La lectura del histórico va con `.catch` propio: si falla,
`getEstacionesBombeo()` devuelve el mapa con los estados de la lista en lugar de
quedarse sin bombas.

**Resultado medido en la lista real (34 estaciones):**

| Origen del estado | Estaciones |
|---|---|
| `EstadoOrigen: "formulario"` (histórico manda) | **15** |
| `EstadoOrigen: "lista"` (respaldo) | **19** |

Ejemplos verificados: `B1-5000333` pasa de `operativo` (lista) a **`standby`**
(último reporte del 25/10); `5000281` a **`standby`** (reporte del 20/11).
Las 8 `BOM-nn` y las 4 sin histórico conservan su estado de la lista.

### Carga de noviembre 2026 en `BomRegistrosForm` (24/11/2026)

Se subió el histórico del **1 al 21 de noviembre de 2026** desde
`DocExt/Reporte_Operativo_Bombas_Consolidado.xlsx` (hoja «Reporte diario»).

| Concepto | Valor |
|---|---|
| Filas del Excel | 2 457 |
| Duplicados exactos descartados | 21 (`5000309` en ANNEX, 1–21 nov) |
| **Registros cargados** | **2 436** = 116 combinaciones bomba-tajo × 21 días |
| `ID_ENVIO` | `MIG-NOV26` |
| `ID_REGISTRO` | `MIG-NOV26-REG-0001` … `2415` (se corrigió el prefijo, el Excel traía `MIG-OCT26`) |
| Octubre (`MIG-OCT26`) | **intacto**, 375 filas |

**Verificado contra la lista después de cargar:** 2 436 filas, 21 días con
**exactamente 116 registros cada uno**, 2 436 `ID_REGISTRO` únicos, octubre
sigue en 375. La app ya lee el estado del **21-nov** en 22 de las 34 bombas.

**Decisiones aplicadas**

| Tema | Decisión |
|---|---|
| `5000318` en LA PUENTE y TABACO | Se cargaron **ambos** (reporta en los dos) |
| `SUM 831` | → **`TAJO 831`** (105 filas) |
| `ESTACION` | **vacío** en las bombas sin código `ESTA` |
| `COD_STANDBY` 30 / 31 | Se **agregaron al Choice** (ACCESO / COMBUSTIBLE, según la hoja «Códigos ST») |
| 1 fila con `COD_STANDBY = 3` | Se envía **vacía** (el 3 es código Down, no de standby); las horas se conservan |
| `COD_DOWN` | Vacío: el Excel no asigna motivo a las 139 filas Down |

**Respaldos**

| Archivo | Contenido |
|---|---|
| `data/respaldo-octubre-antes-noviembre-20261124.csv` | Las 375 filas de octubre antes de la carga (376 líneas con cabecera) |
| `data/noviembre-preview.json` | Las 2 457 filas crudas ya normalizadas |
| `data/noviembre-payload/lote-01…10.json` | Los 2 436 registros enviados |
| `data/noviembre-payload/_descartados.json` | Los 21 duplicados, con su fila de origen |

**Herramientas**

```powershell
# Lee y valida el Excel (no escribe en SharePoint)
powershell -ExecutionPolicy Bypass -File tools\leer-reporte-noviembre.ps1

# Genera el payload por lotes (no escribe en SharePoint)
powershell -ExecutionPolicy Bypass -File tools\preparar-noviembre.ps1 -Tajo5000318 "ambos"
```

> **Lección técnica.** En el XML de un `.xlsx` una celda vacía se serializa
> autocerrada (`<c r="G3" s="5"/>`). Un patrón que solo acepte `<c …>…</c>` se
> «come» la celda siguiente y **desplaza todas las columnas**: el `Tajo` salía
> vacío y la fecha aparecía en `COD_DOWN`. Hay que usar
> `<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)`.

> **Límite de REST.** `…/items` **no acepta inserción masiva** en este tenant:
> `$batch` rechaza `results` y `__metadata`. Fueron 2 436 `POST` individuales,
> con `X-RequestDigest` de `/_api/contextinfo` (vale 30 min).

### `BomHistoricoOperacion` eliminada del sitio (v12.89)

La lista fue **borrada físicamente** el 23/11/2026, no solo retirada del código.

| Verificación previa | Resultado |
|---|---|
| Filas en `BomRegistrosForm` con `ID_ENVIO = MIG-OCT26` | **375** |
| Filas en `BomHistoricoOperacion` | **375** |
| Horas operación | **2 120** = 2 120 |
| Horas standby | 6 218,5 ≈ **6 219** |
| Horas down | 663,5 ≈ **664** |
| Filas con estado | **375** = 375 |

Respaldo conservado en `data/historico-operacion-export.json` (375 filas, 15/11/2026).
Tras el borrado: `getbytitle('BomHistoricoOperacion')` → **404**, y
`BomRegistrosForm` sigue con **380** filas.

> **Ojo con el borrado por REST (lección del 20/11):** en este tenant borrar
> elementos por REST **no deja rastro en la papelera**. Exportar antes.



`BomHistoricoOperacion` **salió del código**. El histórico se lee de una sola lista:

```
"Registro diario de horas de operación, standby y paradas down
 de equipos de bombeo por tajo"
        ↓
CONFIG.sharePoint.lists.registrosForm
        ↓  GUID 738699cc-df7d-441e-b006-605bc9ad6137
getHistoricoForm()  →  getHistoricoUnificado()
        ↓
acumuladoHistorico() → KPIs Uso / Horas operando / standby / down
```

**Paridad verificada** antes de retirar la lista legada:

| Métrica | `BomHistoricoOperacion` | `BomRegistrosForm` (MIG-OCT26) |
|---|---|---|
| Filas | 375 | **375** |
| Horas operación | 2 120 | **2 120** |
| Horas standby | 6 218,5 | **6 219** |
| Horas down | 663,5 | **664** |
| Días cubiertos | 25 (1–25 oct) | **25** |
| Códigos standby | 375 | **375** |
| Códigos down | 0 | **0** |

La diferencia de 0,5 h en standby/down es redondeo de la migración, no pérdida.

**Eliminado de `sharepoint-api.js`:**

| Función | Motivo |
|---|---|
| `getHistoricoOperacion()` | leía la lista legada |
| `getEstadosVigentes()` | ídem |
| `getHistorialBombeo()` | esquema semanal antiguo, nunca se llamaba |
| `CONFIG.historico.corteListaNueva` | ya no hay dos listas que separar |

`getHistoricoUnificado()` y `getEstadosVigentesUnificados()` **se conservan** como
nombres de la API pública (app.js los llama), pero ahora delegan en
`getHistoricoForm()`.

#### Bug corregido: filas colapsadas al deduplicar

La clave de deduplicación era `ESTACION|fecha`. Cuando Power Automate escribe
varias filas **sin `ESTACION`** (solo con `BOMBA`), todas caían en la misma clave
`"|2026-11-20"` y **4 de 5 filas se perdían** en el envío de prueba nº 39.

Ahora la clave es `(ESTACION || ID_REGISTRO)|fecha`: el `ID_REGISTRO` solo entra
como respaldo cuando falta la estación.

#### Bug corregido: fila huérfana sin estación

Si el envío trae `BOMBA` pero no `ESTACION`, la fila no cruzaba con ninguna ficha.
Se añadió `estacionDeBomba()` (índice inverso `bomba → ESTAxxx` construido a partir
de `data/estaciones-bombas.json`). Verificado:

```
5000325 → ESTA141    5000066 → ESTA048
5000073 → ESTA011    5000281 → ESTA092
```

> **Nota sobre el nombre de la lista:** el título visible contiene la errata
> `operacin` (sin tilde). Por eso se referencia por **GUID**; `getbytitle`
> devuelve 404.



Cuatro cambios pedidos por el cliente sobre la visual del histórico:

| Antes | Ahora | Motivo |
|---|---|---|
| KPI **Disponibilidad** | KPI **Uso** | «Disponibilidad» se confundía con la disponibilidad eléctrica corporativa. El cálculo no cambió: `horasOperando / horasTotales`. |
| Gráfico **Disponibilidad (%)** | Gráfico **Uso (%)** | Incluye el título del panel, la leyenda, el tooltip y el `aria-label`. |
| Metadato **Altitud · -66.3 msnm** | eliminado | Dato retirado de la ficha por decisión del cliente. El nivel (`-60 N`) se conserva. |
| **hace 26 d · Emel Garcia** | **hace 26 d** | La columna `Responsable` fue eliminada de la lista. La ficha ya no muestra ningún dato de identidad. |

> ⚠️ **Este cambio se revirtió en v12.94.** `horasOperando / horasTotales` no es
> uso: es una mezcla de disponibilidad y uso que no cuadra con ninguna de las dos
> fórmulas de la gerencia. Desde v12.94 conviven **ambas** cifras: la tarjeta
> **Disponibilidad** (`(op+sb)/total`) se añadió **arriba** de **Uso**
> (`op/(op+sb)`), y el gráfico de tendencia sigue graficando **Uso**, que es lo
> que siempre dibujó. Ver
> [Indicadores de un equipo y de una línea](#indicadores-de-un-equipo-y-de-una-línea-v1294v1295).


> **La cédula NO se muestra en la ficha.** La columna `CEDULA` existe en
> `BomRegistrosForm` (hoy vacía) y ocupa la posición que dejó `RESPONSABLE`, pero
> es para uso de la **lista**, no de la ficha: el cliente pidió explícitamente no
> exponerla en «Último reporte del formulario».

#### Bug corregido: `$select` con columnas inexistentes

`getHistoricoForm()` pedía `CAMBIO_BOMBA` y `BOMBA_NUEVA`, columnas **eliminadas**
de `BomRegistrosForm`. SharePoint respondía **400** y el `.catch(() => [])` lo
absorbía: el histórico del formulario aparecía vacío sin ningún error visible.

Regla: **el `$select` solo puede nombrar columnas que existan**. Si se borra una
columna en SharePoint hay que quitarla también del `$select`, o toda la lectura
falla en silencio. La bomba ahora sale de `BOMBA` y, si viene vacía, del mapa
`ESTAxxx → código`.

### Migración del histórico legado (2026-11-18)

Los 375 registros de octubre se copiaron a `BomRegistrosForm` para unificar la
consulta. Esquema de identificadores:

| Columna | Valor | Por qué |
|---|---|---|
| `ID_ENVIO` | `MIG-OCT26` | constante; los `responseId` de Forms son numéricos, así que un prefijo alfabético nunca colisiona |
| `ID_REGISTRO` | `MIG-OCT26-<Title viejo>` | único, idempotente y trazable al registro original |

| Dato | Valor |
|---|---|
| Filas migradas | **375 / 375** (0 errores) |
| Rango de fechas | 2026-10-01 → 2026-10-25 |
| Tajos | TABACO 226 · EMBALSE 140 75 · CRS 74 |
| Estados | Standby 208 · Operativo 149 · Down 18 |
| Sin bomba / sin estación | **0 / 0** |
| `CAMBIO_BOMBA` | `No` en todas (no hubo cambio reportado) |

Reglas aplicadas por `tools/migrar-historico.ps1`:

1. `BOMBA` = `Estacion` viejo sin prefijo de nivel (`B1-5000304` → `5000304`).
2. `ESTACION` = resuelta por bomba contra `data/estaciones-bombas.json`.
3. `TAJO` = el **histórico**, no el actual del CSV (el hecho ocurrió donde ocurrió).
4. `FECHA_CAPTUTA` normalizada de `T00:00:00Z` a `T05:00:00Z` (UTC-5, mismo criterio
   que el flujo) para que no se muestre el día anterior.
5. `OBSERVACIONES` = `Comentario` viejo; si la bomba hoy está en taller se añade
   ` - [MIGRADO] Bomba hoy en TALLER (ESTAxxx)`.
6. `COD_STANDBY` / `COD_DOWN` solo si el valor está entre las 8 opciones válidas.

> Los tajos `CRS` y `EMBALSE 140` se agregaron a los choices de `TAJO` (12 en total).
> El formulario sigue ofreciendo solo 10; las 2 extra existen para el histórico.

Respaldo congelado previo a la migración: `data/historico-operacion-export.json`
(375 filas). Log de la normalización: `data/migracion-log.json`.

### Biblioteca `DocActivosElectricos`

Toda la evidencia gráfica y documental vive en **una sola biblioteca**. Dentro de ella
cada sistema ocupa su propia carpeta raíz:

```
DocActivosElectricos/
  Sistema de Bombeo/
    FotosSistemaBombeo/     <- fotografías  (TAJO / TAJOBn / B1-L2 / foto.jpg)
    DocSistemaBombeo/       <- documentación del sistema
```

Rutas relativas al servidor:

```
/sites/colmnm365superintendenciaenergia/DocActivosElectricos/Sistema de Bombeo/FotosSistemaBombeo
/sites/colmnm365superintendenciaenergia/DocActivosElectricos/Sistema de Bombeo/DocSistemaBombeo
```

`FotosSistemaBombeo` y `DocSistemaBombeo` son **carpetas**, no bibliotecas. Los enlaces
con `Forms/AllItems.aspx`, `id`, `viewid` y `npsAction` son vistas de navegación y **no**
se usan como ruta de carpeta ni como origen de imágenes.

**Contrato de la capa REST** (`js/sharepoint-api.js`):

| Función | Devuelve |
|---|---|
| `bibliotecaActivos()` | Nombre de la biblioteca |
| `raizActivos(sistemaId, tipo)` | Ruta relativa a la biblioteca (`"Sistema de Bombeo/FotosSistemaBombeo"`) |
| `rutaServidorActivos(rutaRelativa)` | Ruta relativa al servidor (con `/sites/...`) |
| `getFotosTajo(tajoId, sistemaId)` | Panorámicas en la raíz de la carpeta del tajo |
| `getFotosNivel(tajoId, nivel, sistemaId)` | Panorámicas del banco/nivel |
| `getFotosBomba(id, tajo, nivel, lineaId, sistemaId)` | Fotos de una bomba concreta |
| `getDocumentosCarpetas(sistemaId, subruta)` | Subcarpetas de la raíz documental |
| `getDocumentosArchivos(sistemaId, subruta)` | Archivos de una carpeta |
| `invalidarFotos(sistemaId)` | Descarta la caché de fotos |

**Notas de implementación**

- Las fotos se **recorren** desde su raíz (no se listan los items de la biblioteca),
  así que `DocSistemaBombeo` y los demás sistemas no se mezclan nunca.
- La ruta de cada archivo se calcula **relativa a la raíz de fotos** antes de indexarla;
  de lo contrario el nombre de la carpeta contenedora se tomaría por un tajo.
- Toda consulta **sigue `__next`**: `$top=500` no garantiza recuperar todo.
- Una carpeta **vacía es un resultado válido**. No hay respaldo automático a las
  bibliotecas antiguas: eso ocultaría una migración incorrecta.
- Se distinguen cuatro estados: carpeta vacía, carpeta inexistente (404), sin permisos
  (403) y error de conexión.

**Contrato `BomCurvasSecado`:** `Title`, `Tajo`, `Fecha`, `NivelM`, `CotaObjetivoM`,
`Fuente`.

> Los contratos vigentes de `BomLineas` y `BomEstaciones` están en la sección
> **«Contrato real de las listas del sistema de bombeo»**, más abajo. Los nombres
> `LineasBombeo`, `EstacionesBombeo` e `HistorialDisponibilidadBombeo` son anteriores
> a la migración y ya no existen.

### Regla de oro

Toda llamada REST vive **solo** en `js/sharepoint-api.js`. `app.js` nunca construye URLs
`_api/`. SharePoint es la autoridad de permisos: el JavaScript solo adapta la interfaz.

### Contrato real de las listas del sistema de bombeo

Verificado contra SharePoint el **2026-11-12**. Columnas internas que el código lee:

**`BomLineas`** — `Title` (identificador de línea), `Nombre`, `Tajo`, `Estado`,
`DiametroPulgadas`, `LongitudM`, `CaudalM3h`, `Material`, `Disponible`, `Geometria`
(array plano `[[lng,lat],…]` como texto), `FlujoDireccion`, `Niveles`,
`FechaActualizacion`.

> ⚠️ **`Origen` en `BomLineas` NO es el origen hidráulico.** Es la procedencia de la
> geometría (`«Plano CAD (KMZ)»`). El origen y el destino del recorrido viven en
> `CONFIG.geometria.recorridos`. No confundir ambos campos.

**`BomEstaciones`** — `Title` = **código real de la bomba** (p. ej. `B1-5000304`,
`BOM-30`, `5000272`); `Nombre` (descriptivo, p. ej. «Estación Tabaco B1 -180 N»);
`LineaId` (**asociación bomba → línea**, clave para resolver los esquemas); `Tajo`;
`Estado`; `TipoEstacion`; `Latitud`; `Longitud`; `PosicionM`; `Nivel`; `Equipo`;
`AltitudM`; `Indicador`; `Aproximado`; `FechaActualizacion`.

**`BomTajos`**, **`BomHistoricoOperacion`**, **`BomCurvasSecado`** — ver
`tools/LISTAS-SHAREPOINT.txt`.

### Geometría de tuberías (archivo GeoJSON)

Las tuberías **no** vienen de una lista, sino de **un archivo GeoJSON**:

```
SiteAssets/SitePages/energia-intranet/data/Tuberia.geojson
```

> **¿Por qué un archivo y no una lista?** Una línea del CAD ocupa hasta **99.832
> caracteres** y SharePoint limita cada celda de texto multilínea a **63.999**. Con
> lista, 3 de las 71 líneas se truncarían.

| Dato | Valor |
|---|---|
| Líneas | 71 (14 capas del CAD) |
| Puntos | 24.175 |
| Longitud | ~92 km |
| Formato | GeoJSON `LineString`, `[lng, lat]` a 6 decimales |
| Tamaño | 597 KB (optimizado) |
| Atributos | `capa`, `handle`, `entidad` |

**Cómo se dibuja:** el archivo aporta el **trazado real** en **cian `#00E0FF`** con halo
oscuro `#0A2233` (trazo **sólido**: sobre imagen satelital un punteado se pierde), como
**referencia**. Encima se superponen las **líneas operativas** de la lista
`BomLineas`, que traen estado, diámetro y **flujo animado** — el motor actual se mantiene
intacto.

Para actualizar el trazado: se sube el GeoJSON nuevo a `data/` y la app lo toma en la
siguiente carga (no hay que regenerar nada).

Configuración en `js/config.js` → `geometria.tubo` y `geometria.capas` (capa del CAD → tajo).

---

## 🗺️ Mapa operacional

**Leaflet 1.9.4 local** (`lib/leaflet/`), WGS84/EPSG:3857. Sin CDN.

- **Tajos:** 8 con coordenada real (Tajo 831 `[POR DEFINIR]`, sin punto).
- **LOD** (`CONFIG.mapa.lod`): tajos 0 · líneas 13 · estaciones 14 · niveles 14 ·
  etiquetas 15 · paralelos 16.
- **Escala:** `clamp(minPx, maxPx, base · 2^((zoom − zoomRef) · k))`, publicada como
  `--map-scale`.
- **Estados:** verde `#30903A` disponible · naranja `#F28C28` mantenimiento/alerta ·
  rojo `#BC3D17` falla · gris `#6c757d` **solo** «sin datos».
- **Datos:** las líneas y bombas reales vienen de **`BomLineas` (105 filas)** y
  **`BomEstaciones` (34 filas)** vía SharePoint REST. **No hay archivo de datos de
  ejemplo**: `js/demo-data.js` se retiró y si la lista falla el mapa se queda sin
  puntos, no con datos ficticios.
- **Modo trazado:** `pages/Bombeo.aspx?trazar=1` dibuja líneas y estaciones con snap,
  exporta/importa JSON compatible con la lista `BomLineas`.

### Terminología visible del mapa (v12.41)

| Antes | Ahora |
|---|---|
| «Estaciones» (menú Capas, secciones, contadores) | **«Bombas»** |
| «Estaciones y bombas» | **«Bombas del recorrido»** |
| «Estaciones de esta línea» | **«Bombas de esta línea»** |
| «Tubería / Tuberías» | **«Línea de bombeo / Líneas de bombeo»** |

Los nombres **internos** (`BomEstaciones`, `LineaId`, `operationalMapState.stations`,
`data-total-estaciones`, `CONFIG.estaciones`) **no se renombran**: cambiarlos rompería
las integraciones con SharePoint. Solo cambia lo que se lee en pantalla.

### Tiles externos

Si TI los bloquea, el mapa cae al fondo neutro con aviso. Dominios a autorizar:
`server.arcgisonline.com` y `*.tile.openstreetmap.org`.

### Contador del filtro de estado (v12.63)

**El aviso emergente ya no existe.** Se retiró a petición del usuario: el toast tapaba el
mapa justo cuando se está eligiendo el estado, y el recuento ya está en las tarjetas KPI del
encabezado, que se actualizan con el mismo filtro.

**Los botones del rail tampoco llevan número.** Ahora dicen solo
`Todos · Operativo · Standby · Down · En proceso`. El número pegado al nombre se leía como
parte de la etiqueta («Operativo 20») y duplicaba las tarjetas KPI.

El filtrado en sí **no cambió**: sigue dejando en el mapa y en el árbol solo las líneas y
bombas del estado elegido, y encuadra lo que coincide.

**Qué contaba el 91 y por qué estaba mal**

El aviso eliminado usaba `getFilteredLines().length`, es decir las **filas** de `BomLineas`
que pasaban el filtro. Ese número sumaba tres cosas que no son «líneas de bombeo»:

| Causa | Cuánto aportaba |
|---|---|
| **Pistas, no líneas.** Una tubería con varias bombas en serie se guarda como un tramo por bomba: Tabaco son 9 filas (`LIN-1-B1`…`LIN-3-B3`) para solo 3 tuberías. | 105 filas → 105 «líneas» |
| **Líneas sin bomba.** 71 de las 105 filas no tienen ninguna bomba asignada en `BomEstaciones`. Su `Estado` es un relleno («disponible») que nunca cambia, así que entraban en «Operativo» sin que nadie las hubiera puesto operativas. | 71 |
| **Trazados de referencia y capas derivadas.** Contornos, guías y elementos de animación que se dibujan como líneas pero no son tuberías; varios comparten geometría exacta. | 11 grupos con geometría idéntica |

Con eso, «Operativo» devolvía **91** sobre un universo de 105, cuando las bombas operativas
son **20**. El número describía una red que no existe.

**Regla que quedó implementada**

Aunque el aviso ya no se muestra, la función sigue disponible por si se necesita el dato
(`getLineasUnicasPorEstado()`). Cuenta por **identificador único de línea de bombeo**,
partiendo de las **bombas** que cumplen el filtro —lo único que el filtro puede discriminar,
porque el estado de una línea lo manda su bomba:

1. Universo = bombas que pasan el filtro de estado.
2. Cada bomba aporta la línea a la que está anclada (`lineaId`). Una línea **sin bomba no
   puede estar operativa**: no entra.
3. Las pistas declaradas en `CONFIG.geometria.corredores[].grupos` son **una sola línea
   física**: cuentan como el id del grupo (`TABACO-L1`), no como tres.
4. Se deduplica con un `Set`: ninguna capa auxiliar, flecha, contorno ni trazo de referencia
   puede inflar el total.

Funciones: `getBombasFiltradas()`, `getLineasUnicasPorEstado()`, `idLineaFisica()`,
`mapaGruposLinea()` en `js/app.js`.

**Cálculo con los datos reales de SharePoint**

| Filtro | Bombas | Líneas únicas |
|---|---:|---:|
| Todos | 34 | — |
| Operativo | 20 | 16 |
| Standby | 0 | 0 |
| Down | 3 | 1 |
| En proceso | 11 | 11 |

Las 20 bombas operativas se reparten en 16 líneas porque **6 bombas de Tabaco son 2
tuberías**: `LIN-2-B1/B2/B3` forman `TABACO-L2` y `LIN-3-B1/B2/B3` forman `TABACO-L3`.
20 − 6 + 2 = **16**. En «Down» las 3 bombas caídas pertenecen a la misma tubería de Tabaco,
por eso queda **1** línea: si cae una bomba de un tramo, la línea física entera cuenta como
afectada.

### Escala de trabajo del mapa: 100 m (v12.67)

`CONFIG.mapa.zoomEscalaMetros = 100`. Es la escala del **tajo**, la **bomba** y el
**recentrado**:

| Acción | Comportamiento |
|---|---|
| Clic en el marcador de un tajo | Centra y aplica zoom de **100 m** |
| Clic en el nombre del tajo | Idem |
| Filtro lateral de tajo | Idem |
| Clic en una bomba | Centra en sus coordenadas con **100 m** |
| **Filtro lateral de estado** | **Encuadra lo filtrado** — ver sección siguiente |

**Nunca se usa `flyToBounds` para decidir el zoom de un tajo ni de una bomba.** Ahí el
conjunto es un punto o un polígono y el encuadre automático desacertaba. El polígono y los
niveles aportan **solo el centro**; el zoom lo manda la escala.

**Duración del vuelo: 1,8 s** (`CONFIG.mapa.duracionVuelo`, antes 0,9 s). Centralizada en
`duracionVuelo()` y aplicada a tajo, bomba, filtro y recentrar, para que todos los
desplazamientos tengan el mismo ritmo. Con 0,9 s el salto entre tajos alejados mareaba.

**Precisión de la escala**

Leaflet no dibuja cualquier longitud: elige de una lista fija (`100, 200, 500, 1000, 2000…`
m) la mayor que cabe en el ancho de su barra. `zoomParaEscalaMetros()` prueba el zoom
calculado y sus dos vecinos, replica la elección de Leaflet para cada uno
(`escalaRotuladaPorLeaflet()`) y devuelve el que rotula el valor más cercano al pedido. Así
la barra marca **100 m** de verdad y no 50 m.

| Acción | Escala resultante |
|---|---|
| Clic en marcador Tabaco | **100 m** |
| Clic en marcador Oreganal | **100 m** |
| Clic en marcador Tajo 100 | **100 m** |
| Vuelo completo desde vista general | 1 km → **100 m** en ~1,3 s |

---

## 🔍 Filtro de estado: encuadre propio (v12.79)

Los dos filtros laterales hacen cosas **distintas** a propósito:

| Filtro | Acción sobre el mapa | Zoom |
|---|---|---|
| **Tajo** | Solo navega, **no oculta** | Fijo **100 m** |
| **Estado** | **Oculta y encuadra** lo que coincide | **El máximo que cubra el conjunto**, acotado |

### Por qué el filtro de estado no usa la escala fija

Aplicar 100 m a «Operativo» (bombas repartidas por toda la mina) dejaba el mapa mirando una
esquina con casi todo lo filtrado fuera de pantalla. Aquí el objetivo es el contrario: **que
lo filtrado llene la vista**.

### Los dos topes

```js
CONFIG.mapa.filtroEstado = {
    modo: "encuadrar",     // "escala" revierte al comportamiento anterior
    paddingPx: 48,
    zoomMax: 17,           // TECHO de acercamiento
    escalaMaxMetros: 1000, // PISO de alejamiento: nunca más de 1 km
    duracion: 1.4
};
```

| Tope | Qué evita | Valor |
|---|---|---|
| `zoomMax` | Que una sola bomba o una línea corta se amplíen hasta pixelar el satélite | **17** |
| `escalaMaxMetros` | Que un conjunto disperso aleje el mapa hasta 3 km y se pierda de vista | **1 km** |

`escalaMaxMetros` se expresa en **metros de la barra de escala**, no en zoom: así el límite se
lee igual que la barra del mapa. Se traduce con `zoomParaEscalaMetros()`, que ya replica cómo
rotula Leaflet su barra, de modo que límite y barra coinciden.

### Centro compartido y conjunto localizado (v12.80)

**Disponible**, **Standby** y **En proceso** se centran en el **mismo punto**; solo cambia el
zoom. Así se comparan estados sin que la vista salte de un extremo de la mina al otro.

```js
centroCompartido: {
    lat: 11.08829,
    lng: -72.6265,
    soloEstados: ["operativo", "standby", "en proceso"],
    spanMinMetros: 3000
};
```

El centro es el del rectángulo de **En proceso** (11 bombas repartidas por EWP, Tabaco, CRS y
La Puente): es el conjunto más disperso y el que mejor representa la distribución real.

| Estado | Centro | Zoom | Barra |
|---|---|---|---|
| Disponible | **compartido** `11.08829, -72.6265` | 13 | 1 km |
| Standby | **compartido** `11.08829, -72.6265` | 13 | 1 km |
| En proceso | **compartido** `11.08829, -72.6265` | 13 | 1 km |
| **Down** | propio `11.13405, -72.56591` | 14 | 500 m |

**Down queda fuera del centro compartido** (`soloEstados`): sus 3 bombas están concentradas en
Tabaco, y llevarlo al centro general lo dejaría descentrado y con menos zoom del necesario.

#### La excepción: conjunto localizado

El centro compartido se aplica **solo cuando lo filtrado está repartido**. Si la diagonal del
rectángulo es menor que `spanMinMetros` (3 km), el conjunto se considera **localizado** y se
centra en él mismo, igual que hace Down. Sin esta regla, un único tramo en standby se vería
perdido dentro de una vista de 1 km.

#### ¿Detecta un solo tramo en standby?

**Sí.** Verificado en SharePoint inyectando estados en memoria (y recargando después para
restaurar los datos reales):

| Caso | Bombas en standby | Centro | Zoom | Barra |
|---|---|---|---|---|
| **Un solo tramo** (`B1-5000304`, Tabaco L1) | 1 | **la propia bomba** `11.12081, -72.5728` | **17** | **100 m** |
| Dos tramos separados (Tabaco + CRS) | 2 | compartido `11.08829, -72.6265` | 14 | 500 m |

Con un solo tramo se enfoca exactamente como Down: centrado en el elemento y con el techo de
zoom, no en la vista general.

Para volver al centro por conjunto: `centroCompartido: null`.

### Cómo se calcula el rectángulo

1. Se arma el rectángulo con los puntos de las **bombas filtradas** y con la **geometría
   completa** de las **líneas filtradas** (no solo sus extremos: una tubería larga quedaría
   recortada).
2. Se proyecta ese rectángulo a zoom 0 y se despeja el zoom que lo hace caber con el relleno.
3. Se redondea **hacia abajo** y se acota entre `escalaMaxMetros` y `zoomMax`.
4. El **centro** se decide aparte: compartido si el conjunto está repartido; el propio del
   conjunto si está localizado (o si es Down).

No se usa `flyToBounds` porque no permite acotar el resultado antes de volar.

### Verificado en SharePoint (v12.79 · centros v12.80)

| Filtro | Centro | Zoom | Barra de escala |
|---|---|---|---|
| «Todos» | vista general | 13 | 1 km |
| **Disponible** | **compartido** | 13 | **1 km** |
| **Standby** | **compartido** | 13 | **1 km** |
| **En proceso** | **compartido** | 13 | **1 km** |
| **Down** | propio (Tabaco) | 14 | **500 m** |
| Tajo TABACO | del tajo | 17 | **100 m** |
| Tajo EWP | del tajo | 17 | **100 m** |

Sin scroll horizontal en ninguno de los casos.

---

## 🎯 Medidor «Bombas Dewatering» (v12.67)

Mide el **cumplimiento reportado**, no el avance de instalación. Son dos datos distintos y
se muestran por separado:

| Dato | Dónde | Valor |
|---|---|---|
| **Cumplimiento** | Arco + número central + etiqueta «Cumplimiento» | **79 %** |
| Instalación | Pie de la tarjeta: Instaladas / Meta / Pendientes | **14 / 21 / 7** = 67 % |

El 79 % es un **valor suministrado por el usuario** y vive en
`CONFIG.dewatering.cumplimiento`. **No se deriva de instaladas/meta** y no se ha tocado
ninguna cantidad para forzarlo: 14 de 21 sigue siendo 67 %, y se ve tal cual en el pie.

- `cumplimiento: 79` → el medidor lo usa.
- `cumplimiento: null` → el medidor vuelve al cálculo anterior (instaladas/meta).

La etiqueta breve «Cumplimiento» bajo el porcentaje (`CONFIG.dewatering.etiquetaCumplimiento`)
aclara qué mide el arco sin añadir avisos ni notas. Persiste tras recargar porque el valor
está en `js/config.js`, no en el estado de la sesión.

**Verificado:** `pct: "79%"`, `arcoDash: "223.37 282.74"` (79 % de 282,74),
`aria-label: "Bombas Dewatering: 79% de cumplimiento"`, pie `Instaladas 14 · Meta 21 ·
Pendientes 7`.

---

## 📉 Curva de secado (v12.49)

Serie de la **cota registrada** de un **sumidero** frente a su **cota objetivo**. Se abre al
pulsar un tajo en el mapa (`App.showTajoPanel`). Chart.js 4.4.1 local, sin CDN.

### Objetivos mensuales FYB27

La cota objetivo **ya no es un valor fijo** por tajo. Sale de la tabla mensual del proyecto
**«Level Project. - FYB27»**, definida en `CONFIG.curvasSecado.objetivosMensuales.meses`:

| Mes | EWP | Tabaco | La Puente |
|---|---:|---:|---:|
| **Enero 2026** † | −121,8 | −172,8 | −185,7 |
| **Febrero 2026** † | −121,8 | −172,8 | −185,7 |
| **Marzo 2026** † | −121,8 | −172,8 | −185,7 |
| **Abril 2026** † | −121,8 | −172,8 | −185,7 |
| **Mayo 2026** † | −121,8 | −172,8 | −185,7 |
| Junio 2026 | −121,8 | −172,8 | −185,7 |
| Julio 2026 | −124,3 | −172,3 | −183,8 |
| Agosto 2026 | −127,2 | −172,7 | −183,7 |
| Septiembre 2026 | −127,8 | −172,8 | −183,1 |
| Octubre 2026 | −127,4 | −172,8 | −181,9 |
| Noviembre 2026 | −127,9 | −172,7 | −180,4 |
| Diciembre 2026 | −127,5 | −172,3 | −178,1 |
| Enero 2027 | −129,6 | −172,7 | −178,4 |
| Febrero 2027 | −133,1 | −173,9 | −181,7 |
| Marzo 2027 | −137,3 | −175,0 | −185,6 |
| Abril 2027 | −143,5 | −175,7 | −198,4 |
| Mayo 2027 | −148,0 | −177,2 | −198,5 |
| Junio 2027 | −148,0 | −178,4 | −198,7 |
| Julio 2027 | −148,0 | −179,6 | −198,8 |
| Agosto 2027 | −148,0 | −181,0 | −199,0 |
| Septiembre 2027 | −148,0 | −182,0 | −192,6 |
| Octubre 2027 | −148,0 | −182,8 | −187,9 |
| Noviembre 2027 | −148,0 | −183,5 | −185,3 |
| Diciembre 2027 | −148,0 | −183,9 | −182,0 |

† **Extensión enero–mayo 2026 — decisión del usuario.** La tabla FYB27 original empieza
en junio de 2026. A petición expresa, los cinco meses anteriores usan **la misma cota de
junio** de su tajo, de modo que la serie de objetivo forme una **línea horizontal de enero
a junio inclusive**. Desde julio se retoman los objetivos mensuales FYB27 sin cambios.
La procedencia queda registrada en `objetivosMensuales.extensionEneroMayo2026` para que no
se confunda con un dato original del proyecto.

- **Comuneros no está en la tabla**: conserva su configuración (cota pendiente) y muestra
  «Sin objetivo definido» en lugar del antiguo valor fijo.
- Si un mes no tiene objetivo declarado, el hueco es **«Sin objetivo definido»**. **No** se
  arrastra el valor del mes anterior.
- `periodoMinimo` está **vacío**: no se filtra ninguna fecha. Antes valía `"2026-06-01"` y
  ocultaba las mediciones reales de enero a mayo; esa restricción **fue eliminada**.

### Lecturas reales de enero a mayo de 2026 (restauradas)

El histórico diario de enero–mayo **se había borrado** de `BomCurvasSecado` para que la
curva arrancara en junio. Esas mediciones son datos de Operación y se restauraron:

| Fuente | Filas |
|---|---:|
| `DocExt/NivelesConsolidado.csv` (enero–mayo) | **453** |
| De ellas, con lectura real | **347** |
| Días sin lectura (hueco explícito) | 106 |

Recuperadas **453/453**, 0 fallos. Desglose por tajo: TABACO 151, LA-PUENTE 151, EWP 151.

- Se conservó **fecha, tajo, valor y comentario originales**; ningún signo se corrigió por
  suposición y ninguna cota objetivo se convirtió en medición.
- Sin duplicados: la clave estable es **`TAJO|YYYY-MM-DD`**. Verificado sobre las 845 filas
  de la lista → **0 claves repetidas**.
- Los días sin lectura siguen sin lectura (`NivelRegistrado` vacío → hueco), nunca cero.
- La lista pasó de **392** a **845** filas.

La gráfica se alimenta **siempre de la lista SharePoint** vía REST
(`SPApi.getCurvasSecado`). El archivo `DocExt/respaldo-curvas.json` es solo el respaldo
previo al borrado y **no se usa en tiempo de ejecución**.

### Representación de la cota objetivo: una sola curva

Una única curva para las tres vistas. Cambiar de pestaña o filtrar fechas **recorta el
mismo modelo**; no lo recalcula.

| Vista | Dónde se evalúa la curva | Resultado |
|---|---|---|
| **Mes** | Día 1 de cada mes | **Ancla exacta**: valor mensual original del proyecto |
| **Semana** | Lunes de cada semana | Valor interpolado de la recta entre anclas |
| **Día** | La propia fecha | Valor interpolado de la recta entre anclas |

En las tres: **recta entre anclas** (`tension: 0`), **sin escalón** (`stepped: false`) y
**trazo sólido**. La curva se calcula contra todas las anclas del tajo y **después** se
recorta al rango, así que la pendiente no cambia al mover las fechas.

Detalle completo en [§ Cota objetivo: una sola curva continua](#cota-objetivo-una-sola-curva-continua).

### Eje Mes: rango anual por defecto, rango propio con filtros

La ventana por defecto de **Mes** es **enero–diciembre** del año del ancla. Con un rango
personalizado, el eje X se ajusta al intervalo y lo distribuye por todo el ancho:

| Desde / Hasta | Eje X resultante |
|---|---|
| *anual (predeterminado)* | ene, feb, mar, abr, may, jun, jul, ago, sep, oct, nov, dic |
| 01/08/2026 – 31/12/2026 | **ago, sep, oct, nov, dic** |
| 01/06/2026 – 30/09/2026 | **jun, jul, ago, sep** |

- **No** quedan posiciones vacías por fuera del rango seleccionado.
- Los períodos **sin datos dentro** del rango se conservan, incluidos los meses futuros
  con objetivo: la proyección llega al final del rango y la serie real termina en su
  última lectura.
- El **contador** cuenta solo las posiciones del rango: en ago–dic con mediciones de
  agosto a noviembre dice **«4 de 5 meses con lectura»**, no «4 de 12».
- Se aplica igual en **Día, Semana y Mes**, y las flechas de navegación actualizan eje X,
  fechas y escala Y automática a la vez.

### Escala vertical: automática y manual

`limitesEjeCurva()` calcula el rango con **todos los valores finitos del período**
—lecturas reales y objetivos, incluidos los objetivos futuros hasta diciembre— más un
**margen del 8 %** arriba y abajo. **No hay exclusión por cuantiles**: por eso ya no
aparece el falso aviso «5 de 6 lecturas visibles». Los valores originales se dibujan tal
como están en SharePoint; las lecturas que Operación marcó se señalan aparte, con el aviso
de revisión.

El control **«Escala Y: Auto / Manual»** vive al costado del lienzo (`data-curva-escala`):

- **Riel vertical con dos tiradores**: el inferior ajusta el mínimo y el superior el máximo.
  Acercarlos amplía las diferencias; separarlos muestra un rango mayor.
- **Arrastrar la pista** desplaza el intervalo completo conservando su amplitud.
- **Campos numéricos** `Máx` / `Mín` en **msnm** para ajustes precisos.
- La gráfica se actualiza **mientras se mueve** (`chart.update("none")`), **sin volver a
  consultar SharePoint**.
- Se impide que el mínimo quede **mayor o igual** que el máximo: el tirador que se mueve se
  detiene a una décima del otro.
- **Auto** recupera el ajuste automático **sin tocar los filtros de fecha**.
- Al **cambiar de tajo, período, granularidad o usar las flechas** la escala vuelve a
  automática, para no heredar un rango que oculte datos.
- **Sin aviso al recortar.** Antes aparecía bajo el riel una indicación
  «N lecturas fuera del rango visible» con su propio botón Auto. Se **eliminó**: saltaba en
  cada arrastre y estorbaba justo cuando se está inspeccionando un tramo. Los datos no se
  pierden —el recorte es solo visual y la tabla sigue completa— y el botón **Auto** de la
  cabecera hace lo mismo con un clic.
- El control **no afecta al eje X**: las fechas siguen gobernadas por Desde/Hasta.

En móvil el control pasa **debajo** del lienzo y el riel se acuesta, para no restarle ancho
a la gráfica.

### Regla de cálculo del promedio

El promedio de **Semana** y **Mes** divide entre **muestras válidas**, nunca entre días
del calendario ni entre filas del grupo.

Una lectura entra en la suma y en el denominador **solo si es un número finito**. Se
comprueba el **tipo**, no la "veracidad" del valor:

| Valor en la celda | ¿Cuenta? | Motivo |
|---|---|---|
| `-172,8` | **Sí** | Número finito |
| `0` | **Sí** | Es una lectura real |
| `null` / vacío | No | Ese día no hubo medición |
| `""` / `"   "` | No | Celda vacía o con espacios |
| `"abc"` / `NaN` | No | No es numérico |

Si un mes tiene 31 filas y 10 lecturas, el promedio divide entre **10**. Si no queda
ninguna muestra válida, el resultado es **`null`** (período sin dato), **nunca `0`**.

> **Trampa corregida:** `Number(" ")` devuelve **0**, no `NaN`. Antes, una celda con un
espacio se convertía en una medición de 0 msnm y hundía el promedio de su mes. La
conversión (`aNumero` en `js/sharepoint-api.js`) ahora recorta los espacios y exige una
cadena no vacía antes de llamar a `Number`.

Los registros con **comentario pero sin lectura** («SIN ACCESO», «TORMENTA ELECTRICA»)
conservan su comentario y **no participan** en el promedio.

El tooltip muestra el cálculo completo:
**«Cota registrada (promedio): −178,71 msnm · 10 muestras · suma −1787,14 msnm ÷ 10»**.

### Valor atípico de La Puente (corregido)

Dos capturas de octubre de 2026 tenían el **signo invertido**:

| Fecha | Antes | Ahora |
|---|---:|---:|
| 20/10/2026 | +178,93 | **−178,93** |
| 21/10/2026 | +178,96 | **−178,96** |

Eran las **dos únicas lecturas positivas** de toda la lista (834 filas revisadas; ningún
otro tajo tenía valores > 0). Se detectaron con tres criterios coincidentes:

1. valor > 0, cuando todo el histórico está entre −113 y −186;
2. desviación > 40 m respecto a la mediana del tajo (−184,06);
3. coherencia temporal: el 09/10 valía −178,59 y el 24/10 −178,33, así que −178,93 y
   −178,96 encajan en la tendencia.

**Efecto de la corrección en octubre de La Puente:**

| | Muestras | Suma | Promedio |
|---|---:|---:|---:|
| Antes | 10 | −1071,36 | **−107,136** |
| Ahora | 10 | −1787,14 | **−178,714** |

El pico artificial que estiraba el eje Y hasta −100 **desapareció**: el rango pasó de
`−100,9 … −192,0` a `−176,6 … −186,4`. El dato se corrigió en SharePoint y también en
`DocExt/NivelesConsolidado.csv` para que una futura reimportación no lo reintroduzca.

### Cota objetivo: una sola curva continua

Las tres vistas (Día, Semana, Mes) dibujan **la misma curva de objetivo**. No son tres
series distintas que se recalculan al cambiar de pestaña: es **un único modelo** del que
cada vista muestra el tramo correspondiente.

**Modelo**

| Elemento | Regla |
|---|---|
| Anclas | El **día 1** de cada mes con meta declarada en `CONFIG.curvasSecado.objetivosMensuales.meses` |
| Entre anclas | **Recta** (interpolación lineal en días reales, no en posiciones del eje) |
| Fuera del rango | Sin valores: no se extrapola antes de la primera ancla ni después de la última |
| Suavizado | Ninguno (`tension: 0`) |
| Escalón | **Eliminado en las tres vistas**, también en Día |

La posición temporal de las anclas es la misma que ya usaba la vista Mes, así que Mes no
cambió de forma: solo dejó de haber saltos verticales al cruzar de mes.

**Cálculo antes del recorte**

La curva se construye siempre contra la lista **completa** de anclas del tajo, y solo
después se recorta al rango Desde/Hasta. Consecuencia: filtrar fechas **no cambia la forma**
de la curva, solo muestra un trozo de ella.

**Valores mensuales intactos**

`CONFIG.curvasSecado.objetivosMensuales.meses` no se modifica. Los valores intermedios son
**objetivos interpolados**, no mediciones ni metas declaradas, y así se identifican:

- Tooltip: `Cota objetivo (interpolada): −180.50 msnm` frente a `Cota objetivo: −181.90 msnm`
  cuando la fecha coincide con un ancla mensual.
- En Mes **ningún** valor es interpolado: cada posición es un ancla.

El cálculo se redondea a centésimas para conservar el formato de las cotas de SharePoint y
no arrastrar colas flotantes tipo `−172.70666666666667`.

**En 2026** el tramo enero–junio es **horizontal**: los seis meses comparten la cota de
junio (extensión registrada en `extensionEneroMayo2026`), así que la recta entre ellos no
tiene pendiente. Desde julio la curva empieza a inclinarse mes a mes.

**Verificación · 30 de octubre – 5 de noviembre (La Puente)**

Antes había un salto vertical entre el 31 de octubre y el 1 de noviembre. Ahora el tramo es
una recta continua:

| Fecha | Cota objetivo | Interpolada |
|---|---:|:---:|
| 29 oct | −180,55 | sí |
| 30 oct | −180,50 | sí |
| 31 oct | −180,45 | sí |
| 1 nov | **−180,40** | **no** (ancla) |
| 2 nov | −180,32 | sí |
| 5 nov | −180,09 | sí |

La pendiente es constante en todo el intervalo (~0,05 msnm/día) y no hay ningún punto
donde el valor cambie de golpe.

### Representación de la línea de objetivo

- **Trazo sólido gris** (`#9aa3ab`), 1,8 px. Dejó de ser discontinua: al pasar a curva
  continua con valores interpolados, el punteado se confundía con el ámbar de los días sin
  medición.
- **Puntos solo donde aportan información**: en Mes, en cada ancla mensual; en Día y
  Semana, en las posiciones **sin muestra real**, que es donde el usuario quiere ver que
  la meta cubre el hueco.
- Símbolo de leyenda: una **línea gris continua**, ya no dos guiones.

La curva **registrada** no cambió: conserva sus huecos, los conectores punteados ámbar
entre muestras separadas y las marcas verticales de medición aislada.

### Leyenda

La leyenda vive en **una sola línea**, en este orden:

```
◆ Cota registrada (msnm)  ·  ── Cota objetivo  ·  ▢ Bajo la cota objetivo  ·  ▢ Sobre la cota objetivo  ·  11 de 12 meses con lectura
```

| Bloque | Muestra | Significado |
|---|---|---|
| Cota registrada | línea azul con punto | Medición real |
| Cota objetivo | línea gris continua | Meta del proyecto FYB27 |
| **Bajo la cota objetivo** | cuadro **verde** | `registrada < objetivo` |
| **Sobre la cota objetivo** | cuadro **rojo** | `registrada > objetivo` |
| Conteo | — | Cobertura del período |

Las dos muestras de relleno se añadieron a petición del usuario: explican el color del área
**en el mismo renglón** donde se leen las series, sin una segunda fila.

**Aparecen solo si existen.** Si en el rango visible no hay ningún tramo verde, la muestra
verde se omite; lo mismo con la roja. Con el rango `20 jun – 29 jun` de EWP la leyenda queda
`… · Cota objetivo · Sobre la cota objetivo · Sin medición · 9 lecturas · 1 día sin medición`.
La comparación se hace con los valores originales de SharePoint, la misma que usa
`pluginRelleno`, así que la leyenda nunca contradice al área dibujada.

Se eliminó el sufijo «· FYB27» del texto visible y el borde punteado que se dibujaba encima
de la etiqueta.

### Color del relleno

Sigue vigente la regla numérica: **registrada < objetivo → verde**, **registrada > objetivo
→ rojo**, **igual → sin área**. Ahora se compara contra la **curva interpolada**, no contra
un escalón, así que el cruce puede ocurrir en cualquier fecha y no solo el día 1 de mes.
Cambió **cómo se pinta**:

- Lo dibuja el plugin `rellenoCruce` sobre el lienzo, **no** dos datasets auxiliares.
- Recorre los tramos entre posiciones **consecutivas** y solo pinta si ambas tienen lectura.
  Si a un extremo le falta el objetivo, se usa el del otro extremo del tramo: así **el
  último tramo con lectura también se rellena** y no hay cortes indebidos.
- **Nunca hay relleno después del último dato real**: un tramo con un extremo sin lectura
  no se pinta.
- Calcula por interpolación el punto donde `nivel − cota` cambia de signo y **corta ahí**:
  cada mitad con su color. Al compartir el vértice del cruce, **las áreas no se solapan** y
  el color cambia justo en la intersección.
- Opacidades: verde `rgba(48,144,58,.24)`, rojo `rgba(188,61,23,.22)`.

### Tooltip

Muestra **solo cuatro datos**: período, cantidad de lecturas, cota registrada y cota
objetivo, las dos con su unidad (`msnm`).

- En **Mes**: «septiembre 2026 · 4 lecturas», «Cota registrada (promedio): −173,90 msnm»,
  «Cota objetivo: −172,80 msnm».
- Las series auxiliares «Por debajo / Por encima de la cota objetivo» **ya no existen** como
  datasets, así que no pueden aparecer en el globo **ni en la leyenda**. La leyenda se queda
  con las dos series reales.
- Un mes sin lectura dice «Sin lectura en el período»; un mes sin meta dice «Cota objetivo:
  sin objetivo definido».

### Aviso «N de M lecturas visibles»

Ya **no aparece un falso positivo**. `limitesEjeCurva()` usaba los cuantiles 2 %–98 %, que
con doce puntos caían **dentro** de la muestra y dejaban fuera el valor más bajo (de ahí
«5 de 6 lecturas visibles» sin ningún dato anómalo). Ahora usa el criterio de **rango
intercuartílico** (Q1 − 1,5·IQR, Q3 + 1,5·IQR): el eje abarca el mínimo y el máximo reales y
solo recorta valores verdaderamente atípicos, como el caso de La Puente (178,93 y 178,96
entre lecturas de −182 a −185).

### Nomenclatura visible

| Antes | Ahora |
|---|---|
| «Cota de control» | **«Cota objetivo»** |
| «Nivel registrado» | **«Cota registrada»** |
| «Nivel inferior a la cota» | **«Por debajo de la cota objetivo»** |
| «Nivel superior a la cota» | **«Por encima de la cota objetivo»** |

- Leyenda: **«Cota objetivo: −180,00 msnm»**. La unidad es **`msnm`** cuando la cota está
  confirmada y **`m`** cuando no lo está.
- Tooltips: **«Cota registrada: −128,00 msnm»** y **«Cota objetivo: −120,00 msnm»**.
- Tabla: **«Cota registrada (msnm)»** y **«Cota objetivo (msnm)»**. Con la cota sin confirmar,
  los dos encabezados vuelven a **`(m)`**.

> **No se renombra nada en SharePoint.** El campo interno sigue siendo **`CotaControl`**, con
> sus valores intactos. `js/sharepoint-api.js` continúa leyendo esa columna; el cambio es solo
> de texto en pantalla.

### Tajos que muestran curva

Lista CERRADA en `CONFIG.curvasSecado.tajosConCota`:

| Tajo | Etiqueta | Cota |
|---|---|---|
| `TABACO` | Sumidero −180 m | −180,00 m |
| `LA-PUENTE` | Sumidero Puente Sur | −150,00 m |
| `EWP` | Sumidero EWP | −120,00 m |
| `COMUNEROS` | Sumidero Comuneros | `[PENDIENTE]` — sin cota registrada |

La comparación con el id del mapa se hace **siempre** con `claveTajo()` (normaliza caja y
separadores), porque SharePoint escribe `LA-PUENTE` y el mapa `La Puente`.

En cualquier **otro** tajo el apartado no existe: ni gráfica, ni leyenda, ni cota, ni
columna en la tabla. No aparece un «sin cota» ni se reserva el espacio.

### Regla definitiva de color

Sustituye a cualquier regla anterior. La comparación es **numérica**, sobre los valores
originales de SharePoint, **incluido su signo**:

| Cota registrada | Cota objetivo | Relación | Color |
|---|---|---|---|
| −128 m | −120 m | `registrada < objetivo` | **Verde** — por debajo de la cota objetivo |
| −114 m | −120 m | `registrada > objetivo` | **Rojo** — por encima de la cota objetivo |
| −182 m | −180 m | `registrada < objetivo` | **Verde** — por debajo de la cota objetivo |
| −174 m | −180 m | `registrada > objetivo` | **Rojo** — por encima de la cota objetivo |
| −180 m | −180 m | `registrada = objetivo` | Sin área de diferencia |

- La leyenda **sí** muestra las dos muestras del relleno, en la misma línea que las series:
  «Bajo la cota objetivo» (verde) y «Sobre la cota objetivo» (rojo), y solo cuando el período
  contiene tramos de ese color.
- Solo se colorea el **área comprendida entre la curva y la cota**.
- Cuando un tramo **cruza** la cota, el relleno se divide en el punto de cruce: el lado que
  no aplica se apoya en la cota (área cero), de modo que el color cambia exactamente ahí.
- Las **marcas verticales** de las mediciones aisladas usan la misma comparación.

La serie del nivel es **azul** (`--color-secondary`) y la cota **gris sólida** continua.

### Eje Y convencional

`reverse: false`. Valores **mayores y cercanos a cero arriba**; valores **más negativos
abajo**. El rango lo calcula `limitesEjeCurva()` con **mín/máx reales + 8 % de margen** y
puede ajustarse a mano con el control de escala vertical. No se extiende hasta cero.

El eje **no lleva título**: la unidad ya está en la leyenda «Cota registrada (msnm)».
Antes tenía un `title: "m"` que Chart.js rota 90° y que se leía como una **«E»** suelta.

> Se abandonó el eje invertido anterior. Con `reverse: true` los valores negativos iban
> arriba y la lectura de una cota resultaba contraintuitiva.

### Filtros Día / Semana / Mes

| Pestaña | Ventana por defecto | Punto del eje | Agregación |
|---|---|---|---|
| **Día** | **Últimos 7 días calendario, incluido hoy** | 1 por día (con huecos) | valor real |
| **Semana** | 10 semanas, lunes a domingo | 1 por semana | promedio de las lecturas |
| **Mes** | Año calendario completo (ene–dic) | 1 por mes del rango | promedio de las lecturas |

Con un rango personalizado, el eje X de las tres pestañas se ajusta al intervalo elegido
(ver «Eje Mes: rango anual por defecto, rango propio con filtros»).

En Semana y Mes **no** existen tramos punteados ni marcas de medición aislada: cada punto ya
es un agregado y no hay «día intermedio» que marcar.

### Rango predeterminado

Al abrir por primera vez:

- La pestaña **Mes** queda seleccionada y los campos **Desde/Hasta** se sincronizan con
  **01/01–31/12** del año del ancla.
- **Restablecer** (y el clic en la etiqueta del periodo) vuelve a ese mismo rango anual.
- Si el usuario cambia el periodo o elige Día/Semana, **su selección se conserva** al
  cambiar de tajo durante la sesión (`curvaPrefs`).
- Al **recargar la página** se vuelve al rango anual: la preferencia vive solo en
  memoria, no en `localStorage`.
- En **Día** el valor predeterminado sigue siendo los **últimos 7 días calendario,
  incluido hoy**, configurable en `CONFIG.curvasSecado.diasVistaInicial`.
- Si no hay lecturas en el rango se muestra el aviso correspondiente, **sin** retroceder
  a otras fechas ni inventar datos.

### Días sin muestra

- Un día sin lectura queda con `nivel: null`: **sin marcador y sin valor**, pero con su
  etiqueta en el eje.
- Entre dos muestras reales separadas por días sin lectura se dibuja un **conector
  punteado ámbar** (`#C08A2E`, `[3,3]`). Es el aviso de que ahí **faltan datos**.
- Dos días consecutivos con lectura se unen con **línea continua**.
- La curva **no se prolonga** después de la última lectura ni se rellenan los intervalos
  sin datos.
- Una medición rodeada de huecos se marca con una **línea vertical fina** desde la cota
  hasta el punto, del color que le corresponde por la comparación numérica.
- La **cota sí cruza los huecos**: es una referencia, no una serie medida.

### Distribución del panel

Los tajos con curva usan una distribución de **dos bloques**:

```
┌──────────────────────────────────┬──────────────┐
│ Tajo · Bombas · Niveles · Centro │  FOTO 300px  │   encabezado
│ Chips de nivel                   │  168px alto  │
├──────────┬───────────────────────┴──────────────┤
│ BOMBAS   │  CURVA DE SECADO                     │   cuerpo
│ 250px    │  barra · gráfica · leyenda · detalle │
└──────────┴──────────────────────────────────────┘
```

- La **fotografía sube al encabezado, arriba a la derecha**, en un recuadro compacto de
  300 × 168 px. Conserva el carrusel, las vistas previas optimizadas y la lupa.
- Sin fotografía se reserva **el mismo espacio** con «Sin fotografía disponible», para que
  el panel no cambie de forma entre tajos.
- Debajo del encabezado, **bombas a la izquierda (250 px) y curva a todo el ancho
  restante** (≈ 969 px medidos a 1440 px de ventana). Se eliminó la antigua columna
  lateral de fotografía, que le restaba a la gráfica el ancho que necesitan las fechas, la
  leyenda y el detalle de lecturas.
- Clases: `.detalle-cabecera-tajo` y `.detalle-nivel-grid-curva`.
- **Tajos sin curva** conservan la distribución anterior (`.detalle-nivel-grid-nivel`:
  bombas `1fr` + panorámica 420 px).
- **Móvil (≤ 991 px):** una columna, bloques apilados, foto a 200 px, lienzo a 250 px.
  Verificado sin scroll horizontal a 480 px.

El lienzo mide 300 px de alto (270 px ≤ 1199 px, 250 px ≤ 991 px) y se redimensiona con
`reajustarCurvas()`, que compara el tamaño interno contra `ancho × dpr` **en ancho y en
alto** para evitar textos borrosos y trazos residuales.

### Verificaciones realizadas en SharePoint (v12.06 → v12.10)

Todas sobre la página publicada, con caché desactivada por CDP:

| Comprobación | Resultado |
|---|---|
| Los 4 ejemplos de color del cliente | ✅ −128/−120 → verde · −114/−120 → rojo · −182/−180 → verde · −174/−180 → rojo |
| Eje Y convencional | ✅ `reverse: false` en la instancia viva |
| Cruce de cota dividido | ✅ EWP, 20 abr–12 may (cota −120): rojo → verde en el cruce |
| Medición aislada | ✅ EWP 1 may (nivel −120,09 < cota −120) → marca verde |
| Cambio entre tajos | ✅ Día → Semana → EWP mantiene Semana · Mes → La Puente mantiene Mes |
| Tajo sin fotografía | ✅ EWP reserva 168 px con «Sin fotografía disponible» |
| Tajo sin curva | ✅ Patilla conserva la distribución de dos columnas con foto lateral |
| Móvil 480 px | ✅ `scrollHorizontal: 0`, bloques apilados, lienzo dentro del panel |
| 7 días por defecto | ✅ Desde 2026-11-05 / Hasta 2026-11-11, pestaña Día, 7 posiciones en el eje |
| Restablecer | ✅ vuelve a 5–11 nov tras un rango manual |
| Persistencia de sesión | ✅ rango manual 1–15 oct se conserva al pasar de Tabaco a EWP |
| Sin mediciones en 7 días | ✅ «Sin mediciones en los últimos 7 días» (probado con reloj en 2026-12-20) |
| Título del eje Y | ✅ `title.display: false` — ya no aparece la «m» rotada que se leía como «E» |
| Datos originales intactos | ✅ 231 filas Tabaco / 314 EWP, rango y cotas sin cambios; solo lectura REST |

---

## 🔧 Booster 5000920021 — ficha de inspección (v12.13)

El marcador del booster en el mapa ya **no es una demostración**: abre una ficha con los
datos de un informe de inspección real.

### Fuente documental

| | |
|---|---|
| **Archivo** | `DocExt/5000920021 (1).pdf` (533 787 bytes, 5 páginas) |
| **Código** | `2922-183-LMN01-ST-EST-01-ANX-02-002-R0` |
| **Proyecto / Cliente** | `2922-183-LMN` · CERREJÓN |
| **Equipo** | Booster `5000920021` |
| **Tajo / Ubicación** | `EWP` · `N-20` |
| **Fecha del encabezado** | `6/11/2026` |

Los datos viven en `js/booster-inspeccion.js` (`window.BOOSTER_INSPECCION`). El archivo
anterior `js/booster-demo.js` **fue eliminado**.

### Tarjetas principales

Calificación global **2,41** · Prioridad global **P2** · Componentes evaluados **10** ·
P0 **2** · P1 **2** · Pérdida máxima registrada **23,71 %** (zona Cara 4 - Z1).

> ⚠️ La prioridad global es P2, pero **Estructura** y **Peldaños de escalera** son **P0**.
> La tabla muestra la **prioridad original** de cada componente en una columna propia, de
> modo que un P0 ya atendido **sigue leyéndose P0**: la prioridad es del informe y no se
> reescribe al ejecutar el trabajo. La calificación **no** es un porcentaje de
> disponibilidad y la prioridad **no** es un estado operativo.

### Los 10 componentes

| Componente | Calif. | Prioridad | Pág. |
|---|---|---|---|
| Estructura | 1,29 | **P0** | 1 |
| Base patín | 3,59 | P4 | 2 |
| Ojales de izaje / halado | 2,95 | P3 | 2 |
| Peldaños de escalera | 1,29 | **P0** | 3 |
| Pasamanos de escalera | 3,11 | P3 | 3 |
| Plataforma | 1,86 | **P1** | 3 |
| Pasamanos de plataforma | 1,86 | **P1** | 4 |
| Accesorios | 3,02 | P3 | 4 |
| Fijaciones de accesorios | 2,37 | P2 | 4 |
| Suelo soporte | 5,00 | PL | 5 |

> El **desplegable por fila** se retiró en v12.25: repetía el hallazgo ya visible y
> alargaba la ficha. La intervención recomendada vive en el informe PDF, enlazado desde
> la cabecera.

### Componentes por prioridad

La 4.ª tarjeta de indicadores grafica **pendientes** por prioridad original (barras de
conteo, no de porcentajes). Estado vigente: **P0 = 0 · P1 = 2 · P2 = 1 · P3 = 3 · P4 = 1**
(suma 7). Un P0 ya atendido **no** aparece como pendiente P0.

### Mediciones de espesor

11 zonas × 3 lecturas por ultrasonido, en un desplegable. Espesor nominal **7,93 mm**.
Lectura mínima **6,05 mm** y pérdida máxima **23,71 %** en **Cara 4 - Z1**, que se
destaca como la zona crítica. Los porcentajes se transcriben del informe, no se recalculan.
Los chips de estado por zona se retiraron en v12.24.

---

## 📊 Booster · «Backlog (semanas)» (v12.70)

La tercera tarjeta de indicadores muestra **3,2 semanas** en un medidor semicircular de
**0 a 10 semanas**. Antes decía «Por calcular».

### El valor lo fija el usuario, no el sistema

`CONFIG.booster.backlog.valorSemanas = 3.2` en `js/config.js`.

No se deriva de nada:

| Dato | ¿Existe? | Consecuencia |
|---|---|---|
| Horas-hombre pendientes | ❌ No aportadas | No hay numerador |
| Capacidad semanal | ❌ No aportada | No hay divisor |
| N.º de componentes | ✅ 9 | **No sirve**: un componente puede contener varias actividades, así que el conteo no es una medida de tiempo |

Por eso el valor está **escrito**, no calculado. No se inventan horas ni capacidad para
«cuadrar» la cifra. Si `valorSemanas` se pone a `null`, la tarjeta vuelve a
«Por calcular» **sin medidor**: un arco vacío se leería como un 0 real.

### Rangos de color

| Backlog | Color | HEX |
|---|---|---|
| ≤ 2 semanas | 🟥 Rojo | `#BC3D17` |
| > 2 y ≤ 3 semanas | 🟨 Amarillo | `#E8B900` |
| > 3 y ≤ 6 semanas | 🟩 Verde | `#30903A` |
| > 6 semanas | 🟥 Rojo | `#BC3D17` |

Los límites son **inclusivos por arriba**: 2 es rojo, 2,1 amarillo, 3 amarillo, 3,1 verde,
6 verde y 6,1 rojo otra vez. Para 3,2 semanas → **verde**, con el arco al **32 %** del
semicírculo (3,2 de 10) y el resto en gris claro.

Los rangos viven en `CONFIG.booster.backlog.rangos` y los resuelve `colorPorRangos()`.
El arco, el tooltip y esta tabla leen la **misma** configuración, así que no pueden
contradecirse.

### Lo que se lee

- **Cifra central:** `3,2` + `semanas`. Se mantiene en **semanas**, nunca en porcentaje:
  el arco ocupa la proporción 3,2/10, pero lo que se informa es el tiempo.
- **Pie:** «Semanas de Backlogs» (antes decía «Faltan horas estimadas y capacidad
  semanal», que ya no aplica porque no se calcula nada).
- **Escala:** 0–10 semanas, vía `data-booster-medidor-tope`. Los otros dos medidores siguen
  en 0–100 con unidad «%»: el fondo de escala y la unidad son atributos de cada tarjeta.

### Tooltip de rangos

Se abre **al pasar el cursor sobre «3,2 semanas»** (y al enfocar con el teclado); en móvil,
**al tocar el valor**, y se cierra al tocar fuera, al hacer scroll o con `Escape`.

| Detalle | Implementación |
|---|---|
| Anclaje | Sobre el valor, centrado, **sin taparlo** |
| Posición | `position: fixed`, coordenadas de pantalla |
| Sin recorte | Se cuelga del `body`, no de la tarjeta (`overflow: hidden`) |
| Sin desplazar | Fuera del flujo del documento |
| Rebote | Si no cabe arriba pasa debajo; si se sale por un lado, se empuja hacia dentro |
| Contenido | Cuadro de color + rango escrito, **sin nombrar el color** |

El icono de información de la cabecera **se retiró** en v12.70: el tooltip ahora cuelga del
dato, que es lo que se quiere explicar.

### Verificado en SharePoint (v12.71)

| Comprobación | Resultado |
|---|---|
| Valor central | ✅ `3,2` + `semanas` |
| Arco | ✅ `[3.2, 6.8]` → **32 %**, color `#30903A` (verde) |
| Resto del semicírculo | ✅ `#eceff2` (gris claro) |
| Escala | ✅ `circumference: 180`, `rotation: 270`, tope 10 (semicírculo, igual que las contiguas) |
| Pie | ✅ «Semanas de Backlogs» |
| «Por calcular» | ✅ Ya no aparece |
| Icono de información | ✅ Eliminado |
| Límites 2 / 3 / 6 | ✅ 2 → rojo · 3 → amarillo · 6 → verde · 2,1 → amarillo · 3,1 → verde · 6,1 → rojo |
| Tooltip con ratón | ✅ Abre al pasar el cursor, cierra al salir; el clic no lo cierra |
| Tooltip en móvil (390 px) | ✅ Abre al tocar, cierra al tocar fuera; sin scroll horizontal |
| Sin tapar el valor | ✅ Burbuja 292–400, valor 404–432 |
| Sin recorte | ✅ Entera dentro del viewport en escritorio y en móvil |
| Persistencia | ✅ Tras recargar y reabrir la ficha siguen 3,2 semanas y el arco verde |
| Sin duplicados | ✅ 3 aperturas seguidas → 1 burbuja, 1 fuente, 3 medidores |

---

## 🌊 Flujo animado en la ficha de línea (v12.73 · sentido corregido en v12.74)

Al pulsar una línea de bombeo se abre su ficha. La sección **«Recorrido»** dibuja la cadena

```
Origen → Bomba → conector → Bomba → conector → Destino
```

y **cada conector lleva el estado de la bomba que impulsa ESE tramo**, no el de la línea
entera.

### Estado por tramo

| Estado del tramo | Color | Animación |
|---|---|---|
| **Operativo** | 🟩 Verde `#30903A` | **Sí**, corriendo origen → destino |
| **Down** | 🟥 Rojo `#BC3D17` | **No** — conector rojo, detenido |
| **Standby** | 🟨 Ámbar `#E8B900` | No |
| **En proceso** | ⬜ Gris `#6c757d` | No |
| **Sin información** | ⬜ Gris `#6c757d` | No |

**Un tramo Down detiene únicamente su animación.** Los demás conservan su estado registrado
y su animación. El Down **no** se propaga ni a la línea completa ni a las líneas hermanas del
mismo tajo.

### Sentido de la animación

El conector es un patrón de trazo (`repeating-linear-gradient`, período de **9 px**) y la
animación desplaza `background-position` de **0 a +9 px**. Como el desplazamiento es
**positivo**, el patrón avanza hacia la **derecha**: del origen al destino.

> ⚠️ En v12.73 el desplazamiento era **negativo** (`-9 px`). Las marcas viajaban hacia la
> izquierda y daba la impresión de que el agua **volvía del embalse al sumidero**. Corregido
> en **v12.74**. Verificado midiendo `backgroundPositionX` en bucle: avance neto **+6,83 px**
> (envolviendo el período de 9 px) → sentido correcto.

El período del patrón y el desplazamiento coinciden a propósito (9 px = 9 px): así el bucle
cierra sin salto visible.

### Cabecera «Recorrido interrumpido»

Si **cualquier** tramo está Down, la píldora de la cabecera cambia a **«Recorrido interrumpido»**
en rojo, aunque otros tramos sigan operativos: el recorrido no está completo.

> ❌ **Banner retirado en v12.75.** Había además un aviso bajo el resumen —«Hay al menos un
> tramo detenido; los demás conservan su estado registrado»— que repetía lo que ya dicen el
> color de cada conector y la tabla de «Tramos afectados». Se eliminó el banner y su CSS.
> El estado se conserva **solo** en la píldora de la cabecera.

### Leyenda del flujo

Cuatro muestras de color con el nombre del estado, sin más texto:

| Muestra | Estado |
|---|---|
| 🟩 verde animado | **Operativo** |
| 🟥 rojo | **Down** |
| 🟨 ámbar | **Standby** |
| ⬜ gris | **En proceso** |

> ❌ **Coletilla «· sin animación» retirada en v12.77.** Aparecía en Down, Standby y En
> proceso. Que un conector no se mueva ya se ve, y repetirlo en tres de las cuatro filas
> ensuciaba la leyenda. Ahora solo queda el nombre del estado.

### «Tramos afectados»

Lista **todos los tramos del recorrido que no están operativos**, cada uno con:

- los **extremos exactos** del tramo tal como los declara el esquema (`B2 → B3`,
  `B3 → Embalse 140`), no el recorrido completo;
- la **bomba asociada** con su código real y su nivel;
- su **estado y color** propios;
- el **motivo registrado**. Si el registro no lo trae, se escribe «Motivo no registrado» —
  no se deduce del esquema.

### Interruptor «Flujo animado» del mapa

La ficha lee el mismo estado que la casilla **«Flujo animado»** del panel de capas del mapa
(clase `mapa-flujo-pausado`). Con el flujo pausado, los conectores conservan **la flecha
estática** de su color y la leyenda deja de mostrar la muestra animada: las dos vistas nunca
se contradicen.

### Aviso de alcance — RETIRADO (v12.76)

> ❌ **Retirado de la interfaz.** La ficha mostraba bajo la leyenda: «La animación representa
> el estado operativo reportado del tramo. No es una medición de caudal ni confirma
> continuidad hidráulica hasta el destino». Se eliminó junto con su CSS (`.linea-flujo-nota`):
> con el color y la animación de cada conector, más la tabla de «Tramos afectados», el mensaje
> ya se entiende sin el párrafo.
>
> El criterio de diseño **se mantiene** aunque el texto no se muestre: la animación sigue
> representando el **estado operativo reportado** del tramo y **no** una medición de caudal.

### Verificación en SharePoint (v12.74)

| Comprobación | Resultado |
|---|---|
| Sentido de la animación | ✅ Avance neto **+6,83 px** → derecha, origen → destino |
| Recorrido totalmente operativo (Tabaco L2) | ✅ 3 conectores `is-operativo is-animado`, verde `#30903A`, cabecera «Disponible», 0 filas afectadas |
| Recorrido totalmente operativo (La Puente L1) | ✅ 1 conector animado, cabecera «Disponible» |
| **Tramo intermedio Down** (prueba en memoria) | ✅ `[operativo animado, down, operativo animado]`; único renglón afectado `T-B → T-C · Down · B2-5000286`; píldora **«Recorrido interrumpido»** |
| Banner duplicado | ✅ Retirado en v12.75: no queda ningún aviso bajo el resumen |
| Nota de alcance | ✅ Retirada en v12.76: sin «medición de caudal» ni «continuidad hidráulica» en la ficha |
| Leyenda | ✅ Solo los cuatro estados: `Operativo · Down · Standby · En proceso` (sin «· sin animación») |
| Sin propagación del Down | ✅ Los tramos anterior y posterior conservan verde y animación |
| Tabaco L1 (las 3 bombas Down) | ✅ 3 conectores rojos, sin animación, cabecera interrumpida, 3 filas |
| Tabaco L2 / L3 con L1 caída | ✅ Mantienen su propio estado operativo: el Down no cruza entre líneas hermanas |
| «En proceso» | ✅ Conector gris **sin** animación, 1 fila afectada |
| Abrir/cerrar fichas | ✅ 3 → 3 → 0 → 3 conectores; **nunca se duplican** animaciones |
| Interruptor «Flujo animado» | ✅ Apagado → `is-operativo` sin `is-animado`, leyenda sin muestra animada; encendido → restaurado |
| Nombres visibles | ✅ Origen, destino y códigos reales de `BomEstaciones` (sin equivalencias inventadas) |
| Datos operativos reales | ✅ **No se modificó ninguno**; la prueba del tramo intermedio se hizo con un recorrido inyectado en memoria y se retiró al terminar |


### Proyección a 2033 — ELIMINADA

> ❌ **Retirada de la interfaz en v12.19.** Era una estimación (5,1 mm en 2033,
> 200 μm/año, clase C5) que podía leerse como medición actual. Ya **no** se muestra.
> Los valores siguen en `js/booster-inspeccion.js` por si se solicitan de nuevo.

### Campos pendientes

| Campo | Estado |
|---|---|
| Fecha de inspección | ⚠️ **Pendiente de confirmar.** El encabezado dice `6/11/2026`; las evaluaciones dicen «inspección actual (junio 2026)». Se conserva la fecha del encabezado. El asterisco se retiró en v12.18. No se resuelve por suposición. |
| Fotografía general | ✅ **Resuelta.** `Booster-1.jpg` se carga desde la carpeta del equipo vía `getpreview.ashx` |
| Estado operativo | ⚠️ **No declarado por el informe.** No se muestra etiqueta de estado. |
| Coordenadas | ✅ `11.08562, −72.67386` — **suministradas por el usuario**. El PDF solo indica EWP / N-20. |
| Última OT, cumplimiento semanal, forward log, % vencido | ❌ **Sin información disponible.** Es un informe de inspección, no un historial de mantenimiento. Se retiraron los valores ficticios; no se representan con cero ni se derivan de las recomendaciones. |
| Horas-hombre pendientes y capacidad semanal | ❌ **No aportadas.** Por eso el backlog **no se calcula**: el valor de 3,2 semanas es un dato **suministrado por el usuario** (ver «Backlog en semanas»). |
| N.º de OT, fecha de ejecución, responsable y horas de la intervención | ❌ **No aportadas.** La fecha que se muestra es la de **registro** de la actualización (12/11/2026), no la de ejecución. Se dice explícitamente en el bloque. |
| Evidencia fotográfica de **Estructura** | ⚠️ **Pendiente.** La intervención está confirmada por el usuario, pero no hay foto que la respalde. Las fotos de escalera **no** se reutilizan como prueba de estructura. |

### Verificación en SharePoint (v12.13)

| Comprobación | Resultado |
|---|---|
| Sin datos simulados en la ficha | ✅ `window.BOOSTER_DEMO` es `undefined`; `booster-demo.js` eliminado |
| 10 componentes coinciden con el PDF | ✅ nombre, calificación, prioridad y página |
| Distribución por prioridades suma 10 | ✅ 2+2+1+3+1+0+1 = 10 |
| 11 zonas de espesor con 3 lecturas | ✅ nominal 7,93 · mínima 6,05 · máx. 23,71 % en Cara 4 - Z1 |
| Enlace al PDF | ✅ 200 · `application/pdf` · 533 787 bytes |
| Cambio entre equipos sin residuos | ✅ bomba real: 0 tarjetas booster, con histórico y estado · booster: 10 componentes, sin estado |
| Ficha de bomba intacta | ✅ cabecera, carrusel, lupa e histórico sin cambios |

---


| Uso | Color | HEX |
|---|---|---|
| Fondo | White | `#FFFFFF` |
| Texto | Black | `#000000` |
| Paneles | Light Grey | `#EDEDED` |
| Bordes | Stone | `#BEA791` |
| **Primario** | Teal | `#00AFAA` |
| **Secundario** | Mid Blue | `#00649E` |
| Categorías | Mid Purple | `#763F84` |
| Información | Mid Pink | `#DD0068` |
| Error | Mid Red | `#BC3D17` |
| Estado OK | Mid Green | `#30903A` |

**Iconos:** solo **Font Awesome 5.15.4** local. Verificar que el icono exista antes de usarlo.

---

## 📋 Reporte operativo de líneas de bombeo (v13.55 → v13.65)

Acceso: botón **Reporte** en el mapa, en la fila de acciones junto a
**Capas** y **Estructura** (`#mapa-reporte-toggle`, icono `fa-file-alt`,
tooltip «Ver reporte operativo de líneas de bombeo»). Los tres botones
comparten altura (36 px), separación (8 px) y alineación; en pantallas
estrechas se colapsan a icono con `.mapa-chip-txt { display: none }`.

### Definición compartida de LÍNEA COMPLETA

La unidad del informe es la **línea completa**: el recorrido origen→destino,
aunque tenga varios tramos, niveles y bombas. Vive en
`CONFIG.lineasCompletas` y la usan el árbol de estructura y el reporte.

**Reglas de identidad**

- `id` es **estable** (`EWP-L1`, `TABACO-L2`, `EWP-L5L6`…) y **no contiene
  códigos de bomba**: reemplazar un equipo no crea ni elimina líneas.
- **No se cuenta** por bombas, tramos del KML, geometrías ni registros de tramo.
  `tramos` solo se usa para dibujar y para el flujo.
- Los `bombas` de la definición son **posiciones**, no códigos. El equipo se
  resuelve dinámicamente con `equipoVigenteDePosicion()`.
- Compartir destino o cruzarse en el mapa **no une** dos líneas: solo cuentan
  las uniones explícitas de la topología.

**Cómo se resuelven las bombas**

| Tipo de línea | Vía de resolución |
| --- | --- |
| Conjunto L5/L6 | Posiciones únicas (`L5-FONDO`, `L5/L6-20`…) vía `equipoVigenteDePosicion` |
| Línea simple | Estaciones cuyo `lineaId` es uno de sus **tramos** |

La segunda vía es la clave para que no haya colisión entre sistemas: `L1-FONDO`
de La Puente y `L1-FONDO` de CRS son posiciones distintas porque su tramo no es
el mismo. Antes se usaba `equipoId` como identificador, pero ese campo trae el
código de **nivel** (`1`, `2`, `B1`, `B2`, `B3`) repetido y fusionaba bombas
distintas — por eso Tabaco aparecía con «0 bombas».

### Agrupación L5/L6

Los seis ramales iniciales de EWP **no son seis líneas**. L5 y L6 nacen en el
fondo y comparten la continuación `231-294 → 294-RETENCION`:

```
Entrada L5 (bomba actual 5000221) ─┐
                                   ├─ unión −20 (5000231) ─ +40 (5000294) ─ Laguna de Retención
Entrada L6 (bomba actual 5000247) ─┘
```

Es **un** conjunto con cuatro bombas únicas; las dos compartidas se declaran en
`bombasCompartidas` y cuentan **una sola vez**.

### Conteo real (v13.64, datos en producción)

| Área | Tajo | Líneas completas |
| --- | --- | --- |
| **Norte** | CRS | 4 |
| | Embalse 140 | 3 |
| | EWP | **5** (L1, L2, L3, L4 y L5/L6) |
| | La Puente | 3 |
| | Laguna Retención | 5 |
| | Tabaco | **3** |
| | **Subtotal Norte** | **23** |
| **Sur** | Comuneros | 5 |
| | El Ejemplo | 3 |
| | **Subtotal Sur** | **8** |
| | **TOTAL** | **31** |

### Estado consolidado

- Cualquier bomba **Down** ⇒ línea Down. Para L5/L6 aplica al conjunto completo.
- Sin bombas Down se agrega el resto (operativo / standby / en proceso).
- Sin información suficiente ⇒ **«sin estado»**. Es un valor **legítimo**, no un
  error: no se convierte en Down ni en Operativo, y no dispara el aviso
  `[ESTADO] Valor no reconocido` (el árbol usa un mapa propio de prioridades en
  lugar de `worstStateOf`).
- La disponibilidad por horas (serie/paralelo) sigue siendo un indicador
  distinto y no se mezcla con este.

### Fórmula

```
Operatividad de líneas (%) = (Líneas en estado Operativo / Total de líneas completas) × 100
```

Los porcentajes de subtotal salen de las **cantidades acumuladas**, nunca del
promedio de porcentajes de tajos. Sin líneas ⇒ «Sin líneas», nunca división por
cero.

### Presentación (v13.63 → v13.72)

**Orden del documento, de arriba a abajo:** cabecera con corte de datos →
barra de filtros → tres tarjetas principales → franja de estados secundarios →
bloque `ZONA NORTE` a todo el ancho → bloque `ZONA SUR` a todo el ancho →
total general → gráfica de tendencia a todo el ancho. **No hay columna
lateral**, precisamente para no dejar espacio muerto junto a la gráfica.

**Indicadores jerarquizados:** tres tarjetas de 74–80 px (líneas totales,
líneas operativas, operatividad con la meta del 90 % como referencia) y debajo
una franja de etiquetas —no botones— con `Standby · Down · En proceso`. Cada
etiqueta lleva una **marca sólida de color + texto + cantidad**; los ceros se
muestran. Se eliminaron los anillos dobles y los contornos que las hacían
parecer controles seleccionables, y la categoría «Sin estado» ya no se muestra
en columnas, tarjetas ni exportaciones.

**Bloques por zona:** cada uno con cabecera de **34 px** en una sola línea
—nombre, número de tajos y resumen a la derecha—, su tabla y su fila
`Subtotal`. La columna «Área» no existe porque el bloque ya identifica la zona.

Columnas comunes: `Tajo | Líneas | Operativas | Standby | Down | En proceso | Operatividad %`.
Tajos a la izquierda, cantidades y porcentajes a la derecha, filas de **30 px**,
texto de **12,8 px** y un decimal con coma (`43,5 %`).

**Filtros con el tema del sitio:** grupo de botones redondeados dentro de un
contenedor con borde (selección en azul `#00649E`) y selector de tajo de 36 px
con chevron propio y `appearance: none`. Ambos con estados hover y foco.

**Botones del pie:** «Descargar PDF» principal azul, «Descargar PNG»
secundario con borde suave y «Cerrar» discreto. Todos de 38 px de alto y
esquinas de 8 px, con iconos de Font Awesome local.

### Gráfica con Chart.js

Se reutiliza el `Chart.js` que el sitio ya carga
(`lib/chartjs/chart.umd.min.js`, incluido **antes** de `reporte.js`). No se
añadió ninguna biblioteca nueva.

- Línea de operatividad en azul `#00649E` con relleno tenue y puntos visibles.
- Meta del 90 % como **línea discontinua** roja, identificada en la leyenda.
- Eje Y fijo de 0 a 100 % con pasos de 25, cuadrícula `#EDEDED`.
- Tooltip con fecha, porcentaje y `operativas de total líneas operativas`.
- Solo cortes reales de líneas.
- Si hay un único corte se muestra el punto y un texto que explica que aún no
  hay histórico suficiente; no se dibuja una línea inventada.
- La explicación de la fórmula vive en un **icono de información con tooltip**,
  no en un párrafo permanente.

Para exportar se construye una **copia a 2×** con la misma configuración
(`graficaParaExportar`), se compone sobre el canvas del reporte y se destruye;
la captura nunca sale borrosa ni vacía. Si `Chart` no estuviera disponible hay
un respaldo vectorial (`pintarTendenciaManual`).

### Exportación

Una sola `instantanea()` congela líneas, agregados, tendencia y fechas, de modo
que PNG y PDF no mezclan valores si el reporte se refresca a mitad del proceso.

- **PNG:** canvas de 1180 px lógicos a 2× (2360×2356), documento completo con
  cabecera propia (título, institución, corte, filtros y generación) porque los
  controles del visor quedan excluidos.
- **PDF:** A4 paginado con protección de cortes (`cv.__cortes` con `{ y, minimo }`);
  el paginador desplaza el corte si dejaría la cabecera de una zona sin su
  primera fila.
- Ambos incluyen la gráfica completa y nítida: verificado que la franja de la
  gráfica tiene contenido real (164 847 píxeles no blancos de 1 019 520).

### Verificación ejecutada (v13.72)

| Comprobación | Resultado |
| --- | --- |
| EWP = 5 líneas completas (L5/L6 como una) | OK |
| Tabaco = 3 líneas y 3 bombas por línea | OK |
| Sin duplicación por tramos ni continuación compartida | OK |
| Suma de categorías = total (15 + 9 + 0 + 7 = 31) | OK |
| Subtotales suman el total (23 + 8 = 31) | OK |
| Zona Norte 34 px; nombre y tajos en una línea | OK |
| Filas de 30 px, texto 12,8 px, cantidades a la derecha | OK |
| Tarjetas de 80 px | OK |
| Sin columna lateral ni espacio muerto | OK |
| Chart.js montado (`Chart.getChart()` devuelve instancia) | OK |
| Sin «Sin estado» en visor | OK |
| Un solo `h2`, ningún `h3` duplicado | OK |
| Filtros Todos / Norte / Sur / tajo recalculan todo | OK |
| Botones de 38 px alineados; pie no tapado por el cuerpo | OK |
| PNG 2360×2356 con gráfica | OK |
| PDF 1 página, 0 cortes huérfanos | OK |
| Reporte abre y exporta en pantalla completa | OK |

### Filtro de tajos de selección múltiple (v13.76)

El filtro de tajo es un **desplegable con casillas** construido a mano; no se
usa `<select multiple>` porque obligaría a mantener `Ctrl`.

**Regla principal: cero casillas marcadas significa «sin filtro de tajo».** No
es un estado de error. El reporte muestra todos los tajos del área activa.

- `filtros.tajos` es siempre un **array**; ya no existe el estado `null`.
- `filtros.tajos = []` → «Todos los tajos»; se usan todos los del área activa.
- «Seleccionar todos» marca **de verdad** todas las casillas del área y guarda
  sus identificadores como selección explícita.
- «Limpiar selección» solo se pinta mientras haya algo marcado (`hidden` cuando
  no hay nada, sin dejar hueco) y lo oculta de inmediato al pulsarlo.
- Desmarcar el último tajo vuelve exactamente al estado «sin filtro».
- El resumen del botón es dinámico: «Todos los tajos», el nombre del tajo,
  «N tajos (todos)» o «N tajos seleccionados».
- Al cambiar de área se **depuran** los tajos que ya no pertenecen a ella
  (`depurarTajosDelArea`), de modo que ninguno quede seleccionado de forma
  oculta.
- `tajosEfectivos(f)` es la única fuente: la selección explícita o, si está
  vacía, todos los tajos del área. Indicadores, bloques, subtotales, total
  general, tendencia y ambas exportaciones usan esa misma lista, calculada
  desde cantidades acumuladas de líneas.
- Las exportaciones se habilitan con `global.total > 0`; una selección vacía ya
  no las bloquea.

Verificado: sin marcar → todos y limpieza oculta · Seleccionar todos → 8
casillas marcadas y limpieza visible · Limpiar → nada marcado, botón oculto y
todos visibles · Parcial (EWP, CRS) → 9 líneas, 4 operativas, 44,4 % · Desmarcar
el último → vuelve a 31 líneas sin errores ni saltos del modal.

### Serie histórica real de la tendencia (v13.75 → v13.76)

La tendencia **no** se limita a los cortes que genera este reporte: se
reconstruye desde `BomRegistrosForm`, el registro operativo diario real, así que
octubre y noviembre existen sin que nadie haya abierto antes el informe.

**La posición es lo estable, no la bomba.** Cada fila del formulario describe una
POSICIÓN reportada en una fecha; la posición se identifica con `ESTACION`
(`ESTAxxx`), no con el código de la bomba. Aplicar las asignaciones actuales a
fechas pasadas daría resultados falsos, porque 80 de los 115 códigos históricos
ya no están en el mapa vigente.

Cadena de resolución:

```text
ESTACION (ESTAxxx) → BomEstaciones.bomba → estación del mapa → tramo → línea completa
```

Si la posición no se resuelve se intenta el código de bomba como respaldo; si
tampoco, la fila se descarta. **Nunca se inventa un estado.**

`seriesHistoricas()` consolida por posición (`porPosicion`, clave `ESTACION`), de
modo que un reenvío del mismo día reemplaza el estado anterior en lugar de
sumarse. `tendenciaDeSerie()` devuelve solo fechas con datos: un día sin registro
**no** se rellena con 0 %, porque cero operatividad y ausencia de registro son
cosas distintas.

El estado de cada línea es `consolidarEstadoLinea()` sobre los estados de sus
bombas, igual que en el reporte vigente; el campo utilizado es `ESTADO`
(`Operativo` / `Standby` / `Down`).

**Cobertura real de la fuente:** 2794 filas en 46 fechas (01/10/2026 →
21/11/2026). Solo 4 de los 9 tajos históricos están definidos en
`CONFIG.lineasCompletas` (CRS, EWP, LA PUENTE, TABACO), por lo que la serie es
necesariamente parcial; la limitación se explica en pantalla y no se rellena.

### Uso y Disponibilidad: cinco tarjetas (v13.80 → v13.82)

El reporte separa dos indicadores que antes se confundían. **No se sustituyen
entre sí**:

| Indicador | Fórmula | Entrada | Qué mide |
| --- | --- | --- | --- |
| **Uso (%)** | operativas / total × 100 | Estado vigente de las líneas | Cuántas líneas completas están operativas ahora |
| **Disponibilidad (%)** | Σ D_i − (k − 1) | Horas reportadas de cada bomba | Qué fracción del tiempo estuvieron disponibles |

«Uso» conserva la fórmula anterior de «Operatividad»; solo cambió el nombre.

**Cinco tarjetas superiores**, en este orden: Líneas totales · Líneas
operativas · Líneas en standby · Uso · Disponibilidad. Debajo queda la franja
compacta solo con **Down** y **En proceso** (Standby ya tiene tarjeta).

**Color por meta**: por debajo de la meta, rojo pastel; igual o por encima,
verde pastel; sin calcular, neutro. Aplica a las tarjetas Uso/Disponibilidad,
a sus celdas de tabla y al relleno de cada segmento de la tendencia.

#### Disponibilidad: fórmula y alcance (v13.91)

El cálculo tiene **tres escalones** y cada uno usa una fórmula distinta:

```text
1. BOMBA     D_i     = (horasOperando + horasStandby)
                       ─────────────────────────────────────
                       (horasOperando + horasStandby + horasDown)

2. LÍNEA     D_linea = Σ D_i − (k − 1)      → respaldo Π D_i si el bruto < 0
             k = bombas de esa línea (son las etapas de la cadena)

3. TAJO      D_tajo  = Σ D_linea_i / n      → promedio aritmético
   ZONA      D_zona  = Σ D_linea_i / n         de las líneas completas
   TOTAL     D_total = Σ D_linea_i / n         incluidas
```

**Nivel 1 — bomba.** `D_i` es una **proporción entre 0 y 1** sacada de las
horas del **último día con reporte** de esa bomba (`BomHistoricoForm`, campo
`fecha`). Se **acumulan todas las filas de ese día**: un turno puede llegar
partido en varios envíos. **No es el estado actual**: una bomba hoy Down puede
tener 0,95 porque ese día alcanzó a operar esas horas. No se convierte Operativo
en 1 ni Down en 0.

**Nivel 2 — línea.** Es la **misma cifra** que muestra la ficha de la línea en el
mapa (`disponibilidadSerie` + `acumuladoHistorico` + `disponibilidadDeHoras`),
así que el reporte y el mapa coinciden línea por línea. Aquí `k` **sí** cuenta
bombas, porque son las etapas reales de la cadena. El conjunto **L5/L6 aporta una
sola disponibilidad**, calculada con su topología; no se duplica por sus dos
entradas.

**Nivel 3 — tajo, zona y total.** **Promedio aritmético simple** de las
disponibilidades de las líneas completas del alcance:

- Cada línea pesa **1**, sin importar cuántas bombas tenga.
- **No** se aplica `Σ D_i − (k − 1)` entre líneas: las líneas no están en serie
  entre sí.
- **No** se reúnen todas las bombas del tajo como una sola serie.
- **No** se pondera por bombas, tramos ni niveles.

Ejemplo de comprobación: Tajo A con 5 líneas al 80 % y Tajo B con 1 línea al
20 % → `(5 × 80 + 1 × 20) / 6 = 70 %`. Un promedio de porcentajes de tajo daría
50 %, que es incorrecto.

Se promedia con **precisión completa** y se redondea solo para mostrar.

**Datos disponibles y cobertura.**

- Un **0 % real entra al promedio**; un valor **ausente no se convierte en 0 ni
  en 100** — se excluye y el resultado se marca como parcial.
- La tarjeta muestra **«Calculado sobre 19 de 31 líneas»** cuando la cobertura no
  es total, para no presentar un promedio parcial como si representara todo el
  alcance.
- Si **ninguna** línea del alcance tiene disponibilidad calculable se muestra
  `—` con la explicación, sin inventar un porcentaje.
- El `title` de la tarjeta desglosa: `Promedio de las disponibilidades de las
  líneas completas incluidas · N de M línea(s) · suma X % ÷ N = Y %`.

**Comprobaciones del criterio.**

| Caso | Resultado |
| --- | --- |
| Cinco líneas 90 / 80 / 95 / 70 / 85 | **84 %** |
| Una línea con 29,2 % | **29,2 %** |
| Dos líneas 100 % y 0 % | **50 %** (el 0 % real entra) |
| Cinco líneas al 80 % + una al 20 % | **70 %** |
| Una línea 100 % y otra sin dato | **100 %**, cobertura 1 de 2 |

### Tajos incluidos en el reporte (v13.85)

`CONFIG.reporte.tajosHabilitados` es una **lista blanca**: el reporte solo
trabaja los tajos que tienen estaciones en el **mapa operacional**.

```text
EWP · TABACO · EMBALSE 140 · CRS · LA-PUENTE · RETENCION · COMUNEROS · EJEMPLO
```

`CONFIG.lineasCompletas` contiene **31 líneas** repartidas en esos 8 tajos:
EWP 5, TABACO 3, LA-PUENTE 3, EMBALSE 140 3, CRS 4, COMUNEROS 5, EJEMPLO 3,
RETENCION 5.

- Solo entran las bombas que están dibujadas en el mapa. Un tajo sin estaciones
  en el mapa **no aparece** en el reporte, aunque exista en la lista de
  estaciones de SharePoint.
- Con la lista vacía no se filtra nada (compatibilidad hacia atrás).
- El total de líneas se **recalcula** desde las definiciones; nunca se escribe
  un 31 fijo en el código.

### Agrupaciones del período (v13.77 → v13.80)

Las pestañas controlan la **agrupación real** de los datos, no solo la ventana.
Cada punto es un día, una semana ISO, un mes o un año.

| Pestaña | Ventana que abre | Un punto por |
| --- | --- | --- |
| **Día** (inicial) | El último mes con datos (el actual si hay datos de hoy) | Día del calendario |
| **Semana** | Las últimas 10 semanas ISO | Semana ISO |
| **Mes** | El año del ancla, enero … diciembre | Mes |
| **Año** | Del primer año con registros al año del ancla | Año |

- **Semana ISO-8601**: el número se deduce del jueves de la semana, así que S53
  aparece cuando el año la tiene. La etiqueta es «S07», no la fecha del corte.
- **Flechas**: en Día cambian de mes; en Semana, de bloque de 10 semanas; en
  Mes y Año, de año. La pestaña activa siempre abre su contexto previsible, así
  que volver a «Día» desde «Año» nunca aterriza en un mes vacío.
- **Restablecer** vuelve a «Día» con el mes actual, sin tocar área ni tajos.
- Al cambiar de pestaña se ancla en el **último dato visible** (recortado a
  hoy), no en el inicio del rango.

**Selector de indicador de la gráfica (v13.97 → v13.99).** La gráfica de
tendencia permite elegir qué se dibuja con un selector segmentado en su
cabecera: **Disponibilidad** (por defecto), **Uso** o **Ambos**. El selector
solo afecta a la gráfica; las cinco tarjetas y las tablas mantienen su
funcionamiento con ambos indicadores.

| Indicador | Título | Identidad visual |
| --- | --- | --- |
| Disponibilidad | «Tendencia de disponibilidad» | Teal `#00AFAA`, marcador **circular**, relleno pastel por meta |
| Uso | «Tendencia de uso» | Azul `#00649E`, marcador **cuadrado**, relleno pastel por meta |
| Ambos | «Tendencia de disponibilidad y uso» | Ambas curvas, **sin relleno** para no taparse, eje 0–100 % |

- La elección **se conserva** al cambiar fechas, área, tajos, líneas,
  «Solo con datos» o granularidad.
- Cambiar de indicador **solo repinta la gráfica**: no reconstruye el modal, así
  que no se pierden foco ni estado y nunca se acumulan instancias de Chart.js
  (verificado: 1 instancia tras cambios repetidos y 6 cambios de granularidad).
- La leyenda nombra cada indicador visible, la meta y la ausencia de datos.
- El tooltip de «Ambos» muestra la fecha y **cada indicador con su nombre y
  porcentaje**; en Uso añade «N de M líneas operativas» y en Disponibilidad
  «promedio de N líneas con horas».
- La ausencia se evalúa **por separado para cada indicador**: si hay Uso y falta
  Disponibilidad, la curva de Uso se conserva y solo se marca la ausencia de
  Disponibilidad.

**Disponibilidad histórica por fecha.** Cada corte diario se reconstruye con
**sus propios datos**: las horas de cada posición se acumulan (igual que en el
indicador actual) y la línea se combina con su topología. Luego:

```text
D_día   = promedio de las D_linea del corte
D_grupo = Σ(numerador de líneas-día) / Σ(líneas-día)   ← no promedio de promedios
```

Nunca se repite el valor actual ni se deriva de Uso. Verificado: el último punto
diario de Disponibilidad coincide con la tarjeta del reporte en el mismo corte y
filtros (**94,7 %**, 19 líneas de 31) — antes no coincidía porque la serie
histórica resolvía la línea por **tramo** y perdía las bombas compartidas
(la bomba 5000228 sirve a CRS-L2 y RET-L2); ahora se resuelve con
`equiposDeDefinicion`, la misma vía del indicador actual.

**Exportación.** PNG y PDF llevan exactamente el modo elegido, con el título
correspondiente («Tendencia de disponibilidad», «Tendencia de uso» o «Tendencia
de disponibilidad y uso»), el período, los ejes, la leyenda y la meta. Nunca se
escribe «Mixto».
**Etiquetas de valor sobre cada punto (v13.92 → v13.96).** El plugin
`pluginEtiquetas` dibuja el porcentaje sobre cada punto con información real en
**las cuatro agrupaciones**. Antes existía un umbral (`maximo: 14`) que
descartaba todas las etiquetas cuando había más de 14 puntos, así que en «Día»
(30-31 puntos, uno por día del mes) no aparecía ninguna.

- Formato uniforme: un decimal como máximo y coma decimal — `50 %`, `53,1 %`.
- Los **0 % reales** se etiquetan; los puntos rojos de ausencia y las fechas
  futuras **no** (`sinDatos` y `futuros` llegan al plugin como series auxiliares).
- **Autoajuste de tamaño**: con un punto por día la ranura horizontal es de
  ~27 px y un texto a 9 px mide justo 27 px. El plugin reduce la tipografía
  hasta que la etiqueta más ancha cabe en la ranura con 4 px de margen (mínimo
  6,5 px). En «Día» termina en 7 px y un ancho de 21,6 px.
- **Colocación con detección de colisión real en 2D**: cada etiqueta prueba
  varios desplazamientos verticales (arriba y abajo del punto) y se queda con el
  primero que no choque con ninguna ya colocada. Alternar niveles por paridad no
  basta, porque la altura del punto varía con el valor y el desplazamiento puede
  cancelarse.
- Halo blanco (`strokeText`) para que el número se lea sobre el relleno pastel
  y sobre la línea.
- En PDF y PNG se aplica la misma lógica a escala 2×, así que las etiquetas
  salen completas.

**Nota de cobertura.** Distingue tres cosas: intervalos con información,
intervalos transcurridos sin registro y **intervalos futuros** (no medibles,
no son fallas). En Día se lee «21 de 26 días transcurridos con información · 5
sin registro · 4 futuros, todavía no medibles».

**Cálculo de la agrupación.** Se toma un corte diario válido por fecha
(deduplicado según el criterio existente) y se **suman líneas**:

```text
Operatividad del período =
Σ líneas operativas de los cortes válidos del grupo
─────────────────────────────────────────────────── × 100
Σ líneas totales de esos mismos cortes
```

Nunca se promedian porcentajes de tajos ni se pondera un día por tener más
envíos.

**Calendario completo y huecos.** El eje NO se construye solo con las fechas que
tienen registro —eso escondería los huecos y uniría días no consecutivos—. Se
genera el calendario completo del rango y cada casilla queda en uno de tres
estados:

| Estado | `operatividad` | Representación |
| --- | --- | --- |
| Con dato | El valor real (incluido **0 %**) | Punto y línea azul |
| Sin dato (transcurrido) | `null` + `sinDatos: true` | Punto rojo en la base + punteada roja |
| Futuro | `null` + `futuro: true` | Sin marca: no es una falla de información |

- La línea azul se **interrumpe** (`spanGaps: false`), no atraviesa el hueco.
- La punteada roja baja desde el último dato válido hasta la base, recorre los
  huecos consecutivos y vuelve a subir hasta el siguiente dato válido.
- La capa roja es **solo visual**: esos ceros gráficos no entran en cálculos,
  promedios, indicadores ni cortes guardados.
- Un **0 % real** es un punto azul en cero; `esHueco[dataIndex]` decide el punto
  rojo, no el valor `0`, para no confundirlos.
- La meta es una línea discontinua **gris**, distinta de la ausencia.

**Leyenda:** Uso (azul continua, con relleno verde o rojo según la meta) · Sin
datos (punto rojo y punteada) · Meta 90 % (gris discontinua). El pie del
documento exportado aclara que la marca roja en la base **no** representa 0 % de
uso.

**Cobertura parcial** se informa en la nota y en el tooltip
(`p.parcial` → «cobertura parcial: N de M días con información»), calculada con
los cortes válidos. Los días faltantes no se convierten en ceros.

### Verificación (v13.82)

| Prueba | Resultado |
| --- | --- |
| Día · noviembre | 30 puntos: 21 con dato, 5 sin dato (22–26/11), 4 futuros (27–30/11) |
| Semana · últimas 10 | 10 puntos S39–S48, 8 con dato, 2 sin dato |
| Mes · 2026 | 12 meses, 2 con registro, 9 sin dato, 1 futuro |
| Año · rango | 1 punto (2026); se informa el valor real porque no hay evolución |
| Navegación Año → Semana → Día | Siempre abre un contexto con datos, sin gráfica vacía |
| 0 % real vs hueco | Punto azul en 0 y punto rojo en la base: no se confunden |
| Cinco tarjetas | Orden correcto, pastel rojo en Uso (< 90 %), Standby sin duplicar |
| Disponibilidad · promedio de líneas | 19 líneas con dato de 31 → promedio de sus D_linea, marcado como parcial |
| Cobertura de líneas | Con 19 de 31 líneas con dato: «Calculado sobre 19 de 31 líneas» |
| Ejemplo 0,90 / 0,95 / 0,98 · k = 3 | 83 % |
| Líneas totales | Recalculadas desde las definiciones: **31** en 8 tajos |
| Gráfica vs exportación | PNG y PDF con las 5 tarjetas, 8 columnas y la tendencia |

### Causa del PDF vacío y su corrección

El PDF se generaba con **dos transformaciones encadenadas**: una matriz colocaba
la imagen en el espacio de la página y una segunda la posicionaba usando sus
dimensiones en píxeles dentro de ese espacio ya escalado. El resultado era una
imagen desplazada fuera del `MediaBox`: el archivo abría, pero la hoja estaba en
blanco.

Ahora cada página coloca la **imagen completa una sola vez**, con su altura ya
escalada al ancho útil, y el `MediaBox` recorta la franja que corresponde. Se
añadieron tres salvaguardas para que nunca se descargue un archivo vacío como si
hubiera terminado bien:

- `esperarRender()` — espera `document.fonts.ready` y dos
  `requestAnimationFrame` antes de capturar, de modo que Chart.js ya esté pintado.
- `validarCaptura()` — cuenta píxeles no blancos y aborta si la captura salió en
  blanco.
- Comprobaciones de tamaño mínimo en JPEG, PNG y PDF; si algo falla se muestra el
  error en un toast y no se descarga nada.

### Verificación de exportaciones (v13.76)

| Prueba | Resultado |
| --- | --- |
| PDF con EWP + CRS (normal) | 295 328 bytes, JPEG 2360×1776 embebido, cabecera y ambas zonas legibles |
| PDF desde pantalla completa | JPEG 2360×2356, tendencia completa y nítida |
| PNG con selección múltiple | 307 279 bytes, 2360×1776, gráfica incluida |
| PNG desde pantalla completa | 418 298 bytes, 2360×2356 |
| Inspección visual del PDF | Cabecera, indicadores, Zona Norte, Zona Sur, total y tendencia legibles |
| PNG con todos los tajos | Ambos bloques, subtotales y total general presentes |
| Modal en pantalla completa | 1366×768, ambas zonas visibles, desplazamiento vertical normal |
| Cerrar con fullscreen activo | Modal cerrado y modo de pantalla completa conservado |

**Causa del error «reporte.js: Unexpected token '.'» (corregido en v13.76).** Una
limpieza automática eliminó una línea de más y dejó un `.then(` huérfano en
`exportarPNG` y `exportarPDF`; el archivo completo dejaba de parsear, por lo que
el botón «Reporte» no abría el modal. Se reconstruyeron ambas funciones y se
verificó el parseo del archivo servido antes de publicar.

## 📊 Disponibilidad en la ficha del conjunto (v13.47 → v13.49)

**Indicadores jerarquizados:** tres tarjetas principales (líneas totales,
líneas operativas, operatividad con la meta del 90 % como referencia) y debajo
una franja compacta con Standby · Down · En proceso · Sin estado. Cada estado
lleva **punto de color + texto + cantidad**, y los ceros se muestran.

**Dos bloques por zona:** `ZONA NORTE` y `ZONA SUR` apilados verticalmente y a
todo el ancho —nunca lado a lado, porque comprimiría las columnas—. Cada bloque
tiene cabecera destacada con el nombre una sola vez, número de tajos, resumen y
su tabla con **fila Subtotal**. La columna «Área» se elimina porque la cabecera
ya identifica la zona.

Columnas: `Tajo | Líneas | Operativas | Standby | Down | En proceso | Sin estado | Operatividad %`.
Tajos a la izquierda, cantidades y porcentajes a la derecha, un decimal.

**Total general:** uno solo, después de ambos bloques.

**Una sola cabecera:** el encabezado del modal ya no repite fechas; el documento
interior muestra título, identificación institucional, corte de datos y
generación una única vez.

### Filtros y tendencia

| Selección | Qué se muestra |
| --- | --- |
| Todos | Ambos bloques |
| Norte o Sur | Solo el bloque elegido |
| Un tajo | Ese tajo dentro de su zona |

Tarjetas, subtotales, total y tendencia responden a la misma selección.

**Tendencia de operatividad de líneas:** serie histórica real reconstruida desde
`BomRegistrosForm`, meta 90 % configurable y tooltip con fecha, líneas
operativas, total y porcentaje. Ver «Serie histórica real» y «Agrupaciones del
período» más arriba.

### Separación de históricos

La lista `BomReporteCortes` guarda ahora `Metrica` y `Criterio`. Los cortes
antiguos calculados sobre BOMBAS se migraron a `Metrica = "bombas"` /
`Criterio = "bomba-v1"`; los nuevos van como `Metrica = "lineas"` /
`Criterio = "linea-completa-v1"`.

- La tendencia de líneas **filtra por métrica**: un corte de bombas no puede
  aparecer aunque comparta fecha, área y tajo.
- La clave de guardado incluye métrica y criterio:
  `lineas|linea-completa-v1|YYYY-MM-DD|AREA|TAJO`. Así un corte de líneas no
  sobrescribe uno de bombas.
- El guardado sigue siendo **idempotente**: se busca la clave y se hace `MERGE`,
  nunca se inserta dos veces el mismo corte.

### Exportación

PNG y PDF reproducen la misma organización: cabecera, indicadores, franja,
bloques Norte/Sur con subtotales, total general y tendencia.

- **PNG:** canvas a 2× (1240 px lógicos), documento completo sin filtros ni
  botones.
- **PDF:** A4 paginado. Los inicios de zona y los cierres de tabla se registran
  en `cv.__cortes`; el paginador desplaza un corte de página que caería dentro
  de una zona para no separar su cabecera de la primera fila.
- Ambos usan la **copia congelada** de `datosActuales`.

### Pantalla completa

En fullscreen el navegador solo pinta el subárbol del elemento en fullscreen.
`abrir()` **mueve el modal** al contenedor en fullscreen (no basta el z-index) y
`cerrar()` lo devuelve a `<body>`. Verificado: modal visible y exportaciones
funcionando dentro de fullscreen, y al cerrar se conserva el modo, el zoom, el
centro y la selección.

### Verificación ejecutada

| Comprobación | Resultado |
| --- | --- |
| EWP = 5 líneas completas (L5/L6 como una) | OK |
| Tabaco = 3 líneas, 3 bombas cada una | OK |
| Sin duplicación por tramos ni continuación compartida | OK |
| L5/L6 con 4 bombas únicas (2 compartidas una vez) | OK |
| Suma de categorías = total (15+9+0+7+0 = 31) | OK |
| Subtotales suman el total (23 + 8 = 31) | OK |
| Cambiar una bomba no altera identidad ni cantidad | OK (por diseño: posiciones) |
| Árbol, indicadores, informe y exportaciones coinciden | OK |
| Reporte abre y exporta en vista normal y fullscreen | OK |
| Tres botones alineados, sin desbordes | OK |
| Cortes antiguos de bombas fuera de la tendencia de líneas | OK (10 migrados) |
| Sin avisos `[ESTADO] Valor no reconocido` | OK |

## 📊 Disponibilidad en la ficha del conjunto (v13.47 → v13.49)

Acceso: botón **Reporte** en el mapa, en la misma fila de **Capas**
(`#mapa-reporte-toggle`, icono `fa-file-alt`, tooltip «Ver reporte operativo de
bombas»). El botón de tajos/diagrama (`fa-sitemap`) **se conserva**.

Al pulsarlo se abre un modal amplio con la vista previa. **No descarga nada**
hasta que el usuario pulsa «Descargar».

### Fuentes de datos

| Dato | Origen |
| --- | --- |
| Bombas y estado vigente | El mismo objeto que alimenta el mapa (`operationalMapState.stations`), leído por `App.puenteReporte()` porque vive en el closure de `app.js` |
| Cortes históricos | Lista `BomReporteCortes` (una fila por fecha/área/tajo) |
| Meta de operatividad | `CONFIG.reporte.metaOperatividad` (inicial 90 %) |

### Criterio de conteo

- **Una bomba física cuenta una sola vez**, por su código `5000xxx`. El sufijo
  de línea se elimina: `5000304-L3` y `5000304` son el mismo equipo.
- **`equipoId` NO se usa como identificador.** En `BomEstaciones` trae el código
  de nivel (`1`, `2`, `B1`, `B2`, `B3`) repetido en varias filas; usarlo fusionaba
  bombas distintas y el total bajaba de 47 a 43.
- Puntos de nivel, empalmes y sumideros **no son equipos**: se excluyen.
- El estado es el **individual** de cada bomba. Una línea Down no convierte sus
  bombas en Down.

### Fórmula

```
Operatividad (%) = (Bombas en estado Operativo / Total de bombas) × 100
```

Es **distinta** de la disponibilidad por horas `(op + standby) / total` que usan
las fichas de línea y conjunto. Los subtotales se calculan con las cantidades
acumuladas; nunca se promedian porcentajes de tajos.

### Clasificación de áreas (`CONFIG.reporte.areas`)

| Área | Tajos |
| --- | --- |
| **Norte** | EWP, Laguna Retención, CRS, Tabaco, Tabaco-Diésel, La Puente, Annex, Laguna Norte, Embalse 140 |
| **Sur** | Patilla, El Ejemplo, Comuneros, Tajo 831, Tajo 100, Oreganal |
| **Por clasificar** | Cualquier tajo sin correspondencia |

La comparación normaliza acentos, mayúsculas y separadores, y acepta los alias
reales de `BomEstaciones` (`RETENCION`, `EJEMPLO`, `EMBALSE 140`, `LA-PUENTE`…).
Para mover un tajo de área basta añadir su alias a la config.

### Tendencia

- Gráfica SVG con los últimos `CONFIG.reporte.tendenciaCortes` (7) cortes.
- Meta configurable dibujada como línea punteada.
- Tooltip por punto: `fecha: % · operativas de total bombas operativas`.
- Los filtros de área y tajo **también se aplican** a la tendencia.

**Persistencia sin duplicar.** Cada apertura guarda el corte del día en
`BomReporteCortes` con `Title = "YYYY-MM-DD|AREA|TAJO"`. Antes de insertar se
busca esa clave y, si existe, se actualiza con `MERGE`. Abrir o recargar el
reporte cien veces deja las mismas filas.

### Exportación

No se añadieron dependencias. El PNG y el PDF se generan desde código propio:

- **PNG**: el reporte se redibuja en un `<canvas>` a **2×** (2480 px de ancho).
  Se exporta el documento completo, no la parte visible del modal, y sin
  botones, filtros ni barras de desplazamiento.
- **PDF**: PDF 1.4 escrito a mano (cabecera `%PDF-1.4`, tabla `xref`, `%%EOF`),
  con la misma imagen embebida como JPEG y **paginación automática** en A4
  cuando el contenido supera una página.

Ambas usan la **copia congelada** de `datosActuales`: una sincronización en vivo
a mitad de la exportación no mezcla valores.

### Sincronización en vivo

`SyncBombeo` llama a `ReporteBombeo.alSincronizar()` tras aplicar los datos. Si
el modal está abierto se repinta con los nuevos datos **sin cerrarlo** y sin
perder los filtros elegidos.

### Verificación ejecutada (v13.58, datos reales)

| Comprobación | Resultado |
| --- | --- |
| Botón sustituye la ubicación pedida y el de tajos sigue | OK |
| Abrir el reporte no descarga nada | OK |
| Filtros actualizan tarjetas, tabla y gráfica | OK (Norte 39 · Sur 8 · Todos 47) |
| Bombas compartidas no se duplican | OK (47 únicas, 0 duplicados) |
| Suma de estados = total | OK (23 + 17 + 0 + 7 = 47) |
| Subtotales suman el total | OK (39 + 8 = 47) |
| PNG y PDF coinciden con la vista previa | OK (288 KB / 228 KB, `%PDF-1.4`, 1 página) |
| Cerrar devuelve al mismo punto del mapa | OK (no se toca cámara ni selección) |
| Cortes persistidos sin duplicar | OK (8 filas tras varias aperturas) |

## 📊 Disponibilidad en la ficha del conjunto (v13.47 → v13.49)

La ficha de un conjunto muestra **cuatro niveles de lectura**, cada uno con su
propia fuente. No se mezclan ni se derivan unos de otros.

| Nivel | Dónde se ve | De dónde sale |
| --- | --- | --- |
| **Último turno** | Tarjeta «Disponibilidad último turno» | Último día con reporte de cada posición, con la topología aplicada |
| **Período** | Tarjeta «Disponibilidad del período» | Todas las horas del rango elegido, con la topología aplicada |
| **Por bomba** | Píldora `Disp.` dentro de cada tarjeta y del nodo del recorrido | `(op + standby) / total` de **su** último reporte |
| **Bloque en paralelo** | Tarjeta «Paralelo» junto a la marca de unión | `Σ(Di×Vi)/Vsis` del bloque, con el período elegido |

### Navegación en ambos sentidos (v13.52 → v13.54)

Los indicadores son **formato estándar en toda ficha**, sin importar si la línea
tiene topología declarada o no:

| Ficha | Disponibilidad último turno | Disponibilidad del período | `Disp.` por bomba | Caja «Paralelo» |
| --- | --- | --- | --- | --- |
| Conjunto EWP L5/L6 (paralelo + serie) | Sí | Sí | Sí | Sí |
| Línea simple (Tabaco, La Puente, CRS…) | Sí | Sí | Sí | No aplica |

`pintarDisponibilidadPorBomba()` corre siempre, haya o no topología. La caja del
paralelo solo aparece cuando `topologiaDe()` declara un bloque en paralelo.

**Enlace inverso bomba → línea.** En la ficha de una bomba, el botón
`Ver línea <id>` (o `Ver conjunto <nombre>` si la línea pertenece a un conjunto)
abre la ficha de su línea. Va **en la misma fila** de los botones de estado, al
final y pegado a la foto, para no agregar altura a la ficha:

```
Estado de la bomba
[Operativo] [Standby] [Down]              [↗ Ver línea LIN-3-B1]
```

Implementación: `bindVerLineaDesdeBomba()` conecta `[data-ver-linea]` y llama a
`showLinea()`, que ya resuelve por sí solo si debe abrir un conjunto.

### Separación estricta: fechas vs. último turno (v13.51)

**El selector de fechas solo mueve «Disponibilidad del período».** Todo lo demás
se calcula siempre con el último reporte de cada bomba:

| Elemento | ¿Lo afecta el selector de fechas? |
| --- | --- |
| Tarjeta «Disponibilidad último turno» | **No** |
| Píldora `Disp.` de cada bomba (lista y recorrido) | **No** |
| Cajita «Paralelo» del recorrido | **No** |
| Tarjeta «Disponibilidad del período» | **Sí** |

Los tres primeros comparten la misma base temporal a través de
`historicosDeUltimoTurno(porBomba)`, que recorta cada bomba a **su** último día
con reporte. Así la cajita del paralelo y la tarjeta de último turno no pueden
mostrar cifras distintas por accidente.

### Dónde aparece la disponibilidad individual

- **En la lista «Bombas del conjunto»**: dentro de la misma tarjeta, entre el
  nombre y la píldora de estado, con la etiqueta `Disp.`.
- **En el recorrido**: una píldora compacta sobre cada nodo de bomba.

El color de ese número sigue al **valor**, no al estado de la bomba:

| Rango | Color |
| --- | --- |
| ≥ 90 % | Verde `#30903A` |
| 70 – 89 % | Azul `#00649E` |
| 50 – 69 % | Stone `#BEA791` |
| < 50 % | Rojo `#BC3D17` |

El `title` de cada píldora declara el cálculo completo:
`Último reporte 2026-11-21: (17 op + 7 sb) / 24 h = 100%`.

### Filtros de fecha persistentes y recorte al último dato

- El rango **persiste entre fichas** (bombas y líneas) en
  `localStorage["energia.bombeo.filtros.v1"]`. Es una preferencia de lectura,
  no un dato de negocio; si el almacenamiento está bloqueado se sigue en
  memoria sin romper nada.
- La granularidad (Día / Semana / Mes) también se recuerda.
- El `hasta` por defecto **se recorta al último día con datos**: si el último
  reporte es el 21, el período muestra `1 nov – 21 nov`, no `1 dic`. Un rango
  heredado que exceda el tope se recorta; uno que quede fuera del histórico se
  descarta y se vuelve al período por defecto.

## 🧮 Disponibilidad por topología: serie, paralelo y mixto (v13.46)

El indicador ya **no aplica serie a todo**: reconoce cómo están conectadas las
etapas de cada recorrido. Configuración en `CONFIG.disponibilidad`.

### Fórmulas

Se trabaja **siempre entre 0 y 1** (`95 % = 0.95`) y se convierte a porcentaje
solo al presentar.

| Configuración | Fórmula | Nota |
| --- | --- | --- |
| **Serie** | `Ds_bruto = Σ D_i − (k − 1)` | `k` = etapas en serie, contando los bloques equivalentes ya calculados como UNA |
| **Paralelo** | `D_pa = Σ (D_i × V_i) / V_sis` | `V_sis` debe ser > 0; no se sustituye por `Σ V_i` salvo que la config lo declare |

**Límite de la fórmula lineal y corrección aplicada (v13.48).**
`Σ D_i − (k − 1)` es la **aproximación lineal** del producto de la cadena:

```
D_i = 1 − q_i   ⇒   Π D_i ≈ 1 − Σ q_i = Σ D_i − (k − 1)
```

Es válida mientras las indisponibilidades sean pequeñas. Cuando `Σ D_i < (k − 1)`
el bruto sale negativo y la aproximación deja de representar la cadena: **no
existe una disponibilidad negativa**. Ejemplo real (EWP, 20–21 nov): con las
bombas al 38.5 %, 56.3 %, 56.3 % el bruto daba **−49 %** y la tarjeta mostraba
0 %, aunque el conjunto sí estuvo operando.

Por eso el comportamiento es:

| Situación | Resultado mostrado |
| --- | --- |
| `Ds_bruto ≥ 0` | `Σ D_i − (k − 1)` (metodología aprobada) |
| `Ds_bruto < 0` | `Π D_i`, acotado a `[0, 1]`, con el bruto y el producto en el tooltip |

Nunca se recorta en silencio: `bruto`, `producto` y `metodo` (`lineal` /
`producto`) viajan siempre en el resultado de `disponibilidadSerie()` para poder
auditarlo. El tooltip lo declara:
`(Σ D_i − (k−1) = −49.0%, fuera de rango; se usa Π D_i = 12.2%)`.

Verificación de los 5 casos tras el cambio:

| Caso | Esperado | Obtenido |
| --- | --- | --- |
| Serie 90 % y 95 % | 85 % | 85 % |
| Paralelo 50/50 de 90 % y 70 % → 80 %, en serie con 95 % y 98 % | 73 % | 73 % |
| Una entrada 0 %, otra 100 %, comunes 100 % | 50 % | 50 % |
| Todas al 100 % | 100 % | 100 % |
| EWP 20–21 nov (bruto negativo) | — | 12.2 % (antes 0 %) |

**Resultados > 100 %.** No se recortan: se avisa
`Resultado superior a 100 %: revisar capacidades, denominador o duplicados`, para
que el error se investigue en lugar de maquillarse.

### Los tres datos que NO se mezclan

| Dato | De dónde sale | Para qué sirve |
| --- | --- | --- |
| `D_i` | **Horas** del reporte: `(op + standby) / (op + standby + down)` | Disponibilidad |
| `V_i` | Configuración (`referenciaCapacidad` + `pesos`) | Solo **pesa** en paralelo |
| Estado actual | `BomEstaciones` / último reporte | Solo **color** y alertas |

Un estado actual **Down no convierte el histórico en 0 %**. Una bomba Down puede
tener 75 % de disponibilidad en su último reporte, y así se muestra.

### Bloques y topologías (config)

```javascript
disponibilidad: {
    bloques: {
        "EWP-L5L6-FONDO": {
            nombre: "Alimentación de fondo L5/L6",
            referenciaCapacidad: 1,          // V_sis
            unidades: "aporte relativo a la capacidad prevista (0–1)",
            fuente: "[CONFIRMADO POR EL USUARIO] cada bomba del fondo aporta la mitad…",
            entradas: [
                { posicion: "L5-FONDO", peso: 0.5 },
                { posicion: "L6-FONDO", peso: 0.5 }
            ]
        }
    },
    topologias: {
        "EWP-L5L6": {
            etapas: [
                { tipo: "paralelo", bloque: "EWP-L5L6-FONDO" },
                { tipo: "bomba", posicion: "L5/L6-20" },
                { tipo: "bomba", posicion: "L5/L6+40" }
            ]
        }
    }
}
```

Las posiciones son **estables** y los equipos se resuelven **dinámicamente** con
`equipoVigenteDePosicion()`: reemplazar una bomba no obliga a tocar la
topología. El **50/50 es exclusivo de EWP L5/L6**; ningún otro conjunto lo
hereda.

### Cálculo

1. Cada bloque en paralelo se resuelve **primero** (`D_pa`).
2. Ese resultado entra como **una etapa** en la cadena en serie.
3. La serie se aplica sobre las etapas resueltas, no sobre las bombas sueltas.

No se decide si hay paralelo por cercanía de marcadores ni por compartir
destino: solo por las conexiones configuradas.

### Verificaciones ejecutadas (v13.46)

| Caso | Esperado | Obtenido |
| --- | --- | --- |
| Serie 90 % y 95 % | 85 % | **85 %** ✅ |
| Paralelo 50/50 de 90 % y 70 % | 80 % | **80 %** ✅ |
| Ese paralelo en serie con 95 % y 98 % | 73 % | **73 %** ✅ |
| Entrada 0 % + 100 %, comunes 100 % | 50 % | **50 %** ✅ |
| Todas al 100 % | 100 % | **100 %** ✅ |
| Serie con bruto negativo | 0 % + bruto conservado | **bruto −140 %, muestra 0 %** ✅ |
| `V_sis = 0` | Datos insuficientes | **motivo: «V_sis debe ser mayor que cero»** ✅ |

### Validación con los datos reales de EWP L5/L6

Horas leídas de `registrosForm` (21 registros por bomba):

| Bomba | Último día (21/11) | Período completo |
| --- | --- | --- |
| 5000221 (L5-FONDO) | op 17 + sb 7 = **100 %** | 504 h → **83.13 %** |
| 5000247 (L6-FONDO) | op 7 + sb 17 = **100 %** | 504 h → **83.93 %** |
| 5000231 (L5/L6-20) | op 17 + sb 7 = **100 %** | 504 h → **83.93 %** |
| 5000294 (L5/L6+40) | op 10 + sb 14 = **100 %** | 505 h → **83.96 %** |

**Último reporte:** `D_fondo = 0.5×1.00 + 0.5×1.00 = 1.00` →
`1.00 + 1.00 + 1.00 − 2 = 1.00` → **100 %**.

**Período completo:** `D_fondo = 0.5×0.8313 + 0.5×0.8393 = 0.8353` →
`0.8353 + 0.8393 + 0.8396 − 2 = 0.5142` → **51.4 %**.

Ese 51.4 % es correcto: con tres etapas en serie y una disponibilidad de ~84 %
en cada una, la resta `Σ D − (k−1)` deja el resultado muy bajo por diseño de la
fórmula. **Es el comportamiento esperado de la metodología, no un error de
cálculo.**

### Dónde se ve

- **«Disponibilidad actual»** → último reporte diario de cada posición. Si las
  bombas tienen fechas distintas, el tooltip dice
  `Fechas distintas (…): no es una medición simultánea.`
- **«Disponibilidad del período»** → mismo cálculo sobre el rango elegido, sin
  reemplazarse por la del último día.
- Ambas muestran **«Datos insuficientes»** cuando faltan horas o el denominador
  es cero; nunca un 0 % engañoso.

El color del conjunto sigue saliendo del estado vigente (una bomba Down pinta
rojo), pero **el porcentaje se calcula aparte**.

## 📋 Bitácora de cambios del mapa (v13.37 → auditoría persistente v13.41-v13.43)

Botón **«reloj»** en el stack de controles del mapa (`#mapa-log-toggle`), junto
a créditos, pantalla completa y recentrar.

### ¿Dónde se guarda? (respuesta corta: en SharePoint)

Los eventos se escriben en la lista **`BomBitacora`**. Por eso:

- **Sobreviven a la recarga.** El panel lee la lista al abrirse y mezcla los
  eventos de SharePoint con los de la sesión (sin duplicar).
- **Los ve todo el equipo**, no solo quien tenía la página abierta.
- **Hay dos autores posibles**, y ambos quedan registrados:

| Columna | Qué significa | Quién la pone |
| --- | --- | --- |
| `Author` / `Created` | Quién registró el evento (sesión abierta) y cuándo | SharePoint automáticamente |
| `AutorSharePoint` | **`Editor` real del registro modificado** | La app, leyendo `$expand=Editor` |
| `FechaSharePoint` | **`Modified` real del registro modificado** | La app |

Es decir: si el lunes alguien cambia `5000247` a Down en SharePoint y el martes
otro abre la intranet, la bitácora dice **quién cambió el dato el lunes** y
**cuándo**, no quién lo detectó.

### Columnas de `BomBitacora`

| Columna | Tipo | Contenido |
| --- | --- | --- |
| `Title` | Texto 255 | Resumen del cambio (`Bomba 5000247: Operativo → Down`) |
| `Lista` | Texto 120 | Lista de origen (`BomEstaciones`, `registrosForm`, `Sistema`…) |
| `Equipo` | Texto 60 | Código de bomba o id de línea afectado |
| `TipoEvento` | Texto 60 | `estado`, `linea`, `curvas`, `reportes`, `sistema` |
| `Detalle` | Texto 255 | Descripción del cambio |
| `ValorAnterior` / `ValorNuevo` | Texto 120 | El antes y el después |
| `AutorSharePoint` | Texto 120 | `Editor` real del registro modificado |
| `FechaSharePoint` | Fecha y hora | `Modified` real del registro modificado |

Se creó por REST: `POST /_api/web/lists` con `BaseTemplate: 100`, y los campos
con `SP.FieldText` / `SP.FieldDateTime`. **No toca ninguna lista de datos**: la
sincronización solo *añade* filas a la bitácora, nunca escribe estados
derivados sobre las bombas ni sobre `BomLineas`.

### Qué muestra el panel

Cada entrada: icono por severidad, título, **el cambio con el antes tachado y el
después en verde**, y debajo **quién** (con icono de usuario), **cuándo** y
**en qué lista**. Filtros por lista con contador; se cierra con ✕, `Escape` o
clic fuera. El panel se ancla al botón y se recoloca al hacer scroll y al
redimensionar (antes podía quedar fuera de la vista).

### Configuración

```javascript
sync: {
    activo: true,
    intervaloMs: 30000,
    intervaloReportesMs: 120000,
    listaBitacora: "BomBitacora",
    guardarBitacora: true      // false = solo bitácora de sesión, no escribe
}
```

### Errores encontrados y corregidos en esta tanda

| Síntoma | Causa | Corrección |
| --- | --- | --- |
| Consola llena de **400** en cada ciclo | `$select` pedía `Editor` suelto; SharePoint exige `Editor/Title` + `$expand=Editor`. Y `getListItemsResiliente` no sirve aquí: quita columnas por el **final**, así que nunca elimina la que rompe | Consulta acotada con `$select=Title,Modified,Editor/Title,Editor/Name&$expand=Editor` |
| El botón **no abría nada** | `initBitacoraMapa()` se ejecutaba **antes** de `renderEstacionesMapa()`, que es quien crea el botón: quedaba sin listener | Se movió después de `renderEstacionesMapa` + guarda `data-log-iniciado` |
| Bitácora siempre vacía | `ciclo()` salía si `document.hidden` era true, y una pestaña en segundo plano de un navegador embebido lo reporta sin estarlo | Se exige también `visibilityState === "hidden"` |
| `[Bitácora] HTTP 400` al leer | `$top` duplicado (`getListItemsResiliente` ya añade `&$top=500`) | El límite se aplica en memoria |
| Campo `'Detail' no existe` | Al escribir la lectura usaba el nombre en inglés | Se usa `Detalle`, el nombre real de la columna |

### Verificación realizada (v13.43)

1. Lista `BomBitacora` creada y visible en SharePoint.
2. Evento `Sincronización iniciada` escrito por la app → confirmado por REST:
   `Title`, `Lista`, `Detalle`, `AutorSharePoint`, `FechaSharePoint` y
   `Created` presentes; `Author.Title = "Zuleta, Dilson (Hambings - CO)"`.
3. Tras **recargar la página**, el panel siguió mostrando los eventos
   anteriores (leídos de SharePoint) mezclados con el de la nueva sesión.
4. Cero errores 400 en consola durante varios ciclos.

## 🔄 Sincronización en vivo y avisos (v13.32-v13.36)

El portal consulta SharePoint cada **30 s** y aplica solo lo que cambió, **sin
recargar la página**. Archivo nuevo: [`js/sync.js`](./js/sync.js). La
configuración está en `CONFIG.sync`.

### Listas observadas

| Clave | Lista | Columnas que definen un cambio operativo | Frecuencia |
| --- | --- | --- | --- |
| `estaciones` | `BomEstaciones` | `Title`, `LineaId`, `Tajo`, `Estado`, `Nivel`, `Equipo`, `Latitud`, `Longitud`, `Aproximado` | 30 s |
| `lineas` | `BomLineas` | `Title`, `Tajo`, `Estado`, `DiametroPulgadas` | 30 s |
| `curvas` | `BomCurvasSecado` | `Title`, `Tajo`, `Fecha`, `NivelRegistrado`, `CotaControl`, `Comentarios` | 30 s |
| `reportes` | `registrosForm` (GUID) | `Title`, `ID_REGISTRO`, `BOMBA`, `TAJO`, horas y `ESTADO` | 120 s |

```javascript
sync: { activo: true, intervaloMs: 30000, intervaloReportesMs: 120000 }
```

Intervalo mínimo aceptado: 5 s (por debajo se usa 30 s). Un solo ciclo a la
vez: si el anterior no terminó, el siguiente no arranca.

### Cómo se detectan los cambios

No se usan ChangeTokens: las listas de este sitio no exponen `Modified` de
forma fiable en todas las consultas. Se guarda una **huella por registro**
solo con los campos operativos, con `Title` (o `ID_REGISTRO`) como clave.
La **primera** lectura solo establece la referencia y **no genera avisos**.

Consecuencias buscadas:
- Cambiar una observación o un metadato **no** genera alarma.
- Un `$select` inválido se degrada solo (`getListItemsResiliente` ya quita
  columnas hasta que la consulta pasa), así que un 400 no deja el ciclo roto.

### Caché del estado vigente (causa de un fallo real)

El estado de una bomba **no** es `BomEstaciones.Estado`: manda el último
registro del formulario, y esa lectura se cachea en memoria. Sin invalidarla,
cada ciclo devolvía el estado antiguo y el cambio hecho en SharePoint nunca se
veía. `js/sync.js` llama a `SPApi.invalidarEstados()` **una vez por ciclo**,
antes de releer. Bombas y líneas se leen con `getEstacionesBombeo()` /
`getLineasBombeo()` —los mismos métodos de la vista— y ese resultado se pasa a
`App.aplicarSincronizacion(datos)`, de modo que el aviso y el color no pueden
contradecirse.

### Eventos que generan aviso

| Cambio | Icono | Mensaje |
| --- | --- | --- |
| Bomba a Down | `error` | `Bomba 5000221: Operativo → Down` |
| Bomba a Operativo | `success` | `Bomba 5000221: Down → Operativo` |
| Bomba a Standby | `warning` | `Bomba 5000221: Operativo → Standby` |
| Bomba a En proceso | `info` | `Bomba 5000221: Operativo → En proceso` |
| Línea caída por sus bombas | `error` | `L5-FONDO · Bomba 5000221 pasó a Down por la bomba 5000221` |
| Bomba agregada / retirada | `info` / `warning` | `Bomba 5000xxx agregada a la lista de estaciones` |
| Curva de secado | `info` | `Curva de secado de EWP actualizada` |
| Reportes operativos | `info` | `Reporte operativo actualizado: EWP` (resumen si > 8 registros) |
| Pérdida / vuelta de conexión | `warning` / `success` | `Sin conexión con SharePoint…` / `Sincronización… restablecida` |

Los códigos, nombres y estados salen **siempre** de los datos vigentes; no hay
valores fijos en el código. Un fallo se cuenta como pérdida de conexión, nunca
como borrado de registros.

### Avisos con SweetAlert2

`lib/sweetalert2/` (local, sin CDN). Instancia única con el mixin pedido
(`toast`, `top-end`, 3 s, barra de progreso, pausa al pasar el ratón) y cola
propia: si hay un modal abierto, los avisos **esperan** en vez de reemplazarlo.

```javascript
Toast.fire({ icon: "error", titleText: "Bomba 5000221: Operativo → Down" });
```

### Qué conserva el refresco

Tajo seleccionado, zoom, centro del mapa, filtro de estado, período y
granularidad de la ficha, y la posición de scroll del panel. No se llama
`location.reload()`, `flyTo` ni `fitBounds`. Si hay un formulario en edición
(`[data-form-sucio="1"]`, `.is-editing`) el refresco **se omite**.

También se sincroniza al volver a la pestaña (`visibilitychange`) y de
inmediato después de guardar un estado desde la propia web
(`cambiarEstadoBomba` → `SyncBombeo.ahora()`).

### Verificación realizada (v13.36)

1. `5000247` → `Down` por REST: llegó `Bomba 5000247: En proceso → Down` sin F5.
2. `5000292` → `Down` por REST: KPIs y trazado cambiaron sin F5.
3. `5000292` → `En proceso`: llegó **un solo** `Bomba 5000292: Down → En proceso`
   y el trazado volvió a su estado; ningún aviso se repitió en los ciclos
   siguientes.
4. Sin errores de página: 0 fallos en consola tras 4 ciclos; `SyncBombeo.estado()`
   reporta `estaciones`, `lineas`, `curvas`, `reportes` enlazadas.

```javascript
SyncBombeo.estado()   // { iniciado, intervaloMs, fallosSeguidos, listas }
SyncBombeo.ahora()    // fuerza un ciclo
```

## 🧩 Componentes y API

Componentes: `Header`, `Navigation`, `Hero`, `SectionHeader`, `SystemCard`,
`QuickAccessCard`, `IndicatorCard`, `TeamCard`, `NewsCard`, `DocumentCard`, `Footer`,
`Toast`, `Modal`, `LoadingState`, `EmptyState`.

```javascript
App.renderSistemas(id)               // Hub de sistemas
App.renderSistemaTree(id, sistemaId) // Árbol documental por sistema
App.selectFolder(folderId)           // Seleccionar carpeta
App.toggleFolder(event, folderId)    // Expandir/colapsar
App.renderEstacionesMapa(id)         // Mapa operativo
App.showEstacion(estacionId)         // Detalle de bomba (y booster)
App.showLinea(lineId)                // Panel de línea de bombeo
App.showBoosterDemo(tajoId)          // Ficha del booster 5000920021
App.renderIndicadores(id)
App.renderEquipo(id)
App.renderNoticias(id)
App.renderQuickAccess(id)
App.renderDocCategorias(id)
App.toast(msg, type)

APP_ENV.detalle()                    // Diagnóstico de entorno
APP_ENV.pageUrl('pages/Bombeo.aspx') // Normaliza una ruta
SPApi.puedeConsultar()               // ¿REST habilitado?
```

---

## 📝 Reglas de desarrollo

- ❌ **No usar `.html` 	— solo `.aspx`.**
- ❌ No inventar información corporativa: usar `[POR DEFINIR]`, `[NOMBRE]`, `[DATO DE EJEMPLO]`.
- ❌ No usar Node.js, npm, build tools ni backend propio.
- ❌ No usar CDN: todo en `lib/`.
- ❌ No usar iconos de Font Awesome 6 (solo FA5).
- ❌ No construir URLs `_api/` fuera de `js/sharepoint-api.js`.
- ✅ Rutas **relativas** siempre.
- ✅ Guardar los `.aspx` en **UTF-8 con BOM**.
- ✅ JavaScript vanilla.
- ✅ SharePoint como única fuente de verdad.

---

## ✅ Verificación antes de publicar

1. `Inicio.aspx` abre renderizado en SharePoint (no se descarga).
2. Menú, dropdown, carrusel e iconos correctos.
3. Acentos correctos (**no** «EnergÃ­a»).
4. Mapa carga; sin red aparece el aviso de tiles.
5. Indicador `Fuente: SharePoint` (con `siteUrl` configurada).
6. Consola sin errores (el 404 de `favicon.ico` es inocuo).
7. Probado con un usuario **sin permisos de edición**.

---

## � Verificaciones realizadas

Comprobado **directamente en SharePoint** (no inferido del código).

### v12.41 — Recorridos de líneas de bombeo

| Comprobación | Resultado |
|---|---|
| `BomLineas` responde | ✅ **105 filas** (2026-11-12) |
| `BomEstaciones` responde | ✅ **34 bombas** con `LineaId`, `Nivel`, `Equipo`, `Estado` |
| Los 15 recorridos cargan desde `CONFIG.geometria.recorridos` | ✅ `CONFIG.geometria.recorridos.length === 15` |
| Las 21 líneas de los esquemas existen en `BomLineas` | ✅ 9 Tabaco + 3 La Puente + 3 Embalse 140 + 4 CRS + 2 EWP |
| Cada `lineas[]` coincide con los `bombas[].linea` | ✅ 0 inconsistencias |
| Ninguna bomba aparece en dos recorridos | ✅ 0 duplicados |
| Las 21 líneas abren con recorrido y serie correctos | ✅ probadas una por una |
| `CRS-RET-4` muestra `CRS → Laguna Retención` con `5000339` | ✅ sin reasignar, rotulada «Bomba de origen» |
| Tabaco declara `Sí · 3 bombas` | ✅ en las 3 tuberías (B1→B2→B3) |
| La Puente / Embalse 140 / CRS / EWP declaran `No · 1 bomba` | ✅ en las 12 líneas restantes |
| Líneas no modeladas conservan su comportamiento | ✅ OREGANAL, PATRÓN, COMUNEROS, RET-T100, EJE-T100, ANNEX, `LIN-xx` |
| Persistencia tras recarga forzada | ✅ 15 recorridos siguen tras recargar |
| Menú Capas: «Bombas» y «Líneas de bombeo» | ✅ |
| Sin scroll horizontal (1440 px y 390 px) | ✅ |

### v12.38 — Booster 5000920021

| Comprobación | Resultado |
|---|---|
| Pendientes / Intervenidos | ✅ **77,8 %** (7 de 9) y **22,2 %** (2 de 9) |
| Pendientes por prioridad | ✅ P0 = 0 · P1 = 2 · P2 = 1 · P3 = 3 · P4 = 1 |
| Tabla de 4 columnas con estado por componente | ✅ |
| `Estructura` muestra «Evidencia pendiente» | ✅ no reutiliza fotos de escalera |
| Antes/después carga `BoosterAntes.jpg` y `BoosterEscaleras.jpg` | ✅ 480×374 y 480×640 |
| Lupa abre el original | ✅ 662×517 y 750×1000 |
| Bloques «Última intervención» y «Antes y después» cerrados | ✅ |
| Valores del PDF intactos (2,41 · P2 · 11 zonas) | ✅ |

### v12.06 → v12.10 — Curva de secado

Ver la sección **«Verificaciones realizadas en SharePoint (v12.06 → v12.10)»**.

### Lo que NO se ha verificado

- ❌ **No hay prueba con usuario sin permisos de edición** en las versiones recientes.
- ❌ **No se ha validado en navegador empresarial** (Edge/IE en modo compatibilidad).
- ⚠️ **Los tiles de Esri fallan de forma intermitente** en este entorno
  (`net::ERR_ABORTED` en `server.arcgisonline.com`). Es red, no código: el mapa cae al
  fondo neutro con aviso.
- ⚠️ **El campo `Tajo` de `BomLineas` no coincide con el sistema** en varias filas
  (`E140-CRS-*` aparece como `CRS`, `CRS-RET-*` como `RETENCION`). No se modificó
  porque es un dato de la lista. **Pendiente de confirmar con el área.**

---

## 📝 Registro diario de bombeo (v14.09 → v14.22)

Vista **independiente** para que el técnico registre, bomba por bomba, las horas del día.
No se enlaza desde el menú, el mapa ni ninguna otra página: se abre por URL directa.

```
SiteAssets/SitePages/energia-intranet/pages/Registro-Diario.aspx
```

### Archivos exclusivos

| Archivo | Contenido |
|---|---|
| `pages/Registro-Diario.aspx` | Marcado. Solo carga `config.js`, `env.js`, `sharepoint-api.js`, `lib/three/three.min.js` y `registro-diario.js`. **No** carga `app.js`. |
| `css/registro-diario.css` | Todas las reglas van prefijadas `.rd-`. No alcanza al mapa ni a los reportes. |
| `js/registro-diario.js` | IIFE cerrada. Expone `window.RegistroDiario` solo para depuración. |
| `lib/three/three.min.js` | Three.js r128 **local**. Ninguna otra página lo carga. |

### Diagrama operativo (SVG)

**Grafo de flujo dirigido**, sin carriles ni contenedores blancos: los nodos y las
tuberías se dibujan directamente sobre el fondo cuadriculado. Solo se conservan las
guías verticales punteadas de nivel y sus pastillas superiores.

- `x` = columna del nivel (`Fondo`, `-20`, `+40`, `+80`, `Destino Final`). El orden va
  de Fondo hacia arriba: `nivelOrden("Fondo")` devuelve `-99999` porque el bombeo nace
  en el sumidero.
- `y` = carril de la línea. Una bomba compartida por varias líneas se dibuja **una sola
  vez**, en el promedio de los carriles que pasan por ella: así L5 y L6 convergen
  visualmente en `5000231` y siguen como un único tramo grueso hacia `5000294` y el
  destino.
- **Sumideros** a la izquierda, agrupados por destino real del recorrido
  (`L1 – L3` y `L4 – L6` en EWP). **Destinos** a la derecha, alineados con su grupo
  (`CRS` frente a L1–L3, `Laguna de Retención` frente a L4–L6).
- Las conexiones son curvas Bézier (`M x1 y1 C mx y1, mx y2, x2 y2`) cuando cambia la
  altura. Cada tramo lleva tres capas: halo (`stroke-opacity 0.22`), línea principal con
  el color de su línea y flujo animado (`stroke-dasharray: 8 6`, `@keyframes rd-flow`
  desplazando `stroke-dashoffset: -28` en 1.4 s) con punta de flecha
  (`markerUnits="userSpaceOnUse"`, `refX="10"`, `refY="6"`) que aterriza justo en el
  borde izquierdo de la tarjeta destino.
- El flujo se detiene (`is-quieto`) solo cuando **todas** las bombas de la línea están
  Down. Respeta `prefers-reduced-motion`.
- En el punto medio de cada tramo va una pastilla blanca con el identificador
  (`L1`, `L5 / L6`, etc.).
- Una tubería puede cruzar una columna de nivel **sin nodo** cuando esa línea no tiene
  bomba allí (L1–L3 en `+40`, L4–L6 en `+80`).
- Paleta por línea: `#0284c7`, `#0ea5e9`, `#6366f1`, `#0891b2` (se repite si hay más
  líneas que colores).

Cada bomba se dibuja como tarjeta blanca (`rx="16"`) con barra lateral de estado, ícono
tintado, código en `#0f172a`, subtítulo de línea (índigo si es compartida), banda
interna con estado + origen del dato y pie con nivel + badge `✓ Reportada` /
`○ Pendiente`. El estado operativo y el avance de captura son señales **separadas**.

### Topología dinámica

La fuente es **`CONFIG.geometria.recorridos`**, no `CONFIG.lineasCompletas`:

```javascript
{ sistema, esquema, lineas[], origen, destino,
  bombas: [{ linea, codigo, nivel }], serie, tramos[] }
```

- El código se extrae con `codigoNumerico()` (`/^(\d{5,})/`): el prefijo de
  `bombas[].codigo` es la **posición**, los 5+ dígitos son la **identidad**.
- Las bombas se deduplican por **código de equipo**, no por posición ni línea.
  EWP comparte `5000231@-20` y `5000294@+40` entre L5/L6 y se cuentan **una vez**.
- Un recorrido cuyas bombas ya aparecen completas en otro recorrido y que no aporta
  ningún nivel nuevo **no se dibuja** (caso `EWP-RET-1` / `EWP-RET-2`, redundantes
  con L4). No se inventan conexiones.

### Visor 3D (Three.js)

Se monta **al abrir una bomba**, no antes. Contiene patín, bomba centrífuga, motor y
tren de válvulas.

- Cámara con radios amplios (`completa: 11.2`, `bomba: 6.4`) para que el conjunto
  entre con aire alrededor en lugar de verse recortado.
- Presets: **Bomba** (prioritario, por defecto), **Motor**, **Tren de válvulas**,
  **Vista completa**, más **Reensamblar**.
- Animación de ensamblaje escalonada por módulo (~950 ms) y anillo de acople al
  terminar. Respeta `prefers-reduced-motion`.
- Órbita con arrastre y zoom con rueda. `destruir3D()` cancela el `requestAnimationFrame`
  y libera el contexto WebGL al cerrar: no se acumulan instancias.

### Ventana de registro

```
┌──────────────────────┬────────────────────────────────────┐
│  Visor 3D            │  Estado (3 botones)                │
│  + presets           │  Barra de distribución de horas    │
│  + ficha técnica     │  Operación | Standby | Down        │
│                      │  Motivo SB | Motivo Down | Obs.    │
│                      │  Total de horas                    │
└──────────────────────┴────────────────────────────────────┘
```

### Actualización en caliente al guardar (v14.22)

Cuando SharePoint confirma la escritura **no se recarga la lista**. `reflejarRegistroGuardado()`
escribe la fila en `estado.registros` con la misma forma que devuelve `getHistoricoForm`
(incluido `itemId`, horas, motivos, `OBSERVACIONES`, `ID_ENVIO` y trazabilidad), actualiza
`estado.estadosPorBomba`, invalida `SPApi.invalidarEstados()` y refresca el equipo en el
modelo (`aplicarEstadoEnModelo`). Después se repinta el diagrama y el avance **conservando
`vista.zoom` y `vista.x/y`**.

Cambian al instante: barra lateral, ícono, pastilla de estado, `Registro del día`,
badge `✓ Reportada` y la animación de flujo (se detiene si todas las bombas de la línea
quedan Down). Verificado en el ciclo Operativo → Down → Standby con zoom al 140 %.

Responsive obligatorio:

| Perfil | Disposición |
|---|---|
| Escritorio / tableta horizontal | 2 columnas 46 % / 54 %, formulario en **3 columnas**, sin scroll |
| Tableta vertical | Visor arriba al **34 %** del alto, formulario abajo en 3 columnas |
| Celular | Visor 28 %, formulario a **1 columna** con scroll |

### Validaciones

- **Estado obligatorio.**
- Horas numéricas `>= 0` con decimales; máximo 24 por categoría.
- **Campo vacío ≠ 0 confirmado**: vacío se señala, `0` se acepta.
- La suma de operación + standby + Down debe ser **exactamente 24**.
- Motivo de standby obligatorio si `horasStandby > 0`; motivo Down si `horasDown > 0`.
- Si una categoría vuelve a `0`, su código se envía **vacío**: no se arrastra un
  motivo oculto de una corrección anterior.
- El estado **no** se deduce de las horas ni se fuerzan 24 h Down.
- Los errores se muestran junto a cada campo y **no** se borra lo digitado.

### Conexión real a SharePoint

`CONFIG.sharePoint.lists.registrosForm` es un **GUID**
(`738699cc-df7d-441e-b006-605bc9ad6137`); el título visible tiene una errata
("operacin") y `getbytitle` responde 404. Se referencia siempre por GUID.

| Campo del formulario | Columna interna | Tipo |
|---|---|---|
| Título / identificador | `Title` | Texto |
| Tajo | `TAJO` | Choice (obligatorio) |
| Bomba | `BOMBA` | Texto |
| Estado reportado | `ESTADO` | Choice (obligatorio): Operativo / Standby / Down |
| Horas operación | `HORAS_OPERACION` | Texto |
| Horas standby | `HORAS_STANDBY` | Texto |
| Motivo standby | `COD_STANDBY` | Choice |
| Horas Down | `HORAS_DOWN` | Texto |
| Motivo Down | `COD_DOWN` | Choice |
| Observaciones | `OBSERVACIONES` | Nota |
| Fecha del reporte | `FECHA_CAPTUTA` | Fecha (`fecha + "T05:00:00Z"` = 00:00 en Colombia) |
| Lote | `ID_ENVIO` | Texto (`RD-YYYYMMDD-TAJO`) |
| Identificador de fila | `ID_REGISTRO` | Texto (`ID_ENVIO + "-" + bomba`) |
| Técnico | `CEDULA` | Texto |

- **`MIG-OCT26` / `MIG-NOV26` son lotes históricos migrados y no se reutilizan.**
- El *digest* se obtiene de `/_api/contextinfo` y se cachea hasta 2 min antes de
  caducar (`SPApi` no lo expone; `SPApi.fetchJson` sí es público y se reutiliza).
- **Alta**: se comprueba con `existeFila()` que no exista antes de insertar.
- **Corrección**: `MERGE` + `IF-MATCH: *` sobre `items(itemId)`. Conserva el
  `ID_ENVIO` y el `ID_REGISTRO` originales. `getHistoricoForm()` ahora expone
  `itemId` (necesario para actualizar en vez de duplicar) y `observaciones`
  separado de `comentario`.
- Si la categoría queda en cero, `COD_STANDBY`/`COD_DOWN` viajan como `null`.
- Se confirma «Registro guardado» **solo** tras la respuesta del servidor, y se
  repintan diagrama y avance sin recargar la página.

### Estados de SharePoint manejados

| Código | Mensaje |
|---|---|
| 401 | La sesión expiró; hay que volver a iniciar sesión |
| 403 | Sin permiso de escritura en la lista (se reintenta una vez con digest nuevo) |
| 409 / 412 | Otro usuario modificó la fila; recargar antes de reintentar |
| 500 | Error del servidor; no se cerró el formulario |

### Autoridad y alcance

SharePoint es la autoridad real. El frontend solo **oculta o deshabilita** controles;
no implementa seguridad. Esta vista **no** modifica el mapa, los reportes ni las demás
páginas: no se enlaza desde ellas y sus estilos y eventos están aislados.

---

## 📲 PWA — Registro diario instalable (v14.24 → v14.26)

La vista `pages/Registro-Diario.aspx` se puede **instalar como aplicación** en tabletas
(Android / iPad), celulares y PC, sin tocar el resto de la Intranet.

### Piezas

| Archivo | Función |
|---|---|
| `pages/manifest-registro-diario.json` | Manifiesto. Extensión `.json` por compatibilidad MIME. `start_url: ./Registro-Diario.aspx?source=pwa`, `scope: ./`, `display: standalone`, `orientation: any`. |
| `pages/sw-registro-diario.js` | Service worker con scope `pages/`. |
| `img/pwa-192.png`, `img/pwa-512.png` | Iconos normales (`purpose: any`). Degradado teal `#00AFAA` → azul `#00649E` con la «E» blanca. |
| `img/pwa-maskable-192.png`, `img/pwa-maskable-512.png` | Variantes `maskable` (a sangre, «E» al 74 % para respetar la zona segura de Android). |
| `pages/Registro-Diario.aspx` | `<link rel="manifest" … crossorigin="use-credentials">`, metaetiquetas iOS y botón «Instalar app». |
| `js/registro-diario.js` | `iniciarPwa()`: registro del service worker, `beforeinstallprompt`, `appinstalled`, detección iOS y diálogo guía. |
| `css/registro-diario.css` | `.rd-btn-instalar`, `env(safe-area-inset-*)` y reglas `@media (display-mode: standalone)`. |

### Reglas de caché (service worker)

Lo importante: **nunca** se sirven datos de SharePoint desde el caché.

- Solo se interceptan peticiones **`GET`**.
- Se descartan siempre las rutas `/_api/`, `/_layouts/`, `/_forms/`, `/_vti_`,
  `/_catalogs/`, `/_windows/`, `/_login`, `contextinfo` y cualquier dominio de
  `microsoftonline.com`. Esas van directo a la red.
- Solo se cachean activos estáticos del proyecto dentro de `SiteAssets/SitePages/energia-intranet/`
  (`.css`, `.js`, `.png`, `.svg`, `.jpg`, `.woff2`, `.ico`). **Nunca** `.aspx`.
- Estrategia **Network-First**: la red manda siempre; el caché solo responde si el
  dispositivo quedó sin conexión.
- **Aislamiento reforzado:** el service worker comprueba el `clientId` y solo actúa
  cuando la pestaña es `Registro-Diario.aspx`. En `Bombeo.aspx`, `Inicio.aspx` o
  cualquier otra página pasa de largo (`fetch` normal, sin interceptar).
- `install` **no precarga nada**: en este tenant las precargas desde el contexto del
  service worker pueden redirigirse al flujo de autenticación y dejar el registro
  colgado en `installing` para siempre. El caché se llena de forma oportunista.
- `CACHE_NAME = 'bombeo-rd-v1'`, `skipWaiting()` en `install`, `clients.claim()` en
  `activate` y borrado de cachés con otro nombre.

### Botón «Instalar app»

- Oculto por defecto (`hidden`).
- **Chrome / Edge** (Android, tabletas Windows, PC): se muestra al recibir
  `beforeinstallprompt`; al pulsarlo dispara `prompt()` y se oculta al aceptar.
  También escucha `appinstalled`.
- **Safari iPad / iPhone**: como Safari no emite `beforeinstallprompt`, se muestra el
  botón y al pulsarlo abre un diálogo con la guía *Compartir → «Agregar a pantalla de
  inicio»*. La detección cubre el iPad moderno, que se reporta como `MacIntel` con
  `maxTouchPoints > 1`.
- **Ya instalada** (`display-mode: standalone` o `navigator.standalone`): el botón no
  aparece y el encabezado respeta `env(safe-area-inset-*)`.

### Verificación en producción (v14.26)

| Comprobación | Resultado |
|---|---|
| `pages/manifest-registro-diario.json` | **200** · `application/json` · parseado sin errores |
| Manifest en DevTools (`Page.getAppManifest`) | `errors: []`, `scope` correcto |
| Criterios de instalabilidad (`Page.getInstallabilityErrors`) | `[]` — sin errores |
| Iconos 192 y 512 (normal y maskable) | **200** · `image/png` · cargan a su tamaño real |
| `pages/sw-registro-diario.js` | **200** · `application/javascript` |
| Registro del service worker (Edge real) | **`activated`**, `scope …/pages/`, controlando la página |
| Caché tras navegar | `bombeo-rd-v1` con 16 activos estáticos; **0** entradas de `/_api/` o `.aspx` |
| Guardado en `BomRegistrosForm` con el SW activo | **OK** — `POST contextinfo` + `POST items` pasan; tarjeta a «Registro del día / ✓ Reportada»; `navigation.length === 1` (sin recarga) |
| `Bombeo.aspx` con el SW registrado | Intacta — mapa con 20 tiles cargados, CSS correcto, sin `.aspx` en caché |
| Consola del navegador | Sin errores ni advertencias |

> **Nota sobre el entorno de prueba:** el navegador integrado de VS Code (Electron) no
> ejecuta service workers — cualquier `register()` se queda en `TIMEOUT`, incluso con
> una ruta inexistente. La verificación válida se hizo en **Microsoft Edge real**, donde
> el registro llega a `activated` a la primera.

---

## 📱 Experiencia tipo app + cola offline (v14.27)

`pages/Registro-Diario.aspx` dejó de ser «una página más de la Intranet» para convertirse
en una **app de campo**. Sigue siendo la única página afectada: `Inicio.aspx`,
`Bombeo.aspx` y el resto conservan su header institucional intacto.

### Cabecera propia (sin menú global)

Se eliminó por completo el bloque `.header-top` de esta página: no hay menú de
`Inicio / Nosotros / Sistemas / Gestión Documental / Indicadores / Seguridad / Contactos`
ni enlace de vuelta a la Intranet. En su lugar:

| Elemento | Comportamiento |
|---|---|
| `☰` hamburguesa | Abre el drawer. Muestra un **punto ámbar** cuando hay envíos en cola. |
| «Sistema de bombeo» | Identidad principal de la app. Sin enlaces de salida. |
| Pill de conexión | `● En línea` verde `#10b981` / `● Sin conexión` ámbar `#f59e0b`. |
| Banner offline | Franja fina bajo la cabecera: *«Sin conexión: tus registros quedarán en cola y se enviarán automáticamente al recuperar Wi-Fi»*. |
| Aviso de sesión | Si SharePoint responde 401/403: *«Sesión expirada: recarga o inicia sesión para enviar X registros en cola»*. |

`env(safe-area-inset-top)` aplicado a la cabecera y al drawer.

### Menú lateral (drawer)

Panel lateral de `min(360px, 88vw)` con: técnico autenticado, estado detallado de
conexión, **Envíos en cola** (contador + lista + «Sincronizar ahora») y **Instalar app**
(solo si la app no está instalada). Se cierra con la X, con el velo o con `Escape`.

Cada ítem de la cola muestra: bomba, estado operativo, tajo, fecha, `Op / Stby / Down`,
hora local de captura, estado de sincronización (`Esperando Wi-Fi` / `Enviando…` /
`Error / Sesión requerida`) y botón **Descartar** con confirmación.

### Controles de zoom flotantes

Se retiraron `−`, `100%`, `+` y «Ajustar» de la barra de leyenda (que ahora es una sola
línea de 44 px). En su lugar, un grupo flotante **dentro** del `.rd-lienzo`, esquina
inferior derecha, con `rgba(255,255,255,.92)` + `backdrop-filter: blur(6px)`:

- `+` acercar, `−` alejar.
- Botón de **centrado** con ícono de mira en SVG inline (`aria-label="Centrar diagrama"`),
  que restablece `zoom = 1`, `x = 0`, `y = 0`.
- Etiqueta compacta del porcentaje actual.

Se desvanece a `opacity: .35` mientras se arrastra el diagrama para no estorbar.

### Pull-to-refresh preservado

- **No** se aplica `overscroll-behavior: none|contain` sobre `html` ni `body`
  (se eliminó el `overscroll-behavior-y: contain` que existía en el bloque standalone).
- `.rd-lienzo` usa `touch-action: pan-y`, no `none`: el gesto vertical sigue siendo del
  navegador.
- El arrastre del diagrama solo captura el puntero cuando `vista.zoom > 1`; en zoom 100 %
  los eventos burbujean y el refresco nativo funciona.

### Modal inferior de instalación

`#rd-btn-instalar` salió del encabezado. Ahora es una tarjeta emergente en la parte
inferior (`env(safe-area-inset-bottom)`), con ícono de la app, título **«Instala
Bombeo RD»**, texto breve, **Instalar** y **Ahora no**.

- En `display-mode: standalone` o `navigator.standalone` **nunca** se muestra.
- Chrome/Edge: aparece con `beforeinstallprompt` y dispara el diálogo nativo.
- iOS/iPadOS: aparece con el instructivo *Compartir → Agregar a pantalla de inicio*.
- «Ahora no» se recuerda en `sessionStorage` (`rd_no_instalar_sesion`); la opción queda
  accesible desde el drawer.

### Cola offline (`rd_cola_offline_v1`)

Clave exclusiva en `localStorage`, indexada por `tajo|fecha|bomba`. Guardar dos veces la
misma bomba sin conexión **sobrescribe** la misma entrada: nunca duplica.

**Caché ligera de trabajo** (`rd_cache_contexto_v1`): motivos y últimos estados del tajo
activo. Permite abrir formularios y encolar registros con la red caída.

**Al pulsar «Guardar registro»:**

1. Validaciones locales siempre primero (24 h, estado, motivos condicionales).
2. Si `!navigator.onLine`, o el `fetch` falla por red/timeout (**no** por 400/401/403/409/412),
   el registro se encola y el modal se cierra mostrando un toast informativo.
3. La tarjeta del SVG pasa a **`⏳ En cola`** (ámbar). Nunca a `✓ Reportada`.
4. El avance «X de Y» **no** cuenta los registros en cola: solo los confirmados.

**Sincronización:**

- Se dispara con `window.addEventListener("online", …)`, al abrir la app con pendientes y
  con el botón «Sincronizar ahora». La bandera `cola.sincronizando` impide envíos dobles.
- Antes de procesar, **siempre** se descarta el digest cacheado y se pide uno nuevo a
  `/_api/contextinfo`.
- Ante `401`/`403` o redirección de login: `cola.sesionExpirada = true`, se pausa la cadena
  y **no se borra ningún ítem**. Se avisa en la cabecera y en el drawer.
- Anti-duplicados: `existeFila()` por cada ítem → `MERGE` si existe, `POST` si es nuevo.
- Solo tras `200/201`: se retira el ítem, se actualiza la memoria con el `itemId` devuelto,
  la tarjeta pasa a `✓ Reportada` y el avance se recalcula **sin recargar la página**.

### Verificación en producción (v14.27)

| Comprobación | Resultado |
|---|---|
| Menú global de la Intranet en `Registro-Diario.aspx` | **Eliminado** (`navbar-nav`, `navbarCollapse` y `.header-top` ausentes) |
| `Inicio.aspx` | **Intacta** — 7 enlaces de menú, `.header-top` presente, sin `.rd-app-head` |
| `Bombeo.aspx` | **Intacta** — 12 enlaces de menú, mapa con 20 tiles cargados |
| Zoom flotante dentro del canvas | 3 botones 32×32 · `position: absolute` · `rgba(255,255,255,.92)` · `blur(6px)` |
| Barra de leyenda | 44 px, una sola línea, sin controles de zoom |
| Tablet horizontal 1024×768 | Cabecera 55 px · **sin scroll vertical** · sin scroll horizontal |
| Tablet vertical 820×1180 | Cabecera 55 px · marca y pill visibles · sin scroll horizontal |
| Celular 390×844 | Cabecera 53 px · zoom flotante dentro de vista · sin scroll horizontal |
| `overscroll-behavior-y` en html/body | **`auto`** (pull-to-refresh permitido) |
| `touch-action` del lienzo | **`pan-y`** |
| Offline → indicador | `Sin conexión` · punto `rgb(245,158,11)` · fondo `rgb(255,251,235)` · banner visible |
| Offline → encolar bomba | 1 ítem en cola · tarjeta `⏳ En cola` · badge contador `1` · punto ámbar en ☰ |
| Offline → corregir la misma bomba | **1 sola entrada** sobrescrita (`Down 24` → `Standby 24`), sin duplicar |
| Panel «Envíos en cola» | Muestra bomba, estado, tajo, fecha, horas, hora local y estado de sync |
| «Descartar» con confirmación | Diálogo *Descartar / Conservar* · ítem eliminado de `localStorage` y del panel |
| Volver Online | Digest nuevo → `POST items` → cola `0` · tarjeta `✓ Reportada` · avance 0→1 · `navigation.length === 1` |
| Modal instalar en navegador | Visible con `beforeinstallprompt`, posición `fixed` inferior, radio 16 px |
| Modal instalar en standalone | **Oculto** (`esInstalada()` → `true` en `matchMedia`) |
| «Ahora no» | `sessionStorage['rd_no_instalar_sesion'] = "1"` y modal oculto |
| Guardado online (sin cola) | Sigue funcionando: `✓ Reportada` directo, sin pasar por la cola |
| Registros de prueba | Eliminados (IDs 3304 y 3305) |

---

## ⌨️ Usabilidad del modal en tablet (v14.28 → v14.31)

Ajustes pensados para captura cómoda en campo, sin cambios en el dato que llega a
SharePoint.

### Teclado cerrado al abrir

Antes `abrirModal()` terminaba con `.focus()` en el primer input: en tablet el teclado
virtual se desplegaba y tapaba el visor 3D y los botones de estado.

Ahora se enfoca `.rd-modal-caja` con `tabindex="-1"` y `outline: none`, y si el navegador
había enfocado solo un campo se hace `blur()`. Los tres campos de horas llevan
`inputmode="decimal"`, así el teclado numérico aparece **solo** cuando el técnico toca
explícitamente uno.

### Estados: pastel → intenso → gris, con toggle

Los botones dejaron de ser `<input type="radio">` y ahora son `<button data-rd-estado>` con
`aria-pressed`, gestionados por delegación en `[data-rd-estados]`.

| Situación | Operativo | Standby | Down |
|---|---|---|---|
| Sin selección | `#F0FAF1` / `#C3E6C6` / texto `#2C7A34` | `#FEFAE8` / `#EFDFA0` / `#8A6D00` | `#FDF0EC` / `#EDC9BE` / `#A2401F` |
| Seleccionado | **`#16a34a`** blanco + sombra + `translateY(-1px)` | **`#d97706`** blanco | **`#dc2626`** blanco |
| No seleccionado (con otro activo) | `#f1f5f9` / `#cbd5e1` / texto `#64748b` | igual | igual |

Volver a pulsar el botón activo lo **desmarca**: todo regresa a pastel y la validación
vuelve a exigir un estado.

> Detalle que había que resolver: el `<button>` conservaba el borde y el fondo nativos del
> navegador, así que se anularon con `appearance: none; border: 0; background: none`.

### Barra de último estado + aviso de transición

Sobre los botones, una barra compacta (52 px) con punto de color y el último estado
conocido. El mensaje se recalcula en `actualizarCtxEstado()` en cada clic:

| Situación | Mensaje | Clase |
|---|---|---|
| Sin selección | `Selecciona el estado actual de la bomba.` | — |
| Mismo estado | `La bomba mantiene el mismo estado (Standby).` | `is-igual` (verde) |
| Estado distinto | `La bomba pasará de Standby a Down.` | `is-cambio` (rojo) |
| Sin estado previo | `Estado a registrar: Down.` + «Sin estado previo registrado» | `is-nuevo` (azul) |

`validar()` lee ahora `.rd-estado-op.is-marcado` y su `data-rd-estado`, por lo que el
cuerpo enviado a SharePoint mantiene **exactamente** `Operativo` / `Standby` / `Down`.
`pintarErrores()` resalta el grupo completo cuando falta el estado (ya no existe un
`input[name="estado"]` que marcar).

### Verificación en producción (v14.31)

| Comprobación | Resultado |
|---|---|
| `document.activeElement` al abrir | `DIV.rd-modal-caja` — **no** es input (`tecladoCerrado: true`) |
| `tabindex` / `outline` de la caja | `-1` / `none` |
| `inputmode` de los 3 campos de horas | `decimal`, `decimal`, `decimal` |
| Sin selección | 3 fondos pastel: `rgb(240,250,241)`, `rgb(254,250,232)`, `rgb(253,240,236)` |
| Clic en Standby | Standby `rgb(217,119,6)` texto blanco + sombra + `translateY(-1px)`; los otros dos `rgb(241,245,249)` texto `rgb(100,116,139)` |
| Clic otra vez en Standby | 3 botones de vuelta a pastel, grupo sin `is-activo`, mensaje guía |
| Mensajes | `mantiene el mismo estado (Standby)` · `pasará de Standby a Down` · `pasará de Operativo a Standby` · `Estado a registrar: Down` (sin previo) |
| `ESTADO` enviado a SharePoint | `"ESTADO":"Down"` en el `POST` real (item 3308), tarjeta `✓ Reportada` |
| Tablet horizontal 1024×768 | Caja 435 px en 768 px de alto · sin scroll en caja, cuerpo ni formulario |
| Tablet vertical 820×1180 | Caja 1180 px · sin scroll de página |
| Celular 390×844 | Botones en 3 columnas de 113 px · sin scroll horizontal |
| Registros de prueba | Eliminados (IDs 3306, 3307, 3308) |

---

## 🚀 Arranque en frío offline, orden del formulario y borrador aislado (v14.32)

### 1. Arranque en frío (app cerrada, sin Wi-Fi)

El service worker excluía **todas** las `.aspx`, así que cerrar la app y reabrirla sin red
devolvía una pantalla de error del navegador. Ahora hay un segundo caché dedicado al shell:

| Caché | Contenido |
|---|---|
| `bombeo-rd-v1` | Estáticos del proyecto (css, js, img, fuentes, manifiesto). |
| `bombeo-rd-shell-v1` | **Solo** `pages/Registro-Diario.aspx`, con clave normalizada sin querystring. |

Reglas del shell:

- Se intercepta antes del filtro por `clientId`, porque en una navegación inicial todavía
  no existe cliente.
- `esLaVista()` compara el **último segmento** de la ruta: `registro-diario.aspx`.
  `Bombeo.aspx` e `Inicio.aspx` **nunca** coinciden y siguen yendo siempre a la red.
- Solo se guarda si `res.ok && status === 200 && type === 'basic'`, `Content-Type` contiene
  `text/html`, y la URL final **no** apunta a `login.microsoftonline.com`, `/_layouts/`,
  `/_forms/` ni `signin`.
- Sin red: se sirve el HTML guardado. Con red: manda SharePoint y se refresca la copia.

En `js/registro-diario.js` el arranque ya no se cuelga:

- Si `navigator.onLine === false`, **no** se espera a `getMapaEstaciones()`: se arranca de
  inmediato con la topología de `CONFIG` y la caché local.
- Con red hay un **límite de 9 s**: si SharePoint no responde, se arranca igual en modo
  degradado en vez de dejar «Cargando…» para siempre.
- `guardarCacheContexto()` ahora persiste también `tecnico` y `tajos`, de modo que el
  selector de tajo y el nombre del técnico aparecen sin red.
- Al volver `online`, se sincroniza la cola **y** se llama `cargarContexto()` para traer los
  estados y registros frescos que estuvieron congelados.

### 2. Reordenamiento: tiempos primero, estado final al final

Orden nuevo dentro de `form.rd-form`:

```
BARRA DE PROGRESO (0 / 24 h)
HORAS OPERACIÓN*  |  HORAS STANDBY*  |  HORAS DOWN*
MOTIVO DE STANDBY |  MOTIVO DOWN     |  OBSERVACIONES
TOTAL DE HORAS
ÚLTIMO ESTADO REPORTADO + mensaje de transición
ESTADO FINAL DE LA BOMBA *  (Operativo | Standby | Down)
[Cancelar] [Guardar registro]
```

`OBSERVACIONES` pasa a `<textarea rows="1" class="rd-obs">` con `height: 38px`,
`resize: none`, `overflow-y: auto`. Medido: **38 px** de alto y `bottomDelta: 0` respecto a
los dos `<select>` contiguos — la fila queda nivelada al píxel.

### 3. Validación inteligente de 24 h

`validar()` calcula primero la suma de lo **efectivamente digitado**. Si ya llega a 24, los
campos vacíos se asumen `0` y no se pide al técnico escribir ceros redundantes.

| Lo digitado | Resultado |
|---|---|
| `24` / vacío / vacío | ✅ `[24, 0, 0]` · `✓ Período completo` |
| `14` / vacío / `10` | ✅ `[14, 0, 10]` |
| `10` / vacío / vacío | ❌ «Ingresa las horas (usa 0 si no aplica)» + «Las horas deben sumar 24 (van 10)» |
| `20` / `10` / vacío | ❌ excede 24, se informa cuánto sobra |

Los motivos de categorías en 0 se siguen limpiando (`codigoStandby`/`codigoDown` = `""`).

### 4. Borrador aislado + confirmación al salir

Antes, tocar un botón de estado daba la impresión de cambiar la bomba aunque no se guardara.
Ahora el modal es un **borrador puro**: tocar estado, horas o motivos **nunca** escribe en
`estado.registros`, `estado.estadosPorBomba` ni en el modelo del diagrama.

Al abrir se guarda `modal.__rdInstantanea` con estado, horas, motivos y observaciones.
`hayCambiosSinGuardar()` compara contra esa instantánea. Cerrar (`Cancelar`, `X`, clic fuera
o `Escape`) con cambios muestra una capa sobre el modal:

- Título: **«Tienes cambios sin confirmar»**
- Mensaje: *«Vas a salir sin guardar el registro de la bomba [CÓDIGO]. Si sales ahora, los
  cambios no se aplicarán y la bomba conservará su estado actual.»*
- Botones: **Seguir editando** (primario, recibe el foco) y **Salir sin guardar** (peligro).

«Salir sin guardar» destruye el borrador y cierra. El guardado exitoso cierra sin preguntar.

### Verificación en producción (v14.32, Microsoft Edge real)

| Comprobación | Resultado |
|---|---|
| Cachés activos | `bombeo-rd-v1` (estáticos) + `bombeo-rd-shell-v1` (`pages/Registro-Diario.aspx`) |
| Caché de contexto | `tajo: Tabaco`, `fecha: 2026-12-01`, técnico sí, 5 tajos, 115 estados |
| **Frío offline: recarga dura sin red** | Página carga · título correcto · **9 tarjetas** · selector con 5 tajos · técnico visible · **0 errores bloqueantes** · estado `Sin conexión` + banner |
| Frío offline: encolar | Bomba 5000335 → `⏳ En cola` · badge `1` · `Op 24 · Stby 0 · Down 0` · toast informativo |
| Volver online | `POST contextinfo` + `POST items` → cola `0` · `✓ Reportada` · avance 0→1 · `nav === 1` |
| Fila en SharePoint (3314) | `HORAS_OPERACION:"24"` · `HORAS_STANDBY:"0"` · `HORAS_DOWN:"0"` · `ESTADO:"Operativo"` |
| Orden del formulario | `BARRA → Horas op/stby/down → Motivos + Obs → TOTAL → CTX → Estado final` |
| Observaciones vs. select | **38 px = 38 px** · `bottomDelta: 0` · `rows="1"` · `resize: none` |
| 24 h sin ceros | `ok: true`, `datosHoras: [24, 0, 0]`, `✓ Período completo` |
| 10 h sin completar | `ok: false`, pide standby y down, informa total |
| Borrador aislado | Tras cancelar: tarjeta `Down`, `estadoModelo: "down"`, `registros: null` |
| Modal de confirmación | Título, mensaje con código, «Seguir editando» + «Salir sin guardar», foco en el seguro |
| Reabrir tras descartar | Sin marcar · «Último estado reportado: Down» · horas vacías |
| Tablet 1024×768 | Caja 425 px · sin scroll en caja/form/página · sin scroll horizontal |
| Tablet 820×1180 | Caja 1180 px · sin scroll · alturas idénticas |
| `Inicio.aspx` | 12 enlaces de menú · `.header-top` presente · sin `.rd-app-head` · hero OK |
| `Bombeo.aspx` | 12 enlaces · mapa con **24 tiles** cargados · sin `.rd-app-head` |
| Registros de prueba | Eliminados (3309, 3310, 3311, 3312, 3313, 3314) |

---

## 🔄 Compuerta de refresco de 60 s (v14.33 → v14.36)

Hasta v14.32 el mapa de `Bombeo.aspx` releía estaciones, líneas y curvas cada
30 s **aunque nada hubiera cambiado** (4 peticiones por ciclo) y
`Registro-Diario.aspx` no se refrescaba nunca: si otra tablet registraba una
bomba, el diagrama del resto seguía con el dato viejo hasta recargar a mano.

Ahora hay una **compuerta barata** delante de cada ciclo. Antes de leer ítems se
pide solo el *sello* de la lista:

```
GET /_api/web/lists(guid'738699cc-df7d-441e-b006-605bc9ad6137')
    ?$select=LastItemModifiedDate,LastItemDeletedDate,ItemCount
```

Son ~440 bytes. Si la huella `modificado|borrado|items` no cambió, el ciclo
termina ahí y **no se descarga ni un solo ítem**.

`LastItemModifiedDate` **solo** no alcanza: en SharePoint Online un borrado no
siempre lo actualiza. Por eso la huella incluye `LastItemDeletedDate` e
`ItemCount`.

### Piezas nuevas

| Archivo | Qué se agregó |
|---|---|
| `js/sharepoint-api.js` | `getSelloLista(listTitle)` — devuelve `{huella, modificado, borrado, items}` o `null`. **Nunca lanza**: la compuerta es opcional. |
| `js/registro-diario.js` | `cargarContexto(silencioso)` + módulo de compuerta (`TICK_MS=60000`, `MAX_FALLOS=2`). |
| `js/sync.js` | `selloDe()`, `compuerta()`, `sembrarSellos()`, `compuertaActiva()`; `ciclo()` sale temprano si nada cambió. |
| `js/config.js` | `sync.intervaloMs` 30 000 → **60 000** y `sync.compuerta: true`. |

### Guardas de la compuerta en `Registro-Diario.aspx`

El ping **no** se lanza si:

- `document.visibilityState !== "visible"` (pestaña en segundo plano)
- `navigator.onLine === false`
- el modal de bomba está abierto
- hay cambios sin guardar en el modal
- `estado.cargando` está en curso
- hubo **401** → la compuerta se detiene del todo y solo se reanuda con el evento `online`

Tras 2 fallos seguidos el intervalo se espacia **×3** (180 s).

### Refresco silencioso

Cuando el sello cambia se llama `cargarContexto(true)`:

- **no** pasa por «Cargando…», no parpadea
- **no** muestra errores bloqueantes (solo `console.warn`)
- **conserva `vista.zoom` y `vista.x/y`** — el encuadre del técnico no se toca
- los ítems de `rd_cola_offline_v1` (`⏳ En cola`) **nunca** se sobrescriben

### Dos fallos encontrados y corregidos durante la verificación

| # | Síntoma | Causa | Corrección |
|---|---|---|---|
| 1 | El sello nunca cambiaba: refresco automático muerto | El navegador servía `LastItemModifiedDate` **desde su caché HTTP**, así que la huella era siempre la misma | `getSelloLista()` pide con `cache: "no-store"` + parámetro `&_=<Date.now()>` |
| 2 | `TypeError: Failed to fetch` sin capturar al arrancar sin red; y con `onLine=true` pero red caída el diagrama quedaba **oculto** tras un error bloqueante | (a) `identificarTecnico()` llamaba `getCurrentUser()` dos veces y la 2.ª escapaba del `try`; (b) `cargarContexto` solo contemplaba `navigator.onLine === false`, no un `fetch` que falla | (a) una sola llamada envuelta en `try/catch` y `getCurrentUser()` ya no rechaza nunca (cae al contexto de la página); (b) `esFalloDeRed()` + `cargarContextoOffline()` y `mostrarEstado("ok")` explícito en ambas rutas |

### Verificación en producción

| Prueba | Resultado |
|---|---|
| Lista sin cambios (2 ticks) | 2 pings de sello · **0 descargas de ítems** |
| Alta de registro (ID 3318/3319) | `○ Pendiente` → `✓ Reportada` en ≤60 s · avance 3→4 de 9 · **sin** «Cargando…» |
| Zoom/pan durante el refresco | `scale(1.4)` y `140%` intactos antes y después |
| Borrado de registro | Se refleja en ≤60 s · 4→2 de 9 · `○ Pendiente` |
| Modal abierto | **0 pings** |
| Borrador sin guardar | **0 pings** |
| `Bombeo.aspx` sin cambios | 2 pings (BomEstaciones + BomLineas) · **0** `/items` |
| `Bombeo.aspx` regresiones | 28 líneas · 35 bombas · mapa + 9 tajos OK · `SyncBombeo.estado()` `intervaloMs: 60000` |
| `Inicio.aspx` | 12 enlaces · `.header-top` · hero · 0 errores |
| Arranque en frío offline | Página desde `bombeo-rd-shell-v1` · 9 tarjetas · técnico desde caché · banner «Sin conexión» · sin errores bloqueantes |
| Red caída con `onLine=true` | Diagrama visible (9 tarjetas) · sin error bloqueante · «Total de horas 24 ✓ Período completo» · guardado habilitado |
| Registros de prueba | Eliminados (3317, 3318, 3319) |

---

## 🔐 Botón de refresco PWA y Fase 1-3 de permisos (v14.37)

### Botón `↻` en la cabecera (solo PWA)

En la app instalada el técnico no tiene barra de navegador, así que no tiene
forma de forzar una lectura fresca. El botón `#rd-btn-refrescar` cubre eso sin
recargar la página.

| Aspecto | Implementación |
|---|---|
| Tamaño | `34 × 34 px`, radio `10px`, borde `#cbd5e1` |
| Icono | SVG inline `↻` (sin Font Awesome: el glifo debe verse aunque la fuente no cargue) |
| Visibilidad | Solo con `esInstalada()` verdadero. `hidden` por defecto; `enlazarRefresco()` lo revela. También escucha `matchMedia('(display-mode: standalone)')` |
| Posición | Justo a la izquierda de la pill de conexión (9 px de separación) |
| Acción | Gira el icono → invalida caché REST (`invalidarEstados`, `invalidarPermisos`, `invalidarFotos`) → sincroniza la cola si hay ítems → `cargarContexto(true)` → `sincronizarSello()` |
| Sin red | No intenta leer: toast «Sin conexión: mostrando datos en caché.» |
| Preserva | tajo, fecha, `vista.zoom` y `vista.x/y` — **nunca** `location.reload()` |

### Fase 1 — Listas `BomUsers` y `BomConfig`

| Lista | GUID |
|---|---|
| `BomUsers` | `29b1abdb-8a85-4fea-b978-2b4ae71a8172` |
| `BomConfig` | `443e34d1-edff-423d-ac14-55c35a5b614a` |

- Herencia **rota** en ambas (`clearSubscopes=true`).
- `Owners` → Control total · `Members` → Leer · `Visitors` → Leer.
- `LoginName` **indexado**.
- Fila inicial cargada con el `LoginName` real leído de
  `/_api/web/currentuser` (`i:0#.f|membership|dilson.zuleta.ext@cerrejon.com`),
  `Rol = Administrador`, todas las banderas en `Si`.

> **Nota sobre REST**: crear campos de opción exige dos pasos. Primero el campo
> con `__metadata.type = "SP.FieldChoice"` **sin** `Choices`; después un MERGE
> con `Choices: { "results": [...] }` — **sin** `__metadata`. Enviar
> `SP.FieldChoiceV2.Choices` o un array plano devuelve 400.

### Fase 3 — `getPermisosBombeo()` (solo diagnóstico)

En [sharepoint-api.js](js/sharepoint-api.js). Una sola lectura cacheada por
sesión que cruza tres fuentes:

1. **`BomUsers`** — rol y banderas de la persona (cruce por `LoginName` normalizado).
2. **`BomConfig`** — interruptores `LecturaGlobal` / `EscrituraGlobal`.
3. **`EffectiveBasePermissions`** sobre `BomRegistrosForm` — la autoridad real.

Se expone en `window.RegistroDiario.permisos()` y se registra en consola al
arrancar. **No cambia el comportamiento ni oculta botones**: eso es la Fase 4.

Salida real verificada:

```
usuario           Zuleta, Dilson (Hambings - CO)
LoginName         i:0#.f|membership|dilson.zuleta.ext@cerrejon.com
rol               Administrador
listado           true      activo    true
soloVista         false
registrar         true      editarExistentes  true    editarDiagrama  true
lecturaGlobal     true      escrituraGlobal   true
tajos             []        (sin restricción)
nativo            leer/agregar/editar/borrar/administrar = true
                  High 2147483647 · Low 4294967295
```

### Auditoría de `BomRegistrosForm` (Fase 2, solo lectura)

`HasUniqueRoleAssignments: true` — la lista **ya** rompe herencia.
`ItemCount: 2813`.

| Principal | Nivel actual |
|---|---|
| `... Owners` (Id 3) | Control total |
| `... Members` (Id 5) | **Editar** |
| `... Visitors` (Id 4) | Leer |
| `SharingLinks.738699cc-…Flexible` | Envío de archivos |
| `Limited Access System Group For List 738699cc-…` | Acceso limitado |

La cuenta actual es **`IsSiteAdmin: true`** y no pertenece a ningún grupo del
sitio (es administrador de colección). Permisos efectivos sobre la lista:
`High 2147483647 / Low 4294967295` = **Control total**. Los scripts `tools/*.ps1`
no se verán afectados por los cambios de la Fase 2.

**Matriz corregida (a aplicar en Fase 2)** — corrige el punto C2: los técnicos
**deben** estar en el grupo con permiso de creación, o SharePoint les responde
`403` al guardar su registro diario.

| Grupo nativo | Nivel | Quiénes |
|---|---|---|
| `Bombeo Registradores` | **Contribuir** | Técnicos, Supervisores, Administradores — crean y editan lo suyo |
| `Bombeo Supervisores` | **Editar** | Supervisores y Administradores — corrigen registros ya existentes |
| `Bombeo Administradores` | Control total | Administradores |
| `... Visitors` | Leer | Solo vista |

La corrección de registros existentes (solo Supervisor/Admin) se aplica **en la
app** con `PuedeEditarExistentes`; SharePoint no distingue «crear» de «corregir»
dentro de un mismo nivel de permiso.

### Verificación en producción

| Prueba | Resultado |
|---|---|
| Botón en navegador web | `hidden`, `display: none`, no visible |
| Botón en standalone simulado | `display: flex`, **34 × 34 px**, radio `10px`, borde `rgb(203,213,225)`, `aria-label="Actualizar datos"`, 9 px a la izquierda de la pill |
| Clic con zoom 140 % | Gira → toast «Datos actualizados.» → `scale(1.4)` y `140%` intactos → `nav: 1` (sin recarga) |
| Clic sin red | Toast «Sin conexión: mostrando datos en caché.» · zoom intacto · botón se libera |
| `permisos()` | Devuelve el objeto completo sin errores |
| Listas creadas | `BomUsers` (1 fila) · `BomConfig` (1 fila) · herencia rota · solo Owners escribe |
| Regresiones | Diagrama 9 tarjetas · compuerta de 60 s intacta · cola offline intacta |

---

## 🔄 Sincronización real entre tablets (v14.38 → v14.39)

### Causa raíz: por qué el mapa sí veía los cambios y `Registro-Diario.aspx` no

Comparando [sync.js](js/sync.js) con [registro-diario.js](js/registro-diario.js):

`sync.js` hacía **tres** cosas que el registro diario no:

| Paso | `sync.js` (mapa) | `registro-diario.js` (antes) |
|---|---|---|
| Invalidar cachés antes de releer | `invalidarCachesDeEstado()` → `SPApi.invalidarEstados()` | **no invalidaba nada** |
| Lista vigilada | `BomEstaciones` **y** `BomLineas` | **solo** `BomRegistrosForm` |
| Cadencia | 60 s | 60 s |

El detalle decisivo es el primero. Aunque la compuerta **sí** detectaba el cambio
(el sello de `BomRegistrosForm` cambiaba y el log lo probaba), la relectura
seguía pasando por **dos cachés en memoria de `SPApi`**:

1. `ultimoEstadoCache` — la tabla «último estado por bomba», que es justo la que
   da el **color** de cada tarjeta.
2. El mapa de estaciones (`mapaEstacionesCache`), del que `getHistoricoForm()`
   depende para derivar la estación cuando `ESTACION` viene vacía.

Con el dato viejo servido desde caché, `pintarDiagrama()` repintaba exactamente
lo mismo. La compuerta funcionaba; la lectura mentía. Y como además solo se
vigilaba `BomRegistrosForm`, **un cambio de estado hecho desde el mapa
(`Bombeo.aspx` → `BomEstaciones`) no tocaba ningún sello** que esta vista mirara.

Segundo factor, independiente: ningún GET llevaba `cache: "no-store"`. SharePoint
y los proxies corporativos cachean con ganas los GET a `/_api/`, así que una
relectura podía devolver byte por byte la respuesta anterior.

### Lo que se cambió

| Archivo | Cambio |
|---|---|
| [sharepoint-api.js](js/sharepoint-api.js) | `fetchJson()` añade `cache: "no-store"` + `&_=Date.now()` a **todo GET** (las escrituras no se tocan) |
| | `invalidarTodo()` — invalida `ultimoEstadoCache`, `mapaEstacionesCache`, `mapaInversoCache`, `permisosCache` y `adjuntosCache`. Deja intactos los estáticos (geometría, GeoJSON, curvas) |
| | `getRegistroDiaBomba(bomba, fecha, tajo)` — GET de **una** fila del día, filtrado en servidor, sin caché |
| [registro-diario.js](js/registro-diario.js) | `TICK_MS` 60 000 → **30 000** |
| | `leerSellos()` — sello combinado `REG:<…>\|EST:<…>` de `BomRegistrosForm` **y** `BomEstaciones` |
| | `cargarContexto()` llama `invalidarTodo()` antes de leer |
| | `refrescarSilenciosoConAviso()` + `instantaneaDiagrama()` + `avisarCambios()` — toast «Actualizado: cambio detectado en bomba X» / «Actualizado: N cambios en el tajo» |
| | `enlazarGate()` también escucha `window.focus` (una app instalada a veces solo emite `focus`, no `visibilitychange`) |
| | `refrescarBombaDesdeSharePoint()` al abrir el modal — GET fresco de esa bomba; actualiza contexto de estado y tarjeta solo si el técnico **no** ha escrito nada |
| | `cargarContexto(true)` en segundo plano tras guardar, para traer cambios de otras tablets |
| | `gate.ultimoChequeo` + `pintarUltimoChequeo()` |

### Pie de diagnóstico en el drawer

`v14.39` y `Última verificación: HH:MM:SS`. La versión se lee del propio `?v=` del
`<script>`, así que nunca puede mentir. Verde si el último ping fue reciente,
ámbar si tiene más de 3 ticks, y «Verificación detenida» tras un 401.

### Verificación con dos pestañas

Dos pestañas del **mismo contexto** (sesión compartida, estado en memoria
independiente), mismo tajo TABACO y misma fecha:

| Prueba | Resultado |
|---|---|
| `POST` de un registro en A, B visible | B pasó de 2 a 3 de 9 sola · `5000286` → `Down` `✓ Reportada` |
| Toast | **«Actualizado: 2 cambios en el tajo»** |
| Zoom/pan en B | `scale(1.4)` y `140%` intactos antes y después |
| Recargas de B | **`nav: 1`** — nunca llamó `location.reload()` |
| `Última verificación` | `11:14:11` → `11:15:13` (el ciclo corre) |
| `BomConfig` | `LecturaGlobal = Si`, `EscrituraGlobal = Si` |
| Registros de prueba | 3325 borrado · 3324 y 3326 adoptados como reales · **0 filas `PRUEBA`** |
| `Bombeo.aspx` | 28 líneas · 14 operativas · 20 tiles · sync 60 s con compuerta |
| `Inicio.aspx` | `.header-top` · 13 enlaces |
| Frío offline | 9 tarjetas · técnico desde caché · `v14.39` · 4 de 9 · sin error bloqueante |

> **Nota de método.** En Playwright solo una pestaña tiene
> `visibilityState === 'visible'` a la vez; las demás quedan en `hidden` y la
> guarda del gate las pausa a propósito. Por eso la primera prueba «no se vio»:
> era el navegador de pruebas, no el código. En una tablet real ambas pantallas
> están visibles y el refresco ocurre en las dos.

---

## 🔐 Roles, permisos y panel de administración (v14.38 → v14.44)

### El cambio de modelo: los permisos viven en el ROL

Hasta v14.37 `BomUsers` tenía cuatro banderas **por persona**. El problema real:
si alguien era `Rol = Técnico` pero conservaba `PuedeEditarExistentes = Si`, la
app le dejaba corregir registros ya reportados. La etiqueta del drawer mentía.

Ahora hay un catálogo de roles reutilizables y **los permisos se leen del rol**:

```
BomUsers.Rol  ──►  BomRoles (Title = nombre del rol)
                        ├── PuedeRegistrar
                        ├── PuedeEditarExistentes
                        ├── PuedeEditarDiagrama
                        ├── SoloVista
                        └── TajosPermitidos
```

Cambiar el rol de una persona cambia **todos** sus permisos de una vez. Retocar
un rol afecta a todos sus miembros sin tocar fila por fila. Y se pueden **crear
roles nuevos**: la app no distingue los del sistema (`EsSistema = Si`) de los
propios a la hora de resolver permisos.

### Listas implicadas

| Lista | GUID | Contenido |
|---|---|---|
| `BomUsers` | `29b1abdb-8a85-4fea-b978-2b4ae71a8172` | Una fila por persona. `LoginName` indexado = clave. `Rol` es **texto** (apunta a BomRoles), ya no una elección fija |
| `BomRoles` | `1b120285-62f6-4fd4-b06c-1b0f68e05879` | Catálogo. 4 roles del sistema + los que se creen |
| `BomConfig` | `443e34d1-edff-423d-ac14-55c35a5b614a` | Una fila: `LecturaGlobal`, `EscrituraGlobal` |

`BomRoles` tiene la herencia rota: `Owners` Control total, `Members` Leer.
Solo los propietarios del sitio pueden crear o editar roles.

### Roles del sistema cargados

| Rol | Registrar | Editar existentes | Editar diagrama | Solo vista |
|---|---|---|---|---|
| `Tecnico` | Si | **No** | No | No |
| `Supervisor` | Si | Si | Si | No |
| `Administrador` | Si | Si | Si | No |
| `SoloVista` | No | No | No | Si |

### Precedencia de mínimo privilegio

`SPApi.getPermisosBombeo()` resuelve en este orden:

1. `BomConfig.EscrituraGlobal = No` → **solo vista** en toda la app.
2. Sin `AddListItems` en `BomRegistrosForm` → **solo vista** (SharePoint manda).
3. Sin fila en `BomUsers` / `Activo = No` / `SoloVista` en la persona /
   rol inexistente en `BomRoles` → **solo vista**.
4. `TajosPermitidos` del rol (o de la persona, que solo puede **restringir**)
   sin incluir el tajo activo → **solo vista solo en ese tajo**.

> **Lista de permitidos, no de castigos.** Quien no está en `BomUsers` entra en
> solo lectura. No hay que añadir a nadie a otro grupo para eso: es el estado
> por defecto.

### Panel de administración

[panel-admin.js](js/panel-admin.js) + [panel-admin.css](css/panel-admin.css),
cargados **solo** por `Registro-Diario.aspx`. Botón «Administración» en el
drawer, visible solo cuando el rol resuelto es `Administrador`.

| Pestaña | Qué hace |
|---|---|
| **Acceso global** | Interruptores `LecturaGlobal` / `EscrituraGlobal`. El segundo es el botón de pánico: apagarlo congela la captura en toda la app |
| **Roles y permisos** | Dos columnas: lista de roles a la izquierda, permisos del rol a la derecha con 4 interruptores + tajos. Botón `+` para **crear un rol nuevo**; los del sistema no se renombran ni se borran |
| **Usuarios** | Tabla con persona, rol (selector), activo (interruptor) y quitar acceso. Buscador contra `web/siteusers` para añadir personas sin escribir el `LoginName` a mano |

**Al añadir una persona se le asigna `SoloVista`**, nunca escritura: conceder
permiso es una decisión aparte y explícita.

> **Seguridad.** El panel no decide nada por sí mismo. Si alguien sin permiso
> llegara a pulsar guardar, SharePoint devuelve `403` al escribir en
> `BomUsers` / `BomRoles` / `BomConfig` y la interfaz muestra el error. La
> autoridad es siempre el servidor.

### Acciones en «Solo vista»

| Permitido | Bloqueado |
|---|---|
| Navegar el diagrama, zoom / pan / centrar | Botones de estado (ocultos) |
| Cambiar tajo y fecha | Campos en `readonly` / `disabled` |
| Abrir bomba: visor 3D y consulta del registro | «Guardar registro» (solo queda «Cerrar») |
| Botón `↻` y estado de conexión | Modal de «cambios sin confirmar» (no hay borrador) |
| | `encolarRegistro()` rechaza la escritura |

El drawer muestra `Rol: Administrador / Técnico / Supervisor / Solo vista` y,
cuando aplica, un banner compacto bajo la cabecera más un chip «Solo lectura».

### Regla Técnico vs. Supervisor

Un **Técnico** puede registrar y editar bombas `○ Pendiente` o `⏳ En cola`. En
una bomba `✓ Reportada` el modal abre en **modo lectura** con el aviso exacto:

> «Este registro ya fue reportado. Solo un Supervisor o Administrador puede corregirlo.»

**Supervisor** y **Administrador** sí pueden corregir registros existentes.

### Verificación en producción

| Prueba | Resultado |
|---|---|
| Rol `Administrador` | drawer «Administrador» · `registrar/editarExistentes/puedeEscribir: true` · sin banner |
| Rol **cambiado a `Tecnico` desde el panel** | drawer «Técnico» · `registrar: true` · **`editarExistentes: false`** — sin tocar una casilla de la persona |
| Bomba `✓ Reportada` como Técnico | `is-solo-lectura` · aviso de Supervisor · estados `disabled` · horas `readonly` · selects `disabled` · pie solo «Cerrar» |
| Panel, pestaña Acceso global | 2 tarjetas con 2 interruptores, ambos en `Activado` |
| Panel, pestaña Roles | 4 roles con descripción · seleccionar `Tecnico` muestra sus 4 permisos (`Registrar` on, resto off) |
| Panel, pestaña Usuarios | tabla con persona + selector de rol + activo · buscador |
| Alta de persona desde el panel | `Karen Moya` añadida como `Supervisor` (fila Id 2, `LoginName` tomado del directorio, no escrito) |
| Errores de arranque | **0** `pageerror` |

### Rediseño de «Usuarios» y otros ajustes (v14.45 → v14.46)

| Cambio | Detalle |
|---|---|
| **Barra compacta** | Contador «N usuarios registrados» a la izquierda; campo «Agregar persona…» de ~340 px con lupa interna a la derecha. Se eliminó el buscador de ancho completo con botón aparte |
| **Autocompletado** | Debounce 300 ms, mínimo 3 letras. Dropdown flotante pegado al input con avatar, nombre y correo. Estados «Buscando…», «Sin coincidencias» y **«Ya agregado»** (deshabilitado). Navegable con ↑ ↓ Esc |
| **Avatares** | `/_layouts/15/userphoto.aspx?size=S&accountname=<email>` en círculo de 34 px. Si la foto falta o es diminuta (>20 px de ancho natural), se muestran **iniciales** con color estable derivado del identificador. Nunca un ícono roto |
| **Auto-bloqueo** | En tu propia fila: «Quitar acceso» y el switch `Activo` quedan `disabled` con tooltip «No puedes quitarte tu propio acceso», y el selector solo admite `Administrador` |
| **Botón de roles** | Decía «Crear rol» al editar un rol existente porque `getPanelAdmin` no devolvía el `Id`. Ahora `BomRoles.Id` se mapea y el botón alterna correctamente: **«Guardar cambios»** al editar, **«Crear rol»** solo con `+` |

### v14.47 — `getPanelAdmin` seguía pidiendo columnas eliminadas

Al abrir el panel, SharePoint devolvía **cuatro `400` seguidos** en `BomUsers`:

```
items?$select=Id,Title,...,Rol,Activo,SoloVista,TajosPermitidos,Notas,FechaActualizacion
items?$select=Id,Title,...,Rol,Activo,SoloVista,TajosPermitidos,Notas
items?$select=Id,Title,...,Rol,Activo,SoloVista,TajosPermitidos
items?$select=Id,Title,...,Rol,Activo,SoloVista
```

`getPanelAdmin()` tenía su propia lista de columnas escrita a mano, con las cinco
que se borraron en v14.45. El fallback `getListItemsResiliente` iba quitando la
última columna una por una hasta acertar: cuatro llamadas fallidas antes de dar
con el esquema bueno. `leerUsuariosBombeo()` ya usaba la constante correcta.

Corregido: `getPanelAdmin()` ahora usa **`CAMPOS_USUARIO`**, la misma constante
que el resto del módulo. Una sola fuente de verdad para el esquema de `BomUsers`
y **cero `400`** al abrir el panel.

---

## v14.48 / v14.49 — Guardado verificado e integridad de roles

### El «falso éxito» del cambio de rol

El panel guardaba así:

```javascript
API.guardarUsuarioBombeo({ "Rol": rol }, id).then(() => {
    u.Rol = rol;                       // se pinta el nuevo valor…
    toast("Rol actualizado…", "ok");   // …y se canta éxito
});
```

Tres defectos encadenados:

1. **Se cantaba éxito con solo recibir `200`.** Nunca se releía la fila. Si el
   `MERGE` no persistía, la interfaz quedaba más adelantada que SharePoint.
2. **La sincronización de grupos recibía `LoginName` vacío.** El panel envía un
   `MERGE` parcial (`{ "Rol": … }`), así que `datos.LoginName` era `""`,
   `sincronizarGruposPorRol()` salía de inmediato por su guarda
   `if (!loginName) return` y **nadie cambiaba de grupo**. Karen quedó en el
   grupo `130` *y* en el `131` a la vez.
3. **`deleteobject` no funciona en este tenant.** La remoción usaba
   `sitegroups(131)/users(Id)/deleteobject`, que responde
   `404 · No se encuentra el usuario` aunque el `Id` sea correcto y la persona
   sí esté en el grupo. Las remociones fallaban siempre y en silencio, así que
   `sincronizarGruposBombeo` solo sabía *añadir*.

### Lo que quedó

**Guardado estricto (`sharepoint-api.js`).** `guardarUsuarioBombeo()` ahora:

1. Hace el `MERGE`.
2. **Relee la fila** con `leerFilaUsuario()` y compara campo a campo lo pedido
   con lo devuelto. Si algo no coincide lanza
   `«SharePoint no guardó Rol en BomUsers (se releyó «…»)»`.
3. Toma el `LoginName` de la **fila releída** (no del payload parcial) y
   sincroniza los grupos.
4. Devuelve `{ id, fila, grupo }`, donde `grupo.ok` se calcula **verificando la
   membresía real** en los tres grupos, no confiando en el `200` de los `POST`.

**Remoción corregida.** `quitarDelGrupo()` usa
`sitegroups(N)/users/removebyid(Id)` → `200` y el grupo queda limpio.

**Reversión en la UI (`panel-admin.js`).** El `<select>` y el switch se
bloquean con un indicador de guardado mientras dura la petición. Si algo falla
—`400`, `403`, `412`, red— el control **vuelve al valor anterior** y el toast
muestra el detalle técnico real:

> No se guardó el rol: HTTP 412 Precondition Failed Se revirtió a «Supervisor».

### Integridad `BomUsers` ↔ `BomRoles` ↔ grupos

**Antes de guardar.** `cambiarRolUsuario()` valida que el rol elegido exista
literalmente en el catálogo de `BomRoles`; con texto libre o un alias no se
envía nada. `guardarRol()` rechaza nombres duplicados (el nombre es la clave que
`BomUsers.Rol` referencia).

**Al leer (`getPanelAdmin`).** Cada fila se enriquece con:

| Campo | Significado |
|---|---|
| `rolValido` / `rolMotivo` | El `Rol` existe en `BomRoles`. Si no, badge ámbar **«Rol no válido»** y `getPermisosBombeo()` degrada a Solo vista |
| `grupoEsperado` | Grupo nativo que le toca según su rol y `Activo` |
| `grupoReal` / `grupoOk` | Dónde está de verdad en `130`/`131`/`132` |

Si hay desfase, la fila se marca (`is-inconsistente`, barra color Stone) y
aparece un botón **«Resincronizar»** cuyo tooltip explica el desfase exacto:

> BomUsers dice «Tecnico» (esperado en Bombeo Registradores) pero SharePoint
> tiene a la persona en Bombeo Supervisores

**Al eliminar roles.** `eliminarRolBombeo()` cuenta el uso real y **se niega** si
alguien lo tiene asignado —la comprobación vive en la capa REST, así que ningún
camino puede saltársela—. El catálogo muestra un contador por rol
(`Supervisor ①`, `Administrador ①`).

### Verificado en producción (v14.49)

| Prueba | Resultado |
|---|---|
| Cambio de rol Karen → `Supervisor` | `POST BomUsers/items(2)` → **204** · `POST sitegroups(131)/users` → **201** · `removebyid(34)` en 130 → **200** |
| Relectura directa sin caché | `Rol: "Supervisor"` · grupo **131** = Karen · 130 y 132 limpios |
| Tras `location.reload()` + reabrir el panel | Sigue `Supervisor`, sin alerta de desfase |
| Rol inexistente | Rechazado, el `<select>` vuelve a `Supervisor` |
| Nombre de rol duplicado | Rechazado: «Ya existe un rol llamado «Supervisor»» |
| Borrar rol en uso | Bloqueado: «1 usuario lo tiene asignado. Reasígnalos primero» |
| Fallo del `MERGE` (`412` forzado) | `<select>` revertido a `Supervisor` con el detalle real |
| Desfase artificial (`BomUsers=Tecnico`, grupo 131) | Detectado con el tooltip exacto · «Resincronizar» → queda solo en **130**, verificado por relectura |
| Regresiones | `Registro-Diario.aspx`, `Bombeo.aspx`, `Inicio.aspx` sin errores ni scroll horizontal |


### Esquema limpio de `BomUsers`

Se eliminaron las **5 columnas obsoletas**: `PuedeRegistrar`, `PuedeEditarExistentes`,
`PuedeEditarDiagrama`, `SoloVista` y `TajosPermitidos`. Los permisos y los tajos
viven únicamente en `BomRoles`; `TajosPermitidos` a nivel usuario era redundante
y solo servía para restringir, que ahora se resuelve asignando otro rol.

Esquema final: `Title`, `LoginName`, `Email`, `Persona`, `Rol`, `Activo`, `Notas`,
`FechaActualizacion`.

### Sincronización con los grupos nativos

Al cambiar el rol, desactivar o quitar a alguien, el panel ajusta su membresía:

| Estado | Grupo |
|---|---|
| `Administrador` activo | **132** (fuera de 130 y 131) |
| `Supervisor` activo | **131** (fuera de 130 y 132) |
| `Tecnico` o rol con `PuedeRegistrar = Si` | **130** (fuera de 131 y 132) |
| `SoloVista`, `Activo = No` o eliminado | fuera de los tres |

`eliminarUsuarioBombeo()` captura el `LoginName` **antes** del DELETE: después ya
no hay fila de la que leerlo y la persona se quedaría dentro de los grupos
conservando la escritura.

`Members` y `SharingLinks` siguen intactos: ese es el corte final.

### Verificación Fase 7 (offline)

| Prueba | Resultado |
|---|---|
| `rd_rol_v1` guardado | `loginName` + `soloVista` + `rol` + `registrar`/`editarExistentes` + `tajos` + `verificadoEn` + `ttlHoras: 24` |
| Frío sin red con rol válido | Mantiene **Administrador** · 9 tarjetas · sin banner |
| TTL vencido (25 h) | Degrada a **Solo vista** · banner «No se pudo verificar el permiso» · chip «Solo lectura» |
| Cuarentena por permiso revocado | Ítem con `sync: "cuarentena"` y motivo · **0 borrados** · visible con «Se conserva tu trabajo» + Descartar |
| Sincronización de grupos | Karen Moya (`Supervisor`) quedó en **131**, fuera de 130/132 |

---

## 📋 Pendientes

### Solicitado y no implementado

| Tarea | Detalle |
|---|---|
| **Flechas y flujo animado en el sentido confirmado** | El sentido por corredor ya existe (`sentido: "inicio-fin" / "fin-inicio"`), pero **Tabaco no se ha revisado uno a uno**: las 9 pistas dependen del corredor `Tabaco-Emabalse140` con `sentido: "fin-inicio"`. Falta confirmar visualmente que las flechas apuntan B1→B2→B3→Embalse 140 en las tres tuberías. |
| **Normalizar `Tajo` en `BomLineas`** | Ver nota de verificaciones. Requiere decisión del área, no cambio unilateral. |

### Pendiente de confirmación

| Tema | Por qué |
|---|---|
| Fecha de inspección del booster | Encabezado `6/11/2026` vs. «junio 2026» en las evaluaciones |
| Horas-hombre pendientes y capacidad semanal | Sin ambas, el backlog queda «Por calcular» |
| Evidencia fotográfica de **Estructura** | Intervención confirmada sin respaldo gráfico |
| N.º de OT de la intervención de escalera | No fue aportado; no se inventa |
| Destino de las líneas `RET-T100-*` y `EJE-T100-*` | Están en el mapa pero no en los 15 esquemas |

### Deuda técnica conocida

- `js/app.js` tiene **duplicados históricos**: dos `normalizeSharePointStation` y dos
  `loadLineasFromSharePoint`. Gana la segunda definición (JavaScript). No rompe nada,
  pero conviene consolidar.
- ~~La sección «Mapa operacional» del README lista `js/demo-data.js` como fuente~~ —
  **corregido en v12.80**: ese archivo no existe y la fuente es SharePoint.

---

## 🧹 Limpieza del repositorio local (17/11/2026, v12.80)

Se auditaron los recursos siguiendo **cómo los cargan** las páginas, `js/*.js`,
`css/energia.css`, `js/config.js` y `tools/subir-version.ps1`, incluidos los enlaces
construidos dinámicamente (`resourceUrl()`) y lo que solo se carga al abrir una ficha,
una foto o una pestaña. **No se tocó nada de SharePoint.**

### Punto de recuperación

| Respaldo | Contenido |
|---|---|
| `snapshots/energia_20261117-082047-antes-limpieza-v12.80.zip` | proyecto completo antes de borrar (6 MB) |
| `snapshots/respaldo-archivos-retirados-20261117.zip` | los 5 JS retirados |
| `snapshots/respaldo-carpetas-candidatas-20261117.zip` | `EN/`, `DocExt/`, `img/` completas (27 MB) |

### Eliminado

**Copias antiguas del código (raíz del proyecto) — 674 KB**

| Ruta | Razón |
|---|---|
| `app.js` (raíz, 554 KB) | Copia vieja. Ninguna página lo carga: todas usan `../js/app.js`. Estaba ~240 KB por detrás del vigente |
| `config.js` (raíz, 54 KB) | Ídem: la app carga `js/config.js` |
| `sharepoint-api.js` (raíz, 64 KB) | Ídem |
| `js/app.js.recuperado` (59 KB) | Versión recuperada; no referenciada |
| `DocExt/app-recuperado.js` (272 KB) | Ídem |

**Capturas de verificación — 21 archivos, ~1,1 MB**

`DocExt/*.png` (`curva-tabaco*`, `ewp-*`, `tabaco-final`, `puente-final`, `verif*`,
`restaurado-*`). Eran capturas de comprobación manual, no recursos de la aplicación.

**Duplicados exactos y restos de datos**

| Ruta | Razón |
|---|---|
| `DocExt/TuberiaOptimizado.geojson` (597 KB) | **Hash idéntico** a `data/Tuberia.geojson`, que es el que carga `js/app.js` |
| `data/Tuberia.geojson.bak` (597 KB) | Copia de seguridad del mismo archivo (hash idéntico) |
| `data/LaPuente.geojson` (2 KB) | Sin ninguna referencia en páginas, JS, CSS ni tools |
| `data/Untitled.geojson` · `DocExt/Untitled.geojson` | Restos de una prueba de dibujo |
| `DocExt/respaldo-curvas.json` (30 KB) | Respaldo de una migración ya cerrada |
| `DocExt/KmlRutas2.0.kmz` (4 KB) | Versión intermedia; la vigente es `DocExt/KmlRutas.kmz` |
| `data/kml2-plan.json` (5 KB) | Salida intermedia de `tools/crear-kml2.ps1`, ya consumida |

**Librerías no minificadas y temas sin uso — ~1,6 MB**

| Ruta | Razón |
|---|---|
| `lib/animate/animate.css` | Se carga `animate.min.css` |
| `lib/easing/easing.js` | Se carga `easing.min.js` |
| `lib/wow/wow.js` | Se carga `wow.min.js` |
| `lib/owlcarousel/owl.carousel.js` | Se carga `owl.carousel.min.js` |
| `lib/owlcarousel/assets/owl.carousel.css` | Se carga la versión `.min.css` |
| `lib/owlcarousel/assets/owl.theme.*.css` (4) | **Ningún tema** está referenciado en el HTML |

**Imágenes sin referencia — ~2 MB**

| Ruta | Razón |
|---|---|
| `img/20210310_150305_article_header.jpg` | Sin ninguna referencia |
| `img/camion-en-pilas-de-carbon_article_header.jpg` | Ídem |
| `img/Coal-in-wash-plant_article_header.jpg` | Ídem |
| `img/LOGO_black.jpg` | Ídem: el logo en uso es `LOGO_wrhite.jpg` |
| `img/Pala cargando camión.jpg` | Ídem |
| `img/favicon-16.png` | **0 KB (vacío)**; el HTML declara `favicon-32.png` y `favicon.svg` |

### Conservado por duda

| Ruta | Motivo |
|---|---|
| `data/curvas-secado.json` · `data/historico-operacion.json` | Hoy **no los carga la app** (la curva de secado lee de SharePoint `BomCurvasSecado`), pero son la **salida de los scripts** `curvas-secado-json.ps1` y `excel-historico-json.ps1`. Borrarlos obligaría a regenerarlos |
| `data/HistoricoBombas.xlsx` · `DocExt/HorasBombas_Octubre_2026-Dewatering.xlsx` | Libros fuente de esa conversión, con hash **distinto**: uno es el consolidado y el otro el mensual |
| `DocExt/NivelesConsolidado.csv` | **Entrada** de `tools/curvas-secado-json.ps1` |
| `DocExt/KmlRutas.kml` | Fuente sin comprimir del `.kmz` en uso |
| `img/icono-energia.svg` | Sin referencia en HTML/JS/CSS, pero el README lo documenta como «marca ampliada» |

### Segunda pasada (v12.82): `EN/`, `DocExt/Tuberia.geojson`, `CONTINUIDAD.md`

**`EN/` — carpeta eliminada (154 archivos, 28 MB).** Se inspeccionó antes de borrar y se
comprobó, archivo por archivo con **hash MD5**, que era una **copia congelada del propio
proyecto** dentro de sí mismo:

| Comparación | Resultado |
|---|---|
| `EN/Home.aspx` vs `Inicio.aspx` | **IDÉNTICO** — 385 líneas, 0 diferencias. No era una versión en inglés: es la portada en español con otro nombre |
| `EN/css/energia.css`, `js/env.js`, `js/sharepoint-api.js`, `js/booster-inspeccion.js` | IDÉNTICOS |
| `EN/img/LOGO_wrhite.jpg`, `data/Tuberia.geojson` | IDÉNTICOS |
| `EN/js/app.js` | DISTINTO — 7 KB por detrás |
| `EN/js/config.js` | DISTINTO — 4 KB por detrás |
| `EN/snapshots/` | Los **mismos 3 ZIP** que ya tenía la raíz, con idéntico nombre y tamaño |

De los 49 archivos que "solo" tenía `EN/`, todos eran **residuos ya limpios en la raíz**
(`app.js` viejo, `LaPuente.geojson`, `Tuberia.geojson.bak`, `app-recuperado.js`, los 21
PNG de verificación…) o `Home.aspx`. **No aportaba nada nuevo.**

Además, se confirmó que no la referencia **nada** fuera de ella (0 coincidencias en
páginas, JS, CSS, tools y `.vscode`).

> ⚠️ **El publicador estaba tocándola por error.** `subir-version.ps1` recorría con
> `Get-ChildItem -Recurse -Filter *.aspx`, así que cada publicación reescribía también los
> 11 `.aspx` de dentro de `EN/`. Por eso su `Home.aspx` aparecía con fecha del día en que
> se publicó la versión. **Corregido en `subir-version.ps1`** (ver más abajo).

**`DocExt/Tuberia.geojson` (2,9 MB) — eliminado.** Era el original sin optimizar; la app
sirve y carga `data/Tuberia.geojson` (597 KB). Duplicado sin uso.

**`CONTINUIDAD.md` — retirado (21 KB).** Se borró junto con su copia de `EN/`. Ver el
apartado «¿Y CONTINUIDAD.md?».

### ¿Y `CONTINUIDAD.md`?

Era un **documento de traspaso** para otra IA, escrito el 2026-11-12 y **congelado en
v12.41**. Se retiró por tres razones:

1. **Estaba desactualizado en ~40 versiones.** Decía «Última versión publicada: v12.41»
   cuando el código iba por v12.81. Su sección «DIFERENCIAS DETECTADAS» afirmaba
   literalmente que «Ninguna diferencia funcional. El código en producción sirve v12.41».
2. **Duplicaba `README.md` y `AGENTS.md`.** El README ya cubre estructura, listas,
   contratos, decisiones, verificaciones, pendientes y reglas de entorno
   (`ConstrainedLanguage`, `subir-version.ps1`, UTF-8 con BOM). `AGENTS.md` es la
   autoridad en las reglas del proyecto. Mantener tres documentos con el mismo contenido
   es justo lo que produjo la desincronización.
3. **Tenía la codificación rota.** El archivo estaba en UTF-8 **sin BOM**: su propio
   título se leía `ðŸ“‹ CONTINUIDAD DEL PROYECTO â€” Intranet Gerencia de Activos ElÃ©ctricos`.

Lo único que aportaba y no está en otro sitio son los detalles de la **forma de trabajar
con PowerShell** en este equipo. Se conservan aquí:

| Limitación | Efecto |
|---|---|
| `ConstrainedLanguage` | Bloquea `[math]::Round`, `[pscustomobject]`, `.Substring()` sobre tipos no core y `[System.IO.File]::ReadAllBytes` |
| `$select` en REST | Puede devolver **400** si el campo no es un nombre interno válido → consultar sin `$select` |
| Editar un archivo de datos | Una coma faltante desactiva el módulo **en silencio**: comprobar que la copia servida parsea |
| OneDrive | **No hay paso de subida**: guardar y esperar 30 s – 3 min. Verificar con `?nc=<Date.now()>` |
| Scroll horizontal | Comprobar `scrollWidth > clientWidth` en 1440, 900 y 390 px |

### `subir-version.ps1` — corregido

Recorría **todo** el árbol de carpetas con `-Recurse`, así que actualizaba los 22 `.aspx`
del proyecto (11 reales + 11 dentro de `EN/`). Al borrar `EN/` volvió a marcar 11, pero un
futuro backup con `.aspx` dentro habría reproducido el problema.

Ahora usa una lista explícita:

```powershell
function Get-PaginasApp {
    $lista = @()
    if (Test-Path "Inicio.aspx") { $lista += Get-Item "Inicio.aspx" }
    if (Test-Path "pages") { $lista += Get-ChildItem "pages" -Filter "*.aspx" -File }
    return $lista
}
```

**Si algún día se añade una página, hay que registrarla en `pages/`** — el publicador ya no
la descubre sola. Verificado: `Paginas actualizadas: 11 / Verificadas OK: 11`.

### Verificado en la página publicada (SharePoint, v12.80)

Pruebas sobre `pages/Bombeo.aspx` real, tras la limpieza:

| Comprobación | Antes | Después |
|---|---|---|
| Versión de `app.js` | 12.80 | **12.80** |
| `window.App` · `Chart` · `L` | presentes | **presentes** |
| Hojas de estilo cargadas | 6 | **6** |
| Iconos Font Awesome | sí | **sí** |
| Marcadores del mapa | 34 | **34** |
| Trazados de línea | 34 | **34** |
| KPIs (15 y 21 bombas) | 7/0/1/7 · 11/0/3/7 | **idénticos** |
| Dewatering | 79 % Cumplimiento | **79 % Cumplimiento** |
| Filtro de estado «Disponible» | 1 km | **1 km** |
| Ficha de línea L2 (flujo por tramo) | 3 conectores animados · leyenda 4 | **3 animados · leyenda 4** |
| Ficha de bomba `5000336` | abre con histórico | **abre igual** |
| Ficha del Booster (3 medidores) | «Semanas de Backlogs» | **«Semanas de Backlogs»** |
| Torres de llenado | 12 KPIs + mapa | **12 KPIs + mapa** |
| Documentos | panel con árbol | **panel con árbol** |
| Vuelta a «Mapa del Sistema de Bombeo» | 34 marcadores | **34 marcadores** |
| Errores de consola / respuestas 404 | 0 | **0** |

**Requiere la página publicada** (no se puede probar en local): todo lo anterior depende
de `_spPageContextInfo`, la REST API y las listas. Las comprobaciones hechas aquí
consumieron los datos reales de SharePoint; no se modificó ninguna lista.

### Herramienta corregida

`tools/hacer-snapshot.ps1` fallaba en el equipo corporativo: usaba `[math]::Round`, que
**ConstrainedLanguage** bloquea (`MethodInvocationNotSupportedInConstrainedLanguage`). El
`.zip` se generaba bien, pero el script abortaba al imprimir el resumen. Sustituido por
división y formateo de cadena. Probado: `energia_20261117-083322-post-limpieza.zip`.

### Qué NO se puede borrar

| Ruta | Por qué |
|---|---|
| `js/app.js` · `js/config.js` · `js/env.js` · `js/sharepoint-api.js` | Los cargan las 11 páginas |
| `js/booster-inspeccion.js` | Lo carga `pages/Bombeo.aspx` (ficha del Booster) |
| `data/Tuberia.geojson` · `data/KmlRutas.geojson` · `data/mapa-bombeo-ejemplo.geojson` | Rutas en `CONFIG` y `resourceUrl()` |
| `DocExt/5000920021 (1).pdf` | Enlazado desde la ficha del Booster (`booster-inspeccion.js`) |
| `DocExt/KmlRutas.kmz` | Origen documentado del KML |
| Las 11 carpetas de `lib/` | Cada una aporta al menos un archivo referenciado |
| `tools/` | Necesario para publicar (`subir-version.ps1`) y regenerar páginas |

---

## 📞 Soporte

Área responsable: **Superintendencia de Energía** — Mina Cerrejón.

---

**Versión del documento:** 4.8 — actualizado el 2026-11-24 con las fórmulas de
disponibilidad y uso del equipo, y la disponibilidad de una línea de bombeo
(«ahora» vs «del período» con rango de fechas editable).

**Versión publicada del código:** **13.46** — 11 páginas `.aspx` verificadas.

## Bitacora de estados en vivo y modo de captura (v14.71)

### BomBitacoraEstados (lista nueva)
GUID 1624cec1-9937-4ca1-a887-d164e4c47543. Registra CAMBIOS DE ESTADO
durante el dia, sin esperar al cierre de horas y sin tocar
BomRegistrosForm. Es un libro de eventos APPEND-ONLY: cada envio crea
una fila y nunca se actualiza ni se borra la anterior.

Columnas: BOMBA (indexada), TAJO, ESTACION, ESTADO (Eleccion:
Operativo/Standby/Down), MOTIVO_STANDBY, MOTIVO_DOWN, OBSERVACIONES,
FECHA_HORA (indexada), TECNICO, TURNO_REF.
EntityType: SP.Data.BomBitacoraEstadosListItem.
Permisos espejo de BomRegistrosForm (herencia rota).

### Pagina padre del QR: pages/Acceso-Bombeo.aspx
Tres accesos directos, sin JavaScript de datos:
  Reportar estado de bomba   -> Registro-Diario.aspx?modo=estado
  Reportar horas operativas  -> Registro-Diario.aspx?modo=horas
  Ver mapa de bombeo         -> Bombeo.aspx

### Dos modos en Registro-Diario.aspx
?modo=estado  Reporte en vivo: solo Operativo/Standby/Down + motivo +
              comentario. Sin horas, sin turno y sin fecha operativa.
?modo=horas   Cierre de turno de 12 h (comportamiento historico).

El cambio de modo se hace en caliente desde el drawer, con
history.replaceState: no recarga (navigation.length === 1) y conserva
tajo, zoom y pan. Funciona tambien offline.

### Estado vigente unificado
getEstadoVigentePorBomba() compara el ultimo registro de
BomRegistrosForm con el ultimo evento de BomBitacoraEstados y devuelve
el MAS RECIENTE por timestamp. Un Down a las 10:15 se ve en el mapa al
instante. La compuerta de 30 s (Registro-Diario) y la de 60 s (Bombeo)
incluyen el sello de BomBitacoraEstados.

### Confirmacion previa
Ambos modos confirman con confirmar.js antes de escribir o encolar. Si
se cancela, el modal sigue abierto con lo digitado intacto.

### Cola offline de estados
rd_cola_estados_v1 es una clave SEPARADA de rd_cola_offline_v1: la
llave unica de un evento (bomba + timestamp) no es tajo|fecha|turno|bomba
y mezclarlas corromperia ambas. Se envian en orden cronologico al
reconectar y aparecen en el drawer con la etiqueta «Estado».

### Nombre de la PWA
El manifest y los metadatos pasan de «Registro diario de bombeo /
Bombeo RD» a «Sistema de Bombeo».


## v14.72 - v14.73: predominio, refresco del mapa y confirmacion de guardado

### Regla unica de estado vigente (getEstadoVigentePorBomba)
Tres pasos, sin ambiguedad:
  1. FECHA CALENDARIO en America/Bogota (YYYY-MM-DD). Gana la mas reciente:
     cerrar un turno atrasado o corregir un dia pasado NUNCA pisa el estado
     de hoy.
  2. DESEMPATE del mismo dia: hora real del evento. Se compara FECHA_HORA de
     BomBitacoraEstados contra Created del registro de BomRegistrosForm. Se
     usa Created y NO Modified: corregir horas administrativas no debe
     sobrescribir un estado en vivo posterior.
  3. RESPALDO: solo si la bomba no tiene filas en ninguna de las dos listas,
     se usa el estado base de BomEstaciones (aplicarUltimoEstado devuelve la
     fila intacta).

FECHA_HORA y FECHA_CAPTUTA llegan de REST en ISO UTC y se comparan como
instantes reales. Nunca se parsean como DD/MM/YYYY: que la vista de
SharePoint muestre 01/12/2026 17:32 es solo la zona de Colombia aplicada al
mismo ISO.

### Motivos legibles
SPApi.etiquetaMotivo('15') -> '15 · BAJA POTENCIA'. La usan la tarjeta SVG,
el modal rapido y la franja «Ultimo estado reportado» del modal de horas,
para que nunca se vea el numero suelto.

### Refresco del mapa sin recargar
cicloConReportes() ahora consulta los sellos de BomRegistrosForm Y de
BomBitacoraEstados, y cuando alguno cambia invalida las cachees y REPINTA la
vista. Antes releia la lista pero nunca repintaba: un cierre de horas o un
evento de estado no movian el color hasta refrescar a mano.
invalidarCachesDeEstado() limpia tambien la cachea de la bitacora.

### Modo estado es APPEND-ONLY
Cada envio crea una fila nueva en BomBitacoraEstados. El modal lo dice
explicitamente. En modo horas se sigue actualizando la fila del turno
(Tajo + Fecha + Turno + Bomba).

Importante: en modo estado NO se escribe en estado.registros. Ese mapa es
exclusivo de los cierres de horas; meter ahi un evento de bitacora haria que
el modal de horas creyera que «ya existe un registro» y bloqueara al Tecnico.

### Confirmacion de guardado
Al confirmar en confirmar.js: velo «Guardando…» sobre el modal, POST/MERGE,
cierre del modal, repintado del diagrama y toast de confirmacion abajo a la
derecha con barra de progreso y boton de cerrar. El velo se retira en el
catch y con una red de seguridad de 25 s: el modal nunca queda «pensando».

### Estilos del modal rapido
Botones del pie con .rd-btn .rd-btn-secundario / .rd-btn-primario (los
correctos de la app; antes se usaban .rd-btn-sec / .rd-btn-pri, que NO
existen, y por eso salia el estilo nativo del navegador). Badge .rd-modal-estado
con punto y fondo semantico. Borde y foco de las tarjetas con el color de cada
estado, sin outline negro.

