# Crear y poblar `BomCod` en SharePoint

> **Qué hace:** crea la lista `BomCod` (si no existe) y carga los 26 códigos
> del catálogo oficial. Idempotente: ejecutarlo dos veces **no duplica filas**
> ni sobrescribe cambios administrativos.
>
> **Cómo:** pegar en la consola del navegador (F12) con la intranet abierta.
> La pestaña ya tiene la sesión de SharePoint y el digest.

---

## Paso 1 — Crear la lista (una sola vez)

Si `BomCod` **ya existe**, salta al paso 2. Para saberlo:

```js
fetch(SPApi.getSiteUrl() + "/_api/web/lists/getbytitle('BomCod')?$select=Title,ItemCount",
  { headers: { Accept: "application/json;odata=verbose" }, credentials: "same-origin" })
  .then(r => r.ok ? r.json() : Promise.reject(r.status))
  .then(j => console.log("EXISTE ·", j.d.Title, "·", j.d.ItemCount, "filas"))
  .catch(s => console.log("NO EXISTE (HTTP " + s + ") → créala con el script de abajo"));
```

La lista se puede crear **desde la interfaz de SharePoint** (Configuración del
sitio → Agregar una aplicación → Lista personalizada → nombre `BomCod`) y luego
añadir las columnas. Es más rápido y no depende de scripts.

### Mapeo de columnas

| Nombre interno | Tipo | Configuración |
|---|---|---|
| `Title` | Texto de una línea | **Obligatorio y único**. Mostrar como «Código» |
| `Descripcion` | Texto de una línea | **Obligatorio** |
| `Tipo` | Elección | Opciones: `Down`, `Standby`, `Ambos`. **Obligatorio** |
| `Activo` | Sí/No | Valor predeterminado: **Sí** |
| `Orden` | Número | Opcional |

> ⚠️ Los nombres internos deben ser **exactamente** esos. Si SharePoint añade
> un sufijo (`Descripcion0`), la lectura no encontrará el campo.

---

## Paso 2 — Cargar los 26 códigos

Idempotente por `Title`: si el código ya existe, **no se toca** (se respeta
cualquier cambio hecho a mano en `Descripcion`, `Tipo` o `Activo`).

```js
(async () => {
  const BASE = SPApi.getSiteUrl() + "/_api/web/lists/getbytitle('BomCod')";
  const H = { Accept: "application/json;odata=verbose",
              "Content-Type": "application/json;odata=verbose" };
  const ctx = await fetch(SPApi.getSiteUrl() + "/_api/contextinfo",
    { method: "POST", headers: H, credentials: "same-origin" }).then(r => r.json());
  const digest = ctx.d.FormDigestValue;

  const CAT = [
    // ---- DOWN · 11 ----
    ["6101","Falla eléctrica · disparo MCC / sin energía interna","Down"],
    ["6102","Salida CORELCA","Down"],
    ["6103","Falla de bomba · rodamiento / impulsor","Down"],
    ["6034","Válvula averiada · cheque / reguladora","Down"],
    ["941","Obstrucción · lodos en succión","Down"],
    ["2030","Baja presión · descarga insuficiente","Down"],
    ["6105","Falla motor diésel · no arranca","Down"],
    ["6106","Instrumentación · sensor averiado","Down"],
    ["903","Equipo inundado · motor / bomba","Down"],
    ["004","Mantenimiento programado · PM / SEIS","Down"],
    ["6109","Espera de recursos · repuesto / personal","Down"],
    // ---- STAND BY · 15 ----
    ["029","Grúas · espera de izaje de bomba","Standby"],
    ["033","Sin combustible · espera de ACPM","Standby"],
    ["037","Traslado de equipos · reubicar bomba","Standby"],
    ["039","Cama-bajas · espera de transporte","Standby"],
    ["2029","Bajo nivel de agua · nivel mínimo","Standby"],
    ["7002","Tormenta eléctrica · parada por alerta","Standby"],
    ["7003","Sin operador · espera de relevo","Standby"],
    ["7004","Conexión por Producción · nueva línea","Standby"],
    ["7006","Sin agua en sumidero · sumidero seco","Standby"],
    ["7007","Movimiento de tubería · reubicación","Standby"],
    ["7008","Stand by general · línea de reserva","Standby"],
    ["7009","Lluvia · acceso restringido","Standby"],
    ["7010","Embalse lleno · sin capacidad","Standby"],
    ["7011","Fuga en tubería · restricción externa","Standby"],
    ["7012","Descarga no disponible · canal cerrado","Standby"]
  ];

  // Filas existentes, para no duplicar
  const cur = await fetch(BASE + "/items?$select=Id,Title&$top=500",
    { headers: H, credentials: "same-origin" }).then(r => r.json());
  const ya = new Set(cur.d.results.map(i => String(i.Title).trim()));

  const log = [];
  let orden = 0;
  for (const [cod, desc, tipo] of CAT) {
    orden += 1;
    if (ya.has(cod)) { log.push("SKIP  " + cod + " (ya existe)"); continue; }
    const cuerpo = {
      __metadata: { type: "SP.Data.BomCodListItem" },
      Title: cod, Descripcion: desc, Tipo: tipo, Activo: true, Orden: orden
    };
    const r = await fetch(BASE + "/items", {
      method: "POST", credentials: "same-origin",
      headers: Object.assign({ "X-RequestDigest": digest }, H),
      body: JSON.stringify(cuerpo)
    });
    log.push((r.ok ? "OK    " : "ERROR ") + cod + "  HTTP " + r.status);
  }
  console.table(log);
  console.log("Total catálogo: " + CAT.length + " · ya existían: " + ya.size);
})();
```

---

## Si `SP.Data.BomCodListItem` da error

El nombre del tipo depende del nombre interno de la lista. Alternativa sin
`__metadata` (modo `nometadata`):

```js
const H = { Accept: "application/json;odata=nometadata",
            "Content-Type": "application/json;odata=nometadata" };
// y quitar la línea __metadata del cuerpo
```

---

## Verificación después de cargar

```js
// 1. Recuento por tipo
SPApi.getCatalogoCodigos(true).then(c => {
  const t = { Down: 0, Standby: 0, Ambos: 0 };
  c.lista.forEach(x => t[x.tipo]++);
  console.table(t);
});

// 2. Lo que ve el formulario de Horas operativas
SPApi.codigosSeleccionables("down").forEach(c => console.log("DOWN    ", c.codigo, "·", c.descripcion));
SPApi.codigosSeleccionables("standby").forEach(c => console.log("STANDBY ", c.codigo, "·", c.descripcion));

// 3. Estado de la caché
console.log(SPApi.estadoCatalogoCodigos());
```

Esperado: **11 Down · 15 Standby · 0 Ambos**.

---

## Cómo agregar un código en el futuro

1. Abrir la lista `BomCod` en SharePoint.
2. **Nuevo** → Código `7013`, Descripción `Ejemplo`, Tipo `Standby`, Activo `Sí`, Orden `16`.
3. Guardar.

En ≤ 10 segundos la app lo detecta (compuerta de sello), recarga el catálogo y
repuebla los desplegables **sin recargar la página ni perder lo digitado**.

---

## Cómo retirar un código

**No se borra la fila.** Se pone `Activo = No`.

- Desaparece de las selecciones nuevas.
- Sigue disponible para interpretar registros históricos.
- Al editar un registro que lo usa, se muestra marcado como `(inactivo)` y se
  permite conservarlo si el motivo no cambia.
