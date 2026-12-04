# Reporte de actividades

**Proyecto:** Intranet Gerencia de Activos Eléctricos — Sistema de Bombeo
**Sitio:** SharePoint · `SiteAssets/SitePages/energia-intranet/`
**Tecnología:** HTML5 · CSS3 · JavaScript ES6+ vanilla · sin build · sin backend
**Periodo cubierto:** sesión de desarrollo Nov 2026
**Rango de versiones:** v13.31 → v14.03

---

## 1. Modelo de datos y nomenclatura

| Actividad | Resultado |
| --- | --- |
| Diagnóstico del origen de datos de la ficha de línea (`BomLineas`, `BomEstaciones`, `BomRegistrosForm`) | Identificada la causa de nombres de bomba desactualizados en la vista |
| Nomenclatura dinámica de líneas y bombas | Se reemplazaron valores fijos por resolución vía `LineaID`; al renombrar una bomba se actualizan línea y tooltips |
| Reordenamiento de Tabaco L1 / L2 / L3 por nivel | L1 arriba, L2 en el medio, L3 abajo, tanto en líneas como en tooltips |
| Registro de bombas nuevas en `BomEstaciones` | Catálogo completado con las bombas incorporadas |

## 2. Mapa operacional y topología EWP

| Actividad | Resultado |
| --- | --- |
| Modelado de topología EWP L1–L6 con unión L5 / L6 | Recorridos con bombas dinámicas y tramos compartidos |
| Reconstrucción de trazados desde KML (V4 → V5 definitivo) | 16 bombas georreferenciadas y rutas continuas |
| Ubicación automática de bombas intermedias por nivel | 10 bombas posicionadas sin coordenadas explícitas |
| Separación visual de líneas paralelas | Trazados aledaños distinguibles a cualquier nivel de zoom |
| Contención de alcance tras afectación de otros tajos | Mapa restaurado; cambios limitados a EWP |
| Ficha unificada del conjunto L5 / L6 | Un solo resumen al pulsar L5, L6 o su continuación compartida |
| Separación entre estado individual de bomba y estado de línea | Color por estado vigente; porcentaje calculado por horas |
| Depuración de comentarios redundantes en la ficha | Textos que se explicaban por sí mismos fueron eliminados |

## 3. Disponibilidad e indicadores

| Actividad | Resultado |
| --- | --- |
| Disponibilidad para topologías serie / paralelo / mixto | `Σ D_i − (k−1)` con respaldo `Π D_i`; paralelo con peso equivalente |
| Disponibilidad por bomba y «último turno» | Cada bomba muestra su disponibilidad del último reporte diario |
| Estandarización de indicadores en todas las líneas | Toda línea nace con disponibilidad y uso, sin configuración individual |
| Corrección de resultados negativos | Bruto conservado para trazabilidad; no se fuerza 0 % |
| Indicador de paralelo al cierre del bloque | Disponibilidad del conjunto visible en la ficha |
| Eliminación de iconografía confusa | Ícono del paralelo retirado; el dato queda con nombre en su caja |

## 4. Actualización en vivo y auditoría

| Actividad | Resultado |
| --- | --- |
| Actualización automática sin recargar + notificaciones SweetAlert2 | Cambios de estado y horas reflejados en tiempo real |
| Bitácora de cambios con usuario | Registro de qué cambió, quién y cuándo (uso tipo auditoría) |
| Verificación del flujo de estados | Probado Disponible → Down → Disponible con datos reales |
| Persistencia de filtros de fecha en vistas de bombas y líneas | La selección sobrevive a la navegación |
| Corrección del último tramo visual | El rango termina en el último dato, no en fin de mes |
| Navegación cruzada bomba ↔ línea | Botón «Ver línea» desde bomba y «Ver bomba» desde línea |

## 5. Reporte operativo de líneas de bombeo

| Actividad | Resultado |
| --- | --- |
| Botón «Reporte» en el mapa + modal con vista previa | Sin descargas hasta que el usuario lo solicite |
| Reporte en dos bloques (Norte / Sur) con subtotales | Se eliminó la columna repetitiva de área |
| Compactación del layout | Indicadores, zonas y tendencia con el mínimo desplazamiento vertical |
| Corrección del PDF que se descargaba vacío | Composición de página corregida + validación de captura |
| Cinco tarjetas: Líneas totales, Operativas, Standby, Uso, Disponibilidad | Franja compacta solo con Down y En proceso |
| Renombre «Operatividad» → «Uso» en toda la interfaz | Conservando la fórmula original |
| Disponibilidad desde horas reales por bomba | `D_i = (op + sb) / (op + sb + dn)` |
| Agregación de disponibilidad por promedio de líneas | `D_tajo = Σ D_linea / n`, sin promediar porcentajes de tajos |
| Filtro de **Líneas** amarrado a Tajos y Área | La selección inválida se depura al cambiar de tajo o de área |
| Check temporal «Solo con datos» | 31 líneas → 19 con horas reportadas |
| Corrección de cuelgue por acumulación de listeners | Render coalescido con `requestAnimationFrame`; de bloqueo a 3 ms |
| Alcance limitado al mapa operacional | 31 líneas en 8 tajos; fuera Patilla, Annex, Tajo 100 y Tajo 831 |
| Adición de Comuneros y El Ejemplo | Total de tajos corregido a 8 |

## 6. Gráfica de tendencia

| Actividad | Resultado |
| --- | --- |
| Filtro temporal reutilizando la barra de fechas existente | Día / Semana / Mes / Año con flechas, rango y Restablecer |
| Agrupaciones reales | Día del mes, últimas 10 semanas ISO, meses del año y años |
| Ausencia de datos ≠ 0 % | Puntos rojos en la base + línea punteada; no entran en ningún cálculo |
| Etiquetas de valor en las cuatro agrupaciones | Autoajuste de tipografía + colocación con detección de colisión 2D |
| Selector de indicador: Disponibilidad / Uso / Ambos | Identidad fija por serie (teal-círculos / azul-cuadrados) |
| Disponibilidad histórica por fecha | Reconstruida con las horas de cada corte, no con el valor actual |
| Corrección de bombas compartidas en el histórico | Resolución por `equiposDeDefinicion`; coincidencia de 94,7 % con la tarjeta |
| Corrección de «Año» sin gráfica | Se dibuja el punto único en lugar de reemplazarlo por un texto |
| Corrección de excepción `_resolveAnimations` en la leyenda | `datasetIndex` correcto; capas auxiliares no clicables |
| Simplificación de leyendas | `Disponibilidad · Uso · Sin datos · Meta 90 %` |
| Exportación PNG / PDF fiel al modo elegido | Título, series y leyenda correspondientes; nunca se escribe «Mixto» |

## 7. Calidad y verificación

- **Matriz de pruebas:** 12 combinaciones (4 granularidades × 3 modos) sin errores en consola.
- **Estabilidad:** una sola instancia de Chart.js tras cambios repetidos de modo y granularidad.
- **Consistencia de cifras:** el último punto diario de Disponibilidad coincide con la tarjeta del reporte en el mismo corte y filtros.
- **Exportaciones verificadas:** PNG y PDF con tamaño y contenido no vacío en los tres modos.
- **Gestión de caché:** invalidación por `?v=` y verificación de la versión servida antes de dar por bueno un cambio.

## 8. Documentación

- `README.md` actualizado con: separación bombas → línea → promedio, criterio de cobertura parcial, agrupaciones temporales, identidad visual de series y alcance del reporte.
- `CONFIG.reporte.tajosHabilitados` documentado como lista blanca de tajos.
- Reglas de publicación (`tools\subir-version.ps1`) y verificación por `?nc=` documentadas.

---

## Incidencias relevantes corregidas

| Incidencia | Causa | Corrección |
| --- | --- | --- |
| PDF se descargaba vacío | Doble transformación de coordenadas fuera del `MediaBox` | Composición de página con una sola transformación + validación de captura |
| El modal de reporte no abría | Error de sintaxis en `reporte.js` | Validación con `new Function()` antes de publicar |
| Cuelgue al usar «Solo con datos» | Listeners acumulados exponencialmente sobre el mismo nodo | Guarda `__enlazado` + render coalescido |
| «Año» no dibujaba la gráfica | Guard `puntos.length < 2` reemplazaba el canvas por texto | Se dibuja el punto único |
| Excepción `_resolveAnimations` en la leyenda | Ítems de leyenda sin `datasetIndex` | `datasetIndex` real en series y `-1` en capas auxiliares |
| Disponibilidad histórica desalineada | Resolución de línea por tramo perdía bombas compartidas | Resolución por `equipodefinicion` y acumulación de horas |

---

*Documento generado como soporte del reporte de actividades.*
