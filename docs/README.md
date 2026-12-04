# Documentación técnica

Índice de la documentación del proyecto **IntraEne** — Intranet de la
Superintendencia de Energía, Mina Cerrejón.

---

## Por dónde empezar

| Si quieres… | Lee |
|---|---|
| Entender **qué es** el proyecto | [../README.md](../README.md) |
| Entender **cómo está construido** | [ARQUITECTURA.md](ARQUITECTURA.md) |
| Saber **qué datos** hay y dónde | [MODELO-DE-DATOS.md](MODELO-DE-DATOS.md) |
| Entender la **captura diaria** | [CAPTURA-DIARIA.md](CAPTURA-DIARIA.md) |
| **Publicar** un cambio | [PUBLICACION.md](PUBLICACION.md) |
| Saber **qué se corrigió** y cuándo | [HISTORIAL-TECNICO.md](HISTORIAL-TECNICO.md) |
| Las **reglas de diseño** del portal | [../AGENTS.md](../AGENTS.md) |

---

## Documentos

### [ARQUITECTURA.md](ARQUITECTURA.md)

Cómo está construida la intranet por dentro.

- Las cuatro capas y la regla de que solo `sharepoint-api.js` hace `fetch`.
- Jerarquía de carga de scripts y por qué el orden importa.
- `config.js` como única fuente de datos estática.
- `env.js` y la resolución de rutas `.aspx`.
- `fetchJson()`, clasificación de errores (`RED`/`SESION`/`DATO`), anti-caché y digest.
- Flujo completo de una lectura y de una escritura.
- Las dos familias de cachés y por qué confundirlas causa bugs.
- Sincronización entre pestañas y compuerta de 10 s.
- PWA, cola offline y desbloqueo de audio.
- Tabla de restricciones que explican cada decisión.

### [MODELO-DE-DATOS.md](MODELO-DE-DATOS.md)

Listas de SharePoint con sus columnas reales.

- `BomRegistrosForm` — cierres de turno.
- `BomBitacoraEstados` — cambios de estado, append-only.
- `BomEstaciones` — estado vivo.
- `BomLineas` — líneas y geometría.
- `BomUsers` / `BomRoles` / `BomConfig` — permisos propios.
- Biblioteca `SistemaBombeo` — documentos y metadatos.
- Reglas de resolución entre listas y por qué cada una es así.
- Tabla de errores que ya ocurrieron y su causa.

### [CAPTURA-DIARIA.md](CAPTURA-DIARIA.md)

Los tres modos de `Registro-Diario.aspx` en detalle.

- `?modo=horas`, `?modo=estado`, `?modo=matriz`.
- Día operativo 06:00 → 05:59, la fórmula y la ventana UTC.
- Validación de horas, motivos condicionales, alta vs. corrección.
- El **puente** de horas a bitácora: regla, tres casos y verificación.
- Cola offline, claves de deduplicación y sincronización.
- Alertas en vivo: sonido, agrupación anti-ráfaga, anti-spam.
- Resolución de estado por fecha histórica.
- Permisos en la captura.

### [PUBLICACION.md](PUBLICACION.md)

Cómo los cambios llegan a SharePoint.

- El modelo de despliegue por OneDrive (no hay `git push` para publicar).
- `subir-version.ps1` y la convención de numeración.
- Cómo verificar que llegó, y la regla de oro sobre la latencia.
- Actualizar el proyecto desde otro equipo.
- Codificación: BOM obligatorio en `.aspx`.
- Añadir una página nueva (los cuatro sitios que hay que tocar).
- Tabla de problemas frecuentes con su solución.

### [HISTORIAL-TECNICO.md](HISTORIAL-TECNICO.md)

Bitácora de correcciones desde la v14 hasta la v15. Es el documento más largo y
está organizado por versión. Útil para entender **por qué** una regla existe: casi
todas nacieron de un bug real en tablet física.

---

## Documentos fuente del negocio

En [`../DocExt/`](../DocExt/):

| Archivo | Contenido |
|---|---|
| `Reporte_Actividades_Intranet_Bombeo.md` | Reporte de actividades del proyecto |
| `KmlRutas*.kml` / `.kmz` | Trazados de las rutas de bombeo |
| `HorasBombas_Octubre_2026-Dewatering.xlsx` | Horas de bombeo de octubre |
| `Seguimiento Estaciones de Bombeo.xlsx` | Seguimiento de estaciones |
| `ListadoCodigosDown&StandBy.xlsx` | Catálogo de códigos de motivo |
| `NivelesConsolidado.csv` | Niveles por tajo |
| `registro_diario_de_bombeo_demo_interactiva.html` | Demo interactiva previa |
| `5000920021 (1).pdf` | Documento técnico de referencia |

---

## Convenciones de esta documentación

- **Español**, porque el proyecto y sus usuarios son hispanohablantes.
- Las tablas se usan para comparar; las listas para enumerar pasos.
- Cada documento cierra con «Ver también» apuntando a los relacionados.
- Los bloques `⚠️` marcan trampas que ya costaron un bug.
- Los ejemplos de código son **reales**, extraídos del proyecto, no pseudocódigo.

---

## Mantener la documentación

Si cambias una regla de negocio, actualiza el documento que la describe **en el
mismo commit**. Las reglas más importantes están duplicadas a propósito en dos
sitios:

1. `README.md` §9 «Reglas de negocio que no se deben romper»
2. El documento temático correspondiente

Es redundancia intencional: quien lee el README de pasada debe ver la regla sin
tener que abrir otro archivo.
