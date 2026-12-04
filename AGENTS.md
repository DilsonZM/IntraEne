# AGENTS.md

# INTRANET GERENCIA DE ACTIVOS ELÉCTRICOS — MINA CERREJÓN

## 1. Propósito del proyecto

Este proyecto desarrolla una **Intranet profesional para la Gerencia de Activos Eléctricos de Mina Cerrejón**, utilizando el template visual **Electra** como base.

La solución debe evolucionar desde una página institucional hacia un **portal digital corporativo**, desde el cual los usuarios puedan acceder progresivamente a:

- Información de la Gerencia.
- Organización y estructura.
- Sistemas (Bombeo, Equipos Eléctricos, Redes y Subestaciones, Suministro de Energía).
- Sistema de Bombeo (documentos + disponibilidad).
- Gestión documental.
- Equipos.
- Operación.
- Mantenimiento.
- Ingeniería.
- Confiabilidad.
- Indicadores.
- Seguridad.
- Comunicaciones.
- Herramientas digitales.
- Contactos.

El sitio debe transmitir:

> **Energía que impulsa la operación.**

No debe parecer una página comercial de una empresa eléctrica.

Debe parecer una:

> **Intranet corporativa, técnica e industrial de una operación minera.**

---

# 1.1 Jerarquía organizacional

```
Gerencia Activos Eléctricos
   └── Superintendencia de Energía
          └── Unidad de Proceso: Sistemas de Bombeo
                 ├── Sistema de Bombeo
                 ├── Equipos Eléctricos
                 ├── Redes y Subestaciones
                 └── Suministro de Energía
```

Definida en `CONFIG.jerarquia`. No inventar áreas fuera de esta estructura.

---

# 2. Fuente de diseño

El proyecto parte del template **Electra** proporcionado por el usuario.

El objetivo NO es crear un sitio completamente diferente desde cero.

Se debe:

- Mantener la estructura visual de Electra cuando sea apropiado.
- Mantener el sistema de grid.
- Mantener el responsive design.
- Mantener las animaciones útiles.
- Mantener la composición del Hero.
- Mantener el lenguaje visual de tarjetas.
- Mantener el sistema de navegación cuando sea útil.
- Mantener Bootstrap si ya forma parte del proyecto.
- Reutilizar componentes existentes siempre que sea razonable.

Pero se debe reemplazar completamente el contenido genérico/comercial de Electra.

---

# 3. Contenido que debe eliminarse

Eliminar cualquier contenido relacionado con:

- Electricidad residencial.
- Venta de servicios eléctricos.
- Paquetes comerciales.
- Precios.
- Testimonios comerciales ficticios.
- Clientes ficticios.
- Direcciones ficticias.
- Teléfonos ficticios.
- Correos ficticios.
- Personas ficticias.
- "Buy Pro Version".
- "Current Electricity Services".
- "Power for Seamless Electricity Solutions".
- "Energy Ease Packages".
- "Electra Care Packages".
- Lorem Ipsum.
- Información comercial del template.

No dejar contenido del template que pueda interpretarse como información real de Cerrejón.

---

# 4. Identidad del sitio

## Nombre

**GERENCIA DE ACTIVOS ELÉCTRICOS**

## Ubicación / contexto

**Mina Cerrejón** — Superintendencia de Energía

## Mensaje principal

**Energía que impulsa la operación.**

## Mensaje secundario

**Información, conocimiento y herramientas para una operación segura, confiable y eficiente.**

Utilizar lenguaje:

- Institucional.
- Técnico.
- Industrial.
- Corporativo.
- Claro.
- Profesional.

Evitar lenguaje:

- Comercial.
- Publicitario.
- Residencial.
- Excesivamente promocional.

---

# 5. Regla crítica: no inventar información corporativa

Nunca inventar:

- Nombres de empleados.
- Cargos.
- Superintendencias.
- Gerencias.
- Indicadores.
- Valores.
- Estadísticas.
- Correos.
- Teléfonos.
- Direcciones.
- Procedimientos.
- Políticas.
- Datos operacionales.
- Información técnica no proporcionada.

Cuando un dato real no esté disponible, utilizar:

```text
[POR DEFINIR]
```

o:

```text
[INFORMACIÓN PENDIENTE]
```

o:

```text
[NOMBRE DEL ÁREA]
```

No reemplazar silenciosamente información faltante con conocimiento general.

---

# 6. Paleta corporativa

Utilizar obligatoriamente la siguiente paleta:

| Uso                  | Color      | HEX     |
| -------------------- | ---------- | ------- |
| Fondo                | White      | #FFFFFF |
| Texto principal      | Black      | #000000 |
| Paneles              | Light Grey | #EDEDED |
| Bordes               | Stone      | #BEA791 |
| Primario             | Teal       | #00AFAA |
| Secundario           | Mid Blue   | #00649E |
| Categoría secundaria | Mid Purple | #763F84 |
| Información especial | Mid Pink   | #DD0068 |
| Error / peligro      | Mid Red    | #BC3D17 |
| Éxito / operativo    | Mid Green  | #30903A |

## Uso de colores

Prioridad:

1. Black.
2. White.
3. Light Grey.
4. Teal.
5. Mid Blue.

Usar:

- Green → éxito / estado operativo.
- Red → errores / eliminación / alertas.
- Purple → categorías secundarias.
- Pink → información especial.
- Stone → bordes / estructura.

No convertir la interfaz en una composición multicolor.

---

# 7. Tipografía

Preferir:

```css
font-family:
  "Segoe UI",
  Arial,
  sans-serif;
```

Si Electra utiliza otra fuente, puede conservarse si está disponible localmente y no genera dependencia crítica de Internet.

Evitar dependencias externas obligatorias como Google Fonts/CDN.

---

# 8. Arquitectura técnica

La aplicación debe funcionar dentro del entorno corporativo de SharePoint.

## No utilizar

- Node.js.
- npm.
- yarn.
- pnpm.
- Vite.
- Webpack.
- Angular CLI.
- React con proceso de build.
- Vue con proceso de build.
- PHP.
- Express.
- Backend propio.
- Firebase.
- Supabase.
- Bases de datos externas.
- Servicios cloud externos para persistencia.
- APIs externas como fuente obligatoria de información.

## Sí utilizar

- HTML5.
- CSS3.
- JavaScript ES6+ Vanilla.
- Bootstrap local.
- JavaScript local.
- SVG inline.
- Font Awesome local si aplica.
- SharePoint REST API.
- `_spPageContextInfo`.
- `fetch`.
- `XMLHttpRequest`.
- SharePoint Lists.
- SharePoint Document Libraries.

---

# 9. Principio arquitectónico

La solución debe seguir:

```text
Usuario
   ↓
Intranet Gerencia de Activos Eléctricos
   ↓
SharePoint
   ↓
Lists / Libraries / Pages
```

SharePoint debe ser la fuente de verdad.

El frontend no debe convertirse en una base de datos.

## Arquitectura de sistemas (parametrizada)

Los 4 sistemas comparten una misma lógica visual. El árbol documental y el mapa
se renderizan a partir de `CONFIG`:

```text
CONFIG.sistemas[]        → hub de sistemas (pages/Sistemas.aspx)
CONFIG.estructuras[id]   → árbol documental de cada sistema
CONFIG.mapa              → Leaflet local + WGS84/EPSG:3857 + capas
CONFIG.tajos[]           → polígonos de tajos de ejemplo
CONFIG.estaciones[]      → estaciones de bombeo
CONFIG.lineasBombeo[]    → polilíneas y atributos de ejemplo
```

Funciones genéricas en `app.js`:

```javascript
App.renderSistemaTree(containerId, sistemaId)
App.selectFolder(folderId)
App.toggleFolder(event, folderId)
App.renderEstacionesMapa(containerId)
App.showEstacion(estacionId)
```

No crear lógica separada por sistema: parametrizar con `data-sistema`.

## Mapa operacional

- Leaflet debe permanecer local en `lib/leaflet/`; no usar CDN.
- El mapa principal usa WGS84/EPSG:3857, centro aproximado de Cerrejón y `maxBounds` para la concesión.
- `CONFIG.mapa.permitirTilesExternos` controla Esri Satélite/OSM. Dominios: `server.arcgisonline.com` y `*.tile.openstreetmap.org`.
- El plano local se activa solo cuando GIS entregue el archivo georreferenciado definido en `CONFIG.mapa.plano`.
- Tajos y estaciones aproximados deben conservar `aproximado: true` y `fuente: "[POR DEFINIR - validar con Topografía]"`.
- Las líneas se leen desde `SPApi.getLineasBombeo()` cuando `siteUrl` está configurado; sin URL se usa `CONFIG.lineasBombeo`.
- No mezclar REST con la presentación. Los errores 401/403/404/500 deben mostrarse en el badge/ficha del mapa.
- La lista `LineasBombeo` requiere: `Title`, `Tajo`, `Estado`, `DiametroPulgadas`, `LongitudM`, `CaudalM3h`, `Material`, `Disponible`, `Geometria`, `FechaActualizacion`.

---

# 10. Estructura funcional

La arquitectura conceptual del portal es:

```text
INTRANET GERENCIA DE ENERGÍA
│
├── Inicio
│
├── Nosotros
│   ├── Quiénes somos
│   ├── Organización
│   ├── Qué hacemos
│   └── Nuestro equipo
│
├── Sistemas
│   ├── Sistema Eléctrico
│   ├── Sistema de Bombeo
│   ├── Infraestructura
│   └── Equipos
│
├── Sistema de Bombeo
│   ├── Dashboard
│   ├── Equipos
│   ├── Operación
│   ├── Mantenimiento
│   ├── Planos
│   ├── Manuales
│   ├── Procedimientos
│   ├── Inspecciones
│   └── Seguridad
│
├── Gestión Documental
│   ├── Documentos
│   ├── Planos
│   ├── Manuales
│   ├── Procedimientos
│   └── Registros
│
├── Indicadores
│
├── Seguridad
│
├── Comunicaciones
│
└── Contactos
```

---

# 11. Navegación principal

El menú de Electra debe transformarse en:

```text
INICIO
NOSOTROS
SISTEMAS
BOMBEO
GESTIÓN DOCUMENTAL
INDICADORES
SEGURIDAD
CONTACTOS
```

Puede utilizarse dropdown.

## Sistemas

```text
Sistema Eléctrico
Sistema de Bombeo
Infraestructura
Equipos
Operación
Mantenimiento
Ingeniería
```

## Bombeo

```text
Inicio
Equipos
Operación
Mantenimiento
Planos
Manuales
Procedimientos
Inspecciones
Seguridad
```

---

# 12. Home

La Home debe funcionar como dashboard institucional, NO como explorador documental.

Orden recomendado:

```text
Header
↓
Hero
↓
Quiénes somos
↓
Cómo estamos constituidos
↓
Nuestros sistemas
↓
Sistema de Bombeo destacado
↓
Accesos rápidos
↓
Indicadores
↓
Seguridad
↓
Actualidad
↓
Nuestro equipo
↓
Conocimiento técnico
↓
Footer
```

---

# 13. Hero

Utilizar el Carousel de Electra.

## Slide 1

Etiqueta:

```text
GERENCIA DE ENERGÍA
```

Título:

```text
Energía que impulsa la operación
```

Descripción:

```text
Un espacio central para consultar información, sistemas, documentación e indicadores de la Gerencia de Energía de Mina Cerrejón.
```

CTA:

```text
CONOCER LA GERENCIA
```

CTA secundario:

```text
EXPLORAR SISTEMAS
```

---

## Slide 2

Etiqueta:

```text
SISTEMA DE BOMBEO
```

Título:

```text
Información técnica para una operación confiable
```

Descripción:

```text
Accede a información de equipos, operación, mantenimiento, planos, procedimientos y documentación técnica del Sistema de Bombeo.
```

CTA:

```text
IR AL SISTEMA DE BOMBEO
```

---

## Slide 3

Etiqueta:

```text
GESTIÓN Y CONFIABILIDAD
```

Título:

```text
Datos que apoyan mejores decisiones
```

Descripción:

```text
Consulta indicadores, información técnica y herramientas que facilitan la gestión de mantenimiento, operación y confiabilidad.
```

CTA:

```text
VER INDICADORES
```

---

# 14. Sección Nosotros

Título:

```text
¿QUIÉNES SOMOS?
```

Subtítulo:

```text
Una Gerencia enfocada en la continuidad de la operación
```

Contenido:

```text
La Gerencia de Energía integra capacidades técnicas, operativas y de gestión orientadas a garantizar la disponibilidad, confiabilidad y seguridad de los sistemas que soportan la operación.

Desde esta intranet buscamos centralizar información relevante, facilitar el acceso a herramientas y documentación técnica y fortalecer la colaboración entre los equipos que hacen posible la operación.
```

No agregar responsabilidades específicas no confirmadas.

---

# 15. Cómo estamos constituidos

Título:

```text
¿CÓMO ESTAMOS CONSTITUIDOS?
```

Descripción:

```text
Conoce las áreas, equipos y principales responsabilidades que hacen parte de la Gerencia de Energía.
```

Preparar tarjetas para:

```text
Gerencia
Superintendencias
Operación
Mantenimiento
Ingeniería
Confiabilidad
Planeación
Soporte técnico
```

Utilizar placeholders hasta disponer de la estructura oficial.

---

# 16. Nuestros sistemas

Cambiar la sección "Services" de Electra por:

```text
NUESTROS SISTEMAS
```

Subtítulo:

```text
Conoce los sistemas que soportan nuestra operación
```

Cards:

## Sistema de Bombeo

```text
Información técnica, documental y operacional asociada al Sistema de Bombeo.
```

## Sistema Eléctrico

```text
Información relacionada con infraestructura y sistemas eléctricos asociados a la operación.
```

## Infraestructura

```text
Información técnica de infraestructura y activos que soportan la operación.
```

## Equipos

```text
Información de equipos, activos, mantenimiento y documentación técnica.
```

## Mantenimiento

```text
Herramientas e información para la gestión del mantenimiento y la confiabilidad.
```

## Ingeniería

```text
Información técnica, proyectos, planos y soluciones de ingeniería.
```

---

# 17. Sistema de Bombeo

Esta debe ser una sección visualmente prioritaria.

Título:

```text
SISTEMA DE BOMBEO
```

Subtítulo:

```text
Toda la información técnica en un solo lugar
```

Descripción:

```text
Consulta de forma organizada la información asociada a los sistemas, equipos, documentación, mantenimiento, operación e inspecciones del Sistema de Bombeo.
```

Accesos:

```text
Equipos
Planos
Manuales
Procedimientos
Mantenimiento
Inspecciones
Operación
Seguridad
```

CTA:

```text
INGRESAR AL SISTEMA DE BOMBEO
```

---

# 18. Accesos rápidos

Crear cards:

```text
Gestión Documental
Indicadores
Equipos
Mantenimiento
Planos
Seguridad
```

Cada tarjeta debe tener:

- Icono.
- Título.
- Descripción.
- CTA.

---

# 19. Indicadores

Título:

```text
¿CÓMO ESTAMOS?
```

Subtítulo:

```text
Indicadores para conocer el estado de nuestra gestión
```

Indicadores iniciales:

```text
Disponibilidad
Cumplimiento
Trabajo pendiente
Confiabilidad
Mantenimiento
Seguridad
```

Nunca inventar valores.

Usar:

```text
--
```

hasta conectar las fuentes reales.

---

# 20. Seguridad

Título:

```text
SEGURIDAD ES LO PRIMERO
```

Descripción:

```text
La seguridad es un componente fundamental de nuestra operación. Este espacio permite consultar información, requisitos y recursos relacionados con la gestión segura de nuestras actividades.
```

Accesos:

```text
RECURSOS DE SEGURIDAD
PROCEDIMIENTOS
DOCUMENTACIÓN
```

---

# 21. Comunicaciones

Agregar:

```text
ACTUALIDAD
```

Preparar cards para:

- Noticias.
- Comunicados.
- Actualizaciones.
- Proyectos.
- Cambios importantes.
- Reconocimientos.

La fuente futura deberá ser una SharePoint List.

---

# 22. Nuestro equipo

Título:

```text
NUESTRO EQUIPO
```

Subtítulo:

```text
Personas que hacen posible nuestra operación
```

Preparar tarjetas para:

- Gerencia.
- Líderes de área.
- Operación.
- Mantenimiento.
- Ingeniería.
- Confiabilidad.

Utilizar:

```text
[NOMBRE]
[CARGO]
[ÁREA]
```

hasta recibir información oficial.

---

# 23. Conocimiento técnico

Título:

```text
CONOCIMIENTO TÉCNICO
```

Descripción:

```text
Encuentra procedimientos, manuales, planos, formatos, registros y demás información técnica necesaria para nuestra operación.
```

Categorías:

```text
Procedimientos
Manuales
Planos
Formatos
Registros
Estándares
Instructivos
```

CTA:

```text
EXPLORAR DOCUMENTACIÓN
```

---

# 24. Gestión documental

El módulo documental debe conservar la arquitectura definida en el proyecto maestro.

Biblioteca:

```text
SistemaBombeo
```

Estructura:

```text
01_Información_General
02_Planos
03_Manuales
04_Mantenimiento
05_Inspecciones
06_Operación
07_Seguridad
```

Debe soportar posteriormente:

- Carpetas.
- Breadcrumb.
- Árbol documental.
- Búsqueda.
- Filtros.
- Metadatos.
- Upload.
- Download.
- Open.
- Rename.
- Delete.
- Permisos.
- Grid.
- Lista.

---

# 25. Metadatos documentales

Preparar integración con:

```text
Código de equipo
Equipo
Sistema
Tipo de documento
Disciplina
Año
Estado
Revisión
Responsable
Fecha de vigencia
```

Los metadatos deben existir en SharePoint.

No simularlos exclusivamente con JavaScript.

---

# 26. SharePoint REST API

Centralizar las llamadas en:

```text
SharePointAPI
```

Funciones previstas:

```javascript
getFolders()
getFiles()
uploadFile()
createFolder()
renameFile()
renameFolder()
deleteFile()
deleteFolder()
getCurrentUser()
getPermissions()
```

No mezclar directamente REST API con la lógica visual.

---

# 27. Seguridad

SharePoint es la autoridad real.

Nunca confiar en JavaScript para seguridad.

El frontend únicamente puede:

- Ocultar botones.
- Deshabilitar botones.
- Adaptar UX.
- Mostrar permisos.

Pero SharePoint debe controlar:

- Lectura.
- Escritura.
- Eliminación.
- Modificación.
- Acceso.

Manejar correctamente:

```text
401
403
404
409
500
```

Mostrar mensajes claros al usuario.

---

# 28. Performance

Evitar:

- Cargar toda la biblioteca al inicio.
- Recorrer recursivamente todas las carpetas.
- Ejecutar cientos de llamadas REST.
- Descargar información innecesaria.
- Dependencias externas innecesarias.

Utilizar:

- Lazy loading.
- `$select`.
- `$filter`.
- Paginación.
- Caché temporal en memoria.
- Carga bajo demanda.

---

# 29. Responsive

Prioridad:

1. Desktop.
2. Laptop.
3. Tablet.

No permitir:

- Scroll horizontal.
- Menús rotos.
- Cards desbordadas.
- Texto cortado.
- Hero deformado.

---

# 30. Animaciones

Mantener el carácter visual de Electra, pero hacerlo corporativo.

Permitido:

- Fade.
- Slide.
- Hover.
- Transiciones.
- Microinteracciones.

Evitar:

- Animaciones excesivas.
- Efectos distractores.
- Parallax innecesario.
- Movimiento constante.

---

# 31. Iconografía

Utilizar iconografía consistente.

Mapeo sugerido:

```text
Energía              → fa-bolt
Bombeo               → fa-water
Equipos              → fa-cogs
Equipos Eléctricos   → fa-bolt
Redes y Subestaciones→ fa-sitemap
Suministro de Energía→ fa-plug
Mantenimiento        → fa-tools
Documentos           → fa-folder-open
Planos               → fa-drafting-compass
Indicadores          → fa-chart-line
Seguridad            → fa-hard-hat
Ingeniería           → fa-project-diagram
Operación            → fa-industry
Personas             → fa-users
Información          → fa-info-circle
Estándares           → fa-shield-alt
Mapa                 → fa-map-marked-alt
```

## ⚠️ IMPORTANTE: solo Font Awesome 5

El proyecto usa **Font Awesome 5.15.4 (local)** en `lib/fontawesome/`.

**Verificar que el icono exista en FA5** antes de usarlo. Iconos inexistentes se renderizan en blanco.

Iconos verificados como válidos en este proyecto:

```text
fa-sitemap          ✅
fa-plug             ✅
fa-shield-alt       ✅
fa-map-marked-alt   ✅
fa-layer-group      ✅
fa-file-signature   ✅
```

Para verificar un icono nuevo:

```powershell
Select-String -Path lib/fontawesome/all.css -Pattern "\.fa-nombre:before"
```

Preferir iconos locales.

---

# 32. Imágenes

Las imágenes comerciales de Electra deben sustituirse progresivamente por imágenes relacionadas con:

- Mina.
- Bombeo.
- Energía.
- Infraestructura.
- Equipos.
- Ingeniería.
- Operación.
- Mantenimiento.

No usar imágenes comerciales de Electra como contenido final.

Si todavía no existen imágenes oficiales, mantener temporalmente las actuales únicamente para validar el layout.

---

# 33. Dependencias

Toda librería visual debe poder almacenarse localmente.

Ejemplo:

```text
SiteAssets/
└── SitePages/
    └── energia-intranet/
        └── lib/
            ├── bootstrap/
            ├── fontawesome/
            └── owl-carousel/
```

Evitar:

```html
<script src="https://cdn...">
```

como dependencia crítica.

---

# 34. Estructura recomendada

> **Publicado en SharePoint:**
> `SiteAssets/SitePages/energia-intranet/`
> Las páginas son **`.aspx`**. No se usa `.html`.

```text
energia-intranet/
│
├── Inicio.aspx                 ← PORTADA (raíz)
│
├── pages/
│   ├── Nosotros.aspx
│   ├── Sistemas.aspx
│   ├── Bombeo.aspx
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
│   └── energia.css
│
├── js/
│   ├── config.js               ← configuración centralizada
│   ├── env.js                  ← entorno y rutas
│   ├── sharepoint-api.js       ← ÚNICA capa REST
│   ├── demo-data.js            ← datos de ejemplo
│   ├── historial-data.js       ← histórico de ejemplo
│   └── app.js                  ← lógica, mapa, componentes
│
├── img/
├── data/
│
└── lib/
```

---

# 35. Configuración

Centralizar configuración:

```javascript
const CONFIG = {
    siteTitle: "Gerencia de Energía",
    siteSubtitle: "Mina Cerrejón",

    sharePoint: {
        siteUrl: "",
        documentLibrary: "SistemaBombeo"
    },

    modules: {
        bombeo: true,
        documental: true,
        indicadores: true,
        seguridad: true,
        comunicaciones: true
    }
};
```

No dispersar URLs ni nombres de bibliotecas por el código.

---

# 36. Componentes

Crear componentes reutilizables cuando sea posible:

```text
Header
Navigation
Hero
SectionHeader
SystemCard
QuickAccessCard
IndicatorCard
TeamCard
NewsCard
DocumentCard
Footer
Toast
Modal
LoadingState
EmptyState
```

No duplicar HTML innecesariamente.

---

# 37. Footer

Debe contener:

```text
GERENCIA DE ENERGÍA

Mina Cerrejón

Información, herramientas y conocimiento para apoyar una operación segura, confiable y eficiente.
```

Links:

```text
Inicio
Nosotros
Sistemas
Sistema de Bombeo
Gestión Documental
Indicadores
Seguridad
Contactos
```

Además:

```text
Uso interno
```

No inventar datos de contacto.

---

# 38. Orden de implementación

## FASE 1

Identidad:

- Header.
- Logo.
- Navegación.
- Colores.
- Hero.
- Footer.

## FASE 2

Contenido institucional:

- Nosotros.
- Organización.
- Equipo.
- Sistemas.

## FASE 3

Módulos:

- Sistema de Bombeo.
- Gestión Documental.
- Indicadores.
- Seguridad.
- Comunicaciones.

## FASE 4

SharePoint:

- Lists.
- Document Libraries.
- Noticias.
- Indicadores.
- Documentos.

## FASE 5

Gestión documental avanzada:

- Árbol.
- Breadcrumb.
- Búsqueda.
- Filtros.
- Metadatos.
- Upload.
- Download.
- Rename.
- Delete.
- Permissions.

---

# 39. Regla para modificar Electra

Antes de crear un componente nuevo:

1. Revisar si Electra ya tiene un componente equivalente.
2. Reutilizarlo si es adecuado.
3. Adaptar HTML/CSS antes de duplicar.
4. Mantener las clases existentes cuando no generen conflicto.
5. Crear nuevas clases únicamente cuando aporten una función real.

No destruir innecesariamente la estructura original.

---

# 40. Regla de código

Todo código debe ser:

- Funcional.
- Ejecutable.
- Mantenible.
- Modular.
- Compatible con SharePoint.
- Compatible con navegadores empresariales modernos.
- Sin dependencias de build.
- Sin pseudocódigo.

No entregar:

```text
TODO
implement later
...
pseudo implementation
```

si se ha solicitado una funcionalidad completa.

---

# 40.1 Regla de formato: solo .aspx

El proyecto **migró de `.html` a `.aspx`** y `file://` ya no es un escenario soportado.

- Todas las páginas son **`.aspx`** y viven en SharePoint
  (`SiteAssets/SitePages/energia-intranet/`).
- **No crear, restaurar ni entregar `.html`.** No existe `index.html`.
- La portada es **`Inicio.aspx`**, en la raíz de la carpeta.
- Las rutas internas son **relativas** (nunca `/sites/...` absolutas).
- Los `.aspx` se guardan en **UTF-8 con BOM**; sin BOM se rompen los acentos
  («EnergÃ­a»).
- Los nombres de archivo van **capitalizados**: `pages/Bombeo.aspx`.
- Para regenerar las páginas: `tools\generar-aspx.ps1`.
- `js/env.js` es el único punto que resuelve rutas; si se añade una página hay que
  registrarla allí **y** en el generador.

Verificación en navegador (consola):

```javascript
APP_ENV.detalle()
```

---

# 41. Regla de contenido

No utilizar:

```text
Lorem ipsum
```

No utilizar:

```text
John Doe
Jane Doe
123456789
example@email.com
```

como contenido final.

Usar placeholders corporativos:

```text
[NOMBRE]
[CARGO]
[ÁREA]
[INDICADOR]
[VALOR]
[POR DEFINIR]
```

---

# 42. Criterio visual

La aplicación debe sentirse:

```text
Industrial
+
Corporativa
+
Técnica
+
Moderna
+
Confiable
```

No debe sentirse:

```text
Comercial
+
Residencial
+
Genérica
+
Plantilla sin adaptar
```

---

# 43. Criterio de UX

Al entrar al portal, el usuario debe poder responder rápidamente:

```text
¿Qué es este sitio?
        ↓
Gerencia de Activos Eléctricos

¿Qué hace?
        ↓
Soporta la operación mediante sistemas,
información y gestión técnica.

¿Qué sistemas existen?
        ↓
Sistemas (Bombeo, Equipos Eléctricos,
Redes y Subestaciones, Suministro de Energía)

¿Dónde está Bombeo?
        ↓
Sistema de Bombeo

¿Dónde están los documentos?
        ↓
Gestión Documental

¿Cómo estamos?
        ↓
Indicadores

¿Dónde encuentro seguridad?
        ↓
Seguridad
```

---

# 44. Primera entrega obligatoria

La primera versión debe priorizar el **Home de la Intranet**.

Debe contener:

1. Header.
2. Menú.
3. Hero.
4. Nosotros.
5. Organización.
6. Nuestros Sistemas.
7. Sistema de Bombeo.
8. Accesos rápidos.
9. Indicadores.
10. Seguridad.
11. Actualidad.
12. Nuestro equipo.
13. Conocimiento técnico.
14. Footer.

No comenzar inicialmente por las operaciones avanzadas de documentos.

Primero debe aprobarse visualmente la identidad del portal.

---

# 45. Criterio de éxito

El resultado será considerado correcto si una persona que vea la página entiende inmediatamente:

> "Este es el portal interno de la Gerencia de Energía de Mina Cerrejón."

Y puede identificar claramente:

- Quiénes somos.
- Cómo estamos organizados.
- Qué sistemas gestionamos.
- Qué es el Sistema de Bombeo.
- Dónde encontrar documentación.
- Dónde consultar indicadores.
- Dónde encontrar información de seguridad.
- Dónde encontrar comunicaciones.
- Cómo navegar hacia los futuros módulos.

---

# 46. Regla final para el agente

Antes de implementar cualquier funcionalidad, comprobar:

### ¿Esto pertenece realmente a la Intranet de la Gerencia de Energía?

### ¿Respeta la identidad industrial/corporativa?

### ¿Respeta la paleta definida?

### ¿Reutiliza Electra cuando corresponde?

### ¿Evita inventar información?

### ¿Es compatible con SharePoint?

### ¿Evita dependencias que requieran instalación?

### ¿Mantiene la arquitectura preparada para el Sistema de Bombeo?

Si la respuesta es no, ajustar la implementación antes de continuar.

---

# 47. Referencia funcional existente

Existe un **Prompt Maestro de Gestión Documental del Sistema de Bombeo** que define la arquitectura técnica del futuro módulo documental.

Ese documento debe considerarse parte del contexto del proyecto.

La intranet actual representa la **capa superior**.

El gestor documental representa una **capa funcional posterior**.

No mezclar ambas responsabilidades prematuramente.

Arquitectura:

```text
┌──────────────────────────────────────────┐
│       INTRANET GERENCIA DE ENERGÍA       │
│                                          │
│  Institucional / Navegación / Portal     │
└────────────────────┬─────────────────────┘
                     │
          ┌──────────┼───────────┐
          │          │           │
          ▼          ▼           ▼
      SISTEMAS   INDICADORES  SEGURIDAD
          │
          ▼
┌──────────────────────────────────────────┐
│             SISTEMA DE BOMBEO            │
│                                          │
│ Operación | Equipos | Mantenimiento      │
│ Planos | Manuales | Procedimientos       │
└────────────────────┬─────────────────────┘
                     │
                     ▼
┌──────────────────────────────────────────┐
│          GESTIÓN DOCUMENTAL              │
│                                          │
│ SharePoint Document Library + REST API   │
└──────────────────────────────────────────┘
```

---

# 48. Resultado conceptual final

La solución debe evolucionar hacia:

> **GERENCIA DE ENERGÍA**
>
> **Energía que impulsa la operación.**
>
> Un portal central para conectar personas, sistemas, información, conocimiento técnico e indicadores.

El diseño debe ser suficientemente profesional para ser presentado ante:

- Gerencia.
- Mantenimiento.
- Operaciones.
- Ingeniería.
- Confiabilidad.
- Planeación.
- HSE.
- Superintendencias.
- Equipos técnicos.

Y suficientemente sencillo para que cualquier usuario pueda utilizarlo sin capacitación extensa.
