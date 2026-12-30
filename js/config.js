/* ============================================================


   CONFIGURACIÓN CENTRALIZADA — INTRANET GERENCIA DE ENERGÍA


   Editar aquí URLs, nombres de bibliotecas y flags de módulos.


   ============================================================ */





const CONFIG = {


    siteTitle: "Superintendencia de Energía",


    siteSubtitle: "Mina Cerrejón",


    siteTagline: "Energía que impulsa la operación",


    siteDescription: "Información, conocimiento y herramientas para una operación segura, confiable y eficiente",


    areaResponsable: "Energía",


    usoInterno: "Uso interno",





    /* ---------- Entorno (SharePoint / local) ----------


       El proyecto usa SOLO .aspx. js/env.js detecta si la app corre


       dentro de SharePoint o de un iframe y normaliza todas las rutas.





       modo: "auto"        detecta solo


             "local"       fuerza modo local (sin llamadas REST)


             "sharepoint"  fuerza modo SharePoint





       Rutas: RELATIVAS. La app vive en SiteAssets/SitePages/energia-intranet


       y funciona igual en cualquier subcarpeta, sin rutas absolutas. */


    entorno: {


        modo: "auto",


        autoAjustarAlto: true,        // publica --sp-viewport-h dentro del iframe


        paginaInicio: "Inicio.aspx"   // portada (en la raiz de la app)


    },





    /* ---------- SharePoint ---------- */


    sharePoint: {


        /* URL del sitio (colección) donde vive la intranet.


           [CONFIRMAR] El enlace compartido apunta a una carpeta de este sitio;


           AJUSTAR si la colección final es otra. */


        siteUrl: "https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia",





        /* ---------- BIBLIOTECA DE ACTIVOS (fotos + documentos) ----------


           Todo el material gráfico y documental vive en UNA sola biblioteca.


           Dentro de ella, cada sistema ocupa su propia carpeta raíz:





             DocActivosElectricos/


               Sistema de Bombeo/


                 FotosSistemaBombeo/    <- fotografías (TAJO/TAJOBn/B1-L2/foto.jpg)


                 DocSistemaBombeo/      <- documentación del sistema





           IMPORTANTE: "FotosSistemaBombeo" y "DocSistemaBombeo" son ahora


           CARPETAS dentro de DocActivosElectricos, no bibliotecas. Las rutas


           son SIEMPRE relativas a la biblioteca y sin barra inicial.





           Para dar de alta otro sistema basta con añadir su entrada en


           `sistemas` con sus propias raíces. No crear carpetas que no existan:


           si un sistema no está declarado, sus fotos y documentos simplemente


           no se consultan (la app muestra el estado vacío correspondiente). */


        activos: {


            biblioteca: "DocActivosElectricos",


            sistemas: {


                bombeo: {


                    raiz: "Sistema de Bombeo",


                    fotos: "Sistema de Bombeo/FotosSistemaBombeo",


                    documentos: "Sistema de Bombeo/DocSistemaBombeo"


                },


                /* Redes y Subestaciones vive en su propia carpeta raíz dentro


                   de la MISMA biblioteca. Sin entrada `fotos`: esa carpeta no


                   existe todavía, así que las consultas de fotografías se


                   rechazan explícitamente en vez de inventar una ruta.





                   Verificado contra SharePoint: la raíz contiene


                   `DocRedesSubestaciones`, y dentro de ella las carpetas


                   Planos, Procedimientos, Mantenimiento y


                   "Actividades no rutinarias". */


                "redes-subestaciones": {


                    raiz: "Redes y Subestaciones",


                    documentos: "Redes y Subestaciones/DocRedesSubestaciones"


                },


                /* Equipos Eléctricos y Suministro de Energía siguen la MISMA


                   convención. Sus carpetas todavía NO existen en la biblioteca


                   (verificado: 404), así que se declaran aquí para que la vista


                   quede preparada y muestre un estado de «pendiente» limpio en


                   vez de un error de configuración. En cuanto se cree la


                   carpeta en SharePoint, el explorador la lee sin tocar código.


                   El nombre de carpeta debe coincidir EXACTAMENTE. */


                "equipos-electricos": {


                    raiz: "Equipos Electricos",


                    documentos: "Equipos Electricos/DocEquiposElectricos",


                    pendiente: true


                },


                "suministro-energia": {


                    raiz: "Suministro de Energia",


                    documentos: "Suministro de Energia/DocSuministroEnergia",


                    pendiente: true


                },


                /* Servipit: es una SECCIÓN DOCUMENTAL más de la MISMA


                   biblioteca `DocActivosElectricos`. Su carpeta raíz YA EXISTE


                   en SharePoint:


                     /sites/…/DocActivosElectricos/Servipit


                   y dentro hay `Estandares` (visible «Estándares») e


                   `Inducción Supervisores`.





                   OJO con el nombre físico: la carpeta se llama `Estandares`


                   SIN tilde, pero se MUESTRA como «Estándares». SharePoint


                   guarda el nombre real; por eso la ruta de configuración


                   usa `Estandares` (como está en el servidor) y el rótulo


                   visible se resuelve aparte. */


                "servipit": {


                    raiz: "Servipit",


                    documentos: "Servipit",


                    /* Rótulos visibles: la carpeta se llama `Estandares` SIN


                       tilde en el servidor, pero se muestra como «Estándares».


                       SharePoint guarda el nombre real y no se renombra (el


                       nombre físico es el que usa la API), así que aquí solo


                       se ajusta lo que se VE. */


                    rotulos: {


                        "Estandares": "Estándares"


                    }


                }


            },


            /* Ya NO se recorre el árbol de fotografías: cada panel resuelve


               directamente la carpeta del tajo, del nivel o de la bomba


               (2-3 peticiones). Por eso `profundidadFotos` y


               `concurrenciaFotos` se eliminaron: solo servían al recorrido


               completo, que era la causa de los ~6 s hasta la primera foto. */


            fotosPorCarpeta: 60


        },





        /* OBSOLETO — se conserva solo para no romper referencias antiguas.


           La documentación ya no se lee de esta biblioteca: usa


           `activos.sistemas.bombeo.documentos`. */


        documentLibrary: "SistemaBombeo",


        /* Ubicación de la app dentro del sitio (CONFIRMADA por el usuario):


           SiteAssets/SitePages/energia-intranet/


           Solo se usa para diagnóstico y enlaces absolutos auxiliares; la


           navegación real usa rutas RELATIVAS, para que funcione en


           cualquier subcarpeta de SiteAssets. */


        /* Geometria de las lineas de tuberia: un ARCHIVO GeoJSON en la


           biblioteca de SharePoint (no una lista: hay lineas de 99.832


           caracteres y una celda de SharePoint admite 63.999).


           - archivoGeometria: nombre del archivo dentro de la biblioteca


           - carpetaGeometria: subcarpeta ("" = raiz de la biblioteca)


           - bibliotecaGeometria: en que biblioteca vive


        */


        bibliotecaGeometria: "SistemaBombeo",


        archivoGeometria: "Tuberia.geojson",


        carpetaGeometria: "geometria",





        appPath: "/SiteAssets/SitePages/energia-intranet",


        lists: {


            noticias: "Actualidad",


            indicadores: "Indicadores",


            equipo: "Equipo",


            contactos: "Contactos",


            organigrama: "Organigrama",


            /* Listas del sistema de bombeo (prefijo Bom). */


            tajos: "BomTajos",


            lineasBombeo: "BomLineas",


            estaciones: "BomEstaciones",


            /* Maestro de activos alimentado desde Ellipse (`InfEstaciones.csv`).


               Guarda `Bomba` (código completo, sin prefijo) y `TipoMotor`, que


               es la fuente del tipo de accionamiento del desarrollo.


               `claveActivo` es el campo que cruza con `ESTACION` del CSV; su


               nombre interno real es `Title`. */


            activos: "BomActivos",


            claveActivo: "Title",


            /* Histórico de operación — LISTA ÚNICA (v12.88) y LISTA FÍSICA


               ÚNICA desde v12.89 (la legada fue eliminada del sitio).





               "Registro diario de horas de operación, standby y paradas down


               de equipos de bombeo por tajo". La alimenta Power Automate


               desde el formulario: una fila por BOMBA reportada, agrupadas


               por ID_ENVIO.





               Se referencia por GUID y NO por título: el nombre visible


               contiene una errata sin tilde ("operacin") y getbytitle


               responde 404. El GUID siempre resuelve.





               `BomHistoricoOperacion` ya NO EXISTE: sus 375 registros


               (1–25 oct 2026) viven aquí con ID_ENVIO = "MIG-OCT26", con


               paridad de horas verificada antes de borrarla


               (op 2120 h · standby 6219 h · down 664 h en las dos). */


            registrosForm: "738699cc-df7d-441e-b006-605bc9ad6137",


            /* Bitácora de CAMBIOS DE ESTADO en vivo (v14.71).


               Una fila por evento: la misma bomba puede tener tantas filas


               como cambios de estado tenga en el día. NUNCA se actualiza ni


               se borra: es un libro de eventos, no un estado por día.





               Columnas: BOMBA (indexada), TAJO, ESTACION, ESTADO (Elección:


               Operativo/Standby/Down), MOTIVO_STANDBY, MOTIVO_DOWN,


               OBSERVACIONES, FECHA_HORA (indexada, UTC), TECNICO, TURNO_REF.


               ItemEntityTypeFullName: SP.Data.BomBitacoraEstadosListItem.


               Permisos espejo de BomRegistrosForm (herencia rota). */


            bitacoraEstados: "1624cec1-9937-4ca1-a887-d164e4c47543",


            /* Catálogo de códigos de motivo de Down y Standby (v15.70).


               Fuente OFICIAL de los motivos: agregar, editar o desactivar un


               código se hace en la lista y NO requiere tocar el código de la


               aplicación.





               Columnas (nombre interno):


                 Title        Texto, obligatorio y único  → el CÓDIGO


                 Descripcion  Texto, obligatorio          → descripción


                 Tipo         Elección: Down | Standby | Ambos


                 Activo       Sí/No (predeterminado Sí)


                 Orden        Número, opcional            → orden visual





               El código se guarda como TEXTO para conservar ceros iniciales.


               Un código que sirve para los dos estados va en UNA fila con


               Tipo = Ambos, nunca duplicado. */


            codigos: "BomCod",


            /* Curvas de secado: nivel de agua por sumidero y fecha.


               Una fila por Tajo + Fecha (clave estable "TAJO|YYYY-MM-DD"). */


            curvasSecado: "BomCurvasSecado",


            /* Montaje / desmontaje (Fase 1-2). Listas nuevas propuestas:


               se crean en SharePoint solo tras aprobacion. La bandera de


               activacion vive en BomConfig (ControlMontajeActivo) y ademas


               se refleja aqui como control de despliegue, no de seguridad. */


            asignacionesBombas: "BomAsignacionesBombas",


            movimientosBombas: "BomMovimientosBombas",


            movimientosIntentos: "BomMovimientosIntentos",


            /* Condición técnica del componente (v17.61). Lista creada el


               2026-12-29. Append-only; ClaveIdempotencia es única en


               SharePoint. NO es ubicación ni montaje ni estado operativo. */


            eventosCondicion: "BomEventosCondicion"


        },


        /* ---------- MONTAJE / DESMONTAJE ----------


           Control de despliegue (no seguridad). `activo` se activa cuando


           migracion, consumidores, permisos y pruebas estan completos.


           El valor efectivo tambien se lee de BomConfig.ControlMontajeActivo. */


        /* Motivos de movimiento (catalogo propio, independiente de BomCod). */


        motivosDeMovimiento: function () { return MOTIVOS_MOVIMIENTO.slice(); },


        montaje: {


            /* Control de despliegue (no seguridad). La migracion de las 32


               posiciones inequivocas esta aplicada y verificada por


               relectura (32 posiciones, 32 asignaciones, 0


               inconsistencias). El permiso del rol y el esquema se


               revalidan igual en cada escritura. */


            activo: true,


            migracionCompletada: true,


            claveConfig: "ControlMontajeActivo",


            destinatarioCorreo: "dilson.zuleta.ext@cerrejon.com",


            condiciones: ["Operativa", "Con falla", "Pendiente de diagnostico"],


            destinos: ["Otra linea o posicion", "Taller", "Almacen", "Sin asignacion"],


            compartidas: ["L5/L6-20", "L5/L6+40"]


        },


        /* OBSOLETO — la biblioteca de fotos es ahora la carpeta


           `activos.sistemas.bombeo.fotos` dentro de DocActivosElectricos.


           Se conserva el nombre para diagnóstico. */


        libraryFotos: "FotosSistemaBombeo"


    },





    /* ---------- Sincronización en vivo ----------


       La página consulta SharePoint cada `intervaloMs` y aplica solo los


       componentes afectados, sin recargar. Ver `js/sync.js`.





       `activo: false` deja el portal estático. El intervalo mínimo aceptado


       por el módulo es 5 s; por debajo se usa 30 s. */


    /* ---------- SESIÓN: CIERRE POR CAMBIO DE TURNO ----------


       Valores PREDETERMINADOS (respaldo). La fuente principal es la lista


       `BomConfig` de SharePoint (fila unica), administrable desde el panel de


       Administracion sin tocar codigo ni publicar versiones. Si SharePoint no


       responde se usan estos valores y se avisa que es el respaldo.





       El cierre NO es por inactividad: ocurre siempre en los horarios de


       cierre (por defecto 06:15 y 18:15 America/Bogota) con independencia


       del tiempo conectado. `minutosAviso` anticipa la notificacion con


       cuenta regresiva. */


    sesion: {


        zonaHoraria: "America/Bogota",


        horariosCierre: ["06:15", "18:15"],


        minutosAviso: 5,


        /* Minutos validos para el aviso previo y separacion minima entre


           ventanas de aviso de los dos turnos. */


        avisoMin: 1,


        avisoMax: 60


    },





    /* ---------- NOTIFICACIONES DE BASE MONITOREO ----------


       Comportamiento de la pila flotante de alertas operativas. NO cambiar


       estos valores sin revisar `notifPintar()` en registro-diario.js: el


       diseno aprobado es una tarjeta flotante independiente del historial. */


    notificacionesMonitoreo: {


        persistentes: true,           // nunca se cierran solas


        cierreAutomatico: false,      // sin temporizador de cierre


        confirmacionIndividual: true, // solo el boton «Entendido» retira una


        orden: "descendente",         // la mas reciente arriba


        persistenciaPorUsuario: true, // clave local asociada al login


        animacionEntradaMs: 250,


        animacionSalidaMs: 180,


        /* v17.52: los avisos INFORMATIVOS (Operativo, Standby, En proceso u


           otro estado distinto de Down) son popups temporales que desaparecen


           solos. Solo los Down quedan anclados y requieren confirmacion.


           La duracion de los informativos vive aqui, en un solo lugar. */


        temporalesMs: 5000,


        maxTemporales: 4              // maximo de avisos informativos a la vez


    },





    sync: {


        activo: true,


        /* 15 s: el chequeo es SOLO el sello de la lista (~150 bytes). Solo


           cuando cambia se descargan ítems. Con 60 s, un estado reportado en


           otra pestaña tardaba hasta un minuto en pintarse en el mapa. */


        intervaloMs: 15000,


        /* Los reportes operativos son la lista más grande y cambian por lotes:


           se consultan con menos frecuencia que el resto. */


        intervaloReportesMs: 30000,


        /* Compuerta de cambios. Antes de releer estaciones/líneas/reportes se


           pide SOLO el sello de la lista (~150 bytes: LastItemModifiedDate,


           LastItemDeletedDate e ItemCount). Si no cambió, no se descarga


           ningún ítem. Ver `compuerta()` en js/sync.js. */


        compuerta: true,


        /* Auditoría persistente: cada evento detectado se guarda además en


           esta lista, con el autor y la fecha reales de SharePoint. Así la


           bitácora sobrevive a recargas y la ve todo el equipo. */


        listaBitacora: "BomBitacora",


        guardarBitacora: true


    },





    /* ---------- LÍNEA COMPLETA (definición compartida) ----------


       Una línea completa es el RECORRIDO desde su origen hasta su destino,


       aunque tenga varios tramos, niveles y bombas. Es la unidad que usan el


       árbol de estructura, los indicadores y el reporte.





       REGLAS DE IDENTIDAD


         · `id` es ESTABLE y no contiene códigos de bomba: reemplazar un


           equipo no crea ni elimina una línea.


         · No se cuenta por bombas, tramos del KML, geometrías ni registros de


           tramo. `tramos` solo sirve para dibujar y para el flujo.


         · `bombas` son POSICIONES (nombres base), no códigos. El equipo se


           resuelve dinámicamente con `equipoVigenteDePosicion()`.





       AGRUPACIÓN L5/L6


         Los seis ramales iniciales de EWP NO son seis líneas: L5 y L6 nacen en


         el fondo y comparten la continuación `231-294 → 294-RETENCION`. Forman


         UN conjunto (`conjunto: "EWP-L5L6"`) con dos entradas en paralelo y


         dos etapas comunes. Las bombas compartidas (231 y 294) cuentan UNA vez.





       TAJO DE ORIGEN


         `tajoOrigen` asigna la línea al tajo donde NACE, no al que llega. Una


         línea de EWP que termina en Retención sigue siendo de EWP: así no se


         duplica como línea del destino.


    */


    lineasCompletas: [


        /* ---- EWP: 5 líneas completas (L1, L2, L3, L4 y el conjunto L5/L6) ---- */


        {


            id: "EWP-L1", tajoOrigen: "EWP", sistema: "EWP", esquema: "L1",


            nombre: "L1 · EWP → CRS",


            origen: "Fondo EWP", destino: "CRS",


            tramos: ["270-169", "169-183", "183-CRS"],


            bombas: ["L1-FONDO", "L1-20", "L1+80"]


        },


        {


            id: "EWP-L2", tajoOrigen: "EWP", sistema: "EWP", esquema: "L2",


            nombre: "L2 · EWP → CRS",


            origen: "Fondo EWP", destino: "CRS",


            tramos: ["113-110", "110-193", "193-CRS"],


            bombas: ["L2-FONDO", "L2-20", "L2+80"]


        },


        {


            id: "EWP-L3", tajoOrigen: "EWP", sistema: "EWP", esquema: "L3",


            nombre: "L3 · EWP → CRS",


            origen: "Fondo EWP", destino: "CRS",


            tramos: ["216-214", "214-269", "269-CRS"],


            bombas: ["L3-FONDO", "L3-20", "L3+80"]


        },


        {


            id: "EWP-L4", tajoOrigen: "EWP", sistema: "EWP", esquema: "L4",


            nombre: "L4 · EWP → Laguna de Retención",


            origen: "Fondo EWP", destino: "Laguna de Retención",


            tramos: ["235-284", "284-283", "283-RETENCION"],


            bombas: ["L4-FONDO", "L4-20", "L4+40"]


        },


        {


            id: "EWP-L5L6", tajoOrigen: "EWP", sistema: "EWP", esquema: "L5/L6",


            nombre: "L5/L6 · EWP → Laguna de Retención",


            origen: "Fondo EWP", destino: "Laguna de Retención",


            conjunto: "EWP-L5L6",


            /* Dos entradas en paralelo + continuación compartida. Las bombas


               compartidas se declaran UNA sola vez en `bombasCompartidas`. */


            entradas: [


                { ramal: "L5", tramos: ["221-231"], bomba: "L5-FONDO" },


                { ramal: "L6", tramos: ["247-231"], bomba: "L6-FONDO" }


            ],


            tramosCompartidos: ["231-294", "294-RETENCION"],


            bombasCompartidas: ["L5/L6-20", "L5/L6+40"],


            bombas: ["L5-FONDO", "L6-FONDO", "L5/L6-20", "L5/L6+40"]


        },





        /* ---- Tabaco: 3 líneas completas (tres niveles, una tubería cada una) ---- */


        {


            id: "TABACO-L1", tajoOrigen: "TABACO", sistema: "Tabaco", esquema: "L1",


            nombre: "L1 · Tabaco → Embalse 140",


            origen: "Sumidero Tabaco B1", destino: "Embalse 140",


            tramos: ["LIN-1-B1", "LIN-1-B2", "LIN-1-B3"],


            bombas: ["L1-B1", "L1-B2", "L1-B3"]


        },


        {


            id: "TABACO-L2", tajoOrigen: "TABACO", sistema: "Tabaco", esquema: "L2",


            nombre: "L2 · Tabaco → Embalse 140",


            origen: "Sumidero Tabaco B1", destino: "Embalse 140",


            tramos: ["LIN-2-B1", "LIN-2-B2", "LIN-2-B3"],


            bombas: ["L2-B1", "L2-B2", "L2-B3"]


        },


        {


            id: "TABACO-L3", tajoOrigen: "TABACO", sistema: "Tabaco", esquema: "L3",


            nombre: "L3 · Tabaco → Embalse 140",


            origen: "Sumidero Tabaco B1", destino: "Embalse 140",


            tramos: ["LIN-3-B1", "LIN-3-B2", "LIN-3-B3"],


            bombas: ["L3-B1", "L3-B2", "L3-B3"]


        },





        /* ---- La Puente: 2 líneas × 3 niveles (KMZ 6.1 + corrección) ----


           REEMPLAZO COMPLETO. El modelo de prueba anterior


           (`PUENTE-E140-1/2/3`, una línea con una bomba genérica) queda fuera:


           las líneas oficiales son DOS, y cada una recorre los tres niveles


           del frente.





           ASIGNACIÓN DE BOMBAS CORREGIDA POR OPERACIÓN (2026-12-10). El KMZ


           6.1 rotula las bombas de los puntos con la línea EQUIVOCADA; el


           orden válido es el siguiente, y es el que manda:





             L1: 5000266 (−180 N) → 5000139 (−90 N) → 5000119 (+20 N)


             L2: 5000154 (−180 N) → 5000117 (−90 N) → 5000109 (+20 N)





           O sea: los tramos que el KMZ llama `L1` llevan las bombas que el


           KMZ marcaba como `L2`, y al revés. Los NOMBRES de los tramos NO se


           tocan: son la clave de `BomLineas` y renombrarlos rompería el


           vínculo con los registros históricos. Lo que se corrige es qué


           equipo va en cada uno.





           NOTA sobre 5000139: el KMZ trae el punto como «129 - L2 (-90)»,


           pero el equipo correcto es 5000139. Se usa el código que confirmó


           operación.





           SENTIDO DEL FLUJO: La Puente → Embalse 140. Confirmado por


           operación y por la geometría: el último vértice de `(+20)` coincide


           con el arranque de `Emablse140-CRS`.





           El KMZ rotula el primer nivel como «SUMIDERO» en el nombre del


           tramo, pero el nivel es **−180 N**: es la misma cota del fondo de


           Tabaco. Se usa −180 N para que el eje de niveles ordene de fondo


           hacia arriba (−180 → −90 → +20) y no por el texto del nombre.





           Cada nivel es un TRAMO con su propia geometría, igual que EWP: la


           bomba de un nivel cubre solo su tramo, así que si cae una bomba se


           pinta rojo su tramo y no la línea entera.





           `PUENTE-L3` se conserva como línea INACTIVA (ver `inactiva: true`)


           para no perder la fila histórica de BomLineas ni el historial de la


           bomba que tuviera asociada. No se dibuja ni cuenta en los KPIs. */


        {


            id: "PUENTE-L1", tajoOrigen: "LA-PUENTE", sistema: "La Puente", esquema: "L1",


            nombre: "L1 · La Puente → Embalse 140",


            origen: "La Puente −180 N", destino: "Embalse 140",


            tramos: ["L1 - LA PUENTE - SUMIDERO", "L1 - LA PUENTE (-90)", "L1 - LA PUENTE (+20)"],


            bombas: ["L1-180", "L1-90", "L1+20"]


        },


        {


            id: "PUENTE-L2", tajoOrigen: "LA-PUENTE", sistema: "La Puente", esquema: "L2",


            nombre: "L2 · La Puente → Embalse 140",


            origen: "La Puente −180 N", destino: "Embalse 140",


            tramos: ["L2 - LA PUENTE - SUMIDERO", "L2 - LA PUENTE (-90)", "L2 - LA PUENTE (+20)"],


            bombas: ["L2-180", "L2-90", "L2+20"]


        },


        {


            /* L3 fuera del KMZ 6.1: se conserva en gris, sin dibujar. */


            id: "PUENTE-L3", tajoOrigen: "LA-PUENTE", sistema: "La Puente", esquema: "L3",


            nombre: "L3 · La Puente → Embalse 140",


            origen: "La Puente −180 N", destino: "Embalse 140",


            inactiva: true,


            tramos: ["PUENTE-E140-3"], bombas: ["L3-FONDO"]


        },





        /* ---- Embalse 140: 3 líneas completas ---- */


        {


            id: "E140-L1", tajoOrigen: "EMBALSE 140", sistema: "Embalse 140", esquema: "L1",


            nombre: "L1 · Embalse 140 → CRS",


            origen: "Embalse 140", destino: "CRS",


            tramos: ["E140-CRS-1"], bombas: ["L1-FONDO"]


        },


        {


            id: "E140-L2", tajoOrigen: "EMBALSE 140", sistema: "Embalse 140", esquema: "L2",


            nombre: "L2 · Embalse 140 → CRS",


            origen: "Embalse 140", destino: "CRS",


            tramos: ["E140-CRS-2"], bombas: ["L2-FONDO"]


        },


        {


            id: "E140-L3", tajoOrigen: "EMBALSE 140", sistema: "Embalse 140", esquema: "L3",


            nombre: "L3 · Embalse 140 → CRS",


            origen: "Embalse 140", destino: "CRS",


            tramos: ["E140-CRS-3"], bombas: ["L3-FONDO"]


        },





        /* ---- CRS: 4 líneas completas ---- */


        {


            id: "CRS-L1", tajoOrigen: "CRS", sistema: "CRS", esquema: "L1",


            nombre: "L1 · CRS → Laguna Retención",


            origen: "CRS", destino: "Laguna Retención",


            tramos: ["CRS-RET-1"], bombas: ["L1-FONDO"]


        },


        {


            id: "CRS-L2", tajoOrigen: "CRS", sistema: "CRS", esquema: "L2",


            nombre: "L2 · CRS → Laguna Retención",


            origen: "CRS", destino: "Laguna Retención",


            tramos: ["CRS-RET-2"], bombas: ["L2-FONDO"]


        },


        {


            id: "CRS-L3", tajoOrigen: "CRS", sistema: "CRS", esquema: "L3",


            nombre: "L3 · CRS → Laguna Retención",


            origen: "CRS", destino: "Laguna Retención",


            tramos: ["CRS-RET-3"], bombas: ["L3-FONDO"]


        },


        {


            id: "CRS-L4", tajoOrigen: "CRS", sistema: "CRS", esquema: "L4",


            nombre: "L4 · CRS → Laguna Retención",


            origen: "CRS", destino: "Laguna Retención",


            tramos: ["CRS-RET-4"], bombas: ["L4-FONDO"]


        },





        /* ---- Comuneros: 5 líneas completas hacia El Ejemplo ---- */


        {


            id: "COM-L1", tajoOrigen: "COMUNEROS", sistema: "Comuneros", esquema: "L1",


            nombre: "L1 · Comuneros → El Ejemplo",


            origen: "Comuneros", destino: "El Ejemplo",


            tramos: ["COM-EJE-1"], bombas: ["L1-FONDO"]


        },


        {


            id: "COM-L2", tajoOrigen: "COMUNEROS", sistema: "Comuneros", esquema: "L2",


            nombre: "L2 · Comuneros → El Ejemplo",


            origen: "Comuneros", destino: "El Ejemplo",


            tramos: ["COM-EJE-2"], bombas: ["L2-FONDO"]


        },


        {


            id: "COM-L3", tajoOrigen: "COMUNEROS", sistema: "Comuneros", esquema: "L3",


            nombre: "L3 · Comuneros → El Ejemplo",


            origen: "Comuneros", destino: "El Ejemplo",


            tramos: ["COM-EJE-3"], bombas: ["L3-FONDO"]


        },


        {


            id: "COM-L4", tajoOrigen: "COMUNEROS", sistema: "Comuneros", esquema: "L4",


            nombre: "L4 · Comuneros → El Ejemplo",


            origen: "Comuneros", destino: "El Ejemplo",


            tramos: ["COM-EJE-4"], bombas: ["L4-FONDO"]


        },


        {


            id: "COM-L5", tajoOrigen: "COMUNEROS", sistema: "Comuneros", esquema: "L5",


            nombre: "L5 · Comuneros → El Ejemplo",


            origen: "Comuneros", destino: "El Ejemplo",


            tramos: ["COM-EJE-5"], bombas: ["L5-FONDO"]


        },





        /* ---- El Ejemplo: 3 líneas completas hacia Tajo 100 ---- */


        {


            id: "EJE-L1", tajoOrigen: "EJEMPLO", sistema: "El Ejemplo", esquema: "L1",


            nombre: "L1 · El Ejemplo → Tajo 100",


            origen: "El Ejemplo", destino: "Tajo 100",


            tramos: ["EJE-T100-1"], bombas: ["L1-FONDO"]


        },


        {


            id: "EJE-L2", tajoOrigen: "EJEMPLO", sistema: "El Ejemplo", esquema: "L2",


            nombre: "L2 · El Ejemplo → Tajo 100",


            origen: "El Ejemplo", destino: "Tajo 100",


            tramos: ["EJE-T100-2"], bombas: ["L2-FONDO"]


        },


        {


            id: "EJE-L3", tajoOrigen: "EJEMPLO", sistema: "El Ejemplo", esquema: "L3",


            nombre: "L3 · El Ejemplo → Tajo 100",


            origen: "El Ejemplo", destino: "Tajo 100",


            tramos: ["EJE-T100-3"], bombas: ["L3-FONDO"]


        },





        /* ---- Laguna Retención: 5 líneas completas hacia Tajo 100 ----


           Nacen en Retención y van a Tajo 100. Se asignan al tajo de ORIGEN,


           por eso no aparecen como líneas de Tajo 100. */


        {


            id: "RET-L1", tajoOrigen: "RETENCION", sistema: "Laguna Retención", esquema: "L1",


            nombre: "L1 · Laguna Retención → Tajo 100",


            origen: "Laguna Retención", destino: "Tajo 100",


            tramos: ["RET-T100-1"], bombas: ["L1-FONDO"]


        },


        {


            id: "RET-L2", tajoOrigen: "RETENCION", sistema: "Laguna Retención", esquema: "L2",


            nombre: "L2 · Laguna Retención → Tajo 100",


            origen: "Laguna Retención", destino: "Tajo 100",


            tramos: ["RET-T100-2"], bombas: ["L2-FONDO"]


        },


        {


            id: "RET-L3", tajoOrigen: "RETENCION", sistema: "Laguna Retención", esquema: "L3",


            nombre: "L3 · Laguna Retención → Tajo 100",


            origen: "Laguna Retención", destino: "Tajo 100",


            tramos: ["RET-T100-3"], bombas: ["L3-FONDO"]


        },


        {


            id: "RET-L4", tajoOrigen: "RETENCION", sistema: "Laguna Retención", esquema: "L4",


            nombre: "L4 · Laguna Retención → Tajo 100",


            origen: "Laguna Retención", destino: "Tajo 100",


            tramos: ["RET-T100-4"], bombas: ["L4-FONDO"]


        },


        {


            id: "RET-L5", tajoOrigen: "RETENCION", sistema: "Laguna Retención", esquema: "L5",


            nombre: "L5 · Laguna Retención → Tajo 100",


            origen: "Laguna Retención", destino: "Tajo 100",


            tramos: ["RET-T100-5"], bombas: ["L5-FONDO"]


        },


        /* ---------- ANNEX (KmlRutas6.1) ----------


           DOS lineas efectivas que comparten el tramo de salida a CRS y la


           bomba 185 (+120, Laguna Norte). Igual que EWP L5/L6: los ramales


           L1 y L2 convergen en Laguna Norte y siguen por una sola tuberia


           (ANNEX-CRS) impulsada por la 185. La bomba compartida se cuenta


           UNA vez en el total (el reporte usa un Set de codigos). */


        {


            id: "ANNEX-L1", tajoOrigen: "ANNEX", sistema: "Annex", esquema: "L1",


            nombre: "L1 · Annex → CRS",


            origen: "Annex -56", destino: "CRS",


            tramos: ["ANNEX-L1-T1", "ANNEX-L1-T2", "ANNEX-CRS"],


            tramosCompartidos: ["ANNEX-CRS"],


            bombas: ["215", "277", "185"]


        },


        {


            id: "ANNEX-L2", tajoOrigen: "ANNEX", sistema: "Annex", esquema: "L2",


            nombre: "L2 · Annex → CRS",


            origen: "Annex -56", destino: "CRS",


            tramos: ["ANNEX-L2-T1", "ANNEX-L2-T2", "ANNEX-CRS"],


            tramosCompartidos: ["ANNEX-CRS"],


            bombas: ["019", "342", "185"]


        },


        /* ---------- PATILLA (KmlRutas6.1) ----------


           L1: 291 P Norte -> Incendios Cuna Sur.


           L2: 197 P Sur (-60) -> N30 (bomba 330). */


        {


            id: "PATILLA-L1", tajoOrigen: "PATILLA", sistema: "Patilla", esquema: "L1",


            nombre: "L1 · Patilla Norte → Incendios Cuña Sur",


            origen: "Patilla Norte", destino: "Incendios Cuña Sur",


            tramos: ["PATILLA-L1"], bombas: ["291"]


        },


        {


            id: "PATILLA-L2", tajoOrigen: "PATILLA", sistema: "Patilla", esquema: "L2",


            nombre: "L2 · Patilla Sur → N30",


            origen: "Patilla Sur", destino: "N30",


            tramos: ["PATILLA-L2"], bombas: ["197"]


        }


    ],


    /* ---------- Reporte operativo de bombas ----------


       Clasificacion configurable de areas y meta de operatividad.





       `areas[].tajos` acepta los IDs de CONFIG.tajos Y los nombres escritos a


       mano en BomEstaciones.Tajo. La comparacion es sin acentos, sin


       mayusculas y sin separadores, asi que "TAJO-831", "Tajo 831" y


       "tajo831" caen en la misma area (ver `normalizarClaveArea`).





       Un tajo que no este en ninguna lista NO se inventa: se agrupa bajo


       "Por clasificar". Para moverlo, se agrega su alias aqui. */


    reporte: {


        titulo: "Reporte operativo de líneas de bombeo",


        tituloLineas: "Reporte operativo de líneas de bombeo",


        /* ---------- Curvas de secado DENTRO del reporte ejecutivo ----------


           Lista CERRADA de tajos cuya curva se muestra en la seccion final.


           Se identifican por `claveTajo` (MAYUSCULAS con guion), la MISMA


           convencion de la lista BomCurvasSecado, no por la etiqueta visible.





           Esta restriccion aplica SOLO al reporte ejecutivo: el mapa y la


           ficha del tajo siguen mostrando todo sumidero configurado en


           `curvasSecado.sumideros`. */


        curvasSecado: {


            tajos: ["TABACO", "EWP", "LA-PUENTE"]


        },


        /* Tajos que el reporte considera. Es una LISTA BLANCA: lo que no esté


           aquí no aparece en tarjetas, tablas, tendencia ni exportaciones.





           Regla: el reporte refleja SOLO lo que se ve en el mapa operativo


           (`App.puenteReporte().stations`). Las estaciones que existen en


           `BomMapaEstaciones` pero no están en el mapa NO se incorporan al


           informe, aunque la lista tenga su código de línea. */


        tajosHabilitados: [


            "EWP", "TABACO", "EMBALSE 140", "CRS", "LA-PUENTE",


            "RETENCION", "COMUNEROS", "EJEMPLO", "ANNEX", "PATILLA"


        ],


        /* Meta del indicador de uso, en porcentaje. */


        metaOperatividad: 90,


        /* La operatividad cuenta SOLO las bombas en estado operativo. */


        estadoOperativo: "operativo",


        /* Cortes de tendencia que se muestran en la grafica. */


        tendenciaCortes: 7,


        /* Lista donde se persisten los cortes diarios para construir la


           tendencia. Si no existe o falla, la grafica se alimenta solo del


           historico disponible y se explica la limitacion. */


        listaCortes: "BomReporteCortes",


        guardarCortes: true,


        areas: [


            {


                id: "NORTE",


                nombre: "Norte",


                tajos: [


                    "EWP", "Laguna Retención", "Laguna Retencion", "RETENCION",


                    "CRS", "Tabaco", "TABACO",


                    "Tabaco-Diésel", "Tabaco-Diesel", "La Puente", "LA-PUENTE",


                    "Annex", "ANNEX", "Laguna Norte",


                    "Embalse 140", "EMBALSE 140", "EMBALSE140"


                ]


            },


            {


                id: "SUR",


                nombre: "Sur",


                tajos: [


                    "Patilla", "PATILLA", "El Ejemplo", "EJEMPLO",


                    "Comuneros", "COMUNEROS", "Tajo 831", "TAJO-831",


                    "Tajo 100", "TAJO-100", "Oreganal", "OREGANAL"


                ]


            }


        ],


        areaSinClasificar: "Por clasificar"


    },





    /* ---------- Disponibilidad por topología ----------


       Fórmulas (metodología del indicador, con D entre 0 y 1):





         SERIE     Ds_bruto = Σ D_i − (k − 1)


                   k = etapas en serie, contando los bloques equivalentes ya


                   calculados como UNA etapa. Si Ds_bruto < 0 se muestra 0 %


                   conservando el bruto (ver `disponibilidadSerie`).





         PARALELO  D_pa = Σ (D_i × V_i) / V_sis


                   V_i   = aporte/capacidad de referencia de cada entrada.


                   V_sis = referencia del conjunto. Debe ser > 0 y NO se


                           sustituye por Σ V_i salvo que así esté configurado.





       PARA QUÉ SIRVE CADA DATO (no confundirlos):


         · D_i  → disponibilidad DIARIA, sale de las HORAS del reporte:


                  (operativas + standby) / (operativas + standby + down).


         · V_i  → CAPACIDAD/aporte de referencia: solo PESA, no mide.


         · estado actual → solo COLORES y alertas. Nunca se convierte en 0 %


                  ni en 100 % de disponibilidad.





       Los pesos son config y llevan fuente. El 50/50 de EWP no se aplica a


       ningún otro conjunto: cada bloque declara los suyos. */


    disponibilidad: {


        /* Bloques en paralelo. Cada uno es UNA etapa de la cadena en serie. */


        bloques: {


            "EWP-L5L6-FONDO": {


                nombre: "Alimentación de fondo L5/L6",


                sistema: "EWP",


                /* V_sis: referencia del conjunto. 1 = «la capacidad prevista


                   de alimentación». Con pesos 0.5 + 0.5 suman exactamente 1. */


                referenciaCapacidad: 1,


                unidades: "aporte relativo a la capacidad prevista (0–1)",


                fuente: "[CONFIRMADO POR EL USUARIO] Cada bomba del fondo aporta la mitad de la capacidad prevista de alimentación",


                entradas: [


                    { posicion: "L5-FONDO", peso: 0.5 },


                    { posicion: "L6-FONDO", peso: 0.5 }


                ]


            }


        },





        /* Topología por conjunto o recorrido. `etapas` se evalúa de izquierda


           a derecha como una cadena EN SERIE; cada etapa es una bomba o un


           bloque en paralelo ya resuelto. */


        topologias: {


            "EWP-L5L6": {


                sistema: "EWP",


                etapas: [


                    { tipo: "paralelo", bloque: "EWP-L5L6-FONDO" },


                    { tipo: "bomba", posicion: "L5/L6-20" },


                    { tipo: "bomba", posicion: "L5/L6+40" }


                ]


            }


        }


    },





    /* ---------- Histórico de operación por bomba ----------


       Lista: CONFIG.sharePoint.lists.registrosForm (fuente ÚNICA desde v12.88)


       Columnas: ID_ENVIO | ID_REGISTRO | FECHA_CAPTUTA | BOMBA | TAJO |


                 HORAS_OPERACION | HORAS_STANDBY | COD_STANDBY |


                 HORAS_DOWN | COD_DOWN | ESTADO | OBSERVACIONES | CEDULA


                 (ESTACION solo trae dato en las 375 filas históricas)


       Se usa para el acumulado por bomba y la trazabilidad de equipos.





       OJO: desde 2026-11-20 el formulario reporta BOMBA, no ESTACIÓN. La


       estación se deriva de la bomba solo para las filas antiguas. */


    historico: {


        /* Periodo por defecto del acumulado, en dias hacia atras. */


        dias: 118,


        /* Si el total de horas de una fila no suma 24, se marca la fila como


           inconsistente en la ficha en vez de "corregirla" en silencio. */


        horasDia: 24,


        /* Vigencia del estado reportado en el historico, en horas. Un reporte


           mas viejo NO se pinta como estado actual: se marca como caducado. */


        horasVigencia: 48,


        /* Obsoleto desde v12.88. Se conserva en el objeto por compatibilidad de


           forma, pero el código ya NO lo usa: hay una sola lista de histórico,


           así que no hay frontera que aplicar. */


        corteListaNueva: "2026-11-01",


        /* Significado de los codigos de standby y down. Se documenta UNA vez


           aqui en vez de escribirlo en cada fila: asi los registros historicos


           (que ya tienen el codigo) y los nuevos muestran la misma etiqueta.





           FUENTE: tabla "Códigos ST" del reporte operativo (columna CÓDIGO ST /


           Descripción código ST). Los mismos codigos se usan para Standby y


           para Down, por eso hay UNA sola tabla y no dos: mantener copias


           separadas fue lo que dejo media tabla en "[POR DEFINIR]". */


        /* Catálogo de motivos — RESPALDO DE LECTURA.


           FUENTE OFICIAL desde v15.70: la lista `BomCod` de SharePoint. Esta


           tabla solo se usa mientras el catálogo todavía no ha llegado (primer


           arranque sin red), para que un registro histórico siga mostrando su


           descripción en vez de un número suelto.





           Origen: «Estados operacionales y códigos de reporte — Definiciones


           del Gobierno del TUM (PRO-TE-059, v.5, p. 3)».





           REGLA: los códigos son TEXTO. Se conservan los ceros iniciales


           (`029`, `004`) porque forman parte del código, no del formato.





           Los códigos de OPERATIVA (8001) y FUERA DE OPERACIÓN (9001, 9002)


           del documento NO entran aquí: la lista `BomCod` solo clasifica


           motivos para los estados que los exigen (Down y Standby), y


           «Operativo» no lleva motivo. Se dejan fuera para no invertar una


           clasificación que el esquema de la lista no contempla. */


        codigosMotivo: {


            /* ---- DOWN · 11 códigos ---- */


            "6101": "Falla eléctrica · disparo MCC / sin energía interna",


            "6102": "Salida CORELCA",


            "6103": "Falla de bomba · rodamiento / impulsor",


            "6034": "Válvula averiada · cheque / reguladora",


            "941": "Obstrucción · lodos en succión",


            "2030": "Baja presión · descarga insuficiente",


            "6105": "Falla motor diésel · no arranca",


            "6106": "Instrumentación · sensor averiado",


            "903": "Equipo inundado · motor / bomba",


            "004": "Mantenimiento programado · PM / SEIS",


            "6109": "Espera de recursos · repuesto / personal",


            /* FUGA EN TUBERÍA · el cliente confirmó que es DOWN, no Standby.


               Se conserva el código y la descripción; solo cambia a qué estado


               pertenece. Los registros históricos que ya lo usaban como Standby


               NO se reclasifican: su estado quedó escrito y se respeta. */


            "7011": "Fuga en tubería · restricción externa",


            /* ---- STAND BY · 14 códigos ---- */


            "029": "Grúas · espera de izaje de bomba",


            "033": "Sin combustible · espera de ACPM",


            "037": "Traslado de equipos · reubicar bomba",


            "039": "Cama-bajas · espera de transporte",


            "2029": "Bajo nivel de agua · nivel mínimo",


            "7002": "Tormenta eléctrica · parada por alerta",


            "7003": "Sin operador · espera de relevo",


            "7004": "Conexión por Producción · nueva línea",


            "7006": "Sin agua en sumidero · sumidero seco",


            "7007": "Movimiento de tubería · reubicación",


            "7008": "Stand by general · línea de reserva",


            "7009": "Lluvia · acceso restringido",


            "7010": "Embalse lleno · sin capacidad",


            "7012": "Descarga no disponible · canal cerrado"


        },


        /* Clasificación por estado del respaldo anterior. Es la ÚNICA


           diferencia con la lista `BomCod`: allí la columna `Tipo` de cada fila


           dice a qué estado pertenece el código; aquí, al no haber filas, se


           declara aparte. Mantenerlo separado evita duplicar descripciones y


           deja intacto el mapa `codigosMotivo` que usan los registros


           históricos.





           REGLA: solo se listan los códigos que el documento PRO-TE-059 v.5


           asigna a cada estado. Un código que sirviera a los dos iría en


           `ambos`, no repetido en las dos listas. */


        codigosPorTipo: {


            down: ["6101", "6102", "6103", "6034", "941", "2030",


                   "6105", "6106", "903", "004", "6109", "7011"],


            standby: ["029", "033", "037", "039", "2029", "7002", "7003",


                      "7004", "7006", "7007", "7008", "7009", "7010",


                      "7012"],


            ambos: []


        },


        /* Etiqueta cuando el codigo llega vacio o no existe en la tabla.


           Un codigo desconocido NO se deja en blanco: se marca como no


           catalogado para que se vea que falta, en vez de parecer un dato


           perdido. */


        codigoSinCatalogo: "Código no catalogado",


        codigoSinValor: "Sin código",


        /* Se conservan por compatibilidad de forma con lecturas antiguas.


           Ya NO se consultan: la resolucion usa `codigosMotivo`. */


        codigosStandby: {},


        codigosDown: {}


    },





    /* ---------- Histórico de disponibilidad (gráfica por estación) ---------- */


    historial: {


        semanas: 13,                 // ~3 meses


        granularidad: "semanal",


        // Serie de demostración cuando no hay SharePoint: determinista por estación.


        usarDemoSiNoHaySharePoint: true,


        archivoDemo: "js/historial-data.js"


    },





    /* ---------- Reporte Base Monitoreo (`Registro-Diario.aspx?modo=matriz`) ----------


       Desde el 01/12/2026 la operación se captura en turnos de 12 h con hora


       real, así que el Reporte Base Monitoreo ignora todo lo anterior a esa fecha.





       MOTIVO: el histórico previo se cargó en BLOQUE desde un consolidado el


       24/11/2026. Sus filas tienen `Created` = fecha de la importación, no la


       del turno, y sus días operativos van del 06/11 al 23/11. Mezclarlos con


       la captura nueva haría que un corte histórico de noviembre apareciera


       lleno de datos que nunca se capturaron en ese momento.





       ALCANCE: SOLO el Reporte Base Monitoreo (matriz + historial). El mapa


       (`Bombeo.aspx`), las fichas, los indicadores y el resto de vistas


       conservan la historia completa: ahí el consolidado sí es válido.





       Con `""` el corte se desactiva y el panel vuelve a ver todo. */


    registroDiario: {


        panelHistoricoDesde: "2026-12-01"


    },





    /* ---------- Mapa técnico local ---------- */


    mapa: {


        crs: "EPSG3857",


        /* Centro de la vista operativa: coordenada FIJADA POR EL USUARIO.


           Es el punto donde debe abrirse el mapa y al que vuelve el botón de


           ubicación (⌖). Formato: [latitud, longitud] en WGS84. */


        center: [11.10076, -72.61238],


        zoom: 13,


        /* Zoom de la vista inicial: 13 => la barra de escala marca ~1 km,


           que es la escala de referencia pedida para ver la operación. */


        zoomInicial: 13,


        /* "fit" = abre siempre en CONFIG.mapa.center con zoomInicial.


           "vista" = respeta el último centro/zoom que dejó el usuario. */


        recordarVista: "fit",


        /* Escala de referencia al seleccionar un tajo (clic en su marcador) o


           un filtro lateral: el mapa vuela con el zoom necesario para que la


           barra de escala marque ~100 m. Es la escala de trabajo para ver con


           precision las estaciones y las tuberias de un tajo. */


        /* Escala de trabajo del mapa: 100 m. Es la MISMA escala que se aplica


           al pulsar un tajo o una bomba y al usar los filtros laterales: una


           sola referencia de zoom en toda la vista. */


        zoomEscalaMetros: 100,


        /* Duración del vuelo (segundos) al cambiar de tajo, de bomba o de


           filtro. Antes era 0,9 s y el salto entre tajos alejados mareaba:


           el mapa cruzaba media mina en menos de un segundo. 1,8 s deja ver


           el desplazamiento y ubica al usuario, sin sentirse lento. */


        duracionVuelo: 1.8,





        /* ---------- ENCUADRE DEL FILTRO DE ESTADO ----------


           Los DOS filtros laterales tienen comportamientos DISTINTOS a


           propósito, porque hacen cosas distintas:





             TAJO   -> solo navega, no oculta. Escala fija de 100 m


                       (`zoomEscalaMetros`). No se toca.


             ESTADO -> oculta y además ENCUADRA lo que coincide. El zoom lo


                       decide el tamaño del conjunto filtrado, con un techo.





           Por qué el filtro de estado no usa la escala fija: si se aplicaran


           100 m a «Operativo» (bombas repartidas por toda la mina), el mapa


           se quedaría mirando una esquina y la mayoría de lo filtrado caería


           fuera de pantalla. Aquí el objetivo es justo el contrario: que lo


           filtrado llene la vista.





           OJO: esto NO contradice la regla de no usar `flyToBounds` para


           decidir el zoom de un TAJO ni de una BOMBA. Ahí el conjunto es un


           punto o un polígono y el encuadre automático desacertaba. Aquí el


           conjunto ES el criterio.





           modo:


             "encuadrar" -> el zoom lo decide el conjunto (vigente).


             "escala"    -> vuelve al comportamiento anterior, con la escala


                            fija de 100 m. Sirve para revertir sin tocar más


                            código.


           paddingPx:  relleno alrededor del conjunto, en píxeles.


           zoomMax:    TECHO de acercamiento. Evita que una sola bomba o una


                       línea corta se amplíen hasta que el satélite se pixele.


           escalaMaxMetros: PISO de alejamiento, expresado como ESCALA y no como


                       zoom. El encuadre nunca deja la barra por encima de este


                       valor: con 1000, el filtro jamás se aleja más de 1 km.


                       Sin esto, «Operativo» (bombas repartidas por toda la


                       mina) se alejaba hasta 3 km y lo filtrado se perdía de


                       vista. Se expresa en metros para que el ajuste se lea


                       igual que la barra de escala del mapa.


           duracion:   vuelo algo más corto que el de tajo: el encuadre puede


                       ser un salto grande y 1,8 s se siente largo. */


        filtroEstado: {


            modo: "encuadrar",


            paddingPx: 48,


            zoomMax: 17,


            escalaMaxMetros: 1000,


            duracion: 1.4,





            /* ---------- CENTRO COMPARTIDO ----------


               Centro ÚNICO para los estados de operación, para poder comparar


               filtros sin que la vista salte de un extremo de la mina al otro.





               El valor es el centro del rectángulo de «En proceso». Se eligió


               ese porque es el conjunto más repartido (11 bombas de EWP, Tabaco,


               CRS y La Puente) y por tanto el que mejor representa la


               distribución real.





               `soloEstados` deja fuera a Down a propósito: sus 3 bombas están


               concentradas en Tabaco y llevarlo al centro general lo dejaría


               descentrado y con menos zoom del necesario. Down conserva su


               propio encuadre, que es ajustado y local.





               `spanMinMetros` es la regla que hace convivir las dos cosas: el


               centro compartido se aplica SOLO cuando el conjunto filtrado es


               DISPERSO (su diagonal supera esta distancia). Si el conjunto es


               localizado —un solo tramo en standby, o las 3 bombas Down de


               Tabaco— se centra en él mismo, igual que hace Down. Así un tramo


               suelto se ve de cerca en lugar de quedar perdido en la vista


               general.





               Para volver al centro por conjunto, basta con poner


               `centroCompartido: null`. */


            centroCompartido: {


                lat: 11.08829,


                lng: -72.6265,


                soloEstados: ["operativo", "standby", "en proceso"],


                spanMinMetros: 3000


            }


        },


        minZoom: 9,


        maxZoom: 18,


        bounds: [[10.86, -72.92], [11.24, -72.42]],


        permitirTilesExternos: true,


        plano: "data/plano-mina-georreferenciado.png",


        planoBounds: [[10.86, -72.92], [11.24, -72.42]],


        geojson: "data/mapa-bombeo-ejemplo.geojson",


        baseLayers: {


            satelite: {


                enabled: true,


                url: "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",


                attribution: "Tiles © Esri"


            },


            calles: {


                enabled: true,


                url: "https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png",


                attribution: "© OpenStreetMap contributors"


            },


            planoLocal: { enabled: false }


        },


        /* Atribución de los proveedores de tiles. Por licencia (Esri / ODbL de OSM)


           el crédito no puede desaparecer: se oculta del mapa y queda en el


           botón de información (ⓘ) de los controles. */


        atribucion: {


            visibleEnMapa: false,


            texto: "Tiles © Esri — World Imagery · © OpenStreetMap contributors (ODbL)",


            urlEsri: "https://www.esri.com/en-us/legal/terms/full-master-agreement",


            urlOsm: "https://www.openstreetmap.org/copyright"


        },


        lod: {


            tajos: 0,


            /* El marcador del booster de demostración NO es un tajo de


               operación: se dibuja solo desde la escala de 500 m en


               adelante. En la vista general (1 km) y por debajo no aparece.





               MEDICIÓN REAL en el mapa (Cerrejón, 11° N), con la barra de


               escala de Leaflet:


                 zoom 13 -> 1 km


                 zoom 14 -> 500 m   <-- aquí debe aparecer


                 zoom 15 -> 300 m


                 zoom 16 -> 200 m


               Por eso el umbral es 14 y no 15: con 15 el marcador nacía a


               300 m y seguía invisible a los 500 m pedidos. */


            booster: 14,


            lineas: 13,


            estaciones: 14,


            niveles: 14,


            etiquetasEstacion: 15,


            /* Zoom desde el que los grupos paralelos se despliegan (A/B + ramales);


               por debajo se muestra el grupo compacto con "2" hasta que se abre. */


            paralelo: 16


        },


        /* Escalado continuo con el zoom:


           tamaño = clamp(minPx, maxPx, base * 2^((zoom - zoomRef) * k))





           factorMin/factorMax APRETADOS (0.9 - 1.3): la tuberia conserva


           su grosor al alejar el zoom. Con 0.6 anterior, en un tramo largo


           como Tabaco -> Embalse 140 (4 km) la linea se veia "flaca" y casi


           se perdia frente al trazado del plano. */


        escala: {


            zoomRef: 14,


            k: 0.4,


            factorMin: 0.9,


            factorMax: 1.3,


            minPx: 2,


            maxPx: 14


        },


        /* Niveles (bancos) concéntricos aproximados por tajo.


           Si niveles.geojson tiene ruta, se cargan curvas reales por GeoJSON.





           centros: centro EXPLCITO de los anillos de un tajo, por id.


           Sirve cuando los anillos deben quedar sobre un punto distinto al


           del marcador del tajo (p. ej. el marcador lo entrega SharePoint y


           los anillos ilustrativos deben ceñirse a una coordenada fijada).


           Solo afecta a los AROS: no mueve el punto, ni el zoom, ni el filtro. */


        niveles: {


            cantidad: 4,


            geojson: "",


            centros: {


                TABACO: { lat: 11.12392, lng: -72.57488 }


            }


        },


        /* Orden de desempate para las etiquetas de tajo (los tajos con peor


           estado se priorizan por encima de esta lista). */


        prioridadTajos: ["PATILLA", "EWP", "OREGANAL", "TAJO-100", "TAJO-831", "COMUNEROS", "ANNEX", "TABACO", "LA-PUENTE"],


        capas: {


            tajos: true,


            bancos: true,


            vias: true,


            botaderos: true,


            sumideros: true,


            estaciones: true,


            lineas: true


        }


    },





    /* ---------- Geometria de tuberias (archivo GeoJSON) ----------


       Las tuberias vienen de UN archivo, no de una lista: una linea del


       CAD puede ocupar ~100.000 caracteres y SharePoint limita cada celda


       de texto multilinea a 63.999.





       El archivo se guarda en la biblioteca de la intranet (SiteAssets) y


       se lee por URL. Para actualizar el trazado: se sube el GeoJSON


       nuevo al mismo sitio y la app lo toma en la siguiente carga.





       geometria.tubo: ruta del GeoJSON de tuberias.


       geometria.capas: como se traduce cada capa del CAD a un tajo.


       geometria.tajosSinAsignar: tajo por defecto cuando la capa no


       esta en el mapa (mejor [POR DEFINIR] que inventar). */


    geometria: {


        tubo: "data/Tuberia.geojson",


        /* Estetica del trazado de referencia (plano de fondo del mapa).


           Crema punteada: sobre imagen satelital un trazo claro solido


           tapa el terreno y un punteado claro se pierde; por eso se


           acompaña de un halo oscuro que lo separa del fondo. */


        estilo: {


            color: "#F2E8D5",


            colorEstacion: "#F2E8D5",


            halo: "#0A2233",


            dashArray: "10 8",


            weight: 2.6


        },


        /* Separacion lateral entre la linea operativa de SharePoint y el


           trazado del plano CAD. Ambas son la MISMA tuberia: sin esta


           separacion el punteado crema queda tapado por la linea solida y


           el flujo animado. Se define en PIXELES DE PANTALLA para que se


           vea igual en todos los zooms (7 px ~ 7 px a cualquier escala). */


        offsetOperativoPx: 7,


        /* RED PRINCIPAL DE BOMBEO (la unica con linea de flujo animada).


           Corresponde a la secuencia definida por el usuario en el KML:


             La Puente  -> Embalse 140


             Tabaco     -> Embalse 140


             Embalse 140 -> CRS


             CRS        -> Retencion


             EWP        -> Retencion


             Retencion  -> Tajo 100


           Se define por TAJO (columna Tajo de BomLineas) para que sea


           configurable desde SharePoint sin tocar codigo.


           En los tajos que NO estan en esta lista NO se dibuja linea


           operativa: solo el trazado del plano (KMZ) punteado. */


        /* Tajos cuya red de bombeo se dibuja con pistas paralelas y flujo.


           Los tramos que NO están aquí solo muestran el trazado de referencia


           del plano (punteado), sin tubería operativa.


           KML 2.0: se añaden COMUNEROS y EJEMPLO para que los tramos


           Comuneros->El Ejemplo (5 pistas) y El Ejemplo->Tajo 100 (3 pistas)


           se pinten como tuberías reales. */


        tajosConFlujo: ["TABACO", "LA-PUENTE", "EMBALSE-140", "CRS", "RETENCION", "EWP", "TAJO-100", "COMUNEROS", "EJEMPLO", "ANNEX", "PATILLA"],


        /* TAJOS QUE NO SE DIBUJAN EN EL MAPA.


           El usuario pidio no pintar Comuneros, Patilla, Annex ni Tajo 831:


           sus datos siguen en SharePoint, pero no se trazan ni se dibujan


           hasta que entregue el KMZ de esas zonas. */


        /* Tajos que NO se trazan con geometria del plano CAD (solo se dibuja


           su punto). Ya NO incluye COMUNEROS ni TAJO-100: con el KML 2.0 se


           incorporaron las rutas Comuneros->El Ejemplo->Tajo 100.


           TAMPOCO incluye ya ANNEX ni PATILLA: con KmlRutas6.1 se


           incorporaron sus lineas y bombas al mapa operativo. */


        tajosOcultos: ["TAJO-831", "OREGANAL"],


        /* TORRES DE LLENADO.


           Sus líneas (prefijo TORRE- en el id de BomLineas) y sus indicadores


           (TipoEstacion = ind, que no tienen código de línea) NO forman parte


           de la red principal: solo se dibujan al elegir la categoría


           «Torres de llenado» del mapa. Los indicadores se declaran aquí


           porque su Title es el nombre de la torre, no un código de bomba. */


        torresLlenado: {


            indicadores: ["TORRE ALEJA", "T. OLIMPO", "TURPIAL 1"]


        },


        /* Rutas exactas del KML del usuario (DocExt/KmlRutas.kmz).


           Cada ruta trae el trazado real de cada tramo de la red principal.


           Se usa para pintar la red con la geometria del KML en vez del


           KMZ viejo (Tuberia.geojson). */


        rutasKml: "data/KmlRutas.geojson",


        /* Nombre de la ruta en el KML -> tajo al que pertenece.


           OJO: se respetan los nombres TAL CUAL vienen en el KML, incluidos


           los typos "Emabalse140" y "Emablse140", porque son los que trae el


           archivo del usuario. */


        rutasKmlTajos: {


            "LaPuente-Embalse140":  "LA-PUENTE",


            "LAPUENTE-REAL":        "LA-PUENTE",


            /* Tramos de La Puente del KMZ 6.0 (geometría en BomLineas). */


            "L1 - LA PUENTE - SUMIDERO": "LA-PUENTE",


            "L1 - LA PUENTE (-90)":      "LA-PUENTE",


            "L1 - LA PUENTE (+20)":      "LA-PUENTE",


            "L2 - LA PUENTE - SUMIDERO": "LA-PUENTE",


            "L2 - LA PUENTE (-90)":      "LA-PUENTE",


            "L2 - LA PUENTE (+20)":      "LA-PUENTE",


            "Tabaco-Emabalse140":   "TABACO",


            "Emablse140-CRS":       "EMBALSE-140",


            "CRS-Retencion":        "CRS",


            "EWP-Retencion":        "EWP",


            "EWP-A-CRS":            "EWP",


            "EWP-L1":               "EWP",


            "EWP-L2":               "EWP",


            "EWP-L3":               "EWP",


            "EWP-L4":               "EWP",


            "EWP-L5":               "EWP",


            "EWP-L6":               "EWP",


            "EWP-L5-L6-COM-1":      "EWP",


            "EWP-L5-L6-COM-2":      "EWP",


            "Retencion-Tajo100":    "RETENCION",


            /* Rutas nuevas del KML 2.0: Comuneros -> El Ejemplo -> Tajo 100. */


            "Comuneros-ElEjemplo":  "COMUNEROS",


            "ELEjemplo-Tajo100":    "EJEMPLO"


        },


        /* ---------- CORREDORES DE BOMBEO ----------


           Cada corredor es UN trazo guia (la ruta del KML) por el que pasan


           2 o 3 tuberias paralelas, una por bomba. Las pistas NO se guardan


           con geometria propia: se DERIVAN del trazo guia aplicando un


           desplazamiento perpendicular, para que queden aledanas al


           punteado y nunca se monten una encima de otra.





           ruta    : nombre EXACTO del placemark del KML (trazo guia)


           lineas  : las pistas de BomLineas, en orden. El indice define el


                     multiplicador de offset: con 3 pistas -> -1, 0, +1;


                     con 2 pistas -> -0.5, +0.5.


           sentido : "fin-inicio" si el agua corre del ultimo vertice al


                     primero (el KML de Tabaco y La Puente vienen al reves).


           origen  : en que extremo esta la bomba que empuja el caudal.


                     "inicio" o "fin". El flujo se dibuja desde ahi.


           modo    : OPCIONAL.


                     - "pistas" (por defecto): la geometria de la linea se


                       DERIVA del trazo guia del KML desplazandola en


                       paralelo. Sirve cuando varias tuberias comparten el


                       mismo corredor (p. ej. 3 pistas Tabaco -> Embalse 140).


                     - "tramos": cada linea trae su PROPIA geometria en


                       BomLineas y se dibuja tal cual, sin derivar nada.


                       Es el caso de los tajos donde cada bomba cubre su


                       propio tramo: si una bomba cae, solo se afecta el


                       tramo hacia donde bombea, no el resto de la linea.


           grupos  : OPCIONAL. Agrupa pistas en LINEAS FISICAS reales.


                     Formato: [{ nombre, lineas:[...] }, ...]


                     Sirve cuando varias pistas son en realidad tramos de la


                     MISMA tuberia (varias bombas en serie sobre una linea).


                     El mapa SIGUE dibujando una pista por bomba -para que al


                     caer una bombasolo se pinte rojo su tramo-, pero los


                     CONTADORES suman por grupo, no por pista.


                     Si un corredor no lo declara, la regla es


                     1 pista = 1 linea (caso de los otros 7 corredores). */


        /* ---------- RECORRIDOS CONFIRMADOS POR EL USUARIO ----------





           TRADUCCIÓN DE LOS ESQUEMAS A LOS IDENTIFICADORES EXISTENTES





           Los esquemas de ingeniería rotulan las bombas «Bom1», «Bom2»...,


           pero esas etiquetas son LOCALES DE CADA ESQUEMA: el «Bom1» de


           Tabaco no es el «Bom1» de CRS. No son identificadores del sistema


           y por eso NO se usan como código de equipo.





           La equivalencia se resuelve con la asociación que YA EXISTE en


           BomEstaciones: cada bomba es una fila con su `LineaId`. El código


           real es el `Title` de esa fila. No se renombra ningún activo ni se


           asigna un código por semejanza numérica.





           Los nombres de origen y destino son los confirmados por el usuario


           y NO se deducen del nombre de la línea: «Origen» en BomLineas es


           la fuente de la geometría (p. ej. «Plano CAD (KMZ)»), no el punto


           de captación.





           CAMPOS


             sistema  : agrupación del esquema (Tabaco, La Puente, ...).


             esquema  : nombre de la línea en el esquema (L1, L2, ...).


             lineas   : identificadores de BomLineas que forman el recorrido,


                        en orden de flujo.


             origen   : punto de captación, tal como lo confirma el usuario.


             destino  : punto de descarga.


             bombas   : [{ linea, codigo, papel? }] en orden de flujo.


                        `codigo` es el Title REAL de BomEstaciones.


             serie    : { si: true|false, bombas: n } — relación hidráulica


                        documentada. Solo las líneas de Tabaco llevan 3


                        bombas en serie (una por nivel); el resto lleva una.


             tramos   : OPCIONAL. Si el recorrido está dibujado como varios


                        segmentos, aquí se declaran los tramos con sus


                        extremos, para que el detalle del tramo muestre


                        B1→B2, B2→B3 o B3→Embalse 140 sin perder de vista


                        el recorrido completo al que pertenece.





           ALCANCE


             Solo se modelan los 15 recorridos de los esquemas adjuntos. Las


             demás líneas del mapa (OREGANAL, PATILLA, COMUNEROS, RET-T100,


             EJE-T100, ANNEX y los tramos sueltos LIN-xx) conservan su


             configuración: no se tocan porque no vienen en los esquemas. */


        /* ---------- PRESENTACIÓN DE LA MATRIZ DE MONITOREO ----------


           Cómo se agrupan las bombas en filas por nivel. Es SOLO presentación:


           no cambia la topología, ni las coordenadas, ni los cálculos.





           `nivelSumidero`: tajos donde una bomba SIN nivel numérico está en el


           sumidero. Se declara EXPLÍCITAMENTE por tajo —nunca de forma


           global— para no convertir en «Sumidero» cualquier dato faltante de


           otro tajo, ni inventar una cota. Solo aplica cuando el tajo aparece


           en esta lista; el resto conserva «Nivel no configurado». */


        matrizMonitoreo: {


            /* ---------- CLASIFICACIÓN SUMIDERO / EMBALSE (Base Monitoreo) ----------


               Regla de prioridad al pintar la etiqueta de nivel de una bomba:


                 1. Un nivel ESPECÍFICO ("-20", "+40 N", "-180 N", ...) se


                    conserva EXACTAMENTE.


                 2. Sin nivel específico (vacío, genérico Fondo/Embalse/Sumidero


                    o placeholder [POR DEFINIR]) se muestra la clasificación del


                    TAJO que aparece en estos dos grupos.


                 3. Si el tajo no está en la clasificación, no se toca nada.





               Se compara con `normalizarClaveTajo`, que ya resuelve los alias


               del proyecto (LA-PUENTE/LA PUENTE, RETENCION/LAGUNA RETENCION,


               EMBALSE 140/E-140). Se usan los identificadores REALES de los


               tajos, no las etiquetas visibles.





               Es SOLO presentación: no crea tajos, no agrega posiciones ni


               líneas, no toca BomEstaciones ni la topología. */


            clasificacion: {


                etiquetaSumidero: "Sumidero",


                etiquetaEmbalse: "Embalse",


                sumideros: [


                    "EWP", "TABACO", "LA-PUENTE", "ANNEX", "PATILLA NORTE",


                    "PATILLA SUR", "COMUNEROS", "TAJO 100", "831", "OREGANAL"


                ],


                embalses: [


                    "LAGUNA NORTE", "EMBALSE 140", "CRS", "RETENCION",


                    "CATAR", "EL KB"


                ]


            },


            /* Etiqueta de la fila cuando la bomba no tiene nivel numérico.


               Se conserva la configuración anterior para los tajos FUERA de


               la clasificación: los listados aquí reciben «Fondo»; el resto,


               «Nivel no configurado». */


            nivelSumidero: {


                "CRS": "Fondo",


                "Embalse 140": "Fondo"


            },


            /* Orden de las filas cuando el nivel es texto libre. `Fondo` va


               primero porque es el punto más bajo del bombeo. Los niveles


               numéricos se ordenan solos por su valor. */


            etiquetaSinBomba: "—",





            /* ---------- REDISEÑO DE LA MATRIZ (v17.53) ----------


               SOLO presentación: no altera datos, identidades ni topología.





               `tajosAgrupados`: UNA tarjeta visual por grupo. Patilla Norte y


               Patilla Sur siguen siendo dos vistas INDEPENDIENTES (su filtro,


               permisos, líneas y persistencia SHAREPOINT bajo PATILLA no


               cambian); aquí solo se dibujan juntas en una tarjeta «Patilla»


               con una fila por vista.





               `tajosDestacados`: tajos que ocupan fila completa (EWP) en los


               layouts que lo piden. */


            tajosAgrupados: [


                { titulo: "Patilla",


                  miembros: ["PATILLA NORTE", "PATILLA SUR"] }


            ],


            /* Orden visual de las filas de la grilla (claves = tajo o grupo).


               El cálculo de columnas se adapta al ancho real, por eso aquí


               solo se fija la preferencia de fila; si no cabe, se reorganiza. */


            distribucion: {


                /* Filas del layout de escritorio / tablet horizontal. */


                horizontal: [


                    ["ANNEX", "LA-PUENTE", "TABACO"],


                    ["CRS", "EMBALSE 140"],


                    ["PATILLA", "EWP"]


                ],


                /* Filas del layout vertical (tablet) y móvil. */


                vertical: [


                    ["ANNEX", "LA-PUENTE"],


                    ["TABACO", "PATILLA"],


                    ["CRS", "EMBALSE 140"],


                    ["EWP"]


                ]


            },


            /* Anchos relativos por fila (fracciones del ancho disponible).


               El índice de cada arreglo se corresponde con la fila. */


            proporciones: {


                horizontal: [


                    [1, 1, 1],


                    [55, 45],


                    [1, 2]


                ]


            }


        },





        recorridos: [


            /* ================= TABACO =================


               3 tuberías físicas. Cada una arranca en el sumidero de


               Tabaco B1 (nivel −180 N) y sube por los tres niveles hasta


               el Embalse 140. El esquema numera 1..9 las bombas de forma


               LOCAL; la tubería es el número de LIN-<n>-B<m> y el nivel es


               el sufijo B<m>. Por eso el orden de flujo de una tubería es


               B1 → B2 → B3, no 1 → 2 → 3. */


            {


                sistema: "Tabaco",


                esquema: "L1",


                lineas: ["LIN-1-B1", "LIN-1-B2", "LIN-1-B3"],


                origen: "Sumidero Tabaco B1, nivel −180 N",


                destino: "Embalse 140",


                /* Reparto confirmado por el cliente con su diagrama de campo:


                   L1 = 304 / 286 / 299 en el orden B1 -> B2 -> B3. El nombre


                   de la linea NO mueve bombas: si algun dia se reasigna un


                   nombre, hay que cambiar esta lista Y LineaId en


                   BomEstaciones, nunca una sola de las dos. */


                bombas: [


                    { linea: "LIN-1-B1", codigo: "B1-5000304", nivel: "-180 N" },


                    { linea: "LIN-1-B2", codigo: "B2-5000286", nivel: "-60 N" },


                    { linea: "LIN-1-B3", codigo: "B3-5000299", nivel: "+60 N" }


                ],


                serie: { si: true, bombas: 3 },


                tramos: [


                    { desde: "B1", hasta: "B2", linea: "LIN-1-B1" },


                    { desde: "B2", hasta: "B3", linea: "LIN-1-B2" },


                    { desde: "B3", hasta: "Embalse 140", linea: "LIN-1-B3" }


                ]


            },


            {


                sistema: "Tabaco",


                esquema: "L2",


                lineas: ["LIN-2-B1", "LIN-2-B2", "LIN-2-B3"],


                origen: "Sumidero Tabaco B1, nivel −180 N",


                destino: "Embalse 140",


                bombas: [


                    { linea: "LIN-2-B1", codigo: "B1-5000329", nivel: "-180 N" },


                    { linea: "LIN-2-B2", codigo: "B2-5000335", nivel: "-60 N" },


                    { linea: "LIN-2-B3", codigo: "B3-5000340", nivel: "+60 N" }


                ],


                serie: { si: true, bombas: 3 },


                tramos: [


                    { desde: "B1", hasta: "B2", linea: "LIN-2-B1" },


                    { desde: "B2", hasta: "B3", linea: "LIN-2-B2" },


                    { desde: "B3", hasta: "Embalse 140", linea: "LIN-2-B3" }


                ]


            },


            {


                sistema: "Tabaco",


                esquema: "L3",


                lineas: ["LIN-3-B1", "LIN-3-B2", "LIN-3-B3"],


                origen: "Sumidero Tabaco B1, nivel −180 N",


                destino: "Embalse 140",


                bombas: [


                    { linea: "LIN-3-B1", codigo: "B1-5000333", nivel: "-180 N" },


                    { linea: "LIN-3-B2", codigo: "B2-5000341", nivel: "-60 N" },


                    { linea: "LIN-3-B3", codigo: "B3-5000354", nivel: "+60 N" }


                ],


                serie: { si: true, bombas: 3 },


                tramos: [


                    { desde: "B1", hasta: "B2", linea: "LIN-3-B1" },


                    { desde: "B2", hasta: "B3", linea: "LIN-3-B2" },


                    { desde: "B3", hasta: "Embalse 140", linea: "LIN-3-B3" }


                ]


            },





            /* ================= LA PUENTE (KMZ 6.1 + corrección) =================


               2 líneas × 3 niveles. Cada nivel tiene su bomba, igual que EWP:


               la bomba de un nivel cubre solo su tramo. L3 queda INACTIVA


               (ver `lineasCompletas`), así que no se declara aquí.





               BOMBAS: el KMZ 6.1 las tenía cruzadas. El orden válido, dado por


               operación, es:





                 L1: 5000266 (−180 N) → 5000139 (−90 N) → 5000119 (+20 N)


                 L2: 5000154 (−180 N) → 5000117 (−90 N) → 5000109 (+20 N)





               Los nombres de los tramos NO cambian (son la clave de


               `BomLineas`); lo que cambia es el equipo de cada uno.





               NIVELES: −180 N / −90 N / +20 N. El KMZ llama «SUMIDERO» al


               primer tramo, pero su cota es −180 N, la misma del fondo de


               Tabaco; se declara así para que el eje ordene de fondo hacia


               arriba.





               FLUJO: La Puente → Embalse 140, en ese orden de niveles. */


            { sistema: "La Puente", esquema: "L1",


              lineas: ["L1 - LA PUENTE - SUMIDERO", "L1 - LA PUENTE (-90)", "L1 - LA PUENTE (+20)"],


              origen: "La Puente −180 N", destino: "Embalse 140",


              bombas: [


                  { linea: "L1 - LA PUENTE - SUMIDERO", codigo: "5000266", nivel: "-180 N", papel: "origen" },


                  { linea: "L1 - LA PUENTE (-90)",      codigo: "5000139", nivel: "-90 N",  papel: "intermedia" },


                  { linea: "L1 - LA PUENTE (+20)",      codigo: "5000119", nivel: "+20 N",  papel: "intermedia" }


              ],


              serie: { si: true, bombas: 3 },


              tramos: [


                  { desde: "-180 N", hasta: "-90 N", linea: "L1 - LA PUENTE - SUMIDERO", bomba: "5000266" },


                  { desde: "-90 N",  hasta: "+20 N", linea: "L1 - LA PUENTE (-90)",      bomba: "5000139" },


                  { desde: "+20 N",  hasta: "Embalse 140", linea: "L1 - LA PUENTE (+20)", bomba: "5000119" }


              ] },


            { sistema: "La Puente", esquema: "L2",


              lineas: ["L2 - LA PUENTE - SUMIDERO", "L2 - LA PUENTE (-90)", "L2 - LA PUENTE (+20)"],


              origen: "La Puente −180 N", destino: "Embalse 140",


              bombas: [


                  { linea: "L2 - LA PUENTE - SUMIDERO", codigo: "5000154", nivel: "-180 N", papel: "origen" },


                  { linea: "L2 - LA PUENTE (-90)",      codigo: "5000117", nivel: "-90 N",  papel: "intermedia" },


                  { linea: "L2 - LA PUENTE (+20)",      codigo: "5000109", nivel: "+20 N",  papel: "intermedia" }


              ],


              serie: { si: true, bombas: 3 },


              tramos: [


                  { desde: "-180 N", hasta: "-90 N", linea: "L2 - LA PUENTE - SUMIDERO", bomba: "5000154" },


                  { desde: "-90 N",  hasta: "+20 N", linea: "L2 - LA PUENTE (-90)",      bomba: "5000117" },


                  { desde: "+20 N",  hasta: "Embalse 140", linea: "L2 - LA PUENTE (+20)", bomba: "5000109" }


              ] },





            /* ================= EMBALSE 140 =================


               Recibe de Tabaco y La Puente, y tiene sus PROPIAS líneas de


               salida hacia CRS. Son recorridos independientes: compartir el


               embalse no crea conexión directa entre las bombas de los


               distintos sistemas. */


            { sistema: "Embalse 140", esquema: "L1", lineas: ["E140-CRS-1"], origen: "Embalse 140", destino: "CRS",


              bombas: [{ linea: "E140-CRS-1", codigo: "5000272" }], serie: { si: false, bombas: 1 } },


            { sistema: "Embalse 140", esquema: "L2", lineas: ["E140-CRS-2"], origen: "Embalse 140", destino: "CRS",


              bombas: [{ linea: "E140-CRS-2", codigo: "5000281" }], serie: { si: false, bombas: 1 } },


            { sistema: "Embalse 140", esquema: "L3", lineas: ["E140-CRS-3"], origen: "Embalse 140", destino: "CRS",


              bombas: [{ linea: "E140-CRS-3", codigo: "5000282" }], serie: { si: false, bombas: 1 } },





            /* ================= CRS =================


               4 líneas hacia Laguna Retención, una bomba cada una.


               CRS-RET-4 conserva su asociación existente con 5000339: los


               datos no acreditan ninguna corrección, así que NO se reasigna


               y NO se etiqueta como intermedia. */


            { sistema: "CRS", esquema: "L1", lineas: ["CRS-RET-1"], origen: "CRS", destino: "Laguna Retención",


              bombas: [{ linea: "CRS-RET-1", codigo: "5000336" }], serie: { si: false, bombas: 1 } },


            { sistema: "CRS", esquema: "L2", lineas: ["CRS-RET-2"], origen: "CRS", destino: "Laguna Retención",


              bombas: [{ linea: "CRS-RET-2", codigo: "5000228" }], serie: { si: false, bombas: 1 } },


            { sistema: "CRS", esquema: "L3", lineas: ["CRS-RET-3"], origen: "CRS", destino: "Laguna Retención",


              bombas: [{ linea: "CRS-RET-3", codigo: "5000338" }], serie: { si: false, bombas: 1 } },


            { sistema: "CRS", esquema: "L4", lineas: ["CRS-RET-4"], origen: "CRS", destino: "Laguna Retención",


              bombas: [{ linea: "CRS-RET-4", codigo: "5000339" }], serie: { si: false, bombas: 1 } },





            /* ================= EWP — TOPOLOGÍA CONFIRMADA =================


               6 líneas. L1/L2/L3 suben del fondo a CRS pasando por 3 niveles;


               L4 va a Retención; L5 y L6 son dos ramales que CONFLUYEN en la


               MISMA bomba 231 (-20) y desde ahí comparten un único tramo


               231 -> 294 -> Laguna de Retención.





               REGLAS DE ESTE BLOQUE:


                 · Cada línea arranca en SU bomba inicial (270/113/216/235/


                   221/247). B1-EWP es solo referencia del fondo: NO es origen


                   común ni punto de unión.


                 · Compartir un NIVEL no es compartir una BOMBA. 169, 110,


                   214, 284 y 231 están todos en -20 y son cinco equipos


                   distintos.


                 · 5000283 y 5000284 son equipos EXISTENTES (antes en


                   EWP-RET-1/2). Se REUTILIZAN: no se crean duplicados y su


                   historial y coordenadas se conservan. Por eso L4 los


                   referencia con el mismo código y `conservaLineaAnterior`.


                 · Los tramos compartidos de L5/L6 se declaran UNA sola vez en


                   `tramos`, con `compartido: true`, y se referencian desde


                   ambos recorridos. Nunca se duplican. */





            /* --- L1: 270 -> 169 -> 183 -> CRS ---


               Los nombres de `lineas` son los TRAMOS del KmlRutasV5.kml y a la


               vez las filas de BomLineas que llevan su geometria. Cada tramo


               se dibuja TAL CUAL viene del KML: sin desplazamientos. */


            { sistema: "EWP", esquema: "L1", lineas: ["270-169", "169-183", "183-CRS"],


              origen: "Fondo EWP", destino: "CRS",


              bombas: [


                  { linea: "270-169", codigo: "5000270", nivel: "Fondo", papel: "origen" },


                  { linea: "169-183", codigo: "5000169", nivel: "-20", papel: "intermedia" },


                  { linea: "183-CRS", codigo: "5000183", nivel: "+80", papel: "intermedia" }


              ],


              nivelesSinBomba: ["+40"],


              serie: { si: true, bombas: 3 },


              tramos: [


                  { desde: "Fondo", hasta: "-20", linea: "270-169", bomba: "5000270" },


                  { desde: "-20", hasta: "+80", linea: "169-183", bomba: "5000169" },


                  { desde: "+80", hasta: "CRS", linea: "183-CRS", bomba: "5000183" }


              ] },





            /* --- L2: 113 -> 110 -> 193 -> CRS --- */


            { sistema: "EWP", esquema: "L2", lineas: ["113-110", "110-193", "193-CRS"],


              origen: "Fondo EWP", destino: "CRS",


              bombas: [


                  { linea: "113-110", codigo: "5000113", nivel: "Fondo", papel: "origen" },


                  { linea: "110-193", codigo: "5000110", nivel: "-20", papel: "intermedia" },


                  { linea: "193-CRS", codigo: "5000193", nivel: "+80", papel: "intermedia" }


              ],


              nivelesSinBomba: ["+40"],


              serie: { si: true, bombas: 3 },


              tramos: [


                  { desde: "Fondo", hasta: "-20", linea: "113-110", bomba: "5000113" },


                  { desde: "-20", hasta: "+80", linea: "110-193", bomba: "5000110" },


                  { desde: "+80", hasta: "CRS", linea: "193-CRS", bomba: "5000193" }


              ] },





            /* --- L3: 216 -> 214 -> 269 -> CRS --- */


            { sistema: "EWP", esquema: "L3", lineas: ["216-214", "214-269", "269-CRS"],


              origen: "Fondo EWP", destino: "CRS",


              bombas: [


                  { linea: "216-214", codigo: "5000216", nivel: "Fondo", papel: "origen" },


                  { linea: "214-269", codigo: "5000214", nivel: "-20", papel: "intermedia" },


                  { linea: "269-CRS", codigo: "5000269", nivel: "+80", papel: "intermedia" }


              ],


              nivelesSinBomba: ["+40"],


              serie: { si: true, bombas: 3 },


              tramos: [


                  { desde: "Fondo", hasta: "-20", linea: "216-214", bomba: "5000216" },


                  { desde: "-20", hasta: "+80", linea: "214-269", bomba: "5000214" },


                  { desde: "+80", hasta: "CRS", linea: "269-CRS", bomba: "5000269" }


              ] },





            /* --- L4: 235 -> 284 -> 283 -> Laguna de Retención ---


               284 y 283 son los equipos EXISTENTES 5000284 y 5000283. Se


               reutilizan tal cual (mismo Id, mismo historial, mismas


               coordenadas). `conservaLineaAnterior` deja constancia de que


               antes pertenecían a EWP-RET-2 y EWP-RET-1: esas dos líneas


               siguen existiendo y no se vacían en SharePoint, porque el


               vínculo se declara por referencia en el recorrido. */


            { sistema: "EWP", esquema: "L4", lineas: ["235-284", "284-283", "283-RETENCION"],


              origen: "Fondo EWP", destino: "Laguna de Retención",


              bombas: [


                  { linea: "235-284", codigo: "5000235", nivel: "Fondo", papel: "origen" },


                  { linea: "284-283", codigo: "5000284", nivel: "-20", papel: "intermedia", conservaLineaAnterior: "EWP-RET-2" },


                  { linea: "283-RETENCION", codigo: "5000283", nivel: "+40", papel: "intermedia", conservaLineaAnterior: "EWP-RET-1" }


              ],


              serie: { si: true, bombas: 3 },


              tramos: [


                  { desde: "Fondo", hasta: "-20", linea: "235-284", bomba: "5000235" },


                  { desde: "-20", hasta: "+40", linea: "284-283", bomba: "5000284" },


                  { desde: "+40", hasta: "Laguna de Retención", linea: "283-RETENCION", bomba: "5000283" }


              ] },





            /* --- L5: 221 -> 231 -> [COMPARTIDO] -> 294 -> Retención ---


               Ramal exclusivo: 221 -> 231 (tramo «221-231»).


               Continuación: los dos tramos compartidos, declarados UNA vez


               en L5 y REFERENCIADOS desde L6. */


            { sistema: "EWP", esquema: "L5", lineas: ["221-231", "231-294", "294-RETENCION"],


              origen: "Fondo EWP", destino: "Laguna de Retención",


              bombas: [


                  { linea: "221-231", codigo: "5000221", nivel: "Fondo", papel: "origen" },


                  { linea: "221-231", codigo: "5000231", nivel: "-20", papel: "intermedia", union: true },


                  { linea: "231-294", codigo: "5000294", nivel: "+40", papel: "intermedia" }


              ],


              union: { bomba: "5000231", nivel: "-20", con: "L6", etiqueta: "Se une con L6 en la bomba 231, nivel −20" },


              serie: { si: true, bombas: 3 },


              /* Posición COMPARTIDA con L6: se declara el grupo para que la


                 nomenclatura la rotule «L5/L6-20» y no como dos posiciones


                 distintas. Es una sola posición, ligada a ambas líneas. */


              posicionesCompartidas: ["L5", "L6"],


              tramos: [


                  { desde: "Fondo", hasta: "-20", linea: "221-231", bomba: "5000221" },


                  { desde: "-20 (unión 231)", hasta: "+40", linea: "231-294", bomba: "5000231", compartido: true },


                  { desde: "+40", hasta: "Laguna de Retención", linea: "294-RETENCION", bomba: "5000294", compartido: true }


              ] },





            /* --- L6: 247 -> 231 -> [COMPARTIDO] -> 294 -> Retención ---


               Mismo destino que L5 y MISMA bomba de unión. Los tramos


               compartidos se REFERENCIAN, no se vuelven a declarar. */


            { sistema: "EWP", esquema: "L6", lineas: ["247-231", "231-294", "294-RETENCION"],


              origen: "Fondo EWP", destino: "Laguna de Retención",


              bombas: [


                  { linea: "247-231", codigo: "5000247", nivel: "Fondo", papel: "origen" },


                  { linea: "247-231", codigo: "5000231", nivel: "-20", papel: "intermedia", union: true },


                  { linea: "231-294", codigo: "5000294", nivel: "+40", papel: "intermedia" }


              ],


              union: { bomba: "5000231", nivel: "-20", con: "L5", etiqueta: "Se une con L5 en la bomba 231, nivel −20" },


              serie: { si: true, bombas: 3 },


              posicionesCompartidas: ["L5", "L6"],


              tramos: [


                  { desde: "Fondo", hasta: "-20", linea: "247-231", bomba: "5000247" },


                  { desde: "-20 (unión 231)", hasta: "+40", linea: "231-294", bomba: "5000231", compartido: true },


                  { desde: "+40", hasta: "Laguna de Retención", linea: "294-RETENCION", bomba: "5000294", compartido: true }


              ] },





            /* --- EWP-RET-1 / EWP-RET-2: SE CONSERVAN COMO ESTABAN ---


               2 líneas hacia Laguna Retención con una bomba cada una.


               NO se tocan: ni sus bombas, ni su LineaId, ni su trazado.


               (5000283 y 5000284 se reutilizan ADEMÁS en L4 por referencia;


               su registro sigue siendo único.) */


            { sistema: "EWP", esquema: "L1", lineas: ["EWP-RET-1"], origen: "EWP", destino: "Laguna Retención",


              bombas: [{ linea: "EWP-RET-1", codigo: "5000283" }], serie: { si: false, bombas: 1 } },


            { sistema: "EWP", esquema: "L2", lineas: ["EWP-RET-2"], origen: "EWP", destino: "Laguna Retención",


              bombas: [{ linea: "EWP-RET-2", codigo: "5000284" }], serie: { si: false, bombas: 1 } },





            /* ================= ANNEX (KmlRutas6.1) =================


               DOS líneas que convergen en LAGUNA NORTE y comparten el tramo


               de salida a CRS (ANNEX-CRS) impulsado por la bomba 185 (+120).





               El nodo de convergencia NO es una bomba: se declara con


               `hito` para que el diagrama lo dibuje como punto de unión y


               las dos líneas lleguen a ÉL. La bomba 185 se declara en las


               DOS líneas (igual que EWP L5/L6 con la 294) y el motor la


               deduplica por código: se dibuja y se cuenta UNA sola vez.





               NIVELES: los del KML (-56 y +15) y el de la 185 (+120). El


               origen es el sumidero de ANNEX: no se le inventa cota. */


            { sistema: "Annex", esquema: "L1",


              lineas: ["ANNEX-L1-T1", "ANNEX-L1-T2", "ANNEX-CRS"],


              origen: "Sumidero Annex", destino: "CRS",


              hito: { nombre: "Laguna Norte", antesDe: "5000185", orden: 60 },


              bombas: [


                  { linea: "ANNEX-L1-T1", codigo: "5000215", nivel: "-56", papel: "origen" },


                  { linea: "ANNEX-L1-T2", codigo: "5000277", nivel: "+15", papel: "intermedia" },


                  { linea: "ANNEX-CRS", codigo: "5000185", nivel: "+120", papel: "compartida" }


              ],


              serie: { si: true, bombas: 3 },


              union: { hito: "Laguna Norte", con: "L2" },


              posicionesCompartidas: ["L1", "L2"],


              tramos: [


                  { desde: "-56", hasta: "+15", linea: "ANNEX-L1-T1", bomba: "5000215" },


                  { desde: "+15", hasta: "Laguna Norte", linea: "ANNEX-L1-T2", bomba: "5000277" },


                  { desde: "Laguna Norte", hasta: "CRS", linea: "ANNEX-CRS", bomba: "5000185", compartido: true }


              ] },


            { sistema: "Annex", esquema: "L2",


              lineas: ["ANNEX-L2-T1", "ANNEX-L2-T2", "ANNEX-CRS"],


              origen: "Sumidero Annex", destino: "CRS",


              hito: { nombre: "Laguna Norte", antesDe: "5000185", orden: 60 },


              bombas: [


                  { linea: "ANNEX-L2-T1", codigo: "5000019", nivel: "-56", papel: "origen" },


                  { linea: "ANNEX-L2-T2", codigo: "5000342", nivel: "+15", papel: "intermedia" },


                  { linea: "ANNEX-CRS", codigo: "5000185", nivel: "+120", papel: "compartida" }


              ],


              serie: { si: true, bombas: 3 },


              union: { hito: "Laguna Norte", con: "L1" },


              posicionesCompartidas: ["L1", "L2"],


              tramos: [


                  { desde: "-56", hasta: "+15", linea: "ANNEX-L2-T1", bomba: "5000019" },


                  { desde: "+15", hasta: "Laguna Norte", linea: "ANNEX-L2-T2", bomba: "5000342" },


                  { desde: "Laguna Norte", hasta: "CRS", linea: "ANNEX-CRS", bomba: "5000185", compartido: true }


              ] },





            /* ================= PATILLA NORTE / PATILLA SUR =================


               Dos vistas INDEPENDIENTES del mismo tajo PATILLA. El nombre del


               `sistema` es el que muestra el selector; el `tajoOrigen` sigue


               siendo PATILLA para que el mapa y el reporte no cambien.





               Patilla Norte: 291 (SUMIDERO) -> Incendios Cuña Sur.


               Patilla Sur:   197 (-60) -> N30 (+30).





               Las torres de llenado (330, 305) NO están aquí: viven en la


               categoría «Torres de llenado» del mapa y no son red principal. */


            { sistema: "Patilla Norte", esquema: "L1",


              tajoOrigen: "PATILLA",


              lineas: ["PATILLA-L1"],


              origen: "Sumidero Patilla Norte", destino: "Incendios Cuña Sur",


              hitoOrigen: "Sumidero Patilla Norte",


              bombas: [


                  { linea: "PATILLA-L1", codigo: "5000291", nivel: "SUMIDERO", papel: "origen" }


              ],


              serie: { si: false, bombas: 1 },


              tramos: [


                  { desde: "SUMIDERO", hasta: "Incendios Cuña Sur", linea: "PATILLA-L1", bomba: "5000291",


                    posicion: "PATILLA-NORTE-SUMIDERO" }


              ] },


            { sistema: "Patilla Sur", esquema: "L2",


              tajoOrigen: "PATILLA",


              lineas: ["PATILLA-L2"],


              origen: "Sumidero Patilla Sur", destino: "N30",


              hitoOrigen: "Sumidero Patilla Sur",


              bombas: [


                  { linea: "PATILLA-L2", codigo: "5000197", nivel: "-60", papel: "origen" }


              ],


              serie: { si: false, bombas: 1 },


              tramos: [


                  { desde: "-60", hasta: "N30", linea: "PATILLA-L2", bomba: "5000197",


                    posicion: "PATILLA-SUR-60" }


              ] }


        ],





        /* ================= CONJUNTOS DE BOMBEO =================


           Un CONJUNTO es varias líneas que forman una sola unidad de bombeo


           y deben presentarse en UNA sola ficha. Hoy solo existe el de EWP


           L5/L6.





           POR QUÉ EXISTE ESTA CAPA. L5 y L6 son dos ramales de fondo que


           confluyen en la MISMA posición del nivel −20 (231) y desde ahí


           comparten la continuación hacia Retención. Son dos recorridos


           distintos en `recorridos` (cada uno con su geometría), pero un solo


           conjunto operativo: pulsar cualquier tramo de los cuatro debe abrir


           el mismo resumen, no una ficha por línea.





           `lineas` son los ids de `BomLineas` que abren la ficha conjunta.


           Los equipos NO se escriben aquí: se resuelven contra BomEstaciones


           en cada render (ver `bombasDeRecorrido`). */


        conjuntos: [


            {


                id: "EWP-L5L6",


                sistema: "EWP",


                nombre: "L5/L6",


                destino: "Laguna de Retención",


                lineas: ["221-231", "247-231", "231-294", "294-RETENCION"],


                /* Ramales de alimentación (en paralelo). El orden es el de la


                   presentación en el abanico de la ficha. */


                ramales: [


                    { esquema: "L5" },


                    { esquema: "L6" }


                ],


                /* Posiciones que se rotulan con las dos líneas: una sola


                   posición, ligada a ambas. */


                posicionesCompartidas: ["L5", "L6"]


            }


        ],





        corredores: [


            /* --- LA PUENTE (KMZ 6.0): 6 tramos con geometría PROPIA ---


               Igual que EWP: `modo:"tramos"` dibuja la geometría de cada fila


               de BomLineas tal cual, sin derivar abanicos. Así L1 y L2 quedan


               separadas con su propia traza y cada bomba se pega a SU tramo.


               Las 6 filas de BomLineas se llaman como en el KMZ. */


            { ruta: "L1 - LA PUENTE - SUMIDERO", lineas: ["L1 - LA PUENTE - SUMIDERO"], sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "L1 - LA PUENTE (-90)",      lineas: ["L1 - LA PUENTE (-90)"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "L1 - LA PUENTE (+20)",      lineas: ["L1 - LA PUENTE (+20)"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "L2 - LA PUENTE - SUMIDERO", lineas: ["L2 - LA PUENTE - SUMIDERO"], sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "L2 - LA PUENTE (-90)",      lineas: ["L2 - LA PUENTE (-90)"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "L2 - LA PUENTE (+20)",      lineas: ["L2 - LA PUENTE (+20)"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            /* --- TABACO: un tramo por bomba ---


               Las 9 estaciones (BOM-01..BOM-09) tienen su PROPIA tuberia en


               BomLineas (LIN-1-B1..LIN-3-B3) y cada una cubre el tramo que


               bombea. Si una bomba cae, SOLO se afecta su tramo: las demas


               siguen bombeando. El dano de una estacion NO daná el flujo


               total de la linea, solo el tramo hacia donde bombea.


               Por eso modo "tramos": cada linea se dibuja con SU geometria


               de BomLineas, sin derivarla de una guia comun (derivarlas las


               pondria en paralelo como si fueran la misma tuberia, que es


               justo lo que NO son).


               sentido "fin-inicio": el KML de Tabaco viene al reves.





               GRUPOS (lineas fisicas reales):


               Las 9 pistas son 3 TUBERIAS fisicas, cada una con 3 bombas en


               serie (una por nivel). El numero del id es la TUBERIA; el


               sufijo -B<n> es el NIVEL donde esta esa bomba:


                 Linea 1 = LIN-1-B1 + LIN-1-B2 + LIN-1-B3


                 Linea 2 = LIN-2-B1 + LIN-2-B2 + LIN-2-B3


                 Linea 3 = LIN-3-B1 + LIN-3-B2 + LIN-3-B3


               QUE BOMBAS VAN EN CADA UNA lo manda `recorridos`, que es la


               unica fuente de verdad; `grupos` solo agrupa los ids para


               contar 3 lineas y no 9. El nombre L1/L2/L3 es INTERCAMBIABLE


               (v13.3): en B1 y B2 las tres pistas comparten geometria, asi


               que renombrar no mueve ninguna bomba, solo cambia la etiqueta.


               El mapa sigue dibujando las 9 pistas (una por bomba) para que


               al caer una bomba solo se pinte rojo SU tramo; pero los


               contadores cuentan 3 lineas, no 9. */


            { ruta: "Tabaco-Emabalse140",


              lineas: ["LIN-1-B1", "LIN-2-B1", "LIN-3-B1",


                       "LIN-1-B2", "LIN-2-B2", "LIN-3-B2",


                       "LIN-1-B3", "LIN-2-B3", "LIN-3-B3"],


              sentido: "fin-inicio", origen: "fin", modo: "tramos",


              grupos: [


                  { nombre: "Línea 1", lineas: ["LIN-1-B1", "LIN-1-B2", "LIN-1-B3"] },


                  { nombre: "Línea 2", lineas: ["LIN-2-B1", "LIN-2-B2", "LIN-2-B3"] },


                  { nombre: "Línea 3", lineas: ["LIN-3-B1", "LIN-3-B2", "LIN-3-B3"] }


              ] },


            { ruta: "Emablse140-CRS",       lineas: ["E140-CRS-1", "E140-CRS-2", "E140-CRS-3"],     sentido: "inicio-fin", origen: "inicio" },


            { ruta: "CRS-Retencion",        lineas: ["CRS-RET-1", "CRS-RET-2", "CRS-RET-3", "CRS-RET-4"],        sentido: "inicio-fin", origen: "inicio" },


            /* --- EWP: TRAMOS INDIVIDUALES DEL KmlRutasV5.kml ----------------


               (Las rutas 'EWP-Retencion' y 'EWP-A-CRS' del KML V4 ya NO se


               dibujan: sus trazados quedaron sustituidos por los 16 tramos


               de abajo. Las filas EWP-RET-1/2 siguen en BomLineas como


               registro historico, pero fuera del render para no pintar una


               segunda version del mismo recorrido.)





               El KML V5 es la version corregida y definitiva: trae las 16


               bombas con coordenada individual y 16 TRAMOS ya dibujados y


               separados (nombrados `origen-destino`). Se importan TAL CUAL.





               `modo: "tramos"` = se dibuja la geometria PROPIA de cada tramo,


               sin derivar abanicos ni desplazamientos laterales. Es


               imprescindible aqui: los desplazamientos automaticos anteriores


               deformaban las lineas y despegaban las bombas de su punto.





               Cada tramo es una fila de BomLineas con ese mismo nombre. El


               KML ya trae la separacion resuelta, asi que no se aplica


               ningun `offsetLateral` ni `carril`. */


            { ruta: "270-169",                lineas: ["270-169"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "169-183",              lineas: ["169-183"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "183-CRS",              lineas: ["183-CRS"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },





            { ruta: "113-110",              lineas: ["113-110"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "110-193",              lineas: ["110-193"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "193-CRS",              lineas: ["193-CRS"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },





            { ruta: "216-214",              lineas: ["216-214"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "214-269",              lineas: ["214-269"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "269-CRS",              lineas: ["269-CRS"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },





            { ruta: "235-284",              lineas: ["235-284"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "284-283",              lineas: ["284-283"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "283-RETENCION",        lineas: ["283-RETENCION"], sentido: "inicio-fin", origen: "inicio", modo: "tramos" },





            /* --- UNION L5 / L6 en la bomba 231 ------------------------------


               Dos ramales de origen (221 y 247) llegan a la MISMA bomba 231.


               Desde ahi la continuacion es UNA sola: 231 -> 294 -> Retencion,


               dibujada UNA vez y referenciada por los dos recorridos. */


            { ruta: "221-231",              lineas: ["221-231"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos",


              union: { bomba: "5000231", nivel: "-20", con: "5000247" } },


            { ruta: "247-231",              lineas: ["247-231"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos",


              union: { bomba: "5000231", nivel: "-20", con: "5000221" } },


            { ruta: "231-294",              lineas: ["231-294"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos",


              compartido: ["221-231", "247-231"], etiqueta: "Compartido por L5 y L6" },


            { ruta: "294-RETENCION",        lineas: ["294-RETENCION"], sentido: "inicio-fin", origen: "inicio", modo: "tramos",


              compartido: ["221-231", "247-231"], etiqueta: "Compartido por L5 y L6" },


            /* --- Retencion -> Tajo 100 ---


               5 tuberias. Las 2 primeras (RET-T100-1/2) estan operativas con


               BOM-27 y BOM-28. Las 3 nuevas (RET-T100-3/4/5) estan en proceso:


               se dibujan aledanas a las existentes (+56/+84/+112 m) y llevan


               sus propias bombas (BOM-34/35/36) a 40 m una de otra.


               Todas nacen junto a BOM-28 y llegan al Tajo 100. */


            { ruta: "Retencion-Tajo100",    lineas: ["RET-T100-1", "RET-T100-2", "RET-T100-3", "RET-T100-4", "RET-T100-5"], sentido: "inicio-fin", origen: "inicio" },


            /* --- KML 2.0: tramo Comuneros -> El Ejemplo ---


               5 tuberias en paralelo. Salen 2 operativas y 3 en proceso.


               El agua va de Comuneros hacia El Ejemplo (origen en "inicio"). */


            { ruta: "Comuneros-ElEjemplo",  lineas: ["COM-EJE-1", "COM-EJE-2", "COM-EJE-3", "COM-EJE-4", "COM-EJE-5"], sentido: "inicio-fin", origen: "inicio" },


            /* --- KML 2.0: tramo El Ejemplo -> Tajo 100 ---


               3 tuberias, todas en proceso (aun no instaladas). */


            { ruta: "ELEjemplo-Tajo100",    lineas: ["EJE-T100-1", "EJE-T100-2", "EJE-T100-3"],      sentido: "inicio-fin", origen: "inicio" },





            /* --- ANNEX (KmlRutas6.1): L1 y L2 comparten el tramo a CRS -----


               L1: 215 (-56) -> 277 (+15) -> Laguna Norte


               L2: 019 (-56) -> 342 (+15) -> Laguna Norte


               Las dos convergen en Laguna Norte y siguen por UNA sola


               tuberia (ANNEX-CRS) impulsada por la bomba 185 (+120).


               Son DOS lineas efectivas (ANNEX-L1 y ANNEX-L2) que comparten


               el tramo y la bomba de salida. */


            { ruta: "ANNEX-L1-T1",          lineas: ["ANNEX-L1-T1"],  sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "ANNEX-L1-T2",          lineas: ["ANNEX-L1-T2"],  sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "ANNEX-L2-T1",          lineas: ["ANNEX-L2-T1"],  sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "ANNEX-L2-T2",          lineas: ["ANNEX-L2-T2"],  sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "ANNEX-CRS",            lineas: ["ANNEX-CRS"],    sentido: "inicio-fin", origen: "inicio", modo: "tramos",


              compartido: ["ANNEX-L1-T1", "ANNEX-L2-T1"], etiqueta: "Compartido por L1 y L2" },





            /* --- PATILLA (KmlRutas6.1) ---


               L1: 291 P Norte -> Incendios Cuña Sur


               L2: 197 P Sur (-60) -> N30 (bomba 330) */


            { ruta: "PATILLA-L1",           lineas: ["PATILLA-L1"],   sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "PATILLA-L2",           lineas: ["PATILLA-L2"],   sentido: "inicio-fin", origen: "inicio", modo: "tramos" },





            /* --- TORRES DE LLENADO (KmlRutas6.1) ---------------------------


               Salen de Laguna Norte hacia las torres. NO cuentan en los 34


               del reporte: viven en la categoria «Torres de llenado». */


            { ruta: "TORRE-ALEJA-173",      lineas: ["TORRE-ALEJA-173"],      sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "TORRE-OLIMPO-173",     lineas: ["TORRE-OLIMPO-173"],     sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "TORRE-TURPIAL-218",    lineas: ["TORRE-TURPIAL-218"],    sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "TORRE-TURPIAL-308",    lineas: ["TORRE-TURPIAL-308"],    sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "TORRE-TURPIAL-313",    lineas: ["TORRE-TURPIAL-313"],    sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "TORRE-MORENAZA-330",   lineas: ["TORRE-MORENAZA-330"],   sentido: "inicio-fin", origen: "inicio", modo: "tramos" },


            { ruta: "TORRE-PROVINCIAL-305", lineas: ["TORRE-PROVINCIAL-305"], sentido: "inicio-fin", origen: "inicio", modo: "tramos" }


        ],


        /* Separacion entre pistas paralelas, en METROS de terreno.


           A zoom 14 (vista de trabajo) 1 px ~ 9 m: con 6 m las pistas


           quedaban a 1-2 px y se veian como una sola linea gruesa.


           Con 14 m (+40% sobre los 10 m anteriores) queda espacio de terreno


           visible entre tuberia y tuberia y las 3 se distinguen lado a lado


           incluso en zoom intermedio. */


        separacionPistasM: 14,


        /* Separacion entre pistas paralelas, en PIXELES de pantalla a zoom de


           referencia. La separacion FINAL se escala con el zoom (ver


           separacionPistasEnMetros en app.js): a zoom 17-18 las pistas se


           abren para distinguirse una a una; a zoom 13 el paquete se compacta.


           Nunca queda por debajo del ancho del halo (+2 px) + pistasMargenPx,


           porque entonces el halo de una pista tapa la siguiente y las lineas


           se ven como una sola tuberia gruesa. */


        pistasParalelasPx: 5,


        /* Escalado de la separacion con el zoom: px * 2^((zoom - ref) * k).


           Con ref=13 y k=0.45 la separacion crece ~37% por nivel de zoom:


             z13 -> 1.00x    z14 -> 1.37x    z15 -> 1.87x


             z16 -> 2.55x    z17 -> 3.49x    z18 -> 4.76x   z19 -> 6.50x (tope 5x)


           Asi a 200 m (zoom 17-18) las 5 pistas de Comuneros se abren de forma


           evidente, y en la vista general (z13) el paquete queda compacto. */


        pistasZoomRef: 13,


        pistasFactorK: 0.45,


        pistasFactorMin: 1.0,


        pistasFactorMax: 5.0,


        /* Margen minimo (px) entre el borde del halo de la tuberia mas gruesa


           y el centro de la pista vecina. Evita que se toquen en cualquier zoom. */


        pistasMargenPx: 3,


        /* Peso del desplazamiento de cada pista en los EXTREMOS del trazado.


           0 = todas llegan exactamente al nodo (se apilan, parecen una sola


           tuberia gruesa). 1 = el desplazamiento es completo de punta a punta


           (la tuberia se despega del nodo real y "flota").


           0.62 separa el arranque y la llegada de cada ramal lo justo para


           distinguirlos. Por encima de 0.8 el abanico se ve abierto de mas y


           las tuberias dejan de tocar su conexion: no subir sin revisar. */


        pistasPesoExtremos: 0.62,


        /* Umbral de cercania (METROS) para el modo "tramos".


           Si dos tuberias del mismo corredor discurren a menos de esta


           distancia, se considera que el ojo las ve como UNA sola linea


           (el halo de cada una tapa el color de la vecina) y se separan en


           abanico para que ambas se distingan.


           Caso real: Tabaco +60 N tiene LIN-1-B3 / LIN-2-B3 / LIN-3-B3 a


           3 m una de otra, con 38 vertices cada una. Son geometrias distintas


           pero indistinguibles en pantalla sin separacion.


           Si discurren a mas distancia se dibujan en su sitio exacto. */


        pistasUmbralCercaniaM: 15,


        /* ETIQUETAS DE BOMBA A LA IZQUIERDA.


           Las seis bombas del fondo de EWP (270, 113, 216, 235, 221, 247)


           están alineadas de norte a sur. Con la etiqueta a la derecha, sus


           códigos se pisaban entre sí y con el trazado de las líneas.


           Se declara por TAJO y, opcionalmente, por NIVEL: si


           `nivelesEtiquetaIzquierda` está vacío se aplica a todo el tajo. */


        etiquetasMapa: {


            tajoEtiquetaIzquierda: ["EWP"],


            /* Vacío = TODOS los niveles del tajo. En EWP las bombas de todos


               los niveles quedan a la izquierda de su símbolo, así los rótulos


               de nivel (que van a la derecha del punto) no se cruzan con los


               códigos de las bombas. */


            nivelesEtiquetaIzquierda: [],


            /* Bombas concretas cuya etiqueta va a la IZQUIERDA del marcador.


               Caso real: 5000185 está en la MISMA coordenada que el marcador


               del embalse Laguna Norte, cuyo rótulo sale a la derecha; con la


               etiqueta también a la derecha se leía «5000185 Norte». */


            bombasEtiquetaIzquierda: ["5000185"]


        },


        /* DISPERSION VISUAL DE BOMBAS QUE COMPARTEN NIVEL.


           Se usa SOLO donde dos bombas declaradas comparten coordenada base.


           Con el KmlRutasV5.kml las 16 bombas de EWP traen coordenada


           INDIVIDUAL, asi que EWP ya no necesita dispersion: se deja


           desactivada para que cada marcador caiga exactamente en su punto


           del KML. Los otros tajos (Tabaco) si la siguen usando.


           No modifica Latitud/Longitud: es solo representacion. */


        dispersionNivel: {


            activo: false,


            /* Tajos en los que la dispersion sigue activa aunque el interruptor


               global este apagado. EWP queda fuera: sus bombas ya no comparten


               coordenada. */


            tajosActivos: ["TABACO"],


            /* 44 px entre símbolos del mismo nivel: suficiente para que quepan


               el punto, su anillo de estado y el código sin solaparse. */


            separacionPx: 64,


            umbralAgrupacionPx: 14,


            /* Distancia (px) por debajo de la cual dos bombas intermedias se


               consideran en colisión y se separan lateralmente. */


            colisionPx: 34,


            /* BOMBAS DE POSICIÓN FIJA: su coordenada viene del KML y su


               marcador debe caer EXACTAMENTE ahí. Quedan excluidas de toda


               distribución automática, alineación o desplazamiento visual. */


            bombasFijas: ["5000270", "5000113", "5000216", "5000235", "5000221", "5000247"]


        },


        /* Minimo de coincidencia de vertices para que una linea de la


           lista BomLineas se considere el MISMO trazado del plano CAD


           (y se dibuje punteada en vez de solida con flujo). */


        coincidenciaMinima: 0.6,


        capas: {


            "2026_DISENOS_SISTEMA DE BOMBEO OREGANAL": "OREGANAL",


            "2026_DISENOS_SISTEMA DE BOMBEO EWP": "EWP",


            "2026_DISENOS_SISTEMA DE BOMBEO PATILLA S": "PATILLA",


            "2026_DISENOS_SISTEMA DE BOMBEO COMUNERO": "COMUNEROS",


            "2026_DISENOS_SISTEMA DE BOMBEO T831": "TAJO-831",


            "2026_DISENOS_RETENCION - T100_RETENCION - T100": "TAJO-100",


            "2026_DISENOS_CRS - RETENCION": "[POR DEFINIR]",


            "2026_DISENOS_LAG. NORTE - CRS": "[POR DEFINIR]",


            "LINEA ANNEX_ELECTRICA": "ANNEX",


            "LINEA ANNEX_DIESEL": "ANNEX",


            "LINEA ANNEX_DIESE_1_LINEA": "ANNEX",


            "TORRE GLORIA_TUBERIA SISTEMA TABACO DEWATERNG_DXF_TUBERIA": "TABACO",


            "TABACO NUEVO_TUBERIA E140 E3 CRS_DXF_TUBERIA_TUBERIA E140 A CRS": "TABACO"


        }


    },





    /* ---------- Módulos activos ---------- */


    modules: {


        inicio: true,


        nosotros: true,


        sistemas: true,


        bombeo: true,


        documental: true,


        indicadores: true,


        seguridad: true,


        comunicaciones: true,


        contactos: true


    },





    /* ---------- ROLES Y PERMISOS ----------


       La app NO es la autoridad de seguridad: SharePoint controla lectura y


       escritura reales. Esto solo adapta la interfaz (oculta o deshabilita


       controles) para no ofrecer acciones que SharePoint va a rechazar.





       roles: cada rol define que puede hacer.


         editarEstados -> cambiar estado de una bomba (operativo/standby/down)


         editarLineas  -> cambiar estado de una tuberia


         verHistorico  -> ver el historico de operacion de la estacion





       El rol se resuelve en este orden:


         1) Parametro de URL  ?rol=administrador|operador|visualizador


         2) Grupo de SharePoint del usuario (si se puede leer)


         3) "visualizador" por defecto (minimo privilegio).





       IMPORTANTE: aunque el rol diga "administrador", si SharePoint no da


       permiso de escritura la operacion falla y la app revierte el cambio.


       El frontend nunca es la autoridad. */


    roles: {


        administrador: { label: "Administrador", editarEstados: true,  editarLineas: true,  verHistorico: true },


        operador:      { label: "Operador",      editarEstados: true,  editarLineas: false, verHistorico: true },


        visualizador:  { label: "Visualizador",  editarEstados: false, editarLineas: false, verHistorico: true }


    },


    rolPorDefecto: "visualizador",


    /* Rol forzado por URL (?rol=...). Vacio = se resuelve automaticamente.


       Se usa para demostrar los tres perfiles sin cambiar de cuenta. */


    rolForzado: "",





    /* ---------- Jerarquía organizacional ---------- */


    jerarquia: {


        gerencia: "Gerencia Activos Eléctricos",


        superintendencia: "Energía",


        unidadProceso: "Sistemas de Bombeo"


    },





    /* ---------- Sistemas (Unidad de Proceso) ----------


       `page` es el destino por defecto (mapa en Bombeo).


       `pageDocumental` es un destino ALTERNATIVO que solo se usa cuando la


       tarjeta representa el acceso al repositorio documental, es decir en


       Gestión Documental (`pages/Documental.aspx`). Así un mismo sistema


       puede tener dos entradas sin duplicar configuración ni tocar los


       enlaces del resto del sitio.


       El parámetro `?tab=` lo interpreta `initSistemaTabs()` en `app.js`.





       ORDEN: ALFABÉTICO por nombre visible (Equipos Eléctricos, Redes y


       Subestaciones, Servipit, Sistema de Bombeo, Suministro de Energía). Las


       tarjetas del hub y de Gestión Documental se pintan en el orden de este


       array, así que basta con mantenerlo ordenado aquí. */


    sistemas: [


        {


            id: "equipos-electricos",


            nombre: "Equipos Eléctricos",


            desc: "Información técnica, documental y operacional asociada a los equipos eléctricos",


            icono: "fa-bolt",


            page: "pages/Equipos-Electricos.aspx",


            tieneMapa: false


        },


        {


            id: "redes-subestaciones",


            nombre: "Redes y Subestaciones",


            desc: "Información técnica, documental y operacional de redes y subestaciones",


            icono: "fa-sitemap",


            page: "pages/Redes-y-Subestaciones.aspx",


            tieneMapa: false


        },


        {


            id: "servipit",


            nombre: "Servipit",


            /* En el ENCABEZADO de la vista documental el rótulo es el nombre


               del servicio: «Servipit» a secas no dice qué es. El nombre corto


               («Servipit») se mantiene en el menú y en las tarjetas. */


            nombreLargo: "Servicios al PIT",


            desc: "Gestión de estándares, procedimientos, documentación técnica y recursos de formación asociados a las actividades de soporte operativo e infraestructura de los tajos mineros",


            icono: "fa-clipboard-check",


            page: "pages/Servipit.aspx",


            tieneMapa: false


        },


        {


            id: "bombeo",


            nombre: "Sistema de Bombeo",


            desc: "Información técnica, documental y operacional asociada al Sistema de Bombeo",


            icono: "fa-water",


            page: "pages/Bombeo.aspx",


            pageDocumental: "pages/Bombeo.aspx?tab=documentos",


            tieneMapa: true


        },


        {


            id: "telemetria",


            nombre: "Telemetría",


            desc: "Planificación, seguimiento de instalación y gestión de activos de telemetría del sistema de bombeo",


            icono: "fa-satellite-dish",


            page: "pages/Telemetria.aspx",


            tieneMapa: false


        },


        {


            id: "suministro-energia",


            nombre: "Suministro de Energía",


            desc: "Información técnica, documental y operacional del suministro de energía",


            icono: "fa-plug",


            page: "pages/Suministro-de-Energia.aspx",


            tieneMapa: false


        }


    ],





    /* ---------- Estructuras documentales por sistema ----------


       NOTA: las estructuras distintas a Bombeo son PROVISIONALES.


       Reemplazar por la estructura oficial cuando esté disponible.





       CAMPO `carpeta` (obligatorio en Bombeo):


         Ruta EXACTA de la carpeta dentro de la raíz documental del sistema


         (CONFIG.sharePoint.activos.sistemas.<id>.documentos). Se escribe tal


         cual está en SharePoint, con sus espacios, tildes y mayúsculas.


         Con `carpeta` el árbol NO depende de heurísticas: el nodo apunta a su


         carpeta real. Si la carpeta desaparece, la app lo dice explícitamente


         en vez de mostrar otra.





       `id` es un identificador ESTABLE de interfaz (no se deriva del nombre


       visible): cambiarlo rompe enlaces guardados, renombrar la etiqueta no. */


    estructuras: {


        "bombeo": [


            {


                id: "bombeo-curvas",


                nombre: "Curvas de bombas",


                icono: "fa-chart-line",


                carpeta: "CURVAS DE LAS BOMBAS"


            },


            {


                id: "bombeo-motores",


                nombre: "Información de motores",


                icono: "fa-cogs",


                carpeta: "INFORMACIÓN DE MOTORES"


            },


            {


                id: "bombeo-planoteca",


                nombre: "Planoteca",


                icono: "fa-drafting-compass",


                carpeta: "PLANOTECA"


            },


            {


                id: "bombeo-accesorios",


                nombre: "Accesorios y partes",


                icono: "fa-tools",


                carpeta: "INFORMACIÓN TEC ACCESORIOS Y PARTES"


            },


            {


                id: "bombeo-manuales",


                nombre: "Manuales de bombas",


                icono: "fa-book",


                carpeta: "MANUALES DE BOMBAS"


            }


        ],


        "equipos-electricos": [


            { id: "01", nombre: "Información General", icono: "fa-info-circle", children: [] },


            {


                id: "02", nombre: "Planos", icono: "fa-drafting-compass",


                children: [


                    { id: "02-01", nombre: "Diagramas unifilares", icono: "fa-project-diagram" },


                    { id: "02-02", nombre: "Planos de detalle",    icono: "fa-file-alt" }


                ]


            },


            { id: "03", nombre: "Manuales", icono: "fa-book", children: [] },


            { id: "04", nombre: "Procedimientos", icono: "fa-list-ol", children: [] },


            { id: "05", nombre: "Mantenimiento", icono: "fa-tools", children: [] },


            { id: "06", nombre: "Inspecciones", icono: "fa-clipboard-check", children: [] }


        ],


        /* Redes y Subestaciones es DINÁMICO: el árbol y las tarjetas se


           construyen leyendo /Folders de `DocRedesSubestaciones`, así que una


           carpeta nueva aparece sin tocar código. `dinamico: true` activa ese


           comportamiento; los `iconos` son solo un mapa de palabras clave para


           elegir el icono según el nombre real de la carpeta (ver


           `iconoDeCarpeta()` en app.js). La lista vacía es deliberada: NO hay


           categorías fijas que puedan quedar desincronizadas con SharePoint. */


        "redes-subestaciones": [],


        /* Servipit también es DINÁMICO: su raíz en SharePoint ya existe y


           contiene `Estandares` e `Inducción Supervisores`. El árbol se


           construye leyendo /Folders, sin categorías fijas. */


        "servipit": [],


        "suministro-energia": [


            { id: "01", nombre: "Información General", icono: "fa-info-circle", children: [] },


            { id: "02", nombre: "Contratos de suministro", icono: "fa-file-signature", children: [] },


            { id: "03", nombre: "Calidad de energía", icono: "fa-chart-line", children: [] },


            { id: "04", nombre: "Procedimientos", icono: "fa-list-ol", children: [] },


            { id: "05", nombre: "Registros", icono: "fa-clipboard-list", children: [] }


        ]


    },





    /* ---------- Exploración documental 100 % dinámica ----------


       Los sistemas declarados aquí NO usan `CONFIG.estructuras`: su árbol y sus


       tarjetas se construyen leyendo `/Folders` de la raíz documental real.


       Una carpeta nueva en SharePoint aparece sola, sin tocar código.





       `iconos` es un mapa de PALABRAS CLAVE -> icono. Se evalúa contra el


       nombre real de la carpeta, en minúsculas y sin tildes, y gana la primera


       coincidencia. Si ninguna coincide se usa `porDefecto`: una carpeta nueva


       nunca queda sin icono ni rompe el render.





       Los nombres de icono están verificados contra Font Awesome 5.15.4 local


       (`lib/fontawesome/all.css`); un icono inexistente se renderiza en blanco. */


    documental: {


        dinamico: ["redes-subestaciones", "servipit"],


        porDefecto: "fa-folder",


        /* Carpetas internas de SharePoint que nunca son categoría ni


           documento: vistas, formularios y todo lo que empieza por `_`


           (p. ej. `_catalogs`, `_t`). Se filtra en `esCarpetaVisible()`. */


        excluir: ["forms", "forms(2)", "sitepages", "siteassets", "style library", "shared documents"],


        iconos: [


            { claves: ["plano", "planos", "planoteca", "dwg", "cad", "diagrama", "diagramas", "unifilar", "unifilares"], icono: "fa-drafting-compass" },


            { claves: ["procedimiento", "procedimientos", "instructivo", "instructivos", "protocolo", "protocolos"], icono: "fa-list-ol" },


            { claves: ["mantenimiento", "mantenimientos", "mantto", "manto"], icono: "fa-tools" },


            { claves: ["actividad", "actividades", "rutinaria", "rutinarias"], icono: "fa-hard-hat" },


            { claves: ["inspeccion", "inspecciones", "checklist", "checklists"], icono: "fa-clipboard-check" },


            { claves: ["subestacion", "subestaciones", "substation", "substations"], icono: "fa-server" },


            { claves: ["red", "redes", "linea", "lineas"], icono: "fa-sitemap" },


            { claves: ["general", "informacion", "informativo"], icono: "fa-info-circle" },


            { claves: ["manual", "manuales", "guia", "guias"], icono: "fa-book" },


            { claves: ["commissioning", "comisionamiento", "marcha"], icono: "fa-play-circle" },


            { claves: ["registro", "registros", "formato", "formatos"], icono: "fa-clipboard-list" },


            { claves: ["contrato", "contratos"], icono: "fa-file-signature" },


            { claves: ["calidad", "indicador", "indicadores"], icono: "fa-chart-line" },


            { claves: ["estandar", "estandares", "norma", "normas"], icono: "fa-shield-alt" },


            { claves: ["seguridad", "hse", "safety"], icono: "fa-hard-hat" },


            { claves: ["quimico", "quimica", "quimicos", "aceite", "aceites", "laboratorio", "muestra", "muestras"], icono: "fa-flask" },


            { claves: ["curva", "curvas", "equipo", "equipos", "motor", "motores", "bomba", "bombas", "accesorio", "accesorios"], icono: "fa-cogs" },


            /* Servipit: «Inducción Supervisores» (formación) y «Estándares»


               (normas, ya cubierto arriba por `estandar`). El orden importa:


               «induccion» se evalúa antes que «general» para que la carpeta


               de formación no caiga en el icono informativo. */


            { claves: ["induccion", "inducciones", "formacion", "entrenamiento", "capacitacion", "supervisor", "supervisores"], icono: "fa-user-graduate" },


            { claves: ["servipit", "pruebas", "ensayos", "calibracion", "certificacion"], icono: "fa-clipboard-check" }


        ]


    },





    /* ---------- Curvas de secado ----------


       Nivel de agua registrado en cada SUMIDERO, comparado con su cota de


       control (nivel maximo permitido). Una fila por Tajo + Fecha.





       `sumideros` declara que tajos tienen COTA DE CONTROL y con que


       etiqueta. Es una lista CERRADA: solo Tabaco, La Puente, EWP y


       Comuneros. En cualquier otro tajo el panel del tajo NO dibuja linea de


       cota, ni leyenda, ni sombreado, ni columna de cota en el detalle: no se


       muestra un "sin cota" ni se reserva el espacio.





       Ojo con La Puente: en SharePoint el tajo se llama `LA-PUENTE`. La


       comparacion se hace SIEMPRE con `claveTajo()`, que normaliza


       mayusculas y separadores, asi que "La Puente", "LA-PUENTE" y


       "la_puente" caen en la misma entrada.





       `pendiente: true` = el tajo aplica pero todavia no tiene cota


       registrada. Se conserva la entrada para no perder la etiqueta, pero no


       se dibuja ninguna referencia (ni en cero).





       `mesesVistaInicial` son los meses que se muestran al abrir el panel,


       contados desde la ultima fecha CON datos de ese sumidero (no desde hoy):


       si un sumidero dejo de medirse, la curva sigue siendo visible. */


    curvasSecado: {


        /* ---------- Rango predeterminado de la vista DIARIA ----------


           Al abrir por primera vez, la curva muestra los ULTIMOS 7 DIAS


           CALENDARIO, incluido hoy (no las ultimas 7 mediciones: si un dia


           no tiene lectura, ese dia igual ocupa su posicion en el eje).





           Es el mismo rango al que vuelve «Restablecer» y al que se regresa


           al recargar la pagina. Durante la sesion, si el usuario elige otro


           periodo o cambia a Semana/Mes, su seleccion se conserva al cambiar


           de tajo (vive en memoria, en `curvaPrefs`, no en localStorage). */


        diasVistaInicial: 7,


        mesesVistaInicial: 3,


        /* Orden en que aparecen en el selector.


           `tajo` se escribe como en la columna Tajo de la lista


           (MAYUSCULAS, convencion de todas las listas Bom*). Para emparejar


           con el id del mapa se normaliza con claveTajo, asi que tambien


           responde si la lista trae "Tabaco" o "La-Puente" con otra caja. */


        sumideros: [


            { tajo: "TABACO",    nombre: "Tabaco",    etiqueta: "Sumidero −180 m" },


            { tajo: "LA-PUENTE", nombre: "La Puente", etiqueta: "Sumidero Puente Sur" },


            { tajo: "EWP",       nombre: "EWP",       etiqueta: "Sumidero EWP" },


            /* Comuneros aplica a la cota, pero su valor sigue pendiente.


               No se inventa un numero ni se dibuja una referencia en cero. */


            { tajo: "COMUNEROS", nombre: "Comuneros", etiqueta: "Sumidero Comuneros", pendiente: true }


        ],





        /* ---------- Cota de control: lista CERRADA ----------


           Solo estos cuatro tajos tienen cota de control. En cualquier otro,


           el panel del tajo dibuja su curva de nivel si hay mediciones, pero


           SIN linea de cota, sin leyenda de cota, sin sombreado, sin campo de


           cota en el tooltip y sin columna de cota en la tabla. Tampoco se


           escribe "sin cota" ni se reserva el espacio: el apartado no existe.


           Se compara con `claveTajo()`, asi que `LA-PUENTE` (SharePoint) y


           `La Puente` (mapa) son la misma entrada. */


        tajosConCota: ["TABACO", "LA-PUENTE", "EWP", "COMUNEROS"],





        /* =================================================================


           OBJETIVOS MENSUALES — «Level Project. - FYB27»


           =================================================================





           SUSTITUYE la cota fija de `CotaControl` para EWP, Tabaco y


           La Puente. Comuneros queda fuera: la tabla del proyecto no


           incluye sus objetivos, así que conserva su configuración


           (`pendiente: true` en `sumideros`).





           El objetivo NO es una lectura. Vive aquí, separado de


           `BomCurvasSecado`, por dos motivos:





             1. Se puede mostrar un mes FUTURO sin que exista medición.


             2. Si el objetivo se guardara como `CotaControl` en cada fila,


                habría que reescribir 773 registros y el histórico dejaría


                de ser lo que Operación registró.





           POR QUÉ NO SE USA `CotaControl`


             Es un valor fijo por tajo (-180 en Tabaco, -150 en La Puente).


             El proyecto FYB27 define un objetivo DISTINTO cada mes, así que


             ese campo ya no representa el objetivo vigente. Se conserva en


             SharePoint sin tocar (es el registro histórico), pero la curva


             deja de leerlo para estos tres tajos.





           ESTRUCTURA


             clave "AAAA-MM" -> { EWP, TABACO, "LA-PUENTE" }


             Las claves siguen la convención de la columna Tajo de las


             listas Bom* (MAYÚSCULAS). La búsqueda se hace con `claveTajo()`,


             así que «La Puente» y «LA-PUENTE» caen en la misma entrada.





           ALCANCE TEMPORAL


             2026: ENERO a diciembre (12 meses).


             2027: enero a diciembre (12 meses).


             Fuera de ese rango NO hay objetivo -> la ficha muestra


             «Sin objetivo definido» y NO cae al valor fijo antiguo.





           EXTENSIÓN ENERO–MAYO 2026 (decisión del usuario)


             La tabla FYB27 original empieza en JUNIO de 2026. A petición


             expresa del usuario, los meses de enero a mayo de 2026 usan la


             MISMA cota objetivo de junio de su tajo:





                 EWP        -121,8 msnm


                 Tabaco     -172,8 msnm


                 La Puente  -185,7 msnm





             Así la serie de objetivo forma una línea HORIZONTAL de enero a


             junio inclusive, y desde julio sigue con los objetivos mensuales


             FYB27 sin cambios. La procedencia de esos cinco meses NO es la


             tabla FYB27 (que no los define): es una extensión acordada con


             el usuario para que el período con mediciones reales tenga una


             meta contra la cual compararse. Queda registrado aquí y en


             `extensionEneroMayo2026` para que no se confunda con un dato


             original del proyecto. */


        objetivosMensuales: {


            fuente: "Level Project. - FYB27",


            /* Nombre que se muestra en la leyenda de la curva. */


            /* Nombre que se muestra en la leyenda de la curva. Sin el sufijo


               «· FYB27»: el usuario pidió la etiqueta limpia «Cota objetivo».


               La procedencia del dato sigue documentada en `fuente` y en


               `extensionEneroMayo2026`, así que no se pierde trazabilidad. */


            etiqueta: "Cota objetivo",


            /* Procedencia explícita de los cinco meses añadidos. */


            extensionEneroMayo2026: {


                decision: "usuario",


                cotaBase: "2026-06 (Level Project. - FYB27)",


                meses: ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05"],


                nota: "Misma cota de junio en cada mes, para que la serie de objetivo sea horizontal de enero a junio"


            },


            meses: {


                /* ---------- 2026 ----------


                   Enero–mayo: extensión de la cota de junio (ver arriba). */


                "2026-01": { EWP: -121.8, TABACO: -172.8, "LA-PUENTE": -185.7 },


                "2026-02": { EWP: -121.8, TABACO: -172.8, "LA-PUENTE": -185.7 },


                "2026-03": { EWP: -121.8, TABACO: -172.8, "LA-PUENTE": -185.7 },


                "2026-04": { EWP: -121.8, TABACO: -172.8, "LA-PUENTE": -185.7 },


                "2026-05": { EWP: -121.8, TABACO: -172.8, "LA-PUENTE": -185.7 },


                "2026-06": { EWP: -121.8, TABACO: -172.8, "LA-PUENTE": -185.7 },


                "2026-07": { EWP: -124.3, TABACO: -172.3, "LA-PUENTE": -183.8 },


                "2026-08": { EWP: -127.2, TABACO: -172.7, "LA-PUENTE": -183.7 },


                "2026-09": { EWP: -127.8, TABACO: -172.8, "LA-PUENTE": -183.1 },


                "2026-10": { EWP: -127.4, TABACO: -172.8, "LA-PUENTE": -181.9 },


                "2026-11": { EWP: -127.9, TABACO: -172.7, "LA-PUENTE": -180.4 },


                "2026-12": { EWP: -127.5, TABACO: -172.3, "LA-PUENTE": -178.1 },


                /* ---------- 2027 ---------- */


                "2027-01": { EWP: -129.6, TABACO: -172.7, "LA-PUENTE": -178.4 },


                "2027-02": { EWP: -133.1, TABACO: -173.9, "LA-PUENTE": -181.7 },


                "2027-03": { EWP: -137.3, TABACO: -175.0, "LA-PUENTE": -185.6 },


                "2027-04": { EWP: -143.5, TABACO: -175.7, "LA-PUENTE": -198.4 },


                "2027-05": { EWP: -148.0, TABACO: -177.2, "LA-PUENTE": -198.5 },


                "2027-06": { EWP: -148.0, TABACO: -178.4, "LA-PUENTE": -198.7 },


                "2027-07": { EWP: -148.0, TABACO: -179.6, "LA-PUENTE": -198.8 },


                "2027-08": { EWP: -148.0, TABACO: -181.0, "LA-PUENTE": -199.0 },


                "2027-09": { EWP: -148.0, TABACO: -182.0, "LA-PUENTE": -192.6 },


                "2027-10": { EWP: -148.0, TABACO: -182.8, "LA-PUENTE": -187.9 },


                "2027-11": { EWP: -148.0, TABACO: -183.5, "LA-PUENTE": -185.3 },


                "2027-12": { EWP: -148.0, TABACO: -183.9, "LA-PUENTE": -182.0 }


            }


        },





        /* ---------- Primer período visible ----------


           VACÍO = sin restricción: se muestran TODAS las lecturas de la


           lista, desde la primera hasta la última.





           HISTORIA (importante para no repetir el error):


           Este valor estuvo en "2026-06-01" porque el proyecto FYB27 arranca


           en junio y se quería evitar mostrar meses «sin objetivo definido».


           Eso ocultaba las mediciones reales de enero a mayo de 2026, que son


           datos de Operación y no se debían esconder. Con la extensión de la


           cota objetivo a enero–mayo (ver `objetivosMensuales`), ya existe


           una meta contra la cual comparar en todo el año, así que el filtro


           deja de tener sentido.





           Si algún día se necesita recortar de nuevo, este campo lo permite;


           con cadena vacía no filtra nada. */


        periodoMinimo: "",





        /* ---------- Lecturas pendientes de revisión ----------


           Registros concretos que Operación ya identificó y que hay que


           señalar en la curva MIENTRAS el valor siga siendo el observado.


           NO es una regla general: no se marca "cualquier valor positivo"


           de ningún tajo, porque eso convertiría el aviso en ruido y podría


           ocultar un caso real.





           La comparación es por TAJO + FECHA + VALOR observado. Si alguien


           corrige la fila en SharePoint, el valor ya no coincide y el aviso


           desaparece solo: no hay que tocar el código.





           ── ESTADO ACTUAL: SIN PENDIENTES ──





           Caso resuelto (La Puente, octubre de 2026). El histórico traía dos


           capturas con el signo cambiado:





             20/10/2026   +178,93  ->  -178,93


             21/10/2026   +178,96  ->  -178,96





           Eran las DOS ÚNICAS lecturas positivas de toda la lista (834 filas


           revisadas: ningún otro tajo tenía valores > 0). Se detectaron con


           tres criterios coincidentes:





             1. valor > 0, cuando todo el histórico está entre -113 y -186;


             2. desviación > 40 m respecto a la mediana del tajo (-184,06);


             3. coherencia temporal: el 09/10 valía -178,59 y el 24/10 -178,33,


                de modo que -178,93 y -178,96 encajan en la tendencia.





           Con el signo corregido, octubre de La Puente pasa de un promedio de


           **-107,136 m** (suma -1071,36 sobre 10 muestras) a **-178,714 m**


           (suma -1787,14 sobre las mismas 10 muestras). El pico artificial que


           estiraba el eje Y hasta -100 desaparece.





           Si apareciera un caso nuevo, se añade aquí con el valor OBSERVADO


           (el que está en SharePoint) para que la curva lo señale. */


        lecturasEnRevision: [],


    },





    /* ---------- Estaciones de bombeo ----------


       PLANTILLA SIN COORDENADAS. No inventar ubicaciones: rellenar solo con


       datos reales validados por Topografía/GIS o trazados en el mapa con


       el modo ?trazar=1 (las estaciones se posicionan sobre su línea).


       Estructura esperada:


       { id, lineaId, tajoId, nombre, estado, lat, lng, aproximado }


       Estados: operativo | alerta | fuera-servicio */


    estaciones: [],





    /* ---------- Etiquetas de estado de estaciones ----------


       Cuatro estados por bomba, con color y comportamiento del caudal:


         operativo  -> VERDE    y el flujo animado corre


         standby    -> AMARILLO, flujo parado (bomba en reserva, no empuja)


         down       -> ROJO     y flujo parado (bomba caida)


         en proceso -> GRIS     y flujo parado (instalacion/traslado en curso) */





    /* Nombre visible del estado "en proceso". Se define UNA sola vez aquí:


       cambiarlo aquí lo cambia en tarjetas, leyenda, tooltips y filtros.


       OJO con las mayúsculas, porque SharePoint distingue:


         - BomEstaciones.Estado  -> "en proceso"  (minúsculas)


         - Histórico y formulario -> "En proceso"  (capitalizado) */


    estadosEtiquetas: {


        enProceso: "En proceso"


    },





    /* Color del estado "en proceso": el mismo gris que ya usaba la leyenda. */


    colorEnProceso: "#6c757d",





    /* ---------- IDENTIFICADOR VISIBLE DE UNA BOMBA ----------


       En `BomEstaciones` las bombas están LIMPIAS: `Title` es solo el número


       (5000304) y el equipo también. La línea vive en `LineaId`, pero NADIE


       la escribió con un formato único: hay 8 variantes y ninguna es estándar:





         LIN-1-B1       ->  L1  (el 1 tras "LIN-")


         LIN-2-B3       ->  L2


         PUENTE-E140-1  ->  L1  (el número final)


         E140-CRS-2     ->  L2


         CRS-RET-4      ->  L4


         EWP-RET-1      ->  L1


         RET-T100-5     ->  L5


         COM-EJE-3      ->  L3


         EJE-T100-2     ->  L2





       Esta tabla es el ÚNICO sitio donde se decide qué número de línea tiene


       cada `LineaId`. No se modifica la lista: el sufijo se DERIVA al pintar,


       así que si mañana cambia el `LineaId` de una bomba, su sufijo cambia


       solo y no hay que editar nada más.





       Si aparece un formato nuevo, se añade UNA entrada en `patrones` (o se


       declara a mano en `lineaPorId`). No hace falta tocar app.js. */


    identificadorBomba: {


        /* Lo que se pega entre el código y la línea: 5000304 + "-" + L1. */


        separador: "-",


        /* Prefijo del sufijo. "L" + numero => L1, L2, L3... */


        prefijoLinea: "L",


        /* Patrones por ORDEN; gana el primero que case. Cada uno declara en


           `grupo` la posición (1-based) del número de línea dentro del


           `LineaId`. Un patrón con `grupo: 0` toma el ÚLTIMO número. */


        patrones: [


            /* LIN-3-B1 · LIN-1-B2 — el número va antes del nivel Bn. */


            { regex: "^LIN-(\\d+)-", grupo: 1 },


            /* EWP-L1 · EWP-L6 — el prefijo L ya es el número de línea y NO


               debe duplicarse (L1, no LL1). Va ANTES del patrón genérico. */


            { regex: "^EWP-L(\\d+)$", grupo: 1 },


            /* PUENTE-E140-2 · E140-CRS-2 · CRS-RET-4 · EWP-RET-1 ·


               RET-T100-5 · COM-EJE-3 · EJE-T100-2 — el número final. */


            { regex: "-(\\d+)$", grupo: 1 }


        ],


        /* Excepciones declaradas a mano. Manda sobre los patrones.


           Formato: "LineaId": "numeroDeLinea"   */


        lineaPorId: {},


        /* Si un LineaId no case con ningún patrón ni excepción, ¿qué se


           muestra? `null` = se enseña solo el ID limpio, sin sufijo. */


        mostrarSiDesconocida: false


    },





    /* ---------- NOMENCLATURA DINÁMICA DE TRAMOS ----------


       El nombre de un tramo se DERIVA de dos datos estables —la línea y el


       nivel de origen— y NUNCA del código de la bomba. Los códigos del croquis


       representan la asignación actual, no la identidad permanente del tramo:


       si mañana se reemplaza el equipo, el tramo sigue llamándose igual y el


       código mostrado se recalcula solo.





         línea + Fondo  ->  "L1-FONDO"


         línea + -20    ->  "L1-20"


         línea + +80    ->  "L1+80"


         L5/L6 + -20    ->  "L5/L6-20"     (posición compartida)





       Con equipo asignado se añade el código VIGENTE:


         "L1-FONDO · Bomba 5000270"


       Sin equipo asignado se muestra solo el nombre base: "L1-FONDO".


       Nunca se muestran códigos anteriores, ni "null", ni "undefined".





       El equipo asignado se resuelve contra `BomEstaciones` en cada render:


       primero el que el recorrido declara para esa posición (si sigue en la


       lista) y, si no, el equipo que hoy tiene ese tramo como `LineaId`. Así


       un reemplazo aparece automáticamente sin tocar la configuración. */


    nomenclatura: {


        /* Separador entre líneas de una posición compartida: L5 + L6 = L5/L6 */


        separadorLinea: "/",


        /* Separador entre la línea y el nivel: L1 + 20 = L1-20 */


        separadorNivel: "-",


        /* Texto que precede al código del equipo. */


        textoBomba: "Bomba",


        /* Separador entre el nombre base y el equipo: "L1-FONDO · Bomba X" */


        separadorBomba: " · ",


        /* Niveles que se escriben con nombre propio en vez de número.


           `sumidero` se incluye porque el KMZ 6.1 rotula así el primer tramo


           de La Puente; su cota real es −180 N, así que se escribe como


           «180» igual que el fondo de Tabaco y no como texto suelto. */


        nombresDeNivel: { "fondo": "FONDO", "sumidero": "180" }


    },





    estadosEstacion: {


        "operativo":       { label: "Operativo",        color: "#30903A", flujo: true },


        "standby":         { label: "Standby",          color: "#E8B900", flujo: false },


        "down":            { label: "Down",             color: "#BC3D17", flujo: false },


        "en proceso":      { label: "En proceso",       color: "#6c757d", flujo: false },


        // Alias heredados: se mantienen para no romper filas viejas de la lista.


        "alerta":          { label: "Alerta",           color: "#F28C28", flujo: false },


        "fuera-servicio":  { label: "Fuera de servicio", color: "#BC3D17", flujo: false }


    },





    estadosLinea: {


        "disponible":     { label: "Disponible",     color: "#30903A", flujo: true },


        "standby":        { label: "Standby",        color: "#E8B900", flujo: false },


        "no-disponible":  { label: "Down",           color: "#BC3D17", flujo: false },


        "down":           { label: "Down",           color: "#BC3D17", flujo: false },


        "en proceso":     { label: "En proceso",     color: "#6c757d", flujo: false },


        // Excepción semafórica a la paleta corporativa: naranja #F28C28 para


        // distinguir visualmente "mantenimiento" del rojo #BC3D17 sobre el satélite.


        "mantenimiento":  { label: "Mantenimiento",  color: "#F28C28", flujo: false }


    },





    /* ---------- Tema visual del panel de bombeo ----------


       Todos los colores del encabezado (pestañas, tarjetas KPI, leyenda y


       tarjeta de cumplimiento) salen de aquí. Ningún color va fijo en el


       código ni en el SVG, para poder retocar el diseño en un solo sitio.





       Contraste: cada estado usa un color de TEXTO oscuro sobre su TINTE


       claro. Se eligieron para superar 4.5:1 (WCAG AA). */


    tema: {


        /* Teal corporativo: color OFICIAL del proyecto (AGENTS.md).


           Se usa en la píldora activa de las pestañas y en el arco de


           cumplimiento. Texto de la píldora: BLANCO.


           Contraste #FFFFFF sobre #00AFAA = 3.4:1 → cumple AA para texto


           grande/negrita (≥14px bold), que es el caso de la pestaña. */


        acento: "#00AFAA",


        /* Pista del medidor sobre fondo claro: gris tenue. */


        pistaMedidor: "#E2E8F0",


        /* Fondo del bloque del encabezado y textos base. */


        fondo: "#EDF1F5",


        texto: "#101C26",


        textoSuave: "#5B6B7A",


        /* Línea divisoria tenue de la tarjeta de cumplimiento (fondo claro). */


        lineaTenue: "#E2E8F0",


        /* Radios y sombras, para no repetirlos en el CSS. */


        radioTarjeta: "18px",


        radioIcono: "11px",


        sombraTarjeta: "0 1px 3px rgba(16, 28, 38, .07), 0 6px 16px rgba(16, 28, 38, .05)"


    },





    /* Colores por estado del encabezado.


       texto  -> color del nombre, el ícono y el chip


       tinte  -> fondo del cuadro de ícono y de la barra


       relleno-> color del número y de la barra llena */


    temaEstados: {


        operativo:   { texto: "#1F7A47", tinte: "#E1F4E7", relleno: "#2E9B5C" },


        standby:     { texto: "#8A5A00", tinte: "#FCF0CF", relleno: "#E0A41A" },


        down:        { texto: "#B02E20", tinte: "#FBE2DD", relleno: "#D4483A" },


        /* Fondo tintado de la tarjeta Down para que destaque del resto. */


        downFondo:   "#FDEEEB",


        enProceso:   { texto: "#4B5865", tinte: "#E7EBEF", relleno: "#8793A0" }


    },





    /* ---------- Bombas Dewatering ----------


       Medidor SEMICIRCULAR (180°) de bombas instaladas frente a las que


       cuentan para el indicador.





       La META se calcula en vivo: es el numero de bombas con la casilla


       `Indicador` marcada. Las que estan "en proceso" son los PENDIENTES,


       y las INSTALADAS son la diferencia. `metaEstaciones` solo se usa como


       respaldo mientras no han llegado los datos de SharePoint.





       La tarjeta usa el MISMO fondo y la misma textura que las tarjetas de


       Estaciones y Líneas (blanco + sombra suave), así el encabezado queda


       homogéneo. Todos los colores viven aquí: el SVG no lleva colores fijos. */


    dewatering: {


        metaEstaciones: 28,


        titulo: "Bombas Dewatering",


        /* ---------- CUMPLIMIENTO REPORTADO ----------


           Porcentaje que se muestra en el medidor y en el número central.


           Lo fija el usuario; es un dato de CUMPLIMIENTO y NO se deriva de


           instaladas/meta.





           Se separa a propósito del cálculo de instalación porque miden cosas


           distintas:


             · el pie de la tarjeta (Instaladas / Meta / Pendientes) describe


               el avance físico de la instalación;


             · el arco del medidor mide el cumplimiento reportado.


           Con los datos actuales (14 instaladas de 21) el avance FÍSICO es


           67 %, mientras el cumplimiento es 79 %. No se tocan las cantidades


           para "cuadrar" el porcentaje: son dos conceptos y se muestran por


           separado.





           `null` = sin valor reportado: el medidor vuelve a calcular el


           porcentaje a partir de instaladas/meta. */


        cumplimiento: 79,


        /* Etiqueta corta que acompaña al porcentaje. Aclara que el arco mide


           cumplimiento, no instalación. */


        etiquetaCumplimiento: "Cumplimiento"


    },





    /* ---------- Booster 5000920021 · Backlog (semanas) ----------


       VALOR SUMINISTRADO POR EL USUARIO. No es un calculo: las horas-hombre


       pendientes y la capacidad semanal no existen para este equipo, y el


       numero de componentes tampoco sirve como unidad de tiempo (un


       componente puede contener varias actividades). Por eso el valor vive


       aqui, escrito, y no se deriva de nada.





       El medidor es SEMICIRCULAR de 0 a `topeSemanas` y colorea por RANGOS.


       La cifra central se expresa siempre en semanas, nunca en porcentaje:


       el arco ocupa la proporcion del valor sobre el tope, pero lo que se


       lee es el tiempo.





       LOS LIMITES SON INCLUSIVOS POR ARRIBA, tal como se especificaron:


         <= 2        rojo


         > 2 y <= 3  amarillo


         > 3 y <= 6  verde


         > 6         rojo


       Asi, 2 es rojo, 3 es amarillo, 6 es verde y 6,1 vuelve a rojo. El


       ultimo rango lleva `hasta: null` para marcar que es abierto.





       `valorSemanas: null` deja la tarjeta en «Por calcular», sin medidor:


       un arco vacio se leeria como un 0 real. */


    booster: {


        backlog: {


            valorSemanas: 3.2,


            topeSemanas: 10,


            titulo: "Backlog (semanas)",


            unidad: "semanas",


            pie: "Semanas de Backlogs",


            rangos: [


                { hasta: 2, color: "#BC3D17", etiqueta: "Hasta 2 semanas." },


                { hasta: 3, color: "#E8B900", etiqueta: "Más de 2 y hasta 3 semanas" },


                { hasta: 6, color: "#30903A", etiqueta: "Más de 3 y hasta 6 semanas" },


                { hasta: null, color: "#BC3D17", etiqueta: "Más de 6 semanas." }


            ]


        }


    },





    /* ---------- Tajos — PUNTOS REALES (WGS84) fijados por el usuario sobre el mapa ---------- */


    /* ---------- Niveles de Tabaco (marcadores de referencia) ----------


       NO son estaciones ni bombas: son los TRES NIVELES donde se ubican las


       bombas de Tabaco. Se dibujan como PUNTO GRANDE (el mismo lenguaje


       visual del punto de estacion, pero mas grande) con su etiqueta, para


       que se lean como referencia sin confundirse con una bomba.





       Coordenadas dadas por el usuario sobre el mapa (WGS84). No se calculan


       ni se aproximan: si cambian, se actualizan aqui.





       VISIBILIDAD: aparecen solo cuando la barra de escala esta en 500 m o


       menos (zoom >= nivelesTajos.zoomMinimo). En la vista general estorban


       y no aportan: los niveles son detalle de trabajo. */


    nivelesTajos: [


        {


            id: "TABACO-B1",


            nombre: "Tabaco B1",


            tajo: "TABACO",


            nivel: "-180 N",


            /* 100 m ARRIBA de la bomba superior del nivel (B1-5000304 en


               11.1208128). La etiqueta marca el banco, no la bomba. */


            lat: 11.1217137,


            lng: -72.5727974,


            color: "#00AFAA",


            fuente: "[WGS84] 100 m al norte de B1-5000304 (bomba superior del nivel -180 N)"


        },


        {


            id: "TABACO-B2",


            nombre: "Tabaco B2",


            tajo: "TABACO",


            nivel: "-60 N",


            /* 100 m arriba de la bomba superior del nivel (B2-5000286). */


            lat: 11.1196109,


            lng: -72.56867,


            color: "#00AFAA",


            fuente: "[WGS84] 100 m al norte de B2-5000286 (bomba superior del nivel -60 N)"


        },


        {


            id: "TABACO-B3",


            nombre: "Tabaco B3",


            tajo: "TABACO",


            nivel: "+60 N",


            /* 100 m arriba de la bomba superior del nivel (B3-5000299). */


            lat: 11.1208909,


            lng: -72.56365,


            color: "#00AFAA",


            fuente: "[WGS84] 100 m al norte de B3-5000299 (bomba superior del nivel +60 N)"


        },


        /* ---------- Niveles de EWP ----------


           Puntos de referencia del KML (KmlRutasV4.kml). NO son bombas: son


           los tres niveles por los que pasan las líneas de EWP.





           B1-EWP es SOLO la referencia del fondo. No es el origen común de las


           seis líneas ni un punto de unión: cada línea arranca en su propia


           bomba (270 / 113 / 216 / 235 / 221 / 247).





           Los marcadores se dibujan como etiqueta de nivel, no como bomba, para


           que no se confundan con una estación. */


        {


            id: "EWP-B1",


            nombre: "EWP B1 (fondo)",


            tajo: "EWP",


            nivel: "Fondo",


            lat: 11.09552886063141,


            lng: -72.66279295321439,


            color: "#00649E",


            fuente: "[WGS84] Punto B1-EWP del KmlRutasV4.kml — referencia general del fondo, NO es una bomba ni un punto de unión"


        },


        {


            id: "EWP-N20",


            nombre: "EWP −20",


            tajo: "EWP",


            nivel: "-20",


            lat: 11.09903934408667,


            lng: -72.6622125300382,


            color: "#00649E",


            fuente: "[WGS84] Punto -20-EWP del KmlRutasV4.kml — referencia del nivel −20"


        },


        {


            id: "EWP-P40",


            nombre: "EWP +40",


            tajo: "EWP",


            nivel: "+40",


            lat: 11.10063003836083,


            lng: -72.66033833093185,


            color: "#00649E",


            fuente: "[WGS84] Punto +40-EWP del KmlRutasV4.kml — referencia del nivel +40"


        },


        {


            id: "EWP-P80",


            nombre: "EWP +80",


            tajo: "EWP",


            nivel: "+80",


            lat: 11.09833494538227,


            lng: -72.65753473415649,


            color: "#00649E",


            fuente: "[WGS84] Punto +80-EWP del KmlRutasV4.kml — referencia del nivel +80"


        },





        /* ---------- Niveles de LA PUENTE (KMZ 6.1) ----------


           Tres puntos de referencia del KML (`-90-LAPUENTE`, `+20-LAPUENTE` y


           `B1-LAPUENTE-180-FONDO`). NO son bombas: marcan el banco por el que


           pasa cada tramo, igual que los de Tabaco y EWP.





           El KMZ trae además un punto por nivel rotulado con el número de una


           bomba (`117 - L1 (-90)`, `129 - L2 (-90)`, `119 - L1 (+20)`,


           `109 - L2 (+20)`). Esos NO se dibujan aquí: duplicarían el marcador


           de la estación, que ya sale de `BomEstaciones`. Solo se usan los


           puntos de banco, que son los que aportan información nueva. */


        {


            id: "PUENTE-180",


            nombre: "La Puente −180 N",


            tajo: "LA-PUENTE",


            nivel: "-180 N",


            lat: 11.1478955,


            lng: -72.5401715,


            color: "#763F84",


            fuente: "[WGS84] Punto B1-LAPUENTE-180-FONDO del KmlRutas6.1.kmz — referencia del nivel −180 N"


        },


        {


            id: "PUENTE-90",


            nombre: "La Puente −90 N",


            tajo: "LA-PUENTE",


            nivel: "-90 N",


            lat: 11.1487813,


            lng: -72.5521002,


            color: "#763F84",


            fuente: "[WGS84] Punto -90-LAPUENTE del KmlRutas6.1.kmz — referencia del nivel −90 N"


        },


        {


            id: "PUENTE-P20",


            nombre: "La Puente +20 N",


            tajo: "LA-PUENTE",


            nivel: "+20 N",


            lat: 11.1526006,


            lng: -72.5587137,


            color: "#763F84",


            fuente: "[WGS84] Punto +20-LAPUENTE del KmlRutas6.1.kmz — referencia del nivel +20 N"


        }


    ],


    /* Visibilidad de los marcadores de nivel.


       zoomMinimo 15 equivale a una barra de escala de ~500 m en Cerrejon


       (11 N). Por debajo de ese zoom no se dibujan. */


    nivelesTajosOpciones: {


        zoomMinimo: 15,


        /* Los rótulos de nivel son REFERENCIA, no equipo: las bombas son los


           elementos principales. Se desplazan a un lado del punto para no


           tapar los códigos de las bombas ni sus marcadores. */


        desplazamientoEtiquetaPx: 26,


        ladoEtiqueta: "derecha"


    },





    tajos: [


        { id: "PATILLA", nombre: "Patilla", zona: "Zona Centro", tipo: "tajo", lat: 11.050530680255102, lng: -72.71335969975783, aproximado: false, fuente: "[WGS84] Coordenada fijada por el usuario sobre el mapa (8 puntos reales); polígono oficial pendiente de Topografía/GIS" },


        { id: "EWP", nombre: "EWP", zona: "Zona Centro", tipo: "tajo", lat: 11.090771182102637, lng: -72.66857673921683, aproximado: false, fuente: "[WGS84] Coordenada fijada por el usuario sobre el mapa (8 puntos reales); polígono oficial pendiente de Topografía/GIS" },


        { id: "OREGANAL", nombre: "Oreganal", zona: "Zona Sur", tipo: "tajo", lat: 10.980839850340725, lng: -72.72421464089733, aproximado: false, fuente: "[WGS84] Coordenada fijada por el usuario sobre el mapa (8 puntos reales); polígono oficial pendiente de Topografía/GIS" },


        { id: "TAJO-100", nombre: "Tajo 100", zona: "Zona Sur", tipo: "tajo", lat: 11.026447229057021, lng: -72.71053743326118, aproximado: false, fuente: "[WGS84] Coordenada fijada por el usuario sobre el mapa (8 puntos reales); polígono oficial pendiente de Topografía/GIS" },


        { id: "TAJO-831", nombre: "Tajo 831", zona: "[POR DEFINIR]", tipo: "tajo", lat: null, lng: null, aproximado: true, fuente: "[POR DEFINIR - el usuario entregará las coordenadas]" },


        { id: "COMUNEROS", nombre: "Comuneros", zona: "Zona Sur (por confirmar)", tipo: "tajo", lat: 11.031936761284761, lng: -72.68597948299141, aproximado: false, fuente: "[WGS84] Coordenada fijada por el usuario sobre el mapa (8 puntos reales); polígono oficial pendiente de Topografía/GIS" },


        { id: "ANNEX", nombre: "Annex", zona: "Zona Norte", tipo: "tajo", lat: 11.049254560027341, lng: -72.63877967315106, aproximado: false, fuente: "[WGS84] Coordenada fijada por el usuario sobre el mapa (8 puntos reales); polígono oficial pendiente de Topografía/GIS" },


        { id: "TABACO", nombre: "Tabaco", zona: "Zona Norte", tipo: "tajo", lat: 11.12644, lng: -72.57587, aproximado: false, fuente: "[WGS84] Coordenada verificada",


          /* Punto al que vuela el mapa al pulsar TABACO. Tabaco tiene TRES


             niveles separados ~970 m (B1 -180 N, B2 -60 N, B3 +60 N): si se


             centrara en el punto del tajo (11.12644) uno de los niveles


             quedaria fuera de pantalla. Aqui se centra en el punto medio de


             los tres niveles y se encuadran todos. */


          zoomCentro: { lat: 11.11891, lng: -72.56734 } },


        { id: "LA-PUENTE", nombre: "La Puente", zona: "Zona Norte", tipo: "tajo", lat: 11.147260788876038, lng: -72.54038693310449, aproximado: false, fuente: "[WGS84] Coordenada fijada por el usuario sobre el mapa (8 puntos reales); polígono oficial pendiente de Topografía/GIS" }





        /* ---------- Booster de DEMOSTRACIÓN ----------


           NO se declara aquí. Vive en la lista BomTajos de SharePoint con


           Tipo = booster, VisibleMapa = Sí y VisibleFiltros = No. Así el


           booster se controla desde la lista, igual que cualquier otro


           tajo, sin duplicar el registro en el código.


           Si la lista no estuviera disponible, el marcador simplemente no


           aparece: no se inventa un respaldo local. */


    ],


    /* ---------- Líneas de bombeo ----------


       PLANTILLA SIN GEOMETRÍA. No inventar trazados: las tuberías reales van


       por los bancos/niveles del tajo y solo se cargan desde SharePoint


       (lista LineasBombeo) o se dibujan con el modo ?trazar=1.


       Estructura esperada (misma que la lista SharePoint LineasBombeo):


       { id, title, tajo, estado, diametroPulgadas, longitudM, caudalM3h,


         material, disponible, fechaActualizacion,


         geometria: { type: "LineString", coordinates: [[lng, lat], ...] } }


       Estados: disponible | no-disponible | mantenimiento */


    lineasBombeo: [],





    /* ---------- Indicadores (placeholders) ---------- */


    indicadores: [


        { id: "disp",   label: "Disponibilidad",     value: "--", unit: "%", status: "neutral" },


        { id: "cumple", label: "Cumplimiento",       value: "--", unit: "%", status: "neutral" },


        { id: "tp",     label: "Trabajo Pendiente",  value: "--", unit: "",  status: "neutral" },


        { id: "conf",   label: "Confiabilidad",      value: "--", unit: "%", status: "neutral" },


        { id: "mnt",    label: "Mantenimiento",      value: "--", unit: "",  status: "neutral" },


        { id: "sst",    label: "Seguridad",          value: "--", unit: "",  status: "neutral" }


    ],





    /* ---------- Equipo (placeholders) ---------- */


    equipo: [


        { nombre: "[NOMBRE]", cargo: "Gerente de Activos Eléctricos", area: "Gerencia",        icono: "fa-user-tie" },


        { nombre: "[NOMBRE]", cargo: "[CARGO]",                  area: "Operación",           icono: "fa-cogs" },


        { nombre: "[NOMBRE]", cargo: "[CARGO]",                  area: "Mantenimiento",       icono: "fa-tools" },


        { nombre: "[NOMBRE]", cargo: "[CARGO]",                  area: "Ingeniería",          icono: "fa-project-diagram" },


        { nombre: "[NOMBRE]", cargo: "[CARGO]",                  area: "Confiabilidad",       icono: "fa-chart-line" },


        { nombre: "[NOMBRE]", cargo: "[CARGO]",                  area: "Planeación",          icono: "fa-tasks" },


        { nombre: "[NOMBRE]", cargo: "[CARGO]",                  area: "Soporte Técnico",     icono: "fa-headset" },


        { nombre: "[NOMBRE]", cargo: "[CARGO]",                  area: "Seguridad",           icono: "fa-hard-hat" }


    ],





    /* ---------- Comunicaciones (placeholders) ---------- */


    noticias: [


        { fecha: "[FECHA]", titulo: "Nuevos contenidos disponibles", resumen: "Consulta las últimas actualizaciones publicadas por la Gerencia de Energía", tag: "Comunicado" },


        { fecha: "[FECHA]", titulo: "[TÍTULO DE COMUNICADO]",        resumen: "[Resumen del comunicado o noticia institucional.]",                  tag: "Noticia" },


        { fecha: "[FECHA]", titulo: "[TÍTULO DE PROYECTO]",          resumen: "[Descripción breve del proyecto o iniciativa en curso.]",            tag: "Proyecto" }


    ],





    /* ---------- Categorías documentales ---------- */


    docCategorias: [


        { nombre: "Procedimientos", icono: "fa-file-alt" },


        { nombre: "Manuales",      icono: "fa-book" },


        { nombre: "Planos",        icono: "fa-drafting-compass" },


        { nombre: "Formatos",      icono: "fa-file" },


        { nombre: "Registros",     icono: "fa-clipboard-list" },


        { nombre: "Estándares",    icono: "fa-award" },


        { nombre: "Instructivos",  icono: "fa-list-ol" }


    ],





    /* ---------- Accesos rápidos ---------- */


    quickAccess: [


        { titulo: "Gestión Documental", desc: "Repositorio documental técnico",          icono: "fa-folder-open",     link: "pages/Documental.aspx" },


        { titulo: "Indicadores",        desc: "Consulta de indicadores y desempeño",     icono: "fa-chart-line",      link: "pages/Indicadores.aspx" },


        { titulo: "Equipos Eléctricos", desc: "Información de activos y equipos",        icono: "fa-bolt",            link: "pages/Equipos-Electricos.aspx" },


        { titulo: "Redes y Subestaciones", desc: "Redes y subestaciones del sistema",    icono: "fa-sitemap",         link: "pages/Redes-y-Subestaciones.aspx" },


        { titulo: "Suministro de Energía", desc: "Información del suministro de energía", icono: "fa-plug",           link: "pages/Suministro-de-Energia.aspx" },


        { titulo: "Seguridad",          desc: "Requisitos operacionales y seguridad",   icono: "fa-hard-hat",        link: "pages/Seguridad.aspx" }


    ]


};





/* Exponer globalmente */


window.CONFIG = CONFIG;





/* ---------- CATALOGO DE MOTIVOS DE MOVIMIENTO ----------


   Es INDEPENDIENTE de `BomCod` (que es el catalogo de motivos de estado


   Down/Standby). Propuesta inicial de trabajo, sin codigos oficiales: la app


   los muestra por texto y "Otro" exige descripcion. */


var MOTIVOS_MOVIMIENTO = [


    "Falla del equipo",


    "Mantenimiento programado",


    "Reubicaci\u00f3n operativa",


    "Cambio de capacidad o configuraci\u00f3n",


    "Retiro a reserva",


    "Otro"


];





function motivosDeMovimiento() {


    return MOTIVOS_MOVIMIENTO.slice();


}





