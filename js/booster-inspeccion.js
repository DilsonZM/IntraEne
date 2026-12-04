/* =====================================================================
   booster-inspeccion.js — Ficha de inspección del Booster 5000920021
   =====================================================================

   QUÉ ES ESTO
   Datos EXTRAÍDOS de un informe de inspección real:

     Archivo:  5000920021 (1).pdf
     Documento: 2922-183-LMN01-ST-EST-01-ANX-02-002-R0
     Proyecto:  2922-183-LMN  ·  Cliente: CERREJÓN
     Equipo:    Booster 5000920021  ·  Tajo EWP  ·  Ubicación N-20

   FUENTE Y ALCANCE
   Cada valor de este archivo está transcrito del PDF. NO hay cifras
   estimadas ni inventadas: lo que el informe no trae se declara como
   «Sin información disponible» en la ficha, no aquí.

   ESTE INFORME NO ES UN HISTORIAL DE MANTENIMIENTO
   Es una INSPECCIÓN de integridad estructural. Por eso NO existen:
     - última OT realizada
     - cumplimiento de programación semanal
     - backlog ni forward log
     - porcentaje de trabajos vencidos
   Esos apartados se retiraron de la ficha. No se rellenan con cero ni
   se derivan de las recomendaciones del informe.

   INCONSISTENCIA DE FECHA (NO RESUELTA AQUÍ)
   El encabezado del PDF dice 6/11/2026, pero las evaluaciones de los
   componentes dicen «inspección actual (junio 2026)». Se conserva la
   fecha del encabezado y se marca como pendiente de confirmar. No se
   corrige por suposición.

   COORDENADAS
   11.08562, -72.67386 las suministró el usuario. El PDF solo indica
   tajo EWP y ubicación N-20; no trae coordenadas.

   FOTOGRAFÍAS
   Las imágenes del informe son pequeños detalles embebidos en el PDF
   (118×58 a 325×179 px). No hay una panorámica del equipo. Se conserva
   «Sin fotografía general disponible» y el PDF se enlaza como evidencia.
   ===================================================================== */

(function () {
    "use strict";

    /* ---------- Ubicación del marcador (dada por el usuario) ---------- */
    const LAT = 11.08562;
    const LNG = -72.67386;

    /* ---------- Identificación documental ---------- */
    const REFERENCIA = "5000920021";
    const TAJO = "EWP";
    const UBICACION = "N-20";
    const FECHA_ENCABEZADO = "2026-11-06";   // 6/11/2026 tal como aparece
    const CODIGO_DOC = "2922-183-LMN01-ST-EST-01-ANX-02-002-R0";
    const PROYECTO = "2922-183-LMN";
    const CLIENTE = "CERREJÓN";

    /* ---------- Ruta del PDF dentro de la biblioteca ----------
       La ficha se pinta dentro de pages/Bombeo.aspx, así que la ruta debe
       subir un nivel para llegar a la raíz de la app antes de entrar en
       DocExt/. Con "DocExt/..." a secas el navegador resolvía
       pages/DocExt/... y devolvía 404. */
    const PDF_RUTA = "../DocExt/5000920021 (1).pdf";

    /* ---------- Los 10 componentes evaluados ----------
       `calificacion` y `prioridad` se transcriben del informe.
       `hallazgo` resume la «Situación actual» de cada página.
       `actividad` transcribe la «Actividad de intervención» recomendada.
       `pagina` es la página del PDF de la que sale cada componente, para
       poder rastrear el dato. */
    const COMPONENTES = [
        {
            id: "estructura",
            nombre: "Estructura",
            calificacion: 1.29,
            prioridad: "P0",
            pagina: 1,
            hallazgo: "Corrosión grado B, C y D en las vigas perimetrales de los anillos estructurales y, de forma localizada, en las láminas de las paredes. La mayor afectación está en los puntos de conexión con la plataforma y elementos adyacentes, donde la geometría favorece la retención de humedad y contaminantes.",
            actividad: "Corrosión B, C y D: una vez finalizadas las reparaciones estructurales, realizar preparación superficial mediante sandblasting grado metal blanco SSPC-SP5, eliminando completamente productos de corrosión, cascarilla de laminación y contaminantes superficiales. Aplicar imprimante inorgánico rico en zinc (4–6 mils) y barrera epóxica de alto contenido de sólidos (5–6 mils), reforzando bordes, filos y soldaduras con brocha. Acabado en poliuretano de altos sólidos 3–3,5 mils, RAL 9003 para superficies interiores o RAL 1021 para exteriores."
        },
        {
            id: "base-patin",
            nombre: "Base patín",
            calificacion: 3.59,
            prioridad: "P4",
            pagina: 2,
            hallazgo: "Corrosión grado C en los extremos de las vigas principales, concentrada en los bordes de los patines superior e inferior, con deterioro del recubrimiento y oxidación pronunciada. En el alma predomina la pérdida de la película de protección, con sectores aislados de mayor severidad. No se evidencia platina de sacrificio en la parte inferior de la viga patín.",
            actividad: "Corrosión C y D: preparación superficial por sandblasting SSPC-SP5 y esquema de pintura (imprimante inorgánico de zinc + barrera epóxica + poliuretano). Instalar una placa de sacrificio en la parte inferior de la estructura para soportar el desgaste por arrastre de la barcaza sobre el terreno, con diseño y fijación que permitan su inspección, mantenimiento y reemplazo."
        },
        {
            id: "ojales",
            nombre: "Ojales de izaje / halado",
            calificacion: 2.95,
            prioridad: "P3",
            pagina: 2,
            hallazgo: "Corrosión grado C, caracterizada por delaminación del sistema de recubrimiento y oxidación superficial localizada. La pérdida de material aún no es representativa respecto al espesor original del elemento, pero de no intervenirse puede evolucionar hacia estados de mayor severidad.",
            actividad: "Corrosión C y D: preparación superficial por sandblasting grado metal blanco SSPC-SP5, eliminando productos de corrosión, cascarilla de laminación y contaminantes. Aplicar imprimante inorgánico rico en zinc, barrera epóxica de altos sólidos y acabado en poliuretano, reforzando bordes y soldaduras con brocha."
        },
        {
            id: "peldaños",
            nombre: "Peldaños de escalera",
            calificacion: 1.29,
            prioridad: "P0",
            pagina: 3,
            hallazgo: "El primer peldaño y sus conexiones presentan corrosión grado D, con pérdida severa de material que ha ocasionado la desaparición completa de secciones. La señalización de acceso está desprendida y con baja visibilidad, lo que reduce la restricción del acceso. Los demás peldaños están en buen estado. La escalera tiene ancho útil reducido, limitando el tránsito seguro del personal.",
            actividad: "Reemplazar el primer peldaño de la escalera o, si la altura al segundo peldaño lo permite, retirar el peldaño deteriorado. Corrosión C y D: preparación superficial por sandblasting SSPC-SP5 y esquema de pintura completo (imprimante inorgánico de zinc + barrera epóxica + poliuretano), reforzando bordes, filos y soldaduras."
        },
        {
            id: "pasamanos-escalera",
            nombre: "Pasamanos de escalera",
            calificacion: 3.11,
            prioridad: "P3",
            pagina: 3,
            hallazgo: "Los pasamanos y parales presentan, en gran parte de su longitud, un estado de conservación aceptable. En los puntos de conexión con la escalera se evidencia corrosión grado D en pernos, platinas y uniones entre elementos tubulares y platinas de anclaje: son zonas críticas de transferencia de carga del sistema de protección.",
            actividad: "Preparación superficial mediante sandblasting grado metal blanco SSPC-SP5, eliminando productos de corrosión, cascarilla de laminación y contaminantes. Aplicar imprimante inorgánico rico en zinc (4–6 mils), barrera epóxica de altos sólidos (5–6 mils) y acabado en poliuretano de altos sólidos (3–3,5 mils)."
        },
        {
            id: "plataforma",
            nombre: "Plataforma",
            calificacion: 1.86,
            prioridad: "P1",
            pagina: 3,
            hallazgo: "Corrosión grado D en los pies de amigo, conexiones y la rejilla principal. No se identifican elementos de fijación: la ausencia de estos permite el movimiento de las rejillas, lo que incrementa el riesgo de desprendimiento durante la operación y puede generar inestabilidad local y condiciones inseguras.",
            actividad: "Corrosión C y D: preparación superficial por sandblasting grado metal blanco SSPC-SP5 y esquema de pintura completo (imprimante inorgánico de zinc + barrera epóxica + poliuretano). Instalar las fijaciones faltantes en las rejillas."
        },
        {
            id: "pasamanos-plataforma",
            nombre: "Pasamanos de plataforma",
            calificacion: 1.86,
            prioridad: "P1",
            pagina: 4,
            hallazgo: "La baranda está fuera de estándar: no cuenta con rodapié y presenta modificaciones en su configuración para permitir el paso de accesorios de tubería, lo que compromete la continuidad y el funcionamiento del sistema de protección contra caídas. Se evidencia corrosión grado D, principalmente en los puntos de conexión con la estructura principal, algunos parales y pasamanos.",
            actividad: "Configuración de barandas: suministro, soldadura e instalación de perfiles PTE Ø1-1/4\" SCH40 acero A53 GrB en los elementos verticales y horizontales, y de lámina de acero A36 de 10 cm para el rodapié perimetral, garantizando fijación y continuidad. Corrosión C y D: preparación superficial SSPC-SP5 y esquema de pintura completo."
        },
        {
            id: "accesorios",
            nombre: "Accesorios",
            calificacion: 3.02,
            prioridad: "P3",
            pagina: 4,
            hallazgo: "Corrosión grado D generalizada, con mayor afectación en las bridas de unión y los empaques, donde se evidencia deterioro severo del recubrimiento y oxidación avanzada. En las zonas de conexión con el booster no se identifican afectaciones significativas que comprometan la integridad de la unión.",
            actividad: "Reemplazo de elementos y pernos con pérdida de espesor. Corrosión D: preparación superficial por sandblasting grado metal blanco SSPC-SP5 y esquema de pintura completo (imprimante inorgánico de zinc + barrera epóxica + poliuretano)."
        },
        {
            id: "fijaciones",
            nombre: "Fijaciones de accesorios",
            calificacion: 2.37,
            prioridad: "P2",
            pagina: 4,
            hallazgo: "Ausencia de pernos en algunos puntos de anclaje de los tubos a las vigas de los anillos estructurales externos. Los anillos de conexión presentan corrosión grado C/D, condición que puede afectar la rigidez y el correcto funcionamiento del sistema de soporte de las tuberías.",
            actividad: "Anillos externos de tubería: reemplazo e instalación de nuevos pernos y anillos. Corrosión C: preparación superficial por sandblasting grado metal blanco SSPC-SP5 y esquema de pintura completo."
        },
        {
            id: "suelo",
            nombre: "Suelo soporte",
            calificacion: 5.00,
            prioridad: "PL",
            pagina: 5,
            hallazgo: "No se identifican condiciones en el suelo de apoyo que comprometan la estabilidad de la estructura.",
            actividad: "El suelo de soporte no requiere intervenciones de mejoramiento. Se recomienda aplicar tratamientos de mejoramiento del terreno en las posibles nuevas ubicaciones de los activos."
        }
    ];

    /* ---------- Mediciones de espesor: 11 zonas, 3 lecturas cada una ----------
       Transcritas tal cual del «Registro de toma de espesores» (página 1).
       `perdidaPct` y las columnas de pérdida en mm son las del informe; no
       se recalculan para no introducir diferencias de redondeo. */
    const ESPESOR_NOMINAL = 7.93;
    const ESPESORES = [
        { zona: "Cara 1 - Z1", lecturas: [6.62, 6.52, 6.90], promedio: 6.68, perdidaNominal: 1.25, perdidaPromedio: 1.41, perdidaPct: 17.78 },
        { zona: "Cara 1 - Z2", lecturas: [6.79, 6.62, 6.65], promedio: 6.69, perdidaNominal: 1.24, perdidaPromedio: 1.31, perdidaPct: 16.52 },
        { zona: "Cara 1 - Z3", lecturas: [6.84, 6.68, 6.95], promedio: 6.82, perdidaNominal: 1.11, perdidaPromedio: 1.25, perdidaPct: 15.76 },
        { zona: "Cara 2 - Z1", lecturas: [6.61, 6.53, 6.65], promedio: 6.60, perdidaNominal: 1.33, perdidaPromedio: 1.40, perdidaPct: 17.65 },
        { zona: "Cara 2 - Z2", lecturas: [6.58, 6.71, 6.67], promedio: 6.65, perdidaNominal: 1.28, perdidaPromedio: 1.35, perdidaPct: 17.02 },
        { zona: "Cara 2 - Z3", lecturas: [6.54, 6.73, 6.90], promedio: 6.72, perdidaNominal: 1.21, perdidaPromedio: 1.39, perdidaPct: 17.53 },
        { zona: "Cara 3 - Z1", lecturas: [7.09, 6.61, 6.90], promedio: 6.87, perdidaNominal: 1.06, perdidaPromedio: 1.32, perdidaPct: 16.65 },
        { zona: "Cara 3 - Z2", lecturas: [6.55, 6.49, 6.58], promedio: 6.54, perdidaNominal: 1.39, perdidaPromedio: 1.44, perdidaPct: 18.16 },
        /* Zona crítica: lectura mínima 6,05 mm y pérdida máxima 23,71 %. */
        { zona: "Cara 4 - Z1", lecturas: [6.61, 6.70, 6.05], promedio: 6.45, perdidaNominal: 1.48, perdidaPromedio: 1.88, perdidaPct: 23.71, critica: true },
        { zona: "Cara 4 - Z2", lecturas: [6.80, 6.43, 6.66], promedio: 6.63, perdidaNominal: 1.30, perdidaPromedio: 1.50, perdidaPct: 18.92 },
        { zona: "Cara 4 - Z3", lecturas: [7.03, 6.65, 6.57], promedio: 6.75, perdidaNominal: 1.18, perdidaPromedio: 1.36, perdidaPct: 17.15 }
    ];

    /* ---------- Conteo por prioridad ----------
       Se CALCULA a partir de COMPONENTES para que no pueda desincronizarse.
       Son conteos de COMPONENTES EVALUADOS, no órdenes de trabajo. */
    const PRIORIDADES = ["P0", "P1", "P2", "P3", "P4", "P5", "PL"];
    const conteoPrioridad = {};
    PRIORIDADES.forEach(p => { conteoPrioridad[p] = 0; });
    COMPONENTES.forEach(c => {
        if (conteoPrioridad[c.prioridad] === undefined) conteoPrioridad[c.prioridad] = 0;
        conteoPrioridad[c.prioridad] += 1;
    });

    /* ---------- Calificación global ----------
       Se transcribe del informe (2,41) y se comprueba contra el promedio
       de los componentes. Si no coincidiera, se avisa en consola: el dato
       oficial es el del documento, no el calculado. */
    const CALIFICACION_GLOBAL = 2.41;
    const PRIORIDAD_GLOBAL = "P2";

    (function verificar() {
        const suma = COMPONENTES.reduce((a, c) => a + c.calificacion, 0);
        const media = Math.round((suma / COMPONENTES.length) * 100) / 100;
        const total = PRIORIDADES.reduce((a, p) => a + (conteoPrioridad[p] || 0), 0);
        if (COMPONENTES.length !== 10) {
            console.warn("[Booster 5000920021] Se esperaban 10 componentes y hay " + COMPONENTES.length + ".");
        }
        if (total !== COMPONENTES.length) {
            console.warn("[Booster 5000920021] El conteo por prioridad (" + total + ") no coincide con los componentes.");
        }
        if (Math.abs(media - CALIFICACION_GLOBAL) > 0.05) {
            /* DISCREPANCIA CONOCIDA del informe, no un error de la app:
               la media de los diez componentes da 2,63 y el documento
               declara 2,41 como calificación global. Se conserva la del
               informe, que es el dato oficial. Se deja constancia sin
               ruido en consola. */
            console.info("[Booster 5000920021] Calificación global del informe: " + CALIFICACION_GLOBAL +
                " (la media de los 10 componentes es " + media + "). Se usa la del informe.");
        }
    })();

    /* =================================================================
       BASE DE SEGUIMIENTO DE INTERVENCIONES
       =================================================================

       El informe evalúa DIEZ componentes y recomienda intervención en
       NUEVE. «Suelo soporte» queda fuera: el informe dice que no requiere
       intervenciones de mejoramiento en su ubicación actual.

       La unidad de seguimiento es el COMPONENTE con intervención
       recomendada, NO la orden de trabajo ni la hora-hombre. Un componente
       puede contener varias actividades, así que 9 pendientes no son 9 OT.

       DOS CONCEPTOS SEPARADOS, y esta separación es el eje del seguimiento:

         PRIORIDAD DE INSPECCIÓN  -> la del PDF (P0..P4). NO se modifica.
         ESTADO DE INTERVENCIÓN   -> si el trabajo ya se hizo. Dato del
                                     usuario, NO del informe.

       Un componente conserva «Prioridad original: P0» aunque su
       intervención esté realizada. Recalcular la prioridad ocultaría el
       hallazgo del informe, que sigue siendo el antecedente técnico.

       PROCEDENCIA
         Las dos actualizaciones las aportó el usuario; se guardan en
         `seguimiento.ejecucion` y en el historial de cada componente, con
         su fecha de REGISTRO. La fecha de ejecución de los trabajos no se
         conoce y NO se rellena. */

    /* Componente excluido del seguimiento, con el motivo tal como lo
       declara el informe. */
    const SIN_INTERVENCION = COMPONENTES
        .filter(c => c.prioridad === "PL")
        .map(c => c.nombre);

    const COMPONENTES_SEGUIMIENTO = COMPONENTES
        .filter(c => SIN_INTERVENCION.indexOf(c.nombre) === -1);

    /* =================================================================
       EVIDENCIA ADJUNTA (aportada por el usuario)
       =================================================================

       Dos fotografías dentro de la carpeta del equipo:

         BoosterAntes.jpg      estado previo de la escalera
         BoosterEscaleras.jpg  escalera intervenida

       ALCANCE DE LA EVIDENCIA
         Documenta los trabajos de ESCALERA y BARANDAS. NO es prueba de
         reparación de la estructura: la estructura tiene intervención
         confirmada por el usuario pero SIN evidencia fotográfica adjunta.
         Reutilizar estas fotos como cierre de estructura sería falsear
         el respaldo. */
    const CARPETA_EVIDENCIA = "EWP/Booster-1";
    const EVIDENCIA_ESCALERAS = {
        alcance: "Escalera y barandas",
        antes: {
            archivo: "BoosterAntes.jpg",
            nota: "Primer peldaño parcialmente desprendido y falta de rejilla"
        },
        despues: {
            archivo: "BoosterEscaleras.jpg",
            nota: "Primer peldaño reemplazado, rejillas instaladas y señalización"
        }
    };

    /* Acciones descritas en la evidencia. Son las que el usuario reportó:
       no se añade OT, ni fecha de ejecución, ni responsable, ni horas,
       porque ninguno de esos datos existe. */
    const ACCIONES_ESCALERAS = [
        "Reemplazo del primer peldaño.",
        "Instalación de rejilla en peldaños y barandas, según el material recibido.",
        "Señalización de seguridad."
    ];

    /* =================================================================
       ESTADO DE INTERVENCIÓN POR COMPONENTE
       =================================================================

       `intervenido: true` solo para los dos P0 que el usuario confirmó
       atendidos. El resto queda pendiente.

       ESTRUCTURA: intervención confirmada, evidencia PENDIENTE. Se marca
       aparte (`evidenciaPendiente: true`) para que la ficha lo diga y no
       muestre una foto que no respalda ese cierre.

       BARANDAS: los trabajos de rejilla y señalización tocaron la baranda,
       pero eso NO cierra «Pasamanos de escalera» ni «Pasamanos de
       plataforma». Para darlos por intervenidos hace falta la confirmación
       de que su intervención completa se realizó. */
    const INTERVENCIONES = {
        "Estructura": {
            intervenido: true,
            evidenciaPendiente: true,
            registro: "2026-11-12",
            detalle: "Intervención confirmada por el usuario. Sin evidencia fotográfica adjunta: " +
                "las imágenes disponibles documentan la escalera y las barandas, no la estructura."
        },
        "Peldaños de escalera": {
            intervenido: true,
            evidenciaPendiente: false,
            registro: "2026-11-12",
            detalle: "Escalera intervenida. La evidencia documenta el reemplazo del primer peldaño, " +
                "la instalación de rejilla y la señalización.",
            evidencia: EVIDENCIA_ESCALERAS,
            acciones: ACCIONES_ESCALERAS
        }
    };

    /* Añade a cada componente su estado de intervención, sin tocar
       `prioridad` ni `calificacion`.

       «Suelo soporte» no se marca como pendiente: el informe no recomienda
       intervención en él, así que no forma parte del seguimiento. Ponerlo
       como pendiente inflaría el conteo y daría a entender un trabajo que
       nadie ha pedido. */
    COMPONENTES.forEach(c => {
        const reg = INTERVENCIONES[c.nombre];
        if (SIN_INTERVENCION.indexOf(c.nombre) !== -1) {
            c.intervencion = {
                estado: "no-aplica",
                etiqueta: "No requiere",
                evidenciaPendiente: false,
                registro: null,
                detalle: "El informe no recomienda intervención en su ubicación actual.",
                evidencia: null,
                acciones: null
            };
            return;
        }
        c.intervencion = reg
            ? {
                estado: "realizada",
                etiqueta: "Intervenida",
                evidenciaPendiente: !!reg.evidenciaPendiente,
                registro: reg.registro,
                detalle: reg.detalle,
                evidencia: reg.evidencia || null,
                acciones: reg.acciones || null
            }
            : {
                estado: "pendiente",
                etiqueta: "Pendiente",
                evidenciaPendiente: false,
                registro: null,
                detalle: "Recomendada en el informe; sin confirmación de ejecución.",
                evidencia: null,
                acciones: null
            };
    });

    /* Estado de ejecución, CALCULADO desde los estados de intervención. */
    const INTERVENIDOS = COMPONENTES_SEGUIMIENTO.filter(c => c.intervencion.estado === "realizada");

    const EJECUCION = {
        pendientes: COMPONENTES_SEGUIMIENTO.length - INTERVENIDOS.length,
        completados: INTERVENIDOS.length,
        total: COMPONENTES_SEGUIMIENTO.length,
        /* Horas-hombre pendientes y capacidad semanal: NO aportadas.
           Sin ambos datos el backlog no se calcula. */
        horasHombrePendientes: null,
        capacidadSemanal: null,
        /* Backlog: NO se calcula. El valor de 3,2 semanas es un dato
           SUMINISTRADO POR EL USUARIO y vive en `CONFIG.booster.backlog`
           (js/config.js), que es donde la ficha lo lee. Se declara aquí solo
           como referencia, para que quede claro que no sale de este informe
           ni de ninguna división entre horas y capacidad. */
        backlogSemanas: 3.2,
        backlogOrigen: "Confirmado por el usuario",
        fuente: "Confirmado por el usuario",
        /* Fecha de REGISTRO de la actualización, no de ejecución. */
        fecha: "2026-11-12",
        fechaCorta: "12/11/2026",
        /* Antecedente: el 11/11 el usuario confirmó que no había ninguna
           intervención ejecutada. Se conserva como historia del
           seguimiento, no como estado vigente. */
        antecedente: {
            fecha: "2026-11-11",
            fechaCorta: "11/11/2026",
            texto: "Ninguna de las intervenciones recomendadas se había ejecutado."
        }
    };

    /* Conteo de PENDIENTES por prioridad ORIGINAL. Se calcula sobre la base
       de seguimiento (9 componentes) y excluye los ya intervenidos, porque
       la tarjeta se llama «pendientes por prioridad»: un P0 ya ejecutado
       no es un pendiente P0. */
    const conteoPendientes = {};
    PRIORIDADES.forEach(p => { conteoPendientes[p] = 0; });
    COMPONENTES_SEGUIMIENTO.forEach(c => {
        if (c.intervencion.estado !== "pendiente") return;
        if (conteoPendientes[c.prioridad] === undefined) conteoPendientes[c.prioridad] = 0;
        conteoPendientes[c.prioridad] += 1;
    });

    (function verificarSeguimiento() {
        const total = PRIORIDADES.reduce((a, p) => a + (conteoPendientes[p] || 0), 0);
        if (COMPONENTES_SEGUIMIENTO.length !== 9) {
            console.warn("[Booster 5000920021] Se esperaban 9 componentes con intervención y hay " + COMPONENTES_SEGUIMIENTO.length + ".");
        }
        if (total !== EJECUCION.pendientes) {
            console.warn("[Booster 5000920021] Pendientes por prioridad (" + total + ") no cuadra con pendientes (" + EJECUCION.pendientes + ").");
        }
        if (EJECUCION.completados !== 2) {
            console.warn("[Booster 5000920021] Se esperaban 2 componentes intervenidos y hay " + EJECUCION.completados + ".");
        }
        if (SIN_INTERVENCION.length !== 1) {
            console.warn("[Booster 5000920021] Se esperaba exactamente un componente sin intervención (Suelo soporte) y hay " + SIN_INTERVENCION.length + ": " + SIN_INTERVENCION.join(", "));
        }
    })();

    window.BOOSTER_INSPECCION = {
        /* Marca de origen: la ficha la usa para mostrar el sello documental. */
        origen: "informe-inspeccion",

        equipo: {
            id: REFERENCIA,
            nombre: "Booster " + REFERENCIA,
            tipo: "Booster de bombeo",
            referencia: REFERENCIA,
            tajo: TAJO,
            ubicacion: UBICACION,
            lat: LAT,
            lng: LNG,
            /* Estado operativo: el informe NO lo declara. Se deja vacío para
               que la ficha no invente un estado. */
            estado: null,
            estadoClave: null,
            /* Fecha tal como figura en el encabezado del documento. */
            fechaInspeccion: FECHA_ENCABEZADO,
            fechaConfirmada: false,
            notaFecha: "Fecha en encabezado: 6/11/2026. Las evaluaciones mencionan junio de 2026; fecha pendiente de confirmar.",
            codigoDocumental: CODIGO_DOC,
            proyecto: PROYECTO,
            cliente: CLIENTE,
            pdf: PDF_RUTA,
            /* Sin panorámica en el informe: se conserva el hueco reservado. */
            /* Fotografía del equipo. Vive en su propia carpeta porque el
               booster no sigue el árbol <TAJO>/<TAJOBn>/<codigo> de las
               bombas: no tiene nivel ni línea de los que deducirla. La ruta
               es relativa a la raíz de fotos de CONFIG
               (DocActivosElectricos/Sistema de Bombeo/FotosSistemaBombeo). */
            carpetaFotos: "EWP/Booster-1",
            fotos: [],
            notaFoto: "Sin fotografía disponible para este equipo.",
            fuente: "Informe de inspección " + CODIGO_DOC + " · " + PROYECTO + " · Cliente " + CLIENTE
        },

        /* Cabecera: tarjetas principales. */
        resumen: {
            calificacionGlobal: CALIFICACION_GLOBAL,
            prioridadGlobal: PRIORIDAD_GLOBAL,
            componentesEvaluados: COMPONENTES.length,
            componentesP0: conteoPrioridad.P0,
            componentesP1: conteoPrioridad.P1,
            /* Pérdida máxima REGISTRADA (no proyectada). */
            perdidaMaximaPct: 23.71,
            perdidaMaximaZona: "Cara 4 - Z1",
            lecturaMinima: 6.05,
            espesorNominal: ESPESOR_NOMINAL,
            zonasMedidas: ESPESORES.length
        },

        componentes: COMPONENTES,
        prioridades: PRIORIDADES,
        conteoPrioridad: conteoPrioridad,

        /* Seguimiento de intervenciones: base de 9 componentes y estado de
           ejecución aportado por el usuario (separado del PDF). */
        seguimiento: {
            componentesConIntervencion: COMPONENTES_SEGUIMIENTO.length,
            componentesSinIntervencion: SIN_INTERVENCION,
            conteoPendientes: conteoPendientes,
            ejecucion: EJECUCION,
            /* Evidencia fotográfica de la intervención, con su alcance
               declarado. */
            evidencia: EVIDENCIA_ESCALERAS,
            carpetaEvidencia: CARPETA_EVIDENCIA,
            /* Componente de la última intervención reportada. Se rotula así
               y NO como «Última OT» porque no hay número de orden. */
            ultimaIntervencion: {
                componente: "Peldaños de escalera",
                prioridadOriginal: "P0",
                alcance: "Escalera y barandas",
                acciones: ACCIONES_ESCALERAS,
                registro: EJECUCION.fecha,
                /* Fecha de ejecución: NO conocida. Se declara nula a
                   propósito en lugar de omitir el campo, para que quien
                   lea los datos sepa que falta y no que se olvidó. */
                fechaEjecucion: null,
                ordenTrabajo: null,
                responsable: null,
                horas: null
            }
        },

        espesores: {
            nominal: ESPESOR_NOMINAL,
            zonas: ESPESORES,
            /* Proyección del informe a 2033. NO es una medición actual: la
               ficha la muestra en un bloque aparte y rotulado como tal. */
            proyeccion: {
                anio: 2033,
                aniosProyeccion: 7,
                tiempoOperacion: 10,
                espesorPromedio: 5.1,
                perdidaPct: 35,
                velocidadCorrosion: "200 μm/año",
                clasificacionAmbiental: "C5 (Onshore) según UNE-EN ISO 12944",
                nota: "Proyección según informe. No es una medición actual: es una estimación con velocidad de corrosión de 200 μm/año para un período de 7 años."
            }
        },

        /* Apartados que el informe NO permite calcular. Se muestran como
           «Sin información disponible»; nunca como cero.
           «Backlog» ya NO figura aquí: la ficha lo muestra con el valor
           suministrado por el usuario (CONFIG.booster.backlog). */
        noDisponible: [
            "Última orden de trabajo realizada",
            "Cumplimiento de programación semanal",
            "Forward log",
            "Porcentaje de trabajos vencidos"
        ]
    };
})();
