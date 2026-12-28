<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>Reportar movimiento — Sistema de Bombeo</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
    <meta name="theme-color" content="#007C78">

    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.54" rel="stylesheet">
    <link href="../css/reportar-movimiento.css?v=17.54" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <link rel="apple-touch-icon" sizes="180x180" href="../img/apple-touch-icon.png?v=17.54">

    <script src="../js/config.js?v=17.54"></script>
    <script src="../js/env.js?v=17.54"></script>
    <script src="../js/sharepoint-api.js?v=17.54"></script>
    <script src="../js/ubicacion-fisica.js?v=17.54"></script>
</head>
<body class="rm-body">

<div class="rm-wrap">

    <header class="rm-head">
        <div class="rm-head-txt">
            <p class="rm-marca">Mina Cerrejón · Superintendencia de Energía</p>
            <h1 class="rm-titulo">Reportar movimiento</h1>
            <p class="rm-sub">Registra la ubicación inicial de un equipo o su traslado.</p>
        </div>
        <a class="rm-volver" href="Acceso-Bombeo.aspx">
            <i class="fas fa-arrow-left" aria-hidden="true"></i>
            Volver al selector
        </a>
    </header>

    <!-- Aviso de bloqueo: el guardado real queda deshabilitado si el esquema
         de SharePoint no permite escribir. Nunca se simula un éxito. -->
    <div class="rm-bloqueo" id="rm-bloqueo" hidden role="alert">
        <i class="fas fa-exclamation-triangle" aria-hidden="true"></i>
        <div>
            <b>Guardado deshabilitado</b>
            <span data-rm-bloqueo-txt>El esquema de SharePoint todavía no permite
                registrar movimientos. El formulario está listo; falta habilitar el
                soporte en la lista de movimientos.</span>
        </div>
    </div>

    <!-- PASO 1: buscar el equipo -->
    <section class="rm-card" aria-labelledby="rm-paso1-tit">
        <header class="rm-card-head">
            <span class="rm-card-num" aria-hidden="true">1</span>
            <div>
                <h2 class="rm-card-tit" id="rm-paso1-tit">Buscar el equipo</h2>
                <p class="rm-card-desc">Por código o nombre del inventario maestro de bombas.</p>
            </div>
        </header>

        <div class="rm-buscar">
            <label class="rm-campo" style="flex:1 1 220px;min-width:0;">
                <span class="visually-hidden">Código o nombre del equipo</span>
                <input type="search" id="rm-buscar-txt" list="rm-buscar-list"
                       placeholder="Ej.: 5000304 o bomba EWP"
                       autocomplete="off" inputmode="search"
                       aria-label="Buscar equipo por código o nombre">
            </label>
            <datalist id="rm-buscar-list"></datalist>
            <button type="button" class="rm-btn" id="rm-buscar-btn">
                <i class="fas fa-search" aria-hidden="true"></i>
                Buscar
            </button>
        </div>

        <div class="rm-estado is-error" id="rm-buscar-error" hidden role="alert">
            <i class="fas fa-exclamation-circle" aria-hidden="true"></i>
            <span data-rm-buscar-error-txt></span>
        </div>
        <div class="rm-estado is-info" id="rm-buscar-vacio" hidden>
            <i class="fas fa-info-circle" aria-hidden="true"></i>
            <span>No se encontró un equipo con ese código o nombre.</span>
        </div>

        <ul class="rm-lista" id="rm-resultados" role="listbox"
            aria-label="Equipos encontrados" hidden></ul>
    </section>

    <!-- PASO 2: ficha del equipo + origen + destino -->
    <section class="rm-card" id="rm-paso2" hidden aria-labelledby="rm-paso2-tit">
        <header class="rm-card-head">
            <span class="rm-card-num" aria-hidden="true">2</span>
            <div>
                <h2 class="rm-card-tit" id="rm-paso2-tit">Ubicación del equipo</h2>
                <p class="rm-card-desc">Origen en solo lectura y destino a registrar.</p>
            </div>
        </header>

        <!-- Ficha del equipo -->
        <dl class="rm-ficha" id="rm-ficha-eq"></dl>

        <div class="rm-estado is-aviso" id="rm-aviso-montaje" hidden>
            <i class="fas fa-info-circle" aria-hidden="true"></i>
            <span data-rm-aviso-montaje-txt></span>
        </div>

        <!-- Origen -->
        <div class="rm-origen" id="rm-origen">
            <i class="fas fa-map-marker-alt" aria-hidden="true"></i>
            <div class="rm-origen-txt">
                <p class="rm-origen-titulo">Ubicación actual</p>
                <p class="rm-origen-valor" data-rm-origen-valor>—</p>
            </div>
        </div>

        <div class="rm-grid" style="margin-top:14px;">
            <label class="rm-campo">
                <span>Tipo de ubicación de destino <span class="rm-req">*</span></span>
                <select id="rm-tipo" aria-required="true">
                    <option value="">Selecciona…</option>
                </select>
            </label>
        </div>

        <!-- Campos de destino por tipo -->
        <div class="rm-grid is-tres" id="rm-destino-tajo" hidden style="margin-top:12px;">
            <label class="rm-campo">
                <span>Tajo <span class="rm-req">*</span></span>
                <select id="rm-tajo" aria-required="true"></select>
            </label>
            <label class="rm-campo">
                <span>Línea <span class="rm-req">*</span></span>
                <select id="rm-linea" aria-required="true"></select>
            </label>
            <label class="rm-campo">
                <span>Nivel <span class="rm-req">*</span></span>
                <select id="rm-nivel" aria-required="true"></select>
            </label>
            <label class="rm-campo">
                <span>Posición <span class="rm-req">*</span></span>
                <select id="rm-posicion" aria-required="true"></select>
            </label>
        </div>

        <div class="rm-grid" id="rm-destino-instalacion" hidden style="margin-top:12px;">
            <label class="rm-campo">
                <span data-rm-inst-label>Instalación <span class="rm-req">*</span></span>
                <select id="rm-instalacion" aria-required="true"></select>
            </label>
            <label class="rm-campo" id="rm-otro-nombre-wrap" hidden>
                <span>Nombre <span class="rm-req">*</span></span>
                <input type="text" id="rm-otro-nombre" autocomplete="off">
            </label>
        </div>

        <!-- Fecha y hora del movimiento (hora de Colombia) y responsable -->
        <div class="rm-grid" style="margin-top:12px;">
            <label class="rm-campo">
                <span>Fecha y hora del movimiento (Colombia) <span class="rm-req">*</span></span>
                <input type="datetime-local" id="rm-fecha" aria-required="true">
            </label>
            <label class="rm-campo">
                <span>Reportado por</span>
                <input type="text" id="rm-responsable" readonly>
            </label>
            <label class="rm-campo" style="grid-column:1 / -1;">
                <span>Observaciones</span>
                <textarea id="rm-obs" rows="3" maxlength="500"
                          placeholder="Opcional. Ej.: Equipo trasladado a campo."></textarea>
            </label>
        </div>

        <div class="rm-acciones">
            <button type="button" class="rm-btn is-secundario" id="rm-limpiar">Limpiar</button>
            <button type="button" class="rm-btn is-confirmar" id="rm-revisar">
                <i class="fas fa-arrow-right" aria-hidden="true"></i>
                Revisar movimiento
            </button>
        </div>
    </section>

    <!-- PASO 3: resumen y confirmación -->
    <section class="rm-card" id="rm-paso3" hidden aria-labelledby="rm-paso3-tit">
        <header class="rm-card-head">
            <span class="rm-card-num" aria-hidden="true">3</span>
            <div>
                <h2 class="rm-card-tit" id="rm-paso3-tit">Resumen del movimiento</h2>
                <p class="rm-card-desc">Verifica antes de confirmar.</p>
            </div>
        </header>

        <div class="rm-resumen" id="rm-resumen"></div>

        <div class="rm-estado is-info" id="rm-guardado-pendiente" hidden>
            <i class="fas fa-cloud-upload-alt" aria-hidden="true"></i>
            <span>El movimiento se guardará en cuanto el guardado esté habilitado.</span>
        </div>

        <div class="rm-acciones">
            <button type="button" class="rm-btn is-secundario" id="rm-editar">
                <i class="fas fa-pen" aria-hidden="true"></i>
                Editar
            </button>
            <button type="button" class="rm-btn is-secundario" id="rm-cancelar">
                Cancelar
            </button>
            <button type="button" class="rm-btn is-confirmar" id="rm-confirmar">
                <i class="fas fa-check" aria-hidden="true"></i>
                Confirmar movimiento
            </button>
        </div>
        <div class="rm-estado is-error" id="rm-confirmar-error" hidden role="alert">
            <i class="fas fa-exclamation-circle" aria-hidden="true"></i>
            <span data-rm-confirmar-error-txt></span>
        </div>
    </section>

    <!-- Resultado del guardado -->
    <div class="rm-card" id="rm-resultado" hidden aria-live="polite">
        <div class="rm-estado" id="rm-resultado-estado">
            <i class="fas fa-info-circle" aria-hidden="true"></i>
            <span data-rm-resultado-txt></span>
        </div>
    </div>

    <!-- Historial del equipo -->
    <section class="rm-card" id="rm-historial" hidden aria-labelledby="rm-hist-tit">
        <header class="rm-card-head">
            <span class="rm-card-num" aria-hidden="true"><i class="fas fa-history"></i></span>
            <div>
                <h2 class="rm-card-tit" id="rm-hist-tit">Historial de movimientos</h2>
                <p class="rm-card-desc">Últimos movimientos registrados para este equipo.</p>
            </div>
        </header>
        <ul class="rm-hist" id="rm-hist-lista"></ul>
    </section>

    <p class="rm-pie"><strong>Uso interno</strong> · Gerencia de Activos Eléctricos</p>
</div>

<script src="../js/reportar-movimiento.js?v=17.54"></script>
</body>
</html>
