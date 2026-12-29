<%@ Page Language="C#" %>
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <!-- El `title` importa para iOS: si SharePoint lo sobreescribe con el
         nombre del sitio, "Agregar a pantalla de inicio" guarda ese texto.
         Se declara estático aquí, en el <head> inicial. -->
    <title>Sistema de Bombeo</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0">

    <!-- MODO ACTIVO, RESUELTO ANTES DEL PRIMER PINTADO.
         Se lee `?modo=` aquí, de forma SÍNCRONA, y se deja en `<html>`. Así el
         CSS puede ocultar desde el primer fotograma los controles que no
         pertenecen al modo (barra de tajo/fecha/turno en Reporte Base
         Monitoreo, o fecha y turno en «Reportar estado») sin que aparezcan y luego se
         quiten: cero salto de layout. `registro-diario.js` vuelve a resolverlo
         al arrancar y mantiene las clases del `<body>`. -->
    <script>
        (function () {
            var m = "horas";
            try {
                m = String(new URL(window.location.href).searchParams.get("modo") || "")
                    .toLowerCase();
            } catch (e) { m = "horas"; }
            if (m !== "estado" && m !== "matriz") m = "horas";
            document.documentElement.setAttribute("data-modo", m);
        })();
    </script>

    <!-- ============================================================
         COMPATIBILIDAD DE NAVEGADOR — DETECCIÓN DE `flex gap`.
         ------------------------------------------------------------
         `inset` y `dvh` ya tienen respaldo declarativo en el CSS
         (`top/right/bottom/left` y una copia con `vh`). `gap` en
         contenedores FLEX no se puede respaldar con @supports: Safari lo
         reporta como soportado aunque NO lo aplique en flex, así que la
         única detección fiable es MEDIR un contenedor real.
         Si no hay separación, se marca `rd-sin-flex-gap` en <html> y el
         CSS aplica márgenes equivalentes. Se resuelve antes del primer
         pintado para no ver el salto de layout.
         ============================================================ -->
    <script>
        (function () {
            try {
                var c = document.createElement("div");
                c.style.cssText = "position:absolute;top:-9999px;left:-9999px;"
                    + "display:flex;flex-direction:column;row-gap:10px";
                c.appendChild(document.createElement("span"));
                c.appendChild(document.createElement("span"));
                document.documentElement.appendChild(c);
                var hijos = c.children;
                var separacion = hijos[1].getBoundingClientRect().top
                    - hijos[0].getBoundingClientRect().bottom;
                c.parentNode.removeChild(c);
                if (!(separacion > 0)) {
                    document.documentElement.className += " rd-sin-flex-gap";
                }
            } catch (e) { /* sin detección se asume soporte */ }
        })();
    </script>
    <link rel="stylesheet" href="../lib/fontawesome/all.css">
    <link href="../lib/bootstrap-icons/bootstrap-icons.css" rel="stylesheet">
    <link href="../css/bootstrap.min.css" rel="stylesheet">
    <link href="../lib/sweetalert2/sweetalert2.min.css" rel="stylesheet">
    <link href="../css/energia.css?v=17.77" rel="stylesheet">
    <!-- Estilos EXCLUSIVOS de esta vista. Se cargan solo aqui y todas las
         reglas van prefijadas con .rd- para que no alcancen al mapa, a los
         reportes ni a las demas paginas. -->
    <link href="../css/registro-diario.css?v=17.77" rel="stylesheet">
    <link href="../css/menu-global.css?v=17.77" rel="stylesheet">
    <!-- Panel de administración. Solo esta vista lo carga. -->
    <link href="../css/panel-admin.css?v=17.77" rel="stylesheet">
    <link href="../css/panel-montaje.css?v=17.77" rel="stylesheet">
    <link href="../css/confirmar.css?v=17.77" rel="stylesheet">

    <link rel="icon" type="image/svg+xml" href="../img/favicon.svg">
    <link rel="alternate icon" type="image/png" sizes="32x32" href="../img/favicon-32.png">
    <!-- apple-touch-icon: PNG OPACO de 180x180 (colorType 2, sin canal alfa).
         iOS NO admite transparencia aquí: un PNG con alfa se dibuja con fondo
         negro, por eso se usa un archivo RGB dedicado y no el favicon.
         Ruta relativa directa, sin redirecciones. El `?v=` lo versiona
         tools\subir-version.ps1 junto con el resto de los assets. -->
    <link rel="apple-touch-icon" sizes="180x180" href="../img/apple-touch-icon.png?v=17.77">

    <!-- ============================================================
         PWA — Sistema de Bombeo (instalable en tablet, celular y PC).
         Aislado al scope ./ de pages/. Nada de esto afecta a Inicio.aspx,
         Bombeo.aspx ni al resto de la Intranet.
         crossorigin="use-credentials" es OBLIGATORIO: SharePoint exige la
         cookie de sesión corporativa también para los recursos estáticos.
         Sin él, Safari pide el .json sin credenciales y recibe la redirección
         al login, con lo que el manifiesto se ignora y la app se instala como
         un marcador sin ícono ni nombre.
         ============================================================ -->
    <link rel="manifest" href="manifest-registro-diario.json?v=17.77" crossorigin="use-credentials">
    <meta name="theme-color" content="#00649E">
    <meta name="application-name" content="Sistema de Bombeo">

    <!-- iOS / iPadOS — todas ESTÁTICAS en el <head> inicial. Safari las lee al
         momento de "Compartir → Agregar a pantalla de inicio"; si se inyectan
         por JS más tarde, las ignora y la guarda como marcador de navegador. -->
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-title" content="Sistema de Bombeo">
    <meta name="apple-mobile-web-app-status-bar-style" content="default">
</head>
<body class="rd-body">

    <!-- ============================================================
         CABECERA PROPIA DE LA APP (solo Registro diario de bombeo)
         No incluye el menu global de la Intranet a proposito: el tecnico
         en campo no debe salir de la vista por error. Las demas paginas
         (Inicio.aspx, Bombeo.aspx, ...) conservan su header institucional.
         ============================================================ -->
    <header class="rd-app-head" role="banner">
        <button type="button" class="rd-app-menu" id="rd-btn-menu"
                aria-label="Abrir menú" aria-expanded="false" aria-controls="rd-drawer">
            <i class="fas fa-bars" aria-hidden="true"></i>
            <span class="rd-app-menu-punto" id="rd-menu-punto" hidden aria-hidden="true"></span>
        </button>

        <div class="rd-app-marca">
            <span class="rd-app-logo" aria-hidden="true">
                <i class="fas fa-water"></i>
            </span>
            <span class="rd-app-marca-txt" data-rd-marca-txt>Reporte diario de horómetros del sistema de Bombeo</span>
        </div>

        <!-- Refresco manual, visible siempre (PWA y escritorio de soporte).
             Toque corto = refresco rápido (sube cola + invalida cachés + relee
             sin caché + repinta). Mantener 3 s = recarga forzada tipo Ctrl+F5,
             que limpia CacheStorage y vuelve a bajar HTML/JS/CSS frescos sin
             tocar nunca la cola offline ni el rol guardado. -->
        <button type="button" class="rd-app-refrescar" id="rd-btn-refrescar"
                aria-label="Actualizar datos. Mantén 3 s para recarga forzada"
                title="Actualizar datos · mantén 3 s para recarga forzada (Ctrl+F5)">
            <svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true"
                 focusable="false" fill="none" stroke="currentColor"
                 stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <path d="M20 11a8 8 0 1 0-2.3 5.7" />
                <path d="M20 4v7h-7" />
            </svg>
        </button>

        <span class="rd-conexion" id="rd-conexion" role="status" aria-live="polite">
            <i class="rd-conexion-dot" aria-hidden="true"></i>
            <span data-rd-conexion-txt>En línea</span>
        </span>

        <!-- v17.53: en tablet el historial deja de ocupar una columna fija y
             se abre como panel deslizante desde la derecha. El botón solo se
             muestra en ese modo (el escritorio conserva la columna fija). -->
        <button type="button" class="rd-app-historial" id="rd-btn-historial"
                aria-label="Abrir historial de estados" aria-controls="rd-bitacora"
                aria-expanded="false" hidden>
            <i class="fas fa-history" aria-hidden="true"></i>
            <span class="rd-app-historial-txt">Historial</span>
            <span class="rd-app-historial-n" data-rd-historial-n>0</span>
        </button>
    </header>

    <!-- Aviso de solo lectura: se muestra cuando el perfil resuelto no puede
         escribir (pausa global, permiso de lista insuficiente, perfil de solo
         vista o tajo fuera del alcance). No es un error: es contexto. -->
    <div class="rd-permiso-aviso" id="rd-permiso-aviso" hidden role="status">
        <i class="fas fa-lock" aria-hidden="true"></i>
        <span data-rd-permiso-txt>Modo solo lectura</span>
    </div>

    <!-- Aviso compacto de trabajo sin red -->
    <div class="rd-offline-aviso" id="rd-offline-aviso" hidden role="status">
        <i class="fas fa-wifi" aria-hidden="true"></i>
        <span>Sin conexión: tus registros quedarán en cola y se enviarán
            automáticamente al recuperar Wi-Fi</span>
    </div>

    <!-- Aviso de sesion de SharePoint caducada con registros en cola.
         El botón es MANUAL a propósito: nunca se recarga ni se redirige al
         login de Microsoft por iniciativa propia. -->
    <div class="rd-sesion-aviso" id="rd-sesion-aviso" hidden role="alert">
        <i class="fas fa-lock" aria-hidden="true"></i>
        <span data-rd-sesion-txt></span>
        <button type="button" class="rd-sesion-btn" data-rd-sesion-btn>
            <i class="fas fa-rotate-right" aria-hidden="true"></i> Reconectar
        </button>
    </div>

    <!-- ============================================================
         MENÚ LATERAL (DRAWER) — solo controles de esta app
         ============================================================ -->
    <div class="rd-drawer-velo" id="rd-drawer-velo" hidden></div>
    <aside class="rd-drawer" id="rd-drawer" aria-label="Menú de la app" aria-hidden="true">

        <!-- ========================================================
             PERFIL — una sola tarjeta compacta.
             Antes había tres bloques apilados (TÉCNICO / CONEXIÓN / ROL) y la
             etiqueta fija «Técnico» era incorrecta para cualquier
             Administrador, Supervisor o Solo vista. Ahora el nombre real va
             en la cabecera y el rol + la conexión quedan como dos chips en
             una sola fila. El avatar carga la foto corporativa y, si la
             tablet está offline, se queda en las iniciales sin mostrar nunca
             un ícono roto.
             ======================================================== -->
        <div class="rd-perfil">
            <span class="rd-perfil-avatar" data-rd-avatar aria-hidden="true">
                <span class="rd-perfil-iniciales" data-rd-avatar-iniciales>—</span>
                <img class="rd-perfil-foto" data-rd-avatar-foto alt="" hidden>
            </span>
            <div class="rd-perfil-txt">
                <strong class="rd-perfil-nombre" data-rd-tecnico>—</strong>
                <div class="rd-perfil-chips">
                    <span class="rd-chip-rol" data-rd-rol>Verificando…</span>
                    <span class="rd-chip-conex is-online" data-rd-conexion-detalle>
                        <i class="rd-chip-conex-dot" aria-hidden="true"></i>
                        <span data-rd-conexion-chip-txt>En línea</span>
                    </span>
                </div>
            </div>
            <button type="button" class="rd-perfil-cerrar" id="rd-drawer-cerrar"
                    aria-label="Cerrar menú">
                <svg viewBox="0 0 24 24" width="18" height="18" fill="none"
                     stroke="currentColor" stroke-width="2" stroke-linecap="round"
                     aria-hidden="true" focusable="false">
                    <path d="M6 6l12 12M18 6L6 18"/>
                </svg>
            </button>
        </div>

        <!-- ========================================================
             NAVEGACIÓN — lista Material 3.
             Sustituye el botón único «Modo de captura» (que alternaba texto y
             arrastraba un párrafo explicativo) por cuatro ítems con la misma
             altura y alineación. El modo actual queda resaltado como pill.
             ======================================================== -->
        <nav class="rd-drawer-grupo" aria-labelledby="rd-nav-tit">
            <h3 class="rd-drawer-etq" id="rd-nav-tit">Navegación</h3>

            <!-- Íconos Material inequívocos y distintos entre sí:
                   Horas operativas -> schedule (reloj)
                   Reportar estado  -> bolt (rayo)
                   Reporte Base Monitoreo -> dashboard (cuadrícula asimétrica)
                   Acceso rápido    -> qr_code_2 (código QR)
                   Mapa de bombeo   -> map + pin (plano plegado con marcador)
                 Mapa de bombeo va SIEMPRE de último: es una salida de la app,
                 no un modo de captura. -->

            <button type="button" class="rd-nav-item" data-rd-nav-modo="horas">
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <circle cx="12" cy="12" r="9"/>
                        <path d="M12 7v5l3.5 2"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit">Horas operativas</span>
                    <span class="rd-nav-sub">Reporte y cierre de horas</span>
                </span>
                <span class="rd-nav-activo" aria-hidden="true">Activo</span>
            </button>

            <button type="button" class="rd-nav-item" data-rd-nav-modo="estado">
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M13 2L4.5 13.5h6L11 22l8.5-11.5h-6L13 2z"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit">Reportar estado</span>
                    <span class="rd-nav-sub">Cambios según novedad</span>
                </span>
                <span class="rd-nav-activo" aria-hidden="true">Activo</span>
            </button>

            <!-- Reporte Base Monitoreo: panorama de TODOS los tajos en una sola
                 pantalla. Cambia de modo en caliente, como los otros dos. La
                 URL sigue siendo `?modo=matriz` por compatibilidad. -->
            <button type="button" class="rd-nav-item" data-rd-nav-modo="matriz">
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <rect x="3" y="3" width="7.5" height="11" rx="2"/>
                        <rect x="13.5" y="3" width="7.5" height="6.5" rx="2"/>
                        <rect x="13.5" y="12.5" width="7.5" height="8.5" rx="2"/>
                        <rect x="3" y="17" width="7.5" height="4" rx="2"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit">Reporte Base Monitoreo</span>
                    <span class="rd-nav-sub">Vista general por tajo y línea</span>
                </span>
                <span class="rd-nav-activo" aria-hidden="true">Activo</span>
            </button>

            <a class="rd-nav-item" href="Acceso-Bombeo.aspx">
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <rect x="3.5" y="3.5" width="7" height="7" rx="1.6"/>
                        <rect x="13.5" y="3.5" width="7" height="7" rx="1.6"/>
                        <rect x="3.5" y="13.5" width="7" height="7" rx="1.6"/>
                        <path d="M13.5 13.5h2.6v2.6h-2.6zM18.4 13.5h2.1v2.1"/>
                        <path d="M13.5 18.1v2.4M18.1 18.1h2.4v2.4"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit">Acceso rápido (QR)</span>
                    <span class="rd-nav-sub">Pantalla principal de accesos</span>
                </span>
            </a>

            <a class="rd-nav-item" href="Bombeo.aspx">
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M9 4L3 6.5v13L9 17l6 2.5 6-2.5v-13L15 6.5 9 4z"/>
                        <path d="M9 4v13M15 6.5v13"/>
                        <path d="M12 7.2c1.5 0 2.7 1.2 2.7 2.7 0 2-2.7 4.1-2.7 4.1s-2.7-2.1-2.7-4.1c0-1.5 1.2-2.7 2.7-2.7z"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit">Mapa de bombeo</span>
                    <span class="rd-nav-sub">Vista general de tajos y líneas</span>
                </span>
            </a>
        </nav>

        <!-- ========================================================
             SINCRONIZACIÓN — cola offline.
             Con la cola en 0 se muestra UNA tarjeta compacta (antes el mismo
             texto aparecía dos veces y quedaba una caja punteada vacía más un
             botón grande deshabilitado). Con envíos pendientes la sección se
             expande sola: badge, lista, acciones y botón «Sincronizar ahora».
             ======================================================== -->
        <section class="rd-drawer-grupo rd-sync-grupo" aria-labelledby="rd-sync-tit">
            <h3 class="rd-drawer-etq" id="rd-sync-tit">
                <span>Sincronización</span>
                <span class="rd-cola-badge" data-rd-cola-badge hidden>0</span>
            </h3>

            <div class="rd-sync-ok" data-rd-sync-ok>
                <span class="rd-sync-ok-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M6.5 18.5A4.5 4.5 0 015.8 9.6a6 6 0 0111.4-1.6A3.9 3.9 0 0118 18.5"/>
                        <path d="M9 13.8l2.2 2.2 4-4.4"/>
                    </svg>
                </span>
                <span class="rd-sync-ok-txt">
                    <strong>Todo sincronizado</strong>
                    <span class="rd-sync-ok-sub" data-rd-sync-ok-sub>Sin envíos pendientes</span>
                </span>
            </div>

            <div class="rd-sync-pend" data-rd-sync-pend hidden>
                <p class="rd-drawer-nota" data-rd-cola-nota></p>
                <div class="rd-cola-lista" data-rd-cola-lista></div>
                <button type="button" class="rd-drawer-btn rd-drawer-btn-primario"
                        data-rd-sincronizar disabled>
                    <span aria-hidden="true" class="rd-btn-ico">
                        <svg viewBox="0 0 24 24" width="18" height="18" fill="none"
                             stroke="currentColor" stroke-width="2" stroke-linecap="round"
                             stroke-linejoin="round">
                            <path d="M6.5 18.5A4.5 4.5 0 015.8 9.6a6 6 0 0111.4-1.6A3.9 3.9 0 0118 18.5"/>
                            <path d="M12 12.5v5M9.5 15.5L12 18l2.5-2.5"/>
                        </svg>
                    </span>
                    <span>Sincronizar ahora</span>
                </button>
            </div>
        </section>

        <!-- ========================================================
             GESTIÓN — solo si hay al menos un botón activo.
             ======================================================== -->
        <section class="rd-drawer-grupo" id="rd-drawer-gestion" hidden
                 aria-labelledby="rd-gestion-tit">
            <h3 class="rd-drawer-etq" id="rd-gestion-tit">Gestión</h3>

            <!-- `rd-drawer-admin` es el ID que ya usa panel-admin.js para
                 mostrar/ocultar el acceso según el rol. Se conserva. -->
            <button type="button" class="rd-nav-item" id="rd-drawer-admin" hidden>
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M12 3l7.5 3v5.3c0 4.3-3.1 8.1-7.5 9.2-4.4-1.1-7.5-4.9-7.5-9.2V6L12 3z"/>
                        <path d="M9.5 12l1.8 1.8 3.4-3.6"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit">Administración</span>
                    <span class="rd-nav-sub">Roles, usuarios y configuración</span>
                </span>
            </button>

            <button type="button" class="rd-nav-item" id="rd-btn-instalar" hidden>
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <rect x="6.5" y="2.5" width="11" height="19" rx="2.5"/>
                        <path d="M12 7v8M9 12.5l3 3 3-3"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit">Instalar app</span>
                    <span class="rd-nav-sub">Acceso directo en la tablet</span>
                </span>
            </button>
        </section>

        <!-- ========================================================
             AJUSTES — preferencias de esta tablet. Vive aquí, no en la
             barra de la matriz, porque es una preferencia persistente y no
             una acción del tablero.
             ======================================================== -->
        <section class="rd-drawer-grupo" aria-labelledby="rd-ajustes-tit">
            <h3 class="rd-drawer-etq" id="rd-ajustes-tit">Ajustes</h3>

            <button type="button" class="rd-nav-item rd-ajuste-sonido"
                    id="rd-ajuste-sonido" data-rd-matriz-sonido
                    aria-pressed="true" aria-labelledby="rd-ajuste-sonido-tit">
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round" data-rd-matriz-sonido-ico>
                        <path d="M11 5L6.5 9H3v6h3.5L11 19V5z"/>
                        <path d="M15.5 8.5a5 5 0 010 7"/>
                        <path d="M18.5 6a8.5 8.5 0 010 12"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit" id="rd-ajuste-sonido-tit"
                          data-rd-matriz-sonido-txt>Sonido activado</span>
                    <span class="rd-nav-sub">Avisos y notificaciones de cambios</span>
                </span>
                <span class="rd-ajuste-estado" aria-hidden="true">
                    <span class="rd-ajuste-pista"><span class="rd-ajuste-bola"></span></span>
                </span>
            </button>

            <button type="button" class="rd-nav-item rd-ajuste-sonido"
                    id="rd-ajuste-alertas" data-rd-ajuste-alertas
                    aria-pressed="true" aria-labelledby="rd-ajuste-alertas-tit">
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round" data-rd-ajuste-alertas-ico>
                        <path d="M18 8a6 6 0 10-12 0c0 6-2 7-2 7h16s-2-1-2-7"/>
                        <path d="M10.3 20a2 2 0 003.4 0"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit" id="rd-ajuste-alertas-tit"
                          data-rd-ajuste-alertas-txt>Alertas visuales activadas</span>
                    <span class="rd-nav-sub">Tarjeta flotante al llegar un cambio</span>
                </span>
                <span class="rd-ajuste-estado" aria-hidden="true">
                    <span class="rd-ajuste-pista"><span class="rd-ajuste-bola"></span></span>
                </span>
            </button>

            <!-- v17.47: limpieza de caché con UN toque. Antes solo se podía
                 mantener 3 s el botón de la cabecera, que en la tablet no
                 resultaba fiable. No borra la cola offline ni el rol. -->
            <button type="button" class="rd-nav-item" id="rd-btn-limpiar-cache"
                    data-rd-limpiar-cache>
                <span class="rd-nav-ico" aria-hidden="true">
                    <svg viewBox="0 0 24 24" width="22" height="22" fill="none"
                         stroke="currentColor" stroke-width="1.9" stroke-linecap="round"
                         stroke-linejoin="round">
                        <path d="M21 12a9 9 0 11-3.2-6.9"/>
                        <path d="M21 3v6h-6"/>
                    </svg>
                </span>
                <span class="rd-nav-txt">
                    <span class="rd-nav-tit">Limpiar caché y actualizar</span>
                    <span class="rd-nav-sub">Descarga de nuevo la aplicación</span>
                </span>
            </button>
        </section>

        <!-- Pie de diagnóstico: versión activa y hora del último chequeo real
             de la compuerta. Sirve para confirmar de un vistazo, en cualquier
             tablet física, que bajó la última versión y que el ciclo corre. -->
        <div class="rd-drawer-pie">
            <span class="rd-drawer-ver" data-rd-version>v—</span>
            <span class="rd-drawer-chequeo" data-rd-chequeo>Sin verificar</span>
            <span class="rd-modo-chip" data-rd-modo-chip hidden></span>
        </div>
    </aside>

    <!-- ============================================================
         VISTA: REGISTRO DIARIO DE BOMBEO
         Página independiente. No se enlaza desde el menú, el mapa ni
         ninguna otra página: se abre solo por URL directa.
         ============================================================ -->
    <main class="rd-main" id="rd-app">

        <!-- Barra compacta de contexto: tajo, fecha y avance -->
        <header class="rd-barra" role="region" aria-label="Contexto del registro">
            <div class="rd-barra-campos">
                <label class="rd-campo">
                    <span class="rd-campo-etq">Tajo</span>
                    <select class="rd-select" data-rd-tajo aria-label="Tajo a registrar"></select>
                </label>
                <!-- Fecha y turno solo aplican al cierre de horas. En modo
                     «estado» es un reporte en vivo: no hay fecha ni turno que
                     elegir y se ocultan con `data-rd-solo-horas`. -->
                <label class="rd-campo" data-rd-solo-horas>
                    <span class="rd-campo-etq">Fecha operativa</span>
                    <input type="date" class="rd-input" data-rd-fecha aria-label="Fecha operativa del reporte">
                </label>
                <!-- Turno de 12 h. Se precarga solo con el cálculo UTC-5; el
                     técnico puede cambiarlo si reporta un turno anterior. -->
                <label class="rd-campo rd-campo-turno" data-rd-solo-horas>
                    <span class="rd-campo-etq">Turno</span>
                    <select class="rd-select" data-rd-turno aria-label="Turno a registrar">
                        <option value="Diurno">Diurno</option>
                        <option value="Nocturno">Nocturno</option>
                    </select>
                </label>
                <!-- Resumen en vivo del tajo. Solo en modo «estado». -->
                <div class="rd-resumen-vivo" data-rd-resumen-vivo hidden
                     role="status" aria-live="polite"></div>
                <!-- Montaje en posicion vacante: solo visible en modo estado y
                     solo con el permiso PuedeGestionarMontajeYDesmontaje. -->
                <button type="button" class="rd-btn rd-btn-secundario" data-rd-montaje-acciones
                        hidden aria-label="Montar bomba en posicion vacante">
                    <i class="fas fa-plus-circle" aria-hidden="true"></i> Montar bomba
                </button>
            </div>

            <div class="rd-avance" data-rd-avance role="status" aria-live="polite" data-rd-solo-horas>
                <span class="rd-avance-num" data-rd-avance-num>0 de 0</span>
                <span class="rd-avance-etq" data-rd-avance-etq>bombas reportadas</span>
                <div class="rd-avance-barra" aria-hidden="true">
                    <span class="rd-avance-fill" data-rd-avance-fill style="width:0%"></span>
                </div>
            </div>

            <!-- Marca discreta de solo lectura: se ve de un vistazo que esta
                 vista no permite guardar, sin ocupar espacio extra. -->
            <span class="rd-modo-chip" data-rd-modo-chip hidden>
                <i class="fas fa-lock" aria-hidden="true"></i>
                <span>Solo lectura</span>
            </span>
        </header>

        <!-- Estados de la vista.
             El aviso «Cargando configuración y registros…» se retiró: era una
             caja de texto que aparecía, empujaba el contenido y desaparecía,
             produciendo salto de layout en cada arranque. En su lugar cada
             vista pinta su propio esqueleto (`data-rd-esqueleto`), con el
             MISMO tamaño que el contenido real, así el reemplazo es atómico y
             no mueve nada. `data-rd-cargando` se conserva como marcador de
             estado para el código (oculto y sin texto). -->
        <div class="rd-estado rd-estado-cargando" data-rd-cargando hidden aria-hidden="true"></div>
        <div class="rd-estado rd-estado-error" data-rd-error hidden></div>
        <div class="rd-estado rd-estado-vacio" data-rd-vacio hidden></div>

        <!-- Diagrama operativo -->
        <section class="rd-diagrama" data-rd-diagrama hidden aria-label="Diagrama operativo del tajo">
            <div class="rd-leyenda-barra">
                <div class="rd-leyenda-bloque">
                    <div class="rd-leyenda-grupo">
                        <span class="rd-leyenda-tit">Estado operativo:</span>
                        <span class="rd-leyenda-item"><i class="rd-dot rd-dot-operativo"></i>Operativo</span>
                        <span class="rd-leyenda-item"><i class="rd-dot rd-dot-standby"></i>Standby</span>
                        <span class="rd-leyenda-item"><i class="rd-dot rd-dot-down"></i>Down</span>
                        <span class="rd-leyenda-item"><i class="rd-dot rd-dot-proceso"></i>En proceso</span>
                    </div>
                    <span class="rd-leyenda-sep" aria-hidden="true"></span>
                    <!-- Leyenda de CAPTURA. Se mantiene en los DOS modos: en
                         «Reportar estado» sirve para saber si ya se reportó el
                         cierre del turno. La marca «○ Pendiente» de cada
                         tarjeta sí se oculta en modo estado (ahí no hay que
                         cumplir un reporte diario por bomba). -->
                    <div class="rd-leyenda-grupo">
                        <span class="rd-leyenda-tit">Captura:</span>
                        <span class="rd-pill rd-pill-reportada"><i aria-hidden="true">✓</i> Reportada</span>
                        <span class="rd-pill rd-pill-cola"><i aria-hidden="true">⏳</i> En cola</span>
                        <span class="rd-pill rd-pill-pendiente"><i aria-hidden="true">○</i> Pendiente</span>
                    </div>
                </div>
            </div>
            <div class="rd-lienzo" data-rd-lienzo>
                <svg class="rd-svg" data-rd-svg role="img"
                     aria-label="Esquema de líneas, bombas y flujo del tajo seleccionado"></svg>

                <!-- ESQUELETO del diagrama: misma silueta que el grafo real
                     (sumidero → 3 columnas de bombas → destino). Se retira en
                     el mismo frame en que se pinta el SVG real. -->
                <div class="rd-esq-diagrama" data-rd-esq-diagrama aria-hidden="true">
                    <span class="rd-skeleton rd-esq-nodo"></span>
                    <div class="rd-esq-cols">
                        <div class="rd-esq-bomba">
                            <div class="rd-esq-bomba-top">
                                <span class="rd-skeleton rd-esq-pill"></span>
                            </div>
                            <span class="rd-skeleton rd-esq-linea"></span>
                            <span class="rd-skeleton rd-esq-linea is-corta"></span>
                        </div>
                        <div class="rd-esq-bomba">
                            <div class="rd-esq-bomba-top">
                                <span class="rd-skeleton rd-esq-pill"></span>
                            </div>
                            <span class="rd-skeleton rd-esq-linea"></span>
                            <span class="rd-skeleton rd-esq-linea is-corta"></span>
                        </div>
                        <div class="rd-esq-bomba">
                            <div class="rd-esq-bomba-top">
                                <span class="rd-skeleton rd-esq-pill"></span>
                            </div>
                            <span class="rd-skeleton rd-esq-linea"></span>
                            <span class="rd-skeleton rd-esq-linea is-corta"></span>
                        </div>
                    </div>
                    <span class="rd-skeleton rd-esq-nodo"></span>
                </div>

                <!-- Zoom flotante dentro del canvas: no roba altura util.
                     Se oculta con `is-oculto` mientras el puntero interactua
                     con el diagrama para no tapar los nodos. -->
                <div class="rd-zoom-float" data-rd-zoom-float>
                    <button type="button" data-rd-zoom="in" title="Acercar"
                            aria-label="Acercar">
                        <i class="fas fa-plus" aria-hidden="true"></i>
                    </button>
                    <button type="button" data-rd-zoom="out" title="Alejar"
                            aria-label="Alejar">
                        <i class="fas fa-minus" aria-hidden="true"></i>
                    </button>
                    <button type="button" data-rd-zoom="reset" class="rd-zoom-centrar"
                            title="Centrar diagrama" aria-label="Centrar diagrama">
                        <svg viewBox="0 0 24 24" aria-hidden="true" focusable="false">
                            <circle cx="12" cy="12" r="7" fill="none" stroke="currentColor"
                                    stroke-width="1.9"/>
                            <circle cx="12" cy="12" r="2.3" fill="currentColor"/>
                            <path d="M12 1.6v4.2M12 18.2v4.2M1.6 12h4.2M18.2 12h4.2"
                                  stroke="currentColor" stroke-width="1.9"
                                  stroke-linecap="round" fill="none"/>
                        </svg>
                    </button>
                    <span class="rd-zoom-nivel" data-rd-zoom-nivel>100%</span>
                </div>
            </div>
        </section>

        <!-- ============================================================
             MODO MATRIZ (?modo=matriz) — Reporte Base Monitoreo: panorámica
             tipo tablero de monitoreo. Todos los tajos en una sola pantalla:
             cada tarjeta muestra sus líneas arriba (teñidas por el estado
             DERIVADO de la línea) y las bombas abajo como bloques de 3 dígitos.
             Se rellena en JS con `pintarMatriz()`. Sin scroll en 1024×768.
             ============================================================ -->
        <section class="rd-matriz" data-rd-matriz hidden aria-label="Reporte Base Monitoreo de todos los tajos">
            <!-- TODO en UNA fila: subtítulo, filtros MD3, píldoras de estado y
                 hora de lectura. NO se repite el título «Reporte Base
                 Monitoreo»: ya lo muestra la barra superior de la app. -->
            <header class="rd-matriz-head rd-matriz-head-unico">
                <!-- El subtítulo «Monitoreo general de bombeo» se retiró: la
                     barra superior ya dice «Reporte Base Monitoreo» y el
                     subtítulo solo gastaba una fila de alto en la vista que más
                     espacio necesita. La barra de filtros ahora encabeza el
                     panel. -->

                <!-- DOS GRUPOS con `display: contents` en escritorio.
                     En pantallas anchas los hijos participan del flex del
                     header exactamente como antes (cero regresión); en tablet
                     y móvil vertical los grupos se convierten en grid/flex y
                     reordenan la barra en dos filas compactas. -->
                <div class="rd-fil-fila">
                <!-- FILTROS DEL PANEL con la MISMA anatomía que los campos de
                     captura (`TAJO`, `FECHA OPERATIVA`, `TURNO`): etiqueta
                     superior en mayúsculas + caja de 38 px con borde suave.
                     Sin iconos dentro del control: el calendario lo pone el
                     navegador una sola vez, a la derecha. -->
                <label class="rd-campo rd-campo-panel" title="Filtrar por tajo">
                    <span class="rd-campo-etq">Tajo</span>
                    <select class="rd-select" data-rd-fil-tajo
                            aria-label="Filtrar por tajo">
                        <option value="">Todos</option>
                    </select>
                </label>

                <label class="rd-campo rd-campo-panel" title="Filtrar por bomba">
                    <span class="rd-campo-etq">Bomba</span>
                    <select class="rd-select" data-rd-fil-bomba
                            aria-label="Filtrar por bomba">
                        <option value="">Todas</option>
                    </select>
                </label>

                <label class="rd-campo rd-campo-panel rd-fil-fecha" title="Corte histórico: estado al cierre de esa fecha">
                    <span class="rd-campo-etq">Fecha</span>
                    <input type="date" class="rd-input" data-rd-fil-fecha
                           aria-label="Corte histórico por fecha">
                </label>

                <!-- ETIQUETA DE CORTE HISTÓRICO: retirada de la barra. La fecha
                     ya se ve en el propio filtro FECHA de al lado, y el chip
                     solo duplicaba el dato ocupando una fila entera. El modo
                     corte se sigue comunicando con el color de las celdas y con
                     el mensaje del historial. El nodo se conserva oculto para
                     no romper `pintarEstadoCorte()`. -->
                <span class="rd-corte-chip" data-rd-corte-chip hidden
                      aria-hidden="true" style="display:none">
                    <span data-rd-corte-txt></span>
                </span>
                </div>

                <div class="rd-fil-resumen">
                <button type="button" class="rd-md3-limpiar" data-rd-fil-limpiar hidden>
                    <span aria-hidden="true">&times;</span> Limpiar
                </button>

                <div class="rd-matriz-filtros" role="group" aria-label="Filtro rápido por estado">
                    <button type="button" class="rd-matriz-chip is-activo" data-rd-matriz-filtro="">
                        <span class="rd-matriz-chip-etq">Todas</span>
                        <span class="rd-matriz-chip-num" data-rd-matriz-total></span>
                    </button>
                    <button type="button" class="rd-matriz-chip" data-rd-matriz-filtro="operativo">
                        <i class="rd-matriz-chip-dot" style="background:#1f9d6b" aria-hidden="true"></i>
                        <span class="rd-matriz-chip-etq">Operativas</span>
                        <span class="rd-matriz-chip-num" data-rd-matriz-num-operativo></span>
                    </button>
                    <button type="button" class="rd-matriz-chip" data-rd-matriz-filtro="standby">
                        <i class="rd-matriz-chip-dot" style="background:#e0a800" aria-hidden="true"></i>
                        <span class="rd-matriz-chip-etq">Standby</span>
                        <span class="rd-matriz-chip-num" data-rd-matriz-num-standby></span>
                    </button>
                    <button type="button" class="rd-matriz-chip" data-rd-matriz-filtro="down">
                        <i class="rd-matriz-chip-dot" style="background:#c73143" aria-hidden="true"></i>
                        <span class="rd-matriz-chip-etq">Down</span>
                        <span class="rd-matriz-chip-num" data-rd-matriz-num-down></span>
                    </button>
                    <!-- v17.53: «Sin clasificar» = bombas cuyo estado no es
                         Operativo/Standby/Down (clase «otro», p. ej. 5000339).
                         Cierra la suma de los indicadores: 29+9+6+1 = 45. -->
                    <button type="button" class="rd-matriz-chip" data-rd-matriz-filtro="otro">
                        <i class="rd-matriz-chip-dot" style="background:#8a9aad" aria-hidden="true"></i>
                        <span class="rd-matriz-chip-etq">Sin clasificar</span>
                        <span class="rd-matriz-chip-num" data-rd-matriz-num-otro></span>
                    </button>
                    <!-- «No reportado»: solo se ve con una FECHA histórica
                         filtrada. Cuenta las bombas sin ningún registro en ese
                         día, que en la matriz van en gris muy claro. -->
                    <button type="button" class="rd-matriz-chip is-noreportado"
                            data-rd-matriz-filtro="noreportado"
                            data-rd-matriz-chip-noreportado hidden>
                        <i class="rd-matriz-chip-dot" style="background:#cbd5e1" aria-hidden="true"></i>
                        <span class="rd-matriz-chip-etq">No reportado</span>
                        <span class="rd-matriz-chip-num" data-rd-matriz-num-noreportado></span>
                    </button>
                </div>

                <!-- Hora de la última lectura real: prueba visual de que el
                     dato está fresco. El sonido vive en el drawer, «Ajustes». -->
                <span class="rd-matriz-actualizado" data-rd-matriz-actualizado
                      role="status" aria-live="polite">Sin lectura</span>
                </div>
            </header>

            <!-- Reparto ~80 % matriz / ~20 % historial.
                 En escritorio y tablet horizontal van lado a lado; en tablet
                 vertical y móvil se apilan (matriz arriba, historial debajo). -->
            <div class="rd-matriz-layout">
                <div class="rd-matriz-panel">
                    <!-- ESQUELETO DE ARRANQUE: 6 tarjetas (5 tajos + una ancha)
                         con la MISMA altura que las reales. `pintarMatriz()` lo
                         sustituye en un solo `requestAnimationFrame`. Si hay
                         caché local, se pinta el dato real desde el primer
                         frame y el esqueleto nunca llega a verse. -->
                    <div class="rd-matriz-grid" data-rd-matriz-grid>
                        <article class="rd-matriz-tajo rd-esq-tajo" aria-hidden="true">
                            <header class="rd-matriz-tajo-head">
                                <span class="rd-skeleton rd-esq-titulo"></span>
                                <span class="rd-skeleton rd-esq-mini"></span>
                            </header>
                            <div class="rd-matriz-matriz" style="--cols:3">
                                <div class="rd-matriz-heads">
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                </div>
                                <div class="rd-matriz-cols">
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                </div>
                            </div>
                        </article>
                        <article class="rd-matriz-tajo rd-esq-tajo" aria-hidden="true">
                            <header class="rd-matriz-tajo-head">
                                <span class="rd-skeleton rd-esq-titulo"></span>
                                <span class="rd-skeleton rd-esq-mini"></span>
                            </header>
                            <div class="rd-matriz-matriz" style="--cols:3">
                                <div class="rd-matriz-heads">
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                </div>
                                <div class="rd-matriz-cols">
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                </div>
                            </div>
                        </article>
                        <article class="rd-matriz-tajo rd-esq-tajo" aria-hidden="true">
                            <header class="rd-matriz-tajo-head">
                                <span class="rd-skeleton rd-esq-titulo"></span>
                                <span class="rd-skeleton rd-esq-mini"></span>
                            </header>
                            <div class="rd-matriz-matriz" style="--cols:3">
                                <div class="rd-matriz-heads">
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                </div>
                                <div class="rd-matriz-cols">
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                </div>
                            </div>
                        </article>
                        <article class="rd-matriz-tajo rd-esq-tajo" aria-hidden="true">
                            <header class="rd-matriz-tajo-head">
                                <span class="rd-skeleton rd-esq-titulo"></span>
                                <span class="rd-skeleton rd-esq-mini"></span>
                            </header>
                            <div class="rd-matriz-matriz" style="--cols:3">
                                <div class="rd-matriz-heads">
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                </div>
                                <div class="rd-matriz-cols">
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                </div>
                            </div>
                        </article>
                        <article class="rd-matriz-tajo rd-esq-tajo" data-ancho="2" aria-hidden="true">
                            <header class="rd-matriz-tajo-head">
                                <span class="rd-skeleton rd-esq-titulo"></span>
                                <span class="rd-skeleton rd-esq-mini"></span>
                            </header>
                            <div class="rd-matriz-matriz" style="--cols:6">
                                <div class="rd-matriz-heads">
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                    <span class="rd-skeleton rd-esq-lhead"></span>
                                </div>
                                <div class="rd-matriz-cols">
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                    <div class="rd-matriz-col">
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                        <span class="rd-skeleton rd-esq-celda"></span>
                                    </div>
                                </div>
                            </div>
                        </article>
                    </div>
                </div>

                <!-- HISTORIAL DE ESTADOS: qué cambió, cuándo y por qué.
                     Lee `BomBitacoraEstados` (append-only) y la cola offline.
                     Se rellena en JS con `refrescarBitacora()`.
                     v17.53: en escritorio es una columna fija (≈340–390 px); en
                     tablet/móvil se convierte en panel deslizante desde la
                     derecha, con fondo oscuro, abierto desde el botón
                     «Historial» de la cabecera. -->
                <div class="rd-bit-velo" data-rd-bit-velo hidden></div>
                <aside class="rd-bit" data-rd-bitacora
                       aria-label="Historial de estados">
                    <header class="rd-bit-head">
                        <h3 class="rd-bit-titulo">Historial de estados</h3>
                        <span class="rd-bit-cuenta" data-rd-bit-cuenta></span>
                        <button type="button" class="rd-bit-cerrar" data-rd-bit-cerrar
                                aria-label="Cerrar historial">
                            <i class="fas fa-times" aria-hidden="true"></i>
                        </button>
                    </header>

                    <div class="rd-bit-filtros" role="group" aria-label="Filtro del historial">
                        <button type="button" class="rd-bit-chip is-activo"
                                data-rd-bit-filtro="">Todos</button>
                        <button type="button" class="rd-bit-chip" data-rd-bit-filtro="operativo">
                            <i class="rd-bit-dot" style="background:#30903a" aria-hidden="true"></i>Operativo
                        </button>
                        <button type="button" class="rd-bit-chip" data-rd-bit-filtro="down">
                            <i class="rd-bit-dot" style="background:#dc2626" aria-hidden="true"></i>Down
                        </button>
                        <button type="button" class="rd-bit-chip" data-rd-bit-filtro="standby">
                            <i class="rd-bit-dot" style="background:#eab308" aria-hidden="true"></i>Standby
                        </button>
                        <button type="button" class="rd-bit-chip is-bomba" data-rd-bit-bomba hidden
                                title="Quitar el filtro por bomba">
                            <span data-rd-bit-bomba-txt></span>
                            <span class="rd-bit-x" aria-hidden="true">&times;</span>
                        </button>
                    </div>

                    <!-- ESQUELETO del historial: 4 eventos con dos líneas de
                         ancho variable. Se sustituye en el mismo pintado que la
                         matriz. -->
                    <div class="rd-bit-aviso" data-rd-bit-aviso hidden></div>

                    <div class="rd-bit-feed" data-rd-bit-feed>
                        <div class="rd-esq-ev" aria-hidden="true">
                            <span class="rd-skeleton" style="width:72%;height:11px"></span>
                            <span class="rd-skeleton" style="width:48%;height:11px"></span>
                        </div>
                        <div class="rd-esq-ev" aria-hidden="true">
                            <span class="rd-skeleton" style="width:64%;height:11px"></span>
                            <span class="rd-skeleton" style="width:56%;height:11px"></span>
                        </div>
                        <div class="rd-esq-ev" aria-hidden="true">
                            <span class="rd-skeleton" style="width:80%;height:11px"></span>
                            <span class="rd-skeleton" style="width:40%;height:11px"></span>
                        </div>
                        <div class="rd-esq-ev" aria-hidden="true">
                            <span class="rd-skeleton" style="width:58%;height:11px"></span>
                            <span class="rd-skeleton" style="width:66%;height:11px"></span>
                        </div>
                    </div>
                </aside>
            </div>

            <!-- v17.53: leyenda y totales al pie de la matriz (los rellena JS
                 con los datos reales: marcas E/D, «Sin posición» y
                 «n tajos · m bombas únicas»). -->
            <div class="rd-matriz-pie" data-rd-matriz-pie hidden>
                <span class="rd-matriz-pie-leyenda">
                    <b>E</b> Eléctrica · <b>D</b> Diésel · <span data-rd-matriz-pie-sinpos>— Sin posición</span>
                </span>
                <span class="rd-matriz-pie-totales" data-rd-matriz-pie-totales></span>
            </div>

            <!-- Detalle rápido de una celda (código, tajo, línea, estado,
                 motivo y acciones). Se llena en JS. -->
            <div class="rd-matriz-pop" data-rd-matriz-pop hidden role="dialog"
                 aria-modal="true" aria-labelledby="rd-matriz-pop-tit">
                <div class="rd-matriz-pop-caja" data-rd-matriz-pop-caja></div>
            </div>
        </section>
    <!-- ================================================================
         NOTIFICACIONES OPERATIVAS FLOTANTES (estilo SweetAlert2)
         -----------------------------------------------------------------
         Contenedor INDEPENDIENTE del historial: aparece por encima de la
         interfaz, arriba a la derecha, debajo del encabezado y los filtros.
         No bloquea la interacción (pointer-events solo en las tarjetas) ni
         oscurece la pantalla. La más reciente va ARRIBA. Solo se cierran
         con «Entendido»: no hay autocierre.
         ================================================================ -->
    <aside class="rd-alerta" id="rd-alerta" hidden
           aria-label="Notificaciones Down pendientes">
        <header class="rd-alerta-head">
            <i class="fas fa-bell rd-alerta-campana" aria-hidden="true"></i>
            <span class="rd-alerta-contador" data-rd-alerta-contador>Down pendientes</span>
            <button type="button" class="rd-alerta-todas" data-rd-alerta-todas
                    aria-label="Marcar todas como vistas" title="Marcar todas como vistas">
                <i class="fas fa-check-double" aria-hidden="true"></i><span data-rd-alerta-todas-n>0</span>
            </button>
            <button type="button" class="rd-alerta-min" data-rd-alerta-min
                    aria-label="Minimizar notificaciones" aria-expanded="true"
                    title="Minimizar">
                <i class="fas fa-chevron-up" aria-hidden="true"></i>
            </button>
        </header>
        <div class="rd-alerta-lista" data-rd-alerta-lista></div>
    </aside>

    <!-- Avisos TEMPORALES (v17.52): cambios informativos (Operativo, Standby,
         En proceso, otros) que no requieren confirmación. Se muestran unos
         segundos y desaparecen solos; nunca se almacenan. -->
    <div class="rd-alerta-temp" id="rd-alerta-temp" hidden
         aria-live="polite" aria-label="Avisos de cambio de estado"></div>

    </main>

    <!-- Ventana emergente de registro por bomba.
         Se construye en JS; el contenedor va vacio en el HTML. -->
    <div class="rd-modal" data-rd-modal hidden role="dialog" aria-modal="true"
         aria-labelledby="rd-modal-titulo"></div>

    <!-- ============================================================
         Modal inferior de instalación PWA (solo en navegador web)
         Nunca se muestra si la app ya está abierta en modo standalone.
         ============================================================ -->
    <div class="rd-instalar-modal" id="rd-instalar-modal" hidden role="dialog"
         aria-modal="false" aria-labelledby="rd-instalar-tit">
        <div class="rd-instalar-caja">
            <span class="rd-instalar-icono" aria-hidden="true">
                <img src="../img/pwa-192.png" alt="" width="44" height="44">
            </span>
            <div class="rd-instalar-txt">
                <strong id="rd-instalar-tit">Instala Bombeo RD</strong>
                <p data-rd-instalar-desc>Accede más rápido desde tu tableta y guarda
                    reportes aunque se caiga el Wi-Fi</p>
            </div>
            <div class="rd-instalar-acc">
                <button type="button" class="rd-instalar-no" data-rd-instalar-no>Ahora no</button>
                <button type="button" class="rd-instalar-si" data-rd-instalar-si>Instalar</button>
            </div>
        </div>
    </div>

    <!-- Aviso de cierre de sesion por cambio de turno (Etapa 1).
         Aparece 5 minutos antes con cuenta regresiva real. Se puede MINIMIZAR
         pero no CANCELAR ni APLAZAR el cierre obligatorio. -->
    <div class="rd-cierre" id="rd-cierre" hidden role="dialog" aria-modal="false"
         aria-labelledby="rd-cierre-tit" aria-live="assertive">
        <div class="rd-cierre-caja">
            <div class="rd-cierre-head">
                <i class="fas fa-clock" aria-hidden="true"></i>
                <strong class="rd-cierre-tit" id="rd-cierre-tit">Cierre de sesión por cambio de turno</strong>
                <button type="button" class="rd-cierre-min" data-rd-cierre-min
                        aria-label="Minimizar aviso de cierre" aria-expanded="true">
                    <i class="fas fa-chevron-up" aria-hidden="true"></i>
                </button>
            </div>
            <div class="rd-cierre-cuerpo">
                <p class="rd-cierre-usuario"><span>Usuario conectado:</span>
                    <strong data-rd-cierre-usuario>—</strong></p>
                <p class="rd-cierre-msg" data-rd-cierre-msg></p>
                <p class="rd-cierre-reloj"><span>Tiempo restante:</span>
                    <strong data-rd-cierre-reloj>05:00</strong></p>
            </div>
        </div>
    </div>

    <!-- Bloqueo tras el cierre obligatorio por cambio de turno.
         NO hay selector de nombres: la identidad real la controla Microsoft
         Entra ID. Al vencer el turno se invalida la sesion operativa y el
         boton lleva al cierre de sesion nativo de SharePoint Online
         (_layouts/15/SignOut.aspx), que termina la sesion de Microsoft 365 en
         este navegador para que el operador entrante inicie con su cuenta.
         La invalidacion persiste en localStorage: recargar no desbloquea. -->
    <div class="rd-bloqueo" id="rd-bloqueo" hidden role="alertdialog" aria-modal="true"
         aria-labelledby="rd-bloqueo-tit">
        <div class="rd-bloqueo-caja">
            <i class="fas fa-lock rd-bloqueo-ico" aria-hidden="true"></i>
            <h2 class="rd-bloqueo-tit" id="rd-bloqueo-tit">Tu turno ha finalizado</h2>
            <p class="rd-bloqueo-msg" data-rd-bloqueo-msg>La sesión operativa ha terminado.
                El operador entrante debe iniciar sesión con su cuenta corporativa
                para continuar.</p>
            <p class="rd-bloqueo-saliente">Operador saliente:
                <strong data-rd-bloqueo-saliente>—</strong></p>
            <p class="rd-bloqueo-err" data-rd-bloqueo-err hidden role="alert"></p>
            <button type="button" class="rd-bloqueo-btn" data-rd-bloqueo-btn>
                <i class="fas fa-sign-in-alt" aria-hidden="true"></i> Iniciar sesión
            </button>
        </div>
    </div>

    <!-- Toast propio de la vista (funciona con y sin conexión).
         Es la CONFIRMACIÓN de guardado: aparece abajo a la derecha, con una
         barra de progreso que lo cierra sola. Sustituye al aviso que antes
         quedaba pegado mientras el modal seguía pensando. -->
    <div class="rd-toast" id="rd-toast" hidden role="status" aria-live="polite">
        <i class="rd-toast-icono" aria-hidden="true"></i>
        <span data-rd-toast-txt></span>
        <button type="button" class="rd-toast-cerrar" data-rd-toast-cerrar
                aria-label="Cerrar aviso">
            <i class="fas fa-times" aria-hidden="true"></i>
        </button>
        <span class="rd-toast-progreso" aria-hidden="true"></span>
    </div>

    <!-- Velo de progreso del guardado: cubre el modal mientras SharePoint
         confirma. Evita que la persona toque otra vez el botón y deja claro
         que el envío está en curso. -->
    <div class="rd-guardando" id="rd-guardando" hidden role="alert" aria-live="assertive">
        <div class="rd-guardando-caja">
            <span class="rd-guardando-spin" aria-hidden="true"></span>
            <span class="rd-guardando-txt" data-rd-guardando-txt>Guardando registro…</span>
        </div>
    </div>

    <!-- ============================================================
         PANEL DE ADMINISTRACIÓN (solo Administradores)
         Centro de configuración con navegación lateral vertical agrupada
         por propósito (Control de acceso / Operación / Configuración).
         Lo monta js/panel-admin.js; el botón que lo abre solo aparece si
         el rol resuelto de la sesión es Administrador.
         ============================================================ -->
    <div class="rd-admin-modal" id="rd-admin-modal" hidden role="dialog"
         aria-modal="true" aria-labelledby="rd-admin-titulo">
        <div class="rd-admin-caja">
            <header class="rd-admin-head">
                <div class="rd-admin-head-txt">
                    <span class="rd-admin-head-ico" aria-hidden="true">
                        <i class="fas fa-cog"></i>
                    </span>
                    <div>
                        <h2 id="rd-admin-titulo">Administración</h2>
                        <p>Sistema de Bombeo · Centro de configuración</p>
                    </div>
                </div>
                <button type="button" class="rd-admin-cerrar" data-admin-cerrar
                        aria-label="Cerrar administración">
                    <i class="fas fa-times" aria-hidden="true"></i>
                </button>
            </header>
            <div class="rd-admin-shell">
                <button type="button" class="rd-admin-nav-toggle" id="rd-admin-nav-toggle"
                        aria-controls="rd-admin-tabs" aria-expanded="true"
                        aria-label="Mostrar u ocultar secciones de administración">
                    <i class="fas fa-bars" aria-hidden="true"></i>
                    <span class="rd-admin-nav-toggle-txt" id="rd-admin-nav-toggle-txt">Secciones</span>
                </button>
                <nav class="rd-admin-nav" id="rd-admin-tabs"
                     aria-label="Secciones de administración"></nav>
                <div class="rd-admin-cuerpo" id="rd-admin-cuerpo"></div>
            </div>
        </div>
    </div>

    <script src="../lib/jquery/jquery.min.js"></script>
    <script src="../lib/bootstrap/bootstrap.bundle.min.js"></script>
    <script src="../lib/sweetalert2/sweetalert2.all.min.js"></script>
    <script src="../js/confirmar.js?v=17.77"></script>
    <!-- Three.js LOCAL. Se usa solo en el visor 3D de esta vista; ninguna
         otra pagina lo carga. Sin CDN: el sitio debe funcionar en la red
         corporativa sin salida a Internet. -->
    <script src="../lib/three/three.min.js"></script>
    <script src="../js/config.js?v=17.77"></script>
    <script src="../js/env.js?v=17.77"></script>
    <script src="../js/montaje-core.js?v=17.77"></script>
    <script src="../js/montaje-repo.js?v=17.77"></script>
    <script src="../js/sharepoint-api.js?v=17.77"></script>
    <script src="../js/panel-montaje.js?v=17.77"></script>
    <!-- Script EXCLUSIVO de esta vista. No lo carga ninguna otra página. -->
    <script src="../js/menu-global.js?v=17.77"></script>
    <script src="../js/registro-diario.js?v=17.77"></script>
    <!-- Panel de administración. Depende de SPApi y de la vista. -->
    <script src="../js/panel-admin.js?v=17.77"></script>
</body>
</html>
