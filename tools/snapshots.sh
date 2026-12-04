#!/usr/bin/env bash
# ============================================================
# SNAPSHOTS LOCALES — copias de seguridad sin Git (Linux / macOS)
# ------------------------------------------------------------
# Crea copias .zip fechadas de la intranet, conserva las ultimas N
# y puede vigilar cambios para hacer una copia automatica.
#
# NO es codigo de la aplicacion: es tooling de desarrollo.
# No requiere npm, build ni dependencias: usa zip/tar del sistema.
#
#   ./tools/snapshots.sh snap              copia del codigo (rapida)
#   ./tools/snapshots.sh snap --completo   copia completa (incluye lib e img)
#   ./tools/snapshots.sh snap "nota"       copia con nota en el nombre
#   ./tools/snapshots.sh list              lista las copias
#   ./tools/snapshots.sh restore <zip>     restaura en _restore-<fecha>/
#   ./tools/snapshots.sh prune [n]         conserva solo las n mas recientes
#   ./tools/snapshots.sh watch             vigila cambios y copia solo
#
# Equivalente en Windows: tools\snapshot.bat / tools\vigilar-cambios.bat
# ============================================================
set -u

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
SNAP_DIR="$ROOT/snapshots"
KEEP="${SNAP_KEEP:-20}"          # copias a conservar
WATCH_SECONDS="${SNAP_WATCH:-5}" # cada cuanto revisa cambios

# Carpetas que nunca entran en una copia (ni completa ni rapida)
EXCLUDE_DIRS="snapshots .git node_modules .vscode _restore-*"
# Ademas, el modo rapido omite las carpetas vendorizadas y las imagenes:
# no cambian con el codigo y son el 90% del tamano.
CODE_EXCLUDE_DIRS="lib img"

# Extensiones del "codigo" (modo rapido): HTML, CSS, JS, datos y docs
CODE_EXT=(html css js json geojson md txt)

mkdir -p "$SNAP_DIR"

# ---------- utilidades ----------
timestamp() { date +"%Y%m%d-%H%M%S"; }

# Lista de archivos del modo codigo, en rutas relativas a ROOT.
code_files() {
    local find_excl=()
    for d in $EXCLUDE_DIRS $CODE_EXCLUDE_DIRS; do
        [ "$d" = "_restore-*" ] && continue
        find_excl+=(-path "./$d" -prune -o)
    done
    local ext_expr=()
    local first=1
    for e in "${CODE_EXT[@]}"; do
        if [ $first -eq 1 ]; then ext_expr+=(-name "*.$e"); first=0
        else ext_expr+=(-o -name "*.$e"); fi
    done
    ( cd "$ROOT" && find . "${find_excl[@]}" \( -name '_restore-*' -prune \) -o \
        -type f \( "${ext_expr[@]}" \) -print | sed 's|^\./||' | sort )
}

manifest_text() {
    local modo="$1" nota="$2" n="$3"
    printf 'Intranet Gerencia de Activos Electricos\n'
    printf 'Copia: %s\n' "$(date '+%Y-%m-%d %H:%M:%S')"
    printf 'Modo: %s\n' "$modo"
    printf 'Archivos: %s\n' "$n"
    [ -n "$nota" ] && printf 'Nota: %s\n' "$nota"
    printf '\n--- Contenido ---\n'
}

# ---------- comandos ----------
cmd_snap() {
    local completo=0 nota=""
    for arg in "$@"; do
        case "$arg" in
            --completo|-f) completo=1 ;;
            *) [ -z "$nota" ] && nota="$arg" ;;
        esac
    done

    local sufijo=""
    [ -n "$nota" ] && sufijo="_$(printf '%s' "$nota" | tr ' ' '-' | tr -cd '[:alnum:]-_' | cut -c1-32)"
    local dest="$SNAP_DIR/energia_$(timestamp)${sufijo}.zip"

    local tmp; tmp="$(mktemp -d)"
    local n=0

    if [ "$completo" -eq 1 ]; then
        ( cd "$ROOT" && zip -rq "$dest" . -x "snapshots/*" ".git/*" "node_modules/*" ".vscode/*" "_restore-*/*" ) || { rm -rf "$tmp"; echo "ERROR: no se pudo crear la copia"; return 1; }
        n=$(unzip -Z1 "$dest" | grep -vc '/$')
        {
            manifest_text "COMPLETA (codigo + lib + img)" "$nota" "$n"
            unzip -Z1 "$dest" | grep -v '/$'
        } > "$tmp/_SNAPSHOT.txt"
    else
        code_files > "$tmp/files.txt"
        n=$(wc -l < "$tmp/files.txt" | tr -d ' ')
        if [ "$n" -eq 0 ]; then rm -rf "$tmp"; echo "ERROR: no se encontraron archivos de codigo"; return 1; fi
        ( cd "$ROOT" && zip -q "$dest" -@ < "$tmp/files.txt" ) || { rm -rf "$tmp"; echo "ERROR: no se pudo crear la copia"; return 1; }
        {
            manifest_text "CODIGO (html/css/js/datos/docs)" "$nota" "$n"
            cat "$tmp/files.txt"
        } > "$tmp/_SNAPSHOT.txt"
    fi

    ( cd "$tmp" && zip -qj "$dest" _SNAPSHOT.txt )
    rm -rf "$tmp"

    local size; size=$(du -h "$dest" | cut -f1)
    echo "OK  Copia creada: snapshots/$(basename "$dest")  ($n archivos, $size)"
    cmd_prune "$KEEP" quiet
}

cmd_list() {
    local files
    files=$(ls -1t "$SNAP_DIR"/*.zip 2>/dev/null) || { echo "Todavia no hay copias."; return 0; }
    echo "Copias en $SNAP_DIR (mas reciente primero):"
    printf '%-4s %-22s %-8s %s\n' "#" "FECHA" "TAMANO" "ARCHIVO"
    local i=0
    while IFS= read -r f; do
        i=$((i + 1))
        printf '%-4s %-22s %-8s %s\n' "$i" "$(date -r "$f" '+%Y-%m-%d %H:%M')" "$(du -h "$f" | cut -f1)" "$(basename "$f")"
    done <<< "$files"
    echo
    echo "Total: $i copias · se conservan las ultimas $KEEP"
}

cmd_prune() {
    local keep="${1:-$KEEP}" silencioso="${2:-}"
    local files total i=0 borradas=0
    files=$(ls -1t "$SNAP_DIR"/*.zip 2>/dev/null) || return 0
    total=$(printf '%s\n' "$files" | wc -l | tr -d ' ')
    while IFS= read -r f; do
        i=$((i + 1))
        if [ "$i" -gt "$keep" ]; then
            rm -f "$f"
            borradas=$((borradas + 1))
            [ -z "$silencioso" ] && echo "Eliminada: $(basename "$f")"
        fi
    done <<< "$files"
    [ -z "$silencioso" ] && echo "Depuracion: $total copias -> $keep conservadas, $borradas eliminadas."
}

cmd_restore() {
    local zip="$1"
    [ -z "$zip" ] && { echo "Uso: ./tools/snapshots.sh restore snapshots/energia_XXXX.zip"; return 1; }
    [ -f "$zip" ] || zip="$SNAP_DIR/$zip"
    [ -f "$zip" ] || { echo "ERROR: no existe $1"; return 1; }
    local dest="$ROOT/_restore-$(basename "${zip%.zip}")"
    mkdir -p "$dest"
    unzip -qo "$zip" -d "$dest" || { echo "ERROR: no se pudo extraer"; return 1; }
    echo "OK  Copia restaurada en: $dest"
    echo "    Revisa el contenido y copia los archivos que necesites sobre el proyecto."
    echo "    (No se sobrescribe nada automaticamente, para no perder trabajo.)"
}

cmd_watch() {
    echo "Vigilando cambios cada ${WATCH_SECONDS}s. Se copia el CODIGO automaticamente."
    echo "Carpeta: $SNAP_DIR   (conserva $KEEP)   Ctrl+C para salir."
    local stamp; stamp="$(mktemp)"
    local find_excl=()
    for d in $EXCLUDE_DIRS; do
        [ "$d" = "_restore-*" ] && continue
        find_excl+=(-path "./$d" -prune -o)
    done
    for d in $CODE_EXCLUDE_DIRS; do find_excl+=(-path "./$d" -prune -o); done

    # linea base: lo que ya existia no cuenta como cambio
    ( cd "$ROOT" && find . "${find_excl[@]}" -type f -newer "$stamp" -print -quit >/dev/null 2>&1 ) || true

    while true; do
        sleep "$WATCH_SECONDS"
        local cambios
        cambios=$( cd "$ROOT" && find . "${find_excl[@]}" -type f -newer "$stamp" \
            \( -name '*.html' -o -name '*.css' -o -name '*.js' -o -name '*.json' \
               -o -name '*.geojson' -o -name '*.md' \) -print -quit 2>/dev/null )
        if [ -n "$cambios" ]; then
            sleep 2   # deja terminar de guardar el editor
            echo "[$(date '+%H:%M:%S')] Cambio detectado en ${cambios#./} -> creando copia"
            cmd_snap "auto" >/dev/null
            touch "$stamp"
            ls -1t "$SNAP_DIR"/*.zip 2>/dev/null | head -1 | sed 's|.*/|    |'
        fi
    done
}

cmd_help() {
    sed -n '2,20p' "${BASH_SOURCE[0]}" | sed 's/^# \{0,1\}//'
}

case "${1:-help}" in
    snap)    shift; cmd_snap "$@" ;;
    list|ls) cmd_list ;;
    prune)   shift; cmd_prune "$@" ;;
    restore) shift; cmd_restore "$@" ;;
    watch)   cmd_watch ;;
    *)       cmd_help ;;
esac
