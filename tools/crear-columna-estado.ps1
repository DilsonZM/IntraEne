# ============================================================
#  Agregar la columna EstadoActual a BomHistoricoOperacion
#  ------------------------------------------------------------
#  Y recargar las 2499 filas del libro HistoricoBombas.xlsx,
#  incluyendo el estado con el que el operador cierra el reporte.
#
#  Uso:
#     powershell -ExecutionPolicy Bypass -File tools\crear-columna-estado.ps1
#
#  Requiere sesion abierta en SharePoint (cookies del navegador
#  no sirven aquí): se pide el digest con credenciales de Windows.
#  Si el sitio pide MFA, ejecutar desde el navegador con
#  Invoke-RestMethod tras copiar el digest, o usar el bloque
#  JS de la app (js/sharepoint-api.js) desde la consola de la
#  pagina en SharePoint.
# ============================================================

param(
    [string]$SiteUrl = "https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia",
    [string]$Lista = "BomHistoricoOperacion",
    [string]$Json = "data\historico-operacion.json",
    [switch]$SoloColumna
)

$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $raiz

Write-Host "=== 1. Obtener X-RequestDigest ===" -ForegroundColor Cyan
$ctxResp = Invoke-RestMethod -Uri "$SiteUrl/_api/contextinfo" -Method Post -UseDefaultCredentials
$digest = $ctxResp.d.GetContextWebInformation.FormDigestValue
Write-Host ("Digest obtenido: {0}..." -f $digest.Substring(0, 12))

$headers = @{
    "Accept"           = "application/json;odata=verbose"
    "Content-Type"     = "application/json;odata=verbose"
    "X-RequestDigest"  = $digest
}

# --- 2. Crear la columna EstadoActual (Choice) -----------------------
Write-Host "`n=== 2. Crear columna EstadoActual ===" -ForegroundColor Cyan

$campos = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$Lista')/fields?`$select=Title,TypeAsString" -Headers @{ "Accept" = "application/json;odata=nometadata" } -UseDefaultCredentials
$existe = ($campos.value | Where-Object { $_.Title -eq "EstadoActual" }).Count -gt 0

if ($existe) {
    Write-Host "La columna EstadoActual ya existe." -ForegroundColor Yellow
}
else {
    # TypeAsString es obligatorio: FieldTypeKind solo se ignora silenciosamente.
    $body = '{"__metadata":{"type":"SP.Field"},"Title":"EstadoActual","TypeAsString":"Choice","Choices":{"results":["Operativo","Standby","Down"]},"FieldTypeKind":6}'
    $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$Lista')/fields" -Method Post -Headers $headers -Body $body -UseDefaultCredentials
    Write-Host "Columna EstadoActual creada (Choice: Operativo / Standby / Down)." -ForegroundColor Green
}

if ($SoloColumna) {
    Write-Host "`nModo -SoloColumna: no se recargan filas." -ForegroundColor Yellow
    return
}

# --- 3. Leer el JSON generado del Excel ------------------------------
Write-Host "`n=== 3. Leer JSON del Excel ===" -ForegroundColor Cyan
if (!(Test-Path $Json)) { throw "No existe $Json. Ejecuta antes tools\excel-historico-json.ps1" }
$registros = Get-Content $Json -Raw -Encoding UTF8 | ConvertFrom-Json
Write-Host ("Registros a subir: {0}" -f $registros.Count)

# --- 4. Eliminar las filas actuales ----------------------------------
Write-Host "`n=== 4. Vaciar la lista (se conserva el esquema) ===" -ForegroundColor Cyan
$items = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$Lista')/items?`$select=Id&`$top=5000" -Headers @{ "Accept" = "application/json;odata=nometadata" } -UseDefaultCredentials
$ids = @($items.value | ForEach-Object { $_.Id })
Write-Host ("Filas actuales: {0}" -f $ids.Count)

$borradas = 0
foreach ($id in $ids) {
    try {
        $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$Lista')/items($id)" -Method Post `
            -Headers @{ "X-RequestDigest" = $digest; "X-HTTP-Method" = "DELETE"; "IF-MATCH" = "*" } -UseDefaultCredentials
        $borradas = $borradas + 1
    }
    catch {
        Write-Host ("  No se pudo borrar el Id {0}: {1}" -f $id, $_.Exception.Message) -ForegroundColor Red
    }
}
Write-Host ("Filas borradas: {0}" -f $borradas)

# --- 5. Insertar las 2499 filas --------------------------------------
Write-Host "`n=== 5. Insertar filas nuevas ===" -ForegroundColor Cyan
$i = 0
$ok = 0
$err = 0
foreach ($r in $registros) {
    $i = $i + 1
    $titulo = $r.ID_Registro
    $fecha = if ($r.Fecha) { '"' + $r.Fecha + '"' } else { "null" }

    $cuerpo = '{"__metadata":{"type":"SP.Data.BomHistoricoOperacionListItem"},' +
        '"Title":"' + $titulo.Replace('"', '\"') + '",' +
        '"ID_Registro":"' + ([string]$r.ID_Registro).Replace('"', '\"') + '",' +
        '"Fecha":' + $fecha + ',' +
        '"Responsable":"' + ([string]$r.Responsable).Replace('"', '\"') + '",' +
        '"Tajo":"' + ([string]$r.Tajo).Replace('"', '\"') + '",' +
        '"Estacion":"' + ([string]$r.Estacion).Replace('"', '\"') + '",' +
        '"HorasOperacion":' + $r.HorasOperacion + ',' +
        '"HorasStandby":' + $r.HorasStandby + ',' +
        '"CodigoStandby":"' + ([string]$r.CodigoStandby).Replace('"', '\"') + '",' +
        '"HorasDown":' + $r.HorasDown + ',' +
        '"CodigoDown":"' + ([string]$r.CodigoDown).Replace('"', '\"') + '",' +
        '"RolUsuario":"' + ([string]$r.RolUsuario).Replace('"', '\"') + '",' +
        '"EstadoActual":"' + ([string]$r.EstadoActual).Replace('"', '\"') + '"}'

    try {
        $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$Lista')/items" -Method Post -Headers $headers -Body $cuerpo -UseDefaultCredentials
        $ok = $ok + 1
    }
    catch {
        $err = $err + 1
        if ($err -le 5) { Write-Host ("  Error en {0}: {1}" -f $titulo, $_.Exception.Message) -ForegroundColor Red }
    }

    if (($i % 100) -eq 0) { Write-Host ("  {0} / {1} ..." -f $i, $registros.Count) -ForegroundColor DarkGray }
}

Write-Host "`n==================================================" -ForegroundColor Cyan
Write-Host (" Insertadas : {0}" -f $ok) -ForegroundColor Green
Write-Host (" Errores    : {0}" -f $err) -ForegroundColor $(if ($err -eq 0) { "Green" } else { "Red" })
Write-Host "==================================================" -ForegroundColor Cyan
