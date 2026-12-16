# ============================================================
#  Esquema de Montaje / Desmontaje (idempotente)
#  - BomRoles: agrega PuedeGestionarMontajeYDesmontaje (Choice Si/No)
#  - BomEstaciones: agrega ClavePosicion, EstacionBombeo, BombaInstalada, ReservaOperacionId
#  - Crea (si faltan) BomAsignacionesBombas, BomMovimientosBombas, BomMovimientosIntentos
#
#  NO borra datos, NO cambia permisos nativos, NO modifica asignaciones.
#  Uso:
#    powershell -ExecutionPolicy Bypass -File tools\crear-esquema-montaje.ps1 -SoloVerificar
#    powershell -ExecutionPolicy Bypass -File tools\crear-esquema-montaje.ps1
# ============================================================
param(
    [string]$SiteUrl = "https://glencore.sharepoint.com/sites/colmnm365superintendenciaenergia",
    [switch]$SoloVerificar
)
$ErrorActionPreference = "Stop"

function Obtener-Digest {
    $ctx = Invoke-RestMethod -Uri "$SiteUrl/_api/contextinfo" -Method Post -UseDefaultCredentials
    return $ctx.d.GetContextWebInformation.FormDigestValue
}

function Campos-Lista([string]$lista) {
    $r = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$lista')/fields?`$select=Title,InternalName" -UseDefaultCredentials
    return @($r.value)
}

function Existe-Campo([string]$lista, [string]$nombre) {
    $campos = Campos-Lista $lista
    return (@($campos | Where-Object { $_.InternalName -eq $nombre -or $_.Title -eq $nombre }).Count -gt 0)
}

function Existe-Lista([string]$lista) {
    try {
        $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$lista')?`$select=Id" -UseDefaultCredentials
        return $true
    } catch { return $false }
}

function Crear-CampoChoice {
    param([string]$lista, [string]$nombre, [string[]]$opciones, [string]$digest)
    if (Existe-Campo $lista $nombre) { Write-Host "OK campo $lista.$nombre ya existe." -ForegroundColor Yellow; return }
    $cuerpo = @{
        __metadata = @{ type = "SP.FieldChoice" }
        Title = $nombre
        FieldTypeKind = 6
        Required = $false
        DefaultValue = "No"
        Choices = @{ results = $opciones }
    } | ConvertTo-Json -Depth 5
    $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$lista')/fields" -Method Post `
        -Headers @{ "X-RequestDigest" = $digest; "Accept" = "application/json;odata=verbose"; "Content-Type" = "application/json;odata=verbose" } `
        -Body $cuerpo -UseDefaultCredentials
    Write-Host "CREADO campo $lista.$nombre" -ForegroundColor Green
}

function Crear-CampoTexto {
    param([string]$lista, [string]$nombre, [string]$digest)
    if (Existe-Campo $lista $nombre) { Write-Host "OK campo $lista.$nombre ya existe." -ForegroundColor Yellow; return }
    $schema = "<Field Type='Text' DisplayName='$nombre' Name='$nombre' StaticName='$nombre' Group='Intranet Energia' Required='FALSE' MaxLength='255' />"
    $body = @{ parameters = @{ SchemaXml = $schema } } | ConvertTo-Json -Depth 4
    $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$lista')/fields/createfieldasxml" -Method Post `
        -Headers @{ "X-RequestDigest" = $digest; "Content-Type" = "application/json;odata=nometadata" } -Body $body -UseDefaultCredentials
    Write-Host "CREADO campo $lista.$nombre" -ForegroundColor Green
}

function Crear-CampoNota {
    param([string]$lista, [string]$nombre, [string]$digest)
    if (Existe-Campo $lista $nombre) { Write-Host "OK campo $lista.$nombre ya existe." -ForegroundColor Yellow; return }
    $schema = "<Field Type='Note' DisplayName='$nombre' Name='$nombre' StaticName='$nombre' Group='Intranet Energia' Required='FALSE' NumLines='6' RichText='FALSE' />"
    $body = @{ parameters = @{ SchemaXml = $schema } } | ConvertTo-Json -Depth 4
    $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$lista')/fields/createfieldasxml" -Method Post `
        -Headers @{ "X-RequestDigest" = $digest; "Content-Type" = "application/json;odata=nometadata" } -Body $body -UseDefaultCredentials
    Write-Host "CREADO campo $lista.$nombre" -ForegroundColor Green
}

function Crear-CampoFecha {
    param([string]$lista, [string]$nombre, [string]$digest)
    if (Existe-Campo $lista $nombre) { Write-Host "OK campo $lista.$nombre ya existe." -ForegroundColor Yellow; return }
    $schema = "<Field Type='DateTime' DisplayName='$nombre' Name='$nombre' StaticName='$nombre' Group='Intranet Energia' Required='FALSE' Format='DateTime' />"
    $body = @{ parameters = @{ SchemaXml = $schema } } | ConvertTo-Json -Depth 4
    $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists/getbytitle('$lista')/fields/createfieldasxml" -Method Post `
        -Headers @{ "X-RequestDigest" = $digest; "Content-Type" = "application/json;odata=nometadata" } -Body $body -UseDefaultCredentials
    Write-Host "CREADO campo $lista.$nombre" -ForegroundColor Green
}

function Crear-ListaSiFalta {
    param([string]$titulo, [string]$digest)
    if (Existe-Lista $titulo) { Write-Host "OK lista $titulo ya existe." -ForegroundColor Yellow; return }
    $body = @{ __metadata = @{ type = "SP.List" }; Title = $titulo; BaseTemplate = 100 } | ConvertTo-Json -Depth 4
    $null = Invoke-RestMethod -Uri "$SiteUrl/_api/web/lists" -Method Post `
        -Headers @{ "X-RequestDigest" = $digest; "Content-Type" = "application/json;odata=verbose"; "Accept" = "application/json;odata=verbose" } -Body $body -UseDefaultCredentials
    Write-Host "CREADA lista $titulo" -ForegroundColor Green
}

if (-not $SoloVerificar) {
    $digest = Obtener-Digest

    Crear-CampoChoice "BomRoles" "PuedeGestionarMontajeYDesmontaje" @("Si", "No") $digest

    Crear-CampoTexto "BomEstaciones" "ClavePosicion" $digest
    Crear-CampoTexto "BomEstaciones" "EstacionBombeo" $digest
    Crear-CampoTexto "BomEstaciones" "BombaInstalada" $digest
    Crear-CampoTexto "BomEstaciones" "ReservaOperacionId" $digest

    Crear-ListaSiFalta "BomAsignacionesBombas" $digest
    Crear-ListaSiFalta "BomMovimientosBombas" $digest
    Crear-ListaSiFalta "BomMovimientosIntentos" $digest

    foreach ($c in @("PosicionClave", "EstacionBombeo", "CondicionActual", "DestinoTipo", "DestinoDetalle", "MovimientoVigenteId", "Version")) {
        Crear-CampoTexto "BomAsignacionesBombas" $c $digest
    }
    Crear-CampoTexto "BomAsignacionesBombas" "Bomba" $digest
    Crear-CampoFecha "BomAsignacionesBombas" "FechaEfectiva" $digest

    foreach ($c in @("ClaveIdempotencia", "TipoOperacion", "PosicionClave", "PosicionOrigenClave", "PosicionDestinoClave", "EstacionBombeo", "Tajo", "LineaId", "Nivel", "BombaRetirada", "BombaInstalada", "OrigenBombaInstalada", "CondicionRetiro", "DestinoTipo", "DestinoDetalle", "DestinoEstacion", "MotivoCodigo", "MotivoDescripcion", "ReferenciaOT", "UsuarioResponsable", "Resultado", "DetalleResultado", "CorreoEstado")) {
        Crear-CampoTexto "BomMovimientosBombas" $c $digest
    }
    foreach ($c in @("Observaciones", "AsignacionAntes", "AsignacionDespues", "SnapshotRetirada", "SnapshotInstalada")) {
        Crear-CampoNota "BomMovimientosBombas" $c $digest
    }
    Crear-CampoFecha "BomMovimientosBombas" "FechaEfectiva" $digest
    Crear-CampoFecha "BomMovimientosBombas" "FechaRegistro" $digest

    foreach ($c in @("OperacionId", "Secuencia", "Accion", "Resultado", "Detalle", "Usuario")) {
        Crear-CampoTexto "BomMovimientosIntentos" $c $digest
    }
    Crear-CampoFecha "BomMovimientosIntentos" "FechaHora" $digest
}

Write-Host ""
Write-Host "Verificacion (solo lectura, sin digest):" -ForegroundColor Cyan
$faltan = @()
function ReportarCampo([string]$lista, [string]$campo, [string]$tipo, [string]$uso) {
    $ok = $false
    try { $ok = Existe-Campo $lista $campo } catch { $ok = $false }
    if (-not $ok) { $script:faltan += ("{0} | {1} | {2} | {3}" -f $lista, $campo, $tipo, $uso) }
    Write-Host ("  {0}.{1} = {2}" -f $lista, $campo, $ok)
}
function ReportarLista([string]$lista, [string]$uso) {
    $ok = Existe-Lista $lista
    if (-not $ok) { $script:faltan += ("{0} | (lista) | Lista | {1}" -f $lista, $uso) }
    Write-Host ("  lista {0} = {1}" -f $lista, $ok)
}
ReportarCampo "BomRoles" "PuedeGestionarMontajeYDesmontaje" "Choice Si/No" "permiso efectivo de montaje/desmontaje"
ReportarCampo "BomEstaciones" "ClavePosicion" "Texto" "identidad estable de posicion"
ReportarCampo "BomEstaciones" "EstacionBombeo" "Texto" "relacion verificada ESTAxxx"
ReportarCampo "BomEstaciones" "BombaInstalada" "Texto" "bomba fisica asignada (vacio solo si migrada y vacante)"
ReportarCampo "BomEstaciones" "ReservaOperacionId" "Texto" "reserva de posicion para concurrencia"
ReportarLista "BomAsignacionesBombas" "asignacion vigente y exclusividad por bomba"
ReportarLista "BomMovimientosBombas" "auditoria de movimientos"
ReportarLista "BomMovimientosIntentos" "bitacora append-only de intentos"
Write-Host ""
Write-Host "FALTAN:" -ForegroundColor Yellow
if ($faltan.Count -eq 0) { Write-Host "  nada" } else { $faltan | ForEach-Object { Write-Host ("  " + $_) } }
