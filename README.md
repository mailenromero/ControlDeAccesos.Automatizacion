# ControlDeAccesos.Automatizacion


###############################################################################
# SCRIPT AUTOMÁTICO – GRAPH → IA → CSV → SHAREPOINT → TICKET
# Autor: Axel (Plantilla generada por Copilot)
###############################################################################

# ========================
# 1. VARIABLES DE ENTORNO
# ========================

$TenantId       = "<TENANT_ID>"
$ClientId       = "<CLIENT_ID>"
$ClientSecret   = "<CLIENT_SECRET>"

$SharePointSite = "https://<tenant>.sharepoint.com/sites/<sitio>"
$Library        = "Documentos"
$OutputFile     = "reporte_final.csv"

$PromptEndpoint = "https://<url-del-servicio-de-ia>"
$TicketEndpoint = "https://<endpoint-ticketing>"

# ========================
# 2. AUTENTICACIÓN A GRAPH
# ========================

Write-Host "Obteniendo token de Graph..." -ForegroundColor Cyan

$body = @{
    client_id     = $ClientId
    scope         = "https://graph.microsoft.com/.default"
    client_secret = $ClientSecret
    grant_type    = "client_credentials"
}

$tokenResponse = Invoke-RestMethod -Method Post `
    -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
    -Body $body

$HeadersGraph = @{
    "Authorization" = "Bearer $($tokenResponse.access_token)"
    "Content-Type"  = "application/json"
}

# ================================
# 3. OBTENCIÓN DE DATOS DESDE GRAPH
# ================================

Write-Host "Consultando datos desde Microsoft Graph..." -ForegroundColor Cyan

$GraphData = Invoke-RestMethod -Method GET `
    -Uri "https://graph.microsoft.com/v1.0/users" `
    -Headers $HeadersGraph

# Convertir a JSON string
$DataJson = $GraphData.value | ConvertTo-Json -Depth 5

# ================================
# 4. PROCESAMIENTO MEDIANTE IA
# ================================

Write-Host "Enviando datos a la IA..." -ForegroundColor Cyan

$PromptBody = @{
    input_text   = $DataJson
    instructions = "Transforma esta información en un JSON tabular con columnas: DisplayName, Mail, JobTitle"
} | ConvertTo-Json -Depth 10

$AIResponse = Invoke-RestMethod -Method POST `
    -Uri $PromptEndpoint `
    -Headers @{ "Content-Type" = "application/json" } `
    -Body $PromptBody

# Asumimos que la IA responde con un JSON tabular limpio
$CleanTable = $AIResponse.result | ConvertFrom-Json

# ================================
# 5. CREAR CSV LOCALMENTE
# ================================

Write-Host "Generando CSV..." -ForegroundColor Cyan

$CleanTable | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8

# ================================
# 6. SUBIR ARCHIVO A SHAREPOINT
# ================================

Write-Host "Subiendo archivo a SharePoint..." -ForegroundColor Cyan

$HeadersSP = @{
    "Authorization" = "Bearer $($tokenResponse.access_token)"
    "Accept"        = "application/json;odata=verbose"
}

$FileBytes = [System.IO.File]::ReadAllBytes($OutputFile)
$UploadUrl = "$SharePointSite/_api/web/GetFolderByServerRelativeUrl('$Library')/Files/add(url='$OutputFile',overwrite=true)"

Invoke-RestMethod -Method PUT `
    -Uri $UploadUrl `
    -Headers $HeadersSP `
    -Body $FileBytes

# ================================
# 7. CREAR / CERRAR TICKET
# ================================

Write-Host "Registrando cierre automático del ticket..." -ForegroundColor Cyan

$TicketBody = @{
    short_description = "Proceso ejecutado automáticamente"
    comments          = "El archivo fue cargado correctamente en SharePoint."
} | ConvertTo-Json

Invoke-RestMethod -Method POST `
    -Uri $TicketEndpoint `
    -Headers @{ "Content-Type" = "application/json" } `
    -Body $TicketBody

# ================================
# 8. FIN
# ================================

Write-Host "Proceso completado exitosamente." -ForegroundColor Green
