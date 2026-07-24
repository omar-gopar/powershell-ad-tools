<#
.SYNOPSIS
    Restablece contraseñas y quita licencias a usuarios de Entra ID (Microsoft 365) vía Microsoft Graph.

.DESCRIPTION
    Lee un CSV con la columna UserPrincipalName, y para cada usuario:
    - Restablece su contraseña (con ForceChangePasswordNextSignIn = true)
    - Quita la(s) licencia(s) especificada(s) por SkuId

.PARAMETER CsvPath
    Ruta al archivo CSV. Debe tener al menos la columna: UserPrincipalName

.PARAMETER SkuId
    El SkuId de la licencia a remover. Sácalo con: Get-MgSubscribedSku | Select SkuPartNumber, SkuId

.PARAMETER Simular
    Si se especifica, NO aplica cambios reales. Solo muestra qué haría.

.EXAMPLE
    .\Reset-PasswordYLicencias.ps1 -CsvPath "C:\datos\usuarios.csv" -SkuId "xxxx-xxxx" -Simular

.EXAMPLE
    .\Reset-PasswordYLicencias.ps1 -CsvPath "C:\datos\usuarios.csv" -SkuId "xxxx-xxxx"
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$CsvPath,

    [Parameter(Mandatory = $true)]
    [string]$SkuId,

    [switch]$Simular
)

# ---------------------------------------------------------
# Validaciones iniciales
# ---------------------------------------------------------

if (-not (Test-Path $CsvPath)) {
    Write-Host "❌ No se encontró el archivo CSV en: $CsvPath" -ForegroundColor Red
    exit 1
}

if (-not (Get-MgContext)) {
    Write-Host "⚠️  No hay sesión activa de Microsoft Graph. Conectando..." -ForegroundColor Yellow
    Connect-MgGraph -Scopes "User.ReadWrite.All", "Directory.ReadWrite.All"
}

$usuarios = Import-Csv -Path $CsvPath

if (-not ($usuarios[0].PSObject.Properties.Name -contains "UserPrincipalName")) {
    Write-Host "❌ El CSV debe tener una columna llamada 'UserPrincipalName'" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "=========================================" -ForegroundColor Cyan
if ($Simular) {
    Write-Host "🧪 MODO SIMULACIÓN — No se aplicará ningún cambio real" -ForegroundColor Yellow
} else {
    Write-Host "🚨 MODO REAL — Los cambios se aplicarán en producción" -ForegroundColor Red
}
Write-Host "Usuarios a procesar: $($usuarios.Count)" -ForegroundColor Cyan
Write-Host "=========================================" -ForegroundColor Cyan
Write-Host ""

if (-not $Simular) {
    $confirmacion = Read-Host "Escribe 'CONFIRMAR' para continuar con cambios reales"
    if ($confirmacion -ne "CONFIRMAR") {
        Write-Host "❌ Operación cancelada por el usuario." -ForegroundColor Red
        exit 0
    }
}

# ---------------------------------------------------------
# Resultados para el reporte final
# ---------------------------------------------------------
$resultados = @()

foreach ($u in $usuarios) {

    $upn = $u.UserPrincipalName.Trim()
    $estado = [ordered]@{
        UserPrincipalName = $upn
        PasswordReset     = "N/A"
        LicenciaRemovida  = "N/A"
        NuevaPassword     = "N/A"
        Error             = ""
    }

    Write-Host "----------------------------------------" -ForegroundColor DarkGray
    Write-Host "👤 Procesando: $upn"

    # Generar password temporal única por usuario
    $tempPassword = "Temp" + (Get-Random -Minimum 1000 -Maximum 9999) + "!" + (Get-Random -Minimum 1000 -Maximum 9999)

    try {
        if ($Simular) {
            Write-Host "   🧪 [SIMULACIÓN] Se restablecería la contraseña (forzando cambio en próximo inicio de sesión)" -ForegroundColor Yellow
            Write-Host "   🧪 [SIMULACIÓN] Se removería la licencia SkuId: $SkuId" -ForegroundColor Yellow
            $estado.PasswordReset = "Simulado"
            $estado.LicenciaRemovida = "Simulado"
            $estado.NuevaPassword = $tempPassword
        }
        else {
            # --- Reset de password ---
            $passwordProfile = @{
                ForceChangePasswordNextSignIn = $true
                Password                      = $tempPassword
            }
            Update-MgUser -UserId $upn -PasswordProfile $passwordProfile
            Write-Host "   🔑 Password restablecida" -ForegroundColor Green
            $estado.PasswordReset = "OK"
            $estado.NuevaPassword = $tempPassword

            # --- Quitar licencia ---
            Set-MgUserLicense -UserId $upn -AddLicenses @() -RemoveLicenses @($SkuId)
            Write-Host "   ❌ Licencia removida" -ForegroundColor Green
            $estado.LicenciaRemovida = "OK"
        }
    }
    catch {
        Write-Host "   ⚠️  Error procesando a $upn : $($_.Exception.Message)" -ForegroundColor Red
        $estado.Error = $_.Exception.Message
    }

    $resultados += [PSCustomObject]$estado
}

# ---------------------------------------------------------
# Reporte final
# ---------------------------------------------------------
Write-Host ""
Write-Host "=========================================" -ForegroundColor Cyan
Write-Host "📊 Resumen de la operación" -ForegroundColor Cyan
Write-Host "=========================================" -ForegroundColor Cyan
$resultados | Format-Table -AutoSize

$reportePath = Join-Path (Split-Path $CsvPath) "reporte_reset_licencias.csv"
$resultados | Export-Csv -Path $reportePath -NoTypeInformation -Encoding UTF8
Write-Host ""
Write-Host "📄 Reporte guardado en: $reportePath" -ForegroundColor Green
Write-Host "⚠️  Guarda ese CSV con las passwords temporales en un lugar seguro y bórralo después de comunicarlas." -ForegroundColor Yellow
