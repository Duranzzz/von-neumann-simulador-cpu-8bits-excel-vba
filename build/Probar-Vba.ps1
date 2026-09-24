# =====================================================================
#  Probar-Vba.ps1 - ciclo rápido: reemplaza el VBA del libro ya generado
#  con el de .\vba\ (sin volver a dibujar el diagrama) y, opcionalmente,
#  ejecuta una macro.
#     .\Probar-Vba.ps1                         -> solo recarga y guarda
#     .\Probar-Vba.ps1 -Macro Ui_Inicializar   -> recarga y ejecuta
# =====================================================================
param(
    [string]$Libro = '',
    [string]$Macro = '',
    [switch]$SinGuardar
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }

$ctx = Nuevo-ExcelPropio
try {
    $wb = $ctx.App.Workbooks.Open($Libro)
    Actualizar-Vba $wb "$PSScriptRoot\vba"
    Write-Host 'VBA reemplazado.'
    if ($Macro) { Write-Host ("{0} -> {1}" -f $Macro, $ctx.App.Run($Macro)) }
    if (-not $SinGuardar) { $wb.Save(); Write-Host 'Guardado.' }
    $wb.Close($false)
} catch {
    Write-Host "ERROR: $($_.Exception.Message)"
} finally {
    Cerrar-ExcelPropio $ctx
}
