# =====================================================================
#  Captura.ps1 - imagen PNG de la hoja Simulador tal y como la dibuja
#  Excel (se exporta a PDF y se rasteriza con Pdf-A-Png.ps1).
#  Sirve para revisar el diseño sin abrir Excel y para el README.
#
#     .\Captura.ps1 -Pasos 0            estado inicial
#     .\Captura.ps1 -Pasos 23           tras 23 micro-operaciones
#     .\Captura.ps1 -Ejemplo '3. Mayor de dos números (CMP + JC)' -Pasos 40
#     .\Captura.ps1 -Pasos 470 -Hoja Log -Area 'A1:Q40'   hoja Log tras el programa
#  El libro NO se guarda.
# =====================================================================
param(
    [int]$Pasos = 0,
    [string]$Ejemplo = '',
    [string]$Salida = "$PSScriptRoot\captura.png",
    [int]$Ancho = 2600,
    [switch]$RecargarVba,
    [string]$Hoja = 'Simulador',
    [string]$Area = '',
    [string]$Libro = ''
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }
$pdf = [IO.Path]::ChangeExtension($Salida, '.pdf')

$ctx = Nuevo-ExcelPropio
try {
    $wb = $ctx.App.Workbooks.Open($Libro)
    if ($RecargarVba) { Actualizar-Vba $wb "$PSScriptRoot\vba" }
    if ($Ejemplo) { $r = $ctx.App.Run('Test_Cargar', $Ejemplo) } else { $r = $ctx.App.Run('Test_Cargar', [string]$wb.Worksheets.Item('Simulador').Range('C4').Value2) }
    Write-Host "carga: $r"
    if ($Pasos -gt 0) { Write-Host ("corre: " + $ctx.App.Run('Test_Correr', $Pasos)) }

    $ws = $wb.Worksheets.Item($Hoja)
    $ps = $ws.PageSetup
    $ps.PrintArea = $(if ($Area) { $Area } else { '$A$1:$Y$49' })
    $ps.Orientation = 2
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = 1
    $ps.LeftMargin = 10; $ps.RightMargin = 10; $ps.TopMargin = 10; $ps.BottomMargin = 10
    $ps.HeaderMargin = 0; $ps.FooterMargin = 0
    $ps.CenterHorizontally = $true
    if (Test-Path $pdf) { Remove-Item $pdf -Force }
    $ws.ExportAsFixedFormat(0, $pdf)
    $wb.Close($false)
} finally {
    Cerrar-ExcelPropio $ctx
}

$tmp = Join-Path ([IO.Path]::GetTempPath()) ('cap_' + [guid]::NewGuid().ToString('N'))
& "$PSScriptRoot\Pdf-A-Png.ps1" -Pdf $pdf -OutDir $tmp -Ancho $Ancho | Out-Null
Move-Item (Join-Path $tmp 'p01.png') $Salida -Force
Remove-Item $tmp -Recurse -Force
Remove-Item $pdf -Force
Write-Host "PNG -> $Salida"
