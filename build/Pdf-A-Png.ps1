# Renderiza cada página de un PDF a PNG usando la API WinRT integrada en Windows.
param(
    [Parameter(Mandatory)][string]$Pdf,
    [Parameter(Mandatory)][string]$OutDir,
    [int]$Ancho = 1400
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Storage.StorageFolder, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapEncoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]

$metodos = [System.WindowsRuntimeSystemExtensions].GetMethods()
$asTaskOp = $metodos | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
$asTaskAc = $metodos | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1

function Esperar($op, [type]$tipo) {
    $t = $asTaskOp.MakeGenericMethod($tipo).Invoke($null, @($op))
    [void]$t.Wait(-1); return $t.Result
}
function EsperarAccion($ac) {
    $t = $asTaskAc.Invoke($null, @($ac)); [void]$t.Wait(-1)
}

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$f = Esperar ([Windows.Storage.StorageFile]::GetFileFromPathAsync((Resolve-Path $Pdf).Path)) ([Windows.Storage.StorageFile])
$doc = Esperar ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($f)) ([Windows.Data.Pdf.PdfDocument])
$carpeta = Esperar ([Windows.Storage.StorageFolder]::GetFolderFromPathAsync((Resolve-Path $OutDir).Path)) ([Windows.Storage.StorageFolder])

for ($i = 0; $i -lt $doc.PageCount; $i++) {
    $pag = $doc.GetPage($i)
    $nombre = ('p{0:D2}.png' -f ($i + 1))
    $sal = Esperar ($carpeta.CreateFileAsync($nombre, [Windows.Storage.CreationCollisionOption]::ReplaceExisting)) ([Windows.Storage.StorageFile])
    $st = Esperar ($sal.OpenAsync([Windows.Storage.FileAccessMode]::ReadWrite)) ([Windows.Storage.Streams.IRandomAccessStream])
    $op = New-Object Windows.Data.Pdf.PdfPageRenderOptions
    $op.DestinationWidth = $Ancho
    $op.BitmapEncoderId = [Windows.Graphics.Imaging.BitmapEncoder]::PngEncoderId
    EsperarAccion ($pag.RenderToStreamAsync($st, $op))
    $st.Dispose(); $pag.Dispose()
}
Write-Host ("{0}: {1} paginas -> {2}" -f (Split-Path $Pdf -Leaf), $doc.PageCount, $OutDir)
