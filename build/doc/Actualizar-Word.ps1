# =====================================================================
#  Actualizar-Word.ps1 - actualiza la tabla de contenidos del documento
#  que genera generar-docx.js (la libreria docx solo deja el campo TOC;
#  los numeros de pagina los calcula Word) y, con -Pdf, lo exporta.
#
#     .\Actualizar-Word.ps1           -> indice actualizado y guardado
#     .\Actualizar-Word.ps1 -Pdf      -> ademas docs\<nombre>.pdf
#
#  Usa una instancia de Word propia e invisible. Un vigia la cierra si
#  pasa del tiempo limite (Word puede quedarse esperando un dialogo
#  invisible); nunca toca otros procesos de Word.
# =====================================================================
param(
    [string]$Docx = "$PSScriptRoot\..\..\docs\Documento-Proyecto-SimuladorCPU.docx",
    [switch]$Pdf,
    [int]$Limite = 150
)
$ErrorActionPreference = 'Stop'
$Docx = (Resolve-Path $Docx).Path
$salidaPdf = [IO.Path]::ChangeExtension($Docx, '.pdf')
function Log($m) { Write-Host ("{0:HH:mm:ss}  {1}" -f (Get-Date), $m) }

$antes = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$word = New-Object -ComObject Word.Application
$nuevos = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $antes -notcontains $_.Id })
if ($nuevos.Count -ne 1) {
    Log "No se pudo identificar la instancia propia de Word ($($nuevos.Count) procesos nuevos); se aborta sin tocar nada."
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    exit 1
}
$idPropio = $nuevos[0].Id
$vigia = Start-Job -ArgumentList $idPropio, $Limite -ScriptBlock {
    param($id, $seg)
    Start-Sleep -Seconds $seg
    Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
}
Log "Word propio: PID $idPropio (limite $Limite s)"

try {
    $word.Visible = $false
    $word.DisplayAlerts = 0                 # wdAlertsNone
    $doc = $word.Documents.Open($Docx, $false, $false, $false)
    Log "Abierto: $([IO.Path]::GetFileName($Docx))"
    $n = $doc.TablesOfContents.Count
    for ($i = 1; $i -le $n; $i++) { $doc.TablesOfContents.Item($i).Update() }
    [void]$doc.Fields.Update()
    Log "Indices actualizados: $n (paginas: $($doc.ComputeStatistics(2)))"
    $doc.Save()
    Log 'Documento guardado.'
    if ($Pdf) {
        if (Test-Path $salidaPdf) { Remove-Item $salidaPdf -Force }
        $doc.ExportAsFixedFormat($salidaPdf, 17)    # wdExportFormatPDF
        Log "PDF: $salidaPdf ($([math]::Round((Get-Item $salidaPdf).Length / 1KB)) KB)"
    }
    # tras exportar, Word a veces suelta el objeto COM: el cierre lo hace el finally
    try { $doc.Close(0); $word.Quit(0) } catch { }
} catch {
    Log "ERROR: $($_.Exception.Message)"
} finally {
    Stop-Job $vigia -ErrorAction SilentlyContinue; Remove-Job $vigia -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 500
    if (Get-Process -Id $idPropio -ErrorAction SilentlyContinue) {
        Stop-Process -Id $idPropio -Force -ErrorAction SilentlyContinue
        Log "Word propio cerrado a la fuerza (PID $idPropio)."
        # al matar el proceso queda su archivo de bloqueo (~$...): se borra para
        # que Word no crea que el documento sigue abierto
        $nombre = [IO.Path]::GetFileName($Docx)
        $bloqueo = Join-Path ([IO.Path]::GetDirectoryName($Docx)) ('~$' + $nombre.Substring([Math]::Min(2, $nombre.Length - 1)))
        if (Test-Path -LiteralPath $bloqueo) { Remove-Item -LiteralPath $bloqueo -Force -ErrorAction SilentlyContinue }
    }
}
