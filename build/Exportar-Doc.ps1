# =====================================================================
#  Exportar-Doc.ps1 - regenera las partes automáticas del README.md:
#    <!-- ISA:INICIO --> ... <!-- ISA:FIN -->        tabla de la ISA
#    <!-- TRAZA:INICIO --> ... <!-- TRAZA:FIN -->    traza del programa demo
#  Ambas salen del propio VBA del libro, así que no pueden desincronizarse
#  del código. El libro no se guarda.
# =====================================================================
param(
    [string]$Libro = '',
    [string]$Readme = (Join-Path (Split-Path -Parent $PSScriptRoot) 'README.md'),
    [switch]$RecargarVba
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }

function Reemplazar([string]$texto, [string]$marca, [string]$contenido) {
    $ini = "<!-- $($marca):INICIO -->"; $fin = "<!-- $($marca):FIN -->"
    $a = $texto.IndexOf($ini); $b = $texto.IndexOf($fin)
    if ($a -lt 0 -or $b -lt 0) { throw "Faltan los marcadores $ini / $fin en el README" }
    return $texto.Substring(0, $a + $ini.Length) + "`n" + $contenido.Trim() + "`n" + $texto.Substring($b)
}

$ctx = Nuevo-ExcelPropio
try {
    $wb = $ctx.App.Workbooks.Open($Libro)
    if ($RecargarVba) { Actualizar-Vba $wb "$PSScriptRoot\vba" }
    $isa = [string]$ctx.App.Run('Doc_IsaMarkdown')
    $traza = [string]$ctx.App.Run('Doc_TrazaMarkdown', '1. Multiplicación por sumas sucesivas', 100)
    $wb.Close($false)
} finally {
    Cerrar-ExcelPropio $ctx
}
if ($traza -like 'ERR*') { throw "Traza: $traza" }

$md = [IO.File]::ReadAllText($Readme, [Text.UTF8Encoding]::new($false))
$md = Reemplazar $md 'ISA' ($isa -replace "`r", '')
$md = Reemplazar $md 'TRAZA' ($traza -replace "`r", '')
[IO.File]::WriteAllText($Readme, $md, [Text.UTF8Encoding]::new($false))
Write-Host "README actualizado: $(($isa -split "`n").Count) filas de ISA, traza de $(($traza -split "`n").Count) lineas."
