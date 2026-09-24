# =====================================================================
#  Diagnosticar-Vba.ps1
#  Un error de COMPILACIÓN de VBA no se puede atrapar con On Error: abre
#  el editor en [break]. Este script vacía los módulos y los vuelve a
#  cargar de uno en uno; tras cada uno ejecuta un Ping trivial (que
#  fuerza la compilación de todo el proyecto). La última línea del log
#  dice qué módulo rompe la compilación.
# =====================================================================
param(
    [string]$Libro = '',
    [string]$Log = "$PSScriptRoot\diagnostico.log"
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }
if (Test-Path $Log) { Remove-Item $Log -Force }
function L([string]$m) { $t = ('{0:HH:mm:ss}  {1}' -f (Get-Date), $m); Add-Content -Path $Log -Value $t -Encoding UTF8; Write-Host $t }

$NL = [char]13 + [char]10
$ping = 'Option Explicit' + $NL + 'Public Function Ping() As String' + $NL + '    Ping = "pong"' + $NL + 'End Function'

$ctx = Nuevo-ExcelPropio
try {
    $wb = $ctx.App.Workbooks.Open($Libro)
    $vbp = $wb.VBProject
    foreach ($c in @($vbp.VBComponents)) {
        if ($c.Type -eq 1) { $c.CodeModule.DeleteLines(1, [Math]::Max(1, $c.CodeModule.CountOfLines)) }
    }
    $mp = $vbp.VBComponents.Add(1); $mp.Name = 'ModPing'; $mp.CodeModule.AddFromString($ping)
    L ('base: Ping -> ' + $ctx.App.Run('Ping'))

    foreach ($f in (Get-ChildItem "$PSScriptRoot\vba\Mod*.bas" | Sort-Object Name)) {
        $texto = Get-Content $f.FullName -Raw -Encoding UTF8
        $texto = ($texto -split "`r?`n" | Where-Object { $_ -notmatch '^Attribute\s+VB_' }) -join "`r`n"
        $comp = $null
        foreach ($c in $vbp.VBComponents) { if ($c.Name -eq $f.BaseName) { $comp = $c } }
        if ($null -eq $comp) { $comp = $vbp.VBComponents.Add(1); $comp.Name = $f.BaseName }
        if ($comp.CodeModule.CountOfLines -gt 0) { $comp.CodeModule.DeleteLines(1, $comp.CodeModule.CountOfLines) }
        $comp.CodeModule.AddFromString($texto)
        L ("cargado {0}: Ping -> {1}" -f $f.BaseName, $ctx.App.Run('Ping'))
    }
    L 'TODO COMPILA'
    $wb.Close($false)
} catch {
    L ('EXCEPCION: ' + $_.Exception.Message + '  (el ultimo modulo cargado es el sospechoso)')
} finally {
    Cerrar-ExcelPropio $ctx
}
