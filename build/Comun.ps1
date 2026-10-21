# =====================================================================
#  Comun.ps1 - utilidades compartidas por los scripts de build/prueba.
#
#  Regla de oro: los scripts SOLO manejan una instancia de Excel creada
#  por ellos mismos. Nunca se engancha, se cierra ni se mata el Excel
#  que el usuario tenga abierto.
# =====================================================================

if (-not ([System.Management.Automation.PSTypeName]'Win32Excel').Type) {
    Add-Type -Namespace '' -Name 'Win32Excel' -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint processId);
'@
}

$Global:RaizProyecto = Split-Path -Parent $PSScriptRoot
$Global:LibroPorDefecto = Join-Path $Global:RaizProyecto 'SimuladorCPU8bits.xlsm'

# Crea una instancia NUEVA de Excel y devuelve @{ App; Pid; Vigia }.
# Si por lo que sea COM devolviera una instancia ya en uso (con libros
# abiertos), aborta sin tocarla.
function Global:Nuevo-ExcelPropio([switch]$Visible) {
    $xl = New-Object -ComObject Excel.Application
    if ($xl.Workbooks.Count -gt 0) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        throw 'COM devolvio una instancia de Excel que ya tiene libros abiertos (la del usuario). Abortado sin tocarla.'
    }
    $xl.Visible = [bool]$Visible
    $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 1        # msoAutomationSecurityLow: macros activas en este proceso

    [uint32]$procId = 0
    [void][Win32Excel]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$procId)

    # Vigia: si el VBA de ESTA instancia se queda en el depurador ([break]),
    # la mata para que el script no quede colgado para siempre.
    $vigia = Start-Job -ArgumentList $procId -ScriptBlock {
        param($p)
        while ($true) {
            Start-Sleep -Milliseconds 1500
            $proc = Get-Process -Id $p -ErrorAction SilentlyContinue
            if (-not $proc) { break }
            if ($proc.MainWindowTitle -like '*`[break`]*') {
                Stop-Process -Id $p -Force
                'BREAK'
                break
            }
        }
    }
    return @{ App = $xl; Pid = $procId; Vigia = $vigia }
}

function Global:Cerrar-ExcelPropio($ctx) {
    if ($null -eq $ctx) { return }
    try { $ctx.App.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ctx.App) } catch {}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $salida = $null
    if ($ctx.Vigia) {
        Stop-Job $ctx.Vigia -ErrorAction SilentlyContinue
        $salida = Receive-Job $ctx.Vigia -ErrorAction SilentlyContinue
        Remove-Job $ctx.Vigia -Force -ErrorAction SilentlyContinue
    }
    # si sigue vivo tras Quit (solo el nuestro), se remata
    $p = Get-Process -Id $ctx.Pid -ErrorAction SilentlyContinue
    if ($p) { Start-Sleep -Milliseconds 800; Stop-Process -Id $ctx.Pid -Force -ErrorAction SilentlyContinue }
    if ("$salida" -match 'BREAK') {
        Write-Host 'AVISO: el VBA entro en modo [break] (error de compilacion o sin manejar). Excel propio cerrado por el vigia.'
    }
}

# El adaptador COM de PowerShell cachea el tipo del setter por sitio de
# llamada: si en un bucle se asigna primero texto y luego un número a
# .Value2, el número revienta. InvokeMember va directo a IDispatch.
function Global:Set-Valor($rango, $v) {
    [void]$rango.GetType().InvokeMember('Value2',
        [System.Reflection.BindingFlags]::SetProperty, $null, $rango, @($v))
}

# Reemplaza el código de los módulos estándar in situ (VBA difiere el
# borrado de componentes: Remove + Import del mismo nombre deja el
# módulo vacío) e inyecta el código de hoja de Simulador.
function Global:Actualizar-Vba($wb, [string]$carpetaVba) {
    $vbp = $wb.VBProject
    foreach ($f in (Get-ChildItem -Path $carpetaVba -Filter 'Mod*.bas' | Sort-Object Name)) {
        $nombre = $f.BaseName
        $texto = Get-Content -Path $f.FullName -Raw -Encoding UTF8
        $texto = ($texto -split "`r?`n" | Where-Object { $_ -notmatch '^Attribute\s+VB_' }) -join "`r`n"
        $comp = $null
        foreach ($c in $vbp.VBComponents) { if ($c.Name -eq $nombre) { $comp = $c } }
        if ($null -eq $comp) { $comp = $vbp.VBComponents.Add(1); $comp.Name = $nombre }
        $cm = $comp.CodeModule
        if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
        $cm.AddFromString($texto)
    }
    $hoja = Join-Path $carpetaVba 'HojaSimulador.cls.txt'
    if (Test-Path $hoja) {
        $texto = Get-Content -Path $hoja -Raw -Encoding UTF8
        foreach ($c in $vbp.VBComponents) {
            if ($c.Type -eq 100) {
                $nom = $null
                try { $nom = $c.Properties.Item('Name').Value } catch {}
                if ($nom -eq 'Simulador') {
                    $cm = $c.CodeModule
                    if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
                    $cm.AddFromString($texto)
                }
            }
        }
    }
    # eventos del libro: estado inicial al abrir y cerrar sin preguntar si guardar
    $libro = Join-Path $carpetaVba 'ThisWorkbook.cls.txt'
    if (Test-Path $libro) {
        $texto = Get-Content -Path $libro -Raw -Encoding UTF8
        foreach ($c in $vbp.VBComponents) {
            if ($c.Type -eq 100 -and $c.Name -eq $wb.CodeName) {
                $cm = $c.CodeModule
                if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
                $cm.AddFromString($texto)
            }
        }
    }
}
