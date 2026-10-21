# =====================================================================
#  Generar-Simulador.ps1
#  Construye SimuladorCPU8bits.xlsm desde cero:
#    - hoja Simulador: controles, editor ASM, diagrama, matriz 16x16,
#      inspector y log;
#    - hojas Log y Teoria;
#    - hojas ocultas de estado y datos;
#    - módulos VBA de .\vba\ y código de la hoja.
#
#  Requiere Excel y "Confiar en el acceso al modelo de objetos de VBA".
#  Este archivo se guarda en UTF-8 CON BOM (PowerShell 5.1 lo necesita
#  para leer bien los acentos).
# =====================================================================
param(
    [string]$Salida = ''
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
. "$PSScriptRoot\Layout.ps1"
if (-not $Salida) { $Salida = $LibroPorDefecto }

$S = 0.80        # escala del diagrama (lámina -> hoja)
$FS = 0.92       # escala de las fuentes del diagrama

# ---------------------------------------------------------------------
#  Helpers de dibujo
# ---------------------------------------------------------------------
function Hex2Rgb([string]$hex) {
    return [int]([Convert]::ToInt32($hex.Substring(0, 2), 16) + [Convert]::ToInt32($hex.Substring(2, 2), 16) * 256 + [Convert]::ToInt32($hex.Substring(4, 2), 16) * 65536)
}
function PX([double]$x) { return $script:DX + $S * $x }
function PY([double]$y) { return $script:DY + $S * $y }
function PL([double]$l) { return $S * $l }

function Set-Texto($sh, [string]$t, [double]$size, [bool]$bold, [string]$color, [int]$align = 2, [bool]$wrap = $false, [int]$anchor = 3, [string]$fuente = 'Segoe UI') {
    $tf = $sh.TextFrame2
    $tf.AutoSize = 0
    $tf.WordWrap = $(if ($wrap) { -1 } else { 0 })
    $tf.VerticalAnchor = $anchor
    $tf.MarginLeft = 2; $tf.MarginRight = 2; $tf.MarginTop = 0; $tf.MarginBottom = 0
    $tr = $tf.TextRange
    $tr.Text = $t
    $tr.Font.Name = $fuente
    $tr.Font.Size = $size
    $tr.Font.Bold = $(if ($bold) { -1 } else { 0 })
    $tr.Font.Fill.ForeColor.RGB = (Hex2Rgb $color)
    $tr.ParagraphFormat.Alignment = $align
}

function Nueva-Caja($ws, [string]$n, [double]$x, [double]$y, [double]$w, [double]$h, [string]$fill, [string]$line, [double]$grosor = 1, [int]$tipo = 1) {
    $sh = $ws.Shapes.AddShape($tipo, $x, $y, $w, $h)
    $sh.Name = $n
    if ($fill) { $sh.Fill.ForeColor.RGB = (Hex2Rgb $fill) } else { $sh.Fill.Visible = 0 }
    if ($line) { $sh.Line.ForeColor.RGB = (Hex2Rgb $line); $sh.Line.Weight = $grosor } else { $sh.Line.Visible = 0 }
    $sh.Shadow.Visible = 0
    return $sh
}

function Nueva-Etiqueta($ws, [string]$n, [double]$x, [double]$y, [double]$w, [double]$h, [string]$t, [double]$size, [bool]$bold, [string]$color, [int]$align = 1, [bool]$wrap = $false, [int]$anchor = 3) {
    $sh = $ws.Shapes.AddTextbox(1, $x, $y, $w, $h)
    $sh.Name = $n
    $sh.Fill.Visible = 0; $sh.Line.Visible = 0
    Set-Texto $sh $t $size $bold $color $align $wrap $anchor
    return $sh
}

function Nuevo-Boton($ws, [string]$n, [double]$x, [double]$y, [double]$w, [double]$h, [string]$t, [string]$macro, [string]$color) {
    $sh = Nueva-Caja $ws $n $x $y $w $h $color '404040' 0.75 5
    Set-Texto $sh $t 10.5 $true 'FFFFFF' 2
    $sh.OnAction = $macro
    return $sh
}

# Polilínea abierta (en coordenadas de lámina) convertida a la hoja
function Nueva-Polilinea($ws, [string]$n, $pts) {
    $ff = $ws.Shapes.BuildFreeform(0, (PX $pts[0][0]), (PY $pts[0][1]))
    for ($i = 1; $i -lt $pts.Count; $i++) { $ff.AddNodes(0, 0, (PX $pts[$i][0]), (PY $pts[$i][1])) }
    $sh = $ff.ConvertToShape()
    $sh.Name = $n
    $sh.Fill.Visible = 0
    $sh.Shadow.Visible = 0
    return $sh
}

# Ancho de columna en puntos (ColumnWidth va en caracteres: se ajusta iterando)
#  OJO: [Math]::Min(255, 0.7) elige la sobrecarga Min(int,int) porque 255
#  es entero y REDONDEA 0.7 a 1. Todos los literales van como [double].
function Set-AnchoPts($ws, [string]$col, [double]$pts) {
    $c = $ws.Columns($col)
    $c.ColumnWidth = [double]([Math]::Max([double]0.5, $pts / 5.3))
    for ($k = 0; $k -lt 3; $k++) {
        $w = [double]$c.Width
        if ($w -gt 0) {
            $nuevo = [double]$c.ColumnWidth * $pts / $w
            $c.ColumnWidth = [double]([Math]::Min([double]255, [Math]::Max([double]0.3, $nuevo)))
        }
    }
}

# Quita el aviso "numero almacenado como texto" (triangulito verde).
# OJO: Range.Errors solo es valido sobre una celda, hay que recorrerlas.
function Ocultar-AvisoTexto($ws, [string]$rango) {
    foreach ($c in $ws.Range($rango).Cells) {
        try { $c.Errors.Item(3).Ignore = $true } catch { }
    }
}

# ---------------------------------------------------------------------
#  Programas de ejemplo
# ---------------------------------------------------------------------
$Ejemplos = [ordered]@{
    '1. Multiplicación por sumas sucesivas' = @(
        '; PROD = NUM1 x NUM2 (sumas sucesivas)'
        '; bucle + salto condicional'
        '        MOV AX, 0      ; producto = 0'
        '        STORE [PROD], AX'
        'bucle:  LOAD BX, [NUM2] ; faltan'
        '        CMP BX, 0      ; ZF=1 si es 0'
        '        JZ fin'
        '        DEC BX'
        '        STORE [NUM2], BX'
        '        LOAD AX, [PROD]'
        '        LOAD BX, [NUM1]'
        '        ADD AX, BX     ; += NUM1'
        '        STORE [PROD], AX'
        '        JMP bucle'
        'fin:    HLT'
        ''
        '        ORG 80h        ; datos'
        'NUM1:   DB 5'
        'NUM2:   DB 3'
        'PROD:   DB 0'
    )
    '2. c = a + b (diapositiva C++ y ASM)' = @(
        '; int a=5; int b=3; int c=a+b;'
        '        LOAD AX, [A]   ; mov eax,[a]'
        '        LOAD BX, [B]   ; mov ebx,[b]'
        '        ADD AX, BX     ; add eax,ebx'
        '        STORE [C], AX  ; mov [c],eax'
        '        HLT'
        ''
        '        ORG 80h'
        'A:      DB 5'
        'B:      DB 3'
        'C:      DB 0'
    )
    '3. Mayor de dos números (CMP + JC)' = @(
        '; MAYOR = max(NUM1, NUM2)'
        '        LOAD AX, [NUM1]'
        '        LOAD BX, [NUM2]'
        '        CMP AX, BX     ; CF=1 si AX<BX'
        '        JC segundo'
        '        STORE [MAYOR], AX'
        '        JMP fin'
        'segundo: STORE [MAYOR], BX'
        'fin:    HLT'
        ''
        '        ORG 80h'
        'NUM1:   DB 23'
        'NUM2:   DB 42'
        'MAYOR:  DB 0'
    )
    '4. Cuenta regresiva (bucle con JNZ)' = @(
        '; Cuenta de 5 a 0 en CUENTA'
        '        MOV AX, 5'
        'bucle:  STORE [CUENTA], AX'
        '        DEC AX         ; ZF=1 en 0'
        '        JNZ bucle'
        '        STORE [CUENTA], AX  ; el 0 final'
        '        HLT'
        ''
        '        ORG 80h'
        'CUENTA: DB 0'
    )
    '5. Fibonacci hasta desbordar 8 bits (CF)' = @(
        '; ULTIMO = mayor Fibonacci de 8 bits'
        '        MOV AX, 0          ; a = 0'
        '        MOV BX, 1          ; b = 1'
        'bucle:  STORE [ULTIMO], BX'
        '        STORE [TMP], BX ; tmp = b'
        '        ADD AX, BX     ; CF=1 si >255'
        '        JC fin'
        '        MOV BX, AX     ; b = a+b'
        '        LOAD AX, [TMP] ; a = b previo'
        '        JMP bucle'
        'fin:    HLT'
        ''
        '        ORG 80h'
        'ULTIMO: DB 0'
        'TMP:    DB 0'
    )
}

# =====================================================================
#  CONSTRUCCIÓN
# =====================================================================
if (Test-Path $Salida) { Remove-Item $Salida -Force }
$ctx = Nuevo-ExcelPropio
$xl = $ctx.App
$xl.ScreenUpdating = $false
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Simulador'
    foreach ($n in @('Log', 'Teoria', '_CPU', '_RAM', '_Micro', '_Rutas', '_Aristas', '_Ejemplos')) {
        $nueva = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
        $nueva.Name = $n
    }

    # =============================================================
    #  REJILLA DE LA HOJA SIMULADOR
    # =============================================================
    $ws.Cells.Font.Name = 'Segoe UI'
    $ws.Cells.Font.Size = 9
    $ws.Cells.Interior.Color = (Hex2Rgb 'FFFFFF')
    $anchos = [ordered]@{ A = 6; B = 44; C = 210; D = 62; E = 8; F = ($S * $LAM_W); G = 10; H = 28 }
    foreach ($k in $anchos.Keys) { Set-AnchoPts $ws $k $anchos[$k] }
    foreach ($col in @('I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X')) { Set-AnchoPts $ws $col 24 }
    Set-AnchoPts $ws 'Y' 18
    $ws.Rows(1).RowHeight = 58
    $ws.Rows(2).RowHeight = 6
    $ws.Range('A1:Y1').Interior.Color = (Hex2Rgb 'F3F5F9')
    $bb = $ws.Range('A1:Y1').Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb 'D3DAE6')
    $ws.Range('3:60').RowHeight = 16

    $script:DX = [double]$ws.Columns('F').Left
    $script:DY = [double]$ws.Rows(3).Top + 2
    $GX = [double]$ws.Columns('H').Left
    $FIN_X = [double]$ws.Columns('Y').Left

    # =============================================================
    #  EDITOR DE ENSAMBLADOR (celdas B:D)
    # =============================================================
    $r = $ws.Range('B3:D3'); $r.Merge(); $r.Value2 = 'Programa en ensamblador'
    $r.Font.Size = 11.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '1F3864')
    $ws.Range('B4').Value2 = 'Ejemplo:'
    $ws.Range('B4').Font.Bold = $true
    $ws.Range('C4').Interior.Color = (Hex2Rgb 'FFF2CC')
    $ws.Range('C4').Borders.LineStyle = 1
    $ws.Range('B5').Value2 = 'Dir'; $ws.Range('C5').Value2 = 'Código'; $ws.Range('D5').Value2 = 'Bytes'
    $h = $ws.Range('B5:D5'); $h.Font.Bold = $true; $h.Interior.Color = (Hex2Rgb '1F3864'); $h.Font.Color = (Hex2Rgb 'FFFFFF')
    $ed = $ws.Range('B6:D45')
    $ed.Font.Name = 'Consolas'; $ed.Font.Size = 9
    $ed.Borders.LineStyle = 1; $ed.Borders.Color = (Hex2Rgb 'D9D9D9')
    $ws.Range('B6:B45').Font.Color = (Hex2Rgb '7F7F7F'); $ws.Range('B6:B45').HorizontalAlignment = -4108
    $ws.Range('D6:D45').Font.Color = (Hex2Rgb '2F5597')
    $ws.Range('C6:C45').Interior.Color = (Hex2Rgb 'FFFFFF')
    # sin esto, una linea larga desborda sobre Bytes y sobre el diagrama
    $ws.Range('C6:C45').ShrinkToFit = $true
    $ws.Range('C4').ShrinkToFit = $true
    $ws.Range('B6:B45').Interior.Color = (Hex2Rgb 'F7F7F7')
    $ws.Range('D6:D45').Interior.Color = (Hex2Rgb 'F7F7F7')
    $es = $ws.Range('B46:D48'); $es.Merge(); $es.WrapText = $true; $es.VerticalAlignment = -4160
    $es.Font.Size = 9; $es.Font.Color = (Hex2Rgb '1F3864')

    Ocultar-AvisoTexto $ws 'B6:B45'
    Ocultar-AvisoTexto $ws 'D6:D45'
    # Los nombres de rango se crean OCULTOS (3er argumento = $false): con el
    # zoom por debajo del 40 % Excel dibuja en azul el nombre de cada rango
    # visible encima de sus celdas. Ocultos siguen funcionando igual en VBA,
    # formulas y validaciones.
    foreach ($par in @(@('EDITOR_DIR', 'B6:B45'), @('EDITOR_COD', 'C6:C45'), @('EDITOR_HEX', 'D6:D45'),
            @('EDITOR_TODO', 'B6:D45'), @('EJEMPLO_SEL', 'C4'), @('ESTADO', 'B46'))) {
        [void]$wb.Names.Add($par[0], "='Simulador'!" + ($ws.Range($par[1]).Address()), $false)
    }

    # =============================================================
    #  MATRIZ DE MEMORIA 16 x 16 (celdas H:X)
    # =============================================================
    $r = $ws.Range('H3:X3'); $r.Merge(); $r.Value2 = 'Main Memory (RAM) · 256 × 8 bits (00h–FFh)'
    $r.Font.Size = 11.5; $r.Font.Bold = $true; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = -4138; $bb.Color = (Hex2Rgb '1F3864')
    $cols16 = @('I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X')
    for ($k = 0; $k -lt 16; $k++) {
        $c = $ws.Range("$($cols16[$k])4"); $c.Value2 = ('{0:X}' -f $k)
        $f = $ws.Range("H$($k + 5)"); $f.Value2 = "'" + ('{0:X}0' -f $k)
    }
    $ws.Range('I4:X4').Font.Bold = $true; $ws.Range('I4:X4').HorizontalAlignment = -4108
    $ws.Range('I4:X4').Interior.Color = (Hex2Rgb '1F3864'); $ws.Range('I4:X4').Font.Color = (Hex2Rgb 'FFFFFF')
    $ws.Range('H5:H20').Font.Bold = $true; $ws.Range('H5:H20').HorizontalAlignment = -4108
    $ws.Range('H5:H20').Interior.Color = (Hex2Rgb '1F3864'); $ws.Range('H5:H20').Font.Color = (Hex2Rgb 'FFFFFF')
    $ws.Range('H4').Interior.Color = (Hex2Rgb '1F3864')
    $g = $ws.Range('I5:X20')
    $g.Font.Name = 'Consolas'; $g.Font.Size = 9.5; $g.HorizontalAlignment = -4108
    Ocultar-AvisoTexto $ws 'I5:X20'
    [void]$wb.Names.Add('MEM_GRID', "='Simulador'!" + $g.Address(), $false)

    # leyenda
    $ley = @(@('I21', 'C6DBF5', 'J21', 'Código 00h–7Fh'), @('N21', 'C2EACF', 'O21', 'Datos 80h–FFh'),
        @('S21', 'FFE699', 'T21', 'leída'), @('V21', 'F8CBAD', 'W21', 'escrita'))
    foreach ($l in $ley) {
        $ws.Range($l[0]).Interior.Color = (Hex2Rgb $l[1]); $ws.Range($l[0]).Borders.LineStyle = 1
        $ws.Range($l[2]).Value2 = $l[3]; $ws.Range($l[2]).Font.Size = 8.5
    }
    foreach ($sg in @(@('Y5:Y12', 'SEGMENTO DE CÓDIGO', 'C6DBF5', '2C4A7A'), @('Y13:Y20', 'SEGMENTO DE DATOS', 'C2EACF', '2D6A4A'))) {
        $rs = $ws.Range($sg[0]); $rs.Merge(); $rs.Value2 = $sg[1]; $rs.Orientation = 90
        $rs.HorizontalAlignment = -4108; $rs.VerticalAlignment = -4108; $rs.WrapText = $false
        $rs.Font.Bold = $true; $rs.Font.Size = 7.5; $rs.Font.Color = (Hex2Rgb $sg[3]); $rs.Interior.Color = (Hex2Rgb $sg[2])
    }
    $ws.Range('H22').Value2 = 'Marco azul grueso = celda a la que apunta el PC. Puedes escribir un byte en cualquier celda (hex, #123 decimal).'
    $ws.Range('H22').Font.Size = 8; $ws.Range('H22').Font.Italic = $true; $ws.Range('H22').Font.Color = (Hex2Rgb '595959')

    # inspector
    $r = $ws.Range('H23:X23'); $r.Merge(); $r.Value2 = 'Inspector de celda  ·  selecciona una celda de la matriz'
    $r.Font.Bold = $true; $r.Font.Size = 10.5; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb '1F3864')
    $filasInsp = @(@(24, 'Dirección', 'INSP_DIR'), @(25, 'Hexadecimal', 'INSP_HEX'), @(26, 'Binario', 'INSP_BIN'),
        @(27, 'Decimal', 'INSP_DEC'), @(28, 'Mnemónico', 'INSP_MNEM'))
    foreach ($fi in $filasInsp) {
        $e = $ws.Range("H$($fi[0]):K$($fi[0])"); $e.Merge(); $e.Value2 = $fi[1]; $e.Font.Bold = $true
        $v = $ws.Range("L$($fi[0]):X$($fi[0])"); $v.Merge(); $v.Font.Name = 'Consolas'; $v.Font.Size = 9.5
        $v.Interior.Color = (Hex2Rgb 'FAFAFA'); $v.Borders.LineStyle = 1; $v.Borders.Color = (Hex2Rgb 'D9D9D9')
        [void]$wb.Names.Add($fi[2], "='Simulador'!" + $ws.Range("L$($fi[0])").Address(), $false)
    }

    # panel del log (fórmulas sobre la hoja Log: lo más reciente arriba)
    $r = $ws.Range('H30:X30'); $r.Merge(); $r.Value2 = 'Log de micro-operaciones  ·  lo más reciente arriba (historial completo en la hoja Log)'
    $r.Font.Bold = $true; $r.Font.Size = 10.5; $r.Font.Color = (Hex2Rgb '1F3864')
    $bb = $r.Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb '1F3864')
    for ($k = 1; $k -le 18; $k++) {
        $fila = 30 + $k
        $m = $ws.Range("H$($fila):X$($fila)"); $m.Merge()
        $m.Formula = ('=IF(COUNTA(Log!$A:$A)-{0}>1,INDEX(Log!$Q:$Q,COUNTA(Log!$A:$A)-{0}),"")' -f ($k - 1))
        $m.Font.Name = 'Consolas'; $m.Font.Size = 8.5
        if ($k -eq 1) { $m.Font.Bold = $true; $m.Interior.Color = (Hex2Rgb 'FFF2CC') }
        else { $m.Font.Color = (Hex2Rgb '404040') }
    }

    # =============================================================
    #  BARRA DE CONTROL
    # =============================================================
    [void](Nueva-Etiqueta $ws 'LBL_TITULO' 6 3 275 26 'Simulador de CPU · 8 bits' 17 $true '1F3864' 1)
    [void](Nueva-Etiqueta $ws 'LBL_SUBTITULO' 6 28 275 26 'Von Neumann · ISA x86 simplificada · 256 B de RAM · ciclo Fetch → Decode → Execute → Store' 8 $false '595959' 1 $true 1)
    $bx = $script:DX; $by = 12; $bh = 32
    $botones = @(
        @('BTN_LOAD', 'LOAD', 'Btn_Load', '1F3864', 64),
        @('BTN_STEP', 'STEP', 'Btn_Step', '2E75B6', 60),
        @('BTN_INSTR', 'STEP INSTR', 'Btn_StepInstr', '2E75B6', 84),
        @('BTN_RUN', 'RUN ▶', 'Btn_Run', '548235', 66),
        @('BTN_PAUSE', 'PAUSE ‖', 'Btn_Pause', 'BF8F00', 76),
        @('BTN_RESET', '↺ RESET', 'Btn_Reset', 'C00000', 72)
    )
    foreach ($b in $botones) {
        [void](Nuevo-Boton $ws $b[0] $bx $by $b[4] $bh $b[1] $b[2] $b[3])
        $bx += $b[4] + 6
    }
    $bx += 8
    [void](Nueva-Etiqueta $ws 'LBL_VELOC' $bx 6 150 16 'Velocidad 10/10' 9 $true '1F3864' 1)
    $sb = $ws.Shapes.AddFormControl(8, $bx, 24, 150, 16)       # xlScrollBar
    $sb.Name = 'CTL_VELOC'
    $sb.ControlFormat.Min = 1; $sb.ControlFormat.Max = 10
    $sb.ControlFormat.SmallChange = 1; $sb.ControlFormat.LargeChange = 1
    $sb.ControlFormat.LinkedCell = "'_CPU'!`$B`$23"
    $sb.OnAction = 'Btn_Velocidad'
    [void](Nueva-Etiqueta $ws 'LBL_VEL_MIN' $bx 40 50 12 'lento' 7.5 $false '7F7F7F' 1)
    [void](Nueva-Etiqueta $ws 'LBL_VEL_MAX' ($bx + 100) 40 50 12 'máximo' 7.5 $false '7F7F7F' 3)
    $bx += 162
    $cb = $ws.Shapes.AddFormControl(1, $bx, 18, 110, 20)        # xlCheckBox
    $cb.Name = 'CTL_ANIMAR'
    $cb.ControlFormat.LinkedCell = "'_CPU'!`$B`$24"
    $cb.OLEFormat.Object.Caption = 'Animar datos'
    $kpi = Nueva-Etiqueta $ws 'LBL_CONTADOR' $GX 8 ($FIN_X - $GX) 20 'Instrucciones: 0    Ciclos T: 0' 11.5 $true '1F3864' 1
    $kpi.Fill.Visible = -1; $kpi.Fill.ForeColor.RGB = (Hex2Rgb 'E3EAF6'); $kpi.TextFrame2.MarginLeft = 8; $kpi.TextFrame2.VerticalAnchor = 3
    [void](Nueva-Etiqueta $ws 'LBL_AYUDA' $GX 30 ($FIN_X - $GX) 24 'STEP = 1 micro-operación (1 ciclo de reloj) · STEP INSTR = 1 instrucción · RUN usa la velocidad del deslizador; sin "Animar datos" va mucho más rápido.' 8 $false '595959' 1 $true 1)

    # botón de cargar ejemplo, sobre D4
    $d4 = $ws.Range('D4')
    [void](Nuevo-Boton $ws 'BTN_EJEMPLO' ([double]$d4.Left + 2) ([double]$d4.Top + 1) ([double]$d4.Width - 4) ([double]$d4.Height - 2) 'Cargar' 'Btn_Ejemplo' '1F3864')
    $ws.Shapes.Item('BTN_EJEMPLO').TextFrame2.TextRange.Font.Size = 8.5

    # =============================================================
    #  DIAGRAMA (orden = capas: lo último queda encima)
    # =============================================================
    foreach ($p in $Paneles) {
        [void](Nueva-Caja $ws $p.n (PX $p.x) (PY $p.y) (PL $p.w) (PL $p.h) $p.fill $p.line 1)
        $colTit = if ($p.n -eq 'PANEL_UC') { '2C4A7A' } elseif ($p.n -eq 'PANEL_UAL') { '5B3F99' } else { '8C4526' }
        if ($p.titulo) { [void](Nueva-Etiqueta $ws ("TIT_" + $p.n) (PX $p.x) (PY ($p.y - 17)) 240 14 $p.titulo (10.5 * $FS) $true $colTit 1) }
    }

    # --- panel izquierdo: fases, decodificador, microprograma ---
    foreach ($fz in $Fases) {
        $sh = Nueva-Caja $ws $fz.n (PX $fz.x) (PY $FaseGeo.y) (PL $FaseGeo.w) (PL $FaseGeo.h) $PAL.FASE_OFF '7F7F7F' 0.75 5
        Set-Texto $sh $fz.t (9.5 * $FS) $true '7F7F7F' 2
    }
    $pd = $PanelDecod
    [void](Nueva-Caja $ws $pd.n (PX $pd.x) (PY $pd.y) (PL $pd.w) (PL $pd.h) 'FFF2CC' 'BF8F00' 0.75 5)
    [void](Nueva-Etiqueta $ws 'DECOD_TIT' (PX ($pd.x + 5)) (PY ($pd.y + 2)) (PL 200) 12 'Decoder' (8.5 * $FS) $true '7F6000' 1)
    [void](Nueva-Etiqueta $ws 'DECOD_TXT' (PX ($pd.x + 5)) (PY ($pd.y + 16)) (PL ($pd.w - 10)) (PL 32) '' (8.5 * $FS) $false '7F6000' 1 $true 1)
    $lt = $ListaTitulo
    [void](Nueva-Etiqueta $ws $lt.n (PX $lt.x) (PY $lt.y) (PL $lt.w) (PL $lt.h) 'Microprogram' (10.5 * $FS) $true '1F3864' 1)
    $lm = $ListaMicro
    for ($i = 1; $i -le $lm.n; $i++) {
        $py = $lm.y + ($i - 1) * $lm.sep
        $sh = Nueva-Caja $ws ('MICROP_' + $i.ToString('00')) (PX $lm.x) (PY $py) (PL $lm.w) (PL $lm.h) 'FFFFFF' 'E0E0E0' 0.5 5
        Set-Texto $sh '' (9 * $FS) $false '000000' 1 $false 3 'Consolas'
        $sh.Visible = 0
    }
    $pn = $PanelNarracion
    [void](Nueva-Caja $ws $pn.n (PX $pn.x) (PY $pn.y) (PL $pn.w) (PL $pn.h) $PAL.PANEL_FILL 'BFBFBF' 0.75 5)
    [void](Nueva-Etiqueta $ws 'NARRA_TIT' (PX ($pn.x + 8)) (PY ($pn.y + 3)) (PL 200) 12 'Qué está pasando' (9 * $FS) $true '1F3864' 1)
    [void](Nueva-Etiqueta $ws 'NARRA_TXT' (PX ($pn.x + 8)) (PY ($pn.y + 18)) (PL ($pn.w - 16)) (PL 40) '' (11 * $FS) $false '262626' 1 $true 1)
    [void](Nueva-Etiqueta $ws 'LBL_LEYENDA_DIAG' (PX ($pn.x + $pn.w - 730)) (PY ($pn.y + 3)) (PL 722) 12 'Buses: azul direcciones · verde datos · morado control  ·  Naranja: camino activo  ·  Ámbar: registro que acaba de cambiar  ·  Azul marino: valor actual' (7.5 * $FS) $false '6B7280' 3)

    # --- primitivas de memoria: Read(address) y Write(address, value) ---
    $pr = @{ x = 385; y = 612; w = 176; h = 118 }
    [void](Nueva-Caja $ws 'PRIM_BOX' (PX $pr.x) (PY $pr.y) (PL $pr.w) (PL $pr.h) 'FFFFFF' $PAL.MEM_LINE 0.75 5)
    [void](Nueva-Etiqueta $ws 'PRIM_TIT' (PX ($pr.x + 6)) (PY ($pr.y + 5)) (PL ($pr.w - 12)) (PL 14) 'Primitivas de memoria' (8.5 * $FS) $true '8C4526' 1)
    [void](Nueva-Etiqueta $ws 'PRIM_TXT' (PX ($pr.x + 6)) (PY ($pr.y + 23)) (PL ($pr.w - 12)) (PL 40) ("Read(address)  →  MemRead" + [char]13 + "Write(address, value)  →  MemWrite") (8 * $FS) $false '404040' 1 $true 1)
    $ult = Nueva-Caja $ws 'PRIM_ULT' (PX ($pr.x + 8)) (PY ($pr.y + 66)) (PL ($pr.w - 16)) (PL 42) 'F4F6FA' 'BFBFBF' 0.75 5
    Set-Texto $ult '–' (10 * $FS) $true '1F3864' 2 $false 3 'Consolas'

    # --- ventana de memoria ---
    $mt = $MEM_TABLA
    $x = $mt.x
    foreach ($col in $mt.cols) {
        [void](Nueva-Etiqueta $ws ("MEMW_T" + $col.n) (PX $x) (PY ($mt.y - 14)) (PL $col.w) 11 $col.titulo (8 * $FS) $false '595959' 2)
        for ($i = 1; $i -le $mt.filas; $i++) {
            $fill = if ($i -eq $mt.filaMar) { 'FFF2CC' } else { 'FFFFFF' }
            $sh = Nueva-Caja $ws ("MEMW_" + $col.n + $i) (PX $x) (PY (FilaY $i)) (PL $col.w) (PL $mt.hFila) $fill '000000' 0.75
            Set-Texto $sh '' (9 * $FS) ($i -eq $mt.filaMar) '000000' 2 $false 3 'Consolas'
        }
        $x += $col.w
    }

    # --- registros ---
    foreach ($c in $Cajas) {
        [void](Nueva-Caja $ws ("CAJA_" + $c.n) (PX $c.x) (PY $c.y) (PL $c.w) (PL $c.h) $PAL.CAJA_FILL $PAL.CAJA_LINE 1)
        if ($c.etiqueta) { [void](Nueva-Etiqueta $ws ("ETQ_" + $c.n) (PX $c.etx) (PY $c.ety) (PL 170) (PL 16) $c.etiqueta (9.5 * $FS) $false '000000' 1) }
        if ($c.chip -gt 0) {
            $cw = [double]$c.chip; $chh = [Math]::Min(26.0, ([double]$c.h - 10))
            $cx = [double]$c.x + (([double]$c.w - $cw) / 2); $cy = [double]$c.y + (([double]$c.h - $chh) / 2)
            $chip = Nueva-Caja $ws ("VAL_" + $c.n) (PX $cx) (PY $cy) (PL $cw) (PL $chh) $PAL.VAL_FILL $PAL.VAL_LINE 0.75
            Set-Texto $chip '00h' (9.5 * $FS) $true 'FFFFFF' 2 $false 3 'Consolas'
        }
    }
    $sec = $Cajas | Where-Object { $_.n -eq 'SEC' }
    [void](Nueva-Etiqueta $ws 'SEC_TXT' (PX $sec.x) (PY ($sec.y + 30)) (PL $sec.w) (PL 30) 'READY' (14 * $FS) $true '2F5597' 2)
    $u = $CajaUno
    $sh = Nueva-Caja $ws $u.n (PX $u.x) (PY $u.y) (PL $u.w) (PL $u.h) 'FFFFFF' '000000' 0.75
    Set-Texto $sh '1' (10 * $FS) $true '000000' 2

    # --- flags ---
    $fl = $Flags
    [void](Nueva-Caja $ws ("CAJA_" + $fl.n) (PX $fl.x) (PY $fl.y) (PL $fl.w) (PL $fl.h) 'FFFFFF' '000000' 1)
    [void](Nueva-Etiqueta $ws 'ETQ_FLG' (PX $fl.etx) (PY $fl.ety) (PL 170) (PL 16) $fl.etiqueta (9.5 * $FS) $false '000000' 1)
    for ($i = 0; $i -lt 4; $i++) {
        $cx = $fl.cx0 + $i * ($fl.cw + $fl.gap)
        [void](Nueva-Etiqueta $ws ("CAP_" + $fl.celdas[$i]) (PX $cx) (PY ($fl.cy - 15)) (PL $fl.cw) (PL 13) $fl.celdas[$i] (8 * $FS) $true '404040' 2)
        $sh = Nueva-Caja $ws ("FLAG_" + $fl.celdas[$i]) (PX $cx) (PY $fl.cy) (PL $fl.cw) (PL $fl.ch) 'FFFFFF' '000000' 0.75
        Set-Texto $sh '0' (10 * $FS) $true '000000' 2 $false 3 'Consolas'
    }

    # --- ALU ---
    $a = $Alu
    $pa = PuntosAlu $a
    $ff = $ws.Shapes.BuildFreeform(0, (PX $pa[0][0]), (PY $pa[0][1]))
    for ($i = 1; $i -lt $pa.Count; $i++) { $ff.AddNodes(0, 0, (PX $pa[$i][0]), (PY $pa[$i][1])) }
    $ff.AddNodes(0, 0, (PX $pa[0][0]), (PY $pa[0][1]))
    $alu = $ff.ConvertToShape()
    $alu.Name = 'CAJA_COP'
    $alu.Fill.ForeColor.RGB = (Hex2Rgb $PAL.UAL_FILL); $alu.Line.ForeColor.RGB = (Hex2Rgb '000000'); $alu.Line.Weight = 1
    [void](Nueva-Etiqueta $ws 'ETQ_COP' (PX $a.etx) (PY $a.ety) (PL 120) (PL 16) $a.etiqueta (9.5 * $FS) $false '000000' 1)
    $acx = [double]$a.x + [double]$a.w / 2 - [double]$a.chipW / 2
    $chipAlu = Nueva-Caja $ws 'VAL_COP' (PX $acx) (PY ($a.y + 26)) (PL $a.chipW) (PL $a.chipH) $PAL.VAL_FILL $PAL.VAL_LINE 0.75
    Set-Texto $chipAlu '' (11 * $FS) $true 'FFFFFF' 2

    # --- selectores de operando (multiplexores): la base recibe las entradas ---
    foreach ($m in $Muxes) {
        $ff = $ws.Shapes.BuildFreeform(0, (PX ($m.cx - $m.mediaAbajo)), (PY $m.y1))
        $ff.AddNodes(0, 0, (PX ($m.cx + $m.mediaAbajo)), (PY $m.y1))
        $ff.AddNodes(0, 0, (PX ($m.cx + $m.mediaArriba)), (PY $m.y0))
        $ff.AddNodes(0, 0, (PX ($m.cx - $m.mediaArriba)), (PY $m.y0))
        $ff.AddNodes(0, 0, (PX ($m.cx - $m.mediaAbajo)), (PY $m.y1))
        $mx = $ff.ConvertToShape()
        $mx.Name = 'CAJA_' + $m.n
        $mx.Fill.ForeColor.RGB = (Hex2Rgb 'FFFFFF'); $mx.Line.ForeColor.RGB = (Hex2Rgb '000000'); $mx.Line.Weight = 1
        # el texto va en una etiqueta encima: Excel no centra bien el texto de una forma libre
        $tx = Nueva-Etiqueta $ws ('TXT_' + $m.n) (PX ($m.cx - $m.mediaAbajo)) (PY ($m.y0 + 1)) (PL (2 * $m.mediaAbajo)) (PL ($m.y1 - $m.y0 - 2)) $m.t (7.5 * $FS) $true '404040' 2 $false 3
        $tx.TextFrame2.TextRange.Font.Name = 'Consolas'
    }
    # --- senal Operation del Sequencer a la ALU ---
    $co = $ChipOperacion
    [void](Nueva-Etiqueta $ws 'ETQ_ALUOP' (PX $co.etx) (PY $co.ety) (PL 60) (PL 14) $co.etiqueta (8 * $FS) $false '000000' 1)
    $chipOp = Nueva-Caja $ws $co.n (PX $co.x) (PY $co.y) (PL $co.w) (PL $co.h) 'D9D9D9' 'A6A6A6' 0.75
    Set-Texto $chipOp '–' (8.5 * $FS) $true 'FFFFFF' 2 $false 3 'Consolas'

    # --- etiquetas y abanico de micro-órdenes ---
    foreach ($e in $Etiquetas) {
        [void](Nueva-Etiqueta $ws $e.n (PX $e.x) (PY $e.y) (PL $e.w) (PL $e.h) $e.t ($e.size * $FS) $e.bold $e.color 1 $true 1)
    }
    foreach ($m in $MicroFlechas) {
        $sh = Nueva-Polilinea $ws ($m.n -replace 'MICRO_', 'MFAN_') $m.pts
        $sh.Line.ForeColor.RGB = (Hex2Rgb '404040'); $sh.Line.Weight = 1
        $sh.Line.EndArrowheadStyle = 3; $sh.Line.EndArrowheadLength = 1; $sh.Line.EndArrowheadWidth = 1
    }

    # --- ARISTAS DEL CABLEADO (encima de todo lo anterior) ---
    $puntas = PuntasReposo
    $hojaA = $wb.Worksheets.Item('_Aristas')
    Set-Valor $hojaA.Range('A1') 'arista'; Set-Valor $hojaA.Range('B1') 'ini'; Set-Valor $hojaA.Range('C1') 'fin'
    Set-Valor $hojaA.Range('D1') 'color'; Set-Valor $hojaA.Range('E1') 'discontinua'
    $fa = 2
    foreach ($e in $Aristas) {
        $sh = Nueva-Polilinea $ws $e.n (PuntosArista $e 1)
        # en reposo, cada bus con el color de su tipo: direcciones, datos o control
        $colorHex = switch ($e.tipo) { 'ctrl' { $PAL.CTRL_OFF } 'dir' { $PAL.BUS_DIR } default { $PAL.BUS_DAT } }
        $sh.Line.ForeColor.RGB = (Hex2Rgb $colorHex)
        $sh.Line.Weight = 3
        $sh.Line.BeginArrowheadLength = 2; $sh.Line.BeginArrowheadWidth = 2
        $sh.Line.EndArrowheadLength = 2; $sh.Line.EndArrowheadWidth = 2
        $sh.Line.BeginArrowheadStyle = $(if ($puntas[$e.n].ini) { 3 } else { 1 })
        $sh.Line.EndArrowheadStyle = $(if ($puntas[$e.n].fin) { 3 } else { 1 })
        $disc = 0
        if ($e.n -eq 'E_FLG_SEC' -or $e.n -eq 'E_OP_ALU') { $sh.Line.DashStyle = 4; $disc = 1 }      # msoLineDash
        Set-Valor $hojaA.Cells($fa, 1) $e.n
        Set-Valor $hojaA.Cells($fa, 2) ([int]$puntas[$e.n].ini)
        Set-Valor $hojaA.Cells($fa, 3) ([int]$puntas[$e.n].fin)
        Set-Valor $hojaA.Cells($fa, 4) ([double](Hex2Rgb $colorHex))
        Set-Valor $hojaA.Cells($fa, 5) ([double]$disc)
        $fa++
    }

    # --- dato viajero (siempre encima) ---
    $dv = Nueva-Caja $ws 'DATO_VIAJERO' 0 0 50 18 'FFC000' '7F6000' 1 5
    Set-Texto $dv '' 9 $true '000000' 2 $false 3 'Consolas'
    $dv.Visible = 0

    # =============================================================
    #  RUTAS (coordenadas finales, para que el dato siga el cable)
    # =============================================================
    $hojaR = $wb.Worksheets.Item('_Rutas')
    Set-Valor $hojaR.Range('A1') 'ruta'; Set-Valor $hojaR.Range('B1') 'aristas'; Set-Valor $hojaR.Range('C1') 'nPuntos'
    $rutas = TodasLasRutas
    $fr = 2
    foreach ($id in $rutas.Keys) {
        $seq = $rutas[$id]
        $partes = @(); $pts = @()
        for ($k = 0; $k -lt $seq.Count - 1; $k++) {
            # por dentro de un selector no hay arista: solo el punto de salida
            if (EsPasoInterno $seq[$k] $seq[$k + 1]) { $pts += , $Nodos[$seq[$k + 1]]; continue }
            $ae = AristaEntre $seq[$k] $seq[$k + 1]
            $partes += ('{0}:{1}' -f $ae.e.n, $ae.dir)
            $pp = PuntosArista $ae.e $ae.dir
            $desde = if ($k -eq 0) { 0 } else { 1 }            # sin repetir el punto de unión
            for ($q = $desde; $q -lt $pp.Count; $q++) { $pts += , $pp[$q] }
        }
        Set-Valor $hojaR.Cells($fr, 1) $id
        Set-Valor $hojaR.Cells($fr, 2) ($partes -join ';')
        Set-Valor $hojaR.Cells($fr, 3) ([double]$pts.Count)
        for ($q = 0; $q -lt $pts.Count; $q++) {
            Set-Valor $hojaR.Cells($fr, (4 + 2 * $q)) ([double](PX $pts[$q][0]))
            Set-Valor $hojaR.Cells($fr, (5 + 2 * $q)) ([double](PY $pts[$q][1]))
        }
        $fr++
    }

    # =============================================================
    #  HOJAS DE ESTADO
    # =============================================================
    $cpu = $wb.Worksheets.Item('_CPU')
    $nombresCpu = @('PC', 'IR_OP', 'IR_ARG', 'MAR', 'MDR', 'AX', 'BX', 'REN1', 'REN2', 'ALU', 'ZF', 'CF', 'SF', 'OF',
        'FASE', 'MICRO', 'NMICRO', 'CICLOS', 'INSTR', 'HALT', 'CORRIENDO', 'PAUSA', 'VELOCIDAD', 'ANIMAR',
        'SALTO', 'PROG_OK', 'LOG_N', 'PC_INSTR', 'ULT_MEM', 'ULT_MEM_T', 'ULT_PC', 'ULT_LINEA', 'SEL')
    for ($k = 0; $k -lt $nombresCpu.Count; $k++) {
        Set-Valor $cpu.Cells(($k + 1), 1) $nombresCpu[$k]
        Set-Valor $cpu.Cells(($k + 1), 2) ([double]0)
    }
    Set-Valor $cpu.Range('B15') 'READY'
    Set-Valor $cpu.Range('B23') ([double]10)       # velocidad inicial: el máximo
    $cpu.Range('B24').Value2 = $true               # animación activada
    Set-Valor $cpu.Range('B29') ([double]-1)
    Set-Valor $cpu.Range('B31') ([double]-1)

    $ram = $wb.Worksheets.Item('_RAM')
    $ram.Range('A1:A256').Value2 = 0

    $mic = $wb.Worksheets.Item('_Micro')
    $enc = @('fase', 'codigo', 'texto', 'accion', 'arg1', 'arg2')
    for ($k = 0; $k -lt $enc.Count; $k++) { Set-Valor $mic.Cells(1, ($k + 1)) $enc[$k] }

    # ejemplos
    $ej = $wb.Worksheets.Item('_Ejemplos')
    Set-Valor $ej.Range('A1') 'ejemplo'; Set-Valor $ej.Range('B1') 'linea'; Set-Valor $ej.Range('D1') 'lista'
    $fe = 2; $fl2 = 2
    foreach ($nom in $Ejemplos.Keys) {
        Set-Valor $ej.Cells($fl2, 4) $nom; $fl2++
        foreach ($linea in $Ejemplos[$nom]) {
            Set-Valor $ej.Cells($fe, 1) $nom
            Set-Valor $ej.Cells($fe, 2) ("'" + $linea)
            $fe++
        }
    }
    [void]$wb.Names.Add('EJEMPLOS_LISTA', "='_Ejemplos'!`$D`$2:`$D`$" + ($fl2 - 1), $false)
    $val = $ws.Range('C4').Validation
    $val.Delete()
    $val.Add(3, 1, 1, '=EJEMPLOS_LISTA')
    Set-Valor $ws.Range('C4') ([string]@($Ejemplos.Keys)[0])

    # =============================================================
    #  HOJA LOG
    # =============================================================
    $lg = $wb.Worksheets.Item('Log')
    $encLog = @('#', 'Instr', 'Fase', 'Micro', 'Operación', 'Detalle', 'PC', 'IR', 'MAR', 'MDR', 'AX', 'BX', 'ZF', 'CF', 'SF', 'OF', 'Línea')
    for ($k = 0; $k -lt $encLog.Count; $k++) { Set-Valor $lg.Cells(1, ($k + 1)) $encLog[$k] }
    $hl = $lg.Range('A1:Q1'); $hl.Font.Bold = $true; $hl.Interior.Color = (Hex2Rgb '1F3864'); $hl.Font.Color = (Hex2Rgb 'FFFFFF')
    $lg.Cells.Font.Name = 'Consolas'; $lg.Cells.Font.Size = 9
    $anchoLog = @(6, 6, 9, 6, 26, 30, 5, 7, 5, 5, 5, 5, 4, 4, 4, 4, 70)
    for ($k = 0; $k -lt $anchoLog.Count; $k++) { $lg.Columns($k + 1).ColumnWidth = $anchoLog[$k] }
    $lg.Activate(); $xl.ActiveWindow.SplitRow = 1; $xl.ActiveWindow.FreezePanes = $true
    $xl.ActiveWindow.DisplayGridlines = $false
    $banda = $lg.Range('A2:Q5000').FormatConditions.Add(2, 0, '=AND($A2<>"",MOD(ROW(),2)=0)')
    $banda.Interior.Color = (Hex2Rgb 'F3F5F9')
    foreach ($fz in @(@('FETCH', '2E75B6'), @('DECODE', 'B7791F'), @('EXECUTE', '6B4FA0'), @('STORE', '3F7D32'))) {
        $fc = $lg.Range('C2:C5000').FormatConditions.Add(1, 3, ('="' + $fz[0] + '"'))
        $fc.Font.Color = (Hex2Rgb $fz[1]); $fc.Font.Bold = $true
    }
    $lg.Tab.Color = (Hex2Rgb '7F8FA6')

    # =============================================================
    #  HOJA TEORIA
    # =============================================================
    $te = $wb.Worksheets.Item('Teoria')
    $te.Cells.Font.Name = 'Segoe UI'; $te.Cells.Font.Size = 10
    # Cada línea: texto, tamaño, negrita de toda la línea y, opcional, los
    # nombres que van en negrita (la explicación que les sigue queda normal).
    # La tabla de la ISA va al final: la escribe el VBA desde ISA_INICIO hacia
    # abajo y borra ese bloque, así que nada puede quedar debajo de ella.
    $lineas = @(
        @('Simulador de CPU de 8 bits — guía de referencia', 16, $true),
        @('', 10, $false),
        @('1. Componentes (nombres de la lámina y del parcial)', 13, $true),
        @('C.P. = PC (Program Counter): dirección de la siguiente instrucción.', 10, $false, @('C.P. = PC (Program Counter)')),
        @('R.I. = IR (Instruction Register): opcode + operando de la instrucción en curso.', 10, $false, @('R.I. = IR (Instruction Register)')),
        @('RDM = MAR (Memory Address Register): dirección de la celda que se lee o escribe.', 10, $false, @('RDM = MAR (Memory Address Register)')),
        @('RIM = MDR (Memory Data Register): dato recién leído de la RAM o por escribir en ella.', 10, $false, @('RIM = MDR (Memory Data Register)')),
        @('Acumulador = AX (Accumulator), y BX: registros de propósito general de 8 bits.', 10, $false, @('Acumulador = AX (Accumulator), y BX')),
        @('REN1 y REN2 = TMP1 y TMP2: registros temporales de entrada de la ALU.', 10, $false, @('REN1 y REN2 = TMP1 y TMP2')),
        @('Operand 1, Operand 2 y Operation: las tres señales del Sequencer a la ALU. Los selectores eligen los operandos (TMP1 o PC; TMP2 o la constante 1) y Operation, la operación (ADD, SUB, INC, DEC, AND, OR, XOR, NOT).', 10, $false, @('Operand 1, Operand 2 y Operation')),
        @('R. Estado = Flags (Status Register): ZF, CF, SF (exigidos por el parcial) y OF (de las diapositivas).', 10, $false, @('R. Estado = Flags (Status Register)')),
        @('Decodificador = Decoder y Secuenciador = Sequencer: forman la Control Unit; interpretan el opcode y emiten las control signals.', 10, $false, @('Decodificador = Decoder y Secuenciador = Sequencer')),
        @('Internal data bus: conecta PC, IR, AX, BX, MDR, ALU y TMP1/TMP2 (como en los diagramas del 8085/8086).', 10, $false, @('Internal data bus')),
        @('', 10, $false),
        @('2. Ciclo de instrucción (una micro-operación por ciclo de reloj)', 13, $true),
        @('FETCH:   F1 MAR ← PC   ·   F2 MDR ← M[MAR]   ·   F3 IR ← MDR   ·   F4 ALU: INC con Operand 1 = PC y Operand 2 = 1 (sin flags)   ·   F5 PC ← ALU', 10, $false, @('FETCH')),
        @('DECODE:  D1 el Decoder interpreta el opcode. Si la instrucción ocupa 2 bytes prepara el operando: D2 MAR ← PC · D3 MDR ← M[MAR] · D4 IR.op ← MDR · D5–D6 PC + 1 en la ALU', 10, $false, @('DECODE')),
        @('EXECUTE: la ALU opera y actualiza los flags, se accede a memoria (LOAD/STORE) o se evalúa el salto.', 10, $false, @('EXECUTE')),
        @('STORE:   write-back: el resultado va al registro destino (AX/BX) o a la memoria (M[MAR] ← MDR).', 10, $false, @('STORE')),
        @('', 10, $false),
        @('3. Flags (bits del registro de estado)', 13, $true),
        @('ZF (cero): 1 si el resultado es 0.  Ejemplo: 42 − 42 = 0 → ZF = 1.', 10, $false, @('ZF (cero)')),
        @('CF (acarreo): 1 si hay acarreo o préstamo sin signo.  Ejemplo: 200 + 60 = 260 → no cabe en 8 bits → resultado 4, CF = 1.', 10, $false, @('CF (acarreo)')),
        @('SF (signo): copia el bit 7 (MSB) del resultado; 1 = negativo en complemento a 2.  Ejemplo: 5 − 7 = FEh → SF = 1.', 10, $false, @('SF (signo)')),
        @('OF (desbordamiento): 1 si el resultado con signo sale de −128..127.  Ejemplo: 100 + 30 = 130 → se lee como −126 → OF = 1.', 10, $false, @('OF (desbordamiento)')),
        @('Como en x86: INC y DEC no tocan CF; AND/OR/XOR ponen CF = OF = 0; NOT, MOV, LOAD y STORE no alteran flags.', 10, $false, @('INC y DEC', 'AND/OR/XOR', 'NOT, MOV, LOAD y STORE')),
        @('', 10, $false),
        @('4. Mapa de memoria (256 bytes, direcciones de 8 bits)', 13, $true),
        @('00h–7Fh: segmento de código (el PC arranca en 00h tras RESET).   80h–FFh: segmento de datos (variables).', 10, $false, @('00h–7Fh', '80h–FFh')),
        @('Una celda vacía vale 00h, que es el opcode de HLT: si el programa se sale de su código, la CPU se detiene.', 10, $false),
        @('', 10, $false),
        @('5. Sintaxis del ensamblador', 13, $true),
        @('[etiqueta:] instrucción [operandos] [; comentario]      Números: 12 (decimal), 0Ch o 0x0C (hex), 1010b (binario), −1.', 10, $false, @('Números')),
        @('ORG n  = seguir ensamblando en la dirección n.     DB a, b, ...  = reservar bytes con esos valores.', 10, $false, @('ORG n', 'DB a, b, ...')),
        @('Alias x86 aceptados: MOV reg,[dir] = LOAD · MOV [dir],reg = STORE · JE = JZ · JNE = JNZ.', 10, $false, @('Alias x86 aceptados')),
        @('', 10, $false),
        @('6. Codificación de las instrucciones', 13, $true),
        @('Nibble alto del opcode = operación (1 MOV, 2 LOAD/STORE, 3 ADD, 4 SUB, 5 CMP, 6 INC/DEC/NOT, 7 AND, 8 OR, 9 XOR, A saltos).', 10, $false, @('Nibble alto del opcode')),
        @('Nibble bajo = modo: x0 AX,imm · x1 BX,imm · x2 AX,BX · x3 BX,AX.   Instrucciones con inmediato, dirección o destino ocupan 2 bytes.', 10, $false, @('Nibble bajo')),
        @('', 10, $false),
        @('7. Nomenclatura', 13, $true),
        @('En la lámina RDM es el registro de DIRECCIONES y RIM el de DATOS. El audio del vídeo los intercambia en algún momento;', 10, $false, @('RDM', 'RIM')),
        @('aquí se sigue la diapositiva, coherente con las micro-órdenes escritas (RDM ← C.P. y RIM ← M(RDM)).', 10, $false),
        @('Bibliografía: Informática básica. Eduardo Alcalde Lancharro, Miguel García López. McGraw-Hill.', 10, $false, @('Bibliografía')),
        @('', 10, $false),
        @('8. Tabla completa de la ISA (generada desde el código VBA, ModISA)', 13, $true)
    )
    for ($k = 0; $k -lt $lineas.Count; $k++) {
        $cel = $te.Cells(($k + 1), 1)
        $texto = [string]$lineas[$k][0]
        Set-Valor $cel $texto
        $cel.Font.Size = [double]$lineas[$k][1]
        $cel.Font.Bold = [bool]$lineas[$k][2]
        if ([double]$lineas[$k][1] -ge 13) {
            $cel.Font.Color = (Hex2Rgb '1F3864')
            if ([double]$lineas[$k][1] -eq 13) {
                $bb = $te.Range(('A{0}:F{0}' -f ($k + 1))).Borders.Item(9); $bb.LineStyle = 1; $bb.Weight = 2; $bb.Color = (Hex2Rgb 'B8C4D9')
            }
        }
        if ($lineas[$k].Count -gt 3) {
            foreach ($nombre in $lineas[$k][3]) {
                $p = $texto.IndexOf([string]$nombre)
                if ($p -ge 0) { $cel.Characters($p + 1, ([string]$nombre).Length).Font.Bold = $true }
            }
        }
    }
    $filaIsa = $lineas.Count + 2
    [void]$wb.Names.Add('ISA_INICIO', "='Teoria'!" + $te.Cells($filaIsa, 1).Address(), $false)
    $te.Columns(1).ColumnWidth = 12; $te.Columns(2).ColumnWidth = 18; $te.Columns(3).ColumnWidth = 7
    $te.Columns(4).ColumnWidth = 26; $te.Columns(5).ColumnWidth = 16; $te.Columns(6).ColumnWidth = 18

    foreach ($n in @('_CPU', '_RAM', '_Micro', '_Rutas', '_Aristas', '_Ejemplos')) {
        $wb.Worksheets.Item($n).Visible = 2      # xlSheetVeryHidden
    }
    $ws.Tab.Color = (Hex2Rgb '1F3864'); $te.Tab.Color = (Hex2Rgb '2D6A4A')
    $te.Activate(); $xl.ActiveWindow.DisplayGridlines = $false

    # =============================================================
    #  VBA
    # =============================================================
    Actualizar-Vba $wb "$PSScriptRoot\vba"

    $ws.Activate()
    $xl.ActiveWindow.DisplayGridlines = $false
    $xl.ActiveWindow.DisplayHeadings = $false
    $xl.ActiveWindow.Zoom = 80
    $ws.Range('C6').Select()
    $xl.ScreenUpdating = $true

    # se guarda ANTES de ejecutar VBA: si algo fallara, el libro queda para inspeccionarlo
    $wb.SaveAs($Salida, 52)
    $sb.ControlFormat.Value = 10
    $cb.ControlFormat.Value = 1
    $res = $xl.Run('Ui_Inicializar')
    Write-Host "Inicializacion: $res"
    $wb.Save()
    $wb.Close($false)
    Write-Host "OK -> $Salida"
} catch {
    Write-Host "ERROR: $($_.Exception.Message)"
    Write-Host "  linea $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())"
    $script:fallo = $true
} finally {
    Cerrar-ExcelPropio $ctx
}
if ($script:fallo) { exit 1 }
