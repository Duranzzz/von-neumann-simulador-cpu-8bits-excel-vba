# =====================================================================
#  Layout.ps1 - Fuente única de verdad del DIAGRAMA de la CPU.
#
#  Coordenadas en el sistema de la lámina del profesor (1024 x 810).
#  El generador las escala y desplaza para encajarlas en la hoja.
#
#  El cableado se modela como un GRAFO:
#    - NODOS    puntos con nombre: puertos (borde de un componente) o
#               uniones (junctions) sobre el bus interno de datos.
#    - ARISTAS  polilínea entre dos nodos (con codos opcionales). Cada
#               arista es una forma en Excel que se ilumina.
#    - RUTAS    secuencia de nodos que recorre un dato. Las del bus de
#               datos se generan solas (cualquier origen -> destino).
#
#  Nombres: se mantienen los de la lámina y se añaden los del parcial:
#    C.P. = PC   R.I. = IR   RDM = MAR   RIM = MDR   Acumulador = AX
#    R.Estado = Flags (ZF, CF, SF, OF)
# =====================================================================

$Global:PAL = @{
    UC_FILL = 'DCE7F6'; UC_LINE = '9DB4D8'
    UAL_FILL = 'ECE7F8'; UAL_LINE = 'B3A3DB'
    MEM_FILL = 'FBE9DF'; MEM_LINE = 'E4A98A'
    CAJA_LINE = '2B3441'; CAJA_FILL = 'FFFFFF'
    BUS_OFF = 'A6A6A6'; BUS_ON = 'ED7D31'; CTRL_OFF = '7B61A8'
    # buses en reposo segun su tipo (el activo siempre es naranja)
    BUS_DIR = '2E75B6'; BUS_DAT = '548235'
    VAL_FILL = '1E3A5F'; VAL_LINE = '12263F'; VAL_TEXT = 'FFFFFF'
    FLASH = 'FFC000'
    TXT = '000000'; TXT_TENUE = '7F7F7F'; FONDO = 'FFFFFF'
    PANEL_FILL = 'F4F6FA'; PASO_ON = 'ED7D31'
    FASE_OFF = 'E7E6E6'; FASE_FETCH = '5B9BD5'; FASE_DECODE = 'FFC000'
    FASE_EXEC = '8E7CC3'; FASE_STORE = '70AD47'
    FLAG_ON = '1E3A5F'; FLAG_OFF = 'FFFFFF'
}

$Global:LAM_W = 1024
$Global:LAM_H = 812

# --- bloques -------------------------------------------------------------
$Global:Paneles = @(
    @{ n = 'PANEL_UC';  x = 20;  y = 22;  w = 458; h = 293; fill = $PAL.UC_FILL;  line = $PAL.UC_LINE;  titulo = 'Control Unit' }
    @{ n = 'PANEL_UAL'; x = 552; y = 22;  w = 454; h = 296; fill = $PAL.UAL_FILL; line = $PAL.UAL_LINE; titulo = 'Arithmetic Logic Unit (ALU)' }
    @{ n = 'PANEL_MEM'; x = 370; y = 372; w = 550; h = 366; fill = $PAL.MEM_FILL; line = $PAL.MEM_LINE; titulo = '' }
)

# --- registros y bloques funcionales -------------------------------------
#   etiqueta encima de la caja; chip = ancho del chip de valor (0 = sin chip)
$Global:Cajas = @(
    @{ n = 'RELOJ'; x = 38;  y = 78;  w = 67;  h = 49; etiqueta = 'Clock';          etx = 48;  ety = 58;  chip = 58 }
    @{ n = 'SEC';   x = 140; y = 62;  w = 140; h = 98; etiqueta = 'Sequencer';      etx = 152; ety = 42;  chip = 0 }
    @{ n = 'DEC';   x = 320; y = 62;  w = 138; h = 48; etiqueta = 'Decoder';        etx = 320; ety = 42;  chip = 126 }
    @{ n = 'IR';    x = 320; y = 150; w = 138; h = 47; etiqueta = 'IR';             etx = 320; ety = 130; chip = 96 }
    @{ n = 'PC';    x = 360; y = 238; w = 56;  h = 46; etiqueta = 'PC';             etx = 348; ety = 218; chip = 46 }

    @{ n = 'REN1';  x = 792; y = 256; w = 74;  h = 28; etiqueta = '';               etx = 0;   ety = 0;   chip = 66 }
    @{ n = 'REN2';  x = 884; y = 256; w = 74;  h = 28; etiqueta = '';               etx = 0;   ety = 0;   chip = 66 }
    @{ n = 'AX';    x = 575; y = 250; w = 85;  h = 38; etiqueta = 'AX (Accumulator)'; etx = 572; ety = 231; chip = 78 }
    @{ n = 'BX';    x = 670; y = 250; w = 85;  h = 38; etiqueta = 'BX';             etx = 670; ety = 231; chip = 78 }

    @{ n = 'MAR';   x = 405; y = 425; w = 173; h = 45; etiqueta = 'MAR';            etx = 405; ety = 405; chip = 62 }
    @{ n = 'SEL';   x = 385; y = 522; w = 137; h = 48; etiqueta = 'Selector';       etx = 385; ety = 502; chip = 62 }
    @{ n = 'MDR';   x = 722; y = 425; w = 170; h = 45; etiqueta = 'MDR';            etx = 722; ety = 405; chip = 80 }
)

# constante "1": entrada del selector del operando 2. La usan INC, DEC y el
# PC + 1 de la busqueda, que tambien lo calcula la ALU (no hay incrementador)
$Global:CajaUno = @{ n = 'UNO'; x = 962; y = 205; w = 24; h = 24; t = '1' }

# Selectores de operando (multiplexores) a la entrada de la ALU. El Sequencer
# elige que entra en cada una: Operand 1 = TMP1 o PC; Operand 2 = TMP2 o 1.
#   cx = centro; la base (entradas) va abajo y el lado corto (salida) arriba
$Global:Muxes = @(
    @{ n = 'MUXA'; cx = 829; y0 = 204; y1 = 230; mediaArriba = 13; mediaAbajo = 25; t = 'Op 1' }
    @{ n = 'MUXB'; cx = 921; y0 = 204; y1 = 230; mediaArriba = 13; mediaAbajo = 25; t = 'Op 2' }
)
# Operation: la senal de control con la que el Sequencer elige la operacion de
# la ALU (ADD, SUB, INC, DEC, AND, OR, XOR, NOT)
$Global:ChipOperacion = @{ n = 'VAL_ALUOP'; x = 954; y = 100; w = 48; h = 22; etx = 948; ety = 84; etiqueta = 'Operation' }

# Flags: caja con 4 celdas de 1 bit
$Global:Flags = @{
    n = 'FLG'; x = 575; y = 48; w = 160; h = 52; etiqueta = 'Flags (Status Register)'; etx = 575; ety = 29
    celdas = @('ZF', 'CF', 'SF', 'OF'); cx0 = 581; cy = 68; cw = 34; ch = 26; gap = 4
}

# ALU: trapecio invertido con muesca en V (freeform)
$Global:Alu = @{ n = 'COP'; x = 800; y = 48; w = 150; h = 128; etiqueta = 'ALU'; etx = 862; ety = 29; chipW = 58; chipH = 28 }

function Global:PuntosAlu($a) {
    $x0 = [double]$a.x; $y0 = [double]$a.y
    $x1 = $x0 + [double]$a.w; $y1 = $y0 + [double]$a.h
    $xc = $x0 + [double]$a.w / 2; $mu = $y1 - 30
    # OJO: en PowerShell la coma liga más fuerte que la aritmética;
    # por eso cada coordenada va entre paréntesis o precomputada.
    return @(
        , @($x0, $y0)
        , @($x1, $y0)
        , @(($x1 - 18), $y1)
        , @(($xc + 16), $y1)
        , @($xc, $mu)
        , @(($xc - 16), $y1)
        , @(($x0 + 18), $y1)
    )
}

# --- ventana de memoria dentro del diagrama (8 filas, la 4ª = MAR) -------
$Global:MEM_TABLA = @{
    x = 620; y = 505; hFila = 28.75; filas = 8; filaMar = 4
    cols = @(
        @{ n = 'D'; w = 52; titulo = 'Dir' }
        @{ n = 'H'; w = 44; titulo = 'Hex' }
        @{ n = 'B'; w = 104; titulo = 'Binario' }
    )
}
function Global:FilaY([int]$i) { return $Global:MEM_TABLA.y + ($i - 1) * $Global:MEM_TABLA.hFila }

# --- panel izquierdo: fases, decodificador y microprograma ---------------
$Global:Fases = @(
    @{ n = 'FASE_FETCH';   t = 'FETCH';   x = 20;  color = $PAL.FASE_FETCH }
    @{ n = 'FASE_DECODE';  t = 'DECODE';  x = 96;  color = $PAL.FASE_DECODE }
    @{ n = 'FASE_EXECUTE'; t = 'EXECUTE'; x = 172; color = $PAL.FASE_EXEC }
    @{ n = 'FASE_STORE';   t = 'STORE';   x = 248; color = $PAL.FASE_STORE }
)
$Global:FaseGeo = @{ y = 332; w = 70; h = 28 }
$Global:PanelDecod = @{ n = 'PANEL_DECOD'; x = 20; y = 368; w = 298; h = 50 }
$Global:ListaTitulo = @{ n = 'LBL_MICROPROG'; x = 20; y = 425; w = 298; h = 20 }
# 15 filas: el microprograma mas largo (ADD AX, imm) tiene F1-F5, D1-D6, E1-E3 y S1
$Global:ListaMicro = @{ x = 20; y = 448; w = 298; h = 17; sep = 19.2; n = 15 }

# --- narración bajo el diagrama ------------------------------------------
$Global:PanelNarracion = @{ n = 'PANEL_NARRA'; x = 20; y = 748; w = 986; h = 60 }

# --- etiquetas sueltas ----------------------------------------------------
$Global:Etiquetas = @(
    @{ n = 'LBL_MICRO';  x = 148; y = 246; w = 160; h = 18; t = 'Control signals';         size = 11; bold = $false; color = '000000' }
    @{ n = 'LBL_MEMTIT'; x = 588; y = 466; w = 200; h = 18; t = 'Memory (window at MAR)'; size = 10; bold = $false; color = '000000' }
    @{ n = 'LBL_REN1';   x = 793; y = 286; w = 34;  h = 16; t = 'TMP 1';                size = 9;  bold = $false; color = '000000' }
    @{ n = 'LBL_REN2';   x = 924; y = 286; w = 40;  h = 16; t = 'TMP 2';                size = 9;  bold = $false; color = '000000' }
    @{ n = 'LBL_BUSDAT'; x = 470; y = 332; w = 170; h = 14; t = 'Internal data bus (8-bit)'; size = 8.5; bold = $true; color = '548235' }
    @{ n = 'LBL_BUSDIR'; x = 336; y = 462; w = 50;  h = 26; t = 'Address bus'; size = 8; bold = $true; color = '2E75B6' }
    @{ n = 'LBL_BUSCTL'; x = 300; y = 23;  w = 120; h = 13; t = 'control: flags → sequencer'; size = 7.5; bold = $false; color = '2F5597' }
)

# --- micro-órdenes decorativas bajo el secuenciador ----------------------
$Global:MicroFlechas = @()
for ($i = 0; $i -lt 8; $i++) {
    $mx = 152 + $i * 16.5
    $Global:MicroFlechas += , @{ n = "MICRO_$i"; pts = @(@($mx, 160), @($mx, 214)) }
}

# =====================================================================
#  GRAFO DEL CABLEADO
# =====================================================================
$BY = 350   # altura del bus interno de datos

$Global:Nodos = [ordered]@{
    # --- control / direcciones (lámina) ---
    P_PC_ADDR = @(374, 286);  P_MAR_IN_PC = @(403, 455)
    P_IR_ADDR = @(332, 199);  P_MAR_IN_IR = @(403, 437)
    P_MAR_OUT = @(455, 472);  P_SEL_IN = @(455, 520)
    P_SEL_OUT = @(524, 546);  P_MEM_IN = @(618, 605)
    P_MEM_OUT = @(822, 598);  P_MDR_IN_MEM = @(850, 472)
    P_MDR_OUT_MEM = @(866, 472); P_MEM_WR = @(822, 612)
    P_IR_DEC = @(389, 150);   P_DEC_IN = @(389, 112)
    P_DEC_SEC = @(318, 86);   P_SEC_IN = @(284, 86)
    P_FLG_SEC = @(573, 60);   P_SEC_TOP = @(262, 60)
    # --- UAL ---
    P_ALU_FLG = @(801, 74);   P_FLG_IN = @(737, 74)
    P_REN1_OUT = @(829, 256); P_ALU_A = @(829, 178)
    P_REN2_OUT = @(921, 256); P_ALU_B = @(921, 178)
    # selectores: entrada de abajo (TMP), entrada lateral (PC o 1) y salida
    P_MUXA_IN = @(829, 230);  P_MUXA_L = @(810, 217);  P_MUXA_OUT = @(829, 204)
    P_MUXB_IN = @(921, 230);  P_MUXB_R = @(940, 217);  P_MUXB_OUT = @(921, 204)
    P_UNO = @(962, 217);      P_PC_OPA = @(416, 250)
    P_OP_CHIP = @(954, 111);  P_ALU_OPIN = @(942, 111)
    # --- puertos sobre el bus de datos ---
    P_PC_BUS = @(404, 286);   P_IR_BUS = @(450, 199)
    P_AX = @(617, 290);       P_BX = @(712, 290)
    P_ALU_OUT = @(812, 150);  P_MDR_BUS = @(800, 423)
    P_REN1_IN = @(829, 284);  P_REN2_IN = @(921, 284)
    # --- uniones del bus de datos (ordenadas de izquierda a derecha) ---
    J_PC = @(404, $BY); J_IR = @(450, $BY); J_AX = @(617, $BY); J_BX = @(712, $BY)
    J_ALU = @(775, $BY); J_MDR = @(800, $BY); J_REN1 = @(829, $BY); J_REN2 = @(921, $BY)
}

#   n = nombre de la forma;  a -> b = sentido en que se dibuja
#   codos = puntos intermedios;  tipo = dir | dat | ctrl
$Global:Aristas = @(
    @{ n = 'E_PC_MAR';  a = 'P_PC_ADDR';  b = 'P_MAR_IN_PC';  codos = @(, @(374, 455)); tipo = 'dir' }
    @{ n = 'E_IR_MAR';  a = 'P_IR_ADDR';  b = 'P_MAR_IN_IR';  codos = @(, @(332, 437)); tipo = 'dir' }
    @{ n = 'E_MAR_SEL'; a = 'P_MAR_OUT';  b = 'P_SEL_IN';     codos = @();             tipo = 'dir' }
    @{ n = 'E_SEL_MEM'; a = 'P_SEL_OUT';  b = 'P_MEM_IN';     codos = @(@(566, 546), @(566, 605)); tipo = 'dir' }
    @{ n = 'E_MEM_MDR'; a = 'P_MEM_OUT';  b = 'P_MDR_IN_MEM'; codos = @(, @(850, 598)); tipo = 'dat' }
    @{ n = 'E_MDR_MEM'; a = 'P_MDR_OUT_MEM'; b = 'P_MEM_WR';  codos = @(, @(866, 612)); tipo = 'dat' }
    @{ n = 'E_IR_DEC';  a = 'P_IR_DEC';   b = 'P_DEC_IN';     codos = @();             tipo = 'dat' }
    @{ n = 'E_DEC_SEC'; a = 'P_DEC_SEC';  b = 'P_SEC_IN';     codos = @();             tipo = 'ctrl' }
    @{ n = 'E_FLG_SEC'; a = 'P_FLG_SEC';  b = 'P_SEC_TOP';    codos = @(@(508, 60), @(508, 38), @(262, 38)); tipo = 'ctrl' }
    @{ n = 'E_ALU_FLG'; a = 'P_ALU_FLG';  b = 'P_FLG_IN';     codos = @();             tipo = 'dat' }
    # --- operandos de la ALU: TMP -> selector -> ALU, PC -> selector 1, 1 -> selector 2 ---
    @{ n = 'E_REN1_MUXA'; a = 'P_REN1_OUT'; b = 'P_MUXA_IN';  codos = @();             tipo = 'dat' }
    @{ n = 'E_MUXA_ALU';  a = 'P_MUXA_OUT'; b = 'P_ALU_A';    codos = @();             tipo = 'dat' }
    @{ n = 'E_PC_MUXA';   a = 'P_PC_OPA';   b = 'P_MUXA_L';   codos = @(@(436, 250), @(436, 217)); tipo = 'dat' }
    @{ n = 'E_REN2_MUXB'; a = 'P_REN2_OUT'; b = 'P_MUXB_IN';  codos = @();             tipo = 'dat' }
    @{ n = 'E_MUXB_ALU';  a = 'P_MUXB_OUT'; b = 'P_ALU_B';    codos = @();             tipo = 'dat' }
    @{ n = 'E_UNO_MUXB';  a = 'P_UNO';      b = 'P_MUXB_R';   codos = @();             tipo = 'dat' }
    # senal Operation del Sequencer a la ALU
    @{ n = 'E_OP_ALU';    a = 'P_OP_CHIP';  b = 'P_ALU_OPIN'; codos = @();             tipo = 'ctrl' }
    # --- ramales (puerto <-> bus) ---
    @{ n = 'E_S_PC';   a = 'P_PC_BUS';  b = 'J_PC';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_IR';   a = 'P_IR_BUS';  b = 'J_IR';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_AX';   a = 'P_AX';      b = 'J_AX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_BX';   a = 'P_BX';      b = 'J_BX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_S_ALU';  a = 'P_ALU_OUT'; b = 'J_ALU';  codos = @(, @(775, 150)); tipo = 'dat' }
    @{ n = 'E_S_MDR';  a = 'P_MDR_BUS'; b = 'J_MDR';  codos = @(); tipo = 'dat' }
    @{ n = 'E_S_REN1'; a = 'J_REN1';    b = 'P_REN1_IN'; codos = @(); tipo = 'dat' }
    @{ n = 'E_S_REN2'; a = 'J_REN2';    b = 'P_REN2_IN'; codos = @(); tipo = 'dat' }
    # --- tramos del bus interno ---
    @{ n = 'E_B_PC_IR';    a = 'J_PC';   b = 'J_IR';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_IR_AX';    a = 'J_IR';   b = 'J_AX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_AX_BX';    a = 'J_AX';   b = 'J_BX';   codos = @(); tipo = 'dat' }
    @{ n = 'E_B_BX_ALU';   a = 'J_BX';   b = 'J_ALU';  codos = @(); tipo = 'dat' }
    @{ n = 'E_B_ALU_MDR';  a = 'J_ALU';  b = 'J_MDR';  codos = @(); tipo = 'dat' }
    @{ n = 'E_B_MDR_REN1'; a = 'J_MDR';  b = 'J_REN1'; codos = @(); tipo = 'dat' }
    @{ n = 'E_B_REN1_REN2'; a = 'J_REN1'; b = 'J_REN2'; codos = @(); tipo = 'dat' }
)

# Rutas punto a punto (control, direcciones, memoria y UAL)
$Global:RutasFijas = [ordered]@{
    'PC>MAR'   = @('P_PC_ADDR', 'P_MAR_IN_PC')
    'IR>MAR'   = @('P_IR_ADDR', 'P_MAR_IN_IR')
    'MAR>SEL'  = @('P_MAR_OUT', 'P_SEL_IN')
    'SEL>MEM'  = @('P_SEL_OUT', 'P_MEM_IN')
    'MEM>MDR'  = @('P_MEM_OUT', 'P_MDR_IN_MEM')
    'MDR>MEM'  = @('P_MDR_OUT_MEM', 'P_MEM_WR')
    'IR>DEC'   = @('P_IR_DEC', 'P_DEC_IN')
    'DEC>SEC'  = @('P_DEC_SEC', 'P_SEC_IN')
    'FLG>SEC'  = @('P_FLG_SEC', 'P_SEC_TOP')
    'ALU>FLG'  = @('P_ALU_FLG', 'P_FLG_IN')
    # operandos: cada ruta cruza su selector por la entrada elegida
    'REN1>ALU' = @('P_REN1_OUT', 'P_MUXA_IN', 'P_MUXA_OUT', 'P_ALU_A')
    'PC>ALU'   = @('P_PC_OPA', 'P_MUXA_L', 'P_MUXA_OUT', 'P_ALU_A')
    'REN2>ALU' = @('P_REN2_OUT', 'P_MUXB_IN', 'P_MUXB_OUT', 'P_ALU_B')
    'UNO>ALU'  = @('P_UNO', 'P_MUXB_R', 'P_MUXB_OUT', 'P_ALU_B')
    'OP>ALU'   = @('P_OP_CHIP', 'P_ALU_OPIN')
}

# Componentes enganchados al bus de datos: puerto, unión y papel
#   rol: E = solo escribe en el bus, L = solo lee, EL = ambos
$Global:EnBus = [ordered]@{
    PC   = @{ p = 'P_PC_BUS';  j = 'J_PC';   rol = 'EL' }
    IR   = @{ p = 'P_IR_BUS';  j = 'J_IR';   rol = 'EL' }
    AX   = @{ p = 'P_AX';      j = 'J_AX';   rol = 'EL' }
    BX   = @{ p = 'P_BX';      j = 'J_BX';   rol = 'EL' }
    ALU  = @{ p = 'P_ALU_OUT'; j = 'J_ALU';  rol = 'E' }
    MDR  = @{ p = 'P_MDR_BUS'; j = 'J_MDR';  rol = 'EL' }
    REN1 = @{ p = 'P_REN1_IN'; j = 'J_REN1'; rol = 'L' }
    REN2 = @{ p = 'P_REN2_IN'; j = 'J_REN2'; rol = 'L' }
}
$Global:OrdenBus = @('J_PC', 'J_IR', 'J_AX', 'J_BX', 'J_ALU', 'J_MDR', 'J_REN1', 'J_REN2')

# Todas las rutas: fijas + todas las combinaciones del bus de datos
function Global:TodasLasRutas {
    $r = [ordered]@{}
    foreach ($k in $Global:RutasFijas.Keys) { $r[$k] = $Global:RutasFijas[$k] }
    foreach ($o in $Global:EnBus.Keys) {
        if ($Global:EnBus[$o].rol -notmatch 'E') { continue }
        foreach ($d in $Global:EnBus.Keys) {
            if ($d -eq $o -or $Global:EnBus[$d].rol -notmatch 'L') { continue }
            $io = [array]::IndexOf($Global:OrdenBus, $Global:EnBus[$o].j)
            $id = [array]::IndexOf($Global:OrdenBus, $Global:EnBus[$d].j)
            $paso = if ($id -gt $io) { 1 } else { -1 }
            $seq = @($Global:EnBus[$o].p)
            for ($k = $io; $k -ne ($id + $paso); $k += $paso) { $seq += $Global:OrdenBus[$k] }
            $seq += $Global:EnBus[$d].p
            $r["$o>$d"] = $seq
        }
    }
    return $r
}

# Pasos por DENTRO de un selector: la ruta cruza el multiplexor sin arista
# dibujada (el dato viajero pasa por dentro; el selector se ilumina desde VBA)
$Global:PasosInternos = @('P_MUXA_IN|P_MUXA_OUT', 'P_MUXA_L|P_MUXA_OUT', 'P_MUXB_IN|P_MUXB_OUT', 'P_MUXB_R|P_MUXB_OUT')
function Global:EsPasoInterno([string]$u, [string]$v) {
    return ($Global:PasosInternos -contains "$u|$v") -or ($Global:PasosInternos -contains "$v|$u")
}

# Busca la arista entre dos nodos y el sentido (+1 = a->b, -1 = b->a)
function Global:AristaEntre([string]$u, [string]$v) {
    foreach ($e in $Global:Aristas) {
        if ($e.a -eq $u -and $e.b -eq $v) { return @{ e = $e; dir = 1 } }
        if ($e.a -eq $v -and $e.b -eq $u) { return @{ e = $e; dir = -1 } }
    }
    throw "No hay arista entre $u y $v"
}

# Puntos de una arista en el sentido pedido
function Global:PuntosArista($e, [int]$dir) {
    $pts = @(, $Global:Nodos[$e.a])
    foreach ($c in $e.codos) { $pts += , $c }
    $pts += , $Global:Nodos[$e.b]
    if ($dir -lt 0) { [array]::Reverse($pts) }
    return , $pts
}

# Puntas de flecha en reposo: en el extremo que es PUERTO destino de
# alguna ruta. Los ramales de componentes bidireccionales llevan doble
# punta, como en los diagramas de bloques clásicos.
function Global:PuntasReposo {
    $rutas = TodasLasRutas
    $res = @{}
    foreach ($e in $Global:Aristas) { $res[$e.n] = @{ ini = $false; fin = $false } }
    foreach ($id in $rutas.Keys) {
        $seq = $rutas[$id]
        $u = $seq[$seq.Count - 2]; $v = $seq[$seq.Count - 1]
        $ae = AristaEntre $u $v
        if ($ae.dir -gt 0) { $res[$ae.e.n].fin = $true } else { $res[$ae.e.n].ini = $true }
    }
    foreach ($c in $Global:EnBus.Keys) {
        $ae = AristaEntre $Global:EnBus[$c].p $Global:EnBus[$c].j
        switch ($Global:EnBus[$c].rol) {
            'EL' { $res[$ae.e.n].ini = $true; $res[$ae.e.n].fin = $true }
            # solo escribe: la punta va hacia el bus (extremo de la unión)
            'E'  { if ($ae.dir -gt 0) { $res[$ae.e.n].fin = $true } else { $res[$ae.e.n].ini = $true } }
        }
    }
    return $res
}
