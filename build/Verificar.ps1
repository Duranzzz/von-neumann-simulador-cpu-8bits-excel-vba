# =====================================================================
#  Verificar.ps1 - batería de pruebas del simulador (sin interfaz).
#    1. ALU y flags        casos límite de ZF, CF, SF y OF
#    2. Ensamblador        codificación correcta y errores esperados
#    3. Programas          los 5 ejemplos corren hasta HLT con el
#                          resultado correcto en memoria
#  -RecargarVba   reemplaza antes el código VBA con el de .\vba\
#  -Guardar       al final deja el ejemplo 1 cargado y guarda el libro
# =====================================================================
param(
    [string]$Libro = '',
    [switch]$RecargarVba,
    [switch]$Guardar
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Comun.ps1"
if (-not $Libro) { $Libro = $LibroPorDefecto }

$ok = 0; $mal = 0
function Comprobar([string]$nombre, [string]$obtenido, [string]$esperado) {
    if ($obtenido -like $esperado) { $script:ok++; Write-Host ("  OK    {0,-34} {1}" -f $nombre, $obtenido) }
    else { $script:mal++; Write-Host ("  FALLA {0,-34} obtenido [{1}]  esperado [{2}]" -f $nombre, $obtenido, $esperado) }
}

$ctx = Nuevo-ExcelPropio
$xl = $ctx.App
try {
    $wb = $xl.Workbooks.Open($Libro)
    if ($RecargarVba) { Actualizar-Vba $wb "$PSScriptRoot\vba"; Write-Host 'VBA recargado desde .\vba' }

    Write-Host "`n1. ALU y flags"
    $casos = @(
        @('ADD 200+60 (acarreo)',      'ADD', 200, 60,  '4 ZF=0 CF=1 SF=0 OF=0'),
        @('ADD 100+30 (desb. signo)',  'ADD', 100, 30,  '130 ZF=0 CF=0 SF=1 OF=1'),
        @('ADD 255+1 (cero+acarreo)',  'ADD', 255, 1,   '0 ZF=1 CF=1 SF=0 OF=0'),
        @('SUB 42-42 (cero)',          'SUB', 42, 42,   '0 ZF=1 CF=0 SF=0 OF=0'),
        @('SUB 5-7 (prestamo, neg.)',  'SUB', 5, 7,     '254 ZF=0 CF=1 SF=1 OF=0'),
        @('SUB 128-1 (desb. signo)',   'SUB', 128, 1,   '127 ZF=0 CF=0 SF=0 OF=1'),
        @('CMP 23-42',                 'CMP', 23, 42,   '237 ZF=0 CF=1 SF=1 OF=0'),
        @('INC 127 (OF, CF intacto)',  'INC', 127, 0,   '128 ZF=0 CF=0 SF=1 OF=1'),
        @('INC 255 (vuelve a 0)',      'INC', 255, 0,   '0 ZF=1 CF=0 SF=0 OF=0'),
        @('DEC 128 (OF)',              'DEC', 128, 0,   '127 ZF=0 CF=0 SF=0 OF=1'),
        @('AND F0h,0Fh',               'AND', 240, 15,  '0 ZF=1 CF=0 SF=0 OF=0'),
        @('XOR FFh,0Fh',               'XOR', 255, 15,  '240 ZF=0 CF=0 SF=1 OF=0'),
        @('OR 01h,80h',                'OR', 1, 128,    '129 ZF=0 CF=0 SF=1 OF=0'),
        @('NOT 0Fh (no toca flags)',   'NOT', 15, 0,    '240 ZF=0 CF=0 SF=0 OF=0')
    )
    foreach ($c in $casos) { Comprobar $c[0] ([string]$xl.Run('Test_Alu', $c[1], $c[2], $c[3])) $c[4] }

    Write-Host "`n2. Ensamblador"
    $lineas = @(
        @('MOV AX, 5',          'OK 2 bytes | bytes: 10 05'),
        @('MOV BX, 0FFh',       'OK 2 bytes | bytes: 11 FF'),
        @('MOV AX, BX',         'OK 1 bytes | bytes: 12'),
        @('ADD BX, AX',         'OK 1 bytes | bytes: 33'),
        @('SUB AX, 1010b',      'OK 2 bytes | bytes: 40 0A'),
        @('LOAD AX, [80h]',     'OK 2 bytes | bytes: 20 80'),
        @('MOV AX, [0x81]',     'OK 2 bytes | bytes: 20 81'),
        @('STORE [82h], BX',    'OK 2 bytes | bytes: 23 82'),
        @('MOV [83h], AX',      'OK 2 bytes | bytes: 22 83'),
        @('INC AX',             'OK 1 bytes | bytes: 60'),
        @('NOT BX',             'OK 1 bytes | bytes: 65'),
        @('CMP BX, 0',          'OK 2 bytes | bytes: 51 00'),
        @('JMP 10',             'OK 2 bytes | bytes: A0 0A'),
        @('JE 20h',             'OK 2 bytes | bytes: A1 20'),
        @('JNC 5',              'OK 2 bytes | bytes: A4 05'),
        @('MOV AX, -1',         'OK 2 bytes | bytes: 10 FF'),
        @('HLT',                'OK 1 bytes | bytes: 00'),
        @('DB 1, 2, 3',         'OK 3 bytes | bytes: 01 02 03'),
        @('MOV AX, 300',        'ERR*8 bits*'),
        @('MOV AX, AX',         'ERR*no soportada*'),
        @('FOO AX',             'ERR*desconocida*'),
        @('JMP nada',           'ERR*no definida*'),
        @('LOAD AX, 5',         'ERR*no soportada*')
    )
    foreach ($l in $lineas) { Comprobar $l[0] ([string]$xl.Run('Test_Linea', $l[0])) $l[1] }

    Write-Host "`n3. Programas de ejemplo (corren hasta HLT)"
    $progs = @(
        @('1. Multiplicación por sumas sucesivas', 0x82, 15, 'M[82h] = PROD = 5 x 3'),
        @('2. c = a + b (diapositiva C++ y ASM)', 0x82, 8, 'M[82h] = C = 5 + 3'),
        @('3. Mayor de dos números (CMP + JC)', 0x82, 42, 'M[82h] = max(23, 42)'),
        @('4. Cuenta regresiva (bucle con JNZ)', 0x80, 0, 'M[80h] = CUENTA final'),
        @('5. Fibonacci hasta desbordar 8 bits (CF)', 0x80, 233, 'M[80h] = mayor Fibonacci < 256')
    )
    foreach ($p in $progs) {
        $carga = [string]$xl.Run('Test_Cargar', $p[0])
        $corr = [string]$xl.Run('Test_Correr', 20000)
        $v = [int]$xl.Run('Test_Mem', $p[1])
        Write-Host ("  {0}`n        carga: {1}`n        fin:   {2}" -f $p[0], $carga, $corr)
        Comprobar $p[3] ("{0}{1}" -f $v, $(if ($corr -like 'HALT*') { '' } else { ' (sin HLT)' })) ([string]$p[2])
    }

    if ($Guardar) {
        [void]$xl.Run('Test_Cargar', '1. Multiplicación por sumas sucesivas')
        $wb.Save()
        Write-Host "`nLibro guardado con el ejemplo 1 cargado."
    }
    $wb.Close($false)
} catch {
    Write-Host "EXCEPCION: $($_.Exception.Message)"
    $mal++
} finally {
    Cerrar-ExcelPropio $ctx
}
Write-Host ("`nRESUMEN: {0} correctas, {1} fallidas" -f $ok, $mal)
if ($mal -gt 0) { exit 1 }
