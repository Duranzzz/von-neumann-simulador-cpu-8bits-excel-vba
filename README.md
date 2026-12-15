# Simulador de CPU de 8 bits y Memoria Principal

Simulador interactivo y visual, en **Excel + VBA**, del ciclo completo de
instrucción de una CPU de arquitectura Von Neumann con un conjunto de
instrucciones tipo x86 simplificado y una memoria de 256 bytes.

Proyecto del **Primer Parcial de Arquitectura de Computadoras (SIS-131)**,
Universidad Católica Boliviana «San Pablo».

![Simulador en plena ejecución de ADD AX, BX](imgs/09-SimuladorEjecucion.png)

El diagrama reproduce la lámina de clase (Control Unit, Arithmetic Logic
Unit y Main Memory, con los nombres técnicos en inglés) y le añade lo que
pide el parcial:
registros `PC, IR, MAR, MDR, AX, BX`, flags `ZF, CF, SF` (más `OF`), un bus
interno de datos, un editor de ensamblador y la memoria completa como
matriz 16 × 16.

| Documento | Qué contiene |
|---|---|
| [Manual de uso](docs/MANUAL.md) | Dónde se escribe el código, botones, colores del editor, errores y recetas rápidas |
| [Documento del proyecto (PDF)](docs/Documento-Proyecto-SimuladorCPU.pdf) · [Word](docs/Documento-Proyecto-SimuladorCPU.docx) | Arquitectura, ciclo de instrucción, memoria, ISA, verificación y decisiones de diseño |
| [Diapositivas de la defensa](docs/Defensa-SimuladorCPU.html) | Presentación animada de 10 minutos: se abre en el navegador (F, pantalla completa) |
| [Tablero Kanban](https://github.com/users/Duranishhh/projects/6) | Las 26 tareas del proyecto con sus criterios de aceptación ([sección 11](#11-gestión-del-proyecto)) |
| [Video base](video/README.md) | El video sobre el ciclo de instrucción que sirvió de referencia, con sus láminas y la transcripción |

---

## Contenido

1. [Manual de usuario](#1-manual-de-usuario)
2. [Arquitectura](#2-arquitectura)
3. [Ciclo de instrucción](#3-ciclo-de-instrucción)
4. [Memoria](#4-memoria)
5. [Conjunto de instrucciones (ISA)](#5-conjunto-de-instrucciones-isa)
6. [Ensamblador](#6-ensamblador)
7. [Programa demostrativo y traza](#7-programa-demostrativo-y-traza)
8. [Estructura del código](#8-estructura-del-código)
9. [Construir y probar](#9-construir-y-probar)
10. [Decisiones de diseño](#10-decisiones-de-diseño)
11. [Gestión del proyecto](#11-gestión-del-proyecto)

---

## 1. Manual de usuario

1. Abre **`SimuladorCPU8bits.xlsm`** y pulsa **Habilitar contenido** en la
   barra amarilla. Sin macros la hoja se ve pero no se mueve.
   Si lo descargaste de GitHub, Excel bloquea las macros (barra roja *Riesgo
   de seguridad*): cierra el libro, clic derecho en el archivo →
   **Propiedades** → marca **Desbloquear** → **Aceptar**, y vuelve a abrirlo.
2. En la hoja **Simulador**, a la izquierda está el **editor de
   ensamblador**. Elige un programa en *Ejemplo* y pulsa **Cargar**, o
   escribe el tuyo en la columna *Código*.
3. Pulsa **LOAD**: el programa se ensambla y se carga en memoria. Las
   columnas *Dir* y *Bytes* muestran dónde quedó cada línea y su código
   máquina; si hay un error, la línea se marca en rojo y el mensaje aparece
   debajo del editor.
4. Ejecuta:

| Botón | Qué hace |
|---|---|
| **STEP** | Una micro-operación (un ciclo de reloj). |
| **STEP INSTR** | Termina la instrucción en curso. |
| **RUN ▶** | Ejecución continua hasta `HLT`. |
| **PAUSE ‖** | Detiene RUN al acabar la micro-operación en curso. |
| **↺ RESET** | Registros y PC a cero. La memoria se conserva (LOAD la recarga). |

5. **Velocidad**: el deslizador va de 1 (lento) a 10 (máximo). El dato viaja
   por los buses a velocidad constante. Desmarcando **Animar datos**, RUN se
   limita a iluminar buses y registros y va mucho más rápido.
6. Mientras corre:
   - la **línea amarilla del editor** es la instrucción en ejecución;
   - el **indicador de fases** y la lista **Microprogram** marcan la
     micro-operación actual;
   - los buses tienen el color de su tipo (**azul** direcciones, **verde**
     datos, **morado** control); el **bus activo** se ilumina en naranja por
     encima de los demás y un rótulo ámbar lleva el valor de un registro a
     otro;
   - cuando trabaja la ALU se ven las tres señales que le manda el
     Sequencer: los selectores **Op 1** y **Op 2** muestran qué operandos
     entran (TMP1 o PC; TMP2 o la constante 1) y el chip **Operation**, qué
     operación hace (`ADD`, `SUB`, `INC`…);
   - en la **matriz de memoria**, el marco azul es el PC, el amarillo la
     última celda leída y el salmón la última escrita;
   - el panel **Primitivas de memoria** muestra la última llamada
     `Read(address)` o `Write(address, value)`;
   - el **log** (abajo a la derecha, y completo en la hoja `Log`) lista cada
     micro-operación con el estado de los registros.
7. **Inspector**: selecciona cualquier celda de la matriz para ver su valor
   en hexadecimal, binario, decimal (con y sin signo) y como instrucción.
8. **Editar memoria en vivo**: escribe un byte en una celda de la matriz
   (`3F`, `#63` en decimal o `00111111b`). Sirve para cambiar un dato o una
   instrucción sin reensamblar.
9. **Cerrar**: el libro no pregunta si guardar y siempre abre en el estado
   inicial (registros a cero, log vacío y el programa del editor ensamblado).
   Para conservar un programa propio, guárdalo con **Ctrl+S** antes de
   cerrar.

---

## 2. Arquitectura

```mermaid
flowchart LR
    subgraph UC["Control Unit"]
        CLK["Clock"] --> SEC["Sequencer"]
        IR["IR"] --> DEC["Decoder"] --> SEC
        PC["PC"]
    end
    subgraph UAL["Arithmetic Logic Unit"]
        REN1["TMP1"] --> OP1[/"Operand 1"\]
        REN2["TMP2"] --> OP2[/"Operand 2"\]
        UNO["1"] --> OP2
        OP1 --> ALU{{"ALU"}}
        OP2 --> ALU
        ALU --> FLG["Flags: ZF CF SF OF"]
        AX["AX · Accumulator"]
        BX["BX"]
    end
    subgraph MEM["Main Memory · 256 × 8 bits"]
        MAR["MAR"] --> SELR["Selector"] --> RAM[("RAM 00h–FFh")]
        RAM --> MDR["MDR"]
        MDR --> RAM
    end
    BUS(("Internal<br/>data bus"))
    PC -- "address bus" --> MAR
    IR -- "address bus" --> MAR
    PC <--> BUS
    IR <--> BUS
    AX <--> BUS
    BX <--> BUS
    MDR <--> BUS
    ALU --> BUS
    BUS --> REN1
    BUS --> REN2
    PC --> OP1
    SEC -. "Operation" .-> ALU
    FLG -. "jump condition" .-> SEC
```

| Lámina | Simulador | Función |
|---|---|---|
| C.P. | **PC** | Dirección de la siguiente instrucción (8 bits). |
| R.I. | **IR** | Opcode + operando de la instrucción en curso. |
| RDM | **MAR** | Dirección de la celda que se lee o escribe. |
| RIM | **MDR** | Dato leído de la RAM o por escribir en ella. |
| Acumulador | **AX** (Accumulator) | Registro de propósito general (8 bits). |
| — | **BX** | Registro de propósito general (8 bits). |
| REN1, REN2 | **TMP1, TMP2** | Registros temporales de entrada de la ALU. |
| C.OP. | **ALU** + **Operation** | El circuito que opera; el Sequencer le dice qué hacer (`ADD`, `SUB`, `INC`, `DEC`, `AND`, `OR`, `XOR`, `NOT`). |
| — | **Op 1, Op 2** | Selectores de operando: Op 1 elige TMP1 o el PC; Op 2, TMP2 o la constante 1. |
| R. Estado | **Flags** (Status Register) | `ZF`, `CF`, `SF` y `OF`, actualizados por la ALU. |
| Decodificador, Secuenciador | **Decoder, Sequencer** | Forman la Control Unit: interpretan el opcode y emiten las control signals. |

**Flags** (semántica x86):

| Flag | Se activa cuando | Ejemplo |
|---|---|---|
| `ZF` cero | el resultado es 0 | `42 − 42 = 0` |
| `CF` acarreo | hay acarreo o préstamo sin signo | `200 + 60 = 260` → resultado `04h`, CF = 1 |
| `SF` signo | el bit 7 del resultado es 1 (negativo en complemento a 2) | `5 − 7 = FEh` |
| `OF` desbordamiento | el resultado con signo sale de −128..127 | `100 + 30 = 130` → se lee como −126 |

`INC` y `DEC` no tocan `CF`; `AND`, `OR` y `XOR` ponen `CF = OF = 0`; `NOT`,
`MOV`, `LOAD` y `STORE` no alteran ningún flag.

---

## 3. Ciclo de instrucción

Cada instrucción se descompone en micro-operaciones, una por ciclo de reloj,
agrupadas en las cuatro fases del parcial. La Control Unit escribe el
**microprograma** de la instrucción en curso y lo ejecuta fila a fila.

| Fase | Micro-operaciones |
|---|---|
| **FETCH** | `F1 MAR ← PC` · `F2 MDR ← M[MAR]` · `F3 IR ← MDR` · el PC se incrementa **en la ALU**: `F4 ALU INC` con Operand 1 = PC y Operand 2 = 1 (sin flags) · `F5 PC ← ALU` |
| **DECODE** | `D1` el Decoder interpreta el opcode, identifica el modo y avisa al Sequencer. Si la instrucción ocupa 2 bytes, prepara el operando: `D2 MAR ← PC` · `D3 MDR ← M[MAR]` · `D4 IR.op ← MDR` · `D5`–`D6` PC + 1 en la ALU |
| **EXECUTE** | La ALU opera y actualiza los flags (`TMP1 ← reg`, `TMP2 ← operando`, `ALU` con su Operation; `INC` y `DEC` toman el 1 por el selector Op 2), se accede a memoria (`MAR ← IR.op`, `MDR ← M[MAR]`) o se evalúa el salto (`Sequencer consulta ZF`, `PC ← IR.op`). |
| **STORE** | Write-back: `reg ← ALU`, `reg ← MDR` o `M[MAR] ← MDR`. |

Ejemplo, `ADD AX, 05h` (2 bytes): F1–F5, D1–D6, `E1 TMP1 ← AX`,
`E2 TMP2 ← IR.op`, `E3 ALU ADD` (Op 1 = TMP1, Op 2 = TMP2), `S1 AX ← ALU`:
15 ciclos.

Como en la lámina de clase («el CP se autoincrementa en 1 utilizando la
UAL»), no hay un incrementador aparte. El Sequencer maneja la ALU con tres
señales: **Operand 1** (el selector elige TMP1 o el PC), **Operand 2** (TMP2
o la constante 1) y **Operation** (la operación). Para el PC + 1 pone
Operand 1 = PC, Operand 2 = 1 y Operation = `INC`, y en el ciclo siguiente
el resultado vuelve al PC. En esa operación el Sequencer **no habilita la
carga del registro de estado**: si el incremento cambiara ZF, un `CMP`
seguido de `JZ` perdería su resultado al buscar el `JZ`.

---

## 4. Memoria

- **256 posiciones de 8 bits**, direcciones `00h`–`FFh` (una dirección de 8
  bits da 2⁸ = 256 celdas).
- **Segmento de código** `00h–7Fh` y **segmento de datos** `80h–FFh`,
  separados en la matriz por color (azul y verde), por una línea divisoria
  entre `7Fh` y `80h` y por un rótulo lateral para cada segmento.
- Primitivas `MemRead(dir)` y `MemWrite(dir, valor)` en `ModMemoria` (las
  `Read(address)` / `Write(address, value)` del enunciado; `Write` es una
  palabra reservada de VBA). Cada llamada se ve en vivo en el panel
  **Primitivas de memoria** del diagrama —amarillo para `Read(11h) → 32h`,
  salmón para `Write(82h, 0Fh)`—, en la narración y en el log.
- Una celda vacía vale `00h`, que es el opcode de `HLT`: si un programa se
  sale de su código, la CPU se detiene en lugar de ejecutar basura.

![Matriz de memoria con los segmentos de código y datos](imgs/10-MatrizMemoria.png)

![La instrucción STORE escribe en 82h y el panel muestra Write(82h, 00h)](imgs/13-PrimitivasMemoria.png)

---

## 5. Conjunto de instrucciones (ISA)

Codificación sistemática del opcode: el **nibble alto es la operación** y el
**nibble bajo el modo**.

| Nibble alto | Operación | | Nibble bajo | Modo | Bytes |
|:---:|---|---|:---:|---|:---:|
| `0` | HLT, NOP | | `x0` | `AX, imm` | 2 |
| `1` | MOV | | `x1` | `BX, imm` | 2 |
| `2` | LOAD / STORE | | `x2` | `AX, BX` | 1 |
| `3` `4` `5` | ADD, SUB, CMP | | `x3` | `BX, AX` | 1 |
| `6` | INC, DEC, NOT | | | | |
| `7` `8` `9` | AND, OR, XOR | | | | |
| `A` | JMP, JZ, JNZ, JC, JNC, JS, JNS | | | | |

Tabla completa, generada desde el código (`ModISA`):

<!-- ISA:INICIO -->
| Opcode | Instrucción | Bytes | Operación | Flags | Modo |
|:---:|---|:---:|---|:---:|---|
| `00h` | `HLT` | 1 | Detiene el reloj (fin del programa) | - | implícito |
| `01h` | `NOP` | 1 | No opera | - | implícito |
| `10h` | `MOV AX, imm8` | 2 | AX ← imm | - | inmediato |
| `11h` | `MOV BX, imm8` | 2 | BX ← imm | - | inmediato |
| `12h` | `MOV AX, BX` | 1 | AX ← BX | - | registro |
| `13h` | `MOV BX, AX` | 1 | BX ← AX | - | registro |
| `20h` | `LOAD AX, [dir]` | 2 | AX ← M[dir] | - | directo (memoria) |
| `21h` | `LOAD BX, [dir]` | 2 | BX ← M[dir] | - | directo (memoria) |
| `22h` | `STORE [dir], AX` | 2 | M[dir] ← AX | - | directo (memoria) |
| `23h` | `STORE [dir], BX` | 2 | M[dir] ← BX | - | directo (memoria) |
| `30h` | `ADD AX, imm8` | 2 | AX ← AX + imm | ZF CF SF OF | inmediato |
| `31h` | `ADD BX, imm8` | 2 | BX ← BX + imm | ZF CF SF OF | inmediato |
| `32h` | `ADD AX, BX` | 1 | AX ← AX + BX | ZF CF SF OF | registro |
| `33h` | `ADD BX, AX` | 1 | BX ← BX + AX | ZF CF SF OF | registro |
| `40h` | `SUB AX, imm8` | 2 | AX ← AX - imm | ZF CF SF OF | inmediato |
| `41h` | `SUB BX, imm8` | 2 | BX ← BX - imm | ZF CF SF OF | inmediato |
| `42h` | `SUB AX, BX` | 1 | AX ← AX - BX | ZF CF SF OF | registro |
| `43h` | `SUB BX, AX` | 1 | BX ← BX - AX | ZF CF SF OF | registro |
| `50h` | `CMP AX, imm8` | 2 | flags ← AX - imm | ZF CF SF OF | inmediato |
| `51h` | `CMP BX, imm8` | 2 | flags ← BX - imm | ZF CF SF OF | inmediato |
| `52h` | `CMP AX, BX` | 1 | flags ← AX - BX | ZF CF SF OF | registro |
| `53h` | `CMP BX, AX` | 1 | flags ← BX - AX | ZF CF SF OF | registro |
| `60h` | `INC AX` | 1 | AX ← AX + 1 | ZF SF OF | registro |
| `61h` | `INC BX` | 1 | BX ← BX + 1 | ZF SF OF | registro |
| `62h` | `DEC AX` | 1 | AX ← AX - 1 | ZF SF OF | registro |
| `63h` | `DEC BX` | 1 | BX ← BX - 1 | ZF SF OF | registro |
| `64h` | `NOT AX` | 1 | AX ← NOT AX | - | registro |
| `65h` | `NOT BX` | 1 | BX ← NOT BX | - | registro |
| `70h` | `AND AX, imm8` | 2 | AX ← AX AND imm | ZF CF SF OF | inmediato |
| `71h` | `AND BX, imm8` | 2 | BX ← BX AND imm | ZF CF SF OF | inmediato |
| `72h` | `AND AX, BX` | 1 | AX ← AX AND BX | ZF CF SF OF | registro |
| `73h` | `AND BX, AX` | 1 | BX ← BX AND AX | ZF CF SF OF | registro |
| `80h` | `OR AX, imm8` | 2 | AX ← AX OR imm | ZF CF SF OF | inmediato |
| `81h` | `OR BX, imm8` | 2 | BX ← BX OR imm | ZF CF SF OF | inmediato |
| `82h` | `OR AX, BX` | 1 | AX ← AX OR BX | ZF CF SF OF | registro |
| `83h` | `OR BX, AX` | 1 | BX ← BX OR AX | ZF CF SF OF | registro |
| `90h` | `XOR AX, imm8` | 2 | AX ← AX XOR imm | ZF CF SF OF | inmediato |
| `91h` | `XOR BX, imm8` | 2 | BX ← BX XOR imm | ZF CF SF OF | inmediato |
| `92h` | `XOR AX, BX` | 1 | AX ← AX XOR BX | ZF CF SF OF | registro |
| `93h` | `XOR BX, AX` | 1 | BX ← BX XOR AX | ZF CF SF OF | registro |
| `A0h` | `JMP dir` | 2 | PC ← dir | - | salto directo |
| `A1h` | `JZ dir` | 2 | si ZF=1: PC ← dir | - | salto directo |
| `A2h` | `JNZ dir` | 2 | si ZF=0: PC ← dir | - | salto directo |
| `A3h` | `JC dir` | 2 | si CF=1: PC ← dir | - | salto directo |
| `A4h` | `JNC dir` | 2 | si CF=0: PC ← dir | - | salto directo |
| `A5h` | `JS dir` | 2 | si SF=1: PC ← dir | - | salto directo |
| `A6h` | `JNS dir` | 2 | si SF=0: PC ← dir | - | salto directo |
<!-- ISA:FIN -->

---

## 6. Ensamblador

Ensamblador de **dos pasadas** (la primera calcula direcciones y etiquetas,
la segunda resuelve operandos y escribe los bytes).

```
[etiqueta:] instrucción [operando[, operando]] [; comentario]
```

- Números: `12` (decimal), `0Ch` o `0x0C` (hexadecimal), `1010b` (binario),
  `-1` (complemento a 2).
- Memoria: `[80h]` o `[etiqueta]`. Destinos de salto: `etiqueta` o dirección.
- Directivas: `ORG n` (seguir en la dirección `n`) y `DB a, b, …` (bytes de
  datos).
- Alias x86: `MOV reg, [dir]` = `LOAD`, `MOV [dir], reg` = `STORE`,
  `JE` = `JZ`, `JNE` = `JNZ`.

Errores detectados: instrucción desconocida, combinación de operandos no
soportada, valor que no cabe en 8 bits, etiqueta repetida o no definida,
solapamiento de bytes y programa fuera de memoria.

---

## 7. Programa demostrativo y traza

**Multiplicación por sumas sucesivas** (`PROD = NUM1 × NUM2`, con
`NUM1 = 5`, `NUM2 = 3`): un bucle que resta 1 a `NUM2` y suma `NUM1` al
producto hasta que `NUM2` llega a cero (`CMP` + `JZ`).

```asm
        MOV AX, 0          ; 00: 10 00   producto parcial = 0
        STORE [PROD], AX   ; 02: 22 82
bucle:  LOAD BX, [NUM2]    ; 04: 21 81   BX = veces que faltan
        CMP BX, 0          ; 06: 51 00   ZF = 1 cuando llega a 0
        JZ fin             ; 08: A1 16
        DEC BX             ; 0A: 63
        STORE [NUM2], BX   ; 0B: 23 81
        LOAD AX, [PROD]    ; 0D: 20 82
        LOAD BX, [NUM1]    ; 0F: 21 80
        ADD AX, BX         ; 11: 32      PROD = PROD + NUM1
        STORE [PROD], AX   ; 12: 22 82
        JMP bucle          ; 14: A0 04
fin:    HLT                ; 16: 00

        ORG 80h            ; segmento de datos
NUM1:   DB 5               ; 80: 05
NUM2:   DB 3               ; 81: 03
PROD:   DB 0               ; 82: 00  -> termina en 0Fh (15)
```

Traza de registros al final de cada instrucción (generada ejecutando el
programa en el simulador):

<!-- TRAZA:INICIO -->
| # | Dir | Instrucción | Ciclos | PC | AX | BX | ZF | CF | SF | OF | Efecto |
|---:|:---:|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|:---:|---|
| 1 | `00h` | `MOV AX, 00h` | 13 | 02h | 0 | 0 | 0 | 0 | 0 | 0 | - |
| 2 | `02h` | `STORE [82h], AX` | 14 | 04h | 0 | 0 | 0 | 0 | 0 | 0 | M[82h] = 00h |
| 3 | `04h` | `LOAD BX, [81h]` | 14 | 06h | 0 | 3 | 0 | 0 | 0 | 0 | BX = M[81h] |
| 4 | `06h` | `CMP BX, 00h` | 15 | 08h | 0 | 3 | 0 | 0 | 0 | 0 | solo flags |
| 5 | `08h` | `JZ 16h` | 14 | 0Ah | 0 | 3 | 0 | 0 | 0 | 0 | no salta |
| 6 | `0Ah` | `DEC BX` | 9 | 0Bh | 0 | 2 | 0 | 0 | 0 | 0 | - |
| 7 | `0Bh` | `STORE [81h], BX` | 14 | 0Dh | 0 | 2 | 0 | 0 | 0 | 0 | M[81h] = 02h |
| 8 | `0Dh` | `LOAD AX, [82h]` | 14 | 0Fh | 0 | 2 | 0 | 0 | 0 | 0 | AX = M[82h] |
| 9 | `0Fh` | `LOAD BX, [80h]` | 14 | 11h | 0 | 5 | 0 | 0 | 0 | 0 | BX = M[80h] |
| 10 | `11h` | `ADD AX, BX` | 10 | 12h | 5 | 5 | 0 | 0 | 0 | 0 | - |
| 11 | `12h` | `STORE [82h], AX` | 14 | 14h | 5 | 5 | 0 | 0 | 0 | 0 | M[82h] = 05h |
| 12 | `14h` | `JMP 04h` | 13 | 04h | 5 | 5 | 0 | 0 | 0 | 0 | salta a 04h |
| 13 | `04h` | `LOAD BX, [81h]` | 14 | 06h | 5 | 2 | 0 | 0 | 0 | 0 | BX = M[81h] |
| 14 | `06h` | `CMP BX, 00h` | 15 | 08h | 5 | 2 | 0 | 0 | 0 | 0 | solo flags |
| 15 | `08h` | `JZ 16h` | 14 | 0Ah | 5 | 2 | 0 | 0 | 0 | 0 | no salta |
| 16 | `0Ah` | `DEC BX` | 9 | 0Bh | 5 | 1 | 0 | 0 | 0 | 0 | - |
| 17 | `0Bh` | `STORE [81h], BX` | 14 | 0Dh | 5 | 1 | 0 | 0 | 0 | 0 | M[81h] = 01h |
| 18 | `0Dh` | `LOAD AX, [82h]` | 14 | 0Fh | 5 | 1 | 0 | 0 | 0 | 0 | AX = M[82h] |
| 19 | `0Fh` | `LOAD BX, [80h]` | 14 | 11h | 5 | 5 | 0 | 0 | 0 | 0 | BX = M[80h] |
| 20 | `11h` | `ADD AX, BX` | 10 | 12h | 10 | 5 | 0 | 0 | 0 | 0 | - |
| 21 | `12h` | `STORE [82h], AX` | 14 | 14h | 10 | 5 | 0 | 0 | 0 | 0 | M[82h] = 0Ah |
| 22 | `14h` | `JMP 04h` | 13 | 04h | 10 | 5 | 0 | 0 | 0 | 0 | salta a 04h |
| 23 | `04h` | `LOAD BX, [81h]` | 14 | 06h | 10 | 1 | 0 | 0 | 0 | 0 | BX = M[81h] |
| 24 | `06h` | `CMP BX, 00h` | 15 | 08h | 10 | 1 | 0 | 0 | 0 | 0 | solo flags |
| 25 | `08h` | `JZ 16h` | 14 | 0Ah | 10 | 1 | 0 | 0 | 0 | 0 | no salta |
| 26 | `0Ah` | `DEC BX` | 9 | 0Bh | 10 | 0 | 1 | 0 | 0 | 0 | - |
| 27 | `0Bh` | `STORE [81h], BX` | 14 | 0Dh | 10 | 0 | 1 | 0 | 0 | 0 | M[81h] = 00h |
| 28 | `0Dh` | `LOAD AX, [82h]` | 14 | 0Fh | 10 | 0 | 1 | 0 | 0 | 0 | AX = M[82h] |
| 29 | `0Fh` | `LOAD BX, [80h]` | 14 | 11h | 10 | 5 | 1 | 0 | 0 | 0 | BX = M[80h] |
| 30 | `11h` | `ADD AX, BX` | 10 | 12h | 15 | 5 | 0 | 0 | 0 | 0 | - |
| 31 | `12h` | `STORE [82h], AX` | 14 | 14h | 15 | 5 | 0 | 0 | 0 | 0 | M[82h] = 0Fh |
| 32 | `14h` | `JMP 04h` | 13 | 04h | 15 | 5 | 0 | 0 | 0 | 0 | salta a 04h |
| 33 | `04h` | `LOAD BX, [81h]` | 14 | 06h | 15 | 0 | 0 | 0 | 0 | 0 | BX = M[81h] |
| 34 | `06h` | `CMP BX, 00h` | 15 | 08h | 15 | 0 | 1 | 0 | 0 | 0 | solo flags |
| 35 | `08h` | `JZ 16h` | 14 | 16h | 15 | 0 | 1 | 0 | 0 | 0 | ZF=1: salta a 16h |
| 36 | `16h` | `HLT` | 7 | 17h | 15 | 0 | 1 | 0 | 0 | 0 | fin |

Total: 36 instrucciones, 470 ciclos de reloj.
<!-- TRAZA:FIN -->

Otros ejemplos incluidos: `c = a + b` (el de la diapositiva *Conexión con
C++ y ASM*), mayor de dos números (`CMP` + `JC`), cuenta regresiva (`JNZ`) y
Fibonacci hasta desbordar 8 bits (`JC`; termina en 233).

---

## 8. Estructura del código

| Carpeta o archivo | Contenido |
|---|---|
| [`SimuladorCPU8bits.xlsm`](SimuladorCPU8bits.xlsm) | El simulador (libro generado) |
| [`build/`](build) | Scripts que generan y prueban el libro; el VBA en [`build/vba/`](build/vba) |
| [`docs/`](docs) | Manual, documento del proyecto (Word y PDF) y diapositivas |
| [`imgs/`](imgs) | Capturas del proyecto: tablero y commits (`01`–`05`), README (`06`–`08`) y simulador (`09`–`13`) |
| [`video/`](video) | Material del video base: láminas (`01`–`10`), transcripción y acceso directo |

El `.xlsm` se **genera** con scripts: así el diseño es reproducible y el
historial de Git muestra cambios legibles en texto.

```
build/
├── Layout.ps1            Geometría del diagrama y grafo del cableado
├── Generar-Simulador.ps1 Construye el libro completo
├── Verificar.ps1         Batería de pruebas (ALU, ensamblador, programas)
├── Exportar-Doc.ps1      Regenera la tabla ISA y la traza de este README
├── Captura.ps1           Imagen PNG de una hoja o de un rango (para documentar)
├── Probar-Vba.ps1        Recarga solo el VBA sobre el libro ya generado
├── Diagnosticar-Vba.ps1  Localiza el módulo que rompe la compilación
├── Emitir-Svg.ps1        Vista previa SVG del diagrama
├── Comun.ps1             Instancia de Excel propia y utilidades
├── doc/
│   ├── generar-docx.js      Genera el documento Word del proyecto
│   └── Actualizar-Word.ps1  Actualiza su índice y lo exporta a PDF
└── vba/
    ├── ModISA.bas           ROM de decodificación: tabla de instrucciones
    ├── ModCPU.bas           Registros, flags y ALU
    ├── ModMemoria.bas       RAM de 256 B, matriz 16×16 e inspector
    ├── ModEnsamblador.bas   Ensamblador de dos pasadas y ejemplos
    ├── ModSecuenciador.bas  Control Unit: microprogramas y log
    ├── ModAnimacion.bas     Buses, dato viajero, paneles y velocidad
    ├── ModInterfaz.bas      Botones y API de pruebas
    ├── ModUtil.bas          Formatos, tiempos y textos
    ├── HojaSimulador.cls.txt  Eventos de la hoja (edición e inspector)
    └── ThisWorkbook.cls.txt   Eventos del libro (estado inicial al abrir, cerrar sin guardar)
```

Cada módulo tiene una responsabilidad: el Parcial 2 (bus del sistema, E/S,
interrupciones) puede añadirse como módulos nuevos sin rehacer los
existentes. El cableado del diagrama es un grafo de datos (`Layout.ps1`): un
bus nuevo es una arista más, y las rutas entre componentes se calculan solas.

---

## 9. Construir y probar

Requisitos: Excel para Windows y la opción *Confiar en el acceso al modelo de
objetos de proyectos de VBA* (Opciones → Centro de confianza → Configuración
de macros).

```powershell
powershell -ExecutionPolicy Bypass -File build\Generar-Simulador.ps1
powershell -ExecutionPolicy Bypass -File build\Verificar.ps1
powershell -ExecutionPolicy Bypass -File build\Exportar-Doc.ps1
```

`Verificar.ps1` comprueba 42 casos: flags de la ALU en los casos límite,
codificación y mensajes de error del ensamblador, y que los cinco ejemplos
lleguen a `HLT` con el resultado correcto en memoria.

El documento del proyecto (`docs/Documento-Proyecto-SimuladorCPU.docx` y su
PDF) se genera con Node y Word:

```powershell
cd build\doc
npm install
node generar-docx.js
powershell -ExecutionPolicy Bypass -File .\Actualizar-Word.ps1 -Pdf
```

---

## 10. Decisiones de diseño

- **La lámina como base, los nombres en inglés.** El diagrama respeta la
  disposición de la lámina de clase, pero los componentes y registros usan su
  nombre técnico en inglés (`MAR`, `MDR`, `Decoder`, `Sequencer`…); la tabla
  de arriba y la hoja Teoria dan la equivalencia con la lámina.
  En la lámina RDM es el registro de **direcciones** y RIM el de **datos**;
  el audio del vídeo los intercambia en algún momento, y aquí se sigue la
  diapositiva, coherente con `RDM ← C.P.` y `RIM ← M(RDM)`.
- **Bus interno de datos.** Con dos registros de propósito general, la ALU y
  el MDR, los buses punto a punto se volvían una maraña; el bus compartido es
  además el modelo de los diagramas del 8085/8086 de las diapositivas.
- **El PC se incrementa en la ALU**, como en la lámina, en dos ciclos: la
  ALU hace `INC` con Operand 1 = PC y Operand 2 = 1, y luego el resultado
  vuelve al PC desde la salida de la ALU (no desde `AX`, que es un registro
  del programador y se perdería). La operación no toca los flags: si no, un
  salto condicional leería el flag del incremento y no el de la instrucción
  anterior. El programa demostrativo tarda 470 ciclos (408 con un
  incrementador propio).
- **El operando se busca en DECODE** («preparar los operandos»), como los
  ciclos de lectura de operando del 8085 tras el ciclo de búsqueda del opcode.
- **`HLT = 00h`**: memoria vacía detiene la CPU.
- **Flags con semántica x86** (ver sección 2), porque el parcial pide una
  «x86 de 8 bits».
- **Estado en hojas ocultas**, no en variables de VBA: sobrevive a un
  reinicio del proyecto y permite enlazar el deslizador y la casilla.

Notas técnicas para quien toque el código:

- En VBA toda declaración de nivel de módulo (`Const`, `Type`, `Dim`) va
  **antes del primer procedimiento**; si no, VBA da *Variable not defined* y
  no compila nada.
- VBA no distingue mayúsculas: un parámetro llamado `t` tapa la función `T()`
  de `ModUtil`.
- Los `.bas` se mantienen en ASCII (la importación los pasa a la página de
  códigos ANSI); los textos con tilde usan `T("direcci~on")`.
- Los `.ps1` con tildes se guardan en UTF-8 **con BOM** (PowerShell 5.1).
- En PowerShell, `[Math]::Min(255, 0.7)` devuelve `1` (elige la sobrecarga
  entera) y dentro de `@(...)` la coma liga más fuerte que la suma.

---

## 11. Gestión del proyecto

El trabajo se organizó en un [tablero Kanban](https://github.com/users/Duranishhh/projects/6)
de GitHub Projects con cinco columnas: *Backlog*, *To Do*, *In Progress*,
*In Review / Testing* y *Done*. Cada tarea es un issue del repositorio con descripción,
objetivo, criterios de aceptación, responsable, fecha y enlace a lo que
entrega; las tarjetas avanzan columna por columna y se cierran al cumplir sus
criterios.

| Tipo | Tareas |
|---|---|
| `design` | Análisis del enunciado, arquitectura y mapa de memoria, ISA (#1–#3) |
| `feature` | Memoria, CPU, Control Unit, ensamblador, animación, controles, log, ejemplos, resaltado, hoja Teoria, segmentos y primitivas, rediseño (#4–#11, #15, #22–#24) |
| `infra` | Construcción automática del libro, entrega de enlaces (#12, #21) |
| `testing` | Batería de pruebas automáticas (#13) |
| `bug` | Avisos de «número almacenado como texto» (#17) |
| `docs` | Documentación, diapositivas, revisión, capturas, ensayo, documento APA, imágenes (#14, #16, #18–#20, #25, #26) |

Los commits siguen el formato `tipo(ámbito): descripción` y citan la tarea
que entregan con `Refs #N`.

---

**Bibliografía**

- Alcalde Lancharro, E., y García López, M. *Informática básica*. McGraw-Hill.
- Filippi, J. (2020, 15 de junio). *2 Estructura de un computador Ciclo de
  Instrucción Ej1* [Video]. YouTube. https://www.youtube.com/watch?v=q4MAxVeNny4
- Diapositivas de la materia: *Ciclos del CPU*, *Hitos y Registros* y
  *Componentes*.
