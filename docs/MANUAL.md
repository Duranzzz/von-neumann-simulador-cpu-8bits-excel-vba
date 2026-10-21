# Manual de uso — Simulador de CPU de 8 bits

Guía práctica del archivo `SimuladorCPU8bits.xlsm`: qué hay en la pantalla,
**dónde se escribe el código** y qué hace cada control.

---

## 1. Abrir el simulador

1. Abre `SimuladorCPU8bits.xlsm` con Excel de escritorio (no funciona en
   Excel para web: necesita macros VBA).
2. Aparece una barra amarilla de seguridad: pulsa **Habilitar contenido**.
   Sin eso verás el diagrama, pero ningún botón responderá.
3. Si el archivo viene de una descarga y Excel lo abre en *Vista protegida*,
   pulsa antes **Habilitar edición**.
4. Trabaja siempre en la hoja **Simulador**. Las otras dos (`Log` y
   `Teoria`) son de consulta.
5. Al abrirlo, la CPU está siempre en su **estado inicial**: registros a
   cero, log vacío y el programa del editor ya cargado en memoria. Al
   cerrarlo **no pregunta si guardar**: lo que pasó durante la ejecución no
   se guarda. Si escribiste un programa propio y quieres conservarlo, pulsa
   **Ctrl+S** antes de cerrar; al volver a abrir, el programa seguirá en el
   editor.

> Si los botones no hacen nada, o Excel muestra una barra roja *Riesgo de
> seguridad* (pasa con los archivos descargados de GitHub): cierra el libro,
> clic derecho en el archivo → Propiedades → marca **Desbloquear** →
> Aceptar, y vuelve a abrirlo.

---

## 2. Mapa de la pantalla

![Zonas de la hoja Simulador](../imgs/12-SimuladorInicio.png)

| Zona | Dónde está | Para qué sirve |
|---|---|---|
| **Barra de control** | Arriba | Botones, velocidad y contadores. |
| **Editor** | Izquierda | Aquí escribes el programa en ensamblador. |
| **Diagrama** | Centro | La CPU: Control Unit, ALU y memoria. |
| **Matriz de memoria** | Derecha arriba | Los 256 bytes de RAM (`00h`–`FFh`). |
| **Inspector** | Derecha, bajo la matriz | Detalle de la celda que selecciones. |
| **Log** | Derecha abajo | Las últimas micro-operaciones ejecutadas. |
| **Panel inferior** | Bajo el diagrama | Explica en palabras lo que acaba de pasar. |

---

## 3. Dónde se escribe el código

**Solo en la columna `Código`, de la fila 6 a la 45** (40 líneas). Son las
celdas **`C6:C45`**, las de fondo blanco bajo el encabezado *Código*.

```
        A    B         C                        D
   4         Ejemplo:  [desplegable]            [Cargar]
   5         Dir       Código                   Bytes
   6         00        MOV AX, 5                10 05     <- escribe aquí
   7         02        HLT                      00        <- y aquí
  ...
  45
  46        (mensajes de estado: errores y confirmaciones)
```

- **`Dir`** (columna B) y **`Bytes`** (columna D) **no se escriben a mano**:
  las rellena el botón `LOAD` con la dirección donde quedó cada línea y su
  código máquina. Si escribes ahí, se borrará en el siguiente `LOAD`.
- **Una instrucción por línea.** Puedes dejar líneas en blanco.
- Si el texto de una línea es muy largo, Excel lo encoge para que quepa; no
  pasa nada, se sigue ensamblando igual.
- Para empezar rápido: elige un programa en el desplegable **Ejemplo** (celda
  `C4`) y pulsa **Cargar**. Eso escribe el ejemplo en el editor y lo carga.

### Formato de una línea

```
[etiqueta:]  instrucción  [operando[, operando]]   [; comentario]
```

| Elemento | Regla | Ejemplo |
|---|---|---|
| Etiqueta | letras, dígitos y `_`; termina en `:` | `bucle:` |
| Instrucción | una de la tabla del apartado 6 | `ADD` |
| Registro | `AX` o `BX` | `ADD AX, BX` |
| Inmediato | un número | `MOV AX, 5` |
| Dirección de memoria | entre corchetes | `LOAD AX, [80h]` o `LOAD AX, [NUM1]` |
| Destino de salto | etiqueta o dirección, **sin** corchetes | `JMP bucle` |
| Comentario | desde `;` hasta el final | `; producto = 0` |

**Números**: `12` decimal · `0Ch` o `0x0C` hexadecimal · `1010b` binario ·
`-1` negativo (se guarda como `FFh`, complemento a 2). Todo debe caber en un
byte: 0–255 (o −128 a 127 con signo).

### Directivas

| Directiva | Qué hace | Ejemplo |
|---|---|---|
| `ORG n` | Sigue ensamblando en la dirección `n` | `ORG 80h` |
| `DB v, v, …` | Reserva bytes de datos con esos valores | `NUM1: DB 5` |

**Convención**: el código va al principio (desde `00h`, que es donde arranca
el PC) y los datos después de `ORG 80h`. No es obligatorio, pero la matriz
colorea `00h–7Fh` como código y `80h–FFh` como datos, así se ve más claro.

### El apóstrofo que ves en la barra de fórmulas

Si pinchas una línea del editor verás arriba algo como `'        MOV AX, 0`.
Ese apóstrofo **no forma parte del programa**: es la marca de Excel para
decir «esto es texto, no lo interpretes». Se usa porque, sin ella, Excel
convertiría `10 05` en una fecha o trataría una línea que empiece por `-`
como una fórmula. No se ve en la celda y el ensamblador no lo lee. Cuando
escribes tú, **no necesitas ponerlo**.

El `;` sí es parte del lenguaje: **todo lo que va detrás es un comentario**
y el ensamblador lo ignora, igual que `//` en C++.

### Los colores del editor

Al cargar o escribir, cada palabra se colorea según lo que el ensamblador
entendió de ella. Sirve como comprobación: si una instrucción no se pinta
del color que esperas, es que no la reconoce.

| Color | Qué es |
|---|---|
| Gris claro en cursiva | Comentario: no se ensambla |
| Morado en negrita | Etiqueta (`bucle:`) o referencia a una etiqueta |
| Azul | Transferencia: `MOV` |
| Azul oscuro | Acceso a memoria: `LOAD`, `STORE`, y los operandos `[dir]` |
| Verde | Aritmética: `ADD`, `SUB`, `CMP`, `INC`, `DEC` |
| Verde azulado | Lógica: `AND`, `OR`, `XOR`, `NOT` |
| Naranja | Saltos: `JMP`, `JZ`, `JNZ`, `JC`… |
| Rojo | Control (`HLT`, `NOP`) **y también toda palabra que no reconoce** |
| Gris oscuro | Directivas `ORG` y `DB` |
| Magenta | Registros `AX` y `BX` |
| Ámbar | Números |

Si escribes `MOVE AX, 5` la primera palabra saldrá en rojo antes incluso de
pulsar `LOAD`: es la pista de que esa mnemónica no existe.

### ¿Y si escribo ensamblador de x86 «de verdad»?

No se ensamblará, y es normal: este simulador implementa un subconjunto
didáctico de 8 bits, no el juego de instrucciones completo de Intel. Las
diferencias que más se notan:

| x86 real | Aquí |
|---|---|
| `mov eax, ebx` (32 bits) | `MOV AX, BX` (8 bits) |
| Registros `EAX, EBX, ECX, EDX, ESI…` | Solo `AX` y `BX` |
| `mov eax, [ebx+4]` (indirecto e indexado) | Solo directo: `LOAD AX, [80h]` |
| `mul`, `div`, `push`, `pop`, `call`, `ret` | No existen (la multiplicación se hace con un bucle de sumas) |
| Valores hasta 2³²−1 | Hasta 255 |

Sí se aceptan, por comodidad, cuatro formas escritas como en x86:
`MOV AX, [dir]` equivale a `LOAD`, `MOV [dir], AX` a `STORE`, `JE` a `JZ` y
`JNE` a `JNZ`.

### Ejemplo mínimo completo

```asm
        LOAD AX, [NUM1]    ; AX = primer numero
        LOAD BX, [NUM2]    ; BX = segundo numero
        ADD AX, BX         ; AX = AX + BX
        STORE [RES], AX    ; guarda el resultado
        HLT                ; detiene el reloj

        ORG 80h            ; datos
NUM1:   DB 5
NUM2:   DB 3
RES:    DB 0
```

Tras `LOAD`, el resultado aparece en `RES` (dirección `82h`) cuando el
programa termina.

---

## 4. Botones

| Botón | Qué hace | Cuándo usarlo |
|---|---|---|
| **LOAD** | Ensambla el editor y carga el programa en memoria. Pone los registros a cero. | Siempre que cambies el código. |
| **STEP** | Ejecuta **una micro-operación** (un ciclo de reloj). | Para explicar el ciclo con detalle. |
| **STEP INSTR** | Termina la instrucción en curso. | Para avanzar instrucción a instrucción. |
| **RUN ▶** | Ejecuta sin parar hasta `HLT`. | Para ver el programa completo. |
| **PAUSE ‖** | Detiene `RUN` al acabar la micro-operación actual. | Para congelar algo interesante. |
| **↺ RESET** | Registros y PC a cero. **La memoria no se toca.** | Para repetir desde el principio. |
| **Cargar** (junto a *Ejemplo*) | Escribe el ejemplo elegido en el editor y lo carga. | Para probar rápido. |

**Velocidad**: el deslizador va de 1 (lento) a 10 (máximo). Afecta a la
velocidad del dato por los buses y a las pausas entre micro-operaciones.

**Animar datos**: si lo desmarcas, el rótulo con el valor deja de recorrer
los buses (solo se iluminan) y todo va mucho más rápido. Para `RUN` de
programas largos conviene desmarcarlo.

> `RESET` no recarga los datos originales: si el programa modificó la
> memoria (el ejemplo 1 deja `NUM2` en 0), vuelve a pulsar `LOAD` para
> dejarlo todo como al principio.

---

## 5. Cómo leer la pantalla mientras ejecuta

- **Línea amarilla en el editor**: la instrucción que se está ejecutando.
- **Indicador de fases** (`FETCH`, `DECODE`, `EXECUTE`, `STORE`): en qué fase
  del ciclo está. El color coincide con el de las diapositivas de clase.
- **Microprogram**: la lista de micro-operaciones de la instrucción actual;
  la naranja es la que acaba de ejecutarse, las grises ya pasaron.
- **Colores de los buses**: azul el de direcciones, verde el de datos y
  morado el de control.
- **Bus iluminado en naranja**: por dónde viaja el dato en este instante. El
  rótulo ámbar lleva el valor de un registro a otro.
- **Selectores Op 1 y Op 2 y chip Operation** (debajo y a la derecha de la
  ALU): cuando la ALU trabaja, los selectores muestran qué operandos entran
  (TMP1 o el PC; TMP2 o la constante 1) y Operation, qué operación le pide
  el Sequencer (`ADD`, `SUB`, `INC`, `DEC`…). Así se ve, por ejemplo, que el
  PC + 1 lo hace la ALU con `INC`.
- **Chips azul marino**: el contenido de cada registro. Parpadean en ámbar
  al recibir un valor nuevo.
- **Flags**: `1` en azul marino cuando están activos.
- **Primitivas de memoria** (dentro del bloque de memoria): la última
  llamada a `Read(address)` (amarillo) o `Write(address, value)` (salmón).
- **Matriz de memoria**: marco azul grueso = celda a la que apunta el PC;
  amarillo = última celda leída; salmón = última escrita.
- **Panel «Qué está pasando»**: la explicación en palabras del paso actual.
- **Log**: la misma información en formato técnico, con el estado de los
  registros. El historial completo está en la hoja `Log`.

---

## 6. Instrucciones disponibles

| Grupo | Instrucciones | Notas |
|---|---|---|
| Transferencia | `MOV AX, 5` · `MOV AX, BX` | No alteran flags. |
| Memoria | `LOAD AX, [80h]` · `STORE [80h], AX` | `MOV AX, [80h]` y `MOV [80h], AX` valen como alias. |
| Aritméticas | `ADD` · `SUB` · `INC AX` · `DEC AX` | Actualizan `ZF CF SF OF` (`INC`/`DEC` no tocan `CF`). |
| Lógicas | `AND` · `OR` · `XOR` · `NOT AX` | Ponen `CF = OF = 0`; `NOT` no toca flags. |
| Comparación | `CMP AX, 5` | Resta sin guardar: solo deja los flags. |
| Saltos | `JMP` · `JZ`/`JE` · `JNZ`/`JNE` · `JC` · `JNC` · `JS` · `JNS` | El destino es una etiqueta o una dirección. |
| Control | `HLT` · `NOP` | `HLT` detiene el reloj. |

Las operaciones de dos operandos aceptan cuatro formas: `AX, inmediato` ·
`BX, inmediato` · `AX, BX` · `BX, AX`. La tabla completa con opcodes está en
la hoja **Teoria** y en el `README.md`.

---

## 7. La matriz de memoria

- 256 celdas: la fila indica la decena hexadecimal (`00`, `10`, …, `F0`) y la
  columna la unidad (`0`–`F`). La celda de la fila `80` y columna `2` es la
  dirección **`82h`**.
- **Dos segmentos**: el de **código** (`00h–7Fh`, azul) y el de **datos**
  (`80h–FFh`, verde), separados por una línea gruesa y con su rótulo a la
  derecha de la matriz.
- **Selecciona** cualquier celda y el **inspector** muestra su valor en
  hexadecimal, binario, decimal (con y sin signo) y qué instrucción sería.
- **Puedes escribir directamente en una celda** para cambiar un dato o una
  instrucción sin reensamblar:
  - `3F` → hexadecimal (es lo normal);
  - `#63` → decimal;
  - `00111111b` → binario.
- Esto es útil en la defensa: cambiar `NUM1` en `80h` y volver a ejecutar, o
  sustituir un opcode para ver otra instrucción.

---

## 8. Mensajes de error

Aparecen bajo el editor; la línea culpable se marca en rojo.

| Mensaje | Qué pasó |
|---|---|
| `Instrucción desconocida: XXX` | La mnemónica no existe. Revisa la tabla del apartado 6. |
| `Combinación no soportada: MOV AX, AX` | Esa pareja de operandos no está en la ISA. |
| `No cabe en 8 bits (máximo 255)` | El número es mayor que 255 (o menor que −128). |
| `Etiqueta no definida: xxx` | Saltas a una etiqueta que no existe; revisa que esté escrita con `:`. |
| `Etiqueta repetida` | Dos líneas usan el mismo nombre. |
| `Solapamiento: la dirección XXh ya está ocupada` | Dos bloques `ORG` se pisan. |
| `Opcode inválido XXh` (durante la ejecución) | El PC llegó a una zona que no es código. Suele significar que falta un `HLT`. |

---

## 9. Recetas rápidas

**Probar una operación suelta**

```asm
        MOV AX, 200
        ADD AX, 60      ; 260 no cabe: CF = 1 y AX queda en 04h
        HLT
```

**Repetir algo N veces**

```asm
        MOV BX, 5
bucle:  DEC BX
        JNZ bucle       ; repite mientras BX no sea 0
        HLT
```

**Decidir entre dos caminos**

```asm
        LOAD AX, [NUM1]
        CMP AX, 10
        JC menor        ; CF = 1 si AX < 10
        MOV BX, 1
        JMP fin
menor:  MOV BX, 0
fin:    HLT
```

**Cambiar los datos sin tocar el código**: escribe el nuevo valor en la celda
de la matriz (por ejemplo `80h`) y pulsa `RESET`. Con `LOAD` volverían los
valores originales del editor.

---

## 10. Consejos para la demostración

1. Empieza con `LOAD` y **una sola instrucción** paso a paso (`STEP`) para
   enseñar las cuatro fases.
2. Usa `STEP INSTR` para recorrer el bucle sin aburrir al público.
3. Para el programa completo, desmarca **Animar datos** y sube la velocidad.
4. Ten la hoja `Log` a mano: ahí está la traza completa de registros.
5. Antes de terminar, cambia un dato en la matriz y vuelve a ejecutar: se ve
   que la memoria es real y no una decoración.
