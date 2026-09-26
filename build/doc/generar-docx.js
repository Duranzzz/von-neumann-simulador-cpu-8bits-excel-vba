// =====================================================================
//  generar-docx.js — Documento del proyecto (Word) para la presentación.
//  Uso:  node build/doc/generar-docx.js
//  Salida: docs/Documento-Proyecto-SimuladorCPU.docx
// =====================================================================
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, PageBreak,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  TableOfContents, ImageRun, LevelFormat, convertInchesToTwip, PageOrientation
} = require('docx');

const RAIZ = path.resolve(__dirname, '..', '..');
const IMG = (n) => fs.readFileSync(path.join(RAIZ, 'docs', 'img', n));

const ANCHO = 9360;                 // ancho útil en DXA (Letter con márgenes de 1")
const AZUL = '1F3864';
const GRIS = 'F2F2F2';

// ---------- helpers ----------
const P = (texto, opts = {}) => new Paragraph({
  spacing: { after: opts.after ?? 120, line: 276 },
  alignment: opts.align,
  children: [new TextRun({
    text: texto, font: opts.mono ? 'Consolas' : 'Calibri',
    size: opts.size ?? (opts.mono ? 18 : 22),
    bold: opts.bold, italics: opts.italic, color: opts.color
  })]
});

const H = (texto, nivel) => new Paragraph({
  heading: nivel, spacing: { before: 280, after: 140 },
  children: [new TextRun({ text: texto, font: 'Calibri', color: AZUL, bold: true })]
});

const VINETA = (texto) => new Paragraph({
  numbering: { reference: 'vinetas', level: 0 },
  spacing: { after: 80, line: 276 },
  children: [new TextRun({ text: texto, font: 'Calibri', size: 22 })]
});

const CODIGO = (lineas) => new Paragraph({
  spacing: { before: 100, after: 140 },
  shading: { type: ShadingType.CLEAR, fill: 'F7F7F7' },
  border: { left: { style: BorderStyle.SINGLE, size: 12, color: AZUL, space: 6 } },
  children: lineas.flatMap((l, i) => [
    ...(i ? [new TextRun({ break: 1 })] : []),
    new TextRun({ text: l, font: 'Consolas', size: 17 })
  ])
});

function celda(texto, { ancho, cabecera = false, mono = false, centro = false }) {
  return new TableCell({
    width: { size: ancho, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: cabecera ? AZUL : 'FFFFFF' },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({
      alignment: centro ? AlignmentType.CENTER : undefined,
      spacing: { after: 0, line: 240 },
      children: [new TextRun({
        text: texto, bold: cabecera, color: cabecera ? 'FFFFFF' : '000000',
        font: mono ? 'Consolas' : 'Calibri', size: mono ? 17 : 20
      })]
    })]
  });
}

// filas: primera = cabecera. pesos: proporción de cada columna
function tabla(filas, pesos, opts = {}) {
  const total = pesos.reduce((a, b) => a + b, 0);
  const anchos = pesos.map(p => Math.round(ANCHO * p / total));
  anchos[anchos.length - 1] = ANCHO - anchos.slice(0, -1).reduce((a, b) => a + b, 0);
  return new Table({
    columnWidths: anchos,
    width: { size: ANCHO, type: WidthType.DXA },
    rows: filas.map((fila, i) => new TableRow({
      tableHeader: i === 0,
      children: fila.map((txt, j) => celda(String(txt), {
        ancho: anchos[j], cabecera: i === 0,
        mono: opts.mono && opts.mono.includes(j) && i > 0,
        centro: opts.centro && opts.centro.includes(j)
      }))
    }))
  });
}

const IMAGEN = (nombre, anchoPx, pie) => [
  new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { before: 160, after: 60 },
    children: [new ImageRun({
      type: 'png', data: IMG(nombre),
      transformation: { width: anchoPx, height: Math.round(anchoPx * (nombre.includes('alu') ? 1161 : 1129) / 2521) }
    })]
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { after: 200 },
    children: [new TextRun({ text: pie, italics: true, size: 18, color: '595959', font: 'Calibri' })]
  })
];

// =====================================================================
//  CONTENIDO
// =====================================================================
const portada = [
  new Paragraph({ spacing: { before: 2400, after: 0 }, alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: 'UNIVERSIDAD CATÓLICA BOLIVIANA «SAN PABLO»', bold: true, size: 24, color: AZUL, font: 'Calibri' })] }),
  new Paragraph({ spacing: { after: 800 }, alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: 'Ingeniería de Software · Arquitectura de Computadoras (SIS-131)', size: 20, color: '595959', font: 'Calibri' })] }),
  new Paragraph({ spacing: { after: 120 }, alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: 'Simulador de CPU de 8 bits', bold: true, size: 56, color: AZUL, font: 'Calibri' })] }),
  new Paragraph({ spacing: { after: 1000 }, alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: 'y Memoria Principal', bold: true, size: 40, color: AZUL, font: 'Calibri' })] }),
  new Paragraph({ spacing: { after: 200 }, alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: 'Documento del proyecto — Primer Parcial', size: 26, font: 'Calibri' })] }),
  new Paragraph({ spacing: { after: 1400 }, alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: 'Arquitectura von Neumann · ISA x86 simplificada · Excel con VBA', size: 20, color: '595959', font: 'Calibri' })] }),
  tabla([
    ['Campo', 'Dato'],
    ['Estudiante', 'Leonardo Durán Cuenca'],
    ['Docente', 'Ing. Paulo César Loayza Carrasco'],
    ['Materia', 'Arquitectura de Computadoras (SIS-131)'],
    ['Semestre', '1/2026'],
    ['Entregable', 'SimuladorCPU8bits.xlsm + repositorio GitHub'],
  ], [1, 2]),
  new Paragraph({ children: [new PageBreak()] })
];

const indice = [
  // mismo aspecto que un título, pero sin estilo de encabezado: si no, el
  // índice se lista a sí mismo
  new Paragraph({
    spacing: { before: 280, after: 140 },
    children: [new TextRun({ text: 'Contenido', font: 'Calibri', color: AZUL, bold: true, size: 30 })]
  }),
  new TableOfContents('Contenido', { hyperlink: true, headingStyleRange: '1-2' }),
  new Paragraph({ children: [new PageBreak()] })
];

const cuerpo = [
  H('1. Qué es este proyecto', HeadingLevel.HEADING_1),
  P('Este proyecto es un simulador interactivo del funcionamiento interno de una computadora, construido sobre una hoja de cálculo de Excel con macros en VBA. No reproduce una animación grabada: es una CPU que ejecuta de verdad los programas que el usuario escribe, instrucción por instrucción y ciclo de reloj por ciclo de reloj.'),
  P('El punto de partida es la lámina del ciclo de instrucción vista en clase —Unidad de Control, Unidad Aritmético Lógica y Memoria Central— y sobre ella se construye una máquina completa: un conjunto de instrucciones tipo x86 reducido a 8 bits, una memoria principal de 256 bytes, un ensamblador propio y la animación de cada transferencia de datos por los buses.'),
  ...IMAGEN('simulador_inicio.png', 620, 'Figura 1. La hoja Simulador con el programa demostrativo cargado y listo para ejecutarse.'),

  H('2. Cumplimiento del enunciado', HeadingLevel.HEADING_1),
  P('La tabla siguiente relaciona cada requisito del enunciado con el lugar concreto donde puede comprobarse durante la demostración.'),
  tabla([
    ['Requisito del parcial', 'Dónde se ve'],
    ['RAM de 256 posiciones de 8 bits (00h–FFh)', 'Matriz 16×16 a la derecha de la hoja'],
    ['Visualización en hexadecimal, binario, decimal y mnemónico', 'Inspector de celda, bajo la matriz'],
    ['Segmentación lógica código / datos', 'Colores de la matriz: azul 00h–7Fh, naranja 80h–FFh'],
    ['Primitivas Read(address) y Write(address, value)', 'MemRead y MemWrite en el módulo ModMemoria'],
    ['Registros PC, IR, MAR, MDR, AX, BX', 'Diagrama central: C.P., R.I., RDM, RIM, AX y BX'],
    ['Banderas ZF, CF y SF', 'Caja «Flags (R. Estado)», que además incluye OF'],
    ['ALU con operaciones aritméticas y lógicas', 'Trapecio C. OP. y módulo ModCPU'],
    ['Ciclo completo: Fetch, Decode, Execute, Store', 'Indicador de fases y panel Microprograma'],
    ['Modo paso a paso con resaltado del elemento activo', 'Botones STEP y STEP INSTR'],
    ['Modo continuo con velocidad ajustable', 'Botón RUN y deslizador de velocidad'],
    ['Controles STEP, RUN, PAUSE, RESET y LOAD PROGRAM', 'Barra superior de la hoja'],
    ['Log de micro-operaciones', 'Panel inferior derecho y hoja Log completa'],
    ['ISA mínima y programa demostrativo con bucles y saltos', 'Editor de ensamblador; ejemplo 1: multiplicación'],
    ['Documentación técnica en Markdown', 'README.md y docs/MANUAL.md del repositorio'],
  ], [1.1, 1]),

  new Paragraph({ children: [new PageBreak()] }),
  H('3. La pantalla, zona por zona', HeadingLevel.HEADING_1),
  P('Todo lo que ocurre dentro de la máquina tiene una representación visible. Ésta es la lectura de cada zona y la explicación que la acompaña durante la exposición.'),
  ...IMAGEN('simulador_alu.png', 620, 'Figura 2. El simulador durante la fase EXECUTE de la instrucción ADD AX, BX: entradas REN1 y REN2 iluminadas hacia la ALU.'),

  H('3.1. Editor de ensamblador (izquierda)', HeadingLevel.HEADING_2),
  P('Es donde se escribe el programa. Al pulsar LOAD, el ensamblador lo traduce y rellena dos columnas: la dirección donde quedó cada línea y los bytes de código máquina que generó. Durante la ejecución, la línea de la instrucción en curso se resalta en amarillo, de modo que se ve la correspondencia entre el texto y lo que sucede en el hardware.'),

  H('3.2. Diagrama de la CPU (centro)', HeadingLevel.HEADING_2),
  P('Reproduce la lámina de clase. La Unidad de Control contiene el Reloj, el Secuenciador —que muestra la fase actual—, el Decodificador, el Registro de Instrucción y el Contador de Programa. La Unidad Aritmético Lógica contiene los registros AX y BX, los registros temporales de entrada REN1 y REN2, la ALU y las banderas. El bloque de memoria muestra el MAR, el Selector, el MDR y una ventana de ocho celdas centrada en la dirección a la que se está accediendo.'),
  P('Las líneas grises son los buses. Cuando un dato circula, su camino se ilumina en naranja y queda por encima del resto, y un rótulo ámbar recorre físicamente el trayecto llevando el valor. Es la forma de hacer visible que un registro no «sabe» de otro: todo viaja por un bus.'),

  H('3.3. Matriz de memoria (derecha)', HeadingLevel.HEADING_2),
  P('Los 256 bytes se presentan como una matriz de 16×16: la fila indica la decena hexadecimal y la columna la unidad. El fondo distingue el segmento de código del de datos; el marco azul grueso señala la celda a la que apunta el Contador de Programa; el amarillo marca la última celda leída y el salmón la última escrita. Cualquier celda puede editarse a mano, lo que permite modificar un dato o incluso una instrucción en vivo.'),

  H('3.4. Inspector y log', HeadingLevel.HEADING_2),
  P('El inspector muestra el byte seleccionado en cuatro lecturas simultáneas: hexadecimal, binario, decimal (con y sin signo) y la instrucción que representaría. Es la manera más directa de explicar que la memoria no sabe qué guarda y que el significado lo aporta quien lo interpreta. El log, por su parte, registra cada micro-operación con el estado de los registros; la hoja Log conserva la traza completa.'),

  new Paragraph({ children: [new PageBreak()] }),
  H('4. Arquitectura del sistema simulado', HeadingLevel.HEADING_1),
  H('4.1. Registros', HeadingLevel.HEADING_2),
  tabla([
    ['Lámina', 'Parcial', 'Contenido', 'Bits'],
    ['C.P.', 'PC', 'Dirección de la siguiente instrucción', '8'],
    ['R.I.', 'IR', 'Opcode y operando de la instrucción en curso', '8 + 8'],
    ['RDM', 'MAR', 'Dirección de la celda que se lee o escribe', '8'],
    ['RIM', 'MDR', 'Dato leído de memoria o pendiente de escribir', '8'],
    ['Acumulador', 'AX', 'Registro de propósito general', '8'],
    ['—', 'BX', 'Registro de propósito general', '8'],
    ['REN1 / REN2', '—', 'Entradas temporales de la ALU', '8'],
    ['R. Estado', 'Flags', 'ZF, CF, SF y OF', '4 bits'],
  ], [1, 1, 3, 0.7], { centro: [3] }),

  H('4.2. Buses', HeadingLevel.HEADING_2),
  P('El ancho del bus de direcciones es lo que fija el tamaño de la memoria: con 8 líneas se pueden numerar 2⁸ = 256 celdas, de 00h a FFh. El bus de datos, también de 8 bits, transporta el contenido. Internamente, los registros de la CPU se comunican por un bus de datos compartido, como en los diagramas de bloques del 8085 y el 8086; el bus de direcciones, en cambio, es un camino dedicado desde el PC y desde el IR hacia el MAR.'),

  H('4.3. Banderas', HeadingLevel.HEADING_2),
  tabla([
    ['Bandera', 'Se activa cuando', 'Ejemplo'],
    ['ZF (cero)', 'el resultado es exactamente cero', '42 − 42 = 0'],
    ['CF (acarreo)', 'hay acarreo o préstamo interpretando sin signo', '200 + 60 = 260 → queda 04h, CF = 1'],
    ['SF (signo)', 'el bit 7 del resultado vale 1', '5 − 7 = FBh, SF = 1'],
    ['OF (desbordamiento)', 'el resultado con signo sale de −128…127', '100 + 30 = 130 → se lee −126'],
  ], [1, 2, 2]),
  P('La ALU calcula CF y OF a la vez porque los mismos bits admiten dos lecturas: sin signo y en complemento a dos. El programador usa la bandera que corresponde al tipo de dato con el que trabaja. Siguiendo la semántica de x86, INC y DEC no modifican CF, las operaciones lógicas ponen CF y OF a cero, y NOT, MOV, LOAD y STORE no alteran ninguna bandera.'),

  new Paragraph({ children: [new PageBreak()] }),
  H('5. El ciclo de instrucción', HeadingLevel.HEADING_1),
  P('Cada instrucción se descompone en micro-operaciones: acciones elementales que se ejecutan una por pulso de reloj. Quien las ordena es el Secuenciador, y el simulador construye esa lista —el microprograma— para cada instrucción antes de ejecutarla. Por eso la Unidad de Control de esta máquina es microprogramada, como la de los procesadores CISC, y no cableada.'),
  tabla([
    ['Fase', 'Micro-operaciones'],
    ['FETCH', 'MAR ← PC · MDR ← M[MAR] · IR ← MDR · PC ← PC + 1'],
    ['DECODE', 'El Decodificador interpreta el opcode. Si la instrucción ocupa dos bytes, busca el operando: MAR ← PC · MDR ← M[MAR] · IR.op ← MDR · PC ← PC + 1'],
    ['EXECUTE', 'La ALU opera y actualiza las banderas, se accede a memoria o se evalúa la condición del salto'],
    ['STORE', 'Write-back: el resultado va al registro destino o a la memoria'],
  ], [0.8, 4]),
  P('Ejemplo completo de ADD AX, 05h, que ocupa dos bytes y consume trece ciclos de reloj:'),
  tabla([
    ['Ciclo', 'Fase', 'Micro-operación', 'Efecto'],
    ['1', 'FETCH', 'MAR ← PC', 'La dirección de la instrucción sale al bus'],
    ['2', 'FETCH', 'MDR ← M[MAR]', 'El Selector activa la celda y devuelve el opcode'],
    ['3', 'FETCH', 'IR ← MDR', 'El opcode entra en el Registro de Instrucción'],
    ['4', 'FETCH', 'PC ← PC + 1', 'El PC pasa a apuntar al operando'],
    ['5', 'DECODE', 'Decodificar IR', 'Se identifica ADD AX, imm8: 2 bytes, modo inmediato'],
    ['6–9', 'DECODE', 'MAR ← PC · MDR ← M[MAR] · IR.op ← MDR · PC ← PC + 1', 'Se busca el segundo byte: el dato inmediato'],
    ['10', 'EXECUTE', 'REN1 ← AX', 'Primer operando a la entrada de la ALU'],
    ['11', 'EXECUTE', 'REN2 ← IR.op', 'Segundo operando a la entrada de la ALU'],
    ['12', 'EXECUTE', 'ALU: REN1 + REN2', 'Se suma y se actualizan ZF, CF, SF y OF'],
    ['13', 'STORE', 'AX ← ALU', 'Write-back del resultado'],
  ], [0.6, 0.9, 2.6, 3], { centro: [0] }),
  P('Conviene subrayar un detalle: el PC se incrementa durante la búsqueda, antes de ejecutar. Por eso siempre apunta a la instrucción siguiente, y por eso un salto tiene que sobrescribirlo.'),

  new Paragraph({ children: [new PageBreak()] }),
  H('6. La memoria', HeadingLevel.HEADING_1),
  P('La memoria principal son 256 posiciones de un byte, numeradas de 00h a FFh. Ese número no es arbitrario: es la consecuencia directa de que la dirección sea de 8 bits, porque con n líneas de dirección se pueden distinguir 2ⁿ celdas.'),
  tabla([
    ['Zona', 'Rango', 'Uso'],
    ['Segmento de código', '00h – 7Fh', 'Instrucciones. El PC arranca en 00h tras un RESET'],
    ['Segmento de datos', '80h – FFh', 'Variables declaradas con la directiva DB'],
  ], [1.2, 1, 3]),
  P('La separación es lógica, no física: ambas zonas comparten la misma memoria y el mismo bus, que es precisamente la característica de la arquitectura von Neumann. Una celda vacía contiene 00h, que es el código de operación de HLT; gracias a eso, si el Contador de Programa se sale de la zona de código, la máquina se detiene en lugar de interpretar basura.'),
  P('El acceso a memoria siempre pasa por dos registros: el MAR indica dónde y el MDR lleva qué. El Selector es el decodificador de direcciones que activa una sola celda entre las 256.'),

  H('7. Conjunto de instrucciones', HeadingLevel.HEADING_1),
  P('El repertorio consta de cuarenta y siete códigos de operación. La codificación es sistemática: el nibble alto del opcode identifica la operación y el nibble bajo el modo de direccionamiento, de manera que el decodificador puede separarlos con una simple máscara de bits.'),
  tabla([
    ['Nibble alto', 'Operación', 'Nibble bajo', 'Modo', 'Bytes'],
    ['0', 'HLT, NOP', 'x0', 'AX, inmediato', '2'],
    ['1', 'MOV', 'x1', 'BX, inmediato', '2'],
    ['2', 'LOAD / STORE', 'x2', 'AX, BX', '1'],
    ['3 · 4 · 5', 'ADD, SUB, CMP', 'x3', 'BX, AX', '1'],
    ['6', 'INC, DEC, NOT', '', '', ''],
    ['7 · 8 · 9', 'AND, OR, XOR', '', '', ''],
    ['A', 'JMP, JZ, JNZ, JC, JNC, JS, JNS', '', '', ''],
  ], [1, 2.2, 1, 1.6, 0.7], { centro: [0, 2, 4] }),
  P('Así, ADD AX, inmediato es 30h; ADD BX, inmediato es 31h; ADD AX, BX es 32h. La tabla completa, con los bytes que ocupa cada instrucción y las banderas que modifica, está en la hoja Teoria del propio libro y en el README del repositorio; ambas se generan a partir del mismo código fuente, de modo que no pueden quedar desactualizadas.'),

  H('8. El ensamblador', HeadingLevel.HEADING_1),
  P('El texto del editor se traduce a bytes mediante un ensamblador de dos pasadas. La primera recorre el programa calculando cuánto ocupa cada línea y anotando la dirección de cada etiqueta; la segunda resuelve los operandos y escribe los bytes en memoria. Las dos pasadas son necesarias por las referencias hacia adelante: cuando se lee JMP fin todavía no se sabe en qué dirección quedará fin.'),
  P('Admite etiquetas, comentarios, las directivas ORG y DB, números en decimal, hexadecimal y binario, valores negativos en complemento a dos y varios alias de x86 como MOV reg,[dir] en lugar de LOAD. Los errores se señalan marcando en rojo la línea culpable y explicando la causa.'),

  new Paragraph({ children: [new PageBreak()] }),
  H('9. Programa demostrativo', HeadingLevel.HEADING_1),
  P('El programa que acompaña al simulador multiplica dos números sin usar una instrucción de multiplicación: suma el multiplicando tantas veces como indique el multiplicador, usando un bucle y un salto condicional. Ocupa 26 bytes.'),
  CODIGO([
    '        MOV AX, 0          ; 00: 10 00   producto = 0',
    '        STORE [PROD], AX   ; 02: 22 82',
    'bucle:  LOAD BX, [NUM2]    ; 04: 21 81   veces que faltan',
    '        CMP BX, 0          ; 06: 51 00   ZF = 1 cuando llega a 0',
    '        JZ fin             ; 08: A1 16',
    '        DEC BX             ; 0A: 63',
    '        STORE [NUM2], BX   ; 0B: 23 81',
    '        LOAD AX, [PROD]    ; 0D: 20 82',
    '        LOAD BX, [NUM1]    ; 0F: 21 80',
    '        ADD AX, BX         ; 11: 32      producto += NUM1',
    '        STORE [PROD], AX   ; 12: 22 82',
    '        JMP bucle          ; 14: A0 04',
    'fin:    HLT                ; 16: 00',
    '',
    '        ORG 80h            ; segmento de datos',
    'NUM1:   DB 5               ; 80',
    'NUM2:   DB 3               ; 81',
    'PROD:   DB 0               ; 82  -> termina valiendo 0Fh (15)',
  ]),
  P('Primeras instrucciones de la traza real, tal como las registra el simulador:'),
  tabla([
    ['#', 'Dir', 'Instrucción', 'Ciclos', 'AX', 'BX', 'ZF', 'Efecto'],
    ['1', '00h', 'MOV AX, 00h', '11', '0', '0', '0', '—'],
    ['2', '02h', 'STORE [82h], AX', '12', '0', '0', '0', 'M[82h] = 00h'],
    ['3', '04h', 'LOAD BX, [81h]', '12', '0', '3', '0', 'BX = M[81h]'],
    ['4', '06h', 'CMP BX, 00h', '13', '0', '3', '0', 'solo banderas'],
    ['5', '08h', 'JZ 16h', '12', '0', '3', '0', 'no salta'],
    ['6', '0Ah', 'DEC BX', '9', '0', '2', '0', '—'],
    ['10', '11h', 'ADD AX, BX', '9', '5', '5', '0', '—'],
    ['31', '12h', 'STORE [82h], AX', '12', '15', '5', '0', 'M[82h] = 0Fh'],
    ['35', '08h', 'JZ 16h', '12', '15', '0', '1', 'ZF = 1: salta a 16h'],
    ['36', '16h', 'HLT', '6', '15', '0', '1', 'fin'],
  ], [0.5, 0.7, 2, 0.8, 0.6, 0.6, 0.5, 2], { centro: [0, 3, 4, 5, 6], mono: [2] }),
  P('En total, 36 instrucciones y 408 ciclos de reloj. De ahí sale un promedio de 11,3 ciclos por instrucción, el CPI de la fórmula T_CPU = NI × CPI × T_C vista en clase. La traza completa queda registrada en la hoja Log.'),

  H('10. Organización del software', HeadingLevel.HEADING_1),
  P('El código VBA está repartido en módulos con una responsabilidad cada uno, de modo que la ampliación prevista para el segundo parcial —bus del sistema, entrada/salida e interrupciones— pueda añadirse sin rehacer lo existente.'),
  tabla([
    ['Módulo', 'Responsabilidad'],
    ['ModISA', 'Tabla de instrucciones: opcode, operandos, tamaño y banderas'],
    ['ModCPU', 'Registros, banderas y unidad aritmético lógica'],
    ['ModMemoria', 'Los 256 bytes, la matriz, el inspector y las primitivas de acceso'],
    ['ModEnsamblador', 'Ensamblador de dos pasadas y programas de ejemplo'],
    ['ModSecuenciador', 'Unidad de Control: microprogramas, ejecución y log'],
    ['ModAnimacion', 'Buses, dato en tránsito, paneles y control de velocidad'],
    ['ModInterfaz', 'Botones y interfaz de pruebas'],
    ['ModUtil', 'Formatos numéricos, temporización y textos'],
  ], [1, 3], { mono: [0] }),
  P('El libro de Excel no se edita a mano: lo genera un conjunto de scripts de PowerShell a partir de los módulos VBA y de una descripción del diagrama en forma de datos. De este modo el diseño es reproducible y el historial de versiones muestra cambios legibles en texto en lugar de un archivo binario opaco.'),

  H('11. Verificación', HeadingLevel.HEADING_1),
  P('El proyecto incluye una batería de pruebas automáticas que se ejecuta sin intervención y comprueba 42 casos:'),
  tabla([
    ['Categoría', 'Casos', 'Qué comprueba'],
    ['ALU y banderas', '14', 'Acarreo, desbordamiento con signo, cero y negativo en los casos límite'],
    ['Ensamblador', '23', 'Codificación correcta de cada modo y mensajes de error esperados'],
    ['Programas', '5', 'Los cinco ejemplos llegan a HLT con el resultado correcto en memoria'],
  ], [1.2, 0.6, 3], { centro: [1] }),

  H('12. Decisiones de diseño', HeadingLevel.HEADING_1),
  tabla([
    ['Decisión', 'Justificación'],
    ['Memoria de 256 bytes', 'Consecuencia directa de una dirección de 8 bits: 2⁸ = 256'],
    ['HLT con código 00h', 'Una zona de memoria vacía detiene la CPU en lugar de ejecutar basura'],
    ['Bus interno de datos compartido', 'Con dos registros generales, la ALU y el MDR, los enlaces punto a punto se vuelven inmanejables; es además el modelo del 8085 y el 8086'],
    ['El PC se incrementa con un incrementador propio', 'En la lámina el incremento pasa por la ALU, pero allí el acumulador es interno; aquí AX es visible para el programador y se destruiría su contenido'],
    ['El operando se busca en la fase DECODE', 'Es literalmente «preparar los operandos», y coincide con los ciclos de lectura del 8085 posteriores al ciclo de búsqueda'],
    ['Banderas con semántica de x86', 'El enunciado pide una arquitectura x86 de 8 bits'],
    ['El libro se genera con scripts', 'Hace el diseño reproducible y revisable como texto'],
  ], [1.3, 3]),

  H('13. Limitaciones y trabajo futuro', HeadingLevel.HEADING_1),
  VINETA('No hay segmentación en cauce (pipeline): cada instrucción termina antes de que empiece la siguiente. Incorporarla haría aparecer los riesgos de datos y de control estudiados en clase.'),
  VINETA('No existe pila ni instrucciones CALL y RET, de modo que no hay subrutinas.'),
  VINETA('El direccionamiento es directo e inmediato; falta el indirecto por registro, que permitiría recorrer vectores.'),
  VINETA('No hay jerarquía de memoria: no se simula caché.'),
  VINETA('Para el segundo parcial está prevista la incorporación del bus del sistema multiplexado, los controladores de entrada/salida y la gestión de interrupciones; la organización modular del código está pensada para eso.'),

  H('14. Bibliografía', HeadingLevel.HEADING_1),
  P('Alcalde Lancharro, E. y García López, M. Informática básica. McGraw-Hill.'),
  P('Material de la asignatura: presentaciones Ciclos del CPU, Hitos y Registros, y Componentes.'),
];

// =====================================================================
const doc = new Document({
  creator: 'Simulador CPU 8 bits',
  title: 'Simulador de CPU de 8 bits y Memoria Principal',
  description: 'Documento del proyecto — Primer Parcial de Arquitectura de Computadoras',
  numbering: {
    config: [{
      reference: 'vinetas',
      levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: convertInchesToTwip(0.3), hanging: convertInchesToTwip(0.18) } } } }]
    }]
  },
  styles: {
    default: { document: { run: { font: 'Calibri', size: 22 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 30, bold: true, color: AZUL, font: 'Calibri' } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 25, bold: true, color: '2F5597', font: 'Calibri' } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840, orientation: PageOrientation.PORTRAIT },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: [...portada, ...indice, ...cuerpo]
  }]
});

const salida = path.join(RAIZ, 'docs', 'Documento-Proyecto-SimuladorCPU.docx');
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(salida, buf);
  console.log('OK ->', salida, (buf.length / 1024).toFixed(0) + ' KB');
});
