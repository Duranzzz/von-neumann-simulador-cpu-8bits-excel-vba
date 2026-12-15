// =====================================================================
//  generar-docx.js — Documento del proyecto (Word) con formato APA 7.
//  Uso:  node build/doc/generar-docx.js
//  Salida: docs/Documento-Proyecto-SimuladorCPU.docx
//
//  Formato APA 7 (trabajo de estudiante): Times New Roman 12, doble
//  espacio, márgenes de 1", sangría de primera línea de 0,5", número de
//  página arriba a la derecha, títulos por niveles sin numerar, tablas y
//  figuras con número en negrita y título en cursiva, y referencias con
//  sangría francesa. El índice lo rellena Word (Actualizar-Word.ps1).
// =====================================================================
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, PageBreak,
  Table, TableRow, TableCell, WidthType, BorderStyle, TableOfContents, ImageRun,
  LevelFormat, Header, PageNumber, convertInchesToTwip, PageOrientation
} = require('docx');

const RAIZ = path.resolve(__dirname, '..', '..');
const FUENTE = 'Times New Roman';
const MONO = 'Courier New';
const T12 = 24;                        // 12 pt en medios puntos
const DOBLE = 480;                     // interlineado doble
const SANGRIA = 720;                   // 0,5"
const ANCHO = 9360;                    // ancho útil en DXA (Letter, márgenes de 1")
const MAX_W = 600, MAX_H = 560;        // tamaño máximo de las figuras, en píxeles

// ---------- texto: *cursiva* dentro de una cadena ----------
function runs(texto, base = {}) {
  return String(texto).split('*').map((trozo, i) => new TextRun({
    text: trozo, font: base.font || FUENTE, size: base.size || T12,
    bold: base.bold, italics: (i % 2 === 1) !== !!base.italics
  }));
}

// párrafo del cuerpo: doble espacio y sangría de primera línea
const P = (texto) => new Paragraph({
  spacing: { line: DOBLE, before: 0, after: 0 },
  indent: { firstLine: SANGRIA },
  children: runs(texto)
});

// párrafo sin sangría (notas, pies)
const PS = (texto, opts = {}) => new Paragraph({
  spacing: { line: opts.line || DOBLE, before: 0, after: opts.after || 0 },
  alignment: opts.align,
  keepNext: opts.keepNext,
  children: runs(texto, opts)
});

const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t })] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t })] });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun({ text: t })] });

const VINETA = (texto) => new Paragraph({
  numbering: { reference: 'vinetas', level: 0 },
  spacing: { line: DOBLE, before: 0, after: 0 },
  children: runs(texto)
});

const CODIGO = (lineas) => new Paragraph({
  spacing: { line: 240, before: 120, after: 240 },
  indent: { left: SANGRIA },
  children: lineas.flatMap((l, i) => [
    ...(i ? [new TextRun({ break: 1 })] : []),
    new TextRun({ text: l, font: MONO, size: 18 })
  ])
});

const SALTO = () => new Paragraph({ children: [new PageBreak()] });

// ---------- figuras ----------
function medidas(buf) {
  if (buf.readUInt32BE(0) === 0x89504E47) return [buf.readUInt32BE(16), buf.readUInt32BE(20)];
  let i = 2;                                          // JPEG: buscar el marcador SOF
  while (i < buf.length) {
    if (buf[i] !== 0xFF) { i++; continue; }
    const m = buf[i + 1], largo = buf.readUInt16BE(i + 2);
    if (m >= 0xC0 && m <= 0xCF && ![0xC4, 0xC8, 0xCC].includes(m)) return [buf.readUInt16BE(i + 7), buf.readUInt16BE(i + 5)];
    i += 2 + largo;
  }
  throw new Error('No se pudo leer el tamaño de la imagen');
}

let nFigura = 0;
function FIGURA(archivo, titulo, nota) {
  nFigura++;
  const datos = fs.readFileSync(path.join(RAIZ, archivo));
  const [w, h] = medidas(datos);
  const k = Math.min(MAX_W / w, MAX_H / h, 1);
  return [
    PS(`Figura ${nFigura}`, { bold: true, keepNext: true }),
    PS(titulo, { italics: true, keepNext: true }),
    new Paragraph({
      alignment: AlignmentType.CENTER, spacing: { line: 240, before: 120, after: 120 }, keepNext: true,
      children: [new ImageRun({
        type: /\.jpe?g$/i.test(archivo) ? 'jpg' : 'png', data: datos,
        transformation: { width: Math.round(w * k), height: Math.round(h * k) }
      })]
    }),
    ...(nota ? [PS(`*Nota.* ${nota}`, { after: 240 })] : [])
  ];
}

// ---------- tablas (estilo APA: solo filetes horizontales) ----------
let nTabla = 0;
const FILETE = { style: BorderStyle.SINGLE, size: 8, color: '000000' };
const NADA = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
function TABLA(titulo, filas, pesos, opts = {}) {
  nTabla++;
  const total = pesos.reduce((a, b) => a + b, 0);
  const anchos = pesos.map(p => Math.round(ANCHO * p / total));
  anchos[anchos.length - 1] = ANCHO - anchos.slice(0, -1).reduce((a, b) => a + b, 0);
  const tabla = new Table({
    columnWidths: anchos,
    width: { size: ANCHO, type: WidthType.DXA },
    borders: { top: FILETE, bottom: FILETE, left: NADA, right: NADA, insideHorizontal: NADA, insideVertical: NADA },
    rows: filas.map((fila, i) => new TableRow({
      tableHeader: i === 0,
      children: fila.map((txt, j) => new TableCell({
        width: { size: anchos[j], type: WidthType.DXA },
        borders: i === 0 ? { bottom: FILETE } : {},
        margins: { top: 50, bottom: 50, left: 90, right: 90 },
        children: [new Paragraph({
          alignment: opts.centro && opts.centro.includes(j) ? AlignmentType.CENTER : AlignmentType.LEFT,
          spacing: { line: 240, before: 0, after: 0 },
          children: runs(String(txt), {
            bold: i === 0, size: 21,
            font: opts.mono && opts.mono.includes(j) && i > 0 ? MONO : FUENTE
          })
        })]
      }))
    }))
  });
  return [
    PS(`Tabla ${nTabla}`, { bold: true, keepNext: true }),
    PS(titulo, { italics: true, keepNext: true }),
    tabla,
    ...(opts.nota ? [PS(`*Nota.* ${opts.nota}`, { after: 240 })] : [PS('', { after: 120 })])
  ];
}

const REF = (texto) => new Paragraph({
  spacing: { line: DOBLE, before: 0, after: 0 },
  indent: { left: SANGRIA, hanging: SANGRIA },
  children: runs(texto)
});

const VIDEO = 'Captura del video *2 Estructura de un computador Ciclo de Instrucción Ej1* (Filippi, 2020).';
const PROPIA = 'Captura propia del proyecto.';

// =====================================================================
//  PORTADA (formato de estudiante)
// =====================================================================
const TITULO = 'Simulador de CPU de 8 bits y memoria principal en Excel con VBA';
const portada = [
  new Paragraph({ spacing: { line: DOBLE, before: 2880 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: TITULO, bold: true, font: FUENTE, size: T12 })] }),
  PS('', {}),
  ...['Leonardo Durán Cuenca',
    'Carrera de Ingeniería de Software, Universidad Católica Boliviana «San Pablo»',
    'SIS-131: Arquitectura de Computadoras',
    'Ing. Paulo César Loayza Carrasco',
    '29 de septiembre de 2026'].map(t => PS(t, { align: AlignmentType.CENTER })),
  SALTO()
];

const indice = [
  // mismo aspecto que un título, sin estilo de encabezado: así no se lista a sí mismo
  PS('Contenido', { bold: true, align: AlignmentType.CENTER }),
  new TableOfContents('Contenido', { hyperlink: true, headingStyleRange: '1-2' }),
  SALTO()
];

// =====================================================================
//  CUERPO
// =====================================================================
const cuerpo = [
  PS(TITULO, { bold: true, align: AlignmentType.CENTER }),
  P('Este documento describe el simulador desarrollado para el Primer Parcial de Arquitectura de Computadoras: una CPU de 8 bits de arquitectura von Neumann, con su memoria principal de 256 bytes, construida sobre una hoja de cálculo de Excel con macros en VBA. No es una animación grabada; es una máquina que ejecuta de verdad los programas que el usuario escribe, instrucción por instrucción y ciclo de reloj por ciclo de reloj, y que muestra en pantalla cada transferencia de datos.'),
  P('El punto de partida es el ciclo de instrucción visto en clase (Loayza Carrasco, 2026b) y el video que sirvió de base al proyecto (Filippi, 2020), cuyo diagrama distingue la unidad de control, la unidad aritmético-lógica y la memoria central. Sobre ella se construye una máquina completa: un conjunto de instrucciones de tipo x86 reducido a 8 bits, un ensamblador propio y la animación de los buses. El enunciado de la evaluación (Loayza Carrasco, 2026c) fija los requisitos, que se repasan en la sección siguiente, y pide que la arquitectura sea modular para ampliarla en el segundo parcial con el bus del sistema, la entrada/salida y las interrupciones.'),
  P('En el simulador los componentes y registros usan su nombre técnico en inglés (*Control Unit*, *Sequencer*, *Decoder*, *MAR*, *MDR*), que es el estándar de la disciplina; cuando se mencionan por primera vez se indica también el nombre de la lámina de clase.'),
  ...FIGURA('imgs/12-SimuladorInicio.png', 'La hoja Simulador con el programa demostrativo cargado', PROPIA),

  H1('Requisitos del enunciado y su cumplimiento'),
  P('La Tabla 1 relaciona cada requisito técnico del enunciado con el lugar concreto donde puede comprobarse durante la demostración. Los requisitos de gestión y documentación se tratan más adelante, en la sección sobre la gestión del proyecto.'),
  ...TABLA('Requisitos técnicos del enunciado y dónde se verifican', [
    ['Requisito del enunciado', 'Cómo se cumple y dónde se ve'],
    ['Plataforma Excel con VBA (formato .xlsm)', 'SimuladorCPU8bits.xlsm, generado a partir de los módulos VBA del repositorio'],
    ['RAM de 256 posiciones de 8 bits (00h–FFh)', 'Matriz de 16 × 16 a la derecha de la hoja Simulador'],
    ['Inspección en hexadecimal, binario, decimal y mnemónico', 'Inspector de celda, bajo la matriz'],
    ['Segmentación lógica de código y datos', 'Matriz: azul para 00h–7Fh y verde para 80h–FFh, con línea divisoria y el rótulo de cada segmento'],
    ['Primitivas Read(address) y Write(address, value)', 'MemRead y MemWrite en ModMemoria; cada llamada se ve en el panel *Primitivas de memoria* y en el log'],
    ['Registros PC, IR, MAR, MDR, AX y BX', 'Diagrama central, cada uno con su valor actual'],
    ['Banderas ZF, CF y SF actualizadas por la ALU', 'Caja *Flags (Status Register)*, que además incluye OF'],
    ['ALU con ADD, SUB, INC, DEC, AND, OR, XOR, NOT y CMP', 'Trapecio ALU del diagrama y módulo ModCPU'],
    ['Ciclo completo: Fetch, Decode, Execute y Store', 'Indicador de fases, *Sequencer* y panel *Microprogram*'],
    ['Modo paso a paso con resaltado del elemento activo', 'Botones STEP (una micro-operación) y STEP INSTR (una instrucción)'],
    ['Modo continuo con velocidad ajustable', 'Botón RUN y deslizador de velocidad'],
    ['Controles STEP, RUN, PAUSE, RESET y LOAD PROGRAM', 'Barra superior de la hoja'],
    ['Log de micro-operaciones', 'Panel inferior derecho y hoja Log con la traza completa'],
    ['ISA mínima: MOV, LOAD, STORE, ADD, SUB, INC, DEC, CMP, JMP, JZ, JNZ y HLT', '47 opcodes; tabla completa en la hoja Teoria y en el README'],
    ['Programa demostrativo con bucles y bifurcaciones', 'Ejemplo 1: multiplicación por sumas sucesivas, y cuatro ejemplos más'],
  ], [1.15, 1]),

  H1('Marco teórico'),
  P('El simulador reproduce los conceptos que se estudian en las diapositivas de la asignatura (Loayza Carrasco, 2026b, 2026d), en el video que sirvió de base al proyecto (Filippi, 2020) y en la bibliografía de referencia (Alcalde Lancharro y García López, s.f.). Esta sección resume esos conceptos a partir de las láminas del video, que son la referencia visual del diseño; el repositorio guarda esas láminas, la transcripción del audio y un acceso directo al video en la carpeta video.'),
  H2('La arquitectura de referencia'),
  P('En una arquitectura von Neumann las instrucciones y los datos se guardan en la misma memoria y viajan por el mismo camino. El diagrama del video organiza la computadora en tres bloques: la unidad de control, que busca e interpreta las instrucciones; la unidad aritmético-lógica, que opera sobre los datos; y la memoria central, a la que se accede siempre a través de un registro de dirección y un registro de datos.'),
  H2('El ciclo de instrucción'),
  P('El ciclo de instrucción es el conjunto de acciones necesarias para ejecutar una instrucción. Se compone de dos grandes fases, la de búsqueda y la de ejecución, que se repiten mientras el programa no se detenga. El simulador las detalla en las cuatro fases que pide el enunciado: *Fetch*, *Decode*, *Execute* y *Store*.'),
  ...FIGURA('video/01-DefinicionCicloInstruccion.png', 'Definición del ciclo de instrucción', VIDEO),
  ...FIGURA('video/02-DiagramaFlujoCicloInstruccion.png', 'Diagrama de flujo del ciclo de instrucción', VIDEO),
  ...FIGURA('video/03-EjemploInstruccionTresDirecciones.png', 'Ejemplo de instrucción de tres direcciones', VIDEO),
  H2('Fase de búsqueda'),
  P('En la fase de búsqueda la dirección de la instrucción pasa del contador de programa al registro de dirección de memoria, la memoria devuelve su contenido al registro de datos y éste lo entrega al registro de instrucción; finalmente, el contador de programa avanza para apuntar a la instrucción siguiente.'),
  ...FIGURA('video/04-FaseBusquedaEsquemaBuses.png', 'Fase de búsqueda: esquema de buses', VIDEO),
  ...FIGURA('video/05-FaseBusquedaDetallePasos.png', 'Fase de búsqueda: detalle de los pasos', VIDEO),
  H2('Fase de ejecución'),
  P('En la fase de ejecución el decodificador interpreta el código de operación y el secuenciador emite las microórdenes necesarias: llevar los operandos a la ALU, realizar la operación y almacenar el resultado en un registro o en la memoria.'),
  ...FIGURA('video/06-FaseEjecucionMicroordenes.png', 'Fase de ejecución: microórdenes', VIDEO),
  ...FIGURA('video/07-FaseEjecucionOperacionALU.png', 'Fase de ejecución: operación en la ALU', VIDEO),
  ...FIGURA('video/08-FaseEjecucionAlmacenamientoResultado.png', 'Fase de ejecución: almacenamiento del resultado', VIDEO),
  ...FIGURA('video/09-FaseEjecucionDetallePasos.png', 'Fase de ejecución: detalle de los pasos', VIDEO),
  ...FIGURA('video/10-BibliografiaLibroAlcalde.png', 'Bibliografía indicada en el video', VIDEO),

  H1('Arquitectura del simulador'),
  P(`La hoja Simulador reúne en una sola pantalla el editor de ensamblador, el diagrama de la CPU, la matriz de memoria, el inspector de celdas y el log de micro-operaciones. La Figura ${nFigura + 1} la muestra durante la ejecución de ADD AX, BX, en el momento en que la ALU suma sus dos entradas.`),
  ...FIGURA('imgs/09-SimuladorEjecucion.png', 'El simulador durante la fase *Execute* de ADD AX, BX', 'Las entradas TMP1 y TMP2 de la ALU aparecen resaltadas. ' + PROPIA),
  H2('Memoria principal'),
  P('La memoria principal tiene 256 posiciones de un byte, numeradas de 00h a FFh. Ese número no es arbitrario: es la consecuencia directa de que la dirección sea de 8 bits, porque con *n* líneas de dirección se pueden distinguir 2ⁿ celdas. La matriz de 16 × 16 muestra cada byte en hexadecimal; el inspector lo presenta además en binario, en decimal con y sin signo, y como la instrucción que representaría.'),
  ...TABLA('Segmentación lógica de la memoria', [
    ['Zona', 'Rango', 'Uso'],
    ['Segmento de código', '00h – 7Fh', 'Instrucciones; el PC arranca en 00h tras un RESET'],
    ['Segmento de datos', '80h – FFh', 'Variables declaradas con la directiva DB'],
  ], [1.2, 1, 3]),
  P(`En la matriz, el segmento de código aparece en azul y el de datos en verde, separados por una línea gruesa entre 7Fh y 80h y con un rótulo lateral para cada uno. La separación es lógica y no física: ambas zonas comparten la misma memoria y el mismo bus, que es precisamente la característica de la arquitectura von Neumann. Una celda vacía contiene 00h, que es el código de operación de HLT; gracias a eso, si el PC se sale de la zona de código, la máquina se detiene en lugar de interpretar basura. Las primitivas del enunciado, Read(address) y Write(address, value), son las subrutinas MemRead y MemWrite; se llaman así porque *Write* es una palabra reservada de VBA. Cada vez que una micro-operación accede a la memoria, el panel *Primitivas de memoria* del diagrama muestra la llamada, por ejemplo Read(11h) → 32h en amarillo o Write(82h, 0Fh) en salmón, y el log la registra. La Figura ${nFigura + 1} muestra los dos segmentos y la Figura ${nFigura + 2}, una escritura en el segmento de datos.`),
  ...FIGURA('imgs/10-MatrizMemoria.png', 'Matriz de memoria con los segmentos de código y datos', 'Estado final del programa demostrativo: el producto 0Fh quedó en la celda 82h. ' + PROPIA),
  ...FIGURA('imgs/13-PrimitivasMemoria.png', 'La instrucción STORE [82h], AX en la fase *Store*', 'El panel *Primitivas de memoria* muestra la llamada Write(82h, 00h), la misma que narra el panel inferior. ' + PROPIA),
  H2('Registros y banderas'),
  ...TABLA('Registros de la CPU simulada', [
    ['Lámina', 'Simulador', 'Contenido', 'Bits'],
    ['C.P.', 'PC', 'Dirección de la siguiente instrucción', '8'],
    ['R.I.', 'IR', 'Opcode y operando de la instrucción en curso', '8 + 8'],
    ['RDM', 'MAR', 'Dirección de la celda que se lee o escribe', '8'],
    ['RIM', 'MDR', 'Dato leído de memoria o pendiente de escribir', '8'],
    ['Acumulador', 'AX (Accumulator)', 'Registro de propósito general', '8'],
    ['—', 'BX', 'Registro de propósito general', '8'],
    ['REN1 / REN2', 'TMP1 / TMP2', 'Entradas temporales de la ALU', '8'],
    ['R. Estado', 'Flags (Status Register)', 'ZF, CF, SF y OF', '4'],
  ], [1, 1.3, 3, 0.6], { centro: [3] }),
  ...TABLA('Banderas del registro de estado', [
    ['Bandera', 'Se activa cuando', 'Ejemplo'],
    ['ZF (cero)', 'el resultado es exactamente cero', '42 − 42 = 0'],
    ['CF (acarreo)', 'hay acarreo o préstamo interpretando sin signo', '200 + 60 = 260 → queda 04h'],
    ['SF (signo)', 'el bit 7 del resultado vale 1', '5 − 7 = FEh'],
    ['OF (desbordamiento)', 'el resultado con signo sale de −128…127', '100 + 30 = 130 → se lee −126'],
  ], [1, 2, 2]),
  P('La ALU calcula CF y OF a la vez porque los mismos bits admiten dos lecturas: sin signo y en complemento a dos. Siguiendo la semántica de x86, INC y DEC no modifican CF, las operaciones lógicas ponen CF y OF a cero, y NOT, MOV, LOAD y STORE no alteran ninguna bandera.'),
  H2('Buses'),
  P('El ancho del *address bus* fija el tamaño de la memoria: con 8 líneas se numeran 256 celdas. Dentro de la CPU, los registros se comunican por un *internal data bus* compartido, como en los diagramas de bloques del 8085 (Loayza Carrasco, 2026a); el *address bus*, en cambio, es un camino dedicado desde el PC y desde el IR hacia el MAR. El *Selector* es el decodificador de direcciones que activa una sola celda entre las 256.'),
  H2('Conjunto de instrucciones'),
  P('El repertorio consta de cuarenta y siete códigos de operación. La codificación es sistemática: el nibble alto del opcode identifica la operación y el nibble bajo el modo de direccionamiento, de manera que el *Decoder* puede separarlos con una simple máscara de bits.'),
  ...TABLA('Codificación del opcode por nibbles', [
    ['Nibble alto', 'Operación', 'Nibble bajo', 'Modo', 'Bytes'],
    ['0', 'HLT, NOP', 'x0', 'AX, inmediato', '2'],
    ['1', 'MOV', 'x1', 'BX, inmediato', '2'],
    ['2', 'LOAD / STORE', 'x2', 'AX, BX', '1'],
    ['3 · 4 · 5', 'ADD, SUB, CMP', 'x3', 'BX, AX', '1'],
    ['6', 'INC, DEC, NOT', '', '', ''],
    ['7 · 8 · 9', 'AND, OR, XOR', '', '', ''],
    ['A', 'JMP, JZ, JNZ, JC, JNC, JS, JNS', '', '', ''],
  ], [1, 2.3, 1, 1.5, 0.7], { centro: [0, 2, 4], nota: 'ADD AX, inmediato es 30h; ADD AX, BX es 32h. La tabla completa de los 47 opcodes está en la hoja Teoria del libro y en el README; ambas se generan desde el mismo código fuente.' }),

  H1('El ciclo de instrucción en el simulador'),
  P('Cada instrucción se descompone en micro-operaciones, acciones elementales que se ejecutan una por pulso de reloj. Quien las ordena es el *Sequencer*, y el simulador construye esa lista, el microprograma, para cada instrucción antes de ejecutarla. Por eso la *Control Unit* de esta máquina es microprogramada, como la de los procesadores CISC, y no cableada.'),
  ...TABLA('Micro-operaciones de cada fase', [
    ['Fase', 'Micro-operaciones'],
    ['FETCH', 'MAR ← PC · MDR ← M[MAR] · IR ← MDR · ALU INC con Operand 1 = PC y Operand 2 = 1 (sin banderas) · PC ← ALU'],
    ['DECODE', 'El *Decoder* interpreta el opcode; si la instrucción ocupa dos bytes, busca el operando: MAR ← PC · MDR ← M[MAR] · IR.op ← MDR · PC ← PC + 1 en la ALU (dos ciclos)'],
    ['EXECUTE', 'La ALU opera y actualiza las banderas, se accede a memoria o el *Sequencer* evalúa la condición del salto'],
    ['STORE', 'Write-back: el resultado va al registro destino o a la memoria'],
  ], [0.8, 4]),
  P('Como en la lámina de clase, en la que el contador de programa se incrementa en uno mediante la unidad aritmético-lógica (Filippi, 2020), la máquina no tiene un incrementador propio. El *Sequencer* maneja la ALU con tres señales: *Operand 1*, un selector que elige entre TMP1 y el PC; *Operand 2*, que elige entre TMP2 y la constante 1; y *Operation*, la operación que debe hacer (ADD, SUB, INC, DEC, AND, OR, XOR o NOT). Para el incremento pone Operand 1 = PC, Operand 2 = 1 y Operation = INC, y en el ciclo siguiente el resultado vuelve al PC. Esa operación no carga el registro de estado: si el incremento cambiara ZF, un CMP seguido de JZ perdería su resultado justo al buscar el JZ. El resultado tampoco pasa por AX, que es un registro del programador y se perdería.'),
  P(`La Tabla ${nTabla + 1} detalla ADD AX, 05h, que ocupa dos bytes y consume quince ciclos de reloj. El PC se incrementa durante la búsqueda, antes de ejecutar; por eso siempre apunta a la instrucción siguiente, y por eso un salto tiene que sobrescribirlo.`),
  ...TABLA('Ejecución de ADD AX, 05h ciclo a ciclo', [
    ['Ciclo', 'Fase', 'Micro-operación', 'Efecto'],
    ['1', 'FETCH', 'MAR ← PC', 'La dirección de la instrucción sale por el address bus'],
    ['2', 'FETCH', 'MDR ← M[MAR]', 'El Selector activa la celda y devuelve el opcode'],
    ['3', 'FETCH', 'IR ← MDR', 'El opcode entra en el IR'],
    ['4', 'FETCH', 'ALU INC: Operand 1 = PC, Operand 2 = 1', 'La ALU incrementa el PC sin cargar las banderas'],
    ['5', 'FETCH', 'PC ← ALU', 'El PC pasa a apuntar al operando'],
    ['6', 'DECODE', 'Decodificar el IR', 'Se identifica ADD AX, imm8: dos bytes, modo inmediato'],
    ['7–9', 'DECODE', 'MAR ← PC · MDR ← M[MAR] · IR.op ← MDR', 'Se busca el segundo byte, el dato inmediato'],
    ['10–11', 'DECODE', 'ALU INC con el PC · PC ← ALU', 'El PC pasa a la instrucción siguiente'],
    ['12', 'EXECUTE', 'TMP1 ← AX', 'Primer operando a la entrada de la ALU'],
    ['13', 'EXECUTE', 'TMP2 ← IR.op', 'Segundo operando a la entrada de la ALU'],
    ['14', 'EXECUTE', 'ALU ADD: Operand 1 = TMP1, Operand 2 = TMP2', 'Se suma y se actualizan ZF, CF, SF y OF'],
    ['15', 'STORE', 'AX ← ALU', 'Write-back del resultado'],
  ], [0.6, 0.9, 2.6, 3], { centro: [0] }),

  H1('Interfaz y modos de ejecución'),
  P('Todo lo que ocurre dentro de la máquina tiene una representación visible. El editor de ensamblador, a la izquierda, muestra junto a cada línea la dirección donde quedó y los bytes que generó; durante la ejecución, la línea en curso se resalta. En el diagrama central, cada bus tiene el color de su tipo (azul el de direcciones, verde el de datos y morado el de control) y, cuando un dato circula, su camino se ilumina en naranja y un rótulo ámbar recorre el trayecto llevando el valor; cuando trabaja la ALU, los selectores Op 1 y Op 2 muestran qué operandos entran y el chip Operation, qué operación hace; los registros muestran su valor actual en azul marino y destellan al cambiar.'),
  ...TABLA('Controles del simulador', [
    ['Control', 'Acción'],
    ['LOAD', 'Ensambla el programa del editor y lo carga en memoria; reinicia la CPU'],
    ['STEP', 'Avanza una micro-operación, es decir, un ciclo de reloj'],
    ['STEP INSTR', 'Avanza una instrucción completa'],
    ['RUN', 'Ejecución continua a la velocidad del deslizador'],
    ['PAUSE', 'Detiene la ejecución continua sin perder el estado'],
    ['RESET', 'Pone a cero los registros y el PC y conserva la memoria'],
    ['Deslizador y *Animar datos*', 'Ajustan la velocidad; sin animación la ejecución es mucho más rápida'],
  ], [1.2, 3]),
  P(`El log de micro-operaciones registra cada ciclo con su fase, la operación y el estado de los registros, en el formato del ejemplo del enunciado (por ejemplo, MAR=0x12, MDR=0x05). El panel de la hoja muestra lo más reciente, y la hoja Log conserva la traza completa, con una fila por ciclo coloreada según su fase (Figura ${nFigura + 1}). Cualquier celda de la matriz puede editarse a mano, en hexadecimal, en decimal con el prefijo # o en binario con el sufijo b, lo que permite modificar un dato o una instrucción en vivo. El libro no guarda las ejecuciones: al cerrarlo no pregunta si guardar, y al abrirlo la CPU vuelve al estado inicial, con los registros a cero, el log vacío y el programa del editor ensamblado de nuevo.`),
  ...FIGURA('imgs/11-HojaLogTraza.png', 'Hoja Log con la traza de micro-operaciones', 'Primeros 33 ciclos del programa demostrativo; cada acceso a memoria indica su primitiva, Read o Write. ' + PROPIA),

  H1('El ensamblador'),
  P('El texto del editor se traduce a bytes mediante un ensamblador de dos pasadas. La primera recorre el programa calculando cuánto ocupa cada línea y anotando la dirección de cada etiqueta; la segunda resuelve los operandos y escribe los bytes en memoria. Las dos pasadas son necesarias por las referencias hacia adelante: cuando se lee JMP fin todavía no se sabe en qué dirección quedará fin.'),
  P('Admite etiquetas, comentarios, las directivas ORG y DB, números en decimal, hexadecimal y binario, valores negativos en complemento a dos y varios alias de x86, como MOV reg,[dir] en lugar de LOAD. Los errores se señalan marcando en rojo la línea culpable y explicando la causa; el editor, además, colorea cada palabra según lo que el ensamblador entendió de ella.'),

  H1('Programa demostrativo y traza de registros'),
  P('El programa demostrativo multiplica dos números sin una instrucción de multiplicación: suma el multiplicando tantas veces como indica el multiplicador, con un bucle y un salto condicional. Ocupa 26 bytes.'),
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
  ...TABLA('Traza de registros del programa demostrativo (extracto)', [
    ['#', 'Dir', 'Instrucción', 'Ciclos', 'AX', 'BX', 'ZF', 'Efecto'],
    ['1', '00h', 'MOV AX, 00h', '13', '0', '0', '0', '—'],
    ['2', '02h', 'STORE [82h], AX', '14', '0', '0', '0', 'M[82h] = 00h'],
    ['3', '04h', 'LOAD BX, [81h]', '14', '0', '3', '0', 'BX = M[81h]'],
    ['4', '06h', 'CMP BX, 00h', '15', '0', '3', '0', 'solo banderas'],
    ['5', '08h', 'JZ 16h', '14', '0', '3', '0', 'no salta'],
    ['6', '0Ah', 'DEC BX', '9', '0', '2', '0', '—'],
    ['10', '11h', 'ADD AX, BX', '10', '5', '5', '0', '—'],
    ['31', '12h', 'STORE [82h], AX', '14', '15', '5', '0', 'M[82h] = 0Fh'],
    ['35', '08h', 'JZ 16h', '14', '15', '0', '1', 'ZF = 1: salta a 16h'],
    ['36', '16h', 'HLT', '7', '15', '0', '1', 'fin'],
  ], [0.5, 0.7, 2, 0.8, 0.6, 0.6, 0.5, 2], { centro: [0, 3, 4, 5, 6], mono: [2], nota: 'La traza completa, instrucción por instrucción, está en el README y se genera ejecutando el simulador.' }),
  P('En total se ejecutan 36 instrucciones en 470 ciclos de reloj, un promedio de 13,1 ciclos por instrucción: el CPI de la fórmula T_CPU = NI × CPI × T_C vista en clase. El resultado, 0Fh, queda en la celda 82h. Si se cambia NUM1 a 7 directamente en la memoria y se pulsa RESET y RUN, el resultado pasa a 15h (21); si se sustituye el byte 32h de la dirección 11h por 42h, la suma se convierte en resta y el resultado es F1h, que es −15 en complemento a dos.'),

  H1('Gestión del proyecto'),
  P('El enunciado pide que el proyecto se gestione con un tablero Kanban en GitHub Projects, un historial de commits continuo y semántico, y documentación técnica en Markdown, y que la entrega consista únicamente en los enlaces al repositorio y al tablero.'),
  H2('Tablero Kanban'),
  P('El tablero tiene las cinco columnas del enunciado: *Backlog*, *To Do*, *In Progress*, *In Review / Testing* y *Done*. Cada tarea es un issue con título, descripción (quién la asigna, qué hacer y su objetivo), criterios de aceptación en forma de lista de verificación, responsable, fecha límite y el enlace a la parte del repositorio donde está el trabajo; además tiene fechas de inicio y fin en el tablero y una etiqueta según el tipo de trabajo (*design*, *feature*, *infra*, *testing*, *docs* o *bug*). Las tareas avanzan de columna en columna a medida que se trabajan. El tablero reúne veintiséis tareas: las veintidós del desarrollo y la documentación, y cuatro añadidas en la revisión final para hacer visibles los segmentos y las primitivas de memoria, rediseñar el libro, reescribir este documento en formato APA y reorganizar las imágenes.'),
  ...FIGURA('imgs/01-KanbanTablero.png', 'Tablero Kanban del proyecto en GitHub Projects', PROPIA),
  ...FIGURA('imgs/02-KanbanTarjetaDetalle.png', 'Detalle de una tarea con sus criterios de aceptación', PROPIA),
  ...FIGURA('imgs/03-KanbanHistorialTarjeta.png', 'Historial de una tarea', PROPIA),
  ...FIGURA('imgs/04-IssuesCerradas.png', 'Tareas cerradas en el repositorio', PROPIA),
  H2('Control de versiones'),
  P('El historial de Git usa mensajes semánticos (*feat* para funciones nuevas, *fix* para correcciones, *docs*, *test*, *build* y *chore*) repartidos a lo largo del desarrollo, y cada commit que entrega el trabajo de una tarea la cita con su número. Así se puede ir del tablero al código y del código a la tarea.'),
  ...FIGURA('imgs/05-HistorialCommits.png', 'Historial de commits del repositorio', PROPIA),
  H2('Documentación técnica'),
  P('El README del repositorio incluye el diagrama de bloques en Mermaid, la tabla formal de la ISA con opcode, bytes y descripción, el manual de usuario paso a paso y el análisis del programa de prueba con su traza de registros. La tabla de la ISA y la traza no se escriben a mano: un script las genera ejecutando el simulador, de modo que no pueden quedar desactualizadas. El repositorio incluye también un manual de uso detallado, este documento, las diapositivas de la defensa, la carpeta imgs con las capturas del proyecto y la carpeta video con el material del video base.'),
  ...FIGURA('imgs/06-ReadmePortada.png', 'Portada del README', PROPIA),
  ...FIGURA('imgs/07-ReadmeArquitectura.png', 'Diagrama de bloques en Mermaid dentro del README', PROPIA),
  ...FIGURA('imgs/08-ReadmeTablaISA.png', 'Tabla de la ISA en el README', PROPIA),
  H2('Entrega'),
  P('La entrega se realiza en la plataforma académica con dos enlaces: el repositorio de GitHub (Durán Cuenca, 2026) y el tablero de GitHub Projects. El repositorio es privado, y el docente es colaborador del repositorio y del tablero. Ningún commit ni movimiento del tablero se realiza después de la fecha límite.'),

  H1('Organización del software y verificación'),
  P('El código VBA está repartido en módulos con una responsabilidad cada uno, de modo que la ampliación prevista para el segundo parcial pueda añadirse sin rehacer lo existente.'),
  ...TABLA('Módulos VBA del simulador', [
    ['Módulo', 'Responsabilidad'],
    ['ModISA', 'Tabla de instrucciones: opcode, operandos, tamaño y banderas'],
    ['ModCPU', 'Registros, banderas y unidad aritmético-lógica'],
    ['ModMemoria', 'Los 256 bytes, la matriz, el inspector y las primitivas de acceso'],
    ['ModEnsamblador', 'Ensamblador de dos pasadas y programas de ejemplo'],
    ['ModSecuenciador', 'Control Unit: microprogramas, ejecución y log'],
    ['ModAnimacion', 'Buses, dato en tránsito, paneles y control de velocidad'],
    ['ModEditor', 'Coloreado del editor de ensamblador'],
    ['ModInterfaz', 'Botones e interfaz de pruebas'],
    ['ModUtil', 'Formatos numéricos, temporización y textos'],
  ], [1, 3], { mono: [0] }),
  P('El libro de Excel no se edita a mano: lo genera un conjunto de scripts de PowerShell a partir de los módulos VBA y de una descripción del diagrama en forma de datos. El diseño es así reproducible, y el historial de versiones muestra cambios legibles en texto en lugar de un archivo binario opaco. Una batería de pruebas automáticas comprueba 42 casos sin intervención.'),
  ...TABLA('Pruebas automáticas', [
    ['Categoría', 'Casos', 'Qué comprueba'],
    ['ALU y banderas', '14', 'Acarreo, desbordamiento con signo, cero y negativo en los casos límite'],
    ['Ensamblador', '23', 'Codificación correcta de cada modo y mensajes de error esperados'],
    ['Programas', '5', 'Los cinco ejemplos llegan a HLT con el resultado correcto en memoria'],
  ], [1.2, 0.6, 3], { centro: [1] }),

  H1('Decisiones de diseño'),
  ...TABLA('Decisiones de diseño y su justificación', [
    ['Decisión', 'Justificación'],
    ['Memoria de 256 bytes', 'Consecuencia directa de una dirección de 8 bits: 2⁸ = 256'],
    ['HLT con código 00h', 'Una zona de memoria vacía detiene la CPU en lugar de ejecutar basura'],
    ['Internal data bus compartido', 'Con dos registros generales, la ALU y el MDR, los enlaces punto a punto se vuelven inmanejables; es además el modelo del 8085'],
    ['El PC se incrementa en la ALU', 'Es lo que indica la lámina. La ALU hace INC con Operand 1 = PC y Operand 2 = 1 y el resultado vuelve al PC desde la salida de la ALU, no desde AX; la operación no carga las banderas para no alterar los saltos condicionales. Cuesta dos ciclos por incremento'],
    ['Selectores de operando y señal Operation visibles', 'Muestran las tres señales con que el Sequencer maneja la ALU: qué entra por cada operando y qué operación hace'],
    ['El operando se busca en la fase Decode', 'Es literalmente «preparar los operandos» y coincide con los ciclos de lectura del 8085 posteriores a la búsqueda'],
    ['Banderas con semántica de x86', 'El enunciado pide una arquitectura x86 de 8 bits'],
    ['Nombres técnicos en inglés', 'Es el estándar de la disciplina; la hoja Teoria da la equivalencia con los nombres de la lámina'],
    ['El libro se genera con scripts', 'Hace el diseño reproducible y revisable como texto'],
  ], [1.3, 3]),

  H1('Limitaciones y trabajo futuro'),
  VINETA('No hay segmentación en cauce (*pipeline*): cada instrucción termina antes de que empiece la siguiente. Incorporarla haría aparecer los riesgos de datos y de control estudiados en clase.'),
  VINETA('No existe pila ni instrucciones CALL y RET, de modo que no hay subrutinas.'),
  VINETA('El direccionamiento es directo e inmediato; falta el indirecto por registro, que permitiría recorrer vectores.'),
  VINETA('No hay jerarquía de memoria: no se simula caché.'),
  VINETA('Para el segundo parcial está prevista la incorporación del bus del sistema multiplexado, los controladores de entrada/salida y la gestión de interrupciones; la organización modular del código está pensada para eso.'),

  SALTO(),
  new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: 'Referencias' })] }),
  REF('Alcalde Lancharro, E., y García López, M. (s.f.). *Informática básica*. McGraw-Hill.'),
  REF('Durán Cuenca, L. (2026). *Simulador de CPU de 8 bits y memoria principal* [Software]. GitHub. https://github.com/Duranishhh/von-neumann-simulador-cpu-8bits-excel-vba'),
  REF('Filippi, J. (2020, 15 de junio). *2 Estructura de un computador Ciclo de Instrucción Ej1* [Video]. YouTube. https://www.youtube.com/watch?v=q4MAxVeNny4'),
  REF('Loayza Carrasco, P. C. (2026a). *8085* [Diapositivas de clase]. Universidad Católica Boliviana «San Pablo».'),
  REF('Loayza Carrasco, P. C. (2026b). *Ciclos del CPU* [Diapositivas de clase]. Universidad Católica Boliviana «San Pablo».'),
  REF('Loayza Carrasco, P. C. (2026c). *Evaluación primer parcial: Proyecto práctico y defensa oral* [Enunciado de evaluación]. Universidad Católica Boliviana «San Pablo».'),
  REF('Loayza Carrasco, P. C. (2026d). *Introducción a la arquitectura de computadoras* [Diapositivas de clase]. Universidad Católica Boliviana «San Pablo».'),
];

// =====================================================================
const encabezado = new Header({
  children: [new Paragraph({
    alignment: AlignmentType.RIGHT,
    children: [new TextRun({ children: [PageNumber.CURRENT], font: FUENTE, size: T12 })]
  })]
});

const titulo = (id, nombre, extra) => ({
  id, name: nombre, basedOn: 'Normal', next: 'Normal', quickFormat: true,
  run: { font: FUENTE, size: T12, bold: true, italics: !!extra.italics, color: '000000' },
  paragraph: { alignment: extra.align, spacing: { line: DOBLE, before: extra.before || 0, after: 0 }, keepNext: true, keepLines: true }
});

const doc = new Document({
  creator: 'Leonardo Durán Cuenca',
  title: TITULO,
  description: 'Documento del proyecto — Primer Parcial de Arquitectura de Computadoras (SIS-131)',
  numbering: {
    config: [{
      reference: 'vinetas',
      levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: convertInchesToTwip(0.5), hanging: convertInchesToTwip(0.25) } } } }]
    }]
  },
  styles: {
    default: { document: { run: { font: FUENTE, size: T12 }, paragraph: { spacing: { line: DOBLE } } } },
    paragraphStyles: [
      titulo('Heading1', 'Heading 1', { align: AlignmentType.CENTER, before: 240 }),
      titulo('Heading2', 'Heading 2', { align: AlignmentType.LEFT }),
      titulo('Heading3', 'Heading 3', { align: AlignmentType.LEFT, italics: true }),
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840, orientation: PageOrientation.PORTRAIT },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 720 }
      }
    },
    headers: { default: encabezado },
    children: [...portada, ...indice, ...cuerpo]
  }]
});

const salida = path.join(RAIZ, 'docs', 'Documento-Proyecto-SimuladorCPU.docx');
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(salida, buf);
  console.log('OK ->', salida, (buf.length / 1024).toFixed(0) + ' KB · figuras: ' + nFigura + ' · tablas: ' + nTabla);
});
