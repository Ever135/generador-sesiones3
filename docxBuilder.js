// docxBuilder.js
// Receives session metadata + AI-generated content → returns a .docx Buffer.

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, WidthType, BorderStyle, ShadingType, VerticalAlign, LevelFormat,
} = require("docx");

// ── Shared helpers ────────────────────────────────────────────────────────────
const mkB  = (color, size = 3) => ({ style: BorderStyle.SINGLE, size, color });
const bAll = (c, s = 3)       => { const b = mkB(c, s); return { top: b, bottom: b, left: b, right: b }; };

const MAIN = "1B3A6B", ACC = "C0392B", GREEN = "1A6B1A", PURP = "6A1B9A", GOLD = "7A5200", TEAL = "0E6655";

function tx(text, opts = {}) {
  return new TextRun({ text, size: opts.size || 20, font: "Arial", bold: opts.bold, italics: opts.italic, color: opts.color || "222222" });
}

function p(content, opts = {}) {
  const children = typeof content === "string" ? [tx(content, opts)] : content;
  return new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    spacing: { before: opts.before ?? 55, after: opts.after ?? 45 },
    children,
  });
}

function bul(text, color = "222222") {
  return new Paragraph({
    numbering: { reference: "b0", level: 0 },
    spacing: { before: 28, after: 28 },
    children: [tx(text, { color })],
  });
}

function h3(label, color = MAIN) {
  return new Paragraph({
    spacing: { before: 130, after: 55 },
    border: { bottom: mkB(color, 5) },
    children: [tx(label, { bold: true, size: 22, color })],
  });
}

function sp() { return new Paragraph({ spacing: { before: 60, after: 50 }, children: [tx("")] }); }

// Generic table cell helpers
function hCell(text, w, bg = MAIN) {
  return new TableCell({
    borders: bAll(MAIN),
    width: { size: w, type: WidthType.DXA },
    shading: { fill: bg, type: ShadingType.CLEAR },
    margins: { top: 75, bottom: 75, left: 110, right: 110 },
    verticalAlign: VerticalAlign.CENTER,
    children: [p([tx(text, { bold: true, color: "FFFFFF", size: 20 })], { align: AlignmentType.CENTER, before: 0, after: 0 })],
  });
}

function dCell(children, w, bg = "FFFFFF") {
  return new TableCell({
    borders: bAll("BBBBBB", 2),
    width: { size: w, type: WidthType.DXA },
    shading: { fill: bg, type: ShadingType.CLEAR },
    margins: { top: 65, bottom: 65, left: 110, right: 110 },
    verticalAlign: VerticalAlign.TOP,
    children: Array.isArray(children) ? children : [p(children)],
  });
}

// Moment section header (2-cell row with colored bg)
function momentHeader(label, tiempo, bg) {
  return new TableRow({
    children: [
      new TableCell({
        borders: bAll(bg), width: { size: 7100, type: WidthType.DXA },
        shading: { fill: bg, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 130, right: 130 },
        children: [p([tx(label, { bold: true, size: 24, color: "FFFFFF" })], { before: 0, after: 0 })],
      }),
      new TableCell({
        borders: bAll(bg), width: { size: 2260, type: WidthType.DXA },
        shading: { fill: bg, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 130, right: 130 },
        children: [p([tx(`⏱ ${tiempo}`, { bold: true, size: 21, color: "FFFFFF" })], { align: AlignmentType.CENTER, before: 0, after: 0 })],
      }),
    ],
  });
}

function fullRow(children) {
  return new TableRow({
    children: [
      new TableCell({
        borders: bAll("CCCCCC", 2),
        width: { size: 9360, type: WidthType.DXA },
        columnSpan: 2,
        margins: { top: 110, bottom: 110, left: 160, right: 160 },
        children,
      }),
    ],
  });
}

// ── SECTION BUILDERS ──────────────────────────────────────────────────────────

function buildInfoTable(session) {
  function row(label, value, bgL = "EDF0F9") {
    return new TableRow({
      children: [
        new TableCell({ borders: bAll("AAAAAA", 2), width: { size: 2600, type: WidthType.DXA },
          shading: { fill: bgL, type: ShadingType.CLEAR }, margins: { top: 65, bottom: 65, left: 110, right: 110 },
          children: [p([tx(label, { bold: true, color: MAIN })], { before: 0, after: 0 })] }),
        new TableCell({ borders: bAll("AAAAAA", 2), width: { size: 6760, type: WidthType.DXA },
          margins: { top: 65, bottom: 65, left: 110, right: 110 },
          children: [p(typeof value === "string" ? [tx(value)] : value, { before: 0, after: 0 })] }),
      ],
    });
  }
  return new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [2600, 6760],
    rows: [
      row("I.E.", ""),
      row("TÍTULO DE LA UNIDAD", session.unidad),
      row("TÍTULO DE LA SESIÓN", session.titulo),
      row("ÁREA CURRICULAR", session.area),
      row("CICLO / GRADO", `${session.ciclo} Ciclo  /  ${session.grado}° de Secundaria`),
      row("DURACIÓN / FECHA", `${session.minutos} minutos  /  Fecha: _______________`),
      row("ESTUDIANTE PRACTICANTE", ""),
      row("PROPÓSITO", [p([tx(content.proposito, { color: GOLD })], { before: 0, after: 0 })], "FFF9E6"),
    ],
  });
}

// ── Main builder function ─────────────────────────────────────────────────────

/**
 * @param {Object} session  - entry from sessions.json
 * @param {Object} content  - output from claudeContent.generateContent()
 * @returns {Buffer}        - .docx file buffer
 */
async function buildDocx(session, content) {

  // ── 1. PROPÓSITOS TABLE ────────────────────────────────────────────────────
  const propTable = new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [2200, 2580, 2580, 2000],
    rows: [
      new TableRow({ tableHeader: true, children: [
        hCell("Competencias / Capacidades", 2200), hCell("Desempeños PRECISADOS", 2580),
        hCell("Criterios de evaluación", 2580), hCell("Evidencia / Instrumento", 2000),
      ]}),
      new TableRow({ children: [
        dCell([p([tx(session.competencia, { bold: true, color: MAIN })], { before: 30, after: 20 }),
               ...(content.desempenos || []).map(d => bul(d))], 2200, "EDF0F9"),
        dCell((content.desempenos || []).map(d => bul(d)), 2580),
        dCell((content.criterios || []).map(c => bul(c)), 2580),
        dCell([p("Ficha de trabajo + observación directa.", { before: 20, after: 20 }),
               p([tx("Instrumento: ", { bold: true, color: MAIN }), tx("Rúbrica analítica")])], 2000),
      ]}),
      new TableRow({ children: [
        dCell([p([tx("Enfoque transversal", { bold: true, color: GREEN })])], 2200, "E8F5E9"),
        new TableCell({ borders: bAll("AAAAAA", 2), width: { size: 7160, type: WidthType.DXA }, columnSpan: 3,
          shading: { fill: "E8F5E9", type: ShadingType.CLEAR }, margins: { top: 65, bottom: 65, left: 110, right: 110 },
          children: [p([tx(content.enfoque || "", { color: GREEN })], { before: 0, after: 0 })] }),
      ]}),
    ],
  });

  // ── 2. INICIO CONTENT ─────────────────────────────────────────────────────
  const inicio = content.inicio || {};
  const inicioChildren = [
    h3("🎮  MOTIVACIÓN — " + (inicio.motivacion?.estrategia || ""), GREEN),
    p(inicio.motivacion?.descripcion || ""),
    ...(inicio.motivacion?.gamificacion ? [p([tx("🎯 Sistema de gamificación: ", { bold: true, color: GREEN }), tx(inicio.motivacion.gamificacion)])] : []),
    sp(),

    h3("📋  SABERES PREVIOS — " + (inicio.saberesPrevios?.estrategia || ""), MAIN),
    p(inicio.saberesPrevios?.descripcion || ""),
    ...(inicio.saberesPrevios?.preguntas || []).map(q => bul(q)),
    sp(),

    h3("🧠  CONFLICTO COGNITIVO (PROBLEMATIZACIÓN / RETO)", ACC),
    new Paragraph({ spacing: { before: 40, after: 40 },
      shading: { fill: "FDECEA", type: ShadingType.CLEAR },
      children: [tx(`🔥  RETO: ${inicio.conflictoCognitivo?.situacion || ""}`, { bold: true, color: ACC })] }),
    ...(inicio.conflictoCognitivo?.preguntas || []).map(q => bul(q, ACC)),
    p(inicio.conflictoCognitivo?.descripcion || "", { color: "444444", italic: true }),
    sp(),

    h3("🎯  PROPÓSITO DE LA SESIÓN", GOLD),
    p([tx("¿QUÉ? ", { bold: true, color: GOLD }), tx(inicio.proposito?.que || "")]),
    p([tx("¿PARA QUÉ? ", { bold: true, color: GOLD }), tx(inicio.proposito?.paraQue || "")]),
  ];

  // ── 3. DESARROLLO CONTENT ─────────────────────────────────────────────────
  const pdColors = ["1565C0", "1565C0", "1565C0", "1565C0", "1565C0"];
  const pdEmojis = ["📌", "📌", "📌", "📌", "📌"];
  const desarrolloChildren = [];

  (content.desarrollo || []).forEach((pd, i) => {
    desarrolloChildren.push(
      h3(`${pdEmojis[i]}  PD ${pd.numero}: ${pd.nombre.toUpperCase()}  (${pd.tiempo}) — Estrategia: ${pd.estrategia}`, pdColors[i])
    );

    if (pd.situacion) {
      desarrolloChildren.push(new Paragraph({
        spacing: { before: 40, after: 40 },
        shading: { fill: "EDF0F9", type: ShadingType.CLEAR },
        children: [tx(pd.situacion, { color: MAIN })],
      }));
    }

    if (pd.descripcion) desarrolloChildren.push(p(pd.descripcion));

    if (pd.accionDocente?.length) {
      desarrolloChildren.push(p([tx("Acciones del docente:", { bold: true })], { before: 60, after: 20 }));
      pd.accionDocente.forEach(a => desarrolloChildren.push(bul(a)));
    }

    if (pd.preguntasSocraticas?.length || pd.preguntasHeuristicas?.length) {
      const qs = pd.preguntasSocraticas || pd.preguntasHeuristicas;
      desarrolloChildren.push(p([tx("Preguntas clave:", { bold: true, color: TEAL })], { before: 60, after: 20 }));
      qs.forEach(q => desarrolloChildren.push(bul(q, "555555")));
    }

    if (pd.accionEstudiante?.length) {
      desarrolloChildren.push(p([tx("Acciones del estudiante:", { bold: true })], { before: 60, after: 20 }));
      pd.accionEstudiante.forEach(a => desarrolloChildren.push(bul(a)));
    }

    if (pd.conceptosClave?.length) {
      desarrolloChildren.push(p([tx("Conceptos clave a formalizar:", { bold: true })], { before: 60, after: 20 }));
      pd.conceptosClave.forEach(c => desarrolloChildren.push(bul(c)));
    }

    if (pd.preguntasReflexion?.length) {
      desarrolloChildren.push(p([tx("Preguntas de reflexión:", { bold: true, color: PURP })], { before: 60, after: 20 }));
      pd.preguntasReflexion.forEach(q => desarrolloChildren.push(bul(q, "555555")));
    }

    if (pd.formalizacion) desarrolloChildren.push(p(pd.formalizacion, { before: 50, after: 50 }));

    if (pd.problemaNuevo) {
      desarrolloChildren.push(p([tx("Nuevo problema: ", { bold: true }), tx(pd.problemaNuevo)], { before: 50, after: 30 }));
    }
    if (pd.variante) {
      desarrolloChildren.push(p([tx("Variante creativa: ", { bold: true, color: TEAL }), tx(pd.variante)]));
    }

    if (pd.gamificacion) {
      desarrolloChildren.push(p([tx("🎮 ", {}), tx(pd.gamificacion, { bold: true, color: GREEN })], { before: 50, after: 60 }));
    }

    desarrolloChildren.push(sp());
  });

  // ── 4. CIERRE CONTENT ─────────────────────────────────────────────────────
  const cierre = content.cierre || {};
  const cierreChildren = [];

  // Rúbrica table
  const rubricaRows = [
    new TableRow({ tableHeader: true, children: [
      hCell("Criterio", 2100, PURP), hCell("Logrado (4)", 1815, PURP),
      hCell("En proceso (3)", 1815, PURP), hCell("Inicio (2)", 1815, PURP), hCell("No evidencia (1)", 1815, PURP),
    ]}),
    ...(content.rubrica || []).map((r, i) => new TableRow({ children: [
      dCell(r.criterio, 2100, i % 2 === 0 ? "F3E5F5" : "EDF0F9"),
      dCell(r.logrado4 || "", 1815), dCell(r.proceso3 || "", 1815, "F5F5F5"),
      dCell(r.inicio2 || "", 1815), dCell(r.noEvidencia1 || "", 1815, "F5F5F5"),
    ]})),
  ];

  cierreChildren.push(
    h3("📊  EVALUACIÓN FORMATIVA", PURP),
    p([tx("Instrumento: ", { bold: true }), tx(cierre.evaluacion?.instrumento || "Rúbrica analítica")]),
  );

  if (rubricaRows.length > 1) {
    cierreChildren.push(
      new Table({ width: { size: 9020, type: WidthType.DXA }, columnWidths: [2100, 1815, 1815, 1815, 1815], rows: rubricaRows }),
    );
  }

  if (cierre.evaluacion?.exitTicket?.length) {
    cierreChildren.push(
      sp(),
      p([tx("Exit Ticket (individual):", { bold: true })], { before: 80, after: 30 }),
      new Paragraph({
        spacing: { before: 40, after: 40 },
        shading: { fill: "F3E5F5", type: ShadingType.CLEAR },
        children: cierre.evaluacion.exitTicket.map((q, i) =>
          new TextRun({ text: `${i + 1}. ${q}${i < cierre.evaluacion.exitTicket.length - 1 ? "\n" : ""}`, size: 20, font: "Arial", color: PURP, break: i > 0 ? 1 : 0 })
        ),
      }),
    );
  }

  cierreChildren.push(
    sp(),
    h3("🪞  METACOGNICIÓN — " + (cierre.metacognicion?.tecnica || ""), PURP),
    p(cierre.metacognicion?.descripcion || ""),
    ...(cierre.metacognicion?.preguntas || []).map(q => bul(q)),
    sp(),
    h3("📚  TAREA DIFERENCIADA", TEAL),
    p([tx("🟢 Nivel básico: ", { bold: true, color: GREEN }), tx(cierre.tarea?.basico || "")]),
    p([tx("🟡 Nivel medio: ", { bold: true, color: GOLD }), tx(cierre.tarea?.medio || "")]),
    p([tx("🔴 Nivel avanzado: ", { bold: true, color: ACC }), tx(cierre.tarea?.avanzado || "")]),
  );

  // ── 5. MOMENTOS TABLE ─────────────────────────────────────────────────────
  const momentosTable = new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [7100, 2260],
    rows: [
      momentHeader("🟢  INICIO", "15 minutos", "1A6B1A"),
      fullRow(inicioChildren),
      momentHeader("🔵  DESARROLLO — Procesos Didácticos de Matemática", "55 minutos", "1565C0"),
      fullRow(desarrolloChildren),
      momentHeader("🟣  CIERRE", "10 minutos", "6A1B9A"),
      fullRow(cierreChildren),
    ],
  });

  // ── 6. FIRMAS ─────────────────────────────────────────────────────────────
  const firmasTable = new Table({
    width: { size: 9360, type: WidthType.DXA }, columnWidths: [4680, 4680],
    rows: [
      new TableRow({ children: [
        dCell([p([tx(".............................................................................")], { align: AlignmentType.CENTER, before: 180, after: 20 }),
               p([tx("Firma del/a estudiante practicante", { bold: true })], { align: AlignmentType.CENTER, before: 0, after: 0 })], 4680),
        dCell([p([tx(".............................................................................")], { align: AlignmentType.CENTER, before: 180, after: 20 }),
               p([tx("Firma de la docente de aula", { bold: true })], { align: AlignmentType.CENTER, before: 0, after: 0 })], 4680),
      ]}),
      new TableRow({ children: [
        new TableCell({ borders: bAll("AAAAAA", 2), width: { size: 9360, type: WidthType.DXA }, columnSpan: 2,
          margins: { top: 60, bottom: 60, left: 110, right: 110 },
          children: [p([tx(".............................................................................")], { align: AlignmentType.CENTER, before: 180, after: 20 }),
                     p([tx("Firma del docente de Módulo de PI - V", { bold: true })], { align: AlignmentType.CENTER, before: 0, after: 0 })] }),
      ]}),
    ],
  });

  // ── 7. DOCUMENT ASSEMBLY ──────────────────────────────────────────────────
  // Build infoTable here so it can access 'content.proposito'
  function buildInfoTableLocal() {
    function row(label, value, bgL = "EDF0F9") {
      return new TableRow({
        children: [
          new TableCell({ borders: bAll("AAAAAA", 2), width: { size: 2600, type: WidthType.DXA },
            shading: { fill: bgL, type: ShadingType.CLEAR }, margins: { top: 65, bottom: 65, left: 110, right: 110 },
            children: [p([tx(label, { bold: true, color: MAIN })], { before: 0, after: 0 })] }),
          new TableCell({ borders: bAll("AAAAAA", 2), width: { size: 6760, type: WidthType.DXA },
            margins: { top: 65, bottom: 65, left: 110, right: 110 },
            children: [p(typeof value === "string" ? [tx(value)] : value, { before: 0, after: 0 })] }),
        ],
      });
    }
    return new Table({
      width: { size: 9360, type: WidthType.DXA }, columnWidths: [2600, 6760],
      rows: [
        row("I.E.", ""),
        row("TÍTULO DE LA UNIDAD", session.unidad),
        row("TÍTULO DE LA SESIÓN", session.titulo),
        row("ÁREA CURRICULAR", session.area),
        row("CICLO / GRADO", `${session.ciclo} Ciclo  /  ${session.grado}° de Secundaria`),
        row("DURACIÓN / FECHA", `${session.minutos} minutos  /  Fecha: _______________`),
        row("ESTUDIANTE PRACTICANTE", ""),
        row("PROPÓSITO", [p([tx(content.proposito || "", { color: GOLD })], { before: 0, after: 0 })], "FFF9E6"),
      ],
    });
  }

  const doc = new Document({
    numbering: { config: [
      { reference: "b0", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 360 } } } }] },
    ]},
    styles: { default: { document: { run: { font: "Arial", size: 20 } } } },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, right: 900, bottom: 900, left: 900 } } },
      children: [
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 },
          children: [tx(`SESIÓN DE APRENDIZAJE N° ${session.numero}-UA7`, { bold: true, size: 30, color: MAIN })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 40 },
          border: { bottom: mkB(MAIN, 7) },
          children: [tx(`${session.titulo}  |  ${session.grado}° Secundaria  |  ${session.minutos} min`, { size: 22, color: "555555" })] }),
        sp(),
        new Paragraph({ spacing: { before: 120, after: 60 }, border: { bottom: mkB(MAIN, 5) },
          children: [tx("I.  DATOS INFORMATIVOS", { bold: true, size: 23, color: MAIN })] }),
        sp(), buildInfoTableLocal(), sp(),
        new Paragraph({ spacing: { before: 120, after: 60 }, border: { bottom: mkB(MAIN, 5) },
          children: [tx("II.  PROPÓSITOS DE APRENDIZAJE", { bold: true, size: 23, color: MAIN })] }),
        sp(), propTable, sp(),
        new Paragraph({ spacing: { before: 120, after: 60 }, border: { bottom: mkB(MAIN, 5) },
          children: [tx("III.  MOMENTOS DE LA SESIÓN", { bold: true, size: 23, color: MAIN })] }),
        sp(), momentosTable, sp(),
        new Paragraph({ spacing: { before: 60, after: 100 },
          children: [tx("Adjuntar: ficha de trabajo, rúbrica e instrumento de autoevaluación.", { size: 19, color: "666666", italic: true })] }),
        firmasTable,
      ],
    }],
  });

  return Packer.toBuffer(doc);
}

module.exports = { buildDocx };
