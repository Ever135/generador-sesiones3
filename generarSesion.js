// generarSesion.js
// Ejecuta: node generarSesion.js
// Requiere:
// npm install docx fs-extra

const fs = require("fs-extra");
const path = require("path");
const { buildDocx } = require("./docxBuilder");

// ─────────────────────────────────────────────────────────────
// DATOS DE LA SESIÓN
// ─────────────────────────────────────────────────────────────

const session = {
  numero: "01",
  unidad: "Estadística y análisis de datos",
  titulo: "Gráficos estadísticos para datos agrupados",
  area: "Matemática",
  ciclo: "VII",
  grado: 5,
  minutos: 90,

  competencia:
    "Resuelve problemas de gestión de datos e incertidumbre",
};

// ─────────────────────────────────────────────────────────────
// CONTENIDO GENERADO POR IA
// (Simulación de Claude / OpenAI)
// ─────────────────────────────────────────────────────────────

const content = {
  proposito:
    "Los estudiantes interpretan y construyen gráficos estadísticos para representar datos agrupados en intervalos.",

  desempenos: [
    "Organiza datos agrupados en tablas de frecuencia.",
    "Interpreta gráficos estadísticos.",
    "Representa información mediante histogramas y polígonos.",
  ],

  criterios: [
    "Construye correctamente tablas de frecuencia.",
    "Representa adecuadamente gráficos estadísticos.",
    "Interpreta información estadística.",
  ],

  enfoque:
    "Enfoque de búsqueda de la excelencia y trabajo colaborativo.",

  // ───────────────────────────
  // INICIO
  // ───────────────────────────

  inicio: {
    motivacion: {
      estrategia: "Gamificación estadística",
      descripcion:
        "Los estudiantes participan en un reto grupal interpretando gráficos reales de redes sociales y deportes.",
      gamificacion:
        "Cada grupo gana puntos al resolver correctamente los retos.",
    },

    saberesPrevios: {
      estrategia: "Lluvia de ideas",
      descripcion:
        "Se dialoga sobre gráficos observados en noticias y redes sociales.",
      preguntas: [
        "¿Qué tipos de gráficos conoces?",
        "¿Dónde observas gráficos en la vida diaria?",
        "¿Qué información muestran?",
      ],
    },

    conflictoCognitivo: {
      situacion:
        "Un periódico muestra un histograma mal elaborado que genera interpretaciones erróneas.",
      preguntas: [
        "¿Qué errores observas?",
        "¿Por qué puede confundir a las personas?",
      ],
      descripcion:
        "Los estudiantes analizan la importancia de representar correctamente los datos.",
    },

    proposito: {
      que:
        "Aprenderemos a construir e interpretar gráficos estadísticos.",
      paraQue:
        "Para representar información y tomar decisiones basadas en datos.",
    },
  },

  // ───────────────────────────
  // DESARROLLO
  // ───────────────────────────

  desarrollo: [
    {
      numero: 1,
      nombre: "Familiarización",
      tiempo: "15 min",
      estrategia: "Observación guiada",

      situacion:
        "Se presenta una tabla de frecuencias con datos agrupados.",

      descripcion:
        "Los estudiantes identifican intervalos, frecuencias y amplitudes.",

      accionDocente: [
        "Explica la estructura de una tabla estadística.",
        "Orienta la identificación de intervalos.",
      ],

      preguntasSocraticas: [
        "¿Qué representa cada intervalo?",
        "¿Qué significa la frecuencia?",
      ],

      accionEstudiante: [
        "Observan tablas.",
        "Responden preguntas.",
      ],

      conceptosClave: [
        "Frecuencia absoluta",
        "Intervalo",
        "Marca de clase",
      ],

      formalizacion:
        "Se formaliza la estructura de una tabla de datos agrupados.",

      gamificacion:
        "Puntos extra por participación activa.",
    },

    {
      numero: 2,
      nombre: "Búsqueda de estrategias",
      tiempo: "20 min",
      estrategia: "Trabajo colaborativo",

      descripcion:
        "Los estudiantes elaboran histogramas en equipos.",

      accionDocente: [
        "Entrega fichas de trabajo.",
        "Monitorea el trabajo grupal.",
      ],

      preguntasHeuristicas: [
        "¿Cómo representarías las frecuencias?",
        "¿Qué escala utilizarías?",
      ],

      accionEstudiante: [
        "Construyen histogramas.",
        "Discuten estrategias.",
      ],

      conceptosClave: [
        "Histograma",
        "Escala",
      ],

      formalizacion:
        "Se sistematiza el procedimiento de construcción del histograma.",
    },

    {
      numero: 3,
      nombre: "Socialización",
      tiempo: "10 min",
      estrategia: "Exposición grupal",

      descripcion:
        "Cada equipo presenta sus gráficos estadísticos.",

      accionDocente: [
        "Retroalimenta las presentaciones.",
      ],

      accionEstudiante: [
        "Explican procedimientos.",
        "Comparan resultados.",
      ],

      preguntasReflexion: [
        "¿Qué dificultades tuvieron?",
        "¿Qué aprendieron?",
      ],

      formalizacion:
        "Se consolidan criterios para interpretar gráficos.",
    },

    {
      numero: 4,
      nombre: "Formalización",
      tiempo: "5 min",
      estrategia: "Síntesis guiada",

      descripcion:
        "Se resume el procedimiento correcto para construir gráficos.",

      conceptosClave: [
        "Polígono de frecuencia",
        "Ojiva",
      ],

      formalizacion:
        "Se registran conclusiones en el cuaderno.",
    },

    {
      numero: 5,
      nombre: "Transferencia",
      tiempo: "5 min",
      estrategia: "Aplicación contextualizada",

      descripcion:
        "Resuelven un nuevo problema con datos reales.",

      problemaNuevo:
        "Construir un histograma con datos de edades de estudiantes.",

      variante:
        "Utilizar herramientas digitales para representar los datos.",
    },
  ],

  // ───────────────────────────
  // CIERRE
  // ───────────────────────────

  cierre: {
    evaluacion: {
      instrumento: "Rúbrica analítica",

      exitTicket: [
        "¿Qué aprendiste hoy?",
        "¿Qué gráfico te resultó más útil?",
        "¿Dónde aplicarías este aprendizaje?",
      ],
    },

    metacognicion: {
      tecnica: "Escalera metacognitiva",

      descripcion:
        "Los estudiantes reflexionan sobre su proceso de aprendizaje.",

      preguntas: [
        "¿Qué aprendí?",
        "¿Cómo lo aprendí?",
        "¿Para qué me servirá?",
      ],
    },

    tarea: {
      basico:
        "Resolver ejercicios de tablas de frecuencia.",

      medio:
        "Construir histogramas de datos reales.",

      avanzado:
        "Interpretar gráficos estadísticos de periódicos.",
    },
  },

  // ───────────────────────────
  // RÚBRICA
  // ───────────────────────────

  rubrica: [
    {
      criterio:
        "Construye tablas de frecuencia",

      logrado4:
        "Construye correctamente la tabla.",

      proceso3:
        "Presenta pequeños errores.",

      inicio2:
        "Necesita apoyo constante.",

      noEvidencia1:
        "No logra construirla.",
    },

    {
      criterio:
        "Interpreta gráficos estadísticos",

      logrado4:
        "Interpreta correctamente toda la información.",

      proceso3:
        "Interpreta parcialmente.",

      inicio2:
        "Tiene dificultades.",

      noEvidencia1:
        "No interpreta.",
    },
  ],
};

// ─────────────────────────────────────────────────────────────
// GENERAR DOCX
// ─────────────────────────────────────────────────────────────

async function main() {
  try {
    console.log("⏳ Generando sesión...");

    const buffer = await buildDocx(session, content);

    const outDir = path.join(__dirname, "output");

    await fs.ensureDir(outDir);

    const outputPath = path.join(
      outDir,
      "Sesion_Aprendizaje.docx"
    );

    await fs.writeFile(outputPath, buffer);

    console.log("✅ Documento generado:");
    console.log(outputPath);

  } catch (err) {
    console.error("❌ Error al generar DOCX");
    console.error(err);
  }
}

main();
