/**
 * AUTOEVALUACIÓN - Colegio Técnico San Cristóbal Sur
 * Backend en Google Apps Script.
 *
 * Cómo instalarlo: ver instrucciones que te dio Claude en el chat.
 * Este archivo va en el editor de Apps Script como "Codigo.gs".
 */

const SHEET_NAME = 'Respuestas';

// ⚠️ ACTUALIZA ESTO ANTES DE CADA PERIODO NUEVO (por ejemplo: "2026 - Periodo 3").
// Mientras este valor no cambie, un mismo documento + asignatura no podrá enviar dos veces.
// Al cambiarlo para el siguiente periodo, todos pueden volver a diligenciarla.
const PERIODO_ACTUAL = '2026 - Periodo 2';

// Debe coincidir en cantidad y orden con los criterios del formulario (Formulario.html)
const NOMBRES_CRITERIOS = [
  'Puntualidad',
  'Participación',
  'Responsabilidad',
  'Respeto',
  'Comprensión de conceptos propios',
  'Resolución de problemas',
  'Transversalidad',
  'Creatividad e innovación',
  'Trabajo en equipo',
  'Calidad de las actividades'
];

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Formulario')
    .setTitle('Autoevaluación - Colegio Técnico San Cristóbal Sur')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = [
      'Marca temporal', 'Documento', 'Nombre', 'Curso', 'Asignatura', 'Periodo',
      ...NOMBRES_CRITERIOS,
      'Promedio', 'Nivel',
      'Aspectos positivos', 'Aspectos a mejorar'
    ];
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function yaExisteRegistro_(sheet, documento, asignatura, periodo) {
  const data = sheet.getDataRange().getValues();
  const docBuscado = String(documento).trim().toLowerCase();
  const asigBuscada = String(asignatura).trim().toLowerCase();
  const periodoBuscado = String(periodo).trim().toLowerCase();
  for (let i = 1; i < data.length; i++) {
    const docFila = String(data[i][1]).trim().toLowerCase();
    const asigFila = String(data[i][4]).trim().toLowerCase();
    const periodoFila = String(data[i][5]).trim().toLowerCase();
    if (docFila === docBuscado && asigFila === asigBuscada && periodoFila === periodoBuscado) {
      return true;
    }
  }
  return false;
}

function nivelDe_(prom) {
  if (prom >= 4.5) return 'Superior';
  if (prom >= 4.0) return 'Alto';
  if (prom >= 3.0) return 'Básico';
  return 'Bajo';
}

/**
 * Función que llama el formulario al enviar.
 * payload = { nombre, documento, curso, respuestas: [10 números 2-5], aspectosPositivos, aspectosMejorar }
 * Devuelve { promedio, nivel } si todo sale bien.
 * Lanza un error (con mensaje legible) si algo falla o si el documento ya envió antes.
 */
function enviarAutoevaluacion(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000); // evita que dos envíos simultáneos con el mismo documento pasen a la vez
  try {
    const nombre = (payload && payload.nombre || '').trim();
    const documento = (payload && payload.documento || '').trim();
    const curso = (payload && payload.curso || '').trim();
    const asignatura = (payload && payload.asignatura || '').trim();
    const respuestas = (payload && payload.respuestas) || [];
    const aspectosPositivos = (payload && payload.aspectosPositivos || '').trim();
    const aspectosMejorar = (payload && payload.aspectosMejorar || '').trim();

    if (!nombre || !documento || !curso || !asignatura) {
      throw new Error('Completa nombre completo, número de identificación, curso y asignatura.');
    }
    if (!Array.isArray(respuestas) || respuestas.length !== NOMBRES_CRITERIOS.length ||
        respuestas.some(v => v === null || v === undefined || isNaN(Number(v)))) {
      throw new Error('Responde los ' + NOMBRES_CRITERIOS.length + ' criterios antes de enviar.');
    }
    if (!aspectosPositivos || !aspectosMejorar) {
      throw new Error('Responde las dos preguntas finales sobre aspectos positivos y para mejorar.');
    }

    const sheet = getOrCreateSheet_();

    if (yaExisteRegistro_(sheet, documento, asignatura, PERIODO_ACTUAL)) {
      throw new Error('Ya existe una autoevaluación enviada para esta asignatura en este periodo, con este número de identificación.');
    }

    const valores = respuestas.map(Number);
    const suma = valores.reduce((a, b) => a + b, 0);
    const promedio = Math.round((suma / valores.length) * 100) / 100;
    const nivel = nivelDe_(promedio);

    sheet.appendRow([
      new Date(),
      documento,
      nombre,
      curso,
      asignatura,
      PERIODO_ACTUAL,
      ...valores,
      promedio,
      nivel,
      aspectosPositivos,
      aspectosMejorar
    ]);

    return { promedio: promedio, nivel: nivel };
  } finally {
    lock.releaseLock();
  }
}
