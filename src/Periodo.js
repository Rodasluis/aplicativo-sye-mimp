// =============================================
// PERIODO DE REPORTE — el mismo aplicativo sirve para cualquier año
// =============================================
// El código no contiene años. El año cuya información se reporta se guarda en
// la hoja «Config» (clave reportYear). En la hoja «Variables» (etiqueta, texto
// de ayuda, opciones, pestaña y reglas de visibilidad) se pueden escribir estos
// marcadores, que el aplicativo reemplaza al mostrar el formulario:
//
//   {AÑO}     año que se reporta                    (ej.: reportYear)
//   {AÑO+1}   año siguiente (año en que se recoge)  (ej.: reportYear + 1)
//   {AÑO-1}   año anterior                          (ej.: reportYear - 1)
//   También se aceptan {ANIO}, {ANIO+1}, {ANIO-1} y cualquier desplazamiento
//   ({AÑO+2}, {AÑO-3}, …). El nombre del aplicativo es «SyE MIMP {AÑO+1}».
//
// Menú «Aplicativo SyE» del Excel:
//   • Verificar y actualizar configuración: deja el Excel coherente con la hoja
//     Variables (columnas, vistas por política, carpetas de archivos). No borra
//     respuestas. Usarlo después de agregar o quitar preguntas.
//   • Preparar nuevo periodo…: respalda las respuestas en una hoja oculta,
//     vacía el formulario de todos los indicadores (vuelven a «borrador»),
//     cambia el año y ejecuta la verificación. Conserva indicadores,
//     responsables y usuarios.
//   • Cargar datos precargados…: escribe, por ID de indicador, los datos que
//     prepara la OMEP (Meta, Tiene compromisos, Compromisos, Situacion ficha…)
//     desde una hoja de este Excel (por defecto «_Precarga») o desde otra hoja
//     de cálculo de Google (pegando su enlace). Fila 1: «ID» y los nombres de
//     los campos; solo se aceptan campos de solo lectura de la base, y las
//     celdas vacías no cambian el valor actual.
//
// Para un año nuevo: copiar el Excel (la copia incluye este código), moverlo a
// la carpeta del nuevo recojo, abrirlo, usar «Preparar nuevo periodo…» y
// publicar la copia como aplicación web (Extensiones ▸ Apps Script ▸
// Implementar ▸ Nueva implementación).
// =============================================

const PERIODO = {
  claveAnio: 'reportYear',
  claveLimpiar: 'periodResetFields',
  baseDatos: 'BD Indicadores',          // base con flujo de aprobación
  campoPolitica: 'Politica',            // columna que define la vista por política
  prefijoVista: 'BD ',                  // vista de cada política: «BD <Política>»
  carpetaArchivos: 'Archivos subidos a traves del formulario',
  carpetaReportes: 'Reportes de seguimiento',
  prefijoRespaldo: '_Respaldo ',
  hojaPrecarga: '_Precarga',            // hoja por defecto de «Cargar datos precargados…»
  estadoInicial: 'draft',
  columnaCreado: 'Created',
  estados: { approved: 'Finalizado', submitted: 'En Proceso', otro: 'Pendiente' }
};

const MARCADOR_ANIO_ = /\{\s*A(?:Ñ|N|NI)O\s*(?:([+-])\s*(\d+))?\s*\}/gi;

// ---------------------------------------------------------------------------
// Marcadores de año
// ---------------------------------------------------------------------------

/** Año que se reporta (número) según Config ▸ reportYear, o null si falta. */
function anioReporte_() {
  try {
    const y = parseInt(String(getSystemConfigRaw()[PERIODO.claveAnio] || '').trim(), 10);
    return isNaN(y) ? null : y;
  } catch (e) {
    return null;
  }
}

/** Reemplaza {AÑO}, {AÑO+1}, {AÑO-1}… por el año correspondiente. */
function resolverPeriodo_(texto, anio) {
  if (texto === null || texto === undefined || texto === '') return texto;
  const s = String(texto);
  if (s.indexOf('{') === -1) return texto;
  const y = (anio === undefined) ? anioReporte_() : anio;
  if (!y) return texto;
  return s.replace(MARCADOR_ANIO_, function (_, signo, n) {
    const d = n ? parseInt(n, 10) * (signo === '-' ? -1 : 1) : 0;
    return String(y + d);
  });
}

// ---------------------------------------------------------------------------
// Menú del Excel
// ---------------------------------------------------------------------------

function agregarMenuPeriodo_(ui) {
  ui.createMenu('Aplicativo SyE')
    .addItem('Verificar y actualizar configuración', 'menuVerificarConfiguracion')
    .addItem('Preparar nuevo periodo…', 'menuPrepararNuevoPeriodo')
    .addSeparator()
    .addItem('Cargar datos precargados…', 'menuCargarPrecarga')
    .addToUi();
}

function menuCargarPrecarga() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Cargar datos precargados',
    'Escriba el nombre de una hoja de este Excel (deje vacío para usar «' + PERIODO.hojaPrecarga + '») ' +
    'o pegue el enlace de otra hoja de cálculo de Google.\n\n' +
    'Formato: fila 1 con «ID» en la primera columna y, en las siguientes, el nombre exacto ' +
    'de cada campo de «' + PERIODO.baseDatos + '» (p. ej. Meta, Tiene compromisos, Compromisos, ' +
    'Situacion ficha). Solo se cargan campos de solo lectura; las celdas vacías no cambian nada. ' +
    'Antes de escribir se muestra un resumen para confirmar.',
    ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  let plan;
  try {
    plan = planPrecarga_(r.getResponseText());
  } catch (e) {
    ui.alert('Cargar datos precargados', e.message, ui.ButtonSet.OK);
    return;
  }
  const res = plan.resumen.slice();
  if (!plan.cambios) {
    res.push('', 'No hay valores nuevos que escribir.');
    ui.alert('Cargar datos precargados', res.join('\n'), ui.ButtonSet.OK);
    return;
  }
  res.push('', '¿Escribir ' + plan.cambios + ' valores en «' + PERIODO.baseDatos + '»?');
  if (ui.alert('Cargar datos precargados', res.join('\n'), ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const log = aplicarPrecarga_(plan);
  ui.alert('Cargar datos precargados', log.join('\n'), ui.ButtonSet.OK);
}

function menuVerificarConfiguracion() {
  const ui = SpreadsheetApp.getUi();
  const log = [];
  let anio = anioReporte_();
  if (!anio) {
    anio = pedirAnio_(ui, 'Año que se reporta',
      'Este Excel todavía no tiene registrado el año cuya información se reporta.\n' +
      'Escriba ese año (4 dígitos). Los años que aparezcan en las preguntas se\n' +
      'convertirán en marcadores {AÑO} para que el formulario se actualice solo.');
    if (!anio) return;
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      guardarConfig_(getSpreadsheet(), PERIODO.claveAnio, anio, log);
      convertirAniosEnMarcadores_(getSpreadsheet(), anio, log);
    } finally {
      lock.releaseLock();
    }
  }
  log.push.apply(log, verificarConfiguracion());
  ui.alert('Aplicativo SyE — verificación', log.join('\n'), ui.ButtonSet.OK);
}

function menuPrepararNuevoPeriodo() {
  const ui = SpreadsheetApp.getUi();
  const actual = anioReporte_();
  const anio = pedirAnio_(ui, 'Preparar nuevo periodo',
    'Año cuya información se va a reportar' + (actual ? ' (periodo actual: ' + actual + ')' : '') + '.\n' +
    'Ejemplo: si el recojo se hará el próximo año sobre lo ocurrido este año, escriba el año actual.');
  if (!anio) return;
  if (anio === actual) {
    ui.alert('Preparar nuevo periodo',
      'El Excel ya está configurado para ' + anio + '. No se borrará nada; solo se ejecutará la verificación.',
      ui.ButtonSet.OK);
    ui.alert('Aplicativo SyE — verificación', verificarConfiguracion().join('\n'), ui.ButtonSet.OK);
    return;
  }
  const ok = ui.alert('Confirmar nuevo periodo',
    'Se hará lo siguiente:\n\n' +
    '1. Copiar las respuestas actuales' + (actual ? ' (' + actual + ')' : '') + ' a una hoja oculta de respaldo.\n' +
    '2. Vaciar las respuestas de todos los indicadores y dejarlos en «borrador».\n' +
    '3. Cambiar el año que se reporta a ' + anio + '.\n' +
    '4. Revisar columnas, vistas por política y carpetas de archivos.\n\n' +
    'Se conservan los indicadores, sus responsables y los usuarios. ¿Continuar?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const log = prepararNuevoPeriodo_(anio);
  log.push('', 'Si este Excel es una copia nueva, publique la aplicación web:',
    'Extensiones ▸ Apps Script ▸ Implementar ▸ Nueva implementación ▸ Aplicación web.');
  ui.alert('Aplicativo SyE — nuevo periodo ' + anio, log.join('\n'), ui.ButtonSet.OK);
}

function pedirAnio_(ui, titulo, mensaje) {
  while (true) {
    const r = ui.prompt(titulo, mensaje, ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return null;
    const t = r.getResponseText().trim();
    if (/^\d{4}$/.test(t)) return parseInt(t, 10);
    ui.alert(titulo, 'Escriba el año con 4 dígitos.', ui.ButtonSet.OK);
  }
}

// ---------------------------------------------------------------------------
// Operaciones (también se pueden ejecutar desde el editor de Apps Script)
// ---------------------------------------------------------------------------

/**
 * Deja el Excel coherente con la hoja Variables. No borra respuestas.
 * Puede ejecutarse cuantas veces se quiera.
 */
function verificarConfiguracion() {
  const log = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet();
    recordarExcel_(ss);
    if (!anioReporte_()) {
      throw new Error('Falta el año que se reporta. Abra el Excel y use el menú ' +
        '«Aplicativo SyE ▸ Verificar y actualizar configuración».');
    }
    asegurarClavesConfig_(ss, log);
    limpiarExcel_(ss, log);
    const bd = hojaBase_(ss);
    sincronizarColumnas_(ss, bd, log);
    const carpetas = sincronizarCarpetas_(ss, log);
    replicarVariablesEnVistas_(ss, bd, log);
    reconstruirVistas_(ss, bd, log);
    if (carpetas) guardarConfig_(ss, 'assetsFolderId', carpetas.archivos.getId(), null);
    SpreadsheetApp.flush();
    try { cacheInvalidateAll(); } catch (e) { /* sin caché */ }
    try { bumpDataVersion(); } catch (e) { /* opcional */ }
    log.push('Periodo configurado: información ' + anioReporte_() + '.');
  } finally {
    lock.releaseLock();
  }
  Logger.log(log.join('\n'));
  return log;
}

/**
 * Tras agregar, cambiar o quitar una pregunta desde el aplicativo: columna en
 * la base, mismas preguntas en las vistas y vistas al día.
 */
function aplicarCambioDePreguntas_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet();
    const bd = hojaBase_(ss);
    const log = [];
    const columnas = encabezados_(bd).length;
    cacheInvalidateAll();
    sincronizarColumnas_(ss, bd, log);
    replicarVariablesEnVistas_(ss, bd, log);
    if (encabezados_(bd).length !== columnas) reconstruirVistas_(ss, bd, log);
    cacheInvalidateAll();
    bumpDataVersion();
    return log;
  } finally {
    lock.releaseLock();
  }
}

/** Respaldo + reinicio de respuestas + cambio de año + verificación. */
function prepararNuevoPeriodo_(anio) {
  const log = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet();
    recordarExcel_(ss);
    asegurarClavesConfig_(ss, log);
    const bd = hojaBase_(ss);
    const anterior = anioReporte_();

    // 1. Respaldo (solo valores) en hoja oculta
    let nombre = PERIODO.prefijoRespaldo + (anterior || 'periodo anterior') + ' - ' + bd.getName();
    if (ss.getSheetByName(nombre)) {
      nombre += ' (' + Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd HH.mm') + ')';
    }
    const copia = bd.copyTo(ss).setName(nombre);
    const rg = copia.getDataRange();
    rg.setValues(rg.getValues());
    if (copia.getFilter()) copia.getFilter().remove();
    copia.hideSheet();
    log.push('Respaldo de respuestas: hoja oculta «' + nombre + '».');

    // 2. Respuestas en blanco y registros en borrador
    limpiarRespuestas_(ss, bd, log);

    // 3. Año nuevo
    guardarConfig_(ss, PERIODO.claveAnio, anio, log);
    try { cacheInvalidateAll(); } catch (e) { /* sin caché */ }
  } finally {
    lock.releaseLock();
  }
  // 4. Verificación (columnas, carpetas, vistas)
  log.push.apply(log, verificarConfiguracion());
  return log;
}

/**
 * Carga datos precargados por ID (equivale al menú, sin confirmación).
 * @param {string} origen nombre de hoja de este Excel, enlace o ID de otra
 *   hoja de cálculo; vacío = «_Precarga».
 */
function cargarPrecarga(origen) {
  const plan = planPrecarga_(origen);
  const log = plan.resumen.slice();
  if (plan.cambios) {
    log.push('');
    log.push.apply(log, aplicarPrecarga_(plan));
  }
  Logger.log(log.join('\n'));
  return log;
}

/** Lee la hoja de precarga y calcula qué celdas cambian (no escribe nada). */
function planPrecarga_(origen) {
  const ss = getSpreadsheet();
  const fuente = hojaPrecarga_(ss, origen);
  const bd = hojaBase_(ss);
  const datos = fuente.getDataRange().getValues();
  const nombre = fuente.getParent().getId() === ss.getId()
    ? '«' + fuente.getName() + '»'
    : '«' + fuente.getParent().getName() + ' ▸ ' + fuente.getName() + '»';
  if (datos.length < 2) throw new Error('La hoja ' + nombre + ' no tiene filas de datos.');
  const enc = datos[0].map(function (h) { return String(h).trim(); });
  if (enc[0].toUpperCase() !== 'ID') {
    throw new Error('La primera columna de ' + nombre + ' debe llamarse «ID» (ID del indicador).');
  }

  const H = encabezados_(bd);
  const vars = {};
  variablesDetalle_(ss, bd.getName()).forEach(function (v) { vars[v.field] = v; });
  const cols = [], ignoradas = [];
  enc.forEach(function (f, k) {
    if (k === 0 || !f) return;
    const v = vars[f], i = H.indexOf(f);
    if (!v || i === -1) { ignoradas.push(f + ' (no es un campo de «' + bd.getName() + '»)'); return; }
    if (!v.readonly || v.formula) { ignoradas.push(f + ' (lo responde la entidad o se calcula)'); return; }
    cols.push({ field: f, src: k, dst: i, tipo: v.type, opciones: v.opciones });
  });
  if (!cols.length) {
    throw new Error('Ninguna columna de ' + nombre + ' se puede cargar.' +
      (ignoradas.length ? '\nIgnoradas: ' + ignoradas.join('; ') + '.' : ''));
  }

  const n = filasConId_(bd);
  const fila = {};
  (n ? bd.getRange(2, 1, n, 1).getValues() : []).forEach(function (r, j) {
    const id = String(r[0]).trim();
    if (id) fila[id] = j;
  });
  const actual = {};
  cols.forEach(function (c) { actual[c.field] = n ? bd.getRange(2, c.dst + 1, n, 1).getValues() : []; });

  const escrituras = [], desconocidos = [], invalidos = [], repetidos = [], vistos = {}, porCampo = {};
  let filas = 0;
  datos.slice(1).forEach(function (r) {
    const id = String(r[0]).trim();
    if (!id) return;
    if (!(id in fila)) { desconocidos.push(id); return; }
    if (vistos[id]) repetidos.push(id);
    vistos[id] = true;
    filas++;
    cols.forEach(function (c) {
      let val = r[c.src];
      if (val === '' || val === null || val === undefined) return;
      if (typeof val === 'string') {
        val = val.replace(/\r\n?/g, '\n').trim();
        if (!val) return;
      }
      if (c.tipo === 'number' && typeof val === 'string') {
        const num = Number(val.replace(',', '.'));
        if (isNaN(num)) { invalidos.push(id + ' ▸ ' + c.field + ': «' + val + '» no es un número'); return; }
        val = num;
      }
      if (c.tipo === 'dropdown' && c.opciones.length && c.opciones.indexOf(String(val)) === -1) {
        invalidos.push(id + ' ▸ ' + c.field + ': «' + val + '» (opciones: ' + c.opciones.join(', ') + ')');
        return;
      }
      if (mismoValor_(actual[c.field][fila[id]][0], val)) return;
      escrituras.push({ id: id, field: c.field, dst: c.dst, valor: val });
      porCampo[c.field] = (porCampo[c.field] || 0) + 1;
    });
  });

  const lista = function (xs) { return xs.slice(0, 10).join(', ') + (xs.length > 10 ? ' … (' + xs.length + ' en total)' : ''); };
  const resumen = ['Origen: ' + nombre + '.',
    'Indicadores encontrados en «' + bd.getName() + '»: ' + filas + '.',
    'Valores nuevos por campo: ' + cols.map(function (c) { return c.field + ' ' + (porCampo[c.field] || 0); }).join(' · ') + '.'];
  if (ignoradas.length) resumen.push('Columnas ignoradas: ' + ignoradas.join('; ') + '.');
  if (desconocidos.length) resumen.push('IDs que no existen en la base (ignorados): ' + lista(desconocidos) + '.');
  if (repetidos.length) resumen.push('IDs repetidos (vale la última fila): ' + lista(repetidos) + '.');
  if (invalidos.length) resumen.push('Valores no válidos (no se cargan): ' + lista(invalidos) + '.');
  return { bd: bd, cols: cols, escrituras: escrituras, cambios: escrituras.length, resumen: resumen };
}

/** Escribe en la base las celdas calculadas por planPrecarga_. */
function aplicarPrecarga_(plan) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  const porCampo = {};
  try {
    const bd = plan.bd;
    const n = filasConId_(bd);
    const fila = {};
    bd.getRange(2, 1, n, 1).getValues().forEach(function (r, j) {
      const id = String(r[0]).trim();
      if (id) fila[id] = j;
    });
    plan.cols.forEach(function (c) {
      const mias = plan.escrituras.filter(function (w) { return w.field === c.field && w.id in fila; });
      if (!mias.length) return;
      const rg = bd.getRange(2, c.dst + 1, n, 1);
      const conFormulas = rg.getFormulas().some(function (r) { return r[0]; });
      if (conFormulas) {
        // No se pisan fórmulas de otras filas: celda por celda
        mias.forEach(function (w) { bd.getRange(fila[w.id] + 2, c.dst + 1).setValue(w.valor); });
      } else {
        const vals = rg.getValues();
        mias.forEach(function (w) { vals[fila[w.id]][0] = w.valor; });
        rg.setValues(vals);
      }
      porCampo[c.field] = mias.length;
    });
    SpreadsheetApp.flush();
    try { cacheInvalidateAll(); } catch (e) { /* sin caché */ }
    try { bumpDataVersion(); } catch (e) { /* opcional */ }
  } finally {
    lock.releaseLock();
  }
  const total = Object.keys(porCampo).reduce(function (s, k) { return s + porCampo[k]; }, 0);
  return ['Valores escritos: ' + total + ' (' + Object.keys(porCampo).map(function (k) {
    return k + ' ' + porCampo[k];
  }).join(' · ') + ').', 'Las vistas por política se actualizan solas.'];
}

/** Hoja de origen: nombre en este Excel, enlace/ID de otra hoja de cálculo o «_Precarga». */
function hojaPrecarga_(ss, origen) {
  const t = String(origen || '').trim();
  if (!t) {
    const sh = ss.getSheetByName(PERIODO.hojaPrecarga);
    if (!sh) throw new Error('No existe la hoja «' + PERIODO.hojaPrecarga + '» en este Excel. Créela o indique otra hoja o un enlace.');
    return sh;
  }
  let otro = null;
  if (/^https?:\/\//i.test(t)) otro = SpreadsheetApp.openByUrl(t);
  else if (/^[\w-]{30,}$/.test(t) && !ss.getSheetByName(t)) otro = SpreadsheetApp.openById(t);
  if (!otro) {
    const sh = ss.getSheetByName(t);
    if (!sh) throw new Error('No existe la hoja «' + t + '» en este Excel.');
    return sh;
  }
  const gid = (t.match(/[#&?]gid=(\d+)/) || [])[1];
  if (gid) {
    const porGid = otro.getSheets().filter(function (s) { return String(s.getSheetId()) === gid; })[0];
    if (porGid) return porGid;
  }
  return otro.getSheetByName(PERIODO.hojaPrecarga) || otro.getSheets()[0];
}

function mismoValor_(a, b) {
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
  return String(a).replace(/\r\n?/g, '\n').trim() === String(b).trim();
}

// ---------------------------------------------------------------------------
// Pasos
// ---------------------------------------------------------------------------

/** Guarda el ID del Excel para la aplicación web (útil en copias). */
function recordarExcel_(ss) {
  try {
    PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  } catch (e) { /* sin permisos en triggers simples: se reintenta luego */ }
}

function hojaBase_(ss) {
  const bd = ss.getSheetByName(PERIODO.baseDatos);
  if (!bd) throw new Error('No existe la hoja «' + PERIODO.baseDatos + '».');
  if (encabezados_(bd).indexOf(WORKFLOW_STATUS_COLUMN) === -1) {
    throw new Error('La hoja «' + PERIODO.baseDatos + '» no tiene la columna «' + WORKFLOW_STATUS_COLUMN + '».');
  }
  return bd;
}

/** Vacía las respuestas del periodo y deja cada indicador en borrador. */
function limpiarRespuestas_(ss, bd, log) {
  const H = encabezados_(bd);
  const n = filasConId_(bd);
  if (!n) { log.push('No hay indicadores registrados.'); return; }
  const vars = variablesDe_(ss, bd.getName());
  const limpiar = [];
  const add = function (f) { if (f && limpiar.indexOf(f) === -1) limpiar.push(f); };
  // Respuestas de las entidades (campos editables) y campos calculados
  vars.forEach(function (v) { if (!v.readonly || v.formula) add(v.field); });
  // Datos precargados que cambian cada año (Config ▸ periodResetFields)
  String(getSystemConfigRaw()[PERIODO.claveLimpiar] || '').split(',')
    .map(function (s) { return s.trim(); }).forEach(add);
  add(PERIODO.columnaCreado);
  add(WORKFLOW_NOTES_COLUMN);

  const hechos = [];
  limpiar.forEach(function (f) {
    const i = H.indexOf(f);
    if (i === -1) return;
    const rg = bd.getRange(2, i + 1, n, 1);
    const fx = rg.getFormulas();
    if (fx.some(function (r) { return r[0]; })) {
      rg.setFormulas(fx);            // se conservan las fórmulas de la hoja, se borran los valores
    } else {
      rg.clearContent();
    }
    hechos.push(f);
  });
  bd.getRange(2, H.indexOf(WORKFLOW_STATUS_COLUMN) + 1, n, 1)
    .setValues(Array.from({ length: n }, function () { return [PERIODO.estadoInicial]; }));
  log.push(n + ' indicadores en «borrador». Campos vaciados: ' + hechos.join(', ') + '.');
}

/**
 * Cada pregunta de Variables tiene su columna en la base y las columnas de
 * control (Record Status, Review Notes) quedan al final. El formulario muestra
 * los campos en el orden de las columnas: una pregunta nueva se inserta justo
 * después de la columna de la pregunta que la precede en Variables.
 */
function sincronizarColumnas_(ss, bd, log) {
  let H = encabezados_(bd);
  const campos = variablesDe_(ss, bd.getName()).map(function (v) { return v.field; });
  const faltan = campos.filter(function (f) { return H.indexOf(f) === -1; });
  faltan.forEach(function (f) {
    H = encabezados_(bd);
    const st = H.indexOf(WORKFLOW_STATUS_COLUMN);
    let previa = -1;
    for (let k = campos.indexOf(f) - 1; k >= 0 && previa === -1; k--) previa = H.indexOf(campos[k]);
    const col = (previa === -1 || previa > st) ? st + 1 : previa + 2;     // n.° de columna (desde 1)
    bd.insertColumnsBefore(col, 1);
    bd.getRange(1, col).setValue(f);
  });
  if (faltan.length) log.push('Columnas agregadas en «' + bd.getName() + '»: ' + faltan.join(', ') + '.');
  [WORKFLOW_STATUS_COLUMN, WORKFLOW_NOTES_COLUMN].forEach(function (c) {
    H = encabezados_(bd);
    const i = H.indexOf(c);
    if (i === -1 || i === H.length - 1) return;
    const posteriores = H.slice(i + 1).filter(function (h) {
      return h && h !== WORKFLOW_STATUS_COLUMN && h !== WORKFLOW_NOTES_COLUMN;
    });
    if (!posteriores.length) return;
    if (bd.getMaxColumns() < H.length + 1) bd.insertColumnAfter(bd.getMaxColumns());
    bd.moveColumns(bd.getRange(1, i + 1, bd.getMaxRows(), 1), H.length + 1);
    log.push('Columna «' + c + '» movida al final de «' + bd.getName() + '».');
  });
}

/**
 * Carpetas de archivos junto al Excel. Cada campo de archivo de Variables
 * apunta a una subcarpeta de «Archivos subidos a traves del formulario» de la
 * carpeta del Excel (en una copia, se crean las carpetas del nuevo año).
 */
function sincronizarCarpetas_(ss, log) {
  const padres = DriveApp.getFileById(ss.getId()).getParents();
  if (!padres.hasNext()) { log.push('El Excel no está en una carpeta: no se revisaron carpetas.'); return null; }
  const carpeta = padres.next();
  const archivos = carpetaHija_(carpeta, PERIODO.carpetaArchivos, log);
  carpetaHija_(carpeta, PERIODO.carpetaReportes, log);

  const vs = ss.getSheetByName('Variables');
  if (vs && vs.getLastRow() > 1) {
    const rg = vs.getRange(2, 9, vs.getLastRow() - 1, 1);     // columna «Drive URL»
    const campos = vs.getRange(2, 2, vs.getLastRow() - 1, 1).getValues();
    const urls = rg.getValues();
    const cache = {};
    let cambios = 0;
    urls.forEach(function (r, i) {
      const url = String(r[0] || '').trim();
      if (!url) return;
      if (cache[url]) { if (cache[url] !== url) { r[0] = cache[url]; cambios++; } return; }
      let nombre = '';
      let dentro = false;
      try {
        const f = resolveDriveFolderFromUrl(url);
        if (f) {
          nombre = f.getName();
          const ps = f.getParents();
          while (ps.hasNext()) if (ps.next().getId() === archivos.getId()) dentro = true;
        }
      } catch (e) { /* carpeta sin acceso: se crea una nueva */ }
      if (dentro) { cache[url] = url; return; }
      const nueva = carpetaHija_(archivos, nombre || String(campos[i][0]), log).getUrl();
      cache[url] = nueva;
      r[0] = nueva;
      cambios++;
    });
    if (cambios) {
      rg.setValues(urls);
      log.push('Carpetas de carga actualizadas en Variables: ' + cambios + ' filas.');
    }
  }
  return { carpeta: carpeta, archivos: archivos };
}

/** Las vistas por política muestran las mismas preguntas que la base. */
function replicarVariablesEnVistas_(ss, bd, log) {
  const vs = ss.getSheetByName('Variables');
  if (!vs || vs.getLastRow() < 2) return;
  const W = VARIABLES_COLUMN_COUNT;
  const filas = vs.getRange(2, 1, vs.getLastRow() - 1, W).getValues()
    .filter(function (r) { return String(r[0]).trim() || String(r[1]).trim(); });
  const vistas = vistasPorPolitica_(ss, bd).map(function (v) { return v.hoja.getName(); });
  if (!vistas.length) return;
  const base = filas.filter(function (r) { return String(r[0]).trim() === bd.getName(); });
  const otras = filas.filter(function (r) { return vistas.indexOf(String(r[0]).trim()) === -1; });
  const nuevas = [];
  vistas.forEach(function (v) {
    base.forEach(function (r) { const c = r.slice(); c[0] = v; nuevas.push(c); });
  });
  const todas = otras.concat(nuevas);
  vs.getRange(2, 1, vs.getMaxRows() - 1, W).clearContent();
  if (vs.getMaxRows() < todas.length + 1) vs.insertRowsAfter(vs.getMaxRows(), todas.length + 1 - vs.getMaxRows());
  if (todas.length) vs.getRange(2, 1, todas.length, W).setValues(todas);
  log.push('Variables: ' + base.length + ' preguntas replicadas en ' + vistas.length + ' vistas (' + vistas.join(', ') + ').');
}

/**
 * Reconstruye cada vista «BD <Política>»: lista de indicadores de esa política
 * (tomada de la base), su estado y sus respuestas (XLOOKUP a la base).
 */
function reconstruirVistas_(ss, bd, log) {
  const H = encabezados_(bd);
  const st = H.indexOf(WORKFLOW_STATUS_COLUMN) + 1;          // n.° de columna de Record Status
  // Las columnas de control quedan al final (sincronizarColumnas_): la última
  // pregunta es la columna anterior a la primera de ellas.
  const ultima = Math.min.apply(null, [WORKFLOW_STATUS_COLUMN, WORKFLOW_NOTES_COLUMN]
    .map(function (c) { return H.indexOf(c) + 1; }).filter(function (i) { return i > 0; })) - 1;
  const encab = ['ID', 'Estado'].concat(H.slice(1, ultima));
  const q = "'" + bd.getName().replace(/'/g, "''") + "'!";
  const L = letraColumna_;
  const E = PERIODO.estados;
  const sinVista = [];
  vistasPorPolitica_(ss, bd, sinVista).forEach(function (v) {
    const sh = v.hoja;
    const ids = v.ids;
    if (sh.getMaxColumns() < encab.length) sh.insertColumnsAfter(sh.getMaxColumns(), encab.length - sh.getMaxColumns());
    if (sh.getMaxRows() < ids.length + 1) sh.insertRowsAfter(sh.getMaxRows(), ids.length + 1 - sh.getMaxRows());
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearContent();
    sh.getRange(1, 1, 1, encab.length).setValues([encab]);
    if (ids.length) {
      sh.getRange(2, 1, ids.length, 1).setValues(ids.map(function (x) { return [x]; }));
      const fb = [], fc = [];
      for (let r = 2; r < ids.length + 2; r++) {
        fb.push(['=IFERROR(SWITCH(XLOOKUP($A' + r + ',' + q + '$A:$A,' + q + '$' + L(st) + ':$' + L(st) + ',""),"approved","' +
          E.approved + '","submitted","' + E.submitted + '","' + E.otro + '"),"' + E.otro + '")']);
        fc.push(['=XLOOKUP($A' + r + ',' + q + '$A:$A,' + q + '$B:$' + L(ultima) + ',"")']);
      }
      sh.getRange(2, 2, ids.length, 1).setFormulas(fb);
      sh.getRange(2, 3, ids.length, 1).setFormulas(fc);
    }
    log.push('Vista «' + sh.getName() + '»: ' + ids.length + ' indicadores.');
  });
  if (sinVista.length) {
    log.push('Políticas sin hoja de vista (crear «' + PERIODO.prefijoVista + '<política>» si se necesita): ' + sinVista.join(', ') + '.');
  }
}

/** [{hoja, ids}] para cada política de la base que tiene hoja «BD <Política>». */
function vistasPorPolitica_(ss, bd, sinVista) {
  const H = encabezados_(bd);
  const ip = H.indexOf(PERIODO.campoPolitica);
  const n = filasConId_(bd);
  if (ip === -1 || !n) return [];
  const datos = bd.getRange(2, 1, n, H.length).getValues();
  const orden = [], porPol = {};
  datos.forEach(function (r) {
    const id = String(r[0]).trim(), p = String(r[ip]).trim();
    if (!id || !p) return;
    if (!porPol[p]) { porPol[p] = []; orden.push(p); }
    porPol[p].push(id);
  });
  const out = [];
  orden.forEach(function (p) {
    const sh = ss.getSheetByName(PERIODO.prefijoVista + p);
    if (sh && sh.getName() !== bd.getName()) out.push({ hoja: sh, ids: porPol[p] });
    else if (sinVista) sinVista.push(p);
  });
  return out;
}

/**
 * Una sola vez (cuando el Excel aún no tiene reportYear): convierte los años
 * escritos en Variables en marcadores {AÑO}.
 * No toca números de documentos (p. ej. «076-AAAA-PCM»).
 */
function convertirAniosEnMarcadores_(ss, anio, log) {
  const pares = [[anio + 1, '{AÑO+1}'], [anio - 1, '{AÑO-1}'], [anio, '{AÑO}']];
  const conv = function (s) {
    let t = String(s);
    pares.forEach(function (p) {
      t = t.replace(new RegExp('(^|[^\\d-])' + p[0] + '(?![\\d-])', 'g'), '$1' + p[1]);
    });
    return t;
  };
  const vs = ss.getSheetByName('Variables');
  let n = 0;
  if (vs && vs.getLastRow() > 1) {
    const rg = vs.getRange(2, 1, vs.getLastRow() - 1, VARIABLES_COLUMN_COUNT);
    const data = rg.getValues();
    // Placeholder (4), Dropdown Options (5), Visibility Rules (12), Label (13), NavTab (15)
    [3, 4, 11, 12, 14].forEach(function (c) {
      data.forEach(function (r) {
        if (typeof r[c] !== 'string' || !r[c]) return;
        const t = conv(r[c]);
        if (t !== r[c]) { r[c] = t; n++; }
      });
    });
    if (n) rg.setValues(data);
  }
  try { cacheInvalidateAll(); } catch (e) { /* sin caché */ }
  log.push('Años convertidos en marcadores {AÑO}: ' + n + ' textos.');
}

// ---------------------------------------------------------------------------
// Utilidades
// ---------------------------------------------------------------------------

/**
 * Quita lo que el aplicativo ya no usa: hojas de configuración de versiones
 * anteriores, claves de Config sin uso, preguntas de bases inexistentes,
 * filtros en las hojas de respaldo y disparadores huérfanos.
 */
function limpiarExcel_(ss, log) {
  const hojas = ['Theme', 'Workflows', 'Databases', '_CustomSections', '_KnownSheets', '_Counters']
    .filter(function (n) { return ss.getSheetByName(n); });
  hojas.forEach(function (n) { ss.deleteSheet(ss.getSheetByName(n)); });
  if (hojas.length) log.push('Hojas sin uso eliminadas: ' + hojas.join(', ') + '.');

  const cs = ss.getSheetByName('Config');
  if (cs) {
    let n = 0;
    for (let r = cs.getLastRow(); r >= 2; r--) {
      const clave = String(cs.getRange(r, 1).getValue()).trim();
      if (!CONFIG_DEFAULTS.hasOwnProperty(clave)) { cs.deleteRow(r); n++; }
      else if (cs.getRange(r, 3).getValue() !== CONFIG_DESCRIPTIONS[clave]) cs.getRange(r, 3).setValue(CONFIG_DESCRIPTIONS[clave]);
    }
    if (n) log.push('Config: ' + n + ' claves sin uso eliminadas.');
  }

  const vs = ss.getSheetByName('Variables');
  if (vs && vs.getLastRow() > 1) {
    const bases = vs.getRange(2, 1, vs.getLastRow() - 1, 1).getValues();
    const sinBase = {};
    for (let r = bases.length - 1; r >= 0; r--) {
      const b = String(bases[r][0]).trim();
      if (b && !ss.getSheetByName(b)) { vs.deleteRow(r + 2); sinBase[b] = true; }
    }
    if (Object.keys(sinBase).length) log.push('Variables: preguntas de bases inexistentes eliminadas (' + Object.keys(sinBase).join(', ') + ').');
  }

  ss.getSheets().forEach(function (h) {
    if (h.getName().indexOf(PERIODO.prefijoRespaldo) === 0 && h.getFilter()) {
      h.getFilter().remove();
      log.push('Filtro quitado de «' + h.getName() + '».');
    }
  });

  try {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (typeof globalThis[t.getHandlerFunction()] !== 'function') {
        ScriptApp.deleteTrigger(t);
        log.push('Disparador sin uso eliminado: ' + t.getHandlerFunction() + '.');
      }
    });
  } catch (e) { /* sin permiso para disparadores */ }
}

function asegurarClavesConfig_(ss, log) {
  const cs = ss.getSheetByName('Config') || initializeConfigSheet();
  const keys = cs.getLastRow() > 1
    ? cs.getRange(2, 1, cs.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); })
    : [];
  [PERIODO.claveAnio, PERIODO.claveLimpiar].forEach(function (k) {
    if (keys.indexOf(k) !== -1) return;
    cs.appendRow([k, CONFIG_DEFAULTS[k], CONFIG_DESCRIPTIONS[k] || '']);
    if (log) log.push('Config: se agregó la clave «' + k + '».');
  });
}

function guardarConfig_(ss, clave, valor, log) {
  const cs = ss.getSheetByName('Config') || initializeConfigSheet();
  const keys = cs.getLastRow() > 1
    ? cs.getRange(2, 1, cs.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); })
    : [];
  const i = keys.indexOf(clave);
  if (i === -1) cs.appendRow([clave, valor, CONFIG_DESCRIPTIONS[clave] || '']);
  else cs.getRange(i + 2, 2).setValue(valor);
  try { cacheInvalidate(CACHE_KEYS.SYSTEM_CONFIG); } catch (e) { /* sin caché */ }
  if (log) log.push('Config: ' + clave + ' = ' + valor + '.');
}

/** [{field, readonly, formula}] de la hoja Variables para una base. */
function variablesDe_(ss, base) {
  const vs = ss.getSheetByName('Variables');
  if (!vs || vs.getLastRow() < 2) return [];
  return vs.getRange(2, 1, vs.getLastRow() - 1, VARIABLES_COLUMN_COUNT).getValues()
    .filter(function (r) { return String(r[0]).trim() === base && String(r[1]).trim(); })
    .map(function (r) {
      return {
        field: String(r[1]).trim(),
        readonly: r[13] === true || String(r[13]).toUpperCase() === 'TRUE',
        formula: String(r[10] || '').trim() !== ''
      };
    });
}

/** Como variablesDe_, con tipo y opciones (marcadores de año resueltos). */
function variablesDetalle_(ss, base) {
  const vs = ss.getSheetByName('Variables');
  if (!vs || vs.getLastRow() < 2) return [];
  const y = anioReporte_();
  return vs.getRange(2, 1, vs.getLastRow() - 1, VARIABLES_COLUMN_COUNT).getValues()
    .filter(function (r) { return String(r[0]).trim() === base && String(r[1]).trim(); })
    .map(function (r) {
      return {
        field: String(r[1]).trim(),
        type: String(r[2]).trim().toLowerCase(),
        opciones: String(resolverPeriodo_(r[4], y) || '').split(',')
          .map(function (s) { return s.trim(); }).filter(String),
        readonly: r[13] === true || String(r[13]).toUpperCase() === 'TRUE',
        formula: String(r[10] || '').trim() !== ''
      };
    });
}

function encabezados_(sh) {
  const n = sh.getLastColumn();
  return n ? sh.getRange(1, 1, 1, n).getValues()[0].map(function (h) { return String(h).trim(); }) : [];
}

/** N.° de filas desde la 2 hasta el último ID no vacío. */
function filasConId_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  let n = ids.length;
  while (n > 0 && !String(ids[n - 1][0]).trim()) n--;
  return n;
}

function carpetaHija_(padre, nombre, log) {
  const it = padre.getFoldersByName(nombre);
  if (it.hasNext()) return it.next();
  if (log) log.push('Carpeta creada: «' + nombre + '».');
  return padre.createFolder(nombre);
}

function letraColumna_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

