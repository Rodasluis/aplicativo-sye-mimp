// Aplicativo SyE MIMP — Autor: Luis Ángel Rodas Palomino. © 2026. Todos los derechos reservados (ver LICENSE en el repositorio del autor).
// =============================================================================
// Aplicativo SyE MIMP — servidor (Apps Script vinculado al Excel del recojo)
// =============================================================================
// Hojas del Excel:
//   • BD Indicadores: un registro por indicador. La entidad responsable lo llena
//     y lo envía; la OMEP lo aprueba u observa (con el motivo).
//     Estados: draft (borrador) → submitted (enviado) → approved (aprobado)
//              o rejected (observado: la entidad corrige y reenvía).
//   • BD PNMNNA, BD PNMPAM, BD PNMDD: vistas de consulta por política
//     (fórmulas XLOOKUP que arma el menú «Aplicativo SyE»; ver Periodo.js).
//   • Variables: preguntas del formulario.  • Users: usuarios.
//   Políticas con seguimiento: PNMDD, PNMNNA y PNMPAM.
//   • Config: año que se reporta, campos que se vacían cada periodo y carpeta
//     de archivos subidos.
// Roles (columna Role de Users):
//   • user: responsable de indicador (entidad); ve y llena solo sus registros.
//   • subadmin: órgano conductor; consulta las vistas que tiene asignadas.
//   • admin: OMEP; revisa los registros y administra preguntas y usuarios.
// =============================================================================

const BD_PRINCIPAL = 'BD Indicadores';
const ZONA = 'America/Lima';
const WORKFLOW_STATUS_COLUMN = 'Record Status';
const WORKFLOW_NOTES_COLUMN = 'Review Notes';
const VARIABLES_COLUMNS = [
  'Database',
  'Field Name',
  'Type',
  'Placeholder',
  'Dropdown Options',
  'Required',
  'Filter',
  'Chart',
  'Drive URL',
  'Parent Field',
  'Formula',
  'Visibility Rules',
  'Label',
  'Readonly',
  'NavTab',
  'Show in Table',
  'Icon',
];
const VARIABLES_COLUMN_COUNT = VARIABLES_COLUMNS.length;
const USUARIOS_COLUMNAS = ['Username', 'Password', 'Full Name', 'Email', 'Role', 'Permissions', 'Allowed Databases', 'Tab View'];
const CONFIG_DEFAULTS = { reportYear: '', periodResetFields: 'Meta, Tiene compromisos, Compromisos, Situacion ficha', assetsFolderId: '' };
const CONFIG_DESCRIPTIONS = {
  reportYear:
    'Año cuya información se reporta. Reemplaza {AÑO}, {AÑO+1} y {AÑO-1} en Variables. Se cambia con el menú «Aplicativo SyE ▸ Preparar nuevo periodo…»',
  periodResetFields:
    'Campos precargados (separados por coma) que se vacían al preparar un nuevo periodo, además de las respuestas de las entidades',
  assetsFolderId: 'Carpeta de Drive de los archivos subidos (la actualiza «Verificar y actualizar configuración»)',
};
const CACHE_KEYS = { SYSTEM_CONFIG: 'config_v2', ALL_SETTINGS: 'variables_v2' };
const VERSION_DATOS = 'version_datos';
const SESION_SEG = 6 * 3600;

// ---------------------------------------------------------------------------
// Aplicación web y menú del Excel
// ---------------------------------------------------------------------------

function doGet() {
  const plantilla = HtmlService.createTemplateFromFile('Index');
  const anio = anioReporte_();
  const nombre = 'SyE MIMP' + (anio ? ' ' + (anio + 1) : '');
  plantilla.initialConfig = JSON.stringify({ appName: nombre, reportYear: anio || '' });
  return plantilla.evaluate().setTitle(nombre).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(archivo) {
  return HtmlService.createHtmlOutputFromFile(archivo).getContent();
}

function onOpen(e) {
  agregarMenuPeriodo_(SpreadsheetApp.getUi());
  if (e && e.source) recordarExcel_(e.source);
}

// ---------------------------------------------------------------------------
// Utilidades
// ---------------------------------------------------------------------------

/** Ejecuta una función de la API y convierte cualquier error en respuesta. */
function api_(fn) {
  try {
    return fn();
  } catch (e) {
    return { success: false, error: String((e && e.message) || e) };
  }
}

/** Igual que api_, con el bloqueo del script (cambios de estado). */
function conBloqueo_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { success: false, error: 'El servidor está ocupado; intente de nuevo en un momento.' };
  try {
    return api_(fn);
  } finally {
    lock.releaseLock();
  }
}

const lista_ = (s) =>
  String(s || '')
    .split(',')
    .map((x) => x.trim())
    .filter(Boolean);
const clave_ = (encabezado) => String(encabezado).replace(/\s+/g, '_').toLowerCase();
const error_ = (mensaje) => ({ success: false, error: mensaje });

function cacheGet(clave) {
  try {
    const v = CacheService.getScriptCache().get(clave);
    return v ? JSON.parse(v) : null;
  } catch (e) {
    return null;
  }
}

function cachePut(clave, valor, segundos) {
  try {
    const s = JSON.stringify(valor);
    if (s.length < 99000) CacheService.getScriptCache().put(clave, s, segundos || 300);
  } catch (e) {
    /* sin caché */
  }
}

function cacheInvalidate(clave) {
  try {
    CacheService.getScriptCache().remove(clave);
  } catch (e) {
    /* sin caché */
  }
}

function cacheInvalidateAll() {
  Object.keys(CACHE_KEYS).forEach((k) => cacheInvalidate(CACHE_KEYS[k]));
}

/** Marca de cambio de datos: el navegador recarga la tabla cuando cambia. */
function bumpDataVersion() {
  try {
    CacheService.getScriptCache().put(VERSION_DATOS, String(Date.now()), SESION_SEG);
  } catch (e) {
    /* sin caché */
  }
}

function getDataVersion(token) {
  if (!validateSession(token).valid) return { success: false, sessionExpired: true };
  const cache = CacheService.getScriptCache();
  let v = cache.get(VERSION_DATOS);
  if (!v) {
    v = String(Date.now());
    cache.put(VERSION_DATOS, v, SESION_SEG);
  }
  return { success: true, version: v };
}

// ---------------------------------------------------------------------------
// Config
// ---------------------------------------------------------------------------

function initializeConfigSheet() {
  const ss = getSpreadsheet();
  let hoja = ss.getSheetByName('Config');
  if (!hoja) {
    hoja = ss.insertSheet('Config');
    const filas = [['Key', 'Value', 'Description']].concat(
      Object.keys(CONFIG_DEFAULTS).map((k) => [k, CONFIG_DEFAULTS[k], CONFIG_DESCRIPTIONS[k]]),
    );
    hoja.getRange(1, 1, filas.length, 3).setValues(filas);
    hoja.hideSheet();
  }
  return hoja;
}

function getSystemConfigRaw() {
  const enCache = cacheGet(CACHE_KEYS.SYSTEM_CONFIG);
  if (enCache) return enCache;
  const config = Object.assign({}, CONFIG_DEFAULTS);
  const hoja = initializeConfigSheet();
  if (hoja.getLastRow() > 1) {
    hoja
      .getRange(2, 1, hoja.getLastRow() - 1, 2)
      .getValues()
      .forEach(([k, v]) => {
        if (CONFIG_DEFAULTS.hasOwnProperty(k) && v !== '' && v !== null) config[k] = String(v);
      });
  }
  cachePut(CACHE_KEYS.SYSTEM_CONFIG, config, 60);
  return config;
}

// ---------------------------------------------------------------------------
// Usuarios y sesiones
// ---------------------------------------------------------------------------

function hojaUsuarios_() {
  const ss = getSpreadsheet();
  let hoja = ss.getSheetByName('Users');
  if (!hoja) {
    hoja = ss.insertSheet('Users');
    hoja.getRange(1, 1, 1, USUARIOS_COLUMNAS.length).setValues([USUARIOS_COLUMNAS]);
  }
  return hoja;
}

function filasUsuarios_() {
  const hoja = hojaUsuarios_();
  const n = hoja.getLastRow() - 1;
  return n > 0 ? hoja.getRange(2, 1, n, USUARIOS_COLUMNAS.length).getValues() : [];
}

/** N.° de fila (desde 0, sin encabezado) de un usuario, o -1. */
function buscarUsuario_(filas, usuario) {
  const u = String(usuario || '')
    .trim()
    .toLowerCase();
  return filas.findIndex((r) => String(r[0]).trim().toLowerCase() === u);
}

function buildUserObject(fila) {
  const role = String(fila[4] || 'user');
  const p = lista_(fila[5]).map((x) => x.toLowerCase());
  const tiene = (op) => role === 'admin' || p.indexOf(op) !== -1;
  const permissions = { create: tiene('create'), read: tiene('read'), update: tiene('update'), delete: tiene('delete') };
  return {
    username: String(fila[0]),
    fullName: String(fila[2] || fila[0]),
    email: String(fila[3] || ''),
    role: role,
    permissions: permissions,
    readOnly: role !== 'admin' && !permissions.create && !permissions.update && !permissions.delete,
    allowedSheets: lista_(fila[6]),
    tabView: role === 'admin' ? ['Charts'] : lista_(fila[7]),
  };
}

function authenticateUser(usuario, clave) {
  try {
    const u = String(usuario || '')
      .trim()
      .toLowerCase();
    const filas = filasUsuarios_();
    const i = filas.findIndex(
      (r) => (String(r[0]).toLowerCase() === u || (r[3] && String(r[3]).toLowerCase() === u)) && verifyPassword(clave, r[1]),
    );
    if (i === -1) return { success: false, message: 'Usuario o contraseña incorrectos.' };
    if (!isPasswordHashed(filas[i][1]))
      hojaUsuarios_()
        .getRange(i + 2, 2)
        .setValue(createHashedPassword(clave));
    // Una sola sesión activa por usuario
    const cache = CacheService.getScriptCache();
    const nombre = String(filas[i][0]);
    const token = Utilities.getUuid() + '-' + Date.now();
    const anterior = cache.get('user_session_' + nombre.toLowerCase());
    if (anterior) cache.remove('session_' + anterior);
    cache.put('session_' + token, nombre, SESION_SEG);
    cache.put('user_session_' + nombre.toLowerCase(), token, SESION_SEG);
    return { success: true, sessionToken: token, user: buildUserObject(filas[i]) };
  } catch (e) {
    return { success: false, message: 'Error al ingresar: ' + e };
  }
}

function validateSession(token) {
  try {
    if (!token) return { valid: false, message: 'No ha iniciado sesión.' };
    const cache = CacheService.getScriptCache();
    const usuario = cache.get('session_' + token);
    if (!usuario) return { valid: false, message: 'La sesión expiró. Ingrese de nuevo.' };
    const filas = filasUsuarios_();
    const i = buscarUsuario_(filas, usuario);
    if (i === -1) {
      cache.remove('session_' + token);
      return { valid: false, message: 'El usuario ya no existe.' };
    }
    return { valid: true, user: buildUserObject(filas[i]) };
  } catch (e) {
    return { valid: false, message: 'Error al validar la sesión: ' + e };
  }
}

function destroySession(token) {
  const cache = CacheService.getScriptCache();
  const usuario = token && cache.get('session_' + token);
  if (usuario) cache.remove('user_session_' + usuario.toLowerCase());
  if (token) cache.remove('session_' + token);
  return { success: true };
}

/**
 * Comprueba la sesión y el permiso. op: 'admin' (solo OMEP), 'read', 'create',
 * 'update' o 'delete' sobre la hoja indicada. Devuelve {user} o {error}.
 */
function autorizar_(token, hoja, op) {
  const s = validateSession(token);
  if (!s.valid) return { error: s.message, sessionExpired: true };
  const u = s.user;
  if (op === 'admin') return u.role === 'admin' ? { user: u } : { error: 'Solo la OMEP (administrador) puede realizar esta acción.' };
  if (hoja && u.role !== 'admin' && u.allowedSheets.map((x) => x.toLowerCase()).indexOf(String(hoja).toLowerCase()) === -1) {
    return { error: 'No tiene acceso a «' + hoja + '». Solicítelo a la OMEP.' };
  }
  if (op && op !== 'read') {
    if (hoja !== BD_PRINCIPAL) return { error: 'Las vistas por política son de solo consulta.' };
    if (u.role === 'subadmin' || !u.permissions[op]) return { error: 'No tiene permiso para esta acción.' };
  }
  return { user: u };
}

const denegado_ = (a) => ({ success: false, error: a.error, sessionExpired: !!a.sessionExpired });

function getAllUsers(token) {
  return api_(() => {
    const a = autorizar_(token, null, 'admin');
    if (a.error) return denegado_(a);
    const data = filasUsuarios_()
      .filter((r) => r[0])
      .map((r) => ({
        username: String(r[0]),
        fullName: r[2] || '',
        email: r[3] || '',
        role: r[4] || 'user',
        permissions: r[5] || '',
        allowedSheets: r[6] || '',
        tabView: r[7] || '',
      }));
    return { success: true, data: data };
  });
}

function createUser(d, token) {
  return api_(() => {
    const a = autorizar_(token, null, 'admin');
    if (a.error) return denegado_(a);
    const usuario = String(d.username || '').trim();
    if (!/^[A-Za-z0-9._-]+$/.test(usuario)) return error_('El usuario solo puede tener letras, números, puntos, guiones y guiones bajos.');
    if (!d.password) return error_('Escriba una contraseña para el usuario nuevo.');
    if (buscarUsuario_(filasUsuarios_(), usuario) !== -1) return error_('Ya existe el usuario «' + usuario + '».');
    hojaUsuarios_().appendRow([
      usuario,
      createHashedPassword(d.password),
      d.fullName || '',
      d.email || '',
      d.role || 'user',
      d.permissions || '',
      d.allowedSheets || '',
      d.tabView || '',
    ]);
    return { success: true, message: 'Usuario creado.' };
  });
}

function updateUser(usuario, d, token) {
  return api_(() => {
    const a = autorizar_(token, null, 'admin');
    if (a.error) return denegado_(a);
    const filas = filasUsuarios_();
    const i = buscarUsuario_(filas, usuario);
    if (i === -1) return error_('No existe el usuario «' + usuario + '».');
    if (filas[i][4] === 'admin' && d.role && d.role !== 'admin' && filas.filter((r) => r[4] === 'admin').length <= 1) {
      return error_('Es el único administrador: asigne antes el rol de administrador a otro usuario.');
    }
    const fila = filas[i].slice();
    if (d.password) fila[1] = createHashedPassword(d.password);
    [
      [2, 'fullName'],
      [3, 'email'],
      [4, 'role'],
      [5, 'permissions'],
      [6, 'allowedSheets'],
      [7, 'tabView'],
    ].forEach(([j, k]) => {
      if (d[k] !== undefined) fila[j] = d[k];
    });
    hojaUsuarios_()
      .getRange(i + 2, 1, 1, fila.length)
      .setValues([fila]);
    return { success: true, message: 'Usuario actualizado.' };
  });
}

function deleteUser(usuario, token) {
  return api_(() => {
    const a = autorizar_(token, null, 'admin');
    if (a.error) return denegado_(a);
    const filas = filasUsuarios_();
    const i = buscarUsuario_(filas, usuario);
    if (i === -1) return error_('No existe el usuario «' + usuario + '».');
    if (filas[i][4] === 'admin' && filas.filter((r) => r[4] === 'admin').length <= 1)
      return error_('No se puede eliminar al único administrador.');
    hojaUsuarios_().deleteRow(i + 2);
    return { success: true, message: 'Usuario eliminado.' };
  });
}

function changeUserPassword(usuario, actual, nueva, token) {
  try {
    const s = validateSession(token);
    if (!s.valid) return { success: false, message: s.message, sessionExpired: true };
    if (s.user.role !== 'admin' && s.user.username.toLowerCase() !== String(usuario).toLowerCase()) {
      return { success: false, message: 'Solo puede cambiar su propia contraseña.' };
    }
    if (!usuario || !actual || !nueva) return { success: false, message: 'Complete todos los campos.' };
    if (!validatePasswordPolicy(nueva)) {
      return { success: false, message: 'La contraseña nueva debe tener al menos 6 caracteres, una mayúscula, un número y un símbolo.' };
    }
    const filas = filasUsuarios_();
    const i = buscarUsuario_(filas, usuario);
    if (i === -1) return { success: false, message: 'No existe el usuario.' };
    if (!verifyPassword(actual, filas[i][1])) return { success: false, message: 'La contraseña actual no es correcta.' };
    if (verifyPassword(nueva, filas[i][1])) return { success: false, message: 'La contraseña nueva debe ser distinta de la actual.' };
    hojaUsuarios_()
      .getRange(i + 2, 2)
      .setValue(createHashedPassword(nueva));
    return { success: true, message: 'Contraseña actualizada.' };
  } catch (e) {
    return { success: false, message: 'Error al cambiar la contraseña: ' + e };
  }
}

// ---------------------------------------------------------------------------
// Bases de datos y registros
// ---------------------------------------------------------------------------

/** BD Indicadores (con flujo de revisión) y las vistas por política. */
function getAllSheets(token) {
  return api_(() => {
    const a = autorizar_(token);
    if (a.error) return denegado_(a);
    const permitidas = a.user.allowedSheets.map((x) => x.toLowerCase());
    const nombres = getSpreadsheet()
      .getSheets()
      .map((h) => h.getName())
      .filter((n) => /^BD /.test(n) && (a.user.role === 'admin' || permitidas.indexOf(n.toLowerCase()) !== -1))
      .sort((x, y) => (y === BD_PRINCIPAL) - (x === BD_PRINCIPAL));
    return { success: true, sheets: nombres.map((n) => ({ name: n, displayName: n.slice(3) })) };
  });
}

function getWorkflowType(hoja) {
  return hoja === BD_PRINCIPAL ? 'approval' : 'standard';
}

function hoja_(nombre) {
  const h = getSpreadsheet().getSheetByName(nombre);
  if (!h) throw new Error('No existe la hoja «' + nombre + '».');
  return h;
}

/** Contenido de una base: encabezados, filas y posición de las columnas de control. */
function leer_(nombre) {
  const sh = hoja_(nombre);
  const nc = sh.getLastColumn();
  const nf = sh.getLastRow() - 1;
  const enc = nc ? sh.getRange(1, 1, 1, nc).getValues()[0].map(String) : [];
  const col = (n) => enc.findIndex((h) => h.trim().toLowerCase() === n);
  return {
    sh: sh,
    enc: enc,
    nc: nc,
    filas: nf > 0 && nc ? sh.getRange(2, 1, nf, nc).getValues() : [],
    iId: col('id'),
    iUser: col('user'),
    iEstado: col('record status'),
    iNotas: col('review notes'),
    iCreado: col('created'),
  };
}

function registro_(enc, fila) {
  const r = {};
  enc.forEach((h, i) => {
    r[clave_(h)] = fila[i] instanceof Date ? fila[i].toISOString() : fila[i];
  });
  return r;
}

const esDueno_ = (valor, u) => {
  const v = String(valor || '').trim();
  return !!v && (v === u.username || v === u.email);
};

/** Ubica un registro por ID y verifica que el usuario pueda tocarlo. */
function ubicar_(t, id, u) {
  const i = t.filas.findIndex((r) => String(r[t.iId]) === String(id));
  if (i === -1) throw new Error('No se encontró el registro ' + id + '.');
  if (u.role !== 'admin' && !esDueno_(t.filas[i][t.iUser], u)) throw new Error('Solo puede modificar los registros de su entidad.');
  return i;
}

const estado_ = (t, fila) =>
  String(fila[t.iEstado] || '')
    .trim()
    .toLowerCase() || 'draft';

/** Fecha y usuario para las columnas Modified/Updated. */
function formatAuditTimestamp(fecha, usuario) {
  return Utilities.formatDate(fecha, ZONA, 'MM/dd/yyyy hh:mm:ss a') + ' — ' + (usuario || 'Desconocido');
}

/** Historial de la columna Created: «Evento: fecha — usuario (detalle) | …». */
function appendAuditEntry(previo, evento, fecha, usuario, detalle) {
  let e = evento + ': ' + Utilities.formatDate(fecha, ZONA, 'MM/dd/yyyy hh:mm a') + ' — ' + (usuario || 'Desconocido');
  if (detalle && String(detalle).trim()) e += ' (' + String(detalle).trim() + ')';
  return previo ? String(previo) + ' | ' + e : e;
}

/** Fila con los cambios del formulario (respeta ID, control, solo lectura y fórmulas). */
function aplicarCambios_(t, fila, datos, ajustes, u) {
  const ahora = new Date();
  const nueva = t.enc.map((h, i) => {
    const bajo = h.trim().toLowerCase();
    const k = clave_(h);
    if (['id', 'created', 'record status', 'review notes'].indexOf(bajo) !== -1) return fila[i];
    if (bajo === 'modified' || bajo === 'updated') return formatAuditTimestamp(ahora, u.username);
    if (bajo === 'user') return u.role === 'admin' && datos[k] !== undefined ? datos[k] : fila[i];
    if (ajustes[bajo] && ajustes[bajo].readonly) return fila[i];
    return datos[k] !== undefined ? datos[k] : fila[i];
  });
  applyFormulasToRow(nueva, t.enc, ajustes);
  return nueva;
}

function escribir_(t, i, fila) {
  t.sh.getRange(i + 2, 1, 1, t.nc).setValues([fila]);
  bumpDataVersion();
  return registro_(t.enc, fila);
}

function getSheetConfig(hoja, token) {
  return api_(() => {
    const a = autorizar_(token, hoja, 'read');
    if (a.error) return denegado_(a);
    const t = leer_(hoja);
    const ajustes = getFieldSettings(hoja);
    const flujo = getWorkflowType(hoja);
    const columns = t.enc
      .map((n) => n.trim())
      .filter((n) => n && n.toLowerCase() !== 'id')
      .map((n) => {
        const bajo = n.toLowerCase();
        const s = ajustes[bajo] || {};
        const tipo = s.type || (/created|modified|updated/.test(bajo) ? 'date' : bajo === 'review notes' ? 'textarea' : 'text');
        return {
          name: n,
          field: clave_(n),
          type: tipo,
          inputType: tipo,
          placeholder: s.placeholder || '',
          dropdownOptions: s.dropdownOptions || null,
          required: !!s.required,
          editable: !/created|modified|updated/.test(bajo) && ['user', 'record status', 'review notes'].indexOf(bajo) === -1,
          filter: !!s.filter,
          chart: s.chart || '',
          driveUrl: s.driveUrl || '',
          formula: s.formula || '',
          visibilityRules: s.visibilityRules || [],
          label: s.label || '',
          readonly: !!s.readonly,
          navTab: s.navTab || '',
          showInTable: s.showInTable !== false,
          icon: s.icon || '',
        };
      });
    // Registros sin estado = borrador
    if (flujo === 'approval' && t.iEstado !== -1 && t.filas.length) {
      const rg = t.sh.getRange(2, t.iEstado + 1, t.filas.length, 1);
      const v = rg.getValues();
      if (v.some((r) => !String(r[0]).trim())) rg.setValues(v.map((r) => [String(r[0]).trim() || 'draft']));
    }
    return { success: true, sheetName: hoja, columns: columns, workflowType: flujo };
  });
}

function getAllContacts(hoja, _usuario, token) {
  return api_(() => {
    const a = autorizar_(token, hoja, 'read');
    if (a.error) return denegado_(a);
    const t = leer_(hoja);
    const filas = a.user.role === 'user' ? t.filas.filter((r) => esDueno_(r[t.iUser], a.user)) : t.filas;
    return { success: true, data: filas.map((r) => registro_(t.enc, r)) };
  });
}

function createContact(datos, hoja, _usuario, token) {
  return conBloqueo_(() => {
    const a = autorizar_(token, hoja, 'create');
    if (a.error) return denegado_(a);
    const u = a.user;
    const t = leer_(hoja);
    if (datos.id && t.filas.some((r) => String(r[t.iId]).trim() === String(datos.id).trim())) {
      return { success: false, duplicate: true, message: 'Ya existe un registro con el ID «' + datos.id + '».' };
    }
    const numeros = t.filas.map((r) => parseInt(r[t.iId], 10)).filter((n) => n > 0);
    const id = datos.id || (numeros.length ? Math.max.apply(null, numeros) + 1 : 1);
    const ajustes = getFieldSettings(hoja);
    const ahora = new Date();
    const fila = t.enc.map((h) => {
      const bajo = h.trim().toLowerCase();
      const k = clave_(h);
      if (bajo === 'id') return id;
      if (bajo === 'record status') return 'draft';
      if (bajo === 'review notes') return '';
      if (bajo === 'created') return appendAuditEntry('', 'Created', ahora, u.username);
      if (bajo === 'modified' || bajo === 'updated') return formatAuditTimestamp(ahora, u.username);
      if (bajo === 'user') return u.role === 'admin' && datos.user ? datos.user : u.username;
      if (ajustes[bajo] && ajustes[bajo].readonly) return '';
      return datos[k] !== undefined ? datos[k] : '';
    });
    applyFormulasToRow(fila, t.enc, ajustes);
    t.sh.appendRow(fila);
    bumpDataVersion();
    return { success: true, data: registro_(t.enc, fila), message: 'Registro creado.' };
  });
}

function updateContact(id, datos, hoja, token) {
  return conBloqueo_(() => {
    const a = autorizar_(token, hoja, 'update');
    if (a.error) return denegado_(a);
    const t = leer_(hoja);
    const i = ubicar_(t, id, a.user);
    const estado = estado_(t, t.filas[i]);
    if (estado === 'submitted' || estado === 'approved') {
      return error_('El registro está ' + (estado === 'submitted' ? 'enviado a revisión' : 'aprobado') + ' y no se puede editar.');
    }
    const fila = aplicarCambios_(t, t.filas[i], datos, getFieldSettings(hoja), a.user);
    return { success: true, data: escribir_(t, i, fila), message: 'Registro actualizado.' };
  });
}

function deleteContact(id, hoja, token) {
  return conBloqueo_(() => {
    const a = autorizar_(token, hoja, 'delete');
    if (a.error) return denegado_(a);
    const t = leer_(hoja);
    const i = ubicar_(t, id, a.user);
    if (a.user.role !== 'admin' && ['submitted', 'approved'].indexOf(estado_(t, t.filas[i])) !== -1) {
      return error_('No se puede eliminar un registro enviado o aprobado.');
    }
    t.sh.deleteRow(i + 2);
    bumpDataVersion();
    return { success: true, message: 'Registro eliminado.' };
  });
}

// ---------------------------------------------------------------------------
// Revisión de BD Indicadores
// ---------------------------------------------------------------------------

/**
 * Cambia el estado de un registro de BD Indicadores.
 * c: {op: permiso, desde: estados de origen, a: estado nuevo, evento, detalle,
 *     notas: texto de Review Notes, datos: cambios del formulario a guardar}.
 */
function transicion_(token, hoja, id, c) {
  return conBloqueo_(() => {
    if (hoja !== BD_PRINCIPAL) return error_('Solo los registros de «' + BD_PRINCIPAL + '» se envían a revisión.');
    const a = autorizar_(token, hoja, c.op);
    if (a.error) return denegado_(a);
    const u = a.user;
    const t = leer_(hoja);
    const i = ubicar_(t, id, u);
    const estado = estado_(t, t.filas[i]);
    if (c.desde.indexOf(estado) === -1) return error_('No se puede realizar esta acción con el registro en estado «' + estado + '».');
    if (c.revision && esDueno_(t.filas[i][t.iUser], u)) return error_('No puede revisar un registro propio.');
    const fila = c.datos ? aplicarCambios_(t, t.filas[i], c.datos, getFieldSettings(hoja), u) : t.filas[i].slice();
    fila[t.iEstado] = c.a;
    if (t.iNotas !== -1) fila[t.iNotas] = c.notas || '';
    if (t.iCreado !== -1) fila[t.iCreado] = appendAuditEntry(t.filas[i][t.iCreado], c.evento, new Date(), u.username, c.detalle);
    return { success: true, data: escribir_(t, i, fila), message: c.mensaje };
  });
}

/** La entidad envía su registro (con los cambios del formulario) a la OMEP. */
function submitRecord(id, hoja, datos, token) {
  return transicion_(token, hoja, id, {
    op: 'update',
    desde: ['draft', 'rejected'],
    a: 'submitted',
    evento: 'Submitted',
    datos: datos,
    mensaje: 'Registro enviado para revisión.',
  });
}

function approveRecord(id, hoja, token) {
  return transicion_(token, hoja, id, {
    op: 'admin',
    revision: true,
    desde: ['submitted'],
    a: 'approved',
    evento: 'Approved',
    mensaje: 'Registro aprobado.',
  });
}

/** La OMEP observa el registro: vuelve a la entidad con el motivo. */
function rejectRecord(id, motivo, hoja, token) {
  const m = String(motivo || '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '')
    .trim()
    .substring(0, 500);
  if (m.length < 5) return error_('Escriba el motivo de la observación (al menos 5 caracteres).');
  return transicion_(token, hoja, id, {
    op: 'admin',
    revision: true,
    desde: ['submitted'],
    a: 'rejected',
    evento: 'Rejected',
    detalle: m,
    notas: m,
    mensaje: 'Registro observado.',
  });
}

/** La OMEP guarda y aprueba directamente un registro en borrador u observado. */
function approveOwnRecord(id, hoja, datos, token) {
  return transicion_(token, hoja, id, {
    op: 'admin',
    desde: ['draft', 'rejected'],
    a: 'approved',
    evento: 'Approved',
    detalle: 'aprobado por la OMEP',
    datos: datos,
    mensaje: 'Registro aprobado.',
  });
}

/** La OMEP reabre un registro aprobado (vuelve a borrador). */
function reopenRecord(id, hoja, token) {
  return transicion_(token, hoja, id, { op: 'admin', desde: ['approved'], a: 'draft', evento: 'Reopened', mensaje: 'Registro reabierto.' });
}

// ---------------------------------------------------------------------------
// Preguntas del formulario (hoja Variables)
// ---------------------------------------------------------------------------

function hojaVariables_() {
  const ss = getSpreadsheet();
  let hoja = ss.getSheetByName('Variables');
  if (!hoja) {
    hoja = ss.insertSheet('Variables');
    hoja.getRange(1, 1, 1, VARIABLES_COLUMN_COUNT).setValues([VARIABLES_COLUMNS]);
    hoja.hideSheet();
  }
  return hoja;
}

/** Filas de Variables tal como están en la hoja (con marcadores {AÑO}). */
function filasVariables_() {
  const enCache = cacheGet(CACHE_KEYS.ALL_SETTINGS);
  if (enCache) return enCache;
  const hoja = hojaVariables_();
  const n = hoja.getLastRow() - 1;
  const filas =
    n > 0
      ? hoja
          .getRange(2, 1, n, VARIABLES_COLUMN_COUNT)
          .getValues()
          .filter((r) => r[1])
      : [];
  cachePut(CACHE_KEYS.ALL_SETTINGS, filas, 300);
  return filas;
}

const si_ = (v) => v === true || v === 'TRUE';

/** Preguntas de una base para el formulario, por nombre de campo en minúsculas. */
function getFieldSettings(hoja) {
  const anio = anioReporte_();
  const P = (v) => resolverPeriodo_(v, anio);
  const ajustes = {};
  filasVariables_().forEach((r) => {
    if (String(r[0]).trim().toLowerCase() !== String(hoja).trim().toLowerCase()) return;
    const opciones = P(r[4]);
    let reglas = [];
    try {
      const x = JSON.parse(String(P(r[11]) || '[]'));
      if (Array.isArray(x))
        reglas = x
          .filter((y) => y && typeof y === 'object')
          .map((y) => ({
            operator: String(y.operator || '=='),
            value: y.value !== undefined ? y.value : '',
            show: Array.isArray(y.show) ? y.show.map(String) : [],
          }));
    } catch (e) {
      /* reglas inválidas: sin reglas */
    }
    ajustes[String(r[1]).trim().toLowerCase()] = {
      name: r[1],
      type: r[2] || 'text',
      placeholder: P(r[3]) || '',
      dropdownOptions: opciones
        ? String(opciones)
            .split(',')
            .map((o) => o.trim())
        : null,
      required: si_(r[5]),
      filter: si_(r[6]),
      chart: r[7] || '',
      driveUrl: String(r[8] || '').trim(),
      formula: String(r[10] || '').trim(),
      visibilityRules: reglas,
      label: String(P(r[12]) || ''),
      readonly: si_(r[13]),
      navTab: String(P(r[14]) || '').trim(),
      showInTable: !(r[15] === false || r[15] === 'FALSE'),
      icon: String(r[16] || '').trim(),
    };
  });
  return ajustes;
}

function getAllSettings(_hoja, token) {
  return api_(() => {
    const a = autorizar_(token, null, 'admin');
    if (a.error) return denegado_(a);
    const data = filasVariables_().map((r) => ({
      database: r[0] || '',
      fieldName: r[1] || '',
      type: r[2] || 'text',
      placeholder: r[3] || '',
      dropdownOptions: r[4] || '',
      required: si_(r[5]),
      filter: si_(r[6]),
      chart: r[7] || '',
      driveUrl: r[8] || '',
      formula: r[10] || '',
      visibilityRules: r[11] || '',
      label: r[12] || '',
      readonly: si_(r[13]),
      navTab: String(r[14] || ''),
      showInTable: !(r[15] === false || r[15] === 'FALSE'),
      icon: String(r[16] || '').trim(),
    }));
    return { success: true, data: data };
  });
}

/** Fila de Variables de una pregunta de BD Indicadores (-1 si no existe). */
function buscarPregunta_(hoja, campo) {
  const n = hoja.getLastRow() - 1;
  if (n < 1) return -1;
  const c = String(campo).trim().toLowerCase();
  return hoja
    .getRange(2, 1, n, 2)
    .getValues()
    .findIndex((r) => String(r[0]).trim() === BD_PRINCIPAL && String(r[1]).trim().toLowerCase() === c);
}

/**
 * Crea o modifica una pregunta de BD Indicadores. Las vistas por política
 * reciben la misma pregunta y, si es nueva, se agrega su columna.
 */
function createOrUpdateSetting(d, token) {
  return api_(() => {
    const a = autorizar_(token, null, 'admin');
    if (a.error) return denegado_(a);
    const campo = String(d.fieldName || '').trim();
    if (!campo) return error_('Escriba el nombre del campo.');
    if (String(d.database || '').trim() !== BD_PRINCIPAL) {
      return error_('Las preguntas se editan en «' + BD_PRINCIPAL + '»; las vistas por política las copian automáticamente.');
    }
    if (d.formula && String(d.formula).trim()) {
      if (d.type === 'number') {
        const v = validateFormulaSyntax(d.formula);
        if (!v.valid) return error_('Fórmula inválida: ' + v.error);
        if (extractFormulaFieldRefs(d.formula).some((r) => r.toLowerCase() === campo.toLowerCase()))
          return error_('La fórmula no puede usar su propio campo.');
      } else if (d.type === 'dropdown') {
        try {
          const reglas = JSON.parse(d.formula);
          if (!Array.isArray(reglas)) throw new Error('debe ser una lista');
          if (reglas.some((r) => r && r.field && r.field.toLowerCase().trim() === campo.toLowerCase()))
            return error_('La fórmula no puede usar su propio campo.');
        } catch (e) {
          return error_('Fórmula de lista inválida: ' + e.message);
        }
      }
    }
    if (d.visibilityRules && String(d.visibilityRules).trim()) {
      try {
        if (!Array.isArray(JSON.parse(d.visibilityRules))) throw new Error('debe ser una lista');
      } catch (e) {
        return error_('Reglas de visibilidad inválidas: ' + e.message);
      }
    }
    const hoja = hojaVariables_();
    const i = buscarPregunta_(hoja, campo);
    const fila = [
      BD_PRINCIPAL,
      campo,
      d.type || 'text',
      d.placeholder || '',
      d.dropdownOptions || '',
      d.required ? 'TRUE' : 'FALSE',
      d.filter ? 'TRUE' : 'FALSE',
      d.chart || '',
      d.driveUrl || '',
      '',
      d.formula || '',
      d.visibilityRules || '',
      d.label || '',
      d.readonly ? 'TRUE' : 'FALSE',
      String(d.navTab || '').trim(),
      d.showInTable === false || d.showInTable === 'FALSE' ? 'FALSE' : 'TRUE',
      String(d.icon || '').trim(),
    ];
    if (i === -1) hoja.appendRow(fila);
    else hoja.getRange(i + 2, 1, 1, VARIABLES_COLUMN_COUNT).setValues([fila]);
    aplicarCambioDePreguntas_();
    return { success: true, message: i === -1 ? 'Pregunta agregada.' : 'Pregunta actualizada.' };
  });
}

/** Quita la pregunta del formulario (la columna y sus respuestas quedan en el Excel). */
function deleteSetting(base, campo, token) {
  return api_(() => {
    const a = autorizar_(token, null, 'admin');
    if (a.error) return denegado_(a);
    if (String(base).trim() !== BD_PRINCIPAL) return error_('Las preguntas se editan en «' + BD_PRINCIPAL + '».');
    const hoja = hojaVariables_();
    const i = buscarPregunta_(hoja, campo);
    if (i === -1) return error_('No existe la pregunta «' + campo + '».');
    hoja.deleteRow(i + 2);
    aplicarCambioDePreguntas_();
    return { success: true, message: 'Pregunta eliminada.' };
  });
}

// ---------------------------------------------------------------------------
// Archivos subidos (evidencias, reportes)
// ---------------------------------------------------------------------------

const TIPOS_ARCHIVO = {
  jpg: 'image',
  jpeg: 'image',
  png: 'image',
  gif: 'image',
  bmp: 'image',
  webp: 'image',
  svg: 'image',
  pdf: 'pdf',
  doc: 'word',
  docx: 'word',
  xls: 'excel',
  xlsx: 'excel',
  csv: 'excel',
  ppt: 'powerpoint',
  pptx: 'powerpoint',
  txt: 'file',
};

/**
 * Guarda un archivo en la carpeta de la pregunta (Drive URL de Variables) o,
 * si no tiene, en la carpeta de archivos del Excel (Config ▸ assetsFolderId).
 * El archivo queda visible para quien tenga el enlace.
 */
function uploadImage(base64, nombre, mime, token, carpetaUrl) {
  return api_(() => {
    const a = autorizar_(token);
    if (a.error) return denegado_(a);
    const ext = String(nombre || '')
      .split('.')
      .pop()
      .toLowerCase();
    if (!base64 || !TIPOS_ARCHIVO[ext] || !mime) return error_('Tipo de archivo no permitido (.' + ext + ').');
    const datos = Utilities.base64Decode(String(base64).split(',').pop());
    if (datos.length > 10 * 1024 * 1024) return error_('El archivo supera los 10 MB.');
    const carpeta =
      carpetaUrl && String(carpetaUrl).trim()
        ? resolveDriveFolderFromUrl(carpetaUrl)
        : resolveDriveFolderFromUrl(getSystemConfigRaw().assetsFolderId);
    if (!carpeta)
      return error_('No se encontró la carpeta de archivos. Pida a la OMEP usar «Aplicativo SyE ▸ Verificar y actualizar configuración».');
    const limpio = String(nombre)
      .replace(/[\/\\:*?"<>|\x00-\x1f]/g, '_')
      .substring(0, 200);
    const archivo = carpeta.createFile(Utilities.newBlob(datos, mime, limpio));
    archivo.setName(Date.now() + '_' + limpio);
    try {
      archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {
      /* política del dominio: el archivo queda privado */
    }
    const vista = 'https://drive.google.com/file/d/' + archivo.getId() + '/view';
    return {
      success: true,
      fileId: archivo.getId(),
      viewUrl: vista,
      driveUrl: vista,
      fileName: archivo.getName(),
      fileType: TIPOS_ARCHIVO[ext],
      mimeType: mime,
    };
  });
}

/** Carpeta de Drive a partir de su enlace o ID (null si no hay acceso). */
function resolveDriveFolderFromUrl(url) {
  const s = String(url || '').trim();
  const m = s.match(/\/folders\/([\w-]+)/) || s.match(/[?&]id=([\w-]+)/) || s.match(/^([\w-]{10,})$/);
  if (!m) return null;
  try {
    return DriveApp.getFolderById(m[1]);
  } catch (e) {
    return null;
  }
}

// ---------------------------------------------------------------------------
// Excel vinculado
// ---------------------------------------------------------------------------

function getSpreadsheet() {
  let active = null;
  try {
    active = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    active = null;
  }
  if (active) return active;
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) {
    throw new Error(
      'El aplicativo no sabe qué Excel usar. Abra el Excel y use el menú ' + '«Aplicativo SyE ▸ Verificar y actualizar configuración».',
    );
  }
  try {
    return SpreadsheetApp.openById(id);
  } catch (e) {
    throw new Error(
      'No se pudo abrir el Excel con ID "' +
        id +
        '". Abra el Excel y use el menú ' +
        '«Aplicativo SyE ▸ Verificar y actualizar configuración». Detalle: ' +
        e.message,
    );
  }
}

// ---------------------------------------------------------------------------
// Contraseñas (SHA-256 con sal; acepta claves antiguas sin cifrar y las cifra al ingresar)
// ---------------------------------------------------------------------------

function validatePasswordPolicy(password) {
  if (!password || password.length < 6) return false;
  if (!/[A-Z]/.test(password)) return false;
  if (!/[0-9]/.test(password)) return false;
  if (!/[^A-Za-z0-9]/.test(password)) return false;
  return true;
}

function generateSalt() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}

function hashPassword(plainPassword, salt) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, plainPassword + salt);
  return raw
    .map(function (b) {
      var hex = (b < 0 ? b + 256 : b).toString(16);
      return hex.length === 1 ? '0' + hex : hex;
    })
    .join('');
}

function createHashedPassword(plainPassword) {
  var salt = generateSalt();
  var hash = hashPassword(plainPassword, salt);
  return hash + ':' + salt;
}

function verifyPassword(plainPassword, storedValue) {
  if (!storedValue || storedValue.toString().trim() === '') return false;
  var stored = storedValue.toString();
  var parts = stored.split(':');
  if (parts.length !== 2 || parts[0].length !== 64) {
    return stored === plainPassword;
  }
  var storedHash = parts[0];
  var salt = parts[1];
  var computedHash = hashPassword(plainPassword, salt);
  return computedHash === storedHash;
}

function isPasswordHashed(storedValue) {
  if (!storedValue) return false;
  var parts = storedValue.toString().split(':');
  return parts.length === 2 && parts[0].length === 64;
}

// ---------------------------------------------------------------------------
// Campos calculados: fórmulas numéricas ({Campo} + - * / ( )) y reglas de listas
// ---------------------------------------------------------------------------

function extractFormulaFieldRefs(formula) {
  if (!formula) return [];
  const re = /\{([^}]+)\}/g;
  const refs = [];
  let m;
  while ((m = re.exec(formula.toString())) !== null) {
    const name = m[1].trim();
    if (name && refs.indexOf(name) === -1) refs.push(name);
  }
  return refs;
}

function validateFormulaSyntax(formula) {
  if (!formula) return { valid: true };
  try {
    const refs = extractFormulaFieldRefs(formula);
    const fakeRecord = {};
    refs.forEach((r) => {
      fakeRecord[r] = 0;
    });
    evaluateFormula(formula, fakeRecord);
    return { valid: true };
  } catch (e) {
    return { valid: false, error: e.message || e.toString() };
  }
}

function evaluateFormula(formula, record) {
  if (!formula) return null;
  const tokens = tokenizeFormula(formula.toString());
  const ast = parseFormulaExpression(tokens, { pos: 0 });
  return evaluateFormulaAST(ast, record);
}

function tokenizeFormula(str) {
  const tokens = [];
  let i = 0;
  while (i < str.length) {
    const ch = str[i];
    if (ch === ' ' || ch === '\t' || ch === '\n') {
      i++;
      continue;
    }
    if (ch === '{') {
      const end = str.indexOf('}', i);
      if (end === -1) throw new Error('Unclosed field reference at position ' + i);
      tokens.push({ type: 'field', value: str.substring(i + 1, end).trim() });
      i = end + 1;
      continue;
    }
    if ((ch >= '0' && ch <= '9') || ch === '.') {
      let j = i;
      while (j < str.length && ((str[j] >= '0' && str[j] <= '9') || str[j] === '.')) j++;
      const numStr = str.substring(i, j);
      const n = parseFloat(numStr);
      if (isNaN(n)) throw new Error('Invalid number: ' + numStr);
      tokens.push({ type: 'number', value: n });
      i = j;
      continue;
    }
    if (ch === '+' || ch === '-' || ch === '*' || ch === '/') {
      tokens.push({ type: 'op', value: ch });
      i++;
      continue;
    }
    if (ch === '(' || ch === ')') {
      tokens.push({ type: 'paren', value: ch });
      i++;
      continue;
    }
    throw new Error('Unexpected character "' + ch + '" at position ' + i);
  }
  return tokens;
}

function parseFormulaExpression(tokens, state) {
  let left = parseFormulaTerm(tokens, state);
  while (state.pos < tokens.length) {
    const t = tokens[state.pos];
    if (t.type === 'op' && (t.value === '+' || t.value === '-')) {
      state.pos++;
      const right = parseFormulaTerm(tokens, state);
      left = { type: 'binop', op: t.value, left: left, right: right };
    } else break;
  }
  return left;
}

function parseFormulaTerm(tokens, state) {
  let left = parseFormulaFactor(tokens, state);
  while (state.pos < tokens.length) {
    const t = tokens[state.pos];
    if (t.type === 'op' && (t.value === '*' || t.value === '/')) {
      state.pos++;
      const right = parseFormulaFactor(tokens, state);
      left = { type: 'binop', op: t.value, left: left, right: right };
    } else break;
  }
  return left;
}

function parseFormulaFactor(tokens, state) {
  if (state.pos >= tokens.length) throw new Error('Unexpected end of formula');
  const t = tokens[state.pos];
  if (t.type === 'op' && t.value === '-') {
    state.pos++;
    const inner = parseFormulaFactor(tokens, state);
    return { type: 'neg', value: inner };
  }
  if (t.type === 'number') {
    state.pos++;
    return { type: 'num', value: t.value };
  }
  if (t.type === 'field') {
    state.pos++;
    return { type: 'field', value: t.value };
  }
  if (t.type === 'paren' && t.value === '(') {
    state.pos++;
    const inner = parseFormulaExpression(tokens, state);
    if (state.pos >= tokens.length || tokens[state.pos].value !== ')') {
      throw new Error('Missing closing parenthesis');
    }
    state.pos++;
    return inner;
  }
  throw new Error('Unexpected token: ' + JSON.stringify(t));
}

function evaluateFormulaAST(node, record) {
  if (!node) return null;
  if (node.type === 'num') return node.value;
  if (node.type === 'neg') {
    const v = evaluateFormulaAST(node.value, record);
    return v === null ? null : -v;
  }
  if (node.type === 'field') {
    const wanted = node.value.toLowerCase().trim();
    const wantedUnderscore = wanted.replace(/\s+/g, '_');
    let val;
    for (const k of Object.keys(record)) {
      if (k.toLowerCase().trim() === wanted || k.toLowerCase().trim() === wantedUnderscore) {
        val = record[k];
        break;
      }
    }
    if (val === undefined || val === null || val === '') return 0;
    const n = Number(val);
    if (isNaN(n)) return null;
    return n;
  }
  if (node.type === 'binop') {
    const l = evaluateFormulaAST(node.left, record);
    const r = evaluateFormulaAST(node.right, record);
    if (l === null || r === null) return null;
    if (node.op === '+') return l + r;
    if (node.op === '-') return l - r;
    if (node.op === '*') return l * r;
    if (node.op === '/') return r === 0 ? null : l / r;
  }
  return null;
}

function applyFormulasToRow(rowData, headers, fieldSettings) {
  const MAX_PASSES = 3;
  const buildRecord = () => {
    const rec = {};
    headers.forEach((h, i) => {
      const key = h.toString();
      rec[key] = rowData[i];
    });
    return rec;
  };
  for (let pass = 0; pass < MAX_PASSES; pass++) {
    let changed = false;
    const record = buildRecord();
    headers.forEach((header, idx) => {
      const fieldKey = header.toString().toLowerCase().trim();
      const setting = fieldSettings[fieldKey];
      if (!setting) return;
      if (!setting.formula || !setting.formula.trim()) return;
      try {
        let newVal;
        if (setting.type === 'number') {
          const computed = evaluateFormula(setting.formula, record);
          newVal =
            computed === null || computed === undefined
              ? ''
              : typeof computed === 'number' && isFinite(computed)
                ? Math.round(computed * 1e4) / 1e4
                : computed;
        } else if (setting.type === 'dropdown') {
          newVal = evaluateDropdownFormula(setting.formula, record);
          if (newVal && setting.dropdownOptions && Array.isArray(setting.dropdownOptions)) {
            const validOptions = setting.dropdownOptions.map((o) => o.toString());
            if (validOptions.indexOf(newVal.toString()) === -1) {
              newVal = '';
            }
          }
        } else {
          return;
        }
        if (rowData[idx] !== newVal) {
          rowData[idx] = newVal;
          changed = true;
        }
      } catch (e) {
        rowData[idx] = '';
      }
    });
    if (!changed) break;
  }
}

function evaluateDropdownFormula(rulesJson, record) {
  if (!rulesJson) return '';
  let rules;
  try {
    rules = typeof rulesJson === 'string' ? JSON.parse(rulesJson) : rulesJson;
  } catch (e) {
    return '';
  }
  if (!Array.isArray(rules) || rules.length === 0) return '';
  for (var i = 0; i < rules.length; i++) {
    var rule = rules[i];
    if (!rule || !rule.field) continue;
    var fieldKey = rule.field.toString().toLowerCase().trim();
    var fieldKeyU = fieldKey.replace(/\s+/g, '_');
    var actualValue;
    for (var k in record) {
      if (!record.hasOwnProperty(k)) continue;
      var kl = k.toLowerCase().trim();
      if (kl === fieldKey || kl === fieldKeyU) {
        actualValue = record[k];
        break;
      }
    }
    if (matchesDropdownRule(actualValue, rule.operator || '==', rule.value, rule.valueType, record)) {
      return rule.result !== undefined && rule.result !== null ? rule.result.toString() : '';
    }
  }
  return '';
}

function matchesDropdownRule(actualValue, operator, targetValue, valueType, record) {
  var tv = actualValue === undefined || actualValue === null ? '' : actualValue;
  var rawValue = targetValue === undefined || targetValue === null ? '' : targetValue.toString();
  var rv;
  if (valueType === 'literal') {
    rv = rawValue;
  } else if (valueType === 'field' && rawValue && record) {
    var wanted = rawValue.toLowerCase().trim();
    var wantedU = wanted.replace(/\s+/g, '_');
    rv = '';
    for (var k in record) {
      if (!record.hasOwnProperty(k)) continue;
      var kl = k.toLowerCase().trim();
      if (kl === wanted || kl === wantedU) {
        rv = record[k];
        break;
      }
    }
    if (rv === undefined || rv === null) rv = '';
  } else {
    var trimmed = rawValue.trim();
    if (!trimmed) {
      rv = '';
    } else {
      var evaluated = null;
      try {
        evaluated = evaluateFormula(trimmed, record || {});
      } catch (e) {
        evaluated = null;
      }
      if (evaluated !== null && evaluated !== undefined && !isNaN(evaluated)) {
        rv = evaluated;
      } else {
        rv = rawValue;
      }
    }
  }
  var tvNum = Number(tv);
  var rvNum = Number(rv);
  var bothNumeric = !isNaN(tvNum) && !isNaN(rvNum) && tv !== '' && rv !== '';
  switch (operator) {
    case '==':
      return tv.toString() === rv.toString();
    case '!=':
      return tv.toString() !== rv.toString();
    case '>':
      return bothNumeric && tvNum > rvNum;
    case '<':
      return bothNumeric && tvNum < rvNum;
    case '>=':
      return bothNumeric && tvNum >= rvNum;
    case '<=':
      return bothNumeric && tvNum <= rvNum;
    default:
      return false;
  }
}
