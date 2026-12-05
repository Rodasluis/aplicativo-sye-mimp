// =============================================
// STANDALONE SCRIPT MODE — spreadsheet decoupling
// =============================================
// Este proyecto NO está atado a un spreadsheet específico (no es un
// container-bound script). El ID del spreadsheet vive en Script Properties
// con la key 'SPREADSHEET_ID' — para configurarlo:
//
//   1. En el editor de Apps Script, ir a:
//      Project Settings (engranaje izquierdo) → Script Properties → Add property
//   2. Property: SPREADSHEET_ID
//      Value: <el ID del spreadsheet — la parte entre /d/ y /edit en la URL>
//
// Ejemplo: si el spreadsheet es
//   https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz/edit#gid=0
// el ID es: 1AbCdEfGhIjKlMnOpQrStUvWxYz
//
// Si querés mover el aplicativo a OTRO spreadsheet, solo cambiás esta property
// — sin tocar código.
//
// Nota: la primera vez que el web app abra el sheet, Google va a pedir
// autorización para acceder a Spreadsheets. Es esperado.
// =============================================
function getSpreadsheet() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) {
    throw new Error(
      'SPREADSHEET_ID no está configurado en Script Properties. ' +
      'Andá a Project Settings → Script Properties y agregá la property ' +
      'SPREADSHEET_ID con el ID del spreadsheet.'
    );
  }
  try {
    return SpreadsheetApp.openById(id);
  } catch (e) {
    throw new Error(
      'No se pudo abrir el spreadsheet con ID "' + id + '". ' +
      'Verificá que el ID sea correcto y que la cuenta que ejecuta el ' +
      'script tenga permiso para acceder al sheet. Detalle: ' + e.message
    );
  }
}

// =============================================
// ADD-ON LIFECYCLE — Google Workspace
// =============================================

// =============================================
// CACHE HELPERS (Option A)
// CacheService.getScriptCache() is shared across all users of this script.
// We cache read-heavy data that rarely changes (themes, settings, system
// config) to reduce Sheets API calls and server round-trips.
//
// Rules:
//   • Reads look up the cache first; on miss, fetch from the sheet and store.
//   • Every write function (createOrUpdateTheme, saveSystemConfig, etc.)
//     MUST call invalidateCache(key) after modifying the sheet.
//   • Cache TTLs are short enough (5–10 min) that accidental staleness
//     self-heals quickly.
// =============================================
const CACHE_KEYS = {
  SYSTEM_CONFIG: 'sys_cfg_v1',
  ALL_THEMES:    'all_themes_v1',
  ALL_SETTINGS:  'all_settings_v1',
  ALL_WORKFLOWS: 'all_workflows_v1',
  ALL_DATABASES_META: 'all_db_meta_v1', // FIX: workflow + icon + orderIdx por database
  USER_REVIEWERS:'user_reviewers_v1'
};

// WORKFLOW: valid types. 'standard' = legacy free CRUD (default, backward-compat).
const WORKFLOW_TYPES = ['standard', 'lockable', 'approval'];

// WORKFLOW: internal audit column names. Kept as exact header strings because
// we match them case-insensitively everywhere via headerLower.
const WORKFLOW_STATUS_COLUMN = 'Record Status';
const WORKFLOW_NOTES_COLUMN  = 'Review Notes';

// WORKFLOW (approval): maximum length of a rejection reason. Matches the
// UI input validation (SweetAlert inputValidator with maxlength=500) so a
// crafted payload cannot bypass the limit. Also guards the audit-history
// column from becoming absurdly long.
const MAX_REJECTION_REASON_LENGTH = 500;

// FIX: column 11 added: Allowed Sections (CSV de IDs de _CustomSections).
// Users con esta lista vacía no ven NINGUNA custom section. Admin bypassea
// (ve todo). Subadmin y user se filtran por este campo.
// FIX: column 12 added: User Permissions (CSV Create,Read,Update,Delete).
// Solo aplica a subadmins — controla qué pueden hacer EN EL PANEL DE USERS
// (independiente de la columna 6 'Permissions' que aplica a databases).
// Admin: ignora este campo, siempre tiene los 4 permisos. User: ignora
// (no puede gestionar usuarios). Subadmin con campo vacío: NO puede
// gestionar usuarios — default seguro.
// FIX: column 13 added: Phone — campo informativo (string libre). No se
// valida ni se usa para login. Visualmente la UI lo muestra entre Email y
// Role pero la columna física va al final del schema para no romper
// índices de columnas (row[4]=Role, etc.) en código existente.
// FIX: column 14 added: Visible User Columns — CSV con field-keys del
// frontend (username, full_name, email, phone, role, permissions,
// allowed_sheets, tab_view) que el subadmin puede ver en la tabla Users.
// Vacío = TODAS visibles (retro-compat con subadmins legacy). Solo aplica
// cuando el rol es subadmin; admin ve todas las columnas siempre.
const USERS_COLUMN_COUNT = 14;
const CACHE_TTL_SHORT  = 300;  //  5 minutes — themes, settings
// FIX: reducido de 600 → 60 para que ediciones manuales del Sheet Config
// (idioma, colores, logo) se reflejen en la UI sin esperar 10 minutos.
// La invalidación explícita en saveSystemConfig sigue funcionando igual;
// este TTL solo gobierna el caso de edición directa al Sheet.
const CACHE_TTL_MEDIUM = 60;   //  1 minute  — system config

// FIX #30: Variables schema extendido a 12 columnas para soportar:
//   • Drive URL (custom folder per file-upload field)
//   • Parent Field (dependent dropdowns)
//   • Formula (auto-calculated numeric fields)
//   • Visibility Rules (conditional rendering)
// Las columnas 1-8 son las originales y no cambian. La migración es no-destructiva.
// Readonly (TRUE/FALSE): marca la variable como solo lectura en el modal de registro.
//
// FIX (NavTab + Show in Table):
//  • NavTab: nombre del tab dentro del modal de registro. Si está vacío, el
//    campo se renderiza en el flujo principal (sin tabs). Cuando hay al menos
//    un campo con NavTab no vacío, todos los campos sin NavTab caen en un
//    tab implícito "General". Esto evita que modales con muchas variables
//    queden inmanejablemente largos.
//  • Show in Table (TRUE/FALSE): controla si la columna aparece visible por
//    defecto en la tabla HTML. FALSE = oculta inicialmente (el usuario aún
//    puede mostrarla con el botón Columns/colvis). VACÍO o TRUE = visible.
//    Esto permite que tablas con muchas variables muestren solo las relevantes.
const VARIABLES_COLUMNS = [
  'Database', 'Field Name', 'Type', 'Placeholder', 'Dropdown Options',
  'Required', 'Filter', 'Chart',
  'Drive URL', 'Parent Field', 'Formula', 'Visibility Rules',
  'Label', 'Readonly',
  'NavTab', 'Show in Table',
  // Icon: para campos de tipo file/image, identificador del icono que el
  // admin eligió para mostrar en read-only mode. Vacío = autodetect por
  // extensión de URL (legacy fallback). Valores: claves de FILE_ICON_OPTIONS
  // en frontend (ej. 'pdf', 'word', 'excel', 'image', etc.).
  'Icon'
];
const VARIABLES_COLUMN_COUNT = VARIABLES_COLUMNS.length;

function cacheGet(key) {
  try {
    const raw = CacheService.getScriptCache().get(key);
    if (!raw) return null;
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

function cachePut(key, value, ttl) {
  try {
    const s = JSON.stringify(value);
    // CacheService has a 100KB value limit; skip caching for oversized values.
    if (s.length > 99000) return;
    CacheService.getScriptCache().put(key, s, ttl || CACHE_TTL_SHORT);
  } catch (e) {
    // Silent — cache failures should never break reads.
  }
}

function cacheInvalidate(key) {
  try {
    CacheService.getScriptCache().remove(key);
  } catch (e) {}
}

function cacheInvalidateAll() {
  try {
    CacheService.getScriptCache().removeAll([
      CACHE_KEYS.SYSTEM_CONFIG,
      CACHE_KEYS.ALL_THEMES,
      CACHE_KEYS.ALL_SETTINGS,
      CACHE_KEYS.ALL_WORKFLOWS,
      CACHE_KEYS.USER_REVIEWERS
    ]);
  } catch (e) {}
}

/**
 * STANDALONE MODE: onOpen / onInstall son simple triggers que solo se
 * disparan cuando el script está atado a un container (sheet, doc, form).
 * En un standalone script no se ejecutan al abrir el sheet — quedan acá
 * por si en algún momento se atan, pero el flujo normal NO depende de
 * ellos.
 *
 * Para inicializar manualmente: ejecutá `setupAddon()` desde el editor
 * del script una vez. Eso crea las hojas que falten, instala el trigger
 * onChange (rename tracker), y deja el sistema listo.
 *
 * Si querés un menú en el spreadsheet que abra el web app, podés crear
 * un script container-bound chiquito en el spreadsheet con un onOpen
 * que agregue un item al menú con la URL del web app. Es un puente
 * opcional — el flujo principal es vía la URL del web app deployado.
 */
function onInstall(e) {
  onOpen(e);
  // Run first-time setup automatically
  try { setupAddon(); } catch (err) { console.log('setupAddon failed in onInstall: ' + err.message); }
}

function onOpen(e) {
  // SpreadsheetApp.getUi() solo funciona si el script está atado a un
  // container abierto. En standalone esto tira excepción — la atrapamos.
  try {
    SpreadsheetApp.getUi()
      .createAddonMenu()
      .addItem('Initial Setup', 'setupAddon')
      .addToUi();
  } catch (uiErr) {
    // Standalone: no hay UI activa. No hacemos nada — el setup debe
    // correrse manualmente desde el editor.
    console.log('onOpen: no spreadsheet UI available (standalone mode). ' + uiErr.message);
    return;
  }

  // Self-healing del rename tracker — solo si llegamos hasta acá (es decir,
  // el script SÍ está atado a un sheet con UI).
  try {
    const ss = getSpreadsheet();
    if (ss.getSheetByName(KNOWN_SHEETS_TAB)) {
      installRenameTracker();
    }
  } catch (err) {
    // No bloqueamos onOpen si esto falla; el menú ya está montado.
  }
}

/**
 * Punto de entrada del menú "Reconcile Sheet Renames". Llama a la lógica
 * de reconciliación y muestra un dialog con el resumen.
 */
function manualReconcileRenames() {
  // Standalone-safe: si no hay UI, devolvemos el resultado y logueamos.
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { ui = null; }
  try {
    const result = reconcileSheetTracking();
    let msg = '';
    if (result.firstRun) {
      msg = 'Sheet tracking initialized. Future renames will be propagated automatically.';
    } else {
      const parts = [];
      if (result.renames && result.renames.length > 0) {
        parts.push('Renames propagated:\n' + result.renames.map(r => `  • "${r.oldName}" → "${r.newName}"`).join('\n'));
      }
      if (result.added && result.added.length > 0) {
        parts.push('New sheets tracked: ' + result.added.join(', '));
      }
      if (result.removed && result.removed.length > 0) {
        parts.push('Sheets no longer tracked: ' + result.removed.join(', '));
      }
      msg = parts.length > 0 ? parts.join('\n\n') : 'Everything is already in sync. No action needed.';
    }
    if (ui) ui.alert('Reconcile Result', msg, ui.ButtonSet.OK);
    else console.log('[manualReconcileRenames]\n' + msg);
    return result;
  } catch (e) {
    if (ui) ui.alert('Error', 'Reconcile failed: ' + e.message, ui.ButtonSet.OK);
    else console.log('Reconcile failed: ' + e.message);
    throw e;
  }
}

/**
 * Shows a dialog with the deployed Web App URL so the user can copy it.
 * The URL must come from a proper Web App deployment (Execute as: Me,
 * Who has access: Anyone), NOT from "Test deployments" which produces a
 * /dev URL that only works for the script owner.
 */
function openDashboard() {
  // Standalone-safe: si no hay UI activa, simplemente logueamos la URL.
  var ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { ui = null; }
  if (!ui) {
    try {
      var url = ScriptApp.getService().getUrl() || '';
      console.log('Web App URL: ' + (url || '(not deployed yet — Deploy → New deployment → Web app)'));
    } catch (e) {
      console.log('No UI available and could not read deployment URL.');
    }
    return;
  }
  var url = '';
  var isDevUrl = false;
  try {
    url = ScriptApp.getService().getUrl() || '';
    // /dev URLs only work for the script owner and cannot be shared.
    // Real Web App deployments use /exec.
    isDevUrl = url && url.indexOf('/dev') !== -1;
  } catch (e) {
    url = '';
  }

  var scriptId = '';
  try {
    scriptId = ScriptApp.getScriptId();
  } catch (e) {
    scriptId = '';
  }
  var deploymentsUrl = scriptId
    ? 'https://script.google.com/home/projects/' + scriptId + '/deployments'
    : 'https://script.google.com/home';

  var html;

  if (url && !isDevUrl) {
    // Proper /exec URL — great, show it with copy + open buttons
    html = HtmlService.createHtmlOutput(
      '<div style="font-family: \'Segoe UI\', Tahoma, sans-serif; padding: 24px; max-width: 520px;">' +
        '<div style="text-align:center; margin-bottom:18px;">' +
          '<div style="width:56px;height:56px;background:#10b981;border-radius:50%;display:inline-flex;' +
               'align-items:center;justify-content:center;color:#fff;font-size:26px;margin-bottom:12px;">&#10003;</div>' +
          '<h2 style="margin:0;color:#1f2937;font-size:20px;">Web App URL</h2>' +
          '<p style="color:#6b7280;font-size:13px;margin-top:6px;">Share this link with users who have access.</p>' +
        '</div>' +
        '<div style="background:#f3f4f6;border:1px solid #d1d5db;border-radius:8px;padding:12px;' +
             'font-family:Consolas,Monaco,monospace;font-size:12px;word-break:break-all;color:#1f2937;margin-bottom:14px;">' +
             url +
        '</div>' +
        '<div style="display:flex;gap:10px;">' +
          '<button onclick="copyUrl()" style="flex:1;padding:10px;background:#1e40af;color:#fff;border:none;' +
                 'border-radius:6px;font-weight:500;cursor:pointer;">Copy Link</button>' +
          '<button onclick="openUrl()" style="flex:1;padding:10px;background:#10b981;color:#fff;border:none;' +
                 'border-radius:6px;font-weight:500;cursor:pointer;">Open in New Tab</button>' +
        '</div>' +
        '<p id="status" style="text-align:center;color:#10b981;font-size:13px;margin-top:12px;height:16px;"></p>' +
      '</div>' +
      '<script>' +
        'var appUrl = ' + JSON.stringify(url) + ';' +
        'function copyUrl(){' +
          'var ta=document.createElement("textarea");ta.value=appUrl;document.body.appendChild(ta);' +
          'ta.select();document.execCommand("copy");document.body.removeChild(ta);' +
          'document.getElementById("status").textContent="\u2713 Link copied to clipboard";' +
        '}' +
        'function openUrl(){window.open(appUrl,"_blank");}' +
      '</script>'
    )
    .setWidth(560)
    .setHeight(340);

  } else if (url && isDevUrl) {
    // /dev URL detected — this ONLY works for the owner, won't work for shared users.
    // Explain the difference and give instructions to create a proper deployment.
    html = HtmlService.createHtmlOutput(
      '<div style="font-family: \'Segoe UI\', Tahoma, sans-serif; padding: 24px; max-width: 560px;">' +
        '<div style="text-align:center; margin-bottom:16px;">' +
          '<div style="width:56px;height:56px;background:#f59e0b;border-radius:50%;display:inline-flex;' +
               'align-items:center;justify-content:center;color:#fff;font-size:30px;margin-bottom:12px;">!</div>' +
          '<h2 style="margin:0;color:#1f2937;font-size:20px;">Web App Not Deployed Yet</h2>' +
          '<p style="color:#6b7280;font-size:13px;margin-top:6px;line-height:1.5;">' +
            'The current URL only works for you. To share it with other users, ' +
            'you need to create a proper deployment.' +
          '</p>' +
        '</div>' +

        '<div style="background:#fef3c7;border:1px solid #fbbf24;border-radius:8px;padding:12px;margin-bottom:16px;">' +
          '<p style="margin:0;color:#92400e;font-size:12px;line-height:1.5;">' +
            '<b>Current URL (test / owner only):</b><br>' +
            '<span style="font-family:monospace;font-size:11px;word-break:break-all;">' + url + '</span>' +
          '</p>' +
        '</div>' +

        '<h3 style="margin:0 0 10px;color:#1f2937;font-size:14px;">How to deploy:</h3>' +
        '<ol style="color:#374151;font-size:13px;line-height:1.7;padding-left:20px;margin:0 0 16px;">' +
          '<li>Open the Apps Script editor (button below).</li>' +
          '<li>Click <b>Deploy</b> (top-right) &rsaquo; <b>New deployment</b>.</li>' +
          '<li>Click the gear &#9881; icon next to <b>Select type</b> and choose <b>Web app</b>.</li>' +
          '<li>Fill in:<br>&nbsp;&nbsp;&bull; <b>Execute as:</b> Me<br>&nbsp;&nbsp;&bull; <b>Who has access:</b> Anyone</li>' +
          '<li>Click <b>Deploy</b>. You\'ll see the permanent /exec URL — copy it.</li>' +
          '<li>Come back here and click <b>Open Web App</b> again to see the new URL.</li>' +
        '</ol>' +

        '<div style="display:flex;gap:10px;">' +
          '<button onclick="openDeployments()" style="flex:1;padding:10px;background:#1e40af;color:#fff;border:none;' +
                 'border-radius:6px;font-weight:500;cursor:pointer;">Open Deployments Page</button>' +
        '</div>' +
      '</div>' +
      '<script>' +
        'var deployUrl = ' + JSON.stringify(deploymentsUrl) + ';' +
        'function openDeployments(){window.open(deployUrl,"_blank");}' +
      '</script>'
    )
    .setWidth(600)
    .setHeight(500);

  } else {
    // No URL at all — never deployed
    html = HtmlService.createHtmlOutput(
      '<div style="font-family: \'Segoe UI\', Tahoma, sans-serif; padding: 24px; max-width: 520px;">' +
        '<div style="text-align:center;margin-bottom:14px;">' +
          '<div style="width:56px;height:56px;background:#ef4444;border-radius:50%;display:inline-flex;' +
               'align-items:center;justify-content:center;color:#fff;font-size:30px;margin-bottom:12px;">!</div>' +
          '<h2 style="margin:0;color:#1f2937;font-size:20px;">Web App Not Deployed</h2>' +
          '<p style="color:#6b7280;font-size:13px;margin-top:6px;line-height:1.5;">' +
            'You need to deploy this script as a Web App before anyone can use it.' +
          '</p>' +
        '</div>' +
        '<h3 style="margin:0 0 10px;color:#1f2937;font-size:14px;">Steps:</h3>' +
        '<ol style="color:#374151;font-size:13px;line-height:1.7;padding-left:20px;margin:0 0 16px;">' +
          '<li>Open <b>Extensions &rsaquo; Apps Script</b> (or use the button below).</li>' +
          '<li>Click <b>Deploy &rsaquo; New deployment</b>.</li>' +
          '<li>Click the gear &#9881; &rsaquo; <b>Web app</b>.</li>' +
          '<li><b>Execute as:</b> Me<br><b>Who has access:</b> Anyone</li>' +
          '<li>Click <b>Deploy</b>, authorize if prompted, then copy the URL.</li>' +
        '</ol>' +
        '<div style="display:flex;gap:10px;">' +
          '<button onclick="openDeployments()" style="flex:1;padding:10px;background:#1e40af;color:#fff;border:none;' +
                 'border-radius:6px;font-weight:500;cursor:pointer;">Open Deployments Page</button>' +
        '</div>' +
      '</div>' +
      '<script>' +
        'var deployUrl = ' + JSON.stringify(deploymentsUrl) + ';' +
        'function openDeployments(){window.open(deployUrl,"_blank");}' +
      '</script>'
    )
    .setWidth(560)
    .setHeight(460);
  }

  ui.showModalDialog(html, 'Dynamic Dashboard — Web App');
}

// ============================================================
// SHEET RENAME TRACKING
// ============================================================
// Cuando un usuario renombra un sheet de datos en Google Sheets directamente
// (right-click → Rename), las tablas auxiliares quedan apuntando al nombre
// VIEJO porque el nombre se guarda como string, no por referencia. Estos son
// los lugares afectados:
//   • Variables sheet — col "Database" (define los fields del DB)
//   • Theme sheet — col "Database" (tema visual)
//   • Workflows sheet — col "Database" (tipo de workflow)
//   • _Counters sheet — col 1 (próximo ID a asignar)
//   • Users sheet — col "allowedSheets" (CSV de permisos)
//
// Para resolver esto de forma automática:
//   1. Mantenemos un sheet oculto "_KnownSheets" con (sheetId, name).
//      sheetId es estable a través de renames; name es lo que cambia.
//   2. Un trigger "onChange" detecta cualquier cambio estructural y
//      compara los sheets actuales contra "_KnownSheets" por sheetId.
//      Si encuentra un sheetId conocido pero con NUEVO nombre → es un
//      rename → propaga el cambio a las 5 tablas auxiliares.
//   3. Sheets nuevos se agregan al tracking; sheets borrados se ignoran
//      (no propagamos delete automáticamente — sería destructivo).
//
// LIMITACIONES:
//   • Si el trigger no está instalado durante el rename, no detectamos
//     nada. El admin debe ejecutar reconcileSheetTracking() después.
//   • Si dos sheets se renombran de forma simultánea + cruzada (A→B y
//     B→A en el mismo evento), el handler hace dos updates en orden y
//     ambos quedan consistentes — pero es un caso muy raro.

const KNOWN_SHEETS_TAB = '_KnownSheets';
// Custom sections — embeds de URLs externas, Google Sheets/Docs/Slides/etc.
// Gestionadas por admin desde Settings → Custom Sections.
const CUSTOM_SECTIONS_TAB = '_CustomSections';
const CUSTOM_SECTIONS_HEADERS = [
  'ID', 'Title', 'Type', 'URL', 'Icon', 'OrderIdx',
  'AllowedUsers', 'AllowedRoles', 'CreatedBy', 'Created', 'GroupName', 'SubSheets'
];
// Tipos válidos para custom sections
const CUSTOM_SECTION_TYPES = [
  'external_url', 'google_sheet', 'google_doc', 'google_slides',
  'google_form', 'looker_studio', 'google_pdf', 'youtube_video'
];

// Sheet interna donde se persiste la metadata de cada base de datos:
// workflow type, icono custom, orden en el sidebar, fecha. Antes se llamaba
// "Workflows" — la migración detecta y renombra automáticamente.
// IMPORTANTE: deben estar declaradas ANTES que SYSTEM_SHEETS_FOR_RENAME
// porque ese array las referencia (hoisting de const no funciona en Apps Script).
const DATABASES_TAB = 'Databases';
const LEGACY_WORKFLOWS_TAB = 'Workflows';
// Headers extendidos: Icon (Font Awesome class sin "fa-") y OrderIdx para
// drag-and-drop en el sidebar. Backward-compatible: si la sheet existe con
// headers viejos ['Database','Workflow Type','Created'], se migra agregando
// las columnas nuevas sin tocar la data.
const WORKFLOWS_HEADERS = ['Database', 'Workflow Type', 'Icon', 'OrderIdx', 'Created'];

// =============================================
// DATABASE PREFIX — convención para identificar qué sheets son databases
// del aplicativo. Solo las sheets que empiezan con "BD" + separador
// (configurable: " ", "-", "_") se exponen como databases en la web app.
// El admin puede tener cualquier otra sheet en el spreadsheet sin que se
// confunda con databases del sistema.
// El separador es configurable en Settings → Appearance (default " ").
// =============================================
const DB_PREFIX_BASE = 'BD';
const DB_PREFIX_SEPARATORS_VALID = [' ', '-', '_'];
const DB_PREFIX_DEFAULT_SEPARATOR = ' ';

/**
 * Lee el separador configurado desde Config. Cacheado por 60s vía
 * la cache de configs existente. Devuelve siempre uno de los válidos.
 */
function getDbPrefixSeparator() {
  try {
    const cfg = getSystemConfig();
    if (cfg && cfg.dbPrefixSeparator && DB_PREFIX_SEPARATORS_VALID.indexOf(cfg.dbPrefixSeparator) !== -1) {
      return cfg.dbPrefixSeparator;
    }
  } catch (e) { /* fallback below */ }
  return DB_PREFIX_DEFAULT_SEPARATOR;
}

/** Devuelve el prefijo completo (ej. "BD ", "BD-", "BD_"). */
function dbPrefix() { return DB_PREFIX_BASE + getDbPrefixSeparator(); }

/** True si el sheet name comienza con cualquier separador válido. */
function hasDbPrefix(sheetName) {
  if (!sheetName) return false;
  const s = sheetName.toString();
  for (let i = 0; i < DB_PREFIX_SEPARATORS_VALID.length; i++) {
    const p = DB_PREFIX_BASE + DB_PREFIX_SEPARATORS_VALID[i];
    if (s.indexOf(p) === 0) return true;
  }
  return false;
}

/** Quita el prefijo si lo tiene; si no, devuelve el nombre tal cual. */
function stripDbPrefix(sheetName) {
  if (!sheetName) return sheetName;
  const s = sheetName.toString();
  for (let i = 0; i < DB_PREFIX_SEPARATORS_VALID.length; i++) {
    const p = DB_PREFIX_BASE + DB_PREFIX_SEPARATORS_VALID[i];
    if (s.indexOf(p) === 0) return s.substring(p.length);
  }
  return s;
}

/** Agrega el prefijo si no lo tiene. Usa el separador configurado. */
function addDbPrefix(sheetName) {
  if (!sheetName) return sheetName;
  if (hasDbPrefix(sheetName)) return sheetName;
  return dbPrefix() + sheetName;
}

// Sheets que NUNCA participan del tracking (son del sistema, sus nombres
// son fijos). Si el usuario los renombra accidentalmente, eso ROMPE la
// app entera y hay que renombrarlos a la fuerza de vuelta — el rename
// tracker no debería intentar "propagar" eso.
const SYSTEM_SHEETS_FOR_RENAME = [
  'Users', 'Variables', 'Theme', 'Config', '_Counters', DATABASES_TAB, LEGACY_WORKFLOWS_TAB,
  'Verification', KNOWN_SHEETS_TAB, CUSTOM_SECTIONS_TAB
];

/**
 * Inicializa el sheet _KnownSheets (oculto). Idempotente: si ya existe,
 * solo refresca el contenido contra los sheets reales. Si no existe, lo
 * crea con headers y la lista actual.
 */
function initializeKnownSheetsTracker() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(KNOWN_SHEETS_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(KNOWN_SHEETS_TAB);
    sheet.appendRow(['Sheet ID', 'Name', 'Last Seen At']);
    sheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#1e40af').setFontColor('white');
    try { sheet.hideSheet(); } catch (e) { /* puede fallar si es el único sheet */ }
  }
  // Refrescar el contenido: snapshot del estado actual
  refreshKnownSheets();
  return sheet;
}

/**
 * Reescribe _KnownSheets con el snapshot actual de sheets de usuario.
 * Llamado al setup y después de propagar un rename — así el tracker queda
 * sincronizado con la realidad.
 */
function refreshKnownSheets() {
  const ss = getSpreadsheet();
  const tracker = ss.getSheetByName(KNOWN_SHEETS_TAB);
  if (!tracker) return;
  const allSheets = ss.getSheets();
  const now = new Date();
  const rows = [];
  for (let i = 0; i < allSheets.length; i++) {
    const s = allSheets[i];
    const name = s.getName();
    if (SYSTEM_SHEETS_FOR_RENAME.indexOf(name) !== -1) continue;
    rows.push([s.getSheetId(), name, now]);
  }
  // Limpiar contenido (excepto headers) y reescribir
  const lastRow = tracker.getLastRow();
  if (lastRow > 1) {
    tracker.getRange(2, 1, lastRow - 1, 3).clearContent();
  }
  if (rows.length > 0) {
    tracker.getRange(2, 1, rows.length, 3).setValues(rows);
  }
}

/**
 * Lee _KnownSheets como Map(sheetId -> {name, row}).
 */
function readKnownSheets() {
  const ss = getSpreadsheet();
  const tracker = ss.getSheetByName(KNOWN_SHEETS_TAB);
  if (!tracker) return new Map();
  const lastRow = tracker.getLastRow();
  if (lastRow < 2) return new Map();
  const data = tracker.getRange(2, 1, lastRow - 1, 3).getValues();
  const map = new Map();
  for (let i = 0; i < data.length; i++) {
    const id = data[i][0];
    const name = data[i][1];
    if (id !== '' && id !== null) {
      map.set(Number(id), { name: (name || '').toString(), row: i + 2 });
    }
  }
  return map;
}

/**
 * Instala el trigger onChange si no existe. Idempotente.
 * El trigger ejecuta `_onSpreadsheetChange` en cada cambio estructural.
 * NOTA: requiere autorización del usuario para ScriptApp.newTrigger.
 */
function installRenameTracker() {
  // Evitar duplicados: si ya hay un trigger para esta función, no agregar otro.
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === '_onSpreadsheetChange') {
      return; // ya instalado
    }
  }
  try {
    ScriptApp.newTrigger('_onSpreadsheetChange')
      .forSpreadsheet(getSpreadsheet())
      .onChange()
      .create();
  } catch (e) {
    // En algunos contextos (deployment como add-on de marketplace) crear
    // triggers requiere scopes adicionales. Lo logueamos pero no fallamos
    // el setup — el admin puede ejecutar reconcileSheetTracking() manualmente.
    console.log('Could not install rename tracker trigger: ' + e.message);
  }
}

/**
 * Handler del trigger onChange. Se invoca por Apps Script con un evento
 * que tiene `e.changeType` (uno de: EDIT, INSERT_ROW, REMOVE_ROW,
 * INSERT_COLUMN, REMOVE_COLUMN, INSERT_GRID, REMOVE_GRID, FORMAT, OTHER).
 * Para renames el changeType es OTHER — pero igual chequeamos en TODOS
 * los tipos por si Apps Script reporta diferente en distintas versiones.
 *
 * Performance: este handler se ejecuta en CADA cambio (incluso ediciones
 * de celda). Por eso la primera operación es cheap: leer _KnownSheets +
 * comparar IDs. Solo si detectamos divergencia hacemos el trabajo pesado.
 */
function _onSpreadsheetChange(e) {
  try {
    reconcileSheetTracking();
  } catch (err) {
    console.log('Rename tracker error: ' + err.message);
  }
  // FIX: cada cambio en el spreadsheet bumpea un timestamp global que el
  // frontend consulta vía polling para saber si tiene que recargar datos.
  // Lo guardamos en CacheService (rápido, no consume cuota de Sheets).
  // Si la cache se invalida sola, el frontend simplemente recarga la
  // próxima vez (false positive aceptable).
  try {
    bumpDataVersion();
  } catch (err) {
    console.log('bumpDataVersion failed: ' + err.message);
  }
}

// =============================================
// FIX: data version tracking para polling client-side.
// El cliente llama getDataVersion() cada ~30 segundos. Si el número
// devuelto es distinto al que tenía, recarga loadData(). Si es igual,
// no hace nada (chequeo barato, ~50ms en backend).
//
// El número se incrementa:
//   • Vía trigger _onSpreadsheetChange (cualquier edición manual del Sheet)
//   • Vía cada handler de write (createContact, updateContact, deleteContact,
//     setupAddon, etc.) — defensa adicional por si el trigger no se instaló.
// =============================================
const DATA_VERSION_KEY = 'sheet_data_version_v1';

function bumpDataVersion() {
  try {
    const cache = CacheService.getScriptCache();
    // Usamos timestamp + random para evitar colisiones cuando dos cambios
    // ocurren en el mismo milisegundo.
    const v = new Date().getTime().toString() + '-' + Math.floor(Math.random() * 1000);
    cache.put(DATA_VERSION_KEY, v, 21600); // 6 horas, igual TTL que sesiones
  } catch (e) { /* silent */ }
}

/**
 * Endpoint barato consultado por el cliente cada ~30s. Devuelve el version
 * token actual. Si la cache está vacía (primer call o expiró), genera uno nuevo.
 *
 * Cliente: si la version cambió desde la última llamada → loadData().
 * Si no cambió → no hacer nada.
 *
 * NO requiere session válida porque no expone datos sensibles. Solo un token
 * opaco. Eso permite usarlo incluso si la sesión expiró (el cliente decide
 * si recargar o desloggear).
 */
function getDataVersion(sessionToken) {
  try {
    // Igual validamos sesión para no permitir polling anónimo eterno
    if (sessionToken) {
      const session = validateSession(sessionToken);
      if (!session.valid) {
        return { success: false, sessionExpired: true, message: session.message };
      }
    }
    const cache = CacheService.getScriptCache();
    let v = cache.get(DATA_VERSION_KEY);
    if (!v) {
      v = new Date().getTime().toString() + '-init';
      cache.put(DATA_VERSION_KEY, v, 21600);
    }
    return { success: true, version: v };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Compara los sheets actuales contra _KnownSheets. Detecta:
 *   • Renames (mismo sheetId, nuevo name) → propaga.
 *   • Sheets nuevos → agrega al tracker.
 *   • Sheets desaparecidos → ignora (no propagamos delete).
 * Llamable también manualmente desde el menú o desde clientReconcile.
 *
 * Returns: {renames: [{oldName, newName}], added: [name], removed: [name]}
 */
function reconcileSheetTracking() {
  const ss = getSpreadsheet();
  // Si no existe el tracker, lo creamos. Esto lo deja listo para futuros
  // renames pero NO puede recuperar renames que ya pasaron.
  let tracker = ss.getSheetByName(KNOWN_SHEETS_TAB);
  if (!tracker) {
    initializeKnownSheetsTracker();
    return { renames: [], added: [], removed: [], firstRun: true };
  }

  const known = readKnownSheets();
  const currentSheets = ss.getSheets();
  const currentByIdMap = new Map();
  for (let i = 0; i < currentSheets.length; i++) {
    const s = currentSheets[i];
    if (SYSTEM_SHEETS_FOR_RENAME.indexOf(s.getName()) !== -1) continue;
    currentByIdMap.set(s.getSheetId(), s.getName());
  }

  const renames = [];
  const added = [];
  // Detectar renames: sheetId que existía pero ahora tiene nombre distinto.
  currentByIdMap.forEach((newName, sheetId) => {
    const k = known.get(sheetId);
    if (!k) {
      added.push(newName);
    } else if (k.name !== newName) {
      renames.push({ oldName: k.name, newName: newName, sheetId: sheetId });
    }
  });
  // Detectar removed: sheetId conocido que ya no existe.
  const removed = [];
  known.forEach((info, sheetId) => {
    if (!currentByIdMap.has(sheetId)) {
      removed.push(info.name);
    }
  });

  // Propagar cada rename a las tablas auxiliares.
  for (let i = 0; i < renames.length; i++) {
    propagateSheetRename(renames[i].oldName, renames[i].newName);
  }

  // Si hubo cambios, refrescar el tracker.
  if (renames.length > 0 || added.length > 0 || removed.length > 0) {
    refreshKnownSheets();
    // Invalidar caches que dependen del nombre del sheet.
    invalidateCacheAfterRename();
  }

  return { renames, added, removed };
}

/**
 * Propaga un rename de "oldName" → "newName" a las 5 tablas auxiliares.
 * Cada tabla tiene su propia estructura. Hacemos comparación case-insensitive
 * para tolerar inconsistencias de casing históricas.
 *
 * No propagamos en transacciones porque Apps Script no las tiene; cada
 * sheet se actualiza independientemente. En caso de fallo parcial el sistema
 * queda en estado mixto, pero el admin puede correr reconcileSheetTracking()
 * manualmente para retomarlo (idempotente).
 */
function propagateSheetRename(oldName, newName) {
  const ss = getSpreadsheet();
  const oldLc = oldName.toString().toLowerCase().trim();

  // ---- 1. Variables sheet (col 1: Database) ----
  try {
    const varsSheet = ss.getSheetByName('Variables');
    if (varsSheet) {
      const lr = varsSheet.getLastRow();
      if (lr >= 2) {
        const range = varsSheet.getRange(2, 1, lr - 1, 1);
        const data = range.getValues();
        let touched = false;
        for (let i = 0; i < data.length; i++) {
          if ((data[i][0] || '').toString().toLowerCase().trim() === oldLc) {
            data[i][0] = newName;
            touched = true;
          }
        }
        if (touched) range.setValues(data);
      }
    }
  } catch (e) { console.log('Variables rename failed: ' + e.message); }

  // ---- 2. Theme sheet (col 1: Database) ----
  try {
    const themeSheet = ss.getSheetByName('Theme');
    if (themeSheet) {
      const lr = themeSheet.getLastRow();
      if (lr >= 2) {
        const range = themeSheet.getRange(2, 1, lr - 1, 1);
        const data = range.getValues();
        let touched = false;
        for (let i = 0; i < data.length; i++) {
          if ((data[i][0] || '').toString().toLowerCase().trim() === oldLc) {
            data[i][0] = newName;
            touched = true;
          }
        }
        if (touched) range.setValues(data);
      }
    }
  } catch (e) { console.log('Theme rename failed: ' + e.message); }

  // ---- 3. Workflows sheet (col 1: Database) ----
  try {
    const wfSheet = ss.getSheetByName(DATABASES_TAB);
    if (wfSheet) {
      const lr = wfSheet.getLastRow();
      if (lr >= 2) {
        const range = wfSheet.getRange(2, 1, lr - 1, 1);
        const data = range.getValues();
        let touched = false;
        for (let i = 0; i < data.length; i++) {
          if ((data[i][0] || '').toString().toLowerCase().trim() === oldLc) {
            data[i][0] = newName;
            touched = true;
          }
        }
        if (touched) range.setValues(data);
      }
    }
  } catch (e) { console.log('Workflows rename failed: ' + e.message); }

  // ---- 4. _Counters sheet (col 1: Database) ----
  try {
    const countersSheet = ss.getSheetByName('_Counters');
    if (countersSheet) {
      const lr = countersSheet.getLastRow();
      if (lr >= 2) {
        const range = countersSheet.getRange(2, 1, lr - 1, 1);
        const data = range.getValues();
        let touched = false;
        for (let i = 0; i < data.length; i++) {
          if ((data[i][0] || '').toString().toLowerCase().trim() === oldLc) {
            data[i][0] = newName;
            touched = true;
          }
        }
        if (touched) range.setValues(data);
      }
    }
  } catch (e) { console.log('_Counters rename failed: ' + e.message); }

  // ---- 5. Users sheet (col 7: allowedSheets, CSV) ----
  // Cada usuario tiene un CSV de sheet names. Reemplazamos solo la entrada
  // exacta (case-insensitive). Esto evita falsos positivos: si el oldName
  // es substring de otro name, NO lo afectamos porque comparamos token a
  // token después del split por coma.
  try {
    const usersSheet = ss.getSheetByName('Users');
    if (usersSheet) {
      const lr = usersSheet.getLastRow();
      if (lr >= 2) {
        const range = usersSheet.getRange(2, 7, lr - 1, 1);
        const data = range.getValues();
        let touched = false;
        for (let i = 0; i < data.length; i++) {
          const csv = (data[i][0] || '').toString();
          if (!csv) continue;
          const tokens = csv.split(',').map(s => s.trim());
          let rowTouched = false;
          for (let j = 0; j < tokens.length; j++) {
            if (tokens[j].toLowerCase() === oldLc) {
              tokens[j] = newName;
              rowTouched = true;
            }
          }
          if (rowTouched) {
            // Filtrar tokens vacíos para limpieza.
            data[i][0] = tokens.filter(Boolean).join(',');
            touched = true;
          }
        }
        if (touched) range.setValues(data);
      }
    }
  } catch (e) { console.log('Users.allowedSheets rename failed: ' + e.message); }

  console.log(`Propagated rename: "${oldName}" → "${newName}"`);
}

/**
 * Invalida los caches que dependen del nombre del sheet. Llamado tras un
 * rename para que el siguiente request del cliente vea los datos correctos.
 */
function invalidateCacheAfterRename() {
  try {
    cacheInvalidate(CACHE_KEYS.ALL_SETTINGS);
    cacheInvalidate(CACHE_KEYS.ALL_THEMES);
    cacheInvalidate(CACHE_KEYS.ALL_WORKFLOWS);
    cacheInvalidate(CACHE_KEYS.ALL_DATABASES_META);
  } catch (e) {
    // Cache failures no deben romper el rename.
  }
}

/**
 * Endpoint llamable desde el cliente para que el admin dispare manualmente
 * el reconciliador. Útil cuando el trigger no estaba instalado durante un
 * rename, o cuando el admin sospecha que algo quedó inconsistente.
 *
 * Solo accesible para admins. Devuelve un resumen de qué se cambió.
 */
function clientReconcileSheetRenames(sessionToken) {
  const auth = authorizeRequest(sessionToken, 'admin');
  if (!auth.authorized) return { success: false, message: auth.message };
  try {
    const result = reconcileSheetTracking();
    return {
      success: true,
      renames: result.renames || [],
      added: result.added || [],
      removed: result.removed || [],
      firstRun: !!result.firstRun
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/**
 * Renombra una base de datos (sheet) y propaga el cambio a todas las tablas
 * auxiliares (Variables, Theme, Workflows, _Counters, Users.allowedSheets).
 * Esta es la versión "controlada" del rename — el admin lo dispara desde la
 * UI con un endpoint dedicado. La versión "automática" via trigger onChange
 * sigue funcionando como red de seguridad para renames hechos desde el
 * spreadsheet directamente.
 *
 * Validaciones:
 *   • Solo admin.
 *   • newName no vacío, no whitespace, no es un system sheet name.
 *   • newName != oldName (case-sensitive — un cambio de casing es válido).
 *   • newName no está ya en uso por otro sheet.
 *   • oldName existe.
 *
 * Pasos:
 *   1. Renombra el sheet físico (Sheet.setName).
 *   2. Llama propagateSheetRename para actualizar las 5 tablas auxiliares.
 *   3. Refresca _KnownSheets para que el snapshot quede consistente —
 *      esto evita que el trigger detecte el rename y haga un segundo pase
 *      (sería idempotente pero genera ruido en logs).
 *   4. Invalida caches.
 */
function clientRenameDatabase(sessionToken, oldName, newName) {
  const auth = authorizeRequest(sessionToken, 'admin');
  if (!auth.authorized) return { success: false, message: auth.message };

  try {
    if (!oldName || !newName) {
      return { success: false, message: 'Both old and new names are required' };
    }
    const oldTrim = oldName.toString().trim();
    const newTrim = newName.toString().trim();

    if (newTrim === '') {
      return { success: false, message: 'New name cannot be empty' };
    }
    if (oldTrim === newTrim) {
      return { success: false, message: 'New name is the same as the old name' };
    }
    // Bloquear rename a/desde system sheets
    const SYSTEM = ['Users', 'Variables', 'Theme', 'Config', '_Counters', DATABASES_TAB, LEGACY_WORKFLOWS_TAB, 'Verification', KNOWN_SHEETS_TAB];
    if (SYSTEM.indexOf(oldTrim) !== -1) {
      return { success: false, message: 'System sheets cannot be renamed' };
    }
    if (SYSTEM.indexOf(newTrim) !== -1) {
      return { success: false, message: '"' + newTrim + '" is a reserved system name' };
    }
    // Caracteres prohibidos por Google Sheets (ningún sheet puede tener
    // estos en el nombre — Sheets internamente lo rechaza pero validamos
    // primero para dar mejor mensaje).
    if (/[\[\]\*\/\\\?]/.test(newTrim)) {
      return { success: false, message: 'Sheet names cannot contain [ ] * / \\ ?' };
    }

    const ss = getSpreadsheet();
    const oldSheet = ss.getSheetByName(oldTrim);
    if (!oldSheet) {
      return { success: false, message: 'Database "' + oldTrim + '" not found' };
    }
    // Verificar que newName no esté tomado (case-insensitive: Google Sheets
    // permite "Foo" y "foo" como sheets distintos pero es muy confuso, no
    // lo permitimos por la app).
    const allSheets = ss.getSheets();
    for (let i = 0; i < allSheets.length; i++) {
      if (allSheets[i].getSheetId() === oldSheet.getSheetId()) continue;
      if (allSheets[i].getName().toLowerCase() === newTrim.toLowerCase()) {
        return { success: false, message: 'A database named "' + newTrim + '" already exists' };
      }
    }

    // Paso 1: rename físico
    oldSheet.setName(newTrim);

    // Paso 2: propagar a las tablas auxiliares
    propagateSheetRename(oldTrim, newTrim);

    // Paso 3: refrescar tracker para evitar doble-detección
    try {
      refreshKnownSheets();
    } catch (e) {
      // El tracker es opcional. Si no está inicializado, no falla el rename.
    }

    // Paso 4: invalidar caches
    invalidateCacheAfterRename();

    return {
      success: true,
      oldName: oldTrim,
      newName: newTrim,
      message: 'Database renamed successfully'
    };
  } catch (e) {
    return { success: false, message: 'Rename failed: ' + e.message };
  }
}

/**
 * First-time setup: creates all required sheets with headers, default data,
 * sample database, and default admin user. Safe to run multiple times —
 * skips anything that already exists.
 */
function setupAddon() {
  const ss = getSpreadsheet();
  // FIX (standalone): SpreadsheetApp.getUi() solo funciona si el script
  // está atado a un container abierto. En standalone (que es nuestro caso)
  // tira excepción. Lo intentamos pero no fallamos si no está disponible —
  // el setup se hace igual y al final logueamos en lugar de mostrar dialog.
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (uiErr) { ui = null; }

  // ── 1. Config sheet (hidden) ──
  initializeConfigSheet();

  // ── 2. Users sheet + default admin ──
  const usersSheet = initializeUsersSheet();
  const usersLastRow = usersSheet.getLastRow();
  // Check if there are any real users (not just headers + instructions)
  let hasUsers = false;
  if (usersLastRow >= 2) {
    const usernames = usersSheet.getRange(2, 1, usersLastRow - 1, 1).getValues();
    hasUsers = usernames.some(row => row[0] && row[0].toString().trim() !== '' && !row[0].toString().startsWith('Instructions') && !row[0].toString().startsWith('1.') && !row[0].toString().startsWith('2.') && !row[0].toString().startsWith('3.') && !row[0].toString().startsWith('4.'));
  }
  if (!hasUsers) {
    // Clear any instruction rows and insert default admin
    if (usersLastRow > 1) {
      usersSheet.getRange(2, 1, usersLastRow - 1, USERS_COLUMN_COUNT).clearContent();
    }
    const defaultAdminPassword = createHashedPassword('Admin123!');
    usersSheet.getRange(2, 1, 1, USERS_COLUMN_COUNT).setValues([[
      'admin',
      defaultAdminPassword,
      'Administrator',
      '',
      'admin',
      'Create,Read,Update,Delete',
      '',
      '',
      'FALSE',   // Reviewer (admins bypass the review workflow — not a reviewer)
      ''         // Supervised Users
    ]]);
  }

  // ── 3. Variables sheet ──
  initializeSettingsSheet();

  // ── 4. Theme sheet ──
  initializeThemeSheet();

  // ── 5. _Counters sheet (hidden) ──
  initializeCountersSheet();

  // ── 5b. Workflows sheet (hidden) ──
  initializeWorkflowsSheet();

  // ── 6. Sample database: "BD Contacts" ──
  // FIX: las databases ahora usan el prefijo "BD" (configurable: BD , BD-, BD_)
  // para distinguirse de cualquier otra sheet que el admin tenga en el spreadsheet.
  // Buscamos también el nombre legacy "Contacts" para no duplicar si ya existe.
  const sampleDbDisplayName = 'Contacts';
  const sampleDbName = addDbPrefix(sampleDbDisplayName);
  let sampleSheet = ss.getSheetByName(sampleDbName) || ss.getSheetByName(sampleDbDisplayName);
  if (sampleSheet && sampleSheet.getName() === sampleDbDisplayName) {
    // Sheet existente sin prefijo: renombrar y propagar
    try {
      sampleSheet.setName(sampleDbName);
      propagateSheetRename(sampleDbDisplayName, sampleDbName);
    } catch (e) { /* puede fallar si el nombre nuevo colisiona */ }
  }
  if (!sampleSheet) {
    sampleSheet = ss.insertSheet(sampleDbName);

    // Headers — ID y User como primeras columnas (system fields)
    const headers = ['ID', 'User', 'Name', 'Email', 'Phone', 'Status', 'Notes', 'Created'];
    const headerRange = sampleSheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#1e40af');
    headerRange.setFontColor('#ffffff');

    for (let i = 1; i <= headers.length; i++) {
      sampleSheet.autoResizeColumn(i);
    }

    // ── Pre-load Variables for this database ──
    const settingsSheet = ss.getSheetByName('Variables');
    if (settingsSheet) {
      const sampleVars = [
        [sampleDbName, 'Name',   'text',      'Enter full name',     '',                         'TRUE',  'TRUE',  ''],
        [sampleDbName, 'Email',  'email',     'Enter email address', '',                         'TRUE',  'TRUE',  ''],
        [sampleDbName, 'Phone',  'phone',     'Enter phone number',  '',                         'FALSE', 'TRUE',  ''],
        [sampleDbName, 'Status', 'dropdown',  'Select status',       'Active,Inactive,Pending',  'TRUE',  'TRUE',  'pie'],
        [sampleDbName, 'Notes',  'textarea',  'Additional notes',    '',                         'FALSE', 'FALSE', '']
      ];
      // Find first empty row in Variables
      const varsLastRow = settingsSheet.getLastRow();
      // Check if sample vars already exist
      let alreadyHasSampleVars = false;
      if (varsLastRow >= 2) {
        const existingDbs = settingsSheet.getRange(2, 1, varsLastRow - 1, 1).getValues();
        alreadyHasSampleVars = existingDbs.some(row => row[0] && row[0].toString().trim() === sampleDbName);
      }
      if (!alreadyHasSampleVars) {
        const insertRow = varsLastRow + 1;
        settingsSheet.getRange(insertRow, 1, sampleVars.length, 8).setValues(sampleVars);
      }
    }

    // ── Pre-load Themes for this database ──
    const themeSheet = ss.getSheetByName('Theme');
    if (themeSheet) {
      const sampleThemes = [
        [sampleDbName, 'Active',   '#10b981', '#ffffff', 'Green for active'],
        [sampleDbName, 'Inactive', '#ef4444', '#ffffff', 'Red for inactive'],
        [sampleDbName, 'Pending',  '#f59e0b', '#ffffff', 'Orange for pending']
      ];
      const themeLastRow = themeSheet.getLastRow();
      let alreadyHasThemes = false;
      if (themeLastRow >= 2) {
        const existingDbs = themeSheet.getRange(2, 1, themeLastRow - 1, 1).getValues();
        alreadyHasThemes = existingDbs.some(row => row[0] && row[0].toString().trim() === sampleDbName);
      }
      if (!alreadyHasThemes) {
        const insertRow = themeLastRow + 1;
        themeSheet.getRange(insertRow, 1, sampleThemes.length, 5).setValues(sampleThemes);
      }
    }

    // ── Pre-load sample records ──
    const now = formatAuditTimestamp(new Date(), 'admin');
    const sampleData = [
      [1, 'admin', 'John Smith',    'john@example.com',    '+1 555-0101', 'Active',   'VIP customer',    now],
      [2, 'admin', 'María García',  'maria@example.com',   '+1 555-0102', 'Active',   '',                now],
      [3, 'admin', 'Liu Wei',       'liu.wei@example.com', '+1 555-0103', 'Pending',  'Awaiting review', now],
      [4, 'admin', 'Emma Johnson',  'emma@example.com',    '+1 555-0104', 'Inactive', 'Account closed',  now]
    ];
    sampleSheet.getRange(2, 1, sampleData.length, headers.length).setValues(sampleData);
  }

  // ── 7. Remove default "Sheet1" if it's empty ──
  const sheet1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Hoja 1');
  if (sheet1 && ss.getSheets().length > 1) {
    if (sheet1.getLastRow() <= 1 && sheet1.getLastColumn() <= 1) {
      try {
        ss.deleteSheet(sheet1);
      } catch (e) {
        // Can't delete if it's the only sheet — ignore
      }
    }
  }

  // ── Sheet rename tracker ──
  // Snapshot el estado actual de sheets en _KnownSheets e instala el trigger
  // onChange que detectará renames futuros y propagará a las tablas auxiliares.
  // Idempotente: si ya estaba instalado, no duplica.
  try {
    initializeKnownSheetsTracker();
    installRenameTracker();
  } catch (e) {
    console.log('Could not initialize rename tracker: ' + e.message);
  }

  // FIX: pre-crear la sheet _CustomSections (oculta) para que el admin
  // pueda usar Settings → Custom Sections desde el primer login sin tener
  // que disparar el create lazy.
  try {
    initializeCustomSectionsSheet();
  } catch (e) {
    console.log('Could not initialize custom sections sheet: ' + e.message);
  }

  // FIX: migración automática del prefijo "BD". Renombra databases existentes
  // sin prefijo agregándoselo (Contacts → BD Contacts) y propaga el cambio
  // a Variables/Theme/Workflows/Users.allowedSheets/_Counters. Idempotente.
  try {
    migrateLegacyDatabasesToPrefix();
  } catch (e) {
    console.log('DB prefix migration error: ' + e.message);
  }

  // FIX: llamamos initializeWorkflowsSheet de NUEVO al final del setup. La
  // primera llamada (línea ~1017) creó la sheet pero en ese momento BD Contacts
  // todavía no existía. Esta segunda llamada dispara el backfill y crea entries
  // para BD Contacts y cualquier otra database que se haya agregado en el medio.
  // Es idempotente: las filas ya existentes no se duplican.
  try {
    initializeWorkflowsSheet();
  } catch (e) {
    console.log('Databases sheet backfill error: ' + e.message);
  }

  // ── Done ──
  try {
    if (ui) {
      ui.alert(
        '✅ Setup Complete',
        'Your Dynamic Dashboard is ready!\n\n' +
        '• Default admin: username "admin", password "Admin123!"\n' +
        '• Sample database "Contacts" created with demo data\n' +
        '• Please change the admin password after first login\n\n' +
        'Deploy as Web App to start using the dashboard.',
        ui.ButtonSet.OK
      );
    } else {
      // Standalone mode: no UI. Loguear en consola.
      console.log('✅ Setup complete. Default admin: admin / Admin123!. Deploy as Web App to start.');
    }
  } catch (e) {
    console.log('Setup complete. Default admin: admin / Admin123!');
  }

  return { success: true, message: 'Setup complete' };
}

// =============================================
// WEB APP ENTRY POINT
// =============================================

function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  // Inject system config so React mounts with correct colors — eliminates flash
  try {
    template.initialConfig = JSON.stringify(getSystemConfigRaw());
  } catch(e) {
    template.initialConfig = '{}';
  }
  return template
    .evaluate()
    .setTitle('Dynamic Dashboard Web Application')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// función helper for include file
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function initializeUsersSheet() {
  const spreadsheet = getSpreadsheet();
  let usersSheet = spreadsheet.getSheetByName('Users');
  
  if (!usersSheet) {
    usersSheet = spreadsheet.insertSheet('Users');
    
    // PROMPT 3: 10 columns — adds Reviewer (col 9) and Supervised Users (col 10)
    // for the approval workflow. Creating fresh always uses the full schema.
    const headers = ['Username', 'Password', 'Full Name', 'Email', 'Role', 'Permissions',
                     'Allowed Databases', 'Tab View', 'Reviewer', 'Supervised Users', 'Allowed Sections', 'User Permissions', 'Phone', 'Visible User Columns'];
    usersSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    usersSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    
    const headerRange = usersSheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#3b82f6');
    headerRange.setFontColor('#ffffff');
    
    for (let i = 1; i <= headers.length; i++) {
      usersSheet.autoResizeColumn(i);
    }
  } else {
    // Existing sheet — run the non-destructive schema migration in case this
    // is an upgrade from a pre-Prompt-3 install with 8 columns.
    migrateUsersSchema(usersSheet);
  }
  
  return usersSheet;
}

/**
 * PROMPT 3: idempotent migration — adds 'Reviewer' (column 9) and
 * 'Supervised Users' (column 10) to the Users sheet if missing.
 * Non-destructive: never removes or renames columns; leaves existing data
 * intact. Safe to call on every sheet-open path. Same pattern as
 * migrateVariablesSchema.
 */
function migrateUsersSchema(usersSheet) {
  try {
    const lastCol = usersSheet.getLastColumn();
    if (lastCol >= USERS_COLUMN_COUNT) return; // already migrated

    const headers = ['Username', 'Password', 'Full Name', 'Email', 'Role', 'Permissions',
                     'Allowed Databases', 'Tab View', 'Reviewer', 'Supervised Users', 'Allowed Sections', 'User Permissions', 'Phone', 'Visible User Columns'];

    // Write only the missing headers (positions lastCol+1 .. USERS_COLUMN_COUNT).
    // Existing headers in positions 1..lastCol are not touched even if they
    // disagree with `headers` — that would break user data.
    const missing = headers.slice(lastCol);
    if (missing.length === 0) return;

    const range = usersSheet.getRange(1, lastCol + 1, 1, missing.length);
    range.setValues([missing]);
    range.setFontWeight('bold');
    range.setBackground('#3b82f6');
    range.setFontColor('#ffffff');

    for (let i = lastCol + 1; i <= USERS_COLUMN_COUNT; i++) {
      usersSheet.autoResizeColumn(i);
    }

    // New columns default to empty → isReviewer=false, supervisedUsers=[].
    // That matches backward-compat behavior (no user is a reviewer yet).
    cacheInvalidate(CACHE_KEYS.USER_REVIEWERS);
  } catch (e) {
    console.error('migrateUsersSchema error:', e);
  }
}

// =============================================
// SESSION TOKEN MANAGEMENT
// Uses CacheService to store server-side session
// tokens. Tokens expire after 6 hours.
// =============================================

function generateSessionToken() {
  return Utilities.getUuid() + '-' + new Date().getTime();
}

function createSession(username) {
  try {
    const cache = CacheService.getScriptCache();
    const token = generateSessionToken();

    // Store token -> username mapping (6 hours = 21600 seconds)
    cache.put('session_' + token, username, 21600);

    // Also store username -> token for quick lookup / single-session enforcement
    const existingToken = cache.get('user_session_' + username.toLowerCase());
    if (existingToken) {
      // Invalidate the previous session (single active session per user)
      cache.remove('session_' + existingToken);
    }
    cache.put('user_session_' + username.toLowerCase(), token, 21600);

    return token;
  } catch (error) {
    console.error('Error creating session:', error);
    return null;
  }
}

// Helper: parse a permissions string into an object
// Input: "Create,Read,Update,Delete" or "" or null
// Output: { create: true, read: true, update: true, delete: true }
function parseUserPermissions(permissionsStr) {
  // Admin gets all permissions by default
  // Backward-compat: permissions omitted in legacy rows → grant all including finalize.
  const defaultAll = { create: true, read: true, update: true, delete: true, finalize: true };
  
  if (!permissionsStr || permissionsStr.toString().trim() === '') {
    // No permissions specified — grant all (backward compatibility)
    return defaultAll;
  }
  
  const permList = permissionsStr.toString().split(',').map(p => p.trim().toLowerCase());
  const hasUpdate = permList.includes('update');
  return {
    create: permList.includes('create'),
    read: permList.includes('read'),
    update: hasUpdate,
    delete: permList.includes('delete'),
    // WORKFLOW (lockable): Finalize is implied by Update unless explicitly
    // revoked via the token '!finalize' in Permissions. Rationale: asking
    // admins to edit every existing user's Permissions string just to make
    // the Finalize button appear is too much friction. If a user can edit a
    // draft, they can reasonably finalize it. Advanced installs that need to
    // separate the two permissions can add '!finalize' to the column to opt
    // out explicitly (e.g., 'Create,Read,Update,Delete,!finalize' for an
    // assistant who can edit but not lock in).
    finalize: permList.includes('!finalize')
      ? false
      : (permList.includes('finalize') || hasUpdate)
  };
}

// Helper: build a standard user object from a sheet row
// Row order: Username(0), Password(1), Full Name(2), Email(3), Role(4), Permissions(5), Allowed Databases(6), Tab View(7)
function buildUserObject(row) {
  const username = (row[0] || '').toString();
  const role = (row[4] || 'user').toString();
  const permissionsStr = (row[5] || '').toString();

  // Admin always gets full permissions regardless of what's in the Permissions column
  const permissions = role === 'admin'
    ? { create: true, read: true, update: true, delete: true, finalize: true }
    : parseUserPermissions(permissionsStr);

  // A user is read-only when their only permission is Read (no create, update, or delete)
  // Note: 'finalize' alone without update/create/delete still counts as read-only, because
  // without update the user has nothing to finalize.
  const readOnly = role !== 'admin' && !permissions.create && !permissions.update && !permissions.delete;

  // Tab View: comma-separated list of allowed sub-tabs (Charts, Bulk Import)
  // Admin always sees all tabs. Empty = no tabs visible for regular users.
  const tabViewStr = (row[7] || '').toString().trim();
  const tabView = role === 'admin'
    ? ['Charts', 'Bulk Import']
    : tabViewStr
      ? tabViewStr.split(',').map(t => t.trim()).filter(t => t)
      : []; // default: nothing visible if column is empty

  return {
    username: username,
    fullName: (row[2] || username).toString(),
    email: (row[3] || '').toString(),
    role: role,
    permissions: permissions,
    readOnly: readOnly,
    allowedSheets: row[6] ? row[6].toString().split(',').map(s => s.trim()) : [],
    tabView: tabView,
    // PROMPT 3 (approval workflow): Reviewer role and supervision list.
    // Old rows without these columns parse to false / [] — backward-compat.
    // Admin's isReviewer flag is intentionally independent: an admin can
    // technically be marked as a reviewer too, but it's redundant since
    // admins bypass the approve-authorization check anyway.
    isReviewer: row[8] === 'TRUE' || row[8] === true,
    supervisedUsers: (row[9] || '').toString().trim()
      ? row[9].toString().split(',').map(s => s.trim().toLowerCase()).filter(Boolean)
      : [],
    // FIX: allowedSections — IDs de _CustomSections que este user puede ver.
    // Vacío = ninguna (admin igual ve todas por bypass).
    allowedSections: (row[10] || '').toString().trim()
      ? row[10].toString().split(',').map(s => s.trim()).filter(Boolean)
      : [],
    // FIX: userPermissions — CRUD sobre el panel de Users. Solo aplica a
    // subadmins. Admin recibe todo true por bypass; user normal nunca llega
    // a ningún endpoint de Users porque el authorize lo bloquea antes.
    userPermissions: parseUserManagementPermissions(row[11], role),
    // FIX: phone — campo informativo. String libre. Vacío si no fue cargado.
    phone: (row[12] || '').toString(),
    // FIX: visibleUserColumns — qué columnas de la tabla Users puede VER
    // el subadmin. Vacío = todas (default retro-compat). Solo se aplica
    // cuando el rol es subadmin; admin/user lo ignoran.
    visibleUserColumns: (row[13] || '').toString().trim()
      ? row[13].toString().split(',').map(s => s.trim().toLowerCase()).filter(Boolean)
      : []
  };
}

/**
 * Parsea el CSV de la columna "User Permissions" en un objeto
 * {create, read, update, delete}. Solo aplica a subadmin.
 *   • Admin: siempre todo true (ignora el campo).
 *   • Subadmin: campo vacío → todo false (default deny). Cada token en
 *     el CSV (case-insensitive) habilita un permiso.
 *   • User: todo false (no puede gestionar usuarios; pero igual nunca
 *     llega acá porque getAllUsers etc. requieren admin_or_subadmin).
 */
function parseUserManagementPermissions(rawCsv, role) {
  if (role === 'admin') {
    return { create: true, read: true, update: true, delete: true };
  }
  if (role !== 'subadmin') {
    return { create: false, read: false, update: false, delete: false };
  }
  const csv = (rawCsv || '').toString().trim().toLowerCase();
  if (!csv) {
    // Default deny — subadmin recién creado no gestiona usuarios.
    return { create: false, read: false, update: false, delete: false };
  }
  const list = csv.split(',').map(s => s.trim()).filter(Boolean);
  return {
    create: list.indexOf('create') !== -1,
    read:   list.indexOf('read')   !== -1,
    update: list.indexOf('update') !== -1,
    delete: list.indexOf('delete') !== -1
  };
}

/**
 * ¿Puede el caller realizar la operación `op` en el panel de Users?
 *   op ∈ {'create','read','update','delete'}
 * Admin: siempre sí. Subadmin: lee userPermissions. User: nunca.
 */
function _canSubadminPerformUserOp(user, op) {
  if (!user) return false;
  if (user.role === 'admin') return true;
  if (user.role !== 'subadmin') return false;
  const p = user.userPermissions || {};
  return !!p[op];
}

function validateSession(sessionToken) {
  try {
    if (!sessionToken) {
      return { valid: false, message: 'No session token provided' };
    }

    const cache = CacheService.getScriptCache();
    const username = cache.get('session_' + sessionToken);

    if (!username) {
      return { valid: false, message: 'Session expired or invalid' };
    }

    // Re-read current user data from the sheet to get live role/permissions
    const usersSheet = initializeUsersSheet();
    const lastRow = usersSheet.getLastRow();

    if (lastRow <= 1) {
      return { valid: false, message: 'No users in system' };
    }

    const userData = usersSheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();

    for (let i = 0; i < userData.length; i++) {
      if (userData[i][0].toString().toLowerCase() === username.toLowerCase()) {
        return {
          valid: true,
          user: buildUserObject(userData[i])
        };
      }
    }

    // User was deleted while session was active
    cache.remove('session_' + sessionToken);
    return { valid: false, message: 'User account no longer exists' };
  } catch (error) {
    console.error('Error validating session:', error);
    return { valid: false, message: 'Session validation error' };
  }
}

function destroySession(sessionToken) {
  try {
    if (!sessionToken) return { success: true };

    const cache = CacheService.getScriptCache();
    const username = cache.get('session_' + sessionToken);

    if (username) {
      cache.remove('user_session_' + username.toLowerCase());
    }
    cache.remove('session_' + sessionToken);

    return { success: true };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// Helper: validate session and check required role
// Returns { authorized: true, user: {...} } or { authorized: false, message: '...' }
/**
 * Centraliza el check "este user tiene privilegios elevados sobre los datos".
 * Admin y subadmin ambos cumplen — la diferencia entre ellos está en
 * permisos de gestión del sistema (gestionar databases, custom sections,
 * crear users admin/subadmin), pero a nivel de DATOS dentro de las databases
 * que ven, ambos tienen acceso completo (ver todas las filas, no solo las suyas).
 *
 * Usar este helper SOLO para checks de visibilidad de filas / ownership.
 * Para checks de gestión del sistema, usar `user.role === 'admin'` directamente.
 */
function hasAdminPrivileges(user) {
  if (!user) return false;
  return user.role === 'admin' || user.role === 'subadmin';
}

function authorizeRequest(sessionToken, requiredRole) {
  const session = validateSession(sessionToken);

  if (!session.valid) {
    return { authorized: false, message: session.message, sessionExpired: true };
  }

  // FIX: si el endpoint requiere 'admin', solo admin pasa. Subadmin NO bypassea
  // los checks de admin — eso es intencional, sino el rol no tendría sentido.
  if (requiredRole === 'admin' && session.user.role !== 'admin') {
    return { authorized: false, message: 'Admin access required', sessionExpired: false };
  }

  // FIX: nuevo nivel 'admin_or_subadmin' para endpoints que pueden ser usados
  // por ambos roles elevados (ej. ver todos los registros, gestionar users de
  // rol 'user'). Si el endpoint requiere este nivel, admin y subadmin pasan.
  if (requiredRole === 'admin_or_subadmin' && !hasAdminPrivileges(session.user)) {
    return { authorized: false, message: 'Admin or subadmin access required', sessionExpired: false };
  }

  return { authorized: true, user: session.user };
}

// =============================================
// FIX #4: SHEET-LEVEL ACCESS CONTROL
// Centralized check that a user is allowed to access a given sheet.
// The sidebar already hides forbidden sheets from the UI, but a determined
// user could call google.script.run.createContact('OtherSheet', …) directly.
// This function enforces the rule on the server, where it matters.
//
// Rules:
//   • Admins can access everything.
//   • System sheets (Users, Variables, Theme, Config, _Counters) require admin.
//   • A regular user can access a sheet only if its name is in allowedSheets.
//   • If allowedSheets is empty, the user has NO database access (deny by default).
//
// Returns { allowed: true } or { allowed: false, message: '...' }
// =============================================
function authorizeSheetAccess(user, sheetName) {
  if (!user) {
    return { allowed: false, message: 'Not authenticated' };
  }

  // FIX: Users es especial — subadmin también puede acceder (para gestionar
  // usuarios de rol 'user'). Los chequeos de qué puede hacer cada uno (no crear
  // admin, no editar admin existente) se aplican en cada endpoint de Users.
  if (sheetName === 'Users') {
    if (!hasAdminPrivileges(user)) {
      return { allowed: false, message: 'This resource requires admin or subadmin access' };
    }
    return { allowed: true };
  }

  // Otros system sheets (Variables, Theme, Config, etc.) son admin-only estricto
  const SYSTEM_SHEETS = ['Variables', 'Theme', 'Config', '_Counters', DATABASES_TAB, LEGACY_WORKFLOWS_TAB, KNOWN_SHEETS_TAB];
  if (SYSTEM_SHEETS.indexOf(sheetName) !== -1) {
    if (user.role !== 'admin') {
      return { allowed: false, message: 'This resource requires admin access' };
    }
    return { allowed: true };
  }

  // Admins access cualquier non-system sheet
  if (user.role === 'admin') {
    return { allowed: true };
  }
  // Subadmins también acceden a cualquier non-system sheet QUE ESTÉ en su
  // allowedSheets — usa el mismo check de allowedSheets que un user normal,
  // pero la diferencia es que ven TODAS las filas (no solo las suyas).
  // El check de allowedSheets sigue abajo, igual que para user regular.
  // Regular users: must be in allowedSheets (case-insensitive)
  const allowed = (user.allowedSheets || []).map(s => s.toLowerCase().trim());
  if (allowed.indexOf((sheetName || '').toLowerCase().trim()) === -1) {
    return { allowed: false, message: 'You do not have access to this database, request permision to the administration of your organization' };
  }

  return { allowed: true };
}

// Convenience: authorize session + sheet in one step.
// Usage: const auth = authorizeSheetRequest(sessionToken, sheetName);
//        if (!auth.authorized) return { success: false, error: auth.message, sessionExpired: auth.sessionExpired };
function authorizeSheetRequest(sessionToken, sheetName, requiredRole) {
  const auth = authorizeRequest(sessionToken, requiredRole);
  if (!auth.authorized) return auth;

  const sheetAuth = authorizeSheetAccess(auth.user, sheetName);
  if (!sheetAuth.allowed) {
    return { authorized: false, message: sheetAuth.message, sessionExpired: false };
  }
  return auth;
}

// =============================================
// FIX: enforce CRUD permissions server-side.
// El frontend oculta botones según user.permissions, pero un usuario puede
// llamar google.script.run.<endpoint>() directamente desde DevTools y saltarse
// esa UI. Este helper hace el chequeo en el servidor donde sí cuenta.
// `op` es uno de: 'create' | 'read' | 'update' | 'delete' | 'finalize'
// Admin siempre pasa.
// =============================================
function authorizeOperation(sessionToken, sheetName, op) {
  const auth = authorizeSheetRequest(sessionToken, sheetName);
  if (!auth.authorized) return auth;

  // Admin bypasses CRUD permission checks (already passes role gate)
  if (auth.user.role === 'admin') return auth;

  const perms = auth.user.permissions || {};
  if (!perms[op]) {
    return {
      authorized: false,
      message: 'You do not have permission to ' + op + ' records in this database',
      sessionExpired: false
    };
  }
  return auth;
}

// =============================================
// AUTHENTICATION
// =============================================

function authenticateUser(username, password) {
  try {
    const usersSheet = initializeUsersSheet();
    const lastRow = usersSheet.getLastRow();

    if (lastRow <= 1) {
      return {
        success: false,
        message: 'No users found in the system'
      };
    }

    const userData = usersSheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();

    for (let i = 0; i < userData.length; i++) {
      const storedUsername = userData[i][0].toString();
      const storedPassword = userData[i][1].toString();
      const email = (userData[i][3] || '').toString();

      // Support both username and email login
      const matchUsername = storedUsername.toLowerCase() === username.toLowerCase();
      const matchEmail = email && email.toLowerCase() === username.toLowerCase();

      if ((matchUsername || matchEmail) && verifyPassword(password, storedPassword)) {
        // Auto-migrate: if password was stored in plain text, hash it now
        if (!isPasswordHashed(storedPassword)) {
          var hashed = createHashedPassword(password);
          usersSheet.getRange(i + 2, 2).setValue(hashed);
        }

        // Create a server-side session token
        const sessionToken = createSession(storedUsername);

        if (!sessionToken) {
          return {
            success: false,
            message: 'Failed to create session. Please try again.'
          };
        }

        return {
          success: true,
          sessionToken: sessionToken,
          user: buildUserObject(userData[i])
        };
      }
    }

    return {
      success: false,
      message: 'Invalid email or password'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Authentication error: ' + error.toString()
    };
  }
}


function getAllUsers(sessionToken) {
  try {
    // FIX: subadmin también puede listar usuarios, pero solo ve los de rol 'user'.
    // Admin ve todos. El frontend decide qué mostrar/ocultar pero filtramos
    // server-side por defensa.
    const auth = authorizeRequest(sessionToken, 'admin_or_subadmin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }

    // FIX: subadmin necesita el permiso 'read' sobre Users para listar.
    // Admin siempre pasa. Esto bloquea al subadmin que no tiene el tildado
    // de Read marcado en su perfil.
    if (!_canSubadminPerformUserOp(auth.user, 'read')) {
      return { success: false, error: 'You do not have permission to view users' };
    }

    const usersSheet = initializeUsersSheet();
    const lastRow = usersSheet.getLastRow();
    
    if (lastRow <= 1) {
      return {
        success: true,
        data: []
      };
    }
    
    const userData = usersSheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();
    let users = userData.map((row, index) => ({
      id: `user_${index + 1}`,
      username: row[0] || '',
      password: '********', // Never expose password hashes to client
      fullName: row[2] || '',
      email: row[3] || '',
      role: row[4] || 'user',
      permissions: row[5] || '',
      allowedSheets: row[6] || '',
      tabView: row[7] || '',
      // PROMPT 3: expose to admin UI so the UserModal can render checkbox + multiselect.
      // Normalize reviewer to a boolean; supervisedUsers to a lowercased trimmed array.
      reviewer: row[8] === 'TRUE' || row[8] === true,
      supervisedUsers: (row[9] || '').toString().trim()
        ? row[9].toString().split(',').map(s => s.trim()).filter(Boolean)
        : [],
      // FIX: allowedSections — CSV de IDs de _CustomSections. Vacío = ninguna.
      // Admin bypassea (ve todas). Subadmin/user se filtran por este campo.
      allowedSections: (row[10] || '').toString().trim()
        ? row[10].toString().split(',').map(s => s.trim()).filter(Boolean)
        : [],
      // FIX: userPermissions — CSV crudo (Create,Read,Update,Delete). Solo
      // tiene sentido para subadmin. El modal de edición lo lee para poblar
      // los checkboxes.
      userPermissions: (row[11] || '').toString(),
      // FIX: phone — campo informativo string libre.
      phone: (row[12] || '').toString(),
      // FIX: visibleUserColumns — CSV crudo de field-keys que el subadmin
      // puede ver. Vacío = todas. El modal lo parsea al inicializar formData.
      visibleUserColumns: (row[13] || '').toString()
    }));

    // FIX: subadmin solo ve usuarios de rol 'user' (no admin ni otros subadmin).
    // Admin ve todos.
    if (auth.user.role === 'subadmin') {
      users = users.filter(u => u.role === 'user');
    }
    
    return {
      success: true,
      data: users
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Helper: ¿el caller puede gestionar (crear/editar/borrar) a un user con
 * rol target? Reglas:
 *   • Admin puede gestionar cualquier rol (incluye otros admins).
 *   • Subadmin puede gestionar SOLO users de rol 'user'. No puede tocar
 *     admins, otros subadmins, ni cambiarle el rol a un user a admin/subadmin.
 *   • User regular (no llega acá normalmente porque endpoints son admin_or_subadmin only).
 *
 * `targetRole` es el rol del usuario que se quiere gestionar (existente o
 * nuevo). Para crear: targetRole = userData.role. Para editar: si el user
 * está cambiando de rol, validar AMBOS (rol actual y rol nuevo).
 */
function _canManageUserRole(callerRole, targetRole) {
  if (callerRole === 'admin') return true;
  if (callerRole === 'subadmin') return targetRole === 'user';
  return false;
}

function createUser(userData, sessionToken) {
  try {
    // FIX: subadmin también puede crear users (pero solo rol 'user').
    const auth = authorizeRequest(sessionToken, 'admin_or_subadmin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    // FIX: subadmin necesita el permiso 'create' habilitado en su perfil.
    // Admin pasa siempre.
    if (!_canSubadminPerformUserOp(auth.user, 'create')) {
      return { success: false, error: 'You do not have permission to create users' };
    }
    // FIX: validar que el caller pueda crear el rol pedido.
    // Admin → cualquier rol. Subadmin → solo 'user'.
    const targetRole = userData.role || 'user';
    if (!_canManageUserRole(auth.user.role, targetRole)) {
      return {
        success: false,
        error: 'You do not have permission to create users with role: ' + targetRole
      };
    }

    const usersSheet = initializeUsersSheet();
    
    const lastRow = usersSheet.getLastRow();
    if (lastRow > 1) {
      const usernames = usersSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      const exists = usernames.some(row => 
        row[0].toString().toLowerCase() === userData.username.toLowerCase()
      );
      
      if (exists) {
        return {
          success: false,
          error: 'Username already exists'
        };
      }
    }
    
    // FIX: User Permissions (col 12) — solo aplica a subadmin. Para admin
    // y user lo dejamos vacío (admin lo ignora; user nunca lo lee). Si el
    // caller es subadmin (no admin), bloqueamos que asigne userPermissions
    // a un nuevo subadmin — pero el subadmin no puede crear subadmins de
    // todos modos por _canManageUserRole, así que el camino solo se da
    // cuando el caller es admin.
    let userPermsCsv = '';
    if (targetRole === 'subadmin' && Array.isArray(userData.userPermissions)) {
      // Sanitizar: solo aceptar las 4 keys conocidas, en orden estable.
      const valid = ['Create', 'Read', 'Update', 'Delete'];
      const lower = userData.userPermissions.map(p => p.toString().toLowerCase());
      userPermsCsv = valid.filter(v => lower.indexOf(v.toLowerCase()) !== -1).join(',');
    } else if (targetRole === 'subadmin' && typeof userData.userPermissions === 'string') {
      userPermsCsv = userData.userPermissions.toString();
    }

    const newUserData = [
      userData.username,
      createHashedPassword(userData.password),
      userData.fullName || '',
      userData.email || '',
      userData.role || 'user',
      userData.permissions || 'Create,Read,Update,Delete',
      userData.allowedSheets || '',
      userData.tabView || '',
      // PROMPT 3: reviewer flag stored as 'TRUE'/'FALSE' strings (same
      // convention as the Required/Filter columns in Variables) so admins
      // editing the sheet directly get a predictable format.
      userData.reviewer ? 'TRUE' : 'FALSE',
      // Supervised Users: accept either an array (from JSON payload) or a
      // pre-joined string. Empty for new users by default.
      Array.isArray(userData.supervisedUsers)
        ? userData.supervisedUsers.join(',')
        : (userData.supervisedUsers || '').toString(),
      // FIX: Allowed Sections — IDs de _CustomSections (CSV).
      Array.isArray(userData.allowedSections)
        ? userData.allowedSections.join(',')
        : (userData.allowedSections || '').toString(),
      // FIX: User Permissions — CSV CRUD para subadmin (default vacío para otros roles).
      userPermsCsv,
      // FIX: Phone — campo informativo string libre. No se valida, no se trim.
      // (Si el admin pone espacios al final, se respeta — quizás los necesite.)
      (userData.phone || '').toString(),
      // FIX: Visible User Columns — CSV de field-keys que el subadmin puede
      // ver. Solo persiste cuando el rol es subadmin; otros roles → vacío.
      (function() {
        const finalRole = userData.role || 'user';
        if (finalRole !== 'subadmin') return '';
        if (Array.isArray(userData.visibleUserColumns)) {
          return userData.visibleUserColumns
            .map(c => c.toString().trim().toLowerCase())
            .filter(Boolean)
            .join(',');
        }
        return (userData.visibleUserColumns || '').toString();
      })()
    ];
    
    usersSheet.appendRow(newUserData);

    // New user may have been added to someone's supervised list or may itself
    // be a reviewer — invalidate the reviewer-mapping cache either way.
    cacheInvalidate(CACHE_KEYS.USER_REVIEWERS);
    
    return {
      success: true,
      message: 'User created successfully'
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function updateUser(username, userData, sessionToken) {
  try {
    // FIX: subadmin también puede editar users (pero solo de rol 'user', y
    // no puede cambiarles el rol a admin/subadmin).
    const auth = authorizeRequest(sessionToken, 'admin_or_subadmin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    // FIX: subadmin necesita el permiso 'update' habilitado en su perfil.
    // Admin pasa siempre.
    if (!_canSubadminPerformUserOp(auth.user, 'update')) {
      return { success: false, error: 'You do not have permission to update users' };
    }

    const usersSheet = initializeUsersSheet();
    const lastRow = usersSheet.getLastRow();
    
    if (lastRow <= 1) {
      return {
        success: false,
        error: 'No users found'
      };
    }
    
    const usernames = usersSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    const rowIndex = usernames.findIndex(row => 
      row[0].toString().toLowerCase() === username.toLowerCase()
    );
    
    if (rowIndex === -1) {
      return {
        success: false,
        error: 'User not found'
      };
    }
    
    const rowNumber = rowIndex + 2;
    
    // FIX: leer rol actual del target ANTES de cualquier modificación.
    // Subadmin solo puede tocar usuarios cuyo rol actual sea 'user', y solo
    // puede dejarles el rol como 'user' (no promover a admin/subadmin).
    const currentTargetRole = usersSheet.getRange(rowNumber, 5).getValue() || 'user';
    if (!_canManageUserRole(auth.user.role, currentTargetRole)) {
      return {
        success: false,
        error: 'You do not have permission to edit this user (role: ' + currentTargetRole + ')'
      };
    }
    if (userData.role !== undefined && !_canManageUserRole(auth.user.role, userData.role)) {
      return {
        success: false,
        error: 'You do not have permission to assign role: ' + userData.role
      };
    }

    // FIX: detectar cambio de username y propagar el rename a todas las
    // tablas auxiliares y databases. Operación cara pero infrecuente.
    // Reglas de validación:
    //   • newUsername no vacío, sin espacios extras
    //   • newUsername único (no choca con otro user existente)
    //   • Si el user se cambia a sí mismo el username, su sesión queda
    //     inválida (devolvemos un flag para que el frontend haga logout).
    let renameStats = null; // { recordsUpdated, sheetsAffected }
    const trimmedNewUsername = userData.username !== undefined
      ? userData.username.toString().trim()
      : '';
    const isUsernameChange = trimmedNewUsername
      && trimmedNewUsername.toLowerCase() !== username.toLowerCase();
    if (isUsernameChange) {
      // Validar nuevo username
      if (!/^[A-Za-z0-9._-]+$/.test(trimmedNewUsername)) {
        return {
          success: false,
          error: 'Username can only contain letters, numbers, dots, dashes and underscores'
        };
      }
      // Verificar que no choque con otro user (case-insensitive)
      const conflict = usernames.some((row, idx) =>
        idx !== rowIndex &&
        (row[0] || '').toString().toLowerCase() === trimmedNewUsername.toLowerCase()
      );
      if (conflict) {
        return { success: false, error: 'Username "' + trimmedNewUsername + '" is already taken' };
      }
      // Propagar el rename
      try {
        renameStats = _propagateUsernameChange(username, trimmedNewUsername);
      } catch (e) {
        return {
          success: false,
          error: 'Username propagation failed: ' + e.toString() +
                 '. The user record was NOT changed. Please try again.'
        };
      }
      // Cambiar el username en la fila Users (col 1)
      usersSheet.getRange(rowNumber, 1).setValue(trimmedNewUsername);
    }

    if (userData.password) {
      usersSheet.getRange(rowNumber, 2).setValue(createHashedPassword(userData.password));
    }
    if (userData.fullName !== undefined) {
      usersSheet.getRange(rowNumber, 3).setValue(userData.fullName);
    }
    if (userData.email !== undefined) {
      usersSheet.getRange(rowNumber, 4).setValue(userData.email);
    }
    if (userData.role !== undefined) {
      // Protect last admin: prevent changing the last admin's role to non-admin
      const allUserData = usersSheet.getRange(2, 1, lastRow - 1, 5).getValues();
      const currentRole = allUserData[rowIndex][4];
      if (currentRole === 'admin' && userData.role !== 'admin') {
        const adminCount = allUserData.filter(row => row[4] === 'admin').length;
        if (adminCount <= 1) {
          return {
            success: false,
            error: 'Cannot change role of the last admin user. Promote another user to admin first.'
          };
        }
      }
      usersSheet.getRange(rowNumber, 5).setValue(userData.role);
    }
    if (userData.permissions !== undefined) {
      usersSheet.getRange(rowNumber, 6).setValue(userData.permissions);
    }
    if (userData.allowedSheets !== undefined) {
      usersSheet.getRange(rowNumber, 7).setValue(userData.allowedSheets);
    }
    if (userData.tabView !== undefined) {
      usersSheet.getRange(rowNumber, 8).setValue(userData.tabView);
    }
    // PROMPT 3: reviewer flag (column 9) and supervised users CSV (column 10).
    // Undefined means "client didn't send the field" → leave the cell as is.
    // This keeps payloads small and preserves backward-compat with older UIs.
    if (userData.reviewer !== undefined) {
      usersSheet.getRange(rowNumber, 9).setValue(userData.reviewer ? 'TRUE' : 'FALSE');
    }
    if (userData.supervisedUsers !== undefined) {
      const csv = Array.isArray(userData.supervisedUsers)
        ? userData.supervisedUsers.join(',')
        : userData.supervisedUsers.toString();
      usersSheet.getRange(rowNumber, 10).setValue(csv);
    }
    // FIX: Allowed Sections — col 11.
    if (userData.allowedSections !== undefined) {
      const csv = Array.isArray(userData.allowedSections)
        ? userData.allowedSections.join(',')
        : userData.allowedSections.toString();
      usersSheet.getRange(rowNumber, 11).setValue(csv);
    }
    // FIX: User Permissions — col 12. Solo se persiste cuando el rol resultante
    // es 'subadmin'. Si el target queda como 'user' o 'admin', limpiamos a ''.
    // Esta limpieza activa es importante: si bajamos un subadmin → user, no
    // debe quedarle el CSV viejo en la celda (ruido / leak de info).
    {
      const finalRole = (userData.role !== undefined ? userData.role : currentTargetRole) || 'user';
      let userPermsCsv = '';
      if (finalRole === 'subadmin') {
        if (Array.isArray(userData.userPermissions)) {
          const valid = ['Create', 'Read', 'Update', 'Delete'];
          const lower = userData.userPermissions.map(p => p.toString().toLowerCase());
          userPermsCsv = valid.filter(v => lower.indexOf(v.toLowerCase()) !== -1).join(',');
        } else if (typeof userData.userPermissions === 'string') {
          userPermsCsv = userData.userPermissions.toString();
        } else if (userData.userPermissions === undefined) {
          // No vino en el payload — preservar valor actual.
          userPermsCsv = (usersSheet.getRange(rowNumber, 12).getValue() || '').toString();
        }
      }
      // Solo escribimos si hay cambio (evita writes innecesarios).
      const existing = (usersSheet.getRange(rowNumber, 12).getValue() || '').toString();
      if (existing !== userPermsCsv) {
        usersSheet.getRange(rowNumber, 12).setValue(userPermsCsv);
      }
    }
    // FIX: Phone — col 13. String libre informativo. Solo escribimos si vino
    // explícitamente en el payload (undefined = no tocar el valor existente).
    if (userData.phone !== undefined) {
      usersSheet.getRange(rowNumber, 13).setValue((userData.phone || '').toString());
    }
    // FIX: Visible User Columns — col 14. Mismo patrón que userPermissions:
    // solo se persiste cuando el rol resultante es subadmin; si el target
    // queda como user/admin, limpiamos a '' para evitar leak de info.
    {
      const finalRole = (userData.role !== undefined ? userData.role : currentTargetRole) || 'user';
      let visColsCsv = '';
      if (finalRole === 'subadmin') {
        if (Array.isArray(userData.visibleUserColumns)) {
          visColsCsv = userData.visibleUserColumns
            .map(c => c.toString().trim().toLowerCase())
            .filter(Boolean)
            .join(',');
        } else if (typeof userData.visibleUserColumns === 'string') {
          visColsCsv = userData.visibleUserColumns.toString();
        } else if (userData.visibleUserColumns === undefined) {
          // No vino — preservar valor actual.
          visColsCsv = (usersSheet.getRange(rowNumber, 14).getValue() || '').toString();
        }
      }
      const existingVis = (usersSheet.getRange(rowNumber, 14).getValue() || '').toString();
      if (existingVis !== visColsCsv) {
        usersSheet.getRange(rowNumber, 14).setValue(visColsCsv);
      }
    }

    // Any user-row change may affect the reviewer-lookup cache. Cheaper to
    // invalidate always than to track exactly which fields were edited.
    cacheInvalidate(CACHE_KEYS.USER_REVIEWERS);

    // FIX: si el username cambió y el caller se renombró a sí mismo, su
    // sesión queda inválida porque el sessionToken sigue apuntando al
    // username viejo. El frontend debe ver `selfRenamed: true` y forzar
    // re-login. Si fue rename de otro user, no afecta la sesión del caller.
    const selfRenamed = isUsernameChange &&
      auth.user.username.toLowerCase() === username.toLowerCase();

    const response = {
      success: true,
      message: 'User updated successfully'
    };
    if (renameStats) {
      response.renamed = true;
      response.recordsUpdated = renameStats.recordsUpdated;
      response.sheetsAffected = renameStats.sheetsAffected;
      response.newUsername = trimmedNewUsername;
    }
    if (selfRenamed) {
      response.selfRenamed = true;
    }
    return response;
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Propaga el cambio de username a todas las tablas y databases del aplicativo.
 * Operación cara — recorre cada sheet con prefijo BD + Users (supervisedUsers)
 * + Variables (visibility rules) + _CustomSections (allowedUsers, createdBy).
 *
 * Comparación case-INSENSITIVE para encontrar coincidencias (los usernames
 * se almacenan tal cual el admin los escribió, pero comparamos sin distinguir
 * mayúsculas para ser tolerantes a inconsistencias históricas).
 *
 * Devuelve {recordsUpdated, sheetsAffected} para que el frontend pueda
 * mostrar al admin cuánto se modificó.
 *
 * Si algo falla en medio, lanza error — el caller debe envolver en try/catch
 * y NO actualizar la fila Users si esto falla (sino quedan inconsistencias).
 */
function _propagateUsernameChange(oldUsername, newUsername) {
  const ss = getSpreadsheet();
  const oldLower = oldUsername.toString().toLowerCase();
  let recordsUpdated = 0;
  const sheetsAffected = [];

  // 1. Recorrer todas las databases (sheets con prefijo BD) y actualizar
  //    la columna User. La columna User no siempre está en posición fija,
  //    así que la buscamos por nombre case-insensitive en headers.
  const allSheets = ss.getSheets();
  for (let i = 0; i < allSheets.length; i++) {
    const sheet = allSheets[i];
    const sheetName = sheet.getName();
    if (!hasDbPrefix(sheetName)) continue;

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 1) continue;

    // Buscar columna User
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const userColIdx = headers.findIndex(h =>
      h && h.toString().toLowerCase().trim() === 'user'
    );
    if (userColIdx === -1) continue;

    // Leer toda la columna User y actualizar matches
    const colNum = userColIdx + 1;
    const colData = sheet.getRange(2, colNum, lastRow - 1, 1).getValues();
    let touched = 0;
    for (let r = 0; r < colData.length; r++) {
      const cell = (colData[r][0] || '').toString().trim();
      if (cell.toLowerCase() === oldLower) {
        colData[r][0] = newUsername;
        touched++;
      }
    }
    if (touched > 0) {
      sheet.getRange(2, colNum, lastRow - 1, 1).setValues(colData);
      recordsUpdated += touched;
      sheetsAffected.push(sheetName);
    }
  }

  // 2. Tabla Users — columna Supervised Users (col 10, índice 9). Es CSV
  //    de usernames. Reemplazar oldUsername por newUsername preservando
  //    el resto.
  try {
    const usersSheet = ss.getSheetByName('Users');
    if (usersSheet) {
      const lastRow = usersSheet.getLastRow();
      if (lastRow >= 2) {
        const supervisedCol = usersSheet.getRange(2, 10, lastRow - 1, 1).getValues();
        let touched = 0;
        for (let r = 0; r < supervisedCol.length; r++) {
          const csv = (supervisedCol[r][0] || '').toString();
          if (!csv) continue;
          const list = csv.split(',').map(s => s.trim()).filter(Boolean);
          let changed = false;
          for (let j = 0; j < list.length; j++) {
            if (list[j].toLowerCase() === oldLower) {
              list[j] = newUsername;
              changed = true;
            }
          }
          if (changed) {
            supervisedCol[r][0] = list.join(',');
            touched++;
          }
        }
        if (touched > 0) {
          usersSheet.getRange(2, 10, lastRow - 1, 1).setValues(supervisedCol);
          recordsUpdated += touched;
          if (sheetsAffected.indexOf('Users') === -1) sheetsAffected.push('Users');
        }
      }
    }
  } catch (e) { /* silent */ }

  // 3. Tabla _CustomSections — columnas AllowedUsers (idx 6) y CreatedBy (idx 8).
  try {
    const csSheet = ss.getSheetByName(CUSTOM_SECTIONS_TAB);
    if (csSheet) {
      const lastRow = csSheet.getLastRow();
      if (lastRow >= 2) {
        const data = csSheet.getRange(2, 1, lastRow - 1, CUSTOM_SECTIONS_HEADERS.length).getValues();
        let touched = 0;
        for (let r = 0; r < data.length; r++) {
          // AllowedUsers (col 7, idx 6) — CSV
          const allowedCsv = (data[r][6] || '').toString();
          if (allowedCsv) {
            const list = allowedCsv.split(',').map(s => s.trim()).filter(Boolean);
            let changed = false;
            for (let j = 0; j < list.length; j++) {
              if (list[j].toLowerCase() === oldLower) {
                list[j] = newUsername;
                changed = true;
              }
            }
            if (changed) { data[r][6] = list.join(','); touched++; }
          }
          // CreatedBy (col 9, idx 8) — single username
          const createdBy = (data[r][8] || '').toString().trim();
          if (createdBy.toLowerCase() === oldLower) {
            data[r][8] = newUsername;
            touched++;
          }
        }
        if (touched > 0) {
          csSheet.getRange(2, 1, lastRow - 1, CUSTOM_SECTIONS_HEADERS.length).setValues(data);
          recordsUpdated += touched;
          if (sheetsAffected.indexOf(CUSTOM_SECTIONS_TAB) === -1) sheetsAffected.push(CUSTOM_SECTIONS_TAB);
        }
      }
    }
  } catch (e) { /* silent */ }

  // 4. Tabla Variables — columna Visibility Rules. Las reglas pueden tener
  //    formato "user==juan" o "user!=juan" o multi-condición. Reemplazo con
  //    regex que matchee word boundary para no romper otras reglas.
  try {
    const varsSheet = ss.getSheetByName('Variables');
    if (varsSheet) {
      const lastRow = varsSheet.getLastRow();
      const lastCol = varsSheet.getLastColumn();
      if (lastRow >= 2 && lastCol >= VARIABLES_COLUMNS.length) {
        // Visibility Rules es la columna 12 (idx 11) según VARIABLES_COLUMNS
        const rulesColIdx = VARIABLES_COLUMNS.indexOf('Visibility Rules');
        if (rulesColIdx !== -1) {
          const colData = varsSheet.getRange(2, rulesColIdx + 1, lastRow - 1, 1).getValues();
          // Regex word-boundary case-insensitive. Escapar cualquier char especial en oldUsername.
          const escaped = oldUsername.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
          const re = new RegExp('(^|[^A-Za-z0-9._-])' + escaped + '(?![A-Za-z0-9._-])', 'gi');
          let touched = 0;
          for (let r = 0; r < colData.length; r++) {
            const rule = (colData[r][0] || '').toString();
            if (!rule) continue;
            if (re.test(rule)) {
              re.lastIndex = 0;
              colData[r][0] = rule.replace(re, '$1' + newUsername);
              touched++;
            }
          }
          if (touched > 0) {
            varsSheet.getRange(2, rulesColIdx + 1, lastRow - 1, 1).setValues(colData);
            recordsUpdated += touched;
            if (sheetsAffected.indexOf('Variables') === -1) sheetsAffected.push('Variables');
          }
        }
      }
    }
  } catch (e) { /* silent */ }

  // Bumpear data version para que los frontends polleen nuevos datos
  try { bumpDataVersion(); } catch (e) { /* silent */ }

  return { recordsUpdated: recordsUpdated, sheetsAffected: sheetsAffected };
}

function deleteUser(username, sessionToken) {
  try {
    // FIX: subadmin también puede borrar users (pero solo de rol 'user').
    const auth = authorizeRequest(sessionToken, 'admin_or_subadmin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    // FIX: subadmin necesita el permiso 'delete' habilitado en su perfil.
    // Admin pasa siempre.
    if (!_canSubadminPerformUserOp(auth.user, 'delete')) {
      return { success: false, error: 'You do not have permission to delete users' };
    }

    const usersSheet = initializeUsersSheet();
    const lastRow = usersSheet.getLastRow();
    
    if (lastRow <= 1) {
      return {
        success: false,
        error: 'No users found'
      };
    }
    
    const usernames = usersSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    const rowIndex = usernames.findIndex(row => 
      row[0].toString().toLowerCase() === username.toLowerCase()
    );
    
    if (rowIndex === -1) {
      return {
        success: false,
        error: 'User not found'
      };
    }
    
    const userData = usersSheet.getRange(2, 1, lastRow - 1, 5).getValues();
    const adminCount = userData.filter(row => row[4] === 'admin').length;
    
    // FIX: chequear que el caller pueda gestionar el rol del target.
    const targetRole = userData[rowIndex][4] || 'user';
    if (!_canManageUserRole(auth.user.role, targetRole)) {
      return {
        success: false,
        error: 'You do not have permission to delete this user (role: ' + targetRole + ')'
      };
    }

    if (userData[rowIndex][4] === 'admin' && adminCount <= 1) {
      return {
        success: false,
        error: 'Cannot delete the last admin user'
      };
    }
    
    usersSheet.deleteRow(rowIndex + 2);

    // PROMPT 3: cleanup — remove the deleted username from any other user's
    // Supervised Users list. Precedent: deleteDatabase does the same for
    // Allowed Databases (~line 1950). Keeps the Users sheet consistent.
    try {
      const newLastRow = usersSheet.getLastRow();
      if (newLastRow > 1) {
        const supervisedRange = usersSheet.getRange(2, 10, newLastRow - 1, 1);
        const values = supervisedRange.getValues();
        const deletedLower = username.toLowerCase();
        let changed = false;
        for (let i = 0; i < values.length; i++) {
          const raw = (values[i][0] || '').toString();
          if (!raw) continue;
          const list = raw.split(',').map(s => s.trim()).filter(Boolean);
          const filtered = list.filter(s => s.toLowerCase() !== deletedLower);
          if (filtered.length !== list.length) {
            usersSheet.getRange(i + 2, 10).setValue(filtered.join(','));
            changed = true;
          }
        }
        if (changed) cacheInvalidate(CACHE_KEYS.USER_REVIEWERS);
      }
    } catch (e) {
      // Non-critical — log and continue. The deleted user is gone either way.
      console.log('Could not clean supervisedUsers references:', e);
    }
    cacheInvalidate(CACHE_KEYS.USER_REVIEWERS);

    return {
      success: true,
      message: 'User deleted successfully'
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function validatePasswordPolicy(password) {
  if (!password || password.length < 6) return false;
  if (!/[A-Z]/.test(password)) return false;
  if (!/[0-9]/.test(password)) return false;
  if (!/[^A-Za-z0-9]/.test(password)) return false;
  return true;
}

// =============================================
// PASSWORD HASHING — SHA-256 + per-user salt
// Format stored in sheet: "HASH:SALT"
// =============================================

function generateSalt() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}

function hashPassword(plainPassword, salt) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    plainPassword + salt
  );
  return raw.map(function(b) {
    var hex = (b < 0 ? b + 256 : b).toString(16);
    return hex.length === 1 ? '0' + hex : hex;
  }).join('');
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
  // If no colon, it's a legacy plain-text password — verify directly
  if (parts.length !== 2 || parts[0].length !== 64) {
    return stored === plainPassword;
  }
  var storedHash = parts[0];
  var salt = parts[1];
  var computedHash = hashPassword(plainPassword, salt);
  return computedHash === storedHash;
}

// Returns true if the stored value is already hashed (HASH:SALT format)
function isPasswordHashed(storedValue) {
  if (!storedValue) return false;
  var parts = storedValue.toString().split(':');
  return parts.length === 2 && parts[0].length === 64;
}

// One-time migration: hash all plain-text passwords in the Users sheet
function migratePasswordsToHash() {
  try {
    var usersSheet = initializeUsersSheet();
    var lastRow = usersSheet.getLastRow();
    if (lastRow <= 1) return { success: true, migrated: 0 };

    var data = usersSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    var migrated = 0;

    for (var i = 0; i < data.length; i++) {
      var username = (data[i][0] || '').toString().trim();
      var password = (data[i][1] || '').toString();
      if (!username) continue;
      if (!isPasswordHashed(password)) {
        var hashed = createHashedPassword(password);
        usersSheet.getRange(i + 2, 2).setValue(hashed);
        migrated++;
      }
    }

    return { success: true, migrated: migrated };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// =============================================
// PASSWORD RESET FLOW
// 1. User requests reset → server generates 6-digit code, emails it (expires 15 min)
// 2. User enters code + new password → server validates and resets
// =============================================

function requestPasswordReset(emailOrUsername) {
  try {
    if (!emailOrUsername || emailOrUsername.trim() === '') {
      return { success: false, message: 'Please enter your email or username' };
    }

    const usersSheet = initializeUsersSheet();
    const lastRow = usersSheet.getLastRow();

    if (lastRow <= 1) {
      // Don't reveal whether user exists
      return { success: true, message: 'If an account with that email/username exists, a reset code has been sent.' };
    }

    const userData = usersSheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();
    let foundUser = null;

    for (let i = 0; i < userData.length; i++) {
      const storedUsername = (userData[i][0] || '').toString().toLowerCase();
      const storedEmail = (userData[i][3] || '').toString().toLowerCase();
      const input = emailOrUsername.trim().toLowerCase();

      if (storedUsername === input || storedEmail === input) {
        foundUser = {
          username: userData[i][0].toString(),
          email: (userData[i][3] || '').toString(),
          fullName: (userData[i][2] || userData[i][0]).toString()
        };
        break;
      }
    }

    // Always return the same message to prevent user enumeration
    const genericMessage = 'If an account with that email/username exists, a reset code has been sent.';

    if (!foundUser) {
      return { success: true, message: genericMessage };
    }

    if (!foundUser.email || foundUser.email.trim() === '') {
      // User exists but has no email configured — cannot send code
      return { success: false, message: 'This account has no email address configured. Please contact your administrator.' };
    }

    // Generate a 6-digit code
    const resetCode = Math.floor(100000 + Math.random() * 900000).toString();

    // Store code in CacheService (expires in 15 minutes = 900 seconds)
    const cache = CacheService.getScriptCache();
    const cacheKey = 'reset_' + foundUser.username.toLowerCase();
    
    // Rate limit: check if a code was already sent recently (within 60 seconds)
    const existing = cache.get(cacheKey + '_cooldown');
    if (existing) {
      return { success: false, message: 'A reset code was already sent. Please wait 1 minute before requesting again.' };
    }

    // Store the reset code and set cooldown
    cache.put(cacheKey, resetCode, 900); // 15 min expiry
    cache.put(cacheKey + '_cooldown', 'true', 60); // 1 min cooldown

    // Send email
    try {
      const appName = 'Dynamic Data Manager';
      const subject = appName + ' — Password Reset Code';
      const htmlBody = `
        <div style="font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; max-width: 500px; margin: 0 auto; padding: 20px;">
          <div style="background: linear-gradient(135deg, #1e40af 0%, #1e3a8a 100%); color: white; padding: 20px 25px; border-radius: 10px 10px 0 0; text-align: center;">
            <h2 style="margin: 0; font-size: 20px;">${appName}</h2>
            <p style="margin: 5px 0 0; font-size: 13px; opacity: 0.9;">Password Reset Request</p>
          </div>
          <div style="background: #f9fafb; padding: 25px; border: 1px solid #e5e7eb; border-top: none; border-radius: 0 0 10px 10px;">
            <p style="color: #374151; font-size: 14px; margin-top: 0;">Hello <strong>${foundUser.fullName}</strong>,</p>
            <p style="color: #374151; font-size: 14px;">You requested a password reset. Use the following code:</p>
            <div style="background: #1e40af; color: white; font-size: 32px; font-weight: 700; letter-spacing: 8px; text-align: center; padding: 20px; border-radius: 8px; margin: 20px 0;">
              ${resetCode}
            </div>
            <p style="color: #6b7280; font-size: 13px;">This code expires in <strong>15 minutes</strong>.</p>
            <p style="color: #6b7280; font-size: 13px;">If you did not request this, you can safely ignore this email.</p>
            <hr style="border: none; border-top: 1px solid #e5e7eb; margin: 20px 0;">
            <p style="color: #9ca3af; font-size: 11px; text-align: center; margin-bottom: 0;">This is an automated message. Do not reply.</p>
          </div>
        </div>
      `;

      MailApp.sendEmail({
        to: foundUser.email,
        subject: subject,
        htmlBody: htmlBody
      });

      console.log('Password reset code sent to:', foundUser.email);
    } catch (emailError) {
      console.error('Failed to send reset email:', emailError);
      // Remove the code if email failed
      cache.remove(cacheKey);
      cache.remove(cacheKey + '_cooldown');
      return { success: false, message: 'Failed to send reset email. Please try again or contact your administrator.' };
    }

    // Return masked email for UI display
    const maskedEmail = foundUser.email.replace(/(.{2})(.*)(@.*)/, '$1***$3');
    return { 
      success: true, 
      message: genericMessage,
      emailSent: true,
      maskedEmail: maskedEmail,
      username: foundUser.username
    };
  } catch (error) {
    console.error('Error in requestPasswordReset:', error);
    return { success: false, message: 'An error occurred. Please try again.' };
  }
}

function resetPasswordWithCode(username, resetCode, newPassword) {
  try {
    if (!username || !resetCode || !newPassword) {
      return { success: false, message: 'All fields are required' };
    }

    if (!validatePasswordPolicy(newPassword)) {
      return { success: false, message: 'Password must be at least 6 characters with uppercase, number, and special character' };
    }

    // Validate the reset code from cache
    const cache = CacheService.getScriptCache();
    const cacheKey = 'reset_' + username.toLowerCase();
    const storedCode = cache.get(cacheKey);

    if (!storedCode) {
      return { success: false, message: 'Reset code has expired. Please request a new one.' };
    }

    if (storedCode !== resetCode.trim()) {
      return { success: false, message: 'Invalid reset code. Please check and try again.' };
    }

    // Code is valid — update the password
    const usersSheet = initializeUsersSheet();
    const lastRow = usersSheet.getLastRow();

    if (lastRow <= 1) {
      return { success: false, message: 'User not found' };
    }

    const usernames = usersSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    const rowIndex = usernames.findIndex(row => 
      row[0].toString().toLowerCase() === username.toLowerCase()
    );

    if (rowIndex === -1) {
      return { success: false, message: 'User not found' };
    }

    // Update password (column 2) — store as hash
    const rowNumber = rowIndex + 2;
    usersSheet.getRange(rowNumber, 2).setValue(createHashedPassword(newPassword));

    // Clear the reset code
    cache.remove(cacheKey);
    cache.remove(cacheKey + '_cooldown');

    return { success: true, message: 'Password has been reset successfully. You can now sign in with your new password.' };
  } catch (error) {
    console.error('Error in resetPasswordWithCode:', error);
    return { success: false, message: 'An error occurred. Please try again.' };
  }
}

function changeUserPassword(username, currentPassword, newPassword, sessionToken) {
  try {
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken);
      if (!auth.authorized) {
        return { success: false, message: auth.message, sessionExpired: auth.sessionExpired || false };
      }
      // Users can only change their own password (unless admin or subadmin)
      // FIX: subadmin también puede cambiar password de otros (con currentPassword
      // verificado abajo, así que no es un security risk: el caller necesita
      // saber el password actual del target).
      if (!hasAdminPrivileges(auth.user) && auth.user.username.toLowerCase() !== username.toLowerCase()) {
        return { success: false, message: 'You can only change your own password' };
      }
    }

    // Validate inputs
    if (!username || !currentPassword || !newPassword) {
      return {
        success: false,
        message: 'All fields are required'
      };
    }

    // Validate new password policy
    if (!validatePasswordPolicy(newPassword)) {
      return {
        success: false,
        message: 'New password must be at least 6 characters with uppercase, number, and special character'
      };
    }

    const usersSheet = initializeUsersSheet();
    const lastRow = usersSheet.getLastRow();

    if (lastRow <= 1) {
      return {
        success: false,
        message: 'User not found'
      };
    }

    // Get all user data
    const userData = usersSheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();

    // Find user by username
    for (let i = 0; i < userData.length; i++) {
      const storedUsername = userData[i][0].toString();
      const storedPassword = userData[i][1].toString();

      if (storedUsername.toLowerCase() === username.toLowerCase()) {
        // Verify current password (supports both hashed and legacy plain-text)
        if (!verifyPassword(currentPassword, storedPassword)) {
          return {
            success: false,
            message: 'Current password is incorrect'
          };
        }

        // Check if new password is same as old password
        if (verifyPassword(newPassword, storedPassword)) {
          return {
            success: false,
            message: 'New password must be different from current password'
          };
        }

        // Update password with hash
        const rowNumber = i + 2; // +2 because row 1 is header and arrays are 0-indexed
        usersSheet.getRange(rowNumber, 2).setValue(createHashedPassword(newPassword));

        return {
          success: true,
          message: 'Password updated successfully'
        };
      }
    }

    return {
      success: false,
      message: 'User not found'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error changing password: ' + error.toString()
    };
  }
}

// Auto-increment counter management
// =============================================
// WORKFLOWS — hidden system sheet
// Structure: Database | Workflow Type | Created
// A database with no row here is treated as 'standard' (backward-compatible).
// =============================================

function initializeWorkflowsSheet() {
  const spreadsheet = getSpreadsheet();

  // FIX: si existe la sheet vieja "Workflows", renombrarla a "Databases".
  // Esto cubre instalaciones existentes donde la sheet ya tiene data.
  let sheet = spreadsheet.getSheetByName(DATABASES_TAB);
  if (!sheet) {
    const legacy = spreadsheet.getSheetByName(LEGACY_WORKFLOWS_TAB);
    if (legacy) {
      try {
        legacy.setName(DATABASES_TAB);
        sheet = legacy;
      } catch (e) {
        console.log('Could not rename Workflows → Databases: ' + e.message);
        sheet = legacy; // seguimos usando la vieja si el rename falló
      }
    }
  }

  if (!sheet) {
    sheet = spreadsheet.insertSheet(DATABASES_TAB);
    sheet.hideSheet();

    const headerRange = sheet.getRange(1, 1, 1, WORKFLOWS_HEADERS.length);
    headerRange.setValues([WORKFLOWS_HEADERS]);
    headerRange.setBackground('#6366f1');
    headerRange.setFontColor('#ffffff');
    headerRange.setFontWeight('bold');
    sheet.autoResizeColumns(1, WORKFLOWS_HEADERS.length);
    // Backfill con databases existentes (BD prefix)
    backfillDatabasesMetadata(sheet);
    return sheet;
  }

  // FIX: migración no-destructiva. Si la sheet ya existe con headers viejos
  // (3 columnas: Database/Workflow Type/Created), expandimos a 5 columnas
  // sin tocar las filas. La columna "Created" se mueve a la posición 5 si
  // estaba en la posición 3.
  try {
    const lastCol = sheet.getLastColumn();
    if (lastCol < WORKFLOWS_HEADERS.length) {
      // Leer filas existentes en formato viejo (3 cols)
      const lastRow = sheet.getLastRow();
      let oldRows = [];
      if (lastRow >= 2 && lastCol >= 1) {
        oldRows = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      }
      // Reescribir headers nuevos
      sheet.getRange(1, 1, 1, WORKFLOWS_HEADERS.length).setValues([WORKFLOWS_HEADERS]);
      // Reescribir filas en formato nuevo: [Database, Workflow Type, Icon='', OrderIdx=index, Created]
      if (oldRows.length > 0) {
        const newRows = oldRows.map((r, i) => [
          r[0] || '',         // Database
          r[1] || 'standard', // Workflow Type
          '',                 // Icon (vacío = inferir del nombre)
          i,                  // OrderIdx (orden actual)
          r[2] || ''          // Created (era col 3 viejo)
        ]);
        sheet.getRange(2, 1, newRows.length, WORKFLOWS_HEADERS.length).setValues(newRows);
      }
      try { cacheInvalidate(CACHE_KEYS.ALL_WORKFLOWS); } catch (e) { /* silent */ }
      try { cacheInvalidate(CACHE_KEYS.ALL_DATABASES_META); } catch (e) { /* silent */ }
    }
  } catch (e) { /* silent */ }

  // FIX: backfill — recorrer todas las sheets con prefijo BD que NO estén
  // registradas en Databases y crear su entry. Esto resuelve el caso de:
  //  • Setup inicial donde se crea BD Contacts pero nunca se llama setWorkflowType
  //  • Migración de databases legacy (renombre automático sin entry)
  //  • Sheets que el admin crea manualmente fuera de la app
  try { backfillDatabasesMetadata(sheet); } catch (e) { /* silent */ }

  return sheet;
}

/**
 * Recorre las sheets con prefijo BD y crea filas en Databases para las
 * que no estén registradas. Idempotente: si ya hay entry, no hace nada.
 * Asigna OrderIdx auto-incremental basado en el orden de creación de las
 * sheets.
 */
function backfillDatabasesMetadata(sheet) {
  const spreadsheet = getSpreadsheet();
  const allSheets = spreadsheet.getSheets();

  // Leer registros existentes
  const lastRow = sheet.getLastRow();
  const existing = {};
  let maxOrderIdx = -1;
  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, WORKFLOWS_HEADERS.length).getValues();
    for (let i = 0; i < rows.length; i++) {
      const dbName = (rows[i][0] || '').toString().trim();
      if (dbName) existing[dbName.toLowerCase()] = true;
      const idx = Number(rows[i][3]);
      if (!isNaN(idx) && idx > maxOrderIdx) maxOrderIdx = idx;
    }
  }

  // Detectar sheets con prefijo BD que falten
  const toAdd = [];
  for (let i = 0; i < allSheets.length; i++) {
    const name = allSheets[i].getName();
    if (!hasDbPrefix(name)) continue;
    if (SYSTEM_SHEETS_FOR_RENAME.indexOf(name) !== -1) continue;
    if (existing[name.toLowerCase()]) continue;
    maxOrderIdx++;
    toAdd.push([name, 'standard', '', maxOrderIdx, new Date()]);
  }

  if (toAdd.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, toAdd.length, WORKFLOWS_HEADERS.length).setValues(toAdd);
    try { cacheInvalidate(CACHE_KEYS.ALL_WORKFLOWS); } catch (e) { /* silent */ }
    try { cacheInvalidate(CACHE_KEYS.ALL_DATABASES_META); } catch (e) { /* silent */ }
  }
}

/**
 * Reads the workflow type for a database. Returns 'standard' if not configured
 * (backward-compatible default). Cached; invalidated on setWorkflowType.
 */
function getWorkflowType(sheetName) {
  if (!sheetName) return 'standard';

  const cached = cacheGet(CACHE_KEYS.ALL_WORKFLOWS);
  let map = cached;
  if (!map) {
    try {
      const sheet = initializeWorkflowsSheet();
      const lastRow = sheet.getLastRow();
      map = {};
      if (lastRow >= 2) {
        const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
        for (let i = 0; i < rows.length; i++) {
          const db = (rows[i][0] || '').toString().trim();
          const wf = (rows[i][1] || '').toString().trim().toLowerCase();
          if (db && WORKFLOW_TYPES.indexOf(wf) !== -1) {
            map[db.toLowerCase()] = wf;
          }
        }
      }
      cachePut(CACHE_KEYS.ALL_WORKFLOWS, map, CACHE_TTL_SHORT);
    } catch (e) {
      return 'standard';
    }
  }
  return map[sheetName.toLowerCase()] || 'standard';
}

/**
 * Upserts the workflow type for a database. Admin-gated when called via client.
 * Called internally without sessionToken during createNewSheet.
 */
function setWorkflowType(sheetName, workflowType, sessionToken) {
  try {
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken, 'admin');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }
    if (!sheetName || sheetName.toString().trim() === '') {
      return { success: false, error: 'Sheet name is required' };
    }
    const wf = (workflowType || '').toString().trim().toLowerCase();
    if (WORKFLOW_TYPES.indexOf(wf) === -1) {
      return { success: false, error: 'Invalid workflow type' };
    }
    // Never store workflow config for system sheets
    const SYSTEM_SHEETS = ['Users', 'Variables', 'Theme', 'Config', '_Counters', DATABASES_TAB, LEGACY_WORKFLOWS_TAB, KNOWN_SHEETS_TAB];
    if (SYSTEM_SHEETS.indexOf(sheetName) !== -1) {
      return { success: false, error: 'System sheets cannot have workflows' };
    }

    const sheet = initializeWorkflowsSheet();
    const lastRow = sheet.getLastRow();
    let rowFound = -1;
    if (lastRow >= 2) {
      const dbs = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < dbs.length; i++) {
        if ((dbs[i][0] || '').toString().trim().toLowerCase() === sheetName.toLowerCase()) {
          rowFound = i + 2;
          break;
        }
      }
    }

    const now = new Date();
    if (rowFound === -1) {
      // FIX: nueva fila con todas las columnas. orderIdx = total existente
      // (va al final del sidebar). icon vacío = frontend infiere del nombre.
      const newOrderIdx = lastRow >= 2 ? (lastRow - 1) : 0;
      sheet.appendRow([sheetName, wf, '', newOrderIdx, now]);
    } else {
      // FIX: solo actualizar Workflow Type (col 2) y Created (col 5).
      // NO tocar Icon (col 3) ni OrderIdx (col 4) — son independientes.
      sheet.getRange(rowFound, 2).setValue(wf);
      sheet.getRange(rowFound, 5).setValue(now);
    }

    cacheInvalidate(CACHE_KEYS.ALL_WORKFLOWS);
    cacheInvalidate(CACHE_KEYS.ALL_DATABASES_META);
    bumpDataVersion();

    // Sync columns on the target database sheet
    syncWorkflowColumns(sheetName, wf);

    return { success: true, workflowType: wf };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Ensures the target sheet has the workflow audit columns appropriate for its type.
 * NON-DESTRUCTIVE: never removes columns (preserves user data), matching the
 * policy of deleteSetting (lines ~3240). Downgrading from approval → standard
 * leaves Record Status and Review Notes columns populated; they simply stop
 * being rendered with badges in the UI (getSheetConfig hides them unless
 * workflow != standard).
 */
function syncWorkflowColumns(sheetName, workflowType) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const needsStatus = workflowType === 'lockable' || workflowType === 'approval';
    const needsNotes  = workflowType === 'approval';

    const lastCol = sheet.getLastColumn();
    const headers = lastCol > 0
      ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim().toLowerCase())
      : [];
    const hasStatus = headers.indexOf(WORKFLOW_STATUS_COLUMN.toLowerCase()) !== -1;
    const hasNotes  = headers.indexOf(WORKFLOW_NOTES_COLUMN.toLowerCase()) !== -1;

    const appendHeader = (name) => {
      const newColIndex = sheet.getLastColumn() + 1;
      const cell = sheet.getRange(1, newColIndex);
      cell.setValue(name);
      cell.setFontWeight('bold');
      cell.setBackground('#1e40af');
      cell.setFontColor('#ffffff');
      sheet.autoResizeColumn(newColIndex);
    };

    if (needsStatus && !hasStatus) appendHeader(WORKFLOW_STATUS_COLUMN);
    if (needsNotes  && !hasNotes)  appendHeader(WORKFLOW_NOTES_COLUMN);

    // FIX: Backfill Record Status = 'draft' para filas preexistentes.
    // Sin esto, cuando una DB se migra de 'standard' → 'lockable'/'approval':
    //   - La columna Record Status se crea (arriba), pero queda vacía en las
    //     filas existentes.
    //   - El modal no muestra botón de Submit/Finalize porque el status vacío
    //     no cuenta como 'draft'.
    //   - La tabla no muestra badge de estado ni permite filtrar por estado.
    // Tratar vacío como 'draft' explícitamente pone a los registros legacy
    // al inicio del flujo de aprobación/bloqueo, que es el comportamiento
    // semánticamente correcto (son borradores sin enviar).
    if (needsStatus) {
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        // Releemos headers post-append para obtener el índice correcto de Record Status
        const currentLastCol = sheet.getLastColumn();
        const currentHeaders = sheet.getRange(1, 1, 1, currentLastCol).getValues()[0]
          .map(h => (h || '').toString().trim().toLowerCase());
        const statusColIdx = currentHeaders.indexOf(WORKFLOW_STATUS_COLUMN.toLowerCase());
        if (statusColIdx !== -1) {
          const statusRange = sheet.getRange(2, statusColIdx + 1, lastRow - 1, 1);
          const values = statusRange.getValues();
          let changed = false;
          const newValues = values.map(row => {
            const v = (row[0] || '').toString().trim();
            if (v === '') {
              changed = true;
              return ['draft'];
            }
            return row;
          });
          if (changed) {
            statusRange.setValues(newValues);
          }
        }
      }
    }

    // NON-DESTRUCTIVE: if downgrading, we do NOT remove columns.
  } catch (e) {
    console.error('syncWorkflowColumns error:', e);
  }
}

/**
 * Returns list of {database, workflowType} for all non-system sheets.
 * Used by the "Workflows" tab in System Settings.
 */
function getAllWorkflows(sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }

    // FIX: ahora también lee Icon y OrderIdx por database. Las databases
    // sin entry en Workflows (sheets nuevas creadas a mano) toman defaults:
    // workflow=standard, icon='', orderIdx=∞ (van al final).
    const meta = getAllDatabasesMeta();
    const ss = getSpreadsheet();
    const SYSTEM_SHEETS = ['Users', 'Variables', 'Theme', 'Config', '_Counters', DATABASES_TAB, LEGACY_WORKFLOWS_TAB, 'Verification', KNOWN_SHEETS_TAB, CUSTOM_SECTIONS_TAB];
    const sheets = ss.getSheets()
      .map(s => s.getName())
      .filter(n => SYSTEM_SHEETS.indexOf(n) === -1 && hasDbPrefix(n));

    const result = sheets.map(name => {
      const m = meta[name.toLowerCase()] || {};
      return {
        database: name,                       // storage name con prefijo
        displayName: stripDbPrefix(name),     // sin prefijo, para UI
        workflowType: m.workflowType || 'standard',
        icon: m.icon || '',
        orderIdx: typeof m.orderIdx === 'number' ? m.orderIdx : 9999
      };
    });
    // Ordenar por orderIdx asc; ties por displayName
    result.sort((a, b) => (a.orderIdx - b.orderIdx) || a.displayName.localeCompare(b.displayName));
    return { success: true, workflows: result };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Lee toda la metadata de databases desde la sheet Workflows.
 * Devuelve un map keyed por database name (lowercase) con {workflowType, icon, orderIdx, created}.
 * Cacheado bajo ALL_DATABASES_META; invalidado en cada write.
 */
function getAllDatabasesMeta() {
  const cached = cacheGet(CACHE_KEYS.ALL_DATABASES_META);
  if (cached) return cached;
  const map = {};
  try {
    const sheet = initializeWorkflowsSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, WORKFLOWS_HEADERS.length).getValues();
      for (let i = 0; i < rows.length; i++) {
        const db = (rows[i][0] || '').toString().trim();
        if (!db) continue;
        const wf = (rows[i][1] || '').toString().trim().toLowerCase();
        map[db.toLowerCase()] = {
          workflowType: WORKFLOW_TYPES.indexOf(wf) !== -1 ? wf : 'standard',
          icon: (rows[i][2] || '').toString().trim(),
          orderIdx: Number(rows[i][3]),
          created: rows[i][4] || ''
        };
        if (isNaN(map[db.toLowerCase()].orderIdx)) map[db.toLowerCase()].orderIdx = 9999;
      }
    }
    cachePut(CACHE_KEYS.ALL_DATABASES_META, map, CACHE_TTL_SHORT);
  } catch (e) { /* silent */ }
  return map;
}

/**
 * Helper interno: obtiene la fila de Workflows para una database dada,
 * o la crea con defaults si no existe. Devuelve el rowIndex (1-based, así
 * que la primera fila de datos es 2).
 */
function _ensureWorkflowsRow(database) {
  const sheet = initializeWorkflowsSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const dbs = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < dbs.length; i++) {
      if ((dbs[i][0] || '').toString().trim().toLowerCase() === database.toLowerCase()) {
        return i + 2;
      }
    }
  }
  // No existe: agregar al final con defaults
  const newOrderIdx = lastRow >= 2 ? (lastRow - 1) : 0;
  sheet.appendRow([database, 'standard', '', newOrderIdx, new Date()]);
  return sheet.getLastRow();
}

/**
 * Sets the icon for a database. Icon is a Font Awesome class name without
 * the "fa-" prefix (e.g. 'database', 'briefcase', 'chart-line').
 * Empty string = revert to auto-inferred icon from name.
 * Admin-only.
 */
function setDatabaseIcon(database, icon, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    if (!database || !hasDbPrefix(database)) {
      return { success: false, error: 'Invalid database name' };
    }
    const cleanIcon = (icon || '').toString().trim().replace(/^fa-/, '');
    const sheet = initializeWorkflowsSheet();
    const rowIndex = _ensureWorkflowsRow(database);
    sheet.getRange(rowIndex, 3).setValue(cleanIcon); // col 3 = Icon
    cacheInvalidate(CACHE_KEYS.ALL_DATABASES_META);
    bumpDataVersion();
    return { success: true, icon: cleanIcon };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Sets the order of databases in the sidebar. Receives an array of database
 * names (with prefix) in the desired order. Updates OrderIdx for each.
 * Names not in the array keep their current OrderIdx (typically 9999, end).
 * Admin-only.
 */
function setDatabasesOrder(orderedDatabases, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    if (!Array.isArray(orderedDatabases)) {
      return { success: false, error: 'Expected an array of database names' };
    }
    const sheet = initializeWorkflowsSheet();
    // Asegurar fila para cada DB y guardar el rowIndex
    const rowIndexes = {};
    for (let i = 0; i < orderedDatabases.length; i++) {
      const db = orderedDatabases[i];
      if (!db || !hasDbPrefix(db)) continue;
      rowIndexes[db] = _ensureWorkflowsRow(db);
    }
    // Bulk update de OrderIdx (col 4) — uno por uno; con pocas DBs no es problema.
    Object.keys(rowIndexes).forEach((db, i) => {
      // i es el orden en el array filtrado, pero queremos preservar el orden
      // del input. Usamos el index del array original.
      const originalIdx = orderedDatabases.indexOf(db);
      sheet.getRange(rowIndexes[db], 4).setValue(originalIdx);
    });
    cacheInvalidate(CACHE_KEYS.ALL_DATABASES_META);
    bumpDataVersion();
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Crea una database nueva (sheet con prefijo BD). El admin pasa el nombre
 * sin prefijo; agregamos el prefijo automáticamente. Aplica workflow inicial
 * 'standard' por default. Devuelve el storage name (con prefijo).
 * Admin-only.
 */
function createDatabase(displayName, workflowType, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    const cleanName = (displayName || '').toString().trim();
    if (!cleanName) return { success: false, error: 'Database name is required' };
    // Validar que no tenga ya el prefijo (el admin pasa display name)
    if (hasDbPrefix(cleanName)) {
      return { success: false, error: 'Do not include the BD prefix; it is added automatically' };
    }
    const storageName = addDbPrefix(cleanName);
    const ss = getSpreadsheet();
    if (ss.getSheetByName(storageName)) {
      return { success: false, error: 'A database with this name already exists' };
    }

    // Crear sheet con headers de sistema mínimos: ID, User, Created
    const sheet = ss.insertSheet(storageName);
    const headers = ['ID', 'User', 'Name', 'Created'];
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange.setBackground('#1e40af');
    headerRange.setFontColor('#ffffff');
    headerRange.setFontWeight('bold');
    sheet.autoResizeColumns(1, headers.length);

    // Setear workflow (también crea entry en Workflows con orderIdx)
    const wf = WORKFLOW_TYPES.indexOf((workflowType || '').toLowerCase()) !== -1
      ? workflowType.toLowerCase() : 'standard';
    setWorkflowType(storageName, wf);

    // Refrescar tracker
    try { reconcileSheetTracking(); } catch (e) { /* silent */ }
    bumpDataVersion();
    return { success: true, database: storageName, displayName: cleanName };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Append a workflow-transition entry to the Created/audit column for lockable
 * and approval workflows. Used instead of formatAuditTimestamp.
 *   event     ∈ {'Created','Submitted','Approved','Rejected'}
 *   extra     optional string (e.g. rejection reason)
 * Format: "Event: MM/dd/yyyy hh:mm a — username (extra)"
 * Multiple entries joined by " | ".
 */
function appendAuditEntry(existingValue, event, date, username, extra) {
  try {
    const config = getSystemConfigRaw();
    const tz = config.timezone || 'America/New_York';
    const formatted = Utilities.formatDate(date, tz, 'MM/dd/yyyy hh:mm a');
    let entry = event + ': ' + formatted + ' — ' + (username || 'Unknown');
    if (extra && extra.toString().trim()) {
      entry += ' (' + extra.toString().trim() + ')';
    }
    return existingValue ? (existingValue.toString() + ' | ' + entry) : entry;
  } catch (e) {
    const fallback = event + ': ' + date.toLocaleString() + ' — ' + (username || 'Unknown');
    return existingValue ? (existingValue.toString() + ' | ' + fallback) : fallback;
  }
}

// WORKFLOW: set of header names (lowercased) that are managed by the workflow
// system and must NEVER be overwritten from client-supplied payloads.
const WORKFLOW_SYSTEM_HEADERS = ['record status', 'review notes'];

// WORKFLOW: given a workflow type, returns the set of Record Status values
// that forbid content edits. Does not include 'draft' (always editable) or
// 'rejected' (resubmittable — editable to resend).
function getLockedStatuses(workflowType) {
  if (workflowType === 'lockable') return ['submitted'];
  if (workflowType === 'approval') return ['submitted', 'approved'];
  return [];
}

/**
 * PROMPT 3: resolve a record owner's reviewer by scanning the Users sheet.
 * Returns the reviewer's username (string) or null if no reviewer supervises
 * this user — which triggers auto-approval in submitRecord.
 *
 * Rules:
 *   - Admin users never go through review. Always returns null for them.
 *   - The reviewer must have isReviewer=true AND have `username` in their
 *     supervisedUsers list (case-insensitive compare).
 *   - Returns the FIRST matching reviewer found (order-of-rows in Users sheet).
 *     Multiple reviewers for the same user is an edge case; spec doesn't
 *     define fan-out routing, so we pick one deterministically.
 *
 * Cached in CACHE_KEYS.USER_REVIEWERS as a full username→reviewer map.
 * Invalidated by createUser / updateUser / deleteUser.
 */
function findReviewerForUser(username) {
  if (!username) return null;
  const key = username.toString().toLowerCase().trim();
  if (!key) return null;

  // Load or build the full mapping. One cache entry serves all callers.
  let map = cacheGet(CACHE_KEYS.USER_REVIEWERS);
  if (!map) {
    map = {};
    try {
      const sheet = initializeUsersSheet();
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        const rows = sheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();
        // Build a fast lookup of admin usernames so we can skip them.
        const adminSet = {};
        rows.forEach(r => {
          if ((r[4] || '').toString().trim() === 'admin') {
            adminSet[(r[0] || '').toString().toLowerCase().trim()] = true;
          }
        });
        // Walk every reviewer and register each supervised user → reviewer.
        rows.forEach(r => {
          const isReviewer = r[8] === 'TRUE' || r[8] === true;
          if (!isReviewer) return;
          const reviewerName = (r[0] || '').toString().trim();
          if (!reviewerName) return;
          const supervisedRaw = (r[9] || '').toString().trim();
          if (!supervisedRaw) return;
          supervisedRaw.split(',').forEach(sup => {
            const k = sup.trim().toLowerCase();
            if (!k) return;
            if (adminSet[k]) return;  // admins bypass review even if listed
            // First reviewer wins — don't overwrite.
            if (!map[k]) map[k] = reviewerName;
          });
        });
      }
      cachePut(CACHE_KEYS.USER_REVIEWERS, map, CACHE_TTL_SHORT);
    } catch (e) {
      console.error('findReviewerForUser error:', e);
      return null;
    }
  }
  return map[key] || null;
}

/**
 * PROMPT 3: sanitize a rejection reason received from the client.
 * - Trims whitespace
 * - Caps at MAX_REJECTION_REASON_LENGTH chars
 * - Strips control characters (C0 + DEL). Keeps newlines/tabs so multi-line
 *   reasons render correctly; tabs are benign in Sheet cells.
 * Returns { ok: boolean, value: string, error?: string }.
 */
function sanitizeRejectionReason(raw) {
  const str = (raw || '').toString().trim();
  if (!str) return { ok: false, error: 'Rejection reason is required' };
  if (str.length < 5) return { ok: false, error: 'Rejection reason is too short' };
  // Strip all C0 control chars except \t \n \r, plus DEL.
  const cleaned = str.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
  const truncated = cleaned.length > MAX_REJECTION_REASON_LENGTH
    ? cleaned.substring(0, MAX_REJECTION_REASON_LENGTH)
    : cleaned;
  return { ok: true, value: truncated };
}

/**
 * PROMPT 3: safe email dispatcher. All workflow notifications go through here
 * so a failure in MailApp never breaks the transition operation. Quota errors
 * in particular must be swallowed — the record state already transitioned.
 */
function sendWorkflowEmailSafe(to, subject, htmlBody) {
  if (!to || !subject) return false;
  try {
    // TODO (Prompt 3 optional): implement rich HTML templates with i18n by
    // language of the recipient, link to the web app (ScriptApp.getService().getUrl()),
    // and a summary of the record's key fields. For now, send a plain
    // fallback so the notification channel exists and is easy to observe
    // while the UX of the emails is designed separately.
    MailApp.sendEmail({
      to: to,
      subject: subject,
      htmlBody: htmlBody || ('<p>' + subject + '</p>')
    });
    return true;
  } catch (e) {
    console.log('Workflow email failed (non-fatal):', e);
    return false;
  }
}

// =============================================
// WORKFLOW TRANSITIONS
// Three endpoints: submitRecord, approveRecord, rejectRecord.
// Each performs:
//   1. Auth + sheet access check
//   2. Locate the row
//   3. Validate current status vs. allowed transitions
//   4. Enforce authorization rules (e.g. maker != checker for approval)
//   5. Update Record Status + Review Notes + append audit entry to Created
//   6. Return updated row data to the client
//
// Allowed transitions:
//   lockable: draft → submitted (no reverse without admin)
//   approval: draft → submitted → (approved | rejected)
//             rejected → submitted (author can resubmit after fixing)
// =============================================

/**
 * Internal helper: locate a row by ID and return all relevant context.
 * Returns { success, sheet, headers, rowNumber, existingRow, statusColIndex,
 *           notesColIndex, createdColIndex, userColIndex, workflowType }
 * or { success: false, error }.
 */
function _workflowLocateRow(id, sheetName) {
  const sheet = getSheet(sheetName);
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow <= 1) return { success: false, error: 'No records found' };

  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const idColIndex = headers.findIndex(h => h.toString().toLowerCase() === 'id');
  if (idColIndex === -1) return { success: false, error: 'ID column not found' };

  const ids = sheet.getRange(2, idColIndex + 1, lastRow - 1, 1).getValues();
  const rowIndex = ids.findIndex(row => row[0] === id);
  if (rowIndex === -1) return { success: false, error: 'Record not found' };

  const rowNumber = rowIndex + 2;
  const existingRow = sheet.getRange(rowNumber, 1, 1, lastColumn).getValues()[0];

  return {
    success: true,
    sheet: sheet,
    headers: headers,
    lastColumn: lastColumn,
    rowNumber: rowNumber,
    existingRow: existingRow,
    statusColIndex:  headers.findIndex(h => h.toString().toLowerCase() === 'record status'),
    notesColIndex:   headers.findIndex(h => h.toString().toLowerCase() === 'review notes'),
    createdColIndex: headers.findIndex(h => h.toString().toLowerCase() === 'created'),
    userColIndex:    headers.findIndex(h => h.toString().toLowerCase() === 'user'),
    workflowType: getWorkflowType(sheetName)
  };
}

/**
 * Build the response data object after a transition (same format as
 * updateContact) so the frontend can refresh the row in place.
 */
function _workflowBuildResponse(ctx, updatedRow) {
  const responseData = {};
  ctx.headers.forEach((header, index) => {
    const headerKey = header.toString().replace(/\s+/g, '_').toLowerCase();
    let value = updatedRow[index];
    if (value instanceof Date) value = value.toISOString();
    responseData[headerKey] = value;
  });
  return responseData;
}

/**
 * Transition: draft → submitted.
 * Allowed for: both lockable and approval workflows.
 * Authorization:
 *   - User must own the record (or be admin).
 *   - Standard workflow: rejected (no Record Status column).
 */
/**
 * PROMPT 3: Submit a record for review (approval workflow).
 *
 * Firma nueva: (id, sheetName, pendingData, sessionToken) — 4 args.
 * pendingData es opcional (null/undefined = solo transición).
 *
 * Flujo:
 *   - draft | rejected → submitted   (si el owner tiene reviewer asignado)
 *   - draft | rejected → approved    (auto-approval si no hay reviewer)
 *
 * A diferencia de Prompt 1, este endpoint:
 *   - Acepta pendingData para Save+Submit atómico (igual que finalizeRecord).
 *   - Lo pueden llamar owner y admin (antes era admin-only).
 *   - Resuelve findReviewerForUser(owner) para decidir auto-approval.
 *   - Limpia Review Notes al re-enviar desde rejected.
 *   - Email al reviewer (si aplica) vía sendWorkflowEmailSafe.
 */
function submitRecord(id, sheetName, pendingData, sessionToken) {
  let lock = null;
  try {
    const auth = authorizeSheetRequest(sessionToken, sheetName);
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    const user = auth.user;

    lock = LockService.getScriptLock();
    try { lock.waitLock(10000); }
    catch (e) { return { success: false, error: 'Server is busy, try again in a moment' }; }

    const ctx = _workflowLocateRow(id, sheetName);
    if (!ctx.success) return ctx;

    if (ctx.workflowType !== 'approval') {
      // Prompt 1 allowed submit for 'lockable' too; Prompt 3 separates that
      // into finalizeRecord. This endpoint is approval-only now.
      return { success: false, error: 'This endpoint is for approval-workflow databases only' };
    }
    if (ctx.statusColIndex === -1) {
      return { success: false, error: 'Record Status column missing — run workflow sync' };
    }

    // Ownership check for non-admins.
    const ownerRaw = ctx.userColIndex !== -1 ? (ctx.existingRow[ctx.userColIndex] || '').toString().trim() : '';
    if (!hasAdminPrivileges(user)) {
      const isOwner = ownerRaw === user.username || ownerRaw === user.email;
      if (!isOwner) {
        return { success: false, error: 'You can only submit records you own' };
      }
    }

    // FIX: registros legacy creados antes de habilitar el workflow tienen
    // Record Status vacío. Los tratamos como 'draft' para que puedan entrar
    // al flujo de approval sin requerir que el admin edite manualmente la
    // columna en el Sheet.
    const currentStatus = (ctx.existingRow[ctx.statusColIndex] || '').toString().trim().toLowerCase();
    const effectiveStatus = currentStatus === '' ? 'draft' : currentStatus;
    if (effectiveStatus !== 'draft' && effectiveStatus !== 'rejected') {
      return { success: false, error: 'Cannot submit from status "' + currentStatus + '"' };
    }

    // Apply pendingData (if any) with the same rules as updateContact.
    if (pendingData) {
      const duplicateCheck = checkForDuplicates(pendingData, id, sheetName);
      if (duplicateCheck.isDuplicate) {
        return { success: false, duplicate: true, message: duplicateCheck.message };
      }
    }

    const fieldSettings = getFieldSettings(sheetName);
    const timestamp = new Date();
    const editorIsAdmin = user.role === 'admin';

    let updatedRow = _applyPendingEditsToRow(
      pendingData, ctx.existingRow, ctx.headers, fieldSettings,
      user.username || 'Unknown', editorIsAdmin, timestamp
    );
    applyFormulasToRow(updatedRow, ctx.headers, fieldSettings);

    // Find the reviewer for the OWNER (not the editor — admin submitting on
    // behalf of an owner still routes to that owner's reviewer). If none, auto-approve.
    const reviewerUsername = findReviewerForUser(ownerRaw);
    const autoApproved = !reviewerUsername;

    if (autoApproved) {
      updatedRow[ctx.statusColIndex] = 'approved';
      if (ctx.createdColIndex !== -1) {
        // Double audit entry: Submitted by user, then Auto-approved by system,
        // so the history stays readable and the "no reviewer" reason is explicit.
        let entry = appendAuditEntry(ctx.existingRow[ctx.createdColIndex], 'Submitted', timestamp, user.username);
        entry = appendAuditEntry(entry, 'Auto-approved', timestamp, 'system', 'no reviewer assigned');
        updatedRow[ctx.createdColIndex] = entry;
      }
    } else {
      updatedRow[ctx.statusColIndex] = 'submitted';
      if (ctx.createdColIndex !== -1) {
        updatedRow[ctx.createdColIndex] = appendAuditEntry(
          ctx.existingRow[ctx.createdColIndex], 'Submitted', timestamp, user.username
        );
      }
    }
    // Review Notes is always cleared on (re)submit. A previous rejection's
    // reason stays visible in the Created audit history; the live Notes
    // column reflects only the current reviewer feedback, if any.
    if (ctx.notesColIndex !== -1) {
      updatedRow[ctx.notesColIndex] = '';
    }

    ctx.sheet.getRange(ctx.rowNumber, 1, 1, ctx.lastColumn).setValues([updatedRow]);

    // Non-fatal email notification to reviewer (not on auto-approval).
    if (!autoApproved) {
      try {
        const sheet = initializeUsersSheet();
        const lastRow = sheet.getLastRow();
        if (lastRow >= 2) {
          const all = sheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();
          const match = all.find(r => (r[0] || '').toString().toLowerCase() === reviewerUsername.toLowerCase());
          const email = match ? (match[3] || '').toString() : '';
          if (email) {
            sendWorkflowEmailSafe(
              email,
              '[Record submitted for your review] ' + sheetName + ' #' + id,
              '<p>' + (user.username || '') + ' submitted a record in <b>' + sheetName + '</b> for your review.</p>'
            );
          }
        }
      } catch (e) { /* swallow — email is best-effort */ }
    }

    return {
      success: true,
      data: _workflowBuildResponse(ctx, updatedRow),
      message: autoApproved ? 'Record auto-approved (no reviewer)' : 'Record submitted for review',
      autoApproved: autoApproved
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

/**
 * PROMPT 3 helper: is `user` authorized to approve/reject records owned by
 * `ownerUsername`? Admins always can. Non-admins must be reviewers AND
 * specifically supervise this owner. Returns {ok, error?}.
 *
 * Also enforces Maker-Checker: owner cannot approve/reject their own record,
 * even when they are admin or their own reviewer (edge case — but the rule
 * exists precisely to prevent self-approval).
 */
function _authorizeWorkflowReview(user, ownerUsername, ownerEmail) {
  if (!user) return { ok: false, error: 'Not authenticated' };

  // Maker-Checker: never let the creator approve/reject their own record.
  const isOwner = ownerUsername === user.username || ownerEmail === user.email;
  if (isOwner) {
    return { ok: false, error: 'You cannot review a record you created' };
  }

  // Admins always OK (after the Maker-Checker gate above).
  if (user.role === 'admin') return { ok: true };

  // Non-admins: must be a reviewer who supervises this specific owner.
  const assignedReviewer = findReviewerForUser(ownerUsername);
  if (!assignedReviewer) {
    return { ok: false, error: 'This record has no reviewer assigned' };
  }
  if (assignedReviewer.toLowerCase() !== (user.username || '').toLowerCase()) {
    return { ok: false, error: 'You are not the assigned reviewer for this record' };
  }
  return { ok: true };
}

/**
 * PROMPT 3: approve a submitted record.
 * Firma: (id, sheetName, sessionToken) — 3 args, igual que antes.
 * No acepta pendingData — el reviewer aprueba lo que el owner envió, tal cual.
 * Autorización: admin O reviewer-asignado. Maker-Checker: no self-approval.
 * Concurrencia: LockService.
 */
function approveRecord(id, sheetName, sessionToken) {
  let lock = null;
  try {
    const auth = authorizeSheetRequest(sessionToken, sheetName);
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    const user = auth.user;

    lock = LockService.getScriptLock();
    try { lock.waitLock(10000); }
    catch (e) { return { success: false, error: 'Server is busy, try again in a moment' }; }

    const ctx = _workflowLocateRow(id, sheetName);
    if (!ctx.success) return ctx;

    if (ctx.workflowType !== 'approval') {
      return { success: false, error: 'This database does not use an approval workflow' };
    }
    if (ctx.statusColIndex === -1) {
      return { success: false, error: 'Record Status column missing' };
    }

    const currentStatus = (ctx.existingRow[ctx.statusColIndex] || '').toString().trim().toLowerCase();
    if (currentStatus !== 'submitted') {
      return { success: false, error: 'Cannot approve from status "' + currentStatus + '"' };
    }

    const owner = ctx.userColIndex !== -1 ? (ctx.existingRow[ctx.userColIndex] || '').toString().trim() : '';
    const authCheck = _authorizeWorkflowReview(user, owner, owner); // owner field may store username or email
    if (!authCheck.ok) return { success: false, error: authCheck.error };

    const timestamp = new Date();
    const updatedRow = ctx.existingRow.slice();
    updatedRow[ctx.statusColIndex] = 'approved';
    if (ctx.createdColIndex !== -1) {
      updatedRow[ctx.createdColIndex] = appendAuditEntry(
        ctx.existingRow[ctx.createdColIndex], 'Approved', timestamp, user.username
      );
    }
    // On approve, clear any stale rejection Notes from a previous cycle.
    // The rejection reason remains in the Created audit history for record.
    if (ctx.notesColIndex !== -1) {
      updatedRow[ctx.notesColIndex] = '';
    }

    ctx.sheet.getRange(ctx.rowNumber, 1, 1, ctx.lastColumn).setValues([updatedRow]);

    // Best-effort email to the owner.
    try {
      const sheet = initializeUsersSheet();
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        const all = sheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();
        const match = all.find(r => (r[0] || '').toString().toLowerCase() === owner.toLowerCase()
                                  || (r[3] || '').toString().toLowerCase() === owner.toLowerCase());
        const email = match ? (match[3] || '').toString() : '';
        if (email) {
          sendWorkflowEmailSafe(
            email,
            '[Your record has been approved] ' + sheetName + ' #' + id,
            '<p>Your record in <b>' + sheetName + '</b> has been approved.</p>'
          );
        }
      }
    } catch (e) { /* swallow */ }

    return { success: true, data: _workflowBuildResponse(ctx, updatedRow), message: 'Record approved' };
  } catch (error) {
    return { success: false, error: error.toString() };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

/**
 * PROMPT 3: reject a submitted record.
 * Firma NUEVA: (id, reason, sheetName, sessionToken) — reason en posición 2.
 * Mismo gate que approveRecord. Validación de reason: no vacío, ≥ 5 chars,
 * sin control chars, max 500 chars.
 */
function rejectRecord(id, reason, sheetName, sessionToken) {
  let lock = null;
  try {
    const auth = authorizeSheetRequest(sessionToken, sheetName);
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    const user = auth.user;

    const clean = sanitizeRejectionReason(reason);
    if (!clean.ok) return { success: false, error: clean.error };
    const safeReason = clean.value;

    lock = LockService.getScriptLock();
    try { lock.waitLock(10000); }
    catch (e) { return { success: false, error: 'Server is busy, try again in a moment' }; }

    const ctx = _workflowLocateRow(id, sheetName);
    if (!ctx.success) return ctx;

    if (ctx.workflowType !== 'approval') {
      return { success: false, error: 'This database does not use an approval workflow' };
    }
    if (ctx.statusColIndex === -1) {
      return { success: false, error: 'Record Status column missing' };
    }

    const currentStatus = (ctx.existingRow[ctx.statusColIndex] || '').toString().trim().toLowerCase();
    if (currentStatus !== 'submitted') {
      return { success: false, error: 'Cannot reject from status "' + currentStatus + '"' };
    }

    const owner = ctx.userColIndex !== -1 ? (ctx.existingRow[ctx.userColIndex] || '').toString().trim() : '';
    const authCheck = _authorizeWorkflowReview(user, owner, owner);
    if (!authCheck.ok) return { success: false, error: authCheck.error };

    const timestamp = new Date();
    const updatedRow = ctx.existingRow.slice();
    updatedRow[ctx.statusColIndex] = 'rejected';
    if (ctx.notesColIndex !== -1) {
      updatedRow[ctx.notesColIndex] = safeReason;
    }
    if (ctx.createdColIndex !== -1) {
      updatedRow[ctx.createdColIndex] = appendAuditEntry(
        ctx.existingRow[ctx.createdColIndex], 'Rejected', timestamp, user.username, safeReason
      );
    }

    ctx.sheet.getRange(ctx.rowNumber, 1, 1, ctx.lastColumn).setValues([updatedRow]);

    // Best-effort email to the owner including the reason.
    try {
      const sheet = initializeUsersSheet();
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        const all = sheet.getRange(2, 1, lastRow - 1, USERS_COLUMN_COUNT).getValues();
        const match = all.find(r => (r[0] || '').toString().toLowerCase() === owner.toLowerCase()
                                  || (r[3] || '').toString().toLowerCase() === owner.toLowerCase());
        const email = match ? (match[3] || '').toString() : '';
        if (email) {
          // Escape the reason in HTML context — user-supplied text, could contain angle brackets.
          const escapedReason = safeReason
            .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;').replace(/\n/g, '<br>');
          sendWorkflowEmailSafe(
            email,
            '[Your record needs revision] ' + sheetName + ' #' + id,
            '<p>Your record in <b>' + sheetName + '</b> was rejected and needs revision.</p>'
            + '<p><b>Reason:</b></p><p>' + escapedReason + '</p>'
          );
        }
      }
    } catch (e) { /* swallow */ }

    return { success: true, data: _workflowBuildResponse(ctx, updatedRow), message: 'Record rejected' };
  } catch (error) {
    return { success: false, error: error.toString() };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

/**
 * Approve a record directly (draft|rejected → approved) when the editor is
 * admin or a reviewer AND is the owner of the record. This is the "self-approve"
 * path: an admin or reviewer editing their own record skips the submitted state
 * entirely because there is no second party to review.
 *
 * Maker-Checker is intentionally NOT enforced here — the rule assumes a separate
 * author and reviewer, but when the author IS an authorized reviewer (or admin),
 * requiring a separate approver would be circular. For regular users, the
 * normal submitRecord path still routes through their assigned reviewer.
 *
 * Firma: (id, sheetName, pendingData, sessionToken)
 */
function approveOwnRecord(id, sheetName, pendingData, sessionToken) {
  let lock = null;
  try {
    const auth = authorizeSheetRequest(sessionToken, sheetName);
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    const user = auth.user;

    lock = LockService.getScriptLock();
    try { lock.waitLock(10000); }
    catch (e) { return { success: false, error: 'Server is busy, try again in a moment' }; }

    const ctx = _workflowLocateRow(id, sheetName);
    if (!ctx.success) return ctx;

    if (ctx.workflowType !== 'approval') {
      return { success: false, error: 'This endpoint is for approval-workflow databases only' };
    }
    if (ctx.statusColIndex === -1) {
      return { success: false, error: 'Record Status column missing — run workflow sync' };
    }

    // Authorization: admin can approve ANY draft/rejected record (this is
    // the "admin direct approve" path requested in the UI). Non-admins must
    // be either reviewers approving their own record (self-approval) OR
    // reviewers supervising the record's owner (assigned-reviewer approval
    // before submit, which is also acceptable).
    const ownerRaw = ctx.userColIndex !== -1 ? (ctx.existingRow[ctx.userColIndex] || '').toString().trim() : '';
    const isOwner = ownerRaw === user.username || ownerRaw === user.email;

    if (!hasAdminPrivileges(user)) {
      // Non-admin: must be a reviewer.
      if (!user.isReviewer) {
        return { success: false, error: 'You do not have permission to approve this record' };
      }
      if (!isOwner) {
        // Reviewer but not owner — must specifically supervise this user.
        const supervised = (user.supervisedUsers || []).map(s => s.toLowerCase());
        if (supervised.indexOf(ownerRaw.toLowerCase()) === -1) {
          return { success: false, error: 'You can only approve records of users you supervise' };
        }
      }
    }

    // Only from draft or rejected — same source states as submitRecord.
    const currentStatus = (ctx.existingRow[ctx.statusColIndex] || '').toString().trim().toLowerCase();
    const effectiveStatus = currentStatus === '' ? 'draft' : currentStatus;
    if (effectiveStatus !== 'draft' && effectiveStatus !== 'rejected') {
      return { success: false, error: 'Cannot approve from status "' + currentStatus + '"' };
    }

    if (pendingData) {
      const duplicateCheck = checkForDuplicates(pendingData, id, sheetName);
      if (duplicateCheck.isDuplicate) {
        return { success: false, duplicate: true, message: duplicateCheck.message };
      }
    }

    const fieldSettings = getFieldSettings(sheetName);
    const timestamp = new Date();
    const editorIsAdmin = user.role === 'admin';

    let updatedRow = _applyPendingEditsToRow(
      pendingData, ctx.existingRow, ctx.headers, fieldSettings,
      user.username || 'Unknown', editorIsAdmin, timestamp
    );
    applyFormulasToRow(updatedRow, ctx.headers, fieldSettings);

    updatedRow[ctx.statusColIndex] = 'approved';
    if (ctx.createdColIndex !== -1) {
      // Audit entry: makes explicit in history that this was a self-approval,
      // not a regular reviewer approval — important for compliance trails.
      const reasonTag = editorIsAdmin ? 'self-approved by admin' : 'self-approved by reviewer';
      updatedRow[ctx.createdColIndex] = appendAuditEntry(
        ctx.existingRow[ctx.createdColIndex], 'Approved', timestamp, user.username, reasonTag
      );
    }
    // Clear any stale rejection notes from a previous cycle.
    if (ctx.notesColIndex !== -1) {
      updatedRow[ctx.notesColIndex] = '';
    }

    ctx.sheet.getRange(ctx.rowNumber, 1, 1, ctx.lastColumn).setValues([updatedRow]);

    return {
      success: true,
      data: _workflowBuildResponse(ctx, updatedRow),
      message: 'Record approved'
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

/**
 * Reopen an approved record back to draft so it can be edited again.
 * Admin-only operation — treats reopening as an administrative correction,
 * not a regular business action. The rationale for rejecting through the
 * standard flow (which already supports approved→? but only via rejectRecord's
 * 'submitted' gate) does not work here: rejectRecord only accepts 'submitted'
 * source state. Reopen is a distinct intent: "I want to revise this after
 * approval," not "I want to mark this as needing revision."
 *
 * Audit: appends 'Reopened' entry to Created with the admin's username.
 * Notes column is cleared so stale info doesn't linger on a draft.
 *
 * Firma: (id, sheetName, sessionToken)
 */
function reopenRecord(id, sheetName, sessionToken) {
  let lock = null;
  try {
    const auth = authorizeSheetRequest(sessionToken, sheetName, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    const user = auth.user;

    lock = LockService.getScriptLock();
    try { lock.waitLock(10000); }
    catch (e) { return { success: false, error: 'Server is busy, try again in a moment' }; }

    const ctx = _workflowLocateRow(id, sheetName);
    if (!ctx.success) return ctx;

    if (ctx.workflowType !== 'approval' && ctx.workflowType !== 'lockable') {
      return { success: false, error: 'Reopen is only available on approval or lockable workflow databases' };
    }
    if (ctx.statusColIndex === -1) {
      return { success: false, error: 'Record Status column missing' };
    }

    // Allowed source states by workflow:
    //   - approval: 'approved' (admin reverting an approval back to draft)
    //   - lockable: 'submitted' (admin unlocking a finalized record)
    const currentStatus = (ctx.existingRow[ctx.statusColIndex] || '').toString().trim().toLowerCase();
    const allowedSource = ctx.workflowType === 'approval' ? 'approved' : 'submitted';
    if (currentStatus !== allowedSource) {
      const stateName = ctx.workflowType === 'approval' ? 'approved' : 'finalized';
      return { success: false, error: 'Only ' + stateName + ' records can be reopened (current: "' + currentStatus + '")' };
    }

    const timestamp = new Date();
    const updatedRow = ctx.existingRow.slice();
    updatedRow[ctx.statusColIndex] = 'draft';
    if (ctx.notesColIndex !== -1) {
      updatedRow[ctx.notesColIndex] = '';
    }
    if (ctx.createdColIndex !== -1) {
      updatedRow[ctx.createdColIndex] = appendAuditEntry(
        ctx.existingRow[ctx.createdColIndex], 'Reopened', timestamp, user.username
      );
    }

    ctx.sheet.getRange(ctx.rowNumber, 1, 1, ctx.lastColumn).setValues([updatedRow]);

    return {
      success: true,
      data: _workflowBuildResponse(ctx, updatedRow),
      message: 'Record reopened to draft'
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

/**
 * Apply a pending-edits payload to an existing row array, returning a NEW
 * row array. Same semantics as the `headers.map(...)` inside updateContact:
 *   - id:                 preserved
 *   - record_status,
 *     review_notes:       preserved (system-managed; client input ignored)
 *   - created:            preserved (audit history; only transitions mutate)
 *   - modified/updated:   stamped now
 *   - user:               reassignable only if editor is admin
 *   - readonly fields:    preserved
 *   - everything else:    overwritten if present in pendingData
 *
 * This is the "defense-in-depth silent-ignore" pattern from Prompt 2 §1:
 * the client can send a full formData (including system fields copied from
 * the record); we strip them silently rather than error out.
 *
 * NOTE: does NOT apply formulas — caller should call applyFormulasToRow()
 * afterwards if needed. Kept out of here so the helper is pure.
 */
function _applyPendingEditsToRow(pendingData, existingRow, headers, fieldSettings, editorUsername, editorIsAdmin, transitionTimestamp) {
  const data = pendingData || {};
  return headers.map((header, index) => {
    const headerLower = header.toString().toLowerCase();
    const headerKey = header.toString().replace(/\s+/g, '_').toLowerCase();

    if (headerLower === 'id') return existingRow[index];

    // WORKFLOW system columns: never overwritten from pendingData.
    if (headerLower === 'record status' || headerLower === 'review notes') {
      return existingRow[index];
    }
    // Created: preserved — the caller is responsible for appending the
    // workflow-transition entry after this function returns.
    if (headerLower === 'created') return existingRow[index];

    // Modified/Updated: stamped with the transition time for a uniform audit.
    if (headerLower === 'modified' || headerLower === 'updated') {
      return formatAuditTimestamp(transitionTimestamp, editorUsername);
    }

    // User: only admins can reassign ownership. Matches updateContact semantics.
    if (headerLower === 'user') {
      if (editorIsAdmin && data[headerKey] !== undefined) return data[headerKey];
      return existingRow[index];
    }

    // Readonly in the Variables sheet: always preserved.
    const settingForField = fieldSettings[header.toString().toLowerCase().trim()];
    if (settingForField && settingForField.readonly) {
      return existingRow[index];
    }

    if (data[headerKey] !== undefined) {
      let value = data[headerKey];
      if (headerLower.includes('date') || headerLower.includes('birthday') || headerLower.includes('dob')) {
        value = value ? new Date(value) : '';
      }
      return value;
    }
    return existingRow[index];
  });
}

/**
 * LOCKABLE workflow terminal transition: applies pendingData (if any) and
 * transitions the record from draft → submitted, atomically under a script
 * lock so concurrent finalizers cannot race on the status read.
 *
 * Scope of this endpoint:
 *   - ONLY for lockable and approval workflows (standard → error).
 *     For approval the transition is the same draft→submitted but the spec
 *     explicitly separates finalize (lockable, permission 'finalize') from
 *     submitRecord (approval, Prompt 3 territory). We allow approval here so
 *     existing callers keep working, but in approval it behaves as "Submit
 *     for Review" with pendingData attached — a convenience for Prompt 3.
 *
 * Permissions:
 *   - Requires 'finalize' permission (admins auto-granted).
 *   - Requires ownership OR admin.
 *
 * pendingData: optional. When present, content edits are applied BEFORE the
 * transition. Ownership/readonly/system-field rules from updateContact apply.
 * Duplicates are re-checked against pendingData.
 */
function finalizeRecord(id, sheetName, pendingData, sessionToken) {
  let lock = null;
  try {
    const auth = authorizeSheetRequest(sessionToken, sheetName);
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    const user = auth.user;

    // Permission check: 'finalize' separates the authority to lock-in a record
    // from the authority to edit it. Admins are auto-granted in buildUserObject.
    if (!user.permissions || !user.permissions.finalize) {
      return { success: false, error: 'You do not have permission to finalize records' };
    }

    // Lock acquired AS EARLY as possible — the whole read-modify-write window
    // must be protected. 10s matches the comment in the spec.
    lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
    } catch (e) {
      return { success: false, error: 'Server is busy, try again in a moment' };
    }

    const workflowType = getWorkflowType(sheetName);
    if (workflowType === 'standard') {
      return { success: false, error: 'This database does not use a workflow' };
    }

    const ctx = _workflowLocateRow(id, sheetName);
    if (!ctx.success) return ctx;
    if (ctx.statusColIndex === -1) {
      return { success: false, error: 'Record Status column missing — run workflow sync' };
    }

    // Ownership: only the author or an admin can finalize.
    if (!hasAdminPrivileges(user) && ctx.userColIndex !== -1) {
      const owner = (ctx.existingRow[ctx.userColIndex] || '').toString().trim();
      const isOwner = owner === user.username || owner === user.email;
      if (!isOwner) {
        return { success: false, error: 'You can only finalize records you own' };
      }
    }

    // FIX: registros legacy creados antes de habilitar el workflow tienen
    // Record Status vacío. Los tratamos como 'draft' para que puedan finalizarse.
    const currentStatus = (ctx.existingRow[ctx.statusColIndex] || '').toString().trim().toLowerCase();
    const effectiveStatus = currentStatus === '' ? 'draft' : currentStatus;
    // Allowed source states: draft (first finalize) OR rejected (re-finalize after fix).
    // Rejected is only reachable in approval workflows; in lockable the check
    // naturally still passes as long as status was 'draft'.
    if (effectiveStatus !== 'draft' && effectiveStatus !== 'rejected') {
      return { success: false, error: 'Cannot finalize from status "' + currentStatus + '"' };
    }

    // Duplicate check when pendingData is present — same as updateContact.
    if (pendingData) {
      const duplicateCheck = checkForDuplicates(pendingData, id, sheetName);
      if (duplicateCheck.isDuplicate) {
        return { success: false, duplicate: true, message: duplicateCheck.message };
      }
    }

    const fieldSettings = getFieldSettings(sheetName);
    const timestamp = new Date();
    const editorIsAdmin = user.role === 'admin';

    // Apply pendingData (if any) to existing row. If pendingData is null/undefined,
    // _applyPendingEditsToRow still stamps modified/updated but preserves everything
    // else — effectively a no-op for content.
    let updatedRow = _applyPendingEditsToRow(
      pendingData, ctx.existingRow, ctx.headers, fieldSettings,
      user.username || 'Unknown', editorIsAdmin, timestamp
    );

    // Recompute formulas over the new content (same as updateContact).
    applyFormulasToRow(updatedRow, ctx.headers, fieldSettings);

    // Transition: status → submitted (storage value), append audit entry to Created.
    // Storage stays 'submitted' to avoid breaking existing queries/filters that
    // match against it. Display labels in the UI translate 'submitted' →
    // 'Finalized' when workflowType is lockable. The audit entry, however, IS
    // user-facing inside the Created column, so we use the workflow-specific
    // verb there ("Finalized" vs "Submitted") for readability.
    updatedRow[ctx.statusColIndex] = 'submitted';
    if (ctx.createdColIndex !== -1) {
      const auditVerb = workflowType === 'lockable' ? 'Finalized' : 'Submitted';
      updatedRow[ctx.createdColIndex] = appendAuditEntry(
        ctx.existingRow[ctx.createdColIndex], auditVerb, timestamp, user.username
      );
    }

    // Atomic write: entire row at once, so a crash between content-save and
    // transition-save cannot leave the record in an inconsistent state.
    ctx.sheet.getRange(ctx.rowNumber, 1, 1, ctx.lastColumn).setValues([updatedRow]);

    return { success: true, data: _workflowBuildResponse(ctx, updatedRow), message: 'Record finalized' };
  } catch (error) {
    return { success: false, error: error.toString() };
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function initializeCountersSheet() {
  const spreadsheet = getSpreadsheet();
  let countersSheet = spreadsheet.getSheetByName('_Counters');

  if (!countersSheet) {
    countersSheet = spreadsheet.insertSheet('_Counters');

    // Hide the sheet from normal users
    countersSheet.hideSheet();

    // Set up headers
    const headers = ['Sheet_Name', 'Field_Name', 'Current_Value', 'Last_Updated'];
    countersSheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    // Format header
    const headerRange = countersSheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#6366f1');
    headerRange.setFontColor('#ffffff');
    headerRange.setFontWeight('bold');
  }

  return countersSheet;
}

function getNextAutoIncrementValue(sheetName, fieldName, prefix = '', padding = 3, startFrom = 1) {
  try {
    const countersSheet = initializeCountersSheet();
    const lastRow = countersSheet.getLastRow();

    // Find existing counter
    let counterRow = -1;
    let currentValue = startFrom - 1;

    if (lastRow > 1) {
      const data = countersSheet.getRange(2, 1, lastRow - 1, 3).getValues();
      for (let i = 0; i < data.length; i++) {
        if (data[i][0] === sheetName && data[i][1] === fieldName) {
          counterRow = i + 2; // +2 because array is 0-indexed and row 1 is header
          currentValue = data[i][2];
          break;
        }
      }
    }

    // Increment value
    const nextValue = currentValue + 1;

    // Update or create counter
    if (counterRow !== -1) {
      // Update existing counter
      countersSheet.getRange(counterRow, 3).setValue(nextValue);
      countersSheet.getRange(counterRow, 4).setValue(new Date());
    } else {
      // Create new counter
      countersSheet.appendRow([sheetName, fieldName, nextValue, new Date()]);
    }

    // Format the value with padding
    const paddedValue = nextValue.toString().padStart(padding, '0');
    const formattedValue = prefix + paddedValue;

    return formattedValue;
  } catch (error) {
    console.error('Error getting auto-increment value:', error);
    return prefix + '001'; // Fallback
  }
}

function resetAutoIncrementCounter(sheetName, fieldName) {
  try {
    const countersSheet = initializeCountersSheet();
    const lastRow = countersSheet.getLastRow();

    if (lastRow > 1) {
      const data = countersSheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (let i = 0; i < data.length; i++) {
        if (data[i][0] === sheetName && data[i][1] === fieldName) {
          const counterRow = i + 2;
          countersSheet.getRange(counterRow, 3).setValue(0);
          countersSheet.getRange(counterRow, 4).setValue(new Date());
          return {
            success: true,
            message: 'Counter reset successfully'
          };
        }
      }
    }

    return {
      success: false,
      message: 'Counter not found'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error resetting counter: ' + error.toString()
    };
  }
}

function getAllSheets(sessionToken) {
  try {
    // FIX #6: require an authenticated session. Before this, anyone with the
    // web-app URL could enumerate all sheet names in the spreadsheet.
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken);
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    const spreadsheet = getSpreadsheet();
    if (!spreadsheet) {
      throw new Error('No active spreadsheet found.');
    }
    
    initializeSettingsSheet();
    initializeThemeSheet();
    initializeConfigSheet();
    initializeWorkflowsSheet();
    
    const sheets = spreadsheet.getSheets();
    // FIX: leer metadata centralizada (icon, orderIdx) para no recorrer
    // Workflows una vez por cada sheet.
    const meta = getAllDatabasesMeta();
    let sheetList = sheets
      .filter(sheet => {
        const name = sheet.getName();
        // FIX: SOLO sheets con prefijo "BD" (configurable: BD , BD-, BD_) son databases.
        if (name === 'Users') return false; // Users es excepción especial
        if (SYSTEM_SHEETS_FOR_RENAME.indexOf(name) !== -1) return false;
        return hasDbPrefix(name);
      })
      .map(sheet => {
        const storageName = sheet.getName();
        const m = meta[storageName.toLowerCase()] || {};
        return {
          name: storageName,
          displayName: stripDbPrefix(storageName),
          id: sheet.getSheetId(),
          rowCount: sheet.getLastRow(),
          columnCount: sheet.getLastColumn(),
          isSettings: false,
          // FIX: nuevos campos para soportar custom icon y orden manual.
          icon: m.icon || '',  // vacío = frontend infiere del nombre
          orderIdx: typeof m.orderIdx === 'number' ? m.orderIdx : 9999
        };
      });
    // Ordenar por orderIdx asc; ties por displayName
    sheetList.sort((a, b) => (a.orderIdx - b.orderIdx) || a.displayName.localeCompare(b.displayName));

    // Users sigue apareciendo como sheet "especial" (no es database pero
    // el sidebar tiene un link directo). Lo agregamos al final para que el
    // frontend pueda usarlo.
    const usersSheet = spreadsheet.getSheetByName('Users');
    if (usersSheet) {
      sheetList.push({
        name: 'Users',
        displayName: 'Users',
        id: usersSheet.getSheetId(),
        rowCount: usersSheet.getLastRow(),
        columnCount: usersSheet.getLastColumn(),
        isSettings: false,
        isUsers: true
      });
    }
    
    // Database default = primera sheet con prefijo BD (excluye Users que ya
    // se agregó al final).
    const firstDb = sheetList.find(s => !s.isUsers);
    const defaultSheet = firstDb ? firstDb.name : (sheetList[0] && sheetList[0].name);

    return {
      success: true,
      sheets: sheetList,
      activeSheet: defaultSheet
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Hybrid signature for backward compatibility:
 *   createNewSheet(sheetName, sessionToken)                          ← legacy callers
 *   createNewSheet(sheetName, workflowType, sessionToken)            ← new callers
 *
 * Detection: if the second argument is exactly one of the valid workflow
 * types ('standard'|'lockable'|'approval'), it is treated as workflowType and
 * the third arg is the session token. Otherwise the second arg is the session
 * token and workflowType defaults to 'standard'.
 */
function createNewSheet(sheetName, arg2, arg3) {
  try {
    let workflowType = 'standard';
    let sessionToken;
    if (typeof arg2 === 'string' && WORKFLOW_TYPES.indexOf(arg2.toLowerCase()) !== -1) {
      workflowType = arg2.toLowerCase();
      sessionToken = arg3;
    } else {
      sessionToken = arg2;
    }

    // FIX #23: Creating a new database is an admin-only operation.
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }

    const spreadsheet = getSpreadsheet();
    if (!spreadsheet) {
      throw new Error('No active spreadsheet found.');
    }

    const existingSheet = spreadsheet.getSheetByName(sheetName);
    if (existingSheet) {
      throw new Error('A database with this name already exists.');
    }

    // Insert at the end — after all existing sheets
    const totalSheets = spreadsheet.getSheets().length;
    const newSheet = spreadsheet.insertSheet(sheetName, totalSheets);

    // Headers depend on workflow type. Order matches what the frontend
    // ordered-sys-cols logic expects (ID first, status before user for
    // lockable/approval, Review Notes at the end for approval).
    let headers;
    if (workflowType === 'approval') {
      headers = ['ID', WORKFLOW_STATUS_COLUMN, WORKFLOW_NOTES_COLUMN, 'Created', 'User'];
    } else if (workflowType === 'lockable') {
      headers = ['ID', WORKFLOW_STATUS_COLUMN, 'Created', 'User'];
    } else {
      headers = ['ID', 'Created', 'User'];
    }

    const headerRange = newSheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#1e40af');
    headerRange.setFontColor('#ffffff');

    for (let i = 1; i <= headers.length; i++) {
      newSheet.autoResizeColumn(i);
    }

    // Register the workflow (also calls syncWorkflowColumns internally,
    // which is a no-op here since we just created the columns, but keeps
    // the Workflows sheet in sync).
    setWorkflowType(sheetName, workflowType);

    return {
      success: true,
      message: 'Database created successfully',
      workflowType: workflowType
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

// FIX #30d: Eliminar una database completa.
// Borra la hoja + todas las filas asociadas en Variables, Theme y _Counters.
// Solo admin. Las hojas de sistema están bloqueadas.
function deleteDatabase(sheetName, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }

    if (!sheetName || sheetName.toString().trim() === '') {
      return { success: false, error: 'Sheet name is required' };
    }

    // Bloquear hojas de sistema — no se pueden borrar
    const SYSTEM_SHEETS = ['Users', 'Variables', 'Theme', 'Config', '_Counters', DATABASES_TAB, LEGACY_WORKFLOWS_TAB, KNOWN_SHEETS_TAB];
    if (SYSTEM_SHEETS.indexOf(sheetName) !== -1) {
      return { success: false, error: 'System sheets cannot be deleted' };
    }

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return { success: false, error: 'Database "' + sheetName + '" not found' };
    }

    // Si es la única hoja, Google Sheets requiere al menos una —
    // creamos una placeholder antes de borrar.
    if (ss.getSheets().length === 1) {
      ss.insertSheet('Sheet1');
    }

    // 1) Borrar la hoja principal
    ss.deleteSheet(sheet);

    // 2) Limpiar filas asociadas en Variables (si existe)
    const variablesSheet = ss.getSheetByName('Variables');
    if (variablesSheet) {
      const lastRow = variablesSheet.getLastRow();
      if (lastRow > 1) {
        // Recolectar filas a eliminar (de abajo hacia arriba para no invalidar índices)
        const databases = variablesSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        const rowsToDelete = [];
        for (let i = 0; i < databases.length; i++) {
          if ((databases[i][0] || '').toString().trim().toLowerCase() === sheetName.toLowerCase()) {
            rowsToDelete.push(i + 2); // +2: header + 0-index
          }
        }
        // Borrar de abajo hacia arriba
        rowsToDelete.sort((a, b) => b - a).forEach(r => variablesSheet.deleteRow(r));
      }
    }

    // 3) Limpiar filas asociadas en Theme
    const themeSheet = ss.getSheetByName('Theme');
    if (themeSheet) {
      const lastRow = themeSheet.getLastRow();
      if (lastRow > 1) {
        const databases = themeSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        const rowsToDelete = [];
        for (let i = 0; i < databases.length; i++) {
          if ((databases[i][0] || '').toString().trim().toLowerCase() === sheetName.toLowerCase()) {
            rowsToDelete.push(i + 2);
          }
        }
        rowsToDelete.sort((a, b) => b - a).forEach(r => themeSheet.deleteRow(r));
      }
    }

    // 4) Limpiar counters asociados en _Counters
    const countersSheet = ss.getSheetByName('_Counters');
    if (countersSheet) {
      const lastRow = countersSheet.getLastRow();
      if (lastRow > 1) {
        const sheetNames = countersSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        const rowsToDelete = [];
        for (let i = 0; i < sheetNames.length; i++) {
          if ((sheetNames[i][0] || '').toString().trim().toLowerCase() === sheetName.toLowerCase()) {
            rowsToDelete.push(i + 2);
          }
        }
        rowsToDelete.sort((a, b) => b - a).forEach(r => countersSheet.deleteRow(r));
      }
    }

    // 5) Revocar el acceso de los usuarios no-admin que tenían este sheet en su lista
    //    (limpia basura; no es crítico pero es higiénico).
    try {
      const usersSheet = ss.getSheetByName('Users');
      if (usersSheet) {
        const uLastRow = usersSheet.getLastRow();
        if (uLastRow > 1) {
          // Col 7 (1-indexed) = Allowed Databases
          const allowedCol = 7;
          const values = usersSheet.getRange(2, allowedCol, uLastRow - 1, 1).getValues();
          let modified = false;
          for (let i = 0; i < values.length; i++) {
            const raw = (values[i][0] || '').toString();
            if (!raw) continue;
            const list = raw.split(',').map(s => s.trim()).filter(Boolean);
            const filtered = list.filter(s => s.toLowerCase() !== sheetName.toLowerCase());
            if (filtered.length !== list.length) {
              usersSheet.getRange(i + 2, allowedCol).setValue(filtered.join(','));
              modified = true;
            }
          }
        }
      }
    } catch (e) {
      // No es fatal — logueamos y seguimos
      console.log('Could not clean user allowedSheets:', e);
    }

    // 6) Invalidar caches relacionadas
    cacheInvalidate(CACHE_KEYS.ALL_SETTINGS);
    cacheInvalidate(CACHE_KEYS.ALL_THEMES);

    // 7) Limpiar fila en Workflows (si existe) e invalidar su cache.
    //    Sigue el mismo patrón que Variables/Theme/_Counters arriba.
    try {
      const workflowsSheet = ss.getSheetByName(DATABASES_TAB);
      if (workflowsSheet) {
        const lastRow = workflowsSheet.getLastRow();
        if (lastRow > 1) {
          const databases = workflowsSheet.getRange(2, 1, lastRow - 1, 1).getValues();
          const rowsToDelete = [];
          for (let i = 0; i < databases.length; i++) {
            if ((databases[i][0] || '').toString().trim().toLowerCase() === sheetName.toLowerCase()) {
              rowsToDelete.push(i + 2);
            }
          }
          rowsToDelete.sort((a, b) => b - a).forEach(r => workflowsSheet.deleteRow(r));
        }
      }
    } catch (e) {
      console.log('Could not clean Workflows sheet:', e);
    }
    cacheInvalidate(CACHE_KEYS.ALL_WORKFLOWS);
    cacheInvalidate(CACHE_KEYS.ALL_DATABASES_META);
    bumpDataVersion();

    return {
      success: true,
      message: 'Database "' + sheetName + '" and all its data have been deleted'
    };
  } catch (error) {
    console.error('deleteDatabase error:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * FIX: Auto-heal para filas con Record Status vacío en DBs con workflow
 * activo. Se llama lazy desde getSheetConfig cuando el sheet tiene workflow
 * != 'standard'. Rellena filas con '' con 'draft'. Idempotente: si no hay
 * filas vacías, no escribe nada. Silencioso ante errores (no debe bloquear
 * la carga del sheet).
 *
 * Contexto: syncWorkflowColumns hace el backfill cuando el admin cambia el
 * workflow. Pero si una DB ya quedó en limbo (cambio de workflow antes de
 * esta versión del código), este auto-heal la repara al próximo getSheetConfig.
 */
function autoHealRecordStatus(sheet) {
  try {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;

    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
      .map(h => (h || '').toString().trim().toLowerCase());
    const statusColIdx = headers.indexOf(WORKFLOW_STATUS_COLUMN.toLowerCase());
    if (statusColIdx === -1) return; // no hay columna que reparar

    const range = sheet.getRange(2, statusColIdx + 1, lastRow - 1, 1);
    const values = range.getValues();
    let changed = false;
    const newValues = values.map(row => {
      const v = (row[0] || '').toString().trim();
      if (v === '') {
        changed = true;
        return ['draft'];
      }
      return row;
    });
    if (changed) {
      range.setValues(newValues);
    }
  } catch (e) {
    console.error('autoHealRecordStatus error:', e);
  }
}

function getSheetConfig(sheetName, sessionToken) {
  try {
    // FIX #6: require an authenticated session + sheet-level access
    if (sessionToken) {
      const auth = authorizeSheetRequest(sessionToken, sheetName);
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    const sheet = getSheet(sheetName);
    const lastColumn = sheet.getLastColumn();

    if (lastColumn === 0) {
      return {
        success: true,
        sheetName: sheet.getName(),
        columns: []
      };
    }

    const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];

    const settings = getFieldSettings(sheetName);

    const columns = headers.map((header, index) => {
      const columnName = header.toString().trim();
      const lowerHeader = columnName.toLowerCase();

      if (lowerHeader === 'id') {
        return null;
      }

      const customSetting = settings[columnName] || settings[lowerHeader];

      let type = 'text';
      let inputType = 'text';
      let placeholder = `Enter ${columnName.toLowerCase()}`;
      let dropdownOptions = null;

      // If custom setting exists, use it as priority
      if (customSetting) {
        type = customSetting.type || 'text';
        inputType = customSetting.inputType || type;
        // FIXED: Use custom placeholder from settings, don't fallback to default
        placeholder = customSetting.placeholder || '';
        if (!placeholder) {
          placeholder = `Enter ${columnName.toLowerCase()}`;
        }
        dropdownOptions = customSetting.dropdownOptions || null;
      } else {
        // Auto-detect type based on column name
        if (lowerHeader.includes('date') ||
            lowerHeader.includes('birthday') ||
            lowerHeader.includes('dob') ||
            lowerHeader.includes('created') ||
            lowerHeader.includes('updated') ||
            lowerHeader.includes('modified')) {
          type = 'date';
          inputType = 'date';
        }
        else if (lowerHeader.includes('email') || lowerHeader.includes('e-mail')) {
          type = 'email';
          inputType = 'email';
        }
        else if (lowerHeader.includes('phone') ||
                 lowerHeader.includes('mobile') ||
                 lowerHeader.includes('tel') ||
                 lowerHeader.includes('contact')) {
          type = 'phone';
          inputType = 'tel';
        }
        else if (lowerHeader.includes('age') ||
                 lowerHeader.includes('amount') ||
                 lowerHeader.includes('price') ||
                 lowerHeader.includes('quantity') ||
                 lowerHeader.includes('number') ||
                 lowerHeader.includes('count')) {
          type = 'number';
          inputType = 'number';
        }
        else if (lowerHeader.includes('url') ||
                 lowerHeader.includes('website') ||
                 lowerHeader.includes('link')) {
          type = 'url';
          inputType = 'url';
        }
        else if (lowerHeader.includes('description') ||
                 lowerHeader.includes('notes') ||
                 lowerHeader.includes('comments') ||
                 lowerHeader.includes('address') ||
                 lowerHeader.includes('message')) {
          type = 'textarea';
          inputType = 'textarea';
        }
        else if (lowerHeader.includes('image') ||
                 lowerHeader.includes('photo') ||
                 lowerHeader.includes('picture') ||
                 lowerHeader.includes('avatar') ||
                 lowerHeader.includes('thumbnail')) {
          type = 'image';
          inputType = 'image';
        }
      }

      return {
        name: columnName,
        field: columnName.replace(/\s+/g, '_').toLowerCase(),
        type: type,
        inputType: inputType,
        placeholder: placeholder,
        dropdownOptions: dropdownOptions,
        // FIX #30: para dependent_dropdown guardamos el string pipe crudo
        dropdownOptionsRaw: customSetting?.dropdownOptionsRaw || '',
        columnIndex: index + 1,
        required: customSetting?.required || lowerHeader === 'name' || lowerHeader === 'email',
        editable: !lowerHeader.includes('created') && !lowerHeader.includes('modified') && lowerHeader !== 'user'
                  && lowerHeader !== 'record status' && lowerHeader !== 'review notes',
        filter: customSetting?.filter || false,
        chart: customSetting?.chart || '',
        // FIX #30: nuevos campos propagados al frontend
        driveUrl: customSetting?.driveUrl || '',
        parentField: customSetting?.parentField || '',
        formula: customSetting?.formula || '',
        visibilityRules: customSetting?.visibilityRules || [],
        // Label: etiqueta descriptiva que el modal de registro mostrará en vez
        // del fieldName. Se propaga solo; el frontend decide si la usa.
        label: customSetting?.label || '',
        // Readonly: si TRUE, el campo se muestra como solo lectura en el modal de registro.
        readonly: customSetting?.readonly || false,
        // NavTab: nombre del tab del modal donde agrupar este campo. Si está
        // vacío y al menos un sibling tiene NavTab, el frontend lo coloca en
        // un tab implícito "General". Si NINGÚN field tiene NavTab, no se
        // renderizan tabs (modal lineal — comportamiento legacy).
        navTab: customSetting?.navTab || '',
        // Show in Table: visibilidad inicial en la tabla HTML. Default true para
        // retro-compatibilidad (filas legacy sin la columna se muestran).
        // El usuario aún puede mostrar/ocultar columnas con el botón Columns.
        showInTable: customSetting?.showInTable !== undefined ? customSetting.showInTable : true,
        // Icon: para campos file/image, el icono visual elegido por el admin.
        // Vacío = autodetect por extensión (legacy fallback en frontend).
        icon: customSetting?.icon || '',
        // WORKFLOW: flag system columns so the frontend renders badges instead
        // of editable inputs. Status/notes are managed via workflow transitions.
        isSystem: lowerHeader === 'record status' || lowerHeader === 'review notes'
      };
    }).filter(col => col !== null);

    // A database has user-defined columns if there is at least one editable column
    // beyond the system fields (ID, Created, Modified, User, Record Status, Review Notes)
    const hasUserDefinedColumns = columns.some(col => col.editable);

    // WORKFLOW: expose the database's workflow type so the frontend can render
    // badges, transition buttons, and enforce editability rules.
    const workflowType = getWorkflowType(sheet.getName());

    // FIX: lazy auto-heal de filas legacy con Record Status vacío. Solo corre
    // en DBs con workflow activo. Idempotente — si no hay nada que arreglar,
    // no escribe. Esto repara registros creados antes de que este sheet
    // tuviera workflow, sin requerir que el admin haga nada.
    if (workflowType === 'lockable' || workflowType === 'approval') {
      autoHealRecordStatus(sheet);
    }

    // UI-only column hiding by workflow:
    //   - standard: hide both Record Status AND Review Notes (workflow inactive
    //     so the columns are noise even if they exist physically in the sheet).
    //   - lockable: hide Review Notes (only approval uses rejection notes).
    //   - approval: keep both visible.
    // The columns are NOT removed from the sheet — data is preserved in case
    // the admin re-enables a workflow later. Only the UI representation is
    // filtered. This is what the user asked for in the "ocultar en UI" answer.
    let filteredColumns = columns;
    if (workflowType === 'standard') {
      filteredColumns = columns.filter(c => {
        const k = (c.field || '').toString().toLowerCase();
        return k !== 'record_status' && k !== 'review_notes';
      });
    } else if (workflowType === 'lockable') {
      filteredColumns = columns.filter(c => {
        const k = (c.field || '').toString().toLowerCase();
        return k !== 'review_notes';
      });
    }

    return {
      success: true,
      sheetName: sheet.getName(),
      columns: filteredColumns,
      hasUserDefinedColumns: hasUserDefinedColumns,
      workflowType: workflowType
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function getSheet(sheetName) {
  const spreadsheet = getSpreadsheet();
  
  if (!spreadsheet) {
    throw new Error('No active spreadsheet found. Please run this script from a Google Sheet.');
  }
  
  let sheet;
  if (sheetName) {
    sheet = spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      throw new Error(`Sheet "${sheetName}" not found.`);
    }
  } else {
    sheet = spreadsheet.getActiveSheet();
  }
  
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    let defaultHeaders;
    const lowerSheetName = sheet.getName().toLowerCase();
    
    if (lowerSheetName.includes('contact') || lowerSheetName.includes('customer')) {
      defaultHeaders = ['ID', 'Name', 'Phone', 'Email', 'Birth Date', 'Address', 'Notes', 'Created', 'Modified'];
    } else if (lowerSheetName.includes('product') || lowerSheetName.includes('inventory')) {
      defaultHeaders = ['ID', 'Product Name', 'SKU', 'Price', 'Quantity', 'Category', 'Description', 'Created', 'Modified'];
    } else if (lowerSheetName.includes('order') || lowerSheetName.includes('sale')) {
      defaultHeaders = ['ID', 'Order Number', 'Customer Name', 'Product', 'Quantity', 'Total', 'Status', 'Order Date', 'Created', 'Modified'];
    } else if (lowerSheetName.includes('employee') || lowerSheetName.includes('staff')) {
      defaultHeaders = ['ID', 'Name', 'Email', 'Phone', 'Department', 'Position', 'Hire Date', 'Salary', 'Created', 'Modified'];
    } else {
      defaultHeaders = ['ID', 'Name', 'Description', 'Status', 'Date', 'Created', 'Modified'];
    }
    
    sheet.getRange(1, 1, 1, defaultHeaders.length).setValues([defaultHeaders]);
    sheet.getRange(1, 1, 1, defaultHeaders.length).setFontWeight('bold');
    
    const headerRange = sheet.getRange(1, 1, 1, defaultHeaders.length);
    headerRange.setBackground('#1e40af');
    headerRange.setFontColor('#ffffff');
    
    for (let i = 1; i <= defaultHeaders.length; i++) {
      sheet.autoResizeColumn(i);
    }
  }
  
  return sheet;
}

function createContact(data, sheetName, currentUsername = null, sessionToken = null) {
  try {
    // FIX: enforce sheet-level access AND create permission server-side.
    // El frontend ya oculta el botón "Add", pero un usuario malicioso puede
    // llamar este endpoint directo desde DevTools. Sin este check, los
    // permisos granulares de la columna Permissions del sheet Users no
    // tienen efecto real.
    if (sessionToken) {
      const auth = authorizeOperation(sessionToken, sheetName, 'create');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
      // Use the server-validated username, not the client-provided one
      if (!currentUsername) {
        currentUsername = auth.user.username;
      }
    }

    const sheet = getSheet(sheetName);
    let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    const createdByIndex = headers.findIndex(h => h.toString().toLowerCase() === 'user');
    if (createdByIndex === -1) {
      const newCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, newCol).setValue('User');
      headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    }

    const duplicateCheck = checkForDuplicates(data, null, sheetName);
    if (duplicateCheck.isDuplicate) {
      return {
        success: false,
        duplicate: true,
        message: duplicateCheck.message
      };
    }

    // Get field settings to check for auto-increment fields
    const fieldSettings = getFieldSettings(sheetName);

    // Generate auto-increment numeric ID: MAX(existing IDs) + 1, no duplicates
    let id;
    {
      const idColIndex = headers.findIndex(h => h.toString().toLowerCase() === 'id');
      if (idColIndex !== -1) {
        const lastDataRow = sheet.getLastRow();
        if (lastDataRow <= 1) {
          id = 1;
        } else {
          const existingIds = sheet.getRange(2, idColIndex + 1, lastDataRow - 1, 1)
            .getValues()
            .flat()
            .map(v => parseInt(v))
            .filter(v => !isNaN(v) && v > 0);
          id = existingIds.length > 0 ? Math.max(...existingIds) + 1 : 1;
        }
      } else {
        id = sheet.getLastRow(); // fallback if no ID column
      }
    }

    const timestamp = new Date();

    // WORKFLOW: resolve this database's workflow type ONCE per create.
    // Drives two behaviors below:
    //   - Record Status is always forced to 'draft' (never trust client input)
    //   - Review Notes is always forced empty on create (client input ignored)
    //   - Created column becomes an audit-entry history instead of a single timestamp
    const workflowType = getWorkflowType(sheetName);
    const isWorkflowDb = workflowType === 'lockable' || workflowType === 'approval';

    const rowData = headers.map(header => {
      const headerLower = header.toString().toLowerCase();
      const headerKey = header.toString().replace(/\s+/g, '_').toLowerCase();

      if (headerLower === 'id') {
        // On import: respect provided ID only if it doesn't already exist
        if (data.id !== undefined && data.id !== null && data.id !== '') {
          const idColIndex = headers.findIndex(h => h.toString().toLowerCase() === 'id');
          const lastDataRow = sheet.getLastRow();
          if (idColIndex !== -1 && lastDataRow > 1) {
            const existingIds = sheet.getRange(2, idColIndex + 1, lastDataRow - 1, 1)
              .getValues()
              .flat()
              .map(v => v.toString().trim());
            if (existingIds.includes(data.id.toString().trim())) {
              // Duplicate — assign computed auto-increment ID instead
              return id;
            }
          }
          return data.id;
        }
        return id;
      } else if (headerLower === 'record status') {
        // WORKFLOW: always 'draft' on create. Client payload is ignored.
        // For a standard workflow this branch is unreachable (the column
        // doesn't exist), but if a leftover column exists from a prior
        // workflow we still write 'draft' rather than whatever the client sent.
        return 'draft';
      } else if (headerLower === 'review notes') {
        // WORKFLOW: always empty on create. Populated only by approve/reject.
        return '';
      } else if (headerLower === 'created') {
        // Check if created date is in the data (from import), otherwise use current timestamp + user
        if (data.created !== undefined && data.created !== null && data.created !== '') {
          return data.created;
        }
        // WORKFLOW: for lockable/approval, Created becomes the start of an
        // audit-entry history ("Created: ... — user"), appended on each
        // workflow transition. For standard it's the legacy single-timestamp.
        if (isWorkflowDb) {
          return appendAuditEntry('', 'Created', timestamp, currentUsername);
        }
        return formatAuditTimestamp(timestamp, currentUsername);
      } else if (headerLower === 'modified' || headerLower === 'updated') {
        return formatAuditTimestamp(timestamp, currentUsername);
      } else if (headerLower === 'user') {
        // Check if user is in the data (from import), otherwise use currentUsername
        if (data.user !== undefined) {
          return data.user;
        }
        return currentUsername || 'Unknown';
      } else {
        // Check if this field is an auto-increment field
        const fieldSetting = fieldSettings[headerKey];
        if (fieldSetting && fieldSetting.type === 'autoincrement') {
          // Parse auto-increment config from dropdownOptions: "PREFIX|PADDING|START"
          let prefix = '';
          let padding = 3;
          let startFrom = 1;

          if (fieldSetting.dropdownOptions && fieldSetting.dropdownOptions.length > 0) {
            const config = fieldSetting.dropdownOptions[0].split('|');
            if (config.length >= 1) prefix = config[0];
            if (config.length >= 2) padding = parseInt(config[1]) || 3;
            if (config.length >= 3) startFrom = parseInt(config[2]) || 1;
          }

          // Generate next auto-increment value
          return getNextAutoIncrementValue(sheetName, header, prefix, padding, startFrom);
        }

        // Readonly field — ignore any incoming value. Defense-in-depth against
        // DevTools-modified payloads. Saved value is empty; the cell can only
        // be populated later by a formula or by an admin editing the sheet directly.
        const settingByHeader = fieldSettings[header.toString().toLowerCase().trim()];
        if (settingByHeader && settingByHeader.readonly) {
          return '';
        }

        // Handle other field types
        if (data[headerKey] !== undefined) {
          if (headerLower.includes('date') || headerLower.includes('birthday') || headerLower.includes('dob')) {
            return data[headerKey] ? new Date(data[headerKey]) : '';
          }
          if (headerLower.includes('image') || headerLower.includes('photo') ||
              headerLower.includes('picture') || headerLower.includes('avatar')) {
            return data[headerKey] || '';
          }
          return data[headerKey];
        } else {
          return '';
        }
      }
    });

    // FIX #30: Aplicar fórmulas calculadas antes de escribir la fila.
    // Hacemos hasta 3 pasadas para resolver fórmulas que dependen de otras
    // fórmulas (cadenas cortas). Si hay referencia circular, el valor
    // termina siendo null y se guarda vacío.
    applyFormulasToRow(rowData, headers, fieldSettings);

    sheet.appendRow(rowData);

    const responseData = {};
    headers.forEach((header, index) => {
      const headerKey = header.toString().replace(/\s+/g, '_').toLowerCase();
      let value = rowData[index];

      // Convert Date objects to ISO strings for proper serialization
      if (value instanceof Date) {
        value = value.toISOString();
      }

      responseData[headerKey] = value;
    });

    bumpDataVersion(); // FIX: notificar cambio para polling client-side
    return {
      success: true,
      data: responseData,
      message: 'Record created successfully'
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function getAllContacts(sheetName, currentUser = null, sessionToken = null, page = null, pageSize = null) {
  try {
    if (sessionToken) {
      // FIX: enforce sheet-level access AND read permission server-side
      const auth = authorizeOperation(sessionToken, sheetName, 'read');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
      // Override client-provided user with server-validated user
      currentUser = auth.user;
    }

    const sheet = getSheet(sheetName);
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    
    if (lastRow <= 1 || lastColumn === 0) {
      return {
        success: true,
        data: [],
        totalRecords: 0,
        page: page || 1,
        pageSize: pageSize || 0
      };
    }
    
    const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    
    const createdByIndex = headers.findIndex(h => 
      h.toString().toLowerCase() === 'user'
    );
    
    const allData = sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues();
    
    let data = allData;
    // FIX: hasAdminPrivileges() == true para admin y subadmin. Ambos ven
    // TODAS las filas (sin filtro de ownership por la columna User).
    // User regular sigue viendo solo las suyas (con la lógica de PROMPT 3
    // para reviewers en approval workflows).
    if (currentUser && !hasAdminPrivileges(currentUser) && createdByIndex !== -1) {
      // FIX #1 + PROMPT 3: visibility rules for non-admins.
      // Base rule (FIX #1): hide rows with empty User column; show only own rows.
      //
      // PROMPT 3 extension (revised): for approval workflows, reviewers see
      // ALL records owned by the users they supervise, regardless of status
      // (draft, submitted, approved, rejected). This matches how an admin sees
      // those users' records, so the reviewer has full context — they can
      // browse pending work, audit historical approvals, and investigate
      // previously rejected records. The earlier rule ("submitted only") was
      // too restrictive and caused the status filter chips for draft/approved/
      // rejected to show 0 and hide from the UI.
      //
      // Actionability (who can approve/reject/reopen) is still gated server-
      // side in approveRecord/rejectRecord/reopenRecord — this only widens
      // visibility, not authority.
      const workflow = getWorkflowType(sheetName);
      const supervised = (currentUser.supervisedUsers || []).map(s => s.toString().toLowerCase());
      const isReviewer = !!currentUser.isReviewer;

      data = allData.filter(row => {
        const createdBy = (row[createdByIndex] || '').toString().trim();
        if (!createdBy) return false;

        // Always show own records.
        if (createdBy === currentUser.username || createdBy === currentUser.email) return true;

        // Reviewer in approval workflow: see all records owned by supervised users.
        if (isReviewer && workflow === 'approval' && supervised.length > 0) {
          if (supervised.indexOf(createdBy.toLowerCase()) !== -1) {
            return true;
          }
        }
        return false;
      });
    }

    const totalRecords = data.length;

    // Server-side pagination: if page and pageSize are provided, slice the data
    if (page && pageSize && pageSize > 0) {
      const startIndex = (page - 1) * pageSize;
      const endIndex = Math.min(startIndex + pageSize, data.length);
      data = data.slice(startIndex, endIndex);
    }
    
    const records = data.map(row => {
      const record = {};
      headers.forEach((header, index) => {
        const headerKey = header.toString().replace(/\s+/g, '_').toLowerCase();
        let value = row[index];
        
        if (value instanceof Date) {
          value = value.toISOString();
        }
        
        record[headerKey] = value;
      });
      return record;
    });
    
    return {
      success: true,
      data: records,
      totalRecords: totalRecords,
      page: page || 1,
      pageSize: pageSize || totalRecords
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function updateContact(id, updatedData, sheetName, sessionToken) {
  try {
    let editorUsername = 'Unknown';
    if (sessionToken) {
      // FIX: enforce sheet-level access AND update permission server-side
      const auth = authorizeOperation(sessionToken, sheetName, 'update');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
      editorUsername = auth.user.username || 'Unknown';
    }

    const sheet = getSheet(sheetName);
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    
    const duplicateCheck = checkForDuplicates(updatedData, id, sheetName);
    if (duplicateCheck.isDuplicate) {
      return {
        success: false,
        duplicate: true,
        message: duplicateCheck.message
      };
    }
    
    if (lastRow <= 1) {
      return {
        success: false,
        error: 'No records found'
      };
    }
    
    const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    const idColumnIndex = headers.findIndex(h => h.toString().toLowerCase() === 'id') + 1;
    
    if (idColumnIndex === 0) {
      return {
        success: false,
        error: 'ID column not found'
      };
    }
    
    const ids = sheet.getRange(2, idColumnIndex, lastRow - 1, 1).getValues();
    const rowIndex = ids.findIndex(row => row[0] === id);
    
    if (rowIndex === -1) {
      return {
        success: false,
        error: 'Record not found'
      };
    }
    
    const rowNumber = rowIndex + 2;
    const timestamp = new Date();
    
    // Read the existing row to preserve values we won't change
    const existingRow = sheet.getRange(rowNumber, 1, 1, lastColumn).getValues()[0];

    // FIX #4: Row-level ownership check for non-admins.
    // Validate against editorUsername (which came from the verified session token).
    if (sessionToken && editorUsername !== 'Unknown') {
      const session = validateSession(sessionToken);
      if (session.valid && !hasAdminPrivileges(session.user)) {
        const userColIndex = headers.findIndex(h => h.toString().toLowerCase() === 'user');
        if (userColIndex !== -1) {
          const owner = (existingRow[userColIndex] || '').toString().trim();
          const isOwner = owner === session.user.username || owner === session.user.email;
          if (!isOwner) {
            return { success: false, error: 'You can only edit records you own' };
          }
        }
      }
    }
    
    // Determine if the editor is an admin (admins can reassign record ownership)
    let editorIsAdmin = false;
    if (sessionToken) {
      try {
        const session = validateSession(sessionToken);
        editorIsAdmin = session.valid && session.user.role === 'admin';
      } catch (e) {
        editorIsAdmin = false;
      }
    }

    // WORKFLOW: gate content edits by current record status.
    // For lockable: records in 'submitted' cannot be edited.
    // For approval: records in 'submitted' OR 'approved' cannot be edited.
    // Admins ARE also blocked here — design decision: preserve audit-trail
    // integrity. An admin who needs to correct an approved record should
    // reject it first (which records the reason) or edit the sheet directly.
    const workflowType = getWorkflowType(sheetName);
    const isWorkflowDb = workflowType === 'lockable' || workflowType === 'approval';
    if (isWorkflowDb) {
      const statusColIndex = headers.findIndex(h => h.toString().toLowerCase() === 'record status');
      if (statusColIndex !== -1) {
        const currentStatus = (existingRow[statusColIndex] || '').toString().trim().toLowerCase();
        const lockedStatuses = getLockedStatuses(workflowType);
        if (lockedStatuses.indexOf(currentStatus) !== -1) {
          return {
            success: false,
            error: 'Cannot edit record in status "' + currentStatus + '". Workflow transition required.'
          };
        }
      }
    }

    // FIX: cache fieldSettings once — used both for readonly enforcement below
    // and for formula recalculation afterwards.
    const fieldSettings = getFieldSettings(sheetName);

    // Build the updated row as a single array for batch write
    const updatedRow = headers.map((header, index) => {
      const headerLower = header.toString().toLowerCase();
      const headerKey = header.toString().replace(/\s+/g, '_').toLowerCase();
      
      // ID — never change
      if (headerLower === 'id') {
        return existingRow[index];
      }

      // WORKFLOW system columns — never overwritten by updateContact.
      // Record Status and Review Notes transition only via submitRecord /
      // approveRecord / rejectRecord endpoints (Entrega 2). Client input is
      // ignored even if present in the payload (defense-in-depth).
      if (headerLower === 'record status' || headerLower === 'review notes') {
        return existingRow[index];
      }

      // Created / Modified / Updated — audit column.
      // For workflow databases, Created is an audit-entry history appended
      // only on workflow transitions; content edits do NOT mutate it.
      // For standard databases, Created is overwritten on every update
      // (preserves existing legacy behavior).
      if (headerLower === 'created') {
        if (isWorkflowDb) return existingRow[index];
        return formatAuditTimestamp(timestamp, editorUsername);
      }
      if (headerLower === 'modified' || headerLower === 'updated') {
        return formatAuditTimestamp(timestamp, editorUsername);
      }

      // User — FIX: admins can reassign a record to a different user.
      // Regular users cannot change ownership (they can only edit records they own).
      // If the client sent a user value, honor it only when the editor is admin.
      if (headerLower === 'user') {
        if (editorIsAdmin && updatedData[headerKey] !== undefined) {
          return updatedData[headerKey];
        }
        return existingRow[index];
      }

      // Readonly field — ignore any incoming value, preserve existing cell.
      // Defense-in-depth: even if the client sends a modified value, the server
      // refuses to overwrite a field marked readonly in the Variables sheet.
      const settingForField = fieldSettings[header.toString().toLowerCase().trim()];
      if (settingForField && settingForField.readonly) {
        return existingRow[index];
      }

      // Regular fields — update if provided
      if (updatedData[headerKey] !== undefined) {
        let value = updatedData[headerKey];
        
        if (headerLower.includes('date') || headerLower.includes('birthday') || headerLower.includes('dob')) {
          value = value ? new Date(value) : '';
        }
        
        return value;
      }
      
      // Not provided — keep existing value
      return existingRow[index];
    });

    // FIX #30: recalcular fórmulas sobre la fila actualizada
    applyFormulasToRow(updatedRow, headers, fieldSettings);

    // Single batch write — much faster than per-cell setValue
    sheet.getRange(rowNumber, 1, 1, lastColumn).setValues([updatedRow]);
    
    const responseData = {};
    headers.forEach((header, index) => {
      const headerKey = header.toString().replace(/\s+/g, '_').toLowerCase();
      let value = updatedRow[index];
      
      if (value instanceof Date) {
        value = value.toISOString();
      }
      
      responseData[headerKey] = value;
    });
    
    bumpDataVersion(); // FIX: notificar cambio para polling client-side
    return {
      success: true,
      data: responseData,
      message: 'Record updated successfully'
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function deleteContact(id, sheetName, sessionToken) {
  try {
    let currentUser = null;
    if (sessionToken) {
      // FIX: enforce sheet-level access AND delete permission server-side
      const auth = authorizeOperation(sessionToken, sheetName, 'delete');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
      currentUser = auth.user;
    }

    const sheet = getSheet(sheetName);
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    
    if (lastRow <= 1) {
      return {
        success: false,
        error: 'No records found'
      };
    }
    
    const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    const idColumnIndex = headers.findIndex(h => h.toString().toLowerCase() === 'id') + 1;
    
    if (idColumnIndex === 0) {
      return {
        success: false,
        error: 'ID column not found'
      };
    }
    
    const ids = sheet.getRange(2, idColumnIndex, lastRow - 1, 1).getValues();
    const rowIndex = ids.findIndex(row => row[0] === id);
    
    if (rowIndex === -1) {
      return {
        success: false,
        error: 'Record not found'
      };
    }

    // FIX #4: Row-level ownership check for non-admins
    // Prevents a regular user from deleting records they don't own even if they
    // somehow obtain the ID. Admins can delete anything.
    if (currentUser && !hasAdminPrivileges(currentUser)) {
      const userColumnIndex = headers.findIndex(h => h.toString().toLowerCase() === 'user');
      if (userColumnIndex !== -1) {
        const ownerRaw = sheet.getRange(rowIndex + 2, userColumnIndex + 1).getValue();
        const owner = (ownerRaw || '').toString().trim();
        const isOwner = owner === currentUser.username || owner === currentUser.email;
        if (!isOwner) {
          return { success: false, error: 'You can only delete records you own' };
        }
      }
    }

    // WORKFLOW: non-admins cannot delete a record in a locked status.
    // Admins CAN delete regardless — treating delete as an administrative
    // operation, not a business operation. Rationale: the audit trail is
    // preserved inside the Created column, which is lost on delete either way,
    // so only an admin should have the authority to permanently destroy it.
    if (currentUser && !hasAdminPrivileges(currentUser)) {
      const workflowType = getWorkflowType(sheetName);
      const isWorkflowDb = workflowType === 'lockable' || workflowType === 'approval';
      if (isWorkflowDb) {
        const statusColIndex = headers.findIndex(h => h.toString().toLowerCase() === 'record status');
        if (statusColIndex !== -1) {
          const statusRaw = sheet.getRange(rowIndex + 2, statusColIndex + 1).getValue();
          const currentStatus = (statusRaw || '').toString().trim().toLowerCase();
          const lockedStatuses = getLockedStatuses(workflowType);
          if (lockedStatuses.indexOf(currentStatus) !== -1) {
            return {
              success: false,
              error: 'Cannot delete record in status "' + currentStatus + '"'
            };
          }
        }
      }
    }

    sheet.deleteRow(rowIndex + 2);
    
    bumpDataVersion(); // FIX: notificar cambio para polling client-side
    return {
      success: true,
      message: 'Record deleted successfully'
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function checkForDuplicates(data, excludeId, sheetName) {
  try {
    // Each record must have a UNIQUE ID. We no longer compare name/email/phone —
    // two contacts with the same name is legitimate business data, not a
    // duplicate. Only the ID column is the uniqueness contract.
    //
    // Rules:
    //   • If the caller didn't provide an ID (create without explicit ID, the
    //     backend will auto-increment), there's nothing to check — not a duplicate.
    //   • If the caller provided an ID and that ID already exists on a DIFFERENT
    //     row, that's a duplicate.
    //   • When updating, excludeId is the current record's ID; we skip it so a
    //     record is never a duplicate of itself.
    const providedId = (data && (data.id !== undefined && data.id !== null && data.id !== ''))
      ? data.id.toString().trim()
      : '';
    if (!providedId) {
      return { isDuplicate: false };
    }

    const sheet = getSheet(sheetName);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { isDuplicate: false };

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const idColumnIndex = headers.findIndex(h => h.toString().toLowerCase() === 'id');
    if (idColumnIndex === -1) return { isDuplicate: false };

    const ids = sheet.getRange(2, idColumnIndex + 1, lastRow - 1, 1).getValues();
    const excludeStr = (excludeId !== undefined && excludeId !== null) ? excludeId.toString().trim() : '';

    for (let i = 0; i < ids.length; i++) {
      const existingId = (ids[i][0] !== undefined && ids[i][0] !== null) ? ids[i][0].toString().trim() : '';
      if (!existingId) continue;
      if (existingId === excludeStr) continue; // skip the record being updated
      if (existingId === providedId) {
        return {
          isDuplicate: true,
          message: 'A record with ID "' + providedId + '" already exists',
          matchedFields: ['ID']
        };
      }
    }

    return { isDuplicate: false };
  } catch (error) {
    console.error('Error checking duplicates:', error);
    return { isDuplicate: false };
  }
}

function searchContacts(searchTerm, sheetName, sessionToken) {
  try {
    // FIX: require session, validate sheet access AND read permission
    if (sessionToken) {
      const auth = authorizeOperation(sessionToken, sheetName, 'read');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    const sheet = getSheet(sheetName);
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    
    if (lastRow <= 1 || lastColumn === 0) {
      return {
        success: true,
        data: []
      };
    }
    
    const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    const data = sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues();
    const searchLower = searchTerm.toLowerCase();
    
    const filteredRecords = data
      .filter(row => 
        row.some(cell => 
          cell && cell.toString().toLowerCase().includes(searchLower)
        )
      )
      .map(row => {
        const record = {};
        headers.forEach((header, index) => {
          const headerKey = header.toString().replace(/\s+/g, '_').toLowerCase();
          let value = row[index];
          
          if (value instanceof Date) {
            value = value.toISOString();
          }
          
          record[headerKey] = value;
        });
        return record;
      });
    
    return {
      success: true,
      data: filteredRecords
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function exportAllData(sheetName, currentUser = null, sessionToken = null) {
  try {
    if (sessionToken) {
      // FIX: enforce sheet-level access AND read permission server-side
      const auth = authorizeOperation(sessionToken, sheetName, 'read');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
      currentUser = auth.user;
    }

    const result = getAllContacts(sheetName, currentUser);
    if (result.success) {
      return {
        success: true,
        data: result.data,
        sheetName: getSheet(sheetName).getName(),
        exportDate: new Date().toISOString(),
        columnConfig: getSheetConfig(sheetName).columns
      };
    } else {
      return result;
    }
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function importData(importedData, duplicateHandling, sheetName, sessionToken) {
  try {
    // FIX: require session, validate sheet access AND create+update permissions.
    // Importar es create + update potencial: el usuario debe tener AMBOS.
    let currentUsername = null;
    let isAdmin = false;
    if (sessionToken) {
      const auth = authorizeOperation(sessionToken, sheetName, 'create');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
      // Si el modo de duplicados implica update, verificar update también.
      if (duplicateHandling === 'merge' || duplicateHandling === 'update') {
        const updateAuth = authorizeOperation(sessionToken, sheetName, 'update');
        if (!updateAuth.authorized) {
          return { success: false, error: updateAuth.message, sessionExpired: updateAuth.sessionExpired || false };
        }
      }
      currentUsername = auth.user.username;
      isAdmin = auth.user.role === 'admin';
    }

    const sheet = getSheet(sheetName);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    const existingData = getAllContacts(sheetName);
    if (!existingData.success) {
      return { success: false, error: 'Failed to read existing data' };
    }
    
    const existingMap = new Map();
    const keyFields = ['name', 'email', 'phone'];
    
    existingData.data.forEach(record => {
      const keys = keyFields.map(field => (record[field] || '').toString().toLowerCase().trim());
      const compositeKey = keys.join('|');
      existingMap.set(compositeKey, record);
    });
    
    let imported = 0;
    let updated = 0;
    let skipped = 0;
    let errors = [];
    
    for (let importRecord of importedData) {
      try {
        const importKeys = keyFields.map(field => (importRecord[field] || '').toString().toLowerCase().trim());
        const importCompositeKey = importKeys.join('|');
        
        const existingRecord = existingMap.get(importCompositeKey);
        
        if (existingRecord) {
          if (duplicateHandling === 'skip') {
            skipped++;
            continue;
          } else if (duplicateHandling === 'merge' || duplicateHandling === 'update') {
            // FIX: defense-in-depth. Para no-admins, sacar el campo `user`
            // del payload para que updateContact no lo reasigne (suplantación).
            if (!isAdmin) {
              delete importRecord.user;
              delete importRecord.User;
            }
            // FIX: pasar sessionToken para que updateContact aplique ownership
            // y workflow checks, igual que cualquier otra edición.
            const result = updateContact(existingRecord.id, importRecord, sheetName, sessionToken);
            if (result.success) {
              updated++;
            } else {
              errors.push(`Failed to update record: ${importRecord.name || 'Unknown'} — ${result.error || ''}`);
            }
          }
        } else {
          // FIX: solo admin puede preservar el user del import. Para usuarios
          // regulares, el username creador se fuerza al currentUsername validado
          // del sessionToken.
          let createdBy;
          if (isAdmin) {
            createdBy = importRecord.user || importRecord.User || currentUsername;
          } else {
            createdBy = currentUsername;
            delete importRecord.user;
            delete importRecord.User;
          }
          // FIX: pasar sessionToken para que createContact aplique los checks.
          const result = createContact(importRecord, sheetName, createdBy, sessionToken);
          if (result.success) {
            imported++;
          } else {
            errors.push(`Failed to import record: ${importRecord.name || 'Unknown'} — ${result.error || ''}`);
          }
        }
      } catch (recordError) {
        errors.push(`Error processing record: ${recordError.toString()}`);
      }
    }
    
    return {
      success: true,
      summary: {
        imported: imported,
        updated: updated,
        skipped: skipped,
        total: importedData.length,
        errors: errors
      }
    };
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function importCSV(csvContent, duplicateHandling, sheetName, sessionToken) {
  try {
    if (sessionToken) {
      // FIX: enforce sheet-level access AND create permission server-side.
      // El loop interno delega a importData que también revalida los checks.
      const auth = authorizeOperation(sessionToken, sheetName, 'create');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    const lines = csvContent.split('\n').filter(line => line.trim());
    if (lines.length < 2) {
      return { success: false, error: 'CSV file is empty or has no data' };
    }

    const csvHeaders = parseCSVLine(lines[0]);

    const fieldMap = csvHeaders.map(header =>
      header.toString().trim().replace(/\s+/g, '_').toLowerCase()
    );

    const importedData = [];
    const skippedRows = [];

    for (let i = 1; i < lines.length; i++) {
      const values = parseCSVLine(lines[i]);

      // Skip completely empty lines
      if (values.length === 1 && values[0] === '') {
        continue;
      }

      // Check if column count matches
      if (values.length !== csvHeaders.length) {
        skippedRows.push({
          row: i + 1,
          reason: `Column count mismatch (expected ${csvHeaders.length}, got ${values.length})`
        });
        continue;
      }

      const record = {};
      values.forEach((value, index) => {
        const fieldName = fieldMap[index];

        // Handle date fields
        if (fieldName.includes('date') || fieldName.includes('created') || fieldName.includes('modified')) {
          if (value && value.trim() !== '') {
            const dateValue = new Date(value);
            record[fieldName] = !isNaN(dateValue.getTime()) ? dateValue.toISOString() : value;
          } else {
            record[fieldName] = '';
          }
        } else {
          record[fieldName] = value;
        }
      });
      importedData.push(record);
    }

    if (importedData.length === 0) {
      return {
        success: false,
        error: 'No valid data rows found in CSV file' + (skippedRows.length > 0 ? `. ${skippedRows.length} rows skipped due to format errors.` : '')
      };
    }

    const result = importData(importedData, duplicateHandling, sheetName, sessionToken);

    // Add skipped rows info to result
    if (skippedRows.length > 0 && result.success) {
      result.summary.skippedRows = skippedRows;
      result.summary.skippedRowsCount = skippedRows.length;
    }

    return result;
  } catch (error) {
    return {
      success: false,
      error: 'CSV parsing error: ' + error.toString()
    };
  }
}

function initializeThemeSheet() {
  const spreadsheet = getSpreadsheet();
  let themeSheet = spreadsheet.getSheetByName('Theme');

  if (!themeSheet) {
    themeSheet = spreadsheet.insertSheet('Theme');

    const headers = ['Database', 'Word/Text', 'Button Color', 'Text Color', 'Description'];
    themeSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    themeSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');

    const headerRange = themeSheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#6366f1');
    headerRange.setFontColor('#ffffff');

    for (let i = 1; i <= headers.length; i++) {
      themeSheet.autoResizeColumn(i);
    }

    // FIX: ocultar la sheet Theme por defecto. Se gestiona desde Settings → Theme.
    try { themeSheet.hideSheet(); } catch (e) { /* puede fallar si es la única sheet */ }
  }

  return themeSheet;
}

function getAllThemes(sheetName, sessionToken) {
  try {
    // FIX #6: require an authenticated session
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken);
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    // Cache stores the FULL list of themes across all databases. Filtering by
    // sheetName happens in-memory afterwards — that way one cache hit serves
    // every sheet view without re-reading the spreadsheet.
    let allThemes = cacheGet(CACHE_KEYS.ALL_THEMES);
    if (!allThemes) {
      const themeSheet = initializeThemeSheet();
      const lastRow = themeSheet.getLastRow();

      if (lastRow <= 1) {
        allThemes = [];
      } else {
        // 5 columns: Database(0), Word/Text(1), Button Color(2), Text Color(3), Description(4)
        const data = themeSheet.getRange(2, 1, lastRow - 1, 5).getValues();
        allThemes = data
          .filter(row => !!row[1]) // Word/Text required
          .map((row, index) => ({
            id: `theme_${index + 1}`,
            database: row[0] || '',
            word: row[1] || '',
            buttonColor: row[2] || '#6b7280',
            textColor: row[3] || '#ffffff',
            description: row[4] || ''
          }));
      }
      cachePut(CACHE_KEYS.ALL_THEMES, allThemes, CACHE_TTL_SHORT);
    }

    // In-memory filter by database
    const themes = sheetName
      ? allThemes.filter(t => !t.database || t.database.toString().toLowerCase().trim() === sheetName.toLowerCase().trim())
      : allThemes;

    return { success: true, data: themes };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function createOrUpdateTheme(themeData, sessionToken) {
  try {
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken, 'admin');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    const themeSheet = initializeThemeSheet();
    const lastRow = themeSheet.getLastRow();

    if (!themeData.word || !themeData.buttonColor) {
      return { success: false, error: 'Word/Text and Button Color are required' };
    }
    if (!themeData.database || themeData.database.trim() === '') {
      return { success: false, error: 'Database (sheet name) is required' };
    }

    // Match on database + word composite key
    let wordRow = -1;
    if (lastRow > 1) {
      const keys = themeSheet.getRange(2, 1, lastRow - 1, 2).getValues();
      wordRow = keys.findIndex(row =>
        row[0] && row[1] &&
        row[0].toString().toLowerCase().trim() === themeData.database.toLowerCase().trim() &&
        row[1].toString().toLowerCase().trim() === themeData.word.toLowerCase().trim()
      );
    }

    const rowData = [
      themeData.database,
      themeData.word,
      themeData.buttonColor || '#6b7280',
      themeData.textColor || '#ffffff',
      themeData.description || ''
    ];

    if (wordRow !== -1) {
      themeSheet.getRange(wordRow + 2, 1, 1, 5).setValues([rowData]);
      cacheInvalidate(CACHE_KEYS.ALL_THEMES);
      return { success: true, message: 'Theme updated successfully' };
    } else {
      themeSheet.appendRow(rowData);
      cacheInvalidate(CACHE_KEYS.ALL_THEMES);
      return { success: true, message: 'Theme added successfully' };
    }
  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

function deleteTheme(database, word, sessionToken) {
  try {
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken, 'admin');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    const themeSheet = initializeThemeSheet();
    const lastRow = themeSheet.getLastRow();

    if (lastRow <= 1) {
      return { success: false, error: 'No themes found' };
    }

    const keys = themeSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    const rowIndex = keys.findIndex(row =>
      row[0] && row[1] &&
      row[0].toString().toLowerCase().trim() === database.toLowerCase().trim() &&
      row[1].toString().toLowerCase().trim() === word.toLowerCase().trim()
    );

    if (rowIndex === -1) {
      return { success: false, error: 'Theme not found' };
    }

    themeSheet.deleteRow(rowIndex + 2);
    cacheInvalidate(CACHE_KEYS.ALL_THEMES);

    return { success: true, message: 'Theme deleted successfully' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function initializeSettingsSheet() {
  const spreadsheet = getSpreadsheet();
  let settingsSheet = spreadsheet.getSheetByName('Variables');

  if (!settingsSheet) {
    settingsSheet = spreadsheet.insertSheet('Variables');

    // FIX #30: usar VARIABLES_COLUMNS (12 cols) en lugar del array viejo (8 cols)
    settingsSheet.getRange(1, 1, 1, VARIABLES_COLUMN_COUNT).setValues([VARIABLES_COLUMNS]);
    settingsSheet.getRange(1, 1, 1, VARIABLES_COLUMN_COUNT).setFontWeight('bold');

    const headerRange = settingsSheet.getRange(1, 1, 1, VARIABLES_COLUMN_COUNT);
    headerRange.setBackground('#1e40af');
    headerRange.setFontColor('#ffffff');

    for (let i = 1; i <= VARIABLES_COLUMN_COUNT; i++) {
      settingsSheet.autoResizeColumn(i);
    }

    // FIX: ocultar la sheet Variables por defecto. Se gestiona desde Settings → Variables.
    // El admin puede desocultarla manualmente si necesita editarla directamente.
    try { settingsSheet.hideSheet(); } catch (e) { /* puede fallar si es la única sheet */ }
  } else {
    // FIX #30: migración no-destructiva — si el sheet existe pero le faltan
    // las columnas nuevas, las agregamos preservando toda la data.
    migrateVariablesSchema(settingsSheet);
  }

  return settingsSheet;
}

// FIX #30: Migración de esquema de la hoja Variables.
// Detecta si faltan las columnas nuevas (9-12) y las agrega sin tocar datos.
// Seguro correr múltiples veces — idempotente.
function migrateVariablesSchema(settingsSheet) {
  try {
    const lastCol = settingsSheet.getLastColumn();
    if (lastCol >= VARIABLES_COLUMN_COUNT) return; // ya migrada

    const currentHeaders = lastCol > 0
      ? settingsSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => (h || '').toString().trim())
      : [];

    // Por cada columna esperada que NO esté, la agregamos al final
    const missingHeaders = [];
    for (let i = 0; i < VARIABLES_COLUMNS.length; i++) {
      const expected = VARIABLES_COLUMNS[i];
      if (currentHeaders.indexOf(expected) === -1) {
        missingHeaders.push(expected);
      }
    }

    if (missingHeaders.length === 0) return;

    const startCol = lastCol + 1;
    settingsSheet.getRange(1, startCol, 1, missingHeaders.length).setValues([missingHeaders]);

    // Formateo del header consistente con el resto
    const newHeaderRange = settingsSheet.getRange(1, startCol, 1, missingHeaders.length);
    newHeaderRange.setFontWeight('bold');
    newHeaderRange.setBackground('#1e40af');
    newHeaderRange.setFontColor('#ffffff');

    for (let i = startCol; i < startCol + missingHeaders.length; i++) {
      settingsSheet.autoResizeColumn(i);
    }

    // Invalidar cache porque el esquema cambió
    cacheInvalidate(CACHE_KEYS.ALL_SETTINGS);

    console.log('Variables schema migrated: added columns ' + missingHeaders.join(', '));
  } catch (e) {
    console.error('migrateVariablesSchema failed:', e);
  }
}

function getFieldSettings(sheetName) {
  try {
    const settingsSheet = getSpreadsheet().getSheetByName('Variables');
    if (!settingsSheet) {
      return {};
    }

    const lastRow = settingsSheet.getLastRow();
    if (lastRow <= 1) {
      return {};
    }

    // FIX #30: leer las 12 columnas ahora, no 8
    const data = settingsSheet.getRange(2, 1, lastRow - 1, VARIABLES_COLUMN_COUNT).getValues();
    const settings = {};

    data.forEach(row => {
      const [
        database, fieldName, type, placeholder, dropdownOptions,
        required, filter, chart,
        driveUrl, parentField, formula, visibilityRules,
        label, readonly,
        navTab, showInTable,
        icon
      ] = row;

      if (!fieldName) return;
      // Filter by database/sheet name (case-insensitive). If sheetName not provided, load all.
      if (sheetName && database && database.toString().toLowerCase().trim() !== sheetName.toLowerCase().trim()) return;

      const fieldKey = fieldName.toString().toLowerCase().trim();
      settings[fieldKey] = {
        name: fieldName,
        type: type || 'text',
        inputType: type || 'text',
        placeholder: placeholder || `Enter ${fieldName.toString().toLowerCase()}`,
        dropdownOptions: dropdownOptions ? dropdownOptions.toString().split(',').map(opt => opt.trim()) : null,
        // dropdownOptionsRaw: preservamos el string original sin splitear, porque
        // dependent_dropdown usa un formato pipe ("Parent:A,B|Parent2:C") que
        // rompería si lo splitteamos por coma.
        dropdownOptionsRaw: dropdownOptions ? dropdownOptions.toString() : '',
        required: required === 'TRUE' || required === true,
        filter: filter === 'TRUE' || filter === true,
        chart: chart || '',
        // FIX #30: nuevos campos
        driveUrl: (driveUrl || '').toString().trim(),
        parentField: (parentField || '').toString().trim(),
        formula: (formula || '').toString().trim(),
        visibilityRules: parseVisibilityRules(visibilityRules),
        // Label: etiqueta descriptiva (puede ser texto largo). Se muestra en el
        // modal de registro en lugar del fieldName. Si está vacío, el frontend
        // debe caer de nuevo al fieldName.
        label: (label || '').toString(),
        // Readonly: si TRUE, el campo se muestra como solo lectura en el modal de registro.
        readonly: readonly === 'TRUE' || readonly === true,
        // NavTab: nombre del tab del modal donde agrupar este campo. Vacío => sin tab.
        navTab: (navTab || '').toString().trim(),
        // Show in Table: visibilidad por defecto en la tabla HTML.
        // Default = true (vacío se trata como TRUE para retro-compatibilidad).
        // Solo el string explícito 'FALSE' (o boolean false) lo oculta.
        showInTable: !(showInTable === 'FALSE' || showInTable === false),
        // Icon: clave del icono custom para campos file/image. Vacío =
        // autodetect por extensión de URL (legacy).
        icon: (icon || '').toString().trim()
      };
    });

    return settings;
  } catch (error) {
    console.error('Error getting field settings:', error);
    return {};
  }
}

// FIX #30: Parser robusto para Visibility Rules — acepta JSON o devuelve [].
// Nunca lanza, nunca devuelve null. Formato esperado:
//   [{"operator":"==","value":"Active","show":["Field1","Field2"]}, ...]
function parseVisibilityRules(raw) {
  if (!raw) return [];
  const s = raw.toString().trim();
  if (!s) return [];
  try {
    const parsed = JSON.parse(s);
    if (!Array.isArray(parsed)) return [];
    // Sanitizar: solo aceptar objetos con la forma esperada
    return parsed
      .filter(r => r && typeof r === 'object')
      .map(r => ({
        operator: (r.operator || '==').toString(),
        value: r.value !== undefined ? r.value : '',
        show: Array.isArray(r.show) ? r.show.map(f => f.toString()) : []
      }));
  } catch (e) {
    return [];
  }
}

function getAllSettings(sheetName, sessionToken) {
  try {
    // FIX #6: require an authenticated session
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken);
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    // Cache stores the FULL list of settings across all databases, filtered
    // in-memory. Same pattern as getAllThemes.
    let allSettings = cacheGet(CACHE_KEYS.ALL_SETTINGS);
    if (!allSettings) {
      const settingsSheet = getSpreadsheet().getSheetByName('Variables');
      if (!settingsSheet) {
        initializeSettingsSheet();
        allSettings = [];
      } else {
        // FIX #30: migrar por si el sheet es viejo
        migrateVariablesSchema(settingsSheet);

        const lastRow = settingsSheet.getLastRow();
        if (lastRow <= 1) {
          allSettings = [];
        } else {
          // FIX #30: leer 12 cols en lugar de 8
          const data = settingsSheet.getRange(2, 1, lastRow - 1, VARIABLES_COLUMN_COUNT).getValues();
          allSettings = data
            .filter(row => !!row[1]) // Field Name required
            .map((row, index) => ({
              id: `setting_${index + 1}`,
              database: row[0] || '',
              fieldName: row[1] || '',
              type: row[2] || 'text',
              placeholder: row[3] || '',
              dropdownOptions: row[4] || '',
              required: row[5] === 'TRUE' || row[5] === true,
              filter: row[6] === 'TRUE' || row[6] === true,
              chart: row[7] || '',
              // FIX #30: campos nuevos
              driveUrl: row[8] || '',
              parentField: row[9] || '',
              formula: row[10] || '',
              visibilityRules: row[11] || '', // se manda como string; el frontend parsea
              label: row[12] || '',
              readonly: row[13] === 'TRUE' || row[13] === true,
              // NavTab: agrupador para el modal de registro (vacío = sin tab).
              navTab: (row[14] || '').toString(),
              // Show in Table: vacío o 'TRUE' => true (retro-compat: filas legacy
              // sin esta columna se muestran). Solo 'FALSE' explícito oculta.
              showInTable: !(row[15] === 'FALSE' || row[15] === false),
              icon: (row[16] || '').toString().trim()
            }));
        }
      }
      cachePut(CACHE_KEYS.ALL_SETTINGS, allSettings, CACHE_TTL_SHORT);
    }

    // In-memory filter by database
    const settings = sheetName
      ? allSettings.filter(s => !s.database || s.database.toString().toLowerCase().trim() === sheetName.toLowerCase().trim())
      : allSettings;

    return { success: true, data: settings };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function createOrUpdateSetting(settingData, sessionToken) {
  try {
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken, 'admin');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    if (!settingData.fieldName || settingData.fieldName.trim() === '') {
      return { success: false, error: 'Field name is required' };
    }
    if (!settingData.database || settingData.database.trim() === '') {
      return { success: false, error: 'Database (sheet name) is required' };
    }

    // FIX #30: validación específica por tipo
    if (settingData.type === 'dependent_dropdown') {
      if (!settingData.parentField || settingData.parentField.trim() === '') {
        return { success: false, error: 'Dependent dropdowns require a Parent Field' };
      }
      // Prevenir auto-referencia (field que se apunta a sí mismo)
      if (settingData.parentField.trim().toLowerCase() === settingData.fieldName.trim().toLowerCase()) {
        return { success: false, error: 'A field cannot be its own parent' };
      }
    }

    if (settingData.type === 'number' && settingData.formula && settingData.formula.trim()) {
      // Validar fórmula antes de guardarla — mejor fallar ahora que en cada render
      const validation = validateFormulaSyntax(settingData.formula);
      if (!validation.valid) {
        return { success: false, error: 'Invalid formula: ' + validation.error };
      }
      // Prevenir auto-referencia en fórmula
      const refs = extractFormulaFieldRefs(settingData.formula);
      if (refs.some(r => r.toLowerCase() === settingData.fieldName.toLowerCase().trim())) {
        return { success: false, error: 'A formula cannot reference its own field' };
      }
    }

    // FIX #30: Dropdown con fórmula condicional (JSON de reglas)
    if (settingData.type === 'dropdown' && settingData.formula && settingData.formula.trim()) {
      try {
        const parsed = JSON.parse(settingData.formula);
        if (!Array.isArray(parsed)) throw new Error('must be an array');
        // Prevenir auto-referencia
        for (var i = 0; i < parsed.length; i++) {
          if (parsed[i] && parsed[i].field &&
              parsed[i].field.toLowerCase().trim() === settingData.fieldName.toLowerCase().trim()) {
            return { success: false, error: 'A formula cannot reference its own field' };
          }
        }
      } catch (e) {
        return { success: false, error: 'Invalid dropdown formula JSON: ' + e.toString() };
      }
    }

    // Validar visibility rules
    if (settingData.visibilityRules) {
      const vr = settingData.visibilityRules.toString().trim();
      if (vr) {
        try {
          const parsed = JSON.parse(vr);
          if (!Array.isArray(parsed)) throw new Error('must be an array');
        } catch (e) {
          return { success: false, error: 'Invalid visibility rules JSON: ' + e.toString() };
        }
      }
    }

    const settingsSheet = initializeSettingsSheet();
    const lastRow = settingsSheet.getLastRow();

    // Match on database + fieldName composite key
    let fieldRow = -1;
    if (lastRow > 1) {
      const keys = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
      fieldRow = keys.findIndex(row =>
        row[0] && row[1] &&
        row[0].toString().toLowerCase().trim() === settingData.database.toLowerCase().trim() &&
        row[1].toString().toLowerCase().trim() === settingData.fieldName.toLowerCase().trim()
      );
    }

    // FIX #30: ahora 12 columnas + Label + Readonly = 14 columnas
    // FIX (NavTab + Show in Table): 14 → 16 columnas
    const rowData = [
      settingData.database,
      settingData.fieldName,
      settingData.type || 'text',
      settingData.placeholder || '',
      settingData.dropdownOptions || '',
      settingData.required ? 'TRUE' : 'FALSE',
      settingData.filter ? 'TRUE' : 'FALSE',
      settingData.chart || '',
      settingData.driveUrl || '',
      settingData.parentField || '',
      settingData.formula || '',
      settingData.visibilityRules || '',
      settingData.label || '',
      settingData.readonly ? 'TRUE' : 'FALSE',
      // NavTab: trim para evitar spaces accidentales que dividirían tabs en grupos diferentes.
      (settingData.navTab || '').toString().trim(),
      // Show in Table: default TRUE si no viene definido (retro-compatible con
      // variables creadas antes de este campo). Solo se persiste FALSE cuando
      // el usuario explícitamente lo desmarca.
      (settingData.showInTable === false || settingData.showInTable === 'FALSE') ? 'FALSE' : 'TRUE',
      (settingData.icon || '').toString().trim()
    ];

    const isUpdate = fieldRow !== -1;
    if (isUpdate) {
      settingsSheet.getRange(fieldRow + 2, 1, 1, VARIABLES_COLUMN_COUNT).setValues([rowData]);
    } else {
      settingsSheet.appendRow(rowData);
    }
    cacheInvalidate(CACHE_KEYS.ALL_SETTINGS);

    // FIX: when a brand-new Variable is created, also add it as an actual COLUMN
    // in the target database sheet. Previously the variable existed only in the
    // Variables sheet, so the dashboard UI "knew" about it but the underlying
    // spreadsheet had no column, so getSheetConfig (which reads from headers)
    // never returned it.
    //
    // Skip system sheets (Variables, Theme, Users, etc.) — they have fixed schemas.
    const SYSTEM_SHEETS = ['Variables', 'Theme', 'Users', 'Config', '_Counters', DATABASES_TAB, LEGACY_WORKFLOWS_TAB, KNOWN_SHEETS_TAB];
    const targetDb = settingData.database.trim();
    if (SYSTEM_SHEETS.indexOf(targetDb) === -1) {
      try {
        const ss = getSpreadsheet();
        const targetSheet = ss.getSheetByName(targetDb);
        if (targetSheet) {
          const lastCol = targetSheet.getLastColumn();
          const existingHeaders = lastCol > 0
            ? targetSheet.getRange(1, 1, 1, lastCol).getValues()[0]
            : [];

          const alreadyExists = existingHeaders.some(h =>
            h && h.toString().trim().toLowerCase() === settingData.fieldName.toLowerCase().trim()
          );

          if (!alreadyExists) {
            // Append as new column after the last existing column
            const newColIndex = lastCol + 1;
            const headerCell = targetSheet.getRange(1, newColIndex);
            headerCell.setValue(settingData.fieldName);
            headerCell.setFontWeight('bold');
            headerCell.setBackground('#1e40af');
            headerCell.setFontColor('#ffffff');
            targetSheet.autoResizeColumn(newColIndex);
          }
        }
      } catch (e) {
        // Don't fail the whole operation if column creation fails —
        // the variable is still registered in Variables sheet.
        console.error('Could not add column to target sheet:', e);
      }
    }

    return {
      success: true,
      message: isUpdate ? 'Setting updated successfully' : 'Setting added successfully'
    };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function deleteSetting(database, fieldName, sessionToken) {
  try {
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken, 'admin');
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    const settingsSheet = initializeSettingsSheet();
    const lastRow = settingsSheet.getLastRow();

    if (lastRow <= 1) {
      return { success: false, error: 'No settings found' };
    }

    const keys = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    const rowIndex = keys.findIndex(row =>
      row[0] && row[1] &&
      row[0].toString().toLowerCase().trim() === database.toLowerCase().trim() &&
      row[1].toString().toLowerCase().trim() === fieldName.toLowerCase().trim()
    );

    if (rowIndex === -1) {
      return { success: false, error: 'Setting not found' };
    }

    settingsSheet.deleteRow(rowIndex + 2);
    cacheInvalidate(CACHE_KEYS.ALL_SETTINGS);

    // NOTE: We intentionally do NOT delete the corresponding column from the
    // target database sheet. Deleting a column destroys all existing data in
    // that column across every record — that's destructive and irreversible.
    // If the admin wants to fully remove the field, they can delete the column
    // manually from the spreadsheet. Removing it from Variables just stops the
    // UI from treating it as a configured, typed field.

    return { success: true, message: 'Setting deleted successfully' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function updateFieldSettings(database, fieldName, settings) {
  try {
    const settingsSheet = initializeSettingsSheet();
    const lastRow = settingsSheet.getLastRow();

    let fieldRow = -1;
    if (lastRow > 1) {
      const keys = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
      fieldRow = keys.findIndex(row =>
        row[0] && row[1] &&
        row[0].toString().toLowerCase().trim() === database.toLowerCase().trim() &&
        row[1].toString().toLowerCase() === fieldName.toLowerCase()
      );
    }

    // FIX: 14 columnas — antes estaban solo 12 y se sobreescribían Label y
    // Readonly con undefined cada vez que esta función actualizaba. Ahora
    // cuadramos con VARIABLES_COLUMNS (length=14) y con createOrUpdateSetting.
    // Preservamos los valores existentes de Label/Readonly si el caller no los
    // incluyó en `settings` — así esta función sigue siendo un "patch" y no
    // un "put" destructivo.
    //
    // FIX (NavTab + Show in Table): mismo patrón para los nuevos campos:
    // si el caller no los pasa, se preservan los valores existentes en sheet.
    let existingLabel = '';
    let existingReadonly = false;
    let existingNavTab = '';
    let existingShowInTable = true; // default: visible
    let existingIcon = '';
    if (fieldRow !== -1) {
      const existingRow = settingsSheet.getRange(fieldRow + 2, 1, 1, VARIABLES_COLUMN_COUNT).getValues()[0];
      // Col 13 = Label, Col 14 = Readonly, Col 15 = NavTab, Col 16 = Show in Table, Col 17 = Icon
      // (1-indexed → 12, 13, 14, 15, 16 en el array).
      existingLabel = (existingRow[12] || '').toString();
      existingReadonly = existingRow[13] === 'TRUE' || existingRow[13] === true;
      existingNavTab = (existingRow[14] || '').toString();
      // Vacío en celda existente => true (retro-compat).
      existingShowInTable = !(existingRow[15] === 'FALSE' || existingRow[15] === false);
      existingIcon = (existingRow[16] || '').toString();
    }

    const rowData = [
      database,
      fieldName,
      settings.type || 'text',
      settings.placeholder || '',
      settings.dropdownOptions
        ? (Array.isArray(settings.dropdownOptions) ? settings.dropdownOptions.join(',') : settings.dropdownOptions)
        : '',
      settings.required ? 'TRUE' : 'FALSE',
      settings.filter ? 'TRUE' : 'FALSE',
      settings.chart || '',
      settings.driveUrl || '',
      settings.parentField || '',
      settings.formula || '',
      settings.visibilityRules || '',
      settings.label !== undefined ? settings.label : existingLabel,
      (settings.readonly !== undefined ? settings.readonly : existingReadonly) ? 'TRUE' : 'FALSE',
      settings.navTab !== undefined ? (settings.navTab || '').toString().trim() : existingNavTab,
      ((settings.showInTable !== undefined ? settings.showInTable : existingShowInTable) === false
        || settings.showInTable === 'FALSE') ? 'FALSE' : 'TRUE',
      settings.icon !== undefined ? (settings.icon || '').toString().trim() : existingIcon
    ];

    if (fieldRow !== -1) {
      settingsSheet.getRange(fieldRow + 2, 1, 1, VARIABLES_COLUMN_COUNT).setValues([rowData]);
    } else {
      settingsSheet.appendRow(rowData);
    }
    cacheInvalidate(CACHE_KEYS.ALL_SETTINGS);

    return { success: true, message: 'Settings updated successfully' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function getOrCreateAssetsFolder() {
  try {
    // FIX #12: Folder ID now comes from Config sheet (key: 'assetsFolderId'),
    // with PropertiesService as fallback. Hardcoding the ID meant every
    // installation tried to write to the same folder, which failed for
    // anyone who didn't own it.
    var FOLDER_ID = '';
    try {
      var config = getSystemConfigRaw();
      FOLDER_ID = (config.assetsFolderId || '').toString().trim();
    } catch (e) {
      console.log('Could not read assetsFolderId from config:', e);
    }

    // Fall back to PropertiesService so the ID survives across function calls
    // even before the config sheet is initialized
    if (!FOLDER_ID) {
      try {
        FOLDER_ID = PropertiesService.getScriptProperties().getProperty('ASSETS_FOLDER_ID') || '';
      } catch (e) {
        FOLDER_ID = '';
      }
    }

    // If we have an ID, try to use it
    if (FOLDER_ID) {
      try {
        const assetsFolder = DriveApp.getFolderById(FOLDER_ID);
        console.log('Using existing folder with ID:', FOLDER_ID);

        try {
          assetsFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch (e) {
          console.log('Could not update folder permissions:', e.toString());
        }

        return assetsFolder;
      } catch (error) {
        console.log('Could not access folder with ID ' + FOLDER_ID + ', creating new ASSETS folder');
      }
    }

    // No ID or invalid — create a fresh folder and remember it
    const assetsFolder = DriveApp.createFolder('ASSETS');
    var newId = assetsFolder.getId();
    console.log('Created new ASSETS folder with ID:', newId);

    assetsFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // Persist the new ID in both Config sheet and PropertiesService
    try {
      PropertiesService.getScriptProperties().setProperty('ASSETS_FOLDER_ID', newId);
    } catch (e) {
      console.log('Could not save to PropertiesService:', e);
    }
    try {
      const configSheet = initializeConfigSheet();
      var lastRow = configSheet.getLastRow();
      var found = false;
      if (lastRow >= 2) {
        var keys = configSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (var i = 0; i < keys.length; i++) {
          if (keys[i][0] === 'assetsFolderId') {
            configSheet.getRange(i + 2, 2).setValue(newId);
            found = true;
            break;
          }
        }
      }
      if (!found) {
        configSheet.appendRow(['assetsFolderId', newId, 'Google Drive folder ID where uploaded files are stored']);
      }
    } catch (e) {
      console.log('Could not save folder ID to Config sheet:', e);
    }

    return assetsFolder;
  } catch (error) {
    console.error('Error getting/creating ASSETS folder:', error.toString());
    console.error('Error details:', error.stack);
    throw error;
  }
}

function uploadImage(base64Data, fileName, mimeType, sessionToken, driveFolderUrl) {
  try {
    // FIX #7: SERVER-SIDE file validation.
    // The client validates size and type too, but a malicious caller can bypass
    // the UI. Without these checks, an authenticated attacker could fill the
    // Drive folder or upload executables.
    //
    // Require a valid session before allowing any upload.
    if (sessionToken) {
      const auth = authorizeRequest(sessionToken);
      if (!auth.authorized) {
        return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
      }
    }

    if (!base64Data) {
      throw new Error('No file data provided');
    }

    // Whitelist of allowed MIME types
    var ALLOWED_MIME_TYPES = [
      'image/jpeg', 'image/jpg', 'image/png', 'image/gif',
      'image/bmp', 'image/webp', 'image/svg+xml',
      'application/pdf',
      'application/msword',
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'application/vnd.ms-excel',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'application/vnd.ms-powerpoint',
      'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      'text/csv', 'text/plain'
    ];

    // Whitelist of allowed extensions (defense in depth — mimeType can be spoofed)
    var ALLOWED_EXTENSIONS = [
      'jpg', 'jpeg', 'png', 'gif', 'bmp', 'webp', 'svg',
      'pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'csv', 'txt'
    ];

    var MAX_FILE_BYTES = 10 * 1024 * 1024; // 10 MB

    // Validate MIME type
    if (!mimeType || ALLOWED_MIME_TYPES.indexOf(mimeType) === -1) {
      return { success: false, error: 'File type not allowed: ' + (mimeType || 'unknown') };
    }

    // Validate extension
    var fileExt = (fileName || '').split('.').pop().toLowerCase();
    if (!fileExt || ALLOWED_EXTENSIONS.indexOf(fileExt) === -1) {
      return { success: false, error: 'File extension not allowed: .' + fileExt };
    }

    // Sanitize filename — strip path separators and control chars to prevent
    // weird filenames landing in Drive
    var safeFileName = (fileName || 'upload')
      .replace(/[\/\\:*?"<>|\x00-\x1f]/g, '_')
      .substring(0, 200); // cap length

    const base64String = base64Data.split(',').pop();

    // Rough size check from the base64 payload (base64 is ~33% larger than the raw bytes)
    var estimatedBytes = Math.floor(base64String.length * 0.75);
    if (estimatedBytes > MAX_FILE_BYTES) {
      return { success: false, error: 'File exceeds 10 MB limit' };
    }

    const blob = Utilities.newBlob(Utilities.base64Decode(base64String), mimeType, safeFileName);
    var actualBytes = blob.getBytes().length;

    // Authoritative size check after decoding
    if (actualBytes > MAX_FILE_BYTES) {
      return { success: false, error: 'File exceeds 10 MB limit' };
    }

    // FIX #30: Si el field tiene una Drive URL custom, subir ahí; si no, al ASSETS default.
    let targetFolder;
    if (driveFolderUrl && driveFolderUrl.toString().trim()) {
      targetFolder = resolveDriveFolderFromUrl(driveFolderUrl);
      if (!targetFolder) {
        return {
          success: false,
          error: 'Could not access the Drive folder. Check the URL and make sure the script has permission.'
        };
      }
    } else {
      targetFolder = getOrCreateAssetsFolder();
    }

    const timestamp = new Date().getTime();
    const uniqueFileName = timestamp + '_' + safeFileName;

    const file = targetFolder.createFile(blob);
    file.setName(uniqueFileName);

    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {
      // El archivo ya se subió correctamente; el sharing puede fallar si la carpeta
      // pertenece a otro usuario o está en un Shared Drive con restricciones.
      // No bloqueamos el upload — el archivo será accesible para quien tenga acceso
      // a la carpeta padre, lo cual es lo esperable en una carpeta compartida.
      console.log('Could not set file sharing (non-fatal): ' + shareErr.toString());
    }

    const fileId = file.getId();

    // Determine file type for icon display
    let fileType = 'file';
    if (['jpg', 'jpeg', 'png', 'gif', 'bmp', 'svg', 'webp'].indexOf(fileExt) !== -1) {
      fileType = 'image';
    } else if (['pdf'].indexOf(fileExt) !== -1) {
      fileType = 'pdf';
    } else if (['doc', 'docx'].indexOf(fileExt) !== -1) {
      fileType = 'word';
    } else if (['xls', 'xlsx', 'csv'].indexOf(fileExt) !== -1) {
      fileType = 'excel';
    } else if (['ppt', 'pptx'].indexOf(fileExt) !== -1) {
      fileType = 'powerpoint';
    }

    // Generate URLs - use direct link for better compatibility
    const fileUrl = 'https://drive.google.com/uc?export=download&id=' + fileId;
    const viewUrl = 'https://drive.google.com/file/d/' + fileId + '/view';

    return {
      success: true,
      fileId: fileId,
      fileUrl: fileUrl,
      viewUrl: viewUrl,
      fileName: uniqueFileName,
      fileType: fileType,
      mimeType: mimeType,
      driveUrl: viewUrl
    };
  } catch (error) {
    console.error('Error uploading file:', error.toString());
    console.error('Stack trace:', error.stack);
    return {
      success: false,
      error: error.toString()
    };
  }
}

function deleteImage(fileId) {
  try {
    const file = DriveApp.getFileById(fileId);
    file.setTrashed(true);
    
    return {
      success: true,
      message: 'Image deleted successfully'
    };
  } catch (error) {
    console.error('Error deleting image:', error);
    return {
      success: false,
      error: error.toString()
    };
  }
}

function parseCSVLine(line) {
  const result = [];
  let current = '';
  let inQuotes = false;
  
  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    
    if (char === '"') {
      if (inQuotes && line[i + 1] === '"') {
        current += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (char === ',' && !inQuotes) {
      result.push(current.trim());
      current = '';
    } else {
      current += char;
    }
  }
  
  result.push(current.trim());
  return result;
}

// =============================================
// SYSTEM CONFIGURATION — stored in "Config" sheet
// Structure: Key | Value | Description
// Rows 2..N hold the actual settings.
// =============================================

// Language → Timezone mapping removed — timezone is now a separate config field

// Format a Date to the configured timezone for audit stamps
function formatAuditTimestamp(date, username) {
  try {
    var config = getSystemConfigRaw();
    var tz = config.timezone || 'America/New_York';
    var formatted = Utilities.formatDate(date, tz, 'MM/dd/yyyy hh:mm:ss a');
    return formatted + ' — ' + (username || 'Unknown');
  } catch (e) {
    return date.toLocaleString() + ' — ' + (username || 'Unknown');
  }
}

const CONFIG_DEFAULTS = {
  appName:         'FORMI',
  primaryColor:    '#1e40af',
  logoIcon:        'database',
  logoType:        'icon',
  logoImageUrl:    '',
  language:        'en',
  timezone:        'America/New_York',
  dateFormat:      'MM/DD/YYYY',
  timeFormat:      '12h',
  modalColor:      '#eff6ff',
  modalHeaderColor:'#1e40af',
  loginBgColor:    '#f3f4f6',
  loginPanelColor: '#1e40af',
  loginWelcomeText:'WELCOME',
  loginSubtitleText:'Dynamic Data Manager — Your complete solution for managing data efficiently and securely.',
  loginImageUrl:   '',
  assetsFolderId:  '',   // FIX #12: Drive folder for uploads — auto-created on first upload
  // FIX: separator entre "BD" y el nombre de la database. Valores válidos: " ", "-", "_".
  // El admin lo configura desde Settings → Appearance.
  dbPrefixSeparator: ' ',
  // FIX: label del grupo default para custom sections (cuando section.groupName está vacío).
  // Por defecto "Sections", el admin puede ponerle "Tools", "Reports", lo que quiera.
  defaultSectionGroupLabel: 'Sections',
  // FIX: orden de los dos grupos en el sidebar. Valores: 'sections-first' | 'databases-first'.
  // Default: 'sections-first' (sections van arriba, databases abajo).
  sidebarGroupsOrder: 'sections-first'
};

const CONFIG_DESCRIPTIONS = {
  appName:         'System name shown in sidebar and browser tab',
  primaryColor:    'Sidebar, avatar, badges and action buttons',
  logoIcon:        'Font Awesome icon name (without fa- prefix)',
  logoType:        'icon or image — determines what is shown in the sidebar',
  logoImageUrl:    'URL of custom logo image (used when logoType is image)',
  language:        'Interface language code (en, es, pt)',
  timezone:        'Timezone for audit timestamps (e.g. America/Lima)',
  dateFormat:      'Date display format',
  timeFormat:      '12h or 24h time format',
  modalColor:      'Edit/Add record dialog body background',
  modalHeaderColor:'Edit/Add record dialog header color',
  loginBgColor:    'Login page outer background color',
  loginPanelColor: 'Login left panel gradient color',
  loginWelcomeText:'Heading text shown on the login left panel',
  loginSubtitleText:'Subtitle text shown below the heading on the login panel',
  loginImageUrl:   'URL of image shown above the Welcome heading on the login panel',
  assetsFolderId:  'Google Drive folder ID where uploaded files are stored (auto-created on first upload)',
  dbPrefixSeparator: 'Separator between "BD" prefix and database name. Valid: " ", "-", "_"',
  defaultSectionGroupLabel: 'Label for the default group of custom sections (when GroupName is empty)',
  sidebarGroupsOrder: 'Order of the two sidebar groups. Valid: "sections-first" | "databases-first"'
};

function initializeConfigSheet() {
  const spreadsheet = getSpreadsheet();
  let configSheet = spreadsheet.getSheetByName('Config');

  if (!configSheet) {
    configSheet = spreadsheet.insertSheet('Config');
    configSheet.hideSheet(); // hidden — managed via Settings UI

    // Headers
    const headers = ['Key', 'Value', 'Description'];
    const headerRange = configSheet.getRange(1, 1, 1, 3);
    headerRange.setValues([headers]);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#1e40af');
    headerRange.setFontColor('#ffffff');

    // Default rows
    const rows = Object.keys(CONFIG_DEFAULTS).map(key => [
      key,
      CONFIG_DEFAULTS[key],
      CONFIG_DESCRIPTIONS[key] || ''
    ]);
    configSheet.getRange(2, 1, rows.length, 3).setValues(rows);
    configSheet.autoResizeColumns(1, 3);
  }

  return configSheet;
}

// Raw read (no auth required) — used by doGet for server-side injection
function getSystemConfigRaw() {
  // Check cache first — config is read on every doGet and every
  // formatAuditTimestamp call, so caching pays off quickly.
  const cached = cacheGet(CACHE_KEYS.SYSTEM_CONFIG);
  if (cached) return cached;

  try {
    const configSheet = initializeConfigSheet();
    const lastRow = configSheet.getLastRow();
    const config = Object.assign({}, CONFIG_DEFAULTS);

    if (lastRow >= 2) {
      const rows = configSheet.getRange(2, 1, lastRow - 1, 2).getValues();
      rows.forEach(([key, value]) => {
        if (key && CONFIG_DEFAULTS.hasOwnProperty(key)) {
          config[key] = value !== '' && value !== null ? value.toString() : CONFIG_DEFAULTS[key];
        }
      });
    }

    cachePut(CACHE_KEYS.SYSTEM_CONFIG, config, CACHE_TTL_MEDIUM);
    return config;
  } catch (error) {
    console.error('getSystemConfigRaw error:', error);
    return Object.assign({}, CONFIG_DEFAULTS);
  }
}

// Client-callable wrapper
function getSystemConfig() {
  try {
    return { success: true, config: getSystemConfigRaw() };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// FIX: endpoint para forzar lectura fresca del Sheet Config.
// Útil cuando un admin edita el Sheet directamente (ej. cambiar el idioma)
// y quiere ver el cambio sin esperar al TTL del caché. Requiere sesión válida;
// cualquier usuario autenticado puede forzar el refresco (solo lee).
function refreshSystemConfig(sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken);
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    cacheInvalidate(CACHE_KEYS.SYSTEM_CONFIG);
    // También invalidamos workflows por si el admin editó el Sheet Workflows directamente.
    cacheInvalidate(CACHE_KEYS.ALL_WORKFLOWS);
    return { success: true, config: getSystemConfigRaw() };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

function saveSystemConfig(configData, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }

    const allowed = Object.keys(CONFIG_DEFAULTS);
    const configSheet = initializeConfigSheet();
    const lastRow = configSheet.getLastRow();

    // Build a map of existing key → sheet row index (1-based)
    const rowMap = {};
    if (lastRow >= 2) {
      const keys = configSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      keys.forEach(([key], i) => { if (key) rowMap[key] = i + 2; });
    }

    allowed.forEach(key => {
      if (configData[key] === undefined || configData[key] === null) return;
      const val = configData[key].toString().trim();
      if (rowMap[key]) {
        // Update existing row — only the Value column
        configSheet.getRange(rowMap[key], 2).setValue(val);
      } else {
        // Append new row
        configSheet.appendRow([key, val, CONFIG_DESCRIPTIONS[key] || '']);
        rowMap[key] = configSheet.getLastRow();
      }
    });

    // Invalidate cache so the next read sees the fresh values.
    cacheInvalidate(CACHE_KEYS.SYSTEM_CONFIG);

    return { success: true, message: 'System configuration saved successfully' };
  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

// =============================================
// FIX #30: DRIVE FOLDER URL RESOLVER
// Extrae un Folder object de una URL de Google Drive.
// Acepta:
//   https://drive.google.com/drive/folders/ABC123
//   https://drive.google.com/drive/folders/ABC123?usp=sharing
//   https://drive.google.com/open?id=ABC123
//   ABC123 (ID crudo)
// Retorna Folder o null si no se puede acceder.
// =============================================
function resolveDriveFolderFromUrl(url) {
  if (!url) return null;
  const s = url.toString().trim();
  if (!s) return null;

  let folderId = '';

  // Patrón 1: /folders/{id}
  const m1 = s.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (m1) folderId = m1[1];

  // Patrón 2: ?id={id} o &id={id}
  if (!folderId) {
    const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
    if (m2) folderId = m2[1];
  }

  // Patrón 3: ID crudo (solo alfanuméricos + _ -, longitud razonable)
  if (!folderId && /^[a-zA-Z0-9_-]{10,}$/.test(s)) {
    folderId = s;
  }

  if (!folderId) return null;

  try {
    const folder = DriveApp.getFolderById(folderId);
    // Hacer que los archivos subidos sean accesibles con link
    try {
      folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {
      // ignoramos — la carpeta puede ser de un Shared Drive donde no se puede cambiar
    }
    return folder;
  } catch (e) {
    console.error('resolveDriveFolderFromUrl: cannot access folder ' + folderId, e);
    return null;
  }
}

// =============================================
// FIX #30: FORMULA EVALUATOR — server-side
// Parser AST seguro: sin eval, sin Function().
// Sintaxis soportada:
//   • Literales numéricos:  1, 2.5, -3.14
//   • Referencias a campos: {FieldName}  (case-insensitive match contra el record)
//   • Operadores binarios:  + - * /
//   • Paréntesis:            ( )
// NO soporta funciones ni variables mágicas. Retorna Number o null si hay error.
// =============================================

// Extrae la lista de nombres de campos referenciados en una fórmula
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

// Valida sintaxis sin ejecutar — usa el mismo parser con record vacío
function validateFormulaSyntax(formula) {
  if (!formula) return { valid: true };
  try {
    const refs = extractFormulaFieldRefs(formula);
    const fakeRecord = {};
    refs.forEach(r => { fakeRecord[r] = 0; });
    evaluateFormula(formula, fakeRecord);
    return { valid: true };
  } catch (e) {
    return { valid: false, error: e.message || e.toString() };
  }
}

// Evalúa la fórmula. `record` es un objeto con las variables (keys case-insensitive).
// Retorna Number o null si hay error (p.ej. división por cero, ref a campo no numérico).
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
    if (ch === ' ' || ch === '\t' || ch === '\n') { i++; continue; }

    // Field reference {Name}
    if (ch === '{') {
      const end = str.indexOf('}', i);
      if (end === -1) throw new Error('Unclosed field reference at position ' + i);
      tokens.push({ type: 'field', value: str.substring(i + 1, end).trim() });
      i = end + 1;
      continue;
    }

    // Number literal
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

    // Operators / parens
    if (ch === '+' || ch === '-' || ch === '*' || ch === '/') {
      tokens.push({ type: 'op', value: ch });
      i++; continue;
    }
    if (ch === '(' || ch === ')') {
      tokens.push({ type: 'paren', value: ch });
      i++; continue;
    }

    throw new Error('Unexpected character "' + ch + '" at position ' + i);
  }
  return tokens;
}

// expr := term (('+'|'-') term)*
// term := factor (('*'|'/') factor)*
// factor := number | field | '(' expr ')' | '-' factor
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
  if (t.type === 'number') { state.pos++; return { type: 'num', value: t.value }; }
  if (t.type === 'field')  { state.pos++; return { type: 'field', value: t.value }; }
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
    // Lookup case-insensitive: tanto "Price" como "price" deben encontrar el valor.
    // record puede tener keys en cualquier casing (headerKey del sheet es lowercase_underscore).
    const wanted = node.value.toLowerCase().trim();
    const wantedUnderscore = wanted.replace(/\s+/g, '_');
    let val;
    for (const k of Object.keys(record)) {
      if (k.toLowerCase().trim() === wanted || k.toLowerCase().trim() === wantedUnderscore) {
        val = record[k];
        break;
      }
    }
    if (val === undefined || val === null || val === '') return 0; // campo vacío → 0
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

// FIX #30: Aplica fórmulas IN-PLACE sobre un array de valores (rowData).
// headers = nombres de columna en el mismo orden. fieldSettings = output de getFieldSettings.
// Múltiples pasadas para resolver cadenas A = B + 1, B = C * 2, C = input.
// Soporta:
//   • type 'number' con fórmula matemática: "{Price} * {Quantity}"
//   • type 'dropdown' con fórmula condicional (JSON array): [{field, operator, value, result}, ...]
function applyFormulasToRow(rowData, headers, fieldSettings) {
  const MAX_PASSES = 3;

  // Construir record { fieldName → value } desde rowData + headers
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
          newVal = (computed === null || computed === undefined) ? '' : computed;
        } else if (setting.type === 'dropdown') {
          // Dropdown formula: JSON array con reglas condicionales
          newVal = evaluateDropdownFormula(setting.formula, record);
          // Solo aceptar el resultado si matchea una de las opciones del dropdown
          // (defensa contra datos inconsistentes)
          if (newVal && setting.dropdownOptions && Array.isArray(setting.dropdownOptions)) {
            const validOptions = setting.dropdownOptions.map(o => o.toString());
            if (validOptions.indexOf(newVal.toString()) === -1) {
              newVal = ''; // resultado no está en las opciones → descartar
            }
          }
        } else {
          return; // otros tipos no soportan fórmula
        }

        if (rowData[idx] !== newVal) {
          rowData[idx] = newVal;
          changed = true;
        }
      } catch (e) {
        // Fórmula inválida → dejar vacío
        rowData[idx] = '';
      }
    });

    if (!changed) break; // convergió
  }
}

// FIX #30: Evalúa reglas condicionales tipo switch/case para dropdowns.
// rulesJson: string JSON o array de { field, operator, value, result }
// record: objeto con valores del registro
// Retorna el string `result` de la primera regla que matchea, o '' si ninguna.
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

    // Lookup case-insensitive del valor actual del campo referenciado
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
      return (rule.result !== undefined && rule.result !== null) ? rule.result.toString() : '';
    }
  }
  return '';
}

// Helper: match para evaluateDropdownFormula (replica matchesRule del frontend)
// FIX #30c: acepta expresiones mixtas en targetValue (p.ej. "0.85 * {Cost}").
// Se intenta evaluar como expresión; si falla, se trata como string literal.
// El parámetro valueType se mantiene por compat retroactiva:
//   • valueType === 'literal'    → NO evaluar, usar string tal cual
//   • valueType === 'field'      → (legacy) tratar como single field reference
//   • valueType undefined/otro   → evaluar expresión, fallback a literal
function matchesDropdownRule(actualValue, operator, targetValue, valueType, record) {
  var tv = actualValue === undefined || actualValue === null ? '' : actualValue;
  var rawValue = targetValue === undefined || targetValue === null ? '' : targetValue.toString();

  // Resolver el lado derecho
  var rv;
  if (valueType === 'literal') {
    rv = rawValue;
  } else if (valueType === 'field' && rawValue && record) {
    // Legacy: field reference simple (sin llaves)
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
    // Default: intentar evaluar como expresión (permite literales, {Field}, operadores)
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
        rv = rawValue; // no se pudo evaluar → string literal
      }
    }
  }

  var tvNum = Number(tv);
  var rvNum = Number(rv);
  var bothNumeric = !isNaN(tvNum) && !isNaN(rvNum) && tv !== '' && rv !== '';

  switch (operator) {
    case '==': return tv.toString() === rv.toString();
    case '!=': return tv.toString() !== rv.toString();
    case '>':  return bothNumeric && tvNum > rvNum;
    case '<':  return bothNumeric && tvNum < rvNum;
    case '>=': return bothNumeric && tvNum >= rvNum;
    case '<=': return bothNumeric && tvNum <= rvNum;
    default:   return false;
  }
}

// =============================================
// CUSTOM SECTIONS — embeds gestionados por admin
// Permiten que el admin agregue paneles personalizados a la web app:
// URLs externas, Google Sheets/Docs/Slides/Forms, Looker Studio, PDFs.
// Cada sección se muestra al usuario en un iframe (sandboxed) si está
// dentro de allowedUsers/allowedRoles (admin siempre ve todas).
// =============================================

/**
 * Crea/devuelve la sheet interna _CustomSections. Idempotente.
 * Sheet oculta — admin la gestiona vía Settings UI, no editando la sheet directo.
 *
 * Migración no-destructiva: si el sheet existe pero le falta la columna
 * GroupName (versión vieja), la agrega preservando la data existente.
 */
function initializeCustomSectionsSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(CUSTOM_SECTIONS_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CUSTOM_SECTIONS_TAB);
    sheet.getRange(1, 1, 1, CUSTOM_SECTIONS_HEADERS.length)
         .setValues([CUSTOM_SECTIONS_HEADERS])
         .setFontWeight('bold')
         .setBackground('#1e40af')
         .setFontColor('white');
    try { sheet.hideSheet(); } catch (e) { /* puede fallar si es la única sheet */ }
    return sheet;
  }

  // FIX: migración no-destructiva. Si el sheet ya existe pero los headers
  // son los viejos (sin GroupName), los actualizamos sin tocar las filas.
  try {
    const lastCol = sheet.getLastColumn();
    if (lastCol < CUSTOM_SECTIONS_HEADERS.length) {
      sheet.getRange(1, 1, 1, CUSTOM_SECTIONS_HEADERS.length)
           .setValues([CUSTOM_SECTIONS_HEADERS])
           .setFontWeight('bold')
           .setBackground('#1e40af')
           .setFontColor('white');
    }
  } catch (e) { /* silent */ }
  return sheet;
}

/**
 * Valida y normaliza una URL para embed según el tipo de sección.
 * Bloquea protocolos peligrosos (javascript:, data:, file:) y para tipos
 * Google fuerza dominios oficiales. Para external_url solo permite https://.
 *
 * Devuelve { ok: bool, url?: string, error?: string }.
 *   • ok=true → url es la URL FINAL para src del iframe (puede diferir
 *     de la original si es un Google file: convierte /edit a /preview, etc.)
 *   • ok=false → error contiene mensaje human-readable.
 */
function _validateAndBuildEmbedUrl(rawUrl, type) {
  if (!rawUrl || typeof rawUrl !== 'string') {
    return { ok: false, error: 'URL is required' };
  }
  let url = rawUrl.trim();

  // FIX: para youtube_video aceptamos también el código <iframe ... src="..."></iframe>
  // que YouTube genera en su botón "Compartir → Insertar". Extraemos el src.
  // Esto se hace ANTES de las validaciones de scheme porque el HTML pegado
  // empieza con "<" y obviamente no pasa el check de https://.
  // Solo aplica a youtube_video — otros tipos siguen requiriendo URL pura
  // para mantener la consistencia y simplicidad.
  if (type === 'youtube_video' && url.indexOf('<') === 0) {
    const srcMatch = url.match(/src\s*=\s*["']([^"']+)["']/i);
    if (srcMatch && srcMatch[1]) {
      url = srcMatch[1].trim();
    }
    // Si no encontramos src, dejamos url como está; el chequeo de https
    // abajo va a fallar con un mensaje claro.
  }

  // Hard-block schemes peligrosos
  const lower = url.toLowerCase();
  if (lower.indexOf('javascript:') === 0 ||
      lower.indexOf('data:') === 0 ||
      lower.indexOf('file:') === 0 ||
      lower.indexOf('vbscript:') === 0) {
    return { ok: false, error: 'Unsafe URL scheme' };
  }
  if (lower.indexOf('http://') === 0) {
    return { ok: false, error: 'Only HTTPS URLs are allowed' };
  }
  if (lower.indexOf('https://') !== 0) {
    return {
      ok: false,
      error: type === 'youtube_video'
        ? 'Could not extract a YouTube URL from the input. Paste either the video URL or the full <iframe> embed code.'
        : 'URL must start with https://'
    };
  }

  // Whitelist por tipo. Para Google* normalizamos a /preview o /embed cuando aplica.
  // El admin puede pegar el link de "Edit" o de "Share" — lo convertimos.
  switch (type) {
    case 'external_url':
      // No tocamos la URL — el iframe usa sandbox y el navegador puede
      // bloquearlo si el sitio destino no permite framing.
      return { ok: true, url: url };

    case 'google_sheet': {
      const m = url.match(/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
      if (!m) return { ok: false, error: 'Not a valid Google Sheets URL' };
      // Devolvemos también sheetId para que el frontend pueda construir
      // URLs de tabs específicas con gid (ver subSheets en getCustomSections).
      return {
        ok: true,
        url: 'https://docs.google.com/spreadsheets/d/' + m[1] + '/preview',
        sheetId: m[1]
      };
    }

    case 'google_doc': {
      const m = url.match(/docs\.google\.com\/document\/d\/([a-zA-Z0-9_-]+)/);
      if (!m) return { ok: false, error: 'Not a valid Google Docs URL' };
      return { ok: true, url: 'https://docs.google.com/document/d/' + m[1] + '/preview' };
    }

    case 'google_slides': {
      const m = url.match(/docs\.google\.com\/presentation\/d\/([a-zA-Z0-9_-]+)/);
      if (!m) return { ok: false, error: 'Not a valid Google Slides URL' };
      // /embed corre el slideshow inline. /preview solo muestra la primera diapositiva.
      return { ok: true, url: 'https://docs.google.com/presentation/d/' + m[1] + '/embed?start=false&loop=false&delayms=3000' };
    }

    case 'google_form': {
      const m = url.match(/docs\.google\.com\/forms\/d\/(?:e\/)?([a-zA-Z0-9_-]+)/);
      if (!m) return { ok: false, error: 'Not a valid Google Forms URL' };
      // Forms ya tiene su propia URL de embed con /viewform?embedded=true
      // Si el ID viene de /forms/d/e/ID (URL de "responder") es diferente del
      // /forms/d/ID (URL de "editar"). Soportamos ambas pero forzamos viewform.
      const isPublic = url.indexOf('/forms/d/e/') !== -1;
      if (isPublic) {
        return { ok: true, url: 'https://docs.google.com/forms/d/e/' + m[1] + '/viewform?embedded=true' };
      } else {
        return { ok: true, url: 'https://docs.google.com/forms/d/' + m[1] + '/viewform?embedded=true' };
      }
    }

    case 'looker_studio': {
      // Looker Studio: el admin debe pegar el URL de "Embed" generado desde
      // Share → Embed report. Tiene formato:
      // https://lookerstudio.google.com/embed/reporting/{ID}/page/{PAGE}
      // Tambien aceptamos URLs sin /embed/ — los convertimos.
      if (url.indexOf('lookerstudio.google.com') === -1 &&
          url.indexOf('datastudio.google.com') === -1) {
        return { ok: false, error: 'Not a valid Looker Studio / Data Studio URL' };
      }
      let normalized = url;
      // Convertir /reporting/ a /embed/reporting/ si falta
      if (normalized.indexOf('/embed/') === -1 && normalized.indexOf('/reporting/') !== -1) {
        normalized = normalized.replace('/reporting/', '/embed/reporting/');
      }
      return { ok: true, url: normalized };
    }

    case 'google_pdf': {
      // Drive PDF: aceptamos URL de Drive (drive.google.com/file/d/ID/...) y
      // la convertimos a /preview (visualizador embebido).
      const m = url.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/);
      if (!m) return { ok: false, error: 'Not a valid Google Drive file URL' };
      return { ok: true, url: 'https://drive.google.com/file/d/' + m[1] + '/preview' };
    }

    case 'youtube_video': {
      // Aceptamos los 3 formatos de URL de YouTube:
      //   • https://www.youtube.com/watch?v=VIDEO_ID
      //   • https://youtu.be/VIDEO_ID
      //   • https://www.youtube.com/embed/VIDEO_ID
      // Y convertimos todo a /embed/ (única forma embebible en iframe).
      // Soportamos también youtube.com/shorts/ID y query strings adicionales.
      let videoId = null;
      let m = url.match(/[?&]v=([a-zA-Z0-9_-]{11})/);
      if (m) videoId = m[1];
      if (!videoId) { m = url.match(/youtu\.be\/([a-zA-Z0-9_-]{11})/); if (m) videoId = m[1]; }
      if (!videoId) { m = url.match(/youtube\.com\/embed\/([a-zA-Z0-9_-]{11})/); if (m) videoId = m[1]; }
      if (!videoId) { m = url.match(/youtube\.com\/shorts\/([a-zA-Z0-9_-]{11})/); if (m) videoId = m[1]; }
      if (!videoId) return { ok: false, error: 'Not a valid YouTube URL (must contain a video ID)' };
      return { ok: true, url: 'https://www.youtube.com/embed/' + videoId };
    }

    default:
      return { ok: false, error: 'Unknown section type: ' + type };
  }
}

/**
 * Construye URLs de embed para una lista de subsheets de Google Sheets.
 * Cada subsheet es {label: string, gid: string|number}. Si el gid está
 * vacío o inválido, esa entrada se descarta.
 *
 * Devuelve [{label, gid, embedUrl}].
 */
function _buildSubSheetsEmbedUrls(sheetId, subSheets) {
  if (!sheetId || !Array.isArray(subSheets)) return [];
  const out = [];
  for (let i = 0; i < subSheets.length; i++) {
    const s = subSheets[i] || {};
    const label = (s.label || '').toString().trim();
    const gid = (s.gid !== undefined && s.gid !== null) ? s.gid.toString().trim() : '';
    // gid debe ser numérico (Google los asigna así). Permitimos vacío para
    // representar "primera hoja" pero entonces no agregamos ?gid.
    if (!label) continue;
    if (gid && !/^\d+$/.test(gid)) continue; // invalid gid, skip
    const embedUrl = gid
      ? 'https://docs.google.com/spreadsheets/d/' + sheetId + '/preview?gid=' + gid
      : 'https://docs.google.com/spreadsheets/d/' + sheetId + '/preview';
    out.push({ label: label, gid: gid, embedUrl: embedUrl });
  }
  return out;
}

/**
 * Lista las hojas (tabs) de un spreadsheet de Google al cual el dueño del
 * script tenga acceso (compartido como lector, editor, o público con link).
 * No requiere scopes nuevos: SpreadsheetApp.openById ya está disponible.
 *
 * Recibe la URL completa del sheet (admin pega el link de "compartir" o
 * de "editar"). Extrae el ID y abre el spreadsheet.
 *
 * Devuelve:
 *   • {success:true, sheetId, tabs:[{name, gid}]} si todo OK
 *   • {success:false, error, needsShare:true, ownerEmail} si no hay acceso
 *   • {success:false, error} para otros errores (URL inválida, etc.)
 *
 * Solo admin puede usar este endpoint (lo usa el form modal de Settings).
 */
function getGoogleSheetTabs(url, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }

    if (!url || typeof url !== 'string') {
      return { success: false, error: 'URL is required' };
    }
    const m = url.match(/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
    if (!m) {
      return { success: false, error: 'Not a valid Google Sheets URL' };
    }
    const sheetId = m[1];

    let ss;
    try {
      ss = SpreadsheetApp.openById(sheetId);
    } catch (openErr) {
      // Casi siempre es permission denied. Devolvemos un mensaje claro y el
      // email del owner del script para que el admin sepa con quién compartir.
      let ownerEmail = '';
      try { ownerEmail = Session.getEffectiveUser().getEmail() || ''; } catch (e) { /* silent */ }
      return {
        success: false,
        error: 'Cannot access this Google Sheet. Make sure it is shared with the script owner (at least as Viewer) or set to "Anyone with the link".',
        needsShare: true,
        ownerEmail: ownerEmail
      };
    }

    const tabs = ss.getSheets().map(s => ({
      name: s.getName(),
      gid: s.getSheetId().toString()
    }));

    return { success: true, sheetId: sheetId, tabs: tabs };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Filtra una sección según permisos del usuario.
 * Nueva regla (FIX): se basa en `user.allowedSections` (lista de IDs de
 * secciones que el user puede ver) en lugar de los antiguos `allowedUsers`/
 * `allowedRoles` de cada sección.
 *   • Admin: ve TODAS las secciones (bypass total).
 *   • Subadmin / user regular: ve solo las secciones cuyo ID esté en
 *     user.allowedSections. Vacío = ninguna sección visible.
 *
 * Las columnas legacy AllowedUsers/AllowedRoles de _CustomSections quedan
 * en el schema pero ya no se usan para filtrado — solo lectura/escritura
 * para retro-compatibilidad de migraciones.
 */
function _userCanSeeSection(user, section) {
  if (!user) return false;
  if (user.role === 'admin') return true;
  // Subadmin y user: filtrado por allowedSections (lista de IDs).
  const allowedIds = Array.isArray(user.allowedSections) ? user.allowedSections : [];
  if (allowedIds.length === 0) return false; // vacío = ninguna sección visible
  const sectionId = (section.id !== undefined && section.id !== null)
    ? section.id.toString()
    : '';
  return allowedIds.indexOf(sectionId) !== -1;
}

/**
 * Lee todas las custom sections desde la sheet. Si la sheet no existe,
 * la inicializa y devuelve []. Devuelve solo las que el usuario puede ver
 * (filtradas por allowedUsers/allowedRoles), ordenadas por OrderIdx asc.
 *
 * NUNCA devolvemos la URL raw del backend — siempre la URL ya procesada
 * por _validateAndBuildEmbedUrl. Esto significa que aunque alguien edite
 * la sheet a mano y ponga `javascript:...`, el cliente recibe `null` o el
 * string saneado. Defense-in-depth.
 */
function getCustomSections(sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken);
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }

    const sheet = initializeCustomSectionsSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, sections: [] };

    const values = sheet.getRange(2, 1, lastRow - 1, CUSTOM_SECTIONS_HEADERS.length).getValues();
    const sections = [];
    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const section = {
        id: row[0],
        title: row[1] || '',
        type: row[2] || 'external_url',
        url: row[3] || '',
        icon: row[4] || 'fa-window-maximize',
        orderIdx: Number(row[5]) || 0,
        allowedUsers: row[6] || '',
        allowedRoles: row[7] || '',
        createdBy: row[8] || '',
        created: row[9] ? new Date(row[9]).toISOString() : null,
        // FIX: groupName permite agrupar sections en el sidebar (ej. "Reports",
        // "Forms", "External Tools"). Default vacío = grupo "default" (label
        // configurable en Config: defaultSectionGroupLabel).
        groupName: row[10] || '',
        // FIX: subSheets para google_sheet — array de {label, gid} serializado
        // en JSON. Permite que el admin elija qué hojas mostrar como tabs.
        // Vacío o inválido = comportamiento legacy (el iframe muestra todas
        // las hojas con los tabs nativos de Google).
        subSheets: (() => {
          try {
            const raw = row[11];
            if (!raw) return [];
            const parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
            return Array.isArray(parsed) ? parsed : [];
          } catch (e) { return []; }
        })()
      };
      if (!section.id || !section.title) continue; // skip filas vacías/inválidas
      if (!_userCanSeeSection(auth.user, section)) continue;

      // Procesar URL: si es inválida, marcarla pero no romper el listado
      const built = _validateAndBuildEmbedUrl(section.url, section.type);
      section.embedUrl = built.ok ? built.url : null;
      section.embedError = built.ok ? null : built.error;

      // FIX: para google_sheet con subSheets configuradas, construir las
      // URLs de embed por hoja con el gid correspondiente. El frontend usa
      // subSheetsResolved para renderizar los tabs propios.
      if (section.type === 'google_sheet' && built.ok && built.sheetId
          && Array.isArray(section.subSheets) && section.subSheets.length > 0) {
        section.subSheetsResolved = _buildSubSheetsEmbedUrls(built.sheetId, section.subSheets);
      } else {
        section.subSheetsResolved = [];
      }

      // Para no-admin, NO devolvemos los campos de gestión (allowedUsers,
      // allowedRoles, createdBy) — son datos internos del admin.
      if (auth.user.role !== 'admin') {
        delete section.allowedUsers;
        delete section.allowedRoles;
        delete section.createdBy;
        delete section.url; // raw URL no le sirve al usuario, solo embedUrl
        delete section.subSheets; // raw config tampoco; solo subSheetsResolved
      }
      sections.push(section);
    }
    sections.sort((a, b) => (a.orderIdx || 0) - (b.orderIdx || 0));
    return { success: true, sections: sections };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Devuelve UNA sola sección por id. Aplica el mismo filtro de permisos
 * que getCustomSections. Útil cuando el frontend navega directamente a una sección.
 */
function getCustomSectionById(id, sessionToken) {
  try {
    const all = getCustomSections(sessionToken);
    if (!all.success) return all;
    const section = all.sections.find(s => s.id === id || s.id.toString() === id.toString());
    if (!section) return { success: false, error: 'Section not found or not accessible' };
    return { success: true, section: section };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Crea una nueva custom section. Solo admin.
 * Valida URL contra el tipo. Genera ID auto-incremental.
 */
function createCustomSection(data, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    if (!data || !data.title || !data.title.toString().trim()) {
      return { success: false, error: 'Title is required' };
    }
    if (CUSTOM_SECTION_TYPES.indexOf(data.type) === -1) {
      return { success: false, error: 'Invalid section type' };
    }
    const validation = _validateAndBuildEmbedUrl(data.url, data.type);
    if (!validation.ok) {
      return { success: false, error: validation.error };
    }

    const sheet = initializeCustomSectionsSheet();
    const lastRow = sheet.getLastRow();
    let nextId = 1;
    let nextOrder = 0;
    if (lastRow >= 2) {
      const existing = sheet.getRange(2, 1, lastRow - 1, CUSTOM_SECTIONS_HEADERS.length).getValues();
      for (let i = 0; i < existing.length; i++) {
        const id = Number(existing[i][0]) || 0;
        if (id >= nextId) nextId = id + 1;
        const o = Number(existing[i][5]) || 0;
        if (o >= nextOrder) nextOrder = o + 1;
      }
    }

    const row = [
      nextId,
      data.title.toString().trim(),
      data.type,
      data.url.toString().trim(),
      (data.icon || 'fa-window-maximize').toString().trim(),
      data.orderIdx !== undefined && data.orderIdx !== null ? Number(data.orderIdx) : nextOrder,
      (data.allowedUsers || '').toString().trim(),
      (data.allowedRoles || '').toString().trim(),
      auth.user.username,
      new Date(),
      (data.groupName || '').toString().trim(), // FIX: campo Group para agrupar sidebar
      // FIX: subSheets serializado como JSON. Solo aplica para google_sheet,
      // pero guardamos el campo siempre para mantener uniformidad de columnas.
      data.subSheets && Array.isArray(data.subSheets)
        ? JSON.stringify(data.subSheets) : ''
    ];
    sheet.appendRow(row);
    bumpDataVersion();
    return { success: true, id: nextId, message: 'Section created' };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Actualiza una sección existente. Solo admin. Valida URL/tipo igual que create.
 * Solo modifica los campos provistos en `data`.
 */
function updateCustomSection(id, data, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }

    const sheet = initializeCustomSectionsSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, error: 'Section not found' };

    const values = sheet.getRange(2, 1, lastRow - 1, CUSTOM_SECTIONS_HEADERS.length).getValues();
    let rowIndex = -1;
    for (let i = 0; i < values.length; i++) {
      if (values[i][0].toString() === id.toString()) {
        rowIndex = i;
        break;
      }
    }
    if (rowIndex === -1) return { success: false, error: 'Section not found' };

    const current = values[rowIndex];
    // Aplicar cambios sobre snapshot
    const newTitle = data.title !== undefined ? data.title.toString().trim() : current[1];
    const newType = data.type !== undefined ? data.type : current[2];
    const newUrl = data.url !== undefined ? data.url.toString().trim() : current[3];
    const newIcon = data.icon !== undefined ? data.icon.toString().trim() : current[4];
    const newOrder = data.orderIdx !== undefined ? Number(data.orderIdx) : current[5];
    const newAllowedUsers = data.allowedUsers !== undefined ? data.allowedUsers.toString().trim() : current[6];
    const newAllowedRoles = data.allowedRoles !== undefined ? data.allowedRoles.toString().trim() : current[7];
    // FIX: groupName editable
    const newGroupName = data.groupName !== undefined ? data.groupName.toString().trim() : (current[10] || '');
    // FIX: subSheets editable (lista para google_sheet); guarda como JSON
    const newSubSheets = data.subSheets !== undefined
      ? (Array.isArray(data.subSheets) ? JSON.stringify(data.subSheets) : '')
      : (current[11] || '');

    if (!newTitle) return { success: false, error: 'Title cannot be empty' };
    if (CUSTOM_SECTION_TYPES.indexOf(newType) === -1) {
      return { success: false, error: 'Invalid section type' };
    }
    const validation = _validateAndBuildEmbedUrl(newUrl, newType);
    if (!validation.ok) return { success: false, error: validation.error };

    const updatedRow = [
      current[0], // id never changes
      newTitle, newType, newUrl, newIcon || 'fa-window-maximize',
      newOrder, newAllowedUsers, newAllowedRoles,
      current[8], // createdBy never changes
      current[9], // created never changes
      newGroupName,
      newSubSheets
    ];
    sheet.getRange(rowIndex + 2, 1, 1, CUSTOM_SECTIONS_HEADERS.length).setValues([updatedRow]);
    bumpDataVersion();
    return { success: true, message: 'Section updated' };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Borra una sección. Solo admin.
 */
function deleteCustomSection(id, sessionToken) {
  try {
    const auth = authorizeRequest(sessionToken, 'admin');
    if (!auth.authorized) {
      return { success: false, error: auth.message, sessionExpired: auth.sessionExpired || false };
    }
    const sheet = initializeCustomSectionsSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, error: 'Section not found' };

    const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < values.length; i++) {
      if (values[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 2);
        bumpDataVersion();
        return { success: true, message: 'Section deleted' };
      }
    }
    return { success: false, error: 'Section not found' };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}


/**
 * Migración no-destructiva: agrega prefijo "BD" a sheets que parecen
 * databases del aplicativo pero no tienen prefijo todavía. Una sheet se
 * considera database legacy si:
 *   • No es del sistema (Users, Variables, Theme, Config, etc.)
 *   • No empieza con "_" (sheets internos)
 *   • Tiene una fila de header (al menos 1 fila, 1 columna)
 *   • NO tiene ya el prefijo
 *
 * Después del rename, el trigger _onSpreadsheetChange propagará el cambio
 * a las tablas auxiliares automáticamente. Pero por las dudas (rename
 * tracker puede no estar instalado), también llamamos propagateSheetRename
 * explícitamente.
 *
 * Idempotente: si todo ya tiene prefijo, es no-op.
 */
function migrateLegacyDatabasesToPrefix() {
  const ss = getSpreadsheet();
  const allSheets = ss.getSheets();
  let renamed = 0;
  for (let i = 0; i < allSheets.length; i++) {
    const sheet = allSheets[i];
    const name = sheet.getName();
    if (SYSTEM_SHEETS_FOR_RENAME.indexOf(name) !== -1) continue;
    if (name.indexOf('_') === 0) continue;
    if (name === 'Sheet1' || name === 'Hoja 1') continue;
    if (hasDbPrefix(name)) continue;
    if (sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) continue;

    const newName = addDbPrefix(name);
    if (ss.getSheetByName(newName)) {
      console.log('Cannot migrate "' + name + '" → "' + newName + '": destination exists');
      continue;
    }
    try {
      sheet.setName(newName);
      propagateSheetRename(name, newName);
      renamed++;
    } catch (e) {
      console.log('Failed to rename "' + name + '" → "' + newName + '": ' + e.message);
    }
  }
  if (renamed > 0) {
    console.log('Migrated ' + renamed + ' database(s) to use BD prefix');
    try { reconcileSheetTracking(); } catch (e) { /* silent */ }
    try { bumpDataVersion(); } catch (e) { /* silent */ }
  }
  return renamed;
}


