/**
 * Tablero de Tareas Xochi — backend en Google Apps Script
 *
 * Guarda el tablero como un JSON en Google Drive, los adjuntos en una carpeta
 * de Drive y lleva una bitácora + listado de tareas en Google Sheets.
 *
 * CONFIGURACIÓN (una sola vez):
 *  1. Configuración del proyecto (engranaje) → Propiedades del script →
 *     agregar  APP_PASSWORD = <la clave del equipo>.   (Nunca en el código.)
 *  2. Ejecutar la función  setup()  y aceptar los permisos.
 *  3. Implementar → Nueva implementación → Aplicación web
 *       Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 *     Copiar la URL /exec y pegarla en API_URL dentro del HTML.
 */

const APP_NAME = 'Tablero de Tareas Xochi';
const MAX_UPLOAD_BYTES = 25 * 1024 * 1024; // 25 MB por archivo

/* ------------------------------------------------------------------ */
/*  Entrada HTTP                                                       */
/* ------------------------------------------------------------------ */

function doGet() {
  return ContentService.createTextOutput(APP_NAME + ' · API activa');
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return out_({ ok: false, error: 'bad_request' });
  }

  const pass = PropertiesService.getScriptProperties().getProperty('APP_PASSWORD');
  if (!pass) return out_({ ok: false, error: 'no_password_set' });
  if (!req.key || !safeEqual_(String(req.key), pass)) {
    Utilities.sleep(800); // frena intentos repetidos de adivinar la clave
    return out_({ ok: false, error: 'auth' });
  }

  try {
    switch (req.action) {
      case 'ping':   return out_({ ok: true, rev: getRev_() });
      case 'load':   return out_(loadBoard_());
      case 'save':   return out_(saveBoard_(req));
      case 'upload': return out_(uploadFile_(req));
      case 'file':   return out_(getFile_(req));
      default:       return out_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    console.error(err);
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

/* ------------------------------------------------------------------ */
/*  Tablero                                                            */
/* ------------------------------------------------------------------ */

function loadBoard_() {
  const id = prop_('BOARD_FILE_ID');
  if (!id) return { ok: true, rev: getRev_(), board: null };
  let text;
  try {
    text = DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8');
  } catch (err) {
    return { ok: true, rev: getRev_(), board: null };
  }
  return { ok: true, rev: getRev_(), board: JSON.parse(text) };
}

function saveBoard_(req) {
  if (!req.board || !Array.isArray(req.board.items)) return { ok: false, error: 'bad_board' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = getRev_();
    // Otro dispositivo guardó después de que este cargó → no sobrescribir.
    if (Number(req.baseRev) !== cur) return { ok: true, conflict: true, rev: cur };

    const folder = mainFolder_();
    const json = JSON.stringify(req.board);
    const blob = Utilities.newBlob(json, 'application/json', 'tablero.json');

    // Se crea un archivo nuevo y el anterior va a la papelera (queda 30 días
    // como respaldo). setContent() falla con tableros de más de 10 MB.
    const nuevo = folder.createFile(blob);
    const oldId = prop_('BOARD_FILE_ID');
    setProp_('BOARD_FILE_ID', nuevo.getId());
    if (oldId) {
      try { DriveApp.getFileById(oldId).setTrashed(true); } catch (err) {}
    }

    const rev = cur + 1;
    setProp_('BOARD_REV', String(rev));

    try { logToSheet_(req.board, rev, req.device); } catch (err) { console.error(err); }
    return { ok: true, rev: rev };
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/*  Adjuntos                                                           */
/* ------------------------------------------------------------------ */

function uploadFile_(req) {
  if (!req.data || !req.name) return { ok: false, error: 'bad_file' };
  const bytes = Utilities.base64Decode(req.data);
  if (bytes.length > MAX_UPLOAD_BYTES) return { ok: false, error: 'too_big' };
  const blob = Utilities.newBlob(bytes, req.mime || 'application/octet-stream', String(req.name));
  const f = filesFolder_().createFile(blob);
  return { ok: true, driveId: f.getId() };
}

function getFile_(req) {
  const f = DriveApp.getFileById(String(req.driveId));
  // Solo se entregan archivos de la carpeta de adjuntos del tablero.
  const folderId = filesFolder_().getId();
  const parents = f.getParents();
  let inside = false;
  while (parents.hasNext()) if (parents.next().getId() === folderId) { inside = true; break; }
  if (!inside) return { ok: false, error: 'forbidden' };
  const blob = f.getBlob();
  return { ok: true, name: f.getName(), mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

/* ------------------------------------------------------------------ */
/*  Google Sheets: bitácora y listado de tareas                        */
/* ------------------------------------------------------------------ */

const CATS_ = { procesos: 'Procesos', xochi: 'Xochi', rnd: 'R&D', otro: 'Otro' };

function logToSheet_(board, rev, device) {
  const ss = SpreadsheetApp.openById(prop_('SHEET_ID'));
  const tareas = board.items.filter(function (i) { return i.type === 'idea'; });
  const hechas = tareas.filter(function (i) { return i.status === 'Hecho'; }).length;

  ss.getSheetByName('Bitácora').appendRow([
    new Date(), rev, String(device || '').slice(0, 80),
    tareas.length - hechas, hechas, board.items.length
  ]);

  // El listado solo se reescribe cuando cambian las tareas o sus pasos.
  const rows = [];
  tareas.forEach(function (t) {
    const score = Math.round((t.impact * 2 + (6 - t.effort) + t.urgency) / 20 * 100);
    const base = [t.title || 'Tarea sin título', CATS_[t.cat] || t.cat, t.status, score, t.impact, t.effort, t.urgency, t.completedAt || ''];
    const steps = Array.isArray(t.steps) ? t.steps : [];
    if (!steps.length) rows.push(base.concat(['', '', '']));
    steps.forEach(function (s) { rows.push(base.concat([s.text, s.due || '', s.done ? 'Sí' : 'No'])); });
  });
  const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(rows)));
  if (hash === prop_('TASKS_HASH')) return;

  const sh = ss.getSheetByName('Tareas');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  setProp_('TASKS_HASH', hash);
}

/* ------------------------------------------------------------------ */
/*  Instalación y mantenimiento (ejecutar desde el editor)             */
/* ------------------------------------------------------------------ */

function setup() {
  const folder = mainFolder_();
  const files = filesFolder_();

  let ssId = prop_('SHEET_ID');
  if (!ssId) {
    const ss = SpreadsheetApp.create(APP_NAME + ' · Registro');
    const log = ss.getSheets()[0].setName('Bitácora');
    log.appendRow(['Fecha', 'Revisión', 'Dispositivo', 'Tareas abiertas', 'Completadas', 'Elementos']);
    log.setFrozenRows(1);
    const t = ss.insertSheet('Tareas');
    t.appendRow(['Tarea', 'Categoría', 'Estado', 'Puntaje', 'Impacto', 'Esfuerzo', 'Urgencia', 'Completada', 'Paso', 'Fecha', 'Hecho']);
    t.setFrozenRows(1);
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    ssId = ss.getId();
    setProp_('SHEET_ID', ssId);
  }
  if (!prop_('BOARD_REV')) setProp_('BOARD_REV', '0');
  if (!PropertiesService.getScriptProperties().getProperty('APP_PASSWORD')) {
    console.warn('Falta la propiedad APP_PASSWORD (Configuración del proyecto → Propiedades del script).');
  }
  console.log('Carpeta: ' + folder.getUrl());
  console.log('Adjuntos: ' + files.getUrl());
  console.log('Registro: https://docs.google.com/spreadsheets/d/' + ssId);
}

/** Manda a la papelera los adjuntos que ya ninguna tarjeta usa (con más de 1 día). */
function limpiarAdjuntos() {
  const r = loadBoard_();
  if (!r.board) return;
  const used = {};
  r.board.items.forEach(function (i) { if (i.driveId) used[i.driveId] = true; });
  const limit = Date.now() - 24 * 3600 * 1000;
  const it = filesFolder_().getFiles();
  let n = 0;
  while (it.hasNext()) {
    const f = it.next();
    if (!used[f.getId()] && f.getDateCreated().getTime() < limit) { f.setTrashed(true); n++; }
  }
  console.log(n + ' adjunto(s) enviados a la papelera');
}

/* ------------------------------------------------------------------ */
/*  Utilidades                                                         */
/* ------------------------------------------------------------------ */

function mainFolder_() {
  const id = prop_('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) {} }
  const f = DriveApp.createFolder(APP_NAME);
  setProp_('FOLDER_ID', f.getId());
  return f;
}

function filesFolder_() {
  const id = prop_('FILES_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) {} }
  const f = mainFolder_().createFolder('Adjuntos');
  setProp_('FILES_FOLDER_ID', f.getId());
  return f;
}

function getRev_() { return Number(prop_('BOARD_REV') || 0); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, v); }

function safeEqual_(a, b) {
  if (a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
