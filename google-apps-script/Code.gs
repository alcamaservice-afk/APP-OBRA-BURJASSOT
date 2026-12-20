/**
 * Google Apps Script backend v2.0 per "Casa Burjassot - Trabajos"
 * 100% retrocompatibile con la struttura esistente (Sheet + Drive + google.script.run + API JSON esterna).
 *
 * IMPORTANTE:
 * - Prima di sovrascrivere il progetto Apps Script esistente, verificare sempre il PIN e il nome del foglio
 *   presenti nel Codice.gs originale.
 * - Le foto multiple vengono sempre serializzate come array JSON (`JSON.stringify`) nella colonna `fotos`,
 *   mantenendo anche il primo ID nella colonna `foto` per retrocompatibilità totale.
 */

const FOTOS_FOLDER_ID = '1OL2IBI2OeGSyI5oNxsyWF_XiUMRqH8Ew'; // Casa Burjassot - Fotos
const DEFAULT_PIN_PROP = 'EDIT_PIN';
const FALLBACK_PIN = '5113';

function getEditPin_() {
  var props = PropertiesService.getScriptProperties();
  return props.getProperty(DEFAULT_PIN_PROP) || props.getProperty('PIN') || FALLBACK_PIN;
}

function setup() {
  PropertiesService.getScriptProperties().setProperty(DEFAULT_PIN_PROP, FALLBACK_PIN);
  return 'OK';
}

function normHeader_(h) {
  return String(h || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toLowerCase();
}

function assertPin_(pin) {
  const expected = getEditPin_();
  if (!expected) {
    throw new Error('PIN non configurato in ScriptProperties (EDIT_PIN o PIN). Controlla il Codice.gs originale prima del deploy.');
  }
  if (String(pin || '').trim() !== String(expected).trim()) {
    throw new Error('PIN incorrecto');
  }
}

function checkPin(pin) {
  const expected = getEditPin_();
  if (!expected) return false;
  return String(pin || '').trim() === String(expected).trim();
}

function getTrabajosSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var s = sheets[i];
    if (s.getLastRow() >= 1) {
      var headers = s.getRange(1, 1, 1, Math.max(1, s.getLastColumn())).getValues()[0].map(normHeader_);
      if (headers.indexOf('titulo') !== -1 || headers.indexOf('trabajo') !== -1) return s;
    }
  }
  return ss.getSheetByName('Trabajos') || sheets[0];
}

function getHeaderMap_(sheet, ensureCols) {
  var lastCol = Math.max(1, sheet.getLastColumn());
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var map = {};
  for (var c = 0; c < headers.length; c++) {
    var key = normHeader_(headers[c]);
    if (key) map[key] = c;
  }
  if (map.titulo === undefined && map.trabajo !== undefined) {
    map.titulo = map.trabajo;
  }
  if (ensureCols && ensureCols.length) {
    for (var i = 0; i < ensureCols.length; i++) {
      var req = normHeader_(ensureCols[i]);
      if (map[req] === undefined) {
        var newColIdx = sheet.getLastColumn();
        sheet.getRange(1, newColIdx + 1).setValue(req);
        map[req] = newColIdx;
      }
    }
  }
  return { map: map, totalCols: sheet.getLastColumn() };
}

function parseBool_(v) {
  if (v === true || v === false) return v;
  var s = String(v || '').trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'sí' || s === 'si' || s === 'x' || s === '✓';
}

function parsePhotoList_(fotoVal, fotosVal) {
  var out = [];
  function pushItem(val) {
    if (!val) return;
    if (Array.isArray(val)) {
      for (var i = 0; i < val.length; i++) pushItem(val[i]);
      return;
    }
    var s = String(val).trim();
    if (!s) return;
    if (s.charAt(0) === '[') {
      try {
        var parsed = JSON.parse(s);
        if (Array.isArray(parsed)) {
          pushItem(parsed);
          return;
        }
      } catch (e) { /* fallback */ }
    }
    if (s.indexOf(',') !== -1) {
      var parts = s.split(',');
      for (var j = 0; j < parts.length; j++) pushItem(parts[j]);
      return;
    }
    if (out.indexOf(s) === -1) out.push(s);
  }
  pushItem(fotosVal);
  pushItem(fotoVal);
  return out;
}

function getData() {
  var sheet = getTrabajosSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var hm = getHeaderMap_(sheet, []);
  var map = hm.map;
  var values = sheet.getRange(2, 1, lastRow - 1, hm.totalCols).getValues();
  var out = [];

  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    var id = map.id !== undefined ? String(row[map.id] || '').trim() : String(r + 2);
    var titulo = map.titulo !== undefined ? String(row[map.titulo] || '').trim() : '';
    if (!titulo && !id) continue;

    var fotos = parsePhotoList_(
      map.foto !== undefined ? row[map.foto] : '',
      map.fotos !== undefined ? row[map.fotos] : ''
    );

    out.push({
      id: id || String(r + 2),
      titulo: titulo,
      zona: map.zona !== undefined ? String(row[map.zona] || '').trim() : '',
      oficio: map.oficio !== undefined ? String(row[map.oficio] || '').trim() : '',
      tienda: map.tienda !== undefined ? String(row[map.tienda] || '').trim() : '',
      acordado: map.acordado !== undefined ? parseBool_(row[map.acordado]) : false,
      hecho: map.hecho !== undefined ? parseBool_(row[map.hecho]) : false,
      foto: fotos[0] || '',
      fotos: fotos
    });
  }
  return out;
}

function findRowById_(rows, map, id) {
  var target = String(id || '').trim();
  if (!target) return -1;
  for (var r = 0; r < rows.length; r++) {
    var rowId = map.id !== undefined ? String(rows[r][map.id] || '').trim() : '';
    if ((rowId || String(r + 2)) === target) return r;
  }
  return -1;
}

function toggleHecho(pin, id, checked) {
  assertPin_(pin);
  var sheet = getTrabajosSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var hm = getHeaderMap_(sheet, ['hecho']);
  var rows = sheet.getRange(2, 1, lastRow - 1, hm.totalCols).getValues();
  var r = findRowById_(rows, hm.map, id);
  if (r === -1) throw new Error('Trabajo no encontrado: ' + id);

  sheet.getRange(r + 2, hm.map.hecho + 1).setValue(!!checked);
  SpreadsheetApp.flush();
  return getData();
}

function deleteTarea(pin, id) {
  assertPin_(pin);
  var sheet = getTrabajosSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var hm = getHeaderMap_(sheet, []);
  var rows = sheet.getRange(2, 1, lastRow - 1, hm.totalCols).getValues();
  var r = findRowById_(rows, hm.map, id);
  if (r === -1) throw new Error('Trabajo no encontrado: ' + id);

  sheet.deleteRow(r + 2);
  SpreadsheetApp.flush();
  return getData();
}

function uploadBase64Photo_(base64Data, titlePrefix) {
  var folder = DriveApp.getFolderById(FOTOS_FOLDER_ID);
  var cleanBase64 = String(base64Data || '').replace(/^data:image\/\w+;base64,/, '');
  var bytes = Utilities.base64Decode(cleanBase64);
  var safeName = (titlePrefix || 'obra').replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 32);
  var blob = Utilities.newBlob(bytes, 'image/jpeg', safeName + '_' + Date.now() + '.jpg');
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}

function saveTarea(pin, tarea, newPhotosInput) {
  assertPin_(pin);
  if (!tarea || !String(tarea.titulo || '').trim()) {
    throw new Error('Escribe un título');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getTrabajosSheet_();
    var hm = getHeaderMap_(sheet, ['id', 'titulo', 'zona', 'oficio', 'tienda', 'acordado', 'hecho', 'foto', 'fotos']);
    var map = hm.map;

    var lastRow = sheet.getLastRow();
    var targetRowIdx = -1;
    var existingRow = null;

    if (tarea.id && lastRow >= 2) {
      var rows = sheet.getRange(2, 1, lastRow - 1, hm.totalCols).getValues();
      var foundIdx = findRowById_(rows, map, tarea.id);
      if (foundIdx !== -1) {
        targetRowIdx = foundIdx + 2;
        existingRow = rows[foundIdx].slice();
      }
    }

    var finalPhotos = [];
    if (Array.isArray(tarea.keepFotos)) {
      finalPhotos = parsePhotoList_(null, tarea.keepFotos);
    } else if (!tarea.quitarFoto && existingRow) {
      finalPhotos = parsePhotoList_(existingRow[map.foto], existingRow[map.fotos]);
    }

    var uploads = [];
    if (Array.isArray(newPhotosInput)) {
      uploads = newPhotosInput;
    } else if (newPhotosInput && newPhotosInput.data) {
      uploads = [newPhotosInput];
    }

    for (var u = 0; u < uploads.length; u++) {
      if (uploads[u] && uploads[u].data) {
        var newId = uploadBase64Photo_(uploads[u].data, tarea.titulo);
        if (finalPhotos.indexOf(newId) === -1) finalPhotos.push(newId);
      }
    }

    var finalId = tarea.id ? String(tarea.id).trim() : Utilities.getUuid().slice(0, 8);
    var rowBuffer = existingRow || new Array(hm.totalCols).fill('');
    while (rowBuffer.length < hm.totalCols) rowBuffer.push('');

    rowBuffer[map.id] = finalId;
    rowBuffer[map.titulo] = String(tarea.titulo || '').trim();
    rowBuffer[map.zona] = String(tarea.zona || '').trim();
    rowBuffer[map.oficio] = String(tarea.oficio || '').trim();
    rowBuffer[map.tienda] = String(tarea.tienda || '').trim();
    rowBuffer[map.acordado] = !!tarea.acordado;
    rowBuffer[map.hecho] = !!tarea.hecho;
    rowBuffer[map.foto] = finalPhotos[0] || '';
    rowBuffer[map.fotos] = JSON.stringify(finalPhotos);

    if (targetRowIdx !== -1) {
      sheet.getRange(targetRowIdx, 1, 1, hm.totalCols).setValues([rowBuffer]);
    } else {
      sheet.appendRow(rowBuffer);
    }
    SpreadsheetApp.flush();
    return getData();
  } finally {
    lock.releaseLock();
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : '';
    if (action === 'getData') {
      return jsonOut_({ status: 'success', tareas: getData() });
    }
    if (action === 'checkPin') {
      var ok = checkPin(e.parameter.pin || '');
      return jsonOut_({ status: 'success', valid: ok });
    }
    // Fallback HTML se esiste Index.html nel progetto GAS
    try {
      return HtmlService.createHtmlOutputFromFile('Index')
        .setTitle('Casa Burjassot · Trabajos pendientes')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    } catch (htmlErr) {
      return jsonOut_({ status: 'success', tareas: getData() });
    }
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var action = body.action || '';
    if (action === 'toggleHecho') {
      return jsonOut_({ status: 'success', tareas: toggleHecho(body.pin, body.id, body.hecho) });
    }
    if (action === 'deleteTarea') {
      return jsonOut_({ status: 'success', tareas: deleteTarea(body.pin, body.id) });
    }
    if (action === 'saveTarea') {
      return jsonOut_({ status: 'success', tareas: saveTarea(body.pin, body.tarea, body.newPhotos || body.photo || []) });
    }
    return jsonOut_({ status: 'error', message: 'Acción no reconocida: ' + action });
  } catch (err) {
    return jsonOut_({ status: 'error', message: err.message || String(err) });
  }
}
