/**
 * Amrabad Tiger Reserve – Watergrid: "Add record" save service.
 *
 * Paste this into the Apps Script editor of the "watergrid" Google Sheet
 * (Extensions > Apps Script), then deploy it as a Web app. See README.md.
 * All names start with WG_ / wg so this file can sit beside other scripts
 * in the same project (e.g. an AppSheet photo-URL script) without clashing.
 *
 * What it does when the website sends a new record:
 *  - suggests Good / Under Repair / Natural from a photo (Google Gemini)
 *  - edits a record (old values kept in the "edit_history" tab)
 *  - deletes a record when asked (the row is kept in the "deleted_records" tab)
 *  - checks the entry code (Script property ENTRY_CODE, if set)
 *  - gives the record the next ID_No
 *  - saves the photo (if any) into the Drive folder WG_PHOTO_FOLDER_ID,
 *    shared as "anyone with the link can view", like the existing photos
 *  - appends one row to the "artificial" tab, matching columns by their header names
 */

const WG_SHEET_NAME = 'artificial';
const WG_PHOTO_FOLDER_ID = 'PASTE_DRIVE_FOLDER_ID_HERE'; // folder for new photos (e.g. your artificial_Images folder)
const WG_TIME_ZONE = 'Asia/Kolkata';

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const d = JSON.parse(e.postData.contents || '{}');

    const code = PropertiesService.getScriptProperties().getProperty('ENTRY_CODE');
    if (code && String(d.code || '') !== code) return wgOut({ ok: false, error: 'The entry code is not correct.' });

    if (d.action === 'delete') return wgDelete(d);
    if (d.action === 'update') return wgUpdate(d);
    if (d.action === 'condition') return wgCondition(d);

    const required = { structure: 'Structure', division: 'Division', range: 'Range', section: 'Section', beat: 'Beat', condition: 'Condition' };
    const missing = Object.keys(required).filter(k => !String(d[k] || '').trim()).map(k => required[k]);
    if (missing.length) return wgOut({ ok: false, error: 'Missing: ' + missing.join(', ') });
    const lat = Number(d.lat), lng = Number(d.lng);
    if (String(d.lat || '').trim() === '' || String(d.lng || '').trim() === '' || !(lat > 6 && lat < 37 && lng > 68 && lng < 98))
      return wgOut({ ok: false, error: 'Latitude and longitude are required (decimal numbers, e.g. 16.44747 and 79.16115).' });

    const sh = SpreadsheetApp.getActive().getSheetByName(WG_SHEET_NAME);
    if (!sh) return wgOut({ ok: false, error: 'Tab "' + WG_SHEET_NAME + '" not found in the sheet.' });

    const lastCol = sh.getLastColumn();
    const head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    const key = h => String(h).toLowerCase().replace(/[^a-z0-9]/g, '');
    const col = {};
    head.forEach((h, i) => { col[key(h)] = i; });
    if (!('idno' in col)) return wgOut({ ok: false, error: 'Column ID_No not found in the sheet.' });

    // Next ID
    const lastRow = sh.getLastRow();
    let maxId = 1000;
    if (lastRow > 1) {
      sh.getRange(2, col.idno + 1, lastRow - 1, 1).getValues().forEach(r => {
        const n = Number(r[0]);
        if (!isNaN(n) && n > maxId) maxId = n;
      });
    }
    const id = maxId + 1;

    const now = new Date();
    const time = Utilities.formatDate(now, WG_TIME_ZONE, 'HH:mm:ss');
    const date = /^\d{2}\/\d{2}\/\d{4}$/.test(d.date || '') ? d.date : Utilities.formatDate(now, WG_TIME_ZONE, 'dd/MM/yyyy');

    // Photo
    // Photo: a problem here never blocks saving the record; it is reported back as photoError
    let photoUrl = '', photoFile = '', photoError = '';
    if (d.photo && String(d.photo).indexOf('base64,') > 0) {
      try {
        const b64 = String(d.photo).split('base64,')[1];
        const name = id + '.Photo.' + Utilities.formatDate(now, WG_TIME_ZONE, 'HHmmss') + '.jpg';
        const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', name);
        const file = DriveApp.getFolderById(WG_PHOTO_FOLDER_ID).createFile(blob);
        // The folder is already shared "anyone with the link"; this extra step may be refused by Google, which is fine
        try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
        photoUrl = 'https://drive.google.com/uc?export=view&id=' + file.getId();
        photoFile = 'artificial_Images/' + name;
      } catch (e) {
        photoError = String(e && e.message || e);
      }
    }

    // Store values with the same types as the existing rows: numbers as numbers, date/time as real date/time
    const row = new Array(lastCol).fill('');
    const set = (k, v) => { if (k in col && v !== undefined && v !== null) row[col[k]] = String(v).trim(); };
    const setNum = (k, v) => { const t = String(v == null ? '' : v).trim(); if (k in col) row[col[k]] = t !== '' && !isNaN(Number(t)) ? Number(t) : t; };
    const dm = date.split('/').map(Number);
    const dateSerial = (Date.UTC(dm[2], dm[1] - 1, dm[0]) - Date.UTC(1899, 11, 30)) / 86400000;
    const tm = time.split(':').map(Number);
    const timeSerial = (tm[0] * 3600 + tm[1] * 60 + tm[2]) / 86400;
    setNum('idno', id);
    set('division', d.division);
    set('range', d.range);
    set('section', d.section);
    set('beat', d.beat);
    setNum('compn0', d.compt);
    set('location', d.location);
    set('scheme', d.scheme);
    setNum('year', d.year);
    set('structure', d.structure);
    setNum('latitude', d.lat);
    setNum('longitude', d.lng);
    set('photo', photoFile);
    set('photourl', photoUrl);
    if ('picturetakendate' in col) row[col.picturetakendate] = dateSerial;
    if ('time' in col) row[col.time] = timeSerial;
    // Grid_ID always comes from the location (2x2 km grid); form value only if the point is outside all grid boxes
    let gridId = '';
    try { gridId = wgGridAt(d.lat, d.lng); } catch (e) {}
    setNum('gridid', gridId !== '' ? gridId : d.grid);
    set('corebuffer', d.zone);
    // Condition column (Good / Under Repair); older sheets used 'Remarks'
    if ('condition' in col) set('condition', d.condition); else set('remarks', d.condition);

    // Copy the cell formats of the first data row (number, date dd/mm/yyyy, time) so the new row looks the same
    const r = lastRow + 1;
    const target = sh.getRange(r, 1, 1, lastCol);
    if (lastRow >= 2) sh.getRange(2, 1, 1, lastCol).copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    target.setValues([row]);

    return wgOut({ ok: true, id: id, row: r, grid: row[col.gridid], photoUrl: photoUrl, photoFile: photoFile, photoError: photoError, time: time });
  } catch (err) {
    return wgOut({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* Edit a record: changes the given row in place. The old values are copied to the "edit_history" tab first. */
function wgUpdate(d) {
  const id = String(d.id || '').trim();
  if (!/^\d+$/.test(id)) return wgOut({ ok: false, error: 'No record ID given.' });
  const required = { structure: 'Structure', division: 'Division', range: 'Range', section: 'Section', beat: 'Beat', condition: 'Condition' };
  const missing = Object.keys(required).filter(k => !String(d[k] || '').trim()).map(k => required[k]);
  if (missing.length) return wgOut({ ok: false, error: 'Missing: ' + missing.join(', ') });
  const lat = Number(d.lat), lng = Number(d.lng);
  if (!(lat > 6 && lat < 37 && lng > 68 && lng < 98)) return wgOut({ ok: false, error: 'Latitude and longitude are required (decimal numbers, e.g. 16.44747 and 79.16115).' });
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(WG_SHEET_NAME);
  if (!sh) return wgOut({ ok: false, error: 'Tab "' + WG_SHEET_NAME + '" not found in the sheet.' });
  const lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const key = h => String(h).toLowerCase().replace(/[^a-z0-9]/g, '');
  const col = {}; head.forEach((h, i) => { col[key(h)] = i; });
  if (!('idno' in col) || lastRow < 2) return wgOut({ ok: false, error: 'Record ' + id + ' was not found.' });
  const rows = [];
  sh.getRange(2, col.idno + 1, lastRow - 1, 1).getValues().forEach((r, i) => { if (String(r[0]).trim() === id) rows.push(i + 2); });
  if (!rows.length) return wgOut({ ok: false, error: 'Record ' + id + ' was not found (it may have been deleted).' });
  if (rows.length > 1) return wgOut({ ok: false, error: 'More than one row has ID ' + id + '. Edit it in the sheet directly.' });
  const r = rows[0];
  const old = sh.getRange(r, 1, 1, lastCol).getValues()[0];
  const row = old.slice();
  const set = (k, v) => { if (k in col && v !== undefined && v !== null) row[col[k]] = String(v).trim(); };
  const setNum = (k, v) => { if (!(k in col) || v === undefined || v === null) return; const t = String(v).trim(); row[col[k]] = t !== '' && !isNaN(Number(t)) ? Number(t) : t; };
  set('division', d.division); set('range', d.range); set('section', d.section); set('beat', d.beat);
  setNum('compn0', d.compt); set('location', d.location); set('scheme', d.scheme); setNum('year', d.year);
  set('structure', d.structure); setNum('latitude', d.lat); setNum('longitude', d.lng); set('corebuffer', d.zone);
  if ('condition' in col) set('condition', d.condition); else set('remarks', d.condition);
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(d.date || '') && 'picturetakendate' in col) {
    const dm = d.date.split('/').map(Number);
    row[col.picturetakendate] = (Date.UTC(dm[2], dm[1] - 1, dm[0]) - Date.UTC(1899, 11, 30)) / 86400000;
  }
  let gridId = '';
  try { gridId = wgGridAt(d.lat, d.lng); } catch (e) {}
  setNum('gridid', gridId !== '' ? gridId : (d.grid || ''));
  // New photo (optional): saved as a new file; the old file is left in Drive
  let photoUrl = '', photoFile = '', photoError = '';
  if (d.photo && String(d.photo).indexOf('base64,') > 0) {
    try {
      const now = new Date();
      const name = id + '.Photo.' + Utilities.formatDate(now, WG_TIME_ZONE, 'HHmmss') + '.jpg';
      const blob = Utilities.newBlob(Utilities.base64Decode(String(d.photo).split('base64,')[1]), 'image/jpeg', name);
      const file = DriveApp.getFolderById(WG_PHOTO_FOLDER_ID).createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      photoUrl = 'https://drive.google.com/uc?export=view&id=' + file.getId();
      photoFile = 'artificial_Images/' + name;
      set('photo', photoFile); set('photourl', photoUrl);
    } catch (e) { photoError = String(e && e.message || e); }
  }
  // Old photo: moved to the Drive trash when asked (Google empties the trash after 30 days)
  let oldPhoto = '';
  if (photoUrl && d.deleteOldPhoto && 'photourl' in col) {
    const m = String(old[col.photourl] || '').match(/[?&]id=([\w-]+)/) || String(old[col.photourl] || '').match(/\/d\/([\w-]+)/);
    if (m) {
      try { DriveApp.getFileById(m[1]).setTrashed(true); oldPhoto = 'deleted'; }
      catch (e) { oldPhoto = 'not deleted: ' + String(e && e.message || e); }
    } else oldPhoto = 'none';
  }
  let hist = ss.getSheetByName('edit_history');
  if (!hist) { hist = ss.insertSheet('edit_history'); hist.getRange(1, 1, 1, lastCol + 1).setValues([head.concat(['Edited on (old values)'])]); hist.setFrozenRows(1); }
  hist.appendRow(old.concat([Utilities.formatDate(new Date(), WG_TIME_ZONE, 'dd/MM/yyyy HH:mm:ss')]));
  sh.getRange(r, 1, 1, lastCol).setValues([row]);
  return wgOut({ ok: true, id: Number(id), updated: true, grid: row[col.gridid], photoUrl: photoUrl, photoFile: photoFile, photoError: photoError, oldPhoto: oldPhoto });
}

/* Delete a record: the row is moved to the "deleted_records" tab (with the date and time of deletion), then removed from the main tab. */
function wgDelete(d) {
  const id = String(d.id || '').trim();
  if (!/^\d+$/.test(id)) return wgOut({ ok: false, error: 'No record ID given.' });
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(WG_SHEET_NAME);
  if (!sh) return wgOut({ ok: false, error: 'Tab "' + WG_SHEET_NAME + '" not found in the sheet.' });
  const lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const key = h => String(h).toLowerCase().replace(/[^a-z0-9]/g, '');
  const ci = head.map(key).indexOf('idno');
  if (ci < 0) return wgOut({ ok: false, error: 'Column ID_No not found in the sheet.' });
  if (lastRow < 2) return wgOut({ ok: false, error: 'Record ' + id + ' was not found.' });
  const ids = sh.getRange(2, ci + 1, lastRow - 1, 1).getValues().map(r => String(r[0]).trim());
  const hits = [];
  ids.forEach((v, i) => { if (v === id) hits.push(i + 2); });
  if (!hits.length) return wgOut({ ok: false, error: 'Record ' + id + ' was not found (it may already be deleted).' });
  if (hits.length > 1) return wgOut({ ok: false, error: 'More than one row has ID ' + id + '. Delete it in the sheet directly.' });
  const row = hits[0];
  const si = head.map(key).indexOf('structure');
  if (d.structure && si >= 0) {
    const s = String(sh.getRange(row, si + 1).getValue()).trim().toLowerCase();
    if (s && s !== String(d.structure).trim().toLowerCase()) return wgOut({ ok: false, error: 'Record ' + id + ' in the sheet is not a ' + d.structure + '. Nothing was deleted; reload the page and try again.' });
  }
  let bin = ss.getSheetByName('deleted_records');
  if (!bin) { bin = ss.insertSheet('deleted_records'); bin.getRange(1, 1, 1, lastCol + 1).setValues([head.concat(['Deleted on'])]); bin.setFrozenRows(1); }
  const vals = sh.getRange(row, 1, 1, lastCol).getValues()[0];
  bin.appendRow(vals.concat([Utilities.formatDate(new Date(), WG_TIME_ZONE, 'dd/MM/yyyy HH:mm:ss')]));
  sh.deleteRow(row);
  // Photo: moved to the Drive trash when asked (Google empties the trash after 30 days)
  let photo = '';
  const pu = head.map(key).indexOf('photourl');
  if (d.deletePhoto && pu >= 0) {
    const u = String(vals[pu] || ''), m = u.match(/[?&]id=([\w-]+)/) || u.match(/\/d\/([\w-]+)/);
    if (m) { try { DriveApp.getFileById(m[1]).setTrashed(true); photo = 'deleted'; } catch (e) { photo = 'not deleted: ' + String(e && e.message || e); } }
    else photo = 'none';
  }
  return wgOut({ ok: true, id: Number(id), deleted: true, photo: photo });
}

/* Suggest Good / Under Repair from a structure photo using Google Gemini (free API key from aistudio.google.com). */
const WG_GEMINI_KEY = 'PASTE_YOUR_GEMINI_KEY_HERE'; // or set Script property GEMINI_API_KEY
const WG_GEMINI_MODELS = ['gemini-3.5-flash-lite', 'gemini-flash-lite-latest', 'gemini-flash-latest', 'gemini-3.8-flash'];
function wgCondition(d) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || WG_GEMINI_KEY;
  if (!key || /PASTE_/.test(key)) return wgOut({ ok: false, error: 'Photo condition check is not set up: paste a Gemini API key into WG_GEMINI_KEY in the Apps Script.' });
  const m = /^data:(image\/[a-z]+);base64,(.+)$/i.exec(String(d.photo || ''));
  if (!m) return wgOut({ ok: false, error: 'No photo received.' });
  const prompt = 'You inspect photos of water structures in Amrabad Tiger Reserve forest, Telangana, India: saucer pits, check dams, percolation tanks, mini percolation tanks, farm ponds, cattle troughs, solar bore wells and similar. ' +
    (d.structure ? 'The staff say this structure is a "' + d.structure + '". ' : '') +
    'Decide its physical condition. "Good" = intact and usable (no visible breakage; dry or seasonal vegetation is fine). ' +
    '"Under Repair" = clearly damaged or not usable: cracked or broken walls, lining or apron; breached or eroded bund; collapsed sides; heavily silted or filled up; leaking; broken pipes, trough, pump or solar panels. ' +
    '"Natural" = a natural water source (stream pool, natural pond, spring, rock pool or lake) rather than a man-made structure. ' +
    'If the structure is not visible or you cannot judge, answer "Unclear". ' +
    'Reply with JSON only: {"condition":"Good"|"Under Repair"|"Natural"|"Unclear","confidence":0-100,"reason":"one short sentence of what you see"}';
  const body = { contents: [{ role: 'user', parts: [{ inline_data: { mime_type: m[1], data: m[2] } }, { text: prompt }] }], generationConfig: { responseMimeType: 'application/json' } };
  let last = '';
  for (const model of WG_GEMINI_MODELS) {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent',
      { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
    const code = res.getResponseCode(), txt = res.getContentText();
    if (code === 404) { last = model + ' not available'; continue; }
    if (code !== 200) { let msg = txt; try { msg = JSON.parse(txt).error.message; } catch (e) {} return wgOut({ ok: false, error: 'Gemini: ' + String(msg).slice(0, 300) }); }
    let out = '';
    try { out = JSON.parse(txt).candidates[0].content.parts.map(p => p.text || '').join(''); } catch (e) {}
    const j = (() => { try { return JSON.parse(out); } catch (e) { const s = out.match(/\{[\s\S]*\}/); try { return s ? JSON.parse(s[0]) : null; } catch (e2) { return null; } } })();
    if (!j) return wgOut({ ok: false, error: 'Gemini gave no readable answer.' });
    const c = /repair|damag/i.test(j.condition) ? 'Under Repair' : /natur/i.test(j.condition) ? 'Natural' : /good/i.test(j.condition) ? 'Good' : 'Unclear';
    return wgOut({ ok: true, condition: c, confidence: Number(j.confidence) || 0, reason: String(j.reason || '').slice(0, 300), model: model });
  }
  return wgOut({ ok: false, error: 'No Gemini model available (' + last + '). Update WG_GEMINI_MODELS in the Apps Script.' });
}

function doGet() {
  return wgOut({ ok: true, message: 'Watergrid add-record service is running.' });
}

function wgOut(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Run this once from the editor to grant permissions and check the setup. */
function wgCheckSetup() {
  const sh = SpreadsheetApp.getActive().getSheetByName(WG_SHEET_NAME);
  Logger.log('Sheet tab: ' + (sh ? sh.getName() + ' (' + sh.getLastRow() + ' rows)' : 'NOT FOUND'));
  Logger.log('Photo folder: ' + DriveApp.getFolderById(WG_PHOTO_FOLDER_ID).getName());
  Logger.log('Entry code set: ' + !!PropertiesService.getScriptProperties().getProperty('ENTRY_CODE'));
}

/* ---------------- Grid_ID from the 2x2 km grid (2x2grids.kml) ---------------- */
const WG_GRIDS_URL = 'https://raw.githubusercontent.com/atrdbms/watergrid/main/grids.json';
let wgGridsCache = null;
function wgLoadGrids() {
  if (!wgGridsCache) {
    const j = JSON.parse(UrlFetchApp.fetch(WG_GRIDS_URL).getContentText());
    wgGridsCache = j.grids.map(g => ({ id: g[0], ring: [[g[7][0], g[7][1]], [g[7][2], g[7][3]], [g[7][4], g[7][5]], [g[7][6], g[7][7]]] }));
  }
  return wgGridsCache;
}
/** Returns the Grid_ID of the grid box containing the point, or '' if it is outside all boxes. */
function wgGridAt(lat, lng) {
  lat = Number(lat); lng = Number(lng);
  if (!(lat > 6 && lat < 37 && lng > 68 && lng < 98)) return '';
  for (const g of wgLoadGrids()) {
    let inside = false;
    for (let i = 0, j = 3; i < 4; j = i++) {
      const [xi, yi] = g.ring[i], [xj, yj] = g.ring[j];
      if ((yi > lat) !== (yj > lat) && lng < (xj - xi) * (lat - yi) / (yj - yi) + xi) inside = !inside;
    }
    if (inside) return g.id;
  }
  return '';
}
/**
 * Run once from the editor: rewrites the Grid_ID column for every record whose
 * Latitude/Longitude falls inside a grid box. Records outside all boxes, or
 * without a valid location, are left unchanged. Undo with File > Version history if needed.
 */
function wgFixGridIds() {
  const sh = SpreadsheetApp.getActive().getSheetByName(WG_SHEET_NAME);
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).toLowerCase().replace(/[^a-z0-9]/g, ''));
  const gc = head.indexOf('gridid'), la = head.indexOf('latitude'), lo = head.indexOf('longitude');
  if (gc < 0 || la < 0 || lo < 0) throw new Error('Grid_ID, Latitude or Longitude column not found');
  const data = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const out = sh.getRange(2, gc + 1, lastRow - 1, 1).getValues();
  let changed = 0, same = 0, outside = 0, noLoc = 0;
  data.forEach((r, i) => {
    if (r.every(c => c === '' || c === null)) return;
    const lat = Number(r[la]), lng = Number(r[lo]);
    if (!(lat > 6 && lat < 37 && lng > 68 && lng < 98)) { noLoc++; return; }
    const g = wgGridAt(lat, lng);
    if (g === '') { outside++; return; }
    if (String(out[i][0]).trim() === String(g)) { same++; return; }
    out[i][0] = Number(g); changed++;
  });
  sh.getRange(2, gc + 1, lastRow - 1, 1).setValues(out);
  const msg = 'Grid_ID updated: ' + changed + ' changed, ' + same + ' already correct, ' + outside + ' outside all grid boxes (unchanged), ' + noLoc + ' without a valid location (unchanged).';
  Logger.log(msg);
  return msg;
}
