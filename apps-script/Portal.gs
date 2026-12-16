// =====================================================================================
// QC INSPECTION PORTAL – JSON API for the GitHub Pages front end.
// The portal page POSTs {action, token, ...} as text/plain to this web app's /exec URL.
// All data stays in this Google Sheet; photos go to a Drive folder and their links are
// written to the "Photos" column of QC_Inspection.
// Login IDs live in Script Properties (hashed + salted passwords), not in the sheet.
// =====================================================================================

const PORTAL = {
  USERS_KEY: 'PORTAL_USERS',
  FOLDER_KEY: 'PORTAL_PHOTO_FOLDER',
  FOLDER_NAME: 'QC Inspection Photos',
  PHOTOS_HEADER: 'Photos',
  IMG_HEADERS: ['Photo 1', 'Photo 2', 'Photo 3'],
  TOKEN_TTL: 21600,          // 6 h session
  MAX_FAILS: 5,              // wrong passwords before a 15-minute lock
  BOOTSTRAP_ADMIN: 'saikrishna'  // first login with this ID (only while no users exist) becomes admin
};

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = portalHandle_(req);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err), code: (err && err.code) || '' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function portalHandle_(req) {
  const a = String(req.action || '');
  if (a === 'ping') return { ok: true, time: new Date().toISOString() };
  if (a === 'login') return portalLogin_(req.userId, req.password);

  const user = portalAuth_(req.token);
  switch (a) {
    case 'logout':
      CacheService.getScriptCache().remove('tok_' + req.token);
      return { ok: true };
    case 'me':
      return { ok: true, user: user };
    case 'config': {
      const c = getFormConfig();
      return { ok: true, checks: c.checks, defects: c.defects, defectNote: c.defectNote, defaultBatch: c.defaultBatch, user: user };
    }
    case 'model':
      return { ok: true, model: deriveModelFromSerial(req.unit) };
    case 'voc': {
      const r = findVocOptions(req.unit, req.box || '');
      return { ok: true, options: r.options, note: r.note };
    }
    case 'open':
      return { ok: true, items: getOpenInspections() };
    case 'feed':
      return portalFeed_(Number(req.limit) || 40);
    case 'record':
      return portalRecord_(req.unit);
    case 'save':
      return portalSave_(user, req.data, false);
    case 'update':
      return portalSave_(user, req.data, true);
    case 'photo':
      return portalPhoto_(user, req);
    case 'photoThumbs':
      return portalThumbs_(req.ids || []);
    case 'deletePhoto':
      return portalDeletePhoto_(req.id);
    case 'changePassword':
      return portalChangePassword_(user, req.oldPassword, req.newPassword);
    case 'users':
      portalNeedAdmin_(user);
      return { ok: true, users: portalListUsers_() };
    case 'saveUser':
      portalNeedAdmin_(user);
      return portalSaveUser_(user, req);
    default:
      throw new Error('Unknown action: ' + a);
  }
}

// ---------------------------------------------------------------- users + sessions

function portalUsers_() {
  const raw = PropertiesService.getScriptProperties().getProperty(PORTAL.USERS_KEY);
  return raw ? JSON.parse(raw) : {};
}
function portalPutUsers_(u) {
  PropertiesService.getScriptProperties().setProperty(PORTAL.USERS_KEY, JSON.stringify(u));
}
function portalHash_(salt, pw) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}
function portalNewSalt_() {
  return Utilities.getUuid().replace(/-/g, '');
}
function portalErr_(msg, code) {
  const e = new Error(msg); e.code = code; return e;
}
function portalCheckPassword_(pw) {
  pw = String(pw || '');
  if (pw.length < 6) throw new Error('Password must be at least 6 characters.');
  return pw;
}

function portalLogin_(userId, password) {
  const id = String(userId || '').trim().toLowerCase();
  const pw = String(password || '');
  if (!id || !pw) throw new Error('Enter your login ID and password.');
  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + id;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= PORTAL.MAX_FAILS) throw new Error('Too many wrong attempts. Try again in 15 minutes.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let users;
  try {
    users = portalUsers_();
    // First-ever login: the bootstrap admin ID claims the portal and sets its password.
    if (!Object.keys(users).length && id === PORTAL.BOOTSTRAP_ADMIN) {
      portalCheckPassword_(pw);
      const salt = portalNewSalt_();
      users[id] = { name: 'Sai Krishna', role: 'admin', active: true, salt: salt, hash: portalHash_(salt, pw), created: new Date().toISOString() };
      portalPutUsers_(users);
    }
  } finally {
    lock.releaseLock();
  }

  const u = users[id];
  if (!u || !u.active || portalHash_(u.salt, pw) !== u.hash) {
    cache.put(failKey, String(fails + 1), 900);
    throw new Error('Wrong login ID or password.');
  }
  cache.remove(failKey);
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  const session = { id: id, name: u.name, role: u.role };
  cache.put('tok_' + token, JSON.stringify(session), PORTAL.TOKEN_TTL);
  return { ok: true, token: token, user: session, mustChange: !!u.mustChange };
}

function portalAuth_(token) {
  if (!token) throw portalErr_('Please log in.', 'AUTH');
  const cache = CacheService.getScriptCache();
  const raw = cache.get('tok_' + token);
  if (!raw) throw portalErr_('Your session has expired. Please log in again.', 'AUTH');
  const s = JSON.parse(raw);
  const u = portalUsers_()[s.id];
  if (!u || !u.active) { cache.remove('tok_' + token); throw portalErr_('This login ID is disabled.', 'AUTH'); }
  cache.put('tok_' + token, raw, PORTAL.TOKEN_TTL); // sliding session
  return { id: s.id, name: u.name, role: u.role };
}

function portalNeedAdmin_(user) {
  if (user.role !== 'admin') throw new Error('Only an admin can manage login IDs.');
}

function portalListUsers_() {
  const users = portalUsers_();
  return Object.keys(users).sort().map(id => ({
    id: id, name: users[id].name, role: users[id].role, active: users[id].active !== false,
    mustChange: !!users[id].mustChange, created: users[id].created || ''
  }));
}

function portalSaveUser_(admin, req) {
  const id = String(req.userId || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(id)) throw new Error('Login ID: 3–30 letters, numbers, dot, dash or underscore.');
  const name = String(req.name || '').trim();
  if (!name) throw new Error('Enter the person\'s name.');
  const role = req.role === 'admin' ? 'admin' : 'inspector';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const users = portalUsers_();
    const isNew = !users[id];
    if (isNew && !req.password) throw new Error('Set a password for the new login ID.');
    const u = users[id] || { created: new Date().toISOString() };
    u.name = name;
    u.role = role;
    u.active = req.active !== false;
    if (id === admin.id && (!u.active || role !== 'admin')) throw new Error('You cannot disable or demote your own admin login.');
    if (req.password) {
      const pw = portalCheckPassword_(req.password);
      u.salt = portalNewSalt_();
      u.hash = portalHash_(u.salt, pw);
      u.mustChange = id !== admin.id; // person changes it at first login
    }
    users[id] = u;
    portalPutUsers_(users);
    return { ok: true, users: portalListUsers_() };
  } finally {
    lock.releaseLock();
  }
}

function portalChangePassword_(user, oldPw, newPw) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const users = portalUsers_();
    const u = users[user.id];
    if (!u || portalHash_(u.salt, String(oldPw || '')) !== u.hash) throw new Error('Current password is wrong.');
    const pw = portalCheckPassword_(newPw);
    u.salt = portalNewSalt_();
    u.hash = portalHash_(u.salt, pw);
    u.mustChange = false;
    portalPutUsers_(users);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- sheet helpers

function portalSheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.DATA_TAB);
  if (!sh) throw new Error('Data tab "' + CFG.DATA_TAB + '" not found.');
  return sh;
}

/** Column number of the "Photos" header; adds the header after the last column if missing. */
function portalPhotosCol_(sh, create) {
  const lastCol = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const i = head.indexOf(PORTAL.PHOTOS_HEADER);
  if (i > -1) return i + 1;
  if (!create) return 0;
  sh.getRange(1, lastCol + 1).setValue(PORTAL.PHOTOS_HEADER)
    .setFontWeight('bold').setBackground('#1b2530').setFontColor('#ffffff');
  sh.setColumnWidth(lastCol + 1, 260);
  return lastCol + 1;
}

/** Column number of a header in row 1; adds it after the last column (styled, no old validation) if missing. */
function portalHeaderCol_(sh, name, create, width) {
  const lastCol = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const i = head.indexOf(name);
  if (i > -1) return i + 1;
  if (!create) return 0;
  const c = lastCol + 1;
  if (c > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), c - sh.getMaxColumns());
  sh.getRange(1, c).setValue(name).setFontWeight('bold').setBackground('#1b2530').setFontColor('#ffffff')
    .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center');
  sh.getRange(2, c, Math.max(1, sh.getMaxRows() - 1), 1).clearDataValidations();
  sh.setColumnWidth(c, width || 160);
  return c;
}

/** Small preview of a portal photo as a data URL (the thumbnail saved next to it). */
function portalThumbDataUrl_(id) {
  const f = DriveApp.getFileById(id);
  let src = f;
  try { const m = JSON.parse(f.getDescription() || '{}'); if (m.thumb) src = DriveApp.getFileById(m.thumb); } catch (e) {}
  const b = src.getBlob();
  return 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
}

/** Writes the photo links, and up to 3 photos as pictures inside the "Photo 1–3" cells. */
function portalWritePhotos_(sh, row, ids) {
  const pCol = portalPhotosCol_(sh, ids.length > 0);
  if (!pCol) return;
  const cell = sh.getRange(row, pCol);
  cell.clearDataValidations();
  cell.setValue(ids.map(portalPhotoUrl_).join('\n')).setWrap(true);
  let shown = 0;
  PORTAL.IMG_HEADERS.forEach((h, i) => {
    const c = portalHeaderCol_(sh, h, ids.length > 0, 130);
    if (!c) return;
    const r = sh.getRange(row, c);
    r.clearDataValidations();
    if (!ids[i]) { r.clearContent(); return; }
    try {
      const img = SpreadsheetApp.newCellImage().setSourceUrl(portalThumbDataUrl_(ids[i]))
        .setAltTextTitle('Photo ' + (i + 1)).setAltTextDescription(portalPhotoUrl_(ids[i])).build();
      r.setValue(img);
      shown++;
    } catch (e) {
      r.setValue('Photo ' + (i + 1) + ' (see link)');
    }
  });
  if (shown) sh.setRowHeight(row, 96);
}

/** Thin borders round every cell of a data row, so new rows match the rest of the sheet. */
function portalFormatRow_(sh, row) {
  const w = sh.getLastColumn();
  sh.getRange(row, 1, 1, w)
    .setBorder(true, true, true, true, true, true, '#8c97a3', SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment('middle');
}

function portalPhotoIdsFromCell_(v) {
  const ids = [];
  String(v || '').split(/\s+/).forEach(s => {
    const m = s.match(/\/d\/([A-Za-z0-9_-]{20,})/) || s.match(/id=([A-Za-z0-9_-]{20,})/);
    if (m && ids.indexOf(m[1]) < 0) ids.push(m[1]);
  });
  return ids;
}
function portalPhotoUrl_(id) { return 'https://drive.google.com/file/d/' + id + '/view'; }

function portalFmt_(d) {
  if (!d) return '';
  const dt = d instanceof Date ? d : new Date(d);
  if (isNaN(dt)) return String(d);
  return Utilities.formatDate(dt, Session.getScriptTimeZone() || 'Asia/Kolkata', 'dd-MMM-yyyy HH:mm');
}

function portalFeed_(limit) {
  const sh = portalSheet_();
  const last = sh.getLastRow();
  const res = { ok: true, items: [], today: { total: 0, open: 0, closed: 0 }, totals: { total: 0, open: 0, closed: 0 }, serverTime: portalFmt_(new Date()) };
  if (last < 2) return res;
  const cols = getCols(sh);
  const pCol = portalPhotosCol_(sh, false);
  const width = Math.max(cols._width, pCol);
  const vals = sh.getRange(2, 1, last - 1, width).getValues();
  const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
  const todayKey = Utilities.formatDate(new Date(), tz, 'yyyyMMdd');
  for (let i = 0; i < vals.length; i++) {
    const v = vals[i];
    if (!String(v[cols[H.UNIT] - 1]).trim()) continue;
    const st = v[cols[H.STATUS] - 1];
    res.totals.total++;
    if (st === 'Open') res.totals.open++; else if (st === 'Closed') res.totals.closed++;
    const ts = v[cols[H.TS] - 1];
    if (ts instanceof Date && Utilities.formatDate(ts, tz, 'yyyyMMdd') === todayKey) {
      res.today.total++;
      if (st === 'Open') res.today.open++; else if (st === 'Closed') res.today.closed++;
    }
  }
  for (let i = vals.length - 1; i >= 0 && res.items.length < limit; i--) {
    const v = vals[i];
    if (!String(v[cols[H.UNIT] - 1]).trim()) continue;
    res.items.push({
      row: i + 2,
      ts: portalFmt_(v[cols[H.TS] - 1]),
      inspector: v[cols[H.INSP] - 1], batch: v[cols[H.BATCH] - 1], model: v[cols[H.MODEL] - 1],
      unit: String(v[cols[H.UNIT] - 1]), match: v[cols[H.MATCH] - 1], repro: v[cols[H.REPRO] - 1],
      defect: v[cols[H.DEFECT] - 1], status: v[cols[H.STATUS] - 1],
      photos: pCol ? portalPhotoIdsFromCell_(v[pCol - 1]).length : 0
    });
  }
  return res;
}

function portalRecord_(unit) {
  const r = getInspectionByUnit(unit);
  if (!r.found) return { ok: true, found: false };
  const sh = portalSheet_();
  const pCol = portalPhotosCol_(sh, false);
  r.data.photos = pCol ? portalPhotoIdsFromCell_(sh.getRange(r.row, pCol).getValue()) : [];
  r.data.ts = portalFmt_(sh.getRange(r.row, getCols(sh)[H.TS]).getValue());
  return { ok: true, found: true, row: r.row, data: r.data };
}

function portalSave_(user, d, isUpdate) {
  if (!d) throw new Error('Nothing to save.');
  const unit = String(d.unit || '').trim().toUpperCase();
  if (!unit || !String(d.box || '').trim()) throw new Error('Scan both serial numbers.');
  const model = deriveModelFromSerial(unit);
  if (!model) throw new Error('Model could not be found from the unit serial number ' + unit + '. Check the scan.');
  if (!Array.isArray(d.results) || d.results.length !== CHECKS.length) throw new Error('Checklist is incomplete. Reload the page and try again.');
  d.inspector = user.name;     // inspector is always the logged-in person
  d.model = model;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = portalSheet_();
    const cols = getCols(sh);
    const r = recordFromForm(d);
    let row;
    if (isUpdate) {
      row = Number(d.row);
      if (!row || row < 2 || row > sh.getLastRow()) throw new Error('No record loaded to update.');
      const curUnit = String(sh.getRange(row, cols[H.UNIT]).getValue()).trim().toUpperCase();
      const loadedUnit = String(d.loadedUnit || unit).trim().toUpperCase();
      if (curUnit !== loadedUnit) throw new Error('The sheet changed since you loaded this record (row ' + row + ' is now ' + curUnit + '). Load it again.');
      const arr = sh.getRange(row, 1, 1, cols._width).getValues()[0];
      fillRow(arr, cols, r.rec);
      sh.getRange(row, 1, 1, cols._width).setValues([arr]);
    } else {
      r.rec[H.TS] = new Date();
      const arr = new Array(cols._width).fill('');
      fillRow(arr, cols, r.rec);
      sh.appendRow(arr);
      row = sh.getLastRow();
    }
    const ids = (d.photos || []).filter(x => /^[A-Za-z0-9_-]{20,}$/.test(x));
    portalWritePhotos_(sh, row, ids);
    portalFormatRow_(sh, row);
    SpreadsheetApp.flush(); // surface any write error here, as a readable message
    return { ok: true, row: row, match: r.match, conclusion: r.conclusion, model: model };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- photos (Drive)

function portalRootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(PORTAL.FOLDER_KEY);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  let parent = null;
  try {
    const parents = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents();
    if (parents.hasNext()) parent = parents.next();
  } catch (e) {}
  let folder;
  try { folder = (parent || DriveApp.getRootFolder()).createFolder(PORTAL.FOLDER_NAME); }
  catch (e) { folder = DriveApp.getRootFolder().createFolder(PORTAL.FOLDER_NAME); }
  props.setProperty(PORTAL.FOLDER_KEY, folder.getId());
  return folder;
}

function portalUnitFolder_(unit) {
  const root = portalRootFolder_();
  const name = String(unit || 'NO-SERIAL').trim().toUpperCase().replace(/[^A-Z0-9_-]/g, '') || 'NO-SERIAL';
  const it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}

function portalB64_(dataUrl) {
  const m = String(dataUrl || '').match(/^data:image\/(jpeg|png|webp);base64,(.+)$/);
  if (!m) throw new Error('Photo data is not a JPEG/PNG image.');
  return { type: 'image/' + m[1], bytes: Utilities.base64Decode(m[2]) };
}

function portalPhoto_(user, req) {
  const unit = String(req.unit || '').trim().toUpperCase();
  if (!unit) throw new Error('Scan the unit serial number before adding photos.');
  const full = portalB64_(req.image);
  const thumb = req.thumb ? portalB64_(req.thumb) : null;
  if (full.bytes.length > 6 * 1024 * 1024) throw new Error('Photo is too large.');
  const folder = portalUnitFolder_(unit);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyyMMdd_HHmmss');
  const label = String(req.label || '').replace(/[^A-Za-z0-9 _-]/g, '').trim().slice(0, 40);
  const base = unit + '_' + stamp + (label ? '_' + label.replace(/\s+/g, '-') : '');
  const f = folder.createFile(Utilities.newBlob(full.bytes, full.type, base + '.jpg'));
  let thumbId = '';
  if (thumb) {
    const t = folder.createFile(Utilities.newBlob(thumb.bytes, thumb.type, base + '_thumb.jpg'));
    thumbId = t.getId();
  }
  f.setDescription(JSON.stringify({ thumb: thumbId, by: user.name, unit: unit, label: label }));
  return { ok: true, id: f.getId(), url: portalPhotoUrl_(f.getId()), name: f.getName() };
}

function portalThumbs_(ids) {
  const out = {};
  ids.slice(0, 30).forEach(id => {
    try {
      const f = DriveApp.getFileById(id);
      let src = f;
      try { const meta = JSON.parse(f.getDescription() || '{}'); if (meta.thumb) src = DriveApp.getFileById(meta.thumb); } catch (e) {}
      const b = src.getBlob();
      if (b.getBytes().length > 2 * 1024 * 1024) { out[id] = { url: portalPhotoUrl_(id) }; return; }
      out[id] = { url: portalPhotoUrl_(id), data: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) };
    } catch (e) {
      out[id] = { url: portalPhotoUrl_(id), error: 'not found' };
    }
  });
  return { ok: true, thumbs: out };
}

function portalDeletePhoto_(id) {
  const root = portalRootFolder_();
  const f = DriveApp.getFileById(id);
  // Only photos inside the portal's own folder may be removed.
  const parent = f.getParents().hasNext() ? f.getParents().next() : null;
  const grand = parent && parent.getParents().hasNext() ? parent.getParents().next() : null;
  if (!grand || grand.getId() !== root.getId()) throw new Error('That file is not a portal photo.');
  try { const meta = JSON.parse(f.getDescription() || '{}'); if (meta.thumb) DriveApp.getFileById(meta.thumb).setTrashed(true); } catch (e) {}
  f.setTrashed(true);
  return { ok: true };
}

/** Run once from the editor to grant Drive access and create the photo folder. */
function portalAuthorize() {
  const f = portalRootFolder_();
  console.log('Photo folder ready: ' + f.getName() + ' ' + f.getUrl());
}
