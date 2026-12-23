// =====================================================================================
// TV QC – second product on the same portal. Uses the same login IDs, sessions, photo folder
// and web app URL as the projector tool (Portal.gs). Called from portalHandle_ for every
// action that starts with "tv".
//   TV_QC     one row per TV. Status: Pending (in the WH list, not checked yet), Open (NTF,
//             waiting for Varun's remark), Closed, Duplicate (same SN listed again).
//   TV_Lists  the dropdown lists. Type a new value in the next empty row to add it.
// Both tabs are created, and the WH list imported, the first time somebody opens the TV page.
// =====================================================================================

const TVQ = {
  TAB: 'TV_QC',
  LISTS_TAB: 'TV_Lists',
  SOURCE_ID: '1BjbXZEA1efgiEfhgQxaOZr8m0FSHW8NX',  // "WH QC Consolidated report_Lumio.xlsx" (only read, never changed)
  SOURCE_SHEET: 'WH QC Report',
  FIRST_ROW: 4,
  HEAD: ['Timestamp', 'Inspector', 'Model', 'Size', 'TV Back SN', 'TV Back MN', 'TV Inside SN', 'TV MRP SN', 'TV MRP MN',
    'SN / MN Check', 'VOC', 'WH QC Validation Result', 'Remote', 'Base Stands', 'Power Cord', 'AV Cables',
    "NTF Cases (Varun's Remark)", 'Remarks', 'Status', 'Photos', 'Photo 1', 'Photo 2', 'Photo 3', 'List S.No', 'List SN'],
  WIDTHS: [130, 110, 105, 55, 125, 135, 125, 125, 135, 170, 220, 180, 80, 90, 90, 80, 220, 200, 85, 260, 130, 130, 130, 70, 140],
  MODELS: ['FTW1-ADSG', 'FTW1-ADSJ', 'FTW2-ADSG', 'FTW3-ADSG', 'FTW3-ADSJ', 'FTW3-ADSK', 'EPIC1-ADSG', 'EPIC2-ADSI', 'EPIC3-ADSI'],
  SIZES: ['43', '50', '55', '65'],
  RESULTS: ['NTF', 'No Power', 'Standby', 'Blank Display', 'Abnormal Display', 'Display Flickering', 'V-Line / H-Line', 'V-Bar',
    'Black Patch', 'White Patch', 'Dust in Display', 'Stain Mark', 'Display Damage', 'Scratch on Screen', 'WiFi / BT Not Working', 'No Audio', 'Low Brightness'],
  ACC: ['OK', 'Missing', 'Damaged', 'N/A'],
  // First 4 digits of the back label MN -> screen size, as seen in the WH list. Only a suggestion; the inspector can change it.
  SIZE_BY_MN: { '1111': '43', '1116': '43', '1112': '50', '1113': '55', '1114': '55', '1117': '55', '1118': '55', '1115': '65' }
};
const TVC = {};                                   // header -> 0-based column index
TVQ.HEAD.forEach((h, i) => { TVC[h] = i; });
const TV_VARUN = "NTF Cases (Varun's Remark)";

function tvHandle_(a, user, req) {
  switch (a) {
    case 'tvConfig':  return tvConfig_(user);
    case 'tvLookup':  return tvLookup_(req.sn, req.mn);
    case 'tvRecord':  return tvRecord_(req.sn);
    case 'tvSave':    return tvSave_(user, req.data, false);
    case 'tvUpdate':  return tvSave_(user, req.data, true);
    case 'tvFeed':    return tvFeed_(Number(req.limit) || 40);
    case 'tvPending': return tvPending_();
    case 'tvSync':
      portalNeedAdmin_(user);
      return tvSync_();
    default: throw new Error('Unknown action: ' + a);
  }
}

// ---------------------------------------------------------------- tabs

function tvSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TVQ.TAB);
  if (sh) return sh;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    sh = ss.getSheetByName(TVQ.TAB);              // somebody else may have made it while we waited
    if (sh) return sh;
    sh = ss.insertSheet(TVQ.TAB, ss.getSheets().length);
    const n = TVQ.HEAD.length;
    if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
    sh.getRange(1, 1, sh.getMaxRows(), n).setNumberFormat('@');   // serial numbers stay text
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('dd-MMM-yyyy HH:mm');
    sh.getRange(1, 1, 1, n).setValues([TVQ.HEAD]).setFontWeight('bold').setBackground('#1b2530').setFontColor('#ffffff')
      .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center');
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  try {                                            // looks only: never stop the tool for these
    sh.setFrozenRows(1); sh.setFrozenColumns(5);
    TVQ.WIDTHS.forEach((w, i) => sh.setColumnWidth(i + 1, w));
    const all = sh.getRange(2, 1, sh.getMaxRows() - 1, TVQ.HEAD.length);
    const rule = (f, bg, rng) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f).setBackground(bg).setRanges([rng || all]).build();
    const col = h => sh.getRange(2, TVC[h] + 1, sh.getMaxRows() - 1, 1);
    sh.setConditionalFormatRules([
      rule('=LEFT($J2,8)="Mismatch"', '#f4c7c3', col('SN / MN Check')),
      rule('=AND(LEFT($L2,3)="NTF",$Q2="")', '#fff2a8', col(TV_VARUN)),
      rule('=$S2="Duplicate"', '#fce0c0', col('Status')),
      rule('=$S2="Open"', '#fff2a8', col('Status')),
      rule('=$S2="Closed"', '#cfead8', col('Status'))
    ]);
  } catch (e) { console.warn('TV_QC formatting skipped: ' + e.message); }
  try { tvSync_(); } catch (e) { console.warn('WH list not imported: ' + e.message); }
  return sh;
}

function tvRows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, TVQ.HEAD.length).getValues().map((v, i) => ({ row: i + 2, v: v }));
}

function tvLists_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TVQ.LISTS_TAB);
  const seed = [TVQ.MODELS, TVQ.SIZES, TVQ.RESULTS];
  if (!sh) {
    try {
      sh = ss.insertSheet(TVQ.LISTS_TAB, ss.getSheets().length);
      sh.getRange(1, 1, 60, 3).setNumberFormat('@');
      const n = Math.max.apply(null, seed.map(x => x.length));
      const rows = [['Model', 'Size', 'WH QC Validation Result']];
      for (let i = 0; i < n; i++) rows.push(seed.map(x => x[i] || ''));
      sh.getRange(1, 1, rows.length, 3).setValues(rows);
      sh.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#1b2530').setFontColor('#ffffff');
      sh.setColumnWidth(3, 200);
    } catch (e) { return seed; }                   // two people opened it together: use the built-in lists this once
  }
  const last = sh.getLastRow();
  const vals = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
  return seed.map((d, c) => {
    const l = vals.map(r => tvS_(r[c])).filter(Boolean);
    return l.length ? l : d;
  });
}

function tvConfig_(user) {
  tvSheet_();
  const l = tvLists_();
  return { ok: true, models: l[0], sizes: l[1], results: l[2], accessories: TVQ.ACC, sizeByMn: TVQ.SIZE_BY_MN, user: user };
}

// ---------------------------------------------------------------- small helpers

function tvS_(v) { return String(v == null ? '' : v).trim(); }
function tvU_(v) { return tvS_(v).toUpperCase(); }
/** Text typed by a person must never become a formula in the sheet. */
function tvSafe_(v) { v = tvS_(v); return /^[=+]/.test(v) ? "'" + v : v; }
/** A list cell can hold two serials ("A / B"). */
function tvTokens_(v) { return tvU_(v).split(/\s*[\/,]\s*/).filter(x => x && x !== '-'); }
function tvIsDone_(r) { const s = r.v[TVC.Status]; return s === 'Open' || s === 'Closed'; }

/** Same rules as the red cells in the WH report: "-", "N/A" and "No ..." are not compared. */
function tvCheck_(d) {
  const skip = x => !x || x === '-' || x === 'NA' || x === 'N/A' || x.slice(0, 2) === 'NO';
  const bad = [];
  let compared = 0;
  [['TV Inside SN', d.inside, d.sn], ['TV MRP SN', d.mrpSn, d.sn], ['TV MRP MN', d.mrpMn, d.mn]].forEach(t => {
    const a = tvU_(t[1]), b = tvU_(t[2]);
    if (skip(a) || skip(b)) return;
    compared++;
    if (a !== b) bad.push(t[0]);
  });
  return bad.length ? 'Mismatch: ' + bad.join(', ') : compared ? 'Match' : 'Not compared';
}

function tvFind_(rows, sn, mn) {
  sn = tvU_(sn); mn = tvU_(mn);
  const bySn = sn ? rows.filter(r => tvU_(r.v[TVC['TV Back SN']]) === sn || tvTokens_(r.v[TVC['TV Back SN']]).indexOf(sn) > -1) : [];
  const out = { saved: bySn.filter(tvIsDone_).pop() || null, pending: bySn.find(r => r.v[TVC.Status] === 'Pending') || null, listed: bySn, via: 'sn' };
  if (!bySn.length && /^\d{10,}$/.test(mn)) {
    // SN typed wrongly in the WH list: fall back to the MN, only when exactly one waiting TV has it.
    const byMn = rows.filter(r => r.v[TVC.Status] === 'Pending' && tvU_(r.v[TVC['TV Back MN']]) === mn);
    if (byMn.length === 1) { out.pending = byMn[0]; out.listed = byMn; out.via = 'mn'; }
  }
  return out;
}

function tvBrief_(r) {
  return { row: r.row, unit: tvS_(r.v[TVC['TV Back SN']]), ts: portalFmt_(r.v[0]), inspector: tvS_(r.v[TVC.Inspector]), status: tvS_(r.v[TVC.Status]) };
}

// ---------------------------------------------------------------- lookup + record

function tvLookup_(sn, mn) {
  const rows = tvRows_(tvSheet_());
  const f = tvFind_(rows, sn, mn);
  const res = { ok: true, existing: f.saved ? tvBrief_(f.saved) : null, listed: false, via: f.via, vocs: [], listMn: '', listSn: '', size: '', model: '' };
  if (f.pending) {
    const p = f.pending.v;
    res.listed = true;
    res.listNo = tvS_(p[TVC['List S.No']]);
    res.listSn = tvS_(p[TVC['TV Back SN']]);
    res.listMn = tvS_(p[TVC['TV Back MN']]).replace(/^-$/, '');
    res.size = tvS_(p[TVC.Size]);
    f.listed.forEach(r => {
      const voc = tvS_(r.v[TVC.VOC]);
      if (voc && !res.vocs.some(x => x.text.toUpperCase() === voc.toUpperCase())) res.vocs.push({ text: voc, no: tvS_(r.v[TVC['List S.No']]) });
    });
  }
  // Model: the one used last time for a TV with the same MN series (first 6 digits).
  const series = tvU_(mn || res.listMn).slice(0, 6);
  if (/^\d{6}$/.test(series)) {
    let best = null;
    rows.forEach(r => { if (tvIsDone_(r) && r.v[TVC.Model] && tvU_(r.v[TVC['TV Back MN']]).slice(0, 6) === series && (!best || r.v[0] > best.v[0])) best = r; });
    if (best) res.model = tvS_(best.v[TVC.Model]);
  }
  return res;
}

function tvRecord_(sn) {
  const r = tvFind_(tvRows_(tvSheet_()), sn, '').saved;
  if (!r) return { ok: true, found: false };
  const g = h => tvS_(r.v[TVC[h]]);
  return { ok: true, found: true, row: r.row, data: {
    ts: portalFmt_(r.v[0]), inspector: g('Inspector'), model: g('Model'), size: g('Size'), sn: g('TV Back SN'), mn: g('TV Back MN'),
    inside: g('TV Inside SN'), mrpSn: g('TV MRP SN'), mrpMn: g('TV MRP MN'), voc: g('VOC'), result: g('WH QC Validation Result'),
    acc: [g('Remote'), g('Base Stands'), g('Power Cord'), g('AV Cables')], varun: g(TV_VARUN), remarks: g('Remarks'), status: g('Status'),
    photos: portalPhotoIdsFromCell_(r.v[TVC.Photos]) } };
}

// ---------------------------------------------------------------- save

function tvSave_(user, d, isUpdate) {
  if (!d) throw new Error('Nothing to save.');
  d.sn = tvU_(d.sn);
  if (!/^[A-Z0-9-]{6,25}$/.test(d.sn)) throw new Error('Scan or type the TV Back SN.');
  [['model', 'Model'], ['size', 'Size'], ['mn', 'TV Back MN'], ['inside', 'TV Inside SN'], ['mrpSn', 'TV MRP SN'], ['mrpMn', 'TV MRP MN'],
   ['result', 'WH QC Validation Result']].forEach(f => { if (!tvS_(d[f[0]])) throw new Error('Fill in: ' + f[1]); });
  if (!Array.isArray(d.acc) || d.acc.length !== 4 || d.acc.some(x => TVQ.ACC.indexOf(x) < 0)) throw new Error('Accessories list is incomplete.');

  const lock = LockService.getScriptLock();
  tvSheet_();                                      // made before the lock is taken: creating it needs the same lock
  lock.waitLock(20000);
  try {
    const sh = tvSheet_();
    const rows = tvRows_(sh);
    const f = tvFind_(rows, d.sn, d.byMn ? d.mn : '');
    let target = null;
    if (isUpdate) {
      target = rows.find(r => r.row === Number(d.row));
      if (!target || !tvIsDone_(target)) throw new Error('No record loaded to update.');
      const cur = tvU_(target.v[TVC['TV Back SN']]);
      if (cur !== tvU_(d.loadedUnit)) throw new Error('The sheet changed since you loaded this record (row ' + target.row + ' is now ' + cur + '). Load it again.');
      if (f.saved && f.saved.row !== target.row) throw new Error(d.sn + ' is already saved in row ' + f.saved.row + '.');
    } else {
      if (f.saved) return Object.assign({ ok: true, duplicate: true }, tvBrief_(f.saved));   // one row per TV
      target = f.pending;                          // fills the waiting row; a TV that is not in the list gets a new row
    }
    const ntf = /^NTF/i.test(tvS_(d.result));
    const status = ntf && !tvS_(d.varun) ? 'Open' : 'Closed';
    const check = tvCheck_(d);
    const v = target ? target.v.slice() : new Array(TVQ.HEAD.length).fill('');
    const put = (h, x) => { v[TVC[h]] = tvSafe_(x); };
    if (!isUpdate) { v[0] = new Date(); put('Inspector', user.name); }
    put('Model', d.model); put('Size', d.size); put('TV Back SN', d.sn); put('TV Back MN', tvU_(d.mn));
    put('TV Inside SN', d.inside); put('TV MRP SN', d.mrpSn); put('TV MRP MN', d.mrpMn);
    put('SN / MN Check', check); put('VOC', tvS_(d.voc) || 'Not available'); put('WH QC Validation Result', d.result);
    ['Remote', 'Base Stands', 'Power Cord', 'AV Cables'].forEach((h, i) => put(h, d.acc[i]));
    put(TV_VARUN, d.varun); put('Remarks', d.remarks); put('Status', status);

    const upTo = TVC.Photos;                       // photo cells are written separately, so pictures are never overwritten here
    let row;
    if (target) {
      row = target.row;
      portalRetry_(() => { sh.getRange(row, 1, 1, upTo).setValues([v.slice(0, upTo)]); SpreadsheetApp.flush(); return row; });
    } else {
      row = sh.getLastRow() + 1;
      if (row > sh.getMaxRows()) {
        sh.insertRowsAfter(sh.getMaxRows(), 200);
        sh.getRange(row, 2, 200, TVQ.HEAD.length - 1).setNumberFormat('@');
      }
      portalRetry_(() => { sh.getRange(row, 1, 1, upTo).setValues([v.slice(0, upTo)]); SpreadsheetApp.flush(); return row; });
    }
    let warn = '';
    const ids = (d.photos || []).filter(x => /^[A-Za-z0-9_-]{20,}$/.test(x));
    try { if (ids.length || isUpdate) warn = portalWritePhotos_(sh, row, ids); }
    catch (e) { warn = 'Saved, but the photo links could not be written: ' + e.message; console.warn(e); }
    portalFormatRow_(sh, row);
    return { ok: true, row: row, unit: d.sn, check: check, status: status, fromList: !isUpdate && !!target, warning: warn };
  } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- feed + pending list

function tvFeed_(limit) {
  const rows = tvRows_(tvSheet_());
  const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
  const key = d => Utilities.formatDate(d, tz, 'yyyyMMdd');
  const today = key(new Date());
  const done = rows.filter(tvIsDone_);
  const item = r => Object.assign(tvBrief_(r), {
    model: tvS_(r.v[TVC.Model]), size: tvS_(r.v[TVC.Size]), voc: tvS_(r.v[TVC.VOC]), result: tvS_(r.v[TVC['WH QC Validation Result']]),
    check: tvS_(r.v[TVC['SN / MN Check']]), photos: portalPhotoIdsFromCell_(r.v[TVC.Photos]).length });
  const time = r => r.v[0] instanceof Date ? r.v[0].getTime() : 0;
  const sorted = done.slice().sort((a, b) => time(b) - time(a) || b.row - a.row);
  return { ok: true,
    today: done.filter(r => r.v[0] instanceof Date && key(r.v[0]) === today).length,
    done: done.length, pending: rows.filter(r => r.v[TVC.Status] === 'Pending').length,
    items: sorted.slice(0, limit).map(item), open: sorted.filter(r => r.v[TVC.Status] === 'Open').map(item) };
}

function tvPending_() {
  return { ok: true, items: tvRows_(tvSheet_()).filter(r => r.v[TVC.Status] === 'Pending').map(r => ({
    no: tvS_(r.v[TVC['List S.No']]), unit: tvS_(r.v[TVC['TV Back SN']]), mn: tvS_(r.v[TVC['TV Back MN']]), size: tvS_(r.v[TVC.Size]), voc: tvS_(r.v[TVC.VOC]) })) };
}

// ---------------------------------------------------------------- import from the WH report (.xlsx on Drive)

/** Reads one sheet of an .xlsx blob into rows of { row, A, B, ... }. */
function tvReadXlsx_(blob, sheetName) {
  const files = {};
  Utilities.unzip(blob.setContentType('application/zip')).forEach(b => {
    const n = b.getName().replace(/^\//, '');
    if (/^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|worksheets\/[^\/]+\.xml)$/.test(n)) files[n] = b;
  });
  const text = n => files[n] ? files[n].getDataAsString('UTF-8') : '';
  const un = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#(x?)([0-9a-fA-F]+);/g, (m, x, n) => String.fromCodePoint(parseInt(n, x ? 16 : 10))).replace(/&amp;/g, '&');
  const attr = (s, a) => { const m = s.match(new RegExp('(?:^|\\s)' + a + '="([^"]*)"')); return m ? un(m[1]) : ''; };
  const runs = s => (s.replace(/<rPh[\s\S]*?<\/rPh>/g, '').match(/<t(?:\s[^>]*)?>[\s\S]*?<\/t>/g) || []).map(t => un(t.replace(/<[^>]*>/g, ''))).join('');
  const tag = (text('xl/workbook.xml').match(/<sheet\s[^>]*>/g) || []).find(t => attr(t, 'name') === sheetName);
  if (!tag) throw new Error('Sheet "' + sheetName + '" was not found in the WH report.');
  const rel = (text('xl/_rels/workbook.xml.rels').match(/<Relationship\s[^>]*>/g) || []).find(t => attr(t, 'Id') === attr(tag, 'r:id'));
  const target = attr(rel || '', 'Target').replace(/^\/?(xl\/)?/, '');
  const shared = (text('xl/sharedStrings.xml').match(/<si>[\s\S]*?<\/si>|<si\/>/g) || []).map(runs);
  const out = [];
  const rowRe = /<row\s([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  let m;
  const xml = text('xl/' + target);
  while ((m = rowRe.exec(xml))) {
    const o = { row: Number(attr(m[1], 'r')) };
    const cellRe = /<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let c;
    while ((c = cellRe.exec(m[2] || ''))) {
      const t = attr(c[1], 't'), val = ((c[2] || '').match(/<v[^>]*>([\s\S]*?)<\/v>/) || [])[1];
      const x = t === 's' ? shared[Number(val)] : t === 'inlineStr' ? runs(c[2] || '') : val == null ? '' : un(val);
      o[attr(c[1], 'r').replace(/\d+/g, '')] = tvS_(x);
    }
    out.push(o);
  }
  return out;
}

/** Adds TVs that are new in the WH report. Rows already in TV_QC are never overwritten. */
function tvSync_() {
  const src = tvReadXlsx_(DriveApp.getFileById(TVQ.SOURCE_ID).getBlob(), TVQ.SOURCE_SHEET)
    .filter(o => o.row >= TVQ.FIRST_ROW && tvTokens_(o.D).length);
  const sh = tvSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const rows = tvRows_(sh);
    const have = {}, seen = {}, bySn = {};
    rows.forEach(r => {
      const l = tvU_(r.v[TVC['List SN']]);
      if (l) have[l] = (have[l] || 0) + 1;
      tvTokens_(r.v[TVC['TV Back SN']]).forEach(s => { (bySn[s] = bySn[s] || []).push(r); });
    });
    const clean = x => x === '-' ? '' : x;
    const num = x => /^\d+\.0+$/.test(x) ? x.replace(/\.0+$/, '') : x;
    const add = [];
    let linked = 0;
    src.forEach(o => {
      const key = tvU_(o.D);
      seen[key] = (seen[key] || 0) + 1;
      if (seen[key] <= (have[key] || 0)) return;   // already imported
      const same = tvTokens_(o.D).reduce((a, s) => a.concat(bySn[s] || []), []);
      const free = same.find(r => tvIsDone_(r) && !tvS_(r.v[TVC['List SN']]));
      if (free) {                                  // checked before it was put in the list: link the two
        free.v[TVC['List SN']] = key;
        sh.getRange(free.row, TVC['List S.No'] + 1, 1, 2).setValues([[num(o.A || ''), key]]);
        const voc = tvS_(free.v[TVC.VOC]);
        if ((!voc || voc === 'Not available') && clean(o.I || '')) sh.getRange(free.row, TVC.VOC + 1).setValue(tvSafe_(o.I));
        linked++;
        return;
      }
      const v = new Array(TVQ.HEAD.length).fill('');
      const put = (h, x) => { v[TVC[h]] = tvSafe_(x || ''); };
      put('Size', num(clean(o.C || '')) || TVQ.SIZE_BY_MN[(o.E || '').slice(0, 4)] || '');
      put('TV Back SN', key); put('TV Back MN', clean(o.E || '')); put('VOC', clean(o.I || ''));
      put('List S.No', num(o.A || '')); put('List SN', key);
      put('Status', tvTokens_(o.D).every(s => (bySn[s] || []).length) ? 'Duplicate' : 'Pending');
      add.push(v);
      tvTokens_(o.D).forEach(s => { (bySn[s] = bySn[s] || []).push({ row: 0, v: v }); });
    });
    if (add.length) {
      const at = sh.getLastRow() + 1, n = TVQ.HEAD.length;
      const need = at + add.length - 1 - sh.getMaxRows();
      if (need > 0) {
        const from = sh.getMaxRows();
        sh.insertRowsAfter(from, need + 200);
        sh.getRange(from + 1, 2, need + 200, n - 1).setNumberFormat('@');
      }
      sh.getRange(at, 1, add.length, n).setValues(add);
      SpreadsheetApp.flush();
    }
    return { ok: true, added: add.length, linked: linked, duplicates: add.filter(v => v[TVC.Status] === 'Duplicate').length, inList: src.length };
  } finally { lock.releaseLock(); }
}
