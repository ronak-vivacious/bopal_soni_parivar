/**
 * શ્રી બોપલ સોની સમાજ – Registration backend (Google Apps Script, container-bound to the Sheet)
 * Sheet "Registrations": one family = one row, plain columns, grows automatically.
 * Sheet "_SubmissionKeys": idempotency keys only (no personal data except main name).
 */
const SHEET_NAME = 'Registrations';
const KEY_SHEET = '_SubmissionKeys';
const MAX_MEMBERS = 50;
const TZ = 'Asia/Kolkata';
const BASE = ['Registration ID', 'Registration Date & Time', 'Main Family Member Name',
  'Main Family Member Mobile', 'Family Address'];
const OTHER = 'અન્ય';
const RELS = ['પતિ', 'પત્ની', 'પુત્ર', 'પુત્રી', 'પિતા', 'માતા', 'ભાઈ', 'બહેન', 'દાદા', 'દાદી',
  'કાકા', 'કાકી', 'મામા', 'મામી', OTHER];
const MSG = {
  mainName: 'કૃપા કરીને પરિવારના મુખ્ય સભ્યનું નામ દાખલ કરો.',
  mobile: 'કૃપા કરીને યોગ્ય 10 અંકનો મોબાઇલ નંબર દાખલ કરો.',
  address: 'કૃપા કરીને પરિવારનું સંપૂર્ણ સરનામું દાખલ કરો.',
  name: 'કૃપા કરીને સભ્યનું નામ દાખલ કરો.',
  rel: 'કૃપા કરીને સંબંધ પસંદ કરો.',
  relOther: 'કૃપા કરીને સંબંધની વિગતો લખો.',
  dup: 'આ મોબાઇલ નંબર પહેલેથી જ નોંધાયેલ છે.',
  dupSame: 'આ મોબાઇલ નંબર આ જ નોંધણીમાં એક કરતાં વધુ વાર લખાયેલ છે.',
  fix: 'કૃપા કરીને ફોર્મમાં દર્શાવેલ ભૂલો સુધારો.',
  tooMany: 'સભ્યોની સંખ્યા મર્યાદા કરતાં વધુ છે.',
  bad: 'અમાન્ય વિનંતી.',
  busy: 'સર્વર વ્યસ્ત છે. કૃપા કરીને થોડીવાર પછી ફરી પ્રયાસ કરો.',
  server: 'સર્વર પર સમસ્યા આવી છે. કૃપા કરીને ફરી પ્રયાસ કરો.'
};

/** Run once from the editor to authorize and create the sheets. */
function setup() { getSheet_(); keySheet_(); }

/** Status only – never exposes data. */
function doGet() { return out_({ ok: true, service: 'Shri Bopal Soni Samaj registration API' }); }

function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) {
    return out_({ ok: false, code: 'BAD_REQUEST', message: MSG.bad });
  }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (err) {
    return out_({ ok: false, code: 'BUSY', message: MSG.busy });
  }
  try {
    return out_(register_(data));
  } catch (err) {
    console.error(err);
    return out_({ ok: false, code: 'SERVER', message: MSG.server });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- helpers ----------
function norm_(v) {
  let s = String(v == null ? '' : v).replace(/[\s\-().]/g, '');
  if (/^\+91/.test(s)) s = s.slice(3);
  else if (/^91\d{10}$/.test(s)) s = s.slice(2);
  else if (/^0\d{10}$/.test(s)) s = s.slice(1);
  return s;
}
const validMobile_ = n => /^[6-9]\d{9}$/.test(n);

function clean_(v, max, keepLines) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '');
  s = keepLines ? s.replace(/[ \t]+/g, ' ').replace(/\s*\n\s*/g, ', ') : s.replace(/\s+/g, ' ');
  return s.trim().slice(0, max);
}

/** Formula-injection guard: cells are also formatted as plain text. */
function safe_(s) { return /^[=+\-@\t\r]/.test(s) ? "'" + s : s; }

function validate_(d) {
  const errors = [];
  const main = {
    name: clean_(d.mainName, 100),
    mobile: norm_(d.mainMobile),
    address: clean_(d.address, 500, true)
  };
  if (!main.name) errors.push({ field: 'mainName', message: MSG.mainName });
  if (!validMobile_(main.mobile)) errors.push({ field: 'mainMobile', message: MSG.mobile });
  if (!main.address) errors.push({ field: 'address', message: MSG.address });

  const seen = {};
  if (validMobile_(main.mobile)) seen[main.mobile] = true;
  const members = [];
  const raw = Array.isArray(d.members) ? d.members : [];
  if (raw.length > MAX_MEMBERS * 2) return { errors: [{ field: '', message: MSG.tooMany }] };

  raw.forEach((m, pos) => {
    m = m || {};
    const idx = Number.isInteger(m.idx) && m.idx >= 0 && m.idx < 1000 ? m.idx : pos;
    const name = clean_(m.name, 100);
    const rel = RELS.indexOf(m.rel) >= 0 ? m.rel : '';
    const relOther = rel === OTHER ? clean_(m.relOther, 100) : '';
    const mobile = norm_(m.mobile);
    if (!name && !rel && !relOther && !mobile && !clean_(m.rel, 50)) return; // empty card
    const f = k => 'm' + idx + '.' + k;
    if (!name) errors.push({ field: f('name'), message: MSG.name });
    if (!rel) errors.push({ field: f('rel'), message: MSG.rel });
    else if (rel === OTHER && !relOther) errors.push({ field: f('relOther'), message: MSG.relOther });
    if (mobile) {
      if (!validMobile_(mobile)) errors.push({ field: f('mobile'), message: MSG.mobile });
      else if (seen[mobile]) errors.push({ field: f('mobile'), message: MSG.dupSame });
      else seen[mobile] = true;
    }
    members.push({ idx, name, rel: rel === OTHER ? OTHER + ' - ' + relOther : rel, mobile });
  });
  if (members.length > MAX_MEMBERS) errors.push({ field: '', message: MSG.tooMany });
  return { errors, main, members };
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    ensureColumns_(sh, 0);
    sh.setFrozenRows(1);
  }
  return sh;
}

function keySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(KEY_SHEET);
  if (!sh) {
    sh = ss.insertSheet(KEY_SHEET);
    sh.getRange(1, 1, 1, 4).setValues([['Key', 'Registration ID', 'Main Name', 'Member Count']]);
    sh.getRange(1, 1, sh.getMaxRows(), 4).setNumberFormat('@');
    sh.hideSheet();
  }
  return sh;
}

/** Adds missing headers only; never touches existing columns or data. */
function ensureColumns_(sh, n) {
  const need = BASE.length + n * 3;
  const lc = sh.getLastColumn();
  if (lc >= need) return;
  if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  const h = [];
  for (let c = lc; c < need; c++) {
    if (c < BASE.length) h.push(BASE[c]);
    else {
      const k = Math.floor((c - BASE.length) / 3) + 1;
      h.push('Other Member ' + k + ' ' + ['Name', 'Relationship', 'Mobile'][(c - BASE.length) % 3]);
    }
  }
  sh.getRange(1, lc + 1, sh.getMaxRows(), h.length).setNumberFormat('@');
  sh.getRange(1, lc + 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#F3E7C4');
}

function existingMobiles_(sh) {
  const set = {};
  const lr = sh.getLastRow(), lc = sh.getLastColumn();
  if (lr < 2) return set;
  const cols = [];
  sh.getRange(1, 1, 1, lc).getValues()[0].forEach((h, i) => { if (/Mobile$/.test(h)) cols.push(i); });
  sh.getRange(2, 1, lr - 1, lc).getValues().forEach(r => cols.forEach(i => {
    const n = norm_(r[i]);
    if (n) set[n] = true;
  }));
  return set;
}

// ---------- main logic (runs inside the lock) ----------
function register_(d) {
  const v = validate_(d || {});
  if (v.errors.length) return { ok: false, code: 'VALIDATION', message: MSG.fix, errors: v.errors };

  // Idempotency: a repeated submission returns the original result.
  const key = clean_(d.submissionId, 120);
  const ks = keySheet_();
  if (key && ks.getLastRow() > 1) {
    const rows = ks.getRange(2, 1, ks.getLastRow() - 1, 4).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (rows[i][0] === key) {
        return { ok: true, registrationId: rows[i][1], mainName: rows[i][2],
          memberCount: Number(rows[i][3]), repeated: true };
      }
    }
  }

  const sh = getSheet_();
  const existing = existingMobiles_(sh);
  const errs = [];
  if (existing[v.main.mobile]) errs.push({ field: 'mainMobile', message: MSG.dup });
  v.members.forEach(m => {
    if (m.mobile && existing[m.mobile]) errs.push({ field: 'm' + m.idx + '.mobile', message: MSG.dup });
  });
  if (errs.length) return { ok: false, code: 'DUPLICATE', message: MSG.fix, errors: errs };

  ensureColumns_(sh, v.members.length);
  const props = PropertiesService.getScriptProperties();
  const num = Math.max(Number(props.getProperty('regCounter') || 0), sh.getLastRow() - 1) + 1;
  const id = 'REG' + ('0000' + num).slice(-4);
  const row = [id, Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm:ss'),
    safe_(v.main.name), v.main.mobile, safe_(v.main.address)];
  v.members.forEach(m => row.push(safe_(m.name), safe_(m.rel), m.mobile));
  const lc = sh.getLastColumn();
  while (row.length < lc) row.push('');

  const target = sh.getRange(sh.getLastRow() + 1, 1, 1, lc);
  target.setNumberFormat('@').setValues([row]);
  props.setProperty('regCounter', String(num));
  if (key) ks.appendRow([key, id, safe_(v.main.name), v.members.length + 1]);
  SpreadsheetApp.flush();
  return { ok: true, registrationId: id, mainName: v.main.name, memberCount: v.members.length + 1 };
}

/** Optional: run from the editor to exercise validation/normalization without writing. */
function selfTest() {
  console.log(norm_('+91 98765-43210'), norm_('09876543210'), norm_('919876543210'));
  console.log(JSON.stringify(validate_({ mainName: ' ', mainMobile: '123', address: '', members: [{ idx: 0, rel: OTHER }] }).errors));
}
