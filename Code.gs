// Patient Home Care BD - Backend (Google Apps Script)
// 1) Run setup() once.  2) Deploy > Manage deployments > pencil > New version > Deploy (Execute as: Me, Access: Anyone).
const TABLES = ['employees', 'clients', 'income', 'expenses', 'salaries', 'settings', 'users', 'invoices', 'advances'];
const TTL = 21600;              // login session length (seconds, max allowed by CacheService = 6 hours)
const FOLDER = 'PHC_BD_Files';

function setup() {
  TABLES.forEach(sh);
  const { s, h } = usersSheet_();
  if (s.getLastRow() < 2) {
    const pw = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    s.appendRow(['u1']);
    setCred_(s, h, 2, 'admin', pw, true);
    Logger.log('TEMPORARY ADMIN PASSWORD: ' + pw + '   (log in as "admin", then change it in Company Settings)');
  }
  migrate_();
  getFolder_();
}

// Run this from the editor if you ever forget the admin password (edit NEW_PASSWORD first, then delete it again).
function resetAdminPassword() {
  const NEW_PASSWORD = '';
  if (NEW_PASSWORD.length < 8) throw 'Type a new password (min 8 characters) into NEW_PASSWORD inside this function, then run it.';
  const { s, h, v } = userRows_();
  const i = v.findIndex(r => String(r[h.indexOf('user')]) === 'admin');
  if (i < 0) throw 'admin user not found';
  setCred_(s, h, i + 2, 'admin', NEW_PASSWORD, false);
}

function doGet() { return ContentService.createTextOutput('PHC BD API OK'); }

function doPost(e) {
  let out;
  try {
    if (e.postData.contents.length > 15000000) throw 'Request too large';
    out = api(JSON.parse(e.postData.contents));
  } catch (x) { out = { error: String(x && x.message || x) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sh(n) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(n) || ss.insertSheet(n);
}

function rows(n) {
  const v = sh(n).getDataRange().getValues();
  if (v.length < 2) return [];
  const h = v[0];
  return v.slice(1).map(r => { const o = {}; h.forEach((k, i) => o[k] = String(r[i])); return o; });
}

// ---------- users & security (passwords are stored only as salted SHA-256 hashes) ----------
function usersSheet_() {
  const s = sh('users'), need = ['id', 'user', 'pass', 'salt', 'hash', 'weak'];
  const h = s.getLastColumn() ? s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0] : [];
  need.forEach(k => { if (h.indexOf(k) < 0) { h.push(k); s.getRange(1, h.length).setValue(k); } });
  return { s, h };
}
function userRows_() {
  const { s, h } = usersSheet_(), n = s.getLastRow() - 1;
  return { s, h, v: n > 0 ? s.getRange(2, 1, n, h.length).getValues() : [] };
}
function hex_(salt, pw) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function setCred_(s, h, rowNo, user, pw, weak) {
  const salt = Utilities.getUuid(), c = k => h.indexOf(k) + 1;
  s.getRange(rowNo, 1, 1, h.length).setNumberFormat('@');
  s.getRange(rowNo, c('user')).setValue(user);
  s.getRange(rowNo, c('salt')).setValue(salt);
  s.getRange(rowNo, c('hash')).setValue(hex_(salt, pw));
  s.getRange(rowNo, c('pass')).setValue('');
  s.getRange(rowNo, c('weak')).setValue(weak ? '1' : '');
}
function toObj_(h, r) { const o = {}; h.forEach((k, i) => o[k] = String(r[i])); return o; }
function migrate_() {            // converts old plain-text passwords to hashes; existing accounts keep working
  const { s, h, v } = userRows_();
  v.forEach((r, i) => { const o = toObj_(h, r); if (o.pass && !o.hash) setCred_(s, h, i + 2, o.user, o.pass, o.pass === 'admin123'); });
}
function login_(r) {
  const user = String(r.user || ''), pw = String(r.pass || ''), cache = CacheService.getScriptCache(), fk = 'f_' + user.toLowerCase();
  if (Number(cache.get(fk) || 0) >= 5) throw 'Too many failed attempts. Please wait 15 minutes.';
  migrate_();
  const { h, v } = userRows_();
  const o = v.map(x => toObj_(h, x)).find(x => x.user === user);
  if (!o || !o.hash || hex_(o.salt, pw) !== o.hash) {
    cache.put(fk, String(Number(cache.get(fk) || 0) + 1), 900);
    throw 'Invalid user ID or password';
  }
  cache.remove(fk);
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('t_' + token, user, TTL);
  return { token, weak: o.weak === '1' };
}
function who_(r) {
  const u = r.token ? CacheService.getScriptCache().get('t_' + r.token) : null;
  if (!u) throw 'Invalid session. Please log in again.';
  return u;
}
function account_(r) {
  const me = who_(r), nu = String(r.newUser || '').trim(), np = String(r.newPass || '');
  if (!/^[A-Za-z0-9_.@-]{3,40}$/.test(nu)) throw 'User ID: 3-40 letters, numbers or . _ @ -';
  if (np.length < 8 || np.length > 100) throw 'Password must be at least 8 characters';
  const { s, h, v } = userRows_(), all = v.map(x => toObj_(h, x)), i = all.findIndex(x => x.user === me);
  if (i < 0 || hex_(all[i].salt, String(r.cur || '')) !== all[i].hash) throw 'Current password is incorrect';
  if (nu !== me && all.some(x => x.user === nu)) throw 'That User ID already exists';
  setCred_(s, h, i + 2, nu, np, false);
  CacheService.getScriptCache().put('t_' + r.token, nu, TTL);
  return { ok: true };
}

// ---------- API ----------
function api(r) {
  if (r.action === 'login') return login_(r);
  who_(r);
  switch (r.action) {
    case 'account': return account_(r);
    case 'all': { const d = {}; TABLES.filter(t => t !== 'users').forEach(t => d[t] = rows(t)); return d; }
    case 'save': return { row: save(r.sheet, r.row) };
    case 'del': del(r.sheet, r.id); return { ok: true };
    case 'upload': return upload_(r);
    case 'file': return file_(r);
  }
  throw 'Unknown action';
}

function getFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
}
function upload_(r) {
  if (typeof r.data !== 'string' || r.data.length > 14000000) throw 'File too large (max ~10 MB)';
  const name = String(r.name || 'file').replace(/[^\w.\- ]/g, '_').slice(0, 100);
  const file = getFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(r.data), String(r.mime || 'application/octet-stream'), name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { id: file.getId(), name: name };
}
function file_(r) {
  if (!/^[-\w]{10,100}$/.test(String(r.id))) throw 'Invalid file';
  const f = DriveApp.getFileById(r.id), fid = getFolder_().getId(), ps = f.getParents();
  let ok = false;
  while (ps.hasNext()) if (ps.next().getId() === fid) ok = true;
  if (!ok) throw 'File not allowed';
  const b = f.getBlob();
  return { name: f.getName(), mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
}

function clean_(row) {
  if (!row || typeof row !== 'object' || Array.isArray(row)) throw 'Invalid record';
  const o = {}, ks = Object.keys(row);
  if (ks.length > 80) throw 'Too many fields';
  ks.forEach(k => {
    if (!/^[A-Za-z0-9_]{1,40}$/.test(k)) throw 'Invalid field name: ' + k;
    const v = row[k] == null ? '' : String(row[k]);
    if (v.length > 49000) throw 'Value too long: ' + k;
    o[k] = v;
  });
  if (o.id && !/^[A-Za-z0-9_-]{1,40}$/.test(o.id)) throw 'Invalid id';
  return o;
}
function okTable_(name) { if (TABLES.indexOf(name) < 0 || name === 'users') throw 'Bad sheet'; }

function save(name, row) {
  okTable_(name);
  const s = sh(name);
  row = Object.assign({ id: Utilities.getUuid().slice(0, 8) }, clean_(row));
  if (!row.id) row.id = Utilities.getUuid().slice(0, 8);
  const h = s.getLastColumn() ? s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0] : [];
  Object.keys(row).forEach(k => { if (h.indexOf(k) < 0) { h.push(k); s.getRange(1, h.length).setValue(k); } });   // new columns only; nothing is removed
  const ic = h.indexOf('id');
  const ids = s.getLastRow() > 1 ? s.getRange(2, ic + 1, s.getLastRow() - 1, 1).getValues().flat().map(String) : [];
  const i = ids.indexOf(row.id), rowNo = i >= 0 ? i + 2 : s.getLastRow() + 1;
  const rng = s.getRange(rowNo, 1, 1, h.length);
  rng.setNumberFormat('@');
  rng.setValues([h.map(k => row[k] === undefined ? '' : row[k])]);
  return row;
}

function del(name, id) {
  okTable_(name);
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(String(id))) throw 'Invalid id';
  const s = sh(name);
  if (s.getLastRow() < 2) return;
  const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
  const ids = s.getRange(2, h.indexOf('id') + 1, s.getLastRow() - 1, 1).getValues().flat().map(String);
  const i = ids.indexOf(String(id));
  if (i >= 0) s.deleteRow(i + 2);
}
