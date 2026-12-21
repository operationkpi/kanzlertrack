// =====================================================================
// KanzlerTrack server (standalone Apps Script project, separate from StokPas).
// Reads the "StokPas Database" spreadsheet by its ID.
//
// Setup:
//  1. script.google.com > New project, name it "KanzlerTrack", paste this file as Code.gs.
//  2. Project Settings (gear) > Script properties > Add: OAUTH_CLIENT_ID = the same Google sign-in
//     client ID that StokPas uses (it is in index.html as CLIENT_ID).
//  3. Choose testSetup, click Run, allow access, read the log.
//  4. Deploy > New deployment > Web app: Execute as Me, Who has access Anyone. Copy the /exec URL
//     and put it in index.html as API_URL.
//
// Access: every request must carry a fresh Google sign-in for OAUTH_CLIENT_ID, from an email in
// column A of the "Users" tab (the same list as StokPas). The script owner is always allowed.
//
// KanzlerTrack tab (row 1 = headers, one product per row):
//   A Kode | B Nama Barang | C Nickname | D Warna | E Photo URL | F StokPas (PCS, formula)
//   G Adjustment (PCS, typed by hand) | H Catatan Adjustment | I Stok Final (PCS) = F + G
//   J PCS/BOX | K PCS/CTN | L CTN | M BOX | N PCS
// KanzlerOpname tab is created on the first save. Opname rows are a record only:
// they never change StokPas or the KanzlerTrack adjustment.
// =====================================================================
const SHEET_ID = '1e9xEmbNw3VpPP_LRW5bGVLf58-KEi6ciINKI6N8_Mpc';
let SS_ = null;
function ss_() { return SS_ || (SS_ = SpreadsheetApp.openById(SHEET_ID)); }

var REQ_EMAIL = '';
function me_() { return REQ_EMAIL || Session.getEffectiveUser().getEmail() || ''; }

function doGet() {
  return HtmlService.createHtmlOutput('<p style="font:16px sans-serif;padding:20px">KanzlerTrack server. Open the KanzlerTrack page.</p>')
    .setTitle('KanzlerTrack');
}

const KZ_TAB = 'KanzlerTrack';
const KZ_OP_TAB = 'KanzlerOpname';
const KZ_OP_HEAD = ['Timestamp', 'Email', 'Session', 'Kode', 'Nickname', 'Stok Sistem (PCS)',
  'Fisik CTN', 'Fisik BOX', 'Fisik PCS', 'Fisik Total (PCS)', 'Selisih (PCS)', 'Catatan'];

function kzNum_(v) {
  if (typeof v === 'number') return v;
  const n = Number(String(v || '').replace(/\s/g, '').replace(',', '.'));
  return isFinite(n) ? n : 0;
}

function kzProducts_() {
  const sh = ss_().getSheetByName(KZ_TAB);
  if (!sh) throw new Error('The ' + KZ_TAB + ' tab is missing.');
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 14).getValues().filter(r => String(r[0]).trim()).map(r => ({
    code: String(r[0]).trim(),
    name: String(r[1]),
    nick: String(r[2] || r[1]),
    color: String(r[3] || ''),
    photo: String(r[4] || ''),
    base: kzNum_(r[5]),
    adj: kzNum_(r[6]),
    adjNote: String(r[7] || ''),
    stock: kzNum_(r[8]),
    perBox: kzNum_(r[9]) || 12,
    perCtn: kzNum_(r[10]) || 120
  }));
}

function kzOpSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(KZ_OP_TAB);
  if (!sh) {
    sh = ss.insertSheet(KZ_OP_TAB);
    sh.getRange(1, 1, 1, KZ_OP_HEAD.length).setValues([KZ_OP_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function kzOpRows_(limit) {
  const sh = ss_().getSheetByName(KZ_OP_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = sh.getLastRow() - 1, take = Math.min(n, limit || 600);
  const tz = ss_().getSpreadsheetTimeZone();
  return sh.getRange(sh.getLastRow() - take + 1, 1, take, KZ_OP_HEAD.length).getValues().map(r => ({
    ts: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, "yyyy-MM-dd'T'HH:mm:ss") : String(r[0]),
    email: String(r[1]), session: String(r[2]), code: String(r[3]), nick: String(r[4]),
    sys: kzNum_(r[5]), ctn: kzNum_(r[6]), box: kzNum_(r[7]), pcs: kzNum_(r[8]),
    phys: kzNum_(r[9]), diff: kzNum_(r[10]), note: String(r[11] || '')
  })).reverse();   // newest first
}

// Everything the KanzlerTrack page needs in one call.
function getKanzler() {
  SpreadsheetApp.flush();
  const tz = ss_().getSpreadsheetTimeZone();
  return {
    email: me_(),
    now: Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss"),
    products: kzProducts_(),
    opnames: kzOpRows_(600)
  };
}

// lines: [{code, ctn, box, pcs}], note: text for the whole session (optional per line note too).
function saveOpname(lines, note) {
  if (!Array.isArray(lines) || !lines.length) throw new Error('Nothing to save.');
  if (lines.length > 50) throw new Error('Too many lines.');
  const byCode = {};
  kzProducts_().forEach(p => { byCode[p.code] = p; });
  const now = new Date(), email = me_();
  const session = Utilities.formatDate(now, ss_().getSpreadsheetTimeZone(), 'yyyyMMdd-HHmmss');
  const rows = lines.map(l => {
    const p = byCode[String(l.code || '').trim()];
    if (!p) throw new Error('Unknown product ' + l.code + '.');
    const ctn = Math.max(0, Math.floor(kzNum_(l.ctn))), box = Math.max(0, Math.floor(kzNum_(l.box))),
      pcs = Math.max(0, Math.floor(kzNum_(l.pcs)));
    const phys = ctn * p.perCtn + box * p.perBox + pcs;
    const txt = String(l.note || note || '').slice(0, 300);
    return [now, email, session, p.code, p.nick, p.stock, ctn, box, pcs, phys, phys - p.stock, txt];
  });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = kzOpSheet_();
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, KZ_OP_HEAD.length).setValues(rows);
  } finally { lock.releaseLock(); }
  return { saved: rows.length, session: session };
}


const API_FNS = { getKanzler: getKanzler, saveOpname: saveOpname };

function doPost(e) {
  let body;
  try { body = JSON.parse(e && e.postData ? e.postData.contents : '{}'); }
  catch (err) { return json_({ ok: false, error: 'Bad request.' }); }
  let email;
  try { email = verifyToken_(String(body.token || '')); }
  catch (err) { return json_({ ok: false, auth: true, error: err.message }); }
  if (!isAllowed_(email)) return json_({ ok: false, auth: true, denied: true,
    error: email + ' is not allowed to use KanzlerTrack. Ask the admin to add it to the Users tab.' });
  const fn = API_FNS[String(body.fn || '')];
  if (!fn) return json_({ ok: false, error: 'Unknown action.' });
  REQ_EMAIL = email;
  try { return json_({ ok: true, result: fn.apply(null, Array.isArray(body.args) ? body.args : []) }); }
  catch (err) { return json_({ ok: false, error: err && err.message ? err.message : String(err) }); }
  finally { REQ_EMAIL = ''; }
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function verifyToken_(tok) {
  if (!tok || tok.length > 4096) throw new Error('Please sign in.');
  const clientId = PropertiesService.getScriptProperties().getProperty('OAUTH_CLIENT_ID');
  if (!clientId) throw new Error('The server is not set up: script property OAUTH_CLIENT_ID is missing.');
  const key = 'tok:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tok));
  const cache = CacheService.getScriptCache(), hit = cache.get(key);
  if (hit) return hit;
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(tok),
    { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Your sign-in has expired. Please sign in again.');
  const t = JSON.parse(res.getContentText()), now = Math.floor(Date.now() / 1000), exp = Number(t.exp) || 0;
  if (t.aud !== clientId) throw new Error('Sign-in was for a different app.');
  if (['accounts.google.com', 'https://accounts.google.com'].indexOf(t.iss) < 0) throw new Error('Bad sign-in.');
  if (String(t.email_verified) !== 'true' || !t.email) throw new Error('Your Google email is not verified.');
  if (exp <= now + 30) throw new Error('Your sign-in has expired. Please sign in again.');
  const email = String(t.email).toLowerCase();
  cache.put(key, email, Math.min(exp - now - 30, 3000));
  return email;
}
// Users tab: A Email (header in row 1). Cached for 5 minutes.
function isAllowed_(email) {
  email = String(email || '').toLowerCase();
  if (!email) return false;
  if (email === String(Session.getEffectiveUser().getEmail()).toLowerCase()) return true;
  const cache = CacheService.getScriptCache();
  let list = cache.get('users');
  if (list === null) {
    const sh = ss_().getSheetByName('Users');
    const n = sh ? sh.getLastRow() - 1 : 0;
    list = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim().toLowerCase()).filter(String).join('\n') : '';
    cache.put('users', list, 300);
  }
  return list.split('\n').indexOf(email) >= 0;
}

// Run once from the editor (choose testSetup, click Run, allow access) and read the log.
function testSetup() {
  const out = [];
  const cid = PropertiesService.getScriptProperties().getProperty('OAUTH_CLIENT_ID');
  out.push('OAUTH_CLIENT_ID: ' + (cid ? 'OK (' + cid.slice(0, 12) + '...)' : 'MISSING'));
  try { out.push('Spreadsheet: ' + ss_().getName()); } catch (e) { out.push('Spreadsheet: FAILED ' + e.message); }
  try { out.push('KanzlerTrack products: ' + kzProducts_().length); } catch (e) { out.push('KanzlerTrack: ' + e.message); }
  try {
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=test', { muteHttpExceptions: true });
    out.push('Google sign-in check: OK (HTTP ' + r.getResponseCode() + ')');
  } catch (e) { out.push('Google sign-in check: FAILED ' + e.message); }
  const u = ss_().getSheetByName('Users');
  out.push('Users tab: ' + (u ? Math.max(u.getLastRow() - 1, 0) + ' email(s)' : 'MISSING (only the owner can sign in)'));
  out.push('Owner: ' + Session.getEffectiveUser().getEmail());
  Logger.log(out.join('\n'));
  return out.join('\n');
}
