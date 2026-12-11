/**
 * ภาษี Pet Care — write-off helper for VanBiz
 * Reads Jobs / Animals Lover / PetCareLog from the "Van BIz" sheet,
 * computes real driving distance from home with Google Maps,
 * stores trip tweaks, expenses (with receipts in Drive) and odometer readings.
 *
 * Deploy as a STANDALONE Apps Script project (script.google.com → New project)
 * so it doesn't clash with the existing VanBiz doGet.
 */

// Sheet ID, home address and PIN are NOT stored in code.
// They are set on first launch inside the app and kept in Script Properties.
const RECEIPT_FOLDER = 'VanBiz Tax Receipts';

const T_TRIPS = 'TaxTrips';
const T_EXP = 'TaxExpenses';
const T_ODO = 'TaxOdometer';
const T_KM = 'TaxDistanceCache';

const H_TRIPS = ['JobID', 'Data', 'Updated'];
const H_EXP = ['ID', 'Date', 'Category', 'Description', 'Amount', 'BusinessPct', 'ReceiptId', 'ReceiptUrl', 'ReceiptName', 'Created'];
const H_ODO = ['Year', 'StartKm', 'EndKm', 'Updated'];
const H_KM = ['AddressKey', 'Destination', 'OneWayKm', 'Status', 'ResolvedAddress', 'Updated'];

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('ภาษี Pet Care')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- config + PIN ---------- */
const SESSION_SEC = 6 * 60 * 60;
function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k) { return props_().getProperty(k); }
function home_() { return prop_('HOME') || ''; }
function sheetIdFrom_(s) {
  s = String(s || '').trim();
  const m = s.match(/\/d\/([a-zA-Z0-9-_]{20,})/);
  return m ? m[1] : s;
}
function hash_(pin) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, prop_('SALT') + '|' + String(pin));
  return Utilities.base64Encode(bytes);
}
function checkPin_(pin) {
  if (!/^\d{4,8}$/.test(String(pin || ''))) throw new Error('PIN ต้องเป็นตัวเลข 4–8 หลัก');
}
function newToken_() {
  const t = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + t, '1', SESSION_SEC);
  return t;
}
function auth_(token) {
  if (!token || !CacheService.getScriptCache().get('tok_' + token)) throw new Error('AUTH');
}

/** public: is the app set up yet? */
function appStatus() {
  return { configured: !!(prop_('PIN_HASH') && prop_('SHEET_ID')) };
}

/** public: first-run setup. Only works while no PIN exists. */
function setupApp(pin, sheet, home) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (prop_('PIN_HASH')) throw new Error('ตั้งค่าไปแล้ว — ใส่ PIN เพื่อเข้าใช้');
    checkPin_(pin);
    const id = sheetIdFrom_(sheet);
    SpreadsheetApp.openById(id).getName(); // throws if no access
    if (!String(home || '').trim()) throw new Error('ใส่ที่อยู่บ้าน (จุดเริ่มต้นทุกทริป)');
    props_().setProperty('SALT', Utilities.getUuid());
    props_().setProperties({ SHEET_ID: id, HOME: String(home).trim(), PIN_HASH: hash_(pin) });
    return newToken_();
  } finally { lock.releaseLock(); }
}

/** public: PIN login → session token (6 h). 5 wrong tries = locked 10 min. */
function login(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 5) throw new Error('ใส่ PIN ผิดหลายครั้ง ลองใหม่อีก 10 นาที');
  if (!prop_('PIN_HASH') || hash_(pin) !== prop_('PIN_HASH')) {
    cache.put('fails', String(fails + 1), 600);
    throw new Error('PIN ไม่ถูกต้อง' + (fails + 1 >= 5 ? ' — ล็อก 10 นาที' : ' (เหลือ ' + (4 - fails) + ' ครั้ง)'));
  }
  cache.remove('fails');
  return newToken_();
}

function logout(token) { CacheService.getScriptCache().remove('tok_' + token); return true; }

function getSettings(token) {
  auth_(token);
  return { sheetId: prop_('SHEET_ID'), home: home_() };
}

function saveSettings(token, sheet, home, newPin) {
  auth_(token);
  const p = {};
  if (sheet) { const id = sheetIdFrom_(sheet); SpreadsheetApp.openById(id).getName(); p.SHEET_ID = id; }
  if (home && String(home).trim()) p.HOME = String(home).trim();
  if (newPin) { checkPin_(newPin); p.PIN_HASH = hash_(newPin); }
  props_().setProperties(p);
  return true;
}

/* ---------- helpers ---------- */
function ss_() {
  const id = prop_('SHEET_ID');
  if (!id) throw new Error('ยังไม่ได้ตั้งค่า Google Sheet');
  return SpreadsheetApp.openById(id);
}

function tz_() { return ss_().getSpreadsheetTimeZone() || 'America/Vancouver'; }

function sheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

function col_(headers, name) {
  const n = String(name).trim().toLowerCase();
  return headers.findIndex(h => String(h).trim().toLowerCase() === n);
}

function fmtDate_(v, tz) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); // M/D/YYYY
  if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  return '';
}

function addrKey_(a) { return String(a || '').trim().toLowerCase().replace(/\s+/g, ' '); }

function destination_(a) {
  const s = String(a || '').trim();
  if (/vancouver|burnaby|richmond|surrey|coquitlam|north van|west van|new westminster|\bbc\b|b\.c\./i.test(s)) return s + ', Canada';
  return s + ', Vancouver, BC, Canada';
}

/* ---------- read everything ---------- */
function getAll(token) {
  auth_(token);
  const ss = ss_();
  const tz = tz_();

  // Jobs
  const jSh = ss.getSheetByName('Jobs');
  const jv = jSh.getDataRange().getValues();
  const jh = jv.shift();
  const c = {
    id: col_(jh, 'JobID'), animal: col_(jh, 'AnimalID'), type: col_(jh, 'ServiceType'),
    sessions: col_(jh, 'Sessions'), from: col_(jh, 'Date From'), to: col_(jh, 'Date To'), note: col_(jh, 'Note')
  };
  const jobs = jv.filter(r => r[c.id] !== '').map(r => ({
    id: String(r[c.id]),
    animalId: String(r[c.animal]),
    type: String(r[c.type] || '').trim(),
    sessions: parseInt(r[c.sessions], 10) || 0,
    from: fmtDate_(r[c.from], tz),
    to: fmtDate_(r[c.to], tz),
    note: c.note >= 0 ? String(r[c.note] || '') : ''
  }));

  // Animals Lover
  const aSh = ss.getSheetByName('Animals Lover');
  const av = aSh.getDataRange().getValues();
  const ah = av.shift();
  const ac = {
    id: 0, name: col_(ah, 'Animal Name'), cat: col_(ah, 'Category'), owner: col_(ah, 'Owner'),
    loc: col_(ah, 'Location'), room: col_(ah, 'Room number')
  };
  const animals = {};
  av.forEach(r => {
    if (r[ac.id] === '') return;
    animals[String(r[ac.id])] = {
      name: String(r[ac.name] || ''), category: String(r[ac.cat] || ''), owner: String(r[ac.owner] || ''),
      location: String(r[ac.loc] || '').trim(), room: ac.room >= 0 ? String(r[ac.room] || '') : ''
    };
  });

  // PetCareLog address fallback
  const pclAddr = {};
  const pSh = ss.getSheetByName('PetCareLog');
  if (pSh) {
    const pv = pSh.getDataRange().getValues();
    const ph = pv.shift();
    const pa = col_(ph, 'AnimalID'), pd = col_(ph, 'Address / unit');
    if (pa >= 0 && pd >= 0) pv.forEach(r => {
      const a = String(r[pd] || '').trim();
      if (a && /[a-z]/i.test(a) && /\d/.test(a) && a.length >= 8) pclAddr[String(r[pa])] = a.split(/\.\s|\n/)[0];
    });
  }

  // Overrides
  const overrides = {};
  rows_(sheet_(T_TRIPS, H_TRIPS)).forEach(r => {
    try { overrides[String(r[0])] = JSON.parse(r[1] || '{}'); } catch (e) {}
  });

  // Distance cache
  const km = {};
  rows_(sheet_(T_KM, H_KM)).forEach(r => {
    km[String(r[0])] = { km: r[2] === '' ? null : Number(r[2]), status: String(r[3]), resolved: String(r[4] || '') };
  });

  // Expenses
  const expenses = rows_(sheet_(T_EXP, H_EXP)).filter(r => r[0] !== '').map(r => ({
    id: String(r[0]), date: fmtDate_(r[1], tz), category: String(r[2]), description: String(r[3] || ''),
    amount: Number(r[4]) || 0, pct: r[5] === '' ? 100 : Number(r[5]),
    receiptId: String(r[6] || ''), receiptUrl: String(r[7] || ''), receiptName: String(r[8] || '')
  }));

  // Odometer
  const odometer = {};
  rows_(sheet_(T_ODO, H_ODO)).forEach(r => {
    if (r[0] !== '') odometer[String(r[0])] = { start: r[1] === '' ? null : Number(r[1]), end: r[2] === '' ? null : Number(r[2]) };
  });

  return { home: home_(), today: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), jobs, animals, pclAddr, overrides, km, expenses, odometer };
}

/* ---------- distances ---------- */
/** addresses: array of raw address strings. Returns {key: {km,status,resolved}} for those processed. */
function computeDistances(token, addresses, force) {
  auth_(token);
  const sh = sheet_(T_KM, H_KM);
  const existing = {};
  rows_(sh).forEach((r, i) => { existing[String(r[0])] = i + 2; });
  const out = {};
  const t0 = Date.now();
  for (const raw of (addresses || [])) {
    if (Date.now() - t0 > 22000) break; // stay well under the 30 s client limit
    const key = addrKey_(raw);
    if (!key || (existing[key] && !force)) continue;
    const dest = destination_(raw);
    let km = '', status = 'ERROR', resolved = '';
    try {
      const res = Maps.newDirectionFinder().setOrigin(home_()).setDestination(dest)
        .setMode(Maps.DirectionFinder.Mode.DRIVING).setRegion('ca').getDirections();
      status = res.status || 'ERROR';
      if (status === 'OK' && res.routes && res.routes.length) {
        const leg = res.routes[0].legs[0];
        km = Math.round(leg.distance.value / 100) / 10; // one way, 0.1 km
        resolved = leg.end_address || '';
      }
    } catch (e) { status = 'ERROR: ' + e.message; }
    const row = [key, dest, km, status, resolved, new Date()];
    if (existing[key]) sh.getRange(existing[key], 1, 1, row.length).setValues([row]);
    else { sh.appendRow(row); existing[key] = sh.getLastRow(); }
    out[key] = { km: km === '' ? null : km, status, resolved };
  }
  return out;
}

/* ---------- writes ---------- */
function saveOverride(token, jobId, data) {
  auth_(token);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_(T_TRIPS, H_TRIPS);
    const rs = rows_(sh);
    const i = rs.findIndex(r => String(r[0]) === String(jobId));
    const row = [String(jobId), JSON.stringify(data || {}), new Date()];
    if (i >= 0) sh.getRange(i + 2, 1, 1, 3).setValues([row]); else sh.appendRow(row);
    return true;
  } finally { lock.releaseLock(); }
}

function setAnimalAddress(token, animalId, address) {
  auth_(token);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = ss_().getSheetByName('Animals Lover');
    const v = sh.getDataRange().getValues();
    const lc = col_(v[0], 'Location');
    if (lc < 0) throw new Error('ไม่เจอคอลัมน์ Location ในแท็บ Animals Lover');
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) === String(animalId)) {
        sh.getRange(i + 1, lc + 1).setValue(String(address || '').trim());
        return true;
      }
    }
    throw new Error('ไม่เจอสัตว์ ID ' + animalId);
  } finally { lock.releaseLock(); }
}

function saveExpense(token, e) {
  auth_(token);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_(T_EXP, H_EXP);
    const id = e.id || Utilities.getUuid().slice(0, 8);
    const row = [id, e.date, e.category, e.description || '', Number(e.amount) || 0,
      e.pct === '' || e.pct == null ? 100 : Number(e.pct),
      e.receiptId || '', e.receiptUrl || '', e.receiptName || '', new Date()];
    const rs = rows_(sh);
    const i = rs.findIndex(r => String(r[0]) === id);
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    sh.getRange(2, 2, Math.max(1, sh.getLastRow() - 1), 1).setNumberFormat('@'); // keep dates as text yyyy-MM-dd
    return id;
  } finally { lock.releaseLock(); }
}

function deleteExpense(token, id) {
  auth_(token);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_(T_EXP, H_EXP);
    const rs = rows_(sh);
    const i = rs.findIndex(r => String(r[0]) === String(id));
    if (i < 0) return false;
    const rid = String(rs[i][6] || '');
    sh.deleteRow(i + 2);
    if (rid) { try { DriveApp.getFileById(rid).setTrashed(true); } catch (err) {} }
    return true;
  } finally { lock.releaseLock(); }
}

function saveOdometer(token, year, start, end) {
  auth_(token);
  const sh = sheet_(T_ODO, H_ODO);
  const rs = rows_(sh);
  const i = rs.findIndex(r => String(r[0]) === String(year));
  const row = [String(year), start === '' || start == null ? '' : Number(start), end === '' || end == null ? '' : Number(end), new Date()];
  if (i >= 0) sh.getRange(i + 2, 1, 1, 4).setValues([row]); else sh.appendRow(row);
  return true;
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('RECEIPT_FOLDER_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const it = DriveApp.getFoldersByName(RECEIPT_FOLDER);
  const f = it.hasNext() ? it.next() : DriveApp.createFolder(RECEIPT_FOLDER);
  props.setProperty('RECEIPT_FOLDER_ID', f.getId());
  return f;
}

/** dataUrl: "data:<mime>;base64,<...>" */
function uploadReceipt(token, dataUrl, filename) {
  auth_(token);
  const m = String(dataUrl).match(/^data:([^;]+);base64,(.+)$/);
  if (!m) throw new Error('ไฟล์ไม่ถูกต้อง');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], filename || ('receipt-' + Date.now()));
  const file = folder_().createFile(blob);
  return { id: file.getId(), url: file.getUrl(), name: file.getName() };
}
