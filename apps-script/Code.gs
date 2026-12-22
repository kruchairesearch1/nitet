/**
 * นิเทศดิจิทัล — ระบบกลาง (Google Apps Script) เวอร์ชัน 2
 * ผู้พัฒนาติดตั้งครั้งเดียว ใช้ได้ทุกโรงเรียน
 *
 * - แผ่นงาน "apps" ในไฟล์นี้ = ทะเบียนโรงเรียนที่สมัครใช้งาน
 * - เมื่อผู้พัฒนาอนุมัติ ระบบสร้าง Google Sheets ของโรงเรียนนั้นในโฟลเดอร์ของผู้พัฒนา
 *   แล้วแชร์ให้ผู้บริหารโรงเรียน (สิทธิ์ผู้มีสิทธิ์อ่าน) และส่งอีเมลแจ้ง
 * - ผู้ใช้ทุกคนเข้าสู่ระบบด้วย Gmail ระบบตรวจสิทธิ์ที่นี่ทุกครั้ง
 *
 * ติดตั้ง (รายละเอียดในคู่มือ):
 *   1) ใส่ CLIENT_ID และ APP_URL ด้านล่าง แล้วบันทึก
 *   2) เลือกฟังก์ชัน setup แล้วกด "เรียกใช้" 1 ครั้ง กดอนุญาตสิทธิ์
 *   3) ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป
 *      เรียกใช้ในฐานะ: ฉัน · ผู้มีสิทธิ์เข้าถึง: ทุกคน
 *   4) นำ URL ที่ลงท้าย /exec ไปใส่ใน config.json ช่อง "api"
 */

const CLIENT_ID = 'ใส่_OAuth_Client_ID_ที่นี่.apps.googleusercontent.com';
const APP_URL = 'https://ชื่อผู้ใช้.github.io/nitet/';

const VERSION = '2.0.0';
const COLS = ['teachers', 'plans', 'obs', 'plc', 'ev', 'idp', 'pre', 'refl', 'settings', 'sig', 'cert'];
const OWN = ['plans', 'obs', 'pre', 'refl', 'idp', 'ev', 'cert'];
const HEADER = ['id', 'แก้ไขล่าสุด', 'โดย', 'ข้อมูล (JSON)'];
const ROOT_NAME = 'นิเทศดิจิทัล - ข้อมูลโรงเรียน (ห้ามลบ)';
const MAX_IMG = 1500000;
const STATUS = { pending: 'รอพิจารณา', approved: 'อนุมัติแล้ว', rejected: 'ไม่อนุมัติ', suspended: 'ระงับการใช้งาน' };

/* ---------- ติดตั้ง (ผู้พัฒนา) ---------- */

function setup() {
  const reg = SpreadsheetApp.getActiveSpreadsheet();
  const p = PropertiesService.getScriptProperties();
  p.setProperty('REG_ID', reg.getId());
  const dev = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  p.setProperty('DEV', dev);
  sheet_(reg, 'apps');
  root_();
  const first = reg.getSheetByName('Sheet1') || reg.getSheetByName('แผ่นที่1') || reg.getSheetByName('ชีต1');
  if (first && reg.getSheets().length > 1 && first.getLastRow() === 0) reg.deleteSheet(first);
  Logger.log('ติดตั้งระบบกลางเรียบร้อย ผู้พัฒนา: ' + dev);
  if (CLIENT_ID.indexOf('ใส่_') === 0) Logger.log('คำเตือน: ยังไม่ได้ใส่ CLIENT_ID');
  if (APP_URL.indexOf('ชื่อผู้ใช้') >= 0) Logger.log('คำเตือน: ยังไม่ได้ใส่ APP_URL');
  try { MailApp.getRemainingDailyQuota(); } catch (e) {}
  return dev;
}

/* ---------- รับคำขอ ---------- */

function doGet() {
  return json_({ ok: true, app: 'นิเทศดิจิทัล (ระบบกลาง)', version: VERSION, message: 'ระบบพร้อมใช้งาน นำ URL นี้ไปใส่ใน config.json ช่อง api' });
}

function doPost(e) {
  let out;
  try {
    out = handle_(JSON.parse((e && e.postData && e.postData.contents) || '{}'));
  } catch (err) {
    out = { ok: false, error: err && err.auth ? 'auth' : String((err && err.message) || err) };
  }
  return json_(out);
}

function handle_(req) {
  const op = String(req.op || '');
  if (op === 'ping') return { ok: true, version: VERSION };
  if (op === 'info') {
    const a = app_(String(req.s || ''));
    return { ok: true, status: a ? a.status : 'none', name: a && a.status === 'approved' ? a.name : '' };
  }
  const email = auth_(req.token);
  const dev = email === prop_('DEV');
  if (op === 'me') return { ok: true, email: email, dev: dev, apps: apps_().filter(function (a) { return a.email === email; }).map(pubApp_) };
  if (op === 'apply') return locked_(function () { return { ok: true, app: pubApp_(apply_(email, req.data || {})) }; });
  if (op === 'apps') { if (!dev) throw new Error('บัญชีนี้ไม่ใช่ผู้พัฒนาระบบ'); return { ok: true, apps: apps_().map(pubApp_) }; }
  if (op === 'decide') { if (!dev) throw new Error('บัญชีนี้ไม่ใช่ผู้พัฒนาระบบ'); return locked_(function () { return { ok: true, app: pubApp_(decide_(req)) }; }); }
  if (op === 'load' || op === 'put') {
    const a = app_(String(req.s || ''));
    if (!a || a.status !== 'approved' || !a.ssId) throw new Error('โรงเรียนนี้ยังไม่ได้รับอนุมัติให้ใช้งาน');
    const ss = SpreadsheetApp.openById(a.ssId);
    const me = who_(ss, a, email);
    if (op === 'load') return { ok: true, version: VERSION, me: me, data: load_(ss, me) };
    if (me.role === 'none') throw new Error('บัญชี ' + email + ' ยังไม่ได้รับสิทธิ์ใช้งาน');
    return locked_(function () { return { ok: true, row: put_(ss, a, me, String(req.col || ''), String(req.id || ''), req.data || {}) }; });
  }
  throw new Error('ไม่รู้จักคำสั่ง');
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- ยืนยันตัวตนด้วย Gmail ---------- */

function auth_(token) {
  if (!token || typeof token !== 'string' || token.length > 4096) throw { auth: true };
  const cache = CacheService.getScriptCache();
  const key = 't' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  const hit = cache.get(key);
  if (hit) return hit;
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw { auth: true };
  const info = JSON.parse(res.getContentText());
  const exp = Number(info.exp) * 1000, iss = String(info.iss || '');
  if (info.aud !== CLIENT_ID || String(info.email_verified) !== 'true' || !(exp > Date.now()) ||
      (iss !== 'accounts.google.com' && iss !== 'https://accounts.google.com')) throw { auth: true };
  const email = String(info.email || '').toLowerCase();
  if (!email) throw { auth: true };
  cache.put(key, email, Math.max(1, Math.min(3500, Math.floor((exp - Date.now()) / 1000) - 30)));
  return email;
}

/* ---------- ทะเบียนโรงเรียน ---------- */

function reg_() { return SpreadsheetApp.openById(prop_('REG_ID')); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }

function apps_() { return read_(reg_(), 'apps').sort(function (a, b) { return (b.appliedAt || 0) - (a.appliedAt || 0); }); }

function app_(code) {
  if (!/^\d{10}$/.test(code)) return null;
  const cache = CacheService.getScriptCache(), hit = cache.get('app_' + code);
  if (hit) return hit === '-' ? null : JSON.parse(hit);
  const a = find_(reg_(), 'apps', code);
  cache.put('app_' + code, a ? JSON.stringify(a) : '-', 300);
  return a;
}

function saveApp_(a, by) {
  write_(reg_(), 'apps', a.code, a, by);
  CacheService.getScriptCache().remove('app_' + a.code);
}

function pubApp_(a) {
  const o = copy_(a);
  o.statusText = STATUS[a.status] || a.status;
  o.link = a.status === 'approved' ? APP_URL + '?s=' + a.code : '';
  o.sheetUrl = a.ssId ? 'https://docs.google.com/spreadsheets/d/' + a.ssId + '/edit' : '';
  delete o.folderId;
  return o;
}

function apply_(email, d) {
  const s = function (k, n) { return String(d[k] || '').trim().slice(0, n || 120); };
  const a = {
    code: s('code', 10), name: s('name').replace(/^โรงเรียน/, ''), esa: s('esa'), province: s('province', 60),
    director: s('director'), position: s('position') || 'ผู้อำนวยการโรงเรียน', phone: s('phone', 30),
    size: Math.max(0, Math.min(999, Number(d.size) || 0)), docUrl: s('docUrl', 500), email: email,
  };
  if (!/^\d{10}$/.test(a.code)) throw new Error('รหัสสถานศึกษาต้องเป็นตัวเลข 10 หลัก');
  if (!a.name || !a.director || !a.esa) throw new Error('กรอกชื่อโรงเรียน สังกัด และชื่อผู้บริหารให้ครบ');
  if (!/^https:\/\/(drive|docs)\.google\.com\//.test(a.docUrl)) throw new Error('แนบลิงก์หนังสือขอใช้งานจาก Google Drive');
  if (d.consent !== true) throw new Error('ต้องยอมรับข้อตกลงการใช้งานก่อนส่งคำขอ');
  const cur = find_(reg_(), 'apps', a.code);
  if (cur && cur.status === 'approved') throw new Error('โรงเรียนนี้ได้รับอนุมัติแล้ว ติดต่อผู้พัฒนาหากต้องการเปลี่ยนแปลง');
  if (cur && cur.status === 'suspended') throw new Error('โรงเรียนนี้ถูกระงับการใช้งาน ติดต่อผู้พัฒนา');
  if (cur && cur.email !== email && cur.status === 'pending') throw new Error('มีบัญชีอื่นสมัครรหัสโรงเรียนนี้แล้ว และอยู่ระหว่างพิจารณา');
  if (!cur && apps_().filter(function (x) { return x.email === email; }).length >= 3) throw new Error('บัญชีหนึ่งสมัครได้ไม่เกิน 3 โรงเรียน');
  a.status = 'pending'; a.reason = ''; a.appliedAt = Date.now(); a.decidedAt = 0;
  a.ssId = cur ? cur.ssId || '' : ''; a.folderId = cur ? cur.folderId || '' : '';
  saveApp_(a, email);
  mail_(prop_('DEV'), 'มีโรงเรียนสมัครใช้งานนิเทศดิจิทัล: ' + a.name,
    '<p>โรงเรียน' + esc_(a.name) + ' (' + a.code + ') ' + esc_(a.esa) + '</p><p>ผู้บริหาร: ' + esc_(a.director) + ' · ' + esc_(email) + '</p>' +
    '<p><a href="' + esc_(a.docUrl) + '">เปิดหนังสือขอใช้งาน</a> · <a href="' + APP_URL + '?dev">ไปหน้าพิจารณาอนุมัติ</a></p>');
  return a;
}

function decide_(req) {
  const a = find_(reg_(), 'apps', String(req.code || ''));
  if (!a) throw new Error('ไม่พบคำขอ');
  const d = String(req.decision || ''), reason = String(req.reason || '').trim().slice(0, 500);
  if (d === 'approve') {
    if (!a.ssId) createSchool_(a);
    else { try { DriveApp.getFileById(a.ssId).addViewer(a.email); } catch (e) {} }
    a.status = 'approved';
  } else if (d === 'reject') { if (!reason) throw new Error('ระบุเหตุผลที่ไม่อนุมัติ'); a.status = 'rejected'; }
  else if (d === 'suspend') { if (!reason) throw new Error('ระบุเหตุผลที่ระงับ'); a.status = 'suspended'; }
  else if (d === 'owner') {
    const ne = String(req.email || '').trim().toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(ne)) throw new Error('อีเมลไม่ถูกต้อง');
    a.email = ne;
    if (a.ssId) { try { DriveApp.getFileById(a.ssId).addViewer(ne); } catch (e) {} }
  } else throw new Error('ไม่รู้จักคำสั่ง');
  if (d !== 'owner') { a.reason = reason; a.decidedAt = Date.now(); }
  saveApp_(a, prop_('DEV'));
  const p = pubApp_(a);
  if (d === 'approve') mail_(a.email, 'อนุมัติการใช้งานนิเทศดิจิทัล: โรงเรียน' + a.name,
    '<p>ผู้พัฒนาอนุมัติให้โรงเรียน' + esc_(a.name) + ' ใช้งานระบบนิเทศดิจิทัลแล้ว</p><p>ลิงก์ของโรงเรียน: <a href="' + p.link + '">' + p.link + '</a></p>' +
    '<p>เข้าสู่ระบบด้วยอีเมลนี้ (' + esc_(a.email) + ') จะได้สิทธิ์ผู้บริหาร แล้วเพิ่มรายชื่อครูพร้อม Gmail ของครู</p>' + (reason ? '<p>หมายเหตุ: ' + esc_(reason) + '</p>' : ''));
  if (d === 'reject' || d === 'suspend') mail_(a.email, (d === 'reject' ? 'ผลการพิจารณา' : 'ระงับการใช้งาน') + 'นิเทศดิจิทัล: โรงเรียน' + a.name,
    '<p>สถานะ: ' + STATUS[a.status] + '</p><p>เหตุผล: ' + esc_(reason) + '</p><p><a href="' + APP_URL + '?apply">ดูรายละเอียดหรือแก้ไขคำขอ</a></p>');
  return a;
}

function createSchool_(a) {
  const folder = root_().createFolder(a.code + ' ' + a.name);
  const ss = SpreadsheetApp.create('นิเทศดิจิทัล - โรงเรียน' + a.name + ' (' + a.code + ')');
  const file = DriveApp.getFileById(ss.getId());
  file.moveTo(folder);
  COLS.forEach(function (c) { sheet_(ss, c); });
  const first = ss.getSheetByName('Sheet1') || ss.getSheetByName('แผ่นที่1') || ss.getSheetByName('ชีต1');
  if (first) ss.deleteSheet(first);
  write_(ss, 'settings', 'main', { term: '', school: a.name, pass: 3.51 }, prop_('DEV'));
  try { file.addViewer(a.email); } catch (e) {}
  a.ssId = ss.getId(); a.folderId = folder.getId();
}

function root_() {
  const id = prop_('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(ROOT_NAME);
  PropertiesService.getScriptProperties().setProperty('ROOT_ID', f.getId());
  return f;
}

function mail_(to, subject, html) {
  if (!to) return;
  try { MailApp.sendEmail({ to: to, subject: subject, htmlBody: html, name: 'นิเทศดิจิทัล' }); } catch (e) { Logger.log('ส่งอีเมลไม่สำเร็จ: ' + e); }
}

/* ---------- สิทธิ์ภายในโรงเรียน ---------- */

function who_(ss, a, email) {
  const set = byId_(read_(ss, 'settings'));
  const admins = ((set.admins && set.admins.emails) || []).map(function (x) { return String(x).toLowerCase(); });
  const t = read_(ss, 'teachers').filter(function (x) { return x.email && String(x.email).toLowerCase() === email; })[0];
  let role = 'none';
  if (email === a.email) role = 'owner';
  else if (admins.indexOf(email) >= 0) role = 'admin';
  else if (t) role = 'teacher';
  return { email: email, role: role, tid: t ? t.id : '', name: t ? t.n : '', owner: a.email };
}

function load_(ss, me) {
  const out = {};
  COLS.forEach(function (c) { out[c] = []; });
  if (me.role === 'none') return out;
  const A = me.role === 'owner' || me.role === 'admin';
  const imgs = {};
  const img = function (id) { if (!id) return ''; if (!(id in imgs)) imgs[id] = dataUrl_(id); return imgs[id]; };
  COLS.forEach(function (c) {
    let rows = read_(ss, c);
    if (c === 'teachers' && !A) rows = rows.map(function (t) { return t.id === me.tid ? t : { id: t.id, n: t.n, s: t.s }; });
    else if (OWN.indexOf(c) >= 0 && !A) rows = rows.filter(function (r) { return r.tid === me.tid; });
    else if (c === 'settings') rows = rows.filter(function (r) { return r.id !== 'admins' || A; }).map(function (r) { return r.id === 'logo' ? { id: 'logo', img: img(r.fileId) } : r; });
    else if (c === 'sig') rows = rows.map(function (r) { const o = { id: r.id, name: r.name, pos: r.pos }; if (me.role === 'owner') o.img = img(r.fileId); return o; });
    if (c === 'cert') rows = rows.map(function (r) { const o = copy_(r); o.sig = img(r.sigFile); delete o.sigFile; return o; });
    if (c === 'plc') rows = rows.map(function (r) { const o = copy_(r); o.mine = r.by === me.email; delete o.by; return o; });
    out[c] = rows;
  });
  return out;
}

function put_(ss, a, me, col, id, data) {
  if (COLS.indexOf(col) < 0) throw new Error('ไม่รู้จักชุดข้อมูล');
  if (!/^[A-Za-z0-9_\-]{1,80}$/.test(id)) throw new Error('รหัสข้อมูลไม่ถูกต้อง');
  if (typeof data !== 'object' || Array.isArray(data)) throw new Error('ข้อมูลไม่ถูกต้อง');
  delete data.id;
  const O = me.role === 'owner', A = O || me.role === 'admin', T = me.role === 'teacher';
  const cur = find_(ss, col, id);
  const deny = function () { throw new Error('ไม่มีสิทธิ์บันทึกข้อมูลนี้'); };

  if (col === 'teachers') {
    if (A) data.email = String(data.email || '').trim().toLowerCase();
    else if (T && id === me.tid && cur) {
      const d = copy_(cur);
      if (ok4_(data.now)) d.now = data.now;
      if (ok4_(data.want)) d.want = data.want;
      data = d;
    } else deny();
  } else if (col === 'plans' || col === 'obs') {
    if (!A) deny();
  } else if (col === 'settings') {
    if (id === 'admins') {
      if (!O) deny();
      data = { emails: (data.emails || []).map(function (x) { return String(x).trim().toLowerCase(); }).filter(function (x) { return x.indexOf('@') > 0; }) };
    } else if (id === 'logo') {
      if (!A) deny();
      const old = cur && cur.fileId;
      const fid = data.img ? saveImg_(a, data.img, 'logo') : '';
      if (old) trash_(old);
      write_(ss, col, id, { fileId: fid }, me.email);
      return { id: id, img: fid ? data.img : '' };
    } else if (id === 'main') {
      if (!A) deny();
    } else deny();
  } else if (col === 'sig') {
    if (!O || id !== 'main') deny();
    if (!data.img) throw new Error('ไม่มีรูปลายเซ็น');
    const fid = saveImg_(a, data.img, 'signature-' + Date.now());
    write_(ss, col, id, { fileId: fid, name: String(data.name || ''), pos: String(data.pos || ''), ts: Date.now() }, me.email);
    return { id: id, img: data.img, name: data.name, pos: data.pos };
  } else if (col === 'cert') {
    if (!O) deny();
    const s = find_(ss, 'sig', 'main');
    if (!s || !s.fileId) throw new Error('ยังไม่ได้บันทึกลายมือชื่อผู้บริหาร');
    delete data.sig;
    data.sigFile = s.fileId; data.name = s.name; data.pos = s.pos;
    write_(ss, col, id, data, me.email);
    const o = copy_(data); o.sig = dataUrl_(s.fileId); delete o.sigFile; o.id = id;
    return o;
  } else if (col === 'plc') {
    if (cur && cur.by !== me.email && !A) deny();
    const t = T ? find_(ss, 'teachers', me.tid) : null;
    data.who = t ? t.n : (O ? 'ผู้บริหาร' : 'ผู้นิเทศ');
    delete data.uid; delete data.mine;
    data.by = cur ? cur.by : me.email;
  } else if (OWN.indexOf(col) >= 0) {
    if (!A && (!T || data.tid !== me.tid || (cur && cur.tid !== me.tid))) deny();
  } else deny();

  write_(ss, col, id, data, me.email);
  const r = copy_(data); r.id = id;
  if (col === 'plc') { r.mine = r.by === me.email; delete r.by; }
  return r;
}

/* ---------- แผ่นงาน ---------- */

function sheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(ss, name) {
  return sheet_(ss, name).getDataRange().getValues().slice(1).filter(function (r) { return r[0] !== '' && r[3] !== ''; });
}

function parse_(r, name) {
  try {
    const o = JSON.parse(r[3]); o.id = String(r[0]);
    if (name === 'plc') o.by = String(r[2] || '');
    return o;
  } catch (e) { return null; }
}

function read_(ss, name) { return rows_(ss, name).map(function (r) { return parse_(r, name); }).filter(Boolean); }

function find_(ss, name, id) {
  const r = rows_(ss, name).filter(function (x) { return String(x[0]) === id; })[0];
  return r ? parse_(r, name) : null;
}

function write_(ss, name, id, data, by) {
  const d = copy_(data); delete d.id;
  if (name === 'plc') { by = d.by || by; delete d.by; }
  const s = JSON.stringify(d);
  if (s.length > 45000) throw new Error('ข้อมูลยาวเกินไป กรุณาย่อข้อความ');
  const sh = sheet_(ss, name), v = sh.getDataRange().getValues(), row = [id, new Date(), by, s];
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === id) { sh.getRange(i + 1, 1, 1, 4).setValues([row]); return; }
  }
  sh.appendRow(row);
}

/* ---------- รูปภาพ ---------- */

function saveImg_(a, dataUrl, name) {
  const m = /^data:(image\/(png|jpeg));base64,([A-Za-z0-9+/=]+)$/.exec(String(dataUrl || ''));
  if (!m) throw new Error('รูปภาพไม่ถูกต้อง');
  if (m[3].length > MAX_IMG) throw new Error('รูปภาพใหญ่เกินไป');
  let folder;
  try { folder = DriveApp.getFolderById(a.folderId); } catch (e) { folder = root_(); }
  const blob = Utilities.newBlob(Utilities.base64Decode(m[3]), m[1], name + (m[2] === 'png' ? '.png' : '.jpg'));
  return folder.createFile(blob).getId();
}

function dataUrl_(fileId) {
  try {
    const b = DriveApp.getFileById(fileId).getBlob();
    return 'data:' + (b.getContentType() === 'image/jpeg' ? 'image/jpeg' : 'image/png') + ';base64,' + Utilities.base64Encode(b.getBytes());
  } catch (e) { return ''; }
}

function trash_(fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {} }

/* ---------- เครื่องมือ ---------- */

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function copy_(o) { return JSON.parse(JSON.stringify(o || {})); }
function byId_(rows) { const m = {}; rows.forEach(function (r) { m[r.id] = r; }); return m; }
function ok4_(a) { return Array.isArray(a) && a.length === 4 && a.every(function (v) { return v >= 0 && v <= 5; }); }
function esc_(s) { return String(s || '').replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
