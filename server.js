/**
 * SHADOW OPS — โค้ดเซิร์ฟเวอร์ (server.js)
 * ไฟล์นี้อยู่บน GitHub: Code.gs ใน Apps Script จะดึงไปทำงานเอง แก้ที่นี่ที่เดียว
 * BOOT = { ACCESS_CODE, OWNER, REPO, VERSION, fetchText(path), clearCache() } ส่งมาจาก Code.gs
 */
const SERVER_VERSION = '2.3.0';
const TZ = 'Asia/Bangkok';

const SH = {
  TASKS: 'งาน',
  HEALTH: 'ตรวจร่างกาย',
  TYPES: 'ประเภทงาน',
  ROUTINE: 'งานประจำเดือน',
  CHECKS: 'เช็กลิสต์',
  SETTINGS: 'ตั้งค่า',
  FILES: 'ไฟล์แนบ',
  DOCS: 'เอกสาร',
  PEOPLE: 'บุคคลจ่ายตรง'
};

const HEAD = {};
HEAD[SH.TASKS]    = ['id', 'section', 'type', 'title', 'person', 'docNo', 'amount', 'received', 'due', 'status', 'doneDate', 'note', 'updatedAt'];
HEAD[SH.HEALTH]   = ['id', 'name', 'unit', 'status', 'mental', 'checkDate', 'radioNo', 'radioDate', 'doubleDays', 'note', 'updatedAt'];
HEAD[SH.TYPES]    = ['section', 'type'];
HEAD[SH.ROUTINE]  = ['section', 'item', 'dueDay'];
HEAD[SH.CHECKS]   = ['month', 'section', 'item', 'doneAt'];
HEAD[SH.SETTINGS] = ['key', 'value'];
HEAD[SH.FILES]    = ['id', 'taskId', 'name', 'url', 'fileId', 'size', 'uploadedAt'];
HEAD[SH.PEOPLE]   = ['id', 'name', 'idNo', 'position', 'inType', 'inDate', 'inFrom', 'inOrder', 'outType', 'outDate', 'outTo', 'outOrder', 'pay', 'note', 'updatedAt'];
HEAD[SH.DOCS]     = ['id', 'kind', 'title', 'docNo', 'data', 'status', 'token', 'reviewer', 'log', 'createdAt', 'updatedAt'];

const SECTIONS = ['จ่ายตรง', 'งบประมาณ', 'ตรวจร่างกาย', 'จัดเวรยาม'];

const SEED_TYPES = {
  'จ่ายตรง': ['เบิกจ่ายตรงเงินเดือน', 'เงินเพิ่ม พ.ด.ร.', 'เงินเพิ่ม พ.ส.ร.', 'เงิน ว.ฐ.', 'เงินเพิ่มอื่น ๆ', 'ส่งเงินคืน',
              'ค่าเช่าบ้าน', 'ค่ารถประจำตำแหน่ง', 'ประกันสังคม พนักงานราชการ', 'ค่าตอบแทน'],
  'งบประมาณ': ['จัดทำงบประมาณกำลังพล', 'เบี้ยเลี้ยงพลทหาร', 'ค่าจัดเลี้ยงทหารปลดประจำการ', 'งบประมาณอื่น ๆ'],
  'ตรวจร่างกาย': ['ควบคุมรายชื่อเข้า-ออก', 'ส่งป่วย', 'รายงานผลการตรวจ', 'ตรวจสุขภาพจิต', 'ออกวิทยุ', 'ออกวันทวีคูณ'],
  'จัดเวรยาม': ['บัญชีรายชื่อเวร', 'คำสั่งแต่งตั้งเจ้าหน้าที่รักษาการณ์', 'ใบตอบแทนเวร', 'ค่าเผชิญเหตุ',
                'ขอเงินช่องทางทิศตะวันออก', 'เวร นรอ.', 'เบิกค่าเวรโรงรถ', 'งดเวร / แลกเวร']
};

const SEED_ROUTINE = [
  ['จ่ายตรง', 'เบิกจ่ายตรงเงินเดือน', ''],
  ['จ่ายตรง', 'ประกันสังคม พนักงานราชการ', ''],
  ['จัดเวรยาม', 'จัดทำบัญชีรายชื่อเวรเดือนถัดไป', ''],
  ['จัดเวรยาม', 'ร่างคำสั่งแต่งตั้ง จนท.รักษาการณ์ ให้ รอง ผบ. ลงนาม', '25'],
  ['จัดเวรยาม', 'ชุดเบิกค่าเผชิญเหตุ ส่งหน่วยเหนือ', ''],
  ['จัดเวรยาม', 'บันทึกเวร นรอ. แจ้ง รอง ผบ.', ''],
  ['จัดเวรยาม', 'ขอเงินช่องทางทิศตะวันออก', ''],
  ['จัดเวรยาม', 'ใบตอบแทนเวรสิ้นเดือน', ''],
  ['จัดเวรยาม', 'เบิกค่าเวรโรงรถ ตามบัญชีที่โรงรถส่งมา', '']
];

const SEED_SETTINGS = [
  ['rosterUrl', 'https://guard-duty.github.io/duty-roster/'],
  ['unit', 'รร.สพศ.ศสพ.']
];

/* ---------- เปิดหน้าเว็บ ---------- */

/* ไฟล์ข้อมูล: ใช้ Google Sheets ที่ผูกกับสคริปต์ ถ้าไม่มี สร้างไฟล์ "SHADOW OPS - ฐานข้อมูล" ใน Drive ให้เอง */
function ss_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* ไฟล์ถูกลบ สร้างใหม่ */ }
  }
  const ss = SpreadsheetApp.create('SHADOW OPS - ฐานข้อมูล');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function doGet() {
  setup_();
  return HtmlService.createHtmlOutput(BOOT.fetchText('index.html'))
    .setTitle('SHADOW OPS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- ช่องทางให้แอปบนมือถือ (GitHub Pages) เรียกข้อมูล ---------- */

const API = {
  getAll: getAll, saveTask: saveTask, deleteTask: deleteTask,
  saveHealth: saveHealth, deleteHealth: deleteHealth, importHealth: importHealth, stampRadio: stampRadio,
  toggleCheck: toggleCheck, addRoutine: addRoutine, deleteRoutine: deleteRoutine, saveSetting: saveSetting,
  importRows: importRows, uploadFile: uploadFile, removeFile: removeFile,
  aiStatus: aiStatus, setAiKey: setAiKey, aiChat: aiChat, aiSpeak: aiSpeak, aiAct: aiAct,
  updateStatus: updateStatus, setUpdateConfig: setUpdateConfig, installUpdate: installUpdate,
  saveDoc: saveDoc, deleteDoc: deleteDoc, sendReview: sendReview, setDocStatus: setDocStatus, revokeReview: revokeReview,
  reviewGet: reviewGet, reviewSubmit: reviewSubmit, savePerson: savePerson, deletePerson: deletePerson
};

/* คำสั่งที่ผู้ตรวจ (หน่วยเหนือ) เรียกได้โดยไม่ต้องมีรหัสเข้าใช้ ต้องมีรหัสลิงก์ของเอกสารนั้นแทน */
const PUBLIC = { reviewGet: reviewGet, reviewSubmit: reviewSubmit };

function api_(fn, args) {
  setup_();
  const f = API[fn];
  if (!f) throw new Error('ไม่รู้จักคำสั่ง ' + fn);
  return f.apply(null, args || []);
}

function doPost(e) {
  const out = function (o) {
    return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  };
  try {
    setup_();
    const req = JSON.parse(e.postData.contents || '{}');
    if (PUBLIC[req.fn]) return out({ ok: true, data: PUBLIC[req.fn].apply(null, req.args || []) });
    if (!req.key || String(req.key) !== accessKey_()) return out({ ok: false, error: 'KEY' });
    const fn = API[req.fn];
    if (!fn) return out({ ok: false, error: 'ไม่รู้จักคำสั่ง' });
    return out({ ok: true, data: fn.apply(null, req.args || []) });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

function accessKey_() {
  return String(BOOT.ACCESS_CODE || '').trim() || setting_('accessKey');
}

function testGetAll() {
  const d = getAll();
  Logger.log('ดึงข้อมูลได้: งาน %s เรื่อง, รายชื่อตรวจร่างกาย %s คน, ขนาด %s ตัวอักษร',
    d.tasks.length, d.health.length, JSON.stringify(d).length);
}

function setup() {
  setup_();
  const folder = rootFolder_();   // สร้างโฟลเดอร์เก็บไฟล์งานใน Google Drive และขอสิทธิ์ใช้ Drive
  Logger.log('ไฟล์ข้อมูล: ' + ss_().getUrl());
  Logger.log('โฟลเดอร์ไฟล์งาน: ' + folder.getUrl());
  Logger.log('รหัสเข้าใช้แอป (accessKey): ' + accessKey_());
  Logger.log('คีย์ AI: ' + (aiKey_() ? 'ตั้งแล้ว' : 'ยังไม่ได้ตั้ง (ตั้งได้จากหน้าแชตในแอป)'));
}

function setup_() {
  const ss = ss_();
  Object.keys(HEAD).forEach(function (name) {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    sh.getRange('A:Z').setNumberFormat('@');
    sh.getRange(1, 1, 1, HEAD[name].length)
      .setValues([HEAD[name]])
      .setFontWeight('bold')
      .setBackground('#1b2017')
      .setFontColor('#c9b57b');
    sh.setFrozenRows(1);
    let seed = [];
    if (name === SH.TYPES) {
      Object.keys(SEED_TYPES).forEach(function (s) {
        SEED_TYPES[s].forEach(function (t) { seed.push([s, t]); });
      });
    }
    if (name === SH.ROUTINE) seed = SEED_ROUTINE;
    if (name === SH.SETTINGS) seed = SEED_SETTINGS;
    if (seed.length) sh.getRange(2, 1, seed.length, seed[0].length).setValues(seed);
  });
  const st = ss.getSheetByName(SH.SETTINGS);
  const keys = st.getRange(1, 1, Math.max(st.getLastRow(), 1), 1).getValues().map(function (r) { return r[0]; });
  if (keys.indexOf('accessKey') < 0) {
    st.appendRow(['accessKey', String(Math.floor(100000 + Math.random() * 900000))]);
  }
  ['Sheet1', 'ชีต1', 'แผ่นงาน1'].forEach(function (n) {
    const def = ss.getSheetByName(n);
    if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  });
}

/* ---------- อ่านข้อมูล ---------- */

function getAll() {
  setup_();
  const settings = {};
  read_(SH.SETTINGS).forEach(function (r) { if (r.key !== 'accessKey') settings[r.key] = r.value; });
  return {
    tasks: read_(SH.TASKS),
    health: read_(SH.HEALTH),
    types: read_(SH.TYPES),
    routine: read_(SH.ROUTINE),
    checks: read_(SH.CHECKS),
    files: read_(SH.FILES),
    docs: read_(SH.DOCS),
    people: read_(SH.PEOPLE),
    settings: settings,
    today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')
  };
}

function read_(name) {
  const sh = ss_().getSheetByName(name);
  const values = sh.getDataRange().getValues();
  const head = values.shift() || [];
  return values
    .filter(function (r) { return r.some(function (c) { return c !== ''; }); })
    .map(function (r) {
      const o = {};
      head.forEach(function (k, i) { o[k] = fmt_(r[i]); });
      return o;
    });
}

function fmt_(c) {
  if (c instanceof Date) return Utilities.formatDate(c, TZ, 'yyyy-MM-dd');
  return c === null || c === undefined ? '' : String(c);
}

/* ---------- ตัวช่วยเขียนข้อมูล ---------- */

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function sheet_(name) {
  return ss_().getSheetByName(name);
}

function now_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
}

function safe_(v) {
  let s = v === null || v === undefined ? '' : String(v).trim().slice(0, 2000);
  if (/^[=+@]/.test(s)) s = "'" + s;
  return s;
}

function rowOf_(name, obj) {
  return HEAD[name].map(function (k) { return safe_(obj[k]); });
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function upsert_(name, obj) {
  const sh = sheet_(name);
  if (!obj.id) obj.id = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  obj.updatedAt = now_();
  const row = rowOf_(name, obj);
  const r = findRow_(sh, obj.id);
  if (r > 0) sh.getRange(r, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function deleteById_(name, id) {
  const sh = sheet_(name);
  const r = findRow_(sh, id);
  if (r > 0) sh.deleteRow(r);
}

/* ---------- ทะเบียนงาน ---------- */

function saveTask(obj) {
  if (SECTIONS.indexOf(obj.section) < 0) throw new Error('ไม่พบส่วนงาน');
  withLock_(function () { upsert_(SH.TASKS, obj); });
  const d = getAll();
  d.lastId = obj.id;
  return d;
}

function deleteTask(id) {
  withLock_(function () { deleteById_(SH.TASKS, id); });
  return getAll();
}

/* ---------- ตรวจร่างกายประจำปี ---------- */

function saveHealth(obj) {
  withLock_(function () { upsert_(SH.HEALTH, obj); });
  return getAll();
}

function deleteHealth(id) {
  withLock_(function () { deleteById_(SH.HEALTH, id); });
  return getAll();
}

function importHealth(text) {
  withLock_(function () {
    const sh = sheet_(SH.HEALTH);
    const have = {};
    read_(SH.HEALTH).forEach(function (p) { have[p.name.replace(/\s+/g, ' ')] = true; });
    const rows = [];
    String(text || '').split(/\r?\n/).forEach(function (line) {
      const parts = line.split(/\t|\s{2,}|,/).map(function (s) { return s.trim(); }).filter(String);
      if (!parts.length) return;
      const name = parts[0].replace(/\s+/g, ' ');
      if (have[name]) return;
      have[name] = true;
      rows.push(rowOf_(SH.HEALTH, {
        id: Utilities.getUuid().replace(/-/g, '').slice(0, 10),
        name: name,
        unit: parts[1] || '',
        status: 'ยังไม่ตรวจ',
        mental: 'ยังไม่ตรวจ',
        updatedAt: now_()
      }));
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  });
  return getAll();
}

function stampRadio(ids, radioNo, radioDate) {
  withLock_(function () {
    const want = {};
    (ids || []).forEach(function (id) { want[id] = true; });
    read_(SH.HEALTH).forEach(function (p) {
      if (!want[p.id]) return;
      p.radioNo = radioNo;
      p.radioDate = radioDate;
      upsert_(SH.HEALTH, p);
    });
  });
  return getAll();
}

/* ---------- งานประจำเดือน ---------- */

function toggleCheck(month, section, item, done) {
  withLock_(function () {
    const sh = sheet_(SH.CHECKS);
    const vals = sh.getDataRange().getValues();
    let found = -1;
    for (let i = 1; i < vals.length; i++) {
      if (fmt_(vals[i][0]) === month && vals[i][1] === section && vals[i][2] === item) { found = i + 1; break; }
    }
    if (done && found < 0) sh.appendRow([safe_(month), safe_(section), safe_(item), now_()]);
    if (!done && found > 0) sh.deleteRow(found);
  });
  return getAll();
}

function addRoutine(section, item, dueDay) {
  if (SECTIONS.indexOf(section) < 0) throw new Error('ไม่พบส่วนงาน');
  withLock_(function () {
    sheet_(SH.ROUTINE).appendRow([safe_(section), safe_(item), safe_(dueDay)]);
  });
  return getAll();
}

function deleteRoutine(section, item) {
  withLock_(function () {
    const sh = sheet_(SH.ROUTINE);
    const vals = sh.getDataRange().getValues();
    for (let i = vals.length - 1; i >= 1; i--) {
      if (vals[i][0] === section && vals[i][1] === item) { sh.deleteRow(i + 1); break; }
    }
  });
  return getAll();
}

/* ---------- ตั้งค่า ---------- */

function setting_(key) {
  const rows = read_(SH.SETTINGS);
  for (let i = 0; i < rows.length; i++) if (rows[i].key === key) return String(rows[i].value).trim();
  return '';
}

function putSetting_(key, value) {
  const sh = sheet_(SH.SETTINGS);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0] === key) { sh.getRange(i + 1, 2).setValue(safe_(value)); return; }
  }
  sh.appendRow([safe_(key), safe_(value)]);
}

function saveSetting(key, value) {
  if (key === 'accessKey' || key === 'driveFolderId') throw new Error('แก้ค่านี้ได้ในแผ่นงาน ตั้งค่า เท่านั้น');
  withLock_(function () { putSetting_(key, value); });
  return getAll();
}

/* ---------- ทะเบียนบุคคลจ่ายตรง: เข้า-ออก เงินเพิ่ม และหลักฐานคำสั่ง ---------- */

function savePerson(obj) {
  obj = obj || {};
  if (!String(obj.name || '').trim()) throw new Error('ใส่ยศ-ชื่อก่อน');
  return withLock_(function () {
    const sh = sheet_(SH.PEOPLE);
    if (!obj.id) obj.id = newId_();
    obj.updatedAt = now_();
    const pay = typeof obj.pay === 'string' ? obj.pay : JSON.stringify(obj.pay || []);
    const row = HEAD[SH.PEOPLE].map(function (k) { return k === 'pay' ? big_(pay) : safe_(obj[k]); });
    const r = findRow_(sh, obj.id);
    if (r > 0) sh.getRange(r, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    const d = getAll();
    d.lastId = obj.id;
    return d;
  });
}

function deletePerson(id) {
  withLock_(function () { deleteById_(SH.PEOPLE, id); });
  return getAll();
}

/* ---------- งานเอกสาร: ร่าง ส่งหน่วยเหนือตรวจ ลงนาม ---------- */

const DOC_STATUS = ['ร่าง', 'รอตรวจ', 'ส่งแก้ไข', 'ผ่านการตรวจ', 'ลงนามแล้ว'];

function big_(v) {
  let s = v === null || v === undefined ? '' : String(v);
  if (s.length > 45000) throw new Error('เอกสารยาวเกินไป (เกิน 45,000 ตัวอักษร) แบ่งเป็นหลายฉบับ');
  if (/^[=+@]/.test(s)) s = "'" + s;
  return s;
}

function docGet_(id) {
  const sh = sheet_(SH.DOCS), r = findRow_(sh, id);
  if (r < 0) return null;
  const vals = sh.getRange(r, 1, 1, HEAD[SH.DOCS].length).getValues()[0], o = {};
  HEAD[SH.DOCS].forEach(function (k, i) { o[k] = fmt_(vals[i]); });
  return o;
}

function docPut_(o) {
  const sh = sheet_(SH.DOCS);
  o.updatedAt = now_();
  const row = HEAD[SH.DOCS].map(function (k) { return k === 'data' || k === 'log' ? big_(o[k]) : safe_(o[k]); });
  const r = findRow_(sh, o.id);
  if (r > 0) sh.getRange(r, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function logPush_(o, by, act, text) {
  let l = [];
  try { l = JSON.parse(o.log || '[]'); } catch (e) {}
  l.push({ at: now_(), by: String(by || '').slice(0, 100), act: act, text: String(text || '').slice(0, 3000) });
  o.log = JSON.stringify(l.slice(-40));
}

function withDoc_(o) {
  const d = getAll();
  d.lastDoc = o.id;
  d.lastToken = o.token || '';
  return d;
}

function saveDoc(obj) {
  obj = obj || {};
  return withLock_(function () {
    let o = obj.id ? docGet_(obj.id) : null;
    if (!o) o = { id: newId_(), status: 'ร่าง', log: '[]', createdAt: now_() };
    o.kind = obj.kind || 'memo';
    o.title = obj.title || '(ไม่มีชื่อเรื่อง)';
    o.docNo = obj.docNo || '';
    o.data = typeof obj.data === 'string' ? obj.data : JSON.stringify(obj.data || {});
    if (o.status === 'ส่งแก้ไข' && obj.revised) { o.status = 'ร่าง'; logPush_(o, 'เจ้าของเรื่อง', 'แก้ไขแล้ว', ''); }
    docPut_(o);
    return withDoc_(o);
  });
}

function deleteDoc(id) {
  withLock_(function () { deleteById_(SH.DOCS, id); });
  return getAll();
}

function sendReview(id, reviewer, note) {
  return withLock_(function () {
    const o = docGet_(id);
    if (!o) throw new Error('ไม่พบเอกสาร บันทึกก่อนส่งตรวจ');
    if (!o.token) o.token = Utilities.getUuid().replace(/-/g, '');
    o.status = 'รอตรวจ';
    o.reviewer = reviewer || o.reviewer || '';
    logPush_(o, 'เจ้าของเรื่อง', 'ส่งตรวจ', (o.reviewer ? 'ถึง ' + o.reviewer + ' ' : '') + (note || ''));
    docPut_(o);
    return withDoc_(o);
  });
}

function setDocStatus(id, status, note) {
  if (DOC_STATUS.indexOf(status) < 0) throw new Error('สถานะไม่ถูกต้อง');
  return withLock_(function () {
    const o = docGet_(id);
    if (!o) throw new Error('ไม่พบเอกสาร');
    o.status = status;
    logPush_(o, 'เจ้าของเรื่อง', status, note || '');
    docPut_(o);
    return withDoc_(o);
  });
}

function revokeReview(id) {
  return withLock_(function () {
    const o = docGet_(id);
    if (!o) throw new Error('ไม่พบเอกสาร');
    o.token = '';
    if (o.status === 'รอตรวจ') o.status = 'ร่าง';
    logPush_(o, 'เจ้าของเรื่อง', 'ยกเลิกลิงก์ตรวจ', '');
    docPut_(o);
    return withDoc_(o);
  });
}

function reviewDoc_(id, token) {
  const o = docGet_(String(id || ''));
  if (!o || !o.token || o.token !== String(token || '')) throw new Error('ลิงก์ตรวจเอกสารไม่ถูกต้อง หรือเจ้าของเรื่องยกเลิกลิงก์แล้ว');
  return o;
}

function reviewGet(id, token) {
  const o = reviewDoc_(id, token);
  return { id: o.id, kind: o.kind, title: o.title, docNo: o.docNo, data: o.data, status: o.status,
    reviewer: o.reviewer, log: o.log, updatedAt: o.updatedAt, unit: setting_('unit') || '' };
}

function reviewSubmit(id, token, name, decision, comment) {
  name = String(name || '').trim();
  if (!name) throw new Error('กรุณาใส่ยศ-ชื่อผู้ตรวจ');
  const act = { 'ผ่าน': 'ผ่านการตรวจ', 'แก้ไข': 'ส่งแก้ไข', 'ความเห็น': '' }[decision];
  if (act === undefined) throw new Error('ไม่รู้จักผลการตรวจ');
  if (decision === 'แก้ไข' && !String(comment || '').trim()) throw new Error('ส่งกลับแก้ไข ต้องเขียนว่าให้แก้ตรงไหน');
  withLock_(function () {
    const o = reviewDoc_(id, token);
    if (o.status === 'ลงนามแล้ว') throw new Error('เอกสารนี้ลงนามแล้ว');
    if (act) o.status = act;
    logPush_(o, name, decision === 'ผ่าน' ? 'ผ่านการตรวจ' : decision === 'แก้ไข' ? 'ส่งกลับแก้ไข' : 'ความเห็น', comment);
    docPut_(o);
  });
  return reviewGet(id, token);
}

/* ---------- นำเข้าไฟล์ Excel / CSV ---------- */

function newId_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 10);
}

function normName_(s) {
  return String(s || '').replace(/\s+/g, '').toLowerCase();
}

// ตัดยศ/คำนำหน้าออก เพื่อจับคู่ชื่อจากไฟล์ที่ไม่มียศ
function bareName_(s) {
  let t = String(s || '').trim()
    .replace(/^ว่าที่\s*/, '')
    .replace(/^(พลฯ|พลทหาร|นางสาว|นาง|นาย)\s*/, '')
    .replace(/^([ก-ฮ]{1,3}\.){1,4}\s*(\(พิเศษ\))?\s*(หญิง)?\s*/, '');
  return normName_(t);
}

function importRows(target, rows) {
  let added = 0, updated = 0;
  rows = Array.isArray(rows) ? rows.slice(0, 3000) : [];
  withLock_(function () {
    if (target === 'health') {
      const sh = sheet_(SH.HEALTH);
      const list = read_(SH.HEALTH);
      const byFull = {}, byBare = {}, bareCount = {};
      list.forEach(function (p) {
        byFull[normName_(p.name)] = p;
        const b = bareName_(p.name);
        bareCount[b] = (bareCount[b] || 0) + 1;
        byBare[b] = p;
      });
      rows.forEach(function (r) {
        const name = String(r.name || '').replace(/\s+/g, ' ').trim();
        if (!name) return;
        const b = bareName_(name);
        const p = byFull[normName_(name)] || (bareCount[b] === 1 ? byBare[b] : null);
        if (p) {
          let changed = false;
          HEAD[SH.HEALTH].forEach(function (k) {
            if (k === 'id' || k === 'name' || k === 'updatedAt') return;
            const v = r[k] === undefined || r[k] === null ? '' : String(r[k]).trim();
            if (v !== '' && v !== p[k]) { p[k] = v; changed = true; }
          });
          if (changed) { p.updatedAt = now_(); updated++; }
        } else {
          const o = { id: newId_(), name: name, status: 'ยังไม่ตรวจ', mental: 'ยังไม่ตรวจ', updatedAt: now_() };
          HEAD[SH.HEALTH].forEach(function (k) {
            if (k !== 'id' && k !== 'name' && k !== 'updatedAt' && r[k]) o[k] = String(r[k]).trim();
          });
          list.push(o);
          byFull[normName_(name)] = o;
          added++;
        }
      });
      const cols = HEAD[SH.HEALTH].length;
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, cols).clearContent();
      if (list.length) {
        sh.getRange(2, 1, list.length, cols).setValues(list.map(function (p) { return rowOf_(SH.HEALTH, p); }));
      }
    } else {
      const section = String(target).replace(/^tasks:/, '');
      if (SECTIONS.indexOf(section) < 0) throw new Error('ไม่พบส่วนงาน');
      const sh = sheet_(SH.TASKS);
      const out = [];
      rows.forEach(function (r) {
        if (!r.type && !r.title && !r.person) return;
        const o = {};
        Object.keys(r).forEach(function (k) { o[k] = r[k]; });
        o.id = newId_();
        o.section = section;
        o.status = r.status || 'รับเรื่อง';
        o.updatedAt = now_();
        out.push(rowOf_(SH.TASKS, o));
        added++;
      });
      if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, out[0].length).setValues(out);
    }
  });
  const d = getAll();
  d.importResult = { added: added, updated: updated };
  return d;
}

/* ---------- ไฟล์แนบ เก็บใน Google Drive ---------- */

function rootFolder_() {
  const id = setting_('driveFolderId');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* โฟลเดอร์ถูกลบ สร้างใหม่ */ }
  }
  const f = DriveApp.createFolder('SHADOW OPS - ไฟล์งาน');
  withLock_(function () { putSetting_('driveFolderId', f.getId()); });
  return f;
}

function subFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function uploadFile(taskId, name, mime, b64) {
  const task = read_(SH.TASKS).filter(function (t) { return t.id === taskId; })[0];
  const person = task ? null : read_(SH.PEOPLE).filter(function (p) { return p.id === taskId; })[0];
  if (!task && !person) throw new Error('ไม่พบงานหรือบุคคลที่จะแนบไฟล์');
  const bytes = Utilities.base64Decode(String(b64 || ''));
  if (bytes.length > 20 * 1024 * 1024) throw new Error('ไฟล์ใหญ่เกิน 20 MB');
  const folder = task
    ? subFolder_(subFolder_(rootFolder_(), task.section), task.type || 'อื่น ๆ')
    : subFolder_(subFolder_(subFolder_(rootFolder_(), 'จ่ายตรง'), 'แฟ้มบุคคล (หลักฐาน สตน.ทบ.)'), String(person.name || person.id).slice(0, 100));
  const fname = String(name || 'ไฟล์').slice(0, 200);
  const file = folder.createFile(Utilities.newBlob(bytes, mime || 'application/octet-stream', fname));
  withLock_(function () {
    sheet_(SH.FILES).appendRow([newId_(), safe_(taskId), safe_(fname), file.getUrl(), file.getId(), String(bytes.length), now_()]);
  });
  return getAll();
}

function removeFile(id) {
  withLock_(function () {
    const sh = sheet_(SH.FILES);
    const r = findRow_(sh, id);
    if (r < 0) return;
    const fileId = sh.getRange(r, 5).getValue();
    try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) { /* ไฟล์ถูกลบไปแล้ว */ }
    sh.deleteRow(r);
  });
  return getAll();
}

/* ---------- ผู้ช่วย AI (Google Gemini) ----------
 * คีย์ Gemini เก็บใน Script Properties ของโปรเจกต์นี้ (ไม่อยู่ในไฟล์บน GitHub และไม่อยู่ในแผ่นงาน)
 * ตั้งคีย์ได้จากหน้าแชตในแอป ปุ่ม "ตั้งค่า AI"
 */

const AI_MODELS = ['gemini-flash-latest', 'gemini-3.6-flash', 'gemini-3.5-flash-lite', 'gemini-2.5-flash'];
const TTS_MODELS = ['gemini-3.1-flash-tts-preview', 'gemini-2.5-flash-preview-tts'];

function aiKey_() {
  return PropertiesService.getScriptProperties().getProperty('GEMINI_KEY') || '';
}

function aiStatus() {
  return { hasKey: !!aiKey_() };
}

function setAiKey(key) {
  key = String(key || '').trim();
  const props = PropertiesService.getScriptProperties();
  if (!key) { props.deleteProperty('GEMINI_KEY'); return { hasKey: false }; }
  // ทดสอบคีย์ก่อนบันทึก
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=1&key=' + encodeURIComponent(key),
    { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('คีย์ใช้ไม่ได้ (' + res.getResponseCode() + ')');
  props.setProperty('GEMINI_KEY', key);
  return { hasKey: true };
}

function gemini_(model, body) {
  const key = aiKey_();
  if (!key) throw new Error('ยังไม่ได้ตั้งคีย์ AI กด "ตั้งค่า AI" ในหน้าแชต');
  const res = UrlFetchApp.fetch(
    'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent',
    { method: 'post', contentType: 'application/json', payload: JSON.stringify(body),
      headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  const code = res.getResponseCode();
  let json = {};
  try { json = JSON.parse(res.getContentText()); } catch (e) { /* ไม่ใช่ JSON */ }
  if (code !== 200) {
    const msg = (json.error && json.error.message) || ('HTTP ' + code);
    const err = new Error(msg);
    err.code = code;
    throw err;
  }
  return json;
}

/**
 * req = { system: 'คำสั่งบุคลิก + ข้อมูลระบบ', messages: [{role:'user'|'model', text, file:{mime,b64}}], search: true/false }
 */
function aiChat(req) {
  req = req || {};
  const contents = (req.messages || []).slice(-7).map(function (m) {
    const parts = [];
    if (m.file && m.file.b64) parts.push({ inlineData: { mimeType: m.file.mime, data: m.file.b64 } });
    parts.push({ text: String(m.text || ' ') });
    return { role: m.role === 'model' ? 'model' : 'user', parts: parts };
  });
  const body = {
    systemInstruction: { parts: [{ text: String(req.system || '') }] },
    contents: contents,
    generationConfig: { maxOutputTokens: 4096 }
  };
  if (req.search) body.tools = [{ google_search: {} }];
  else if (req.plain) { /* ร่างข้อความอย่างเดียว ไม่ต้องสั่งงานในระบบ */ }
  else body.tools = [{ functionDeclarations: AI_TOOLS }];
  const errs = [];
  for (let i = 0; i < AI_MODELS.length; i++) {
    try {
      const json = gemini_(AI_MODELS[i], body);
      const cand = (json.candidates || [])[0] || {};
      const parts = (cand.content || {}).parts || [];
      const actions = parts.filter(function (p) { return p.functionCall; })
        .map(function (p) { return { name: p.functionCall.name, args: p.functionCall.args || {} }; })
        .filter(function (a) { return AI_TOOLS.some(function (t) { return t.name === a.name; }); });
      const text = parts.map(function (p) { return p.text || ''; }).join('').trim();
      const chunks = ((cand.groundingMetadata || {}).groundingChunks || []);
      const sources = [];
      chunks.forEach(function (c) {
        if (c.web && c.web.uri && !sources.some(function (s) { return s.uri === c.web.uri; })) {
          sources.push({ title: c.web.title || c.web.uri, uri: c.web.uri });
        }
      });
      return { text: text || (actions.length ? 'เตรียมรายการไว้ให้แล้ว ตรวจแล้วกดยืนยันด้านล่างได้เลย' : '(ไม่มีคำตอบ ลองถามใหม่อีกครั้ง)'),
        sources: sources, actions: actions, model: AI_MODELS[i] };
    } catch (e) {
      errs.push(AI_MODELS[i] + ': ' + e.message);
      if (e.code === 401 || /API key/i.test(e.message)) break;   // คีย์ผิด ลองรุ่นอื่นก็ไม่ผ่าน
    }
  }
  throw new Error(errs.length ? errs[0] + (errs.length > 1 ? ' (ลองรุ่นอื่นแล้ว ' + errs.length + ' รุ่น)' : '') : 'AI ไม่ตอบ');
}

/* ----- ให้ AI สั่งงานในระบบ (ผู้ใช้ต้องกดยืนยันก่อนทุกครั้ง) ----- */

const AI_TOOLS = [
  { name: 'add_task', description: 'เพิ่มงานใหม่เข้าทะเบียนงานของส่วนงาน',
    parameters: { type: 'OBJECT', required: ['section', 'type'], properties: {
      section: { type: 'STRING', enum: SECTIONS, description: 'ส่วนงาน' },
      type: { type: 'STRING', description: 'ประเภทงาน เช่น ค่าเช่าบ้าน เงินเพิ่ม พ.ส.ร. ใบตอบแทนเวร' },
      title: { type: 'STRING', description: 'เรื่อง' },
      person: { type: 'STRING', description: 'ยศ-ชื่อ ผู้เกี่ยวข้อง' },
      docNo: { type: 'STRING', description: 'เลขที่หนังสือ' },
      amount: { type: 'NUMBER', description: 'จำนวนเงิน บาท' },
      due: { type: 'STRING', description: 'กำหนดเสร็จ รูปแบบ YYYY-MM-DD (ค.ศ.)' },
      note: { type: 'STRING', description: 'หมายเหตุ' } } } },
  { name: 'set_task_status', description: 'เปลี่ยนสถานะงานที่มีอยู่ ใช้ id จากข้อมูลระบบ',
    parameters: { type: 'OBJECT', required: ['id', 'status'], properties: {
      id: { type: 'STRING', description: 'id ของงาน' },
      status: { type: 'STRING', enum: ['รับเรื่อง', 'กำลังดำเนินการ', 'รอเอกสาร', 'รออนุมัติ', 'เสร็จสิ้น'] } } } },
  { name: 'update_health', description: 'อัปเดตผลตรวจร่างกายของกำลังพลตามชื่อ',
    parameters: { type: 'OBJECT', required: ['name'], properties: {
      name: { type: 'STRING', description: 'ยศ-ชื่อ-สกุล หรือชื่อ-สกุล' },
      status: { type: 'STRING', enum: ['ยังไม่ตรวจ', 'ตรวจแล้ว', 'ไปราชการสนาม', 'ส่งป่วย'] },
      mental: { type: 'STRING', enum: ['ยังไม่ตรวจ', 'ตรวจแล้ว'] },
      checkDate: { type: 'STRING', description: 'วันที่ตรวจ YYYY-MM-DD (ค.ศ.)' },
      note: { type: 'STRING' } } } },
  { name: 'check_routine', description: 'ติ๊กหรือยกเลิกติ๊กงานประจำเดือน',
    parameters: { type: 'OBJECT', required: ['section', 'item'], properties: {
      section: { type: 'STRING', enum: SECTIONS },
      item: { type: 'STRING', description: 'ชื่องานประจำเดือนตามที่มีในระบบ' },
      month: { type: 'STRING', description: 'YYYY-MM ถ้าไม่ระบุคือเดือนนี้' },
      done: { type: 'BOOLEAN', description: 'true = ทำแล้ว' } } } }
];

function aiAct(action) {
  const a = (action && action.args) || {};
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  let msg = '';
  if (action.name === 'add_task') {
    if (SECTIONS.indexOf(a.section) < 0) throw new Error('ไม่พบส่วนงาน ' + a.section);
    withLock_(function () {
      upsert_(SH.TASKS, { section: a.section, type: a.type, title: a.title, person: a.person, docNo: a.docNo,
        amount: a.amount === undefined ? '' : a.amount, due: a.due, note: a.note, received: today, status: 'รับเรื่อง' });
    });
    msg = 'เพิ่มงาน ' + (a.type || '') + ' แล้ว';
  } else if (action.name === 'set_task_status') {
    const t = read_(SH.TASKS).filter(function (x) { return x.id === a.id; })[0];
    if (!t) throw new Error('ไม่พบงาน id ' + a.id);
    t.status = a.status;
    if (a.status === 'เสร็จสิ้น' && !t.doneDate) t.doneDate = today;
    withLock_(function () { upsert_(SH.TASKS, t); });
    msg = 'เปลี่ยนสถานะเป็น ' + a.status + ' แล้ว';
  } else if (action.name === 'update_health') {
    const list = read_(SH.HEALTH), full = normName_(a.name), bare = bareName_(a.name);
    let hit = list.filter(function (p) { return normName_(p.name) === full; });
    if (!hit.length) hit = list.filter(function (p) { return bareName_(p.name) === bare; });
    if (hit.length !== 1) throw new Error(hit.length ? 'ชื่อ ' + a.name + ' ซ้ำกันหลายคน' : 'ไม่พบรายชื่อ ' + a.name);
    const p = hit[0];
    ['status', 'mental', 'checkDate', 'note'].forEach(function (k) { if (a[k]) p[k] = a[k]; });
    if (a.status === 'ตรวจแล้ว' && !p.checkDate) p.checkDate = today;
    withLock_(function () { upsert_(SH.HEALTH, p); });
    msg = 'อัปเดต ' + p.name + ' แล้ว';
  } else if (action.name === 'check_routine') {
    const known = read_(SH.ROUTINE).some(function (r) { return r.section === a.section && r.item === a.item; });
    if (!known) throw new Error('ไม่พบงานประจำเดือน "' + a.item + '" ในส่วน ' + a.section);
    toggleCheck(a.month || today.slice(0, 7), a.section, a.item, a.done !== false);
    msg = (a.done !== false ? 'ติ๊ก ' : 'ยกเลิกติ๊ก ') + a.item + ' แล้ว';
  } else {
    throw new Error('ไม่รู้จักคำสั่ง ' + action.name);
  }
  const d = getAll();
  d.actMessage = msg;
  return d;
}

/** อ่านออกเสียง: คืนเสียง PCM 24000 Hz เป็น base64 ให้แอปแปลงเป็น WAV */
function aiSpeak(text, voice, style) {
  const say = (style ? style + ': ' : '') + String(text || '').slice(0, 1500);
  let json = null, err = null;
  for (let i = 0; i < TTS_MODELS.length && !json; i++) {
    try { json = gemini_(TTS_MODELS[i], ttsBody_(say, voice)); } catch (e) { err = e; }
  }
  if (!json) throw err || new Error('เสียง AI ใช้ไม่ได้');
  return ttsAudio_(json);
}

function ttsBody_(say, voice) {
  return {
    contents: [{ parts: [{ text: say }] }],
    generationConfig: {
      responseModalities: ['AUDIO'],
      speechConfig: { voiceConfig: { prebuiltVoiceConfig: { voiceName: voice || 'Puck' } } }
    }
  };
}

function ttsAudio_(json) {
  const part = (((json.candidates || [])[0] || {}).content || {}).parts || [];
  const audio = part.filter(function (p) { return p.inlineData; })[0];
  if (!audio) throw new Error('ไม่ได้เสียงกลับมา');
  return { b64: audio.inlineData.data, mime: audio.inlineData.mimeType || 'audio/L16;rate=24000' };
}

/* ================= ระบบอัปเดตเวอร์ชันในแอป =================
 * ลากไฟล์ shadow-ops-update-x.x.x.json ลงหน้า "⚙ ระบบ" แล้วระบบจะ
 * 1) ขึ้นไฟล์แอปไป GitHub (ต้องใส่ GitHub token ครั้งเดียว)
 * 2) อัปเดตโค้ดใน Apps Script และทำเวอร์ชันใหม่ของเว็บแอปให้เอง (ต้องเปิด Apps Script API ครั้งเดียว)
 */

const GH_DEFAULT = { owner: BOOT.OWNER, repo: BOOT.REPO };

function ghToken_() {
  return PropertiesService.getScriptProperties().getProperty('GH_TOKEN') || '';
}

function ghRepo_() {
  return { owner: setting_('ghOwner') || GH_DEFAULT.owner, repo: setting_('ghRepo') || GH_DEFAULT.repo };
}

function ghFetch_(method, path, body, token) {
  token = token || ghToken_();
  if (!token) throw new Error('ยังไม่ได้ใส่ GitHub token ในหน้า ⚙ ระบบ');
  const r = ghRepo_();
  const opt = {
    method: method, muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' }
  };
  if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch('https://api.github.com/repos/' + r.owner + '/' + r.repo + path, opt);
  const code = res.getResponseCode();
  let json = null;
  try { json = JSON.parse(res.getContentText()); } catch (e) { /* ไม่ใช่ JSON */ }
  return { code: code, json: json };
}

function execUrl_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

function updateStatus() {
  const r = ghRepo_();
  const out = { owner: r.owner, repo: r.repo, hasToken: !!ghToken_(), execUrl: execUrl_(), siteVersion: '', serverVersion: SERVER_VERSION, bootVersion: BOOT.VERSION || '' };
  if (out.hasToken) {
    try {
      const v = ghFetch_('get', '/contents/version.json');
      if (v.code === 200) out.siteVersion = JSON.parse(Utilities.newBlob(Utilities.base64Decode(v.json.content.replace(/\n/g, ''))).getDataAsString('UTF-8')).version;
    } catch (e) { /* ยังไม่มีไฟล์ */ }
  }
  return out;
}

function setUpdateConfig(cfg) {
  cfg = cfg || {};
  withLock_(function () {
    if (cfg.owner) putSetting_('ghOwner', String(cfg.owner).trim());
    if (cfg.repo) putSetting_('ghRepo', String(cfg.repo).trim());
  });
  if (cfg.token !== undefined && cfg.token !== '') {
    const token = String(cfg.token).trim();
    const t = ghFetch_('get', '', null, token);
    if (t.code === 404) throw new Error('ไม่พบ repository ' + ghRepo_().owner + '/' + ghRepo_().repo + ' หรือ token ไม่มีสิทธิ์เข้าถึง');
    if (t.code !== 200) throw new Error('token ใช้ไม่ได้ (' + t.code + ')');
    if (t.json && t.json.permissions && !t.json.permissions.push) throw new Error('token นี้อ่านได้อย่างเดียว ต้องให้สิทธิ์ Contents: Read and write');
    PropertiesService.getScriptProperties().setProperty('GH_TOKEN', token);
  }
  return updateStatus();
}

function ghPut_(path, b64, message) {
  const cur = ghFetch_('get', '/contents/' + encodeURI(path));
  const body = { message: message, content: b64 };
  if (cur.code === 200 && cur.json && cur.json.sha) {
    if (String(cur.json.content || '').replace(/\n/g, '') === b64) return 'ไม่เปลี่ยน';
    body.sha = cur.json.sha;
  }
  const res = ghFetch_('put', '/contents/' + encodeURI(path), body);
  if (res.code !== 200 && res.code !== 201) throw new Error(path + ': ' + ((res.json && res.json.message) || res.code));
  return cur.code === 200 ? 'อัปเดต' : 'สร้างใหม่';
}

const b64Text_ = function (t) { return Utilities.base64Encode(t, Utilities.Charset.UTF_8); };

/**
 * pkg = { app:'SHADOW OPS', version:'2.0.0', notes:'...', files: { 'index.html': {text}, 'server.js': {text}, 'icon-192.png': {b64} } }
 * ขึ้นทุกไฟล์ไป GitHub แล้วเซิร์ฟเวอร์จะโหลดโค้ดใหม่จาก GitHub เองภายใน 2–3 นาที
 */
function installUpdate(pkg) {
  if (!pkg || pkg.app !== 'SHADOW OPS' || !pkg.files || !pkg.version) throw new Error('ไม่ใช่ไฟล์อัปเดตของ SHADOW OPS');
  if (!ghToken_()) throw new Error('ยังไม่ได้ใส่ GitHub token ในหน้า ⚙ ระบบ');
  const steps = [];
  const step = function (name, fn) {
    try { steps.push({ name: name, ok: true, detail: fn() || '' }); }
    catch (e) { steps.push({ name: name, ok: false, detail: String(e && e.message || e) }); }
  };
  const msg = 'SHADOW OPS v' + pkg.version + (pkg.notes ? ' — ' + pkg.notes : '');
  const exec = execUrl_();
  const toB64 = function (p) {
    const f = pkg.files[p];
    if (f.b64) return f.b64;
    let text = String(f.text || '');
    if (p === 'index.html' && /^https:\/\/script\.google\.com\//.test(exec)) {
      text = text.replace(/(const|let) API_URL = '[^']*';/, "$1 API_URL = '" + exec + "';");
    }
    return b64Text_(text);
  };
  // server.js ก่อน แล้วไฟล์แอป แล้ว version.json ท้ายสุด
  const order = Object.keys(pkg.files).filter(function (p) { return p !== 'version.json' && p !== 'Code.gs'; })
    .sort(function (a, b) { return (b === 'server.js') - (a === 'server.js'); });
  order.forEach(function (p) { step('GitHub: ' + p, function () { return ghPut_(p, toB64(p), msg); }); });
  if (/^https:\/\/script\.google\.com\//.test(exec)) {
    step('GitHub: config.json', function () { return ghPut_('config.json', b64Text_(JSON.stringify({ apiUrl: exec }, null, 2) + '\n'), 'SHADOW OPS: ลิงก์เว็บแอป'); });
  }
  if (pkg.files['version.json']) step('GitHub: version.json', function () { return ghPut_('version.json', toB64('version.json'), msg); });
  try { BOOT.clearCache(); } catch (e) { /* ไม่เป็นไร */ }
  withLock_(function () { putSetting_('lastUpdate', pkg.version + ' · ' + now_()); });
  return { steps: steps, version: pkg.version };
}


return { doGet: doGet, doPost: doPost, api: api_, setup: setup, accessKey: accessKey_, getAll: getAll, testGetAll: testGetAll };
