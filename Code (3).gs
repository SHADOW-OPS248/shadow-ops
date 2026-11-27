/**
 * SHADOW OPS — ตัวเปิดระบบ (Code.gs)
 * วางไฟล์นี้ใน Apps Script ครั้งเดียว ไม่ต้องแก้อีก
 * โค้ดจริงของระบบ (server.js) และหน้าแอป (index.html) อยู่บน GitHub
 * เวลาอัปเดตเวอร์ชันจากหน้า ⚙ ระบบ ไฟล์บน GitHub จะเปลี่ยน แล้วตัวเปิดระบบนี้จะโหลดของใหม่เองภายใน 2–3 นาที
 */

/** รหัสเข้าใช้แอป: เปลี่ยนได้ที่บรรทัดนี้ (อยู่ในเครื่องหมาย ' ') แล้วทำเวอร์ชันใหม่ของเว็บแอป */
const ACCESS_CODE = 'tos248';

/** บัญชีและที่เก็บไฟล์บน GitHub */
const GITHUB_OWNER = 'SHADOW-OPS248';
const GITHUB_REPO = 'shadow-ops';

const BOOT_VERSION = '2';

/** ▶ กด "เรียกใช้" ที่ฟังก์ชันนี้: เตรียมระบบ แสดงรหัสเข้าใช้ และตรวจว่าโหลดโค้ดจาก GitHub ได้ */
function ดูรหัสเข้าใช้() {
  clearCache_();
  const m = mod_();
  m.setup();
  Logger.log('========================================');
  Logger.log('รหัสเข้าใช้แอปของคุณคือ  ' + m.accessKey());
  Logger.log('โค้ดเซิร์ฟเวอร์จาก GitHub: ' + (MOD_SOURCE_ || ''));
  Logger.log('========================================');
}

/** ▶ ถ้าเพิ่งอัปเดตแล้วอยากให้ใช้โค้ดใหม่ทันที ไม่ต้องรอ 2–3 นาที */
function โหลดโค้ดใหม่ทันที() {
  clearCache_();
  mod_();
  Logger.log('โหลดโค้ดใหม่แล้ว: ' + MOD_SOURCE_);
}

/* ---------- ทางเข้าของเว็บแอป ---------- */

function doGet(e) { return mod_().doGet(e); }
function doPost(e) { return mod_().doPost(e); }
function api(fn, args) { return mod_().api(fn, args); }   // หน้าแอปที่เปิดผ่านลิงก์ /exec เรียกผ่านทางนี้

/* ---------- โหลดโค้ดจาก GitHub ---------- */

let MOD_ = null;
let MOD_SOURCE_ = '';

const BOOT_ = {
  ACCESS_CODE: ACCESS_CODE, OWNER: GITHUB_OWNER, REPO: GITHUB_REPO, VERSION: BOOT_VERSION,
  fetchText: function (path) { return fetchText_(path); },
  clearCache: function () { clearCache_(); }
};

function mod_() {
  if (MOD_) return MOD_;
  const src = fetchText_('server.js');
  try {
    MOD_ = new Function('BOOT', src)(BOOT_);
    MOD_SOURCE_ = 'เวอร์ชัน ' + ((src.match(/SERVER_VERSION = '([^']+)'/) || [])[1] || '?');
  } catch (e) {
    // โค้ดใหม่มีปัญหา: กลับไปใช้ฉบับที่ใช้ได้ครั้งล่าสุด
    const good = backupRead_('server.js', true);
    if (!good || good === src) throw e;
    MOD_ = new Function('BOOT', good)(BOOT_);
    MOD_SOURCE_ = 'ฉบับสำรอง (โค้ดใหม่มีข้อผิดพลาด: ' + e.message + ')';
    return MOD_;
  }
  backupWrite_('server.js', src, true);
  return MOD_;
}

function fetchText_(path) {
  const cached = cacheGet_(path);
  if (cached) return cached;
  const bucket = Math.floor(Date.now() / 60000);
  const urls = [
    'https://' + GITHUB_OWNER.toLowerCase() + '.github.io/' + GITHUB_REPO + '/' + path + '?t=' + bucket,
    'https://raw.githubusercontent.com/' + GITHUB_OWNER + '/' + GITHUB_REPO + '/main/' + path + '?t=' + bucket
  ];
  let text = null;
  for (let i = 0; i < urls.length && text === null; i++) {
    try {
      const r = UrlFetchApp.fetch(urls[i], { muteHttpExceptions: true, followRedirects: true });
      if (r.getResponseCode() === 200) text = r.getContentText('UTF-8');
    } catch (e) { /* ลองที่ถัดไป */ }
  }
  if (text === null) {
    const bak = backupRead_(path, false) || backupRead_(path, true);
    if (bak) return bak;
    throw new Error('โหลด ' + path + ' จาก GitHub ไม่ได้ ตรวจว่าอัปโหลดไฟล์และเปิด GitHub Pages แล้ว');
  }
  if (path !== 'server.js') backupWrite_(path, text, false);
  cachePut_(path, text);
  return text;
}

/* ----- แคช 2 นาที (แบ่งเป็นชิ้น เพราะแคชเก็บได้ชิ้นละไม่เกิน 100 KB) ----- */

function cachePut_(path, text) {
  try {
    const c = CacheService.getScriptCache(), size = 20000, parts = {};
    let pos = 0, n = 0;
    while (pos < text.length) {
      let end = Math.min(pos + size, text.length);
      const code = text.charCodeAt(end - 1);
      if (end < text.length && code >= 0xD800 && code <= 0xDBFF) end--;   // ไม่ตัดกลางอีโมจิ
      parts['src:' + path + ':' + n] = text.slice(pos, end);
      pos = end; n++;
    }
    parts['src:' + path + ':n'] = String(n);
    c.putAll(parts, 120);
  } catch (e) { /* แคชไม่ได้ก็โหลดใหม่ทุกครั้ง */ }
}

function cacheGet_(path) {
  try {
    const c = CacheService.getScriptCache();
    const n = Number(c.get('src:' + path + ':n'));
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push('src:' + path + ':' + i);
    const got = c.getAll(keys);
    if (keys.some(function (k) { return got[k] === undefined || got[k] === null; })) return null;
    return keys.map(function (k) { return got[k]; }).join('');
  } catch (e) { return null; }
}

function clearCache_() {
  try {
    const c = CacheService.getScriptCache();
    ['server.js', 'index.html'].forEach(function (p) {
      const n = Number(c.get('src:' + p + ':n')) || 0;
      const keys = ['src:' + p + ':n'];
      for (let i = 0; i < n; i++) keys.push('src:' + p + ':' + i);
      c.removeAll(keys);
    });
  } catch (e) { /* ไม่เป็นไร */ }
  MOD_ = null;
}

/* ----- สำรองไฟล์ที่ใช้ได้ล่าสุดไว้ใน Drive (ใช้ตอน GitHub ล่มหรือโค้ดใหม่มีปัญหา) ----- */

function backupFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('BOOT_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* สร้างใหม่ */ } }
  const f = DriveApp.createFolder('SHADOW OPS - สำรองระบบ');
  props.setProperty('BOOT_FOLDER', f.getId());
  return f;
}

function backupName_(path, good) { return (good ? 'ใช้ได้ล่าสุด - ' : '') + path + '.txt'; }

function backupWrite_(path, text, good) {
  try {
    const props = PropertiesService.getScriptProperties();
    const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8));
    const key = 'H:' + backupName_(path, good);
    if (props.getProperty(key) === hash) return;
    const folder = backupFolder_();
    const it = folder.getFilesByName(backupName_(path, good));
    if (it.hasNext()) it.next().setContent(text);
    else folder.createFile(backupName_(path, good), text, 'text/plain');
    props.setProperty(key, hash);
  } catch (e) { /* สำรองไม่ได้ก็ทำงานต่อ */ }
}

function backupRead_(path, good) {
  try {
    const it = backupFolder_().getFilesByName(backupName_(path, good));
    return it.hasNext() ? it.next().getBlob().getDataAsString('UTF-8') : null;
  } catch (e) { return null; }
}
