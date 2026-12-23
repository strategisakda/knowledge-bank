/**
 * ระบบหลังบ้าน Knowledge Bank (ผูกกับ Google Sheet)
 * ตั้งรหัสผ่าน: การตั้งค่าโปรเจ็กต์ > คุณสมบัติของสคริปต์ > ADMIN_PASSWORD
 */
var HEAD = ['section', 'group', 'title', 'url'];
var SECTIONS = ['courses', 'library', 'videos', 'pods'];

function doGet() {
  return json_({ ok: true, version: version_(), rows: readRows_() });
}

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var err = checkPassword_(req.password);
    if (err) return json_({ ok: false, error: err });
    if (req.action === 'login') return json_({ ok: true, version: version_(), rows: readRows_() });
    if (req.action === 'save') return save_(req);
    return json_({ ok: false, error: 'ไม่รู้จักคำสั่ง' });
  } catch (x) {
    return json_({ ok: false, error: 'เกิดข้อผิดพลาด: ' + x.message });
  }
}

function checkPassword_(password) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real) return 'ยังไม่ได้ตั้งรหัสผ่านในระบบ';
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= 10) return 'ใส่รหัสผิดหลายครั้ง กรุณารอ 10 นาที';
  if (password !== real) {
    cache.put('fails', String(fails + 1), 600);
    return 'รหัสผ่านไม่ถูกต้อง';
  }
  return '';
}

function save_(req) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (req.version !== version_()) return json_({ ok: false, error: 'มีคนอื่นบันทึกไปก่อน กรุณาโหลดหน้าใหม่แล้วแก้อีกครั้ง' });
    var rows = clean_(req.rows);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = sheet_();
    // สำรองข้อมูลเดิมไว้ก่อนเขียนทับ
    var old = readRows_();
    if (old.length) write_(ss.getSheetByName('backup') || ss.insertSheet('backup'), old);
    write_(sh, rows);
    PropertiesService.getScriptProperties().setProperty('VERSION', String(version_() + 1));
    return json_({ ok: true, version: version_(), rows: rows });
  } finally {
    lock.releaseLock();
  }
}

function clean_(rows) {
  if (!Array.isArray(rows) || !rows.length || rows.length > 1000) throw new Error('ข้อมูลไม่ถูกต้อง');
  return rows.map(function (r) {
    var row = [0, 1, 2, 3].map(function (i) { return String(r[i] || '').slice(0, 500).trim(); });
    if (SECTIONS.indexOf(row[0]) < 0) throw new Error('หมวดไม่ถูกต้อง');
    if (row[3] && !/^https?:\/\//i.test(row[3])) throw new Error('ลิงก์ต้องขึ้นต้นด้วย http');
    return row;
  });
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('data') || ss.insertSheet('data');
}

function write_(sh, rows) {
  sh.clearContents();
  var all = [HEAD].concat(rows);
  // เก็บเป็นข้อความล้วน กันไม่ให้ค่าที่ขึ้นต้นด้วย = กลายเป็นสูตร
  sh.getRange(1, 1, all.length, 4).setNumberFormat('@').setValues(all);
}

function readRows_() {
  var v = sheet_().getDataRange().getValues();
  return v.slice(1).filter(function (r) { return r[0]; }).map(function (r) { return r.slice(0, 4).map(String); });
}

function version_() {
  return Number(PropertiesService.getScriptProperties().getProperty('VERSION') || 0);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
