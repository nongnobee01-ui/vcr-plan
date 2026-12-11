/**
 * VCR Homework API + แดชบอร์ดโค้ช (หมารอด รันคลับ)
 * - Deployment A (ใครก็ได้): นักวิ่งส่งการบ้าน / ดูคอมเมนต์โค้ช ผ่าน POST JSON
 * - Deployment B (เฉพาะฉัน): หน้าแดชบอร์ดโค้ช
 * ข้อมูลเก็บใน Google Sheet "VCR Homework" (สร้างอัตโนมัติครั้งแรกด้วย setup)
 */
const HW_HEADERS = ['id', 'submitted_at', 'runner_key', 'name', 'date', 'program', 'plan_min', 'plan_km',
  'plan_pace', 'plan_hr', 'km', 'time', 'pace', 'hr_avg', 'hr_max', 'rpe', 'legs', 'note', 'verdict',
  'flags', 'coach_comment', 'commented_at'];

function setup() {
  const p = PropertiesService.getScriptProperties();
  let id = p.getProperty('SHEET_ID');
  if (!id) {
    const ss = SpreadsheetApp.create('VCR Homework — การบ้านนักวิ่ง');
    id = ss.getId();
    p.setProperty('SHEET_ID', id);
    const sh = ss.getSheets()[0];
    sh.setName('Homework');
    sh.getRange(1, 1, 1, HW_HEADERS.length).setValues([HW_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  Logger.log('Sheet: https://docs.google.com/spreadsheets/d/' + id);
  return id;
}

function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID') || setup();
  return SpreadsheetApp.openById(id).getSheetByName('Homework');
}

function isOwner_() {
  const a = Session.getActiveUser().getEmail(), e = Session.getEffectiveUser().getEmail();
  return !!a && a === e;
}

/* ---------- หน้าเว็บ ---------- */
function doGet() {
  if (isOwner_()) {
    return HtmlService.createHtmlOutputFromFile('Dashboard').setTitle('การบ้านนักวิ่ง — แดชบอร์ดโค้ช')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return json_({ ok: true, service: 'VCR Homework API' });
}

/* ---------- API สำหรับนักวิ่ง ---------- */
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (x) { return json_({ ok: false, error: 'bad json' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    if (req.action === 'submit') return json_(submit_(req));
    if (req.action === 'feedback') return json_(feedback_(req));
    return json_({ ok: false, error: 'unknown action' });
  } catch (x) {
    return json_({ ok: false, error: String(x.message || x) });
  } finally { try { lock.releaseLock(); } catch (x) {} }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function clip_(v, n) { return String(v == null ? '' : v).slice(0, n || 200); }
function num_(v) { const n = Number(v); return isFinite(n) ? n : ''; }

function key_(name, pin) {
  name = clip_(name, 60).trim().toLowerCase();
  pin = clip_(pin, 12).trim();
  if (!name || !/^\d{4,8}$/.test(pin)) throw new Error('ต้องมีชื่อ และ PIN ตัวเลข 4–8 หลัก');
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, name + ':' + pin + ':vcr-hw');
  return d.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('').slice(0, 24);
}

function submit_(r) {
  const k = key_(r.name, r.pin), x = r.entry || {};
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(x.date || ''))) throw new Error('วันที่ไม่ถูกต้อง');
  const sh = sheet_();
  if (sh.getLastRow() > 20000) throw new Error('ระบบเต็ม แจ้งโค้ช');
  // ส่งซ้ำวันเดิม = แก้ไขแถวเดิม (คงคอมเมนต์โค้ชไว้)
  const v = sh.getDataRange().getValues();
  let row = -1;
  for (let i = 1; i < v.length; i++) if (v[i][2] === k && String(v[i][4]) === x.date) { row = i + 1; break; }
  const id = row > 0 ? v[row - 1][0] : Utilities.getUuid().slice(0, 8);
  const t_ = function (v, n) { v = clip_(v, n); return v ? "'" + v : ''; }; // เก็บเป็นข้อความ กันชีทแปลง 45:10 เป็นเวลา 45 ชม.
  const out = [id, new Date(), k, clip_(r.name, 60), t_(x.date, 10), clip_(x.program, 80), num_(x.plan_min), num_(x.plan_km),
    t_(x.plan_pace, 12), clip_(x.plan_hr, 20), num_(x.km), t_(x.time, 12), t_(x.pace, 12), num_(x.hr_avg),
    num_(x.hr_max), num_(x.rpe), clip_(x.legs, 12), clip_(x.note, 500), clip_(x.verdict, 40), clip_(x.flags, 400)];
  if (row > 0) sh.getRange(row, 1, 1, out.length).setValues([out]);
  else sh.appendRow(out.concat(['', '']));
  return { ok: true, id: id, updated: row > 0 };
}

function feedback_(r) {
  const k = key_(r.name, r.pin), sh = sheet_(), v = sh.getDataRange().getDisplayValues(), out = [];
  for (let i = 1; i < v.length; i++) if (v[i][2] === k) out.push({ date: v[i][4], comment: v[i][20], at: v[i][21] });
  return { ok: true, items: out };
}

/* ---------- ฟังก์ชันของแดชบอร์ดโค้ช (เรียกได้เฉพาะเจ้าของ) ---------- */
function coachList() {
  if (!isOwner_()) throw new Error('เฉพาะโค้ช');
  const v = sheet_().getDataRange().getDisplayValues();
  const h = v[0];
  return v.slice(1).map(function (r) { const o = {}; h.forEach(function (c, i) { o[c] = r[i]; }); return o; })
    .sort(function (a, b) { return (b.date + b.submitted_at).localeCompare(a.date + a.submitted_at); });
}

function coachComment(id, text) {
  if (!isOwner_()) throw new Error('เฉพาะโค้ช');
  const sh = sheet_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === id) {
    sh.getRange(i + 1, 21, 1, 2).setValues([[clip_(text, 1000), new Date()]]);
    return true;
  }
  throw new Error('ไม่พบรายการ');
}

function sheetUrl() {
  if (!isOwner_()) throw new Error('เฉพาะโค้ช');
  return 'https://docs.google.com/spreadsheets/d/' + PropertiesService.getScriptProperties().getProperty('SHEET_ID');
}
