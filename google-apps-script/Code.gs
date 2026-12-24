/**
 * ระบบสอบสวนการระบาด (Outbreak Investigation System)
 * Google Apps Script — ฐานข้อมูลกลางบน Google Sheets
 *
 * ชีตที่ใช้ (สร้างอัตโนมัติถ้ายังไม่มี):
 *   1) "ข้อมูลแบบสอบถาม"      — เก็บคำตอบทุกฉบับ (1 แถวต่อ 1 การบันทึก)
 *   2) "การจัดการแบบสอบถาม"   — เก็บโครงสร้างแบบสอบถาม (schema) ที่แอดมินแก้ผ่านหน้าเว็บ
 *
 * วิธี deploy อยู่ในไฟล์ README.md
 */

var SHEET_DATA = 'ข้อมูลแบบสอบถาม';
var SHEET_SCHEMA = 'การจัดการแบบสอบถาม';      // เก็บ JSON สำรอง (A2)
var SHEET_STRUCT = 'โครงสร้างแบบสอบถาม';      // ตารางแก้ไขคำถามแบบมือ (source of truth)
var META_COLS = ['เวลาบันทึก', 'id', 'ประเภท', 'ชื่อ-สกุล', 'HN', 'กลุ่ม/ตำแหน่ง', 'สถานะ', 'เหตุการณ์'];
var SHEET_EVENTS = 'เหตุการณ์';   // ทะเบียนเหตุการณ์สอบสวน (แยกข้อมูลตามเหตุการณ์/หน่วย)
// คอลัมน์ผลตรวจทางห้องปฏิบัติการ (แอดมินบันทึกรายคน) — วางก่อน _JSON
var LAB_COLS = [['cxr', 'Chest X-ray'], ['afb', 'Sputum AFB'], ['tst', 'TST'], ['lab', 'LAB'], ['igra', 'IGRA']];

// ★ ถ้าสคริปต์ไม่ได้ผูกกับชีต (สร้างแบบ standalone) ให้วาง ID ของ Google Sheet ที่นี่
//   ID คือส่วนระหว่าง /d/ กับ /edit ใน URL ของชีต เช่น
//   https://docs.google.com/spreadsheets/d/1AbCdEfGhIjK.../edit  ->  '1AbCdEfGhIjK...'
var SPREADSHEET_ID = '1-vvdG18uzzn9EQgSAnQ1G4aCLdUvNIQA6deWZrk92EI';

/* ---------------- HTTP entry points ---------------- */

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || 'load';
  var out;
  if (action === 'load') out = { schema: readSchema(), records: readRecords(), settings: readSettings(), roster: readRoster(), logo: readLogo(), labOptions: readLabOptions(), accounts: readAccounts(), events: readEvents() };
  else out = { error: 'unknown action' };

  // รองรับ JSONP (เรียกจากเว็บสถิตข้ามโดเมนได้ ผ่าน callback)
  var callback = e && e.parameter && e.parameter.callback;
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + JSON.stringify(out) + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json(out);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000); // กันการเขียนพร้อมกันจากหลายเครื่อง
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.action === 'submit') { appendRecord(body.record); return json({ ok: true }); }
    if (body.action === 'saveSchema') { writeSchema(body.schema); return json({ ok: true }); }
    if (body.action === 'delete') { deleteRecord(body.id); return json({ ok: true }); }
    if (body.action === 'saveSettings') { writeSettings(body.settings); return json({ ok: true }); }
    if (body.action === 'saveEvents') { writeEvents(body.events); return json({ ok: true }); }
    return json({ error: 'unknown action' });
  } catch (err) {
    return json({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- helpers ---------------- */

function ss() {
  var s = SpreadsheetApp.getActiveSpreadsheet();
  if (!s && SPREADSHEET_ID) s = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!s) throw new Error('ไม่พบสเปรดชีต: ให้เปิด Apps Script ผ่านเมนู "ส่วนขยาย → Apps Script" ของชีต หรือกรอก SPREADSHEET_ID ในโค้ด');
  return s;
}

function getSheet(name) {
  var s = ss().getSheetByName(name);
  if (!s) s = ss().insertSheet(name);
  return s;
}

/* ---------------- SCHEMA (แท็บการจัดการแบบสอบถาม) ---------------- */

// อ่าน schema: ให้ความสำคัญกับตาราง "โครงสร้างแบบสอบถาม" ก่อน ถ้าไม่มีจึงใช้ JSON สำรอง
function readSchema() {
  var s = readSchemaFromStruct();
  if (s) return s;
  var sh = getSheet(SHEET_SCHEMA);
  var v = sh.getRange(2, 1).getValue();
  if (!v) return null;
  try { return JSON.parse(v); } catch (e) { return null; }
}

// เขียน schema: เก็บ JSON สำรอง + สร้างตารางแก้ไขให้ตรงกัน
function writeSchema(schema) {
  var sh = getSheet(SHEET_SCHEMA);
  sh.getRange(1, 1).setValue('SCHEMA_JSON (สำรอง) — แก้แบบสอบถามได้ที่แท็บ "โครงสร้างแบบสอบถาม" หรือหน้าแอดมินของเว็บแอป');
  sh.getRange(2, 1).setValue(JSON.stringify(schema));
  writeSchemaToStruct(schema);
}

var STRUCT_HEADER = ['แบบฟอร์ม', 'ส่วนที่', 'หัวข้อส่วน', 'ไอคอน', 'รหัสข้อ', 'คำถาม', 'ชนิด', 'บังคับตอบ', 'ตัวเลือก (บรรทัดละ 1)', 'ค่าตายตัว'];

// สร้าง/อัปเดตตารางโครงสร้างจาก schema
function writeSchemaToStruct(schema) {
  var sh = ss().getSheetByName(SHEET_STRUCT) || ss().insertSheet(SHEET_STRUCT);
  sh.clearContents();
  var rows = [STRUCT_HEADER];
  ['staff', 'patient'].forEach(function (form) {
    var secs = (schema[form] && schema[form].sections) ? schema[form].sections : [];
    secs.forEach(function (sec, si) {
      sec.fields.forEach(function (f) {
        var opt = '';
        if (f.type === 'select' || f.type === 'radio' || f.type === 'checkbox') opt = (f.options || []).join('\n');
        else if (f.type === 'contactlog' || f.type === 'contactpattern') opt = JSON.stringify({ contactOptions: f.contactOptions || {}, contactLabels: f.contactLabels || {} });
        rows.push([form, si + 1, sec.title || '', sec.icon || '', f.id, f.label || '', f.type || 'text', !!f.required, opt, (f.fixed !== undefined ? f.fixed : '')]);
      });
    });
  });
  sh.getRange(1, 1, rows.length, STRUCT_HEADER.length).setValues(rows);
  sh.getRange(1, 1, 1, STRUCT_HEADER.length).setFontWeight('bold');
  sh.setFrozenRows(1);
}

// อ่าน schema จากตารางโครงสร้าง (คืน null ถ้ายังไม่มีข้อมูล)
function readSchemaFromStruct() {
  var sh = ss().getSheetByName(SHEET_STRUCT);
  if (!sh) return null;
  var last = sh.getLastRow();
  if (last < 2) return null;
  var vals = sh.getRange(2, 1, last - 1, STRUCT_HEADER.length).getValues();
  var schema = { staff: { sections: [] }, patient: { sections: [] } };
  var secMap = {};
  var hasOpts = { select: 1, radio: 1, checkbox: 1 };
  vals.forEach(function (r) {
    var form = String(r[0] || '').trim();
    if (form !== 'staff' && form !== 'patient') return;
    var secNo = String(r[1] || '').trim();
    var secTitle = String(r[2] || '').trim();
    var icon = String(r[3] || '').trim();
    var fid = String(r[4] || '').trim();
    var label = String(r[5] || '').trim();
    var type = String(r[6] || 'text').trim();
    var reqv = r[7];
    var required = (reqv === true || String(reqv).toLowerCase() === 'true' || String(reqv) === 'ใช่' || String(reqv) === '1');
    var optRaw = r[8];
    var fixed = (r[9] === null || r[9] === undefined) ? '' : String(r[9]);
    if (!fid || !label) return;
    var key = form + '#' + (secNo || secTitle);
    var sec = secMap[key];
    if (!sec) {
      sec = { id: 's' + (schema[form].sections.length + 1), title: secTitle, icon: icon || 'chevron-right', fields: [] };
      secMap[key] = sec;
      schema[form].sections.push(sec);
    }
    var field = { id: fid, label: label, type: type };
    if (required) field.required = true;
    if (hasOpts[type]) {
      field.options = String(optRaw || '').split(/\r?\n|\|/).map(function (s) { return s.trim(); }).filter(function (s) { return s; });
    } else if (type === 'contactlog' || type === 'contactpattern') {
      try { var o = JSON.parse(String(optRaw || '{}')); if (o.contactOptions) field.contactOptions = o.contactOptions; if (o.contactLabels) field.contactLabels = o.contactLabels; } catch (e) {}
    }
    if (fixed !== '') field.fixed = fixed;
    sec.fields.push(field);
  });
  if (schema.staff.sections.length === 0 && schema.patient.sections.length === 0) return null;
  return schema;
}

/* ---------------- SETTINGS (เก็บใน SHEET_SCHEMA เซลล์ A4) ---------------- */
var SHEET_REPNOTE = 'หมายเหตุรายงาน'; // แท็บอ่าน/แก้ไขข้อความในรายงานสรุปได้จากในชีต

function readSettings() {
  var sh = getSheet(SHEET_SCHEMA);
  var v = sh.getRange(4, 1).getValue();
  var obj = {};
  if (v) { try { obj = JSON.parse(v); } catch (e) { obj = {}; } }
  // ★ ให้ข้อความรายงาน (ผลการวิเคราะห์ / ข้อเสนอแนะ) ที่แก้ในแท็บ "หมายเหตุรายงาน" มีผลด้วย
  var rn = ss().getSheetByName(SHEET_REPNOTE);
  if (rn && rn.getLastRow() >= 3) {
    var risk = String(rn.getRange(2, 2).getValue() || '');
    var manage = String(rn.getRange(3, 2).getValue() || '');
    if (risk !== '' || manage !== '') {
      obj.reportNotes = obj.reportNotes || {};
      obj.reportNotes.risk = risk;
      obj.reportNotes.manage = manage;
    }
  }
  return obj;
}
function writeSettings(obj) {
  var sh = getSheet(SHEET_SCHEMA);
  sh.getRange(3, 1).setValue('SETTINGS_JSON (การตั้งค่าเมนู ฯลฯ — จัดการผ่านหน้าแอดมิน)');
  sh.getRange(4, 1).setValue(JSON.stringify(obj || {}));
  // เขียนสำเนาข้อความรายงานลงแท็บที่อ่าน/แก้ไขง่ายในชีต
  writeReportNoteTab(obj);
}
// สร้าง/อัปเดตแท็บ "หมายเหตุรายงาน" ให้แก้ไขข้อความรายงานได้จากในชีตโดยตรง
function writeReportNoteTab(obj) {
  var rn = (obj && obj.reportNotes) ? obj.reportNotes : {};
  var sh = ss().getSheetByName(SHEET_REPNOTE) || ss().insertSheet(SHEET_REPNOTE);
  sh.getRange(1, 1, 1, 2).setValues([['หัวข้อ', 'ข้อความ (แก้ไขได้ที่นี่ หรือที่ปุ่ม Comment ในเว็บ)']]);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold');
  sh.getRange(2, 1).setValue('ผลการวิเคราะห์ความเสี่ยง');
  sh.getRange(2, 2).setValue(String(rn.risk || ''));
  sh.getRange(3, 1).setValue('ข้อเสนอแนะและการจัดการ');
  sh.getRange(3, 2).setValue(String(rn.manage || ''));
  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 620);
  sh.getRange(2, 2, 2, 1).setWrap(true);
  sh.setFrozenRows(1);
}

/* ---------------- EVENTS (เหตุการณ์สอบสวน — แยกข้อมูลตามหน่วย) ---------------- */
// อ่านทะเบียนเหตุการณ์ จากแท็บ "เหตุการณ์" (สร้างพร้อม seed "ห้องผ่าตัด" ถ้ายังไม่มี)
// คืน [{ name, place, start, status }]
function readEvents() {
  var sh = ss().getSheetByName(SHEET_EVENTS);
  if (!sh) {
    sh = ss().insertSheet(SHEET_EVENTS);
    sh.getRange(1, 1, 1, 4).setValues([['ชื่อเหตุการณ์', 'หน่วยงาน/สถานที่', 'วันที่เริ่ม', 'สถานะ (เปิด/ปิด)']]).setFontWeight('bold');
    sh.getRange(2, 1, 1, 4).setValues([['ห้องผ่าตัด', 'ห้องผ่าตัด', '', 'เปิด']]);
    sh.setColumnWidth(1, 240); sh.setColumnWidth(2, 200);
    sh.setFrozenRows(1);
  }
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, 4).getValues();
  var out = [];
  vals.forEach(function (r) {
    var nm = String(r[0] == null ? '' : r[0]).trim();
    if (!nm) return;
    out.push({ name: nm, place: String(r[1] || '').trim(), start: String(r[2] || '').trim(), status: String(r[3] || 'เปิด').trim() || 'เปิด' });
  });
  return out;
}
// เขียนทับทะเบียนเหตุการณ์ทั้งหมด (จากหน้าแอดมิน)
function writeEvents(events) {
  var sh = ss().getSheetByName(SHEET_EVENTS) || ss().insertSheet(SHEET_EVENTS);
  sh.clearContents();
  sh.getRange(1, 1, 1, 4).setValues([['ชื่อเหตุการณ์', 'หน่วยงาน/สถานที่', 'วันที่เริ่ม', 'สถานะ (เปิด/ปิด)']]).setFontWeight('bold');
  sh.setFrozenRows(1);
  var list = (events && events.length) ? events : [{ name: 'ห้องผ่าตัด', place: 'ห้องผ่าตัด', start: '', status: 'เปิด' }];
  var rows = list.map(function (e) { return [String(e.name || '').trim(), String(e.place || '').trim(), String(e.start || '').trim(), String(e.status || 'เปิด').trim() || 'เปิด']; })
    .filter(function (r) { return r[0]; });
  if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);
}

// ★ ปลอดภัย: แท็กเฉพาะ "เรคคอร์ด" ที่ยังไม่มีเหตุการณ์ ให้เป็น place ที่ระบุ
//   (ไม่แตะทะเบียนเจ้าหน้าที่ / ทะเบียนเหตุการณ์ / settings — จึงไม่ทำให้หน่วยอื่นเพี้ยน)
//   ใช้สำหรับ "ข้อมูลเก่าห้องผ่าตัด" ที่ยังไม่มีแท็กเหตุการณ์ ให้โผล่เมื่อเลือกห้องผ่าตัด
function backfillRecordsEvent(place) {
  place = place || 'ห้องผ่าตัด';
  var ui = null; try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  var sh = ss().getSheetByName(SHEET_DATA);
  if (!sh) { if (ui) ui.alert('ไม่พบแท็บ "' + SHEET_DATA + '"'); return 0; }
  var last = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (last < 2) { if (ui) ui.alert('ยังไม่มีข้อมูล'); return 0; }
  var vals = sh.getRange(1, 1, last, lastCol).getValues();
  var header = vals[0], jsonIdx = -1, evIdx = -1;
  for (var i = 0; i < header.length; i++) {
    var h = String(header[i] == null ? '' : header[i]).replace(/\s+/g, '');
    if (h === '_JSON') jsonIdx = i;
    if (String(header[i]).trim() === 'เหตุการณ์') evIdx = i;
  }
  if (jsonIdx < 0) { if (ui) ui.alert('ไม่พบคอลัมน์ _JSON'); return 0; }
  var changed = 0;
  for (var r = 1; r < vals.length; r++) {
    var js = vals[r][jsonIdx]; if (!js) continue;
    var o; try { o = JSON.parse(js); } catch (e2) { continue; }
    if (!o.event) { o.event = place; vals[r][jsonIdx] = JSON.stringify(o); if (evIdx >= 0) vals[r][evIdx] = place; changed++; }
  }
  sh.getRange(1, 1, vals.length, lastCol).setValues(vals);
  if (ui) ui.alert('แท็กข้อมูลเก่าที่ยังไม่มีเหตุการณ์ → "' + place + '" จำนวน ' + changed + ' รายการ\n\nรีเฟรชหน้าเว็บเพื่อดูผล (เลือกเหตุการณ์ที่มี place = "' + place + '")');
  return changed;
}
function backfillRecordsEventOR() { backfillRecordsEvent('ห้องผ่าตัด'); }

// Backfill: เติมแท็ก "เหตุการณ์" ให้เรคคอร์ดเก่าที่ยังไม่มี (ค่าเริ่มต้น "ห้องผ่าตัด")
// รันครั้งเดียวจากเมนู/เอดิเตอร์ หลังอัปโค้ดใหม่ — ของเก่าจะเข้าเหตุการณ์ "ห้องผ่าตัด"
function backfillEvent(name) {
  name = name || 'ห้องผ่าตัด';
  var ui = null; try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  var schema = readSchema() || { staff: { sections: [] }, patient: { sections: [] } };
  var cols = fieldLabels(schema);
  var sh = getSheet(SHEET_DATA);
  ensureHeader(sh, cols); // ให้มีคอลัมน์ "เหตุการณ์" + สร้างแถวใหม่จาก _JSON
  var last = sh.getLastRow(), lastCol = sh.getLastColumn();
  var changed = 0;
  if (last >= 2) {
    var header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    var jsonIdx = -1, evIdx = -1;
    for (var i = 0; i < header.length; i++) {
      var h = String(header[i] == null ? '' : header[i]).replace(/\s+/g, '');
      if (h === '_JSON') jsonIdx = i;
      if (String(header[i]).trim() === 'เหตุการณ์') evIdx = i;
    }
    if (jsonIdx >= 0) {
      var block = sh.getRange(2, 1, last - 1, lastCol).getValues();
      for (var r = 0; r < block.length; r++) {
        var js = block[r][jsonIdx];
        if (!js) continue;
        var o; try { o = JSON.parse(js); } catch (e2) { continue; }
        if (!o.event) { o.event = name; block[r][jsonIdx] = JSON.stringify(o); if (evIdx >= 0) block[r][evIdx] = name; changed++; }
      }
      sh.getRange(2, 1, block.length, lastCol).setValues(block);
    }
  }
  // เติมเหตุการณ์ให้ "ทะเบียนเจ้าหน้าที่ปฏิบัติงาน" (แยกรายเหตุการณ์) — แถวที่เว้นว่างให้เป็น name
  var rosterChanged = backfillRosterEvent_(name);
  // ให้แน่ใจว่าเหตุการณ์นี้มีในทะเบียน
  var evs = readEvents();
  if (!evs.some(function (e) { return e.name === name; })) { evs.unshift({ name: name, place: name, start: '', status: 'เปิด' }); writeEvents(evs); }
  // ตั้งเป็น "เหตุการณ์ที่เปิดรับข้อมูล" ถ้ายังไม่เคยตั้ง (ข้อมูลใหม่จะถูกแท็กเข้าเหตุการณ์นี้)
  var st = readSettings();
  if (!st.activeEvent) { st.activeEvent = name; writeSettings(st); }
  if (ui) ui.alert('Backfill เสร็จ: เติมเหตุการณ์ "' + name + '" ให้เรคคอร์ดเก่า ' + changed + ' รายการ · ทะเบียนเจ้าหน้าที่ ' + rosterChanged + ' รายชื่อ\nและตั้งเป็นเหตุการณ์ที่เปิดรับข้อมูลใหม่แล้ว');
  return changed;
}

// เติมคอลัมน์ "เหตุการณ์" ให้ทะเบียนเจ้าหน้าที่ (แถวที่เว้นว่าง -> name) ; สร้างคอลัมน์ถ้ายังไม่มี
function backfillRosterEvent_(name) {
  var sh = ss().getSheetByName('รายชื่อเจ้าหน้าที่ปฏิบัติงาน');
  if (!sh) return 0;
  var last = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (last < 2 || lastCol < 1) return 0;
  var header = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var cName = -1, cEvent = -1;
  for (var i = 0; i < header.length; i++) {
    var h = String(header[i] || '').replace(/\s+/g, '').trim();
    if (h === 'ชื่อ-สกุล' || h === 'ชื่อ-นามสกุล' || h === 'ชื่อสกุล' || (cName < 0 && h === 'ชื่อ')) cName = i;
    if (h === 'เหตุการณ์' || h.toLowerCase() === 'event') cEvent = i;
  }
  if (cEvent < 0) { // สร้างคอลัมน์ "เหตุการณ์" ต่อท้าย
    cEvent = lastCol;
    sh.getRange(1, cEvent + 1).setValue('เหตุการณ์').setFontWeight('bold');
    lastCol = sh.getLastColumn();
  }
  var block = sh.getRange(2, 1, last - 1, lastCol).getValues();
  var changed = 0;
  for (var r = 0; r < block.length; r++) {
    var nm = cName >= 0 ? String(block[r][cName] || '').trim() : String(block[r][0] || '').trim();
    if (!nm) continue;
    if (!String(block[r][cEvent] || '').trim()) { block[r][cEvent] = name; changed++; }
  }
  sh.getRange(2, 1, block.length, lastCol).setValues(block);
  return changed;
}

/* ---------------- RECORDS (แท็บข้อมูลแบบสอบถาม) ---------------- */

// รวมคอลัมน์คำถามจากทั้งแบบเจ้าหน้าที่และผู้ป่วย (ไม่ซ้ำ id)
function fieldLabels(schema) {
  var cols = [], seen = {};
  ['staff', 'patient'].forEach(function (fk) {
    var secs = (schema[fk] && schema[fk].sections) ? schema[fk].sections : [];
    secs.forEach(function (sec) {
      sec.fields.forEach(function (f) {
        if (!seen[f.id]) { seen[f.id] = true; cols.push({ id: f.id, label: f.label }); }
      });
    });
  });
  return cols;
}

// แปลงคำตอบ (array / บันทึกการสัมผัส) ให้อ่านง่ายในชีต
function flatten(v) {
  if (v == null) return '';
  if (Array.isArray(v)) {
    if (v.length && typeof v[0] === 'object') {
      return v.map(function (e, i) {
        var act = (e.activities && e.activities.length) ? e.activities.join(', ') : '-';
        return 'ครั้งที่ ' + (i + 1) + ': ' + (e.date || '-') +
          ' [กิจกรรม: ' + act + '] (N95: ' + (e.n95 || '-') +
          ', ระยะเวลา: ' + (e.duration || '-') + ', ห้อง: ' + (e.room || '-') + ')';
      }).join(' | ');
    }
    return v.join(', ');
  }
  return String(v);
}

// ให้แถวหัวตารางครบตาม schema (เพิ่ม/ปรับอัตโนมัติเมื่อ schema เปลี่ยน)
// แปลงผลตรวจ 1 test เป็นข้อความ: "ครั้งที่ 1 (วันที่): + | ครั้งที่ 2 ..."
function labText(rounds) {
  if (!rounds || !rounds.length) return '';
  return rounds.map(function (r, i) {
    return 'ครั้งที่ ' + (i + 1) + (r.date ? ' (' + r.date + ')' : '') + ': ' + (r.result || '-');
  }).join(' | ');
}

// สร้างแถวข้อมูล 1 แถวจากเรกคอร์ด (ให้ตรงกับหัวตาราง)
// ts: เวลาบันทึกเดิม (ถ้ามี) ไม่งั้นใช้เวลาปัจจุบัน
function buildDataRow(rec, cols, ts) {
  var ans = rec.answers || {};
  var row = [
    ts || new Date(),
    rec.id || '',
    rec.type === 'patient' ? 'ผู้ป่วย' : 'เจ้าหน้าที่',
    rec.name || '',
    rec.hn || '',
    rec.group || '',
    rec.status || '',
    rec.event || ''
  ];
  cols.forEach(function (c) { row.push(flatten(ans[c.id])); });
  var labs = (rec.labs && typeof rec.labs === 'object') ? rec.labs : {};
  LAB_COLS.forEach(function (c) { row.push(labText(labs[c[0]])); });
  row.push(JSON.stringify(rec)); // เก็บ JSON เต็มไว้ให้เว็บแอปอ่านกลับได้ครบ
  return row;
}

function ensureHeader(sh, cols) {
  var need = META_COLS.concat(cols.map(function (c) { return c.label; }))
    .concat(LAB_COLS.map(function (c) { return c[1]; })).concat(['_JSON']);
  var lastCol = sh.getLastColumn();
  var cur = lastCol > 0 ? sh.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  var ok = cur.length === need.length && need.every(function (h, i) { return cur[i] === h; });
  if (ok) return need;

  // ★ หัวตารางเปลี่ยน (เช่น เพิ่มคอลัมน์) — ต้องย้ายข้อมูลเดิมให้ตรงคอลัมน์ใหม่
  //   โดยอ่าน _JSON ของทุกแถว (ซึ่งเป็นข้อมูลต้นฉบับครบถ้วน) แล้วสร้างแถวใหม่ทั้งหมด
  //   เพื่อกันปัญหาหัวตารางเลื่อนแล้วข้อมูลเก่าอ่านผิดคอลัมน์ (ดูเหมือนข้อมูลหาย)
  var last = sh.getLastRow();
  var rebuilt = [];
  if (last >= 2) {
    var oldData = sh.getRange(2, 1, last - 1, lastCol).getValues();
    oldData.forEach(function (r) {
      // หาเซลล์ที่เป็น JSON เรกคอร์ด (มี "id") โดยไม่อิงตำแหน่งคอลัมน์
      // เพื่อรองรับกรณีหัวตารางเคยเลื่อน/ผสมตำแหน่ง _JSON
      var rec = null;
      for (var c = r.length - 1; c >= 0; c--) {
        var v = r[c];
        if (typeof v === 'string' && v.charAt(0) === '{' && v.indexOf('"id"') >= 0) {
          try { var o = JSON.parse(v); if (o && o.id !== undefined) { rec = o; break; } } catch (e) {}
        }
      }
      if (rec) {
        var ts = (r[0] instanceof Date) ? r[0] : new Date();
        rebuilt.push(buildDataRow(rec, cols, ts));
      }
    });
  }
  // ล้างของเดิมทั้งหมดแล้วเขียนใหม่ให้ตรงหัวตารางใหม่
  sh.clearContents();
  sh.getRange(1, 1, 1, need.length).setValues([need]);
  sh.getRange(1, 1, 1, need.length).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (rebuilt.length) {
    sh.getRange(2, 1, rebuilt.length, need.length).setValues(rebuilt);
  }
  return need;
}

function appendRecord(rec) {
  var schema = readSchema() || { staff: { sections: [] }, patient: { sections: [] } };
  var cols = fieldLabels(schema);
  var sh = getSheet(SHEET_DATA);
  ensureHeader(sh, cols);
  var row = buildDataRow(rec, cols, new Date());
  // Upsert: ถ้ามีแถว id เดิมอยู่แล้ว (กรณีแก้ไข) ให้เขียนทับแถวนั้นแบบ atomic
  // แทนการลบก่อนแล้วเพิ่มใหม่ ป้องกันข้อมูลหายถ้าการเพิ่มไม่สำเร็จ
  var existRow = -1;
  if (rec.id) {
    var last = sh.getLastRow();
    if (last >= 2) {
      var idVals = sh.getRange(2, 2, last - 1, 1).getValues(); // คอลัมน์ B = id
      for (var i = 0; i < idVals.length; i++) {
        if (String(idVals[i][0]) === String(rec.id)) { existRow = i + 2; break; }
      }
    }
  }
  if (existRow > 0) {
    sh.getRange(existRow, 1, 1, row.length).setValues([row]);
  } else {
    sh.appendRow(row);
  }
}

function deleteRecord(id) {
  if (!id) return;
  var sh = getSheet(SHEET_DATA);
  var last = sh.getLastRow();
  if (last < 2) return;
  var idVals = sh.getRange(2, 2, last - 1, 1).getValues(); // คอลัมน์ B = id
  for (var i = idVals.length - 1; i >= 0; i--) {
    if (String(idVals[i][0]) === String(id)) sh.deleteRow(i + 2);
  }
}

function readRecords() {
  var sh = getSheet(SHEET_DATA);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var lastCol = sh.getLastColumn();
  // อ่าน _JSON แบบทนทาน: หาเซลล์ที่เป็น JSON เรกคอร์ด (มี "id") ในแต่ละแถว
  // โดยไม่อิงตำแหน่งคอลัมน์ ป้องกันปัญหาหัวตารางเลื่อนแล้วอ่านผิดคอลัมน์
  var data = sh.getRange(2, 1, last - 1, lastCol).getValues();
  var out = [];
  data.forEach(function (r) {
    for (var c = r.length - 1; c >= 0; c--) {
      var v = r[c];
      if (typeof v === 'string' && v.charAt(0) === '{' && v.indexOf('"id"') >= 0) {
        try { var o = JSON.parse(v); if (o && o.id !== undefined) { out.push(o); break; } } catch (e) {}
      }
    }
  });
  return out.reverse(); // ล่าสุดอยู่บนสุด
}

// อ่านทะเบียนเจ้าหน้าที่ปฏิบัติงานจริง (สำหรับคำนวณอัตราการตอบแบบสอบถาม)
function readRoster() {
  var sh = ss().getSheetByName('รายชื่อเจ้าหน้าที่ปฏิบัติงาน');
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getDataRange().getValues();
  var h = vals[0];
  function find(names) {
    for (var i = 0; i < h.length; i++) {
      var hh = String(h[i] || '').replace(/\s+/g, '').trim();
      for (var j = 0; j < names.length; j++) if (hh === names[j]) return i;
    }
    return -1;
  }
  var cName = find(['ชื่อ-สกุล', 'ชื่อ-นามสกุล', 'ชื่อสกุล']);
  var cFirst = find(['ชื่อ']), cLast = find(['นามสกุล', 'สกุล']);
  var cPre = find(['คำนำหน้า']), cPos = find(['ตำแหน่ง', 'ตำแหน่งการพยาบาล']);
  var cUnit = find(['หน่วยงาน', 'หน่วย']);
  var cStatus = find(['status', 'สถานะ', 'สถานะการปฏิบัติงาน']);
  var cEvent = find(['เหตุการณ์', 'event']);   // ทะเบียนรายเหตุการณ์ (แยกตามหน่วย)
  var cHn = find(['HN', 'เลขHN', 'หมายเลขHN']);
  var cCxr = find(['ChestX-ray', 'Chestxray', 'CXR', 'เอกซเรย์ปอด', 'เอกซเรย์ทรวงอก']);
  var out = [];
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var name = cName >= 0 ? String(row[cName] || '') :
      (String(cFirst >= 0 ? row[cFirst] : '') + ' ' + String(cLast >= 0 ? row[cLast] : ''));
    name = name.replace(/\s+/g, ' ').trim();
    if (!name) continue;
    var evUnit = cUnit >= 0 ? String(row[cUnit] || '').trim() : '';
    var evCol = cEvent >= 0 ? String(row[cEvent] || '').trim() : '';
    out.push({
      prefix: cPre >= 0 ? String(row[cPre] || '').trim() : '',
      name: name,
      position: cPos >= 0 ? String(row[cPos] || '').trim() : '',
      unit: evUnit,
      status: cStatus >= 0 ? String(row[cStatus] || '').trim() : '',
      hn: cHn >= 0 ? String(row[cHn] || '').trim() : '',
      cxr: cCxr >= 0 ? String(row[cCxr] || '').trim() : '',   // ผล Chest X-ray จากตรวจสุขภาพ (แสดงก่อนตอบได้)
      // เหตุการณ์ของทะเบียน = คอลัมน์ "เหตุการณ์" ถ้ามี ไม่งั้นอิง "หน่วย" (แยกข้อมูลตามหน่วยอัตโนมัติ)
      event: evCol || evUnit
    });
  }
  return out;
}

// อ่านแท็บ "logo-" (คอลัมน์ code, name) — ใช้เป็นตัวเลือกโลโก้หัวรายงาน + ผู้ลงนาม
function readLogo() {
  var sheets = ss().getSheets();
  var sh = null;
  for (var i = 0; i < sheets.length; i++) {
    var nm = String(sheets[i].getName() || '').replace(/\s+/g, '').toLowerCase();
    if (nm === 'logo-' || nm === 'logo' || nm.indexOf('logo') === 0) { sh = sheets[i]; break; }
  }
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getDataRange().getValues();
  var h = vals[0];
  function find(names) {
    for (var i = 0; i < h.length; i++) {
      var hh = String(h[i] || '').replace(/\s+/g, '').toLowerCase().trim();
      for (var j = 0; j < names.length; j++) if (hh === names[j]) return i;
    }
    return -1;
  }
  var cCode = find(['code', 'รหัส']);
  var cName = find(['name', 'ชื่อ', 'ชื่อ-สกุล', 'ชื่อหน่วยงาน']);
  var cPos = find(['ตำแหน่ง', 'position']);
  var cGroup = find(['กลุ่มงาน', 'กลุ่ม', 'group']);
  var cLink = find(['link', 'ลิงก์', 'ลิงค์']);
  var out = [];
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var code = cCode >= 0 ? String(row[cCode] || '').trim() : '';
    var name = cName >= 0 ? String(row[cName] || '').trim() : String(row[0] || '').trim();
    if (!code && !name) continue;
    out.push({
      code: code, name: name,
      position: cPos >= 0 ? String(row[cPos] || '').trim() : '',
      group: cGroup >= 0 ? String(row[cGroup] || '').trim() : '',
      link: cLink >= 0 ? String(row[cLink] || '').trim() : ''
    });
  }
  return out;
}

// อ่านบัญชีผู้ดูแลจากแท็บ "ผู้ใช้งาน" (จัดการชื่อผู้ใช้/รหัสผ่าน/สิทธิ์ในชีตได้เอง)
// คอลัมน์: ชื่อผู้ใช้ | รหัสผ่าน | สิทธิ์ (admin/แก้ไข = จัดการได้ ; view/ดู = ดูอย่างเดียว) | ชื่อ (ไม่บังคับ)
// คืน [{ user, pass, role, name }] ; role = 'admin' | 'view'
function readAccounts() {
  var name = 'ผู้ใช้งาน';
  var sh = ss().getSheetByName(name);
  if (!sh) {
    // สร้างแท็บพร้อมตัวอย่าง 2 บัญชี (แก้ไขในชีตได้ทันที)
    sh = ss().insertSheet(name);
    sh.getRange(1, 1, 1, 4).setValues([['ชื่อผู้ใช้', 'รหัสผ่าน', 'สิทธิ์ (admin/view)', 'ชื่อ-สกุล (ไม่บังคับ)']]).setFontWeight('bold');
    sh.getRange(2, 1, 2, 4).setValues([
      ['icn', '10725', 'admin', 'ผู้ดูแลระบบ'],
      ['view', '1234', 'view', 'ผู้ดูอย่างเดียว']
    ]);
    sh.setFrozenRows(1);
  }
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getDataRange().getValues();
  var h = vals[0];
  var norm = function (s) { return String(s == null ? '' : s).replace(/\s+/g, '').toLowerCase().trim(); };
  function find(names) {
    for (var i = 0; i < h.length; i++) { var hh = norm(h[i]); for (var j = 0; j < names.length; j++) if (hh === names[j] || hh.indexOf(names[j]) >= 0) return i; }
    return -1;
  }
  var cUser = find(['ชื่อผู้ใช้', 'user', 'username', 'ผู้ใช้']);
  var cPass = find(['รหัสผ่าน', 'pass', 'password', 'รหัส']);
  var cRole = find(['สิทธิ์', 'role', 'บทบาท']);
  var cName = find(['ชื่อ-สกุล', 'ชื่อ', 'name']);
  if (cUser < 0) cUser = 0;
  if (cPass < 0) cPass = 1;
  var out = [];
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var u = String(row[cUser] == null ? '' : row[cUser]).trim();
    var p = String(row[cPass] == null ? '' : row[cPass]).trim();
    if (!u) continue;
    var roleRaw = cRole >= 0 ? norm(row[cRole]) : '';
    var role = (roleRaw === 'admin' || roleRaw === 'แก้ไข' || roleRaw === 'เต็ม' || roleRaw === 'manage') ? 'admin'
      : (roleRaw === 'view' || roleRaw === 'ดู' || roleRaw === 'ดูอย่างเดียว' || roleRaw === 'readonly' || roleRaw === 'read') ? 'view'
      : (roleRaw ? 'view' : 'admin'); // ไม่ระบุสิทธิ์ = admin (เข้ากันได้กับของเดิม), ระบุอย่างอื่น = ดูอย่างเดียว
    out.push({ user: u, pass: p, role: role, name: cName >= 0 ? String(row[cName] || '').trim() : '' });
  }
  return out;
}

// อ่านตัวเลือกผลตรวจแยกตามรายการ จากแท็บ "ตัวเลือกผลตรวจ" (A=รายการ, B=ตัวเลือก)
// คืน { cxr:[...], afb:[...], tst:[...], lab:[...] } ให้เว็บใช้ทำดรอปดาวน์
function readLabOptions() {
  var defs = [['cxr', 'Chest X-ray'], ['afb', 'Sputum AFB'], ['tst', 'TST'], ['lab', 'LAB'], ['igra', 'IGRA']];
  var DEFAULT = ['+', '-', 'na'];
  var res = { cxr: [], afb: [], tst: [], lab: [], igra: [] };
  var sh = ss().getSheetByName('ตัวเลือกผลตรวจ');
  var norm = function (s) { return String(s == null ? '' : s).replace(/\s+/g, '').toLowerCase().trim(); };
  var keyOf = function (name) {
    var n = norm(name);
    if (!n || n === 'ทั้งหมด' || n === 'ทุกรายการ' || n === 'all' || n === 'หัวข้อ') return '*';
    for (var i = 0; i < defs.length; i++) { var dn = norm(defs[i][1]); if (n === dn || n.indexOf(dn) >= 0) return defs[i][0]; }
    return '*';
  };
  var globalOpts = [];
  if (sh && sh.getLastRow() >= 2) {
    var lastCol = Math.max(2, sh.getLastColumn());
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, lastCol).getValues();
    var hasB = false;
    for (var t = 0; t < vals.length; t++) if (String(vals[t][1] == null ? '' : vals[t][1]).trim()) { hasB = true; break; }
    vals.forEach(function (r) {
      if (hasB) {
        var opt = String(r[1] == null ? '' : r[1]).trim();
        if (!opt) return;
        var k = keyOf(r[0]);
        if (k === '*') { if (globalOpts.indexOf(opt) < 0) globalOpts.push(opt); }
        else if (res[k].indexOf(opt) < 0) res[k].push(opt);
      } else {
        var v = String(r[0] == null ? '' : r[0]).trim();
        if (v && globalOpts.indexOf(v) < 0) globalOpts.push(v);
      }
    });
  }
  defs.forEach(function (d) {
    if (!res[d[0]].length) res[d[0]] = (globalOpts.length ? globalOpts.slice() : DEFAULT.slice());
    else globalOpts.forEach(function (g) { if (res[d[0]].indexOf(g) < 0) res[d[0]].push(g); });
  });
  return res;
}
