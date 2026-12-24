/**
 * MergeCXR.gs — ดึงผล Chest X-ray จากแท็บ "รายชื่อเจ้าหน้าที่ปฏิบัติงาน" (ในชีตเดียวกัน)
 *               มาเมิจเข้าเรคคอร์ดในแท็บ "ข้อมูลแบบสอบถาม"
 *
 * ที่มาข้อมูล: แท็บทะเบียนเจ้าหน้าที่มีคอลัมน์ ชื่อ-สกุล (C), HN (G), Chest X-ray (I), วันตรวจ (H)
 * การจับคู่: ใช้ HN ก่อน ถ้าไม่เจอค่อยใช้ชื่อ-สกุล (normalize) — เหมือน MergeIGRA
 * ผลลัพธ์: เขียน rec.labs.cxr = [{date, result}] ใน _JSON + คอลัมน์ "Chest X-ray"
 *
 * เมนู: "🧪 ผลตรวจ → ซิงก์ Chest X-ray จากทะเบียน"  (เมนูรวมอยู่ใน MatchRoster.gs)
 *
 * หมายเหตุ: ใช้ตัวช่วย _igraNorm / _igraNameKey / _igraHnKey / _igraColIdx / _igraDate
 *           ที่นิยามไว้แล้วใน MergeIGRA.gs (โปรเจกต์เดียวกัน)
 */

var CXR_ROSTER_SHEET = 'รายชื่อเจ้าหน้าที่ปฏิบัติงาน'; // แท็บทะเบียน (แหล่งข้อมูล CXR)
var CXR_DATA_START_ROW = 2;   // ข้อมูลเริ่มแถวที่ 2 (หัวตารางแถวเดียว)
var CXR_COL_HN = 'G';         // HN
var CXR_COL_NAME = 'C';       // ชื่อ-สกุล
var CXR_COL_RESULT = 'I';     // Chest X-ray (ผลอ่านฟิล์ม)
var CXR_COL_DATE = 'H';       // วันตรวจสุขภาพ

function syncCXR() {
  var _ui = null; try { _ui = SpreadsheetApp.getUi(); } catch (e0) { _ui = null; }
  var alertFn = function (m) { if (_ui) { try { _ui.alert(m); } catch (e1) {} } else { Logger.log(m); } };
  try {
    var sh = ss().getSheetByName(CXR_ROSTER_SHEET);
    if (!sh) { alertFn('ไม่พบแท็บ "' + CXR_ROSTER_SHEET + '"'); return; }
    var last = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (last < CXR_DATA_START_ROW) { alertFn('แท็บรายชื่อฯ ไม่มีข้อมูล'); return; }
    var vals = sh.getRange(1, 1, last, lastCol).getValues();

    var cHn = _igraColIdx(CXR_COL_HN);
    var cName = _igraColIdx(CXR_COL_NAME);
    var cResult = _igraColIdx(CXR_COL_RESULT);
    var cDate = _igraColIdx(CXR_COL_DATE);
    if (cResult < 0) { alertFn('คอลัมน์ Chest X-ray ไม่ถูกต้อง'); return; }

    // สร้างดัชนีจากทะเบียน: hn -> {result,date}, name -> {result,date} (เฉพาะแถวที่มีผล CXR)
    var byHn = {}, byName = {};
    for (var r = CXR_DATA_START_ROW - 1; r < vals.length; r++) {
      var row = vals[r];
      var result = String(cResult >= 0 ? row[cResult] : '').trim();
      if (!result) continue;
      var rec = { result: result, date: cDate >= 0 ? _igraDate(row[cDate]) : '' };
      if (cHn >= 0) { var hk = _igraHnKey(row[cHn]); if (hk) byHn[hk] = rec; }
      if (cName >= 0) { var nk = _igraNameKey(row[cName]); if (nk) byName[nk] = rec; }
    }

    // อ่านแท็บข้อมูลแบบสอบถาม แล้วเมิจ
    var dsh = ss().getSheetByName(SHEET_DATA);
    if (!dsh) { alertFn('ไม่พบแท็บ "' + SHEET_DATA + '"'); return; }
    var dlast = dsh.getLastRow(), dcol = dsh.getLastColumn();
    if (dlast < 2) { alertFn('ยังไม่มีข้อมูลผู้สัมผัสในระบบ'); return; }
    var block = dsh.getRange(1, 1, dlast, dcol).getValues();
    var dhead = block[0];
    var jsonIdx = -1, cxrIdx = -1;
    for (var i = 0; i < dhead.length; i++) {
      var hh = _igraNorm(dhead[i]);
      if (hh === '_json') jsonIdx = i;
      if (hh === _igraNorm('Chest X-ray') || hh === 'cxr') cxrIdx = i;
    }
    if (jsonIdx < 0) { alertFn('ไม่พบคอลัมน์ _JSON (ให้บันทึกข้อมูลสักครั้งก่อน)'); return; }

    var matched = 0, matchedHn = 0, matchedName = 0;
    for (var d = 1; d < block.length; d++) {
      var js = block[d][jsonIdx];
      if (!js) continue;
      var obj; try { obj = JSON.parse(js); } catch (e2) { continue; }
      var hit = null, via = '';
      var hk2 = _igraHnKey(obj.hn);
      if (hk2 && byHn[hk2]) { hit = byHn[hk2]; via = 'hn'; }
      if (!hit) { var nk2 = _igraNameKey(obj.name); if (nk2 && byName[nk2]) { hit = byName[nk2]; via = 'name'; } }
      if (!hit) continue;
      obj.labs = obj.labs || {};
      obj.labs.cxr = [{ date: hit.date || '', result: hit.result }];
      block[d][jsonIdx] = JSON.stringify(obj);
      if (cxrIdx >= 0) block[d][cxrIdx] = hit.result;
      matched++; if (via === 'hn') matchedHn++; else matchedName++;
    }

    dsh.getRange(1, 1, block.length, dcol).setValues(block);
    alertFn('ซิงก์ Chest X-ray เข้าระบบแล้ว ' + matched + ' ราย\n(จับคู่ด้วย HN ' + matchedHn + ' · ด้วยชื่อ ' + matchedName + ')\n\nรีเฟรชหน้าเว็บเพื่อดูผลในคอลัมน์ Chest X-ray' +
      (cxrIdx < 0 ? '\n\n* ยังไม่พบคอลัมน์ "Chest X-ray" ในแท็บข้อมูล — บันทึกข้อมูลสักครั้งเพื่อสร้างคอลัมน์' : ''));
  } catch (err) {
    alertFn('syncCXR error: ' + (err && err.message ? err.message : err));
  }
}

/* ---------- ซิงก์ CXR อัตโนมัติ (time-driven trigger) ---------- */
function syncCXRauto() { syncCXR(); }

function installCXRAutoSync() {
  var ui = null; try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  removeCXRAutoSyncTriggers_();
  ScriptApp.newTrigger('syncCXRauto').timeBased().everyDays(1).atHour(1).create();
  if (ui) ui.alert('ตั้งซิงก์ Chest X-ray อัตโนมัติแล้ว — ระบบจะดึงผล CXR จากทะเบียนให้ทุกวัน (ประมาณ 01:00 น.)\n\nยกเลิกได้ที่เมนู "🧪 ผลตรวจ → ปิดซิงก์ Chest X-ray อัตโนมัติ"');
}

function removeCXRAutoSync() {
  var ui = null; try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  var n = removeCXRAutoSyncTriggers_();
  if (ui) ui.alert(n > 0 ? 'ปิดซิงก์ Chest X-ray อัตโนมัติแล้ว' : 'ไม่มีการตั้งซิงก์อัตโนมัติอยู่');
}

function removeCXRAutoSyncTriggers_() {
  var trigs = ScriptApp.getProjectTriggers(), n = 0;
  for (var i = 0; i < trigs.length; i++) {
    if (trigs[i].getHandlerFunction() === 'syncCXRauto') { ScriptApp.deleteTrigger(trigs[i]); n++; }
  }
  return n;
}
