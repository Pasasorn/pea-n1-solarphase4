/**
 * เพิ่มการ "แก้ไขรายการแจ้ง" (action: edit) — วางต่อท้ายโค้ด Apps Script ของ Phase 4 แล้ว Deploy เวอร์ชันใหม่
 *
 * 1) ใน doPost (ตัวที่รับ {action, payload}) เพิ่มบรรทัด (ใช้วิธีตอบกลับ JSON เดียวกับ action 'delete'):
 *      if (action === 'edit') return <ฟังก์ชันตอบ JSON เดิม>(apiEdit(payload));
 *    และใส่การตรวจ PIN/สิทธิ์แบบเดียวกับ 'delete' หากโค้ดเดิมมี
 * 2) ฟังก์ชันด้านล่างแก้เฉพาะ status/note ของแถวเดิม ไม่แตะรูป/พิกัด
 *    และบันทึกค่าก่อนแก้ไขลงแท็บ auditlog (action = 'edit')
 */
function apiEdit(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('reports');
  var data = sh.getDataRange().getValues();
  var h = data[0], col = function (n) { return h.indexOf(n); };
  var iId = col('id'), iSt = col('status'), iNote = col('note');
  if (!p || !p.reportId) return { ok: false, error: 'ไม่พบรหัสรายการ' };
  if (!/^\d{4,10}$/.test(String(p.byId || '')) || !p.byName || String(p.reason || '').length < 10)
    return { ok: false, error: 'ข้อมูลผู้แก้ไข/เหตุผลไม่ครบ' };
  if (['done', 'progress', 'issue'].indexOf(p.status) < 0) return { ok: false, error: 'สถานะไม่ถูกต้อง' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    for (var r = 1; r < data.length; r++) {
      if (String(data[r][iId]) !== String(p.reportId)) continue;
      var old = { status: data[r][iSt], note: data[r][iNote] };
      sh.getRange(r + 1, iSt + 1).setValue(p.status);
      sh.getRange(r + 1, iNote + 1).setValue(String(p.note || '').slice(0, 2000));
      var al = ss.getSheetByName('auditlog');
      // คอลัมน์ auditlog เดิม: ts, action, reportId, siteSeq, siteName, stage, status, reason, byId, byName, byDept, origName, origId, origTs, photoCount
      al.appendRow([Date.now(), 'edit', p.reportId, data[r][col('siteSeq')], data[r][col('siteName')], data[r][col('stage')], p.status,
        String(p.reason).slice(0, 500) + ' | ก่อนแก้: [' + old.status + '] ' + String(old.note).slice(0, 300),
        p.byId, p.byName, p.byDept || '', data[r][col('empName')], data[r][col('empId')], data[r][col('ts')], '']);
      return { ok: true };
    }
    return { ok: false, error: 'ไม่พบรายการ' };
  } finally { lock.releaseLock(); }
}
