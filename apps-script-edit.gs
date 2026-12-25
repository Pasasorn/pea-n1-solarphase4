/**
 * เพิ่มการ "แก้ไขรายการแจ้ง" (action: edit) ให้ Apps Script ของ Phase 4
 * (ตรวจกับโค้ดจริงของโปรเจกต์แล้ว: doPost รับ {action, payload}, ฟังก์ชันตอบ JSON ชื่อ json_)
 *
 * ขั้นตอน
 * 1) วางฟังก์ชัน apiEdit ด้านล่างต่อท้ายโค้ด
 * 2) ใน doPost เพิ่มบรรทัดนี้ต่อจากบรรทัด action 'delete':
 *      if (body.action === 'edit')   return json_(apiEdit(body.payload));
 * 3) ต้องมี doGet เพียงตัวเดียว (ถ้ามีสองตัว Apps Script จะใช้ตัวล่างสุด) — รวมเป็นตัวนี้:
 *
 *      function doGet(e) {
 *        if (e && e.parameter && e.parameter.format === 'json') {
 *          var r = apiList();
 *          var reports = (r.reports || []).filter(function (x) { return !x.deleted; }).map(function (x) {
 *            return { siteSeq: x.siteSeq, stage: x.stage, status: x.status, ts: x.ts, lat: x.lat, lng: x.lng };
 *          });
 *          var due = (r.due || []).filter(function (x) { return !Number(x.deleted); })
 *            .map(function (x) { return { siteSeq: x.siteSeq, newDue: x.newDue, ts: x.ts }; });
 *          return json_({ ok: true, reports: reports, due: due });
 *        }
 *        if (e && e.parameter && e.parameter.api === 'list') return json_(apiList());
 *        return HtmlService.createHtmlOutputFromFile('Index')
 *          .setTitle('รายงานผลการดำเนินงาน Solar สำนักงาน ระยะที่ 4 ปี 2569')
 *          .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
 *          .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
 *      }
 *
 * 4) Deploy → Manage deployments → ไอคอนดินสอ → Version: New version → Deploy
 *
 * apiEdit แก้เฉพาะ status/note ของแถวเดิม ไม่แตะรูป/พิกัด และบันทึกค่าก่อนแก้ไขลงแท็บ auditlog (action = 'edit')
 */
function apiEdit(p) {
  if (ACCESS_PIN && String(p.pin || '') !== String(ACCESS_PIN)) {
    return { ok: false, error: 'รหัสหน่วยงานไม่ถูกต้อง' };
  }
  if (!p || !p.reportId) return { ok: false, error: 'ไม่พบรหัสรายการ' };
  if (!/^\d{4,10}$/.test(String(p.byId || '')) || !p.byName || String(p.reason || '').trim().length < 10)
    return { ok: false, error: 'ข้อมูลผู้แก้ไข/เหตุผลไม่ครบ' };
  if (['done', 'progress', 'issue'].indexOf(p.status) < 0) return { ok: false, error: 'สถานะไม่ถูกต้อง' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(SHEET_REPORTS, HEAD_REPORTS);
    var data = sh.getDataRange().getValues();
    var h = data[0], c = {};
    for (var i = 0; i < h.length; i++) c[h[i]] = i;
    for (var r = 1; r < data.length; r++) {
      if (String(data[r][c['id']]) !== String(p.reportId)) continue;
      var oldStatus = data[r][c['status']], oldNote = data[r][c['note']];
      sh.getRange(r + 1, c['status'] + 1).setValue(p.status);
      sh.getRange(r + 1, c['note'] + 1).setValue(String(p.note || '').slice(0, 2000));
      sheet_(SHEET_AUDIT, HEAD_AUDIT).appendRow([
        Date.now(), 'edit', p.reportId,
        data[r][c['siteSeq']], data[r][c['siteName']], data[r][c['stage']], p.status,
        String(p.reason).trim().slice(0, 500) + ' | ก่อนแก้: [' + oldStatus + '] ' + String(oldNote).slice(0, 300),
        "'" + p.byId, p.byName, p.byDept || '',
        data[r][c['empName']], "'" + String(data[r][c['empId']]).replace(/^'/, ''), data[r][c['ts']],
        String(data[r][c['photoIds']] || '').split(',').filter(String).length
      ]);
      return { ok: true };
    }
    return { ok: false, error: 'ไม่พบรายการนี้' };
  } finally { lock.releaseLock(); }
}
