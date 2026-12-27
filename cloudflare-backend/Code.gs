// Project Apps Script MỚI. Script Properties: SECRET, SHEET_ID
const COLS = ['event_id','session_id','scanned_at','employee_name','barcode','note','received_at'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const props = PropertiesService.getScriptProperties();
    const body = JSON.parse(e.postData.contents);
    if (!props.getProperty('SECRET') || body.secret !== props.getProperty('SECRET')) return reply({ ok: false, error: 'unauthorized' });
    lock.waitLock(20000);
    const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
    const sh = ss.getSheetByName('RAW_SCAN_LOG') || ss.insertSheet('RAW_SCAN_LOG');
    if (!sh.getLastRow()) sh.appendRow(COLS);
    const last = sh.getLastRow();
    const rowOf = new Map(last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map((r, i) => [r[0], i + 2]) : []);
    const written = [], existing = [], rows = [];
    body.events.forEach(ev => {
      const safe = v => /^[=+\-@]/.test(v) ? "'" + v : String(v == null ? '' : v);
      if (rowOf.has(ev.event_id)) {
        const r = rowOf.get(ev.event_id);
        if (r > 0) sh.getRange(r, 6).setNumberFormat('@').setValue(safe(ev.note)); // cập nhật ghi chú
        existing.push(ev.event_id);
      } else {
        rowOf.set(ev.event_id, -1);
        rows.push(COLS.map(c => safe(ev[c])));
        written.push(ev.event_id);
      }
    });
    if (rows.length) sh.getRange(last + 1, 1, rows.length, COLS.length).setNumberFormat('@').setValues(rows);
    SpreadsheetApp.flush();
    return reply({ ok: true, written: written, existing: existing });
  } catch (err) {
    return reply({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
const reply = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
