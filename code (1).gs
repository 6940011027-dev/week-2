// Smart Farm Datalogger - Code.gs (เวอร์ชันเต็ม แก้ไขแล้ว)
// Sheet: Smart_FarmEP1  (คอลัมน์: A Date/Time | B Temp | C Hum | D Cloud | E Wind)

const SS_ID = '1OBPNO1SLdVQbK-Vm7ZWMetzet4LYwnsAOeGn4affbEc';
const SHEET_NAME = ''; // ว่าง = ใช้ชีตแรก, หรือใส่ชื่อชีต เช่น 'Sheet1'
const MAX_ROWS = 2000; // จำนวนแถวล่าสุดที่ดึงมาแสดง

// ต้องอยู่นอกฟังก์ชันอื่น เพื่อให้ทุกฟังก์ชันเรียกใช้ได้
function getSheet_() {
  const ss = SpreadsheetApp.openById(SS_ID);
  return SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
}

// เปิดหน้า Dashboard ปกติ แต่ถ้ามีพารามิเตอร์ temp เข้ามา จะบันทึกลงชีตแทน
function doGet(e) {
  if (e && e.parameter && e.parameter.temp !== undefined) {
    return logData_(e.parameter);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Smart Farm Datalogger')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// รับข้อมูลแบบ POST (JSON หรือ form)
function doPost(e) {
  let p = (e && e.parameter) || {};
  try {
    if (e && e.postData && e.postData.contents && e.postData.type.indexOf('json') >= 0) {
      p = JSON.parse(e.postData.contents);
    }
  } catch (err) {}
  return logData_(p);
}

// บันทึกข้อมูลต่อท้ายชีต
function logData_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = getSheet_();
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sh.appendRow([ts, Number(p.temp), Number(p.hum), String(p.cloud || ''), Number(p.wind)]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true, t: ts }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// ดึงข้อมูลล่าสุด (เรียงเก่า -> ใหม่) พร้อมเลขแถวจริงในชีต
function getData() {
  const sh = getSheet_();
  const tz = Session.getScriptTimeZone();
  const last = sh.getLastRow();
  if (last < 2) return { rows: [], total: 0 };

  const start = Math.max(2, last - MAX_ROWS + 1);
  const values = sh.getRange(start, 1, last - start + 1, 5).getValues();
  const rows = values.map(function (v, i) {
    const t = v[0] instanceof Date
      ? Utilities.formatDate(v[0], tz, 'yyyy-MM-dd HH:mm:ss')
      : String(v[0]);
    return { row: start + i, t: t, temp: Number(v[1]), hum: Number(v[2]), cloud: String(v[3]), wind: Number(v[4]) };
  });
  return { rows: rows, total: last - 1 };
}

// ลบเฉพาะแถวที่เลือก - รวมแถวที่ติดกันแล้วลบทีเดียว (เร็วขึ้นมาก)
function deleteRows(rowNumbers) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = getSheet_();
    const last = sh.getLastRow();
    const rows = Array.from(new Set((rowNumbers || []).map(Number)))
      .filter(function (r) { return r >= 2 && r <= last; })
      .sort(function (a, b) { return b - a; }); // มากไปน้อย กันเลขแถวเลื่อน

    let i = 0;
    while (i < rows.length) {
      const end = rows[i];
      let start = end;
      while (i + 1 < rows.length && rows[i + 1] === start - 1) { start--; i++; }
      sh.deleteRows(start, end - start + 1);
      i++;
    }
    return { deleted: rows.length };
  } finally {
    lock.releaseLock();
  }
}

// ลบข้อมูลทั้งหมด - ล้างเนื้อหาเท่านั้น ไม่ลบแถว (เก็บหัวตารางแถว 1 ไว้)
function deleteAll() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = getSheet_();
    const last = sh.getLastRow();
    if (last < 2) return { deleted: 0 };
    const n = last - 1;

    sh.getRange(2, 1, n, 5).clearContent();
    SpreadsheetApp.flush();

    // กันกรณีชีตเหลือแถวน้อยเกินไป: เติมแถวว่างให้มีอย่างน้อย 1,000 แถวข้อมูล
    const minRows = 1001;
    if (sh.getMaxRows() < minRows) {
      sh.insertRowsAfter(sh.getMaxRows(), minRows - sh.getMaxRows());
    }
    return { deleted: n };
  } finally {
    lock.releaseLock();
  }
}

// ===== ทดสอบ: เลือกฟังก์ชันนี้แล้วกด Run ที่ Apps Script =====
// สำเร็จ = เห็น {"ok":true,...} ใน Execution log และมีแถว "test" เพิ่มในชีต
function testLog() {
  const r = logData_({ temp: 25, hum: 60, cloud: 'test', wind: 3 });
  Logger.log(r.getContent());
}