/**
 * เว็บเช็คคะแนน · ห้องเรียน อ.ขวัญใจ
 * วางโค้ดนี้ในชีตคะแนน (ส่วนตัว) ของแต่ละภาคเรียน: ส่วนขยาย > Apps Script
 * แล้วทำให้ใช้งานได้เป็น "เว็บแอป" (ดำเนินการในฐานะ: ฉัน · ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน)
 *
 * แท็บ "ตั้งค่า": วิชา | กลุ่ม | รหัสคลาสรูม | แท็บคะแนน
 * แท็บคะแนน: แถว 1 = หัวคอลัมน์, แถว 2 = คะแนนเต็ม, แถว 3 ลงไป = นักศึกษา
 *
 * @OnlyCurrentDoc
 */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var course = String(p.course || '').trim().toUpperCase();
  var code = String(p.code || '').trim().toLowerCase();
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName('ตั้งค่า');
  if (!cfg) return out_({ ok: false, error: 'setup' });

  var rows = cfg.getDataRange().getDisplayValues().slice(1);
  var mine = rows.filter(function (r) { return String(r[0]).trim().toUpperCase() === course; });
  if (!mine.length) return out_({ ok: false, error: 'course' });
  if (!code) return out_({ ok: false, error: 'need' }); // เว็บถามก่อนว่าวิชานี้เปิดให้ดูคะแนนหรือยัง

  var hit = mine.filter(function (r) { return code && String(r[2]).trim().toLowerCase() === code; })[0];
  if (!hit) {
    Utilities.sleep(1500); // หน่วงเวลาเมื่อรหัสผิด กันการสุ่มเดารหัส
    return out_({ ok: false, error: 'code' });
  }

  var sh = ss.getSheetByName(String(hit[3] || hit[0]).trim());
  if (!sh) return out_({ ok: false, error: 'tab' });

  var v = sh.getDataRange().getDisplayValues();
  var data = v.slice(2).filter(function (r) { return String(r[0]).trim() || String(r[2]).trim(); });
  return out_({
    ok: true,
    course: course,
    sec: String(hit[1] || '').trim(),
    hdr: v[0] || [],
    max: v[1] || [],
    rows: data,
    at: new Date().toISOString()
  });
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
