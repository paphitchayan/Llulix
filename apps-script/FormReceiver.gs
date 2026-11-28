/**
 * Llulix Labs — รับฟอร์ม "ส่งโจทย์ให้เรา" จากเว็บ แล้วบันทึกลง Google Sheet (แท็บ "ผู้ติดต่อ")
 *
 * วิธีติดตั้ง
 * 1. เปิด Google Sheet ที่จะเก็บข้อมูล > ส่วนขยาย (Extensions) > Apps Script
 * 2. ลบโค้ดเดิมทั้งหมด แล้ววางไฟล์นี้แทน > กดบันทึก
 * 3. Deploy > New deployment > เลือกประเภท Web app
 *    Execute as: Me · Who has access: Anyone > Deploy > อนุญาตสิทธิ์
 * 4. คัดลอก Web app URL (ลงท้ายด้วย /exec) ไปใส่ CONFIG.formEndpoint ใน index.html
 *
 * แจ้งเตือนเข้า LINE (ไม่บังคับ)
 * ไปที่ Project Settings (รูปเฟือง) > Script Properties แล้วเพิ่ม
 *   LINE_TOKEN = Channel access token ของ LINE OA
 *   LINE_TO    = User ID ของคนที่จะรับแจ้งเตือน
 * ห้ามใส่ token ลงในโค้ดหรือในรีโป GitHub
 */
var HEAD = ['วันที่', 'ชื่อ / ธุรกิจ', 'ช่องทางติดต่อกลับ', 'บริการที่สนใจ', 'รายละเอียด', 'สถานะ'];

function doPost(e) {
  var d = {};
  try { d = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return out_('bad request'); }
  if (d.website) return out_('ok'); // ช่องกับดักบอท: คนจริงจะไม่กรอก

  var name = clean_(d.name, 120), contact = String(d.contact == null ? '' : d.contact).trim().slice(0, 120);
  if (!name || !contact) return out_('missing');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName('ผู้ติดต่อ') || ss.insertSheet('ผู้ติดต่อ');
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEAD);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#E6F3F1');
    }
    sh.appendRow([
      Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm'),
      name,
      "'" + contact, // กันเบอร์โทรขึ้นต้นด้วย 0 หาย
      clean_(d.service, 80),
      clean_(d.message, 2000),
      'ใหม่'
    ]);
  } finally {
    lock.releaseLock();
  }

  notifyLine_('ลูกค้าใหม่จากเว็บ Llulix Labs\n' + name + '\nติดต่อ: ' + contact +
    '\nสนใจ: ' + clean_(d.service, 80) + (d.message ? '\n' + clean_(d.message, 400) : ''));
  return out_('ok');
}

function doGet() { return out_('Llulix Labs form receiver is running'); }

function notifyLine_(text) {
  var p = PropertiesService.getScriptProperties();
  var token = p.getProperty('LINE_TOKEN'), to = p.getProperty('LINE_TO');
  if (!token || !to) return;
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: text }] })
  });
}

function clean_(v, max) {
  var s = String(v == null ? '' : v).trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s; // กันสูตรแปลก ๆ ถูกรันใน Sheet
}

function out_(msg) { return ContentService.createTextOutput(msg); }
