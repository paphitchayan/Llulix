/**
 * บ้านลิงค์ — ระบบจัดการทรัพย์สำหรับทีมเอเจนต์อสังหา (เดโม ชื่อสมมติ)
 * สร้างโดย Llulix Labs · Google Sheet เป็นฐานข้อมูล + Apps Script เป็นหน้าเว็บ
 *
 * วิธีติดตั้ง
 * 1. สร้าง Google Sheet ใหม่ > ส่วนขยาย > Apps Script
 * 2. วางไฟล์ Code.gs และ MockData.gs (กด + > Script) และ Index.html (กด + > HTML ตั้งชื่อ Index)
 * 3. เลือกฟังก์ชัน setupDemo ด้านบน > กด Run > อนุญาตสิทธิ์ (จะสร้างแท็บ ทรัพย์ / ลูกค้า / นัดชม พร้อมข้อมูลตัวอย่าง)
 * 4. Deploy > New deployment > Web app > Execute as: Me · Who has access: (เลือกตามต้องการ) > Deploy
 */

var TABLES = {
  listings: {
    sheet: 'ทรัพย์', prefix: 'P',
    cols: ['id', 'title', 'type', 'deal', 'area', 'price', 'bed', 'bath', 'size', 'status', 'agent', 'owner', 'ownerPhone', 'note', 'added'],
    head: ['รหัส', 'ชื่อทรัพย์', 'ประเภท', 'ขาย/เช่า', 'ทำเล', 'ราคา (บาท)', 'ห้องนอน', 'ห้องน้ำ', 'พื้นที่ (ตร.ม.)', 'สถานะ', 'เอเจนต์', 'เจ้าของ', 'เบอร์เจ้าของ', 'หมายเหตุ', 'วันที่ลง']
  },
  leads: {
    sheet: 'ลูกค้า', prefix: 'C',
    cols: ['id', 'name', 'phone', 'want', 'area', 'budget', 'status', 'agent', 'source', 'note', 'added'],
    head: ['รหัส', 'ชื่อลูกค้า', 'เบอร์โทร', 'มองหา', 'ทำเลที่สนใจ', 'งบประมาณ (บาท)', 'สถานะ', 'เอเจนต์', 'มาจาก', 'หมายเหตุ', 'วันที่เข้ามา']
  },
  viewings: {
    sheet: 'นัดชม', prefix: 'V',
    cols: ['id', 'date', 'time', 'leadId', 'listingId', 'agent', 'status', 'note'],
    head: ['รหัส', 'วันที่', 'เวลา', 'รหัสลูกค้า', 'รหัสทรัพย์', 'เอเจนต์', 'สถานะ', 'หมายเหตุ']
  }
};
var NUMERIC = { price: 1, bed: 1, bath: 1, size: 1, budget: 1 };

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('บ้านลิงค์ — ระบบจัดการทรัพย์')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** ดึงข้อมูลทั้งหมดไปแสดงบนหน้าเว็บ */
function getAll() {
  var out = { agents: MOCK_AGENTS.slice() };
  Object.keys(TABLES).forEach(function (key) { out[key] = readTable_(key); });
  return out;
}

/** เพิ่มหรือแก้ไขหนึ่งแถว (ถ้าไม่มี id จะสร้างใหม่) แล้วคืนแถวที่บันทึก */
function saveRow(key, obj) {
  var t = TABLES[key];
  if (!t || !obj) throw new Error('ข้อมูลไม่ถูกต้อง');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_(key);
    var last = sh.getLastRow();
    var ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
    if (!obj.id) {
      var max = ids.reduce(function (m, id) { return Math.max(m, parseInt(String(id).slice(1), 10) || 0); }, 0);
      obj.id = t.prefix + ('00' + (max + 1)).slice(-3);
      if (key !== 'viewings' && !obj.added) obj.added = today_();
    }
    var row = t.cols.map(function (c) { return clean_(c, obj[c]); });
    var at = ids.indexOf(obj.id);
    if (at === -1) sh.appendRow(row);
    else sh.getRange(at + 2, 1, 1, row.length).setValues([row]);
  } finally {
    lock.releaseLock();
  }
  return obj;
}

/** สร้างแท็บและใส่ข้อมูลตัวอย่างใหม่ทั้งหมด (ข้อมูลเดิมในสามแท็บนี้จะถูกล้าง) */
function setupDemo() {
  var data = buildMockData(new Date());
  Object.keys(TABLES).forEach(function (key) {
    var t = TABLES[key], sh = sheet_(key);
    sh.clear();
    sh.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold').setBackground('#EEF2F7');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), t.cols.length).setNumberFormat('@');
    var rows = data[key].map(function (o) { return t.cols.map(function (c) { return clean_(c, o[c]); }); });
    if (rows.length) sh.getRange(2, 1, rows.length, t.cols.length).setValues(rows);
    t.cols.forEach(function (c, i) { if (NUMERIC[c]) sh.getRange(2, i + 1, Math.max(rows.length, 1), 1).setNumberFormat('#,##0'); });
    sh.autoResizeColumns(1, t.cols.length);
  });
  return 'สร้างข้อมูลตัวอย่างเรียบร้อย';
}

function readTable_(key) {
  var t = TABLES[key], sh = sheet_(key), last = sh.getLastRow();
  if (last < 2) return [];
  var tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, last - 1, t.cols.length).getValues()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      var o = {};
      t.cols.forEach(function (c, i) {
        var v = r[i];
        if (v instanceof Date) v = c === 'time' ? Utilities.formatDate(v, tz, 'HH:mm') : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
        o[c] = NUMERIC[c] ? Number(v) || 0 : String(v);
      });
      return o;
    });
}

function sheet_(key) {
  var t = TABLES[key], ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(t.sheet);
  if (!sh) {
    sh = ss.insertSheet(t.sheet);
    sh.appendRow(t.head);
    sh.setFrozenRows(1);
  }
  return sh;
}

function clean_(col, v) {
  if (NUMERIC[col]) return Number(v) || 0;
  var s = String(v == null ? '' : v).trim().slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function today_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
