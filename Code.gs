/**
 * สมุดรายรับ-รายจ่าย (JJLedger) — Google Apps Script
 *
 * วิธีใช้:
 *   1. เปิดสเปรดชีต → ส่วนขยาย (Extensions) → Apps Script
 *   2. ลบโค้ดเดิมทั้งหมด แล้ววางไฟล์นี้แทน → กดบันทึก 💾
 *   3. ทำให้ใช้งานได้ (Deploy) → จัดการการทำให้ใช้งานได้ → ✏️
 *      → เวอร์ชัน: "เวอร์ชันใหม่" → ทำให้ใช้งานได้
 *   4. คัดลอก URL ที่ลงท้ายด้วย /exec ไปวางในแอพ (แท็บสรุป → เชื่อมต่อ Google Sheets)
 *
 * หมายเหตุ: ไฟล์นี้ไม่มี API key ใดๆ — การสแกนใบเสร็จแอพเรียก Gemini เองโดยตรง
 * โดยเก็บคีย์ไว้ในเบราว์เซอร์ของผู้ใช้ ไม่ผ่านสคริปต์นี้
 */

var KEEP_TOMBSTONE_MS = 1000 * 60 * 60 * 24 * 60; // เก็บประวัติการลบ 60 วัน

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var data = JSON.parse(e.postData.contents);
    writeAll(mergeAll(data));
    return jsonOut({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'load') {
    var cur = readAll();
    return jsonOut({ ok: true, entries: cur.entries, budgets: cur.budgets });
  }
  return jsonOut({ ok: true, status: 'พร้อมใช้งาน' });
}

function jsonOut(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

function fmtDate(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v || '').trim();
}

/* ---------- อ่านข้อมูลจากชีต (รองรับทั้งรูปแบบเก่าและใหม่) ---------- */
function readAll() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = Session.getScriptTimeZone();
  var entries = [], budgets = [];

  var sh = ss.getSheetByName('รายการใช้จ่าย');
  if (sh && sh.getLastRow() > 1) {
    var width = sh.getLastColumn();
    var head = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
    var legacy = head[0] !== 'id';
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
    // อ่านตามชื่อหัวคอลัมน์ เพื่อให้เพิ่ม/สลับคอลัมน์ได้โดยข้อมูลเดิมไม่พัง
    function col(name) { return head.indexOf(name); }
    var iId = col('id'), iDate = col('วันที่'), iType = col('ประเภท'), iCat = col('หมวดหมู่'),
        iSub = col('หมวดย่อย'), iNote = col('บันทึก'), iRemark = col('หมายเหตุ'),
        iAmt = col('จำนวนเงิน (บาท)'), iUp = col('อัปเดต'), iDel = col('ลบ');
    function val(r, i) { return i >= 0 ? r[i] : ''; }
    rows.forEach(function (r, i) {
      if (legacy) {
        if (!r[0] && !r[5]) return;
        entries.push({ id: 'lg' + i, date: fmtDate(r[0], tz), type: String(r[1] || '').trim(),
          category: String(r[2] || '').trim(), sub: String(r[3] || '').trim(),
          note: String(r[4] || ''), remark: '', amount: Number(r[5]) || 0, up: 0, del: false });
      } else {
        if (!r[iId]) return;
        entries.push({ id: String(r[iId]), date: fmtDate(val(r, iDate), tz),
          type: String(val(r, iType) || '').trim(), category: String(val(r, iCat) || '').trim(),
          sub: String(val(r, iSub) || '').trim(), note: String(val(r, iNote) || ''),
          remark: String(val(r, iRemark) || ''), amount: Number(val(r, iAmt)) || 0,
          up: Number(val(r, iUp)) || 0, del: String(val(r, iDel)) === '1' });
      }
    });
  }

  var bs = ss.getSheetByName('งบใช้จ่าย');
  if (bs && bs.getLastRow() > 1) {
    var blegacy = String(bs.getRange(1, 1).getValue()) !== 'id';
    var brows = bs.getRange(2, 1, bs.getLastRow() - 1, blegacy ? 3 : 6).getValues();
    brows.forEach(function (r, i) {
      if (!r[0]) return;
      if (blegacy) {
        budgets.push({ id: 'lb' + i, start: fmtDate(r[0], tz), end: fmtDate(r[1], tz),
          amount: Number(r[2]) || 0, up: 0, del: false });
      } else {
        budgets.push({ id: String(r[0]), start: fmtDate(r[1], tz), end: fmtDate(r[2], tz),
          amount: Number(r[3]) || 0, up: Number(r[4]) || 0, del: String(r[5]) === '1' });
      }
    });
  }
  return { entries: entries, budgets: budgets };
}

/* ---------- ตัดรายการซ้ำที่เกิดตอนเปลี่ยนรูปแบบข้อมูล ---------- */
function isTransitionId(id) {
  return !/^\d+$/.test(String(id)); // id จริงจากแอพเป็นตัวเลขล้วน
}

function dedupe(list, fp) {
  var canonical = {};
  list.forEach(function (x) {
    if (!x.del && !isTransitionId(x.id)) canonical[fp(x)] = true;
  });
  var seen = {};
  return list.filter(function (x) {
    if (x.del || !isTransitionId(x.id)) return true;
    var k = fp(x);
    if (canonical[k]) return false;
    if (seen[k]) return false;
    seen[k] = true;
    return true;
  });
}

/* ---------- รวมข้อมูลจากทุกเครื่อง (ยึดรายการที่แก้ล่าสุด) ---------- */
function mergeAll(data) {
  var cur = readAll();
  var now = Date.now();

  function mergeList(serverList, clientList, norm) {
    var map = {};
    serverList.forEach(function (x) { map[x.id] = x; });
    (clientList || []).forEach(function (c) {
      var n = norm(c);
      if (!n || !n.id) return;
      var s = map[n.id];
      if (!s || (n.up || 0) >= (s.up || 0)) map[n.id] = n;
    });
    var out = [];
    Object.keys(map).forEach(function (k) {
      var x = map[k];
      if (x.del && now - (x.up || 0) > KEEP_TOMBSTONE_MS) return;
      out.push(x);
    });
    return out;
  }

  var entries = mergeList(cur.entries, data.entries, function (c) {
    return { id: String(c.id || ''), date: String(c.date || ''),
      type: c.type === 'income' ? 'รายรับ' : (c.type === 'expense' ? 'รายจ่าย' : String(c.type || '')),
      category: String(c.category || ''), sub: c.sub ? String(c.sub) : '',
      note: c.note ? String(c.note) : '', remark: c.remark ? String(c.remark) : '',
      amount: Number(c.amount) || 0,
      up: Number(c.up) || 0, del: c.del ? true : false };
  });

  var cp = (data.budgets && data.budgets.periods) ? data.budgets.periods : [];
  var budgets = mergeList(cur.budgets, cp, function (c) {
    return { id: String(c.id || ''), start: String(c.start || ''), end: String(c.end || ''),
      amount: Number(c.amount) || 0, up: Number(c.up) || 0, del: c.del ? true : false };
  });

  entries = dedupe(entries, function (x) {
    return [x.date, x.type, x.category, x.sub, x.note, x.remark, x.amount].join('|');
  });
  budgets = dedupe(budgets, function (x) {
    return [x.start, x.end, x.amount].join('|');
  });

  entries.sort(function (a, b) { return a.date === b.date ? (a.up - b.up) : (a.date < b.date ? -1 : 1); });
  budgets.sort(function (a, b) { return a.start < b.start ? -1 : 1; });
  return { entries: entries, budgets: budgets };
}

/* ---------- เขียนกลับลงชีต ---------- */
function writeAll(m) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var sh = ss.getSheetByName('รายการใช้จ่าย') || ss.insertSheet('รายการใช้จ่าย');
  sh.clearContents();
  var rows = [['id', 'วันที่', 'ประเภท', 'หมวดหมู่', 'หมวดย่อย', 'บันทึก', 'หมายเหตุ', 'จำนวนเงิน (บาท)', 'อัปเดต', 'ลบ']];
  m.entries.forEach(function (x) {
    rows.push([x.id, x.date, x.type, x.category, x.sub, x.note, x.remark || '', x.amount, x.up, x.del ? 1 : 0]);
  });
  sh.getRange(1, 1, rows.length, 10).setValues(rows);

  var bs = ss.getSheetByName('งบใช้จ่าย') || ss.insertSheet('งบใช้จ่าย');
  bs.clearContents();
  var brows = [['id', 'วันที่เริ่ม', 'วันที่สิ้นสุด', 'งบใช้จ่าย (บาท)', 'อัปเดต', 'ลบ']];
  m.budgets.forEach(function (x) {
    brows.push([x.id, x.start, x.end, x.amount, x.up, x.del ? 1 : 0]);
  });
  bs.getRange(1, 1, brows.length, 6).setValues(brows);
}

/* ---------- ใช้กดเรียกเองครั้งเดียวเพื่ออนุญาตสิทธิ์ ---------- */
function testAuth() {
  SpreadsheetApp.getActiveSpreadsheet().getName();
  Logger.log('สิทธิ์ครบแล้ว');
}
