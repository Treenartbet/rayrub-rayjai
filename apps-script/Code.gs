/**
 * แอพรายรับ-รายจ่าย ↔ Google ชีต
 *
 * วิธีใช้ (ครั้งเดียว):
 * 1. วางโค้ดนี้ทั้งหมดแทนที่ของเดิมใน รหัส.gs แล้วกดบันทึก
 * 2. เลือกฟังก์ชัน setup ด้านบน แล้วกด "เรียกใช้" → อนุญาตสิทธิ์
 *    (จะสร้างแท็บใหม่ ย้ายข้อมูลเก่าจากแท็บ Transaction มาให้ และแสดงรหัสซิงค์)
 * 3. การทำให้ใช้งานได้ → การทำให้ใช้งานได้รายการใหม่ → ประเภท "เว็บแอป"
 *    เรียกใช้ในฐานะ: ฉัน   ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน   → ทำให้ใช้งานได้ → คัดลอก URL
 * 4. ในแอพ: ตั้งค่า → ซิงค์กับ Google ชีต → วาง URL และรหัสซิงค์ → เชื่อมต่อ
 *
 * แท็บเดิมทั้งหมดไม่ถูกแก้ไข
 */

var SHEET_ID = '1qaBXPZgY-EOu6inEPSlkVOoO5y9eI6hpZqagpV7Fqmc';
var T_ITEMS = 'แอพ_รายการ', T_DASH = 'แอพ_ภาพรวม', T_NOTES = 'แอพ_บันทึก', T_SET = 'แอพ_ตั้งค่า';
var H_ITEMS = ['ID', 'วันที่', 'ประเภท', 'หมวดหมู่', 'จำนวนเงิน', 'รายละเอียด', 'กระปุก', 'ฝาก/ถอน', 'แก้ไขล่าสุด', 'รายการย่อย', 'ผูกกับ'];
var H_NOTES = ['เดือน', 'สรุป', 'หมายเหตุเงินเก็บ', 'แก้ไขล่าสุด'];
var CAT_IN = ['เงินเดือน', 'OT', 'รายได้เสริม', 'อื่นๆ'];
var CAT_OUT = ['ค่าอาหาร', 'ค่าเดินทาง', 'ที่พัก', 'โทรศัพท์/เน็ต', 'ของใช้', 'ครอบครัว', 'ผ่อน/หนี้',
               'สมาชิกรายเดือน', 'เติมเกม', 'เมม/โดเนท', 'แฟน/ของขวัญ', 'อื่นๆ', 'เงินเก็บ'];
var GROUPS = [['จำเป็น', ['ค่าอาหาร', 'ค่าเดินทาง', 'ที่พัก', 'โทรศัพท์/เน็ต', 'ของใช้']], ['ภาระ', ['ครอบครัว', 'ผ่อน/หนี้']],
              ['ใช้ตามใจ', ['สมาชิกรายเดือน', 'เติมเกม', 'เมม/โดเนท', 'แฟน/ของขวัญ', 'อื่นๆ']]];
var SAVE = 'เงินเก็บ';
var T_CYC = 'แอพ_รอบ'; /* hidden helper: start/end of every salary cycle, written by writeCycles_() */
var OLD_CATS = ['ค่าโทรศัพท์', 'ค่าของใช้', 'ความบันเทิง']; /* category names that only exist before migrateCategories */

function ss_() {
  var a = SpreadsheetApp.getActiveSpreadsheet();
  return a || SpreadsheetApp.openById(SHEET_ID);
}
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Asia/Bangkok'; }

/* ---------------- setup ---------------- */
function setup() {
  var ss = ss_();
  var it = ss.getSheetByName(T_ITEMS) || ss.insertSheet(T_ITEMS);
  if (it.getLastRow() === 0) it.appendRow(H_ITEMS);
  it.getRange(1, 1, 1, H_ITEMS.length).setValues([H_ITEMS]).setFontWeight('bold').setBackground('#fbbc04');
  it.setFrozenRows(1);
  it.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  it.getRange('E2:E').setNumberFormat('#,##0.00');
  it.getRange('I2:I').setNumberFormat('dd/mm/yyyy hh:mm');
  it.hideColumns(1);
  it.setColumnWidth(6, 260);
  var typeRule = SpreadsheetApp.newDataValidation().requireValueInList(['รายรับ', 'รายจ่าย'], true).setAllowInvalid(false).build();
  it.getRange('C2:C').setDataValidation(typeRule);
  applyCatRule_(it);
  var wRule = SpreadsheetApp.newDataValidation().requireValueInList(['ฝาก', 'ถอน'], true).setAllowInvalid(true).build();
  it.getRange('H2:H').setDataValidation(wRule);

  var nt = ss.getSheetByName(T_NOTES) || ss.insertSheet(T_NOTES);
  nt.getRange(1, 1, 1, H_NOTES.length).setValues([H_NOTES]).setFontWeight('bold').setBackground('#fbbc04');
  nt.setFrozenRows(1);
  nt.getRange('A2:A').setNumberFormat('@');
  nt.setColumnWidth(2, 360); nt.setColumnWidth(3, 260);

  var st = ss.getSheetByName(T_SET) || ss.insertSheet(T_SET);
  st.getRange(1, 1, 1, 3).setValues([['ค่า', 'ข้อมูล (แอพจัดการเอง ไม่ต้องแก้)', 'แก้ไขล่าสุด']]).setFontWeight('bold');
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('SYNC_KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, '').slice(0, 12); props.setProperty('SYNC_KEY', key); }
  setSetting_('รหัสซิงค์', key, 0);

  /* never import on top of existing data */
  var skipped = it.getLastRow() > 1 || done_('DONE_IMPORT');
  var imported = skipped ? 0 : importOldTransactions_();
  if (skipped || imported) markDone_('DONE_IMPORT');
  buildDashboard_();
  stampMissing_();

  var msg = 'ตั้งค่าเสร็จแล้ว\n\nรหัสซิงค์: ' + key + '\n\n' + (skipped ? 'ไม่ได้ย้ายข้อมูลจากแท็บ Transaction (เคยย้ายแล้ว หรือ แอพ_รายการ มีข้อมูลอยู่แล้ว)' : 'ย้ายข้อมูลจากแท็บ Transaction มา ' + imported + ' รายการ') + '\n' +
            'ขั้นต่อไป: การทำให้ใช้งานได้ → การทำให้ใช้งานได้รายการใหม่ → เว็บแอป (ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน)';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('แอพรายรับรายจ่าย')
    .addItem('แสดงรหัสซิงค์', 'showKey')
    .addItem('สร้างหน้าภาพรวมใหม่', 'rebuildDashboard')
    .addToUi();
}
function showKey() {
  var k = PropertiesService.getScriptProperties().getProperty('SYNC_KEY') || '(ยังไม่ได้รัน setup)';
  SpreadsheetApp.getUi().alert('รหัสซิงค์: ' + k);
}

/* rows typed by hand in แอพ_รายการ get an ID and a timestamp */
function onEdit(e) {
  var sh = e.range.getSheet();
  var name = sh.getName();
  if (name !== T_ITEMS && name !== T_NOTES) return;
  var r0 = Math.max(2, e.range.getRow()), r1 = e.range.getLastRow();
  if (r1 < 2) return;
  var now = new Date();
  if (name === T_NOTES) { for (var r = r0; r <= r1; r++) sh.getRange(r, 4).setValue(now); return; }
  var vals = sh.getRange(r0, 1, r1 - r0 + 1, H_ITEMS.length).getValues();
  /* IDs used by rows outside the edited range: a copied/pasted row must not share one */
  var taken = {}, last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) {
    if ((i + 2 < r0 || i + 2 > r1) && r[0]) taken[String(r[0])] = 1;
  });
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i];
    if (!row[1] && !row[4]) continue;
    if (row[1] instanceof Date && row[1].getFullYear() > 2400) sh.getRange(r0 + i, 2).setValue(fixDate_(row[1]));
    var id = String(row[0] || '');
    if (!id || taken[id]) {
      if (id && /^(fw|link):/.test(row[10])) sh.getRange(r0 + i, 11).setValue(''); /* the savings pair stays with the original */
      id = newId_(i);
      sh.getRange(r0 + i, 1).setValue(id);
    }
    taken[id] = 1;
    if (!row[2]) sh.getRange(r0 + i, 3).setValue('รายจ่าย');
    sh.getRange(r0 + i, 9).setValue(now);
  }
  writeCycles_(false);
}
function newId_(i) { return 's' + Date.now().toString(36) + i + Math.random().toString(36).slice(2, 6); }

/* two rows with the same ID (copied in the sheet): the later one gets a new ID. Call under the script lock. */
function dedupeIds_() {
  var sh = ss_().getSheetByName(T_ITEMS), seen = {}, now = new Date(), n = 0;
  readItems_().forEach(function (x) {
    if (!seen[x.id]) { seen[x.id] = 1; return; }
    var id = newId_(x.row);
    sh.getRange(x.row, 1).setValue(id);
    sh.getRange(x.row, 9).setValue(now);
    if (x.fw || x.link) sh.getRange(x.row, 11).setValue('');
    seen[id] = 1; n++;
  });
  return n;
}

/* ---------------- web app ---------------- */
function doGet(e) { return handle_(e, null); }
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'bad json' }); }
  return handle_(e, body);
}
function handle_(e, body) {
  var key = (body && body.key) || (e && e.parameter && e.parameter.key);
  var good = PropertiesService.getScriptProperties().getProperty('SYNC_KEY');
  if (!good || key !== good) return out_({ ok: false, error: 'รหัสซิงค์ไม่ถูกต้อง' });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    dedupeIds_();
    if (body) apply_(body);
    return out_(dump_());
  } finally { lock.releaseLock(); }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------------- read / write ---------------- */
function serial_(ymd) { var p = ymd.split('-'); return (Date.UTC(+p[0], +p[1] - 1, +p[2]) - Date.UTC(1899, 11, 30)) / 86400000; }
/* dates typed as Buddhist years (26/12/2568) are stored by Sheets as year 2568 CE: shift them back */
function fixDate_(v) {
  if (v instanceof Date && v.getFullYear() > 2400) { var d = new Date(v.getTime()); d.setFullYear(d.getFullYear() - 543); return d; }
  return v;
}
function ymd_(v) {
  if (v instanceof Date) return Utilities.formatDate(fixDate_(v), tz_(), 'yyyy-MM-dd');
  if (typeof v === 'number') return Utilities.formatDate(new Date(Date.UTC(1899, 11, 30) + v * 86400000), 'UTC', 'yyyy-MM-dd');
  var s = String(v || '').trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return m[1] + '-' + pad_(m[2]) + '-' + pad_(m[3]);
  if ((m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/))) {
    var y = +m[3]; if (y < 100) { y = 1957 + y; if (y < 2000) y += 43; } else if (y > 2400) y -= 543; /* 2-digit years are read as Buddhist years (69 = 2569) */
    return y + '-' + pad_(m[2]) + '-' + pad_(m[1]);
  }
  return '';
}
function pad_(n) { return ('0' + n).slice(-2); }
function ms_(v) { return v instanceof Date ? v.getTime() : (+v || 0); }
function uniq_(a) { var s = {}, r = []; a.forEach(function (x) { if (!s[x]) { s[x] = 1; r.push(x); } }); return r; }

function readItems_() {
  var sh = ss_().getSheetByName(T_ITEMS), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, H_ITEMS.length).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0] || ''), d: ymd_(r[1]), t: r[2] === 'รายรับ' ? 'in' : 'out', c: String(r[3] || 'อื่นๆ'),
             a: Math.abs(+String(r[4]).replace(/[,฿\s]/g, '') || 0), n: String(r[5] || ''), jn: String(r[6] || ''), w: r[7] === 'ถอน' ? 1 : 0, u: ms_(r[8]),
             s: String(r[9] || ''), fw: /^fw:/.test(r[10]) ? String(r[10]).slice(3) : '', link: /^link:/.test(r[10]) ? String(r[10]).slice(5) : '' };
  }).filter(function (x) { return x.id && x.d && x.a > 0; });
}
function itemRow_(x) {
  return [x.id, serial_(x.d), x.t === 'in' ? 'รายรับ' : 'รายจ่าย', x.c, x.a, x.n || '', x.jn || '',
          x.c === SAVE && x.t === 'out' ? (x.w ? 'ถอน' : 'ฝาก') : '', new Date(x.u || Date.now()),
          x.s || '', x.fw ? 'fw:' + x.fw : x.link ? 'link:' + x.link : ''];
}

function apply_(b) {
  var ss = ss_(), sh = ss.getSheetByName(T_ITEMS);
  var ops = b.ops || [];
  if (ops.length) {
    var cur = readItems_(), byId = {};
    cur.forEach(function (x) { byId[x.id] = x; });
    var dels = [];
    ops.forEach(function (op) {
      if (op.op === 'del') { if (byId[op.id]) { dels.push(byId[op.id].row); delete byId[op.id]; } return; }
      var x = op.item; if (!x || !x.id || !x.d || !(x.a > 0)) return;
      var old = byId[x.id];
      if (old) {
        if (old.u > (x.u || 0)) return; /* sheet copy is newer */
        sh.getRange(old.row, 1, 1, H_ITEMS.length).setValues([itemRow_(x)]);
        old.u = x.u;
      } else {
        sh.appendRow(itemRow_(x));
        byId[x.id] = { row: sh.getLastRow(), u: x.u, id: x.id };
      }
    });
    dels.sort(function (a, c) { return c - a; }).forEach(function (r) { sh.deleteRow(r); });
    sh.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  }
  if (b.notes) {
    var nt = ss.getSheetByName(T_NOTES), have = {};
    var nv = nt.getLastRow() > 1 ? nt.getRange(2, 1, nt.getLastRow() - 1, 4).getValues() : [];
    nv.forEach(function (r, i) { have[String(r[0])] = { row: i + 2, u: ms_(r[3]) }; });
    Object.keys(b.notes).forEach(function (k) {
      var n = b.notes[k]; if (!/^\d{4}-\d{2}$/.test(k) || !n) return;
      var row = [k, n.s || '', n.v || '', new Date(n.u || Date.now())];
      if (have[k]) { if (have[k].u >= (n.u || 0)) return; nt.getRange(have[k].row, 1, 1, 4).setValues([row]); }
      else nt.appendRow(row);
    });
  }
  if (b.settings) {
    var budgetWon = false;
    ['budget', 'rec', 'goals'].forEach(function (k) {
      var s = b.settings[k]; if (!s) return;
      var cur = getSetting_(k);
      if (!cur || (cur.u || 0) < (s.u || 0)) { setSetting_(k, JSON.stringify(s.v), s.u || Date.now()); if (k === 'budget') budgetWon = true; }
    });
    if (budgetWon) writeBudgets_();
  }
  try { writeCycles_(true); } catch (e) { Logger.log('writeCycles_: ' + e); }
}

function dump_() {
  var items = readItems_().map(function (x) { delete x.row; if (!x.s) delete x.s; if (!x.fw) delete x.fw; if (!x.link) delete x.link; return x; });
  var notes = {}, nt = ss_().getSheetByName(T_NOTES);
  if (nt.getLastRow() > 1) nt.getRange(2, 1, nt.getLastRow() - 1, 4).getValues().forEach(function (r) {
    var k = r[0] instanceof Date ? Utilities.formatDate(r[0], tz_(), 'yyyy-MM') : String(r[0]);
    if (/^\d{4}-\d{2}$/.test(k)) notes[k] = { m: k, s: String(r[1] || ''), v: String(r[2] || ''), u: ms_(r[3]) };
  });
  var settings = {};
  ['budget', 'rec', 'goals'].forEach(function (k) { var s = getSetting_(k); if (s) { try { settings[k] = { v: JSON.parse(s.v), u: s.u }; } catch (e) {} } });
  return { ok: true, items: items, notes: notes, settings: settings, at: Date.now() };
}

function getSetting_(k) {
  var st = ss_().getSheetByName(T_SET); if (!st || st.getLastRow() < 2) return null;
  var v = st.getRange(2, 1, st.getLastRow() - 1, 3).getValues();
  for (var i = 0; i < v.length; i++) if (v[i][0] === k) return { v: String(v[i][1]), u: ms_(v[i][2]), row: i + 2 };
  return null;
}
function setSetting_(k, val, u) {
  var st = ss_().getSheetByName(T_SET), cur = getSetting_(k), row = [k, val, u ? new Date(u) : ''];
  if (cur) st.getRange(cur.row, 1, 1, 3).setValues([row]); else st.appendRow(row);
}
function stampMissing_() {
  var sh = ss_().getSheetByName(T_ITEMS), n = sh.getLastRow() - 1; if (n < 1) return;
  var v = sh.getRange(2, 1, n, H_ITEMS.length).getValues(), now = new Date(), changed = false;
  v.forEach(function (r, i) {
    if ((r[1] || r[4]) && !r[0]) { r[0] = 's' + now.getTime().toString(36) + i; changed = true; }
    if ((r[1] || r[4]) && !r[8]) { r[8] = now; changed = true; }
  });
  if (changed) sh.getRange(2, 1, n, H_ITEMS.length).setValues(v);
}

/* run once: fix rows whose year was saved as a Buddhist year */
function repairDates() {
  var sh = ss_().getSheetByName(T_ITEMS), n = sh.getLastRow() - 1, fixed = 0;
  if (n < 1) return 0;
  var rg = sh.getRange(2, 2, n, 1), v = rg.getValues();
  v.forEach(function (r) {
    if (r[0] instanceof Date && r[0].getFullYear() > 2400) { r[0] = fixDate_(r[0]); fixed++; }
    else if (typeof r[0] === 'string' && ymd_(r[0])) { r[0] = serial_(ymd_(r[0])); fixed++; }
  });
  if (fixed) { rg.setValues(v); rg.setNumberFormat('dd/mm/yyyy'); }
  var msg = 'แก้วันที่แล้ว ' + fixed + ' รายการ';
  Logger.log(msg);
  return msg;
}

/* ---------------- guards for one-time functions ---------------- */
function done_(flag) { return !!PropertiesService.getScriptProperties().getProperty(flag); }
function markDone_(flag) { PropertiesService.getScriptProperties().setProperty(flag, new Date().toISOString()); }
function refuse_(msg) { Logger.log(msg); try { SpreadsheetApp.getUi().alert(msg); } catch (e) {} return msg; }
function hasTab_(prefix) { return ss_().getSheets().some(function (s) { return s.getName().indexOf(prefix) === 0; }); }
function hasOldCats_(items) { return items.some(function (x) { return OLD_CATS.indexOf(x.c) >= 0; }); }
/* migrateCategories was run before these flags existed: its backup tab, or data without any old name, counts */
function migrated_(items) { return done_('DONE_MIGRATE') || hasTab_('แอพ_รายการ_ก่อนหมวดใหม่_') || (items.length > 0 && !hasOldCats_(items)); }

/* ---------------- import from the old "Transaction" tab ---------------- */
function importOldTransactions_() {
  var ss = ss_(), src = ss.getSheetByName('Transaction'), dst = ss.getSheetByName(T_ITEMS);
  if (!src || done_('DONE_IMPORT') || dst.getLastRow() > 1) return 0;
  var v = src.getDataRange().getValues(), hr = -1, col = {};
  for (var r = 0; r < Math.min(v.length, 30) && hr < 0; r++) {
    var row = v[r].map(function (x) { return String(x).trim(); });
    if (row.indexOf('วันที่') >= 0 && row.join('|').indexOf('จำนวน') >= 0) {
      hr = r;
      row.forEach(function (h, c) {
        if (h === 'วันที่') col.d = c;
        else if (h.indexOf('ประเภท') === 0) col.t = c;
        else if (h.indexOf('หมวด') === 0) col.c = c;
        else if (h.indexOf('จำนวน') === 0) col.a = c;
        else if (h.indexOf('รายละเอียด') === 0 || h.indexOf('หมายเหตุ') === 0) col.n = c;
      });
    }
  }
  if (hr < 0 || col.d === undefined || col.a === undefined) return 0;
  var have = {}; readItems_().forEach(function (x) { have[x.id] = 1; });
  var rows = [], now = new Date();
  for (var i = hr + 1; i < v.length; i++) {
    var d = ymd_(v[i][col.d]), a = Math.abs(+String(v[i][col.a]).replace(/[,฿\s]/g, '') || 0);
    if (!d || !(a > 0)) continue;
    var id = 'imp-' + (i + 1); if (have[id]) continue;
    var t = col.t !== undefined && String(v[i][col.t]).indexOf('รับ') >= 0 ? 'in' : 'out';
    var c = col.c !== undefined ? String(v[i][col.c] || '').trim() : '';
    if (!c) c = 'อื่นๆ';
    rows.push(itemRow_({ id: id, d: d, t: t, c: c, a: a, n: col.n !== undefined ? String(v[i][col.n] || '') : '', u: now.getTime() }));
  }
  if (rows.length) dst.getRange(dst.getLastRow() + 1, 1, rows.length, H_ITEMS.length).setValues(rows);
  return rows.length;
}

/* ---------------- dashboard tab with formulas ---------------- */
function rebuildDashboard() { buildDashboard_(); return 'สร้างหน้า แอพ_ภาพรวม ใหม่แล้ว'; }

/* ---------------- salary cycles (same rule as the app's salaryMap/periodFor) ---------------- */
function shiftMonth_(k, n) { var p = k.split('-'), m = +p[0] * 12 + (+p[1] - 1) + n; return Math.floor(m / 12) + '-' + pad_(m % 12 + 1); }
function dayBefore_(ymd) { var p = ymd.split('-'); return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]) - 86400000).toISOString().slice(0, 10); }
function dayAfter_(ymd) { var p = ymd.split('-'); return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]) + 86400000).toISOString().slice(0, 10); }
/* label month -> salary date that starts it; `sal` is sorted and unique */
function salaryMap_(sal) {
  var dated = {}, map = {};
  sal.forEach(function (d) { dated[d.slice(0, 7)] = 1; });
  sal.forEach(function (s) {
    var m = s.slice(0, 7);
    if (!map[m]) { map[m] = s; return; }
    var nx = shiftMonth_(m, 1), pv = shiftMonth_(m, -1);
    if (!dated[nx] && !map[nx]) map[nx] = s;
    else if (!map[nx] && !dated[pv] && !map[pv]) { /* !map[nx]: keeps labels in date order */ map[pv] = map[m]; map[m] = s; }
  });
  return map;
}
/* a cycle ends the day before the next salary, but never after the end of the month following its salary date
   (unless the next salary is labelled the very next month: then nothing else could take the leftover days) */
function cycleEnd_(map, keys, i) {
  var s = map[keys[i]], p = s.slice(0, 7), cap = dayBefore_(shiftMonth_(p, 2) + '-01');
  if (i + 1 >= keys.length) return cap;
  var e = dayBefore_(map[keys[i + 1]]);
  return e < cap || keys[i + 1] === shiftMonth_(keys[i], 1) ? e : cap;
}
/* one row {k, start, end} per label month, from the month before the first cycle to 3 years ahead.
   A month with no days of its own has end < start. */
function cycles_(items, todayKey) {
  var sal = uniq_(items.filter(function (x) { return x.t === 'in' && x.c === 'เงินเดือน' && !x.w; }).map(function (x) { return x.d; })).sort();
  if (!sal.length) return [];
  var map = salaryMap_(sal), keys = Object.keys(map).sort(), out = [];
  var now = todayKey || Utilities.formatDate(new Date(), tz_(), 'yyyy-MM');
  var lastKey = keys[keys.length - 1], until = shiftMonth_(lastKey > now ? lastKey : now, 36);
  for (var k = shiftMonth_(keys[0], -1); k <= until; k = shiftMonth_(k, 1)) {
    var i = keys.indexOf(k), start, end;
    if (i >= 0) { start = map[k]; end = cycleEnd_(map, keys, i); }
    else { /* calendar month clipped to the neighbouring cycles; the month before a cycle also runs up to its salary */
      var j = keys.length - 1; while (j >= 0 && keys[j] > k) j--;
      var ms = k + '-01', me = dayBefore_(shiftMonth_(k, 1) + '-01');
      var nx = keys[j + 1], after = j >= 0 ? dayAfter_(cycleEnd_(map, keys, j)) : ms, before = nx ? dayBefore_(map[nx]) : me;
      start = after > ms ? after : ms;
      end = nx && (k === shiftMonth_(nx, -1) || before < me) ? before : me;
      if (start > end) { start = ms; end = dayBefore_(ms); }
    }
    out.push({ k: k, start: start, end: end });
  }
  return out;
}
/* refresh the helper table; create = false (simple trigger) only updates an existing one */
function writeCycles_(create) {
  var ss = ss_(), sh = ss.getSheetByName(T_CYC);
  if (!ss.getSheetByName(T_ITEMS)) return;
  if (!sh) {
    if (!create) return;
    var active = ss.getActiveSheet();
    sh = ss.insertSheet(T_CYC, ss.getSheets().length);
    sh.getRange(1, 1, 1, 3).setValues([['เดือน', 'เริ่ม', 'สิ้นสุด']]).setFontWeight('bold');
    sh.hideSheet();
    if (active) ss.setActiveSheet(active);
  }
  var rows = cycles_(readItems_()).map(function (r) { return [r.k + '-01', r.start, r.end]; });
  var n = sh.getLastRow() - 1, cur = n > 0 ? sh.getRange(2, 1, n, 3).getValues() : [];
  if (JSON.stringify(cur.map(function (r) { return r.map(ymd_); })) === JSON.stringify(rows)) return;
  if (n > 0) sh.getRange(2, 1, n, 3).clearContent();
  if (!rows.length) return;
  if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
  sh.getRange(2, 1, rows.length, 3).setValues(rows.map(function (r) { return r.map(serial_); })).setNumberFormat('dd/mm/yyyy');
}

/* start / end of the period whose label month is the date in cell `m`: looked up in แอพ_รอบ
   (เดือนปฏิทิน chosen, or month not in the table → calendar month) */
function periodStart_(m) {
  return '=LET(ms,EOMONTH(' + m + ',-1)+1,x,IFERROR(VLOOKUP(ms,\'' + T_CYC + '\'!$A:$C,2,FALSE),""),IF(OR($C$3="เดือนปฏิทิน",x=""),ms,x))';
}
function periodEnd_(m) {
  return '=LET(ms,EOMONTH(' + m + ',-1)+1,x,IFERROR(VLOOKUP(ms,\'' + T_CYC + '\'!$A:$C,3,FALSE),""),IF(OR($C$3="เดือนปฏิทิน",x=""),EOMONTH(' + m + ',0),x))';
}

function buildDashboard_() {
  var ss = ss_(), sh = ss.getSheetByName(T_DASH);
  if (sh) { sh.getCharts().forEach(function (c) { sh.removeChart(c); }); sh.clear(); sh.clearConditionalFormatRules(); sh.getDataRange().setDataValidation(null); try { sh.showColumns(1, sh.getMaxColumns()); } catch (e) {} }
  else sh = ss.insertSheet(T_DASH, 0);
  writeCycles_(true); /* the formulas below look the periods up in it */
  var I = "'" + T_ITEMS + "'!";
  var D = I + '$B:$B', T = I + '$C:$C', C = I + '$D:$D', A = I + '$E:$E', W = I + '$H:$H', K = I + '$K:$K';
  var NP = ',' + K + ',"="'; /* rows not paired with a savings withdrawal (expense paid from savings + its withdrawal cancel out) */
  var R = function (start, end) { return D + ',">="&' + start + ',' + D + ',"<="&' + end; };
  var s0 = '$L$2', s1 = '$M$2';

  sh.setColumnWidths(1, 8, 110); sh.setColumnWidth(2, 140); sh.setColumnWidth(5, 140);
  sh.getRange('B1').setValue('ภาพรวมจากแอพ').setFontSize(16).setFontWeight('bold');
  sh.getRange('B2').setValue('เดือน').setFontWeight('bold');
  var today = new Date();
  sh.getRange('C2').setValue(new Date(today.getFullYear(), today.getMonth(), 1)).setNumberFormat('mmmm yyyy')
    .setBackground('#fbbc04').setFontWeight('bold').setFontSize(13)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build()).setNote('พิมพ์วันที่ใดก็ได้ในเดือนที่อยากดู เช่น 1/11/2026');
  sh.getRange('B3').setValue('นับแบบ').setFontWeight('bold');
  sh.getRange('C3').setValue('รอบเงินเดือน').setBackground('#fff2cc')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['รอบเงินเดือน', 'เดือนปฏิทิน'], true).build())
    .setNote('รอบเงินเดือน = นับตั้งแต่วันที่เงินเดือนเข้า ถึงวันก่อนเงินเดือนก้อนถัดไป (ตรงกับแอพ)');
  /* hidden helpers: start/end of the selected period */
  sh.getRange('L1:M1').setValues([['เริ่ม', 'สิ้นสุด']]);
  sh.getRange('L2').setFormula(periodStart_('$C$2')).setNumberFormat('dd/mm/yyyy');
  sh.getRange('M2').setFormula(periodEnd_('$C$2')).setNumberFormat('dd/mm/yyyy');
  sh.getRange('B9').setFormula('=IF($M$2<$L$2,"ช่วง: รวมอยู่ในรอบเงินเดือนก่อนหน้า","ช่วง: "&TEXT($L$2,"d/m/yyyy")&" – "&TEXT($M$2,"d/m/yyyy"))').setFontColor('#666666');

  var inF = 'SUMIFS(' + A + ',' + T + ',"รายรับ",' + R(s0, s1) + ')';
  var allOut = 'SUMIFS(' + A + ',' + T + ',"รายจ่าย"' + NP + ',' + R(s0, s1) + ')';
  var saveIn = 'SUMIFS(' + A + ',' + T + ',"รายจ่าย",' + C + ',"' + SAVE + '",' + W + ',"<>ถอน"' + NP + ',' + R(s0, s1) + ')';
  var saveW = 'SUMIFS(' + A + ',' + T + ',"รายจ่าย",' + C + ',"' + SAVE + '",' + W + ',"ถอน"' + NP + ',' + R(s0, s1) + ')';
  var saveAll = 'SUMIFS(' + A + ',' + T + ',"รายจ่าย",' + C + ',"' + SAVE + '"' + NP + ',' + R(s0, s1) + ')';
  var fromSave = 'SUMIFS(' + A + ',' + T + ',"รายจ่าย",' + K + ',"fw:*",' + R(s0, s1) + ')';
  sh.getRange('B4:C7').setValues([['รายรับ', ''], ['รายจ่าย', ''], ['เงินเก็บ', ''], ['คงเหลือ', '']]);
  sh.getRange('C4').setFormula('=' + inF);
  sh.getRange('C5').setFormula('=' + allOut + '-' + saveAll);
  sh.getRange('C6').setFormula('=' + saveIn + '-' + saveW);
  sh.getRange('C7').setFormula('=C4-C5-C6');
  sh.getRange('B4:B7').setFontWeight('bold');
  sh.getRange('B4:C4').setBackground('#d9ead3'); sh.getRange('B5:C5').setBackground('#f4cccc');
  sh.getRange('B6:C6').setBackground('#c9daf8'); sh.getRange('B7:C7').setBackground('#fff2cc').setFontWeight('bold');
  sh.getRange('C4:C7').setNumberFormat('฿#,##0.00');
  sh.getRange('B10').setFormula('=IF(' + fromSave + '>0,"จ่ายจากเงินเก็บ "&TEXT(' + fromSave + ',"฿#,##0.00")&" (แยกไว้ ไม่นับในรายจ่าย)","")').setFontColor('#7b5cd6');
  sh.getRange('B8').setFormula('=IF(C4>0,"ออม "&TEXT(C6/C4,"0%")&" · ใช้จ่าย "&TEXT(C5/C4,"0%"),"")').setFontColor('#666666');

  /* expense categories with budget */
  sh.getRange('E3:H3').setValues([['รายจ่ายตามหมวด', 'จำนวน', 'งบ/เดือน', 'สถานะ']]).setFontWeight('bold').setBackground('#f4cccc');
  var outCats = CAT_OUT.filter(function (c) { return c !== SAVE; });
  outCats.forEach(function (c, i) {
    var r = 4 + i;
    sh.getRange(r, 5).setValue(c);
    sh.getRange(r, 6).setFormula('=SUMIFS(' + A + ',' + T + ',"รายจ่าย",' + C + ',E' + r + NP + ',' + R(s0, s1) + ')');
    sh.getRange(r, 8).setFormula('=IF(G' + r + '="","",IF(F' + r + '>G' + r + ',"เกินงบ "&TEXT(F' + r + '-G' + r + ',"#,##0"),"เหลือ "&TEXT(G' + r + '-F' + r + ',"#,##0")))');
  });
  var last = 3 + outCats.length;
  sh.getRange('F4:G' + last).setNumberFormat('฿#,##0.00');
  sh.getRange('E' + (last + 1)).setValue('รวม').setFontWeight('bold');
  sh.getRange('F' + (last + 1)).setFormula('=SUM(F4:F' + last + ')').setNumberFormat('฿#,##0.00').setFontWeight('bold');
  var cf = sh.getConditionalFormatRules();
  cf.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('เกินงบ').setFontColor('#c5221f').setBold(true).setRanges([sh.getRange('H4:H' + last)]).build());
  sh.setConditionalFormatRules(cf);

  /* income categories */
  var ir = last + 3;
  sh.getRange(ir, 5, 1, 2).setValues([['รายรับตามหมวด', 'จำนวน']]).setFontWeight('bold').setBackground('#d9ead3');
  CAT_IN.forEach(function (c, i) {
    var r = ir + 1 + i;
    sh.getRange(r, 5).setValue(c);
    sh.getRange(r, 6).setFormula('=SUMIFS(' + A + ',' + T + ',"รายรับ",' + C + ',E' + r + ',' + R(s0, s1) + ')').setNumberFormat('฿#,##0.00');
  });

  /* last 12 periods (below everything else, so nothing overlaps) */
  var mr = ir + CAT_IN.length + 3;
  sh.getRange(mr, 2, 1, 4).setValues([['12 เดือนล่าสุด', 'รายรับ', 'รายจ่าย', 'เงินเก็บ']]);
  sh.getRange(mr, 2, 1, 4).setFontWeight('bold').setBackground('#fff2cc');
  for (var i = 0; i < 12; i++) {
    var r = mr + 1 + i, m0 = '$L' + r, m1 = '$M' + r;
    sh.getRange(r, 2).setFormula('=EDATE($C$2,' + (i - 11) + ')').setNumberFormat('mmm yy');
    sh.getRange(r, 12).setFormula(periodStart_('$B' + r)).setNumberFormat('dd/mm/yyyy');
    sh.getRange(r, 13).setFormula(periodEnd_('$B' + r)).setNumberFormat('dd/mm/yyyy');
    sh.getRange(r, 3).setFormula('=SUMIFS(' + A + ',' + T + ',"รายรับ",' + R(m0, m1) + ')');
    sh.getRange(r, 4).setFormula('=SUMIFS(' + A + ',' + T + ',"รายจ่าย"' + NP + ',' + R(m0, m1) + ')-SUMIFS(' + A + ',' + T + ',"รายจ่าย",' + C + ',"' + SAVE + '"' + NP + ',' + R(m0, m1) + ')');
    sh.getRange(r, 5).setFormula('=SUMIFS(' + A + ',' + T + ',"รายจ่าย",' + C + ',"' + SAVE + '",' + W + ',"<>ถอน"' + NP + ',' + R(m0, m1) + ')-SUMIFS(' + A + ',' + T + ',"รายจ่าย",' + C + ',"' + SAVE + '",' + W + ',"ถอน"' + NP + ',' + R(m0, m1) + ')');
  }
  sh.getRange(mr + 1, 3, 12, 3).setNumberFormat('#,##0');
  sh.hideColumns(12, 2);

  var bar = sh.newChart().asColumnChart().addRange(sh.getRange(mr, 2, 13, 4))
    .setNumHeaders(1).setOption('title', 'รายรับ / รายจ่าย / เงินเก็บ รายเดือน')
    .setOption('colors', ['#34a853', '#e8453c', '#1a5fd0']).setOption('legend', { position: 'bottom' })
    .setPosition(mr + 14, 2, 0, 0).setOption('width', 620).setOption('height', 300).build();
  sh.insertChart(bar);
  var pie = sh.newChart().asPieChart().addRange(sh.getRange('E3:F' + last)).setNumHeaders(1)
    .setOption('title', 'สัดส่วนรายจ่ายเดือนที่เลือก').setOption('pieHole', 0.5)
    .setOption('colors', ['#4285f4', '#a142f4', '#f9ab00', '#e8710a', '#e8453c', '#12b5cb', '#9aa0a6'])
    .setPosition(mr, 7, 0, 0).setOption('width', 420).setOption('height', 300).build();
  sh.insertChart(pie);
  sh.setFrozenRows(3);
  writeBudgets_();
}

/* copy budgets from the app's settings into the dashboard's "งบ/เดือน" column */
function writeBudgets_() {
  var sh = ss_().getSheetByName(T_DASH); if (!sh) return;
  var s = getSetting_('budget'), b = {};
  try { b = s ? JSON.parse(s.v) : {}; } catch (e) {}
  var outCats = CAT_OUT.filter(function (c) { return c !== SAVE; });
  sh.getRange(4, 7, outCats.length, 1).setValues(outCats.map(function (c) { return [b[c] || '']; }));
}

/* ================================================================
 * ให้ยอดใน แอพ_รายการ ตรงกับแท็บรายเดือนเดิม (ธ.ค. 2568 – พ.ย. 2569)
 * รันครั้งเดียว: เลือกฟังก์ชัน matchMonthTabs แล้วกด เรียกใช้
 * - หมวดที่รายการตรงกับแท็บรายเดือนอยู่แล้ว: เก็บไว้ตามเดิม
 * - หมวดที่ไม่ตรง: แทนด้วยยอดรวมจากแท็บรายเดือน 1 รายการ (รายละเอียดเดิมอยู่ในโน้ต)
 * - สำรอง แอพ_รายการ ไว้ก่อนเสมอ
 * - ดึง "สรุปประจำเดือน" และ "เงินเก็บประจำเดือน" มาใส่ แอพ_บันทึก ด้วย
 * ================================================================ */
var MONTH_TABS = {
  'ธันวา2568': '2025-12', 'มกราคม2569': '2026-01', 'กุมภาพันธ์2569': '2026-02', 'มีนาคม2569': '2026-03',
  'สิงหาคม69': '2026-08', 'กันยายน69': '2026-09', 'คุลาคม69': '2026-10', 'ตุลาคม69': '2026-10', 'พฤศจิกายน69': '2026-11'
};
function readMonthTab_(sh) {
  var v = sh.getDataRange().getValues(), out = { 'in': {}, out: {} };
  for (var r = 0; r < v.length; r++) for (var c = 0; c < v[r].length - 1; c++) {
    if (String(v[r][c]).trim() !== 'หมวดหมู่') continue;
    var first = String((v[r + 1] || [])[c] || '').trim(), t = CAT_IN.indexOf(first) >= 0 && first !== 'อื่นๆ' ? 'in' : 'out';
    for (var k = r + 1; k < v.length; k++) {
      var cat = String(v[k][c] || '').trim(); if (!cat) break;
      out[t][cat] = Math.round((+String(v[k][c + 1]).replace(/[,฿\s]/g, '') || 0) * 100) / 100;
    }
  }
  return out;
}
/* pure planner (tested separately): which item ids to delete and which totals to add */
function planMatch_(items, targets, tabName, month, now) {
  var del = [], add = [], log = [];
  var mine = items.filter(function (x) { return x.d.slice(0, 7) === month; });
  var keys = {};
  ['in', 'out'].forEach(function (t) { Object.keys(targets[t]).forEach(function (c) { keys[t + '|' + c] = 1; }); });
  mine.forEach(function (x) { keys[x.t + '|' + x.c] = 1; });
  Object.keys(keys).forEach(function (k) {
    var t = k.split('|')[0], c = k.slice(t.length + 1);
    var tg = (targets[t] && targets[t][c]) || 0;
    var group = mine.filter(function (x) { return x.t === t && x.c === c; });
    var cur = Math.round(group.reduce(function (s, x) { return s + (x.w ? -x.a : x.a); }, 0) * 100) / 100;
    if (Math.abs(cur - tg) < 0.005) return;
    group.forEach(function (x) { del.push(x.id); });
    if (tg > 0) {
      var notes = group.map(function (x) { return (x.n || x.c) + ' ' + x.a; }).join(', ');
      var last = group.reduce(function (d, x) { return x.d > d ? x.d : d; }, month + '-01');
      add.push({ id: 'tab-' + month + '-' + t + '-' + c, d: last, t: t, c: c, a: tg,
                 n: 'ยอดรวมจากแท็บ ' + tabName + (notes ? ' (เดิม: ' + notes + ')' : ''), u: now });
    }
    log.push(month + ' ' + c + ': ' + cur + ' → ' + tg);
  });
  return { del: del, add: add, log: log };
}
function matchMonthTabs() {
  var ss = ss_(), it = ss.getSheetByName(T_ITEMS);
  if (migrated_(readItems_())) return refuse_('ย้ายหมวดใหม่ไปแล้ว จึงใช้ matchMonthTabs ไม่ได้ (หมวดในแท็บรายเดือนเก่าไม่ตรงกับหมวดใหม่) — ไม่ได้แก้ข้อมูลใด ๆ');
  if (done_('DONE_MATCH') || hasTab_('แอพ_รายการ_สำรอง_')) return refuse_('เคยรัน matchMonthTabs ไปแล้ว — ไม่ได้แก้ข้อมูลใด ๆ');
  var ui;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { return refuse_('ต้องรันจากหน้าชีตที่เปิดอยู่ เพื่อกดยืนยันก่อน'); }
  if (ui.alert('ยืนยันการปรับยอดตามแท็บรายเดือน', 'รายการที่ยอดไม่ตรงกับแท็บรายเดือนเก่าจะถูกลบและแทนด้วยยอดรวม (สำรองแท็บ แอพ_รายการ ไว้ก่อน) ดำเนินการต่อไหม?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return 'ยกเลิก ไม่ได้แก้ข้อมูล';
  var stamp = Utilities.formatDate(new Date(), tz_(), 'yyyyMMdd-HHmm');
  it.copyTo(ss).setName('แอพ_รายการ_สำรอง_' + stamp);
  var items = readItems_(), now = Date.now(), delIds = {}, adds = [], log = [];
  Object.keys(MONTH_TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name); if (!sh) return;
    var plan = planMatch_(items.filter(function (x) { return !delIds[x.id]; }), readMonthTab_(sh), name, MONTH_TABS[name], now);
    plan.del.forEach(function (id) { delIds[id] = 1; });
    adds = adds.concat(plan.add); log = log.concat(plan.log);
  });
  var rows = items.filter(function (x) { return delIds[x.id]; }).map(function (x) { return x.row; }).sort(function (a, b) { return b - a; });
  rows.forEach(function (r) { it.deleteRow(r); });
  if (adds.length) it.getRange(it.getLastRow() + 1, 1, adds.length, H_ITEMS.length).setValues(adds.map(itemRow_));
  it.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  var nn = importMonthNotes_();
  markDone_('DONE_MATCH');
  var msg = 'ปรับให้ตรงแท็บรายเดือนแล้ว\nแทนที่ ' + rows.length + ' รายการ ด้วยยอดรวม ' + adds.length + ' รายการ\nนำบันทึกประจำเดือนเข้า ' + nn + ' เดือน\nสำรองไว้ที่แท็บ แอพ_รายการ_สำรอง_' + stamp + '\n\n' + log.join('\n');
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg.split('\n\n')[0]); } catch (e) {}
  return msg;
}
/* "สรุปประจำเดือน" and "เงินเก็บประจำเดือน" tabs → แอพ_บันทึก */
function importMonthNotes_() {
  var ss = ss_(), nt = ss.getSheetByName(T_NOTES), have = {}, merged = {};
  if (nt.getLastRow() > 1) nt.getRange(2, 1, nt.getLastRow() - 1, 4).getValues().forEach(function (r, i) { have[String(r[0])] = { row: i + 2, s: String(r[1] || ''), v: String(r[2] || '') }; });
  [['สรุปประจำเดือน', 's'], ['เงินเก็บประจำเดือน', 'v']].forEach(function (p) {
    var sh = ss.getSheetByName(p[0]); if (!sh) return;
    sh.getDataRange().getValues().forEach(function (r) {
      var key = monthKey_(r[0]), text = r.slice(1).map(String).filter(function (x) { return x.trim(); }).join(' ').trim();
      if (!key || !text) return;
      merged[key] = merged[key] || { s: '', v: '' };
      merged[key][p[1]] = (merged[key][p[1]] ? merged[key][p[1]] + ' / ' : '') + text;
    });
  });
  var n = 0, now = new Date();
  Object.keys(merged).forEach(function (k) {
    var h = have[k], s = merged[k].s, v = merged[k].v;
    if (h) { if (!h.s && s || !h.v && v) { nt.getRange(h.row, 2, 1, 3).setValues([[h.s || s, h.v || v, now]]); n++; } }
    else { nt.appendRow([k, s, v, now]); n++; }
  });
  return n;
}
function monthKey_(v) {
  if (v instanceof Date) { var d = fixDate_(v); return d.getFullYear() + '-' + pad_(d.getMonth() + 1); }
  var m = String(v || '').match(/(\d{1,2})\s*\/\s*(\d{2,4})/); if (!m) return '';
  var y = +m[2]; if (y < 100) y += 2500; if (y > 2400) y -= 543;
  var mo = +m[1]; if (mo < 1 || mo > 12) return '';
  return y + '-' + pad_(mo);
}

/* category dropdown on แอพ_รายการ */
function applyCatRule_(it) {
  var catRule = SpreadsheetApp.newDataValidation().requireValueInList(uniq_(CAT_IN.concat(CAT_OUT)), true).setAllowInvalid(true).build();
  it.getRange('D2:D').setDataValidation(catRule);
  it.getRange(1, 1, 1, H_ITEMS.length).setValues([H_ITEMS]).setFontWeight('bold').setBackground('#fbbc04');
  it.setColumnWidth(10, 120);
}

/* ================================================================
 * ย้ายรายการเก่าเข้าหมวดใหม่ (รันครั้งเดียว: เลือก migrateCategories แล้วกด เรียกใช้)
 * สำรอง แอพ_รายการ ไว้ก่อนเสมอ
 * ================================================================ */
function reclass_(x) {
  var n = (x.n || '').toLowerCase(), has = function () { for (var i = 0; i < arguments.length; i++) if (n.indexOf(arguments[i]) >= 0) return true; return false; };
  var r = { t: x.t, c: x.c, w: x.w || 0 };
  if (x.t === 'in') {
    if (has('ot')) r.c = 'OT';
    else if (x.c === 'อื่นๆ' && has('เงินเก็บ')) { r.t = 'out'; r.c = SAVE; r.w = 1; }
    return r;
  }
  if (x.c === SAVE) return r;
  if (CAT_OUT.indexOf(x.c) >= 0 && ['อื่นๆ'].indexOf(x.c) < 0 && ['ค่าอาหาร', 'ค่าเดินทาง', 'ครอบครัว'].indexOf(x.c) < 0) return r; /* already a new category */
  if (has('ผ่อน', 'จ่าย shopee', 'หนี้', 'คืนเงิน')) r.c = 'ผ่อน/หนี้';
  else if (has('ค่าห้อง', 'เงินห้อง')) r.c = 'ที่พัก';
  else if (x.c === 'ค่าโทรศัพท์' || has('เน็ต', 'ซิม', 'ค่าโทร')) r.c = 'โทรศัพท์/เน็ต';
  else if (has('เมม', 'โดเนท', 'ถ้วย', 'ม๋า', 'pares') || /^โด/.test(n)) r.c = 'เมม/โดเนท';
  else if (has('youtube', 'ยูทูป', 'discord', 'patreon', 'wuwa', 'netflix', 'spotify', 'เติมรายเดือน', 'premium', 'พรีเมี่ยม', 'claude')) r.c = 'สมาชิกรายเดือน';
  else if (has('เติม', 'poe', 'helldivers', 'แอล', 'สกิน', 'เกม', 'steam')) r.c = 'เติมเกม';
  else if (has('แฟน')) r.c = 'แฟน/ของขวัญ';
  else if (x.c === 'ค่าของใช้') r.c = 'ของใช้';
  else if (x.c === 'ความบันเทิง') r.c = 'อื่นๆ';
  return r;
}
function migrateCategories() {
  var ss = ss_(), it = ss.getSheetByName(T_ITEMS), have = readItems_();
  if (done_('DONE_MIGRATE') || !hasOldCats_(have)) return refuse_('ย้ายหมวดใหม่ไปแล้ว (ไม่มีชื่อหมวดเก่าเหลืออยู่) — ไม่ได้แก้ข้อมูลใด ๆ');
  var stamp = Utilities.formatDate(new Date(), tz_(), 'yyyyMMdd-HHmm');
  it.copyTo(ss).setName('แอพ_รายการ_ก่อนหมวดใหม่_' + stamp);
  var items = readItems_(), now = Date.now(), moved = 0, log = [];
  items.forEach(function (x) {
    var r = reclass_(x);
    if (r.c !== x.c || r.t !== x.t || (r.w || 0) !== (x.w || 0)) { log.push(x.d + ' ' + (x.n || '') + ': ' + x.c + ' → ' + (r.w && x.t === 'in' ? 'ถอนเงินเก็บ' : r.c)); x.c = r.c; x.t = r.t; x.w = r.w; x.u = now; x.dirty = 1; moved++; }
  });
  /* a savings withdrawal next to an expense of the same amount (±3 days) = "paid from savings" */
  var pairs = 0;
  items.filter(function (x) { return x.t === 'out' && x.c === SAVE && x.w && !x.link; }).forEach(function (w) {
    var e = items.filter(function (y) { return y.t === 'out' && y.c !== SAVE && !y.fw && Math.abs(y.a - w.a) < 0.005 && Math.abs(new Date(y.d) - new Date(w.d)) <= 3 * 864e5; })[0];
    if (!e) return;
    e.fw = w.id; w.link = e.id; e.u = w.u = now; e.dirty = w.dirty = 1;
    if (!w.n || /เงินเก็บ/.test(w.n)) w.n = 'ดึงมาจ่าย ' + e.c + (e.n ? ' · ' + e.n : '');
    pairs++;
  });
  items.forEach(function (x) { if (x.dirty) it.getRange(x.row, 1, 1, H_ITEMS.length).setValues([itemRow_(x)]); });
  it.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  applyCatRule_(it);
  buildDashboard_();
  markDone_('DONE_MIGRATE');
  var msg = 'ย้ายเข้าหมวดใหม่แล้ว ' + moved + ' รายการ · จับคู่ดึงเงินเก็บมาจ่าย ' + pairs + ' คู่\nสำรองไว้ที่แท็บ แอพ_รายการ_ก่อนหมวดใหม่_' + stamp + '\n\n' + log.join('\n');
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg.split('\n\n')[0]); } catch (e) {}
  return msg;
}

