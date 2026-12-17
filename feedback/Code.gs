/**
 * TADA eQMS · กล่องรับฟีดแบ็ค / แจ้งปัญหาโปรแกรม (Google Apps Script)
 * ---------------------------------------------------------------
 * ติดตั้งใน Google Sheet ของบริษัท (ส่วนขยาย > Apps Script) แล้ว Deploy เป็น Web app
 *   - Execute as: Me (บัญชีบริษัท)
 *   - Who has access: Anyone
 * เมนู "TADA eQMS" ในชีต:
 *   - ตั้งค่าครั้งแรก       : สร้างแท็บ "เรื่อง" และ "ข้อความ" กำหนดอีเมลรับแจ้งเตือน
 *   - ตอบกลับเรื่องที่เลือก : เลือกแถวในแท็บ "เรื่อง" แล้วพิมพ์คำตอบ ลูกค้าจะเห็นในแอป
 *   - เปลี่ยนอีเมลรับแจ้งเตือน
 * เปลี่ยนสถานะเรื่องได้ที่คอลัมน์ "สถานะ" (รายการเลือก) ลูกค้าจะเห็นสถานะในแอป
 */

const T_SHEET = 'เรื่อง';
const M_SHEET = 'ข้อความ';
const T_HEAD = ['เลขที่เรื่อง', 'วันที่เปิด', 'ประเภท', 'หัวข้อ', 'สถานะ', 'ฟาร์ม', 'ผู้แจ้ง', 'บทบาท', 'ติดต่อกลับ',
  'รหัสสมาชิก', 'สถานะสมาชิก', 'ข้อมูลระบบ', 'ข้อความล่าสุด', 'อัปเดตล่าสุด', 'ck'];
const M_HEAD = ['เวลา', 'เลขที่เรื่อง', 'จาก', 'ข้อความ', 'รูปแนบ', 'msgId', 'ck'];
const STATUS = { open: 'รับเรื่องแล้ว', wip: 'กำลังดำเนินการ', done: 'แก้ไขแล้ว/ปิดเรื่อง' };
const TYPES = { bug: 'แจ้งปัญหาโปรแกรม', idea: 'ข้อเสนอแนะ/ขอฟีเจอร์', q: 'สอบถามการใช้งาน', pay: 'การชำระเงิน/สมาชิก', other: 'อื่น ๆ' };
const MAX_TEXT = 5000, MAX_IMG = 3 * 1024 * 1024;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('TADA eQMS')
    .addItem('ตอบกลับเรื่องที่เลือก', 'replySelected')
    .addSeparator()
    .addItem('ตั้งค่าครั้งแรก', 'setup')
    .addItem('เปลี่ยนอีเมลรับแจ้งเตือน', 'setNotifyEmail')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  const t = sheet_(T_SHEET, T_HEAD), m = sheet_(M_SHEET, M_HEAD);
  t.hideColumns(T_HEAD.length); m.hideColumns(M_HEAD.length);
  t.setColumnWidth(4, 260); t.setColumnWidth(12, 220); t.setColumnWidth(13, 320); m.setColumnWidth(4, 420);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(Object.values(STATUS), true).build();
  t.getRange(2, 5, t.getMaxRows() - 1, 1).setDataValidation(rule);
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('NOTIFY_EMAIL')) p.setProperty('NOTIFY_EMAIL', Session.getEffectiveUser().getEmail());
  folder_();
  const sh1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1');
  if (sh1 && sh1.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(sh1);
  SpreadsheetApp.getUi().alert('ตั้งค่าเรียบร้อย\nอีเมลรับแจ้งเตือน: ' + p.getProperty('NOTIFY_EMAIL') +
    '\nขั้นต่อไป: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone) แล้วนำ URL ไปใส่ในแอป');
}

function setNotifyEmail() {
  const ui = SpreadsheetApp.getUi(), p = PropertiesService.getScriptProperties();
  const r = ui.prompt('อีเมลรับแจ้งเตือน', 'ปัจจุบัน: ' + (p.getProperty('NOTIFY_EMAIL') || '-') + '\nใส่ได้หลายอีเมล คั่นด้วยจุลภาค', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() === ui.Button.OK && r.getResponseText().trim()) {
    p.setProperty('NOTIFY_EMAIL', r.getResponseText().trim()); ui.alert('บันทึกแล้ว');
  }
}

/** แอปส่งข้อความใหม่ (ลูกค้า) */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad json' }); }
  if (d.act !== 'msg' || !d.ck || !d.ticket || !d.msg) return out_({ ok: false, err: 'bad request' });
  const tid = clean_(d.ticket.id, 40), mid = clean_(d.msg.id, 40), ck = clean_(d.ck, 64);
  if (!/^FB-[\w-]+$/.test(tid) || !mid || ck.length < 16) return out_({ ok: false, err: 'bad id' });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = sheet_(T_SHEET, T_HEAD), m = sheet_(M_SHEET, M_HEAD);
    if (find_(m, 6, mid)) return out_({ ok: true, dup: true });           // ส่งซ้ำ (เช่น เน็ตหลุดระหว่างส่ง)
    let row = find_(t, 1, tid);
    if (row && t.getRange(row, 15).getValue() !== ck) return out_({ ok: false, err: 'ticket owner mismatch' });
    const text = clean_(d.msg.text, MAX_TEXT), when = new Date();
    let img = '';
    if (d.msg.img && String(d.msg.img).length < MAX_IMG && /^data:image\/(jpeg|png);base64,/.test(d.msg.img)) {
      const [meta, b64] = d.msg.img.split(',');
      const blob = Utilities.newBlob(Utilities.base64Decode(b64), meta.slice(5, meta.indexOf(';')), tid + '-' + mid + '.jpg');
      img = folder_().createFile(blob).getUrl();
    }
    const c = d.ctx || {}, isNew = !row;
    if (isNew) {
      t.appendRow([tid, when, TYPES[d.ticket.type] || clean_(d.ticket.type, 40), clean_(d.ticket.subj, 200), STATUS.open,
        clean_(c.farm, 120), clean_(c.user, 120), clean_(c.role, 60), clean_(c.contact, 200), clean_(c.member, 40),
        clean_(c.memberSt, 60), clean_(c.sys, 1000), text.slice(0, 300), when, ck]);
      row = t.getLastRow();
    } else {
      t.getRange(row, 13, 1, 2).setValues([[text.slice(0, 300), when]]);
      if (t.getRange(row, 5).getValue() === STATUS.done) t.getRange(row, 5).setValue(STATUS.open); // ลูกค้าตอบกลับเรื่องที่ปิดแล้ว: เปิดใหม่
    }
    m.appendRow([when, tid, 'ลูกค้า', text, img, mid, ck]);
    notify_(isNew, tid, t.getRange(row, 1, 1, 14).getValues()[0], text, img);
    return out_({ ok: true });
  } finally { lock.releaseLock(); }
}

/** แอปดึงคำตอบและสถานะของเรื่องที่เครื่องนี้แจ้งไว้ */
function doGet(e) {
  const p = e.parameter || {};
  if (p.act === 'ping') return out_({ ok: true, app: 'tada-eqms-feedback' });
  if (p.act !== 'pull' || !p.ck || p.ck.length < 16) return out_({ ok: false, err: 'bad request' });
  const ck = String(p.ck);
  const t = sheet_(T_SHEET, T_HEAD), m = sheet_(M_SHEET, M_HEAD);
  const st = {}, rev = {}; Object.keys(STATUS).forEach(k => rev[STATUS[k]] = k);
  if (t.getLastRow() > 1) t.getRange(2, 1, t.getLastRow() - 1, 15).getValues()
    .forEach(r => { if (r[14] === ck) st[r[0]] = rev[r[4]] || 'open'; });
  const msgs = [];
  if (m.getLastRow() > 1) m.getRange(2, 1, m.getLastRow() - 1, 7).getValues()
    .forEach(r => { if (r[6] === ck && r[2] === 'บริษัท') msgs.push({ ticket: r[1], id: r[5], text: r[3], at: iso_(r[0]) }); });
  return out_({ ok: true, st: st, msgs: msgs });
}

/** เมนู: ตอบกลับเรื่องที่เลือกในแท็บ "เรื่อง" */
function replySelected() {
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive(), t = ss.getSheetByName(T_SHEET);
  const sel = ss.getActiveSheet().getName() === T_SHEET ? ss.getActiveRange().getRow() : 0;
  if (!t || sel < 2) { ui.alert('เปิดแท็บ "เรื่อง" แล้วคลิกแถวของเรื่องที่ต้องการตอบก่อน'); return; }
  const r = t.getRange(sel, 1, 1, 15).getValues()[0];
  const res = ui.prompt('ตอบกลับ ' + r[0], 'หัวข้อ: ' + r[3] + '\nผู้แจ้ง: ' + r[6] + ' (' + r[5] + ')\n\nพิมพ์คำตอบถึงลูกค้า:', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK || !res.getResponseText().trim()) return;
  const when = new Date(), text = clean_(res.getResponseText(), MAX_TEXT);
  sheet_(M_SHEET, M_HEAD).appendRow([when, r[0], 'บริษัท', text, '', 'co-' + Utilities.getUuid().slice(0, 12), r[14]]);
  t.getRange(sel, 13, 1, 2).setValues([['[บริษัท] ' + text.slice(0, 290), when]]);
  if (r[4] === STATUS.open) t.getRange(sel, 5).setValue(STATUS.wip);
  ui.alert('ส่งคำตอบแล้ว ลูกค้าจะเห็นในแอปเมื่อเปิดหน้า "ติดต่อ/แจ้งปัญหา" และออนไลน์');
}

// ---------- helpers ----------
function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#0b3d2e').setFontColor('#ffffff'); }
  return s;
}
function find_(s, col, v) {
  if (s.getLastRow() < 2) return 0;
  const f = s.getRange(2, col, s.getLastRow() - 1, 1).createTextFinder(String(v)).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}
function folder_() {
  const p = PropertiesService.getScriptProperties(); let id = p.getProperty('FOLDER_ID');
  try { if (id) return DriveApp.getFolderById(id); } catch (e) {}
  const f = DriveApp.createFolder('TADA eQMS - รูปแนบจากลูกค้า'); p.setProperty('FOLDER_ID', f.getId()); return f;
}
function notify_(isNew, tid, r, text, img) {
  const to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL'); if (!to) return;
  const url = SpreadsheetApp.getActive().getUrl();
  const h = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const html = '<p><b>' + (isNew ? 'เรื่องใหม่' : 'ลูกค้าตอบกลับ') + ' ' + h(tid) + '</b> · ' + h(r[2]) + '</p>' +
    '<p><b>หัวข้อ:</b> ' + h(r[3]) + '<br><b>ฟาร์ม:</b> ' + h(r[5]) + '<br><b>ผู้แจ้ง:</b> ' + h(r[6]) + ' (' + h(r[7]) + ')' +
    (r[8] ? '<br><b>ติดต่อกลับ:</b> ' + h(r[8]) : '') + (r[9] ? '<br><b>รหัสสมาชิก:</b> ' + h(r[9]) + ' ' + h(r[10]) : '') + '</p>' +
    '<blockquote style="border-left:3px solid #e4b000;padding-left:10px;white-space:pre-wrap">' + h(text) + '</blockquote>' +
    (img ? '<p><a href="' + h(img) + '">ดูรูปแนบ</a></p>' : '') +
    '<p class="sm" style="color:#666">' + h(r[11]) + '</p><p><a href="' + h(url) + '">เปิดชีตเพื่อตอบกลับ</a> (เมนู TADA eQMS &gt; ตอบกลับเรื่องที่เลือก)</p>';
  MailApp.sendEmail({ to: to, subject: '[TADA eQMS] ' + (isNew ? 'เรื่องใหม่' : 'ตอบกลับ') + ' ' + tid + ' · ' + r[3], htmlBody: html, name: 'TADA eQMS Feedback' });
}
function clean_(v, n) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, n); } // กันสูตรในชีต
function iso_(d) { return d instanceof Date ? d.toISOString() : String(d); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
