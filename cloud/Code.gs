/**
 * TADA eQMS · ระบบสำรองข้อมูลลูกค้าขึ้นคลาวด์ของบริษัท (Google Apps Script + Google Drive)
 * ------------------------------------------------------------------------------------
 * ติดตั้งใน Google Sheet ใหม่ของบริษัท (ส่วนขยาย > Apps Script) วางไฟล์นี้ทั้งไฟล์ แล้ว
 *   1) เมนู "TADA Cloud" > ตั้งค่าครั้งแรก   (สร้างแท็บ, โฟลเดอร์ "TADA eQMS Cloud" ใน Drive, ตั้งเวลาจัดการสำเนาเก่าทุกคืน)
 *   2) Deploy > New deployment > Web app  (Execute as: Me, Who has access: Anyone) แล้วนำ URL ไปใส่ในแอป
 *
 * ความปลอดภัยและการแยกข้อมูลลูกค้า
 *   - ทุกคำขอต้องแนบรหัสสมาชิก (TADA1.…) ที่บริษัทลงนามด้วย ECDSA P-256 สคริปต์ตรวจลายเซ็นทุกครั้ง
 *   - ข้อมูลของแต่ละลูกค้าอยู่ในโฟลเดอร์ของตัวเอง แยกด้วยรหัสลูกค้า (cid) ในรหัสสมาชิก
 *   - ลูกค้าอ่านได้เฉพาะไฟล์ในโฟลเดอร์ของตัวเองเท่านั้น
 *   - ระงับการใช้งานรายลูกค้าได้ที่คอลัมน์ "สถานะ" ในแท็บ "ลูกค้า"
 *
 * ความถูกต้องของข้อมูล (ALCOA+)
 *   - ทุกการส่งเก็บเป็นไฟล์ใหม่ ไม่เขียนทับ พร้อม SHA-256 ที่ตรวจตรงกับที่แอปคำนวณ
 *   - แท็บ "บันทึกการซิงก์" เป็นบันทึกแบบเพิ่มต่ออย่างเดียว แต่ละแถวผูกแฮชกับแถวก่อนหน้า (hash chain)
 *     เมนู "ตรวจความครบถ้วนของบันทึก" จะบอกถ้ามีแถวถูกแก้ไขหรือลบ
 *   - นโยบายเก็บรักษา: เก็บทุกสำเนา 7 วันล่าสุด, ฉบับสุดท้ายของแต่ละวันย้อนหลัง 365 วัน, ฉบับสุดท้ายของแต่ละเดือนตลอดไป
 */

const PUB = { x: 'cs2DdJwCcWgpMXw2Uq2GSGBv8kKrLx6JOKiRMDK6a2w', y: '14dmB-JqeVI58FaXSfG2HzhEaPCIaCaKEf1uo4RdIr0' };
const ROOT_NAME = 'TADA eQMS Cloud';
const C_SHEET = 'ลูกค้า';
const L_SHEET = 'บันทึกการซิงก์';
const C_HEAD = ['รหัสลูกค้าคลาวด์', 'บริษัท/ฟาร์ม', 'เลขที่สมาชิก', 'แพ็กเกจ', 'หมดอายุ', 'สถานะ', 'โฟลเดอร์', 'ซิงก์ล่าสุด',
  'เครื่องล่าสุด', 'ผู้ใช้ล่าสุด', 'ฟาร์มในระบบ', 'ขนาดล่าสุด (KB)', 'จำนวนครั้ง', 'ยินยอม PDPA เมื่อ', 'ผู้ให้ความยินยอม',
  'folderId', 'lastRawSha'];
const L_HEAD = ['เวลา (เซิร์ฟเวอร์)', 'รหัสลูกค้าคลาวด์', 'บริษัท', 'เลขที่สมาชิก', 'เครื่อง', 'ผู้ใช้', 'การกระทำ',
  'ขนาด (ไบต์)', 'SHA-256 ข้อมูล', 'ไฟล์ใน Drive', 'แฮชแถวก่อนหน้า', 'แฮชแถวนี้'];
const ST_ON = 'ใช้งาน', ST_OFF = 'ระงับ';
const PUSH_GRACE_DAYS = 30;            // หลังสมาชิกหมดอายุ ยังส่งสำรองได้อีก 30 วัน (ดึงข้อมูลคืนได้เสมอ)
const MAX_STATE = 40 * 1024 * 1024, MAX_FILE = 25 * 1024 * 1024;
const KEEP_ALL_DAYS = 7, KEEP_DAILY_DAYS = 365;
const TZ = 'Asia/Bangkok';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('TADA Cloud')
    .addItem('ตั้งค่าครั้งแรก', 'setup')
    .addItem('ตรวจความครบถ้วนของบันทึก (hash chain)', 'verifyLog')
    .addItem('จัดการสำเนาเก่าตามนโยบายตอนนี้', 'prune')
    .addToUi();
}

function setup() {
  const c = sheet_(C_SHEET, C_HEAD), l = sheet_(L_SHEET, L_HEAD);
  c.hideColumns(C_HEAD.length - 1, 2);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList([ST_ON, ST_OFF], true).build();
  c.getRange(2, 6, c.getMaxRows() - 1, 1).setDataValidation(rule);
  l.setColumnWidths(9, 1, 160); l.setColumnWidths(11, 2, 160);
  try { l.protect().setDescription('บันทึกการซิงก์ (append-only)').setWarningOnly(true); } catch (x) {}
  root_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'prune').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('prune').timeBased().everyDays(1).atHour(2).inTimezone(TZ).create();
  const ss = SpreadsheetApp.getActive();
  const sh1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1');
  if (sh1 && sh1.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(sh1);
  SpreadsheetApp.getUi().alert('ตั้งค่าเรียบร้อย\nโฟลเดอร์ใน Drive: ' + ROOT_NAME +
    '\nขั้นต่อไป: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone) แล้วส่ง URL ให้ผู้ดูแลแอป');
}

/* ---------------- Web app ---------------- */

function doGet() { return out_({ ok: true, app: 'TADA eQMS Cloud', v: 1 }); }

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad json' }); }
  try {
    const lic = license_(d.key);
    if (!lic) return out_({ ok: false, err: 'license' });
    const ctx = { lic: lic, cust: custKey_(lic), dev: clean_(d.dev, 40), user: clean_(d.user, 120) };
    const c = customer_(ctx, d);
    if (c.status === ST_OFF) return out_({ ok: false, err: 'suspended' });
    ctx.c = c;
    switch (d.act) {
      case 'hello': return out_({ ok: true, cust: ctx.cust, last: c.last || null });
      case 'push': return out_(push_(ctx, d));
      case 'file': return out_(putFile_(ctx, d));
      case 'flist': return out_({ ok: true, ids: fileIds_(ctx) });
      case 'list': return out_({ ok: true, items: list_(ctx) });
      case 'pull': return out_(pull_(ctx, d));
      case 'getfile': return out_(getFile_(ctx, d));
    }
    return out_({ ok: false, err: 'bad act' });
  } catch (x) {
    return out_({ ok: false, err: String(x && x.message || x).slice(0, 200) });
  }
}

function push_(ctx, d) {
  const lic = ctx.lic;
  if (Date.now() > endOf_(lic.x) + PUSH_GRACE_DAYS * 864e5) return { ok: false, err: 'expired' };
  const b64 = String(d.b64 || '');
  if (!b64 || b64.length > MAX_STATE * 1.4) return { ok: false, err: 'size' };
  const bytes = Utilities.base64Decode(b64);
  const sha = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes));
  if (sha !== String(d.sha)) return { ok: false, err: 'checksum' };
  const enc = d.enc === 'gzip' ? 'gzip' : 'none';
  let txt;
  try {
    txt = enc === 'gzip' ? Utilities.ungzip(Utilities.newBlob(bytes, 'application/x-gzip')).getDataAsString('UTF-8')
      : Utilities.newBlob(bytes).getDataAsString('UTF-8');
    const o = JSON.parse(txt);
    if (!o || !o.farms || !o.data) throw 0;
  } catch (x) { return { ok: false, err: 'bad data' }; }
  const rawSha = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, txt, Utilities.Charset.UTF_8));
  const c = ctx.c;
  if (rawSha === c.lastRawSha) return { ok: true, same: true, at: c.last, rawSha: rawSha };
  const conflict = !!(d.base && c.lastRawSha && d.base !== c.lastRawSha && c.lastDev && c.lastDev !== ctx.dev);
  const now = new Date();
  const month = sub_(sub_(folderById_(c.folderId), 'snapshots'), Utilities.formatDate(now, TZ, 'yyyy-MM'));
  const name = Utilities.formatDate(now, TZ, 'yyyy-MM-dd_HHmmss') + '_' + ctx.dev.replace(/[^\w-]/g, '') +
    (enc === 'gzip' ? '.json.gz' : '.json');
  const f = month.createFile(Utilities.newBlob(bytes, enc === 'gzip' ? 'application/gzip' : 'application/json', name));
  f.setDescription(JSON.stringify({ at: iso_(now), dev: ctx.dev, user: ctx.user, sha: sha, rawSha: rawSha, enc: enc,
    size: bytes.length, raw: txt.length, lic: lic.id }));
  const farms = (Array.isArray(d.farms) ? d.farms : []).map(x => clean_(x, 80)).join(', ').slice(0, 300);
  withLock_(() => {
    const sh = sheet_(C_SHEET, C_HEAD), r = c.row;
    sh.getRange(r, 8, 1, 6).setValues([[now, ctx.dev, ctx.user, farms, Math.round(bytes.length / 1024), (Number(sh.getRange(r, 13).getValue()) || 0) + 1]]);
    sh.getRange(r, 17).setValue(txt_(rawSha));
    log_(ctx, conflict ? 'ส่งสำเนาข้อมูล (มีสำเนาจากเครื่องอื่นก่อนหน้า ' + c.lastDev + ')' : 'ส่งสำเนาข้อมูล', bytes.length, sha, f.getId());
  });
  return { ok: true, at: iso_(now), rawSha: rawSha, file: f.getId(), conflict: conflict, prevDev: conflict ? c.lastDev : '' };
}

function putFile_(ctx, d) {
  const id = fid_(d.id), m = /^data:([\w.+\/-]*)(;[^,]*)?;base64,(.*)$/.exec(String(d.data || ''));
  if (!id || !m) return { ok: false, err: 'bad file' };
  const dir = sub_(folderById_(ctx.c.folderId), 'files');
  if (dir.getFilesByName(id).hasNext()) return { ok: true, dup: true };
  const bytes = Utilities.base64Decode(m[3]);
  if (bytes.length > MAX_FILE) return { ok: false, err: 'size' };
  const sha = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes));
  const f = dir.createFile(Utilities.newBlob(bytes, m[1] || 'application/octet-stream', id));
  f.setDescription(JSON.stringify({ at: iso_(new Date()), dev: ctx.dev, user: ctx.user, sha: sha, name: clean_(d.name, 200) }));
  withLock_(() => log_(ctx, 'ส่งไฟล์แนบ ' + clean_(d.name || id, 120), bytes.length, sha, f.getId()));
  return { ok: true, sha: sha };
}

function fileIds_(ctx) {
  const it = sub_(folderById_(ctx.c.folderId), 'files').getFiles(), ids = [];
  while (it.hasNext()) ids.push(it.next().getName());
  return ids;
}

function list_(ctx) {
  const snaps = sub_(folderById_(ctx.c.folderId), 'snapshots'), months = [], items = [];
  const it = snaps.getFolders();
  while (it.hasNext()) months.push(it.next());
  months.sort((a, b) => a.getName() < b.getName() ? 1 : -1);
  for (const m of months) {
    const fs = [], fi = m.getFiles();
    while (fi.hasNext()) fs.push(fi.next());
    fs.sort((a, b) => a.getName() < b.getName() ? 1 : -1);
    for (const f of fs) {
      let meta = {};
      try { meta = JSON.parse(f.getDescription() || '{}'); } catch (x) {}
      items.push({ id: f.getId(), name: f.getName(), at: meta.at || iso_(f.getDateCreated()), dev: meta.dev || '', user: meta.user || '', size: f.getSize() });
      if (items.length >= 40) return items;
    }
  }
  return items;
}

function pull_(ctx, d) {
  const f = ownFile_(ctx, d.id, 'snapshots', 2);
  if (!f) return { ok: false, err: 'not found' };
  let meta = {};
  try { meta = JSON.parse(f.getDescription() || '{}'); } catch (x) {}
  const bytes = f.getBlob().getBytes();
  const sha = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes));
  if (meta.sha && meta.sha !== sha) return { ok: false, err: 'integrity' };
  withLock_(() => log_(ctx, 'ดึงสำเนาข้อมูลกลับลงเครื่อง (' + f.getName() + ')', bytes.length, sha, f.getId()));
  return { ok: true, name: f.getName(), enc: /\.gz$/.test(f.getName()) ? 'gzip' : 'none', sha: sha, rawSha: meta.rawSha || '', b64: Utilities.base64Encode(bytes) };
}

function getFile_(ctx, d) {
  const id = fid_(d.id);
  if (!id) return { ok: false, err: 'bad id' };
  const it = sub_(folderById_(ctx.c.folderId), 'files').getFilesByName(id);
  if (!it.hasNext()) return { ok: false, err: 'not found' };
  const b = it.next().getBlob();
  return { ok: true, id: id, data: 'data:' + (b.getContentType() || 'application/octet-stream') + ';base64,' + Utilities.base64Encode(b.getBytes()) };
}

/** ไฟล์ต้องอยู่ใต้โฟลเดอร์ของลูกค้ารายนี้เท่านั้น (depth = จำนวนชั้นจากโฟลเดอร์ลูกค้า) */
function ownFile_(ctx, id, area, depth) {
  let f;
  try { f = DriveApp.getFileById(String(id || '')); } catch (x) { return null; }
  let p = f.getParents();
  for (let i = 0; i < depth; i++) {
    if (!p.hasNext()) return null;
    const dir = p.next();
    if (i === depth - 1 && dir.getName() !== area) return null;
    p = dir.getParents();
  }
  if (!p.hasNext() || p.next().getId() !== ctx.c.folderId) return null;
  return f;
}

/* ---------------- ลูกค้า + บันทึก ---------------- */

function customer_(ctx, d) {
  return withLock_(() => {
    const sh = sheet_(C_SHEET, C_HEAD), lic = ctx.lic;
    let row = find_(sh, 1, ctx.cust);
    const plan = { M: 'รายเดือน', Y: 'รายปี', C: 'ลูกค้าที่ปรึกษา' }[lic.p] || lic.p || '';
    const tier = { S: 'เริ่มต้น', D: 'มาตรฐาน', E: 'ส่งออก' }[lic.t] || lic.t || '';
    if (!row) {
      const dir = root_().createFolder(ctx.cust + ' · ' + clean_(lic.c || '', 80));
      sub_(dir, 'snapshots'); sub_(dir, 'files');
      sh.appendRow([ctx.cust, clean_(lic.c, 200), lic.id, (tier + ' ' + plan).trim(), txt_(lic.x), ST_ON, dir.getUrl(),
        '', '', '', '', '', 0, '', '', dir.getId(), '']);
      row = sh.getLastRow();
      log_(ctx, 'ลงทะเบียนลูกค้าคลาวด์ใหม่', 0, '', dir.getId());
    }
    const v = sh.getRange(row, 1, 1, C_HEAD.length).getValues()[0];
    if (lic.id !== v[2] && String(lic.x) >= String(v[4])) sh.getRange(row, 2, 1, 4).setValues([[clean_(lic.c, 200), lic.id, (tier + ' ' + plan).trim(), txt_(lic.x)]]);
    const cs = d.consent || {};
    if (cs.at && String(cs.at) !== String(v[13])) {
      sh.getRange(row, 14, 1, 2).setValues([[txt_(clean_(cs.at, 40)), clean_(cs.by, 120)]]);
      log_(ctx, 'บันทึกความยินยอม PDPA (' + clean_(cs.by, 120) + ' เมื่อ ' + clean_(cs.at, 40) + ')', 0, '', '');
    }
    return { row: row, status: v[5], folderId: v[15], lastRawSha: v[16], lastDev: v[8], last: v[7] ? iso_(new Date(v[7])) : '' };
  });
}

function log_(ctx, action, size, sha, fileId) {
  const sh = sheet_(L_SHEET, L_HEAD), n = sh.getLastRow();
  const prev = n > 1 ? String(sh.getRange(n, 12).getValue()) : 'GENESIS';
  const row = [new Date(), ctx.cust, clean_(ctx.lic.c, 200), String(ctx.lic.id), ctx.dev, ctx.user, action, size || 0, sha || '', fileId || '', prev];
  row.push(rowHash_(row));
  sh.appendRow(row.map(txt_));   // เก็บเป็นข้อความ ไม่ให้ชีตแปลงค่า (แฮชต้องตรงเมื่ออ่านกลับ)
}

function rowHash_(r) {
  const t = r[0] instanceof Date ? r[0].toISOString() : new Date(r[0]).toISOString();
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    [t].concat(r.slice(1, 11).map(String)).join('|'), Utilities.Charset.UTF_8));
}

function verifyLog() {
  const sh = sheet_(L_SHEET, L_HEAD), n = sh.getLastRow();
  if (n < 2) return SpreadsheetApp.getUi().alert('ยังไม่มีบันทึก');
  const v = sh.getRange(2, 1, n - 1, L_HEAD.length).getValues();
  const bad = [];
  let prev = 'GENESIS';
  v.forEach((r, i) => {
    if (String(r[10]) !== prev || rowHash_(r) !== String(r[11])) bad.push(i + 2);
    prev = String(r[11]);
  });
  SpreadsheetApp.getUi().alert(bad.length ? 'พบแถวถูกแก้ไข/ลบ/แทรก ' + bad.length + ' แถว: ' + bad.slice(0, 30).join(', ')
    : 'บันทึกครบถ้วน ' + v.length + ' แถว ไม่พบการแก้ไขย้อนหลัง');
}

/** ทุกคืน: เก็บทุกสำเนา 7 วัน, ฉบับสุดท้ายของวัน 365 วัน, ฉบับสุดท้ายของเดือนตลอดไป (ไฟล์ที่ลบไปอยู่ในถังขยะ Drive 30 วัน) */
function prune() {
  const sh = sheet_(C_SHEET, C_HEAD), n = sh.getLastRow();
  if (n < 2) return;
  const now = Date.now();
  sh.getRange(2, 1, n - 1, C_HEAD.length).getValues().forEach(v => {
    if (!v[15]) return;
    let removed = 0;
    const snaps = sub_(folderById_(v[15]), 'snapshots'), mi = snaps.getFolders();
    while (mi.hasNext()) {
      const m = mi.next(), fs = [], fi = m.getFiles();
      while (fi.hasNext()) fs.push(fi.next());
      fs.sort((a, b) => a.getName() < b.getName() ? 1 : -1);      // ใหม่ก่อน
      const seenDay = {}, seenMonth = {};
      fs.forEach(f => {
        const day = f.getName().slice(0, 10), age = (now - f.getDateCreated().getTime()) / 864e5;
        const firstOfDay = !seenDay[day], firstOfMonth = !seenMonth[day.slice(0, 7)];
        seenDay[day] = 1; seenMonth[day.slice(0, 7)] = 1;
        const keep = age <= KEEP_ALL_DAYS || (firstOfDay && age <= KEEP_DAILY_DAYS) || firstOfMonth;
        if (!keep) { f.setTrashed(true); removed++; }
      });
    }
    if (removed) withLock_(() => log_({ cust: v[0], lic: { c: v[1], id: v[2] }, dev: 'server', user: 'prune' },
      'ย้ายสำเนาเก่า ' + removed + ' ไฟล์ไปถังขยะตามนโยบายเก็บรักษา', 0, '', ''));
  });
}

/* ---------------- รหัสสมาชิก (ECDSA P-256 / SHA-256) ---------------- */

function license_(key) {
  key = String(key || '').replace(/\s+/g, '');
  const m = /^TADA1\.([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)$/.exec(key);
  if (!m) return null;
  const cache = CacheService.getScriptCache(), ck = 'lic:' + hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, key));
  const hit = cache.get(ck);
  if (hit) return JSON.parse(hit);
  const sig = b64u_(m[2]).map(b => b & 255);
  if (sig.length !== 64) return null;
  const h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, m[1], Utilities.Charset.US_ASCII);
  if (!ecVerify_(h.map(b => b & 255), sig, b64u_(PUB.x).map(b => b & 255), b64u_(PUB.y).map(b => b & 255))) return null;
  let p;
  try { p = JSON.parse(Utilities.newBlob(b64u_(m[1])).getDataAsString('UTF-8')); } catch (x) { return null; }
  if (!p || p.v !== 1 || !p.id || !p.x) return null;
  cache.put(ck, JSON.stringify(p), 21600);
  return p;
}

function custKey_(p) {
  if (p.cid && /^C-[A-Z0-9]{4,12}$/.test(p.cid)) return p.cid;
  const norm = String(p.c || p.id).toLowerCase().replace(/บริษัท|จำกัด|\(มหาชน\)|บจก\.?|หจก\.?|co\.?,?\s*ltd\.?|company|limited/g, '').replace(/[\s.,()\-_'"]/g, '');
  return 'N-' + hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, norm, Utilities.Charset.UTF_8)).slice(0, 8).toUpperCase();
}

const P256 = (() => {
  const B = s => BigInt('0x' + s);
  return {
    p: B('ffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
    n: B('ffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
    gx: B('6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
    gy: B('4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')
  };
})();

function ecVerify_(hash, sig, qx, qy) {
  const Z = BigInt(0), ONE = BigInt(1), TWO = BigInt(2), THREE = BigInt(3), FOUR = BigInt(4), EIGHT = BigInt(8);
  const { p, n } = P256;
  const big = a => a.reduce((x, b) => (x << BigInt(8)) + BigInt(b & 255), Z);
  const mod = (a, m) => { const r = a % m; return r < Z ? r + m : r; };
  const inv = (a, m) => { let [r0, r1, s0, s1] = [mod(a, m), m, ONE, Z]; while (r1 !== Z) { const q = r0 / r1; [r0, r1] = [r1, r0 - q * r1]; [s0, s1] = [s1, s0 - q * s1]; } return mod(s0, m); };
  // จุดในพิกัด Jacobian [X,Y,Z]; null = จุดที่อนันต์
  const dbl = P => {
    if (!P || P[1] === Z) return null;
    const [X, Y, Zz] = P, YY = mod(Y * Y, p), S = mod(FOUR * X * YY, p), ZZ = mod(Zz * Zz, p);
    const M = mod(THREE * (X - ZZ) * (X + ZZ), p), X3 = mod(M * M - TWO * S, p);
    return [X3, mod(M * (S - X3) - EIGHT * YY * YY, p), mod(TWO * Y * Zz, p)];
  };
  const add = (P, Q) => {
    if (!P) return Q; if (!Q) return P;
    const Z1Z1 = mod(P[2] * P[2], p), Z2Z2 = mod(Q[2] * Q[2], p);
    const U1 = mod(P[0] * Z2Z2, p), U2 = mod(Q[0] * Z1Z1, p);
    const S1 = mod(P[1] * Q[2] * Z2Z2, p), S2 = mod(Q[1] * P[2] * Z1Z1, p);
    if (U1 === U2) return S1 === S2 ? dbl(P) : null;
    const H = mod(U2 - U1, p), R = mod(S2 - S1, p), HH = mod(H * H, p), HHH = mod(H * HH, p), V = mod(U1 * HH, p);
    const X3 = mod(R * R - HHH - TWO * V, p);
    return [X3, mod(R * (V - X3) - S1 * HHH, p), mod(P[2] * Q[2] * H, p)];
  };
  const r = big(sig.slice(0, 32)), s = big(sig.slice(32));
  if (r <= Z || r >= n || s <= Z || s >= n) return false;
  const e = big(hash), w = inv(s, n), u1 = mod(e * w, n), u2 = mod(r * w, n);
  const G = [P256.gx, P256.gy, ONE], Q = [big(qx), big(qy), ONE], GQ = add(G, Q);
  let R = null;
  for (let i = 255; i >= 0; i--) {
    R = dbl(R);
    const b1 = (u1 >> BigInt(i)) & ONE, b2 = (u2 >> BigInt(i)) & ONE;
    if (b1 && b2) R = add(R, GQ); else if (b1) R = add(R, G); else if (b2) R = add(R, Q);
  }
  if (!R) return false;
  const zi = inv(R[2], p), x = mod(R[0] * zi * zi, p);
  return mod(x, n) === r;
}

/* ---------------- ตัวช่วย ---------------- */

function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(25000); try { return fn(); } finally { l.releaseLock(); } }
function root_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (x) {} }
  const f = DriveApp.createFolder(ROOT_NAME);
  p.setProperty('ROOT_ID', f.getId());
  return f;
}
function folderById_(id) { return DriveApp.getFolderById(id); }
function sub_(dir, name) { const it = dir.getFoldersByName(name); return it.hasNext() ? it.next() : dir.createFolder(name); }
function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); sh.getRange(1, 1, 1, head.length).setFontWeight('bold'); }
  return sh;
}
function find_(sh, col, val) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const v = sh.getRange(2, col, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(val)) return i + 2;
  return 0;
}
function txt_(v) { return typeof v === 'string' && v !== '' ? "'" + v : v; }
function fid_(id) { id = String(id || ''); return /^[\w.-]{4,120}$/.test(id) ? id : ''; }
function clean_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').replace(/^[=+\-@]/, "'$&").slice(0, n || 200); }
function hex_(bytes) { return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function b64u_(s) { s = String(s).replace(/-/g, '+').replace(/_/g, '/'); while (s.length % 4) s += '='; return Utilities.base64Decode(s); }
function iso_(d) { return Utilities.formatDate(d, TZ, "yyyy-MM-dd'T'HH:mm:ssXXX"); }
function endOf_(d) { return new Date(String(d) + 'T23:59:59+07:00').getTime(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
