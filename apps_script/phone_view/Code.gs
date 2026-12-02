/**
 * หน้ามือถือคนถ่ายรูป — ส่วนหนึ่งของ PHOTO CHECK STUDIO (ตั้งแต่ 5.5.85)
 *
 * - PHOTO CHECK STUDIO ส่งสรุปใบเช็คมาที่หน้านี้ (หน้างานโฟลเดอร์และรูป → ขั้นที่ 4 “ส่งเข้าหน้ามือถือ” → doGet ?recv=studio)
 *   ส่งเฉพาะรายชื่อหนังต่อจอ (รหัส • TYPE • ชื่อจอ): ถ่ายแล้ว / ยังไม่ถ่าย / วันที่หนังออก — ไม่ส่งไฟล์ใบเช็ค
 * - เก็บแยกตามคน (ชื่อไฟล์ใบเช็ค เช่น คุณ_A.xlsm → “คุณ_A”) เป็นไฟล์ .json ในโฟลเดอร์ Drive ของเจ้าของสคริปต์
 * - หน้าเว็บมือถือ (doGet) — สิทธิ์ตามแท็บ “ผู้ใช้และสิทธิ์”:
 *   หัวหน้า (แถว 2) และเจ้าของชีต = เห็นทุกใบ ส่งได้ทุกใบ • คนคัดรูป (คอลัมน์ C) = เห็นและส่งได้เฉพาะใบที่มีอีเมลตัวเอง
 *   คนถ่ายรูป (คอลัมน์ B) = เห็นเฉพาะใบของตัวเอง ดูอย่างเดียว
 * - 5.5.87: เมนูลิงก์หน้ามือถือให้ลิงก์สำหรับ LINE (?openExternalBrowser=1) • หน้ามือถือไม่โหลดฟอนต์จากเน็ต (เปิดเร็วขึ้น)
 * - 5.5.94: เก็บ Playlist ของแต่ละจอที่ส่งมาด้วย (ปุ่ม “ดู Playlist ของจอนี้” ไฮไลท์เรื่องที่ยังไม่ถ่าย)
 * - 5.6.4: แตะชื่อหนัง → ตัวอย่างสินค้า (ภาพนิ่ง 3 ภาพจากวิดีโอของหนัง เก็บแยกในโฟลเดอร์ “ตัวอย่างสินค้า”) และลำดับการออนของจอ (จาก PDF Playlist)
 * ไม่มีการใช้ AI ในการทำงาน — เป็นสคริปต์ธรรมดา
 */
const CFG = {
  usersSheet: 'ผู้ใช้และสิทธิ์',
  folderName: 'หน้ามือถือคนถ่ายรูป (ข้อมูล)',   // โฟลเดอร์ใน Drive ที่เก็บข้อมูลของแต่ละคน
  firstRow: 6,                                    // แถวแรกของรายชื่อใบเช็คในแท็บผู้ใช้ (A ใบเช็ค • B คนถ่ายรูป • C คนคัดรูป • D ส่งล่าสุด • E จอ • F ถ่ายแล้ว)
  studioOrigin: 'https://playlist-system.github.io',   // เว็บ PHOTO CHECK STUDIO ที่ส่งข้อมูลมาได้
  tz: 'Asia/Bangkok',
  maxPeople: 80,
  snapShards: 64,          // 5.6.4: ภาพตัวอย่างสินค้าแบ่งเก็บ 64 ไฟล์ (เปิดเฉพาะไฟล์ที่มีหนังเรื่องนั้น)
  snapKeepDays: 75,        // ภาพที่ไม่ได้ส่งซ้ำเกิน 75 วันลบออก
};
const P_ = () => PropertiesService.getScriptProperties();

// ===================== เมนูในชีต =====================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('หน้ามือถือ')
    .addItem('ตั้งค่าครั้งแรก', 'setup')
    .addItem('ลิงก์หน้ามือถือ', 'showPhoneLink')
    .addToUi();
}

// แก้แท็บผู้ใช้ → ล้างแคช ให้สิทธิ์ใหม่มีผลทันที
function onEdit() {
  try { CacheService.getScriptCache().remove('users'); } catch (err) { /* ไม่เป็นไร แคชหมดอายุเองใน 2 นาที */ }
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  P_().setProperty('SHEET_ID', ss.getId());
  usersSheet_(ss);
  folder_();
  CacheService.getScriptCache().remove('users');
  const url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().alert('หน้ามือถือคนถ่ายรูป', 'ตั้งค่าแล้ว\n\n' + (url
    ? 'ลิงก์หน้ามือถือ:\n' + url + '\n\nวางลิงก์นี้ใน PHOTO CHECK STUDIO (หน้างานโฟลเดอร์และรูป → ขั้นที่ 4 ส่งเข้าหน้ามือถือ) แล้วกดส่ง'
    : 'ขั้นต่อไป: กด ทำให้ใช้งานได้ → การทำให้ใช้งานได้รายการใหม่ → เว็บแอป (ดูคู่มือ)'), SpreadsheetApp.getUi().ButtonSet.OK);
}

function showPhoneLink() {
  const url = ScriptApp.getService().getUrl(), ui = SpreadsheetApp.getUi();
  ui.alert('หน้ามือถือคนถ่ายรูป', url
    ? url + '\n\n• วางลิงก์นี้ใน PHOTO CHECK STUDIO ครั้งแรกครั้งเดียว\n• ส่งใน LINE ให้ใช้ลิงก์นี้ (ต่อท้ายด้วย ?openExternalBrowser=1 — LINE เปิดใน Chrome ทันที ไม่ต้องล็อกอินซ้ำ):\n' + url + '?openExternalBrowser=1' +
      '\n• เปิดได้เฉพาะอีเมลบริษัท แต่ละคนเห็นเฉพาะของตัวเอง'
    : 'ยังไม่ได้เผยแพร่เป็นเว็บแอป — ทำตามคู่มือข้อ "เผยแพร่หน้ามือถือ" ก่อน', ui.ButtonSet.OK);
}

function ssOf_() {
  const id = P_().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.getActive();
  if (!ss) throw new Error('ยังไม่ได้ตั้งค่า — เปิดชีตหน้ามือถือ แล้วกดเมนู หน้ามือถือ → ตั้งค่าครั้งแรก');
  return ss;
}

// ===================== แท็บผู้ใช้และสิทธิ์ =====================
function usersSheet_(ss) {
  let sh = ss.getSheetByName(CFG.usersSheet);
  if (sh) return sh;
  const all = ss.getSheets();
  sh = all.length === 1 && all[0].getLastRow() === 0 ? all[0].setName(CFG.usersSheet) : ss.insertSheet(CFG.usersSheet, 0);
  sh.getRange('A1').setValue('ผู้ใช้และสิทธิ์ — หน้ามือถือคนถ่ายรูป').setFontSize(14).setFontWeight('bold');
  sh.getRange('A2:C2').setValues([['หัวหน้า', '', '← อีเมลบริษัท คั่นด้วย , • เห็นใบเช็คทุกคน และส่งข้อมูลได้ทุกใบ']]);
  sh.getRange('A2').setFontWeight('bold');
  sh.getRange('B2').setBackground('#FFF2CC');
  sh.getRange('A3').setValue('ใส่อีเมลบริษัทในช่องสีเหลือง (หลายคนคั่นด้วย ,) • คนถ่ายรูป = ดูได้อย่างเดียว • คนคัดรูป = ดูและส่งข้อมูลได้เฉพาะใบนั้น • ชื่อใบเช็คขึ้นเองเมื่อหัวหน้าส่งข้อมูลครั้งแรก • เจ้าของชีตเห็นทุกคนเสมอ');
  sh.getRange('A3').setFontColor('#52525B');
  sh.getRange(5, 1, 1, 6).setValues([['ใบเช็ค', 'อีเมลคนถ่ายรูป (ดูอย่างเดียว)', 'อีเมลคนคัดรูป (ดู + ส่งได้)', 'ส่งล่าสุด', 'จอ', 'ถ่ายแล้ว']]).setFontWeight('bold').setBackground('#EEF2F8');
  [180, 300, 300, 150, 60, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(5);
  return sh;
}

const emails_ = s => String(s || '').split(/[,\s;]+/).map(x => x.trim().toLowerCase()).filter(x => /@/.test(x));

function users_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('users');
  if (hit) { try { return JSON.parse(hit); } catch (err) { /* อ่านจากชีตใหม่ */ } }
  const sh = usersSheet_(ssOf_());
  const n = Math.max(0, sh.getLastRow() - CFG.firstRow + 1);
  const rows = n ? sh.getRange(CFG.firstRow, 1, n, 3).getValues()
    .filter(r => String(r[0]).trim()).map(r => ({ name: String(r[0]).trim(), emails: emails_(r[1]), checkers: emails_(r[2]) })) : [];
  const U = { admins: emails_(sh.getRange(2, 2).getValue()), rows, owner: (Session.getEffectiveUser().getEmail() || '').toLowerCase() };
  cache.put('users', JSON.stringify(U), 120);
  return U;
}

/** สิทธิ์ของอีเมลนี้ → { me, admin, names: ใบเช็คที่เปิดดูได้, send: ใบเช็คที่ส่งข้อมูลได้ (หัวหน้า = ทุกใบ) } */
function access_(email) {
  const U = users_(), me = String(email || '').trim().toLowerCase();
  const admin = !!me && (me === U.owner || U.admins.indexOf(me) >= 0);
  const mine = r => !!me && (r.emails.indexOf(me) >= 0 || (r.checkers || []).indexOf(me) >= 0);
  const names = U.rows.filter(r => admin || mine(r)).map(r => r.name);
  const send = U.rows.filter(r => admin || (!!me && (r.checkers || []).indexOf(me) >= 0)).map(r => r.name);
  return { me, admin, names, send };
}
const whoAmI_ = () => { try { return Session.getActiveUser().getEmail() || ''; } catch (err) { return ''; } };

// ===================== เก็บข้อมูล (ไฟล์ .json ใน Drive + แคช) =====================
function folder_() {
  const id = P_().getProperty('FOLDER_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) { /* สร้างใหม่ */ } }
  const f = DriveApp.createFolder(CFG.folderName);
  P_().setProperty('FOLDER_ID', f.getId());
  return f;
}
const fileKey_ = name => 'F:' + name;
const cacheKey_ = name => 'P:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, name, Utilities.Charset.UTF_8));

function cachePut_(name, json) {
  try {
    const z = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(json, 'application/json')).getBytes());
    if (z.length < 95000) CacheService.getScriptCache().put(cacheKey_(name), z, 21600);
  } catch (err) { /* ไม่มีแคชก็อ่านจาก Drive */ }
}

function personJson_(name) {
  const hit = CacheService.getScriptCache().get(cacheKey_(name));
  if (hit) {
    try { return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(hit), 'application/x-gzip')).getDataAsString('UTF-8'); } catch (err) { /* อ่านจาก Drive */ }
  }
  const id = P_().getProperty(fileKey_(name));
  if (!id) return '';
  let json = '';
  try { json = DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8'); } catch (err) { return ''; }
  cachePut_(name, json);
  return json;
}

function savePerson_(p) {
  const json = JSON.stringify(p), key = fileKey_(p.name), id = P_().getProperty(key);
  let file = null;
  if (id) { try { file = DriveApp.getFileById(id); if (file.isTrashed()) file = null; } catch (err) { file = null; } }
  if (file) file.setContent(json);
  else {
    file = folder_().createFile(p.name.replace(/[\\/:*?"<>|]/g, '_') + '.json', json, 'application/json');
    P_().setProperty(key, file.getId());
  }
  cachePut_(p.name, json);
}

// ตรวจข้อมูลที่ส่งมา (มาจากหน้าเว็บ — ไม่เชื่อทั้งหมด ตัดให้อยู่ในรูปที่หน้ามือถือใช้)
function cleanPerson_(x) {
  const s = (v, n) => String(v == null ? '' : v).slice(0, n || 200);
  const num = v => (typeof v === 'number' && isFinite(v)) ? v : 0;
  const name = s(x && x.name, 80).trim();
  if (!name) return null;
  // 5.5.94: Playlist ของแต่ละจอ (pls[k] = {d: วันที่ Playlist, r: [ชื่อ, วินาที, ครั้ง, วันเริ่ม, วันสิ้นสุด, หมายเหตุ, ถอด, ชื่อในใบเช็ค]}) — จอชี้ไปที่ k
  const pls = {};
  const P = x && x.pls && typeof x.pls === 'object' ? x.pls : {};
  Object.keys(P).slice(0, 300).forEach(k => {
    const v = P[k];
    if (!v || !Array.isArray(v.r)) return;
    pls[s(k, 80)] = { d: num(v.d), r: v.r.slice(0, 400).map(r => { const o = [s(r[0]), num(r[1]), num(r[2]), s(r[3], 20), s(r[4], 20), s(r[5]), r[6] ? 1 : 0]; if (r[7]) o.push(s(r[7])); return o; }) };
  });
  // 5.6.4: ลำดับการออนของจอ lo = {n: [[ชื่อ, วินาที]] (ชื่อหนังครั้งเดียวต่อคน), s: {lk: {d: วันที่ PDF, t: วินาทีต่อรอบ, ok, q: [index ใน n ตามลำดับ]}}}
  let lo = null;
  const LO = x && x.lo && typeof x.lo === 'object' && Array.isArray(x.lo.n) ? x.lo : null;
  if (LO) {
    const n = LO.n.slice(0, 3000).map(r => [s(r && r[0]), num(r && r[1])]), sm = {};
    const SS = LO.s && typeof LO.s === 'object' ? LO.s : {};
    Object.keys(SS).slice(0, 400).forEach(k => {
      const v = SS[k];
      if (!v || !Array.isArray(v.q)) return;
      const q = v.q.slice(0, 2500).map(num).filter(i => i >= 0 && i < n.length && Math.floor(i) === i);
      if (q.length) sm[s(k, 80)] = { d: num(v.d), t: num(v.t), ok: v.ok ? 1 : 0, q };
    });
    if (Object.keys(sm).length) lo = { n, s: sm };
  }
  const screens = (Array.isArray(x.screens) ? x.screens : []).slice(0, 400).map(c => {
    const o = {
      c: s(c.c, 40), y: s(c.y, 20), p: s(c.p, 60), l: s(c.l, 120), n: num(c.n), s: num(c.s),
      t: (Array.isArray(c.t) ? c.t : []).slice(0, 3000).map(r => [s(r[0]), num(r[1])]),
      d: (Array.isArray(c.d) ? c.d : []).slice(0, 3000).map(r => [s(r[0]), num(r[1]), num(r[2])]),
    };
    const k = s(c.k, 80);
    if (k && pls[k]) o.k = k;
    const lk = s(c.lk, 80);
    if (lk && lo && lo.s[lk]) o.lk = lk;
    return o;
  });
  const out = { name, file: s(x.file, 120), at: num(x.at) || Date.now(), mx: num(x.mx), screens, pls };
  if (lo) out.lo = lo;
  return out;
}

// ===================== รับข้อมูลจาก PHOTO CHECK STUDIO =====================
// ปุ่ม “ส่งเข้าหน้ามือถือ” ในหน้าผลการเติม เปิดหน้านี้ (?recv=studio) → หน้านี้บอก ready → ระบบส่งข้อมูลมาทาง postMessage
// → recvSave เก็บทีละคน + อัปเดตแท็บผู้ใช้ → บอกผลกลับไปที่ระบบ

function recvPage_() {
  let ok = false, me = '';
  try { me = whoAmI_(); const A = access_(me); ok = A.admin || A.send.length > 0; } catch (err) { ok = false; }
  const d = JSON.stringify({ ok, studio: CFG.studioOrigin, me }).replace(/</g, '\\u003c');
  return HtmlService.createHtmlOutput(RECV_HTML.replace('__DATA__', () => d))
    .setTitle('รับข้อมูลจาก PHOTO CHECK STUDIO').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** เก็บข้อมูลที่ส่งมา {v, at, ver, people:[{name, file, at, mx, screens}]} → สรุปผล */
function recvSave(pay) {
  const A = access_(whoAmI_());
  if (!A.admin && !A.send.length) throw new Error('ส่งได้เฉพาะเจ้าของชีต หัวหน้า และคนคัดรูป (อีเมลในแท็บผู้ใช้และสิทธิ์)');
  const all = (pay && Array.isArray(pay.people) ? pay.people : []).slice(0, CFG.maxPeople).map(cleanPerson_).filter(Boolean);
  if (!all.length) throw new Error('ไม่ได้รับข้อมูลใบเช็ค');
  // คนคัดรูปส่งได้เฉพาะใบที่มีอีเมลตัวเองในคอลัมน์ C • ใบที่ยังไม่มีในแท็บ (ชื่อใหม่) หัวหน้าส่งครั้งแรก
  const people = A.admin ? all : all.filter(p => A.send.indexOf(p.name) >= 0);
  const skipped = all.filter(p => people.indexOf(p) < 0).map(p => p.name);
  if (!people.length) throw new Error('ใบเช็คที่ส่งมา (' + skipped.join(', ') + ') ไม่มีอีเมลของคุณในช่องคนคัดรูป — ให้หัวหน้าใส่อีเมลในแท็บผู้ใช้และสิทธิ์ หรือให้หัวหน้าส่ง');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    people.forEach(savePerson_);
    const sh = usersSheet_(ssOf_());
    const n = Math.max(0, sh.getLastRow() - CFG.firstRow + 1);
    const cur = n ? sh.getRange(CFG.firstRow, 1, n, 2).getValues() : [];
    const rowOf = {};
    cur.forEach((r, i) => { const k = String(r[0]).trim(); if (k && rowOf[k] == null) rowOf[k] = CFG.firstRow + i; });
    const fresh = [];
    let next = CFG.firstRow + cur.length;
    for (const p of people) {
      const N = p.screens.reduce((a, c) => a + c.n, 0), S = p.screens.reduce((a, c) => a + c.s, 0);
      const vals = [new Date(p.at), p.screens.length, N ? S / N : 0];
      let r = rowOf[p.name];
      if (r == null) { r = next++; sh.getRange(r, 1, 1, 3).setValues([[p.name, '', '']]); sh.getRange(r, 2, 1, 2).setBackground('#FFF2CC'); fresh.push(p.name); }
      sh.getRange(r, 4, 1, 3).setValues([vals]);
      sh.getRange(r, 4).setNumberFormat('d mmm yyyy HH:mm');
      sh.getRange(r, 6).setNumberFormat('0%');
    }
    CacheService.getScriptCache().remove('users');
    const U = users_();
    const noMail = U.rows.filter(r => !r.emails.length && people.some(p => p.name === r.name)).map(r => r.name);
    return { people: people.length, screens: people.reduce((a, p) => a + p.screens.length, 0), fresh, noMail, skipped };
  } finally {
    lock.releaseLock();
  }
}

// ===================== 5.6.4: ภาพตัวอย่างสินค้า =====================
// PHOTO CHECK STUDIO ดึงภาพนิ่ง 3 ภาพจากวิดีโอของหนัง (โฟลเดอร์ตัวอย่างสินค้า เช่น ALLVDO) แล้วส่งมาทีละชุดผ่านหน้ารับข้อมูล
// คีย์ = ชื่อหนังตัวเล็ก เฉพาะ a-z 0-9 (แบบเดียวกับ fk ในหน้ามือถือ) • เก็บใน 64 ไฟล์ snap_00.json … snap_63.json + snap_index.json (คีย์ → วันที่ส่ง, ลายเซ็นไฟล์)
function snapFolder_() {
  const id = P_().getProperty('SNAP_FOLDER');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) { /* สร้างใหม่ */ } }
  const f = folder_().createFolder('ตัวอย่างสินค้า');
  P_().setProperty('SNAP_FOLDER', f.getId());
  return f;
}
const snapKey_ = k => String(k == null ? '' : k).toLowerCase().replace(/[^a-z0-9]/g, '').slice(0, 120);
function snapShard_(k) { let h = 5381; for (let i = 0; i < k.length; i++) h = ((h * 33) ^ k.charCodeAt(i)) >>> 0; return h % CFG.snapShards; }
function snapFile_(name, prop) {
  const id = P_().getProperty(prop);
  if (id) { try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return f; } catch (err) { /* สร้างใหม่ */ } }
  const f = snapFolder_().createFile(name, '{}', 'application/json');
  P_().setProperty(prop, f.getId());
  return f;
}
function snapRead_(f) { try { return JSON.parse(f.getBlob().getDataAsString('UTF-8') || '{}') || {}; } catch (err) { return {}; } }
const shardFile_ = i => snapFile_('snap_' + ('0' + i).slice(-2) + '.json', 'SN:' + i);
const indexFile_ = () => snapFile_('snap_index.json', 'SNAP_INDEX');
function snapIndex_() {
  const c = CacheService.getScriptCache(), hit = c.get('snapidx');
  if (hit) { try { return JSON.parse(hit); } catch (err) { /* อ่านจาก Drive */ } }
  const ix = snapRead_(indexFile_());
  try { const j = JSON.stringify(ix); if (j.length < 95000) c.put('snapidx', j, 21600); } catch (err) { /* ไม่มีแคชก็ได้ */ }
  return ix;
}
/** คีย์ของภาพที่มีแล้ว (หน้ามือถือใช้ตัดสินว่าจะแสดงช่องตัวอย่างสินค้า) */
function snapKeys_() { try { return Object.keys(snapIndex_()); } catch (err) { return []; } }

/** ระบบถามว่ามีภาพของหนังเหล่านี้แล้วหรือยัง: {คีย์: ลายเซ็นไฟล์} → คืนเฉพาะที่มีแล้วและลายเซ็นตรงกัน */
function snapHave(keys) {
  const A = access_(whoAmI_());
  if (!A.admin && !A.send.length) throw new Error('ส่งได้เฉพาะเจ้าของชีต หัวหน้า และคนคัดรูป');
  const ix = snapIndex_(), out = {};
  Object.keys(keys || {}).slice(0, 5000).forEach(k0 => { const k = snapKey_(k0), v = ix[k]; if (v && v.sg === String(keys[k0]).slice(0, 200)) out[k0] = v.sg; });
  return out;
}

/** รับภาพชุดหนึ่ง [{k, f, sg, ts, im:[base64 jpeg ×≤3]}] — เขียนลงไฟล์ตามกลุ่ม แล้วอัปเดตรายการคีย์ */
function recvSnaps(part) {
  const A = access_(whoAmI_());
  if (!A.admin && !A.send.length) throw new Error('ส่งได้เฉพาะเจ้าของชีต หัวหน้า และคนคัดรูป');
  const now = Date.now(), keep = now - CFG.snapKeepDays * 864e5, by = {};
  (Array.isArray(part) ? part : []).slice(0, 200).forEach(x => {
    const k = snapKey_(x && x.k);
    const im = (x && Array.isArray(x.im) ? x.im : []).slice(0, 3).map(String).filter(b => /^[A-Za-z0-9+/=]{100,200000}$/.test(b));
    if (!k || !im.length) return;
    const ts = (Array.isArray(x.ts) ? x.ts : []).slice(0, 3).map(v => (typeof v === 'number' && isFinite(v)) ? Math.round(v * 10) / 10 : 0);
    (by[snapShard_(k)] = by[snapShard_(k)] || []).push({ k, v: { f: String(x.f || '').slice(0, 160), sg: String(x.sg || '').slice(0, 200), at: now, ts, im } });
  });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ixf = indexFile_(), ix = snapRead_(ixf), cache = CacheService.getScriptCache();
    let n = 0;
    Object.keys(by).forEach(i => {
      const f = shardFile_(+i), D = snapRead_(f);
      Object.keys(D).forEach(k => { if (!D[k] || !(D[k].at >= keep)) delete D[k]; });
      by[i].forEach(e => { D[e.k] = e.v; ix[e.k] = { at: now, sg: e.v.sg }; n++; try { cache.remove('S:' + e.k.slice(0, 200)); } catch (err) { /* ไม่เป็นไร */ } });
      f.setContent(JSON.stringify(D));
    });
    Object.keys(ix).forEach(k => { if (!ix[k] || !(ix[k].at >= keep)) delete ix[k]; });
    ixf.setContent(JSON.stringify(ix));
    cache.remove('snapidx');
    return { saved: n, total: Object.keys(ix).length };
  } finally {
    lock.releaseLock();
  }
}

/** หน้ามือถือขอภาพของหนังเรื่องหนึ่ง (แตะชื่อหนัง) */
function getSnap(k0) {
  const A = access_(whoAmI_());
  if (!A.names.length) throw new Error('เปิดดูไม่ได้');
  const k = snapKey_(k0);
  if (!k) return null;
  const c = CacheService.getScriptCache(), hit = c.get('S:' + k.slice(0, 200));
  if (hit) { try { return JSON.parse(hit); } catch (err) { /* อ่านจาก Drive */ } }
  if (!snapIndex_()[k]) return null;
  const v = snapRead_(shardFile_(snapShard_(k)))[k];
  if (!v) return null;
  const out = { f: v.f, ts: v.ts, im: v.im };
  try { const j = JSON.stringify(out); if (j.length < 95000) c.put('S:' + k.slice(0, 200), j, 21600); } catch (err) { /* ไม่มีแคชก็ได้ */ }
  return out;
}

// ===================== หน้ามือถือ =====================
function doGet(e) {
  const prm = (e && e.parameter) || {};
  if (prm.recv === 'studio') return recvPage_();
  let D;
  try {
    const A = access_(whoAmI_());
    const cur = A.names.indexOf(prm.p) >= 0 ? prm.p : (A.names[0] || '');
    const json = cur ? personJson_(cur) : '';
    D = { me: A.me, admin: A.admin, names: A.names, cur, data: json ? JSON.parse(json) : null, sk: A.names.length ? snapKeys_() : [] };
  } catch (err) {
    D = { err: String((err && err.message) || err) };
  }
  const t = HtmlService.createTemplateFromFile('Phone');
  t.boot = JSON.stringify(D).replace(/</g, '\\u003c');
  return t.evaluate().setTitle('งานถ่ายรูป').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** หน้ามือถือเรียกเมื่อผู้ดูแลเลือกดูใบเช็คของคนอื่น */
function getPerson(name) {
  const A = access_(whoAmI_());
  if (A.names.indexOf(name) < 0) throw new Error('เปิดดูใบเช็คนี้ไม่ได้');
  const json = personJson_(name);
  return json ? JSON.parse(json) : null;
}

const RECV_HTML = `<!doctype html><html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Thai:wght@400;500&display=swap" rel="stylesheet">
<style>
:root{--bg:#F6F6F7;--sf:#fff;--fg:#18181B;--tx2:#52525B;--mu:#71717A;--ln:#E4E4E7;--ac:#1F4FD8;--ok:#1B7F4B;--oks:#E8F5EE;--er:#C62828;--ers:#FDECEC}
@media (prefers-color-scheme:dark){:root{--bg:#111113;--sf:#1C1C1F;--fg:#F4F4F5;--tx2:#C4C4CC;--mu:#9A9AA3;--ln:#2E2E33;--ac:#7FA2FF;--ok:#6FD39C;--oks:#16291F;--er:#FF8A80;--ers:#2E1A1A}}
*{box-sizing:border-box;margin:0;padding:0}html,body{background:var(--bg);color:var(--fg);font:15px/1.5 "Noto Sans Thai",system-ui,sans-serif}
.wrap{padding:20px 16px;display:grid;gap:12px}h1{font-size:22px;font-weight:500;line-height:1.3}.sub{font-size:13px;color:var(--mu)}
.step{display:flex;gap:12px;align-items:flex-start;background:var(--sf);border:1px solid var(--ln);border-radius:20px;padding:14px 16px}
.ck{width:22px;height:22px;border-radius:50%;background:var(--ok);color:#fff;font:500 13px/22px system-ui;text-align:center;flex:none;margin-top:1px}
.ck.w{background:var(--ln);color:var(--mu)}.ck.r{background:var(--er)}
.step b{display:block;font-weight:500}.step span{font-size:13px;color:var(--tx2);display:block;overflow-wrap:anywhere}
.msg{border-radius:20px;padding:14px 16px;font-weight:500}.msg small{display:block;font-weight:400;color:var(--tx2);font-size:13px;margin-top:2px}
.ok{background:var(--oks);color:var(--ok)}.bad{background:var(--ers);color:var(--er)}
.spin{width:22px;height:22px;border-radius:50%;border:3px solid var(--ln);border-top-color:var(--ac);animation:sp .9s linear infinite;flex:none;margin-top:1px}
@keyframes sp{to{transform:rotate(360deg)}}@media (prefers-reduced-motion:reduce){.spin{animation:none}}
</style></head><body><div class="wrap"><div><h1>รับข้อมูลจาก PHOTO CHECK STUDIO</h1><div class="sub">หน้ามือถือคนถ่ายรูป</div></div><div id="b" aria-live="polite" style="display:grid;gap:8px"></div></div>
<script>
var D = __DATA__, S = { pay: null, step: 'wait', res: null, err: '', sn: null };
function op() { try { return window.top.opener || null; } catch (e) { return null; } }
function tell(m) { var w = op(); if (!w) return; m.psPH = 1; try { w.postMessage(m, D.studio); } catch (e) {} }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function step(st, t, sub) { var ic = st === 'ok' ? '<span class="ck">✓</span>' : st === 'run' ? '<span class="spin" role="img" aria-label="กำลังทำ"></span>' : st === 'bad' ? '<span class="ck r">!</span>' : '<span class="ck w">·</span>';
  return '<div class="step">' + ic + '<div><b>' + t + '</b>' + (sub ? '<span>' + sub + '</span>' : '') + '</div></div>'; }
function draw() {
  var h = '', p = S.pay && S.pay.people || [], ns = 0;
  p.forEach(function (x) { ns += (x.screens || []).length; });
  h += step(p.length ? 'ok' : S.step === 'err' ? 'bad' : 'run', p.length ? 'รับข้อมูล ' + p.length + ' คน ' + ns + ' จอ' : 'รอข้อมูลจาก PHOTO CHECK STUDIO', p.length ? esc(p.map(function (x) { return x.name; }).join(', ')) : '');
  if (p.length) h += step(S.res ? 'ok' : S.step === 'save' ? 'run' : S.step === 'err' ? 'bad' : 'wait', 'บันทึกให้หน้ามือถือ', S.step === 'save' ? 'อย่าเพิ่งปิดหน้านี้' : '');
  if (S.sn) h += step(S.sn.end ? 'ok' : S.sn.err ? 'bad' : 'run', S.sn.end ? 'ตัวอย่างสินค้า ' + S.sn.saved + ' เรื่อง' : 'ส่งตัวอย่างสินค้า' + (S.sn.n ? ' ' + S.sn.i + '/' + S.sn.n + ' ชุด' : ''),
    S.sn.err ? esc(S.sn.err) : S.sn.end ? (S.sn.have ? 'มีอยู่แล้ว ' + S.sn.have + ' เรื่อง' : '') + (S.sn.miss ? (S.sn.have ? ' • ' : '') + 'ไม่พบวิดีโอ ' + S.sn.miss + ' เรื่อง' : '') : 'อย่าเพิ่งปิดหน้านี้');
  if (S.step === 'done' && (!S.sn || S.sn.end || S.sn.err)) h += '<div class="msg ok">เสร็จแล้ว<small>คนถ่ายรูปเปิดลิงก์เดิมเห็นข้อมูลใหม่ทันที' +
    (S.res.noMail && S.res.noMail.length ? ' • ยังไม่มีอีเมลคนถ่ายรูปของ ' + esc(S.res.noMail.join(', ')) + ' — ใส่ในแท็บ “ผู้ใช้และสิทธิ์”' : '') +
    (S.res.skipped && S.res.skipped.length ? ' • ไม่ได้ส่ง ' + esc(S.res.skipped.join(', ')) + ' (ไม่ใช่ใบที่คุณเป็นคนคัดรูป)' : '') + ' • หน้าต่างนี้ปิดเองในไม่กี่วินาที</small></div>';
  if (S.step === 'err') h += '<div class="msg bad">ส่งไม่สำเร็จ<small>' + esc(S.err) + '</small></div>';
  document.getElementById('b').innerHTML = h;
}
function fail(e) { S.step = 'err'; S.err = (e && e.message) || String(e || 'ไม่ทราบสาเหตุ'); draw(); tell({ t: 'done', ok: false, err: S.err }); }
window.addEventListener('message', function (e) {
  if (e.origin !== D.studio || !e.data || !e.data.psPH || e.data.t !== 'data' || S.pay) return;
  S.pay = e.data.snap || null;
  if (!S.pay || !S.pay.people || !S.pay.people.length) { fail({ message: 'ไม่ได้รับข้อมูลใบเช็ค' }); return; }
  S.step = 'save'; draw();
  google.script.run.withFailureHandler(fail).withSuccessHandler(function (r) {
    S.res = r; S.step = 'done'; if (S.pay.sn) S.sn = { i: 0, n: 0, saved: 0, have: 0, miss: 0 }; draw(); tell({ t: 'done', ok: true, people: r.people, screens: r.screens, fresh: r.fresh, noMail: r.noMail, skipped: r.skipped, snaps: 1 });
  }).recvSave(S.pay);
});
// 5.6.4: ภาพตัวอย่างสินค้า — ระบบถามว่ามีแล้วกี่เรื่อง (snapq) แล้วส่งที่ขาดมาทีละชุด (snaps) จบด้วย snapend
window.addEventListener('message', function (e) {
  var m = e.data;
  if (e.origin !== D.studio || !m || !m.psPH || !S.res) return;
  var sfail = function (er) { S.sn = S.sn || {}; S.sn.err = (er && er.message) || String(er || 'ไม่ทราบสาเหตุ'); draw(); tell({ t: 'snaperr', err: S.sn.err }); };
  if (m.t === 'snapq') { S.sn = { i: 0, n: 0, saved: 0, have: 0, miss: 0 }; draw();
    google.script.run.withFailureHandler(sfail).withSuccessHandler(function (have) { S.sn.have = Object.keys(have || {}).length; draw(); tell({ t: 'snaphave', have: have || {} }); }).snapHave(m.keys || {}); }
  else if (m.t === 'snaps' && S.sn) { S.sn.n = m.n || 0; S.sn.i = m.i || 0; draw();
    google.script.run.withFailureHandler(sfail).withSuccessHandler(function (r) { S.sn.saved += (r && r.saved) || 0; draw(); tell({ t: 'snapok', i: m.i }); }).recvSnaps(m.part || []); }
  else if (m.t === 'snapend' && S.sn) { S.sn.end = 1; S.sn.miss = m.miss || 0; draw(); }
});
if (!D.ok) { S.step = 'err'; S.err = (D.me ? D.me + ' ' : '') + 'ส่งข้อมูลเข้าหน้ามือถือไม่ได้ — ส่งได้เฉพาะเจ้าของชีต หัวหน้า และคนคัดรูป (อีเมลในแท็บผู้ใช้และสิทธิ์)'; draw(); tell({ t: 'done', ok: false, err: S.err }); }
else if (!op()) { S.step = 'err'; S.err = 'เปิดหน้านี้จากปุ่ม “ส่งเข้าหน้ามือถือ” (หน้างานโฟลเดอร์และรูป ขั้นที่ 4) ของ PHOTO CHECK STUDIO'; draw(); }
else { draw(); tell({ t: 'ready' }); }
</script></body></html>`;
