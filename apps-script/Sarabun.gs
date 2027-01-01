/* ระบบสารบรรณ โรงเรียนบาลีสาธิตศึกษา มจร วข.เชียงใหม่ — เซิร์ฟเวอร์ (Google Apps Script)
 * หน้าเว็บอยู่ที่ GitHub Pages (docs/index.html) · ไฟล์นี้รับคำขอแบบ POST แล้วตรวจสิทธิ์ "ทุกครั้ง" ที่นี่
 *
 * ติดตั้ง (ด้วยบัญชี bali.sarabun):
 *   1) วางไฟล์นี้ในโปรเจกต์ Apps Script ใหม่ → เลือกฟังก์ชัน setup → Run (สร้างสำเนาทะเบียนไว้ทดสอบ)
 *   2) Deploy → New deployment → Web app · Execute as: Me · Who has access: Anyone → ส่งลิงก์ /exec ให้หน้าเว็บ
 *   ★ วางโค้ดรุ่นใหม่: Run ฟังก์ชัน setupBackup ก่อน 1 ครั้ง (อนุญาตสิทธิ์ + ตั้งสำรองทุกคืน) แล้วค่อย Deploy เวอร์ชันใหม่
 *   3) ใช้จริง: Run ฟังก์ชัน goLive · กลับไปทดสอบ: backToTest
 *
 * สิทธิ์ (บทบาทมาจากระบบลงเวลา NFC):
 *   แอดมิน NFC   = แอดมิน + เจ้าหน้าที่สารบรรณ
 *   ผู้บริหาร NFC = ทำแทนเจ้าหน้าที่สารบรรณได้ (ออกเลขแทน แก้ไข ยกเลิก แนบไฟล์ เปิดได้ทุกฉบับ) · ลบถาวร/ตั้งค่าไม่ได้
 *   คนอื่น       = ครู (ขอเลขและแนบไฟล์ของตัวเอง เปิดเฉพาะไฟล์ที่มีสิทธิ์) */

const TZ = 'Asia/Bangkok';
const LIVE_SHEET = '1uzlq43yF37Ro8M6THcOd9sjmXAXIkBW4rPZUPS9AY7Y';
const LIVE_FOLDER = '1YeF-ek6UWCcKGpQO4oHjLncwxnetZp3L';
const NFC_API = 'https://script.google.com/macros/s/AKfycbwCg4F2MIu7Ge8zfzWSkV4qe7f4RK8WrN6d89D5ZH4WZ4TePln5mbQ9XbBFiCxkZ2tF/exec';
const WEB = 'https://balisathit.github.io/sarabun/';
const OFFICER_EMAIL = 'k.phetsamai@gmail.com';
const SH_DOC = 'Database', SH_TEACHER = 'Teachers', SH_TYPE = 'DocTypes', SH_VIEW = 'ViewLogs', SH_ACT = 'ActivityLog', SH_READ = 'ReadLog';
const DEPTS = ['บริหารงานวิชาการ', 'บริหารงานงบประมาณ', 'บริหารงานบุคคล', 'บริหารงานทั่วไป', 'ฝ่ายกิจการนักเรียน'];
const ALL = 'ทั้งหมด', MAX_FILE = 15 * 1024 * 1024;
const MIME = ['application/pdf', 'image/jpeg', 'image/png', 'image/webp', 'image/gif', 'image/heic', 'image/heif'];
// คอลัมน์แท็บ Database (เริ่ม 0)
const D = { ID: 0, REQ: 1, REQNO: 2, BY: 3, DEP: 4, TYPE: 5, SUBJ: 6, ST: 7, NO: 8, DATE: 9, FILE: 10, CMD: 11, RESP: 12, CDATE: 13, FROM: 14, TO: 15, RUN: 16, A1: 17, A2: 18, CAL: 19, NOTI: 20, FAT: 21, NOF: 22, REF: 23, CAN: 24, FX: 25, SEC: 26 };
const DW = 27, MAX_FILES = 5;
const HEAD_FIX = { 14: 'วันที่ออกคำสั่ง', 15: 'ผู้ส่ง', 16: 'ถึง', 17: 'RunningNumber', 18: 'วันปฏิบัติเริ่มต้น', 19: 'วันปฏิบัติสิ้นสุด', 20: 'ปฏิทิน (ระบบใช้)', 21: 'แจ้งผู้รับผิดชอบเมื่อ', 22: 'แนบไฟล์เมื่อ', 23: 'ไม่ต้องมีไฟล์', 24: 'ที่ (หนังสือต้นทาง)', 25: 'ยกเลิก (เหตุผล)', 26: 'ไฟล์เพิ่มเติม (ระบบใช้)', 27: 'ลับ' };

/* ========================= ติดตั้ง / สลับโหมด (กด Run เองใน Apps Script) ========================= */
const prop_ = () => PropertiesService.getScriptProperties();
function isLive_() { return prop_().getProperty('MODE') === 'live'; }
function setup() {
  const pr = prop_();
  if (!pr.getProperty('MODE')) pr.setProperty('MODE', 'test');
  if (!pr.getProperty('TEST_SHEET')) {
    const c = SpreadsheetApp.openById(LIVE_SHEET).copy('ทดสอบ — ทะเบียนสารบรรณ (สำเนา ลบได้)');
    pr.setProperty('TEST_SHEET', c.getId());
    const t = c.getSheetByName(SH_TEACHER);
    if (t && t.getLastRow() > 1) t.getRange(2, 5, t.getLastRow() - 1, 1).clearContent();     // สำเนาไม่เก็บรหัสผ่านเดิม
    fixHead_(c);
  }
  if (!pr.getProperty('TEST_FOLDER')) pr.setProperty('TEST_FOLDER', DriveApp.createFolder('ทดสอบ — ไฟล์สารบรรณ (ลบได้)').getId());
  try { UrlFetchApp.fetch(NFC_API + '?action=config', { muteHttpExceptions: true }); } catch (e) {}
  try { CalendarApp.getDefaultCalendar().getName(); MailApp.getRemainingDailyQuota(); } catch (e) {}
  Logger.log('พร้อมแล้ว · โหมด: ' + pr.getProperty('MODE') + '\nสำเนาทดสอบ: https://docs.google.com/spreadsheets/d/' + pr.getProperty('TEST_SHEET'));
}
function goLive() { fixHead_(SpreadsheetApp.openById(LIVE_SHEET)); prop_().setProperty('MODE', 'live'); Logger.log('เปิดใช้ทะเบียนจริงแล้ว'); }
function backToTest() { prop_().setProperty('MODE', 'test'); Logger.log('กลับไปใช้สำเนาทดสอบแล้ว'); }
// หลังเลิกใช้เว็บเดิมแน่แล้วเท่านั้น: ลบรหัสผ่านครูแบบเดิมออกจากทะเบียนจริง (ย้อนกลับไม่ได้)
function clearOldPasswords() {
  if (!isLive_()) throw new Error('ใช้ได้หลัง goLive แล้วเท่านั้น');
  const t = SpreadsheetApp.openById(LIVE_SHEET).getSheetByName(SH_TEACHER);
  if (t.getLastRow() > 1) t.getRange(2, 5, t.getLastRow() - 1, 1).clearContent();
  Logger.log('ลบรหัสผ่านเดิมแล้ว');
}
function fixHead_(ss) {
  const s = ss.getSheetByName(SH_DOC);
  if (s.getMaxColumns() < DW) s.insertColumnsAfter(s.getMaxColumns(), DW - s.getMaxColumns());
  const h = s.getRange(1, 1, 1, DW).getValues()[0];
  Object.keys(HEAD_FIX).forEach(c => { if (!String(h[c - 1]).trim()) s.getRange(1, Number(c)).setValue(HEAD_FIX[c]).setFontWeight('bold'); });
}

/* ========================= รับคำขอ ========================= */
function doGet() { return HtmlService.createHtmlOutput('<p style="font:18px sans-serif">ระบบสารบรรณย้ายไปที่ <a target="_top" href="' + WEB + '">' + WEB + '</a></p>'); }
let SS_ = null;
function doPost(e) {
  SS_ = null;
  try {
    const p = JSON.parse((e && e.postData && e.postData.contents) || '{}'), a = ACTIONS[p.action];
    if (!a) throw new Error('ไม่รู้จักคำสั่งนี้');
    const me = who_(p);
    if (a.role === 'officer' && !me.officer) throw new Error('เฉพาะเจ้าหน้าที่สารบรรณและผู้บริหาร');
    if (a.role === 'admin' && !me.admin) throw new Error('เฉพาะแอดมิน');
    return json_(Object.assign({ ok: true }, a.fn(p, me)));
  } catch (err) { return json_({ ok: false, error: String(err.message || err), code: err.code || '' }); }
}
const ACTIONS = {
  boot: { fn: boot_ }, request: { fn: request_ }, open: { fn: open_ }, read: { fn: read_ }, attach: { fn: attach_ }, delfile: { fn: delfile_, role: 'officer' },
  update: { fn: update_, role: 'officer' }, nofile: { fn: nofile_, role: 'officer' }, cancel: { fn: cancel_, role: 'officer' }, readers: { fn: readers_, role: 'officer' },
  remove: { fn: remove_, role: 'admin' }, admin: { fn: adminInfo_, role: 'admin' }, setType: { fn: setType_, role: 'admin' }, delType: { fn: delType_, role: 'admin' },
  setTeacher: { fn: setTeacher_, role: 'admin' }, delTeacher: { fn: delTeacher_, role: 'admin' }, backup: { fn: backup_, role: 'admin' }
};

/* ========================= ตัวช่วย ========================= */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function ss_() { return SS_ || (SS_ = SpreadsheetApp.openById(isLive_() ? LIVE_SHEET : prop_().getProperty('TEST_SHEET'))); }
function sh_(name, head) {
  let s = ss_().getSheetByName(name);
  if (!s) { if (!head) throw new Error('ไม่พบแท็บ ' + name); s = ss_().insertSheet(name); s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); s.setFrozenRows(1); }
  return s;
}
// หัวคอลัมน์ที่เพิ่มในรุ่นใหม่ → เติมให้เองครั้งแรกที่มีการเขียน
function ensureHead_() { const k = 'HEAD' + DW + ':' + ss_().getId(), pr = prop_(); if (pr.getProperty(k)) return; fixHead_(ss_()); pr.setProperty(k, '1'); }
function stamp_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function stampOf_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss') : String(v || ''); }
function rows_(s, w) { const n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 1, n - 1, w).getValues(); }
function day_(v) { if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd'); const m = /^\d{4}-\d{2}-\d{2}/.exec(String(v || '')); return m ? m[0] : ''; }
function isDay_(v) { v = String(v || ''); return /^\d{4}-\d{2}-\d{2}$/.test(v) && !isNaN(new Date(v + 'T00:00:00Z')) ? v : ''; }
function txt_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]+/g, ' ').trim().slice(0, n || 200); }
// กันข้อความที่ผู้ใช้พิมพ์กลายเป็นสูตรในชีต
function safe_(v) { return /^[=+@\-]/.test(v) ? "'" + v : v; }
function th_(n) { return String(n).replace(/\d/g, c => '๐๑๒๓๔๕๖๗๘๙'[c]); }
function ar_(s) { return String(s).replace(/[๐-๙]/g, c => c.charCodeAt(0) - 0x0E50); }
function norm_(s) { return String(s || '').replace(/[\s\u200b-\u200d\ufeff]/g, '').replace(/^(นางสาว|นาง|นาย|น\.ส\.)/, ''); }
function lock_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { SpreadsheetApp.flush(); l.releaseLock(); } }
function act_(me, what, no, detail) {
  try { sh_(SH_ACT, ['เวลา', 'ผู้ทำ', 'ทำอะไร', 'เลขที่', 'รายละเอียด']).appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), me.name, what, "'" + no, safe_(txt_(detail, 300))]); } catch (e) {}
}

/* ========================= ใครเรียก (ถามระบบลงเวลาด้วย session เดิม) ========================= */
function needLogin_(m) { const e = new Error(m); e.code = 'login'; return e; }
function who_(p) {
  const tok = String(p.sess || '');
  if (!/^[a-f0-9]{40,80}$/i.test(tok)) throw needLogin_('กรุณาเข้าสู่ระบบด้วย LINE');
  const c = CacheService.getScriptCache();
  const k = 'w:' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tok));
  let u = JSON.parse(c.get(k) || 'null');
  if (!u) {
    let r;
    try {
      r = JSON.parse(UrlFetchApp.fetch(NFC_API, { method: 'post', contentType: 'text/plain', payload: JSON.stringify({ action: 'whoami', sess: tok }), muteHttpExceptions: true }).getContentText());
    } catch (e) { throw new Error('ตรวจการเข้าสู่ระบบไม่ได้ชั่วคราว ลองใหม่อีกครั้ง'); }
    if (!r || !r.ok) throw new Error('ตรวจการเข้าสู่ระบบไม่ได้ชั่วคราว ลองใหม่อีกครั้ง');
    if (!r.me || !r.me.key) throw needLogin_('หมดเวลาเข้าสู่ระบบ กรุณาเข้าสู่ระบบด้วย LINE อีกครั้ง');
    u = { key: String(r.me.key), name: String(r.me.name), role: String(r.me.realRole || r.me.role) };
    c.put(k, JSON.stringify(u), 300);
  }
  const t = matchTeacher_(u);
  const admin = u.role === 'admin', exec = u.role === 'exec';
  return { key: u.key, nfcName: u.name, name: t ? t.name : u.name, dep: t ? t.dep : '', email: t ? t.email : '', matched: !!t,
           role: admin ? 'admin' : exec ? 'exec' : 'teacher', admin, officer: admin || exec };
}
/* จับคู่คนในระบบลงเวลากับแท็บ Teachers: คอลัมน์ G (รหัส NFC) → ชื่อตรง → นามสกุล/ฉายาตรงและมีคนเดียว */
let T_ = null;
function teachers_() {
  if (T_ && T_.ss === ss_()) return T_.list;
  const list = rows_(sh_(SH_TEACHER), 7).filter(r => r[0] && r[1]).map(r => ({ id: String(r[0]), name: String(r[1]).trim(), pos: String(r[2] || ''), dep: String(r[3] || '').trim(), email: String(r[5] || '').replace(/[\u200b-\u200d\ufeff]/g, '').trim(), nfc: String(r[6] || '').trim() }));
  T_ = { ss: ss_(), list };
  return list;
}
function matchTeacher_(u) {
  const L = teachers_(), last = s => norm_(String(s).trim().split(/\s+/).pop());
  const one = a => a.length === 1 ? a[0] : null;
  return one(L.filter(t => t.nfc && t.nfc === u.key)) || one(L.filter(t => !t.nfc && norm_(t.name) === norm_(u.name))) || one(L.filter(t => !t.nfc && last(t.name).length >= 4 && last(t.name) === last(u.name)));
}

/* ========================= ทะเบียน ========================= */
// อ่านทั้งทะเบียน (ชีตที่คอลัมน์ยังไม่ครบ → เติมช่องว่างให้ ไม่ให้พัง)
function docRows_() { const s = sh_(SH_DOC), w = Math.min(DW, s.getMaxColumns()); return rows_(s, w).map(r => { while (r.length < DW) r.push(''); return r; }); }
function gone_(r) { return String(r[D.ST]).indexOf('ยกเลิก') >= 0; }
function resp_(v) { return String(v || '').split(',').map(x => x.trim()).filter(x => x); }
function isMine_(r, me) { return resp_(r[D.RESP]).some(x => x === ALL || x === me.name || (me.dep && x === 'ฝ่าย' + me.dep)); }
/* หนังสือลับ: คนที่ไม่ใช่เจ้าหน้าที่/ผู้ขอ/ผู้รับผิดชอบ เห็นแค่เลขกับคำว่า "หนังสือลับ" · ไฟล์เก็บในโฟลเดอร์ส่วนตัว ไม่มีลิงก์สาธารณะ เปิดผ่านระบบเท่านั้น */
function sec_(r) { return r[D.SEC] === true || String(r[D.SEC]).toUpperCase() === 'TRUE'; }
function subj_(r) { return sec_(r) ? 'หนังสือลับ' : String(r[D.SUBJ]); }          // ชื่อเรื่องสำหรับอีเมล ปฏิทิน และบันทึกการใช้งาน
function files_(r) {
  const u = link_(r[D.FILE]);
  return (u ? [{ n: 'ตัวหนังสือ', u }] : []).concat(String(r[D.FX] || '').split('\n').map(x => x.split('\t')).filter(x => x.length === 2 && link_(x[1])).map(x => ({ n: x[0], u: link_(x[1]) })));
}
function putFiles_(n, L) { n[D.FILE] = L.length ? L[0].u : ''; n[D.FX] = L.slice(1).map(x => x.n + '\t' + x.u).join('\n'); }
function canOpen_(r, me) { return me.officer || (!sec_(r) && (r[D.TYPE] === 'คำสั่ง' || r[D.TYPE] === 'ประกาศ')) || String(r[D.BY]).trim() === me.name || isMine_(r, me); }
/* อ่านแล้ว/ยังไม่อ่าน: เก็บในแท็บ ReadLog (ใคร · ฉบับไหน · เมื่อไร)
 * "ใหม่" = ถูกระบุเป็นผู้รับผิดชอบผ่านระบบใหม่แล้วยังไม่เคยเปิด หรือมีไฟล์แนบใหม่หลังเปิดครั้งล่าสุด · หนังสือเก่าก่อนหน้านี้ไม่นับ */
function reads_(me) {
  const s = ss_().getSheetByName(SH_READ), o = {};
  if (s) rows_(s, 3).forEach(r => { if (String(r[0]) === me.key) { const at = stampOf_(r[2]); if (!o[r[1]] || o[r[1]] < at) o[r[1]] = at; } });
  return o;
}
function mark_(me, ids) {
  if (!ids.length) return;
  const at = stamp_(), s = sh_(SH_READ, ['รหัสผู้อ่าน', 'ID เอกสาร', 'เมื่อ', 'ชื่อ']);
  lock_(() => {
    if (!String(s.getRange(1, 4).getValue())) s.getRange(1, 4).setValue('ชื่อ');
    const n = s.getLastRow() + 1; if (n + ids.length > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), ids.length + 200);
    s.getRange(n, 1, ids.length, 4).setValues(ids.map(x => [me.key, x, at, me.name]));
  });
}
// ใครเปิดอ่านแล้วบ้าง: กระจาย "ทั้งหมด/ฝ่าย…" เป็นรายคน แล้วเทียบกับ ReadLog
function readers_(p) {
  const { r } = find_(p.id), to = resp_(r[D.RESP]), id = String(r[D.ID]), at = {}, byKey = {};
  const T = teachers_(); T.forEach(t => { if (t.nfc) byKey[t.nfc] = t.name; });
  const s = ss_().getSheetByName(SH_READ);
  if (s) rows_(s, 4).forEach(x => { if (String(x[1]) !== id) return; const n = String(x[3] || byKey[String(x[0])] || ''), d = stampOf_(x[2]); if (n && (!at[n] || at[n] < d)) at[n] = d; });
  const people = T.filter(t => to.some(x => x === ALL || x === t.name || (t.dep && x === 'ฝ่าย' + t.dep))).map(t => ({ name: t.name, at: at[t.name] || '' }));
  to.forEach(x => { if (x !== ALL && !/^ฝ่าย/.test(x) && !people.some(q => q.name === x)) people.push({ name: x, at: at[x] || '' }); });
  return { people, since: stampOf_(r[D.NOTI]) };
}
function read_(p, me) {
  const want = (Array.isArray(p.ids) ? p.ids : []).map(String).slice(0, 300);
  mark_(me, docRows_().filter(r => want.indexOf(String(r[D.ID])) >= 0 && isMine_(r, me)).map(r => String(r[D.ID])));
  return {};
}
function isNew_(r, me, reads) { const n = stampOf_(r[D.NOTI]), at = reads[String(r[D.ID])], f = stampOf_(r[D.FAT]); return !!n && !gone_(r) && isMine_(r, me) && (!at || (!!f && at < f)); }
// "ฉบับนี้ไม่ต้องมีไฟล์" → ออกจากรายการรอแนบไฟล์ (เปลี่ยนกลับได้)
function nofile_(p, me) {
  const want = (Array.isArray(p.ids) ? p.ids : []).map(String).slice(0, 500), on = !!p.on;
  ensureHead_();
  const done = lock_(() => {
    const rows = docRows_(), hit = [];
    rows.forEach((r, i) => { if (want.indexOf(String(r[D.ID])) >= 0 && !link_(r[D.FILE]) && (r[D.NOF] === true) !== on) hit.push(i); });
    if (hit.length) sh_(SH_DOC).getRange(2, D.NOF + 1, rows.length, 1).setValues(rows.map((r, i) => [hit.indexOf(i) >= 0 ? on : r[D.NOF]]));
    return hit.map(i => String(rows[i][D.NO]));
  });
  if (done.length) act_(me, on ? 'ไม่ต้องมีไฟล์' : 'กลับมารอแนบไฟล์', done[0], done.length > 1 ? done.length + ' ฉบับ: ' + done.join(', ') : '');
  return { n: done.length };
}
function out_(r, me, reads) {
  const L = files_(r);
  if (sec_(r) && !canOpen_(r, me)) return { id: String(r[D.ID]), no: String(r[D.NO]), t: String(r[D.TYPE]), s: 'หนังสือลับ', by: '', dep: '', d: day_(r[D.DATE]), rd: day_(r[D.REQ]), from: '', rcv: '', cmd: '', cd: '', a1: '', a2: '', to: [],
    file: L.length > 0, can: false, mine: false, nf: r[D.NOF] === true, ref: '', x: gone_(r) ? 'ยกเลิก' : '', un: false, sec: true, fs: [] };
  return { id: String(r[D.ID]), no: String(r[D.NO]), t: String(r[D.TYPE]), s: String(r[D.SUBJ]), by: String(r[D.BY]), dep: String(r[D.DEP]), d: day_(r[D.DATE]), rd: day_(r[D.REQ]),
           from: String(r[D.FROM] || ''), rcv: String(r[D.TO] || ''), cmd: String(r[D.CMD] || ''), cd: day_(r[D.CDATE]), a1: day_(r[D.A1]), a2: day_(r[D.A2]), to: resp_(r[D.RESP]),
           file: !!link_(r[D.FILE]), can: canOpen_(r, me), mine: isMine_(r, me), nf: r[D.NOF] === true, ref: String(r[D.REF] || ''), x: gone_(r) ? String(r[D.CAN] || 'ยกเลิก') : '', un: !!reads && isNew_(r, me, reads), sec: sec_(r), fs: canOpen_(r, me) ? L.map(x => x.n) : [] };
}
function link_(v) { const m = /https:\/\/(?:drive|docs)\.google\.com\/[^\s"'<>]+/.exec(String(v || '')); return m ? m[0] : ''; }
function types_() { return rows_(sh_(SH_TYPE), 4).filter(r => r[0] && r[1]).map(r => ({ id: String(r[0]), n: String(r[1]).trim(), icon: String(r[2] || ''), f: String(r[3] || '').trim() || '{run_th}/{year_th}' })); }
// เลขรันจากเลขหนังสือ: ข้ามปี พ.ศ. (25xx) และรหัสหน่วยงานที่ยาวเกิน 5 หลัก เอาตัวสุดท้าย
function runOf_(no) { const m = (ar_(no).match(/\d+/g) || []).filter(x => x.length <= 5 && !(x.length === 4 && x.slice(0, 2) === '25')); return m.length ? Number(m[m.length - 1]) : 0; }
function reqYear_(r) { return Number(day_(r[D.REQ]).slice(0, 4)) || 0; }
function nextRun_(rows, type, year) {
  let mx = 0;
  rows.forEach(r => { if (String(r[D.TYPE]) === type && reqYear_(r) === year) mx = Math.max(mx, Number(r[D.RUN]) || 0, runOf_(r[D.NO])); });
  return mx + 1;
}
function fmtNo_(f, run, year) { return f.replace(/{run}/g, run).replace(/{run_th}/g, th_(run)).replace(/{year}/g, year + 543).replace(/{year_th}/g, th_(year + 543)); }
function thisYear_() { return Number(Utilities.formatDate(new Date(), TZ, 'yyyy')); }

function boot_(p, me) {
  const rows = docRows_().filter(r => r[D.ID]), y = thisYear_(), reads = reads_(me);
  return { v: 4, me: { name: me.name, dep: me.dep, role: me.role, matched: me.matched }, live: isLive_(), depts: DEPTS, today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
           types: types_().map(t => Object.assign(t, { next: fmtNo_(t.f, nextRun_(rows, t.n, y), y) })),
           people: me.officer ? teachers_().map(t => t.name) : [], docs: rows.reverse().map(r => { const o = out_(r, me, reads); if (o.sec && !p.w) { o.s = 'หนังสือลับ'; o.from = o.rcv = ''; } if (o.x && !p.w) o.s = '(ยกเลิกแล้ว) ' + o.s; return o; }) };       // w = หน้าเว็บรุ่นที่แสดงสถานะยกเลิกเอง · ที่อื่น (บอท) ให้เห็นในชื่อเรื่อง
}
/* เขียนทั้งแถว (ใช้ร่วมกันทุกคำสั่งที่แก้เอกสาร): fn รับสำเนาแถว แก้แล้วคืน · ทำในล็อก อ่านค่าล่าสุดก่อนเสมอ */
function patch_(id, fn) {
  ensureHead_();
  return lock_(() => {
    const { rows, i, r, at } = find_(id), n = r.slice();
    fn(n, r, rows, i);
    [D.NOTI, D.FAT].forEach(k => { n[k] = stampOf_(n[k]); });
    const w = n.slice(D.BY); w[D.NO - D.BY] = "'" + n[D.NO];
    [D.SUBJ, D.FROM, D.TO, D.CAN, D.FX].forEach(k => { w[k - D.BY] = safe_(String(n[k] || '')); });
    if (n[D.REF]) w[D.REF - D.BY] = "'" + n[D.REF];
    sh_(SH_DOC).getRange(at, D.BY + 1, 1, w.length).setValues([w]);
    if (day_(n[D.REQ]) !== day_(r[D.REQ])) sh_(SH_DOC).getRange(at, D.REQ + 1).setValue(n[D.REQ]);
    return n;
  });
}
function setFile_(n, url, name) {
  const L = files_(n);
  if (name && L.length) { if (L.length >= MAX_FILES) throw new Error('แนบได้ไม่เกิน ' + MAX_FILES + ' ไฟล์'); L.push({ n: txt_(name, 100) || 'ไฟล์ ' + (L.length + 1), u: url }); } else L[0] = { n: '', u: url };     // มีชื่อ = เพิ่มต่อท้าย · ไม่มีชื่อ = แทนที่ตัวหนังสือ
  putFiles_(n, L);
  n[D.FAT] = stamp_(); n[D.NOF] = ''; if (resp_(n[D.RESP]).length) n[D.NOTI] = n[D.FAT]; }
function validTo_(list, keep) {
  const valid = [ALL].concat(DEPTS.map(x => 'ฝ่าย' + x), teachers_().map(t => t.name));
  const to = (Array.isArray(list) ? list : []).map(x => txt_(x)).filter((x, i, a) => x && a.indexOf(x) === i);
  if (to.some(x => valid.indexOf(x) < 0 && keep.indexOf(x) < 0)) throw new Error('มีชื่อผู้รับผิดชอบที่ไม่อยู่ในรายชื่อ');
  return to;
}
// วันที่รับ/ออกเลขย้อนหลัง (เจ้าหน้าที่เท่านั้น) · เลขรันต่อจากเลขของปีนั้น
function reqDate_(v, me) {
  const d = me.officer ? isDay_(v) : '', t = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  if (!d || d === t) return new Date();
  if (d > t) throw new Error('วันที่รับ/ออกเลขอยู่ในอนาคต');
  return new Date(d + 'T12:00:00+07:00');
}
function noAll_(sec, to) { if (sec && to.indexOf(ALL) >= 0) throw new Error('หนังสือลับเลือกผู้รับผิดชอบเป็น "ทั้งหมด" ไม่ได้ เลือกเป็นรายคน'); }
function days_(p) {
  const a1 = isDay_(p.a1), a2 = isDay_(p.a2);
  if (a2 && !a1) throw new Error('ใส่วันปฏิบัติเริ่มต้นด้วย');
  if (a2 && a2 < a1) throw new Error('วันปฏิบัติสิ้นสุดอยู่ก่อนวันเริ่มต้น');
  return [a1, a2];
}
// หลังบันทึก: ปรับปฏิทิน + ส่งอีเมล (ถ้าติ๊ก) · ล้มเหลวไม่ทำให้การบันทึกเสีย แค่เตือน
function after_(row, notify, warn) {
  const id = String(row[D.ID]), to = resp_(row[D.RESP]), emails = to.length ? emailsOf_(to) : [], a1 = day_(row[D.A1]), a2 = day_(row[D.A2]);
  try {
    const c = row.slice(); c[D.A1] = a1; c[D.A2] = a2;
    const cal = calendar_(c, emails);
    if (cal !== String(row[D.CAL] || '')) { row[D.CAL] = cal; lock_(() => { sh_(SH_DOC).getRange(find_(id).at, D.CAL + 1).setValue(cal); }); }
  } catch (e) { warn.push('ลงปฏิทินไม่สำเร็จ'); }
  if (!notify || !to.length) return 0;
  if (!emails.length) { warn.push('ไม่ได้ส่งอีเมล เพราะผู้รับผิดชอบยังไม่มีอีเมลในระบบ'); return 0; }
  if (mail_(emails, '[สารบรรณ] ' + subj_(row) + ' (' + row[D.NO] + ')', [['ประเภท', row[D.TYPE]], ['เลขที่', row[D.NO]], ['เรื่อง', subj_(row)], ['จาก', sec_(row) ? 'ดูในระบบ' : row[D.FROM] || '-'], ['ผู้สั่งการ', row[D.CMD] || '-'], ['ผู้รับผิดชอบ', to.join(', ')], ['วันปฏิบัติ', a1 ? a1 + (a2 && a2 !== a1 ? ' ถึง ' + a2 : '') : '-']], WEB + '#mine')) return emails.length;
  warn.push('ส่งอีเมลไม่สำเร็จ (อาจเกินโควตาของวันนี้)'); return 0;
}
function request_(p, me) {
  const type = types_().find(t => t.n === p.t), s = txt_(p.s, 500), d = isDay_(p.d), dep = txt_(p.dep, 60);
  if (!type) throw new Error('เลือกประเภทเอกสาร');
  if (!s) throw new Error('ใส่ชื่อเรื่อง');
  if (!d) throw new Error('เลือกวันที่');
  if (DEPTS.indexOf(dep) < 0) throw new Error('เลือกฝ่าย');
  let by = me.name;
  if (me.officer && p.by && p.by !== me.name) { if (!teachers_().some(t => t.name === p.by)) throw new Error('ไม่พบชื่อผู้ขอ'); by = p.by; }
  // ตรวจทุกอย่างให้ผ่านก่อนออกเลข (ไฟล์เสีย/ชื่อผิด ต้องไม่เสียเลข)
  const to = me.officer ? validTo_(p.to, []) : [], [a1, a2] = me.officer ? days_(p) : ['', ''], blob = p.file ? fileBlob_(p.file) : null, sec = me.officer && p.sec === true, at0 = reqDate_(p.rd, me);
  noAll_(sec, to);
  ensureHead_();
  const c = CacheService.getScriptCache(), rk = /^[\w-]{8,40}$/.test(p.rid || '') ? 'r:' + me.key + ':' + p.rid : '';
  const res = lock_(() => {
    const dup = rk && c.get(rk);                    // กดซ้ำ/เน็ตหลุดแล้วส่งใหม่ → ได้เลขเดิม ไม่ออกเลขซ้ำ
    if (dup) return { id: dup, dup: true };
    const sh = sh_(SH_DOC), y = day_(at0) === day_(new Date()) ? thisYear_() : Number(day_(at0).slice(0, 4)), run = nextRun_(docRows_(), type.n, y), no = fmtNo_(type.f, run, y), id = Utilities.getUuid(), ref = txt_(p.ref, 80);
    const row = Array(DW).fill('');
    row[D.ID] = id; row[D.REQ] = at0; row[D.SEC] = sec ? true : ''; row[D.REQNO] = '-'; row[D.BY] = by; row[D.DEP] = dep; row[D.TYPE] = type.n; row[D.SUBJ] = safe_(s); row[D.ST] = 'ออกเลขแล้ว'; row[D.NO] = "'" + no; row[D.DATE] = d;
    row[D.FROM] = safe_(txt_(p.from)); row[D.TO] = safe_(txt_(p.rcv)); row[D.RUN] = run; row[D.REF] = ref ? "'" + ref : ''; row[D.RESP] = to.join(', '); row[D.A1] = a1; row[D.A2] = a2; row[D.NOTI] = to.length ? stamp_() : '';
    const at = sh.getLastRow() + 1;
    if (at > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 20);
    sh.getRange(at, 1, 1, DW).setValues([row]);
    if (rk) c.put(rk, id, 1200);
    return { id, no };
  });
  const warn = [];
  let r = find_(res.id).r, sent = 0;
  if (blob && !link_(r[D.FILE])) {
    try { const url = saveBlob_(blob, sec_(r)); r = patch_(res.id, n => setFile_(n, url)); } catch (e) { warn.push('ออกเลขแล้ว แต่แนบไฟล์ไม่สำเร็จ แนบใหม่ได้ภายหลัง'); }
  }
  if (!res.dup) {
    act_(me, 'ออกเลข' + type.n, r[D.NO], subj_(r) + (by !== me.name ? ' · ขอแทน ' + by : '') + (link_(r[D.FILE]) ? ' · แนบไฟล์' : ''));
    if (to.length) { if (isMine_(r, me)) mark_(me, [res.id]); sent = after_(r, p.notify, warn); }
    if (!me.admin) mail_([OFFICER_EMAIL], '[สารบรรณ] ' + by + ' ขอเลข' + type.n + ' ' + r[D.NO], [['ผู้ขอ', by], ['ฝ่าย', dep], ['ประเภท', type.n], ['เลขที่', r[D.NO]], ['เรื่อง', subj_(r)]], WEB);
  }
  return { doc: out_(r, me), warn, sent };
}
// แนบไฟล์: ผู้ขอแนบของตัวเองได้เมื่อยังไม่มีไฟล์ · เปลี่ยนไฟล์ที่มีแล้วเป็นหน้าที่เจ้าหน้าที่ (กันเปลี่ยนฉบับที่ลงนามแล้ว)
function attach_(p, me) {
  const ok = r => {
    if (!me.officer && String(r[D.BY]).trim() !== me.name) throw new Error('แนบได้เฉพาะหนังสือที่ท่านเป็นผู้ขอ');
    if (gone_(r)) throw new Error('หนังสือนี้ยกเลิกแล้ว');
    if (!me.officer && !p.add && link_(r[D.FILE])) throw new Error('มีไฟล์แล้ว ถ้าต้องการเปลี่ยนให้แจ้งเจ้าหน้าที่สารบรรณ');
  };
  const cur = find_(p.id).r, blob = fileBlob_(p.file || {});
  ok(cur);
  if (p.add && files_(cur).length >= MAX_FILES) throw new Error('แนบได้ไม่เกิน ' + MAX_FILES + ' ไฟล์');
  const url = saveBlob_(blob, sec_(cur));
  const row = patch_(p.id, (n, r) => { ok(r); setFile_(n, url, p.add ? blob.getName() || 'ไฟล์แนบ' : ''); });
  if (isMine_(row, me)) mark_(me, [String(row[D.ID])]);
  act_(me, 'แนบไฟล์' + row[D.TYPE], row[D.NO], subj_(row) + ' · รวม ' + files_(row).length + ' ไฟล์');
  return { doc: out_(row, me) };
}
// เอาไฟล์ออกทีละไฟล์ (เจ้าหน้าที่) → ย้ายไปถังขยะ Drive กู้คืนได้ 30 วัน · เอาตัวหนังสือออก ไฟล์ถัดไปขึ้นแทน
function delfile_(p, me) {
  let gone = '';
  const row = patch_(p.id, n => {
    const L = files_(n), i = Number(p.i);
    if (L.length !== Number(p.c) || !L[i]) throw new Error('รายการไฟล์เปลี่ยนไปแล้ว รีเฟรชก่อนลองใหม่');
    gone = L.splice(i, 1)[0].u; putFiles_(n, L);
  });
  const warn = [];
  try { DriveApp.getFileById(fid_(gone)).setTrashed(true); } catch (e) { warn.push('เอาออกจากทะเบียนแล้ว แต่ไฟล์ยังอยู่ใน Drive'); }
  act_(me, 'เอาไฟล์ออก' + row[D.TYPE], row[D.NO], subj_(row) + ' · ' + gone);
  return { doc: out_(row, me), warn };
}
// ตั้ง/ยกเลิก "ลับ": ย้ายไฟล์ไปโฟลเดอร์ส่วนตัวและปิดลิงก์ (โฟลเดอร์ปกติเปิดได้ทุกคนที่มีลิงก์ จึงต้องย้ายออก)
function secFolder_() {
  const pr = prop_(), k = isLive_() ? 'SECRET_FOLDER' : 'SECRET_FOLDER_TEST', id = pr.getProperty(k);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder((isLive_() ? '' : 'ทดสอบ — ') + 'เอกสารลับ — สารบรรณ'); pr.setProperty(k, f.getId()); return f;
}
function share_(file, sec) {
  if (sec) { file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.EDIT); if (String(file.getSharingAccess()) !== String(DriveApp.Access.PRIVATE)) throw new Error('ยังเปิดสาธารณะอยู่'); }
  else file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
}
function moveFiles_(row, warn) {
  const sec = sec_(row);
  files_(row).forEach((x, i) => {
    try { const f = DriveApp.getFileById(fid_(x.u)); f.moveTo(sec ? secFolder_() : DriveApp.getFolderById(isLive_() ? LIVE_FOLDER : prop_().getProperty('TEST_FOLDER'))); share_(f, sec); }
    catch (e) { warn.push((sec ? 'ปิดลิงก์ไฟล์ที่ ' : 'เปิดลิงก์ไฟล์ที่ ') + (i + 1) + ' ไม่สำเร็จ ตั้งสิทธิ์ใน Drive เอง'); }
  });
}
// ยกเลิกหนังสือ: เลขยังอยู่ในทะเบียน ไม่นำไปออกซ้ำ · on=false = เรียกคืน
function cancel_(p, me) {
  const why = txt_(p.why, 200), on = p.on !== false;
  if (on && !why) throw new Error('ใส่เหตุผลที่ยกเลิก');
  const row = patch_(p.id, n => {
    if (gone_(n) === on) throw new Error(on ? 'หนังสือนี้ยกเลิกไปแล้ว' : 'หนังสือนี้ไม่ได้ยกเลิกอยู่');
    n[D.ST] = on ? 'ยกเลิก' : 'ออกเลขแล้ว'; n[D.CAN] = on ? why + ' (' + me.name + ' · ' + stamp_().slice(0, 16) + ')' : '';
  });
  const warn = []; after_(row, false, warn);
  act_(me, (on ? 'ยกเลิก' : 'เรียกคืน') + row[D.TYPE], row[D.NO], subj_(row) + (on ? ' · เหตุผล: ' + why : ''));
  return { doc: out_(row, me), warn };
}
function find_(id) {
  const rows = docRows_(), i = rows.findIndex(r => String(r[D.ID]) === String(id || '') && r[D.ID]);
  if (i < 0) throw new Error('ไม่พบเอกสารนี้ (อาจถูกลบไปแล้ว)');
  return { rows, i, r: rows[i], at: i + 2 };
}
// ลิงก์ไฟล์ออกจากเซิร์ฟเวอร์ทางนี้ทางเดียว: ตรวจสิทธิ์ + บันทึกว่าใครเปิด
function open_(p, me) {
  const { r } = find_(p.id), F = files_(r)[Number(p.i) || 0], url = F && F.u;
  if (!url) throw new Error('ยังไม่มีไฟล์แนบ');
  if (!canOpen_(r, me)) throw new Error('ท่านไม่มีสิทธิ์เปิดไฟล์นี้');
  const n = new Date(), f = x => Utilities.formatDate(n, TZ, x);
  try { sh_(SH_VIEW).appendRow([f('dd/MM/') + (Number(f('yyyy')) + 543) + ' เวลา ' + f('HH:mm:ss') + ' น.', me.name, safe_(r[D.TYPE] + ' ' + r[D.NO] + ' ' + subj_(r)), url]); } catch (e) {}
  if (isMine_(r, me)) mark_(me, [String(r[D.ID])]);
  if (!sec_(r)) return { url };
  const b = DriveApp.getFileById(fid_(url)).getBlob();                                     // ลับ: ส่งตัวไฟล์ให้คนที่มีสิทธิ์ ไม่ส่งลิงก์
  return { data: Utilities.base64Encode(b.getBytes()), type: b.getContentType() };
}
function fid_(url) { const m = /\/d\/([\w-]{10,})|[?&]id=([\w-]{10,})/.exec(url); return m ? m[1] || m[2] : ''; }
function update_(p, me) {
  const s = txt_(p.s, 500), no = txt_(p.no, 80), d = isDay_(p.d), dep = txt_(p.dep, 60), [a1, a2] = days_(p);
  if (!s || !no || !d) throw new Error('ใส่เรื่อง เลขที่ และวันที่ให้ครบ');
  if (!types_().some(t => t.n === p.t)) throw new Error('ประเภทเอกสารไม่ถูกต้อง');
  if (DEPTS.indexOf(dep) < 0) throw new Error('เลือกฝ่าย');
  const cur = find_(p.id).r, names = teachers_().map(t => t.name), to = validTo_(p.to, resp_(cur[D.RESP]));
  if (gone_(cur)) throw new Error('หนังสือนี้ยกเลิกแล้ว เรียกคืนก่อนแก้ไข');
  const sec = typeof p.sec === 'boolean' ? p.sec : sec_(cur), rd = isDay_(p.rd) && p.rd !== day_(cur[D.REQ]) ? reqDate_(p.rd, me) : null;
  noAll_(sec, to);
  const url = p.file ? saveBlob_(fileBlob_(p.file), sec) : '';
  const row = patch_(p.id, (n, r, rows, i) => {
    if (rd) n[D.REQ] = rd;
    n[D.SEC] = sec ? true : '';
    const y = reqYear_(n);
    if (rows.some((x, j) => j !== i && String(x[D.TYPE]) === p.t && reqYear_(x) === y && ar_(x[D.NO]) === ar_(no))) throw new Error('เลขที่ ' + no + ' มีอยู่แล้วในประเภทนี้');
    n[D.RUN] = (String(r[D.NO]) === no ? Number(r[D.RUN]) || runOf_(no) : runOf_(no)) || '';
    if (names.indexOf(p.by) >= 0) n[D.BY] = p.by;
    if (!p.cmd || names.indexOf(p.cmd) >= 0) n[D.CMD] = txt_(p.cmd);
    n[D.DEP] = dep; n[D.TYPE] = p.t; n[D.SUBJ] = s; n[D.NO] = no; n[D.DATE] = d; n[D.RESP] = to.join(', '); n[D.CDATE] = isDay_(p.cd);
    n[D.FROM] = txt_(p.from); n[D.TO] = txt_(p.rcv); n[D.A1] = a1; n[D.A2] = a2; if (typeof p.ref === 'string') n[D.REF] = txt_(p.ref, 80);
    const had = resp_(r[D.RESP]);
    if (url) setFile_(n, url); else if (typeof p.nf === 'boolean') n[D.NOF] = p.nf && !link_(r[D.FILE]) ? true : '';
    if (to.some(x => had.indexOf(x) < 0)) n[D.NOTI] = stamp_();
  });
  if (isMine_(row, me)) mark_(me, [String(row[D.ID])]);          // คนที่บันทึกเอง ถือว่าเห็นแล้ว
  const warn = [];
  if (sec !== sec_(cur)) moveFiles_(row, warn);
  const sent = after_(row, p.notify, warn);
  act_(me, 'แก้ไข' + p.t, no, subj_(row) + (sec !== sec_(cur) ? (sec ? ' · ตั้งเป็นลับ' : ' · เลิกลับ') : '') + (rd ? ' · วันที่รับ ' + day_(rd) : '') + (url ? ' · แนบไฟล์' : '') + (sent ? ' · แจ้งอีเมล ' + sent + ' คน' : ''));
  return { doc: out_(row, me), warn, sent };
}
function fileBlob_(f) {
  if (MIME.indexOf(f.type) < 0) throw new Error('แนบได้เฉพาะ PDF หรือรูปภาพ');
  let b; try { b = Utilities.base64Decode(String(f.data || '')); } catch (e) { throw new Error('อ่านไฟล์ไม่ได้ ลองเลือกใหม่'); }
  if (!b.length) throw new Error('ไฟล์ว่าง');
  if (b.length > MAX_FILE) throw new Error('ไฟล์ใหญ่เกิน 15 MB');
  return Utilities.newBlob(b, f.type, txt_(f.name, 120) || 'เอกสาร');
}
function saveBlob_(blob, sec) {
  const file = (sec ? secFolder_() : DriveApp.getFolderById(isLive_() ? LIVE_FOLDER : prop_().getProperty('TEST_FOLDER'))).createFile(blob);
  share_(file, sec);
  return file.getUrl();
}
function remove_(p, me) {
  // ลบถาวรได้เฉพาะฉบับที่ยกเลิกแล้ว (ถ้าเป็นฉบับล่าสุดของประเภท เลขจะถูกใช้ซ้ำ)
  const r = lock_(() => { const x = find_(p.id); if (!gone_(x.r)) throw new Error('ยกเลิกหนังสือก่อน แล้วจึงลบถาวรได้'); sh_(SH_DOC).deleteRow(x.at); return x.r; });
  try { if (r[D.CAL] && isLive_()) { const ev = CalendarApp.getDefaultCalendar().getEventById(String(r[D.CAL])); if (ev) ev.deleteEvent(); } } catch (e) {}
  act_(me, 'ลบ' + r[D.TYPE], r[D.NO], subj_(r) + files_(r).map(x => ' · ไฟล์ ' + x.u).join(''));
  return {};
}

/* ========================= อีเมล / ปฏิทิน ========================= */
function emailsOf_(to) {
  const out = {};
  teachers_().forEach(t => { if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(t.email) && to.some(x => x === ALL || x === t.name || (t.dep && x === 'ฝ่าย' + t.dep))) out[t.email.toLowerCase()] = 1; });
  return Object.keys(out);
}
// โหมดทดสอบ: ส่งถึงเจ้าหน้าที่คนเดียว ไม่รบกวนครู · ใช้จริง: ส่งแบบ bcc ผู้รับไม่เห็นอีเมลกัน
function mail_(to, subject, rows, link) {
  try {
    const h = s => String(s).replace(/[&<>"]/g, c => '&#' + c.charCodeAt(0) + ';'), live = isLive_();
    const html = '<div style="font-family:sans-serif;max-width:560px"><h3 style="background:#00796b;color:#fff;padding:12px 16px;margin:0;border-radius:8px 8px 0 0">ระบบสารบรรณ</h3><div style="border:1px solid #d3e2df;padding:16px;border-radius:0 0 8px 8px"><table>' +
      rows.map(r => '<tr><td style="padding:4px 14px 4px 0;color:#566b67;vertical-align:top;white-space:nowrap">' + h(r[0]) + '</td><td style="padding:4px 0"><b>' + h(r[1]) + '</b></td></tr>').join('') +
      '</table><p><a href="' + link + '" style="display:inline-block;background:#00796b;color:#fff;padding:10px 20px;border-radius:8px;text-decoration:none">เปิดในระบบสารบรรณ</a></p></div></div>';
    const m = { to: OFFICER_EMAIL, subject: (live ? '' : '[ทดสอบ] ') + subject, body: rows.map(r => r[0] + ': ' + r[1]).join('\n') + '\n\n' + link, htmlBody: html, name: 'ระบบสารบรรณ บาลีสาธิตฯ' };
    if (live) { const o = to.filter(x => x.toLowerCase() !== OFFICER_EMAIL); if (o.length) { m.bcc = o.join(','); } }
    MailApp.sendEmail(m);
    return true;
  } catch (e) { return false; }
}
// หนังสือรับที่มีวันปฏิบัติ → 1 กิจกรรมต่อ 1 ฉบับ (จำรหัสไว้ แก้ครั้งต่อไปปรับกิจกรรมเดิม ไม่สร้างซ้ำ)
function calendar_(r, emails) {
  const id = String(r[D.CAL] || '');
  if (!isLive_()) return id;
  const cal = CalendarApp.getDefaultCalendar(), want = r[D.TYPE] === 'หนังสือรับ' && r[D.A1] && !gone_(r), T = sec_(r) ? 'หนังสือลับ ' + r[D.NO] : r[D.SUBJ];
  let ev = null;
  if (id) { try { ev = cal.getEventById(id); } catch (e) {} }
  if (!want) { if (ev) ev.deleteEvent(); return ''; }
  const dt = (s, n) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d + (n || 0)); };
  const a = dt(r[D.A1]), b = dt(r[D.A2] || r[D.A1], 1);
  if (!ev) ev = cal.getEvents(a, dt(r[D.A1], 1)).find(x => x.isAllDayEvent() && x.getTitle() === T) || null;    // กิจกรรมที่ระบบเดิมสร้างไว้
  const desc = 'เลขหนังสือ: ' + r[D.NO] + '\nจาก: ' + (sec_(r) ? 'ดูในระบบ' : r[D.FROM] || '-') + '\nผู้รับผิดชอบ: ' + (r[D.RESP] || '-') + '\n\n' + WEB + '#mine';
  if (!ev) return cal.createAllDayEvent(T, a, b, { description: desc, guests: emails.join(','), sendInvites: false }).getId();
  ev.setTitle(T); ev.setAllDayDates(a, b); ev.setDescription(desc);
  const have = ev.getGuestList().map(g => g.getEmail().toLowerCase());
  emails.forEach(x => { if (have.indexOf(x) < 0) ev.addGuest(x); });
  have.forEach(x => { if (emails.indexOf(x) < 0) ev.removeGuest(x); });
  return ev.getId();
}

/* ========================= จัดการ (แอดมิน) ========================= */
function adminInfo_() {
  const v = sh_(SH_VIEW), n = v.getLastRow(), k = Math.min(100, n - 1);
  const views = k > 0 ? v.getRange(n - k + 1, 1, k, 3).getDisplayValues().reverse().map(r => ({ at: r[0], who: r[1], what: r[2] })) : [];
  const a = ss_().getSheetByName(SH_ACT), an = a ? a.getLastRow() : 0, ak = Math.min(100, an - 1);
  const acts = ak > 0 ? a.getRange(an - ak + 1, 1, ak, 5).getDisplayValues().reverse().map(r => ({ at: r[0], who: r[1], what: r[2], no: r[3], detail: r[4] })) : [];
  return { teachers: teachers_(), views, acts, sheet: 'https://docs.google.com/spreadsheets/d/' + ss_().getId(), live: isLive_(), auto: prop_().getProperty('BACKUP_ON') === '1', last: prop_().getProperty('BACKUP_LAST') || '' };
}
function rowAt_(s, id) { const i = rows_(s, 1).findIndex(r => String(r[0]) === String(id)); if (i < 0) throw new Error('ไม่พบรายการนี้'); return i + 2; }
function setType_(p, me) {
  const n = txt_(p.n, 60), f = txt_(p.f, 80);
  if (!n) throw new Error('ใส่ชื่อประเภท');
  if (!/{run(_th)?}/.test(f)) throw new Error('รูปแบบเลขต้องมี {run_th} หรือ {run}');
  lock_(() => {
    const s = sh_(SH_TYPE), L = types_();
    if (L.some(t => t.n === n && t.id !== p.id)) throw new Error('มีประเภทนี้แล้ว');
    if (!p.id) { s.appendRow([Utilities.getUuid(), safe_(n), '', safe_(f)]); return; }
    const at = rowAt_(s, p.id), old = L.find(t => t.id === p.id);
    if (old.n !== n && docRows_().some(r => String(r[D.TYPE]) === old.n)) throw new Error('มีเอกสารใช้ประเภท "' + old.n + '" อยู่ เปลี่ยนชื่อไม่ได้ (เปลี่ยนรูปแบบเลขได้)');
    s.getRange(at, 2).setValue(safe_(n)); s.getRange(at, 4).setValue(safe_(f));
  });
  act_(me, 'ตั้งประเภทเอกสาร', '', n + ' · ' + f);
  return {};
}
function delType_(p, me) {
  const t = types_().find(x => x.id === p.id);
  if (!t) throw new Error('ไม่พบประเภทนี้');
  if (docRows_().some(r => String(r[D.TYPE]) === t.n)) throw new Error('มีเอกสารใช้ประเภทนี้อยู่ ลบไม่ได้');
  lock_(() => sh_(SH_TYPE).deleteRow(rowAt_(sh_(SH_TYPE), p.id)));
  act_(me, 'ลบประเภทเอกสาร', '', t.n);
  return {};
}
function setTeacher_(p, me) {
  const n = txt_(p.name, 100), dep = txt_(p.dep, 60), email = txt_(p.email, 120), nfc = txt_(p.nfc, 40);
  if (!n || /,/.test(n)) throw new Error('ใส่ชื่อ (ห้ามมีเครื่องหมาย ,)');
  if (DEPTS.indexOf(dep) < 0) throw new Error('เลือกฝ่าย');
  if (email && !/^[^\s@,]+@[^\s@,]+\.[^\s@,]+$/.test(email)) throw new Error('อีเมลไม่ถูกต้อง');
  let ren = 0;
  lock_(() => {
    const s = sh_(SH_TEACHER), L = teachers_();
    if (L.some(t => t.name === n && t.id !== p.id)) throw new Error('มีชื่อนี้แล้ว');
    if (nfc && L.some(t => t.nfc === nfc && t.id !== p.id)) throw new Error('รหัสลงเวลานี้ใช้กับคนอื่นแล้ว');
    if (!p.id) { s.appendRow([Utilities.getUuid(), safe_(n), 'ครู', dep, '', safe_(email), safe_(nfc)]); return; }
    const at = rowAt_(s, p.id), old = L.find(t => t.id === p.id).name;
    s.getRange(at, 2).setValue(safe_(n)); s.getRange(at, 4).setValue(dep); s.getRange(at, 6, 1, 2).setValues([[safe_(email), safe_(nfc)]]);
    if (old !== n) {                                   // เปลี่ยนชื่อ → ตามไปแก้ในทะเบียน ไม่งั้นเจ้าตัวเสียสิทธิ์เปิดไฟล์เดิม
      const d = sh_(SH_DOC);
      docRows_().forEach((r, i) => {
        const x = resp_(r[D.RESP]), hit = x.indexOf(old) >= 0;
        if (hit) d.getRange(i + 2, D.RESP + 1).setValue(x.map(q => q === old ? n : q).join(', '));
        if (String(r[D.BY]) === old) d.getRange(i + 2, D.BY + 1).setValue(n);
        if (String(r[D.CMD]) === old) d.getRange(i + 2, D.CMD + 1).setValue(n);
        if (hit || String(r[D.BY]) === old || String(r[D.CMD]) === old) ren++;
      });
    }
  });
  T_ = null;
  act_(me, 'แก้รายชื่อครู', '', n + ' · ' + dep + (ren ? ' · แก้ชื่อในทะเบียน ' + ren + ' ฉบับ' : ''));
  return { ren };
}
function delTeacher_(p, me) {
  const t = teachers_().find(x => x.id === p.id);
  if (!t) throw new Error('ไม่พบรายชื่อนี้');
  lock_(() => sh_(SH_TEACHER).deleteRow(rowAt_(sh_(SH_TEACHER), p.id)));
  T_ = null;
  act_(me, 'ลบรายชื่อครู', '', t.name);
  return {};
}
/* สำรองข้อมูล: คัดลอกทั้งชีตไปโฟลเดอร์ "สำรอง — ทะเบียนสารบรรณ" ใน Drive ของบัญชีสารบรรณ (ไม่รวมรหัสผ่านเดิม)
 * ทุกคืนราวตี 2 · คืนไหนทะเบียนไม่เปลี่ยน ไม่ทำซ้ำ · เก็บ 30 ชุดล่าสุด ชุดเก่ากว่าย้ายไปถังขยะ */
const BK_NAME = 'สำรอง — ทะเบียนสารบรรณ', BK_KEEP = 30;
function setupBackup() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'nightlyBackup') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('nightlyBackup').timeBased().everyDays(1).atHour(2).inTimezone(TZ).create();
  prop_().setProperty('BACKUP_ON', '1');
  ensureHead_();
  const c = copyNow_();
  Logger.log('ตั้งสำรองทุกคืนแล้ว · สำรองชุดแรก: ' + c.getName() + '\nขั้นต่อไป: Deploy → Manage deployments → เวอร์ชันใหม่');
}
function bkFolder_() {
  const pr = prop_(), id = pr.getProperty('BACKUP_FOLDER');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder(BK_NAME); pr.setProperty('BACKUP_FOLDER', f.getId()); return f;
}
function copyNow_() {
  const at = stamp_(), c = ss_().copy(BK_NAME + ' ' + at.slice(0, 16).replace(':', '.')), t = c.getSheetByName(SH_TEACHER);
  if (t && t.getLastRow() > 1) t.getRange(2, 5, t.getLastRow() - 1, 1).clearContent();
  const f = bkFolder_(), old = [];
  DriveApp.getFileById(c.getId()).moveTo(f);
  prop_().setProperty('BACKUP_LAST', at);
  const it = f.getFiles(); while (it.hasNext()) { const x = it.next(); if (x.getName().indexOf(BK_NAME) === 0) old.push(x); }
  old.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(BK_KEEP).forEach(x => x.setTrashed(true));
  return c;
}
function nightlyBackup() {
  if (!isLive_()) return;
  const last = prop_().getProperty('BACKUP_LAST') || '', mod = stampOf_(DriveApp.getFileById(LIVE_SHEET).getLastUpdated());
  if (!last || mod > last) copyNow_();
}
function backup_(p, me) {
  const c = copyNow_();
  act_(me, 'สำรองข้อมูล', '', c.getName());
  return { name: c.getName(), url: c.getUrl() };
}
