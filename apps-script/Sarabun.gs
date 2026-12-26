/* ระบบสารบรรณ โรงเรียนบาลีสาธิตศึกษา มจร วข.เชียงใหม่ — เซิร์ฟเวอร์ (Google Apps Script)
 * หน้าเว็บอยู่ที่ GitHub Pages (docs/index.html) · ไฟล์นี้รับคำขอแบบ POST แล้วตรวจสิทธิ์ "ทุกครั้ง" ที่นี่
 *
 * ติดตั้ง (ด้วยบัญชี bali.sarabun):
 *   1) วางไฟล์นี้ในโปรเจกต์ Apps Script ใหม่ → เลือกฟังก์ชัน setup → Run (สร้างสำเนาทะเบียนไว้ทดสอบ)
 *   2) Deploy → New deployment → Web app · Execute as: Me · Who has access: Anyone → ส่งลิงก์ /exec ให้หน้าเว็บ
 *   3) ใช้จริง: Run ฟังก์ชัน goLive · กลับไปทดสอบ: backToTest
 *
 * สิทธิ์ (บทบาทมาจากระบบลงเวลา NFC):
 *   แอดมิน NFC   = แอดมิน + เจ้าหน้าที่สารบรรณ
 *   ผู้บริหาร NFC = ทำแทนเจ้าหน้าที่สารบรรณได้ (ออกเลขแทน แก้ไข แนบไฟล์ เปิดได้ทุกฉบับ) · ลบ/ตั้งค่าไม่ได้
 *   คนอื่น       = ครู (ขอเลขของตัวเอง เปิดเฉพาะไฟล์ที่มีสิทธิ์) */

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
const D = { ID: 0, REQ: 1, REQNO: 2, BY: 3, DEP: 4, TYPE: 5, SUBJ: 6, ST: 7, NO: 8, DATE: 9, FILE: 10, CMD: 11, RESP: 12, CDATE: 13, FROM: 14, TO: 15, RUN: 16, A1: 17, A2: 18, CAL: 19, NOTI: 20, FAT: 21, NOF: 22 };
const DW = 23;
const HEAD_FIX = { 14: 'วันที่ออกคำสั่ง', 15: 'ผู้ส่ง', 16: 'ถึง', 17: 'RunningNumber', 18: 'วันปฏิบัติเริ่มต้น', 19: 'วันปฏิบัติสิ้นสุด', 20: 'ปฏิทิน (ระบบใช้)', 21: 'แจ้งผู้รับผิดชอบเมื่อ', 22: 'แนบไฟล์เมื่อ', 23: 'ไม่ต้องมีไฟล์' };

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
  boot: { fn: boot_ }, request: { fn: request_ }, open: { fn: open_ }, read: { fn: read_ },
  update: { fn: update_, role: 'officer' }, nofile: { fn: nofile_, role: 'officer' },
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
function docRows_() { return rows_(sh_(SH_DOC), DW); }
function resp_(v) { return String(v || '').split(',').map(x => x.trim()).filter(x => x); }
function isMine_(r, me) { return resp_(r[D.RESP]).some(x => x === ALL || x === me.name || (me.dep && x === 'ฝ่าย' + me.dep)); }
function canOpen_(r, me) { return me.officer || r[D.TYPE] === 'คำสั่ง' || r[D.TYPE] === 'ประกาศ' || String(r[D.BY]).trim() === me.name || isMine_(r, me); }
/* อ่านแล้ว/ยังไม่อ่าน: เก็บในแท็บ ReadLog (ใคร · ฉบับไหน · เมื่อไร)
 * "ใหม่" = ถูกระบุเป็นผู้รับผิดชอบผ่านระบบใหม่แล้วยังไม่เคยเปิด หรือมีไฟล์แนบใหม่หลังเปิดครั้งล่าสุด · หนังสือเก่าก่อนหน้านี้ไม่นับ */
function reads_(me) {
  const s = ss_().getSheetByName(SH_READ), o = {};
  if (s) rows_(s, 3).forEach(r => { if (String(r[0]) === me.key) { const at = stampOf_(r[2]); if (!o[r[1]] || o[r[1]] < at) o[r[1]] = at; } });
  return o;
}
function mark_(me, ids) {
  if (!ids.length) return;
  const at = stamp_(), s = sh_(SH_READ, ['รหัสผู้อ่าน', 'ID เอกสาร', 'เมื่อ']);
  lock_(() => { const n = s.getLastRow() + 1; if (n + ids.length > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), ids.length + 200); s.getRange(n, 1, ids.length, 3).setValues(ids.map(x => [me.key, x, at])); });
}
function read_(p, me) {
  const want = (Array.isArray(p.ids) ? p.ids : []).map(String).slice(0, 300);
  mark_(me, docRows_().filter(r => want.indexOf(String(r[D.ID])) >= 0 && isMine_(r, me)).map(r => String(r[D.ID])));
  return {};
}
function isNew_(r, me, reads) { const n = stampOf_(r[D.NOTI]), at = reads[String(r[D.ID])], f = stampOf_(r[D.FAT]); return !!n && isMine_(r, me) && (!at || (!!f && at < f)); }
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
  return { id: String(r[D.ID]), no: String(r[D.NO]), t: String(r[D.TYPE]), s: String(r[D.SUBJ]), by: String(r[D.BY]), dep: String(r[D.DEP]), d: day_(r[D.DATE]), rd: day_(r[D.REQ]),
           from: String(r[D.FROM] || ''), rcv: String(r[D.TO] || ''), cmd: String(r[D.CMD] || ''), cd: day_(r[D.CDATE]), a1: day_(r[D.A1]), a2: day_(r[D.A2]), to: resp_(r[D.RESP]),
           file: !!link_(r[D.FILE]), can: canOpen_(r, me), mine: isMine_(r, me), nf: r[D.NOF] === true, un: !!reads && isNew_(r, me, reads) };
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
  return { v: 2, me: { name: me.name, dep: me.dep, role: me.role, matched: me.matched }, live: isLive_(), depts: DEPTS, today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
           types: types_().map(t => Object.assign(t, { next: fmtNo_(t.f, nextRun_(rows, t.n, y), y) })),
           people: me.officer ? teachers_().map(t => t.name) : [], docs: rows.reverse().map(r => out_(r, me, reads)) };
}
function request_(p, me) {
  const type = types_().find(t => t.n === p.t), s = txt_(p.s, 500), d = isDay_(p.d), dep = txt_(p.dep, 60);
  if (!type) throw new Error('เลือกประเภทเอกสาร');
  if (!s) throw new Error('ใส่ชื่อเรื่อง');
  if (!d) throw new Error('เลือกวันที่');
  if (DEPTS.indexOf(dep) < 0) throw new Error('เลือกฝ่าย');
  let by = me.name;
  if (me.officer && p.by && p.by !== me.name) { if (!teachers_().some(t => t.name === p.by)) throw new Error('ไม่พบชื่อผู้ขอ'); by = p.by; }
  const c = CacheService.getScriptCache(), rk = /^[\w-]{8,40}$/.test(p.rid || '') ? 'r:' + me.key + ':' + p.rid : '';
  const res = lock_(() => {
    const dup = rk && c.get(rk);                    // กดซ้ำ/เน็ตหลุดแล้วส่งใหม่ → ได้เลขเดิม ไม่ออกเลขซ้ำ
    if (dup) return { row: JSON.parse(dup), dup: true };
    const sh = sh_(SH_DOC), y = thisYear_(), run = nextRun_(docRows_(), type.n, y), no = fmtNo_(type.f, run, y);
    const row = [Utilities.getUuid(), new Date(), '-', by, dep, type.n, safe_(s), 'ออกเลขแล้ว', "'" + no, d, '', '', '', '', safe_(txt_(p.from)), safe_(txt_(p.rcv)), run, '', '', '', '', '', ''];
    const at = sh.getLastRow() + 1;
    if (at > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 20);
    sh.getRange(at, 1, 1, DW).setValues([row]);
    row[D.NO] = no; row[D.SUBJ] = s; row[D.FROM] = txt_(p.from); row[D.TO] = txt_(p.rcv); row[D.REQ] = Utilities.formatDate(row[D.REQ], TZ, 'yyyy-MM-dd');
    if (rk) c.put(rk, JSON.stringify(row), 1200);
    return { row };
  });
  const r = res.row;
  if (!res.dup) {
    act_(me, 'ออกเลข' + type.n, r[D.NO], s + (by !== me.name ? ' · ขอแทน ' + by : ''));
    if (!me.admin) mail_([OFFICER_EMAIL], '[สารบรรณ] ' + by + ' ขอเลข' + type.n + ' ' + r[D.NO], [['ผู้ขอ', by], ['ฝ่าย', dep], ['ประเภท', type.n], ['เลขที่', r[D.NO]], ['เรื่อง', s]], WEB);
  }
  return { doc: out_(r, me) };
}
function find_(id) {
  const rows = docRows_(), i = rows.findIndex(r => String(r[D.ID]) === String(id || '') && r[D.ID]);
  if (i < 0) throw new Error('ไม่พบเอกสารนี้ (อาจถูกลบไปแล้ว)');
  return { rows, i, r: rows[i], at: i + 2 };
}
// ลิงก์ไฟล์ออกจากเซิร์ฟเวอร์ทางนี้ทางเดียว: ตรวจสิทธิ์ + บันทึกว่าใครเปิด
function open_(p, me) {
  const { r } = find_(p.id), url = link_(r[D.FILE]);
  if (!url) throw new Error('ยังไม่มีไฟล์แนบ');
  if (!canOpen_(r, me)) throw new Error('ท่านไม่มีสิทธิ์เปิดไฟล์นี้');
  const n = new Date(), f = x => Utilities.formatDate(n, TZ, x);
  try { sh_(SH_VIEW).appendRow([f('dd/MM/') + (Number(f('yyyy')) + 543) + ' เวลา ' + f('HH:mm:ss') + ' น.', me.name, safe_(r[D.TYPE] + ' ' + r[D.NO] + ' ' + r[D.SUBJ]), url]); } catch (e) {}
  if (isMine_(r, me)) mark_(me, [String(r[D.ID])]);
  return { url };
}
function update_(p, me) {
  const s = txt_(p.s, 500), no = txt_(p.no, 80), d = isDay_(p.d), a1 = isDay_(p.a1), a2 = isDay_(p.a2), dep = txt_(p.dep, 60);
  if (!s || !no || !d) throw new Error('ใส่เรื่อง เลขที่ และวันที่ให้ครบ');
  if (a2 && !a1) throw new Error('ใส่วันปฏิบัติเริ่มต้นด้วย');
  if (a2 && a2 < a1) throw new Error('วันปฏิบัติสิ้นสุดอยู่ก่อนวันเริ่มต้น');
  if (!types_().some(t => t.n === p.t)) throw new Error('ประเภทเอกสารไม่ถูกต้อง');
  if (DEPTS.indexOf(dep) < 0) throw new Error('เลือกฝ่าย');
  const names = teachers_().map(t => t.name), valid = [ALL].concat(DEPTS.map(x => 'ฝ่าย' + x), names);
  const cur = find_(p.id).r, keepTo = resp_(cur[D.RESP]), to = (Array.isArray(p.to) ? p.to : []).map(x => txt_(x)).filter((x, i, a) => a.indexOf(x) === i);
  if (to.some(x => valid.indexOf(x) < 0 && keepTo.indexOf(x) < 0)) throw new Error('มีชื่อผู้รับผิดชอบที่ไม่อยู่ในรายชื่อ');
  const by = names.indexOf(p.by) >= 0 || p.by === String(cur[D.BY]) ? p.by : String(cur[D.BY]);
  const cmd = !p.cmd || names.indexOf(p.cmd) >= 0 || p.cmd === String(cur[D.CMD]) ? txt_(p.cmd) : String(cur[D.CMD]);
  let url = '';
  if (p.file) url = saveFile_(p.file);
  ensureHead_();
  const row = lock_(() => {
    const { rows, i, r, at } = find_(p.id), y = reqYear_(r);
    if (rows.some((x, j) => j !== i && String(x[D.TYPE]) === p.t && reqYear_(x) === y && ar_(x[D.NO]) === ar_(no))) throw new Error('เลขที่ ' + no + ' มีอยู่แล้วในประเภทนี้');
    const run = String(r[D.NO]) === no ? (Number(r[D.RUN]) || runOf_(no)) : runOf_(no);
    const n = r.slice();
    n[D.BY] = by; n[D.DEP] = dep; n[D.TYPE] = p.t; n[D.SUBJ] = s; n[D.NO] = no; n[D.DATE] = d; n[D.CMD] = cmd; n[D.RESP] = to.join(', '); n[D.CDATE] = isDay_(p.cd);
    n[D.FROM] = txt_(p.from); n[D.TO] = txt_(p.rcv); n[D.RUN] = run || ''; n[D.A1] = a1; n[D.A2] = a2; if (url) n[D.FILE] = url;
    const had = resp_(r[D.RESP]), now = stamp_();
    if (to.length && (url || to.some(x => had.indexOf(x) < 0))) n[D.NOTI] = now;
    if (url) { n[D.FAT] = now; n[D.NOF] = ''; } else if (typeof p.nf === 'boolean') n[D.NOF] = p.nf && !link_(r[D.FILE]) ? true : '';
    n[D.NOTI] = stampOf_(n[D.NOTI]); n[D.FAT] = stampOf_(n[D.FAT]);
    const w = n.slice(D.BY); w[D.NO - D.BY] = "'" + no; [D.SUBJ, D.FROM, D.TO].forEach(k => { w[k - D.BY] = safe_(n[k]); });
    sh_(SH_DOC).getRange(at, D.BY + 1, 1, w.length).setValues([w]);
    return n;
  });
  if (isMine_(row, me)) mark_(me, [String(row[D.ID])]);          // คนที่บันทึกเอง ถือว่าเห็นแล้ว
  const warn = [];
  const emails = to.length ? emailsOf_(to) : [];
  try { const cal = calendar_(row, emails); if (cal !== String(row[D.CAL] || '')) { row[D.CAL] = cal; lock_(() => { sh_(SH_DOC).getRange(find_(p.id).at, D.CAL + 1).setValue(cal); }); } } catch (e) { warn.push('ลงปฏิทินไม่สำเร็จ'); }
  let sent = 0;
  if (p.notify) {
    if (!emails.length) warn.push('ไม่ได้ส่งอีเมล เพราะผู้รับผิดชอบยังไม่มีอีเมลในระบบ');
    else if (mail_(emails, '[สารบรรณ] ' + s + ' (' + no + ')', [['ประเภท', p.t], ['เลขที่', no], ['เรื่อง', s], ['จาก', txt_(p.from) || '-'], ['ผู้สั่งการ', cmd || '-'], ['ผู้รับผิดชอบ', to.join(', ')], ['วันปฏิบัติ', a1 ? a1 + (a2 && a2 !== a1 ? ' ถึง ' + a2 : '') : '-']], WEB + '#mine')) sent = emails.length;
    else warn.push('ส่งอีเมลไม่สำเร็จ (อาจเกินโควตาของวันนี้)');
  }
  act_(me, 'แก้ไข' + p.t, no, s + (url ? ' · แนบไฟล์' : '') + (sent ? ' · แจ้งอีเมล ' + sent + ' คน' : ''));
  return { doc: out_(row, me), warn, sent };
}
function saveFile_(f) {
  if (MIME.indexOf(f.type) < 0) throw new Error('แนบได้เฉพาะ PDF หรือรูปภาพ');
  const b = Utilities.base64Decode(String(f.data || ''));
  if (!b.length) throw new Error('ไฟล์ว่าง');
  if (b.length > MAX_FILE) throw new Error('ไฟล์ใหญ่เกิน 15 MB');
  const file = DriveApp.getFolderById(isLive_() ? LIVE_FOLDER : prop_().getProperty('TEST_FOLDER')).createFile(Utilities.newBlob(b, f.type, txt_(f.name, 120) || 'เอกสาร'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}
function remove_(p, me) {
  const r = lock_(() => { const x = find_(p.id); sh_(SH_DOC).deleteRow(x.at); return x.r; });
  try { if (r[D.CAL] && isLive_()) { const ev = CalendarApp.getDefaultCalendar().getEventById(String(r[D.CAL])); if (ev) ev.deleteEvent(); } } catch (e) {}
  act_(me, 'ลบ' + r[D.TYPE], r[D.NO], r[D.SUBJ] + (link_(r[D.FILE]) ? ' · ไฟล์ ' + link_(r[D.FILE]) : ''));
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
  const cal = CalendarApp.getDefaultCalendar(), want = r[D.TYPE] === 'หนังสือรับ' && r[D.A1];
  let ev = null;
  if (id) { try { ev = cal.getEventById(id); } catch (e) {} }
  if (!want) { if (ev) ev.deleteEvent(); return ''; }
  const dt = (s, n) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d + (n || 0)); };
  const a = dt(r[D.A1]), b = dt(r[D.A2] || r[D.A1], 1);
  if (!ev) ev = cal.getEvents(a, dt(r[D.A1], 1)).find(x => x.isAllDayEvent() && x.getTitle() === r[D.SUBJ]) || null;    // กิจกรรมที่ระบบเดิมสร้างไว้
  const desc = 'เลขหนังสือ: ' + r[D.NO] + '\nจาก: ' + (r[D.FROM] || '-') + '\nผู้รับผิดชอบ: ' + (r[D.RESP] || '-') + '\n\n' + WEB + '#mine';
  if (!ev) return cal.createAllDayEvent(r[D.SUBJ], a, b, { description: desc, guests: emails.join(','), sendInvites: false }).getId();
  ev.setTitle(r[D.SUBJ]); ev.setAllDayDates(a, b); ev.setDescription(desc);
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
  return { teachers: teachers_(), views, acts, sheet: 'https://docs.google.com/spreadsheets/d/' + ss_().getId(), live: isLive_() };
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
function backup_(p, me) {
  const c = ss_().copy('สำรอง — ทะเบียนสารบรรณ ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm'));
  const t = c.getSheetByName(SH_TEACHER);
  if (t && t.getLastRow() > 1) t.getRange(2, 5, t.getLastRow() - 1, 1).clearContent();
  act_(me, 'สำรองข้อมูล', '', c.getName());
  return { name: c.getName(), url: c.getUrl() };
}
