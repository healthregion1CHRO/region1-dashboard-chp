/**
 * ระบบทะเบียนประเมินผลงาน เขต 1 — ฐานข้อมูลบน Google Sheets
 * หน้าเว็บ (GitHub Pages) ส่งคำขอมาที่ doPost เป็น {fn, args}
 * เก็บข้อมูลแบบเอกสาร: แผ่นงาน "docs" หนึ่งแถวต่อหนึ่งเอกสาร (path, updated, deleted, json...)
 * ข้อมูลตำแหน่งชิ้นใหญ่ (posdb/*_cNNN) แยกไว้แผ่นงาน "chunks" และไม่ส่งไปกับการซิงก์
 * ครั้งแรก: เลือกฟังก์ชัน setup แล้วกด Run (อนุญาตสิทธิ์) — รหัสผู้ดูแลอยู่ในแผ่นงาน "อ่านก่อน"
 */
const VER = '1.1.0';
const REGION = 'เขต';
const SESS_SEC = 21600;          // 6 ชม. (ต่ออายุทุกครั้งที่ใช้งาน)
const PIECE = 45000;             // ตัวอักษรต่อช่อง (ช่องละไม่เกิน 50,000)
const MAX_FAIL = 10, LOCK_SEC = 900;
const P = PropertiesService.getScriptProperties();
const CACHE = CacheService.getScriptCache();

const orgNames = () => ORGS.map(o => o[0]);
const orgKey = o => o === REGION ? 'region' : 'o' + orgNames().indexOf(o);
const isChunk = p => /^posdb\/[^/]+_c\d+$/.test(p);
const coll = p => p.slice(0, p.lastIndexOf('/'));
const leaf = p => p.slice(p.lastIndexOf('/') + 1);
function E(code) { const e = new Error(code); e.code = code; return e; }

/* ---------- HTTP ---------- */
function doGet() { return json_({ ok: true, app: 'region1-chp', ver: VER }); }
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const f = API[req.fn];
    if (!f) throw E('bad_fn');
    out = { result: f.apply(null, req.args || []) };
  } catch (x) {
    out = { error: String(x && x.message || x), code: (x && x.code) || 'error' };
  }
  return json_(out);
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- ที่เก็บข้อมูล ---------- */
function sheet_(name) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, 4).setValues([['path', 'updated', 'deleted', 'json']]);
    s.setFrozenRows(1);
  }
  return s;
}
function index_(s) { const n = s.getLastRow() - 1; return n < 1 ? [] : s.getRange(2, 1, n, 3).getValues(); }
function rows_(s, rowNums) {
  const out = {};
  if (!rowNums.length) return out;
  const lc = Math.max(4, s.getLastColumn());
  const lo = Math.min.apply(null, rowNums), hi = Math.max.apply(null, rowNums);
  const v = s.getRange(lo, 4, hi - lo + 1, lc - 3).getValues();
  rowNums.forEach(r => { out[r] = v[r - lo].filter(x => x !== '').map(x => String(x).slice(1)).join(''); });
  return out;
}
function readPaths_(paths) {           // {path: data} สำหรับเอกสารที่มีอยู่
  const out = {};
  [['docs', paths.filter(p => !isChunk(p))], ['chunks', paths.filter(isChunk)]].forEach(([name, list]) => {
    if (!list.length) return;
    const s = sheet_(name), idx = index_(s), want = {};
    idx.forEach((r, i) => { if (list.indexOf(r[0]) >= 0 && !r[2]) want[i + 2] = r[0]; });
    const js = rows_(s, Object.keys(want).map(Number));
    Object.keys(want).forEach(row => { try { out[want[row]] = JSON.parse(js[row]); } catch (e) {} });
  });
  return out;
}
function put_(ops) {                    // เรียกภายใต้ lock; ops=[{p,d|null}]
  let now = Math.max(Date.now(), Number(P.getProperty('REV') || 0) + 1);
  [['docs', ops.filter(o => !isChunk(o.p))], ['chunks', ops.filter(o => isChunk(o.p))]].forEach(([name, list]) => {
    if (!list.length) return;
    const s = sheet_(name), idx = index_(s), at = {};
    idx.forEach((r, i) => { at[r[0]] = i + 2; });
    let next = s.getLastRow() + 1;
    const lc = s.getLastColumn();
    list.forEach(o => {
      const row = at[o.p] || (at[o.p] = next++);
      const js = o.d == null ? '' : JSON.stringify(o.d), pieces = [];
      for (let i = 0; i < js.length; i += PIECE) pieces.push('~' + js.slice(i, i + PIECE));
      s.getRange(row, 1, 1, 3).setValues([[o.p, now, o.d == null ? 1 : 0]]);
      if (lc >= 4) s.getRange(row, 4, 1, lc - 3).clearContent();
      if (pieces.length) s.getRange(row, 4, 1, pieces.length).setValues([pieces]);
    });
  });
  SpreadsheetApp.flush();
  P.setProperty('REV', String(now));
  return now;
}

/* ---------- รหัสผ่านและสิทธิ์ ---------- */
function hash_(org, code) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'reg1|' + org + '|' + String(code).trim().toUpperCase(), Utilities.Charset.UTF_8);
  return b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
}
function wantHash_(org) {
  const key = orgKey(org), d = readPaths_(['access/codes', 'pw/' + key]);
  const a = d['access/codes'] && d['access/codes'].codes && d['access/codes'].codes[org];
  if (!a) return null;
  const p = d['pw/' + key];
  return p && p.base === a && p.h ? p.h : a;
}
// มีรหัสเขต 8 หลักแล้ว → ใช้ได้เฉพาะรหัสนั้น; ยังไม่มี → ใช้รหัสในแผ่นงาน "อ่านก่อน" หรือรหัสสำรอง (Secret.gs)
function adminOk_(code) {
  const c = String(code == null ? '' : code).trim(), want = wantHash_(REGION);
  if (want) return hash_(REGION, c) === want;
  const real = String(P.getProperty('ADMIN_PASSWORD') || '').trim();
  const fb = typeof ADMIN_FALLBACK === 'string' ? ADMIN_FALLBACK : '';
  return (real.length >= 8 && c === real) || (fb.length >= 8 && c === fb);
}
// รีเซ็ตรหัสผู้ดูแลครั้งเดียว: ADMIN_RESET_CODE (8 หลัก ใน Secret.gs) กลายเป็นรหัสเขต เมื่อใช้เข้าสู่ระบบครั้งแรก — ใช้ซ้ำเพื่อรีเซ็ตอีกไม่ได้
function adminReset_(code) {
  const r = typeof ADMIN_RESET_CODE === 'string' ? ADMIN_RESET_CODE : '';
  if (!/^[0-9]{8}$/.test(r) || String(code == null ? '' : code).trim() !== r || P.getProperty('RESET_USED') === r) return false;
  setRegionCode_(hash_(REGION, r));
  P.setProperty('RESET_USED', r);
  CACHE.remove('f_' + REGION);
  return true;
}
function setRegionCode_(h) {           // h = null → ลบรหัสเขต (กลับไปใช้รหัสกู้คืน)
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const cur = readPaths_(['access/codes'])['access/codes'] || {};
    const codes = Object.assign({}, cur.codes || {});
    if (h) codes[REGION] = h; else delete codes[REGION];
    put_([{ p: 'access/codes', d: Object.assign({}, cur, { codes, updatedAt: Date.now() }) }, { p: 'pw/region', d: null }]);
  } finally { lock.releaseLock(); }
}
function failCheck_(k) { if (Number(CACHE.get('f_' + k) || 0) >= MAX_FAIL) throw E('locked'); }
function failAdd_(k) { CACHE.put('f_' + k, String(Number(CACHE.get('f_' + k) || 0) + 1), LOCK_SEC); }
function newSession_(s) {
  const t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CACHE.put('t_' + t, JSON.stringify(s), SESS_SEC);
  return t;
}
function sess_(t) {
  const v = t && CACHE.get('t_' + t);
  if (!v) throw E('auth');
  CACHE.put('t_' + t, v, SESS_SEC);
  return JSON.parse(v);
}
/* ---------- ขอบเขตข้อมูลของหน่วยงาน (กฎเดียวกับ orgOf / inScope ใน index.html) ----------
 * เขต = ทุกอย่าง · สสจ. = คำขอทุกหน่วยงานในจังหวัดตนเอง · รพ. = คำขอของตนเอง
 * collection ที่ไม่อยู่ในรายการด้านล่าง หน่วยงานอ่าน/เขียนไม่ได้ */
const orgProv_ = o => (ORGS.find(x => x[0] === o) || [])[1] || '';
function orgOf_(r) {
  if (r.org) return r.org;
  const m = String(r.unit || '').match(/(?:รพร\.|รพ\.|โรงพยาบาล)\s*(\S+)/);
  if (m) {
    const h = m[1].replace(/ประชานุเคราะห์|ฯ/g, '');
    const o = ORGS.find(x => x[2] && (h === x[2] || (x[2] === 'นครพิงค์' && h.startsWith('นครพิงค์'))));
    if (o && o[1] === (r.prov || o[1])) return o[0];
  }
  return r.prov ? 'สสจ.' + r.prov : '';
}
const isProv_ = s => s.org.startsWith('สสจ.');
function inScope_(s, r) {
  if (s.adm) return true;
  if (!r) return false;
  return isProv_(s) ? (r.prov || orgProv_(orgOf_(r))) === orgProv_(s.org) : orgOf_(r) === s.org;
}
function canRead_(s, p) {              // ระดับ path; คำขอ (recs) ตรวจเนื้อหาต่อใน view_
  if (s.adm) return true;
  const c = coll(p), id = leaf(p);
  if (c === 'pwview') return id === 'org_' + s.key;
  if (c === 'pw' || c === 'logins') return id === s.key;
  if (c === 'access') return id === 'codes';
  return ['recs', 'meet', 'posdb', 'cfg', 'demo'].indexOf(c) >= 0;
}
function canWrite_(s, p) {
  if (!/^[A-Za-z0-9_\-]+\/[^/]+$/.test(p)) return false;
  if (s.adm) return true;
  const c = coll(p), id = leaf(p);
  if (c === 'pwview') return id === 'org_' + s.key;
  if (c === 'pw' || c === 'logins') return id === s.key;
  return c === 'recs';                 // ตรวจขอบเขตต่อใน guardRec_
}
function view_(s, p, d) {              // เอกสารที่ session นี้เห็นได้ หรือ null
  if (s.adm) return d;
  if (d == null || !canRead_(s, p)) return null;
  const c = coll(p);
  if (c === 'recs') {
    if (!inScope_(s, d)) return null;
    const o = Object.assign({}, d); delete o.cm; delete o.cs; return o;     // ชื่อกรรมการ: เฉพาะเขต
  }
  if (c === 'meet') { const o = Object.assign({}, d); delete o.ids; return o; }
  return mask_(s, p, d);
}
// ผลการพิจารณาและข้อมูลที่เขตเป็นผู้บันทึก: หน่วยงานแก้ไม่ได้ (คงค่าเดิมบนเซิร์ฟเวอร์)
const REGION_FIELDS = ['st', 'pr', 'prDate', 'r1', 'r2', 'due1', 'fix1', 'due2', 'fix2', 'toCom', 'cm', 'cs', 'rounds', 'hist', 'src', 'demo'];
function guardRec_(s, d, cur) {        // คืนเอกสารที่บันทึกได้ หรือ throw denied
  if (d == null || typeof d !== 'object' || Array.isArray(d)) throw E('denied');   // หน่วยงานลบคำขอไม่ได้
  if (cur && !inScope_(s, cur)) throw E('denied');
  const o = Object.assign({}, d), org = orgOf_(o);
  if (orgNames().indexOf(org) < 0) throw E('denied');
  if (isProv_(s) ? orgProv_(org) !== orgProv_(s.org) : org !== s.org) throw E('denied');
  o.org = org; o.prov = orgProv_(org);
  REGION_FIELDS.forEach(k => { if (cur && k in cur) o[k] = cur[k]; else delete o[k]; });
  if (!cur) { o.st = 'รอพิจารณา'; o.rounds = []; }
  return o;
}
function mask_(s, p, d) {               // หน่วยงานทั่วไปไม่เห็น hash ของหน่วยงานอื่น
  if (s.adm || p !== 'access/codes' || !d || !d.codes) return d;
  const codes = {};
  Object.keys(d.codes).forEach(k => { codes[k] = k === s.org ? d.codes[k] : 'set'; });
  return Object.assign({}, d, { codes });
}

/* ---------- API ---------- */
const API = {
  ping() { return { ok: true, ver: VER }; },

  login(org, code) {
    if (org !== REGION && orgNames().indexOf(org) < 0) throw E('bad_org');
    if (org !== REGION) failCheck_(org);
    if (org === REGION) {              // เขต = ผู้ดูแลระบบ
      if (adminReset_(code)) return { token: newSession_({ org: REGION, key: 'admin', adm: true }), h: 'admin', org: REGION, adm: true };
      failCheck_(org);
      if (!adminOk_(code)) { failAdd_(org); throw E('bad_code'); }
      return { token: newSession_({ org: REGION, key: 'admin', adm: true }), h: 'admin', org: REGION, adm: true };
    }
    const want = wantHash_(org);
    if (!want) throw E('no_code');
    if (hash_(org, code) !== want) { failAdd_(org); throw E('bad_code'); }
    return { token: newSession_({ org, key: orgKey(org), adm: false }), h: want, org };
  },

  setAdminCode(t, oldc, newc) {        // ผู้ดูแลตั้งรหัสเขต 8 หลักเอง — หลังตั้งแล้วใช้ได้เฉพาะรหัสนี้
    const s = sess_(t);
    if (!s.adm) throw E('denied');
    failCheck_(REGION);
    if (!adminOk_(oldc)) { failAdd_(REGION); throw E('bad_code'); }
    const n = String(newc).trim();
    if (!/^[0-9]{8}$/.test(n)) throw E('bad_new');
    const h = hash_(REGION, n);
    setRegionCode_(h);
    return { h };
  },

  adminLogin(pw) {
    failCheck_('admin');
    const real = P.getProperty('ADMIN_PASSWORD');
    if (!real || String(pw) !== real) { failAdd_('admin'); throw E('bad_code'); }
    return { token: newSession_({ org: REGION, key: 'admin', adm: true }), h: 'admin', org: REGION };
  },

  logout(t) { if (t) CACHE.remove('t_' + t); return true; },

  sync(t, since) {
    const s = sess_(t);
    since = Number(since) || 0;
    const rev = Number(P.getProperty('REV') || 0);
    if (since && since >= rev) return { rev, docs: [] };
    const sh = sheet_('docs'), idx = index_(sh), rows = [];
    idx.forEach((r, i) => { if (Number(r[1]) > since && !(since === 0 && r[2])) rows.push(i + 2); });
    const js = rows_(sh, rows.filter(r => !idx[r - 2][2]));
    const docs = [];
    rows.forEach(row => {
      const r = idx[row - 2], p = r[0];
      if (!canRead_(s, p)) return;
      let d = null;
      if (!r[2]) {
        try { d = view_(s, p, JSON.parse(js[row])); } catch (e) { return; }
        if (d == null && since === 0) return;   // นอกขอบเขต: ซิงก์ต่อเนื่องส่ง null เพื่อลบจากหน้าจอ (เช่น ย้ายต้นสังกัด)
      }
      docs.push({ p, d });
    });
    return { rev, docs, full: since === 0 };
  },

  get(t, p) {
    const s = sess_(t);
    if (!canRead_(s, p)) return { exists: false };
    const d = readPaths_([p]), v = p in d ? view_(s, p, d[p]) : null;
    return v != null ? { exists: true, d: v } : { exists: false };
  },

  list(t, c) {
    const s = sess_(t);
    const sh = sheet_('docs'), idx = index_(sh), want = [];
    idx.forEach((r, i) => { if (coll(String(r[0])) === c && !r[2] && canRead_(s, r[0])) want.push(i + 2); });
    const js = rows_(sh, want), out = [];
    want.forEach(row => { try { const p = idx[row - 2][0], d = view_(s, p, JSON.parse(js[row])); if (d != null) out.push({ p, d }); } catch (e) {} });
    return out;
  },

  write(t, ops) {
    const s = sess_(t);
    if (!Array.isArray(ops) || !ops.length) return { rev: Number(P.getProperty('REV') || 0) };
    ops.forEach(o => { if (!o || typeof o.p !== 'string' || !canWrite_(s, o.p)) throw E('denied'); });
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      let list = ops.map(o => ({ p: o.p, d: o.d == null ? null : o.d }));
      if (!s.adm) {                    // อ่านของเดิมภายใต้ lock แล้วตรวจขอบเขตทุกคำขอก่อนบันทึก
        const rp = list.filter(o => coll(o.p) === 'recs').map(o => o.p), cur = rp.length ? readPaths_(rp) : {};
        list = list.map(o => coll(o.p) === 'recs' ? { p: o.p, d: guardRec_(s, o.d, cur[o.p]) } : o);
      }
      return { rev: put_(list) };
    }
    finally { lock.releaseLock(); }
  }
};

/* ---------- ติดตั้งครั้งแรก ---------- */
function setup() {
  sheet_('docs'); sheet_('chunks');
  if (!P.getProperty('ADMIN_PASSWORD')) {
    const ab = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
    let pw = ''; for (let i = 0; i < 12; i++) pw += ab[Math.floor(Math.random() * ab.length)];
    P.setProperty('ADMIN_PASSWORD', pw);
  }
  const ss = SpreadsheetApp.getActive();
  let r = ss.getSheetByName('อ่านก่อน');
  if (!r) r = ss.insertSheet('อ่านก่อน', 0);
  r.clear();
  r.getRange(1, 1, 5, 2).setValues([
    ['ฐานข้อมูลระบบทะเบียนประเมินผลงาน เขต 1', ''],
    ['รหัสผ่านผู้ดูแลระบบ', P.getProperty('ADMIN_PASSWORD')],
    ['เปลี่ยนรหัสผู้ดูแล', 'แก้ช่องด้านบน แล้วเลือกฟังก์ชัน saveAdminPassword กด Run'],
    ['คำเตือน', 'อย่าแก้ไขแผ่นงาน docs / chunks ด้วยมือ'],
    ['เวอร์ชัน', VER]
  ]);
  r.getRange('A1').setFontWeight('bold').setFontSize(14);
  r.autoResizeColumns(1, 2);
  Logger.log('ติดตั้งเสร็จ รหัสผู้ดูแล: ' + P.getProperty('ADMIN_PASSWORD'));
}
function saveAdminPassword() {
  const v = String(SpreadsheetApp.getActive().getSheetByName('อ่านก่อน').getRange('B2').getValue()).trim();
  if (v.length < 8) throw new Error('รหัสผู้ดูแลต้องยาวอย่างน้อย 8 ตัว');
  P.setProperty('ADMIN_PASSWORD', v);
  setRegionCode_(null);                     // กู้คืน: ลบรหัสเขต 8 หลักเดิม ให้เข้าด้วยรหัสนี้แล้วตั้งรหัสใหม่
  CACHE.remove('f_' + REGION);              // ปลดล็อกการใส่รหัสผิด
  Logger.log('บันทึกรหัสผู้ดูแลใหม่แล้ว: ' + v + ' — เข้าระบบแล้วตั้งรหัส 8 หลักใหม่ที่ปุ่ม "เปลี่ยนรหัสผ่าน"');
}
