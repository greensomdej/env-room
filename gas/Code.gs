/**
 * ระบบบริหารจัดการสิ่งแวดล้อม — โรงพยาบาลสมเด็จพระบรมราชเทวี ณ ศรีราชา
 * (สำนักงานสีเขียว: แบบฟอร์ม 5.4.1 / 5.4.4(2) / 5.4.4(3))
 *
 *  1) แผนควบคุมสัตว์พาหะนำเชื้อ + ผลตรวจร่องรอย
 *  2) งานป้องกันและกำจัดสัตว์พาหะนำเชื้อ (แผนเข้ากำจัด / บันทึกการเข้าดำเนินการ / ติดตามการแก้ไข)
 *  3) แผนทำความสะอาดพื้นที่สีเขียว
 *  + หน้าสรุปแผนและผล แยก "อาคารทั่วไป" / "อาคารศรีสวรินทิรานุสรณ์ ๑๕๐ ปี"
 *
 * ฐานข้อมูล = Google Sheets (สร้างอัตโนมัติด้วย setup())
 * ปี = พ.ศ. ทั้งระบบ (ym = "2568-02")  วันที่ที่เก็บ = ISO (ค.ศ.) "2025-02-18"
 */

var APP = { TITLE: 'ระบบบริหารจัดการสิ่งแวดล้อม รพ.สมเด็จพระบรมราชเทวี ณ ศรีราชา', VERSION: '1.0.0' };

var SCOPES = { GEN: 'อาคารทั่วไป', B150: 'อาคารศรีสวรินทิรานุสรณ์ ๑๕๐ ปี' }; // อาคารหลัก — อาคาร/หน่วยงานอื่นเพิ่มจากหน้า ตั้งค่าระบบ (ดู loadAreas_)
var GREEN_GROUPS = { sweep: 'กวาดใบไม้/ขยะพื้นที่ส่วนกลาง', water: 'รดน้ำต้นไม้', weekly: 'ตัดแต่งสวน/รั้ว/กำจัดวัชพืช (รายสัปดาห์)', monthly: 'งานสวนรายเดือน' };
var PESTS = ['rat', 'roach', 'termite', 'ant'];
var ROLE_RANK = { viewer: 1, editor: 2, admin: 3 };
var TZ = 'Asia/Bangkok';

/* ---------------------------------------------------------------- schema */
var SCHEMA = {
  Config:          ['key', 'value'],
  Users:           ['code', 'name', 'role', 'pinHash', 'salt', 'active', 'note', 'perms'],
  Plans:           ['planKey', 'scope', 'label', 'startYM', 'active'],
  PestMeasures:    ['id', 'scope', 'pest', 'kind', 'text', 'freq', 'responsible', 'doc', 'seq', 'active'],
  PestUnits:       ['id', 'scope', 'group', 'floor', 'name', 'seq', 'active'],
  PestSchedule:    ['planKey', 'unitId', 'weeks'],
  PestVisits:      ['planKey', 'ym', 'plannedStart', 'plannedEnd', 'start', 'end', 'status', 'team', 'responsible', 'verifier', 'methods', 'materials', 'note', 'updatedBy', 'updatedAt'],
  PestInspections: ['planKey', 'ym', 'unitId', 'rat', 'roach', 'termite', 'ant', 'actionMethods', 'actionNote', 'actionStatus', 'closedDate', 'by', 'at'],
  GreenActivities: ['id', 'group', 'name', 'scope', 'freq', 'rule', 'seq', 'active'],
  GreenGrid:       ['ym', 'actId', 'days'],
  GreenMonth:      ['ym', 'headcount', 'insp', 'verifier', 'verifyDate', 'status', 'area'],
  GreenNotes:      ['id', 'ym', 'group', 'day', 'kind', 'text', 'by', 'at', 'area'],
  AuditLog:        ['at', 'user', 'action', 'detail'],
  AccessLog:       ['at', 'code', 'name', 'role', 'result']
};
var FIELD_TYPE = { seq: 'n', day: 'n', active: 'b', rule: 'j', headcount: 'j', insp: 'j', perms: 'j' };
var SHEET_ORDER = ['Config', 'Users', 'Plans', 'PestMeasures', 'PestUnits', 'PestSchedule', 'PestVisits', 'PestInspections', 'GreenActivities', 'GreenGrid', 'GreenMonth', 'GreenNotes', 'AuditLog', 'AccessLog'];

/* ---------------------------------------------------------------- web app entry */
function doGet(e) {
  var t = HtmlService.createTemplateFromFile('Index');
  t.title = APP.TITLE;
  var v = String((e && e.parameter && e.parameter.view) || '');
  t.initialView = /^(dash|pest|work|green|settings)$/.test(v) ? v : '';
  return t.evaluate()
    .setTitle(APP.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function include(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }

function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('ระบบสิ่งแวดล้อม').addItem('ติดตั้ง/ตรวจสอบโครงสร้างฐานข้อมูล', 'setup').addToUi();
  } catch (e) { /* standalone script — no UI */ }
}

/** เรียกจากหน้าเว็บ: ทุกการเรียกผ่านฟังก์ชันนี้เพื่อให้ได้ {ok,data|error} เสมอ */
function rpc(name, args, token) {
  USER_MEMO = null; SS_CACHE = null; TOKEN = token || '';
  try {
    var fn = API[name];
    if (!fn) throw new Error('ไม่พบบริการ: ' + name);
    loadAreas_(); // ต้องมาก่อนตรวจสิทธิ์ เพราะสิทธิ์อ้างอิงรายการอาคาร
    if (!PUBLIC_API[name]) currentUser_(); // ตรวจสิทธิ์เข้าใช้ทุกครั้ง (หมดอายุ/ถูกปิด = ออกจากระบบ)
    var data = fn.apply(null, args || []);
    return { ok: true, data: data === undefined ? null : data };
  } catch (e) {
    return { ok: false, error: String((e && e.message) || e) };
  }
}

/* ---------------------------------------------------------------- setup */
/** ฟังก์ชันที่ชื่อไม่ลงท้าย _ ถูกเรียกจากเบราว์เซอร์ได้ (google.script.run) จึงต้องตรวจว่าผู้เรียกคือเจ้าของสคริปต์ */
function assertOwner_() {
  var active = Session.getActiveUser().getEmail(), owner = Session.getEffectiveUser().getEmail();
  if (!active || active !== owner) throw new Error('ฟังก์ชันนี้รันได้เฉพาะเจ้าของสคริปต์จากตัวแก้ไข Apps Script');
}

function setup() {
  assertOwner_();
  var props = PropertiesService.getScriptProperties();
  var ss = null, id = props.getProperty('SS_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e2) { ss = null; } }
  if (!ss) ss = SpreadsheetApp.create('ฐานข้อมูล - ' + APP.TITLE);
  props.setProperty('SS_ID', ss.getId());
  SS_CACHE = ss;
  SHEET_ORDER.forEach(function (name) { ensureSheet_(ss, name); });
  var s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1');
  if (s1 && ss.getSheets().length > 1) { try { ss.deleteSheet(s1); } catch (e3) {} }

  var cfg = readConfig_();
  if (!cfg.seeded && typeof seedAll_ === 'function') { seedAll_(); setConfig_('seeded', new Date().toISOString()); } // Seed.gs ไม่บังคับ: ไม่มีไฟล์นี้ = เริ่มจากฐานข้อมูลว่าง
  secret_(); // สร้างกุญแจลงชื่อ token ครั้งแรก
  var msg = 'ติดตั้งเรียบร้อย — ฐานข้อมูล: ' + ss.getUrl();
  var users = readT_('Users');
  if (!users.some(function (u) { return u.active && u.role === 'admin'; })) {
    var pin = randomPin_();
    var salt = Utilities.getUuid();
    appendT_('Users', [{ code: FIRST_ADMIN_CODE, name: 'ผู้ดูแลระบบ', role: 'admin', pinHash: pinHash_(pin, salt), salt: salt, active: true, note: 'สร้างโดย setup() — ควรเปลี่ยน PIN' }]);
    msg += '\nรหัสผู้ดูแลเริ่มต้น: ' + FIRST_ADMIN_CODE + '  PIN: ' + pin + '  (เข้าระบบแล้วไปที่ ตั้งค่า > ผู้ใช้ เพื่อเปลี่ยน)';
  }
  Logger.log(msg);
  return msg;
}

/** ลืม PIN ผู้ดูแล: รันฟังก์ชันนี้จากตัวแก้ไข Apps Script (เฉพาะเจ้าของสคริปต์ทำได้) แล้วดู PIN ใหม่ใน Execution log */
function resetAdminPin() {
  assertOwner_();
  return withLock_(function () {
    var rows = readT_('Users'), pin = randomPin_(), salt = Utilities.getUuid(), hit = null;
    rows.forEach(function (r) { if (!hit && r.role === 'admin') hit = r; });
    if (!hit) { hit = { code: FIRST_ADMIN_CODE, name: 'ผู้ดูแลระบบ', role: 'admin', active: true }; rows.push(hit); }
    hit.salt = salt; hit.pinHash = pinHash_(pin, salt); hit.active = true;
    writeT_('Users', rows);
    try { CacheService.getScriptCache().remove('fail_' + hit.code); } catch (e) {}
    var msg = 'รหัสผู้ดูแล: ' + hit.code + '  PIN ใหม่: ' + pin; Logger.log(msg); return msg;
  });
}

function ensureSheet_(ss, name) {
  var sh = ss.getSheetByName(name);
  var cols = SCHEMA[name];
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    try {
      sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@');
      sh.getRange(1, 1, 1, cols.length).setFontWeight('bold').setBackground('#d9ead3');
      sh.setFrozenRows(1);
    } catch (e) {}
  } else { // เติมหัวคอลัมน์ที่เพิ่มในเวอร์ชันใหม่
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
  }
  return sh;
}

/* ---------------------------------------------------------------- storage helpers */
var SS_CACHE = null;
function getSS_() {
  if (SS_CACHE) return SS_CACHE;
  var id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  var ss = null;
  if (id) ss = SpreadsheetApp.openById(id);
  else { try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {} }
  if (!ss) throw new Error('ยังไม่ได้ติดตั้งระบบ — เปิดตัวแก้ไข Apps Script แล้วรันฟังก์ชัน setup() หนึ่งครั้ง');
  SS_CACHE = ss;
  return ss;
}
function sheet_(name) {
  var sh = getSS_().getSheetByName(name);
  if (!sh) throw new Error('ไม่พบชีต ' + name + ' — กรุณารัน setup()');
  return sh;
}
function ser_(k, v) {
  var t = FIELD_TYPE[k];
  if (v === undefined || v === null) return t === 'j' ? '' : '';
  if (t === 'j') return JSON.stringify(v);
  if (t === 'b') return v === false || v === '0' || v === 0 || v === 'false' ? '0' : '1';
  return String(v);
}
function de_(k, v) {
  var t = FIELD_TYPE[k];
  if (t === 'n') { var n = Number(v); return v === '' || isNaN(n) ? 0 : n; }
  if (t === 'b') return !(v === '0' || v === 0 || v === false || v === 'false');
  if (t === 'j') { if (v === '' || v === null || v === undefined) return null; try { return JSON.parse(v); } catch (e) { return null; } }
  return v === null || v === undefined ? '' : String(v);
}
function toRow_(name, o) { return SCHEMA[name].map(function (k) { return ser_(k, o[k]); }); }
function fromRow_(name, r) { var o = {}; SCHEMA[name].forEach(function (k, i) { o[k] = de_(k, r[i]); }); return o; }
function ensureRows_(sh, upto) { var m = sh.getMaxRows(); if (m < upto) sh.insertRowsAfter(m, upto - m); }

function readT_(name) {
  var sh = sheet_(name), last = sh.getLastRow(), cols = SCHEMA[name].length;
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, cols).getValues().map(function (r) { return fromRow_(name, r); });
}
function writeT_(name, objs) {
  var sh = sheet_(name), cols = SCHEMA[name].length, last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, cols).clearContent();
  if (!objs.length) return;
  ensureRows_(sh, objs.length + 1);
  var rng = sh.getRange(2, 1, objs.length, cols);
  rng.setNumberFormat('@');
  rng.setValues(objs.map(function (o) { return toRow_(name, o); }));
}
function appendT_(name, objs) {
  if (!objs.length) return;
  var sh = sheet_(name), cols = SCHEMA[name].length, start = Math.max(sh.getLastRow(), 1) + 1;
  ensureRows_(sh, start + objs.length - 1);
  var rng = sh.getRange(start, 1, objs.length, cols);
  rng.setNumberFormat('@');
  rng.setValues(objs.map(function (o) { return toRow_(name, o); }));
}
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { try { lock.releaseLock(); } catch (e) {} }
}

/* ---------------------------------------------------------------- config / users / audit */
function readConfig_() {
  var o = {};
  readT_('Config').forEach(function (r) { o[r.key] = r.value; });
  return o;
}
function setConfig_(key, value) {
  var rows = readT_('Config'), hit = false;
  rows.forEach(function (r) { if (r.key === key) { r.value = value; hit = true; } });
  if (!hit) rows.push({ key: key, value: value });
  writeT_('Config', rows);
}
function cfgJson_(cfg, key, dflt) { try { return cfg[key] ? JSON.parse(cfg[key]) : dflt; } catch (e) { return dflt; } }
function lc_(s) { return String(s || '').toLowerCase().trim(); }

/* ---------------------------------------------------------------- อาคาร/หน่วยงานที่เพิ่มเอง (เก็บในแท็บ Config คีย์ areas) */
var BASE_SCOPE_IDS = ['GEN', 'B150'];
function storedAreas_() { return cfgJson_(readConfig_(), 'areas', []); }
function loadAreas_() {
  Object.keys(SCOPES).forEach(function (k) { if (BASE_SCOPE_IDS.indexOf(k) < 0) delete SCOPES[k]; });
  storedAreas_().forEach(function (a) { if (a.active !== false) SCOPES[a.id] = a.name; });
}

/* ---------------------------------------------------------------- auth: รหัสเจ้าหน้าที่ 7 หลัก + PIN */
var FIRST_ADMIN_CODE = '9999999';
var PIN_RE = /^\d{4,8}$/, CODE_RE = /^\d{7}$/;
var MAX_FAIL = 5, LOCK_MIN = 15;
var PUBLIC_API = { login: 1, publicInfo: 1 };
var USER_MEMO = null, TOKEN = '';
function secret_() {
  var p = PropertiesService.getScriptProperties(), k = p.getProperty('TOKEN_SECRET');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('TOKEN_SECRET', k); }
  return k;
}
function hex_(bytes) { return bytes.map(function (b) { var h = (b & 255).toString(16); return h.length < 2 ? '0' + h : h; }).join(''); }
function pinHash_(pin, salt) {
  var h = salt + '|' + pin;
  for (var i = 0; i < 200; i++) h = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + '|' + salt, Utilities.Charset.UTF_8));
  return h;
}
function randomPin_() { var s = ''; for (var i = 0; i < 6; i++) s += Math.floor(Math.random() * 10); return s; }
function sign_(payload) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, secret_())).replace(/=+$/, ''); }
function makeToken_(user, hours) {
  var exp = Date.now() + hours * 3600 * 1000;
  var payload = [user.code, exp, String(user.pinHash || '-').slice(0, 12)].join('|');
  return Utilities.base64EncodeWebSafe(payload).replace(/=+$/, '') + '.' + sign_(payload);
}
function readToken_(tok) {
  var p = String(tok || '').split('.'); if (p.length !== 2) return null;
  var payload, b = p[0]; while (b.length % 4) b += '=';
  try { payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString(); } catch (e) { return null; }
  if (sign_(payload) !== p[1]) return null;
  var f = payload.split('|'); if (+f[1] < Date.now()) return null;
  return { code: f[0], exp: +f[1], fp: f[2] };
}
function findUser_(code) { var r = readT_('Users').filter(function (u) { return u.code === code; }); return r[0] || null; }
/* สิทธิ์บันทึกรายระบบ/รายอาคาร: ผู้บันทึกข้อมูลเลือกได้ว่าบันทึกระบบไหน อาคารไหน */
var SYSTEMS = { pest: '① แผนควบคุมสัตว์พาหะ & ผลตรวจร่องรอย', work: '② งานป้องกันและกำจัดสัตว์พาหะ', green: '③ พื้นที่สีเขียว' };
function normPerms_(role, p) {
  if (role === 'admin') return { sys: Object.keys(SYSTEMS), scopes: Object.keys(SCOPES) };
  if (role !== 'editor') return { sys: [], scopes: [] };
  p = p || {};
  var sys = Array.isArray(p.sys) ? p.sys.filter(function (x) { return SYSTEMS[x]; }) : Object.keys(SYSTEMS);
  var sc = Array.isArray(p.scopes) ? p.scopes.filter(function (x) { return SCOPES[x]; }) : Object.keys(SCOPES);
  return { sys: sys, scopes: sc };
}
function userView_(u) { return { code: u.code, name: u.name, role: u.role, email: u.code + ' ' + u.name, hasPin: !!u.pinHash, perms: normPerms_(u.role, u.perms) }; }
function canEdit_(u, sys, scope) {
  if (u.role === 'admin') return true;
  if (u.role !== 'editor') return false;
  var p = u.perms || normPerms_(u.role, null);
  if (p.sys.indexOf(sys) < 0) return false;
  if (!scope) return p.scopes.length > 0;
  if (scope === 'ALL') return Object.keys(SCOPES).every(function (k) { return p.scopes.indexOf(k) >= 0; });
  return p.scopes.indexOf(scope) >= 0;
}
function assertEdit_(u, sys, scope) {
  if (!canEdit_(u, sys, scope)) throw new Error('ไม่มีสิทธิ์บันทึก ' + SYSTEMS[sys] + (scope && SCOPES[scope] ? ' · ' + SCOPES[scope] : '') + ' — ติดต่อผู้ดูแลระบบเพื่อขอสิทธิ์');
  return u;
}
function requireEdit_(sys, scope) { return assertEdit_(requireRole_('editor'), sys, scope); }
function currentUser_() {
  if (USER_MEMO) return USER_MEMO;
  var t = readToken_(TOKEN);
  if (!t) throw new Error('AUTH: กรุณาเข้าสู่ระบบด้วยรหัสเจ้าหน้าที่');
  var u = findUser_(t.code);
  if (u) {
    if (!u.active) throw new Error('AUTH: รหัสนี้ถูกปิดการใช้งาน');
    if (String(u.pinHash || '-').slice(0, 12) !== t.fp) throw new Error('AUTH: PIN ถูกเปลี่ยน กรุณาเข้าสู่ระบบใหม่');
    USER_MEMO = userView_(u);
  } else {
    if (readConfig_().openView === '0') throw new Error('AUTH: รหัสนี้ไม่มีสิทธิ์เข้าใช้');
    USER_MEMO = { code: t.code, name: 'เจ้าหน้าที่ ' + t.code, role: 'viewer', email: t.code, hasPin: false, perms: normPerms_('viewer') };
  }
  return USER_MEMO;
}
function accessLog_(code, name, role, result) { try { appendT_('AccessLog', [{ at: nowIso_(), code: code, name: name || '', role: role || '', result: result }]); } catch (e) {} }

function requireRole_(min) {
  var u = currentUser_();
  if ((ROLE_RANK[u.role] || 0) < ROLE_RANK[min]) throw new Error('ไม่มีสิทธิ์ดำเนินการ (ต้องเป็น ' + (min === 'admin' ? 'ผู้ดูแลระบบ' : 'ผู้บันทึกข้อมูล') + ')');
  return u;
}
function audit_(user, action, detail) {
  try { appendT_('AuditLog', [{ at: nowIso_(), user: user.code + ' ' + user.name, action: action, detail: String(detail || '').slice(0, 500) }]); } catch (e) {}
}
function nowIso_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }

/* ---------------------------------------------------------------- date helpers (พ.ศ.) */
function pad2_(n) { return (n < 10 ? '0' : '') + n; }
function ymParse_(ym) { var p = String(ym).split('-'); return { y: +p[0], m: +p[1] }; }
function ymAdd_(ym, n) { var o = ymParse_(ym), t = o.y * 12 + (o.m - 1) + n; return Math.floor(t / 12) + '-' + pad2_(t % 12 + 1); }
function ymIndex_(ym) { var o = ymParse_(ym); return o.y * 12 + (o.m - 1); }
function daysInMonth_(ym) { var o = ymParse_(ym); return new Date(o.y - 543, o.m, 0).getDate(); }
function weekdayOf_(ym, d) { var o = ymParse_(ym); return new Date(o.y - 543, o.m - 1, d).getDay(); }
function todayInfo_() {
  var s = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd').split('-');
  return { iso: s.join('-'), ym: (+s[0] + 543) + '-' + s[1], day: +s[2] };
}
function planMonths_(plan) { var a = []; for (var i = 0; i < 12; i++) a.push(ymAdd_(plan.startYM, i)); return a; }
function planCovers_(plan, ym) { var d = ymIndex_(ym) - ymIndex_(plan.startYM); return d >= 0 && d < 12; }
function planFor_(plans, scope, ym) {
  for (var i = 0; i < plans.length; i++) if (plans[i].active && plans[i].scope === scope && planCovers_(plans[i], ym)) return plans[i];
  return null;
}
function newId_(prefix) { return prefix + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100); }

/* ---------------------------------------------------------------- API */
var API = {};

API.bootstrap = function () {
  var cfg = readConfig_();
  var user = currentUser_();
  var t = todayInfo_();
  var plans = readT_('Plans').filter(function (p) { return p.active && SCOPES[p.scope]; });
  var latest = latestDataYM_();
  return {
    areas: storedAreas_().filter(function (a) { return a.active !== false; }),
    app: APP, user: user, today: t, latestYM: latest, scopes: SCOPES, greenGroups: GREEN_GROUPS,
    config: {
      orgName: cfg.orgName || 'โรงพยาบาลสมเด็จพระบรมราชเทวี ณ ศรีราชา',
      divisionGEN: cfg.divisionGEN || '', divisionB150: cfg.divisionB150 || '',
      staff: cfgJson_(cfg, 'staff', []), signers: cfgJson_(cfg, 'signers', {}),
      methods: cfgJson_(cfg, 'methods', []), greenVerifier: cfg.greenVerifier || ''
    },
    plans: plans, systems: SYSTEMS,
    adminTodo: user.role === 'admin' ? adminTodo_() : null
  };
};
function adminTodo_() {
  var us = readT_('Users').filter(function (u) { return u.active; });
  return {
    defaultAdmin: us.some(function (u) { return u.code === FIRST_ADMIN_CODE && u.role === 'admin'; }),
    admins: us.filter(function (u) { return u.role === 'admin'; }).length,
    editors: us.filter(function (u) { return u.role === 'editor'; }).length,
    openView: readConfig_().openView !== '0'
  };
}
function latestDataYM_() {
  var latest = '';
  readT_('PestInspections').forEach(function (r) { if (r.ym > latest) latest = r.ym; });
  readT_('GreenGrid').forEach(function (r) { if (r.ym > latest && /[dx]/.test(r.days)) latest = r.ym; });
  readT_('PestVisits').forEach(function (r) { if (r.status === 'done' && r.ym > latest) latest = r.ym; });
  return latest;
}

/* ---- settings / users ---- */
API.getSettings = function () {
  requireRole_('admin');
  var cfg = readConfig_();
  return { users: usersList_(), areas: storedAreas_(), config: {
    orgName: cfg.orgName || '', divisionGEN: cfg.divisionGEN || '', divisionB150: cfg.divisionB150 || '',
    staff: cfgJson_(cfg, 'staff', []), signers: cfgJson_(cfg, 'signers', {}), methods: cfgJson_(cfg, 'methods', []),
    greenVerifier: cfg.greenVerifier || '', openView: cfg.openView !== '0', sessionHours: +(cfg.sessionHours || 12)
  } };
};
API.saveSettings = function (patch) {
  var u = requireRole_('admin');
  return withLock_(function () {
    ['orgName', 'divisionGEN', 'divisionB150', 'greenVerifier'].forEach(function (k) { if (patch[k] !== undefined) setConfig_(k, String(patch[k])); });
    if (patch.openView !== undefined) setConfig_('openView', patch.openView ? '1' : '0');
    if (patch.sessionHours !== undefined) setConfig_('sessionHours', String(Math.max(1, Math.min(72, +patch.sessionHours || 12))));
    ['staff', 'signers', 'methods'].forEach(function (k) { if (patch[k] !== undefined) setConfig_(k, JSON.stringify(patch[k])); });
    audit_(u, 'saveSettings', Object.keys(patch).join(','));
    return true;
  });
};
/** เพิ่ม/แก้ไข/ซ่อน อาคารหรือหน่วยงาน (ไม่ลบจริง เพื่อไม่ให้ข้อมูลเดิมกำพร้า) */
API.saveArea = function (area) {
  var u = requireRole_('admin');
  return withLock_(function () {
    var clean = function (v) { return String(v || '').replace(/[<>&"']/g, '').trim().slice(0, 120); };
    var rows = storedAreas_(), cur = null;
    rows.forEach(function (r) { if (r.id === area.id) cur = r; });
    if (area.id && !cur) throw new Error('ไม่พบอาคาร/หน่วยงานนี้');
    var name = clean(area.name);
    if (!name) throw new Error('กรุณาระบุชื่ออาคาร/หน่วยงาน');
    var taken = BASE_SCOPE_IDS.some(function (k) { return SCOPES[k] === name; }) || rows.some(function (r) { return r !== cur && r.name === name; });
    if (taken) throw new Error('มีชื่อนี้อยู่แล้ว');
    if (!cur) {
      var max = rows.reduce(function (m, r) { return Math.max(m, parseInt(String(r.id).slice(1), 10) || 0); }, 0);
      cur = { id: 'A' + (max + 1) }; rows.push(cur);
    }
    cur.name = name; cur.short = clean(area.short) || name; cur.division = clean(area.division);
    cur.greenVerifier = clean(area.greenVerifier);
    cur.staff = String(area.staff || '').split(',').map(clean).filter(String).slice(0, 50);
    cur.active = area.active !== false;
    setConfig_('areas', JSON.stringify(rows));
    loadAreas_();
    audit_(u, 'saveArea', cur.id + ' ' + cur.name + (cur.active ? '' : ' (ซ่อน)'));
    return rows;
  });
};
API.saveUser = function (usr) {
  var u = requireRole_('admin');
  return withLock_(function () {
    var code = String(usr.code || '').trim();
    if (!CODE_RE.test(code)) throw new Error('รหัสเจ้าหน้าที่ต้องเป็นตัวเลข 7 หลัก');
    if (!ROLE_RANK[usr.role]) throw new Error('สิทธิ์ไม่ถูกต้อง');
    if (usr.pin && !PIN_RE.test(String(usr.pin))) throw new Error('PIN ต้องเป็นตัวเลข 4–8 หลัก');
    var rows = readT_('Users'), cur = null;
    rows.forEach(function (r) { if (r.code === code) cur = r; });
    if (!cur) { cur = { code: code, pinHash: '', salt: '' }; rows.push(cur); }
    cur.name = String(usr.name || cur.name || '').trim(); cur.role = usr.role; cur.active = usr.active !== false; cur.note = usr.note !== undefined ? String(usr.note) : (cur.note || '');
    if (usr.perms !== undefined) cur.perms = normPerms_('editor', usr.perms);
    if (cur.role === 'editor' && !cur.perms) cur.perms = normPerms_('editor', null);
    if (cur.role === 'editor' && (!normPerms_('editor', cur.perms).sys.length || !normPerms_('editor', cur.perms).scopes.length)) throw new Error('ผู้บันทึกข้อมูลต้องมีอย่างน้อย 1 ระบบและ 1 อาคาร');
    if (usr.pin) { cur.salt = Utilities.getUuid(); cur.pinHash = pinHash_(String(usr.pin), cur.salt); }
    if (usr.clearPin) { cur.salt = ''; cur.pinHash = ''; }
    if (cur.role !== 'viewer' && !cur.pinHash) throw new Error('ผู้บันทึกข้อมูลและผู้ดูแลระบบต้องตั้ง PIN');
    if (!rows.some(function (r) { return r.active && r.role === 'admin'; })) throw new Error('ต้องมีผู้ดูแลระบบที่ใช้งานได้อย่างน้อย 1 คน');
    writeT_('Users', rows);
    try { CacheService.getScriptCache().remove('fail_' + code); } catch (e) {}
    audit_(u, 'saveUser', code + ':' + cur.role + (usr.pin ? ' (ตั้ง PIN ใหม่)' : ''));
    return usersList_();
  });
};
function usersList_() { return readT_('Users').map(function (r) { return { code: r.code, name: r.name, role: r.role, active: r.active, note: r.note, hasPin: !!r.pinHash, perms: normPerms_(r.role, r.perms) }; }); }
API.deleteUser = function (code) {
  var u = requireRole_('admin');
  return withLock_(function () {
    if (code === u.code) throw new Error('ลบรหัสของตัวเองไม่ได้');
    var rows = readT_('Users').filter(function (r) { return r.code !== code; });
    if (!rows.some(function (r) { return r.active && r.role === 'admin'; })) throw new Error('ต้องมีผู้ดูแลระบบอย่างน้อย 1 คน');
    writeT_('Users', rows); audit_(u, 'deleteUser', code); return usersList_();
  });
};
API.getAccessLog = function (limit) {
  requireRole_('admin');
  var rows = readT_('AccessLog'); return rows.slice(Math.max(0, rows.length - (limit || 200))).reverse();
};

/* ---- เข้าสู่ระบบ ---- */
API.publicInfo = function () {
  var cfg = readConfig_();
  return { app: APP, orgName: cfg.orgName || 'โรงพยาบาลสมเด็จพระบรมราชเทวี ณ ศรีราชา', openView: cfg.openView !== '0', sessionHours: +(cfg.sessionHours || 12) };
};
API.login = function (code, pin) {
  code = String(code || '').trim(); pin = String(pin || '').trim();
  if (!CODE_RE.test(code)) throw new Error('กรุณากรอกรหัสเจ้าหน้าที่เป็นตัวเลข 7 หลัก');
  var cache = CacheService.getScriptCache(), fk = 'fail_' + code, fails = +(cache.get(fk) || 0);
  if (fails >= MAX_FAIL) { accessLog_(code, '', '', 'locked'); throw new Error('กรอก PIN ผิดเกิน ' + MAX_FAIL + ' ครั้ง กรุณารอ ' + LOCK_MIN + ' นาทีแล้วลองใหม่'); }
  var cfg = readConfig_(), hours = Math.max(1, Math.min(72, +(cfg.sessionHours || 12)));
  var u = findUser_(code);
  function fail(msg) { cache.put(fk, String(fails + 1), LOCK_MIN * 60); accessLog_(code, u ? u.name : '', u ? u.role : '', 'fail'); throw new Error(msg); }
  if (u) {
    if (!u.active) { accessLog_(code, u.name, u.role, 'inactive'); throw new Error('รหัสนี้ถูกปิดการใช้งาน กรุณาติดต่อผู้ดูแลระบบ'); }
    if (u.pinHash) {
      if (!pin) return { needPin: true, name: u.name };
      if (pinHash_(pin, u.salt) !== u.pinHash) fail('PIN ไม่ถูกต้อง (เหลืออีก ' + (MAX_FAIL - fails - 1) + ' ครั้ง)');
    } else if (u.role !== 'viewer') { throw new Error('ยังไม่ได้ตั้ง PIN ให้รหัสนี้ กรุณาติดต่อผู้ดูแลระบบ'); }
  } else {
    if (cfg.openView === '0') { accessLog_(code, '', '', 'denied'); throw new Error('รหัสนี้ยังไม่ได้ลงทะเบียน กรุณาติดต่อผู้ดูแลระบบ'); }
    u = { code: code, name: 'เจ้าหน้าที่ ' + code, role: 'viewer', pinHash: '' };
  }
  cache.remove(fk);
  accessLog_(code, u.name, u.role, 'ok');
  return { token: makeToken_(u, hours), user: userView_(u), hours: hours };
};
API.changeMyPin = function (oldPin, newPin) {
  var me = currentUser_();
  return withLock_(function () {
    var rows = readT_('Users'), u = null; rows.forEach(function (r) { if (r.code === me.code) u = r; });
    if (!u) throw new Error('รหัสนี้ไม่ได้ลงทะเบียน ตั้ง PIN ไม่ได้');
    if (u.pinHash && pinHash_(String(oldPin || ''), u.salt) !== u.pinHash) throw new Error('PIN เดิมไม่ถูกต้อง');
    if (!PIN_RE.test(String(newPin || ''))) throw new Error('PIN ใหม่ต้องเป็นตัวเลข 4–8 หลัก');
    u.salt = Utilities.getUuid(); u.pinHash = pinHash_(String(newPin), u.salt);
    writeT_('Users', rows); audit_(me, 'changeMyPin', me.code);
    return { token: makeToken_(u, Math.max(1, Math.min(72, +(readConfig_().sessionHours || 12)))) };
  });
};
API.getAudit = function (limit) {
  requireRole_('admin');
  var rows = readT_('AuditLog'); return rows.slice(Math.max(0, rows.length - (limit || 100))).reverse();
};

/* ---- plans ---- */
API.createPlan = function (scope, startYM, label, copyFromKey) {
  var u = requireRole_('admin');
  return withLock_(function () {
    if (!SCOPES[scope]) throw new Error('ขอบเขตอาคารไม่ถูกต้อง');
    if (!/^\d{4}-\d{2}$/.test(startYM)) throw new Error('เดือนเริ่มต้นไม่ถูกต้อง');
    var key = scope + '-' + startYM;
    var plans = readT_('Plans');
    if (plans.some(function (p) { return p.planKey === key; })) throw new Error('มีแผนนี้อยู่แล้ว');
    var np = { planKey: key, scope: scope, label: label || (SCOPES[scope] + ' แผน ' + startYM), startYM: startYM, active: true };
    appendT_('Plans', [np]);
    var sched = readT_('PestSchedule');
    var src = copyFromKey ? plans.filter(function (p) { return p.planKey === copyFromKey; })[0] : null;
    var rows = [];
    if (src) {
      sched.filter(function (r) { return r.planKey === src.planKey; }).forEach(function (r) { rows.push({ planKey: key, unitId: r.unitId, weeks: r.weeks }); });
      var vis = readT_('PestVisits').filter(function (v) { return v.planKey === src.planKey; });
      var nv = vis.map(function (v) {
        var off = ymIndex_(v.ym) - ymIndex_(src.startYM);
        return { planKey: key, ym: ymAdd_(startYM, off), status: 'planned', team: v.team, responsible: v.responsible, verifier: v.verifier, methods: v.methods };
      });
      appendT_('PestVisits', nv);
    }
    appendT_('PestSchedule', rows);
    audit_(u, 'createPlan', key);
    return np;
  });
};

/* ---- pest measures (5.4(2)) ---- */
API.getMeasures = function () {
  return readT_('PestMeasures').filter(function (m) { return m.active; }).sort(function (a, b) { return a.seq - b.seq; });
};
API.saveMeasure = function (m) {
  var u = requireRole_('editor');
  return withLock_(function () {
    if (!m.pest || !m.text) throw new Error('กรุณาระบุชนิดสัตว์พาหะและวิธีการ');
    var rows = readT_('PestMeasures'), hit = false;
    rows.forEach(function (r) { if (m.id && r.id === m.id) assertEdit_(u, 'pest', r.scope); });
    assertEdit_(u, 'pest', m.scope);
    if (!m.id) { m.id = newId_('M'); m.seq = rows.reduce(function (a, r) { return Math.max(a, r.seq); }, 0) + 1; }
    m.active = true;
    rows.forEach(function (r, i) { if (r.id === m.id) { rows[i] = Object.assign({}, r, m); hit = true; } });
    if (!hit) rows.push(m);
    writeT_('PestMeasures', rows); audit_(u, 'saveMeasure', m.pest + '/' + m.kind);
    return API.getMeasures();
  });
};
API.deleteMeasure = function (id) {
  var u = requireRole_('editor');
  return withLock_(function () {
    var rows = readT_('PestMeasures'); rows.forEach(function (r) { if (r.id === id) { assertEdit_(u, 'pest', r.scope); r.active = false; } });
    writeT_('PestMeasures', rows); audit_(u, 'deleteMeasure', id); return API.getMeasures();
  });
};

/* ---- pest units ---- */
API.getUnits = function (scope) {
  return readT_('PestUnits').filter(function (x) { return x.active && (!scope || x.scope === scope); }).sort(function (a, b) { return a.seq - b.seq; });
};
API.saveUnit = function (unit) {
  var u = requireRole_('editor');
  return withLock_(function () {
    if (!unit.name || !SCOPES[unit.scope]) throw new Error('กรุณาระบุชื่อพื้นที่และอาคาร');
    assertEdit_(u, 'pest', unit.scope);
    var rows = readT_('PestUnits'), hit = false;
    if (!unit.id) {
      var prefix = unit.scope === 'GEN' ? 'G' : unit.scope === 'B150' ? 'B' : unit.scope + '-'; // รหัสพื้นที่ต้องไม่ซ้ำข้ามอาคาร
      var maxN = rows.filter(function (r) { return r.scope === unit.scope; }).reduce(function (a, r) { return Math.max(a, parseInt(String(r.id).slice(prefix.length), 10) || 0); }, 0);
      unit.id = prefix + ('000' + (maxN + 1)).slice(-3);
      unit.seq = rows.filter(function (r) { return r.scope === unit.scope; }).reduce(function (a, r) { return Math.max(a, r.seq); }, 0) + 1;
    }
    unit.active = true;
    rows.forEach(function (r, i) { if (r.id === unit.id) { rows[i] = Object.assign({}, r, unit); hit = true; } });
    if (!hit) rows.push(unit);
    writeT_('PestUnits', rows); audit_(u, 'saveUnit', unit.id + ' ' + unit.name);
    return API.getUnits(unit.scope);
  });
};
API.deleteUnit = function (id) {
  var u = requireRole_('editor');
  return withLock_(function () {
    var rows = readT_('PestUnits'), scope = '';
    rows.forEach(function (r) { if (r.id === id) { assertEdit_(u, 'pest', r.scope); r.active = false; scope = r.scope; } });
    writeT_('PestUnits', rows); audit_(u, 'deleteUnit', id); return API.getUnits(scope);
  });
};

/* ---- annual eradication plan + visits (module 2) ---- */
function getPlan_(key) {
  var p = readT_('Plans').filter(function (x) { return x.planKey === key; })[0];
  if (!p) throw new Error('ไม่พบแผน ' + key);
  return p;
}
API.getSchedule = function (planKey) {
  var plan = getPlan_(planKey);
  var units = API.getUnits(plan.scope);
  var sched = {};
  readT_('PestSchedule').forEach(function (r) { if (r.planKey === planKey) sched[r.unitId] = r.weeks; });
  var visits = readT_('PestVisits').filter(function (v) { return v.planKey === planKey; });
  return { plan: plan, months: planMonths_(plan), units: units, sched: sched, visits: visits };
};
function normWeeks_(w) { w = String(w || ''); while (w.length < 48) w += '0'; return w.slice(0, 48); }
API.setScheduleCells = function (planKey, cells) {
  var u = requireRole_('editor');
  return withLock_(function () {
    assertEdit_(u, 'work', getPlan_(planKey).scope);
    var all = readT_('PestSchedule'), idx = {};
    all.forEach(function (r, i) { if (r.planKey === planKey) idx[r.unitId] = i; });
    cells.forEach(function (c) {
      if (!(c.idx >= 0 && c.idx < 48)) return;
      if (idx[c.unitId] === undefined) { all.push({ planKey: planKey, unitId: c.unitId, weeks: normWeeks_('') }); idx[c.unitId] = all.length - 1; }
      var r = all[idx[c.unitId]], w = normWeeks_(r.weeks).split('');
      w[c.idx] = c.v ? '1' : '0'; r.weeks = w.join('');
    });
    writeT_('PestSchedule', all);
    audit_(u, 'setScheduleCells', planKey + ' x' + cells.length);
    return true;
  });
};
API.setScheduleMonthWeek = function (planKey, monthIndex, week, unitIds) {
  var u = requireRole_('editor');
  return withLock_(function () {
    var plan = getPlan_(planKey);
    assertEdit_(u, 'work', plan.scope);
    var units = API.getUnits(plan.scope).filter(function (x) { return !unitIds || unitIds.indexOf(x.id) >= 0; });
    var all = readT_('PestSchedule'), idx = {};
    all.forEach(function (r, i) { if (r.planKey === planKey) idx[r.unitId] = i; });
    units.forEach(function (x) {
      if (idx[x.id] === undefined) { all.push({ planKey: planKey, unitId: x.id, weeks: normWeeks_('') }); idx[x.id] = all.length - 1; }
      var r = all[idx[x.id]], w = normWeeks_(r.weeks).split('');
      for (var k = 0; k < 4; k++) w[monthIndex * 4 + k] = (k === week) ? '1' : '0';
      r.weeks = w.join('');
    });
    writeT_('PestSchedule', all);
    audit_(u, 'setScheduleMonthWeek', planKey + ' m' + monthIndex + ' W' + (week + 1));
    return true;
  });
};
API.savePestVisit = function (v) {
  var u = requireRole_('editor');
  return withLock_(function () {
    if (!v.planKey || !v.ym) throw new Error('ข้อมูลไม่ครบ');
    assertEdit_(u, 'work', getPlan_(v.planKey).scope);
    if (['planned', 'done', 'postponed', 'cancelled'].indexOf(v.status) < 0) v.status = 'planned';
    var rows = readT_('PestVisits'), hit = false;
    v.updatedBy = u.email; v.updatedAt = nowIso_();
    rows.forEach(function (r, i) { if (r.planKey === v.planKey && r.ym === v.ym) { rows[i] = Object.assign({}, r, v); hit = true; } });
    if (!hit) rows.push(Object.assign({ plannedStart: '', plannedEnd: '', start: '', end: '', team: '', responsible: '', verifier: '', methods: '', materials: '', note: '' }, v));
    writeT_('PestVisits', rows);
    audit_(u, 'savePestVisit', v.planKey + ' ' + v.ym + ' ' + v.status);
    return rows.filter(function (r) { return r.planKey === v.planKey; });
  });
};

/* ---- inspections (5.4(3)) ---- */
function hasFound_(r) { return PESTS.some(function (p) { return r[p] === 'P'; }); }
API.getInspections = function (planKey, ym) {
  var plan = getPlan_(planKey);
  var rows = {};
  readT_('PestInspections').forEach(function (r) { if (r.planKey === planKey && r.ym === ym) rows[r.unitId] = r; });
  var visit = readT_('PestVisits').filter(function (v) { return v.planKey === planKey && v.ym === ym; })[0] || null;
  var sched = {};
  readT_('PestSchedule').forEach(function (r) { if (r.planKey === planKey) sched[r.unitId] = r.weeks; });
  return { plan: plan, ym: ym, units: API.getUnits(plan.scope), rows: rows, visit: visit, sched: sched, months: planMonths_(plan) };
};
API.saveInspections = function (planKey, ym, items) {
  var u = requireRole_('editor');
  return withLock_(function () {
    var plan = getPlan_(planKey);
    if (!planCovers_(plan, ym)) throw new Error('เดือนนี้อยู่นอกรอบแผน');
    // ผลตรวจ (P/x) = ระบบ ① · บันทึกการแก้ไขอย่างเดียว = ระบบ ① หรือ ②
    var resultEdit = items.some(function (it) { return PESTS.some(function (p) { return it[p] !== undefined; }); });
    if (resultEdit || !canEdit_(u, 'work', plan.scope)) assertEdit_(u, 'pest', plan.scope);
    var all = readT_('PestInspections'), idx = {};
    all.forEach(function (r, i) { if (r.planKey === planKey && r.ym === ym) idx[r.unitId] = i; });
    var changed = 0;
    items.forEach(function (it) {
      var cur;
      if (idx[it.unitId] === undefined) {
        cur = { planKey: planKey, ym: ym, unitId: it.unitId, rat: '', roach: '', termite: '', ant: '', actionMethods: '', actionNote: '', actionStatus: '', closedDate: '', by: '', at: '' };
        all.push(cur); idx[it.unitId] = all.length - 1;
      } else cur = all[idx[it.unitId]];
      ['rat', 'roach', 'termite', 'ant'].forEach(function (p) {
        if (it[p] !== undefined) cur[p] = (it[p] === 'P' || it[p] === 'x') ? it[p] : '';
      });
      ['actionMethods', 'actionNote', 'closedDate'].forEach(function (k) { if (it[k] !== undefined) cur[k] = String(it[k]); });
      if (it.actionStatus !== undefined) cur.actionStatus = it.actionStatus;
      // สถานะการแก้ไข: ถ้าพบสัตว์พาหะและยังไม่เคยกำหนด => open ; ถ้าไม่พบแล้ว => ล้างค่า
      if (hasFound_(cur)) { if (!cur.actionStatus) cur.actionStatus = 'open'; } else cur.actionStatus = '';
      cur.by = u.email; cur.at = nowIso_(); changed++;
    });
    writeT_('PestInspections', all);
    audit_(u, 'saveInspections', planKey + ' ' + ym + ' x' + changed);
    return { saved: changed };
  });
};
API.getFollowUps = function (scope, status) {
  var plans = {}; readT_('Plans').forEach(function (p) { plans[p.planKey] = p; });
  var units = {}; readT_('PestUnits').forEach(function (x) { units[x.id] = x; });
  var out = [];
  readT_('PestInspections').forEach(function (r) {
    if (!hasFound_(r)) return;
    var p = plans[r.planKey]; if (!p || !SCOPES[p.scope] || (scope && p.scope !== scope)) return;
    var st = r.actionStatus || 'open';
    if (status && status !== 'all' && st !== status) return;
    var un = units[r.unitId] || { name: r.unitId, floor: '', group: '' };
    out.push({ planKey: r.planKey, scope: p.scope, ym: r.ym, unitId: r.unitId, unitName: un.name, floor: un.floor,
      rat: r.rat, roach: r.roach, termite: r.termite, ant: r.ant, actionMethods: r.actionMethods, actionNote: r.actionNote, actionStatus: st, closedDate: r.closedDate });
  });
  out.sort(function (a, b) { return a.ym < b.ym ? 1 : a.ym > b.ym ? -1 : (a.unitId < b.unitId ? -1 : 1); });
  return out;
};

/* ---- green area ---- */
/* ใบ 5.4.1: '' = ใบของโรงพยาบาล (อาคารทั่วไป + 150 ปี) · หน่วยงานที่เพิ่มเองมีใบของตัวเอง */
function greenForm_(scope) { return BASE_SCOPE_IDS.indexOf(scope || 'GEN') >= 0 ? '' : scope; }
function assertGreenForm_(u, area) {
  if (area) {
    if (!SCOPES[area] || BASE_SCOPE_IDS.indexOf(area) >= 0) throw new Error('ไม่พบใบของหน่วยงานนี้');
    assertEdit_(u, 'green', area);
  } else if (!canEdit_(u, 'green', 'GEN') && !canEdit_(u, 'green', 'B150')) assertEdit_(u, 'green', 'GEN');
  return u;
}
function greenDefaultMonth_(ym, area) {
  var nd = daysInMonth_(ym), cfg = readConfig_();
  var own = area ? storedAreas_().filter(function (a) { return a.id === area; })[0] || {} : null;
  var blank = function () { var a = []; for (var i = 0; i < nd; i++) a.push(''); return a; };
  return { ym: ym, headcount: blank(), insp: { sweep: blank(), water: blank(), weekly: blank(), monthly: blank() }, verifier: (own ? own.greenVerifier : cfg.greenVerifier) || '', verifyDate: '', status: 'draft', area: area || '' };
}
function normMonth_(m, ym) {
  var d = greenDefaultMonth_(ym), nd = daysInMonth_(ym);
  var fix = function (arr) { arr = arr || []; var o = []; for (var i = 0; i < nd; i++) o.push(arr[i] === undefined || arr[i] === null ? '' : arr[i]); return o; };
  m.headcount = fix(m.headcount);
  m.insp = m.insp || {};
  ['sweep', 'water', 'weekly', 'monthly'].forEach(function (g) { m.insp[g] = fix(m.insp[g]); });
  return m;
}
function normDays_(s, nd) { s = String(s || ''); while (s.length < nd) s += '.'; return s.slice(0, nd); }
API.getGreen = function (ym, area) {
  area = String(area || '');
  var nd = daysInMonth_(ym);
  var acts = readT_('GreenActivities').filter(function (a) { return a.active && SCOPES[a.scope || 'GEN'] && greenForm_(a.scope) === area; });
  var order = { sweep: 1, water: 2, weekly: 3, monthly: 4 };
  acts.sort(function (a, b) { return (order[a.group] - order[b.group]) || (a.seq - b.seq); });
  var grid = {}, inForm = {};
  acts.forEach(function (a) { inForm[a.id] = true; });
  readT_('GreenGrid').forEach(function (g) { if (g.ym === ym && inForm[g.actId]) grid[g.actId] = normDays_(g.days, nd); });
  var month = readT_('GreenMonth').filter(function (m) { return m.ym === ym && m.area === area; })[0] || greenDefaultMonth_(ym, area);
  month = normMonth_(month, ym);
  var notes = readT_('GreenNotes').filter(function (n) { return n.ym === ym && n.area === area; });
  return { area: area, ym: ym,nd: nd, activities: acts, grid: grid, month: month, notes: notes };
};
API.saveGreenCells = function (ym, cells) {
  var u = requireRole_('editor');
  return withLock_(function () {
    var nd = daysInMonth_(ym), all = readT_('GreenGrid'), idx = {};
    all.forEach(function (g, i) { if (g.ym === ym) idx[g.actId] = i; });
    var n = 0, actScope = {};
    readT_('GreenActivities').forEach(function (a) { actScope[a.id] = a.scope || 'GEN'; });
    cells.forEach(function (c) { assertEdit_(u, 'green', actScope[c.actId] || 'GEN'); });
    cells.forEach(function (c) {
      if (!(c.day >= 1 && c.day <= nd) || '.pdx'.indexOf(c.v) < 0 || c.v.length !== 1) return;
      if (idx[c.actId] === undefined) { all.push({ ym: ym, actId: c.actId, days: normDays_('', nd) }); idx[c.actId] = all.length - 1; }
      var r = all[idx[c.actId]], a = normDays_(r.days, nd).split('');
      a[c.day - 1] = c.v; r.days = a.join(''); n++;
    });
    writeT_('GreenGrid', all);
    audit_(u, 'saveGreenCells', ym + ' x' + n);
    return { saved: n };
  });
};
API.saveGreenMonth = function (ym, patch, area) {
  area = String(area || '');
  var u = assertGreenForm_(requireRole_('editor'), area);
  return withLock_(function () {
    var rows = readT_('GreenMonth'), cur = null, i;
    for (i = 0; i < rows.length; i++) if (rows[i].ym === ym && rows[i].area === area) { cur = rows[i]; break; }
    if (!cur) { cur = greenDefaultMonth_(ym, area); rows.push(cur); }
    cur = normMonth_(cur, ym);
    (patch.headcount || []).forEach(function (p) { cur.headcount[p[0] - 1] = p[1] === '' || p[1] === null ? '' : Number(p[1]); });
    (patch.insp || []).forEach(function (p) { if (cur.insp[p[0]]) cur.insp[p[0]][p[1] - 1] = String(p[2] || ''); });
    ['verifier', 'verifyDate', 'status'].forEach(function (k) { if (patch[k] !== undefined) cur[k] = patch[k]; });
    for (i = 0; i < rows.length; i++) if (rows[i].ym === ym && rows[i].area === area) rows[i] = cur;
    writeT_('GreenMonth', rows);
    audit_(u, 'saveGreenMonth', ym);
    return cur;
  });
};
API.saveGreenNote = function (n) {
  n.area = String(n.area || '');
  var u = assertGreenForm_(requireRole_('editor'), n.area);
  return withLock_(function () {
    if (!n.text) throw new Error('กรุณาพิมพ์ข้อความ');
    var rows = readT_('GreenNotes'), hit = false;
    rows.forEach(function (r) { if (n.id && r.id === n.id) assertGreenForm_(u, r.area); });
    if (!n.id) n.id = newId_('N');
    n.by = u.email; n.at = nowIso_(); n.day = Number(n.day) || 0;
    rows.forEach(function (r, i) { if (r.id === n.id) { rows[i] = n; hit = true; } });
    if (!hit) rows.push(n);
    writeT_('GreenNotes', rows); audit_(u, 'saveGreenNote', n.ym);
    return rows.filter(function (r) { return r.ym === n.ym && r.area === n.area; });
  });
};
API.deleteGreenNote = function (id) {
  var u = requireRole_('editor');
  return withLock_(function () {
    var ym = '', area = '', rows = readT_('GreenNotes').filter(function (r) { if (r.id === id) { assertGreenForm_(u, r.area); ym = r.ym; area = r.area; } return r.id !== id; });
    writeT_('GreenNotes', rows); audit_(u, 'deleteGreenNote', id);
    return rows.filter(function (r) { return r.ym === ym && r.area === area; });
  });
};
function ruleDays_(rule, ym) {
  var nd = daysInMonth_(ym), out = [], d;
  if (!rule || !rule.type) return out;
  if (rule.type === 'daily') { for (d = 1; d <= nd; d++) out.push(d); }
  else if (rule.type === 'weekly') { for (d = 1; d <= nd; d++) if ((rule.days || []).indexOf(weekdayOf_(ym, d)) >= 0) out.push(d); }
  else if (rule.type === 'monthly') { (rule.dates || []).forEach(function (x) { if (x >= 1 && x <= nd) out.push(x); }); }
  return out;
}
/** สร้างแผนประจำเดือนตามกฎของแต่ละกิจกรรม (ไม่ทับช่องที่มีข้อมูลอยู่แล้ว) */
API.generateGreenPlan = function (ym, groups, area) {
  area = String(area || '');
  var u = requireRole_('editor');
  return withLock_(function () {
    var nd = daysInMonth_(ym);
    assertGreenForm_(u, area);
    var acts = readT_('GreenActivities').filter(function (a) { return a.active && SCOPES[a.scope || 'GEN'] && greenForm_(a.scope) === area && (!groups || groups.indexOf(a.group) >= 0) && canEdit_(u, 'green', a.scope || 'GEN'); });
    var all = readT_('GreenGrid'), idx = {}, n = 0;
    all.forEach(function (g, i) { if (g.ym === ym) idx[g.actId] = i; });
    acts.forEach(function (a) {
      var days = ruleDays_(a.rule, ym); if (!days.length) return;
      if (idx[a.id] === undefined) { all.push({ ym: ym, actId: a.id, days: normDays_('', nd) }); idx[a.id] = all.length - 1; }
      var r = all[idx[a.id]], s = normDays_(r.days, nd).split('');
      days.forEach(function (d) { if (s[d - 1] === '.') { s[d - 1] = 'p'; n++; } });
      r.days = s.join('');
    });
    writeT_('GreenGrid', all);
    audit_(u, 'generateGreenPlan', ym + ' +' + n);
    return { added: n };
  });
};
API.saveGreenActivity = function (a) {
  var u = requireRole_('editor');
  return withLock_(function () {
    if (!a.name || !GREEN_GROUPS[a.group]) throw new Error('กรุณาระบุชื่อกิจกรรมและกลุ่มงาน');
    var rows = readT_('GreenActivities'), hit = false;
    rows.forEach(function (r) { if (a.id && r.id === a.id) assertEdit_(u, 'green', r.scope || 'GEN'); });
    assertEdit_(u, 'green', SCOPES[a.scope] ? a.scope : 'GEN');
    if (!a.id) {
      var same = rows.filter(function (r) { return r.group === a.group; });
      a.seq = same.reduce(function (m, r) { return Math.max(m, r.seq); }, 0) + 1;
      a.id = ({ sweep: 'SW', water: 'WT', weekly: 'WK', monthly: 'MO' })[a.group] + ('0' + (same.reduce(function (m, r) { return Math.max(m, parseInt(String(r.id).slice(2), 10) || 0); }, 0) + 1)).slice(-2);
    }
    a.active = true; a.scope = SCOPES[a.scope] ? a.scope : 'GEN';
    a.freq = a.freq || ({ sweep: 'รายวัน', water: 'ทุกวัน', weekly: 'รายสัปดาห์', monthly: 'รายเดือน' })[a.group];
    a.rule = a.rule || { type: a.group === 'sweep' || a.group === 'water' ? 'daily' : 'manual' };
    rows.forEach(function (r, i) { if (r.id === a.id) { rows[i] = Object.assign({}, r, a); hit = true; } });
    if (!hit) rows.push(a);
    writeT_('GreenActivities', rows); audit_(u, 'saveGreenActivity', a.id + ' ' + a.name);
    return rows.filter(function (r) { return r.active && SCOPES[r.scope || 'GEN']; });
  });
};
API.deleteGreenActivity = function (id) {
  var u = requireRole_('editor');
  return withLock_(function () {
    var rows = readT_('GreenActivities'); rows.forEach(function (r) { if (r.id === id) { assertEdit_(u, 'green', r.scope || 'GEN'); r.active = false; } });
    writeT_('GreenActivities', rows); audit_(u, 'deleteGreenActivity', id);
    return rows.filter(function (r) { return r.active && SCOPES[r.scope || 'GEN']; });
  });
};
API.getGreenActivities = function () { return readT_('GreenActivities').filter(function (a) { return a.active && SCOPES[a.scope || 'GEN']; }); };

/* ---------------------------------------------------------------- summary / analytics */
function emptyFound_() { return { rat: 0, roach: 0, termite: 0, ant: 0 }; }

API.getSummary = function (startYM, count) {
  count = count || 12;
  var months = []; for (var i = 0; i < count; i++) months.push(ymAdd_(startYM, i));
  var today = todayInfo_();
  var plans = readT_('Plans').filter(function (p) { return p.active; });
  var units = readT_('PestUnits').filter(function (x) { return x.active; });
  var unitById = {}; units.forEach(function (x) { unitById[x.id] = x; });
  var schedAll = readT_('PestSchedule'), visitsAll = readT_('PestVisits'), inspAll = readT_('PestInspections');
  var acts = readT_('GreenActivities').filter(function (a) { return a.active; });
  var grid = readT_('GreenGrid'), gmonths = readT_('GreenMonth'), notes = readT_('GreenNotes');

  var res = { startYM: startYM, months: months, today: today, scopes: {}, insights: {} };
  var hot = {}; // scope -> unitId -> {count, per, months}
  Object.keys(SCOPES).forEach(function (scope) {
    var sc = { pest: [], visit: [], green: [] };
    hot[scope] = {};
    months.forEach(function (ym) {
      var plan = planFor_(plans, scope, ym);
      var elapsed = ym < today.ym, current = ym === today.ym;
      /* --- inspection & visit --- */
      var pm = { ym: ym, hasPlan: !!plan, planKey: plan ? plan.planKey : '', planned: 0, inspected: 0, foundUnits: 0, found: emptyFound_(), openFollow: 0, elapsed: elapsed, current: current, plannedWeek: 0 };
      var vm = { ym: ym, hasPlan: !!plan, status: '', start: '', end: '', plannedStart: '', plannedEnd: '', elapsed: elapsed, current: current };
      if (plan) {
        var mi = ymIndex_(ym) - ymIndex_(plan.startYM), cnt = [0, 0, 0, 0];
        schedAll.forEach(function (r) {
          if (r.planKey !== plan.planKey || !unitById[r.unitId] || !unitById[r.unitId].active) return;
          var w = normWeeks_(r.weeks), any = false;
          for (var k = 0; k < 4; k++) if (w.charAt(mi * 4 + k) === '1') { cnt[k]++; any = true; }
          if (any) pm.planned++;
        });
        var best = 0; for (var k2 = 1; k2 < 4; k2++) if (cnt[k2] > cnt[best]) best = k2;
        pm.plannedWeek = pm.planned ? best + 1 : 0;
        inspAll.forEach(function (r) {
          if (r.planKey !== plan.planKey || r.ym !== ym) return;
          var any = PESTS.some(function (p) { return r[p] === 'x' || r[p] === 'P'; });
          if (!any) return;
          pm.inspected++;
          if (hasFound_(r)) {
            pm.foundUnits++;
            if ((r.actionStatus || 'open') === 'open') pm.openFollow++;
            var h = hot[scope][r.unitId] || (hot[scope][r.unitId] = { unitId: r.unitId, count: 0, per: emptyFound_(), months: [] });
            h.count++; h.months.push(ym);
            PESTS.forEach(function (p) { if (r[p] === 'P') { pm.found[p]++; h.per[p]++; } });
          }
        });
        var v = visitsAll.filter(function (x) { return x.planKey === plan.planKey && x.ym === ym; })[0];
        if (v) { vm.status = v.status; vm.start = v.start; vm.end = v.end; vm.plannedStart = v.plannedStart; vm.plannedEnd = v.plannedEnd; }
      }
      sc.pest.push(pm); sc.visit.push(vm);
      /* --- green --- */
      var nd = daysInMonth_(ym), elapsedDays = elapsed ? nd : (current ? today.day : 0);
      var gm = { ym: ym, elapsedDays: elapsedDays, groups: {}, notes: { rain: 0, other: 0 }, headcountAvg: 0, hasData: false };
      Object.keys(GREEN_GROUPS).forEach(function (g) {
        var st = { acts: 0, plan: 0, done: 0, miss: 0, blank: 0, expected: 0, hasData: false };
        acts.filter(function (a) { return a.group === g && a.scope === scope; }).forEach(function (a) {
          st.acts++;
          var row = grid.filter(function (x) { return x.ym === ym && x.actId === a.id; })[0];
          if (!row) return; // กิจกรรมที่ไม่มีแถวในเดือนนั้น = ไม่ได้กำหนดในเดือนนั้น
          var days = normDays_(row.days, nd), daily = daily_(g);
          if (daily) st.expected += elapsedDays;
          for (var d = 1; d <= nd; d++) {
            var c = days.charAt(d - 1), past = d <= elapsedDays;
            if (c === 'd') { st.done++; st.plan++; st.hasData = true; if (!daily) st.expected++; }
            else if (c === 'x') { st.miss++; st.plan++; st.hasData = true; if (!daily) st.expected++; }
            else if (c === 'p') { st.plan++; if (!daily && past) { st.expected++; st.miss++; } }
            else if (daily && past) st.blank++;
          }
        });
        if (daily_(g) && st.expected) st.blank = Math.max(0, st.expected - st.done - st.miss);
        gm.groups[g] = st; if (st.hasData) gm.hasData = true;
      });
      var form = greenForm_(scope);
      var mrec = gmonths.filter(function (x) { return x.ym === ym && x.area === form; })[0];
      if (mrec && scope !== 'B150') {
        var hc = (mrec.headcount || []).filter(function (n) { return n !== '' && n !== null && !isNaN(n); }).map(Number);
        gm.headcountAvg = hc.length ? Math.round(hc.reduce(function (a, b) { return a + b; }, 0) / hc.length * 10) / 10 : 0;
      }
      if (scope !== 'B150') notes.forEach(function (n) { if (n.ym === ym && n.area === form) { if (n.kind === 'rain') gm.notes.rain++; else gm.notes.other++; } });
      sc.green.push(gm);
    });
    res.scopes[scope] = sc;
  });
  // hotspots
  var hs = {};
  Object.keys(hot).forEach(function (scope) {
    hs[scope] = Object.keys(hot[scope]).map(function (id) {
      var h = hot[scope][id], un = unitById[id] || { name: id, floor: '', group: '' };
      return { unitId: id, name: un.name, floor: un.floor, count: h.count, per: h.per, months: h.months };
    }).sort(function (a, b) { return b.count - a.count || (a.unitId < b.unitId ? -1 : 1); }).slice(0, 10);
  });
  res.insights.hotspots = hs;
  res.insights.openFollowUps = API.getFollowUps('', 'open').length;
  return res;
};
function daily_(g) { return g === 'sweep' || g === 'water'; }

/* ---------------------------------------------------------------- export (สำรองข้อมูลเป็นชีตรายงาน) */
API.exportInspectionSheet = function (planKey, ym) {
  requireEdit_('pest', getPlan_(planKey).scope);
  var d = API.getInspections(planKey, ym);
  var ss = getSS_(), name = 'รายงาน_' + planKey + '_' + ym;
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  var rows = [['ลำดับที่', 'อาคาร', 'ชั้น', 'สถานที่', 'หนู', 'แมลงสาบ', 'ปลวก', 'มด', 'การจัดการแก้ไข']];
  d.units.forEach(function (un, i) {
    var r = d.rows[un.id] || {};
    rows.push([i + 1, un.group, un.floor, un.name, r.rat || '', r.roach || '', r.termite || '', r.ant || '', [r.actionMethods, r.actionNote].filter(String).join(' ')]);
  });
  sh.getRange(1, 1, rows.length, 9).setValues(rows);
  return ss.getUrl() + '#gid=' + sh.getSheetId();
};
