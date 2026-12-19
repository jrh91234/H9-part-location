// H9 Part Location — ค้นหา/สแกน ว่ารหัส Part อยู่ Location ไหน (ข้อมูลจาก js/data.js)
(function () {
'use strict';
var APP_VERSION = '20261219-0538'; // ตั้งโดย tools/bump-version.py

var PARTS = window.PARTS || [], LEVELS = window.LEVELS || {};
// ช่องที่มีในไฟล์ Excel แต่ชั้นวางจริงไม่มี (ล็อก 8 แถวหลัง: L5-36…40) → ตัดออก · Part ที่เคยอยู่ช่องนั้นไป "รอจัดพื้นที่"
var REAL_COLS = { 5: 35 };
Object.keys(REAL_COLS).forEach(function (lv) {
  if (!LEVELS[lv] || LEVELS[lv] <= REAL_COLS[lv]) return;
  LEVELS[lv] = REAL_COLS[lv];
  PARTS.forEach(function (p) {
    if (p.lv === +lv && p.col > REAL_COLS[lv]) {
      p.note = 'เดิมในไฟล์ Excel อยู่ ' + p.loc + ' (ชั้นวางจริงไม่มีช่องนี้)' + (p.note ? ' · ' + p.note : '');
      p.loc = ''; p.lv = 0; p.col = 0;
    }
  });
});
var LV_LIST = Object.keys(LEVELS).map(Number).sort(function (a, b) { return b - a; }); // ชั้นบนสุดก่อน (เหมือนแผนผัง)
var MAX_COL = Math.max.apply(null, LV_LIST.map(function (l) { return LEVELS[l]; }).concat([1]));
var LINES = [4, 5, 1];

// ---------- ดัชนี ----------
// p.loc0 = ช่องตามไฟล์ Excel · p.loc = ช่องจริงตอนนี้ (หลังรวมการเปลี่ยนจากเมนูตั้งค่า)
var byLoc = {}, byCode = {}, bySpec = {};
PARTS.forEach(function (p, i) {
  p.i = i; p.loc0 = p.loc;
  (byCode[p.code] = byCode[p.code] || []).push(p);
  if (p.spec) (bySpec[p.spec] = bySpec[p.spec] || []).push(p);
});
// ASSIGN.rows = { loc: { code ('' = ช่องว่าง), by, at, note } } — ช่องที่ถูกเปลี่ยนทับข้อมูล Excel (จาก Google Sheet / เก็บในเครื่อง)
var ASSIGN = (function () {
  try { var d = JSON.parse(localStorage.getItem('h9pl_assign') || 'null'); if (d && d.rows) return d; } catch (e) { /* ไม่มี/เสีย */ }
  return { rows: {}, syncedAt: 0, local: false };
})();
// ยอดคงเหลือต่อช่อง จากการ "โอนยอดนับสต๊อกเข้าผัง" (ชีต LocStock) → { loc: { code, qty, unit, sid, round, by, at } }
var LOCSTK = (function () { try { return JSON.parse(localStorage.getItem('h9pl_locstock') || 'null') || {}; } catch (e) { return {}; } })();
function setLocStock(m) { LOCSTK = m || {}; store('h9pl_locstock', JSON.stringify(LOCSTK)); }
// ยอดของช่องนี้ (เฉพาะเมื่อ Part ในผังยังตรงกับตอนโอน)
function locStockOf(loc, code) { var x = LOCSTK[loc]; return x && (!code || !x.code || x.code === code) ? x : null; }
// รวมข้อมูล: ช่องที่ถูกเปลี่ยน → ใช้ค่าที่เปลี่ยน · Part ที่ถูกย้ายไปช่องอื่น → ออกจากช่องเดิม · Part ที่ไม่มีช่อง → รอจัดพื้นที่
// ถ้า Part เดียวถูกกำหนดไว้หลายช่อง ใช้รายการล่าสุด
function applyAssignments() {
  var A = ASSIGN.rows || {}, moved = {};
  Object.keys(A).forEach(function (l) {
    var r = A[l]; if (!r.code || !byCode[r.code]) return;
    if (!moved[r.code] || String(moved[r.code].at) < String(r.at)) moved[r.code] = { loc: l, at: r.at };
  });
  byLoc = {};
  PARTS.forEach(function (p) {
    p.loc = moved[p.code] ? moved[p.code].loc : (p.loc0 && !A[p.loc0] ? p.loc0 : '');
  });
  PARTS.forEach(function (p) {
    var m = p.loc.match(/^H9-L(\d+)-(\d+)$/);
    p.lv = m ? +m[1] : 0; p.col = m ? +m[2] : 0;
    if (p.loc && byLoc[p.loc]) p.loc = ''; // กันซ้ำช่อง
    p.short = p.loc ? p.loc.replace(/^H9-/, '') : '';
    p.hay = [p.loc, p.short, p.code, p.spec, p.name.toUpperCase(), p.grp.toUpperCase(), p.loc ? '' : 'รอจัดพื้นที่', p.isNew ? 'แจ้งใหม่ PART ใหม่' : ''].join(' ');
    if (p.loc) byLoc[p.loc] = p;
  });
}
// Part ใหม่ที่แจ้งไว้ (ไม่มีในไฟล์ Excel) → เพิ่มเป็น Part ในระบบสถานะ "รอจัดพื้นที่" เพื่อค้นหาเจอ / กำหนด Location ได้
var NEWP = (function () { try { return JSON.parse(localStorage.getItem('h9pl_newparts') || '[]'); } catch (e) { return []; } })();
var NEW_GRP = '🆕 Part ใหม่ (ไม่มีใน Excel)';
function newPartOf(code) { for (var i = 0; i < NEWP.length; i++) if (NEWP[i].code === code) return NEWP[i]; return null; }
function addNewParts() {
  NEWP.forEach(function (n) {
    var ex = byCode[n.code] && byCode[n.code][0];
    if (ex) { if (ex.isNew) { ex.name = n.name || '(ยังไม่มีชื่อ)'; ex.spec = String(n.spec || '').toUpperCase(); } return; }
    var p = { loc: '', lv: 0, col: 0, line: '-', code: n.code, spec: String(n.spec || '').toUpperCase(), name: n.name || '(ยังไม่มีชื่อ)', grp: NEW_GRP, st: 'แจ้งใหม่', note: n.note || '', isNew: true };
    p.i = PARTS.length; p.loc0 = ''; PARTS.push(p);
    byCode[p.code] = [p];
    if (typeof GROUPS !== 'undefined' && GROUPS.indexOf(NEW_GRP) < 0) GROUPS.push(NEW_GRP);
  });
}
addNewParts();
applyAssignments();
function locOrder(a, b) {
  if (!a.loc !== !b.loc) return a.loc ? -1 : 1;
  return a.lv - b.lv || a.col - b.col || a.i - b.i;
}
// รับได้ทั้ง H9-L3-05, L3-05, L3-5, l3 5, H9L305
function normLoc(t) {
  var m = String(t || '').toUpperCase().trim().match(/^(?:H9[-\s]?)?L(\d)[-\s]?(\d{1,2})$/);
  if (!m) return '';
  return 'H9-L' + (+m[1]) + '-' + ('0' + (+m[2])).slice(-2);
}

// ---------- สถานะ ----------
var S = {
  tab: 'search', q: '', line: 'all', grp: 'all',
  scan: null,           // { text, parts } ผลจากการสแกนล่าสุด (แสดงแทนผลค้นหาจนกว่าจะพิมพ์ใหม่)
  mapLv: LV_LIST[0] || 1, mark: ''
};
var GROUPS = [];
PARTS.forEach(function (p) { if (p.grp && GROUPS.indexOf(p.grp) < 0) GROUPS.push(p.grp); });
GROUPS.sort();
if (NEWP.length && GROUPS.indexOf(NEW_GRP) < 0) GROUPS.push(NEW_GRP);

// ---------- เครื่องมือ ----------
function $(id) { return document.getElementById(id); }
// เลขช่องใต้ผัง: แสดงเลขคู่ 02 04 … ตรงกับคอลัมน์
function rackAxis() {
  var h = '';
  for (var c = 1; c <= MAX_COL; c++) h += '<span>' + (c % 2 === 0 ? '<i>' + ('0' + c).slice(-2) + '</i>' : '') + '</span>';
  return '<div class="rack-axis"><div></div><div class="rack-nums" style="grid-template-columns:repeat(' + MAX_COL + ',1fr)">' + h + '</div></div>';
}
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function store(k, v) {
  try { if (v === undefined) return localStorage.getItem(k); localStorage.setItem(k, v); } catch (e) { return null; }
}
var toastT;
function toast(msg, ms) {
  var t = $('toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toastT); toastT = setTimeout(function () { t.classList.add('hidden'); }, ms || 1800);
}
function openModal(html) {
  if (typeof BD !== 'undefined' && BD.tv) return;   // โหมดทีวี Dashboard เติมพาร์ท: ไม่มีหน้าต่างเด้ง
  var m = $('modal');
  // ปิดแป้นพิมพ์ (iPhone ดันหน้าขึ้นเมื่อแป้นพิมพ์เปิด) แล้วเปิดหน้าต่างที่ด้านบนสุดเสมอ
  if (document.activeElement && document.activeElement.blur && document.activeElement !== document.body) document.activeElement.blur();
  m.innerHTML = '<div class="sheet" id="sheet">' + html + '</div>';
  m.classList.remove('hidden');
  $('sheet').scrollTop = 0;
  m.onclick = function (e) { if (e.target === m) closeModal(); };
}
var onModalClose = null;
function closeModal() {
  $('modal').classList.add('hidden'); $('modal').innerHTML = '';
  if (onModalClose) { var f = onModalClose; onModalClose = null; f(); }
}
var actx;
function beep(ok) {
  try {
    actx = actx || new (window.AudioContext || window.webkitAudioContext)();
    (ok ? [[1400, 0]] : [[300, 0], [300, 0.18]]).forEach(function (b) {
      var o = actx.createOscillator(), g = actx.createGain();
      o.frequency.value = b[0]; o.connect(g); g.connect(actx.destination);
      var t = actx.currentTime + b[1];
      g.gain.setValueAtTime(0.25, t); g.gain.exponentialRampToValueAtTime(0.001, t + 0.13);
      o.start(t); o.stop(t + 0.14);
    });
  } catch (e) { /* ไม่มีเสียงก็ไม่เป็นไร */ }
  if (navigator.vibrate) navigator.vibrate(ok ? 60 : [80, 60, 80]);
}
function copy(text) {
  var done = function () { toast('คัดลอก ' + text); };
  if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(text).then(done, fallback); else fallback();
  function fallback() {
    var t = document.createElement('textarea'); t.value = text; document.body.appendChild(t); t.select();
    try { document.execCommand('copy'); done(); } catch (e) { toast('คัดลอกไม่ได้'); }
    document.body.removeChild(t);
  }
}
function lnCls(p) { return LINES.indexOf(p.line) >= 0 ? 'ln' + p.line : ''; }
function hl(text, toks) {
  var s = esc(text);
  toks.forEach(function (t) {
    if (t.length < 2) return;
    var re = new RegExp('(' + esc(t).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + ')', 'ig');
    s = s.replace(re, '\u0001$1\u0002');
  });
  return s.replace(/\u0001/g, '<mark>').replace(/\u0002/g, '</mark>');
}

// ---------- ค้นหา ----------
function tokens(q) { return String(q || '').toUpperCase().trim().split(/\s+/).filter(Boolean); }
function search(q) {
  var toks = tokens(q), nl = normLoc(q);
  var list = PARTS.filter(function (p) {
    if (S.line !== 'all' && p.line !== S.line) return false;
    if (S.grp !== 'all' && p.grp !== S.grp) return false;
    if (nl) return p.loc === nl;
    for (var i = 0; i < toks.length; i++) if (p.hay.indexOf(toks[i]) < 0) return false;
    return true;
  });
  if (!toks.length || nl) return list.sort(locOrder);
  var Q = toks.join(' ');
  function rank(p) {
    if (p.code === Q || p.spec === Q || p.short === Q || p.loc === Q) return 0;
    if (p.code.indexOf(Q) === 0 || p.spec.indexOf(Q) === 0 || p.short.indexOf(Q) === 0) return 1;
    if (p.code.indexOf(Q) >= 0 || p.spec.indexOf(Q) >= 0) return 2;
    return 3;
  }
  return list.sort(function (a, b) { return rank(a) - rank(b) || locOrder(a, b); });
}

// ข้อความจากเครื่องสแกน/กล้อง → หา Part ที่ตรง
// 1) ทั้งข้อความเป็น Location / Code / Spec  2) แยกเป็นคำแล้วหาทีละคำ  3) หารหัสที่ซ่อนอยู่ในข้อความยาว (QR หลายช่อง)
function resolveScan(text) {
  var lq = String(text || '').match(/#q=([^&\s]+)/);
  if (lq) { try { text = decodeURIComponent(lq[1]); } catch (e) { text = lq[1]; } }
  var U = String(text || '').toUpperCase().replace(/[\r\n\t]+/g, ' ').trim();
  if (!U) return null;
  function by(t) {
    var l = normLoc(t); if (l && byLoc[l]) return { parts: [byLoc[l]], how: 'loc' };
    if (byCode[t]) return { parts: byCode[t], how: 'code' };
    if (bySpec[t]) return { parts: bySpec[t], how: 'spec' };
    return null;
  }
  var r = by(U); if (r) return r;
  var toks = U.split(/[^A-Z0-9\-\/]+/).filter(Boolean), found = [], how = '';
  function add(list, h) { list.forEach(function (p) { if (found.indexOf(p) < 0) found.push(p); }); how = how || h; }
  toks.forEach(function (t) { var x = by(t); if (x) add(x.parts, x.how); });
  if (!found.length) {
    Object.keys(byCode).forEach(function (k) { if (U.indexOf(k) >= 0) add(byCode[k], 'code'); });
    if (!found.length) Object.keys(bySpec).forEach(function (k) { if (k.length >= 6 && U.indexOf(k) >= 0) add(bySpec[k], 'spec'); });
  }
  return found.length ? { parts: found.sort(locOrder), how: how } : null;
}

function handleScan(text, src) {
  text = String(text || '').trim();
  if (!text) return;
  var r = resolveScan(text);
  pushRecent(text);
  if (!r) {
    beep(false);
    S.scan = { text: text, parts: [] };
    S.q = ''; if ($('q')) $('q').value = '';
    if (S.tab !== 'search') setTab('search'); else renderResults();
    return;
  }
  beep(true);
  S.scan = { text: text, parts: r.parts, how: r.how };
  S.q = ''; if ($('q')) $('q').value = '';
  if (S.tab !== 'search') setTab('search'); else renderResults();
  if (r.parts.length === 1) showDetail(r.parts[0]);
  if (src === 'wedge' && $('q') && r.parts.length !== 1) $('q').select();
}

function pushRecent(t) {
  var a = recent().filter(function (x) { return x !== t; });
  a.unshift(t); store('h9pl_recent', JSON.stringify(a.slice(0, 8)));
}
function recent() { try { return JSON.parse(store('h9pl_recent') || '[]'); } catch (e) { return []; } }

// ---------- หน้าจอ ----------
// ---------- ชื่อผู้ใช้ (บังคับกรอกก่อนใช้แอป · ใช้เป็นชื่อผู้เช็ค / ผู้เปลี่ยน Location) ----------
function userName() { return (store('h9pl_editor') || '').trim(); }
function validName(n) { n = String(n || '').trim(); return n.length >= 2 && !/^[0\-]+$/.test(n); }
function renderNameGate() {
  $('app').innerHTML =
    '<div class="top"><div class="brand">📍 H9 Part Location <span class="ver">v' + esc(APP_VERSION) + '</span></div></div>' +
    '<main><div class="set-card gate"><div class="gate-ic">👤</div><h3>กรอกชื่อผู้ใช้งานก่อนเริ่มใช้แอป</h3>' +
      '<p class="small muted">ชื่อนี้จะถูกบันทึกเป็นผู้ไล่เช็ค และผู้เปลี่ยน Part ↔ Location</p>' +
      '<input id="gateName" class="pin-in name-in" type="text" maxlength="40" autocomplete="name" placeholder="ชื่อ เช่น สมชาย">' +
      '<p class="small center" id="gateMsg" style="color:var(--red)"></p>' +
      '<button class="btn primary gate-btn" id="gateOk">เริ่มใช้งาน</button></div></main>';
  var inp = $('gateName'); setTimeout(function () { inp.focus(); }, 50);
  function ok() {
    var v = inp.value.trim();
    if (!validName(v)) { $('gateMsg').textContent = 'กรุณากรอกชื่อจริง อย่างน้อย 2 ตัวอักษร'; inp.focus(); return; }
    store('h9pl_editor', v); render();
  }
  $('gateOk').onclick = ok;
  inp.onkeydown = function (e) { if (e.key === 'Enter') { e.preventDefault(); ok(); } };
}
function openUserMenu() {
  openModal('<h3>👤 ผู้ใช้งาน</h3><div class="ed-cur"><div class="big" style="font-size:24px">' + esc(userName()) + '</div></div>' +
    '<label class="small muted">เปลี่ยนชื่อ</label><input id="unName" class="ed-note" type="text" maxlength="40" value="' + esc(userName()) + '">' +
    '<div class="actions"><button class="btn" id="unOut">🚪 ออก (เปลี่ยนคนใช้)</button><button class="btn primary" id="unSave">บันทึก</button></div>' +
    '<div class="actions"><button class="btn" id="unClose">ปิด</button></div>');
  $('unClose').onclick = closeModal;
  $('unSave').onclick = function () {
    var v = $('unName').value.trim();
    if (!validName(v)) { toast('กรุณากรอกชื่ออย่างน้อย 2 ตัวอักษร', 2500); return; }
    store('h9pl_editor', v); closeModal(); render(); toast('เปลี่ยนชื่อเป็น ' + v);
  };
  $('unOut').onclick = function () {
    if (!confirm('ออกจากชื่อ ' + userName() + '?\nคนถัดไปต้องกรอกชื่อของตัวเองก่อนใช้งาน')) return;
    store('h9pl_editor', ''); setAdminPin(''); closeModal(); S.tab = 'search'; render();
  };
}

// จำหน้าที่เปิดอยู่ (ต่อแท็บเบราว์เซอร์) → กดรีเฟรช/แอปอัปเดตเอง แล้วกลับมาหน้าเดิม
function saveView() { try { sessionStorage.setItem('h9pl_view', JSON.stringify({ tab: S.tab, stk: STKS.view || '' })); } catch (e) { /* ไม่รองรับ */ } }
function render() {
  if (!validName(userName())) { renderNameGate(); return; }
  saveView();
  document.body.setAttribute('data-page', S.tab);   // ห้ามใช้ data-tab: ปุ่มแท็บจับ [data-tab] ทั้งหมด → แตะตรงไหนก็ render ใหม่ ช่องพิมพ์หลุดโฟกัส · // จอกว้าง (ทีวี): หน้าสรุป/แดชบอร์ดขยายเต็มความกว้างจอ
  $('app').innerHTML =
    '<div class="top"><div class="brand">📍 H9 Part Location <span class="ver">v' + esc(APP_VERSION) + '</span></div>' +
      '<span class="chip net hidden" id="netChip"></span>' +
      '<button class="chip user" id="appUser" aria-label="ผู้ใช้งาน">👤 ' + esc(userName()) + '</button>' +
      '<button class="chip menu-btn' + (/^(settings|kd|dash|stock)$/.test(S.tab) ? ' on' : '') + '" id="appMenu" aria-label="เมนู">☰</button></div>' +
    '<div class="tabs">' +
      '<button data-tab="search" class="' + (S.tab === 'search' ? 'active' : '') + '"><i>🔎</i>ค้นหา</button>' +
      '<button data-tab="pick" class="' + (S.tab === 'pick' ? 'active' : '') + '"><i>🧾</i>เบิก</button>' +
      '<button data-tab="check" class="' + (S.tab === 'check' ? 'active' : '') + '"><i>✅</i>ไล่เช็ค</button>' +
      '<button data-tab="map" class="' + (S.tab === 'map' ? 'active' : '') + '"><i>🗂</i>ผัง</button>' +
    '</div><main id="main"></main>';
  Array.prototype.forEach.call(document.querySelectorAll('button[data-tab]'), function (b) {
    b.onclick = function () { setTab(b.getAttribute('data-tab')); };
  });
  $('appMenu').onclick = openMainMenu;
  $('appUser').onclick = openUserMenu;
  updateNet();
  if (S.tab === 'search') renderSearch(); else if (S.tab === 'check') renderCheck(); else if (S.tab === 'settings') renderSettings(); else if (S.tab === 'kd') renderKd(); else if (S.tab === 'pick') renderPick(); else if (S.tab === 'dash') renderDash(); else if (S.tab === 'stock') renderStock(); else if (S.tab === 'refill') renderRefill(); else if (S.tab === 'board') renderBoard(); else if (S.tab === 'usage') renderUsage(); else renderMap();
}
// ☰ เมนูรวม (เมนูเริ่มเยอะ — แถบล่างเหลือที่ใช้บ่อย)
function openMainMenu() {
  var items = [['search', '🔎', 'ค้นหา'], ['pick', '🧾', 'เบิกพาร์ท'], ['check', '✅', 'ไล่เช็ค'], ['map', '🗂', 'ผัง'],
    ['stock', '📦', 'นับสต๊อก'], ['board', '🚨', 'Dashboard เติมพาร์ท'], ['refill', '🚚', 'เติมพาร์ท (Warehouse)'], ['usage', '📉', 'สรุปการใช้ Part (ไลน์ผลิต)'], ['kd', '📊', 'Kingdee (ยอดคงคลัง)'], ['dash', '📈', 'Dashboard เวลาจัดพาร์ท'], ['settings', '⚙', 'ตั้งค่า (ใส่รหัส)'], ['qr', '🔗', 'QR ลิงก์เข้าแอป'], ['user', '👤', 'เปลี่ยนชื่อผู้ใช้ (' + userName() + ')']];
  openModal('<h3>☰ เมนู</h3>' + (window.I18N ? I18N.pickerHtml() : '') + '<div class="menu-list">' + items.map(function (m) {
    return '<button class="menu-it' + (S.tab === m[0] ? ' on' : '') + '" data-mm="' + m[0] + '"><span>' + m[1] + '</span>' + esc(m[2]) + '</button>';
  }).join('') + '</div><div class="small muted center">v' + esc(APP_VERSION) + '</div><div class="actions"><button class="btn" id="mmClose">ปิด</button></div>');
  $('mmClose').onclick = closeModal;
  Array.prototype.forEach.call(document.querySelectorAll('[data-mm]'), function (b) {
    b.onclick = function () {
      var k = b.getAttribute('data-mm'); closeModal();
      if (k === 'settings') openSettings();
      else if (k === 'qr') showQr(APP_URL, 'H9 Part Location', 'สแกน QR นี้ด้วยกล้องมือถือเพื่อเปิดแอปค้นหา Part ↔ Location');
      else if (k === 'user') openUserMenu();
      else setTab(k);
    };
  });
}
// ======== 📈 Dashboard: เวลาจัดพาร์ท (ติ๊กครั้งแรก → ครั้งสุดท้าย ของแต่ละใบเบิก) ========
// กะเหมือนระบบ H9-barcode-record: 08:00–19:59 กะเช้า · 20:00–07:59 กะดึก (หลังเที่ยงคืน = วันผลิตของเมื่อวาน)
// ชื่อทีม Shift A/B ใช้ค่าเดียวกับแอป Barcode record ในเครื่อง (localStorage current_shift — โดเมนเดียวกัน)
function curCrew() { var m = String(store('current_shift') || '').trim().toUpperCase().match(/^(?:SHIFT\s*)?([AB])$/); return m ? m[1] : ''; }
function prodDate(d) { d = new Date(d || Date.now()); if (d.getHours() < 8) d.setDate(d.getDate() - 1); return nowLocalOf(d).slice(0, 10); }
function nowLocalOf(d) { var z = function (n) { return ('0' + n).slice(-2); }; return d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate()) + 'T' + z(d.getHours()) + ':' + z(d.getMinutes()) + ':' + z(d.getSeconds()); }
function fmtDur(sec) {
  sec = Math.max(0, Math.round(sec || 0));
  var h = Math.floor(sec / 3600), m = Math.floor(sec % 3600 / 60), s2 = sec % 60;
  return h ? h + ' ชม. ' + m + ' นาที' : m ? m + ' นาที' + (m < 10 && s2 ? ' ' + s2 + ' วิ' : '') : s2 + ' วิ';
}
function winLbl(w) { return w === 'night' ? '🌙 กะดึก' : '☀️ กะเช้า'; }
function ddmm(ymd) { var m = String(ymd).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[3] + '/' + m[2] : ymd; }
var DASH = { key: '', rows: null, err: '', loading: false };
function dashRange() {
  var f = S.dr || 'today', t = prodDate(), back = function (n) { return prodDate(Date.now() - n * 864e5); };
  if (f === 'today') return [t, t];
  if (f === 'yday') return [back(1), back(1)];
  if (f === '7d') return [back(6), t];
  if (f === '30d') return [back(29), t];
  return [f, f];
}
setInterval(function () { if (S.tab === 'dash' && !document.hidden && $('modal').classList.contains('hidden')) loadDash(true); }, 60000);
function loadDash(force, tries) {
  var r = dashRange(), key = r.join('|');
  if (!apiUrl()) { DASH.err = 'ยังไม่ได้ต่อ Google Sheet'; return; }
  if (DASH.loading || (!force && DASH.key === key && (DASH.rows || DASH.errKey === key))) return;
  DASH.loading = true; DASH.err = '';
  api('getPickStats', r[0], r[1]).then(function (rows) { DASH = { key: key, rows: rows || [], err: '', loading: false, at: Date.now() }; if (S.tab === 'dash') renderDash(); },
    function (e) {
      DASH.loading = false;
      if (e.network && (tries || 0) < 2) { setTimeout(function () { loadDash(true, (tries || 0) + 1); }, 1500); return; }   // หลุดชั่วคราว → ลองใหม่เอง 2 ครั้ง
      DASH.errKey = key;
      DASH.err = e.network ? (navigator.onLine === false ? 'ไม่มีเน็ต' : 'เชื่อมต่อ Google Sheet ไม่สำเร็จ (เน็ตช้า/หลุดชั่วคราว)') : e.message;
      if (S.tab === 'dash') renderDash();
    });
}
function dashAgg(rows) {
  var sh = {}, ppl = {}, tot = { n: 0, sec: 0, items: 0, timed: 0 };
  rows.forEach(function (r) {
    var timed = r.n >= 2;
    tot.n++; tot.items += r.n; if (timed) { tot.sec += r.sec; tot.timed++; }
    var k = r.date + '|' + r.win + '|' + (r.crew || '');
    var g = sh[k] = sh[k] || { date: r.date, win: r.win, crew: r.crew, n: 0, sec: 0, items: 0, timed: 0 };
    g.n++; g.items += r.n; if (timed) { g.sec += r.sec; g.timed++; }
    Object.keys(r.by || {}).forEach(function (b) { var q = ppl[b] = ppl[b] || { name: b, items: 0, orders: 0 }; q.items += r.by[b]; q.orders++; });
  });
  return { tot: tot, shifts: Object.keys(sh).map(function (k) { return sh[k]; }).sort(function (a, b) { return (b.date + b.win).localeCompare(a.date + a.win); }),
    people: Object.keys(ppl).map(function (k) { return ppl[k]; }).sort(function (a, b) { return b.items - a.items; }) };
}
// แตะออร์เดอร์ใน Dashboard → ไทม์ไลน์การเบิก (รายการไหน ช่องไหน ใคร กี่โมง ห่างจากรายการก่อนกี่นาที) + รายการที่ยังไม่เบิก
function ddTiles(o) {
  return '<div class="stat"><b>' + (o.n >= 2 ? fmtDur(o.sec) : '-') + '</b><span>เวลาจัด ' + esc(String(o.first).slice(11, 16)) + ' → ' + esc(String(o.last).slice(11, 16)) + '</span></div>' +
    '<div class="stat"><b>' + o.n + (o.total ? '/' + o.total : '') + '</b><span>รายการที่เบิก</span></div>';
}
function openDashOrder(o) {
  if (!o) return;
  var head = '<h3>📋 ' + esc(o.job || o.model) + '</h3><div class="small">' + esc(o.model) + (o.orderQty ? ' × ' + esc(o.orderQty) : '') + ' · ' + ddmm(o.date) + ' ' + winLbl(o.win) + (o.crew ? ' · Shift ' + esc(o.crew) : '') + '</div>' +
    '<div class="dash-tiles" id="ddTiles" style="margin-top:8px">' + ddTiles(o) + '</div>';
  openModal(head + '<div id="ddBody"><div class="msg idle">⏳ กำลังโหลดรายการ…</div></div><div class="actions"><button class="btn" id="ddOpen">🧾 เปิดใบเบิกนี้</button><button class="btn" id="ddClose">ปิด</button></div>');
  $('ddClose').onclick = closeModal;
  $('ddOpen').onclick = function () {
    closeModal();
    if (/^JOB:/.test(o.id)) { var j = allJobs().filter(function (x) { return 'JOB:' + x.no === o.id; })[0]; PK.src = 'job'; PK.job = j ? { no: j.no, model: j.model, plan: j.plan, act: j.act, app: j.app ? 1 : 0 } : { no: o.job, model: o.model, plan: +o.orderQty || 0, act: 0 }; }
    else { PK.src = 'model'; PK.job = null; var m = o.id.match(/^M:(.*)\|(\d+)\|(\d{4}-\d{2}-\d{2})$/); if (m) PK.day = m[3]; }
    PK.model = o.model; PK.qty = +o.orderQty || PK.qty || 1; savePick(); setTab('pick');
  };
  api('getPickDetail', o.id).then(function (items) {
    if (!$('ddBody')) return;
    // ตัวเลขหัวหน้าต่างคิดใหม่จากรายการล่าสุด (สรุปใน Dashboard อาจโหลดไว้ก่อนหน้านี้)
    if (items.length) {
      o.n = items.length; o.first = items[0].at; o.last = items[items.length - 1].at;
      o.sec = Math.round((srvTime(o.last) - srvTime(o.first)) / 1000);
      if ($('ddTiles')) $('ddTiles').innerHTML = ddTiles(o);
    }
    var plan = WHB && WHB.models[o.model] ? pickPlan(o.model, +o.orderQty || 1) : null, all = plan ? plan.pick.concat(plan.wait) : [], byKey = {};
    all.forEach(function (a) { byKey[a.key] = a; });
    var prev = null, h = '<div class="set-card"><h4>✅ เบิกแล้ว ' + items.length + ' รายการ (เรียงตามเวลา)</h4>' + items.map(function (it, i) {
      var a = byKey[it.key], p0 = a && ((a.locs && a.locs[0]) || a.parts[0]), t = srvTime(it.at), gap = prev ? Math.round((t - prev) / 1000) : 0; prev = t;
      return '<div class="dd-it"><span class="dd-n">' + (i + 1) + '</span><div class="dd-m"><div><b>' + esc(p0 && p0.loc ? p0.loc.replace(/^H9-/, '') : 'รอจัดพื้นที่') + '</b> · ' + esc(it.code || (p0 && p0.code) || it.key) + (p0 ? ' <span class="small muted">' + esc(p0.name) + '</span>' : '') + '</div>' +
        '<div class="small muted">× ' + esc(it.qty) + ' ' + esc(it.unit) + ' · 👤 ' + esc(it.by) + '</div>' + (it.remark ? '<div class="pk-xnote">📝 ' + esc(it.remark) + '</div>' : '') + '</div>' +
        '<div class="dd-t"><b>' + esc(String(it.at).slice(11, 16)) + '</b>' + (i ? '<small>+' + fmtDur(gap) + '</small>' : '<small>เริ่ม</small>') + '</div></div>';
    }).join('') + '</div>';
    if (plan) {
      var got = {}; items.forEach(function (it) { got[it.key] = 1; });
      var miss = all.filter(function (a) { return !got[a.key]; });
      h += '<div class="set-card"><h4>' + (miss.length ? '⏳ ยังไม่เบิก ' + miss.length + ' รายการ' : '🎉 เบิกครบทุกรายการ') + '</h4>' + miss.map(function (a) {
        var p0 = (a.locs && a.locs[0]) || a.parts[0];
        return '<div class="dd-it"><span class="dd-n miss">·</span><div class="dd-m"><div><b>' + esc(p0.loc ? p0.loc.replace(/^H9-/, '') : 'รอจัดพื้นที่') + '</b> · ' + esc(p0.code) + ' <span class="small muted">' + esc(p0.name) + '</span></div>' +
          '<div class="small muted">× ' + esc(fmtQ(a.need)) + ' ' + esc(a.unit || '') + '</div></div></div>';
      }).join('') + '</div>';
    }
    $('ddBody').innerHTML = h;
  }, function (e) { if ($('ddBody')) $('ddBody').innerHTML = '<div class="msg err">โหลดรายการไม่ได้: ' + esc(e.network ? 'เชื่อมต่อไม่สำเร็จ ลองใหม่' : e.message) + '</div>'; });
}
function renderDash() {
  var r = dashRange(), key = r.join('|'), f = S.dr || 'today', rows = DASH.key === key ? DASH.rows : null;
  if (!rows && !DASH.loading) setTimeout(function () { loadDash(); }, 0);
  else if (rows && !DASH.loading && Date.now() - (DASH.at || 0) > 60000) setTimeout(function () { loadDash(true); }, 0);   // ข้อมูลเก่า → โหลดใหม่เบื้องหลัง
  var crew = curCrew();
  var h = '<div class="set-head"><b>📈 Dashboard เวลาจัดพาร์ท</b><button class="btn sm" id="dashRe">🔄</button></div>' +
    '<div class="filters np-date">' + [['today', 'วันนี้'], ['yday', 'เมื่อวาน'], ['7d', '7 วัน'], ['30d', '30 วัน']].map(function (c) {
      return '<button class="fchip' + (f === c[0] ? ' active' : '') + '" data-dr="' + c[0] + '">' + c[1] + '</button>'; }).join('') +
    '<input type="date" id="dashDay" class="np-day' + (/^\d{4}-/.test(f) ? ' active' : '') + '" value="' + (/^\d{4}-/.test(f) ? f : '') + '" max="' + nowLocal().slice(0, 10) + '"></div>' +
    '<div class="small muted dash-note">' + (DASH.at && rows ? 'อัปเดต ' + fmtTime(DASH.at).slice(-5) + (DASH.loading ? ' (กำลังโหลดใหม่…)' : '') + ' · ' : '') + 'วันผลิต ' + ddmm(r[0]) + (r[1] !== r[0] ? '–' + ddmm(r[1]) : '') + ' · เวลาจัด = ติ๊กครั้งแรก → ครั้งสุดท้ายของแต่ละใบเบิก · กะตามระบบ Barcode record (08:00–20:00 / 20:00–08:00)' +
    ' · ทีมของเครื่องนี้: <button class="linkbtn" id="dashCrew">' + (crew ? 'Shift ' + crew : 'ยังไม่เลือก') + '</button></div>';
  if (DASH.err && !rows) h += '<div class="msg err">โหลดไม่ได้: ' + esc(DASH.err) + '<div class="actions"><button class="btn" id="dashRetry">🔄 ลองใหม่</button></div></div>';
  else if (!rows) h += '<div class="msg idle">⏳ กำลังโหลด…</div>';
  else if (!rows.length) h += '<div class="msg idle">ยังไม่มีการจัดพาร์ทในช่วงนี้ — เริ่มนับเมื่อติ๊ก "เบิกแล้ว" ในหน้าเบิก</div>';
  else {
    var A = dashAgg(rows), T = A.tot;
    h += '<div class="stats dash-tiles">' +
      '<div class="stat"><b>' + T.n + '</b><span>ออร์เดอร์</span></div>' +
      '<div class="stat"><b>' + fmtDur(T.sec) + '</b><span>เวลาจัดรวม</span></div>' +
      '<div class="stat"><b>' + (T.timed ? fmtDur(T.sec / T.timed) : '-') + '</b><span>เฉลี่ย / ออร์เดอร์</span></div>' +
      '<div class="stat"><b>' + (T.items && T.sec ? Math.round(T.sec / T.items) + ' วิ' : '-') + '</b><span>เฉลี่ย / รายการ</span></div></div>';
    h += '<div class="set-card"><h4>รายกะ</h4><table class="dash-t"><tr><th>วันผลิต</th><th>กะ</th><th>ออร์เดอร์</th><th>เวลารวม</th><th>เฉลี่ย</th></tr>' +
      A.shifts.map(function (g) { return '<tr><td>' + ddmm(g.date) + '</td><td>' + winLbl(g.win) + (g.crew ? '<br><small>Shift ' + esc(g.crew) + '</small>' : '') + '</td><td>' + g.n + '</td><td>' + fmtDur(g.sec) + '</td><td>' + (g.timed ? fmtDur(g.sec / g.timed) : '-') + '</td></tr>'; }).join('') + '</table></div>';
    h += '<div class="set-card"><h4>รายออร์เดอร์ (' + rows.length + ')</h4>' + rows.map(function (o) {
      var done = o.total && o.n >= o.total;
      return '<div class="dash-o" data-dashid="' + esc(o.id) + '"><div class="dash-oh"><b>' + esc(o.job || o.model || o.id) + '</b><span class="dash-dur">' + (o.n >= 2 ? fmtDur(o.sec) : '-') + '</span></div>' +
        '<div class="small">' + esc(o.model) + (o.orderQty ? ' × ' + esc(o.orderQty) : '') + ' · ' + ddmm(o.date) + ' ' + winLbl(o.win) + (o.crew ? ' · Shift ' + esc(o.crew) : '') + '</div>' +
        '<div class="small muted">' + esc(String(o.first).slice(11, 16)) + ' → ' + esc(String(o.last).slice(11, 16)) + ' · เบิก ' + o.n + (o.total ? '/' + o.total : '') + ' รายการ ' + (done ? '✅ ครบ' : o.total ? '⏳ ยังไม่ครบ' : '') +
        ' · 👤 ' + esc(Object.keys(o.by || {}).join(', ')) + '</div><div class="dash-more">ดูรายละเอียด ›</div></div>';
    }).join('') + '</div>';
    h += '<div class="set-card"><h4>รายคน</h4><table class="dash-t"><tr><th>ชื่อ</th><th>รายการที่เบิก</th><th>ออร์เดอร์</th></tr>' +
      A.people.map(function (q) { return '<tr><td>' + esc(q.name) + '</td><td>' + q.items + '</td><td>' + q.orders + '</td></tr>'; }).join('') + '</table></div>';
    h += '<div class="actions"><button class="btn primary" id="dashXlsx">⬇️ Export Excel</button></div>';
  }
  $('main').innerHTML = h;
  $('dashRe').onclick = function () { DASH.rows = null; DASH.errKey = ''; loadDash(true); renderDash(); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-dashid]'), function (el) {
    el.onclick = function () { var id = el.getAttribute('data-dashid'); openDashOrder((rows || []).filter(function (o) { return o.id === id; })[0]); };
  });
  if ($('dashRetry')) $('dashRetry').onclick = function () { DASH.errKey = ''; DASH.err = ''; loadDash(true); renderDash(); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-dr]'), function (b) { b.onclick = function () { S.dr = b.getAttribute('data-dr'); renderDash(); }; });
  $('dashDay').onchange = function () { S.dr = this.value || 'today'; renderDash(); };
  $('dashCrew').onclick = function () {
    openModal('<h3>ทีมของเครื่องนี้</h3><div class="small muted">ใช้ค่าเดียวกับแอป Barcode record (เปลี่ยนที่นี่ = เปลี่ยนที่นั่นด้วย ถ้าใช้เครื่องเดียวกัน) · ติดไปกับรายการที่เบิกจากเครื่องนี้</div>' +
      '<div class="seg" style="margin-top:10px"><button data-crew="A" class="' + (crew === 'A' ? 'active' : '') + '">Shift A</button><button data-crew="B" class="' + (crew === 'B' ? 'active' : '') + '">Shift B</button></div>' +
      '<div class="actions"><button class="btn" id="crewNo">ปิด</button></div>');
    $('crewNo').onclick = closeModal;
    Array.prototype.forEach.call(document.querySelectorAll('[data-crew]'), function (b) { b.onclick = function () { store('current_shift', b.getAttribute('data-crew')); closeModal(); renderDash(); }; });
  };
  if ($('dashXlsx')) $('dashXlsx').onclick = function () {
    var A = dashAgg(rows);
    var s1 = [['วันผลิต', 'กะ', 'ทีม', 'Job', 'รุ่น', 'จำนวนผลิต', 'เบิก (รายการ)', 'ทั้งหมด (รายการ)', 'เริ่ม (ติ๊กแรก)', 'จบ (ติ๊กสุดท้าย)', 'เวลาจัด (นาที)', 'คนจัด']];
    rows.forEach(function (o) { s1.push([o.date, o.win === 'night' ? 'กะดึก' : 'กะเช้า', o.crew ? 'Shift ' + o.crew : '', o.job, o.model, o.orderQty ? +o.orderQty : '', o.n, o.total || '', String(o.first).replace('T', ' '), String(o.last).replace('T', ' '), o.n >= 2 ? Math.round(o.sec / 6) / 10 : '', Object.keys(o.by || {}).join(', ')]); });
    var s2 = [['วันผลิต', 'กะ', 'ทีม', 'ออร์เดอร์', 'รายการ', 'เวลารวม (นาที)', 'เฉลี่ย/ออร์เดอร์ (นาที)']];
    A.shifts.forEach(function (g) { s2.push([g.date, g.win === 'night' ? 'กะดึก' : 'กะเช้า', g.crew ? 'Shift ' + g.crew : '', g.n, g.items, Math.round(g.sec / 6) / 10, g.timed ? Math.round(g.sec / g.timed / 6) / 10 : '']); });
    var s3 = [['ชื่อ', 'รายการที่เบิก', 'ออร์เดอร์']]; A.people.forEach(function (q) { s3.push([q.name, q.items, q.orders]); });
    downloadBlob('H9-pick-time-' + r[0] + (r[1] !== r[0] ? '_' + r[1] : '') + '.xlsx', xlsxBlob([
      { name: 'รายออร์เดอร์', rows: s1, widths: [11, 8, 8, 20, 18, 10, 10, 10, 17, 17, 12, 20] },
      { name: 'รายกะ', rows: s2, widths: [11, 8, 8, 10, 8, 14, 18] }, { name: 'รายคน', rows: s3, widths: [16, 14, 10] }]));
  };
}
function setTab(t) {
  S.tab = t; render(); window.scrollTo(0, 0);
  if (t === 'pick' && PK.src === 'job') loadAppJobs().then(function () { if (S.tab === 'pick' && !PK.job) renderPick(); }, function () {});
  if (t === 'pick' && PK.src === 'job') loadJobs().then(function () { if (S.tab === 'pick') renderPick(); }, function () {});
  if (t === 'search') loadWhImg().then(function (w) { if (w && w.changed && S.tab === 'search') { w.changed = false; renderResults(); } }, function () {});
  if (t === 'pick') { loadWh().then(function () { if (S.tab === 'pick') renderPick(); }, function () { if (S.tab === 'pick') renderPick(); }); loadWhImg().catch(function () {}); }
  if ((t === 'stock' || t === 'search') && (!KD_NAMES || !Object.keys(KD_NAMES).some(function (k) { return KD_NAMES[k][2]; }))) loadKd(true);   // หน่วยจาก Kingdee ยังไม่มีในเครื่อง → โหลดใหม่
  if (t === 'stock') loadWhImg().then(function (w) { if (w && w.changed && S.tab === 'stock') { w.changed = false; renderStockIfActive(); } }, function () {}); // รูป Part จาก WH (เหมือนหน้าค้นหา)
  if (t === 'refill' || t === 'board') loadRefill(true);
  if (t === 'usage') loadUsage();
  if (t === 'board') { try { history.replaceState(null, '', location.pathname + location.search + (BD.tv ? '#boardtv' : '#board')); } catch (e) { /* */ } } else if (/#board/.test(location.hash)) { try { history.replaceState(null, '', location.pathname + location.search); } catch (e) { /* */ } }
  if (t !== 'board' && BD.tv) bdTvOff();
  if (t === 'stock') { loadStockSessions().then(function () { if (S.tab === 'stock') renderStock(); }, function () {}); if (STK.sid) syncStockCounts().catch(function () {}); }
}

function renderSearch() {
  var chips = '<button class="fchip' + (S.line === 'all' ? ' active' : '') + '" data-line="all">ทุก Line</button>' +
    LINES.map(function (l) { return '<button class="fchip l' + l + (S.line === l ? ' active' : '') + '" data-line="' + l + '">Line ' + l + '</button>'; }).join('') +
    '<button class="fchip' + (S.grp !== 'all' ? ' active' : '') + '" id="grpBtn">' + esc(S.grp === 'all' ? 'กลุ่ม Part ▾' : S.grp + ' ✕') + '</button>';
  $('main').innerHTML =
    '<div class="search"><div class="search-wrap">' +
      '<input id="q" type="text" enterkeyhint="search" autocomplete="off" autocapitalize="characters" spellcheck="false" ' +
        'placeholder="Location / รหัส / Spec / ชื่อ" value="' + esc(S.q) + '">' +
      '<button class="clear' + (S.q ? '' : ' hidden') + '" id="qClear" aria-label="ล้าง">✕</button></div>' +
      '<button class="scan-btn" id="camBtn">📷 สแกน</button></div>' +
    '<div class="filters">' + chips + '</div>' +
    '<div id="results"></div>';
  var q = $('q');
  q.oninput = function () { S.q = q.value; S.scan = null; $('qClear').classList.toggle('hidden', !q.value); renderResults(); };
  // เครื่องสแกนแบบคีย์บอร์ด (PDA / หัวสแกน Bluetooth) ส่ง Enter ตอนจบ → ถือเป็นการสแกน
  q.onkeydown = function (e) {
    if (e.key === 'Enter') { e.preventDefault(); var v = q.value; if (v.trim()) { handleScan(v, 'wedge'); } }
  };
  $('qClear').onclick = function () { S.q = ''; S.scan = null; q.value = ''; this.classList.add('hidden'); renderResults(); q.focus(); };
  $('camBtn').onclick = function () { openCameraScanner(function (t) { handleScan(t, 'cam'); }); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-line]'), function (b) {
    b.onclick = function () { var v = b.getAttribute('data-line'); S.line = v === 'all' ? 'all' : +v; renderSearch(); };
  });
  $('grpBtn').onclick = function () {
    if (S.grp !== 'all') { S.grp = 'all'; renderSearch(); return; }
    openModal('<h3>เลือกกลุ่ม Part</h3><div class="recent">' + GROUPS.map(function (g, i) {
      return '<button data-g="' + i + '">' + esc(g) + '</button>';
    }).join('') + '</div><div class="actions"><button class="btn" id="mClose">ปิด</button></div>');
    $('mClose').onclick = closeModal;
    Array.prototype.forEach.call(document.querySelectorAll('[data-g]'), function (b) {
      b.onclick = function () { S.grp = GROUPS[+b.getAttribute('data-g')]; closeModal(); renderSearch(); };
    });
  };
  renderResults();
}

var LIMIT = 80;
function renderResults() {
  var box = $('results'); if (!box) return;
  var html = '', list, toks = tokens(S.q);
  if (S.scan) {
    var sc = S.scan;
    if (!sc.parts.length) {
      html += '<div class="msg err">❌ ไม่พบในรายการ: <b>' + esc(sc.text) + '</b><br><span class="small">ลองสแกนใหม่ หรือพิมพ์บางส่วนของรหัสเพื่อค้นหา</span></div>' + newPartBtn(sc.text);
      list = [];
    } else {
      var what = sc.how === 'loc' ? 'Location' : sc.how === 'spec' ? 'Spec' : 'รหัส';
      html += '<div class="msg ok">✅ สแกน' + what + ' <b>' + esc(sc.text.length > 60 ? sc.text.slice(0, 60) + '…' : sc.text) + '</b> → พบ ' + sc.parts.length + ' รายการ</div>';
      list = sc.parts;
      toks = [];
    }
  } else {
    list = search(S.q);
    if (!toks.length && S.line === 'all' && S.grp === 'all') {
      var rc = recent();
      html += '<div class="msg idle">พิมพ์ Location (เช่น <b>L3-05</b>), รหัส Part, Spec หรือชื่อ — หรือกด <b>📷 สแกน</b> เพื่อสแกนป้าย QR/บาร์โค้ด' +
        '<br><span class="small">ใช้ PDA / หัวสแกนได้: แตะช่องค้นหาแล้วยิงสแกนได้เลย</span></div>';
      if (rc.length) html += '<div class="count"><span>สแกน/ค้นหาล่าสุด</span></div><div class="recent">' +
        rc.map(function (t, i) { return '<button data-rc="' + i + '">' + esc(t.length > 24 ? t.slice(0, 24) + '…' : t) + '</button>'; }).join('') + '</div>';
    }
  }
  if (list.length || !S.scan) {
    var waiting = list.filter(function (p) { return !p.loc; }).length;
    html += '<div class="count"><span>' + list.length + ' รายการ' + (waiting ? ' · รอจัดพื้นที่ ' + waiting : '') + '</span>' +
      (list.length > LIMIT ? '<span>แสดง ' + LIMIT + ' รายการแรก</span>' : '') + '</div>';
    html += list.slice(0, LIMIT).map(function (p) { return cardHtml(p, toks, S.scan && S.scan.parts.length); }).join('');
    var emptyLoc = normLoc(S.q);
    if (!list.length) html += locExists(emptyLoc) && !byLoc[emptyLoc]
      ? '<div class="msg warn">⬜ ช่อง <b>' + esc(emptyLoc) + '</b> ว่าง (ไม่มี Part)</div>'
      : '<div class="msg warn">ไม่พบรายการที่ตรงกับ “' + esc(S.q) + '”</div>';
  }
  box.innerHTML = html;
  Array.prototype.forEach.call(box.querySelectorAll('[data-i]'), function (b) {
    b.onclick = function () { showDetail(PARTS[+b.getAttribute('data-i')]); };
  });
  var rcs = recent();
  Array.prototype.forEach.call(box.querySelectorAll('[data-rc]'), function (b) {
    b.onclick = function () { handleScan(rcs[+b.getAttribute('data-rc')], 'recent'); };
  });
}

function cardHtml(p, toks, hit) {
  var loc = p.loc
    ? '<div class="card-loc"><div class="sm">H9</div><div class="big">' + hl(p.short, toks) + '</div><div class="sm">ชั้น ' + p.lv + ' · ช่อง ' + p.col + '</div></div>'
    : '<div class="card-loc none"><div class="big">รอจัด<br>พื้นที่</div></div>';
  return '<button class="card ' + lnCls(p) + (hit ? ' hit' : '') + '" data-i="' + p.i + '">' + loc +
    '<div class="card-main">' + imgTag(partImgId(p), 160, 'card-img') + '<div class="code">' + hl(p.code, toks) + '</div>' +
    '<div class="spec">' + hl(p.spec, toks) + '</div>' +
    '<div class="name">' + hl(p.name, toks) + '</div>' +
    '<div class="tags"><span class="tag ' + lnCls(p) + '">Line ' + esc(p.line) + '</span><span class="tag">' + esc(p.grp) + '</span>' +
      (p.st && p.st !== 'Approved' ? '<span class="tag warn">' + esc(p.st) + '</span>' : '') +
      (p.isNew ? (function () { var n = newPartOf(p.code); return n ? '<span class="tag">แจ้งโดย ' + esc(n.by) + '</span>' : ''; })() : '') +
      (p.loc !== p.loc0 && !p.isNew ? '<span class="tag chg">✏️ เปลี่ยนจาก Excel' + (p.loc0 ? ' (เดิม ' + esc(p.loc0.replace(/^H9-/, '')) + ')' : '') + '</span>' : '') + '</div></div></button>';
}

// ======== ผังชั้นวาง: 2 โครง (L5–L8 แถวหลัง บน · L1–L4 แถวหน้า ล่าง) คั่นทางเดิน · กรอบละ 1 ล็อก (5 ช่อง × 4 ชั้น) ========
// cellFn(lv, col, loc) → class ของช่อง (ไม่รวม 'rc') + attribute เพิ่ม · opts: { cls, clickable, markLv }
var RK_W = 5;
function rackFramed(cellFn, opts) {
  opts = opts || {};
  var nb = Math.ceil(MAX_COL / RK_W);
  var frames = [LV_LIST.filter(function (l) { return l >= 5; }), LV_LIST.filter(function (l) { return l <= 4; })].filter(function (f) { return f.length; });
  function frame(lvs) {
    var lvsHtml = lvs.map(function (lv) {
      return '<div class="rk-lv' + (opts.markLv === lv ? ' on' : '') + '"' + (opts.clickable ? ' data-lv="' + lv + '"' : '') + '>L' + lv + '</div>';
    }).join('');
    var bays = '';
    for (var b = 1; b <= nb; b++) {
      var any = false, rows = lvs.map(function (lv) {
        var cells = '';
        for (var c = (b - 1) * RK_W + 1; c <= b * RK_W; c++) {
          var loc = 'H9-L' + lv + '-' + ('0' + c).slice(-2);
          if (c > (LEVELS[lv] || 0)) { cells += '<div class="rc void"></div>'; continue; }
          any = true; var r = cellFn(lv, c, loc) || {};
          cells += '<div class="rc ' + (r.cls || '') + '"' + (r.attr || '') + '>' + (r.html || '') + '</div>';
        }
        return '<div class="rk-row"' + (opts.clickable ? ' data-lv="' + lv + '"' : '') + '>' + cells + '</div>';
      }).join('');
      bays += '<div class="rk-bay' + (any ? '' : ' empty') + '">' + rows + '</div>';
    }
    return '<div class="rk-frame"><div class="rk-lvs">' + lvsHtml + '</div><div class="rk-bays">' + bays + '</div></div>';
  }
  // ใต้ผัง: เลขช่องคู่ตรงคอลัมน์ (02 04 …) แล้วตามด้วยเลขล็อก
  function numsOf(lvs) {   // เลขช่องคู่ เฉพาะช่องที่มีจริงในโครงนั้น
    var top = Math.max.apply(null, lvs.map(function (l) { return LEVELS[l] || 0; })), h = '';
    for (var bj = 1; bj <= nb; bj++) {
      var n = '';
      for (var cc = (bj - 1) * RK_W + 1; cc <= bj * RK_W; cc++) n += '<i>' + (cc % 2 === 0 && cc <= top ? ('0' + cc).slice(-2) : '') + '</i>';
      h += '<span>' + n + '</span>';
    }
    return h;
  }
  var ax = '';
  for (var bk = 1; bk <= nb; bk++) ax += '<span><b>ล็อก ' + bk + '</b></span>';
  // เลขช่องใต้ทุกโครง (แถวหลังอยู่ไกลจากเลขด้านล่าง ดูยาก) · เลขล็อกไว้ล่างสุด
  return '<div class="rk ' + (opts.cls || '') + '">' + frames.map(function (f) { return frame(f) + '<div class="rk-nums">' + numsOf(f) + '</div>'; }).join('<div class="rk-aisle">ทางเดิน</div>') +
    '<div class="rk-ax">' + ax + '</div></div>';
}
function rackHtml(mark, clickable) {
  var mlv = mark ? +(mark.match(/L(\d+)-/) || [])[1] : 0;
  return rackFramed(function (lv, c, loc) { var p = byLoc[loc]; return { cls: (p ? lnCls(p) : '') + (loc === mark ? ' on' : '') + (slotMix(loc) ? ' mix' : '') }; }, { clickable: clickable, markLv: mlv });
}

function showDetail(p) {
  var hero = p.loc
    ? '<div class="loc-hero ' + lnCls(p) + '"><div class="lbl">Location</div><div class="big">' + esc(p.loc) + '</div><div class="sub">ชั้น L' + p.lv + ' · ช่องที่ ' + p.col + '</div></div>' + rackHtml(p.loc)
    : '<div class="loc-hero none"><div class="lbl">Location</div><div class="big" style="font-size:30px">รอจัดพื้นที่</div><div class="sub">ยังไม่มีช่องจัดเก็บ</div></div>';
  openModal(hero + '<div id="dImgs">' + detailImgsHtml(p) + '</div>' +
    '<div class="kv">' +
      '<div class="k">Child Code</div><div class="v">' + esc(p.code) + '<button class="copy" data-copy="' + esc(p.code) + '">คัดลอก</button></div>' +
      '<div class="k">Specification</div><div class="v">' + esc(p.spec || '-') + (p.spec ? '<button class="copy" data-copy="' + esc(p.spec) + '">คัดลอก</button>' : '') + '</div>' +
      '<div class="k">ชื่อ</div><div class="v">' + esc(p.name) + '</div>' +
      (p.loc !== p.loc0 ? '<div class="k">ตาม Excel</div><div class="v chgtxt">' + esc(p.loc0 || 'รอจัดพื้นที่') + ' (เปลี่ยนในเมนูตั้งค่า)</div>' : '') +
      (p.loc && locStockOf(p.loc, p.code) ? (function (x) { return '<div class="k">ยอดคงเหลือ</div><div class="v"><b>' + fmtQ(x.qty) + '</b> ' + esc(x.unit || '') + ' <span class="small muted">จากการนับ ' + esc(x.sid) + (x.round ? ' ครั้งที่ ' + x.round : '') + ' · โอนเมื่อ ' + esc(String(x.at || '').replace('T', ' ').slice(0, 16)) + '</span></div>'; })(locStockOf(p.loc, p.code)) : '') +
      '<div class="k">Line ผลิต</div><div class="v"><span class="tag ' + lnCls(p) + '">Line ' + esc(p.line) + '</span></div>' +
      '<div class="k">กลุ่ม Part</div><div class="v">' + esc(p.grp) + '</div>' +
      '<div class="k">Data Status</div><div class="v">' + esc(p.st) + '</div>' +
      (partUnit(p) ? '<div class="k">หน่วย</div><div class="v">' + esc(unitLbl(partUnit(p))) + ' <span class="small muted">จาก Kingdee</span></div>' : '') +
      (p.note ? '<div class="k">หมายเหตุ</div><div class="v" style="color:var(--amber)">⚠️ ' + esc(p.note) + '</div>' : '') +
      '<div class="k">Packing std</div><div class="v" id="dPack">' + dPackHtml(p) + '</div>' +
    '</div>' +
    kdDetailHtml(p) +
    '<div class="actions">' + (p.loc ? '<button class="btn" id="dMap">🗂 ดูในผัง</button>' : '') +
      '<button class="btn primary" id="dScan">📷 สแกนต่อ</button></div>' +
    '<div class="actions"><button class="btn' + (p.loc ? '' : ' primary') + '" id="dEdit">📍 ' + (p.loc ? 'ย้ายไปช่องอื่น' : 'เลือกช่องให้ Part นี้') + '</button></div>' +
    '<div class="actions"><button class="btn" id="dQr">🔗 QR ลิงก์</button>' + (p.loc ? '<button class="btn" id="dEdit2">✏️ เปลี่ยน Part ในช่อง</button>' : '') + '</div>' +
    '<div class="actions"><button class="btn" id="dClose">ปิด</button></div>');
  Array.prototype.forEach.call(document.querySelectorAll('[data-copy]'), function (b) {
    b.onclick = function () { copy(b.getAttribute('data-copy')); };
  });
  $('dClose').onclick = function () { closeModal(); if (S.tab === 'map') renderRefillIfActive(); };
  bindDPack(p);
  if (!RF.data && apiUrl()) loadRefill(false).then(function () { if ($('dPack') && !$('dPackIn')) { $('dPack').innerHTML = dPackHtml(p); bindDPack(p); } });
  $('dEdit').onclick = function () { closeModal(); openSlotPicker(p); };
  loadWhImg().then(function () { var h = detailImgsHtml(p); if ($('dImgs') && $('dImgs').innerHTML !== h) $('dImgs').innerHTML = h; }, function () {});
  if ($('dEdit2')) $('dEdit2').onclick = function () { closeModal(); openSettings({ loc: p.loc, code: '' }); };
  $('dQr').onclick = function () {
    var key = p.loc || p.code;
    showQr(APP_URL + '#q=' + encodeURIComponent(key), p.loc || p.code, (p.loc ? p.code + ' · ' : '') + p.name,
      'สแกนแล้วเปิดหน้าเว็บที่ ' + (p.loc ? 'Location ' + p.loc : 'รหัส ' + p.code) + ' ทันที — พิมพ์แปะที่ช่องชั้นวางได้');
  };
  $('dScan').onclick = function () { closeModal(); openCameraScanner(function (t) { handleScan(t, 'cam'); }); };
  if ($('dMap')) $('dMap').onclick = function () { closeModal(); S.mapLv = p.lv; S.mark = p.loc; setTab('map'); scrollToSlot(); };
}

// 📦 Packing std (ชิ้นต่อกล่อง/ถุง) ในหน้ารายละเอียด Part — ดู/แก้ได้จากหน้าค้นหา · ใช้คิดยอดเติมเป็นแพ็คเต็ม
var PACK_SET = { at: 0, packs: null };
function dPackHtml(p) {
  var pk = RF.data && RF.data.packs && RF.data.packs[p.code], u = partUnit(p) || 'ชิ้น';
  return (pk && pk.per > 0 ? '<b>' + esc(fmtQ(pk.per)) + '</b> ' + esc(u) + '/แพ็ค <span class="small muted">' + (pk.src === 'edit' ? 'แก้โดย ' + esc(pk.by || '') : 'จากนับสต๊อก') + '</span>'
    : '<span class="muted">' + (RF.data || !apiUrl() ? 'ยังไม่ตั้ง' : 'กำลังโหลด…') + '</span>') +
    (apiUrl() ? ' <button class="copy" id="dPackEd">✏️ แก้</button>' : '');
}
function bindDPack(p) {
  if (!$('dPackEd')) return;
  $('dPackEd').onclick = function () {
    var pk = RF.data && RF.data.packs && RF.data.packs[p.code];
    $('dPack').innerHTML = '<div class="ck-ngrow"><input id="dPackIn" type="number" inputmode="decimal" min="0" step="any" placeholder="ชิ้น/แพ็ค" value="' + (pk && pk.per > 0 ? esc(fmtQ(pk.per)) : '') + '">' +
      '<button class="btn primary" id="dPackOk">บันทึก</button><button class="btn" id="dPackNo">ยกเลิก</button></div><div id="dPackMsg" class="small"></div>';
    $('dPackIn').focus();
    $('dPackNo').onclick = function () { $('dPack').innerHTML = dPackHtml(p); bindDPack(p); };
    var save = function () {
      var v = Number($('dPackIn').value), btn = $('dPackOk');
      if (!(v > 0)) { $('dPackMsg').innerHTML = '<span style="color:var(--red)">Packing ต้องมากกว่า 0</span>'; return; }
      btn.disabled = true;
      api('setPack', userName(), p.code, v).then(function (packs) {
        PACK_SET = { at: Date.now(), packs: packs }; if (RF.data) { RF.data.packs = packs; saveRefillCache(); }
        if ($('dPack')) { $('dPack').innerHTML = dPackHtml(p); bindDPack(p); }
        toast('📦 Packing ' + p.code + ' = ' + fmtQ(v));
      }, function (e) { btn.disabled = false; $('dPackMsg').innerHTML = '<span style="color:var(--red)">บันทึกไม่ได้: ' + esc(e.network ? 'ไม่มีเน็ต' : e.message) + '</span>'; });
    };
    $('dPackOk').onclick = save;
    $('dPackIn').onkeydown = function (e) { if (e.key === 'Enter') { e.preventDefault(); save(); } };
  };
}
// ---------- 📍 เลือกช่องให้ Part (จากหน้ารายละเอียด) → ไปยืนยันในเมนู ⚙ ----------
function openSlotPicker(p) {
  var empty = ALL_LOCS.filter(function (l) { return !byLoc[l]; });
  var rows = rackFramed(function (lv, c, loc) { var q = byLoc[loc]; return { cls: (q ? lnCls(q) : 'free') + (loc === p.loc ? ' on' : ''), attr: ' data-pick="' + loc + '" title="' + loc + '"' }; }, { cls: 'pick' });
  openModal('<h3>📍 เลือกช่องให้ ' + esc(p.code) + '</h3>' +
    '<div class="small muted" style="margin-bottom:8px">' + esc(p.name) + ' · ตอนนี้: <b>' + esc(p.loc || 'รอจัดพื้นที่') + '</b></div>' +
    '<label class="small muted">พิมพ์ช่อง</label>' +
    '<div class="ck-ngrow"><input id="pkLoc" type="text" autocapitalize="characters" autocomplete="off" placeholder="เช่น L3-07"><button class="btn primary" id="pkGo">เลือก</button></div>' +
    '<div class="small" style="margin:10px 0 4px"><b>⬜ ช่องว่าง (' + empty.length + ')</b>' + (empty.length ? '' : ' <span class="muted">— ไม่มีช่องว่าง เลือกช่องที่มีของได้ (Part เดิมจะสลับ / ไปรอจัดพื้นที่)</span>') + '</div>' +
    (empty.length ? '<div class="pk-free">' + empty.map(function (l) { return '<button class="btn sm" data-pick="' + l + '">' + esc(l.replace(/^H9-/, '')) + '</button>'; }).join('') + '</div>' : '') +
    '<div class="small" style="margin:10px 0 4px"><b>หรือแตะในผัง</b> <span class="muted">(ขาว = ว่าง · สี = มี Part)</span></div>' +
    rows +
    '<div id="pkInfo" class="small"></div>' +
    '<div class="actions"><button class="btn" id="pkClose">ยกเลิก</button></div>');
  function go(loc) {
    if (!locExists(loc)) { toast('ไม่มีช่องนี้ในผัง (เช่น L3-07)', 2500); return; }
    if (loc === p.loc) { toast('Part นี้อยู่ช่องนี้อยู่แล้ว', 2000); return; }
    closeModal(); openSettings({ loc: loc, code: p.code });
  }
  $('pkClose').onclick = closeModal;
  $('pkGo').onclick = function () { go(normLoc($('pkLoc').value)); };
  $('pkLoc').onkeydown = function (e) { if (e.key === 'Enter') { e.preventDefault(); go(normLoc(this.value)); } };
  Array.prototype.forEach.call(document.querySelectorAll('[data-pick]'), function (b) {
    b.onclick = function () { go(b.getAttribute('data-pick')); };
  });
}

// ยอดบนผัง: 📦 ยอดนับล่าสุด + คงเหลือตอนนี้ (นับ + Workshop − ใช้จริง + เติม) จากหน้าเติมพาร์ท
var LIVE = { key: '', map: null };
function liveStock() {
  if (!RF.data || !BC.jobs || !WHB) return null;
  var key = [RF.at, BC.at, KD.snap, Object.keys(WSB).length, (RF.data.moves || []).length, WHB.at].join('|');
  if (LIVE.key !== key) { var m = {}; refillRows().forEach(function (r) { m[r.code] = r; }); LIVE = { key: key, map: m, tried: LIVE.tried }; }
  return LIVE.map;
}
function mapQtyHtml(loc, p) {
  var cnt = locStockOf(loc, p.code), L = liveStock(), r = L && L[p.code];
  if (!cnt && !r) return '';
  var u = esc((cnt && cnt.unit) || (r && r.unit) || '');
  return '<div class="q">' + (cnt ? '<span class="q-cnt">📦 นับ ' + fmtQ(cnt.qty) + '</span>' : '') +
    (r ? '<span class="q-live ' + r.st + '">คงเหลือ <b>' + fmtQ(r.onhand) + '</b>' + (r.locs.length > 1 ? ' <small>(รวม ' + r.locs.length + ' ช่อง)</small>' : '') + '</span>' : '') + ' ' + u + '</div>';
}
function renderMap() {
  if (apiUrl() && !RF.loading && (!RF.data || !BC.at || Date.now() - (RF.at || 0) > 120000) && Date.now() - (LIVE.tried || 0) > 60000) { LIVE.tried = Date.now(); setTimeout(function () { loadRefill(true); }, 0); }
  var lv = S.mapLv, n = LEVELS[lv] || 0, slots = '';
  for (var c = 1; c <= n; c++) {
    var loc = 'H9-L' + lv + '-' + ('0' + c).slice(-2), p = byLoc[loc];
    slots += p
      ? '<button class="slot ' + lnCls(p) + (loc === S.mark ? ' on' : '') + (slotMix(loc) ? ' mix' : '') + '" data-i="' + p.i + '" id="s-' + loc + '"><div class="no">' + esc(p.short) + mixBadge(loc) + '</div><div class="c">' + esc(p.code) + '</div><div class="n">' + esc(p.name) + '</div>' + mapQtyHtml(loc, p) + '</button>'
      : '<div class="slot empty"><div class="no">' + esc(loc.replace(/^H9-/, '')) + '</div><div class="n">ว่าง</div></div>';
  }
  var waiting = PARTS.filter(function (p) { return !p.loc; }).length;
  $('main').innerHTML = summaryHtml() +
    '<div class="legend"><span><i style="background:var(--l4)"></i>Line 4</span><span><i style="background:var(--l5)"></i>Line 5</span><span><i style="background:var(--l1)"></i>Line 1</span>' +
      '<span>· แตะแถวในผังเพื่อเลือกชั้น</span></div>' +
    rackHtml(S.mark, true) +
    '<div class="lv-pick">' + LV_LIST.map(function (l) { return '<button data-pl="' + l + '" class="' + (l === lv ? 'active' : '') + '">L' + l + '</button>'; }).join('') + '</div>' +
    '<div class="count"><span>ชั้น L' + lv + ' · ' + n + ' ช่อง</span>' + (waiting ? '<a href="#" id="waitLink">รอจัดพื้นที่ ' + waiting + ' รายการ ›</a>' : '') + '</div>' +
    '<div class="slots">' + slots + '</div>' + noPackHtml();
  function showWaiting(e) { e.preventDefault(); S.q = 'รอจัดพื้นที่'; S.scan = null; S.line = 'all'; S.grp = 'all'; setTab('search'); }
  if ($('waitLink')) $('waitLink').onclick = showWaiting;
  if ($('waitTile')) $('waitTile').onclick = showWaiting;
  if ($('sumBox')) $('sumBox').ontoggle = function () { store('h9pl_sum', this.open ? '1' : '0'); };
  function pick(l) { S.mapLv = l; renderMap(); }
  Array.prototype.forEach.call(document.querySelectorAll('[data-pl]'), function (b) { b.onclick = function () { pick(+b.getAttribute('data-pl')); }; });
  Array.prototype.forEach.call(document.querySelectorAll('[data-lv]'), function (b) { b.onclick = function () { pick(+b.getAttribute('data-lv')); }; });
  Array.prototype.forEach.call(document.querySelectorAll('.slot[data-i]'), function (b) { b.onclick = function () { showDetail(PARTS[+b.getAttribute('data-i')]); }; });
  Array.prototype.forEach.call(document.querySelectorAll('[data-npk]'), function (b) { b.onclick = function () { showDetail(PARTS[+b.getAttribute('data-npk')]); }; });
}
// ท้ายหน้าผัง: Part ในชั้นวางที่ยังไม่มี Packing std (แตะ → หน้ารายละเอียด กด ✏️ แก้ ได้เลย)
function noPackHtml() {
  if (!apiUrl()) return '';
  if (!RF.data) return '<div class="npk"><div class="npk-h">📦 Part ที่ยังไม่มี Packing std</div><div class="small muted">' + (RF.loading ? '⏳ กำลังโหลด…' : 'ยังไม่มีข้อมูล') + '</div></div>';
  var pk = RF.data.packs || {}, line = S.npkLine || 'all';
  var all = PARTS.filter(function (p) { return p.loc && !(pk[p.code] && pk[p.code].per > 0); });
  var lines = {}; all.forEach(function (p) { lines[p.line] = (lines[p.line] || 0) + 1; });
  var list = all.filter(function (p) { return line === 'all' || String(p.line) === line; }).sort(function (a, b) { return locOrder(a, b); });
  return '<details class="npk" data-k="npk"' + detOpen('npk', true) + '><summary class="npk-h">📦 Part ที่ยังไม่มี Packing std <b>' + all.length + '</b> / ' + PARTS.filter(function (p) { return p.loc; }).length + ' ช่อง</summary>' +
    (all.length ? '<div class="filters">' + [['all', 'ทุก Line ' + all.length]].concat(Object.keys(lines).sort().map(function (l) { return [l, 'Line ' + l + ' ' + lines[l]]; })).map(function (c) {
      return '<button class="fchip' + (line === c[0] ? ' active' : '') + '" data-npkl="' + esc(c[0]) + '">' + esc(c[1]) + '</button>'; }).join('') + '</div>' +
      '<div class="small muted">แตะรายการ → กด ✏️ แก้ ที่แถว Packing std</div>' +
      '<div class="npk-list">' + list.map(function (p) {
        return '<button class="npk-i" data-npk="' + p.i + '"><span class="pk-loc">' + esc(shortLoc(p.loc)) + '</span><b>' + esc(p.code) + '</b>' + (p.spec ? ' <span class="npk-sp">' + esc(p.spec) + '</span>' : '') + '<span class="small">' + esc(p.name) + '</span></button>';
      }).join('') + '</div>'
    : '<div class="small muted">🎉 ทุกช่องมี Packing std แล้ว</div>') + '</details>';
}
document.addEventListener('click', function (e) {
  var b = e.target.closest && e.target.closest('[data-npkl]'); if (!b) return;
  S.npkLine = b.getAttribute('data-npkl'); var y = window.scrollY; renderMap(); window.scrollTo(0, y);
});
// สรุป: จำนวนช่อง / Part ทั้งหมด และแยกตาม Line · ชั้น · กลุ่ม (คำนวณจาก js/data.js ทุกครั้ง)
function summaryHtml() {
  var slots = 0, used = 0, withLoc = 0, waiting = 0, byLine = {}, byGrp = {};
  LV_LIST.forEach(function (l) { slots += LEVELS[l]; });
  PARTS.forEach(function (p) {
    var k = p.line, x = byLine[k] = byLine[k] || [0, 0], g = byGrp[p.grp] = byGrp[p.grp] || [0, 0];
    x[0]++; g[0]++;
    if (p.loc) { withLoc++; x[1]++; g[1]++; } else waiting++;
  });
  used = Object.keys(byLoc).length;
  function tile(n, label, cls, id) {
    return '<div class="tile' + (cls ? ' ' + cls : '') + '"' + (id ? ' id="' + id + '" role="button"' : '') + '><b>' + n + '</b><span>' + label + '</span></div>';
  }
  function row(cells, head) { var t = head ? 'th' : 'td'; return '<tr>' + cells.map(function (c) { return '<' + t + '>' + c + '</' + t + '>'; }).join('') + '</tr>'; }
  var lines = Object.keys(byLine).sort(function (a, b) { return LINES.indexOf(+a) - LINES.indexOf(+b); });
  var lvRows = LV_LIST.map(function (l) {
    var u = 0; for (var c = 1; c <= LEVELS[l]; c++) if (byLoc['H9-L' + l + '-' + ('0' + c).slice(-2)]) u++;
    return row(['L' + l, LEVELS[l], u, LEVELS[l] - u]);
  });
  var open = store('h9pl_sum') === '1';
  return '<details class="sum" id="sumBox" data-k="sum"' + (open ? ' open' : '') + '><summary>' +
      '<div class="tiles">' + tile(slots, 'ช่องทั้งหมด') + tile(used, 'ช่องที่มี Part') + tile(slots - used, 'ช่องว่าง', slots - used ? 'warn' : '') +
        tile(PARTS.length, 'Part ทั้งหมด') + tile(withLoc, 'มี Location') + tile(waiting, 'รอจัดพื้นที่ ›', waiting ? 'warn' : '', 'waitTile') + '</div>' +
      '<div class="sum-more">📊 ดูสรุปแยก Line / ชั้น / กลุ่ม</div></summary>' +
    '<h4>แยกตาม Line ผลิต</h4><table>' + row(['Line', 'Part', 'มี Location', 'รอจัดพื้นที่'], true) +
      lines.map(function (k) { return row(['<span class="tag ln' + esc(k) + '">Line ' + esc(k) + '</span>', byLine[k][0], byLine[k][1], byLine[k][0] - byLine[k][1]]); }).join('') +
      row(['<b>รวม</b>', '<b>' + PARTS.length + '</b>', '<b>' + withLoc + '</b>', '<b>' + waiting + '</b>']) + '</table>' +
    '<h4>แยกตามชั้น</h4><table>' + row(['ชั้น', 'ช่อง', 'มี Part', 'ว่าง'], true) + lvRows.join('') +
      row(['<b>รวม</b>', '<b>' + slots + '</b>', '<b>' + used + '</b>', '<b>' + (slots - used) + '</b>']) + '</table>' +
    '<h4>แยกตามกลุ่ม Part</h4><table>' + row(['กลุ่ม', 'Part', 'มี Location', 'รอจัดพื้นที่'], true) +
      Object.keys(byGrp).sort().map(function (g) { return row([esc(g), byGrp[g][0], byGrp[g][1], byGrp[g][0] - byGrp[g][1]]); }).join('') + '</table>' +
    '</details>';
}
function scrollToSlot() {
  setTimeout(function () { var el = S.mark && $('s-' + S.mark); if (el) el.scrollIntoView({ block: 'center', behavior: 'smooth' }); }, 60);
}

// ======================= ไล่เช็ค Part ↔ Location =======================
// ป้าย Location ไม่มี QR → สแกนป้าย Part → แอปบอกว่า "ควรอยู่ช่องไหน" → ดูช่องจริงแล้วยืนยัน
// แต่ละช่องมีป้าย 2 ด้าน (หน้า / หลัง) → ต้องยืนยันครบทั้ง 2 ด้าน ช่องนั้นถึงนับว่าเช็คเสร็จ
// เก็บในเครื่อง (localStorage): rec[loc] = { f: {st, at, found, text}, b: {...} }  (f = ด้านหน้า, b = ด้านหลัง)
var SIDES = [['f', 'ด้านหน้า'], ['b', 'ด้านหลัง']];
var CK = (function () {
  try { var d = JSON.parse(store('h9pl_check3') || 'null'); if (d && d.rec) return d; } catch (e) { /* ข้อมูลเสีย → เริ่มใหม่ */ }
  return { rec: {}, pend: null, last: null };
})();
var ALL_LOCS = [];
Object.keys(LEVELS).map(Number).sort(function (a, b) { return a - b; }).forEach(function (l) {
  for (var c = 1; c <= LEVELS[l]; c++) ALL_LOCS.push('H9-L' + l + '-' + ('0' + c).slice(-2));
});
var CK_LBL = { ok: '✅ ตรง', ng: '❌ ไม่ตรง', empty: '⬜ ช่องว่าง', half: '½ เช็คแล้ว 1 ด้าน' };
var SIDE_LBL = { ok: '✅ ตรง', ng: '❌ ไม่ตรง', empty: '⬜ ว่าง' };
function saveCheck() { store('h9pl_check3', JSON.stringify(CK)); }
function locExists(l) { var m = l && l.match(/^H9-L(\d+)-(\d+)$/); return !!(m && LEVELS[+m[1]] && +m[2] <= LEVELS[+m[1]]); }
function shortLoc(l) { return String(l || '').replace(/^H9-/, ''); }
// ผลรวมของช่อง: ไม่ตรง (ด้านใดด้านหนึ่ง) > ว่าง > ครบ 2 ด้านตรง = ตรง · มีด้านเดียว = half
function locStatus(loc) {
  var r = CK.rec[loc]; if (!r || (!r.f && !r.b)) return '';
  var s = [r.f && r.f.st, r.b && r.b.st];
  if (s.indexOf('ng') >= 0) return 'ng';
  if (!r.f || !r.b) return 'half';
  if (s.indexOf('empty') >= 0) return 'empty';
  return 'ok';
}
function lastAt(loc) { var r = CK.rec[loc] || {}; return Math.max(r.f ? r.f.at : 0, r.b ? r.b.at : 0); }
function ckStats() {
  var st = { ok: 0, ng: 0, empty: 0, half: 0, done: 0 };
  ALL_LOCS.forEach(function (l) {
    var s = locStatus(l); if (!s) return;
    st[s]++;
    var r = CK.rec[l]; if (r.f && r.b) st.done++;
  });
  return st;
}

// สแกน/พิมพ์ 1 ครั้ง → คืน class ไฟกระพริบในกล้อง (ok / err / loc)
function checkScan(text) {
  if (ckMode() === 'slot') return slotScan(text);
  text = String(text || '').trim(); if (!text) return '';
  // พิมพ์ Location เอง (เช่น L3-05) → เปิดช่องนั้นให้ยืนยันด้วยตา
  var lq = text.match(/#q=([^&\s]+)/), raw = text;
  if (lq) { try { raw = decodeURIComponent(lq[1]); } catch (e) { raw = lq[1]; } }
  var l = normLoc(raw);
  if (locExists(l)) { openLoc(l); beep(true); return 'loc'; }
  var r = resolveScan(text);
  if (!r) { CK.pend = null; CK.last = { type: 'unk', text: text }; saveCheck(); beep(false); return 'err'; }
  var cand = r.parts.filter(function (p) { return p.loc; });
  if (!cand.length) {
    CK.pend = null; CK.last = { type: 'wait', text: text, parts: r.parts.map(function (p) { return p.i; }) }; saveCheck(); beep(false); return 'err';
  }
  CK.pend = { text: text.slice(0, 120), cand: cand.map(function (p) { return p.i; }), ng: '' };
  CK.last = null; saveCheck(); beep(true);
  return 'loc';
}
// เลือกช่องเอง (แตะผัง / รายการ / พิมพ์ Location) → ยืนยันด้วยตาโดยไม่ต้องสแกน
function openLoc(loc) {
  var p = byLoc[loc];
  CK.pend = p ? { text: '', cand: [p.i], ng: '', manual: true } : null;
  CK.last = p ? null : { type: 'noloc', loc: loc };
  saveCheck();
}
// ยืนยัน 1 ด้าน · ครบ 2 ด้านแล้วปิดการ์ด แสดงผลรวม
function confirmSide(loc, side, st, found) {
  var pend = CK.pend || {};
  var r = CK.rec[loc] = CK.rec[loc] || {};
  r[side] = { st: st, at: Date.now(), text: pend.text || '', found: found || '', by: userName() };
  if (CK.pend) CK.pend.ng = '';
  if (r.f && r.b) { CK.pend = null; CK.last = { type: 'res', loc: loc }; }
  saveCheck();
  beep(st === 'ok');
}

function sideRow(p, side, label, manual) {
  var r = (CK.rec[p.loc] || {})[side], P = CK.pend || {}, key = p.loc + '|' + side, L = esc(p.loc);
  if (P.ng === key) {
    return '<div class="ck-side ng-open"><div class="sn">' + label + '</div>' +
      '<div class="ck-ng"><div class="small">' + label + ': พบ Part นี้อยู่ที่ช่องไหน? (ไม่ทราบ กด "ไม่ระบุ")</div>' +
        '<div class="ck-ngrow"><input id="ckFound" type="text" autocapitalize="characters" autocomplete="off" placeholder="เช่น L3-07">' +
        '<button class="btn primary" data-ckact="saveng" data-loc="' + L + '" data-side="' + side + '">บันทึก</button></div>' +
        '<div class="actions"><button class="btn" data-ckact="saveng0" data-loc="' + L + '" data-side="' + side + '">ไม่ระบุ</button>' +
        '<button class="btn" data-ckact="cancelng">ยกเลิก</button></div></div></div>';
  }
  return '<div class="ck-side' + (r ? ' done ' + r.st : '') + '"><div class="sn">' + label +
      (r ? ' <span class="ck-chip ' + r.st + '">' + SIDE_LBL[r.st] + (r.st === 'ng' && r.found ? ' → ' + esc(shortLoc(r.found)) : '') + '</span>' : ' <span class="todo">ยังไม่ยืนยัน</span>') + '</div>' +
    '<div class="ck-btns2"><button class="btn ck-yes" data-ckact="ok" data-loc="' + L + '" data-side="' + side + '">✅ ตรง</button>' +
      '<button class="btn ck-no" data-ckact="ng" data-loc="' + L + '" data-side="' + side + '">❌ ไม่ตรง</button>' +
      (manual ? '<button class="btn ck-empty" data-ckact="empty" data-loc="' + L + '" data-side="' + side + '">⬜</button>' : '') + '</div></div>';
}
function ckPendHtml() {
  var P = CK.pend;
  if (!P) return ckLastHtml();
  return P.cand.map(function (i) {
    var p = PARTS[i];
    return '<div class="ck-pend ' + lnCls(p) + '">' +
      '<div class="pp">📦 <b>' + esc(p.code) + '</b> · ' + esc(p.name) + (p.spec ? ' <span class="muted">(' + esc(p.spec) + ')</span>' : '') + '</div>' +
      '<div class="lbl">' + (P.manual ? 'ช่องนี้ควรมี Part ข้างบน' : 'ควรอยู่ที่') + '</div>' +
      '<div class="big">' + esc(p.loc) + '</div>' +
      '<div class="sub">ชั้น L' + p.lv + ' · ช่องที่ ' + p.col + ' · Line ' + esc(p.line) + '</div>' +
      SIDES.map(function (s) { return sideRow(p, s[0], s[1], P.manual); }).join('') +
      '</div>';
  }).join('') + (P.cand.length > 1 ? '<div class="small muted center">Spec นี้มีหลายรหัส — ยืนยันเฉพาะช่องที่ตรงกับของจริง</div>' : '');
}
function ckLastHtml() {
  var L = CK.last;
  if (!L) return '<div class="ck-res idle"><div class="h">📦 สแกนป้าย Part</div>แอปจะบอกว่า Part ควรอยู่ช่องไหน → ดูช่องจริง แล้วยืนยัน<b> ด้านหน้า</b> และ<b> ด้านหลัง</b></div>';
  if (L.type === 'unk') return '<div class="ck-res err"><div class="h">❓ ไม่พบ Part นี้ในรายการ</div>สแกนได้: <b>' + esc(L.text) + '</b></div>' + newPartBtn(L.text);
  if (L.type === 'noloc') return '<div class="ck-res warn"><div class="h">' + esc(L.loc) + '</div>ช่องนี้ไม่มี Part ในรายการ</div>';
  if (L.type === 'wait') return '<div class="ck-res warn"><div class="h">⏳ Part นี้ยังรอจัดพื้นที่</div>' +
    L.parts.map(function (i) { return '<b>' + esc(PARTS[i].code) + '</b> · ' + esc(PARTS[i].name); }).join('<br>') + '<br>ยังไม่มี Location ในรายการ</div>';
  var r = CK.rec[L.loc], p = byLoc[L.loc], st = locStatus(L.loc); if (!r) return '';
  var who = p ? esc(p.code) + ' · ' + esc(p.name) : '';
  var sides = SIDES.map(function (s) {
    var x = r[s[0]]; return s[1] + ' ' + (x ? SIDE_LBL[x.st] + (x.st === 'ng' ? ' (พบที่ ' + esc(x.found || 'ไม่ระบุ') + ')' : '') : '-');
  }).join(' · ');
  var cls = st === 'ok' ? 'ok' : st === 'ng' ? 'err' : 'warn';
  return '<div class="ck-res ' + cls + '"><div class="h">' + CK_LBL[st] + ' ครบ 2 ด้าน</div>' + esc(L.loc) + ' · ' + who +
    '<div class="small">' + sides + '</div><div class="small">สแกน Part ถัดไปได้เลย</div></div>';
}
function ckSummaryHtml() {
  var st = ckStats();
  return '<div class="center small muted">' + (ckMode() === 'slot' ? 'เช็คแล้ว ' : 'ครบ 2 ด้าน ') + st.done + '/' + ALL_LOCS.length + ' · ✅ ' + st.ok + ' · ❌ ' + st.ng + ' · ⬜ ' + st.empty + ' · ½ ' + st.half + '</div>';
}
// ======== 📍 โหมดไล่ตามช่อง: เลือกช่อง → สแกน Part ที่อยู่ในช่อง → แอปเทียบว่าตรงกับ Location หรือไม่ ========
// CK.mode = 'part' (สแกน Part → ดูช่อง) | 'slot' (ไล่ตามช่อง) · CK.cur = ช่องที่กำลังเช็ค · CK.side = ด้านที่กำลังเช็ค · CK.auto = ตรงแล้วไปช่องถัดไปเอง
function ckMode() { return CK.mode === 'slot' ? 'slot' : 'part'; }
function ckSide() { return CK.side === 'b' ? 'b' : 'f'; }
function slotList() { return ALL_LOCS.filter(function (l) { return byLoc[l]; }); }
function slotStep(loc, d) { var a = slotList(), i = a.indexOf(loc); return a[Math.max(0, Math.min(a.length - 1, (i < 0 ? 0 : i + d)))] || ''; }
function firstTodo() { var a = slotList(); for (var i = 0; i < a.length; i++) { var r = CK.rec[a[i]]; if (!r || !r.f || !r.b) return a[i]; } return a[0] || ''; }
function setSlot(loc) { CK.cur = loc; CK.last = { type: 'slotgo', loc: loc }; saveCheck(); }
// โหมดไล่ตามช่องไม่แยกหน้า/หลัง: เช็คครั้งเดียวนับครบทั้ง 2 ด้าน
function recSlot(loc, rec) {
  var r = CK.rec[loc] = CK.rec[loc] || {};
  rec.at = Date.now(); rec.by = userName(); r.f = rec; r.b = JSON.parse(JSON.stringify(rec)); saveCheck();
}
// สแกน / พิมพ์ ในโหมดไล่ตามช่อง → คืน class ไฟกระพริบในกล้อง
function slotScan(text) {
  text = String(text || '').trim(); if (!text) return '';
  var lq = text.match(/#q=([^&\s]+)/), raw = text;
  if (lq) { try { raw = decodeURIComponent(lq[1]); } catch (e) { raw = lq[1]; } }
  var l = normLoc(raw);
  if (locExists(l)) { setSlot(l); beep(true); return 'loc'; }                 // พิมพ์ Location = เปลี่ยนช่อง
  if (!CK.cur) setSlot(firstTodo());
  var loc = CK.cur, exp = byLoc[loc], r = resolveScan(text);
  if (!r) { CK.last = { type: 'unk', text: text }; saveCheck(); beep(false); return 'err'; }
  if (exp && r.parts.indexOf(exp) >= 0) {
    recSlot(loc, { st: 'ok', text: text.slice(0, 120), found: '' });
    var nx = CK.auto !== false ? slotStep(loc, 1) : loc;
    CK.last = { type: 'slotok', loc: loc, next: nx !== loc ? nx : '' };
    if (CK.auto !== false && nx !== loc) CK.cur = nx;
    saveCheck(); beep(true); return 'ok';
  }
  var got = r.parts[0];
  recSlot(loc, { st: 'ng', text: text.slice(0, 120), found: '', gotCode: got.code });
  CK.last = { type: 'slotng', loc: loc, got: r.parts.map(function (p) { return p.i; }) };
  saveCheck(); beep(false); return 'err';
}
// การ์ดเทียบ: ควรมี (ตาม Location) ↔ เจอในช่องจริง แยกด้านหน้า / ด้านหลัง (แสดงจากผลที่บันทึก — ไม่หายเมื่อเปิดหน้าใหม่)
function slotCompareHtml(loc, exp, r) {
  var should = '<div class="cmp-row"><div class="cmp-k">ควรมี<br><span class="muted">(ตาม Location)</span></div><div class="cmp-v">' +
    (exp ? '<b>' + esc(exp.code) + '</b> · ' + esc(exp.name) + (exp.spec ? ' <span class="muted">(' + esc(exp.spec) + ')</span>' : '') : '<b>ไม่มี Part ในระบบ</b>') + '</div></div>';
  var sides = [[r.f || r.b]].map(function (sd) {
    var x = sd[0], got = x && x.gotCode && byCode[x.gotCode] ? byCode[x.gotCode][0] : null, v, cls;
    if (!x) { cls = 'todo'; v = '<span class="muted">ยังไม่เช็ค — สแกนป้าย Part ในช่อง</span>'; }
    else if (x.st === 'ok') { cls = 'ok'; v = '<b>✅ ตรง</b> · เจอ ' + esc(exp ? exp.code : '') + (x.text ? '' : ' <span class="muted">(ยืนยันด้วยตา)</span>'); }
    else if (x.st === 'empty') { cls = 'empty'; v = '<b>⬜ ช่องว่าง</b> · ไม่เจอของ'; }
    else {
      cls = 'ng';
      v = '<b>❌ ไม่ตรง</b> · เจอ <b>' + esc(x.gotCode || x.text || '?') + '</b>' + (got ? ' · ' + esc(got.name) +
        '<div class="small">→ Part นี้ควรอยู่ที่ <b>' + esc(got.loc || 'รอจัดพื้นที่') + '</b></div>' : '') +
        (got ? '<button class="btn sm cmp-fix" data-ckact="slotfix" data-code="' + esc(got.code) + '">✏️ แก้ข้อมูล: ให้ช่องนี้เป็น ' + esc(got.code) + '</button>' : '');
    }
    return '<div class="cmp-row ' + cls + '"><div class="cmp-k">เจอจริง<br><span class="muted">(ในช่อง)</span></div><div class="cmp-v">' + v + '</div></div>';
  }).join('');
  return '<div class="cmp">' + should + sides + '</div>';
}
function slotHtml(inCam) {
  if (!CK.cur) CK.cur = firstTodo();
  var loc = CK.cur, exp = byLoc[loc], r = CK.rec[loc] || {};
  var card = '<div class="ck-pend slot ' + (exp ? lnCls(exp) : '') + '">' +
    '<div class="lbl">ช่องที่กำลังเช็ค</div>' +
    '<div class="big">' + esc(loc) + '</div>' +
    slotCompareHtml(loc, exp, r) +
    '<div class="ck-btns2"><button class="btn" data-ckact="slotprev">◀ ก่อนหน้า</button>' +
      '<button class="btn ck-empty" data-ckact="slotempty">⬜ ว่าง</button>' +
      '<button class="btn" data-ckact="slotnext">ถัดไป ▶</button></div>' +
    (inCam ? '' : '<div class="actions"><button class="btn ck-yes" data-ckact="slotcam">📷 ยิง QR ยืนยัน</button></div>' +
      '<div class="small center muted">หรือพิมพ์รหัส Part ในช่องด้านบน (มีรายการแนะนำ)</div>') +
    '</div>';
  var L = CK.last, res = '';
  if (L && L.type === 'slotok') res = '<div class="ck-res ok"><div class="h">✅ ตรง Location</div>' + esc(L.loc) + (L.next ? '<div class="small">→ ไปช่อง ' + esc(L.next) + ' แล้ว สแกนต่อได้เลย</div>' : '') + '</div>';
  else if (L && L.type === 'slotng') res = '<div class="ck-res err"><div class="h">❌ ไม่ตรง Location</div>' +
    L.got.map(function (i) { var p = PARTS[i]; return 'เจอ <b>' + esc(p.code) + '</b> · ' + esc(p.name) + '<br>→ ควรอยู่ที่ <b>' + esc(p.loc || 'รอจัดพื้นที่') + '</b>'; }).join('<hr>') +
    '<div class="exp">ช่อง ' + esc(L.loc) + ' ควรมี: ' + (byLoc[L.loc] ? '<b>' + esc(byLoc[L.loc].code) + '</b> · ' + esc(byLoc[L.loc].name) : 'ไม่มี Part') + '</div></div>';
  else if (L && L.type === 'unk') res = '<div class="ck-res err"><div class="h">❓ ไม่พบ Part นี้ในรายการ</div>สแกนได้: <b>' + esc(L.text) + '</b></div>' + newPartBtn(L.text);
  else if (L && L.type === 'slotempty') res = '<div class="ck-res warn"><div class="h">⬜ บันทึก: ช่องว่าง</div>' + esc(L.loc) + '</div>';
  else res = '<div class="small muted center" style="margin:-4px 0 10px">📍 สแกนป้าย Part ที่อยู่ในช่องนี้ — ตรงแล้วไปช่องถัดไปเอง</div>';
  return card + res +
    (inCam ? '' : '<label class="small muted ck-auto"><input type="checkbox" id="ckAuto"' + (CK.auto !== false ? ' checked' : '') + '> ตรงแล้วไปช่องถัดไปอัตโนมัติ</label>');
}
function ckCamStatus() { return (ckMode() === 'slot' ? slotHtml(true) : ckPendHtml()) + ckSummaryHtml(); }
function refreshCheck() {
  if ($('camStatus')) $('camStatus').innerHTML = ckCamStatus();
  else if (S.tab === 'check') renderCheck();
}
// ปุ่มในการ์ด (ทั้งในหน้าแท็บ และใต้กล้อง) — ใช้ตัวจับคลิกตัวเดียว
document.addEventListener('click', function (e) {
  var b = e.target.closest && e.target.closest('[data-ckact]'); if (!b) return;
  var act = b.getAttribute('data-ckact'), loc = b.getAttribute('data-loc'), side = b.getAttribute('data-side');
  if (act === 'side') { CK.side = side; CK.last = null; saveCheck(); }
  else if (act === 'slotfix') { if ($('camStatus')) closeModal(); openSettings({ loc: CK.cur, code: b.getAttribute('data-code') }); return; }
  else if (act === 'slotprev') setSlot(slotStep(CK.cur, -1));
  else if (act === 'slotnext') setSlot(slotStep(CK.cur, 1));
  else if (act === 'slotempty') { recSlot(CK.cur, { st: 'empty', text: '', found: '' }); CK.last = { type: 'slotempty', loc: CK.cur }; saveCheck(); }
  else if (act === 'slotcam') { if ($('ckCam')) $('ckCam').click(); return; }
  else if (act === 'slotok') {
    var cl = CK.cur; recSlot(cl, { st: 'ok', text: '', found: '' }); beep(true);
    var nx = CK.auto !== false ? slotStep(cl, 1) : cl;
    CK.last = { type: 'slotok', loc: cl, next: nx !== cl ? nx : '' }; if (nx !== cl) CK.cur = nx; saveCheck();
  }
  else if (act === 'ok') confirmSide(loc, side, 'ok');
  else if (act === 'empty') confirmSide(loc, side, 'empty');
  else if (act === 'ng') { CK.pend.ng = loc + '|' + side; saveCheck(); refreshCheck(); setTimeout(function () { if ($('ckFound')) $('ckFound').focus(); }, 30); return; }
  else if (act === 'cancelng') { CK.pend.ng = ''; saveCheck(); }
  else if (act === 'saveng' || act === 'saveng0') {
    var v = act === 'saveng' && $('ckFound') ? $('ckFound').value.trim() : '';
    var nl = normLoc(v);
    if (v && !locExists(nl)) { toast('รูปแบบช่องไม่ถูกต้อง เช่น L3-07', 2500); return; }
    confirmSide(loc, side, 'ng', nl);
  }
  refreshCheck();
});
document.addEventListener('keydown', function (e) {
  if (e.key === 'Enter' && e.target && e.target.id === 'ckFound') {
    e.preventDefault(); var b = document.querySelector('[data-ckact="saveng"]'); if (b) b.click();
  }
});

function ckRackHtml() {
  var cur = ckMode() === 'slot' ? CK.cur : CK.pend && CK.pend.cand.length === 1 ? PARTS[CK.pend.cand[0]].loc : '';
  return rackFramed(function (lv, c, loc) {
    var st = locStatus(loc), cls = !byLoc[loc] ? 'void' : st ? 'ck-' + st : '';
    return { cls: cls + (loc === cur ? ' on' : ''), attr: cls === 'void' ? '' : ' data-ck="' + loc + '"' };
  }, { cls: 'ck' });
}

function renderCheck() {
  var st = ckStats(), N = ALL_LOCS.length || 1, pct = Math.round(st.done * 100 / N);
  var f = S.ckf || 'ng';
  var list = f === 'todo'
    ? ALL_LOCS.filter(function (l) { var r = CK.rec[l]; return !r || !r.f || !r.b; })
        .sort(function (a, b) { return (lastAt(b) ? 1 : 0) - (lastAt(a) ? 1 : 0); })
    : ALL_LOCS.filter(function (l) { var s = locStatus(l); return s && (f === 'all' || s === 'ng' || s === 'empty'); })
        .sort(function (a, b) { return lastAt(b) - lastAt(a); });
  $('main').innerHTML =
    '<div class="ck-prog"><div class="ck-bar"><i class="ok" style="width:' + (st.ok * 100 / N) + '%"></i>' +
      '<i class="ng" style="width:' + (st.ng * 100 / N) + '%"></i><i class="empty" style="width:' + (st.empty * 100 / N) + '%"></i>' +
      '<i class="half" style="width:' + (st.half * 100 / N) + '%"></i></div>' +
      '<div class="ck-nums"><span>' + (ckMode() === 'slot' ? 'เช็คแล้ว' : 'ครบ 2 ด้าน') + ' <b>' + st.done + '</b>/' + ALL_LOCS.length + ' (' + pct + '%)</span>' +
      '<span>✅ ' + st.ok + '</span><span>❌ ' + st.ng + '</span><span>⬜ ' + st.empty + '</span><span>½ ' + st.half + '</span></div></div>' +
    '<div class="seg ck-modeseg"><button data-ckmode="part" class="' + (ckMode() === 'part' ? 'active' : '') + '">📦 สแกน Part → ดูช่อง</button>' +
      '<button data-ckmode="slot" class="' + (ckMode() === 'slot' ? 'active' : '') + '">📍 ไล่ตามช่อง</button></div>' +
    '<div class="search ck-search"><div class="search-wrap"><input id="ckq" type="text" enterkeyhint="go" autocomplete="off" autocapitalize="characters" spellcheck="false" placeholder="' +
      (ckMode() === 'slot' ? 'สแกน Part / พิมพ์ช่อง' : 'สแกน Part / พิมพ์รหัส') + '"></div>' +
      '<button class="scan-btn" id="ckCam">📷 สแกน</button></div>' +
    '<div class="np-sug ck-sug" id="ckSug"></div>' +
    (ckMode() === 'slot' ? slotHtml(false) : ckPendHtml()) +
    '<div class="legend"><span><i style="background:var(--green)"></i>ตรง 2 ด้าน</span><span><i style="background:#9fd9b4"></i>เช็ค 1 ด้าน</span>' +
      '<span><i style="background:var(--red)"></i>ไม่ตรง</span><span><i style="background:#f2b544"></i>ว่าง</span><span><i style="background:var(--line)"></i>ยังไม่เช็ค</span></div>' +
    ckRackHtml() +
    '<div class="filters">' +
      '<button class="fchip' + (f === 'ng' ? ' active' : '') + '" data-ckf="ng">❌ ไม่ตรง / ว่าง ' + (st.ng + st.empty) + '</button>' +
      '<button class="fchip' + (f === 'todo' ? ' active' : '') + '" data-ckf="todo">ยังไม่ครบ ' + (ALL_LOCS.length - st.done) + '</button>' +
      '<button class="fchip' + (f === 'all' ? ' active' : '') + '" data-ckf="all">ผลทั้งหมด</button></div>' +
    '<div id="ckList">' + (list.length ? list.slice(0, 150).map(ckRow).join('') : '<div class="msg idle">ไม่มีรายการ</div>') +
      (list.length > 150 ? '<div class="count">แสดง 150 รายการแรก จาก ' + list.length + '</div>' : '') + '</div>' +
    '<div class="actions"><button class="btn" id="ckCsv">⬇️ Export (Excel/CSV)</button><button class="btn" id="ckReset">🗑 เริ่มเช็คใหม่</button></div>';

  var q = $('ckq');
  function submit(v) { checkScan(v); renderCheck(); if ($('ckq')) $('ckq').focus(); }
  q.onkeydown = function (e) {
    if (e.key !== 'Enter') return;
    e.preventDefault(); var v = q.value.trim(); if (!v) return;
    submit(v);
  };
  // พิมพ์ไม่ครบก็ได้: แนะนำ Part (ในระบบก่อน · Part ที่ช่องนี้ควรมีขึ้นก่อน) หรือแนะนำช่อง
  q.oninput = function () {
    var v = q.value, box = $('ckSug'), html = '';
    var locs = suggestLocs(v);
    if (locs.length && /^\s*(H9-?)?L\d/i.test(v)) {
      html = locs.map(function (l) { var o = byLoc[l]; return '<button type="button" class="sug" data-cks="' + l + '"><b>' + esc(l.replace(/^H9-/, '')) + '</b> ' + (o ? '<span class="small muted">' + esc(o.code) + ' · ' + esc(o.name) + '</span>' : '<span class="small">⬜ ว่าง</span>') + '</button>'; }).join('');
    } else {
      html = suggestCheckParts(v).map(function (r) {
        var p = r.p, here = ckMode() === 'slot' && p && p.loc === CK.cur;
        return '<button type="button" class="sug' + (here ? ' here' : '') + '" data-cks="' + esc(r.code) + '"><b>' + esc(r.code) + '</b> · ' + esc(r.name) +
          (r.spec ? ' <span class="small muted">(' + esc(r.spec) + ')</span>' : '') +
          '<div class="small muted">' + (p ? (here ? '<b style="color:var(--green)">✔ Part ของช่องนี้</b>' : 'อยู่ที่ ' + esc(p.loc || 'รอจัดพื้นที่')) : esc(r.src) + ' · ไม่มีในระบบ') + '</div></button>';
      }).join('');
    }
    box.innerHTML = html;
    Array.prototype.forEach.call(box.querySelectorAll('[data-cks]'), function (b) {
      b.onclick = function () { box.innerHTML = ''; submit(b.getAttribute('data-cks')); };
    });
  };
  $('ckCam').onclick = function () {
    openCameraScanner(null, { title: ckMode() === 'slot' ? 'ไล่ตามช่อง — สแกน Part ในช่อง' : 'ไล่เช็ค — สแกนป้าย Part', status: ckCamStatus, onEach: checkScan });
    onModalClose = (function (stopCam) { return function () { if (stopCam) stopCam(); renderCheck(); }; })(onModalClose);
  };
  function pick(loc) { if (ckMode() === 'slot') setSlot(loc); else openLoc(loc); renderCheck(); window.scrollTo({ top: 0, behavior: 'smooth' }); }
  Array.prototype.forEach.call(document.querySelectorAll('[data-ckmode]'), function (b) {
    b.onclick = function () { CK.mode = b.getAttribute('data-ckmode'); if (CK.mode === 'slot' && !CK.cur) CK.cur = firstTodo(); CK.last = null; saveCheck(); renderCheck(); };
  });
  if ($('ckAuto')) $('ckAuto').onchange = function () { CK.auto = this.checked; saveCheck(); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-ck]'), function (b) { b.onclick = function () { pick(b.getAttribute('data-ck')); }; });
  Array.prototype.forEach.call(document.querySelectorAll('[data-ckrow]'), function (b) { b.onclick = function () { pick(b.getAttribute('data-ckrow')); }; });
  Array.prototype.forEach.call(document.querySelectorAll('[data-ckf]'), function (b) {
    b.onclick = function () { S.ckf = b.getAttribute('data-ckf'); renderCheck(); };
  });
  $('ckCsv').onclick = exportCheck;
  $('ckReset').onclick = function () {
    if (!confirm('ล้างผลการเช็คทั้งหมดในเครื่องนี้ แล้วเริ่มใหม่?\n(แนะนำให้ Export เก็บไว้ก่อน)')) return;
    CK = { rec: {}, pend: null, last: null, mode: CK.mode, side: CK.side, auto: CK.auto }; saveCheck(); renderCheck();
  };
}
function fmtTime(t) {
  var d = new Date(t), z = function (n) { return ('0' + n).slice(-2); };
  return z(d.getDate()) + '/' + z(d.getMonth() + 1) + ' ' + z(d.getHours()) + ':' + z(d.getMinutes());
}
function ckRow(loc) {
  var r = CK.rec[loc] || {}, p = byLoc[loc], s = locStatus(loc), t = lastAt(loc);
  var sides = SIDES.map(function (sd) {
    var x = r[sd[0]];
    return '<span class="ck-chip ' + (x ? x.st : 'todo') + '">' + sd[1].replace('ด้าน', '') + ' ' + (x ? SIDE_LBL[x.st] : '—') +
      (x && x.st === 'ng' ? (x.gotCode ? ' (เจอ ' + esc(x.gotCode) + ')' : ' → ' + esc(shortLoc(x.found) || 'ไม่ระบุ')) : '') + '</span>';
  }).join(' ');
  return '<button class="ck-row ' + (s || 'todo') + '" data-ckrow="' + esc(loc) + '">' +
    '<div class="l">' + esc(shortLoc(loc)) + '</div><div class="m">' +
    '<div>' + sides + (t ? ' <span class="muted small">' + fmtTime(t) + '</span>' : '') + '</div>' +
    '<div class="small"><b>' + esc(p ? p.code : '-') + '</b> ' + esc(p ? p.name : '') + '</div>' +
    '</div></button>';
}
function exportCheck() {
  var head = ['Location', 'ผลรวม', 'ด้านหน้า', 'ด้านหน้า: รายละเอียดที่ไม่ตรง', 'ด้านหลัง', 'ด้านหลัง: รายละเอียดที่ไม่ตรง',
    'Child Item Code', 'Specification', 'ชื่อ Part', 'Line', 'กลุ่ม Part', 'เวลาล่าสุด', 'ผู้เช็ค'];
  var rows = ALL_LOCS.map(function (loc) {
    var r = CK.rec[loc] || {}, p = byLoc[loc], s = locStatus(loc), t = lastAt(loc);
    function sd(x) { return x ? SIDE_LBL[x.st].replace(/^\S+\s/, '') : 'ยังไม่เช็ค'; }
    function fd(x) { return x && x.st === 'ng' ? (x.gotCode ? 'เจอ Part ' + x.gotCode + (byCode[x.gotCode] && byCode[x.gotCode][0].loc ? ' (ควรอยู่ ' + byCode[x.gotCode][0].loc + ')' : '') : (x.found || 'ไม่ระบุ')) : ''; }
    return [loc, s ? CK_LBL[s].replace(/^\S+\s/, '') : 'ยังไม่เช็ค', sd(r.f), fd(r.f), sd(r.b), fd(r.b),
      p ? p.code : '', p ? p.spec : '', p ? p.name : '(ไม่มี Part)', p ? p.line : '', p ? p.grp : '', t ? new Date(t).toLocaleString('th-TH') : '',
      [r.f && r.f.by, r.b && r.b.by].filter(function (x, i, a) { return x && a.indexOf(x) === i; }).join(', ')];
  });
  var csv = '﻿' + [head].concat(rows).map(function (row) {
    return row.map(function (v) { v = String(v == null ? '' : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(',');
  }).join('\r\n');
  var d = new Date(), z = function (n) { return ('0' + n).slice(-2); };
  var a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
  a.download = 'H9-check-' + d.getFullYear() + z(d.getMonth() + 1) + z(d.getDate()) + '-' + z(d.getHours()) + z(d.getMinutes()) + '.csv';
  document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); document.body.removeChild(a); }, 1000);
  toast('Export ' + rows.length + ' แถว');
}

// ======================= เชื่อมต่อ Apps Script (Google Sheet) =======================
// ส่ง POST แบบ text/plain (ไม่เกิด CORS preflight) → Apps Script ตอบ JSON { ok, data | error } (แบบเดียวกับ pda-location-scan)
function apiUrl() { return store('h9pl_api_url') || (window.H9_CONFIG && window.H9_CONFIG.API_URL) || ''; }
// เรียก API · คำสั่งอ่านลองใหม่ 1 ครั้งเมื่อเน็ตหลุด · เซิร์ฟเวอร์ยุ่ง (Lock timeout ตอนคนใช้พร้อมกันเยอะ) → รอแล้วลองใหม่ 2 ครั้ง
var API_READ_RE = /^(get|list|find|ping|check)/;
var API_BUSY_RE = /lock timeout|another process|หมดเวลาการล็อก|ล็อกไว้นาน|锁|too many simultaneous|Service invoked too many times/i;
function api(action) {
  var args = Array.prototype.slice.call(arguments, 1);
  var isRead = API_READ_RE.test(action);
  function attempt(n) {
    return apiOnce(action, args).catch(function (e) {
      if (e.network && isRead && n === 0) return new Promise(function (ok) { setTimeout(ok, 1500); }).then(function () { return attempt(1); });
      if (e.busy && n < 2) return new Promise(function (ok) { setTimeout(ok, 1500 + n * 2000 + Math.random() * 1500); }).then(function () { return attempt(n + 1); });
      throw e;
    });
  }
  return attempt(0);
}
function apiOnce(action, args) {
  var url = apiUrl();
  if (!url) return Promise.reject(new Error('ยังไม่ได้ตั้งค่า Google Sheet'));
  var ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null;
  var timer = ctrl && setTimeout(function () { ctrl.abort(); }, 45000);
  return fetch(url + (url.indexOf('?') >= 0 ? '&' : '?') + '_r=' + Date.now(), {
    method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ action: action, args: args }), redirect: 'follow', cache: 'no-store',
    signal: ctrl ? ctrl.signal : undefined
  }).then(function (res) {
    return res.text().then(function (t) {
      try { return JSON.parse(t); } catch (e) {
        var be = new Error('เซิร์ฟเวอร์ตอบกลับผิดรูปแบบ (HTTP ' + res.status + ')');
        if (res.status === 429 || res.status >= 500) be.busy = true;
        throw be;
      }
    });
  }, function (err) {
    var e = new Error(err && err.name === 'AbortError' ? 'เซิร์ฟเวอร์ตอบช้าเกินไป (เกิน 45 วิ) ลองใหม่อีกครั้ง' : 'เชื่อมต่อเซิร์ฟเวอร์ไม่ได้ ตรวจสอบอินเทอร์เน็ต');
    e.network = true; throw e;
  }).then(function (r) {
    if (timer) clearTimeout(timer);
    if (!r.ok) {
      var msg = r.error || '';
      if (API_BUSY_RE.test(msg)) { var b = new Error('เซิร์ฟเวอร์กำลังยุ่ง (มีคนใช้พร้อมกันหลายคน) ลองใหม่อีกครั้ง'); b.busy = true; throw b; }
      throw new Error(/auth|permission|权限/i.test(msg) ? 'ระบบยังไม่ได้รับอนุญาต — ผู้ดูแลต้องเปิด Google Sheet → เมนู H9 Location → ตั้งค่าเริ่มต้น' : (msg || 'เกิดข้อผิดพลาด'));
    }
    return r.data;
  }, function (e) { if (timer) clearTimeout(timer); throw e; });
}
function rowsToMap(rows) {
  var m = {}; (rows || []).forEach(function (r) { if (r.loc) m[r.loc] = { code: r.code || '', by: r.by, at: r.at, note: r.note }; }); return m;
}
function saveAssign() { store('h9pl_assign', JSON.stringify(ASSIGN)); }
function setAssignRows(rows) {
  var pending = ASSIGN.pending || [];
  ASSIGN = { rows: rowsToMap(rows), syncedAt: Date.now(), local: false, pending: pending };
  pending.forEach(applyOpLocal);
  saveAssign(); applyAssignments();
}
// ---------- ออฟไลน์: การเปลี่ยนที่ยังส่งไม่ได้ เก็บเป็นคิวในเครื่อง แล้วส่งเมื่อกลับมามีเน็ต ----------
function nowLocal() { var d = new Date(), z = function (n) { return ('0' + n).slice(-2); }; return d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate()) + 'T' + z(d.getHours()) + ':' + z(d.getMinutes()) + ':' + z(d.getSeconds()); }
function applyOpLocal(op) {
  if (op.type === 'newpart') { mergeNewPartLocal(op.item, op.by, op.at, true); return; }
  if (op.type === 'revert') { delete ASSIGN.rows[op.loc]; return; }
  op.changes.forEach(function (c) { ASSIGN.rows[c.loc] = { code: c.code, by: op.by, at: op.at, note: op.note || '', pending: true }; });
}
function queueOp(op) {
  ASSIGN.pending = ASSIGN.pending || [];
  ASSIGN.pending.push(op); applyOpLocal(op);
  saveAssign(); applyAssignments(); updateNet();
}
function pendingCount() { return (ASSIGN.pending || []).length; }
var flushing = null;
function flushPending() {
  if (flushing) return flushing;
  if (!pendingCount() || !apiUrl()) return Promise.resolve(0);
  var sent = 0;
  function next() {
    var op = (ASSIGN.pending || [])[0];
    if (!op) return Promise.resolve(sent);
    var call = op.type === 'newpart' ? api('reportNewPart', op.by, op.item)
      : op.type === 'revert' ? api('revertAssignment', op.pin, op.by, op.loc, op.oldCode, op.newCode)
      : api('saveAssignments', op.pin, op.by, op.changes, op.note || '');
    return call.then(function (rows) {
      ASSIGN.pending.shift(); sent++;
      if (op.type === 'newpart') { saveAssign(); setNewParts(rows); } else setAssignRows(rows);
      return next();
    }, function (e) {
      if (e.network) throw e;                       // ยังไม่มีเน็ต → เก็บไว้ส่งรอบหน้า
      ASSIGN.pending.shift(); saveAssign();         // เซิร์ฟเวอร์ปฏิเสธ (เช่น รหัสผิด) → ทิ้งรายการนั้น
      toast('ส่งรายการที่รอไม่สำเร็จ: ' + e.message, 4000);
      return next();
    });
  }
  flushing = next().then(function (n) {
    flushing = null; updateNet();
    if (n) { toast('ส่งการเปลี่ยนที่รออยู่ขึ้น Google Sheet แล้ว ' + n + ' รายการ', 3000); if ($('modal').classList.contains('hidden')) render(); }
    return n;
  }, function (e) { flushing = null; updateNet(); throw e; });
  return flushing;
}
// แถบสถานะเน็ตบนหัวแอป: 📴 ออฟไลน์ · ⏳ รอส่ง n
function updateNet() {
  var el = $('netChip'); if (!el) return;
  var off = navigator.onLine === false, n = pendingCount();
  el.textContent = off ? '📴 ออฟไลน์' + (n ? ' · รอส่ง ' + n : '') : n ? '⏳ รอส่ง ' + n : '';
  el.classList.toggle('hidden', !off && !n);
}
// ดึงการเปลี่ยนล่าสุดจาก Google Sheet (ตอนเปิดแอป / กลับมาที่หน้าเว็บ) → รวมข้อมูลใหม่แล้ววาดหน้าจอใหม่
var syncing = null, syncErr = '';
function syncAssignments(force) {
  if (!apiUrl()) return Promise.resolve(false);
  if (syncing) return syncing;
  if (!force && Date.now() - (ASSIGN.syncedAt || 0) < 60000) return Promise.resolve(false);
  syncing = flushPending().catch(function () { /* ยังส่งไม่ได้ → ดึงข้อมูลต่อ */ }).then(function () {
    return Promise.all([api('getAssignments'), api('getNewParts').catch(function () { return null; }), api('getLocStock').catch(function () { return null; })]);
  }).then(function (res) {
    var before = JSON.stringify(ASSIGN.rows) + JSON.stringify(NEWP) + JSON.stringify(LOCSTK);
    if (res[1]) setNewParts(res[1], true);
    if (res[2]) setLocStock(res[2]);
    setAssignRows(res[0]);
    var changed = before !== JSON.stringify(ASSIGN.rows) + JSON.stringify(NEWP) + JSON.stringify(LOCSTK);
    if ((changed || force) && $('modal').classList.contains('hidden')) render();
    return changed;
  }).then(function (c) { syncing = null; syncErr = ''; return c; }, function (e) {
    syncing = null; syncErr = e.message || String(e);
    if (S.tab === 'settings' && $('modal').classList.contains('hidden')) renderSettings();
    throw e;
  });
  return syncing;
}

// ======================= 🆕 แจ้ง Part ใหม่ที่ไม่มีในระบบ =======================
function saveNewParts() { store('h9pl_newparts', JSON.stringify(NEWP)); }
function mergeNewPartLocal(item, by, at, pending) {
  var old = newPartOf(item.code), row = { at: at, by: by, code: item.code, name: item.name || (old && old.name) || '', spec: item.spec || (old && old.spec) || '', found: item.found || (old && old.found) || '', note: item.note || '', raw: item.raw || '', pending: !!pending };
  if (old) NEWP[NEWP.indexOf(old)] = row; else NEWP.push(row);
  saveNewParts(); addNewParts();
}
// รายการจากเซิร์ฟเวอร์ + รายการที่ยังรอส่งในเครื่อง
function setNewParts(rows, quiet) {
  NEWP = (rows || []).slice();
  (ASSIGN.pending || []).forEach(function (op) {
    if (op.type !== 'newpart') return;
    var o = newPartOf(op.item.code), r = { at: op.at, by: op.by, code: op.item.code, name: op.item.name, spec: op.item.spec, found: op.item.found, note: op.item.note, raw: op.item.raw, pending: true };
    if (o) NEWP[NEWP.indexOf(o)] = r; else NEWP.push(r);
  });
  saveNewParts(); addNewParts();
  if (!quiet) applyAssignments();
}
// ---------- BOM จากแอป PDA Location Scan (รหัส → [ชื่อ, Spec, …]) — โดเมนเดียวกัน โหลดตรงจากแอปนั้น (อัปเดตตามกัน) ----------
var BOM_URL = 'https://jrh91234.github.io/pda-location-scan/js/bom.js';
function loadBom() {
  if (window.BOM) return Promise.resolve(window.BOM);
  return loadScriptOnce(BOM_URL).then(function () { return window.BOM || {}; }, function () { return {}; });
}
// รายชื่อวัตถุดิบจาก Kingdee Material Category (DepartmentMap ของ OnHand-Inventory-Planner ~2,400 รหัส) — ชั้นสุดท้ายของการเติมชื่อ
var DM_URL = 'https://somrudeebanthao09.github.io/OnHand-Inventory-Planner/DepartmentMapSeed.js';
var DM_NAMES = (function () { try { return JSON.parse(localStorage.getItem('h9pl_dmnames') || 'null'); } catch (e) { return null; } })();
function loadDm() {
  if (loadDm.p) return loadDm.p;
  loadDm.p = loadScriptOnce(DM_URL + '?d=' + new Date().toISOString().slice(0, 10)).then(function () {
    var m = {};
    var seed = window.DEPARTMENT_SEED || {};
    [].concat(window.DEPARTMENT_OVERRIDES || [], Array.isArray(seed) ? seed : (seed.rows || [])).forEach(function (r) {
      var c = String(r.materialCode || '').trim().toUpperCase();
      if (c && !m[c] && (r.materialName || r.specification)) m[c] = [String(r.materialName || ''), String(r.specification || '')];
    });
    if (Object.keys(m).length) { DM_NAMES = m; store('h9pl_dmnames', JSON.stringify(m)); }
    return DM_NAMES;
  }, function () { loadDm.p = null; return DM_NAMES; });
  return loadDm.p;
}
// ดัชนีรายชื่อรวม (BOM → Kingdee → Material Master) สำหรับแนะนำระหว่างพิมพ์ — สร้างใหม่เมื่อแหล่งข้อมูลโหลดเพิ่ม
var NAME_IDX = null, NAME_IDX_KEY = '';
function nameIndex() {
  var key = [window.BOM ? Object.keys(window.BOM).length : 0, KD_NAMES ? Object.keys(KD_NAMES).length : 0, DM_NAMES ? Object.keys(DM_NAMES).length : 0].join('/');
  if (NAME_IDX && key === NAME_IDX_KEY) return NAME_IDX;
  var seen = {}, out = [];
  function add(code, name, spec, src) {
    code = String(code || '').trim().toUpperCase(); if (!code || seen[code] || !(name || spec)) return;
    seen[code] = 1; out.push({ code: code, name: String(name || ''), spec: String(spec || ''), src: src, hay: (code + ' ' + name + ' ' + spec).toUpperCase() });
  }
  if (window.BOM) Object.keys(window.BOM).forEach(function (c) { var b = window.BOM[c]; add(c, b[0], b[1], 'BOM'); });
  if (KD_NAMES) Object.keys(KD_NAMES).forEach(function (c) { add(c, KD_NAMES[c][0], KD_NAMES[c][1], 'Kingdee'); });
  if (DM_NAMES) Object.keys(DM_NAMES).forEach(function (c) { add(c, DM_NAMES[c][0], DM_NAMES[c][1], 'Material Master'); });
  NAME_IDX = out; NAME_IDX_KEY = key;
  return out;
}
// คำค้นหลายคำ ต้องเจอครบทุกคำ · รหัสที่ขึ้นต้นด้วยคำค้นมาก่อน · สูงสุด 8 รายการ
function suggestParts(q) {
  var toks = String(q || '').toUpperCase().trim().split(/\s+/).filter(Boolean);
  if (!toks.length || toks.join('').length < 2) return [];
  var Q = toks.join(' '), res = [];
  var idx = nameIndex();
  for (var i = 0; i < idx.length && res.length < 200; i++) {
    var r = idx[i], ok = true;
    for (var j = 0; j < toks.length; j++) if (r.hay.indexOf(toks[j]) < 0) { ok = false; break; }
    if (ok) res.push(r);
  }
  res.sort(function (a, b) {
    return (b.code.indexOf(Q) === 0) - (a.code.indexOf(Q) === 0) || (b.code.indexOf(Q) >= 0) - (a.code.indexOf(Q) >= 0) || a.code.localeCompare(b.code);
  });
  return res.slice(0, 8);
}
function suggestCheckParts(q) {
  var toks = String(q || '').toUpperCase().trim().split(/\s+/).filter(Boolean);
  if (!toks.length || toks.join('').length < 2) return [];
  var Q = toks.join(' '), cur = ckMode() === 'slot' ? CK.cur : '', out = [], seen = {};
  PARTS.forEach(function (p) {
    for (var j = 0; j < toks.length; j++) if (p.hay.indexOf(toks[j]) < 0) return;
    out.push({ code: p.code, name: p.name, spec: p.spec, p: p, score: (p.loc === cur ? 0 : 2) + (p.code.indexOf(Q) === 0 ? 0 : 1) });
    seen[p.code] = 1;
  });
  out.sort(function (a, b) { return a.score - b.score || locOrder(a.p, b.p); });
  out = out.slice(0, 6);
  if (out.length < 6) suggestParts(q).forEach(function (r) { if (!seen[r.code] && out.length < 8) out.push({ code: r.code, name: r.name, spec: r.spec, src: r.src, p: null }); });
  return out;
}
// แนะนำช่อง: L3-2 → L3-20…29 · 3-2 / L32 ก็ได้
function suggestLocs(q) {
  var t = String(q || '').toUpperCase().replace(/^H9-?/, '').replace(/\s+/g, '');
  if (!t) return [];
  var m = t.match(/^L?(\d)(?:-?(\d{0,2}))?$/); if (!m) return [];
  var pre = 'H9-L' + m[1] + '-' + (m[2] || '');
  return ALL_LOCS.filter(function (l) { return l.indexOf(pre) === 0 || l === normLoc(t); }).slice(0, 10);
}
function bomOf(code) {
  code = String(code || '').trim().toUpperCase();
  var b = window.BOM && window.BOM[code];
  if (b && (b[0] || b[1])) return { name: b[0] || '', spec: b[1] || '', src: 'BOM (PDA Location Scan)' };
  var k = KD_NAMES && KD_NAMES[code];
  if (k && (k[0] || k[1])) return { name: k[0] || '', spec: k[1] || '', src: 'Kingdee' };
  var d = DM_NAMES && DM_NAMES[code];
  if (d && (d[0] || d[1])) return { name: d[0] || '', spec: d[1] || '', src: 'Kingdee Material Master' };
  return null;
}
// ป้าย Warehouse (แบบเดียวกับ pda-location-scan): รหัส*Lot*จำนวน*Package เช่น 1005QT00586*20260904001*5000*00002
function parseWarehouseQr(text) {
  var t = String(text || '').replace(/[\r\n\t]+/g, '').trim(), parts = t.split('*');
  if (parts.length < 2 || !/^[A-Z0-9][A-Z0-9\-\/.]{2,39}$/i.test(parts[0].trim())) return null;
  return { code: parts[0].trim().toUpperCase(), lot: (parts[1] || '').trim(), qty: (parts[2] || '').trim(), pkg: (parts[3] || '').trim() };
}
// QR ป้ายกล่องซ้ำ: เทียบข้อความทั้งป้าย (รหัส*Lot*จำนวน*…) ไม่สนช่องว่าง/ตัวพิมพ์
function qrKey(text) { return String(text || '').replace(/\s+/g, '').toUpperCase(); }
function qrDupNote() {
  return '<div class="qr-dup-note">⚠️ <b>หมายเหตุ:</b> ถ้าสแกน <b>QR Code ซ้ำ</b> (ป้ายเดิมที่สแกนไปแล้ว) ระบบจะไม่บวกยอดให้ทันที แต่จะถามก่อน — ถ้าเลือก <b>➕ บันทึกซ้ำ</b> จะบวกยอดชุดที่ซ้ำเข้าไปได้ (ใช้เมื่อเป็นคนละกล่องแต่ป้ายเหมือนกัน)</div>';
}
// ถามเมื่อสแกน QR ซ้ำ: ข้าม (ไม่บวก) หรือ บันทึกซ้ำ (บวกชุดที่ซ้ำเข้าไป) · onSkip = ทำหลังกดข้าม
function qrDupAsk(wq, label, onAdd, onSkip) {
  openModal('<h3>⚠️ QR Code ซ้ำ</h3>' +
    '<div class="ck-res warn"><div class="h">ป้ายนี้สแกนไปแล้ว</div>' + esc(label) + '<br>Lot <b>' + esc(wq.lot || '-') + '</b> · จำนวน <b>' + esc(fmtQ(Number(wq.qty) || 0)) + '</b></div>' +
    '<p class="small">หมายเหตุ: QR Code ซ้ำ — ถ้าเป็น<b>กล่องเดิม</b>ให้กด <b>ข้าม</b> · ถ้าเป็น<b>คนละกล่องแต่ป้ายเหมือนกัน</b> เลือก <b>➕ บันทึกซ้ำ</b> เพื่อบวกยอดชุดที่ซ้ำเข้าไป</p>' +
    '<div class="actions"><button class="btn" id="qdSkip">ข้าม (ไม่บวก)</button><button class="btn primary" id="qdAdd">➕ บันทึกซ้ำ +' + esc(fmtQ(Number(wq.qty) || 0)) + '</button></div>');
  $('qdSkip').onclick = function () { closeModal(); if (onSkip) onSkip(); else if (S.tab === 'stock') renderStock(); };
  $('qdAdd').onclick = function () { closeModal(); onAdd(); };
}
// เดารหัส Part จากข้อความที่สแกน: ป้าย Warehouse → ส่วนแรก · อื่นๆ → คำที่ยาวที่สุดที่เป็นตัวอักษร/ตัวเลข (ชอบรหัสที่มีใน BOM)
function guessCode(text) {
  var lq = String(text || '').match(/#q=([^&\s]+)/); if (lq) { try { text = decodeURIComponent(lq[1]); } catch (e) { text = lq[1]; } }
  var wq = parseWarehouseQr(text); if (wq) return wq.code;
  var inBom = String(text || '').toUpperCase().split(/[^A-Z0-9\-\/]+/).filter(function (t) { return bomOf(t); })[0];
  if (inBom) return inBom;
  var toks = String(text || '').toUpperCase().split(/[^A-Z0-9\-\/]+/).filter(function (t) { return t.length >= 3; });
  toks.sort(function (a, b) { return b.length - a.length; });
  return (toks[0] || String(text || '').trim().toUpperCase()).slice(0, 40);
}
function newPartBtn(text) {
  var g = guessCode(text), n = newPartOf(g), bm = bomOf(g);
  var bomTxt = bm ? '<div class="msg idle small">📦 <b>' + esc(g) + '</b> · ' + esc(bm.name) + (bm.spec ? ' (' + esc(bm.spec) + ')' : '') + '<br>มีใน ' + esc(bm.src) + ' แต่ยังไม่มี Location ในชั้นวางนี้</div>' : '';
  if (n) return bomTxt + '<div class="msg warn small">🆕 รหัส <b>' + esc(g) + '</b> แจ้งเป็น Part ใหม่ไว้แล้ว โดย ' + esc(n.by) + (n.pending ? ' (รอส่ง)' : '') + '</div>';
  return bomTxt + '<button class="btn newp-btn" data-newp="' + esc(text) + '">➕ แจ้ง Part ใหม่ (ไม่มีในระบบ)</button>';
}
document.addEventListener('click', function (e) {
  var b = e.target.closest && e.target.closest('[data-newp]'); if (!b) return;
  openNewPartForm(b.getAttribute('data-newp'));
});
function openNewPartForm(raw) {
  if ($('camStatus')) closeModal(); // ปิดกล้องก่อนเปิดฟอร์ม
  var code = guessCode(raw);
  openModal('<h3>🆕 แจ้ง Part ใหม่ (ไม่มีในระบบ)</h3>' +
    '<p class="small muted">บันทึกไว้เพื่อจัด Location ภายหลัง · ทุกเครื่องเห็นรายการนี้</p>' +
    '<label class="small muted">รหัส Part *</label><input id="npCode" class="ed-note" type="text" autocapitalize="characters" autocomplete="off" maxlength="40" value="' + esc(code) + '"><div class="np-sug" id="sugCode"></div>' +
    '<div id="npBom" class="small"></div>' +
    '<label class="small muted">ชื่อ / รายละเอียด</label><input id="npName" class="ed-note" type="text" autocomplete="off" maxlength="120" placeholder="เช่น Label 30A ใหม่"><div class="np-sug" id="sugName"></div>' +
    '<label class="small muted">Specification</label><input id="npSpec" class="ed-note" type="text" autocomplete="off" autocapitalize="characters" maxlength="60"><div class="np-sug" id="sugSpec"></div>' +
    (parseWarehouseQr(raw) ? '<div class="small muted" style="margin-top:6px">ป้าย Warehouse: Lot <b>' + esc(parseWarehouseQr(raw).lot) + '</b> · จำนวน <b>' + esc(parseWarehouseQr(raw).qty) + '</b></div>' : '') +
    '<label class="small muted">พบอยู่ที่ช่อง (ถ้ามี)</label><input id="npFound" class="ed-note" type="text" autocapitalize="characters" autocomplete="off" placeholder="เช่น L3-07"><div class="np-sug" id="sugFound"></div>' +
    '<label class="small muted">หมายเหตุ</label><input id="npNote" class="ed-note" type="text" maxlength="200">' +
    (raw && raw !== code ? '<div class="small muted" style="margin-top:6px;overflow-wrap:anywhere">ข้อความที่สแกน: ' + esc(raw) + '</div>' : '') +
    '<div class="small" style="margin-top:6px">ผู้แจ้ง: <b>👤 ' + esc(userName()) + '</b></div>' +
    '<div class="actions"><button class="btn" id="npCancel">ยกเลิก</button><button class="btn primary" id="npSave">💾 บันทึก</button></div>');
  // ดึงชื่อ / Spec จาก BOM (แอป PDA Location Scan) — ช่องที่ผู้ใช้พิมพ์เองแล้วจะไม่ทับ
  var autoName = '', autoSpec = '';
  function fillBom() {
    var b = bomOf($('npCode').value), box = $('npBom'); if (!box) return;
    if (b) {
      if (!$('npName').value || $('npName').value === autoName) $('npName').value = autoName = b.name;
      if (!$('npSpec').value || $('npSpec').value === autoSpec) $('npSpec').value = autoSpec = b.spec;
      box.innerHTML = '<span style="color:var(--green)">✅ ดึงชื่อและ Spec จาก ' + esc(b.src) + ' แล้ว</span>';
    } else {
      if ($('npName').value === autoName) $('npName').value = autoName = '';
      if ($('npSpec').value === autoSpec) $('npSpec').value = autoSpec = '';
      box.innerHTML = window.BOM && KD_NAMES && DM_NAMES ? '<span class="muted">ไม่พบรหัสนี้ใน BOM / Kingdee / Material Master — กรอกชื่อเอง</span>' : '<span class="muted">กำลังค้นใน BOM / Kingdee…</span>';
    }
  }
  fillBom(); npFillHook = fillBom;
  // ค้น BOM ของแอป PDA และรายชื่อจาก Kingdee (โหลดถ้ายังไม่มีในเครื่อง)
  Promise.all([loadBom(), KD_NAMES ? null : loadKd(false), DM_NAMES ? null : loadDm()]).then(function () { if ($('npCode')) { fillBom(); if (!$('npName').value) $('npName').focus(); } });
  // ---- รายการแนะนำระหว่างพิมพ์ (ไม่ต้องพิมพ์ครบ): รหัส / ชื่อ / Spec จาก BOM + Kingdee + Material Master · ช่องจากผัง ----
  function pickPart(c) {
    var b = bomOf(c);
    $('npCode').value = c;
    if (b) { $('npName').value = autoName = b.name; $('npSpec').value = autoSpec = b.spec; }
    ['sugCode', 'sugName', 'sugSpec'].forEach(function (id) { $(id).innerHTML = ''; });
    fillBom(); $('npFound').focus();
  }
  function showPartSug(boxId, q) {
    ['sugCode', 'sugName', 'sugSpec', 'sugFound'].forEach(function (id) { if (id !== boxId) $(id).innerHTML = ''; }); // เปิดทีละกล่อง
    var list = suggestParts(q), box = $(boxId);
    if (boxId === 'sugCode' && list.length && !bomOf($('npCode').value)) $('npBom').innerHTML = '<span class="muted">👇 แตะเลือกจากรายการ หรือพิมพ์รหัสให้ครบ</span>';
    box.innerHTML = list.map(function (r) {
      var ex = byCode[r.code] && byCode[r.code][0], inSys = ex && !ex.isNew;
      return '<button type="button" class="sug' + (inSys ? ' dim' : '') + '" data-sugc="' + esc(r.code) + '"><b>' + esc(r.code) + '</b> · ' + esc(r.name) +
        (r.spec ? ' <span class="muted small">(' + esc(r.spec) + ')</span>' : '') +
        '<div class="small muted">' + esc(r.src) + (inSys ? ' · <b style="color:var(--amber)">มีในระบบแล้ว ' + esc(ex.loc || 'รอจัดพื้นที่') + '</b>' : '') + '</div></button>';
    }).join('');
    Array.prototype.forEach.call(box.querySelectorAll('[data-sugc]'), function (b) {
      b.onclick = function () {
        var c = b.getAttribute('data-sugc'), ex = byCode[c] && byCode[c][0];
        if (ex && !ex.isNew) { toast(c + ' มีในระบบแล้ว (' + (ex.loc || 'รอจัดพื้นที่') + ')', 3000); return; }
        pickPart(c);
      };
    });
  }
  $('npCode').oninput = function () { fillBom(); showPartSug('sugCode', this.value); };
  $('npName').oninput = function () { showPartSug('sugName', this.value); };
  $('npSpec').oninput = function () { showPartSug('sugSpec', this.value); };
  $('npFound').oninput = function () {
    ['sugCode', 'sugName', 'sugSpec'].forEach(function (id) { $(id).innerHTML = ''; });
    var box = $('sugFound'), list = suggestLocs(this.value);
    box.innerHTML = list.map(function (l) {
      var o = byLoc[l];
      return '<button type="button" class="sug" data-sugl="' + l + '"><b>' + esc(l.replace(/^H9-/, '')) + '</b> ' +
        (o ? '<span class="small muted">มี ' + esc(o.code) + ' · ' + esc(o.name) + '</span>' : '<span class="small" style="color:var(--green)">⬜ ว่าง</span>') + '</button>';
    }).join('');
    Array.prototype.forEach.call(box.querySelectorAll('[data-sugl]'), function (b) {
      b.onclick = function () { $('npFound').value = b.getAttribute('data-sugl').replace(/^H9-/, ''); box.innerHTML = ''; };
    });
  };
  setTimeout(function () { if ($('npName') && !$('npName').value) $('npName').focus(); }, 50);
  $('npCancel').onclick = closeModal;
  $('npSave').onclick = function () {
    var item = { code: $('npCode').value.trim().toUpperCase(), name: $('npName').value.trim(), spec: $('npSpec').value.trim().toUpperCase(), found: '', note: $('npNote').value.trim(), raw: String(raw || '').slice(0, 300) };
    var f = $('npFound').value.trim();
    if (item.code.length < 3) { toast('กรุณาใส่รหัส Part อย่างน้อย 3 ตัวอักษร', 2500); $('npCode').focus(); return; }
    if (byCode[item.code] && !byCode[item.code][0].isNew) { toast('รหัสนี้มีในระบบอยู่แล้ว', 2500); return; }
    if (f) { item.found = normLoc(f); if (!locExists(item.found)) { toast('รูปแบบช่องไม่ถูกต้อง เช่น L3-07', 2500); return; } }
    if (item.found) { confirmPlaceNew(item); return; }
    var btn = this; btn.disabled = true; btn.textContent = 'กำลังบันทึก…';
    reportNewPart(item).then(function (res) {
      beep(true); closeModal();
      toast((res && res.queued ? '📴 บันทึกในเครื่องแล้ว จะส่งเมื่อมีเน็ต: ' : '🆕 แจ้ง Part ใหม่แล้ว: ') + item.code, 3500);
      applyAssignments(); render();
    }, function (e) { toast(e.message, 4000); btn.disabled = false; btn.textContent = '💾 บันทึก'; });
  };
}
// กรอก "พบอยู่ที่ช่อง" → ยืนยันก่อน แล้ว: แจ้ง Part ใหม่ + ใส่ลงช่องนั้นแทนของเก่า (Part เดิม → รอจัดพื้นที่)
// การเปลี่ยน Location ใช้รหัสตั้งค่า (ถ้าเครื่องนี้ยังไม่ได้ใส่ จะขอในหน้าต่างยืนยัน) · ไม่มีรหัส → บันทึกแค่ Part ใหม่ได้
function confirmPlaceNew(item) {
  var loc = item.found, O = byLoc[loc], cur = byCode[item.code] && byCode[item.code][0];
  var needPin = !adminPin();
  openModal('<h3>⚠️ ยืนยันใส่ Part ใหม่ลงช่อง</h3>' +
    '<div class="ed-new">🆕 <b>' + esc(item.code) + '</b> · ' + esc(item.name || '(ยังไม่มีชื่อ)') + '</div>' +
    '<div class="ck-pend" style="margin-top:8px"><div class="lbl">ใส่ลงช่อง</div><div class="big">' + esc(loc) + '</div>' +
      (O ? '<div class="pp center"><b style="color:var(--red)">แทน</b> Part เดิม: <b>' + esc(O.code) + '</b> · ' + esc(O.name) + '</div>' +
           '<div class="small center muted">Part เดิมจะไปอยู่ "รอจัดพื้นที่"</div>'
         : '<div class="pp center">ช่องนี้ว่างอยู่</div>') + '</div>' +
    (cur && cur.loc && cur.loc !== loc ? '<div class="small muted">Part นี้อยู่ที่ ' + esc(cur.loc) + ' ตอนนี้ → ช่องนั้นจะว่าง</div>' : '') +
    (needPin ? '<label class="small muted">รหัสตั้งค่า (การเปลี่ยน Location ต้องใช้รหัส)</label>' +
      '<input id="cpPin" class="pin-in" type="password" inputmode="numeric" autocomplete="off" maxlength="12" placeholder="รหัส">' : '') +
    '<p class="small center" id="cpMsg" style="color:var(--red)"></p>' +
    '<div class="actions"><button class="btn ck-yes" id="cpOk">✅ ยืนยัน' + (O ? ' แทนที่' : ' ใส่ช่อง') + '</button></div>' +
    '<div class="actions"><button class="btn" id="cpOnly">บันทึกแค่ Part ใหม่ (ยังไม่ใส่ช่อง)</button><button class="btn" id="cpCancel">ยกเลิก</button></div>');
  if (needPin) setTimeout(function () { if ($('cpPin')) $('cpPin').focus(); }, 50);
  $('cpCancel').onclick = closeModal;
  function done(res1, res2, placed) {
    beep(true); closeModal();
    var q = (res1 && res1.queued) || (res2 && res2.queued);
    toast((q ? '📴 บันทึกในเครื่องแล้ว จะส่งเมื่อมีเน็ต: ' : '🆕 ') + item.code + (placed ? ' → ' + loc.replace(/^H9-/, '') + (O ? ' (แทน ' + O.code + ')' : '') : ' (แจ้ง Part ใหม่แล้ว)'), 4500);
    applyAssignments(); render();
  }
  $('cpOnly').onclick = function () {
    this.disabled = true;
    reportNewPart(item).then(function (r) { done(r, null, false); }, function (e) { toast(e.message, 4000); });
  };
  $('cpOk').onclick = function () {
    var btn = this, msg = function (t) { if ($('cpMsg')) $('cpMsg').textContent = t; btn.disabled = false; };
    btn.disabled = true;
    var pinP = needPin ? verifyPin(($('cpPin') && $('cpPin').value.trim()) || '').then(function (ok) {
      if (!ok) throw new Error('รหัสไม่ถูกต้อง');
      setAdminPin($('cpPin').value.trim());
    }) : Promise.resolve();
    pinP.then(function () {
      return reportNewPart(item);                       // 1) แจ้ง Part ใหม่ (Part เข้าระบบ)
    }).then(function (res1) {
      var p = byCode[item.code] && byCode[item.code][0], O2 = byLoc[loc];
      if (p && p.loc === loc) return done(res1, null, true);
      var ch = [{ loc: loc, code: item.code, old: O2 ? O2.code : '' }];
      if (p && p.loc && p.loc !== loc) ch.push({ loc: p.loc, code: '', old: item.code });
      return saveChanges(ch, editorBy(), 'Part ใหม่ ใส่ช่องแทนของเก่า').then(function (res2) { done(res1, res2, true); }); // 2) ใส่ช่อง
    }).catch(function (e) { beep(false); msg(e.message); });
  };
}
// ออนไลน์ก่อน · ไม่มีเน็ต → คิวรอส่ง · ยังไม่ต่อ Google Sheet → เก็บในเครื่อง
function reportNewPart(item) {
  var op = { type: 'newpart', item: item, by: userName(), at: nowLocal() };
  if (!apiUrl()) { mergeNewPartLocal(item, op.by, op.at, false); return Promise.resolve({}); }
  if (pendingCount()) return sendAfterQueue(op);
  return api('reportNewPart', op.by, item).then(function (rows) { setNewParts(rows); return {}; }, function (e) {
    if (!e.network) throw e;
    queueOp(op); return { queued: true };
  });
}
// กรองรายการ Part ใหม่ตามวันที่แจ้ง: '' ทั้งหมด · today · yday · 7d · YYYY-MM-DD
function npFiltered() {
  var f = S.npDate || ''; if (!f) return NEWP.slice();
  var d = new Date(), z = function (n) { return ('0' + n).slice(-2); }, ymd = function (x) { return x.getFullYear() + '-' + z(x.getMonth() + 1) + '-' + z(x.getDate()); };
  var today = ymd(d), y = new Date(d.getTime() - 864e5), w = new Date(d.getTime() - 6 * 864e5);
  return NEWP.filter(function (n) {
    var day = String(n.at || '').slice(0, 10);
    if (f === 'today') return day === today;
    if (f === 'yday') return day === ymd(y);
    if (f === '7d') return day >= ymd(w) && day <= today;
    return day === f;
  });
}
function exportNewParts() {
  var head = ['รหัส Part', 'ชื่อ / รายละเอียด', 'Specification', 'พบอยู่ที่', 'Location ที่กำหนดแล้ว', 'หมายเหตุ', 'ผู้แจ้ง', 'เวลาแจ้ง', 'ข้อความที่สแกน'];
  var rows = npFiltered().map(function (n) { var p = byCode[n.code] && byCode[n.code][0]; return [n.code, n.name, n.spec || '', n.found, p && p.loc || '', n.note, n.by, String(n.at).replace('T', ' '), n.raw]; });
  var csv = '﻿' + [head].concat(rows).map(function (r) { return r.map(function (v) { v = String(v == null ? '' : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(','); }).join('\r\n');
  var a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
  a.download = 'H9-new-parts-' + nowLocal().slice(0, 10) + '.csv';
  document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); document.body.removeChild(a); }, 1000);
}

// ======================= ⚙ ตั้งค่า (ต้องใส่รหัส) =======================
var LOCAL_PIN = '1234'; // ใช้เฉพาะตอนยังไม่ได้ต่อ Google Sheet — ถ้าต่อแล้ว เซิร์ฟเวอร์เป็นคนตรวจ (Script Properties → ADMIN_PIN)
// ตรวจรหัสตั้งค่า: เซิร์ฟเวอร์ก่อน · ออฟไลน์ → เทียบกับรหัสที่เคยผ่านในเครื่องนี้ · ยังไม่ต่อ Google Sheet → รหัสในเครื่อง
function verifyPin(v) {
  return apiUrl() ? api('checkPin', v).then(function (ok) {
    if (ok) store('h9pl_pinok', pinHash(v));
    return ok;
  }, function (e) {
    if (e.network && store('h9pl_pinok')) return pinHash(v) === store('h9pl_pinok');
    if (e.network) throw new Error('ไม่มีเน็ต — ต้องเข้าเมนูตั้งค่าตอนมีเน็ตอย่างน้อย 1 ครั้งก่อน');
    throw e;
  }) : Promise.resolve(v === LOCAL_PIN);
}
function pinHash(v) { var h = 5381; v = 'h9pl:' + v; for (var i = 0; i < v.length; i++) h = ((h << 5) + h + v.charCodeAt(i)) | 0; return String(h >>> 0); }
function adminPin() { try { return sessionStorage.getItem('h9pl_pin') || ''; } catch (e) { return ''; } }
function setAdminPin(v) { try { if (v) sessionStorage.setItem('h9pl_pin', v); else sessionStorage.removeItem('h9pl_pin'); } catch (e) { /* โหมดส่วนตัว */ } }
function openSettings(prefill) {
  function go() {
    S.ed = { loc: '', code: '', mode: 'swap', q: '', note: '' };
    if (prefill) { S.ed.loc = prefill.loc || ''; S.ed.code = prefill.code || ''; }
    setTab('settings');
  }
  if (adminPin()) { go(); return; }
  openModal('<h3>⚙ ตั้งค่า</h3><p class="small muted">ใส่รหัสเพื่อเข้าเมนูตั้งค่า</p>' +
    '<input id="pinIn" class="pin-in" type="password" inputmode="numeric" autocomplete="off" maxlength="12" placeholder="รหัส">' +
    '<p class="small center" id="pinMsg" style="color:var(--red)"></p>' +
    '<div class="actions"><button class="btn" id="pinCancel">ยกเลิก</button><button class="btn primary" id="pinOk">เข้า</button></div>');
  var inp = $('pinIn'); setTimeout(function () { inp.focus(); }, 50);
  $('pinCancel').onclick = closeModal;
  function check() {
    var v = inp.value.trim(); if (!v) return;
    $('pinOk').disabled = true; $('pinMsg').textContent = '';
    var p = verifyPin(v);
    function msg(t) { if ($('pinMsg')) $('pinMsg').textContent = t; if ($('pinOk')) $('pinOk').disabled = false; }
    p.then(function (ok) {
      if (!$('pinIn')) return; // ปิดหน้าต่างไปแล้ว
      if (!ok) { msg('รหัสไม่ถูกต้อง'); inp.select(); beep(false); return; }
      setAdminPin(v); closeModal(); go();
    }, function (e) { msg(e.message); });
  }
  $('pinOk').onclick = check;
  inp.onkeydown = function (e) { if (e.key === 'Enter') { e.preventDefault(); check(); } };
}

function editorBy() { return userName(); }
function partFind(q) {
  var r = resolveScan(q); if (r && r.parts.length) return r.parts;
  var toks = tokens(q); if (!toks.length) return [];
  return PARTS.filter(function (p) {
    for (var i = 0; i < toks.length; i++) if (p.hay.indexOf(toks[i]) < 0) return false;
    return true;
  }).sort(locOrder).slice(0, 8);
}
function partLine(p) {
  return '<b>' + esc(p.code) + '</b> · ' + esc(p.name) + ' <span class="muted small">(' + esc(p.spec) + ')</span>';
}
// รายการเปลี่ยนจากสถานะในตัวแก้ไข: ช่อง T ← Part N · Part เดิมของ T (O) → สลับไปช่องเดิมของ N หรือ รอจัดพื้นที่
function plannedChanges() {
  var E = S.ed, T = E.loc, O = byLoc[T] || null, N = E.code === '-' ? null : (E.code && byCode[E.code] ? byCode[E.code][0] : undefined);
  if (!T || N === undefined) return null;
  if (N && O && N === O) return [];
  var ch = [{ loc: T, code: N ? N.code : '', old: O ? O.code : '' }];
  if (N && N.loc && N.loc !== T) ch.push({ loc: N.loc, code: E.mode === 'swap' && O ? O.code : '', old: N.code });
  return ch;
}

// 🔍 เช็ค Part ซ้ำ (ข้อมูลปัจจุบัน หลังรวมการเปลี่ยนจากเมนูตั้งค่า + Part ใหม่)
// ======== ⬇️ Export Excel (.xlsx) — เขียนไฟล์เอง ไม่ต้องโหลดไลบรารี (zip แบบไม่บีบอัด) ========
var CRC_T = (function () { var t = [], c; for (var n = 0; n < 256; n++) { c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(u8) { var c = 0xFFFFFFFF; for (var i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
function zipStore(files) {   // files: [{ name, data: Uint8Array }]
  var enc = new TextEncoder(), parts = [], central = [], off = 0;
  function u16(v) { return [v & 255, (v >>> 8) & 255]; }
  function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }
  files.forEach(function (f) {
    var nm = enc.encode(f.name), crc = crc32(f.data), n = f.data.length;
    var lh = [].concat([0x50, 0x4b, 3, 4], u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(n), u32(n), u16(nm.length), u16(0));
    parts.push(new Uint8Array(lh), nm, f.data);
    central.push(new Uint8Array([].concat([0x50, 0x4b, 1, 2], u16(20), u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(n), u32(n), u16(nm.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(off))), nm);
    off += lh.length + nm.length + n;
  });
  var csz = 0; central.forEach(function (c) { csz += c.length; });
  var end = new Uint8Array([].concat([0x50, 0x4b, 5, 6], u16(0), u16(0), u16(files.length), u16(files.length), u32(csz), u32(off), u16(0)));
  return new Blob(parts.concat(central, [end]), { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
function xmlEsc(v) { return String(v == null ? '' : v).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, ''); }
function colName(i) { var s = ''; i++; while (i) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
// sheets: [{ name, rows: [[...]], widths: [..] }] · แถวแรก = หัวตาราง (ตัวหนา ตรึงไว้ มีตัวกรอง) · ช่องที่เป็น { link, text } = ลิงก์
function xlsxBlob(sheets) {
  var enc = new TextEncoder(), files = [];
  function add(name, str) { files.push({ name: name, data: enc.encode(str) }); }
  var H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  add('[Content_Types].xml', H + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    sheets.map(function (s, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('') + '</Types>');
  add('_rels/.rels', H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  add('xl/workbook.xml', H + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
    sheets.map(function (s, i) { return '<sheet name="' + xmlEsc(s.name.slice(0, 31)) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</sheets>' +
    '<definedNames>' + sheets.map(function (s, i) { return '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">\'' + xmlEsc(s.name.slice(0, 31)) + '\'!$A$1:$' + colName(s.rows[0].length - 1) + '$' + s.rows.length + '</definedName>'; }).join('') + '</definedNames></workbook>');
  add('xl/_rels/workbook.xml.rels', H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    sheets.map(function (s, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join('') +
    '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  add('xl/styles.xml', H + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F5FBF"/></patternFill></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  sheets.forEach(function (s, si) {
    var last = colName(s.rows[0].length - 1);
    var body = s.rows.map(function (r, ri) {
      return '<row r="' + (ri + 1) + '">' + r.map(function (v, ci) {
        var ref = colName(ci) + (ri + 1), st = ri === 0 ? ' s="1"' : '';
        if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '"' + st + '><v>' + v + '</v></c>';
        if (v && typeof v === 'object' && v.link) {   // { link, text } → ลิงก์กดได้ (สูตร HYPERLINK)
          var q = function (x) { return xmlEsc(String(x).replace(/"/g, '""')); };
          return '<c r="' + ref + '" s="2" t="str"><f>HYPERLINK("' + q(v.link) + '","' + q(v.text || v.link) + '")</f><v>' + xmlEsc(v.text || v.link) + '</v></c>';
        }
        if (v == null || v === '') return ri === 0 ? '<c r="' + ref + '"' + st + '/>' : '';
        return '<c r="' + ref + '" t="inlineStr"' + st + '><is><t xml:space="preserve">' + xmlEsc(v) + '</t></is></c>';
      }).join('') + '</row>';
    }).join('');
    add('xl/worksheets/sheet' + (si + 1) + '.xml', H + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      '<cols>' + s.rows[0].map(function (_, ci) { return '<col min="' + (ci + 1) + '" max="' + (ci + 1) + '" width="' + ((s.widths && s.widths[ci]) || 14) + '" customWidth="1"/>'; }).join('') + '</cols>' +
      '<sheetData>' + body + '</sheetData><autoFilter ref="A1:' + last + s.rows.length + '"/></worksheet>');
  });
  return zipStore(files);
}
function downloadBlob(name, blob) {
  var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); document.body.removeChild(a); }, 1500);
}
// ข้อมูล Location + Part ปัจจุบัน (รวมการเปลี่ยนจากเมนูตั้งค่า + Part ใหม่)
function exportLocationsXlsx() {
  function chg(p) { return p && p.loc !== p.loc0 && !p.isNew ? (p.loc0 || 'รอจัดพื้นที่') : ''; }
  var s1 = [['Location', 'ชั้น', 'ช่อง', 'โครง', 'ล็อก', 'Line', 'รหัส Part', 'Specification', 'ชื่อ', 'กลุ่ม Part', 'Data Status', 'สถานะช่อง', 'เดิมตาม Excel', 'แก้โดย', 'เวลาแก้', 'หมายเหตุ']];
  ALL_LOCS.forEach(function (l) {
    var m = l.match(/L(\d+)-(\d+)/), lv = +m[1], col = +m[2], p = byLoc[l], a = ASSIGN.rows[l] || {};
    var ex = PARTS.filter(function (x) { return x.loc0 === l; })[0];
    s1.push([l, lv, col, frameName(frameOf(lv)), bayOf(col), p ? 'Line ' + p.line : '', p ? p.code : '', p ? p.spec || '' : '', p ? p.name : '', p ? p.grp || '' : '', p ? p.st || '' : '',
      p ? (p.isNew ? 'Part ใหม่' : 'มี Part') : 'ว่าง', ASSIGN.rows[l] ? (ex ? ex.code : 'ว่าง') : '', a.by || '', a.at ? String(a.at).replace('T', ' ').slice(0, 16) : '', a.note || (p && p.note) || '']);
  });
  var s2 = [['รหัส Part', 'Specification', 'ชื่อ', 'Location', 'ชั้น', 'ช่อง', 'Line', 'กลุ่ม Part', 'Data Status', 'ย้ายจาก (Excel)', 'หมายเหตุ']];
  PARTS.slice().sort(locOrder).forEach(function (p) {
    s2.push([p.code, p.spec || '', p.name, p.loc || 'รอจัดพื้นที่', p.loc ? p.lv : '', p.loc ? p.col : '', 'Line ' + p.line, p.grp || '', p.isNew ? 'Part ใหม่ (แจ้งในแอป)' : p.st || '', chg(p), p.note || '']);
  });
  var used = ALL_LOCS.filter(function (l) { return byLoc[l]; }).length, wait = PARTS.filter(function (p) { return !p.loc; }).length;
  var s3 = [['หัวข้อ', 'จำนวน'], ['ช่องทั้งหมด', ALL_LOCS.length], ['ช่องที่มี Part', used], ['ช่องว่าง', ALL_LOCS.length - used], ['Part ทั้งหมด', PARTS.length], ['Part ที่มี Location', PARTS.length - wait], ['รอจัดพื้นที่', wait],
    ['ช่องที่เปลี่ยนจาก Excel', Object.keys(ASSIGN.rows || {}).length], ['Export เมื่อ', nowLocal().replace('T', ' ').slice(0, 16)], ['Export โดย', userName()], ['ซิงค์ Google Sheet ล่าสุด', ASSIGN.syncedAt ? fmtTime(ASSIGN.syncedAt) : '-']];
  downloadBlob('H9-locations-' + nowLocal().slice(0, 10) + '.xlsx', xlsxBlob([
    { name: 'Location ทั้งหมด', rows: s1, widths: [12, 6, 6, 9, 6, 8, 14, 18, 36, 22, 12, 11, 14, 12, 16, 24] },
    { name: 'Part ทั้งหมด', rows: s2, widths: [14, 18, 36, 13, 6, 6, 8, 22, 18, 14, 24] },
    { name: 'สรุป', rows: s3, widths: [26, 18] }
  ]));
}
function dupGroups() {
  function W(v) { return String(v || '').toUpperCase().replace(/[^A-Z0-9ก-๙]/g, ''); }
  function grp(keyOf, keep) {
    var m = {}, out = [];
    PARTS.forEach(function (p) { var k = keyOf(p); if (k) (m[k] = m[k] || []).push(p); });
    Object.keys(m).forEach(function (k) { var a = m[k]; if (a.length > 1 && (!keep || keep(a))) out.push({ key: k, parts: a.slice().sort(locOrder) }); });
    return out.sort(function (a, b) { return locOrder(a.parts[0], b.parts[0]); });
  }
  function distinct(a, f) { var o = {}; a.forEach(function (p) { o[f(p)] = 1; }); return Object.keys(o).length > 1; }
  return [
    { id: 'code', lvl: 'err', t: '❗ รหัสเดียวกันอยู่หลายช่อง', d: '1 Part ควรอยู่ช่องเดียว', g: grp(function (p) { return p.loc ? p.code : ''; }) },
    { id: 'loc', lvl: 'err', t: '❗ ช่องเดียวมีหลาย Part', d: '1 Location ใส่ได้ 1 Part', g: grp(function (p) { return p.loc; }) },
    { id: 'spec', lvl: 'warn', t: '⚠️ Spec เดียวกัน แต่คนละรหัส', d: 'ของชิ้นเดียวกันอาจแยกเก็บ 2 ช่อง', g: grp(function (p) { var k = W(p.spec); return k.length >= 4 ? k : ''; }, function (a) { return distinct(a, function (p) { return p.code; }); }) },
    { id: 'name', lvl: 'info', t: 'ℹ️ ชื่อเหมือนกัน แต่คนละรหัส/Spec', d: 'อาจเป็นคนละรุ่น ตรวจด้วยตา', g: grp(function (p) { return W(p.name); }, function (a) { return distinct(a, function (p) { return W(p.spec) || p.code; }); }) }
  ];
}
// ⏳ Part ที่รอจัดพื้นที่ (ยังไม่มีช่อง) — แตะ 📍 เลือกช่อง → ผังเลือกช่อง → ตัวแก้ด้านบน
// 📋 ช่องที่เปลี่ยนจากไฟล์ Excel — ล่าสุดก่อน · กรองวันที่ / ค้นหา · ผังไฮไลต์ช่องที่เปลี่ยน · แตะช่อง = เปิดในตัวแก้
function chgDayOk(at) {
  var f = S.chgDate || ''; if (!f) return true;
  var d = new Date(), z = function (n) { return ('0' + n).slice(-2); }, ymd = function (x) { return x.getFullYear() + '-' + z(x.getMonth() + 1) + '-' + z(x.getDate()); };
  var day = String(at || '').slice(0, 10), today = ymd(d);
  if (f === 'today') return day === today;
  if (f === 'yday') return day === ymd(new Date(d.getTime() - 864e5));
  if (f === '7d') return day >= ymd(new Date(d.getTime() - 6 * 864e5)) && day <= today;
  return day === f;
}
function chgList() {
  var q = String(S.chgQ || '').toUpperCase().trim();
  return Object.keys(ASSIGN.rows || {}).map(function (l) {
    var r = ASSIGN.rows[l], x = PARTS.filter(function (p) { return p.loc0 === l; })[0], now = byCode[r.code] && byCode[r.code][0];
    return { loc: l, r: r, old: x ? x.code : '', oldName: x ? x.name : '', code: r.code || '', name: now ? now.name : '' };
  }).filter(function (c) {
    return chgDayOk(c.r.at) && (!q || (c.loc + ' ' + c.old + ' ' + c.code + ' ' + c.name + ' ' + c.oldName + ' ' + (c.r.by || '') + ' ' + (c.r.note || '')).toUpperCase().indexOf(q) >= 0);
  }).sort(function (a, b) { return String(b.r.at || '').localeCompare(String(a.r.at || '')) || a.loc.localeCompare(b.loc); });
}
function chgCardHtml(changed) {
  var n = changed.length, open = S.chgOpen;
  var h = '<div class="set-card" id="chgCard"><button type="button" class="wait-hd" id="chgTog"><span>' + (open ? '▼' : '▶') + '</span> <b>📋 ช่องที่เปลี่ยนจาก Excel (' + n + ')</b> <span class="small muted">— ' + (open ? 'แตะเพื่อพับ' : 'แตะเพื่อดู') + '</span></button>';
  if (!open) return h + '</div>';
  if (!n) return h + '<div class="small muted">ยังไม่มี — ทุกช่องตรงตามไฟล์ Excel</div></div>';
  var list = chgList(), set = {}; list.forEach(function (c) { set[c.loc] = 1; });
  var f = S.chgDate || '';
  h += '<div class="filters np-date">' + [['', 'ทั้งหมด'], ['today', 'วันนี้'], ['yday', 'เมื่อวาน'], ['7d', '7 วัน']].map(function (c) {
      return '<button class="fchip' + (f === c[0] ? ' active' : '') + '" data-chgd="' + c[0] + '">' + c[1] + '</button>'; }).join('') +
    '<input type="date" id="chgDay" class="np-day' + (/^\d{4}-/.test(f) ? ' active' : '') + '" value="' + (/^\d{4}-/.test(f) ? f : '') + '" max="' + nowLocal().slice(0, 10) + '"></div>' +
    '<input id="chgQ" class="ed-note" type="text" autocomplete="off" autocapitalize="characters" placeholder="ค้นช่อง / รหัส / ชื่อ / คนแก้" value="' + esc(S.chgQ || '') + '">' +
    '<div class="small muted" style="margin:6px 0 2px">ผังช่องที่เปลี่ยน (สีม่วง) · ' + list.length + (list.length !== n ? ' จาก ' + n : '') + ' ช่อง</div>' +
    rackFramed(function (lv, c, loc) { var p = byLoc[loc]; return { cls: set[loc] ? 'chg' : (p ? 'dim' : ''), attr: set[loc] ? ' data-chgloc="' + loc + '"' : '' }; }, { cls: 'chgmap' });
  h += list.length ? list.map(function (c) {
    var r = c.r;
    return '<div class="chg-row"><button class="l chg-go" data-chgloc="' + esc(c.loc) + '">' + esc(c.loc.replace(/^H9-/, '')) + '</button><div class="m">' +
      '<div><span class="muted">เดิม:</span> ' + esc(c.old || 'ว่าง') + ' → <b>' + esc(c.code || 'ว่าง') + '</b>' + (c.name ? ' <span class="small muted">' + esc(c.name) + '</span>' : '') + '</div>' +
      '<div class="small muted">' + (r.pending ? '<b style="color:var(--amber)">⏳ รอส่ง</b> · ' : '') + '👤 ' + esc(r.by || '-') + (r.at ? ' · ' + esc(String(r.at).replace('T', ' ').slice(0, 16)) : '') + (r.note ? ' · ' + esc(r.note) : '') + '</div></div>' +
      '<button class="btn sm" data-revert="' + esc(c.loc) + '">↩ คืนค่า</button></div>';
  }).join('') : '<div class="small muted">ไม่มีรายการในเงื่อนไขที่เลือก</div>';
  return h + '<div class="actions"><button class="btn" id="chgCsv">⬇️ Export รายการที่เปลี่ยน</button></div></div>';
}
function waitCardHtml() {
  var all = PARTS.filter(function (p) { return !p.loc; }), q = String(S.waitQ || '').toUpperCase().trim();
  var list = all.filter(function (p) { return !q || (p.code + ' ' + p.name + ' ' + (p.spec || '') + ' ' + (p.grp || '')).toUpperCase().indexOf(q) >= 0; })
    .sort(function (a, b) { return String(a.grp).localeCompare(String(b.grp)) || String(a.code).localeCompare(String(b.code)); });
  // ใช้ปุ่มกาง/พับเอง (ไม่ใช้ <details>) — iPhone บางรุ่นกดหัวข้อ <details> แล้วไม่กาง / หน้ารีเฟรชแล้วพับกลับ
  return '<div class="set-card" id="waitCard"><button type="button" class="wait-hd" id="waitTog"><span>' + (S.waitOpen ? '▼' : '▶') + '</span> <b>⏳ Part รอจัดพื้นที่ (' + all.length + ')</b> <span class="small muted">— ' + (S.waitOpen ? 'แตะเพื่อพับ' : 'ยังไม่มีช่องเก็บ แตะเพื่อดู') + '</span></button>' +
    (!S.waitOpen ? '' : all.length ? '<input id="waitQ" class="ed-note" type="text" autocomplete="off" autocapitalize="characters" placeholder="ค้นรหัส / ชื่อ / Spec / กลุ่ม" value="' + esc(S.waitQ || '') + '">' +
      '<div class="small muted" style="margin:4px 0">' + (q ? 'พบ ' + list.length + ' จาก ' + all.length + ' รายการ' : 'เรียงตามกลุ่ม Part') + '</div>' +
      list.map(function (p) {
        return '<div class="chg-row"><div class="m"><div><b>' + esc(p.code) + '</b> · ' + esc(p.name) + '</div>' +
          '<div class="small muted">' + esc(p.spec || '-') + ' · Line ' + esc(p.line) + ' · ' + esc(p.grp || '') + (p.isNew ? ' · 🆕 Part ใหม่' : '') + '</div>' +
          (p.note ? '<div class="small" style="color:var(--amber)">' + esc(p.note) + '</div>' : '') + '</div>' +
          '<div class="np-act"><button class="btn sm" data-waitset="' + p.i + '">📍 เลือกช่อง</button></div></div>';
      }).join('') + (q && !list.length ? '<div class="small muted">ไม่พบ</div>' : '') +
      '<div class="actions"><button class="btn" id="waitCsv">⬇️ Export รายการรอจัดพื้นที่</button></div>'
      : '<div class="small muted">ไม่มี — ทุก Part มีช่องแล้ว</div>') + '</div>';
}
// หัวข้อพับ/กาง (<details>): แอปสลับเอง + จำสถานะ — บน iPhone กดแล้วไม่กาง และหน้ารีเฟรชเบื้องหลัง (เช่นตอนซิงค์) ทำให้พับกลับ
S.openD = S.openD || {};
function detOpen(k, def) { var o = S.openD[k]; return (o === undefined ? def : o) ? ' open' : ''; }
document.addEventListener('click', function (e) {
  var sm = e.target.closest && e.target.closest('summary'); if (!sm) return;
  var d = sm.parentNode; if (!d || d.tagName !== 'DETAILS' || !d.getAttribute('data-k')) return;
  e.preventDefault();
  var k = d.getAttribute('data-k'), on = !d.open;
  if (on) d.setAttribute('open', ''); else d.removeAttribute('open');
  S.openD[k] = on;
  if (k === 'sum') store('h9pl_sum', on ? '1' : '0');
});
function dupCardHtml() {
  var G = dupGroups(), nErr = 0, nAll = 0;
  G.forEach(function (x) { nAll += x.g.length; if (x.lvl === 'err') nErr += x.g.length; });
  var open = S.dupOpen || {};
  return '<div class="set-card" id="dupCard"><h4>🔍 เช็ค Part ซ้ำ</h4>' +
    '<div class="msg ' + (nErr ? 'err' : 'ok') + ' small">' + (nErr ? '❗ เจอที่ผิดกติกา ' + nErr + ' กลุ่ม — ควรแก้' : '✅ ไม่มีรหัสซ้ำช่อง และไม่มีช่องที่มี 2 Part') + '</div>' +
    G.map(function (x) {
      return '<details class="dup-sec ' + x.lvl + '" data-k="dup-' + x.id + '"' + detOpen('dup-' + x.id, x.lvl === 'err' && x.g.length > 0) + '><summary><b>' + x.t + '</b> <span class="dup-n">' + x.g.length + '</span>' +
        '<div class="small muted">' + x.d + '</div></summary>' +
        (x.g.length ? x.g.map(function (g) {
          return '<div class="dup-g">' + g.parts.map(function (p) {
            return '<button class="dup-p" data-duploc="' + esc(p.loc || '') + '" data-dupcode="' + esc(p.code) + '"><span class="dup-l ' + lnCls(p) + '">' + esc(p.loc ? p.loc.replace(/^H9-/, '') : 'รอจัด') + '</span>' +
              '<span class="dup-t"><b>' + esc(p.code) + '</b> · ' + esc(p.name) + '<span class="small muted"> ' + esc(p.spec || '') + '</span></span><span class="dup-go">✏️</span></button>';
          }).join('') + '</div>';
        }).join('') : '<div class="small muted">ไม่พบ</div>') + '</details>';
    }).join('') +
    (nAll ? '<div class="actions"><button class="btn" id="dupCsv">⬇️ Export รายการซ้ำ</button></div>' : '') + '</div>';
}
function renderSettings() {
  if (!adminPin()) { setTab('search'); return; }
  var E = S.ed = S.ed || { loc: '', code: '', mode: 'swap', q: '', note: '' };
  var changed = Object.keys(ASSIGN.rows || {}).sort(), api_ = !!apiUrl();
  var T = E.loc, O = byLoc[T], N = E.code && E.code !== '-' && byCode[E.code] ? byCode[E.code][0] : null;
  var ch = plannedChanges();

  var edit = '<div class="set-card"><h4>✏️ เปลี่ยน Part ของ Location</h4>' +
    '<div class="small muted" style="margin-bottom:4px">กติกา: <b>1 Location ใส่ได้ 1 Part</b> และ 1 Part อยู่ได้ช่องเดียว — ใส่ Part ลงช่องที่มีของ ต้องเลือกว่า Part เดิมจะสลับไปไหน หรือไป "รอจัดพื้นที่"</div>' +
    '<label class="small muted">① Location</label>' +
    '<div class="ck-ngrow"><input id="edLoc" type="text" autocapitalize="characters" autocomplete="off" placeholder="เช่น L3-05" value="' + esc(T ? T.replace(/^H9-/, '') : '') + '">' +
      '<button class="btn" id="edLocOk">เลือก</button></div>';
  if (!T) edit += '<div class="small muted ed-hint">พิมพ์ Location แล้ว ② ช่องค้นหา / 📷 สแกน Part จะขึ้นทันที</div>';
  if (T) {
    edit += '<div class="ed-cur"><div class="big">' + esc(T) + '</div>' +
      '<div class="small">ตอนนี้: ' + (O ? partLine(O) : '<b>ช่องว่าง</b>') + '</div>' +
      (byLoc[T] && O.loc0 !== T ? '<div class="small chgtxt">✏️ เปลี่ยนจาก Excel แล้ว</div>' : '') +
      (ASSIGN.rows[T] ? '' : (function () { var x = PARTS.filter(function (p) { return p.loc0 === T; })[0]; return x && x !== O ? '<div class="small muted">ตาม Excel: ' + esc(x.code) + '</div>' : ''; })()) +
      (O ? '<button class="btn ed-remove" id="edRemove">🗑 เอา Part ออกจากช่องนี้</button>' : '') + '</div>' +
      '<label class="small muted">② Part ใหม่ที่จะใส่ช่องนี้</label>' +
      '<div class="ck-ngrow"><input id="edQ" type="text" autocapitalize="characters" autocomplete="off" placeholder="รหัส / Spec / ชื่อ" value="' + esc(E.q) + '">' +
        '<button class="btn" id="edCam">📷</button></div>' +
      '<div id="edSug"></div>';
    if (N || E.code === '-') {
      edit += '<div class="ed-new">' + (N ? 'Part ใหม่: ' + partLine(N) + '<div class="small">ตอนนี้อยู่ที่: <b>' + esc(N.loc || 'รอจัดพื้นที่') + '</b></div>' : '<b>ทำให้ช่อง ' + esc(T) + ' ว่าง</b>') + '</div>';
      if (N && O && N.loc && N !== O) {
        edit += '<label class="small muted">③ Part เดิมของช่องนี้ (' + esc(O.code) + ') ให้ไปที่</label>' +
          '<div class="seg"><button data-mode="swap" class="' + (E.mode === 'swap' ? 'active' : '') + '">🔁 สลับไป ' + esc(N.loc.replace(/^H9-/, '')) + '</button>' +
          '<button data-mode="wait" class="' + (E.mode === 'wait' ? 'active' : '') + '">⏳ รอจัดพื้นที่</button></div>';
      }
      if (ch && ch.length) {
        edit += '<div class="ed-plan"><div class="small muted">จะบันทึก:</div>' + ch.map(function (c) {
          return '<div>• <b>' + esc(c.loc.replace(/^H9-/, '')) + '</b>: ' + esc(c.old || 'ว่าง') + ' → <b>' + esc(c.code || 'ว่าง') + '</b></div>';
        }).join('') +
          (O && (!N || !N.loc || E.mode === 'wait') && N !== O ? '<div class="small muted">' + esc(O.code) + ' จะไป "รอจัดพื้นที่"</div>' : '') + '</div>' +
          '<input id="edNote" class="ed-note" type="text" maxlength="200" placeholder="หมายเหตุ (ไม่บังคับ)" value="' + esc(E.note) + '">' +
          '<div class="actions"><button class="btn" id="edCancel">ยกเลิก</button><button class="btn primary" id="edSave">💾 บันทึก</button></div>';
      } else if (ch) edit += '<div class="msg idle">Part นี้อยู่ช่องนี้อยู่แล้ว</div>';
    }
  }
  edit += '</div>';

  var npShown = npFiltered(), npf = S.npDate || '';
  var npChips = [['', 'ทั้งหมด'], ['today', 'วันนี้'], ['yday', 'เมื่อวาน'], ['7d', '7 วัน']].map(function (c) {
    return '<button class="fchip' + (npf === c[0] ? ' active' : '') + '" data-npd="' + c[0] + '">' + c[1] + '</button>';
  }).join('');
  var newList = '<div class="set-card"><h4>🆕 Part ใหม่ที่แจ้ง (' + (npf ? npShown.length + ' จาก ' : '') + NEWP.length + ')</h4>' +
    (NEWP.length ? '<div class="filters np-date">' + npChips +
      '<input type="date" id="npDay" class="np-day' + (/^\d{4}-/.test(npf) ? ' active' : '') + '" value="' + (/^\d{4}-/.test(npf) ? npf : '') + '" max="' + nowLocal().slice(0, 10) + '"></div>' : '') +
    (NEWP.length && !npShown.length ? '<div class="small muted">ไม่มีรายการในวันที่เลือก</div>' : '') +
    (npShown.length ? npShown.slice().sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); }).map(function (n) {
      var p = byCode[n.code] && byCode[n.code][0];
      return '<div class="chg-row"><div class="m"><div><b>' + esc(n.code) + '</b> ' + esc(n.name || '') + '</div>' +
        '<div class="small muted">' + (n.pending ? '<b style="color:var(--amber)">⏳ รอส่ง</b> · ' : '') + 'แจ้งโดย ' + esc(n.by) + ' · ' + esc(String(n.at).replace('T', ' ').slice(0, 16)) +
          (n.found ? ' · พบที่ ' + esc(n.found.replace(/^H9-/, '')) : '') + (n.note ? ' · ' + esc(n.note) : '') + '</div>' +
        '<div class="small">Location: <b>' + esc(p && p.loc ? p.loc : 'ยังไม่กำหนด') + '</b></div></div>' +
        '<div class="np-act"><button class="btn sm" data-npset="' + esc(n.code) + '">📍 กำหนด</button>' +
        (n.pending ? '' : '<button class="btn sm" data-npdel="' + esc(n.code) + '">🗑</button>') + '</div></div>';
    }).join('') + '<div class="actions"><button class="btn" id="npCsv">⬇️ Export ' + (npf ? 'ตามวันที่ที่เลือก (' + npShown.length + ')' : 'รายการ Part ใหม่') + '</button></div>'
      : NEWP.length ? '' : '<div class="small muted">ยังไม่มี — สแกน Part ที่ไม่มีในระบบแล้วกด "➕ แจ้ง Part ใหม่"</div>') + '</div>';
  var list = chgCardHtml(changed);

  $('main').innerHTML =
    '<div class="set-head"><button class="btn sm" id="setBack">← กลับ</button><b>⚙ ตั้งค่า</b><button class="btn sm" id="setLock">🔒 ออก</button></div>' +
    '<div class="set-card"><div class="set-status ' + (api_ ? 'on' : 'off') + '">' +
      (api_ ? (navigator.onLine === false ? '📴 ออฟไลน์ — บันทึกได้ จะส่งขึ้น Google Sheet ให้เองเมื่อมีเน็ต' : '🟢 เชื่อม Google Sheet แล้ว — ทุกเครื่องเห็นการเปลี่ยน') : '🟠 ยังไม่ได้ต่อ Google Sheet — การเปลี่ยนเก็บในเครื่องนี้เท่านั้น') + '</div>' +
      (pendingCount() ? '<div class="msg warn small">⏳ รอส่งขึ้น Google Sheet ' + pendingCount() + ' รายการ <button class="btn sm" id="setFlush">ส่งตอนนี้</button></div>' : '') +
      (api_ ? '<div class="small muted">ซิงค์ล่าสุด: ' + (ASSIGN.syncedAt ? fmtTime(ASSIGN.syncedAt) : '-') + ' <button class="btn sm" id="setSync">🔄 ซิงค์</button></div>' +
        (syncErr ? '<div class="msg err small">ดึงข้อมูลจาก Google Sheet ไม่สำเร็จ: ' + esc(syncErr) + '</div>' : '') : '') +
      '<div class="small">ผู้แก้ไข: <b>👤 ' + esc(editorBy()) + '</b> <span class="muted">(เปลี่ยนได้ที่ชื่อมุมขวาบน)</span></div></div>' +
    edit +
    '<div class="set-card"><h4>⬇️ Export ข้อมูล Location / Part</h4><div class="small muted">ไฟล์ Excel (.xlsx) 3 ชีท: Location ทั้งหมด ' + ALL_LOCS.length + ' ช่อง (รวมช่องว่าง) · Part ทั้งหมด ' + PARTS.length + ' รายการ (รวมรอจัดพื้นที่) · สรุป — ข้อมูลปัจจุบันรวมการเปลี่ยนช่องแล้ว</div>' +
      '<div class="actions"><button class="btn primary" id="xlsxExp">⬇️ Export Excel</button></div></div>' +
    list + waitCardHtml() + dupCardHtml() + newList +
    (api_ ? '<div class="set-card"><h4>🕘 ประวัติการเปลี่ยน</h4><div id="logBox"><button class="btn" id="logLoad">ดูประวัติล่าสุด</button></div></div>' : '') +
    '<details class="set-card" data-k="adv"' + detOpen('adv', false) + '><summary><b>ขั้นสูง</b></summary>' +
      '<label class="small muted">Apps Script URL (/exec) — ว่าง = ใช้ค่าใน js/config.js</label>' +
      '<input id="setApi" class="ed-note" type="url" placeholder="https://script.google.com/macros/s/…/exec" value="' + esc(store('h9pl_api_url') || '') + '">' +
      '<div class="actions"><button class="btn" id="setApiSave">บันทึก URL</button></div></details>';

  // ----- ผูกปุ่ม -----
  $('setBack').onclick = function () { setTab('search'); };
  // แตะ Part ในรายการซ้ำ → เปิดช่องนั้นในตัวแก้ด้านบน (เปลี่ยน / เอาออก) · Part ที่รอจัดพื้นที่ → เลือกช่องให้
  if ($('chgTog')) $('chgTog').onclick = function () { S.chgOpen = !S.chgOpen; renderSettings(); if (S.chgOpen && $('chgCard')) $('chgCard').scrollIntoView({ block: 'start', behavior: 'smooth' }); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-chgd]'), function (b) { b.onclick = function () { S.chgDate = b.getAttribute('data-chgd'); renderSettings(); }; });
  if ($('chgDay')) $('chgDay').onchange = function () { S.chgDate = this.value || ''; renderSettings(); };
  if ($('chgQ')) $('chgQ').oninput = function () {
    S.chgQ = this.value; var pos = this.selectionStart; renderSettings();
    var n = $('chgQ'); if (n) { n.focus(); try { n.setSelectionRange(pos, pos); } catch (e) { /* ok */ } }
  };
  Array.prototype.forEach.call(document.querySelectorAll('[data-chgloc]'), function (b) {
    b.onclick = function () { S.ed = { loc: b.getAttribute('data-chgloc'), code: '', mode: 'swap', q: '', note: '' }; renderSettings(); window.scrollTo(0, 0); };
  });
  if ($('chgCsv')) $('chgCsv').onclick = function () {
    var rows = [['Location', 'เดิม (Excel)', 'ชื่อเดิม', 'ตอนนี้', 'ชื่อ', 'แก้โดย', 'เวลา', 'หมายเหตุ', 'สถานะ']];
    chgList().forEach(function (c) { rows.push([c.loc, c.old || 'ว่าง', c.oldName, c.code || 'ว่าง', c.name, c.r.by || '', String(c.r.at || '').replace('T', ' ').slice(0, 16), c.r.note || '', c.r.pending ? 'รอส่ง' : '']); });
    downloadCsv('H9-changes-' + nowLocal().slice(0, 10) + '.csv', rows);
  };
  if ($('waitTog')) $('waitTog').onclick = function () { S.waitOpen = !S.waitOpen; renderSettings(); if (S.waitOpen && $('waitCard')) $('waitCard').scrollIntoView({ block: 'start', behavior: 'smooth' }); };
  if ($('waitQ')) $('waitQ').oninput = function () {
    S.waitQ = this.value; var pos = this.selectionStart; renderSettings();
    var n = $('waitQ'); if (n) { n.focus(); try { n.setSelectionRange(pos, pos); } catch (e) { /* ok */ } }
  };
  Array.prototype.forEach.call(document.querySelectorAll('[data-waitset]'), function (b) {
    b.onclick = function () { openSlotPicker(PARTS[+b.getAttribute('data-waitset')]); };
  });
  if ($('waitCsv')) $('waitCsv').onclick = function () {
    var rows = [['รหัส Part', 'ชื่อ', 'Specification', 'Line', 'กลุ่ม Part', 'หมายเหตุ']];
    PARTS.filter(function (p) { return !p.loc; }).forEach(function (p) { rows.push([p.code, p.name, p.spec || '', 'Line ' + p.line, p.grp || '', p.note || '']); });
    downloadCsv('H9-waiting-' + nowLocal().slice(0, 10) + '.csv', rows);
  };
  Array.prototype.forEach.call(document.querySelectorAll('[data-dupcode]'), function (b) {
    b.onclick = function () {
      var l = b.getAttribute('data-duploc'), c = b.getAttribute('data-dupcode');
      S.ed = { loc: l, code: l ? '' : c, keep: !l, mode: 'swap', q: '', note: '' };
      renderSettings(); window.scrollTo(0, 0);
      setTimeout(function () { var el = $(l ? 'edQ' : 'edLoc'); if (el) el.focus(); }, 50);
    };
  });
  $('xlsxExp').onclick = function () { try { exportLocationsXlsx(); toast('กำลังดาวน์โหลดไฟล์ Excel'); } catch (e) { toast('Export ไม่สำเร็จ: ' + e.message, 4000); } };
  if ($('dupCsv')) $('dupCsv').onclick = function () {
    var rows = [['ประเภท', 'กลุ่ม', 'Location', 'รหัส', 'ชื่อ', 'Spec']];
    dupGroups().forEach(function (x) { x.g.forEach(function (g, i) { g.parts.forEach(function (p) { rows.push([x.t.replace(/^\S+\s/, ''), i + 1, p.loc || 'รอจัดพื้นที่', p.code, p.name, p.spec || '']); }); }); });
    downloadCsv('H9-duplicates-' + nowLocal().slice(0, 10) + '.csv', rows);
  };
  $('setLock').onclick = function () { setAdminPin(''); setTab('search'); toast('ออกจากเมนูตั้งค่าแล้ว'); };
  if ($('setFlush')) $('setFlush').onclick = function () {
    this.disabled = true;
    flushPending().then(function () { renderSettings(); }, function (e) { toast(e.message, 3500); renderSettings(); });
  };
  if ($('setSync')) $('setSync').onclick = function () {
    this.disabled = true;
    syncAssignments(true).then(function () { toast('ซิงค์แล้ว'); renderSettings(); }, function (e) { toast(e.message, 3500); renderSettings(); });
  };
  function pickLoc() {
    var l = normLoc($('edLoc').value);
    if (!locExists(l)) { toast('ไม่มี Location นี้ในผัง (เช่น L3-05)', 2500); return; }
    var keep = E.keep || (!E.loc && E.code); E.loc = l; if (!keep) E.code = ''; E.keep = false; E.q = ''; E.mode = 'swap'; renderSettings(); if (!keep) focusPart();
  }
  function focusPart() { setTimeout(function () { if ($('edQ')) { $('edQ').focus(); $('edQ').scrollIntoView({ block: 'center', behavior: 'smooth' }); } }, 30); }
  $('edLocOk').onclick = pickLoc;
  $('edLoc').oninput = function () {
    var l = normLoc(this.value);
    if (locExists(l) && l !== E.loc && /\d{2}$/.test(this.value.trim())) { var keep = E.keep || (!E.loc && E.code); E.loc = l; if (!keep) E.code = ''; E.keep = false; E.q = ''; E.mode = 'swap'; renderSettings(); if (!keep) focusPart(); }
  };
  $('edLoc').onkeydown = function (e) { if (e.key === 'Enter') { e.preventDefault(); pickLoc(); } };
  if ($('edQ')) {
    var sug = function () {
      var q = $('edQ').value; E.q = q;
      var list = q.trim() ? partFind(q) : [];
      $('edSug').innerHTML = list.map(function (p) {
        return '<button class="sug" data-pc="' + esc(p.code) + '">' + partLine(p) + '<div class="small muted">อยู่ที่: ' + esc(p.loc || 'รอจัดพื้นที่') + '</div></button>';
      }).join('') + (q.trim() && !list.length ? '<div class="small muted">ไม่พบ Part</div>' : '');
      Array.prototype.forEach.call(document.querySelectorAll('[data-pc]'), function (b) {
        b.onclick = function () { E.code = b.getAttribute('data-pc'); E.q = ''; E.mode = 'swap'; renderSettings(); };
      });
    };
    $('edQ').oninput = sug;
    $('edQ').onkeydown = function (e) {
      if (e.key !== 'Enter') return; e.preventDefault();
      var list = partFind($('edQ').value); if (list.length === 1) { E.code = list[0].code; E.q = ''; renderSettings(); }
    };
    if (E.q) sug();
    $('edCam').onclick = function () {
      openCameraScanner(function (t) {
        var r = resolveScan(t);
        if (!r) { beep(false); toast('ไม่พบ Part: ' + t, 3000); return; }
        beep(true); E.code = r.parts[0].code; E.q = ''; renderSettings();
      }, { title: 'สแกนป้าย Part ใหม่' });
    };
    // เอา Part ออกจากช่อง: ช่องว่าง · Part ไป "รอจัดพื้นที่" (กดครั้งเดียว ยืนยันแล้วบันทึกเลย)
    if ($('edRemove')) $('edRemove').onclick = function () {
      var o = byLoc[E.loc]; if (!o) return;
      if (!confirm('เอา ' + o.code + ' (' + o.name + ') ออกจากช่อง ' + E.loc + '?\n\nช่องนี้จะว่าง และ Part จะไปอยู่ "รอจัดพื้นที่"')) return;
      var btn = this; btn.disabled = true; btn.textContent = 'กำลังบันทึก…';
      saveChanges([{ loc: E.loc, code: '', old: o.code }], editorBy(), 'เอา Part ออกจากช่อง').then(function (res) {
        beep(true); toast((res && res.queued ? '📴 บันทึกในเครื่องแล้ว จะส่งเมื่อมีเน็ต: ' : '🗑 เอาออกแล้ว: ') + o.code + ' ออกจาก ' + E.loc.replace(/^H9-/, '') + ' → รอจัดพื้นที่', 4000);
        E.code = ''; E.q = ''; renderSettings();
      }, function (e) { beep(false); toast(e.message, 4000); btn.disabled = false; btn.textContent = '🗑 เอา Part ออกจากช่องนี้'; });
    };
  }
  Array.prototype.forEach.call(document.querySelectorAll('[data-mode]'), function (b) {
    b.onclick = function () { E.mode = b.getAttribute('data-mode'); renderSettings(); };
  });
  if ($('edNote')) $('edNote').oninput = function () { E.note = this.value; };
  if ($('edCancel')) $('edCancel').onclick = function () { E.code = ''; E.q = ''; E.note = ''; renderSettings(); };
  if ($('edSave')) $('edSave').onclick = function () {
    var by = editorBy();
    var changes = plannedChanges(); if (!changes || !changes.length) return;
    var btn = this; btn.disabled = true; btn.textContent = 'กำลังบันทึก…';
    saveChanges(changes, by, E.note).then(function (res) {
      beep(true); toast((res && res.queued ? '📴 บันทึกในเครื่องแล้ว จะส่งขึ้น Google Sheet เมื่อมีเน็ต: ' : 'บันทึกแล้ว: ') + changes.map(function (c) { return c.loc.replace(/^H9-/, '') + ' → ' + (c.code || 'ว่าง'); }).join(' · '), 4000);
      E.code = ''; E.q = ''; E.note = ''; renderSettings();
    }, function (e) { beep(false); toast(e.message, 4000); btn.disabled = false; btn.textContent = '💾 บันทึก'; });
  };
  Array.prototype.forEach.call(document.querySelectorAll('[data-revert]'), function (b) {
    b.onclick = function () {
      var l = b.getAttribute('data-revert'), by = editorBy();
      if (!confirm('คืนค่าช่อง ' + l + ' กลับไปตามไฟล์ Excel?')) return;
      b.disabled = true;
      revertChange(l, by).then(function (res) { toast('คืนค่า ' + l + (res && res.queued ? ' (รอส่งเมื่อมีเน็ต)' : ' แล้ว')); renderSettings(); }, function (e) { toast(e.message, 4000); b.disabled = false; });
    };
  });
  if ($('npCsv')) $('npCsv').onclick = exportNewParts;
  Array.prototype.forEach.call(document.querySelectorAll('[data-npd]'), function (b) {
    b.onclick = function () { S.npDate = b.getAttribute('data-npd'); renderSettings(); };
  });
  if ($('npDay')) $('npDay').onchange = function () { S.npDate = this.value || ''; renderSettings(); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-npset]'), function (b) {
    b.onclick = function () {
      var n = newPartOf(b.getAttribute('data-npset')), p = byCode[n.code] && byCode[n.code][0];
      E.code = n.code; E.q = ''; E.loc = p && p.loc ? p.loc : (n.found || ''); E.mode = 'swap';
      if (!E.loc) { E.keep = true; toast('พิมพ์ Location ที่จะเก็บ Part นี้', 2500); }
      renderSettings();
      setTimeout(function () { var el = E.loc ? $('edSave') : $('edLoc'); if (el) { el.scrollIntoView({ block: 'center' }); if (!E.loc) el.focus(); } }, 30);
    };
  });
  Array.prototype.forEach.call(document.querySelectorAll('[data-npdel]'), function (b) {
    b.onclick = function () {
      var code = b.getAttribute('data-npdel');
      if (!confirm('ลบ ' + code + ' ออกจากรายการ Part ใหม่?\n(เช่น เพิ่มลงไฟล์ Excel แล้ว หรือแจ้งผิด)')) return;
      if (!apiUrl()) { NEWP = NEWP.filter(function (n) { return n.code !== code; }); saveNewParts(); renderSettings(); return; }
      b.disabled = true;
      api('deleteNewPart', adminPin(), editorBy(), code).then(function (rows) { setNewParts(rows); toast('ลบ ' + code + ' แล้ว (หายจากการค้นหาหลังเปิดแอปใหม่)', 3500); renderSettings(); },
        function (e) { toast(e.message, 3500); b.disabled = false; });
    };
  });
  if ($('logLoad')) $('logLoad').onclick = function () {
    $('logBox').innerHTML = '<div class="small muted">กำลังโหลด…</div>';
    api('getLog', 50).then(function (rows) {
      var A = { assign: 'ใส่', clear: 'ทำให้ว่าง', revert: 'คืนค่า Excel', new_part: '🆕 แจ้ง Part ใหม่', delete_new_part: 'ลบ Part ใหม่' };
      $('logBox').innerHTML = rows.length ? rows.map(function (r) {
        return '<div class="log-row"><b>' + esc(String(r.loc).replace(/^H9-/, '')) + '</b> ' + esc(A[r.action] || r.action) + ': ' + esc(r.old || 'ว่าง') + ' → <b>' + esc(r.code || (r.action === 'revert' ? 'ตาม Excel' : 'ว่าง')) + '</b>' +
          '<div class="small muted">' + esc(String(r.at).replace('T', ' ').slice(0, 16)) + ' · ' + esc(r.by) + (r.note ? ' · ' + esc(r.note) : '') + '</div></div>';
      }).join('') : '<div class="small muted">ยังไม่มีประวัติ</div>';
    }, function (e) { $('logBox').innerHTML = '<div class="small" style="color:var(--red)">' + esc(e.message) + '</div>'; });
  };
  $('setApiSave').onclick = function () {
    var v = $('setApi').value.trim();
    if (v && !/^https:\/\/script\.google\.com\/.+\/exec$/.test(v)) { toast('URL ต้องเป็น https://script.google.com/…/exec', 3000); return; }
    store('h9pl_api_url', v); ASSIGN.syncedAt = 0; setAdminPin('');
    toast('บันทึก URL แล้ว — กรุณาใส่รหัสใหม่', 3000); setTab('search');
    syncAssignments(true).catch(function (e) { toast(e.message, 3500); });
  };
}

// บันทึก: มี Google Sheet → ส่งเซิร์ฟเวอร์ (ตรวจรหัส + เก็บประวัติ) แล้วใช้ข้อมูลที่ตอบกลับ · ไม่มี → เก็บในเครื่อง
// ออนไลน์ก่อน: ส่งขึ้น Google Sheet ทันที · ส่งไม่ได้เพราะไม่มีเน็ต → เก็บในคิว (ใช้ผลในเครื่องทันที) แล้วส่งให้เองเมื่อกลับมามีเน็ต · คืนค่า { queued: true }
function sendAfterQueue(op) {
  queueOp(op);
  return flushPending().then(function () { return pendingCount() ? { queued: true } : {}; }, function () { return { queued: true }; });
}
function oneToOneError(changes) {
  var occ = {}, where = {}, i, l, c;
  Object.keys(byLoc).forEach(function (k) { occ[k] = byLoc[k].code; });
  for (i = 0; i < changes.length; i++) occ[changes[i].loc] = changes[i].code || '';
  for (l in occ) {
    c = occ[l]; if (!c) continue;
    if (where[c]) return 'Part ' + c + ' จะอยู่ 2 ช่อง (' + where[c].replace(/^H9-/, '') + ' และ ' + l.replace(/^H9-/, '') + ') — 1 Part อยู่ได้ช่องเดียว';
    where[c] = l;
  }
  return '';
}
function saveChanges(changes, by, note) {
  var bad = oneToOneError(changes);
  if (bad) return Promise.reject(new Error(bad));
  var op = { type: 'save', changes: changes, by: by, note: note || '', at: nowLocal(), pin: adminPin() };
  if (!apiUrl()) { applyOpLocal(op); ASSIGN.local = true; saveAssign(); applyAssignments(); return Promise.resolve({}); }
  if (pendingCount()) return sendAfterQueue(op); // มีรายการค้าง → ส่งตามลำดับ
  return api('saveAssignments', op.pin, by, changes, op.note).then(setAssignRows, function (e) {
    if (!e.network) throw e;
    queueOp(op); return { queued: true };
  });
}
function revertChange(loc, by) {
  var r = ASSIGN.rows[loc] || {}, x = PARTS.filter(function (p) { return p.loc0 === loc; })[0];
  var op = { type: 'revert', loc: loc, by: by, oldCode: r.code || '', newCode: x ? x.code : '', at: nowLocal(), pin: adminPin() };
  if (!apiUrl()) { applyOpLocal(op); saveAssign(); applyAssignments(); return Promise.resolve({}); }
  if (pendingCount()) return sendAfterQueue(op); // มีรายการค้าง → ส่งตามลำดับ
  return api('revertAssignment', op.pin, by, loc, op.oldCode, op.newCode).then(setAssignRows, function (e) {
    if (!e.network) throw e;
    queueOp(op); return { queued: true };
  });
}

// ======================= 📊 ยอด Kingdee (ดูอย่างเดียว) =======================
// แหล่งเดียวกับแอป PDA Location Scan: OnHand-Inventory-Planner (ระบบดึงจาก Kingdee ทุก 10 นาที)
// ช่องคลัง (storage) ใน Kingdee ตั้งตามช่องจริงของชั้นวาง H9 แต่ไม่มีคำว่า H9- ข้างหน้า: L1-08 = H9-L1-08 → เทียบรายช่องได้
// เก็บแถวของรหัสที่มีในแอปนี้ + แถวที่อยู่ช่อง L (แม้รหัสไม่ตรงผัง) ไว้ในเครื่อง → ดูได้ตอนออฟไลน์ (ยอด ณ เวลาที่โหลดล่าสุด)
var KD_URL = 'https://somrudeebanthao09.github.io/OnHand-Inventory-Planner/OnHandSeed.js';
var KD_H9_WH = 'H9 Assembly-Workshop Warehouse';
var KD_H9_WHS = [KD_H9_WH, 'H9组装-线边库'];   // คลังของ H9 ใน Kingdee (ชื่ออังกฤษ / จีน)
// ช่องคลัง Kingdee → Location ในแอป (L1-8 / L1-08 / H9-L1-08 → H9-L1-08) · ไม่ใช่ช่อง H9 → ''
function kdLoc(storage) {
  var m = String(storage || '').trim().toUpperCase().match(/^(?:H9-?)?L(\d+)-(\d+)$/);
  return m ? 'H9-L' + (+m[1]) + '-' + ('0' + (+m[2])).slice(-2) : '';
}
function kdIsH9(r) { return KD_H9_WHS.indexOf(r[3]) >= 0 || !!kdLoc(r[4]); }
// ยอดใช้ได้ใน Kingdee ที่ช่องนี้ (ถ้าให้ code = เฉพาะ Part นั้น)
function kdLocQty(loc, code) {
  var t = 0, L = KD.locRows && KD.locRows[loc];
  (L || []).forEach(function (r) { if ((!code || r[6] === code) && kdUsable(r)) t += Number(r[1]) || 0; });
  return KD.snap ? t : '';
}
// ช่องปน: ใน Kingdee ช่องนี้มีหลาย Material code หรือหลาย Spec (รวม Part ในผัง) → null ถ้าไม่ปน
function slotMix(loc) {
  if (!loc || !KD.snap) return null;
  var p = byLoc[loc], codes = {}, specs = {};
  if (p) codes[p.code] = 1;
  (KD.locRows && KD.locRows[loc] || []).forEach(function (r) { if (kdUsable(r)) codes[r[6]] = 1; });
  var cl = Object.keys(codes);
  cl.forEach(function (c) { var sp = partSpec(c, byCode[c]); if (sp) specs[String(sp).trim().toUpperCase()] = sp; });
  var sl = Object.keys(specs).map(function (k) { return specs[k]; });
  return cl.length > 1 || sl.length > 1 ? { codes: cl, specs: sl } : null;
}
function mixTitle(m) { return 'ช่องนี้ใน Kingdee มี ' + m.codes.length + ' Material code' + (m.specs.length > 1 ? ' / ' + m.specs.length + ' Spec' : '') + ': ' + m.codes.join(', '); }
function mixBadge(loc) { var m = slotMix(loc); return m ? '<span class="mix-bang" title="' + esc(mixTitle(m)) + '">!</span>' : ''; }
// แถว Kingdee ทั้งหมดแยกตามช่อง (คำนวณใหม่เมื่อโหลดยอด) · แถว: [lot, qty, unit, warehouse, storage, status, code]
function kdIndexLocs() {
  var L = {};
  Object.keys(KD.rows || {}).forEach(function (c) {
    KD.rows[c].forEach(function (r) { var l = kdLoc(r[4]); if (l) (L[l] = L[l] || []).push(r.concat([c])); });
  });
  KD.locRows = L;
}
var KD_CHECK_MS = 60000;
var KD = (function () {
  try { var d = JSON.parse(localStorage.getItem('h9pl_kd') || 'null'); if (d && d.rows) return d; } catch (e) { /* ไม่มี/เสีย */ }
  return { rows: {}, snap: '', lastMod: '' };
})();
// ชื่อ / Spec ของทุกรหัสที่มีใน Kingdee (~1,500 รหัส) — ใช้เติมฟอร์มแจ้ง Part ใหม่เมื่อไม่พบใน BOM
// หน่วยของ Part จาก Kingdee (EA / KG / M …) — ตรวจจากยอดคงคลังอัตโนมัติ
var UNIT_TH = { EA: 'ชิ้น', PC: 'ชิ้น', PCS: 'ชิ้น', KG: 'กก.', G: 'กรัม', M: 'เมตร', MM: 'มม.', L: 'ลิตร', ROLL: 'ม้วน', SET: 'ชุด', BOX: 'กล่อง', PAIR: 'คู่', SHEET: 'แผ่น' };
function normUnit(u) { u = String(u || '').trim().toUpperCase().replace(/\.$/, ''); return u === 'EACH' ? 'EA' : u === 'PCS' || u === 'PC' ? 'EA' : u; }
function partUnit(p) { var n = p && KD_NAMES && KD_NAMES[p.code]; return n && n[2] ? normUnit(n[2]) : ''; }
function unitLbl(u) { return u ? (UNIT_TH[u] ? UNIT_TH[u] + ' (' + u + ')' : u) : ''; }
var KD_NAMES = (function () { try { return JSON.parse(localStorage.getItem('h9pl_kdnames') || 'null'); } catch (e) { return null; } })();
KD.loading = false; KD.err = ''; KD.checkedAt = 0; KD.checking = false; kdIndexLocs();
// แถว: [lot, qty, unit, warehouse, storage, status]
function kdSave() { store('h9pl_kd', JSON.stringify({ rows: KD.rows, snap: KD.snap, lastMod: KD.lastMod })); }
function kdUsable(r) { return r[5] === 'Available' && !/defective|scrap/i.test(r[3]); }
function kdShortWh(w) {
  return String(w || '').replace(/ Warehouse$/i, '').replace('Semi-finished Product', 'Semi-FG').replace('Customer Supplied Material', 'Customer Supplied')
    .replace('H9 Assembly-Workshop', 'H9 Workshop').replace('H9组装-线边库', 'H9 Line-side (线边库)').replace('Purchased parts', 'Purchased');
}
function kdFmt(n) { n = Number(n) || 0; return n % 1 ? n.toLocaleString(undefined, { maximumFractionDigits: 2 }) : n.toLocaleString(); }
// สรุปของ 1 รหัส: h9 = ยอดใช้ได้ในคลัง H9 Workshop · other = ยอดใช้ได้คลังอื่น · bad = ชำรุด/เศษ
function kdSum(code) {
  var rows = KD.rows[code] || [], s = { h9: 0, other: 0, bad: 0, unit: '', n: rows.length };
  rows.forEach(function (r) {
    s.unit = s.unit || r[2];
    if (!kdUsable(r)) s.bad += r[1]; else if (kdIsH9(r)) s.h9 += r[1]; else s.other += r[1];
  });
  return s;
}
function kdWhen(iso) {
  var d = new Date(iso); if (isNaN(d)) return '-';
  var z = function (n) { return ('0' + n).slice(-2); };
  return z(d.getDate()) + '/' + z(d.getMonth() + 1) + ' ' + z(d.getHours()) + ':' + z(d.getMinutes());
}
var kdPromise = null;
function loadKd(force) {
  if (KD.loading && kdPromise) return kdPromise;   // กำลังโหลดอยู่ → รอรอบเดิม (Export ต้องรอให้ยอดใหม่มาถึงจริง)
  KD.loading = true; KD.err = ''; kdRefresh();
  return kdPromise = fetch(KD_URL + (force ? '?t=' + Date.now() : ''), { cache: force ? 'no-store' : 'default' }).then(function (r) {
    if (!r.ok) throw new Error('HTTP ' + r.status);
    var lm = r.headers.get('Last-Modified'); if (lm) KD.lastMod = lm;
    return r.text();
  }).then(function (t) {
    var d = JSON.parse(t.slice(t.indexOf('{'), t.lastIndexOf('}') + 1)), rows = {}, names = {};
    (d.inventory || []).forEach(function (r) {
      var code = String(r.partCode || r.materialCode || '').trim().toUpperCase();
      if (code && !names[code]) names[code] = [String(r.partName || r.materialName || ''), String(r.specification || ''), String(r.unit || '').trim()];
      if (!byCode[code] && !kdLoc(r.storage)) return;
      var q = Number(r.onHandQty != null ? r.onHandQty : r.onHand); if (!q) return;
      (rows[code] = rows[code] || []).push([String(r.lotNumber || '').trim(), q, String(r.unit || ''), String(r.warehouse || ''), String(r.storage || '').trim(), String(r.status || '')]);
    });
    KD.rows = rows; KD.snap = d.snapshotAt || ''; KD.loading = false; KD.checkedAt = Date.now(); kdIndexLocs();
    KD_NAMES = names; store('h9pl_kdnames', JSON.stringify(names));
    kdSave(); kdRefresh(); kdLineSync();
  }).catch(function (e) {
    KD.loading = false; KD.err = 'ดึงยอด Kingdee ไม่ได้: ' + (e.message || e); kdRefresh();
  });
}
// ทุก 1 นาที (เฉพาะตอนเปิดแท็บ Kingdee) ถามแค่ "ไฟล์ต้นทางเปลี่ยนเมื่อไร" (HEAD) → เปลี่ยนแล้วค่อยโหลดไฟล์จริง
function kdCheck() {
  if (KD.checking || KD.loading) return;
  if (!KD.snap || !KD.lastMod) { loadKd(true); return; }
  KD.checking = true;
  fetch(KD_URL + '?h=' + Date.now(), { method: 'HEAD', cache: 'no-store' }).then(function (r) {
    KD.checking = false; KD.checkedAt = Date.now();
    var tNew = Date.parse(r.ok && r.headers.get('Last-Modified') || ''), tOld = Date.parse(KD.lastMod || '');
    if (tNew && (!tOld || tNew - tOld > 5000)) loadKd(true);
  }, function () { KD.checking = false; KD.checkedAt = Date.now(); });
}
// ส่งยอด Kingdee ใน H9组装-线边库 ต่อ Part (เฉพาะ Part ในผัง) ให้ระบบเทียบรอบก่อน → ยอดเพิ่ม = WH โอนเข้า (kdin)
var KD_LINE_WH = 'H9组装-线边库';
function kdLineSync() {
  if (!apiUrl() || !KD.snap || store('h9pl_kdline_sent') === KD.snap) return Promise.resolve();
  var sums = {}, ws = {};
  Object.keys(byCode).forEach(function (c) { sums[c] = 0; ws[c] = 0; });
  Object.keys(KD.rows || {}).forEach(function (c) {
    if (!(c in sums)) return;
    KD.rows[c].forEach(function (r) { if (r[3] === KD_LINE_WH) sums[c] += Number(r[1]) || 0; else if (r[3] === KD_H9_WH) ws[c] += Number(r[1]) || 0; });
  });
  var snap = KD.snap;
  if (kdLineSync.busy === snap) return Promise.resolve();
  kdLineSync.busy = snap;
  return api('syncKdLine', userName(), snap, sums, ws).then(function (moves) {
    kdLineSync.busy = '';
    store('h9pl_kdline_sent', snap);
    if (moves) { kdLineSync.moves = moves; kdLineSync.at = Date.now(); }
    if (RF.data && moves) { RF.data.moves = moves; saveRefillCache(); renderRefillIfActive(); renderUsageIfActive(); }
  }, function () { kdLineSync.busy = ''; /* ลองใหม่รอบหน้า */ });
}
// ยอด Kingdee ล่าสุดก่อนใช้คำนวณ (หน้าเติมพาร์ท / Dashboard / สรุปการใช้ Part): ถามแค่ไฟล์ต้นทางเปลี่ยนไหม (HEAD) → เปลี่ยนค่อยโหลดใหม่
// โหลดยอดใหม่แล้วส่งให้เซิร์ฟเวอร์เทียบรอบก่อน (kdLineSync) → ยอดโอนเข้า 线边库 ขึ้นทุกเครื่อง
// (เดิมโหลดใหม่เฉพาะตอนเปิดหน้ารายละเอียด Part → หน้าเหล่านี้ใช้ยอดเก่าในเครื่อง ยอดโอนเข้าไม่ถูกบันทึก)
function kdFresh() {
  var noop = function () {};
  if (KD.loading && kdPromise) return kdPromise.then(noop, noop);
  if (!KD.snap || !KD.lastMod) return loadKd(true).then(noop, noop);
  if (KD.checking || Date.now() - (KD.checkedAt || 0) < KD_CHECK_MS) { kdLineSync(); return Promise.resolve(); }
  KD.checking = true;
  return fetch(KD_URL + '?h=' + Date.now(), { method: 'HEAD', cache: 'no-store' }).then(function (r) {
    KD.checking = false; KD.checkedAt = Date.now();
    var tNew = Date.parse(r.ok && r.headers.get('Last-Modified') || ''), tOld = Date.parse(KD.lastMod || '');
    if (tNew && (!tOld || tNew - tOld > 5000)) return loadKd(true).then(noop, noop);
    kdLineSync();
  }, function () { KD.checking = false; KD.checkedAt = Date.now(); });
}
// ยอดคลัง H9 Assembly-Workshop (Kingdee) ณ เวลานับสต๊อก → รวมเป็นยอดตั้งต้น
// ดึง snapshot ย้อนหลังจากประวัติไฟล์ OnHandSeed.js ใน GitHub (ซิงก์ทุก ~20 นาที) · 1 snapshot ต่อวันที่นับ (เวลานับล่าสุดของวันนั้น)
var KD_REPO = 'somrudeebanthao09/OnHand-Inventory-Planner';
var WSB = jget('h9pl_wsbase') || {};   // { 'YYYY-MM-DD': { until, snap, sha, ws: {code: qty} } }
var wsbLoading = {}, wsbErr = '';
function wsbDay(t) { return new Date(t + 7 * 3600000).toISOString().slice(0, 10); }
function loadWsBase(stock) {
  var need = {};
  Object.keys(stock || {}).forEach(function (l) { var s = stock[l]; if (!s || !s.code) return; var t = rfTime(s.cat || s.at); if (!t) return; var d = wsbDay(t); need[d] = Math.max(need[d] || 0, t); });
  return Promise.all(Object.keys(need).map(function (d) {
    var until = need[d], c = WSB[d];
    if ((c && c.until >= until) || wsbLoading[d]) return null;
    wsbLoading[d] = true;
    return fetch('https://api.github.com/repos/' + KD_REPO + '/commits?path=OnHandSeed.js&per_page=1&until=' + new Date(until).toISOString()).then(function (r) { if (!r.ok) throw new Error('GitHub ' + r.status); return r.json(); }).then(function (cs) {
      var sha = cs && cs[0] && cs[0].sha; if (!sha) throw new Error('ไม่พบ snapshot');
      return fetch('https://raw.githubusercontent.com/' + KD_REPO + '/' + sha + '/OnHandSeed.js').then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); }).then(function (t) {
        var o = JSON.parse(t.slice(t.indexOf('{'), t.lastIndexOf('}') + 1)), ws = {};
        (o.inventory || []).forEach(function (r) {
          if (r.warehouse !== KD_H9_WH) return;
          var code = String(r.partCode || r.materialCode || '').trim().toUpperCase(), q = Number(r.onHandQty != null ? r.onHandQty : r.onHand) || 0;
          if (code && q && byCode[code]) ws[code] = r3((ws[code] || 0) + q);
        });
        WSB[d] = { until: until, snap: o.snapshotAt || '', sha: sha, ws: ws }; wsbErr = ''; jset('h9pl_wsbase', WSB);
      });
    }).then(function () { wsbLoading[d] = false; renderRefillIfActive(); }, function (e) { wsbLoading[d] = false; wsbErr = 'ดึงยอด Workshop ณ วันนับไม่ได้: ' + (e.message || e); });
  }));
}
// ยอดนับ "กอง Workshop" จากแอป PDA (ป้ายเลขกอง TAG-…) ของรอบนับปัจจุบัน → ใช้แทนยอด Workshop จาก Kingdee เมื่อ Part นั้นมีการนับกอง
var PDA_API_DEF = 'https://script.google.com/macros/s/AKfycbyZtbh8tHg-Laxa6-4UMmF6_Lntm0VO3iMjjJukd1KGEqI5YnMIj338G7-3q8G5jUg/exec';
var TAGC = jget('h9pl_tagcnt') || null, tagcErr = '', tagcLoading = null;
function loadTagCount(force) {
  if (tagcLoading) return tagcLoading;
  if (!force && TAGC && Date.now() - (TAGC.at || 0) < 120000) return Promise.resolve();
  var url = store('pda_api_url') || PDA_API_DEF;   // สองแอปอยู่โดเมนเดียวกัน → ใช้ URL ที่ตั้งไว้ในแอป PDA ถ้ามี
  tagcLoading = fetch(url + (url.indexOf('?') >= 0 ? '&' : '?') + '_r=' + Date.now(), {
    method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'getTagCountSummary', args: [] }), redirect: 'follow', cache: 'no-store'
  }).then(function (r) { return r.json(); }).then(function (j) {
    if (!j || !j.ok) throw new Error((j && j.error) || 'ตอบกลับผิดรูปแบบ');
    TAGC = j.data || {}; TAGC.at = Date.now(); tagcErr = ''; tagcLoading = null; jset('h9pl_tagcnt', TAGC);
    renderRefillIfActive();
  }).catch(function (e) { tagcLoading = null; tagcErr = /ไม่รู้จักคำสั่ง/.test(e.message || '') ? '' : 'ดึงยอดนับกอง Workshop (แอป PDA) ไม่ได้: ' + (e.message || e); });
  return tagcLoading;
}
// ยอดนับกองของ Part (ใช้เมื่อรอบนับกองเริ่มไม่ห่างจากเวลานับช่องเกิน 3 วัน)
function tagCountOf(code, t0) {
  var g = TAGC && TAGC.parts && TAGC.parts[code]; if (!g || !t0) return null;
  var rs = rfTime(TAGC.round); if (!rs || Math.abs(rs - t0) > 3 * 86400000) return null;
  return g;
}
// ยอดคลัง H9 Assembly-Workshop (Kingdee) ณ เวลานับสต๊อก → รวมเป็นยอดตั้งต้น
// ดึง snapshot ย้อนหลังจากประวัติไฟล์ OnHandSeed.js ใน GitHub (ซิงก์ทุก ~20 นาที) · 1 snapshot ต่อวันที่นับ (เวลานับล่าสุดของวันนั้น)
var KD_REPO = 'somrudeebanthao09/OnHand-Inventory-Planner';
var WSB = jget('h9pl_wsbase') || {};   // { 'YYYY-MM-DD': { until, snap, sha, ws: {code: qty} } }
var wsbLoading = {}, wsbErr = '';
function wsbDay(t) { return new Date(t + 7 * 3600000).toISOString().slice(0, 10); }
function loadWsBase(stock) {
  var need = {};
  Object.keys(stock || {}).forEach(function (l) { var s = stock[l]; if (!s || !s.code) return; var t = rfTime(s.cat || s.at); if (!t) return; var d = wsbDay(t); need[d] = Math.max(need[d] || 0, t); });
  return Promise.all(Object.keys(need).map(function (d) {
    var until = need[d], c = WSB[d];
    if ((c && c.until >= until) || wsbLoading[d]) return null;
    wsbLoading[d] = true;
    return fetch('https://api.github.com/repos/' + KD_REPO + '/commits?path=OnHandSeed.js&per_page=1&until=' + new Date(until).toISOString()).then(function (r) { if (!r.ok) throw new Error('GitHub ' + r.status); return r.json(); }).then(function (cs) {
      var sha = cs && cs[0] && cs[0].sha; if (!sha) throw new Error('ไม่พบ snapshot');
      return fetch('https://raw.githubusercontent.com/' + KD_REPO + '/' + sha + '/OnHandSeed.js').then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); }).then(function (t) {
        var o = JSON.parse(t.slice(t.indexOf('{'), t.lastIndexOf('}') + 1)), ws = {};
        (o.inventory || []).forEach(function (r) {
          if (r.warehouse !== KD_H9_WH) return;
          var code = String(r.partCode || r.materialCode || '').trim().toUpperCase(), q = Number(r.onHandQty != null ? r.onHandQty : r.onHand) || 0;
          if (code && q && byCode[code]) ws[code] = r3((ws[code] || 0) + q);
        });
        WSB[d] = { until: until, snap: o.snapshotAt || '', sha: sha, ws: ws }; wsbErr = ''; jset('h9pl_wsbase', WSB);
      });
    }).then(function () { wsbLoading[d] = false; renderRefillIfActive(); }, function (e) { wsbLoading[d] = false; wsbErr = 'ดึงยอด Workshop ณ วันนับไม่ได้: ' + (e.message || e); });
  }));
}
var npFillHook = null; // ฟอร์มแจ้ง Part ใหม่ที่เปิดอยู่ → เติมชื่อใหม่เมื่อยอด Kingdee โหลดเสร็จ
function kdRefresh() {
  if (npFillHook && $('npCode')) npFillHook();
  if ($('kdBox')) $('kdBox').innerHTML = kdDetailInner(S.kdDetail);
  if (S.tab === 'stock' && !KD.loading && $('modal').classList.contains('hidden') && !(document.activeElement && /INPUT|TEXTAREA/.test(document.activeElement.tagName)) && STK.sid) renderStock();   // หน่วยจาก Kingdee มาถึง
}

// ---------- ตารางยอด Kingdee ของ 1 Part (ใช้ในหน้ารายละเอียด) ----------
function kdDetailHtml(p) {
  S.kdDetail = p;
  if (!KD.snap && !KD.loading) loadKd(false);
  else if (Date.now() - KD.checkedAt > KD_CHECK_MS) setTimeout(kdCheck, 0);
  return '<div class="kd-box" id="kdBox">' + kdDetailInner(p) + '</div>';
}
function kdDetailInner(p) {
  if (!p) return '';
  if (!KD.snap) return '<div class="small muted">' + (KD.loading ? '⏳ กำลังดึงยอด Kingdee…' : KD.err ? esc(KD.err) : 'ยังไม่มียอด Kingdee') + '</div>';
  var rows = (KD.rows[p.code] || []).slice().sort(function (a, b) {
    return (kdLoc(b[4]) === p.loc) - (kdLoc(a[4]) === p.loc) || kdIsH9(b) - kdIsH9(a) || kdUsable(b) - kdUsable(a) || a[3].localeCompare(b[3]) || a[4].localeCompare(b[4]);
  });
  var s = kdSum(p.code);
  // เทียบช่อง: Kingdee เก็บ Part นี้ไว้ช่องไหน vs ผัง · ช่องนี้ใน Kingdee มี Part อื่นหรือไม่
  var here = p.loc ? kdLocQty(p.loc, p.code) : '', kdLocs = {};
  rows.forEach(function (r) { var l = kdLoc(r[4]); if (l && kdUsable(r)) kdLocs[l] = (kdLocs[l] || 0) + r[1]; });
  var elsewhere = Object.keys(kdLocs).filter(function (l) { return l !== p.loc; });
  var others = p.loc ? (KD.locRows && KD.locRows[p.loc] || []).filter(function (r) { return r[6] !== p.code && kdUsable(r); }) : [];
  var mix = p.loc ? slotMix(p.loc) : null;
  var cmp = p.loc ? '<div class="kd-cmp' + (mix ? ' mix' : '') + '">' +
      (kdLocs[p.loc] ? '✅ Kingdee ช่อง <b>' + esc(shortLoc(p.loc)) + '</b> มี <b>' + kdFmt(here) + '</b> ' + esc(s.unit) : '⚠️ Kingdee ไม่มี Part นี้ในช่อง <b>' + esc(shortLoc(p.loc)) + '</b>') +
      (elsewhere.length ? '<div>⚠️ Kingdee เก็บไว้ช่องอื่น: ' + elsewhere.map(function (l) { return '<b>' + esc(shortLoc(l)) + '</b> ' + kdFmt(kdLocs[l]); }).join(' · ') + '</div>' : '') +
      (others.length ? '<div class="kd-mix"><span class="mix-bang">!</span> ช่องนี้ใน Kingdee มีหลาย Material code' + (mix && mix.specs.length > 1 ? ' / หลาย Spec' : '') + ': ' + others.map(function (r) { return '<b>' + esc(r[6]) + '</b>' + specTag(r[6], byCode[r[6]]) + ' ' + kdFmt(r[1]); }).join(' · ') + '</div>' : '') +
    '</div>' : '';
  var head = '<div class="kd-h">📊 ยอด Kingdee <span class="muted small">ณ ' + esc(kdWhen(KD.snap)) + '</span></div>';
  if (!rows.length) return head + cmp + '<div class="small muted">ไม่มียอดคงคลังใน Kingdee</div>';
  return head + cmp +
    '<div class="kd-sum"><span class="h9">H9 Workshop <b>' + kdFmt(s.h9) + '</b></span><span>คลังอื่น <b>' + kdFmt(s.other) + '</b></span>' +
      (s.bad ? '<span class="bad">ชำรุด/เศษ <b>' + kdFmt(s.bad) + '</b></span>' : '') + '<span class="muted">' + esc(s.unit) + '</span></div>' +
    '<table class="kd-t"><thead><tr><th>คลัง</th><th>ที่เก็บ</th><th>Lot</th><th>จำนวน</th></tr></thead><tbody>' +
    rows.map(function (r) {
      var cls = (kdLoc(r[4]) && kdLoc(r[4]) === p.loc ? 'here ' : '') + (kdIsH9(r) ? 'h9' : kdUsable(r) ? '' : 'bad');
      return '<tr class="' + cls + '"><td>' + esc(kdShortWh(r[3])) + (r[5] !== 'Available' ? ' <span class="tag warn">' + esc(r[5]) + '</span>' : '') + '</td>' +
        '<td>' + esc(r[4] || '-') + '</td><td>' + esc(r[0] || '-') + '</td><td class="n">' + kdFmt(r[1]) + '</td></tr>';
    }).join('') + '</tbody></table>';
}

// ---------- แท็บ 📊 Kingdee = เมนู Kingdee ของแอป PDA Location Scan (ฝังทั้งหน้า) ----------
// สองแอปอยู่โดเมนเดียวกัน (jrh91234.github.io) → ใช้ localStorage ร่วมกัน: ตั้ง pda_view = 'kd' ให้แอป PDA เปิดหน้า Kingdee
// และส่งชื่อผู้ใช้ไปเป็นชื่อผู้สแกน (ถ้าแอป PDA ยังไม่มีชื่อ) → ได้เมนูตัวจริง อัปเดตตามแอป PDA เสมอ
var PDA_URL = /\/H9-part-location\//i.test(location.pathname) ? location.pathname.replace(/\/H9-part-location\/.*$/i, '/pda-location-scan/') : 'https://jrh91234.github.io/pda-location-scan/';
function renderKd() {
  try {
    localStorage.setItem('pda_view', 'kd');
    var u = localStorage.getItem('pda_user');
    if (!u || u.trim().length < 2 || /^[0\-]+$/.test(u.trim())) localStorage.setItem('pda_user', userName());
  } catch (e) { /* โหมดส่วนตัว */ }
  $('main').innerHTML =
    '<div class="kd-embed-bar"><span>📊 เมนู Kingdee จากแอป <b>PDA Location Scan</b></span>' +
      '<a class="btn sm" href="' + PDA_URL + '" target="_blank" rel="noopener">↗ เปิดเต็มจอ</a></div>' +
    '<iframe class="kd-frame" id="kdFrame" src="' + PDA_URL + '?from=h9" title="Kingdee (PDA Location Scan)" allow="camera"></iframe>';
}

// ======================= QR ลิงก์เข้าหน้าเว็บ =======================
// APP_URL = ที่อยู่หน้าเว็บนี้ (ตัด ?v= และ #… ออก) · ลิงก์ Part: APP_URL#q=H9-L3-05
var APP_URL = location.href.replace(/[?#].*$/, '');
var QRGEN_URL = 'js/vendor/qrcode.js?v=1';
function makeQr(text) {
  var q = window.qrcode(0, 'M'); q.addData(text, 'Byte'); q.make(); return q;
}
// วาด QR + ข้อความใต้ภาพลง canvas (ใช้ทั้งแสดง บันทึกรูป และพิมพ์)
function qrCanvas(text, title, sub) {
  var q = makeQr(text), n = q.getModuleCount(), cell = Math.max(6, Math.floor(600 / (n + 8))), m = cell * 4;
  var size = n * cell + m * 2, lines = [title, sub].filter(Boolean), extra = lines.length ? 30 + lines.length * 44 : 0;
  var c = document.createElement('canvas'); c.width = size; c.height = size + extra;
  var g = c.getContext('2d');
  g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.fillStyle = '#000';
  for (var r = 0; r < n; r++) for (var k = 0; k < n; k++) if (q.isDark(r, k)) g.fillRect(m + k * cell, m + r * cell, cell, cell);
  g.textAlign = 'center';
  lines.forEach(function (t, i) {
    g.font = (i === 0 ? '700 40px' : '400 28px') + ' Sarabun, sans-serif';
    var s = String(t); while (s.length > 4 && g.measureText(s).width > size - 30) s = s.slice(0, -2);
    if (s !== String(t)) s += '…';
    g.fillText(s, size / 2, size + 10 + (i + 1) * 40);
  });
  return c;
}
function showQr(url, title, sub, hint) {
  if (hint === undefined) { hint = sub; sub = ''; }
  loadScriptOnce(QRGEN_URL).then(function () {
    var c = qrCanvas(url, title, sub), png = c.toDataURL('image/png');
    var fname = 'QR-' + String(title).replace(/[^\w-]+/g, '_') + '.png';
    openModal('<h3>🔗 QR ลิงก์ ' + esc(title) + '</h3>' +
      '<div class="qr-box"><img src="' + png + '" alt="QR"></div>' +
      '<p class="center small muted">' + esc(hint) + '</p>' +
      '<div class="qr-url">' + esc(url) + '</div>' +
      '<div class="actions"><button class="btn" id="qCopy">📋 คัดลอกลิงก์</button>' +
        (navigator.share ? '<button class="btn" id="qShare">📤 แชร์</button>' : '') + '</div>' +
      '<div class="actions"><a class="btn center" id="qSave" href="' + png + '" download="' + esc(fname) + '">💾 บันทึกรูป</a>' +
        '<button class="btn" id="qPrint">🖨 พิมพ์</button></div>' +
      '<div class="actions"><button class="btn" id="qClose">ปิด</button></div>');
    $('qClose').onclick = closeModal;
    $('qCopy').onclick = function () { copy(url); };
    if ($('qShare')) $('qShare').onclick = function () {
      navigator.share({ title: 'H9 Part Location', text: title, url: url }).catch(function () {});
    };
    $('qPrint').onclick = function () {
      var w = window.open('', '_blank');
      if (!w) { toast('เบราว์เซอร์บล็อกหน้าต่างใหม่ — ใช้ปุ่มบันทึกรูปแทน', 3000); return; }
      w.document.write('<!doctype html><meta charset="utf-8"><title>' + esc(title) + '</title>' +
        '<style>body{margin:0;display:flex;justify-content:center;align-items:flex-start;padding:20px}img{width:80mm;max-width:100%}</style>' +
        '<img src="' + png + '" onload="setTimeout(function(){print()},200)">');
      w.document.close();
    };
  }, function () { toast('โหลดตัวสร้าง QR ไม่ได้', 3000); });
}

// ======================= สแกนด้วยกล้อง =======================
// ลำดับตัวอ่าน: 1) ตัวอ่านในเบราว์เซอร์ (Android Chrome) → 2) zxing (WebAssembly, iPhone) → 3) jsQR · เสริมด้วยตัวกู้ QR มุมขาด (js/partialqr.js)
var ZXING_URL = 'https://cdn.jsdelivr.net/npm/barcode-detector@2.2.2/dist/es/pure.min.js';
var JSQR_URL = 'js/vendor/jsqr.js?v=2'; // jsQR ในเครื่อง (เปิดส่วนภายในให้ตัวกู้ QR ใช้)
var PARTIALQR_URL = 'js/partialqr.js?v=1';
var SCAN_FORMATS = ['qr_code', 'code_128', 'code_39', 'ean_13', 'data_matrix'];
var CROP_RATIO = 0.72;
var IS_IOS = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);

function loadScriptOnce(src) {
  loadScriptOnce.c = loadScriptOnce.c || {};
  if (!loadScriptOnce.c[src]) loadScriptOnce.c[src] = new Promise(function (ok, bad) {
    var s = document.createElement('script'); s.src = src; s.onload = ok;
    s.onerror = function () { delete loadScriptOnce.c[src]; bad(new Error('load ' + src)); };
    document.head.appendChild(s);
  });
  return loadScriptOnce.c[src];
}
function firstValue(r) { return r && r.length ? r[0].rawValue : null; }
function makeNative() {
  if (!(window.BarcodeDetector && window.BarcodeDetector.getSupportedFormats)) return Promise.reject(new Error('no native'));
  return window.BarcodeDetector.getSupportedFormats().then(function (f) {
    if (f.indexOf('qr_code') < 0) throw new Error('no qr');
    var d = new window.BarcodeDetector({ formats: SCAN_FORMATS.filter(function (x) { return f.indexOf(x) >= 0; }) });
    return { src: IS_IOS ? 'full' : 'video', detect: function (s) { return d.detect(s).then(firstValue); } };
  });
}
function makeZxing() {
  return import(ZXING_URL).then(function (m) {
    var d = new m.BarcodeDetector({ formats: SCAN_FORMATS });
    return { src: 'crop', detect: function (s) { return d.detect(s).then(firstValue); } };
  });
}
function makeJsqr() {
  return loadScriptOnce(JSQR_URL).then(function () {
    return { src: 'crop', detect: function (s) {
      var g = s.getContext('2d', { willReadFrequently: true });
      var r = window.jsQR(g.getImageData(0, 0, s.width, s.height).data, s.width, s.height, { inversionAttempts: 'attemptBoth' });
      return Promise.resolve(r && r.data ? r.data : null);
    } };
  });
}
// ตัวกู้ QR มุมขาด/ไม่ชัด (เหมือน pda-location-scan): หาสี่เหลี่ยมมุมที่เหลือ 2 มุม → คำนวณมุมที่หาย → ให้ Error Correction ของ QR กู้ข้อมูล
// ใช้ CPU มากกว่า → เว้นระยะตามเวลาที่ใช้จริง (อย่างน้อย 250 ms) และย่อภาพไม่เกิน 480 px
function makePartial() {
  return loadScriptOnce(JSQR_URL).then(function () { return loadScriptOnce(PARTIALQR_URL); }).then(function () {
    if (!window.jsQR || !window.jsQR._i || !window.decodePartialQR) throw new Error('no partial');
    var last = 0, gap = 250, cv = document.createElement('canvas');
    return { src: 'crop', detect: function (src) {
      var now = Date.now(); if (now - last < gap) return Promise.resolve(null); last = now;
      var k = Math.min(1, 480 / Math.max(src.width, src.height)), w = Math.round(src.width * k), h = Math.round(src.height * k);
      cv.width = w; cv.height = h;
      var g = cv.getContext('2d', { willReadFrequently: true }); g.drawImage(src, 0, 0, w, h);
      var r = window.decodePartialQR(window.jsQR, g.getImageData(0, 0, w, h).data, w, h);
      gap = Math.max(250, (Date.now() - now) * 3); // เครื่องช้า → เว้นนานขึ้น กล้องไม่หน่วง
      return Promise.resolve(r && r.data ? r.data : null);
    } };
  });
}
// Android: ตัวอ่านในเบราว์เซอร์ + ตัวกู้ QR · iPhone/อื่นๆ: zxing (สำรอง jsQR) + ตัวอ่าน Apple ถ้ามี + ตัวกู้ QR — สลับใช้ทุกเฟรม
function getDetectors() {
  if (getDetectors.p) return getDetectors.p;
  getDetectors.p = makeNative().catch(function () { return null; }).then(function (nat) {
    var part = makePartial().catch(function () { return null; });
    if (nat && !IS_IOS) return part.then(function (p) { return [nat, p].filter(Boolean); });
    return Promise.all([makeZxing().catch(function () { return makeJsqr(); }).catch(function () { return null; }), part]).then(function (zz) {
      var list = [nat, zz[0], zz[1]].filter(Boolean);
      if (!list.length) throw new Error('โหลดตัวอ่าน QR ไม่ได้ (ต้องต่ออินเทอร์เน็ต)');
      return list;
    });
  });
  getDetectors.p.catch(function () { getDetectors.p = null; });
  return getDetectors.p;
}

var camCanvas = null, camCropSide = 0;
// สลับวิธีเตรียมภาพทุกเฟรม: 0 = กรอบกลางเต็มความละเอียด · 1 = ย่อครึ่ง (ภาพเบลอ) · 2 = ย่อครึ่ง + เร่งความต่างสี (แสงน้อย) · 3 = ทั้งภาพ
function grabVariant(src, v) {
  if (v === 3) return grabFrame(src, true);
  var c = grabFrame(src, false, v === 0 ? 1 : 0.5);
  if (c && v === 2) stretchContrast(c);
  return c;
}
function stretchContrast(c) {
  var g = c.getContext('2d', { willReadFrequently: true }), img = g.getImageData(0, 0, c.width, c.height), d = img.data;
  var hist = new Uint32Array(256), n = d.length / 4, i, y;
  for (i = 0; i < d.length; i += 4) { y = (d[i] * 77 + d[i + 1] * 150 + d[i + 2] * 29) >> 8; d[i] = y; hist[y]++; }
  var lo = 0, hi = 255, acc = 0, cut = n * 0.02;
  while (lo < 255 && (acc += hist[lo]) < cut) lo++;
  acc = 0; while (hi > 0 && (acc += hist[hi]) < cut) hi--;
  if (hi - lo < 8) return;
  var lut = new Uint8ClampedArray(256), k = 255 / (hi - lo);
  for (i = 0; i < 256; i++) lut[i] = (i - lo) * k;
  for (i = 0; i < d.length; i += 4) { y = lut[d[i]]; d[i] = d[i + 1] = d[i + 2] = y; }
  g.putImageData(img, 0, 0);
}
function grabFrame(src, full, scale) {
  var w = src.videoWidth || src.width, h = src.videoHeight || src.height;
  if (!w || !h) return null;
  var sx = 0, sy = 0, sw = w, sh = h, ow, oh;
  if (full) { var k = Math.min(1, 1280 / Math.max(w, h)); ow = Math.round(w * k); oh = Math.round(h * k); }
  else {
    var side = camCropSide || Math.round(Math.min(w, h) * CROP_RATIO);
    sx = Math.round((w - side) / 2); sy = Math.round((h - side) / 2); sw = sh = side;
    ow = oh = Math.round(Math.min(side, 1000) * (scale || 1));
  }
  camCanvas = camCanvas || document.createElement('canvas');
  camCanvas.width = ow; camCanvas.height = oh;
  camCanvas.getContext('2d', { willReadFrequently: true }).drawImage(src, sx, sy, sw, sh, 0, 0, ow, oh);
  return camCanvas;
}

// opts.onEach(text): โหมดต่อเนื่อง (ไม่ปิดกล้องหลังอ่านได้) · opts.status(): HTML แสดงใต้กล้อง
function openCameraScanner(onResult, opts) {
  opts = opts || {};
  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
    toast('เบราว์เซอร์นี้เปิดกล้องไม่ได้ (ต้องเปิดผ่าน https)', 3500); return;
  }
  openModal('<h3>📷 ' + esc(opts.title || 'สแกน QR / บาร์โค้ด') + '</h3>' +
    '<div class="cam-wrap' + (opts.onEach ? ' short' : '') + '" id="camWrap"><video id="camV" playsinline muted autoplay></video><div class="cam-frame" id="camFrame"></div>' +
      '<div class="cam-flash" id="camFlash"></div></div>' +
    (opts.status ? '<div id="camStatus">' + opts.status() + '</div>' : '') +
    '<div class="cam-tools" id="camTools"></div>' +
    '<p class="center small" id="camHint">กำลังเปิดกล้อง…</p>' +
    '<div class="actions"><button class="btn" id="camClose">ปิด</button></div>');
  var video = $('camV'), stream = null, done = false;
  function stop() { done = true; if (stream) stream.getTracks().forEach(function (t) { t.stop(); }); }
  onModalClose = stop;
  $('camClose').onclick = closeModal;

  var cam = navigator.mediaDevices.getUserMedia({
    video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1080 } }, audio: false
  });
  Promise.all([cam, getDetectors()]).then(function (res) {
    stream = res[0];
    var engines = res[1].map(function (e) { e.frames = 0; e.fails = 0; return e; });
    if (done) { stop(); return; }
    var track = stream.getVideoTracks()[0];
    video.srcObject = stream;
    return video.play().then(function () {
      sizeFrame(); setupCamTools(track);
      var startAt = Date.now(), n = 0;
      $('camHint').innerHTML = 'เล็งป้าย QR / บาร์โค้ด ให้อยู่ในกรอบ' + (IS_IOS ? ' · <b>ถือห่างประมาณ 20–30 ซม.</b>' : '');
      function next() {
        if (done) return;
        if (video.requestVideoFrameCallback) video.requestVideoFrameCallback(function () { tick(); });
        else requestAnimationFrame(tick);
      }
      function tick() {
        if (done) return;
        if (Date.now() - startAt > 5000 && $('camHint')) $('camHint').innerHTML = 'ยังอ่านไม่ได้: <b>ถือให้นิ่ง</b> · ถอยออกเล็กน้อยให้ภาพชัด' + ($('camTorch') ? ' · ที่มืดเปิด <b>🔦 ไฟฉาย</b>' : '');
        var e = engines[n++ % engines.length];
        var src = e.src === 'video' ? video : e.src === 'full' ? grabFrame(video, true) : grabVariant(video, e.frames % 4);
        if (!src) { next(); return; }
        e.frames++;
        e.detect(src).then(function (text) {
          e.fails = 0;
          if (done) return;
          if (text && opts.onEach) { onCont(text); return; }
          if (text) { closeModal(); onResult(text); return; }
          next();
        }, function () {
          e.fails++;
          if (e.fails >= 5 && engines.length > 1) engines.splice(engines.indexOf(e), 1);
          setTimeout(next, 50);
        });
      }
      // ต่อเนื่อง: ป้ายเดิมที่ยังอยู่หน้ากล้องไม่นับซ้ำ (ต้องหายไปอย่างน้อย 2.5 วินาที) · พักสั้นๆ หลังอ่านได้
      var lastText = '', lastAt = 0;
      function onCont(text) {
        var now = Date.now();
        if (text === lastText && now - lastAt < 2500) { lastAt = now; setTimeout(next, 120); return; }
        lastText = text; lastAt = now; startAt = now;
        var cls = opts.onEach(text);
        if ($('camStatus') && opts.status) $('camStatus').innerHTML = opts.status();
        var f = $('camFlash'); if (f) { f.className = 'cam-flash ' + (cls || 'ok'); void f.offsetWidth; f.classList.add('on'); }
        setTimeout(next, 800);
      }
      next();
    });
  }).catch(function (err) {
    cam.then(function (s) { s.getTracks().forEach(function (t) { t.stop(); }); }, function () {});
    stop();
    var name = err && err.name;
    var msg = name === 'NotAllowedError' ? 'ไม่ได้รับอนุญาตให้ใช้กล้อง — กดอนุญาตกล้องที่แถบที่อยู่ของเบราว์เซอร์แล้วลองใหม่'
      : name === 'NotFoundError' ? 'ไม่พบกล้องในเครื่องนี้'
      : 'เปิดกล้องไม่ได้: ' + ((err && (err.message || err.name)) || err);
    if ($('camHint')) $('camHint').textContent = msg; else toast(msg, 4000);
  });

  function sizeFrame() {
    var f = $('camFrame'), wrap = video.parentNode; if (!f || !wrap) return;
    var W = wrap.clientWidth, H = wrap.clientHeight, vw = video.videoWidth, vh = video.videoHeight;
    var side = Math.round(Math.min(W, H) * CROP_RATIO);
    f.style.width = f.style.height = side + 'px';
    if (vw && vh && W && H) camCropSide = Math.min(Math.round(side / Math.max(W / vw, H / vh)), vw, vh);
  }
  camCropSide = 0;
  video.addEventListener('loadedmetadata', sizeFrame);
  video.addEventListener('resize', sizeFrame);
}

// ไฟฉาย / ซูม / โฟกัสต่อเนื่อง — แสดงเฉพาะที่เครื่องรองรับ
function setupCamTools(track) {
  var box = $('camTools'); if (!box || !track || !track.getCapabilities) return;
  var caps = {};
  try { caps = track.getCapabilities() || {}; } catch (e) { return; }
  if (caps.focusMode && caps.focusMode.indexOf('continuous') >= 0) track.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }).catch(function () {});
  var html = '';
  if (caps.torch) html += '<button id="camTorch">🔦 ไฟฉาย</button>';
  if (caps.zoom && caps.zoom.max > caps.zoom.min) html += '<input type="range" id="camZoom" min="' + caps.zoom.min + '" max="' + Math.min(caps.zoom.max, 5) + '" step="' + (caps.zoom.step || 0.1) + '" value="' + caps.zoom.min + '" aria-label="ซูม">';
  box.innerHTML = html;
  var torch = false;
  if ($('camTorch')) $('camTorch').onclick = function () {
    torch = !torch; var b = this;
    track.applyConstraints({ advanced: [{ torch: torch }] }).then(function () { b.classList.toggle('active', torch); }, function () { torch = !torch; toast('เปิดไฟฉายไม่ได้'); });
  };
  if ($('camZoom')) $('camZoom').oninput = function () { track.applyConstraints({ advanced: [{ zoom: +this.value }] }).catch(function () {}); };
}

// ======================= อัปเดตอัตโนมัติ =======================
// เช็ค version.json แบบไม่ใช้ cache ถ้ามีเวอร์ชันใหม่ → โหลดหน้าใหม่ (ตอนที่ไม่ได้เปิดกล้อง/หน้าต่างค้างอยู่)
function checkUpdate() {
  if (APP_VERSION === 'dev' || !window.fetch) return;
  fetch('version.json?_=' + Date.now(), { cache: 'no-store' }).then(function (r) { return r.ok ? r.json() : null; }).then(function (d) {
    if (d && d.version && d.version !== APP_VERSION && $('modal').classList.contains('hidden') && !(typeof stkDirty === 'function' && stkDirty())) {
      // อยู่โหมดทีวี → โหลดใหม่แล้วกลับเข้าโหมดทีวีต่อ (ไม่เด้งออกไปหน้าปกติ)
      location.replace(location.pathname + '?v=' + d.version + (typeof TV !== 'undefined' && TV.on ? '&tv=1' : '') + location.hash);
    }
  }).catch(function () {});
}

// ---------- เริ่ม ----------
// ======== 🧾 เบิกตามรุ่น: เลือกรุ่นจาก BOM ของ WHSYS (NLC Factory ERP) → บอกว่าต้องหยิบอะไร ช่องไหน เท่าไหร่ ========
// จับคู่ "Component number" ใน BOM กับ Spec (หรือรหัส) ของ Part ใน H9 · คูณจำนวนตามลำดับชั้นของ BOM
// ถ้าชิ้นแม่ (Sub-assembly) มีในชั้นวาง H9 อยู่แล้ว → หยิบชิ้นแม่ ไม่กระจายลูกของมัน
var WH_API = 'https://script.google.com/macros/s/AKfycby923XbLtP0TxMmKNG1JyhmtZeMNNALNCCJLXWr1GI70NYH0h7AI27c7yP2-L3h9Ne_zQ/exec';
function wkey(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function jget(k) { try { return JSON.parse(localStorage.getItem(k) || 'null'); } catch (e) { return null; } }
function jset(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch (e) { return false; } }
// แคชข้อมูลเติม (ก้อนใหญ่) ลงเครื่อง: เขียนไม่เกินทุก 5 นาที · เต็มโควตาก็ลบทิ้ง ไม่ให้ค้าง
var rfSaveT = 0, rfSaveTimer = null;
function saveRefillCache() {
  var wait = 300000 - (Date.now() - rfSaveT);
  if (wait > 0) { if (!rfSaveTimer) rfSaveTimer = setTimeout(function () { rfSaveTimer = null; saveRefillCache(); }, wait); return; }
  rfSaveT = Date.now();
  if (!jset('h9pl_refill', { data: RF.data, at: RF.at })) { try { localStorage.removeItem('h9pl_refill'); } catch (e) { /* */ } }
}
var WHB = jget('h9pl_whbom');   // { at, models: { รุ่น: [[level, comp, desc, qty, unit], ...] } }
var WHIMG = jget('h9pl_whimg'); // { at, img: { wkey(partNo): [fileId, ...] } }
var PK = jget('h9pl_pick') || { model: '', qty: 1, done: {} };
var whLoading = null, whErr = '';
function savePick() { jset('h9pl_pick', PK); }
// Level ในชีทมีหลายแบบ: 1, 2 · ".0" "..2" "...3" · 0.1 (".1" ที่ Excel แปลงเป็นตัวเลข)
function bomLevel(v) {
  if (typeof v === 'number') return v % 1 ? Math.round((v % 1) * 10) : v;
  var m = String(v || '').match(/(\d+)\s*$/); return m ? +m[1] : NaN;
}
// เช็คว่าชีท BOM ของ WHSYS ถูกแก้หรือยัง (checkVersion = เวลาแก้ไขล่าสุดของไฟล์ ตอบเร็ว) → แก้แล้วค่อยโหลด BOM ใหม่ทั้งก้อน
function whVersion() {
  return fetch(WH_API + '?action=checkVersion&t=' + Date.now()).then(function (r) { return r.json(); }).then(function (j) { return j && j.lastUpdated || 0; });
}
// BOM: โหลดสำเนาในแอป (js/whbom.json สร้างด้วย tools/fetch-whbom.py) → เร็ว ~1 วินาที
// แล้วเช็คเวอร์ชันกับ WHSYS: ถ้าชีทถูกแก้หลังสำเนา → โหลดสดจาก WHSYS เบื้องหลัง (ช้า ~1 นาที) ระหว่างนั้นใช้สำเนาไปก่อน
var whLive = null;
function setWhb(d, src) {
  if (!d || !d.models) return false;
  if (WHB && WHB.ver && d.ver && d.ver < WHB.ver) return false;
  WHB = { at: d.at || Date.now(), ver: d.ver || 0, models: d.models, src: src };
  return true;
}
function loadSnap() {
  return fetch('js/whbom.json?v=' + APP_VERSION, { cache: 'no-cache' }).then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
    .then(function (d) { if (setWhb(d, 'snap')) { try { localStorage.removeItem('h9pl_whbom'); } catch (e) { /* ok */ } } return WHB; });
}
function loadWhLive() {
  if (whLive) return whLive;
  var ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null, tm = ctrl && setTimeout(function () { ctrl.abort(); }, 150000);
  whLive = Promise.all([whVersion().catch(function () { return 0; }), fetch(WH_API + '?action=getBOM&t=' + Date.now(), { signal: ctrl ? ctrl.signal : undefined }).then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })])
    .then(function (res) {
      var j = res[1], models = {};
      Object.keys(j.data || {}).forEach(function (name) {
        var rows = j.data[name] || [], h = (rows[0] || []).map(function (x) { return String(x).toLowerCase(); });
        if (!/level/.test(h[0] || '')) return;
        var out = [];
        for (var i = 1; i < rows.length; i++) {
          var r = rows[i], lv = bomLevel(r[0]), comp = String(r[2] == null ? '' : r[2]).trim();
          if (!comp || isNaN(lv) || wkey(comp) === wkey(name)) continue;
          out.push([lv, comp, String(r[3] == null ? '' : r[3]).trim(), parseFloat(r[4]) || 0, String(r[5] == null ? '' : r[5]).trim()]);
        }
        if (out.length) models[name] = out;
      });
      setWhb({ at: Date.now(), ver: res[0], models: models }, 'live'); jset('h9pl_whbom', WHB); whErr = '';
      return WHB;
    }).catch(function (e) { whErr = e && e.name === 'AbortError' ? 'WHSYS ตอบช้าเกินไป' : String(e && e.message || e); throw e; })
    .then(function (v) { if (tm) clearTimeout(tm); whLive = null; return v; }, function (e) { if (tm) clearTimeout(tm); whLive = null; throw e; });
  return whLive;
}
function loadWh(force) {
  if (whLoading) return whLoading;
  if (force) {   // ปุ่ม 🔄: โหลดสดจาก WHSYS (ระหว่างนั้นใช้ของเดิม)
    whLoading = (WHB ? Promise.resolve() : loadSnap().catch(function () {})).then(function () { if (S.tab === 'pick') renderPick(); return loadWhLive(); })
      .then(function (v) { whLoading = null; return v; }, function (e) { whLoading = null; throw e; });
    return whLoading;
  }
  whLoading = (WHB && WHB.src === 'snap' ? Promise.resolve(WHB) : loadSnap().catch(function () { return WHB; })).then(function () {
    whLoading = null;
    if (!WHB) return loadWhLive();                           // ไม่มีสำเนา (เช่น ออฟไลน์ครั้งแรก) → โหลดสด
    if (!loadWh.checked || Date.now() - loadWh.checked > 60000) {
      loadWh.checked = Date.now();
      whVersion().then(function (v) {                         // ชีทถูกแก้หลังสำเนา → โหลดสดเบื้องหลัง
        if (v && WHB && v > (WHB.ver || 0)) {
          if (S.tab === 'pick') renderPick();
          loadWhLive().then(function () { if (S.tab === 'pick') { var y = window.scrollY; renderPick(); window.scrollTo(0, y); toast('อัปเดต BOM ล่าสุดจาก WHSYS แล้ว'); } }, function () { if (S.tab === 'pick') renderPick(); });
          if (S.tab === 'pick') renderPick();
        }
      }, function () {});
    }
    return WHB;
  }, function (e) { whLoading = null; throw e; });
  return whLoading;
}
// รูป: เช็คเวอร์ชันชีท WHSYS (checkVersion เร็ว) อย่างมากนาทีละครั้ง → ชีทถูกแก้ (เพิ่ม/ลบรูป) ค่อยโหลดรายการรูปใหม่
var whImgLoading = null;
function loadWhImg(force) {
  if (whImgLoading) return whImgLoading;
  if (!force && WHIMG && Date.now() - (WHIMG.checked || WHIMG.at) < 60000) return Promise.resolve(WHIMG);
  whImgLoading = (force || !WHIMG ? Promise.resolve(-1) : whVersion().catch(function () { return 0; })).then(function (v) {
    if (v !== -1 && WHIMG && (!v || v === WHIMG.ver)) { WHIMG.checked = Date.now(); return WHIMG; }   // ไม่เปลี่ยน / ออฟไลน์
    return fetchWhImg(v > 0 ? v : 0);
  }).then(function (x) { whImgLoading = null; return x; }, function (e) { whImgLoading = null; throw e; });
  return whImgLoading;
}
function fetchWhImg(ver) {
  return Promise.all([ver ? Promise.resolve(ver) : whVersion().catch(function () { return 0; }), fetch(WH_API + '?action=getImages&t=' + Date.now()).then(function (r) { return r.json(); })]).then(function (res) {
    var j = res[1], v = res[0], old = WHIMG ? JSON.stringify(WHIMG.img) : '';
    var img = {};
    Object.keys(j.images || {}).forEach(function (k) {
      var a = (j.images[k] || []).map(function (x) { return x && x.fileId; }).filter(Boolean);
      if (a.length) img[wkey(k)] = a;
    });
    WHIMG = { at: Date.now(), checked: Date.now(), ver: v, img: img, changed: old !== JSON.stringify(img) }; jset('h9pl_whimg', WHIMG); return WHIMG;
  });
}
function partImgIds(p) { if (!WHIMG || !p) return []; return WHIMG.img[wkey(p.spec)] || WHIMG.img[wkey(p.code)] || []; }
function detailImgsHtml(p) {
  var ids = partImgIds(p); if (!ids.length) return '';
  return '<div class="d-imgs">' + ids.map(function (fid, i) {
    return '<a class="d-img' + (i ? ' sm' : '') + '" href="https://drive.google.com/file/d/' + esc(fid) + '/view" target="_blank" rel="noopener">' + imgTag(fid, i ? 300 : 600, 'd-img-i') + '</a>';
  }).join('') + '</div>';
}
// รูป Part จาก WHSYS (เทียบด้วย Spec ก่อน แล้วค่อยรหัส)
function partImgId(p) {
  if (!WHIMG || !p) return '';
  var a = WHIMG.img[wkey(p.spec)] || WHIMG.img[wkey(p.code)];
  return a ? a[0] : '';
}
function imgTag(fid, size, cls) {
  if (!fid) return '';
  return '<img class="' + (cls || 'pimg') + '" loading="lazy" alt="" src="https://lh3.googleusercontent.com/d/' + esc(fid) + '=w' + size + '" ' +
    'onerror="if(!this.dataset.f){this.dataset.f=1;this.src=\'https://drive.google.com/thumbnail?id=' + esc(fid) + '&sz=w' + size + '\'}else{this.style.display=\'none\'}">';
}
// ดัชนี Spec/รหัส → Part ใน H9 (ใช้ช่องปัจจุบันหลังรวมการเปลี่ยน)
function h9Index() {
  var ix = {};
  PARTS.forEach(function (p) {
    [p.spec, p.code].forEach(function (v) { var k = wkey(v); if (k.length >= 5) { ix[k] = ix[k] || []; if (ix[k].indexOf(p) < 0) ix[k].push(p); } });
  });
  return ix;
}
// ระเบิด BOM ของรุ่น × จำนวน → { pick: [...], wait: [...], other: [...] }
// ---- เส้นทางเดินเบิก: ชั้นวาง 2 โครง (L1–L4 ล่างขึ้นบน, L5–L8 ล่างขึ้นบน) · 1 ล็อก = 5 ช่อง × 4 ชั้น ----
// เดินโครง L1–L4 ล็อก 1→8 ให้ครบ แล้วต่อโครง L5–L8 ย้อนจากล็อกท้ายกลับมา (งูเลื้อย) · ในล็อกเดียวกัน หยิบชั้นล่างขึ้นบน
var BAY_W = 5;
function frameOf(lv) { return lv <= 4 ? 0 : 1; }
function frameName(f) { return f ? 'L5–L8' : 'L1–L4'; }
function bayOf(col) { return Math.ceil(col / BAY_W); }
function bayCols(b) { var a = (b - 1) * BAY_W + 1; return ('0' + a).slice(-2) + '–' + ('0' + (a + BAY_W - 1)).slice(-2); }
function routeKey(p) {
  var f = frameOf(p.lv), b = bayOf(p.col), fwd = (PK.dir !== -1) !== (f === 1);   // โครงที่ 2 เดินย้อน
  var bb = fwd ? b : 100 - b, cc = fwd ? p.col : 100 - p.col;
  return ((f * 1000 + bb) * 10 + p.lv) * 1000 + cc;
}
function pickPlan(model, qty) {
  var rows = WHB && WHB.models[model]; if (!rows) return null;
  var ix = h9Index(), stack = [], agg = {}, order = [];
  rows.forEach(function (r) {
    var lv = r[0];
    while (stack.length && stack[stack.length - 1].lv >= lv) stack.pop();
    var mult = 1, skip = false;
    stack.forEach(function (s) { mult *= s.q; if (s.h9) skip = true; });
    var k = wkey(r[1]), parts = ix[k] || null, per = r[3] * mult;
    stack.push({ lv: lv, q: r[3], h9: !!parts });
    if (skip || !per) return;
    if (!agg[k]) { agg[k] = { key: k, comp: r[1], desc: r[2], unit: r[4], per: 0, parts: parts }; order.push(k); }
    agg[k].per += per;
  });
  var pick = [], wait = [], other = [];
  order.forEach(function (k) {
    var a = agg[k]; a.need = Math.round(a.per * qty * 1000) / 1000;
    if (!a.parts) other.push(a);
    else {
      a.locs = a.parts.filter(function (p) { return p.loc; }).sort(function (x, y) { return routeKey(x) - routeKey(y); });
      (a.locs.length ? pick : wait).push(a);
    }
  });
  // เส้นทางเดิน: ชั้นล่างขึ้นบน (L1→L8) · ช่อง 01→40
  pick.sort(function (a, b) { return routeKey(a.locs[0]) - routeKey(b.locs[0]); });
  return { pick: pick, wait: wait, other: other };
}
function modelList() { return WHB ? Object.keys(WHB.models).sort() : []; }
function suggestModels(q) {
  var Q = wkey(q); if (!Q) return [];
  var a = modelList().filter(function (m) { return wkey(m).indexOf(Q) >= 0; });
  a.sort(function (x, y) { return (wkey(x).indexOf(Q) === 0 ? 0 : 1) - (wkey(y).indexOf(Q) === 0 ? 0 : 1) || x.localeCompare(y); });
  return a.slice(0, 12);
}
function fmtQ(n) { return String(Math.round(n * 1000) / 1000); }
function pickGroupsHtml(list) {
  var html = '', last = '', f = PK.f || 'all', idx = 0;
  var groups = [];
  list.forEach(function (a) {
    var p = a.locs[0], k = frameOf(p.lv) + '-' + bayOf(p.col);
    if (k !== last) { groups.push({ f: frameOf(p.lv), b: bayOf(p.col), items: [] }); last = k; }
    groups[groups.length - 1].items.push(a);
  });
  groups.forEach(function (g, gi) {
    var dn = g.items.filter(function (a) { return PK.done[a.key]; }).length, rows = '';
    g.items.forEach(function (a) { rows += pickRowHtml(a, idx++); });
    if (!rows) return;
    html += '<div class="pk-bay' + (dn === g.items.length ? ' done' : '') + '"><span class="pk-bayn">' + (gi + 1) + '</span>' +
      '<b>โครง ' + frameName(g.f) + ' · ล็อก ' + g.b + '</b> <span class="muted">(ช่อง ' + bayCols(g.b) + ')</span>' +
      '<span class="pk-bayc">' + (dn === g.items.length ? '✅ ครบ' : dn + '/' + g.items.length) + '</span></div>' + rows;
  });
  return html;
}
function rackPickHtml(plan) {
  var want = {}, got = {};
  plan.pick.forEach(function (a) { a.locs.forEach(function (p) { want[p.loc] = 1; if (PK.done[a.key]) got[p.loc] = 1; }); });
  return rackFramed(function (lv, c, loc) { return { cls: want[loc] ? (got[loc] ? 'pkd' : 'pk') : '' }; }, { cls: 'pick-map' });
}
// PK.done[key] = { at, by } (รุ่นเก่าเก็บเป็นเวลาอย่างเดียว)
function doneInfo(k) { var d = PK.done[k]; return !d ? null : typeof d === 'object' ? d : { at: d, by: '' }; }
function toggleDone(k, qty) {
  var id = curPickId();
  if (PK.done[k]) { delete PK.done[k]; pkQueue({ t: 'unpick', id: id, key: k }); }
  else {
    var plan = pickPlan(PK.model, Math.max(1, +PK.qty || 1)), a = plan && plan.pick.concat(plan.wait).filter(function (x) { return x.key === k; })[0];
    var p0 = a && ((a.locs && a.locs[0]) || a.parts[0]);
    var q = qty != null && qty !== '' ? String(qty) : a ? fmtQ(a.need) : '';
    PK.done[k] = { at: Date.now(), by: userName(), mine: 1, qty: q };
    pkQueue({ t: 'pick', id: id, key: k, item: { key: k, code: p0 ? p0.code : '', qty: q, unit: a ? a.unit : '', model: PK.model, job: PK.job ? PK.job.no : '',
      crew: curCrew(), total: plan ? plan.pick.length + plan.wait.length : '', orderQty: Math.max(1, +PK.qty || 1) } });
  }
  savePick();
}
// แก้ยอดที่เบิกจริงของรายการที่เบิกแล้ว → ส่งให้ทุกเครื่อง (ชีท Picks คอลัมน์ qty)
function setPickQty(k, qty) {
  if (!PK.done[k]) return;
  PK.done[k].qty = String(qty);
  pkQueue({ t: 'qty', id: curPickId(), key: k, qty: String(qty) });
  savePick();
}
// ยอดที่เบิกจริง (ถ้ามีการแก้) — ว่าง = ใช้ยอดตามแผน
function pickedQty(a) { var d = doneInfo(a.key); return d && d.qty != null && d.qty !== '' ? String(d.qty) : ''; }
// ======== ➕ Part ที่เพิ่มเข้ามาทีหลัง (นอกรายการ BOM) ========
// เก็บในชีท Picks เหมือนรายการปกติ แต่ key ขึ้นต้น X: และคอลัมน์ remark = "เพิ่มเข้ามาทีหลัง: เหตุผล"
var PK_X_MARK = 'เพิ่มเข้ามาทีหลัง';
function isExtraKey(k) { return /^X:/.test(k); }
function pickExtras() {
  return Object.keys(PK.done).filter(isExtraKey).map(function (k) { var d = doneInfo(k); return { key: k, d: d }; })
    .sort(function (a, b) { return a.d.at - b.d.at; });
}
function extraReason(d) { return String(d && d.remark || '').replace(new RegExp('^' + PK_X_MARK + ':?\\s*'), ''); }
function addPickExtra(code, unit, qty, reason) {
  var id = curPickId(); if (!id) return;
  var k = 'X:' + code + ':' + Date.now().toString(36), remark = PK_X_MARK + (reason ? ': ' + reason : '');
  PK.done[k] = { at: Date.now(), by: userName(), mine: 1, qty: String(qty), code: code, unit: unit, remark: remark };
  pkQueue({ t: 'pick', id: id, key: k, item: { key: k, code: code, qty: String(qty), unit: unit, model: PK.model, job: PK.job ? PK.job.no : '',
    crew: curCrew(), total: '', orderQty: Math.max(1, +PK.qty || 1), remark: remark } });
  savePick();
}
function extraPart(code) { var l = byCode[code]; return l && l[0] || null; }
function extraName(code) { var p = extraPart(code), n = KD_NAMES && KD_NAMES[code]; return p ? p.name : n ? n[0] : ''; }
function extraUnit(code) { var p = extraPart(code), u = p ? partUnit(p) : KD_NAMES && KD_NAMES[code] ? normUnit(KD_NAMES[code][2]) : ''; return u || 'PC'; }
function extraRowHtml(e) {
  var d = e.d, code = d.code || e.key.split(':')[1] || '', p = extraPart(code), reason = extraReason(d);
  return '<div class="pk-row done extra">' +
    '<button class="pk-chk" data-pkx="' + esc(e.key) + '" aria-label="รายละเอียด"><b>➕</b><small>เพิ่มทีหลัง</small></button>' +
    '<div class="pk-body" data-pkx="' + esc(e.key) + '">' +
      '<div class="pk-stamp">➕ ' + PK_X_MARK + ' ' + esc(fmtTime(d.at)) + (d.by ? ' · ' + esc(d.by) : '') + '</div>' +
      '<div class="pk-top">' + (p && p.loc ? '<span class="pk-loc ' + lnCls(p) + '">' + esc(p.short || p.loc.replace(/^H9-/, '')) + '</span>' : '<span class="pk-loc none">นอกรายการ</span>') +
        '<span class="pk-need">× ' + esc(d.qty || '') + ' <small>' + esc(d.unit || '') + '</small></span></div>' +
      '<div class="pk-mid">' + (p ? imgTag(partImgId(p), 160, 'pk-img') : '') + '<div><b>' + esc(code) + '</b> · ' + esc(extraName(code)) +
        '<div class="pk-xnote">📝 ' + PK_X_MARK + (reason ? ' — ' + esc(reason) : '') + '</div></div></div>' +
    '</div></div>';
}
// หน้าต่างเพิ่ม Part นอกรายการ: พิมพ์ / สแกนรหัส → จำนวน → เหตุผล
function openAddExtra(pre) {
  var sel = pre || null, y = window.scrollY;
  function selHtml() {
    if (!sel) return '<div class="small muted">ยังไม่ได้เลือก Part — พิมพ์รหัส / ชื่อ หรือกด 📷 สแกน</div>';
    var p = extraPart(sel), inPlan = PK.model && WHB && WHB.models[PK.model] && pickPlan(PK.model, Math.max(1, +PK.qty || 1)).pick.concat(pickPlan(PK.model, Math.max(1, +PK.qty || 1)).wait)
      .some(function (a) { return a.parts.some(function (x) { return x.code === sel; }); });
    return '<div class="pkx-sel">' + (p ? imgTag(partImgId(p), 120, 'pk-img') : '') + '<div><b>' + esc(sel) + '</b> · ' + esc(extraName(sel)) +
      '<div class="small muted">' + (p && p.loc ? '📍 ' + esc(p.loc.replace(/^H9-/, '')) : 'ไม่มีช่องใน H9') + ' · หน่วย ' + esc(extraUnit(sel)) + '</div>' +
      (inPlan ? '<div class="small" style="color:#c26b00">⚠️ Part นี้มีอยู่ในรายการเบิกแล้ว — จะเพิ่มเป็นรายการแยก</div>' : '') + '</div></div>';
  }
  openModal('<h3>➕ เพิ่ม Part นอกรายการ</h3>' +
    '<div class="small muted">Part ที่เพิ่มจะมีหมายเหตุ "<b>' + PK_X_MARK + '</b>" ทุกเครื่องเห็น และบันทึกลงชีท Picks</div>' +
    '<div style="margin-top:8px"><input id="pkxQ" class="ed-note" type="text" autocomplete="off" autocapitalize="characters" spellcheck="false" placeholder="รหัส / ชื่อ Part"></div>' +
    '<div class="np-sug" id="pkxSug"></div>' +
    '<div class="actions"><button class="btn" id="pkxCam">📷 สแกน Part</button></div>' +
    '<div id="pkxSel">' + selHtml() + '</div>' +
    '<div class="pkq"><label for="pkxQty">จำนวนที่เบิก</label><div class="pkq-in"><button type="button" class="btn" id="pkxMinus">−</button>' +
      '<input id="pkxQty" type="number" inputmode="decimal" min="0" step="any" value="1"><button type="button" class="btn" id="pkxPlus">+</button></div></div>' +
    '<label class="small muted" for="pkxWhy">เหตุผล / หมายเหตุเพิ่มเติม</label><input id="pkxWhy" class="ed-note" type="text" maxlength="150" placeholder="เช่น ของเสียต้องเบิกเพิ่ม, BOM ขาด">' +
    '<div id="pkxMsg"></div>' +
    '<div class="actions"><button class="btn" id="pkxNo">ยกเลิก</button><button class="btn ck-yes" id="pkxOk">➕ เพิ่มเข้าใบเบิก</button></div>');
  function choose(code) { sel = String(code || '').toUpperCase().trim(); $('pkxSel').innerHTML = selHtml(); $('pkxSug').innerHTML = ''; $('pkxQ').value = ''; $('pkxMsg').innerHTML = ''; }
  var q = $('pkxQ');
  q.oninput = function () {
    var box = $('pkxSug');
    box.innerHTML = suggestCheckParts(q.value).map(function (r) {
      return '<button type="button" class="sug" data-pkxc="' + esc(r.code) + '"><b>' + esc(r.code) + '</b> · ' + esc(r.name || '') + (r.p && r.p.loc ? ' <span class="small muted">' + esc(r.p.loc.replace(/^H9-/, '')) + '</span>' : '') + '</button>';
    }).join('');
    Array.prototype.forEach.call(box.querySelectorAll('[data-pkxc]'), function (b) { b.onclick = function () { choose(b.getAttribute('data-pkxc')); }; });
  };
  q.onkeydown = function (e) {
    if (e.key !== 'Enter') return; e.preventDefault();
    var v = q.value.trim(); if (!v) return;
    var r = resolveScan(v), s = suggestCheckParts(v);
    choose(r ? r.parts[0].code : s.length ? s[0].code : v);
  };
  $('pkxCam').onclick = function () {
    var kept = { qty: $('pkxQty').value, why: $('pkxWhy').value };
    openCameraScanner(function (text) {
      var r = resolveScan(text), wq = parseWarehouseQr(text);
      openAddExtra(r ? r.parts[0].code : wq ? wq.code : String(text).trim());
      $('pkxQty').value = wq && wq.qty ? wq.qty : kept.qty; $('pkxWhy').value = kept.why;
      if (!r) $('pkxMsg').innerHTML = '<div class="small" style="color:#c26b00">⚠️ ไม่พบรหัสนี้ในข้อมูล H9 — ตรวจรหัสให้ถูกก่อนเพิ่ม</div>';
    }, { title: 'สแกน Part ที่จะเพิ่ม' });
  };
  function step(d) { var n = Number($('pkxQty').value) || 0; $('pkxQty').value = fmtQ(Math.max(0, n + d)); }
  $('pkxMinus').onclick = function () { step(-1); };
  $('pkxPlus').onclick = function () { step(1); };
  $('pkxNo').onclick = closeModal;
  $('pkxOk').onclick = function () {
    var v = String($('pkxQty').value).trim(), n = Number(v), err = '';
    if (!sel) err = 'เลือก Part ก่อน';
    else if (v === '' || isNaN(n) || n <= 0) err = 'ใส่จำนวนมากกว่า 0';
    if (err) { $('pkxMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ ' + err + '</div></div>'; return; }
    addPickExtra(sel, extraUnit(sel), fmtQ(n), $('pkxWhy').value.trim());
    closeModal(); renderPick(); window.scrollTo(0, y); beep(true); toast('➕ เพิ่ม ' + sel + ' × ' + fmtQ(n) + ' (' + PK_X_MARK + ')');
  };
  if (!pre) setTimeout(function () { if ($('pkxQ')) $('pkxQ').focus(); }, 50);
}
// รายละเอียด Part ที่เพิ่มทีหลัง: แก้จำนวน / ลบออก
function openExtraDetail(k) {
  var d = doneInfo(k); if (!d) return;
  var code = d.code || k.split(':')[1] || '', y = window.scrollY;
  openModal('<h3>➕ ' + esc(code) + ' — ' + PK_X_MARK + '</h3>' +
    '<div>' + esc(extraName(code)) + '</div><div class="pk-xnote">📝 ' + esc(d.remark || PK_X_MARK) + '</div>' +
    '<div class="small muted">เพิ่มเมื่อ ' + esc(fmtTime(d.at)) + (d.by ? ' · ' + esc(d.by) : '') + '</div>' +
    '<div class="pkq"><label for="pkxeQty">จำนวนที่เบิก</label><div class="pkq-in"><button type="button" class="btn" id="pkxeMinus">−</button>' +
      '<input id="pkxeQty" type="number" inputmode="decimal" min="0" step="any" value="' + esc(d.qty || '') + '"><button type="button" class="btn" id="pkxePlus">+</button><span class="small muted">' + esc(d.unit || '') + '</span></div></div>' +
    '<div id="pkxeMsg"></div>' +
    '<div class="actions"><button class="btn primary" id="pkxeSave">💾 บันทึกยอดใหม่</button></div>' +
    '<div class="actions"><button class="btn" id="pkxeNo">ปิด</button><button class="btn danger" id="pkxeDel">🗑 ลบออกจากใบเบิก</button></div>');
  function step(dd) { var n = Number($('pkxeQty').value) || 0; $('pkxeQty').value = fmtQ(Math.max(0, n + dd)); }
  $('pkxeMinus').onclick = function () { step(-1); };
  $('pkxePlus').onclick = function () { step(1); };
  $('pkxeNo').onclick = closeModal;
  $('pkxeDel').onclick = function () {
    if (!confirm('ลบ ' + code + ' ที่เพิ่มทีหลังออกจากใบเบิกนี้?')) return;
    toggleDone(k); closeModal(); renderPick(); window.scrollTo(0, y); toast('ลบ ' + code + ' ออกแล้ว');
  };
  $('pkxeSave').onclick = function () {
    var v = String($('pkxeQty').value).trim(), n = Number(v);
    if (v === '' || isNaN(n) || n <= 0) { $('pkxeMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ ใส่จำนวนมากกว่า 0</div></div>'; return; }
    if (fmtQ(n) !== String(d.qty)) setPickQty(k, fmtQ(n));
    closeModal(); renderPick(); window.scrollTo(0, y);
  };
}
// ======== 🧾 ใบเบิกร่วมกันทุกเครื่อง (Google Sheet ชีท Picks) ========
// 1 ใบเบิก = Job order (JOB:เลข Job) หรือ รุ่น|จำนวน|วันที่ (M:…) · เครื่องอื่นถามทุก 10 วินาทีระหว่างเปิดหน้าเบิก
// ไม่มีเน็ต → เก็บคิวไว้ส่งทีหลัง · ถ้ามีคนเบิกรายการนั้นไปก่อนแล้ว เซิร์ฟเวอร์ไม่บันทึกซ้ำ และแจ้งว่าใครเบิก
var PKQ = jget('h9pl_pickq') || [];
var PKS = { at: 0, err: '', busy: null };
function todayYmd() { return nowLocal().slice(0, 10); }
function curPickId() {
  if (!PK.model) return '';
  if (PK.src === 'job' && PK.job) return 'JOB:' + PK.job.no;
  return 'M:' + PK.model + '|' + Math.max(1, +PK.qty || 1) + '|' + (PK.day || todayYmd());
}
function pkQueue(op) { op.by = userName(); PKQ.push(op); jset('h9pl_pickq', PKQ); setTimeout(function () { syncPicks().catch(function () {}); }, 0); }
function srvTime(t) { var d = Date.parse(String(t).replace(' ', 'T') + '+07:00'); return isNaN(d) ? Date.now() : d; }
// รวมผลจากเซิร์ฟเวอร์ + รายการที่ยังรอส่งในเครื่องนี้ → PK.done
function applyPickRows(id, rows) {
  if (id !== curPickId()) return false;
  var m = {};
  (rows || []).forEach(function (r) { m[r.key] = { at: srvTime(r.at), by: r.by, qty: r.qty, code: r.code, unit: r.unit, remark: r.remark }; });
  PKQ.forEach(function (op) {
    if (op.id !== id) return;
    if (op.t === 'pick' && !m[op.key]) m[op.key] = { at: Date.now(), by: op.by, mine: 1, qty: op.item && op.item.qty, code: op.item && op.item.code, unit: op.item && op.item.unit, remark: op.item && op.item.remark };
    else if (op.t === 'qty') { if (m[op.key]) m[op.key].qty = op.qty; }
    else if (op.t === 'unpick') delete m[op.key];
    else if (op.t === 'reset') m = {};
  });
  var before = JSON.stringify(Object.keys(PK.done).sort().map(function (k) { return k + (PK.done[k].by || '') + '|' + (PK.done[k].qty || ''); }));
  PK.done = m; savePick();
  return before !== JSON.stringify(Object.keys(m).sort().map(function (k) { return k + (m[k].by || '') + '|' + (m[k].qty || ''); }));
}
function syncPicks() {
  if (PKS.busy) return PKS.busy;
  var id = curPickId();
  if (!apiUrl() || !id) return Promise.resolve(false);
  function next() {                                         // ส่งคิวทีละรายการ (ทุกใบเบิก)
    var op = PKQ[0]; if (!op) return Promise.resolve();
    var call = op.t === 'pick' ? api('pickItem', op.by, op.id, op.item) : op.t === 'qty' ? api('setPickQty', op.by, op.id, op.key, op.qty) : op.t === 'unpick' ? api('unpickItem', op.by, op.id, op.key) : api('resetPicks', op.by, op.id);
    return call.then(function (res) {
      PKQ.shift(); jset('h9pl_pickq', PKQ);
      if (res && res.conflict && op.id === curPickId()) toast('⚠️ ' + (res.conflict.by || 'มีคน') + ' เบิกรายการนี้ไปแล้วเมื่อ ' + fmtTime(srvTime(res.conflict.at)).slice(-5) + ' — ไม่บันทึกซ้ำ', 4500);
      return next();
    }, function (e) {
      if (e.network) throw e;                                 // ไม่มีเน็ต → เก็บไว้
      PKQ.shift(); jset('h9pl_pickq', PKQ); toast('ส่งรายการเบิกไม่สำเร็จ: ' + e.message, 4000); return next();
    });
  }
  PKS.busy = next().then(function () { return api('getPicks', id); }).then(function (rows) {
    PKS.busy = null; PKS.at = Date.now(); PKS.err = '';
    var changed = applyPickRows(id, rows);
    if (S.tab === 'pick' && $('modal').classList.contains('hidden')) {
      if (changed) { var y = window.scrollY; renderPick(); window.scrollTo(0, y); } else pickSyncLine();
    }
    if ($('camStatus') && changed) $('camStatus').innerHTML = pickCamStatus();
    return changed;
  }, function (e) {
    PKS.busy = null; PKS.err = e.network ? 'ออฟไลน์' : e.message;
    if (S.tab === 'pick') pickSyncLine();
    throw e;
  });
  return PKS.busy;
}
function pickSyncHtml() {
  if (!apiUrl()) return '📱 เก็บเฉพาะในเครื่องนี้ (ยังไม่ได้ต่อ Google Sheet)';
  var q = PKQ.filter(function (op) { return op.id === curPickId(); }).length;
  return (PKS.err ? '📴 ' + esc(PKS.err) + ' (ติ๊กได้ จะส่งให้เมื่อมีเน็ต)' : '🔄 ทุกเครื่องเห็นร่วมกัน') + (q ? ' · ⏳ รอส่ง ' + q + ' รายการ' : '') +
    (PKS.at ? ' · อัปเดต ' + fmtTime(PKS.at).slice(-5) : ' · กำลังโหลด…');
}
function pickSyncLine() { if ($('pkSync')) $('pkSync').innerHTML = pickSyncHtml(); }
setInterval(function () {
  if (S.tab === 'pick' && !document.hidden && curPickId()) syncPicks().catch(function () {});
}, 10000);
// ยืนยันก่อนทำเครื่องหมาย: กด "ยืนยันเบิกแล้ว" หรือสแกน QR ของ Part นั้น · ยกเลิกก็ต้องยืนยัน
function openPickConfirm(a) {
  var p0 = (a.locs && a.locs[0]) || a.parts[0], di = doneInfo(a.key), y = window.scrollY;
  function finish(ok) { closeModal(); renderPick(); window.scrollTo(0, y); if (ok) beep(true); }
  var where = (a.locs || []).map(function (p) { return '<span class="pk-loc ' + lnCls(p) + '">' + esc(p.loc.replace(/^H9-/, '')) + '</span>'; }).join(' ') || '<span class="pk-loc none">รอจัดพื้นที่</span>';
  openModal('<h3>' + (di ? '✅ เบิกแล้ว — แก้ยอด หรือ ยกเลิก' : '✅ ยืนยันเบิก Part นี้') + '</h3>' +
    '<div class="pkc"><div class="pk-top">' + where + '<span class="pk-need">× ' + esc(fmtQ(a.need)) + ' <small>' + esc(a.unit || '') + '</small></span></div>' +
      '<div class="pk-mid">' + imgTag(partImgId(p0), 240, 'pk-img big') + '<div><b>' + esc(p0.code) + '</b> · ' + esc(p0.name) + '<div class="small muted">' + esc(p0.spec || a.comp) + '</div></div></div>' +
      (di ? '<div class="pk-stamp">เบิกไปแล้วเมื่อ ' + esc(fmtTime(di.at)) + (di.by ? ' · ' + esc(di.by) : '') + '</div>' : '') + '</div>' +
    '<div class="pkq"><label for="pkcQty">✏️ จำนวนที่เบิกจริง</label><div class="pkq-in">' +
      '<button type="button" class="btn" id="pkcMinus" aria-label="ลด">−</button>' +
      '<input id="pkcQty" type="number" inputmode="decimal" min="0" step="any" value="' + esc(pickedQty(a) || fmtQ(a.need)) + '">' +
      '<button type="button" class="btn" id="pkcPlus" aria-label="เพิ่ม">+</button><span class="small muted">' + esc(a.unit || '') + ' · แผน ' + esc(fmtQ(a.need)) + '</span></div></div>' +
    '<div id="pkcMsg"></div>' +
    (di ? '<div class="actions"><button class="btn primary" id="pkcSave">💾 บันทึกยอดใหม่</button></div>' +
      '<div class="actions"><button class="btn" id="pkcNo">ปิด</button><button class="btn danger" id="pkcUndo">↩ ยกเลิกเบิกแล้ว</button></div>'
      : '<div class="actions"><button class="btn primary" id="pkcScan">📷 สแกน QR ยืนยัน</button></div>' +
        '<div class="actions"><button class="btn" id="pkcNo">ยกเลิก</button><button class="btn ck-yes" id="pkcOk">✅ ยืนยันเบิกแล้ว</button></div>'));
  $('pkcNo').onclick = closeModal;
  // อ่านจำนวนจากช่อง (ตัวเลข ≥ 0) · ไม่ถูกต้อง → แจ้งแล้วคืน null
  function readQty() {
    var v = String($('pkcQty').value).trim(), n = Number(v);
    if (v === '' || isNaN(n) || n < 0) { $('pkcMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ ใส่จำนวนให้ถูกต้อง (0 ขึ้นไป)</div></div>'; $('pkcQty').focus(); return null; }
    return fmtQ(n);
  }
  function stepQty(d) { var n = Number($('pkcQty').value) || 0; $('pkcQty').value = fmtQ(Math.max(0, n + d)); }
  $('pkcMinus').onclick = function () { stepQty(-1); };
  $('pkcPlus').onclick = function () { stepQty(1); };
  $('pkcQty').onfocus = function () { this.select(); };
  if (di) {
    $('pkcUndo').onclick = function () { toggleDone(a.key); finish(false); toast('ยกเลิกเบิกแล้ว'); };
    $('pkcSave').onclick = function () {
      var q = readQty(); if (q == null) return;
      if (q === (pickedQty(a) || fmtQ(a.need))) { closeModal(); return; }
      setPickQty(a.key, q); finish(false); toast('✏️ แก้ยอด ' + p0.code + ' เป็น ' + q + ' ' + (a.unit || ''));
    };
    return;
  }
  $('pkcOk').onclick = function () {
    var q = readQty(); if (q == null) return;
    var d = doneInfo(a.key);
    if (d) { finish(false); toast('⚠️ ' + (d.by || 'มีคน') + ' เบิกรายการนี้ไปแล้วเมื่อ ' + fmtTime(d.at).slice(-5), 4000); return; }
    toggleDone(a.key, q); finish(true);
  };
  $('pkcScan').onclick = function () {
    var qScan = readQty(); if (qScan == null) return;
    openCameraScanner(function (text) {
      var r = resolveScan(text), ok = r && a.parts.some(function (p) { return r.parts.indexOf(p) >= 0; });
      if (ok) { var d0 = doneInfo(a.key); if (d0) { renderPick(); toast('⚠️ ' + (d0.by || 'มีคน') + ' เบิกรายการนี้ไปแล้ว', 4000); return; } toggleDone(a.key, qScan); renderPick(); window.scrollTo(0, y); beep(true); toast('✅ สแกนตรง — เบิก ' + p0.code + ' แล้ว'); return; }
      beep(false); openPickConfirm(a);
      $('pkcMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ ไม่ใช่ Part นี้</div>สแกนได้: <b>' + esc(r ? r.parts[0].code + ' · ' + r.parts[0].name : text) + '</b></div>';
    }, { title: 'สแกน QR ยืนยัน — ' + p0.code });
  };
}
function pickRowHtml(a, i) {
  var di = doneInfo(a.key), done = !!di, p0 = (a.locs && a.locs[0]) || a.parts[0];
  var f = PK.f || 'all';
  if ((f === 'todo' && done) || (f === 'done' && !done)) return '';
  var locs = (a.locs || []).map(function (p) { return '<span class="pk-loc ' + lnCls(p) + '">' + esc(p.short || p.loc.replace(/^H9-/, '')) + '</span>'; }).join('');
  return '<div class="pk-row' + (done ? ' done' : '') + '">' +
    '<button class="pk-chk" data-pkdone="' + esc(a.key) + '" aria-label="' + (done ? 'ยกเลิกเบิกแล้ว' : 'ทำเครื่องหมายเบิกแล้ว') + '">' +
      (done ? '<b>✓</b><small>เบิกแล้ว</small>' : '<span class="box"></span><small>' + (i + 1) + '</small>') + '</button>' +
    '<div class="pk-body" data-pkdone="' + esc(a.key) + '">' +
      (done ? '<div class="pk-stamp">✅ เบิกแล้ว ' + esc(fmtTime(di.at)) + (di.by ? ' · ' + esc(di.by) : '') + '</div>' : '') +
      '<div class="pk-top">' + (locs || '<span class="pk-loc none">รอจัดพื้นที่</span>') + (done && pickedQty(a) && pickedQty(a) !== fmtQ(a.need)
        ? '<span class="pk-need edited">✏️ × ' + esc(pickedQty(a)) + ' <small>' + esc(a.unit || '') + '</small><s>แผน ' + esc(fmtQ(a.need)) + '</s></span>'
        : '<span class="pk-need">× ' + esc(fmtQ(a.need)) + ' <small>' + esc(a.unit || '') + '</small></span>') + '</div>' +
      '<div class="pk-mid">' + imgTag(partImgId(p0), 160, 'pk-img') + '<div><b>' + esc(p0.code) + '</b> · ' + esc(p0.name) +
      '<div class="small muted">' + esc(a.comp) + ' · ' + esc(fmtQ(a.per)) + '/ตัว' + (a.locs && a.locs.length > 1 ? ' · มี ' + a.locs.length + ' ช่อง หยิบช่องไหนก็ได้' : '') + '</div></div>' +
      '<button class="pk-info" data-pki="' + p0.i + '" aria-label="รายละเอียด">🔍</button></div>' +
    '</div></div>';
}
// ---- 📋 ดึง Job order จากระบบ Job-order-tracking (ชีท Plan ที่ Publish เป็น CSV) ----
var JOB_CSV = 'https://docs.google.com/spreadsheets/d/e/2PACX-1vRlXWxz5TKmlYhh7oxo3Fz2KgWK36xlJD8k9NTNK6XUFs5c1RRnYIkAYizQUzJHJofOGFAQaVvy47gT/pub?output=csv&gid=1416776201';
var JOBS = jget('h9pl_jobs'); if (JOBS && !JOBS.v2) JOBS = null; var _j = 0, jobLoading = null, jobErr = '';
function parseCsv(t) {
  var rows = [], row = [], f = '', q = false;
  for (var i = 0; i < t.length; i++) {
    var c = t[i];
    if (q) { if (c === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
    else if (c === '"') q = true;
    else if (c === ',') { row.push(f); f = ''; }
    else if (c === '\n' || c === '\r') { if (c === '\r' && t[i + 1] === '\n') i++; row.push(f); rows.push(row); row = []; f = ''; }
    else f += c;
  }
  if (f !== '' || row.length) { row.push(f); rows.push(row); }
  return rows;
}
function jobsFromCsv(t) {
  var rows = parseCsv(t).filter(function (r) { return r.some(function (x) { return String(x).trim(); }); });
  if (!rows.length) return [];
  var h = rows[0].map(function (x) { return String(x).trim(); }), L = h.map(function (x) { return x.toLowerCase(); });
  // หาคอลัมน์ตามลำดับความสำคัญของคำค้น (ไม่ใช่คอลัมน์แรกที่เจอคำใดคำหนึ่ง) · หัวคอลัมน์อาจมีขึ้นบรรทัดใหม่/เว้นวรรคซ้ำ
  L = L.map(function (x) { return x.replace(/\s+/g, ' '); });
  function col(exact, sub) {
    for (var i = 0; i < h.length; i++) if (exact.some(function (e) { return L[i] === e.toLowerCase(); })) return i;
    for (var k = 0; k < sub.length; k++) for (var j = 0; j < L.length; j++) if (L[j].indexOf(sub[k]) >= 0) return j;
    return -1;
  }
  function numCol(rx, avoid) {   // คอลัมน์ตัวเลขที่ชื่อเข้า rx · เลือกอันที่มีค่าตัวเลข > 0 มากที่สุด
    var best = -1, bestN = -1;
    L.forEach(function (k, i) {
      if (!rx.test(k) || (avoid && avoid.test(k))) return;
      var n = 0; for (var r = 1; r < rows.length && r < 400; r++) if (parseInt(String(rows[r][i] || '').replace(/,/g, ''), 10) > 0) n++;
      if (n > bestN) { best = i; bestN = n; }
    });
    return best;
  }
  var cJob = col([], ['job order no', 'job order', 'job no', 'หมายเลขกำกับงาน']), cModel = col(['Order model'], ['order model', 'model']);
  var cPlan = numCol(/plan|แผน/, /date|วันที่|time|เวลา|%/), cAct = numCol(/^actual|ยอดผลิต|ผลิตได้/, /date|วันที่|%|scan|แสกน/), cDate = col(['Date'], ['date', 'วันที่']);
  if (cPlan < 0) cPlan = numCol(/qty|จำนวน/, /date|%|actual|fg/);
  var cScan = L.findIndex ? L.findIndex(function (k) { k = k.replace(/\s/g, ''); return k.indexOf('actualscan') >= 0 || k.indexOf('barcodeactual') >= 0 || k.indexOf('ยอดแสกน') >= 0; }) : -1;
  var cSt = L.indexOf('status'); if (cSt < 0) cSt = L.indexOf('สถานะ');
  if (cJob < 0 || cModel < 0) throw new Error('ไม่พบคอลัมน์ Job order / Order model');
  function num(v) { return parseInt(String(v || '').replace(/,/g, ''), 10) || 0; }
  return rows.slice(1).map(function (r) {
    var plan = num(r[cPlan]), act = Math.max(cAct >= 0 ? num(r[cAct]) : 0, cScan >= 0 ? num(r[cScan]) : 0);
    var st = cSt >= 0 ? String(r[cSt] || '').trim().toLowerCase() : '';
    return { no: String(r[cJob] || '').trim(), model: String(r[cModel] || '').trim(), plan: plan, act: act, date: cDate >= 0 ? String(r[cDate] || '').trim() : '',
      closed: /^(closed?|archived?)$/.test(st) };
  }).filter(function (j) { return j.no && j.model; });
}
function loadJobs(force) {
  if (jobLoading) return jobLoading;
  if (!force && JOBS && Date.now() - JOBS.at < 10 * 60 * 1000) return Promise.resolve(JOBS);
  jobLoading = fetch(JOB_CSV + '&_t=' + Date.now()).then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); }).then(function (t) {
    JOBS = { at: Date.now(), v2: 1, list: jobsFromCsv(t) }; jset('h9pl_jobs', JOBS); jobErr = ''; return JOBS;
  }).catch(function (e) { jobErr = String(e && e.message || e); throw e; }).then(function (v) { jobLoading = null; return v; }, function (e) { jobLoading = null; throw e; });
  return jobLoading;
}
// ชื่อรุ่นใน Job order กับชื่อชีท BOM เขียนไม่เหมือนกันเป๊ะ (Q03 ↔ QO3, / ↔ -) → เทียบแบบหลวม
function mkey(s) { return wkey(s).replace(/O/g, '0'); }
function bomModelFor(name) {
  var k = mkey(name); if (!k || !WHB) return '';
  var list = modelList(), hit = list.filter(function (m) { return mkey(m) === k; })[0];
  if (hit) return hit;
  var pre = list.filter(function (m) { var x = mkey(m); return x.indexOf(k) === 0 || k.indexOf(x) === 0; });
  pre.sort(function (a, b) { return Math.abs(mkey(a).length - k.length) - Math.abs(mkey(b).length - k.length); });
  return pre[0] || '';
}
// ---- 🆕 Job ที่สร้างในแอป (ชีท PickJobs) — ใช้ตอนไม่มี Job order ให้เลือก ----
var APPJOBS = jget('h9pl_appjobs') || [];
function appJob(r) {
  var m = String(r.at || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  return { no: r.no, model: r.model, plan: +r.qty || 0, act: 0, date: m ? (+m[3]) + '/' + (+m[2]) + '/' + m[1] : '', closed: false, app: 1, by: r.by || '' };
}
function setAppJobs(rows) { APPJOBS = (rows || []).map(appJob); jset('h9pl_appjobs', APPJOBS); }
function loadAppJobs() {
  if (!apiUrl()) return Promise.resolve(APPJOBS);
  return api('getPickJobs').then(function (rows) { setAppJobs(rows); return APPJOBS; });
}
function allJobs() { return APPJOBS.concat((JOBS && JOBS.list) || []); }
function openCreateJob(prefill) {
  if (!apiUrl()) { toast('ยังไม่ได้ต่อ Google Sheet — สร้าง Job ไม่ได้', 3500); return; }
  var m0 = bomModelFor(prefill || '') || '';
  openModal('<h3>➕ สร้าง Job ใหม่</h3><div class="small muted">ใช้ตอนไม่มี Job order ให้เลือก · ทุกเครื่องจะเห็น Job นี้ (ไม่ส่งเข้าระบบ Job-order-tracking)</div>' +
    '<label class="small muted">รุ่น (จาก BOM)</label><input id="cjModel" class="ed-note" type="text" autocomplete="off" autocapitalize="characters" spellcheck="false" placeholder="พิมพ์รุ่น เช่น QO3-100EZ18" value="' + esc(m0) + '">' +
    '<div class="np-sug" id="cjSug"></div>' +
    '<label class="small muted">จำนวนที่จะผลิต (ตัว)</label><input id="cjQty" class="ed-note" type="number" inputmode="numeric" min="1" placeholder="เช่น 100">' +
    '<input id="cjNote" class="ed-note" type="text" maxlength="200" placeholder="หมายเหตุ (ไม่บังคับ)">' +
    '<div id="cjMsg"></div><div class="actions"><button class="btn" id="cjNo">ยกเลิก</button><button class="btn primary" id="cjOk">➕ สร้าง Job</button></div>');
  var mi = $('cjModel');
  mi.oninput = function () {
    $('cjSug').innerHTML = suggestModels(mi.value).map(function (m) { return '<button type="button" class="sug" data-cjm="' + esc(m) + '"><b>' + esc(m) + '</b></button>'; }).join('');
    Array.prototype.forEach.call(document.querySelectorAll('[data-cjm]'), function (b) { b.onclick = function () { mi.value = b.getAttribute('data-cjm'); $('cjSug').innerHTML = ''; $('cjQty').focus(); }; });
  };
  $('cjNo').onclick = closeModal;
  $('cjOk').onclick = function () {
    var model = WHB && WHB.models[mi.value.trim()] ? mi.value.trim() : bomModelFor(mi.value), qty = Math.round(+$('cjQty').value || 0), btn = this;
    if (!model) { $('cjMsg').innerHTML = '<div class="msg err small">ไม่พบรุ่นนี้ใน BOM — เลือกจากรายการแนะนำ</div>'; return; }
    if (qty < 1) { $('cjMsg').innerHTML = '<div class="msg err small">ใส่จำนวนที่จะผลิต</div>'; return; }
    btn.disabled = true; btn.textContent = 'กำลังสร้าง…';
    api('createPickJob', userName(), model, qty, $('cjNote').value).then(function (res) {
      setAppJobs(res.jobs); closeModal(); PK.jq = ''; useJob(res.job.no); toast('สร้าง Job ' + res.job.no + ' แล้ว', 3000);
    }, function (e) {
      btn.disabled = false; btn.textContent = '➕ สร้าง Job';
      $('cjMsg').innerHTML = '<div class="msg err small">' + esc(e.network ? 'ไม่มีเน็ต — ต้องต่อเน็ตเพื่อสร้าง Job ให้ทุกเครื่องเห็น' : e.message) + '</div>';
    });
  };
  setTimeout(function () { (m0 ? $('cjQty') : mi).focus(); }, 50);
}
function jobFind(q) {
  var list = allJobs(), Q = mkey(q);
  var a = list.filter(function (j) { return !j.closed && (!Q || mkey(j.no).indexOf(Q) >= 0 || mkey(j.model).indexOf(Q) >= 0); });
  // ใหม่สุดก่อน: เทียบวันที่ (d/m/y) แล้วค่อยเลข Job
  function dk(j) { var m = String(j.date).match(/(\d+)\/(\d+)\/(\d{4})/); return m ? m[3] + ('0' + m[2]).slice(-2) + ('0' + m[1]).slice(-2) : ''; }
  a.sort(function (x, y) { return dk(y).localeCompare(dk(x)) || String(y.no).localeCompare(String(x.no)); });
  return a.slice(0, 40);
}
function jobPickHtml() {
  var q = PK.jq || '', open = jobFind(q).filter(function (j) { return !j.closed; });   // เฉพาะ Job ที่ยังไม่ปิด
  return '<div class="search"><div class="search-wrap">' +
      '<input id="pkJob" type="text" autocomplete="off" autocapitalize="characters" spellcheck="false" placeholder="Job order / รุ่น เช่น SCDD2025" value="' + esc(q) + '">' +
      '<button class="clear' + (q ? '' : ' hidden') + '" id="pkJClr" aria-label="ล้าง">✕</button></div>' +
      '<button class="scan-btn" id="pkJCam">📷</button></div>' +
    '<div class="small muted pk-src">Job order ที่ยังไม่ปิด จากระบบ Job-order-tracking · ' + (JOBS ? JOBS.list.filter(function (j) { return !j.closed; }).length + ' Job · อัปเดต ' + fmtTime(JOBS.at) : (jobLoading ? 'กำลังโหลด…' : 'ยังไม่ได้โหลด')) +
      (jobErr ? ' · <span style="color:var(--red)">โหลดไม่ได้: ' + esc(jobErr) + '</span>' : '') + ' <button class="linkbtn" id="pkJReload">🔄 โหลดใหม่</button>' +
      '</div>' +
    '<div class="actions"><button class="btn" id="pkJNew">➕ สร้าง Job ใหม่ (ไม่มี Job ให้เลือก)</button></div>' +
    (!JOBS && !APPJOBS.length ? '<div class="msg idle">' + (jobLoading ? '⏳ กำลังโหลด Job order…' : 'ยังไม่มีรายการ Job order — ต่อเน็ตแล้วกด 🔄 โหลดใหม่') + '</div>' :
      open.length ? open.map(function (j) {
        var bm = bomModelFor(j.model), left = Math.max(0, j.plan - j.act);
        return '<button class="sug job-row' + (j.closed ? ' dim' : '') + '" data-job="' + esc(j.no) + '"><div><b>' + esc(j.no) + '</b> ' + (j.app ? '<span class="tag chg">🆕 สร้างในแอป' + (j.by ? ' · ' + esc(j.by) : '') + '</span>' : '') + '</div>' +
          '<div>' + esc(j.model) + ' · Plan <b>' + j.plan + '</b>' + (j.act ? ' · ผลิตแล้ว ' + j.act + ' · เหลือ <b>' + left + '</b>' : '') + (j.date ? ' <span class="small muted">' + esc(j.date) + '</span>' : '') + '</div>' +
          '<div class="small ' + (bm ? 'muted' : '') + '" style="' + (bm ? '' : 'color:var(--amber)') + '">' + (bm ? 'BOM: ' + esc(bm) : '⚠️ ไม่พบรุ่นนี้ใน BOM — เลือกรุ่นเองได้') + '</div></button>';
      }).join('') : '<div class="msg warn">ไม่พบ Job order ที่ตรงกับ “' + esc(q) + '”<div class="actions"><button class="btn primary" id="pkJNew2">➕ สร้าง Job ใหม่' + (bomModelFor(q) ? ' รุ่น ' + esc(bomModelFor(q)) : '') + '</button></div></div>');
}
function useJob(no) {
  var j = allJobs().filter(function (x) { return x.no === no; })[0]; if (!j) return;
  var bm = (WHB && WHB.models[j.model]) ? j.model : bomModelFor(j.model), left = Math.max(0, j.plan - j.act);
  PK.job = { no: j.no, model: j.model, plan: j.plan, act: j.act, app: j.app ? 1 : 0, by: j.by || '' };
  if (bm !== PK.model) PK.done = {};
  PK.model = bm; PK.qty = left || j.plan || 1; PK.src = 'job'; savePick(); renderPick();
  if (!bm) toast('ไม่พบรุ่น ' + j.model + ' ใน BOM — พิมพ์เลือกรุ่นเอง', 3500);
}
function bindPickSrc() {
  Array.prototype.forEach.call(document.querySelectorAll('[data-pksrc]'), function (b) {
    b.onclick = function () {
      PK.src = b.getAttribute('data-pksrc'); savePick(); renderPick();
      if (PK.src === 'job') loadAppJobs().then(function () { if (S.tab === 'pick' && !PK.job) renderPick(); }, function () {});
      if (PK.src === 'job') loadJobs().then(function () { if (S.tab === 'pick') renderPick(); }, function () { if (S.tab === 'pick') renderPick(); });
    };
  });
}
function bindJobPick() {
  var ji = $('pkJob');
  ji.oninput = function () {
    PK.jq = ji.value; savePick(); var pos = ji.selectionStart; renderPick();
    var n = $('pkJob'); if (n) { n.focus(); try { n.setSelectionRange(pos, pos); } catch (e) { /* ok */ } }
  };
  ji.onkeydown = function (e) { if (e.key === 'Enter') { e.preventDefault(); var a = jobFind(ji.value).filter(function (j) { return !j.closed; }); if (a.length === 1) useJob(a[0].no); } };
  $('pkJClr').onclick = function () { PK.jq = ''; savePick(); renderPick(); };
  $('pkJNew').onclick = function () { openCreateJob(PK.jq || ''); };
  if ($('pkJNew2')) $('pkJNew2').onclick = function () { openCreateJob(PK.jq || ''); };
  $('pkJCam').onclick = function () {
    openCameraScanner(function (t) {
      var a = jobFind(t).filter(function (j) { return !j.closed; }); PK.jq = a.length ? t.trim() : t.trim(); savePick();
      if (a.length === 1) useJob(a[0].no); else renderPick();
    }, { title: 'สแกน Job order' });
  };
  $('pkJReload').onclick = function () {
    loadAppJobs().catch(function () {});
    loadJobs(true).then(function () { toast('โหลด Job order แล้ว'); }, function () { toast('โหลด Job order ไม่ได้ — ใช้ข้อมูลเดิมในเครื่อง', 3000); }).then(function () { if (S.tab === 'pick') renderPick(); });
    renderPick();
  };
  Array.prototype.forEach.call(document.querySelectorAll('[data-job]'), function (b) { b.onclick = function () { useJob(b.getAttribute('data-job')); }; });
}
function renderPick() {
  var M = PK.model && WHB && WHB.models[PK.model] ? PK.model : '';
  var sid = curPickId();
  if (PK.sid !== sid) { PK.sid = sid; PK.done = {}; applyPickRows(sid, []); PKS.at = 0; savePick(); if (sid) setTimeout(function () { syncPicks().catch(function () {}); }, 0); }
  var src = PK.src === 'job' ? 'job' : 'model';
  var seg = '<div class="seg pk-srcseg"><button data-pksrc="model" class="' + (src === 'model' ? 'active' : '') + '">🔎 ค้นจากรุ่น</button>' +
    '<button data-pksrc="job" class="' + (src === 'job' ? 'active' : '') + '">📋 จาก Job order</button></div>';
  if (src === 'job' && !PK.job) {
    $('main').innerHTML = seg + jobPickHtml(); bindPickSrc(); bindJobPick(); return;
  }
  var jobCard = src === 'job' && PK.job ? '<div class="pk-job"><div class="pk-jobt"><div><span class="small muted">' + (PK.job.app ? '🆕 Job สร้างในแอป' : '📋 Job order') + '</span> <b>' + esc(PK.job.no) + '</b></div>' +
    '<div class="small">รุ่นใน Job: ' + esc(PK.job.model) + ' · Plan ' + PK.job.plan + (PK.job.act ? ' · ผลิตแล้ว ' + PK.job.act + ' → เบิกส่วนที่เหลือ' : '') + '</div></div>' +
    '<div class="pk-jobb"><button class="btn sm" id="pkJChange">เปลี่ยน Job</button>' + (PK.job.app ? '<button class="btn sm" id="pkJClose">✔ ปิด Job</button>' : '') + '</div></div>' : '';
  var head = seg + jobCard + '<div class="search"><div class="search-wrap">' +
      '<input id="pkModel" type="text" autocomplete="off" autocapitalize="characters" spellcheck="false" placeholder="พิมพ์รุ่น เช่น QO3-250EZ30" value="' + esc(PK.model || '') + '">' +
      '<button class="clear' + (PK.model ? '' : ' hidden') + '" id="pkClr" aria-label="ล้าง">✕</button></div>' +
      '<div class="pk-qty"><input id="pkQty" type="number" inputmode="numeric" min="1" value="' + esc(PK.qty || 1) + '"><span>ตัว</span></div></div>' +
    '<div class="np-sug" id="pkSug"></div>' +
    '<div class="small muted pk-src">BOM จาก WHSYS · ' + (WHB ? modelList().length + ' รุ่น · อัปเดต ' + fmtTime(WHB.at) : (whLoading || whLive ? 'กำลังโหลด…' : 'ยังไม่ได้โหลด')) +
      (whLive ? ' · ⏳ กำลังโหลดฉบับล่าสุดจาก WHSYS (อาจถึง 1 นาที)' : '') +
      (whErr ? ' · <span style="color:var(--red)">โหลดไม่ได้: ' + esc(whErr) + '</span>' : '') + ' <button class="linkbtn" id="pkReload">🔄 โหลดใหม่</button></div>';
  var body = '';
  if (!WHB) body = '<div class="msg idle">' + (whLoading || whLive ? '⏳ กำลังโหลด BOM…' : 'ยังไม่มี BOM ในเครื่อง — ต่อเน็ตแล้วกด 🔄 โหลดใหม่') + (whErr ? '<div class="small" style="color:var(--red)">' + esc(whErr) + '</div>' : '') + '</div>';
  else if (!M) body = '<div class="msg idle">เลือกรุ่นที่จะผลิต แล้วใส่จำนวน → แอปจะบอกว่าต้องไปหยิบ Part จาก <b>ช่องไหน เท่าไหร่</b> เรียงตามทางเดิน L1 → L8</div>';
  else {
    var plan = pickPlan(M, Math.max(1, +PK.qty || 1)), n = plan.pick.length + plan.wait.length;
    var dn = plan.pick.concat(plan.wait).filter(function (a) { return PK.done[a.key]; }).length, pct = n ? Math.round(dn / n * 100) : 0;
    body = '<div class="ck-prog pk-sum"><div class="pk-title">' + (src === 'job' && PK.job ? '<span class="small muted">' + esc(PK.job.no) + '</span><br>' : '') + '<b>' + esc(M) + '</b> × ' + esc(PK.qty) + ' ตัว</div>' +
      '<div class="ck-bar"><i class="ok" style="width:' + pct + '%"></i></div>' +
      '<div class="small pk-sync" id="pkSync">' + pickSyncHtml() + '</div>' +
      '<div class="ck-nums"><span>หยิบแล้ว <b>' + dn + '</b>/' + n + ' รายการ</span><span>📍 ' + plan.pick.length + ' จากชั้นวาง</span>' +
        (plan.wait.length ? '<span>⏳ รอจัดพื้นที่ ' + plan.wait.length + '</span>' : '') + '</div>' +
      rackPickHtml(plan) +
      '<div class="actions"><button class="btn primary" id="pkScan">📷 สแกนยืนยันที่หยิบ</button></div>' +
      '<div class="actions"><button class="btn" id="pkAddX">➕ เพิ่ม Part นอกรายการ</button></div>' +
      '<div class="actions"><button class="btn" id="pkCsv">⬇️ CSV</button><button class="btn" id="pkReset">↺ เริ่มนับใหม่</button></div></div>' +
      '<div class="filters pk-f">' + [['all', 'ทั้งหมด ' + n], ['todo', '☐ ยังไม่เบิก ' + (n - dn)], ['done', '✅ เบิกแล้ว ' + dn]].map(function (c) {
        return '<button class="fchip' + ((PK.f || 'all') === c[0] ? ' active' : '') + '" data-pkf="' + c[0] + '">' + c[1] + '</button>'; }).join('') + '</div>' +
      ((PK.f === 'todo' && dn === n && n) ? '<div class="msg ok">🎉 เบิกครบทุกรายการแล้ว</div>' : '') +
      '<div id="pkMsg"></div>' +
      (plan.pick.length ? '<div class="count pk-routehd"><span>📍 หยิบจากชั้นวาง H9 — เรียงตามล็อก เดินทางเดียว</span>' +
        '<button class="btn sm" id="pkDir">⇄ เริ่มจากช่อง ' + (PK.dir === -1 ? '40' : '01') + '</button></div>' + pickGroupsHtml(plan.pick) : '') +
      (plan.wait.length ? '<div class="count"><span>⏳ มีใน H9 แต่ยังรอจัดพื้นที่</span></div>' + plan.wait.map(function (a, i) { return pickRowHtml(a, plan.pick.length + i); }).join('') : '') +
      (pickExtras().length && PK.f !== 'todo' ? '<div class="count pk-xhd"><span>➕ ' + PK_X_MARK + ' (นอกรายการ BOM) ' + pickExtras().length + ' รายการ</span></div>' + pickExtras().map(extraRowHtml).join('') : '') +
      (plan.other.length ? '<details class="pk-other" data-k="pkother"' + detOpen('pkother', false) + '><summary>📦 ไม่มีในชั้นวาง H9 ' + plan.other.length + ' รายการ (หยิบที่อื่น)</summary>' +
        plan.other.map(function (a) { return '<div class="pk-o"><b>' + esc(a.comp) + '</b> · ' + esc(a.desc) + '<span>× ' + esc(fmtQ(a.need)) + ' ' + esc(a.unit) + '</span></div>'; }).join('') + '</details>' : '');
  }
  $('main').innerHTML = head + body;
  bindPickSrc();
  if ($('pkJChange')) $('pkJChange').onclick = function () { PK.job = null; savePick(); renderPick(); };
  if ($('pkJClose')) $('pkJClose').onclick = function () {
    if (!confirm('ปิด Job ' + PK.job.no + '? (จะหายจากรายการ Job ของทุกเครื่อง)')) return;
    var no = PK.job.no, btn = this; btn.disabled = true;
    api('closePickJob', userName(), no).then(function (rows) { setAppJobs(rows); PK.job = null; savePick(); renderPick(); toast('ปิด Job ' + no + ' แล้ว'); },
      function (e) { btn.disabled = false; toast(e.network ? 'ไม่มีเน็ต — ปิด Job ไม่ได้' : e.message, 3500); });
  };
  var mi = $('pkModel'), sug = $('pkSug');
  function pickModel(m) { if (m !== PK.model) PK.done = {}; PK.model = m; PK.day = todayYmd(); if (src === 'model') PK.job = null; savePick(); renderPick(); }
  mi.oninput = function () {
    $('pkClr').classList.toggle('hidden', !mi.value);
    sug.innerHTML = suggestModels(mi.value).map(function (m) {
      var n = WHB.models[m].length;
      return '<button type="button" class="sug" data-pkm="' + esc(m) + '"><b>' + esc(m) + '</b> <span class="small muted">' + n + ' บรรทัดใน BOM</span></button>';
    }).join('') || (mi.value.trim() && WHB ? '<div class="small muted">ไม่พบรุ่นนี้ใน BOM</div>' : '');
    Array.prototype.forEach.call(sug.querySelectorAll('[data-pkm]'), function (b) { b.onclick = function () { pickModel(b.getAttribute('data-pkm')); }; });
  };
  mi.onkeydown = function (e) {
    if (e.key !== 'Enter') return; e.preventDefault();
    var s = suggestModels(mi.value), ex = modelList().filter(function (m) { return wkey(m) === wkey(mi.value); })[0];
    if (ex || s.length) pickModel(ex || s[0]);
  };
  $('pkClr').onclick = function () { PK.model = ''; PK.done = {}; savePick(); renderPick(); setTimeout(function () { if ($('pkModel')) $('pkModel').focus(); }, 0); };
  $('pkQty').onchange = function () { PK.qty = Math.max(1, Math.round(+this.value || 1)); PK.day = todayYmd(); savePick(); renderPick(); };
  $('pkReload').onclick = function () {
    loadWh(true).then(function () { toast('โหลด BOM แล้ว ' + modelList().length + ' รุ่น'); }, function () { toast('โหลด BOM ไม่ได้ — ใช้ข้อมูลเดิมในเครื่อง', 3000); }).then(function () { if (S.tab === 'pick') renderPick(); });
    loadWhImg(true).catch(function () {});
    renderPick();
  };
  if (!M) return;
  var plan2 = pickPlan(M, Math.max(1, +PK.qty || 1));
  $('pkAddX').onclick = function () { openAddExtra(); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-pkx]'), function (b) {
    b.onclick = function () { openExtraDetail(b.getAttribute('data-pkx')); };
  });
  Array.prototype.forEach.call(document.querySelectorAll('[data-pkdone]'), function (b) {
    b.onclick = function (e) {
      if (e.target.closest('[data-pki]')) return;                   // ปุ่ม 🔍 = ดูรายละเอียด ไม่ติ๊ก
      var k = b.getAttribute('data-pkdone'), a = plan2.pick.concat(plan2.wait).filter(function (x) { return x.key === k; })[0];
      if (a) openPickConfirm(a);
    };
  });
  if ($('pkDir')) $('pkDir').onclick = function () { PK.dir = PK.dir === -1 ? 1 : -1; savePick(); renderPick(); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-pkf]'), function (b) {
    b.onclick = function () { PK.f = b.getAttribute('data-pkf'); savePick(); renderPick(); };
  });
  Array.prototype.forEach.call(document.querySelectorAll('[data-pki]'), function (b) {
    b.onclick = function (e) { e.stopPropagation(); showDetail(PARTS[+b.getAttribute('data-pki')]); };
  });
  $('pkReset').onclick = function () { if (confirm('ล้างที่ติ๊กเบิกไว้ทั้งหมดของใบเบิกนี้?' + (apiUrl() ? '\n(ทุกเครื่องจะเห็นว่าล้างแล้ว)' : ''))) { PK.done = {}; pkQueue({ t: 'reset', id: curPickId() }); savePick(); renderPick(); } };
  $('pkCsv').onclick = function () {
    var rows = [['ลำดับ', 'ช่อง', 'รหัส', 'ชื่อ', 'Component (BOM)', 'ต่อ 1 ตัว', 'ต้องหยิบ', 'หน่วย', 'หยิบแล้ว', 'ยอดที่เบิกจริง', 'หมายเหตุ']], n = 0;
    plan2.pick.concat(plan2.wait).forEach(function (a) {
      var p = (a.locs && a.locs[0]) || a.parts[0];
      rows.push([++n, (a.locs || []).map(function (x) { return x.loc; }).join(' / ') || 'รอจัดพื้นที่', p.code, p.name, a.comp, fmtQ(a.per), fmtQ(a.need), a.unit, doneInfo(a.key) ? 'Y ' + fmtTime(doneInfo(a.key).at) + ' ' + doneInfo(a.key).by : '', doneInfo(a.key) ? (pickedQty(a) || fmtQ(a.need)) : '', '']);
    });
    plan2.other.forEach(function (a) { rows.push(['', 'ไม่มีใน H9', '', a.desc, a.comp, fmtQ(a.per), fmtQ(a.need), a.unit, '', '', '']); });
    pickExtras().forEach(function (e) { var c = e.d.code || ''; var p = extraPart(c); rows.push([++n, p && p.loc ? p.loc : '', c, extraName(c), '', '', '', e.d.unit || '', 'Y ' + fmtTime(e.d.at) + ' ' + (e.d.by || ''), e.d.qty || '', e.d.remark || PK_X_MARK]); });
    downloadCsv('pick_' + M + '_x' + PK.qty + '.csv', rows);
  };
  $('pkScan').onclick = function () {
    openCameraScanner(null, { title: 'สแกน Part ที่หยิบ — ' + M, status: pickCamStatus, onEach: pickScan });
    onModalClose = (function (prev) { return function () { if (prev) prev(); renderPick(); }; })(onModalClose);
  };
}
var PK_LAST = null;
function pickScan(text) {
  var plan = pickPlan(PK.model, Math.max(1, +PK.qty || 1)), r = resolveScan(text);
  if (!plan) return 'err';
  var items = plan.pick.concat(plan.wait), hit = null;
  if (r) items.forEach(function (a) { if (!hit && a.parts.some(function (p) { return r.parts.indexOf(p) >= 0; })) hit = a; });
  if (!hit) { PK_LAST = { ok: false, text: r ? r.parts[0].code + ' · ' + r.parts[0].name : text }; beep(false); }
  else if (PK.done[hit.key] && !PK.done[hit.key].mine && PK.done[hit.key].by && PK.done[hit.key].by !== userName()) { PK_LAST = { ok: false, text: hit.parts[0].code + ' — ' + PK.done[hit.key].by + ' เบิกไปแล้ว' }; beep(false); }
  else { if (!PK.done[hit.key]) toggleDone(hit.key); PK_LAST = { ok: true, a: hit }; beep(true); }
  if ($('camStatus')) $('camStatus').innerHTML = pickCamStatus();
  return hit ? 'ok' : 'err';
}
function pickCamStatus() {
  var plan = pickPlan(PK.model, Math.max(1, +PK.qty || 1)); if (!plan) return '';
  var items = plan.pick.concat(plan.wait), dn = items.filter(function (a) { return PK.done[a.key]; }).length, L = PK_LAST, msg = '';
  if (L && L.ok) { var p = (L.a.locs && L.a.locs[0]) || L.a.parts[0]; msg = '<div class="ck-res ok"><div class="h">✅ ' + esc(p.code) + ' × ' + esc(fmtQ(L.a.need)) + ' ' + esc(L.a.unit) + '</div>' + esc(p.name) + '</div>'; }
  else if (L) msg = '<div class="ck-res err"><div class="h">❌ ไม่อยู่ในรายการเบิกรุ่นนี้</div>' + esc(L.text) + '</div>';
  var next = items.filter(function (a) { return !PK.done[a.key]; })[0];
  return msg + '<div class="center small muted">หยิบแล้ว ' + dn + '/' + items.length +
    (next ? ' · ถัดไป: <b>' + esc(next.locs && next.locs[0] ? next.locs[0].loc : 'รอจัดพื้นที่') + '</b> × ' + esc(fmtQ(next.need)) : ' · 🎉 ครบแล้ว') + '</div>';
}

// ======================= 🚚 เติมพาร์ท (Warehouse) =======================
// รักษายอดให้ตรง Kingdee ก่อน Kingdee ตัดจริง (Kingdee ตัดหลังประกอบเป็น FG และ Warehouse รับเข้า → ช้า)
//   คงเหลือ (ตามระบบ) = ยอดนับล่าสุด − ใช้จริง + เติม/ปรับ
//     ใช้จริง = BOM × จำนวนที่ผลิตได้หลังเวลานับ (สแกนบาร์โค้ด OK จากชีท barcode record แท็บ Log — ระบบ Job-order-tracking)
//   จอง (ลบหลอก) = Job ที่เริ่มแล้ว (สแกนตัวแรกแล้ว หรือมีการเบิกแล้ว) และยังไม่ปิด: BOM × (Plan − ผลิตแล้ว) → ให้ Warehouse เตรียมของ
//   คาดการณ์ = คงเหลือ − จอง · รอเริ่ม = Job ที่ยังไม่เริ่ม (แสดงเป็นข้อมูล)
//   ต้องเติม: คงเหลือ ≤ Min · ไม่พอ: คาดการณ์ < Min (หรือ < 0 ถ้ายังไม่ตั้ง Min)
var BC_LOG_URL = 'https://docs.google.com/spreadsheets/d/1OX5aKM-TuJPJIT_7v3Lq5WcvixxUo3ppt0c17Wqz8iE/export?format=csv&gid=0';
var BC = { jobs: null, at: 0, err: '', loading: null };   // jobs: { 'JOB|MODEL': { job, model, ts: [เวลาสแกน OK เรียงน้อย→มาก] } }
var RF = jget('h9pl_refill') || { data: null };
var RF_SEEN = { code: '', list: [] };   // ป้ายกล่องที่สแกนแล้วในหน้าต่างเติม (เตือน QR ซ้ำ)
RF.loading = false; RF.err = '';
// วันที่ใน Log: "D/M/พ.ศ. H:M:S" (เวลาไทย)
function bcTime(v) {
  var m = String(v || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?/); if (!m) return 0;
  var y = +m[3]; if (y > 2400) y -= 543;
  return Date.UTC(y, +m[2] - 1, +m[1], +m[4], +m[5], +(m[6] || 0)) - 7 * 3600000;   // เวลาไทย (UTC+7) ไม่ขึ้นกับเขตเวลาของเครื่อง
}
function loadBarcodeLog() {
  if (BC.loading) return BC.loading;
  // หลายหน้าเรียกพร้อมกัน (ใช้ Part / เติม / บอร์ด) → ดึงซ้ำไม่เกินทุก 60 วินาที
  if (BC.jobs && BC.at && Date.now() - BC.at < 60000) return Promise.resolve();
  BC.loading = fetch(BC_LOG_URL + '&_t=' + Date.now()).then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); }).then(function (t) {
    if (/^\s*</.test(t)) throw new Error('ชีท barcode record ไม่ได้เปิดให้อ่าน');
    // ไฟล์สแกนสะสมโตขึ้นเรื่อย ๆ: ถ้าเนื้อหาเหมือนรอบก่อน ไม่ต้อง parse ใหม่ (งานหนักสุดของจอ TV)
    var sig = t.length + '|' + t.slice(-300);
    if (BC.jobs && BC.sig === sig) { BC.at = Date.now(); BC.err = ''; BC.loading = null; return; }
    BC.sig = sig;
    var rows = parseCsv(t); t = null; var h = (rows[0] || []).map(function (x) { return String(x).trim().toLowerCase(); });
    var ci = function (n) { return h.indexOf(n); }, cT = ci('date/time'), cJ = ci('job order'), cM = ci('model'), cS = ci('status'), cL = ci('line');
    if (cT < 0) cT = 0; if (cJ < 0) cJ = 1; if (cM < 0) cM = 2; if (cS < 0) cS = 4;
    var J = {};
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i]; if (String(r[cS] || '').trim().toUpperCase() !== 'OK') continue;
      var job = String(r[cJ] || '').trim(), model = String(r[cM] || '').trim(), ts = bcTime(r[cT]);
      if (!model || !ts) continue;
      var k = job + '|' + model, g = J[k] = J[k] || { job: job, model: model, line: '', ts: [] }; g.ts.push(ts);
      if (!g.line && cL >= 0) g.line = String(r[cL] || '').trim();
    }
    Object.keys(J).forEach(function (k) { J[k].ts.sort(function (a, b) { return a - b; }); });
    BC.jobs = J; BC.at = Date.now(); BC.err = ''; BC.loading = null;
  }, function (e) { BC.err = 'ดึงยอดผลิต (บาร์โค้ด) ไม่ได้: ' + (e.message || e); BC.loading = null; });
  return BC.loading;
}
// จำนวนที่สแกนได้ตั้งแต่เวลา t (ts เรียงแล้ว → binary search)
function bcCountSince(ts, t) { var lo = 0, hi = ts.length; while (lo < hi) { var m = (lo + hi) >> 1; if (ts[m] < t) lo = m + 1; else hi = m; } return ts.length - lo; }
function loadRefill(force) {
  if (!apiUrl()) { RF.err = 'ยังไม่ได้ต่อ Google Sheet'; renderRefillIfActive(); return Promise.resolve(); }
  if (RF.loading) return RF.loading;
  if (!force && RF.data && Date.now() - (RF.at || 0) < 60000) return Promise.resolve();
  renderRefillIfActive();
  var side = Promise.all([loadJobs(true).catch(function () {}), loadAppJobs().catch(function () {}), loadWh().catch(function () {}), loadBarcodeLog(), kdFresh(), loadTagCount(force), loadOhRefill(!!force)]);
  var t0 = Date.now();
  RF.loading = Promise.all([api('getRefillData'), side]).then(function (res) {
    RF.data = res[0]; RF.at = Date.now(); RF.err = ''; RF.loading = false;
    if (RF.data && kdLineSync.moves && kdLineSync.at > t0) RF.data.moves = kdLineSync.moves;
    if (RF.data && PACK_SET.packs && PACK_SET.at > t0) RF.data.packs = PACK_SET.packs;   // Packing ที่เพิ่งแก้ระหว่างโหลด ใหม่กว่า   // ยอดโอนเข้าที่เพิ่งส่งระหว่างโหลด ใหม่กว่า
    if (RF.data && RF.data.stock) { setLocStock(RF.data.stock); loadWsBase(RF.data.stock); }
    saveRefillCache();
    renderRefillIfActive();
  }, function (e) {
    RF.loading = false; RF.err = e.network ? 'ออฟไลน์ — แสดงข้อมูลล่าสุดในเครื่อง' : (e.message || String(e)); renderRefillIfActive();
  });
  return RF.loading;
}
setInterval(function () { if ((S.tab === 'refill' || S.tab === 'board') && !document.hidden) loadRefill(true); }, 120000);   // อัปเดตทุก 2 นาทีระหว่างเปิดหน้า
function renderRefillIfActive() {
  if (S.tab === 'map') { if ($('modal').classList.contains('hidden')) { var y = window.scrollY; renderMap(); window.scrollTo(0, y); } return; }
  if (S.tab === 'board') { if ($('modal').classList.contains('hidden')) renderBoard(); return; }
  if (S.tab === 'refill' && $('modal').classList.contains('hidden') && !(document.activeElement && document.activeElement.id === 'rfQ')) renderRefill();
}
function rfTime(s) { var d = Date.parse(String(s || '').replace(' ', 'T') + (/[Z+]/.test(String(s)) ? '' : '+07:00')); return isNaN(d) ? 0 : d; }
// รหัส Part ที่ใช้บนชั้นวาง H9 ของรายการ BOM (ตรงกับ part_code ที่บันทึกตอนเบิก)
function bomItemCode(a) { var p = (a.locs && a.locs[0]) || a.parts[0]; return p ? p.code : ''; }
// BOM ต่อ 1 ตัวของรุ่น → { code: จำนวนต่อตัว } (cache ต่อรุ่น)
var BOM_PER = {};
function bomPer(model) {
  var m = bomModelFor(model); if (!m) return null;
  if (BOM_PER[m] && BOM_PER[m].at === (WHB && WHB.at)) return BOM_PER[m].per;
  var plan = pickPlan(m, 1), per = {};
  if (plan) plan.pick.concat(plan.wait).forEach(function (a) { var c = bomItemCode(a); if (c) per[c] = (per[c] || 0) + a.per; });
  BOM_PER[m] = { at: WHB && WHB.at, per: per };
  return per;
}
function r3(n) { return Math.round(n * 1000) / 1000; }
function refillRows() {
  var D = RF.data; if (!D) return [];
  var P = {};   // code → แถว
  function row(code) {
    if (!P[code]) { var p = (byCode[code] || [])[0] || null; P[code] = { code: code, p: p, locs: [], base: 0, t0: 0, used: 0, picked: 0, refill: 0, appRefill: 0, kdin: 0, adj: 0, resv: 0, wait: 0, jobs: [], unit: '' }; }
    return P[code];
  }
  Object.keys(D.stock || {}).forEach(function (l) {
    var s = D.stock[l]; if (!s || !s.code) return;
    var r = row(s.code); r.locs.push(l); r.base += Number(s.qty) || 0; r.unit = r.unit || s.unit;
    r.t0 = Math.max(r.t0, rfTime(s.cat || s.at));
  });
  // + ยอดคลัง H9 Assembly-Workshop ใน Kingdee ณ วันที่นับ (ของที่อยู่ในไลน์แต่ไม่ได้อยู่ในช่อง)
  Object.keys(P).forEach(function (c) {
    var r = P[c], w = r.t0 && WSB[wsbDay(r.t0)];
    r.ws = w && w.ws[c] ? w.ws[c] : 0; r.wsSnap = w ? w.snap : ''; r.wsSrc = 'kd';
    var tg = tagCountOf(c, r.t0); if (tg) { r.ws = tg.qty; r.wsSrc = 'tag'; r.wsPiles = tg.piles; r.wsKd = w && w.ws[c] ? w.ws[c] : 0; }
    r.cnt = r.base; r.base = r3(r.base + r.ws);
  });
  (D.picks || []).forEach(function (k) { var r = P[k.code]; if (r && rfTime(k.at) >= r.t0) r.picked += k.qty; });
  (D.moves || []).forEach(function (m) { var r = P[m.code]; if (!r || rfTime(m.at) < r.t0) return; if (m.type === 'adjust') r.adj += m.qty; else if (m.type === 'kdin') r.kdin += m.qty; else r.appRefill += m.qty; });
  // เติมจริง = ค่าที่มากกว่า ระหว่าง ที่ WH บันทึกในแอป กับ ยอดที่ Kingdee โอนเข้า 线边库 (ของชุดเดียวกัน ไม่บวกซ้ำ)
  // + รายการเติมสต็อค H9 (CK032) ใน Material Planner (บันทึกแล้วเห็นทันที ไม่ต้องรอ Kingdee) · ไม่นับที่โอนไม่สำเร็จ
  (OHR.rows || []).forEach(function (o) { var r = P[String(o[1]).trim().toUpperCase()] || P[o[1]]; if (!r || o[4] === 'failed' || rfTime(o[0]) < r.t0) return; r.ohin = (r.ohin || 0) + (Number(o[2]) || 0); });
  Object.keys(P).forEach(function (c) { var r = P[c]; r.kdin = r3(r.kdin); r.appRefill = r3(r.appRefill); r.ohin = r3(r.ohin || 0); r.refill = Math.max(r.appRefill, r.kdin, r.ohin); });
  // ใช้จริง: BOM × จำนวนที่ผลิตได้หลังเวลานับของ Part นั้น · ผลิตแล้วทั้งหมดต่อ Job (ใช้คิดยอดจอง)
  var made = {}, firstScan = {};
  if (BC.jobs && WHB) Object.keys(BC.jobs).forEach(function (k) {
    var g = BC.jobs[k], per = bomPer(g.model);
    made[g.job] = (made[g.job] || 0) + g.ts.length;
    if (g.ts.length && (!firstScan[g.job] || g.ts[0] < firstScan[g.job])) firstScan[g.job] = g.ts[0];
    if (!per) return;
    Object.keys(per).forEach(function (c) {
      var r = P[c]; if (!r) return;
      var n = bcCountSince(g.ts, r.t0); if (!n) return;
      r.used += per[c] * n;
    });
  });
  // จอง (Job เริ่มแล้ว) / รอเริ่ม (Job ยังไม่เริ่ม)
  if (WHB) {
    var pickedJob = {};
    (D.picks || []).forEach(function (k) { if (/^JOB:/.test(k.id)) pickedJob[k.id.slice(4)] = 1; });
    allJobs().forEach(function (j) {
      if (j.closed) return;
      var done = Math.max(+j.act || 0, made[j.no] || 0), left = (+j.plan || 0) - done; if (left <= 0) return;
      var per = bomPer(j.model); if (!per) return;
      var started = !!(firstScan[j.no] || pickedJob[j.no]);
      Object.keys(per).forEach(function (c) {
        var r = P[c]; if (!r) return;
        var need = per[c] * left;
        if (started) r.resv += need; else r.wait += need;
        r.jobs.push({ no: j.no, model: j.model, plan: +j.plan || 0, done: done, left: left, per: per[c], need: r3(need), started: started, first: firstScan[j.no] || 0, picked: !!pickedJob[j.no], line: j.line || '' });
      });
    });
  }
  var MM = D.minmax || {};
  return Object.keys(P).map(function (c) {
    var r = P[c], mm = MM[c] || {};
    r.used = r3(r.used); r.resv = r3(r.resv); r.wait = r3(r.wait);
    r.onhand = r3(r.base - r.used + r.refill + r.adj);
    r.proj = r3(r.onhand - r.resv);
    r.min = mm.min != null ? mm.min : null; r.max = mm.max != null ? mm.max : null;
    // เติมตามยอดที่ใช้ไป (ไม่เทียบสต๊อก/Min-Max แล้ว): ค้างเติม = ใช้จริง(ผลิต) − เติมแล้ว นับตั้งแต่เวลานับของ Part นั้น
    r.gap = r3(r.used - r.refill);
    var pk = (D.packs || {})[c]; r.pack = pk && pk.per > 0 ? pk.per : 0; r.packSrc = r.pack ? pk : null;
    r.packWait = 0; r.packs = 0;
    if (r.gap <= 0) { r.need = 0; r.st = 'ok'; }
    else if (r.pack) {
      // มี Packing std: ใช้ไปครบกี่แพ็คก็เติมเท่านั้นแพ็ค · ยังไม่ครบ 1 แพ็ค = รอ
      r.packs = Math.floor(r.gap / r.pack + 1e-9);
      if (r.packs) { r.need = r.gap; r.st = 'low'; } else { r.packWait = r.gap; r.need = 0; r.st = 'ok'; }
    } else { r.need = Math.ceil(r.gap - 1e-9); r.st = 'low'; }   // ไม่มี Packing: เติมตามยอดที่ใช้ไปก่อน
    r.fill = r.packs ? r3(r.packs * r.pack) : r.need;
    r.unit = r.unit || (r.p ? partUnit(r.p) : '');
    r.kd = KD.snap ? r.locs.reduce(function (t, l) { var q = kdLocQty(l, c); return t + (q === '' ? 0 : q); }, 0) : null;
    return r;
  }).sort(function (a, b) { return (a.p && b.p ? locOrder(a.p, b.p) : a.p ? -1 : b.p ? 1 : 0) || (a.code < b.code ? -1 : 1); });
}
// "= 3 แพ็ค × 50" ใต้ยอดเติม (มี Packing จากการนับสต๊อก)
// ยอดจอง / รอเริ่ม แยกตาม Job: BOM ต่อตัว × (แผน − ผลิตแล้ว)
function rfJobsHtml(r) {
  if (!r.jobs.length) return '<div class="small muted">ไม่มี Job ที่ยังผลิตไม่ครบซึ่งใช้ Part นี้ → จอง 0</div>';
  function tbl(list, title, tot) {
    if (!list.length) return '';
    return '<div class="rf-jt-h">' + title + ' <b>' + esc(fmtQ(tot)) + '</b> ' + esc(r.unit) + '</div><table class="us-t rf-jt"><tr><th>Job / Model</th><th class="n">ต่อตัว</th><th class="n">ผลิต/แผน</th><th class="n">เหลือ</th><th class="n">ยอด</th></tr>' +
      list.map(function (j) {
        return '<tr><td><b>' + esc(j.no) + '</b><div class="small muted">' + esc(j.model) + (j.started ? ' · ' + (j.first ? 'สแกนตัวแรก ' + esc(fmtTime(j.first)) : 'เบิกแล้ว') : '') + '</div></td>' +
          '<td class="n">' + esc(fmtQ(j.per)) + '</td><td class="n">' + j.done + '/' + j.plan + '</td><td class="n">' + j.left + '</td><td class="n"><b>' + esc(fmtQ(j.need)) + '</b></td></tr>'; }).join('') + '</table>';
  }
  var st = r.jobs.filter(function (j) { return j.started; }), wt = r.jobs.filter(function (j) { return !j.started; });
  return '<div class="rf-jobs">' + tbl(st, '▶️ จอง (Job เริ่มแล้ว)', r.resv) + tbl(wt, '⏸ รอเริ่ม (ยังไม่นับในจอง)', r.wait) +
    '<div class="small muted">ยอด = ต่อตัว (BOM) × เหลือ (แผน − ผลิตแล้ว) · "เริ่มแล้ว" = มีสแกนบาร์โค้ดหรือเบิกพาร์ทของ Job แล้ว · Job ที่ปิดแล้ว/ผลิตครบไม่นับ</div></div>';
}
// รหัสสเปก (Spec) ของ Part: จากผัง หรือจาก Kingdee
function partSpec(code, p) { var n = KD_NAMES && KD_NAMES[code]; return (p && p.spec) || (n && n[1]) || ''; }
function specTag(code, p) { var sp = partSpec(code, p); return sp ? ' <span class="spec-tag">' + esc(sp) + '</span>' : ''; }
function rfBaseTxt(r) {
  if (r.wsSrc === 'tag') return 'นับ ' + fmtQ(r.cnt) + ' + กอง Workshop (นับ ' + Object.keys(r.wsPiles || {}).length + ' กอง) ' + fmtQ(r.ws) + ' = ' + fmtQ(r.base);
  return 'นับ ' + fmtQ(r.cnt) + (r.ws ? ' + Workshop ' + fmtQ(r.ws) + ' = ' + fmtQ(r.base) : '');
}
function rfRefillTxt(r) { return fmtQ(r.refill) + (r.kdin || r.ohin ? ' (แอป ' + fmtQ(r.appRefill) + (r.ohin ? ' · Material Planner ' + fmtQ(r.ohin) : '') + ' · Kingdee โอนเข้า ' + fmtQ(r.kdin) + ' → ใช้ค่ามากที่สุด)' : ''); }
function rfPackTxt(r) { return r.packs ? r.packs + ' แพ็ค × ' + fmtQ(r.pack) : ''; }
function refillRowHtml(r) {
  var name = r.p ? r.p.name : extraName(r.code), stl = { low: '🔴 ต้องเติม', plan: '🟠 ไม่พอตามแผน', ok: '🟢 พอ' }[r.st];
  var kdLag = r.kd != null ? r3(r.kd - r.onhand) : null;
  return '<div class="rf-row ' + r.st + '" data-rf="' + esc(r.code) + '">' +
    '<div class="rf-top">' + r.locs.map(function (l) { return '<span class="pk-loc">' + esc(shortLoc(l)) + mixBadge(l) + '</span>'; }).join('') +
      '<span class="rf-st">' + stl + (r.packWait ? ' <small class="muted">· รอครบแพ็ค (ใช้ไป ' + esc(fmtQ(r.packWait)) + '/' + esc(fmtQ(r.pack)) + ')</small>' : '') + '</span>' + (r.fill ? '<span class="rf-fill">เติม ' + esc(fmtQ(r.fill)) + ' <small>' + esc(r.unit) + (r.packs ? ' (' + esc(rfPackTxt(r)) + ')' : '') + '</small></span>' : '') + '</div>' +
    '<div class="rf-mid">' + (r.p ? imgTag(partImgId(r.p), 120, 'pk-img') : '') + '<div><b>' + esc(r.code) + '</b>' + specTag(r.code, r.p) + ' · ' + esc(name) +
      '<div class="rf-nums"><span>ใช้ไป <b>' + esc(fmtQ(r.used)) + '</b></span>' +
        '<span>เติมแล้ว <b>' + esc(fmtQ(r.refill)) + '</b></span>' +
        '<span>ค้างเติม <b class="' + (r.gap > 0 ? 'neg' : '') + '">' + esc(fmtQ(Math.max(0, r.gap))) + '</b></span>' +
        '<span>คงเหลือ <b>' + esc(fmtQ(r.onhand)) + '</b></span>' +
        (r.pack ? '<span>Packing <b>' + esc(fmtQ(r.pack)) + '</b></span>' : '') + '</div>' +
      '<div class="small muted">' + esc(rfBaseTxt(r)) + ' − ใช้จริง(ผลิต) ' + esc(fmtQ(r.used)) + ' + เติม ' + esc(rfRefillTxt(r)) + (r.adj ? ' ' + (r.adj > 0 ? '+' : '−') + ' ปรับ ' + esc(fmtQ(Math.abs(r.adj))) : '') + ' ' + esc(r.unit) +
        (r.picked ? ' · เบิกไปไลน์ ' + esc(fmtQ(r.picked)) : '') + '</div>' +
      (kdLag != null ? '<div class="small ' + (kdLag ? 'rf-kd' : 'muted') + '">Kingdee ช่องนี้ ' + esc(kdFmt(r.kd)) + (kdLag > 0 ? ' · Kingdee ยังไม่ตัด ' + esc(fmtQ(kdLag)) : kdLag < 0 ? ' · Kingdee น้อยกว่าระบบ ' + esc(fmtQ(-kdLag)) : ' · ตรงกัน ✓') + '</div>' : '') +
    '</div></div></div>';
}
function renderRefill() {
  if (!RF.data && !RF.loading && !RF.err) setTimeout(function () { loadRefill(true); }, 0);
  var rows = refillRows(), f = RF.f || 'need', q = String(RF.q || '').trim().toUpperCase();
  var cnt = { low: 0, plan: 0, ok: 0 }; rows.forEach(function (r) { cnt[r.st]++; if (r.packWait) cnt.plan++; });   // plan = รอครบแพ็ค
  var list = rows.filter(function (r) {
    if (f === 'need' && r.st === 'ok' && !r.packWait) return false;
    if (f === 'nomin' && r.min != null) return false;
    return !q || (r.code + ' ' + (r.p ? r.p.name : '') + ' ' + partSpec(r.code, r.p) + ' ' + r.locs.join(' ')).toUpperCase().indexOf(q) >= 0;
  });
  var nomin = rows.filter(function (r) { return r.min == null; }).length;
  $('main').innerHTML = '<div class="set-head"><b>🚚 เติมพาร์ท (Warehouse)</b><button class="btn sm" id="rfRe">🔄</button></div>' +
    '<div class="small muted">คงเหลือ = ยอดนับล่าสุด − ใช้จริง (BOM × ที่ผลิตได้หลังนับ จากสแกนบาร์โค้ด) + เติม · จอง = Job ที่เริ่มแล้ว: BOM × (Plan − ผลิตแล้ว) · คาดการณ์ = คงเหลือ − จอง' +
      (RF.data ? ' · อัปเดต ' + esc(fmtTime(RF.at)) : '') + (BC.at ? ' · ยอดผลิต ' + esc(fmtTime(BC.at)) : '') + (RF.loading ? ' · ⏳ กำลังโหลด…' : '') + '</div>' +
    (RF.err ? '<div class="msg warn small">' + esc(RF.err) + '</div>' : '') + (wsbErr ? '<div class="msg warn small">' + esc(wsbErr) + '</div>' : '') + (tagcErr ? '<div class="msg warn small">' + esc(tagcErr) + '</div>' : '') + (BC.err ? '<div class="msg warn small">' + esc(BC.err) + '</div>' : '') +
    (!RF.data ? '<div class="msg idle">' + (RF.loading ? '⏳ กำลังโหลด…' : 'ยังไม่มีข้อมูล') + '</div>' :
      !rows.length ? '<div class="msg idle">ยังไม่มียอดนับสต๊อกที่โอนเข้าผัง — นับสต๊อกแล้วให้แอดมินกดโอนเข้าผังก่อน</div>' :
      '<div class="filters">' + [['need', '🚨 ต้องเติม / รอครบแพ็ค ' + (cnt.low + cnt.plan)], ['all', 'ทั้งหมด ' + rows.length], ['nomin', '⚙ ยังไม่ตั้ง Min ' + nomin]].map(function (c) {
        return '<button class="fchip' + (f === c[0] ? ' active' : '') + '" data-rff="' + c[0] + '">' + c[1] + '</button>'; }).join('') + '</div>' +
      '<div class="small">🔴 ต้องเติม ' + cnt.low + ' · 📦 รอครบแพ็ค ' + cnt.plan + ' · 🟢 พอ ' + cnt.ok + '</div>' +
      '<input id="rfQ" class="ed-note" type="text" placeholder="ค้นรหัส / ชื่อ / ช่อง" value="' + esc(RF.q || '') + '">' +
      (list.length ? list.map(refillRowHtml).join('') : '<div class="msg ok">' + (f === 'need' ? '🎉 ไม่มีรายการที่ต้องเติม' : 'ไม่พบรายการ') + '</div>'));
  if ($('rfRe')) $('rfRe').onclick = function () { loadRefill(true); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-rff]'), function (b) { b.onclick = function () { RF.f = b.getAttribute('data-rff'); renderRefill(); }; });
  if ($('rfQ')) $('rfQ').oninput = function () {
    RF.q = this.value; var pos = this.selectionStart; renderRefill(); var i = $('rfQ'); i.focus(); try { i.setSelectionRange(pos, pos); } catch (e) { /* */ }
  };
  Array.prototype.forEach.call(document.querySelectorAll('[data-rf]'), function (b) {
    b.onclick = function () { var c = b.getAttribute('data-rf'); openRefillItem(rows.filter(function (r) { return r.code === c; })[0]); };
  });
}
// ======================= 🚨 Dashboard เติมพาร์ท (จอสำหรับ Warehouse · แจ้งเตือนเมื่อมี Part ต้องเติมใหม่) =======================
// ลิงก์ตรง: ...index.html#board (ตั้งเป็นหน้าแรกของแท็บเล็ต/ทีวีที่ Warehouse ได้) · อัปเดตเองทุก 2 นาที
var BD = { f: store('h9pl_bd_f') || 'need', sort: store('h9pl_bd_sort') || 'urgent', line: store('h9pl_bd_line') || 'all',
  sound: store('h9pl_bd_sound') !== '0', seen: jget('h9pl_bd_seen') || null, fresh: {} };
function bdAlarm(n) {
  if (BD.sound) { beep(false); setTimeout(function () { beep(false); }, 600); setTimeout(function () { beep(false); }, 1200); }
  if (!BD.tv) toast('🚨 มี Part ต้องเติมเพิ่ม ' + n + ' รายการ', 5000);
  try {
    if (window.Notification && Notification.permission === 'granted') {
      var t = '🚨 ต้องเติมพาร์ท ' + n + ' รายการใหม่', body = Object.keys(BD.fresh).slice(0, 5).join(', ');
      if (navigator.serviceWorker && navigator.serviceWorker.ready) navigator.serviceWorker.ready.then(function (reg) { reg.showNotification(t, { body: body, tag: 'h9-refill', renotify: true }); }, function () { new Notification(t, { body: body }); });
      else new Notification(t, { body: body });
    }
  } catch (e) { /* ไม่รองรับ */ }
}
// เทียบกับรอบก่อน: Part ที่เพิ่งเข้าสถานะต้องเติม/ไม่พอ → แจ้งเตือน (ครั้งแรกที่เปิดจอ = จำไว้เฉยๆ ไม่ดัง)
function bdCheckNew(rows) {
  if (!RF.data || RF.loading) return;
  var now = {}; rows.forEach(function (r) { if (r.st !== 'ok') now[r.code] = r.st; });
  if (BD.seen) {
    var add = Object.keys(now).filter(function (c) { return !BD.seen[c] || (BD.seen[c] === 'plan' && now[c] === 'low'); });
    add.forEach(function (c) { BD.fresh[c] = Date.now(); });
    if (add.length && BD.lastAlarmKey !== add.join(',')) { BD.lastAlarmKey = add.join(','); bdAlarm(add.length); }
  }
  BD.seen = now; jset('h9pl_bd_seen', now);
}
function bdCardHtml(r) {
  var name = r.p ? r.p.name : extraName(r.code), cap = r.max != null ? r.max : r.min != null ? r.min * 2 : 0;
  var pct = cap ? Math.max(0, Math.min(100, Math.round(r.onhand / cap * 100))) : null;
  return '<div class="bd-card ' + r.st + (BD.fresh[r.code] ? ' fresh' : '') + '" data-bd="' + esc(r.code) + '">' +
    '<div class="bd-ct">' + (r.locs.length ? r.locs.map(function (l) { return '<span class="bd-loc">' + esc(shortLoc(l)) + mixBadge(l) + '</span>'; }).join('') : '<span class="bd-loc">–</span>') +
      (BD.fresh[r.code] ? '<span class="bd-new">🆕 ใหม่</span>' : '') + '<button class="bd-set" data-bdset="' + esc(r.code) + '" title="บันทึกเติม/ปรับยอด · Min/Max · Packing">⚙</button>' +
      (r.fill ? '<span class="bd-fill">เติม <b>' + esc(fmtQ(r.fill)) + '</b><small>' + esc(r.unit) + '</small>' + (r.packs ? '<em class="bd-pk">📦 ' + esc(rfPackTxt(r)) + '</em>' : '') + '</span>' : '<span class="bd-ok">พอ' + (r.packWait ? ' <small>· รอครบแพ็ค ' + esc(fmtQ(r.packWait)) + '/' + esc(fmtQ(r.pack)) + '</small>' : '') + '</span>') + '</div>' +
    '<div class="bd-cm">' + (r.p ? imgTag(partImgId(r.p), 120, 'bd-img') : '') + '<div><b>' + esc(r.code) + '</b>' + specTag(r.code, r.p) + '<div class="small">' + esc(name) + '</div>' +
      (r.p && r.p.line ? '<div class="small muted">Line ' + esc(r.p.line) + '</div>' : '') + '</div></div>' +
    (pct != null ? '<div class="bd-bar"><i style="width:' + pct + '%"></i></div>' : '') +
    '<div class="bd-nums"><span>ใช้ไป<b>' + esc(fmtQ(r.used)) + '</b></span><span>เติมแล้ว<b>' + esc(fmtQ(r.refill)) + '</b></span>' +
      '<span>ค้างเติม<b class="' + (r.gap > 0 ? 'neg' : '') + '">' + esc(fmtQ(Math.max(0, r.gap))) + '</b></span><span>Packing<b>' + (r.pack ? esc(fmtQ(r.pack)) : '–') + '</b></span></div>' +
  '</div>';
}
// งานที่กำลังผลิต (สแกนภายใน 60 นาทีล่าสุด) — Part เหล่านี้กำลังถูกใช้
function bdRunningHtml() {
  if (!BC.jobs) return '';
  var since = Date.now() - 3600000, byJob = {};
  Object.keys(BC.jobs).forEach(function (k) {
    var g = BC.jobs[k], last = g.ts[g.ts.length - 1]; if (!last || last < since) return;
    var x = byJob[g.job] = byJob[g.job] || { job: g.job, model: g.model, made: 0, hr: 0, last: 0 };
    x.made += g.ts.length; x.hr += bcCountSince(g.ts, since); x.last = Math.max(x.last, last);
  });
  var list = Object.keys(byJob).map(function (k) { return byJob[k]; }).sort(function (a, b) { return b.last - a.last; });
  if (!list.length) return '<div class="bd-run small muted">ไม่มีงานที่สแกนใน 60 นาทีล่าสุด</div>';
  var plan = {}; allJobs().forEach(function (j) { plan[j.no] = j.plan; });
  return '<div class="bd-run"><b>▶️ กำลังผลิต</b>' + list.map(function (x) {
    return '<span class="bd-job">' + esc(x.job || '-') + ' · ' + esc(x.model) + ' · <b>' + x.made + (plan[x.job] ? '/' + plan[x.job] : '') + '</b> · ' + x.hr + ' ตัว/ชม. · ล่าสุด ' + esc(fmtTime(x.last).slice(-5)) + '</span>';
  }).join('') + '</div>';
}
function renderBoard() {
  if (!RF.data && !RF.loading && !RF.err) setTimeout(function () { loadRefill(true); }, 0);
  var all = refillRows();
  bdCheckNew(all);
  if (BD.tv) { renderBoardTv(all); return; }
  var lines = []; all.forEach(function (r) { var l = r.p && r.p.line; if (l && lines.indexOf(l) < 0) lines.push(l); }); lines.sort();
  var rows = all.filter(function (r) { return BD.line === 'all' || (r.p && String(r.p.line) === String(BD.line)); });
  var cnt = { low: 0, plan: 0, ok: 0 }; rows.forEach(function (r) { cnt[r.st]++; if (r.packWait) cnt.plan++; });   // plan = รอครบแพ็ค
  var list = rows.filter(function (r) { return BD.f === 'all' ? true : BD.f === 'low' ? r.st === 'low' : r.st !== 'ok' || r.packWait > 0; });
  if (BD.sort === 'urgent') list.sort(function (a, b) {
    var sa = a.st === 'low' ? 0 : a.st === 'plan' ? 1 : 2, sb = b.st === 'low' ? 0 : b.st === 'plan' ? 1 : 2;
    var pa = a.pack ? (a.gap || 0) / a.pack : 0, pb = b.pack ? (b.gap || 0) / b.pack : 0;   // ใช้ไปกี่แพ็คแล้ว → มากสุดก่อน
    return sa - sb || pb - pa || (b.gap || 0) - (a.gap || 0);
  });
  var fillTot = 0; rows.forEach(function (r) { if (r.fill) fillTot++; });
  var kdLag = 0; rows.forEach(function (r) { if (r.kd != null && r.kd - r.onhand > 0) kdLag++; });
  var notif = window.Notification ? Notification.permission : 'unsupported';
  $('main').innerHTML = '<div class="bd">' +
    '<div class="bd-head"><b>🚨 Dashboard เติมพาร์ท</b><span class="small muted">' + (RF.data ? 'อัปเดต ' + esc(fmtTime(RF.at)) : '') + (BC.at ? ' · ยอดผลิต ' + esc(fmtTime(BC.at)) : '') + (RF.loading ? ' · ⏳' : '') + '</span>' +
      '<span class="bd-tools"><button class="btn sm" id="bdSound">' + (BD.sound ? '🔊' : '🔇') + '</button>' +
      (notif === 'default' ? '<button class="btn sm" id="bdNotif">🔔 เปิดแจ้งเตือน</button>' : notif === 'denied' ? '<span class="small muted">🔕 แจ้งเตือนถูกปิดในเบราว์เซอร์</span>' : '') +
      '<button class="btn sm" id="bdTvBtn">📺 โหมดทีวี</button><button class="btn sm" id="bdFull">⛶</button><button class="btn sm" id="bdRe">🔄</button></span></div>' +
    (RF.err ? '<div class="msg warn small">' + esc(RF.err) + '</div>' : '') + (wsbErr ? '<div class="msg warn small">' + esc(wsbErr) + '</div>' : '') + (tagcErr ? '<div class="msg warn small">' + esc(tagcErr) + '</div>' : '') + (BC.err ? '<div class="msg warn small">' + esc(BC.err) + '</div>' : '') +
    '<div class="bd-kpi">' +
      '<button class="bd-k low' + (BD.f === 'low' ? ' on' : '') + '" data-bdf="low"><b>' + cnt.low + '</b>🔴 ต้องเติมตอนนี้</button>' +
      '<button class="bd-k plan' + (BD.f === 'need' ? ' on' : '') + '" data-bdf="need"><b>' + (cnt.low + cnt.plan) + '</b>🟠 ต้องเติม + รอครบแพ็ค</button>' +
      '<button class="bd-k ok' + (BD.f === 'all' ? ' on' : '') + '" data-bdf="all"><b>' + rows.length + '</b>📦 ทั้งหมด (🟢 พอ ' + cnt.ok + ')</button>' +
      '<div class="bd-k kd"><b>' + kdLag + '</b>Part ที่ Kingdee ยังไม่ตัด</div></div>' +
    bdRunningHtml() +
    '<div class="filters">' + ['all'].concat(lines).map(function (l) { return '<button class="fchip' + (String(BD.line) === String(l) ? ' active' : '') + '" data-bdl="' + esc(l) + '">' + (l === 'all' ? 'ทุก Line' : 'Line ' + esc(l)) + '</button>'; }).join('') +
      '<button class="fchip" id="bdSort">↕ ' + (BD.sort === 'urgent' ? 'เรียง: ด่วนสุดก่อน' : 'เรียง: ตามทางเดิน') + '</button>' +
      (Object.keys(BD.fresh).length ? '<button class="fchip" id="bdAck">✔ รับทราบ 🆕 ' + Object.keys(BD.fresh).length + '</button>' : '') + '</div>' +
    (!RF.data ? '<div class="msg idle">' + (RF.loading ? '⏳ กำลังโหลด…' : 'ยังไม่มีข้อมูล') + '</div>' :
      list.length ? '<div class="bd-grid">' + list.map(bdCardHtml).join('') + '</div>' : '<div class="msg ok bd-allok">🎉 ไม่มี Part ที่ต้องเติม</div>') +
    '<div class="small muted center">แตะการ์ด = เติมสต็อค H9 (CK032) (บันทึกลง Material Planner) · ปุ่ม ⚙ = บันทึกเติม/ปรับยอด · Min/Max · Packing · อัปเดตเองทุก 2 นาที · ลิงก์จอนี้: ' + esc(APP_URL) + '#board · โหมดทีวี: ' + esc(APP_URL) + '#boardtv</div></div>';
  Array.prototype.forEach.call(document.querySelectorAll('[data-bdf]'), function (b) { b.onclick = function () { BD.f = b.getAttribute('data-bdf'); store('h9pl_bd_f', BD.f); renderBoard(); }; });
  Array.prototype.forEach.call(document.querySelectorAll('[data-bdl]'), function (b) { b.onclick = function () { BD.line = b.getAttribute('data-bdl'); store('h9pl_bd_line', BD.line); renderBoard(); }; });
  $('bdSort').onclick = function () { BD.sort = BD.sort === 'urgent' ? 'route' : 'urgent'; store('h9pl_bd_sort', BD.sort); renderBoard(); };
  if ($('bdAck')) $('bdAck').onclick = function () { BD.fresh = {}; renderBoard(); };
  $('bdSound').onclick = function () { BD.sound = !BD.sound; store('h9pl_bd_sound', BD.sound ? '1' : '0'); if (BD.sound) beep(true); renderBoard(); };
  if ($('bdNotif')) $('bdNotif').onclick = function () { Notification.requestPermission().then(function () { renderBoard(); }); };
  $('bdFull').onclick = function () { try { if (document.fullscreenElement) document.exitFullscreen(); else document.documentElement.requestFullscreen(); } catch (e) { /* */ } };
  $('bdRe').onclick = function () { loadRefill(true); };
  $('bdTvBtn').onclick = function () { bdTvOn(true); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-bd]'), function (b) {
    b.onclick = function (e) {
      var c = b.getAttribute('data-bd'), set = e.target.closest && e.target.closest('[data-bdset]');
      if (set) { e.stopPropagation(); openRefillItem(all.filter(function (r) { return r.code === c; })[0]); return; }
      delete BD.fresh[c]; openOhForm(all.filter(function (r) { return r.code === c; })[0]); };   // กดการ์ด → ฟอร์มเติมสต็อค H9 (CK032) ในหน้านี้เลย
  });
}
// ---- 📺 โหมดทีวีของ Dashboard เติมพาร์ท: แสดงผลอย่างเดียว ไม่มีหน้าต่างเด้งให้กด · ลิงก์ ...#boardtv ----
// เต็มจอ · จอไม่ดับ · การ์ดเยอะเกินจอ → เปลี่ยนหน้าเองทุก 15 วินาที · Part ใหม่ขึ้นแถบแจ้งเตือน + 🆕 แล้วหายเองใน 10 นาที
var BD_TV_PAGE_MS = 15000, BD_FRESH_MS = 600000;
function bdTvOn(user) {
  BD.tv = true; BD.page = 0;
  var el = $('bdTv');
  if (!el) { el = document.createElement('div'); el.id = 'bdTv'; el.className = 'bdtv'; document.body.appendChild(el); }
  el.classList.remove('hidden'); document.body.classList.add('tv-on');
  try { history.replaceState(null, '', location.pathname + location.search + '#boardtv'); } catch (e) { /* */ }
  if (user) try { if (document.documentElement.requestFullscreen && !document.fullscreenElement) document.documentElement.requestFullscreen().catch(function () {}); } catch (e) { /* */ }
  tvWake();
  clearInterval(BD.pageTimer); BD.pageTimer = setInterval(function () { BD.page = (BD.page || 0) + 1; if (BD.tv && S.tab === 'board') renderBoard(); }, BD_TV_PAGE_MS);
  clearInterval(BD.clock); BD.clock = setInterval(function () { if ($('bdtvClock')) $('bdtvClock').textContent = new Date().toTimeString().slice(0, 5); }, 15000);
  if (S.tab !== 'board') setTab('board'); else renderBoard();
}
function bdTvOff() {
  BD.tv = false; clearInterval(BD.pageTimer); clearInterval(BD.clock);
  var el = $('bdTv'); if (el) el.classList.add('hidden'); document.body.classList.remove('tv-on');
  try { if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen(); } catch (e) { /* */ }
  try { if (TV.lock) TV.lock.release(); } catch (e) { /* */ } TV.lock = null;
  try { history.replaceState(null, '', location.pathname + location.search + (S.tab === 'board' ? '#board' : '')); } catch (e) { /* */ }
  if (S.tab === 'board') renderBoard();
}
function renderBoardTv(all) {
  var el = $('bdTv'); if (!el) { bdTvOn(false); return; }
  closeModal();
  Object.keys(BD.fresh).forEach(function (c) { if (Date.now() - BD.fresh[c] > BD_FRESH_MS) delete BD.fresh[c]; });
  var rows = all.filter(function (r) { return BD.line === 'all' || (r.p && String(r.p.line) === String(BD.line)); });
  var cnt = { low: 0, plan: 0, ok: 0 }; rows.forEach(function (r) { cnt[r.st]++; if (r.packWait) cnt.plan++; });   // plan = รอครบแพ็ค
  var need = rows.filter(function (r) { return r.st !== 'ok'; }).sort(function (a, b) {
    var sa = a.st === 'low' ? 0 : 1, sb = b.st === 'low' ? 0 : 1;
    return sa - sb || (BD.fresh[b.code] ? 1 : 0) - (BD.fresh[a.code] ? 1 : 0) || a.proj / Math.max(1, a.min || a.max || 1) - b.proj / Math.max(1, b.min || b.max || 1);
  });
  // จำนวนการ์ดต่อหน้าตามขนาดจอ
  var W = window.innerWidth, H = window.innerHeight, cw = Math.max(300, W / 5), ch = Math.max(210, H / 3.6);
  var cols = Math.max(1, Math.floor((W - 30) / cw)), rws = Math.max(1, Math.floor((H - 260) / ch)), per = cols * rws;
  var pages = Math.max(1, Math.ceil(need.length / per)), pg = (BD.page || 0) % pages;
  var show = need.slice(pg * per, pg * per + per);
  var fresh = Object.keys(BD.fresh).filter(function (c) { return need.some(function (r) { return r.code === c; }); });
  var kdLag = 0; rows.forEach(function (r) { if (r.kd != null && r.kd - r.onhand > 0) kdLag++; });
  el.innerHTML =
    '<div class="bdtv-top"><div class="bdtv-title">🚨 ต้องเติมพาร์ท' + (BD.line !== 'all' ? ' · Line ' + esc(BD.line) : '') + '</div>' +
      '<div class="bdtv-k low"><b>' + cnt.low + '</b>ต้องเติมตอนนี้</div><div class="bdtv-k plan"><b>' + cnt.plan + '</b>รอครบแพ็ค</div>' +
      '<div class="bdtv-k ok"><b>' + cnt.ok + '</b>พอ</div><div class="bdtv-k kd"><b>' + kdLag + '</b>Kingdee ยังไม่ตัด</div>' +
      '<div class="bdtv-clock"><b id="bdtvClock">' + new Date().toTimeString().slice(0, 5) + '</b><small>' + (RF.data ? 'อัปเดต ' + esc(fmtTime(RF.at).slice(-5)) : '') + (RF.loading ? ' ⏳' : '') + '</small></div>' +
      '<button class="bdtv-x" id="bdTvX" aria-label="ออกจากโหมดทีวี">✕</button></div>' +
    (fresh.length ? '<div class="bdtv-alert">🔔 ต้องเติมใหม่: ' + fresh.map(function (c) { var r = need.filter(function (x) { return x.code === c; })[0]; return '<b>' + esc(r && r.locs[0] ? shortLoc(r.locs[0]) : c) + '</b> ' + esc(c); }).join(' · ') + '</div>' : '') +
    (RF.err || BC.err ? '<div class="bdtv-err">' + esc(RF.err || BC.err) + '</div>' : '') +
    (!RF.data ? '<div class="bdtv-empty">' + (RF.loading ? '⏳ กำลังโหลด…' : 'ยังไม่มีข้อมูล') + '</div>' :
      need.length ? '<div class="bdtv-grid" style="grid-template-columns:repeat(' + cols + ',1fr)">' + show.map(bdCardHtml).join('') + '</div>' : '<div class="bdtv-empty ok">🎉 ไม่มี Part ที่ต้องเติม</div>') +
    '<div class="bdtv-foot">' + bdRunningHtml() + '<span class="bdtv-pg">' + (pages > 1 ? 'หน้า ' + (pg + 1) + '/' + pages + ' · ' : '') + 'อัปเดตเองทุก 2 นาที</span></div>';
  $('bdTvX').onclick = function (e) { e.stopPropagation(); bdTvOff(); };
}
// ทีวี: กดปุ่มใดก็ได้บนรีโมท → กลับเข้าเต็มจอ (เบราว์เซอร์ยอมเฉพาะตอนมีการกด) · Esc = ออกจากเต็มจอเท่านั้น
document.addEventListener('click', function (e) {
  if (!BD.tv || document.fullscreenElement || !document.documentElement.requestFullscreen || (e.target.closest && e.target.closest('#bdTvX'))) return;
  try { document.documentElement.requestFullscreen().catch(function () {}); } catch (x) { /* */ }
}, true);
window.addEventListener('resize', function () { if (BD.tv && S.tab === 'board') renderBoard(); });
document.addEventListener('visibilitychange', function () { if (BD.tv && document.visibilityState === 'visible') { tvWake(); loadRefill(true); } });
// เติมจริงทำใน Material Planner → หน้า "เติมสต็อค H9 (CK032)" · ส่งรหัส Part + จำนวนไปกรอกให้อัตโนมัติ (#h9rep=…)
var MP_URL = 'https://somrudeebanthao09.github.io/OnHand-Inventory-Planner/';
function mpRefillUrl(r) {
  var q = r.fill || r.need || '';
  return MP_URL + '#h9rep=' + encodeURIComponent(r.code) + (q ? '&qty=' + encodeURIComponent(q) : '') +
    (partSpec(r.code, r.p) ? '&spec=' + encodeURIComponent(partSpec(r.code, r.p)) : '') + (r.locs && r.locs[0] ? '&loc=' + encodeURIComponent(shortLoc(r.locs[0])) : '');
}
function openMpRefill(r) { if (!r || BD.tv) return; var w = window.open(mpRefillUrl(r), 'h9mp'); try { if (w) w.focus(); } catch (e) { /* */ } }
// ---------- 🔄 เติมสต็อค H9 (CK032) จากหน้านี้: บันทึกลงชีต H9Replenish ของ Material Planner (ผ่าน Apps Script ของ H9) ----------
// รายชื่อผู้จ่าย (Warehouse) จาก PartRequisitionsSeed ของ Material Planner
var OHF = { staff: jget('h9pl_ohstaff') || [], staffAt: 0 };
function loadOhStaff() {
  if (OHF.staffAt && Date.now() - OHF.staffAt < 3600000) return Promise.resolve(OHF.staff);
  return fetch(MP_URL + 'PartRequisitionsSeed.js?t=' + Math.floor(Date.now() / 3600000)).then(function (x) { return x.ok ? x.text() : ''; }).then(function (t) {
    var m = /"issuers"\s*:\s*(\[[^\]]*\])/.exec(t || ''); t = null;
    if (m) { try { var a = JSON.parse(m[1]).filter(function (n) { return n && !/^เจ้าหน้าที่คลัง/.test(n); }); if (a.length) { OHF.staff = a; jset('h9pl_ohstaff', a); } } catch (e) { /* */ } }
    OHF.staffAt = Date.now(); return OHF.staff;
  }).catch(function () { return OHF.staff; });
}
// Bin ต้นทางจากยอด Kingdee (นอก H9 / 线边库 / ชำรุด / Sealed) → [{ bin, wh, qty, lot }] เรียงยอดมาก→น้อย
function ohSrcBins(code) {
  var m = {};
  (KD.rows[code] || []).forEach(function (r) {
    if (!kdUsable(r) || kdIsH9(r) || r[3] === KD_LINE_WH || /H9|CK032|sealed/i.test(r[3])) return;
    var k = r[4] + '|' + r[3], x = m[k] = m[k] || { bin: r[4] || '-', wh: r[3], qty: 0, lots: [] };
    x.qty = r3(x.qty + r[1]); if (r[0] && x.lots.indexOf(r[0]) < 0) x.lots.push(r[0]);
  });
  return Object.keys(m).map(function (k) { var x = m[k]; x.lot = x.lots.slice(0, 2).join(', '); return x; }).sort(function (a, b) { return b.qty - a.qty; }).slice(0, 10);
}
function openOhForm(r) {
  if (!r || BD.tv) return;
  if (!apiUrl()) { toast('ยังไม่ได้ต่อ Google Sheet'); return; }
  var name = r.p ? r.p.name : extraName(r.code), spec = partSpec(r.code, r.p), unit = r.unit || 'PCS', bins = ohSrcBins(r.code);
  var h9Loc = r.locs.map(function (l) { return 'H9-' + shortLoc(l); }).join(', ');
  var last = jget('h9pl_ohlast') || {}, repId = 'H9R-' + new Date().toISOString().slice(0, 10).replace(/-/g, '') + '-' + Math.floor(10000 + Math.random() * 90000);
  function staffOpts() { return '<option value="">-- เลือกผู้ทำรายการ --</option>' + OHF.staff.map(function (n) { return '<option' + (n === last.staff ? ' selected' : '') + '>' + esc(n) + '</option>'; }).join(''); }
  openModal('<h3>🔄 เติมสต็อค H9 (CK032)</h3>' +
    '<div class="ohf-part"><b>' + esc(r.code) + '</b>' + specTag(r.code, r.p) + '<div class="small">' + esc(name) + '</div><div class="small">📍 ช่องใน H9: <b>' + esc(h9Loc || '–') + '</b></div>' +
      '<div class="small muted">ใช้ไป ' + esc(fmtQ(r.used)) + ' · เติมแล้ว ' + esc(fmtQ(r.refill)) + ' · ค้างเติม ' + esc(fmtQ(Math.max(0, r.gap || 0))) + (r.pack ? ' · Packing ' + esc(fmtQ(r.pack)) : '') + '</div></div>' +
    '<div class="pkq"><label for="ohQty">จำนวนรวมที่ย้ายเข้า CK032 (' + esc(unit) + ')</label><div class="pkq-in"><button type="button" class="btn" id="ohMinus">−' + (r.pack ? esc(fmtQ(r.pack)) : '') + '</button>' +
      '<input id="ohQty" type="number" inputmode="decimal" min="0" step="any" value="' + esc(r.fill ? fmtQ(r.fill) : '') + '"><button type="button" class="btn" id="ohPlus">+' + (r.pack ? esc(fmtQ(r.pack)) : '') + '</button></div></div>' +
    '<div class="ohf-h">📍 Bin ต้นทาง (ยอด Kingdee' + (KD.snap ? ' ณ ' + esc(kdWhen(KD.snap)) : '') + ')</div>' +
    '<div id="ohBins">' + (bins.length ? bins.map(function (b, i) {
      return '<div class="ohf-bin"><div><b>' + esc(b.bin) + '</b> <span class="small muted">[' + esc(kdShortWh(b.wh)) + ']</span><div class="small">มี ' + esc(kdFmt(b.qty)) + (b.lot ? ' · Lot ' + esc(b.lot) : '') + '</div></div>' +
        '<input type="number" inputmode="decimal" min="0" step="any" data-ohb="' + i + '" placeholder="0"></div>';
    }).join('') : '<div class="small muted">ไม่พบสต็อกนอก H9 ใน Kingdee — พิมพ์ Bin เองด้านล่าง</div>') +
      '<div class="ohf-bin"><input type="text" id="ohOtherBin" placeholder="Bin อื่น (พิมพ์เอง)" maxlength="40"><input type="number" inputmode="decimal" min="0" step="any" id="ohOtherQty" placeholder="0"></div></div>' +
    '<div id="ohSum" class="small"></div>' +
    '<div class="ohf-row"><label>กะ <select id="ohShift"><option value="A"' + (last.shift !== 'B' ? ' selected' : '') + '>กะ A</option><option value="B"' + (last.shift === 'B' ? ' selected' : '') + '>กะ B</option></select></label>' +
      '<label>ผู้ทำรายการ (Warehouse) <select id="ohStaff">' + staffOpts() + '</select></label></div>' +
    '<input id="ohNote" class="ed-note" type="text" maxlength="150" placeholder="หมายเหตุ (ไม่บังคับ)">' +
    '<div class="small muted">บันทึกลงชีต H9Replenish ของ Material Planner (สถานะ: บันทึกแล้ว ยังไม่กด Transfer) → ไปกด "🚀 กด Transfer เข้า CK032" ใน Material Planner ตามเดิม · ' +
      '<a href="' + esc(mpRefillUrl(r)) + '" target="h9mp" rel="noopener">เปิดใน Material Planner แทน</a></div>' +
    '<div id="ohMsg"></div>' +
    '<div class="actions"><button class="btn" id="ohNo">ปิด</button><button class="btn ck-yes" id="ohOk">💾 บันทึกรายการ</button></div>');
  if (!OHF.staff.length || !OHF.staffAt) loadOhStaff().then(function () { var s = $('ohStaff'); if (s && OHF.staff.length) { var v = s.value; s.innerHTML = staffOpts(); if (v) s.value = v; } });
  var ins = Array.prototype.slice.call(document.querySelectorAll('[data-ohb]'));
  function total() { return Number($('ohQty').value) || 0; }
  function alloc() {   // กระจายยอดลง Bin ที่มีของมากสุดก่อน (แก้เองได้)
    var left = total();
    ins.forEach(function (x) { var b = bins[+x.getAttribute('data-ohb')], q = Math.min(left, b.qty); x.value = q > 0 ? r3(q) : ''; left = r3(left - Math.max(0, q)); });
    if (!ins.length) $('ohOtherQty').value = left > 0 ? left : '';
    sum();
  }
  function picked() {
    var L = ins.map(function (x) { var b = bins[+x.getAttribute('data-ohb')]; return { location: b.bin, qty: Number(x.value) || 0, lot: b.lots.length === 1 ? b.lots[0] : '', max: b.qty }; });
    var ob = $('ohOtherBin').value.trim(); if (ob) L.push({ location: ob, qty: Number($('ohOtherQty').value) || 0, lot: '' });
    return L.filter(function (l) { return l.qty > 0; });
  }
  function sum() {
    var L = picked(), s = r3(L.reduce(function (t, l) { return t + l.qty; }, 0)), t = total(), over = L.filter(function (l) { return l.max && l.qty > l.max; })[0];
    $('ohSum').innerHTML = over ? '<span class="neg">⚠️ ' + esc(over.location) + ' ใส่ ' + esc(fmtQ(over.qty)) + ' เกินยอด Kingdee (' + esc(kdFmt(over.max)) + ')</span>'
      : 'รวมจาก Bin <b>' + esc(fmtQ(s)) + '</b> / ' + esc(fmtQ(t)) + ' ' + esc(unit) + (Math.abs(s - t) < 1e-6 && t > 0 ? ' ✅' : ' <span class="neg">' + (s < t ? 'ยังขาด ' + esc(fmtQ(r3(t - s))) : 'เกิน ' + esc(fmtQ(r3(s - t)))) + '</span>');
    return { L: L, s: s, t: t, over: over };
  }
  $('ohQty').oninput = alloc;
  $('ohMinus').onclick = function () { $('ohQty').value = Math.max(0, r3(total() - (r.pack || 1))); alloc(); };
  $('ohPlus').onclick = function () { $('ohQty').value = r3(total() + (r.pack || 1)); alloc(); };
  ins.forEach(function (x) { x.oninput = sum; }); $('ohOtherQty').oninput = sum; $('ohOtherBin').oninput = sum;
  alloc();
  $('ohNo').onclick = closeModal;
  $('ohOk').onclick = function () {
    var S = sum(), staff = $('ohStaff').value, msg = function (t) { $('ohMsg').innerHTML = '<div class="msg warn small">' + t + '</div>'; };
    if (!(S.t > 0)) return msg('ใส่จำนวนรวม');
    if (!S.L.length) return msg('ใส่จำนวนใน Bin ต้นทางอย่างน้อย 1 ช่อง');
    if (S.over) return msg('จำนวนเกินยอด Kingdee ใน Bin ' + esc(S.over.location));
    if (Math.abs(S.s - S.t) > 1e-6) return msg('ยอดรวมจาก Bin (' + esc(fmtQ(S.s)) + ') ไม่เท่ากับจำนวนรวม (' + esc(fmtQ(S.t)) + ')');
    if (!staff) return msg('เลือกผู้ทำรายการ (Warehouse)');
    var btn = this; btn.disabled = true; btn.textContent = '⏳ กำลังบันทึก…';
    jset('h9pl_ohlast', { staff: staff, shift: $('ohShift').value });
    api('saveOhRefill', { repId: repId, code: r.code, name: name, spec: spec, qty: S.t, unit: unit, shift: $('ohShift').value, staff: staff, note: $('ohNote').value, h9Loc: h9Loc,
      locs: S.L.map(function (l) { return { location: l.location, qty: l.qty, lot: l.lot }; }) }, userName()).then(function (d) {
      closeModal(); toast('✅ บันทึกเติม ' + r.code + ' × ' + fmtQ(S.t) + ' แล้ว (' + ((d && d.repId) || repId) + ') — ไปกด Transfer ใน Material Planner', 5000);
      loadOhRefill(true).then(function () { renderRefillIfActive(); renderUsageIfActive(); });
    }, function (e) {
      btn.disabled = false; btn.textContent = '💾 บันทึกรายการ';
      msg(esc(/ไม่รู้จักคำสั่ง/.test(e.message) ? 'เซิร์ฟเวอร์ยังไม่อัปเดต รอสักครู่แล้วลองใหม่' : e.message));
    });
  };
}
function openRefillItem(r) {
  if (BD.tv) return;   // โหมดทีวี: ไม่เปิดหน้าต่างให้กด
  if (!r) return;
  var y = window.scrollY;
  openModal('<h3>🚚 ' + esc(r.code) + specTag(r.code, r.p) + '</h3><div>' + esc(r.p ? r.p.name : extraName(r.code)) + ' · ' + r.locs.map(shortLoc).join(', ') + '</div>' +
    '<button class="btn ck-yes rf-mp" id="rfOhGo">🔄 เติมสต็อค H9 (CK032)' + (r.fill ? ' · ' + esc(fmtQ(r.fill)) + ' ' + esc(r.unit) : '') + '</button>' +
    '<div class="rf-nums"><span>ใช้ไป <b>' + esc(fmtQ(r.used)) + '</b></span><span>เติมแล้ว <b>' + esc(fmtQ(r.refill)) + '</b></span><span>ค้างเติม <b>' + esc(fmtQ(Math.max(0, r.gap))) + '</b></span><span>คงเหลือ <b>' + esc(fmtQ(r.onhand)) + '</b></span><span>จอง <b>' + esc(fmtQ(r.resv)) + '</b></span></div>' +
    '<div class="small muted">ยอดเติม = ใช้ไป (ผลิตจริงตาม BOM ตั้งแต่นับ ' + esc(fmtTime(r.t0)) + ') − เติมแล้ว · มี Packing → เติมเมื่อใช้ครบแพ็ค · ไม่มี Packing → เติมตามยอดที่ใช้</div>' +
    '<div class="small muted">' + esc(rfBaseTxt(r)) + ' (' + esc(fmtTime(r.t0)) + ') − ใช้จริง ' + esc(fmtQ(r.used)) + ' + เติม ' + esc(rfRefillTxt(r)) + (r.adj ? ' · ปรับ ' + esc(fmtQ(r.adj)) : '') + (r.kd != null ? ' · Kingdee ช่องนี้ ' + esc(kdFmt(r.kd)) : '') + '</div>' +
    (r.wsSrc === 'tag' ? '<div class="small muted">กอง Workshop ที่นับ (แอป PDA): ' + Object.keys(r.wsPiles || {}).sort().map(function (k) { return 'กอง ' + esc(k) + ' = ' + esc(fmtQ(r.wsPiles[k])); }).join(' · ') + (r.wsKd ? ' · (Kingdee Workshop ' + esc(fmtQ(r.wsKd)) + ' ไม่ใช้)' : '') + '</div>' : '') +
    rfJobsHtml(r) +
    (r.packWait ? '<div class="small rf-pkinfo">📦 ใช้ไป ' + esc(fmtQ(r.packWait)) + ' ' + esc(r.unit) + ' ยังไม่ถึง 1 แพ็ค (' + esc(fmtQ(r.pack)) + ') → ยังไม่ต้องเติม รอให้ใช้ครบแพ็คก่อน</div>' : '') +
    (r.need ? '<div class="small rf-pkinfo">ใช้ไป (ค้างเติม) ' + esc(fmtQ(r.need)) + ' ' + esc(r.unit) + (r.pack ? ' → เติมเต็มแพ็ค <b>' + esc(rfPackTxt(r)) + ' = ' + esc(fmtQ(r.fill)) + '</b> (Packing ' + (r.packSrc && r.packSrc.src === 'edit' ? 'ที่แก้ไว้' : 'จากนับสต๊อก') + ')' : ' · ยังไม่มี Packing → เติมตามยอดที่ใช้ไปก่อน') + '</div>' : '') +
    '<div class="seg rf-seg"><button data-rft="refill" class="active">➕ เติมของ</button><button data-rft="adjust">± ปรับยอด</button></div>' +
    '<div class="pkq"><label for="rfQty" id="rfQtyL">จำนวนที่เติม (' + esc(r.unit) + ')</label><div class="pkq-in"><button type="button" class="btn" id="rfMinus">−' + (r.pack ? esc(fmtQ(r.pack)) : '') + '</button>' +
      '<input id="rfQty" type="number" inputmode="decimal" step="any" value="' + esc(r.fill ? fmtQ(r.fill) : '') + '"><button type="button" class="btn" id="rfPlus">+' + (r.pack ? esc(fmtQ(r.pack)) : '') + '</button>' +
      '<button type="button" class="btn" id="rfCam">📷 ป้ายกล่อง</button></div></div>' +
    '<input id="rfNote" class="ed-note" type="text" maxlength="150" placeholder="หมายเหตุ (ไม่บังคับ)">' + qrDupNote() +
    '<div id="rfMsg"></div>' +
    '<div class="actions"><button class="btn" id="rfNo">ปิด</button><button class="btn ck-yes" id="rfOk">💾 บันทึก</button></div>' +
    '<h4 style="margin:14px 0 4px">⚙ จุดสั่งเติม</h4><div class="rf-mm"><label>Min <input id="rfMin" type="number" inputmode="decimal" min="0" step="any" value="' + (r.min != null ? esc(fmtQ(r.min)) : '') + '"></label>' +
      '<label>Max <input id="rfMax" type="number" inputmode="decimal" min="0" step="any" value="' + (r.max != null ? esc(fmtQ(r.max)) : '') + '"></label>' +
      '<button class="btn" id="rfMmSave">บันทึก Min/Max</button></div>' +
    '<h4 style="margin:14px 0 4px">📦 Packing (ชิ้นต่อกล่อง/ถุง)</h4><div class="rf-mm"><label>' + esc(r.unit || 'ชิ้น') + '/แพ็ค <input id="rfPack" type="number" inputmode="decimal" min="0" step="any" value="' + (r.pack ? esc(fmtQ(r.pack)) : '') + '"></label>' +
      '<button class="btn" id="rfPackSave">บันทึก Packing</button></div>' +
      '<div class="small muted">' + (r.packSrc ? (r.packSrc.src === 'edit' ? 'แก้ล่าสุดโดย ' + esc(r.packSrc.by || '') : 'จากการนับสต๊อก' + (r.packSrc.loc ? ' ' + esc(shortLoc(r.packSrc.loc)) : '')) + ' · ' + esc(String(r.packSrc.at || '').replace('T', ' ').slice(0, 16)) + ' — ถ้านับใหม่และใส่ Packing จะใช้ค่าจากการนับล่าสุด' : 'ยังไม่มี Packing — ใส่ได้เลย') + '</div>');
  var type = 'refill';
  Array.prototype.forEach.call(document.querySelectorAll('[data-rft]'), function (b) {
    b.onclick = function () {
      type = b.getAttribute('data-rft');
      Array.prototype.forEach.call(document.querySelectorAll('[data-rft]'), function (x) { x.classList.toggle('active', x === b); });
      $('rfMinus').textContent = '−' + (type === 'refill' && r.pack ? fmtQ(r.pack) : ''); $('rfPlus').textContent = '+' + (type === 'refill' && r.pack ? fmtQ(r.pack) : '');
      $('rfQtyL').textContent = type === 'adjust' ? 'ปรับยอด + / − (' + r.unit + ') เช่น −5 = หายไป 5' : 'จำนวนที่เติม (' + r.unit + ')';
    };
  });
  function step(d) { var n = Number($('rfQty').value) || 0; if (type === 'refill' && r.pack) d *= r.pack; $('rfQty').value = fmtQ(type === 'refill' ? Math.max(0, n + d) : n + d); }
  $('rfMinus').onclick = function () { step(-1); };
  $('rfPlus').onclick = function () { step(1); };
  $('rfNo').onclick = closeModal;
  $('rfOhGo').onclick = function () { openOhForm(r); };
  $('rfCam').onclick = function () {
    var note = $('rfNote').value, sum = Number($('rfQty').value) || 0;
    if (!sum || RF_SEEN.code !== r.code) RF_SEEN = { code: r.code, list: [] };   // เริ่มรวมยอดใหม่ → ล้างป้ายที่จำไว้
    openCameraScanner(function (text) {
      var wq = parseWarehouseQr(text), rr = resolveScan(wq ? wq.code : text), ok = rr && rr.parts.some(function (p) { return p.code === r.code; });
      function back() { openRefillItem(r); $('rfNote').value = note; }
      function add() { back(); RF_SEEN.list.push(qrKey(text)); $('rfQty').value = fmtQ(sum + (wq && wq.qty ? Number(wq.qty) || 0 : 0)); beep(true); }
      if (ok && wq && wq.qty && RF_SEEN.list.indexOf(qrKey(text)) >= 0) {
        beep(false);
        qrDupAsk(wq, r.code, add, function () { back(); $('rfQty').value = sum ? fmtQ(sum) : ''; $('rfMsg').innerHTML = '<div class="small muted">ข้ามป้ายที่ซ้ำ — ยอดไม่เปลี่ยน</div>'; });
        return;
      }
      back();
      if (!ok) { $('rfQty').value = sum ? fmtQ(sum) : ''; $('rfMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ ป้ายนี้ไม่ใช่ ' + esc(r.code) + '</div></div>'; beep(false); return; }
      if (wq && wq.qty) RF_SEEN.list.push(qrKey(text));
      $('rfQty').value = fmtQ(sum + (wq && wq.qty ? Number(wq.qty) || 0 : 0)); beep(true);
      if (!(wq && wq.qty)) $('rfMsg').innerHTML = '<div class="small muted">ป้ายนี้ไม่มีจำนวน — ใส่จำนวนเอง</div>';
    }, { title: 'สแกนป้ายกล่องที่เติม — ' + r.code });
  };
  $('rfOk').onclick = function () {
    var n = Number($('rfQty').value), btn = this;
    RF_SEEN = { code: '', list: [] };
    if (!n || isNaN(n) || (type === 'refill' && n < 0)) { $('rfMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ ใส่จำนวนให้ถูกต้อง</div></div>'; return; }
    btn.disabled = true;
    api('addStockMove', userName(), { type: type, code: r.code, qty: n, loc: r.locs[0] || '', note: $('rfNote').value.trim() }).then(function (moves) {
      if (RF.data) RF.data.moves = moves; saveRefillCache();
      closeModal(); renderRefillIfActive(); window.scrollTo(0, y); beep(true);
      toast((type === 'adjust' ? '± ปรับยอด ' : '➕ เติม ') + r.code + ' ' + fmtQ(n) + ' ' + r.unit);
    }, function (e) { btn.disabled = false; $('rfMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ บันทึกไม่ได้: ' + esc(e.network ? 'ไม่มีเน็ต' : e.message) + '</div></div>'; });
  };
  $('rfPackSave').onclick = function () {
    var v = Number($('rfPack').value), btn = this;
    if (!(v > 0)) { $('rfMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ Packing ต้องมากกว่า 0</div></div>'; return; }
    btn.disabled = true;
    api('setPack', userName(), r.code, v).then(function (packs) {
      PACK_SET = { at: Date.now(), packs: packs }; if (RF.data) RF.data.packs = packs; saveRefillCache();
      closeModal(); renderRefillIfActive(); window.scrollTo(0, y); toast('📦 Packing ' + r.code + ' = ' + fmtQ(v) + ' ' + r.unit);
    }, function (e) { btn.disabled = false; $('rfMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ บันทึกไม่ได้: ' + esc(e.network ? 'ไม่มีเน็ต' : e.message) + '</div></div>'; });
  };
  $('rfMmSave').onclick = function () {
    var mn = $('rfMin').value.trim(), mx = $('rfMax').value.trim(), btn = this;
    if (mn !== '' && mx !== '' && Number(mx) < Number(mn)) { $('rfMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ Max ต้องไม่น้อยกว่า Min</div></div>'; return; }
    btn.disabled = true;
    api('setMinMax', userName(), r.code, mn, mx).then(function (mm) {
      if (RF.data) RF.data.minmax = mm; saveRefillCache();
      closeModal(); renderRefillIfActive(); window.scrollTo(0, y); toast('⚙ ตั้ง Min/Max ' + r.code + ' แล้ว');
    }, function (e) { btn.disabled = false; $('rfMsg').innerHTML = '<div class="ck-res err"><div class="h">❌ บันทึกไม่ได้: ' + esc(e.network ? 'ไม่มีเน็ต' : e.message) + '</div></div>'; });
  };
}

// ======================= 📉 สรุปการใช้ Part ของไลน์ผลิต H9 (ยอดสแกน OK × BOM) =======================
var US = jget('h9pl_usage') || { p: 'today', from: '', to: '', line: 'all', view: 'part', q: '' };
US.loading = false;
// วันที่ (เวลาไทย) → epoch ms ของ 00:00 ไทย
function usDay(ymd) { var m = String(ymd || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) - 7 * 3600000 : 0; }
function usYmd(t) { return new Date(t + 7 * 3600000).toISOString().slice(0, 10); }
function usRange() {
  var today = usDay(usYmd(Date.now())), D = 86400000;
  if (US.p === 'yday') return [today - D, today];
  if (US.p === '7d') return [today - 6 * D, today + D];
  if (US.p === 'month') return [usDay(usYmd(Date.now()).slice(0, 8) + '01'), today + D];
  if (US.p === 'custom') { var a = usDay(US.from) || today, b = usDay(US.to) || a; return [Math.min(a, b), Math.max(a, b) + D]; }
  return [today, today + D];
}
function loadUsage() {
  if (US.loading) return;
  US.loading = true; renderUsageIfActive();
  Promise.all([loadBarcodeLog(), loadWh().catch(function () {}), kdFresh(), apiUrl() ? loadRefill(false) : null, loadOhRefill(false)]).then(function () { US.loading = false; renderUsageIfActive(); }, function () { US.loading = false; renderUsageIfActive(); });
}
// มือถือ: วาดหน้าใหม่ระหว่างผู้ใช้กำลังเลื่อน/แตะ ทำให้จอกระตุกและแถวหาย → เลื่อนไปวาดหลังหยุดเลื่อน 3 วินาที
var US_SCROLL_T = 0, US_DEFER = 0;
window.addEventListener('scroll', function () { US_SCROLL_T = Date.now(); }, { passive: true });
document.addEventListener('touchmove', function () { US_SCROLL_T = Date.now(); }, { passive: true });
function renderUsageIfActive() {
  if (S.tab !== 'usage' || !$('modal').classList.contains('hidden') || (document.activeElement && document.activeElement.id === 'usQ')) return;
  var idle = Date.now() - US_SCROLL_T;
  if (idle < 3000) { if (!US_DEFER) US_DEFER = setTimeout(function () { US_DEFER = 0; renderUsageIfActive(); }, 3000 - idle + 50); return; }
  renderUsage();
}
setInterval(function () { if (S.tab === 'usage' && !document.hidden) loadUsage(); }, 120000);
// ยอด On-hand (บันทึกแล้วเห็นทันที) ดึงถี่กว่า: ทุก 30 วินาที
setInterval(function () { if (S.tab === 'usage' && !document.hidden) loadOhRefill(false).then(renderUsageIfActive); }, 30000);
// สรุปช่วงเวลา: ต่อ Part (ใช้ไปเท่าไร · จาก Model ไหน) และต่อ Job
// ยอดขอเติม H9 (CK032) จาก Material Planner (OnHand-Inventory-Planner) — ผ่าน Apps Script ของ H9 (อ่านชีต H9Replenish)
var OHR = { rows: null, err: '', at: 0, loading: false };
function loadOhRefill(force) {
  if (!apiUrl()) return Promise.resolve();
  if (OHR.loading || (!force && OHR.rows && Date.now() - OHR.at < 30000)) return Promise.resolve();
  OHR.loading = true;
  return api('getOnhandRefill', 45, !!force).then(function (d) { OHR.rows = (d && d.rows) || []; OHR.err = ''; OHR.at = Date.now(); OHR.loading = false; },
    function (e) { OHR.loading = false; OHR.at = Date.now(); OHR.err = /ไม่รู้จักคำสั่ง/.test(e.message) ? 'เซิร์ฟเวอร์ยังไม่อัปเดต' : e.message; });
}
function usCompute() {
  var R = usRange(), parts = {}, jobs = [], noBom = {}, lines = {}, units = 0;
  Object.keys(BC.jobs || {}).forEach(function (k) {
    var g = BC.jobs[k]; if (g.line) lines[g.line] = 1;
    if (US.line !== 'all' && String(g.line) !== String(US.line)) return;
    var n = bcCountSince(g.ts, R[0]) - bcCountSince(g.ts, R[1]); if (!n) return;
    units += n;
    var per = bomPer(g.model), first = 0, last = 0;
    for (var i = 0; i < g.ts.length; i++) { var t = g.ts[i]; if (t >= R[0] && t < R[1]) { if (!first) first = t; last = t; } }
    jobs.push({ job: g.job, model: g.model, line: g.line, n: n, first: first, last: last, bom: !!per });
    if (!per) { noBom[g.model] = (noBom[g.model] || 0) + n; return; }
    Object.keys(per).forEach(function (c) {
      var x = parts[c] = parts[c] || { code: c, qty: 0, by: {} };
      x.qty += per[c] * n; x.by[g.model] = (x.by[g.model] || 0) + per[c] * n;
    });
  });
  // เติมเข้าไลน์ในช่วงเดียวกัน: Kingdee โอนเข้า 线边库 (kdin) และ WH บันทึกในแอป (refill)
  var kdTot = 0;
  ((RF.data && RF.data.moves) || []).forEach(function (m) {
    if (m.type !== 'kdin' && m.type !== 'refill') return;
    var t = rfTime(m.at); if (t < R[0] || t >= R[1]) return;
    if (!byCode[m.code] && !parts[m.code]) return;
    if (US.line !== 'all') { var pp = (byCode[m.code] || [])[0]; if (!pp || String(pp.line) !== String(US.line)) return; }
    var x = parts[m.code] = parts[m.code] || { code: m.code, qty: 0, by: {} };
    if (m.type === 'kdin') { x.kd = (x.kd || 0) + m.qty; kdTot += m.qty; } else x.app = (x.app || 0) + m.qty;
  });
  // On-hand (Material Planner): ขอเติมเข้า H9 ในช่วงเดียวกัน (นับตามเวลาขอ) · โอนใน Kingdee แล้ว / ยังรอ
  var ohTot = 0;
  (OHR.rows || []).forEach(function (r) {
    var t = rfTime(r[0]); if (t < R[0] || t >= R[1]) return;
    var c = r[1]; if (!byCode[c] && !parts[c]) return;
    if (US.line !== 'all') { var pp = (byCode[c] || [])[0]; if (!pp || String(pp.line) !== String(US.line)) return; }
    var x = parts[c] = parts[c] || { code: c, qty: 0, by: {} };
    x.oh = (x.oh || 0) + r[2]; x.ohN = (x.ohN || 0) + 1; ohTot += r[2];
    if (r[4] === 'transferred') x.ohT = (x.ohT || 0) + (r[5] !== '' ? r[5] : r[2]);
    else if (r[4] === 'failed') x.ohF = (x.ohF || 0) + r[2];
    else x.ohW = (x.ohW || 0) + r[2];
  });
  var list = Object.keys(parts).map(function (c) {
    var x = parts[c], p = (byCode[c] || [])[0] || null; x.qty = r3(x.qty); x.oh = r3(x.oh || 0); x.p = p; x.kd = r3(x.kd || 0); x.app = r3(x.app || 0); var ohOk = r3(x.oh - (x.ohF || 0)); x.fillOh = ohOk > x.kd; x.diff = r3(ohOk - x.qty); // ต่าง = On-hand เติม (ไม่รวมที่โอนไม่ได้) − ใช้ไป
    x.name = p ? p.name : extraName(c); x.loc = p && p.loc ? p.loc : ''; x.unit = p ? partUnit(p) : (KD_NAMES && KD_NAMES[c] ? normUnit(KD_NAMES[c][2]) : '');
    return x;
  }).sort(function (a, b) { return b.qty - a.qty; });
  jobs.sort(function (a, b) { return b.last - a.last; });
  return { R: R, parts: list, jobs: jobs, noBom: noBom, lines: Object.keys(lines).sort(), units: units, kdTot: r3(kdTot), ohTot: r3(ohTot), hasMoves: !!(RF.data && RF.data.moves) };
}
function renderUsage() {
  if (!BC.jobs && !BC.loading && !US.loading && !BC.err) setTimeout(loadUsage, 0);
  var C = usCompute(), q = String(US.q || '').trim().toUpperCase();
  var parts = q ? C.parts.filter(function (x) { return (x.code + ' ' + x.name + ' ' + partSpec(x.code, x.p) + ' ' + shortLoc(x.loc)).toUpperCase().indexOf(q) >= 0; }) : C.parts;
  // กรองตามผลต่าง (ติดลบ / ติดบวก) + เรียงตามหัวคอลัมน์ (กดซ้ำ = สลับ น้อย→มาก / มาก→น้อย)
  var nNeg = parts.filter(function (x) { return x.diff < 0; }).length, nPos = parts.filter(function (x) { return x.diff > 0; }).length, nAll = parts.length;
  if (US.sign === 'neg') parts = parts.filter(function (x) { return x.diff < 0; });
  else if (US.sign === 'pos') parts = parts.filter(function (x) { return x.diff > 0; });
  var SK = { loc: function (x) { return x.loc ? shortLoc(x.loc) : '\uffff'; }, code: function (x) { return x.code; }, qty: function (x) { return x.qty; }, oh: function (x) { return x.oh || 0; }, kd: function (x) { return x.kd || 0; }, diff: function (x) { return x.diff; } };
  if (US.sort && SK[US.sort]) {
    var kf = SK[US.sort], dir = US.dir === 'desc' ? -1 : 1;
    parts = parts.slice().sort(function (a, b) {
      var va = kf(a), vb = kf(b);
      if (typeof va === 'string') return dir * va.localeCompare(vb, undefined, { numeric: true });
      return dir * (va - vb) || (a.code < b.code ? -1 : 1);
    });
  }
  function th(k, label, num) {
    var on = US.sort === k;
    return '<th class="us-sort' + (num ? ' n' : '') + (on ? ' on' : '') + '" data-uss="' + k + '">' + label + ' <span class="us-ar">' + (on ? (US.dir === 'desc' ? '▼' : '▲') : '⇅') + '</span></th>';
  }
  // มือถือ: แสดงทีละ 60 แถว (ตาราง 300+ แถวทำให้ Safari วาดไม่ทัน/ค้าง) · จอใหญ่ (TV/PC) แสดงทั้งหมด
  var nShow = parts.length, cap = window.innerWidth < 900 ? (US.max || 60) : 0;
  if (cap && parts.length > cap) parts = parts.slice(0, cap);
  var lbl = { today: 'วันนี้', yday: 'เมื่อวาน', '7d': '7 วัน', month: 'เดือนนี้', custom: 'เลือกวัน' };
  var rangeTxt = usYmd(C.R[0]) === usYmd(C.R[1] - 1) ? usYmd(C.R[0]) : usYmd(C.R[0]) + ' ถึง ' + usYmd(C.R[1] - 1);
  var nb = Object.keys(C.noBom);
  var usHtml = '<div class="us">' +
    '<div class="bd-head"><b>📉 สรุปการใช้ Part — ไลน์ผลิต H9</b><span class="small muted">' + esc(rangeTxt) + (BC.at ? ' · ยอดผลิต ' + esc(fmtTime(BC.at)) : '') + (US.loading || BC.loading ? ' · ⏳' : '') + '</span>' +
      '<span class="bd-tools"><button class="btn sm" id="usXl">⬇ Excel</button><button class="btn sm" id="usRe">🔄</button><button class="btn sm" id="usFull" title="เต็มจอ (ซ่อนแถบเบราว์เซอร์)">⛶ เต็มจอ</button></span></div>' +
    (BC.err ? '<div class="msg warn small">' + esc(BC.err) + '</div>' : '') +
    '<div class="filters">' + Object.keys(lbl).map(function (k) { return '<button class="fchip' + (US.p === k ? ' active' : '') + '" data-usp="' + k + '">' + lbl[k] + '</button>'; }).join('') + '</div>' +
    (US.p === 'custom' ? '<div class="us-dates"><input type="date" id="usFrom" value="' + esc(US.from || usYmd(Date.now())) + '"> ถึง <input type="date" id="usTo" value="' + esc(US.to || US.from || usYmd(Date.now())) + '"></div>' : '') +
    (C.lines.length > 1 ? '<div class="filters">' + ['all'].concat(C.lines).map(function (l) { return '<button class="fchip' + (String(US.line) === String(l) ? ' active' : '') + '" data-usl="' + esc(l) + '">' + (l === 'all' ? 'ทุก Line' : 'Line ' + esc(l)) + '</button>'; }).join('') + '</div>' : '') +
    '<div class="bd-kpi">' +
      '<div class="bd-k ok"><b>' + C.units.toLocaleString() + '</b>ผลิตได้ (ตัว · สแกน OK)</div>' +
      '<div class="bd-k plan"><b>' + C.jobs.length + '</b>Job / Model</div>' +
      '<div class="bd-k kd"><b>' + C.parts.length + '</b>รายการ Part ที่ใช้</div>' +
      '<div class="bd-k low"><b>' + r3(C.parts.reduce(function (t, x) { return t + x.qty; }, 0)).toLocaleString() + '</b>ใช้ไปรวม (ทุกหน่วย)</div>' +
      '<div class="bd-k plan"><b>' + C.ohTot.toLocaleString() + '</b>On-hand ขอเติม H9 (CK032)</div>' +
      '<div class="bd-k ok"><b>' + C.kdTot.toLocaleString() + '</b>Kingdee เติมเข้า 线边库 (รวม)</div></div>' +
    (OHR.err ? '<div class="msg warn small">ดึงยอดเติมจาก On-hand (Material Planner) ไม่ได้: ' + esc(OHR.err) + '</div>' : '') +
    (C.hasMoves ? '' : '<div class="msg warn small">ยังโหลดยอดเติมจาก Google Sheet ไม่ได้ — คอลัมน์ Kingdee เติมจะว่าง</div>') +
    (nb.length ? '<div class="msg warn small">⚠ ไม่พบ BOM ของ ' + nb.map(function (m) { return esc(m) + ' (' + C.noBom[m] + ' ตัว)'; }).join(', ') + ' — ยังไม่นับ Part ของ Model นี้</div>' : '') +
    '<div class="seg rf-seg"><button data-usv="part"' + (US.view !== 'job' ? ' class="active"' : '') + '>📦 ราย Part</button><button data-usv="job"' + (US.view === 'job' ? ' class="active"' : '') + '>🧾 ราย Job</button></div>' +
    (US.view === 'job' ?
      (C.jobs.length ? '<div class="us-tw"><table class="us-t"><tr><th>Job</th><th>Model</th><th>Line</th><th class="n">ผลิต</th><th>เวลา</th></tr>' + C.jobs.map(function (j) {
        return '<tr><td>' + esc(j.job || '-') + '</td><td>' + esc(j.model) + (j.bom ? '' : ' <span class="small" style="color:var(--red)">ไม่มี BOM</span>') + '</td><td>' + esc(j.line || '-') + '</td><td class="n"><b>' + j.n.toLocaleString() + '</b></td><td class="small">' + esc(fmtTime(j.first)) + ' – ' + esc(fmtTime(j.last).slice(-5)) + '</td></tr>'; }).join('') + '</table></div>'
        : '<div class="muted">ไม่มียอดผลิตในช่วงนี้</div>') :
      '<input id="usQ" class="ed-note" type="search" placeholder="ค้นหา รหัส / ชื่อ / ช่อง" value="' + esc(US.q || '') + '">' +
      '<div class="filters us-sign">ผลต่าง: ' + [['', 'ทั้งหมด', nAll], ['neg', '🔴 ติดลบ', nNeg], ['pos', '🟢 ติดบวก', nPos]].map(function (o) {
        return '<button class="fchip' + ((US.sign || '') === o[0] ? ' active' : '') + '" data-ussg="' + o[0] + '">' + o[1] + ' <small>' + o[2] + '</small></button>'; }).join('') +
        (US.sort ? '<button class="fchip" id="usSortX" title="กลับเป็นลำดับเดิม">✕ ล้างการเรียง</button>' : '') + '</div>' +
      (parts.length ? '<div class="us-tw"><table class="us-t"><tr>' + th('loc', 'ช่อง') + th('code', 'Part') + th('qty', 'ใช้ไป', 1) + th('oh', 'On-hand เติม', 1) + th('kd', 'Kingdee เติม', 1) + th('diff', 'ต่าง', 1) + '</tr>' + parts.map(function (x) {
        var by = Object.keys(x.by).sort(function (a, b) { return x.by[b] - x.by[a]; });
        return '<tr><td><span class="pk-loc">' + esc(x.loc ? shortLoc(x.loc) : '–') + '</span></td><td><b>' + esc(x.code) + '</b>' + specTag(x.code, x.p) + ' <span class="small">' + esc(x.name) + '</span>' +
          (by.length ? '<div class="small muted">' + by.map(function (m) { return esc(m) + ' ' + esc(fmtQ(x.by[m])); }).join(' · ') + '</div>' : '') + '</td>' +
          '<td class="n"><b>' + esc(fmtQ(x.qty)) + '</b> <small>' + esc(x.unit) + '</small></td>' +
          '<td class="n us-oh">' + (x.oh ? '<b>' + esc(fmtQ(x.oh)) + '</b>' + (x.ohN > 1 ? '<div class="small muted">' + x.ohN + ' ครั้ง</div>' : '') +
              (x.ohW ? '<div class="small" style="color:#c26b00">รอโอน ' + esc(fmtQ(x.ohW)) + '</div>' : '') + (x.ohF ? '<div class="small" style="color:var(--red)">โอนไม่ได้ ' + esc(fmtQ(x.ohF)) + '</div>' : '')
            : '<span class="muted">' + (OHR.rows ? '0' : '–') + '</span>') + '</td>' +
          '<td class="n">' + (x.kd ? '<b>' + esc(fmtQ(x.kd)) + '</b>' : '<span class="muted">0</span>') + (x.fillOh ? '<div class="small" style="color:#c26b00">⏳ รอ Kingdee อัปเดต</div>' : '') + (x.app ? '<div class="small muted">แอป ' + esc(fmtQ(x.app)) + '</div>' : '') + '</td>' +
          '<td class="n ' + (x.diff < 0 ? 'us-neg' : x.diff > 0 ? 'us-pos' : '') + '">' + (x.diff > 0 ? '+' : '') + esc(fmtQ(x.diff)) + '</td></tr>'; }).join('') + '</table></div>' +
        (nShow > parts.length ? '<button class="btn us-more" id="usMore">แสดงเพิ่ม (แสดง ' + parts.length + ' จาก ' + nShow + ' รายการ)</button>' : '')
        : '<div class="muted">' + (C.units ? 'ไม่พบ Part' : 'ไม่มียอดผลิตในช่วงนี้') + '</div>')) +
    '<div class="small muted" style="margin-top:8px">ใช้ไป = จำนวนที่สแกน OK ในระบบ Barcode (Job-order-tracking) × จำนวนต่อชิ้นใน BOM · On-hand เติม = ยอดที่คลังขอเติม H9 (CK032) ใน Material Planner (นับตามเวลาขอ ไม่รวมที่ยกเลิก) · Kingdee เติม = ยอดใน H9组装-线边库 ที่เพิ่มขึ้นระหว่างรอบซิงก์ (โอนเข้า) · ต่าง = On-hand เติม − ใช้ไป (ไม่รวมรายการที่โอนไม่ได้ · ติดลบ = เติมน้อยกว่าที่ใช้)</div>' +
  '</div>';
  // จอ TV เปิดค้างทั้งวัน: ถ้าหน้าตาไม่เปลี่ยนจากรอบก่อน ไม่ต้องสร้าง DOM ใหม่ (ลด CPU/หน่วยความจำ)
  var mainEl = $('main');
  if (mainEl._usHtml === usHtml && mainEl.querySelector('.us')) return;
  mainEl.innerHTML = usHtml; mainEl._usHtml = usHtml;
  function save() { var o = {}; ['p', 'from', 'to', 'line', 'view', 'q', 'sign', 'sort', 'dir'].forEach(function (k) { o[k] = US[k]; }); jset('h9pl_usage', o); }
  Array.prototype.forEach.call(document.querySelectorAll('[data-ussg]'), function (b) { b.onclick = function () { US.sign = b.getAttribute('data-ussg'); save(); renderUsage(); }; });
  Array.prototype.forEach.call(document.querySelectorAll('[data-uss]'), function (b) { b.onclick = function () {
    var k = b.getAttribute('data-uss'); if (US.sort === k) US.dir = US.dir === 'desc' ? 'asc' : 'desc'; else { US.sort = k; US.dir = 'asc'; } save(); renderUsage(); }; });
  if ($('usSortX')) $('usSortX').onclick = function () { US.sort = ''; US.dir = ''; save(); renderUsage(); };
  Array.prototype.forEach.call(document.querySelectorAll('[data-usp]'), function (b) { b.onclick = function () { US.p = b.getAttribute('data-usp'); save(); renderUsage(); }; });
  Array.prototype.forEach.call(document.querySelectorAll('[data-usl]'), function (b) { b.onclick = function () { US.line = b.getAttribute('data-usl'); save(); renderUsage(); }; });
  Array.prototype.forEach.call(document.querySelectorAll('[data-usv]'), function (b) { b.onclick = function () { US.view = b.getAttribute('data-usv'); save(); renderUsage(); }; });
  if ($('usFrom')) { $('usFrom').onchange = function () { US.from = this.value; save(); renderUsage(); }; $('usTo').onchange = function () { US.to = this.value; save(); renderUsage(); }; }
  if ($('usQ')) $('usQ').oninput = function () {
    var el = this; US.q = el.value; US.max = 0; clearTimeout(US.qT);
    // พิมพ์ทีละตัวไม่ต้องวาดใหม่ทุกครั้ง (มือถือหน่วง) → รอหยุดพิมพ์ 300ms
    US.qT = setTimeout(function () { save(); var pos = el.selectionStart; renderUsage(); var i = $('usQ'); i.focus(); try { i.setSelectionRange(pos, pos); } catch (e) { /* */ } }, 300);
  };
  if ($('usMore')) $('usMore').onclick = function () { US.max = (US.max || 60) + 100; renderUsage(); };
  $('usRe').onclick = function () { BC.at = 0; loadOhRefill(true).then(renderUsageIfActive); loadUsage(); };
  $('usFull').onclick = function () { try { if (document.fullscreenElement) document.exitFullscreen(); else document.documentElement.requestFullscreen().catch(function () {}); } catch (e) { /* ไม่รองรับ */ } };
  $('usXl').onclick = function () {
    var s1 = [['Location', 'รหัส Part', 'Spec', 'ชื่อ Part', 'ใช้ไป', 'On-hand ขอเติม H9 (CK032)', 'On-hand รอโอน', 'Kingdee เติม (โอนเข้า 线边库)', 'WH บันทึกเติมในแอป', 'ต่าง (On-hand เติม − ใช้ไป)', 'หน่วย', 'แยกตาม Model']];
    C.parts.forEach(function (x) { s1.push([x.loc ? shortLoc(x.loc) : '', x.code, partSpec(x.code, x.p), x.name, x.qty, x.oh, r3(x.ohW || 0), x.kd, x.app, x.diff, x.unit, Object.keys(x.by).map(function (m) { return m + ' ' + fmtQ(x.by[m]); }).join(', ')]); });
    var s2 = [['Job', 'Model', 'Line', 'ผลิต (ตัว)', 'เริ่ม', 'ล่าสุด', 'มี BOM']];
    C.jobs.forEach(function (j) { s2.push([j.job, j.model, j.line, j.n, fmtTime(j.first), fmtTime(j.last), j.bom ? 'มี' : 'ไม่มี']); });
    var s3 = [['หัวข้อ', 'ค่า'], ['ช่วงเวลา', rangeTxt], ['Line', US.line === 'all' ? 'ทุก Line' : 'Line ' + US.line], ['ผลิตได้ (ตัว)', C.units], ['รายการ Part', C.parts.length], ['On-hand ขอเติมรวม', C.ohTot], ['Kingdee เติมรวม', C.kdTot], ['Export เมื่อ', fmtTime(Date.now())], ['ที่มา', 'สแกน OK (Barcode) × BOM']];
    downloadBlob('H9-part-usage-' + usYmd(C.R[0]) + (usYmd(C.R[1] - 1) !== usYmd(C.R[0]) ? '_' + usYmd(C.R[1] - 1) : '') + '.xlsx', xlsxBlob([
      { name: 'ราย Part', rows: s1, widths: [10, 14, 16, 36, 10, 14, 12, 14, 12, 14, 7, 50] }, { name: 'ราย Job', rows: s2, widths: [20, 20, 6, 10, 12, 12, 8] }, { name: 'สรุป', rows: s3, widths: [16, 30] }]));
  };
}

// ======================= 📦 นับสต๊อก (นับหลายเครื่องพร้อมกัน + นับซ้ำครั้งที่ 2, 3, 4 ยืนยัน) =======================
var STK = jget('h9pl_stock') || { sid: '', cur: '', f: 'none', auto: false };
var STK_SESS = jget('h9pl_stksess') || [];
var STKQ = jget('h9pl_stockq') || [];
var STKS = { adopt: {}, loading: false, err: '', at: 0, busy: null, busySid: '', rows: {}, draft: null, view: 'count' };
var STK_DELETED_MSG = 'รอบนับสต๊อกนี้ถูกลบแล้ว';
function saveStk() { jset('h9pl_stock', STK); }
function stkRowsOf(sid) {
  if (!sid) return [];
  if (!STKS.rows[sid]) STKS.rows[sid] = jget('h9pl_stkrows_' + sid) || [];
  return STKS.rows[sid];
}
function setStkRows(sid, rows) {
  STKS.rows[sid] = rows || [];
  jset('h9pl_stkrows_' + sid, STKS.rows[sid]);
}
function stkCurSess() { return STK_SESS.filter(function (s) { return s.id === STK.sid; })[0] || null; }

// ลำดับเดินนับแบบงูเลื้อยทีละล็อก (L1-L4 ล็อก 1→8 แล้ว L5-L8 ล็อก 8→1)
function stkWalkOrder() {
  var list = [], nb = Math.ceil(MAX_COL / RK_W);
  function addBay(lvs, b) {
    lvs.forEach(function (lv) {
      for (var c = (b - 1) * RK_W + 1; c <= b * RK_W; c++) {
        if (c > (LEVELS[lv] || 0)) continue;
        list.push('H9-L' + lv + '-' + ('0' + c).slice(-2));
      }
    });
  }
  var front = LV_LIST.filter(function (l) { return l <= 4; }).slice().reverse();
  var back = LV_LIST.filter(function (l) { return l >= 5; }).slice().reverse();
  for (var b = 1; b <= nb; b++) addBay(front, b);
  for (var b2 = nb; b2 >= 1; b2--) addBay(back, b2);
  return list;
}

function stkAdoptOf(sid) {
  if (!sid) return {};
  if (!STKS.adopt[sid]) STKS.adopt[sid] = jget('h9pl_stkadopt_' + sid) || {};
  return STKS.adopt[sid];
}
function stkSameQty(a, b) { return Math.abs(Number(a.qty) - Number(b.qty)) < 1e-6; }
// ผู้ที่ปลดล็อกเมนู ⚙ ตั้งค่า (ใส่รหัสแล้วในแท็บนี้) ดูยอดของทุกคนได้ ไม่ซ่อนแบบ Blind
function stkCanShowQty(info, count) { return info.status === 'ok' || count.by === userName() || !!adminPin(); }

// รวมผลจากเซิร์ฟเวอร์ + คิวที่รอส่งในเครื่อง → แยกตาม Location พร้อมสถานะยืนยัน
function stkByLoc() {
  var sid = STK.sid, m = {};
  ALL_LOCS.forEach(function (l) { m[l] = { rounds: [], status: 'none', latest: null }; });
  if (!sid) return m;
  var all = stkRowsOf(sid).slice();
  STKQ.forEach(function (op) {
    if (op.sid !== sid || op.sessionDeleted) return;
    var loc = op.item.loc;
    var maxR = 0;
    all.forEach(function (r) { if (r.loc === loc && r.round > maxR) maxR = r.round; });
    all.push({ loc: loc, round: maxR + 1, code: op.item.code, qty: op.item.qty, calc: op.item.calc, by: op.by, at: op.at, note: op.item.note, pending: true, photo: (op.item.photos || []).length, lphotos: op.item.photos || [] });
  });
  all.forEach(function (r) {
    if (!m[r.loc]) m[r.loc] = { rounds: [], status: 'none', latest: null };
    m[r.loc].rounds.push(r);
  });
  Object.keys(m).forEach(function (l) {
    var rs = m[l].rounds.sort(function (a, b) { return a.round - b.round; });
    if (!rs.length) return;
    var ad = stkAdoptOf(sid)[l];
    if (ad) { var ar = rs.filter(function (x) { return x.round === ad[0]; })[0]; if (ar) { m[l].latest = ar; m[l].status = 'ok'; m[l].adopted = ad; return; } }
    m[l].latest = rs[rs.length - 1];
    if (rs.length === 1) m[l].status = 'one';
    else {
      var latest = m[l].latest;
      var matched = rs.slice(0, -1).some(function (x) { return stkSameQty(x, latest); });
      m[l].status = matched ? 'ok' : 'diff';
    }
  });
  return m;
}
// ⬇️ Export ผลนับสต๊อกของรอบที่เลือก → Excel 3 ชีท: รายช่อง (ยอดสรุป) · ทุกครั้งที่นับ · สรุป
function stkSplitCalc(calc) {
  var m = String(calc || '').replace(/\s/g, '').match(/^(\d+(?:\.\d+)?)[×x\*](\d+(?:\.\d+)?)(?:\+(\d+(?:\.\d+)?))?$/i);
  return m ? { boxes: +m[1], per: +m[2], rem: m[3] ? +m[3] : '' } : { boxes: '', per: '', rem: '' };
}
function kdH9Qty(code) {
  var rows = KD && KD.rows && KD.rows[code]; if (!rows) return '';
  var t = 0; rows.forEach(function (r) { if (kdIsH9(r) && kdUsable(r)) t += Number(r[1]) || 0; }); return t;
}
// ลิงก์รูปใน Google Drive ของทุกช่องที่มีรูป → { 'loc|round': [{ fileId, inSheet }] } (ถามทีละช่อง ครั้งละ 6 ช่อง)
function stkPhotoLinks() {
  var locs = {}, out = {};
  stkRowsOf(STK.sid).forEach(function (r) { if (r.photo) locs[r.loc] = 1; });
  var list = Object.keys(locs);
  if (!list.length || !apiUrl()) return Promise.resolve(out);
  // เรียกครั้งเดียวทั้งรอบ · ถ้า Apps Script ยังเป็นเวอร์ชันเก่า (ไม่รู้จักคำสั่ง) ค่อยถอยไปดึงทีละช่อง
  return api('getStockPhotoLinks', STK.sid).then(function (r) { return r || out; }, function () { return batch(0); });
  function batch(i) {
    if (i >= list.length) return Promise.resolve(out);
    return Promise.all(list.slice(i, i + 6).map(function (loc) {
      return api('getStockPhoto', STK.sid, loc, 0).then(function (ps) {
        (ps || []).forEach(function (x) { var k = loc + '|' + x.round; (out[k] = out[k] || []).push({ fileId: x.fileId || '', inSheet: !x.fileId }); });
      }, function () { /* ช่องนี้โหลดไม่ได้ → ไม่มีลิงก์ */ });
    })).then(function () { return batch(i + 6); });
  }
}
function stkPhotoCell(p, label) {
  if (!p) return '';
  return p.fileId ? { link: 'https://drive.google.com/file/d/' + p.fileId + '/view', text: label } : 'รูปเก็บในชีท (ไม่มีลิงก์)';
}
function exportStockXlsx(links) {
  links = links || {};
  var sess = stkCurSess(); if (!sess) { toast('เลือกรอบนับสต๊อกก่อน'); return; }
  var map = stkByLoc(), st = stkStats(map), haveKd = KD && KD.rows && Object.keys(KD.rows).length > 0;
  var stLbl = { none: 'ยังไม่นับ', one: 'นับ 1 ครั้ง', ok: 'ยืนยันแล้ว (ตรงกัน)', diff: 'ยอดไม่ตรงกัน — ต้องนับซ้ำ' };
  var maxR = 2; ALL_LOCS.forEach(function (l) { if (map[l] && map[l].rounds.length > maxR) maxR = map[l].rounds.length; });
  // แยกทุกครั้งที่นับ: ยอด · กล่อง · Packing · เศษ · วิธีคำนวณ · คนนับ (ครั้งละ 6 คอลัมน์)
  var RN = [], rCols = [], rW = [];
  for (var ri = 1; ri <= maxR; ri++) {
    RN.push(ri);
    rCols.push('ครั้งที่ ' + ri + ' ยอด', 'ครั้งที่ ' + ri + ' กล่อง', 'ครั้งที่ ' + ri + ' Packing (ชิ้น/กล่อง)', 'ครั้งที่ ' + ri + ' เศษ', 'ครั้งที่ ' + ri + ' วิธีคำนวณ', 'ครั้งที่ ' + ri + ' คนนับ');
    rW.push(10, 8, 12, 7, 14, 12);
  }
  var s1 = [['Location', 'ชั้น', 'ช่อง', 'ล็อก', 'รหัส Part', 'Specification', 'ชื่อ', 'Line', 'สถานะ', 'ยอดนับ (ล่าสุด)', 'หน่วย', 'จำนวนครั้งที่นับ'].concat(rCols).concat(['คนนับล่าสุด', 'เวลานับล่าสุด'])
    .concat(haveKd ? ['ยอด Kingdee ช่องนี้ ณ ' + kdWhen(KD.snap), 'ส่วนต่าง (นับ − Kingdee ช่องนี้)', 'ยอด Kingdee H9 ทั้งหมดของ Part'] : []).concat(['หมายเหตุ', 'มีรูป']).concat(RN.map(function (n) { return 'รูปครั้งที่ ' + n; }))];
  ALL_LOCS.forEach(function (l) {
    var m = l.match(/L(\d+)-(\d+)/), lv = +m[1], col = +m[2], p = byLoc[l], info = map[l] || { rounds: [], status: 'none' }, la = info.latest;
    var code = (la && la.code) || (p ? p.code : ''), kq = haveKd && code ? kdLocQty(l, code) : '', kh = haveKd && code ? kdH9Qty(code) : '';
    s1.push([l, lv, col, bayOf(col), code, p ? p.spec || '' : '', p ? p.name : '', p ? 'Line ' + p.line : '', info.adopted ? '📌 แอดมินตัดสิน (ยึดครั้งที่ ' + info.adopted[0] + ')' : stLbl[info.status] || info.status,
      la ? Number(la.qty) : '', partUnit(p) || '', info.rounds.length].concat([].concat.apply([], RN.map(function (_, k) {
        var r = info.rounds[k]; if (!r) return ['', '', '', '', '', ''];
        var c = stkSplitCalc(r.calc); return [Number(r.qty), c.boxes, c.per, c.rem, r.calc || '', r.by || ''];
      })))
      .concat([la ? la.by : '', la ? String(la.at).replace('T', ' ').slice(0, 16) : ''])
      .concat(haveKd ? [kq, la && kq !== '' ? Number(la.qty) - kq : '', kh] : [])
      .concat([[la ? la.note || '' : '', info.adopted ? 'ยอดนี้อ้างอิงจากการตัดสินใจของแอดมิน: ยึดครั้งที่ ' + info.adopted[0] + ' · ตัดสินใจโดย ' + (info.adopted[1] || '-') + (info.adopted[2] ? ' · ' + String(info.adopted[2]).replace('T', ' ').slice(0, 16) : '') : ''].filter(String).join(' | '), info.rounds.some(function (r) { return r.photo; }) ? 'มี' : ''])
      .concat(RN.map(function (_, k) { // ลิงก์รูปแยกตามครั้งที่นับ (ครั้งที่ 1, 2, ...)
        var r = info.rounds[k], ps = r && links[l + '|' + r.round];
        return ps && ps.length ? stkPhotoCell(ps[0], 'ดูรูป ครั้งที่ ' + r.round + (ps.length > 1 ? ' (' + ps.length + ' รูป)' : '')) : '';
      })));
  });
  var s2 = [['Location', 'ครั้งที่', 'รหัส Part', 'Specification', 'ยอดนับ', 'หน่วย', 'กล่อง', 'Packing std (ชิ้น/กล่อง)', 'เศษ', 'วิธีคำนวณ', 'คนนับ', 'เวลา', 'หมายเหตุ', 'รูป', 'ลิงก์รูป 1', 'ลิงก์รูป 2', 'ลิงก์รูป 3', 'สถานะส่ง']];
  stkRowsOf(STK.sid).concat(STKQ.filter(function (op) { return op.sid === STK.sid; }).map(function (op) { return { loc: op.item.loc, round: '', code: op.item.code, qty: op.item.qty, calc: op.item.calc, by: op.by, at: op.at, note: op.item.note, photo: (op.item.photos || []).length, pending: 1 }; }))
    .slice().sort(function (a, b) { return a.loc.localeCompare(b.loc) || (a.round || 99) - (b.round || 99); })
    .forEach(function (r) { var c = stkSplitCalc(r.calc), p = byLoc[r.loc]; s2.push([r.loc, r.round || '(รอส่ง)', r.code, p ? p.spec || '' : '', Number(r.qty), partUnit(p) || '', c.boxes, c.per, c.rem, r.calc || '', r.by, String(r.at).replace('T', ' ').slice(0, 16), r.note || '', r.photo ? r.photo + ' รูป' : ''].concat([0, 1, 2].map(function (k) { var ps = links[r.loc + '|' + r.round]; return stkPhotoCell(ps && ps[k], 'รูป ' + (k + 1)); })).concat([r.pending ? 'รอส่ง' : ''])); });
  var people = {}; stkRowsOf(STK.sid).forEach(function (r) { people[r.by] = (people[r.by] || 0) + 1; });
  var s3 = [['หัวข้อ', 'ค่า'], ['รอบนับ', sess.title + ' (' + sess.id + ')'], ['สถานะรอบ', sess.status === 'closed' ? 'ปิดแล้ว' : 'เปิดอยู่'], ['ช่องทั้งหมด', ALL_LOCS.length],
    ['นับแล้ว', st.done], ['ยืนยันแล้ว (ตรงกัน)', st.ok], ['นับ 1 ครั้ง', st.one], ['ยอดไม่ตรงกัน', st.diff], ['ยังไม่นับ', st.none]]
    .concat(Object.keys(people).map(function (k) { return ['จำนวนครั้งที่นับ · ' + k, people[k]]; }))
    .concat([['Export เมื่อ', nowLocal().replace('T', ' ').slice(0, 16)], ['Export โดย', userName()], ['ยอด Kingdee', haveKd ? 'ณ ' + (KD.snap || '-') + ' (ช่องคลัง Kingdee = Location ไม่มี H9- · คลัง ' + KD_H9_WHS.join(' / ') + ')' : 'ไม่ได้โหลด']]);
  downloadBlob('H9-stockcount-' + sess.id + '-' + nowLocal().slice(0, 10) + '.xlsx', xlsxBlob([
    { name: 'รายช่อง', rows: s1, widths: [12, 6, 6, 6, 14, 16, 30, 8, 22, 12, 7, 10].concat(rW).concat([12, 16]).concat(haveKd ? [14, 14] : []).concat([20, 7]).concat(RN.map(function () { return 18; })) },
    { name: 'ทุกครั้งที่นับ', rows: s2, widths: [12, 8, 14, 16, 10, 7, 8, 12, 8, 14, 12, 16, 20, 8, 10, 10, 10, 9] },
    { name: 'สรุป', rows: s3, widths: [28, 40] }]));
  toast('ดาวน์โหลด Excel แล้ว');
}
function stkStats(map) {
  var s = { none: 0, one: 0, ok: 0, diff: 0, done: 0 };
  ALL_LOCS.forEach(function (l) {
    var st = (map[l] && map[l].status) || 'none';
    s[st]++; if (st !== 'none') s.done++;
  });
  return s;
}

function setStockSessions(list) {
  STK_SESS = list || []; jset('h9pl_stksess', STK_SESS);
  if (stkCurSess()) return;
  STK.sid = STK_SESS.length ? STK_SESS[0].id : '';
  STKS.draft = null; STKS.unlockLoc = ''; STKS.photos = null; STKS.at = 0; stkFormClear();
  saveStk();
}

function loadStockSessions() {
  if (!apiUrl()) return Promise.resolve(STK_SESS);
  STKS.loading = true; STKS.err = '';
  return api('getStockSessions').then(function (list) {
    STKS.loading = false; setStockSessions(list);
    if (STK.sid) syncStockCounts().catch(function () {});
    return STK_SESS;
  }, function (e) {
    STKS.loading = false; STKS.err = e.message || String(e);
    return STK_SESS;
  });
}

function syncStockCounts() {
  var sid = STK.sid;
  if (!sid || !apiUrl()) return Promise.resolve();
  if (STKS.busy) {
    if (STKS.busySid === sid) return STKS.busy;
    return STKS.busy.then(function () { if (STK.sid === sid) return syncStockCounts(); });
  }
  function next() {
    var op = STKQ.find(function (item) { return !item.sessionDeleted; });
    if (!op) return Promise.resolve();
    var sendItem = STKS.noSync ? op.item : Object.assign({}, op.item, { noRows: 1 }); // รุ่นใหม่ไม่ต้องให้เซิร์ฟเวอร์ส่งผลนับทั้งหมดกลับมา
    return api('addStockCount', op.by, op.sid, sendItem).then(function (res) {
      STKQ.splice(STKQ.indexOf(op), 1); jset('h9pl_stockq', STKQ);
      if (res && res.rows) setStkRows(op.sid, res.rows);
      if (res && res.photoErr) toast('⚠️ ' + res.photoErr, 5000);
      return next();
    }, function (e) {
      if (/^STK_DUP:/.test(e.message || '')) { // เซิร์ฟเวอร์ปฏิเสธ: คนนี้นับช่องนี้ไปแล้ว → ทิ้งรายการซ้ำออกจากคิว
        STKQ.splice(STKQ.indexOf(op), 1); jset('h9pl_stockq', STKQ);
        toast('⛔ ไม่บันทึกซ้ำ: ' + e.message.replace(/^STK_DUP:/, ''), 5000);
        return next();
      }
      if (e.message !== STK_DELETED_MSG) throw e;
      STKQ.forEach(function (item) { if (item.sid === op.sid) item.sessionDeleted = true; });
      jset('h9pl_stockq', STKQ);
      toast('รอบ ' + op.sid + ' ถูกลบแล้ว รายการที่ยังไม่ส่งถูกเก็บไว้ในเครื่อง', 5000);
      return next();
    });
  }
  STKS.busySid = sid;
  var queued = STKQ.length;
  var hadCache = store('h9pl_stkrows_' + sid) !== null;
  STKS.busy = next().then(function () { return stkFetch(sid, queued !== STKQ.length); }).then(function (got) {
    STKS.busy = null;
    var before = JSON.stringify(stkRowsOf(sid)) + JSON.stringify(STKS.adopt[sid] || {});
    if (got && !got.same) {
      setStkRows(sid, got.rows || []);
      if (got.adopt) { STKS.adopt[sid] = got.adopt; jset('h9pl_stkadopt_' + sid, got.adopt); }
    }
    var changedNow = before !== JSON.stringify(stkRowsOf(sid)) + JSON.stringify(STKS.adopt[sid] || {});
    STKS.idle = changedNow ? 0 : (STKS.idle || 0) + 1;
    if (STK.sid !== sid) return;
    var hadError = STKS.err;
    STKS.err = ''; STKS.at = Date.now();
    if (S.tab === 'stock' && $('modal').classList.contains('hidden') &&
        (changedNow ||
          (STKS.view === 'progress' && (!hadCache || hadError || queued !== STKQ.length)))) renderStock();
  }, function (e) {
    STKS.busy = null;
    if (e.message === STK_DELETED_MSG) {
      setStockSessions(STK_SESS.filter(function (session) { return session.id !== sid; }));
      renderStockIfActive();
      return syncStockCounts();
    }
    if (S.tab === 'stock' && STK.sid === sid) {
      var msg = e.network && STKS.view !== 'progress' ? '' : (e.message || String(e));
      var changed = STKS.err !== msg;
      STKS.err = msg;
      if (changed && STKS.view === 'progress') renderStock();
    }
  });
  return STKS.busy;
}
// ดึงข้อมูลผลนับ: รุ่นใหม่ใช้ getStockSync (ถามด้วยเลขเวอร์ชัน — ไม่มีอะไรเปลี่ยนเซิร์ฟเวอร์ตอบทันทีไม่ต้องอ่านชีท)
// เซิร์ฟเวอร์รุ่นเก่า (ไม่รู้จักคำสั่ง) → กลับไปใช้ getStockCounts + getStockAdopts แบบเดิม
function stkFetch(sid, force) {
  if (!STKS.ver) STKS.ver = {};
  if (STKS.noSync) return stkFetchOld(sid);
  return api('getStockSync', sid, force ? '' : (STKS.ver[sid] || '')).then(function (d) {
    if (!d) return null;
    if (d.same) return { same: true };
    if (d.sessions && d.sessions.length) {
      var sb = JSON.stringify(STK_SESS);
      if (sb !== JSON.stringify(d.sessions)) { setStockSessions(d.sessions); if (STK.sid !== sid) renderStockIfActive(); }
    }
    if (d.deleted) { STKS.ver[sid] = ''; throw new Error(STK_DELETED_MSG); }
    STKS.ver[sid] = d.ver || '';
    return d;
  }, function (e) {
    if (/ไม่รู้จักคำสั่ง/.test(e.message || '')) { STKS.noSync = true; return stkFetchOld(sid); }
    throw e;
  });
}
function stkFetchOld(sid) {
  return api('getStockCounts', sid).then(function (rows) {
    return api('getStockAdopts', sid).then(function (a) { return { rows: rows, adopt: a || {} }; }, function () { return { rows: rows }; });
  });
}
// ความถี่: หน้าดูภาพรวม 6 วิ · หน้านับ 10 วิ · ไม่มีอะไรเปลี่ยนติดกันหลายรอบ → ค่อยๆ ห่างขึ้นถึง 30 วิ
// (คน 60 คนพร้อมกัน → คำขอส่วนใหญ่ได้ {same:true} จากแคช ไม่กดดันชีท) · ทุก 60 วิบังคับโหลดเต็มเพื่อยืนยัน
function stkSyncInterval() {
  var base = STKS.view === 'progress' ? 6000 : 10000;
  return Math.min(30000, base + Math.max(0, (STKS.idle || 0) - 2) * 3000);
}
STKS.lastTry = 0;
setInterval(function () {
  if (!(S.tab === 'stock' && !document.hidden && STK.sid && $('modal').classList.contains('hidden'))) return;
  if (STKS.busy || Date.now() - STKS.lastTry < stkSyncInterval()) return;
  STKS.lastTry = Date.now();
  if (STKS.ver && Date.now() - (STKS.fullAt || 0) > 60000) { STKS.fullAt = Date.now(); STKS.ver[STK.sid] = ''; }
  syncStockCounts().catch(function () {});
}, 2500);

// 📥 โอนยอดนับสต๊อกเข้าผัง (แอดมิน) · ทุกช่องที่มีการนับในรอบ · ใช้ครั้งที่ยึด ไม่งั้นครั้งล่าสุด
// ยอดคงเหลือของช่อง = ยอดที่นับ · Part ที่นับเจอต่างจากผัง → เปลี่ยน Part ในผัง (Part เคยอยู่ช่องอื่น → ช่องเดิมว่าง) · ดูตัวอย่างก่อนยืนยัน
function openStockTransfer(sess) {
  if (!apiUrl()) { toast('ยังไม่ได้เชื่อมเซิร์ฟเวอร์'); return; }
  if (!userName()) { toast('กรุณาใส่ชื่อก่อน'); return; }
  if (STKQ.length) toast('⚠ มีผลนับในเครื่องที่ยังไม่ได้ส่ง ' + STKQ.length + ' รายการ — ซิงค์ก่อนโอนจะครบกว่า', 4000);
  var base = {}; PARTS.forEach(function (p) { if (p.loc0 && !p.isNew) base[p.loc0] = p.code; });
  openModal('<h3>📥 โอนยอดนับเข้าผัง</h3>' +
    '<p class="small"><b>' + esc(sess.title || sess.id) + '</b> · ทุกช่องที่มีการนับ · ใช้ยอด<b>ครั้งที่แอดมินยึด</b> ถ้าไม่มีใช้<b>ครั้งล่าสุด</b><br>' +
    'ยอดคงเหลือของช่องในผัง = ยอดที่นับ · ถ้านับเจอ Part ต่างจากผัง จะ<b>เปลี่ยน Part ในผัง</b>ให้ (ถ้า Part นั้นเคยอยู่ช่องอื่น ช่องเดิมจะว่าง) · บันทึกใน Log ตรวจย้อนหลังได้</p>' +
    '<div id="xfPrev" class="small muted">กำลังตรวจ…</div>' +
    (adminPin() ? '' : '<label class="small muted">🔒 รหัสแอดมิน (รหัสตั้งค่า)</label><input id="xfPin" class="ed-note" type="password" inputmode="numeric" autocomplete="off" placeholder="รหัสตั้งค่า">') +
    '<div class="actions"><button type="button" class="btn primary" id="xfOk">ดูตัวอย่าง</button><button type="button" class="btn" id="mCancel">ยกเลิก</button></div>');
  $('mCancel').onclick = closeModal;
  var stage = 0;
  function pin() { return adminPin() || ($('xfPin') ? $('xfPin').value.trim() : ''); }
  function run() {
    var p = pin(); if (!p) { $('xfPrev').textContent = 'ใส่รหัสแอดมินแล้วกดดูตัวอย่าง'; if ($('xfPin')) $('xfPin').focus(); return; }
    var b = $('xfOk'), apply = stage === 1; b.disabled = true; b.textContent = apply ? 'กำลังโอน…' : 'กำลังตรวจ…';
    api('transferStockToMap', p, userName(), sess.id, base, apply).then(function (res) {
      b.disabled = false;
      if (!adminPin() && $('xfPin')) setAdminPin(p);
      var list = res.locs || [], ch = list.filter(function (x) { return x.change; }), bad = list.filter(function (x) { return x.conflict; });
      if (apply) {
        if (res.assignments) setAssignRows(res.assignments);
        if (res.stock) setLocStock(res.stock);
        closeModal(); render();
        toast('โอนเข้าผังแล้ว ' + (res.stockSet || 0) + ' ช่อง · เปลี่ยน Part ' + (res.assignChanged || 0) + ' ช่อง', 4500); return;
      }
      if (!list.length) { $('xfPrev').innerHTML = '⚠ รอบนี้ยังไม่มีผลนับ'; b.textContent = 'ดูตัวอย่าง'; return; }
      $('xfPrev').innerHTML = '<b>' + list.length + ' ช่อง</b> · ต้องอัปเดต <b>' + ch.length + '</b> · ตรงกับผังแล้ว ' + (list.length - ch.length - bad.length) +
        (bad.length ? ' · <span class="xf-bad">⛔ ข้าม ' + bad.length + ' ช่อง (Part ซ้ำหลายช่อง)</span>' : '') +
        '<div class="xf-list"><table class="kd-t"><thead><tr><th>ช่อง</th><th>ครั้ง</th><th>Part</th><th>ยอด</th></tr></thead><tbody>' +
        list.map(function (x) {
          var partTxt = x.conflict ? '<span class="xf-bad">⛔ ' + esc(x.conflict) + '</span>'
            : x.code && x.code !== x.cur ? esc(x.cur || 'ว่าง') + ' → <b>' + esc(x.code) + '</b>' + (x.clear ? '<br><span class="muted">' + esc(shortLoc(x.clear)) + ' → ว่าง</span>' : '')
            : esc(x.code || x.cur || 'ว่าง');
          return '<tr' + (x.change ? '' : ' class="bad"') + '><td>' + esc(shortLoc(x.loc)) + '</td><td>' + (x.adopted ? '📌' : '') + x.round + '</td><td>' + partTxt + '</td>' +
            '<td>' + (x.oldQty != null && x.oldQty !== x.qty ? '<span class="muted">' + fmtQ(x.oldQty) + ' →</span> ' : '') + '<b>' + fmtQ(x.qty) + '</b></td></tr>';
        }).join('') + '</tbody></table></div>';
      if (!ch.length) { b.textContent = 'ดูตัวอย่าง'; return; }
      stage = 1; b.textContent = '✔ ยืนยันโอน ' + ch.length + ' ช่อง';
    }, function (e) {
      b.disabled = false; b.textContent = stage ? '✔ ยืนยันโอน' : 'ดูตัวอย่าง'; beep(false);
      if (/รหัส/.test(e.message || '')) { setAdminPin(''); $('xfPrev').innerHTML = '<span class="xf-bad">' + esc(e.message) + '</span>'; }
      else toast(e.message || String(e), 4000);
    });
  }
  $('xfOk').onclick = run;
  if (adminPin()) run();
}

// 📷 รูปประกอบการนับ (ต่อช่อง สูงสุด 3 รูป) — ย่อในเครื่องเป็น JPEG ไม่เกิน ~33 KB/รูป ก่อนส่งขึ้นชีท
function stkPhotosOf(loc) { return STKS.photos && STKS.photos.loc === loc ? STKS.photos.list : []; }
// ค่าที่กรอกในฟอร์มนับ (ยังไม่บันทึก) — เก็บไว้ให้รอดการวาดหน้าใหม่ (sync ทุก 10 วิ / ถ่ายรูป / อัปเดตแอป)
var STK_FK = ['stkQty', 'stkNote', 'stkBox', 'stkPer', 'stkRem', 'stkFound'];
try { STKS.form = JSON.parse(sessionStorage.getItem('h9pl_stkform') || 'null'); STKS.photos = JSON.parse(sessionStorage.getItem('h9pl_stkph') || 'null'); } catch (e) { /* ไม่มี */ }
function stkKeepPhotos() { try { if (STKS.photos && STKS.photos.list.length) sessionStorage.setItem('h9pl_stkph', JSON.stringify(STKS.photos)); else sessionStorage.removeItem('h9pl_stkph'); } catch (e) { /* เต็ม */ } }
function stkFormSave(extra) {
  if (!$('stkQty')) return;
  var f = { loc: STK.cur, v: {}, empty: !!(STKS.form && STKS.form.loc === STK.cur && STKS.form.empty), calc: STKS.form && STKS.form.loc === STK.cur ? STKS.form.calc || '' : '' };
  STK_FK.forEach(function (k) { f.v[k] = $(k) ? $(k).value : ''; });
  if (extra) for (var k in extra) f[k] = extra[k];
  STKS.form = f;
  try { sessionStorage.setItem('h9pl_stkform', JSON.stringify(f)); } catch (e) { /* โหมดส่วนตัว */ }
}
function stkFormClear() { STKS.form = null; try { sessionStorage.removeItem('h9pl_stkform'); sessionStorage.removeItem('h9pl_stkph'); } catch (e) { /* */ } }
// มีค่าที่กรอกค้างอยู่ → ห้ามรีโหลดหน้าเพื่ออัปเดตแอป
function stkDirty() {
  if (S.tab !== 'stock' || !$('stkQty')) return false;
  if (stkPhotosOf(STK.cur).length) return true;
  return STK_FK.some(function (k) { return $(k) && String($(k).value).trim() !== ''; });
}
document.addEventListener('input', function (e) { if (e.target && STK_FK.indexOf(e.target.id) >= 0) stkFormSave(); });
// กล้องถ่ายรูปในแอป (getUserMedia) — ใช้เมื่อ <input capture> เปิดกล้องไม่ได้ · onPhoto(File)
function openPhotoCamera(onPhoto) {
  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
    toast('เบราว์เซอร์นี้เปิดกล้องไม่ได้ (ต้องเปิดผ่าน https) — ใช้ปุ่ม "ถ่ายรูปแนบ" เลือกไฟล์แทน', 4000); return;
  }
  openModal('<h3>📸 ถ่ายรูป</h3><div class="cam-wrap" id="camWrap"><video id="pcV" playsinline muted autoplay></video></div>' +
    '<p class="center small" id="pcHint">กำลังเปิดกล้อง…</p>' +
    '<div class="actions"><button class="btn primary" id="pcShot" disabled>📸 ถ่าย</button><button class="btn" id="pcClose">ปิด</button></div>');
  var video = $('pcV'), stream = null, closed = false;
  function stop() { closed = true; if (stream) stream.getTracks().forEach(function (t) { t.stop(); }); }
  onModalClose = stop;
  $('pcClose').onclick = closeModal;
  navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1080 } }, audio: false }).then(function (st) {
    stream = st; if (closed) { stop(); return; }
    video.srcObject = st;
    return video.play().then(function () {
      $('pcHint').textContent = 'เล็งให้เห็นของชัด แล้วกด "ถ่าย"';
      $('pcShot').disabled = false;
      $('pcShot').onclick = function () {
        var c = document.createElement('canvas'); c.width = video.videoWidth; c.height = video.videoHeight;
        c.getContext('2d').drawImage(video, 0, 0, c.width, c.height);
        c.toBlob(function (b) {
          if (!b) { toast('ถ่ายรูปไม่สำเร็จ ลองใหม่'); return; }
          closeModal();
          onPhoto(new File([b], 'photo.jpg', { type: 'image/jpeg' }));
        }, 'image/jpeg', 0.9);
      };
    });
  }).catch(function (err) {
    var h = $('pcHint'); if (h) h.innerHTML = '<span class="err-text">เปิดกล้องไม่ได้: ' + esc(err && err.name === 'NotAllowedError' ? 'ยังไม่ได้อนุญาตกล้อง — เปิดสิทธิ์กล้องให้เบราว์เซอร์ในตั้งค่ามือถือ' : (err && err.message) || 'ไม่ทราบสาเหตุ') + '</span>';
  });
}

function shrinkPhoto(file) {
  return new Promise(function (ok, bad) {
    var url = URL.createObjectURL(file), img = new Image();
    img.onload = function () {
      URL.revokeObjectURL(url);
      // เก็บใน Google Drive → ละเอียดพอซูมอ่านป้าย (~1600 px) แต่ไม่เกิน ~450 KB/รูป ให้ส่งได้เร็ว
      var tries = [[1600, 0.8], [1400, 0.75], [1200, 0.7], [1000, 0.65], [800, 0.6]], c = document.createElement('canvas');
      for (var i = 0; i < tries.length; i++) {
        var k = Math.min(1, tries[i][0] / Math.max(img.width, img.height)), w = Math.round(img.width * k), h = Math.round(img.height * k);
        c.width = w; c.height = h; c.getContext('2d').drawImage(img, 0, 0, w, h);
        var d = c.toDataURL('image/jpeg', tries[i][1]);
        if (d.length < 600000) return ok(d);
      }
      bad(new Error('รูปใหญ่เกินไป'));
    };
    img.onerror = function () { URL.revokeObjectURL(url); bad(new Error('เปิดรูปไม่ได้')); };
    img.src = url;
  });
}
function openStkPhotos(loc, round, local) {
  openModal('<h3>📷 รูป ' + esc(shortLoc(loc)) + ' · ครั้งที่ ' + round + '</h3><div id="stkPhBody">' +
    (local && local.length ? local.map(function (ph) { return '<img class="stk-phbig" src="' + ph + '" alt="">'; }).join('') : '<div class="msg idle">⏳ กำลังโหลดรูป…</div>') +
    '</div><div class="actions"><button class="btn" id="stkPhClose">ปิด</button></div>');
  $('stkPhClose').onclick = closeModal;
  if (local && local.length) return;
  api('getStockPhoto', STK.sid, loc, round).then(function (list) {
    if (!$('stkPhBody')) return;
    $('stkPhBody').innerHTML = list.length ? list.map(function (x) {
      var img = x.fileId ? '<a href="https://drive.google.com/file/d/' + esc(x.fileId) + '/view" target="_blank" rel="noopener">' + imgTag(x.fileId, 1200, 'stk-phbig') + '</a>' : '<img class="stk-phbig" src="' + x.photo + '" alt="">';
      return img + '<div class="small muted center">👤 ' + esc(x.by) + ' · ' + esc(String(x.at).slice(11, 16)) + (x.fileId ? ' · แตะรูปเพื่อเปิดใน Google Drive' : '') + '</div>';
    }).join('') : '<div class="msg warn">ไม่พบรูป</div>';
  }, function (e) { if ($('stkPhBody')) $('stkPhBody').innerHTML = '<div class="msg err">โหลดรูปไม่ได้: ' + esc(e.network ? 'เชื่อมต่อไม่สำเร็จ' : e.message) + '</div>'; });
}
// กติกา: ครั้งที่ 2 ขึ้นไปต้องเป็นคนละคนกับคนที่เคยนับช่องนี้แล้ว (บล็อก ไม่มีให้ยืนยันข้าม)
function stkMyRound(loc) {
  var me = userName().toLowerCase(), info = stkByLoc()[loc];
  if (!me || !info) return null;
  return info.rounds.filter(function (r) { return String(r.by || '').trim().toLowerCase() === me; })[0] || null;
}
function stkSaveCount(loc, qty, calc, note, pack) {
  var mine = stkMyRound(loc);
  if (mine) { toast('⛔ คุณเป็นคนนับช่อง ' + shortLoc(loc) + ' ครั้งที่ ' + mine.round + ' แล้ว — ครั้งถัดไปต้องเป็นคนละคน', 4000); return; }
  if (!STK.sid) { toast('กรุณาสร้างหรือเลือกรอบนับสต๊อกก่อน', 2500); return; }
  var sess = stkCurSess();
  if (sess && sess.status === 'closed') { toast('รอบนับสต๊อกนี้ปิดแล้ว', 2500); return; }
  var p = byLoc[loc];
  var photos = stkPhotosOf(loc).slice();
  pack = pack || {};
  var fp = pack && pack.found ? (byCode[pack.found] || { code: pack.found, spec: '' }) : null; // Part ที่เจอจริงไม่ตรงทะเบียน
  if (fp) p = fp;
  if (pack && pack.empty) p = null; // เลือก "ช่องว่าง" → ไม่ผูกรหัส Part
  var op = { sid: STK.sid, by: userName(), at: nowLocal(), item: { loc: loc, code: p ? p.code : '', spec: p ? p.spec || '' : '', unit: partUnit(p), qty: qty, calc: calc || '', note: note || '', photos: photos,
    boxes: pack.boxes || '', perBox: pack.perBox || '', remainder: pack.remainder || '' } };
  STKS.photos = null; stkFormClear();
  if (apiUrl()) {
    STKQ.push(op); jset('h9pl_stockq', STKQ);
    syncStockCounts().then(function () { if (S.tab === 'stock') renderStock(); }, function () {});
  } else {
    var rows = stkRowsOf(STK.sid).slice(), maxR = 0;
    rows.forEach(function (r) { if (r.loc === loc && r.round > maxR) maxR = r.round; });
    rows.push({ loc: loc, round: maxR + 1, code: op.item.code, qty: qty, calc: calc || '', by: userName(), at: op.at, note: note || '', photo: photos.length, lphotos: photos });
    setStkRows(STK.sid, rows);
  }
  beep(true);
  if (STK.auto) {
    var walk = stkWalkOrder(), idx = walk.indexOf(loc);
    STK.cur = walk[(idx + 1) % walk.length];
  }
  STKS.draft = null;
  saveStk(); renderStock();
  toast('บันทึก ' + shortLoc(loc) + ' = ' + fmtQ(qty));
}

function openNewStockSession() {
  openModal('<h3>➕ สร้างรอบนับสต๊อกใหม่</h3>' +
    '<label class="small muted">ชื่อรอบนับสต๊อก *</label><input id="stkTitle" class="ed-note" type="text" maxlength="80" value="นับสต๊อก ' + esc(ddmm(todayYmd())) + '">' +
    '<label class="small muted">หมายเหตุ (ถ้ามี)</label><input id="stkSNote" class="ed-note" type="text" maxlength="200" placeholder="เช่น นับประจำเดือน / ตรวจซ้ำ">' +
    '<div class="small" style="margin-top:6px">ผู้สร้าง: <b>👤 ' + esc(userName()) + '</b></div>' +
    '<div class="actions"><button class="btn" id="stkSNo">ยกเลิก</button><button class="btn primary" id="stkSOk">✅ สร้างรอบ</button></div>');
  setTimeout(function () { if ($('stkTitle')) $('stkTitle').select(); }, 50);
  $('stkSNo').onclick = closeModal;
  $('stkSOk').onclick = function () {
    var title = $('stkTitle').value.trim(), note = $('stkSNote').value.trim();
    if (!title) { toast('กรุณาใส่ชื่อรอบนับสต๊อก'); return; }
    if (!apiUrl()) {
      var id = 'LOCAL-' + Date.now();
      STK_SESS.unshift({ id: id, title: title, status: 'open', by: userName(), at: nowLocal(), note: note });
      jset('h9pl_stksess', STK_SESS); STK.sid = id; saveStk(); closeModal(); renderStock(); return;
    }
    $('stkSOk').disabled = true; $('stkSOk').textContent = 'กำลังสร้าง…';
    api('createStockSession', userName(), title, note).then(function (res) {
      STK_SESS = res.sessions || STK_SESS; jset('h9pl_stksess', STK_SESS);
      if (res.session) STK.sid = res.session.id;
      saveStk(); closeModal(); syncStockCounts().then(renderStock, renderStock);
    }, function (e) { $('stkSOk').disabled = false; $('stkSOk').textContent = '✅ สร้างรอบ'; toast(e.message, 3500); });
  };
}

function openDeleteStockSession(sess) {
  openModal('<h3>ลบรอบนับสต๊อก</h3><p><b>' + esc(sess.title) + '</b> (' + esc(sess.id) + ')</p>' +
    '<p class="small muted">รอบนี้จะหายจากรายการในแอป ประวัติการนับและรูปแนบจะยังเก็บไว้</p>' +
    '<form id="stkDeleteForm"><label for="stkDeletePin">รหัสผู้ดูแล</label>' +
    '<input id="stkDeletePin" class="pin-in" type="password" inputmode="numeric" autocomplete="off" maxlength="12" required>' +
    '<p class="small center" id="stkDeleteError" role="alert" style="color:var(--red)"></p>' +
    '<div class="actions"><button type="button" class="btn" id="stkDeleteCancel">ยกเลิก</button>' +
    '<button type="submit" class="btn danger" id="stkDeleteConfirm">ยืนยันลบรอบ</button></div></form>');
  var form = $('stkDeleteForm'), input = $('stkDeletePin'), submit = $('stkDeleteConfirm');
  var msg = $('stkDeleteError');
  input.focus();
  $('stkDeleteCancel').onclick = closeModal;
  form.onsubmit = function (e) {
    e.preventDefault();
    var pin = input.value.trim();
    if (!pin || submit.disabled) return;
    submit.disabled = true; msg.textContent = '';
    var request = apiUrl() ? api('deleteStockSession', pin, userName(), sess.id) : verifyPin(pin).then(function (ok) {
      if (!ok) throw new Error('รหัสตั้งค่าไม่ถูกต้อง');
      if (sess.id.indexOf('LOCAL-') !== 0) throw new Error('ต้องเชื่อมต่อ Google Sheet เพื่อจัดการรอบนี้');
      return STK_SESS.filter(function (s) { return s.id !== sess.id; });
    });
    request.then(function (list) {
      setStockSessions(list);
      if ($('stkDeleteForm') === form) closeModal();
      renderStockIfActive();
      syncStockCounts();
      toast('ลบรอบ ' + sess.title + ' แล้ว');
    }, function (err) {
      if ($('stkDeleteForm') !== form) return;
      submit.disabled = false;
      msg.textContent = err.message;
      input.select();
    });
  };
}

function stkColorKey(info) {
  if (!info || !info.rounds || !info.rounds.length) return '';
  if (info.status === 'ok') return 'ok';
  var n = info.rounds.length;
  return n === 1 ? 'r1' : n === 2 ? 'r2' : n === 3 ? 'r3' : 'r4';
}
function stkHasNote(info) { return !!(info && info.rounds && info.rounds.some(function (r) { return r.note && String(r.note).trim(); })); }
function stkRackHtml(map) {
  return rackFramed(function (lv, c, loc) {
    var info = map[loc], k = stkColorKey(info), n = info && info.rounds ? info.rounds.length : 0;
    return { cls: (k ? 'stk-' + k : '') + (STK.cur === loc ? ' on' : '') + (stkHasNote(info) ? ' has-note' : ''), attr: ' data-stk="' + esc(loc) + '"', html: n ? String(n) : '' };
  }, { cls: 'ck stk-rk', clickable: true });
}

function stkScan(text) {
  var t = String(text || '').trim(); if (!t) return 'err';
  var nl = normLoc(t);
  if (nl && ALL_LOCS.indexOf(nl) >= 0) {
    STK.cur = nl; STKS.draft = null; saveStk(); beep(true);
    if (S.tab === 'stock' && $('modal').classList.contains('hidden')) renderStock();
    return 'ok';
  }
  var wq = parseWarehouseQr(t);
  var r = resolveScan(wq ? wq.code : t);
  if (!r || !r.parts.length) {
    beep(false); toast('ไม่พบรหัสนี้ในระบบ: ' + t, 3000);
    return 'err';
  }
  var p = r.parts.filter(function (x) { return x.loc === STK.cur; })[0] || r.parts.filter(function (x) { return x.loc; })[0] || r.parts[0];
  if (!p.loc) { beep(false); toast(p.code + ' ยังรอจัดพื้นที่ (ไม่มีช่อง)', 3000); return 'err'; }
  if (r.parts.filter(function (x) { return x.loc; }).length > 1 && p.loc !== STK.cur) {
    toast('พบ ' + p.code + ' อยู่หลายช่อง — เปิด ' + shortLoc(p.loc), 2500);
  }
  var sameSlot = STK.cur === p.loc;
  STK.cur = p.loc; saveStk();
  if (wq && wq.qty && !isNaN(Number(wq.qty))) {
    var key = qrKey(t), cont = sameSlot && STKS.draft && STKS.draft.loc === p.loc;
    if (cont && (STKS.draft.seen || []).indexOf(key) >= 0) {   // ป้ายกล่องนี้สแกนไปแล้วในช่องนี้
      beep(false);
      qrDupAsk(wq, p.code + ' · ' + shortLoc(p.loc), function () { stkAddBox(p, wq, key, true); });
      return 'err';
    }
    stkAddBox(p, wq, key, cont);
  } else if (!sameSlot) {
    STKS.draft = null;
  }
  beep(true);
  if (S.tab === 'stock' && $('modal').classList.contains('hidden')) renderStock();
  return 'ok';
}


// บวกยอดจากป้ายกล่อง Warehouse เข้ายอดนับของช่อง (จำป้ายที่สแกนแล้ว เพื่อเตือน QR ซ้ำ)
function stkAddBox(p, wq, key, cont) {
  var d = cont && STKS.draft && STKS.draft.loc === p.loc ? STKS.draft : null;
  var newQ = Math.round(((d ? Number(d.qty || 0) : 0) + Number(wq.qty)) * 1000) / 1000;
  var calc = (d && d.calc ? d.calc + '+' : '') + wq.qty;
  STKS.draft = { loc: p.loc, qty: String(newQ), calc: calc, seen: (d && d.seen || []).concat([key]) };
  if (STKS.form && STKS.form.loc === p.loc && STKS.form.v) { STKS.form.v.stkQty = String(newQ); STKS.form.v.stkNote = calc; STKS.form.empty = false; }
  saveStk(); toast('+' + wq.qty + ' จากป้ายกล่อง → รวม ' + fmtQ(newQ));
  if (S.tab === 'stock' && $('modal').classList.contains('hidden')) renderStock();
}

function stockSessionSelect() {
  if (!STK_SESS.length) return '<span class="small muted">ยังไม่มีรอบนับสต๊อก</span>';
  return '<select id="stkSessSel" aria-label="เลือกรอบนับสต๊อก">' + STK_SESS.map(function (s) {
    return '<option value="' + esc(s.id) + '"' + (s.id === STK.sid ? ' selected' : '') + '>' +
      (s.status === 'closed' ? '🔒 ' : '📋 ') + esc(s.title) + ' (' + esc(s.id) + ')</option>';
  }).join('') + '</select>';
}

function renderStockIfActive() { if (S.tab === 'stock') renderStock(); }

function bindStockHeader() {
  Array.prototype.forEach.call(document.querySelectorAll('[data-stkview]'), function (b) {
    b.onclick = function () {
      var view = b.getAttribute('data-stkview');
      if (STKS.view === view) return;
      STKS.view = view; saveView(); renderStock();
      if (view === 'progress') syncStockCounts();
    };
  });
  if ($('stkSessSel')) $('stkSessSel').onchange = function () {
    STK.sid = this.value; STKS.draft = null; STKS.unlockLoc = ''; STKS.err = ''; STKS.at = 0;
    saveStk(); renderStock();
    syncStockCounts().then(renderStockIfActive);
  };
  $('stkSync').onclick = function () { loadStockSessions().then(syncStockCounts).then(renderStockIfActive); };
}

// ประมาณการเวลาจบจากความเร็วปัจจุบัน โดยหักเวลาพัก/นอกเวลางาน
// เวลางาน (แก้ได้): "08:00-12:00,13:00-17:00" = พักเที่ยง 12:00-13:00 · เก็บในเครื่อง
var ETA_WORK_KEY = 'stk_work_hours', ETA_WORK_DEF = '08:00-12:00,13:00-17:00';
function etaWorkStr() { try { return localStorage.getItem(ETA_WORK_KEY) || ETA_WORK_DEF; } catch (e) { return ETA_WORK_DEF; } }
function etaWorkSpans(str) {
  var out = [];
  String(str || '').split(',').forEach(function (p) {
    var m = p.trim().match(/^(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})$/);
    if (m) { var a = +m[1] * 60 + +m[2], b = +m[3] * 60 + +m[4]; if (b > a) out.push([a, b]); }
  });
  return out.length ? out : [[0, 1440]];
}
function etaIsWork(t, spans) { var d = new Date(t), m = d.getHours() * 60 + d.getMinutes(); return spans.some(function (s) { return m >= s[0] && m < s[1]; }); }
// นาทีทำงานระหว่าง a..b
function etaWorkMin(a, b, spans) { var n = 0; for (var t = a - a % 60000; t < b && n < 100000; t += 60000) if (etaIsWork(t, spans)) n++; return n; }
// เดินหน้า (dir 1) / ถอยหลัง (dir -1) จาก t ไปให้ครบ mins นาทีทำงาน
function etaWalk(t, mins, dir, spans) { t = t - t % 60000; var guard = 0; while (mins > 0 && guard++ < 525600) { if (dir < 0) t -= 60000; if (etaIsWork(t, spans)) mins--; if (dir > 0) t += 60000; } return t; }
function etaCalc(times, remaining) {
  var now = Date.now(), spans = etaWorkSpans(etaWorkStr());
  var t = times.filter(function (x) { return x && !isNaN(x) && x <= now + 60000; }).sort(function (a, b) { return a - b; });
  if (!remaining) return { done: true };
  if (t.length < 2) return null;
  var from60 = etaWalk(now, 60, -1, spans), recent = t.filter(function (x) { return x >= from60; }), rate; // ชิ้น/ชม.ทำงาน
  if (recent.length >= 3) rate = recent.length;
  else { var wm = Math.max(etaWorkMin(t[0], now, spans), 10); rate = t.length / (wm / 60); }
  if (!(rate > 0)) return null;
  var need = Math.ceil(remaining / rate * 60);
  return { rate: rate, at: etaWalk(now, need, 1, spans), recent: recent.length >= 3, workMin: need };
}
function etaText(e, what, unit) {
  unit = unit || 'ช่อง';
  if (!e) return '<span class="muted">⏱ ' + what + ': ข้อมูลยังไม่พอประมาณเวลาจบ</span>';
  if (e.done) return '✅ ' + what + ': ครบแล้ว';
  var d = new Date(e.at), now = new Date(), z = function (n) { return ('0' + n).slice(-2); };
  var mins = e.workMin, dur = mins >= 60 ? Math.floor(mins / 60) + ' ชม. ' + (mins % 60) + ' นาที' : mins + ' นาที';
  var same = d.toDateString() === now.toDateString();
  var TH = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  return '⏱ ' + what + ' คาดว่าจบ <b>' + (same ? '' : d.getDate() + ' ' + TH[d.getMonth()] + ' ') + z(d.getHours()) + ':' + z(d.getMinutes()) + '</b> (เหลือเวลางาน ~' + dur + ')' +
    ' <span class="small muted">· ความเร็ว ' + (Math.round(e.rate * 10) / 10) + ' ' + unit + '/ชม.' + (e.recent ? ' (60 นาทีทำงานล่าสุด)' : ' (เฉลี่ยตั้งแต่เริ่ม)') + '</span>';
}
function etaWorkHtml() {
  return '<button type="button" class="linkbtn small eta-work" data-etawork="1">🕘 เวลางาน ' + esc(etaWorkStr().replace(/,/g, ', ')) + ' (หักเวลาพัก/นอกเวลา) · แตะเพื่อแก้</button>';
}
// แตะลิงก์เวลางาน → หน้าต่างแก้ (ผูกที่ document ครั้งเดียว ใช้ได้แม้หน้าถูกวาดใหม่)
document.addEventListener('click', function (e) {
  var t = e.target && e.target.closest && e.target.closest('[data-etawork]');
  if (t) { e.preventDefault(); etaEditWork(); }
});
function etaEditWork() {
  var cur = etaWorkSpans(etaWorkStr());
  function hm(m) { return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + m % 60).slice(-2); }
  function row(sp) { return '<div class="eta-wrow"><input type="time" class="eta-a" value="' + hm(sp[0]) + '"> – <input type="time" class="eta-b" value="' + hm(sp[1]) + '"> <button type="button" class="btn small eta-del">✕</button></div>'; }
  openModal('<h3>🕘 เวลางาน</h3><p class="small muted">ใส่ช่วงเวลาที่ทำงาน ช่วงที่อยู่นอกนี้ถือเป็นเวลาพัก/นอกเวลา จะไม่นับในการประมาณเวลาจบ (ตั้งค่าเฉพาะเครื่องนี้)</p>' +
    '<div id="etaRows">' + cur.map(row).join('') + '</div>' +
    '<p><button type="button" class="btn small" id="etaAdd">+ เพิ่มช่วง</button> <button type="button" class="btn small" id="etaDef">ค่าเริ่มต้น 08:00-12:00, 13:00-17:00</button></p>' +
    '<div class="actions"><button type="button" class="btn primary" id="etaOk">บันทึก</button><button type="button" class="btn" id="etaCancel">ยกเลิก</button></div>');
  var box = document.getElementById('etaRows');
  box.onclick = function (e) { if (e.target.classList.contains('eta-del')) e.target.parentNode.remove(); };
  document.getElementById('etaAdd').onclick = function () { box.insertAdjacentHTML('beforeend', row([13 * 60, 17 * 60])); };
  document.getElementById('etaDef').onclick = function () { box.innerHTML = etaWorkSpans(ETA_WORK_DEF).map(row).join(''); };
  document.getElementById('etaCancel').onclick = closeModal;
  document.getElementById('etaOk').onclick = function () {
    var parts = [], bad = false;
    Array.prototype.forEach.call(box.querySelectorAll('.eta-wrow'), function (r) {
      var x = r.querySelector('.eta-a').value, y = r.querySelector('.eta-b').value;
      if (!x || !y) return;
      if (y <= x) bad = true; else parts.push(x + '-' + y);
    });
    if (bad) { toast('เวลาสิ้นสุดต้องหลังเวลาเริ่ม', 2500); return; }
    if (!parts.length) { toast('ใส่อย่างน้อย 1 ช่วง', 2500); return; }
    parts.sort();
    try { localStorage.setItem(ETA_WORK_KEY, parts.join(',')); } catch (e2) { /* โหมดส่วนตัว */ }
    closeModal();
    toast('บันทึกเวลางานแล้ว', 1500);
    if (typeof etaRerender === 'function') etaRerender();
  };
}
function etaRerender() { renderStockIfActive(); }
// เวลาที่ใช้นับไปแล้ว: ตั้งแต่บันทึกนับครั้งแรกของรอบ → ตอนนี้ (หรือถึงครั้งล่าสุด ถ้านับครบแล้ว)
function stkElapsedHtml(times, remaining) {
  var now = Date.now(), t = times.filter(function (x) { return x && !isNaN(x) && x <= now + 60000; }).sort(function (a, b) { return a - b; });
  if (!t.length) return '';
  var a = t[0], b = remaining ? now : t[t.length - 1], spans = etaWorkSpans(etaWorkStr());
  var z = function (n) { return ('0' + n).slice(-2); };
  var dur = function (m) { m = Math.max(0, Math.round(m)); var d = Math.floor(m / 1440), h = Math.floor(m % 1440 / 60), mm = m % 60; return (d ? d + ' วัน ' : '') + (d || h ? h + ' ชม. ' : '') + mm + ' นาที'; };
  var TH = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  var ds = new Date(a), de = new Date(b);
  var st = ds.getDate() + ' ' + TH[ds.getMonth()] + ' ' + z(ds.getHours()) + ':' + z(ds.getMinutes());
  var en = (ds.toDateString() === de.toDateString() ? '' : de.getDate() + ' ' + TH[de.getMonth()] + ' ') + z(de.getHours()) + ':' + z(de.getMinutes());
  return '<div style="margin-bottom:4px">⏳ ' + (remaining ? 'ใช้เวลานับไปแล้ว' : 'ใช้เวลานับทั้งหมด') + ' <b>' + dur(etaWorkMin(a, b, spans)) + '</b> (เวลางาน)' +
    ' <span class="small muted">· เริ่ม ' + st + (remaining ? ' ถึงตอนนี้' : ' ถึง ' + en) + ' · รวมเวลาจริง ' + dur((b - a) / 60000) + '</span></div>';
}
// ความคืบหน้าแยกตามครั้งที่นับ: นับ 1 และนับ 2 คิดจากทุกช่อง · นับ 3 คิดจากช่องที่นับ 1 กับ 2 ไม่ตรงกัน
// นับตามลำดับครั้งที่เหลืออยู่จริง (เลขรอบอาจข้ามได้ถ้ามีการลบ) → ตรงกับตัวเลขบนผัง
function stkPasses(map) {
  var N = ALL_LOCS.length, passes = [
    { label: 'นับ 1', scope: 'ทุกช่อง', done: 0, total: N },
    { label: 'นับ 2', scope: 'ทุกช่อง', done: 0, total: N },
    { label: 'นับ 3', scope: 'ช่องที่นับ 1 กับ 2 ไม่ตรงกัน', done: 0, total: 0, ng: 0 }
  ];
  ALL_LOCS.forEach(function (loc) {
    var rounds = map[loc] ? map[loc].rounds : [], first = rounds[0], second = rounds[1];
    if (!first) return;
    passes[0].done++;
    if (!second) return;
    passes[1].done++;
    if (stkSameQty(first, second)) return;
    passes[2].total++;
    if (rounds.length >= 3) { passes[2].done++; if (map[loc].status !== 'ok') passes[2].ng++; }
  });
  return passes;
}
function stockProgressHtml() {
  var map = stkByLoc(), stats = stkStats(map);
  var passes = stkPasses(map);
  var queued = STKQ.filter(function (op) { return op.sid === STK.sid; }).length;
  if (apiUrl() && !store('h9pl_stkrows_' + STK.sid) && !queued) {
    return '<div class="msg idle">' + (STKS.err ? 'ยังไม่มีผลนับที่บันทึกไว้ในเครื่อง' : 'กำลังโหลดผลนับ…') + '</div>';
  }
  var t1 = [], tAll = [], tp = function (a) { return a ? new Date(String(a).replace(' ', 'T')).getTime() : 0; };
  ALL_LOCS.forEach(function (loc) { map[loc].rounds.forEach(function (r) { var t = tp(r.at); tAll.push(t); if (Number(r.round) === 1) t1.push(t); }); });
  var N = ALL_LOCS.length, remAll = (N - passes[0].done) + (N - passes[1].done) + (passes[2].total - passes[2].done);
  var etaHtml = '<div class="ck-prog stk-eta">' + stkElapsedHtml(tAll, remAll) + '<div>' + etaText(etaCalc(t1, N - passes[0].done), 'นับ 1 ครบทุกช่อง') + '</div>' +
    '<div style="margin-top:4px">' + etaText(etaCalc(tAll, remAll), 'ทั้งหมด (นับ 1 + นับ 2 + นับ 3)', 'ครั้ง') + '</div>' +
    '<div class="small muted">ประมาณจากความเร็วการนับตอนนี้ หักเวลาพัก/นอกเวลางานแล้ว — ถ้าเปลี่ยนจำนวนคน เวลาจะเปลี่ยนตาม</div>' + etaWorkHtml() + '</div>';
  return '<div class="ck-prog"><div class="ck-nums"><span>นับอย่างน้อย 1 ครั้ง <b>' + stats.done + '/' + ALL_LOCS.length +
    ' ช่อง</b></span><span>ยืนยันยอดแล้ว <b>' + stats.ok + '</b> ช่อง</span></div>' +
    (queued ? '<div class="small muted">รวมรายการในเครื่องที่รอส่ง ' + queued + ' รายการ</div>' : '') +
    '</div>' +
    etaHtml +
    passes.map(function (p) {
      var pct = p.total ? Math.floor(p.done / p.total * 100) : 0; // ปัดลง → 100% เมื่อครบจริงเท่านั้น
      return '<div class="ck-prog stk-progress-pass"><b>' + p.label + '</b> <span class="small muted">' + p.scope + '</span>' +
        '<b class="stk-pct" style="float:right;font-size:1.15em;color:' + (p.total && p.done >= p.total ? '#1e8e3e' : 'var(--primary,#1f5fbf)') + '">' + (p.total ? pct + '%' : '–') + '</b>' +
        '<progress aria-label="ความคืบหน้า' + p.label + '" aria-valuetext="' + p.done + ' จาก ' + p.total + ' ช่อง" value="' + p.done + '" max="' + (p.total || 1) + '"></progress>' +
        '<div class="ck-nums"><span>นับแล้ว <b>' + p.done + '/' + p.total + '</b> ช่อง</span><span>รอนับ <b>' + (p.total - p.done) + '</b> ช่อง</span></div></div>';
    }).join('') + stkPeopleHtml(map) + stkNoPhotoHtml(map);
}
// ช่อง/ครั้งที่ที่บันทึกโดยไม่มีรูปแนบ → แตะเพื่อไปที่ช่องนั้น
function stkNoPhotoHtml(map) {
  var list = [];
  ALL_LOCS.forEach(function (loc) {
    (map[loc] ? map[loc].rounds : []).forEach(function (r) { if (!r.photo) list.push({ loc: loc, round: r.round || '', by: r.by || '', at: String(r.at || ''), pending: r.pending }); });
  });
  var head = '<div class="ck-prog stk-nophoto"><b>📷 บันทึกโดยไม่มีรูปแนบ</b> <span class="small muted">' + list.length + ' รายการ</span>';
  if (!list.length) return head + '<div class="small muted">ทุกครั้งที่นับมีรูปแนบครบ ✅</div></div>';
  return head + '<table class="stk-ptable"><thead><tr><th>ช่อง</th><th>ครั้งที่</th><th>คนนับ</th><th>เวลา</th></tr></thead><tbody>' +
    list.map(function (x) {
      return '<tr><td><button type="button" class="linkbtn" data-stknp="' + esc(x.loc) + '">📍 ' + esc(shortLoc(x.loc)) + '</button></td><td>' + (x.round || 'รอส่ง') + '</td><td>' + esc(x.by) + '</td><td class="small muted">' + esc(x.at.replace('T', ' ').slice(11, 16)) + '</td></tr>';
    }).join('') + '</tbody></table></div>';
}
// ใครนับไปแล้วกี่ช่อง แยกตามครั้งที่นับ (ครั้งที่ 1 / 2 / 3+)
function stkPeopleHtml(map) {
  var P = {};
  ALL_LOCS.forEach(function (loc) {
    (map[loc] ? map[loc].rounds : []).forEach(function (r) {
      var name = String(r.by || '').trim() || '(ไม่ระบุชื่อ)', k = name.toLowerCase();
      var o = P[k] || (P[k] = { name: name, r1: 0, r2: 0, r3: 0, locs: {}, last: '' });
      var n = map[loc].rounds.indexOf(r) + 1; if (n === 1) o.r1++; else if (n === 2) o.r2++; else o.r3++;
      o.locs[loc] = 1; if (String(r.at || '') > o.last) o.last = String(r.at || '');
    });
  });
  var list = Object.keys(P).map(function (k) { var o = P[k]; o.total = Object.keys(o.locs).length; return o; })
    .sort(function (a, b) { return b.total - a.total || a.name.localeCompare(b.name); });
  if (!list.length) return '';
  var me = userName().trim().toLowerCase();
  return '<div class="ck-prog stk-people"><b>👥 ใครนับไปแล้วกี่ช่อง</b>' +
    '<table class="stk-ptable"><thead><tr><th>คนนับ</th><th>ครั้งที่ 1</th><th>ครั้งที่ 2</th><th>ครั้งที่ 3+</th><th>รวม</th><th>ล่าสุด</th></tr></thead><tbody>' +
    list.map(function (o) {
      return '<tr' + (o.name.toLowerCase() === me ? ' class="me"' : '') + '><td>👤 ' + esc(o.name) + '</td><td>' + o.r1 + '</td><td>' + o.r2 + '</td><td>' + o.r3 + '</td><td><b>' + o.total + '</b></td><td class="small muted">' + esc(String(o.last).replace('T', ' ').slice(11, 16)) + '</td></tr>';
    }).join('') + '</tbody></table><div class="small muted">นับเป็นจำนวนช่อง (รวมรายการในเครื่องที่รอส่ง)</div>' +
    '<div class="actions"><button type="button" class="btn sm" id="stkAcc">📊 สรุปคนนับผิด</button> <button type="button" class="btn sm" id="stkRename">✏️ เปลี่ยนชื่อคนนับ (แอดมิน)</button></div></div>';
}
// สรุปความแม่นยำรายคน: อิงเฉพาะช่องที่ "ยืนยันตรงแล้ว" (ครั้งล่าสุดตรงกับครั้งก่อนหน้า) · ยอดถูก = ยอดที่ยืนยัน
// ทุกครั้งที่นับในช่องนั้นแล้วยอดไม่เท่ายอดถูก = นับผิด 1 ครั้ง · diff = ยอดที่นับ − ยอดถูก (ติดลบ = นับขาด)
function stkAccuracy(map) {
  var per = {}, bins = 0;
  ALL_LOCS.forEach(function (loc) {
    var info = map[loc]; if (!info || info.status !== 'ok') return;
    var rs = info.rounds.filter(function (r) { return !r.pending; }); if (rs.length < 2) rs = info.rounds;
    var ref = Number(info.latest.qty); if (isNaN(ref)) return; bins++;
    rs.forEach(function (r) {
      var n = String(r.by || '').trim() || '(ไม่ระบุชื่อ)', k = n.toLowerCase(), q = Number(r.qty); if (isNaN(q)) return;
      var o = per[k] || (per[k] = { name: n, lines: 0, wrong: 0, abs: 0, inc: [] });
      o.lines++;
      if (Math.abs(q - ref) >= 1e-6) { o.wrong++; o.abs += Math.abs(q - ref); o.inc.push({ loc: loc, round: r.round, code: r.code || (info.latest.code || ''), counted: q, right: ref, diff: q - ref }); }
    });
  });
  return { list: Object.keys(per).map(function (k) { return per[k]; }).sort(function (a, b) { return b.wrong - a.wrong || b.abs - a.abs; }), bins: bins };
}
function openStkAccuracy() {
  var A = stkAccuracy(stkByLoc());
  function f(n) { return (Math.round(n * 1000) / 1000).toLocaleString('en-US'); }
  function sg(n) { return (n > 0 ? '+' : n < 0 ? '−' : '') + f(Math.abs(n)); }
  var body = !A.list.length ? '<p class="muted">ยังไม่มีช่องที่ยืนยันตรงแล้ว จึงยังสรุปไม่ได้</p>' :
    '<table class="stk-ptable"><thead><tr><th>คนนับ</th><th>ตรวจ<br>(ครั้ง)</th><th>นับผิด<br>(ครั้ง)</th><th>ผิด %</th><th>diff รวม<br>(สัมบูรณ์)</th></tr></thead><tbody>' +
    A.list.map(function (o) {
      return '<tr><td><b>👤 ' + esc(o.name) + '</b></td><td>' + o.lines + '</td><td><b' + (o.wrong ? ' style="color:var(--red)"' : '') + '>' + o.wrong + '</b></td><td>' + (o.lines ? Math.round(o.wrong / o.lines * 1000) / 10 : 0) + '%</td><td>' + (o.wrong ? f(o.abs) : '—') + '</td></tr>' +
        (o.inc.length ? '<tr><td colspan="5" class="small"><details><summary>ดูรายการที่ผิด (' + o.inc.length + ')</summary>' +
          o.inc.map(function (i) { return '<div>• ' + esc(shortLoc(i.loc)) + ' · ครั้งที่ ' + esc(String(i.round)) + (i.code ? ' · <b>' + esc(i.code) + '</b>' : '') + ' — นับ ' + f(i.counted) + ' ถูก ' + f(i.right) + ' <b style="color:var(--red)">diff ' + sg(i.diff) + '</b></div>'; }).join('') +
          '</details></td></tr>' : '');
    }).join('') + '</tbody></table>';
  openModal('<h3>📊 สรุปความแม่นยำการนับรายคน</h3><p class="small muted">อิงจาก <b>' + A.bins + '</b> ช่องที่ยืนยันตรงแล้ว · ยอดถูก = ยอดที่ยืนยัน · diff = ยอดที่นับ − ยอดถูก (ติดลบ = นับขาด)</p>' + body +
    '<div class="actions"><button class="btn primary" id="accOk">ปิด</button></div>');
  $('accOk').onclick = closeModal;
}
// แอดมิน: แก้ชื่อคนนับที่ใส่ผิด → แทนทุกรายการ (ทุกรอบ) ในชีต + คิวรอส่งในเครื่อง
function openStkRename(names) {
  openModal('<h3>✏️ เปลี่ยนชื่อคนนับ</h3><p class="small muted">แทนชื่อเดิมด้วยชื่อใหม่ในผลนับสต๊อกและรูปทั้งหมด (ทุกรอบนับ)</p>' +
    '<label class="small muted">ชื่อเดิม (ที่ใส่ผิด)</label><select id="rnFrom" class="ed-note">' + names.map(function (n) { return '<option>' + esc(n) + '</option>'; }).join('') + '</select>' +
    '<label class="small muted">ชื่อใหม่ (ที่ถูกต้อง)</label><input id="rnTo" class="ed-note" type="text" maxlength="40" placeholder="ชื่อที่ถูกต้อง">' +
    '<label class="small muted">🔒 รหัสแอดมิน</label><input id="rnPin" class="ed-note" type="password" inputmode="numeric" autocomplete="off" value="' + esc(adminPin()) + '">' +
    '<p class="small" id="rnMsg" style="color:var(--red)"></p>' +
    '<div class="actions"><button class="btn" id="rnNo">ยกเลิก</button><button class="btn primary" id="rnOk">เปลี่ยนชื่อ</button></div>');
  $('rnNo').onclick = closeModal;
  $('rnOk').onclick = function () {
    var from = $('rnFrom').value, to = $('rnTo').value.trim(), pin = $('rnPin').value.trim(), btn = this;
    function msg(t) { $('rnMsg').textContent = t; btn.disabled = false; }
    if (to.length < 2) { msg('กรุณาใส่ชื่อใหม่'); return; }
    if (!pin) { msg('กรุณาใส่รหัสแอดมิน'); return; }
    if (!apiUrl()) { msg('ต้องต่อ Google Sheet ก่อน'); return; }
    btn.disabled = true;
    api('renameStockCounter', pin, from, to, userName()).then(function (r) {
      var k = from.trim().toLowerCase(), qn = 0;
      STKQ.forEach(function (op) { if (String(op.by || '').trim().toLowerCase() === k) { op.by = to; qn++; } });
      if (qn) jset('h9pl_stockq', STKQ);
      Object.keys(localStorage).forEach(function (key) { if (key.indexOf('h9pl_stkrows_') === 0) store(key, null); });
      closeModal();
      toast('เปลี่ยน "' + r.from + '" → "' + r.to + '" แล้ว ' + r.counts + ' รายการ' + (r.photos ? ' · รูป ' + r.photos : '') + (qn ? ' · รอส่ง ' + qn : '') +
        (r.conflicts && r.conflicts.length ? ' ⚠ ช่องที่ชื่อนี้นับซ้ำ 2 ครั้ง: ' + r.conflicts.slice(0, 5).join(', ') : ''), 7000);
      syncStockCounts().then(renderStockIfActive, renderStockIfActive);
    }, function (e) { msg(e.message); });
  };
}

function renderStock() {
  var sess = stkCurSess();
  var progress = STKS.view === 'progress';
  var tabs = '<div class="seg stk-tabs" role="group" aria-label="มุมมองนับสต๊อก">' +
    '<button type="button" class="' + (progress ? '' : 'active') + '" aria-pressed="' + !progress + '" data-stkview="count">นับสต๊อก</button>' +
    '<button type="button" class="' + (progress ? 'active' : '') + '" aria-pressed="' + progress + '" data-stkview="progress">ความคืบหน้า</button></div>';
  var refresh = '<button class="btn sm" id="stkSync" aria-label="ซิงค์">🔄</button>';
  if (progress) {
    $('main').innerHTML = tabs + '<div class="stk-sess">' + stockSessionSelect() + refresh + '</div>' +
      (STKS.err ? '<div class="msg err small" role="status">' + esc(STKS.err) + '</div>' : '') +
      (sess ? stockProgressHtml() : '');
    bindStockHeader();
    Array.prototype.forEach.call(document.querySelectorAll('[data-stknp]'), function (b) {
      b.onclick = function () { STK.cur = b.getAttribute('data-stknp'); STKS.draft = null; STKS.unlockLoc = ''; STKS.view = 'count'; saveStk(); renderStock(); window.scrollTo(0, 0); };
    });
    if ($('stkAcc')) $('stkAcc').onclick = openStkAccuracy;
    if ($('stkRename')) $('stkRename').onclick = function () {
      var seen = {}, names = [], mp = stkByLoc();
      ALL_LOCS.forEach(function (l) { (mp[l] ? mp[l].rounds : []).forEach(function (r) { var n = String(r.by || '').trim(); if (n && !seen[n.toLowerCase()]) { seen[n.toLowerCase()] = 1; names.push(n); } }); });
      if (!names.length) { toast('ยังไม่มีชื่อคนนับในรอบนี้'); return; }
      openStkRename(names.sort());
    };
    return;
  }
  if (!STK.cur || ALL_LOCS.indexOf(STK.cur) < 0) STK.cur = ALL_LOCS[0];
  var map = stkByLoc(), st = stkStats(map), N = ALL_LOCS.length || 1, pct = Math.round(st.done * 100 / N);
  var qCount = STKQ.filter(function (x) { return x.sid === STK.sid; }).length;
  var f = STK.f || 'none';
  // Part ที่นับ ≠ Part ที่ลงทะเบียนไว้กับช่อง (หรือช่องว่างแต่นับเจอ Part)
  var mism = {}, nMism = 0;
  ALL_LOCS.forEach(function (l) {
    var lp = byLoc[l], reg = lp ? String(lp.code || '').toUpperCase() : '', bad = [];
    ((map[l] && map[l].rounds) || []).forEach(function (r) {
      var c = String(r.code || '').trim().toUpperCase();
      if (c && c !== reg && bad.indexOf(c) < 0) bad.push(c);
      else if (!c && reg && Number(r.qty) === 0 && bad.indexOf('(ช่องว่าง)') < 0) bad.push('(ช่องว่าง)');
    });
    if (bad.length) { mism[l] = bad; nMism++; }
  });
  var list = ALL_LOCS.filter(function (l) {
    var s = (map[l] && map[l].status) || 'none';
    return f === 'all' || (f === 'mism' ? !!mism[l] : s === f);
  });

  var sessBar = '<div class="stk-sess">' +
    stockSessionSelect() + '<button class="btn sm primary" id="stkNewS">➕ รอบใหม่</button>' + refresh +
    (sess ? '<button class="btn sm" id="stkToggleS">' + (sess.status === 'closed' ? '🔓 เปิดรอบ' : '🔒 ปิดรอบ') + '</button>' : '') +
    (sess ? '<button class="btn sm primary stk-xlsx" aria-label="Export Excel">⬇️ Export Excel</button>' : '') +
    (sess ? '<button type="button" class="btn sm" id="stkTv">📺 โหมดทีวี</button>' : '') +
    (sess ? '<button type="button" class="btn sm" id="stkXfer">📥 โอนยอดเข้าผัง</button>' : '') +
    (sess ? '<button type="button" class="btn sm danger" id="stkDeleteS">ลบรอบ</button>' : '') +
  '</div>';

  if (!sess) {
    $('main').innerHTML = tabs + sessBar +
      '<div class="msg idle">กด <b>➕ รอบใหม่</b> เพื่อเปิดรอบนับสต๊อก (นับหลายเครื่องพร้อมกันได้ และนับซ้ำครั้งที่ 2, 3, 4 เพื่อยืนยันได้)</div>';
    $('stkNewS').onclick = openNewStockSession;
    bindStockHeader();
    return;
  }

  var cur = STK.cur, p = byLoc[cur], info = map[cur] || { rounds: [], status: 'none', latest: null };
  var rounds = info.rounds, nextRound = rounds.length + 1, closed = sess.status === 'closed';
  var draft = STKS.draft && STKS.draft.loc === cur ? STKS.draft : null;
  var unlocked = STKS.unlockLoc === cur;
  var lockForm = !closed && info.status === 'ok' && !unlocked;

  var verdictHtml = '';
  if (info.adopted) verdictHtml = '<div class="stk-verdict ok">📌 แอดมินยึดยอดครั้งที่ ' + info.adopted[0] + ' = <b>' + fmtQ(info.latest.qty) + '</b> (โดย ' + esc(info.adopted[1] || '-') + ') (จบงานช่องนี้)</div>';
  else if (info.status === 'ok') verdictHtml = '<div class="stk-verdict ok">✅ ยอดตรงกันแล้ว = <b>' + fmtQ(info.latest.qty) + '</b> (จบงานช่องนี้)</div>';
  else if (info.status === 'diff') verdictHtml = '<div class="stk-verdict diff">⚠️ รอบที่ 1–' + rounds.length + ' ยอดยังไม่ตรงกัน — กรุณานับครั้งที่ ' + nextRound + ' เพื่อยืนยัน</div>';
  else if (info.status === 'one') verdictHtml = '<div class="stk-verdict one">⚠️ ช่องนี้มีคนนับรอบที่ 1 แล้ว (โดย <b>' + esc(rounds[0].by) + '</b>) — หากต้องการนับรอบที่ 2 กรอกยอดด้านล่าง</div>';

  if (adminPin() && rounds.length && info.status !== 'ok') verdictHtml += '<div class="small muted">👁 โหมดผู้ดูแล (ใส่รหัสตั้งค่าแล้ว) — เห็นยอดของทุกคน</div>';
  var mineR = !closed && info.status !== 'ok' ? stkMyRound(cur) : null;
  if (mineR) verdictHtml += '<div class="stk-verdict diff">⛔ คุณ (<b>' + esc(userName()) + '</b>) เป็นคนนับครั้งที่ ' + mineR.round + ' แล้ว — ครั้งที่ ' + nextRound + ' ต้องเป็น<b>คนละคน</b> ให้คนอื่นมานับ</div>';
  var roundsHtml = rounds.length ? '<div class="stk-rounds">' + rounds.map(function (r) {
    var showQ = stkCanShowQty(info, r);
    var rCls = r.round === 1 ? '' : r.round === 2 ? ' r2' : r.round === 3 ? ' r3' : ' r4';
    return '<div class="stk-r"><span class="stk-rn' + rCls + '">ครั้งที่ ' + r.round + '</span>' +
      (showQ
        ? '<span class="stk-rq">' + fmtQ(r.qty) + (partUnit(p) ? ' <small>' + esc(partUnit(p)) + '</small>' : '') + '</span>' + (r.calc ? '<span class="small muted">(' + esc(r.calc) + ')</span>' : '') + (r.note ? '<span class="small muted">· ' + esc(r.note) + '</span>' : '')
        : '<span class="small muted">🔒 ซ่อนยอด (Blind)</span>') +
      (r.photo ? '<button type="button" class="stk-ph" data-stkph="' + r.round + '" aria-label="ดูรูป">📷' + (r.photo > 1 ? r.photo : '') + '</button>' : '') +
      '<span class="stk-rm">👤 ' + esc(r.by) + (r.pending ? ' ⏳' : '') + '<br>' + esc(String(r.at).slice(11, 16)) + '</span>' +
      (!closed && (adminPin() || !apiUrl()) ? '<button type="button" class="stk-ph" data-stkadopt="' + r.round + '" aria-label="ยึดยอดนี้">' + (info.adopted && info.adopted[0] === r.round ? '📌✓' : '📌') + '</button>' : '') +
      (!closed ? '<button type="button" class="stk-del" data-stkdel="' + r.round + '" data-stkp="' + (r.pending ? '1' : '') + '" aria-label="ลบ">🗑</button>' : '') +
      '</div>';
  }).join('') + '</div>' : '';

  var formHtml = '';
  if (closed) {
    formHtml = '<div class="msg warn small">🔒 รอบนับสต๊อกนี้ปิดแล้ว — กด <b>🔓 เปิดรอบ</b> ด้านบนหากต้องการนับเพิ่ม</div>';
  } else if (lockForm) {
    formHtml = '<div class="actions"><button class="btn sm" id="stkUnlock">🔓 นับซ้ำเพิ่มเติม (กรณีพิเศษ)</button></div>';
  } else {
    var un = partUnit(p), unT = un ? (UNIT_TH[un] || un) : 'ชิ้น';
    formHtml = '<div class="small"><b>📝 บันทึกการนับ ครั้งที่ ' + nextRound + '</b>' + (un ? ' · หน่วย <span class="stk-unit">' + esc(unitLbl(un)) + '</span> <span class="muted">จาก Kingdee</span>' : '') + '</div>' +
      '<div class="stk-inrow">' +
        '<input id="stkQty" class="stk-qty" type="number" inputmode="decimal" min="0" step="any" placeholder="0" value="' + esc(draft ? draft.qty : '') + '">' +
        '<button type="button" class="stk-zero" id="stkZero">0 (หมด)</button>' +
      '</div>' +
      '<button type="button" class="btn sm stk-emptybtn" id="stkEmpty" aria-pressed="false">⬜ ช่องว่าง — ไม่มีพาร์ทในช่องนี้</button>' +
      '<div class="stk-calc">' +
        '<input id="stkBox" type="number" inputmode="numeric" min="0" placeholder="กล่อง">' +
        '<span>×</span>' +
        '<input id="stkPer" type="number" inputmode="decimal" min="0" placeholder="' + esc(unT) + '/กล่อง">' +
        '<span>+</span>' +
        '<input id="stkRem" type="number" inputmode="decimal" min="0" placeholder="เศษ">' +
      '</div>' +
      '<input id="stkNote" class="ed-note" type="text" maxlength="200" placeholder="หมายเหตุ (ถ้ามี)" value="' + esc(draft && draft.calc ? draft.calc : '') + '">' +
      '<input id="stkFound" class="ed-note" type="text" maxlength="40" autocapitalize="characters" spellcheck="false" placeholder="🔀 Part ในช่องไม่ใช่ ' + esc(byLoc[cur] ? byLoc[cur].code : 'ช่องว่าง') + '? พิมพ์รหัส/Spec ที่เจอจริง (ถ้าตรงไม่ต้องใส่)">' +
      '<div class="stk-photos">' + stkPhotosOf(cur).map(function (ph, i) { return '<div class="stk-thumb"><img src="' + ph + '" alt=""><button type="button" data-stkphx="' + i + '" aria-label="ลบรูป">✕</button></div>'; }).join('') +
        (stkPhotosOf(cur).length < 3 ? '<label class="stk-camb">📷 ถ่ายรูปแนบ' + (stkPhotosOf(cur).length ? ' (' + stkPhotosOf(cur).length + '/3)' : '') + '<input type="file" id="stkPhotoIn" accept="image/*" capture="environment" hidden></label><button type="button" class="stk-camb" id="stkPhotoCam">📸 เปิดกล้องถ่าย</button>' : '') + '</div>' +
      '<div class="actions"><button class="btn primary" id="stkSave">💾 บันทึกครั้งที่ ' + nextRound + '</button></div>' +
      '<label class="stk-auto"><input type="checkbox" id="stkAuto"' + (STK.auto ? ' checked' : '') + '> บันทึกแล้วไปช่องถัดไปอัตโนมัติ</label>';
  }

  var cardHtml = '<div class="stk-card">' +
    '<div class="stk-nav">' +
      '<button class="btn sm" id="stkPrev">◀ ก่อนหน้า</button>' +
      '<div class="stk-loc ' + (p ? lnCls(p) : '') + '">' + esc(shortLoc(cur)) + '</div>' +
      '<button class="btn sm" id="stkNext">ถัดไป ▶</button>' +
    '</div>' +
    '<div class="stk-part">' + (p
      ? '<div><b>' + esc(p.code) + '</b>' + (p.spec ? ' <span class="muted">(' + esc(p.spec) + ')</span>' : '') + ' · <span class="tag ' + lnCls(p) + '">Line ' + esc(p.line) + '</span></div><div class="small">' + esc(p.name) + '</div>' +
        '<div class="stk-imgs">' + detailImgsHtml(p) + '</div>'
      : '<div class="muted">⬜ ช่องว่างในระบบ (ไม่มี Part ผูกไว้)</div>') +
    '</div>' +
    verdictHtml + roundsHtml + formHtml +
  '</div>';

  var rowStatus = { ok: '✅ ยืนยันแล้ว', diff: '⚠️ ไม่ตรง', one: 'รอนับ 2', none: '—' };
  $('main').innerHTML =
    tabs +
    '<div class="set-head"><b>📦 นับสต๊อก</b>' +
      (qCount ? '<span class="chip net">⏳ รอส่ง ' + qCount + '</span>' : (STKS.at ? '<span class="small muted">ซิงค์ ' + fmtTime(STKS.at).slice(-5) + '</span>' : '')) +
    '</div>' +
    sessBar +
    (STKS.err ? '<div class="msg err small">' + esc(STKS.err) + '</div>' : '') +
    '<div class="ck-prog"><div class="ck-bar">' +
      '<i class="ok" style="width:' + (st.ok * 100 / N) + '%"></i>' +
      '<i class="one" style="width:' + (st.one * 100 / N) + '%"></i>' +
      '<i class="ng" style="width:' + (st.diff * 100 / N) + '%"></i>' +
    '</div><div class="ck-nums"><span>นับแล้ว <b>' + st.done + '</b>/' + ALL_LOCS.length + ' (' + pct + '%)</span>' +
      '<span>✅ ' + st.ok + '</span><span>1️⃣ ' + st.one + '</span><span>⚠️ ' + st.diff + '</span><span>⬜ ' + st.none + '</span></div></div>' +
    '<div class="search ck-search"><div class="search-wrap"><input id="stkq" type="text" enterkeyhint="go" autocomplete="off" autocapitalize="characters" spellcheck="false" placeholder="สแกน Part / พิมพ์ช่อง เช่น L3-05"></div>' +
      '<button class="scan-btn" id="stkCam">📷 สแกน</button></div>' +
    '<div class="np-sug ck-sug" id="stkSug"></div>' + qrDupNote() +
    cardHtml +
    '<div class="legend"><span><i style="background:var(--green)"></i>ตรงกัน (จบ)</span><span><i style="background:var(--blue)"></i>ครั้งที่ 1</span>' +
      '<span><i style="background:#e67e22"></i>นับ 2 ไม่ตรง → รอนับ 3</span><span><i style="background:var(--red)"></i>นับ 3 แล้วยังไม่ตรง</span><span><i style="background:#8a4fd6"></i>ครั้งที่ 4+</span><span><i style="background:var(--line)"></i>ยังไม่นับ</span></div>' +
    stkRackHtml(map) +
    '<div class="filters">' +
      '<button class="fchip' + (f === 'none' ? ' active' : '') + '" data-stkf="none">⬜ ยังไม่นับ ' + st.none + '</button>' +
      '<button class="fchip' + (f === 'diff' ? ' active' : '') + '" data-stkf="diff">⚠️ ยอดไม่ตรง ' + st.diff + '</button>' +
      '<button class="fchip' + (f === 'one' ? ' active' : '') + '" data-stkf="one">1️⃣ นับ 1 ครั้ง ' + st.one + '</button>' +
      '<button class="fchip' + (f === 'ok' ? ' active' : '') + '" data-stkf="ok">✅ ยืนยันแล้ว ' + st.ok + '</button>' +
      '<button class="fchip' + (f === 'mism' ? ' active' : '') + '" data-stkf="mism">🔀 Part ไม่ตรงทะเบียน ' + nMism + '</button>' +
      '<button class="fchip' + (f === 'all' ? ' active' : '') + '" data-stkf="all">ทั้งหมด</button>' +
    '</div>' +
    '<div id="stkList">' + (list.length ? list.slice(0, 150).map(function (l) {
      var lp = byLoc[l], li = map[l] || { rounds: [], status: 'none', latest: null }, ck = stkColorKey(li);
      // รายการนี้ไม่แสดงยอดนับ (Blind count) · บอกแค่ว่านับครั้งไหนไปแล้ว
      var counts = li.rounds.length ? '<span class="stk-row-counts">' + li.rounds.map(function (r, k) {
        return '<span>นับ ' + (k + 1) + ' ✓' + (r.pending ? ' · รอส่ง' : '') + '</span>';
      }).join('') + '</span>' : '';
      if (mism[l]) {
        var mp = mism[l].filter(function (c) { return c !== '(ช่องว่าง)'; }), me = mism[l].length > mp.length;
        counts += '<div class="stk-mism">🔀 ' + (mp.length ? 'นับได้ Part <b>' + mp.map(esc).join(', ') + '</b>' : '') + (me ? (mp.length ? ' · ' : '') + 'นับแล้วเป็น<b>ช่องว่าง</b>' : '') +
          ' · ไม่ตรงกับที่ลงทะเบียน' + (lp ? ' (ทะเบียน: ' + esc(lp.code) + ')' : ' (ช่องนี้ลงทะเบียนเป็นช่องว่าง)') + '</div>';
      }
      return '<button class="stk-row ' + (ck || 'none') + (mism[l] ? ' mism' : '') + '" data-stkrow="' + esc(l) + '">' +
        '<div class="l">' + esc(shortLoc(l)) + '</div>' +
        '<div class="m">' + (lp ? '<b>' + esc(lp.code) + '</b> <span class="small muted">' + esc(lp.name) + '</span>' : '<span class="muted">ช่องว่าง</span>') + counts + '</div>' +
        '<div class="r small muted">' + rowStatus[li.status] + '</div></button>';
    }).join('') : '<div class="msg idle">ไม่มีรายการ</div>') +
      (list.length > 150 ? '<div class="count">แสดง 150 รายการแรก จาก ' + list.length + '</div>' : '') + '</div>' +
    '<div class="actions"><button class="btn primary stk-xlsx">⬇️ Export Excel</button></div>';

  bindStockHeader();
  $('stkNewS').onclick = openNewStockSession;
  $('stkDeleteS').onclick = function () { openDeleteStockSession(sess); };
  if ($('stkXfer')) $('stkXfer').onclick = function () { openStockTransfer(sess); };
  if ($('stkTv')) $('stkTv').onclick = openTv;

  if ($('stkToggleS')) $('stkToggleS').onclick = function () {
    var act = sess.status === 'closed' ? 'reopenStockSession' : 'closeStockSession';
    if (!confirm((sess.status === 'closed' ? 'เปิดรอบ "' : 'ปิดรอบ "') + sess.title + '"?')) return;
    if (!apiUrl()) { sess.status = sess.status === 'closed' ? 'open' : 'closed'; jset('h9pl_stksess', STK_SESS); renderStock(); return; }
    api(act, userName(), sess.id).then(function (list) { STK_SESS = list || STK_SESS; jset('h9pl_stksess', STK_SESS); renderStock(); }, function (e) { toast(e.message, 3500); });
  };

  var walk = stkWalkOrder(), wi = walk.indexOf(cur);
  $('stkPrev').onclick = function () { STK.cur = walk[(wi - 1 + walk.length) % walk.length]; STKS.draft = null; STKS.unlockLoc = ''; saveStk(); renderStock(); };
  $('stkNext').onclick = function () { STK.cur = walk[(wi + 1) % walk.length]; STKS.draft = null; STKS.unlockLoc = ''; saveStk(); renderStock(); };

  if ($('stkUnlock')) $('stkUnlock').onclick = function () { STKS.unlockLoc = cur; renderStock(); };

  Array.prototype.forEach.call(document.querySelectorAll('[data-stkph]'), function (b) {
    b.onclick = function () { var rnd = +b.getAttribute('data-stkph'), r = rounds.filter(function (x) { return x.round === rnd; })[0]; openStkPhotos(cur, rnd, r && r.lphotos); };
  });
  Array.prototype.forEach.call(document.querySelectorAll('[data-stkadopt]'), function (b) {
    b.onclick = function () {
      var rnd = Number(b.getAttribute('data-stkadopt')), cancel = !!(info.adopted && info.adopted[0] === rnd);
      if (!apiUrl() || !adminPin()) { toast('ต้องใส่รหัสแอดมินใน ⚙ ตั้งค่า และเชื่อมเซิร์ฟเวอร์'); return; }
      var rec = rounds.filter(function (x) { return x.round === rnd; })[0], sid = STK.sid;
      openModal('<h3>📌 ' + (cancel ? 'ยกเลิกการยึดยอด' : 'ยืนยันยึดยอดครั้งที่ ' + rnd) + '</h3>' +
        '<p><b>' + esc(shortLoc(cur)) + '</b>' + (rec ? '<br>ครั้งที่ ' + rnd + ' = <b>' + fmtQ(rec.qty) + '</b> (นับโดย ' + esc(rec.by) + ')' : '') + '</p>' +
        '<p class="small muted">' + (cancel ? 'กลับไปใช้การตัดสินแบบปกติ (เทียบกันเอง)' : 'ใช้ยอดนี้เป็นยอดจริงของช่อง แล้วถือว่า <b>จบ (สีเขียว)</b> · บันทึกว่าตัดสินโดย <b>' + esc(userName()) + '</b>') + '</p>' +
        '<div class="actions"><button type="button" class="btn primary" id="adOk">' + (cancel ? 'ยืนยันยกเลิก' : '✔ ยืนยัน ยึดยอดนี้') + '</button><button type="button" class="btn" id="mCancel">ยกเลิก</button></div>');
      $('mCancel').onclick = closeModal;
      $('adOk').onclick = function () {
        this.disabled = true;
        api('setStockAdopt', adminPin(), userName(), sid, cur, cancel ? 0 : rnd).then(function (a) {
          STKS.adopt[sid] = a || {}; jset('h9pl_stkadopt_' + sid, STKS.adopt[sid]); closeModal(); renderStock(); toast(cancel ? 'ยกเลิกการยึดยอดแล้ว' : 'ยึดยอดครั้งที่ ' + rnd + ' แล้ว');
        }, function (e) { $('adOk').disabled = false; beep(false); toast(e.message || String(e), 3500); });
      };
    };
  });
  Array.prototype.forEach.call(document.querySelectorAll('[data-stkdel]'), function (b) {
    b.onclick = function () {
      var rnd = Number(b.getAttribute('data-stkdel')), isPend = b.getAttribute('data-stkp') === '1';
      var rec = rounds.filter(function (x) { return x.round === rnd; })[0];
      var who = rec && rec.by !== userName() ? ' (โดย ' + rec.by + ')' : '';
      if (!confirm('ลบยอดครั้งที่ ' + rnd + ' ของ ' + shortLoc(cur) + who + '?')) return;
      if (isPend) {
        var idx = -1;
        for (var i = STKQ.length - 1; i >= 0; i--) { if (STKQ[i].sid === STK.sid && STKQ[i].item.loc === cur) { idx = i; break; } }
        if (idx >= 0) { STKQ.splice(idx, 1); jset('h9pl_stockq', STKQ); }
        STKS.unlockLoc = ''; renderStock(); toast('ลบรายการรอส่งแล้ว'); return;
      }
      if (!apiUrl()) {
        setStkRows(STK.sid, stkRowsOf(STK.sid).filter(function (x) { return !(x.loc === cur && x.round === rnd); }));
        STKS.unlockLoc = ''; renderStock(); toast('ลบยอดครั้งที่ ' + rnd + ' แล้ว'); return;
      }
      b.disabled = true;
      api('deleteStockCount', userName(), STK.sid, cur, rnd).then(function (res) {
        if (res && res.rows) setStkRows(STK.sid, res.rows);
        STKS.unlockLoc = ''; renderStock(); toast('ลบยอดครั้งที่ ' + rnd + ' แล้ว');
      }, function (e) { b.disabled = false; toast(e.network ? 'ต้องต่อเน็ตเพื่อลบรายการที่ส่งขึ้น Sheet แล้ว' : e.message, 3500); });
    };
  });

  if (!closed && !lockForm) {
    var calcFormula = '';
    function recalc() {
      var bx = Number($('stkBox').value), pr = Number($('stkPer').value), rm = Number($('stkRem').value);
      if (!bx && !pr && !rm) return;
      var tot = (bx || 0) * (pr || 0) + (rm || 0);
      $('stkQty').value = Math.round(tot * 1000) / 1000;
      calcFormula = (bx && pr ? bx + '×' + pr : '') + (rm ? (bx && pr ? '+' : '') + rm : '');
      stkFormSave({ calc: calcFormula });
    }
    ['stkBox', 'stkPer', 'stkRem'].forEach(function (id) { $(id).oninput = recalc; });
    var emptySlot = false;
    function setEmpty(on) {
      emptySlot = on; var b = $('stkEmpty'); if (!b) return;
      b.classList.toggle('active', on); b.setAttribute('aria-pressed', on ? 'true' : 'false');
      b.textContent = on ? '✅ เลือกแล้ว: ช่องว่าง (กดอีกครั้งเพื่อยกเลิก)' : '⬜ ช่องว่าง — ไม่มีพาร์ทในช่องนี้';
      if (on) { $('stkQty').value = '0'; $('stkBox').value = $('stkPer').value = $('stkRem').value = ''; calcFormula = ''; if ($('stkFound')) $('stkFound').value = ''; }
      stkFormSave({ empty: on, calc: calcFormula });
    }
    $('stkZero').onclick = function () { $('stkQty').value = '0'; $('stkBox').value = $('stkPer').value = $('stkRem').value = ''; calcFormula = ''; stkFormSave({ calc: '' }); };
    // คืนค่าที่กรอกค้างไว้ของช่องนี้ (หลังหน้าถูกวาดใหม่) · ย้ายไปช่องอื่น → ทิ้ง
    if (STKS.form && STKS.form.loc === cur) { var sf = STKS.form; STK_FK.forEach(function (k) { if ($(k) && sf.v && sf.v[k] != null) $(k).value = sf.v[k]; }); calcFormula = sf.calc || ''; if (sf.empty) setEmpty(true); }
    else if (STKS.form) stkFormClear();
    $('stkEmpty').onclick = function () { setEmpty(!emptySlot); };
    ['stkQty', 'stkBox', 'stkPer', 'stkRem', 'stkFound'].forEach(function (id) { if ($(id)) $(id).addEventListener('input', function () { if (emptySlot && !(id === 'stkQty' && this.value === '0')) setEmpty(false); }); });
    $('stkAuto').onchange = function () { STK.auto = this.checked; saveStk(); };
    $('stkSave').onclick = function () {
      if (this.disabled) return;
      var raw = $('stkQty').value.trim();
      if (raw === '' || isNaN(Number(raw)) || Number(raw) < 0) { toast('กรุณาใส่จำนวนที่นับได้', 2500); $('stkQty').focus(); return; }
      if (stkMyRound(cur)) { stkSaveCount(cur, Number(raw), '', ''); return; } // แสดงข้อความบล็อก (คนเดิมนับซ้ำไม่ได้)
      if (!stkPhotosOf(cur).length) { toast('📷 ต้องถ่ายรูปแนบอย่างน้อย 1 รูปก่อนบันทึก', 3000); var pc = $('stkPhotoCam'); if (pc) pc.focus(); return; }
      STKS.unlockLoc = '';
      this.disabled = true; // กันกดซ้ำรัวๆ
      var bx = Number($('stkBox').value) || '', pr = Number($('stkPer').value) || '', rm = Number($('stkRem').value) || '';
      var f = (bx && pr ? bx + '×' + pr : '') + (rm ? (bx && pr ? '+' : '') + rm : '');
      // Part ที่เจอจริง (ถ้าไม่ตรงกับที่ลงทะเบียน) → รับรหัส Part / Spec / QR คลัง แล้วแปลงเป็นรหัส Part
      var fr = $('stkFound') ? $('stkFound').value.trim() : '', found = '';
      if (fr) {
        var wq = parseWarehouseQr(fr), rs = resolveScan(wq ? wq.code : fr);
        found = rs && rs.parts && rs.parts.length ? rs.parts[0].code : (wq ? wq.code : fr).toUpperCase();
        if (byLoc[cur] && found === byLoc[cur].code) found = '';
      }
      if (emptySlot) { // ช่องว่าง: ยอด 0 ไม่ผูกรหัส Part · ใส่หมายเหตุให้รู้
        var nt = $('stkNote').value.trim();
        stkSaveCount(cur, 0, '', nt ? 'ช่องว่าง · ' + nt : 'ช่องว่าง (ไม่มีพาร์ท)', { empty: true });
        return;
      }
      stkSaveCount(cur, Number(raw), f || calcFormula || (draft && draft.calc) || '', $('stkNote').value.trim(), { boxes: bx, perBox: pr, remainder: rm, found: found });
    };
    $('stkQty').onkeydown = function (e) { if (e.key === 'Enter') { e.preventDefault(); $('stkSave').click(); } };
    var FK = ['stkQty', 'stkNote', 'stkBox', 'stkPer', 'stkRem', 'stkFound'];
    var keepForm = function () { var f = {}; FK.forEach(function (k) { f[k] = $(k) ? $(k).value : ''; }); return f; },
      putForm = function (f) { FK.forEach(function (k) { if ($(k)) $(k).value = f[k]; }); };
    function addStkPhoto(f) {
      var kept = keepForm(); if (!f) return;
      toast('กำลังย่อรูป…', 1200);
      shrinkPhoto(f).then(function (d) {
        if (!STKS.photos || STKS.photos.loc !== cur) STKS.photos = { loc: cur, list: [] };
        STKS.photos.list.push(d); stkKeepPhotos(); renderStock(); putForm(kept);
      }, function (e) { toast('แนบรูปไม่ได้: ' + e.message, 3000); });
    }
    // Android บางรุ่น/บางเบราว์เซอร์ไม่เปิดกล้องจาก <input capture> (ให้เลือกไฟล์อย่างเดียว) → เปิดกล้องในแอปเองด้วย getUserMedia
    if ($('stkPhotoCam')) $('stkPhotoCam').onclick = function () { var kept = keepForm(); openPhotoCamera(function (f) { renderStock(); putForm(kept); addStkPhoto(f); }); };
    if ($('stkPhotoIn')) $('stkPhotoIn').onchange = function () {
      var f = this.files && this.files[0], kept = keepForm(); if (!f) return;
      toast('กำลังย่อรูป…', 1200);
      shrinkPhoto(f).then(function (d) {
        if (!STKS.photos || STKS.photos.loc !== cur) STKS.photos = { loc: cur, list: [] };
        STKS.photos.list.push(d); stkKeepPhotos(); renderStock(); putForm(kept);
      }, function (e) { toast('แนบรูปไม่ได้: ' + e.message, 3000); });
    };
    Array.prototype.forEach.call(document.querySelectorAll('[data-stkphx]'), function (b) {
      b.onclick = function () { var kept = keepForm(); STKS.photos.list.splice(+b.getAttribute('data-stkphx'), 1); stkKeepPhotos(); renderStock(); putForm(kept); };
    });
  }

  var sq = $('stkq');
  sq.onkeydown = function (e) {
    if (e.key !== 'Enter') return;
    e.preventDefault(); var v = sq.value.trim(); if (!v) return;
    sq.value = ''; $('stkSug').innerHTML = ''; stkScan(v);
  };
  sq.oninput = function () {
    var v = sq.value, box = $('stkSug'), html = '';
    var locs = suggestLocs(v);
    if (locs.length && /^\s*(H9-?)?L\d/i.test(v)) {
      html = locs.map(function (l) { var o = byLoc[l]; return '<button type="button" class="sug" data-stks="' + l + '"><b>' + esc(shortLoc(l)) + '</b> ' + (o ? '<span class="small muted">' + esc(o.code) + ' · ' + esc(o.name) + '</span>' : '<span class="small">⬜ ว่าง</span>') + '</button>'; }).join('');
    } else {
      html = suggestCheckParts(v).filter(function (r) { return r.p && r.p.loc; }).map(function (r) {
        return '<button type="button" class="sug" data-stks="' + esc(r.p.loc) + '"><b>' + esc(shortLoc(r.p.loc)) + '</b> · ' + esc(r.code) + '<div class="small muted">' + esc(r.name) + '</div></button>';
      }).join('');
    }
    box.innerHTML = html;
    Array.prototype.forEach.call(box.querySelectorAll('[data-stks]'), function (b) {
      b.onclick = function () { box.innerHTML = ''; sq.value = ''; stkScan(b.getAttribute('data-stks')); };
    });
  };
  $('stkCam').onclick = function () {
    openCameraScanner(function (txt) { stkScan(txt); }, { title: 'สแกนช่อง / ป้าย Part เพื่อนับสต๊อก' });
  };
  Array.prototype.forEach.call(document.querySelectorAll('.rk.stk-rk .rk-bay:not(.empty)'), function (bayEl) {
    bayEl.onclick = function (e) {
      var cell = e.target.closest && e.target.closest('[data-stk]') || bayEl.querySelector('[data-stk]');
      if (!cell) return;
      var m = cell.getAttribute('data-stk').match(/^H9-L(\d+)-(\d+)$/);
      if (m) openStockBay(+m[1] >= 5 ? 'back' : 'front', Math.ceil(+m[2] / RK_W));
    };
  });
  function openStockBay(side, bay) {
    var lvs = LV_LIST.filter(function (l) { return side === 'back' ? l >= 5 : l <= 4; });
    var c1 = (bay - 1) * RK_W + 1, c2 = bay * RK_W;
    var hasBack = LV_LIST.some(function (l) { return l >= 5 && (LEVELS[l] || 0) >= c1; });
    var curMap = stkByLoc();
    var cells = lvs.map(function (lv) {
      var row = '';
      for (var c = c1; c <= c2; c++) {
        if (c > (LEVELS[lv] || 0)) { row += '<div class="stk-bay-void"></div>'; continue; }
        var loc = 'H9-L' + lv + '-' + ('0' + c).slice(-2);
        var info = curMap[loc], ck = stkColorKey(info), n = info && info.rounds ? info.rounds.length : 0, lp = byLoc[loc];
        row += '<button type="button" class="stk-bay-cell' + (ck ? ' ' + ck : '') + (STK.cur === loc ? ' cur' : '') + (stkHasNote(info) ? ' has-note' : '') + '" data-stkbay="' + esc(loc) + '">' +
          '<b>L' + lv + '-' + ('0' + c).slice(-2) + '</b>' +
          '<small>' + (n ? (info.status === 'ok' ? '✅ ' : '') + n + ' ครั้ง' : (lp ? esc(lp.code) : 'ว่าง')) + '</small>' +
        '</button>';
      }
      return row;
    }).join('');
    openModal(
      '<h3>📦 ล็อก ' + bay + ' (' + (side === 'back' ? 'แถวหลัง L5–L8' : 'แถวหน้า L1–L4') + ' · ช่อง ' + ('0' + c1).slice(-2) + '–' + ('0' + c2).slice(-2) + ')</h3>' +
      (hasBack ? '<div class="seg" style="margin-top:6px"><button type="button" id="sbFront" class="' + (side === 'front' ? 'active' : '') + '">แถวหน้า (L1–L4)</button><button type="button" id="sbBack" class="' + (side === 'back' ? 'active' : '') + '">แถวหลัง (L5–L8)</button></div>' : '') +
      '<div class="stk-bay-grid">' + cells + '</div>' +
      '<div class="actions"><button class="btn" id="sbClose">ปิด</button></div>'
    );
    $('sbClose').onclick = closeModal;
    if ($('sbFront')) $('sbFront').onclick = function () { openStockBay('front', bay); };
    if ($('sbBack')) $('sbBack').onclick = function () { openStockBay('back', bay); };
    Array.prototype.forEach.call(document.querySelectorAll('[data-stkbay]'), function (btn) {
      btn.onclick = function () {
        STK.cur = btn.getAttribute('data-stkbay'); STKS.draft = null; STKS.unlockLoc = '';
        saveStk(); closeModal(); renderStock(); window.scrollTo({ top: 0, behavior: 'smooth' });
      };
    });
  }
  Array.prototype.forEach.call(document.querySelectorAll('[data-stkrow]'), function (b) {
    b.onclick = function () { STK.cur = b.getAttribute('data-stkrow'); STKS.draft = null; saveStk(); renderStock(); window.scrollTo({ top: 0, behavior: 'smooth' }); };
  });
  Array.prototype.forEach.call(document.querySelectorAll('[data-stkf]'), function (b) {
    b.onclick = function () { STK.f = b.getAttribute('data-stkf'); saveStk(); renderStock(); };
  });
  Array.prototype.forEach.call(document.querySelectorAll('.stk-xlsx'), function (btn) {
    btn.onclick = function () {   // ดึงยอดนับ + ยอด Kingdee ล่าสุดก่อน แล้วค่อย Export
      var setDis = function (v) { Array.prototype.forEach.call(document.querySelectorAll('.stk-xlsx'), function (x) { x.disabled = v; }); };
      setDis(true); toast('กำลังดึงยอดนับ + ยอด Kingdee ล่าสุดก่อน Export…', 2000);
      Promise.all([
        syncStockCounts().catch(function () {}).then(function () { return stkPhotoLinks().catch(function () { return {}; }); }),
        loadKd(true).catch(function () {})
      ]).then(function (res) { var links = res[0]; try { exportStockXlsx(links); } catch (e) { toast('Export ไม่สำเร็จ: ' + e.message, 4000); } setDis(false); });
    };
  });
}

function downloadCsv(name, rows) {
  var csv = '\ufeff' + rows.map(function (r) { return r.map(function (v) { v = String(v == null ? '' : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(','); }).join('\r\n');
  var a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
  a.download = name; document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); document.body.removeChild(a); }, 1000);
}

// ลิงก์ตรง: index.html#q=L3-05 หรือ #q=1005QT00456
var hq = decodeURIComponent((location.hash.match(/[#&]q=([^&]*)/) || [])[1] || '');
var lastView = null;
try { lastView = JSON.parse(sessionStorage.getItem('h9pl_view') || 'null'); } catch (e) { lastView = null; }
if (lastView && lastView.stk) STKS.view = lastView.stk;
if (/#boardtv/.test(location.hash)) bdTvOn(false);
else if (/#board/.test(location.hash)) setTab('board');
else if (!hq && lastView && lastView.tab && lastView.tab !== 'search' && !/[?&]tv=1/.test(location.search)) setTab(lastView.tab); else render();
if (hq) handleScan(hq, 'link');
window.addEventListener('hashchange', function () {
  var q = (location.hash.match(/[#&]q=([^&]*)/) || [])[1];
  if (q) { closeModal(); handleScan(decodeURIComponent(q), 'link'); }
  else if (/#boardtv/.test(location.hash) && !BD.tv) { closeModal(); bdTvOn(false); }
  else if (/#board/.test(location.hash) && S.tab !== 'board') { closeModal(); setTab('board'); }
});
document.addEventListener('visibilitychange', function () { if (!document.hidden) { checkUpdate(); syncAssignments().catch(function () {}); } });
syncAssignments(true).catch(function () { /* ออฟไลน์ → ใช้ข้อมูลที่เก็บในเครื่อง */ });
window.addEventListener('online', function () { updateNet(); if (PKQ.length) syncPicks().catch(function () {}); if (STKQ.length) syncStockCounts().catch(function () {}); syncAssignments(true).catch(function () {}); if (S.tab === 'settings' && $('modal').classList.contains('hidden')) renderSettings(); });
window.addEventListener('offline', function () { updateNet(); if (S.tab === 'settings' && $('modal').classList.contains('hidden')) renderSettings(); });
// Service Worker: เก็บไฟล์แอปไว้ในเครื่อง → เปิดแอปได้แม้ไม่มีเน็ต (ต้องเปิดผ่าน https หรือ localhost)
if ('serviceWorker' in navigator && /^(https:|http:\/\/localhost)/.test(location.href)) {
  window.addEventListener('load', function () {
    navigator.serviceWorker.register('sw.js').catch(function () { /* ไม่รองรับ → ใช้แบบออนไลน์ */ });
    setTimeout(function () { loadBom(); if (!DM_NAMES) loadDm(); loadWhImg().then(function () { if (S.tab === 'search') renderResults(); }, function () {}); loadWh().catch(function () {}); }, 2500); // BOM จากแอป PDA + รายชื่อ Material (เก็บไว้ใช้ตอนออฟไลน์ด้วย)
    // ตอนมีเน็ต: โหลดตัวอ่านบาร์โค้ด (zxing / jsQR / ตัวกู้ QR) เก็บไว้ล่วงหน้า → สแกนด้วยกล้องได้แม้ออฟไลน์
    setTimeout(function () {
      if (navigator.onLine === false) return;
      getDetectors().then(function (list) {
        var c = document.createElement('canvas'); c.width = c.height = 32;
        list.forEach(function (e) { try { e.detect(c).catch(function () {}); } catch (x) { /* ไม่เป็นไร */ } });
      }, function () {});
    }, 4000);
  });
}
// ======================= โหมดทีวี: ผังนับสต๊อกเต็มจอ (แสดงผลอย่างเดียว · อัปเดตเอง) =======================
// เปิดจากปุ่ม 📺 ในหน้าไล่เช็ค หรือลิงก์ ...?tv=1 (ตั้งเป็นหน้าแรกของทีวีได้)
var TV = { on: false, timer: null, clock: null, lock: null, at: 0 };
// ปรับบนทีวีได้ (จำไว้ในเครื่อง): zoom = ย่อ/ขยายทั้งหน้า · pad = เว้นขอบบน (กรณีแถบ URL ของเบราว์เซอร์ทีวีบัง)
function tvOpt(k, d) { var v = Number(store('h9pl_tv_' + k)); return isFinite(v) && store('h9pl_tv_' + k) != null && store('h9pl_tv_' + k) !== '' ? v : d; }
function tvSet(k, v) { store('h9pl_tv_' + k, String(v)); renderTv(); }
function tvWake() { try { if (navigator.wakeLock) navigator.wakeLock.request('screen').then(function (l) { TV.lock = l; }, function () {}); } catch (e) { /* ไม่รองรับ */ } }
function openTv() {
  TV.on = true;
  var el = $('tvView');
  if (!el) { el = document.createElement('div'); el.id = 'tvView'; el.className = 'tv'; document.body.appendChild(el); }
  el.classList.remove('hidden'); document.body.classList.add('tv-on');
  if (!/[?&]tv=1/.test(location.search)) try { history.replaceState(null, '', location.pathname + '?tv=1' + location.hash); } catch (e) { /* ไม่เป็นไร */ }
  try { if (document.documentElement.requestFullscreen && !document.fullscreenElement) document.documentElement.requestFullscreen().catch(function () {}); } catch (e) { /* ไม่รองรับ */ }
  tvWake();
  renderTv(); tvRefresh();
  clearInterval(TV.timer); TV.timer = setInterval(tvRefresh, 45000);
  clearInterval(TV.clock); TV.clock = setInterval(function () { if ($('tvClock')) $('tvClock').textContent = new Date().toTimeString().slice(0, 5); }, 15000);
}
function closeTv() {
  TV.on = false; clearInterval(TV.timer); clearInterval(TV.clock);
  var el = $('tvView'); if (el) el.classList.add('hidden'); document.body.classList.remove('tv-on');
  try { if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen(); } catch (e) { /* ไม่รองรับ */ }
  try { if (TV.lock) TV.lock.release(); } catch (e) { /* ปล่อยแล้ว */ }
  TV.lock = null;
  if (/[?&]tv=1/.test(location.search)) history.replaceState(null, '', location.pathname);
  renderStockIfActive();
}
function tvRefresh() {
  if (!TV.on) return;
  loadStockSessions().catch(function () {}).then(function () { return syncStockCounts(); })
    .then(function () { TV.at = Date.now(); renderTv(); }, function () { renderTv(); });
}
window.addEventListener('resize', function () { if (TV.on) renderTv(); });
// เบราว์เซอร์ยอมเข้าเต็มจอเฉพาะตอนมีคนกด → หลุดเต็มจอ (โหลดใหม่/กด Back) แล้วกดปุ่มใดก็ได้บนรีโมท/จอ จะกลับเข้าเต็มจอ
function tvRefull(e) {
  if (!TV.on || document.fullscreenElement || !document.documentElement.requestFullscreen) return;
  if (e && e.target && e.target.closest && e.target.closest('#tvExit')) return;
  try { document.documentElement.requestFullscreen().catch(function () {}); } catch (x) { /* ไม่รองรับ */ }
}
document.addEventListener('click', tvRefull, true);
document.addEventListener('keydown', function (e) { if (e.key !== 'Escape') tvRefull(e); }, true);
document.addEventListener('visibilitychange', function () { if (TV.on && document.visibilityState === 'visible') { tvWake(); tvRefresh(); } });
function renderTv() {
  var el = $('tvView'); if (!el || !TV.on) return;
  var sess = stkCurSess(), map = stkByLoc(), st = stkStats(map), N = ALL_LOCS.length || 1, pct = Math.round(st.done * 100 / N);
  var now = Date.now(), tp = function (a) { return a ? new Date(String(a).replace(' ', 'T')).getTime() : 0; };
  // ETA: นับ 1 ครบ + ทั้งหมด (สูตรเดียวกับหน้าความคืบหน้า) · ช่องที่เพิ่งนับใน 5 นาที
  var t1 = [], tAll = [], p1 = 0, p2 = 0, p3t = 0, p3d = 0, fresh = {};
  ALL_LOCS.forEach(function (loc) {
    var rs = map[loc] ? map[loc].rounds : [], f = null, s2 = null;
    rs.forEach(function (r) {
      var t = tp(r.at); tAll.push(t);
      if (Number(r.round) === 1) { t1.push(t); f = r; }
      if (Number(r.round) === 2) s2 = r;
      if ((t && now - t < 5 * 60000) || r.pending) fresh[loc] = 1;
    });
    if (!f) return; p1++; if (!s2) return; p2++;
    if (stkSameQty(f, s2)) return; p3t++; if (rs.some(function (r) { return Number(r.round) === 3; })) p3d++;
  });
  var remAll = (N - p1) + (N - p2) + (p3t - p3d);
  var P = {};
  ALL_LOCS.forEach(function (loc) {
    (map[loc] ? map[loc].rounds : []).forEach(function (r) {
      var n = String(r.by || '').trim() || '-', k = n.toLowerCase(), o = P[k] || (P[k] = { name: n, n: 0, last: '' });
      o.n++; if (String(r.at || '') > o.last) o.last = String(r.at || '');
    });
  });
  var ppl = Object.keys(P).map(function (k) { return P[k]; }).sort(function (a, b) { return b.n - a.n; }).slice(0, 10);
  // 3 บาร์แยกกัน: นับ 1 / นับ 2 (จากทุกช่อง) · นับ 3 (จากช่องที่นับ 1 กับ 2 ไม่ตรงกัน)
  var PS = stkPasses(map), pCls = ['p1', 'p2', 'p3'];
  var bdBar = '<div class="tv-passes">' + PS.map(function (p, i) {
    var w = p.total ? p.done * 100 / p.total : 0, full = p.total && p.done >= p.total;
    return '<div class="tv-pass"><span class="tv-pl">' + p.label + '</span>' +
      '<div class="ck-bar tv-bar2"><i class="' + (full ? 'ok' : pCls[i]) + '" style="width:' + w + '%"></i></div>' +
      '<span class="tv-pn"><b>' + p.done + '</b>/' + p.total + ' <b class="tv-pp' + (full ? ' ok' : '') + '">' + (p.total ? Math.floor(w) + '%' : '–') + '</b></span>' +
      (i === 2 ? '<span class="tv-ps">' + (p.total ? 'จากช่องที่นับ 1 กับ 2 ไม่ตรง' + (p.ng ? ' · นับ 3 แล้วยังไม่ตรง ' + p.ng : '') : 'ยังไม่มีช่องที่ต้องนับ 3') + '</span>' : '') + '</div>';
  }).join('') + '</div>';
  var rack = rackFramed(function (lv, c, loc) {
    var info = map[loc], k = stkColorKey(info), n = info && info.rounds ? info.rounds.length : 0;
    return { cls: (k ? 'stk-' + k : '') + (fresh[loc] ? ' tv-new' : '') + (stkHasNote(info) ? ' has-note' : ''), html: n ? String(n) : '' };
  }, { cls: 'ck stk-rk tv-rk' });
  el.innerHTML =
    '<div class="tv-top">' +
      '<div class="tv-title">📋 นับสต๊อก H9' + (sess ? '<br><b>' + esc(sess.title || sess.id) + '</b>' : '') + '</div>' +
      '<div class="tv-pct"><div class="tv-big">' + st.done + '<small>/' + ALL_LOCS.length + ' ช่อง</small> <span>' + pct + '%</span></div>' +
        bdBar + '</div>' +
      '<div class="tv-chips"><span>✅ ยืนยันแล้ว <b>' + st.ok + '</b></span><span>1️⃣ นับ 1 ครั้ง <b>' + st.one + '</b></span><span>⚠️ ไม่ตรง <b>' + st.diff + '</b></span><span>⬜ ยังไม่นับ <b>' + st.none + '</b></span></div>' +
      '<div class="tv-clock"><span id="tvClock">' + new Date().toTimeString().slice(0, 5) + '</span>' +
        '<div class="tv-ctl"><button type="button" class="btn sm" id="tvZo" title="ย่อ">A−</button><button type="button" class="btn sm" id="tvZi" title="ขยาย">A+</button>' +
        '<button type="button" class="btn sm" id="tvPd" title="เลื่อนลง (แถบเบราว์เซอร์บัง)">⤓</button><button type="button" class="btn sm" id="tvPu" title="เลื่อนขึ้น">⤒</button>' +
        '<button type="button" class="btn sm" id="tvExit">✕ ออก</button></div></div>' +
    '</div>' +
    '<div class="tv-body"><div class="tv-map" id="tvMap">' +
      '<div class="legend tv-legend"><span><i style="background:var(--green)"></i>ตรงกัน (จบ)</span><span><i style="background:var(--blue)"></i>ครั้งที่ 1</span><span><i style="background:#e67e22"></i>นับ 2 ไม่ตรง → รอนับ 3</span><span><i style="background:var(--red)"></i>นับ 3 แล้วยังไม่ตรง</span><span><i style="background:#8a4fd6"></i>ครั้งที่ 4+</span><span><i style="background:var(--line)"></i>ยังไม่นับ</span><span><i class="tv-new-dot"></i>เพิ่งนับ (5 นาที)</span></div>' +
      rack + '</div>' +
      '<div class="tv-side">' +
        '<div class="tv-card"><b>⏱ คาดว่าจะจบ</b><div>' + etaText(etaCalc(t1, N - p1), 'นับ 1 ครบทุกช่อง') + '</div><div>' + etaText(etaCalc(tAll, remAll), 'ทั้งหมด', 'ครั้ง') + '</div></div>' +
        '<div class="tv-card"><b>👥 ใครนับไปกี่ครั้ง</b><table class="stk-ptable">' + (ppl.length ? ppl.map(function (o, i) {
          return '<tr><td>' + (i + 1) + '. ' + esc(o.name) + '</td><td><b>' + o.n + '</b></td><td class="muted">' + esc(o.last.replace('T', ' ').slice(11, 16)) + '</td></tr>';
        }).join('') : '<tr><td class="muted">ยังไม่มี</td></tr>') + '</table></div>' +
        '<div class="tv-upd small muted">อัปเดตเองทุก 45 วินาที' + (TV.at ? ' · ล่าสุด ' + new Date(TV.at).toTimeString().slice(0, 5) : '') + (STKS.err ? '<br><span style="color:var(--red)">' + esc(STKS.err) + '</span>' : '') + '</div>' +
      '</div></div>';
  $('tvExit').onclick = closeTv;
  var zoom = tvOpt('zoom', 1), pad = tvOpt('pad', 0);
  $('tvZo').onclick = function () { tvSet('zoom', Math.max(0.5, Math.round((zoom - 0.1) * 10) / 10)); };
  $('tvZi').onclick = function () { tvSet('zoom', Math.min(2, Math.round((zoom + 0.1) * 10) / 10)); };
  $('tvPd').onclick = function () { tvSet('pad', Math.min(300, pad + 30)); };
  $('tvPu').onclick = function () { tvSet('pad', Math.max(0, pad - 30)); };
  el.style.zoom = zoom; el.style.paddingTop = (14 + pad) + 'px';
  // ขยายผังให้พอดีทั้งความสูงและความกว้างที่เหลือ: 8 ชั้น + เลขช่อง/ทางเดิน/ป้ายล็อก
  var mp = $('tvMap'), vh = window.innerHeight / zoom, vw = mp.clientWidth;
  var availH = vh - mp.offsetTop - 20;
  var byH = Math.floor((availH - 150) / 8.6);
  var cols = Math.ceil(MAX_COL / RK_W) * RK_W, byW = Math.floor((vw - 80) / cols * 0.9); // ช่องไม่สูงเกินความกว้างมาก
  mp.style.setProperty('--tvrh', Math.max(12, Math.min(90, byH, byW * 1.3)) + 'px');
  // ยังล้นจอ → ลดขนาดจนพอดี
  var guard = 0;
  while (guard++ < 40 && (mp.scrollHeight > mp.clientHeight + 2 || mp.scrollWidth > mp.clientWidth + 2)) {
    var cur = parseFloat(mp.style.getPropertyValue('--tvrh')) || 20; if (cur <= 12) break;
    mp.style.setProperty('--tvrh', (cur - 2) + 'px');
  }
}
if (/[?&]tv=1/.test(location.search)) setTimeout(function () { setTab('stock'); openTv(); }, 600);
setInterval(checkUpdate, 5 * 60 * 1000);
// จอ TV เปิดค้างหลายวัน → หน่วยความจำของเบราว์เซอร์สะสม: โหลดหน้าใหม่วันละครั้งช่วงตี 3–4
// เฉพาะตอนไม่มีใครใช้ (ไม่แตะจอ 15 นาที · ไม่มีหน้าต่างเปิด · ไม่ได้กรอกค้าง) และเปิดมาแล้วเกิน 12 ชม.
// โหมดทีวีของบอร์ด (#boardtv) และสต๊อก (?tv=1) กลับเข้าโหมดเดิมเองหลังโหลด · ถ้าเปิดเต็มจอเบราว์เซอร์อยู่จะไม่โหลด (กลับเต็มจอเองไม่ได้)
var PAGE_T0 = Date.now(), LAST_ACT = Date.now();
['pointerdown', 'keydown', 'touchstart'].forEach(function (ev) { document.addEventListener(ev, function () { LAST_ACT = Date.now(); }, { passive: true, capture: true }); });
setInterval(function () {
  var h = new Date().getHours(), now = Date.now();
  if (h !== 3 || now - PAGE_T0 < 12 * 3600000 || now - LAST_ACT < 15 * 60000) return;
  if (document.fullscreenElement || !$('modal').classList.contains('hidden')) return;
  if (typeof stkDirty === 'function' && stkDirty()) return;
  if (document.activeElement && /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName)) return;
  location.reload();
}, 10 * 60000);
checkUpdate();
})();
