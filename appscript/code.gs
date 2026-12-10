/**
 * H9 Part Location — เก็บการเปลี่ยนคู่ Part ↔ Location (เมนูตั้งค่าในหน้าเว็บ)
 * Backend: Google Apps Script + Google Sheets
 *
 * ข้อมูลหลักมาจากไฟล์ Excel (js/data.js ในหน้าเว็บ) · ชีตนี้เก็บเฉพาะ "ช่องที่ถูกเปลี่ยน" ทับข้อมูล Excel
 * หน้าเว็บ (GitHub Pages) ส่ง POST { action, args: [...] } แบบ text/plain → ตอบ { ok, data } หรือ { ok:false, error }
 */

// ======================= ค่าคงที่ =======================
const ASSIGN_SHEET = 'Assignments';
const ASSIGN_HEADERS = ['location', 'part_code', 'updated_by', 'updated_at', 'note'];
const LOG_SHEET = 'Log';
const LOG_HEADERS = ['at', 'by', 'action', 'location', 'old_code', 'new_code', 'note'];
const NEW_SHEET = 'NewParts'; // Part ที่สแกนเจอแต่ไม่มีในระบบ (แจ้งจากหน้าเว็บ) — เก็บไว้ทำ Location
const NEW_HEADERS = ['reported_at', 'reported_by', 'part_code', 'name', 'found_at', 'note', 'raw_scan', 'spec'];
const PICK_SHEET = 'Picks'; // ใบเบิก (หน้า 🧾 เบิก) — ทุกเครื่องเห็นว่ารายการไหนเบิกแล้ว
const PICK_HEADERS = ['pick_id', 'item_key', 'part_code', 'qty', 'unit', 'status', 'by', 'at', 'model', 'job', 'crew', 'total', 'order_qty', 'remark'];
const PJOB_SHEET = 'PickJobs'; // Job ที่สร้างในแอป (ตอนไม่มี Job order ให้เลือก) — ไม่แตะระบบ Job-order-tracking
const PJOB_HEADERS = ['job_no', 'model', 'qty', 'status', 'created_by', 'created_at', 'closed_by', 'closed_at', 'note'];
const STK_SESS_SHEET = 'StockSessions'; // รอบนับสต๊อก (เปิด/ปิดรอบได้ · นับหลายเครื่องพร้อมกัน)
const STK_SESS_HEADERS = ['session_id', 'title', 'status', 'created_by', 'created_at', 'closed_by', 'closed_at', 'note'];
const STK_CNT_SHEET = 'StockCounts'; // ผลนับสต๊อกแต่ละช่อง (รองรับนับซ้ำครั้งที่ 1, 2, 3, 4... เพื่อยืนยัน)
// คอลัมน์: ยอดรวม (qty) + แยก กล่อง / ชิ้นต่อกล่อง / เศษ + วิธีคำนวณ (calc) — ชีตรุ่นเก่า (9 คอลัมน์) แปลงให้อัตโนมัติ
const STK_CNT_HEADERS = ['session_id', 'loc', 'round', 'part_code', 'spec', 'qty', 'boxes (กล่อง)', 'packing_std (ชิ้น/กล่อง)', 'remainder (เศษ)', 'calc (วิธีคำนวณ)', 'by', 'at', 'note', 'unit (หน่วย Kingdee)'];
const STK_CNT_OLD_HEADERS = ['session_id', 'loc', 'round', 'part_code', 'qty', 'calc', 'by', 'at', 'note'];
// รูปถ่ายประกอบการนับ: เก็บไฟล์ใน Google Drive (โฟลเดอร์ "H9 Part Location - รูปนับสต๊อก" / รอบนับ) · ชีทเก็บ drive:<fileId>
// ถ้า Drive ใช้ไม่ได้ (ยังไม่อนุญาต) และรูปเล็กพอ → เก็บเป็น data URL ในชีทแทน (กันรูปหาย)
const STK_PHOTO_SHEET = 'StockPhotos';
const STK_PHOTO_HEADERS = ['session_id', 'loc', 'round', 'by', 'at', 'photo'];
const STK_MOVE_SHEET = 'StockMoves'; // การเคลื่อนไหวสต๊อกชั้นวาง H9 (Warehouse เติม / ปรับยอด) — หน้า 🚚 เติมพาร์ท
const STK_MOVE_HEADERS = ['at', 'type', 'part_code', 'qty', 'location', 'by', 'note'];
const MINMAX_SHEET = 'StockMinMax'; // จุดสั่งเติม Min / Max ต่อ Part
const MINMAX_HEADERS = ['part_code', 'min', 'max', 'updated_by', 'updated_at'];
const KDLINE_SHEET = 'KdLineLast';   // ยอด Kingdee ใน H9组装-线边库 รอบล่าสุดต่อ Part — ยอดเพิ่ม = WH โอนเข้า (บันทึกเป็น StockMoves type kdin)
const KDLINE_HEADERS = ['part_code', 'qty', 'snapshot_at', 'workshop_qty'];
const PACK_SHEET = 'StockPacks';   // แก้ Packing เอง (ชิ้น/กล่อง หรือ ชิ้น/ถุง) — ใหม่กว่าการนับ = ใช้ค่านี้
const PACK_HEADERS = ['part_code', 'per_pack', 'updated_by', 'updated_at'];
const TZ = 'Asia/Bangkok';
const DEFAULT_PIN = '1234'; // เปลี่ยนได้ที่ Project Settings → Script Properties → ADMIN_PIN
const LOC_RE = /^H9-L\d+-\d{2}$/;
const MAX_CHANGES = 10;

// ======================= Web App =======================
const API_ACTIONS = { ping: ping, checkPin: checkPin, renameStockCounter: renameStockCounter, getAssignments: getAssignments, saveAssignments: saveAssignments,
  revertAssignment: revertAssignment, getLog: getLog,
  reportNewPart: reportNewPart, getNewParts: getNewParts, deleteNewPart: deleteNewPart,
  getPicks: getPicks, pickItem: pickItem, unpickItem: unpickItem, setPickQty: setPickQty, resetPicks: resetPicks,
  getPickStats: getPickStats, getPickDetail: getPickDetail, getPickJobs: getPickJobs, createPickJob: createPickJob, closePickJob: closePickJob,
  getStockSessions: getStockSessions, createStockSession: createStockSession, closeStockSession: closeStockSession, reopenStockSession: reopenStockSession,
  deleteStockSession: deleteStockSession, getStockCounts: getStockCounts, getStockPhoto: getStockPhoto, getStockPhotoLinks: getStockPhotoLinks, checkDrive: checkDrive, addStockCount: addStockCount, deleteStockCount: deleteStockCount, getStockAdopts: getStockAdopts, setStockAdopt: setStockAdopt, getStockSync: getStockSync, getLocStock: getLocStock, transferStockToMap: transferStockToMap,
  getRefillData: getRefillData, addStockMove: addStockMove, setMinMax: setMinMax, setPack: setPack, syncKdLine: syncKdLine, getOnhandRefill: getOnhandRefill, saveOhRefill: saveOhRefill };
// คำสั่งอ่านอย่างเดียว — คำสั่งอื่นที่สำเร็จจะเพิ่มเลขเวอร์ชันข้อมูล (เครื่องอื่นรู้ว่าต้องโหลดใหม่ โดยไม่ต้องอ่านชีททุกครั้ง)
const READ_ACTION_RE = /^(get|list|find|ping|check)/;

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = API_ACTIONS[req.action];
    if (!fn) throw new Error('ไม่รู้จักคำสั่ง: ' + req.action);
    out = { ok: true, data: fn.apply(null, Array.isArray(req.args) ? req.args : []) };
    if (!READ_ACTION_RE.test(req.action)) bumpDataVer_();
  } catch (err) {
    out = { ok: false, error: (err && err.message) || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ===== ยอดเติมสต๊อก H9 (CK032) จาก Material Planner (repo OnHand-Inventory-Planner · ชีต H9Replenish) — อ่านอย่างเดียว =====
const OH_SS_ID = '1at35N5AItBVGiwRmgF74JAB2u6w4ZQ5MZJX1ExgNJHg', OH_SHEET = 'H9Replenish';
// เวลาในชีตเป็นข้อความ "09/12/2026​ 10:44:04" (มีอักษรล่องหน) หรือเป็นวันที่ → 'yyyy-MM-dd HH:mm:ss'
function ohTime_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  const m = String(v || '').replace(/[\u200B-\u200D\uFEFF]/g, '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})\s*(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (!m) return '';
  const z = function (x) { return ('0' + x).slice(-2); };
  return m[3] + '-' + z(m[2]) + '-' + z(m[1]) + ' ' + z(m[4]) + ':' + m[5] + ':' + (m[6] || '00');
}
/** รายการขอเติม H9 ใน days วันล่าสุด (ไม่รวมที่ลบ/ยกเลิก) → [[เวลาขอ, รหัส, จำนวน, หน่วย, สถานะ, จำนวนที่โอน Kingdee, เวลาโอน, ผู้ขอ]] */
function getOnhandRefill(days, fresh) {
  days = Math.max(1, Math.min(120, Number(days) || 45));
  const key = 'ohref:' + days, c = CacheService.getScriptCache(), hit = fresh ? null : c.get(key);
  if (hit) return JSON.parse(hit);
  let sh;
  try { sh = SpreadsheetApp.openById(OH_SS_ID).getSheetByName(OH_SHEET); }
  catch (e) { throw new Error('เปิดชีต Material Planner ไม่ได้ (ต้องแชร์ชีตให้บัญชีที่ Deploy Apps Script ของ H9): ' + ((e && e.message) || e)); }
  if (!sh || sh.getLastRow() < 2) return { rows: [], at: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss') };
  const vals = sh.getDataRange().getValues(), H = vals[0].map(String), ix = function (n) { return H.indexOf(n); };
  const iReq = ix('requestDate'), iAt = ix('requestedAt'), iCode = ix('materialCode'), iQty = ix('requestQty'), iUnit = ix('unit'), iSt = ix('status'),
    iTq = ix('kingdeeTransferQty'), iTat = ix('kingdeeTransferredAt'), iDel = ix('deleted'), iBy = ix('staffName');
  const since = Utilities.formatDate(new Date(Date.now() - days * 86400000), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'), out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i], st = String(r[iSt] || '').trim().toLowerCase();
    if (String(r[iDel]).toUpperCase() === 'TRUE' || r[iDel] === true || st === 'cancelled' || st === 'deleted') continue;
    const at = ohTime_(r[iAt]) || ohTime_(r[iReq]); if (!at || at < since) continue;
    const code = String(r[iCode] || '').trim(); if (!code) continue;
    const tq = parseFloat(String(r[iTq] || '').replace(/,/g, '')); 
    out.push([at, code, Number(r[iQty]) || 0, String(r[iUnit] || ''), st, isNaN(tq) ? '' : tq, ohTime_(r[iTat]), String(r[iBy] || '')]);
  }
  const res = { rows: out, at: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss') };
  try { c.put(key, JSON.stringify(res), 30); } catch (e) { /* ใหญ่เกินแคช */ }
  return res;
}

/** บันทึกรายการ "เติมสต็อค H9 (CK032)" จากหน้า H9 ลงชีต H9Replenish ของ Material Planner โดยตรง (รูปแบบเดียวกับที่ Material Planner บันทึก)
 *  สถานะ saved = บันทึกแล้ว ยังไม่กด Transfer → ยังต้องไปกด "🚀 กด Transfer เข้า CK032" ใน Material Planner ตามเดิม
 *  rec: { repId, code, name, spec, qty, unit, shift, staff, note, h9Loc, locs: [{ location, qty, lot, warehouse }] } */
function saveOhRefill(rec, by) {
  rec = rec || {};
  const code = String(rec.code || '').trim(), qty = Number(rec.qty) || 0, staff = String(rec.staff || '').trim();
  if (!code) throw new Error('ไม่มีรหัส Part');
  if (!(qty > 0)) throw new Error('จำนวนต้องมากกว่า 0');
  if (!staff) throw new Error('เลือกผู้ทำรายการ (Warehouse)');
  const locs = (Array.isArray(rec.locs) ? rec.locs : []).map(function (l) {
    return { location: String(l.location || '').trim(), qty: Number(l.qty) || 0, lot: String(l.lot || '').trim() };
  }).filter(function (l) { return l.location && l.qty > 0; });
  if (!locs.length) throw new Error('เลือก Bin ต้นทางอย่างน้อย 1 ช่อง');
  let sh;
  try { sh = SpreadsheetApp.openById(OH_SS_ID).getSheetByName(OH_SHEET); }
  catch (e) { throw new Error('เปิดชีต Material Planner ไม่ได้ (ต้องแชร์สิทธิ์ Editor ให้บัญชีที่ Deploy Apps Script ของ H9): ' + ((e && e.message) || e)); }
  if (!sh) throw new Error('ไม่พบชีต ' + OH_SHEET + ' ใน Material Planner');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const width = sh.getLastColumn(), H = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h || '').trim(); });
    const iId = H.indexOf('repId');
    if (iId < 0) throw new Error('หัวตาราง H9Replenish ไม่ตรง (ไม่มี repId)');
    let repId = String(rec.repId || '').trim();
    if (repId && sh.getLastRow() > 1) {   // กดซ้ำ/ส่งซ้ำ → ไม่บันทึกซ้ำ
      const ids = sh.getRange(2, iId + 1, sh.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === repId) return { ok: true, repId: repId, dup: true };
    }
    if (!repId) repId = 'H9R-' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd') + '-' + Math.floor(10000 + Math.random() * 90000);
    const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy') + '​ ' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'HH:mm:ss');
    const note = String(rec.note || '').trim();
    const row = {
      repId: repId, requestDate: now, materialCode: code, materialName: String(rec.name || '').trim(), specification: String(rec.spec || '').trim(),
      requestQty: qty, unit: String(rec.unit || '').trim() || 'PCS', staffName: staff, staffUsername: 'wh',
      shift: String(rec.shift || 'A').trim() || 'A', note: (note ? note + ' · ' : '') + 'บันทึกจาก H9 Part Location' + (by ? ' (' + String(by).trim() + ')' : ''), requestedAt: now, status: 'saved',
      locationsSummary: locs.map(function (l, i) { return '#' + (i + 1) + ': ' + l.location + ' (' + l.qty + ' ' + (String(rec.unit || '').trim() || 'PCS') + ')' + (l.lot ? ' [Lot: ' + l.lot + ']' : ''); }).join(' | '),
      locationsJson: JSON.stringify(locs), updatedAt: now, kingdeeTransferToWh: 'CK032', kingdeeTransferStatus: 'บันทึกแล้ว (ยังไม่กด Transfer)', deleted: 'FALSE', h9Location: String(rec.h9Loc || '').trim()
    };
    sh.appendRow(H.map(function (h) { return h in row ? row[h] : ''; }));
    try { CacheService.getScriptCache().removeAll(['ohref:45', 'ohref:30', 'ohref:60', 'ohref:90']); } catch (e) { /* */ }
    return { ok: true, repId: repId };
  } finally { lock.releaseLock(); }
}

/** เปิด /exec ในเบราว์เซอร์เพื่อเช็คว่า API ทำงาน */
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'H9 Part Location API', time: new Date().toISOString() }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ======================= รองรับคนใช้พร้อมกันจำนวนมาก =======================
// เลขเวอร์ชันข้อมูล: เพิ่มทุกครั้งที่มีการเขียน · เครื่องที่ถามด้วยเวอร์ชันเดิมได้คำตอบ {same:true} ทันที (ไม่อ่านชีท)
function curDataVer_() {
  const c = CacheService.getScriptCache();
  let v = c.get('dver');
  if (!v) { v = PropertiesService.getScriptProperties().getProperty('DATA_VER') || '1'; c.put('dver', v, 21600); }
  return v;
}
function bumpDataVer_() {
  try {
    const v = String(Date.now()) + Math.floor(Math.random() * 1000);
    CacheService.getScriptCache().put('dver', v, 21600);
    PropertiesService.getScriptProperties().setProperty('DATA_VER', v);
  } catch (e) { /* ไม่เป็นไร — รอบถัดไปจะตรวจใหม่ */ }
}
// CacheService เก็บได้ค่าละ ~100KB → แบ่งเป็นชิ้น
function cacheGetBig_(key) {
  const c = CacheService.getScriptCache(), head = c.get(key);
  if (!head) return null;
  const n = Number(head);
  if (!(n > 0)) return null;
  const keys = []; for (let i = 0; i < n; i++) keys.push(key + '#' + i);
  const parts = c.getAll(keys); let s = '';
  for (let i = 0; i < n; i++) { if (parts[keys[i]] == null) return null; s += parts[keys[i]]; }
  try { return JSON.parse(s); } catch (e) { return null; }
}
function cachePutBig_(key, obj, ttl) {
  try {
    const s = JSON.stringify(obj), size = 90000, map = {};
    if (s.length > size * 80) return;
    let n = 0; for (let i = 0; i < s.length; i += size) map[key + '#' + (n++)] = s.slice(i, i + size);
    const c = CacheService.getScriptCache(); c.putAll(map, ttl); c.put(key, String(n || 1), ttl);
    if (!n) c.put(key + '#0', '', ttl);
  } catch (e) { /* แคชเต็ม → คำนวณใหม่ครั้งหน้า */ }
}
/** โหลดข้อมูลหน้านับสต๊อกในคำสั่งเดียว (รอบนับ + ผลนับ + ยึดยอด) — แคชตามเวอร์ชันข้อมูล
 *  knownVer ตรงกับปัจจุบัน → { same:true, ver } */
function getStockSync(sessionId, knownVer) {
  sessionId = cleanId_(sessionId, 40);
  const ver = curDataVer_();
  if (knownVer && String(knownVer) === ver) return { same: true, ver: ver };
  const key = 'ss:' + sessionId + ':' + ver;
  let hit = cacheGetBig_(key);
  if (hit) return hit;
  // หลายเครื่องถามพร้อมกัน → ให้คำนวณทีละเครื่อง เครื่องที่เหลือรอใช้ผลจากแคช
  const lock = LockService.getUserLock();
  const got = lock.tryLock(10000);
  try {
    hit = cacheGetBig_(key);
    if (hit) return hit;
    const latest = cacheGetBig_('ss:' + sessionId + ':latest');
    // เพิ่งคำนวณไปไม่ถึง 3 วิ → ใช้ผลนั้น (เฉพาะรอบดึงปกติ · เครื่องที่เพิ่งบันทึกส่ง knownVer ว่าง = ต้องการข้อมูลล่าสุดจริง)
    if (knownVer && latest && Date.now() - (latest.t || 0) < 3000) return latest.p;
    const sessions = getStockSessions();
    const out = { ver: ver, sessions: sessions, rows: [], adopt: {} };
    if (sessionId) {
      const sess = readStkSess_(stkSessSheet_()).find(function (r) { return r.id === sessionId; });
      try { requireStockSessionNotDeleted_(sess); out.rows = publicStkCnt_(readStkCnt_(stkCntSheet_(), sessionId)); out.adopt = stkAdoptMap_(sessionId); }
      catch (e) { out.deleted = (e && e.message) || String(e); }
    }
    cachePutBig_(key, out, 180);
    cachePutBig_('ss:' + sessionId + ':latest', { t: Date.now(), p: out }, 60);
    return out;
  } finally {
    if (got) lock.releaseLock();
  }
}

// ======================= เมนูใน Google Sheet =======================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('H9 Location')
    .addItem('ตั้งค่าเริ่มต้น (สร้างชีต)', 'setupFromMenu')
    .addToUi();
}

function setupFromMenu() {
  assignSheet_();
  logSheet_();
  newSheet_();
  pickSheet_();
  pjobSheet_();
  stkSessSheet_();
  stkCntSheet_();
  stkPhotoSheet_();
  try { stkPhotoFolder_(''); } catch (e) { /* ยังไม่อนุญาต Drive */ }
  SpreadsheetApp.getUi().alert('พร้อมใช้งาน: ชีต "' + ASSIGN_SHEET + '", "' + LOG_SHEET + '", "' + NEW_SHEET + '", "' + PICK_SHEET + '", "' + STK_SESS_SHEET + '" และ "' + STK_CNT_SHEET + '"');
}

// ======================= ชีต =======================
function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Apps Script ไม่ได้ผูกกับ Google Sheet — ใส่ Script Properties: SPREADSHEET_ID = ID ของชีต H9 Part Location');
  return ss;
}

function sheetWith_(name, headers) {
  const ss = book_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@'); // เก็บเป็นข้อความ (กันเลข 0 นำหน้าหาย)
  }
  return sh;
}
function assignSheet_() { return sheetWith_(ASSIGN_SHEET, ASSIGN_HEADERS); }
function logSheet_() { return sheetWith_(LOG_SHEET, LOG_HEADERS); }
function newSheet_() {
  const sh = sheetWith_(NEW_SHEET, NEW_HEADERS);
  if (sh.getLastColumn() < NEW_HEADERS.length) { // ชีตเวอร์ชันเก่า: เติมหัวคอลัมน์ใหม่ต่อท้าย
    sh.getRange(1, 1, 1, NEW_HEADERS.length).setValues([NEW_HEADERS]);
    sh.getRange(1, 1, sh.getMaxRows(), NEW_HEADERS.length).setNumberFormat('@');
  }
  return sh;
}

function now_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
// Sheets อาจแปลงข้อความเวลาเป็น Date เอง → อ่านกลับเป็นรูปแบบเดียวกันเสมอ (เรียงลำดับได้)
function ts_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, "yyyy-MM-dd'T'HH:mm:ss") : String(v); }

function readAssign_(sh) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, ASSIGN_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, loc: String(r[0]).trim(), code: String(r[1]).trim(), by: String(r[2]), at: ts_(r[3]), note: String(r[4]) };
  }).filter(function (r) { return r.loc; });
}
function publicRows_(rows) {
  return rows.map(function (r) { return { loc: r.loc, code: r.code, by: r.by, at: r.at, note: r.note }; });
}

// ======================= ตรวจรหัส =======================
function pin_() { return PropertiesService.getScriptProperties().getProperty('ADMIN_PIN') || DEFAULT_PIN; }
function requirePin_(pin) {
  if (String(pin || '') !== pin_()) throw new Error('รหัสตั้งค่าไม่ถูกต้อง');
}
function cleanBy_(by) {
  by = String(by || '').trim().slice(0, 40);
  if (by.length < 2) throw new Error('กรุณาใส่ชื่อผู้แก้ไข');
  return by;
}

// ======================= คำสั่ง API =======================
function ping() { return { time: now_() }; }

function checkPin(pin) { return String(pin || '') === pin_(); }

/** แอดมิน (รหัสตั้งค่า): เปลี่ยนชื่อคนนับที่ใส่ผิด → แทนทุกแถวในผลนับสต๊อก + รูปนับสต๊อก (ทุกรอบ)
 *  เทียบชื่อแบบไม่สนตัวพิมพ์เล็ก/ใหญ่และช่องว่างหัวท้าย · conflicts = ช่องที่ชื่อใหม่เคยนับรอบเดียวกันอยู่แล้ว (จะกลายเป็นคนเดียวนับ 2 ครั้ง) */
function renameStockCounter(pin, oldName, newName, by) {
  if (!checkPin(pin)) throw new Error('รหัสแอดมินไม่ถูกต้อง');
  const from = String(oldName || '').trim(), to = cleanBy_(newName), key = from.toLowerCase(), toKey = to.toLowerCase();
  if (!from) throw new Error('กรุณาเลือกชื่อเดิม');
  if (key === toKey && from === to) throw new Error('ชื่อใหม่เหมือนชื่อเดิม');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let counts = 0, photos = 0;
    const conflicts = [];
    const sh = stkCntSheet_(), n = sh.getLastRow() - 1;
    if (n > 0) {
      const bi = STK_CNT_HEADERS.indexOf('by');
      const data = sh.getRange(2, 1, n, STK_CNT_HEADERS.length).getValues();
      const toAt = {};
      data.forEach(function (r) { if (String(r[bi] || '').trim().toLowerCase() === toKey) toAt[r[0] + '|' + r[1]] = 1; });
      const col = data.map(function (r) {
        if (String(r[bi] || '').trim().toLowerCase() !== key) return [r[bi]];
        counts++;
        if (key !== toKey && toAt[r[0] + '|' + r[1]]) conflicts.push(String(r[1]).replace(/^H9-/, '') + ' (' + r[0] + ')');
        return [to];
      });
      if (counts) sh.getRange(2, bi + 1, n, 1).setValues(col);
    }
    const ps = stkPhotoSheet_(), pn = ps.getLastRow() - 1;
    if (pn > 0) {
      const pbi = STK_PHOTO_HEADERS.indexOf('by');
      const pc = ps.getRange(2, pbi + 1, pn, 1).getValues().map(function (r) {
        if (String(r[0] || '').trim().toLowerCase() !== key) return r;
        photos++; return [to];
      });
      if (photos) ps.getRange(2, pbi + 1, pn, 1).setValues(pc);
    }
    if (!counts && !photos) throw new Error('ไม่พบชื่อ "' + from + '" ในผลนับสต๊อก');
    return { counts: counts, photos: photos, conflicts: conflicts, from: from, to: to, by: String(by || '') };
  } finally {
    lock.releaseLock();
  }
}

/** ทุกช่องที่ถูกเปลี่ยนทับข้อมูล Excel: [{ loc, code ('' = ช่องว่าง), by, at, note }] */
function getAssignments() { return publicRows_(readAssign_(assignSheet_())); }

/**
 * บันทึกการเปลี่ยน (ทำทีละชุด เช่น สลับ 2 ช่อง)
 * changes: [{ loc, code, old }]  code '' = ทำให้ช่องว่าง · old = Part เดิมของช่อง (เก็บใน Log)
 */
function saveAssignments(pin, by, changes, note) {
  requirePin_(pin);
  by = cleanBy_(by);
  note = String(note || '').slice(0, 200);
  if (!Array.isArray(changes) || !changes.length) throw new Error('ไม่มีรายการเปลี่ยน');
  if (changes.length > MAX_CHANGES) throw new Error('เปลี่ยนได้ครั้งละไม่เกิน ' + MAX_CHANGES + ' ช่อง');
  changes.forEach(function (c) {
    if (!LOC_RE.test(String(c.loc || ''))) throw new Error('รูปแบบ Location ไม่ถูกต้อง: ' + c.loc);
  });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = assignSheet_(), log = logSheet_(), at = now_();
    const rows = readAssign_(sh), byLoc = {};
    rows.forEach(function (r) { byLoc[r.loc] = r; });
    // กติกา: 1 Location = 1 Part · 1 Part อยู่ได้ช่องเดียว
    // ผลหลังบันทึก (แถวเดิม + ชุดนี้) ต้องไม่มีรหัสเดียวกันในหลายช่อง → ถ้ามี ให้ปฏิเสธทั้งชุด (เครื่องที่ข้อมูลเก่าจะซิงค์ใหม่แล้วลองอีกครั้ง)
    const after = {};
    rows.forEach(function (r) { after[r.loc] = r.code; });
    const seenLoc = {};
    changes.forEach(function (c) {
      if (seenLoc[c.loc]) throw new Error('ช่อง ' + c.loc + ' ซ้ำในรายการเดียวกัน (1 ช่องใส่ได้ 1 Part)');
      seenLoc[c.loc] = true;
      after[c.loc] = String(c.code || '').trim().toUpperCase();
    });
    const where = {};
    Object.keys(after).forEach(function (loc) {
      const code = after[loc]; if (!code) return;
      if (where[code]) throw new Error('Part ' + code + ' จะอยู่ 2 ช่อง (' + where[code] + ' และ ' + loc + ') — 1 Part อยู่ได้ช่องเดียว กรุณาซิงค์แล้วลองใหม่');
      where[code] = loc;
    });
    changes.forEach(function (c) {
      const code = String(c.code || '').trim().toUpperCase().slice(0, 40);
      const vals = [[c.loc, code, by, at, note]];
      if (byLoc[c.loc]) sh.getRange(byLoc[c.loc].row, 1, 1, ASSIGN_HEADERS.length).setValues(vals);
      else { sh.appendRow(vals[0]); byLoc[c.loc] = { row: sh.getLastRow() }; }
      log.appendRow([at, by, code ? 'assign' : 'clear', c.loc, String(c.old || ''), code, note]);
    });
    return publicRows_(readAssign_(sh));
  } finally {
    lock.releaseLock();
  }
}

/** คืนค่าช่องกลับไปตามข้อมูล Excel (ลบแถวที่เปลี่ยนไว้) */
function revertAssignment(pin, by, loc, oldCode, newCode) {
  requirePin_(pin);
  by = cleanBy_(by);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = assignSheet_();
    const rows = readAssign_(sh).filter(function (r) { return r.loc === loc; });
    rows.sort(function (a, b) { return b.row - a.row; }).forEach(function (r) { sh.deleteRow(r.row); });
    logSheet_().appendRow([now_(), by, 'revert', loc, String(oldCode || ''), String(newCode || ''), 'คืนค่าตาม Excel']);
    return publicRows_(readAssign_(sh));
  } finally {
    lock.releaseLock();
  }
}

/** ประวัติล่าสุด (ใหม่ → เก่า) */
function getLog(limit) {
  const sh = logSheet_(), n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  limit = Math.min(Math.max(Number(limit) || 50, 1), 500);
  const start = Math.max(2, sh.getLastRow() - limit + 1);
  return sh.getRange(start, 1, sh.getLastRow() - start + 1, LOG_HEADERS.length).getValues().reverse().map(function (r) {
    return { at: ts_(r[0]), by: String(r[1]), action: String(r[2]), loc: String(r[3]), old: String(r[4]), code: String(r[5]), note: String(r[6]) };
  });
}

// ======================= Part ใหม่ที่ไม่มีในระบบ =======================
function readNew_(sh) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, NEW_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, at: ts_(r[0]), by: String(r[1]), code: String(r[2]).trim(), name: String(r[3]), found: String(r[4]), note: String(r[5]), raw: String(r[6]), spec: String(r[7] || '') };
  }).filter(function (r) { return r.code; });
}
function publicNew_(rows) {
  return rows.map(function (r) { return { at: r.at, by: r.by, code: r.code, name: r.name, found: r.found, note: r.note, raw: r.raw, spec: r.spec }; });
}

/** รายการ Part ใหม่ทั้งหมด (เก่า → ใหม่) */
function getNewParts() { return publicNew_(readNew_(newSheet_())); }

/**
 * แจ้ง Part ที่สแกนเจอแต่ไม่มีในระบบ (ทุกคนแจ้งได้ ไม่ต้องใช้รหัส)
 * item: { code, name, spec, found, note, raw } · รหัสซ้ำ → อัปเดตแถวเดิม (ไม่เพิ่มซ้ำ)
 */
function reportNewPart(by, item) {
  by = cleanBy_(by);
  item = item || {};
  const code = String(item.code || '').trim().toUpperCase().slice(0, 40);
  if (code.length < 3) throw new Error('กรุณาใส่รหัส Part อย่างน้อย 3 ตัวอักษร');
  const found = LOC_RE.test(String(item.found || '')) ? String(item.found) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = newSheet_(), at = now_();
    const vals = [at, by, code, String(item.name || '').slice(0, 120), found, String(item.note || '').slice(0, 200), String(item.raw || '').slice(0, 300), String(item.spec || '').slice(0, 60)];
    const old = readNew_(sh).filter(function (r) { return r.code === code; })[0];
    if (old) {
      if (!vals[3]) vals[3] = old.name;
      if (!vals[4]) vals[4] = old.found;
      if (!vals[7]) vals[7] = old.spec;
      sh.getRange(old.row, 1, 1, NEW_HEADERS.length).setValues([vals]);
    } else sh.appendRow(vals);
    logSheet_().appendRow([at, by, 'new_part', found, '', code, String(item.name || '')]);
    return publicNew_(readNew_(sh));
  } finally {
    lock.releaseLock();
  }
}

/** ลบรายการ Part ใหม่ (ผู้ดูแล — ต้องใช้รหัส) เช่น เพิ่มลงไฟล์ Excel แล้ว / แจ้งผิด */
function deleteNewPart(pin, by, code) {
  requirePin_(pin);
  by = cleanBy_(by);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = newSheet_();
    readNew_(sh).filter(function (r) { return r.code === code; })
      .sort(function (a, b) { return b.row - a.row; }).forEach(function (r) { sh.deleteRow(r.row); });
    logSheet_().appendRow([now_(), by, 'delete_new_part', '', code, '', '']);
    return publicNew_(readNew_(sh));
  } finally {
    lock.releaseLock();
  }
}


// ======================= 🧾 ใบเบิก (Picks) =======================
// 1 ใบเบิก = pick_id (เช่น JOB:MO-20261130-004275 หรือ M:รุ่น|จำนวน|วันที่) · 1 แถว = 1 รายการในใบเบิก
// status: picked = เบิกแล้ว · undone = ยกเลิก (เก็บแถวไว้เป็นประวัติ ไม่ลบ)
function pickSheet_() {
  const sh = sheetWith_(PICK_SHEET, PICK_HEADERS);
  if (sh.getLastColumn() < PICK_HEADERS.length) { // ชีตเวอร์ชันเก่า: เติมหัวคอลัมน์ใหม่ต่อท้าย
    sh.getRange(1, 1, 1, PICK_HEADERS.length).setValues([PICK_HEADERS]);
    sh.getRange(1, 1, sh.getMaxRows(), PICK_HEADERS.length).setNumberFormat('@');
  }
  return sh;
}
function cleanId_(v, n) { return String(v || '').trim().slice(0, n || 120); }
function readPicks_(sh, pickId) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, PICK_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]), key: String(r[1]), code: String(r[2]), qty: String(r[3]), unit: String(r[4]), status: String(r[5]), by: String(r[6]), at: ts_(r[7]), remark: String(r[13] || '') };
  }).filter(function (r) { return r.id === pickId && r.key; });
}
function publicPicks_(rows) {
  return rows.filter(function (r) { return r.status === 'picked'; }).map(function (r) { return { key: r.key, code: r.code, qty: r.qty, unit: r.unit, remark: r.remark, by: r.by, at: r.at }; });
}

/** รายการที่เบิกแล้วของใบเบิกนี้ */
function getPicks(pickId) { return publicPicks_(readPicks_(pickSheet_(), cleanId_(pickId))); }

/**
 * ทำเครื่องหมายเบิกแล้ว · ถ้ามีคนเบิกรายการนี้ไปก่อนแล้ว → ไม่บันทึกซ้ำ ตอบ conflict กลับไป
 * item: { key, code, qty, unit, model, job, remark } · key ขึ้นต้น X: = Part ที่เพิ่มเข้ามาทีหลัง (นอก BOM)
 */
function pickItem(by, pickId, item) {
  by = cleanBy_(by); pickId = cleanId_(pickId); item = item || {};
  const key = cleanId_(item.key, 80);
  if (!pickId || !key) throw new Error('ข้อมูลใบเบิกไม่ครบ');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = pickSheet_(), rows = readPicks_(sh, pickId);
    const cur = rows.filter(function (r) { return r.key === key; })[0];
    if (cur && cur.status === 'picked') return { conflict: { key: key, by: cur.by, at: cur.at }, rows: publicPicks_(rows) };
    const vals = [pickId, key, cleanId_(item.code, 40), cleanId_(item.qty, 20), cleanId_(item.unit, 20), 'picked', by, now_(), cleanId_(item.model, 60), cleanId_(item.job, 60),
      cleanId_(item.crew, 10), cleanId_(item.total, 10), cleanId_(item.orderQty, 10), cleanId_(item.remark, 200)];
    if (cur) sh.getRange(cur.row, 1, 1, PICK_HEADERS.length).setValues([vals]); else sh.appendRow(vals);
    return { rows: publicPicks_(readPicks_(sh, pickId)) };
  } finally {
    lock.releaseLock();
  }
}

/** แก้ยอดที่เบิกจริงของรายการที่เบิกแล้ว (หน้าเบิก → แตะรายการ → แก้จำนวน) */
function setPickQty(by, pickId, key, qty) {
  by = cleanBy_(by); pickId = cleanId_(pickId); key = cleanId_(key, 80); qty = cleanId_(qty, 20);
  if (!pickId || !key || qty === '' || isNaN(Number(qty)) || Number(qty) < 0) throw new Error('จำนวนไม่ถูกต้อง');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = pickSheet_();
    readPicks_(sh, pickId).filter(function (r) { return r.key === key && r.status === 'picked'; }).forEach(function (r) {
      sh.getRange(r.row, 4).setValue(qty);
    });
    return { rows: publicPicks_(readPicks_(sh, pickId)) };
  } finally {
    lock.releaseLock();
  }
}

/** ยกเลิกเบิกแล้ว (ใครก็ยกเลิกได้ หน้าเว็บให้ยืนยันก่อน) */
function unpickItem(by, pickId, key) {
  by = cleanBy_(by); pickId = cleanId_(pickId); key = cleanId_(key, 80);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = pickSheet_();
    readPicks_(sh, pickId).filter(function (r) { return r.key === key && r.status === 'picked'; }).forEach(function (r) {
      sh.getRange(r.row, 6, 1, 3).setValues([['undone', by, now_()]]);
    });
    return { rows: publicPicks_(readPicks_(sh, pickId)) };
  } finally {
    lock.releaseLock();
  }
}

/** ล้างทั้งใบเบิก (ปุ่ม เริ่มนับใหม่) */
function resetPicks(by, pickId) {
  by = cleanBy_(by); pickId = cleanId_(pickId);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = pickSheet_(), at = now_();
    readPicks_(sh, pickId).filter(function (r) { return r.status === 'picked'; }).forEach(function (r) {
      sh.getRange(r.row, 6, 1, 3).setValues([['undone', by, at]]);
    });
    return { rows: [] };
  } finally {
    lock.releaseLock();
  }
}


// ======================= 🆕 Job ที่สร้างในแอป (PickJobs) =======================
// เลข Job: H9-YYMMDD-NNN (นับต่อวัน) · status: open / closed
function pjobSheet_() { return sheetWith_(PJOB_SHEET, PJOB_HEADERS); }
function readPJobs_(sh) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, PJOB_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, no: String(r[0]).trim(), model: String(r[1]), qty: Number(r[2]) || 0, status: String(r[3]), by: String(r[4]), at: ts_(r[5]), note: String(r[8] || '') };
  }).filter(function (r) { return r.no; });
}
function publicPJobs_(rows) {
  return rows.filter(function (r) { return r.status !== 'closed'; }).map(function (r) { return { no: r.no, model: r.model, qty: r.qty, by: r.by, at: r.at, note: r.note }; });
}
/** Job ที่สร้างในแอปและยังไม่ปิด */
function getPickJobs() { return publicPJobs_(readPJobs_(pjobSheet_())); }
/** สร้าง Job ใหม่ (ทุกคนสร้างได้) → { job, jobs } */
function createPickJob(by, model, qty, note) {
  by = cleanBy_(by);
  model = cleanId_(model, 60); qty = Math.max(1, Math.min(100000, Math.round(Number(qty) || 0)));
  if (!model) throw new Error('กรุณาเลือกรุ่น');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = pjobSheet_(), rows = readPJobs_(sh);
    const pre = 'H9-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-';
    let seq = 0;
    rows.forEach(function (r) { if (r.no.indexOf(pre) === 0) seq = Math.max(seq, Number(r.no.slice(pre.length)) || 0); });
    const no = pre + ('00' + (seq + 1)).slice(-3), at = now_();
    sh.appendRow([no, model, qty, 'open', by, at, '', '', cleanId_(note, 200)]);
    logSheet_().appendRow([at, by, 'create_pick_job', '', '', no, model + ' × ' + qty]);
    return { job: { no: no, model: model, qty: qty, by: by, at: at }, jobs: publicPJobs_(readPJobs_(sh)) };
  } finally {
    lock.releaseLock();
  }
}
/** ปิด Job ที่สร้างในแอป (เบิกครบแล้ว / สร้างผิด) */
function closePickJob(by, no) {
  by = cleanBy_(by); no = cleanId_(no, 40);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = pjobSheet_(), at = now_();
    readPJobs_(sh).filter(function (r) { return r.no === no && r.status !== 'closed'; }).forEach(function (r) {
      sh.getRange(r.row, 4).setValue('closed'); sh.getRange(r.row, 7, 1, 2).setValues([[by, at]]);
    });
    logSheet_().appendRow([at, by, 'close_pick_job', '', no, '', '']);
    return publicPJobs_(readPJobs_(sh));
  } finally {
    lock.releaseLock();
  }
}


// ======================= 📊 Dashboard: เวลาจัดพาร์ท =======================
// 1 รอบ = 1 ใบเบิก · เวลาจัด = ติ๊กครั้งแรก → ติ๊กครั้งสุดท้าย
// กะ (เหมือนระบบ H9-barcode-record): 08:00–19:59 = กะเช้า · 20:00–07:59 = กะดึก (หลังเที่ยงคืนนับเป็นวันผลิตของเมื่อวาน)
function parseTs_(t) {
  const m = String(t || '').match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]) : null;
}
function shiftOf_(d) {
  const h = d.getHours(), day = new Date(d.getTime());
  if (h < 8) day.setDate(day.getDate() - 1);
  return { date: Utilities.formatDate(day, TZ, 'yyyy-MM-dd'), win: h >= 8 && h < 20 ? 'day' : 'night' };
}
/** สรุปรอบจัดพาร์ท ตามวันผลิต from..to (yyyy-MM-dd) */
function getPickStats(from, to) {
  from = String(from || ''); to = String(to || '9999');
  const sh = pickSheet_(), n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  const rows = sh.getRange(2, 1, n, PICK_HEADERS.length).getValues(), g = {};
  rows.forEach(function (r) {
    if (String(r[5]) !== 'picked') return;
    const id = String(r[0]), at = ts_(r[7]), d = parseTs_(at); if (!id || !d) return;
    const s = g[id] = g[id] || { id: id, job: '', model: '', orderQty: '', total: 0, n: 0, first: at, last: at, by: {}, crew: {} };
    s.n++; if (at < s.first) s.first = at; if (at > s.last) s.last = at;
    s.by[String(r[6])] = (s.by[String(r[6])] || 0) + 1;
    if (r[10]) s.crew[String(r[10])] = 1;
    if (r[9]) s.job = String(r[9]); if (r[8]) s.model = String(r[8]);
    if (Number(r[11]) > s.total) s.total = Number(r[11]);
    if (r[12]) s.orderQty = String(r[12]);
  });
  return Object.keys(g).map(function (k) {
    const s = g[k], f = parseTs_(s.first), l = parseTs_(s.last), sf = shiftOf_(f);
    return { id: s.id, job: s.job, model: s.model, orderQty: s.orderQty, total: s.total, n: s.n, first: s.first, last: s.last,
      sec: Math.round((l - f) / 1000), date: sf.date, win: sf.win, crew: Object.keys(s.crew).join('/'), by: s.by };
  }).filter(function (s) { return s.date >= from && s.date <= to; })
    .sort(function (a, b) { return a.first < b.first ? 1 : -1; });
}

/** รายการที่เบิกแล้วของใบเบิกเดียว (เรียงตามเวลา) — ใช้ในหน้า Dashboard แตะดูรายละเอียด */
function getPickDetail(pickId) {
  pickId = cleanId_(pickId);
  const sh = pickSheet_(), n = sh.getLastRow() - 1;
  if (n <= 0 || !pickId) return [];
  return sh.getRange(2, 1, n, PICK_HEADERS.length).getValues().filter(function (r) { return String(r[0]) === pickId && String(r[5]) === 'picked'; })
    .map(function (r) { return { key: String(r[1]), code: String(r[2]), qty: String(r[3]), unit: String(r[4]), by: String(r[6]), at: ts_(r[7]), crew: String(r[10] || ''), remark: String(r[13] || '') }; })
    .sort(function (a, b) { return a.at < b.at ? -1 : 1; });
}


// ======================= 📦 นับสต๊อก (StockSessions + StockCounts) =======================
// 1 รอบนับ = SC-YYMMDD-NNN · นับหลายเครื่องพร้อมกันได้ · นับซ้ำช่องเดิมได้ครั้งที่ 2, 3, 4... เพื่อยืนยัน
function stkSessSheet_() { return sheetWith_(STK_SESS_SHEET, STK_SESS_HEADERS); }
// แยกตัวเลขจากวิธีคำนวณ "11×500+20" → { boxes: 11, per: 500, rem: 20 }
function parseCalc_(calc) {
  const m = String(calc || '').replace(/\s/g, '').match(/^(\d+(?:\.\d+)?)[×x\*](\d+(?:\.\d+)?)(?:\+(\d+(?:\.\d+)?))?$/i);
  return m ? { boxes: m[1], per: m[2], rem: m[3] || '' } : null;
}
function stkCntSheet_() {
  const sh = sheetWith_(STK_CNT_SHEET, STK_CNT_HEADERS);
  const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
  if (head[4] === 'qty' && head.length <= STK_CNT_OLD_HEADERS.length + 1) {   // ชีตรุ่นเก่า → แปลงเป็นคอลัมน์ใหม่ (ข้อมูลเดิมไม่หาย)
    const n = sh.getLastRow() - 1;
    const old = n > 0 ? sh.getRange(2, 1, n, STK_CNT_OLD_HEADERS.length).getValues() : [];
    const rows = old.map(function (r) {
      const c = parseCalc_(r[5]) || {};
      return [r[0], r[1], r[2], r[3], '', r[4], c.boxes || '', c.per || '', c.rem || '', r[5], r[6], r[7], r[8], ''];
    });
    sh.clear();
    sh.getRange(1, 1, 1, STK_CNT_HEADERS.length).setValues([STK_CNT_HEADERS]);
    sh.getRange(1, 1, sh.getMaxRows(), STK_CNT_HEADERS.length).setNumberFormat('@');
    sh.getRange(1, 6, sh.getMaxRows(), 4).setNumberFormat('0.###');   // qty / boxes / per_box / remainder เป็นตัวเลข
    if (rows.length) sh.getRange(2, 1, rows.length, STK_CNT_HEADERS.length).setValues(rows);
    sh.setFrozenRows(1);
  } else if (head.length < STK_CNT_HEADERS.length) {   // เพิ่มคอลัมน์ใหม่ต่อท้าย (เช่น unit)
    sh.getRange(1, 1, 1, STK_CNT_HEADERS.length).setValues([STK_CNT_HEADERS]);
  }
  return sh;
}
function readStkSess_(sh) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, STK_SESS_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]).trim(), title: String(r[1]), status: String(r[2]) || 'open',
      by: String(r[3]), at: ts_(r[4]), closedBy: String(r[5]), closedAt: ts_(r[6]), note: String(r[7] || '') };
  }).filter(function (r) { return r.id; });
}
function publicStkSess_(rows) {
  return rows.filter(function (r) { return r.status !== 'deleted'; }).map(function (r) {
    return { id: r.id, title: r.title, status: r.status, by: r.by, at: r.at, closedBy: r.closedBy, closedAt: r.closedAt, note: r.note };
  }).sort(function (a, b) {
    if ((a.status === 'open') !== (b.status === 'open')) return a.status === 'open' ? -1 : 1;
    return a.at < b.at ? 1 : -1;
  });
}
function readStkCnt_(sh, sessionId) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, STK_CNT_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, sid: String(r[0]).trim(), loc: String(r[1]).trim(), round: Number(r[2]) || 1,
      code: String(r[3]).trim(), spec: String(r[4] || ''), qty: Number(r[5]) || 0, calc: String(r[9] || ''), by: String(r[10]), at: ts_(r[11]), note: String(r[12] || '') };
  }).filter(function (r) { return (!sessionId || r.sid === sessionId) && r.loc; });
}
// อ่านเฉพาะคอลัมน์ที่ใช้ตรวจซ้ำ/หาครั้งที่ (session, loc, round … by) — เบากว่าอ่านทั้งแถว
function readStkCntKeys_(sh, sessionId) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, 11).getValues().map(function (r) {
    return { sid: String(r[0]).trim(), loc: String(r[1]).trim(), round: Number(r[2]) || 1, by: String(r[10]) };
  }).filter(function (r) { return r.sid === sessionId && r.loc; });
}
function stkPhotoSheet_() { return sheetWith_(STK_PHOTO_SHEET, STK_PHOTO_HEADERS); }
// ช่อง/ครั้งที่ที่มีรูปแนบ (อ่านเฉพาะ 3 คอลัมน์แรก ไม่อ่านตัวรูป)
function stkPhotoSet_(sessionId) {
  const sh = stkPhotoSheet_(), n = sh.getLastRow() - 1, set = {};
  if (n <= 0) return set;
  sh.getRange(2, 1, n, 3).getValues().forEach(function (r) { if (String(r[0]) === sessionId) set[String(r[1]) + '|' + Number(r[2])] = (set[String(r[1]) + '|' + Number(r[2])] || 0) + 1; });
  return set;
}
function publicStkCnt_(rows, pset) {
  pset = pset || (rows.length ? stkPhotoSet_(rows[0].sid) : {});
  return rows.map(function (r) {
    return { loc: r.loc, round: r.round, code: r.code, qty: r.qty, calc: r.calc, by: r.by, at: r.at, note: r.note, photo: pset[r.loc + '|' + r.round] || 0 };
  }).sort(function (a, b) { return a.at < b.at ? -1 : a.at > b.at ? 1 : a.round - b.round; });
}

/** รายการรอบนับสต๊อกทั้งหมด (รอบที่เปิดอยู่ขึ้นก่อน) */
function getStockSessions() { return publicStkSess_(readStkSess_(stkSessSheet_())); }

/** สร้างรอบนับสต๊อกใหม่ (ทุกคนสร้างได้) → { session, sessions } */
function createStockSession(by, title, note) {
  by = cleanBy_(by);
  title = cleanId_(title, 80);
  if (!title) throw new Error('กรุณาใส่ชื่อรอบนับสต๊อก');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = stkSessSheet_(), rows = readStkSess_(sh);
    const pre = 'SC-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-';
    let seq = 0;
    rows.forEach(function (r) { if (r.id.indexOf(pre) === 0) seq = Math.max(seq, Number(r.id.slice(pre.length)) || 0); });
    const id = pre + ('00' + (seq + 1)).slice(-3), at = now_();
    note = cleanId_(note, 200);
    sh.appendRow([id, title, 'open', by, at, '', '', note]);
    logSheet_().appendRow([at, by, 'create_stock_session', '', '', id, title]);
    const list = publicStkSess_(readStkSess_(sh));
    return { session: list.filter(function (s) { return s.id === id; })[0], sessions: list };
  } finally {
    lock.releaseLock();
  }
}

/** ปิดรอบนับสต๊อก */
function closeStockSession(by, sessionId) {
  by = cleanBy_(by); sessionId = cleanId_(sessionId, 40);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = stkSessSheet_(), at = now_();
    const session = readStkSess_(sh).find(function (r) { return r.id === sessionId; });
    requireStockSessionNotDeleted_(session);
    if (session && session.status !== 'closed') {
      sh.getRange(session.row, 3).setValue('closed');
      sh.getRange(session.row, 6, 1, 2).setValues([[by, at]]);
    }
    logSheet_().appendRow([at, by, 'close_stock_session', '', sessionId, '', '']);
    return publicStkSess_(readStkSess_(sh));
  } finally {
    lock.releaseLock();
  }
}

/** เปิดรอบนับสต๊อกที่ปิดไปแล้วอีกครั้ง */
function reopenStockSession(by, sessionId) {
  by = cleanBy_(by); sessionId = cleanId_(sessionId, 40);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = stkSessSheet_(), at = now_();
    const session = readStkSess_(sh).find(function (r) { return r.id === sessionId; });
    requireStockSessionNotDeleted_(session);
    if (session && session.status === 'closed') {
      sh.getRange(session.row, 3).setValue('open');
      sh.getRange(session.row, 6, 1, 2).setValues([['', '']]);
    }
    logSheet_().appendRow([at, by, 'reopen_stock_session', '', '', sessionId, '']);
    return publicStkSess_(readStkSess_(sh));
  } finally {
    lock.releaseLock();
  }
}

/** ซ่อนรอบที่ลบจากแอป เก็บข้อมูลเดิมและเลขรอบไว้ในชีต */
function deleteStockSession(pin, by, sessionId) {
  requirePin_(pin);
  by = cleanBy_(by); sessionId = cleanId_(sessionId, 40);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = stkSessSheet_(), rows = readStkSess_(sh);
    const session = rows.find(function (r) { return r.id === sessionId; });
    if (!session) throw new Error('ไม่พบรอบนับสต๊อก');
    if (session.status !== 'deleted') {
      sh.getRange(session.row, 3).setValue('deleted');
      session.status = 'deleted';
      logSheet_().appendRow([now_(), by, 'delete_stock_session', '', sessionId, '', session.title]);
    }
    return publicStkSess_(rows);
  } finally {
    lock.releaseLock();
  }
}

function requireStockSessionNotDeleted_(session) {
  if (session && session.status === 'deleted') throw new Error('รอบนับสต๊อกนี้ถูกลบแล้ว');
}

/** ผลนับสต๊อกทั้งหมดของรอบนี้ */
function getStockCounts(sessionId) {
  sessionId = cleanId_(sessionId, 40);
  if (!sessionId) return [];
  requireStockSessionNotDeleted_(readStkSess_(stkSessSheet_()).find(function (r) { return r.id === sessionId; }));
  return publicStkCnt_(readStkCnt_(stkCntSheet_(), sessionId));
}

// ===== แอดมินเลือก "ยึดยอดครั้งที่ N" ของช่อง (ใช้ตัดสินเมื่อแต่ละครั้งไม่ตรงกัน) =====
const STK_ADOPT_SHEET = 'StockAdopt';
function stkAdoptMap_(sessionId) {
  const sh = book_().getSheetByName(STK_ADOPT_SHEET), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(function (r) {
    if (String(r[0]) !== sessionId) return;
    const rd = Number(r[2]) || 0, loc = String(r[1] || '');
    if (rd > 0) out[loc] = [rd, String(r[3] || ''), String(r[4] || '')]; else delete out[loc]; // รอบ 0 = ยกเลิก
  });
  return out;
}
function getStockAdopts(sessionId) {
  sessionId = cleanId_(sessionId, 40);
  return sessionId ? stkAdoptMap_(sessionId) : {};
}
/** round 0 = ยกเลิกการยึด */
function setStockAdopt(pin, by, sessionId, loc, round) {
  requirePin_(pin);
  by = cleanBy_(by); sessionId = cleanId_(sessionId, 40); loc = String(loc || '').trim().toUpperCase();
  if (!sessionId) throw new Error('ยังไม่ได้เลือกรอบนับสต๊อก');
  if (!LOC_RE.test(loc)) throw new Error('รูปแบบ Location ไม่ถูกต้อง: ' + loc);
  round = Math.max(0, Math.min(99, Math.floor(Number(round) || 0)));
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = book_();
    let sh = ss.getSheetByName(STK_ADOPT_SHEET);
    if (!sh) { sh = ss.insertSheet(STK_ADOPT_SHEET); sh.appendRow(['session', 'location', 'round', 'by', 'at']); sh.setFrozenRows(1); sh.getRange(1, 1, sh.getMaxRows(), 5).setNumberFormat('@'); }
    sh.appendRow([sessionId, loc, String(round), by, now_()]);
    logSheet_().appendRow([now_(), by, round ? 'adopt_stock_round' : 'unadopt_stock_round', loc, sessionId, '', round ? 'ครั้งที่ ' + round : '']);
    return stkAdoptMap_(sessionId);
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึกผลนับ 1 ช่อง (รองรับนับซ้ำครั้งที่ 1, 2, 3, 4... — เซิร์ฟเวอร์กำหนดเลขครั้งให้อัตโนมัติภายใต้ Lock)
 * item: { loc, code, qty, calc, note }
 */
function addStockCount(by, sessionId, item) {
  by = cleanBy_(by); sessionId = cleanId_(sessionId, 40); item = item || {};
  const loc = String(item.loc || '').trim().toUpperCase();
  if (!sessionId) throw new Error('ยังไม่ได้เลือกรอบนับสต๊อก');
  if (!LOC_RE.test(loc)) throw new Error('รูปแบบ Location ไม่ถูกต้อง: ' + loc);
  const qty = Number(item.qty);
  if (!isFinite(qty) || qty < 0) throw new Error('จำนวนไม่ถูกต้อง');
  const qRound = Math.round(qty * 1000) / 1000;
  const code = cleanId_(item.code, 40).toUpperCase();
  const calc = cleanId_(item.calc, 80);
  const note = cleanId_(item.note, 200);
  // ตรวจรูปก่อนล็อก (งานหนัก) · สร้างไฟล์ใน Drive หลังปล่อยล็อก → คนอื่นไม่ต้องรอ
  const photos = [];
  (Array.isArray(item.photos) ? item.photos : item.photo ? [item.photo] : []).slice(0, 3).forEach(function (ph) {
    ph = String(ph || '');
    const m = ph.match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+\/=]+)$/);
    if (m && ph.length <= 3000000) photos.push({ ph: ph, mime: m[1], b64: m[2] });
  });
  const pc = parseCalc_(calc) || {}, num = function (v) { v = Number(v); return isFinite(v) && v > 0 ? v : ''; };
  const boxes = num(item.boxes !== undefined ? item.boxes : pc.boxes), per = num(item.perBox !== undefined ? item.perBox : pc.per), rem = num(item.remainder !== undefined ? item.remainder : pc.rem);
  const sh = stkCntSheet_();
  let round, at;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sess = readStkSess_(stkSessSheet_()).filter(function (s) { return s.id === sessionId; })[0];
    if (!sess) throw new Error('ไม่พบรอบนับสต๊อก ' + sessionId);
    requireStockSessionNotDeleted_(sess);
    if (sess.status === 'closed') throw new Error('รอบนับสต๊อกนี้ปิดแล้ว (เปิดรอบใหม่ก่อนบันทึก)');
    const rows = readStkCntKeys_(sh, sessionId);
    // กติกา: 1 คนนับได้ 1 ครั้งต่อช่อง (กันบันทึกซ้ำ / กดซ้ำ / นับซ้ำจากเครื่องอื่น)
    const me = String(by || '').trim().toLowerCase();
    const dup = me && rows.filter(function (r) { return r.loc === loc && String(r.by || '').trim().toLowerCase() === me; })[0];
    if (dup) throw new Error('STK_DUP:' + by + ' นับช่อง ' + loc.replace(/^H9-/, '') + ' ไปแล้ว (ครั้งที่ ' + dup.round + ') — 1 คนนับได้ 1 ครั้งต่อช่อง');
    let maxR = 0;
    rows.forEach(function (r) { if (r.loc === loc && r.round > maxR) maxR = r.round; });
    round = maxR + 1; at = now_();
    sh.appendRow([sessionId, loc, String(round), code, cleanId_(item.spec, 60), qRound, boxes, per, rem, calc, by, at, note, cleanId_(item.unit, 12)]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  let photoErr = '';
  photos.forEach(function (p, i) {
    try {
      const name = sessionId + '_' + loc.replace(/^H9-/, '') + '_r' + round + '_' + (i + 1) + '_' + at.replace(/[-:T]/g, '') + '.' + (p.mime === 'image/png' ? 'png' : p.mime === 'image/webp' ? 'webp' : 'jpg');
      const file = stkPhotoFolder_(sessionId).createFile(Utilities.newBlob(Utilities.base64Decode(p.b64), p.mime, name));
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) { /* นโยบายองค์กรห้ามแชร์ลิงก์ → เปิดได้เฉพาะคนที่มีสิทธิ์ */ }
      file.setDescription(loc + ' · ครั้งที่ ' + round + ' · ' + by + ' · ' + at);
      stkPhotoSheet_().appendRow([sessionId, loc, String(round), by, at, 'drive:' + file.getId()]);
    } catch (e) {
      photoErr = 'เก็บรูปใน Google Drive ไม่สำเร็จ: ' + ((e && e.message) || e);
      if (p.ph.length < 49000) stkPhotoSheet_().appendRow([sessionId, loc, String(round), by, at, p.ph]);
    }
  });
  const res = { round: round, photoErr: photoErr };
  if (!item.noRows) res.rows = publicStkCnt_(readStkCnt_(sh, sessionId)); // เครื่องรุ่นใหม่ไม่ต้องการ (โหลดผ่าน getStockSync แทน)
  return res;
}

/** ลบผลนับที่บันทึกผิด (ลบแถวใน StockCounts + บันทึก Log) */
function deleteStockCount(by, sessionId, loc, round) {
  by = cleanBy_(by); sessionId = cleanId_(sessionId, 40);
  loc = String(loc || '').trim().toUpperCase();
  round = Number(round);
  if (!sessionId || !LOC_RE.test(loc) || !round) throw new Error('ข้อมูลไม่ครบ');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sess = readStkSess_(stkSessSheet_()).filter(function (s) { return s.id === sessionId; })[0];
    requireStockSessionNotDeleted_(sess);
    if (sess && sess.status === 'closed') throw new Error('รอบนับสต๊อกนี้ปิดแล้ว');
    const sh = stkCntSheet_(), rows = readStkCnt_(sh, sessionId);
    const targets = rows.filter(function (r) { return r.loc === loc && r.round === round; });
    const psh = stkPhotoSheet_(), pn = psh.getLastRow() - 1;
    if (pn > 0) psh.getRange(2, 1, pn, 3).getValues().map(function (r, i) { return { row: i + 2, sid: String(r[0]), loc: String(r[1]), round: Number(r[2]) }; })
      .filter(function (r) { return r.sid === sessionId && r.loc === loc && r.round === round; }).sort(function (a, b) { return b.row - a.row; }).forEach(function (r) { psh.deleteRow(r.row); });
    targets.sort(function (a, b) { return b.row - a.row; }).forEach(function (r) {
      sh.deleteRow(r.row);
      logSheet_().appendRow([now_(), by, 'delete_stock_count', loc, String(r.qty), '', 'ครั้งที่ ' + round + ' (เดิมโดย ' + r.by + ')']);
    });
    return { rows: publicStkCnt_(readStkCnt_(sh, sessionId)) };
  } finally {
    lock.releaseLock();
  }
}

// ======================= โอนยอดนับสต๊อกเข้าผัง =======================
// หน้านับสต๊อกใช้นับอย่างเดียว · แอดมินกดโอนผลนับเข้าผังเมื่อพร้อม (ทุกช่องที่มีการนับในรอบ)
// แต่ละช่อง: ใช้ครั้งที่แอดมินยึด ไม่งั้นครั้งล่าสุด →
//   ยอดคงเหลือของช่อง (ชีต LocStock) = ยอดที่นับ · Part ที่นับเจอต่างจากผัง → เปลี่ยน Part ในผัง (ชีต Assignments + Log)
//   Part นั้นเคยอยู่ช่องอื่นในผัง → ช่องเดิมว่าง (1 Part อยู่ได้ช่องเดียว) · นับว่าง (ไม่มี Part) → ยอด 0 คงช่องไว้ตามเดิม
const LOC_STOCK_SHEET = 'LocStock';
const LOC_STOCK_HEADERS = ['location', 'part_code', 'qty', 'unit', 'session_id', 'round', 'by', 'at', 'counted_by', 'counted_at'];
function locStockSheet_() { return sheetWith_(LOC_STOCK_SHEET, LOC_STOCK_HEADERS); }
function readLocStock_(sh) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, LOC_STOCK_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, loc: String(r[0]).trim(), code: String(r[1]).trim(), qty: Number(r[2]) || 0, unit: String(r[3] || ''), sid: String(r[4] || ''),
      round: Number(r[5]) || 0, by: String(r[6] || ''), at: ts_(r[7]), cby: String(r[8] || ''), cat: ts_(r[9]) };
  }).filter(function (r) { return r.loc; });
}
/** ยอดคงเหลือต่อช่อง (จากการโอนผลนับ) → { loc: { code, qty, unit, sid, round, by, at, cby, cat } } */
function getLocStock() {
  const out = {};
  readLocStock_(locStockSheet_()).forEach(function (r) { out[r.loc] = { code: r.code, qty: r.qty, unit: r.unit, sid: r.sid, round: r.round, by: r.by, at: r.at, cby: r.cby, cat: r.cat }; });
  return out;
}
/** base = { loc: part_code } ตามไฟล์ Excel (ส่งจากหน้าเว็บ) · apply=false = ดูตัวอย่าง */
function transferStockToMap(pin, by, sessionId, base, apply) {
  requirePin_(pin);
  by = cleanBy_(by); sessionId = cleanId_(sessionId, 40); apply = !!apply;
  if (!sessionId) throw new Error('ยังไม่ได้เลือกรอบนับสต๊อก');
  const B = {};
  Object.keys(base || {}).slice(0, 5000).forEach(function (l) { if (LOC_RE.test(l)) B[l] = String(base[l] || '').trim().toUpperCase(); });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sess = readStkSess_(stkSessSheet_()).find(function (r) { return r.id === sessionId; });
    if (!sess) throw new Error('ไม่พบรอบนับสต๊อก ' + sessionId);
    requireStockSessionNotDeleted_(sess);
    const counts = readStkCnt_(stkCntSheet_(), sessionId), adopt = stkAdoptMap_(sessionId);
    const ash = assignSheet_(), arows = readAssign_(ash), A = {}, assignedAt = {};
    arows.forEach(function (r) { A[r.loc] = r; if (r.code) assignedAt[r.code] = r.loc; });
    const eff = function (l) {
      if (A[l]) return A[l].code;
      const c = B[l] || '';
      return c && assignedAt[c] && assignedAt[c] !== l ? '' : c;
    };
    const whereNow = {};   // Part → ช่องที่อยู่ในผังตอนนี้
    Object.keys(B).concat(Object.keys(A)).forEach(function (l) { const c = eff(l); if (c && !whereNow[c]) whereNow[c] = l; });
    // ผลนับต่อช่อง: ครั้งที่ยึด หรือครั้งล่าสุด
    const byLoc = {};
    counts.forEach(function (r) { (byLoc[r.loc] = byLoc[r.loc] || []).push(r); });
    const pick = {};
    Object.keys(byLoc).forEach(function (l) {
      const list = byLoc[l], ad = adopt[l], maxR = Math.max.apply(null, list.map(function (r) { return r.round; }));
      const rd = ad && ad[0] ? ad[0] : maxR, rec = list.filter(function (r) { return r.round === rd; })[0];
      if (rec) pick[l] = { round: rd, adopted: !!(ad && ad[0]), rec: rec };
    });
    // Part เดียวนับเจอหลายช่อง → ไม่เปลี่ยน Part ของช่องเหล่านั้น (ให้แก้ก่อน)
    const codeLocs = {};
    Object.keys(pick).forEach(function (l) { const c = String(pick[l].rec.code || '').toUpperCase(); if (c) (codeLocs[c] = codeLocs[c] || []).push(l); });
    const ssh = locStockSheet_(), srows = readLocStock_(ssh), S0 = {};
    srows.forEach(function (r) { S0[r.loc] = r; });
    const at = now_(), note = 'โอนจากการนับสต๊อก ' + sessionId;
    const report = [], assignChanges = {}, stockSet = {};
    Object.keys(pick).sort().forEach(function (l) {
      const p = pick[l], c = String(p.rec.code || '').toUpperCase(), cur = eff(l), old = S0[l];
      const item = { loc: l, round: p.round, adopted: p.adopted, code: c, cur: cur, qty: p.rec.qty, oldQty: old ? old.qty : null, oldCode: old ? old.code : '', clear: '', conflict: '' };
      if (c && codeLocs[c].length > 1) { item.conflict = 'Part ' + c + ' นับเจอหลายช่อง: ' + codeLocs[c].join(', '); report.push(item); return; }
      const code = c || cur;
      if (c && c !== cur) {
        assignChanges[l] = { code: c, old: cur };
        const from = whereNow[c];
        if (from && from !== l && !pick[from]) { assignChanges[from] = { code: '', old: c, moved: l }; item.clear = from; stockSet[from] = { code: '', qty: 0, unit: '', round: '', cby: '', cat: '' }; }
      }
      item.change = !old || old.code !== code || old.qty !== p.rec.qty || old.sid !== sessionId || old.round !== p.round || !!assignChanges[l];
      stockSet[l] = { code: code, qty: p.rec.qty, unit: String(p.rec.unit || ''), round: p.round, cby: p.rec.by, cat: p.rec.at };
      report.push(item);
    });
    // Part ที่จะย้ายไปช่องที่นับ แต่ช่องเดิมถูกนับเจอ Part อื่น → ช่องเดิมได้ Part ใหม่จากผลนับอยู่แล้ว (ไม่ต้องล้าง)
    if (apply) {
      const logRows = [];
      Object.keys(assignChanges).forEach(function (l) {
        const ch = assignChanges[l], n2 = ch.moved ? note + ' · Part ย้ายไป ' + ch.moved : note;
        const vals = [[l, ch.code, by, at, n2]];
        if (A[l]) ash.getRange(A[l].row, 1, 1, ASSIGN_HEADERS.length).setValues(vals);
        else { ash.appendRow(vals[0]); A[l] = { row: ash.getLastRow() }; }
        logRows.push([at, by, ch.code ? 'assign' : 'clear', l, String(ch.old || ''), ch.code, n2]);
      });
      if (logRows.length) { const lg = logSheet_(); lg.getRange(lg.getLastRow() + 1, 1, logRows.length, LOG_HEADERS.length).setValues(logRows); }
      const append = [];
      Object.keys(stockSet).forEach(function (l) {
        const v = stockSet[l], row = [l, v.code, v.qty, v.unit, v.round === '' ? '' : sessionId, v.round === '' ? '' : String(v.round), by, at, v.cby, v.cat];
        if (S0[l]) ssh.getRange(S0[l].row, 1, 1, LOC_STOCK_HEADERS.length).setValues([row]); else append.push(row);
      });
      if (append.length) ssh.getRange(ssh.getLastRow() + 1, 1, append.length, LOC_STOCK_HEADERS.length).setValues(append);
    }
    return { applied: apply, locs: report, assignChanged: Object.keys(assignChanges).length, stockSet: Object.keys(stockSet).length,
      assignments: apply ? publicRows_(readAssign_(ash)) : null, stock: apply ? getLocStock() : null };
  } finally { lock.releaseLock(); }
}

/** รูปที่แนบกับการนับ (ช่อง + ครั้งที่) → [{ by, at, photo(data URL) }] */
function getStockPhoto(sessionId, loc, round) {
  sessionId = cleanId_(sessionId, 40); loc = String(loc || '').trim().toUpperCase(); round = Number(round);
  requireStockSessionNotDeleted_(readStkSess_(stkSessSheet_()).find(function (r) { return r.id === sessionId; }));
  const sh = stkPhotoSheet_(), n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, STK_PHOTO_HEADERS.length).getValues()
    .filter(function (r) { return String(r[0]) === sessionId && String(r[1]) === loc && (!round || Number(r[2]) === round); })
    .map(function (r) {
      const v = String(r[5]), d = v.indexOf('drive:') === 0 ? v.slice(6) : '';
      return { round: Number(r[2]), by: String(r[3]), at: ts_(r[4]), fileId: d, photo: d ? '' : v };
    });
}
/** ลิงก์รูปทั้งรอบในครั้งเดียว (ใช้ตอน Export) · ไม่ส่งรูปที่ฝังในชีทกลับไป → เร็วและเบา */
function getStockPhotoLinks(sessionId) {
  sessionId = cleanId_(sessionId, 40);
  requireStockSessionNotDeleted_(readStkSess_(stkSessSheet_()).find(function (r) { return r.id === sessionId; }));
  const sh = stkPhotoSheet_(), n = sh.getLastRow() - 1, out = {};
  if (n <= 0) return out;
  const ids = sh.getRange(2, 1, n, 3).getValues(), ph = sh.getRange(2, 6, n, 1).getValues();
  ids.forEach(function (r, i) {
    if (String(r[0]) !== sessionId) return;
    const v = String(ph[i][0]), d = v.indexOf('drive:') === 0 ? v.slice(6) : '', k = String(r[1]) + '|' + Number(r[2]);
    (out[k] = out[k] || []).push({ fileId: d, inSheet: !d });
  });
  return out;
}
// โฟลเดอร์เก็บรูป: สร้างครั้งแรกแล้วจำ ID ไว้ใน Script Properties (STOCK_PHOTO_FOLDER_ID) · แยกโฟลเดอร์ย่อยตามรอบนับ
function stkPhotoFolder_(sessionId) {
  const props = PropertiesService.getScriptProperties();
  let root = null, id = props.getProperty('STOCK_PHOTO_FOLDER_ID');
  if (id) { try { root = DriveApp.getFolderById(id); } catch (e) { root = null; } }
  if (!root) { root = DriveApp.createFolder('H9 Part Location - รูปนับสต๊อก'); props.setProperty('STOCK_PHOTO_FOLDER_ID', root.getId()); }
  if (!sessionId) return root;
  const it = root.getFoldersByName(sessionId);
  return it.hasNext() ? it.next() : root.createFolder(sessionId);
}
/** กดรันฟังก์ชันนี้ 1 ครั้งในหน้า Apps Script เพื่ออนุญาตให้เก็บรูปใน Google Drive */
function authorizeDrive() {
  const f = stkPhotoFolder_('');
  Logger.log('พร้อมเก็บรูปที่โฟลเดอร์: ' + f.getName() + ' — ' + f.getUrl());
  return f.getUrl();
}

/** เช็คว่าเก็บรูปใน Google Drive ได้หรือยัง (ใช้ตอนตั้งค่าครั้งแรก) */
function checkDrive() {
  try { const f = stkPhotoFolder_(''); return { ok: true, folder: f.getName(), url: f.getUrl() }; }
  catch (e) { return { ok: false, error: String((e && e.message) || e) }; }
}


// ======================= 🚚 เติมพาร์ท (Warehouse) =======================
// ยอดคงเหลือต่อ Part = ยอดนับล่าสุด (LocStock) − ที่ไลน์เบิกหลังนับ (Picks) + ที่ Warehouse เติม/ปรับ (StockMoves) — หน้าเว็บคำนวณ
function readMoves_() {
  const sh = sheetWith_(STK_MOVE_SHEET, STK_MOVE_HEADERS), n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, STK_MOVE_HEADERS.length).getValues().map(function (r) {
    return { at: ts_(r[0]), type: String(r[1]), code: String(r[2]).trim(), qty: Number(r[3]) || 0, loc: String(r[4] || ''), by: String(r[5] || ''), note: String(r[6] || '') };
  }).filter(function (r) { return r.code; });
}
function readMinMax_() {
  const sh = sheetWith_(MINMAX_SHEET, MINMAX_HEADERS), n = sh.getLastRow() - 1, out = {};
  if (n <= 0) return out;
  sh.getRange(2, 1, n, MINMAX_HEADERS.length).getValues().forEach(function (r, i) {
    const c = String(r[0]).trim(); if (c) out[c] = { min: r[1] === '' ? null : Number(r[1]), max: r[2] === '' ? null : Number(r[2]), by: String(r[3] || ''), at: ts_(r[4]), row: i + 2 };
  });
  return out;
}
/** ข้อมูลทั้งหมดของหน้า 🚚 เติมพาร์ท ในครั้งเดียว */
function getRefillData() {
  const stock = getLocStock();
  let t0 = '';
  Object.keys(stock).forEach(function (l) { const t = stock[l].cat || stock[l].at; if (t && (!t0 || t < t0)) t0 = t; });
  const sh = pickSheet_(), n = sh.getLastRow() - 1, picks = [];
  if (n > 0) sh.getRange(2, 1, n, PICK_HEADERS.length).getValues().forEach(function (r) {
    if (String(r[5]) !== 'picked') return;
    const at = ts_(r[7]); if (t0 && at < t0) return;
    picks.push({ id: String(r[0]), key: String(r[1]), code: String(r[2]).trim(), qty: Number(r[3]) || 0, at: at });
  });
  const mm = readMinMax_();
  Object.keys(mm).forEach(function (c) { delete mm[c].row; });
  return { stock: stock, picks: picks, moves: readMoves_(), minmax: mm, packs: readPacks_(), at: now_() };
}
/** Packing ล่าสุดต่อ Part จากการนับสต๊อก (ชิ้น/กล่อง หรือ ชิ้น/ถุง) → { code: { per, at, loc } } ใช้ปัดยอดเติมให้เต็มแพ็ค */
function readPacks_() {
  const sh = stkCntSheet_(), n = sh.getLastRow() - 1, out = {};
  if (n > 0) sh.getRange(2, 1, n, 12).getValues().forEach(function (r) {   // ไม่มีการนับเลย ก็ยังต้องใช้ Packing ที่แก้เอง (ด้านล่าง)
    const code = String(r[3]).trim().toUpperCase(); if (!code) return;
    let per = Number(r[7]) || 0;
    if (!per) { const c = parseCalc_(r[9]); per = c ? Number(c.per) || 0 : 0; }
    if (!(per > 0)) return;
    const at = ts_(r[11]);
    if (!out[code] || at >= out[code].at) out[code] = { per: per, at: at, loc: String(r[1]).trim(), src: 'count' };
  });
  const man = readPackEdits_();
  Object.keys(man).forEach(function (c) { if (!out[c] || man[c].at >= out[c].at) out[c] = { per: man[c].per, at: man[c].at, by: man[c].by, src: 'edit' }; });
  return out;
}
function readPackEdits_() {
  const sh = sheetWith_(PACK_SHEET, PACK_HEADERS), n = sh.getLastRow() - 1, out = {};
  if (n <= 0) return out;
  sh.getRange(2, 1, n, PACK_HEADERS.length).getValues().forEach(function (r, i) {
    const c = String(r[0]).trim().toUpperCase(), per = Number(r[1]) || 0;
    if (c && per > 0) out[c] = { per: per, by: String(r[2] || ''), at: ts_(r[3]), row: i + 2 };
  });
  return out;
}
/** หน้าเว็บส่งยอด Kingdee ใน 线边库 (ต่อ Part) ของรอบ snapshot ใหม่ → ยอดที่เพิ่มจากรอบก่อน = WH โอนเข้า
 *  Part ที่ไม่เคยเห็นมาก่อน = ตั้งต้น (ไม่นับเป็นโอนเข้า) · คืน moves ทั้งหมด */
function syncKdLine(by, snap, sums, ws) {
  snap = String(snap || ''); sums = sums || {}; const hasWs = !!ws; ws = ws || {};
  const t = new Date(snap);
  if (!snap || isNaN(t)) throw new Error('snapshot ไม่ถูกต้อง');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties(), last = props.getProperty('KDLINE_SNAP') || '';
    if (last && new Date(last) >= t) return readMoves_();   // รอบนี้ (หรือใหม่กว่า) บันทึกไปแล้ว
    const sh = sheetWith_(KDLINE_SHEET, KDLINE_HEADERS), n = sh.getLastRow() - 1, prev = {}, prevWs = {};
    if (sh.getRange(1, 4).getValue() !== 'workshop_qty') sh.getRange(1, 1, 1, KDLINE_HEADERS.length).setValues([KDLINE_HEADERS]);
    if (n > 0) sh.getRange(2, 1, n, 4).getValues().forEach(function (r) { const c = String(r[0]).trim(); if (c) { prev[c] = Number(r[1]) || 0; if (r[3] !== '') prevWs[c] = Number(r[3]) || 0; } });
    const at = Utilities.formatDate(t, TZ, "yyyy-MM-dd'T'HH:mm:ss"), moves = [], rows = [];
    Object.keys(prev).forEach(function (c) { if (!(c in sums)) sums[c] = prev[c]; if (!(c in ws) && c in prevWs) ws[c] = prevWs[c]; });   // Part ที่ไม่ได้ส่งมา = คงเดิม
    Object.keys(sums).forEach(function (k) {
      const c = cleanId_(k, 40).toUpperCase(), q = Math.round((Number(sums[k]) || 0) * 1000) / 1000;
      if (!c) return;
      const w = hasWs && k in ws ? Math.round((Number(ws[k]) || 0) * 1000) / 1000 : (c in prevWs ? prevWs[c] : '');
      rows.push([c, q, at, w]);
      // ย้ายจาก H9 Workshop → 线边库 (Workshop ลด) ไม่ใช่ของเข้าใหม่ — หักออก (ยอด Workshop รวมในยอดตั้งต้นแล้ว)
      const wsDec = w !== '' && c in prevWs ? Math.max(0, prevWs[c] - w) : 0, inc = c in prev ? q - prev[c] - wsDec : 0;
      if (last && c in prev && inc > 1e-6) moves.push([at, 'kdin', c, Math.round(inc * 1000) / 1000, '', 'Kingdee', 'โอนเข้า H9组装-线边库 ' + prev[c] + ' → ' + q + (wsDec ? ' (หักย้ายจาก Workshop ' + wsDec + ')' : '')]);
    });
    if (n > 0) sh.getRange(2, 1, n, 4).clearContent();
    if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);
    if (moves.length) { const ms = sheetWith_(STK_MOVE_SHEET, STK_MOVE_HEADERS); ms.getRange(ms.getLastRow() + 1, 1, moves.length, STK_MOVE_HEADERS.length).setValues(moves); }
    props.setProperty('KDLINE_SNAP', snap);
    return readMoves_();
  } finally { lock.releaseLock(); }
}
/** แก้ Packing ของ Part (ใส่ผิดตอนนับ) → คืน packs ทั้งหมด */
function setPack(by, code, per) {
  by = cleanBy_(by); code = cleanId_(code, 40).toUpperCase(); per = Number(per);
  if (!code) throw new Error('ไม่มีรหัส Part');
  if (!isFinite(per) || per <= 0) throw new Error('Packing ต้องมากกว่า 0');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheetWith_(PACK_SHEET, PACK_HEADERS), cur = readPackEdits_()[code], row = [code, per, by, now_()];
    if (cur) sh.getRange(cur.row, 1, 1, PACK_HEADERS.length).setValues([row]); else sh.appendRow(row);
    return readPacks_();
  } finally { lock.releaseLock(); }
}
/** Warehouse เติมของ (refill, qty บวก) หรือปรับยอด (adjust, บวก/ลบ) */
function addStockMove(by, m) {
  by = cleanBy_(by); m = m || {};
  const type = m.type === 'adjust' ? 'adjust' : 'refill', code = cleanId_(m.code, 40).toUpperCase(), qty = Number(m.qty);
  if (!code || !isFinite(qty) || !qty || (type === 'refill' && qty < 0)) throw new Error('ข้อมูลการเติมไม่ถูกต้อง');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheetWith_(STK_MOVE_SHEET, STK_MOVE_HEADERS).appendRow([now_(), type, code, qty, cleanId_(m.loc, 20), by, cleanId_(m.note, 200)]);
    return readMoves_();
  } finally { lock.releaseLock(); }
}
/** ตั้งจุดสั่งเติม Min / Max ของ Part (ว่าง = ไม่ตั้ง) */
function setMinMax(by, code, min, max) {
  by = cleanBy_(by); code = cleanId_(code, 40).toUpperCase();
  const f = function (v) { return v === '' || v == null ? '' : Math.max(0, Number(v) || 0); };
  min = f(min); max = f(max);
  if (!code) throw new Error('ไม่มีรหัส Part');
  if (min !== '' && max !== '' && max < min) throw new Error('Max ต้องไม่น้อยกว่า Min');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheetWith_(MINMAX_SHEET, MINMAX_HEADERS), cur = readMinMax_()[code], row = [code, min, max, by, now_()];
    if (cur) sh.getRange(cur.row, 1, 1, MINMAX_HEADERS.length).setValues([row]); else sh.appendRow(row);
    const out = readMinMax_(); Object.keys(out).forEach(function (c) { delete out[c].row; });
    return out;
  } finally { lock.releaseLock(); }
}
