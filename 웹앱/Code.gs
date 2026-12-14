/**
 * 주문형 발주 자동채번 - 구글 시트 저장소 (Apps Script 웹 앱)
 *
 * 화면(index.html)이 이 웹 앱 주소로 요청을 보내면, 이 스크립트가 붙어 있는 구글 시트에
 * 발주 데이터를 저장하고 돌려줍니다. 번호 발급(채번)은 한 번에 한 명씩만 하도록
 * LockService 와 '채번 잠금(lease)'으로 순서를 지킵니다.
 *
 * 시트 구성 (처음 요청 때 자동으로 만들어짐)
 *   발주리스트      : 사람이 보는 표. 저장할 때마다 자동으로 다시 그려집니다. (여기서 고쳐도 화면에 반영되지 않음)
 *   사용금지번호    : 사람이 보는 표.
 *   _lines, _models, _inout, _meta, _drawings : 실제 저장소(숨김). 직접 고치지 마세요.
 *
 * 비밀 값은 없습니다. 웹 앱 주소를 아는 사람은 누구나 읽고 쓸 수 있으니 주소는 함께 쓰는 사람에게만 알려 주세요.
 */

var VERSION = '2026-12-14';
var CHUNK = 45000;                 // 한 칸에 넣는 최대 글자 수 (구글 시트 한 칸 한도 50,000자)
var SNAP_COLS = ['lines', 'models', 'inout', 'meta'];   // 화면이 자동으로 받아 가는 묶음 (도면은 필요할 때만)
var ALL_COLS = SNAP_COLS.concat(['drawings']);

/* ---------------- 입구 ---------------- */

function doGet() {
  return out_({ ok: true, app: 'chaebeon-sheet', version: VERSION, rev: getRev_(),
    message: '자동채번 웹 앱이 작동 중입니다. 이 주소를 화면 링크에 붙여 쓰세요.' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: '요청을 읽을 수 없습니다.' }); }
  try {
    return out_(handle_(req));
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err), code: err && err.code || '' });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(q) {
  switch (q.op) {
    case 'ping': return { ok: true, version: VERSION, rev: getRev_() };
    case 'snapshot': return snapshot_(q.since);
    case 'get': return { ok: true, doc: getDoc_(q.path) };
    case 'query': return { ok: true, docs: query_(q.col, q.field, q.value) };
    case 'set': return write_([{ op: 'set', path: q.path, data: q.data }]);
    case 'update': return write_([{ op: 'update', path: q.path, data: q.data }]);
    case 'delete': return write_([{ op: 'delete', path: q.path }]);
    case 'batch': return write_(q.ops || []);
    case 'acquire': return acquire_(q.path, q.holder, q.ttlMs, q.data);
    case 'commit': return write_(q.ops || [], { lock: q.lock, holder: q.holder });
    case 'seed': return seed_(q);
  }
  throw new Error('알 수 없는 요청: ' + q.op);
}

/* ---------------- 잠금 ---------------- */

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) { var e = new Error('시트가 바쁩니다. 잠시 후 다시 시도해 주세요.'); e.code = 'unavailable'; throw e; }
  try { return fn(); } finally { lock.releaseLock(); }
}

function props_() { return PropertiesService.getScriptProperties(); }
// 변경 번호(rev): 화면이 몇 초마다 '바뀐 것 있나' 물을 때 쓰는 값. 속성 저장소 하루 한도를 아끼려고 캐시에 먼저 둡니다.
function getRev_() {
  var c = CacheService.getScriptCache().get('rev');
  if (c !== null && c !== undefined) return Number(c);
  var v = String(props_().getProperty('rev') || 0);
  CacheService.getScriptCache().put('rev', v, 21600);
  return Number(v);
}
function bumpRev_() {
  var r = Number(props_().getProperty('rev') || 0) + 1;
  props_().setProperty('rev', String(r));
  CacheService.getScriptCache().put('rev', String(r), 21600);
  return r;
}

function leaseKey_(path) { return 'lease:' + path; }
function readLease_(path) {
  var v = props_().getProperty(leaseKey_(path));
  return v ? JSON.parse(v) : null;
}

/** 채번 잠금: 비어 있거나, 시간이 지났거나, 내가 잡고 있으면 잡는다(연장). */
function acquire_(path, holder, ttlMs, data) {
  if (!path || !holder) throw new Error('잠금 정보가 없습니다.');
  ttlMs = Math.max(500, Math.min(Number(ttlMs) || 15000, 120000));
  return withLock_(function () {
    var now = Date.now(), cur = readLease_(path);
    if (cur && cur.holder !== holder && cur.exp > now) return { ok: true, acquired: false, holder: cur.holder, expiresAt: cur.exp };
    var nd = (cur && cur.holder === holder) ? (cur.data || {}) : {};
    if (data) for (var k in data) nd[k] = data[k];
    var lease = { holder: holder, exp: now + ttlMs, data: nd };
    props_().setProperty(leaseKey_(path), JSON.stringify(lease));
    return { ok: true, acquired: true, expiresAt: lease.exp };
  });
}

/* ---------------- 저장소 시트 ---------------- */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function store_(col, create) {
  if (ALL_COLS.indexOf(col) < 0) throw new Error('저장할 수 없는 묶음: ' + col);
  var name = '_' + col, sh = ss_().getSheetByName(name);
  if (!sh && create) {
    sh = ss_().insertSheet(name);
    sh.getRange(1, 1, 1, 3).setValues([['id', '수정시각', '데이터(JSON) - 직접 고치지 마세요. 길면 오른쪽 칸으로 이어집니다.']]);
    sh.setFrozenRows(1);
    sh.hideSheet();
  }
  return sh;
}

function split_(path) {
  var i = String(path || '').indexOf('/');
  if (i < 1) throw new Error('잘못된 경로: ' + path);
  return { col: path.slice(0, i), id: path.slice(i + 1) };
}

/** 묶음 전체 읽기 → { id: {데이터}, ... } 와 행 번호 */
function readCol_(col) {
  var sh = store_(col, false), docs = {}, rows = {};
  if (!sh || sh.getLastRow() < 2) return { docs: docs, rows: rows, sh: sh };
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(3, sh.getLastColumn())).getValues();
  for (var r = 0; r < v.length; r++) {
    var id = String(v[r][0]);
    if (!id) continue;
    var txt = '';
    for (var c = 2; c < v[r].length; c++) { if (v[r][c] === '' || v[r][c] === null) break; txt += String(v[r][c]); }
    try { docs[id] = JSON.parse(txt); rows[id] = r + 2; } catch (e) { /* 깨진 행은 건너뜀 */ }
  }
  return { docs: docs, rows: rows, sh: sh };
}

function rowFor_(id, data) {
  var s = JSON.stringify(data), row = ["'" + id, new Date()];
  for (var i = 0; i < s.length; i += CHUNK) row.push("'" + s.slice(i, i + CHUNK));
  if (row.length < 3) row.push("'{}");
  return row;
}

function snapshot_(since) {
  var rev = getRev_();
  if (since !== undefined && since !== null && Number(since) === rev) return { ok: true, same: true, rev: rev };
  var cols = {};
  SNAP_COLS.forEach(function (c) { cols[c] = readCol_(c).docs; });
  return { ok: true, rev: rev, cols: cols, seeded: !!cols.meta.seed };
}

function getDoc_(path) {
  var p = split_(path);
  if (p.col === 'locks') {
    var l = readLease_(path);
    return l ? { exists: true, data: l.data || {} } : { exists: false };
  }
  var d = readCol_(p.col).docs[p.id];
  return d ? { exists: true, data: d } : { exists: false };
}

function query_(col, field, value) {
  var docs = readCol_(col).docs, out = [];
  for (var id in docs) if (!field || docs[id][field] === value) out.push({ id: id, data: docs[id] });
  return out;
}

/** 쓰기 묶음. guard 가 있으면 채번 잠금을 그 사람이 잡고 있을 때만 쓴다(다 쓰거나 하나도 안 쓰거나). */
function write_(ops, guard) {
  return withLock_(function () {
    if (guard) {
      var l = readLease_(guard.lock);
      if (!l || l.holder !== guard.holder || l.exp <= Date.now()) {
        var e = new Error('저장 도중 15초 넘게 연결이 끊겨(절전·네트워크 지연 등) 등록을 멈췄습니다. 다시 눌러 등록해 주세요.');
        e.code = 'lock-lost'; throw e;
      }
    }
    applyOps_(ops);
    return { ok: true, rev: bumpRev_() };
  });
}

function applyOps_(ops) {
  var byCol = {};
  ops.forEach(function (o) { var p = split_(o.path); (byCol[p.col] = byCol[p.col] || []).push({ op: o.op, id: p.id, data: o.data }); });
  var touched = {};
  Object.keys(byCol).forEach(function (col) {
    var cur = readCol_(col), sh = cur.sh || store_(col, true), docs = cur.docs, rows = cur.rows;
    var appendRows = [], appendAt = {}, dels = [];
    byCol[col].forEach(function (o) {
      if (o.op === 'delete') {
        if (appendAt[o.id] !== undefined) { appendRows[appendAt[o.id]] = null; delete appendAt[o.id]; }
        else if (rows[o.id]) { dels.push(rows[o.id]); delete rows[o.id]; }
        delete docs[o.id]; return;
      }
      var d;
      if (o.op === 'update') {
        if (!docs[o.id]) { var e = new Error('없는 항목이라 고칠 수 없습니다: ' + col + '/' + o.id); e.code = 'not-found'; throw e; }
        d = docs[o.id]; for (var k in o.data) { if (o.data[k] === null) delete d[k]; else d[k] = o.data[k]; }
      } else d = o.data || {};
      docs[o.id] = d;
      var row = rowFor_(o.id, d);
      if (appendAt[o.id] !== undefined) appendRows[appendAt[o.id]] = row;
      else if (rows[o.id]) {
        var r = rows[o.id], w = Math.max(sh.getLastColumn(), row.length);
        sh.getRange(r, 1, 1, w).clearContent();
        sh.getRange(r, 1, 1, row.length).setValues([row]);
      } else { appendAt[o.id] = appendRows.length; appendRows.push(row); }
    });
    appendRows = appendRows.filter(function (r) { return r; });
    if (appendRows.length) {
      var w = 0; appendRows.forEach(function (r) { w = Math.max(w, r.length); });
      appendRows = appendRows.map(function (r) { while (r.length < w) r.push(''); return r; });
      sh.getRange(sh.getLastRow() + 1, 1, appendRows.length, w).setValues(appendRows);
    }
    dels.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
    touched[col] = docs;
  });
  if (touched.lines) drawList_(touched.lines);
  if (touched.meta && byCol.meta.some(function (o) { return o.id === 'reserved'; })) drawReserved_(touched.meta.reserved);
}

/* ---------------- 처음 데이터 넣기 ---------------- */

function seed_(q) {
  return withLock_(function () {
    if (readCol_('meta').docs.seed) return { ok: true, seeded: false, rev: getRev_() };
    var ops = [];
    (q.lines || []).forEach(function (r) { var d = clone_(r); delete d.id; ops.push({ op: 'set', path: 'lines/' + r.id, data: d }); });
    (q.models || []).forEach(function (r) { var d = clone_(r); delete d.id; ops.push({ op: 'set', path: 'models/' + r.id, data: d }); });
    if (q.models && q.models.length) ops.push({ op: 'set', path: 'meta/models', data: { seeded: true } });
    if (q.reserved) ops.push({ op: 'set', path: 'meta/reserved', data: { codes: q.reserved, at: new Date().toISOString() } });
    ops.push({ op: 'set', path: 'meta/seed', data: { at: new Date().toISOString(), lines: (q.lines || []).length } });
    applyOps_(ops);
    return { ok: true, seeded: true, rev: bumpRev_() };
  });
}

function clone_(o) { return JSON.parse(JSON.stringify(o)); }

/* ---------------- 사람이 보는 표 ---------------- */

var LIST_COLS = [
  ['no', '발주번호'], ['date', '발주일'], ['cust', '납품처'], ['orderer', '발주자'], ['mgr', '담당자'], ['tel', '연락처'],
  ['due', '납품요청일'], ['ship', '출고월'], ['line', '줄'], ['model', '모델명'], ['qty', '수량'], ['body', '사용몸체'],
  ['bodyNote', '기계실'], ['special', '특주진행여부'], ['cool', '간냉/직냉'], ['topChange', '상판변경여부'],
  ['bodySize', '몸체 규격'], ['topSize', '상판 규격'], ['topNote', '상판 특이사항'], ['code', '채번코드'],
  ['status', '상태'], ['note', '비고'], ['memo', '메모'], ['mailed', '메일'], ['at', '등록시각']
];

function cell_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'boolean') return v ? 'O' : '';
  if (typeof v === 'number') return v;
  return "'" + String(v);
}

function sheetNamed_(name, idx) {
  var sh = ss_().getSheetByName(name);
  if (!sh) { sh = ss_().insertSheet(name, idx); }
  return sh;
}

function drawList_(docs) {
  var list = Object.keys(docs).map(function (id) { var d = docs[id]; d.__id = id; return d; });
  list.sort(function (a, b) { return (a.year - b.year) || String(a.no).localeCompare(String(b.no)) || (a.line - b.line) || String(a.__id).localeCompare(String(b.__id)); });
  var head = LIST_COLS.map(function (c) { return c[1]; }).concat(['년도', 'id']);
  var rows = list.map(function (d) {
    var r = LIST_COLS.map(function (c) { return cell_(d[c[0]]); });
    r.push(d.year || ''); r.push("'" + d.__id); delete d.__id; return r;
  });
  var sh = sheetNamed_('발주리스트', 0);
  sh.clearContents();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#ffd84a');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
}

function drawReserved_(doc) {
  var codes = (doc && doc.codes) || [];
  var sh = sheetNamed_('사용금지번호', 1);
  sh.clearContents();
  sh.getRange(1, 1, 1, 3).setValues([['채번코드', '발주번호', '거래처']]).setFontWeight('bold').setBackground('#ffd84a');
  if (codes.length) sh.getRange(2, 1, codes.length, 3).setValues(codes.map(function (c) { return [cell_(c.code), cell_(c.no), cell_(c.cust)]; }));
  sh.setFrozenRows(1);
}

/** 시트 메뉴에서 직접 실행: 보기 표 다시 그리기 */
function 보기표_다시그리기() {
  drawList_(readCol_('lines').docs);
  drawReserved_(readCol_('meta').docs.reserved);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('자동채번').addItem('보기 표 다시 그리기', '보기표_다시그리기').addToUi();
}
