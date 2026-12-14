/**
 * 주문형(상판변경) 발주 · 자동채번 스크립트 (구글 스프레드시트용)
 * 설치: 확장 프로그램 > Apps Script 에 이 파일(Code.gs)과 Dialog.html 을 붙여넣고 저장 → 시트 새로고침.
 */

// ===== 시트/열 설정 =====
var SH_LIST = '발주리스트', SH_FORM = '발주서', SH_CODE = '기종코드표', SH_EXC = '예외모델', SH_SET = '설정';
var HEADER_ROW = 4;            // 발주리스트 머리글 행
var MAX_LINES = 5;             // 발주서 1장당 줄 수
var PDF_FOLDER = '주문형 발주서 PDF';
// 발주리스트 열 순서 (1부터). 열을 바꾸면 여기와 시트를 같이 바꾸세요.
var COL = { 구분:1, 발주번호:2, 발주일:3, 납품처:4, 발주자:5, 담당자:6, 납기요청일:7, 출고월:8, 모델명:9, 수량:10,
  사용몸체:11, 채번코드:12, 상태:13, 특주:14, 냉각:15, 몸체규격:16, 상판변경:17, 몸체특이:18, 상판규격:19,
  상판특이:20, 참고사항:21, 비고:22, 취소된채번:23, 등록자:24, 등록시각:25, 라인키:26 };
var NCOL = 26;

// ================= 순수 로직 (시트와 무관, 테스트 가능) =================
var MONTH_CODES = '123456789ABC';

/** 모델명 → 조회키 "형식|폭". 예: LMT-1520RS3 → "LMT-RS3|1500", LMTB-910RS → "LMTB-RS|900" */
function modelKey(model) {
  var m = String(model || '').trim().toUpperCase();
  var mt = m.match(/^([A-Z]+)-(\d{3,4})(.*)$/);
  if (!mt) return null;
  var digits = mt[2];
  var width = parseInt(digits.slice(0, digits.length - 2), 10) * 100;
  return mt[1] + '-' + mt[3].trim() + '|' + width;
}

/** 기종코드 찾기: 예외모델(모델명 그대로) 우선, 다음 기종코드표 */
function lookupKind(model, codeMap, excMap) {
  var m = String(model || '').trim().toUpperCase();
  if (excMap[m]) return excMap[m];
  var k = modelKey(m);
  return (k && codeMap[k]) ? codeMap[k] : null;
}

/** 날짜 해석: Date 또는 "2026-12-13", "2026.12.13", "26/12/13" 등. 실패하면 null (ASAP 등) */
function toDate(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  var s = String(v || '').trim();
  var mt = s.match(/^(\d{2,4})[-.\/년\s]+(\d{1,2})[-.\/월\s]+(\d{1,2})/);
  if (!mt) return null;
  var y = parseInt(mt[1], 10); if (y < 100) y += 2000;
  return new Date(y, parseInt(mt[2], 10) - 1, parseInt(mt[3], 10));
}

/** 출고월(채번 월) 결정: 수동지정 > 납기요청일 > 발주일. 반환 {y, m} */
function shipMonth(manual, due, orderDate) {
  if (manual) {
    var mt = String(manual).match(/(\d{4})\D+(\d{1,2})/);
    if (manual instanceof Date) return { y: manual.getFullYear(), m: manual.getMonth() + 1 };
    if (mt) return { y: +mt[1], m: +mt[2] };
  }
  var d = toDate(due) || toDate(orderDate);
  return d ? { y: d.getFullYear(), m: d.getMonth() + 1 } : null;
}

/** 채번 접두 (9자리): 바이어 + 기종 + 고정값 + 년도 + 월 */
function makePrefix(buyer, kind, fixed, yearCodes, sm) {
  var yc = yearCodes[sm.y];
  if (!yc) throw new Error(sm.y + '년 코드가 설정 시트에 없습니다.');
  return buyer + kind + fixed + yc + MONTH_CODES.charAt(sm.m - 1);
}

/** 채번코드 → {prefix, start, end}. "FS24A94LC00005~6" (수량 2) 형태 처리 */
function parseCode(code, qty) {
  var s = String(code || '').trim();
  var mt = s.match(/^(.{9})(\d{5})(?:~(\d+))?$/);
  if (!mt) return null;
  var start = parseInt(mt[2], 10);
  var end = mt[3] ? parseInt(mt[3], 10) : start + Math.max(parseInt(qty, 10) || 1, 1) - 1;
  if (end < start) end = start + Math.max(parseInt(qty, 10) || 1, 1) - 1;
  return { prefix: mt[1], start: start, end: end };
}

/** 사용 중인 번호에서 qty개가 연속으로 비어 있는 가장 작은 시작번호 (취소로 빈 번호를 먼저 재사용) */
function freeStart(usedSet, qty) {
  var s = 1;
  while (true) {
    var ok = true;
    for (var i = 0; i < qty; i++) { if (usedSet[s + i]) { ok = false; s = s + i + 1; break; } }
    if (ok) return s;
  }
}

function formatCode(prefix, start, qty) {
  var z = ('00000' + start).slice(-5);
  return prefix + z + (qty > 1 ? '~' + (start + qty - 1) : '');
}

/** 발주번호: 발주월 기준 MM-NNN. existing = [{no, date}] */
function nextOrderNo(existing, orderDate) {
  var y = orderDate.getFullYear(), m = orderDate.getMonth() + 1;
  var mm = ('0' + m).slice(-2), max = 0;
  existing.forEach(function (e) {
    var mt = String(e.no || '').match(/^(\d{2})-(\d+)$/);
    var d = toDate(e.date);
    if (mt && +mt[1] === m && (!d || d.getFullYear() === y)) {
      max = Math.max(max, parseInt(mt[2], 10));
    }
  });
  return mm + '-' + ('00' + (max + 1)).slice(-3);
}

/**
 * 한 건 등록 계산 (시트 쓰기 전 단계). rows = 발주리스트 데이터(2차원, 머리글 제외)
 * order = {orderDate, due, manualShip, lines:[{model, qty, exclude}]}
 * 반환 {orderNo, ship, codes:[...]} 또는 에러 throw
 */
function planOrder(rows, order, cfg) {
  var used = {};  // prefix -> {n:true}
  var existing = [];
  rows.forEach(function (r) {
    var no = r[COL.발주번호 - 1];
    if (no !== '' && no != null) existing.push({ no: no, date: r[COL.발주일 - 1] });
    if (r[COL.상태 - 1] === '취소') return;
    var p = parseCode(r[COL.채번코드 - 1], r[COL.수량 - 1]);
    if (!p) return;
    used[p.prefix] = used[p.prefix] || {};
    for (var n = p.start; n <= p.end; n++) used[p.prefix][n] = true;
  });
  var od = toDate(order.orderDate);
  if (!od) throw new Error('발주일을 입력하세요.');
  var sm = shipMonth(order.manualShip, order.due, od);
  var errs = [];
  var codes = order.lines.map(function (ln) {
    if (ln.exclude) return { code: '', status: '채번제외' };
    var kind = lookupKind(ln.model, cfg.codeMap, cfg.excMap);
    if (!kind) { errs.push(ln.model); return null; }
    var qty = Math.max(parseInt(ln.qty, 10) || 1, 1);
    var prefix = makePrefix(cfg.buyer, kind, cfg.fixed, cfg.yearCodes, sm);
    used[prefix] = used[prefix] || {};
    var s = freeStart(used[prefix], qty);
    for (var n = s; n < s + qty; n++) used[prefix][n] = true;
    return { code: formatCode(prefix, s, qty), status: '정상' };
  });
  if (errs.length) throw new Error('기종코드를 찾을 수 없는 모델명: ' + errs.join(', ') +
    '\n모델명을 확인하거나 예외모델 시트에 추가한 뒤 다시 등록하세요.');
  return { orderNo: nextOrderNo(existing, od), ship: sm.y + '-' + ('0' + sm.m).slice(-2), codes: codes };
}

// ================= 시트 연동 =================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('📋 자동채번')
    .addItem('새 발주 등록', 'showDialog')
    .addItem('발주서 PDF 만들기', 'menuPdf')
    .addSeparator()
    .addItem('발주 취소 (발주번호 또는 선택한 줄)', 'menuCancel')
    .addSeparator()
    .addItem('처음 설정 (관리자 1회)', 'setup')
    .addToUi();
}

function showDialog() {
  var html = HtmlService.createHtmlOutputFromFile('Dialog').setWidth(1180).setHeight(640);
  SpreadsheetApp.getUi().showModalDialog(html, '새 발주 등록 · 자동채번');
}

function readConfig_() {
  var ss = SpreadsheetApp.getActive();
  var set = ss.getSheetByName(SH_SET);
  var cfg = { buyer: String(set.getRange('B2').getValue()).trim(), fixed: String(set.getRange('B3').getValue()).trim(),
              yearCodes: {}, codeMap: {}, excMap: {} };
  set.getRange('A7:B40').getValues().forEach(function (r) { if (r[0] && r[1]) cfg.yearCodes[+r[0]] = String(r[1]).trim(); });
  ss.getSheetByName(SH_CODE).getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0] && r[4]) cfg.codeMap[String(r[0]).trim().toUpperCase()] = String(r[4]).trim();
  });
  ss.getSheetByName(SH_EXC).getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0] && r[1]) cfg.excMap[String(r[0]).trim().toUpperCase()] = String(r[1]).trim();
  });
  return cfg;
}

function listRows_(sh) {
  var last = sh.getLastRow();
  if (last <= HEADER_ROW) return [];
  return sh.getRange(HEADER_ROW + 1, 1, last - HEADER_ROW, NCOL).getValues();
}

/** 등록 창에서 모델명 입력 시 미리보기 (번호는 등록 순간에 확정) */
function previewKind(model) {
  var cfg = readConfig_();
  var k = lookupKind(model, cfg.codeMap, cfg.excMap);
  return k ? ('기종코드 ' + k) : '⚠ 기종코드 없음';
}

/** 등록: 잠금 → 번호 계산 → 리스트에 추가. 여러 명이 동시에 눌러도 한 명씩 처리됨 */
function registerOrder(order) {
  order.lines = (order.lines || []).filter(function (l) { return String(l.model || '').trim() !== ''; });
  if (!order.lines.length) throw new Error('모델명을 한 줄 이상 입력하세요.');
  if (order.lines.length > MAX_LINES) throw new Error('발주서 1장에 ' + MAX_LINES + '줄까지 입력할 수 있습니다.');
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('다른 사람이 등록 중입니다. 잠시 후 다시 눌러 주세요.');
  try {
    var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SH_LIST);
    var cfg = readConfig_();
    var plan = planOrder(listRows_(sh), order, cfg);
    var od = toDate(order.orderDate), dueD = toDate(order.due);
    var who = Session.getActiveUser().getEmail() || '';
    var now = new Date();
    var out = order.lines.map(function (ln, i) {
      var r = new Array(NCOL).fill('');
      r[COL.구분 - 1] = '프'; r[COL.발주번호 - 1] = plan.orderNo; r[COL.발주일 - 1] = od;
      r[COL.납품처 - 1] = order.customer || ''; r[COL.발주자 - 1] = order.orderer || ''; r[COL.담당자 - 1] = order.manager || '';
      r[COL.납기요청일 - 1] = dueD || (order.due || ''); r[COL.출고월 - 1] = plan.ship;
      r[COL.모델명 - 1] = String(ln.model).trim().toUpperCase(); r[COL.수량 - 1] = Math.max(parseInt(ln.qty, 10) || 1, 1);
      r[COL.사용몸체 - 1] = ln.body || ''; r[COL.채번코드 - 1] = plan.codes[i].code; r[COL.상태 - 1] = plan.codes[i].status;
      r[COL.특주 - 1] = ln.special || ''; r[COL.냉각 - 1] = ln.cooling || ''; r[COL.몸체규격 - 1] = ln.bodySize || '';
      r[COL.상판변경 - 1] = ln.topChange || ''; r[COL.몸체특이 - 1] = ln.bodyNote || ''; r[COL.상판규격 - 1] = ln.topSize || '';
      r[COL.상판특이 - 1] = ln.topNote || ''; r[COL.참고사항 - 1] = i === 0 ? (order.note || '') : '';
      r[COL.등록자 - 1] = who; r[COL.등록시각 - 1] = now; r[COL.라인키 - 1] = plan.orderNo + '#' + (i + 1);
      return r;
    });
    var start = sh.getLastRow() + 1;
    var rng = sh.getRange(start, 1, out.length, NCOL);
    sh.getRange(start, COL.발주번호, out.length, 1).setNumberFormat('@');
    sh.getRange(start, COL.출고월, out.length, 1).setNumberFormat('@');
    sh.getRange(start, COL.라인키, out.length, 1).setNumberFormat('@');
    rng.setValues(out);
    SpreadsheetApp.flush();
    return { orderNo: plan.orderNo, ship: plan.ship,
             lines: out.map(function (r) { return { model: r[COL.모델명 - 1], qty: r[COL.수량 - 1], code: r[COL.채번코드 - 1] || '(채번제외)' }; }) };
  } finally {
    lock.releaseLock();
  }
}

/** 취소: 발주번호는 남기고 상태=취소, 채번코드는 비워서 다음 발주에 재부여되게 함 */
function cancelRows_(rowIdxs, reason) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('다른 사람이 작업 중입니다. 잠시 후 다시 시도하세요.');
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SH_LIST);
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    var who = Session.getActiveUser().getEmail() || '';
    rowIdxs.forEach(function (row) {
      var r = sh.getRange(row, 1, 1, NCOL).getValues()[0];
      if (r[COL.상태 - 1] === '취소') return;
      var code = r[COL.채번코드 - 1];
      sh.getRange(row, COL.상태).setValue('취소');
      if (code) sh.getRange(row, COL.취소된채번).setValue(code);
      sh.getRange(row, COL.채번코드).setValue('');
      sh.getRange(row, COL.비고).setValue((r[COL.비고 - 1] ? r[COL.비고 - 1] + ' / ' : '') + '취소 ' + stamp + ' ' + who + (reason ? ' (' + reason + ')' : ''));
    });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}

function menuCancel() {
  var ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SH_LIST);
  var rows = [];
  var act = ss.getActiveSheet();
  if (act.getName() === SH_LIST && act.getActiveRange().getRow() > HEADER_ROW) {
    var ar = act.getActiveRange();
    for (var i = 0; i < ar.getNumRows(); i++) rows.push(ar.getRow() + i);
    var no = sh.getRange(rows[0], COL.발주번호).getDisplayValue();
    var ok = ui.alert('선택한 ' + rows.length + '줄을 취소할까요? (발주번호 ' + no + ')\n채번코드는 비워지고 다음 발주에 다시 부여됩니다.', ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;
  } else {
    var res = ui.prompt('발주 취소', '취소할 발주번호를 입력하세요 (예: 11-047). 그 발주의 모든 줄이 취소됩니다.', ui.ButtonSet.OK_CANCEL);
    if (res.getSelectedButton() !== ui.Button.OK) return;
    var target = res.getResponseText().trim();
    listRows_(sh).forEach(function (r, i) { if (String(r[COL.발주번호 - 1]) === target) rows.push(HEADER_ROW + 1 + i); });
    if (!rows.length) { ui.alert('발주번호 ' + target + ' 를 찾지 못했습니다.'); return; }
  }
  var why = ui.prompt('취소 사유 (선택)', '', ui.ButtonSet.OK).getResponseText();
  cancelRows_(rows, why);
  ui.alert(rows.length + '줄을 취소했습니다. 발주번호는 남고, 채번코드는 다음 발주에 다시 부여됩니다.');
}

/** 발주서 PDF: 발주서 시트를 임시로 복사해 번호를 넣고 PDF로 저장 (여러 명이 동시에 만들어도 서로 안 겹침) */
function makePdf(orderNo) {
  var ss = SpreadsheetApp.getActive();
  var tmpl = ss.getSheetByName(SH_FORM);
  var tmp = tmpl.copyTo(ss).setName('tmp_' + orderNo + '_' + new Date().getTime());
  try {
    tmp.getRange('C4').setValue(orderNo);
    SpreadsheetApp.flush();
    var cust = tmp.getRange('E6').getDisplayValue();
    var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf&size=A4&portrait=true&fitw=true' +
      '&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED&fzr=false' +
      '&gid=' + tmp.getSheetId() + '&r1=1&c1=1&r2=29&c2=9';
    var blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob();
    var it = DriveApp.getFoldersByName(PDF_FOLDER);
    var folder = it.hasNext() ? it.next() : DriveApp.createFolder(PDF_FOLDER);
    var file = folder.createFile(blob.setName(orderNo + '_프레쉬타운 주문형 발주서_' + cust + '.pdf'));
    return file.getUrl();
  } finally {
    ss.deleteSheet(tmp);
  }
}

function menuPdf() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('발주서 PDF', '발주번호를 입력하세요 (예: 11-047)', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var url = makePdf(res.getResponseText().trim());
  ui.showModalDialog(HtmlService.createHtmlOutput('<p style="font-family:sans-serif">PDF를 만들었습니다.</p><p><a href="' + url + '" target="_blank">PDF 열기</a></p>').setWidth(320).setHeight(120), '발주서 PDF');
}

/** 처음 설정: 권한 승인 + 자동 값 열에 '경고' 보호(실수로 고치면 경고창) */
function setup() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH_LIST);
  [COL.발주번호, COL.채번코드, COL.출고월, COL.라인키].forEach(function (c) {
    var p = sh.getRange(HEADER_ROW + 1, c, sh.getMaxRows() - HEADER_ROW, 1).protect();
    p.setDescription('자동채번 열 - 메뉴로만 변경').setWarningOnly(true);
  });
  var it = DriveApp.getFoldersByName(PDF_FOLDER); if (!it.hasNext()) DriveApp.createFolder(PDF_FOLDER);
  SpreadsheetApp.getUi().alert('설정 완료. 이제 📋 자동채번 > 새 발주 등록 을 사용하세요.');
}

if (typeof module !== 'undefined') module.exports = { modelKey: modelKey, lookupKind: lookupKind, toDate: toDate, shipMonth: shipMonth,
  makePrefix: makePrefix, parseCode: parseCode, freeStart: freeStart, formatCode: formatCode, nextOrderNo: nextOrderNo, planOrder: planOrder, COL: COL, NCOL: NCOL };
