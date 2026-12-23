// 운항품질 오딧 체크리스트 ↔ 구글 시트 연결 스크립트
// 설치: 구글 시트 → 확장 프로그램 → Apps Script → 이 내용을 붙여넣고 저장
//       → 함수 setup 실행(연결 키 확인) → 배포 → 새 배포 → 웹 앱
//         (실행 계정: 나 / 액세스: 모든 사용자) → 웹 앱 URL 복사
// 앱의 [백업·설정 → 구글 시트 연결]에 URL과 연결 키를 입력합니다.
// 연결 키를 아는 사람은 계획을 읽고 결과를 쓸 수 있으므로 심사원에게만 전달하세요.

function setup() {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('KEY', key);
  }
  Logger.log('연결 키: ' + key);
}

// 키를 바꾸고 싶을 때 실행 (기존 키는 더 이상 쓸 수 없음)
function resetKey() {
  PropertiesService.getScriptProperties().deleteProperty('KEY');
  setup();
}

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || req.key !== key) return reply({ ok: false, error: '연결 키가 맞지 않습니다' });
    if (req.action === 'plan') {
      var sheets = readPlanSheets();
      var ver = Utilities.base64Encode(Utilities.computeDigest(
        Utilities.DigestAlgorithm.MD5, JSON.stringify(sheets), Utilities.Charset.UTF_8));
      return reply(req.ver === ver ? { ok: true, ver: ver, unchanged: true } : { ok: true, ver: ver, sheets: sheets });
    }
    if (req.action === 'cps') return reply(readCpsFiles(req.ver));
    if (req.action === 'push') return reply({ ok: true, rows: pushResults(req) });
    return reply({ ok: false, error: '알 수 없는 요청' });
  } catch (err) {
    return reply({ ok: false, error: String(err && err.message || err) });
  }
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// 심사대장·스케줄 시트를 글자로 바꿔 보냄
function readPlanSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone(), out = {};
  ['심사대장', '스케줄', '심사원명부', '오디터별현황'].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    // 스케줄 탭은 '스케줄(Tango)'처럼 이름 뒤에 덧붙여도 읽음
    if (!sh && name === '스케줄') sh = ss.getSheets().filter(function (s) { return s.getName().indexOf('스케줄') === 0; })[0];
    if (!sh) return;
    // 명부는 화면에 보이는 글자 그대로 (사번 앞자리 0 유지)
    out[name] = (name === '심사원명부' ? sh.getDataRange().getDisplayValues() : sh.getDataRange().getValues()).map(function (row) {
      return row.map(function (v) {
        return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v);
      });
    });
  });
  return out;
}

// 드라이브의 CPS 심사 스케줄(auditList*.xls)을 그대로 보냄 (내용은 앱이 읽음)
function cpsFiles() {
  var it = DriveApp.searchFiles("title contains 'auditList' and trashed = false"), list = [];
  while (it.hasNext()) {
    var f = it.next();
    if (/^auditList.*\.xlsx?$/i.test(f.getName())) list.push(f);
  }
  // 오래된 것부터 → 같은 달은 최신 파일이 남음
  return list.sort(function (a, b) { return a.getLastUpdated() - b.getLastUpdated(); });
}

function readCpsFiles(known) {
  var files = cpsFiles();
  var ver = files.map(function (f) { return f.getId() + ':' + f.getLastUpdated().getTime(); }).join('|');
  if (known && known === ver) return { ok: true, ver: ver, unchanged: true };
  return { ok: true, ver: ver, files: files.map(function (f) {
    return { name: f.getName(), data: Utilities.base64Encode(f.getBlob().getBytes()) };
  }) };
}

// 편집기에서 한 번 실행: 드라이브 읽기 권한을 승인하고 찾은 파일을 확인
function checkCps() {
  Logger.log('CPS 파일: ' + cpsFiles().map(function (f) { return f.getName(); }).join(', '));
}

// 앱이 쓸 수 있는 시트만 허용 (계획 시트는 건드리지 않음)
function allowed(name) {
  return /취합$/.test(name) || ['LSA Data', 'SPI Data', 'CAR_PAR 관리'].indexOf(name) >= 0;
}

// 같은 Audit No.는 새 내용으로 바꾸므로 여러 번 보내도 중복되지 않음.
// 손으로 입력하는 칸(t.manual)에 적은 내용은 지우지 않음.
function pushResults(req) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), total = 0;
    req.tables.forEach(function (t) {
      var name = String(t.name);
      if (!allowed(name)) throw new Error('취합 시트만 쓸 수 있습니다: ' + name);
      writeTable(ss, name, t, req.audits);
      total += t.rows.length;
    });
    return total;
  } finally {
    lock.releaseLock();
  }
}

function writeTable(ss, name, t, audits) {
  var header = t.header.map(String), width = header.length;
  var spi = name === 'SPI Data';
  var headRow = spi ? 8 : 1;   // SPI Data: 1~5행 평균, 6~7행 구분, 8행 제목
  var noCol = -1, subCol = header.indexOf('Subsec.');
  header.forEach(function (h, i) { if (noCol < 0 && /^audit\s*no\.?$/i.test(h)) noCol = i; });
  if (noCol < 0) throw new Error('Audit No. 열이 없습니다');
  var manualFrom = width - (t.manual || []).length;   // LSA Data: 뒤쪽 칸
  var manualCols = [];
  if (name === 'CAR_PAR 관리') manualCols = (t.manual || []).map(function (m) { return header.indexOf(m); });
  else for (var m = manualFrom; m < width; m++) manualCols.push(m);

  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
  var last = sh.getLastRow();
  if (last >= headRow) {   // 다른 모양의 시트를 덮어쓰지 않음
    var cur = sh.getRange(headRow, 1, 1, width).getValues()[0];
    if (String(cur[noCol]).trim() !== header[noCol].trim())
      throw new Error("'" + name + "' 시트의 모양이 다릅니다. 시트 이름을 바꾼 뒤 다시 보내세요");
  }
  var old = [];
  if (last > headRow) {
    var range = sh.getRange(headRow + 1, 1, last - headRow, width);
    var values = range.getValues(), formulas = range.getFormulas();
    old = values.map(function (r, i) {
      return r.map(function (v, j) { return formulas[i][j] || v; });
    }).filter(function (r) { return r.some(function (v) { return v !== ''; }); });
  }
  var incoming = t.rows.map(function (r) {
    return header.map(function (_, i) { return r[i] === undefined ? '' : r[i]; });
  });
  var rows;
  if (t.mode === 'fill') {
    // CAR_PAR: 지우지 않고, 빈 칸만 채움
    rows = old;
    incoming.forEach(function (n) {
      var hit = rows.filter(function (r) { return String(r[noCol]) === String(n[noCol]); })[0];
      if (!hit) return rows.push(n);
      n.forEach(function (v, i) { if (hit[i] === '') hit[i] = v; });
    });
  } else {
    var drop = {};
    audits.forEach(function (no) { drop[String(no)] = true; });
    var hasManual = function (r) { return manualCols.some(function (c) { return r[c] !== ''; }); };
    var keyOf = function (r) { return r[noCol] + '|' + (subCol < 0 ? '' : r[subCol]); };
    var kept = [], saved = {};
    old.forEach(function (r) {
      if (!drop[String(r[noCol])]) kept.push(r);
      else if (hasManual(r)) saved[keyOf(r)] = r;
    });
    incoming.forEach(function (n) {
      var before = saved[keyOf(n)];
      if (!before) return;
      manualCols.forEach(function (c) { n[c] = before[c]; });
      delete saved[keyOf(n)];
    });
    // 손으로 적은 내용이 있는 행은 남김
    rows = kept.concat(incoming, Object.keys(saved).map(function (k) { return saved[k]; }));
  }
  if (/^no\.?$/i.test(header[0])) rows.forEach(function (r, i) { r[0] = i + 1; });

  if (last > 0) sh.getRange(1, 1, last, Math.max(sh.getLastColumn(), width)).clearContent();
  if (spi) sh.getRange(1, 1, 7, width).setValues(spiTop(header, t.top));
  sh.getRange(headRow, 1, 1, width).setValues([header.map(safe)]).setFontWeight('bold');
  var need = headRow + rows.length;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  if (rows.length) sh.getRange(headRow + 1, 1, rows.length, width).setValues(rows.map(function (r) {
    return r.map(function (v) { return typeof v === 'string' && v.charAt(0) === '=' ? v : safe(v); });
  }).map(function (r, i) {
    // 앱에서 온 글자는 수식으로 실행되지 않게 함
    return r.map(function (v, j) {
      return manualCols.indexOf(j) < 0 && typeof v === 'string' && v.charAt(0) === '=' ? "'" + v : v;
    });
  }));
  sh.setFrozenRows(headRow);
}

// SPI Data 윗부분: 전체·분기 평균(수식)과 구분·지표 번호
function spiTop(header, top) {
  var width = header.length;
  var blank = function () { var r = []; for (var i = 0; i < width; i++) r.push(''); return r; };
  var out = [blank(), blank(), blank(), blank(), blank()];
  ['전체 평균', '1분기', '2분기', '3분기', '4분기'].forEach(function (label, q) {
    out[q][6] = label;
    for (var c = 7; c < width; c++) {
      if (header[c] === '') continue;          // 같은 지표의 둘째 칸부터는 첫 칸에 합산
      var e = c;
      while (e + 1 < width && header[e + 1] === '') e++;
      var range = col(c) + '$9:' + col(e);
      out[q][c] = q === 0
        ? '=IFERROR(AVERAGE(' + range + '),"")'
        : '=IFERROR(AVERAGE(FILTER(' + range + ',ISNUMBER($D$9:$D),ROUNDUP(MONTH($D$9:$D)/3,0)=' + q + ')),"")';
    }
  });
  (top || [[], []]).forEach(function (row) {
    var r = blank();
    row.forEach(function (v, i) { if (i < width) r[i] = safe(String(v)); });
    out.push(r);
  });
  return out;
}

function col(i) {
  return (i >= 26 ? String.fromCharCode(64 + Math.floor(i / 26)) : '') + String.fromCharCode(65 + i % 26);
}

// 글자는 글자 그대로 저장 (수식 실행·사번 앞자리 0 사라짐 방지). 숫자·날짜는 그대로.
function safe(v) {
  if (typeof v !== 'string' || v === '' || /^\d{4}-\d{2}-\d{2}$/.test(v)) return v;
  return "'" + v;
}
