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

// 같은 Audit No.의 기존 행을 지우고 새 행을 덧붙임 → 여러 번 보내도 중복되지 않음
function pushResults(req) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), total = 0;
    req.tables.forEach(function (t) {
      var name = String(t.name);
      if (!/취합$/.test(name)) throw new Error('취합 시트만 쓸 수 있습니다: ' + name);
      var header = t.header.map(String);
      var noCol = -1;
      header.forEach(function (h, i) { if (/^audit\s*no\.?$/i.test(h)) noCol = i; });
      if (noCol < 0) throw new Error('Audit No. 열이 없습니다');
      var sh = ss.getSheetByName(name) || ss.insertSheet(name);
      var old = sh.getLastRow() > 1
        ? sh.getRange(2, 1, sh.getLastRow() - 1, header.length).getValues() : [];
      var drop = {};
      req.audits.forEach(function (no) { drop[String(no)] = true; });
      var rows = old.filter(function (r) { return !drop[String(r[noCol])]; })
        .map(function (r) { return r.map(safe); })
        .concat(t.rows.map(function (r) {
          return header.map(function (_, i) { return safe(r[i] === undefined ? '' : r[i]); });
        }));
      if (header[0] === 'No.') rows.forEach(function (r, i) { r[0] = i + 1; });
      if (sh.getLastRow() > 0) sh.getRange(1, 1, sh.getLastRow(), Math.max(sh.getLastColumn(), 1)).clearContent();
      if (sh.getMaxColumns() < header.length) sh.insertColumnsAfter(sh.getMaxColumns(), header.length - sh.getMaxColumns());
      sh.getRange(1, 1, 1, header.length).setValues([header.map(safe)]).setFontWeight('bold');
      if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
      sh.setFrozenRows(1);
      total += t.rows.length;
    });
    return total;
  } finally {
    lock.releaseLock();
  }
}

// 글자는 글자 그대로 저장 (수식 실행·사번 앞자리 0 사라짐 방지). 숫자·날짜는 그대로.
function safe(v) {
  if (typeof v !== 'string' || v === '' || /^\d{4}-\d{2}-\d{2}$/.test(v)) return v;
  return "'" + v;
}
