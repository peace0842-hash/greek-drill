/**
 * 헬라어 변화형 매일 연습: 구글 시트 저장 스크립트
 *
 * 구글 시트의 [확장 프로그램 > Apps Script]에 이 코드를 붙여넣고
 * [배포 > 새 배포 > 웹 앱]으로 배포합니다. (실행 계정: 나, 액세스 권한: 모든 사용자)
 * 배포 후 나오는 웹 앱 주소(…/exec)를 연습 앱의 "기기 간 동기화"에 넣습니다.
 *
 * 이 스크립트는 붙어 있는 시트의 '기록' 탭만 읽고 씁니다.
 */
var SHEET_NAME = '기록';
var CHUNK = 40000;   // 셀 하나에 담는 글자 수(셀 한도 5만 자보다 작게)
var MAX_ROWS = 20;   // 기록 데이터가 쓰는 A열 줄 수

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// 불러오기
function doGet(e) {
  try {
    var raw = sheet_().getRange(2, 1, MAX_ROWS, 1).getValues().map(function (r) { return r[0]; }).join('');
    return json_({ ok: true, data: raw ? JSON.parse(raw) : null });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// 저장하기
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var req = JSON.parse(e.postData.contents);
    if (!req || req.action !== 'save' || !req.data || req.data.v !== 2) return json_({ ok: false, error: 'bad request' });
    var d = req.data, text = JSON.stringify(d);
    if (text.length > CHUNK * MAX_ROWS) return json_({ ok: false, error: 'too large' });

    var s = sheet_();
    s.getRange('A1:B1').setValues([['기록 데이터 (A열은 지우지 마세요)', '마지막 저장']]);
    var chunks = [];
    for (var i = 0; i < text.length; i += CHUNK) chunks.push([text.substr(i, CHUNK)]);
    var colA = s.getRange(2, 1, MAX_ROWS, 1);
    colA.clearContent();
    colA.setNumberFormat('@');
    s.getRange(2, 1, chunks.length, 1).setValues(chunks);
    s.getRange('B2').setValue(new Date());

    // 사람이 읽는 요약 (D~H열)
    var prog = d.prog || {}, done = 0;
    for (var k in prog) if (prog[k] && prog[k].q) done++;
    var days = Object.keys(d.days || {}).sort();
    var practiced = days.filter(function (x) { return d.days[x] && Number(d.days[x].n) > 0; });
    s.getRange('D1:E3').setValues([
      ['회차', Number(d.cycle) || 1],
      ['이번 회차에 퀴즈를 마친 과', done],
      ['연습한 날 수', practiced.length]
    ]);
    s.getRange('G1:H1').setValues([['날짜', '완료한 과']]);
    s.getRange('G2:H401').clearContent();
    s.getRange('G2:G401').setNumberFormat('@');
    var rows = practiced.slice(-400).map(function (x) { return [x, Number(d.days[x].n) || 0]; });
    if (rows.length) s.getRange(2, 7, rows.length, 2).setValues(rows);

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}
