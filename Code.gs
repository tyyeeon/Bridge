/**
 * Bridge · 작업 관제실 — Google Sheets 동기화용 Apps Script
 * ---------------------------------------------------------------------------
 * 1) 규연님 구글 드라이브에서 새 스프레드시트를 만들고 이름을 "작업 관제실 DB"로 저장합니다.
 * 2) 그 시트에서 [확장 프로그램] → [Apps Script]를 열고 이 파일 내용을 통째로 붙여넣습니다.
 * 3) 아래 SYNC_KEY를 원하는 문자열로 바꿉니다(앱 설정의 '동기화 키'와 같아야 함).
 * 4) [배포] → [새 배포] → 유형 '웹 앱'
 *      - 실행 계정: 나
 *      - 액세스 권한: 모든 사용자
 *    로 배포하고 나오는 /exec 주소를 앱 설정의 'Apps Script 웹 앱 URL'에 넣습니다.
 *
 * 참고: 주소를 아는 사람은 누구나 쓸 수 있으므로 SYNC_KEY는 길게 잡아 주세요.
 *       API 키는 이 시트로 절대 전송되지 않습니다(메시지 본문만 저장).
 */

var SYNC_KEY = 'bridge-change-this-key';
var SHEET_NAME = '작업 관제실 DB';
var HEADERS = ['id', '시각', '방ID', '방이름', '역할', '받는대상', '내용'];

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (!checkKey_(p.key)) return json_({ ok: false, error: 'bad key' });

    var sh = sheet_();
    var action = p.action || 'ping';

    if (action === 'ping') {
      return json_({ ok: true, count: Math.max(0, sh.getLastRow() - 1) });
    }

    if (action === 'list') {
      var values = sh.getDataRange().getValues();
      var items = [];
      for (var i = 1; i < values.length; i++) {
        var r = values[i];
        if (!r[0]) continue;
        items.push({
          id: String(r[0]),
          ts: Number(r[1]) || 0,
          room: String(r[2] || 'all'),
          roomName: String(r[3] || ''),
          role: String(r[4] || 'note'),
          target: String(r[5] || ''),
          text: String(r[6] || '')
        });
      }
      return json_({ ok: true, count: items.length, items: items });
    }

    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var body = {};
    if (e && e.postData && e.postData.contents) {
      try { body = JSON.parse(e.postData.contents); } catch (x) { body = {}; }
    }
    if (!checkKey_(body.key)) return json_({ ok: false, error: 'bad key' });
    if (body.action !== 'append') return json_({ ok: false, error: 'unknown action' });

    var sh = sheet_();
    var text = String(body.text || '');
    if (text.length > 45000) text = text.slice(0, 45000) + ' …(생략)';

    if (!exists_(sh, body.id)) {
      sh.appendRow([
        String(body.id || ''),
        Number(body.ts) || Date.now(),
        String(body.room || 'all'),
        String(body.roomName || ''),
        String(body.role || 'note'),
        String(body.target || ''),
        text
      ]);
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/* ---------- helpers ---------- */
function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 240);
    sh.setColumnWidth(2, 160);
    sh.setColumnWidth(7, 520);
  } else if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
  }
  return sh;
}

function checkKey_(key) {
  return String(key || '') === SYNC_KEY;
}

function exists_(sh, id) {
  if (!id) return false;
  var last = sh.getLastRow();
  if (last < 2) return false;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return true;
  }
  return false;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
