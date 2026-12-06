/**
 * 영상 감상 교실 — 초이쌤 구글 시트 저장용 Apps Script
 * 1) 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 통째로 붙여 넣고 저장
 * 2) 위쪽 함수 목록에서 setup 을 고르고 ▶실행 (처음 한 번, 권한 허용)
 * 3) 배포 > 새 배포 > 유형: 웹 앱 / 실행: 나 / 액세스: 모든 사용자 > 배포
 * 4) 나온 웹 앱 주소(…/exec)를 apps/video-review.html 의 APPS_SCRIPT_URL 에 넣기
 *
 * '설정' 시트 B2 칸에 유튜브 주소를 넣으면 학생 화면의 영상이 바뀌어요.
 * 학생 감상은 '감상 기록' 시트에 한 줄씩 쌓여요.
 */
const SHEET_RESP = '감상 기록';
const SHEET_SET = '설정';

function setup() { sheets_(); }

function sheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let r = ss.getSheetByName(SHEET_RESP);
  if (!r) {
    r = ss.insertSheet(SHEET_RESP);
    r.appendRow(['보낸 시각', '학번', '이름', '소감', '영상']);
    r.setFrozenRows(1);
    r.setColumnWidth(4, 420);
  }
  let s = ss.getSheetByName(SHEET_SET);
  if (!s) {
    s = ss.insertSheet(SHEET_SET);
    s.getRange('A1:B2').setValues([['항목', '값'], ['영상 주소', '']]);
    s.getRange('A4').setValue('↑ B2 칸에 유튜브 주소를 붙여 넣으면 학생 화면의 영상이 바뀌어요.');
    s.setColumnWidth(2, 380);
  }
  return { r: r, s: s };
}

function doGet() {
  const s = sheets_().s;
  return json_({ ok: true, video: String(s.getRange('B2').getValue() || '') });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const id = clean_(d.id, 20), name = clean_(d.name, 20), text = clean_(d.text, 3000);
    if (!id || !name || !text) return json_({ ok: false, error: '빈 칸이 있어요.' });
    sheets_().r.appendRow([new Date(), "'" + id, safe_(name), safe_(text), safe_(clean_(d.video, 200))]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function clean_(v, max) { return String(v == null ? '' : v).trim().slice(0, max); }
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; } // 수식으로 바뀌지 않게
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
