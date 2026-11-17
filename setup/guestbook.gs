/**
 * 청첩장 방명록 — 구글 시트에 저장하는 Apps Script
 *
 * 만드는 법 (5분)
 * 1. 구글 드라이브에서 새 구글 시트를 만들고 이름을 "청첩장 방명록"으로 정해요.
 * 2. 시트 메뉴 [확장 프로그램] → [Apps Script]를 열고, 이 파일 내용을 전부 붙여 넣고 저장해요.
 * 3. 오른쪽 위 [배포] → [새 배포] → 유형 [웹 앱]
 *      - 다음 사용자 인증 정보로 실행: 나
 *      - 액세스 권한이 있는 사용자: 모든 사용자
 *    [배포]를 누르고 권한을 허용해요.
 * 4. 나오는 "웹 앱 URL"(https://script.google.com/macros/s/.../exec)을 Claude에게 알려 주세요.
 *
 * 메시지 지우기: 시트에서 그 줄을 지우면 청첩장에서도 사라져요.
 */
const SHEET = "방명록";
const MAX_SHOW = 100;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(["time", "name", "message"]);
  }
  return sh;
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1)
    .filter(r => r[1] && r[2])
    .map(r => ({ time: r[0], name: String(r[1]), message: String(r[2]) }))
    .reverse()
    .slice(0, MAX_SHOW);
  return ContentService.createTextOutput(JSON.stringify(rows)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  const name = String(p.name || "").trim().slice(0, 20);
  const message = String(p.message || "").trim().slice(0, 300);
  if (!name || !message || p.website) {
    return ContentService.createTextOutput("ignored");
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    sheet_().appendRow([new Date(), name, message]);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput("ok");
}
