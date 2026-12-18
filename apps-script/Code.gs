/**
 * Google 스프레드시트 > 확장 프로그램 > Apps Script 에 붙여넣고
 * "웹 앱"으로 배포하세요. (자세한 방법은 README.md 참고)
 */
const SHEET_NAME = "신청목록";
const HEADERS = ["접수시각", "이름", "전화번호", "번호1", "번호2"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = getSheet_();
    // 앞자리 0이 사라지지 않도록 텍스트로 저장
    sheet.appendRow([
      new Date(),
      clean_(data.name),
      "'" + clean_(data.phone),
      "'" + clean_(data.num1),
      "'" + clean_(data.num2),
    ]);
    return json_({ result: "success" });
  } catch (err) {
    return json_({ result: "error", message: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#e8f3ff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// 수식 주입(=, +, -, @ 로 시작) 방지 및 길이 제한
function clean_(v) {
  return String(v == null ? "" : v).replace(/^[=+@]/, "").slice(0, 100);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
