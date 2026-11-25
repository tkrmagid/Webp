/**
 * 11월 25일 저녁 신청 받기 (Google Apps Script 웹 앱)
 *
 * 준비
 *  1. 구글 스프레드시트를 만들고 1행에 헤더를 적는다:  이름 | 음식 | 하고 싶은 말
 *  2. 스프레드시트 메뉴 확장 프로그램 → Apps Script 를 연다. (시트에 붙은 스크립트)
 *  3. Code.gs 에 이 내용을 붙여 넣고, 파일 추가(+) → HTML → 이름 index 로 index.html 을 만든다.
 *  4. 배포 → 새 배포 → 유형: 웹 앱 / 실행 사용자: 나 / 액세스 권한: 모든 사용자 → 배포
 *
 * 스프레드시트와 따로 만든 스크립트라면 아래 SPREADSHEET_ID 에 시트 주소의 ID 를 넣는다.
 *   https://docs.google.com/spreadsheets/d/[여기가 ID]/edit
 */

const APP_TITLE = '11월 25일 저녁 신청 받기';
const SPREADSHEET_ID = '';        // 시트에 붙은 스크립트면 비워 둔다
const SHEET_NAME = '';            // 비워 두면 첫 번째 시트에 저장
const HEADERS = ['이름', '음식', '하고 싶은 말'];

/** 웹 앱 화면 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 저장할 시트 찾기 (헤더가 없으면 1행에 만들어 준다) */
function getSheet_() {
  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('스프레드시트를 찾을 수 없습니다. SPREADSHEET_ID 를 확인해 주세요.');
  }
  const sheet = (SHEET_NAME && ss.getSheetByName(SHEET_NAME)) || ss.getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  }
  return sheet;
}

/** 수식으로 해석되지 않게 막기 (=, +, -, @ 로 시작하는 값) */
function safe_(text, maxLength) {
  let s = String(text || '').trim().slice(0, maxLength);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

/** 신청 저장: index.html 에서 google.script.run 으로 호출 */
function submitForm(form) {
  const name = safe_(form && form.name, 30);
  const food = safe_(form && form.food, 50);
  const message = safe_(form && form.message, 300);

  if (!name || !food) {
    throw new Error('이름과 음식을 입력해 주세요.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);   // 여러 명이 동시에 눌러도 한 줄씩 저장
  try {
    getSheet_().appendRow([name, food, message]);
  } finally {
    lock.releaseLock();
  }
  return '답장 감사합니다.';
}
