/**
 * 홍길동 ♥ 김영희 모바일 청첩장 (Google Apps Script 웹 앱)
 *
 * 준비
 *  1. 구글 스프레드시트를 만들고 1행에 헤더를 적는다.
 *     이름 | 신부측/신랑측 선택 | 관계 | 참석여부 | 식사여부 | 간단한 한마디
 *     (비워 두면 처음 저장할 때 자동으로 만들어진다)
 *  2. 그 시트에서 확장 프로그램 → Apps Script 를 연다.
 *  3. Code.gs 에 이 내용을 붙여 넣고, 파일 추가(+) → HTML → 이름 index 로 index.html 을 만든다.
 *  4. 배포 → 새 배포 → 웹 앱 / 실행 사용자: 나 / 액세스 권한: 모든 사용자 → 배포
 *
 * 시트와 따로 만든 스크립트라면 SPREADSHEET_ID 에 시트 주소의 ID 를 넣는다.
 *   https://docs.google.com/spreadsheets/d/[여기가 ID]/edit
 *
 * 수정 방식: 같은 "이름 + 신부측/신랑측" 으로 다시 보내면 새 줄을 만들지 않고
 *           기존 줄을 덮어쓴다.
 */

const APP_TITLE = '홍길동 ♥ 김영희 결혼합니다';
const SPREADSHEET_ID = '';   // 시트에 붙은 스크립트면 비워 둔다
const SHEET_NAME = '';       // 비워 두면 첫 번째 시트 사용

const HEADERS = ['이름', '신부측/신랑측 선택', '관계', '참석여부', '식사여부', '간단한 한마디'];
const SIDES = ['신랑측', '신부측'];
const ATTENDS = ['참석', '불참'];
const MEALS = ['식사함', '식사 안 함', '미정'];

/** 웹 앱 화면 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 저장할 시트 (헤더가 없으면 1행에 만든다) */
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

/** 시트에 저장된 값을 비교용으로 정리 (앞에 붙인 ' 제거, 공백 제거) */
function clean_(v) {
  return String(v == null ? '' : v).replace(/^'/, '').trim();
}

/** 이름 + 신부측/신랑측 이 같은 행 번호 찾기 (없으면 0) */
function findRow_(sheet, name, side) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const values = sheet.getRange(2, 1, last - 1, 2).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (clean_(values[i][0]) === name && clean_(values[i][1]) === side) {
      return i + 2;
    }
  }
  return 0;
}

/** 수식으로 해석되지 않게 막기 */
function safe_(text, maxLength) {
  let s = String(text || '').trim().slice(0, maxLength);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

/** 이미 보낸 답변 불러오기: 없으면 null */
function getRsvp(name, side) {
  name = String(name || '').trim();
  side = String(side || '').trim();
  if (!name || SIDES.indexOf(side) < 0) return null;
  const sheet = getSheet_();
  const row = findRow_(sheet, name, side);
  if (!row) return null;
  const v = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0].map(clean_);
  return { name: v[0], side: v[1], relation: v[2], attend: v[3], meal: v[4], message: v[5] };
}

/** 답변 저장 (같은 이름 + 같은 측이면 수정) */
function saveRsvp(form) {
  const name = String((form && form.name) || '').trim().slice(0, 30);
  const side = String((form && form.side) || '');
  const relation = safe_(form && form.relation, 20);
  const attend = String((form && form.attend) || '');
  const meal = String((form && form.meal) || '');
  const message = safe_(form && form.message, 300);

  if (!name) throw new Error('이름을 입력해 주세요.');
  if (SIDES.indexOf(side) < 0) throw new Error('신랑측/신부측을 선택해 주세요.');
  if (!relation) throw new Error('관계를 선택해 주세요.');
  if (ATTENDS.indexOf(attend) < 0) throw new Error('참석 여부를 선택해 주세요.');
  if (MEALS.indexOf(meal) < 0) throw new Error('식사 여부를 선택해 주세요.');

  const row = [safe_(name, 30), side, relation, attend, meal, message];
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    const found = findRow_(sheet, name, side);
    if (found) {
      sheet.getRange(found, 1, 1, HEADERS.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }
    return { updated: !!found, message: '답변 감사합니다.' };
  } finally {
    lock.releaseLock();
  }
}
