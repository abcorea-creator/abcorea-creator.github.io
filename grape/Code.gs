/**
 * 생전 장례식 누리집(/grape) — 천인보 백엔드 (Google Apps Script 프로젝트 '생전장례식 누리집')
 * 명함 방명록 기능도 함께 들어 있지만, 명함은 기존 방명록 프로젝트를 그대로 씁니다.
 *
 * 시트 구성(첫 줄 머리글): 일시 | 이름 | 메시지 | 승인
 *  - 새 글은 '승인' 칸이 체크 해제(FALSE) 상태로 쌓입니다.
 *  - 게시하려면 '승인' 칸을 체크하면 됩니다. 지우려면 행을 삭제하면 됩니다.
 *
 * 생전 장례식 누리집(/grape)의 '내 인생의 천인보'도 이 스크립트가 함께 맡습니다.
 * 같은 시트 파일의 '천인보' 탭(첫 줄 머리글): 일시 | 이름 | 안부 | 공개범위 | 숨김
 *  - 공개범위가 '공개'인 줄은 승인 없이 바로 천인보에 보입니다.
 *  - '저자에게만'인 줄은 누리집에 나오지 않습니다.
 *  - 내리고 싶은 글은 '숨김' 칸을 체크하면 됩니다.
 */

const SPREADSHEET_ID = '1r0rn0FFKSGfr7pOnFjKL8dpyR9wC5H1WK_oOohG3IKM'; // '이정기 명함 방명록' 시트
const SHEET_NAME = '방명록';
const MAX_NAME = 20;
const MAX_MESSAGE = 300;
const SHOW_LIMIT = 50;

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['일시', '이름', '메시지', '승인']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

const BOOK_SHEET = '천인보';
const MAX_LINE = 120;

function getBookSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(BOOK_SHEET);
  if (!sh) {
    sh = ss.insertSheet(BOOK_SHEET);
    sh.appendRow(['일시', '이름', '안부', '공개범위', '숨김']);
    sh.setFrozenRows(1);
  }
  return sh;
}

/** 천인보: '공개'이면서 숨기지 않은 이름을 오래된 순서로 돌려줍니다. */
function bookGet_() {
  const rows = getBookSheet_().getDataRange().getValues().slice(1);
  const items = rows
    .filter(r => r[3] === '공개' && r[4] !== true)
    .map(r => ({ name: String(r[1]), line: String(r[2]) }));
  return json_({ ok: true, book: 'grape', items: items });
}

/** 천인보: 새 이름을 저장합니다. 공개를 고르면 바로 보입니다. */
function bookPost_(data) {
  const name = String(data.name || '').trim().slice(0, MAX_NAME);
  const line = String(data.line || '').trim().slice(0, MAX_LINE);
  const vis = data.vis === 'public' ? '공개' : '저자에게만';
  if (!name) return json_({ ok: false, book: 'grape', error: '이름을 적어 주세요.' });
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const sh = getBookSheet_();
    const row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 5).setValues([[new Date(), name, line, vis, false]]);
    sh.getRange(row, 5).insertCheckboxes();
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, book: 'grape' });
}

/** 승인된 글 목록을 최신순으로 돌려줍니다. (?book=grape 이면 천인보) */
function doGet(e) {
  if (e && e.parameter && e.parameter.book === 'grape') return bookGet_();
  const sh = getSheet_();
  const rows = sh.getDataRange().getValues().slice(1);
  const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
  const items = rows
    .filter(r => r[3] === true)
    .reverse()
    .slice(0, SHOW_LIMIT)
    .map(r => ({
      date: Utilities.formatDate(new Date(r[0]), tz, 'yyyy.MM.dd'),
      name: String(r[1]),
      message: String(r[2])
    }));
  return json_({ ok: true, items: items });
}

/** 새 글을 '미승인' 상태로 저장합니다. */
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    if (data.website) return json_({ ok: true }); // 자동등록 방지 함정 칸
    if (data.book === 'grape') return bookPost_(data);
    const name = String(data.name || '').trim().slice(0, MAX_NAME);
    const message = String(data.message || '').trim().slice(0, MAX_MESSAGE);
    if (!name || message.length < 2) {
      return json_({ ok: false, error: '이름과 말씀을 확인해 주세요.' });
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(5000);
    try {
      const sh = getSheet_();
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 4).setValues([[new Date(), name, message, false]]);
      sh.getRange(row, 4).insertCheckboxes();
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: '저장하지 못했습니다. 잠시 뒤 다시 시도해 주세요.' });
  }
}

/** 처음 한 번 실행: 권한 승인과 '방명록' 시트 생성 */
function setup() {
  getSheet_();
  getBookSheet_();
}
