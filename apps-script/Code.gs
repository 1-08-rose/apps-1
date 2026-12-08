/**
 * 마음챙김 - 학생 기분 수집용 Google Apps Script
 *
 * 1) setup 함수를 한 번 실행하면 내 드라이브에 '마음챙김' 스프레드시트가 생깁니다.
 * 2) 배포 > 새 배포 > 웹 앱 (실행: 나 / 액세스: 모든 사용자)
 * 3) 발급된 /exec 주소를 index.html의 SCRIPT_URL에 넣습니다.
 */

const FILE_NAME = '마음챙김';
const SHEET_NAME = '기록';
const HEADERS = ['제출 시각', '학년', '반', '번호', '이름', '기분', '이유'];
const MOODS = ['행복해요', '편안해요', '그저 그래요', '지쳤어요', '불안해요', '속상해요'];

function setup() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet_();
    Logger.log('스프레드시트 주소: ' + sheet.getParent().getUrl());
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, message: '마음챙김 수집기가 작동 중입니다.' });
}

function doPost(e) {
  let data;
  try {
    data = validate_(JSON.parse(e.postData.contents));
  } catch (error) {
    return json_({ ok: false, error: '입력값을 확인해 주세요.' });
  }

  // 여러 학생이 동시에 보내도 한 줄씩 차례로 저장합니다.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const cache = CacheService.getScriptCache();
    if (data.submissionId && cache.get(data.submissionId)) {
      return json_({ ok: true }); // 이미 저장된 요청
    }

    getSheet_().appendRow([
      new Date(),
      data.grade,
      data.classNo,
      data.number,
      safeText_(data.name),
      data.mood,
      safeText_(data.reason)
    ]);
    SpreadsheetApp.flush();

    if (data.submissionId) cache.put(data.submissionId, '1', 21600);
    return json_({ ok: true });
  } catch (error) {
    console.error(error);
    return json_({ ok: false, error: '저장하지 못했어요.' });
  } finally {
    lock.releaseLock();
  }
}

/** '마음챙김' 파일과 '기록' 시트를 찾고, 없으면 만듭니다. */
function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  let book;

  if (id) {
    // 파일을 열 수 없으면 오류를 냅니다(새 파일을 몰래 만들지 않습니다).
    book = SpreadsheetApp.openById(id);
  } else {
    book = SpreadsheetApp.create(FILE_NAME);
    book.setSpreadsheetTimeZone('Asia/Seoul');
    book.getSheets()[0].setName(SHEET_NAME);
    props.setProperty('SPREADSHEET_ID', book.getId());
  }

  const sheet = book.getSheetByName(SHEET_NAME) || book.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#ffe8d6');
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(7, 420);
    sheet.getRange('G:G').setWrap(true);
  }
  return sheet;
}

function validate_(raw) {
  const int = (value, max) => {
    const n = Number(value);
    if (!Number.isInteger(n) || n < 1 || n > max) throw new Error('범위 오류');
    return n;
  };
  const text = (value, max) => {
    const s = String(value || '').trim();
    if (!s || s.length > max) throw new Error('글자 오류');
    return s;
  };
  if (MOODS.indexOf(raw.mood) === -1) throw new Error('기분 오류');

  return {
    submissionId: String(raw.submissionId || '').slice(0, 40),
    grade: int(raw.grade, 3),
    classNo: int(raw.classNo, 7),
    number: int(raw.number, 31),
    name: text(raw.name, 20),
    mood: raw.mood,
    reason: text(raw.reason, 500)
  };
}

/** =, +, -, @ 로 시작하는 글이 수식으로 실행되지 않게 합니다. */
function safeText_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(object) {
  return ContentService.createTextOutput(JSON.stringify(object))
    .setMimeType(ContentService.MimeType.JSON);
}
