/**
 * 학생상담 - 상담 신청 접수용 Google Apps Script
 *
 * 1) setup 함수를 한 번 실행하면 내 드라이브에 '학생상담' 스프레드시트가 생깁니다.
 * 2) 배포 > 새 배포 > 웹 앱 (실행: 나 / 액세스: 모든 사용자)
 * 3) 발급된 /exec 주소를 index.html의 SCRIPT_URL에 넣습니다.
 */

const FILE_NAME = '학생상담';
const SHEET_NAME = '신청';
const TIME_ZONE = 'Asia/Seoul';
const HEADERS = ['접수 시각', '학년', '반', '번호', '이름', '희망 날짜', '희망 교시', '상담 내용'];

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
  return json_({ ok: true, message: '학생상담 접수기가 작동 중입니다.' });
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
      data.date,
      data.period + '교시',
      safeText_(data.content)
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

/** '학생상담' 파일과 '신청' 시트를 찾고, 없으면 만듭니다. */
function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  let book;

  if (id) {
    // 파일을 열 수 없으면 오류를 냅니다(새 파일을 몰래 만들지 않습니다).
    book = SpreadsheetApp.openById(id);
  } else {
    book = SpreadsheetApp.create(FILE_NAME);
    book.setSpreadsheetTimeZone(TIME_ZONE);
    book.getSheets()[0].setName(SHEET_NAME);
    props.setProperty('SPREADSHEET_ID', book.getId());
  }

  const sheet = book.getSheetByName(SHEET_NAME) || book.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#ffe8d6');
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet.getRange('F:F').setNumberFormat('yyyy-mm-dd');
    sheet.getRange('H:H').setWrap(true);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(8, 420);
  }
  return sheet;
}

/** 화면에서 걸러도, 서버에서 한 번 더 확인합니다. */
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

  return {
    submissionId: String(raw.submissionId || '').slice(0, 40),
    grade: int(raw.grade, 3),
    classNo: int(raw.classNo, 7),
    number: int(raw.number, 32),
    name: text(raw.name, 20),
    date: date_(raw.date),
    period: int(raw.period, 9),
    content: text(raw.content, 1000)
  };
}

/** yyyy-mm-dd 형식의 실제 날짜이며, 오늘 이후의 평일만 받습니다. */
function date_(value) {
  const s = String(value || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error('날짜 형식 오류');
  const d = new Date(s + 'T00:00:00Z');
  if (isNaN(d.getTime()) || d.toISOString().slice(0, 10) !== s) throw new Error('없는 날짜');
  const day = d.getUTCDay();
  if (day === 0 || day === 6) throw new Error('주말');
  if (s < Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd')) throw new Error('지난 날짜');
  return s;
}

/** =, +, -, @ 로 시작하는 글이 수식으로 실행되지 않게 합니다. */
function safeText_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(object) {
  return ContentService.createTextOutput(JSON.stringify(object))
    .setMimeType(ContentService.MimeType.JSON);
}
