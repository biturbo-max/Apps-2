/**
 * 상담 신청 — 학생 상담 신청 수집 (Google Apps Script)
 * 모든 신청을 선생님 드라이브의 '학생상담' 스프레드시트에 쌓습니다.
 */
const SHEET_ID = '1Rx1AJhvaJfntLbirnt3-VFE32OPbiL-D-rg_B97oMjA'; // 학생상담
const HEADER = ['신청 시각', '학년', '반', '번호', '이름', '희망 날짜', '희망 교시', '상담 내용', '처리 상태'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const grade = int_(d.grade, 1, 3, '학년');
    const cls = int_(d.cls, 1, 7, '반');
    const num = int_(d.num, 1, 32, '번호');
    const name = text_(d.name, 20, '이름');
    const date = date_(d.date);
    const period = int_(d.period, 1, 9, '희망 교시');
    const content = text_(d.content, 500, '상담 내용');

    getSheet_().appendRow([new Date(), grade, cls, num, name, date, period + '교시', content, '대기']);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/** 편집기에서 한 번 실행: 권한 승인 + 시트 서식 정리 + 파일 주소 확인 */
function setup() {
  Logger.log('학생상담 파일: ' + getSheet_().getParent().getUrl());
}

function getSheet_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  if (sh.getRange(1, 1).getValue() !== HEADER[0] || sh.getLastColumn() < HEADER.length) {
    sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);
  }
  if (sh.getFrozenRows() !== 1) {
    sh.setName('신청').setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADER.length).setFontWeight('bold').setBackground('#ffe3cc');
    sh.setColumnWidth(1, 150).setColumnWidth(6, 110).setColumnWidth(8, 420);
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('F:F').setNumberFormat('@'); // 날짜를 문자열(yyyy-mm-dd) 그대로
    sh.getRange('I2:I').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['대기', '확정', '완료', '취소']).build());
  }
  return sh;
}

function int_(v, min, max, label) {
  const n = Number(v);
  if (!Number.isInteger(n) || n < min || n > max) throw new Error(label + ' 값이 올바르지 않아요');
  return n;
}

function date_(v) {
  const s = String(v || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s) || isNaN(new Date(s))) throw new Error('희망 날짜를 골라 주세요');
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  if (s < today) throw new Error('지난 날짜는 고를 수 없어요');
  return s;
}

function text_(v, maxLen, label) {
  const s = String(v == null ? '' : v).trim().slice(0, maxLen);
  if (!s) throw new Error(label + '을(를) 입력해 주세요');
  // 시트 수식 주입 방지: =, +, -, @ 로 시작하면 문자열로 저장
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
