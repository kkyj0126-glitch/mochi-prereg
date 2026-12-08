/**
 * 모찌의 아침 사전예약: Google 스프레드시트에 신청을 저장하는 Apps Script.
 *
 * 설치
 * 1. Google 스프레드시트를 새로 만든다(이름 예: 모찌 사전예약). 이 시트는 공유하지 않는다.
 * 2. 메뉴 확장 프로그램 > Apps Script를 열고, 이 파일 내용을 모두 붙여 넣고 저장한다.
 * 3. 배포 > 새 배포 > 유형 "웹 앱". 실행: "나", 액세스 권한: "모든 사용자". 배포를 누르고 권한을 허용한다.
 * 4. 나온 웹 앱 주소(https://script.google.com/macros/s/.../exec)를 index.html 폼의 data-endpoint에 넣는다.
 * 5. 코드를 고치면 배포 > 배포 관리 > 수정 > 버전 "새 버전"으로 다시 배포해야 반영된다(주소는 그대로).
 *
 * 저장하는 것: 휴대전화번호(숫자만), 세 가지 동의, 신청 시각(한국 시간).
 * 같은 번호는 한 번만 저장한다. 출시일부터 한 달이 지나면, 늦어도 2027년 2월 28일까지 시트를 지운다(처리방침에 적은 기간).
 */

const SHEET_NAME = '신청';
const MAX_ROWS = 20000; // 이상하게 많이 들어오면 더 받지 않는다

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    if (new Date() >= new Date('2027-03-01T00:00:00+09:00')) return reply(410, 'closed'); // retention ends 2027-02-28
    const p = readParams(e);
    const phone = String(p.phone || '').replace(/[^0-9]/g, '');
    if (!/^01[016789][0-9]{7,8}$/.test(phone)) return reply(400, 'bad-phone');
    if (p.age14 !== 'yes' || p.privacy !== 'yes' || p.ads !== 'yes') return reply(400, 'no-consent');

    const sheet = getSheet();
    const last = sheet.getLastRow();
    if (last > MAX_ROWS) return reply(503, 'full');
    if (last > 1) {
      const phones = sheet.getRange(2, 1, last - 1, 1).getDisplayValues();
      for (let i = 0; i < phones.length; i++) {
        if (phones[i][0] === phone) return reply(200, 'already');
      }
    }
    const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow(["'" + phone, 'Y', 'Y', 'Y', now]);
    return reply(200, 'ok');
  } catch (err) {
    return reply(500, 'error');
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function doGet() {
  return reply(200, 'alive');
}

// 폼은 multipart/form-data로 온다. e.parameter가 비어 있으면 본문을 직접 읽는다.
function readParams(e) {
  const out = {};
  if (e && e.parameter) Object.keys(e.parameter).forEach(function (k) { out[k] = e.parameter[k]; });
  if (out.phone || !e || !e.postData || !e.postData.contents) return out;
  const body = e.postData.contents;
  const re = /name="([^"]+)"\r?\n\r?\n([^\r\n]*)/g;
  let m;
  while ((m = re.exec(body)) !== null) out[m[1]] = m[2];
  return out;
}

function getSheet() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = book.insertSheet(SHEET_NAME);
    sheet.appendRow(['휴대전화번호', '만14세이상', '개인정보·국외이전 동의', '광고문자 동의', '신청 시각(KST)']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// Apps Script는 HTTP 상태 코드를 바꿀 수 없어서 항상 200으로 간다. 실패는 본문의 ok:false로 알린다.
function reply(code, result) {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: code < 400, result: result }))
    .setMimeType(ContentService.MimeType.JSON);
}
