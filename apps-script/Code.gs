/**
 * 인솔 화면설계서 메모 저장소 (Google Apps Script)
 *
 * 설치: 새 구글 시트 → 확장 프로그램 → Apps Script → 이 코드를 붙여넣기
 *       → 배포 → 새 배포 → 유형: 웹 앱
 *          실행 사용자: 나 / 액세스 권한: 모든 사용자
 *       → 나온 웹 앱 URL(https://script.google.com/macros/s/.../exec)을 index.html의 MEMO_URL에 넣는다.
 *
 * 동작: 페이지에서 보낸 메모를 'memos' 시트에 한 줄씩 쌓고, 시트 주인에게 알림 메일을 보낸다.
 *       GET 요청에는 저장된 메모 목록을 JSON으로 돌려준다.
 */
const SHEET_NAME = 'memos';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['시각', '항목키', '화면', '항목', '제목', '작성자', '메모']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// 길이 제한 + 수식 주입 방지(= + - @ 로 시작하면 텍스트로 저장)
function clean_(v, max) {
  v = String(v == null ? '' : v).slice(0, max).trim();
  if (/^[=+\-@]/.test(v)) v = "'" + v;
  return v;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_json' }); }
  if (d.hp) return out_({ ok: true }); // 스팸 봇용 숨김 칸이 채워지면 저장하지 않음

  const key = String(d.key || '');
  if (!/^[a-z0-9-]{3,40}$/i.test(key)) return out_({ ok: false, error: 'bad_key' });
  const text = clean_(d.text, 2000);
  if (!text) return out_({ ok: false, error: 'empty' });
  const name = clean_(d.name, 40) || '익명';
  const screen = clean_(d.screen, 60);
  const item = clean_(d.item, 10);
  const title = clean_(d.title, 80);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow([new Date(), key, screen, item, title, name, text]);
  } finally {
    lock.releaseLock();
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    MailApp.sendEmail(
      Session.getEffectiveUser().getEmail(),
      '[인솔 화면설계서] 새 메모 · ' + screen + ' ' + item,
      '항목: ' + screen + ' · ' + item + ' ' + title + '\n' +
      '작성자: ' + name + '\n\n' + text + '\n\n' +
      '전체 메모 시트: ' + ss.getUrl()
    );
  } catch (err) { /* 메일 한도 초과 등은 저장에 영향 없음 */ }

  return out_({ ok: true });
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const memos = rows
    .filter(function (r) { return r[1] && r[6] !== ''; })
    .map(function (r) {
      return {
        time: Utilities.formatDate(new Date(r[0]), 'Asia/Seoul', 'yyyy.MM.dd HH:mm'),
        key: String(r[1]),
        name: String(r[5]),
        text: String(r[6])
      };
    });
  return out_({ memos: memos });
}
