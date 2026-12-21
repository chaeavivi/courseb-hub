// [과정B] 수강생 GitHub 아이디 저장
// 스프레드시트: [과정B] 수강생 GitHub 아이디 (확장 프로그램 → Apps Script에 붙여 넣기)
// 배포: 배포 → 새 배포 → 웹 앱, 실행 사용자 "나", 액세스 "모든 사용자"

const SHEET_ID = '1Grc7OBJARTENCx7an2Kni3rBaz6z51FOYWeWf7-2F7E';
const ID_RE = /^[A-Za-z0-9](?:[A-Za-z0-9]|-(?=[A-Za-z0-9])){0,38}$/;

function sheet_() {
  return SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 목록 보기: 이름과 아이디만 돌려줌
function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[1])
    .map(r => ({ name: String(r[0]), github: String(r[1]) }));
  return json_({ ok: true, rows: rows });
}

// 등록: 같은 이름이 있으면 아이디를 고쳐 씀
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: '형식 오류' }); }
  const name = String(d.name || '').trim().slice(0, 20);
  const github = String(d.github || '').trim().replace(/^@/, '').replace(/^https?:\/\/github\.com\//i, '').replace(/\/.*$/, '');
  if (!name) return json_({ ok: false, error: '이름을 입력해 주세요' });
  if (!ID_RE.test(github)) return json_({ ok: false, error: 'GitHub 아이디 형식이 맞지 않습니다' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const vals = sh.getDataRange().getValues();
    const now = new Date();
    const row = [name, github, now, 'https://github.com/' + github];
    for (let i = 1; i < vals.length; i++) {
      if (String(vals[i][0]).trim() === name) {
        sh.getRange(i + 1, 1, 1, 4).setValues([row]);
        return json_({ ok: true, updated: true });
      }
    }
    sh.appendRow(row);
    return json_({ ok: true, updated: false });
  } finally {
    lock.releaseLock();
  }
}
