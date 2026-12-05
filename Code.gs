// staff_rnr : 신규 업무 저장용. 구글시트 > 확장 프로그램 > Apps Script 에 붙여넣기
// 프로젝트 설정 > 스크립트 속성에 KEY = 원하는 비밀번호 를 등록하세요.
const NAME = '업무';
const COLS = ['id','s','r','t','d','m','due','created','deleted'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(NAME);
  if (!sh) { sh = ss.insertSheet(NAME); sh.appendRow(COLS); }
  return sh;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  const rows = sheet_().getDataRange().getDisplayValues().slice(1);
  const items = rows.filter(r => !r[8]).map(r => {
    const o = {}; COLS.forEach((c, i) => o[c] = r[i]); return o;
  });
  return out_({ ok: true, items: items });
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || p.key !== key) return out_({ ok: false, error: '비밀번호가 맞지 않습니다' });
    const sh = sheet_();
    if (p.action === 'delete') {
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map(r => r[0]);
      const i = ids.indexOf(String(p.id));
      if (i < 1) return out_({ ok: false, error: '항목이 없습니다' });
      sh.getRange(i + 1, 9).setValue('Y');
    } else {
      const safe = v => { v = String(v || '').slice(0, 2000); return /^[=+\-@]/.test(v) ? "'" + v : v; };
      sh.appendRow([Utilities.getUuid(), safe(p.s), safe(p.r), safe(p.t), safe(p.d), safe(p.m), safe(p.due), new Date(), '']);
    }
    return out_({ ok: true });
  } finally { lock.releaseLock(); }
}
