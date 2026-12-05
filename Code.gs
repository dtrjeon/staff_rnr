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
function safe(v) {
  v = String(v || '').slice(0, 2000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
// '일정' 탭: B3(개강일)만 입력하면 나머지 날짜가 자동 계산됩니다.
// 휴강 등으로 날짜가 다르면 해당 칸에 직접 덮어쓰고, 추가 일정은 아래 행에 적으세요.
function schedule_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('일정');
  if (sh) return sh;
  const f = n => n === null ? '' : '=IF($B$3="","",$B$3+(' + n + '))';
  const rows = [['구분','시작일','종료일','비고'], ['기수','','',''], ['개강일','','','여기 B3에 개강일 입력 (예: 2027-03-07)']];
  [['연중 1~2월',null,null], ['개강 2주 전',-14,null], ['개강 준비 & 인터뷰',-14,-7], ['개강식',0,null],
   ['학기 중 (매주)',0,84], ['2주차',7,null], ['6주차',35,null], ['8주차',49,null], ['9~11주차',56,70],
   ['12주차',77,null], ['수료식 준비',77,83], ['13주차',84,null], ['14주차',91,null], ['학기말 6월·12월',null,null]]
    .forEach(v => rows.push([v[0], f(v[1]), f(v[2]), '']));
  sh = ss.insertSheet('일정');
  sh.getRange(1, 1, rows.length, 4).setValues(rows);
  sh.getRange('B3:C100').setNumberFormat('yyyy-mm-dd');
  sh.getRange('A1:D1').setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 160); sh.setColumnWidth(4, 320);
  return sh;
}
// 편집기에서 한 번 실행하면 '일정' 탭이 바로 만들어집니다.
function setup() { sheet_(); schedule_(); }
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  const rows = sheet_().getDataRange().getDisplayValues().slice(1);
  const items = rows.filter(r => !r[8]).map(r => {
    const o = {}; COLS.forEach((c, i) => o[c] = r[i]); return o;
  });
  const schedule = schedule_().getDataRange().getDisplayValues().slice(1).filter(r => r.some(String));
  const removed = rows.filter(r => r[8]).map(r => r[0]);
  return out_({ ok: true, version: 4, items: items, removed: removed, schedule: schedule });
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
      if (i > 0) sh.getRange(i + 1, 9).setValue('Y');
      else if (/^k-[\w-]+$/.test(String(p.id))) sh.appendRow([p.id, '', '', '', '', '', '', new Date(), 'Y']);
      else return out_({ ok: false, error: '항목이 없습니다' });
    } else if (p.action === 'update') {
      const id = String(p.id);
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map(r => r[0]);
      const i = ids.indexOf(id);
      const vals = [p.s, p.r, p.t, p.d, p.m, p.due].map(safe);
      if (i > 0) sh.getRange(i + 1, 2, 1, 6).setValues([vals]);
      else if (/^(base-\d+|k-[\w-]+)$/.test(id)) sh.appendRow([id].concat(vals, [new Date(), '']));
      else return out_({ ok: false, error: '항목이 없습니다' });
    } else {
      sh.appendRow([Utilities.getUuid(), safe(p.s), safe(p.r), safe(p.t), safe(p.d), safe(p.m), safe(p.due), new Date(), '']);
    }
    return out_({ ok: true });
  } finally { lock.releaseLock(); }
}
