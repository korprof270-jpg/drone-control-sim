// 드론 관제 미션 · 테스트 단계 기록 서버
// 연결된 스프레드시트: "드론 관제 미션 기록" → "테스트 기록" 탭에 쌓입니다.
// 사용법: 오른쪽 위 [배포 → 배포 관리 → 연필 → 버전: 새 버전 → 배포] (주소는 그대로 유지)
const SHEET_ID = '1llZEshS-5It_nGeqAid8HtIgwCksoG2VOfLDZRVat0w';
const SHEET_NAME = '테스트 기록';
const TZ = 'Asia/Seoul';
const HEADER = ['시각', '이름', '결과', '버틴 시간', '위반', '상황 조치', '종료 사유'];

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME, 0); }
  if (sh.getLastRow() === 0) { sh.appendRow(HEADER); sh.setFrozenRows(1); sh.getRange(1, 1, 1, HEADER.length).setFontWeight('bold'); }
  return sh;
}
function safe_(v, n) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, '').slice(0, n || 40);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num_(v, max) { const n = Number(v); return isFinite(n) ? Math.max(0, Math.min(max || 100000, Math.round(n))) : 0; }
function mmss_(sec) { return Math.floor(sec / 60) + '분 ' + (sec % 60) + '초'; }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const name = safe_(d.name, 20);
    if (!name || Number(d.mission) !== 16) return json_({ ok: false });
    const sh = sheet_();
    sh.appendRow([
      Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), name, d.ok ? '통과' : '미통과',
      mmss_(num_(d.secs, 600)), num_(d.viol, 99), safe_(d.ev, 10), safe_(d.reason, 60)
    ]);
    return json_({ ok: true });
  } finally { lock.releaseLock(); }
}

function doGet() {
  const values = sheet_().getDataRange().getDisplayValues().slice(1).slice(-5000);
  const rows = values.map(r => {
    const m = String(r[3]).match(/(\d+)\s*분\s*(\d+)\s*초/);
    return {
      time: String(r[0]).replace(' ', 'T') + '+09:00',
      name: String(r[1]).replace(/^'/, ''), mission: 16, ok: r[2] === '통과',
      secs: m ? Number(m[1]) * 60 + Number(m[2]) : 0, viol: Number(r[4]) || 0
    };
  });
  return json_({ rows });
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// 배포 전에 한 번 실행해 권한을 승인하고 연결을 확인하는 함수
function testConnection() { Logger.log('연결된 시트: ' + SpreadsheetApp.openById(SHEET_ID).getName() + ' / ' + SHEET_NAME + ' 행 수: ' + sheet_().getLastRow() + ' / 지금(한국): ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')); }
