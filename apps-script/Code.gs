// 드론 관제 미션 · 테스트 단계 기록 서버
// 연결된 스프레드시트: "드론 관제 테스트 기록" (첫 번째 탭에 쌓입니다)
// 붙여 넣은 뒤: testConnection 한 번 실행 → 배포
const SHEET_ID = '1k4SlVQzaAqT_V5jueDXDjZFsikCuOnVxq37evJHwZz4';
const TZ = 'Asia/Seoul';
const HEADER = ['시각', '이름', '결과', '버틴 시간', '위반 건수', '위반 내역', '상황 조치', '종료 사유'];

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  if (ss.getSpreadsheetTimeZone() !== TZ) ss.setSpreadsheetTimeZone(TZ);
  const sh = ss.getSheets()[0];
  const first = sh.getLastRow() ? sh.getRange(1, 1, 1, HEADER.length).getValues()[0] : [];
  if (first.join('|') !== HEADER.join('|')) {
    if (sh.getLastRow() === 0) sh.appendRow(HEADER); else sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADER.length).setFontWeight('bold');
  }
  return sh;
}
function safe_(v, n) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, '').slice(0, n || 40);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num_(v, max) { const n = Number(v); return isFinite(n) ? Math.max(0, Math.min(max || 100000, Math.round(n))) : 0; }
function mmss_(sec) { return Math.floor(sec / 60) + '분 ' + (sec % 60) + '초'; }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const name = safe_(d.name, 20);
    if (!name || Number(d.mission) !== 16) return json_({ ok: false });
    const sh = sheet_();
    const row = sh.getLastRow() + 1;
    const cell = sh.getRange(row, 1, 1, HEADER.length);
    cell.setNumberFormat('@');
    cell.setValues([[
      now_(), name, d.ok ? '통과' : '미통과', mmss_(num_(d.secs, 600)),
      String(num_(d.viol, 99)), safe_(d.vlist, 200) || '-', safe_(d.ev, 10), safe_(d.reason, 60)
    ]]);
    return json_({ ok: true });
  } finally { lock.releaseLock(); }
}

function doGet() {
  const sh = sheet_();
  if (sh.getLastRow() < 2) return json_({ rows: [] });
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, HEADER.length).getDisplayValues().slice(-5000);
  const rows = values.filter(r => r[2] === '통과' || r[2] === '미통과').map(r => {
    const m = String(r[3]).match(/(\d+)\s*분\s*(\d+)\s*초/);
    return {
      time: String(r[0]).trim().replace(' ', 'T') + '+09:00',
      name: String(r[1]).replace(/^'/, ''), mission: 16, ok: r[2] === '통과',
      secs: m ? Number(m[1]) * 60 + Number(m[2]) : 0, viol: Number(r[4]) || 0
    };
  });
  return json_({ rows });
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// 붙여 넣은 뒤 한 번 실행: 권한 승인 · 한국 시간대 설정 · 연결 확인
function testConnection() {
  const sh = sheet_();
  Logger.log('연결된 시트: ' + SpreadsheetApp.openById(SHEET_ID).getName() + ' / 행 수: ' + sh.getLastRow() + ' / 지금(한국): ' + now_());
}
