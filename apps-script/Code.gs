// 드론 관제 미션 · 테스트 단계 기록 서버
// 연결된 스프레드시트: "드론 관제 미션 기록" → "테스트 기록" 탭에 쌓입니다.
// 붙여 넣은 뒤: testConnection 한 번 실행 → [배포 → 배포 관리 → 연필 → 버전: 새 버전 → 배포] (주소는 그대로)
const SHEET_ID = '1llZEshS-5It_nGeqAid8HtIgwCksoG2VOfLDZRVat0w';
const SHEET_NAME = '테스트 기록';
const TZ = 'Asia/Seoul';
const HEADER = ['시각', '이름', '결과', '버틴 시간', '위반 건수', '위반 내역', '상황 조치', '종료 사유'];

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  if (ss.getSpreadsheetTimeZone() !== TZ) ss.setSpreadsheetTimeZone(TZ);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME, 0); }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADER); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADER.length).setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('@');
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
    sheet_().appendRow([
      now_(), name, d.ok ? '통과' : '미통과', mmss_(num_(d.secs, 600)),
      num_(d.viol, 99), safe_(d.vlist, 200) || '-', safe_(d.ev, 10), safe_(d.reason, 60)
    ]);
    return json_({ ok: true });
  } finally { lock.releaseLock(); }
}

function doGet() {
  const values = sheet_().getDataRange().getDisplayValues().slice(1).slice(-5000);
  const rows = values.map(r => {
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

// 예전 형식(모든 미션이 섞인 13칸 기록)을 정리합니다. 여러 번 실행해도 안전합니다.
//  - "테스트 기록" 탭에 잘못 들어간 예전 형식 줄: 테스트 단계만 새 형식으로 바꾸고 나머지는 지웁니다.
//  - 다른 탭(예전 기록 탭)의 테스트 단계 기록: 처음 한 번만 새 형식 · 한국 시간으로 옮깁니다(예전 탭은 그대로 둠).
function oldRow_(r) {
  return [
    r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm:ss') : String(r[0]),
    String(r[1]), r[4] === '성공' ? '통과' : '미통과', mmss_(num_(r[8], 600)),
    num_(r[7], 99), '(이전 기록 · 내역 없음)', String(r[11]), String(r[12])
  ];
}
function migrateOld_() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = sheet_();
  sh.getRange('A:A').setNumberFormat('@');
  let moved = 0, removed = 0;
  // 1) 이 탭 안에 섞인 예전 형식 줄 정리
  if (sh.getLastRow() > 1) {
    const cur = sh.getRange(1, 1, sh.getLastRow(), Math.max(sh.getLastColumn(), 13)).getValues();
    const keep = [cur[0].slice(0, HEADER.length)];
    cur.slice(1).forEach(r => {
      if (r[2] === '통과' || r[2] === '미통과') { keep.push(r.slice(0, HEADER.length)); return; }
      removed++;
      if (Number(r[2]) === 16 && !/연결 확인용/.test(String(r[12]))) { keep.push(oldRow_(r)); moved++; }
    });
    if (removed) {
      sh.getRange(1, 1, cur.length, cur[0].length).clearContent();
      sh.getRange(1, 1, keep.length, HEADER.length).setValues(keep);
    }
  }
  // 2) 예전 탭에서 테스트 단계 기록 옮기기 (처음 한 번)
  if (!props.getProperty('migrated_v2')) {
    ss.getSheets().forEach(old => {
      if (old.getName() === SHEET_NAME || old.getLastRow() < 2) return;
      const v = old.getDataRange().getValues();
      if (String(v[0][2]) !== '미션' || String(v[0][8]).indexOf('소요') < 0) return;
      const rows = v.slice(1).filter(r => Number(r[2]) === 16 && !/연결 확인용/.test(String(r[12]))).map(oldRow_);
      if (rows.length) { sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADER.length).setValues(rows); moved += rows.length; }
    });
    props.setProperty('migrated_v2', '1');
  }
  if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, HEADER.length).sort({ column: 1, ascending: true });
  return moved + '건 옮김 · 잘못 들어간 예전 형식 ' + removed + '줄 정리';
}

// 붙여 넣은 뒤 한 번 실행: 권한 승인 · 시간대(한국) 설정 · 예전 테스트 기록 옮기기
function testConnection() {
  const moved = migrateOld_();
  Logger.log('연결된 시트: ' + SpreadsheetApp.openById(SHEET_ID).getName() + ' / ' + SHEET_NAME + ' 행 수: ' + sheet_().getLastRow() + ' / ' + moved + ' / 지금(한국): ' + now_());
}
