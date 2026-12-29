/**
 * 2026 생기부 수정사항 모으기: 자동 입력
 * 붙이는 곳: 구글 시트 > 확장 프로그램 > Apps Script (기존 내용을 지우고 전체 붙여 넣기)
 * 배포: 배포 > 새 배포 > 웹 앱 > 실행: 나, 액세스 권한: 모든 사용자
 * 나온 주소(/exec로 끝남)를 프로그램의 [보내기 설정 > 자동 입력 주소]에 넣습니다.
 */
const SHEET_NAME = '모으기';
const COLS = 12;

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // 여러 반이 동시에 넣어도 섞이지 않게 차례로 처리
    const rows = JSON.parse(e.postData.contents).rows;
    if (!Array.isArray(rows) || !rows.length || rows.length > 3000) throw new Error('넣을 내용이 없거나 너무 많습니다.');
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error("'" + SHEET_NAME + "' 시트가 없습니다.");

    const last = lastRow_(sheet);
    const old = last > 1 ? sheet.getRange(2, 1, last - 1, COLS).getDisplayValues() : [];
    const seen = {};
    old.forEach(r => seen[key_(r)] = true);

    const add = [];
    rows.forEach(r => {
      if (!Array.isArray(r)) return;
      const v = Array.from({ length: COLS }, (_, i) => cell_(r[i]));
      const k = key_(v);
      if (seen[k]) return; // 같은 요청은 한 번만
      seen[k] = true;
      add.push(v);
    });
    if (add.length) {
      const need = last + add.length - sheet.getMaxRows();
      if (need > 0) sheet.insertRowsAfter(sheet.getMaxRows(), need);
      sheet.getRange(last + 1, 1, add.length, COLS).setValues(add);
      // 과목, 학기, 학년, 반, 번호 순서로 정렬 ('처리' 칸도 줄과 함께 움직임)
      sheet.getRange(2, 1, last + add.length - 1, COLS).sort([1, 2, 3, 4, 5]);
    }
    return json_({ ok: true, added: add.length, skipped: rows.length - add.length });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function lastRow_(sheet) { // N열 안내 글은 빼고 A열만 봄
  const v = sheet.getRange(1, 1, sheet.getMaxRows(), 1).getDisplayValues();
  let n = v.length;
  while (n > 1 && !v[n - 1][0]) n--;
  return n;
}
function cell_(x) {
  const s = String(x == null ? '' : x).slice(0, 500);
  if (/^\d{1,3}$/.test(s)) return Number(s); // 반과 번호가 1, 2, 10 순서가 되도록
  return /^[=+\-@]/.test(s) ? "'" + s : s;   // 수식으로 바뀌지 않게
}
function key_(r) { return r.slice(0, 9).map(x => String(x).replace(/^'+/, '')).join('|'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
