/**
 * 진도기록 시트 자동 입력용 Apps Script
 *
 * 배포 방법:
 * 1) 중등 또는 고등 진도과제 기록표 시트 아무거나 열기
 * 2) 상단 메뉴 확장 프로그램 > Apps Script
 * 3) 기본으로 열려있는 Code.gs 내용을 전부 지우고 이 파일 내용을 붙여넣기
 * 4) 우측 상단 저장(디스크 아이콘)
 * 5) 배포 > 새 배포 > 유형 선택(톱니바퀴) > 웹 앱
 *    - 설명: 아무거나 (예: 진도기록 입력 API)
 *    - 다음 사용자 권한으로 실행: 나
 *    - 액세스 권한이 있는 사용자: 전체
 * 6) 배포 클릭 → 권한 승인(본인 계정) → 생성된 웹 앱 URL 복사
 *    (예: https://script.google.com/macros/s/AKfycb.../exec)
 * 7) 그 URL을 그대로 전달해주면 홈페이지 쪽 입력 폼에 연결합니다.
 *
 * 선생님 암호 (없으면 아무도 저장할 수 없다):
 *   프로젝트 설정(톱니바퀴) > 스크립트 속성 > 속성 추가 → 속성: TEACHER_KEY / 값: 암호 (10자 이상)
 *   암호를 바꿀 때도 이 값만 고치면 된다. 저장소가 공개이므로 이 파일에는 절대 적지 않는다.
 *
 * 코드를 고친 뒤에는 [새 배포]가 아니라 배포 > 배포 관리 > 수정(연필) > 버전: 새 버전 으로 배포해야 주소가 그대로다.
 */

const SHEETS = {
  mid:  '1lMg29yBF5H1npC0afxubHsfnjxdjA6jl_IBK39eLp6s', // 진도과제 기록표(중등)
  high: '1Mqldv3QQZ1c5CaR6n9onFKTE8iTbyuyHlgKEBAzsBqo'  // 진도과제 기록표(고등)
};
const SHEET_TAB_NAME = '입력';
const DAY_COL_START = 7; // G열 = 월 (1-indexed)
const DAY_NAMES = ['월', '화', '수', '목', '금', '토', '일'];
const MIN_KEY_LENGTH = 10; // 짧은 암호는 계속 넣어 보면 맞힐 수 있다

function doPost(e) {
  let result;
  try {
    const body = JSON.parse(e.postData.contents);
    if (!isTeacher(body.key)) result = { ok: false, auth: true, error: '선생님 암호가 맞지 않습니다' };
    else result = Array.isArray(body.writes) ? writeCells(body.writes) : writeCell(body);
  } catch (err) {
    result = { ok: false, error: String(err) };
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 스크립트 속성에 적어 둔 암호와 같은지 확인한다. 암호가 없거나 너무 짧으면 아무도 통과시키지 않는다 */
function isTeacher(key) {
  const saved = String(PropertiesService.getScriptProperties().getProperty('TEACHER_KEY') || '').trim();
  return saved.length >= MIN_KEY_LENGTH && typeof key === 'string' && key.trim() === saved;
}

/**
 * 여러 칸을 한 번의 요청으로 저장한다. 칸마다 요청을 보내면 시트 전체를 매번 다시
 * 읽어야 해서 칸 수만큼 느려지므로, 시트별로 한 번만 읽고 전부 기록한다.
 */
function writeCells(writes) {
  const results = [];
  const byTarget = {};
  writes.forEach(function (w, i) {
    (byTarget[w.target] || (byTarget[w.target] = [])).push({ w: w, i: i });
  });

  Object.keys(byTarget).forEach(function (target) {
    const entries = byTarget[target];

    if (!SHEETS[target]) {
      entries.forEach(function (it) { results[it.i] = { ok: false, error: 'invalid target: ' + target }; });
      return;
    }
    const sheet = SpreadsheetApp.openById(SHEETS[target]).getSheetByName(SHEET_TAB_NAME);
    if (!sheet) {
      entries.forEach(function (it) { results[it.i] = { ok: false, error: '"입력" 시트를 찾을 수 없습니다' }; });
      return;
    }

    const rowIndex = buildRowIndex(sheet.getDataRange().getValues());

    entries.forEach(function (it) {
      const w = it.w;
      const dayIdx = DAY_NAMES.indexOf(w.day);
      if (dayIdx === -1) {
        results[it.i] = { ok: false, error: 'invalid day: ' + w.day };
        return;
      }
      const row = rowIndex[rowKey(w.week, w.grade, w.className, w.teacher, w.subject, w.rowType)];
      if (!row) {
        results[it.i] = { ok: false, error: '해당 행을 찾지 못했습니다 (주차/학년/반/선생님/과목 확인 필요)' };
        return;
      }
      sheet.getRange(row, DAY_COL_START + dayIdx).setValue(w.text);
      results[it.i] = { ok: true, row: row };
    });
  });

  const failed = results.filter(function (r) { return !r || !r.ok; }).length;
  return { ok: failed === 0, results: results, saved: results.length - failed, failed: failed };
}

function rowKey(week, grade, className, teacher, subject, rowType) {
  return [week, grade, className, teacher, subject, rowType].join('|~|');
}

/** 병합 셀 때문에 비어있는 주차/학년/반/담당/과목 칸을 위에서부터 이어받아 행 위치를 색인한다 */
function buildRowIndex(data) {
  const index = {};
  let curWeek = '', curGrade = '', curClass = '', curTeacher = '', curSubject = '';

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rawWeek = String(row[0] || '').trim();
    const rawGrade = String(row[1] || '').trim();
    const rawClass = String(row[2] || '').trim();
    const rawTeacher = String(row[3] || '').trim();
    const rawSubject = String(row[4] || '').trim();
    const rType = String(row[5] || '').trim();

    if (rawWeek) curWeek = rawWeek;
    if (rawGrade) curGrade = rawGrade;
    if (rawClass) curClass = rawClass;
    if (rawTeacher) curTeacher = rawTeacher;
    if (rawSubject) curSubject = rawSubject;
    if (!rType) continue;

    const key = rowKey(curWeek, curGrade, curClass, curTeacher, curSubject, rType);
    if (!(key in index)) index[key] = i + 1; // 1-indexed sheet row, 첫 번째 일치만
  }
  return index;
}

function writeCell(body) {
  const { target, week, grade, className, teacher, subject, rowType, day, text } = body;

  if (!SHEETS[target]) return { ok: false, error: 'invalid target: ' + target };
  const dayIdx = DAY_NAMES.indexOf(day);
  if (dayIdx === -1) return { ok: false, error: 'invalid day: ' + day };

  const ss = SpreadsheetApp.openById(SHEETS[target]);
  const sheet = ss.getSheetByName(SHEET_TAB_NAME);
  if (!sheet) return { ok: false, error: '"입력" 시트를 찾을 수 없습니다' };

  const rowIndex = buildRowIndex(sheet.getDataRange().getValues());
  const targetRow = rowIndex[rowKey(week, grade, className, teacher, subject, rowType)] || -1;

  if (targetRow === -1) {
    return { ok: false, error: '해당 행을 찾지 못했습니다 (주차/학년/반/선생님/과목 확인 필요)' };
  }

  const col = DAY_COL_START + dayIdx;
  sheet.getRange(targetRow, col).setValue(text);

  return { ok: true, row: targetRow, col: col };
}

/** 배포 후 브라우저에서 웹앱 URL을 직접 열어보면 이 응답이 보입니다 (정상 배포 확인용) */
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, message: '진도기록 입력 API 정상 작동 중' }))
    .setMimeType(ContentService.MimeType.JSON);
}
