/**
 * 학부모용 과제 조회 (읽기 전용)
 *
 * ⚠ 기존 '진도기록 입력 API (삭제금지)' 와는 별개의 새 프로젝트에 넣는다.
 *   입력 API 주소는 시트에 쓸 수 있으므로 학부모 페이지에 절대 넣지 않는다.
 *
 * 이 스크립트는 시트를 읽기만 하고, 학생 이름·점수·출결이 적힌 줄과 선생님 코드·진도·EPS 를 뺀 과제만 내보낸다.
 *
 * 배포: script.google.com '학부모 과제 조회 (삭제금지)' → 이 내용과 ParentView.appsscript.json 을 붙여넣기 → 저장 → 배포 관리 > 새 버전
 *       실행: 나 / 액세스 권한: 모든 사용자
 */
/** 구글 로그인용 클라이언트 ID (공개되어도 되는 값). 비어 있으면 아무에게도 내용을 보내지 않는다 */
const CLIENT_ID = '41955355879-m5rgdtkmqm0834rg5u274601pict7glc.apps.googleusercontent.com';

const SHEETS = {
  mid:  '1lMg29yBF5H1npC0afxubHsfnjxdjA6jl_IBK39eLp6s',
  high: '1Mqldv3QQZ1c5CaR6n9onFKTE8iTbyuyHlgKEBAzsBqo'
};
const TAB = '입력';
const DAYS = ['월', '화', '수', '목', '금', '토', '일'];
const SHOW_ROWS = ['과제'];           // 과제만 보여 준다. 진도와 EPS 는 내보내지 않는다
const LIST_WEEKS = 5;                 // 검색에 나오는 반: 최근 5개 주차에 있던 반
const CACHE_SECONDS = 600;

/** 주소를 직접 열었을 때: 작동 여부만 알려 준다. 진도는 로그인한 요청(doPost)에만 보낸다 */
function doGet() {
  return json({ ok: true, message: '학부모 과제 조회 작동 중' });
}

function doPost(e) {
  let out;
  try {
    const body = JSON.parse(e.postData.contents);
    if (!isSignedIn(String(body.token || ''))) out = { ok: false, login: true, error: '로그인이 필요합니다' };
    else if (body.c) out = classResponse(String(body.c));
    else out = { ok: true, classes: cachedJson('list', function () { return buildAll().list; }) };
  } catch (err) {
    out = { ok: false, error: '지금은 불러올 수 없습니다' }; // 내부 오류 내용은 밖으로 내보내지 않는다
  }
  return json(out);
}

function json(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}

/** 구글이 발급한 로그인 증표가 맞는지 구글에 물어본다. 누가 봤는지는 저장하지 않는다 */
function isSignedIn(token) {
  if (!CLIENT_ID || !token || token.length > 4000) return false;
  const cache = CacheService.getScriptCache(), key = 't:' + digest(token), now = Date.now() / 1000;
  const until = Number(cache.get(key));
  if (until) return until > now;
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo', { method: 'post', payload: { id_token: token }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return false;
  const info = JSON.parse(res.getContentText());
  const ok = info.aud === CLIENT_ID && /^(https:\/\/)?accounts\.google\.com$/.test(info.iss) && Number(info.exp) > now;
  if (ok) cache.put(key, String(info.exp), CACHE_SECONDS);
  return ok;
}

function classResponse(key) {
  const data = cachedJson('c:' + digest(key), function () { return buildAll().classes[key] || null; });
  return data ? { ok: true, data: data } : { ok: false, error: '반을 찾지 못했습니다' };
}

let BUILT = null;
function buildAll() {
  if (BUILT) return BUILT;
  const tables = {};
  Object.keys(SHEETS).forEach(function (t) {
    // SpreadsheetApp 은 쓰기 권한까지 요구해서, 읽기 권한만으로 되는 Sheets 서비스를 쓴다. 뒤쪽 빈 칸은 생략되어 오므로 채운다
    tables[t] = Sheets.Spreadsheets.Values.get(SHEETS[t], TAB).values.map(function (r) {
      while (r.length < 13) r.push('');
      return r;
    });
  });
  BUILT = buildPublic(tables, new Date());
  return BUILT;
}

function digest(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8));
}

function cachedJson(key, make) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const value = make();
  // 한 번 읽은 김에 모든 반을 저장해 두면 다음 학부모는 바로 본다
  const all = {};
  if (BUILT) {
    all.list = JSON.stringify(BUILT.list);
    Object.keys(BUILT.classes).forEach(function (k) { all['c:' + digest(k)] = JSON.stringify(BUILT.classes[k]); });
  }
  try { cache.putAll(all, CACHE_SECONDS); } catch (err) { /* 너무 크면 저장하지 않고 그냥 보낸다 */ }
  return value;
}

/* ───────── 아래는 구글 기능을 쓰지 않는 순수 계산 ───────── */

function buildPublic(tables, now) {
  const people = learnNames(tables);
  const list = [], classes = {};
  Object.keys(tables).forEach(function (target) {
    const weeks = readWeeks(tables[target], now);          // 시작한 주차만, 최신순
    const recent = weeks.slice(0, LIST_WEEKS);
    const seen = {};
    recent.forEach(function (w, i) {
      w.order.forEach(function (ck) {
        if (seen[ck]) return;
        seen[ck] = true;
        const parts = ck.split('\t');
        const id = [target, parts[0], parts[1]].join('|');
        // 이번 주는 비어 있어도 보여 주고('아직 기록이 없습니다'), 지난 주차는 기록이 있는 주만 보낸다
        const shown = weeks.filter(function (x) { return x.classes[ck]; }).map(function (x) {
          return { label: x.label, subjects: cleanSubjects(x.classes[ck], people) };
        }).filter(function (x) { return x.subjects.length || x.label === weeks[0].label; });
        if (!shown.length) return;
        list.push({ id: id, grade: parts[0], name: parts[1], last: i === 0 ? '' : shown[0].label });
        classes[id] = { grade: parts[0], name: parts[1], weeks: shown };
      });
    });
  });
  return { list: list, classes: classes };
}

function readWeeks(rows, now) {
  const byLabel = {}, weeks = [];
  let week = null, grade = '', cls = '', entry = null;
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i].map(function (v) { return String(v || '').trim(); });
    if (r[0]) {
      const start = weekStart(r[0], now);
      week = null;
      if (start && start <= now) {
        week = byLabel[r[0]];
        if (!week) { week = byLabel[r[0]] = { label: r[0], start: start, classes: {}, order: [] }; weeks.push(week); }
      }
    }
    if (r[1]) grade = r[1];
    if (r[2]) cls = r[2];
    if (r[1] || r[2] || r[0]) entry = null;
    if (!r[5] || !week || !grade || !cls) continue;
    const ck = grade + '\t' + cls;
    if (!week.classes[ck]) { week.classes[ck] = []; week.order.push(ck); }
    if (r[3] || r[4]) { entry = { subject: r[4], rows: {} }; week.classes[ck].push(entry); }
    if (!entry || SHOW_ROWS.indexOf(r[5]) === -1) continue;
    entry.rows[r[5]] = r.slice(6, 13);
  }
  return weeks.sort(function (a, b) { return b.start - a.start; });
}

/** '12/28~1/3' 의 시작일. 연도가 없으므로 석 달 뒤까지만 앞날로 보고 그보다 멀면 지난해로 읽는다 */
function weekStart(label, now) {
  const m = label.match(/(\d+)\s*\/\s*(\d+)\s*[~\-]\s*(\d+)\s*\/\s*(\d+)/);
  if (!m) return null;
  const limit = new Date(now.getFullYear(), now.getMonth() + 3, now.getDate());
  let y = now.getFullYear() + 1;
  while (y > now.getFullYear() - 1 && new Date(y, m[1] - 1, +m[2]) > limit) y--;
  return new Date(y, m[1] - 1, +m[2]);
}

function cleanSubjects(entries, people) {
  const out = [];
  entries.forEach(function (en) {
    const days = [];
    DAYS.forEach(function (d, i) {
      const item = { day: d };
      SHOW_ROWS.forEach(function (t) {
        const text = cleanCell((en.rows[t] || [])[i], people);
        if (text) item[t] = text;
      });
      if (SHOW_ROWS.some(function (t) { return item[t]; })) days.push(item);
    });
    if (days.length) out.push({ subject: en.subject, days: days });
  });
  return out;
}

/* ───────── 이름·점수·출결 거르기 ───────── */

const SURNAMES = '김이박최정강조윤장임한오서신권황안송류유전홍고문양손배백허남심노하곽성차주우구민진지엄채원천방공현함변염여추도석선설마길연위표명기반왕금옥육인맹제모탁국어은편용';
const NAME = '[' + SURNAMES + '][가-힣]{2}';
/** 이름처럼 생겼지만 수업 내용인 말 */
const NOT_NAMES = ['안테나', '진행률', '진도율', '최고점', '최저점', '전범위', '전문항', '문제풀', '마무리', '금요일', '우리말', '오답률', '정답률',
  '기출픽', '유형별', '단원별', '이등변', '방정식', '도함수', '이차식', '기본편', '심화편', '유형편', '서술형', '선택형', '주관식', '하위권', '중위권', '상위권', '최상위', '차상위', '전두환', '박정희', '이승만', '김영삼', '김대중', '노태우', '전체적',
  '조정하', '변화하', '염기성', '윤리학', '노찬성', '박시봉', '진솔한', '한대중', '채우기', '전자기', '선지별', '구두로', '제대로', '주기성', '이온화', '유리창', '유리식', '옥수수', '송나라', '이슬람', '이온식', '표기한',
  '전동기', '전단원', '최대한', '반모음', '정리지', '추가로', '정의관', '현미경', '원운동', '성리학', '양명학', '유형서', '송곡고', '현대시', '모세관', '변화율',
  '조정식', '유용성', '인문학', '전인원', '이하인', '공리주', '민주주', '제국주', '유리수', '유기물', '무기물', '주기율', '원자량', '원주율', '정사영', '기상도', '우주선', '태양계',
  '고구려', '한나라', '명나라', '원나라', '이성계', '정도전', '세종대', '광해군', '이순신', '신사임', '유관순', '홍경래', '전봉준', '안창호', '김구가', '윤동주', '김소월', '이육사', '정지용', '박지원', '정약용', '이상화', '한용운'];
const NAME_WITH_RESULT = new RegExp('(^|[^가-힣])(' + NAME + ')(?=\\s*(?:\\([^)]*\\))?\\s*[:：,·—–-]?\\s*(?:(?:일대일|교과서|총)\\s*)?(?:\\d+(?:\\.\\d+)?\\s*(?:%|점|\\/\\s*\\d+)|결석|결시|지각|조퇴|미완료|미제출|미응시))', 'g');

/** 이름에 쓰이는 글자. 성 + 이 글자 두 개로 된 말은 처음 보는 이름이라도 학생 이름으로 보고 뺀다 (수업 내용인 말은 NOT_NAMES 에 적는다) */
const GIVEN_1 = '가강건경고관광교구국권규근기길나남노다단대도동두라로루리마명모무문미민박범별병보봉비상새서석선설성세소솔송수순슬승시신아안애연영예오온용우운원유윤은응의이인일자재정제조종주준중지진찬창채철초충태택하학한해향현형혜호홍화환효훈휘희';
const GIVEN_2 = '강건겸경곤관광교구국권규균근기길나남녕담도돈동두라란람랑래로록룡루류륜률리린림민마명모미배백범별병복봉빈산상서석선설섭성세소솔송수숙순슬승시식신아안애언연열영예오옥온완용우욱운웅원유윤율은을음이인일임자재정제조종주준중지진찬창채철춘태택표하학한항해헌혁현형혜호홍화환회후훈휘휼희';
const NAME_SHAPE = new RegExp('^[' + SURNAMES + '][' + GIVEN_1 + '][' + GIVEN_2 + ']$');
/** 이름이기도 하지만 수업에서 더 자주 쓰는 두 글자 말 (성까지 붙은 이름은 그대로 거른다) */
const NOT_GIVEN = ['도형', '지혜', '자기', '단원', '모음', '운동', '문학', '대한', '인원', '정의', '원주', '유리', '지구', '기하', '미정', '이상', '성질', '구성', '지문', '문제', '시제', '사회', '국어', '영어', '수학', '과학', '역사', '정리', '진도', '과제', '기본', '심화'];
/** '수연: 워크북' 처럼 줄 머리에 이름만 적은 경우를 찾는다. 학교·과목·작품 이름은 아래 말로 구분한다 */
const LABEL_WORDS = ('비유 해석 문제 유형 해설 진도 순서 단원 예상 다시 마음 형식 자기 소리 교재 순환 예정 조정 경일 무학 구성 조건 시제 현재 미래 주제 선택 지구 운동 시조 연산 동마 선지 상태 진화 정리 강화 ' +
  '창제 원리 소화 이유 문항 세기 원소 동일 지혜 이해 중상 학교 수학 원래 동아 설명 이후 학기 문학 명상 초기 모음 이동 길이 구조 한수 명제 소음 운수 종류 광희 가지 모두 소설 인원 비율 예시 형성 인권 문화 중국 문자 인용 영수 ' +
  '선별 일식 다음 자음 원자 중하 교시 구상 은하 우리 우주 지시 화자 환원 대화 우성 연주 의미 초성 이제 보기 구두 수라 영영 기후 성동 성수 시민 유도 환경 도선 비상 대성 수완 화학 유지 경우 별도 일제 효율 중세 현상 상시 ' +
  '이용 미리 향후 일일 연설 우선 오류 수정 대표 윤리 기회 비용 유동 나이 수준 이이 수열 이온 대기 일숙 별로 대한 이상 순자 종강 인구 하루 대우 지정 자성 수강 자율 기록 기준 보유 순열 관성 지수 정시 조선 고려 신라 가야 ' +
  '정의 기하 원주 공주 상하 자연 인문 인간 정신 정치 정부 전기 전자 상담 사상 사회 공지 공통 국사 무여 서디 송곡 금호 자양 마장 한대 행당 예고 상고 동명 진로 제자 주의 추가 오전 오후 주말 도형 미정 성질 기본 심화 과제').split(' ');
const LABEL_LINE = /^[-–•*\s\d.()<\[]*((?:[가-힣]{2}\s*[,/·]\s*)*[가-힣]{2})\s*[:：>)\]]/;
function labelNames(line) {
  const m = line.match(LABEL_LINE);
  if (!m) return [];
  return m[1].split(/[^가-힣]+/).filter(function (w) {
    return GIVEN_1.indexOf(w[0]) !== -1 && GIVEN_2.indexOf(w[1]) !== -1 && LABEL_WORDS.indexOf(w) === -1;
  });
}
function looksLikeName(w) { return NAME_SHAPE.test(w) && NOT_NAMES.indexOf(w) === -1; }

/** 시트 전체에서 '이름 + 점수/암기율/결석' 꼴로 한 번이라도 나온 이름을 모은다. 새 학생도 저절로 들어온다 */
function learnNames(tables) {
  const full = {}, given = {};
  Object.keys(tables).forEach(function (t) {
    tables[t].forEach(function (r, i) {
      if (!i) return;
      for (let c = 6; c < 13; c++) {
        const v = String(r[c] || '');
        if (!v) continue;
        v.split(/[^가-힣]+/).forEach(function (w) { if (looksLikeName(w)) full[w] = true; });
        let m;
        NAME_WITH_RESULT.lastIndex = 0;
        while ((m = NAME_WITH_RESULT.exec(v))) if (NOT_NAMES.indexOf(m[2]) === -1) full[m[2]] = true;
        // '이름, 이름: 88%' · '이름 이름 100%' 처럼 결과 앞에 나열된 이름
        v.split('\n').forEach(function (line) {
          labelNames(line).forEach(function (n) { given[n] = true; });
          const run = line.match(new RegExp('^[-\\s]*((?:' + NAME + '(?:\\([^)]*\\))?[\\s,·:]*){2,})(?:일대일\\s*)?\\d+(?:\\.\\d+)?\\s*(?:%|점)'));
          if (run) (run[1].match(new RegExp(NAME, 'g')) || []).forEach(function (n) { if (NOT_NAMES.indexOf(n) === -1) full[n] = true; });
        });
      }
    });
  });
  Object.keys(full).forEach(function (n) { if (NOT_GIVEN.indexOf(n.slice(1)) === -1) given[n.slice(1)] = true; });
  return { full: full, given: given };
}

const RESULT_LINE = /통과\s*\d+\s*\/|전원\s*\d+\s*%|결석|결시|지각|조퇴|미제출|미응시|미완료|미통과|응시\s*\d+\s*명|채점\s*\d+\s*명|평균|최고점|최저점|증감|취약|상담|재시|하위권|점\s*미만|일대일\s*\d|\d(?:\.\d+)?\s*점/;
const RESULT_HEADER = /진행률|현황|명단|순위|성적/;

function cleanCell(value, people) {
  const text = String(value || '').trim();
  if (!text) return '';
  const lines = text.split('\n').filter(function (l) { return !isPrivateLine(l, people); });
  const out = lines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
  return /[가-힣A-Za-z0-9]/.test(out) && !/^x$/i.test(out) ? out : '';
}

function isPrivateLine(line, people) {
  if (RESULT_LINE.test(line.replace(/\d+\s*점\s*만점/g, ''))) return true;
  if (RESULT_HEADER.test(line) || labelNames(line).length) return true;
  const words = line.split(/[^가-힣]+/).filter(Boolean);
  return words.some(function (w) { return isName(w, people); })
    || new RegExp('^[-\\s]*' + NAME + '\\s*(?:\\([^)]*\\))?\\s*[:：]').test(line) && !NOT_NAMES.some(function (n) { return line.indexOf(n) !== -1; });
}

const PARTICLES = /(?:이는|이가|이도|이만|에게|한테|학생|이랑|은|는|이|가|도|만|의|를|을|랑|과|와)$/;
function isName(word, people) {
  if (NOT_NAMES.indexOf(word) !== -1) return false;
  const forms = [word, word.replace(PARTICLES, '')];
  if (looksLikeName(forms[0]) || looksLikeName(forms[1])) return true;
  return forms.some(function (f) { return people.full[f] === true || (f.length === 2 && people.given[f] === true); })
    || Object.keys(people.full).some(function (n) { return word.indexOf(n) === 0; });
}
