/**
 * 구글 설문 → 스프레드시트 자동 저장 → 실시간 대시보드 (Apps Script 웹앱)
 *
 * 1) 구글 설문의 [응답] 탭에서 "스프레드시트에 연결"로 응답 시트를 만듭니다.
 * 2) 그 스프레드시트에서 [확장 프로그램] > [Apps Script]를 열고
 *    이 파일(Code.gs)과 Index.html을 붙여 넣습니다.
 * 3) 아래 CONFIG만 고친 뒤 [배포] > [새 배포] > 웹 앱으로 배포합니다.
 */

const CONFIG = {
  // 화면 제목/설명
  TITLE: '설문 응답 실시간 대시보드',
  SUBTITLE: '구글 설문에 응답하면 시트에 자동 저장되고, 이 화면에 실시간으로 반영됩니다.',

  // 비워 두면 이 스크립트가 붙어 있는 스프레드시트를 사용합니다.
  // 독립 스크립트로 만들었다면 스프레드시트 URL의 /d/ 와 /edit 사이 ID를 넣으세요.
  SPREADSHEET_ID: '',

  // 비워 두면 첫 번째 시트(보통 '설문지 응답 시트1')를 사용합니다.
  SHEET_NAME: '',

  // '구글 설문 응답하기' 버튼에 연결할 설문 주소 (비우면 버튼 숨김)
  FORM_URL: '',

  // 화면이 시트를 다시 읽는 간격(초)
  REFRESH_SECONDS: 5,

  // 대시보드의 '+ 바로 등록' 버튼으로 시트에 직접 저장 허용 여부
  ALLOW_DIRECT_SUBMIT: true,

  // 작성자 이름으로 쓸 열(헤더에 이 단어가 들어간 첫 열)
  NAME_HEADER_PATTERN: '닉네임|이름|성명|작성자',

  // 화면에 절대 보여주지 않을 열 (개인정보 보호)
  HIDE_HEADER_PATTERN: '이메일|email|전화|연락처|휴대폰|학번',

  // 응답 내용에 아래 키워드가 들어 있으면 해당 유형(군집)으로 자동 분류합니다. 자유롭게 고치세요.
  CLUSTERS: [
    { name: '생성형 AI 활용', color: '#6d5efc', keywords: ['chatgpt', '챗gpt', '지피티', 'gpt', 'gemini', '제미나이', 'claude', '클로드', '뤼튼', '클로바', 'copilot', '코파일럿', '생성형', '프롬프트', 'ai'] },
    { name: '협업·공유', color: '#3b82f6', keywords: ['패들렛', 'padlet', '띵커벨', '잼보드', '구글 문서', '구글문서', '협업', '공유', '모둠', '토론', '갤러리'] },
    { name: '평가·피드백', color: '#10b981', keywords: ['피드백', '평가', '수행평가', '형성평가', '퀴즈', '카훗', 'kahoot', '퀴즈앤', '클래스카드', '채점', '루브릭'] },
    { name: '시각·멀티미디어 창작', color: '#f59e0b', keywords: ['캔바', 'canva', '미리캔버스', '영상', '이미지', '포스터', '카드뉴스', '음악', 'suno', '수노', '그림', '웹툰', '브루'] },
    { name: '데이터·탐구·코딩', color: '#ec4899', keywords: ['데이터', '통계', '그래프', '스프레드시트', '시뮬레이션', '코딩', '엔트리', '파이썬', 'python', '탐구', '실험'] },
    { name: '업무·학급경영', color: '#14b8a6', keywords: ['업무', '생기부', '생활기록부', '공문', '가정통신문', '자동화', '학급경영', '행정', '수업 설계', '계획'] }
  ],

  // 워드 클라우드에서 뺄 단어 (너무 흔한 단어)
  STOPWORDS: ['수업', '학생', '활용', '사용', '이용', '진행', '통해', '위해', '대한', '있는', '있게', '같은', '다양한', '정도', '그리고', '하지만', '그냥', '네', '아니오', '없음', '있음']
};

const CACHE_KEY = 'dashboard_v1';

/** 웹앱 진입점 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(CONFIG.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 응답 시트 가져오기 */
function getSheet_() {
  const ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('스프레드시트를 찾을 수 없습니다. CONFIG.SPREADSHEET_ID를 확인하세요.');
  const sh = CONFIG.SHEET_NAME ? ss.getSheetByName(CONFIG.SHEET_NAME) : ss.getSheets()[0];
  if (!sh) throw new Error('시트 "' + CONFIG.SHEET_NAME + '"를 찾을 수 없습니다.');
  return sh;
}

/** 헤더에서 타임스탬프/이름/질문 열 위치 찾기 */
function mapColumns_(headers) {
  const nameRe = new RegExp(CONFIG.NAME_HEADER_PATTERN, 'i');
  const hideRe = CONFIG.HIDE_HEADER_PATTERN ? new RegExp(CONFIG.HIDE_HEADER_PATTERN, 'i') : null;
  const tsIdx = headers.findIndex(function (h) { return /타임스탬프|timestamp/i.test(h); });
  const nameIdx = headers.findIndex(function (h, i) { return i !== tsIdx && h && nameRe.test(h); });
  const qIdx = [];
  headers.forEach(function (h, i) {
    if (!h || i === tsIdx || i === nameIdx) return;
    if (hideRe && hideRe.test(h)) return;
    qIdx.push(i);
  });
  return { tsIdx: tsIdx, nameIdx: nameIdx, qIdx: qIdx };
}

/** 대시보드에서 주기적으로 호출: 시트 → JSON */
function getDashboardData() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(CACHE_KEY);
  if (hit) return JSON.parse(hit);

  const data = buildData_();
  try {
    cache.put(CACHE_KEY, JSON.stringify(data), Math.max(1, CONFIG.REFRESH_SECONDS - 1));
  } catch (e) { /* 100KB 초과 시 캐시 생략 */ }
  return data;
}

function buildData_() {
  const sh = getSheet_();
  const range = sh.getDataRange();
  const values = range.getValues();
  const display = range.getDisplayValues();
  const headers = (values[0] || []).map(function (h) { return String(h).trim(); });
  const cols = mapColumns_(headers);

  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const disp = display[r];
    if (disp.every(function (v) { return v === ''; })) continue;
    const tsVal = cols.tsIdx >= 0 ? values[r][cols.tsIdx] : '';
    rows.push({
      id: r + 1, // 시트의 행 번호
      ts: tsVal instanceof Date ? tsVal.toISOString() : '',
      name: cols.nameIdx >= 0 ? (disp[cols.nameIdx] || '익명') : '익명',
      a: cols.qIdx.map(function (i) { return disp[i]; })
    });
  }

  return {
    config: {
      title: CONFIG.TITLE,
      subtitle: CONFIG.SUBTITLE,
      formUrl: CONFIG.FORM_URL,
      refreshSeconds: CONFIG.REFRESH_SECONDS,
      allowSubmit: CONFIG.ALLOW_DIRECT_SUBMIT,
      clusters: CONFIG.CLUSTERS,
      stopwords: CONFIG.STOPWORDS
    },
    nameHeader: cols.nameIdx >= 0 ? headers[cols.nameIdx] : '',
    questions: cols.qIdx.map(function (i) { return headers[i]; }),
    rows: rows,
    updatedAt: new Date().toISOString()
  };
}

/** 대시보드의 '+ 바로 등록'으로 시트에 한 줄 저장 */
function submitResponse(payload) {
  if (!CONFIG.ALLOW_DIRECT_SUBMIT) throw new Error('직접 등록 기능이 꺼져 있습니다.');
  payload = payload || {};
  const answers = payload.answers || {};
  const hasContent = Object.keys(answers).some(function (k) { return String(answers[k] || '').trim(); });
  if (!hasContent) throw new Error('내용을 한 칸 이상 입력해 주세요.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
    const cols = mapColumns_(headers);
    const row = headers.map(function () { return ''; });
    if (cols.tsIdx >= 0) row[cols.tsIdx] = new Date();
    if (cols.nameIdx >= 0) row[cols.nameIdx] = clean_(payload.name || '익명');
    cols.qIdx.forEach(function (i) {
      if (Object.prototype.hasOwnProperty.call(answers, headers[i])) row[i] = clean_(answers[headers[i]]);
    });
    sh.appendRow(row);
    CacheService.getScriptCache().remove(CACHE_KEY);
  } finally {
    lock.releaseLock();
  }
  return getDashboardData();
}

/** 수식 주입 방지 + 길이 제한 */
function clean_(v) {
  let s = String(v == null ? '' : v).trim().slice(0, 3000);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

/** 설문 제출 시 캐시를 비워 즉시 반영 (setupTrigger 실행 후 자동 동작) */
function onFormSubmitHandler() {
  CacheService.getScriptCache().remove(CACHE_KEY);
}

/** 한 번만 실행: 설문 제출 트리거 설치 */
function setupTrigger() {
  const ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  const exists = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'onFormSubmitHandler';
  });
  if (!exists) {
    ScriptApp.newTrigger('onFormSubmitHandler').forSpreadsheet(ss).onFormSubmit().create();
  }
  Logger.log('트리거 준비 완료');
}
