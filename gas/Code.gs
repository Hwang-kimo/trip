/**
 * =========================================================
 *  여행 일정 웹앱 — 구글 시트 저장 서버 (Google Apps Script)
 *  제작자 교육정보부 교사 황기모
 * ---------------------------------------------------------
 *  화면은 GitHub Pages(index.html)에서 열고, 이 스크립트는 데이터 저장·환율 조회만 담당합니다.
 *  · 구글 시트의 [확장 프로그램] → [Apps Script]에서 만들어야 합니다(시트에 붙은 스크립트).
 *  · 모든 요청은 '연결 키'가 맞아야 처리합니다. 키는 setup 실행 시 만들어져 실행 로그에 표시됩니다.
 *  · 배포: 웹 앱 / 실행 사용자 '나' / 액세스 권한 '모든 사용자'
 *    (화면이 다른 주소에서 접속하므로 '모든 사용자'가 필요하며, 연결 키로 보호합니다)
 * =========================================================
 */

const SHEET_TRIPS = '여행데이터';
const SHEET_RATES = '환율';
const CHUNK = 40000;   // 셀 1개 최대 50,000자 → 40,000자씩 나누어 저장
const DATA_COL = 8;    // H열부터 데이터 조각
const VERSION = '2026-12-22';

/* ---------- 요청 처리 ---------- */
const API = {
  ping: () => ({ app: 'travel', version: VERSION, sheet: SpreadsheetApp.getActive().getName() }),
  list: () => apiList_(),
  get: id => apiGet_(id),
  save: (json, base, force) => apiSave_(json, base, force),
  remove: id => apiDelete_(id),
  rates: codes => apiRates_(codes)
};

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || String(req.key || '') !== key) throw new Error('AUTH');
    const fn = API[req.action];
    if (!fn) throw new Error('알 수 없는 요청: ' + req.action);
    out = { ok: true, data: fn.apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** 주소를 브라우저로 열었을 때: 작동 확인용 안내 */
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'travel', version: VERSION, message: '여행 일정 서버가 작동 중입니다. 앱의 ⚙️ 저장 위치 설정에 이 주소를 입력하십시오.' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 최초 설정 ---------- */
/** 1회 실행: 권한 승인, 시트 준비, 연결 키 생성 → 실행 로그 확인 */
function setup() {
  tripsSheet_();
  ratesSheet_();
  UrlFetchApp.fetch('https://open.er-api.com/v6/latest/KRW', { muteHttpExceptions: true });
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, ''); props.setProperty('API_KEY', key); }
  Logger.log('✅ 준비 완료');
  Logger.log('연결 키: ' + key);
  Logger.log('다음: [배포] → [새 배포] → 웹 앱(실행: 나, 액세스: 모든 사용자) → 웹 앱 URL을 앱의 ⚙️ 저장 위치 설정에 입력');
}
/** 연결 키 다시 보기 */
function showKey() { Logger.log('연결 키: ' + PropertiesService.getScriptProperties().getProperty('API_KEY')); }
/** 연결 키 바꾸기 (키가 유출되었을 때) — 모든 기기에서 새 키로 다시 연결해야 함 */
function resetKey() {
  const key = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('API_KEY', key);
  Logger.log('새 연결 키: ' + key);
}

/* ---------- 시트 도구 ---------- */
function getSheet_(name, header) {
  const ss = SpreadsheetApp.getActive();
  if (!ss) throw new Error('이 스크립트는 구글 시트의 [확장 프로그램] → [Apps Script]에서 만들어야 합니다.');
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
  }
  return sh;
}
function tripsSheet_() { return getSheet_(SHEET_TRIPS, ['id', '여행명', '시작일', '종료일', '요약(JSON)', '수정시각', '조각수', '데이터(분할)']); }
function ratesSheet_() { return getSheet_(SHEET_RATES, ['통화', '1단위당 원화', '출처', '조회시각']); }
function findRow_(sh, id) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === String(id)) return i + 2;
  return 0;
}

/* ---------- 여행 목록 ---------- */
function apiList_() {
  const sh = tripsSheet_();
  const n = sh.getLastRow();
  const trips = [];
  if (n > 1) {
    sh.getRange(2, 1, n - 1, 6).getDisplayValues().forEach(r => {
      if (!r[0]) return;
      let meta = {};
      try { meta = JSON.parse(r[4] || '{}'); } catch (e) {}
      trips.push(Object.assign({ id: r[0], title: r[1], start: r[2], end: r[3], updated: Number(r[5]) || 0 }, meta));
    });
  }
  return { trips: trips };
}

/* ---------- 여행 1건 ---------- */
function apiGet_(id) {
  const sh = tripsSheet_();
  const row = findRow_(sh, id);
  if (!row) return null;
  const cnt = Number(sh.getRange(row, 7).getValue()) || 0;
  if (!cnt) return null;
  return sh.getRange(row, DATA_COL, 1, cnt).getValues()[0].map(p => String(p).replace(/^~/, '')).join('');   // '~' = 수식 오인 방지 표시
}

/* ---------- 여행 저장 (다른 기기 수정 충돌 감지) ---------- */
function apiSave_(json, baseUpdated, force) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const t = JSON.parse(json);
    if (!t || !t.id) throw new Error('여행 자료가 올바르지 않습니다');
    const sh = tripsSheet_();
    let row = findRow_(sh, t.id);
    if (row && !force) {
      const cur = Number(sh.getRange(row, 6).getValue()) || 0;
      if (cur && Number(baseUpdated || 0) && cur > Number(baseUpdated)) return { conflict: true, updated: cur };
    }
    if (!row) row = sh.getLastRow() + 1;
    const now = Date.now();
    t.updated = now;
    delete t.ui;                                   // 화면 상태는 각 기기에만 보관
    const text = JSON.stringify(t);
    const chunks = [];
    for (let i = 0; i < text.length; i += CHUNK) chunks.push('~' + text.slice(i, i + CHUNK));
    const meta = { countries: (t.countries || []).map(c => c.code), archived: !!t.archived, days: (t.days || []).length };
    const lastCol = sh.getLastColumn();
    if (lastCol >= DATA_COL) sh.getRange(row, DATA_COL, 1, lastCol - DATA_COL + 1).clearContent();
    sh.getRange(row, 1, 1, 7).setNumberFormat('@')
      .setValues([[t.id, t.title || '', t.start || '', t.end || '', JSON.stringify(meta), String(now), String(chunks.length)]]);
    sh.getRange(row, DATA_COL, 1, chunks.length).setNumberFormat('@').setValues([chunks]);
    return { ok: true, updated: now };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 여행 삭제 ---------- */
function apiDelete_(id) {
  const sh = tripsSheet_();
  const row = findRow_(sh, id);
  if (row) sh.deleteRow(row);
  return { ok: true };
}

/* ---------- 환율 (1단위당 원화): GOOGLEFINANCE → open.er-api.com, 3시간 캐시 ---------- */
function apiRates_(codes) {
  codes = (codes || []).map(String).filter(c => /^[A-Z]{3}$/.test(c) && c !== 'KRW');
  const cache = CacheService.getScriptCache();
  const out = {};
  const need = [];
  codes.forEach(c => { const v = cache.get('rate_' + c); if (v) out[c] = JSON.parse(v); else need.push(c); });
  if (!need.length) return out;

  const now = Date.now();
  const miss = [];
  try {
    const sh = ratesSheet_();
    sh.getRange(2, 1, Math.max(sh.getLastRow(), 2), 4).clearContent();
    sh.getRange(2, 1, need.length, 1).setValues(need.map(c => [c]));
    sh.getRange(2, 2, need.length, 1).setFormulas(need.map(c => ['=IFERROR(GOOGLEFINANCE("CURRENCY:' + c + 'KRW"),"")']));
    SpreadsheetApp.flush();
    Utilities.sleep(800);
    const vals = sh.getRange(2, 2, need.length, 1).getValues();
    need.forEach((c, i) => { const v = Number(vals[i][0]); if (v > 0) out[c] = { v: v, src: 'Google Finance', at: now }; else miss.push(c); });
  } catch (e) { need.forEach(c => { if (!out[c]) miss.push(c); }); }

  if (miss.length) {
    try {
      const r = JSON.parse(UrlFetchApp.fetch('https://open.er-api.com/v6/latest/KRW', { muteHttpExceptions: true }).getContentText());
      if (r && r.rates) miss.forEach(c => { if (r.rates[c]) out[c] = { v: 1 / r.rates[c], src: 'open.er-api.com', at: now }; });
    } catch (e) {}
  }
  try {
    ratesSheet_().getRange(2, 1, need.length, 4)
      .setValues(need.map(c => [c, out[c] ? out[c].v : '', out[c] ? out[c].src : '조회 실패', new Date(now)]));
  } catch (e) {}
  need.forEach(c => { if (out[c]) cache.put('rate_' + c, JSON.stringify(out[c]), 10800); });
  return out;
}
