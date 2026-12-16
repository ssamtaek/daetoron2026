/**
 * 2026학년도 성지고등학교 교직원 대토론회 - Google Apps Script
 * 역할
 *  1) 명단·이동교실 시트를 웹앱에 JSON으로 제공 (doGet)
 *  2) Gemini 무료 API로 모둠 의견 AI 정리 (doPost, action=ai)  ※ API 키는 이 스크립트 안에만 보관되어 화면에 노출되지 않습니다.
 *  3) 결과를 새 시트 탭에 저장 (doPost, action=saveResults)
 *  4) 기기 임시키 (doPost, action=devCheck / devUnlock): OPEN_ENTRY=true면 비밀번호 없이 임시키 자동 발급, false(2026-12-16 행사 후)면 비밀번호 화면이고 자동 발급 키는 무효.
 *     명단 전체·'비고' 표시(편성제외)는 구글 로그인한 관리자(Firebase admins 확인) 또는 비밀번호로 받은 임시키만 받습니다.
 *  5) 성함 입력 입장 (doPost, action=find): 입력한 성함과 같은 분만 알려 줍니다(명단 전체는 관리자 기기만).
 *  6) 본인 확인 (doPost, action=chk): 명단 '비고'가 '불참'인 분인지 그 한 사람만 알려 줍니다.
 *
 * 처음 한 번: 상단 함수 선택에서 setup 을 골라 [실행] → 권한 허용 → '명단', '이동교실' 탭이 만들어집니다.
 * Gemini 키: [프로젝트 설정(톱니바퀴)] > [스크립트 속성] > 속성 GEMINI_API_KEY / 값 = 발급받은 키
 * 접속 비밀번호: 같은 곳 [스크립트 속성] > 속성 APP_PASSWORD / 값 = 비밀번호. 비워 두면 잠금 없이 열립니다.
 *   '기기' 탭의 줄을 지우면 그 기기는 다음 접속 때 비밀번호를 다시 물어봅니다.
 */

const ROSTER_SHEET = '명단';      // 열: 부서 | 직급 | 성명 | 비고(선택) (교과 열은 쓰지 않음)
//   비고 열: '편성제외' = 모둠 편성에서 빠짐, '불참' = 그 성함으로 접속하면 본인 확인 창을 한 번 띄움
//   (이 표시는 비밀번호를 통과한 기기에만 명단과 함께 전달되고 Firebase·GitHub 에는 남지 않습니다)
const ROOM_SHEET = '이동교실';     // 열: 모둠 | 교실
const DEVICE_SHEET = '기기';       // 열: 임시키 | 발급 시각 | 마지막 접속 | 기기 정보 (자동 생성)
const OPEN_ENTRY = false;         // true: 비밀번호 입력 없이 입장(임시키 자동 발급). false: 비밀번호 화면(자동 발급 키는 더 이상 통과하지 않음, 2026-12-16 행사 후)
const LOCK_MAX_FAILS = 50;         // 10분 동안 비밀번호를 이만큼 틀리면 10분간 입력을 막음
// 무료로 쓸 수 있는 Gemini 모델 후보(위에서부터 시도). 모델 이름이 바뀌어도 아래 자동 탐색이 대신 찾습니다.
// 특정 모델을 쓰고 싶으면 스크립트 속성 GEMINI_MODEL 에 모델 이름을 넣으세요.
const MODEL_CANDIDATES = ['gemini-3.5-flash-lite', 'gemini-3.6-flash', 'gemini-3.1-flash-lite', 'gemini-2.5-flash-lite', 'gemini-2.5-flash'];

/* ---------------- 웹 요청 ---------------- */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'data';
  try {
    if (action === 'data') return json_(dataResp_(String(e.parameter.dev || ''), ''));
    if (action === 'ping') return json_({ ok: true, time: new Date().toISOString() });
    return json_({ ok: false, error: '알 수 없는 요청: ' + action });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const props = PropertiesService.getScriptProperties();
    const token = props.getProperty('AI_TOKEN');
    if (token && body.token !== token) return json_({ ok: false, error: '토큰이 맞지 않습니다.' });
    if (body.action === 'devCheck') return json_(devCheck_(body));
    if (body.action === 'devUnlock') return json_(devUnlock_(body));
    if (body.action === 'chk') return json_(chk_(body));
    if (body.action === 'find') return json_(find_(body));
    if (body.action === 'data') return json_(dataResp_(String(body.dev || ''), String(body.idt || '')));
    if (body.action === 'ai') return json_(ai_(body));
    if (body.action === 'saveResults') return json_(saveResults_(body));
    return json_({ ok: false, error: '알 수 없는 요청' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------------- 접속 비밀번호 잠금 ---------------- */
function appPassword_() { return String(PropertiesService.getScriptProperties().getProperty('APP_PASSWORD') || '').trim(); }
function devSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(DEVICE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DEVICE_SHEET);
    sh.getRange(1, 1, 1, 4).setValues([['임시키', '발급 시각', '마지막 접속', '기기 정보']]).setFontWeight('bold').setBackground('#eef2fd');
    sh.setFrozenRows(1); sh.setColumnWidth(1, 260); sh.setColumnWidth(4, 420);
  }
  return sh;
}
function devFind_(tok) {
  if (!tok || tok.length < 20) return 0;
  const sh = devSheet_(), n = sh.getLastRow(); if (n < 2) return 0;
  const v = sh.getRange(2, 1, n - 1, 5).getValues();
  // 비밀번호 화면을 다시 켜면(OPEN_ENTRY=false) 비밀번호 없이 자동으로 받은 키('자동')는 통과하지 않음
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === tok) return (!OPEN_ENTRY && String(v[i][4]) === '자동') ? 0 : i + 2;
  return 0;
}
function devKind_(row) { return String(devSheet_().getRange(row, 5).getValue() || ''); }
function devCheck_(body) {
  if (!appPassword_()) return { ok: true, nolock: true };
  const row = devFind_(String(body.dev || ''));
  if (row) { devSheet_().getRange(row, 3).setValue(new Date()); return { ok: true }; }
  if (!OPEN_ENTRY) return { ok: false, invalid: true };
  // 비밀번호 없이 입장: 임시키를 자동 발급('기기' 탭 5번째 칸에 '자동')
  const tok = newTok_();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { const sh = devSheet_(); if (!sh.getRange(1, 5).getValue()) sh.getRange(1, 5).setValue('발급'); sh.appendRow([tok, new Date(), new Date(), String(body.ua || '').slice(0, 300), '자동']); } finally { lock.releaseLock(); }
  return { ok: true, token: tok };
}
function newTok_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); }
function devUnlock_(body) {
  const pw = appPassword_();
  if (!pw) return { ok: true, nolock: true };
  const cache = CacheService.getScriptCache(), fails = parseInt(cache.get('lockFails') || '0', 10);
  if (fails >= LOCK_MAX_FAILS) return { ok: false, blocked: true };
  if (String(body.pw || '').trim() !== pw) { cache.put('lockFails', String(fails + 1), 600); return { ok: false, wrong: true }; }
  const tok = newTok_();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { devSheet_().appendRow([tok, new Date(), new Date(), String(body.ua || '').slice(0, 300), '비밀번호']); } finally { lock.releaseLock(); }
  return { ok: true, token: tok };
}

// 성함 입력 입장: 띄어쓰기를 빼고 같은 성함인 분만 돌려줌(동명이인이면 여러 명). chk = 명단 '비고' 불참
function find_(body) {
  if (appPassword_() && !devFind_(String(body.dev || ''))) return { ok: false, denied: true };
  const q = String(body.name || '').replace(/\s/g, '');
  if (!q) return { ok: true, list: [] };
  const list = readData_().roster.filter(function (p) { return p.name.replace(/\s/g, '') === q; })
    .map(function (p) { const r = { subject: p.subject, dept: p.dept, rank: p.rank, name: p.name }; if (p.chk) r.chk = true; return r; });
  return { ok: true, list: list };
}
// 본인 확인: 보낸 한 분이 명단 '비고'가 '불참'인 분인지만 알려 줌(명단 전체 표시는 보내지 않음)
function chk_(body) {
  if (appPassword_() && !devFind_(String(body.dev || ''))) return { ok: false, denied: true };
  const nm = String(body.name || '').trim(), dp = String(body.dept || '').trim(), rk = String(body.rank || '').trim();
  const hit = readData_().roster.some(function (p) { return p.chk && p.name === nm && p.dept === dp && p.rank === rk; });
  return { ok: true, chk: hit };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- 명단·교실 ---------------- */
// 명단 전체 + '비고'(편성제외·불참) 표시는 관리자에게만:
//  ① 구글 로그인한 관리자(앱이 보낸 Firebase 로그인 정보로 Firebase 에 admins/{uid} 를 직접 물어봄) 또는
//  ② 비밀번호로 받은 임시키. 참가자(자동 임시키)는 명단을 받지 않고 성함을 한 분씩 확인합니다(action=find)
const FIREBASE_DB_URL = 'https://daetoron2026-default-rtdb.asia-southeast1.firebasedatabase.app';
function dataResp_(dev, idt) {
  const row = devFind_(dev);
  const admin = idt ? isFbAdmin_(idt) : false;
  if (appPassword_() && !row && !admin) return { ok: false, denied: true, error: '접근 권한이 없습니다.' };
  const d = readData_();
  const full = !appPassword_() || admin || (row && devKind_(row) !== '자동');
  const roster = !full ? [] : d.roster.map(function (p) { const q = { subject: p.subject, dept: p.dept, rank: p.rank, name: p.name }; if (p.out) q.out = true; if (p.chk) q.chk = true; return q; });
  return { ok: true, roster: roster, rooms: d.rooms, full: !!full };
}
// Firebase 로그인 정보(ID 토큰)가 진짜이고 그 계정이 admins 에 등록돼 있으면 true.
// 토큰 확인은 Firebase 가 합니다(가짜 토큰이면 Firebase 가 거절). 결과는 10분 캐시
function isFbAdmin_(idt) {
  try {
    const part = String(idt).split('.')[1]; if (!part) return false;
    const pay = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(part + '==='.slice((part.length + 3) % 4))).getDataAsString());
    const uid = String(pay.user_id || pay.sub || ''); if (!/^[A-Za-z0-9_-]{6,128}$/.test(uid)) return false;
    const cache = CacheService.getScriptCache();
    const key = 'adm_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idt)).slice(0, 40);
    const hit = cache.get(key); if (hit) return hit === '1';
    const res = UrlFetchApp.fetch(FIREBASE_DB_URL + '/admins/' + encodeURIComponent(uid) + '.json?auth=' + encodeURIComponent(idt), { muteHttpExceptions: true });
    const ok = res.getResponseCode() === 200 && String(res.getContentText()).trim() === 'true';
    cache.put(key, ok ? '1' : '0', 600);
    return ok;
  } catch (err) { return false; }
}

function readData_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('data');
  if (hit) return JSON.parse(hit);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(ROSTER_SHEET);
  if (!sh) throw new Error("'" + ROSTER_SHEET + "' 탭이 없습니다. setup 함수를 먼저 실행하세요.");
  const v = sh.getDataRange().getDisplayValues();
  const head = (v.shift() || []).map(function (s) { return String(s).trim(); });
  const idx = function (name) { return head.indexOf(name); };
  const iS = idx('교과'), iD = idx('부서'), iR = idx('직급'), iN = idx('성명'), iT = idx('비고');
  if (iN < 0) throw new Error("'명단' 탭 첫 줄에 '성명' 열이 필요합니다.");
  const roster = v.map(function (r) {
    const p = {
      subject: iS >= 0 ? String(r[iS]).trim() : '',
      dept: iD >= 0 ? String(r[iD]).trim() : '',
      rank: iR >= 0 ? String(r[iR]).trim() : '',
      name: String(r[iN]).trim()
    };
    const note = iT >= 0 ? String(r[iT]).replace(/\s/g, '') : '';
    if (/제외/.test(note)) p.out = true;      // 모둠 편성 제외
    else if (/불참/.test(note)) p.chk = true; // 접속 때 본인 확인
    return p;
  }).filter(function (p) { return p.name; });

  const rooms = [];
  const rs = ss.getSheetByName(ROOM_SHEET);
  if (rs) {
    const rv = rs.getDataRange().getDisplayValues(); rv.shift();
    rv.forEach(function (r) {
      const g = parseInt(String(r[0]).replace(/[^0-9]/g, ''), 10);
      const room = String(r[1] || '').trim();
      if (g && room) rooms.push({ group: g, room: room });
    });
  }
  const data = { roster: roster, rooms: rooms };
  cache.put('data', JSON.stringify(data), 60); // 60초 캐시(동시 접속 대비)
  return data;
}

/* ---------------- Gemini AI ---------------- */
function ai_(body) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('GEMINI_API_KEY');
  if (!key) return { ok: false, error: 'Gemini API 키가 없습니다. 스크립트 속성 GEMINI_API_KEY 를 설정하세요.' };
  const prompt = String(body.prompt || '').slice(0, 30000);
  if (!prompt) return { ok: false, error: '내용이 없습니다.' };

  const tried = {};
  let order = [];
  const fixed = props.getProperty('GEMINI_MODEL');
  const lastOk = props.getProperty('GEMINI_MODEL_OK');
  if (fixed) order.push(fixed);
  if (lastOk) order.push(lastOk);
  order = order.concat(MODEL_CANDIDATES);

  let lastErr = '';
  for (let i = 0; i < order.length; i++) {
    const m = order[i]; if (tried[m]) continue; tried[m] = true;
    const r = callGemini_(key, m, prompt, body.json);
    if (r.ok) { if (m !== lastOk) props.setProperty('GEMINI_MODEL_OK', m); return r; }
    lastErr = r.error;
    if (r.fatal) return r;
  }
  // 후보가 모두 실패하면 사용 가능한 모델 목록에서 자동 탐색
  try {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
    const list = JSON.parse(res.getContentText()).models || [];
    const found = list.filter(function (x) {
      return (x.supportedGenerationMethods || []).indexOf('generateContent') >= 0 && /flash/i.test(x.name) && !/(image|tts|live|audio|embed|vision|thinking-exp)/i.test(x.name);
    }).map(function (x) { return x.name.replace('models/', ''); });
    for (let j = 0; j < found.length && j < 6; j++) {
      if (tried[found[j]]) continue; tried[found[j]] = true;
      const r2 = callGemini_(key, found[j], prompt, body.json);
      if (r2.ok) { props.setProperty('GEMINI_MODEL_OK', found[j]); return r2; }
      lastErr = r2.error;
    }
  } catch (e) { lastErr += ' / 모델 탐색 실패: ' + e; }
  return { ok: false, error: 'AI 호출 실패 (' + lastErr + ')' };
}

function callGemini_(key, model, prompt, wantJson) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
  const payload = {
    contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0.6, maxOutputTokens: 4096 }
  };
  if (wantJson) payload.generationConfig.responseMimeType = 'application/json';
  for (let attempt = 0; attempt < 2; attempt++) {
    const res = UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key },
      payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    const code = res.getResponseCode(), txt = res.getContentText();
    if (code === 200) {
      const j = JSON.parse(txt);
      const parts = (j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts) || [];
      const text = parts.map(function (p) { return p.text || ''; }).join('').trim();
      if (text) return { ok: true, text: text, model: model };
      return { ok: false, error: model + ': 빈 응답' };
    }
    if (code === 429 && attempt === 0) { Utilities.sleep(2500); continue; } // 잠시 후 한 번 더
    const fatal = (code === 400 || code === 403) && /API key|API_KEY|permission/i.test(txt);
    return { ok: false, fatal: fatal, error: model + ' ' + code + (code === 429 ? ' (요청이 많아 잠시 제한됨, 잠시 후 다시 시도)' : '') + (fatal ? ' API 키를 확인하세요.' : '') };
  }
  return { ok: false, error: model + ': 요청 한도 초과' };
}

/* ---------------- 결과 저장 ---------------- */
function saveResults_(body) {
  const rows = body.rows || [];
  if (!rows.length) return { ok: false, error: '저장할 내용이 없습니다.' };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // 탭 이름: 결과_월일_시분초_밀리초 (같은 1분 안에 여러 번 저장해도 겹치지 않게). 그래도 겹치면 뒤에 번호를 붙임
  const base = '결과_' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'MMdd_HHmmss_SSS');
  let name = base, i = 2;
  while (ss.getSheetByName(name)) name = base + '_' + (i++);
  const sh = ss.insertSheet(name);
  const w = Math.max.apply(null, rows.map(function (r) { return r.length; }));
  const data = rows.map(function (r) { const a = r.slice(); while (a.length < w) a.push(''); return a.map(function (x) { return x == null ? '' : String(x); }); });
  sh.getRange(1, 1, data.length, w).setValues(data);
  sh.getRange(1, 1, 1, w).setFontWeight('bold').setBackground('#eef2fd');
  sh.setFrozenRows(1);
  let printName = '';
  if (body.print) printName = buildPrintSheet_(ss, body.print);
  return { ok: true, sheet: name, printSheet: printName };
}

/* ---------------- 인쇄용 탭: 작년 '모둠 토의내용' 양식, 모둠마다 A4 한 쪽 ----------------
 * 열고 Ctrl+P 만 누르면 됩니다(용지 A4 · 세로 · 배율 기본(100%) · 여백 기본).
 * 표: [영역 | N조 토의내용] 머리글(연보라) + 항목별 한 줄. 모둠마다 정확히 한 쪽이 되도록 아래 빈 줄로 높이를 채웁니다.
 * 인쇄 미리보기에서 쪽이 어긋나면 PAGE_PX 만 조금 늘이거나 줄이세요.
 */
const PAGE_PX = 975;       // A4 세로, 기본 여백에서 한 쪽에 들어가는 높이(px)
const PRINT_COL_A = 100;   // '영역' 칸 너비
const PRINT_COL_B = 560;   // '토의내용' 칸 너비
function buildPrintSheet_(ss, P) {
  const NAME = '인쇄용';
  let sh = ss.getSheetByName(NAME);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(NAME, 0);
  if (sh.getMaxColumns() > 2) sh.deleteColumns(3, sh.getMaxColumns() - 2);
  sh.setColumnWidth(1, PRINT_COL_A); sh.setColumnWidth(2, PRINT_COL_B);
  sh.setHiddenGridlines(true);
  const LAV = '#e6dcef', BLACK = '#000000', SOLID = SpreadsheetApp.BorderStyle.SOLID;
  const TOP = 70, HEAD = 34, MIN_ROW = 112;
  const plan = []; // {type, a, b, h}
  (P.groups || []).forEach(function (g) {
    const start = plan.length; let used = 0;
    plan.push({ type: 'top', a: '', b: '', h: TOP }); used += TOP;
    plan.push({ type: 'head', a: '영역', b: g.g + '조   토의내용', h: HEAD }); used += HEAD;
    (g.items || []).forEach(function (it) {
      const h = Math.max(MIN_ROW, estHeight_(it.text));
      plan.push({ type: 'row', a: it.label, b: it.text, h: h }); used += h;
    });
    const rest = (PAGE_PX - (used % PAGE_PX)) % PAGE_PX;
    if (rest > 0) plan.push({ type: 'fill', a: '', b: '', h: rest });
  });
  if (!plan.length) plan.push({ type: 'top', a: '저장할 모둠 결과물이 없습니다.', b: '', h: 40 });
  const n = plan.length;
  if (sh.getMaxRows() < n) sh.insertRowsAfter(sh.getMaxRows(), n - sh.getMaxRows());
  const all = sh.getRange(1, 1, n, 2);
  all.setValues(plan.map(function (x) { return [x.a, x.b]; }))
    .setFontFamily('Nanum Gothic').setFontColor(BLACK).setWrap(true).setVerticalAlignment('middle');
  plan.forEach(function (x, i) {
    const r = i + 1;
    sh.setRowHeightsForced(r, 1, Math.round(x.h));
    if (x.type === 'head') {
      sh.getRange(r, 1, 1, 2).setBackground(LAV).setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center')
        .setBorder(true, true, true, true, true, null, BLACK, SOLID);
    } else if (x.type === 'row') {
      sh.getRange(r, 1).setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center');
      sh.getRange(r, 2).setFontSize(9).setHorizontalAlignment('left');
      sh.getRange(r, 1, 1, 2).setBorder(true, true, true, true, true, null, BLACK, SOLID);
    }
  });
  if (sh.getMaxRows() > n) sh.deleteRows(n + 1, sh.getMaxRows() - n);
  SpreadsheetApp.flush();
  sh.activate();
  return NAME;
}
// 내용 칸(9pt, 너비 PRINT_COL_B) 안에서 글이 차지할 높이 어림값(px)
function estHeight_(text) {
  const perLine = Math.floor((PRINT_COL_B - 12) / 12.5); // 한글 기준 한 줄 글자 수
  let lines = 0;
  String(text || '').split('\n').forEach(function (line) {
    let w = 0; for (let i = 0; i < line.length; i++) w += line.charCodeAt(i) > 0x2000 ? 1 : 0.55;
    lines += Math.max(1, Math.ceil(w / perLine));
  });
  return lines * 17 + 24;
}

/* ---------------- 처음 한 번 실행: 탭 만들기 ---------------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ROSTER_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ROSTER_SHEET);
    sh.getRange(1, 1, 4, 3).setValues([
      ['부서', '직급', '성명'],
      ['교무기획부', '부장님', '홍길동'],
      ['교육연구부', '선생님', '김예시'],
      ['행정실', '주무관', '이샘플']
    ]);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#eef2fd');
    sh.setFrozenRows(1);
  }
  let rs = ss.getSheetByName(ROOM_SHEET);
  if (!rs) {
    rs = ss.insertSheet(ROOM_SHEET);
    const rows = [['모둠', '교실']];
    for (let i = 1; i <= 12; i++) rows.push([i, '']);
    rs.getRange(1, 1, rows.length, 2).setValues(rows);
    rs.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#eef2fd');
    rs.setFrozenRows(1);
  }
  SpreadsheetApp.getUi && Logger.log('준비 완료: 명단 / 이동교실 탭을 채워 주세요.');
}

/* ---------------- 점검용: 편집기에서 실행해 보기 ---------------- */
function testGemini() {
  const r = ai_({ prompt: '대토론회 테스트입니다. "연결 성공"이라고만 답하세요.' });
  Logger.log(JSON.stringify(r));
}
