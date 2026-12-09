/**
 * 2026학년도 교직원 대토론회 - Google Apps Script
 * 역할
 *  1) 명단·이동교실 시트를 웹앱에 JSON으로 제공 (doGet)
 *  2) Gemini 무료 API로 모둠 의견 AI 정리 (doPost, action=ai)  ※ API 키는 이 스크립트 안에만 보관되어 화면에 노출되지 않습니다.
 *  3) 결과를 새 시트 탭에 저장 (doPost, action=saveResults)
 *
 * 처음 한 번: 상단 함수 선택에서 setup 을 골라 [실행] → 권한 허용 → '명단', '이동교실' 탭이 만들어집니다.
 * Gemini 키: [프로젝트 설정(톱니바퀴)] > [스크립트 속성] > 속성 GEMINI_API_KEY / 값 = 발급받은 키
 */

const ROSTER_SHEET = '명단';      // 열: 교과 | 부서 | 직급 | 성명
const ROOM_SHEET = '이동교실';     // 열: 모둠 | 교실
// 무료로 쓸 수 있는 Gemini 모델 후보(위에서부터 시도). 모델 이름이 바뀌어도 아래 자동 탐색이 대신 찾습니다.
// 특정 모델을 쓰고 싶으면 스크립트 속성 GEMINI_MODEL 에 모델 이름을 넣으세요.
const MODEL_CANDIDATES = ['gemini-3.5-flash-lite', 'gemini-3.6-flash', 'gemini-3.1-flash-lite', 'gemini-2.5-flash-lite', 'gemini-2.5-flash'];

/* ---------------- 웹 요청 ---------------- */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'data';
  try {
    if (action === 'data') return json_(Object.assign({ ok: true }, readData_()));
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
    if (body.action === 'ai') return json_(ai_(body));
    if (body.action === 'saveResults') return json_(saveResults_(body));
    return json_({ ok: false, error: '알 수 없는 요청' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- 명단·교실 ---------------- */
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
  const iS = idx('교과'), iD = idx('부서'), iR = idx('직급'), iN = idx('성명');
  if (iN < 0) throw new Error("'명단' 탭 첫 줄에 '성명' 열이 필요합니다.");
  const roster = v.map(function (r) {
    return {
      subject: iS >= 0 ? String(r[iS]).trim() : '',
      dept: iD >= 0 ? String(r[iD]).trim() : '',
      rank: iR >= 0 ? String(r[iR]).trim() : '',
      name: String(r[iN]).trim()
    };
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
  const name = '결과_' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'MMdd_HHmm');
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

/* ---------------- 인쇄용 탭: 열고 Ctrl+P 만 누르면 A4 세로로 인쇄 ----------------
 * A열(항목) + B열(내용) 두 칸, 폭 합계를 A4 세로 인쇄 폭(기본 여백, 100%)에 맞춤.
 * 모둠마다 제목 띠 → 모둠원 → 항목별 결과물. 시트 눈금선은 숨기고 테두리만 인쇄됩니다.
 */
function buildPrintSheet_(ss, P) {
  const NAME = '인쇄용';
  let sh = ss.getSheetByName(NAME);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(NAME, 0);
  const GREEN = '#2f4f3e', CREAM = '#f6f1e3', LINE = '#8a8170';
  if (sh.getMaxColumns() > 2) sh.deleteColumns(3, sh.getMaxColumns() - 2);
  sh.setColumnWidth(1, 110); sh.setColumnWidth(2, 530);
  sh.setHiddenGridlines(true);
  const rows = [], fmt = []; // fmt: {r, type}
  const add = (a, b, type) => { rows.push([a == null ? '' : String(a), b == null ? '' : String(b)]); fmt.push(type); };
  const d = String(P.date || '').split('-');
  add(P.title || '결과', '', 'title');
  add('주제: ' + (P.theme || '') + (d.length === 3 ? '   ·   ' + d[0] + '. ' + +d[1] + '. ' + +d[2] + '.' : ''), '', 'sub');
  add('참석 ' + (P.people || 0) + '명 · ' + (P.groupCount || 0) + '개 모둠 · 투표 ' + (P.voters || 0) + '명 · 저장 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy. M. d. HH:mm'), '', 'sub');
  add('', '', 'gap');
  if ((P.tally || []).length && P.voters) {
    add('■ 투표 결과', '', 'sec');
    P.tally.forEach(function (x) { add(x.rank + '위', x.g + '모둠 (' + x.room + ')   ' + x.score + '점  ·  1등 ' + x.n1 + ' / 2등 ' + x.n2 + ' / 3등 ' + x.n3, 'kv'); });
    add('', '', 'gap');
  }
  (P.groups || []).forEach(function (g) {
    add(g.g + '모둠  ·  ' + g.room + (g.rank ? '  ·  ' + g.rank + '위 (' + g.score + '점)' : '') + (g.submitted ? '' : '  ·  미제출(작성본)'), '', 'group');
    add('모둠원', (g.members || []).join(', '), 'kv');
    (g.items || []).forEach(function (it) { chunks_(it.text, 600).forEach(function (c, i) { add(i ? '' : it.label, c, i ? 'kvc' : 'kv'); }); });
    add('', '', 'gap');
  });
  const n = rows.length;
  if (sh.getMaxRows() < n) sh.insertRowsAfter(sh.getMaxRows(), n - sh.getMaxRows());
  const rg = sh.getRange(1, 1, n, 2);
  rg.setValues(rows).setFontFamily('Nanum Gothic').setFontSize(10).setVerticalAlignment('top').setWrap(true);
  fmt.forEach(function (t, i) {
    const r = i + 1, row = sh.getRange(r, 1, 1, 2);
    if (t === 'title') { row.merge().setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle'); sh.setRowHeight(r, 40); }
    else if (t === 'sub') { row.merge().setFontSize(10).setFontColor('#555555').setHorizontalAlignment('center'); }
    else if (t === 'gap') { sh.setRowHeight(r, 14); }
    else if (t === 'sec') { row.merge().setFontSize(12).setFontWeight('bold').setFontColor(GREEN); }
    else if (t === 'group') { row.merge().setFontSize(12).setFontWeight('bold').setFontColor('#ffffff').setBackground(GREEN).setVerticalAlignment('middle'); sh.setRowHeight(r, 28); }
    else if (t === 'kvc') {
      sh.getRange(r, 1).setBackground(CREAM);
      row.setBorder(false, true, true, true, true, null, LINE, SpreadsheetApp.BorderStyle.SOLID);
    }
    else if (t === 'kv') {
      sh.getRange(r, 1).setFontWeight('bold').setBackground(CREAM).setHorizontalAlignment('center');
      row.setBorder(true, true, true, true, true, true, LINE, SpreadsheetApp.BorderStyle.SOLID);
    }
  });
  if (sh.getMaxRows() > n) sh.deleteRows(n + 1, sh.getMaxRows() - n);
  SpreadsheetApp.flush();
  sh.activate();
  return NAME;
}
// 긴 글은 한 행이 A4 한 쪽을 넘지 않도록 줄바꿈 기준으로 나눔
function chunks_(text, max) {
  const out = []; let cur = '';
  String(text || '').split('\n').forEach(function (line) {
    while (line.length > max) { if (cur) { out.push(cur); cur = ''; } out.push(line.slice(0, max)); line = line.slice(max); }
    if (cur && (cur.length + line.length + 1) > max) { out.push(cur); cur = line; } else cur = cur ? cur + '\n' + line : line;
  });
  if (cur) out.push(cur);
  return out.length ? out : [''];
}

/* ---------------- 처음 한 번 실행: 탭 만들기 ---------------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ROSTER_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ROSTER_SHEET);
    sh.getRange(1, 1, 4, 4).setValues([
      ['교과', '부서', '직급', '성명'],
      ['국어', '교무기획부', '부장교사', '홍길동'],
      ['음악', '교육연구부', '교사', '김예시'],
      ['', '행정실', '주무관', '이샘플']
    ]);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#eef2fd');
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
