/**
 * 착이 잡기 순위표 — 구글 Apps Script
 * 구글 스프레드시트의 [확장 프로그램] → [Apps Script]에 이 코드를 통째로 붙여넣고
 * [배포] → [새 배포] → 유형 "웹 앱", 액세스 권한 "모든 사용자"로 배포하세요.
 *
 * 시트에는 별명 / 점수 / 기록 시각만 저장됩니다. (실명·연락처 등은 받지 않아요)
 * 이상한 별명이나 점수는 시트에서 그 행을 지우면 순위표에서도 바로 사라져요.
 */

const SHEET_NAME = '순위표';
const MAX_NAME = 10;     // 별명 최대 글자 수
const MAX_SCORE = 200;   // 이보다 큰 점수는 조작으로 보고 받지 않음
const TOP_N = 10;        // 순위표에 보여줄 인원

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['별명', '점수', '기록 시각']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function cleanName_(name) {
  return String(name || '')
    .replace(/[\u0000-\u001f<>"'`\\]/g, '') // 제어문자·태그 문자 제거
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, MAX_NAME);
}

// 별명별 최고 점수로 순위 계산
function ranking_() {
  const sh = getSheet_();
  const rows = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    : [];
  const best = {};
  rows.forEach(([name, score, time]) => {
    name = cleanName_(name);
    score = Number(score);
    if (!name || !isFinite(score)) return;
    const t = time instanceof Date ? time.getTime() : 0;
    const cur = best[name];
    // 같은 점수면 먼저 세운 사람이 위
    if (!cur || score > cur.score || (score === cur.score && t < cur.t)) {
      best[name] = { name, score, t };
    }
  });
  return Object.values(best)
    .sort((a, b) => b.score - a.score || a.t - b.t)
    .map((r, i) => ({ rank: i + 1, name: r.name, score: r.score }));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 순위표 보기: GET  (?name=별명 을 붙이면 그 별명의 순위도 함께)
function doGet(e) {
  const all = ranking_();
  const name = cleanName_(e && e.parameter && e.parameter.name);
  const me = name ? all.find(r => r.name === name) || null : null;
  return json_({ ok: true, top: all.slice(0, TOP_N), me, total: all.length });
}

// 점수 올리기: POST {"name": "별명", "score": 23}
function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) {
    return json_({ ok: false, error: '잘못된 요청' });
  }
  const name = cleanName_(data.name);
  const score = Math.floor(Number(data.score));
  if (!name) return json_({ ok: false, error: '별명을 입력해 주세요' });
  if (!isFinite(score) || score < 0 || score > MAX_SCORE) {
    return json_({ ok: false, error: '점수가 올바르지 않아요' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getSheet_().appendRow([name, score, new Date()]);
  } finally {
    lock.releaseLock();
  }

  const all = ranking_();
  const me = all.find(r => r.name === name) || null;
  return json_({ ok: true, top: all.slice(0, TOP_N), me, total: all.length });
}
