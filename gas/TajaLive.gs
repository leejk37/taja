/**
 * TajaLive.gs — 새 타자 연습 화면(taja.html)과 실시간 현황판(live.html)이 쓰는 함수
 * 기존 Code.gs의 함수(getStudentData, getDashboardStats, getMainRankingData)를 그대로 활용합니다.
 */

/** 통과 기준: 정확도 90% 이상 + 한글 150타 / 영어 100타 이상 */
var PASS_ACC = 90, PASS_WPM_KO = 150, PASS_WPM_EN = 100;
function isPass_(module, wpm, acc) {
  var goal = /영어/.test(module) ? PASS_WPM_EN : PASS_WPM_KO;
  return wpm >= goal && acc >= PASS_ACC;
}

/** 홈 화면에 필요한 자료를 한 번에 보냅니다 (학생 명단 + 명예의 전당 + TOP5) */
function getHomeData() {
  var cache = CacheService.getScriptCache();
  var data;
  var hit = cache.get('taja_home');
  if (hit) {
    data = JSON.parse(hit);
  } else {
    var fame = buildFameLists_();
    var extra = buildPassBoards_(fame);
    var rankings = JSON.parse(getMainRankingData().getContent());
    rankings.passRanking = extra.passRanking;
    data = {
      students: getStudentData(),
      fame: fame,
      fameBoards: extra.boards,
      rankings: rankings
    };
    try { cache.put('taja_home', JSON.stringify(data), 60); } catch (e) {}   // 1분 동안 재사용 (학생 21명이 동시에 열어도 빠르게)
  }
  data.url = ScriptApp.getService().getUrl();
  return data;
}

/** 명예의 전당: 1급에 오른 학생은 2·3급 명단에서 빼고 보냅니다 */
function buildFameLists_() {
  var lists = getDashboardStats().studentLists;
  var seen = {};
  var out = {};
  ['1급', '2급', '3급'].forEach(function (lv) {
    out[lv] = (lists[lv] || []).filter(function (n) {
      if (seen[n]) return false;
      seen[n] = true;
      return true;
    }).sort();
  });
  return out;
}

/**
 * 명예의 전당 여러 판(홈 화면에서 돌아가며 보여 줌) + 이번 달 통과한 단계 수 TOP 5
 * 기본자리만 반복하지 않고 여러 단계에 도전하도록, 순위는 '통과한 서로 다른 단계 수'로 매깁니다.
 */
function buildPassBoards_(fame) {
  var data = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getValues();
  var tz = 'Asia/Seoul';
  var month = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  var passed = {}, monthPassed = {};   // 이름 → {단계: true}
  for (var i = 1; i < data.length; i++) {
    var r = data[i], name = r[3], mod = String(r[4] || '');
    if (!name || !mod) continue;
    if (!isPass_(mod, parseInt(r[6], 10) || 0, parseInt(r[7], 10) || 0)) continue;
    (passed[name] = passed[name] || {})[mod] = true;
    if (r[0] && Utilities.formatDate(new Date(r[0]), tz, 'yyyy-MM') === month) (monthPassed[name] = monthPassed[name] || {})[mod] = true;
  }
  var names = Object.keys(passed).sort();
  var who = function (mod) { return names.filter(function (n) { return passed[n][mod]; }); };
  var countIn = function (n, keys) { return keys.filter(function (k) { return passed[n][k]; }).length; };
  var BASIC = ['1단계_기본자리','2단계_왼손윗자리','3단계_왼손쌍자음','4단계_왼손아랫자리','5단계_가운데자리','6단계_오른손윗자리','7단계_오른손아랫자리','8단계_숫자자리'];
  var HANJA = ['한자부수 1-2획(29자)','한자부수 3획(31자)','한자부수 4획(34자)','한자부수 5획(23자)','한자부수 6획(29자)','한자부수 7-8획(29자)','한자부수 9-17획(39자)'];
  var row = function (label, mod) { return { label: label, names: who(mod) }; };
  // 영어 교과서 단원 단계(예: 4학년_영어03단원낱말) 가운데 통과한 개수
  // 5학년 받아쓰기 급(예: 5학년_받아쓰기문장03급) 가운데 통과한 개수
  var countDict5 = function (n) { return Object.keys(passed[n]).filter(function (k) { return /^5학년_받아쓰기문장/.test(k); }).length; };
  var countEnTextbook = function (n) { return Object.keys(passed[n]).filter(function (k) { return /_영어\d\d단원/.test(k); }).length; };
  var boards = [
    { title: '🏆 기초 8단계 급수', rows: [{ label: '🥇 1급', names: fame['1급'] || [] }, { label: '🥈 2급', names: fame['2급'] || [] }, { label: '🥉 3급', names: fame['3급'] || [] }] },
    { title: '🐲 기초 8단계 정복', rows: [
      { label: '8단계 모두', names: names.filter(function (n) { return countIn(n, BASIC) === 8; }) },
      { label: '5~7단계', names: names.filter(function (n) { var c = countIn(n, BASIC); return c >= 5 && c < 8; }) }] },
    { title: '📚 교과 개념어', rows: [row('✏️ 국어', '4학년_국어낱말'), row('📐 수학', '4학년_수학낱말'), row('🗺️ 사회', '4학년_사회낱말'), row('🔬 과학', '4학년_과학낱말')] },
    { title: '🧠 개념어 문장', rows: [row('✏️ 국어', '4학년_국어문장'), row('📐 수학', '4학년_수학문장'), row('🗺️ 사회', '4학년_사회문장'), row('🔬 과학', '4학년_과학문장')] },
    { title: '🔤 영어 교과서', rows: [row('🔀 4학년 전체 낱말', '4학년_영어전체낱말'), row('🔀 4학년 전체 문장', '4학년_영어전체문장'),
      { label: '📘 단원 10개+', names: names.filter(function (n) { return countEnTextbook(n) >= 10; }) },
      { label: '📘 단원 1~9개', names: names.filter(function (n) { var c = countEnTextbook(n); return c >= 1 && c < 10; }) }] },
    { title: '📝 5학년 받아쓰기', rows: [
      { label: '12급 모두', names: names.filter(function (n) { return countDict5(n) === 12; }) },
      { label: '6~11급', names: names.filter(function (n) { var c = countDict5(n); return c >= 6 && c < 12; }) },
      { label: '1~5급', names: names.filter(function (n) { var c = countDict5(n); return c >= 1 && c < 6; }) }] },
    { title: '📜 한자부수', rows: [
      { label: '7개 모두', names: names.filter(function (n) { return countIn(n, HANJA) === 7; }) },
      { label: '1개 이상', names: names.filter(function (n) { var c = countIn(n, HANJA); return c >= 1 && c < 7; }) }] }
  ];
  var passRanking = Object.keys(monthPassed).map(function (n) { return { name: n, count: Object.keys(monthPassed[n]).length }; })
    .sort(function (a, b) { return b.count - a.count || (a.name < b.name ? -1 : 1); }).slice(0, 5);
  return { boards: boards, passRanking: passRanking };
}

/**
 * 연습 기록 저장 (시트1 맨 아래 줄에 추가)
 * 열 순서: 날짜 | 학년 | 반 | 이름 | 단계 | 연습시간 | 타수 | 정확도 | 통과(새로 추가한 I열, O/X)
 * A~H열은 기존과 같아서 성취도요약·연습시간 등 기존 집계 함수는 그대로 작동합니다.
 */
function saveRecord(rec) {
  if (!rec || !rec.name || !rec.module) throw new Error('저장할 내용이 비어 있습니다.');
  var wpm = Math.max(0, parseInt(rec.wpm, 10) || 0);
  var acc = Math.min(100, Math.max(0, parseInt(rec.acc, 10) || 0));

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);   // 여러 학생이 동시에 저장해도 줄이 겹치지 않게
  try {
    sheet.appendRow([new Date(), rec.grade, rec.cls, rec.name, rec.module, rec.playTime, wpm, acc, isPass_(rec.module, wpm, acc) ? 'O' : 'X']);
  } finally {
    lock.releaseLock();
  }

  // 이 학생의 이 단계 누적 기록 + 오늘 연습 시간 계산
  var data = sheet.getDataRange().getValues();
  var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  var count = 0, sum = 0, best = 0, passCount = 0, todaySeconds = 0;
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (r[1] != rec.grade || r[2] != rec.cls || r[3] != rec.name) continue;
    if (r[4] === rec.module) {
      var w = parseInt(r[6], 10) || 0;
      count++; sum += w; if (w > best) best = w;
      if (isPass_(rec.module, w, parseInt(r[7], 10) || 0)) passCount++;
    }
    if (r[0] && Utilities.formatDate(new Date(r[0]), 'Asia/Seoul', 'yyyy-MM-dd') === today) {
      todaySeconds += Math.round(parseTimeToMinutes(String(r[5])) * 60);
    }
  }
  return { count: count, avg: count ? Math.round(sum / count) : 0, best: best, passCount: passCount, todaySeconds: todaySeconds };
}

/** 이 학생이 한 번이라도 통과한 단계 목록 {단계이름: true} — 홈 화면 단계 카드에 ✅ 표시용 */
function getMyPasses(grade, cls, name) {
  var data = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getValues();
  var out = {};
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (r[1] != grade || r[2] != cls || r[3] != name || out[r[4]]) continue;
    if (isPass_(String(r[4]), parseInt(r[6], 10) || 0, parseInt(r[7], 10) || 0)) out[r[4]] = true;
  }
  return out;
}

/**
 * 실시간 현황판의 '과제 단계' 확인용: 한 반 학생들의 특정 단계 기록을 시트1에서 모아 보냅니다.
 * period: 'today'(오늘) | 'week'(최근 7일) | 'all'(전체)
 * 돌려주는 값: { 이름: { count: 도전 횟수, passCount: 통과 횟수, bestWpm: 최고 타수, bestAcc: 그때 정확도 } }
 */
function getStageStatus(grade, cls, module, period) {
  var data = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getValues();
  var tz = 'Asia/Seoul';
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var weekAgo = new Date(new Date().getTime() - 7 * 24 * 3600 * 1000);
  var out = {};
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (r[1] != grade || r[2] != cls || r[4] !== module || !r[3] || !r[0]) continue;
    var d = new Date(r[0]);
    if (period === 'today' && Utilities.formatDate(d, tz, 'yyyy-MM-dd') !== today) continue;
    if (period === 'week' && d < weekAgo) continue;
    var wpm = parseInt(r[6], 10) || 0, acc = parseInt(r[7], 10) || 0;
    var o = out[r[3]] || (out[r[3]] = { count: 0, passCount: 0, bestWpm: 0, bestAcc: 0, bestScore: -1 });
    o.count++;
    if (isPass_(module, wpm, acc)) o.passCount++;
    var score = wpm * acc;
    if (score > o.bestScore) { o.bestScore = score; o.bestWpm = wpm; o.bestAcc = acc; }
  }
  return out;
}

/**
 * 실시간 현황판용: 고른 날짜 범위(from~to, 'yyyy-MM-dd', 비우면 처음부터/끝까지)의 시트1 기록을 한 번에 모읍니다.
 *  - stage: 과제 단계(module)의 학생별 기록 (getStageStatus와 같은 모양, module이 비면 {})
 *  - time : 학생별 연습량 { 이름: { seconds: 연습 시간(초), plays: 판 수, days: 연습한 날 수 } } — 모든 단계 합계
 * 날짜를 골라 지난 날의 연습량도 다시 찾아볼 수 있습니다.
 */
function getLiveBoardData(grade, cls, module, from, to) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var last = sheet.getLastRow();
  var data = last > 1 ? sheet.getRange(2, 1, last - 1, 9).getValues() : [];   // A~I열만 읽음
  // 날짜 비교는 문자열 변환 없이 숫자(ms)로 — 2만 줄이 넘어도 빠르게
  var KST = 9 * 3600000, DAY = 86400000;
  var fromMs = from ? new Date(String(from) + 'T00:00:00+09:00').getTime() : -Infinity;
  var toMs = to ? new Date(String(to) + 'T00:00:00+09:00').getTime() + DAY : Infinity;
  var stage = {}, time = {}, dayseen = {};
  for (var i = 0; i < data.length; i++) {
    var r = data[i];
    if (r[1] != grade || r[2] != cls || !r[3] || !r[0]) continue;
    var ms = (r[0] instanceof Date ? r[0] : new Date(r[0])).getTime();
    if (!(ms >= fromMs && ms < toMs)) continue;
    var name = r[3];
    var t = time[name] || (time[name] = { seconds: 0, plays: 0, days: 0 });
    t.seconds += Math.round(parseTimeToMinutes(String(r[5])) * 60);
    t.plays++;
    var dk = name + '|' + Math.floor((ms + KST) / DAY);
    if (!dayseen[dk]) { dayseen[dk] = true; t.days++; }
    if (!module || r[4] !== module) continue;
    var wpm = parseInt(r[6], 10) || 0, acc = parseInt(r[7], 10) || 0;
    var o = stage[name] || (stage[name] = { count: 0, passCount: 0, bestWpm: 0, bestAcc: 0, bestScore: -1 });
    o.count++;
    if (isPass_(module, wpm, acc)) o.passCount++;
    var score = wpm * acc;
    if (score > o.bestScore) { o.bestScore = score; o.bestWpm = wpm; o.bestAcc = acc; }
  }
  return { stage: stage, time: time };
}
