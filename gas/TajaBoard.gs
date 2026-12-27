/**
 * TajaBoard.gs — ⌨️ 전교 타자 현황판 (선생님 전용)
 * 화면: GitHub 저장소 맨 위의 index.html
 *
 * 신호 두 개
 *   한글: 기초 8단계를 모두 학년 기준 타수 이상 + 정확도 90% 이상으로 한 번이라도 통과하면 그린
 *         일부만 통과하면 앰버, 연습했지만 통과한 단계가 없으면 레드, 기록이 없으면 기록없음
 *   영어: 「4학년_영어전체낱말」을 학년 기준 타수 이상 + 정확도 90% 이상으로 통과하면 그린, 도전만 했으면 앰버
 *         1·2학년은 기록이 없으면 해당없음
 *
 * 볼 수 있는 사람: 이 스프레드시트의 '교사학급' 탭에 등록된 @cpe.es.kr 선생님
 *   열 순서(수학 시트의 같은 탭과 같음): 이메일 | 역할(전교·학년·담임) | 학년 | 반
 *
 * 시트에는 아무것도 쓰지 않습니다. '시트1'(기록)과 '학생명단'을 읽기만 하고, 결과를 10분 동안 재사용합니다.
 */

// ===== 기준을 바꾸려면 여기만 고칩니다 =====
var TB_KO_GOAL = { 1: 50, 2: 50, 3: 80, 4: 150, 5: 200, 6: 200 };   // 학년별 한글 기준 타수
var TB_EN_MODULE = '4학년_영어전체낱말';                                // 영어 신호에 쓰는 단계
var TB_EN_GOAL = { 3: 80, 4: 100, 5: 150, 6: 150 };                   // 학년별 영어 기준 타수
var TB_ACC = 90;                                                      // 정확도 기준(%)
var TB_EN_FROM = 3;                                                   // 영어 신호를 켜는 학년(이상)
// ==========================================
var TB_BASIC = ['1단계_기본자리', '2단계_왼손윗자리', '3단계_왼손쌍자음', '4단계_왼손아랫자리',
  '5단계_가운데자리', '6단계_오른손윗자리', '7단계_오른손아랫자리', '8단계_숫자자리'];
var TB_TEACHERS = '교사학급';
var TB_DOMAIN = '@cpe.es.kr';
var TB_FIREBASE_KEY = 'AIzaSyDzOBpJcqWcyQ-7qi4zTj_nxn7Gvrv6WOM';   // 로그인 확인용(비밀번호가 아님)
var TB_CACHE = 'TB2_';

/** Code.gs의 doPost가 부르는 창구 */
function tajaBoardApi_(req) {
  var out;
  try { out = { ok: true, result: tbGet_(req) }; }
  catch (e) {
    if (!e.userMessage) console.error(e && e.stack || e);
    out = { ok: false, error: e.userMessage || tbWhy_(e) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function tbGet_(req) {
  var scope = tbScope_(tbVerify_(req.idToken));
  var board = (req.refresh && scope.all) ? null : tbCacheGet_();
  if (!board) { board = tbBuild_(); tbCachePut_(board); }
  return {
    all: scope.all, at: board.at, unknown: scope.all ? board.unknown : 0,
    rules: { ko: TB_KO_GOAL, en: 100, enBy: TB_EN_GOAL, enModule: TB_EN_MODULE, acc: TB_ACC, basic: TB_BASIC },
    students: board.students.filter(function (s) { return scope.all || scope.grades[s.g] || scope.classes[s.g + '|' + tbClass_(s.c)]; })
  };
}

function tbErr_(msg) { var e = new Error(msg); e.userMessage = msg; return e; }
function tbGrade_(v) { var m = String(v == null ? '' : v).match(/\d+/); return m ? m[0] : ''; }
function tbClass_(v) { return String(v == null ? '' : v).trim().replace(/반$/, ''); }
function tbKey_(g, c, n) { return tbGrade_(g) + '|' + tbClass_(c) + '|' + String(n).trim(); }

/** 예상하지 못한 오류를 쉬운 말로 (원인을 찾을 수 있게 오류 문구도 함께) */
function tbWhy_(e) {
  var m = String(e && e.message || e);
  if (/script\.external_request|UrlFetchApp/.test(m)) {
    return "외부 연결 권한이 아직 허용되지 않았습니다. Apps Script 편집기에서 '현황판점검' 함수를 실행하고 허용을 눌러 주세요.";
  }
  return '서버 오류: ' + m.slice(0, 200);
}

/**
 * 편집기에서 직접 실행하는 점검용 함수 (TajaBoard.gs → 현황판점검 → 실행)
 *  - 필요한 권한이 없으면 구글이 허용 창을 띄웁니다. 시트는 읽기만 하고, 학생 이름은 남기지 않습니다.
 */
function 현황판점검() {
  var res = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + TB_FIREBASE_KEY, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: '{"idToken":"x"}' });
  var body = res.getContentText();
  console.log('1. 외부 연결 권한: 정상');
  console.log('2. 로그인 확인 서버: ' + (/INVALID_ID_TOKEN/.test(body) ? '정상' : '확인 필요 → ' + res.getResponseCode() + ' ' + body.slice(0, 200)));
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TB_TEACHERS);
  console.log("3. '" + TB_TEACHERS + "' 탭: " + (sh ? '있음, ' + Math.max(0, sh.getLastRow() - 1) + '줄' : '없음 → 탭을 만들어 주세요'));
  var b = tbBuild_();
  console.log('4. 계산: 정상, 학생 ' + b.students.length + '명, 명단에 없는 이름의 기록 ' + b.unknown + '명');
}

/** 구글 로그인 증표를 확인하고 이메일을 돌려줌 */
function tbVerify_(token) {
  token = String(token || '');
  if (token.length < 100) throw tbErr_('선생님 로그인이 필요합니다.');
  var cache = CacheService.getScriptCache();
  var key = 'TBT_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  var email = cache.get(key);
  if (!email) {
    var res = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + TB_FIREBASE_KEY, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify({ idToken: token })
    });
    if (res.getResponseCode() !== 200) throw tbErr_('로그인이 만료되었습니다. 다시 로그인해 주세요.');
    var u = (JSON.parse(res.getContentText()).users || [])[0];
    if (!u || !u.email || !u.emailVerified) throw tbErr_('확인된 구글 계정으로 로그인해 주세요.');
    email = String(u.email).trim().toLowerCase();
    cache.put(key, email, 1800);
  }
  if (email.slice(-TB_DOMAIN.length) !== TB_DOMAIN) throw tbErr_('학교 계정(' + TB_DOMAIN + ')으로 로그인해 주세요.');
  return email;
}

/** 이 선생님이 볼 수 있는 범위 */
function tbScope_(email) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TB_TEACHERS);
  if (!sh) throw tbErr_("타자 스프레드시트에 '" + TB_TEACHERS + "' 탭이 없습니다. 탭을 만들고 선생님을 등록해 주세요.");
  var scope = { all: false, grades: {}, classes: {} }, found = false;
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    if (String(r[0]).trim().toLowerCase() !== email) return;
    var role = String(r[1]).trim(), g = tbGrade_(r[2]), c = tbClass_(r[3]);
    if (role === '전교') scope.all = true;
    else if (role === '학년' && g) scope.grades[g] = true;
    else if (role === '담임' && g && c) scope.classes[g + '|' + c] = true;
    else return;
    found = true;
  });
  if (!found) throw tbErr_(email + " 계정은 '" + TB_TEACHERS + "' 탭에 등록되어 있지 않습니다.");
  return scope;
}

/** 명단 전체를 기준으로 기록을 모아 신호를 정함 */
function tbBuild_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), tz = 'Asia/Seoul';
  var roster = ss.getSheetByName('학생명단').getDataRange().getValues();
  var noCol = roster[0].map(function (h) { return String(h).trim(); }).findIndex(function (h) { return h === '번호' || h === '출석번호'; });
  var students = [], by = {};
  roster.slice(1).forEach(function (r) {
    if (!r[0] || !r[1] || !r[2]) return;
    var k = tbKey_(r[0], r[1], r[2]);
    if (by[k]) by[k].dup = true;   // 같은 반에 이름이 같은 학생: 기록을 나눌 수 없음
    var s = { g: tbGrade_(r[0]), c: String(r[1]).trim(), n: noCol < 0 ? '' : String(r[noCol]).trim(), name: String(r[2]).trim(), sec: 0, msec: 0, last: 0, m: {} };
    if (by[k]) { s.dup = true; s.same = by[k]; } else by[k] = s;
    students.push(s);
  });

  var sheet = ss.getSheets()[0], last = sheet.getLastRow();
  var data = last > 1 ? sheet.getRange(2, 1, last - 1, 8).getValues() : [];
  var monthStart = new Date(Utilities.formatDate(new Date(), tz, 'yyyy-MM') + '-01T00:00:00+09:00').getTime();
  var unknown = {};
  data.forEach(function (r) {
    if (!r[3] || !r[4]) return;
    var k = tbKey_(r[1], r[2], r[3]), s = by[k];
    if (!s) { unknown[k] = true; return; }
    var mod = String(r[4]), wpm = parseInt(r[6], 10) || 0, acc = parseInt(r[7], 10) || 0;
    var sec = Math.round(parseTimeToMinutes(String(r[5])) * 60);
    var ms = r[0] ? new Date(r[0]).getTime() : 0;
    s.sec += sec;
    if (ms >= monthStart) s.msec += sec;
    if (ms > s.last) s.last = ms;
    var goal = /영어/.test(mod) ? (TB_EN_GOAL[s.g] || 100) : (TB_KO_GOAL[s.g] || 150);
    // [도전 횟수, 통과 횟수, 가장 잘한 기록의 타수, 그때 정확도]
    var o = s.m[mod] || (s.m[mod] = [0, 0, 0, 0]);
    var ok = wpm >= goal && acc >= TB_ACC;
    // 통과한 기록이 있으면 통과 기록 가운데서, 없으면 전체에서 가장 좋은 기록
    var better = wpm * acc > o[2] * o[3];
    if (ok ? (o[1] === 0 || better) : (o[1] === 0 && better)) { o[2] = wpm; o[3] = acc; }
    o[0]++; if (ok) o[1]++;
  });

  students.forEach(function (s) {
    if (s.same) { s.sec = s.same.sec; s.msec = s.same.msec; s.last = s.same.last; s.m = s.same.m; }
  });
  students.forEach(function (s) {
    delete s.same;
    var tried = TB_BASIC.filter(function (m) { return s.m[m]; }).length;
    s.p = TB_BASIC.filter(function (m) { return s.m[m] && s.m[m][1]; }).length;
    s.ko = !tried ? '기록없음' : s.p === TB_BASIC.length ? '그린' : s.p ? '앰버' : '레드';
    var e = s.m[TB_EN_MODULE];
    s.en = e ? (e[1] ? '그린' : '앰버') : Number(s.g) >= TB_EN_FROM ? '기록없음' : '해당없음';
    s.last = s.last ? Utilities.formatDate(new Date(s.last), tz, 'yyyy-MM-dd') : '';
  });
  students.sort(function (a, b) {
    return a.g - b.g || a.c.localeCompare(b.c, 'ko') || (Number(a.n) || 999) - (Number(b.n) || 999) || a.name.localeCompare(b.name, 'ko');
  });
  return { at: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm'), unknown: Object.keys(unknown).length, students: students };
}

// 캐시는 한 칸에 100KB까지라 나누어 담음
function tbCachePut_(board) {
  try {
    var t = JSON.stringify(board), n = Math.ceil(t.length / 30000), o = {};
    for (var i = 0; i < n; i++) o[TB_CACHE + i] = t.slice(i * 30000, (i + 1) * 30000);
    o[TB_CACHE + 'n'] = n + '|' + t.length;
    CacheService.getScriptCache().putAll(o, 600);
  } catch (e) { /* 못 담아도 화면은 나옴 */ }
}
function tbCacheGet_() {
  var cache = CacheService.getScriptCache(), head = (cache.get(TB_CACHE + 'n') || '').split('|');
  if (head.length !== 2) return null;
  var keys = [];
  for (var i = 0; i < Number(head[0]); i++) keys.push(TB_CACHE + i);
  var got = cache.getAll(keys), t = keys.map(function (k) { return got[k] || ''; }).join('');
  if (t.length !== Number(head[1])) return null;
  try { return JSON.parse(t); } catch (e) { return null; }
}
