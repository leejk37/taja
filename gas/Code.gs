/**
 * 🚀 통합 안내 데스크 (doGet)
 */
function doGet(e) {
  var action = (e && e.parameter) ? e.parameter.action : null;

  // 1. 교사용 대시보드
  if (action === "teacher") {
    return HtmlService.createHtmlOutputFromFile('bargraph')
                       .setTitle("4학년 타자연습 진행상황 피드백")
                       .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  // 2. 명예의 전당
  if (action === "fame") {
    return HtmlService.createHtmlOutputFromFile('fame')
                       .setTitle('청평초 타자 급수 명예의 전당')
                       .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  // 3. 우리반 통계
  if (action === "dashboard") {
    return HtmlService.createHtmlOutputFromFile('dashboard')
                       .setTitle('청평초 타자 대시보드')
                       .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  // 4. 전일 연습시간
  if (action === "time") {
    return HtmlService.createHtmlOutputFromFile('time')
                       .setTitle("어제 타자 연습 시간")
                       .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  // 5. ✨ 실시간 현황판 (taja-live) — Live.html
  if (action === "live") {
    return HtmlService.createHtmlOutputFromFile('Live')
                       .setTitle('타자 연습 실시간 현황판')
                       .addMetaTag('viewport', 'width=device-width, initial-scale=1')
                       .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // 6. 데이터 요청 (JSON)
  if (action === 'getFameData') {
    return ContentService.createTextOutput(JSON.stringify(calculateRealFameData())).setMimeType(ContentService.MimeType.JSON);
  }
  if (action === 'getDashboardData') {
    return ContentService.createTextOutput(JSON.stringify(getDashboardData())).setMimeType(ContentService.MimeType.JSON);
  }
  if (action === 'getAchievementData') {
    return getAchievementDataJSON();
  }
  if (action === 'getRankings') {
    return getMainRankingData();
  }

  // 7. ⭐ 기본 화면: 새 타자 연습 화면 (Taja.html)
  return HtmlService.createHtmlOutputFromFile('Taja')
                     .setTitle('청평초 타자 연습')
                     .addMetaTag('viewport', 'width=device-width, initial-scale=1')
                     .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
/**
 * 📊 메인 화면용 랭킹 데이터를 계산하는 별도 함수
 */
function getMainRankingData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheets()[0];
  var data = sheet.getDataRange().getValues();
  var now = new Date();
  var currentYear = now.getFullYear();
  var currentMonth = now.getMonth();

  var monthlyStudentsTime = {};
  var monthlyBasicLevelStats = {};

  for (var i = 1; i < data.length; i++) {
    var rowDate = data[i][0];
    var rowGrade = data[i][1]; var rowClass = data[i][2]; var rowName = data[i][3];
    var rowModule = data[i][4];
    var rowTimeStr = data[i][5] || ""; var rowWpm = parseInt(data[i][6]) || 0;
    var studentFullName = rowGrade + " " + rowClass + " " + rowName;

    var mins = 0; var secs = 0;
    var minMatch = String(rowTimeStr).match(/(\d+)분/); var secMatch = String(rowTimeStr).match(/(\d+)초/);
    if (minMatch) mins = parseInt(minMatch[1]);
    if (secMatch) secs = parseInt(secMatch[1]);
    var totalRowSeconds = (mins * 60) + secs;

    if (rowDate && new Date(rowDate).getFullYear() === currentYear && new Date(rowDate).getMonth() === currentMonth) {
      if (!monthlyStudentsTime[studentFullName]) monthlyStudentsTime[studentFullName] = 0;
      monthlyStudentsTime[studentFullName] += totalRowSeconds;
      if (rowModule === "1단계_기본자리") {
        if (!monthlyBasicLevelStats[studentFullName]) monthlyBasicLevelStats[studentFullName] = { totalWpm: 0, count: 0 };
        monthlyBasicLevelStats[studentFullName].totalWpm += rowWpm;
        monthlyBasicLevelStats[studentFullName].count += 1;
      }
    }
  }

  var responseData = {
    timeRanking: Object.keys(monthlyStudentsTime).map(k => ({name: k, totalSeconds: monthlyStudentsTime[k]})).sort((a,b) => b.totalSeconds - a.totalSeconds).slice(0,5),
    speedRanking: Object.keys(monthlyBasicLevelStats).map(k => ({name: k, avgWpm: Math.round(monthlyBasicLevelStats[k].totalWpm/monthlyBasicLevelStats[k].count)})).sort((a,b) => b.avgWpm - a.avgWpm).slice(0,5)
  };

  return ContentService.createTextOutput(JSON.stringify(responseData)).setMimeType(ContentService.MimeType.JSON);
}
// =========================================================================
// 2. 기록 저장 기능 (이전 화면용, 호환을 위해 남겨 둠)
// =========================================================================
function doPost(e) {
  // 전교 타자 현황판(index.html)의 요청 — TajaBoard.gs
  if (e && e.postData && String(e.postData.contents).charAt(0) === '{') {
    var boardReq = null;
    try { boardReq = JSON.parse(e.postData.contents); } catch (err) {}
    if (boardReq && boardReq.action === 'getTajaBoard') return tajaBoardApi_(boardReq);
  }
  if (!e || !e.parameter) {
    Logger.log("⚠️ 수동 실행되었습니다. 파라미터가 없습니다.");
    return ContentService.createTextOutput("Error: No parameters").setMimeType(ContentService.MimeType.TEXT);
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheets()[0];
  var time = new Date(); var grade = e.parameter.grade; var className = e.parameter.className; var studentName = e.parameter.studentName; var moduleName = e.parameter.moduleName; var playTime = e.parameter.playTime; var wpm = parseInt(e.parameter.wpm) || 0; var accuracy = parseInt(e.parameter.accuracy) || 0; var isQuickSave = e.parameter.quickSave;

  sheet.appendRow([time, grade, className, studentName, moduleName, playTime, wpm, accuracy]);
  if (isQuickSave === "true") { return ContentService.createTextOutput(JSON.stringify({ status: "quick_success" })).setMimeType(ContentService.MimeType.JSON); }

  var data = sheet.getDataRange().getValues(); var personalStats = {}; var monthlyStudentsTime = {};
  var now = new Date(); var currentYear = now.getFullYear(); var currentMonth = now.getMonth(); var todayStr = Utilities.formatDate(now, "GMT+9", "yyyy-MM-dd"); var todayTotalSeconds = 0;

  for (var i = 1; i < data.length; i++) {
    var rowDate = data[i][0]; var rowGrade = data[i][1]; var rowClass = data[i][2]; var rowName = data[i][3]; var rowTimeStr = data[i][5] || ""; var rowWpm = parseInt(data[i][6]) || 0;
    var mins = 0; var secs = 0; var minMatch = String(rowTimeStr).match(/(\d+)분/); var secMatch = String(rowTimeStr).match(/(\d+)초/); if (minMatch) mins = parseInt(minMatch[1]); if (secMatch) secs = parseInt(secMatch[1]); var totalRowSeconds = (mins * 60) + secs;
    var isThisMonth = false; if (rowDate) { try { var d = new Date(rowDate); if (d.getFullYear() === currentYear && d.getMonth() === currentMonth) isThisMonth = true; } catch(err) {} }

    if (rowGrade == grade && rowClass == className && rowName == studentName) {
      var rowModule = data[i][4]; if (!personalStats[rowModule]) personalStats[rowModule] = { totalSeconds: 0, bestWpm: 0, totalWpm: 0, count: 0 };
      personalStats[rowModule].totalSeconds += totalRowSeconds; personalStats[rowModule].totalWpm += rowWpm; personalStats[rowModule].count += 1; if (rowWpm > personalStats[rowModule].bestWpm) personalStats[rowModule].bestWpm = rowWpm;
      try { if (rowDate) { var rowDateStr = Utilities.formatDate(new Date(rowDate), "GMT+9", "yyyy-MM-dd"); if (rowDateStr === todayStr) { todayTotalSeconds += totalRowSeconds; } } } catch(err) {}
    }

    if (isThisMonth) { var studentFullName = rowGrade + " " + rowClass + " " + rowName; if (!monthlyStudentsTime[studentFullName]) monthlyStudentsTime[studentFullName] = 0; monthlyStudentsTime[studentFullName] += totalRowSeconds; }
  }

  var rankingArray = []; for (var key in monthlyStudentsTime) rankingArray.push({ name: key, totalSeconds: monthlyStudentsTime[key] }); rankingArray.sort(function(a, b) { return b.totalSeconds - a.totalSeconds; }); var top5 = rankingArray.slice(0, 5);
  var responseData = { status: "full_success", personal: personalStats, ranking: top5, todayTotalSeconds: todayTotalSeconds };
  return ContentService.createTextOutput(JSON.stringify(responseData)).setMimeType(ContentService.MimeType.JSON);
}

// =========================================================================
// ✨ 대시보드 통계 추출 (명예의 전당: 8단계 기초 자리 기준, 성취도요약 시트 사용)
// =========================================================================
function getDashboardStats() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var emptyClassStats = [0, 0];
  var emptyDates = [];
  var emptyTimes = [];
  var emptyParticipants = [];
  var emptyTopPracticers = [];

  var levelCounts = { "1급": 0, "2급": 0, "3급": 0, "4급": 0, "5급": 0, "6급": 0, "7급": 0, "8급": 0, "9급": 0, "10급": 0, "준비": 0 };
  var studentLists = { "1급": [], "2급": [], "3급": [], "4급": [], "5급": [], "6급": [], "7급": [], "8급": [], "9급": [], "10급": [], "준비": [] };

  var summarySheet = ss.getSheetByName("성취도요약");

  if (summarySheet) {
    var summaryData = summarySheet.getDataRange().getValues();
    var studentRecords = {};

    for (var k = 1; k < summaryData.length; k++) {
      var sRow = summaryData[k];
      var name = sRow[2];
      var stage = String(sRow[3]);
      var avgWpm = parseInt(sRow[4]);
      var count = parseInt(sRow[5]);

      if (!name || isNaN(avgWpm) || !stage || isNaN(count)) continue;
      if (!stage.match(/[1-8]단계/)) continue;

      if (!studentRecords[name]) {
        studentRecords[name] = { stageCount: 0, minLevel: 1 };
      }

      var stageLevel = 99;
      if (count >= 3) {
        if (avgWpm >= 150) stageLevel = 1;
        else if (avgWpm >= 130) stageLevel = 2;
        else if (avgWpm >= 100) stageLevel = 3;
      }
      if (stageLevel > studentRecords[name].minLevel) {
        studentRecords[name].minLevel = stageLevel;
      }
      studentRecords[name].stageCount++;
    }

    for (var targetName in studentRecords) {
      var record = studentRecords[targetName];
      if (record.stageCount === 8) {
        if (record.minLevel === 1) {
          levelCounts["1급"]++; studentLists["1급"].push(targetName);
        } else if (record.minLevel === 2) {
          levelCounts["2급"]++; studentLists["2급"].push(targetName);
        } else if (record.minLevel === 3) {
          levelCounts["3급"]++; studentLists["3급"].push(targetName);
        } else {
          levelCounts["준비"]++; studentLists["준비"].push(targetName);
        }
      } else {
        levelCounts["준비"]++; studentLists["준비"].push(targetName);
      }
    }
  }

  return {
    levels: levelCounts,
    studentLists: studentLists,
    classStats: emptyClassStats,
    dates: emptyDates,
    times: emptyTimes,
    participants: emptyParticipants,
    topPracticers: emptyTopPracticers
  };
}
// =========================================================================
// ⏰ [야간 작업자] '급수현황' 시트에 미리 저장해두는 함수
// =========================================================================
function updateDailyCertifications() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rawSheet = ss.getSheets()[0];
  var rawData = rawSheet.getDataRange().getValues();
  var stats = {};

  for (var i = 1; i < rawData.length; i++) {
    var grade = rawData[i][1]; var className = rawData[i][2]; var name = rawData[i][3];
    var stage = rawData[i][4]; var wpm = parseInt(rawData[i][6]) || 0;
    if (!name || !stage) continue;
    var studentKey = grade + " " + className + " " + name;
    if (!stats[studentKey]) stats[studentKey] = {};
    if (!stats[studentKey][stage]) stats[studentKey][stage] = { totalWpm: 0, count: 0 };
    stats[studentKey][stage].totalWpm += wpm;
    stats[studentKey][stage].count += 1;
  }

  var finalData = [["학생 이름", "연습 단계", "도전 횟수", "평균 타수", "달성 급수 (상태)"]];
  for (var student in stats) {
    for (var stage in stats[student]) {
      var count = stats[student][stage].count;
      var avgWpm = Math.round(stats[student][stage].totalWpm / count);
      var level = "";
      if (count >= 10) {
        if (avgWpm >= 150) level = "🏆 1급";
        else if (avgWpm >= 130) level = "🥈 2급";
        else if (avgWpm >= 100) level = "🥉 3급";
        else level = "타수 부족 (" + (100 - avgWpm) + "타 모자람)";
      } else {
        level = "도전 중 (" + (10 - count) + "회 남음)";
      }
      finalData.push([student, stage, count, avgWpm, level]);
    }
  }

  var certSheet = ss.getSheetByName("급수현황");
  if (!certSheet) certSheet = ss.insertSheet("급수현황");
  certSheet.clear();
  certSheet.getRange(1, 1, finalData.length, finalData[0].length).setValues(finalData);
  certSheet.setFrozenRows(1);
}

// =========================================================================
// '급수현황' 시트 내용만 가져가는 함수
// =========================================================================
function getCertData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var certSheet = ss.getSheetByName("급수현황");
  if (!certSheet) {
    return [["데이터가 업데이트 중입니다.", "잠시 후 다시 시도해주세요.", "-", "-", "-"]];
  }
  return certSheet.getDataRange().getValues();
}
function calculateRealFameData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("성취도요약");
  var data = sheet.getDataRange().getValues();

  var results = {};
  for (var i = 1; i < data.length; i++) {
    var name = data[i][2];
    var stage = data[i][3];
    var speed = data[i][4];
    var count = data[i][5];
    if (!results[name]) results[name] = {};
    results[name][stage] = { speed: speed, count: count };
  }

  var stages = ["1단계_기본자리", "2단계_왼손윗자리", "3단계_왼손쌍자음", "4단계_왼손아랫자리", "5단계_가운데자리", "6단계_오른손윗자리", "7단계_오른손아랫자리", "8단계_숫자자리"];
  var level1 = [], level2 = [], level3 = [];

  for (var name in results) {
    var scores = results[name];
    var minSpeed = 999;
    var allQualified = true;
    for (var j = 0; j < stages.length; j++) {
      var s = scores[stages[j]];
      if (!s || s.count < 10) { allQualified = false; break; }
      if (s.speed < minSpeed) minSpeed = s.speed;
    }
    if (allQualified) {
      if (minSpeed >= 150) level1.push(name);
      else if (minSpeed >= 130) level2.push(name);
      else if (minSpeed >= 100) level3.push(name);
    }
  }
  return { level1: level1, level2: level2, level3: level3 };
}

// 매일 새벽에 실행될 데이터 가공 함수
function updateTypingData() {
  const fameData = calculateRealFameData();
  PropertiesService.getScriptProperties().setProperty('DAILY_STATS', JSON.stringify(fameData));
  console.log("새벽 데이터 업데이트 완료: " + new Date());
}

/**
 * ✨ 성취도요약 시트 갱신 함수 (2026년 6월 1일 이후 기록만 반영)
 */
function summaryTypingData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rawSheet = ss.getSheets()[0];
  var summarySheet = ss.getSheetByName("성취도요약");
  if (!summarySheet) summarySheet = ss.insertSheet("성취도요약");

  var data = rawSheet.getDataRange().getValues();
  var summary = {};
  var cutoffDate = new Date(2026, 5, 1);   // 2026년 6월 1일 (월은 0부터 시작하므로 5=6월)

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[0]) continue;
    var rowDate = new Date(row[0]);
    if (rowDate < cutoffDate) continue;

    var grade = row[1], className = row[2], name = row[3], stage = row[4];
    var wpm = parseInt(row[6]) || 0;
    if (!name || !stage) continue;

    var key = grade + "|" + className + "|" + name + "|" + stage;
    if (!summary[key]) summary[key] = { totalWpm: 0, count: 0 };
    summary[key].totalWpm += wpm;
    summary[key].count += 1;
  }

  var result = [["학년", "반", "이름", "연습 단계", "평균 타수", "연습 횟수", "판정"]];
  for (var k in summary) {
    var splitKey = k.split("|");
    var avgWpm = Math.round(summary[k].totalWpm / summary[k].count);
    var count = summary[k].count;
    var level = "도전중";
    if (count >= 3) {
      if (avgWpm >= 150) level = "1급";
      else if (avgWpm >= 130) level = "2급";
      else if (avgWpm >= 100) level = "3급";
      else level = "타수부족";
    }
    result.push([splitKey[0], splitKey[1], splitKey[2], splitKey[3], avgWpm, count, level]);
  }

  summarySheet.clearContents();
  if (result.length > 1) {
    summarySheet.getRange(1, 1, result.length, result[0].length).setValues(result);
    summarySheet.getRange(2, 1, result.length - 1, result[0].length).sort([
      {column: 1, ascending: true}, {column: 2, ascending: true},
      {column: 3, ascending: true}, {column: 4, ascending: true}
    ]);
  }
  summarySheet.setFrozenRows(1);
}

/**
 * 📊 '성취도요약' 시트에서 데이터를 읽어 계층 구조로 변환
 */
function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const summarySheet = ss.getSheetByName("성취도요약");
  if (!summarySheet) return {};
  const data = summarySheet.getDataRange().getValues();
  const summary = {};
  for (let i = 1; i < data.length; i++) {
    const [grade, classVal, name, stage, avgWpm, count] = data[i];
    if (!grade || !classVal || !name || !stage) continue;
    if (!summary[grade]) summary[grade] = {};
    if (!summary[grade][classVal]) summary[grade][classVal] = {};
    if (!summary[grade][classVal][name]) summary[grade][classVal][name] = {};
    summary[grade][classVal][name][stage] = { wpm: avgWpm, count: count };
  }
  return summary;
}

// =========================================================================
// ✨ 시트1의 데이터를 분석하여 '연습시간' 시트를 생성 및 갱신
// =========================================================================
function updatePracticeTimeSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName("시트1");
  let targetSheet = ss.getSheetByName("연습시간");

  const studentListSheet = ss.getSheetByName("학생명단");
  const studentListData = studentListSheet.getDataRange().getValues();
  const emailMap = {};
  const listNameIdx = 2;  // 학생명단 C열: 이름
  const listEmailIdx = 3; // 학생명단 D열: 이메일
  for (let k = 1; k < studentListData.length; k++) {
    const sName = studentListData[k][listNameIdx];
    const sEmail = studentListData[k][listEmailIdx];
    if (sName && sEmail) emailMap[sName] = sEmail;
  }
  if (!targetSheet) targetSheet = ss.insertSheet("연습시간");
  else targetSheet.clear();

  const data = sourceSheet.getDataRange().getValues();
  const dateIdx = 0, gradeIdx = 1, classIdx = 2, nameIdx = 3, timeIdx = 5;

  const pivotData = {};
  const allDates = new Set();
  const studentInfo = {};

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rawDate = row[dateIdx];
    const timeStr = row[timeIdx];
    if (!rawDate || !timeStr) continue;
    const dateStr = Utilities.formatDate(new Date(rawDate), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const grade = row[gradeIdx], cls = row[classIdx], name = row[nameIdx];
    const studentKey = `${grade}_${cls}_${name}`;
    allDates.add(dateStr);
    if (!pivotData[studentKey]) {
      pivotData[studentKey] = {};
      studentInfo[studentKey] = [grade, cls, name];
    }
    const durationInMinutes = parseTimeToMinutes(timeStr);
    if (!pivotData[studentKey][dateStr]) pivotData[studentKey][dateStr] = 0;
    pivotData[studentKey][dateStr] += durationInMinutes;
  }

  const sortedDates = Array.from(allDates).sort();
  const output = [["학년", "반", "이름", ...sortedDates]];
  const studentKeys = Object.keys(pivotData).sort();
  studentKeys.forEach(key => {
    const row = [...studentInfo[key]];
    sortedDates.forEach(date => {
      const totalMin = pivotData[key][date] || 0;
      row.push(totalMin === 0 ? "" : Math.round(totalMin));
    });
    output.push(row);
  });

  if (output.length > 1) {
    targetSheet.getRange(1, 1, output.length, output[0].length).setValues(output);
    targetSheet.setFrozenRows(1);
    targetSheet.getRange(1, 1, 1, output[0].length).setBackground("#edf2f7").setFontWeight("bold").setHorizontalAlignment("center");
    targetSheet.getRange(2, 4, output.length - 1, sortedDates.length).setHorizontalAlignment("right");
  }

  // MAKE 전용 평면형 시트
  let makeSheet = ss.getSheetByName("Make_연습시간");
  if (!makeSheet) makeSheet = ss.insertSheet("Make_연습시간");
  else makeSheet.clear();

  const makeOutput = [["날짜", "학년", "반", "이름", "총연습시간", "이메일"]];
  studentKeys.forEach(key => {
    const [grade, cls, name] = studentInfo[key];
    sortedDates.forEach(date => {
      const totalMin = pivotData[key][date] || 0;
      if (totalMin > 0) makeOutput.push([date, grade, cls, name, Math.round(totalMin), emailMap[name] || "이메일없음"]);
    });
  });
  if (makeOutput.length > 1) {
    makeSheet.getRange(1, 1, makeOutput.length, makeOutput[0].length).setValues(makeOutput);
    makeSheet.setFrozenRows(1);
    makeSheet.getRange(1, 1, 1, makeOutput[0].length).setFontWeight("bold").setBackground("#e2e8f0");
  }
}

/** 헬퍼 함수: "N분 M초" 형태의 텍스트를 숫자(분)로 변환 */
function parseTimeToMinutes(timeStr) {
  if (typeof timeStr !== 'string') return 0;
  let minutes = 0, seconds = 0;
  const minMatch = timeStr.match(/(\d+)분/);
  const secMatch = timeStr.match(/(\d+)초/);
  if (minMatch) minutes = parseInt(minMatch[1]);
  if (secMatch) seconds = parseInt(secMatch[1]);
  return minutes + (seconds / 60);
}
// =========================================================================
// ✨ 성취도 요약 데이터를 바 그래프용 JSON으로 반환
// =========================================================================
function getAchievementDataJSON() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('성취도요약');
  if (!sheet) {
    return ContentService.createTextOutput(JSON.stringify({error: "시트를 찾을 수 없습니다."})).setMimeType(ContentService.MimeType.JSON);
  }
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var result = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (row.join("").trim() === "") continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      var key = headers[j];
      if (key === "연습 횟수") obj["시도 횟수"] = row[j];   // bargraph.html이 쓰는 이름
      else obj[key] = row[j];
    }
    result.push(obj);
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}
// =========================================================================
// ✨ 전일 연습시간 데이터 (미연습 학생 포함)
// =========================================================================
function getYesterdayPracticeData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('연습시간');
  if (!sheet) return { dateLabel: "", records: [] };
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return { dateLabel: "", records: [] };
  var headers = data[0];
  var nameIdx = headers.indexOf('이름');
  if (nameIdx === -1) nameIdx = 2;

  var yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  var yesterdayStr = Utilities.formatDate(yesterday, "GMT+9", "yyyy-MM-dd");

  var targetColIdx = -1;
  for (var c = 0; c < headers.length; c++) {
    var headerVal = headers[c];
    if (headerVal instanceof Date) headerVal = Utilities.formatDate(headerVal, "GMT+9", "yyyy-MM-dd");
    if (String(headerVal).trim() === yesterdayStr) { targetColIdx = c; break; }
  }
  if (targetColIdx === -1) return { dateLabel: yesterdayStr, records: [] };

  var result = { dateLabel: yesterdayStr, records: [] };
  for (var i = 1; i < data.length; i++) {
    var name = data[i][nameIdx];
    if (!name) continue;
    var parsedTime = parseFloat(data[i][targetColIdx]);
    result.records.push({ name: name, time: isNaN(parsedTime) ? 0 : parsedTime });
  }
  result.records.sort(function(a, b) { return b.time - a.time; });
  return result;
}
// =========================================================================
// ✨ 4해와 4달의 참여시간 및 참여자수 꺾은선 그래프
// =========================================================================
function getClassTrendData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("연습시간");
  if (!sheet) return null;
  var data = sheet.getDataRange().getValues();
  var headers = data[0];

  var dates = [];
  for (var c = 3; c < headers.length; c++) {
    if (headers[c]) {
      var d = new Date(headers[c]);
      dates.push((d.getMonth() + 1) + "." + d.getDate());
    }
  }

  var result = {
    labels: dates,
    hae: { timeTotal: new Array(dates.length).fill(0), count: new Array(dates.length).fill(0), timeAvg: new Array(dates.length).fill(0) },
    dal: { timeTotal: new Array(dates.length).fill(0), count: new Array(dates.length).fill(0), timeAvg: new Array(dates.length).fill(0) }
  };

  for (var i = 1; i < data.length; i++) {
    var ban = data[i][1];
    for (var c = 3; c < headers.length; c++) {
      var val = parseFloat(data[i][c]);
      var dateIdx = c - 3;
      if (!isNaN(val) && val > 0) {
        if (ban === "해반") { result.hae.timeTotal[dateIdx] += val; result.hae.count[dateIdx]++; }
        else if (ban === "달반") { result.dal.timeTotal[dateIdx] += val; result.dal.count[dateIdx]++; }
      }
    }
  }
  for (var j = 0; j < dates.length; j++) {
    result.hae.timeAvg[j] = result.hae.count[j] > 0 ? +(result.hae.timeTotal[j] / result.hae.count[j]).toFixed(1) : 0;
    result.dal.timeAvg[j] = result.dal.count[j] > 0 ? +(result.dal.timeTotal[j] / result.dal.count[j]).toFixed(1) : 0;
  }
  return result;
}

// =========================================================================
// ✨ '학생명단' 시트의 데이터를 학년 > 반 > 이름 구조로 가져옵니다.
// =========================================================================
function getStudentData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("학생명단");
  const data = sheet.getDataRange().getValues();
  const studentData = {};
  for (let i = 1; i < data.length; i++) {
    const grade = data[i][0];     // A열: 학년
    const className = data[i][1]; // B열: 반
    const name = data[i][2];      // C열: 이름
    if (!grade || !className || !name) continue;
    if (!studentData[grade]) studentData[grade] = {};
    if (!studentData[grade][className]) studentData[grade][className] = [];
    studentData[grade][className].push(name);
  }
  for (let g in studentData) {
    for (let c in studentData[g]) studentData[g][c].sort();
  }
  return studentData;
}
