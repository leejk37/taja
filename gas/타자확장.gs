/**
 * 타자확장.gs
 * 기본 화면(taja.html)을 고치지 않고, 끝에 taja_extra.html(추가 기능)을 붙여 내보낸다.
 * 지금 들어 있는 추가 기능: 한자부수 연습에서 낱말 위에 한자 표시
 * (나중에 Firebase 실시간 전송도 taja_extra.html에 붙인다)
 * Code.gs의 doGet 함수가 기본 화면을 보여 줄 때 이 함수를 부른다.
 */
function 타자화면() {
  var 본문 = HtmlService.createHtmlOutputFromFile('taja').getContent();
  var 추가 = HtmlService.createHtmlOutputFromFile('taja_extra').getContent();
  var 위치 = 본문.lastIndexOf('</body>');
  var 합침 = 위치 >= 0 ? 본문.slice(0, 위치) + 추가 + '\n' + 본문.slice(위치) : 본문 + 추가;
  return HtmlService.createHtmlOutput(합침)
    .setTitle("청평초등학교 맞춤형 타자 연습")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
