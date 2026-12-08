/**
 * 화장품 창업 퀘스트 → 구글 시트 응답 저장
 *
 * 설치: 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 통째로 붙여 넣고
 *       배포 > 새 배포 > 웹 앱 (실행: 나 / 액세스: 모든 사용자) 로 배포하세요.
 * 시트 탭 '응답'(진단 결과)과 '신청클릭'(신청 버튼 클릭)이 처음 들어올 때 자동으로 만들어져요.
 */
var RESULT_SHEET = '응답';
var CLICK_SHEET = '신청클릭';

var RESULT_HEAD = ['시간', '클래스', '점수', '랭크', '강점', '약점', '1순위 멘토',
  '상황', '목표', '커머스', 'SNS', '성분', '법규', '수출', '시간 여유', '예산', '걱정',
  '광고(cta)', '유입 주소'];
var CLICK_HEAD = ['시간', '버튼 위치', '광고(cta)', '클래스', '점수', '랭크', '유입 주소'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();

    if (d.event === 'cta_click') {
      sheetOf(ss, CLICK_SHEET, CLICK_HEAD).appendRow([
        now, d.where || '', d.ctaVariant || '', d.type || '',
        d.score == null ? '' : d.score, d.grade || '', d.src || ''
      ]);
    } else {
      var a = d.answers || {};
      sheetOf(ss, RESULT_SHEET, RESULT_HEAD).appendRow([
        now, d.type || '', d.score == null ? '' : d.score, d.grade || '',
        d.best || '', d.worst || '', d.mentor || '',
        a.type || '', a.goal || '', a.commerce || '', a.sns || '', a.ingredient || '',
        a.law || '', a.export || '', a.time || '', a.budget || '', a.worry || '',
        d.ctaVariant || '', d.src || ''
      ]);
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

/* 브라우저로 웹 앱 주소를 열었을 때 연결 확인용 */
function doGet() {
  return ContentService.createTextOutput('화장품 창업 퀘스트 응답 수집기가 켜져 있어요.');
}

function sheetOf(ss, name, head) {
  var s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(head);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#FFE1EA');
  }
  return s;
}
