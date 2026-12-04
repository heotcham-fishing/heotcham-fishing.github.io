// 헛챔질러 통합 출조 일정표 (Google Sheets <-> GitHub Pages) 연동용 Apps Script
// 시트 ID: 1cO4Si_g42tIHqTEuzKM4om4AUdfNvqGC9SMyLzl0jl4
// 사용법: 스프레드시트 메뉴 [확장 프로그램] -> [Apps Script]에 붙여넣고
// [배포] -> [새 배포] -> 유형: 웹 앱(액세스 권한: 모든 사용자)으로 배포한 URL을
// 웹사이트 [계정] 탭의 '구글 시트 Apps Script 웹앱 URL'에 입력합니다.

const SPREADSHEET_ID = '1cO4Si_g42tIHqTEuzKM4om4AUdfNvqGC9SMyLzl0jl4';

function doGet(e) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tripSheet = ss.getSheetByName('통합 일정표');
  const memberSheet = ss.getSheetByName('전체 회원 명부');

  const tripRows = tripSheet ? tripSheet.getDataRange().getValues().slice(1) : [];
  const memberRows = memberSheet ? memberSheet.getDataRange().getValues().slice(1) : [];

  const trips = tripRows.filter(r => r[6]).map(r => ({
    id: String(r[0] || ''),
    date: String(r[1] || ''),
    endDate: String(r[2] || ''),
    tide7: String(r[3] || ''),
    tide8: String(r[4] || ''),
    title: String(r[6] || ''),
    status: r[7] === '마감' ? 'full' : (r[7] === '모집전' ? 'pre' : 'open'),
    author: String(r[8] || ''),
    port: String(r[9] || ''),
    boat: String(r[10] || ''),
    cost: r[11] || '',
    cap: Number(r[12] || 0),
    memo: String(r[16] || ''),
    confirmed: [],
    waitlist: [],
    attended: []
  }));

  const members = memberRows.filter(r => r[0]).map((r, i) => ({
    id: 'm_' + i,
    name: String(r[0] || ''),
    role: String(r[1] || '일반회원'),
    status: String(r[2] || '활성'),
    joinDate: String(r[3] || '')
  }));

  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, trips, members }))
    .setMimeType(ContentService.MimeType.JSON);
}
