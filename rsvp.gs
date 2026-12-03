// Google 시트 → 확장 프로그램 → Apps Script에 붙여넣고
// 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자) → 나온 /exec 주소를 index.html의 RSVP_URL에 넣기
// 코드를 고친 뒤에는: 배포 → 배포 관리 → 연필 → 버전: 새 버전 → 배포 (주소 유지)
const sheet = () => SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];

function doGet() {
  return reply(true);
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  const name = String(p.name || '').trim();
  if (!name || name.length > 20 || !['갈게요', '못 가요'].includes(p.going)) return reply(false);
  if (sheet().getLastRow() >= 200) return reply(false); // ponytail: 공개 주소라 도배 방지용 상한만 둠. 실제로 도배되면 초대 코드 추가

  sheet().appendRow([new Date(), "'" + name, p.going]); // 앞의 '는 =1+1 같은 이름이 수식으로 실행되는 것을 막음
  return reply(true);
}

// 주의: 참석자 이름은 이 주소를 아는 누구나 볼 수 있다 (캐릭터 이름표용). 응답 시각과 불참자는 내보내지 않는다
function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok, guests: goingNames() })).setMimeType(ContentService.MimeType.JSON);
}

// 같은 이름은 마지막 응답만 본다. ponytail: 동명이인은 1명으로 합쳐짐, 겹치면 이름 뒤에 별명을 붙여 응답
function goingNames() {
  const last = new Map(sheet().getDataRange().getValues().map(r => [String(r[1]).trim(), r[2]]));
  return [...last].filter(([, v]) => v === '갈게요').map(([name]) => name);
}
