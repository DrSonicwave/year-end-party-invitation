/**
 * 송년회 초대장 - Google Apps Script
 *
 * 설정 방법:
 * 1. Google 스프레드시트를 새로 만듭니다
 * 2. 첫 번째 행에 헤더를 입력합니다: 타임스탬프 | 이름 | 참석여부 | 인원수 | 메시지
 * 3. 메뉴에서 [확장 프로그램] > [Apps Script]를 클릭합니다
 * 4. 기존 코드를 모두 지우고 이 코드를 붙여넣습니다
 * 5. [배포] > [배포 관리] > 연필 아이콘 > 새 버전으로 배포
 * 6. 다음과 같이 설정합니다:
 *    - 설명: 송년회 RSVP
 *    - 다음 사용자 인증 정보로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 7. [배포]를 클릭하고 권한을 승인합니다
 * 8. 생성된 웹 앱 URL을 복사하여 invitation.html의 GOOGLE_SCRIPT_URL에 붙여넣습니다
 *
 * ⚠️ 코드 수정 후에는 반드시 [배포] > [배포 관리]에서 새 버전으로 배포해야 합니다!
 */

// POST 요청 처리 (폼 데이터 수신)
function doPost(e) {
  try {
    // 요청 데이터 파싱
    const data = JSON.parse(e.postData.contents);

    // 현재 스프레드시트의 첫 번째 시트 가져오기
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    // 데이터를 새 행에 추가
    sheet.appendRow([
      data.timestamp,    // 타임스탬프
      data.name,         // 이름
      data.attendance,   // 참석 여부
      data.guests,       // 인원수
      data.message       // 메시지
    ]);

    // 총 참석 인원 계산
    const totalGuests = calculateTotalGuests(sheet);

    // 성공 응답 (총 참석 인원 포함)
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'success',
        totalGuests: totalGuests
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    // 에러 응답
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// GET 요청 처리 (총 참석 인원 조회)
function doGet(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const totalGuests = calculateTotalGuests(sheet);

    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'success',
        totalGuests: totalGuests
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// 총 참석 인원 계산 함수
function calculateTotalGuests(sheet) {
  const data = sheet.getDataRange().getValues();
  let totalGuests = 0;

  // 첫 번째 행(헤더) 제외하고 계산
  for (let i = 1; i < data.length; i++) {
    const attendance = data[i][2];  // 참석여부 (3번째 열)
    const guests = data[i][3];       // 인원수 (4번째 열)

    // "참석"인 경우만 인원수 합산
    if (attendance === '참석') {
      // "4명 이상"인 경우 4로 계산, 그 외에는 숫자로 변환
      if (guests === '4명 이상' || guests === '4') {
        totalGuests += 4;
      } else {
        const guestNum = parseInt(guests, 10);
        if (!isNaN(guestNum)) {
          totalGuests += guestNum;
        }
      }
    }
  }

  return totalGuests;
}
