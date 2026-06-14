// Google Apps Script — 대성 마이럽 응답 수집 + 라운드로빈 팀 분배
// 사용법: Apps Script 에디터에 전체 복붙 → 새 버전 배포 (웹 앱, 액세스: 모든 사용자)

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // KST 타임스탬프 (서버측 기록용 — 클라이언트가 보낸 ts 필드도 별도 저장)
    const now = new Date();
    const kst = new Date(now.getTime() + 9 * 60 * 60 * 1000);
    const ts = Utilities.formatDate(kst, 'Asia/Seoul', 'yyyy-MM-dd HH:mm');

    const phone = (data.phone || '').toString().trim();

    // 전화번호 유효성 검사
    if (!isValidPhone(phone)) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, reason: 'invalid_phone' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 전체 시트에 원본 기록
    const main = getOrCreateSheet(ss, '전체');
    main.appendRow([
      ts,
      data.name || '',
      phone,
      data.score || '',
      data.grade || '',
      data.source || '',
      data.ts || ''   // 클라이언트 KST 타임스탬프
    ]);

    // 라운드로빈으로 팀 배정
    const teamNum = getNextTeam(ss);
    const teamSheet = getOrCreateSheet(ss, teamNum + '팀');
    teamSheet.appendRow([
      ts,
      data.name || '',
      phone,
      data.score || '',
      data.grade || '',
      data.source || ''
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, team: teamNum }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// 전화번호 검증
// 조건 1: 010으로 시작하는 11자리 숫자
// 조건 2: 동일 숫자 5개 이상 연속 없음
function isValidPhone(raw) {
  const digits = (raw || '').replace(/\D/g, '');

  // 010 + 8자리 = 11자리
  if (!/^010\d{8}$/.test(digits)) return false;

  // 같은 숫자 5개 이상 연속 (예: 00000, 11111)
  if (/(\d)\1{4,}/.test(digits)) return false;

  return true;
}

// 카운터 기반 라운드로빈 (행 삭제/정렬에도 무관)
function getNextTeam(ss) {
  let counter = ss.getSheetByName('_카운터');
  if (!counter) {
    counter = ss.insertSheet('_카운터');
    counter.getRange('A1').setValue(0);
  }
  const count = Number(counter.getRange('A1').getValue());
  counter.getRange('A1').setValue(count + 1);
  return (count % 6) + 1;
}

// 시트 없으면 생성, 있으면 반환
function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    // 헤더 행
    if (name === '전체') {
      sheet.appendRow(['타임스탬프(서버)', '이름', '전화번호', '점수', '등급', '출처URL', '타임스탬프(클라이언트)']);
    } else {
      sheet.appendRow(['타임스탬프', '이름', '전화번호', '점수', '등급', '출처URL']);
    }
  }
  return sheet;
}
