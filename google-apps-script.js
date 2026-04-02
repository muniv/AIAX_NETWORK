// ============================================================
// AIAX Network - Google Apps Script
// ============================================================
// 사용법:
// 1. Google Sheets 새로 만들기 (첫 행 헤더는 자동 생성됨)
// 2. 확장 프로그램 > Apps Script 열기
// 3. 이 코드 전체를 붙여넣기
// 4. SPREADSHEET_ID를 본인 시트 ID로 변경
// 5. DRIVE_FOLDER_ID를 명함 저장용 폴더 ID로 변경
// 6. 배포 > 새 배포 > 웹 앱 선택
//    - 실행 주체: 본인
//    - 액세스: 모든 사용자
// 7. 배포 URL을 index.html의 APPS_SCRIPT_URL에 붙여넣기
// ============================================================

// ★ 여기에 본인 스프레드시트 ID 입력
const SPREADSHEET_ID = '1kxg_qGTVpoqYbCw0k7Qvd8ZZ1wHCAAMjiUxBX_3THto';

// ★ 명함 이미지 저장할 Google Drive 폴더 ID
const DRIVE_FOLDER_ID = '1DGcoKGWvpvk3XO35Uxtg_yqIDlxPi3J9';

// ============================================================
// POST 요청 라우터 — action 값으로 분기
// ============================================================
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var action = data.action || 'submit';

    if (action === 'sendCode') {
      return handleSendCode(data);
    } else if (action === 'verifyCode') {
      return handleVerifyCode(data);
    } else if (action === 'submit') {
      return handleSubmit(data);
    } else {
      return jsonResponse({ status: 'error', message: '알 수 없는 요청입니다.' });
    }
  } catch (error) {
    return jsonResponse({ status: 'error', message: error.message });
  }
}

// ============================================================
// 1. 인증코드 이메일 발송
// ============================================================
function handleSendCode(data) {
  var email = data.email || '';

  if (!email) {
    return jsonResponse({ status: 'error', message: '이메일이 없습니다.' });
  }

  // 무료 이메일 도메인 차단
  var freeDomains = ['gmail.com', 'naver.com', 'daum.net', 'hanmail.net', 'yahoo.com', 'hotmail.com', 'outlook.com', 'kakao.com', 'nate.com', 'icloud.com'];
  var domain = email.split('@')[1].toLowerCase();
  if (freeDomains.indexOf(domain) !== -1) {
    return jsonResponse({ status: 'error', message: '회사 이메일만 사용 가능합니다.' });
  }

  // 4자리 인증코드 생성
  var code = String(Math.floor(1000 + Math.random() * 9000));

  // 인증코드를 스프레드시트 '인증코드' 시트에 저장
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var codeSheet = ss.getSheetByName('인증코드');
  if (!codeSheet) {
    codeSheet = ss.insertSheet('인증코드');
    codeSheet.appendRow(['이메일', '인증코드', '생성시각', '만료시각']);
    codeSheet.getRange(1, 1, 1, 4).setFontWeight('bold');
    codeSheet.setFrozenRows(1);
  }

  var now = new Date();
  var expires = new Date(now.getTime() + 10 * 60 * 1000); // 10분 유효

  // 같은 이메일의 기존 코드 삭제
  var codeData = codeSheet.getDataRange().getValues();
  for (var i = codeData.length - 1; i >= 1; i--) {
    if (codeData[i][0] === email) {
      codeSheet.deleteRow(i + 1);
    }
  }

  // 새 코드 저장
  codeSheet.appendRow([email, code, now.toISOString(), expires.toISOString()]);

  // 이메일 발송
  MailApp.sendEmail({
    to: email,
    subject: '[AIAX Network] 이메일 인증 코드',
    htmlBody:
      '<div style="font-family:sans-serif; max-width:480px; margin:0 auto; padding:32px;">' +
        '<h2 style="color:#1a1a2a; margin-bottom:8px;">AIAX Network</h2>' +
        '<p style="color:#666; font-size:14px; margin-bottom:24px;">AI/AX 담당자 인증 커뮤니티</p>' +
        '<hr style="border:none; border-top:1px solid #eee; margin-bottom:24px;">' +
        '<p style="color:#333; font-size:15px; line-height:1.7;">안녕하세요,<br>AIAX Network 인증을 위한 코드입니다.</p>' +
        '<div style="background:#f4f4f8; border-radius:12px; padding:24px; text-align:center; margin:24px 0;">' +
          '<span style="font-size:36px; font-weight:700; letter-spacing:12px; color:#3b52f6;">' + code + '</span>' +
        '</div>' +
        '<p style="color:#999; font-size:13px;">이 코드는 <b>10분간</b> 유효합니다.<br>본인이 요청하지 않았다면 이 메일을 무시해주세요.</p>' +
      '</div>'
  });

  return jsonResponse({ status: 'success', message: '인증 코드가 발송되었습니다.' });
}

// ============================================================
// 2. 인증코드 검증
// ============================================================
function handleVerifyCode(data) {
  var email = data.email || '';
  var code = data.code || '';

  if (!email || !code) {
    return jsonResponse({ status: 'error', message: '이메일과 코드를 입력해주세요.' });
  }

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var codeSheet = ss.getSheetByName('인증코드');
  if (!codeSheet) {
    return jsonResponse({ status: 'error', message: '인증 코드를 먼저 발송해주세요.' });
  }

  var codeData = codeSheet.getDataRange().getValues();
  var now = new Date();

  for (var i = codeData.length - 1; i >= 1; i--) {
    if (String(codeData[i][0]) === String(email) && String(codeData[i][1]) === String(code)) {
      var expires = new Date(codeData[i][3]);
      if (now > expires) {
        // 만료된 코드 삭제
        codeSheet.deleteRow(i + 1);
        return jsonResponse({ status: 'error', message: '인증 코드가 만료되었습니다. 재발송해주세요.' });
      }
      // 인증 성공 — 코드 삭제
      codeSheet.deleteRow(i + 1);
      return jsonResponse({ status: 'success', message: '인증이 완료되었습니다.' });
    }
  }

  return jsonResponse({ status: 'error', message: '인증 코드가 일치하지 않습니다.' });
}

// ============================================================
// 3. 최종 폼 제출 — 스프레드시트 저장 + 명함 Drive 업로드
// ============================================================
function handleSubmit(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('신청목록');

  // 시트가 없으면 생성 + 헤더 추가
  if (!sheet) {
    sheet = ss.insertSheet('신청목록');
    sheet.appendRow([
      '제출일시', '회사명', '닉네임', '직책/역할',
      '기여내용', '명함파일', 'LinkedIn', '회사이메일', '처리상태'
    ]);
    sheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#1a1a2a').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }

  // 명함 이미지 Google Drive에 저장
  var cardFileUrl = '';
  if (data.businessCardBase64 && data.businessCardName) {
    try {
      var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
      var base64Data = data.businessCardBase64.split(',')[1];
      var mimeType = data.businessCardBase64.split(';')[0].split(':')[1];
      var blob = Utilities.newBlob(
        Utilities.base64Decode(base64Data),
        mimeType,
        data.businessCardName
      );

      var timestamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd_HHmmss');
      blob.setName(timestamp + '_' + data.businessCardName);

      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      cardFileUrl = file.getUrl();
    } catch (imgError) {
      cardFileUrl = '이미지 저장 실패: ' + imgError.message;
    }
  }

  // 시트에 데이터 추가
  var timestamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  sheet.appendRow([
    timestamp,
    data.company || '',
    data.nickname || '',
    data.role || '',
    data.contribution || '',
    cardFileUrl,
    data.linkedin || '',
    data.email || '',
    '검토 대기'
  ]);

  return jsonResponse({ status: 'success', message: '신청이 접수되었습니다.' });
}

// ============================================================
// 유틸: JSON 응답 생성
// ============================================================
function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// GET 요청 — 상태 확인용
function doGet() {
  return jsonResponse({ status: 'ok', message: 'AIAX Network API is running.' });
}
