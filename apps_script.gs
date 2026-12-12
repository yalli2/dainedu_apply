/**
 * DAINEDU 수강 신청 접수 스크립트
 * - 신청서가 들어오면 이 구글 시트의 '신청목록' 탭에 한 줄씩 쌓입니다.
 * - 동시에 NOTIFY_EMAIL 주소로 알림 메일을 보냅니다.
 * 설치: 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 통째로 붙여 넣고
 *       배포 > 새 배포 > 웹 앱 (실행: 나 / 액세스: 모든 사용자) 으로 배포하세요.
 */

const SHEET_NAME = '신청목록';
const NOTIFY_EMAIL = 'admin@dainedu.net';

const HEADERS = [
  '접수일시', '수강생', '구분', '이메일', '결제자', '휴대폰',
  '희망 과정', '수업 방식', '희망 시작일', '현재 실력', '문의 사항',
  '개인정보 동의', '청구 상태', '메모'
];
const STATUS = ['대기', '상담 완료', '청구서 발송', '결제 완료', '취소'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = (e && e.parameter) || {};
    if (p.website) return reply_({ ok: true });            // 스팸 차단
    if (!p.student || !p.phone || p.agree !== '동의') return reply_({ ok: false });

    const sh = getSheet_();
    const clean = v => String(v || '').replace(/^[=+\-@]/, "'$&").slice(0, 2000); // 수식 주입 방지
    sh.appendRow([
      new Date(), clean(p.student), clean(p.studentType), clean(p.email),
      clean(p.payer), "'" + String(p.phone || '').replace(/[^\d-]/g, ''),
      clean(p.course), clean(p.format), clean(p.start), clean(p.level),
      clean(p.message), clean(p.agree), '대기', ''
    ]);

    MailApp.sendEmail({
      to: NOTIFY_EMAIL,
      subject: `[DAINEDU 수강신청] ${p.student} · ${p.course}`,
      body:
        `새 수강 신청이 접수되었습니다.\n\n` +
        `수강생: ${p.student} (${p.studentType || '-'})\n` +
        `결제자: ${p.payer} / ${p.phone}\n` +
        `이메일: ${p.email || '-'}\n` +
        `희망 과정: ${p.course}\n` +
        `수업 방식: ${p.format}\n` +
        `희망 시작일: ${p.start || '-'}\n` +
        `현재 실력: ${p.level || '-'}\n` +
        `문의 사항: ${p.message || '-'}\n\n` +
        `시트에서 확인: ${SpreadsheetApp.getActiveSpreadsheet().getUrl()}\n\n` +
        `→ 결제선생 앱에서 ${p.phone} 번호로 청구서를 발송하세요.`
    });

    return reply_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

/** 처음 한 번 실행하면 시트와 머리글, 상태 드롭다운을 만들어 둡니다 (권한 승인용으로도 실행). */
function setup() {
  getSheet_();
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold').setBackground('#2F6FED').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 150);
    sh.setColumnWidth(7, 200);
    sh.setColumnWidth(11, 280);
    const statusCol = HEADERS.indexOf('청구 상태') + 1;
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build();
    sh.getRange(2, statusCol, 1000, 1).setDataValidation(rule);
    sh.getRange(2, 1, 1000, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  }
  return sh;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
