/**
 * 계약서류 일괄생성기 — 메일 발송 전용 서버 (학교 구글 계정용)
 * 이 스크립트는 메일 보내기만 합니다. 공급자·계약서 저장은 기존 서버(구글 시트)가 그대로 맡습니다.
 *
 * 설치 방법 (학교 계정 @scnu.ac.kr 로 로그인한 상태에서)
 *  1. script.google.com → 새 프로젝트 → 이 내용 전체를 붙여 넣고 저장
 *  2. 함수 목록에서 '권한확인' 을 골라 [실행] → 권한 허용(메일 보내기)
 *  3. 배포 → 새 배포 → 유형: 웹 앱 / 다음 사용자로 실행: 나 / 액세스 권한: 모든 사용자 → 배포
 *  4. 나온 웹 앱 주소(https://script.google.com/macros/s/.../exec)를 Claude에게 알려 주세요
 *
 * 메일은 이 스크립트를 배포한 학교 계정 주소로 나가고, 학교 메일 보낸편지함에도 남습니다.
 */
const APP_ID = 'contract-docs';

function 권한확인() {
  Logger.log('오늘 보낼 수 있는 메일: ' + MailApp.getRemainingDailyQuota() + '건, 보내는 계정: ' + Session.getEffectiveUser().getEmail());
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() {
  return out_({ ok: true, app: APP_ID, role: 'mail', from: Session.getEffectiveUser().getEmail(), quota: MailApp.getRemainingDailyQuota() });
}

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents || '{}');
    if (q.app !== APP_ID || q.action !== 'mail') throw new Error('잘못된 요청입니다');
    const ok = x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(x));
    const to = [].concat(q.to || []).map(String).filter(ok), cc = [].concat(q.cc || []).map(String).filter(ok);
    if (!to.length) throw new Error('받는 사람 이메일을 넣어 주세요');
    if (to.length + cc.length > 20) throw new Error('한 번에 20명까지 보낼 수 있습니다');
    if (MailApp.getRemainingDailyQuota() < to.length + cc.length) throw new Error('오늘 보낼 수 있는 메일 수를 넘었습니다. 내일 다시 보내 주세요');
    const atts = (q.attachments || []).slice(0, 20).map(a => Utilities.newBlob(Utilities.base64Decode(a.content), a.mimeType || 'application/octet-stream', a.filename));
    const opt = { name: String(q.fromName || '').slice(0, 80) || undefined, attachments: atts };
    if (cc.length) opt.cc = cc.join(',');
    if (ok(q.replyTo || '')) opt.replyTo = String(q.replyTo);
    MailApp.sendEmail(to.join(','), String(q.subject || '(제목 없음)'), String(q.body || ''), opt);
    return out_({ ok: true, from: Session.getEffectiveUser().getEmail(), quota: MailApp.getRemainingDailyQuota() });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}
