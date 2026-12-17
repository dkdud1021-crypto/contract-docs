/**
 * 계약서류 일괄생성기 — 메일 발송·회신 확인 전용 서버 (학교 구글 계정용)
 * 이 스크립트는 ① 앱에서 메일 보내기 ② 앱에서 보낸 메일에 회신이 왔는지 확인 ③ 회신 첨부파일 내려받기만 합니다.
 * 공급자·계약서 저장은 기존 서버(구글 시트)가 그대로 맡습니다.
 * 회신 확인은 '이 앱에서 보낸 메일의 대화'만 봅니다. 다른 메일은 읽지 않습니다.
 *
 * 설치·업데이트 방법 (학교 계정 @scnu.ac.kr 로 로그인한 상태에서)
 *  1. script.google.com → 이 프로젝트 → 내용 전체를 붙여 넣고 저장
 *  2. 함수 목록에서 '권한확인' 을 골라 [실행] → 권한 허용(Gmail 보내기·읽기)
 *  3. 처음: 배포 → 새 배포 → 웹 앱 / 다음 사용자로 실행: 나 / 액세스 권한: 모든 사용자
 *     업데이트: 배포 → 배포 관리 → 연필(수정) → 버전: 새 버전 → 배포  (주소는 그대로)
 */
const APP_ID = 'contract-docs';
const KEEP = 400; // 기억할 보낸 메일 수(오래된 것부터 지움)

function 권한확인() {
  Logger.log('보내는 계정: ' + Session.getEffectiveUser().getEmail() + ' / 오늘 보낼 수 있는 메일: ' + MailApp.getRemainingDailyQuota() + '건 / 받은편지함 안 읽음: ' + GmailApp.getInboxUnreadCount());
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
const P_ = () => PropertiesService.getScriptProperties();
function regAll_() {
  const all = P_().getProperties(), a = [];
  Object.keys(all).forEach(k => { if (k.indexOf('m_') === 0) { try { a.push(JSON.parse(all[k])); } catch (e) { } } });
  return a.sort((x, y) => y.at - x.at);
}
function regPrune_() {
  const a = regAll_();
  if (a.length > KEEP) a.slice(KEEP).forEach(r => P_().deleteProperty('m_' + r.id));
}
function me_() { return Session.getEffectiveUser().getEmail().toLowerCase(); }
function addr_(s) { const m = String(s || '').match(/<([^>]+)>/); return (m ? m[1] : String(s || '')).trim().toLowerCase(); }

function doGet() {
  return out_({ ok: true, app: APP_ID, role: 'mail', ver: 4, from: me_(), quota: MailApp.getRemainingDailyQuota() });
}

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents || '{}');
    if (q.app !== APP_ID) throw new Error('잘못된 요청입니다');
    if (q.action === 'mail') return out_(send_(q));
    if (q.action === 'sent') return out_(sent_(q));
    if (q.action === 'att') return out_(att_(q));
    if (q.action === 'probe') { const me = me_(); return out_({ ok: true, me, items: regAll_().slice(0, 5).map(r => ({ subject: r.subject, to: r.to, at: r.at, id: r.id, core: core_(r), msgs: probe_(r, me) })) }); }
    if (q.action === 'hide') { P_().deleteProperty('m_' + String(q.id || '')); return out_({ ok: true }); }
    throw new Error('알 수 없는 요청입니다');
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

/* 보내기: 보낸 메일의 대화(스레드)를 기억해 두었다가 회신을 확인합니다 */
function send_(q) {
  const ok = x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(x));
  const to = [].concat(q.to || []).map(String).filter(ok), cc = [].concat(q.cc || []).map(String).filter(ok);
  if (!to.length) throw new Error('받는 사람 이메일을 넣어 주세요');
  if (to.length + cc.length > 20) throw new Error('한 번에 20명까지 보낼 수 있습니다');
  if (MailApp.getRemainingDailyQuota() < to.length + cc.length) throw new Error('오늘 보낼 수 있는 메일 수를 넘었습니다. 내일 다시 보내 주세요');
  const atts = (q.attachments || []).slice(0, 20).map(a => Utilities.newBlob(Utilities.base64Decode(a.content), a.mimeType || 'application/octet-stream', a.filename));
  const opt = { attachments: atts };
  if (q.fromName) opt.name = String(q.fromName).slice(0, 80);
  if (cc.length) opt.cc = cc.join(',');
  if (ok(q.replyTo || '')) opt.replyTo = String(q.replyTo);
  const subject = String(q.subject || '(제목 없음)');
  const msg = GmailApp.createDraft(to.join(','), subject, String(q.body || ''), opt).send();
  const id = msg.getThread().getId();
  P_().setProperty('m_' + id, JSON.stringify({ id, at: Date.now(), to, cc, subject, sender: String(q.sender || ''), contract: String(q.contract || ''), stage: String(q.stage || ''), files: atts.map(b => b.getName()) }));
  regPrune_();
  return { ok: true, from: me_(), quota: MailApp.getRemainingDailyQuota(), id };
}

/* 회신 판단: 같은 대화이거나, 받는 사람이 보낸 메일 중 보낸 뒤에 온 것으로 제목에 계약명(또는 원래 제목)이 들어 있는 것 */
function core_(r) { return String(r.contract || r.subject || '').replace(/^\s*\[[^\]]*\]\s*/, '').replace(/[「」『』"'\s]/g, '').slice(0, 24); }
function isReply_(r, m, me) {
  const from = addr_(m.getFrom());
  if (from === me) return false;
  if (m.getThread().getId() === r.id) return true;
  if ((r.to || []).concat(r.cc || []).map(x => String(x).toLowerCase()).indexOf(from) < 0) return false;
  if (m.getDate().getTime() < r.at - 60000) return false;
  const c = core_(r), sj = String(m.getSubject() || '').replace(/[「」『』"'\s]/g, '');
  return !c || sj.indexOf(c) >= 0 || sj.indexOf(core_({ subject: r.subject })) >= 0;
}
function replyMsgs_(r, me) {
  const seen = {}, out = [];
  let th = null; try { th = GmailApp.getThreadById(r.id); } catch (e) { }
  if (th) th.getMessages().forEach(m => { if (isReply_(r, m, me)) { seen[m.getId()] = 1; out.push(m); } });
  const to = (r.to || []).filter(String);
  if (to.length) {
    const d = Utilities.formatDate(new Date(r.at - 86400000), 'Asia/Seoul', 'yyyy/MM/dd');
    try {
      GmailApp.search('from:(' + to.join(' OR ') + ') after:' + d + ' in:anywhere -in:trash', 0, 30).forEach(t => t.getMessages().forEach(m => { if (!seen[m.getId()] && isReply_(r, m, me)) { seen[m.getId()] = 1; out.push(m); } }));
    } catch (e) { }
  }
  return { th, msgs: out };
}
/* 점검용: 받는 사람과 주고받은 최근 메일(회신으로 판단하지 못한 것 포함) */
function probe_(r, me) {
  const to = (r.to || []).filter(String), out = [];
  if (!to.length) return out;
  const d = Utilities.formatDate(new Date(r.at - 86400000), 'Asia/Seoul', 'yyyy/MM/dd');
  try {
    GmailApp.search('(from:(' + to.join(' OR ') + ') OR to:(' + to.join(' OR ') + ')) after:' + d + ' in:anywhere', 0, 10).forEach(t => t.getMessages().forEach(m => out.push({ from: m.getFrom(), to: m.getTo(), subject: m.getSubject(), at: m.getDate().getTime(), thread: t.getId(), labels: t.getLabels().map(l => l.getName()), inInbox: t.isInInbox(), match: isReply_(r, m, me) })));
  } catch (e) { out.push({ error: String(e) }); }
  return out;
}

/* 회신 확인: 앱에서 보낸 메일마다 상대방이 보낸 회신을 모읍니다(같은 대화 + 받은편지함에서 제목이 맞는 메일) */
function sent_(q) {
  const lim = Math.min(+q.limit || 60, 150), me = me_(), list = regAll_().slice(0, lim), out = [];
  list.forEach(r => {
    const got = replyMsgs_(r, me), th = got.th;
    const o = Object.assign({}, r, { replies: [], gone: !th, url: 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(me) + '#all/' + r.id });
    {
      got.msgs.forEach(m => {
        o.replies.push({ url: 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(me) + '#all/' + m.getThread().getId(),
          mid: m.getId(), from: m.getFrom(), at: m.getDate().getTime(), unread: m.isUnread(), spam: m.isInSpam(),
          text: String(m.getPlainBody() || '').replace(/\r/g, '').split(/\n\s*(?:-----Original Message-----|-----원본 메시지-----|On .+wrote:|.+님이 작성:|.+작성:\s*$)/m)[0].trim().slice(0, 600),
          atts: m.getAttachments({ includeInlineImages: false }).map((a, i) => ({ i, name: a.getName(), size: a.getSize() }))
        });
      });
    }
    out.push(o);
  });
  return { ok: true, from: me, items: out };
}

/* 회신 첨부파일 내려받기: 앱에서 보낸 메일의 대화에 있는 것만 */
function att_(q) {
  const m = GmailApp.getMessageById(String(q.mid || ''));
  if (!m) throw new Error('메일을 찾을 수 없습니다');
  const me = me_(), ok = P_().getProperty('m_' + m.getThread().getId()) || regAll_().some(r => isReply_(r, m, me));
  if (!ok) throw new Error('이 앱에서 보낸 메일의 회신만 내려받을 수 있습니다');
  const a = m.getAttachments({ includeInlineImages: false })[+q.i || 0];
  if (!a) throw new Error('첨부파일이 없습니다');
  if (a.getSize() > 20 * 1024 * 1024) throw new Error('20MB가 넘는 파일은 Gmail에서 직접 내려받아 주세요');
  return { ok: true, name: a.getName(), mime: a.getContentType(), content: Utilities.base64Encode(a.getBytes()) };
}
