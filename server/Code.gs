/**
 * 계약서류 일괄생성기 — 공용 보관함 서버 (Google Apps Script 웹앱)
 * 시트 2개를 자동으로 만듭니다: '담당자'(이름·내선번호·권한·사용·등록일), '계약서'(저장된 계약서)
 * 사용자 등록: 각자 이름과 숫자 4자리 비밀번호를 직접 정해 등록합니다. 처음 등록한 사람이 '총괄관리자'가 됩니다.
 * 여러 명을 미리 넣을 때는 '담당자' 시트에 이름과 '처음 비밀번호'(숫자 4자리)만 적으면 됩니다.
 * 로그인하지 않아도 앱의 모든 작업은 됩니다. 로그인은 본인 계약서를 저장·불러오기 위한 것입니다.
 * 공급자(용역사) 목록은 '공급자' 시트에 저장되며 로그인 없이 모두 함께 씁니다.
 * 수정요청: 앱의 [수정요청] 메뉴로 화면 캡처와 메모를 남기면 '수정요청' 시트와 내 드라이브 '계약서류 수정요청 캡처' 폴더에 저장됩니다.
 * 날인 서류: 계약 현황에서 올린 날인본은 내 드라이브 '계약서류 날인본' 폴더와 '날인서류' 시트에 보관됩니다(로그인 필요).
 * 이메일 보내기: 앱에서 [보내기]를 누르면(로그인 없이도 가능) 이 웹앱을 배포한 계정의 Gmail로 발송되고, 회신은 기관 설정의 담당자 이메일로 갑니다. '메일 기록' 시트에 남습니다.
 * 배포: 배포 > 새 배포 > 웹 앱 / 다음 사용자로 실행: 나 / 액세스 권한: 모든 사용자
 */
const U_HEAD = ['이름', '처음 비밀번호(숫자 4자리)', '권한', '사용', '등록일', '비밀번호(암호화)', '로그인 토큰'];
const D_HEAD = ['ID', '담당자', '내선번호', '제목', '회계·사업단', '단계', '계약금액', '공급자', '수정일', '조각수', '데이터'];
const CHUNK = 45000;
const M_HEAD = ['보낸 때', '보낸 사람(담당자)', '받는 사람', '참조', '제목', '첨부 수'];
const S_HEAD = ['키', '상호', '대표자', '사업자등록번호', '전화번호', '주소', '계좌 수', '수정한 사람', '수정일', '데이터'];
function supKey_(o) { const b = String(o.vBiz || '').replace(/\D/g, ''); return b || String(o.vName || '').replace(/\s|주식회사|\(주\)|㈜|\(유\)|유한회사/g, '').toLowerCase(); }
/* 공급자 목록: 로그인 없이 모두 공유 */
function supplier_(q) {
  const s = sheet_('공급자', S_HEAD);
  if (q.action === 'supList') {
    const v = s.getDataRange().getValues().slice(1).filter(r => r[0]);
    return { ok: true, items: v.map(r => { let o = {}; try { o = JSON.parse(r[9] || '{}'); } catch (e) { } o._by = r[7]; o._at = r[8] instanceof Date ? r[8].getTime() : 0; return o; }) };
  }
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const v = s.getDataRange().getValues();
    if (q.action === 'supSave') {
      const o = q.item || {}; const k = supKey_(o); if (!k) throw new Error('상호나 사업자등록번호가 필요합니다');
      delete o._by; delete o._at;
      const row = [k, o.vName || '', o.vRep || '', o.vBiz || '', o.vTel || o.vMobile || '', o.vAddr || '', (o.vAccts || []).length, String(q.by || '(로그인 안 함)'), new Date(), JSON.stringify(o)];
      const i = v.findIndex((r, n) => n && r[0] === k);
      if (i > 0) s.getRange(i + 1, 1, 1, row.length).setValues([row]); else s.appendRow(row);
      return { ok: true, key: k, updated: i > 0 };
    }
    if (q.action === 'supDel') {
      const i = v.findIndex((r, n) => n && r[0] === String(q.key || ''));
      if (i > 0) s.deleteRow(i + 1);
      return { ok: true };
    }
  } finally { lock.releaseLock(); }
}

function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(name, head) {
  const b = book_();
  let s = b.getSheetByName(name);
  if (!s) { s = b.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function ext_(v) { const d = String(v == null ? '' : v).replace(/\D/g, ''); return d ? d.padStart(4, '0').slice(-4) : ''; }

function doGet() { return out_({ ok: true, app: 'contract-docs', time: new Date() }); }
function doPost(e) {
  try { return out_(route_(JSON.parse(e.postData.contents || '{}'))); }
  catch (err) { return out_({ ok: false, error: String(err && err.message || err) }); }
}

function users_() {
  const v = sheet_('담당자', U_HEAD).getDataRange().getValues().slice(1);
  return v.map((r, i) => ({ row: i + 2, name: String(r[0]).trim(), ext: ext_(r[1]), role: r[2] || '담당자', active: !(r[3] === false || r[3] === '아니오'), at: r[4], hash: String(r[5] || ''), tokens: String(r[6] || '').split(',').filter(String) }))
    .filter(u => u.name);
}
function hash_(name, pw) {
  const salt = PropertiesService.getScriptProperties().getProperty('PW_SALT') || (function () { const x = Utilities.getUuid(); PropertiesService.getScriptProperties().setProperty('PW_SALT', x); return x; })();
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + name + '|' + pw, Utilities.Charset.UTF_8));
}
function pwOk_(u, pw) { pw = String(pw || ''); return u.hash ? u.hash === hash_(u.name, pw) : (/^\d{4}$/.test(u.ext) && pw === u.ext); }
function setCell_(u, col, val) { sheet_('담당자', U_HEAD).getRange(u.row, col).setValue(val); }
function register_(q) {
  const name = String(q.name || '').trim(), pw = String(q.pw || '');
  if (!name) throw new Error('이름을 입력해 주세요');
  if (!/^\d{4}$/.test(pw)) throw new Error('비밀번호는 숫자 4자리로 정해 주세요');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const us = users_();
    if (us.some(x => x.name === name)) throw new Error('이미 등록된 이름입니다. 로그인을 누르거나, 같은 이름이 있으면 구분해서(예: 김아영B) 등록해 주세요');
    const t = Utilities.getUuid(), role = us.length ? '담당자' : '총괄관리자';
    sheet_('담당자', U_HEAD).appendRow([name, '', role, '예', new Date(), hash_(name, pw), t]);
    return { name, ext: '', role, token: t, initPw: false };
  } finally { lock.releaseLock(); }
}
function auth_(q) {
  const name = String(q.name || '').trim();
  if (!name) throw new Error('이름을 입력해 주세요');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const u = users_().find(x => x.name === name);
    if (!u) throw new Error('등록되지 않은 이름입니다. 먼저 [사용자 등록]을 해 주세요');
    if (q.token ? u.tokens.indexOf(String(q.token)) < 0 : !pwOk_(u, q.pw)) throw new Error(q.token ? '로그인이 만료되었습니다. 다시 로그인해 주세요' : '비밀번호가 맞지 않습니다');
    if (!u.active) throw new Error('사용이 중지된 사용자입니다');
    if (!q.token) { const t = Utilities.getUuid(); u.token = t; setCell_(u, 7, [t].concat(u.tokens).slice(0, 5).join(',')); }
    else u.token = String(q.token);
    return u;
  } finally { lock.releaseLock(); }
}

function docs_() {
  const s = sheet_('계약서', D_HEAD);
  return { s, v: s.getDataRange().getValues() };
}
function canEdit_(u, r) { return u.role === '총괄관리자' || r[1] === u.name; }

function mail_(q, who) {
      const ok = x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(x));
      const to = [].concat(q.to || []).map(String).filter(ok), cc = [].concat(q.cc || []).map(String).filter(ok);
      if (!to.length) throw new Error('받는 사람 이메일을 넣어 주세요');
      if (MailApp.getRemainingDailyQuota() < to.length + cc.length) throw new Error('오늘 보낼 수 있는 메일 수를 넘었습니다. 내일 다시 보내 주세요');
      const atts = (q.attachments || []).map(a => Utilities.newBlob(Utilities.base64Decode(a.content), a.mimeType || 'application/octet-stream', a.filename));
      const opt = { name: String(q.fromName || who).slice(0, 80), attachments: atts };
      if (cc.length) opt.cc = cc.join(',');
      if (ok(q.replyTo || '')) opt.replyTo = String(q.replyTo);
      MailApp.sendEmail(to.join(','), String(q.subject || '(제목 없음)'), String(q.body || ''), opt);
      sheet_('메일 기록', M_HEAD).appendRow([new Date(), who, to.join(', '), cc.join(', '), String(q.subject || ''), atts.length]);
      return { ok: true, quota: MailApp.getRemainingDailyQuota() };
}

/* 수정요청: 화면 캡처 + 메모. 원본 이미지는 내 드라이브 '계약서류 수정요청 캡처' 폴더, 목록은 '수정요청' 시트 */
const F_HEAD = ['번호', '접수일', '요청자', '화면', '버전', '요청 내용', '상태', '처리 메모', '원본 이미지', '미리보기(자동)'];
function fbFolder_() {
  const p = PropertiesService.getScriptProperties(); let id = p.getProperty('FB_FOLDER'), f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
  if (!f) { f = DriveApp.createFolder('계약서류 수정요청 캡처'); p.setProperty('FB_FOLDER', f.getId()); }
  return f;
}
function feedback_(q) {
  const s = sheet_('수정요청', F_HEAD);
  if (q.action === 'fbList') {
    const v = s.getDataRange().getValues().slice(1).filter(r => r[0]);
    return { ok: true, items: v.reverse().slice(0, 150).map(r => ({ no: r[0], at: r[1] instanceof Date ? r[1].getTime() : 0, by: r[2], page: r[3], ver: r[4], memo: r[5], status: r[6] || '접수', reply: r[7], url: r[8], thumb: r[9] })) };
  }
  if (q.action === 'fbSave') {
    const memo = String(q.memo || '').trim(); if (!memo && !q.img) throw new Error('요청 내용을 적어 주세요');
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const v = s.getDataRange().getValues(); const no = v.slice(1).reduce((a, r) => Math.max(a, +r[0] || 0), 0) + 1;
      let url = '';
      if (q.img) { const b = Utilities.newBlob(Utilities.base64Decode(q.img), 'image/jpeg', '수정요청_' + no + '.jpg'); url = fbFolder_().createFile(b).getUrl(); }
      const th = String(q.thumb || ''); 
      s.appendRow([no, new Date(), String(q.by || '(이름 없음)').slice(0, 40), String(q.page || '').slice(0, 200), String(q.ver || ''), memo.slice(0, 5000), '접수', '', url, th.length < 49000 ? th : '']);
      return { ok: true, no };
    } finally { lock.releaseLock(); }
  }
}

/* 날인 서류 보관: 내 드라이브 '계약서류 날인본' 폴더 + '날인서류' 시트 */
const G_HEAD = ['키', '계약명', '단계', '서류', '파일명', '파일ID', '크기', '올린 사람', '올린 때'];
function sigFolder_() {
  const p = PropertiesService.getScriptProperties(); let id = p.getProperty('SIG_FOLDER'), f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
  if (!f) { f = DriveApp.createFolder('계약서류 날인본'); p.setProperty('SIG_FOLDER', f.getId()); }
  return f;
}
function sig_(q, u, admin) {
  const s = sheet_('날인서류', G_HEAD);
  const rows = () => s.getDataRange().getValues();
  const item = r => ({ key: r[0], name: r[1], stage: r[2], doc: r[3], file: r[4], id: r[5], size: +r[6] || 0, by: r[7], at: r[8] instanceof Date ? Utilities.formatDate(r[8], 'Asia/Seoul', 'yyyy.MM.dd HH:mm') : r[8] });
  if (q.action === 'sigList') {
    const keys = [].concat(q.keys || q.key || []).map(String);
    return { ok: true, items: rows().slice(1).filter(r => r[0] && keys.indexOf(String(r[0])) >= 0).map(item) };
  }
  if (q.action === 'sigUp') {
    if (!q.content) throw new Error('파일이 비어 있습니다');
    const b = Utilities.newBlob(Utilities.base64Decode(q.content), q.mime || 'application/octet-stream', String(q.file || '날인서류'));
    const f = sigFolder_().createFile(b);
    f.setDescription(`${q.cname || ''} / ${q.stage || ''} / ${q.doc || ''}`);
    const r = [String(q.key), String(q.cname || ''), String(q.stage || ''), String(q.doc || '기타'), f.getName(), f.getId(), b.getBytes().length, u.name, new Date()];
    s.appendRow(r); return { ok: true, item: item(r) };
  }
  const v = rows(), i = v.findIndex((r, n) => n && r[5] === q.id);
  if (i < 0) throw new Error('파일을 찾을 수 없습니다');
  if (q.action === 'sigGet') {
    const f = DriveApp.getFileById(q.id), b = f.getBlob();
    if (b.getBytes().length > 25 * 1024 * 1024) throw new Error('25MB가 넘는 파일은 드라이브에서 직접 열어 주세요');
    return { ok: true, name: f.getName(), mime: b.getContentType(), content: Utilities.base64Encode(b.getBytes()) };
  }
  if (q.action === 'sigSet') { s.getRange(i + 1, 4).setValue(String(q.doc || '기타')); return { ok: true }; }
  if (q.action === 'sigDel') {
    if (!admin && v[i][7] !== u.name) throw new Error('본인이 올린 파일만 지울 수 있습니다');
    try { DriveApp.getFileById(q.id).setTrashed(true); } catch (e) { }
    s.deleteRow(i + 1); return { ok: true };
  }
  throw new Error('알 수 없는 요청입니다');
}

function route_(q) {
  if (/^sup/.test(q.action || '')) return supplier_(q);
  if (q.action === 'fbList' || q.action === 'fbSave') return feedback_(q);
  if (q.action === 'mailLog') { sheet_('메일 기록', M_HEAD).appendRow([new Date(), String(q.sender || '(로그인 안 함)') + ' · ' + String(q.via || '학교 계정'), [].concat(q.to || []).join(', '), [].concat(q.cc || []).join(', '), String(q.subject || ''), +q.n || 0]); return { ok: true }; }
  if (q.action === 'mail') { let who = String(q.sender || '(로그인 안 함)'); if (q.token) { try { who = auth_(q).name; } catch (e) { } } return mail_(q, who); }
  if (q.action === 'register') return { ok: true, user: register_(q) };
  const u = auth_(q), admin = u.role === '총괄관리자';
  const me = { name: u.name, ext: u.ext, role: u.role, token: u.token, initPw: !u.hash };
  switch (q.action) {
    case 'login': return { ok: true, user: me };

    case 'changePw': {
      const np = String(q.newPw || '');
      if (!pwOk_(u, q.oldPw)) throw new Error('현재 비밀번호가 맞지 않습니다');
      if (!/^\d{4}$/.test(np)) throw new Error('새 비밀번호는 숫자 4자리로 정해 주세요');
      setCell_(u, 6, hash_(u.name, np)); setCell_(u, 7, u.token);
      return { ok: true, user: Object.assign(me, { initPw: false }) };
    }

    case 'logout': setCell_(u, 7, u.tokens.filter(t => t !== u.token).join(',')); return { ok: true };

    case 'list': {
      const { v } = docs_();
      const items = v.slice(1).filter(r => r[0] && ((admin && q.all) || r[1] === u.name))
        .map(r => {
          const o = { id: r[0], owner: r[1], ext: ext_(r[2]), title: r[3], unit: r[4], stage: r[5], amt: r[6], vendor: r[7], at: r[8] instanceof Date ? Utilities.formatDate(r[8], 'Asia/Seoul', 'yyyy.MM.dd HH:mm') : r[8] };
          if (q.meta) { try { const f = (JSON.parse(r.slice(10, 10 + (+r[9] || 1)).join('')).S || {}).f || {}; o.meta = { cStart: f.cStart || '', cEnd: f.cEnd || '', amt: +f.cAmt || 0, advRate: f.advRate || '', advPaid: f.advPaid || '', doneDate: f.doneDate || '', cDate: f.cDate || '' }; } catch (e) { } }
          return o;
        });
      items.sort((a, b) => String(b.at).localeCompare(String(a.at)));
      return { ok: true, user: me, items };
    }

    case 'load': {
      const { v } = docs_();
      const r = v.find((x, i) => i && x[0] === q.id);
      if (!r) throw new Error('저장된 계약서를 찾을 수 없습니다');
      if (!canEdit_(u, r)) throw new Error('본인이 저장한 계약서만 열 수 있습니다');
      const n = Number(r[9]) || 1; let data = '';
      for (let i = 0; i < n; i++) data += String(r[10 + i] || '');
      return { ok: true, id: r[0], data };
    }

    case 'save': {
      const data = String(q.data || ''); if (!data) throw new Error('저장할 내용이 없습니다');
      const parts = []; for (let i = 0; i < data.length; i += CHUNK) parts.push(data.slice(i, i + CHUNK));
      const lock = LockService.getScriptLock(); lock.waitLock(10000);
      try {
        const { s, v } = docs_();
        let rowIdx = q.id ? v.findIndex((x, i) => i && x[0] === q.id) : -1;
        if (rowIdx > 0 && !canEdit_(u, v[rowIdx])) rowIdx = -1;
        const id = rowIdx > 0 ? v[rowIdx][0] : Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyMMddHHmmss') + '-' + Utilities.getUuid().slice(0, 4);
        const owner = rowIdx > 0 ? [v[rowIdx][1], ''] : [u.name, ''];
        const row = [id, owner[0], owner[1], q.title || '', q.unit || '', q.stage || '', q.amt || '', q.vendor || '', new Date(), parts.length].concat(parts);
        if (rowIdx > 0) { s.getRange(rowIdx + 1, 1, 1, s.getLastColumn()).clearContent(); s.getRange(rowIdx + 1, 1, 1, row.length).setValues([row]); }
        else s.appendRow(row);
        return { ok: true, id, updated: rowIdx > 0 };
      } finally { lock.releaseLock(); }
    }

    case 'delete': {
      const lock = LockService.getScriptLock(); lock.waitLock(10000);
      try {
        const { s, v } = docs_();
        const i = v.findIndex((x, k) => k && x[0] === q.id);
        if (i < 1) throw new Error('저장된 계약서를 찾을 수 없습니다');
        if (!canEdit_(u, v[i])) throw new Error('본인이 저장한 계약서만 지울 수 있습니다');
        s.deleteRow(i + 1); return { ok: true };
      } finally { lock.releaseLock(); }
    }

    /* ---- 총괄관리자 전용 ---- */
    case 'users':
      if (!admin) throw new Error('총괄관리자만 할 수 있습니다');
      return { ok: true, users: users_().map(x => ({ name: x.name, ext: x.ext, role: x.role, active: x.active, initPw: !x.hash })) };

    case 'addUser': case 'addUsers': {
      if (!admin) throw new Error('총괄관리자만 할 수 있습니다');
      const list = q.action === 'addUsers' ? (q.rows || []) : [{ nname: q.nname, next: q.next, nrole: q.nrole }];
      const lock = LockService.getScriptLock(); lock.waitLock(10000);
      try {
        const us = users_(), add = [], skip = [];
        list.forEach(r => {
          const nn = String(r.nname || '').trim(), ne = String(r.next || '').replace(/\D/g, '');
          if (!nn || !/^\d{4}$/.test(ne)) { skip.push(nn || '(빈 이름)'); return; }
          if (us.concat(add.map(a => ({ name: a[0] }))).some(x => x.name === nn)) { skip.push(nn); return; }
          add.push([nn, "'" + ne, r.nrole === '총괄관리자' ? '총괄관리자' : '담당자', '예', new Date(), '', '']);
        });
        if (add.length) { const s = sheet_('담당자', U_HEAD); s.getRange(s.getLastRow() + 1, 1, add.length, add[0].length).setValues(add); }
        if (q.action === 'addUser' && !add.length) throw new Error('이미 등록된 이름이거나 처음 비밀번호(숫자 4자리)가 올바르지 않습니다');
        return { ok: true, added: add.length, skipped: skip };
      } finally { lock.releaseLock(); }
    }

    case 'sigList': case 'sigUp': case 'sigGet': case 'sigSet': case 'sigDel': return sig_(q, u, admin);

    case 'fbSet': {
      if (!admin) throw new Error('총괄관리자만 상태를 바꿀 수 있습니다');
      const fs = sheet_('수정요청', F_HEAD), v = fs.getDataRange().getValues();
      const i = v.findIndex((r, n) => n && +r[0] === +q.no); if (i < 0) throw new Error('요청을 찾을 수 없습니다');
      if (q.status) fs.getRange(i + 1, 7).setValue(String(q.status));
      if (q.reply != null) fs.getRange(i + 1, 8).setValue(String(q.reply));
      if (q.del) fs.deleteRow(i + 1);
      return { ok: true };
    }

    case 'setUser': {
      if (!admin) throw new Error('총괄관리자만 할 수 있습니다');
      const t = users_().find(x => x.name === q.tname);
      if (!t) throw new Error('담당자를 찾을 수 없습니다');
      if (t.name === u.name && (q.del || q.active === false || q.role === '담당자')) throw new Error('본인 계정의 관리자 권한·사용은 바꿀 수 없습니다');
      const s = sheet_('담당자', U_HEAD);
      if (q.del) { s.deleteRow(t.row); return { ok: true }; }
      if (q.resetPw) { s.getRange(t.row, 2).setValue("'0000"); s.getRange(t.row, 6, 1, 2).setValues([['', '']]); return { ok: true }; }
      if (q.role) s.getRange(t.row, 3).setValue(q.role === '총괄관리자' ? '총괄관리자' : '담당자');
      if (typeof q.active === 'boolean') s.getRange(t.row, 4).setValue(q.active ? '예' : '아니오');
      return { ok: true };
    }

  }
  throw new Error('알 수 없는 요청입니다');
}
