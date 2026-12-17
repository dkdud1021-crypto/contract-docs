/**
 * 계약서류 일괄생성기 — 공용 보관함 서버 (Google Apps Script 웹앱)
 * 시트 2개를 자동으로 만듭니다: '담당자'(이름·내선번호·권한·사용·등록일), '계약서'(저장된 계약서)
 * 첫 로그인한 사람이 '총괄관리자'가 됩니다. 이후 담당자는 총괄관리자가 앱에서 추가합니다.
 * 배포: 배포 > 새 배포 > 웹 앱 / 다음 사용자로 실행: 나 / 액세스 권한: 모든 사용자
 */
const U_HEAD = ['이름', '내선번호', '권한', '사용', '등록일'];
const D_HEAD = ['ID', '담당자', '내선번호', '제목', '회계·사업단', '단계', '계약금액', '공급자', '수정일', '조각수', '데이터'];
const CHUNK = 45000;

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
function ext_(v) { return String(v == null ? '' : v).replace(/\D/g, '').padStart(4, '0').slice(-4); }

function doGet() { return out_({ ok: true, app: 'contract-docs', time: new Date() }); }
function doPost(e) {
  try { return out_(route_(JSON.parse(e.postData.contents || '{}'))); }
  catch (err) { return out_({ ok: false, error: String(err && err.message || err) }); }
}

function users_() {
  const v = sheet_('담당자', U_HEAD).getDataRange().getValues().slice(1);
  return v.map((r, i) => ({ row: i + 2, name: String(r[0]).trim(), ext: ext_(r[1]), role: r[2] || '담당자', active: !(r[3] === false || r[3] === '아니오'), at: r[4] }))
    .filter(u => u.name);
}
function auth_(q) {
  const name = String(q.name || '').trim(), ext = ext_(q.ext);
  if (!name || !/^\d{4}$/.test(String(q.ext || ''))) throw new Error('이름과 내선번호 4자리를 입력해 주세요');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const us = users_();
    if (!us.length) { sheet_('담당자', U_HEAD).appendRow([name, "'" + ext, '총괄관리자', '예', new Date()]); return users_()[0]; }
    const u = us.find(x => x.name === name && x.ext === ext);
    if (!u) throw new Error('등록되지 않은 담당자이거나 내선번호가 다릅니다. 총괄관리자에게 등록을 요청하세요');
    if (!u.active) throw new Error('사용이 중지된 담당자입니다');
    return u;
  } finally { lock.releaseLock(); }
}

function docs_() {
  const s = sheet_('계약서', D_HEAD);
  return { s, v: s.getDataRange().getValues() };
}
function canEdit_(u, r) { return u.role === '총괄관리자' || (r[1] === u.name && ext_(r[2]) === u.ext); }

function route_(q) {
  const u = auth_(q), admin = u.role === '총괄관리자';
  const me = { name: u.name, ext: u.ext, role: u.role };
  switch (q.action) {
    case 'login': return { ok: true, user: me };

    case 'list': {
      const { v } = docs_();
      const items = v.slice(1).filter(r => r[0] && ((admin && q.all) || (r[1] === u.name && ext_(r[2]) === u.ext)))
        .map(r => ({ id: r[0], owner: r[1], ext: ext_(r[2]), title: r[3], unit: r[4], stage: r[5], amt: r[6], vendor: r[7], at: r[8] instanceof Date ? Utilities.formatDate(r[8], 'Asia/Seoul', 'yyyy.MM.dd HH:mm') : r[8] }));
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
        const owner = rowIdx > 0 ? [v[rowIdx][1], "'" + ext_(v[rowIdx][2])] : [u.name, "'" + u.ext];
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
      return { ok: true, users: users_().map(x => ({ name: x.name, ext: x.ext, role: x.role, active: x.active })) };

    case 'addUser': {
      if (!admin) throw new Error('총괄관리자만 할 수 있습니다');
      const nn = String(q.nname || '').trim(), ne = String(q.next || '');
      if (!nn || !/^\d{4}$/.test(ne)) throw new Error('이름과 내선번호 4자리를 입력해 주세요');
      if (users_().some(x => x.name === nn && x.ext === ne)) throw new Error('이미 등록된 담당자입니다');
      sheet_('담당자', U_HEAD).appendRow([nn, "'" + ne, q.nrole === '총괄관리자' ? '총괄관리자' : '담당자', '예', new Date()]);
      return { ok: true };
    }

    case 'setUser': {
      if (!admin) throw new Error('총괄관리자만 할 수 있습니다');
      const t = users_().find(x => x.name === q.tname && x.ext === ext_(q.text));
      if (!t) throw new Error('담당자를 찾을 수 없습니다');
      if (t.name === u.name && t.ext === u.ext && (q.del || q.active === false || q.role === '담당자')) throw new Error('본인 계정의 관리자 권한은 바꿀 수 없습니다');
      const s = sheet_('담당자', U_HEAD);
      if (q.del) { s.deleteRow(t.row); return { ok: true }; }
      if (q.role) s.getRange(t.row, 3).setValue(q.role === '총괄관리자' ? '총괄관리자' : '담당자');
      if (typeof q.active === 'boolean') s.getRange(t.row, 4).setValue(q.active ? '예' : '아니오');
      return { ok: true };
    }
  }
  throw new Error('알 수 없는 요청입니다');
}
