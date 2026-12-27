/**
 * RANSOMS 2027 겨울수련회 · "06. One Line (기대하는 말 한 줄)" 백엔드
 * 시트 탭 이름: Guestbook
 * 첫 행(헤더): id | name | message | pin | likes | createdAt | updatedAt
 *
 * 지원 요청
 * - GET  ?action=list
 * - POST { action: "create", name, message, pin }
 * - POST { action: "update", id, message, pin | adminKey }
 * - POST { action: "delete", id, pin | adminKey }
 * - POST { action: "like",   id, delta }   (delta: 1 또는 -1)
 */

const SHEET_NAME = 'Guestbook';
const HEADERS = ['id', 'name', 'message', 'pin', 'likes', 'createdAt', 'updatedAt'];

// 아래 ADMIN_KEY는 본인만 아는 영문+숫자 조합으로 반드시 변경하세요.
// (HTML 파일이나 채팅에는 절대 적지 않습니다.)
const ADMIN_KEY = 'CHANGE-ME-BEFORE-DEPLOY';
const PIN_SALT = 'ransoms-2027-salt';

const MAX_NAME = 12;
const MAX_MSG = 80;
const MAX_LIST = 300;

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'list';
    if (action !== 'list') {
      return json_({ ok: false, error: '지원하지 않는 요청이에요.' });
    }
    return json_({ ok: true, items: listItems_() });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    switch (body.action) {
      case 'create': return json_(createItem_(body));
      case 'update': return json_(updateItem_(body));
      case 'delete': return json_(deleteItem_(body));
      case 'like':   return json_(likeItem_(body));
      default:       return json_({ ok: false, error: '지원하지 않는 요청이에요.' });
    }
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- 핵심 동작 ---------- */

function listItems_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];

  const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return rows
    .filter(function (r) {
      return String(r[0]).trim() && String(r[2]).trim();
    })
    .map(function (r) {
      return {
        id: String(r[0]),
        name: String(r[1]),
        message: String(r[2]),
        likes: Math.max(0, Number(r[4]) || 0),
        createdAt: toIso_(r[5]),
        updatedAt: toIso_(r[6])
      };
    })
    .sort(function (a, b) {
      return String(b.createdAt).localeCompare(String(a.createdAt));
    })
    .slice(0, MAX_LIST);
}

function createItem_(b) {
  const name = clean_(b.name, MAX_NAME);
  const message = clean_(b.message, MAX_MSG);
  const pin = String(b.pin || '').trim();

  if (!name) return { ok: false, error: '이름을 적어 주세요.' };
  if (!message) return { ok: false, error: '기대하는 말 한 줄을 적어 주세요.' };
  if (!/^\d{4}$/.test(pin)) return { ok: false, error: '비밀번호는 숫자 4자리예요.' };

  const now = new Date().toISOString();
  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 12);

  sheet_().appendRow([
    id,
    safeCell_(name),
    safeCell_(message),
    hash_(pin),
    0,
    now,
    now
  ]);

  return {
    ok: true,
    item: {
      id: id,
      name: name,
      message: message,
      likes: 0,
      createdAt: now,
      updatedAt: now
    }
  };
}

function updateItem_(b) {
  const found = find_(b.id);
  if (!found) return { ok: false, error: '글을 찾을 수 없어요.' };
  if (!authorized_(found.row, b)) return { ok: false, error: '비밀번호가 일치하지 않아요.' };

  const message = clean_(b.message, MAX_MSG);
  if (!message) return { ok: false, error: '내용을 적어 주세요.' };

  const sh = sheet_();
  sh.getRange(found.index, 3).setValue(safeCell_(message));
  sh.getRange(found.index, 7).setValue(new Date().toISOString());
  return { ok: true };
}

function deleteItem_(b) {
  const found = find_(b.id);
  if (!found) return { ok: false, error: '이미 삭제된 글이에요.' };
  if (!authorized_(found.row, b)) return { ok: false, error: '비밀번호가 일치하지 않아요.' };

  sheet_().deleteRow(found.index);
  return { ok: true };
}

function likeItem_(b) {
  const found = find_(b.id);
  if (!found) return { ok: false, error: '글을 찾을 수 없어요.' };

  const delta = Number(b.delta) >= 0 ? 1 : -1;
  const current = Math.max(0, Number(found.row[4]) || 0);
  const next = Math.max(0, current + delta);

  sheet_().getRange(found.index, 5).setValue(next);
  return { ok: true, likes: next };
}

/* ---------- 도우미 ---------- */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);

  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function find_(id) {
  const targetId = String(id || '').trim();
  if (!targetId) return null;

  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return null;

  const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === targetId) {
      return { index: i + 2, row: rows[i] };
    }
  }
  return null;
}

function authorized_(row, b) {
  if (
    b.adminKey &&
    ADMIN_KEY !== 'CHANGE-ME-BEFORE-DEPLOY' &&
    String(b.adminKey) === ADMIN_KEY
  ) {
    return true;
  }
  const pin = String(b.pin || '').trim();
  if (!/^\d{4}$/.test(pin)) return false;

  const stored = String(row[3]);
  return stored === hash_(pin) || stored === pin;
}

function hash_(pin) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    PIN_SALT + pin,
    Utilities.Charset.UTF_8
  );
  return bytes.map(function (b) {
    return ('0' + (b & 0xff).toString(16)).slice(-2);
  }).join('');
}

function clean_(v, max) {
  return String(v == null ? '' : v)
    .replace(/[\u0000-\u0009\u000B-\u001F]/g, '')
    .trim()
    .slice(0, max);
}

function safeCell_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function toIso_(v) {
  if (v instanceof Date) return v.toISOString();
  return String(v || '');
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
