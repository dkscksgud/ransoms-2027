/**
 * RANSOMS 2027 겨울수련회 · "06. One Line (기대하는 말 한 줄)" 백엔드
 * 시트 탭 이름: Guestbook
 * 첫 행(헤더, 9열): id | name | message | pin | likes | createdAt | updatedAt | parentId | isPinned
 *
 * 지원 요청
 * - GET  ?action=list
 * - POST { action: "create", name, message, pin, parentId?, adminKey? }
 * - POST { action: "update", id, message, pin | adminKey }
 * - POST { action: "delete", id, pin | adminKey }
 * - POST { action: "like",   id, delta }   (delta: 1 또는 -1)
 * - POST { action: "pin",    id, pinned, adminKey }
 */

const SHEET_NAME = 'Guestbook';
const HEADERS = ['id', 'name', 'message', 'pin', 'likes', 'createdAt', 'updatedAt', 'parentId', 'isPinned'];

// 아래 ADMIN_KEY는 본인만 아는 영문+숫자 조합으로 반드시 변경하세요.
// (HTML 파일이나 채팅에는 절대 적지 않습니다.)
const ADMIN_KEY = 'CHANGE-ME-BEFORE-DEPLOY';
const PIN_SALT = 'ransoms-2027-salt';

const MAX_NAME = 12;
const MAX_MSG = 80;
const MAX_LIST = 300;

const BAD_WORD_ERROR = '서로를 축복하는 따뜻한 표현으로 작성해 주세요.';
const DUP_NAME_ERROR = '이미 사용 중인 이름(닉네임)이에요. 본인이 쓰던 비밀번호를 입력하거나 다른 이름을 사용해 주세요.';

const BAD_WORD_TERMS = [
  '씨발', '시발', '씨빨', '시빨', '씨바', '시바', '씨팔', '시팔', 'ㅆㅂ', 'ㅅㅂ', 'ㅆㅃ', 'ㅅㅃ',
  '개새끼', '개세끼', '개색기', '개새기', '개자식', '개년', '개놈', '개소리', 'ㄱㅅㄲ',
  '병신', '빙신', 'ㅂㅅ', 'ㅂㅆ',
  '지랄', 'ㅈㄹ', 'ㅈㄴ', '존나', '졸라', '존니',
  '미친년', '미친놈', '미친새끼', '미친', 'ㅁㅊ',
  '닥쳐', '꺼져', '뒤져', '뒤질', '디져', '죽어라', '죽어버려', '자살',
  '느금마', 'ㄴㄱㅁ', '느그애미', '느그아비', '니애미', '니애비', '엠창', '애미', '애비', '호로', '패드립',
  '섹스', 'ㅅㅅ', '보지', '자지', '창녀', '걸레', '따먹', '강간', '변태', '야동',
  '쓰레기새끼', '장애인', '병자', '찐따', '한남', '한녀', '김치녀', '틀딱', '급식충', '맘충', '일베', '메갈',
  'fuck', 'shit', 'bitch', 'asshole', 'bastard', 'dick', 'pussy', 'cunt', 'nigger', 'faggot', 'retard'
];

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
      case 'pin':    return json_(pinItem_(body));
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
        updatedAt: toIso_(r[6]),
        parentId: String(r[7] || '').trim(),
        isPinned: toBool_(r[8])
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
  const parentId = String(b.parentId || '').trim();
  const admin = isAdmin_(b);

  if (!name) return { ok: false, error: '이름을 적어 주세요.' };
  if (!message) return { ok: false, error: '기대하는 말 한 줄을 적어 주세요.' };
  if (!/^\d{4}$/.test(pin)) return { ok: false, error: '비밀번호는 숫자 4자리예요.' };

  if (hasBadWord_(name) || hasBadWord_(message)) {
    return { ok: false, error: BAD_WORD_ERROR };
  }

  const sh = sheet_();

  if (parentId) {
    const parent = find_(parentId);
    if (!parent) return { ok: false, error: '답글을 달 원글을 찾을 수 없어요.' };
    if (String(parent.row[7] || '').trim()) {
      return { ok: false, error: '답글에는 다시 답글을 달 수 없어요.' };
    }
  }

  if (!admin && !checkNicknameAvailable_(sh, name, pin)) {
    return { ok: false, error: DUP_NAME_ERROR };
  }

  const now = new Date().toISOString();
  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 12);

  sh.appendRow([
    id,
    safeCell_(name),
    safeCell_(message),
    hash_(pin),
    0,
    now,
    now,
    parentId,
    false
  ]);

  return {
    ok: true,
    item: {
      id: id,
      name: name,
      message: message,
      likes: 0,
      createdAt: now,
      updatedAt: now,
      parentId: parentId,
      isPinned: false
    }
  };
}

function updateItem_(b) {
  const found = find_(b.id);
  if (!found) return { ok: false, error: '글을 찾을 수 없어요.' };
  if (!authorized_(found.row, b)) return { ok: false, error: '비밀번호가 일치하지 않아요.' };

  const message = clean_(b.message, MAX_MSG);
  if (!message) return { ok: false, error: '내용을 적어 주세요.' };
  if (hasBadWord_(message)) {
    return { ok: false, error: BAD_WORD_ERROR };
  }

  const sh = sheet_();
  sh.getRange(found.index, 3).setValue(safeCell_(message));
  sh.getRange(found.index, 7).setValue(new Date().toISOString());
  return { ok: true };
}

function deleteItem_(b) {
  const found = find_(b.id);
  if (!found) return { ok: false, error: '이미 삭제된 글이에요.' };
  if (!authorized_(found.row, b)) return { ok: false, error: '비밀번호가 일치하지 않아요.' };

  const sh = sheet_();
  const targetId = String(found.row[0]);
  const last = sh.getLastRow();
  const rowsToDelete = [found.index];

  if (last >= 2) {
    const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
    for (let i = 0; i < rows.length; i++) {
      const rowNum = i + 2;
      if (rowNum !== found.index && String(rows[i][7] || '').trim() === targetId) {
        rowsToDelete.push(rowNum);
      }
    }
  }

  rowsToDelete.sort(function (a, b) { return b - a; });
  for (let i = 0; i < rowsToDelete.length; i++) {
    sh.deleteRow(rowsToDelete[i]);
  }
  return { ok: true, deletedCount: rowsToDelete.length };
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

function pinItem_(b) {
  if (!isAdmin_(b)) return { ok: false, error: '관리자 권한이 필요해요.' };

  const found = find_(b.id);
  if (!found) return { ok: false, error: '글을 찾을 수 없어요.' };
  if (String(found.row[7] || '').trim()) {
    return { ok: false, error: '답글은 고정할 수 없어요.' };
  }

  const nextPinned = toBool_(b.pinned);
  sheet_().getRange(found.index, 9).setValue(nextPinned);
  return { ok: true, id: String(found.row[0]), isPinned: nextPinned };
}

/* ---------- 도우미 ---------- */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);

  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    return sh;
  }

  const headerRange = sh.getRange(1, 1, 1, HEADERS.length);
  const existingHeaders = headerRange.getValues()[0];
  let needsHeaderUpdate = false;
  for (let i = 0; i < HEADERS.length; i++) {
    if (String(existingHeaders[i] || '').trim() !== HEADERS[i]) {
      needsHeaderUpdate = true;
      break;
    }
  }
  if (needsHeaderUpdate) {
    headerRange.setValues([HEADERS]);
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

function checkNicknameAvailable_(sh, name, pin) {
  const last = sh.getLastRow();
  if (last < 2) return true;

  const normTarget = String(name || '').trim().toLowerCase();
  const pinHash = hash_(pin);
  const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();

  let nicknameExists = false;
  for (let i = 0; i < rows.length; i++) {
    const rowId = String(rows[i][0] || '').trim();
    if (!rowId) continue;
    const existingName = String(rows[i][1] || '').trim().toLowerCase();
    if (existingName === normTarget) {
      nicknameExists = true;
      const storedPin = String(rows[i][3] || '');
      if (storedPin === pinHash || storedPin === pin) {
        return true;
      }
    }
  }
  return !nicknameExists;
}

function normalizeForFilter_(text) {
  return String(text || '')
    .toLowerCase()
    .replace(/[\s\u200B-\u200D\uFEFF]+/g, '')
    .replace(/[0-9!@#$%^&*()_+\-=\[\]{};':"\\|,.<>\/?`~·•★☆♥♡※]/g, '')
    .replace(/(.)\1{2,}/g, '$1$1');
}

function hasBadWord_(text) {
  const raw = normalizeForFilter_(text);
  if (!raw) return false;
  const collapsed = raw.replace(/(.)\1+/g, '$1');
  for (let i = 0; i < BAD_WORD_TERMS.length; i++) {
    const term = normalizeForFilter_(BAD_WORD_TERMS[i]);
    if (!term) continue;
    const termCollapsed = term.replace(/(.)\1+/g, '$1');
    if (raw.indexOf(term) !== -1 || collapsed.indexOf(termCollapsed) !== -1) {
      return true;
    }
  }
  return false;
}

function getAdminKey_() {
  try {
    const prop = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
    if (prop && String(prop).trim()) return String(prop).trim();
  } catch (x) {}
  return ADMIN_KEY;
}

function isAdmin_(b) {
  const key = getAdminKey_();
  return Boolean(
    b &&
    b.adminKey &&
    key !== 'CHANGE-ME-BEFORE-DEPLOY' &&
    String(b.adminKey) === key
  );
}

function authorized_(row, b) {
  if (isAdmin_(b)) return true;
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

function toBool_(v) {
  return v === true || String(v).trim().toUpperCase() === 'TRUE' || v === 1;
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
