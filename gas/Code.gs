/**
 * Re:제로부터 시작하는 이세계 맨몸수련 — Google Apps Script 백엔드
 *
 * 기능:
 * - 이름 + 숫자 4자리 비밀번호로 회원가입 / 로그인
 * - 사용자별 운동 기록(cleared), 마나(aura), 돌파 시련 수(stage) Google Drive(스프레드시트) 저장
 * - 왕선 후보 랭킹 조회
 * - 관리자 패널 설정(종목 편집/추가) 전체 동기화
 *
 * 사용 방법:
 * 1. Google Drive에서 새 스프레드시트를 만들고 [확장 프로그램 > Apps Script]에 이 코드를 붙여넣거나,
 *    https://script.google.com 에서 새 프로젝트를 만들어 이 코드를 붙여넣으세요.
 *    (독립 실행형 스크립트인 경우 첫 실행 시 Google Drive에 '이세계_맨몸수련_데이터' 시트가 자동 생성됩니다.)
 * 2. 상단 [배포 > 새 배포 > 유형: 웹 앱] 선택
 *    - 다음 사용자 권한으로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 3. 배포 후 발급된 웹 앱 URL(https://script.google.com/macros/s/.../exec)을
 *    index.html의 GAS_URL에 붙여넣고 GitHub Pages에 올리면 끝!
 */

const ADMIN_HASH = '9190e02d5043b7025dde092c8f8746b7631ea9defb929e96a408089ad36119b5';
const ADMIN_ACCOUNT_HASHES = [
  'a1c9f8124abb5973cf6d97d66712e3cdf6355fb2d3b159ddbaa8a9b54866cb23',
  '9e1a8e74cdd30cd31ee839bf36634d9ddbfb7184c4e7f0377f88b622d30b278b'
];
const ADMIN_NAMES = ['ㅇㅁㅈ', 'ㅇㅅㅈ'];
const DEFAULT_DB_NAME = '이세계_맨몸수련_데이터';
const USERS_SHEET = 'users';
const CONFIG_SHEET = 'config';

/**
 * 최초 1회 실행해서 스프레드시트 생성 및 URL 확인용 (선택 사항)
 */
function initDatabase() {
  const ss = getDbSpreadsheet_();
  getUsersSheet_(ss);
  getConfigSheet_(ss);
  Logger.log('데이터베이스 스프레드시트 준비 완료: ' + ss.getUrl());
  return ss.getUrl();
}

function doGet(e) {
  return jsonOut_({
    ok: true,
    service: 'calisthenics-quest-gas',
    message: '이세계 맨몸수련 Google Apps Script 서버가 정상 작동 중입니다.'
  });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = String(req.action || '');

    switch (action) {
      case 'register':
        return jsonOut_(handleRegister_(req));
      case 'login':
        return jsonOut_(handleLogin_(req));
      case 'sync':
        return jsonOut_(handleSync_(req));
      case 'ranking':
        return jsonOut_(handleRanking_());
      case 'get_config':
        return jsonOut_(handleGetConfig_());
      case 'save_config':
        return jsonOut_(handleSaveConfig_(req));
      default:
        return jsonOut_({ ok: false, error: 'UNKNOWN_ACTION', message: '알 수 없는 요청입니다.' });
    }
  } catch (err) {
    return jsonOut_({
      ok: false,
      error: 'SERVER_ERROR',
      message: '서버 처리 중 오류가 발생했습니다: ' + (err && err.message ? err.message : String(err))
    });
  }
}

// ===== 액션 핸들러 =====

function handleRegister_(req) {
  const name = normalizeName_(req.name);
  const pin = normalizePin_(req.pin);
  if (!name) {
    return { ok: false, error: 'INVALID_NAME', message: '이름은 1~12자로 입력하세요.' };
  }
  if (!pin) {
    return { ok: false, error: 'INVALID_PIN', message: '비밀번호는 숫자 4자리로 입력하세요.' };
  }

  return withLock_(function () {
    const ss = getDbSpreadsheet_();
    const sh = getUsersSheet_(ss);
    const found = findUserRow_(sh, name);
    if (found) {
      return {
        ok: false,
        error: 'ALREADY_EXISTS',
        message: '이미 등록된 이름입니다. 기존 계정으로 로그인하거나 다른 이름을 입력하세요.'
      };
    }

    const now = new Date().toISOString();
    const pinHash = hashPin_(name, pin);
    const cleared = sanitizeCleared_(req.cleared);
    const aura = Math.max(0, Math.round(Number(req.aura) || 0));
    const stage = Object.keys(cleared).length;

    sh.appendRow([name, pinHash, aura, stage, JSON.stringify(cleared), now, now]);

    return {
      ok: true,
      user: { name: name, aura: aura, stage: stage, cleared: cleared }
    };
  });
}

function handleLogin_(req) {
  const name = normalizeName_(req.name);
  const pin = normalizePin_(req.pin);
  if (!name) {
    return { ok: false, error: 'INVALID_NAME', message: '이름을 입력하세요.' };
  }
  if (!pin) {
    return { ok: false, error: 'INVALID_PIN', message: '비밀번호는 숫자 4자리로 입력하세요.' };
  }

  return withLock_(function () {
    const ss = getDbSpreadsheet_();
    const sh = getUsersSheet_(ss);
    const found = findUserRow_(sh, name);
    if (!found) {
      return {
        ok: false,
        error: 'NOT_FOUND',
        message: '등록되지 않은 이름입니다. 처음이라면 [신규 등록]을 눌러 계정을 만드세요.'
      };
    }

    const expectedHash = hashPin_(name, pin);
    const storedHash = String(found.values[1] || '').trim();

    // 관리자가 시트에서 pin_hash 셀을 비워둔 경우: 이번 로그인 시 입력한 4자리로 비밀번호 재설정 허용
    if (!storedHash) {
      sh.getRange(found.rowIndex, 2).setValue(expectedHash);
    } else if (storedHash !== expectedHash) {
      return {
        ok: false,
        error: 'WRONG_PIN',
        message: '비밀번호 4자리가 일치하지 않습니다.'
      };
    }

    const cleared = parseJsonSafe_(found.values[4], {});
    const aura = Number(found.values[2]) || 0;
    const stage = Number(found.values[3]) || Object.keys(cleared).length;

    return {
      ok: true,
      user: { name: name, aura: aura, stage: stage, cleared: cleared }
    };
  });
}

function handleSync_(req) {
  const name = normalizeName_(req.name);
  const pin = normalizePin_(req.pin);
  if (!name || !pin) {
    return { ok: false, error: 'UNAUTHORIZED', message: '로그인 정보가 올바르지 않습니다.' };
  }

  return withLock_(function () {
    const ss = getDbSpreadsheet_();
    const sh = getUsersSheet_(ss);
    const found = findUserRow_(sh, name);
    if (!found) {
      return { ok: false, error: 'NOT_FOUND', message: '계정을 찾을 수 없습니다.' };
    }

    const storedHash = String(found.values[1] || '').trim();
    if (storedHash !== hashPin_(name, pin)) {
      return { ok: false, error: 'UNAUTHORIZED', message: '비밀번호 인증에 실패했습니다.' };
    }

    const existingCleared = parseJsonSafe_(found.values[4], {});
    const incomingCleared = sanitizeCleared_(req.cleared);
    const merged = {};
    let k;
    for (k in existingCleared) {
      if (Object.prototype.hasOwnProperty.call(existingCleared, k)) {
        merged[k] = existingCleared[k];
      }
    }
    for (k in incomingCleared) {
      if (Object.prototype.hasOwnProperty.call(incomingCleared, k)) {
        if (!merged[k]) merged[k] = incomingCleared[k];
      }
    }

    const aura = Math.max(Number(found.values[2]) || 0, Math.max(0, Math.round(Number(req.aura) || 0)));
    const stage = Object.keys(merged).length;
    const now = new Date().toISOString();

    sh.getRange(found.rowIndex, 3, 1, 4).setValues([[aura, stage, JSON.stringify(merged), now]]);

    return {
      ok: true,
      cleared: merged,
      aura: aura,
      stage: stage,
      updated_at: now
    };
  });
}

function handleRanking_() {
  const ss = getDbSpreadsheet_();
  const sh = getUsersSheet_(ss);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) {
    return { ok: true, ranking: [] };
  }

  const rows = sh.getRange(2, 1, lastRow - 1, 6).getValues();
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const name = String(r[0] || '').trim();
    if (!name) continue;
    list.push({
      name: name,
      aura: Number(r[2]) || 0,
      stage: Number(r[3]) || 0,
      is_admin: ADMIN_NAMES.indexOf(name) !== -1,
      updated_at: String(r[5] || '')
    });
  }

  list.sort(function (a, b) {
    return (b.aura - a.aura) || (b.stage - a.stage) || a.name.localeCompare(b.name);
  });

  return { ok: true, ranking: list.slice(0, 50) };
}

function handleGetConfig_() {
  const ss = getDbSpreadsheet_();
  const sh = getConfigSheet_(ss);
  const raw = String(sh.getRange(2, 2).getValue() || '').trim();
  const data = raw ? parseJsonSafe_(raw, null) : null;
  return { ok: true, data: data };
}

function isAdminAccount_(name, pin) {
  const n = normalizeName_(name);
  const p = normalizePin_(pin);
  if (!n || !p) return false;
  return ADMIN_ACCOUNT_HASHES.indexOf(sha256Hex_('cq-admin-user:' + n + ':' + p)) !== -1;
}

function handleSaveConfig_(req) {
  const code = String(req.adminCode || '').trim();
  const byCode = !!(code && sha256Hex_('cq-admin:' + code) === ADMIN_HASH);
  const byAccount = isAdminAccount_(req.name, req.pin);
  if (!byCode && !byAccount) {
    return { ok: false, error: 'FORBIDDEN', message: '관리자 권한이 없습니다.' };
  }

  return withLock_(function () {
    const ss = getDbSpreadsheet_();
    const sh = getConfigSheet_(ss);
    const now = new Date().toISOString();
    sh.getRange(2, 1, 1, 3).setValues([['global', JSON.stringify(req.data || {}), now]]);
    return { ok: true, updated_at: now };
  });
}

// ===== 데이터베이스 & 유틸리티 =====

function getDbSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {
      // 삭제된 경우 새로 생성
    }
  }

  const ss = SpreadsheetApp.create(DEFAULT_DB_NAME);
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function getUsersSheet_(ss) {
  let sh = ss.getSheetByName(USERS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(USERS_SHEET);
    sh.appendRow(['name', 'pin_hash', 'aura', 'stage', 'cleared_json', 'updated_at', 'created_at']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getConfigSheet_(ss) {
  let sh = ss.getSheetByName(CONFIG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG_SHEET);
    sh.appendRow(['key', 'data_json', 'updated_at']);
    sh.appendRow(['global', '', '']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function findUserRow_(sh, name) {
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return null;
  const values = sh.getRange(2, 1, lastRow - 1, 7).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0] || '').trim() === name) {
      return { rowIndex: i + 2, values: values[i] };
    }
  }
  return null;
}

function normalizeName_(v) {
  const s = String(v == null ? '' : v).trim().replace(/\s+/g, ' ');
  if (!s || s.length > 12) return '';
  return s;
}

function normalizePin_(v) {
  const s = String(v == null ? '' : v).trim();
  return /^\d{4}$/.test(s) ? s : '';
}

function sanitizeCleared_(obj) {
  const out = {};
  if (!obj || typeof obj !== 'object') return out;
  for (const k in obj) {
    if (!Object.prototype.hasOwnProperty.call(obj, k)) continue;
    const id = Number(k);
    if (!Number.isInteger(id) || id < 0 || id >= 2000) continue;
    const ts = Number(obj[k]);
    out[String(id)] = Number.isFinite(ts) && ts > 0 ? ts : Date.now();
  }
  return out;
}

function hashPin_(name, pin) {
  return sha256Hex_('cq-pin:' + name + ':' + pin);
}

function sha256Hex_(str) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    str,
    Utilities.Charset.UTF_8
  );
  return digest.map(function (b) {
    return ('0' + ((b + 256) % 256).toString(16)).slice(-2);
  }).join('');
}

function parseJsonSafe_(str, fallback) {
  try {
    const parsed = JSON.parse(String(str || ''));
    return (parsed && typeof parsed === 'object') ? parsed : fallback;
  } catch (e) {
    return fallback;
  }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
