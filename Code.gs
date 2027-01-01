/**
 * 듀오 플래너 (Duo Planner) - 무료 클라우드 실시간 동기화 백엔드 (Google Apps Script)
 * -------------------------------------------------------------------------
 * 특징:
 *  - 내 PC가 꺼져 있어도 24시간 언제 어디서나 두 사용자가 실시간으로 읽기/쓰기 가능
 *  - 100% 본인 Google 계정(구글 시트)에 저장되므로 개인정보 외부 유출 없음
 *  - 동시 수정 충돌 방지(LockService) + 최근 변경 이력 자동 기록
 *  - 50,000자 셀 제한 자동 분할 저장 지원
 *  - 선택 사항: ROOM_PIN 설정 시 PIN을 아는 사람만 조회/수정 가능
 *
 * 배포 방법 (최초 1회, 약 1분):
 *  1) 새 Google 스프레드시트 생성 → 상단 [확장 프로그램] → [Apps Script]
 *  2) 기존 코드 전체 삭제 후 이 파일 내용을 그대로 붙여넣기 → 저장 (Ctrl+S)
 *  3) 우측 상단 [배포] → [새 배포] → 유형: [웹 앱]
 *     - 다음 사용자로 실행: 나 (내 계정)
 *     - 액세스 권한이 있는 사용자: 모든 사용자
 *  4) 발급된 [웹 앱 URL]을 복사하여 듀오 플래너의 [설정 · 연동] 탭에 붙여넣기
 */

var ROOM_PIN = ''; // 비워두면 주소로 누구나 접속 가능 / 예: '1234' 입력 시 PIN 잠금 활성화
var CHUNK_SIZE = 40000;

function getSheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkPin_(pin) {
  if (!ROOM_PIN) return true;
  return String(pin || '').trim() === String(ROOM_PIN).trim();
}

function trackPresence_(userName) {
  try {
    var cache = CacheService.getScriptCache();
    var raw = cache.get('DUO_ONLINE');
    var map = raw ? JSON.parse(raw) : {};
    var now = Date.now();
    if (userName) map[String(userName).slice(0, 24)] = now;
    var active = [];
    var cleaned = {};
    for (var u in map) {
      if (now - map[u] < 120000) {
        cleaned[u] = map[u];
        active.push(u);
      }
    }
    cache.put('DUO_ONLINE', JSON.stringify(cleaned), 180);
    return active.sort();
  } catch (e) {
    return [];
  }
}

function readState_() {
  var sh = getSheet_('PLANNER_STATE', ['KEY', 'VALUE_JSON', 'UPDATED_BY', 'UPDATED_AT']);
  var rows = sh.getDataRange().getValues();
  var chunks = {};
  var updatedAt = '';
  for (var i = 1; i < rows.length; i++) {
    var rawKey = String(rows[i][0] || '');
    if (!rawKey) continue;
    var idx = rawKey.indexOf('__part_');
    if (idx > 0) {
      var baseKey = rawKey.substring(0, idx);
      var partNum = parseInt(rawKey.substring(idx + 7), 10) || 0;
      if (!chunks[baseKey]) chunks[baseKey] = [];
      chunks[baseKey][partNum] = String(rows[i][1] || '');
    } else {
      if (!chunks[rawKey]) chunks[rawKey] = [];
      chunks[rawKey][0] = String(rows[i][1] || '');
      if (rows[i][3] && String(rows[i][3]) > updatedAt) updatedAt = String(rows[i][3]);
    }
  }
  var state = {};
  for (var k in chunks) {
    try {
      var joined = chunks[k].join('');
      if (joined) state[k] = JSON.parse(joined);
    } catch (err) {}
  }
  return { state: state, updatedAt: updatedAt };
}

function writeKey_(key, valueObj, user, action, detail) {
  var sh = getSheet_('PLANNER_STATE', ['KEY', 'VALUE_JSON', 'UPDATED_BY', 'UPDATED_AT']);
  var rows = sh.getDataRange().getValues();
  var ts = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

  // 기존 key 및 분할 row 삭제 (뒤에서부터 삭제)
  for (var i = rows.length - 1; i >= 1; i--) {
    var rk = String(rows[i][0] || '');
    if (rk === key || rk.indexOf(key + '__part_') === 0) {
      sh.deleteRow(i + 1);
    }
  }

  var serialized = JSON.stringify(valueObj);
  if (serialized.length <= CHUNK_SIZE) {
    sh.appendRow([key, serialized, user, ts]);
  } else {
    var part = 0;
    for (var pos = 0; pos < serialized.length; pos += CHUNK_SIZE) {
      var k = part === 0 ? key : (key + '__part_' + part);
      sh.appendRow([k, serialized.substring(pos, pos + CHUNK_SIZE), user, ts]);
      part++;
    }
  }

  // 변경 로그 기록 (최근 200건 유지)
  var logSh = getSheet_('PLANNER_LOG', ['TS', 'USER', 'ACTION', 'DETAIL']);
  logSh.appendRow([ts, user, action || '수정', String(detail || '').slice(0, 120)]);
  if (logSh.getLastRow() > 210) {
    logSh.deleteRows(2, logSh.getLastRow() - 201);
  }
  return ts;
}

function readLogs_(limit) {
  var sh = getSheet_('PLANNER_LOG', ['TS', 'USER', 'ACTION', 'DETAIL']);
  var rows = sh.getDataRange().getValues();
  var logs = [];
  var start = Math.max(1, rows.length - (limit || 25));
  for (var i = rows.length - 1; i >= start; i--) {
    if (!rows[i][0]) continue;
    logs.push({
      ts: String(rows[i][0]),
      user: String(rows[i][1] || ''),
      action: String(rows[i][2] || ''),
      detail: String(rows[i][3] || '')
    });
  }
  return logs;
}

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  if (!checkPin_(p.pin)) {
    return jsonOut_({ ok: false, error: 'PIN_REQUIRED', pinRequired: true });
  }
  var user = String(p.user || '').trim();
  var online = trackPresence_(user);
  var res = readState_();
  return jsonOut_({
    ok: true,
    mode: 'apps_script',
    pinRequired: Boolean(ROOM_PIN),
    serverTime: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
    updatedAt: res.updatedAt,
    onlineUsers: online,
    state: res.state,
    logs: readLogs_(20)
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    if (!checkPin_(body.pin)) {
      return jsonOut_({ ok: false, error: 'PIN_REQUIRED', pinRequired: true });
    }
    var user = String(body.user || '사용자').trim();
    var action = String(body.action || '업데이트').trim();
    var detail = String(body.detail || '').trim();
    var data = body.data;
    if (!data || typeof data !== 'object') {
      return jsonOut_({ ok: false, error: 'INVALID_DATA' });
    }
    var online = trackPresence_(user);
    var ts = writeKey_('planner', data, user, action, detail);
    return jsonOut_({
      ok: true,
      updatedAt: ts,
      onlineUsers: online,
      logs: readLogs_(20)
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
