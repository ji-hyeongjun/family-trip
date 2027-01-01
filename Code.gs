/**
 * 🧳 두 가족 여행 기록실 — Google Apps Script 백엔드 (Code.gs)
 * ------------------------------------------------------------------
 * 이 스크립트는 따로 시트를 만들 필요 없이, 처음 실행될 때
 *   "두 가족 여행 기록실 DB" 스프레드시트를 자동으로 만들고
 *   TRIPS · SPOTS · EPISODES · DELETED · PHOTOS 탭 5개를 자동으로 준비합니다.
 *   (스프레드시트 ID는 ScriptProperties 의 AUTO_SS_ID 에 저장됩니다.)
 *
 * [설치 4단계]
 *  1. Google 시트 → 확장 프로그램(Extensions) → Apps Script
 *     (빈 스프레드시트 하나를 열어 두고 하셔도 돼요. 꼭 새 시트를
 *      쓰지 않고 이 스크립트가 전용 DB를 알아서 만들어요.)
 *  2. 기존 코드를 모두 지우고 이 Code.gs 전체를 붙여넣기 → 저장(💾)
 *  3. 배포(Deploy) → 새 배포(New deployment) → 유형: 웹 앱(Web app)
 *     · 다음 사용자로 실행(Execute as): 나(Me)
 *     · 액세스 권한이 있는 사용자(Who has access): 모든 사용자(Anyone)
 *     → 배포 → 권한 승인
 *  4. 나온 웹 앱 URL(…/exec)을 두 가족 여행 기록실 앱의 ⚙️ 설정에 붙여넣기
 *
 * 처음에는 기록이 하나도 없는 빈 상태에서 시작합니다.
 * ------------------------------------------------------------------
 */

/** 스프레드시트 ID (비워두면 이 스크립트가 연결된 시트 또는 자동 생성 DB 를 사용) */
var SPREADSHEET_ID = '';

/** 모임 PIN — 비워두면 누구나 추가/수정/삭제 가능. 값을 넣으면 같은 PIN을 보낸 요청만 허용 */
var SCRIPT_PIN = '';

var TRIPS_SHEET = 'TRIPS';
var SPOTS_SHEET = 'SPOTS';
var EPISODES_SHEET = 'EPISODES';
var DELETED_SHEET = 'DELETED';
var PHOTOS_SHEET = 'PHOTOS';

var TRIP_HEADERS = ['id', 'title', 'startDate', 'endDate', 'scope', 'country', 'city', 'category', 'members', 'summary', 'highlight', 'splitCount', 'expenses', 'updatedAt', 'coverPhoto'];
/** 예전 단일 셀 방식 대표사진의 최대 길이 — Google Sheets 셀당 50,000자 제한에서 안전하게 남기는 여유분 */
var TRIP_COVER_MAX = 49000;
/** HD 대표사진(data URL) 최대 길이 — PHOTOS 탭에 45,000자 청크로 나눠 저장한다 */
var TRIP_PHOTO_MAX = 350000;
/** PHOTOS 탭 한 칸에 담는 최대 글자 수 (셀당 50,000자 제한보다 5,000자 여유) */
var PHOTO_CHUNK_SIZE = 45000;
/** 청크 맨 앞에 붙이는 안전 머리글자 — base64가 '+'/숫자로 시작해도 Sheets가 수식·숫자로 바꾸지 않게 한다 */
var PHOTO_CHUNK_PREFIX = 'x';
/** TRIPS.coverPhoto 칸에 남기는 표시 — 실제 사진은 PHOTOS 탭 청크에 있음을 뜻한다 */
var PHOTO_MARKER = 'chunked';
var PHOTO_HEADERS = ['tripId', 'chunkIdx', 'data', 'updatedAt'];
var SPOT_HEADERS = ['id', 'tripId', 'type', 'name', 'city', 'rating', 'review', 'tip', 'revisit', 'updatedAt'];
var EPISODE_HEADERS = ['id', 'tripId', 'speaker', 'category', 'text', 'date', 'updatedAt'];
var DEL_HEADERS = ['id', 'kind', 'deletedAt'];

var TRIP_CATEGORIES = ['가족여행', '호캉스', '캠핑', '맛집투어', '해외여행', '기타'];
var SPOT_TYPES = ['맛집', '숙소', '명소', '카페', '액티비티'];
var EXPENSE_CATEGORIES = ['숙박', '식비', '교통·항공', '액티비티', '쇼핑', '기타'];
var EPISODE_CATEGORIES = ['레전드', '웃음', '감동', '돌발', '명언'];

/* ============================ 진입점 ============================ */

function doGet(e) {
  var callback = (e && e.parameter && e.parameter.callback) ? String(e.parameter.callback) : '';
  var out;
  try {
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var ss = getSS_();
      var trips = readTrips_(ensureSheet_(TRIPS_SHEET, TRIP_HEADERS, 'trip'));
      var spots = readSpots_(ensureSheet_(SPOTS_SHEET, SPOT_HEADERS, 'spot'));
      var episodes = readEpisodes_(ensureSheet_(EPISODES_SHEET, EPISODE_HEADERS, 'episode'));
      // HD 대표사진은 PHOTOS 탭 청크에서 합쳐 붙인다. (청크가 없으면 TRIPS.coverPhoto의 예전 단일 셀 값 사용)
      var photoMap = readPhotoMap_(ss);
      for (var ti = 0; ti < trips.length; ti++) {
        var tid = trips[ti].id;
        if (tid && Object.prototype.hasOwnProperty.call(photoMap, tid) && photoMap[tid]) {
          trips[ti].coverPhoto = photoMap[tid];
        }
      }
      out = {
        ok: true,
        app: '두 가족 여행 기록실',
        trips: trips,
        spots: spots,
        episodes: episodes,
        deleted: readDeleted_(),
        counts: { trips: trips.length, spots: spots.length, episodes: episodes.length },
        pinRequired: SCRIPT_PIN !== '',
        photoChunks: true,
        serverTime: Date.now()
      };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    out = { ok: false, error: 'SERVER_ERROR', message: errorMessage_(err) };
  }
  return jsonOut_(out, callback);
}

function doPost(e) {
  var out;
  try {
    var body = parseBody_(e);
    var pinGiven = String(body.pin === undefined || body.pin === null ? '' : body.pin);
    var action = String(body.action || '').toLowerCase();

    if (action === 'ping') {
      var c = countAll_();
      out = {
        ok: true,
        pong: true,
        counts: c,
        count: c.trips,
        pinRequired: SCRIPT_PIN !== '',
        pinOk: SCRIPT_PIN === '' || pinGiven === String(SCRIPT_PIN),
        photoChunks: true,
        serverTime: Date.now()
      };
      return jsonOut_(out);
    }

    if (SCRIPT_PIN !== '' && pinGiven !== String(SCRIPT_PIN)) {
      return jsonOut_({ ok: false, error: 'PIN_MISMATCH', message: '모임 PIN이 올바르지 않습니다.' });
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (action === 'save') {
        var kind = normalizeKind_(body.kind);
        var sheetName = sheetNameFor_(kind);
        var headers = headersFor_(kind);
        var sh = ensureSheet_(sheetName, headers, kind);
        var item = normalizeItem_(kind, body.item);
        if (kind === 'trip') {
          if (!item.title) throw new Error('여행 이름이 비어 있습니다.');
          if (!item.startDate) throw new Error('여행 시작 날짜가 올바르지 않습니다.');
          if (!item.endDate) item.endDate = item.startDate;
          if (item.endDate < item.startDate) item.endDate = item.startDate;
        } else if (kind === 'spot') {
          if (!item.name) throw new Error('스팟 이름이 비어 있습니다.');
        } else if (kind === 'episode') {
          if (!item.text) throw new Error('썰 내용이 비어 있습니다.');
        }
        item.updatedAt = Number(item.updatedAt) || Date.now();

        if (kind === 'trip') {
          // HD 대표사진은 PHOTOS 탭에 45,000자 이하 청크로 나눠 저장하고,
          // TRIPS.coverPhoto 칸에는 작은 표시('chunked')만 남겨 50,000자 셀 제한을 절대 넘지 않는다.
          // 사진이 비어 있으면 예전 청크를 지운다.
          writePhotoChunks_(getSS_(), item.id, item.coverPhoto || '', item.updatedAt);
        }

        var row = itemToRow_(kind, item);
        var rowNum = findRowById_(sh, item.id);
        if (rowNum > 0) {
          sh.getRange(rowNum, 1, 1, headers.length).setValues([row]);
        } else {
          sh.getRange(sh.getLastRow() + 1, 1, 1, headers.length).setValues([row]);
        }
        out = { ok: true, action: 'save', kind: kind, item: item, counts: countAll_() };
      } else if (action === 'delete') {
        var dKind = normalizeKind_(body.kind);
        var dId = String(body.id || '').trim();
        if (!dId) throw new Error('삭제할 기록 id가 없습니다.');
        var dSheet = ensureSheet_(sheetNameFor_(dKind), headersFor_(dKind), dKind);
        var delRow = findRowById_(dSheet, dId);
        if (delRow > 0) dSheet.deleteRow(delRow);
        if (dKind === 'trip') {
          var photoSh = ensureSheet_(PHOTOS_SHEET, PHOTO_HEADERS, 'photo');
          clearPhotoChunks_(photoSh, dId);
        }
        recordDeleted_(dId, dKind);
        out = { ok: true, action: 'delete', kind: dKind, id: dId, existed: delRow > 0, counts: countAll_() };
      } else if (action === 'reset') {
        var clearedRows = resetAllData_();
        out = { ok: true, action: 'reset', cleared: clearedRows, counts: countAll_() };
      } else {
        out = { ok: false, error: 'UNKNOWN_ACTION', message: '알 수 없는 action 입니다: ' + action };
      }
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    out = { ok: false, error: 'SERVER_ERROR', message: errorMessage_(err) };
  }
  return jsonOut_(out);
}

/** 편집기에서 직접 실행해 보는 연결 확인용 함수 */
function testConnection() {
  var ss = getSS_();
  var trips = readTrips_(ensureSheet_(TRIPS_SHEET, TRIP_HEADERS, 'trip'));
  var spots = readSpots_(ensureSheet_(SPOTS_SHEET, SPOT_HEADERS, 'spot'));
  var episodes = readEpisodes_(ensureSheet_(EPISODES_SHEET, EPISODE_HEADERS, 'episode'));
  Logger.log('두 가족 여행 기록실 DB: ' + ss.getName() + ' / 여행 ' + trips.length + ' · 스팟 ' + spots.length + ' · 썰 ' + episodes.length + ' / PIN 사용: ' + (SCRIPT_PIN !== ''));
  return { trips: trips.length, spots: spots.length, episodes: episodes.length };
}

/* ============================ 응답 도우미 ============================ */

function jsonOut_(obj, callback) {
  var json = JSON.stringify(obj);
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$.]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function parseBody_(e) {
  var body = {};
  try {
    if (e && e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    }
  } catch (err) {
    body = {};
  }
  if (e && e.parameter) {
    for (var k in e.parameter) {
      if (Object.prototype.hasOwnProperty.call(e.parameter, k) && body[k] === undefined) {
        body[k] = e.parameter[k];
      }
    }
  }
  return body || {};
}

function errorMessage_(err) {
  if (!err) return '알 수 없는 오류';
  return String(err.message || err);
}

/* ============================ 시트 접근 ============================ */

function getSS_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty('AUTO_SS_ID');
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {
      // 삭제됐거나 접근 불가하면 새로 생성
    }
  }
  ss = SpreadsheetApp.create('두 가족 여행 기록실 DB');
  props.setProperty('AUTO_SS_ID', ss.getId());
  return ss;
}

function normalizeKind_(kind) {
  var k = String(kind || '').toLowerCase();
  if (k === 'trip' || k === 'trips') return 'trip';
  if (k === 'spot' || k === 'spots') return 'spot';
  if (k === 'episode' || k === 'episodes') return 'episode';
  throw new Error('알 수 없는 기록 종류입니다: ' + kind);
}

function sheetNameFor_(kind) {
  if (kind === 'trip') return TRIPS_SHEET;
  if (kind === 'spot') return SPOTS_SHEET;
  return EPISODES_SHEET;
}

function headersFor_(kind) {
  if (kind === 'trip') return TRIP_HEADERS;
  if (kind === 'spot') return SPOT_HEADERS;
  return EPISODE_HEADERS;
}

var COL_WIDTHS = {
  trip: [110, 200, 96, 96, 62, 90, 110, 90, 220, 320, 140, 62, 320, 150, 320],
  spot: [110, 110, 80, 170, 110, 60, 280, 200, 70, 150],
  episode: [110, 110, 100, 84, 380, 96, 150],
  photo: [110, 70, 480, 150]
};

function ensureSheet_(name, headers, kind) {
  var ss = getSS_();
  var sh = ss.getSheetByName(name);
  if (sh) {
    // 헤더 줄이 비어 있으면 채워 넣고, 기존 시트에 새 컬럼(coverPhoto 등)이
    // 추가됐으면 빈 헤더 칸을 자동으로 메워 이전 시트와도 호환되게 한다.
    try {
      var lastCol = sh.getLastColumn();
      var width = Math.max(lastCol < 1 ? 1 : lastCol, headers.length);
      var haveRow = sh.getRange(1, 1, 1, width).getValues()[0] || [];
      var first = haveRow[0] === undefined || haveRow[0] === null ? '' : String(haveRow[0]).trim();
      if (first === '') {
        sh.getRange(1, 1, 1, headers.length).setValues([headers])
          .setBackground('#E86F68').setFontColor('#FFF8F4').setFontWeight('bold');
      } else {
        for (var c = 1; c < headers.length; c++) {
          var cur = haveRow[c] === undefined || haveRow[c] === null ? '' : String(haveRow[c]).trim();
          if (!cur) {
            sh.getRange(1, c + 1).setValue(headers[c])
              .setBackground('#E86F68').setFontColor('#FFF8F4').setFontWeight('bold');
          }
        }
      }
    } catch (e) {}
    return sh;
  }

  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground('#E86F68').setFontColor('#FFF8F4').setFontWeight('bold');
  sh.setFrozenRows(1);
  try {
    var widths = COL_WIDTHS[kind] || [];
    for (var i = 0; i < widths.length; i++) sh.setColumnWidth(i + 1, widths[i]);
    sh.getRange('A:A').setNumberFormat('@');
    if (kind === 'trip') {
      sh.getRange('C:D').setNumberFormat('@');
    } else if (kind === 'episode') {
      sh.getRange('F:F').setNumberFormat('@');
    } else if (kind === 'photo') {
      sh.getRange('C:C').setNumberFormat('@');
    }
  } catch (fmtErr) { /* 서식 실패는 무시 */ }
  return sh;
}

function getDeletedSheet_() {
  var ss = getSS_();
  var sh = ss.getSheetByName(DELETED_SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(DELETED_SHEET);
  sh.getRange(1, 1, 1, DEL_HEADERS.length).setValues([DEL_HEADERS])
    .setBackground('#E86F68').setFontColor('#FFF8F4').setFontWeight('bold');
  sh.setFrozenRows(1);
  try {
    sh.setColumnWidth(1, 130);
    sh.setColumnWidth(2, 90);
    sh.setColumnWidth(3, 150);
  } catch (e) {}
  return sh;
}

function countAll_() {
  var trips = readTrips_(ensureSheet_(TRIPS_SHEET, TRIP_HEADERS, 'trip'));
  var spots = readSpots_(ensureSheet_(SPOTS_SHEET, SPOT_HEADERS, 'spot'));
  var episodes = readEpisodes_(ensureSheet_(EPISODES_SHEET, EPISODE_HEADERS, 'episode'));
  return { trips: trips.length, spots: spots.length, episodes: episodes.length };
}

function readRows_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

function readTrips_(sh) {
  var vals = readRows_(sh);
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i];
    if (String(row[0]).trim() === '' && String(row[1]).trim() === '') continue;
    var trip = rowToTrip_(row);
    if (!trip.title) continue;
    if (!trip.id) {
      trip.id = newId_('t');
      try { sh.getRange(i + 2, 1).setValue(trip.id); } catch (setErr) {}
    }
    out.push(trip);
  }
  return out;
}

function readSpots_(sh) {
  var vals = readRows_(sh);
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i];
    if (String(row[0]).trim() === '' && String(row[3]).trim() === '') continue;
    var spot = rowToSpot_(row);
    if (!spot.name) continue;
    if (!spot.id) {
      spot.id = newId_('s');
      try { sh.getRange(i + 2, 1).setValue(spot.id); } catch (setErr) {}
    }
    out.push(spot);
  }
  return out;
}

function readEpisodes_(sh) {
  var vals = readRows_(sh);
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i];
    if (String(row[0]).trim() === '' && String(row[4]).trim() === '') continue;
    var ep = rowToEpisode_(row);
    if (!ep.text) continue;
    if (!ep.id) {
      ep.id = newId_('e');
      try { sh.getRange(i + 2, 1).setValue(ep.id); } catch (setErr) {}
    }
    out.push(ep);
  }
  return out;
}

function findRowById_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(id)) return i + 2;
  }
  return -1;
}

function readDeleted_() {
  var sh = getDeletedSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, 3).getValues();
  var out = [];
  var seen = {};
  for (var i = 0; i < vals.length; i++) {
    var id = String(vals[i][0]).trim();
    var kind = String(vals[i][1]).trim();
    if (!id || !kind) continue;
    var key = kind + '|' + id;
    if (seen[key]) continue;
    seen[key] = true;
    out.push({ id: id, kind: kind, deletedAt: Number(vals[i][2]) || 1 });
  }
  return out;
}

function recordDeleted_(id, kind) {
  var sh = getDeletedSheet_();
  var last = sh.getLastRow();
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]).trim() === String(id) && String(vals[i][1]).trim() === String(kind)) return;
    }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([[String(id), String(kind), Date.now()]]);
}

/* ============================ HD 대표사진(PHOTOS 청크) ============================ */

/** tripId 의 PHOTOS 청크 줄을 모두 지운다 */
function clearPhotoChunks_(sh, tripId) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  var removed = 0;
  for (var i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]).trim() === String(tripId)) {
      sh.deleteRow(i + 2);
      removed++;
    }
  }
  return removed;
}

/**
 * 대표사진(data URL)을 PHOTO_CHUNK_SIZE(45,000자) 이하 청크로 나눠 PHOTOS 탭에 저장한다.
 * 기존 청크는 먼저 지우고 새로 붙인다. dataUrl 이 비어 있으면 청크만 지운다.
 * 반환값: 저장한 청크 개수.
 */
function writePhotoChunks_(ss, tripId, dataUrl, updatedAt) {
  var id = String(tripId || '').trim();
  if (!id) return 0;
  var sh = ensureSheet_(PHOTOS_SHEET, PHOTO_HEADERS, 'photo');
  var s = String(dataUrl === undefined || dataUrl === null ? '' : dataUrl);
  // 350,000자를 넘는 값은 잘린 이미지가 되지 않도록 아예 저장하지 않는다
  if (s.length > TRIP_PHOTO_MAX) s = '';
  clearPhotoChunks_(sh, id);
  if (!s) return 0;
  var rows = [];
  var ts = Number(updatedAt) || Date.now();
  var payloadSize = PHOTO_CHUNK_SIZE - PHOTO_CHUNK_PREFIX.length;
  for (var off = 0, idx = 0; off < s.length; off += payloadSize, idx++) {
    rows.push([id, idx, PHOTO_CHUNK_PREFIX + s.slice(off, off + payloadSize), ts]);
  }
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, PHOTO_HEADERS.length).setValues(rows);
  return rows.length;
}

/** PHOTOS 탭을 읽어 tripId → 완성된 HD data URL 맵으로 돌려준다 */
function readPhotoMap_(ss) {
  var sh = ensureSheet_(PHOTOS_SHEET, PHOTO_HEADERS, 'photo');
  var last = sh.getLastRow();
  if (last < 2) return {};
  var vals = sh.getRange(2, 1, last - 1, PHOTO_HEADERS.length).getValues();
  var groups = {};
  for (var i = 0; i < vals.length; i++) {
    var tripId = String(vals[i][0] === undefined || vals[i][0] === null ? '' : vals[i][0]).trim();
    if (!tripId) continue;
    var idx = Number(vals[i][1]);
    if (!isFinite(idx)) idx = 0;
    var data = vals[i][2] === undefined || vals[i][2] === null ? '' : String(vals[i][2]);
    if (data.charAt(0) === PHOTO_CHUNK_PREFIX) data = data.slice(1);
    if (!groups[tripId]) groups[tripId] = [];
    groups[tripId].push({ idx: idx, data: data });
  }
  var map = {};
  for (var tid in groups) {
    if (!Object.prototype.hasOwnProperty.call(groups, tid)) continue;
    var parts = groups[tid];
    parts.sort(function (a, b) { return a.idx - b.idx; });
    var joined = '';
    for (var k = 0; k < parts.length; k++) joined += parts[k].data;
    var norm = normalizeCoverPhoto_(joined);
    if (norm) map[tid] = norm;
  }
  return map;
}

/** 시트의 데이터 줄(헤더 제외)을 모두 지운다 */
function clearSheetRows_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var n = last - 1;
  sh.deleteRows(2, n);
  return n;
}

/** 모든 기록·대표사진·삭제표시를 비운다 (헤더는 유지) */
function resetAllData_() {
  var ss = getSS_();
  var total = 0;
  total += clearSheetRows_(ensureSheet_(TRIPS_SHEET, TRIP_HEADERS, 'trip'));
  total += clearSheetRows_(ensureSheet_(SPOTS_SHEET, SPOT_HEADERS, 'spot'));
  total += clearSheetRows_(ensureSheet_(EPISODES_SHEET, EPISODE_HEADERS, 'episode'));
  total += clearSheetRows_(ensureSheet_(PHOTOS_SHEET, PHOTO_HEADERS, 'photo'));
  total += clearSheetRows_(getDeletedSheet_());
  return total;
}

/* ============================ 직렬화 / 정규화 ============================ */

function newId_(prefix) {
  return prefix + '-' + Date.now().toString(36) + '-' + Math.floor(Math.random() * 46656).toString(36);
}

function pad2_(n) {
  n = String(n);
  return n.length < 2 ? '0' + n : n;
}

function toDateStr_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(v === undefined || v === null ? '' : v).trim();
  var m = s.match(/^(\d{4})[.\-\/]\s?(\d{1,2})[.\-\/]\s?(\d{1,2})/);
  if (m) return m[1] + '-' + pad2_(m[2]) + '-' + pad2_(m[3]);
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  return '';
}

function toBool_(v) {
  if (v === true) return true;
  var s = String(v === undefined || v === null ? '' : v).trim().toLowerCase();
  return s === 'true' || s === 'y' || s === '1' || s === 'yes' || s === '예' || s === 'on';
}

function toNum_(v, fallback) {
  var n = Number(v);
  return isFinite(n) ? n : fallback;
}

function oneOf_(v, list, fallback) {
  var s = String(v === undefined || v === null ? '' : v).trim();
  for (var i = 0; i < list.length; i++) {
    if (list[i] === s) return s;
  }
  return fallback;
}

function parseMembers_(v) {
  var list = [];
  if (Object.prototype.toString.call(v) === '[object Array]') {
    list = v;
  } else {
    list = String(v === undefined || v === null ? '' : v).split(/[,，]/);
  }
  var out = [];
  var seen = {};
  for (var i = 0; i < list.length; i++) {
    var name = String(list[i] === undefined || list[i] === null ? '' : list[i]).trim();
    if (!name || seen[name]) continue;
    seen[name] = true;
    out.push(name);
  }
  return out;
}

function normalizeExpense_(x) {
  x = x || {};
  var amount = toNum_(x.amount, 0);
  if (amount < 0) amount = 0;
  return {
    id: String(x.id || '').trim() || newId_('x'),
    category: oneOf_(x.category, EXPENSE_CATEGORIES, '기타'),
    label: String(x.label || '').trim(),
    amount: Math.round(amount),
    payer: String(x.payer || '').trim()
  };
}

function parseExpenses_(v) {
  var list = v;
  if (typeof v === 'string') {
    var s = v.trim();
    if (!s) return [];
    try { list = JSON.parse(s); } catch (e) { list = []; }
  }
  if (Object.prototype.toString.call(list) !== '[object Array]') return [];
  var out = [];
  for (var i = 0; i < list.length; i++) {
    var item = list[i];
    if (!item || typeof item !== 'object') continue;
    var ex = normalizeExpense_(item);
    if (!ex.label && !ex.amount) continue;
    out.push(ex);
  }
  return out;
}

function normalizeCoverPhoto_(v) {
  var s = String(v === undefined || v === null ? '' : v).trim();
  if (!s) return '';
  // 이미지 data URL만 허용 (예: data:image/jpeg;base64,...)
  if (!/^data:image\/[a-z0-9.+-]+;base64,/i.test(s)) return '';
  // HD 대표사진 상한(350,000자)을 넘길 값은 잘린 이미지가 되지 않도록 아예 비운다
  if (s.length > TRIP_PHOTO_MAX) return '';
  return s;
}

function normalizeTrip_(r) {
  r = r || {};
  var startDate = toDateStr_(r.startDate);
  var endDate = toDateStr_(r.endDate);
  if (startDate && !endDate) endDate = startDate;
  if (startDate && endDate && endDate < startDate) endDate = startDate;
  var split = Math.round(toNum_(r.splitCount, 2));
  if (split < 1) split = 1;
  if (split > 20) split = 20;
  var scope = oneOf_(r.scope, ['국내', '해외'], '국내');
  return {
    id: String(r.id || '').trim() || newId_('t'),
    title: String(r.title || '').trim(),
    startDate: startDate,
    endDate: endDate,
    scope: scope,
    country: scope === '해외' ? String(r.country || '').trim() : '',
    city: String(r.city || '').trim(),
    category: oneOf_(r.category, TRIP_CATEGORIES, '가족여행'),
    members: parseMembers_(r.members),
    summary: String(r.summary || '').trim(),
    highlight: String(r.highlight || '').trim(),
    splitCount: split,
    expenses: parseExpenses_(r.expenses),
    coverPhoto: normalizeCoverPhoto_(r.coverPhoto),
    updatedAt: Number(r.updatedAt) || Date.now()
  };
}

function normalizeSpot_(r) {
  r = r || {};
  var rating = Math.round(toNum_(r.rating, 0));
  if (rating < 0) rating = 0;
  if (rating > 5) rating = 5;
  return {
    id: String(r.id || '').trim() || newId_('s'),
    tripId: String(r.tripId || '').trim(),
    type: oneOf_(r.type, SPOT_TYPES, '맛집'),
    name: String(r.name || '').trim(),
    city: String(r.city || '').trim(),
    rating: rating,
    review: String(r.review || '').trim(),
    tip: String(r.tip || '').trim(),
    revisit: toBool_(r.revisit),
    updatedAt: Number(r.updatedAt) || Date.now()
  };
}

function normalizeEpisode_(r) {
  r = r || {};
  var date = toDateStr_(r.date);
  return {
    id: String(r.id || '').trim() || newId_('e'),
    tripId: String(r.tripId || '').trim(),
    speaker: String(r.speaker || '').trim(),
    category: oneOf_(r.category, EPISODE_CATEGORIES, '레전드'),
    text: String(r.text || '').trim(),
    date: date,
    updatedAt: Number(r.updatedAt) || Date.now()
  };
}

function normalizeItem_(kind, item) {
  if (kind === 'trip') return normalizeTrip_(item);
  if (kind === 'spot') return normalizeSpot_(item);
  return normalizeEpisode_(item);
}

function itemToRow_(kind, item) {
  if (kind === 'trip') {
    return [
      item.id,
      item.title,
      item.startDate,
      item.endDate,
      item.scope,
      item.country || '',
      item.city || '',
      item.category,
      (item.members || []).join(', '),
      item.summary || '',
      item.highlight || '',
      item.splitCount || 2,
      JSON.stringify(item.expenses || []),
      Number(item.updatedAt) || Date.now(),
      normalizeCoverPhoto_(item.coverPhoto) ? PHOTO_MARKER : ''
    ];
  }
  if (kind === 'spot') {
    return [
      item.id,
      item.tripId || '',
      item.type,
      item.name,
      item.city || '',
      item.rating || 0,
      item.review || '',
      item.tip || '',
      item.revisit ? 'Y' : '',
      Number(item.updatedAt) || Date.now()
    ];
  }
  return [
    item.id,
    item.tripId || '',
    item.speaker || '',
    item.category,
    item.text,
    item.date || '',
    Number(item.updatedAt) || Date.now()
  ];
}

function rowToTrip_(row) {
  var scope = oneOf_(row[4], ['국내', '해외'], '국내');
  return {
    id: String(row[0] === undefined || row[0] === null ? '' : row[0]).trim(),
    title: String(row[1] === undefined || row[1] === null ? '' : row[1]).trim(),
    startDate: toDateStr_(row[2]),
    endDate: toDateStr_(row[3]),
    scope: scope,
    country: String(row[5] === undefined || row[5] === null ? '' : row[5]).trim(),
    city: String(row[6] === undefined || row[6] === null ? '' : row[6]).trim(),
    category: oneOf_(row[7], TRIP_CATEGORIES, '가족여행'),
    members: parseMembers_(row[8]),
    summary: String(row[9] === undefined || row[9] === null ? '' : row[9]).trim(),
    highlight: String(row[10] === undefined || row[10] === null ? '' : row[10]).trim(),
    splitCount: Math.max(1, Math.round(toNum_(row[11], 2))),
    expenses: parseExpenses_(row[12]),
    updatedAt: Number(row[13]) || Date.now(),
    coverPhoto: normalizeCoverPhoto_(row[14])
  };
}

function rowToSpot_(row) {
  var rating = Math.round(toNum_(row[5], 0));
  if (rating < 0) rating = 0;
  if (rating > 5) rating = 5;
  return {
    id: String(row[0] === undefined || row[0] === null ? '' : row[0]).trim(),
    tripId: String(row[1] === undefined || row[1] === null ? '' : row[1]).trim(),
    type: oneOf_(row[2], SPOT_TYPES, '맛집'),
    name: String(row[3] === undefined || row[3] === null ? '' : row[3]).trim(),
    city: String(row[4] === undefined || row[4] === null ? '' : row[4]).trim(),
    rating: rating,
    review: String(row[6] === undefined || row[6] === null ? '' : row[6]).trim(),
    tip: String(row[7] === undefined || row[7] === null ? '' : row[7]).trim(),
    revisit: toBool_(row[8]),
    updatedAt: Number(row[9]) || Date.now()
  };
}

function rowToEpisode_(row) {
  return {
    id: String(row[0] === undefined || row[0] === null ? '' : row[0]).trim(),
    tripId: String(row[1] === undefined || row[1] === null ? '' : row[1]).trim(),
    speaker: String(row[2] === undefined || row[2] === null ? '' : row[2]).trim(),
    category: oneOf_(row[3], EPISODE_CATEGORIES, '레전드'),
    text: String(row[4] === undefined || row[4] === null ? '' : row[4]).trim(),
    date: toDateStr_(row[5]),
    updatedAt: Number(row[6]) || Date.now()
  };
}
