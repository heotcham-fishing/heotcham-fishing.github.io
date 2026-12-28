/**
 * 헛챔질러 통합 출조 일정표 — Google Sheets ↔ GitHub Pages 양방향 연동
 * 시트: 1cO4Si_g42tIHqTEuzKM4om4AUdfNvqGC9SMyLzl0jl4
 *
 * GET  ?action=getAll  -> { ok, trips, members, updatedAt }
 * POST (Content-Type: text/plain, 본문 JSON)
 *   { action:'addTrip',          trip:{ id?, title, date, endDate, tide7, tide8, kind, port, boat, cost, cap, status, author, memo } }
 *   { action:'applyTrip',        tripId, name }
 *   { action:'cancelTrip',       tripId, name }
 *   { action:'updateAttendance', tripId, name, attended }
 *   { action:'editParticipant',  tripId, name, participant:{ name?, type?('확정'|'대기'), paid?, memo? } }
 *   { action:'deleteParticipant', tripId, name }   // 운영진 명단 삭제(=cancelTrip)
 *   { action:'editTrip',         tripId, trip:{ title, date, endDate, tide7, tide8, kind, port, boat, cost, cap, status, author, memo, mapUrl } }
 *   { action:'deleteTrip',       tripId }
 *   { action:'upsertMember',     member:{ name, role, status, joinDate, memo }, createOnly?:true }
 *   { action:'deleteMember',     name }
 *   { action:'refreshAll' }      // 모든 출조의 확정/대기/잔여/비고를 다시 계산하고 캘린더도 맞춘다
 *   { action:'loginWithPin',     name, pin }               // 본인 4자리 PIN 로그인(첫 로그인이면 새 PIN 설정)
 *   { action:'changePin',        name, currentPin, newPin } // 본인 PIN 변경(현재 PIN 확인)
 *   { action:'resetPin',         name, actorName, actorPin } // 운영진이 다른 회원의 PIN 초기화(운영진 본인 PIN 확인)
 * 모든 응답은 최신 데이터 { ok:true, trips, members } 를 함께 돌려줍니다.
 *
 * PIN 은 '전체 회원 명부' F열(PIN)에 해시로 저장하고, 어떤 응답에도 PIN 값·해시를 내려보내지 않습니다.
 * members 응답에는 hasPin(true/false)만 들어갑니다. 시트에서 PIN 칸을 비우면 그 회원은 다음 로그인 때
 * 새 PIN을 다시 정합니다.
 *
 * 출조를 바꾸는 action 은 시트를 고친 뒤 구글 캘린더(실행 계정의 기본 캘린더)의 일정도 맞춥니다.
 * 캘린더 오류(권한·할당량)는 시트 저장을 막지 않도록 try/catch 로 감싸 둡니다.
 *
 * 단체티·모자 신청은 별도 시트(GOODS_SHEET_ID)를 씁니다.
 * GET  ?action=getGoods -> { ok, orders, summary, updatedAt }
 * POST { action:'addGoodsOrder',    order:{ id?, name, phone, item, size, qty, initial, delivery, address, memo } }
 *      { action:'deleteGoodsOrder', orderId }
 *      { action:'updateGoodsPaid',  orderId, paid:true|false }
 * 위 세 action 의 응답도 { ok, orders, summary, updatedAt } 입니다.
 */

const SPREADSHEET_ID = '1cO4Si_g42tIHqTEuzKM4om4AUdfNvqGC9SMyLzl0jl4';
const GOODS_SHEET_ID = '1p67UDmMXgishRDPVpGcldOVUf8NqFaUnxsD20USpDAg'; // 헛챔질러 단체티·모자 신청표
const TZ = 'Asia/Seoul';

const SHEET_TRIPS = '통합 일정표';
const SHEET_PARTS = '참가자 명단';
const SHEET_MEMBERS = '전체 회원 명부';

const TRIP_HEADERS = ['출조ID', '출조일', '종료일(연박시)', '7물때식', '8물때식', '구분', '출조명', '상태', '등록자', '출항지', '선사·장소', '선비(원)', '정원', '확정', '대기', '잔여', '비고', '네이버지도 링크'];
const PART_HEADERS = ['출조ID', '출조일', '출조명', '닉네임', '구분(확정/대기)', '입금상태', '참석여부', '신청일시', '비고'];
const MEMBER_HEADERS = ['닉네임', '역할', '상태', '가입일', '비고', 'PIN'];

// 열 위치(0부터)
const C_TRIP = { id: 0, date: 1, endDate: 2, tide7: 3, tide8: 4, kind: 5, title: 6, status: 7, author: 8, port: 9, boat: 10, cost: 11, cap: 12, confCount: 13, waitCount: 14, remain: 15, memo: 16, map: 17 };
const C_PART = { tripId: 0, date: 1, title: 2, name: 3, type: 4, paid: 5, attended: 6, appliedAt: 7, memo: 8 };
const C_MEM = { name: 0, role: 1, status: 2, joinDate: 3, memo: 4, pin: 5 };

// PIN(4자리) 저장·검증 설정
const PIN_HASH_PREFIX = 'h1:';        // 이 접두사로 시작하면 해시, 그 밖의 4자리 숫자는 운영진이 시트에 직접 넣은 PIN
const PIN_MAX_FAILS = 5;              // 5회 틀리면
const PIN_LOCK_MS = 10 * 60 * 1000;   // 10분 잠금
const STAFF_ROLES = ['운영진', '부매니저', '매니저'];

/* ------------------------------------------------------------------ */
/* 진입점                                                              */
/* ------------------------------------------------------------------ */

function doGet(e) {
  try {
    var action = String((e && e.parameter && e.parameter.action) || '').trim();
    // 조회(GET)는 읽기 전용이라 스크립트 잠금을 잡지 않는다.
    // 여러 회원이 동시에 접속·새로고침해도 LockService 경합(Lock timeout)이 생기지 않게 한다.
    if (action === 'getGoods') {
      return jsonOut(readGoodsAll(action));
    }
    // 회원별 낚시도감 (code_gs_dex_patch.js)
    if (action === 'getDex') {
      return jsonOut(handleGetDex_());
    }
    // 회원 투표 (code_gs_vote_patch.js)
    if (action === 'getVotes') {
      return jsonOut(handleGetVotes_());
    }
    // 선상낚시 게임 서버 세이브 (게임세이브 시트)
    if (action === 'loadGame') {
      return jsonOut(handleLoadGame_(e && e.parameter ? e.parameter.nickKey : ''));
    }
    var payload = readAll();
    return jsonOut(payload);
  } catch (err) {
    return jsonOut({ ok: false, error: errText(err) });
  }
}

function doPost(e) {
  try {
    var body = {};
    if (e && e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    }
    var payload = withLock(function () { return handleAction(body); });
    return jsonOut(payload);
  } catch (err) {
    return jsonOut({ ok: false, error: errText(err) });
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function errText(err) {
  return String((err && err.message) || err || 'unknown error');
}

function withLock(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    return fn();
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

/* ------------------------------------------------------------------ */
/* 요청 처리                                                           */
/* ------------------------------------------------------------------ */

function handleAction(body) {
  var action = String(body.action || 'getAll');

  // 단체티·모자 신청은 별도 시트만 열어 처리한다 (출조 시트는 건드리지 않음)
  if (action === 'addGoodsOrder') {
    addGoodsOrder(body.order || body);
    return readGoodsAll(action);
  }
  if (action === 'deleteGoodsOrder') {
    deleteGoodsOrder(body.orderId || body.id);
    return readGoodsAll(action);
  }
  if (action === 'editGoodsOrder') {
    editGoodsOrder(body.order || body);
    return readGoodsAll(action);
  }
  if (action === 'updateGoodsPaid') {
    updateGoodsPaid(body.orderId || body.id, body.paid);
    return readGoodsAll(action);
  }
  if (action === 'getGoods') {
    return readGoodsAll(action);
  }

  // 회원별 낚시도감 (code_gs_dex_patch.js)
  if (action === 'getDex') {
    return handleGetDex_();
  }
  if (action === 'saveDexEntry') {
    return handleSaveDexEntry_(body);
  }
  if (action === 'deleteDexEntry') {
    return handleDeleteDexEntry_(body);
  }

  // 회원 투표 (code_gs_vote_patch.js) — voteCreate·voteEdit·voteSetStatus·voteAddVoters 는 운영진 PIN 확인
  if (action === 'getVotes')      return handleGetVotes_();
  if (action === 'voteCast')      return handleVoteCast_(body);
  if (action === 'voteCancel')    return handleVoteCancel_(body);
  if (action === 'voteCreate')    return handleVoteCreate_(body);
  if (action === 'voteEdit')      return handleVoteEdit_(body);
  if (action === 'voteSetStatus') return handleVoteSetStatus_(body);
  if (action === 'voteAddVoters') return handleVoteAddVoters_(body);

  // 선상낚시 게임 서버 세이브 (게임세이브 시트)
  if (action === 'loadGame') {
    return handleLoadGame_(body.nickKey);
  }
  if (action === 'saveGame') {
    return handleSaveGame_(body);
  }

  var ctx = openContext();

  if (action === 'addTrip') {
    addTrip(ctx, body.trip || body);
  } else if (action === 'applyTrip') {
    applyTrip(ctx, body.tripId, body.name);
  } else if (action === 'cancelTrip') {
    cancelTrip(ctx, body.tripId, body.name);
  } else if (action === 'updateAttendance') {
    updateAttendance(ctx, body.tripId, body.name, body.attended !== false);
  } else if (action === 'editParticipant') {
    editParticipant(ctx, body.tripId, body.name, body.participant || body);
  } else if (action === 'deleteParticipant') {
    // 운영진이 명단에서 빼는 것도 일반 회원의 신청 취소와 같은 방식으로 지운다
    cancelTrip(ctx, body.tripId, body.name);
  } else if (action === 'editTrip') {
    editTrip(ctx, body.tripId || (body.trip && body.trip.id), body.trip || body);
  } else if (action === 'deleteTrip') {
    deleteTrip(ctx, body.tripId);
  } else if (action === 'upsertMember') {
    upsertMember(ctx, body.member || body, !!body.createOnly);
  } else if (action === 'deleteMember') {
    deleteMember(ctx, body.name || (body.member && body.member.name));
  } else if (action === 'refreshAll') {
    refreshAll(ctx);
  } else if (action === 'loginWithPin') {
    return loginWithPin(ctx, body.name, body.pin);
  } else if (action === 'changePin') {
    changePin(ctx, body.name, body.currentPin, body.newPin);
  } else if (action === 'resetPin') {
    resetPin(ctx, body.name, body.actorName, body.actorPin);
  } else if (action !== 'getAll') {
    throw new Error('알 수 없는 action: ' + action);
  }

  var out = readAll();
  out.action = action;
  return out;
}

/* ------------------------------------------------------------------ */
/* 시트 열기 / 헤더 보장                                               */
/* ------------------------------------------------------------------ */

function openContext() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var members = getOrCreateSheet(ss, SHEET_MEMBERS, MEMBER_HEADERS);
  // 기존 시트에 PIN 열이 없으면 머리말만 채워 넣는다 (데이터 행은 그대로)
  ensureSheetHeaders(members, MEMBER_HEADERS);
  return {
    ss: ss,
    trips: getOrCreateSheet(ss, SHEET_TRIPS, TRIP_HEADERS),
    parts: getOrCreateSheet(ss, SHEET_PARTS, PART_HEADERS),
    members: members
  };
}

// 1행 머리말 중 비어 있는 칸만 채운다. (예전 5열 회원 명부에 6번째 'PIN' 머리말 추가)
function ensureSheetHeaders(sheet, headers) {
  if (sheet.getLastRow() === 0) return;
  var current = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  for (var i = 0; i < headers.length; i++) {
    if (!str(current[i]) && headers[i]) {
      sheet.getRange(1, i + 1).setValue(headers[i]).setFontWeight('bold');
    }
  }
}

function getOrCreateSheet(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/* ------------------------------------------------------------------ */
/* 읽기                                                                */
/* ------------------------------------------------------------------ */

function readAll() {
  var ctx = openContext();

  var tripRows = readRows(ctx.trips);
  ensureTripIds(ctx.trips, tripRows);

  var partRows = readRows(ctx.parts);
  var memberRows = readRows(ctx.members);

  // 참가자 명단 -> tripId 별 확정/대기/참석
  var byTrip = {};
  partRows.forEach(function (p) {
    var v = p.values;
    var tripId = str(v[C_PART.tripId]);
    if (!tripId) return;
    if (!byTrip[tripId]) byTrip[tripId] = { conf: [], wait: [], att: [], parts: [] };
    var name = str(v[C_PART.name]);
    if (!name) return;
    var bucket = byTrip[tripId];
    var isWait = str(v[C_PART.type]).indexOf('대기') >= 0;
    if (isWait) {
      if (bucket.wait.indexOf(name) < 0) bucket.wait.push(name);
    } else {
      if (bucket.conf.indexOf(name) < 0) bucket.conf.push(name);
    }
    if (isChecked(v[C_PART.attended]) && bucket.att.indexOf(name) < 0) {
      bucket.att.push(name);
    }
    // 명단 수정 화면(이름·구분·입금·비고)이 쓰는 행 단위 정보
    bucket.parts.push({
      name: name,
      type: isWait ? '대기' : '확정',
      paid: str(v[C_PART.paid]),
      attended: isChecked(v[C_PART.attended]),
      memo: str(v[C_PART.memo]),
      appliedAt: str(v[C_PART.appliedAt])
    });
  });

  var trips = [];
  var countFixes = [];
  tripRows.forEach(function (row) {
    var title = str(row.values[C_TRIP.title]);
    var id = str(row.values[C_TRIP.id]);
    if (!title && !id) return;
    if (!title) return;

    var bucket = byTrip[id] || { conf: [], wait: [], att: [], parts: [] };
    var cap = num(row.values[C_TRIP.cap]);
    var remain = cap > 0 ? Math.max(0, cap - bucket.conf.length) : '';

    trips.push({
      id: id,
      date: toDateStr(row.values[C_TRIP.date]),
      endDate: toDateStr(row.values[C_TRIP.endDate]),
      tide7: str(row.values[C_TRIP.tide7]),
      tide8: str(row.values[C_TRIP.tide8]),
      kind: str(row.values[C_TRIP.kind]) || '출조',
      title: title,
      status: statusCode(row.values[C_TRIP.status]),
      statusRaw: str(row.values[C_TRIP.status]) || '모집중',
      author: str(row.values[C_TRIP.author]),
      port: str(row.values[C_TRIP.port]),
      boat: str(row.values[C_TRIP.boat]),
      cost: costValue(row.values[C_TRIP.cost]),
      cap: cap,
      memo: str(row.values[C_TRIP.memo]),
      mapUrl: str(row.values[C_TRIP.map]),
      confirmed: bucket.conf,
      waitlist: bucket.wait,
      attended: bucket.att,
      participants: bucket.parts
    });

    // 일정표의 확정/대기/잔여 집계가 명단과 어긋나면 맞춰 준다
    var currentRemain = row.values[C_TRIP.remain];
    var currentRemainStr = (currentRemain === '' || currentRemain === null || currentRemain === undefined)
      ? '' : String(num(currentRemain));
    var newRemainStr = remain === '' ? '' : String(remain);
    if (num(row.values[C_TRIP.confCount]) !== bucket.conf.length ||
      num(row.values[C_TRIP.waitCount]) !== bucket.wait.length ||
      currentRemainStr !== newRemainStr) {
      countFixes.push([row.row, bucket.conf.length, bucket.wait.length, remain]);
    }
  });

  countFixes.forEach(function (fix) {
    ctx.trips.getRange(fix[0], C_TRIP.confCount + 1, 1, 3).setValues([[fix[1], fix[2], fix[3]]]);
  });

  var members = memberRows.filter(function (r) {
    return !!str(r.values[C_MEM.name]);
  }).map(function (r) {
    var v = r.values;
    var name = str(v[C_MEM.name]);
    return {
      id: 'm_' + name,
      name: name,
      role: str(v[C_MEM.role]) || '일반회원',
      status: str(v[C_MEM.status]) || '활성',
      joinDate: toDateStr(v[C_MEM.joinDate]),
      memo: str(v[C_MEM.memo]),
      hasPin: storedPinText(v[C_MEM.pin]) !== ''   // PIN 값·해시는 절대 내려보내지 않는다
    };
  });

  return {
    ok: true,
    trips: trips,
    members: members,
    updatedAt: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')
  };
}

function readRows(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, sheet.getLastColumn() || 1).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    out.push({ row: i + 2, values: values[i] });
  }
  return out;
}

// 출조ID가 비어 있는 기존 행에는 영구 ID를 채워 넣는다(한 번만 쓰면 이후 고정).
function ensureTripIds(sheet, tripRows) {
  var need = [];
  tripRows.forEach(function (r, i) {
    if (!str(r.values[C_TRIP.title])) return;
    if (str(r.values[C_TRIP.id])) return;
    var datePart = toDateStr(r.values[C_TRIP.date]).replace(/[^0-9]/g, '') || 'nodate';
    var candidate = 't_' + datePart + '_' + (r.row);
    need.push([r.row, candidate]);
    r.values[C_TRIP.id] = candidate;
  });
  if (!need.length) return;
  need.forEach(function (pair) {
    sheet.getRange(pair[0], C_TRIP.id + 1).setValue(pair[1]);
  });
}

/* ------------------------------------------------------------------ */
/* 쓰기 동작                                                           */
/* ------------------------------------------------------------------ */

function addTrip(ctx, trip) {
  var title = str(trip.title);
  if (!title) throw new Error('출조명이 필요합니다');
  var dateStr = toDateStr(trip.date);
  if (!dateStr) throw new Error('출조일이 필요합니다');

  var id = str(trip.id) || newId();
  var existingRow = findTripRow(ctx.trips, id);
  var values = [
    id,
    dateStr,
    toDateStr(trip.endDate),
    str(trip.tide7),
    str(trip.tide8),
    str(trip.kind) || '출조',
    title,
    statusLabel(trip.status) || '모집중',
    str(trip.author),
    str(trip.port),
    str(trip.boat),
    costValue(trip.cost),
    num(trip.cap) || '',
    0,
    0,
    '',
    str(trip.memo),
    mapUrlOf(trip)
  ];

  if (existingRow > 0) {
    ctx.trips.getRange(existingRow, 1, 1, values.length).setValues([values]);
    refreshTripCounts(ctx, existingRow);
    safeSyncCalendar(ctx, existingRow);
    return;
  }

  var insertAt = findInsertRow(ctx.trips, dateStr);
  ctx.trips.insertRowBefore(insertAt);
  ctx.trips.getRange(insertAt, 1, 1, values.length).setValues([values]);
  refreshTripCounts(ctx, insertAt);
  safeSyncCalendar(ctx, insertAt);
}

function applyTrip(ctx, tripId, name) {
  tripId = str(tripId);
  name = str(name);
  if (!tripId || !name) throw new Error('출조ID와 닉네임이 필요합니다');

  var tripRow = findTripRow(ctx.trips, tripId);
  if (tripRow < 0) throw new Error('출조를 찾을 수 없습니다: ' + tripId);

  if (findParticipantRows(ctx.parts, tripId, name).length) return; // 이미 신청됨

  var trip = readTripRow(ctx.trips, tripRow);
  var confCount = countParticipants(ctx.parts, tripId, 'conf');
  var isFull = trip.status === '마감' || (trip.cap > 0 && confCount >= trip.cap);
  var type = isFull ? '대기' : '확정';

  ctx.parts.appendRow([
    tripId,
    trip.date,
    trip.title,
    name,
    type,
    '',
    '',
    nowStamp(),
    ''
  ]);
  refreshTripCounts(ctx, tripRow);
  safeSyncCalendar(ctx, tripRow);
}

function cancelTrip(ctx, tripId, name) {
  tripId = str(tripId);
  name = str(name);
  if (!tripId || !name) throw new Error('출조ID와 닉네임이 필요합니다');
  var rows = findParticipantRows(ctx.parts, tripId, name);
  for (var i = rows.length - 1; i >= 0; i--) {
    ctx.parts.deleteRow(rows[i]);
  }
  var tripRow = findTripRow(ctx.trips, tripId);
  if (tripRow > 0) {
    refreshTripCounts(ctx, tripRow);
    safeSyncCalendar(ctx, tripRow);
  }
}

function updateAttendance(ctx, tripId, name, attended) {
  tripId = str(tripId);
  name = str(name);
  if (!tripId || !name) throw new Error('출조ID와 닉네임이 필요합니다');
  var rows = findParticipantRows(ctx.parts, tripId, name);
  if (!rows.length) throw new Error('명단에 없는 참가자입니다: ' + name);
  rows.forEach(function (row) {
    ctx.parts.getRange(row, C_PART.attended + 1).setValue(attended ? 'O' : '');
  });
}

// 운영진이 명단의 한 사람을 직접 고친다: 이름(닉네임)·구분(확정/대기)·입금상태·비고.
// 넘어온 값만 바꾸고, 나머지 시트 값은 그대로 둔다. 출조일·출조명은 출조 쪽 값을 따른다.
function editParticipant(ctx, tripId, name, p) {
  tripId = str(tripId);
  name = str(name);
  p = p || {};
  if (!tripId || !name) throw new Error('출조ID와 닉네임이 필요합니다');

  var rows = findParticipantRows(ctx.parts, tripId, name);
  if (!rows.length) throw new Error('명단에 없는 참가자입니다: ' + name);

  var newName = p.name !== undefined ? str(p.name) : name;
  if (!newName) throw new Error('닉네임이 필요합니다');
  if (newName !== name && findParticipantRows(ctx.parts, tripId, newName).length) {
    throw new Error('이미 명단에 있는 이름입니다: ' + newName);
  }
  var type = '';
  if (p.type !== undefined) type = str(p.type).indexOf('대기') >= 0 ? '대기' : '확정';

  rows.forEach(function (row) {
    if (newName !== name) ctx.parts.getRange(row, C_PART.name + 1).setValue(newName);
    if (type) ctx.parts.getRange(row, C_PART.type + 1).setValue(type);
    if (p.paid !== undefined) ctx.parts.getRange(row, C_PART.paid + 1).setValue(str(p.paid));
    if (p.memo !== undefined) ctx.parts.getRange(row, C_PART.memo + 1).setValue(str(p.memo));
  });

  var tripRow = findTripRow(ctx.trips, tripId);
  if (tripRow > 0) {
    refreshTripCounts(ctx, tripRow);
    safeSyncCalendar(ctx, tripRow);
  }
}

// 기존 출조의 내용을 고친다. 넘어온 값만 바꾸고, 나머지는 시트에 있던 값을 그대로 둔다.
// 출조일·출조명이 바뀌면 참가자 명단의 같은 출조ID 행들도 함께 고친다.
function editTrip(ctx, tripId, trip) {
  tripId = str(tripId);
  if (!tripId) throw new Error('출조ID가 필요합니다');
  var tripRow = findTripRow(ctx.trips, tripId);
  if (tripRow < 0) throw new Error('출조를 찾을 수 없습니다: ' + tripId);

  var before = readTripRowFull(ctx.trips, tripRow);

  var title = trip.title !== undefined ? str(trip.title) : before.title;
  if (!title) throw new Error('출조명이 필요합니다');
  var dateStr = trip.date !== undefined ? toDateStr(trip.date) : before.date;
  if (!dateStr) throw new Error('출조일이 필요합니다');

  var values = [
    tripId,
    dateStr,
    trip.endDate !== undefined ? toDateStr(trip.endDate) : before.endDate,
    trip.tide7 !== undefined ? str(trip.tide7) : before.tide7,
    trip.tide8 !== undefined ? str(trip.tide8) : before.tide8,
    trip.kind !== undefined && str(trip.kind) ? str(trip.kind) : before.kind,
    title,
    trip.status !== undefined ? (statusLabel(trip.status) || before.statusRaw) : before.statusRaw,
    trip.author !== undefined ? str(trip.author) : before.author,
    trip.port !== undefined ? str(trip.port) : before.port,
    trip.boat !== undefined ? str(trip.boat) : before.boat,
    trip.cost !== undefined ? costValue(trip.cost) : before.cost,
    trip.cap !== undefined ? (num(trip.cap) || '') : before.cap,
    before.confCount,
    before.waitCount,
    before.remain,
    trip.memo !== undefined ? str(trip.memo) : before.memo,
    ''
  ];

  // 네이버 지도 링크: 직접 넘겨 주면 그것을, 아니면 주소가 바뀌었을 때만 새로 만든다.
  var mapUrl = '';
  if (trip.mapUrl !== undefined) mapUrl = str(trip.mapUrl);
  else if (trip.map !== undefined) mapUrl = str(trip.map);
  else if (values[C_TRIP.port] !== before.port || values[C_TRIP.boat] !== before.boat || title !== before.title) {
    mapUrl = mapUrlOf({ port: values[C_TRIP.port], boat: values[C_TRIP.boat], title: title });
  } else {
    mapUrl = before.mapUrl;
  }
  values[C_TRIP.map] = mapUrl;

  ctx.trips.getRange(tripRow, 1, 1, values.length).setValues([values]);

  // 출조일·출조명이 바뀌면 참가자 명단도 맞춘다.
  if (dateStr !== before.date || title !== before.title) {
    readRows(ctx.parts).forEach(function (r) {
      if (str(r.values[C_PART.tripId]) !== tripId) return;
      ctx.parts.getRange(r.row, C_PART.date + 1, 1, 2).setValues([[dateStr, title]]);
    });
  }

  // 확정/대기/잔여를 명단 기준으로 다시 맞춘다.
  refreshTripCounts(ctx, tripRow);
  safeSyncCalendar(ctx, tripRow);
}

function deleteTrip(ctx, tripId) {
  tripId = str(tripId);
  if (!tripId) throw new Error('출조ID가 필요합니다');
  var before = null;
  var tripRow = findTripRow(ctx.trips, tripId);
  if (tripRow > 0) before = readTripRowFull(ctx.trips, tripRow);
  var partRows = [];
  readRows(ctx.parts).forEach(function (r) {
    if (str(r.values[C_PART.tripId]) === tripId) partRows.push(r.row);
  });
  for (var i = partRows.length - 1; i >= 0; i--) {
    ctx.parts.deleteRow(partRows[i]);
  }
  if (tripRow > 0) ctx.trips.deleteRow(tripRow);

  // 시트에서 지운 뒤 캘린더의 같은 출조 일정도 지운다
  safeDeleteCalendarEvent(tripId, before ? before.date : '', before ? before.endDate : '');
}

function upsertMember(ctx, member, createOnly) {
  var name = str(member.name);
  if (!name) throw new Error('닉네임이 필요합니다');
  var row = findMemberRow(ctx.members, name);
  if (row > 0) {
    if (createOnly) return;
    var current = ctx.members.getRange(row, 1, 1, MEMBER_HEADERS.length).getValues()[0];
    ctx.members.getRange(row, 1, 1, MEMBER_HEADERS.length).setValues([[
      name,
      str(member.role) || str(current[C_MEM.role]) || '일반회원',
      str(member.status) || str(current[C_MEM.status]) || '활성',
      member.joinDate !== undefined && member.joinDate !== '' ? toDateStr(member.joinDate) : str(current[C_MEM.joinDate]),
      member.memo !== undefined ? str(member.memo) : str(current[C_MEM.memo]),
      str(current[C_MEM.pin])   // 기존 PIN 은 그대로 둔다 (덮어쓰지 않음)
    ]]);
    return;
  }
  ctx.members.appendRow([
    name,
    normalizeRole(member.role),
    str(member.status) || '활성',
    member.joinDate ? toDateStr(member.joinDate) : toDateStr(new Date()),
    str(member.memo),
    ''
  ]);
}

function deleteMember(ctx, name) {
  name = str(name);
  if (!name) throw new Error('닉네임이 필요합니다');
  var row = findMemberRow(ctx.members, name);
  if (row > 0) ctx.members.deleteRow(row);
}

/* ------------------------------------------------------------------ */
/* 4자리 PIN 로그인                                                    */
/* ------------------------------------------------------------------ */

// 닉네임 비교용 키: 마침표는 지우고 띄어쓰기는 하나로 ('이정연 82. 평택' = '이정연 82 평택')
function memberKey(v) {
  return String(v === null || v === undefined ? '' : v).replace(/\./g, ' ').replace(/\s+/g, ' ').trim();
}

function normalizePin(v) {
  var s = str(v);
  return /^\d{4}$/.test(s) ? s : '';
}

// 시트 칸 값 → PIN 문자열. 숫자로 저장되어 앞의 0이 사라졌으면 4자리로 되살린다 (예: 123 → 0123)
function storedPinText(raw) {
  if (raw === null || raw === undefined) return '';
  if (typeof raw === 'number') {
    var n = Math.round(raw);
    if (n >= 0 && n <= 9999) return ('0000' + n).slice(-4);
    return String(raw);
  }
  var s = String(raw).trim();
  if (/^\d{1,4}$/.test(s)) return ('0000' + s).slice(-4);
  return s;
}

// 회원별 PIN 해시 (시트에는 이 값이 들어가고, 시트를 봐도 PIN 숫자는 알 수 없다)
function pinDigest(name, pin) {
  var raw = 'heotcham-pin-v1|' + memberKey(name) + '|' + pin;
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < bytes.length; i++) {
    var b = bytes[i] & 0xff;
    hex += (b < 16 ? '0' : '') + b.toString(16);
  }
  return PIN_HASH_PREFIX + hex;
}

// 해시로 저장된 PIN 이면 해시를 비교하고, 운영진이 시트에 직접 넣은 4자리 숫자면 그 값과 비교한다
function pinMatches(storedRaw, name, pin) {
  var s = storedPinText(storedRaw);
  if (!s) return false;
  if (s.indexOf(PIN_HASH_PREFIX) === 0) return s === pinDigest(name, pin);
  return s === pin;
}

// 회원 명부에서 닉네임 키가 같은 행을 찾아 돌려준다 (없으면 null)
function findMemberRecord(sheet, name) {
  var key = memberKey(name);
  if (!key) return null;
  var rows = readRows(sheet);
  var first = null;
  for (var i = 0; i < rows.length; i++) {
    var v = rows[i].values;
    var nm = str(v[C_MEM.name]);
    if (!nm || memberKey(nm) !== key) continue;
    var rec = {
      row: rows[i].row,
      name: nm,
      role: str(v[C_MEM.role]) || '일반회원',
      status: str(v[C_MEM.status]) || '활성',
      pinRaw: v[C_MEM.pin],
      hasPin: storedPinText(v[C_MEM.pin]) !== ''
    };
    // 마침표·띄어쓰기만 다른 같은 이름이 두 줄이면 PIN 이 있는 줄을 우선한다
    if (rec.hasPin) return rec;
    if (!first) first = rec;
  }
  return first;
}

function writePinCell(sheet, row, name, pin) {
  var cell = sheet.getRange(row, C_MEM.pin + 1);
  cell.setNumberFormat('@'); // '0123' 처럼 0으로 시작하는 PIN 도 글자 그대로
  cell.setValue(pin ? pinDigest(name, pin) : '');
}

function isStaffRole(role) {
  return STAFF_ROLES.indexOf(str(role).replace(/\s+/g, '')) >= 0;
}

function pinFailKey(name) {
  return 'pinfail_' + memberKey(name);
}

function pinLockLeftMs(name) {
  try {
    var raw = CacheService.getScriptCache().get(pinFailKey(name));
    if (!raw) return 0;
    var o = JSON.parse(raw);
    if (o && o.lockUntil && o.lockUntil > Date.now()) return o.lockUntil - Date.now();
  } catch (e) {}
  return 0;
}

function pinFailAdd(name) {
  try {
    var cache = CacheService.getScriptCache();
    var k = pinFailKey(name);
    var o = { n: 0 };
    try { o = JSON.parse(cache.get(k) || '') || { n: 0 }; } catch (ignore) { o = { n: 0 }; }
    o.n = (o.n || 0) + 1;
    if (o.n >= PIN_MAX_FAILS) o.lockUntil = Date.now() + PIN_LOCK_MS;
    cache.put(k, JSON.stringify(o), Math.ceil(PIN_LOCK_MS / 1000));
    return o;
  } catch (e) { return { n: 0 }; }
}

function pinFailClear(name) {
  try { CacheService.getScriptCache().remove(pinFailKey(name)); } catch (e) {}
}

// PIN 로그인: 시트의 PIN 칸이 비어 있으면 입력한 4자리 숫자를 새 PIN 으로 저장한다.
// 명부에 없는 닉네임이면 일반회원으로 명부에 새로 올리고 PIN 을 저장한다(새 회원 가입).
function loginWithPin(ctx, rawName, rawPin) {
  var name = str(rawName);
  if (!name) return { ok: false, error: '닉네임을 입력해 주세요.' };
  if (name.length > 40) return { ok: false, error: '닉네임이 너무 깁니다.' };
  var pin = normalizePin(rawPin);
  if (!pin) return { ok: false, error: '4자리 숫자 PIN을 입력해 주세요.' };

  var left = pinLockLeftMs(name);
  if (left > 0) {
    return { ok: false, error: 'PIN을 여러 번 잘못 입력해 잠시 잠겼습니다. ' + Math.max(1, Math.ceil(left / 60000)) + '분 뒤 다시 시도해 주세요.' };
  }

  var hit = findMemberRecord(ctx.members, name);
  if (!hit) {
    // 새 회원: 일반회원으로 명부에 추가하고 이번 PIN 을 설정
    var newRow = ctx.members.getLastRow() + 1;
    ctx.members.getRange(newRow, 1, 1, MEMBER_HEADERS.length).setValues([[name, '일반회원', '활성', toDateStr(new Date()), '', '']]);
    writePinCell(ctx.members, newRow, name, pin);
    pinFailClear(name);
    return loginSuccess(ctx, { name: name, role: '일반회원', status: '활성' }, true, true);
  }

  if (!hit.hasPin) {
    // 첫 로그인: 앞으로 쓸 PIN 을 새로 정한다
    writePinCell(ctx.members, hit.row, hit.name, pin);
    pinFailClear(hit.name);
    return loginSuccess(ctx, { name: hit.name, role: hit.role, status: hit.status }, true, false);
  }

  if (pinMatches(hit.pinRaw, hit.name, pin)) {
    pinFailClear(hit.name);
    return loginSuccess(ctx, { name: hit.name, role: hit.role, status: hit.status }, false, false);
  }

  pinFailAdd(name);
  return { ok: false, error: 'PIN 번호가 일치하지 않습니다.' };
}

function loginSuccess(ctx, member, isNewPin, isNewMember) {
  var out = readAll();
  out.ok = true;
  out.action = 'loginWithPin';
  out.member = { name: member.name, role: member.role, status: member.status };
  out.isNewPin = !!isNewPin;
  out.isNewMember = !!isNewMember;
  return out;
}

// 본인 PIN 변경: 현재 PIN 이 맞아야 바꾼다
function changePin(ctx, rawName, rawCurrent, rawNew) {
  var name = str(rawName);
  var cur = normalizePin(rawCurrent);
  var next = normalizePin(rawNew);
  if (!name) throw new Error('로그인이 필요합니다.');
  if (!cur) throw new Error('현재 PIN 4자리를 입력해 주세요.');
  if (!next) throw new Error('새 PIN은 4자리 숫자로 입력해 주세요.');
  var hit = findMemberRecord(ctx.members, name);
  if (!hit) throw new Error('회원 명부에서 닉네임을 찾을 수 없습니다.');
  if (!hit.hasPin) throw new Error('아직 PIN이 설정되지 않았습니다. 먼저 로그인하며 PIN을 설정해 주세요.');
  var left = pinLockLeftMs(hit.name);
  if (left > 0) throw new Error('PIN을 여러 번 잘못 입력해 잠시 잠겼습니다. ' + Math.max(1, Math.ceil(left / 60000)) + '분 뒤 다시 시도해 주세요.');
  if (!pinMatches(hit.pinRaw, hit.name, cur)) {
    pinFailAdd(hit.name);
    throw new Error('현재 PIN이 일치하지 않습니다.');
  }
  if (cur === next) throw new Error('현재 PIN과 다른 숫자로 정해 주세요.');
  writePinCell(ctx.members, hit.row, hit.name, next);
  pinFailClear(hit.name);
}

// 운영진이 다른 회원의 PIN 을 초기화한다: 운영진 본인의 PIN 이 맞아야 한다
function resetPin(ctx, rawTarget, rawActor, rawActorPin) {
  var target = str(rawTarget);
  var actor = str(rawActor);
  var pin = normalizePin(rawActorPin);
  if (!target) throw new Error('초기화할 회원을 선택해 주세요.');
  if (!actor) throw new Error('운영진 확인이 필요합니다.');
  if (!pin) throw new Error('운영진 본인 PIN 4자리를 입력해 주세요.');
  var actorRec = findMemberRecord(ctx.members, actor);
  if (!actorRec) throw new Error('운영진 정보를 찾을 수 없습니다.');
  if (!isStaffRole(actorRec.role)) throw new Error('운영진만 PIN을 초기화할 수 있습니다.');
  if (pinLockLeftMs(actorRec.name) > 0) throw new Error('PIN을 여러 번 잘못 입력해 잠시 잠겼습니다. 잠시 뒤 다시 시도해 주세요.');
  if (!actorRec.hasPin || !pinMatches(actorRec.pinRaw, actorRec.name, pin)) {
    pinFailAdd(actorRec.name);
    throw new Error('운영진 PIN이 일치하지 않습니다.');
  }
  var hit = findMemberRecord(ctx.members, target);
  if (!hit) throw new Error('회원을 찾을 수 없습니다: ' + target);
  writePinCell(ctx.members, hit.row, hit.name, '');
  return hit.name;
}

/* ------------------------------------------------------------------ */
/* 조회 도우미                                                         */
/* ------------------------------------------------------------------ */

function findTripRow(sheet, tripId) {
  var last = sheet.getLastRow();
  if (last < 2) return -1;
  var ids = sheet.getRange(2, C_TRIP.id + 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (str(ids[i][0]) === tripId) return i + 2;
  }
  return -1;
}

function readTripRow(sheet, row) {
  var v = sheet.getRange(row, 1, 1, TRIP_HEADERS.length).getValues()[0];
  return {
    id: str(v[C_TRIP.id]),
    date: toDateStr(v[C_TRIP.date]),
    title: str(v[C_TRIP.title]),
    status: str(v[C_TRIP.status]),
    cap: num(v[C_TRIP.cap])
  };
}

function readTripRowFull(sheet, row) {
  var v = sheet.getRange(row, 1, 1, TRIP_HEADERS.length).getValues()[0];
  return {
    id: str(v[C_TRIP.id]),
    date: toDateStr(v[C_TRIP.date]),
    endDate: toDateStr(v[C_TRIP.endDate]),
    tide7: str(v[C_TRIP.tide7]),
    tide8: str(v[C_TRIP.tide8]),
    kind: str(v[C_TRIP.kind]) || '출조',
    title: str(v[C_TRIP.title]),
    statusRaw: str(v[C_TRIP.status]) || '모집중',
    author: str(v[C_TRIP.author]),
    port: str(v[C_TRIP.port]),
    boat: str(v[C_TRIP.boat]),
    cost: costValue(v[C_TRIP.cost]),
    cap: num(v[C_TRIP.cap]),
    confCount: num(v[C_TRIP.confCount]),
    waitCount: num(v[C_TRIP.waitCount]),
    remain: v[C_TRIP.remain],
    memo: str(v[C_TRIP.memo]),
    mapUrl: str(v[C_TRIP.map])
  };
}

function findInsertRow(sheet, dateStr) {
  var last = sheet.getLastRow();
  if (last < 2) return 2;
  var dates = sheet.getRange(2, C_TRIP.date + 1, last - 1, 1).getValues();
  for (var i = 0; i < dates.length; i++) {
    var d = toDateStr(dates[i][0]);
    if (!str(sheet.getRange(i + 2, C_TRIP.title + 1).getValue())) return i + 2; // 빈 행 재사용
    if (d && d > dateStr) return i + 2;
  }
  return last + 1;
}

function findParticipantRows(sheet, tripId, name) {
  var rows = [];
  readRows(sheet).forEach(function (r) {
    if (str(r.values[C_PART.tripId]) === tripId && str(r.values[C_PART.name]) === name) {
      rows.push(r.row);
    }
  });
  return rows;
}

function countParticipants(sheet, tripId, type) {
  var n = 0;
  readRows(sheet).forEach(function (r) {
    if (str(r.values[C_PART.tripId]) !== tripId) return;
    var isWait = str(r.values[C_PART.type]).indexOf('대기') >= 0;
    if (type === 'wait' ? isWait : !isWait) n++;
  });
  return n;
}

function findMemberRow(sheet, name) {
  var last = sheet.getLastRow();
  if (last < 2) return -1;
  var names = sheet.getRange(2, C_MEM.name + 1, last - 1, 1).getValues();
  for (var i = 0; i < names.length; i++) {
    if (str(names[i][0]) === name) return i + 2;
  }
  return -1;
}

// 일정표의 확정·대기·잔여를 명단 기준으로 다시 계산하고, 비고에 확정 명단을 적는다.
// 비고는 자동으로 다시 쓰이므로, 손으로 적어 둔 다른 메모(장소 안내 등)는 지우지 않고 뒤에 남긴다.
function refreshTripCounts(ctx, tripRow) {
  var trip = readTripRow(ctx.trips, tripRow);
  var conf = countParticipants(ctx.parts, trip.id, 'conf');
  var wait = countParticipants(ctx.parts, trip.id, 'wait');
  var remain = trip.cap > 0 ? Math.max(0, trip.cap - conf) : '';
  ctx.trips.getRange(tripRow, C_TRIP.confCount + 1, 1, 3).setValues([[conf, wait, remain]]);
  writeRosterMemo(ctx, tripRow, trip.id);
}

// 모든 출조의 확정/대기/잔여·비고를 다시 계산하고 캘린더도 맞춘다 (한 번에 정리할 때)
function refreshAll(ctx) {
  var rows = [];
  readRows(ctx.trips).forEach(function (r) {
    if (str(r.values[C_TRIP.title])) rows.push(r.row);
  });
  for (var i = 0; i < rows.length; i++) {
    refreshTripCounts(ctx, rows[i]);
    safeSyncCalendar(ctx, rows[i]);
  }
  return rows.length;
}

/* ------------------------------------------------------------------ */
/* 비고(확정 명단) 자동 정리                                           */
/* ------------------------------------------------------------------ */

// 확정 명단을 5명씩 한 줄로 끊어 적는다
function rosterMemoText(confNames) {
  var names = (confNames || []).filter(function (n) { return !!str(n); });
  if (!names.length) return '';
  var lines = [];
  for (var i = 0; i < names.length; i += 5) {
    lines.push(names.slice(i, i + 5).join(' '));
  }
  return lines.join('\n');
}

// 이 출조의 확정 이름들 (명단 순서 그대로, 중복 없이)
function confirmedNames(sheet, tripId) {
  var names = [];
  readRows(sheet).forEach(function (r) {
    if (str(r.values[C_PART.tripId]) !== tripId) return;
    if (str(r.values[C_PART.type]).indexOf('대기') >= 0) return;
    var nm = str(r.values[C_PART.name]);
    if (nm && names.indexOf(nm) < 0) names.push(nm);
  });
  return names;
}

// 지금까지 시트에 나온 모든 닉네임 (길이 긴 것 먼저) — 비고에서 이름만 있는 줄을 골라내는 데 쓴다
function knownNicknames(ctx) {
  var names = [];
  function add(n) {
    n = str(n);
    if (n && names.indexOf(n) < 0) names.push(n);
  }
  readRows(ctx.members).forEach(function (r) { add(r.values[C_MEM.name]); });
  readRows(ctx.parts).forEach(function (r) { add(r.values[C_PART.name]); });
  names.sort(function (a, b) { return b.length - a.length; });
  return names;
}

// 비고에서 '이름만 적힌 줄'(자동으로 채운 명단)을 빼고, 손으로 적은 메모만 남긴다
// 1) 아는 닉네임을 통째로 지우고 2) 남은 토막이 닉네임의 앞부분(예: '이정연' ← '이정연 82 평택')이면 함께 지운다
function memoExtraLines(memo, names) {
  var out = [];
  String(memo || '').split(/\r?\n/).forEach(function (line) {
    var text = String(line).trim();
    if (!text) return;
    var rest = text;
    names.forEach(function (n) { if (n) rest = rest.split(n).join(' '); });
    rest = rest.replace(/[,、·\/]/g, ' ').replace(/\s+/g, ' ').trim();
    if (rest) {
      var left = rest.split(' ').filter(function (tok) {
        if (!tok) return false;
        for (var i = 0; i < names.length; i++) {
          if (names[i].indexOf(tok) === 0) return false;
        }
        return true;
      });
      rest = left.join(' ').trim();
    }
    if (rest) out.push(text);
  });
  return out;
}

function writeRosterMemo(ctx, tripRow, tripId) {
  var conf = confirmedNames(ctx.parts, tripId);
  var summary = rosterMemoText(conf);
  var names = knownNicknames(ctx).slice();
  conf.forEach(function (n) { if (names.indexOf(n) < 0) names.push(n); });
  names.sort(function (a, b) { return b.length - a.length; });

  var current = str(ctx.trips.getRange(tripRow, C_TRIP.memo + 1).getValue());
  var extras = memoExtraLines(current, names);
  var next = [summary].concat(extras).filter(function (s) { return !!s; }).join('\n');
  if (next !== current) {
    ctx.trips.getRange(tripRow, C_TRIP.memo + 1).setValue(next);
  }
}

/* ------------------------------------------------------------------ */
/* 구글 캘린더 연동                                                     */
/* ------------------------------------------------------------------ */

// 캘린더에서 이 출조를 찾는 표식 — 일정 설명 끝에 붙는다
const CAL_TAG = '[tripId:';

function calTag(tripId) { return CAL_TAG + tripId + ']'; }

// 'yyyy-MM-dd' -> 그 날 낮 12시 (자정 기준 계산으로 날짜가 하루 밀리지 않게)
function parseDay(s) {
  var m = String(s || '').match(/^(\d{4})[-.\/](\d{1,2})[-.\/](\d{1,2})/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
}

function dayAfter(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1, 0, 0, 0);
}

function wonText(v) {
  var n = num(v);
  if (!n) return '-';
  return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '원';
}

// 캘린더에 쓸 제목: [마감 21/21] 타이라바 / 정원이 없으면 [모집중] 아일랜드
function calTitle(t, confCount) {
  var status = str(t.statusRaw) || '모집중';
  var head = t.cap > 0 ? status + ' ' + confCount + '/' + t.cap : status;
  return '[' + head + '] ' + str(t.title);
}

function calDescription(t, conf, wait) {
  var lines = [];
  if (str(t.port)) lines.push('출항지: ' + str(t.port));
  if (str(t.boat)) lines.push('선사: ' + str(t.boat));
  lines.push('선비: ' + wonText(t.cost));
  lines.push('확정: ' + conf.length + (t.cap > 0 ? '/' + t.cap : '') + '명');
  lines.push('확정명단: ' + (conf.length ? conf.join(', ') : '없음'));
  if (wait.length) lines.push('대기(' + wait.length + '): ' + wait.join(', '));
  if (str(t.memo)) {
    // 비고에 손으로 적은 메모가 있으면 함께 보여 준다 (자동 명단 줄은 뺀다)
    var extras = memoExtraLines(t.memo, conf);
    if (extras.length) lines.push('메모: ' + extras.join(' / '));
  }
  lines.push(calTag(t.id));
  return lines.join('\n');
}

// 이 출조의 캘린더 정보(명단 포함)를 읽는다
function readTripForCalendar(ctx, tripRow) {
  var t = readTripRowFull(ctx.trips, tripRow);
  var conf = [], wait = [];
  readRows(ctx.parts).forEach(function (r) {
    if (str(r.values[C_PART.tripId]) !== t.id) return;
    var nm = str(r.values[C_PART.name]);
    if (!nm) return;
    if (str(r.values[C_PART.type]).indexOf('대기') >= 0) {
      if (wait.indexOf(nm) < 0) wait.push(nm);
    } else if (conf.indexOf(nm) < 0) {
      conf.push(nm);
    }
  });
  t.confirmed = conf;
  t.waitlist = wait;
  return t;
}

// 출조일 주변에서 [tripId:...] 표식이 있는 일정을 찾는다
function findCalendarEvent(cal, tripId, start, endExcl, padDays) {
  var pad = (padDays || 10) * 86400000;
  var from = new Date(start.getTime() - pad);
  var to = new Date(endExcl.getTime() + pad);
  var tag = calTag(tripId);
  var events = cal.getEvents(from, to);
  for (var i = 0; i < events.length; i++) {
    var desc = '';
    try { desc = events[i].getDescription() || ''; } catch (ignore) {}
    if (desc.indexOf(tag) >= 0) return events[i];
  }
  return null;
}

// 한 출조를 캘린더에 반영한다. 표식이 있는 일정이 있으면 고치고, 없으면 새로 만든다.
// 종일 일정의 종료일은 캘린더 규칙상 '마지막 날 다음 날'이다.
function syncTripToCalendar(ctx, tripRow) {
  var cal = CalendarApp.getDefaultCalendar();
  if (!cal) return '';
  var t = readTripForCalendar(ctx, tripRow);
  if (!t.id || !t.title) return '';

  var start = parseDay(t.date);
  if (!start) return '';
  var lastDay = (t.endDate && t.endDate > t.date) ? parseDay(t.endDate) : null;
  if (!lastDay) lastDay = start;
  var endExcl = dayAfter(lastDay);

  var title = calTitle(t, t.confirmed.length);
  var desc = calDescription(t, t.confirmed, t.waitlist);
  var loc = str(t.port) || str(t.boat);
  var opts = { description: desc, location: loc };

  var existing = findCalendarEvent(cal, t.id, start, endExcl, 10);
  if (!existing) {
    var made = cal.createAllDayEvent(title, start, endExcl, opts);
    return made ? made.getId() : '';
  }
  if (existing.isAllDayEvent && existing.isAllDayEvent()) {
    existing.setAllDayDates(start, endExcl);
  } else {
    // 종일 일정이 아니게 되어 있으면 같은 표식으로 다시 만든다
    existing.deleteEvent();
    var recreated = cal.createAllDayEvent(title, start, endExcl, opts);
    return recreated ? recreated.getId() : '';
  }
  existing.setTitle(title);
  existing.setDescription(desc);
  existing.setLocation(loc);
  return existing.getId();
}

// 출조를 지울 때 캘린더의 같은 일정도 지운다 (날짜가 바뀌었을 수 있어 앞뒤로 넓게 찾는다)
function deleteTripFromCalendar(tripId, dateStr, endDateStr) {
  var cal = CalendarApp.getDefaultCalendar();
  if (!cal || !str(tripId)) return 0;
  var start = parseDay(dateStr) || new Date();
  var lastDay = (endDateStr && endDateStr > dateStr) ? parseDay(endDateStr) : start;
  if (!lastDay) lastDay = start;
  var from = new Date(start.getTime() - 60 * 86400000);
  var to = new Date(lastDay.getTime() + 60 * 86400000);
  var tag = calTag(tripId);
  var events = cal.getEvents(from, to);
  var removed = 0;
  for (var i = events.length - 1; i >= 0; i--) {
    var desc = '';
    try { desc = events[i].getDescription() || ''; } catch (ignore) {}
    if (desc.indexOf(tag) >= 0) {
      try { events[i].deleteEvent(); removed++; } catch (ignore) {}
    }
  }
  return removed;
}

// 캘린더 오류(미승인 권한·할당량)가 시트 저장을 막지 않게 감싼다
function safeSyncCalendar(ctx, tripRow) {
  try {
    syncTripToCalendar(ctx, tripRow);
  } catch (e) {
    try { console.log('캘린더 동기화 건너뜀: ' + errText(e)); } catch (ignore) {}
  }
}

// 편집기에서 실행해 캘린더 권한을 확인·승인할 때 쓰는 도우미 (인자 없이 실행 가능)
function testCalendar() {
  var cal = CalendarApp.getDefaultCalendar();
  return 'ok: ' + cal.getName() + ' / ' + cal.getTimeZone();
}

function safeDeleteCalendarEvent(tripId, dateStr, endDateStr) {
  try {
    deleteTripFromCalendar(tripId, dateStr, endDateStr);
  } catch (e) {
    try { console.log('캘린더 일정 삭제 건너뜀: ' + errText(e)); } catch (ignore) {}
  }
}

/* ------------------------------------------------------------------ */
/* 값 변환                                                             */
/* ------------------------------------------------------------------ */

function str(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return toDateStr(v);
  return String(v).trim();
}

function num(v) {
  if (v === null || v === undefined || v === '') return 0;
  var n = Number(String(v).replace(/[^0-9.-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function costValue(v) {
  if (v === null || v === undefined || v === '') return '';
  var n = num(v);
  if (n > 0) return n;
  return str(v);
}

function toDateStr(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  var s = String(v).trim();
  var m = s.match(/^([0-9]{4})[-./]([0-9]{1,2})[-./]([0-9]{1,2})/);
  if (m) {
    return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  }
  return s;
}

function nowStamp() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
}

function statusCode(v) {
  var s = str(v);
  if (s === '모집전') return 'pre';
  if (s === '마감') return 'full';
  return 'open';
}

function statusLabel(v) {
  var s = str(v);
  if (s === 'pre' || s === '모집전') return '모집전';
  if (s === 'full' || s === '마감') return '마감';
  if (s === 'open' || s === '모집중') return '모집중';
  return s;
}

function isChecked(v) {
  if (v === true) return true;
  if (v === false || v === null || v === undefined) return false;
  var s = String(v).trim().toUpperCase();
  return ['O', 'Y', 'YES', 'TRUE', '1', '✅', '참석', '참석완료', '예'].indexOf(s) >= 0;
}

function normalizeRole(v) {
  var s = str(v);
  if (!s) return '일반회원';
  s = s.replace(/ /g, '');
  if (s === '일반회원') return '일반회원';
  return s;
}

function mapUrlOf(trip) {
  // 카카오맵 대신 네이버 지도 검색 링크를 저장한다. (화면에서는 기기(PC/휴대폰)에 맞춰 다시 만든다)
  var q = str(trip.port) || str(trip.boat) || str(trip.title) || '낚시';
  return 'https://map.naver.com/p/search/' + encodeURIComponent(q);
}

function newId() {
  return 't_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + '_' + Math.floor(Math.random() * 9000 + 1000);
}

/* ================================================================== */
/* 단체티·모자 신청 (별도 시트)                                        */
/* ================================================================== */

const SHEET_GOODS = '신청 현황';

const GOODS_HEADERS = ['신청ID', '신청일시', '이름', '연락처', '품목', '사이즈', '수량', '이니셜',
  '수령방법', '배송주소', '기본단가', '사이즈추가금', '이니셜추가금', '배송비',
  '합계금액', '입금상태', '비고'];

// 열 위치(0부터) — 시트 '신청 현황' 머리말과 같은 순서
const C_GOODS = {
  id: 0, at: 1, name: 2, phone: 3, item: 4, size: 5, qty: 6, initial: 7,
  delivery: 8, address: 9, unit: 10, sizeAdd: 11, initAdd: 12, ship: 13,
  total: 14, paid: 15, memo: 16
};

const GOODS_HAT = '하드볼캡(블랙)';
const GOODS_PRICE = { '긴팔티': 45000, '반팔티': 42000, '하드볼캡(블랙)': 25000 };
const GOODS_SIZE_ADD = { '90': 0, '95': 0, '100': 0, '105': 0, '110': 0, '115': 8000, '120': 13000, '125': 13000, '130': 16000 };
const GOODS_INITIAL_ADD = { '없음': 0, '1개': 5000, '2개': 10000 };
const GOODS_SHIP = 3500;     // 단체티 개별배송 (배송지당)
const GOODS_SHIP_HAT = 3300; // 단체모자 개별배송

// 신청일시: 시트가 날짜로 바꿔 저장했어도 'yyyy-MM-dd HH:mm' 로 돌려준다
function goodsStamp(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  return str(v);
}

function openGoodsSheet() {
  var ss = SpreadsheetApp.openById(GOODS_SHEET_ID);
  var sheet = ss.getSheetByName(SHEET_GOODS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_GOODS, 0);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, GOODS_HEADERS.length).setValues([GOODS_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readGoodsAll(action) {
  var sheet = openGoodsSheet();
  var orders = [];
  readRows(sheet).forEach(function (row) {
    var v = row.values;
    var name = str(v[C_GOODS.name]);
    var id = str(v[C_GOODS.id]);
    if (!name && !id) return;
    if (!id) {
      id = 'g_' + row.row;
      sheet.getRange(row.row, C_GOODS.id + 1).setValue(id);
    }
    var item = normalizeItem(v[C_GOODS.item]);
    var qty = num(v[C_GOODS.qty]) || 1;
    orders.push({
      id: id,
      at: goodsStamp(v[C_GOODS.at]),
      name: name,
      phone: str(v[C_GOODS.phone]),
      item: item || str(v[C_GOODS.item]),
      size: str(v[C_GOODS.size]),
      qty: qty,
      initial: str(v[C_GOODS.initial]) || '없음',
      delivery: str(v[C_GOODS.delivery]) || '현장수령',
      address: str(v[C_GOODS.address]),
      unitPrice: num(v[C_GOODS.unit]),
      sizeAdd: num(v[C_GOODS.sizeAdd]),
      initialAdd: num(v[C_GOODS.initAdd]),
      shipFee: num(v[C_GOODS.ship]),
      total: num(v[C_GOODS.total]),
      paid: str(v[C_GOODS.paid]) === '입금완료',
      paidRaw: str(v[C_GOODS.paid]) || '미입금',
      memo: str(v[C_GOODS.memo])
    });
  });

  var summary = { count: 0, qty: 0, amount: 0, paidAmount: 0, unpaidAmount: 0 };
  orders.forEach(function (o) {
    summary.count += 1;
    summary.qty += o.qty;
    summary.amount += o.total;
    if (o.paid) summary.paidAmount += o.total;
    else summary.unpaidAmount += o.total;
  });

  return {
    ok: true,
    orders: orders,
    summary: summary,
    action: action || 'getGoods',
    updatedAt: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')
  };
}

function addGoodsOrder(order) {
  var sheet = openGoodsSheet();
  var name = str(order.name);
  if (!name) throw new Error('이름이 필요합니다');
  var phone = str(order.phone);

  var item = normalizeItem(order.item);
  if (!GOODS_PRICE[item]) throw new Error('품목을 확인해 주세요: ' + str(order.item));

  var size = normalizeSize(item, order.size);
  if (!size) throw new Error(item === GOODS_HAT ? '모자 사이즈는 S 또는 M 입니다' : '사이즈를 확인해 주세요');

  var qty = Math.floor(num(order.qty)) || 1;
  if (qty < 1) qty = 1;
  if (qty > 50) qty = 50;

  var initial = item === GOODS_HAT ? '없음' : normalizeInitial(order.initial);
  var delivery = str(order.delivery) === '개별배송' ? '개별배송' : '현장수령';
  var address = delivery === '개별배송' ? str(order.address) : '';
  if (delivery === '개별배송' && !address) throw new Error('배송주소를 입력해 주세요');

  var calc = goodsAmounts(item, size, qty, initial, delivery);
  var id = str(order.id) || newGoodsId();
  var memo = str(order.memo);

  var row = findGoodsRow(sheet, id);
  if (row > 0) {
    var before = sheet.getRange(row, 1, 1, GOODS_HEADERS.length).getValues()[0];
    sheet.getRange(row, 1, 1, GOODS_HEADERS.length).setValues([[
      id,
      str(before[C_GOODS.at]) || nowStamp(),
      name,
      phone,
      item,
      size,
      qty,
      initial,
      delivery,
      address,
      calc.unit,
      calc.sizeAdd,
      calc.initAdd,
      calc.ship,
      goodsTotalFormula(row),
      str(before[C_GOODS.paid]) || '미입금',
      memo
    ]]);
    return;
  }

  var insertAt = sheet.getLastRow() + 1;
  sheet.getRange(insertAt, 1, 1, GOODS_HEADERS.length).setValues([[
    id,
    nowStamp(),
    name,
    phone,
    item,
    size,
    qty,
    initial,
    delivery,
    address,
    calc.unit,
    calc.sizeAdd,
    calc.initAdd,
    calc.ship,
    goodsTotalFormula(insertAt),
    '미입금',
    memo
  ]]);
}

// 합계금액은 시트에서도 바로 보이도록 수식으로 넣는다: 수량×기본단가 + 사이즈추가금 + 이니셜추가금 + 배송비
function goodsTotalFormula(row) {
  return '=IF($G' + row + '="","",$G' + row + '*$K' + row + '+$L' + row + '+$M' + row + '+$N' + row + ')';
}

function deleteGoodsOrder(orderId) {
  var id = str(orderId);
  if (!id) throw new Error('신청ID가 필요합니다');
  var sheet = openGoodsSheet();
  var row = findGoodsRow(sheet, id);
  if (row < 0) throw new Error('신청을 찾을 수 없습니다: ' + id);
  sheet.deleteRow(row);
}

// 신청 내용 수정: 기존 행을 찾아 보낸 값으로 고치고, 단가는 지금 단가표(GOODS_PRICE)로 다시 계산한다
function editGoodsOrder(o) {
  var id = str(o.id || o.orderId);
  if (!id) throw new Error('신청ID가 필요합니다');
  var sheet = openGoodsSheet();
  var row = findGoodsRow(sheet, id);
  if (row < 0) throw new Error('신청을 찾을 수 없습니다: ' + id);
  var old = sheet.getRange(row, 1, 1, GOODS_HEADERS.length).getValues()[0];
  function px(v, d) { var s = str(v); return s === '' ? d : s; }
  var name = px(o.name, str(old[C_GOODS.name]));
  if (!name) throw new Error('이름이 필요합니다');
  var item = normalizeItem(px(o.item, str(old[C_GOODS.item])));
  if (!GOODS_PRICE[item]) throw new Error('품목을 확인해 주세요');
  var size = normalizeSize(item, px(o.size, str(old[C_GOODS.size])));
  if (!size) throw new Error(item === GOODS_HAT ? '모자 사이즈는 S 또는 M 입니다' : '사이즈를 확인해 주세요');
  var qty = Math.min(50, Math.max(1, Math.floor(num(px(o.qty, old[C_GOODS.qty]))) || 1));
  var initial = item === GOODS_HAT ? '없음' : normalizeInitial(px(o.initial, str(old[C_GOODS.initial])));
  var delivery = str(px(o.delivery, str(old[C_GOODS.delivery]))) === '개별배송' ? '개별배송' : '현장수령';
  var address = delivery === '개별배송' ? px(o.address, str(old[C_GOODS.address])) : '';
  if (delivery === '개별배송' && !address) throw new Error('배송주소를 입력해 주세요');
  var at = old[C_GOODS.at] instanceof Date ? Utilities.formatDate(old[C_GOODS.at], TZ, 'yyyy-MM-dd HH:mm:ss') : (str(old[C_GOODS.at]) || nowStamp());
  var c = goodsAmounts(item, size, qty, initial, delivery);
  sheet.getRange(row, 1, 1, GOODS_HEADERS.length).setValues([[id, at, name,
    px(o.phone, str(old[C_GOODS.phone])), item, size, qty, initial, delivery, address,
    c.unit, c.sizeAdd, c.initAdd, c.ship, goodsTotalFormula(row),
    str(old[C_GOODS.paid]) || '미입금', o.memo === undefined ? str(old[C_GOODS.memo]) : str(o.memo)]]);
}

function updateGoodsPaid(orderId, paid) {
  var id = str(orderId);
  if (!id) throw new Error('신청ID가 필요합니다');
  var sheet = openGoodsSheet();
  var row = findGoodsRow(sheet, id);
  if (row < 0) throw new Error('신청을 찾을 수 없습니다: ' + id);
  var on = !(paid === false || str(paid) === '미입금' || str(paid) === 'false' || str(paid) === '0');
  sheet.getRange(row, C_GOODS.paid + 1).setValue(on ? '입금완료' : '미입금');
}

function findGoodsRow(sheet, orderId) {
  var last = sheet.getLastRow();
  if (last < 2) return -1;
  var ids = sheet.getRange(2, C_GOODS.id + 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (str(ids[i][0]) === orderId) return i + 2;
  }
  return -1;
}

function goodsAmounts(item, size, qty, initial, delivery) {
  var isHat = item === GOODS_HAT;
  var unit = GOODS_PRICE[item] || 0;
  var sizeUnit = isHat ? 0 : (GOODS_SIZE_ADD[size] || 0);
  var initUnit = isHat ? 0 : (GOODS_INITIAL_ADD[initial] || 0);
  var ship = delivery === '개별배송' ? (isHat ? GOODS_SHIP_HAT : GOODS_SHIP) : 0;
  var base = unit * qty;
  var sizeAdd = sizeUnit * qty;
  var initAdd = initUnit * qty;
  return {
    unit: unit,
    sizeUnit: sizeUnit,
    initUnit: initUnit,
    sizeAdd: sizeAdd,
    initAdd: initAdd,
    ship: ship,
    total: base + sizeAdd + initAdd + ship
  };
}

function normalizeItem(v) {
  var s = str(v).replace(/\s+/g, '');
  if (!s) return '';
  if (s.indexOf('모자') >= 0 || s.indexOf('볼캡') >= 0) return GOODS_HAT;
  if (s.indexOf('긴팔') >= 0) return '긴팔티';
  if (s.indexOf('반팔') >= 0) return '반팔티';
  return s;
}

function normalizeSize(item, v) {
  var s = str(v).toUpperCase().replace(/[\s()]/g, '');
  if (item === GOODS_HAT) {
    if (s === 'S' || s === 'M') return s;
    return '';
  }
  var n = s.replace(/[^0-9]/g, '');
  if (!n) return '';
  return GOODS_SIZE_ADD.hasOwnProperty(n) ? n : '';
}

function normalizeInitial(v) {
  var s = str(v).replace(/\s+/g, '');
  if (!s || s === '0' || s === '없음') return '없음';
  if (s === '2' || s === '2개' || s === '가슴+등' || s === '가슴등') return '2개';
  if (s === '1' || s === '1개' || s === '가슴' || s === '등') return '1개';
  return '없음';
}

function newGoodsId() {
  return 'g_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + '_' + Math.floor(Math.random() * 9000 + 1000);
}

/**
 * 헛챔질러 통합 출조 일정표 — 회원별 낚시도감 API 추가분 (v1 · 2026-12-26)
 * 시트: 1cO4Si_g42tIHqTEuzKM4om4AUdfNvqGC9SMyLzl0jl4  ·  탭: '낚시도감' (A1:L1 머리말)
 *
 * ─────────────────────────────────────────────────────────────────────
 * ① 이 파일은 앱스 스크립트 프로젝트(joungyoen1@gmail.com)의 Code.gs 맨 아래에
 *    "그대로 붙여넣기"만 하면 되는 추가 코드다. (Code.gs 기존 코드는 고치지 않는다)
 *
 * ② 단, 아래 두 곳에 라우팅 3줄(과 getDex 1줄)을 넣어 주어야 동작한다.
 *    (정확한 위치는 README_카리나_병합가이드.md 의 'Code.gs 병합' 참고)
 *
 *    [doGet]  if (action === 'getGoods') { ... }  바로 아래에:
 *        if (action === 'getDex') {
 *          return jsonOut(handleGetDex_());
 *        }
 *
 *    [handleAction]  if (action === 'getGoods') { ... }  바로 아래, var ctx = openContext(); 위에:
 *        if (action === 'getDex') return handleGetDex_();
 *        if (action === 'saveDexEntry') return handleSaveDexEntry_(body);
 *        if (action === 'deleteDexEntry') return handleDeleteDexEntry_(body);
 *
 * ③ GET  ?action=getDex   -> { ok:true, entries:[...], updatedAt }
 *    POST { action:'saveDexEntry',   name, pin, entry:{ id?, speciesId, speciesName, maxSizeCm, caughtDate, port, boat, count, memo, photoUrl } }
 *         -> { ok:true, action:'saveDexEntry',   entry, entries:[...], updatedAt }
 *    POST { action:'deleteDexEntry', name, pin, id?, speciesId? }
 *         -> { ok:true, action:'deleteDexEntry', entries:[...], updatedAt }
 *
 * ④ PIN 검증은 기존 loginWithPin 과 똑같은 방식이다.
 *    (기존 Code.gs 의 findMemberRecord → pinLockLeftMs → pinMatches → pinFailAdd/pinFailClear)
 *    · '전체 회원 명부' F열(PIN)에 'h1:sha256hex' 로 저장된 해시를 pinMatches() 로 비교
 *    · 5회 연속 틀리면 10분 잠금 (PIN_MAX_FAILS / PIN_LOCK_MS, loginWithPin 과 잠금 카운터 공유)
 *    · 응답에는 PIN 값·해시를 절대 내려보내지 않는다
 *    ※ 안내문에 있던 verifyMemberPin_ 이라는 함수는 현재 배포본(v13)에 없다.
 *       배포본은 위 pinMatches 조합을 쓰므로 그 흐름 그대로 맞췄다.
 *
 * ⑤ '낚시도감' 탭에 데이터가 없어도 이 코드들이 알아서 머리말을 확인한다.
 *    (ensureDexSheet_ : 탭이 없으면 만들고, 1행 머리말이 비면 DEX_HEADERS 로 채운다)
 * ─────────────────────────────────────────────────────────────────────
 */

/* ------------------------------------------------------------------ */
/* 낚시도감 — 상수                                                     */
/* ------------------------------------------------------------------ */

const SHEET_DEX = '낚시도감';

/* 시트 1행 머리말과 같은 순서 (A:L 12열) */
const DEX_HEADERS = ['id', 'memberName', 'speciesId', 'speciesName', 'maxSizeCm', 'caughtDate',
  'port', 'boat', 'count', 'memo', 'photoUrl', 'updatedAt'];

/* 열 위치(0부터) — DEX_HEADERS 와 같은 순서 */
const C_DEX = {
  id: 0, memberName: 1, speciesId: 2, speciesName: 3, maxSizeCm: 4, caughtDate: 5,
  port: 6, boat: 7, count: 8, memo: 9, photoUrl: 10, updatedAt: 11
};

/* 저장 한도 (사이트의 입력 제한과 같은 값) */
const DEX_LIMITS = {
  speciesName: 40, port: 30, boat: 30, memo: 300, photoUrl: 600,
  maxCount: 9999, maxSize: 1000
};

/* ------------------------------------------------------------------ */
/* 낚시도감 — 작은 도우미                                              */
/* ------------------------------------------------------------------ */

function dexStamp_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function newDexId_() {
  return 'd_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + '_' + Math.floor(Math.random() * 9000 + 1000);
}

/* 한 줄 문자열로 정리하고 길이를 자른다 (줄바꿈은 공백으로) */
function dexClean_(v, maxLen) {
  var s = str(v).replace(/\s+/g, ' ').trim();
  if (maxLen && s.length > maxLen) s = s.slice(0, maxLen);
  return s;
}

/* ------------------------------------------------------------------ */
/* 시트 열기 / 읽기                                                    */
/* ------------------------------------------------------------------ */

/* '낚시도감' 탭을 돌려준다. 없으면 새로 만들고 머리말(1행)을 채운다.
   · 기존 탭·다른 탭은 건드리지 않는다 (이 탭의 1행 빈 칸만 채움)
   · doGet(잠금 없이)에서도 불릴 수 있어 insertSheet 경합은 한 번 더 찾아본다 */
function ensureDexSheet_(ss) {
  var sheet = ss.getSheetByName(SHEET_DEX);
  if (!sheet) {
    try {
      sheet = ss.insertSheet(SHEET_DEX);
    } catch (e) {
      sheet = ss.getSheetByName(SHEET_DEX);
    }
    if (!sheet) throw new Error('낚시도감 시트를 열 수 없습니다.');
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DEX_HEADERS.length).setValues([DEX_HEADERS]).setFontWeight('bold');
    try { sheet.setFrozenRows(1); } catch (ignore) {}
  } else {
    // 1행 머리말 중 비어 있는 칸만 채운다 (기존 값은 그대로 둔다)
    ensureSheetHeaders(sheet, DEX_HEADERS);
  }
  return sheet;
}

/* 시트의 2행~끝을 { row, values } 목록으로 (한 번에 읽는다) */
function dexRowList_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, DEX_HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    out.push({ row: i + 2, values: values[i] });
  }
  return out;
}

/* 시트 한 행(values) → 응답용 객체 */
function dexEntryFromRow_(v) {
  var sizeText = str(v[C_DEX.maxSizeCm]);
  var count = Math.round(num(v[C_DEX.count]));
  return {
    id: str(v[C_DEX.id]),
    memberName: str(v[C_DEX.memberName]),
    speciesId: str(v[C_DEX.speciesId]),
    speciesName: str(v[C_DEX.speciesName]),
    maxSizeCm: sizeText === '' ? '' : num(v[C_DEX.maxSizeCm]),
    caughtDate: toDateStr(v[C_DEX.caughtDate]),
    port: str(v[C_DEX.port]),
    boat: str(v[C_DEX.boat]),
    count: count > 0 ? count : 1,
    memo: str(v[C_DEX.memo]),
    photoUrl: str(v[C_DEX.photoUrl]),
    updatedAt: str(v[C_DEX.updatedAt])
  };
}

/* 시트 전체 도감 기록 → [{ id, memberName, ... }] (빈 행은 건너뜀) */
function readDexEntries_(sheet) {
  var rows = dexRowList_(sheet);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var v = rows[i].values;
    if (!str(v[C_DEX.id]) && !str(v[C_DEX.memberName]) && !str(v[C_DEX.speciesId]) && !str(v[C_DEX.speciesName])) continue;
    out.push(dexEntryFromRow_(v));
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* GET ?action=getDex                                                  */
/* ------------------------------------------------------------------ */

function handleGetDex_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ensureDexSheet_(ss);
  var entries = readDexEntries_(sheet);
  return {
    ok: true,
    action: 'getDex',
    entries: entries,
    updatedAt: dexStamp_()
  };
}

/* ------------------------------------------------------------------ */
/* PIN 본인 확인 (loginWithPin 과 같은 방식·같은 잠금 카운터)           */
/* ------------------------------------------------------------------ */

/* 명부에서 회원을 찾고 PIN 해시를 검증한다. 실패는 throw → doPost 가 { ok:false, error } 로 돌려준다. */
function verifyDexPin_(ctx, rawName, rawPin) {
  var name = str(rawName);
  var pin = normalizePin(rawPin);
  if (!name) throw new Error('로그인이 필요합니다. 4자리 PIN으로 다시 로그인해 주세요.');
  if (!pin) throw new Error('본인 확인을 위해 4자리 PIN을 입력해 주세요.');

  var rec = findMemberRecord(ctx.members, name);
  if (!rec) throw new Error('회원 명부에서 닉네임을 찾을 수 없습니다: ' + name);
  if (!rec.hasPin) throw new Error('아직 PIN이 설정되지 않았습니다. 먼저 4자리 PIN으로 로그인해 주세요.');

  var left = pinLockLeftMs(rec.name);
  if (left > 0) {
    throw new Error('PIN을 여러 번 잘못 입력해 잠시 잠겼습니다. ' + Math.max(1, Math.ceil(left / 60000)) + '분 뒤 다시 시도해 주세요.');
  }
  if (!pinMatches(rec.pinRaw, rec.name, pin)) {
    pinFailAdd(rec.name);
    throw new Error('PIN 번호가 일치하지 않습니다.');
  }
  pinFailClear(rec.name);
  return rec;   // { row, name, role, status, pinRaw, hasPin } — name 은 명부의 정식 표기
}

/* ------------------------------------------------------------------ */
/* POST action=saveDexEntry  (신규 추가 또는 같은 회원·같은 어종 기록 수정) */
/* ------------------------------------------------------------------ */

function handleSaveDexEntry_(body) {
  body = body || {};
  var ctx = openContext();   // 전체 회원 명부(ctx.members) 등 기존 컨텍스트 그대로 사용
  var rec = verifyDexPin_(ctx, body.name || body.memberName, body.pin);
  var memberName = rec.name;          // 명부의 정식 닉네임으로 저장 (마침표·띄어쓰기 차이 방지)
  var memKey = memberKey(memberName);

  var e = body.entry || body;

  /* --- 어종 --- */
  var speciesId = str(e.speciesId);
  var speciesName = dexClean_(e.speciesName, DEX_LIMITS.speciesName);
  if (speciesId.indexOf('custom:') === 0) {
    if (!speciesName) speciesName = dexClean_(speciesId.slice(7), DEX_LIMITS.speciesName);
    // 기타 어종은 speciesId 를 'custom:어종명' 으로 맞춰 같은 어종이 두 줄로 생기지 않게 한다
    speciesId = 'custom:' + speciesName;
  }
  if (!speciesId && speciesName) speciesId = 'custom:' + speciesName;
  if (!speciesId) throw new Error('어종을 선택해 주세요.');
  if (!speciesName) throw new Error('어종 이름이 필요합니다.');
  if (speciesId.length > 60) throw new Error('어종 이름이 너무 깁니다.');

  /* --- 최대 크기(cm, 돌문어는 kg) --- */
  var sizeRaw = str(e.maxSizeCm);
  var size = '';
  if (sizeRaw !== '') {
    var sn = Number(String(sizeRaw).replace(/[^0-9.\-]/g, ''));
    if (!isFinite(sn) || sn <= 0) throw new Error('최대 크기는 0보다 큰 숫자로 적어 주세요.');
    if (sn > DEX_LIMITS.maxSize) throw new Error('최대 크기가 너무 큽니다.');
    size = Math.round(sn * 100) / 100;
  }

  /* --- 마릿수 · 포획일 · 항구 · 선명 · 메모 · 사진 --- */
  var count = Math.round(num(e.count));
  if (count < 1) count = 1;
  if (count > DEX_LIMITS.maxCount) count = DEX_LIMITS.maxCount;

  var caughtDate = toDateStr(e.caughtDate);
  if (caughtDate && !/^\d{4}-\d{2}-\d{2}$/.test(caughtDate)) throw new Error('포획일 형식이 올바르지 않습니다 (YYYY-MM-DD).');

  var port = dexClean_(e.port, DEX_LIMITS.port);
  var boat = dexClean_(e.boat, DEX_LIMITS.boat);

  var memo = str(e.memo);
  if (memo.length > DEX_LIMITS.memo) memo = memo.slice(0, DEX_LIMITS.memo);

  var photoUrl = str(e.photoUrl);
  if (photoUrl && !/^https?:\/\/\S+$/i.test(photoUrl)) throw new Error('사진 링크는 http:// 또는 https:// 주소만 저장할 수 있습니다.');
  if (photoUrl.length > DEX_LIMITS.photoUrl) throw new Error('사진 링크가 너무 깁니다.');

  /* --- 기존 행 찾기: ① 같은 회원 + 같은 id  → ② 같은 회원 + 같은 speciesId --- */
  var sheet = ensureDexSheet_(ctx.ss);
  var rows = dexRowList_(sheet);
  var wantId = str(e.id);
  var idRow = -1;
  var idRowId = '';
  var speciesRow = -1;
  var speciesRowId = '';
  for (var i = 0; i < rows.length; i++) {
    var v = rows[i].values;
    if (memberKey(str(v[C_DEX.memberName])) !== memKey) continue;
    var rid = str(v[C_DEX.id]);
    if (wantId && rid === wantId && idRow < 0) { idRow = rows[i].row; idRowId = rid; }
    if (str(v[C_DEX.speciesId]) === speciesId && speciesRow < 0) { speciesRow = rows[i].row; speciesRowId = rid; }
  }
  // id 로 찾은 행과 같은 어종의 다른 행이 같이 있으면(= 기타 어종 이름을 마스터 어종으로 바꾸려는 경우 등) 덮어쓰지 않는다
  if (wantId && idRow > 0 && speciesRow > 0 && speciesRow !== idRow) {
    throw new Error('이미 같은 어종의 도감 기록이 있습니다. 기존 기록을 수정해 주세요.');
  }

  var hitRow = idRow > 0 ? idRow : speciesRow;
  // 새로 넣을 때는 클라이언트가 보낸 id 를 쓰지 않고 새 id 를 만든다 (다른 회원 행 id 와 겹치지 않게)
  var id = hitRow > 0 ? ((idRow > 0 ? idRowId : speciesRowId) || wantId || newDexId_()) : newDexId_();
  var stamp = dexStamp_();

  var values = [
    id,            // id
    memberName,    // memberName
    speciesId,     // speciesId
    speciesName,   // speciesName
    size,          // maxSizeCm  ('' 또는 숫자)
    caughtDate,    // caughtDate
    port,          // port
    boat,          // boat
    count,         // count
    memo,          // memo
    photoUrl,      // photoUrl
    stamp          // updatedAt
  ];

  if (hitRow > 0) {
    sheet.getRange(hitRow, 1, 1, DEX_HEADERS.length).setValues([values]);
  } else {
    sheet.appendRow(values);
  }

  var entries = readDexEntries_(sheet);
  var saved = null;
  for (var j = 0; j < entries.length; j++) {
    if (entries[j].id === id) { saved = entries[j]; break; }
  }

  return {
    ok: true,
    action: 'saveDexEntry',
    mode: hitRow > 0 ? 'update' : 'insert',
    entry: saved,
    entries: entries,
    updatedAt: stamp
  };
}

/* ------------------------------------------------------------------ */
/* POST action=deleteDexEntry (본인 PIN 확인 후 그 행만 삭제)             */
/* ------------------------------------------------------------------ */

function handleDeleteDexEntry_(body) {
  body = body || {};
  var ctx = openContext();
  var rec = verifyDexPin_(ctx, body.name || body.memberName, body.pin);
  var memKey = memberKey(rec.name);

  var wantId = str(body.id);
  var speciesId = str(body.speciesId);
  if (!wantId && !speciesId) throw new Error('삭제할 기록을 지정해 주세요.');

  var sheet = ensureDexSheet_(ctx.ss);
  var rows = dexRowList_(sheet);

  var hitRow = -1;
  // ① 같은 회원의 같은 id
  if (wantId) {
    for (var i = 0; i < rows.length; i++) {
      var v = rows[i].values;
      if (memberKey(str(v[C_DEX.memberName])) !== memKey) continue;
      if (str(v[C_DEX.id]) === wantId) { hitRow = rows[i].row; break; }
    }
  }
  // ② id 가 없거나 못 찾으면 같은 회원의 같은 speciesId
  if (hitRow < 0 && speciesId) {
    for (var k = 0; k < rows.length; k++) {
      var v2 = rows[k].values;
      if (memberKey(str(v2[C_DEX.memberName])) !== memKey) continue;
      if (str(v2[C_DEX.speciesId]) === speciesId) { hitRow = rows[k].row; break; }
    }
  }
  if (hitRow < 0) throw new Error('삭제할 도감 기록을 찾을 수 없습니다.');

  sheet.deleteRow(hitRow);

  return {
    ok: true,
    action: 'deleteDexEntry',
    entries: readDexEntries_(sheet),
    updatedAt: dexStamp_()
  };
}


/**
 * 헛챔질러 선상낚시 게임 — 서버 세이브(저장 코드·클라우드 저장) API (2026-12-26)
 * 시트: 1cO4Si_g42tIHqTEuzKM4om4AUdfNvqGC9SMyLzl0jl4  ·  탭: '게임세이브' (A1:F1 머리말)
 *
 *  GET  ?action=loadGame&nickKey=...   -> { ok, action:'loadGame', found, nick, salt, hash, saveJson, updatedAt }
 *  POST { action:'saveGame', nickKey, nick, salt, hash, saveJson }
 *       -> { ok, action:'saveGame', created, nick, updatedAt }
 *  POST { action:'saveGame', nickKey, nick, hash:<기존 해시>, saveJson, newSalt, newHash }
 *       -> 비밀번호 변경 직후 해시 교체(기존 해시가 일치할 때만)
 *
 *  · 게임 클라이언트(heotcham-fishing.github.io/game/)가 닉네임키(nickKey = 닉네임 소문자)로
 *    한 줄씩 저장한다. hash 는 클라이언트의 비밀번호 해시('sha256$…' 또는 'fb$…')를 그대로 쓴다.
 *  · 이미 다른 hash 로 저장된 행은 덮어쓰지 않는다(다른 사람의 진행 데이터 보호).
 *  · 응답에는 요청한 한 명의 행만 내려준다 (전체 목록·다른 회원 데이터는 내려보내지 않음).
 */

const SHEET_GAME = '게임세이브';
const GAME_HEADERS = ['nickKey', 'nick', 'salt', 'hash', 'saveJson', 'updatedAt'];
const C_GAME = { nickKey: 0, nick: 1, salt: 2, hash: 3, saveJson: 4, updatedAt: 5 };
const GAME_LIMITS = { nickKey: 80, nick: 40, salt: 160, hash: 200, saveJson: 49000 };

function gameStamp_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

/* 시트가 날짜값으로 바꿔 저장한 칸(updatedAt)도 'yyyy-MM-dd HH:mm:ss' 로 돌려준다 */
function gameStampOut_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  return str(v);
}

function normGameKey_(v) {
  return String(v == null ? '' : v).trim().toLowerCase().slice(0, GAME_LIMITS.nickKey);
}

function gameClean_(v, maxLen) {
  var s = String(v == null ? '' : v).trim();
  if (maxLen && s.length > maxLen) s = s.slice(0, maxLen);
  return s;
}

/* '게임세이브' 탭을 돌려준다. 없으면 새로 만들고 머리말(1행)을 채운다. */
function ensureGameSheet_(ss) {
  var sheet = ss.getSheetByName(SHEET_GAME);
  if (!sheet) {
    try {
      sheet = ss.insertSheet(SHEET_GAME);
    } catch (e) {
      sheet = ss.getSheetByName(SHEET_GAME);
    }
    if (!sheet) throw new Error('게임세이브 시트를 열 수 없습니다.');
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, GAME_HEADERS.length).setValues([GAME_HEADERS]).setFontWeight('bold');
    try { sheet.setFrozenRows(1); } catch (ignore) {}
  } else {
    ensureSheetHeaders(sheet, GAME_HEADERS);
  }
  return sheet;
}

/* nickKey 로 행 번호 찾기 (2행부터). 없으면 0 */
function findGameRow_(sheet, nickKey) {
  var last = sheet.getLastRow();
  if (last < 2) return 0;
  var keys = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < keys.length; i++) {
    if (normGameKey_(keys[i][0]) === nickKey) return i + 2;
  }
  return 0;
}

/* GET/POST ?action=loadGame */
function handleLoadGame_(rawKey) {
  var key = normGameKey_(rawKey);
  if (!key) return { ok: false, error: '닉네임 키가 없습니다.' };
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ensureGameSheet_(ss);
  var row = findGameRow_(sheet, key);
  if (!row) {
    return { ok: true, action: 'loadGame', found: false };
  }
  var v = sheet.getRange(row, 1, 1, GAME_HEADERS.length).getValues()[0];
  return {
    ok: true,
    action: 'loadGame',
    found: true,
    nick: str(v[C_GAME.nick]),
    salt: str(v[C_GAME.salt]),
    hash: str(v[C_GAME.hash]),
    saveJson: String(v[C_GAME.saveJson] == null ? '' : v[C_GAME.saveJson]),
    updatedAt: gameStampOut_(v[C_GAME.updatedAt])
  };
}

/* POST ?action=saveGame */
function handleSaveGame_(body) {
  var b = body || {};
  var key = normGameKey_(b.nickKey);
  var nick = gameClean_(b.nick, GAME_LIMITS.nick);
  var salt = gameClean_(b.salt, GAME_LIMITS.salt);
  var hash = gameClean_(b.hash, GAME_LIMITS.hash);
  var saveJson = String(b.saveJson == null ? '' : b.saveJson);

  if (!key) throw new Error('닉네임 키가 없습니다.');
  if (!nick) throw new Error('닉네임이 없습니다.');
  if (!hash) throw new Error('비밀번호 해시가 없습니다.');
  if (!saveJson) throw new Error('저장할 데이터가 비어 있습니다.');
  if (saveJson.length > GAME_LIMITS.saveJson) {
    throw new Error('저장 데이터가 너무 큽니다 (' + saveJson.length + '자 / 최대 ' + GAME_LIMITS.saveJson + '자)');
  }
  var parsed;
  try {
    parsed = JSON.parse(saveJson);
  } catch (e) {
    throw new Error('저장 데이터가 JSON 형식이 아닙니다.');
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    throw new Error('저장 데이터 형식이 올바르지 않습니다.');
  }

  /* 비밀번호를 바꾼 직후면 새 salt·hash 가 함께 온다 (기존 해시가 일치할 때만 교체) */
  var newSalt = gameClean_(b.newSalt, GAME_LIMITS.salt);
  var newHash = gameClean_(b.newHash, GAME_LIMITS.hash);
  if (newHash) {
    if (!/^(sha256|fb)\$[0-9a-fA-F]+$/.test(newHash)) throw new Error('새 비밀번호 해시 형식이 올바르지 않습니다.');
    if (!newSalt) throw new Error('새 salt가 없습니다.');
  }

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ensureGameSheet_(ss);
  var row = findGameRow_(sheet, key);
  var stamp = gameStamp_();

  if (!row) {
    /* 아직 서버 행이 없으면 처음 저장하는 것 — 비밀번호 변경 직후라면 새 해시로 만든다 */
    var insSalt = newHash ? newSalt : salt;
    var insHash = newHash ? newHash : hash;
    if (!insSalt) throw new Error('salt가 없습니다.');
    sheet.appendRow([key, nick, insSalt, insHash, saveJson, stamp]);
    return { ok: true, action: 'saveGame', created: true, nick: nick, updatedAt: stamp };
  }

  var cur = sheet.getRange(row, 1, 1, GAME_HEADERS.length).getValues()[0];
  var curHash = str(cur[C_GAME.hash]);
  if (!curHash || curHash !== hash) {
    return { ok: false, error: '비밀번호가 맞지 않아 이 세이브는 덮어쓸 수 없습니다.' };
  }

  var nextSalt = newHash ? newSalt : str(cur[C_GAME.salt]);
  var nextHash = newHash ? newHash : curHash;

  sheet.getRange(row, 1, 1, GAME_HEADERS.length).setValues([[key, nick, nextSalt, nextHash, saveJson, stamp]]);
  return { ok: true, action: 'saveGame', created: false, nick: nick, updatedAt: stamp };
}

/**
 * 헛챔질러 통합 출조 일정표 — 회원 투표 API 추가분 (v1 · 2026-12-28)
 * 시트: 1cO4Si_g42tIHqTEuzKM4om4AUdfNvqGC9SMyLzl0jl4
 *   · 탭 '회원투표'      — 투표 정의 (A1:J1 머리말)   sheetId 178680586
 *   · 탭 '회원투표 참여' — 투표별 참여 명단 (A1:I1 머리말) sheetId 480817475
 *
 * ─────────────────────────────────────────────────────────────────────
 * ① 이 파일은 앱스 스크립트 프로젝트(joungyoen1@gmail.com)의 Code.gs 맨 아래에
 *    "그대로 붙여넣기"만 하면 되는 추가 코드다. (Code.gs 기존 코드는 고치지 않는다)
 *
 * ② 단, 아래 두 곳에 라우팅 8줄을 넣어 주어야 동작한다.
 *    (정확한 위치는 README_카리나_투표배포.md 의 'Code.gs 병합' 참고)
 *
 *    [doGet]  getDex 블록 바로 아래에:
 *        if (action === 'getVotes') {
 *          return jsonOut(handleGetVotes_());
 *        }
 *
 *    [handleAction]  deleteDexEntry 블록 바로 아래, var ctx = openContext(); 위에:
 *        if (action === 'getVotes')     return handleGetVotes_();
 *        if (action === 'voteCast')     return handleVoteCast_(body);
 *        if (action === 'voteCancel')   return handleVoteCancel_(body);
 *        if (action === 'voteCreate')   return handleVoteCreate_(body);
 *        if (action === 'voteEdit')     return handleVoteEdit_(body);
 *        if (action === 'voteSetStatus') return handleVoteSetStatus_(body);
 *        if (action === 'voteAddVoters') return handleVoteAddVoters_(body);
 *
 * ③ GET  ?action=getVotes
 *         -> { ok:true, action:'getVotes', polls:[…], ballots:[…], serverNow, updatedAt }
 *    POST { action:'voteCast',      pollId, optionId, name, pin }     // 참여 (같은 항목이면 이미 참여)
 *         { action:'voteCancel',    pollId, name, pin }               // 참여 취소
 *         { action:'voteCreate',    name, pin, poll:{ title, description, deadline, options:[…] } }  // 운영진
 *         { action:'voteEdit',      name, pin, pollId, poll:{ … } }   // 운영진 (참여자가 있으면 항목은 못 바꿈)
 *         { action:'voteSetStatus', name, pin, pollId, status:'마감'|'진행중' }  // 운영진
 *         { action:'voteAddVoters', name, pin, pollId, optionId, names:[…], source? }  // 운영진 (카톡 참여자 일괄 추가)
 *         -> 위 POST 응답은 모두 최신 { ok:true, action, polls, ballots, serverNow, updatedAt, … } 를 함께 돌려준다.
 *
 * ④ PIN 검증은 기존 loginWithPin·낚시도감(saveDexEntry) 과 똑같은 방식이다.
 *    (기존 Code.gs 의 findMemberRecord → pinLockLeftMs → pinMatches → pinFailAdd/pinFailClear)
 *    · '전체 회원 명부' F열(PIN)에 'h1:sha256hex' 로 저장된 해시를 pinMatches() 로 비교
 *    · 5회 연속 틀리면 10분 잠금 (PIN_MAX_FAILS / PIN_LOCK_MS, 로그인·도감과 잠금 카운터 공유)
 *    · 운영진 동작(voteCreate/voteEdit/voteSetStatus/voteAddVoters)은 isStaffRole(역할) 까지 확인
 *    · 응답에는 PIN 값·해시를 절대 내려보내지 않는다
 *
 * ⑤ '회원투표' 탭이 아예 없으면 이 코드가 새로 만들고, 그때만 첫 투표(9월1일 쭈꾸미 인원조사)와
 *    카톡 참여자 13명을 초기 등록한다. 탭이 이미 있으면(이 작업에서 2026-12-28 에 만들어 둠)
 *    시트 내용은 건드리지 않는다.
 *
 * ⑥ 중복 집계 방지 — 회원 이름은 표기가 제각각이라('이정연 82. 평택' = '이정연/82/평택' = '이정연82평택')
 *    이름의 한글 부분 + 출생연도 두 자리로 사람 키(voterKey, 예: '이정연|82')를 만든다.
 *    한쪽에 출생연도가 없으면 이름이 같을 때 같은 사람으로 본다 (예: '백민경' = '백민경/81/경기').
 *    같은 투표에서 같은 키는 한 표로만 센다.
 * ─────────────────────────────────────────────────────────────────────
 */

/* ------------------------------------------------------------------ */
/* 회원 투표 — 상수                                                    */
/* ------------------------------------------------------------------ */

const SHEET_VOTE_POLLS = '회원투표';
const SHEET_VOTE_BALLOTS = '회원투표 참여';

/* 시트 1행 머리말과 같은 순서 */
const VOTE_POLL_HEADERS = ['id', 'title', 'description', 'deadline', 'status', 'mode', 'options', 'createdAt', 'createdBy', 'updatedAt'];
const VOTE_BALLOT_HEADERS = ['pollId', 'pollTitle', 'voterName', 'voterKey', 'optionId', 'optionLabel', 'source', 'votedAt', 'memo'];

/* 열 위치(0부터) — 머리말과 같은 순서 */
const C_VOTE_POLL = { id: 0, title: 1, description: 2, deadline: 3, status: 4, mode: 5, options: 6, createdAt: 7, createdBy: 8, updatedAt: 9 };
const C_VOTE_BALLOT = { pollId: 0, pollTitle: 1, voterName: 2, voterKey: 3, optionId: 4, optionLabel: 5, source: 6, votedAt: 7, memo: 8 };

const VOTE_MAX_OPTIONS = 8;
const VOTE_OPTION_SEP = ' | ';

/* 첫 투표 — '회원투표' 탭을 새로 만들 때만 이 값으로 채운다 */
const VOTE_SEED_POLL = {
  id: 'p_20261228_jukkumi0901',
  title: '9월1일 수요일 쭈꾸미 인원조사',
  description: '인원만 조사입니다',
  deadline: '2027-01-02 23:55',
  status: '진행중',
  mode: '기명',
  options: ['참여한다']
};

/* 기존 카톡 투표 참여자 13명 (초기 반영) */
const VOTE_SEED_VOTERS = [
  '김영배/81/공도',
  '김요한/79/서울',
  '김준혁/93/평택고덕',
  '김현회/73/평택',
  '박선우/72/죽백동',
  '박태민/86/죽백동',
  '배승한/95/공도',
  '백민경/81/경기',
  '염인호/87/평택',
  '이윤미/77/안성',
  '이정연/82/평택',
  '장민영/79/평택팽성',
  '최현/76/당진'
];

/* ------------------------------------------------------------------ */
/* 회원 투표 — 작은 도우미                                             */
/* ------------------------------------------------------------------ */

function voteStamp_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function voteMinute_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
}

function newVotePollId_() {
  return 'p_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + '_' + Math.floor(Math.random() * 9000 + 1000);
}

/* 한 줄 문자열로 정리하고 길이를 자른다 (줄바꿈은 공백으로) */
function voteClean_(v, maxLen) {
  var s = str(v).replace(/\s+/g, ' ').trim();
  if (maxLen && s.length > maxLen) s = s.slice(0, maxLen);
  return s;
}

/* 시트 칸의 날짜/시간 값 → 'yyyy-MM-dd HH:mm:ss' 문자열 */
function voteStampFromCell_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  }
  return str(v);
}

/* 마감일시 정리: 'YYYY-MM-DD HH:MM' (또는 datetime-local 의 'YYYY-MM-DDTHH:MM') → 'YYYY-MM-DD HH:MM' */
function voteNormalizeDeadline_(raw) {
  var s = str(raw).replace('T', ' ').trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})/);
  if (!m) return '';
  var y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]), h = Number(m[4]), mi = Number(m[5]);
  if (mo < 1 || mo > 12 || d < 1 || d > 31 || h > 23 || mi > 59) return '';
  var dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return '';
  return ('0000' + y).slice(-4) + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2) + ' ' + ('0' + h).slice(-2) + ':' + ('0' + mi).slice(-2);
}

/* 시트의 마감일시 칸 → 'YYYY-MM-DD HH:MM' */
function voteDeadlineFromCell_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  }
  return voteNormalizeDeadline_(str(v)) || str(v).trim();
}

/* 사람 키: 이름의 한글 부분 + 출생연도 두 자리  (예: '이정연 82. 평택' → '이정연|82') */
function voteKey_(rawName) {
  var s = String(rawName === null || rawName === undefined ? '' : rawName).replace(/[\u2665\u2661]/g, ' ');
  var hm = s.match(/[가-힣]{2,6}/);
  var name = hm ? hm[0] : s.replace(/[^A-Za-z]/g, '').toLowerCase();
  var year = '';
  var y4 = s.match(/(?:^|\D)(\d{4})(?=\D|$)/);
  if (y4) {
    year = y4[1].slice(-2);
  } else {
    var y2 = s.match(/(?:^|\D)(\d{2})(?=\D|$)/);
    if (y2) year = y2[1];
  }
  return name + '|' + year;
}

/* 같은 사람인가 — 이름이 같고, 양쪽 다 출생연도가 있으면 연도까지 같아야 한다 */
function voteSameVoter_(a, b) {
  if (!a || !b) return false;
  var pa = String(a).split('|');
  var pb = String(b).split('|');
  if (!pa[0] || pa[0] !== pb[0]) return false;
  if (pa[1] && pb[1]) return pa[1] === pb[1];
  return true;
}

/* 항목 목록 → 시트 한 칸 문자열 ('참여한다' / '참여한다 | 불참한다') */
function voteEncodeOptions_(labels) {
  return labels.join(VOTE_OPTION_SEP);
}

/* 항목 라벨 목록 정리 (1~8개, 각 40자, 중복 제거, '|' 는 '/' 로) */
function voteOptionLabels_(raw) {
  var arr;
  if (Object.prototype.toString.call(raw) === '[object Array]') arr = raw;
  else arr = str(raw).split(/[\n|]+/);
  var out = [];
  for (var i = 0; i < arr.length; i++) {
    var s = voteClean_(str(arr[i]).replace(/\|/g, '/'), 40);
    if (s && out.indexOf(s) < 0) out.push(s);
    if (out.length >= VOTE_MAX_OPTIONS) break;
  }
  if (!out.length) out.push('참여한다');
  return out;
}

/* 시트 한 칸 문자열 → [{ id:'o1', label:'참여한다' }, …] — 항목 id 는 순서(o1, o2 …) */
function voteDecodeOptions_(raw) {
  var s = str(raw);
  var parts = s ? s.split(/\s*[|\n]\s*/) : [];
  var out = [];
  for (var i = 0; i < parts.length; i++) {
    var label = voteClean_(parts[i], 40);
    if (label) out.push({ id: 'o' + (out.length + 1), label: label });
    if (out.length >= VOTE_MAX_OPTIONS) break;
  }
  if (!out.length) out.push({ id: 'o1', label: '참여한다' });
  return out;
}

/* ------------------------------------------------------------------ */
/* 시트 열기 / 읽기                                                    */
/* ------------------------------------------------------------------ */

/* 탭을 열고(없으면 만들고) 머리말(1행)을 채운다. 새로 만든 탭이면 created:true */
function voteOpenSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  var madeNew = false;
  if (!sheet) {
    try {
      sheet = ss.insertSheet(name);
      madeNew = true;
    } catch (e) {
      sheet = ss.getSheetByName(name);
    }
  }
  if (!sheet) throw new Error(name + ' 시트를 열 수 없습니다.');
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setFontColor('#ffffff').setBackground('#0e5c54');
    try { sheet.setFrozenRows(1); } catch (ignore) {}
  } else {
    // 1행 머리말 중 비어 있는 칸만 채운다 (기존 값은 그대로 둔다)
    ensureSheetHeaders(sheet, headers);
  }
  return { sheet: sheet, created: madeNew };
}

/* 두 탭을 준비한다. '회원투표' 탭을 이번에 새로 만들었고 allowSeed 이면 첫 투표·카톡 13명을 채운다 */
function ensureVoteSheets_(ss, allowSeed) {
  var p = voteOpenSheet_(ss, SHEET_VOTE_POLLS, VOTE_POLL_HEADERS);
  var b = voteOpenSheet_(ss, SHEET_VOTE_BALLOTS, VOTE_BALLOT_HEADERS);
  var pollSheet = p.sheet;
  var ballotSheet = b.sheet;
  if (allowSeed && p.created) {
    var now = voteStamp_();
    pollSheet.appendRow([
      VOTE_SEED_POLL.id, VOTE_SEED_POLL.title, VOTE_SEED_POLL.description, VOTE_SEED_POLL.deadline,
      VOTE_SEED_POLL.status, VOTE_SEED_POLL.mode, voteEncodeOptions_(VOTE_SEED_POLL.options),
      now, '운영진(초기 등록)', now
    ]);
    for (var i = 0; i < VOTE_SEED_VOTERS.length; i++) {
      var nm = VOTE_SEED_VOTERS[i];
      ballotSheet.appendRow([
        VOTE_SEED_POLL.id, VOTE_SEED_POLL.title, nm, voteKey_(nm), 'o1', VOTE_SEED_POLL.options[0],
        '카톡', now, '카톡 투표 초기 반영'
      ]);
    }
  }
  return { pollSheet: pollSheet, ballotSheet: ballotSheet };
}

/* 시트 2행~끝을 { row, values } 목록으로 (한 번에 읽는다) */
function voteSheetRows_(sheet, width) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, width).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) out.push({ row: i + 2, values: values[i] });
  return out;
}

function votePollFromRow_(v) {
  var statusRaw = str(v[C_VOTE_POLL.status]).replace(/\s+/g, '');
  return {
    id: str(v[C_VOTE_POLL.id]),
    title: str(v[C_VOTE_POLL.title]),
    description: str(v[C_VOTE_POLL.description]),
    deadline: voteDeadlineFromCell_(v[C_VOTE_POLL.deadline]),
    status: (statusRaw === '마감' || statusRaw === '종료') ? '마감' : '진행중',
    mode: str(v[C_VOTE_POLL.mode]) || '기명',
    options: voteDecodeOptions_(v[C_VOTE_POLL.options]),
    createdAt: voteStampFromCell_(v[C_VOTE_POLL.createdAt]),
    createdBy: str(v[C_VOTE_POLL.createdBy]),
    updatedAt: voteStampFromCell_(v[C_VOTE_POLL.updatedAt])
  };
}

function voteBallotFromRow_(v) {
  var voterName = str(v[C_VOTE_BALLOT.voterName]);
  return {
    pollId: str(v[C_VOTE_BALLOT.pollId]),
    pollTitle: str(v[C_VOTE_BALLOT.pollTitle]),
    voterName: voterName,
    voterKey: str(v[C_VOTE_BALLOT.voterKey]) || voteKey_(voterName),
    optionId: str(v[C_VOTE_BALLOT.optionId]) || 'o1',
    optionLabel: str(v[C_VOTE_BALLOT.optionLabel]),
    source: str(v[C_VOTE_BALLOT.source]) || '사이트',
    votedAt: voteStampFromCell_(v[C_VOTE_BALLOT.votedAt]),
    memo: str(v[C_VOTE_BALLOT.memo])
  };
}

/* 같은 투표·같은 사람(키)은 한 표만 남긴다 (시트를 손으로 고쳐 중복 행이 생겨도 두 번 세지 않음) */
function voteDedupeBallots_(ballots) {
  var out = [];
  for (var i = 0; i < ballots.length; i++) {
    var b = ballots[i];
    var dup = false;
    for (var j = 0; j < out.length; j++) {
      if (out[j].pollId === b.pollId && voteSameVoter_(out[j].voterKey, b.voterKey)) { dup = true; break; }
    }
    if (!dup) out.push(b);
  }
  return out;
}

/* 두 시트 → 응답 본문 { ok, action, polls, ballots, serverNow, updatedAt } */
function voteBuildPayload_(sh) {
  var pollRows = voteSheetRows_(sh.pollSheet, VOTE_POLL_HEADERS.length);
  var ballotRows = voteSheetRows_(sh.ballotSheet, VOTE_BALLOT_HEADERS.length);
  var nowMin = voteMinute_();
  var nowStamp = voteStamp_();

  var polls = [];
  var byId = {};
  for (var i = 0; i < pollRows.length; i++) {
    var v = pollRows[i].values;
    if (!str(v[C_VOTE_POLL.id]) && !str(v[C_VOTE_POLL.title])) continue;
    var p = votePollFromRow_(v);
    if (!p.id) continue;
    var timeClosed = !!p.deadline && nowMin > p.deadline;
    p.closed = (p.status === '마감') || timeClosed;
    p.closedReason = (p.status === '마감') ? '운영진 마감' : (timeClosed ? '마감 시간 경과' : '');
    p.counts = {};
    for (var o = 0; o < p.options.length; o++) p.counts[p.options[o].id] = 0;
    p.total = 0;
    polls.push(p);
    byId[p.id] = p;
  }

  var raw = [];
  for (var j = 0; j < ballotRows.length; j++) {
    var bv = ballotRows[j].values;
    if (!str(bv[C_VOTE_BALLOT.pollId]) && !str(bv[C_VOTE_BALLOT.voterName])) continue;
    var b = voteBallotFromRow_(bv);
    if (!byId[b.pollId]) continue;   // 정의가 없는 투표의 참여 행은 무시
    raw.push(b);
  }
  var uniq = voteDedupeBallots_(raw);
  var ballots = [];
  for (var k = 0; k < uniq.length; k++) {
    var x = uniq[k];
    var pp = byId[x.pollId];
    if (pp.counts[x.optionId] === undefined) pp.counts[x.optionId] = 0;
    pp.counts[x.optionId]++;
    pp.total++;
    ballots.push({
      pollId: x.pollId,
      voterName: x.voterName,
      voterKey: x.voterKey,
      optionId: x.optionId,
      optionLabel: x.optionLabel,
      source: x.source,
      votedAt: x.votedAt
    });
  }

  return {
    ok: true,
    action: 'getVotes',
    polls: polls,
    ballots: ballots,
    serverNow: nowStamp,
    updatedAt: nowStamp
  };
}

/* ------------------------------------------------------------------ */
/* GET ?action=getVotes                                               */
/* ------------------------------------------------------------------ */

function handleGetVotes_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ensureVoteSheets_(ss, true);
  return voteBuildPayload_(sh);
}

/* ------------------------------------------------------------------ */
/* PIN 본인 확인 (loginWithPin 과 같은 방식·같은 잠금 카운터)           */
/* ------------------------------------------------------------------ */

function verifyVotePin_(ctx, rawName, rawPin) {
  var name = str(rawName);
  var pin = normalizePin(rawPin);
  if (!name) throw new Error('로그인이 필요합니다. 4자리 PIN으로 다시 로그인해 주세요.');
  if (!pin) throw new Error('본인 확인을 위해 4자리 PIN을 입력해 주세요.');

  var rec = findMemberRecord(ctx.members, name);
  if (!rec) throw new Error('회원 명부에서 닉네임을 찾을 수 없습니다: ' + name);
  if (!rec.hasPin) throw new Error('아직 PIN이 설정되지 않았습니다. 먼저 4자리 PIN으로 로그인해 주세요.');

  var left = pinLockLeftMs(rec.name);
  if (left > 0) {
    throw new Error('PIN을 여러 번 잘못 입력해 잠시 잠겼습니다. ' + Math.max(1, Math.ceil(left / 60000)) + '분 뒤 다시 시도해 주세요.');
  }
  if (!pinMatches(rec.pinRaw, rec.name, pin)) {
    pinFailAdd(rec.name);
    throw new Error('PIN 번호가 일치하지 않습니다.');
  }
  pinFailClear(rec.name);
  return rec;   // name 은 명부의 정식 표기
}

/* 운영진 확인 — PIN 이 맞고 역할이 운영진/부매니저/매니저여야 한다 */
function verifyVoteStaffPin_(ctx, rawName, rawPin) {
  var rec = verifyVotePin_(ctx, rawName, rawPin);
  if (!isStaffRole(rec.role)) throw new Error('운영진만 할 수 있습니다.');
  return rec;
}

/* 투표 행 찾기: { row, poll } 또는 null */
function voteFindPollRow_(sheet, pollId) {
  var rows = voteSheetRows_(sheet, VOTE_POLL_HEADERS.length);
  for (var i = 0; i < rows.length; i++) {
    if (str(rows[i].values[C_VOTE_POLL.id]) === pollId) {
      return { row: rows[i].row, poll: votePollFromRow_(rows[i].values) };
    }
  }
  return null;
}

function voteOptionOf_(poll, optionId) {
  for (var i = 0; i < poll.options.length; i++) {
    if (poll.options[i].id === optionId) return poll.options[i];
  }
  return null;
}

/* ------------------------------------------------------------------ */
/* POST action=voteCast   (참여하기 · 같은 항목을 다시 누르면 '이미 참여')  */
/* ------------------------------------------------------------------ */

function handleVoteCast_(body) {
  body = body || {};
  var ctx = openContext();
  var rec = verifyVotePin_(ctx, body.name || body.memberName, body.pin);
  var sh = ensureVoteSheets_(ctx.ss, false);

  var pollId = str(body.pollId);
  var hit = voteFindPollRow_(sh.pollSheet, pollId);
  if (!hit) throw new Error('투표를 찾을 수 없습니다.');
  var poll = hit.poll;
  if (poll.status === '마감') throw new Error('운영진이 마감한 투표입니다.');
  if (poll.deadline && voteMinute_() > poll.deadline) throw new Error('마감 시간이 지난 투표입니다.');

  var optionId = str(body.optionId) || 'o1';
  var opt = voteOptionOf_(poll, optionId);
  if (!opt) throw new Error('투표 항목을 찾을 수 없습니다.');

  var myKey = voteKey_(rec.name);
  var rows = voteSheetRows_(sh.ballotSheet, VOTE_BALLOT_HEADERS.length);
  var mineRow = -1;
  var mineOptionId = '';
  for (var i = 0; i < rows.length; i++) {
    var v = rows[i].values;
    if (str(v[C_VOTE_BALLOT.pollId]) !== pollId) continue;
    var bk = str(v[C_VOTE_BALLOT.voterKey]) || voteKey_(str(v[C_VOTE_BALLOT.voterName]));
    if (voteSameVoter_(bk, myKey)) {
      mineRow = rows[i].row;
      mineOptionId = str(v[C_VOTE_BALLOT.optionId]) || 'o1';
      break;
    }
  }

  var stamp = voteStamp_();
  var mode = 'insert';
  if (mineRow > 0) {
    if (mineOptionId === optionId) {
      mode = 'already';
    } else {
      // 항목이 여러 개인 투표에서 선택을 바꾸는 경우
      sh.ballotSheet.getRange(mineRow, C_VOTE_BALLOT.optionId + 1, 1, 3).setValues([[optionId, opt.label, '사이트']]);
      sh.ballotSheet.getRange(mineRow, C_VOTE_BALLOT.votedAt + 1).setValue(stamp);
      mode = 'update';
    }
  } else {
    sh.ballotSheet.appendRow([pollId, poll.title, rec.name, myKey, optionId, opt.label, '사이트', stamp, '']);
  }

  var out = voteBuildPayload_(sh);
  out.action = 'voteCast';
  out.mode = mode;
  out.pollId = pollId;
  out.optionId = optionId;
  return out;
}

/* ------------------------------------------------------------------ */
/* POST action=voteCancel   (본인 참여 취소)                            */
/* ------------------------------------------------------------------ */

function handleVoteCancel_(body) {
  body = body || {};
  var ctx = openContext();
  var rec = verifyVotePin_(ctx, body.name || body.memberName, body.pin);
  var sh = ensureVoteSheets_(ctx.ss, false);

  var pollId = str(body.pollId);
  var hit = voteFindPollRow_(sh.pollSheet, pollId);
  if (!hit) throw new Error('투표를 찾을 수 없습니다.');
  var poll = hit.poll;
  if (poll.status === '마감') throw new Error('운영진이 마감한 투표는 취소할 수 없습니다.');
  if (poll.deadline && voteMinute_() > poll.deadline) throw new Error('마감 시간이 지난 투표는 취소할 수 없습니다.');

  var myKey = voteKey_(rec.name);
  var rows = voteSheetRows_(sh.ballotSheet, VOTE_BALLOT_HEADERS.length);
  var targets = [];
  for (var i = 0; i < rows.length; i++) {
    var v = rows[i].values;
    if (str(v[C_VOTE_BALLOT.pollId]) !== pollId) continue;
    var bk = str(v[C_VOTE_BALLOT.voterKey]) || voteKey_(str(v[C_VOTE_BALLOT.voterName]));
    if (voteSameVoter_(bk, myKey)) targets.push(rows[i].row);
  }
  // 아래 행부터 지워야 위쪽 행 번호가 밀리지 않는다
  for (var k = targets.length - 1; k >= 0; k--) sh.ballotSheet.deleteRow(targets[k]);

  var out = voteBuildPayload_(sh);
  out.action = 'voteCancel';
  out.pollId = pollId;
  out.removed = targets.length;
  out.mode = targets.length ? 'removed' : 'none';
  return out;
}

/* ------------------------------------------------------------------ */
/* POST action=voteCreate   (운영진 · 새 투표 열기)                       */
/* ------------------------------------------------------------------ */

function handleVoteCreate_(body) {
  body = body || {};
  var ctx = openContext();
  var rec = verifyVoteStaffPin_(ctx, body.name, body.pin);
  var input = body.poll || body;

  var title = voteClean_(input.title, 80);
  if (!title) throw new Error('투표 제목을 입력해 주세요.');
  var desc = voteClean_(input.description, 200);
  var deadline = voteNormalizeDeadline_(input.deadline);
  if (!deadline) throw new Error('마감일시를 YYYY-MM-DD HH:MM 형식으로 정해 주세요.');
  if (deadline < voteMinute_()) throw new Error('마감일시가 지금보다 빠릅니다.');
  var labels = voteOptionLabels_(input.options);

  var sh = ensureVoteSheets_(ctx.ss, false);
  var id = newVotePollId_();
  while (voteFindPollRow_(sh.pollSheet, id)) id = newVotePollId_();
  var now = voteStamp_();
  sh.pollSheet.appendRow([id, title, desc, deadline, '진행중', '기명', voteEncodeOptions_(labels), now, rec.name, now]);

  var out = voteBuildPayload_(sh);
  out.action = 'voteCreate';
  out.pollId = id;
  return out;
}

/* ------------------------------------------------------------------ */
/* POST action=voteEdit   (운영진 · 제목·안내·마감·항목 수정)             */
/* ------------------------------------------------------------------ */

function handleVoteEdit_(body) {
  body = body || {};
  var ctx = openContext();
  verifyVoteStaffPin_(ctx, body.name, body.pin);
  var sh = ensureVoteSheets_(ctx.ss, false);

  var pollId = str(body.pollId);
  var hit = voteFindPollRow_(sh.pollSheet, pollId);
  if (!hit) throw new Error('투표를 찾을 수 없습니다.');
  var old = hit.poll;
  var input = body.poll || body;

  var title = voteClean_(input.title, 80);
  if (!title) throw new Error('투표 제목을 입력해 주세요.');
  var desc = voteClean_(input.description, 200);
  var deadline = voteNormalizeDeadline_(input.deadline);
  if (!deadline) throw new Error('마감일시를 YYYY-MM-DD HH:MM 형식으로 정해 주세요.');
  var labels = voteOptionLabels_(input.options);

  // 항목 id 가 순서(o1, o2…) 기반이라, 참여자가 있는데 항목을 바꾸면 표의 의미가 달라진다 → 막는다
  var oldLabels = voteEncodeOptions_(old.options.map(function (o) { return o.label; }));
  var newLabels = voteEncodeOptions_(labels);
  if (oldLabels !== newLabels) {
    var rows = voteSheetRows_(sh.ballotSheet, VOTE_BALLOT_HEADERS.length);
    for (var i = 0; i < rows.length; i++) {
      if (str(rows[i].values[C_VOTE_BALLOT.pollId]) === pollId) {
        throw new Error('이미 참여한 회원이 있어 투표 항목은 바꿀 수 없습니다. 제목·안내·마감시간만 고칠 수 있어요.');
      }
    }
  }

  var now = voteStamp_();
  sh.pollSheet.getRange(hit.row, 1, 1, VOTE_POLL_HEADERS.length).setValues([[
    old.id, title, desc, deadline, old.status, old.mode, voteEncodeOptions_(labels), old.createdAt, old.createdBy, now
  ]]);

  var out = voteBuildPayload_(sh);
  out.action = 'voteEdit';
  out.pollId = pollId;
  return out;
}

/* ------------------------------------------------------------------ */
/* POST action=voteSetStatus   (운영진 · 마감 / 다시 열기)                 */
/* ------------------------------------------------------------------ */

function handleVoteSetStatus_(body) {
  body = body || {};
  var ctx = openContext();
  verifyVoteStaffPin_(ctx, body.name, body.pin);
  var sh = ensureVoteSheets_(ctx.ss, false);

  var pollId = str(body.pollId);
  var hit = voteFindPollRow_(sh.pollSheet, pollId);
  if (!hit) throw new Error('투표를 찾을 수 없습니다.');
  var st = str(body.status).replace(/\s+/g, '');
  var next = '';
  if (st === '마감' || st === '종료') next = '마감';
  else if (st === '진행중' || st === '진행' || st === '다시열기' || st === '마감해제') next = '진행중';
  else throw new Error('상태 값이 올바르지 않습니다.');

  sh.pollSheet.getRange(hit.row, C_VOTE_POLL.status + 1).setValue(next);
  sh.pollSheet.getRange(hit.row, C_VOTE_POLL.updatedAt + 1).setValue(voteStamp_());

  var out = voteBuildPayload_(sh);
  out.action = 'voteSetStatus';
  out.pollId = pollId;
  out.status = next;
  return out;
}

/* ------------------------------------------------------------------ */
/* POST action=voteAddVoters   (운영진 · 카톡 등으로 받은 참여자 일괄 추가) */
/* ------------------------------------------------------------------ */

function handleVoteAddVoters_(body) {
  body = body || {};
  var ctx = openContext();
  var rec = verifyVoteStaffPin_(ctx, body.name, body.pin);
  var sh = ensureVoteSheets_(ctx.ss, false);

  var pollId = str(body.pollId);
  var hit = voteFindPollRow_(sh.pollSheet, pollId);
  if (!hit) throw new Error('투표를 찾을 수 없습니다.');
  var poll = hit.poll;
  var optionId = str(body.optionId) || 'o1';
  var opt = voteOptionOf_(poll, optionId);
  if (!opt) throw new Error('투표 항목을 찾을 수 없습니다.');

  var rawNames;
  if (Object.prototype.toString.call(body.names) === '[object Array]') rawNames = body.names;
  else rawNames = str(body.names).split(/[\n,]+/);

  // 이미 이 투표에 있는 사람 키 (중복 방지)
  var keys = [];
  var rows = voteSheetRows_(sh.ballotSheet, VOTE_BALLOT_HEADERS.length);
  for (var i = 0; i < rows.length; i++) {
    var v = rows[i].values;
    if (str(v[C_VOTE_BALLOT.pollId]) !== pollId) continue;
    keys.push(str(v[C_VOTE_BALLOT.voterKey]) || voteKey_(str(v[C_VOTE_BALLOT.voterName])));
  }

  var source = voteClean_(body.source || '카톡', 20);
  var stamp = voteStamp_();
  var added = 0, skipped = 0;
  for (var n = 0; n < rawNames.length; n++) {
    var nm = voteClean_(str(rawNames[n]), 40);
    if (!nm) continue;
    var key = voteKey_(nm);
    var dup = false;
    for (var k = 0; k < keys.length; k++) {
      if (voteSameVoter_(keys[k], key)) { dup = true; break; }
    }
    if (dup) { skipped++; continue; }
    sh.ballotSheet.appendRow([pollId, poll.title, nm, key, optionId, opt.label, source, stamp, '관리자 추가(' + rec.name + ')']);
    keys.push(key);
    added++;
  }

  var out = voteBuildPayload_(sh);
  out.action = 'voteAddVoters';
  out.pollId = pollId;
  out.added = added;
  out.skipped = skipped;
  return out;
}
