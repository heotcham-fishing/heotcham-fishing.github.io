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
 * 모든 응답은 최신 데이터 { ok:true, trips, members } 를 함께 돌려줍니다.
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

const TRIP_HEADERS = ['출조ID', '출조일', '종료일(연박시)', '7물때식', '8물때식', '구분', '출조명', '상태', '등록자', '출항지', '선사·장소', '선비(원)', '정원', '확정', '대기', '잔여', '비고', '카카오맵 링크'];
const PART_HEADERS = ['출조ID', '출조일', '출조명', '닉네임', '구분(확정/대기)', '입금상태', '참석여부', '신청일시', '비고'];
const MEMBER_HEADERS = ['닉네임', '역할', '상태', '가입일', '비고'];

// 열 위치(0부터)
const C_TRIP = { id: 0, date: 1, endDate: 2, tide7: 3, tide8: 4, kind: 5, title: 6, status: 7, author: 8, port: 9, boat: 10, cost: 11, cap: 12, confCount: 13, waitCount: 14, remain: 15, memo: 16, map: 17 };
const C_PART = { tripId: 0, date: 1, title: 2, name: 3, type: 4, paid: 5, attended: 6, appliedAt: 7, memo: 8 };
const C_MEM = { name: 0, role: 1, status: 2, joinDate: 3, memo: 4 };

/* ------------------------------------------------------------------ */
/* 진입점                                                              */
/* ------------------------------------------------------------------ */

function doGet(e) {
  try {
    var action = String((e && e.parameter && e.parameter.action) || '').trim();
    if (action === 'getGoods') {
      return jsonOut(withLock(function () { return readGoodsAll(); }));
    }
    var payload = withLock(function () { return readAll(); });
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
  return {
    ss: ss,
    trips: getOrCreateSheet(ss, SHEET_TRIPS, TRIP_HEADERS),
    parts: getOrCreateSheet(ss, SHEET_PARTS, PART_HEADERS),
    members: getOrCreateSheet(ss, SHEET_MEMBERS, MEMBER_HEADERS)
  };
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
      memo: str(v[C_MEM.memo])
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
    return;
  }

  var insertAt = findInsertRow(ctx.trips, dateStr);
  ctx.trips.insertRowBefore(insertAt);
  ctx.trips.getRange(insertAt, 1, 1, values.length).setValues([values]);
  refreshTripCounts(ctx, insertAt);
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
  if (tripRow > 0) refreshTripCounts(ctx, tripRow);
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
  if (tripRow > 0) refreshTripCounts(ctx, tripRow);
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

  // 카카오맵 링크: 직접 넘겨 주면 그것을, 아니면 주소가 바뀌었을 때만 새로 만든다.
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
}

function deleteTrip(ctx, tripId) {
  tripId = str(tripId);
  if (!tripId) throw new Error('출조ID가 필요합니다');
  var partRows = [];
  readRows(ctx.parts).forEach(function (r) {
    if (str(r.values[C_PART.tripId]) === tripId) partRows.push(r.row);
  });
  for (var i = partRows.length - 1; i >= 0; i--) {
    ctx.parts.deleteRow(partRows[i]);
  }
  var tripRow = findTripRow(ctx.trips, tripId);
  if (tripRow > 0) ctx.trips.deleteRow(tripRow);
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
      member.memo !== undefined ? str(member.memo) : str(current[C_MEM.memo])
    ]]);
    return;
  }
  ctx.members.appendRow([
    name,
    normalizeRole(member.role),
    str(member.status) || '활성',
    member.joinDate ? toDateStr(member.joinDate) : toDateStr(new Date()),
    str(member.memo)
  ]);
}

function deleteMember(ctx, name) {
  name = str(name);
  if (!name) throw new Error('닉네임이 필요합니다');
  var row = findMemberRow(ctx.members, name);
  if (row > 0) ctx.members.deleteRow(row);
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

function refreshTripCounts(ctx, tripRow) {
  var trip = readTripRow(ctx.trips, tripRow);
  var conf = countParticipants(ctx.parts, trip.id, 'conf');
  var wait = countParticipants(ctx.parts, trip.id, 'wait');
  var remain = trip.cap > 0 ? Math.max(0, trip.cap - conf) : '';
  ctx.trips.getRange(tripRow, C_TRIP.confCount + 1, 1, 3).setValues([[conf, wait, remain]]);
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
  var q = str(trip.port) || str(trip.boat) || str(trip.title) || '낚시';
  return 'https://map.kakao.com/link/search/' + encodeURIComponent(q);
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
