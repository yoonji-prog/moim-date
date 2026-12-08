/**
 * 모임 일정 맞추기 — 저장 API (Google Apps Script 웹 앱)
 * 저장소: 구글 시트 「모임 날짜 맞추기 데이터」
 *   - rooms 시트: 방 하나 = 한 줄 (code, title, updated, json)
 *   - log 시트  : 모든 변경을 한 줄씩 (시각, code, 동작, 이름, 변경 전 json, 변경 후 json) — 지워지지 않는 기록
 *   - 시트 자체의 '버전 기록'으로도 언제든 되돌릴 수 있다.
 * 예전 저장소(Script Properties)의 방은 지우지 않고 그대로 두며, 시트에 없으면 거기서 읽어 시트로 복사한다.
 * 방은 자동으로 지우지 않는다.
 * 처음 한 번: 편집기에서 setup() 실행 → 권한 허용.
 */
const MAX_PEOPLE = 50;
const MAX_DAYS = 120;
const SHEET_ID_KEY = 'SHEET_ID';

function doGet(e) {
  return handle_((e && e.parameter) || {});
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { p = {}; }
  return handle_(p);
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function handle_(p) {
  try {
    switch (p.action) {
      case 'get': {
        const room = load_(code_(p.room));
        if (!room) return out_({ ok: false, error: '없는 초대 코드예요.' });
        return out_({ ok: true, room: room });
      }
      case 'create': return out_(withLock_(() => create_(p)));
      case 'vote': return out_(withLock_(() => vote_(p)));
      case 'leave': return out_(withLock_(() => leave_(p)));
      case 'rules': return out_(withLock_(() => rules_(p)));
      case 'from': return out_(withLock_(() => from_(p)));
      case 'fix': return out_(withLock_(() => fix_(p)));
      case 'ping': return out_({ ok: true });
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function props_() { return PropertiesService.getScriptProperties(); }

function code_(v) {
  const c = String(v || '').trim().toUpperCase();
  if (!/^MEET-\d{4,6}$/.test(c)) throw new Error('초대 코드 형식이 달라요. (예: MEET-1234)');
  return c;
}

// ───────── 저장소 (구글 시트) ─────────
function book_() {
  const id = props_().getProperty(SHEET_ID_KEY);
  if (!id) throw new Error('저장소 준비 전이에요. 잠시 후 다시 시도해 주세요.');
  return SpreadsheetApp.openById(id);
}
function sheet_(name, header) {
  const ss = book_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.setFrozenRows(1);
  }
  return sh;
}
function roomsSheet_() { return sheet_('rooms', ['code', 'title', 'updated', 'json']); }
function logSheet_() { return sheet_('log', ['시각', 'code', '동작', '이름', '변경 전', '변경 후']); }

function findRow_(code) {
  const sh = roomsSheet_();
  const hit = sh.getRange('A:A').createTextFinder(code).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

function load_(code) {
  const row = findRow_(code);
  if (row) return JSON.parse(roomsSheet_().getRange(row, 4).getValue());
  // 예전 저장소에만 있으면 시트로 복사 (원본은 그대로 둔다)
  const raw = props_().getProperty('room:' + code);
  if (!raw) return null;
  const room = JSON.parse(raw);
  writeRow_(room);
  log_(room.code, 'migrate', '', null, room);
  return room;
}

function writeRow_(room) {
  const sh = roomsSheet_();
  const vals = [[room.code, room.title, new Date(room.updated || Date.now()), JSON.stringify(room)]];
  const row = findRow_(room.code);
  if (row) sh.getRange(row, 1, 1, 4).setValues(vals);
  else sh.appendRow(vals[0]);
}

function save_(room, action, name, before) {
  room.updated = Date.now();
  writeRow_(room);
  log_(room.code, action, name || '', before, room);
}

function log_(code, action, name, before, after) {
  logSheet_().appendRow([new Date(), code, action, name, before ? JSON.stringify(before) : '', after ? JSON.stringify(after) : '']);
}

function exists_(code) {
  return !!findRow_(code) || !!props_().getProperty('room:' + code);
}

// 편집기에서 한 번 실행: 시트를 만들고 예전 방을 모두 복사한다.
function setup() {
  let id = props_().getProperty(SHEET_ID_KEY);
  let ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('모임 날짜 맞추기 데이터 (지우지 마세요)');
    props_().setProperty(SHEET_ID_KEY, ss.getId());
    const first = ss.getSheets()[0];
    roomsSheet_(); logSheet_();
    if (first.getName() !== 'rooms' && first.getName() !== 'log') ss.deleteSheet(first);
  }
  const all = props_().getProperties();
  let copied = 0;
  Object.keys(all).forEach(k => {
    if (k.indexOf('room:') !== 0) return;
    const room = JSON.parse(all[k]);
    if (!findRow_(room.code)) { writeRow_(room); log_(room.code, 'migrate', '', null, room); copied++; }
  });
  Logger.log('시트: ' + ss.getUrl() + ' / 복사한 방: ' + copied);
  return ss.getUrl();
}

function text_(v, max) {
  return String(v || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

function isDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(s); }

function dayDiff_(a, b) {
  return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400000);
}

function create_(p) {
  const title = text_(p.title, 40);
  const place = text_(p.place, 60);
  const start = String(p.start || '');
  const end = String(p.end || '');
  if (!title) throw new Error('모임 이름을 적어 주세요.');
  if (!isDate_(start) || !isDate_(end)) throw new Error('날짜 범위를 골라 주세요.');
  const span = dayDiff_(start, end);
  if (span < 0) throw new Error('끝 날짜가 시작 날짜보다 빨라요.');
  if (span > MAX_DAYS) throw new Error('날짜 범위는 ' + MAX_DAYS + '일까지 잡을 수 있어요.');

  let code;
  for (let i = 0; i < 30; i++) {
    const c = 'MEET-' + String(Math.floor(1000 + Math.random() * 9000));
    if (!exists_(c)) { code = c; break; }
  }
  if (!code) throw new Error('코드를 만들지 못했어요. 다시 시도해 주세요.');

  const min = Math.max(0, Math.min(MAX_PEOPLE, parseInt(p.min, 10) || 0));
  const size = Math.max(0, Math.min(MAX_PEOPLE, parseInt(p.size, 10) || 0));
  const room = { code: code, title: title, place: place, start: start, end: end, size: size, created: Date.now(), rules: { must: [], min: min }, people: [] };
  save_(room, 'create', '', null);
  return { ok: true, room: room };
}

function vote_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
  const before = JSON.parse(JSON.stringify(room));
  const name = text_(p.name, 20);
  if (!name) throw new Error('이름을 적어 주세요.');
  const clean = cleanDates_(room, p.dates);
  const maybe = cleanDates_(room, p.maybe).filter(d => clean.indexOf(d) < 0);

  const prev = room.people.filter(x => x.name === name)[0];
  if (prev) {
    prev.dates = clean;
    prev.maybe = maybe;
    prev.at = Date.now();
  } else {
    if (room.people.length >= MAX_PEOPLE) throw new Error('참여 인원이 가득 찼어요.');
    room.people.push({ name: name, dates: clean, maybe: maybe, at: Date.now() });
  }
  save_(room, 'vote', name, before);
  return { ok: true, room: room };
}

function leave_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
  const before = JSON.parse(JSON.stringify(room));
  const name = text_(p.name, 20);
  room.people = room.people.filter(x => x.name !== name);
  save_(room, 'leave', name, before);
  return { ok: true, room: room };
}

function cleanDates_(room, arr) {
  const outArr = [];
  (Array.isArray(arr) ? arr : []).forEach(d => {
    d = String(d);
    if (isDate_(d) && d >= room.start && d <= room.end && outArr.indexOf(d) < 0) outArr.push(d);
  });
  return outArr.sort();
}

function from_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
  const before = JSON.parse(JSON.stringify(room));
  const name = text_(p.name, 20);
  if (!name) throw new Error('이름을 적어 주세요.');
  const station = text_(p.station, 20);
  let me = room.people.filter(x => x.name === name)[0];
  if (!me) {
    if (room.people.length >= MAX_PEOPLE) throw new Error('참여 인원이 가득 찼어요.');
    me = { name: name, dates: [], maybe: [], at: Date.now() };
    room.people.push(me);
  }
  if (station) me.from = station; else delete me.from;
  save_(room, 'from', name, before);
  return { ok: true, room: room };
}

function fix_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
  const before = JSON.parse(JSON.stringify(room));
  const date = String(p.date || '');
  if (!date) { delete room.fixed; save_(room, 'unfix', text_(p.name, 20), before); return { ok: true, room: room }; }
  if (!isDate_(date) || date < room.start || date > room.end) throw new Error('후보 기간 안의 날짜를 골라 주세요.');
  const time = /^([01]\d|2[0-3]):[0-5]\d$/.test(String(p.time || '')) ? String(p.time) : '';
  room.fixed = { date: date, time: time, by: text_(p.name, 20) };
  save_(room, 'fix', text_(p.name, 20), before);
  return { ok: true, room: room };
}

function rules_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
  const before = JSON.parse(JSON.stringify(room));
  const must = [];
  (Array.isArray(p.must) ? p.must : []).slice(0, 10).forEach(n => {
    n = text_(n, 20);
    if (n && must.indexOf(n) < 0) must.push(n);
  });
  room.rules = { must: must, min: Math.max(0, Math.min(MAX_PEOPLE, parseInt(p.min, 10) || 0)) };
  if (p.size !== undefined) room.size = Math.max(0, Math.min(MAX_PEOPLE, parseInt(p.size, 10) || 0));
  save_(room, 'rules', '', before);
  return { ok: true, room: room };
}
