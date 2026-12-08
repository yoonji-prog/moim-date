/**
 * 모임 일정 맞추기 — 저장 API (Google Apps Script 웹 앱)
 * 저장소: Script Properties (방 하나 = 키 하나, JSON)
 * 프런트(GitHub Pages)에서 GET ?action=get&room=CODE, POST(text/plain JSON)로 호출한다.
 */
const MAX_PEOPLE = 50;
const MAX_DAYS = 120;
const KEEP_DAYS = 180; // 마지막 수정 후 이 기간이 지난 방은 정리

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

function load_(code) {
  const raw = props_().getProperty('room:' + code);
  return raw ? JSON.parse(raw) : null;
}

function save_(room) {
  room.updated = Date.now();
  props_().setProperty('room:' + room.code, JSON.stringify(room));
}

function text_(v, max) {
  return String(v || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

function isDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(s); }

function dayDiff_(a, b) {
  return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400000);
}

function create_(p) {
  cleanup_();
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
    if (!props_().getProperty('room:' + c)) { code = c; break; }
  }
  if (!code) throw new Error('코드를 만들지 못했어요. 다시 시도해 주세요.');

  const min = Math.max(0, Math.min(MAX_PEOPLE, parseInt(p.min, 10) || 0));
  const size = Math.max(0, Math.min(MAX_PEOPLE, parseInt(p.size, 10) || 0));
  const room = { code: code, title: title, place: place, start: start, end: end, size: size, created: Date.now(), rules: { must: [], min: min }, people: [] };
  save_(room);
  return { ok: true, room: room };
}

function vote_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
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
  save_(room);
  return { ok: true, room: room };
}

function leave_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
  const name = text_(p.name, 20);
  room.people = room.people.filter(x => x.name !== name);
  save_(room);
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
  save_(room);
  return { ok: true, room: room };
}

function fix_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
  const date = String(p.date || '');
  if (!date) { delete room.fixed; save_(room); return { ok: true, room: room }; }
  if (!isDate_(date) || date < room.start || date > room.end) throw new Error('후보 기간 안의 날짜를 골라 주세요.');
  const time = /^([01]\d|2[0-3]):[0-5]\d$/.test(String(p.time || '')) ? String(p.time) : '';
  room.fixed = { date: date, time: time, by: text_(p.name, 20) };
  save_(room);
  return { ok: true, room: room };
}

function rules_(p) {
  const room = load_(code_(p.room));
  if (!room) throw new Error('없는 초대 코드예요.');
  const must = [];
  (Array.isArray(p.must) ? p.must : []).slice(0, 10).forEach(n => {
    n = text_(n, 20);
    if (n && must.indexOf(n) < 0) must.push(n);
  });
  room.rules = { must: must, min: Math.max(0, Math.min(MAX_PEOPLE, parseInt(p.min, 10) || 0)) };
  if (p.size !== undefined) room.size = Math.max(0, Math.min(MAX_PEOPLE, parseInt(p.size, 10) || 0));
  save_(room);
  return { ok: true, room: room };
}

function cleanup_() {
  const all = props_().getProperties();
  const limit = Date.now() - KEEP_DAYS * 86400000;
  Object.keys(all).forEach(k => {
    if (k.indexOf('room:') !== 0) return;
    try {
      const r = JSON.parse(all[k]);
      if ((r.updated || r.created || 0) < limit) props_().deleteProperty(k);
    } catch (err) { props_().deleteProperty(k); }
  });
}
