// 우리들의 여행 - Google 시트 + Apps Script 서버
//
// 시트 구성 (setup() 실행 시 자동 생성)
//   여행 : 등록한 여행 목록 (한 줄에 여행 하나)
//
// 비밀번호와 Gemini API 키는 앱의 ⚙️ 설정에서 바꾸고, 스크립트 속성에 저장돼요.
// 바깥 정보는 이렇게 가져와요 (모두 무료)
//   장소 찾기   : Apps Script 기본 지도 서비스(Maps)
//   날씨        : Open-Meteo (키 필요 없음). 16일 안은 예보, 그보다 멀면 작년 같은 날짜 날씨
//   최신 소식   : 구글 뉴스 (키 필요 없음)
//   관광지·유행 : Gemini (⚙️ 설정에 API 키를 넣었을 때만)

const SHEET_TRIPS = '여행';
const TZ = 'Asia/Seoul';
const TRIP_COLS = ['id', 'title', 'place', 'placeLabel', 'lat', 'lng', 'country', 'start', 'end',
  'members', 'memo', 'image', 'ai', 'aiAt', 'createdAt', 'updatedAt', 'by', 'image2', 'image3', 'image4', 'image5'];
const C = {}; TRIP_COLS.forEach((k, i) => { C[k] = i; });
const DEFAULT_PIN = '8002';
const MAX_IMAGE_DATA = 45000;
const MAX_PHOTOS = 5;
const PHOTO_KEYS = ['image', 'image2', 'image3', 'image4', 'image5'];
const MAX_TRIPS = 500;

// ---------------------------------------------------------------- 웹앱 진입점

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('우리들의 여행')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setFaviconUrl('https://fonts.gstatic.com/s/e/notoemoji/latest/2708_fe0f/emoji.svg#.png');
}

// GitHub 웹 주소나 안드로이드 앱이 보내는 요청을 받는 입구예요. (기존 구글 화면은 위의 doGet 으로 그대로 열려요.)
// 받는 모양: { action, pin, payload } → 돌려주는 모양: { ok: true, result } 또는 { ok: false, error }
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = { ok: true, result: api(String(b.action || ''), b.pin == null ? '' : String(b.pin), b.payload == null ? null : b.payload) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err).replace(/^(Exception|Error): /, '') };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 화면(Index.html)이 google.script.run.api(...)로 호출하는 단일 진입점
function api(action, pin, payload) {
  checkPin_(pin);
  switch (action) {
    case 'check': return { ok: true, pinIsDefault: pin_() === DEFAULT_PIN };
    case 'load': return load_();
    case 'add': return withLock_(() => addTrip_(payload));
    case 'update': return withLock_(() => updateTrip_(payload));
    case 'delete': return withLock_(() => deleteTrip_(payload));
    case 'photos': return photos_(payload);
    case 'bg': return bg_();
    case 'saveBg': return withLock_(() => saveBg_(payload));
    case 'geocode': return geocode_(payload);
    case 'info': return info_(payload);
    case 'ai': return aiFor_(payload, true);
    case 'settings': return settingsView_();
    case 'saveSettings': saveSettings_(payload); return settingsView_();
    default: throw new Error('알 수 없는 요청이에요: ' + action);
  }
}

// ---------------------------------------------------------------- 최초 설정

// Apps Script 편집기에서 한 번 실행하세요. 다시 실행해도 데이터는 지워지지 않아요.
function setup() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const id = props_().getProperty('SHEET_ID');
    ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('우리들의 여행');
    props_().setProperty('SHEET_ID', ss.getId());
  }
  let sh = ss.getSheetByName(SHEET_TRIPS);
  if (!sh) sh = ss.insertSheet(SHEET_TRIPS);
  if (sh.getMaxColumns() < TRIP_COLS.length) sh.insertColumnsAfter(sh.getMaxColumns(), TRIP_COLS.length - sh.getMaxColumns());
  // 새 칸(사진 2~5번)이 생겼을 때도 제목 줄을 맞춰 줘요. 이미 있는 여행 데이터는 그대로예요.
  sh.getRange(1, 1, 1, TRIP_COLS.length).setValues([TRIP_COLS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  // 날짜가 자동으로 날짜 형식으로 바뀌지 않게 글자 형식으로
  sh.getRange(1, C.start + 1, sh.getMaxRows(), 2).setNumberFormat('@');
  if (!props_().getProperty('PIN')) props_().setProperty('PIN', DEFAULT_PIN);
  // 권한 승인을 한 번에 받기 위해 바깥 연결과 지도를 한 번씩 써 봐요
  UrlFetchApp.fetch('https://api.open-meteo.com/v1/forecast?latitude=37.57&longitude=126.98&daily=temperature_2m_max&forecast_days=1', { muteHttpExceptions: true });
  Maps.newGeocoder().setLanguage('ko').geocode('서울');
  Logger.log('설정 완료. 웹 앱으로 배포한 뒤 비밀번호 change-me 로 들어가세요.');
  Logger.log('구글 시트 주소: ' + ss.getUrl());
}

function ss_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const id = props_().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('연결된 구글 시트가 없어요. Apps Script에서 setup()을 먼저 실행해 주세요.');
}
function sheet_() {
  const sh = ss_().getSheetByName(SHEET_TRIPS);
  if (!sh) throw new Error('"여행" 시트가 없어요. Apps Script에서 setup()을 먼저 실행해 주세요.');
  if (sh.getMaxColumns() < TRIP_COLS.length) sh.insertColumnsAfter(sh.getMaxColumns(), TRIP_COLS.length - sh.getMaxColumns());
  return sh;
}
function props_() { return PropertiesService.getScriptProperties(); }
function todayStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function cellDate_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '').trim(); }

// ---------------------------------------------------------------- 배경화면 (모두에게 똑같이)
// 기본 배경 6가지(앱 화면에서 그려요) 또는 내 사진 1장. 사진은 '배경' 시트 1행에 45,000자씩 나눠 저장해요.
const BG_PRESETS = ['ocean', 'sunset', 'night', 'forest', 'sakura', 'snow'];
const SHEET_BG = '배경';
const BG_MAX = 135000, BG_CHUNK = 45000;
function bgView_() {
  const p = props_();
  return {
    kind: p.getProperty('BG_KIND') || 'none', id: p.getProperty('BG_ID') || '',
    dim: Math.max(0, Math.min(2, Number(p.getProperty('BG_DIM') || 1))), rev: p.getProperty('BG_REV') || '',
  };
}
// 사진 배경의 내용. 화면을 열 때마다 보내지 않고, 바뀐 걸 알았을 때만 따로 받아가요.
function bg_() {
  const sh = ss_().getSheetByName(SHEET_BG);
  if (!sh || sh.getLastRow() < 1) return { image: '', rev: '' };
  const v = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
  const image = v.map(x => String(x || '')).join('');
  return { image: /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(image) ? image : '', rev: props_().getProperty('BG_REV') || '' };
}
function saveBg_(p) {
  p = p || {};
  const pr = props_();
  if (p.dim != null) pr.setProperty('BG_DIM', String(Math.max(0, Math.min(2, Math.floor(Number(p.dim)) || 0))));
  const kind = String(p.kind || '');
  if (kind === 'none') {
    pr.setProperty('BG_KIND', 'none'); pr.deleteProperty('BG_ID'); pr.setProperty('BG_REV', String(Date.now()));
  } else if (kind === 'preset') {
    if (BG_PRESETS.indexOf(String(p.id)) < 0) throw new Error('없는 배경이에요.');
    pr.setProperty('BG_KIND', 'preset'); pr.setProperty('BG_ID', String(p.id)); pr.setProperty('BG_REV', String(Date.now()));
  } else if (kind === 'photo') {
    const img = String(p.image || '');
    if (!/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(img)) throw new Error('사진 형식이 맞지 않아요.');
    if (img.length > BG_MAX) throw new Error('사진이 너무 커요. 다른 사진을 골라 주세요.');
    const ss = ss_();
    const sh = ss.getSheetByName(SHEET_BG) || ss.insertSheet(SHEET_BG);
    const chunks = [];
    for (let i = 0; i < img.length; i += BG_CHUNK) chunks.push(img.slice(i, i + BG_CHUNK));
    sh.clear();
    if (sh.getMaxColumns() < chunks.length) sh.insertColumnsAfter(sh.getMaxColumns(), chunks.length - sh.getMaxColumns());
    sh.getRange(1, 1, 1, chunks.length).setNumberFormat('@').setValues([chunks]);
    pr.setProperty('BG_KIND', 'photo'); pr.deleteProperty('BG_ID'); pr.setProperty('BG_REV', String(Date.now()));
  } else if (kind) throw new Error('알 수 없는 배경이에요.');
}

// ---------------------------------------------------------------- 비밀번호와 설정

function pin_() { return props_().getProperty('PIN') || DEFAULT_PIN; }

// 10분 안에 20번 넘게 틀리면 10분간 잠가요
function checkPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pinFails') || 0);
  if (fails >= 20) throw new Error('LOCKED');
  if (String(pin || '') !== pin_()) {
    cache.put('pinFails', String(fails + 1), 600);
    throw new Error('AUTH');
  }
}

function settingsView_() {
  const key = props_().getProperty('GEMINI_KEY') || '';
  return {
    pinIsDefault: pin_() === DEFAULT_PIN,
    keyMasked: key ? key.slice(0, 4) + '••••' + key.slice(-4) : '',
    model: props_().getProperty('GEMINI_MODEL') || '',
    musicUrl: props_().getProperty('MUSIC_URL') || '',
  };
}

// 유튜브 링크, mp3 파일 주소(https), 구글 드라이브 공유 링크. 비우면 앱 기본 음악이 나와요.
function normalizeMusic_(u) {
  u = String(u || '').trim();
  if (!u) return '';
  const yt = u.match(/(?:youtube\.com\/(?:watch\?(?:[^#\s]*&)?v=|shorts\/|embed\/|live\/)|youtu\.be\/)([\w-]{11})/);
  if (yt) return 'https://www.youtube.com/watch?v=' + yt[1];
  const m = u.match(/drive\.google\.com\/file\/d\/([\w-]{10,})/) || u.match(/drive\.google\.com\/(?:open|uc)\?[^#]*\bid=([\w-]{10,})/);
  if (m) return 'https://drive.google.com/uc?export=download&id=' + m[1];
  if (!/^https:\/\/\S{4,500}$/.test(u)) throw new Error('음악 주소는 유튜브 링크, mp3 파일 주소(https://…), 구글 드라이브 공유 링크 중 하나여야 해요.');
  return u;
}

function saveSettings_(p) {
  p = p || {};
  if (p.pin != null) {
    const pin = String(p.pin).trim();
    if (pin.length < 4) throw new Error('비밀번호는 4글자 이상으로 정해 주세요.');
    if (pin === DEFAULT_PIN) throw new Error('처음 비밀번호(change-me)와 다른 값으로 정해 주세요.');
    props_().setProperty('PIN', pin);
  }
  if (p.music != null) {
    const m = normalizeMusic_(p.music);
    if (m) props_().setProperty('MUSIC_URL', m); else props_().deleteProperty('MUSIC_URL');
  }
  if (p.clearKey) {
    props_().deleteProperty('GEMINI_KEY');
    props_().deleteProperty('GEMINI_MODEL');
  } else if (p.key) {
    const key = String(p.key).trim();
    // 예전 키는 AIza…, 새 키는 AQ.… 로 시작해요
    if (!/^[A-Za-z0-9._-]{30,200}$/.test(key)) throw new Error('Gemini API 키 형식이 아니에요. AI Studio에서 "키 복사"로 키 전체를 복사해 주세요.');
    const old = props_().getProperty('GEMINI_KEY');
    props_().setProperty('GEMINI_KEY', key);
    props_().deleteProperty('GEMINI_MODEL');
    try { pickModel_(true); } // 키가 맞는지 바로 확인해요
    catch (e) {
      if (old) props_().setProperty('GEMINI_KEY', old); else props_().deleteProperty('GEMINI_KEY');
      throw e;
    }
  }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let extra;
  try { extra = fn(); } finally { lock.releaseLock(); }
  return Object.assign(load_(), extra || {});
}

// ---------------------------------------------------------------- 읽기

function rows_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, TRIP_COLS.length).getValues();
}

function toTrip_(r) {
  return {
    id: String(r[C.id]), title: String(r[C.title]), place: String(r[C.place] || ''), placeLabel: String(r[C.placeLabel] || ''),
    lat: r[C.lat] === '' ? null : Number(r[C.lat]), lng: r[C.lng] === '' ? null : Number(r[C.lng]),
    country: String(r[C.country] || ''), start: cellDate_(r[C.start]), end: cellDate_(r[C.end]) || cellDate_(r[C.start]),
    members: String(r[C.members] || '').split(',').map(s => s.trim()).filter(Boolean),
    memo: String(r[C.memo] || ''), image: photosOf_(r)[0] || '', photoCount: photosOf_(r).length, hasAi: !!r[C.ai],
    createdAt: Number(r[C.createdAt]) || 0, updatedAt: Number(r[C.updatedAt]) || 0, by: String(r[C.by] || ''),
  };
}

function load_() {
  const trips = rows_().filter(r => r[C.id]).map(toTrip_);
  return { trips, today: todayStr_(), pinIsDefault: pin_() === DEFAULT_PIN, hasKey: !!props_().getProperty('GEMINI_KEY'),
    music: props_().getProperty('MUSIC_URL') || '', bg: bgView_() };
}

function findRow_(id) {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1 || !id) return null;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return { sh, row: i + 2 };
  return null;
}

// ---------------------------------------------------------------- 쓰기

// 한 여행의 사진(최대 5장). 목록에는 첫 장만 보내고, 나머지는 여행을 열 때 따로 가져와요.
function photosOf_(r) {
  return PHOTO_KEYS.map(k => cleanImage_(r[C[k]])).filter(Boolean);
}
function photos_(p) {
  const f = findRow_(p && p.id);
  if (!f) throw new Error('이미 삭제된 여행이에요. 화면을 새로고침해 주세요.');
  const r = f.sh.getRange(f.row, 1, 1, TRIP_COLS.length).getValues()[0];
  return { id: String(r[C.id]), images: photosOf_(r) };
}

function cleanImage_(v) {
  const s = String(v || '').trim();
  return s.length <= MAX_IMAGE_DATA && /^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(s) ? s : '';
}
function isDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(s) && !isNaN(new Date(s + 'T00:00:00Z')); }

function clean_(p) {
  p = p || {};
  const title = String(p.title || '').trim().slice(0, 40);
  const place = String(p.place || '').trim().slice(0, 40);
  if (!place) throw new Error('여행 간 곳을 입력해 주세요.');
  const start = String(p.start || ''), end = String(p.end || '') || start;
  if (!isDate_(start)) throw new Error('출발 날짜를 골라 주세요.');
  if (!isDate_(end)) throw new Error('도착 날짜가 올바르지 않아요.');
  if (end < start) throw new Error('돌아오는 날이 출발일보다 빨라요.');
  const lat = Number(p.lat), lng = Number(p.lng);
  const hasPos = p.lat != null && p.lat !== '' && isFinite(lat) && isFinite(lng) && Math.abs(lat) <= 90 && Math.abs(lng) <= 180;
  const members = (Array.isArray(p.members) ? p.members : String(p.members || '').split(','))
    .map(s => String(s).trim().slice(0, 12)).filter(Boolean).slice(0, 20);
  const list = Array.isArray(p.images) ? p.images : (p.image ? [p.image] : []);
  const imgs = list.map(cleanImage_).filter(Boolean).slice(0, MAX_PHOTOS);
  const photos = {};
  PHOTO_KEYS.forEach((k, i) => { photos[k] = imgs[i] || ''; });
  return Object.assign({
    title: title || place + ' 여행', place,
    placeLabel: String(p.placeLabel || '').trim().slice(0, 80),
    lat: hasPos ? Math.round(lat * 1e5) / 1e5 : '', lng: hasPos ? Math.round(lng * 1e5) / 1e5 : '',
    country: String(p.country || '').trim().slice(0, 30),
    start, end, members: members.join(', '),
    memo: String(p.memo || '').trim().slice(0, 300),
  }, photos);
}
function by_(p) { return String((p && p.by) || '').trim().slice(0, 20); }

function addTrip_(p) {
  const t = clean_(p);
  const sh = sheet_();
  if (sh.getLastRow() - 1 >= MAX_TRIPS) throw new Error('여행은 ' + MAX_TRIPS + '개까지 등록할 수 있어요.');
  const now = Date.now(), id = Utilities.getUuid();
  const row = TRIP_COLS.map(k => k === 'id' ? id : k === 'createdAt' || k === 'updatedAt' ? now : k === 'by' ? by_(p) : k === 'ai' || k === 'aiAt' ? '' : t[k]);
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setNumberFormats([TRIP_COLS.map(k => k === 'start' || k === 'end' ? '@' : 'General')]).setValues([row]);
  return { newId: id };
}

function updateTrip_(p) {
  const f = findRow_(p && p.id);
  if (!f) throw new Error('이미 삭제된 여행이에요. 화면을 새로고침해 주세요.');
  const t = clean_(p);
  const old = f.sh.getRange(f.row, 1, 1, TRIP_COLS.length).getValues()[0];
  const placeChanged = String(old[C.place]) !== t.place || String(old[C.start]) !== t.start || cellDate_(old[C.end]) !== t.end;
  const row = TRIP_COLS.map((k, i) => {
    if (k === 'id' || k === 'createdAt' || k === 'by') return old[i];
    if (k === 'updatedAt') return Date.now();
    if (k === 'ai' || k === 'aiAt') return placeChanged ? '' : old[i]; // 장소나 날짜가 바뀌면 추천을 다시 받아요
    return t[k];
  });
  f.sh.getRange(f.row, 1, 1, row.length).setValues([row]);
}

function deleteTrip_(p) {
  const f = findRow_(p && p.id);
  if (f) f.sh.deleteRow(f.row);
}

// ---------------------------------------------------------------- 장소 찾기

function geocode_(p) {
  const q = String((p && p.q) || '').trim().slice(0, 60);
  if (!q) throw new Error('찾을 장소를 입력해 주세요.');
  const key = 'geo_' + Utilities.base64EncodeWebSafe(Utilities.newBlob(q).getBytes()).slice(0, 200);
  const cache = CacheService.getScriptCache();
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const res = Maps.newGeocoder().setLanguage('ko').geocode(q);
  const list = ((res && res.results) || []).slice(0, 6).map(r => {
    const comp = r.address_components || [];
    const country = (comp.find(c => (c.types || []).indexOf('country') >= 0) || {}).long_name || '';
    return { label: r.formatted_address, lat: r.geometry.location.lat, lng: r.geometry.location.lng, country };
  });
  const out = { results: list };
  cache.put(key, JSON.stringify(out), 21600);
  return out;
}

// ---------------------------------------------------------------- 여행 정보 (날씨 · 소식 · 추천)

function tripById_(id) {
  const f = findRow_(id);
  if (!f) throw new Error('이미 삭제된 여행이에요. 화면을 새로고침해 주세요.');
  const r = f.sh.getRange(f.row, 1, 1, TRIP_COLS.length).getValues()[0];
  return { f, r, t: toTrip_(r) };
}

function info_(p) {
  const { r, t } = tripById_(p && p.id);
  const out = { id: t.id, weather: null, weatherErr: '', news: [], newsErr: '', ai: null, hasKey: !!props_().getProperty('GEMINI_KEY') };
  try { out.weather = weather_(t); } catch (e) { out.weatherErr = String(e.message || e); }
  try { out.news = news_(t); } catch (e) { out.newsErr = String(e.message || e); }
  if (r[C.ai]) { try { out.ai = JSON.parse(r[C.ai]); out.aiAt = Number(r[C.aiAt]) || 0; } catch (e) { } }
  return out;
}

function addDays_(s, n) {
  const d = new Date(s + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n);
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}
function dayDiff_(a, b) { return Math.round((new Date(a + 'T00:00:00Z') - new Date(b + 'T00:00:00Z')) / 86400000); }

function fetchJson_(url) {
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('날씨 서버 응답 오류 (' + res.getResponseCode() + ')');
  return JSON.parse(res.getContentText());
}

// 여행 기간(최대 10일)의 날씨. 16일 안이면 예보, 지난 여행이면 그날 실제 날씨, 더 먼 미래면 작년 같은 날짜 날씨.
function weather_(t) {
  if (t.lat == null || t.lng == null) throw new Error('장소 위치가 없어요. ✎ 수정에서 장소를 검색해서 골라 주세요.');
  const today = todayStr_();
  const start = t.start;
  let end = t.end > addDays_(t.start, 9) ? addDays_(t.start, 9) : t.end;
  const loc = 'latitude=' + t.lat + '&longitude=' + t.lng + '&timezone=auto';
  const key = ['wx', t.lat, t.lng, start, end, today].join('_');
  const cache = CacheService.getScriptCache();
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  let mode, data;
  const lastFc = addDays_(today, 15); // 예보는 오늘부터 16일까지
  if (end < today && dayDiff_(today, end) > 5) {
    mode = 'past'; // 다녀온 여행: 그날 실제 날씨
    data = fetchJson_('https://archive-api.open-meteo.com/v1/archive?' + loc + '&start_date=' + start + '&end_date=' + end +
      '&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_sum');
  } else if (start <= lastFc) {
    // 곧 가는 여행·여행 중·며칠 전에 다녀온 여행: 예보 서버(지난 며칠도 줘요)
    mode = end < today ? 'past' : 'forecast';
    if (end > lastFc) end = lastFc;
    data = fetchJson_('https://api.open-meteo.com/v1/forecast?' + loc + '&start_date=' + start + '&end_date=' + end +
      '&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max,precipitation_sum');
  } else {
    mode = 'lastYear'; // 아직 먼 여행: 작년 같은 날짜
    const shift = d => (Number(d.slice(0, 4)) - 1) + d.slice(4).replace('-02-29', '-02-28');
    data = fetchJson_('https://archive-api.open-meteo.com/v1/archive?' + loc + '&start_date=' + shift(start) + '&end_date=' + shift(end) +
      '&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_sum');
  }
  const d = data.daily || {};
  const days = (d.time || []).map((date, i) => ({
    date, code: d.weather_code ? d.weather_code[i] : null,
    max: d.temperature_2m_max ? d.temperature_2m_max[i] : null,
    min: d.temperature_2m_min ? d.temperature_2m_min[i] : null,
    pop: d.precipitation_probability_max ? d.precipitation_probability_max[i] : null,
    rain: d.precipitation_sum ? d.precipitation_sum[i] : null,
  }));
  const out = { mode, days, cut: t.end !== end };
  cache.put(key, JSON.stringify(out), 3 * 3600);
  return out;
}

// 구글 뉴스에서 최근 30일 여행 소식 6개
function news_(t) {
  const q = t.place + ' 여행';
  const key = 'nw_' + Utilities.base64EncodeWebSafe(Utilities.newBlob(q).getBytes()).slice(0, 200);
  const cache = CacheService.getScriptCache();
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const url = 'https://news.google.com/rss/search?q=' + encodeURIComponent(q + ' when:30d') + '&hl=ko&gl=KR&ceid=KR:ko';
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('뉴스를 불러오지 못했어요.');
  const items = XmlService.parse(res.getContentText()).getRootElement().getChild('channel').getChildren('item');
  const list = items.slice(0, 6).map(it => {
    const src = it.getChildText('source') || '';
    let title = it.getChildText('title') || '';
    if (src && title.endsWith(' - ' + src)) title = title.slice(0, -(src.length + 3));
    const link = it.getChildText('link') || '';
    return { title, source: src, link: /^https:\/\//.test(link) ? link : '', date: Utilities.formatDate(new Date(it.getChildText('pubDate')), TZ, 'M.d') };
  });
  cache.put(key, JSON.stringify(list), 3 * 3600);
  return list;
}

// ---------------------------------------------------------------- Gemini 추천 (관광지 · 유행 · 먹거리)

// 키로 쓸 수 있는 Flash 모델 중 가장 새것을 골라 7일 동안 기억해요
function pickModel_(force) {
  const p = props_();
  const key = p.getProperty('GEMINI_KEY');
  if (!key) throw new Error('NOKEY');
  const saved = p.getProperty('GEMINI_MODEL');
  if (saved && !force && Date.now() - Number(p.getProperty('GEMINI_MODEL_AT') || 0) < 7 * 86400000) return saved;
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) {
    let msg = '';
    try { msg = JSON.parse(res.getContentText()).error.message; } catch (e) { }
    throw new Error('Gemini API 키를 확인해 주세요. (응답 ' + res.getResponseCode() + (msg ? ': ' + msg : '') + ')');
  }
  const all = (JSON.parse(res.getContentText()).models || [])
    .filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
    .map(m => String(m.name).replace(/^models\//, ''))
    .filter(n => /^gemini-[\d.]+-flash/.test(n) && !/image|tts|audio|live|thinking|exp|embed/.test(n));
  const ver = n => Number((n.match(/^gemini-([\d.]+)/) || [])[1]) || 0;
  const order = (a, b) => (ver(b) - ver(a)) || ((/preview/.test(a) ? 1 : 0) - (/preview/.test(b) ? 1 : 0)) || (a.length - b.length);
  // Flash 모델을 새것부터, 그다음 가벼운 Flash-Lite 모델. 앞 모델이 바쁘면 다음 모델을 써요
  const models = all.filter(n => !/lite/.test(n)).sort(order).concat(all.filter(n => /lite/.test(n)).sort(order));
  if (!models.length) throw new Error('이 키로 쓸 수 있는 Gemini Flash 모델이 없어요.');
  p.setProperties({ GEMINI_MODEL: models[0], GEMINI_MODELS: JSON.stringify(models.slice(0, 6)), GEMINI_MODEL_AT: String(Date.now()) });
  return models[0];
}

function modelList_(force) {
  pickModel_(force || !props_().getProperty('GEMINI_MODELS')); // 예전 버전에서 넘어왔으면 목록을 새로 받아요
  try { const a = JSON.parse(props_().getProperty('GEMINI_MODELS') || '[]'); if (a.length) return a; } catch (e) { }
  return [props_().getProperty('GEMINI_MODEL')];
}

// 모델이 바쁘거나(503) 그 모델의 무료 사용량이 끝났으면(429) 잠깐 기다렸다가 다른 모델로 다시 해요
function gemini_(prompt) {
  const key = props_().getProperty('GEMINI_KEY');
  let models = modelList_(false), refreshed = false, busy = 0, quota = 0, lastMsg = '';
  for (let i = 0, tries = 0; i < models.length && tries < 6; tries++) {
    const model = models[i];
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { responseMimeType: 'application/json', temperature: 0.6 } }),
    });
    const code = res.getResponseCode();
    let body = {};
    try { body = JSON.parse(res.getContentText() || '{}'); } catch (e) { }
    lastMsg = (body.error && body.error.message) || String(code);
    if (code === 200) {
      const text = (((body.candidates || [])[0] || {}).content || { parts: [] }).parts.map(x => x.text || '').join('');
      const m = text.match(/\{[\s\S]*\}/);
      if (!m) { i++; continue; } // 답이 비었으면 다음 모델로
      return JSON.parse(m[0]);
    }
    if (code === 404 && !refreshed) { refreshed = true; models = modelList_(true); i = 0; continue; } // 모델이 없어졌으면 목록을 새로 받아요
    if (code === 503 || code === 500 || code === 504) {
      busy++;
      if (busy === 1) { Utilities.sleep(2000); continue; } // 같은 모델로 한 번 더
      Utilities.sleep(1000); i++; continue;
    }
    if (code === 429) { quota++; i++; continue; }
    throw new Error('Gemini 오류: ' + lastMsg);
  }
  if (busy && !quota) throw new Error('지금 Gemini 서버가 붐벼요. 1~2분 뒤에 다시 눌러 주세요.');
  if (quota) throw new Error('Gemini 무료 사용량을 다 썼어요. 잠시 후(또는 내일) 다시 눌러 주세요.');
  throw new Error('추천을 읽지 못했어요. 다시 눌러 주세요. (' + lastMsg + ')');
}

function strList_(a, n) {
  return (Array.isArray(a) ? a : []).slice(0, n).map(x => ({
    name: String((x && x.name) || '').slice(0, 40), desc: String((x && x.desc) || '').slice(0, 160),
  })).filter(x => x.name);
}

function aiFor_(p) {
  if (!props_().getProperty('GEMINI_KEY')) throw new Error('관광지 추천은 ⚙️ 설정에 Gemini API 키를 넣어야 쓸 수 있어요.');
  const { f, t } = tripById_(p && p.id);
  const cache = CacheService.getScriptCache();
  if (cache.get('ai_busy_' + t.id)) throw new Error('추천을 만드는 중이에요. 잠시만 기다려 주세요.');
  cache.put('ai_busy_' + t.id, '1', 180);
  try {
    const month = Number(t.start.slice(5, 7));
    const nights = dayDiff_(t.end, t.start);
    const prompt = [
      '너는 한국인 친구들의 여행을 돕는 여행 가이드야. 아래 여행에 맞춰 한국어로 추천해 줘.',
      '여행지: ' + t.place + (t.placeLabel ? ' (' + t.placeLabel + ')' : ''),
      '기간: ' + t.start + ' ~ ' + t.end + ' (' + (nights ? nights + '박 ' + (nights + 1) + '일' : '당일') + ', ' + month + '월)',
      t.members.length ? '함께 가는 사람: ' + t.members.length + '명' : '',
      '',
      '아래 JSON 형식으로만 답해. 설명은 한 문장, 50자 안쪽으로 짧게. 실제로 있는 곳만 적어.',
      '{"spots":[{"name":"관광지 이름","desc":"왜 가볼 만한지"}],',
      ' "trends":[{"name":"요즘 인기 있는 것(장소·체험·사진 명소·간식 등)","desc":"설명"}],',
      ' "foods":[{"name":"꼭 먹어볼 음식","desc":"설명"}],',
      ' "events":[{"name":"' + month + '월 무렵 축제·행사·제철","desc":"설명"}],',
      ' "tips":"이 시기 날씨와 옷차림, 준비물 팁 2~3문장"}',
      'spots 6개, trends 5개, foods 4개, events 0~3개.',
    ].filter(s => s !== '').join('\n');
    const raw = gemini_(prompt);
    const ai = {
      spots: strList_(raw.spots, 8), trends: strList_(raw.trends, 6), foods: strList_(raw.foods, 6),
      events: strList_(raw.events, 4), tips: String(raw.tips || '').slice(0, 400),
    };
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const g = findRow_(t.id) || f;
      g.sh.getRange(g.row, C.ai + 1, 1, 2).setValues([[JSON.stringify(ai), Date.now()]]);
    } finally { lock.releaseLock(); }
    return { id: t.id, ai, aiAt: Date.now() };
  } finally { cache.remove('ai_busy_' + t.id); }
}

// ===== 코드 끝 (이 줄까지 붙여넣었는지 확인하세요) =====
