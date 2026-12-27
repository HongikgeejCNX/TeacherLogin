/**
 * Hongik GeeJ bridge — paste into the "Over Time" sheet (Extensions > Apps Script).
 *
 * 1) Two-way sync between the month tabs of this sheet and the teacher portal.
 * 2) Gemini proxy for the portal's AI helper (only signed-in school devices can use it).
 *
 * Project Settings > Script properties (type these yourself, never in the code):
 *   SCHOOL_CODE     the school code used on the portal
 *   GEMINI_API_KEY  key from Google AI Studio
 * Then run  setup()  once, and Deploy > Web app (Execute as: Me, Who has access: Anyone).
 */

var SB_URL = 'https://eohqsuousvumdhvwwfsr.supabase.co';
var SB_KEY = 'sb_publishable_OiVTz6D3-eEPxo03ZWPsFA_3D1ACUPZ'; // public key
var MODEL = 'gemini-flash-latest';
var FIRST_ROW = 12;
var STATE_TAB = '_sync';
var MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
var NAMES = {
  taehyun: ['แทฮยอน', '김태현', '태현', 'Taehyun'],
  eunha: ['อึนนา', '박은나', '은나', 'Eunna', 'Eunha'],
  sua: ['ซูอา', '이수아', '수아', 'Sua'],
  sol: ['โซล', '솔', 'Sol'],
  saeroi: ['แซรอยด์', '새로이', 'Saeroyi', 'Saeroi']
};

function setup() {
  ScriptApp.getProjectTriggers().forEach(function (tr) { ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('syncNow').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('syncNow').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
  syncNow();
}

/* ---------- portal database ---------- */

function api_(path, method, body, token) {
  var res = UrlFetchApp.fetch(SB_URL + path, {
    method: method,
    contentType: 'application/json',
    headers: { apikey: SB_KEY, Authorization: 'Bearer ' + (token || SB_KEY) },
    payload: body ? JSON.stringify(body) : undefined,
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  var text = res.getContentText();
  if (code < 200 || code >= 300) throw new Error(path.split('?')[0] + ' HTTP ' + code + ' ' + text.slice(0, 200));
  return text ? JSON.parse(text) : null;
}

function token_() {
  var props = PropertiesService.getScriptProperties();
  var refresh = props.getProperty('SB_REFRESH');
  if (refresh) {
    var again = api_('/auth/v1/token?grant_type=refresh_token', 'post', { refresh_token: refresh });
    props.setProperty('SB_REFRESH', again.refresh_token);
    return again.access_token;
  }
  var code = props.getProperty('SCHOOL_CODE');
  if (!code) throw new Error('Set SCHOOL_CODE in Script properties');
  var session = api_('/auth/v1/signup', 'post', {});
  var answer = api_('/rest/v1/rpc/enroll_device', 'post', { p_code: String(code).trim() }, session.access_token);
  if (answer !== 'ok') throw new Error('School code was not accepted: ' + answer);
  props.setProperty('SB_REFRESH', session.refresh_token);
  return session.access_token;
}

function readStore_(token, name) {
  var rows = api_('/rest/v1/portal_stores?select=data&store_name=eq.' + name, 'get', null, token);
  if (!rows.length || !rows[0].data) throw new Error('Cannot read ' + name + ' from the portal; nothing was changed');
  return rows[0].data;
}

function writeStore_(token, name, data) {
  api_('/rest/v1/rpc/upsert_portal_store', 'post', { p_name: name, p_data: data, p_updated_at: new Date().toISOString() }, token);
}

/* ---------- reading both sides ---------- */

function teacherOf_(label) {
  var s = String(label || '').toLowerCase();
  if (!s) return '';
  for (var id in NAMES) {
    for (var i = 0; i < NAMES[id].length; i++) {
      if (s.indexOf(NAMES[id][i].toLowerCase()) >= 0) return id;
    }
  }
  return '';
}

function monthTabs_() {
  var out = [];
  SpreadsheetApp.getActive().getSheets().forEach(function (sh) {
    var parts = sh.getName().trim().split(/\s+/);
    var m = MONTHS.indexOf(parts[0]);
    if (m >= 0 && /^\d{4}$/.test(parts[1] || '')) out.push({ sheet: sh, year: Number(parts[1]), month: m + 1 });
  });
  return out;
}

/** Day of month inside this tab; tolerates day/month typed the other way round. */
function dayIn_(value, shown, month) {
  if (value instanceof Date) {
    if (value.getMonth() + 1 === month) return value.getDate();
    if (value.getDate() === month) return value.getMonth() + 1;
    return 0;
  }
  var p = String(shown || '').split(/[^0-9]+/).filter(String).map(Number);
  if (p.length < 3) return 0;
  var rest = p.filter(function (n) { return n < 1900; });
  if (rest[0] === month) return rest[1] || 0;
  if (rest[1] === month) return rest[0] || 0;
  return 0;
}

function hm_(text) {
  var s = String(text || '');
  var m = s.match(/(\d{1,2}):(\d{2})/);
  if (!m) return '';
  var h = Number(m[1]);
  if (/pm|หลังเที่ยง|오후/i.test(s) && h < 12) h += 12;
  if (/am|ก่อนเที่ยง|오전/i.test(s) && h === 12) h = 0;
  return ('0' + h).slice(-2) + ':' + m[2];
}

function isOnline_(text) { return /ออนไลน์|온라인|online/i.test(String(text || '')); }

function readSheet_() {
  var rows = {};
  monthTabs_().forEach(function (tab) {
    var last = tab.sheet.getLastRow();
    if (last < FIRST_ROW) return;
    var range = tab.sheet.getRange(FIRST_ROW, 2, last - FIRST_ROW + 1, 6); // B..G
    var values = range.getValues();
    var shown = range.getDisplayValues();
    for (var i = 0; i < values.length; i++) {
      var teacher = teacherOf_(shown[i][0]);
      var day = dayIn_(values[i][1], shown[i][1], tab.month);
      var start = hm_(shown[i][4]);
      var end = hm_(shown[i][5]);
      if (!teacher || !day || !start || !end) continue;
      var date = tab.year + '-' + ('0' + tab.month).slice(-2) + '-' + ('0' + day).slice(-2);
      rows[teacher + '|' + date + '|' + start] = {
        teacher: teacher, date: date, start: start, end: end,
        subject: shown[i][2], online: isOnline_(shown[i][3]),
        tab: tab, row: FIRST_ROW + i
      };
    }
  });
  return rows;
}

function readPortal_(ot, pt) {
  var rows = {};
  var months = {};
  monthTabs_().forEach(function (t) { months[t.year + '-' + ('0' + t.month).slice(-2)] = true; });
  function add(teacher, item, online, subject, ref) {
    if (!item.date || !item.start || !item.end || !months[String(item.date).slice(0, 7)]) return;
    rows[teacher + '|' + item.date + '|' + item.start] = {
      teacher: teacher, date: item.date, start: item.start, end: item.end,
      subject: subject, online: online, ref: ref
    };
  }
  ['taehyun', 'eunha', 'sua', 'saeroi'].forEach(function (id) {
    ((ot[id] && ot[id].items) || []).forEach(function (o) {
      if (o.auto) return;
      add(id, o, o.place === 'online' || o.rate === 200, String(o.subjectTh || o.subject || '').replace(/^OT · /, '').replace(/ · ออนไลน์$/, ''), o.id);
    });
  });
  (pt.records || []).forEach(function (r) {
    if (r.teacherId !== 'parttime' || (pt.deleted && pt.deleted[r.id])) return;
    add('sol', r, r.place === 'online', r.subject || '', r.id);
  });
  return rows;
}

/* ---------- writing ---------- */

function sig_(r) { return [r.end, r.online ? 1 : 0].join('|'); }

function writeSheetRow_(tab, row, r) {
  var p = r.date.split('-').map(Number);
  tab.sheet.getRange(row, 6, 1, 2).setNumberFormat('@'); // times stay as typed, 24-hour
  tab.sheet.getRange(row, 2, 1, 6).setValues([[
    NAMES[r.teacher][0],
    new Date(p[0], p[1] - 1, p[2], 12),
    r.subject || 'ภาษาเกาหลี: พื้นฐาน',
    r.online ? 'สอนออนไลน์ที่บ้าน' : 'ห้องสอนสดที่สถาบัน',
    r.start,
    r.end
  ]]);
}

function appendSheet_(r) {
  var ym = r.date.slice(0, 7);
  var tab = monthTabs_().filter(function (t) { return t.year + '-' + ('0' + t.month).slice(-2) === ym; })[0];
  if (!tab) return false;
  var cells = tab.sheet.getRange(FIRST_ROW, 2, tab.sheet.getMaxRows() - FIRST_ROW + 1, 6).getDisplayValues();
  for (var i = 0; i < cells.length; i++) {
    if (cells[i].join('').trim() === '') { writeSheetRow_(tab, FIRST_ROW + i, r); return true; }
  }
  console.warn('No empty row in ' + tab.sheet.getName() + ' for ' + r.teacher + ' ' + r.date);
  return false;
}

function putPortal_(ot, pt, r, old) {
  var now = new Date().toISOString();
  var id = (old && old.ref) || ('OTS-' + r.teacher + '-' + r.date + '-' + r.start.replace(':', ''));
  var hours = (Number(r.end.slice(0, 2)) * 60 + Number(r.end.slice(3)) - Number(r.start.slice(0, 2)) * 60 - Number(r.start.slice(3))) / 60;
  var rate = r.online ? 200 : 300;
  if (r.teacher === 'sol') {
    var prev = (pt.records || []).filter(function (x) { return x.id === id; })[0] || { teacherName: 'โซล', weeks: 1, students: [], source: 'sheet' };
    var weeks = Number(prev.weeks) || 1;
    pt.records = (pt.records || []).filter(function (x) { return x.id !== id; });
    if (pt.deleted) delete pt.deleted[id];
    pt.records.push(Object.assign({}, prev, {
      id: id, teacherId: 'parttime', date: r.date, start: r.start, end: r.end,
      hours: hours, weeks: weeks, totalHours: hours * weeks, rate: rate, totalBaht: Math.round(hours * weeks * rate),
      place: r.online ? 'online' : 'site', subject: r.subject || prev.subject || '', updatedAt: now
    }));
    return;
  }
  var box = ot[r.teacher] || { items: [] };
  var was = (box.items || []).filter(function (x) { return x.id === id; })[0] || { source: 'report', auto: false };
  box.items = (box.items || []).filter(function (x) { return x.id !== id; });
  box.items.push(Object.assign({}, was, {
    id: id, date: r.date, start: r.start, end: r.end,
    subject: r.subject || was.subject, subjectTh: r.subject || was.subjectTh, place: r.online ? 'online' : 'site', rate: rate
  }));
  box.updatedAt = now;
  ot[r.teacher] = box;
}

function dropPortal_(ot, pt, r) {
  var now = new Date().toISOString();
  if (r.teacher === 'sol') {
    pt.records = (pt.records || []).filter(function (x) { return x.id !== r.ref; });
    pt.deleted = pt.deleted || {};
    pt.deleted[r.ref] = now;
    return;
  }
  var box = ot[r.teacher];
  if (!box) return;
  box.items = (box.items || []).filter(function (x) { return x.id !== r.ref; });
  box.updatedAt = now;
}

/* ---------- sync ---------- */

function stateSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(STATE_TAB);
  if (!sh) { sh = ss.insertSheet(STATE_TAB); sh.hideSheet(); }
  return sh;
}

function loadState_() {
  var sh = stateSheet_();
  var n = sh.getLastRow();
  var out = {};
  if (n) sh.getRange(1, 1, n, 2).getDisplayValues().forEach(function (r) { if (r[0]) out[r[0]] = r[1]; });
  return out;
}

function saveState_(state) {
  var sh = stateSheet_();
  sh.clearContents();
  var rows = Object.keys(state).map(function (k) { return [k, state[k]]; });
  if (rows.length) sh.getRange(1, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
}

function syncNow() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    var token = token_();
    var ot = readStore_(token, 'otReports');
    var pt = readStore_(token, 'partTime');
    var sheet = readSheet_();
    var web = readPortal_(ot, pt);
    var last = loadState_();
    var keys = {};
    [sheet, web, last].forEach(function (m) { Object.keys(m).forEach(function (k) { keys[k] = true; }); });

    var next = {};
    var toDelete = [];
    var changedWeb = false;
    Object.keys(keys).forEach(function (k) {
      var parts = String(last[k] || '').split('@');
      var s = sheet[k], w = web[k], before = parts[0], missingSince = Number(parts[1]) || 0;
      if (before && !(s && w) && (s || w)) {
        if (!missingSince || Date.now() - missingSince < 10 * 60 * 1000) {
          next[k] = before + '@' + (missingSince || Date.now());
          return;
        }
      }
      if (s && w) {
        if (sig_(s) !== sig_(w)) {
          // whichever side changed since last time wins; the sheet wins a tie
          if (before === sig_(s)) { writeSheetRow_(s.tab, s.row, w); next[k] = sig_(w); return; }
          putPortal_(ot, pt, s, w); changedWeb = true;
        }
        next[k] = sig_(s);
      } else if (s) {
        if (before) toDelete.push({ key: k, side: 'sheet', row: s, sig: before });
        else { putPortal_(ot, pt, s); changedWeb = true; next[k] = sig_(s); }
      } else if (w) {
        if (before) toDelete.push({ key: k, side: 'web', row: w, sig: before });
        else if (appendSheet_(w)) { next[k] = sig_(w); }
      }
    });

    // a large batch of deletions usually means something is wrong: keep the data
    if (toDelete.length > 5) {
      console.warn('Skipped ' + toDelete.length + ' deletions, check the sheet');
      toDelete.forEach(function (d) { next[d.key] = d.sig; });
    } else {
      toDelete.forEach(function (d) {
        if (d.side === 'sheet') d.row.tab.sheet.getRange(d.row.row, 2, 1, 6).clearContent();
        else { dropPortal_(ot, pt, d.row); changedWeb = true; }
      });
    }

    if (changedWeb) {
      writeStore_(token, 'otReports', ot);
      writeStore_(token, 'partTime', pt);
    }
    saveState_(next);
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Gemini helper for the portal ---------- */

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, service: 'hongik-bridge', hasKey: !!PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') });
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_json' }); }
  try {
    // only a device that has entered the school code may use the key
    var staff = api_('/rest/v1/staff?select=portal_id&limit=1', 'get', null, String(body.token || ''));
    if (!staff.length) return json_({ ok: false, error: 'not_signed_in' });
  } catch (err) {
    return json_({ ok: false, error: 'not_signed_in' });
  }
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) return json_({ ok: false, error: 'missing_api_key' });

  var lang = body.lang === 'en' ? 'English' : body.lang === 'ko' ? 'Korean' : 'Thai';
  var system = [
    'You are the assistant inside the Hongik GeeJ language school staff portal.',
    'Answer in ' + lang + ' unless the user writes in another language. Be short and concrete.',
    'Use only the facts below about the school system and data. If something is not there, say so.',
    'You cannot change data yourself; tell the user which tab or button to use. Never ask for passwords.',
    String(body.systemHint || '').slice(0, 12000)
  ].join('\n');
  var contents = (body.history || []).slice(-8).map(function (m) {
    return { role: m.kind === 'me' ? 'user' : 'model', parts: [{ text: String(m.text || '').slice(0, 2000) }] };
  });
  contents.push({ role: 'user', parts: [{ text: String(body.message || '').slice(0, 4000) }] });

  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + MODEL + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': key },
    muteHttpExceptions: true,
    payload: JSON.stringify({ systemInstruction: { parts: [{ text: system }] }, contents: contents })
  });
  var data = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() !== 200) return json_({ ok: false, error: String((data.error && data.error.message) || res.getResponseCode()).slice(0, 200) });
  var parts = (((data.candidates || [])[0] || {}).content || {}).parts || [];
  var text = parts.map(function (p) { return p.text || ''; }).join('').trim();
  return json_(text ? { ok: true, text: text, model: MODEL } : { ok: false, error: 'empty_response' });
}
