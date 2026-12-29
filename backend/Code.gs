/**
 * 爸媽走玉里：同步與提醒
 * 貼在 Google 試算表的「擴充功能 → Apps Script」。
 * 金鑰只存在指令碼屬性，不要寫進這個檔案。
 * @OnlyCurrentDoc
 */
var TZ = 'Asia/Taipei', DATA = '資料', LOG = '簽到紀錄';
var PEOPLE = { dad: '爸爸', mom: '媽媽', s1: '老大', s2: '老二', s3: '老三' }, WALK = ['dad', 'mom'];
var PLACES = { school: '玉里國小', temple: '玉泉寺', shrine: '玉里神社', bike: '玉富自行車道', walami: '瓦拉米步道', daylily: '赤科山' };
// 許願樹：7、20、60 天，每天 25 分鐘，一天最多算 60 分鐘；爸媽都走滿才結果
var PACE = 25, CAP = 60, TIER = [7, 20, 60];
var WISH = [
  { spa: '泡溫泉', card: '收到鼓勵卡', cup: '喝杯好咖啡', fruit: '買愛吃的水果', call: '全家視訊聊天' },
  { meal: '全家吃大餐', film: '看一場電影', shoe: '買雙好走的鞋', photo: '拍一張全家福', tea: '收到點心禮盒' },
  { trip: '兩天一夜旅行', home: '全家團聚一個週末', hill: '全家一起爬山', gift: '挑一份想要的禮物' }
];
// 星期日到星期六；遠程的瓦拉米和赤科山不自動建議
var WEEK = ['shrine', 'school', 'temple', 'school', 'temple', 'bike', 'temple'];
var ID = /^[\w-]{1,40}$/;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('爸媽走玉里')
    .addItem('1. 初始化', 'setup')
    .addItem('2. 產生邀請連結', 'showLinks')
    .addItem('3. 設定 LINE 金鑰', 'setLine')
    .addItem('4. 設定氣象署授權碼', 'setCwa')
    .addItem('5. 綁定家人的 LINE', 'showPair')
    .addItem('6. 傳一則測試提醒', 'testSend')
    .addSeparator()
    .addItem('開啟每日提醒', 'remindOn')
    .addItem('關閉每日提醒', 'remindOff')
    .addItem('手機遺失：作廢連結', 'revoke')
    .addToUi();
}
function props() { return PropertiesService.getScriptProperties(); }
function key() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }
function sheet(n) { var s = SpreadsheetApp.getActive(); return s.getSheetByName(n) || s.insertSheet(n); }

function setup() {
  var p = props();
  Object.keys(PEOPLE).forEach(function (w) { if (!p.getProperty('k_' + w)) p.setProperty('k_' + w, key()); });
  if (!p.getProperty('hook')) p.setProperty('hook', key());
  var d = sheet(DATA);
  if (!d.getLastRow()) d.appendRow(['代號', '內容（程式用，請不要改）']);
  writeLog(load());
  SpreadsheetApp.getUi().alert('初始化完成。接著請部署成網頁應用程式，再選「2. 產生邀請連結」。');
}

// ---------- 儲存 ----------
function load() {
  var s = sheet(DATA), o = { checkins: {}, people: {}, wishes: {}, stations: {}, spots: {} }, n = s.getLastRow();
  if (n < 2) return o;
  s.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) {
    var a = String(r[0]).split('/');
    try { if (Object.prototype.hasOwnProperty.call(o, a[0]) && ID.test(a[1])) o[a[0]][a[1]] = JSON.parse(r[1]); } catch (e) { }
  });
  return o;
}
function store(o) {
  var rows = [];
  Object.keys(o).forEach(function (c) { Object.keys(o[c]).forEach(function (i) { rows.push([c + '/' + i, JSON.stringify(o[c][i])]); }); });
  var s = sheet(DATA), old = s.getLastRow() - 1;
  if (rows.length) s.getRange(2, 1, rows.length, 2).setValues(rows);
  if (old > rows.length) s.getRange(2 + rows.length, 1, old - rows.length, 2).clearContent();
  writeLog(o);
}
function safe(v) { v = String(v); return /^[=+\-@\t\r]/.test(v) ? "'" + v : v; }
function placeName(o, id) { return PLACES[id] || (o.stations[id] && o.stations[id].name) || '家附近散步'; }
function personName(o, w) { return (o.people[w] && o.people[w].name) || PEOPLE[w]; }
function writeLog(o) {
  var s = sheet(LOG), rows = Object.keys(o.checkins).map(function (i) { return o.checkins[i]; })
    .sort(function (a, b) { return a.day < b.day ? 1 : a.day > b.day ? -1 : b.at - a.at; })
    .map(function (c) { return [c.day, safe(personName(o, c.who)), safe(placeName(o, c.place)), c.min, c.kind === 'hike' ? '爬山爬坡' : '平路散步']; });
  s.clearContents();
  s.getRange(1, 1, rows.length + 1, 5).setValues([['日期', '誰', '到了哪一站', '預計分鐘', '怎麼走']].concat(rows));
}

// ---------- 網頁同步 ----------
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function whoIs(k) {
  if (typeof k !== 'string' || k.length < 32) return null;
  var p = props(), f = Object.keys(PEOPLE).filter(function (w) { return p.getProperty('k_' + w) === k; });
  return f[0] || null;
}
function doGet() { return out({ ok: true }); }
function doPost(e) {
  var raw = (e && e.postData && e.postData.contents) || '', b;
  if (raw.length > 300000) return out({ error: 'big' });
  try { b = JSON.parse(raw); } catch (x) { return out({ error: 'bad' }); }
  if (b && Array.isArray(b.events)) return lineHook(e, b);
  var who = whoIs(b && b.k);
  if (!who) return out({ error: 'revoked' });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out({ error: 'busy' });
  try {
    var o = load(), ops = Array.isArray(b.ops) ? b.ops.slice(0, 1000) : [], n = 0;
    ops.forEach(function (x) { if (apply(o, who, x)) n++; });
    if (n) { store(o); SpreadsheetApp.flush(); try { tellDone(o); } catch (z) { } }
    return out({ who: who, data: o, tip: !walker(who) ? null : plan(o, who, new Date(), cachedRain(dayStr(new Date()))) });
  } finally { lock.releaseLock(); }
}
function own(o, k) { return Object.prototype.hasOwnProperty.call(o, k); }
function walker(w) { return WALK.indexOf(w) >= 0; }
// 從種下那天起，爸爸和媽媽各自累積的分鐘數
function sums(o) {
  var t = o.wishes.tree, d = {}, s = { dad: 0, mom: 0 };
  if (!t) return s;
  Object.keys(o.checkins).forEach(function (i) { var c = o.checkins[i]; if (walker(c.who) && c.day >= t.day) d[c.who + c.day] = (d[c.who + c.day] || 0) + c.min; });
  Object.keys(d).forEach(function (k) { s[k.slice(0, 3)] += Math.min(CAP, d[k]); });
  return s;
}
function ripe(o, i) { var s = sums(o); return !!o.wishes.tree && Math.min(s.dad, s.mom) >= TIER[i] * PACE; }
function picks(v) {
  if (!Array.isArray(v) || v.length !== 3) return null;
  var a = v.map(function (x, i) {
    if (!x) return null;
    if (typeof x.k === 'string' && own(WISH[i], x.k)) return { k: x.k, t: WISH[i][x.k] };
    var t = str(x.t, 16); return t ? { k: 'own', t: t } : null;
  });
  return a.every(Boolean) ? a : null;
}
function int(v, a, z) { return typeof v === 'number' && Math.floor(v) === v && v >= a && v <= z ? v : null; }
function str(v, n) { return typeof v === 'string' ? v.trim().slice(0, n) : ''; }
function dayStr(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function addDays(d, n) { return new Date(d.getTime() + n * 864e5); }
function realDay(s) {
  if (typeof s !== 'string' || !/^\d{4}-\d\d-\d\d$/.test(s)) return false;
  var d = new Date(s + 'T00:00:00Z');
  return !isNaN(d) && d.toISOString().slice(0, 10) === s && s <= dayStr(addDays(new Date(), 1));
}
// 伺服器端再驗一次；只能新增、刪除自己的簽到
function apply(o, who, x) {
  if (!x || !Object.prototype.hasOwnProperty.call(o, x.c) || !ID.test(x.id)) return false;
  var id = x.id, v = x.v, t = o[x.c], has = Object.prototype.hasOwnProperty.call(t, id);
  var known = function (p) { return Object.prototype.hasOwnProperty.call(PLACES, p) || Object.prototype.hasOwnProperty.call(o.stations, p); };
  if (x.c === 'checkins') {
    if (!walker(who)) return false;
    if (v === null) { if (!has || t[id].who !== who) return false; delete t[id]; return true; }
    if (has || !v || Object.keys(t).length >= 20000) return false;
    var m = int(v.min, 5, 720);
    if (!m || !realDay(v.day)) return false;
    var at = Object.keys(t).reduce(function (a, k) { return Math.max(a, t[k].at); }, 0) + 1;
    t[id] = { who: who, place: known(v.place) ? v.place : '', kind: v.kind === 'hike' ? 'hike' : 'walk', min: m, day: v.day, at: at };
    return true;
  }
  if (x.c === 'people') {
    var n = v && str(v.name, 8);
    if (!n || !own(PEOPLE, id) || (walker(who) && who !== id)) return false;
    t[id] = { name: n }; return true;
  }
  if (x.c === 'wishes') {
    var all = Object.keys(PEOPLE), tree = t.tree;
    // 每人只能寫自己的願望，種下後就不能再改；重新許願由下面的 tree 一次清空
    if (own(PEOPLE, id)) {
      if (id !== who || tree) return false;
      if (v === null) { if (!has) return false; delete t[id]; return true; }
      var a = v && picks(v.p); if (!a) return false;
      t[id] = { p: a }; return true;
    }
    if (id !== 'tree') return false;
    if (v === null) {
      if (!tree || !tree.got.every(Boolean)) return false;
      var q = {}; all.forEach(function (w) { q[w] = t[w].p; delete t[w]; });
      t['r-' + tree.day] = { day: tree.day, got: tree.got, p: q }; delete t.tree; return true;
    }
    if (!v) return false;
    if (!tree) {
      if (!all.every(function (w) { return own(t, w); }) || !realDay(v.day) || v.day < dayStr(addDays(new Date(), -30))) return false;
      t.tree = { day: v.day, got: ['', '', ''] }; return true;
    }
    if (!Array.isArray(v.got)) return false;
    var hit = false;
    tree.got.forEach(function (g, i) { if (!g && v.got[i] && realDay(v.got[i]) && ripe(o, i)) { tree.got[i] = v.got[i]; hit = true; } });
    return hit;
  }
  if (x.c === 'stations') {
    var s = v && str(v.name, 14);
    if (!s || (!has && Object.keys(t).length >= 60)) return false;
    t[id] = { name: s }; return true;
  }
  if (x.c === 'spots') {
    if (!known(id) || !Array.isArray(v) || v.length !== 2 || !v.every(function (q) { return typeof q === 'number' && isFinite(q); }) || Math.abs(v[0]) > 90 || Math.abs(v[1]) > 180) return false;
    t[id] = [v[0], v[1]]; return true;
  }
  return false;
}

// ---------- 建議與天氣 ----------
function plan(o, who, date, rain) {
  var day = dayStr(date), before = dayStr(addDays(date, -1)), mins = 0;
  Object.keys(o.checkins).forEach(function (i) { var c = o.checkins[i]; if (c.who === who && c.day === before) mins += c.min; });
  if (rain !== null && rain >= 60) return { place: '', min: 0, rain: rain, why: 'rain' };
    if (mins >= 90) return { place: 'school', min: 20, rain: rain, why: 'easy' };
  return { place: rain !== null && rain >= 30 ? 'school' : WEEK[new Date(day + 'T00:00:00Z').getUTCDay()], min: PACE, rain: rain, why: '' };
}
// 氣象署花蓮縣 3 天預報；取玉里鎮當天 06:00 到 12:00 的最高降雨機率
function parseRain(json, day) {
  var town = null, best = null;
  (function find(x) {
    if (!x || typeof x !== 'object' || town) return;
    if ((x.LocationName || x.locationName) === '玉里鎮' && (x.WeatherElement || x.weatherElement)) { town = x; return; }
    Object.keys(x).forEach(function (k) { find(x[k]); });
  })(json);
  if (!town) return null;
  (town.WeatherElement || town.weatherElement).forEach(function (el) {
    (el.Time || el.time || []).forEach(function (t) {
      var a = t.StartTime || t.startTime, z = t.EndTime || t.endTime;
      if (!a || !z || new Date(a) >= new Date(day + 'T12:00:00+08:00') || new Date(z) <= new Date(day + 'T06:00:00+08:00')) return;
      (t.ElementValue || t.elementValue || []).forEach(function (v) {
        var p = v.ProbabilityOfPrecipitation;
        if (p === undefined || p === '' || p === '-' || isNaN(p)) return;
        best = Math.max(best === null ? 0 : best, Number(p));
      });
    });
  });
  return best;
}
function fetchRain(day) {
  var k = props().getProperty('cwa'); if (!k) return null;
  try {
    var r = UrlFetchApp.fetch('https://opendata.cwa.gov.tw/api/v1/rest/datastore/F-D0047-041?format=JSON&LocationName=' + encodeURIComponent('玉里鎮') + '&Authorization=' + encodeURIComponent(k), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return null;
    var n = parseRain(JSON.parse(r.getContentText()), day);
    if (n !== null) props().setProperty('rain', JSON.stringify([day, n]));
    return n;
  } catch (e) { return null; }
}
function cachedRain(day) { try { var a = JSON.parse(props().getProperty('rain')); return a && a[0] === day ? a[1] : null; } catch (e) { return null; } }
function tipText(o, t, tomorrow) {
  var d = tomorrow ? '明天' : '今天', w = t.rain === null ? '天氣資料暫時查不到，出門前請先看天空。' : '上午降雨機率最高 ' + t.rain + '%。';
  if (t.why === 'rain') return d + '建議：休息，或在家裡動一動。\n' + w + '\n休息不會倒退。';
  return d + '建議：' + placeName(o, t.place) + '，約 ' + t.min + ' 分鐘。\n' + (t.why === 'easy' ? '前一天走得多，' + d + '輕鬆走就好。\n' : '') + w + (t.rain !== null && t.rain >= 30 ? '記得帶雨具。' : '') + '\n' +
    (tomorrow ? '記得準備水和好走的鞋。' : '到了請按「我到了」。不舒服就休息。') + '\n有颱風、豪雨或地震消息，請不要出門。';
}

// ---------- LINE ----------
// 願望結果時通知綁定的兒子，每人每個階段只通知一次
function tellDone(o) {
  var p = props(), t = o.wishes.tree; if (!t) return;
  TIER.forEach(function (d, i) {
    if (t.got[i] || !ripe(o, i)) return;
    var msg = '爸爸、媽媽都走滿 ' + d + ' 天的目標了！\n可以兌現的願望：\n' + Object.keys(PEOPLE).map(function (w) { return personName(o, w) + '：' + o.wishes[w].p[i].t; }).join('\n');
    Object.keys(PEOPLE).forEach(function (w) {
      var to = p.getProperty('u_' + w), k = 'told_' + t.day + '_' + d + '_' + w;
      if (walker(w) || !to || p.getProperty('off_' + w) || p.getProperty(k)) return;
      if (lineApi('push', { to: to, messages: [{ type: 'text', text: msg }] }) === 200) p.setProperty(k, '1');
    });
  });
}
function lineApi(path, body) {
  var k = props().getProperty('line'); if (!k) return 0;
  return UrlFetchApp.fetch('https://api.line.me/v2/bot/message/' + path, { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + k }, payload: JSON.stringify(body), muteHttpExceptions: true }).getResponseCode();
}
function remind(tomorrow, test) {
  var date = addDays(new Date(), tomorrow ? 1 : 0), day = dayStr(date), rain = fetchRain(day), o = load(), p = props(), res = [];
  ['dad', 'mom'].forEach(function (w) {
    var to = p.getProperty('u_' + w);
    if (!to) { res.push(personName(o, w) + '：還沒綁定'); return; }
    if (p.getProperty('off_' + w) && !test) return;
    // 今天已經簽到就不再打擾
    if (!tomorrow && !test && Object.keys(o.checkins).some(function (i) { var c = o.checkins[i]; return c.who === w && c.day === day; })) return;
    var code = lineApi('push', { to: to, messages: [{ type: 'text', text: tipText(o, plan(o, w, date, rain), tomorrow) }] });
    res.push(personName(o, w) + '：' + (code === 200 ? '已送出' : '失敗，代碼 ' + code));
  });
  return res;
}
function eveningReminder() { remind(true, false); }
function morningReminder() { remind(false, false); }
function dropTriggers() { ScriptApp.getProjectTriggers().forEach(function (t) { if (/^(evening|morning)Reminder$/.test(t.getHandlerFunction())) ScriptApp.deleteTrigger(t); }); }
function remindOn() {
  dropTriggers();
  ScriptApp.newTrigger('eveningReminder').timeBased().atHour(19).nearMinute(30).everyDays(1).inTimezone(TZ).create();
  ScriptApp.newTrigger('morningReminder').timeBased().atHour(6).nearMinute(30).everyDays(1).inTimezone(TZ).create();
  SpreadsheetApp.getUi().alert('已開啟。每天大約晚上 7:30 和早上 6:30 發送，前後可能差 15 分鐘。');
}
function remindOff() { dropTriggers(); SpreadsheetApp.getUi().alert('已關閉每日提醒。'); }
function testSend() { SpreadsheetApp.getUi().alert(remind(false, true).join('\n') + (props().getProperty('cwa') && cachedRain(dayStr(new Date())) === null ? '\n天氣：沒有取得預報' : '')); }

// Apps Script 讀不到 LINE 的簽章標頭，所以改用網址裡的密鑰加上一次性綁定碼
function lineHook(e, b) {
  var p = props(), done = HtmlService.createHtmlOutput('ok');
  if (!e.parameter || !p.getProperty('hook') || e.parameter.h !== p.getProperty('hook')) return done;
  b.events.slice(0, 20).forEach(function (v) {
    if (!v || v.type !== 'message' || !v.message || v.message.type !== 'text' || !v.source || v.source.type !== 'user' || !/^U[0-9a-f]{32}$/.test(v.source.userId)) return;
    var txt = String(v.message.text).trim(), u = v.source.userId, say = '', mine = Object.keys(PEOPLE).filter(function (w) { return p.getProperty('u_' + w) === u; })[0];
    if (/^\d{6}$/.test(txt)) {
      var c = null; try { c = JSON.parse(p.getProperty('pair')); } catch (x) { }
      if (c && Date.now() < c.until && c.tries < 5) {
        var w = c.codes[txt];
        if (w) { delete c.codes[txt]; p.setProperty('u_' + w, u); p.deleteProperty('off_' + w); say = '綁定成功，' + PEOPLE[w] + '。之後會收到' + (walker(w) ? '走路建議' : '願望結果的通知') + '。\n不想收到時，請傳「停止提醒」。'; }
        else { c.tries++; say = '號碼不對，請再看一次。'; }
        p.setProperty('pair', JSON.stringify(c));
      } else say = '這個號碼已經過期，請家人重新產生。';
    } else if (mine && txt === '停止提醒') { p.setProperty('off_' + mine, '1'); say = '好，已停止提醒。想再收到時，請傳「開始提醒」。'; }
    else if (mine && txt === '開始提醒') { p.deleteProperty('off_' + mine); say = '好，已重新開始提醒。'; }
    if (say && v.replyToken) lineApi('reply', { replyToken: v.replyToken, messages: [{ type: 'text', text: say }] });
  });
  return done;
}

// ---------- 選單視窗 ----------
function ask(title, msg) { var ui = SpreadsheetApp.getUi(), r = ui.prompt(title, msg, ui.ButtonSet.OK_CANCEL); return r.getSelectedButton() === ui.Button.OK ? r.getResponseText().trim() : ''; }
function html(s) { return String(s).replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }
function box(title, rows) {
  var h = rows.map(function (r) { return '<p style="font:16px sans-serif;margin:12px 0 4px">' + html(r[0]) + '</p>' + (r[1] ? '<textarea readonly rows="3" style="width:100%;font:14px monospace" onclick="this.select()">' + html(r[1]) + '</textarea>' : ''); }).join('');
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(h).setWidth(560).setHeight(460), title);
}
function webUrl() {
  var p = props(), u = p.getProperty('url');
  if (!u) {
    u = ask('網頁應用程式網址', '貼上部署後得到的網址，結尾是 /exec');
    if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(u)) { SpreadsheetApp.getUi().alert('網址不對，應該以 https://script.google.com/macros/s/ 開頭，以 /exec 結尾。'); return ''; }
    p.setProperty('url', u);
  }
  return u;
}
function showLinks() {
  var p = props(); if (!p.getProperty('k_dad')) return SpreadsheetApp.getUi().alert('請先選「1. 初始化」。');
  var u = webUrl(); if (!u) return;
  var site = p.getProperty('site');
  if (!site) {
    site = ask('簽到網站網址', '貼上 GitHub Pages 的網址，例如 https://帳號.github.io/yuli-walk/').replace(/\/?$/, '/');
    if (!/^https:\/\/[\w.-]+\/([\w.-]+\/)*$/.test(site)) return SpreadsheetApp.getUi().alert('網址不對，請重新複製。');
    p.setProperty('site', site);
  }
  var id = u.split('/')[5];
  box('邀請連結（每人不同，請單獨傳給本人）', Object.keys(PEOPLE).map(function (w) { return [PEOPLE[w], site + '?openExternalBrowser=1#' + id + '.' + p.getProperty('k_' + w)]; })
    .concat([['連結等於鑰匙，不要傳到群組。', '']]));
}
function setLine() { var k = ask('LINE 金鑰', '貼上 Channel access token（只會存在這份試算表的指令碼屬性）'); if (k) { props().setProperty('line', k); SpreadsheetApp.getUi().alert('已儲存。'); } }
function setCwa() { var k = ask('氣象署授權碼', '貼上授權碼'); if (k) { props().setProperty('cwa', k); SpreadsheetApp.getUi().alert('已儲存。'); } }
function showPair() {
  var p = props(); if (!p.getProperty('hook')) return SpreadsheetApp.getUi().alert('請先選「1. 初始化」。');
  var u = webUrl(); if (!u) return;
  var c = {}, num = function () { return String(100000 + parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 900000); }, k = [];
  Object.keys(PEOPLE).forEach(function (w) { var n = num(); while (c[n]) n = num(); c[n] = w; k.push(n); });
  p.setProperty('pair', JSON.stringify({ codes: c, until: Date.now() + 30 * 60000, tries: 0 }));
  box('綁定 LINE（30 分鐘內有效）', [['Webhook 網址，貼到 LINE Developers', u + '?h=' + p.getProperty('hook')]].concat(Object.keys(PEOPLE).map(function (w, i) { return [PEOPLE[w] + '加好友後，傳這個號碼' + (walker(w) ? '' : '（不想收通知可以不綁）'), k[i]]; })));
}
function revoke() {
  var a = ask('作廢連結', '要作廢誰的？請輸入：爸爸、媽媽、老大、老二 或 老三'), w = Object.keys(PEOPLE).filter(function (k) { return PEOPLE[k] === a; })[0];
  if (!w) return SpreadsheetApp.getUi().alert('沒有作廢任何連結。');
  props().setProperty('k_' + w, key());
  SpreadsheetApp.getUi().alert('舊連結已失效。請選「2. 產生邀請連結」，把新的傳給本人。');
}
