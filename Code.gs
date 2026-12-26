/**
 * Сервер олимпиады «Пять уровней» на Google Apps Script + Google Таблица.
 * 1) Создайте Google-таблицу → Расширения → Apps Script → вставьте этот код вместо содержимого Code.gs.
 * 2) Настройки проекта (шестерёнка) → Свойства скрипта → добавьте ADMIN_PASSWORD = ваш пароль разработчика.
 *    (Можно и отдельный проект на script.google.com: тогда таблица создастся сама, ссылка — в журнале setup.
 *     Чтобы подключить существующую таблицу, добавьте свойство скрипта SHEET_ID = ID таблицы из её адреса.)
 * 3) Выберите функцию setup и нажмите «Выполнить» (разрешите доступ к таблице).
 * 4) Начать развёртывание → Новое развёртывание → Тип: Веб-приложение;
 *    Запуск от имени: «Я»; У кого есть доступ: «Все». Скопируйте URL веб-приложения.
 * 5) Вставьте URL в файл сайта: window.FZ_API_URL = "https://script.google.com/macros/s/…/exec";
 * Обновление кода: вставьте новый код → Развернуть → Управление развёртываниями → ✎ (изменить) →
 *    Версия: «Новая версия» → Развернуть. URL при этом не меняется.
 */
var SH = {
  Users: ['id','created','email','ph','salt','token','role','track','lname','fname','mname','org','city','spec','course','exp','grade','phone','sen'],
  Attempts: ['id','uid','round','started','finished','score','max','pct','passed','dur','certNo','answers'],
  Reviews: ['id','uid','name','role','stars','text','date','hidden'],
  Messages: ['id','date','name','contact','text']
};
var PASS = [0, 60, 60, 65, 65, 70];
var TIME = [0, 25, 30, 35, 40, 45];
var TIME_INC = [0, 20, 20, 25, 25, 30], PASS_INC = 50; // инклюзивный трек «Открытый мир»
var NUMS = {created:1,round:1,started:1,finished:1,score:1,max:1,pct:1,dur:1,stars:1,date:1,course:1,grade:1,sen:1};

/* Таблица данных: таблица, к которой привязан скрипт; иначе — таблица из свойства SHEET_ID;
   иначе создаётся новая таблица, и её ID запоминается в SHEET_ID. */
var _DB = null;
function DB() {
  if (_DB) return _DB;
  var a = null; try { a = SpreadsheetApp.getActive(); } catch (e) {}
  if (a) return (_DB = a);
  var P = PropertiesService.getScriptProperties(), id = P.getProperty('SHEET_ID');
  if (id) return (_DB = SpreadsheetApp.openById(id.trim()));
  _DB = SpreadsheetApp.create('Олимпиада «Бес деңгей» — деректер');
  P.setProperty('SHEET_ID', _DB.getId());
  return _DB;
}

function setup() {
  var ss = DB();
  Object.keys(SH).forEach(function (n) {
    var s = ss.getSheetByName(n) || ss.insertSheet(n);
    s.getRange(1, 1, s.getMaxRows(), SH[n].length).setNumberFormat('@');
    s.getRange(1, 1, 1, SH[n].length).setValues([SH[n]]).setFontWeight('bold');
    s.setFrozenRows(1);
  });
  Logger.log('Таблица данных: ' + ss.getUrl());
  if (!PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD')) {
    Logger.log('Не забудьте добавить свойство скрипта ADMIN_PASSWORD (пароль разработчика)!');
  }
}

function isSen(u) { u = u || {}; return Number(u.sen) > 0 || u.track === 'inc'; }

function doGet() { return out({ ok: true, service: 'fizolimp' }); }

function doPost(e) {
  var res, lock = LockService.getScriptLock();
  try {
    var q = JSON.parse(e.postData.contents);
    lock.waitLock(25000);
    res = handle(q);
  } catch (err) {
    res = { ok: false, error: String((err && err.message) || err) };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
  return out(res);
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- хранилище ---------- */
var HEADOK = {};
function sheet(n) { var s = DB().getSheetByName(n); if (!s) { setup(); s = DB().getSheetByName(n); }
  if (!HEADOK[n]) { HEADOK[n] = 1; if (s.getLastColumn() < SH[n].length) s.getRange(1, 1, 1, SH[n].length).setValues([SH[n]]).setFontWeight('bold'); }
  return s; }
function rows(n) {
  var v = sheet(n).getDataRange().getValues(), h = v.shift();
  return v.map(function (r, i) { var o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = NUMS[k] ? Number(r[j] || 0) : (k === 'passed' || k === 'hidden') ? String(r[j]) === 'true' : String(r[j]); }); return o; });
}
function safe(v) { v = v == null ? '' : String(v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function line(n, o) { return SH[n].map(function (k) { return safe(o[k]); }); }
function append(n, o) { sheet(n).appendRow(line(n, o)); }
function update(n, o) { sheet(n).getRange(o._row, 1, 1, SH[n].length).setValues([line(n, o)]); }
function removeRows(n, list) { list.map(function (o) { return o._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sheet(n).deleteRow(r); }); }
function clip(s, n) { return String(s == null ? '' : s).slice(0, n); }
function sha(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function uid() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function pub(u) { var r = {}; Object.keys(u).forEach(function (k) { if (['ph', 'salt', 'token', '_row'].indexOf(k) < 0) r[k] = u[k]; }); return r; }
function short(u) { return u.lname + ' ' + String(u.fname || '').charAt(0) + '.'; }
function userBy(token) { if (!token) throw new Error('Войдите в кабинет.'); var u = rows('Users').filter(function (x) { return x.token === token; })[0]; if (!u) throw new Error('Сессия устарела, войдите снова.'); return u; }
function isAdmin(t) { if (!t || !CacheService.getScriptCache().get('adm_' + t)) throw new Error('Нет доступа: войдите заново.'); }
function eligible(atts, r) {
  var f = atts.filter(function (a) { return a.finished; });
  if (f.some(function (a) { return a.round === r; })) return false;
  if (r === 1) return true;
  var p = f.filter(function (a) { return a.round === r - 1; })[0];
  return !!(p && p.passed);
}
function rating() {
  var U = rows('Users'), A = rows('Attempts').filter(function (a) { return a.finished; }), by = {};
  A.forEach(function (a) { (by[a.uid] = by[a.uid] || []).push(a); });
  return U.filter(function (u) { return by[u.id]; }).map(function (u) {
    var a = by[u.id], rs = [1, 2, 3, 4, 5].map(function (r) { var x = a.filter(function (y) { return y.round === r; })[0]; return x ? (x.passed ? 'p' : 'f') : ''; });
    var passed = 0; for (var r = 1; r <= 5; r++) { if (rs[r - 1] === 'p') passed = r; else break; }
    return { name: short(u), sen: isSen(u) ? 1 : 0, track: u.track, org: u.org, city: u.city, rounds: rs, passed: passed,
      total: Math.round(a.reduce(function (s, x) { return s + x.score; }, 0) * 10) / 10, last: Math.max.apply(null, a.map(function (x) { return x.finished; })) };
  }).sort(function (x, y) { return y.passed - x.passed || y.total - x.total || x.last - y.last; });
}

/* ---------- действия ---------- */
function handle(q) {
  var now = Date.now();
  switch (q.action) {
    case 'register': {
      var u = q.user || {}, email = clip(u.email, 120).trim().toLowerCase();
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email) || !u.lname || !u.fname || !/^[0-9a-f]{64}$/.test(q.ph || '')) throw new Error('Проверьте данные регистрации.');
      if (['school', 'uni', 'tch', 'inc'].indexOf(u.role) < 0 || ['g7', 'g8', 'g9', 'g10', 'g11', 'uni', 'tch', 'inc'].indexOf(u.track) < 0) throw new Error('Неверная категория.');
      if (rows('Users').some(function (x) { return x.email === email; })) throw new Error('Пользователь с таким e-mail уже зарегистрирован. Войдите в кабинет.');
      var salt = uid(), rec = { id: uid(), created: now, email: email, ph: sha(salt + '|' + q.ph), salt: salt, token: Utilities.getUuid(), role: u.role, track: u.track,
        lname: clip(u.lname, 60), fname: clip(u.fname, 60), mname: clip(u.mname, 60), org: clip(u.org, 160), city: clip(u.city, 80), spec: clip(u.spec, 120),
        course: Number(u.course) || '', exp: clip(u.exp, 10), grade: Number(u.grade) || '', phone: clip(u.phone, 30), sen: (Number(u.sen) || u.track === 'inc') ? 1 : 0 };
      append('Users', rec);
      return { ok: true, token: rec.token, user: pub(rec) };
    }
    case 'login': {
      var em = clip(q.email, 120).trim().toLowerCase(), x = rows('Users').filter(function (r) { return r.email === em; })[0];
      if (!x || x.ph !== sha(x.salt + '|' + q.ph)) throw new Error('Неверный e-mail или пароль.');
      if (!x.token) { x.token = Utilities.getUuid(); update('Users', x); }
      return { ok: true, token: x.token, user: pub(x) };
    }
    case 'me': {
      var me = userBy(q.token);
      return { ok: true, user: pub(me), attempts: rows('Attempts').filter(function (a) { return a.uid === me.id; }).map(function (a) { delete a.answers; delete a._row; return a; }) };
    }
    case 'start': {
      var su = userBy(q.token), r = Number(q.round), my = rows('Attempts').filter(function (a) { return a.uid === su.id; });
      var open = my.filter(function (a) { return a.round === r && !a.finished; })[0];
      if (open) return { ok: true, started: open.started };
      if (!(r >= 1 && r <= 5) || !eligible(my, r)) throw new Error('Этот тур сейчас недоступен.');
      append('Attempts', { id: uid(), uid: su.id, round: r, started: now, finished: 0 });
      return { ok: true, started: now };
    }
    case 'submit': {
      var bu = userBy(q.token), rr = Number(q.round);
      var at = rows('Attempts').filter(function (a) { return a.uid === bu.id && a.round === rr && !a.finished; })[0];
      if (!at) throw new Error('Попытка не найдена или уже сдана.');
      var max = Math.min(100, Math.max(1, Number(q.max) || 60)), score = Math.min(max, Math.max(0, Number(q.score) || 0)), pct = Math.round(score / max * 100);
      var inc = bu.track === 'inc', lim = (inc ? TIME_INC : TIME)[rr] * (isSen(bu) ? 1.5 : 1);
      var late = now - at.started > (lim + 3) * 60000;
      var n = rows('Attempts').filter(function (a) { return a.finished; }).length + 1;
      at.finished = now; at.score = score; at.max = max; at.pct = pct; at.passed = pct >= (inc ? PASS_INC : PASS[rr]) && !late; at.dur = Math.round((now - at.started) / 1000);
      at.certNo = 'FZ-' + new Date().getFullYear() + '-' + ('0000' + n).slice(-5); at.answers = clip(JSON.stringify(q.answers || []), 45000);
      update('Attempts', at);
      delete at.answers; delete at._row;
      return { ok: true, attempt: at };
    }
    case 'rating': return { ok: true, rows: rating() };
    case 'verify': {
      var vno = clip(q.no, 40).trim().toUpperCase(), vg = /-G$/.test(vno), vn0 = vg ? vno.slice(0, -2) : vno;
      var va = rows('Attempts').filter(function (a) { return a.finished && a.certNo === vn0; })[0];
      if (!va || (vg && !(va.round === 5 && va.passed))) return { ok: true, found: false };
      var vu = rows('Users').filter(function (x) { return x.id === va.uid; })[0] || {};
      var vt = vg ? rows('Attempts').filter(function (a) { return a.uid === va.uid && a.finished; }).reduce(function (s, a) { return s + a.score; }, 0) : va.score, vm = vg ? 300 : va.max;
      return { ok: true, found: true, cert: { no: vno, name: [vu.lname, vu.fname, vu.mname].filter(function (x) { return x; }).join(' '), track: vu.track, round: va.round,
        score: Math.round(vt * 10) / 10, max: vm, pct: Math.round(vt / vm * 100), passed: va.passed, date: va.finished, grand: vg ? 1 : 0 } };
    }
    case 'stats': { var rt = rating(); return { ok: true, v: 3, users: rows('Users').length, done: rt.filter(function (x) { return x.passed === 5; }).length }; }
    case 'reviews': return { ok: true, rows: rows('Reviews').filter(function (x) { return !x.hidden; }).sort(function (a, b) { return b.date - a.date; }).map(function (x) { return { id: x.id, name: x.name, role: x.role, stars: x.stars, text: x.text, date: x.date }; }) };
    case 'addReview': {
      var ru = userBy(q.token), st = Math.min(5, Math.max(1, Number(q.stars) || 5)), t = clip(q.text, 1500).trim();
      if (t.length < 5) throw new Error('Отзыв слишком короткий.');
      append('Reviews', { id: uid(), uid: ru.id, name: short(ru), role: ru.track, stars: st, text: t, date: now, hidden: false });
      return { ok: true };
    }
    case 'feedback': {
      var ft = clip(q.text, 3000).trim(); if (!ft) throw new Error('Пустое сообщение.');
      append('Messages', { id: uid(), date: now, name: clip(q.name, 120), contact: clip(q.contact, 160), text: ft });
      return { ok: true };
    }
    case 'adminLogin': {
      var pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
      if (!pw) throw new Error('На сервере не задано свойство ADMIN_PASSWORD.');
      if (String(q.pw) !== pw) { Utilities.sleep(800); throw new Error('Неверный пароль разработчика.'); }
      var tok = Utilities.getUuid(); CacheService.getScriptCache().put('adm_' + tok, '1', 21600);
      return { ok: true, atoken: tok };
    }
    case 'adminData': {
      isAdmin(q.atoken);
      return { ok: true, users: rows('Users').map(pub), attempts: rows('Attempts').map(function (a) { try { a.answers = a.answers ? JSON.parse(a.answers) : []; } catch (e) { a.answers = []; } delete a._row; return a; }),
        reviews: rows('Reviews').map(function (x) { delete x._row; return x; }), msgs: rows('Messages').map(function (x) { delete x._row; return x; }) };
    }
    case 'adminOp': {
      isAdmin(q.atoken); var id = String(q.id), extra = {};
      if (q.op === 'resetAttempt') removeRows('Attempts', rows('Attempts').filter(function (a) { return a.id === id; }));
      if (q.op === 'deleteUser') { removeRows('Attempts', rows('Attempts').filter(function (a) { return a.uid === id; })); removeRows('Reviews', rows('Reviews').filter(function (a) { return a.uid === id; })); removeRows('Users', rows('Users').filter(function (a) { return a.id === id; })); }
      if (q.op === 'hideReview' || q.op === 'showReview') rows('Reviews').filter(function (a) { return a.id === id; }).forEach(function (a) { a.hidden = q.op === 'hideReview'; update('Reviews', a); });
      if (q.op === 'deleteReview') removeRows('Reviews', rows('Reviews').filter(function (a) { return a.id === id; }));
      if (q.op === 'deleteMsg') removeRows('Messages', rows('Messages').filter(function (a) { return a.id === id; }));
      if (q.op === 'resetPw') {
        var pu = rows('Users').filter(function (a) { return a.id === id; })[0]; if (!pu) throw new Error('Участник не найден');
        var np = Math.random().toString(36).slice(2, 10); pu.salt = uid(); pu.ph = sha(pu.salt + '|' + sha('fz5|' + pu.email + '|' + np)); pu.token = Utilities.getUuid(); update('Users', pu); extra.pw = np;
      }
      extra.ok = true; return extra;
    }
  }
  throw new Error('Неизвестное действие');
}
