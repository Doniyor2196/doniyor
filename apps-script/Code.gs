/**
 * Анонимный опросник по оценке менеджеров — серверная часть (Google Apps Script).
 * Привязывается к Google-таблице: Расширения → Apps Script.
 *
 * Анонимность: не сохраняются ни имя, ни e-mail, ни IP, ни точное время.
 * Хранится только дата (без времени) и случайный номер отправки.
 */

var SHEET_NAME = 'Responses';
var TIMEZONE = 'Asia/Tashkent';
var MAX_COMMENT = 1000;

// Должно совпадать с MANAGERS в index.html
var MANAGERS = {
  m1: 'Xusnuddinov Abdulloh Xusamiddin o\'g\'li',
  m2: 'Xalilova Nafisa Abduraxmon qizi',
  m3: 'Abduraxmonov Elyor Ilxom o\'g\'li',
  m4: 'Qo\'ziyev Azizbek Komil o\'g\'li',
  m5: 'Sharifjonova Umida Yaxshiliq qizi',
  m6: 'Xolmurodov Sherzod Xolmo\'min o\'g\'li'
};
var QUESTIONS = 4;
var HEADER = ['submission', 'date', 'manager_id', 'manager', 'q1_leadership', 'q2_communication', 'q3_fairness', 'q4_standards', 'comment'];

function doGet() {
  return json_({ ok: true, service: 'manager-survey' });
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.action === 'stats') return json_(stats_(body.password));
    return json_(submit_(body));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function sheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADER);
    sh.setFrozenRows(1);
  }
  return sh;
}

function clean_(s) {
  s = String(s == null ? '' : s).trim().slice(0, MAX_COMMENT);
  // защита от формул в таблице
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function submit_(body) {
  var answers = body.answers;
  if (!Array.isArray(answers) || answers.length === 0 || answers.length > 20) throw new Error('bad payload');

  var id = Utilities.getUuid();
  var date = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
  var rows = [];
  var seen = {};

  answers.forEach(function (a) {
    if (!MANAGERS[a.id] || seen[a.id]) throw new Error('bad manager');
    seen[a.id] = true;
    if (!Array.isArray(a.q) || a.q.length !== QUESTIONS) throw new Error('bad ratings');
    var q = a.q.map(function (v) {
      v = Number(v);
      if (!(v >= 1 && v <= 5) || v % 1 !== 0) throw new Error('bad rating value');
      return v;
    });
    rows.push([id, date, a.id, MANAGERS[a.id]].concat(q, [clean_(a.comment)]));
  });

  var general = clean_(body.general);
  if (general) rows.push([id, date, 'general', 'Общий комментарий', '', '', '', '', general]);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_();
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADER.length).setValues(rows);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function stats_(password) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real) throw new Error('ADMIN_PASSWORD не задан в свойствах скрипта');
  if (String(password) !== real) throw new Error('unauthorized');

  var sh = sheet_();
  var last = sh.getLastRow();
  var data = last > 1 ? sh.getRange(2, 1, last - 1, HEADER.length).getValues() : [];

  var submissions = {};
  var per = {};
  Object.keys(MANAGERS).forEach(function (id) {
    per[id] = { id: id, name: MANAGERS[id], n: 0, sums: [0, 0, 0, 0], comments: [] };
  });
  var general = [];

  data.forEach(function (r) {
    submissions[r[0]] = true;
    var id = r[2];
    if (id === 'general') {
      if (r[8]) general.push(String(r[8]));
      return;
    }
    var m = per[id];
    if (!m) return;
    m.n++;
    for (var i = 0; i < QUESTIONS; i++) m.sums[i] += Number(r[4 + i]);
    if (r[8]) m.comments.push(String(r[8]));
  });

  var managers = Object.keys(per).map(function (id) {
    var m = per[id];
    var avgs = m.sums.map(function (s) { return m.n ? s / m.n : null; });
    var overall = m.n ? m.sums.reduce(function (a, b) { return a + b; }, 0) / (m.n * QUESTIONS) : null;
    return { id: m.id, name: m.name, n: m.n, avgs: avgs, overall: overall, comments: shuffle_(m.comments) };
  });

  return { ok: true, total: Object.keys(submissions).length, managers: managers, general: shuffle_(general) };
}

// Комментарии перемешиваются, чтобы порядок не выдавал авторов
function shuffle_(arr) {
  for (var i = arr.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var t = arr[i]; arr[i] = arr[j]; arr[j] = t;
  }
  return arr;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
