/**
 * MÁY CHỦ KẾT QUẢ LỚP — dán toàn bộ file này vào Google Apps Script
 * (Google Sheet > Tiện ích mở rộng > Apps Script), rồi Triển khai > Ứng dụng web.
 *
 * Chỉ cần sửa MÃ GIÁO VIÊN bên dưới (dùng khi bấm "Bắt đầu buổi mới" trên trang).
 */
var TEACHER_KEY = 'tauyen2026';

var JOIN_SHEET = 'VaoTrang';   // mỗi lần học sinh mở trang
var ANS_SHEET  = 'TraLoi';     // mỗi câu trả lời Quiz
var NUM_Q = 10;
var SURVEY_SHEET = 'KhaoSat';  // 2 câu khảo sát mức độ tự tin đầu giờ

function doPost(e) {
  var out;
  try {
    var d = JSON.parse(e.postData.contents);
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var session = currentSession_();
      var now = new Date();
      var sid = String(d.sid || '').slice(0, 40);
      var name = String(d.name || '').slice(0, 40);
      if (d.type === 'join') {
        sheet_(JOIN_SHEET, ['Thời gian', 'Buổi', 'Mã máy', 'Tên']).appendRow([now, session, sid, name]);
      } else if (d.type === 'answer') {
        var q = Number(d.q), p = Number(d.picked);
        if (q >= 0 && q < NUM_Q && p >= 0 && p < 4) {
          sheet_(ANS_SHEET, ['Thời gian', 'Buổi', 'Mã máy', 'Tên', 'Câu', 'Chọn', 'Đúng?']).appendRow([now, session, sid, name, q + 1, 'ABCD'[p], d.correct ? 1 : 0]);
        }
      } else if (d.type === 'survey') {
        var sq = Number(d.q), sp = Number(d.picked);
        if ((sq === 0 || sq === 1) && sp >= 0 && sp < 4) {
          sheet_(SURVEY_SHEET, ['Thời gian', 'Buổi', 'Mã máy', 'Tên', 'Câu khảo sát', 'Chọn (1-4)']).appendRow([now, session, sid, name, sq + 1, sp + 1]);
        }
      } else if (d.type === 'reset') {
        if (String(d.key) !== TEACHER_KEY) return json_({ ok: false, error: 'Sai mã giáo viên' });
        PropertiesService.getScriptProperties().setProperty('session', String(now.getTime()));
        CacheService.getScriptCache().remove('stats');
      }
      out = { ok: true };
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    out = { ok: false, error: String(err) };
  }
  return json_(out);
}

function doGet(e) {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('stats');
  var data = hit ? JSON.parse(hit) : stats_();
  if (!hit) cache.put('stats', JSON.stringify(data), 3);
  var cb = e && e.parameter && e.parameter.callback;
  if (cb && /^[\w.]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + JSON.stringify(data) + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json_(data);
}

function stats_() {
  var session = currentSession_();
  var joined = {}, names = {};
  rows_(JOIN_SHEET).forEach(function (r) {
    if (String(r[1]) !== session) return;
    joined[r[2]] = 1;
    if (r[3]) names[r[2]] = r[3];
  });
  // chỉ tính LẦN CHỌN ĐẦU TIÊN của mỗi máy cho mỗi câu
  var first = {};
  rows_(ANS_SHEET).forEach(function (r) {
    if (String(r[1]) !== session) return;
    var key = r[2] + '|' + r[4];
    if (!first[key]) first[key] = { sid: r[2], name: r[3], q: Number(r[4]) - 1, pick: 'ABCD'.indexOf(r[5]), ok: Number(r[6]) === 1 };
  });
  var perQ = [];
  for (var i = 0; i < NUM_Q; i++) perQ.push({ n: 0, correct: 0, picks: [0, 0, 0, 0] });
  var people = {};
  Object.keys(first).forEach(function (k) {
    var a = first[k];
    var s = perQ[a.q]; s.n++; if (a.ok) s.correct++; if (a.pick >= 0) s.picks[a.pick]++;
    var p = people[a.sid] || (people[a.sid] = { name: a.name || names[a.sid] || '', done: 0, score: 0 });
    p.done++; if (a.ok) p.score++;
    joined[a.sid] = 1;
  });
  // khảo sát: lấy câu trả lời MỚI NHẤT của mỗi máy
  var last = {};
  rows_(SURVEY_SHEET).forEach(function (r) {
    if (String(r[1]) !== session) return;
    last[r[2] + '|' + r[4]] = { q: Number(r[4]) - 1, pick: Number(r[5]) - 1 };
    joined[r[2]] = 1;
  });
  var survey = [[0, 0, 0, 0], [0, 0, 0, 0]];
  Object.keys(last).forEach(function (k) { var a = last[k]; if (survey[a.q] && a.pick >= 0 && a.pick < 4) survey[a.q][a.pick]++; });
  var list = Object.keys(people).map(function (k) { return people[k]; });
  var top = list.filter(function (p) { return p.name; })
    .sort(function (a, b) { return b.score - a.score || b.done - a.done; }).slice(0, 5);
  return {
    ok: true,
    session: session,
    joined: Object.keys(joined).length,
    quizzing: list.length,
    finished: list.filter(function (p) { return p.done >= NUM_Q; }).length,
    perQ: perQ,
    top: top,
    survey: survey,
    updated: new Date().getTime()
  };
}

function currentSession_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('session');
  if (!s) { s = String(new Date().getTime()); props.setProperty('session', s); }
  return s;
}

function sheet_(name, header) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}

function rows_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
