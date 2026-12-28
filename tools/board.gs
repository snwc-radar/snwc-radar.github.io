// 의견 게시판 저장소. 구글 시트의 확장 프로그램 > Apps Script에 붙여 넣고 웹 앱으로 배포한다.
// 시트에서: "숨김" 칸에 체크하면 글이 사라지고, "답변" 칸에 적으면 글 아래에 답변이 보인다.
var SHEET = '의견';
var HEAD = ['시각', '이름', '내용', '숨김', '답변'];
var MAX_TEXT = 500, MAX_NAME = 20, SHOW = 50, PER_MINUTE = 5, PER_DAY = 100;

function sheet_() {
  var book = SpreadsheetApp.getActiveSpreadsheet();
  var s = book.getSheetByName(SHEET);
  if (!s) {
    s = book.insertSheet(SHEET);
    s.appendRow(HEAD);
    s.setFrozenRows(1);
  }
  return s;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function posts_() {
  var s = sheet_(), last = s.getLastRow();
  if (last < 2) return [];
  return s.getRange(2, 1, last - 1, HEAD.length).getValues().filter(function (r) {
    return r[2] !== '' && r[3] !== true && String(r[3]).trim() === (r[3] === false ? 'false' : '');
  }).slice(-SHOW).reverse().map(function (r) {
    return { at: new Date(r[0]).toISOString(), name: String(r[1]), text: String(r[2]), reply: String(r[4]) };
  });
}

function doGet() {
  return out_({ ok: true, posts: posts_() });
}

// 수식으로 읽히지 않게 앞에 작은따옴표를 붙인다 (시트에는 보이지 않는다)
function plain_(v) { return "'" + v; }

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad' }); }
  if (d.site) return out_({ ok: true, posts: posts_() }); // 사람에게 안 보이는 칸을 채운 자동 글은 버린다
  var name = String(d.name || '').replace(/\s+/g, ' ').trim().slice(0, MAX_NAME);
  var text = String(d.text || '').trim();
  if (text.length < 2) return out_({ ok: false, error: 'short' });
  if (text.length > MAX_TEXT) return out_({ ok: false, error: 'long' });
  // 주민등록번호, 휴대폰 번호
  if (/\d{6}\s*-\s*[1-8]\d{6}|01[016789][\s.\-]?\d{3,4}[\s.\-]?\d{4}/.test(name + ' ' + text)) return out_({ ok: false, error: 'private' });

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return out_({ ok: false, error: 'busy' });
  try {
    var cache = CacheService.getScriptCache(), now = new Date();
    var minute = 'm' + Math.floor(now.getTime() / 60000), day = 'd' + Math.floor(now.getTime() / 86400000);
    var inMinute = Number(cache.get(minute) || 0), inDay = Number(cache.get(day) || 0);
    if (inMinute >= PER_MINUTE || inDay >= PER_DAY) return out_({ ok: false, error: 'busy' });
    cache.put(minute, String(inMinute + 1), 120);
    cache.put(day, String(inDay + 1), 21600);
    sheet_().appendRow([now, plain_(name || '익명'), plain_(text), false, '']);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: true, posts: posts_() });
}
