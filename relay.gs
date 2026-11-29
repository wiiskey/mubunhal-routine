/**
 * 무분할 루틴 → 구글 시트 중계 (Google Apps Script 웹 앱)
 *
 * 설치: 이 코드를 붙여 넣고 → 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자) → 권한 허용
 *       → 배포된 URL을 브라우저로 열고 "시트 만들기"를 누르면
 *         내 구글 드라이브에 「무분할 루틴 운동 기록」 시트를 만들고 연결 코드를 보여 준다.
 *       → 연결 코드를 앱의 프로그램 탭 → 구글 시트 연결에 붙여 넣으면 끝.
 *
 * 연결 코드를 잃어버리면: 편집기에서 showCode 실행 → 실행 로그에 다시 나온다.
 * 처음부터 다시 하려면: 편집기에서 resetAll 실행 (시트는 지우지 않는다).
 */
var DAY_HEAD = ['날짜', '요일', '종목 수', '세트', '볼륨(kg)', '운동 시간(분)', '스트레칭', '유산소', '기록', '메모', '원본(앱 복원용)'];
var SET_HEAD = ['날짜', '부위', '종목', '세트', '무게(kg)', '횟수', '볼륨(kg)', '운동(초)', '쉬는 시간(초)'];
var SET_W = [96, 80, 180, 44, 72, 52, 80, 70, 90];

function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k) { return props_().getProperty(k); }

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function book_() { return SpreadsheetApp.openById(prop_('SHEET_ID')); }

function connectCode_() {
  var url = ScriptApp.getService().getUrl();
  return Utilities.base64EncodeWebSafe(JSON.stringify({ u: url, k: prop_('APP_KEY') }), Utilities.Charset.UTF_8);
}

/* ---------------- 설정 화면 ---------------- */

var PAGE_CSS = 'body{margin:0;font-family:-apple-system,BlinkMacSystemFont,"Apple SD Gothic Neo","Malgun Gothic",sans-serif;color:#222;background:#fff}' +
  '.w{max-width:520px;margin:0 auto;padding:32px 20px 48px}h1{font-size:22px;margin:0 0 6px;letter-spacing:-.02em}' +
  'p{color:#4e4e4e;font-size:14px;line-height:22px;margin:0 0 16px}label{display:block;font-size:13px;color:#4e4e4e;margin:18px 0 6px}' +
  'textarea{width:100%;box-sizing:border-box;border:1px solid #ebebeb;border-radius:6px;padding:12px;color:#222;background:#fff;height:96px;font-family:ui-monospace,Menlo,monospace;font-size:13px}' +
  'button{margin-top:20px;width:100%;height:52px;border:0;border-radius:10px;background:#222;color:#fff;font-size:16px;font-weight:700}' +
  'button:disabled{background:#ebebeb;color:#999}.err{color:#222;background:#f4f4f4;border-radius:10px;padding:12px;font-size:14px;margin-top:16px}a{color:#222}';

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action) return api_(p);
  var html;
  if (!prop_('APP_KEY')) {
    html = '<div class="w"><h1>무분할 루틴 구글 시트 연결</h1>' +
      '<p>버튼을 누르면 내 구글 드라이브에 「무분할 루틴 운동 기록」 시트를 만들고, 앱에 붙여 넣을 연결 코드를 드려요.</p>' +
      '<button id="go" onclick="go()">시트 만들고 연결 코드 받기</button><div id="msg"></div></div>' +
      '<script>function go(){var b=document.getElementById("go"),m=document.getElementById("msg");b.disabled=true;b.textContent="만드는 중…";m.innerHTML="";' +
      'google.script.run.withSuccessHandler(function(r){document.querySelector(".w").innerHTML=r}).withFailureHandler(function(e){b.disabled=false;b.textContent="다시 시도";' +
      'var d=document.createElement("div");d.className="err";d.textContent=e.message||String(e);m.appendChild(d)}).configure()}</script>';
  } else {
    html = '<div class="w"><h1>연결이 끝난 중계예요</h1><p>앱에서 기록하면 구글 시트 「무분할 루틴 운동 기록」에 쌓여요. 연결 코드를 다시 보려면 Apps Script 편집기에서 showCode를 실행하세요.</p></div>';
  }
  return HtmlService.createHtmlOutput('<style>' + PAGE_CSS + '</style>' + html)
    .setTitle('무분할 루틴 구글 시트 연결')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function setupSheet_(sh, head, widths) {
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#222222').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

/** 설정 화면에서 호출된다. 처음 한 번만 동작한다. */
function configure() {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (prop_('APP_KEY')) throw new Error('이미 연결이 끝났어요. 다시 하려면 편집기에서 resetAll을 실행하세요.');
    var ss = SpreadsheetApp.create('무분할 루틴 운동 기록');
    var day = ss.getSheets()[0].setName('운동 기록');
    setupSheet_(day, DAY_HEAD, [96, 44, 64, 52, 84, 100, 70, 60, 360, 220, 120]);
    day.hideColumns(DAY_HEAD.length);
    day.getRange('A:A').setNumberFormat('@');
    day.getRange('E:E').setNumberFormat('#,##0.#');
    var sets = ss.insertSheet('세트별');
    setupSheet_(sets, SET_HEAD, SET_W);
    sets.getRange('A:A').setNumberFormat('@');
    props_().setProperties({
      SHEET_ID: ss.getId(),
      APP_KEY: Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8)
    });
    var code = connectCode_();
    return '<h1>연결 준비 끝</h1><p>내 드라이브에 「무분할 루틴 운동 기록」 시트를 만들었어요. <a href="' + ss.getUrl() + '" target="_blank">시트 열기</a></p>' +
      '<label for="c">연결 코드 (앱 → 프로그램 탭 → 구글 시트 연결에 붙여 넣기)</label>' +
      '<textarea id="c" readonly onclick="this.select()">' + code + '</textarea>' +
      '<button onclick="var c=document.getElementById(\'c\'),t=event.target;c.select();try{navigator.clipboard.writeText(c.value).then(function(){t.textContent=\'복사했어요\'},function(){document.execCommand(\'copy\');t.textContent=\'복사했어요\'})}catch(x){document.execCommand(\'copy\')}">연결 코드 복사</button>' +
      '<p style="margin-top:16px">이 코드는 비밀번호처럼 다뤄 주세요. 다시 보려면 Apps Script 편집기에서 showCode를 실행하면 돼요.</p>';
  } finally {
    lock.releaseLock();
  }
}

/** 편집기에서 실행: 연결 코드와 시트 주소를 실행 로그에 보여 준다. */
function showCode() {
  if (!prop_('APP_KEY')) { Logger.log('아직 설정 전이에요. 배포한 웹 앱 URL을 열어 설정하세요.'); return; }
  Logger.log('시트: ' + book_().getUrl());
  Logger.log('연결 코드: ' + connectCode_());
}

/** 편집기에서 실행: 설정을 지운다 (시트는 그대로). */
function resetAll() { props_().deleteAllProperties(); Logger.log('설정을 지웠어요. 웹 앱 URL을 다시 열어 설정하세요.'); }

/* ---------------- 앱 ↔ 시트 ---------------- */

function keyOk_(k) { return !!prop_('APP_KEY') && k === prop_('APP_KEY'); }

function rowsOf_(sh, date) {
  var n = sh.getLastRow();
  if (n < 2) return [];
  var col = sh.getRange(2, 1, n - 1, 1).getValues(), out = [];
  for (var i = 0; i < col.length; i++) if (String(col[i][0]) === date) out.push(i + 2);
  return out;
}

/** 앱이 하루 기록을 보낸다. 같은 날짜가 있으면 그 줄을 고친다. */
function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents);
    if (!keyOk_(b.key)) return out_({ ok: false, error: '연결 코드가 맞지 않아요' });
    if (!/^\d{4}-\d\d-\d\d$/.test(b.date)) return out_({ ok: false, error: '날짜 형식 오류' });
    var num = function (v) { return typeof v === 'number' && isFinite(v) ? v : ''; };
    var str = function (v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; };
    var dow = '일월화수목금토'.charAt(new Date(b.date + 'T12:00:00').getDay());
    var row = [b.date, dow, num(b.ex), num(b.sets), num(b.vol), num(b.min), b.stretch ? 'O' : '', b.cardio ? 'O' : '',
      str(b.lines), str(b.memo), JSON.stringify({ date: b.date, day: b.day })];
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var ss = book_(), day = ss.getSheetByName('운동 기록'), sets = ss.getSheetByName('세트별');
      var hit = rowsOf_(day, b.date);
      if (hit.length) day.getRange(hit[0], 1, 1, row.length).setValues([row]);
      else {
        day.appendRow(row);
        day.getRange(2, 1, day.getLastRow() - 1, row.length).sort({ column: 1, ascending: false });
      }
      if (sets.getLastColumn() < SET_HEAD.length) setupSheet_(sets, SET_HEAD, SET_W);
      rowsOf_(sets, b.date).reverse().forEach(function (r) { sets.deleteRow(r); });
      var sr = (b.rows || []).map(function (r) {
        var w = num(r[3]), n = num(r[4]);
        return [b.date, str(r[0]), str(r[1]), num(r[2]), w, n, (w !== '' && n !== '') ? w * n : '', num(r[5]), num(r[6])];
      });
      if (sr.length) {
        sets.getRange(sets.getLastRow() + 1, 1, sr.length, SET_HEAD.length).setValues(sr);
        sets.getRange(2, 1, sets.getLastRow() - 1, SET_HEAD.length).sort([{ column: 1, ascending: false }]);
      }
    } finally { lock.releaseLock(); }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

/** ?action=ping 연결 확인 · ?action=list 전체 기록(새 폰에서 불러오기) */
function api_(p) {
  try {
    if (!keyOk_(p.key)) return out_({ ok: false, error: '연결 코드가 맞지 않아요' });
    var day = book_().getSheetByName('운동 기록');
    if (p.action === 'ping') return out_({ ok: true });
    if (p.action === 'list') {
      var n = day.getLastRow(), days = [];
      if (n >= 2) day.getRange(2, DAY_HEAD.length, n - 1, 1).getValues().forEach(function (r) {
        try { var o = JSON.parse(r[0]); if (o && o.date && o.day) days.push(o); } catch (x) {}
      });
      return out_({ ok: true, days: days });
    }
    return out_({ ok: false, error: '알 수 없는 요청' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}
