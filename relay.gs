/**
 * 무분할 루틴 → 노션 중계 (Google Apps Script 웹 앱)
 *
 * 설치: 이 코드를 붙여 넣고 → 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자)
 *       → 배포된 URL을 브라우저로 열면 설정 화면이 나온다.
 *       설정 화면에서 노션 토큰과 페이지 링크를 넣으면 「운동 기록」 DB를 만들고 연결 코드를 보여 준다.
 *       연결 코드를 앱의 프로그램 탭 → 노션 연결에 붙여 넣으면 끝.
 *
 * 연결 코드를 잃어버리면: 편집기에서 showCode 실행 → 실행 로그에 다시 나온다.
 * 처음부터 다시 하려면: 편집기에서 resetAll 실행 (노션 DB는 지우지 않는다).
 */
var NOTION_VERSION = '2022-06-28';

function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k) { return props_().getProperty(k); }

function notion_(method, path, body, token) {
  var opt = {
    method: method,
    headers: { Authorization: 'Bearer ' + (token || prop_('NOTION_TOKEN')), 'Notion-Version': NOTION_VERSION },
    contentType: 'application/json',
    muteHttpExceptions: true
  };
  if (body) opt.payload = JSON.stringify(body);
  var res = UrlFetchApp.fetch('https://api.notion.com/v1' + path, opt);
  var json = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() >= 300) {
    var e = new Error(json.message || ('Notion ' + res.getResponseCode()));
    e.status = res.getResponseCode();
    throw e;
  }
  return json;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function connectCode_() {
  var url = ScriptApp.getService().getUrl();
  return Utilities.base64EncodeWebSafe(JSON.stringify({ u: url, k: prop_('APP_KEY') }), Utilities.Charset.UTF_8);
}

/* ---------------- 설정 화면 ---------------- */

var PAGE_CSS = 'body{margin:0;font-family:-apple-system,BlinkMacSystemFont,"Apple SD Gothic Neo","Malgun Gothic",sans-serif;color:#222;background:#fff}' +
  '.w{max-width:520px;margin:0 auto;padding:32px 20px 48px}h1{font-size:22px;margin:0 0 6px;letter-spacing:-.02em}' +
  'p{color:#4e4e4e;font-size:14px;line-height:22px;margin:0 0 16px}label{display:block;font-size:13px;color:#4e4e4e;margin:18px 0 6px}' +
  'input,textarea{width:100%;box-sizing:border-box;border:1px solid #ebebeb;border-radius:6px;padding:12px;font-size:15px;color:#222;background:#fff}' +
  'input:focus,textarea:focus{outline:0;border-color:#222}textarea{height:96px;font-family:ui-monospace,Menlo,monospace;font-size:13px}' +
  'button{margin-top:20px;width:100%;height:52px;border:0;border-radius:10px;background:#222;color:#fff;font-size:16px;font-weight:700}' +
  'button:disabled{background:#ebebeb;color:#999}.err{color:#222;background:#f4f4f4;border-radius:10px;padding:12px;font-size:14px;margin-top:16px}' +
  'ol{padding-left:18px;color:#4e4e4e;font-size:14px;line-height:22px;margin:0 0 8px}a{color:#222}';

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action) return api_(p);
  var html;
  if (!prop_('APP_KEY')) {
    html = '<div class="w"><h1>무분할 루틴 노션 연결</h1>' +
      '<p>노션 토큰과 기록을 둘 페이지만 넣으면 「운동 기록」 데이터베이스를 만들고 앱에 붙여 넣을 연결 코드를 드려요.</p>' +
      '<ol><li>노션 → 설정 → 연결 → 통합 개발 → 새 통합 만들기 → 토큰 복사</li>' +
      '<li>기록을 둘 노션 페이지 → ··· → 연결 → 방금 만든 통합 추가</li>' +
      '<li>그 페이지의 링크 복사(공유 → 링크 복사)</li></ol>' +
      '<label for="t">노션 통합 토큰</label><input id="t" type="password" autocomplete="off" placeholder="ntn_로 시작">' +
      '<label for="pg">노션 페이지 링크</label><input id="pg" autocomplete="off" placeholder="https://www.notion.so/…">' +
      '<button id="go" onclick="go()">운동 기록 DB 만들고 연결 코드 받기</button><div id="msg"></div></div>' +
      '<script>function go(){var b=document.getElementById("go"),m=document.getElementById("msg");b.disabled=true;b.textContent="만드는 중…";m.innerHTML="";' +
      'google.script.run.withSuccessHandler(function(r){document.querySelector(".w").innerHTML=r}).withFailureHandler(function(e){b.disabled=false;b.textContent="다시 시도";' +
      'var d=document.createElement("div");d.className="err";d.textContent=e.message||String(e);m.appendChild(d)}).configure(document.getElementById("t").value,document.getElementById("pg").value)}</script>';
  } else {
    html = '<div class="w"><h1>연결이 끝난 중계예요</h1><p>앱에서 기록을 보내면 노션 「운동 기록」에 쌓여요. 연결 코드를 다시 보려면 Apps Script 편집기에서 showCode를 실행하세요.</p></div>';
  }
  return HtmlService.createHtmlOutput('<style>' + PAGE_CSS + '</style>' + html)
    .setTitle('무분할 루틴 노션 연결')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 설정 화면에서 호출된다. 처음 한 번만 동작한다. */
function configure(token, pageLink) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (prop_('APP_KEY')) throw new Error('이미 연결이 끝났어요. 다시 하려면 편집기에서 resetAll을 실행하세요.');
    token = String(token || '').trim();
    var m = String(pageLink || '').replace(/-/g, '').match(/[0-9a-f]{32}/i);
    if (!token) throw new Error('노션 토큰을 넣어 주세요.');
    if (!m) throw new Error('노션 페이지 링크에서 페이지 ID를 찾지 못했어요. 페이지의 공유 → 링크 복사로 받은 주소를 넣어 주세요.');
    var pageId = m[0];
    try { notion_('get', '/users/me', null, token); }
    catch (e) { throw new Error('토큰이 맞지 않아요. 통합 화면에서 토큰을 다시 복사해 주세요.'); }
    var db;
    try {
      db = notion_('post', '/databases', {
        parent: { type: 'page_id', page_id: pageId },
        title: [{ type: 'text', text: { content: '운동 기록' } }],
        properties: {
          '이름': { title: {} },
          '날짜': { date: {} },
          '종목 수': { number: {} },
          '세트': { number: {} },
          '볼륨(kg)': { number: { format: 'number_with_commas' } },
          '운동 시간(분)': { number: {} },
          '스트레칭': { checkbox: {} },
          '유산소': { checkbox: {} },
          '기록': { rich_text: {} },
          '메모': { rich_text: {} },
          '원본': { rich_text: {} }
        }
      }, token);
    } catch (e) {
      if (e.status === 404 || e.status === 403) throw new Error('그 페이지에 접근할 수 없어요. 페이지 ··· → 연결에서 방금 만든 통합을 추가했는지 확인해 주세요.');
      throw e;
    }
    props_().setProperties({
      NOTION_TOKEN: token,
      NOTION_DB: db.id,
      APP_KEY: Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8)
    });
    var code = connectCode_();
    return '<h1>연결 준비 끝</h1><p>노션에 「운동 기록」 데이터베이스를 만들었어요. <a href="' + db.url + '" target="_blank">노션에서 열기</a></p>' +
      '<label for="c">연결 코드 (앱 → 프로그램 탭 → 노션 연결에 붙여 넣기)</label>' +
      '<textarea id="c" readonly onclick="this.select()">' + code + '</textarea>' +
      '<button onclick="var c=document.getElementById(\'c\');c.select();try{navigator.clipboard.writeText(c.value).then(function(){event.target.textContent=\'복사했어요\'})}catch(x){document.execCommand(\'copy\')}">연결 코드 복사</button>' +
      '<p style="margin-top:16px">이 코드는 비밀번호처럼 다뤄 주세요. 이 화면을 닫은 뒤 다시 보려면 Apps Script 편집기에서 showCode를 실행하면 돼요.</p>';
  } finally {
    lock.releaseLock();
  }
}

/** 편집기에서 실행: 연결 코드를 실행 로그에 다시 보여 준다. */
function showCode() {
  if (!prop_('APP_KEY')) { Logger.log('아직 설정 전이에요. 배포한 웹 앱 URL을 열어 설정하세요.'); return; }
  Logger.log('연결 코드: ' + connectCode_());
}

/** 편집기에서 실행: 설정을 지운다 (노션 DB는 그대로). */
function resetAll() { props_().deleteAllProperties(); Logger.log('설정을 지웠어요. 웹 앱 URL을 다시 열어 설정하세요.'); }

/* ---------------- 앱 ↔ 노션 ---------------- */

function text_(s) {
  s = String(s == null ? '' : s);
  var a = [];
  for (var i = 0; i < s.length && a.length < 100; i += 1900) a.push({ type: 'text', text: { content: s.slice(i, i + 1900) } });
  return a;
}

function find_(date) {
  var r = notion_('post', '/databases/' + prop_('NOTION_DB') + '/query', {
    filter: { property: '이름', title: { equals: date } }, page_size: 1
  });
  return r.results.length ? r.results[0].id : null;
}

function keyOk_(k) { return !!prop_('APP_KEY') && k === prop_('APP_KEY'); }

/** 앱이 하루 기록을 보낸다. 같은 날짜가 있으면 그 줄을 고친다. */
function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents);
    if (!keyOk_(b.key)) return out_({ ok: false, error: '연결 코드가 맞지 않아요' });
    if (!/^\d{4}-\d\d-\d\d$/.test(b.date)) return out_({ ok: false, error: '날짜 형식 오류' });
    var num = function (v) { return typeof v === 'number' && isFinite(v) ? v : null; };
    var props = {
      '이름': { title: text_(b.date) },
      '날짜': { date: { start: b.date } },
      '종목 수': { number: num(b.ex) },
      '세트': { number: num(b.sets) },
      '볼륨(kg)': { number: num(b.vol) },
      '운동 시간(분)': { number: num(b.min) },
      '스트레칭': { checkbox: !!b.stretch },
      '유산소': { checkbox: !!b.cardio },
      '기록': { rich_text: text_(b.lines) },
      '메모': { rich_text: text_(b.memo) },
      '원본': { rich_text: text_(JSON.stringify({ date: b.date, day: b.day })) }
    };
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var id = find_(b.date);
      if (id) notion_('patch', '/pages/' + id, { properties: props });
      else notion_('post', '/pages', { parent: { database_id: prop_('NOTION_DB') }, properties: props });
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
    if (p.action === 'ping') {
      var db = notion_('get', '/databases/' + prop_('NOTION_DB'));
      return out_({ ok: true, db: db.url });
    }
    if (p.action === 'list') {
      var days = [], cursor = null;
      do {
        var q = { page_size: 100 };
        if (cursor) q.start_cursor = cursor;
        var r = notion_('post', '/databases/' + prop_('NOTION_DB') + '/query', q);
        r.results.forEach(function (pg) {
          var raw = (pg.properties['원본'].rich_text || []).map(function (t) { return t.plain_text; }).join('');
          try { var o = JSON.parse(raw); if (o && o.date && o.day) days.push(o); } catch (x) {}
        });
        cursor = r.has_more ? r.next_cursor : null;
      } while (cursor);
      return out_({ ok: true, days: days });
    }
    return out_({ ok: false, error: '알 수 없는 요청' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}
