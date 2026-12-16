/**
 * @OnlyCurrentDoc
 *
 * 가계부 알림 대기함 (구글 시트에 붙은 Apps Script)
 *
 * 만드는 법: 선생님이 만든 구글 시트 → 확장 프로그램 → Apps Script → 이 코드 붙여 넣기
 * '@OnlyCurrentDoc' 때문에 이 스크립트는 **이 시트 하나만** 열 수 있어요(다른 드라이브 파일은 못 봄).
 *
 * 하는 일
 *  - 휴대폰(MacroDroid)이 보낸 카드·은행·쇼핑 앱 알림을 받아 이 시트의 '대기함' 탭에 적음
 *  - 가계부 앱이 대기함을 가져가고(목록), 처리한 것은 '처리됨'으로 바꿈
 *  - 처리된 줄은 원문(알림 글)을 바로 지움, 30일 지난 줄은 매일 지움
 *
 * 보안
 *  - 열쇠 두 개: PHONE_KEY(휴대폰용, '넣기'만 가능) · APP_KEY(가계부 앱용, '목록·처리됨'만 가능)
 *  - 열쇠는 이 코드에 적지 않고 '스크립트 속성'에만 저장. 실행 기록(로그)에도 쓰지 않음
 *  - 열쇠가 틀리면 아무것도 하지 않음 (열쇠는 64자라 맞혀서 알아낼 수 없음)
 *  - 허락한 앱(ALLOWED)에서 온 알림만 받음. 받는 글 길이 · 하루 개수 제한
 *  - 시트 칸은 모두 '일반 텍스트', 수식처럼 시작하는 글은 앞에 ' 를 붙여 수식이 되지 않게 함
 *
 * 이 파일에는 비밀이 없습니다. 공개 저장소에 있어도 괜찮아요.
 */

var MAX_BODY = 4000;          // 받는 글 전체 최대 글자 수
var MAX_TITLE = 200;
var MAX_TEXT = 1000;
var MAX_PER_DAY = 300;        // 하루 최대 받는 알림 수
var KEEP_DAYS = 30;           // 이 날 수가 지나면 줄을 지움
var SHEET_NAME = '대기함';
var HEAD = ['id', '받은 때', '앱', '제목', '내용', '종류', '금액', '가게', '카드·통장', '상품', '상태', '처리한 때'];

// ★ 허락한 앱(패키지 이름). 여기 있는 앱에서 온 알림만 받아요.
//   선생님 폰에 실제로 있는 앱 이름으로 맞춰야 해요. 더 넣을 앱은 '스크립트 속성'의 ALLOWED_APPS 에
//   쉼표로 이어 적으면 돼요(코드를 고치지 않아도 됨). 거절된 앱 이름은 '스크립트 속성'의 REJECTED_APPS 에 남아요.
var ALLOWED = [
  // 카드사
  'com.shcard.smartpay', 'com.kbcard.cxh.appcard', 'com.hyundaicard.appcard', 'kr.co.samsungcard.mpocket',
  'com.lcacapp', 'com.wooricard.smartapp', 'com.hanaskcard.paycla', 'nh.smart.nhallonepay', 'com.bccard.bcpaybooc',
  // 은행
  'com.kbstar.kbbank', 'com.shinhan.sbanking', 'com.wooribank.smart.npib', 'com.kebhana.hanapush', 'nh.smart.banking',
  'com.ibk.android.ionebank', 'com.kakaobank.channel', 'viva.republica.toss', 'com.kbankwith.smartbank',
  'com.smg.spbs', 'com.epost.psf.sdsi',
  // 쇼핑 · 간편결제 (네이버 앱 com.nhn.android.search 는 일반 알림이 많아 기본에서 뺌. 필요하면 ALLOWED_APPS 에 더하기)
  'com.coupang.mobile', 'com.naverfin.payapp', 'com.kakaopay.app', 'com.nhnent.payapp'
];

// 메신저 · 문자 · 메일 · SNS 앱은 ALLOWED_APPS 에 적혀 있어도 늘 거절
var ALWAYS_DENY = ['com.kakao.talk', 'com.samsung.android.messaging', 'com.google.android.apps.messaging', 'com.android.mms',
  'com.android.messaging', 'jp.naver.line.android', 'org.telegram.messenger', 'org.thunderdog.challegram', 'com.facebook.orca',
  'com.whatsapp', 'com.instagram.android', 'com.discord', 'com.google.android.gm', 'com.samsung.android.email.provider',
  'com.microsoft.office.outlook', 'com.nhn.android.mail', 'com.daum.android.mail', 'com.kakao.story', 'com.twitter.android',
  'com.facebook.katana', 'com.tencent.mm', 'com.snapchat.android'];

// ---------- 처음 한 번: 대기함 탭 + 열쇠 만들기 ----------
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(HEAD);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, sh.getMaxRows(), HEAD.length).setNumberFormat('@');   // 모든 칸 일반 텍스트
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('PHONE_KEY')) p.setProperty('PHONE_KEY', newKey_());
  if (!p.getProperty('APP_KEY')) p.setProperty('APP_KEY', newKey_());
  installCleanup();
  // 열쇠는 로그에 쓰지 않음. 보는 곳: 왼쪽 톱니바퀴(프로젝트 설정) → 맨 아래 '스크립트 속성'
  Logger.log('준비됐어요. 열쇠는 프로젝트 설정 → 스크립트 속성에서 보세요.');
}

// 열쇠 바꾸기 (휴대폰을 잃어버렸거나 열쇠가 새어 나갔을 때). 새 열쇠는 스크립트 속성에서 보세요
function changePhoneKey() { PropertiesService.getScriptProperties().setProperty('PHONE_KEY', newKey_()); Logger.log('휴대폰 열쇠를 바꿨어요.'); }
function changeAppKey() { PropertiesService.getScriptProperties().setProperty('APP_KEY', newKey_()); Logger.log('앱 열쇠를 바꿨어요.'); }
// 모두 멈추기 (열쇠를 지워서 아무것도 받지 않게 함. 다시 쓰려면 setup 실행)
function stopAll() {
  var p = PropertiesService.getScriptProperties();
  p.deleteProperty('PHONE_KEY'); p.deleteProperty('APP_KEY');
  Logger.log('열쇠를 지웠어요. 이제 아무것도 받지 않아요.');
}

function newKey_() {
  // 무작위 UUID 두 개(각 122비트) → 64자
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

// 매일 새벽 한 번 정리
function installCleanup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'cleanup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('cleanup').timeBased().everyDays(1).atHour(4).create();
}

// 30일 지난 줄 지우기 + 처리된 줄의 원문 지우기 (받기 · 처리됨과 겹치지 않게 잠금)
function cleanup() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;   // 다른 일이 오래 걸리면 내일 다시
  try {
    var sh = sheet_();
    var v = sh.getDataRange().getValues();
    var cut = Date.now() - KEEP_DAYS * 864e5;
    for (var i = v.length - 1; i >= 1; i--) {
      var at = +new Date(v[i][1]);
      if (!at || at < cut) sh.deleteRow(i + 1);
      else if (v[i][10] === 'done' && (v[i][3] || v[i][4])) sh.getRange(i + 1, 4, 1, 2).setValues([['', '']]);
    }
    // 지난 날짜의 하루 개수 기록 지우기
    var p = PropertiesService.getScriptProperties(), today = 'CNT_' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
    p.getKeys().forEach(function (k) { if (k.indexOf('CNT_') === 0 && k !== today) p.deleteProperty(k); });
  } finally { lock.releaseLock(); }
}

// ---------- 받기 ----------
function doGet() { return out_({ ok: false }); }   // 주소만 열면 아무것도 보여 주지 않음

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > MAX_BODY) return out_({ ok: false, error: 'big' });
    var req = readBody_(raw);
    var p = PropertiesService.getScriptProperties();
    var phone = p.getProperty('PHONE_KEY'), app = p.getProperty('APP_KEY');
    if (!req.key || req.key.length < 32) return out_({ ok: false, error: 'key' });
    if (phone && same_(req.key, phone)) {
      if (req.action && req.action !== 'add') return out_({ ok: false, error: 'key' });
      return out_(add_(req));
    }
    if (app && same_(req.key, app)) {
      if (req.action === 'ping') return out_({ ok: true, pending: pending_().length });
      if (req.action === 'list') return out_({ ok: true, items: pending_() });
      if (req.action === 'done') return out_(markDone_(req.ids));
      return out_({ ok: false, error: 'action' });
    }
    return out_({ ok: false, error: 'key' });
  } catch (err) {
    return out_({ ok: false, error: 'server' });   // 자세한 오류는 밖으로 알려 주지 않음
  }
}

// 본문: JSON {"key","app","title","text"} 또는 줄 나눔 글 (1줄 열쇠, 2줄 앱 패키지 이름, 3줄 제목, 나머지 내용)
function readBody_(raw) {
  var t = String(raw).trim();
  if (t.charAt(0) === '{') {
    try { var j = JSON.parse(t); if (j && typeof j === 'object') return j; } catch (e) { }
  }
  var lines = t.split(/\r?\n/);
  return { key: (lines[0] || '').trim(), app: (lines[1] || '').trim(), title: (lines[2] || '').trim(), text: lines.slice(3).join('\n').trim(), action: 'add' };
}

function allowedApps_() {
  var extra = String(PropertiesService.getScriptProperties().getProperty('ALLOWED_APPS') || '').split(',');
  return ALLOWED.concat(extra).map(function (s) { return String(s).trim().toLowerCase(); }).filter(String);
}

// 거절된 앱 이름만(알림 내용은 빼고) 최근 20개 남김 → 선생님이 보고 허락할지 정함
function noteRejected_(app) {
  var p = PropertiesService.getScriptProperties();
  var a = String(p.getProperty('REJECTED_APPS') || '').split(',').filter(String);
  app = String(app).replace(/[^A-Za-z0-9._]/g, '').slice(0, 80) || '(이름 없음)';
  if (a.indexOf(app) < 0) { a.push(app); p.setProperty('REJECTED_APPS', a.slice(-20).join(',')); }
}

function add_(req) {
  var app = String(req.app || '').slice(0, 120).trim();
  var title = String(req.title || '').slice(0, MAX_TITLE);
  var text = String(req.text || '').slice(0, MAX_TEXT);
  if (!title && !text) return { ok: false, error: 'empty' };
  // 허락한 앱만 (패키지 이름이 정확히 같아야 함)
  var low = app.toLowerCase();
  if (ALWAYS_DENY.indexOf(low) >= 0 || allowedApps_().indexOf(low) < 0) { noteRejected_(app); return { ok: false, error: 'app' }; }
  // 같은 알림이 2분 안에 또 오면 한 번만
  var c = CacheService.getScriptCache();
  var fp = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, app + '|' + title + '|' + text));
  if (c.get('fp' + fp)) return { ok: true, dup: true };
  c.put('fp' + fp, '1', 120);
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    // 하루 개수 제한
    var day = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
    var p = PropertiesService.getScriptProperties();
    var n = +(p.getProperty('CNT_' + day) || 0);
    if (n >= MAX_PER_DAY) return { ok: false, error: 'limit' };
    p.setProperty('CNT_' + day, String(n + 1));
    var r = parseNoti(app, title, text);
    var id = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    var sh = sheet_(), row = sh.getLastRow() + 1;
    var rng = sh.getRange(row, 1, 1, HEAD.length);
    rng.setNumberFormat('@');
    rng.setValues([[id, new Date().toISOString(), safeCell_(app), safeCell_(title), safeCell_(text), safeCell_(r.kind), String(r.amount || ''),
      safeCell_(r.merchant), safeCell_(r.label), safeCell_(r.product), 'new', '']]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

function pending_() {
  var v = sheet_().getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length && out.length < 300; i++) {
    var r = v[i];
    if (r[10] !== 'new') continue;
    out.push({ id: String(r[0]), at: +new Date(r[1]), app: unCell_(r[2]), title: unCell_(r[3]), text: unCell_(r[4]),
      p: { kind: unCell_(r[5]), amount: +r[6] || 0, merchant: unCell_(r[7]), label: unCell_(r[8]), product: unCell_(r[9]) } });
  }
  return out;
}

function markDone_(ids) {
  if (!Array.isArray(ids) || !ids.length) return { ok: true, n: 0 };
  var want = {}; ids.slice(0, 500).forEach(function (x) { want[String(x)] = 1; });
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  var n = 0;
  try {
    var sh = sheet_(), v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (want[String(v[i][0])] && v[i][10] !== 'done') {
        // 처리된 줄은 원문(제목·내용)을 바로 지우고 해석한 값만 남김
        sh.getRange(i + 1, 4, 1, 2).setValues([['', '']]);
        sh.getRange(i + 1, 11, 1, 2).setValues([['done', new Date().toISOString()]]);
        n++;
      }
    }
  } finally { lock.releaseLock(); }
  return { ok: true, n: n };
}

// ---------- 도우미 ----------
function sheet_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('setup 먼저');
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
// 시트 수식으로 읽히지 않게: = + - @ 와 탭 · 줄바꿈 · 전각 기호(＝＋－＠)로 시작하면 앞에 ' 붙임
function safeCell_(s) { s = String(s == null ? '' : s); return /^[=+\-@\t\r\n＝＋－＠]/.test(s) ? "'" + s : s; }
function unCell_(s) { s = String(s == null ? '' : s); return /^'[=+\-@\t\r\n＝＋－＠]/.test(s) ? s.slice(1) : s; }
// 길이가 같을 때 끝까지 비교 (시간 차로 열쇠를 알아내지 못하게)
function same_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var d = 0; for (var i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
