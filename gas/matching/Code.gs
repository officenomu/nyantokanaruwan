/**
 * にゃんわん通信ポータル 里親マッチング（Google Apps Script）
 *
 * 里親になりたい方が条件を登録し、合う子が載ったらメールで知らせる。照らし合わせは match.gs、画面は page.html。
 *
 * スクリプトプロパティ
 *   SHEET_ID : 登録を入れるスプレッドシート（setup が作って入れる）。メールアドレスが入るので、共有しない
 *   ALLOW    : 試験中に使えるメールアドレス（カンマ区切り）。空なら、この仕組みの持ち主だけ。公開するときに * にする
 *   HOLD     : 譲渡済みかもしれず、確認を待っている子。{"団体名":["名前"]} の形。お知らせにも画面の数にも入れない
 *   PAGE_URL : メールに載せる画面のURL（試験中は自動で入る。公開するときはポータルの match.html のURLにする）
 *   LIMIT    : 受け付ける人数の上限。空なら80人（個人のGmailは1日100通までなので）
 *   LINE版（LINE_LIMIT が空のあいだは動かない）
 *   LINE_LIMIT : LINEで受け付ける人数。試験は 1。LINE_OPEN を 1 にすると、ポータルの画面に「LINEで受け取る」が出る
 *   LIFF_ID / LINE_LOGIN : 登録画面（LIFF）のIDと、そのLINEログインのチャネルID
 *   LINE_TOKEN : 公式アカウントのチャネルアクセストークン（秘密。人に見せない）
 *   LINE_MONTH : LINEで1か月に送る数の上限。空なら800通（週1回の配信の分を残すため）
 *
 * はじめに setup を1回実行する（シートを作り、今いる子を「見た子」に入れ、毎日17時台の確認を始める）。
 */
var PORTAL = 'https://officenomu.github.io/nyanwan-portal/';
var NAME = 'にゃんわん通信ポータル';
var DAYS = 92, MAX_CARDS = 3, WEEKLY_DAY = 6, KEEP = 10; // 登録の期間（日）、1通に載せる数、「週に1回」の曜日（6=土）、登録の変更などのために毎日残しておくメールの数
var COLS = ['キー', '状態', '届け方', '宛先', '条件', '申込日', '完了日', '期限', '最後に送った日', '送った子', '期限の案内']; // 状態: 確認待ち / 登録中 / お休み

function prop_(k, v) { var p = PropertiesService.getScriptProperties(); if (v !== undefined) p.setProperty(k, v); return p.getProperty(k) || ''; }
function book_() { return SpreadsheetApp.openById(prop_('SHEET_ID')); }

function setup() {
  if (!prop_('SHEET_ID')) {
    var n = SpreadsheetApp.create('にゃんわん 里親マッチング 登録（共有しない）');
    n.getSheets()[0].setName('登録').getRange(1, 1, 1, COLS.length).setValues([COLS]);
    n.getSheetByName('登録').getRange('A:K').setNumberFormat('@');
    n.insertSheet('見た子').getRange(1, 1, 1, 2).setValues([['掲載', 'はじめて見た日']]);
    n.getSheetByName('見た子').getRange('A:B').setNumberFormat('@');
    prop_('SHEET_ID', n.getId());
    seen_(kids_(), today_());
  }
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'daily') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('daily').timeBased().everyDays(1).atHour(17).inTimezone('Asia/Tokyo').create();
}

function doGet() {
  try { var u = ScriptApp.getService().getUrl(); if (/\/exec$/.test(u) && prop_('PAGE_URL').indexOf(PORTAL) !== 0) prop_('PAGE_URL', u); } catch (e) {}
  return HtmlService.createHtmlOutput(HtmlService.createHtmlOutputFromFile('page').getContent().replace('MATCH_SOURCE_HERE;', function () { return makeMatch_.toString() + '\nvar Match=makeMatch_(' + JSON.stringify(hold_()).replace(/</g, '\\u003c') + ');'; })).setTitle('合う子が載ったらお知らせ｜' + NAME).addMetaTag('viewport', 'width=device-width,initial-scale=1');
}
/** ポータルの画面（match.html）から使うときの入口 */
function doPost(e) {
  var b = {}; try { if (e.postData.contents.length < 5000) b = JSON.parse(e.postData.contents); } catch (x) {}
  return ContentService.createTextOutput(JSON.stringify(api(b))).setMimeType(ContentService.MimeType.JSON);
}

function today_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'); }
/** シートが日付に直してしまった値も、2027-01-02 の形の文字に戻す */
function day_(v) { return Object.prototype.toString.call(v) === '[object Date]' ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd') : String(v); }
/** 文字のまま書き足す（appendRow は日付や数字に直してしまうので使わない） */
function put_(s, v) { s.getRange(s.getLastRow() + 1, 1, v.length, v[0].length).setNumberFormat('@').setValues(v); }
function after_(d, n) { var p = d.split('-'); return Utilities.formatDate(new Date(Date.UTC(+p[0], p[1] - 1, +p[2] + n)), 'UTC', 'yyyy-MM-dd'); }
function jp_(d) { var p = String(d).split('-'); return +p[0] + '年' + +p[1] + '月' + +p[2] + '日'; }
function allowed_(m) {
  var a = prop_('ALLOW');
  if (a === '*') return true;
  return (a || Session.getEffectiveUser().getEmail()).toLowerCase().split(/\s*,\s*/).indexOf(m.toLowerCase()) >= 0;
}

/** 画面からの用事をひとつ受ける。返事は { ok, code, ... } */
function api(b) {
  b = b || {};
  if (b.a === 'info') return info_();
  var uid = '';
  if (b.a === 'line' || b.a === 'addline') { uid = uid_(b.t); if (!uid) return { ok: false, code: 'line' }; }
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return { ok: false, code: 'busy' }; }
  try {
    if (b.a === 'add') return add_(b);
    if (b.a === 'addline') return addLine_(b, uid);
    if (b.a === 'line') { var l = lineRow_(uid); return l ? keyed_(l) : { ok: true, none: true, full: mine_('LINE').length >= +prop_('LINE_LIMIT') }; }
    var r = find_(b.k);
    if (!r) return { ok: false, code: 'nokey' };
    if (b.a === 'get') return view_(r);
    if (b.a === 'confirm') return confirm_(r);
    if (r.st === '確認待ち') return { ok: false, code: 'nokey' };
    if (b.a === 'change') { r.c = Match.clean(b.c); save_(r); return view_(r); }
    if (b.a === 'extend') { r.end = after_(today_(), DAYS); r.warn = ''; save_(r); return view_(r); }
    if (b.a === 'pause') { r.st = b.on ? 'お休み' : '登録中'; save_(r); return view_(r); }
    if (b.a === 'end') { sheet_().deleteRow(r.row); return { ok: true, ended: true }; }
    return { ok: false, code: 'bad' };
  } catch (err) { console.error(String(err && err.stack || err)); return { ok: false, code: 'error' }; }
  finally { lock.releaseLock(); }
}

/** 画面を開いたときに渡す。受付中か、満員か、確認待ちの子の目印 */
function info_() {
  var h = hold_(), m = [];
  Object.keys(h).forEach(function (o) { h[o].forEach(function (n) { m.push(Match.mark(o, n)); }); });
  return { ok: true, trial: prop_('ALLOW') !== '*', full: mine_('メール').length >= limit_(), hold: m, liff: prop_('LINE_LIMIT') ? prop_('LIFF_ID') : '', line: prop_('LINE_OPEN') === '1' && mine_('LINE').length < +prop_('LINE_LIMIT') };
}
/** 届け方ごとの登録 */
function mine_(ch) { return rows_().filter(function (r) { return r.ch === ch; }); }
function limit_() { return +prop_('LIMIT') || 80; }

function sheet_() { return book_().getSheetByName('登録'); }
function rows_() {
  return sheet_().getDataRange().getValues().slice(1).map(function (v, i) {
    var c = {}, s = []; try { c = JSON.parse(v[4]); } catch (e) {} try { s = JSON.parse(v[9]); } catch (e) {}
    return { row: i + 2, k: String(v[0]), st: String(v[1]), ch: String(v[2]), to: String(v[3]), c: Match.clean(c), put: day_(v[5]), ok: day_(v[6]), end: day_(v[7]), last: day_(v[8]), sent: s, warn: day_(v[10]) };
  }).filter(function (r) { return r.k; });
}
function vals_(r) { return [r.k, r.st, r.ch, r.to, JSON.stringify(r.c), r.put, r.ok, r.end, r.last, JSON.stringify(r.sent.slice(-300)), r.warn]; }
function save_(r) { sheet_().getRange(r.row, 1, 1, COLS.length).setNumberFormat('@').setValues([vals_(r)]); }
function find_(k) { return /^[0-9a-f]{64}$/.test(String(k || '')) ? rows_().filter(function (r) { return r.k === k; })[0] : null; }
function view_(r) { return { ok: true, st: r.st, c: r.c, words: Match.words(r.c), end: jp_(r.end) }; }

function add_(b) {
  var m = String(b.m || '').trim();
  if (!/^[A-Za-z0-9._%+\-]{1,64}@[A-Za-z0-9.\-]{1,180}\.[A-Za-z]{2,24}$/.test(m)) return { ok: false, code: 'mail' };
  if (!b.ag) return { ok: false, code: 'agree' };
  if (b.w) return { ok: true }; // 人には見えない欄に書きこむのは、いたずらの自動送信
  if (!allowed_(m)) return { ok: false, code: 'testing' };
  var R = mine_('メール'), same = R.filter(function (r) { return r.to.toLowerCase() === m.toLowerCase(); }).length;
  if (!same && R.length >= limit_()) return { ok: false, code: 'limit' };
  // 同じ宛先に確認メールを何度も送らせない
  var cache = CacheService.getScriptCache(), ck = 'add_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, m.toLowerCase())), n = +(cache.get(ck) || 0);
  if (n >= 3) return { ok: false, code: 'many' };
  if (MailApp.getRemainingDailyQuota() <= KEEP) return { ok: false, code: 'full' };
  cache.put(ck, String(n + 1), 21600);
  var d = today_(), r = { k: (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''), st: '確認待ち', ch: 'メール', to: m, c: Match.clean(b.c), put: d, ok: '', end: after_(d, DAYS), last: '', sent: [], warn: '' };
  send_(r, '登録を完了してください', 'このメールアドレスで、里親募集のお知らせに申し込みがありました。下のボタンから登録を完了してください。',
    '<p>条件：' + esc_(Match.words(r.c)) + '</p><p>心当たりがなければ、何もしなくて大丈夫です。申し込みは翌日に消えます。</p>', '登録を完了する', link_(r), true);
  put_(sheet_(), [vals_(r)]);
  return { ok: true };
}

function confirm_(r) {
  if (r.st !== '確認待ち') return view_(r);
  // 同じ宛先の前の登録は、新しい条件に置きかえる
  mine_(r.ch).filter(function (x) { return x.to.toLowerCase() === r.to.toLowerCase() && x.k !== r.k; }).sort(function (a, b) { return b.row - a.row; }).forEach(function (x) { sheet_().deleteRow(x.row); });
  return start_(find_(r.k));
}
/** 登録を始める。今いる子から、最初のお知らせを送る */
function start_(r) {
  r.st = '登録中'; r.ok = today_();
  // 今いる子は最初のお知らせで扱う。このあと（今日のうちでも）載った子から「新しい子」になる
  var kids = kids_(), day = seen_(kids, r.ok);
  r.sent = kids.filter(function (k) { return day[k.key] >= r.ok; }).map(function (k) { return k.key; });
  save_(r);
  if (room_(r) < 1) return view_(r); // 今日の分を使い切っていても、登録は完了にする
  var R = Match.rank(kids, r.c), P = Match.pack(R).slice(0, MAX_CARDS);
  var hit = R.filter(function (x) { return x.hit; }).length;
  if (P.length) cards_(r, hit ? '希望にぴったりの子が' + hit + '匹います' : '希望に近い子が' + R.length + '匹います', '登録ありがとうございます。今の里親募集から、希望に合う順にお届けします。', P, R.length);
  else send_(r, '登録が完了しました', '今は、希望に合う子が載っていません。合う子が載ったら、お知らせします。', '', '里親募集を見る', PORTAL + '#adopt');
  return view_(r);
}

/** 毎日17時台に動く。期限切れを消し、新しく載った子を照らし合わせて送る */
function daily() {
  var lock = LockService.getScriptLock(); lock.waitLock(60000);
  try {
    var d = today_(), dow = new Date(d + 'T12:00:00+09:00').getUTCDay();
    rows_().filter(function (r) { return r.st === '確認待ち' ? r.put < d : r.end < d; }).sort(function (a, b) { return b.row - a.row; }).forEach(function (r) { sheet_().deleteRow(r.row); });
    var kids = kids_(), day = seen_(kids, d);
    // 送れる数を超えた日は、しばらく届いていない方から送り、残りは次の日に回す
    rows_().sort(function (a, b) { return a.last < b.last ? -1 : a.last > b.last ? 1 : a.row - b.row; }).forEach(function (r) {
      if (r.st === '確認待ち' || room_(r) <= (r.ch === 'LINE' ? 0 : KEEP)) return;
      try {
        if (!r.warn && r.end <= after_(d, 7)) {
          send_(r, 'お知らせは' + jp_(r.end) + 'で終わります', '登録の期限が近づきました。続けたい方は、下のボタンから3か月のばせます。何もしなければ、メールアドレスと条件は期限のあとに消えます。', '', '続ける・変更する', link_(r));
          r.warn = d; save_(r); return;
        }
        if (r.st !== '登録中' || (r.c.freq === 'w' && dow !== WEEKLY_DAY)) return;
        var R = Match.rank(kids.filter(function (k) { return day[k.key] >= r.ok && r.sent.indexOf(k.key) < 0; }), r.c), P = Match.pack(R).slice(0, MAX_CARDS);
        if (!P.length) return;
        cards_(r, P[0].hit ? '希望にぴったりの「' + P[0].k.n + '」が載りました' : '希望に近い「' + P[0].k.n + '」が載りました', '里親募集に新しい子が載りました。', P, R.length);
      } catch (e) { console.error(r.row + '行目: ' + e.message); }
    });
  } finally { lock.releaseLock(); }
}

/** 今の里親募集。ポータルの控え（snapshot.json、20分ごとに作り直し）から読む */
function kids_() {
  var b = JSON.parse(UrlFetchApp.fetch(PORTAL + 'snapshot.json?t=' + Date.now()).getContentText('UTF-8')).base, now = new Date();
  return b.map(function (r) { return Match.kid(r, now); }).filter(function (k) { return k; });
}
/** 「見た子」に初めての子を書き足し、{ 掲載: はじめて見た日 } を返す */
function seen_(kids, d) {
  var s = book_().getSheetByName('見た子'), day = {}, add = [];
  s.getDataRange().getValues().slice(1).forEach(function (v) { day[v[0]] = day_(v[1]); });
  kids.forEach(function (k) { if (!day[k.key]) { day[k.key] = d; add.push([k.key, d]); } });
  if (add.length) put_(s, add);
  return day;
}

function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function link_(r) { if (r.ch === 'LINE') return 'https://liff.line.me/' + prop_('LIFF_ID'); var u = prop_('PAGE_URL'); return u + (u.indexOf(PORTAL) === 0 ? '#k=' : '?k=') + r.k; }
function btn_(t, u) { return '<p style="margin:14px 0"><a href="' + esc_(u) + '" style="display:block;background:#b85014;color:#ffffff;text-decoration:none;font-weight:bold;text-align:center;padding:13px 16px;border-radius:12px">' + esc_(t) + '</a></p>'; }

function cards_(r, subject, lead, P, total) {
  if (r.ch === 'LINE') { lineCards_(r, subject, P, total); return sent_(r, P); }
  var h = P.map(function (p) {
    var k = p.k, c = Match.checks(k, r.c), dl = function (t, l, j) { return l.length ? '<p style="margin:8px 0 0"><b>' + t + '</b><br>' + l.map(esc_).join(j || '<br>') + '</p>' : ''; };
    return '<div style="border:1px solid #ecdcd0;border-radius:14px;padding:14px;margin:0 0 14px">' +
      (k.pic ? '<img src="' + esc_(/^http/.test(k.pic) ? k.pic : PORTAL + k.pic) + '" alt="' + esc_(k.n) + 'の写真" width="240" style="display:block;width:100%;max-width:240px;border-radius:10px;margin:0 0 8px">' : '') +
      '<span style="color:' + (p.hit ? '#2f7d4f' : '#b24f12') + ';font-weight:bold">' + (p.hit ? 'ぴったり' : '近い子') + '</span><div style="font-size:20px;font-weight:bold">' + esc_(k.n) + '</div><div style="color:#6d5f55">' + esc_(Match.sub(k)) + '<br>' + esc_(k.org) + (p.more.length ? '<br>同じ写真の' + esc_(p.more.join('、')) + 'も、条件は同じです。' : '') + '</div>' +
      dl('希望と合うところ', p.o) + dl('希望と違うところ', p.n) + dl('掲載に載っていないこと', p.u, '、') + dl('知っておきたいこと', c) + btn_(k.n + 'のページを見る', PORTAL + 's/' + k.id + '.html') + '</div>';
  }).join('');
  var n = P.reduce(function (a, p) { return a + p.keys.length; }, 0);
  if (total > n) h += '<p>ほかにも' + (total - n) + '匹います。<a href="' + PORTAL + '#adopt">里親募集を見る</a></p>';
  var t = P.map(function (p) { return '■' + p.k.n + '（' + (p.hit ? 'ぴったり' : '近い子') + '）' + Match.sub(p.k) + '\n' + PORTAL + 's/' + p.k.id + '.html'; }).join('\n\n');
  send_(r, subject, lead, h, '', '', false, t);
  sent_(r, P);
}
function sent_(r, P) {
  r.last = today_(); P.forEach(function (p) { r.sent = r.sent.concat(p.keys); }); save_(r);
}

/** お知らせのほかの案内と、メールを送るところ */
function send_(r, subject, lead, html, bt, bu, first, text) {
  if (r.ch === 'LINE') return push_(r, subject, [{ type: 'bubble', body: { type: 'box', layout: 'vertical', spacing: 'md', contents: [text_(subject, { weight: 'bold', size: 'lg' }), text_(lead, { size: 'md' })] }, footer: { type: 'box', layout: 'vertical', contents: [lineBtn_(bt, bu, true)] } }]);
  if (!allowed_(r.to)) return; // 試験中は、決めた宛先のほかには送らない
  var foot = first ? '' : '<p>登録の条件：' + esc_(Match.words(r.c)) + '（' + jp_(r.end) + 'まで）</p><p>お知らせは、譲渡のお約束ではありません。譲渡は、それぞれの団体さんや保護主さんが決めます。すでに家族が決まっていることもあります。</p><p><a href="' + link_(r) + '">条件を変える・お休みする・登録をやめる</a></p>';
  MailApp.sendEmail({
    to: r.to, name: NAME, subject: subject + '｜' + NAME,
    body: lead + '\n\n' + (text ? text + '\n\n' : '') + (bu ? bt + '\n' + bu + '\n\n' : '') + (first ? '心当たりがなければ、何もしなくて大丈夫です。' : '条件を変える・お休みする・登録をやめる\n' + link_(r)) + '\n\n' + NAME + '（合同会社オフィス野村）\n連絡先: ' + PORTAL + '#law\n個人情報について: ' + PORTAL + 'privacy.html#match',
    htmlBody: '<div style="max-width:600px;margin:0 auto;font-size:16px;line-height:1.65;color:#2a211c"><p>' + esc_(lead) + '</p>' + (bu ? btn_(bt, bu) : '') + (html || '') + '<div style="border-top:1px solid #ecdcd0;margin-top:18px;padding-top:8px;font-size:14px;color:#6d5f55">' + foot + '<p>' + NAME + '（合同会社オフィス野村）<br><a href="' + PORTAL + '#law">連絡先</a>　<a href="' + PORTAL + 'privacy.html#match">個人情報について</a></p></div></div>'
  });
}

/* ---- LINE ---- */
/** LINEの画面から受け取った証明書（IDトークン）をLINEに確かめ、送り先のIDを返す */
function uid_(t) {
  if (!prop_('LINE_LIMIT') || typeof t !== 'string' || !/^[\w.\-]{20,4000}$/.test(t)) return '';
  var q = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', { method: 'post', payload: { id_token: t, client_id: prop_('LINE_LOGIN') }, muteHttpExceptions: true });
  if (q.getResponseCode() !== 200) return '';
  var j = JSON.parse(q.getContentText());
  return j.aud === prop_('LINE_LOGIN') && /^U[0-9a-f]{32}$/.test(j.sub) ? j.sub : '';
}
function lineRow_(uid) { return mine_('LINE').filter(function (r) { return r.to === uid; })[0]; }
function keyed_(r, v) { v = v || view_(r); v.k = r.k; return v; }
/** LINEは本人と分かっているので、確認の手順なしで登録する。もう登録があれば条件だけ変える */
function addLine_(b, uid) {
  if (!b.ag) return { ok: false, code: 'agree' };
  var r = lineRow_(uid);
  if (r) { r.c = Match.clean(b.c); save_(r); return keyed_(r); }
  if (mine_('LINE').length >= +prop_('LINE_LIMIT')) return { ok: false, code: 'limit' };
  var d = today_();
  r = { k: (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''), st: '登録中', ch: 'LINE', to: uid, c: Match.clean(b.c), put: d, ok: d, end: after_(d, DAYS), last: '', sent: [], warn: '' };
  put_(sheet_(), [vals_(r)]);
  r = find_(r.k);
  var n = prop_(month_()), v;
  try { v = keyed_(r, start_(r)); } catch (e) { console.error(e.message); v = keyed_(find_(r.k)); } // 送れなくても登録は残す
  v.sent = prop_(month_()) !== n;
  return v;
}
function month_() { return 'LINE_SENT_' + today_().slice(0, 7); }
/** あと何通送れるか */
function room_(r) { return r.ch === 'LINE' ? (+prop_('LINE_MONTH') || 800) - (+prop_(month_()) || 0) : MailApp.getRemainingDailyQuota(); }
function push_(r, alt, bubbles) {
  var q = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + prop_('LINE_TOKEN') }, muteHttpExceptions: true,
    payload: JSON.stringify({ to: r.to, messages: [{ type: 'flex', altText: alt.slice(0, 400), contents: bubbles.length > 1 ? { type: 'carousel', contents: bubbles } : bubbles[0] }] }) });
  if (q.getResponseCode() !== 200) throw new Error('LINE ' + q.getResponseCode() + ' ' + q.getContentText().slice(0, 300));
  prop_(month_(), String((+prop_(month_()) || 0) + 1));
}
function text_(t, o) { var x = { type: 'text', text: String(t || '').slice(0, 300) || '—', wrap: true, color: '#2a211c', size: 'sm' }; Object.keys(o || {}).forEach(function (k) { x[k] = o[k]; }); return x; }
function lineBtn_(t, u, main) { var b = { type: 'button', height: 'sm', style: main ? 'primary' : 'link', action: { type: 'uri', label: t.slice(0, 20), uri: u } }; b.color = main ? '#b85014' : '#b24f12'; return b; }
function lineCards_(r, subject, P, total) {
  var B = P.map(function (p) {
    var k = p.k, c = [text_(p.hit ? 'ぴったり' : '近い子', { weight: 'bold', color: p.hit ? '#2f7d4f' : '#b24f12' }), text_(k.n, { weight: 'bold', size: 'xl' }), text_(Match.sub(k) + '\n' + k.org, { color: '#6d5f55' })];
    if (p.more.length) c.push(text_('同じ写真の' + p.more.join('、') + 'も、条件は同じです。'));
    [['希望と合うところ', p.o], ['希望と違うところ', p.n], ['掲載に載っていないこと', p.u], ['知っておきたいこと', Match.checks(k, r.c)]].forEach(function (x) {
      if (x[1].length) c.push({ type: 'box', layout: 'vertical', margin: 'md', contents: [text_(x[0], { weight: 'bold' }), text_(x[1].join('\n'))] });
    });
    var b = { type: 'bubble', body: { type: 'box', layout: 'vertical', spacing: 'sm', contents: c }, footer: { type: 'box', layout: 'vertical', contents: [lineBtn_('この子のページを見る', PORTAL + 's/' + k.id + '.html', true)] } };
    if (k.pic) b.hero = { type: 'image', url: /^http/.test(k.pic) ? k.pic : PORTAL + k.pic, size: 'full', aspectRatio: '1:1', aspectMode: 'cover' };
    return b;
  });
  var n = P.reduce(function (a, p) { return a + p.keys.length; }, 0);
  B.push({ type: 'bubble', body: { type: 'box', layout: 'vertical', spacing: 'md', contents: [
    text_(total > n ? 'ほかにも' + (total - n) + '匹います' : 'お知らせについて', { weight: 'bold', size: 'lg' }),
    text_('登録の条件：' + Match.words(r.c) + '（' + jp_(r.end) + 'まで）'),
    text_('お知らせは、譲渡のお約束ではありません。譲渡は、それぞれの団体さんや保護主さんが決めます。すでに家族が決まっていることもあります。', { color: '#6d5f55' })] },
    footer: { type: 'box', layout: 'vertical', spacing: 'sm', contents: [lineBtn_('里親募集を見る', PORTAL + '#adopt', true), lineBtn_('条件の変更・お休み・終了', link_(r))] } });
  push_(r, subject, B);
}
