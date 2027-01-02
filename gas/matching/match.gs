/* 里親マッチング：掲載の読み取りと照らし合わせ。画面（page.html）とお知らせ（Code.gs）の両方で同じものを使う */
function makeMatch_(hold) {
  var OPT = {
    sp: [['猫', '猫'], ['犬', '犬'], ['', 'どちらも']],
    age: [['k', '1歳になるまで'], ['a', '1〜6歳'], ['s', '7歳から']],
    sex: [['', 'こだわらない'], ['オス', '男の子'], ['メス', '女の子']],
    area: [['e', '東部（室戸など）'], ['c', '高知市のまわり'], ['w', '西部（四万十など）']],
    per: [['am', '甘えん坊・人なつこい'], ['gen', '元気でよく遊ぶ'], ['sho', 'おっとり・のんびり']],
    fiv: [['', '迎えられる'], ['no', 'むずかしい']],
    home: [['cat', '猫がいる'], ['dog', '犬がいる'], ['kid', '小さな子どもがいる']],
    freq: [['d', '見つかった日の夕方に1通'], ['w', '週に1回まとめて']]
  };
  var MULTI = { age: 1, area: 1, per: 1, home: 1 };
  var AREA = { e: /室戸|安芸|東洋町|奈半利|田野|安田|北川|馬路|芸西/, c: /高知市|南国|香南|香美|土佐市|いの町|日高|佐川|須崎|春野|土佐町|本山|大豊|大川|仁淀川|越知/, w: /四万十|中土佐|津野|檮原|梼原|宿毛|土佐清水|黒潮|大月|三原/ };
  var WORD = {
    am: /甘えん坊|甘えて|甘える|甘えた|人懐|人なつ|人馴れ|人慣れ|人が大好き|人間のことが大好き|ゴロゴロ|撫でると|なでなで|ブラッシング/,
    gen: /元気|やんちゃ|ヤンチャ|遊ぶのが|遊びが|遊びも|遊ぶのは|遊びたい|走り回|おてんば|活発|はちきん/,
    sho: /のんびり|おっとり|おとなしい|大人しい|穏やか|まったり/
  };
  // 性格の言葉があっても、その性格ではない書き方（食欲やケガの話、まだ慣れていない、など）
  var NOT = { am: /まだ人[馴慣]れ|人[馴慣]れ(が|は)?(十分では|していな|してな)|甘えん坊ではな/, gen: /元気(に|で)?(なっ|してい?ます)|元気がな/, sho: /(?!)/ };
  var NOTE = [/20kgを超え/, /ストルバイト/, /後遺症/, /アトピー/, /難聴/, /治療中/, /恥ずかしがり|ビビり|警戒心|慎重/, /検査等はこれから/, /まだ人[馴慣]れ/];
  var WITHCAT = /(ほか|他)の(子?猫|猫)[^。]*仲良|誰とでも仲良|猫(さん|ちゃん)[^。]{0,12}(いる|居る)(ご家庭|ご家族|お家|おうち)/;

  /** ワードを含む一文を、そのまま抜き出す */
  function pick(list, re, not) {
    for (var i = 0; i < list.length; i++) if (re.test(list[i]) && !(not && not.test(list[i]))) return list[i].length > 60 ? list[i].slice(0, 58) + '…' : list[i];
    return '';
  }
  function ym(s) { var m = String(s || '').match(/(\d{4})[-\/.年,](\d{1,2})/); return m ? +m[1] * 12 + +m[2] : 0; }
  /** 今の月齢のめやす。掲載の「4ヶ月」は書いた時点の年齢なので、情報の日付から数え直す */
  function months(r, now) {
    var s = String(r.age || ''), n = now.getFullYear() * 12 + now.getMonth() + 1, m;
    if (/生/.test(s)) {
      if ((m = s.match(/(\d{4}|R\d{1,2})[年.\/](\d{1,2})/))) return { mo: n - ((m[1].charAt(0) === 'R' ? 2018 + +m[1].slice(1) : +m[1]) * 12 + +m[2]) };
      if ((m = s.match(/(\d{4})年/))) return { mo: n - (+m[1] * 12 + 7) };
    }
    var ref = ym(r.date) || ym((String(r.other || '').match(/\d{4}[,年\/.-]\d{1,2}[^。]{0,6}現在/) || [''])[0]);
    if (/^(子猫|子犬)$/.test(s)) return { mo: 4 + (ref ? n - ref : 0) };
    var y = s.match(/(\d+)(?:[〜～~-]\d+)?\s*[才歳]/), k = s.match(/([\d.]+)\s*[かヶケカ]月(半)?/);
    if (!y && !k) return {};
    var v = (y ? +y[1] * 12 : 0) + (k ? parseFloat(k[1]) + (k[2] ? .5 : 0) : 0);
    return { mo: Math.floor(v + (ref ? n - ref : 0)), un: !ref && v < 12 };
  }
  /** ポータルの掲載1件を、照らし合わせに使う形にする。使わない掲載は null */
  function kid(r, now) {
    if (r.t !== 'adopt' || r.hide || /決定|決まり|卒業/.test(r.st || '')) return null;
    if (hold && (hold[r.org] || []).indexOf(r.name) >= 0) return null; // 確認待ちの子
    var full = [r.txt, r.health, r.other].filter(Boolean).join('\n');
    if (/トライアル/.test(full + (r.st || ''))) return null;
    var body = [r.txt, r.other].filter(Boolean).join('\n').split(/[。\n！!]+/).map(function (x) { return x.trim(); }).filter(Boolean);
    var all = full.split(/[。\n！!]+/).map(function (x) { return x.trim(); }).filter(Boolean);
    var safe = function (s) { return /\d{2,4}-?\d{2,4}-?\d{3,4}|[@＠]/.test(s) ? '' : s; }; // 連絡先の入った文は使わない
    body = body.filter(safe); all = all.filter(safe);
    var a = months(r, now), code = (String(r.url || '').match(/instagram\.com\/(?:[\w.]+\/)?(?:p|reel)\/([\w-]+)/) || [])[1];
    var pic = (r.pics || [])[0] || (r.img ? 'img/' + r.img + '.jpg' : code ? 'thumbs/' + code + '.jpg' : '');
    if (!/^(https:\/\/lh3\.googleusercontent\.com\/d\/[\w-]+(=w\d+)?|(img|thumbs)\/[\w-]+\.jpg)$/.test(pic)) pic = '';
    var f = full.replace(/[\s・]/g, '');
    return {
      key: [r.t, r.name, r.org].concat(r.sep || []).join('|'), id: rid(r), n: r.name || '（名前なし）', sp: r.sp || '', sex: r.sex || '', age: r.age || '', mo: a.mo === undefined || isNaN(a.mo) ? null : Math.max(0, a.mo), un: !!a.un,
      area: r.area || '', org: r.org || '', pic: pic, pg: /^thumbs/.test(pic) ? pic : '',
      fiv: /エイズ(キャリア|陽性)/.test(f) ? true : /(エイズ[＆&]?(白血病)?陰性|エイズ[＆&]?白血病ともに陰性|血液検査陰性)/.test(f) ? false : null,
      am: pick(body, WORD.am, NOT.am), gen: pick(body, WORD.gen, NOT.gen), sho: pick(body, WORD.sho, NOT.sho), cat: pick(body, WITHCAT),
      note: NOTE.map(function (x) { return pick(all, x); }).filter(function (x, i, l) { return x && l.indexOf(x) === i; }).slice(0, 2)
    };
  }
  function rid(r) {
    if (r.img) return r.img;
    var s = [r.t, r.name, r.org || '', r.date || ''].concat(r.sep || []).join('|'), x = 0;
    Array.from(s).forEach(function (c) { x = (x * 31 + c.codePointAt(0)) >>> 0; });
    return 'k' + x.toString(36);
  }
  /** 掲載の目印。確認待ちの子の名前を、画面の側に出さずに外すために使う */
  function mark(org, name) { var x = 7; Array.from(org + '|' + name).forEach(function (c) { x = (x * 31 + c.codePointAt(0)) >>> 0; }); return x.toString(36); }
  function lab(k, v) { var o = OPT[k].filter(function (x) { return x[0] === v; })[0]; return o ? o[1] : ''; }
  function sexJ(s) { return s === 'オス' ? '男の子' : s === 'メス' ? '女の子' : ''; }
  function ageJ(k) {
    if (k.un) return '掲載文では' + k.age + '（いつの時点かは不明）';
    if (k.mo == null) return '';
    if (k.mo < 12) return k.mo + 'か月くらい';
    if (k.mo < 24) return '1歳' + (k.mo % 12 ? k.mo % 12 + 'か月' : '') + 'くらい';
    return Math.floor(k.mo / 12) + '歳くらい';
  }
  /** 受け取った条件を、決めた選択肢だけにする */
  function clean(c) {
    var o = {}; c = c || {};
    Object.keys(OPT).forEach(function (k) {
      var ok = OPT[k].map(function (x) { return x[0]; });
      if (MULTI[k]) o[k] = ok.filter(function (v) { return Array.isArray(c[k]) && c[k].indexOf(v) >= 0; });
      else o[k] = ok.indexOf(c[k]) >= 0 ? c[k] : ok[0];
    });
    if (o.sp === '犬') o.fiv = '';
    return o;
  }
  /** o=合う n=違う u=載っていない。null はお知らせしない */
  function judge(k, S) {
    if (!k || (S.sp && k.sp !== S.sp)) return null;
    if (S.fiv === 'no' && k.sp === '猫' && k.fiv === true) return null;
    var o = [], n = [], u = [], has = function (a, v) { return a.indexOf(v) >= 0; };
    if (S.age.length) {
      var m = k.mo, b = m < 12 ? 'k' : m < 84 ? 'a' : 's';
      if (m == null) u.push('年齢');
      else if (k.un) u.push('今の年齢（掲載文では' + k.age + '）');
      else if (has(S.age, b)) o.push(ageJ(k));
      else if ((has(S.age, 'k') && m < 24) || (has(S.age, 'a') && m >= 8 && m < 120) || (has(S.age, 's') && m >= 60)) n.push('年齢は' + ageJ(k) + 'です');
      else return null;
    }
    if (S.sex) { if (!sexJ(k.sex)) u.push('性別'); else if (k.sex === S.sex) o.push(sexJ(k.sex)); else n.push(sexJ(k.sex) + 'です'); }
    if (S.area.length) {
      if (!k.area) u.push('いる場所');
      else if (S.area.some(function (a) { return AREA[a].test(k.area); })) o.push(k.area);
      else n.push(k.area + 'の子です');
    }
    if (S.per.length) {
      var h = S.per.filter(function (p) { return k[p]; });
      if (h.length) h.forEach(function (p) { o.push(lab('per', p) + '：紹介文に「' + k[p] + '」'); });
      else if (S.per.length === 1 && S.per[0] === 'sho' && k.gen) n.push('元気なタイプのようです：紹介文に「' + k.gen + '」');
      else u.push('性格');
    }
    if (S.fiv === 'no' && k.sp === '猫') { if (k.fiv === false) o.push('猫エイズは陰性'); else u.push('猫エイズの検査の結果'); }
    if (n.length > 1 || n.length + u.length > 2) return null;
    return { k: k, o: o, n: n, u: u, hit: !n.length && !u.length };
  }
  function rank(kids, S) {
    return kids.map(function (k) { return judge(k, S); }).filter(Boolean).sort(function (a, b) { return b.hit - a.hit || a.n.length - b.n.length || a.u.length - b.u.length || b.o.length - a.o.length; });
  }
  /** 同じ写真のきょうだいは1枚にまとめる */
  function pack(R) {
    var o = [];
    R.forEach(function (r) {
      var f = r.k.pg && o.filter(function (x) { return x.k.pg === r.k.pg && x.hit === r.hit; })[0];
      if (f) { f.more.push(r.k.n); f.keys.push(r.k.key); } else { o.push({ k: r.k, o: r.o, n: r.n, u: r.u, hit: r.hit, more: [], keys: [r.k.key] }); }
    });
    return o;
  }
  function checks(k, S) {
    var c = [], has = function (v) { return S.home.indexOf(v) >= 0; };
    if (k.fiv === true) c.push('猫エイズキャリアの子です。' + (has('cat') ? 'いっしょに暮らす猫さんへの感染を防ぐ暮らし方を、先に動物病院で聞いておくと安心です。' : ''));
    k.note.forEach(function (x) { c.push('掲載に「' + x + '」とあります。'); });
    if (has('cat') && k.sp === '猫') c.push(k.cat ? 'ほかの猫とのことは、紹介文に「' + k.cat + '」とあります。' : 'ほかの猫との相性は、掲載に書かれていません。');
    var w = [has('cat') && k.sp === '犬' && '猫', has('dog') && '犬', has('kid') && '小さなお子さん'].filter(Boolean);
    if (w.length) c.push(w.join('や') + 'との相性は、掲載に書かれていません。');
    return c;
  }
  function sub(k) { return [k.sp, sexJ(k.sex), ageJ(k), k.area].filter(Boolean).join('・'); }
  function words(S) {
    var l = function (k) { return S[k].map(function (v) { return lab(k, v); }).join('か'); };
    return [S.sp || '犬か猫', S.age.length ? l('age') : '年齢はこだわらない', S.sex ? sexJ(S.sex) : '性別はこだわらない', S.area.length ? l('area') : '県内どこでも', l('per'), S.fiv === 'no' ? '猫エイズキャリアの子はむずかしい' : ''].filter(Boolean).join('、');
  }
  return { mark: mark, OPT: OPT, MULTI: MULTI, kid: kid, clean: clean, judge: judge, rank: rank, pack: pack, checks: checks, sub: sub, words: words };
}
/** hold: お知らせを止めておく子 { 団体名: [名前, …] }。スクリプトプロパティ HOLD に入れる */
var Match = makeMatch_(hold_());
function hold_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('HOLD') || '{}'); } catch (e) { return {}; } }
