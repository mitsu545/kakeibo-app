// ===== 家計簿（スプシ＋GAS） =====
// シート名と列の並び（AIで分析しやすいよう、1行=1件のシンプルな表）
const SH = { REC: '記録', CAT: 'カテゴリ', FIX: '固定費', LIM: '上限' };
const LIM_HEAD = ['カテゴリ', '期間(月/年)', '上限', '表示名'];
const KARI = '（仮）'; // メールがまだ届いていない固定費のメモに付ける印
const REC_HEAD = ['日付', '種類', 'カテゴリ', '内訳', '金額', 'メモ', '入力元', '計上'];
const ALLOC = ['一括', '月', '年']; // 計上のしかた（その日に全額／月で等分／年で等分）
const ALLOC_TYPES = ['支出', '振替']; // 計上のしかたを選べる種類（収入はいつも一括）
const TZ = 'Asia/Tokyo';

// ---------- 初回と、メール連携を足したときに実行：シート作成＋トリガー登録（何回実行してもよい） ----------
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  makeSheet_(ss, SH.REC, REC_HEAD, []);
  // アイコンは絵文字を1つ。同じカテゴリの行のうち、最初に書いたものを使う（空欄なら名前の1文字目）
  makeSheet_(ss, SH.CAT, ['種類', 'カテゴリ', '内訳', 'アイコン'], CAT_DEFAULT_);
  makeSheet_(ss, SH.FIX, ['名前', '種類', 'カテゴリ', '内訳', '金額', '有効(TRUE/FALSE)', 'カードの利用先', '割る数', '何か月ごと', '開始月'], [
    ['家賃', '支出', '住まい', '家賃', 0, false, '', '', '', ''],
    ['携帯', '支出', '通信', '携帯', 0, false, '', '', '', ''],
  ]);

  // トリガー（重複登録しない）：毎月1日5時に固定費を記録、毎日7時に（仮）を直す
  const has = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  if (!has.includes('addFixedCosts')) ScriptApp.newTrigger('addFixedCosts').timeBased().onMonthDay(1).atHour(5).create();
  if (!has.includes('fixBills')) ScriptApp.newTrigger('fixBills').timeBased().everyDays(1).atHour(7).create();
  addFixed_(true); // 月の途中で始めたときも、今月のメール連携分を入れる
}

// カテゴリの初期値（Zaim の 1,520件を見て決めた・2026-12-16）
const CAT_DEFAULT_ = [
  ['支出', '食費', '食料品', '🍚'], ['支出', '食費', '朝ごはん', ''], ['支出', '食費', '昼ごはん', ''], ['支出', '食費', '晩ごはん', ''],
  ['支出', 'コンビニ・おやつ', 'コンビニ', '🏪'], ['支出', 'コンビニ・おやつ', 'お菓子', ''], ['支出', 'コンビニ・おやつ', '飲み物', ''], ['支出', 'コンビニ・おやつ', 'カフェ', ''],
  ['支出', '外食', 'ひとり外食', '🍽'], ['支出', '外食', '友人・交際', ''],
  ['支出', 'パートナー', '外食', '💑'], ['支出', 'パートナー', 'プレゼント', ''], ['支出', 'パートナー', 'アプリ・会費', ''], ['支出', 'パートナー', 'その他', ''],
  ['支出', '趣味・グッズ', 'キャラグッズ', '🎮'], ['支出', '趣味・グッズ', '本・漫画', ''], ['支出', '趣味・グッズ', '遊び・イベント', ''], ['支出', '趣味・グッズ', 'その他', ''],
  ['支出', 'サブスク', '動画・音楽', '📺'], ['支出', 'サブスク', 'YouTube', ''], ['支出', 'サブスク', 'AI・仕事ツール', ''],
  ['支出', '日用品', '消耗品', '🧻'], ['支出', '日用品', 'サプリ', ''], ['支出', '日用品', 'キッチン用品', ''],
  ['支出', '美容・衣服', '洋服', '👕'], ['支出', '美容・衣服', '美容院・散髪', ''], ['支出', '美容・衣服', 'アクセサリー・小物', ''], ['支出', '美容・衣服', 'ジム', ''],
  ['支出', '自己投資', '本・参考書', '📚'], ['支出', '自己投資', '講座・習い事', ''], ['支出', '自己投資', '仕事用品', ''],
  ['支出', 'プレゼント', 'プレゼント', '🎁'], ['支出', 'プレゼント', '冠婚葬祭', ''],
  ['支出', '医療', '病院代', '🏥'], ['支出', '医療', '薬代', ''],
  ['支出', '旅行', '移動', '✈️'], ['支出', '旅行', '宿泊', ''], ['支出', '旅行', '食事', ''], ['支出', '旅行', 'おみやげ', ''], ['支出', '旅行', 'その他', ''],
  ['支出', '家電・家具', '家電', '🛋'], ['支出', '家電・家具', '家具', ''],
  ['支出', '交通', '電車・バス', '🚃'], ['支出', '交通', 'タクシー', ''],
  ['支出', 'ふるさと納税', 'ふるさと納税', '🏛'],
  ['支出', 'その他', 'その他', '📦'],
  ['支出', '住まい', '家賃', '🏠'], ['支出', '住まい', '住宅保険', ''],
  ['支出', '水道・光熱', '電気', '💡'], ['支出', '水道・光熱', 'ガス', ''], ['支出', '水道・光熱', '水道', ''],
  ['支出', '通信', '携帯', '📱'], ['支出', '通信', 'ネット', ''],
  ['収入', '給与', '-', '💴'], ['収入', '臨時収入', '臨時収入', '🎁'], ['収入', '臨時収入', '配当', ''],
  ['振替', '貯蓄', '貯金', '🐷'], ['振替', '投資', '投資信託', '📈'],
];

function makeSheet_(ss, name, head, rows) {
  if (ss.getSheetByName(name)) return; // 既にあれば触らない
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
}

// ---------- 月初に固定費をまとめて記録（同じ月に2回入らない） ----------
function addFixedCosts() { addFixed_(false); }

// 「固定費」シートの G〜J 列は、光熱費のように毎月金額が変わるもの用（空欄ならふつうの固定費）
//  G：カードの利用先（この文字で始まる請求を探す）／H：割る数／I：何か月ごとの請求か／J：開始月（空欄ならいつでも）
function addFixed_(onlyMail) {
  const month = fmt_(new Date()).slice(0, 7);
  const rows = readRows_(SH.FIX).map((r, i) => ({ r, row: i + 2 }))
    .filter(({ r }) => r[0] && r[5] === true && (!onlyMail || r[6]) && (!r[9] || fmt_(r[9]).slice(0, 7) <= month));
  // メールが読めなくても、ほかの固定費は必ず記録する（前回の額を（仮）で入れる）
  let bills = [];
  try { if (rows.some(({ r }) => r[6])) bills = readBills_(); } catch (e) { console.error('メールを読めませんでした：' + e.message); }
  withLock_(sh => {
    // 今月すでに入っている固定費の名前（メモ列に名前を入れている）
    const done = new Set(readRows_(SH.REC)
      .filter(r => r[6] === '固定費' && fmt_(r[0]).startsWith(month)).map(r => String(r[5]).replace(KARI, '')));
    const add = rows.filter(({ r }) => !done.has(String(r[0]))).map(({ r, row }) => {
      const a = r[6] ? billAmount_(bills, r, month) : null;
      if (a) setFixAmount_(row, a); // 次に（仮）で入れるときの額になる
      return [month + '-01', r[1], r[2], r[3], a || Number(r[4]), r[0] + (r[6] && !a ? KARI : ''), '固定費', '月']; // 固定費は月で等分（1日〜月末で日割り）
    }).filter(v => v[4] > 0);
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, REC_HEAD.length).setValues(add);
  });
}

// ---------- 毎日：メールが届いたら（仮）を正しい額に直す ----------
function fixBills() {
  const month = fmt_(new Date()).slice(0, 7);
  const isKari = (rec, r) => rec[6] === '固定費' && fmt_(rec[0]).startsWith(month) && rec[5] === r[0] + KARI
    && Number(rec[4]) === Number(r[4]); // 金額がちがうときは手で直したものなので、さわらない
  const waiting = recs => readRows_(SH.FIX).map((r, i) => ({ r, row: i + 2, at: r[6] ? recs.findIndex(rec => isKari(rec, r)) : -1 })).filter(x => x.at >= 0);
  if (!waiting(readRows_(SH.REC)).length) return; // （仮）がなければメールは読まない
  const bills = readBills_();
  withLock_(sh => waiting(readRows_(SH.REC)).forEach(({ r, row, at }) => {
    const a = billAmount_(bills, r, month);
    if (!a) return;
    sh.getRange(at + 2, 5, 1, 2).setValues([[a, r[0]]]);
    setFixAmount_(row, a);
  }));
}

function setFixAmount_(row, a) { SpreadsheetApp.getActive().getSheetByName(SH.FIX).getRange(row, 5).setValue(a); }

// 今月に入れる額。先月まで（2か月ごとの請求なら先月と先々月）の、いちばん新しい請求 ÷ 割る数。まだなければ null
function billAmount_(bills, r, month) {
  const y = Number(month.slice(0, 4)), m = Number(month.slice(5, 7)) - 1;
  const from = ym_(new Date(y, m - (Number(r[8]) || 1), 1)), key = norm_(r[6]);
  const hit = bills.filter(b => b.shop.startsWith(key) && b.date.slice(0, 7) >= from && b.date.slice(0, 7) < month)
    .sort((a, b) => b.date.localeCompare(a.date))[0];
  return hit ? Math.floor(hit.amount / (Number(r[7]) || 1)) : null;
}

// 楽天カードの「カード利用のお知らせ」（確定版）から、日付・利用先・金額を読む。
// Gmail は読むだけの許可（gmail.readonly）で使う
function readBills_() {
  const out = [];
  let pageToken;
  do {
    const res = Gmail.Users.Messages.list('me', { q: 'from:info@mail.rakuten-card.co.jp subject:カード利用のお知らせ -subject:速報版 newer_than:100d', maxResults: 100, pageToken });
    (res.messages || []).forEach(({ id }) => out.push(...parseBills_(mailText_(Gmail.Users.Messages.get('me', id).payload))));
    pageToken = res.nextPageToken;
  } while (pageToken);
  return out;
}
function parseBills_(text) {
  const re = /■利用日:\s*(\d{4})\/(\d{2})\/(\d{2})\s*■利用先:([^\r\n]*)[\s\S]*?■利用金額:\s*([\d,]+)\s*円/g;
  return [...text.matchAll(re)].map(x => ({ date: [x[1], x[2], x[3]].join('-'), shop: norm_(x[4]), amount: Number(x[5].replace(/,/g, '')) }));
}
// メールの中から文字だけの本文を取り出す
function mailText_(part) {
  if (part.mimeType === 'text/plain' && part.body && part.body.data) {
    const d = part.body.data;
    return Utilities.newBlob(typeof d === 'string' ? Utilities.base64DecodeWebSafe(d) : d).getDataAsString('UTF-8');
  }
  return (part.parts || []).map(mailText_).join('\n');
}
function norm_(s) { return String(s).normalize('NFKC').replace(/\s/g, ''); } // 半角カナと全角カナを同じに見る

// ---------- 受付係（GitHub Pages の画面からの注文を受ける） ----------
// 画面は GitHub Pages に置き、ここはデータのやりとりだけをする。
// ウェブアプリの URL が鍵になる（URL を人に見せない）。
function doGet() {
  return json_({ ok: true, message: 'OK: 家計簿の受付係は動いています' });
}

// 本文は {"action": "addRecord", "arg": {...}} の形
const API_ = { getData, addRecord, updateRecord, deleteRecord, saveCategory, deleteCategory, saveFixed, deleteFixed, saveLimit, deleteLimit };
function doPost(e) {
  try {
    const req = JSON.parse(e && e.postData ? e.postData.contents : '{}');
    const fn = API_[req.action];
    if (!fn) throw new Error('知らない注文です：' + req.action);
    return json_({ ok: true, data: fn(req.arg || {}) });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// 画面の初期表示に必要なもの一式
function getData() {
  const cats = {}; // { 支出: { 食費: [食料品, ...] }, ... }
  const icons = {}; // { 食費: '🍚', ... }
  readRows_(SH.CAT).forEach(([t, c, s, ic]) => {
    if (!t || !c) return;
    ((cats[t] = cats[t] || {})[c] = cats[t][c] || []).push(String(s || '-'));
    if (ic && !icons[c]) icons[c] = String(ic);
  });
  const recs = readRows_(SH.REC);
  const month = fmt_(new Date()).slice(0, 7);
  // 今月の記録（直す・消すのに使うので、シートの行番号もいっしょに渡す）
  const monthRecs = recs.map((r, i) => ({
    row: i + 2, date: fmt_(r[0]), type: r[1], cat: r[2], sub: String(r[3]),
    amount: Number(r[4]), memo: String(r[5]), src: r[6], alloc: alloc_(r),
  })).filter(r => r.date.startsWith(month))
    .sort((a, b) => b.date.localeCompare(a.date) || b.row - a.row);
  // 最近使った分類（手入力の新しい順に、同じ分類は1回だけ・最大5件）
  const seen = new Set(), recent = [];
  for (let i = recs.length - 1; i >= 0 && recent.length < 5; i--) {
    const r = recs[i], k = [r[1], r[2], r[3]].join('|');
    if (r[6] !== '手入力' || seen.has(k)) continue;
    seen.add(k);
    recent.push({ type: r[1], cat: r[2], sub: String(r[3]), date: fmt_(r[0]) });
  }
  // 毎月の自動記録（設定タブで直すので、行番号もいっしょに渡す）
  const fixed = readRows_(SH.FIX).map((r, i) => ({
    row: i + 2, name: String(r[0]), type: r[1], cat: r[2], sub: String(r[3] || '-'), amount: Number(r[4]) || 0, active: r[5] === true,
  })).filter(f => f.name);
  // 等分して計上中のもの（今月にかかっているもの）
  const spread = recs.filter(r => ALLOC_TYPES.includes(r[1]) && alloc_(r) !== '一括').map(r => {
    const d = fmt_(r[0]), n = alloc_(r) === '年' ? 12 : 1, s0 = new Date(d + 'T00:00:00');
    return { date: d, cat: r[2], sub: String(r[3]), memo: String(r[5]), amount: Number(r[4]), alloc: alloc_(r),
      from: d.slice(0, 7), to: ym_(new Date(s0.getFullYear(), s0.getMonth() + n - 1, 1)), perMonth: Math.round(Number(r[4]) / n) };
  }).filter(x => x.from <= month && month <= x.to);
  return { cats, icons, recent, fixed, spread, summary: summary_(recs), monthRecs, review: review_(recs), limits: limits_(recs) };
}

// 入力のチェック。シートに書く6列（日付〜メモ）を返す
function clean_(o) {
  const amount = Math.round(Number(o.amount));
  if (!o.date || !o.type || !o.cat || !(amount > 0)) throw new Error('日付・分類・金額を確認してください');
  return [o.date, o.type, o.cat, o.sub || '-', amount, o.memo || ''];
}
// 計上のしかた（支出と振替だけ選べる。収入はいつも一括）
function cleanAlloc_(o) {
  return ALLOC_TYPES.includes(o.type) && ALLOC.includes(o.alloc) ? o.alloc : '一括';
}

// 1件追加して、最新のデータを返す
function addRecord(o) {
  const v = clean_(o);
  withLock_(sh => sh.appendRow([...v, '手入力', cleanAlloc_(o)]));
  return getData();
}

// 1件直す（入力元の列はそのまま）
function updateRecord(o) {
  const v = clean_(o);
  withLock_(sh => {
    checkRow_(sh, o);
    sh.getRange(o.row, 1, 1, v.length).setValues([v]);
    sh.getRange(o.row, 8).setValue(cleanAlloc_(o));
  });
  return getData();
}

// 1件消す
function deleteRecord(o) {
  withLock_(sh => { checkRow_(sh, o); sh.deleteRow(o.row); });
  return getData();
}

// 同時に書き込んで行がずれるのを防ぐ
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SH.REC);
    if (sh.getRange(1, 8).getValue() !== '計上') sh.getRange(1, 8).setValue('計上').setFontWeight('bold'); // 前からあるシートにも列を足す
    fn(sh);
  } finally { lock.releaseLock(); }
}

// 画面を開いたあとにシート側で行が足されたり消されたりすると、別の行を直してしまう。
// そうならないよう、その行が画面で見ていた内容と同じかを確かめる
function checkRow_(sh, o) {
  const row = Number(o.row), x = o.orig || {};
  const r = row >= 2 && row <= sh.getLastRow() ? sh.getRange(row, 1, 1, 5).getValues()[0] : null;
  const key = a => a.join('|');
  if (!r || key([fmt_(r[0]), r[1], r[2], String(r[3]), Number(r[4])]) !== key([x.date, x.type, x.cat, x.sub, x.amount])) {
    throw new Error('シートの内容が変わっています。画面を開き直してください');
  }
}

// ---------- 設定タブ：カテゴリ ----------
// o = { type, oldCat（新しく足すときは空）, cat, icon, subs: [内訳...] }
// 名前を変えても過去の記録はそのまま（記録シートは触らない）
function saveCategory(o) {
  const cat = String(o.cat || '').trim();
  const subs = (o.subs || []).map(x => String(x).trim()).filter(x => x);
  if (!o.type || !cat) throw new Error('カテゴリ名を入れてください');
  editCats_(rows => {
    if (cat !== o.oldCat && rows.some(r => r[0] === o.type && r[1] === cat)) throw new Error('同じ名前のカテゴリがあります');
    const add = (subs.length ? subs : ['-']).map((x, i) => [o.type, cat, x, i === 0 ? String(o.icon || '').trim() : '']);
    const at = o.oldCat ? rows.findIndex(r => r[0] === o.type && r[1] === o.oldCat) : -1;
    const rest = rows.filter(r => !(o.oldCat && r[0] === o.type && r[1] === o.oldCat));
    if (at < 0) return rest.concat(add);   // 新しく足す → いちばん下へ
    rest.splice(at, 0, ...add);            // 直す → 元の場所に入れなおす
    return rest;
  });
  return getData();
}

function deleteCategory(o) {
  editCats_(rows => {
    const rest = rows.filter(r => !(r[0] === o.type && r[1] === o.cat));
    if (!rest.some(r => r[0] === o.type)) throw new Error(o.type + 'のカテゴリは最後の1つなので消せません');
    return rest;
  });
  return getData();
}

// カテゴリシートを読み、fn で作りなおした行で書きかえる
function editCats_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SH.CAT);
    const rows = readRows_(SH.CAT).map(r => [r[0], r[1], String(r[2] || '-'), String(r[3] || '')]).filter(r => r[0] && r[1]);
    const next = fn(rows);
    sh.getRange(1, 4).setValue('アイコン'); // 古いシート（3列）にも列を足す
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
    if (next.length) sh.getRange(2, 1, next.length, 4).setValues(next);
  } finally { lock.releaseLock(); }
}

// ---------- 設定タブ：毎月の自動記録（固定費） ----------
// 変えた内容は来月1日の自動記録から効く
function saveFixed(o) {
  const name = String(o.name || '').trim(), amount = Math.round(Number(o.amount));
  if (!name || !o.type || !o.cat || !(amount >= 0)) throw new Error('名前・分類・金額を確認してください');
  if (o.active && !(amount > 0)) throw new Error('有効にするときは金額を入れてください');
  const v = [name, o.type, o.cat, o.sub || '-', amount, !!o.active];
  withFixLock_(sh => {
    const rows = readRows_(SH.FIX);
    if (rows.some((r, i) => String(r[0]) === name && i + 2 !== Number(o.row))) throw new Error('同じ名前の項目があります');
    if (o.row) { checkFix_(sh, o); sh.getRange(o.row, 1, 1, v.length).setValues([v]); }
    else sh.appendRow(v);
  });
  return getData();
}

function deleteFixed(o) {
  withFixLock_(sh => { checkFix_(sh, o); sh.deleteRow(o.row); });
  return getData();
}

function withFixLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { fn(SpreadsheetApp.getActive().getSheetByName(SH.FIX)); } finally { lock.releaseLock(); }
}

// 画面を開いたあとにシート側で行がずれていないか、名前で確かめる
function checkFix_(sh, o) {
  const row = Number(o.row);
  const ok = row >= 2 && row <= sh.getLastRow() && String(sh.getRange(row, 1).getValue()) === o.origName;
  if (!ok) throw new Error('シートの内容が変わっています。画面を開き直してください');
}

// ---------- カテゴリの上限（月か年） ----------
// 種類「支出」で、カテゴリ（大）の名前が同じ記録だけを数える。内訳は見ない。
// 等分した記録も、払った日に全額で数える
function limits_(recs) {
  const today = fmt_(new Date());
  return readRows_(SH.LIM).filter(r => r[0] && Number(r[2]) > 0).map(r => {
    const cat = String(r[0]), per = r[1] === '年' ? '年' : '月', key = today.slice(0, per === '年' ? 4 : 7);
    const used = recs.filter(x => x[1] === '支出' && x[2] === cat && fmt_(x[0]).startsWith(key)).reduce((s, x) => s + (Number(x[4]) || 0), 0);
    return { cat, per, amount: Number(r[2]), label: String(r[3] || ''), key, used };
  });
}

// o = { oldCat（新しく足すときは空）, cat, per, amount, label }。1カテゴリに上限は1つ
function saveLimit(o) {
  const amount = Math.round(Number(o.amount));
  if (!o.cat || !['月', '年'].includes(o.per) || !(amount > 0)) throw new Error('カテゴリ・期間・上限を確認してください');
  withLimitLock_(sh => {
    const rows = readRows_(SH.LIM).map(r => String(r[0]));
    if (o.cat !== o.oldCat && rows.includes(o.cat)) throw new Error('このカテゴリの上限はもうあります');
    const v = [o.cat, o.per, amount, String(o.label || '').trim()];
    if (!o.oldCat) return sh.appendRow(v);
    sh.getRange(limitRow_(rows, o.oldCat), 1, 1, v.length).setValues([v]);
  });
  return getData();
}

function deleteLimit(o) {
  withLimitLock_(sh => sh.deleteRow(limitRow_(readRows_(SH.LIM).map(r => String(r[0])), o.cat)));
  return getData();
}

function limitRow_(rows, cat) {
  const i = rows.indexOf(cat);
  if (i < 0) throw new Error('シートの内容が変わっています。画面を開き直してください');
  return i + 2;
}

function withLimitLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActive();
    makeSheet_(ss, SH.LIM, LIM_HEAD, []); // なければ作る
    fn(ss.getSheetByName(SH.LIM));
  } finally { lock.releaseLock(); }
}

// ---------- 「使えるお金」の計算 ----------
// 考え方：期間のはじめ時点の残り予算を、月末までの日数で割って「1日あたり」を出し、
//        期間の日数ぶんを掛ける。そこから期間中に使った分を引く。
//        画面に出す「使った額」は買い物の分だけ（固定費は「使えるお金」から先に引いて見せる）。
function summary_(recs) {
  const now = new Date(fmt_(new Date()) + 'T00:00:00');
  const { income, transfer, budget } = budget_(recs, now);
  const mStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const mEnd = new Date(now.getFullYear(), now.getMonth() + 1, 0);
  const wStart = new Date(now); wStart.setDate(now.getDate() - (now.getDay() + 6) % 7); // 月曜はじまり
  const wEnd = new Date(wStart); wEnd.setDate(wStart.getDate() + 6);
  const max = (a, b) => (a > b ? a : b), min = (a, b) => (a < b ? a : b);

  // 「月で等分」「年で等分」は、日ごとのかけらに分けてから数える
  const toPieces = rs => [].concat(...rs.map(pieces_));
  const out = recs.filter(r => r[1] === '支出');
  const spent = toPieces(out);                              // 支出すべて（残りの計算に使う）
  const shop = toPieces(out.filter(r => r[6] !== '固定費')); // 買い物だけ（使った額に使う）
  const sum = (from, to, list = spent) => {
    const f = fmt_(from), t = fmt_(to); // 日付の変換は遅いので、かけらごとにせず1回だけ
    return list.filter(x => x.d >= f && x.d <= t).reduce((s, x) => s + x.a, 0);
  };
  const days = (a, b) => Math.round((b - a) / 86400000) + 1;
  const dayBefore = d => { const x = new Date(d); x.setDate(x.getDate() - 1); return x; };

  // 期間の「使った額」と「残り（使える額）」
  const canUse = (from, to) => {
    from = max(from, mStart); to = min(to, mEnd); // 月をまたぐ週は今月分だけ
    const before = budget - sum(mStart, dayBefore(from));
    // 残りは支出すべてを引く（done＝今日まで、rsv＝等分などの明日以降の分）。画面に出す used は今日までの買い物だけ
    const done = sum(from, min(to, now)), rsv = to > now ? sum(new Date(now.getTime() + 86400000), to) : 0;
    return { used: Math.round(sum(from, min(to, now), shop)), left: Math.floor(before / days(from, mEnd) * days(from, to) - done - rsv) };
  };
  const m = canUse(mStart, mEnd), w = canUse(wStart, wEnd), t = canUse(now, now);
  const fixed = Math.round(sum(mStart, mEnd) - sum(mStart, mEnd, shop)); // 今月の固定費
  const usable = budget - fixed; // 使えるお金 ＝ 先月の収入 − 今月の振替 − 今月の固定費
  // ペースの目安 ＝ 使えるお金 × 今日までの日数 ÷ 今月の日数（今日までに使ってよい金額）
  const pace = Math.round(usable * now.getDate() / mEnd.getDate());
  const wFrom = max(wStart, mStart), wTo = min(wEnd, mEnd);
  return {
    budget: usable, income, transfer, fixed, // 使えるお金と、その内訳（先月の収入・今月の振替・今月の固定費）
    month: m.left, week: w.left, today: t.left,
    usedMonth: m.used, usedWeek: w.used, usedToday: t.used,
    pace,
    paceDiff: m.used - pace, // ＋なら使いすぎ
    paceRateMonth: pace / (usable || 1),              // 棒の上の目安の位置（0〜1）
    paceRateWeek: days(wFrom, now) / days(wFrom, wTo),
    signal: m.left < 0 ? 'red' : m.used > pace ? 'yellow' : 'green',
  };
}

// 予算 ＝ 先月の収入 − 今月の振替（貯金・投資は先に取り分ける）。先月の収入がなければ 0
function budget_(recs, now) {
  const lastYm = ym_(new Date(now.getFullYear(), now.getMonth() - 1, 1));
  const income = recs.filter(r => r[1] === '収入' && fmt_(r[0]).slice(0, 7) === lastYm).reduce((s, r) => s + (Number(r[4]) || 0), 0);
  // 振替も「月で等分」「年で等分」があるので、かけらに分けて今月の分だけ足す
  const transfer = Math.round([].concat(...recs.filter(r => r[1] === '振替').map(pieces_))
    .filter(x => x.d.slice(0, 7) === ym_(now)).reduce((s, x) => s + x.a, 0));
  return { income, transfer, budget: income ? income - transfer : 0 };
}

// ---------- 振り返り ----------
// 支出は固定費もふくめる（お金の全体を見るため）
function review_(recs) {
  const today = fmt_(new Date()), t = new Date(today + 'T00:00:00');
  const ym = today.slice(0, 7);
  const lastYm = fmt_(new Date(t.getFullYear(), t.getMonth() - 1, 1)).slice(0, 7);
  // 先月の「同じ日」。先月にその日がなければ先月の末日
  const lastDay = Math.min(t.getDate(), new Date(t.getFullYear(), t.getMonth(), 0).getDate());
  const lastEnd = lastYm + '-' + String(lastDay).padStart(2, '0');
  const KEY = { 収入: 'income', 支出: 'expense', 振替: 'transfer' };
  const cats = {}, monthly = {};

  recs.forEach(r => {
    const k = KEY[r[1]];
    if (!k) return;
    pieces_(r).forEach(({ d, a }) => { // 等分したものは、かけらごとに数える
      const m = d.slice(0, 7);
      const mm = monthly[m] = monthly[m] || { income: 0, expense: 0, transfer: 0 };
      mm[k] += a;
      if (k !== 'expense') return;
      const c = cats[r[2]] = cats[r[2]] || { cat: r[2], now: 0, last: 0 };
      if (m === ym && d <= today) c.now += a;
      if (m === lastYm && d <= lastEnd) c.last += a;
    });
  });
  const round = o => { Object.keys(o).forEach(k => { if (typeof o[k] === 'number') o[k] = Math.round(o[k]); }); return o; };

  return {
    byCat: Object.values(cats).map(round).filter(c => c.now || c.last).sort((a, b) => b.now - a.now),
    months: [...Array(12)].map((_, i) => { // 直近12か月（新しい順）
      const m = ym_(new Date(t.getFullYear(), t.getMonth() - i, 1));
      return round(Object.assign({ ym: m, income: 0, expense: 0, transfer: 0 }, monthly[m]));
    }),
  };
}

// ---------- 計上のしかた ----------
function alloc_(r) { return ALLOC.includes(r[7]) ? r[7] : '一括'; }

// 1件を「日付と金額のかけら」に分ける
//  一括：その日に全額／月：買った日〜月末で日割り／年：払った月から12か月、各月の中は日割り（最初の月は払った日〜月末）
function pieces_(r) {
  const d = fmt_(r[0]), a = Number(r[4]) || 0, how = ALLOC_TYPES.includes(r[1]) ? alloc_(r) : '一括';
  if (how === '一括') return [{ d, a }];
  const y = Number(d.slice(0, 4)), m0 = Number(d.slice(5, 7)) - 1, day0 = Number(d.slice(8, 10));
  const months = how === '年' ? 12 : 1, out = [];
  for (let i = 0; i < months; i++) {
    const first = new Date(y, m0 + i, 1), last = new Date(y, m0 + i + 1, 0).getDate();
    const from = i === 0 ? day0 : 1, n = last - from + 1;
    for (let k = from; k <= last; k++) out.push({ d: ym_(first) + '-' + String(k).padStart(2, '0'), a: a / months / n });
  }
  return out;
}

// ---------- 小道具 ----------
function ym_(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); }
function readRows_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}
function fmt_(d) {
  return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d).slice(0, 10);
}
