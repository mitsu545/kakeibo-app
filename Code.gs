// ===== 家計簿（スプシ＋GAS） =====
// シート名と列の並び（AIで分析しやすいよう、1行=1件のシンプルな表）
const SH = { REC: '記録', CAT: 'カテゴリ', FIX: '固定費', SET: '設定' };
const SET_FIXED = '月の予算（固定費をのぞく）', SET_RATE = '予算の割合（先月の収入の%）';
const REC_HEAD = ['日付', '種類', 'カテゴリ', '内訳', '金額', 'メモ', '入力元', '計上'];
const ALLOC = ['一括', '月', '年']; // 計上のしかた（その日に全額／月で等分／年で等分）
const ALLOC_TYPES = ['支出', '振替']; // 計上のしかたを選べる種類（収入はいつも一括）
const TZ = 'Asia/Tokyo';

// ---------- 初回だけ実行：シート作成＋月初トリガー登録 ----------
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  makeSheet_(ss, SH.REC, REC_HEAD, []);
  // アイコンは絵文字を1つ。同じカテゴリの行のうち、最初に書いたものを使う（空欄なら名前の1文字目）
  makeSheet_(ss, SH.CAT, ['種類', 'カテゴリ', '内訳', 'アイコン'], CAT_DEFAULT_);
  makeSheet_(ss, SH.FIX, ['名前', '種類', 'カテゴリ', '内訳', '金額', '有効(TRUE/FALSE)'], [
    ['家賃', '支出', '住まい', '家賃', 0, false],
    ['携帯', '支出', '通信', '携帯', 0, false],
  ]);
  makeSheet_(ss, SH.SET, ['項目', '値'], [
    [SET_FIXED, 50000], // 先月の収入がないときに使う
    [SET_RATE, ''],                          // 空欄なら上の決まった額を使う
  ]);

  // 月初トリガー（重複登録しない）
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'addFixedCosts')) {
    ScriptApp.newTrigger('addFixedCosts').timeBased().onMonthDay(1).atHour(5).create();
  }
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
function addFixedCosts() {
  const ss = SpreadsheetApp.getActive();
  const month = fmt_(new Date()).slice(0, 7);
  const first = month + '-01';
  // 今月すでに入っている固定費の名前（メモ列に名前を入れている）
  const done = new Set(readRows_(SH.REC)
    .filter(r => r[6] === '固定費' && fmt_(r[0]).startsWith(month)).map(r => r[5]));
  const add = readRows_(SH.FIX)
    .filter(r => r[0] && r[5] === true && !done.has(r[0]))
    .map(r => [first, r[1], r[2], r[3], Number(r[4]), r[0], '固定費', '一括']);
  if (add.length) {
    const sh = ss.getSheetByName(SH.REC);
    sh.getRange(sh.getLastRow() + 1, 1, add.length, REC_HEAD.length).setValues(add);
  }
}

// ---------- 受付係（GitHub Pages の画面からの注文を受ける） ----------
// 画面は GitHub Pages に置き、ここはデータのやりとりだけをする。
// ウェブアプリの URL が鍵になる（URL を人に見せない）。
function doGet() {
  return json_({ ok: true, message: 'OK: 家計簿の受付係は動いています' });
}

// 本文は {"action": "addRecord", "arg": {...}} の形
const API_ = { getData, addRecord, updateRecord, deleteRecord, saveCategory, deleteCategory, saveFixed, deleteFixed };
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
  return { cats, icons, recent, fixed, spread, summary: summary_(recs), monthRecs, review: review_(recs) };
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

// ---------- 「使えるお金」の計算 ----------
// 考え方：期間のはじめ時点の残り予算を、月末までの日数で割って「1日あたり」を出し、
//        期間の日数ぶんを掛ける。そこから期間中に使った分を引く。
function summary_(recs) {
  const now = new Date(fmt_(new Date()) + 'T00:00:00');
  const budget = budget_(recs, now);
  const mStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const mEnd = new Date(now.getFullYear(), now.getMonth() + 1, 0);
  const wStart = new Date(now); wStart.setDate(now.getDate() - (now.getDay() + 6) % 7); // 月曜はじまり
  const wEnd = new Date(wStart); wEnd.setDate(wStart.getDate() + 6);
  const max = (a, b) => (a > b ? a : b), min = (a, b) => (a < b ? a : b);

  // 予算にふくめるのは「手入力の支出」だけ（固定費・収入・振替は除く）
  // 「月で等分」「年で等分」は、日ごとのかけらに分けてから数える
  const spent = [].concat(...recs.filter(r => r[1] === '支出' && r[6] !== '固定費').map(pieces_));
  const sum = (from, to) => spent.filter(x => x.d >= fmt_(from) && x.d <= fmt_(to)).reduce((s, x) => s + x.a, 0);
  const days = (a, b) => Math.round((b - a) / 86400000) + 1;
  const dayBefore = d => { const x = new Date(d); x.setDate(x.getDate() - 1); return x; };

  // 期間の「使った額」と「残り（使える額）」
  const canUse = (from, to) => {
    from = max(from, mStart); to = min(to, mEnd); // 月をまたぐ週は今月分だけ
    const before = budget - sum(mStart, dayBefore(from));
    // 使った額は「今日まで」。等分の明日以降の分は「予約ずみ」として残りから先に引く
    const used = sum(from, min(to, now)), rsv = to > now ? sum(new Date(now.getTime() + 86400000), to) : 0;
    return { used: Math.round(used), rsv: Math.round(rsv), left: Math.floor(before / days(from, mEnd) * days(from, to) - used - rsv) };
  };
  const m = canUse(mStart, mEnd), w = canUse(wStart, wEnd), t = canUse(now, now);
  // ペースの目安 ＝ 予算 × 今日までの日数 ÷ 今月の日数（今日までに使ってよい金額）
  const pace = Math.floor(budget * now.getDate() / mEnd.getDate());
  const wFrom = max(wStart, mStart), wTo = min(wEnd, mEnd);
  return {
    budget,
    month: m.left, week: w.left, today: t.left,
    usedMonth: m.used, usedWeek: w.used, usedToday: t.used,
    rsvMonth: m.rsv, rsvWeek: w.rsv, // 等分の明日以降の分（予約ずみ）
    pace,
    paceDiff: m.used - pace, // ＋なら使いすぎ
    paceRateMonth: pace / (budget || 1),              // 棒の上の目安の位置（0〜1）
    paceRateWeek: days(wFrom, now) / days(wFrom, wTo),
    signal: m.left < 0 ? 'red' : m.used > pace ? 'yellow' : 'green',
  };
}

// 予算 ＝ 先月の収入 × 割合（設定シート）。先月の収入がない・割合が空欄なら、決まった額を使う
function budget_(recs, now) {
  const set = name => { const r = readRows_(SH.SET).find(x => String(x[0]) === name); return r ? Number(r[1]) || 0 : 0; };
  const rate = set(SET_RATE);
  const lastYm = ym_(new Date(now.getFullYear(), now.getMonth() - 1, 1));
  const income = recs.filter(r => r[1] === '収入' && fmt_(r[0]).slice(0, 7) === lastYm).reduce((s, r) => s + (Number(r[4]) || 0), 0);
  return income > 0 && rate > 0 ? Math.floor(income * rate / 100) : set(SET_FIXED);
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
