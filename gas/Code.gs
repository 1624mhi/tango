// 単語帳 サーバー側(Googleスプレッドシートに付けるApps Script)
// データの本体はこのスプレッドシート。画面(app/)はここを読み書きするだけ。
// 家計簿と同じ作り: 合言葉つきのAPIだけを外に出し、合言葉はシートに書かずスクリプトのプロパティにしまう。

const SHEET_WORD = '単語', SHEET_REC = '記録', SHEET_SET = '設定';
const WORD_HEADERS = ['ID', '番号', '単語', '発音', '品詞', '意味', '例文', '例文の訳', 'メモ', '要確認', '取り込み', '順', '削除', '更新'];
const REC_HEADERS = ['ID', '向き', '段階', '次に出す日', '今日まちがえた回数', '最後に答えた日', '初めて覚えた日', '更新'];
const DEFAULT_SETTINGS = [
  ['1日の新しい単語', 100, '復習はこの数とは別に出る'],
  ['追加ぶん', '', 'アプリが使う欄。さわらない'],
  ['APIのURL', '', '「アクセスできるユーザー: 全員」のデプロイのURL(/exec で終わる)'],
  ['画面のURL', '', '単語帳の画面のURL。入れておくと「スマホ・PCをつなぐ」で1タップでつなぐリンクが出る'],
];

function doGet() { return ContentService.createTextOutput('単語帳のデータ置き場です。画面は別のURLで開いてください。'); }

function doPost(e) {
  let out;
  try {
    const b = JSON.parse(e.postData.contents);
    const fns = { load: load, sync: sync };
    if (!b.key || b.key !== apiKey_()) throw new Error('合言葉が違います');
    if (!Object.prototype.hasOwnProperty.call(fns, b.fn)) throw new Error('使えない操作です');
    out = { ok: true, result: fns[b.fn].apply(null, b.args || []) };
  } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function props_() { return PropertiesService.getScriptProperties(); }
function apiKey_() {
  let k = props_().getProperty('API_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 20); props_().setProperty('API_KEY', k); }
  return k;
}

// ---- シートの読み書き。全部文字列の書式にして、単語が日付や数式に変わらないようにする ----
function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function rows_(sh, n) {
  const last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, n).getValues() : [];
}
const safe_ = v => /^[=+\-@']/.test(String(v)) ? "'" + v : String(v === null || v === undefined ? '' : v);
const text_ = v => String(v).replace(/^'(?=[=+\-@'])/, '');
const tz_ = () => SpreadsheetApp.getActive().getSpreadsheetTimeZone();
const day_ = v => v instanceof Date ? Utilities.formatDate(v, tz_(), 'yyyy-MM-dd') : String(v);

function rowToWord_(r) {
  return { id: String(r[0]), no: Number(r[1]) || null, en: text_(r[2]), pron: text_(r[3]), pos: text_(r[4]), ja: text_(r[5]),
    ex: text_(r[6]), exja: text_(r[7]), note: text_(r[8]), unsure: r[9] !== '', at: Number(r[10]) || 0, i: Number(r[11]) || 0,
    del: r[12] !== '', u: Number(r[13]) || 0 };
}
function wordToRow_(w) {
  return [w.id, w.no || '', w.en, w.pron, w.pos, w.ja, w.ex, w.exja, w.note, w.unsure ? '要確認' : '', w.at || 0, w.i || 0, w.del ? '削除' : '', w.u || 0].map(safe_);
}
// 次に出す日が空の行は「1つ戻す」で取り消された記録
function rowToRec_(r) {
  return { id: String(r[0]), k: r[1] === '意味→英' ? 'b' : 'f', l: Number(r[2]) || 0, d: day_(r[3]), m: Number(r[4]) || 0, t: day_(r[5]), n: day_(r[6]), u: Number(r[7]) || 0 };
}
function recToRow_(p) {
  return [p.id, p.k === 'b' ? '意味→英' : '英→意味', p.d ? p.l : '', p.d, p.d ? p.m : '', p.d ? p.t : '', p.d ? p.n : '', p.u || 0].map(safe_);
}

// 同じものは更新時刻が新しいほうを残す。変わった範囲だけを1回で書く
function upsert_(sh, headers, items, keyOfRow, keyOfItem, toRow) {
  if (!items || !items.length) return;
  const n = headers.length, rows = rows_(sh, n), at = {}, uCol = n - 1;
  rows.forEach((r, i) => { at[keyOfRow(r)] = i; });
  let lo = Infinity, hi = -1;
  items.forEach(it => {
    const k = keyOfItem(it);
    let i = at[k];
    if (i === undefined) { i = at[k] = rows.length; rows.push(null); }
    else if ((Number(rows[i][uCol]) || 0) > (it.u || 0)) return;
    rows[i] = toRow(it); lo = Math.min(lo, i); hi = Math.max(hi, i);
  });
  if (hi < 0) return;
  const block = rows.slice(lo, hi + 1).map(r => r.map(v => v instanceof Date ? day_(v) : safe_(text_(v))));
  sh.getRange(lo + 2, 1, block.length, n).setNumberFormat('@').setValues(block);
}

// ---- 画面から呼ばれる ----
function load() {
  const set = settings_();
  let extra = {};
  try { extra = JSON.parse(set['追加ぶん'] || '{}'); } catch (e) { }
  return {
    words: rows_(sheet_(SHEET_WORD, WORD_HEADERS), WORD_HEADERS.length).filter(r => r[0] !== '' && r[2] !== '').map(rowToWord_),
    recs: rows_(sheet_(SHEET_REC, REC_HEADERS), REC_HEADERS.length).filter(r => r[0] !== '').map(rowToRec_),
    set: { perDay: Number(set['1日の新しい単語']) || 100, extra: extra },
  };
}
function sync(q) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    upsert_(sheet_(SHEET_WORD, WORD_HEADERS), WORD_HEADERS, q.words, r => String(r[0]), w => w.id, wordToRow_);
    upsert_(sheet_(SHEET_REC, REC_HEADERS), REC_HEADERS, q.recs, r => r[0] + '|' + (r[1] === '意味→英' ? 'b' : 'f'), p => p.id + '|' + p.k, recToRow_);
    if (q.set) {
      if (q.set.perDay) putSetting_('1日の新しい単語', q.set.perDay);
      if (q.set.extra) putSetting_('追加ぶん', JSON.stringify(q.set.extra));
    }
    SpreadsheetApp.flush();
    return true;
  } finally { lock.releaseLock(); }
}

// ---- 設定 ----
function settings_() {
  const s = {};
  rows_(sheet_(SHEET_SET, ['項目', '値', '説明']), 2).forEach(r => { if (r[0] !== '') s[String(r[0])] = r[1]; });
  return s;
}
function putSetting_(name, v) {
  const sh = sheet_(SHEET_SET, ['項目', '値', '説明']);
  const i = rows_(sh, 1).findIndex(r => r[0] === name);
  if (i < 0) sh.appendRow([name, v, '']); else sh.getRange(i + 2, 2).setValue(v);
}

// ---- スプレッドシートのメニュー ----
function onOpen() {
  SpreadsheetApp.getUi().createMenu('単語帳')
    .addItem('1. 最初の準備', 'setup')
    .addItem('2. スマホ・PCをつなぐ(URLと合言葉)', 'showConnectInfo_')
    .addToUi();
}
// 何度実行しても既存のデータは消さない
function setup() {
  sheet_(SHEET_WORD, WORD_HEADERS); sheet_(SHEET_REC, REC_HEADERS);
  const have = settings_(), sh = sheet_(SHEET_SET, ['項目', '値', '説明']);
  DEFAULT_SETTINGS.filter(r => !(r[0] in have)).forEach(r => sh.appendRow(r));
  apiKey_();
  const ss = SpreadsheetApp.getActive();
  ['シート1', 'Sheet1'].forEach(n => { const s = ss.getSheetByName(n); if (s && s.getLastRow() === 0) ss.deleteSheet(s); });
}
function showConnectInfo_() {
  const h = s => String(s).replace(/[&<>"]/g, c => '&#' + c.charCodeAt(0) + ';');
  const s = settings_(), url = String(s['APIのURL'] || ScriptApp.getService().getUrl() || '(まだデプロイされていません)'), key = apiKey_(), page = String(s['画面のURL'] || '');
  const link = page ? page.replace(/#.*$/, '') + '#url=' + encodeURIComponent(url) + '&key=' + encodeURIComponent(key) : '';
  const box = (t, v) => '<p><b>' + t + '</b><br><textarea readonly style="width:100%;height:60px" onclick="this.select()">' + h(v) + '</textarea></p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput('<div style="font:14px sans-serif;line-height:1.6"><p>単語帳の画面を初めて開いたときに、下の2つを貼ってください。</p>' +
    box('URL', url) + box('合言葉', key) + (link ? box('1タップでつなぐリンク(自分のスマホで開く)', link) : '') +
    '<p style="color:#888">合言葉とリンクは人に見せないでください。URLの最後が /exec になっていればOKです。</p></div>').setWidth(460).setHeight(link ? 470 : 370), 'スマホ・PCをつなぐ');
}
