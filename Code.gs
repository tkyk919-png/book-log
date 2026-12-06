/**
 * 読書管理アプリ（サーバー側 / Google Apps Script）
 *
 * このスクリプトは Googleスプレッドシートに紐づけて使います。
 * データはスプレッドシートの「読んだ本」「読みたい本」シートに保存され、
 * スマホ・パソコンのどちらから開いても同じ内容が表示されます。
 * 設定手順は README.md を参照してください。
 */

const SHEETS = {
  read: {
    name: '読んだ本',
    cols: [
      ['id', 'ID'], ['added', '登録日時'], ['isbn', 'ISBN'], ['title', '書名'], ['author', '著者'],
      ['publisher', '出版社'], ['genre', 'ジャンル'], ['format', '形態'], ['dateRead', '読了日'],
      ['rating', '評価'], ['memo', '感想・メモ'], ['cover', '表紙画像URL'],
    ],
  },
  wish: {
    name: '読みたい本',
    cols: [
      ['id', 'ID'], ['added', '登録日時'], ['isbn', 'ISBN'], ['title', '書名'], ['author', '著者'],
      ['publisher', '出版社'], ['genre', 'ジャンル'], ['priority', '優先度'], ['price', '価格'],
      ['shop', '購入先'], ['source', 'きっかけ'], ['url', 'URL'], ['purchased', '購入済み'],
      ['memo', 'メモ'], ['cover', '表紙画像URL'],
    ],
  },
};
const NUMERIC = ['rating', 'priority', 'price'];

/* ---------- 合言葉の発行（最初に一度だけ実行） ----------
 * Apps Script の画面上部で関数「setupKey」を選んで「実行」すると、
 * 合言葉が作られ、実行ログとスプレッドシートの「同期設定」シートに表示されます。 */
function setupKey() {
  const key = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  PropertiesService.getScriptProperties().setProperty('ACCESS_KEY', key);
  const ss = ss_();
  const sh = ss.getSheetByName('同期設定') || ss.insertSheet('同期設定');
  sh.clear();
  sh.getRange(1, 1, 3, 2).setValues([
    ['合言葉', key],
    ['ウェブアプリのURL', '「デプロイ」→「デプロイを管理」で表示される URL（…/exec）'],
    ['注意', '合言葉を知っている人はデータを読み書きできます。他人に教えないでください。'],
  ]);
  Logger.log('合言葉: ' + key);
  return key;
}

/* ---------- Web アプリの入口 ---------- */
function doGet() {
  try {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('読書管理')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (e) {
    return ContentService.createTextOutput('読書管理：同期用サーバーは動作しています。アプリの「同期設定」にこのURLと合言葉を入力してください。');
  }
}

/** 公開ページ（GitHub Pages など）からの呼び出し口。合言葉が一致した場合のみ応答する。 */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('ACCESS_KEY');
    if (!key) throw new Error('合言葉が未設定です（setupKey を実行してください）');
    if (req.key !== key) throw new Error('合言葉が違います');
    const fns = { getAll: getAll, saveItem: saveItem, removeItem: removeItem,
                  moveToRead: moveToRead, importAll: importAll, lookupIsbn: lookupIsbn };
    if (!fns[req.fn]) throw new Error('不正な呼び出し');
    out = { ok: true, result: fns[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- シート操作 ---------- */
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(list) {
  const def = SHEETS[list];
  if (!def) throw new Error('不正なリスト: ' + list);
  const ss = ss_();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, sh.getMaxRows(), def.cols.length).setNumberFormat('@'); // 日付等の自動変換を防ぐ
    sh.getRange(1, 1, 1, def.cols.length).setValues([def.cols.map(c => c[1])])
      .setFontWeight('bold').setBackground('#2A2520').setFontColor('#F1EDE4');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** 見出し行（日本語）から、各項目が何列目かを調べる。列を並べ替えても動くように。 */
function colMap_(sh, list) {
  const def = SHEETS[list];
  const header = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0];
  const map = {};
  def.cols.forEach(([key, label]) => {
    let i = header.indexOf(label);
    if (i < 0) { // 見出しが無ければ末尾に追加
      i = header.length;
      header.push(label);
      sh.getRange(1, i + 1).setValue(label).setFontWeight('bold');
      sh.getRange(2, i + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    }
    map[key] = i;
  });
  return { map, width: header.length };
}

function readList_(list) {
  const sh = sheet_(list);
  const { map } = colMap_(sh, list);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const rows = sh.getRange(2, 1, n, sh.getLastColumn()).getDisplayValues();
  return rows.filter(r => r[map.id]).map(r => {
    const o = {};
    Object.keys(map).forEach(k => {
      let v = r[map[k]];
      if (NUMERIC.indexOf(k) >= 0) v = v === '' ? '' : Number(v);
      if (k === 'purchased') v = v === 'TRUE' || v === 'true' || v === '済';
      o[k] = v;
    });
    return o;
  });
}

function findRow_(sh, map, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, map.id + 1, n, 1).getDisplayValues().map(r => r[0]);
  const i = ids.indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}

function toRow_(item, map, width, current) {
  const row = current ? current.slice() : new Array(width).fill('');
  while (row.length < width) row.push('');
  Object.keys(map).forEach(k => {
    if (item[k] === undefined) return;
    let v = item[k];
    if (k === 'purchased') v = v ? '済' : '';
    row[map[k]] = v === null ? '' : String(v);
  });
  return row;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- 画面から呼ばれる関数 ---------- */
function getAll() {
  return { read: readList_('read'), wish: readList_('wish'), sheetUrl: ss_().getUrl() };
}

function saveItem(list, item) {
  return withLock_(() => {
    const sh = sheet_(list);
    const { map, width } = colMap_(sh, list);
    const r = findRow_(sh, map, item.id);
    if (r > 0) {
      const cur = sh.getRange(r, 1, 1, width).getDisplayValues()[0];
      sh.getRange(r, 1, 1, width).setNumberFormat('@').setValues([toRow_(item, map, width, cur)]);
    } else {
      sh.getRange(sh.getLastRow() + 1, 1, 1, width).setNumberFormat('@').setValues([toRow_(item, map, width)]);
    }
    return true;
  });
}

function removeItem(list, id) {
  return withLock_(() => {
    const sh = sheet_(list);
    const { map } = colMap_(sh, list);
    const r = findRow_(sh, map, id);
    if (r > 0) sh.deleteRow(r);
    return true;
  });
}

/** 「読みたい本」→「読んだ本」へ移動 */
function moveToRead(wishId, item) {
  saveItem('read', item);
  removeItem('wish', wishId);
  return true;
}

/** バックアップ(JSON)の取り込み。既に同じIDがあるものは飛ばす（追加のみ）。 */
function importAll(data) {
  return withLock_(() => {
    let added = 0;
    ['read', 'wish'].forEach(list => {
      const items = (data && data[list]) || [];
      if (!items.length) return;
      const sh = sheet_(list);
      const { map, width } = colMap_(sh, list);
      const n = sh.getLastRow() - 1;
      const ids = n > 0 ? sh.getRange(2, map.id + 1, n, 1).getDisplayValues().map(r => r[0]) : [];
      const rows = items.filter(it => it.id && ids.indexOf(String(it.id)) < 0).map(it => toRow_(it, map, width));
      if (rows.length) {
        sh.getRange(sh.getLastRow() + 1, 1, rows.length, width).setNumberFormat('@').setValues(rows);
        added += rows.length;
      }
    });
    return added;
  });
}

/* ---------- ISBN から書誌情報を取得 ---------- */
function lookupIsbn(isbn) {
  isbn = String(isbn || '').replace(/[^0-9X]/gi, '');
  if (!isbn) return null;
  return fromOpenBD_(isbn) || fromNDL_(isbn) || fromGoogle_(isbn);
}

function fetchText_(url) {
  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    return res.getResponseCode() === 200 ? res.getContentText('UTF-8') : null;
  } catch (e) { return null; }
}

function cleanAuthor_(s) {
  return String(s || '')
    .replace(/[／/](著|編|訳|作|文|絵|画|監修|編著|著者|翻訳|原作)/g, '')
    .replace(/\s+(著|編|訳|作|監修|編著)(?=\s|$|,|、)/g, '')
    .replace(/\s+/g, ' ').trim();
}

function fromOpenBD_(isbn) {
  const t = fetchText_('https://api.openbd.jp/v1/get?isbn=' + isbn);
  if (!t) return null;
  try {
    const b = JSON.parse(t)[0];
    if (!b || !b.summary || !b.summary.title) return null;
    let price = '';
    try { price = Number(b.onix.ProductSupply.SupplyDetail.Price[0].PriceAmount) || ''; } catch (e) { /* なし */ }
    return {
      isbn: isbn, title: b.summary.title, author: cleanAuthor_(b.summary.author),
      publisher: b.summary.publisher || '', price: price,
      cover: b.summary.cover || 'https://ndlsearch.ndl.go.jp/thumbnail/' + isbn + '.jpg', source: 'openBD',
    };
  } catch (e) { return null; }
}

function fromNDL_(isbn) {
  const t = fetchText_('https://ndlsearch.ndl.go.jp/api/opensearch?isbn=' + isbn);
  if (!t) return null;
  try {
    const dc = XmlService.getNamespace('dc', 'http://purl.org/dc/elements/1.1/');
    const ch = XmlService.parse(t).getRootElement().getChild('channel');
    const item = ch && ch.getChild('item');
    if (!item) return null;
    return {
      isbn: isbn, title: item.getChildText('title') || item.getChildText('title', dc) || '',
      author: cleanAuthor_(item.getChildText('author') || item.getChildText('creator', dc)),
      publisher: item.getChildText('publisher', dc) || '', price: '',
      cover: 'https://ndlsearch.ndl.go.jp/thumbnail/' + isbn + '.jpg', source: '国立国会図書館',
    };
  } catch (e) { return null; }
}

function fromGoogle_(isbn) {
  const t = fetchText_('https://www.googleapis.com/books/v1/volumes?q=isbn:' + isbn);
  if (!t) return null;
  try {
    const v = (JSON.parse(t).items || [])[0];
    if (!v) return null;
    const info = v.volumeInfo;
    return {
      isbn: isbn, title: info.title + (info.subtitle ? ' ' + info.subtitle : ''),
      author: (info.authors || []).join('、'), publisher: info.publisher || '', price: '',
      cover: ((info.imageLinks || {}).thumbnail || '').replace(/^http:/, 'https:'), source: 'Google Books',
    };
  } catch (e) { return null; }
}
