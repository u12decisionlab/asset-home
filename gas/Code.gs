/**
 * 夫婦の資産管理（asset-home）— Apps Script バックエンド v3
 * 単独のApps Scriptプロジェクトとして置き、SHEET_ID のスプレッドシート（app_* シート）を読み書きする。
 *
 * 初回だけ：エディタで setup() を実行 → シート作成と接続キー発行（実行ログに1回だけ表示）。
 * 接続キーは「プロジェクトの設定 → スクリプト プロパティ → ACCESS_KEY」にだけ保存する。
 *
 * API（asset-home の画面と互換）
 *   POST {action:'load', key}                         → {ok, cash, holdings, snapshots, assumptions, revision}
 *   GET  ?key=…                                      → 同上（旧版の画面用。新しい画面はPOSTを使う）
 *   POST {action:'saveCash', key, items:[…]}
 *   POST {action:'saveHoldings', key, items:[…]}
 *   POST {action:'saveSnapshot', key, doc:{id:'YYYY-MM', cash, invest}}
 *   POST {action:'saveAssumptions', key, data:{…}}   （任意のキーをそのまま保存。オブジェクトはJSONで保存）
 *   失敗時は {ok:false, code, error}
 */

const APP = 'asset-home';
const VERSION = '3.1.0';
// データ用スプレッドシート（suns.s.n.13.4869 所有「ふたりの資産ノート データ」）。IDは秘密情報ではない
const SHEET_ID = '12VXbsiTzNypDLLbg52dKlStbvWRUjY8c6Z8NuhwzE3k';
const SHEETS = {
  app_cash: ['owner', 'label', 'value', 'extra'],
  app_holdings: ['id', 'name', 'category', 'code', 'value', 'cost', 'asOf', 'extra'],
  app_snapshots: ['id', 'date', 'cash', 'invest', 'updatedAt', 'cost'],
  app_assumptions: ['key', 'value'],
  app_history: ['time', 'action', 'revision', 'before'],
};
const TEXT_COLS = { app_cash: [1, 2, 4], app_holdings: [1, 2, 3, 4, 7, 8], app_snapshots: [1, 2, 5], app_assumptions: [1, 2] };
const DEFAULT_CASH = [['夫', '銀行'], ['妻', '銀行'], ['妻', '現金'], ['共通', '証券口座キャッシュ']];
const MAX_FAILS = 10;          // 10分間にキー違いがこの回数に達したら一時ロック
const FAIL_WINDOW_SEC = 600;

function book() { return SpreadsheetApp.openById(SHEET_ID); }

/* ---------- 初期設定（エディタから実行。何度実行しても既存データは消さない） ---------- */
function setup() {
  const ss = book();
  ss.setSpreadsheetTimeZone('Asia/Tokyo');
  Object.keys(SHEETS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  if (ss.getSheetByName('app_cash').getLastRow() === 1) {
    writeRows('app_cash', DEFAULT_CASH.map(function (r) { return [r[0], r[1], 0, '']; }));
  }
  if (ss.getSheetByName('app_assumptions').getLastRow() === 1) {
    const month = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM');
    const d = {
      husbandIncome: 0, wifeIncome: 0, bonus: 0, bonusMonths: '7,12', monthlyExpense: 0,
      fixedSP500: 0, fixedNASDAQ: 0, cashCap: 3000000, returnRate: 0.05, cashRate: 0.002,
      goal: 10000000, goalYears: 10, dipAmount: 0, dipEveryYears: 5, startDate: month + '-01',
    };
    writeRows('app_assumptions', Object.keys(d).map(function (k) { return [k, encodeValue(d[k])]; }));
  }
  // 試作版(v2)で作ったシートは、まだ一度も保存されていなければ片付ける（データ保護のため保存済みなら残す）
  if (PropertiesService.getScriptProperties().getProperty('REVISION') === '1') {
    ['cash', 'holdings', 'snapshots', 'assumptions', 'history'].forEach(function (n) {
      const sh = ss.getSheetByName(n);
      if (sh && ss.getSheets().length > 1) ss.deleteSheet(sh);
    });
  }
  // 新規作成時の空シート（シート1）だけを片付ける
  ss.getSheets().forEach(function (sh) {
    if (!SHEETS[sh.getName()] && sh.getLastRow() === 0 && sh.getLastColumn() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ACCESS_KEY')) {
    const key = Utilities.getUuid().replace(/-/g, '').slice(0, 24);
    props.setProperty('ACCESS_KEY', key);
    Logger.log('接続キーを発行しました（このログ以外には表示しません）: ' + key);
  } else {
    Logger.log('接続キーは発行済みです。確認は「プロジェクトの設定 → スクリプト プロパティ」。');
  }
  if (!props.getProperty('REVISION')) props.setProperty('REVISION', '1');
}

/** キーを作り直したいときだけ実行（旧キーは即無効。全端末で再入力が必要） */
function rotateKey() {
  PropertiesService.getScriptProperties().deleteProperty('ACCESS_KEY');
  setup();
}

/* ---------- Web API ---------- */
function doGet(e) {
  const key = e && e.parameter && e.parameter.key;
  if (!key) return json({ ok: true, app: APP, version: VERSION, message: '稼働中' });
  return handle({ action: 'load', key: key });
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return fail('BAD_REQUEST', 'リクエストの形式が不正です');
  }
  return handle(body);
}

function handle(body) {
  try {
    const denied = checkKey(body.key);
    if (denied) return denied;
    switch (body.action) {
      case 'load': return json(Object.assign({ ok: true }, readAll()));
      case 'saveCash': return withLock(function () { return saveCash(body); });
      case 'saveHoldings': return withLock(function () { return saveHoldings(body); });
      case 'saveSnapshot': return withLock(function () { return saveSnapshot(body); });
      case 'saveAssumptions': return withLock(function () { return saveAssumptions(body); });
      default: return fail('BAD_REQUEST', '不明な操作です: ' + body.action);
    }
  } catch (err) {
    console.error(err);
    return fail(err.code || 'SERVER', err.code ? err.message : 'サーバー側でエラーが発生しました: ' + err.message);
  }
}

function checkKey(key) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_FAILS) return fail('LOCKED', 'キーの入力ミスが続いたため10分間ロック中です');
  const expected = PropertiesService.getScriptProperties().getProperty('ACCESS_KEY');
  if (!expected) return fail('NOT_SETUP', 'サーバーの初期設定（setup）が未実行です');
  if (typeof key !== 'string' || !safeEqual(key, expected)) {
    cache.put('fails', String(fails + 1), FAIL_WINDOW_SEC);
    return fail('UNAUTHORIZED', 'アクセスキーが違います');
  }
  return null;
}

function safeEqual(a, b) {
  if (a.length !== b.length) return false;
  let r = 0;
  for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail('BUSY', 'ほかの保存処理中です。少し待ってから再度保存してください');
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- 読み込み ---------- */
function readAll() {
  const ss = book();
  Object.keys(TEXT_COLS).forEach(function (n) {
    if (!ss.getSheetByName(n)) throw codeError('NOT_SETUP', 'シート「' + n + '」がありません。setup() を実行してください');
  });
  const assumptions = {};
  rows('app_assumptions').forEach(function (r) { if (r.key) assumptions[r.key] = decodeValue(r.value); });
  return {
    revision: Number(PropertiesService.getScriptProperties().getProperty('REVISION') || 1),
    cash: rows('app_cash').filter(function (r) { return r.owner !== '' || r.label !== ''; }).map(withExtra),
    holdings: rows('app_holdings').filter(function (r) { return r.id !== ''; }).map(withExtra),
    snapshots: rows('app_snapshots').filter(function (r) { return r.id !== ''; }).map(function (r) {
      const o = { id: month(r.id), date: month(r.date || r.id) + '-01', cash: Number(r.cash) || 0, invest: Number(r.invest) || 0 };
      if (r.cost !== '' && r.cost !== undefined && isFinite(Number(r.cost))) o.cost = Number(r.cost); // 投資の取得額合計（貯蓄実績の計算用）
      return o;
    }),
    assumptions: assumptions,
  };
}

/** 列が増えたときに見出しを補う（既存データはそのまま） */
function ensureHeader(name) {
  const sh = book().getSheetByName(name), want = SHEETS[name];
  const have = sh.getRange(1, 1, 1, want.length).getValues()[0];
  if (want.some(function (h, i) { return have[i] !== h; })) sh.getRange(1, 1, 1, want.length).setValues([want]).setFontWeight('bold');
}

function rows(name) {
  if (name === 'app_snapshots') ensureHeader(name);
  const values = book().getSheetByName(name).getDataRange().getValues();
  const head = values.shift();
  return values.map(function (v) {
    const o = {};
    head.forEach(function (h, i) { o[h] = v[i] instanceof Date ? Utilities.formatDate(v[i], 'Asia/Tokyo', 'yyyy-MM-dd') : v[i]; });
    return o;
  });
}

/** extra 列（JSON）に入れた追加項目を展開する。数値列は数値に戻す */
function withExtra(r) {
  let o = {};
  if (r.extra) { try { o = JSON.parse(r.extra); } catch (e) { o = {}; } }
  Object.keys(r).forEach(function (k) { if (k !== 'extra' && r[k] !== '') o[k] = r[k]; });
  ['value', 'cost'].forEach(function (k) { if (k in o) o[k] = Number(o[k]) || 0; });
  return o;
}

function month(v) { return String(v).slice(0, 7); }

/* ---------- 保存 ---------- */
function saveCash(body) {
  checkRevision(body.baseRevision);
  const items = list(body.items);
  const out = items.map(function (x) {
    return [str(x.owner, 40), str(x.label, 80), amount(x.value, '現金'), extra(x, SHEETS.app_cash)];
  });
  backup('saveCash');
  writeRows('app_cash', out);
  return done();
}

function saveHoldings(body) {
  checkRevision(body.baseRevision);
  const out = list(body.items).map(function (x) {
    return [str(x.id, 80) || 'h_' + Utilities.getUuid(), str(x.name, 150), str(x.category, 80), str(x.code, 40),
      amount(x.value, '評価額'), amount(x.cost, '取得金額'), month(x.asOf || ''), extra(x, SHEETS.app_holdings)];
  });
  backup('saveHoldings');
  writeRows('app_holdings', out);
  return done();
}

function saveSnapshot(body) {
  checkRevision(body.baseRevision);
  const d = body.doc || {};
  const id = month(d.id || d.date || '');
  if (!/^\d{4}-\d{2}$/.test(id)) throw codeError('BAD_REQUEST', '月の形式が不正です');
  const cash = amount(d.cash, '現金合計'), invest = amount(d.invest, '投資合計');
  const cost = (d.cost === undefined || d.cost === null || d.cost === '') ? '' : amount(d.cost, '取得額合計');
  backup('saveSnapshot');
  const snaps = rows('app_snapshots').filter(function (r) { return r.id !== '' && month(r.id) !== id; })
    .map(function (r) { return [month(r.id), month(r.date || r.id) + '-01', Number(r.cash) || 0, Number(r.invest) || 0, String(r.updatedAt || ''), r.cost === undefined ? '' : r.cost]; });
  snaps.push([id, id + '-01', cash, invest, new Date().toISOString(), cost]);
  snaps.sort(function (a, b) { return a[0] < b[0] ? -1 : 1; });
  writeRows('app_snapshots', snaps);
  return done();
}

function saveAssumptions(body) {
  checkRevision(body.baseRevision);
  const d = body.data;
  if (!d || typeof d !== 'object' || Array.isArray(d)) throw codeError('BAD_REQUEST', '設定の形式が不正です');
  const current = {};
  rows('app_assumptions').forEach(function (r) { if (r.key) current[r.key] = r.value; });
  const merged = Object.assign({}, current);
  Object.keys(d).forEach(function (k) {
    if (!/^[A-Za-z0-9_]{1,60}$/.test(k)) throw codeError('BAD_REQUEST', '設定名が不正です: ' + k);
    merged[k] = encodeValue(d[k]);
  });
  if (!merged.startDate) merged.startDate = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-01');
  backup('saveAssumptions');
  writeRows('app_assumptions', Object.keys(merged).map(function (k) { return [k, String(merged[k])]; }));
  return done();
}

function checkRevision(base) {
  if (base === undefined || base === null) return; // 版番号を送らない画面（旧版）は検査しない
  const now = Number(PropertiesService.getScriptProperties().getProperty('REVISION') || 1);
  if (Number(base) !== now) throw codeError('CONFLICT', 'ほかの端末で更新されています。「更新」してからやり直してください');
}

function done() {
  const p = PropertiesService.getScriptProperties();
  const next = Number(p.getProperty('REVISION') || 1) + 1;
  p.setProperty('REVISION', String(next));
  return json({ ok: true, revision: next });
}

/** 上書き前の内容を app_history に残す（直近300件） */
function backup(action) {
  const sh = book().getSheetByName('app_history');
  const before = JSON.stringify(readAll());
  sh.appendRow([new Date(), action, Number(PropertiesService.getScriptProperties().getProperty('REVISION') || 1),
    before.length > 49000 ? before.slice(0, 49000) + '…(省略)' : before]);
  const extraRows = sh.getLastRow() - 1 - 300;
  if (extraRows > 0) sh.deleteRows(2, extraRows);
}

function writeRows(name, values) {
  const sh = book().getSheetByName(name);
  const width = SHEETS[name].length;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, width).clearContent();
  if (!values.length) return;
  // 月(YYYY-MM)・コード・ボーナス月(7,12)などが日付や数値に自動変換されないよう、文字列の列はテキスト書式にする
  (TEXT_COLS[name] || []).forEach(function (c) { sh.getRange(2, c, values.length, 1).setNumberFormat('@'); });
  sh.getRange(2, 1, values.length, width).setValues(values);
}

/* ---------- 小道具 ---------- */
function list(v) { if (!Array.isArray(v)) throw codeError('BAD_REQUEST', '一覧の形式が不正です'); return v; }
function str(v, max) { return String(v == null ? '' : v).trim().slice(0, max); }
function amount(v, label) {
  const n = Number(v);
  if (!isFinite(n) || n < 0) throw codeError('BAD_REQUEST', label + 'の金額が不正です');
  return n;
}
function extra(x, cols) {
  const o = {};
  Object.keys(x || {}).forEach(function (k) { if (cols.indexOf(k) < 0) o[k] = x[k]; });
  const s = JSON.stringify(o);
  return s === '{}' ? '' : s.slice(0, 20000);
}
function encodeValue(v) { return (v !== null && typeof v === 'object') ? JSON.stringify(v) : String(v == null ? '' : v); }
// JSON文字列は文字列のまま返す（画面側が自分で JSON.parse する項目がある：ocrCodeMap など）
function decodeValue(v) {
  const s = String(v);
  if (s !== '' && /^-?\d+(\.\d+)?(e-?\d+)?$/i.test(s)) return Number(s);
  return s;
}
function codeError(code, message) { const e = new Error(message); e.code = code; return e; }
function fail(code, message) { return json({ ok: false, code: code, error: message }); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
