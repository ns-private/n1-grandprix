/**
 * N1グランプリ 共有版 API (Google Apps Script)
 *
 * スプレッドシートの「データ」シートを、キーと値の保存場所として使う。
 * 画面 (GitHub Pages の shared/) からは POST で JSON を送る。
 *   { action: 'get',   since: <rev> }        → 変更があれば全データを返す
 *   { action: 'apply', ops: [{k, v} | {k, d:1}] } → 書き込み / 削除して全データを返す
 *
 * キーの形式 (値はすべて JSON 文字列)
 *   cfg:<項目>                          大会名・採点基準・審査員・参加者など
 *   st:<ステージ>:<項目>                 発表順・あみだくじ・結果発表の進み具合
 *   sc:<ステージ>:<参加者>:<審査員>:<採点項目>  点数
 *
 * このバージョンには審査員 PIN・管理者パスワードはありません。
 * Web アプリの URL を知っている人は誰でも読み書きできます。
 */

const DATA_SHEET = 'データ';
const REPORT_SHEET = '得点一覧';
const HEADERS = ['key', 'value', 'updatedAt'];
const KEY_RE = /^(cfg|st|sc):[A-Za-z0-9_.:-]{1,200}$/;
const MAX_VALUE = 45000;
const MAX_OPS = 3000;

// ============================================================
// スプレッドシートのメニュー
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('N1グランプリ')
    .addItem('初期設定 (シートを作成)', 'setup')
    .addItem('得点一覧シートを更新', 'buildReport')
    .addToUi();
}

function setup() {
  getSheet_();
}

// ============================================================
// Web アプリの入口
// ============================================================
function doPost(e) {
  let res;
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = ACTIONS[req.action];
    if (!fn) throw userError_('不明な操作です。');
    res = { ok: true, data: fn(req) };
  } catch (ex) {
    res = { ok: false, error: ex.userMessage || 'サーバーでエラーが発生しました: ' + (ex.message || ex) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

// ブラウザで URL を直接開いたときの動作確認用
function doGet() {
  return doPost({ postData: { contents: JSON.stringify({ action: 'get', since: -1 }) } });
}

const ACTIONS = {
  get: (req) => {
    const rev = getRev_();
    if (String(req.since) === String(rev)) return { rev: rev };
    return { rev: rev, kv: readKV_() };
  },

  apply: (req) => withLock_(() => {
    const ops = Array.isArray(req.ops) ? req.ops : [];
    if (ops.length > MAX_OPS) throw userError_('一度に送る変更が多すぎます。');
    const rows = readRows_();
    const now = new Date().toISOString();
    ops.forEach((op) => {
      const k = String(op && op.k);
      if (!KEY_RE.test(k)) throw userError_('不正なキーです: ' + k);
      if (op.d) {
        delete rows[k];
        return;
      }
      const v = String(op.v);
      if (v.length > MAX_VALUE) throw userError_('データが大きすぎます: ' + k);
      rows[k] = { v: v, t: now };
    });
    writeRows_(rows);
    const rev = getRev_() + 1;
    PropertiesService.getScriptProperties().setProperty('REV', String(rev));
    const kv = {};
    Object.keys(rows).forEach((key) => { kv[key] = rows[key].v; });
    return { rev: rev, kv: kv };
  }),
};

// ============================================================
// 得点一覧 (人が読むためのシート。アプリはこのシートを使わない)
// ============================================================
function buildReport() {
  const kv = readKV_();
  const parse = (k, def) => { try { return k in kv ? JSON.parse(kv[k]) : def; } catch (e) { return def; } };
  const criteria = parse('cfg:criteria', []);
  const judges = parse('cfg:judges', []);
  const regions = parse('cfg:regions', []);
  const people = {};
  regions.forEach((r) => (r.participants || []).forEach((p) => { people[p.id] = { name: p.name, region: r.name }; }));
  const stages = regions.map((r) => ({ id: r.id, name: r.name + ' 予選' })).concat([{ id: 'final', name: '決勝' }]);

  const out = [['ステージ', '発表者', '拠点', '審査員'].concat(criteria.map((c) => c.name + ' /' + c.max)).concat(['合計'])];
  stages.forEach((s) => {
    Object.keys(people).forEach((pid) => {
      judges.forEach((j) => {
        const vals = criteria.map((c) => {
          const k = 'sc:' + s.id + ':' + pid + ':' + j.id + ':' + c.id;
          return k in kv ? Number(JSON.parse(kv[k])) : '';
        });
        if (vals.every((v) => v === '')) return;
        const sum = vals.reduce((a, v) => a + (v === '' ? 0 : v), 0);
        out.push([s.name, people[pid].name, people[pid].region, j.name].concat(vals).concat([sum]));
      });
    });
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(REPORT_SHEET) || ss.insertSheet(REPORT_SHEET);
  sh.clearContents();
  const width = out[0].length;
  sh.getRange(1, 1, out.length, width).setValues(out.map((r) => { while (r.length < width) r.push(''); return r; }));
  sh.setFrozenRows(1);
}

// ============================================================
// データの読み書き
// ============================================================
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DATA_SHEET);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function readRows_() {
  const values = getSheet_().getDataRange().getValues();
  const rows = {};
  for (let i = 1; i < values.length; i++) {
    const k = String(values[i][0] || '');
    if (!k) continue;
    rows[k] = { v: String(values[i][1]), t: String(values[i][2] || '') };
  }
  return rows;
}

function readKV_() {
  const rows = readRows_();
  const kv = {};
  Object.keys(rows).forEach((k) => { kv[k] = rows[k].v; });
  return kv;
}

function writeRows_(rows) {
  const sh = getSheet_();
  const keys = Object.keys(rows).sort();
  const data = [HEADERS].concat(keys.map((k) => [k, rows[k].v, rows[k].t]));
  sh.clearContents();
  // 文字列のまま保存する (数値や日付への自動変換を防ぐ)
  sh.getRange(1, 1, data.length, HEADERS.length).setNumberFormat('@').setValues(data);
}

function getRev_() {
  return Number(PropertiesService.getScriptProperties().getProperty('REV') || 0);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function userError_(message) {
  const e = new Error(message);
  e.userMessage = message;
  return e;
}
