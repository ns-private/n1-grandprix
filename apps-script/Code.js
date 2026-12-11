/**
 * N1グランプリ 共有版 API (Google Apps Script)
 *
 * スプレッドシートの「データ」シートを、キーと値の保存場所として使う。
 * 画面 (GitHub Pages の shared/) からは POST で JSON を送る。
 *   { action: 'get',   since: <rev> }        → 変更があれば全データを返す
 *   { action: 'apply', ops: [{k, v, b} | {k, d:1, b}] } → 書き込み / 削除して全データを返す
 *     b は「画面が最後に見たサーバーの値」(無かった場合は null)。
 *     今の値が b と違えば、ほかの拠点が先に変更したとみなし、その変更は書き込まない
 *     (conflicts でキーを返す)。b が無い変更は、従来どおりそのまま書き込む。
 *
 * キーの形式 (値はすべて JSON 文字列)
 *   cfg:<項目>                          大会名・採点基準・ステージごとの審査員・参加者など
 *   st:<ステージ>:<項目>                 発表順・あみだくじ・結果発表の進み具合
 *   sc:<ステージ>:<参加者>:<審査員>:<採点項目>  点数
 *
 * 初期化のたびに「リセット番号 (epoch)」を変える。画面は番号の変化で初期化を知り、
 * 手元に残っている古いデータや送信待ちの変更を捨てる。古い番号での書き込みは受け付けない。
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
    .addSeparator()
    .addItem('点数・発表順をリセット (参加者・採点基準は残す)', 'resetScoresMenu')
    .addItem('データをすべて初期化', 'resetAllMenu')
    .addToUi();
}

function setup() {
  getSheet_();
}

function resetScoresMenu() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.alert('点数・発表順をリセット',
    '全ステージの点数・発表順・結果発表の進み具合と、決勝進出者の手動指定を消します。\n' +
    '大会名・採点基準・審査員・参加者は残ります。\n\n' +
    '開いている全拠点の画面にも数秒で反映されます。元に戻せません。実行しますか？', ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;
  resetData_('scores');
  ui.alert('リセットしました。');
}

function resetAllMenu() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.alert('データをすべて初期化',
    '「データ」シートの内容をすべて消します (点数・発表順・大会名・採点基準・審査員・参加者)。\n' +
    '次に画面を開いた拠点が、アプリに最初から入っている初期値を登録し直します。\n\n' +
    '開いている全拠点の画面にも数秒で反映されます。元に戻せません。実行しますか？', ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;
  resetData_('all');
  ui.alert('初期化しました。');
}

// mode: 'scores' = 設定 (cfg:) を残して点数などを消す / 'all' = すべて消す
function resetData_(mode) {
  return withLock_(() => {
    const rows = readRows_();
    Object.keys(rows).forEach((k) => {
      if (mode === 'all' || !k.startsWith('cfg:') || k === 'cfg:finalOverride') delete rows[k];
    });
    writeRows_(rows);
    const props = PropertiesService.getScriptProperties();
    props.setProperty('EPOCH', Utilities.getUuid().replace(/-/g, '').slice(0, 12));
    props.setProperty('REV', String(getRev_() + 1));
  });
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
    res = { ok: false, error: ex.userMessage || 'サーバーでエラーが発生しました: ' + (ex.message || ex), code: ex.code || '' };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

// ブラウザで URL を直接開いたときの動作確認用
function doGet() {
  return doPost({ postData: { contents: JSON.stringify({ action: 'get', since: -1 }) } });
}

const ACTIONS = {
  get: (req) => {
    const rev = getRev_(), epoch = getEpoch_();
    if (String(req.since) === String(rev)) return { rev: rev, epoch: epoch };
    return { rev: rev, epoch: epoch, kv: readKV_() };
  },

  apply: (req) => withLock_(() => {
    const epoch = getEpoch_();
    if (epoch && req.epoch !== epoch) {
      throw userError_('データが初期化されました。画面を再読み込みしてください。', 'epoch');
    }
    const ops = Array.isArray(req.ops) ? req.ops : [];
    if (ops.length > MAX_OPS) throw userError_('一度に送る変更が多すぎます。');
    const rows = readRows_();
    const now = new Date().toISOString();
    const conflicts = [];
    ops.forEach((op) => {
      const k = String(op && op.k);
      if (!KEY_RE.test(k)) throw userError_('不正なキーです: ' + k);
      if (Object.prototype.hasOwnProperty.call(op, 'b')) {
        const cur = rows[k] ? String(rows[k].v) : null;
        const base = op.b === null || op.b === undefined ? null : String(op.b);
        if (cur !== base) {
          // すでに同じ値なら衝突ではない
          if (cur !== (op.d ? null : String(op.v))) conflicts.push(k);
          return;
        }
      }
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
    return { rev: rev, epoch: epoch, kv: kv, conflicts: conflicts };
  }),
};

// ============================================================
// 得点一覧 (人が読むためのシート。アプリはこのシートを使わない)
// ============================================================
function buildReport() {
  const kv = readKV_();
  const parse = (k, def) => { try { return k in kv ? JSON.parse(kv[k]) : def; } catch (e) { return def; } };
  const criteria = parse('cfg:criteria', []);
  const legacyJudges = parse('cfg:judges', []);           // v2.1 までの全ステージ共通の審査員
  const stageJudges = parse('cfg:stageJudges', {});       // v2.2 からのステージごとの審査員
  const regionJudges = (sid) => (Array.isArray(stageJudges[sid]) ? stageJudges[sid] : legacyJudges);
  // 決勝の審査員は各地区の審査員全員 (ID は「地区ID.審査員ID」)
  const judgesOf = (sid) => (sid !== 'final' ? regionJudges(sid)
    : regions.flatMap((r) => regionJudges(r.id).map((j) => ({ id: r.id + '.' + j.id, name: j.name + '（' + r.name + '）' }))));
  const regions = parse('cfg:regions', []);
  const people = {};
  regions.forEach((r) => (r.participants || []).forEach((p) => { people[p.id] = { name: p.name, region: r.name }; }));
  const stages = regions.map((r) => ({ id: r.id, name: r.name + ' 予選' })).concat([{ id: 'final', name: '決勝' }]);

  const out = [['ステージ', '発表者', '拠点', '審査員'].concat(criteria.map((c) => c.name + ' /' + c.max)).concat(['合計'])];
  stages.forEach((s) => {
    Object.keys(people).forEach((pid) => {
      judgesOf(s.id).forEach((j) => {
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

function getEpoch_() {
  return PropertiesService.getScriptProperties().getProperty('EPOCH') || '';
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

function userError_(message, code) {
  const e = new Error(message);
  e.userMessage = message;
  e.code = code || '';
  return e;
}
