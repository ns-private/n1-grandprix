/**
 * 動作確認用モック (?mock を付けて開いたときだけ読み込まれる)
 *
 * Google Apps Script のサービスをブラウザ内で再現し、apps-script/Code.js を
 * そのまま動かす。データはこのブラウザの localStorage に保存され、同じブラウザの
 * 別タブと共有される (タブを 3 つ開くと 3 拠点の同時利用を試せる)。
 */
(() => {
  'use strict';
  const KEY = 'n1gp-mock-db';
  let db = null;

  function load() {
    try { db = JSON.parse(localStorage.getItem(KEY)); } catch (_) { db = null; }
    if (!db) db = {};
    db.sheets = db.sheets || {};
    db.props = db.props || {};
  }
  const persist = () => { try { localStorage.setItem(KEY, JSON.stringify(db)); } catch (_) {} };

  function sheet(name) {
    return {
      getDataRange: () => ({ getValues: () => db.sheets[name].map((r) => r.slice()) }),
      clearContents() { db.sheets[name] = []; },
      setFrozenRows() {},
      getRange(row, col) {
        return {
          setNumberFormat() { return this; },
          setValues(values) {
            const rows = db.sheets[name];
            values.forEach((v, i) => {
              rows[row - 1 + i] = rows[row - 1 + i] || [];
              v.forEach((cell, j) => { rows[row - 1 + i][col - 1 + j] = cell; });
            });
            return this;
          },
        };
      },
    };
  }

  window.SpreadsheetApp = {
    getActiveSpreadsheet: () => ({
      getSheetByName: (n) => (n in db.sheets ? sheet(n) : null),
      insertSheet: (n) => { db.sheets[n] = []; return sheet(n); },
    }),
  };
  window.PropertiesService = {
    getScriptProperties: () => ({
      getProperty: (k) => (k in db.props ? db.props[k] : null),
      setProperty: (k, v) => { db.props[k] = v; },
    }),
  };
  window.Utilities = { getUuid: () => crypto.randomUUID() };
  window.LockService = { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) };
  window.ContentService = {
    MimeType: { JSON: 'application/json' },
    createTextOutput: (s) => ({ setMimeType() { return this; }, getContent: () => s }),
  };

  // 通信の遅延も再現する
  window.mockApi = async (payload) => {
    await new Promise((r) => setTimeout(r, 250));
    load();
    const out = window.doPost({ postData: { contents: JSON.stringify(payload) } });
    persist();
    return JSON.parse(out.getContent());
  };
  window.mockReset = () => { localStorage.removeItem(KEY); };
  // スプレッドシートのメニュー「点数・発表順をリセット」「データをすべて初期化」の再現
  window.mockResetData = (mode) => { load(); window.resetData_(mode); persist(); };
})();
