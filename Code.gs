/**
 * Nestbook 保存用プログラム（Google Apps Script）
 *
 * 使い方は SETUP.md を見てください（https://github.com/formica-kk/nestbook/blob/main/SETUP.md）。
 * 1. 下の NESTBOOK_KEY を、自分だけが知っている合言葉（8文字以上）に書き換えて保存します。
 * 2. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *    次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 * 3. 表示されたウェブアプリのURL（…/exec）と合言葉を、Nestbook の「設定」に入れます。
 *
 * 記録はこのスプレッドシートの「colonies」「entries」シートに1件1行で保存されます。
 * 左側の列は人が読むための写しです。アプリは右端の data 列を読みます。
 * シートを直接書き換えると、アプリの表示と食い違うことがあります。直すときはアプリから直してください。
 */
const NESTBOOK_KEY = 'ここを自分だけの合言葉に変える';

const HEADERS = {
  colonies: ['ID', '種名', '状態', '入手日', '由来', 'id', 'updatedAt', 'deleted', 'serverTime', 'data'],
  entries: ['日付', '終了日', '種別', 'コロニー', '内容', 'メモ', 'id', 'updatedAt', 'deleted', 'serverTime', 'data']
};
const COLS = ['colonies', 'entries'];
const ID_RE = /^[\w\-.~:@+]{1,200}$/;

function doGet() {
  return out_({ ok: true, app: 'Nestbook', note: 'Nestbook の保存用URLです。このURLを Nestbook の「設定」に入れてください。' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  if (!NESTBOOK_KEY || NESTBOOK_KEY.indexOf('ここを') === 0 || NESTBOOK_KEY.length < 8) return out_({ ok: false, error: 'key_not_set' });
  if (req.key !== NESTBOOK_KEY) return out_({ ok: false, error: 'wrong_key' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return out_({ ok: false, error: 'busy' });
  try {
    if (req.action === 'ping') return out_({ ok: true, serverTime: Date.now() });
    if (req.action === 'pull') return out_(pull_(Number(req.since) || 0));
    if (req.action === 'push') return out_(push_(Array.isArray(req.ops) ? req.ops : []));
    return out_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return out_({ ok: false, error: 'server', detail: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(col) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(col);
  if (!sh) {
    sh = ss.insertSheet(col);
    const n = HEADERS[col].length;
    sh.getRange(1, 1, sh.getMaxRows(), n).setNumberFormat('@'); // 日付やIDが勝手に数値・日付に変わらないように文字列で保存
    sh.getRange(1, 1, 1, n).setValues([HEADERS[col]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(sh, n) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, n).getValues();
}

function pull_(since) {
  const now = Date.now();
  const res = { ok: true, serverTime: now - 1 };
  COLS.forEach(function (col) {
    const n = HEADERS[col].length, iId = n - 5;
    res[col] = rows_(sheet_(col), n)
      .filter(function (r) { return r[iId] && Number(r[iId + 3]) > since; })
      .map(function (r) {
        let data = null;
        try { data = r[iId + 4] ? JSON.parse(r[iId + 4]) : null; } catch (err) { data = null; }
        return { id: String(r[iId]), updatedAt: Number(r[iId + 1]) || 0, deleted: String(r[iId + 2]) === 'TRUE', data: data };
      });
  });
  return res;
}

function clean_(v) {
  let s = String(v === null || v === undefined ? '' : v).slice(0, 5000);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // 数式として解釈されないように
  return s;
}

function push_(ops) {
  const now = Date.now();
  let applied = 0, skipped = 0;
  COLS.forEach(function (col) {
    const list = ops.filter(function (o) { return o && o.col === col && typeof o.id === 'string' && ID_RE.test(o.id); });
    if (!list.length) return;
    const n = HEADERS[col].length, iId = n - 5, sh = sheet_(col);
    const rows = rows_(sh, n);
    const index = {};
    rows.forEach(function (r, i) { index[String(r[iId])] = i; });
    const appends = [], appendIndex = {};
    list.forEach(function (op) {
      const upd = Number(op.updatedAt) || 0;
      let view;
      if (op.deleted) { view = ['（削除）']; }
      else { view = (Array.isArray(op.view) ? op.view : []).slice(0, iId).map(clean_); }
      while (view.length < iId) view.push('');
      const full = view.concat([op.id, String(upd), op.deleted ? 'TRUE' : '', String(now), op.deleted ? '' : JSON.stringify(op.data || {})]);
      if (Object.prototype.hasOwnProperty.call(index, op.id)) {
        const i = index[op.id];
        if (Number(rows[i][iId + 1]) > upd) { skipped++; return; } // こちらの方が新しい記録を持っている
        rows[i] = full;
        sh.getRange(i + 2, 1, 1, n).setValues([full]);
      } else if (Object.prototype.hasOwnProperty.call(appendIndex, op.id)) {
        appends[appendIndex[op.id]] = full;
      } else {
        appendIndex[op.id] = appends.length;
        appends.push(full);
      }
      applied++;
    });
    if (appends.length) sh.getRange(sh.getLastRow() + 1, 1, appends.length, n).setValues(appends);
  });
  return { ok: true, serverTime: now, applied: applied, skipped: skipped };
}
