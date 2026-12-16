/**
 * 第2回 外壁印象アンケート：回答受け取り用 Google Apps Script
 * 使い方
 * 1. 回答を貯める Google スプレッドシートを新規作成し、「拡張機能 > Apps Script」を開く。
 * 2. このコードを貼り付けて保存。
 * 3. 「デプロイ > 新しいデプロイ > ウェブアプリ」。実行ユーザー：自分、アクセス：全員。
 * 4. 表示されたURLを index.html の ENDPOINT に貼る。
 * シート「long」に 1行＝回答者×画像 で追記する（12行/人）。
 */
const PAIRS = [
  ['keikai', '重厚な―軽快な'],
  ['luxury', '高級感が無い―高級感がある'],
  ['new', '古い―新しい'],
];
const DK = ['gender', 'age', 'job', 'sid', 'jobOther', 'housing', 'household'];
const HEAD = ['received', 'rid', 'version', 'started', 'finished', 'screen'].concat(DK).concat([
  'pos', 'img', 'wall', 'light', 'ms']).concat(PAIRS.map(p => p[1]));

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('long') || ss.insertSheet('long');
    if (sh.getLastRow() === 0) sh.appendRow(HEAD);
    const now = new Date();
    const dm = d.demo || {};
    const rows = (d.answers || []).map(a => [now, d.rid, d.version, d.started, d.finished, d.screen]
      .concat(DK.map(k => dm[k] == null ? '' : dm[k]))
      .concat([a.pos, a.img, a.wall, a.light, a.ms])
      .concat(PAIRS.map(p => a[p[0]])));
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
    // 生データも保存（検証用）
    const raw = ss.getSheetByName('raw') || ss.insertSheet('raw');
    raw.appendRow([now, e.postData.contents]);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
