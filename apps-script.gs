// 語音客服測試：把網頁送來的結果寫進這份試算表
// 「逐通資料」每通電話一列，方便分析；「原始資料」每位參與者一列（完整 JSON 備份）
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var raw = e.parameter.data;
    var d = JSON.parse(raw);
    var now = new Date();

    var rawSh = ss.getSheetByName('原始資料') || ss.insertSheet('原始資料');
    if (rawSh.getLastRow() === 0) rawSh.appendRow(['收到時間', 'pid', 'lang', 'moodle', 'start', 'end', 'restarts', 'q1', 'q2', 'json']);
    rawSh.appendRow([now, d.pid, d.lang, d.moodle, d.start, d.end, d.restarts, d.q1, d.q2, raw]);

    var sh = ss.getSheetByName('逐通資料') || ss.insertSheet('逐通資料');
    var head = ['收到時間', 'pid', 'rot', 'lang', 'input', 'moodle', '第幾通', 'task', '錯誤類型', 'AI回應條件',
                '第一句', '出錯後回應', '有否認錯誤', '所有說的話', '修正次數', '是否解決', '轉真人', '中途掛斷',
                '重聽次數', '沒收到聲音次數', '通話毫秒', '判斷', '信任', '能力', '費力SMEQ'];
    if (sh.getLastRow() === 0) sh.appendRow(head);
    var rows = (d.calls || []).map(function (c) {
      return [now, d.pid, d.rot, d.lang, d.input, d.moodle, c.i, c.task, c.type, c.cond,
              c.first, c.reject, c.rejected, (c.said || []).join(' | '), c.repairs, c.resolved, c.gaveUp, c.early,
              c.replays, c.nospeech, c.ms, c.judge, c.trust, c.comp, c.effort];
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, head.length).setValues(rows);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
