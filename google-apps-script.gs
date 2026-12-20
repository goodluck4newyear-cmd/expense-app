// 支出記録アプリ → Google スプレッドシート 自動保存用スクリプト
// スプレッドシートの「拡張機能 → Apps Script」に貼り付けて、ウェブアプリとしてデプロイしてください。
const SHEET = '支出記録';
const HEAD = ['ID', '日付', 'カテゴリ', '内容', '金額', '登録時刻'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function read_() {
  const v = sheet_().getDataRange().getValues();
  return v.slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]),
    date: r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[1]),
    cat: String(r[2]), item: String(r[3]), amount: Number(r[4]) || 0,
    ts: r[5] instanceof Date ? r[5].getTime() : Number(r[5]) || 0
  }));
}
// アプリが開いたときに呼ばれ、保存済みの記録を返す
function doGet() {
  return out_({ ok: true, items: read_() });
}
// 記入・編集・削除のたびに呼ばれ、シートを最新の内容に置き換える
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const items = JSON.parse(e.postData.contents).items || [];
    const s = sheet_();
    s.clear();
    s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
    if (items.length) {
      items.sort((a, b) => String(a.date).localeCompare(String(b.date)));
      s.getRange(2, 2, items.length, 1).setNumberFormat('@');
      s.getRange(2, 1, items.length, HEAD.length).setValues(items.map(x =>
        [x.id, x.date, x.cat, x.item, Number(x.amount) || 0, new Date(Number(x.ts) || Date.now())]));
    }
    return out_({ ok: true, count: items.length });
  } finally {
    lock.releaseLock();
  }
}
