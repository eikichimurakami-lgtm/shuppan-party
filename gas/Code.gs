const SHEET_NAME = '申込リスト';
const HEADERS = ['受付日時', 'お名前', 'ふりがな', 'メールアドレス', '参加人数', 'ご関係', 'メッセージ'];

function doPost(e) {
  const p = e.parameter || {};

  // ボット対策：隠し欄 website に値があれば保存せず成功扱いで返す
  if (p.website) return json({ ok: true });

  // 必須チェック
  if (!p.name || !p.email) return json({ ok: false, error: 'required' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
    sh.appendRow([
      new Date(),
      clean(p.name), clean(p.kana), clean(p.email),
      Number(p.count) || 1, clean(p.relation), clean(p.message),
    ]);
  } finally {
    lock.releaseLock();
  }
  return json({ ok: true });
}

// 先頭が = + - @ の値は数式として解釈されないよう ' を付ける
function clean(v) {
  const s = String(v || '').trim().slice(0, 1000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
