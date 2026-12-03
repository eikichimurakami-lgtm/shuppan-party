const SHEET_NAME = '申込リスト';
const HEADERS = ['受付日時', '氏名', '電話番号', '著者とのご関係'];

function doPost(e) {
  const p = e.parameter || {};

  // ボット対策：隠し欄 website に値があれば保存せず成功扱いで返す
  if (p.website) return json({ ok: true });

  // 必須チェック
  if (!p.name) return json({ ok: false, error: 'required' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
    } else {
      // 見出し行が古い項目のままなら、新しい見出しに書き換える
      const head = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
      if (head.join('\t') !== HEADERS.join('\t')) {
        sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), HEADERS.length)).clearContent();
        sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
      }
    }
    sh.appendRow([
      new Date(),
      clean(p.name), asText(p.phone), clean(p.relation),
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

// 電話番号は先頭の 0 が消えないよう文字列として保存する
function asText(v) {
  const s = String(v || '').trim().slice(0, 50);
  return s ? "'" + s : '';
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
