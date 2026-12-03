# 出版記念パーティー 参加申込 → スプレッドシート登録

『がんとお金の、ほんとうの話』出版記念パーティーの案内ページ（静的HTML）に申込フォームを組み込み、送信内容を Google スプレッドシートに1行ずつ登録する。

- 構成：静的HTML →（fetch POST）→ GAS Webアプリ（`doPost`）→ スプレッドシート
- サーバー不要。HTMLはどこに置いても動く
- 会費は当日会場で徴収するため、決済は扱わない

---

## 現状

- 対象ファイル：案内ページHTML（1ファイル完結、画像は base64 で埋め込み、約460KB）
- 申込ボタンは `section.apply` 内にあり、リンク先は未設定（仮置き）

  ```html
  <a class="btn go big" href="#">参加を申し込む<small>参加申込サイト（準備中）</small></a>
  ```

- この `<a>` を申込フォームに置き換える。`section.apply` 内の `.gift` と `p.note` はそのまま残す

---

## 作業手順

### 1. スプレッドシートと GAS を用意する（手作業）

1. Google スプレッドシートを新規作成する（例：「出版記念パーティー 申込リスト」）
2. 「拡張機能」→「Apps Script」を開き、`gas/Code.gs` の内容を貼り付ける
3. 「デプロイ」→「新しいデプロイ」→ 種類に「ウェブアプリ」を選び、次のように設定する
   - 実行ユーザー：**自分**
   - アクセスできるユーザー：**全員**
4. 権限の承認を済ませ、発行された `https://script.google.com/macros/s/…/exec` を控える

> GAS を修正したら、「デプロイを管理」→ 既存のデプロイを編集 →「新バージョン」で更新する。新しいデプロイを作ると URL が変わるので注意。

### 2. `gas/Code.gs` を作成する

```javascript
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
```

### 3. HTML にフォームを組み込む

`section.apply` 内の `<a class="btn go big" href="#">…</a>` を、次のフォームに置き換える。

```html
<form id="apply-form" class="apply-form" novalidate>
  <label>氏名<span class="req">必須</span><input name="name" required autocomplete="name"></label>
  <label>電話番号（任意）<input name="phone" type="tel" autocomplete="tel" inputmode="tel"></label>
  <label>著者とのご関係
    <select name="relation"><option value="">選択してください</option><option>フコク生命グループ</option><option>信用金庫</option><option>その他のお仕事関係</option><option>総社高校同窓会</option><option>武蔵大学同窓会</option><option>武蔵大学剣友会</option><option>その他のご友人</option><option>ご家族・親族</option><option>その他</option></select>
  </label>
  <!-- ボット対策の隠し欄（人間には見えない） -->
  <input name="website" class="hp" tabindex="-1" autocomplete="off" aria-hidden="true">
  <button type="submit" class="btn go big">参加を申し込む</button>
  <p class="form-msg" role="status" aria-live="polite"></p>
</form>
```

`</body>` の直前に、次のスクリプトを追加する。

```html
<script>
(() => {
  const ENDPOINT = 'ここにGASのWebアプリURL';
  const form = document.getElementById('apply-form');
  if (!form) return;
  const btn = form.querySelector('button');
  const msg = form.querySelector('.form-msg');

  form.addEventListener('submit', async (ev) => {
    ev.preventDefault();
    if (!form.reportValidity()) return;
    btn.disabled = true;
    const label = btn.textContent;
    btn.textContent = '送信中…';
    msg.textContent = '';
    try {
      // URLSearchParams で送ると simple request になり、CORS のプリフライトが発生しない
      const res = await fetch(ENDPOINT, { method: 'POST', body: new URLSearchParams(new FormData(form)) });
      const data = await res.json().catch(() => ({ ok: res.ok }));
      if (!data.ok) throw new Error(data.error || 'failed');
      form.innerHTML = '<p class="form-done">お申し込みありがとうございました。<br>当日、会場でお待ちしております。</p>';
    } catch (e) {
      btn.disabled = false;
      btn.textContent = label;
      msg.textContent = '送信できませんでした。時間をおいてもう一度お試しください。';
    }
  });
})();
</script>
```

### 4. スタイルを合わせる

- 既存の `<style>` に `.apply-form` 系のスタイルを追加し、ページのトンマナ（配色・フォント・角丸・余白）に合わせる
- 送信ボタンは既存の `.btn.go.big` をそのまま使う
- 隠し欄は `.hp{position:absolute;left:-9999px;width:1px;height:1px;overflow:hidden}` で隠す
- スマホ表示を優先する（入力欄は横幅いっぱい、フォントは16px以上にしてiOSの自動ズームを防ぐ）
- `p.note` の「上のボタンから」という文言は、フォームに合わせて調整する

> 入力項目（2026-12-03 変更）：氏名（必須）・電話番号（任意）・著者とのご関係（プルダウン、任意）

### 5. 動作確認

- [ ] ローカルで HTML を開いてテスト送信し、スプシに1行追加されることを確認する
- [ ] 必須項目が空のときに送信できないことを確認する
- [ ] 送信中にボタンが無効になり、連打しても二重登録されないことを確認する
- [ ] 完了メッセージに切り替わることを確認する
- [ ] 隠し欄 `website` に値を入れて送ると、スプシに登録されないことを確認する
- [ ] スマホ実機（iOS Safari / Android Chrome）で表示と送信を確認する
- [ ] テストで入れた行をスプシから削除する

---

## 未決事項

- 申込者への受付メールの自動返信を入れるか（入れる場合は `doPost` 内で `MailApp.sendEmail`。無料アカウントは1日100通程度が上限）
- 主催側への新着通知を入れるか（メール、Slack など）
- 申込の締切日を設けるか（設ける場合は GAS 側で日付チェックし、HTML 側にも締切の表示を入れる）
