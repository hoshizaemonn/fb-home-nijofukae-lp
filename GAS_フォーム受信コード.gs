/**
 * FB HOME 二丈上深江 見学会予約・資料請求 フォーム受信
 * Google Apps Script（スプレッドシートに紐付けて使用）
 *
 * 【設置手順】
 * 1. Googleスプレッドシートを新規作成（名前：FB HOME 二丈上深江 予約フォーム）
 * 2. 拡張機能 → Apps Script を開く
 * 3. このコードを全部貼り付けて保存
 * 4. NOTIFY_EMAIL を通知を受け取りたいメールアドレスに変更
 * 5. 右上「デプロイ」→「新しいデプロイ」→種類「ウェブアプリ」
 *      - 実行するユーザー：自分
 *      - アクセスできるユーザー：全員
 *    → デプロイ → ウェブアプリURL（https://script.google.com/macros/s/..../exec）をコピー
 * 6. index.html の const ENDPOINT = "" にそのURLを貼って再push
 */

const NOTIFY_EMAIL = "andan.39.2106@gmail.com"; // ★通知先メール（担当）に変更

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    // ヘッダーが無ければ作る
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['受信日時','ご希望','お名前','電話','メール','希望見学日','メッセージ','ページ']);
    }
    const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    sheet.appendRow([now, data.type||'', data.name||'', data.tel||'', data.email||'', data.date||'', data.message||'', data.page||'']);

    // 担当へ通知メール
    const subj = '【FB HOME】' + (data.type||'') + '：' + (data.name||'') + ' 様';
    const body =
      '二丈上深江の物件に「' + (data.type||'') + '」の申し込みがありました。\n\n' +
      'お名前：' + (data.name||'') + '\n' +
      '電話　：' + (data.tel||'') + '\n' +
      'メール：' + (data.email||'') + '\n' +
      '希望日：' + (data.date||'') + '\n' +
      'ご要望：' + (data.message||'') + '\n' +
      '受信　：' + now;
    MailApp.sendEmail(NOTIFY_EMAIL, subj, body);

    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false, error:String(err)})).setMimeType(ContentService.MimeType.JSON);
  }
}
