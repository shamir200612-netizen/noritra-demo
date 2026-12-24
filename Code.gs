// ノリトラ デモシミュレーター GAS
// スプレッドシートに紐づけてデプロイしてください。
// シート: 設定 / デモユーザー / 取引履歴 / お問い合わせ
// 個人情報（住所・収入・パスワード）は保存しません。

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var setting = ss.getSheetByName('設定');
  var maintenance = setting ? String(setting.getRange('B1').getValue()) === 'ON' : false;
  var notice = setting ? String(setting.getRange('B2').getValue()) : '';
  return json_({ ok: true, maintenance: maintenance, notice: notice });
}

function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = JSON.parse(e.postData.contents || '{}');
  if (data.action === 'register') {
    var sheet = ss.getSheetByName('デモユーザー');
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === data.nickname) {
        return json_({ ok: false, duplicate: true, message: '重複の可能性を自動検知しました。アカウントは制限されました。' });
      }
    }
    sheet.appendRow([data.nickname, data.type || '投資用アカウント', 100, new Date()]);
    return json_({ ok: true, points: 100 });
  }
  if (data.action === 'trade') {
    ss.getSheetByName('取引履歴').appendRow([
      new Date(), data.nickname, data.side, data.duration,
      data.startRate, data.endRate, data.pnl
    ]);
    return json_({ ok: true });
  }
  if (data.action === 'inquiry') {
    ss.getSheetByName('お問い合わせ').appendRow([new Date(), data.nickname, data.text]);
    return json_({ ok: true });
  }
  return json_({ ok: false, message: 'unknown action' });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
