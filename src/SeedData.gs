/**
 * SeedData.gs  ―  テストデータ投入（デモ・動作確認用）
 * ------------------------------------------------------------------
 * seedSampleData を1回実行すると、「期限管理」シートを作成し、
 * 今日を基準にした期限のサンプル行を入れます。
 * （本番運用前に行を消して実データに置き換えてください）
 * ------------------------------------------------------------------
 */
function seedSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (sheet) ss.deleteSheet(sheet);
  sheet = ss.insertSheet(CONFIG.SHEET_NAME);

  const headers = ['項目', '種別', '期限日', 'ステータス', '担当者メール', '通知済み区分'];
  sheet.appendRow(headers);
  sheet.setFrozenRows(1);

  const today = new Date();
  const due = function (offsetDays) {
    const d = new Date(today.getFullYear(), today.getMonth(), today.getDate() + offsetDays);
    return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd');
  };

  const rows = [
    ['A社 業務委託契約 更新', '契約更新', due(7),  '未対応', '', ''],   // 7日前 → 通知対象
    ['事務所家賃 振込',        '支払',     due(3),  '未対応', '', ''],   // 3日前
    ['B社 請求書 送付',        '請求',     due(1),  '対応中', '', ''],   // 1日前
    ['C社 見積 提出期限',      'タスク',   due(0),  '未対応', '', ''],   // 本日
    ['ドメイン更新',           '更新',     due(-2), '未対応', '', ''],   // 超過
    ['D社 契約 更新',          '契約更新', due(30), '未対応', '', ''],   // まだ先 → 通知なし
    ['E社 納品',               'タスク',   due(5),  '完了',   '', ''],   // 完了 → 対象外
  ];
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);

  // 列幅を少し整える
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(5, 200);

  Logger.log('サンプルデータを投入しました。checkDeadlines を実行すると通知＆色分けされます。');
}
