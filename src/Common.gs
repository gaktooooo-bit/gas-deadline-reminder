/**
 * Common.gs  ―  共通処理（エラーハンドリング）
 * ------------------------------------------------------------------
 * 日次実行はサイレントに失敗しがちなので、エラー時は管理者へ通知します。
 * ------------------------------------------------------------------
 */
function handleError_(where, err) {
  const message = '[' + where + '] ' + (err && err.stack ? err.stack : err);
  Logger.log(message);
  try {
    MailApp.sendEmail({
      to: CONFIG.ADMIN_EMAIL,
      subject: '【要確認】期限リマインダーでエラーが発生しました',
      body: [
        '期限チェックの自動処理中にエラーが発生しました。',
        '',
        '発生箇所: ' + where,
        '日時　　: ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss'),
        '',
        '--- 詳細 ---',
        message,
      ].join('\n'),
    });
  } catch (mailErr) {
    Logger.log('エラー通知メールの送信にも失敗: ' + mailErr);
  }
}
