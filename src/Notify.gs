/**
 * Notify.gs  ―  通知（メール / Slack）
 * ------------------------------------------------------------------
 * 文面・宛先は Config.gs 側で調整できます。
 * ------------------------------------------------------------------
 */

/** 期限リマインドメールを送信します。 */
function sendDeadlineMail_(r) {
  const to = (r.to && isValidEmail_(r.to)) ? r.to : CONFIG.EMAIL.DEFAULT_TO;
  if (!to) { Logger.log('メール宛先が無いためスキップ'); return; }

  const subject = CONFIG.EMAIL.SUBJECT
    .replace(/\{\{state\}\}/g, r.state)
    .replace(/\{\{item\}\}/g, r.item)
    .replace(/\{\{due\}\}/g, r.due);

  const body = [
    '期限が近づいている（または過ぎた）項目があります。',
    '',
    '項目　: ' + r.item,
    '種別　: ' + r.category,
    '期限日: ' + r.due,
    '状態　: ' + r.state,
    '',
    '「期限管理」シートでステータスを更新してください。',
    '対応が完了したらステータスを「完了」にすると通知が止まります。',
  ].join('\n');

  MailApp.sendEmail({ to: to, subject: subject, body: body });
}

/** Slackへ期限通知します。 */
function notifyDeadlineSlack_(r) {
  const url = getSlackWebhookUrl_();
  if (!url) { Logger.log('Slack URL未設定のためスキップ'); return; }

  const emoji = r.daysLeft < 0 ? ':rotating_light:' : ':alarm_clock:';
  const payload = {
    blocks: [
      { type: 'section', text: { type: 'mrkdwn',
        text: emoji + ' *期限リマインド：' + r.state + '*' } },
      { type: 'section', fields: [
        { type: 'mrkdwn', text: '*項目:*\n' + r.item },
        { type: 'mrkdwn', text: '*種別:*\n' + r.category },
        { type: 'mrkdwn', text: '*期限日:*\n' + r.due },
      ] },
    ],
  };
  UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify(payload), muteHttpExceptions: true,
  });
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email).trim());
}
