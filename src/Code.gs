/**
 * Code.gs  ―  メイン処理（期限チェック）
 * ------------------------------------------------------------------
 * 日次トリガーで checkDeadlines が動き、
 *   1. 「期限管理」シートの未完了行を走査
 *   2. 期限までの残日数から「状態」を判定（7日前/3日前/当日/超過 など）
 *   3. 新しい状態になった行だけ通知（重複通知を防止）
 *   4. 行の背景色を危険度に応じて自動更新
 * を行います。
 * ------------------------------------------------------------------
 */

/**
 * 【初回のみ実行】毎朝8時台に走る日次トリガーを登録します。
 */
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'checkDeadlines') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkDeadlines')
    .timeBased()
    .atHour(8)
    .everyDays(1)
    .create();
  Logger.log('日次トリガーを登録しました（毎朝8時台）。');
}

/**
 * メイン：期限をチェックして通知・色分けします。
 * メニューや手動実行でもそのまま使えます。
 */
function checkDeadlines() {
  try {
    const sheet = getSheet_();
    const map = headerMap_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) { Logger.log('データがありません。'); return; }

    const today = stripTime_(new Date());
    let notified = 0;

    for (var row = 2; row <= lastRow; row++) {
      const status = getCell_(sheet, row, map, 'STATUS');
      const due = getCell_(sheet, row, map, 'DUE_DATE');

      // 完了行 → 緑にして対象外
      if (isDone_(status)) { setRowColor_(sheet, row, map, CONFIG.COLORS.DONE); continue; }
      if (!due) { continue; }

      const dueDate = stripTime_(new Date(due));
      const daysLeft = Math.round((dueDate - today) / 86400000);
      const state = judgeState_(daysLeft);

      // 色分け
      setRowColor_(sheet, row, map,
        daysLeft < 0 ? CONFIG.COLORS.OVERDUE
        : (state ? CONFIG.COLORS.SOON : CONFIG.COLORS.NORMAL));

      // 通知（新しい状態になった行のみ）
      if (state) {
        const prev = getCell_(sheet, row, map, 'NOTIFIED_STATE');
        if (prev !== state) {
          notifyDeadline_(sheet, row, map, state, daysLeft, dueDate);
          setCell_(sheet, row, map, 'NOTIFIED_STATE', state);
          notified += 1;
        }
      }
    }
    Logger.log('チェック完了。新規通知 ' + notified + ' 件。');
  } catch (err) {
    handleError_('checkDeadlines', err);
  }
}

/**
 * 残日数から通知状態を判定。通知不要なら '' を返す。
 */
function judgeState_(daysLeft) {
  if (daysLeft < 0) return '超過 ' + Math.abs(daysLeft) + '日';
  if (daysLeft === 0) return '本日が期限';
  if (CONFIG.REMIND_DAYS_BEFORE.indexOf(daysLeft) >= 0) return daysLeft + '日前';
  return '';
}

/**
 * 1行分の期限通知を送ります。
 */
function notifyDeadline_(sheet, row, map, state, daysLeft, dueDate) {
  const item = getCell_(sheet, row, map, 'ITEM') || '(項目名なし)';
  const category = getCell_(sheet, row, map, 'CATEGORY') || '';
  const dueLabel = Utilities.formatDate(dueDate, 'Asia/Tokyo', 'yyyy/MM/dd');
  const assignee = getCell_(sheet, row, map, 'ASSIGNEE_EMAIL');

  const record = { item: item, category: category, state: state, due: dueLabel, daysLeft: daysLeft, to: assignee };

  if (CONFIG.EMAIL.ENABLED) sendDeadlineMail_(record);
  if (CONFIG.SLACK.ENABLED) notifyDeadlineSlack_(record);
}

/* ── シート操作ユーティリティ ──────────────────────────── */

function getSheet_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  if (!s) throw new Error('シート「' + CONFIG.SHEET_NAME + '」が見つかりません。');
  return s;
}

/** 見出し(1行目)→列番号(1始まり) のマップを返す。 */
function headerMap_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  Object.keys(CONFIG.COLUMNS).forEach(function (key) {
    const title = CONFIG.COLUMNS[key];
    const idx = headers.indexOf(title);
    if (idx >= 0) map[key] = idx + 1;
  });
  return map;
}

function getCell_(sheet, row, map, key) {
  if (!map[key]) return '';
  return sheet.getRange(row, map[key]).getValue();
}
function setCell_(sheet, row, map, key, value) {
  if (!map[key]) return;
  sheet.getRange(row, map[key]).setValue(value);
}
function setRowColor_(sheet, row, map, color) {
  const lastCol = sheet.getLastColumn();
  sheet.getRange(row, 1, 1, lastCol).setBackground(color);
}
function isDone_(status) {
  return CONFIG.DONE_STATUSES.indexOf(String(status).trim()) >= 0;
}
function stripTime_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}
