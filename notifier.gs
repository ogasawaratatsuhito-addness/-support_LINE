/**
 * notifier.gs
 * Gmailによる管理者通知
 * API障害、Webhook異常、処理エラー時に自動通知する
 */

var NOTIFICATION_COOLDOWN = 3600; // 同一カテゴリの通知は1時間に1回まで

/**
 * 管理者にエラー通知メールを送信する
 * 同一カテゴリの通知は1時間以内には再送しない
 * @param {string} subject - 件名
 * @param {string} body - 本文
 * @param {string} [category] - 通知カテゴリ（クールダウン判定用）
 */
function notifyAdmin(subject, body, category) {
  try {
    var adminEmail = getAdminEmail_();
    if (!adminEmail) {
      Logger.log('ADMIN_EMAIL未設定のため通知をスキップ: ' + subject);
      return;
    }

    if (category) {
      var cache = CacheService.getScriptCache();
      var cooldownKey = 'notify_cd_' + category;
      if (cache.get(cooldownKey)) {
        Logger.log('通知クールダウン中（' + category + '）: ' + subject);
        return;
      }
      cache.put(cooldownKey, '1', NOTIFICATION_COOLDOWN);
    }

    var timestamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    var fullBody = '【通知日時】' + timestamp + '\n\n' + body
      + '\n\n---\nこの通知はサポートLINE自動返信システムから自動送信されています。';

    GmailApp.sendEmail(adminEmail, '[サポートLINE] ' + subject, fullBody);
    Logger.log('管理者通知送信: ' + subject);
  } catch (e) {
    Logger.log('管理者通知送信エラー（処理には影響なし）: ' + e.message);
  }
}

/**
 * 設定シートからADMIN_EMAILを取得する
 * @returns {string} メールアドレス（未設定なら空文字）
 */
function getAdminEmail_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    if (!settingsSheet) return '';

    var lastRow = settingsSheet.getLastRow();
    if (lastRow < 2) return '';

    var data = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === 'ADMIN_EMAIL') {
        return data[i][1] ? data[i][1].toString().trim() : '';
      }
    }
    return '';
  } catch (e) {
    return '';
  }
}

/**
 * API障害通知
 * @param {string} apiName - API名（OpenAI, LINE等）
 * @param {string} errorDetail - エラー詳細
 */
function notifyApiError(apiName, errorDetail) {
  notifyAdmin(
    apiName + ' API障害',
    '【API名】' + apiName + '\n【エラー】' + errorDetail
      + '\n\nAPI設定を確認してください。',
    'api_error_' + apiName.toLowerCase()
  );
}

/**
 * Webhook異常通知
 * @param {string} detail - 異常内容
 */
function notifyWebhookError(detail) {
  notifyAdmin(
    'Webhook処理異常',
    '【内容】' + detail,
    'webhook_error'
  );
}

/**
 * 処理エラー通知
 * @param {string} functionName - 関数名
 * @param {string} errorMessage - エラーメッセージ
 * @param {string} [context] - 追加コンテキスト
 */
function notifyProcessError(functionName, errorMessage, context) {
  notifyAdmin(
    '処理エラー: ' + functionName,
    '【関数】' + functionName + '\n【エラー】' + errorMessage
      + (context ? '\n【コンテキスト】' + context : ''),
    'process_error_' + functionName
  );
}
