/**
 * improvementLogger.gs
 * 改善ログの記録・管理
 * AI処理中に検出された問題点・改善案を自動的に蓄積する
 */

// ===== カテゴリ定数 =====
var LOG_CATEGORY = {
  KNOWLEDGE_MISSING: 'ナレッジ不足',
  LINK_MISSING: 'リンク不足',
  AI_ERROR: 'AI生成エラー',
  DATA_MISSING: 'データ不備',
  PARSE_ERROR: 'パースエラー',
  CUSTOMER_NOT_FOUND: '顧客未登録',
  STAFF_EDIT: 'スタッフ修正',
  OTHER: 'その他'
};

/**
 * 改善ログを記録する
 * @param {string} category - カテゴリ（LOG_CATEGORY定数を使用）
 * @param {string} description - 問題の説明
 * @param {string} suggestion - 改善案
 * @param {string} [originalMessage] - 元のメッセージ（任意）
 * @param {string} [customerName] - 顧客名（任意）
 */
function logImprovement(category, description, suggestion, originalMessage, customerName) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAMES.IMPROVEMENT_LOG);
    
    if (!sheet) {
      Logger.log('改善ログシートが見つかりません。初期セットアップを実行してください。');
      return;
    }
    
    // 重複チェック: 同じカテゴリ・内容のログが直近24時間以内にあれば記録しない
    if (isDuplicateLog(sheet, category, description)) {
      Logger.log('重複する改善ログのためスキップ: ' + category + ' - ' + description);
      return;
    }
    
    var now = new Date();
    var row = [
      now,
      category,
      description,
      suggestion,
      originalMessage || '',
      customerName || '',
      '未対応'
    ];
    
    sheet.appendRow(row);
    Logger.log('改善ログ記録: [' + category + '] ' + description);
  } catch (e) {
    // ログ記録自体の失敗で処理を止めない
    Logger.log('改善ログ記録エラー（処理には影響なし）: ' + e.message);
  }
}

/**
 * 直近24時間以内に同じ内容のログがあるかチェック
 * @param {Sheet} sheet - 改善ログシート
 * @param {string} category - カテゴリ
 * @param {string} description - 内容
 * @returns {boolean} 重複がある場合true
 */
function isDuplicateLog(sheet, category, description) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return false;
  
  // 直近50件をチェック（パフォーマンスのため全件は見ない）
  var checkRows = Math.min(50, lastRow - 1);
  var startRow = lastRow - checkRows + 1;
  var data = sheet.getRange(startRow, 1, checkRows, 3).getValues();
  
  var now = new Date();
  var oneDayAgo = new Date(now.getTime() - 24 * 60 * 60 * 1000);
  
  for (var i = data.length - 1; i >= 0; i--) {
    var logDate = data[i][0];
    if (logDate instanceof Date && logDate < oneDayAgo) break;
    if (data[i][1] === category && data[i][2] === description) {
      return true;
    }
  }
  return false;
}

// ===================================================================
// ナレッジ検索時のログ記録ヘルパー
// ===================================================================

/**
 * ナレッジ検索で結果が見つからなかった場合にログを記録
 * @param {string} searchQuery - 検索クエリ
 * @param {string} [customerMessage] - 元のメッセージ
 * @param {string} [customerName] - 顧客名
 */
function logKnowledgeMissing(searchQuery, customerMessage, customerName) {
  logImprovement(
    LOG_CATEGORY.KNOWLEDGE_MISSING,
    '「' + truncateText(searchQuery, 80) + '」に該当するナレッジが見つかりませんでした',
    'ナレッジ_FAQまたはナレッジ_運用に関連情報の追加を検討してください',
    customerMessage,
    customerName
  );
}

/**
 * コースに登録リンクが無い場合にログを記録
 * @param {string} courseName - コース名
 * @param {string} [customerMessage] - 元のメッセージ
 * @param {string} [customerName] - 顧客名
 */
function logEnrollLinkMissing(courseName, customerMessage, customerName) {
  logImprovement(
    LOG_CATEGORY.LINK_MISSING,
    'コース「' + courseName + '」にサクセスラーニング登録リンクがありません',
    'ナレッジ_コースシートで「' + courseName + '」のC列（サクセスラーニング登録リンク）にURLを追加してください',
    customerMessage,
    customerName
  );
}

/**
 * AI生成エラー時にログを記録
 * @param {string} errorMessage - エラーメッセージ
 * @param {string} [customerMessage] - 元のメッセージ
 * @param {string} [customerName] - 顧客名
 */
function logAIError(errorMessage, customerMessage, customerName) {
  logImprovement(
    LOG_CATEGORY.AI_ERROR,
    'AI回答生成エラー: ' + truncateText(errorMessage, 100),
    'APIキー・モデル設定・プロンプトを確認してください',
    customerMessage,
    customerName
  );
}

/**
 * JSONパースエラー時にログを記録
 * @param {string} errorDetail - エラー詳細
 * @param {string} [customerMessage] - 元のメッセージ
 * @param {string} [customerName] - 顧客名
 */
function logParseError(errorDetail, customerMessage, customerName) {
  logImprovement(
    LOG_CATEGORY.PARSE_ERROR,
    'AI応答のJSONパースに失敗: ' + truncateText(errorDetail, 100),
    'SYSTEM_PROMPTの出力形式指示を見直すか、MAX_TOKENSを増やしてください',
    customerMessage,
    customerName
  );
}

/**
 * 顧客がDBに見つからなかった場合にログを記録
 * @param {string} customerName - 顧客名
 * @param {string} lineName - LINE表示名
 */
function logCustomerNotFound(customerName, lineName) {
  logImprovement(
    LOG_CATEGORY.CUSTOMER_NOT_FOUND,
    '顧客「' + customerName + '」（LINE名: ' + lineName + '）がDBに登録されていません',
    '顧客DBシートに該当する顧客情報を追加してください',
    '',
    customerName
  );
}

// ===================================================================
// 改善ログの集計・表示
// ===================================================================

/**
 * 未対応の改善ログの件数を取得する
 * @returns {Object} {total, byCategory}
 */
function getImprovementSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAMES.IMPROVEMENT_LOG);
  
  if (!sheet || sheet.getLastRow() <= 1) {
    return { total: 0, byCategory: {} };
  }
  
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues();
  var summary = { total: 0, byCategory: {} };
  
  for (var i = 0; i < data.length; i++) {
    if (data[i][6] === '未対応') {
      summary.total++;
      var cat = data[i][1];
      summary.byCategory[cat] = (summary.byCategory[cat] || 0) + 1;
    }
  }
  
  return summary;
}

/**
 * 改善ログのサマリーをダイアログで表示する
 */
function showImprovementSummary() {
  var summary = getImprovementSummary();
  
  if (summary.total === 0) {
    SpreadsheetApp.getUi().alert('未対応の改善ログはありません。');
    return;
  }
  
  var message = '📋 未対応の改善ログ: ' + summary.total + '件\n\n';
  
  var categories = Object.keys(summary.byCategory);
  for (var i = 0; i < categories.length; i++) {
    message += '  ' + categories[i] + ': ' + summary.byCategory[categories[i]] + '件\n';
  }
  
  message += '\n「改善ログ」シートで詳細を確認し、対応後にステータスを「対応済み」に変更してください。';
  
  SpreadsheetApp.getUi().alert(message);
}

/**
 * テキストを指定文字数で切り詰める
 * @param {string} text - テキスト
 * @param {number} maxLength - 最大文字数
 * @returns {string}
 */
function truncateText(text, maxLength) {
  if (!text) return '';
  text = text.toString();
  if (text.length <= maxLength) return text;
  return text.substring(0, maxLength) + '...';
}
