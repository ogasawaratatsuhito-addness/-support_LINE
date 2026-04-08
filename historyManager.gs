/**
 * historyManager.gs
 * 会話履歴の管理（別スプレッドシートに構造化保存）
 * プラン別顧客DBから顧客情報を取得
 * 年齢計算・入会経過日数・問い合わせ頻度分析を含む
 */

// ===================================================================
// 会話履歴SS ヘルパー関数（1行=1顧客方式）
// ===================================================================

var historySs_ = null;

/**
 * 会話履歴スプレッドシートから指定プランのシートを取得する
 * @param {string} planName - プラン名（SPS/STD/ELT/PRM）
 * @returns {Sheet|null}
 */
function getHistorySheet_(planName) {
  var sheetName = HIST_SHEET_NAMES[planName];
  if (!sheetName) return null;

  try {
    if (!historySs_) {
      var config = getConfig();
      if (!config.historySpreadsheetId) return null;
      historySs_ = SpreadsheetApp.openById(config.historySpreadsheetId);
    }
    return historySs_.getSheetByName(sheetName);
  } catch (e) {
    Logger.log('会話履歴SS取得エラー: ' + e.message);
    return null;
  }
}

/**
 * 会話履歴シートから顧客名で行番号を検索する
 * @param {Sheet} sheet - 履歴シート
 * @param {string} customerName - 顧客名
 * @returns {number} 行番号（見つからなければ -1）
 */
function findCustomerHistoryRow_(sheet, customerName) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;
  var names = sheet.getRange(2, HIST_COL.NAME, lastRow - 1, 1).getValues();
  var target = customerName.toString().trim();
  for (var i = 0; i < names.length; i++) {
    if (String(names[i][0]).trim() === target) return i + 2;
  }
  return -1;
}

/**
 * 会話ログ（F列）にエントリを追記する
 * 顧客行が無ければ新規作成
 * @param {string} planName - プラン名
 * @param {string} customerName - 顧客名
 * @param {string} userId - LINE userId
 * @param {string} logLine - 追記するログ行（例: "[2026/02/24 15:30] 客: こんにちは"）
 * @param {boolean} [isCustomerMsg] - お客様メッセージならtrue（問い合わせ回数をインクリメント）
 * @returns {boolean}
 */
function appendToConvLog_(planName, customerName, userId, logLine, isCustomerMsg) {
  var sheet = getHistorySheet_(planName);
  if (!sheet) return false;

  try {
    var nowDate = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
    var row = findCustomerHistoryRow_(sheet, customerName);

    if (row === -1) {
      sheet.appendRow([customerName, userId || '', planName, nowDate, isCustomerMsg ? 1 : 0, logLine, '']);
      return true;
    }

    var currentLog = sheet.getRange(row, HIST_COL.CONV_LOG).getValue() || '';
    var newLog = currentLog ? currentLog + '\n' + logLine : logLine;
    newLog = trimConvLog_(newLog, CONV_LOG_MAX_LINES);

    sheet.getRange(row, HIST_COL.CONV_LOG).setValue(newLog);
    sheet.getRange(row, HIST_COL.LAST_CONTACT).setValue(nowDate);

    if (isCustomerMsg) {
      var count = parseInt(sheet.getRange(row, HIST_COL.MSG_COUNT).getValue()) || 0;
      sheet.getRange(row, HIST_COL.MSG_COUNT).setValue(count + 1);
    }
    return true;
  } catch (e) {
    Logger.log('appendToConvLog_ エラー: ' + e.message);
    return false;
  }
}

/**
 * 行動ログ（G列）にエントリを追記する
 * @param {string} planName - プラン名
 * @param {string} customerName - 顧客名
 * @param {string} userId - LINE userId
 * @param {string} actionEntry - 追記する行動（例: "ゴール設定1on1予約(2026/02/24)"）
 * @returns {boolean}
 */
function appendToActionLog_(planName, customerName, userId, actionEntry) {
  var sheet = getHistorySheet_(planName);
  if (!sheet) return false;

  try {
    var nowDate = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
    var row = findCustomerHistoryRow_(sheet, customerName);

    if (row === -1) {
      sheet.appendRow([customerName, userId || '', planName, nowDate, 0, '', actionEntry]);
      return true;
    }

    var currentLog = sheet.getRange(row, HIST_COL.ACTION_LOG).getValue() || '';
    var newLog = currentLog ? currentLog + ', ' + actionEntry : actionEntry;
    sheet.getRange(row, HIST_COL.ACTION_LOG).setValue(newLog);
    sheet.getRange(row, HIST_COL.LAST_CONTACT).setValue(nowDate);
    return true;
  } catch (e) {
    Logger.log('appendToActionLog_ エラー: ' + e.message);
    return false;
  }
}

/**
 * 会話ログの行数をトリムする（古い行から削除）
 * @param {string} logText - 会話ログテキスト
 * @param {number} maxLines - 最大行数
 * @returns {string}
 */
function trimConvLog_(logText, maxLines) {
  if (!logText) return '';
  var lines = logText.split('\n');
  if (lines.length <= maxLines) return logText;
  return lines.slice(lines.length - maxLines).join('\n');
}

/**
 * トピック対応の会話履歴トリミング
 * 直近の会話を優先しつつ、現在のメッセージと関連する過去の会話も含める
 * @param {string} logText - 会話ログテキスト全体
 * @param {number} recentLines - 直近から取得する行数
 * @param {Array<string>} [topicWords] - トピック関連キーワード（AI抽出）
 * @returns {string} トピック対応でトリムされた会話履歴
 */
function smartTrimConvLog_(logText, recentLines, topicWords) {
  if (!logText) return '';
  var lines = logText.split('\n');
  if (lines.length <= recentLines) return logText;

  // 直近部分（常に含む）
  var recentPart = lines.slice(lines.length - recentLines);

  if (!topicWords || topicWords.length === 0) {
    return recentPart.join('\n');
  }

  // 古い部分からトピック関連の行を探す
  var olderLines = lines.slice(0, lines.length - recentLines);
  var topicRelevant = [];
  var maxOlderLines = 15; // 古い部分から最大15行

  for (var i = olderLines.length - 1; i >= 0 && topicRelevant.length < maxOlderLines; i--) {
    var line = olderLines[i].toLowerCase();
    for (var w = 0; w < topicWords.length; w++) {
      if (line.indexOf(topicWords[w].toLowerCase()) !== -1) {
        // この行と前後1行を含める（会話の文脈を保つ）
        var start = Math.max(0, i - 1);
        var end = Math.min(olderLines.length, i + 2);
        for (var j = start; j < end; j++) {
          if (topicRelevant.indexOf(olderLines[j]) === -1) {
            topicRelevant.push(olderLines[j]);
          }
        }
        break;
      }
    }
  }

  if (topicRelevant.length === 0) {
    return recentPart.join('\n');
  }

  return '--- 関連する過去の会話 ---\n'
    + topicRelevant.join('\n')
    + '\n--- 直近の会話 ---\n'
    + recentPart.join('\n');
}

/**
 * 行動ログをAIコンテキスト用にフォーマットする
 * @param {string} planName - プラン名
 * @param {string} customerName - 顧客名
 * @returns {string} AIに渡す行動ログテキスト（空なら空文字）
 */
function getActionLogForAI_(planName, customerName) {
  try {
    var actionLog = getActionLog_(planName, customerName);
    if (!actionLog || actionLog.trim() === '') return '';

    var entries = actionLog.split(',');
    if (entries.length === 0) return '';

    // 直近15件に制限
    var recent = entries.slice(Math.max(0, entries.length - 15));
    return recent.map(function(e) { return e.trim(); }).filter(function(e) { return e; }).join('\n');
  } catch (e) {
    Logger.log('行動ログ取得エラー: ' + e.message);
    return '';
  }
}

/**
 * 会話ログからF列のテキストを直接取得する
 * @param {string} planName - プラン名
 * @param {string} customerName - 顧客名
 * @returns {string} 会話ログテキスト（空なら空文字）
 */
function getConvLog_(planName, customerName) {
  var sheet = getHistorySheet_(planName);
  if (!sheet) return '';
  var row = findCustomerHistoryRow_(sheet, customerName);
  if (row === -1) return '';
  return sheet.getRange(row, HIST_COL.CONV_LOG).getValue() || '';
}

/**
 * 行動ログからG列のテキストを直接取得する
 * @param {string} planName - プラン名
 * @param {string} customerName - 顧客名
 * @returns {string} 行動ログテキスト
 */
function getActionLog_(planName, customerName) {
  var sheet = getHistorySheet_(planName);
  if (!sheet) return '';
  var row = findCustomerHistoryRow_(sheet, customerName);
  if (row === -1) return '';
  return sheet.getRange(row, HIST_COL.ACTION_LOG).getValue() || '';
}

// ===================================================================
// 顧客データ取得
// ===================================================================

/**
 * 顧客の会話履歴を取得する
 * @param {string} customerName - 顧客名
 * @param {string} planName - プラン名
 * @returns {Object} 顧客データ（顧客DB全情報含む）
 */
function getCustomerData(customerName, planName) {
  var dbSheetName = PLAN_SHEET_MAP[planName];

  if (!dbSheetName) {
    Logger.log('不明なプラン名: ' + planName + '。全DBから検索します。');
    var found = findCustomerByName(customerName);
    if (found) return found;
    return { found: false, row: -1 };
  }

  var sheet;
  try {
    sheet = getSheet(dbSheetName);
  } catch (e) {
    Logger.log('シートが見つかりません: ' + dbSheetName);
    return { found: false, row: -1 };
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { found: false, row: -1 };
  }

  var data = sheet.getRange(2, 1, lastRow - 1, DB_TOTAL_COLS).getValues();

  for (var i = 0; i < data.length; i++) {
    if (data[i][DB_COL.NAME - 1] === customerName) {
      return buildCustomerObject(data[i], planName, dbSheetName, i + 2);
    }
  }

  return { found: false, row: -1 };
}

/**
 * 顧客の会話履歴を更新する（新しいやり取りを追記）
 * @param {string} customerName - 顧客名
 * @param {string} planName - プラン名
 * @param {string} newMessage - お客様からの新しいメッセージ
 * @param {string} replyDraft - 回答案
 * @param {string} [userId] - LINE userId
 */
function updateCustomerHistory(customerName, planName, newMessage, replyDraft, userId) {
  if (!PLAN_SHEET_MAP[planName]) {
    Logger.log('不明なプラン名のため履歴更新をスキップ: ' + planName);
    return;
  }

  var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');

  // 重複チェック: 既にサポート回答が記録済みか確認
  var currentLog = getConvLog_(planName, customerName);
  var lastLines = currentLog ? currentLog.split('\n').slice(-5).join('\n') : '';
  if (lastLines.indexOf('SP: ' + replyDraft.substring(0, 50)) !== -1) {
    Logger.log('顧客「' + customerName + '」: 既にサポート回答が記録済みのためスキップ');
    return;
  }

  // 改行をスペースに置換（1行=1エントリを維持）
  var flatMessage = newMessage.replace(/\n/g, ' ');
  var flatReply = replyDraft.replace(/\n/g, ' ');

  // 会話ログにお客様メッセージが未記録なら追記
  var msgSnippet = flatMessage.length > 50 ? flatMessage.substring(0, 50) : flatMessage;
  if (lastLines.indexOf('客: ' + msgSnippet) === -1) {
    var custLine = '[' + now + '] 客: ' + flatMessage;
    appendToConvLog_(planName, customerName, userId || '', custLine, true);
  }

  // サポート回答を追記
  var spLine = '[' + now + '] SP: ' + flatReply;
  appendToConvLog_(planName, customerName, userId || '', spLine, false);
  Logger.log('顧客「' + customerName + '」の会話履歴を更新しました。');

  // 顧客DBの最終対応日を更新
  try {
    var customerData = getCustomerData(customerName, planName);
    if (customerData.found) {
      var nowFull = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      setCellValue(PLAN_SHEET_MAP[planName], customerData.row, DB_COL.LAST_CONTACT, nowFull);
    }
  } catch (e) {
    Logger.log('最終対応日更新エラー: ' + e.message);
  }
}

/**
 * スタッフが返信済みチェックを入れたとき、実際に送信した内容を会話履歴に記録する
 * 会話ログの末尾のSP行を上書き（AI案→実際の送信内容に差し替え）
 * @param {string} customerName - 顧客名
 * @param {string} planName - プラン名
 * @param {string} finalReply - スタッフが実際に送信した回答文
 */
function updateHistoryWithFinalReply(customerName, planName, finalReply) {
  if (!PLAN_SHEET_MAP[planName]) return;

  var sheet = getHistorySheet_(planName);
  if (!sheet) return;

  var flatReply = finalReply.replace(/\n/g, ' ');

  var row = findCustomerHistoryRow_(sheet, customerName);
  if (row === -1) {
    var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
    appendToConvLog_(planName, customerName, '', '[' + now + '] SP: ' + flatReply, false);
    return;
  }

  var currentLog = sheet.getRange(row, HIST_COL.CONV_LOG).getValue() || '';
  var lines = currentLog.split('\n');

  // 末尾から最新のSP行を探して上書き
  for (var i = lines.length - 1; i >= 0; i--) {
    if (lines[i].indexOf('] SP: ') !== -1) {
      var timeMatch = lines[i].match(/^\[([^\]]+)\]/);
      var timeStr = timeMatch ? timeMatch[1] : Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      lines[i] = '[' + timeStr + '] SP: ' + flatReply;
      sheet.getRange(row, HIST_COL.CONV_LOG).setValue(lines.join('\n'));
      Logger.log('顧客「' + customerName + '」の会話履歴に送信済み回答を上書きしました。');
      return;
    }
    if (lines[i].indexOf('] 客: ') !== -1) break;
  }

  // SP行が見つからなかった → 新規追記
  var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  appendToConvLog_(planName, customerName, '', '[' + now + '] SP: ' + flatReply, false);
  Logger.log('顧客「' + customerName + '」の会話履歴に送信済み回答を新規記録しました。');
}

/**
 * Webhook受信時に受信メッセージを会話履歴SSに即座に追記する
 * @param {string} customerName - 顧客名
 * @param {string} planName - プラン名
 * @param {string} message - 受信メッセージ
 * @param {boolean} [isAction] - trueの場合、行動ログに記録
 * @param {string} [userId] - LINE userId
 */
function appendIncomingMessage(customerName, planName, message, isAction, userId) {
  if (!PLAN_SHEET_MAP[planName]) {
    Logger.log('appendIncomingMessage: 不明なプラン名 ' + planName);
    return;
  }

  var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');

  try {
    var ok;
    if (isAction) {
      var actionEntry = message.replace(/^【|】$/g, '') + '(' + now.substring(0, 10) + ')';
      ok = appendToActionLog_(planName, customerName, userId || '', actionEntry);
    } else {
      var flatMsg = message.replace(/\n/g, ' ');
      var logLine = '[' + now + '] 客: ' + flatMsg;
      ok = appendToConvLog_(planName, customerName, userId || '', logLine, true);
    }

    if (ok) {
      Logger.log('受信メッセージを履歴SSに保存: 顧客「' + customerName + '」');
    } else {
      logImprovement(LOG_CATEGORY.OTHER, '履歴SS書込み失敗: ' + customerName, '会話履歴SSのIDと共有設定を確認してください', message, customerName);
    }
  } catch (e) {
    Logger.log('appendIncomingMessage エラー: ' + e.message);
    logImprovement(LOG_CATEGORY.OTHER, '履歴SS書込みエラー: ' + e.message, '会話履歴SSを確認してください', message, customerName);
  }

  // 顧客DBの最終対応日も更新
  try {
    var customerData = getCustomerData(customerName, planName);
    if (customerData.found) {
      var nowFull = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      setCellValue(PLAN_SHEET_MAP[planName], customerData.row, DB_COL.LAST_CONTACT, nowFull);
    }
  } catch (e) {
    Logger.log('最終対応日更新エラー: ' + e.message);
  }
}

// ===================================================================
// 顧客情報の整形（AI向け）
// ===================================================================

/**
 * 顧客情報をAIに渡す形式に整形する
 * 年齢・入会経過日数・学習ステージ・問い合わせ頻度を含む
 * @param {Object} customerData - 顧客データオブジェクト
 * @returns {string} 整形された顧客情報テキスト
 */
function formatCustomerInfoForAI(customerData) {
  if (!customerData || !customerData.found) {
    return '（顧客情報なし - データベースに未登録のお客様です）';
  }

  var info = '';
  info += '顧客名: ' + customerData.name + '\n';
  info += 'プラン: ' + customerData.plan + '\n';

  if (customerData.birthday) {
    var age = calculateAge(customerData.birthday);
    if (age !== null) {
      info += '年齢: ' + age + '歳\n';
    }
  }

  if (customerData.joinDate) {
    var daysSinceJoin = calculateDaysSince(customerData.joinDate);
    if (daysSinceJoin !== null) {
      var phase = getJoinPhase(daysSinceJoin);
      info += '入会日: ' + formatDateValue(customerData.joinDate)
           + '（' + daysSinceJoin + '日目 / ' + phase + '）\n';
    } else {
      info += '入会日: ' + formatDateValue(customerData.joinDate) + '\n';
    }
  }

  if (customerData.learningStage) {
    info += '学習ステージ: ' + customerData.learningStage + '\n';
  }

  if (customerData.course) info += '受講コース: ' + cleanCellValue_(customerData.course) + '\n';
  if (customerData.activeCourses) info += '受講中アクションマップ: ' + cleanCellValue_(customerData.activeCourses) + '\n';
  if (customerData.latestAction) info += '直近アクション: ' + cleanCellValue_(customerData.latestAction) + '\n';
  if (customerData.payment) info += '支払い状況: ' + customerData.payment + '\n';
  if (customerData.csInstructor) {
    info += '担当講師: ' + customerData.csInstructor + '\n';
  } else if (customerData.staff) {
    info += '担当者: ' + customerData.staff + '\n';
  }
  if (customerData.followPriority) info += 'フォロー優先度: ' + customerData.followPriority + '\n';
  if (customerData.csStatus && customerData.csStatus !== '継続') info += 'ステータス: ' + customerData.csStatus + '\n';
  if (customerData.totalLoginDays) info += '累計ログイン日数: ' + customerData.totalLoginDays + '日\n';
  if (customerData.questionCount) info += '質問数: ' + customerData.questionCount + '回\n';
  if (customerData.nextInterview) info += '次回面談予約: ' + formatDateValue(customerData.nextInterview) + '\n';
  if (customerData.lastInterview) info += '最終面談日: ' + formatDateValue(customerData.lastInterview) + '\n';

  var hasNotes = (customerData.progress && customerData.progress.toString().trim() !== '')
    || (customerData.flag && customerData.flag.toString().trim() !== '')
    || (customerData.memo && customerData.memo.toString().trim() !== '');

  if (hasNotes) {
    var structuredNotes = extractStructuredNotes(customerData);
    if (structuredNotes) {
      info += structuredNotes;
    } else {
      if (customerData.progress) info += '学習進捗: ' + customerData.progress + '\n';
      if (customerData.flag) info += '要注意フラグ: ' + customerData.flag + '\n';
      if (customerData.memo) info += '顧客メモ: ' + customerData.memo + '\n';
    }
  }

  var contactPattern = analyzeContactPattern(customerData.plan, customerData.name);

  if (contactPattern.totalContacts <= 1) {
    info += '問い合わせ状況: 初回\n';
  } else {
    var hasCountInLabel = contactPattern.frequencyLabel.indexOf('回') !== -1;
    if (hasCountInLabel) {
      info += '問い合わせ状況: ' + contactPattern.frequencyLabel + '\n';
    } else {
      info += '問い合わせ状況: ' + contactPattern.frequencyLabel
           + '（累計' + contactPattern.totalContacts + '回）\n';
    }

    var bd = contactPattern.actionBreakdown;
    info += '行動内訳: 質問' + bd.questions + '件 / 行動ログ' + bd.actions + '件\n';

    var riskLabels = { high: '高', medium: '中', low: '低', unknown: '不明' };
    info += '解約リスク: ' + (riskLabels[contactPattern.churnRisk] || '不明');
    if (contactPattern.churnFactors.length > 0) {
      info += '（' + contactPattern.churnFactors.join('、') + '）';
    }
    info += '\n';
  }

  try {
    var interviews = getRecentInterviews(customerData.name, 2);
    var interviewText = formatInterviewsForAI(interviews);
    if (interviewText) {
      info += interviewText;
    }
  } catch (e) {
    Logger.log('面談記録取得スキップ（権限不足）: ' + e.message);
  }

  return info;
}

/**
 * 会話履歴をAIに渡す形式に整形する
 * F列（会話ログ）からお客様↔サポートのやりとりを直接読み取る
 * @param {string} planName - プラン名
 * @param {string} customerName - 顧客名
 * @param {number} limit - 最大取得件数
 * @returns {string} 整形された会話履歴
 */
function formatHistoryForAI(planName, customerName, limit) {
  var convLog = getConvLog_(planName, customerName);

  if (!convLog || convLog.trim() === '') {
    return '（会話履歴なし - 初回のお問い合わせです）';
  }

  var lines = convLog.split('\n');

  // 直近 limit 行に制限
  if (lines.length > limit) {
    lines = lines.slice(lines.length - limit);
  }

  // AI用に整形: [yyyy/MM/dd HH:mm] 客/SP/配信 → 【日時】お客様/サポート/配信
  var senderMap = { '客': 'お客様', 'SP': 'サポート', '配信': '配信' };
  var formatted = [];
  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;

    var match = line.match(/^\[([^\]]+)\]\s*(客|SP|配信):\s*(.*)/);
    if (match) {
      var timeStr = match[1];
      var sender = senderMap[match[2]] || match[2];
      var msg = match[3];
      formatted.push('【' + timeStr + '】\n' + sender + ': ' + msg);
    } else {
      formatted.push(line);
    }
  }

  return formatted.join('\n---\n') || '（会話履歴なし - 初回のお問い合わせです）';
}

// ===================================================================
// ヘルパー関数: 年齢・経過日数・問い合わせ頻度
// ===================================================================

/**
 * 生年月日から年齢を計算する
 * @param {string|Date} birthday - 生年月日
 * @returns {number|null} 年齢（計算不可の場合はnull）
 */
function calculateAge(birthday) {
  try {
    var birthDate = parseDate(birthday);
    if (!birthDate) return null;

    var today = new Date();
    var age = today.getFullYear() - birthDate.getFullYear();
    var monthDiff = today.getMonth() - birthDate.getMonth();

    // 誕生日がまだ来ていない場合は1歳引く
    if (monthDiff < 0 || (monthDiff === 0 && today.getDate() < birthDate.getDate())) {
      age--;
    }

    return age >= 0 ? age : null;
  } catch (e) {
    Logger.log('年齢計算エラー: ' + e.message);
    return null;
  }
}

/**
 * 指定日からの経過日数を計算する
 * @param {string|Date} dateValue - 基準日
 * @returns {number|null} 経過日数（計算不可の場合はnull）
 */
function calculateDaysSince(dateValue) {
  try {
    var targetDate = parseDate(dateValue);
    if (!targetDate) return null;

    var today = new Date();
    today.setHours(0, 0, 0, 0);
    targetDate.setHours(0, 0, 0, 0);

    var diffMs = today.getTime() - targetDate.getTime();
    return Math.floor(diffMs / (1000 * 60 * 60 * 24));
  } catch (e) {
    Logger.log('経過日数計算エラー: ' + e.message);
    return null;
  }
}

/**
 * 入会からの経過日数に基づくフェーズを返す
 * @param {number} days - 経過日数
 * @returns {string} フェーズ名
 */
function getJoinPhase(days) {
  if (days <= 14) return '入会直後';
  if (days <= 90) return '初期学習期';
  if (days <= 180) return '成長期';
  if (days <= 365) return '定着期';
  return 'ベテラン';
}

/**
 * 会話ログ・行動ログ・メタデータから行動パターンを包括的に分析する
 * @param {string} planName - プラン名
 * @param {string} customerName - 顧客名
 * @returns {Object} 分析結果
 */
function analyzeContactPattern(planName, customerName) {
  var result = {
    totalContacts: 0,
    daysSinceLastContact: null,
    avgInterval: null,
    frequencyLabel: '初回',
    churnRisk: 'low',
    churnFactors: [],
    actionBreakdown: { questions: 0, actions: 0, broadcasts: 0 }
  };

  var sheet = getHistorySheet_(planName);
  if (!sheet) { result.churnRisk = 'unknown'; return result; }

  var row = findCustomerHistoryRow_(sheet, customerName);
  if (row === -1) { result.churnRisk = 'unknown'; return result; }

  var rowData = sheet.getRange(row, 1, 1, HIST_TOTAL_COLS).getValues()[0];
  var lastContactStr = rowData[HIST_COL.LAST_CONTACT - 1];
  var msgCount = parseInt(rowData[HIST_COL.MSG_COUNT - 1]) || 0;
  var convLog = rowData[HIST_COL.CONV_LOG - 1] || '';
  var actionLog = rowData[HIST_COL.ACTION_LOG - 1] || '';

  // 問い合わせ回数
  result.actionBreakdown.questions = msgCount;

  // 行動ログのエントリ数をカウント
  if (actionLog) {
    result.actionBreakdown.actions = actionLog.split(',').length;
  }

  // 会話ログから日付を抽出して頻度分析
  var dates = [];
  var convLines = convLog ? convLog.split('\n') : [];
  for (var i = 0; i < convLines.length; i++) {
    var m = convLines[i].match(/^\[(\d{4})\/(\d{2})\/(\d{2})\s+(\d{2}):(\d{2})\]/);
    if (m) {
      dates.push(new Date(parseInt(m[1]), parseInt(m[2]) - 1, parseInt(m[3])));
    }
  }

  result.totalContacts = msgCount || dates.length;
  if (result.totalContacts === 0) { result.churnRisk = 'unknown'; return result; }

  // 最終連絡日
  var lastDate = parseDate(lastContactStr);
  if (lastDate) {
    var today = new Date();
    today.setHours(0, 0, 0, 0);
    lastDate.setHours(0, 0, 0, 0);
    result.daysSinceLastContact = Math.floor(
      (today.getTime() - lastDate.getTime()) / (1000 * 60 * 60 * 24)
    );
  }

  // 平均間隔
  if (dates.length >= 2) {
    dates.sort(function(a, b) { return a.getTime() - b.getTime(); });
    var firstDate = dates[0];
    var lastDateFromLog = dates[dates.length - 1];
    firstDate.setHours(0, 0, 0, 0);
    lastDateFromLog.setHours(0, 0, 0, 0);
    var totalSpan = Math.floor(
      (lastDateFromLog.getTime() - firstDate.getTime()) / (1000 * 60 * 60 * 24)
    );
    result.avgInterval = Math.round(totalSpan / (dates.length - 1));
  }

  // 頻度ラベル
  if (result.daysSinceLastContact !== null && result.daysSinceLastContact >= 60) {
    result.frequencyLabel = '久しぶり（' + result.daysSinceLastContact + '日ぶり）';
  } else if (result.daysSinceLastContact !== null && result.daysSinceLastContact >= 30) {
    result.frequencyLabel = 'しばらくぶり（' + result.daysSinceLastContact + '日ぶり）';
  } else if (result.totalContacts <= 2) {
    result.frequencyLabel = 'まだ少ない（' + result.totalContacts + '回目）';
  } else if (result.avgInterval !== null && result.avgInterval <= 7) {
    result.frequencyLabel = '頻繁に連絡';
  } else if (result.avgInterval !== null && result.avgInterval <= 14) {
    result.frequencyLabel = '定期的に連絡';
  } else {
    result.frequencyLabel = '不定期に連絡';
  }

  // 解約リスク判定
  var factors = [];
  var riskScore = 0;

  if (result.daysSinceLastContact !== null) {
    if (result.daysSinceLastContact >= 90) {
      factors.push('90日以上連絡なし'); riskScore += 3;
    } else if (result.daysSinceLastContact >= 60) {
      factors.push('60日以上連絡なし'); riskScore += 2;
    } else if (result.daysSinceLastContact >= 30) {
      riskScore += 1;
    }
  }

  if (result.totalContacts <= 1 && result.daysSinceLastContact !== null && result.daysSinceLastContact >= 30) {
    factors.push('入会後ほぼ連絡なし'); riskScore += 2;
  }

  if (result.actionBreakdown.questions === 0 && result.actionBreakdown.actions === 0) {
    factors.push('質問・行動ログが皆無'); riskScore += 1;
  }

  if (riskScore >= 5) result.churnRisk = 'high';
  else if (riskScore >= 2) result.churnRisk = 'medium';
  else result.churnRisk = 'low';
  result.churnFactors = factors;

  return result;
}

/**
 * 日付値を解析してDateオブジェクトを返す
 * GASのセルから取得した日付（Date型）や文字列に対応
 * @param {string|Date} dateValue - 日付値
 * @returns {Date|null} Dateオブジェクト or null
 */
function parseDate(dateValue) {
  if (!dateValue) return null;

  // 既にDateオブジェクトの場合
  if (dateValue instanceof Date) {
    return isNaN(dateValue.getTime()) ? null : new Date(dateValue);
  }

  var str = dateValue.toString().trim();
  if (str === '') return null;

  // yyyy/MM/dd または yyyy-MM-dd 形式
  var match = str.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (match) {
    var d = new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
    return isNaN(d.getTime()) ? null : d;
  }

  // その他のフォーマットをnew Dateで試行
  var fallback = new Date(str);
  return isNaN(fallback.getTime()) ? null : fallback;
}

/**
 * 日付値を表示用の文字列にフォーマットする
 * @param {string|Date} dateValue - 日付値
 * @returns {string} フォーマットされた日付文字列
 */
function formatDateValue(dateValue) {
  var d = parseDate(dateValue);
  if (!d) return dateValue.toString();

  var year = d.getFullYear();
  var month = ('0' + (d.getMonth() + 1)).slice(-2);
  var day = ('0' + d.getDate()).slice(-2);
  return year + '/' + month + '/' + day;
}

/**
 * 顧客データのH列（学習進捗）、K列（要注意フラグ）、M列（メモ）から
 * 月報・架電記録・メモを構造化して抽出する
 * @param {Object} customerData - 顧客データオブジェクト
 * @returns {string} 構造化されたノートテキスト（情報がなければ空文字）
 */
function extractStructuredNotes(customerData) {
  if (!customerData || !customerData.found) return '';

  var sections = [];

  // H列（学習進捗）から月報エントリを抽出
  if (customerData.progress) {
    var progressText = customerData.progress.toString().trim();
    var monthlyEntries = extractMonthlyEntries(progressText);
    if (monthlyEntries.length > 0) {
      var recentEntries = monthlyEntries.slice(-3);
      sections.push('【直近の月報/学習状況】');
      for (var i = 0; i < recentEntries.length; i++) {
        sections.push('  ' + recentEntries[i]);
      }
    }
  }

  // K列（要注意フラグ）から架電記録やフラグ情報を抽出
  if (customerData.flag) {
    var flagText = customerData.flag.toString().trim();
    if (flagText !== '要注意' && flagText.length > 3) {
      var callRecords = extractCallRecords(flagText);
      if (callRecords.length > 0) {
        sections.push('【架電/面談記録】');
        var recentCalls = callRecords.slice(-3);
        for (var j = 0; j < recentCalls.length; j++) {
          sections.push('  ' + recentCalls[j]);
        }
      } else {
        sections.push('【要注意メモ】 ' + flagText);
      }
    }
  }

  // M列（メモ）の要約
  if (customerData.memo) {
    var memoText = customerData.memo.toString().trim();
    if (memoText.length > 0) {
      var memoSummary = memoText.length > 200
        ? memoText.substring(0, 200) + '…'
        : memoText;
      sections.push('【顧客メモ】 ' + memoSummary);
    }
  }

  // 月報テキストから解約リスクキーワードを検出
  if (customerData.progress) {
    var progressLower = customerData.progress.toString().toLowerCase();
    var riskKeywords = ['やめ', '辞め', '退会', '解約', '返金', '進められていない',
                        '忙しくて', 'モチベーション', 'できていない', '不満', '難しい'];
    var detectedRisks = [];
    for (var r = 0; r < riskKeywords.length; r++) {
      if (progressLower.indexOf(riskKeywords[r]) !== -1) {
        detectedRisks.push(riskKeywords[r]);
      }
    }
    if (detectedRisks.length > 0) {
      sections.push('【月報リスクシグナル】 キーワード検出: ' + detectedRisks.join('、'));
    }
  }

  if (sections.length === 0) return '';
  return sections.join('\n') + '\n';
}

/**
 * テキストから月報エントリ（日付付きの記録）を抽出する
 * 「2026/01 〜」「1月: 〜」「■ 2026年1月」等のパターンを検出
 * @param {string} text - 学習進捗テキスト
 * @returns {Array<string>} 月報エントリの配列
 */
function extractMonthlyEntries(text) {
  if (!text) return [];

  var lines = text.split(/\n/);
  var entries = [];
  var currentEntry = '';

  var monthPattern = /^(?:■?\s*)?(?:\d{4}[\/\-年]\d{1,2}[月]?|(?:\d{1,2})月)/;

  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;

    if (monthPattern.test(line)) {
      if (currentEntry) entries.push(currentEntry);
      currentEntry = line;
    } else if (currentEntry) {
      currentEntry += ' ' + line;
    } else {
      currentEntry = line;
    }
  }
  if (currentEntry) entries.push(currentEntry);

  if (entries.length === 0 && text.length > 0) {
    var summary = text.length > 150 ? text.substring(0, 150) + '…' : text;
    entries.push(summary);
  }

  return entries;
}

/**
 * テキストから架電・面談記録を抽出する
 * @param {string} text - 要注意フラグ/架電テキスト
 * @returns {Array<string>} 架電記録の配列
 */
function extractCallRecords(text) {
  if (!text) return [];

  var lines = text.split(/\n/);
  var records = [];
  var currentRecord = '';

  var callPattern = /(?:架電|電話|面談|TEL|tel|通話|コール|1on1|ワンオンワン)|\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}/;

  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;

    if (callPattern.test(line)) {
      if (currentRecord) records.push(currentRecord);
      currentRecord = line;
    } else if (currentRecord) {
      currentRecord += ' ' + line;
    }
  }
  if (currentRecord) records.push(currentRecord);

  return records;
}

// ===================================================================
// 既存データの会話履歴一括取り込み
// ===================================================================

/**
 * サポート対応シート + アーカイブシートの全データを
 * 会話履歴SSに一括で取り込む（1行=1顧客方式）
 */
function backfillHistoryFromSupport() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var allSheets = ss.getSheets();
  var allRows = [];

  for (var s = 0; s < allSheets.length; s++) {
    var sheetName = allSheets[s].getName();
    if (sheetName !== SHEET_NAMES.SUPPORT && sheetName.indexOf('アーカイブ_') !== 0) continue;

    var sheet = allSheets[s];
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) continue;

    var data = sheet.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();
    for (var i = 0; i < data.length; i++) {
      var planName = data[i][COL.PLAN - 1] ? data[i][COL.PLAN - 1].toString().trim() : '';
      var customerName = data[i][COL.NAME - 1] ? data[i][COL.NAME - 1].toString().trim() : '';
      var message = data[i][COL.MESSAGE - 1] ? data[i][COL.MESSAGE - 1].toString().trim() : '';
      var draft = data[i][COL.DRAFT - 1] ? data[i][COL.DRAFT - 1].toString().trim() : '';
      var timestamp = data[i][COL.TIMESTAMP - 1];

      if (!customerName || !message || !planName) continue;

      var timeStr = '';
      if (timestamp instanceof Date) {
        timeStr = Utilities.formatDate(timestamp, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      } else if (timestamp) {
        var parsed = parseDate(timestamp.toString());
        timeStr = parsed ? Utilities.formatDate(parsed, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') : '不明';
      }

      allRows.push({ plan: planName, name: customerName, msg: message, draft: draft, time: timeStr, ts: timestamp });
    }
  }

  if (allRows.length === 0) { showAlert('取り込み対象のデータがありません。'); return; }

  allRows.sort(function(a, b) {
    var ta = a.ts instanceof Date ? a.ts.getTime() : 0;
    var tb = b.ts instanceof Date ? b.ts.getTime() : 0;
    return ta - tb;
  });

  // 顧客ごとに会話ログを構築
  var customerLogs = {};
  for (var r = 0; r < allRows.length; r++) {
    var row = allRows[r];
    var key = row.plan + '::' + row.name;
    if (!customerLogs[key]) customerLogs[key] = { plan: row.plan, name: row.name, lines: [], count: 0 };
    customerLogs[key].lines.push('[' + row.time + '] 客: ' + row.msg.replace(/\n/g, ' '));
    customerLogs[key].count++;
    if (row.draft) {
      customerLogs[key].lines.push('[' + row.time + '] SP: ' + row.draft.replace(/\n/g, ' '));
    }
  }

  var totalCustomers = 0;
  var keys = Object.keys(customerLogs);
  for (var k = 0; k < keys.length; k++) {
    var cust = customerLogs[keys[k]];
    var convLog = trimConvLog_(cust.lines.join('\n'), CONV_LOG_MAX_LINES);
    var histSheet = getHistorySheet_(cust.plan);
    if (!histSheet) continue;

    var existingRow = findCustomerHistoryRow_(histSheet, cust.name);
    if (existingRow !== -1) {
      var currentLog = histSheet.getRange(existingRow, HIST_COL.CONV_LOG).getValue() || '';
      var merged = currentLog ? currentLog + '\n' + convLog : convLog;
      histSheet.getRange(existingRow, HIST_COL.CONV_LOG).setValue(trimConvLog_(merged, CONV_LOG_MAX_LINES));
      var currentCount = parseInt(histSheet.getRange(existingRow, HIST_COL.MSG_COUNT).getValue()) || 0;
      histSheet.getRange(existingRow, HIST_COL.MSG_COUNT).setValue(currentCount + cust.count);
    } else {
      var nowDate = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
      histSheet.appendRow([cust.name, '', cust.plan, nowDate, cust.count, convLog, '']);
    }
    totalCustomers++;
  }

  showAlert('会話履歴の一括取り込み完了\n\n顧客数: ' + totalCustomers + '件');
}

/**
 * セル値の不要な改行を整理する
 * 【☆\n4】→【☆4】のような壊れた改行を修正
 */
function cleanCellValue_(val) {
  if (!val) return '';
  var s = val.toString();
  // 全ての改行を統一
  s = s.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  // 【☆\n4】→【☆4】 のパターンを修正（☆★の後の改行を除去）
  s = s.replace(/☆\s*\n\s*/g, '☆');
  s = s.replace(/★\s*\n\s*/g, '★');
  // 【の後、】の前の改行を除去
  s = s.replace(/【\s*\n\s*/g, '【');
  s = s.replace(/\s*\n\s*】/g, '】');
  // （の後、）の前の改行を除去
  s = s.replace(/（\s*\n\s*/g, '（');
  s = s.replace(/\(\s*\n\s*/g, '(');
  s = s.replace(/\s*\n\s*）/g, '）');
  s = s.replace(/\s*\n\s*\)/g, ')');
  // 連続改行を1つに
  s = s.replace(/\n{2,}/g, '\n');
  return s.trim();
}
