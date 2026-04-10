/**
 * sheetUtils.gs
 * スプレッドシート操作ユーティリティ、顧客DB検索、初期セットアップ
 */

// ===================================================================
// 基本ユーティリティ
// ===================================================================

/**
 * Lステップ登録IDからトーク画面URLを生成する
 * リンク生成を1箇所に集約し、URL不整合を防止
 * @param {string} regId - Lステップ登録ID（member ID）
 * @returns {string} LステップトークURL（regIdが空なら空文字）
 */
function buildLstepTalkUrl_(regId) {
  if (!regId) return '';
  return 'https://manager.linestep.net/line/visual?member=' + regId;
}

/**
 * 日別シートが新レイアウト（14列: L=一時返信）か旧レイアウト（13列: L=済み）かを判定する
 * @param {Sheet} sheet - 日別シート
 * @returns {boolean} true=新レイアウト
 */
function isDailySheetNewLayout_(sheet) {
  try {
    var lastCol = sheet.getLastColumn();
    if (lastCol < 12) return false;
    var header = sheet.getRange(1, 1, 1, Math.min(lastCol, 15)).getValues()[0];
    return header.indexOf('一時返信') !== -1;
  } catch (_) {
    return false;
  }
}

/**
 * 日別シートからデータを読み込み、新レイアウト（14列）に正規化して返す。
 * 旧レイアウト（13列: L=済み, M=メモ）のシートも自動検出して対応する。
 * @param {Sheet} sheet - 日別シート
 * @returns {Array} 正規化された2次元配列（14列: A〜N）
 */
function readDailySheetNormalized_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) return [];

  if (isDailySheetNewLayout_(sheet)) {
    var readCols = Math.min(lastCol, DAILY_TOTAL_COLS);
    var data = sheet.getRange(2, 1, lastRow - 1, readCols).getValues();
    if (readCols < DAILY_TOTAL_COLS) {
      for (var p = 0; p < data.length; p++) {
        while (data[p].length < DAILY_TOTAL_COLS) data[p].push('');
      }
    }
    return data;
  }

  var actualCols = Math.min(lastCol, 13);
  if (actualCols < 1) return [];
  var oldData = sheet.getRange(2, 1, lastRow - 1, actualCols).getValues();
  var newData = [];
  for (var i = 0; i < oldData.length; i++) {
    var row = [];
    for (var c = 0; c < 11; c++) row.push(c < actualCols ? oldData[i][c] : '');
    row.push(false);
    row.push(actualCols > 11 ? (oldData[i][11] || false) : false);
    row.push(actualCols > 12 ? (oldData[i][12] || '') : '');
    newData.push(row);
  }
  return newData;
}

/**
 * 旧レイアウトの日別シートで編集されたカラム番号を新レイアウトに変換する
 * @param {Sheet} sheet - 日別シート
 * @param {number} col - 編集されたカラム番号（1始まり）
 * @returns {number} 新レイアウトでのカラム番号
 */
function mapEditColumnToNew_(sheet, col) {
  if (isDailySheetNewLayout_(sheet)) return col;
  if (col >= 12) return col + 1;
  return col;
}

/**
 * 新レイアウトの論理列番号を、実際のシート上の列番号に変換する
 * 旧レイアウトではL(一時返信)が存在しないため、REPLIED以降を1つ前にずらす
 * @param {Sheet} sheet - 日別シート
 * @param {number} newCol - 新レイアウトでの列番号（1始まり）
 * @returns {number} 実際のシート上の列番号
 */
function getActualDailyCol_(sheet, newCol) {
  if (isDailySheetNewLayout_(sheet)) return newCol;
  if (newCol <= 11) return newCol;
  return newCol - 1;
}

/**
 * シートを取得する（見つからなければエラー）
 * @param {string} sheetName - シート名
 * @returns {Sheet} シート
 */
function getSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('シート「' + sheetName + '」が見つかりません。');
  }
  return sheet;
}

/**
 * シートの末尾に1行追加する
 * @param {string} sheetName - シート名
 * @param {Array} rowData - 追加するデータの配列
 */
function appendRow(sheetName, rowData) {
  var sheet = getSheet(sheetName);
  sheet.appendRow(rowData);
}

/**
 * 指定シートの指定行・列のセルを更新する
 * @param {string} sheetName - シート名
 * @param {number} row - 行番号（1始まり）
 * @param {number} col - 列番号（1始まり）
 * @param {*} value - 設定する値
 */
function setCellValue(sheetName, row, col, value) {
  var sheet = getSheet(sheetName);
  sheet.getRange(row, col).setValue(value);
}

/**
 * 指定シートの指定行・列のセルの値を取得する
 * @param {string} sheetName - シート名
 * @param {number} row - 行番号（1始まり）
 * @param {number} col - 列番号（1始まり）
 * @returns {*} セルの値
 */
function getCellValue(sheetName, row, col) {
  var sheet = getSheet(sheetName);
  return sheet.getRange(row, col).getValue();
}

// ===================================================================
// サポート対応シート操作
// ===================================================================

/**
 * サポート対応シートから未返信のメッセージを取得する
 * @returns {Array} 未返信メッセージのリスト
 */
function getUnrepliedMessages() {
  var sheet = getSheet(SHEET_NAMES.SUPPORT);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var data = sheet.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();
  var messages = [];

  for (var i = 0; i < data.length; i++) {
    var status = data[i][COL.STATUS - 1];
    if (status !== true && data[i][COL.MESSAGE - 1] && !data[i][COL.DRAFT - 1]) {
      messages.push({
        row: i + 2,
        plan: data[i][COL.PLAN - 1],
        timestamp: data[i][COL.TIMESTAMP - 1],
        customerName: data[i][COL.NAME - 1],
        lineName: data[i][COL.LINE_NAME - 1],
        message: data[i][COL.MESSAGE - 1],
        staff: data[i][COL.STAFF - 1]
      });
    }
  }

  return messages;
}

/**
 * サポート対応シートの指定行にAI出力を書き込む
 * 日別シートが存在すれば同時に反映する
 * @param {number} row - 行番号
 * @param {Object} aiResult - AI生成結果
 */
function writeAIOutput(row, aiResult) {
  var sheet = getSheet(SHEET_NAMES.SUPPORT);
  sheet.getRange(row, COL.INTENT, 1, 4).setValues([[
    aiResult.intentSummary,
    aiResult.draft,
    aiResult.urgency,
    aiResult.action
  ]]);

  try {
    syncAIOutputToDailySheet_(row, aiResult);
  } catch (e) {
    Logger.log('日別シートAI反映エラー（サポート対応シートは更新済み）: ' + e.message);
  }
}

/**
 * ステータスを「返信済み」にマークする
 * @param {number} row - 行番号
 */
function markAsReplied(row) {
  setCellValue(SHEET_NAMES.SUPPORT, row, COL.STATUS, true);
}

/**
 * サポート対応シートにメッセージを追加する（Webhook用）
 * 同時に当日の日別シートにもリアルタイム追記する
 * @param {Object} msgData - メッセージデータ
 * @returns {number} 追加された行番号
 */
function addIncomingMessage(msgData) {
  var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
  var rowData = new Array(TOTAL_COLS);
  for (var i = 0; i < TOTAL_COLS; i++) rowData[i] = '';

  rowData[COL.PLAN - 1] = msgData.plan || '';
  rowData[COL.TIMESTAMP - 1] = now;
  rowData[COL.NAME - 1] = msgData.customerName || '';
  rowData[COL.LINE_NAME - 1] = msgData.lineName || '';
  rowData[COL.MESSAGE - 1] = msgData.message || '';
  rowData[COL.STATUS - 1] = false;
  rowData[COL.USER_ID - 1] = msgData.userId || '';
  if (msgData.handoff) {
    rowData[COL.STAFF - 1] = msgData.handoff;
  }

  var sheet = getSheet(SHEET_NAMES.SUPPORT);
  sheet.appendRow(rowData);
  var supportRow = sheet.getLastRow();

  try {
    appendToDailySheet_(msgData, now, supportRow);
  } catch (e) {
    Logger.log('日別シート追記エラー（サポート対応シートは記録済み）: ' + e.message);
  }

  return supportRow;
}

/**
 * メッセージ内の緊急キーワードを検出する（API不要・即時判定）
 * @param {string} message - 受信メッセージ
 * @returns {Object} { isUrgent: boolean, reason: string }
 */
function detectUrgencyKeywords(message) {
  if (!message) return { isUrgent: false, reason: '' };
  var text = message.toString().toLowerCase();

  var patterns = [
    { keywords: ['解約', '退会', '契約解除', 'キャンセルしたい', '解除したい'], reason: '解約・退会の意図' },
    { keywords: ['返金', '返金してほしい', '返金して', 'お金返して', '払い戻し'], reason: '返金の要望' },
    { keywords: ['辞めたい', 'やめたい', '辞めます', 'やめます',
                  '続けられない', '続けたくない',
                  '続けることが難しい', '継続が難しい', '継続できない',
                  '続けられそうにない', '続けるのが難しい',
                  '支払いが厳しい', '支払いが難しい', '払えない', '払っていけない',
                  '休会したい'], reason: '退会・継続困難の意図' },
    { keywords: ['消費者センター', '消費者庁', '弁護士', '訴訟', '裁判',
                  '通報', '相談窓口'], reason: '法的対応の示唆' },
    { keywords: ['詐欺', '騙された', 'だまされた', 'ぼったくり', '悪徳'], reason: '強い不満・クレーム' },
    { keywords: ['クーリングオフ', 'クーリング・オフ'], reason: 'クーリングオフの要望' }
  ];

  for (var i = 0; i < patterns.length; i++) {
    for (var j = 0; j < patterns[i].keywords.length; j++) {
      if (text.indexOf(patterns[i].keywords[j]) !== -1) {
        return { isUrgent: true, reason: patterns[i].reason };
      }
    }
  }

  return { isUrgent: false, reason: '' };
}

// ===================================================================
// 自動入力（onEditトリガーから呼ばれる）
// ===================================================================

/**
 * セル編集時の自動入力処理
 * @param {Object} e - onEditイベントオブジェクト
 */
function handleEdit(e) {
  var sheet = e.source.getActiveSheet();
  var sheetName = sheet.getName();

  // 日別シートの処理は onEditInstallable から直接 handleDailySheetEdit_ を呼ぶ
  if (/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) return;

  if (sheetName !== SHEET_NAMES.SUPPORT) return;

  var range = e.range;
  var row = range.getRow();
  var col = range.getColumn();

  if (row < 2) return;

  // 顧客名（C列）が入力されたらプラン名・LINE表示名を自動入力
  if (col === COL.NAME) {
    autoFillCustomerInfo(sheet, row);
  }

  // メッセージ（E列）が入力されたらチェックボックスを未チェック（false）にセット
  if (col === COL.MESSAGE) {
    var message = sheet.getRange(row, COL.MESSAGE).getValue();
    var currentStatus = sheet.getRange(row, COL.STATUS).getValue();
    if (message && message.toString().trim() !== '' && currentStatus !== true && currentStatus !== false) {
      sheet.getRange(row, COL.STATUS).insertCheckboxes();
      sheet.getRange(row, COL.STATUS).setValue(false);
      var currentTimestamp = sheet.getRange(row, COL.TIMESTAMP).getValue();
      if (!currentTimestamp) {
        var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
        sheet.getRange(row, COL.TIMESTAMP).setValue(now);
      }
      // 担当者は手動設定（自動セットしない）
    }
  }

  // ステータス（J列）がチェックされたら、会話履歴を最終送信版で更新 + AI採用率を記録
  if (col === COL.STATUS) {
    var newStatus = sheet.getRange(row, COL.STATUS).getValue();
    if (newStatus === true) {
      var custName = sheet.getRange(row, COL.NAME).getValue();
      var plan = sheet.getRange(row, COL.PLAN).getValue();
      var finalReply = sheet.getRange(row, COL.DRAFT).getValue();
      if (custName && plan && finalReply) {
        try {
          updateHistoryWithFinalReply(
            custName.toString().trim(),
            plan.toString().trim(),
            finalReply.toString().trim()
          );
        } catch (histErr) {
          Logger.log('最終回答の履歴更新エラー: ' + histErr.message);
        }

        try {
          trackAIAdoptionRate(row, sheet);
        } catch (trackErr) {
          Logger.log('AI採用率トラッキングエラー: ' + trackErr.message);
        }
      }
    }
  }
}

/**
 * 日別シートの返信ずみチェックボックス操作時の自動送信処理
 * J列（返信内容[人間]）に内容がある状態でN列（返信ずみ）をチェック → LステップAPI経由で自動送信
 */
function handleDailySheetEdit_(e, sheet) {
  var range = e.range;
  var row = range.getRow();
  var rawCol = range.getColumn();
  var col = mapEditColumnToNew_(sheet, rawCol);

  if (row < 2) return;

  // A列（担当者）が編集された → 同一顧客の全行に反映
  if (col === DAILY_COL.STAFF) {
    var newStaff = String(range.getValue()).trim();
    if (newStaff) {
      var name = String(sheet.getRange(row, DAILY_COL.NAME).getValue()).trim();
      var lineName = String(sheet.getRange(row, DAILY_COL.LINE_NAME).getValue()).trim();
      var plan = String(sheet.getRange(row, DAILY_COL.PLAN).getValue()).trim();
      var lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        var allData = sheet.getRange(2, 1, lastRow - 1, DAILY_COL.LINE_NAME).getValues();
        for (var s = 0; s < allData.length; s++) {
          var r2 = s + 2;
          if (r2 === row) continue;
          var rName = normalizeNameForMatch_(String(allData[s][DAILY_COL.NAME - 1]));
          var rLn = normalizeNameForMatch_(String(allData[s][DAILY_COL.LINE_NAME - 1]));
          var rPlan = String(allData[s][DAILY_COL.PLAN - 1]).trim();
          var rStaff = String(allData[s][DAILY_COL.STAFF - 1]).trim();
          if (rPlan !== plan) continue;
          if (rStaff) continue;
          if (normalizeNameForMatch_(name) === rName || normalizeNameForMatch_(lineName) === rLn) {
            sheet.getRange(r2, DAILY_COL.STAFF).setValue(newStaff);
          }
        }
      }
    }
    return;
  }

  // J列（意図/緊急度）が編集された → 方向性としてAI回答を再生成
  if (col === DAILY_COL.INTENT) {
    handleIntentEdit_(sheet, row);
    return;
  }

  if (col !== DAILY_COL.REPLIED) return;

  var newValue = range.getValue();
  if (newValue !== true) return;

  // 重複送信防止（同一行を5秒以内に再送しない）
  var cache = CacheService.getScriptCache();
  var lockKey = 'daily_send_' + sheet.getName() + '_' + row;
  if (cache.get(lockKey)) return;
  cache.put(lockKey, '1', 5);

  var humanReply = String(sheet.getRange(row, DAILY_COL.HUMAN_REPLY).getValue()).trim();
  if (!humanReply) {
    var customerName = String(sheet.getRange(row, DAILY_COL.NAME).getValue()).trim();
    var plan = String(sheet.getRange(row, DAILY_COL.PLAN).getValue()).trim();
    var userId = String(sheet.getRange(row, DAILY_COL.USER_ID).getValue()).trim();
    var checkedCount = batchCheckSameCustomer_(sheet, row, customerName, plan, userId);
    var msg = customerName + 'さん: 対応済み（送信なし）';
    if (checkedCount > 0) msg += '  関連' + checkedCount + '行も対応済みに';
    SpreadsheetApp.getActiveSpreadsheet().toast(msg, '対応完了', 3);
    sortDailySheet_(sheet);
    return;
  }

  var userId = String(sheet.getRange(row, DAILY_COL.USER_ID).getValue()).trim();
  var plan = String(sheet.getRange(row, DAILY_COL.PLAN).getValue()).trim();
  var customerName = String(sheet.getRange(row, DAILY_COL.NAME).getValue()).trim();
  var lineName = String(sheet.getRange(row, DAILY_COL.LINE_NAME).getValue()).trim();
  var staffName = String(sheet.getRange(row, DAILY_COL.STAFF).getValue()).trim();

  if (!userId) {
    // 同一顧客の他の行からuserIdを探す（食い違いチェック付き）
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var allData = sheet.getRange(2, 1, lastRow - 1, DAILY_COL.LINE_NAME).getValues();
      var foundUids = [];
      for (var s = 0; s < allData.length; s++) {
        if (s + 2 === row) continue;
        var sName = String(allData[s][DAILY_COL.NAME - 1]).trim();
        var sPlan = String(allData[s][DAILY_COL.PLAN - 1]).trim();
        var sUid = String(allData[s][DAILY_COL.USER_ID - 1]).trim();
        if (sUid && sName === customerName && sPlan === plan) {
          if (foundUids.indexOf(sUid) === -1) foundUids.push(sUid);
        }
      }
      if (foundUids.length === 1) {
        userId = foundUids[0];
        sheet.getRange(row, DAILY_COL.USER_ID).setValue(userId);
      } else if (foundUids.length > 1) {
        SpreadsheetApp.getActiveSpreadsheet().toast(
          customerName + 'さんに複数の異なるuserIdがあります。B列を確認してください。', '送信中止', 5
        );
        range.setValue(false);
        return;
      }
    }
  }
  if (!userId) {
    userId = resolveUserId_(customerName, lineName, plan);
  }
  if (!userId) {
    SpreadsheetApp.getActiveSpreadsheet().toast('LINE userIdが見つかりません（顧客: ' + customerName + '）', '送信エラー', 5);
    range.setValue(false);
    return;
  }

  try {
    var result = sendMessageWithFallback_(userId, humanReply, plan, staffName);
    if (result.sent) {
      var ts = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MM/dd HH:mm');
      var actualNotesCol = getActualDailyCol_(sheet, DAILY_COL.NOTES);
      var existing = String(sheet.getRange(row, actualNotesCol).getValue());
      var note = existing
        ? existing + '\n[' + ts + '] 自動送信済(' + (result.via || 'unknown') + ')'
        : '[' + ts + '] 自動送信済(' + (result.via || 'unknown') + ')';
      sheet.getRange(row, actualNotesCol).setValue(note);

      // 同一顧客の未返信行を全てチェック済みにする
      var checkedCount = batchCheckSameCustomer_(sheet, row, customerName, plan, userId);

      var msg = customerName + 'さんに送信しました（' + (result.via || '') + '）';
      if (checkedCount > 0) msg += '  関連' + checkedCount + '行も返信済みに';
      SpreadsheetApp.getActiveSpreadsheet().toast(msg, '送信完了', 3);

      if (customerName && plan) {
        try { updateHistoryWithFinalReply(customerName, plan, humanReply); } catch (_) {}
      }
      sortDailySheet_(sheet);
    } else {
      SpreadsheetApp.getActiveSpreadsheet().toast('送信失敗: ' + (result.error || '不明なエラー'), '送信エラー', 5);
      range.setValue(false);
    }
  } catch (err) {
    SpreadsheetApp.getActiveSpreadsheet().toast('送信エラー: ' + err.message, '送信エラー', 5);
    range.setValue(false);
  }
}

/**
 * 日別シートをソートする（3段階: 最新未返信→古い未返信→返信済み）
 *
 * 同一顧客の未返信が複数ある場合、最新メッセージだけが上部に残り、
 * 古いメッセージは返信済みの直前（中間エリア）に移動する。
 *
 * ソート順:
 *   0 = 未返信（顧客ごとの最新メッセージ） → 最上部
 *   1 = 未返信（同一顧客の古いメッセージ） → 中間
 *   2 = 返信済み → 最下部
 * 各グループ内はタイムスタンプ昇順。
 *
 * ヘルパー列（O列=15列目）に優先度を一時書き込みし、
 * シート組み込みsortで書式・RichText・チェックボックスを維持する。
 */
function sortDailySheet_(sheet) {
  try {
    var lastRow = sheet.getLastRow();
    if (lastRow < 3) return;

    var data = readDailySheetNormalized_(sheet);

    // 顧客キー → 最新タイムスタンプ（未返信のみ）
    var customerLatest = {};
    for (var i = 0; i < data.length; i++) {
      if (data[i][DAILY_COL.REPLIED - 1] === true) continue;
      var msg = String(data[i][DAILY_COL.MESSAGE - 1] || '').trim();
      if (!msg) continue;

      var uid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
      var name = String(data[i][DAILY_COL.NAME - 1]).trim();
      var plan = String(data[i][DAILY_COL.PLAN - 1]).trim();
      var key = (uid || name) + '|' + plan;

      var ts = data[i][DAILY_COL.TIMESTAMP - 1];
      var time = ts instanceof Date ? ts.getTime() : new Date(ts).getTime();
      if (isNaN(time)) time = 0;

      if (!customerLatest[key] || time > customerLatest[key]) {
        customerLatest[key] = time;
      }
    }

    // ヘルパー列に優先度を書き込み（実際のシート列数+1に配置）
    var actualLastCol = isDailySheetNewLayout_(sheet) ? 15 : 14;
    var SORT_HELPER_COL = actualLastCol + 1;
    var sortValues = [];
    for (var j = 0; j < data.length; j++) {
      if (data[j][DAILY_COL.REPLIED - 1] === true) {
        sortValues.push([2]);
        continue;
      }
      var uid2 = String(data[j][DAILY_COL.USER_ID - 1]).trim();
      var name2 = String(data[j][DAILY_COL.NAME - 1]).trim();
      var plan2 = String(data[j][DAILY_COL.PLAN - 1]).trim();
      var key2 = (uid2 || name2) + '|' + plan2;

      var ts2 = data[j][DAILY_COL.TIMESTAMP - 1];
      var time2 = ts2 instanceof Date ? ts2.getTime() : new Date(ts2).getTime();
      if (isNaN(time2)) time2 = 0;

      sortValues.push([customerLatest[key2] === time2 ? 0 : 1]);
    }

    sheet.getRange(2, SORT_HELPER_COL, lastRow - 1, 1).setValues(sortValues);

    var range = sheet.getRange(2, 1, lastRow - 1, SORT_HELPER_COL);
    range.sort([
      { column: SORT_HELPER_COL, ascending: true },
      { column: DAILY_COL.TIMESTAMP, ascending: true }
    ]);

    sheet.getRange(2, SORT_HELPER_COL, lastRow - 1, 1).clearContent();
  } catch (e) {
    Logger.log('ソートエラー（無視可）: ' + e.message);
  }
}

/**
 * H列（意図/緊急度）の編集をトリガーにAI回答を再生成する
 * H列の内容を方向性として使い、I列のみ更新する（H列は書き換えないのでループしない）
 */
function handleIntentEdit_(sheet, row) {
  var direction = String(sheet.getRange(row, DAILY_COL.INTENT).getValue()).trim();
  if (!direction) return;

  // 返信済みの行は処理しない
  var replied = sheet.getRange(row, DAILY_COL.REPLIED).getValue();
  if (replied === true) return;

  // 重複防止（5秒以内の再トリガーをブロック）
  var cache = CacheService.getScriptCache();
  var lockKey = 'intent_regen_' + sheet.getName() + '_' + row;
  if (cache.get(lockKey)) return;
  cache.put(lockKey, '1', 5);

  var customerName = String(sheet.getRange(row, DAILY_COL.NAME).getValue()).trim();
  var plan = String(sheet.getRange(row, DAILY_COL.PLAN).getValue()).trim();
  var staff = String(sheet.getRange(row, DAILY_COL.STAFF).getValue()).trim();
  var userId = String(sheet.getRange(row, DAILY_COL.USER_ID).getValue()).trim();
  var message = String(sheet.getRange(row, DAILY_COL.MESSAGE).getValue()).trim();

  if (!message) return;

  var combinedMessage = gatherUnrepliedMessages_(sheet, row, customerName, plan, userId);
  combinedMessage += '\n\n【スタッフからの指示】\n' + direction + '\nこの指示に従って回答を作成してください。';

  try {
    var result = generateDailyReply_(combinedMessage, customerName, plan, staff);
    // I列のみ更新（H列は触らない → ループ防止）
    sheet.getRange(row, DAILY_COL.AI_REPLY).setValue(result.draft);
    SpreadsheetApp.getActiveSpreadsheet().toast(customerName + 'さんのAI回答を再生成しました', '再生成完了', 3);
  } catch (e) {
    SpreadsheetApp.getActiveSpreadsheet().toast('再生成エラー: ' + e.message, 'エラー', 5);
  }
}

/**
 * 日別シート全体の複数メッセージハイライトを更新する
 * 同一顧客の未返信が2件以上ある場合、最新行をハイライト（薄紫）
 */
function refreshMultiMessageHighlights() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert('日別シート（YYYY/MM/DD形式）を開いてから実行してください。');
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_COL.REPLIED).getValues();

  // 顧客ごとの未返信行を収集（本名+LINE名+プランで統一キー）
  var customerRows = {};
  for (var i = 0; i < data.length; i++) {
    var replied = data[i][DAILY_COL.REPLIED - 1];
    if (replied === true) continue;

    var msg = String(data[i][DAILY_COL.MESSAGE - 1] || '').trim();
    if (!msg) continue;

    var name = String(data[i][DAILY_COL.NAME - 1]).trim();
    var lineName = String(data[i][DAILY_COL.LINE_NAME - 1]).trim();
    var plan = String(data[i][DAILY_COL.PLAN - 1]).trim();
    if (!name && !lineName) continue;
    var key = (name || lineName) + '|' + (lineName || name) + '|' + plan;

    if (!customerRows[key]) customerRows[key] = [];
    customerRows[key].push(i + 2);
  }

  // 全行のハイライト・イタリックをリセット
  var nameRange = sheet.getRange(2, DAILY_COL.NAME, lastRow - 1, 2);
  var backgrounds = nameRange.getBackgrounds();
  for (var b = 0; b < backgrounds.length; b++) {
    if (backgrounds[b][0] === '#e1bee7' || backgrounds[b][1] === '#e1bee7') {
      backgrounds[b][0] = null;
      backgrounds[b][1] = null;
    }
  }
  nameRange.setBackgrounds(backgrounds);

  // 複数メッセージ: 古い行をグレーアウト + 重要分類を最新行にバブルアップ
  var highlighted = 0;
  var priorityMap = { 'CANCEL': 1, 'SENSITIVE': 2, 'PAYMENT': 3 };

  for (var key in customerRows) {
    var rows = customerRows[key];
    if (rows.length < 2) continue;

    var latestRow = rows[rows.length - 1];
    var bestClassification = null;
    var bestPriority = 999;

    for (var ri = 0; ri < rows.length; ri++) {
      if (rows[ri] === latestRow) continue;

      var oldIntent = String(sheet.getRange(rows[ri], DAILY_COL.INTENT).getValue());
      var oldCls = null;
      if (oldIntent.indexOf('🔴') !== -1) oldCls = 'CANCEL';
      else if (oldIntent.indexOf('💰') !== -1) oldCls = 'PAYMENT';
      else if (oldIntent.indexOf('🟠') !== -1) oldCls = 'SENSITIVE';
      if (oldCls && priorityMap[oldCls] < bestPriority) {
        bestClassification = oldCls;
        bestPriority = priorityMap[oldCls];
      }

      sheet.getRange(rows[ri], 1, 1, DAILY_TOTAL_COLS)
        .setBackground('#eeeeee')
        .setFontColor('#9e9e9e')
        .setFontWeight('normal')
        .setFontStyle('normal');
    }

    if (bestClassification) {
      applyClassificationColor_(sheet, latestRow, bestClassification);
      var curIntent = String(sheet.getRange(latestRow, DAILY_COL.INTENT).getValue()).trim();
      if (!curIntent) {
        var bubbleLabels = {
          'CANCEL':    '🔴 解約・退会（前のメッセージで検知）→ 上長に相談',
          'PAYMENT':   '💰 支払い・契約（前のメッセージで検知）→ 人対応',
          'SENSITIVE': '🟠 感情ケア（前のメッセージで検知）→ 人対応'
        };
        sheet.getRange(latestRow, DAILY_COL.INTENT).setValue(bubbleLabels[bestClassification]);
      }
    }

    sheet.getRange(latestRow, DAILY_COL.NAME, 1, 2).setBackground('#e1bee7');
    highlighted++;
  }

  SpreadsheetApp.getActiveSpreadsheet().toast(
    highlighted + '名の最新行をハイライトしました', 'ハイライト更新', 3
  );
}

/**
 * 同一顧客の未返信行をまとめて返信済みにする
 * userIdが一致、またはuserIdが空の場合は名前+プランで一致する行を対象
 * @returns {number} チェックした行数（送信行自身を除く）
 */
function batchCheckSameCustomer_(sheet, currentRow, customerName, plan, userId) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  var lineName = String(sheet.getRange(currentRow, DAILY_COL.LINE_NAME).getValue()).trim();
  var normName = normalizeNameForMatch_(customerName);
  var normLineName = normalizeNameForMatch_(lineName);

  var data = readDailySheetNormalized_(sheet);
  var actualRepliedCol = getActualDailyCol_(sheet, DAILY_COL.REPLIED);
  var checked = 0;

  for (var i = 0; i < data.length; i++) {
    var r = i + 2;
    if (r === currentRow) continue;

    var replied = data[i][DAILY_COL.REPLIED - 1];
    if (replied === true) continue;

    var rowUid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    var rowName = normalizeNameForMatch_(String(data[i][DAILY_COL.NAME - 1]));
    var rowLineName = normalizeNameForMatch_(String(data[i][DAILY_COL.LINE_NAME - 1]));
    var rowPlan = String(data[i][DAILY_COL.PLAN - 1]).trim();

    if (rowPlan !== plan) continue;

    var isSame = false;
    if (userId && rowUid && userId === rowUid) isSame = true;
    else if (normName && rowName && normName === rowName) isSame = true;
    else if (normLineName && rowLineName && normLineName === rowLineName) isSame = true;

    if (isSame) {
      sheet.getRange(r, actualRepliedCol).setValue(true);
      checked++;
    }
  }

  return checked;
}

function normalizeNameForMatch_(name) {
  if (!name) return '';
  return name.toString().trim().replace(/[\s　]+/g, '');
}

/**
 * 顧客名から顧客DB情報を自動入力する
 * @param {Sheet} sheet - サポート対応シート
 * @param {number} row - 行番号
 */
function autoFillCustomerInfo(sheet, row) {
  var customerName = sheet.getRange(row, COL.NAME).getValue();
  if (!customerName || customerName.toString().trim() === '') return;

  var customer = findCustomerByName(customerName.toString().trim());
  if (customer) {
    sheet.getRange(row, COL.PLAN).setValue(customer.plan);
    var currentLineName = sheet.getRange(row, COL.LINE_NAME).getValue();
    if (!currentLineName) {
      sheet.getRange(row, COL.LINE_NAME).setValue(customer.lineName || '');
    }
  }
}

// ===================================================================
// AI回答採用率トラッキング
// ===================================================================

/**
 * チェックボックスON時にAI回答が編集されたかどうかを記録する
 * 改善ログシートに「AI回答そのまま採用」or「スタッフ修正あり」を記録
 * @param {number} row - 行番号
 * @param {Sheet} sheet - サポート対応シート
 */
function trackAIAdoptionRate(row, sheet) {
  var notes = sheet.getRange(row, COL.NOTES).getValue();
  var draft = sheet.getRange(row, COL.DRAFT).getValue();
  var customerName = sheet.getRange(row, COL.NAME).getValue();

  if (!draft) return;

  var draftStr = draft.toString().trim();

  // L列（対応メモ）に採用/修正フラグを追記
  var adoptionTag = '';
  if (notes && notes.toString().indexOf('[AI') !== -1) return;

  // AI生成回答がエラーの場合はトラッキングしない
  if (draftStr.indexOf('【エラー】') === 0) return;

  // G列の内容がAI生成時から変更されたかどうかはonEditでは直接判定できないため、
  // 簡易判定: メモ欄に手動マーク or 回答にAI特有のパターンが残っているかで判定
  // より正確にはAI生成時のハッシュを保存して比較するが、ここではシンプルに記録
  var existingNotes = notes ? notes.toString() : '';
  var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MM/dd');
  adoptionTag = '[AI回答使用 ' + now + ']';

  sheet.getRange(row, COL.NOTES).setValue(
    existingNotes ? existingNotes + ' ' + adoptionTag : adoptionTag
  );
}

// ===================================================================
// 顧客DB検索
// ===================================================================

/**
 * 顧客名から顧客情報を全プランのDBから検索する
 * @param {string} customerName - 顧客名
 * @returns {Object|null} 顧客情報 or null
 */
function findCustomerByName(customerName) {
  var planNames = Object.keys(PLAN_SHEET_MAP);
  for (var p = 0; p < planNames.length; p++) {
    var planName = planNames[p];
    var dbSheetName = PLAN_SHEET_MAP[planName];
    try {
      var sheet = getSheet(dbSheetName);
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) continue;

      var data = sheet.getRange(2, 1, lastRow - 1, DB_TOTAL_COLS).getValues();
      for (var i = 0; i < data.length; i++) {
        if (data[i][DB_COL.NAME - 1] === customerName) {
          return buildCustomerObject(data[i], planName, dbSheetName, i + 2);
        }
      }
    } catch (e) {
      Logger.log('シート検索エラー（' + dbSheetName + '）: ' + e.message);
    }
  }
  return null;
}

/**
 * userId → 顧客情報のキャッシュ付き検索（Webhook処理のホットパス最適化）
 * TTL 5分。全シートスキャンを回避する
 * @param {string} userId - LINE userId
 * @param {string} [preferredPlan] - 優先検索するプラン名
 * @returns {Object|null} 顧客情報 or null
 */
function findCustomerByUserIdCached(userId, preferredPlan) {
  if (!userId) return null;

  var cache = CacheService.getScriptCache();
  var cacheKey = 'cust_uid_' + userId;
  var cached = cache.get(cacheKey);

  if (cached) {
    try {
      var data = JSON.parse(cached);
      return buildCustomerObject(data.rowData, data.planName, data.dbSheetName, data.row);
    } catch (e) {
      Logger.log('顧客キャッシュパースエラー: ' + e.message);
    }
  }

  var result = findCustomerByUserId(userId, preferredPlan);

  if (result) {
    try {
      var toCache = {
        rowData: buildCacheableRowData(result),
        planName: result.plan,
        dbSheetName: result.dbSheetName,
        row: result.row
      };
      var jsonStr = JSON.stringify(toCache);
      if (jsonStr.length < 90000) {
        cache.put(cacheKey, jsonStr, 300);
      }
    } catch (e) {
      Logger.log('顧客キャッシュ保存エラー: ' + e.message);
    }
  }

  return result;
}

/**
 * 顧客キャッシュを無効化する（userId保存時などに呼ぶ）
 * @param {string} userId - LINE userId
 */
function invalidateCustomerCache(userId) {
  if (!userId) return;
  try {
    CacheService.getScriptCache().remove('cust_uid_' + userId);
  } catch (e) {
    Logger.log('キャッシュ無効化エラー: ' + e.message);
  }
}

/**
 * 顧客データオブジェクトからキャッシュ用の配列データを構築する
 * （会話履歴は大きすぎるためキャッシュから除外）
 * @param {Object} customerData - 顧客データオブジェクト
 * @returns {Array} キャッシュ用の行データ配列
 */
function buildCacheableRowData(customerData) {
  var rowData = new Array(DB_TOTAL_COLS);
  for (var i = 0; i < rowData.length; i++) rowData[i] = '';
  rowData[DB_COL.LSTEP_ID - 1] = customerData.lstepId || '';
  rowData[DB_COL.REGISTER_ID - 1] = customerData.registerId || '';
  rowData[DB_COL.PLAN - 1] = customerData.plan || '';
  rowData[DB_COL.NAME - 1] = customerData.name || '';
  rowData[DB_COL.LINE_NAME - 1] = customerData.lineName || '';
  rowData[DB_COL.JOIN_DATE - 1] = customerData.joinDate || '';
  rowData[DB_COL.COURSE - 1] = customerData.course || '';
  rowData[DB_COL.PROGRESS - 1] = customerData.progress || '';
  rowData[DB_COL.PAYMENT - 1] = customerData.payment || '';
  rowData[DB_COL.STAFF - 1] = customerData.staff || '';
  rowData[DB_COL.FLAG - 1] = customerData.flag || '';
  rowData[DB_COL.LAST_CONTACT - 1] = customerData.lastContact || '';
  rowData[DB_COL.MEMO - 1] = customerData.memo || '';
  rowData[DB_COL.EMAIL - 1] = customerData.email || '';
  rowData[DB_COL.PHONE - 1] = customerData.phone || '';
  rowData[DB_COL.BIRTHDAY - 1] = customerData.birthday || '';
  rowData[DB_COL.LEARNING_STAGE - 1] = customerData.learningStage || '';
  return rowData;
}

/**
 * LINE userId（A列）から顧客情報を検索する
 * webhookPlanが指定されていればそのプランのDBを優先検索
 * @param {string} userId - LINE userId
 * @param {string} [preferredPlan] - 優先検索するプラン名
 * @returns {Object|null} 顧客情報 or null
 */
function findCustomerByUserId(userId, preferredPlan) {
  if (!userId) return null;

  var planNames = buildPlanSearchOrder(preferredPlan);

  for (var p = 0; p < planNames.length; p++) {
    var planName = planNames[p];
    var dbSheetName = PLAN_SHEET_MAP[planName];
    try {
      var sheet = getSheet(dbSheetName);
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) continue;

      var data = sheet.getRange(2, 1, lastRow - 1, DB_TOTAL_COLS).getValues();
      for (var i = 0; i < data.length; i++) {
        if (String(data[i][DB_COL.LSTEP_ID - 1]).trim() === userId) {
          return buildCustomerObject(data[i], planName, dbSheetName, i + 2);
        }
      }
    } catch (e) {
      Logger.log('userId検索エラー（' + dbSheetName + '）: ' + e.message);
    }
  }
  return null;
}

/**
 * LINE表示名（E列）から顧客情報を検索する
 * webhookPlanが指定されていればそのプランのDBを優先検索
 * @param {string} lineName - LINE表示名
 * @param {string} [preferredPlan] - 優先検索するプラン名
 * @returns {Object|null} 顧客情報 or null
 */
function findCustomerByLineName(lineName, preferredPlan) {
  if (!lineName) return null;

  var planNames = buildPlanSearchOrder(preferredPlan);

  for (var p = 0; p < planNames.length; p++) {
    var planName = planNames[p];
    var dbSheetName = PLAN_SHEET_MAP[planName];
    try {
      var sheet = getSheet(dbSheetName);
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) continue;

      var data = sheet.getRange(2, 1, lastRow - 1, DB_TOTAL_COLS).getValues();
      for (var i = 0; i < data.length; i++) {
        if (data[i][DB_COL.LINE_NAME - 1] === lineName) {
          return buildCustomerObject(data[i], planName, dbSheetName, i + 2);
        }
      }
    } catch (e) {
      Logger.log('シート検索エラー（' + dbSheetName + '）: ' + e.message);
    }
  }
  return null;
}

/**
 * プラン検索順序を構築する（上位プラン優先）
 * アップセル済み顧客を正しいプランで検出するため、常に上位プランから検索する
 * @param {string} [preferredPlan] - Webhookから取得したプラン名（参考情報として使用）
 * @returns {Array<string>} プラン名の配列（上位→下位）
 */
function buildPlanSearchOrder(preferredPlan) {
  return ['PRM', 'ELT', 'STD', 'SPS'];
}

/**
 * 顧客データ行からオブジェクトを構築する
 * @param {Array} rowData - 顧客DBの1行データ
 * @param {string} planName - プラン名
 * @param {string} dbSheetName - DBシート名
 * @param {number} row - 行番号
 * @returns {Object} 顧客情報オブジェクト
 */
function buildCustomerObject(rowData, planName, dbSheetName, row) {
  return {
    found: true,
    plan: planName,
    dbSheetName: dbSheetName,
    row: row,
    lstepId: rowData[DB_COL.LSTEP_ID - 1] || '',
    registerId: rowData[DB_COL.REGISTER_ID - 1] || '',
    name: rowData[DB_COL.NAME - 1] || '',
    lineName: rowData[DB_COL.LINE_NAME - 1] || '',
    joinDate: rowData[DB_COL.JOIN_DATE - 1] || '',
    course: rowData[DB_COL.COURSE - 1] || '',
    progress: rowData[DB_COL.PROGRESS - 1] || '',
    payment: rowData[DB_COL.PAYMENT - 1] || '',
    staff: rowData[DB_COL.STAFF - 1] || '',
    flag: rowData[DB_COL.FLAG - 1] || '',
    lastContact: rowData[DB_COL.LAST_CONTACT - 1] || '',
    memo: rowData[DB_COL.MEMO - 1] || '',
    email: rowData[DB_COL.EMAIL - 1] || '',
    phone: rowData[DB_COL.PHONE - 1] || '',
    birthday: rowData[DB_COL.BIRTHDAY - 1] || '',
    learningStage: rowData[DB_COL.LEARNING_STAGE - 1] || '',
    csInstructor: rowData[DB_COL.CS_INSTRUCTOR - 1] || '',
    followPriority: rowData[DB_COL.FOLLOW_PRIORITY - 1] || '',
    csStatus: rowData[DB_COL.CS_STATUS - 1] || '',
    activeCourses: rowData[DB_COL.ACTIVE_COURSES - 1] || '',
    latestAction: rowData[DB_COL.LATEST_ACTION - 1] || '',
    totalLoginDays: rowData[DB_COL.TOTAL_LOGIN_DAYS - 1] || '',
    questionCount: rowData[DB_COL.QUESTION_COUNT - 1] || '',
    lastInterview: rowData[DB_COL.LAST_INTERVIEW - 1] || '',
    nextInterview: rowData[DB_COL.NEXT_INTERVIEW - 1] || ''
  };
}

// ===================================================================
// スタッフ関連
// ===================================================================

/**
 * 担当者一覧シートからスタッフ名のリストを取得する
 * @returns {Array<string>} スタッフ名のリスト
 */
function getStaffList() {
  try {
    var sheet = getSheet(SHEET_NAMES.STAFF);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    return data.map(function(row) { return row[0].toString().trim(); })
               .filter(function(name) { return name !== ''; });
  } catch (e) {
    return [];
  }
}

/**
 * メッセージ内にスタッフ名が含まれているか検出する
 * @param {string} message - メッセージテキスト
 * @returns {string|null} 検出されたスタッフ名 or null
 */
function detectStaffFromMessage(message) {
  if (!message) return null;
  var staffList = getStaffList();
  var msgText = message.toString();
  for (var i = 0; i < staffList.length; i++) {
    var pattern = staffList[i] + '(さん|先生|に|宛|へ)';
    if (msgText.match(new RegExp(pattern))) {
      return staffList[i];
    }
  }
  return null;
}

/**
 * 設定シートから本日の担当者を取得する
 * @returns {string} 担当者名（未設定の場合は空文字）
 */
function getTodayStaff() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    if (!settingsSheet) return '';

    var lastRow = settingsSheet.getLastRow();
    if (lastRow < 2) return '';

    var data = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === 'TODAY_STAFF') {
        return data[i][1] ? data[i][1].toString() : '';
      }
    }
    return '';
  } catch (e) {
    return '';
  }
}

// ===================================================================
// 初期セットアップ
// ===================================================================

/**
 * 初期セットアップ：必要なシートとヘッダーを作成する
 */
function setupSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();


  // 設定シート
  createSheetIfNotExists(ss, SHEET_NAMES.SETTINGS, [
    ['設定項目', '値'],
    ['OPENAI_API_KEY', ''],
    ['MODEL', 'gpt-5.4'],
    ['MODEL_HIGH', 'gpt-5.4'],
    ['MODEL_CLASSIFIER', 'gpt-5-mini'],
    ['MAX_TOKENS', '4000'],
    ['TEMPERATURE', '0.5'],
    ['HISTORY_LIMIT', '10'],
    ['LSTEP_WEBHOOK_URL_SPS', ''],
    ['LSTEP_WEBHOOK_URL_STD', ''],
    ['LSTEP_WEBHOOK_URL_ELT', ''],
    ['LSTEP_WEBHOOK_URL_PRM', ''],
    ['TODAY_STAFF', ''],
    ['LINE_CHANNEL_ACCESS_TOKEN_SPS', ''],
    ['LINE_CHANNEL_ACCESS_TOKEN_STD', ''],
    ['LINE_CHANNEL_ACCESS_TOKEN_ELT', ''],
    ['LINE_CHANNEL_ACCESS_TOKEN_PRM', ''],
    ['SKIP_KEYWORDS', '']
  ]);

  // サポート対応シート
  createSheetIfNotExists(ss, SHEET_NAMES.SUPPORT, [
    ['プラン名', '受信日時', '顧客名', 'LINE表示名', '受信メッセージ',
     '顧客の意図要約', 'AI生成回答案', '緊急度', '推奨アクション',
     'ステータス', '対応担当者', '対応メモ']
  ]);

  // 担当者一覧シート
  createSheetIfNotExists(ss, SHEET_NAMES.STAFF, [
    ['担当者名']
  ]);

  // 改善ログシート
  createSheetIfNotExists(ss, SHEET_NAMES.IMPROVEMENT_LOG, [
    ['日時', 'カテゴリ', '概要', '提案', '元メッセージ', '顧客名', 'ステータス']
  ]);

  // ナレッジシート（populate*() と同じヘッダーに統一）
  createSheetIfNotExists(ss, SHEET_NAMES.KB_FAQ, [
    ['ID', 'カテゴリ', '質問', '回答', '関連コース名', '関連リンク']
  ]);
  createSheetIfNotExists(ss, SHEET_NAMES.KB_STUDENT_SITE, [
    ['講座名', 'リンク', 'カテゴリ']
  ]);
  createSheetIfNotExists(ss, SHEET_NAMES.KB_SLS, [
    ['コース名', 'アクションマップ名', '登録リンク']
  ]);
  createSheetIfNotExists(ss, SHEET_NAMES.KB_OPS, [
    ['項目名', '対象プラン', '内容/リンク', 'メモ']
  ]);

  // プラン別顧客DBシート
  var dbHeader = [
    'LINE userId', 'Lステップ登録ID', 'プラン名', '顧客名', 'LINE表示名', '入会日',
    '受講コース/受講状況', '学習進捗', '支払い状況', '担当者',
    '要注意フラグ', '最終対応日', '顧客メモ',
    'メールアドレス', '電話番号', '生年月日', '学習ステージ'
  ];

  var planSheetConfigs = [
    { name: SHEET_NAMES.DB_SPS, plan: 'SPS', color: '#ea4335' },
    { name: SHEET_NAMES.DB_STD, plan: 'STD', color: '#4285f4' },
    { name: SHEET_NAMES.DB_ELT, plan: 'ELT', color: '#34a853' },
    { name: SHEET_NAMES.DB_PRM, plan: 'PRM', color: '#fbbc04' }
  ];

  planSheetConfigs.forEach(function(cfg) {
    var sheet = createSheetIfNotExists(ss, cfg.name, [dbHeader]);
    if (sheet) {
      sheet.setTabColor(cfg.color);
    }
  });

  // カレンダー予約シート
  var resHeader = ['取得日時', 'イベント名', '予約日時', '面談日時', 'ステータス', 'キャンセル日時', 'LINE表示名', 'LSTEP登録ID', '顧客名', 'プラン', '担当者', 'メモ', 'データソース'];
  var resSheet = createSheetIfNotExists(ss, SHEET_NAMES.CALENDAR_RESERVATION, [resHeader]);
  if (resSheet) {
    resSheet.setTabColor('#0d47a1');
    resSheet.setColumnWidth(1, 150);
    resSheet.setColumnWidth(2, 200);
    resSheet.setColumnWidth(3, 150);
    resSheet.setColumnWidth(4, 150);
    resSheet.setColumnWidth(5, 150);
    resSheet.setColumnWidth(6, 100);
    resSheet.setColumnWidth(7, 120);
    resSheet.setColumnWidth(8, 80);
    resSheet.setColumnWidth(9, 100);
    resSheet.setColumnWidth(10, 200);
    resSheet.setColumnWidth(11, 120);
  }

  // 名前照合マスタシート
  var nameMatchHeader = ['LINE表示名', 'LSTEP登録ID', '顧客名', 'プラン', '候補一覧', 'ステータス'];
  var nameMatchSheet = createSheetIfNotExists(ss, SHEET_NAMES.NAME_MATCH_MASTER, [nameMatchHeader]);
  if (nameMatchSheet) {
    nameMatchSheet.setTabColor('#ff6d00');
    nameMatchSheet.setColumnWidth(1, 200);
    nameMatchSheet.setColumnWidth(2, 130);
    nameMatchSheet.setColumnWidth(3, 150);
    nameMatchSheet.setColumnWidth(4, 100);
    nameMatchSheet.setColumnWidth(5, 350);
    nameMatchSheet.setColumnWidth(6, 100);
  }

  // 生Webhookログシート（doPost調査用）
  var rawLogHeader = ['受信日時', 'URLパラメータ', 'queryString', 'Content-Type', 'POSTボディ（先頭3000文字）', 'userId', 'plan', 'LINE名'];
  var rawLogSheet = createSheetIfNotExists(ss, '生Webhookログ', [rawLogHeader]);
  if (rawLogSheet) {
    rawLogSheet.setTabColor('#d50000');
    rawLogSheet.setColumnWidth(1, 150);
    rawLogSheet.setColumnWidth(2, 250);
    rawLogSheet.setColumnWidth(3, 200);
    rawLogSheet.setColumnWidth(4, 120);
    rawLogSheet.setColumnWidth(5, 800);
    rawLogSheet.setColumnWidth(6, 280);
    rawLogSheet.setColumnWidth(7, 50);
    rawLogSheet.setColumnWidth(8, 150);
  }

  // 面談記録関連の設定を追加（未設定の場合）
  ensureSettingExists(ss, 'INTERVIEW_SPREADSHEET_ID', '');
  ensureSettingExists(ss, 'INTERVIEW_DRIVE_FOLDER_ID', '');

  // 既存のDBシートを新フォーマットに移行
  planSheetConfigs.forEach(function(cfg) {
    migrateCustomerDB(ss, cfg.name);
  });

  // 既存の設定シートを最新のデフォルト値に更新
  updateSettingsDefaults(ss);

  // プルダウン・書式設定
  setupDropdowns(ss);
  setupConditionalFormatting(ss);

  SpreadsheetApp.getUi().alert(
    '初期セットアップが完了しました。\n\n'
    + '※SYSTEM_PROMPTはコードから自動読み込みされます（設定シートへの手動入力不要）。\n'
    + '※既存の顧客DBシートは自動的に新フォーマットに移行されます。\n'
    + '※設定シートのMODEL・MAX_TOKENS・TEMPERATUREは最新値に更新されます。\n\n'
    + '次の手順:\n'
    + '1. 設定シートにOpenAI APIキーを入力\n'
    + '2. 顧客DBシートに顧客情報を登録\n'
    + '3. ナレッジシート（FAQ・コース・運用）にデータを登録\n'
    + '4. メニューから「設定テスト」でAPI接続を確認'
  );
}

/**
 * 既存の設定シートのデフォルト値を最新に更新する
 * SYSTEM_PROMPTはコードから常に読み込むため、設定シートに残っている場合はクリアする
 * @param {Spreadsheet} ss - スプレッドシート
 */
function updateSettingsDefaults(ss) {
  var sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!sheet) return;

  var data = sheet.getDataRange().getValues();
  var updated = [];

  var defaults = {
    'MODEL': 'gpt-5.4',
    'MODEL_HIGH': 'gpt-5.4',
    'MODEL_CLASSIFIER': 'gpt-5-mini',
    'MAX_TOKENS': '4000',
    'TEMPERATURE': '0.5'
  };

  var existingKeys = {};
  for (var i = 1; i < data.length; i++) {
    var key = String(data[i][0]).trim();
    existingKeys[key] = true;

    if (defaults[key] !== undefined) {
      sheet.getRange(i + 1, 2).setValue(defaults[key]);
      updated.push(key);
    }

    if (key === 'SYSTEM_PROMPT') {
      sheet.getRange(i + 1, 1).setValue('SYSTEM_PROMPT（※未使用：コードから自動読み込み）');
      sheet.getRange(i + 1, 2).setValue('');
      updated.push('SYSTEM_PROMPT（クリア）');
    }
  }

  // 旧設定を削除（プラン別に変更されたもの）
  var oldKeys = ['LINE_CHANNEL_ACCESS_TOKEN', 'LSTEP_WEBHOOK_URL'];
  for (var o = 0; o < oldKeys.length; o++) {
    if (existingKeys[oldKeys[o]]) {
      var freshData = sheet.getDataRange().getValues();
      for (var k = 1; k < freshData.length; k++) {
        if (String(freshData[k][0]).trim() === oldKeys[o]) {
          sheet.deleteRow(k + 1);
          updated.push(oldKeys[o] + '（削除→プラン別に変更）');
          break;
        }
      }
    }
  }

  // 不足している設定項目を追加
  var requiredSettings = [
    ['MODEL_HIGH', 'gpt-5.4'],
    ['MODEL_CLASSIFIER', 'gpt-5-mini'],
    ['LSTEP_WEBHOOK_URL_SPS', ''],
    ['LSTEP_WEBHOOK_URL_STD', ''],
    ['LSTEP_WEBHOOK_URL_ELT', ''],
    ['LSTEP_WEBHOOK_URL_PRM', ''],
    ['LINE_CHANNEL_ACCESS_TOKEN_SPS', ''],
    ['LINE_CHANNEL_ACCESS_TOKEN_STD', ''],
    ['LINE_CHANNEL_ACCESS_TOKEN_ELT', ''],
    ['LINE_CHANNEL_ACCESS_TOKEN_PRM', ''],
    ['SKIP_KEYWORDS', ''],
    ['CALENDAR_ID', '']
  ];

  var refreshedData = sheet.getDataRange().getValues();
  var refreshedKeys = {};
  for (var r = 1; r < refreshedData.length; r++) {
    refreshedKeys[String(refreshedData[r][0]).trim()] = true;
  }

  for (var s = 0; s < requiredSettings.length; s++) {
    if (!refreshedKeys[requiredSettings[s][0]]) {
      sheet.appendRow(requiredSettings[s]);
      updated.push(requiredSettings[s][0] + '（追加）');
    }
  }

  if (updated.length > 0) {
    Logger.log('設定シートを更新しました: ' + updated.join(', '));
  }
}

/**
 * 既存の顧客DBシートを新しい列構成に移行する
 * 不足している列を会話履歴の手前に自動挿入する
 * @param {Spreadsheet} ss - スプレッドシート
 * @param {string} sheetName - DBシート名
 */
function migrateCustomerDB(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;

  var lastCol = sheet.getLastColumn();
  if (lastCol === 0) return;

  var header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  var existingHeaders = {};
  var historyColIndex = -1;
  for (var i = 0; i < header.length; i++) {
    var h = header[i].toString().trim();
    existingHeaders[h] = i + 1;
    if (h === '会話履歴') historyColIndex = i + 1;
  }

  // 「連絡先」→「メールアドレス」のリネーム
  if (existingHeaders['連絡先'] && !existingHeaders['メールアドレス']) {
    var contactCol = existingHeaders['連絡先'];
    sheet.getRange(1, contactCol).setValue('メールアドレス');
    existingHeaders['メールアドレス'] = contactCol;
    delete existingHeaders['連絡先'];
    Logger.log('シート「' + sheetName + '」: 「連絡先」→「メールアドレス」にリネーム');
  }

  // A列ヘッダーのリネーム（Lステップ登録ID → LINE userId）
  if (existingHeaders['Lステップ登録ID'] && !existingHeaders['LINE userId']) {
    sheet.getRange(1, 1).setValue('LINE userId');
    Logger.log('シート「' + sheetName + '」: A列ヘッダーを「LINE userId」にリネーム');
  }

  // 会話履歴の手前に不足列を挿入
  var missingColumns = [];
  if (!existingHeaders['生年月日']) missingColumns.push('生年月日');
  if (!existingHeaders['学習ステージ']) missingColumns.push('学習ステージ');
  if (!existingHeaders['電話番号']) missingColumns.push('電話番号');
  if (!existingHeaders['Lステップ登録ID'] || existingHeaders['Lステップ登録ID'] === 1) {
    if (!existingHeaders['Lステップ登録ID']) {
      missingColumns.push('Lステップ登録ID');
    }
  }

  if (missingColumns.length === 0) {
    Logger.log('シート「' + sheetName + '」は最新フォーマットです。移行不要。');
    return;
  }

  if (historyColIndex > 0) {
    sheet.insertColumnsBefore(historyColIndex, missingColumns.length);
    for (var j = 0; j < missingColumns.length; j++) {
      sheet.getRange(1, historyColIndex + j).setValue(missingColumns[j]);
    }

    var newHeaderRange = sheet.getRange(1, historyColIndex, 1, missingColumns.length);
    newHeaderRange.setFontWeight('bold');
    newHeaderRange.setBackground('#4a86c8');
    newHeaderRange.setFontColor('#ffffff');

    Logger.log('シート「' + sheetName + '」に列を追加しました: ' + missingColumns.join(', '));
  } else {
    var startCol = lastCol + 1;
    for (var k = 0; k < missingColumns.length; k++) {
      sheet.getRange(1, startCol + k).setValue(missingColumns[k]);
    }
    sheet.getRange(1, startCol + missingColumns.length).setValue('会話履歴');
    Logger.log('シート「' + sheetName + '」の末尾に列を追加しました: ' + missingColumns.join(', ') + ', 会話履歴');
  }
}

/**
 * プルダウンリストを設定する
 * @param {Spreadsheet} ss - スプレッドシート
 */
function setupDropdowns(ss) {
  var supportSheet = ss.getSheetByName(SHEET_NAMES.SUPPORT);
  if (!supportSheet) return;

  var planRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['SPS', 'STD', 'ELT', 'PRM'], true)
    .setAllowInvalid(false)
    .build();
  supportSheet.getRange('A2:A1000').setDataValidation(planRule);

  var urgencyRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['高', '中', '低'], true)
    .setAllowInvalid(true)
    .build();
  supportSheet.getRange('H2:H1000').setDataValidation(urgencyRule);

  // J列: チェックボックス（チェック = 返信済み）
  supportSheet.getRange('J2:J1000').insertCheckboxes();
}

/**
 * 条件付き書式を設定する
 * @param {Spreadsheet} ss - スプレッドシート
 */
function setupConditionalFormatting(ss) {
  var supportSheet = ss.getSheetByName(SHEET_NAMES.SUPPORT);
  if (!supportSheet) return;

  var highUrgencyRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$H2="高"')
    .setBackground('#fce4ec')
    .setRanges([supportSheet.getRange('A2:L1000')])
    .build();

  var repliedRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$J2=TRUE')
    .setBackground('#f5f5f5')
    .setFontColor('#9e9e9e')
    .setRanges([supportSheet.getRange('A2:L1000')])
    .build();

  var rules = supportSheet.getConditionalFormatRules();
  rules.push(highUrgencyRule);
  rules.push(repliedRule);
  supportSheet.setConditionalFormatRules(rules);
}

/**
 * シートが存在しなければ作成し、初期データを設定する
 * @param {Spreadsheet} ss - スプレッドシート
 * @param {string} sheetName - シート名
 * @param {Array[]} initialData - 初期データ（ヘッダー行含む）
 * @returns {Sheet|null} 新規作成した場合はシート、既存の場合はnull
 */
function createSheetIfNotExists(ss, sheetName, initialData) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (initialData && initialData.length > 0) {
      sheet.getRange(1, 1, initialData.length, initialData[0].length).setValues(initialData);
      var headerRange = sheet.getRange(1, 1, 1, initialData[0].length);
      headerRange.setFontWeight('bold');
      headerRange.setBackground('#4a86c8');
      headerRange.setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
    Logger.log('シート「' + sheetName + '」を作成しました。');
    return sheet;
  }
  return null;
}

/**
 * 設定シートに指定キーが存在しなければ追加する
 * @param {Spreadsheet} ss - スプレッドシート
 * @param {string} key - 設定キー
 * @param {string} defaultValue - デフォルト値
 */
function ensureSettingExists(ss, key, defaultValue) {
  var sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!sheet) return;

  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) return;
  }
  sheet.appendRow([key, defaultValue]);
  Logger.log('設定シートに「' + key + '」を追加しました。');
}

// ===================================================================
// 会話履歴スプレッドシートの初期セットアップ
// ===================================================================

/**
 * 会話履歴用の別スプレッドシートを作成し、設定シートにIDを自動登録する
 * メニューから1回実行すればOK
 */
function setupHistorySpreadsheet() {
  var ui = SpreadsheetApp.getUi();
  var mainSs = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = mainSs.getSheetByName(SHEET_NAMES.SETTINGS);

  if (!settingsSheet) {
    ui.alert('設定シートが見つかりません。初期セットアップを先に実行してください。');
    return;
  }

  var data = settingsSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'HISTORY_SPREADSHEET_ID' && data[i][1]) {
      var confirm = ui.alert(
        '確認',
        '会話履歴スプレッドシートは既に設定されています。\n'
        + 'ID: ' + data[i][1] + '\n\n'
        + '新しく作り直しますか？（既存のデータは残ります）',
        ui.ButtonSet.YES_NO
      );
      if (confirm !== ui.Button.YES) return;
      break;
    }
  }

  var newSs = SpreadsheetApp.create('会話履歴データベース');

  var histHeader = ['顧客名', 'LINE userId', 'プラン', '最終連絡日', '問い合わせ回数', '会話ログ', '行動ログ'];
  var tabColors = { SPS: '#ea4335', STD: '#4285f4', ELT: '#34a853', PRM: '#fbbc04' };
  var planKeys = Object.keys(HIST_SHEET_NAMES);
  var firstSheet = newSs.getSheets()[0];

  for (var p = 0; p < planKeys.length; p++) {
    var plan = planKeys[p];
    var sheetName = HIST_SHEET_NAMES[plan];
    var sheet;

    if (p === 0) {
      firstSheet.setName(sheetName);
      sheet = firstSheet;
    } else {
      sheet = newSs.insertSheet(sheetName);
    }

    sheet.getRange(1, 1, 1, histHeader.length).setValues([histHeader]);
    var headerRange = sheet.getRange(1, 1, 1, histHeader.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#4a86c8');
    headerRange.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setTabColor(tabColors[plan] || '#999999');

    sheet.setColumnWidth(1, 150);  // 顧客名
    sheet.setColumnWidth(2, 180);  // LINE userId
    sheet.setColumnWidth(3, 80);   // プラン
    sheet.setColumnWidth(4, 120);  // 最終連絡日
    sheet.setColumnWidth(5, 80);   // 問い合わせ回数
    sheet.setColumnWidth(6, 500);  // 会話ログ
    sheet.setColumnWidth(7, 400);  // 行動ログ
  }

  ensureSettingExists(mainSs, 'HISTORY_SPREADSHEET_ID', '');
  var refreshedData = settingsSheet.getDataRange().getValues();
  for (var j = 1; j < refreshedData.length; j++) {
    if (String(refreshedData[j][0]).trim() === 'HISTORY_SPREADSHEET_ID') {
      settingsSheet.getRange(j + 1, 2).setValue(newSs.getId());
      break;
    }
  }

  ui.alert(
    '会話履歴スプレッドシートを作成しました！\n\n'
    + 'スプレッドシート名: 会話履歴データベース\n'
    + 'ID: ' + newSs.getId() + '\n'
    + 'URL: ' + newSs.getUrl() + '\n\n'
    + '設定シートの HISTORY_SPREADSHEET_ID に自動登録済みです。\n\n'
    + 'シート構成:\n'
    + '  会話履歴_SPS / 会話履歴_STD / 会話履歴_ELT / 会話履歴_PRM'
  );
}

// ===================================================================
// 面談記録スプレッドシートの初期セットアップ
// ===================================================================

/**
 * 面談記録用の新しいスプレッドシートを作成し、設定シートにIDを自動登録する
 * メニューから1回実行すればOK
 */
function setupInterviewSpreadsheet() {
  var ui = SpreadsheetApp.getUi();

  // 既に設定済みか確認
  var mainSs = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = mainSs.getSheetByName(SHEET_NAMES.SETTINGS);
  if (settingsSheet) {
    var data = settingsSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === 'INTERVIEW_SPREADSHEET_ID' && data[i][1]) {
        var confirm = ui.alert(
          '確認',
          '面談記録スプレッドシートは既に設定されています。\n'
          + 'ID: ' + data[i][1] + '\n\n'
          + '新しく作り直しますか？（既存のデータは残ります）',
          ui.ButtonSet.YES_NO
        );
        if (confirm !== ui.Button.YES) return;
        break;
      }
    }
  }

  // 新しいスプレッドシートを作成
  var newSs = SpreadsheetApp.create('面談記録 - スキルプラス');

  // 面談記録シートを作成
  var defaultSheet = newSs.getSheets()[0];
  defaultSheet.setName(SHEET_NAMES.INTERVIEW);

  var header = [
    '面談日時', '受講生名', 'プラン名', '面談担当者', '面談種別',
    '現状の把握', '目標・理想像', '課題・ギャップ',
    'アクションプラン', '次回フォロー事項', '面談要約',
    '全文字起こし', 'Driveファイルリンク', '処理ステータス'
  ];

  defaultSheet.getRange(1, 1, 1, header.length).setValues([header]);
  var headerRange = defaultSheet.getRange(1, 1, 1, header.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#0d47a1');
  headerRange.setFontColor('#ffffff');
  defaultSheet.setFrozenRows(1);

  // 列幅の設定
  defaultSheet.setColumnWidth(1, 140);  // 面談日時
  defaultSheet.setColumnWidth(2, 100);  // 受講生名
  defaultSheet.setColumnWidth(3, 60);   // プラン名
  defaultSheet.setColumnWidth(4, 100);  // 面談担当者
  defaultSheet.setColumnWidth(5, 120);  // 面談種別
  defaultSheet.setColumnWidth(6, 250);  // 現状の把握
  defaultSheet.setColumnWidth(7, 250);  // 目標・理想像
  defaultSheet.setColumnWidth(8, 250);  // 課題・ギャップ
  defaultSheet.setColumnWidth(9, 300);  // アクションプラン
  defaultSheet.setColumnWidth(10, 250); // 次回フォロー事項
  defaultSheet.setColumnWidth(11, 300); // 面談要約
  defaultSheet.setColumnWidth(12, 100); // 全文字起こし（狭く）
  defaultSheet.setColumnWidth(13, 100); // Driveリンク
  defaultSheet.setColumnWidth(14, 80);  // 処理ステータス

  // テキスト折り返し設定
  defaultSheet.getRange('F2:K1000').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  // 面談種別のドロップダウン
  var typeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['ゴール設定1-1', 'フォローアップ', '初回面談', '定期面談', 'その他'], true)
    .setAllowInvalid(true)
    .build();
  defaultSheet.getRange('E2:E1000').setDataValidation(typeRule);

  // プラン名のドロップダウン
  var planRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['SPS', 'STD', 'ELT', 'PRM'], true)
    .setAllowInvalid(true)
    .build();
  defaultSheet.getRange('C2:C1000').setDataValidation(planRule);

  // 処理ステータスのドロップダウン
  var statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['処理済み', 'エラー', '手動入力'], true)
    .setAllowInvalid(true)
    .build();
  defaultSheet.getRange('N2:N1000').setDataValidation(statusRule);

  // タブの色
  defaultSheet.setTabColor('#0d47a1');

  // メインの設定シートにIDを登録
  ensureSettingExists(mainSs, 'INTERVIEW_SPREADSHEET_ID', '');
  var mainData = settingsSheet.getDataRange().getValues();
  for (var j = 1; j < mainData.length; j++) {
    if (String(mainData[j][0]).trim() === 'INTERVIEW_SPREADSHEET_ID') {
      settingsSheet.getRange(j + 1, 2).setValue(newSs.getId());
      break;
    }
  }

  var ssUrl = newSs.getUrl();

  ui.alert(
    '面談記録スプレッドシートを作成しました！\n\n'
    + 'スプレッドシート名: 面談記録 - スキルプラス\n'
    + 'ID: ' + newSs.getId() + '\n'
    + 'URL: ' + ssUrl + '\n\n'
    + '設定シートの INTERVIEW_SPREADSHEET_ID に自動登録済みです。\n\n'
    + '次の手順:\n'
    + '1. 上記URLを開いてスプレッドシートを確認\n'
    + '2. 必要に応じて共有設定を行う\n'
    + '3. メニューの「面談テキストを処理」から面談を処理できます'
  );
}

// ===================================================================
// 解約・退会問い合わせ管理
// ===================================================================

// ===================================================================
// 日別シートリアルタイム連携
// ===================================================================

/**
 * 担当者プルダウン用のバリデーションルールを構築する
 * 担当者一覧シートから取得し、なければデフォルトリストを使う
 * @returns {DataValidation} バリデーションルール
 */
function buildStaffValidationRule_() {
  var staffList = [];
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var staffSheet = ss.getSheetByName(SHEET_NAMES.STAFF);
    if (staffSheet && staffSheet.getLastRow() >= 2) {
      var staffData = staffSheet.getRange(2, 1, staffSheet.getLastRow() - 1, 1).getValues();
      for (var s = 0; s < staffData.length; s++) {
        if (staffData[s][0]) staffList.push(String(staffData[s][0]).trim());
      }
    }
  } catch (_) {}
  if (staffList.length === 0) {
    staffList = ['土屋', '中嶋', '玉城', '小澤', '小笠原', '高山', '原田', '鞘野', '川口', '駒井', '鎌田', 'モニター案件'];
  }
  return SpreadsheetApp.newDataValidation()
    .requireValueInList(staffList, true)
    .setAllowInvalid(true)
    .build();
}

/**
 * 当日の日別シートを取得する（なければ自動作成）
 * シート名: yyyy/MM/dd 形式
 * @returns {Sheet} 日別シート
 */
function getOrCreateTodayDailySheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  var sheet = ss.getSheetByName(sheetName);
  if (sheet) return sheet;

  sheet = ss.insertSheet(sheetName);
  var headerWithElapsed = DAILY_HEADER.concat(['経過']);
  sheet.getRange(1, 1, 1, headerWithElapsed.length).setValues([headerWithElapsed]);
  sheet.getRange(1, 1, 1, headerWithElapsed.length)
    .setFontWeight('bold')
    .setBackground('#1a237e')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setTabColor('#4285f4');

  var colWidths = [70, 70, 35, 10, 85, 85, 85, 250, 110, 250, 250, 45, 100, 55];
  for (var cwi = 0; cwi < colWidths.length; cwi++) {
    sheet.setColumnWidth(cwi + 1, colWidths[cwi]);
  }
  sheet.hideColumns(DAILY_COL.USER_ID);

  var staffRule = buildStaffValidationRule_();
  if (staffRule) {
    sheet.getRange(2, DAILY_COL.STAFF, 500, 1).setDataValidation(staffRule);
    sheet.getRange(2, DAILY_COL.HANDOFF, 500, 1).setDataValidation(staffRule);
  }

  try {
    applyDailySheetGrayOutRule_(sheet);
  } catch (e) {
    Logger.log('日別シート自動作成時のグレーアウト適用エラー（無視可）: ' + e.message);
  }

  // 過去7日分の未返信を自動引き継ぎ
  try {
    var carryRows = collectUnrepliedFromPast_(ss, sheetName);
    if (carryRows.length > 0) {
      sheet.getRange(2, 1, carryRows.length, DAILY_TOTAL_COLS).setValues(carryRows);
      for (var cr = 0; cr < carryRows.length; cr++) {
        sheet.getRange(cr + 2, DAILY_COL.TEMP_REPLY).insertCheckboxes();
        sheet.getRange(cr + 2, DAILY_COL.REPLIED).insertCheckboxes();
        // O列: 経過時間数式
        var crRow = cr + 2;
        try {
          sheet.getRange(crRow, 15).setFormula(
            '=IF(M' + crRow + '=TRUE,"済",IF(E' + crRow + '="","",IF(INT((NOW()-E' + crRow + ')*24)>=1,INT((NOW()-E' + crRow + ')*24)&"h"&TEXT(MOD(INT((NOW()-E' + crRow + ')*1440),60),"00")&"m",INT((NOW()-E' + crRow + ')*1440)&"m")))'
          );
        } catch (_) {}
      }
      sheet.getRange(2, DAILY_COL.TIMESTAMP, carryRows.length, 1).setNumberFormat('MM/dd HH:mm');
      Logger.log('過去の未返信 ' + carryRows.length + ' 件を自動引き継ぎしました');
    }
  } catch (e) {
    Logger.log('自動引き継ぎエラー（無視可）: ' + e.message);
  }

  Logger.log('日別シート「' + sheetName + '」を自動作成しました');
  return sheet;
}

/**
 * 前日の日別シートから未返信メッセージを収集する
 * @param {Spreadsheet} ss - スプレッドシート
 * @param {string} todayName - 当日のシート名（除外用）
 * @returns {Array} 引き継ぎ行の配列（14列）
 */
function collectUnrepliedFromPast_(ss, todayName) {
  var now = new Date();
  var carryRows = [];

  var yesterday = new Date(now);
  yesterday.setDate(yesterday.getDate() - 1);
  var pastName = Utilities.formatDate(yesterday, 'Asia/Tokyo', 'yyyy/MM/dd');
  if (pastName === todayName) return carryRows;

  var pastSheet = ss.getSheetByName(pastName);
  if (!pastSheet || pastSheet.getLastRow() < 2) return carryRows;

  var pastData = readDailySheetNormalized_(pastSheet);

  {

    for (var y = 0; y < pastData.length; y++) {
      var pastReplied = pastData[y][DAILY_COL.REPLIED - 1];
      var pastMsg = String(pastData[y][DAILY_COL.MESSAGE - 1] || '').trim();
      if (pastReplied === true || !pastMsg) continue;

      var origNotes = String(pastData[y][DAILY_COL.NOTES - 1] || '').trim();
      var carryNotes = origNotes
        ? '[引継] ' + origNotes
        : '[引継]';

      carryRows.push([
        pastData[y][DAILY_COL.STAFF - 1] || '',
        pastData[y][DAILY_COL.HANDOFF - 1] || '',
        pastData[y][DAILY_COL.PLAN - 1] || '',
        pastData[y][DAILY_COL.USER_ID - 1] || '',
        pastData[y][DAILY_COL.TIMESTAMP - 1] || '',
        pastData[y][DAILY_COL.NAME - 1] || '',
        pastData[y][DAILY_COL.LINE_NAME - 1] || '',
        pastData[y][DAILY_COL.MESSAGE - 1] || '',
        pastData[y][DAILY_COL.INTENT - 1] || '',
        pastData[y][DAILY_COL.AI_REPLY - 1] || '',
        pastData[y][DAILY_COL.HUMAN_REPLY - 1] || '',
        false,
        false,
        carryNotes
      ]);
    }
  }

  return carryRows;
}



/**
 * 当日の日別シートにメッセージを追記する
 * サポート対応シートの行番号をキャッシュに保存し、AI結果反映時に参照する
 * @param {Object} msgData - メッセージデータ
 * @param {string} now - フォーマット済みタイムスタンプ
 * @param {number} supportRow - サポート対応シートの行番号
 */
function appendToDailySheet_(msgData, now, supportRow) {
  var dailySheet = getOrCreateTodayDailySheet_();
  var customerName = msgData.customerName || msgData.lineName || '';
  var lineName = msgData.lineName || '';
  var plan = msgData.plan || '';
  var msgUserId = String(msgData.userId || '').trim();
  var msgSnippet = String(msgData.message || '').trim().substring(0, 80);

  // 重複チェック: 同一userId + 同一メッセージ（先頭80文字）が既にあればスキップ
  try {
    var lastRowDup = dailySheet.getLastRow();
    if (lastRowDup >= 2) {
      var dupCheckData = dailySheet.getRange(2, 1, lastRowDup - 1, DAILY_TOTAL_COLS).getValues();
      for (var dd = dupCheckData.length - 1; dd >= 0; dd--) {
        var exMsg = String(dupCheckData[dd][DAILY_COL.MESSAGE - 1] || '').trim().substring(0, 80);
        var exUid = String(dupCheckData[dd][DAILY_COL.USER_ID - 1] || '').trim();
        if (msgUserId && exUid === msgUserId && exMsg === msgSnippet) {
          Logger.log('日別シート重複スキップ: ' + msgUserId + ' / ' + msgSnippet.substring(0, 30));
          return;
        }
      }
    }
  } catch (_) {}

  var dailyRow = new Array(DAILY_TOTAL_COLS);
  for (var i = 0; i < DAILY_TOTAL_COLS; i++) dailyRow[i] = '';

  dailyRow[DAILY_COL.PLAN - 1] = plan;
  dailyRow[DAILY_COL.USER_ID - 1] = msgData.userId || '';
  dailyRow[DAILY_COL.TIMESTAMP - 1] = new Date();
  dailyRow[DAILY_COL.NAME - 1] = customerName;
  dailyRow[DAILY_COL.LINE_NAME - 1] = lineName;
  dailyRow[DAILY_COL.MESSAGE - 1] = msgData.message || '';

  // 同一顧客の既存行から担当者のみ引き継ぐ（引き継ぎ者は手動）
  try {
    var lastRow = dailySheet.getLastRow();
    if (lastRow >= 2) {
      var existingData = dailySheet.getRange(2, 1, lastRow - 1, DAILY_COL.LINE_NAME).getValues();
      var normName = normalizeNameForMatch_(customerName);
      var normLn = normalizeNameForMatch_(lineName);
      for (var ex = existingData.length - 1; ex >= 0; ex--) {
        var exName = normalizeNameForMatch_(String(existingData[ex][DAILY_COL.NAME - 1]));
        var exLn = normalizeNameForMatch_(String(existingData[ex][DAILY_COL.LINE_NAME - 1]));
        var exPlan = String(existingData[ex][DAILY_COL.PLAN - 1]).trim();
        if (exPlan !== plan) continue;
        if ((normName && exName && normName === exName) || (normLn && exLn && normLn === exLn)) {
          var exStaff = String(existingData[ex][DAILY_COL.STAFF - 1]).trim();
          if (exStaff && !dailyRow[DAILY_COL.STAFF - 1]) dailyRow[DAILY_COL.STAFF - 1] = exStaff;
          break;
        }
      }
    }
  } catch (_) {}
  dailyRow[DAILY_COL.TEMP_REPLY - 1] = false;
  dailyRow[DAILY_COL.REPLIED - 1] = false;

  // 新着メッセージは「最初のチェック済み行」の直前に挿入する
  // チェック済み行がなければ末尾に追加
  var insertRow = -1;
  try {
    var lastRow = dailySheet.getLastRow();
    if (lastRow >= 2) {
      var repliedCol = dailySheet.getRange(2, DAILY_COL.REPLIED, lastRow - 1, 1).getValues();
      for (var ir = 0; ir < repliedCol.length; ir++) {
        if (repliedCol[ir][0] === true) {
          insertRow = ir + 2;
          break;
        }
      }
    }
  } catch (_) {}

  var newDailyRow;
  if (insertRow > 0) {
    dailySheet.insertRowBefore(insertRow);
    dailySheet.getRange(insertRow, 1, 1, DAILY_TOTAL_COLS).setValues([dailyRow]);
    newDailyRow = insertRow;
  } else {
    dailySheet.appendRow(dailyRow);
    newDailyRow = dailySheet.getLastRow();
  }

  // Lステップトークリンクを生成（regId優先、マスタ→DB検索の順）
  try {
    var linkUrl = '';
    var masterEntry = msgData.userId ? findCustomerByMaster_(msgData.userId) : null;
    if (masterEntry) {
      linkUrl = masterEntry.regId
        ? buildLstepTalkUrl_(masterEntry.regId)
        : (masterEntry.lstep || '');
    }
    if (!linkUrl) {
      var lookupName = customerName || lineName;
      var custForLink = plan && PLAN_SHEET_MAP[plan]
        ? getCustomerData(lookupName, plan)
        : findCustomerByName(lookupName);
      if (custForLink && custForLink.found !== false && custForLink.registerId) {
        linkUrl = buildLstepTalkUrl_(custForLink.registerId);
      }
    }
    if (linkUrl) {
      var displayName = lineName || 'トーク';
      var richText = SpreadsheetApp.newRichTextValue()
        .setText(displayName)
        .setLinkUrl(linkUrl)
        .build();
      dailySheet.getRange(newDailyRow, DAILY_COL.LINE_NAME).setRichTextValue(richText).setFontColor('#1155cc');
    }
  } catch (_) {}

  try { dailySheet.setRowHeightsForced(newDailyRow, 1, DAILY_ROW_HEIGHT); } catch (_) {
    dailySheet.setRowHeight(newDailyRow, DAILY_ROW_HEIGHT);
  }

  dailySheet.getRange(newDailyRow, DAILY_COL.TEMP_REPLY).insertCheckboxes();
  dailySheet.getRange(newDailyRow, DAILY_COL.REPLIED).insertCheckboxes();
  dailySheet.getRange(newDailyRow, DAILY_COL.TIMESTAMP).setNumberFormat('MM/dd HH:mm');

  // O列(15列目): 経過時間の数式（3h12m形式）
  try {
    if (dailySheet.getLastColumn() < 15) {
      dailySheet.insertColumnAfter(14);
    }
    var r = newDailyRow;
    dailySheet.getRange(r, 15).setFormula(
      '=IF(M' + r + '=TRUE,"済",IF(E' + r + '="","",IF(INT((NOW()-E' + r + ')*24)>=1,INT((NOW()-E' + r + ')*24)&"h"&TEXT(MOD(INT((NOW()-E' + r + ')*1440),60),"00")&"m",INT((NOW()-E' + r + ')*1440)&"m")))'
    );
  } catch (elapsedErr) {
    Logger.log('経過時間数式エラー（無視可）: ' + elapsedErr.message);
  }

  dailySheet.getRange(newDailyRow, 1, 1, DAILY_TOTAL_COLS)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

  // J列（返信担当者）・K列（引き継ぎ者）にプルダウンを設定
  var staffRule = buildStaffValidationRule_();
  if (staffRule) {
    dailySheet.getRange(newDailyRow, DAILY_COL.STAFF).setDataValidation(staffRule);
    dailySheet.getRange(newDailyRow, DAILY_COL.HANDOFF).setDataValidation(staffRule);
  }

  var plan = String(msgData.plan || '').trim();
  if (plan === 'PRM') {
    dailySheet.getRange(newDailyRow, DAILY_COL.PLAN).setBackground('#ffe0b2').setFontWeight('bold');
  } else if (plan === 'STD') {
    dailySheet.getRange(newDailyRow, DAILY_COL.PLAN).setBackground('#bbdefb').setFontWeight('bold');
  } else if (plan === 'ELT') {
    dailySheet.getRange(newDailyRow, DAILY_COL.PLAN).setBackground('#c8e6c9').setFontWeight('bold');
  } else if (plan === 'SPS') {
    dailySheet.getRange(newDailyRow, DAILY_COL.PLAN).setBackground('#ffcdd2').setFontWeight('bold');
  }

  // ---- 即時分類チェック: 危険メッセージは受信時に色付け（AI処理を待たずに視認可能） ----
  try {
    var msgForClassify = msgData.message || '';
    var quickClassification = preFilterTemplate(msgForClassify);
    if (quickClassification && quickClassification !== 'NONE' && quickClassification !== 'E1') {
      applyClassificationColor_(dailySheet, newDailyRow, quickClassification);
      var quickLabels = {
        'CANCEL':    '🔴 解約・退会の意思',
        'PAYMENT':   '💰 支払い・契約 → 人対応',
        'SENSITIVE': '🟠 感情ケア → 人対応'
      };
      if (quickLabels[quickClassification]) {
        dailySheet.getRange(newDailyRow, DAILY_COL.INTENT).setValue(quickLabels[quickClassification]);
      }
    }
  } catch (_) {}

  // 同一顧客の未返信が複数ある場合: 最新行と古い行を視覚的に区別
  try {
    var lastRow = dailySheet.getLastRow();
    if (lastRow > 2) {
      var allData = dailySheet.getRange(2, 1, lastRow - 1, DAILY_COL.REPLIED).getValues();

      var sameCustomerRows = [];
      for (var h = 0; h < allData.length; h++) {
        var r = h + 2;
        if (allData[h][DAILY_COL.REPLIED - 1] === true) continue;
        var rowMsg = String(allData[h][DAILY_COL.MESSAGE - 1] || '').trim();
        if (!rowMsg) continue;

        var rowName = String(allData[h][DAILY_COL.NAME - 1]).trim();
        var rowPlan = String(allData[h][DAILY_COL.PLAN - 1]).trim();

        if (rowName === customerName && rowPlan === plan) {
          sameCustomerRows.push(r);
        }
      }

      if (sameCustomerRows.length >= 2) {
        var latestRow = sameCustomerRows[sameCustomerRows.length - 1];
        var priorityMap = { 'CANCEL': 1, 'SENSITIVE': 2, 'PAYMENT': 3 };
        var bestClassification = null;
        var bestPriority = 999;

        for (var sc = 0; sc < sameCustomerRows.length; sc++) {
          if (sameCustomerRows[sc] === latestRow) continue;

          var oldIntent = String(dailySheet.getRange(sameCustomerRows[sc], DAILY_COL.INTENT).getValue());
          var oldCls = null;
          if (oldIntent.indexOf('🔴') !== -1) oldCls = 'CANCEL';
          else if (oldIntent.indexOf('💰') !== -1) oldCls = 'PAYMENT';
          else if (oldIntent.indexOf('🟠') !== -1) oldCls = 'SENSITIVE';
          if (oldCls && priorityMap[oldCls] < bestPriority) {
            bestClassification = oldCls;
            bestPriority = priorityMap[oldCls];
          }

          dailySheet.getRange(sameCustomerRows[sc], 1, 1, DAILY_TOTAL_COLS)
            .setBackground('#eeeeee')
            .setFontColor('#9e9e9e')
            .setFontWeight('normal')
            .setFontStyle('normal');
        }

        if (bestClassification) {
          applyClassificationColor_(dailySheet, latestRow, bestClassification);
          var curLatestIntent = String(dailySheet.getRange(latestRow, DAILY_COL.INTENT).getValue()).trim();
          if (!curLatestIntent) {
            var bubbleLabels = {
              'CANCEL':    '🔴 解約・退会（前のメッセージで検知）→ 上長に相談',
              'PAYMENT':   '💰 支払い・契約（前のメッセージで検知）→ 人対応',
              'SENSITIVE': '🟠 感情ケア（前のメッセージで検知）→ 人対応'
            };
            dailySheet.getRange(latestRow, DAILY_COL.INTENT).setValue(bubbleLabels[bestClassification]);
          }
        }

        dailySheet.getRange(latestRow, DAILY_COL.NAME, 1, 2).setBackground('#e1bee7');
      }
    }
  } catch (_) {}

  try {
    var cache = CacheService.getScriptCache();
    var sheetName = dailySheet.getName();
    cache.put('daily_map_' + supportRow, sheetName + ':' + newDailyRow, 600);
  } catch (e) {
    Logger.log('日別シートマッピングキャッシュ保存エラー: ' + e.message);
  }

  Logger.log('日別シートに追記: 行' + newDailyRow + ' (' + customerName + ')');

  try { sortDailySheet_(dailySheet); } catch (_) {}
}

/**
 * AI出力を日別シートに反映する
 * キャッシュからサポート対応行→日別シート行のマッピングを参照し、
 * 見つからなければタイムスタンプ＋顧客名で検索する
 * @param {number} supportRow - サポート対応シートの行番号
 * @param {Object} aiResult - AI生成結果
 */
function syncAIOutputToDailySheet_(supportRow, aiResult) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dailySheetName = '';
  var dailyRow = 0;

  var cache = CacheService.getScriptCache();
  var cached = cache.get('daily_map_' + supportRow);
  if (cached) {
    var parts = cached.split(':');
    dailySheetName = parts[0];
    dailyRow = parseInt(parts[1]);
  }

  if (dailySheetName && dailyRow > 0) {
    var sheet = ss.getSheetByName(dailySheetName);
    if (sheet) {
      writeDailyAI_(sheet, dailyRow, aiResult);
      return;
    }
  }

  var todaySheetName = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  var todaySheet = ss.getSheetByName(todaySheetName);
  if (!todaySheet) return;

  var supportSheet = ss.getSheetByName(SHEET_NAMES.SUPPORT);
  if (!supportSheet) return;

  var supportData = supportSheet.getRange(supportRow, 1, 1, TOTAL_COLS).getValues()[0];
  var targetTs = supportData[COL.TIMESTAMP - 1] || '';
  var targetName = supportData[COL.NAME - 1] || '';
  var targetMsg = supportData[COL.MESSAGE - 1] || '';

  if (!targetTs && !targetName) return;

  var lastRow = todaySheet.getLastRow();
  if (lastRow < 2) return;
  var dailyData = todaySheet.getRange(2, 1, lastRow - 1, DAILY_TOTAL_COLS).getValues();

  for (var i = dailyData.length - 1; i >= 0; i--) {
    var rowTs = dailyData[i][DAILY_COL.TIMESTAMP - 1] || '';
    var rowName = dailyData[i][DAILY_COL.NAME - 1] || '';
    var rowMsg = dailyData[i][DAILY_COL.MESSAGE - 1] || '';

    var tsMatch = String(rowTs) === String(targetTs);
    var nameMatch = String(rowName).trim() === String(targetName).trim();
    var msgMatch = String(rowMsg).substring(0, 50) === String(targetMsg).substring(0, 50);

    if (tsMatch && (nameMatch || msgMatch)) {
      writeDailyAI_(todaySheet, i + 2, aiResult);
      return;
    }
  }

  Logger.log('日別シートで対応行が見つかりませんでした（サポート行' + supportRow + '）');
}

/**
 * 分類結果に基づいて日別シートの行に色を適用する
 * @param {Sheet} sheet - 日別シート
 * @param {number} row - 行番号
 * @param {string} classification - 分類ID (CANCEL/PAYMENT/SENSITIVE/E1/A1)
 */
function applyClassificationColor_(sheet, row, classification) {
  var colors = {
    'CANCEL':        { bg: '#cc0000', font: '#ffffff', bold: true },
    'SENSITIVE':     { bg: '#d84315', font: '#ffffff', bold: true },
    'PAYMENT':       { bg: '#ef6c00', font: '#ffffff', bold: true },
    'TROUBLE':       { bg: '#1565c0', font: '#ffffff', bold: true },
    'BOOKING_GOAL':  { bg: '#e8f5e9', font: '#2e7d32', bold: false },
    'BOOKING_ORIEN': { bg: '#e8f5e9', font: '#2e7d32', bold: false },
    'RESCHEDULE':    { bg: '#fff3e0', font: '#e65100', bold: false },
    'E1':            { bg: '#f5f5f5', font: '#9e9e9e', bold: false },
    'A1':            { bg: '#e8f5e9', font: '#2e7d32', bold: false },
    'CONFIRM':       { bg: '#e8eaf6', font: '#5c6bc0', bold: false }
  };

  var style = colors[classification];
  if (!style) return;

  var range = sheet.getRange(row, 1, 1, DAILY_TOTAL_COLS);
  range.setBackground(style.bg).setFontColor(style.font);
  if (style.bold) {
    range.setFontWeight('bold');
  }
}

/**
 * 日別シートの指定行にAI結果を書き込む
 * @param {Sheet} sheet - 日別シート
 * @param {number} row - 行番号
 * @param {Object} aiResult - AI生成結果
 */
function writeDailyAI_(sheet, row, aiResult) {
  var intentDisplay = aiResult.intentSummary || '';
  if (aiResult.urgency === '高') intentDisplay = '🔴 ' + intentDisplay;
  if (aiResult.action) intentDisplay += '\n→ ' + aiResult.action;

  sheet.getRange(row, DAILY_COL.INTENT).setValue(intentDisplay);
  sheet.getRange(row, DAILY_COL.AI_REPLY).setValue(aiResult.draft || '');

  try { sheet.setRowHeightsForced(row, 1, DAILY_ROW_HEIGHT); } catch (_) {
    sheet.setRowHeight(row, DAILY_ROW_HEIGHT);
  }

  if (aiResult.urgency === '高') {
    sheet.getRange(row, 1, 1, DAILY_TOTAL_COLS)
      .setBackground('#cc0000')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
  } else if (aiResult.classification) {
    applyClassificationColor_(sheet, row, aiResult.classification);
  }

  Logger.log('日別シートAI反映: 行' + row);
}

// ===================================================================
// 解約・退会問い合わせ管理
// ===================================================================

/**
 * 解約・退会問い合わせシートに1行追加する
 * 同じLINE名＋同日の重複は追加しない
 * @param {Object} data - { lineName, customerName, plan }
 */
function addCancelInquiry(data) {
  var sheet = getOrCreateCancelSheet();
  var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  var lineName = data.lineName || '';
  var customerName = data.customerName || '';
  var plan = data.plan || '';
  var message = data.message || '';

  sheet.appendRow([today, today, lineName, customerName, plan, message]);
  Logger.log('解約問い合わせ追加: ' + (lineName || '不明') + '（' + plan + '）');

  try {
    notifyCancelToLine(lineName, customerName, plan, message, today);
  } catch (e) {
    Logger.log('LINE通知エラー（転記は完了済み）: ' + e.message);
  }
}

/**
 * 解約・退会問い合わせをLINEグループに通知する
 */
function notifyCancelToLine(lineName, customerName, plan, message, date) {
  var config = getConfig();
  var groupId = config.cancelNotifyGroupId;
  var token = config.cancelNotifyToken;

  if (!groupId || !token) {
    Logger.log('LINE通知スキップ: CANCEL_NOTIFY_GROUP_ID または CANCEL_NOTIFY_TOKEN が未設定');
    return;
  }

  var msgPreview = message.length > 200 ? message.substring(0, 200) + '…' : message;

  var text = '🚨 解約・退会の問い合わせ\n\n'
    + '日付：' + date + '\n'
    + 'LINE名：' + (lineName || '不明') + '\n'
    + 'プラン：' + (plan || '不明') + '\n'
    + '内容：\n' + msgPreview;

  sendLinePushMessage(groupId, text, token);

  Logger.log('解約問い合わせLINE通知送信: ' + (customerName || lineName));
}

/**
 * 解約・退会問い合わせシートを取得（なければ自動作成）
 * @returns {Sheet}
 */
function getOrCreateCancelSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAMES.CANCEL_INQUIRY);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.CANCEL_INQUIRY);
    var headers = ['サポライ問い合わせ', '仮終了日', 'LINE名', '顧客名', 'プラン', '問い合わせ内容'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#4a86c8')
      .setFontColor('#ffffff')
      .setBold(true);

    sheet.setColumnWidth(1, 140);
    sheet.setColumnWidth(2, 120);
    sheet.setColumnWidth(3, 160);
    sheet.setColumnWidth(4, 160);
    sheet.setColumnWidth(5, 80);
    sheet.setColumnWidth(6, 400);

    sheet.setFrozenRows(1);
    Logger.log('「' + SHEET_NAMES.CANCEL_INQUIRY + '」シートを自動作成しました');
  }

  return sheet;
}
