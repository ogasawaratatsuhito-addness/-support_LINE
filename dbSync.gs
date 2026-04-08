/**
 * dbSync.gs
 * L-step顧客DB（【STD】_顧客DB / 【PRM】_顧客DB）→ システム顧客DB（顧客DB_STD / 顧客DB_PRM）の同期
 *
 * 登録IDをキーに差分更新。LINE userId・担当者・学習進捗・最終対応日・学習ステージは保持。
 */

// ===== L-stepソースシート名 =====
var LSTEP_SHEET_NAMES = {
  STD: '【STD】_顧客DB',
  PRM: '【PRM】_顧客DB'
};

// ===== L-stepソースの列マッピング（ヘッダー行2の列名 → 列インデックス0始まり） =====
// STDとPRMで支払いタグ列の位置が異なるため、ヘッダーから動的に検出する

// ===== 同期対象外（システムDB側で保持する列） =====
var SYNC_PRESERVE_COLS = [
  DB_COL.LSTEP_ID,      // A: LINE userId
  DB_COL.PROGRESS,      // H: 学習進捗
  DB_COL.STAFF,         // J: 担当者
  DB_COL.LAST_CONTACT,  // L: 最終対応日
  DB_COL.LEARNING_STAGE // Q: 学習ステージ
];

// ===== 支払いタグ名（表示用） =====
var PAYMENT_TAG_LABELS = {
  '自社分割': '自社分割',
  '一括': '一括',
  'アップセル': 'アップセル',
  '京都信販': '京都信販',
  '日本プラム': '日本プラム',
  'CBS': 'CBS',
  'クレカ一括': 'クレカ一括',
  '銀振一括': '銀振一括'
};

/**
 * 毎朝の自動同期トリガーを設定する（1回だけ実行すればOK）
 * 毎日6:00に syncAllCustomerDBs と同じ処理を自動実行する
 */
function setupDailySyncTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'runDailySync_') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  ScriptApp.newTrigger('runDailySync_')
    .timeBased()
    .atHour(6)
    .everyDays(1)
    .create();

  Logger.log('毎朝6:00の自動同期トリガーを設定しました');
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('毎朝6:00に顧客DB自動同期を設定しました', '設定完了', 5);
  } catch (_) {}
}

/**
 * トリガーから呼ばれる自動同期関数（UIなし）
 */
function runDailySync_() {
  try {
    syncCustomerDB('STD');
    syncCustomerDB('PRM');
    syncFromCSSheet();
    Logger.log('毎朝自動同期完了: STD + PRM + CS担当シート');
  } catch (e) {
    Logger.log('毎朝自動同期エラー: ' + e.message);
  }
}

/**
 * メニューから呼び出す: L-step + CS担当シート → 顧客DBを一括同期
 */
function syncAllCustomerDBs() {
  var ui = SpreadsheetApp.getUi();
  var confirm = ui.alert(
    '顧客DB同期',
    '以下を同期します:\n\n'
    + '1. 【STD】_顧客DB → 顧客DB_STD（基本情報）\n'
    + '2. 【PRM】_顧客DB → 顧客DB_PRM（基本情報）\n'
    + '3. CS担当シート → 顧客DB_STD / PRM（学習状況・担当者・面談情報）\n\n'
    + '実行しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  var results = [];

  // Step 1: L-step同期（基本情報）
  results.push(syncCustomerDB('STD'));
  results.push(syncCustomerDB('PRM'));

  // Step 2: CS担当シート同期（学習状況・担当者）
  results.push(syncFromCSSheet());

  ui.alert('同期完了\n\n' + results.join('\n\n'));
}

/**
 * 指定プランの顧客DBを同期する
 * @param {string} plan - 'STD' or 'PRM'
 * @returns {string} 結果サマリー
 */
function syncCustomerDB(plan) {
  var sourceSheetName = LSTEP_SHEET_NAMES[plan];
  var targetSheetName = PLAN_SHEET_MAP[plan];

  if (!sourceSheetName || !targetSheetName) {
    return '【' + plan + '】エラー: シート名が未定義';
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sourceSheet = ss.getSheetByName(sourceSheetName);
  var targetSheet = ss.getSheetByName(targetSheetName);

  if (!sourceSheet) return '【' + plan + '】エラー: ソースシート「' + sourceSheetName + '」が見つかりません';

  // ターゲットシートが無ければ自動作成
  if (!targetSheet) {
    targetSheet = createCustomerDBSheet(ss, targetSheetName);
    Logger.log('シート「' + targetSheetName + '」を自動作成しました');
  }

  // ---- ソースデータ読み込み ----
  var sourceData = readLstepSource(sourceSheet);
  if (sourceData.length === 0) {
    return '【' + plan + '】ソースデータが空です';
  }

  // ---- ターゲットデータ読み込み ----
  var targetLastRow = targetSheet.getLastRow();
  var targetData = [];
  if (targetLastRow >= 2) {
    targetData = targetSheet.getRange(2, 1, targetLastRow - 1, DB_TOTAL_COLS).getValues();
  }

  // ---- 登録IDでインデックス作成（ターゲット側） ----
  var targetIndex = {};
  for (var t = 0; t < targetData.length; t++) {
    var regId = String(targetData[t][DB_COL.REGISTER_ID - 1]).trim();
    if (regId) {
      targetIndex[regId] = t;
    }
  }

  var updatedCount = 0;
  var addedCount = 0;
  var skippedCount = 0;

  for (var s = 0; s < sourceData.length; s++) {
    var src = sourceData[s];
    if (!src.registerId) {
      skippedCount++;
      continue;
    }

    var targetRowIdx = targetIndex[src.registerId];

    if (targetRowIdx !== undefined) {
      // ---- 既存レコード更新 ----
      var updated = updateTargetRow(targetData[targetRowIdx], src, plan);
      if (updated) {
        targetData[targetRowIdx] = updated;
        updatedCount++;
      }
    } else {
      // ---- 新規レコード追加 ----
      var newRow = createNewTargetRow(src, plan);
      targetData.push(newRow);
      addedCount++;
    }
  }

  // ---- ターゲットシートに書き戻し ----
  if (targetData.length > 0) {
    targetSheet.getRange(2, 1, targetData.length, DB_TOTAL_COLS).setValues(targetData);
  }

  var summary = '【' + plan + '】同期完了'
    + '\n  ソース件数: ' + sourceData.length
    + '\n  更新: ' + updatedCount + '件'
    + '\n  新規追加: ' + addedCount + '件'
    + '\n  スキップ（ID無し）: ' + skippedCount + '件'
    + '\n  除外（アップセル/退会）: ' + sourceData.skippedUpsell + '件';

  Logger.log(summary);
  return summary;
}

/**
 * L-stepソースシートを読み込み、正規化されたオブジェクト配列を返す
 * ヘッダー行（2行目）から列位置を動的に検出する
 * @param {Sheet} sheet - L-stepソースシート
 * @returns {Array<Object>} ソースデータ
 */
function readLstepSource(sheet) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 3) return [];

  var headerRow = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
  var colMap = {};
  for (var h = 0; h < headerRow.length; h++) {
    var name = String(headerRow[h]).trim();
    if (name) colMap[name] = h;
  }

  var data = sheet.getRange(3, 1, lastRow - 2, lastCol).getValues();
  var results = [];

  var skippedUpsell = 0;

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var registerId = String(getCol(row, colMap, 'ID')).trim();
    if (!registerId) continue;

    // 対応マークでフィルタ: スキルプラス生・スタッフのみ同期
    var supportMark = String(getCol(row, colMap, '対応マーク')).trim();
    if (supportMark === 'アップセル' || supportMark === '退会者') {
      skippedUpsell++;
      continue;
    }

    var displayName = String(getCol(row, colMap, '表示名')).trim();
    var fullName = String(getCol(row, colMap, '本名')).trim();
    var lastName = String(getCol(row, colMap, '姓')).trim();
    var firstName = String(getCol(row, colMap, '名')).trim();

    var customerName = fullName || ((lastName + firstName).trim()) || displayName;

    // 支払い状況を構築
    var payments = [];
    for (var tagName in PAYMENT_TAG_LABELS) {
      var val = getCol(row, colMap, tagName);
      if (val === 1 || val === '1' || val === true) {
        payments.push(PAYMENT_TAG_LABELS[tagName]);
      }
    }

    var cautionFlag = '';
    var cautionVal = getCol(row, colMap, '?要注意?') || getCol(row, colMap, '要注意');
    var retiredVal = getCol(row, colMap, '退会者');
    if (retiredVal === 1 || retiredVal === '1' || String(retiredVal).indexOf('退会') >= 0) {

      cautionFlag = '退会者';
    } else if (cautionVal === 1 || cautionVal === '1') {
      cautionFlag = '要注意';
    }

    results.push({
      registerId: registerId,
      displayName: displayName,
      customerName: customerName,
      joinDate: getCol(row, colMap, '入会日') || '',
      course: String(getCol(row, colMap, 'ゴール（コース名）') || '').trim(),
      payment: payments.join(', '),
      cautionFlag: cautionFlag,
      memo: String(getCol(row, colMap, '個別メモ') || '').trim(),
      email: String(getCol(row, colMap, 'メールアドレス') || '').trim(),
      phone: String(getCol(row, colMap, '電話番号') || '').trim(),
      birthday: getCol(row, colMap, '生年月日') || ''
    });
  }

  results.skippedUpsell = skippedUpsell;
  return results;
}

/**
 * 既存ターゲット行をソースデータで更新する（保持列は上書きしない）
 * @param {Array} targetRow - 現在のターゲット行データ
 * @param {Object} src - ソースデータ
 * @param {string} plan - プラン名
 * @returns {Array|null} 更新後の行データ（変更なしならnull）
 */
function updateTargetRow(targetRow, src, plan) {
  var updated = targetRow.slice();
  var changed = false;

  var syncFields = [
    { col: DB_COL.REGISTER_ID, val: src.registerId },
    { col: DB_COL.PLAN, val: plan },
    { col: DB_COL.NAME, val: src.customerName },
    { col: DB_COL.LINE_NAME, val: src.displayName },
    { col: DB_COL.JOIN_DATE, val: src.joinDate },
    { col: DB_COL.COURSE, val: src.course },
    { col: DB_COL.PAYMENT, val: src.payment },
    { col: DB_COL.FLAG, val: src.cautionFlag },
    { col: DB_COL.MEMO, val: src.memo },
    { col: DB_COL.EMAIL, val: src.email },
    { col: DB_COL.PHONE, val: src.phone },
    { col: DB_COL.BIRTHDAY, val: src.birthday }
  ];

  for (var f = 0; f < syncFields.length; f++) {
    var field = syncFields[f];
    var idx = field.col - 1;

    if (SYNC_PRESERVE_COLS.indexOf(field.col) !== -1) continue;

    var newVal = field.val;
    if (newVal === undefined || newVal === null) newVal = '';

    var currentVal = String(updated[idx] || '').trim();
    var newValStr = String(newVal).trim();

    // 空データでは既存値を上書きしない（ソースが空なら既存値を維持）
    if (!newValStr && currentVal) continue;

    if (newValStr !== currentVal) {
      updated[idx] = newVal;
      changed = true;
    }
  }

  return changed ? updated : null;
}

/**
 * 新規ターゲット行を作成する
 * @param {Object} src - ソースデータ
 * @param {string} plan - プラン名
 * @returns {Array} 新規行データ
 */
function createNewTargetRow(src, plan) {
  var row = new Array(DB_TOTAL_COLS).fill('');

  row[DB_COL.LSTEP_ID - 1] = '';
  row[DB_COL.REGISTER_ID - 1] = src.registerId;
  row[DB_COL.PLAN - 1] = plan;
  row[DB_COL.NAME - 1] = src.customerName;
  row[DB_COL.LINE_NAME - 1] = src.displayName;
  row[DB_COL.JOIN_DATE - 1] = src.joinDate;
  row[DB_COL.COURSE - 1] = src.course;
  row[DB_COL.PAYMENT - 1] = src.payment;
  row[DB_COL.FLAG - 1] = src.cautionFlag;
  row[DB_COL.MEMO - 1] = src.memo;
  row[DB_COL.EMAIL - 1] = src.email;
  row[DB_COL.PHONE - 1] = src.phone;
  row[DB_COL.BIRTHDAY - 1] = src.birthday;

  return row;
}

// ===================================================================
// 顧客DBシートの自動作成
// ===================================================================

/**
 * 顧客DBシートを自動作成し、ヘッダー行を設定する
 * @param {Spreadsheet} ss - スプレッドシート
 * @param {string} sheetName - 作成するシート名
 * @returns {Sheet} 作成されたシート
 */
function createCustomerDBSheet(ss, sheetName) {
  var sheet = ss.insertSheet(sheetName);

  var headers = [
    'LINE userId',    // A
    '登録ID',          // B
    'プラン名',         // C
    '顧客名',          // D
    'LINE表示名',      // E
    '入会日',          // F
    '受講コース/受講状況', // G
    '学習進捗',         // H
    '支払い状況',        // I
    '担当者',          // J
    '要注意フラグ',      // K
    '最終対応日',        // L
    '顧客メモ',         // M
    'メールアドレス',     // N
    '電話番号',         // O
    '生年月日',         // P
    '学習ステージ',      // Q
    '担当講師',         // R
    'フォロー優先度',     // S
    'ステータス',        // T
    '受講中アクションマップ', // U
    '直近アクション名',    // V
    '累計ログイン日数',    // W
    '質問数',           // X
    '最終面談日',        // Y
    '次回面談予約日'      // Z
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // ヘッダー行の書式設定
  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4a86c8');
  headerRange.setFontColor('#ffffff');
  sheet.setFrozenRows(1);

  return sheet;
}

// ===================================================================
// CS担当シートからの同期（学習状況・担当者・面談情報）
// ===================================================================

var CS_SHEET_ID_CONFIG_KEY = 'CS_SHEET_SPREADSHEET_ID';

/**
 * CS担当シートから顧客DB_STD/PRMに学習・フォロー情報を同期する
 * 登録IDをキーにマッチし、R〜Z列に書き込む
 * @returns {string} 結果サマリー
 */
function syncFromCSSheet() {
  var config = getConfig();
  var csSheetId = config['csSheetSpreadsheetId'] || '';

  if (!csSheetId) {
    // 設定シートからも探す
    try {
      var settingsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SETTINGS);
      var settingsData = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues();
      for (var s = 0; s < settingsData.length; s++) {
        if (String(settingsData[s][0]).trim() === CS_SHEET_ID_CONFIG_KEY) {
          csSheetId = String(settingsData[s][1]).trim();
          break;
        }
      }
    } catch (e) {}
  }

  if (!csSheetId) {
    return '【CS担当シート】エラー: 設定シートに「' + CS_SHEET_ID_CONFIG_KEY + '」を追加してください';
  }

  var csSS;
  try {
    csSS = SpreadsheetApp.openById(csSheetId);
  } catch (e) {
    return '【CS担当シート】エラー: スプレッドシートを開けません（ID: ' + csSheetId + '）: ' + e.message;
  }

  var csSheet = csSS.getSheetByName('受講生一覧');
  if (!csSheet) {
    csSheet = csSS.getSheets()[0];
  }

  // ---- CS担当シート読み込み ----
  var csLastRow = csSheet.getLastRow();
  var csLastCol = csSheet.getLastColumn();
  if (csLastRow < 2) return '【CS担当シート】データが空です';

  var csHeaders = csSheet.getRange(1, 1, 1, csLastCol).getValues()[0];
  var csColMap = {};
  for (var h = 0; h < csHeaders.length; h++) {
    var hName = String(csHeaders[h]).trim();
    if (hName) csColMap[hName] = h;
  }

  var csData = csSheet.getRange(2, 1, csLastRow - 1, csLastCol).getValues();

  // ---- 登録IDでCSデータをインデックス化 ----
  var csIndex = {};
  for (var c = 0; c < csData.length; c++) {
    var csRegId = String(getCol(csData[c], csColMap, '登録ID')).trim();
    if (csRegId) {
      csIndex[csRegId] = csData[c];
    }
  }

  // ---- 各プランの顧客DBを更新 ----
  var totalUpdated = 0;
  var plans = ['STD', 'PRM'];

  for (var p = 0; p < plans.length; p++) {
    var plan = plans[p];
    var targetSheetName = PLAN_SHEET_MAP[plan];
    if (!targetSheetName) continue;

    var targetSheet;
    try {
      targetSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(targetSheetName);
    } catch (e) { continue; }
    if (!targetSheet) continue;

    var tLastRow = targetSheet.getLastRow();
    if (tLastRow < 2) continue;

    var targetData = targetSheet.getRange(2, 1, tLastRow - 1, DB_TOTAL_COLS).getValues();
    var updated = false;

    for (var t = 0; t < targetData.length; t++) {
      var regId = String(targetData[t][DB_COL.REGISTER_ID - 1]).trim();
      if (!regId) continue;

      var csRow = csIndex[regId];
      if (!csRow) continue;

      var csInstructor = String(getCol(csRow, csColMap, '担当講師')).trim();
      var followPriority = String(getCol(csRow, csColMap, 'フォロー優先度')).trim();
      var csStatus = String(getCol(csRow, csColMap, 'ステータス')).trim();
      var activeCourses = String(getCol(csRow, csColMap, '受講中アクションマップ')).trim();
      var latestAction = String(getCol(csRow, csColMap, '直近アクション名')).trim();
      var totalLoginDays = getCol(csRow, csColMap, '累計ログイン日数');
      var questionCount = getCol(csRow, csColMap, '質問数');
      var lastInterview = getCol(csRow, csColMap, '最終面談日');
      var nextInterview = getCol(csRow, csColMap, '次回面談予約日');

      var changed = false;

      var csFields = [
        { col: DB_COL.CS_INSTRUCTOR, val: csInstructor },
        { col: DB_COL.FOLLOW_PRIORITY, val: followPriority },
        { col: DB_COL.CS_STATUS, val: csStatus },
        { col: DB_COL.ACTIVE_COURSES, val: activeCourses },
        { col: DB_COL.LATEST_ACTION, val: latestAction },
        { col: DB_COL.TOTAL_LOGIN_DAYS, val: totalLoginDays },
        { col: DB_COL.QUESTION_COUNT, val: questionCount },
        { col: DB_COL.LAST_INTERVIEW, val: lastInterview },
        { col: DB_COL.NEXT_INTERVIEW, val: nextInterview }
      ];

      for (var f = 0; f < csFields.length; f++) {
        var newVal = csFields[f].val;
        if (newVal === undefined || newVal === null) newVal = '';
        var newStr = String(newVal).trim();
        var curStr = String(targetData[t][csFields[f].col - 1] || '').trim();
        if (newStr && newStr !== curStr) {
          targetData[t][csFields[f].col - 1] = newVal;
          changed = true;
        }
      }

      if (changed) {
        totalUpdated++;
        updated = true;
      }
    }

    if (updated) {
      targetSheet.getRange(2, 1, targetData.length, DB_TOTAL_COLS).setValues(targetData);
    }
  }

  var summary = '【CS担当シート】同期完了'
    + '\n  CSデータ件数: ' + Object.keys(csIndex).length
    + '\n  更新: ' + totalUpdated + '件';

  Logger.log(summary);
  return summary;
}

/**
 * ヘッダーマップから列値を安全に取得する
 * @param {Array} row - データ行
 * @param {Object} colMap - ヘッダー名→列インデックスのマップ
 * @param {string} name - 列名
 * @returns {*} 値
 */
function getCol(row, colMap, name) {
  var idx = colMap[name];
  if (idx === undefined) return '';
  return row[idx];
}
