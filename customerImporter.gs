/**
 * customerImporter.gs
 * LステップからエクスポートしたCSVデータを顧客DBに取り込む
 *
 * 使い方:
 * 1. LステップからCSVをエクスポート
 * 2. Google スプレッドシートの「ファイル → インポート」でCSVを新しいシートとして追加
 * 3. メニュー「サポート自動返信 → Lステップ CSVをインポート」を実行
 * 4. インポート元シートとプラン名を選択
 */

/**
 * 顧客名（DB_COL.NAME列）が入っている最終行を返す
 * getLastRow()は書式や空文字で膨らむため、実データで判定する
 */
function getActualLastDataRow_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;
  var names = sheet.getRange(2, DB_COL.NAME, lastRow - 1, 1).getValues();
  var actual = 1;
  for (var i = names.length - 1; i >= 0; i--) {
    if (names[i][0] && names[i][0].toString().trim() !== '') {
      actual = i + 2;
      break;
    }
  }
  return actual;
}

/**
 * インポート実行のメイン関数（メニューから呼ばれる）
 */
function importLstepCSV() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // ---- Step 1: インポート元シートを選択 ----
  var allSheets = ss.getSheets();
  var knownSheets = {};
  var sheetNameValues = Object.keys(SHEET_NAMES).map(function(k) { return SHEET_NAMES[k]; });
  sheetNameValues.forEach(function(name) { knownSheets[name] = true; });

  // システムシート以外のシートをインポート候補として一覧
  var candidateSheets = [];
  for (var i = 0; i < allSheets.length; i++) {
    var name = allSheets[i].getName();
    if (!knownSheets[name]) {
      candidateSheets.push(name);
    }
  }

  if (candidateSheets.length === 0) {
    ui.alert(
      'インポート元シートが見つかりません。\n\n'
      + '手順:\n'
      + '1. LステップからCSVをエクスポート\n'
      + '2.「ファイル → インポート」でCSVを新しいシートとして追加\n'
      + '3. この機能を再実行'
    );
    return;
  }

  var sheetListText = candidateSheets.map(function(name, idx) {
    return (idx + 1) + ': ' + name;
  }).join('\n');

  var sheetInput = ui.prompt(
    'インポート元シートを選択',
    '以下のシートが見つかりました。\n番号を入力してください:\n\n' + sheetListText,
    ui.ButtonSet.OK_CANCEL
  );
  if (sheetInput.getSelectedButton() !== ui.Button.OK) return;

  var sheetIdx = parseInt(sheetInput.getResponseText().trim()) - 1;
  if (isNaN(sheetIdx) || sheetIdx < 0 || sheetIdx >= candidateSheets.length) {
    ui.alert('無効な番号です。');
    return;
  }
  var importSheetName = candidateSheets[sheetIdx];

  // ---- Step 2: プラン名を選択 ----
  var planInput = ui.prompt(
    'プラン名を入力',
    'インポート先のプラン名を入力してください:\n\n'
    + '  SPS（スキルプラスサポート）\n'
    + '  STD（スタンダード）\n'
    + '  ELT（エリート）\n'
    + '  PRM（プレミアム）',
    ui.ButtonSet.OK_CANCEL
  );
  if (planInput.getSelectedButton() !== ui.Button.OK) return;

  var planName = planInput.getResponseText().trim().toUpperCase();
  if (!PLAN_SHEET_MAP[planName]) {
    ui.alert('無効なプラン名です: ' + planName);
    return;
  }

  // ---- Step 3: 更新モード選択 ----
  var modeInput = ui.alert(
    'インポートモード選択',
    '既に登録済みの顧客データも、CSVの情報で列を修正しますか？\n\n'
    + '「はい」→ 新規追加 ＋ 既存顧客の列ずれを修正（会話履歴・学習進捗は保持）\n'
    + '「いいえ」→ 新規追加のみ（既存はスキップ）',
    ui.ButtonSet.YES_NO
  );
  if (modeInput === ui.Button.CLOSE) return;
  var updateExisting = (modeInput === ui.Button.YES);

  // ---- Step 4: 確認 ----
  var modeLabel = updateExisting ? '新規追加 ＋ 既存更新' : '新規追加のみ';
  var confirm = ui.alert(
    'インポート確認',
    'シート「' + importSheetName + '」のデータを\n'
    + '「' + PLAN_SHEET_MAP[planName] + '」にインポートします。\n\n'
    + 'モード: ' + modeLabel + '\n\n'
    + 'よろしいですか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  // ---- Step 5: インポート実行 ----
  try {
    ss.toast('インポートを開始しています...', 'CSVインポート', -1);
    var result = executeImport(ss, importSheetName, planName, 0, updateExisting);

    if (result._continued) {
      ui.alert(
        'データ件数が多いため、バックグラウンドで継続処理中です。\n\n'
        + '現在の進捗:\n'
        + '  新規追加: ' + result.success + '件\n'
        + '  更新: ' + result.updated + '件\n'
        + '  スキップ: ' + result.skipped + '件\n\n'
        + '完了時にトースト通知でお知らせします。'
      );
    } else {
      ui.alert(
        'インポート完了\n\n'
        + '新規追加: ' + result.success + '件\n'
        + '更新: ' + result.updated + '件\n'
        + 'スキップ: ' + result.skipped + '件\n'
        + (result.errors.length > 0 ? '\nエラー:\n' + result.errors.join('\n') : '')
      );
    }
  } catch (e) {
    ui.alert('インポートエラー:\n' + e.message);
  }
}

/**
 * CSVインポートを実行する（バッチ書き込み版）
 * 全レコードをメモリ上で処理し、一括でシートに書き込むことで高速化
 * 大規模CSVの場合はチャンク分割+トリガー継続で6分制限を回避
 * @param {Spreadsheet} ss - スプレッドシート
 * @param {string} importSheetName - インポート元シート名
 * @param {string} planName - プラン名（SPS/STD/ELT/PRM）
 * @param {number} [startIdx=0] - 処理開始インデックス（継続時に使用）
 * @param {boolean} [updateExisting=false] - 既存顧客のCSV由来列を上書き更新するか
 * @returns {Object} { success, skipped, updated, errors }
 */
function executeImport(ss, importSheetName, planName, startIdx, updateExisting) {
  var TIME_LIMIT_MS = 4.5 * 60 * 1000;
  var execStart = Date.now();

  startIdx = startIdx || 0;
  updateExisting = updateExisting || false;

  var importSheet = ss.getSheetByName(importSheetName);
  if (!importSheet) throw new Error('シート「' + importSheetName + '」が見つかりません。');

  var lastRow = importSheet.getLastRow();
  var lastCol = importSheet.getLastColumn();
  if (lastRow < 3) throw new Error('データが不足しています（最低3行必要: ヘッダー2行 + データ1行）。');

  var headers = importSheet.getRange(2, 1, 1, lastCol).getValues()[0];
  var colMap = buildColumnMap(headers);

  var data = importSheet.getRange(3, 1, lastRow - 2, lastCol).getValues();

  var dbSheetName = PLAN_SHEET_MAP[planName];
  var dbSheet;
  try {
    dbSheet = getSheet(dbSheetName);
  } catch (e) {
    throw new Error('顧客DBシート「' + dbSheetName + '」が見つかりません。初期セットアップを実行してください。');
  }

  // 既存の顧客名 → 行番号マップ（更新モード用）
  var existingNames = {};
  var dbLastRow = getActualLastDataRow_(dbSheet);
  if (dbLastRow >= 2) {
    var existingData = dbSheet.getRange(2, DB_COL.NAME, dbLastRow - 1, 1).getValues();
    for (var e = 0; e < existingData.length; e++) {
      if (existingData[e][0]) {
        existingNames[existingData[e][0].toString().trim()] = e + 2;
      }
    }
  }

  var props = PropertiesService.getScriptProperties();
  var prevResult = null;
  if (startIdx > 0) {
    try {
      prevResult = JSON.parse(props.getProperty('csv_import_result') || 'null');
    } catch (_) {}
  }
  var result = prevResult || { success: 0, skipped: 0, updated: 0, errors: [] };

  var rowsToWrite = [];
  var rowsToUpdate = [];
  var processedUpTo = data.length;

  for (var i = startIdx; i < data.length; i++) {
    if (i > startIdx && i % 100 === 0 && (Date.now() - execStart) > TIME_LIMIT_MS) {
      processedUpTo = i;
      break;
    }

    try {
      var row = data[i];
      var record = extractRecord(row, colMap);

      if (!record.customerName) {
        result.skipped++;
        continue;
      }

      var existingRow = existingNames[record.customerName];
      if (existingRow) {
        if (updateExisting) {
          rowsToUpdate.push({ dbRow: existingRow, record: record });
          result.updated++;
        } else {
          result.skipped++;
        }
        continue;
      }

      var newRow = buildDbRow(record, planName);
      rowsToWrite.push(newRow);
      existingNames[record.customerName] = true;
      result.success++;
    } catch (err) {
      result.errors.push('行' + (i + 3) + ': ' + err.message);
    }
  }

  // ---- 新規行のバッチ書き込み ----
  if (rowsToWrite.length > 0) {
    var writeStartRow = Math.max(dbLastRow, 1) + 1;
    dbSheet.getRange(writeStartRow, 1, rowsToWrite.length, rowsToWrite[0].length)
      .setValues(rowsToWrite);

    dbSheet.getRange(writeStartRow, DB_COL.JOIN_DATE, rowsToWrite.length, 1)
      .setNumberFormat('@');
    dbSheet.getRange(writeStartRow, DB_COL.BIRTHDAY, rowsToWrite.length, 1)
      .setNumberFormat('@');
  }

  // ---- 既存行の列修正（CSV由来の列のみ上書き、会話履歴等は保持） ----
  if (rowsToUpdate.length > 0) {
    var CSV_COLUMNS = [
      { col: DB_COL.REGISTER_ID, key: 'lstepNumericId' },
      { col: DB_COL.LINE_NAME,   key: 'displayName' },
      { col: DB_COL.JOIN_DATE,   key: 'joinDate' },
      { col: DB_COL.COURSE,      key: 'course' },
      { col: DB_COL.PAYMENT,     key: 'payment' },
      { col: DB_COL.FLAG,        key: 'caution' },
      { col: DB_COL.MEMO,        key: 'memo' },
      { col: DB_COL.EMAIL,       key: 'email' },
      { col: DB_COL.PHONE,       key: 'phone' },
      { col: DB_COL.BIRTHDAY,    key: 'birthday' }
    ];

    var totalCols = DB_TOTAL_COLS;
    var allData = dbSheet.getRange(2, 1, dbLastRow - 1, totalCols).getValues();

    for (var u = 0; u < rowsToUpdate.length; u++) {
      var upd = rowsToUpdate[u];
      var rec = upd.record;
      var dataIdx = upd.dbRow - 2;
      for (var c = 0; c < CSV_COLUMNS.length; c++) {
        var val = rec[CSV_COLUMNS[c].key] || '';
        if (val) {
          allData[dataIdx][CSV_COLUMNS[c].col - 1] = val;
        }
      }
    }

    dbSheet.getRange(2, 1, allData.length, totalCols).setValues(allData);

    dbSheet.getRange(2, DB_COL.JOIN_DATE, allData.length, 1).setNumberFormat('@');
    dbSheet.getRange(2, DB_COL.BIRTHDAY, allData.length, 1).setNumberFormat('@');
  }

  if (rowsToWrite.length > 0 || rowsToUpdate.length > 0) {
    SpreadsheetApp.flush();
  }

  // 未処理の行が残っている場合 → 継続トリガーを設定
  if (processedUpTo < data.length) {
    result.errors = result.errors.slice(0, 20);
    props.setProperty('csv_import_state', JSON.stringify({
      importSheetName: importSheetName,
      planName: planName,
      startIdx: processedUpTo,
      updateExisting: updateExisting
    }));
    props.setProperty('csv_import_result', JSON.stringify(result));

    ScriptApp.newTrigger('continueImport')
      .timeBased()
      .after(3000)
      .create();

    Logger.log('インポート中断: ' + processedUpTo + '/' + data.length
      + ' 行処理済み。3秒後に継続します。');
    result._continued = true;
    return result;
  }

  cleanupImportState();
  return result;
}

/**
 * 時間制限で中断されたインポートを継続する（トリガーから呼ばれる）
 */
function continueImport() {
  var props = PropertiesService.getScriptProperties();
  var stateJson = props.getProperty('csv_import_state');
  if (!stateJson) {
    cleanupImportState();
    return;
  }

  var state;
  try {
    state = JSON.parse(stateJson);
  } catch (_) {
    cleanupImportState();
    return;
  }

  // 継続トリガーを削除（再設定は executeImport 内で行う）
  deleteTriggerByName('continueImport');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var result = executeImport(ss, state.importSheetName, state.planName, state.startIdx, state.updateExisting);

    if (!result._continued) {
      SpreadsheetApp.getActiveSpreadsheet().toast(
        '新規: ' + result.success + '件 / 更新: ' + result.updated + '件 / スキップ: ' + result.skipped + '件'
        + (result.errors.length > 0 ? ' / エラー: ' + result.errors.length + '件' : ''),
        'CSVインポート完了',
        10
      );
      cleanupImportState();
    }
  } catch (e) {
    Logger.log('継続インポートエラー: ' + e.message);
    cleanupImportState();
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'エラー: ' + e.message, 'CSVインポート失敗', 10
    );
  }
}

/**
 * インポート状態のクリーンアップ
 */
function cleanupImportState() {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('csv_import_state');
  props.deleteProperty('csv_import_result');
  deleteTriggerByName('continueImport');
}

/**
 * 顧客DBシートの空行を削除し、データの間に空いた行があれば詰める
 * getLastRow()が膨張する問題や、4499行目にデータが飛ぶ問題を修正する
 * メニュー「サポート自動返信」から手動実行可能
 */
function cleanupDbSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var plans = Object.keys(PLAN_SHEET_MAP);
  var totalCleaned = 0;

  for (var p = 0; p < plans.length; p++) {
    var sheetName = PLAN_SHEET_MAP[plans[p]];
    var sheet;
    try {
      sheet = getSheet(sheetName);
    } catch (_) {
      continue;
    }

    var rawLastRow = sheet.getLastRow();
    if (rawLastRow < 2) continue;

    var totalCols = DB_TOTAL_COLS;
    var allData = sheet.getRange(2, 1, rawLastRow - 1, totalCols).getValues();

    var validRows = [];
    for (var i = 0; i < allData.length; i++) {
      var name = allData[i][DB_COL.NAME - 1];
      if (name && name.toString().trim() !== '') {
        validRows.push(allData[i]);
      }
    }

    var emptyRemoved = allData.length - validRows.length;
    if (emptyRemoved === 0) continue;

    sheet.getRange(2, 1, rawLastRow - 1, totalCols).clearContent();

    if (validRows.length > 0) {
      sheet.getRange(2, 1, validRows.length, totalCols).setValues(validRows);
      sheet.getRange(2, DB_COL.JOIN_DATE, validRows.length, 1).setNumberFormat('@');
      sheet.getRange(2, DB_COL.BIRTHDAY, validRows.length, 1).setNumberFormat('@');
    }

    SpreadsheetApp.flush();
    totalCleaned += emptyRemoved;
    Logger.log(sheetName + ': ' + emptyRemoved + ' 空行を削除（データ行: ' + validRows.length + '）');
  }

  if (totalCleaned > 0) {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      totalCleaned + ' 個の空行を削除しました', '顧客DBクリーンアップ完了', 10
    );
  } else {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      '空行はありませんでした', '顧客DBクリーンアップ完了', 5
    );
  }
}

/**
 * 指定名のトリガーを削除する
 * @param {string} functionName - トリガーの関数名
 */
function deleteTriggerByName(functionName) {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === functionName) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

/**
 * ヘッダー行からカラムマッピングを構築する
 * @param {Array} headers - ヘッダー行の配列
 * @returns {Object} カラムインデックスのマップ
 */
function buildColumnMap(headers) {
  var map = {};
  for (var i = 0; i < headers.length; i++) {
    var h = headers[i].toString().trim();
    switch (h) {
      case 'ID':           map.id = i; break;
      case '表示名':       map.displayName = i; break;
      case '対応マーク':   map.mark = i; break;
      case '個別メモ':     map.memo = i; break;
      case '?要注意?':     map.caution = i; break;
      case '退会者':       map.retired = i; break;
      case 'ゴール（コース名）': map.goal = i; break;
      case '本名':         map.realName = i; break;
      case '姓':           map.lastName = i; break;
      case '名':           map.firstName = i; break;
      case '入会日':       map.joinDate = i; break;
      case '生年月日':     map.birthday = i; break;
      case 'メールアドレス': map.email = i; break;
      case '電話番号':     map.phone = i; break;
    }

    // 支払いタグ（動的に検出）
    if (['自社分割', '一括', 'アップセル', '京都信販', '日本プラム',
         'CBS', 'クレカ一括', '銀振一括'].indexOf(h) !== -1) {
      if (!map.paymentTags) map.paymentTags = [];
      map.paymentTags.push({ name: h, index: i });
    }
  }
  return map;
}

/**
 * CSVの1行からレコードを抽出する
 * @param {Array} row - データ行
 * @param {Object} colMap - カラムマッピング
 * @returns {Object} 抽出されたレコード
 */
function extractRecord(row, colMap) {
  var get = function(key) {
    if (colMap[key] === undefined || row[colMap[key]] === undefined) return '';
    return row[colMap[key]].toString().trim();
  };

  // 日付型を yyyy/MM/dd 文字列に変換するヘルパー
  var getDate = function(key) {
    if (colMap[key] === undefined || row[colMap[key]] === undefined) return '';
    var val = row[colMap[key]];
    // Date型の場合はフォーマットして返す
    if (val instanceof Date && !isNaN(val.getTime())) {
      var y = val.getFullYear();
      var m = ('0' + (val.getMonth() + 1)).slice(-2);
      var d = ('0' + val.getDate()).slice(-2);
      return y + '/' + m + '/' + d;
    }
    return val.toString().trim();
  };

  // 顧客名の決定: 本名 > 姓+名 > 表示名
  var realName = get('realName');
  var lastName = get('lastName');
  var firstName = get('firstName');
  var displayName = get('displayName');

  var customerName = '';
  if (realName) {
    customerName = realName;
  } else if (lastName || firstName) {
    customerName = (lastName + firstName).trim();
  } else {
    customerName = displayName;
  }

  // 支払い状況（タグから構築）
  var paymentParts = [];
  if (colMap.paymentTags) {
    for (var i = 0; i < colMap.paymentTags.length; i++) {
      var tag = colMap.paymentTags[i];
      if (row[tag.index] && row[tag.index].toString() === '1') {
        paymentParts.push(tag.name);
      }
    }
  }

  // 要注意フラグ
  var cautionVal = get('caution');
  var caution = (cautionVal === '1') ? '要注意' : '';

  return {
    lstepId: '',  // 空にする（LINE userIdが来た時に自動保存される）
    customerName: customerName,
    displayName: displayName,
    joinDate: getDate('joinDate'),
    course: get('goal'),
    payment: paymentParts.join(', '),
    caution: caution,
    memo: get('memo'),
    email: get('email'),
    phone: get('phone'),
    birthday: getDate('birthday'),
    lstepNumericId: get('id')
  };
}

/**
 * レコードから顧客DBの行データを構築する
 * @param {Object} record - 抽出されたレコード
 * @param {string} planName - プラン名
 * @returns {Array} 顧客DBの1行データ
 */
function buildDbRow(record, planName) {
  var newRow = new Array(DB_TOTAL_COLS);
  for (var i = 0; i < newRow.length; i++) newRow[i] = '';

  newRow[DB_COL.LSTEP_ID - 1] = record.lstepId;
  newRow[DB_COL.PLAN - 1] = planName;
  newRow[DB_COL.NAME - 1] = record.customerName;
  newRow[DB_COL.LINE_NAME - 1] = record.displayName;
  newRow[DB_COL.JOIN_DATE - 1] = record.joinDate;
  newRow[DB_COL.COURSE - 1] = record.course;
  newRow[DB_COL.PROGRESS - 1] = '';
  newRow[DB_COL.PAYMENT - 1] = record.payment;
  newRow[DB_COL.STAFF - 1] = '';
  newRow[DB_COL.FLAG - 1] = record.caution;
  newRow[DB_COL.LAST_CONTACT - 1] = '';
  newRow[DB_COL.MEMO - 1] = record.memo || '';
  newRow[DB_COL.EMAIL - 1] = record.email || '';
  newRow[DB_COL.REGISTER_ID - 1] = record.lstepNumericId || '';
  newRow[DB_COL.PHONE - 1] = record.phone || '';
  newRow[DB_COL.BIRTHDAY - 1] = record.birthday || '';
  newRow[DB_COL.LEARNING_STAGE - 1] = '';

  return newRow;
}
