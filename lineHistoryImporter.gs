/**
 * lineHistoryImporter.gs
 * LINE公式アカウントのチャット履歴CSV（Google Drive上）を
 * 顧客DBの会話履歴に一括インポートする
 *
 * 使い方:
 *   1. LINE OA管理画面 → チャット → 設定 → CSVバックアップをダウンロード
 *   2. ZIPを解凍し、CSVフォルダをGoogle Driveにアップロード
 *   3. 設定シートに「LINE_CSV_FOLDER_ID」= DriveフォルダIDを追加
 *   4. メニュー「LINE履歴をインポート」を実行
 */

// ===================================================================
// メイン処理
// ===================================================================

/**
 * LINE履歴インポートを開始（メニューから呼び出し）
 * Driveフォルダのサブフォルダ名から自動的にプランを判定し全プラン処理
 */
function importLineHistory() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);

  if (!settingsSheet) {
    ui.alert('設定シートが見つかりません。');
    return;
  }

  var data = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues();
  var config = {};
  data.forEach(function(row) {
    if (row[0]) config[String(row[0]).trim()] = row[1];
  });

  var folderId = config['LINE_CSV_FOLDER_ID'];
  if (!folderId) {
    ui.alert(
      'LINE_CSV_FOLDER_ID が設定されていません。\n\n'
      + '設定シートに以下を追加してください:\n'
      + '  項目名: LINE_CSV_FOLDER_ID\n'
      + '  値: Google DriveフォルダのID\n\n'
      + 'フォルダIDはURLの末尾部分です:\n'
      + 'https://drive.google.com/drive/folders/【ここがID】'
    );
    return;
  }

  var result = ui.alert(
    'LINE履歴インポート',
    'Google Drive フォルダからLINE履歴を会話履歴SSにインポートします。\n\n'
    + 'フォルダID: ' + folderId + '\n'
    + 'サブフォルダ名からプランを自動判定します（PRM/STD/ELT/SPS）。\n\n'
    + '※ 大量のファイルがある場合、複数回に分けて自動実行されます。\n'
    + '開始しますか？',
    ui.ButtonSet.YES_NO
  );

  if (result !== ui.Button.YES) return;

  lineNameLookupCache_ = null;
  importDiagnostics_ = [];
  resetImportProgress_();
  runImportBatch_(folderId, '');
}

/**
 * 進捗リセット
 */
function resetImportProgress_() {
  var props = PropertiesService.getScriptProperties();
  var keys = ['LINE_IMPORT_PROCESSED', 'LINE_IMPORT_MATCHED', 'LINE_IMPORT_CREATED',
              'LINE_IMPORT_SKIPPED', 'LINE_IMPORT_ERRORS', 'LINE_IMPORT_OFFSET'];
  for (var i = 0; i < keys.length; i++) {
    props.deleteProperty(keys[i]);
  }
  clearFileListCache_();
}

/**
 * バッチ処理のメインループ
 * サブフォルダを走査してプランを自動判定し、会話履歴SSへ書込む
 */
function runImportBatch_(folderId, planName) {
  var startTime = new Date().getTime();
  var MAX_RUNTIME_MS = 4 * 60 * 1000;

  var props = PropertiesService.getScriptProperties();
  var offset = parseInt(props.getProperty('LINE_IMPORT_OFFSET') || '0');
  var processed = parseInt(props.getProperty('LINE_IMPORT_PROCESSED') || '0');
  var matched = parseInt(props.getProperty('LINE_IMPORT_MATCHED') || '0');
  var created = parseInt(props.getProperty('LINE_IMPORT_CREATED') || '0');
  var skipped = parseInt(props.getProperty('LINE_IMPORT_SKIPPED') || '0');
  var errors = parseInt(props.getProperty('LINE_IMPORT_ERRORS') || '0');

  // ファイルリスト: 初回はフォルダ走査してキャッシュ、2回目以降はキャッシュから取得
  var fileList = loadFileListCache_();
  if (!fileList) {
    var folder;
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (e) {
      Logger.log('フォルダが見つかりません: ' + folderId);
      try { SpreadsheetApp.getActiveSpreadsheet().toast(
        'Google Driveフォルダが見つかりません。IDを確認してください。', 'エラー', 10
      ); } catch (ignore) {}
      return;
    }

    var fileEntries = [];
    collectCsvFiles_(folder, planName || 'STD', fileEntries);
    fileEntries.sort(function(a, b) {
      return a.file.getName().localeCompare(b.file.getName());
    });

    fileList = fileEntries.map(function(e) {
      return { id: e.file.getId(), plan: e.plan, name: e.file.getName() };
    });
    saveFileListCache_(fileList);
    Logger.log('フォルダ走査完了: ' + fileList.length + ' ファイル発見（経過 '
      + Math.round((new Date().getTime() - startTime) / 1000) + '秒）');
  }

  var totalFiles = fileList.length;

  if (offset === 0) {
    try { SpreadsheetApp.getActiveSpreadsheet().toast(
      '処理開始: ' + totalFiles + ' ファイル', 'LINE履歴インポート', 5
    ); } catch (ignore) {}
  }

  Logger.log('バッチ開始: offset=' + offset + '/' + totalFiles
    + ' (processed=' + processed + ', matched=' + matched + ', skipped=' + skipped + ')');

  buildLineNameLookup_();
  initHistoryBatchCache_();

  for (var i = offset; i < totalFiles; i++) {
    var elapsed = new Date().getTime() - startTime;
    if (elapsed > MAX_RUNTIME_MS) {
      flushHistoryBatchCache_();
      flushDiagnostics_();
      saveImportProgress_(props, i, processed, matched, created, skipped, errors);
      scheduleContinuation_();
      Logger.log('タイムアウト中断: ' + i + '/' + totalFiles + ' 処理済み。自動再開をスケジュール');
      try { SpreadsheetApp.getActiveSpreadsheet().toast(
        '進捗: ' + i + '/' + totalFiles + '（書込み: ' + matched + '）\n10秒後に自動再開',
        'LINE履歴インポート', 10
      ); } catch (ignore) {}
      return;
    }

    var entry = fileList[i];
    try {
      var file = DriveApp.getFileById(entry.id);
      var result = processLineCsvFile_(file, entry.plan);
      processed++;
      if (result === 'written') matched++;
      else skipped++;
    } catch (e) {
      errors++;
      Logger.log('エラー [' + (entry.name || entry.id) + ']: ' + e.message);
    }

    if ((i + 1) % 50 === 0) {
      try { SpreadsheetApp.getActiveSpreadsheet().toast(
        '進捗: ' + (i + 1) + '/' + totalFiles, 'LINE履歴インポート', 3
      ); } catch (ignore) {}
    }
  }

  flushHistoryBatchCache_();

  var unmatchedCount = importDiagnostics_.filter
    ? importDiagnostics_.filter(function(d) { return d.type === 'unmatched'; }).length
    : 0;

  flushDiagnostics_();
  resetImportProgress_();
  cleanupImportTriggers_();

  Logger.log('インポート完了: processed=' + processed + ', matched=' + matched
    + ', skipped=' + skipped + ', errors=' + errors);

  try {
    var diagMsg = '';
    if (unmatchedCount > 0) {
      diagMsg = '\n\n⚠ 未マッチ: ' + unmatchedCount + '件\n'
        + '「インポートログ」シートで詳細を確認してください。';
    }
    SpreadsheetApp.getUi().alert(
      'LINE履歴インポート完了\n\n'
      + '処理ファイル数: ' + processed + '\n'
      + '書込み: ' + matched + '\n'
      + 'スキップ: ' + skipped + '\n'
      + 'エラー: ' + errors
      + diagMsg
    );
  } catch (ignore) {
    Logger.log('（トリガー実行のためUIアラートをスキップ）');
  }
}

/**
 * フォルダ名からプラン名を自動検出する
 * プラン名が見つからない場合は 'STD' にフォールバックし、ログに警告を出す
 * @param {string} folderName - フォルダ名
 * @returns {string} プラン名（検出不可でも 'STD' を返す）
 */
function detectPlanFromFolderName_(folderName) {
  var upper = folderName.toUpperCase();
  var plans = ['PRM', 'STD', 'ELT', 'SPS'];
  for (var i = 0; i < plans.length; i++) {
    if (upper.indexOf(plans[i]) !== -1) return plans[i];
  }
  Logger.log('⚠ フォルダ「' + folderName + '」からプランを検出できません。STDとして処理します。');
  return 'STD';
}

/**
 * フォルダを再帰的に走査し、CSVファイルを収集する
 * サブフォルダ名からプラン名を自動判定し、深い階層でも親から継承する
 * @param {Folder} folder - 走査するフォルダ
 * @param {string} inheritedPlan - 親から継承したプラン名
 * @param {Array} entries - 結果を格納する配列（{ file, plan }）
 */
function collectCsvFiles_(folder, inheritedPlan, entries) {
  // このフォルダ名からプラン名を再判定（ルートは継承値を使う）
  var folderName = folder.getName();
  var currentPlan = inheritedPlan;
  var upper = folderName.toUpperCase();
  var plans = ['PRM', 'STD', 'ELT', 'SPS'];
  for (var i = 0; i < plans.length; i++) {
    if (upper.indexOf(plans[i]) !== -1) {
      currentPlan = plans[i];
      break;
    }
  }

  // このフォルダ直下のCSVファイルを収集（MimeType.CSV + .csv拡張子の両方）
  var seen = {};
  var csvFiles = folder.getFilesByType(MimeType.CSV);
  while (csvFiles.hasNext()) {
    var f = csvFiles.next();
    seen[f.getId()] = true;
    entries.push({ file: f, plan: currentPlan });
  }

  // MimeType.CSV で取得できなかった .csv ファイルも収集
  var allFiles = folder.getFiles();
  while (allFiles.hasNext()) {
    var af = allFiles.next();
    if (seen[af.getId()]) continue;
    if (af.getName().toLowerCase().match(/\.csv$/)) {
      entries.push({ file: af, plan: currentPlan });
    }
  }

  // サブフォルダを再帰走査
  var subFolders = folder.getFolders();
  while (subFolders.hasNext()) {
    collectCsvFiles_(subFolders.next(), currentPlan, entries);
  }
}

// ===================================================================
// ファイルリストキャッシュ（フォルダ再走査を回避）
// ===================================================================

/**
 * ファイルリストをCacheServiceに保存する（TTL 6時間）
 * @param {Array} fileList - [{id, plan, name}, ...]
 */
function saveFileListCache_(fileList) {
  try {
    var json = JSON.stringify(fileList);
    if (json.length > 95000) {
      var half = Math.ceil(fileList.length / 2);
      CacheService.getScriptCache().putAll({
        'LINE_IMPORT_FILES_0': JSON.stringify(fileList.slice(0, half)),
        'LINE_IMPORT_FILES_1': JSON.stringify(fileList.slice(half)),
        'LINE_IMPORT_FILES_COUNT': String(2)
      }, 21600);
    } else {
      CacheService.getScriptCache().putAll({
        'LINE_IMPORT_FILES_0': json,
        'LINE_IMPORT_FILES_COUNT': String(1)
      }, 21600);
    }
  } catch (e) {
    Logger.log('ファイルリストキャッシュ保存エラー: ' + e.message);
  }
}

/**
 * CacheServiceからファイルリストを取得する
 * @returns {Array|null} [{id, plan, name}, ...] or null
 */
function loadFileListCache_() {
  try {
    var cache = CacheService.getScriptCache();
    var countStr = cache.get('LINE_IMPORT_FILES_COUNT');
    if (!countStr) return null;

    var count = parseInt(countStr);
    var all = [];
    for (var i = 0; i < count; i++) {
      var chunk = cache.get('LINE_IMPORT_FILES_' + i);
      if (!chunk) return null;
      all = all.concat(JSON.parse(chunk));
    }
    Logger.log('ファイルリストをキャッシュから取得: ' + all.length + '件');
    return all;
  } catch (e) {
    Logger.log('ファイルリストキャッシュ読込エラー: ' + e.message);
    return null;
  }
}

/**
 * ファイルリストキャッシュをクリアする
 */
function clearFileListCache_() {
  try {
    var cache = CacheService.getScriptCache();
    cache.removeAll(['LINE_IMPORT_FILES_0', 'LINE_IMPORT_FILES_1', 'LINE_IMPORT_FILES_COUNT']);
  } catch (e) {}
}

// ===================================================================
// 進捗保存・継続スケジュール
// ===================================================================

/**
 * インポート進捗をScriptPropertiesに保存する
 */
function saveImportProgress_(props, offset, processed, matched, created, skipped, errors) {
  props.setProperties({
    'LINE_IMPORT_OFFSET': String(offset),
    'LINE_IMPORT_PROCESSED': String(processed),
    'LINE_IMPORT_MATCHED': String(matched),
    'LINE_IMPORT_CREATED': String(created),
    'LINE_IMPORT_SKIPPED': String(skipped),
    'LINE_IMPORT_ERRORS': String(errors)
  });
}

/**
 * 継続実行トリガーをスケジュールする
 */
function scheduleContinuation_() {
  cleanupImportTriggers_();
  ScriptApp.newTrigger('continueLineImport')
    .timeBased()
    .after(10 * 1000)
    .create();
}

/**
 * タイマートリガーから呼ばれる再開用関数
 */
function continueLineImport() {
  historySs_ = null;
  lineNameLookupCache_ = null;
  historyBatchCache_ = null;

  Logger.log('=== continueLineImport 開始 ===');

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    var data = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues();
    var config = {};
    data.forEach(function(row) {
      if (row[0]) config[String(row[0]).trim()] = row[1];
    });

    var folderId = config['LINE_CSV_FOLDER_ID'];

    if (!folderId) {
      Logger.log('LINE_CSV_FOLDER_ID が設定されていません。');
      cleanupImportTriggers_();
      resetImportProgress_();
      clearFileListCache_();
      return;
    }

    cleanupImportTriggers_();
    runImportBatch_(folderId, '');
  } catch (e) {
    Logger.log('continueLineImport エラー: ' + e.message + '\n' + e.stack);
    cleanupImportTriggers_();
    resetImportProgress_();
  }
}

/**
 * インポート用トリガーをクリーンアップ
 */
function cleanupImportTriggers_() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'continueLineImport') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

// ===================================================================
// 顧客DBルックアップキャッシュ（インポート中のDB再読込を回避）
// ===================================================================

var lineNameLookupCache_ = null;

/**
 * 全プランの顧客DBからLINE表示名→{顧客名, userId, plan} のマップを構築する
 * 同じLINE表示名が複数プランに存在する場合は配列で保持し、プランで絞り込みできるようにする
 * インポート処理の冒頭で1回だけ呼び出し、以降はキャッシュから参照する
 * @returns {Object} { lineName: [{ name, userId, plan }, ...], ... }
 */
function buildLineNameLookup_() {
  if (lineNameLookupCache_) return lineNameLookupCache_;

  var map = {};
  var planNames = Object.keys(PLAN_SHEET_MAP);

  for (var p = 0; p < planNames.length; p++) {
    var dbSheetName = PLAN_SHEET_MAP[planNames[p]];
    try {
      var sheet = getSheet(dbSheetName);
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) continue;

      var data = sheet.getRange(2, 1, lastRow - 1, DB_TOTAL_COLS).getValues();
      for (var i = 0; i < data.length; i++) {
        var lineName = String(data[i][DB_COL.LINE_NAME - 1] || '').trim();
        if (!lineName) continue;
        var entry = {
          name: String(data[i][DB_COL.NAME - 1] || '').trim(),
          userId: String(data[i][DB_COL.LSTEP_ID - 1] || '').trim(),
          plan: planNames[p]
        };
        if (!map[lineName]) {
          map[lineName] = [entry];
        } else {
          map[lineName].push(entry);
        }
      }
    } catch (e) {
      Logger.log('顧客DBルックアップ構築エラー（' + dbSheetName + '）: ' + e.message);
    }
  }

  lineNameLookupCache_ = map;
  return map;
}

/**
 * LINE表示名とプラン名から最適な顧客マッチを返す
 * @param {Array} matches - buildLineNameLookup_ の結果配列
 * @param {string} planName - CSVのプラン名
 * @returns {Object} { name, userId, plan }
 */
function bestMatch_(matches, planName) {
  if (!matches || matches.length === 0) return null;
  for (var i = 0; i < matches.length; i++) {
    if (matches[i].plan === planName) return matches[i];
  }
  return matches[0];
}

/**
 * LINE表示名を正規化する（全角→半角、スペース除去、小文字化）
 * @param {string} name - LINE表示名
 * @returns {string} 正規化された名前
 */
function normalizeLineName_(name) {
  if (!name) return '';
  var s = name.toString().trim();
  s = s.replace(/[\u3000\s]+/g, '');
  s = s.replace(/[Ａ-Ｚａ-ｚ０-９]/g, function(c) {
    return String.fromCharCode(c.charCodeAt(0) - 0xFEE0);
  });
  s = s.replace(/[ー−‐–—―]/g, '-');
  return s.toLowerCase();
}

/**
 * 完全一致で見つからない場合にファジーマッチを試みる
 * 正規化比較 → 顧客名の部分一致 → 前方一致の順に試行
 * @param {Object} lookup - buildLineNameLookup_ の結果マップ
 * @param {string} lineDisplayName - CSVから取得したLINE表示名
 * @param {string} planName - プラン名
 * @returns {Object|null} マッチ結果 { name, userId, plan }
 */
function fuzzyMatch_(lookup, lineDisplayName, planName) {
  var normalizedTarget = normalizeLineName_(lineDisplayName);
  if (!normalizedTarget || normalizedTarget.length < 2) return null;

  var keys = Object.keys(lookup);
  var candidates = [];

  for (var i = 0; i < keys.length; i++) {
    var normalizedKey = normalizeLineName_(keys[i]);
    if (!normalizedKey) continue;

    // 正規化後の完全一致（全角/半角・スペースの違いを吸収）
    if (normalizedKey === normalizedTarget) {
      var m = bestMatch_(lookup[keys[i]], planName);
      if (m) return m;
    }

    // 部分一致（短すぎる名前の誤マッチ防止: 双方3文字以上が必要）
    if (normalizedKey.length >= 3 && normalizedTarget.length >= 3) {
      if (normalizedKey.indexOf(normalizedTarget) !== -1 || normalizedTarget.indexOf(normalizedKey) !== -1) {
        var lenDiff = Math.abs(normalizedKey.length - normalizedTarget.length);
        if (lenDiff <= 5) {
          candidates.push({ key: keys[i], entries: lookup[keys[i]], score: lenDiff });
        }
      }
    }
  }

  if (candidates.length > 0) {
    candidates.sort(function(a, b) { return a.score - b.score; });
    return bestMatch_(candidates[0].entries, planName);
  }
  return null;
}

// ===================================================================
// バッチ処理用インメモリキャッシュ
// 全プランのシートデータを一括読み込み → メモリ上で更新 → 一括書戻し
// ファイルごとのシートAPI呼び出しを排除し、タイムアウトを防止する
// ===================================================================

var historyBatchCache_ = null;

/**
 * 全プランの会話履歴シートデータをメモリに一括読み込みする
 * バッチ処理の冒頭で1回だけ呼び出す
 */
function initHistoryBatchCache_() {
  historyBatchCache_ = {};
  var plans = ['SPS', 'STD', 'ELT', 'PRM'];

  for (var p = 0; p < plans.length; p++) {
    var sheet = getHistorySheet_(plans[p]);
    if (!sheet) continue;

    var lastRow = sheet.getLastRow();
    var data = [];
    if (lastRow >= 2) {
      data = sheet.getRange(2, 1, lastRow - 1, HIST_TOTAL_COLS).getValues();
    }

    var nameIndex = {};
    for (var i = 0; i < data.length; i++) {
      var name = String(data[i][HIST_COL.NAME - 1] || '').trim();
      if (name) nameIndex[name] = i;
    }

    historyBatchCache_[plans[p]] = {
      sheet: sheet,
      data: data,
      nameIndex: nameIndex,
      changed: false
    };
  }

  Logger.log('バッチキャッシュ初期化完了: ' + plans.filter(function(pl) {
    return !!historyBatchCache_[pl];
  }).map(function(pl) {
    return pl + '(' + historyBatchCache_[pl].data.length + '行)';
  }).join(', '));
}

/**
 * バッチキャッシュ内で顧客データを更新または新規追加する
 * シートには書かず、メモリ上のデータだけを変更する
 */
function updateBatchCache_(planName, customerName, userId, convLog, actionLog, msgCount, lastContactDate) {
  var cache = historyBatchCache_[planName];
  if (!cache) return;

  var target = customerName.toString().trim();
  var idx = cache.nameIndex[target];

  if (idx !== undefined) {
    var row = cache.data[idx];
    var curConv = row[HIST_COL.CONV_LOG - 1] || '';
    var curAction = row[HIST_COL.ACTION_LOG - 1] || '';
    var curCount = parseInt(row[HIST_COL.MSG_COUNT - 1]) || 0;

    if (convLog) {
      var merged = curConv ? curConv + '\n' + convLog : convLog;
      row[HIST_COL.CONV_LOG - 1] = trimConvLog_(merged, CONV_LOG_MAX_LINES);
    }
    if (actionLog) {
      row[HIST_COL.ACTION_LOG - 1] = curAction ? curAction + ', ' + actionLog : actionLog;
    }
    row[HIST_COL.MSG_COUNT - 1] = curCount + msgCount;
    if (lastContactDate) {
      row[HIST_COL.LAST_CONTACT - 1] = lastContactDate;
    }
    if (userId && !row[HIST_COL.USER_ID - 1]) {
      row[HIST_COL.USER_ID - 1] = userId;
    }
  } else {
    var newRow = [customerName, userId, planName, lastContactDate, msgCount, convLog, actionLog];
    cache.data.push(newRow);
    cache.nameIndex[target] = cache.data.length - 1;
  }

  cache.changed = true;
}

/**
 * バッチキャッシュの変更をスプレッドシートに一括書き戻す
 * バッチ終了時・タイムアウト直前に呼び出す
 */
function flushHistoryBatchCache_() {
  if (!historyBatchCache_) return;

  var plans = Object.keys(historyBatchCache_);
  for (var p = 0; p < plans.length; p++) {
    var cache = historyBatchCache_[plans[p]];
    if (!cache || !cache.changed || cache.data.length === 0) continue;

    var sheet = cache.sheet;
    var currentLastRow = sheet.getLastRow();

    if (currentLastRow >= 2) {
      sheet.getRange(2, 1, currentLastRow - 1, HIST_TOTAL_COLS).clearContent();
    }

    var neededRows = cache.data.length + 1;
    if (sheet.getMaxRows() < neededRows) {
      sheet.insertRowsAfter(sheet.getMaxRows(), neededRows - sheet.getMaxRows());
    }

    sheet.getRange(2, 1, cache.data.length, HIST_TOTAL_COLS).setValues(cache.data);
    cache.changed = false;
    Logger.log('会話履歴フラッシュ完了 [' + plans[p] + ']: ' + cache.data.length + '行');
  }

  SpreadsheetApp.flush();
}

// ===================================================================
// メッセージ分類ルール
// ===================================================================

var ACTION_PATTERNS_ = [
  /^【.*?】$/,
  /^【次へ進む】/,
  /^【.*?を確認した】/,
  /^【.*?予約】/,
  /予約が完了しました/,
  /日報提出完了/,
  /成果を報告する/,
  /ゴール設定コース$/,
  /^ゴール設定1on1予約$/,
  /^次回1on1面談予約リンク$/
];

var SYSTEM_PATTERNS_ = [
  /^写真を送信しました/,
  /^動画を送信しました/,
  /^スタンプを送信しました/,
  /^ファイルを送信しました/,
  /^位置情報を送信しました/,
  /^通話を開始しました/,
  /^通話が終了しました/
];

var BROADCAST_PATTERNS_ = [
  /^日報の提出はこちら/,
  /^イベントの確認はこちらから/,
  /^【あと\d+時間】/,
  /開始まで$/,
  /開始時刻です！$/,
  /^今日も一日/,
  /^おはようございます[！!🌞🌅]/,
  /^明日.*のご案内/,
  /^本日.*のご案内/,
  /セミナー.*アーカイブ/,
  /^＼.*／$/,
  /受講生の皆/,
  /皆さん[、,へ]/,
  /LINE登録者限定/,
  /期間限定/,
  /アンケート.*回答/,
  /━{3,}/,
  /■{2,}/,
  /▼.*▼/,
  /^【[^】]{2,30}】\n/
];

var STAFF_NAMES_ = ['小笠原', 'つちや', '土屋', 'おがさわら'];

/**
 * メッセージの種別を判定する
 *
 * 方針: サポート回答の取りこぼしは致命的（AIが過去の回答を知らずに矛盾する）
 *       配信の混入は軽微（余計な情報が入るだけ）
 *       → 迷ったらサポート寄りに倒す
 *
 * 判定順:
 *   1. 確実に配信（内容パターン）
 *   2. 確実にサポート（スタッフ署名）
 *   3. Lステップ自動応答（10秒以内の即レス）
 *   4. User未発言 → 配信
 *   5. User発言後（時間不問）→ サポート（取りこぼし防止）
 *
 * @param {string} senderType - CSVの送信者タイプ（User/Account）
 * @param {string} msgContent - メッセージ内容
 * @param {number|null} msSinceLastUser - 直前のUserメッセージからの経過ミリ秒（null=User未発言）
 * @returns {string} お客様|サポート|配信|行動|システム
 */
function classifyMessage_(senderType, msgContent, msSinceLastUser) {
  if (senderType === 'User') {
    for (var a = 0; a < ACTION_PATTERNS_.length; a++) {
      if (ACTION_PATTERNS_[a].test(msgContent)) return '行動';
    }
    for (var s = 0; s < SYSTEM_PATTERNS_.length; s++) {
      if (SYSTEM_PATTERNS_[s].test(msgContent)) return 'システム';
    }
    return 'お客様';
  }

  if (senderType === 'Account') {
    for (var s2 = 0; s2 < SYSTEM_PATTERNS_.length; s2++) {
      if (SYSTEM_PATTERNS_[s2].test(msgContent)) return 'システム';
    }

    // ── 1. 確実に配信（内容パターン一致）──
    for (var b = 0; b < BROADCAST_PATTERNS_.length; b++) {
      if (BROADCAST_PATTERNS_[b].test(msgContent)) return '配信';
    }

    // ── 2. 確実にサポート（スタッフ署名あり）──
    var tailLines = msgContent.split('\n').slice(-4).join('\n');
    for (var st = 0; st < STAFF_NAMES_.length; st++) {
      if (tailLines.indexOf(STAFF_NAMES_[st]) !== -1) return 'サポート';
    }

    // ── 3. Lステップ自動応答（10秒以内の即レス）──
    if (msSinceLastUser !== null && msSinceLastUser < 10 * 1000) return '配信';

    // ── 4. Userが一度も発言していない → 配信 ──
    if (msSinceLastUser === null) return '配信';

    // ── 5. User発言後のAccountメッセージ（時間不問）→ サポート ──
    // 何日後であろうと、顧客のメッセージに対する返信である可能性を優先する
    return 'サポート';
  }

  return 'システム';
}

/**
 * CSV の日付文字列と時刻文字列からタイムスタンプ（ms）を生成する
 * 複数のフォーマットに対応: YYYY/MM/DD, YYYY-MM-DD, YYYY年M月D日, MM/DD/YYYY
 * @param {string} dateStr - 日付文字列
 * @param {string} timeStr - 時刻文字列（HH:MM or HH:MM:SS）
 * @returns {number|null} ミリ秒タイムスタンプ or null
 */
function parseCsvDateTime_(dateStr, timeStr) {
  if (!dateStr) return null;
  var y, m, d;

  var m1 = dateStr.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m1) { y = parseInt(m1[1]); m = parseInt(m1[2]); d = parseInt(m1[3]); }

  if (!y) {
    var m2 = dateStr.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (m2) { m = parseInt(m2[1]); d = parseInt(m2[2]); y = parseInt(m2[3]); }
  }

  if (!y) {
    var m3 = dateStr.match(/(\d{4})年(\d{1,2})月(\d{1,2})日/);
    if (m3) { y = parseInt(m3[1]); m = parseInt(m3[2]); d = parseInt(m3[3]); }
  }

  if (!y || y < 2000 || y > 2100) return null;

  var hours = 0, mins = 0;
  if (timeStr) {
    var tm = timeStr.match(/(\d{1,2}):(\d{2})/);
    if (tm) { hours = parseInt(tm[1]); mins = parseInt(tm[2]); }
  }

  return new Date(y, m - 1, d, hours, mins).getTime();
}

/**
 * CSV の日付文字列を YYYY/MM/DD 形式に正規化する
 * @param {string} dateStr - 日付文字列
 * @returns {string} YYYY/MM/DD or ''
 */
function normalizeDateStr_(dateStr) {
  if (!dateStr) return '';
  var y, m, d;

  var m1 = dateStr.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m1) { y = m1[1]; m = m1[2]; d = m1[3]; }

  if (!y) {
    var m2 = dateStr.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (m2) { m = m2[1]; d = m2[2]; y = m2[3]; }
  }

  if (!y) {
    var m3 = dateStr.match(/(\d{4})年(\d{1,2})月(\d{1,2})日/);
    if (m3) { y = m3[1]; m = m3[2]; d = m3[3]; }
  }

  if (!y) return '';
  return y + '/' + ('0' + m).slice(-2) + '/' + ('0' + d).slice(-2);
}

/**
 * ノイズ配信（繰返しの定型通知）かどうかをメッセージ内容から判定する
 * @param {string} msgContent - メッセージ内容
 * @returns {boolean}
 */
function isNoiseBroadcast_(msgContent) {
  for (var i = 0; i < NOISE_BROADCAST_PATTERNS_.length; i++) {
    if (NOISE_BROADCAST_PATTERNS_[i].test(msgContent)) return true;
  }
  return false;
}

// ===================================================================
// CSVファイル処理（1行=1顧客方式で会話ログ+行動ログに分離）
// ===================================================================

/**
 * 1つのLINE CSV ファイルを処理して会話履歴SSに書込む
 * 1ファイル=1顧客のチャット履歴 → 会話ログ(F列)と行動ログ(G列)に分離して格納
 * @param {File} file - Google DriveのCSVファイル
 * @param {string} planName - プラン名
 * @returns {string} 'written'|'skipped'
 */
function processLineCsvFile_(file, planName) {
  var content = file.getBlob().getDataAsString('UTF-8');
  if (content.charCodeAt(0) === 0xFEFF) content = content.substring(1);
  var records = splitCsvIntoRecords_(content);

  var headerIdx = -1;
  for (var i = 0; i < Math.min(records.length, 20); i++) {
    var rec = records[i].replace(/^\uFEFF/, '').trim();
    if (rec.indexOf('送信者タイプ') === 0) {
      headerIdx = i;
      break;
    }
  }

  if (headerIdx === -1 || records.length <= headerIdx + 1) {
    Logger.log('スキップ [' + file.getName() + ']: CSVヘッダー（送信者タイプ）が見つかりません');
    return 'skipped';
  }

  var messages = [];
  var lineDisplayName = null;

  for (var j = headerIdx + 1; j < records.length; j++) {
    var row = parseCsvRecord_(records[j]);
    if (row.length < 5) continue;

    var senderType = row[0].trim();
    var senderName = row[1].trim();
    var dateStr = row[2].trim();
    var timeStr = row[3].trim();
    var msgContent = row[4].trim();

    if (!senderType || !dateStr) continue;

    if (senderType === 'User' && !lineDisplayName) {
      lineDisplayName = senderName;
    }

    messages.push({
      type: senderType,
      name: senderName,
      date: dateStr,
      time: timeStr,
      content: msgContent
    });
  }

  if (!lineDisplayName) {
    var fname = file.getName().replace('.csv', '');
    var parts = fname.split('_');
    if (parts.length >= 4) {
      lineDisplayName = parts.slice(3).join('_');
    }
  }

  if (!lineDisplayName) {
    Logger.log('スキップ [' + file.getName() + ']: LINE表示名を特定できません');
    return 'skipped';
  }
  if (messages.length === 0) {
    Logger.log('スキップ [' + file.getName() + ']: メッセージが0件です');
    return 'skipped';
  }

  // 顧客DB照合（完全一致 → ファジーマッチの順に試行）
  var lookup = buildLineNameLookup_();
  var matchList = lookup[lineDisplayName] || null;
  var dbMatch = bestMatch_(matchList, planName);
  var matchMethod = 'exact';
  if (!dbMatch) {
    dbMatch = fuzzyMatch_(lookup, lineDisplayName, planName);
    matchMethod = dbMatch ? 'fuzzy' : 'none';
  }
  var customerName = dbMatch ? dbMatch.name : lineDisplayName;
  var userId = dbMatch ? dbMatch.userId : '';

  // DB照合結果からプランを修正（フォルダ名より顧客DBの方が正確）
  if (dbMatch && dbMatch.plan) {
    planName = dbMatch.plan;
  }

  if (matchMethod === 'none') {
    collectDiagnostic_('unmatched', file.getName(), lineDisplayName, planName);
  } else if (matchMethod === 'fuzzy') {
    collectDiagnostic_('fuzzy', file.getName(), lineDisplayName + ' → ' + customerName, planName);
  }

  // メッセージを分類して会話ログと行動ログに分離
  var convLines = [];
  var actionCounts = {};
  var msgCount = 0;
  var lastContactDate = '';
  var lastUserTime = null;
  var prevContent = null;

  for (var k = 0; k < messages.length; k++) {
    var msg = messages[k];
    var msgText = msg.content;
    if (!msgText) continue;

    var msgTimestamp = parseCsvDateTime_(msg.date, msg.time);

    if (msg.type === 'User') lastUserTime = msgTimestamp;

    var msSinceLastUser = null;
    if (lastUserTime && msgTimestamp && msg.type === 'Account') {
      msSinceLastUser = msgTimestamp - lastUserTime;
    }

    var type = classifyMessage_(msg.type, msgText, msSinceLastUser);

    // 日付を YYYY/MM/DD HH:MM 形式に正規化
    var fullDate = normalizeDateStr_(msg.date);
    var timeShort = msg.time && msg.time.length >= 5 ? msg.time.substring(0, 5) : (msg.time || '');
    var logTime = fullDate + ' ' + timeShort;
    if (fullDate) lastContactDate = fullDate;

    if (type === '行動') {
      var actionName = msgText.replace(/^【|】$/g, '');
      if (actionCounts[actionName]) {
        actionCounts[actionName].count++;
      } else {
        actionCounts[actionName] = { count: 1, date: fullDate };
      }
      continue;
    }

    // 完全に同一内容の連続メッセージをスキップ
    if (msgText === prevContent) continue;

    if (msgText.length > 500) {
      msgText = msgText.substring(0, 500) + '…';
    }

    var flatMsg = msgText.replace(/\n/g, ' ');

    if (type === 'お客様') {
      convLines.push('[' + logTime + '] 客: ' + flatMsg);
      msgCount++;
    } else if (type === 'サポート') {
      convLines.push('[' + logTime + '] SP: ' + flatMsg);
    } else if (type === '配信') {
      convLines.push('[' + logTime + '] 配信: ' + flatMsg);
    } else if (type === 'システム') {
      convLines.push('[' + logTime + '] ' + flatMsg);
    }

    prevContent = msg.content;
  }

  if (convLines.length === 0 && Object.keys(actionCounts).length === 0) {
    Logger.log('スキップ [' + file.getName() + ']: 会話ログも行動ログも0件です（' + lineDisplayName + '）');
    return 'skipped';
  }

  // 行動ログを整形: "行動名(MM/DD)" or "行動名x3"
  var actionParts = [];
  var actionKeys = Object.keys(actionCounts);
  for (var a = 0; a < actionKeys.length; a++) {
    var act = actionCounts[actionKeys[a]];
    if (act.count > 1) {
      actionParts.push(actionKeys[a] + 'x' + act.count);
    } else {
      actionParts.push(actionKeys[a] + '(' + act.date + ')');
    }
  }
  var actionLog = actionParts.join(', ');

  // 会話ログをトリム
  var convLog = trimConvLog_(convLines.join('\n'), CONV_LOG_MAX_LINES);

  // バッチキャッシュ経由でメモリ内に蓄積（書込みはflushHistoryBatchCache_で一括実行）
  if (!historyBatchCache_ || !historyBatchCache_[planName]) {
    collectDiagnostic_('error', file.getName(), 'プラン「' + planName + '」の履歴シートなし', planName);
    Logger.log('スキップ [' + file.getName() + ']: プラン「' + planName + '」の履歴シートが見つかりません');
    return 'skipped';
  }
  updateBatchCache_(planName, customerName, userId, convLog, actionLog, msgCount, lastContactDate);
  return 'written';
}

// ===================================================================
// CSVパース（複数行フィールド対応）
// ===================================================================

/**
 * CSVテキスト全体を論理行に分割する
 * ダブルクォート内の改行を正しく結合し、1レコード=1要素の配列を返す
 * エスケープクォート("") にも対応
 * @param {string} csvText - CSV全文
 * @returns {Array<string>} 論理行の配列
 */
function splitCsvIntoRecords_(csvText) {
  var records = [];
  var current = '';
  var inQuote = false;
  var lines = csvText.split('\n');

  for (var i = 0; i < lines.length; i++) {
    if (!inQuote) {
      current = lines[i];
    } else {
      current += '\n' + lines[i];
    }

    var line = lines[i];
    for (var c = 0; c < line.length; c++) {
      if (line.charAt(c) === '"') {
        if (c + 1 < line.length && line.charAt(c + 1) === '"') {
          c++;
        } else {
          inQuote = !inQuote;
        }
      }
    }

    if (!inQuote) {
      records.push(current);
      current = '';
    }
  }
  if (current) records.push(current);
  return records;
}

/**
 * CSV論理行を1レコードのフィールド配列にパースする
 * ダブルクォート内のカンマ・改行・エスケープに対応
 * @param {string} record - CSV論理行
 * @returns {Array<string>} フィールド配列
 */
function parseCsvRecord_(record) {
  var result = [];
  var current = '';
  var inQuote = false;

  for (var i = 0; i < record.length; i++) {
    var ch = record.charAt(i);

    if (inQuote) {
      if (ch === '"') {
        if (i + 1 < record.length && record.charAt(i + 1) === '"') {
          current += '"';
          i++;
        } else {
          inQuote = false;
        }
      } else {
        current += ch;
      }
    } else {
      if (ch === '"') {
        inQuote = true;
      } else if (ch === ',') {
        result.push(current);
        current = '';
      } else if (ch === '\r') {
        // skip
      } else {
        current += ch;
      }
    }
  }
  result.push(current);
  return result;
}

// ===================================================================
// 会話履歴SSクリア（再インポート用）
// ===================================================================

/**
 * 会話履歴SSの全シートをクリアする（ヘッダーは残す）
 * 再インポート前に既存データを一括削除するために使用
 */
function clearHistorySheets() {
  var ui = SpreadsheetApp.getUi();
  var result = ui.alert(
    '会話履歴SSクリア',
    '会話履歴データベースの全シート（SPS/STD/ELT/PRM）のデータを削除します。\n'
    + 'ヘッダー行は残ります。\n\n'
    + '※ この操作は取り消せません。よろしいですか？',
    ui.ButtonSet.YES_NO
  );
  if (result !== ui.Button.YES) return;

  var plans = ['SPS', 'STD', 'ELT', 'PRM'];
  var cleared = 0;
  for (var i = 0; i < plans.length; i++) {
    var sheet = getHistorySheet_(plans[i]);
    if (!sheet) continue;
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) continue;
    sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
    if (lastRow > 2) {
      sheet.deleteRows(3, lastRow - 2);
    }
    cleared++;
  }

  ui.alert('クリア完了: ' + cleared + ' シートのデータを削除しました。');
}

// ===================================================================
// インポート停止・進捗確認
// ===================================================================

/**
 * インポートを途中で停止する（メニューから）
 */
function stopLineImport() {
  cleanupImportTriggers_();
  var props = PropertiesService.getScriptProperties();
  var processed = props.getProperty('LINE_IMPORT_PROCESSED') || '0';
  var matched = props.getProperty('LINE_IMPORT_MATCHED') || '0';
  var created = props.getProperty('LINE_IMPORT_CREATED') || '0';

  resetImportProgress_();

  SpreadsheetApp.getUi().alert(
    'インポートを停止しました。\n\n'
    + '処理済み: ' + processed + '\n'
    + 'マッチ: ' + matched + '\n'
    + '新規作成: ' + created
  );
}

/**
 * インポート進捗を確認する（メニューから）
 */
function checkLineImportProgress() {
  var props = PropertiesService.getScriptProperties();
  var offset = props.getProperty('LINE_IMPORT_OFFSET') || '未開始';
  var processed = props.getProperty('LINE_IMPORT_PROCESSED') || '0';
  var matched = props.getProperty('LINE_IMPORT_MATCHED') || '0';
  var created = props.getProperty('LINE_IMPORT_CREATED') || '0';
  var skipped = props.getProperty('LINE_IMPORT_SKIPPED') || '0';
  var errors = props.getProperty('LINE_IMPORT_ERRORS') || '0';

  SpreadsheetApp.getUi().alert(
    'LINE履歴インポート進捗\n\n'
    + '現在位置: ' + offset + '\n'
    + '処理済み: ' + processed + '\n'
    + '既存顧客マッチ: ' + matched + '\n'
    + '新規作成: ' + created + '\n'
    + 'スキップ: ' + skipped + '\n'
    + 'エラー: ' + errors
  );
}

// ===================================================================
// 診断ログ（インポート結果サマリー）
// ===================================================================

var importDiagnostics_ = [];

/**
 * 診断エントリを収集する（メモリ内に蓄積）
 * @param {string} type - 'unmatched'|'fuzzy'|'skipped'|'error'
 * @param {string} fileName - CSVファイル名
 * @param {string} detail - 詳細情報
 * @param {string} plan - プラン名
 */
function collectDiagnostic_(type, fileName, detail, plan) {
  importDiagnostics_.push({
    type: type,
    fileName: fileName,
    detail: detail,
    plan: plan
  });
}

/**
 * 診断ログをスプレッドシートの「インポートログ」シートに書き出す
 * インポート完了時に呼び出される
 */
function flushDiagnostics_() {
  if (importDiagnostics_.length === 0) return;

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var logSheet = ss.getSheetByName('インポートログ');
    if (!logSheet) {
      logSheet = ss.insertSheet('インポートログ');
      logSheet.getRange(1, 1, 1, 5).setValues([['日時', '種別', 'ファイル名', '詳細', 'プラン']]);
      logSheet.getRange(1, 1, 1, 5).setFontWeight('bold');
      logSheet.setFrozenRows(1);
      logSheet.setTabColor('#ff9800');
    }

    var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
    var typeLabels = {
      'unmatched': '未マッチ',
      'fuzzy': 'ファジーマッチ',
      'skipped': 'スキップ',
      'error': 'エラー'
    };

    var rows = importDiagnostics_.map(function(d) {
      return [now, typeLabels[d.type] || d.type, d.fileName, d.detail, d.plan];
    });

    logSheet.getRange(logSheet.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
    Logger.log('診断ログ出力: ' + rows.length + '件（未マッチ: '
      + importDiagnostics_.filter(function(d) { return d.type === 'unmatched'; }).length + '件）');
  } catch (e) {
    Logger.log('診断ログ出力エラー: ' + e.message);
  }

  importDiagnostics_ = [];
}
