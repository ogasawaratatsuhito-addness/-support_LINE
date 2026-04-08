/**
 * archiver.gs
 * 返信済みメッセージを月別アーカイブシートに自動移動する
 */

/**
 * 返信済みメッセージをアーカイブする（メニューから手動実行 or 自動トリガー）
 */
function archiveRepliedMessages() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var supportSheet = ss.getSheetByName(SHEET_NAMES.SUPPORT);
  if (!supportSheet) {
    Logger.log('サポート対応シートが見つかりません。');
    return;
  }

  var lastRow = supportSheet.getLastRow();
  if (lastRow < 2) {
    showAlert('アーカイブ対象のメッセージはありません。');
    return;
  }

  var data = supportSheet.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues();
  var rowsToArchive = [];
  var rowIndicesToDelete = []; // 削除する行番号（下から削除するため逆順にする）

  for (var i = 0; i < data.length; i++) {
    var status = data[i][COL.STATUS - 1];
    if (status === true) {
      rowsToArchive.push(data[i]);
      rowIndicesToDelete.push(i + 2); // 実際の行番号（ヘッダー分+1）
    }
  }

  if (rowsToArchive.length === 0) {
    showAlert('返信済みのメッセージはありません。');
    return;
  }

  // 月別にグルーピング
  var monthGroups = groupByMonth(rowsToArchive);

  // 各月のアーカイブシートにデータを追加
  var totalArchived = 0;
  var months = Object.keys(monthGroups);
  for (var m = 0; m < months.length; m++) {
    var monthKey = months[m];
    var rows = monthGroups[monthKey];
    var archiveSheetName = 'アーカイブ_' + monthKey;

    var archiveSheet = getOrCreateArchiveSheet(ss, archiveSheetName);
    var lastArchiveRow = archiveSheet.getLastRow();

    // データを一括追加
    archiveSheet.getRange(lastArchiveRow + 1, 1, rows.length, TOTAL_COLS).setValues(rows);
    totalArchived += rows.length;

    Logger.log(archiveSheetName + ' に ' + rows.length + '件をアーカイブ');
  }

  // サポート対応シートから返信済みの行を削除（下の行から削除して行番号がずれないようにする）
  rowIndicesToDelete.sort(function(a, b) { return b - a; }); // 降順ソート
  for (var d = 0; d < rowIndicesToDelete.length; d++) {
    supportSheet.deleteRow(rowIndicesToDelete[d]);
  }

  showAlert(totalArchived + '件の返信済みメッセージをアーカイブしました。');
  Logger.log('アーカイブ完了: ' + totalArchived + '件');
}

/**
 * アーカイブデータを月別にグルーピングする
 * @param {Array[]} rows - アーカイブ対象の行データ
 * @returns {Object} { '2026-02': [[row1], [row2]], '2026-03': [[row3]] }
 */
function groupByMonth(rows) {
  var groups = {};

  for (var i = 0; i < rows.length; i++) {
    var timestamp = rows[i][COL.TIMESTAMP - 1];
    var monthKey;

    if (timestamp instanceof Date) {
      monthKey = Utilities.formatDate(timestamp, 'Asia/Tokyo', 'yyyy-MM');
    } else if (timestamp && timestamp.toString().trim() !== '') {
      // 文字列からyyyy-MMを抽出
      var dateStr = timestamp.toString();
      var match = dateStr.match(/(\d{4})[\/\-](\d{1,2})/);
      if (match) {
        monthKey = match[1] + '-' + ('0' + match[2]).slice(-2);
      } else {
        monthKey = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM');
      }
    } else {
      // タイムスタンプがない場合は今月
      monthKey = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM');
    }

    if (!groups[monthKey]) {
      groups[monthKey] = [];
    }
    groups[monthKey].push(rows[i]);
  }

  return groups;
}

/**
 * アーカイブシートを取得または作成する
 * @param {Spreadsheet} ss - スプレッドシート
 * @param {string} sheetName - シート名
 * @returns {Sheet} アーカイブシート
 */
function getOrCreateArchiveSheet(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    // サポート対応シートと同じヘッダーを設定
    var header = ['プラン名', '受信日時', '顧客名', 'LINE表示名', '受信メッセージ',
      '顧客の意図要約', 'AI生成回答案', '緊急度', '推奨アクション',
      'ステータス', '対応担当者', '対応メモ'];
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, header.length).setBackground('#9e9e9e');
    sheet.getRange(1, 1, 1, header.length).setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.setTabColor('#9e9e9e'); // グレーのタブ色
    Logger.log('アーカイブシート「' + sheetName + '」を作成しました。');
  }
  return sheet;
}

/**
 * UIアラートを表示する（トリガー実行時はスキップ）
 * @param {string} message - メッセージ
 */
function showAlert(message) {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    // トリガーからの実行時はUI操作できないのでログのみ
    Logger.log(message);
  }
}

// ===================================================================
// 自動アーカイブトリガー
// ===================================================================

/**
 * 毎日深夜に自動アーカイブするトリガーを設定する
 */
function setupDailyArchiveTrigger() {
  // 既存のアーカイブトリガーを削除（重複防止）
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'archiveRepliedMessages') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // 毎日午前1時に実行するトリガーを作成
  ScriptApp.newTrigger('archiveRepliedMessages')
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();

  SpreadsheetApp.getUi().alert(
    '自動アーカイブを設定しました。\n\n'
    + '毎日午前1時に「返信済み」のメッセージが\n'
    + '月別アーカイブシートに自動移動されます。'
  );
}
