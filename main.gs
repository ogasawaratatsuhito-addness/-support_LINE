/**
 * main.gs
 * カスタムメニュー追加、onEditトリガー、Webhook受信（doPost）
 */

/**
 * スプレッドシートを開いた時にカスタムメニューを追加する
 * 日常運用と管理操作を分離して視認性を向上
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();

  // ===== メイン: 毎日使うもの =====
  ui.createMenu('⚡ サポート')
    .addItem('☀️ 朝の準備（シート作成+AI生成）', 'morningSetup')
    .addItem('🔄 シートをリフレッシュ', 'refreshDailySheet')
    .addItem('🚀 AI案をそのまま送信（選択行）', 'sendAIReplyAsIs')
    .addItem('📊 未返信サマリー', 'showCurrentSheetSummary')
    .addToUi();

  // ===== サブ: 日中に使うもの =====
  ui.createMenu('サポート対応')
    .addItem('📋 このシートのAI回答を一括生成', 'processDailySheetMessages')
    .addItem('🔄 未返信のAI回答を再生成', 'regenerateUnrepliedAI')
    .addItem('選択行のAI回答を再生成', 'regenerateSelectedRowAI')
    .addItem('🎨 複数メッセージのハイライト更新', 'refreshMultiMessageHighlights')
    .addSeparator()
    .addItem('選択行のみ処理', 'processSelectedRow')
    .addItem('選択行をLINEで返信', 'sendLineReply')
    .addSeparator()
    .addItem('本日の返信シートを作成', 'createDailySheet')
    .addItem('📅 明日の返信シートを作成', 'createTomorrowDailySheet')
    .addItem('🔄 現在のシートを新レイアウトに変換', 'migrateDailySheetToNewLayout')
    .addItem('📊 ダッシュボード更新', 'updateDashboard')
    .addItem('📊 ダッシュボード自動更新を開始（5分毎）', 'startDashboardAutoRefresh')
    .addItem('📊 ダッシュボード自動更新を停止', 'stopDashboardAutoRefresh')
    .addItem('🔧 日別シートを修復', 'repairDailySheet')
    .addItem('返信済みをアーカイブ', 'archiveRepliedMessages')
    .addItem('ナレッジベースを再読み込み', 'reloadKnowledgeBase')
    .addSeparator()
    .addItem('🔄 顧客DB一括同期', 'syncAllCustomerDBs')
    .addItem('⏰ 毎朝自動同期を設定', 'setupDailySyncTrigger')
    .addSeparator()
    .addItem('サポート対応シート 一括処理（従来）', 'processAllMessages')
    .addItem('改善ログを確認', 'showImprovementSummary')
    .addToUi();

  // 管理・設定メニュー
  ui.createMenu('管理メニュー')
    .addItem('初期セットアップ', 'setupSpreadsheet')
    .addItem('シートフォーマット設定', 'formatSupportSheet')
    .addSeparator()
    .addItem('Lステップ CSVをインポート', 'importLstepCSV')
    .addItem('ナレッジデータを初期投入', 'populateKnowledgeData')
    .addItem('会話履歴を一括取り込み', 'backfillHistoryFromSupport')
    .addSeparator()
    .addItem('LINE履歴をインポート（Drive）', 'importLineHistory')
    .addItem('LINE履歴インポート進捗確認', 'checkLineImportProgress')
    .addItem('LINE履歴インポート停止', 'stopLineImport')
    .addItem('会話履歴SSをクリア（再インポート用）', 'clearHistorySheets')
    .addSeparator()
    .addItem('📥 LINE全フォロワーIDを取得', 'exportAllFollowerIds')
    .addItem('📥 LINE全フォロワーID+表示名を取得', 'exportAllFollowerIdsWithNames')
    .addItem('📥 顧客DBからUser IDを抽出', 'exportUserIdsFromDB')
    .addSeparator()
    .addItem('顧客DB 空行クリーンアップ', 'cleanupDbSheets')
    .addItem('自動アーカイブを設定', 'setupDailyArchiveTrigger')
    .addSeparator()
    .addItem('📖 使い方シートを作成', 'createHelpSheet')
    .addSeparator()
    .addItem('設定テスト（API接続確認）', 'testApiConnection')
    .addItem('Lステップ転送テスト', 'testLstepForwarding')
    .addItem('Webhook URL を表示', 'showWebhookUrl')
    .addSeparator()
    .addItem('🧪 分類テスト（プレフィルタのみ）', 'runClassificationTest')
    .addItem('🧪 分類テスト（AI分類付き）', 'runClassificationTestWithAI')
    .addToUi();

  // マスタ管理メニュー
  addMasterMenu_();

  // 面談記録メニュー
  ui.createMenu('面談記録')
    .addItem('Driveから面談を取り込み', 'scanInterviewsManual')
    .addItem('面談テキストを手動処理', 'showInterviewDialog')
    .addSeparator()
    .addItem('面談自動取り込みを開始（15分間隔）', 'setupInterviewAutoTrigger')
    .addItem('面談自動取り込みを停止', 'stopInterviewAutoTrigger')
    .addSeparator()
    .addItem('面談記録スプレッドシートを初期セットアップ', 'setupInterviewSpreadsheet')
    .addItem('会話履歴スプレッドシートを初期セットアップ', 'setupHistorySpreadsheet')
    .addToUi();

  // カレンダー予約メニュー
  ui.createMenu('カレンダー予約')
    .addItem('今すぐ予約データを取得', 'runCalendarPollingNow')
    .addItem('取得の診断を実行', 'runCalendarPollingDiagnostic')
    .addItem('自動取得を開始（15分間隔）', 'setupCalendarPollingTrigger')
    .addItem('自動取得を停止', 'stopCalendarPollingTrigger')
    .addSeparator()
    .addItem('予約CSVをインポート', 'importReservationCSV')
    .addSeparator()
    .addItem('カレンダー一覧を表示', 'listAccessibleCalendars')
    .addItem('カレンダーデータ調査', 'inspectCalendarEvents')
    .addItem('イベント説明欄の調査', 'inspectEventDescriptions')
    .addToUi();
}

/**
 * セル編集時のトリガー（簡易トリガー）
 * サポート対応シートのみ処理。日別シートは処理しない（権限不足のため）
 */
function onEdit(e) {
  try {
    var sheet = e.source.getActiveSheet();
    if (sheet.getName() === SHEET_NAMES.SUPPORT) {
      handleEdit(e);
    }
  } catch (err) {
    Logger.log('onEditエラー: ' + err.message);
  }
}

/**
 * インストール可能トリガー用のonEdit（UrlFetchApp権限あり）
 * 日別シートの自動送信を処理
 * setupEditTrigger() で1回だけセットアップすること
 */
function onEditInstallable(e) {
  try {
    if (!e || !e.range) return;
    var sheet = e.range.getSheet();
    var sheetName = sheet.getName();
    Logger.log('onEditInstallable: シート=' + sheetName + ', 行=' + e.range.getRow() + ', 列=' + e.range.getColumn());
    if (/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
      handleDailySheetEdit_(e, sheet);
    }
  } catch (err) {
    Logger.log('onEditInstallableエラー: ' + err.message);
  }
}

/**
 * インストール可能onEditトリガーをセットアップする（1回だけ実行）
 */
function setupEditTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'onEditInstallable') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('onEditInstallable')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
  SpreadsheetApp.getUi().alert('自動送信トリガーをセットアップしました。\n日別シートの返信ずみチェックで自動送信が有効になります。');
}

/**
 * 自動送信の手動テスト（デバッグ用）
 * 日別シートのアクティブ行でJ列の内容をそのまま送信する
 */
function testDailySend() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert('日別シート（YYYY/MM/DD形式）を開いてから実行してください。');
    return;
  }

  var row = sheet.getActiveRange().getRow();
  if (row < 2) {
    SpreadsheetApp.getUi().alert('データ行を選択してください。');
    return;
  }

  var userId = String(sheet.getRange(row, DAILY_COL.USER_ID).getValue()).trim();
  var plan = String(sheet.getRange(row, DAILY_COL.PLAN).getValue()).trim();
  var customer = String(sheet.getRange(row, DAILY_COL.NAME).getValue()).trim();
  var lineName = String(sheet.getRange(row, DAILY_COL.LINE_NAME).getValue()).trim();
  var humanReply = String(sheet.getRange(row, DAILY_COL.HUMAN_REPLY).getValue()).trim();
  var staffName = String(sheet.getRange(row, DAILY_COL.STAFF).getValue()).trim();

  SpreadsheetApp.getUi().alert(
    'デバッグ情報:\n'
    + '行: ' + row + '\n'
    + '顧客: ' + customer + '\n'
    + 'LINE名: ' + lineName + '\n'
    + 'プラン: ' + plan + '\n'
    + 'userId(B列): ' + (userId || '(空)') + '\n'
    + '担当者: ' + staffName + '\n'
    + '返信内容: ' + (humanReply ? humanReply.substring(0, 50) + '...' : '(空)') + '\n'
    + 'REPLIED列番号: ' + DAILY_COL.REPLIED
  );

  if (!humanReply) {
    SpreadsheetApp.getUi().alert('J列（返信内容）が空です。');
    return;
  }

  if (!userId) {
    userId = resolveUserId_(customer, lineName, plan);
    SpreadsheetApp.getUi().alert('resolveUserId_の結果: ' + (userId || '(解決できず)'));
  }

  if (!userId) {
    SpreadsheetApp.getUi().alert('userIdが見つかりません。送信を中止します。');
    return;
  }

  var confirm = SpreadsheetApp.getUi().alert(
    '送信確認',
    customer + 'さんに送信しますか？\n\nuserId: ' + userId + '\nvia: ' + plan,
    SpreadsheetApp.getUi().ButtonSet.YES_NO
  );
  if (confirm !== SpreadsheetApp.getUi().Button.YES) return;

  var result = sendMessageWithFallback_(userId, humanReply, plan, staffName);
  SpreadsheetApp.getUi().alert('送信結果:\n' + JSON.stringify(result));
}

/**
 * API接続テスト
 */
function testApiConnection() {
  try {
    var config = getConfig();

    var testResponse = callOpenAI(
      'テスト用です。「接続成功」とだけ返してください。',
      'テスト',
      {
        apiKey: config.apiKey,
        model: config.model,
        maxTokens: 50,
        temperature: 0
      }
    );

    SpreadsheetApp.getUi().alert(
      'API接続テスト成功\n\n'
      + 'モデル: ' + config.model + '\n'
      + 'レスポンス: ' + testResponse
    );
  } catch (e) {
    SpreadsheetApp.getUi().alert(
      'API接続テスト失敗\n\n'
      + 'エラー: ' + e.message + '\n\n'
      + '設定シートのOPENAI_API_KEYを確認してください。'
    );
  }
}

/**
 * Webhook URLを表示する
 */
function showWebhookUrl() {
  var scriptUrl = ScriptApp.getService().getUrl();
  if (!scriptUrl) {
    SpreadsheetApp.getUi().alert(
      'Webhook URLを取得できません。\n\n'
      + '先に「デプロイ → 新しいデプロイ → ウェブアプリ」で\n'
      + 'このスクリプトをデプロイしてください。'
    );
    return;
  }

  SpreadsheetApp.getUi().alert(
    'Webhook URL:\n\n' + scriptUrl + '\n\n'
    + 'このURLをLINE Developers コンソールの\n'
    + 'Webhook URLに設定してください。'
  );
}

// ===================================================================
// Webhook受信（LINE Messaging API連携）
// ===================================================================

// ===================================================================
// 日別返信シート生成
// ===================================================================

/**
 * 本日の返信シートを作成する
 * 前日20:00以降〜のメッセージを抽出して日別シートにコピー
 * シート名: yyyy/MM/dd 形式
 *
 * リアルタイム連携で既にシートが存在する場合:
 *  - 「同期」→ 既存の手動入力を保持しつつ、AI結果・不足行を追記
 *  - 「上書き」→ 従来通りシートを作り直す
 */
function createDailySheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var supportSheet = ss.getSheetByName(SHEET_NAMES.SUPPORT);
  if (!supportSheet) {
    try { SpreadsheetApp.getUi().alert('サポート対応シートが見つかりません。'); } catch (_) {}
    Logger.log('createDailySheet: サポート対応シートなし');
    return;
  }

  var now = new Date();
  var sheetName = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd');

  var existing = ss.getSheetByName(sheetName);
  if (existing) {
    try {
      var ui = SpreadsheetApp.getUi();
      var syncChoice = ui.alert(
        '確認',
        'シート「' + sheetName + '」は既に存在します。\n\n'
        + '「はい」→ 既存データを保持してAI結果・不足行を同期\n'
        + '「いいえ」→ シートを作り直す（旧シートはバックアップ保持）',
        ui.ButtonSet.YES_NO_CANCEL
      );
      if (syncChoice === ui.Button.CANCEL) return;

      if (syncChoice === ui.Button.YES) {
        syncDailySheetFromSupport_(ss, existing, supportSheet);
        return;
      }
    } catch (_) {
      // トリガー実行時はUIなし → 既存シートに同期
      syncDailySheetFromSupport_(ss, existing, supportSheet);
      return;
    }
    // 削除せずバックアップとしてリネーム（エラー時にデータを失わない）
    existing.setName(sheetName + '_bak');
    existing.setTabColor('#999999');
  }

  // 前日の日別シートから未返信分を引き継ぎ
  var unrepliedCarryRows = [];
  try {
    var yesterday = new Date(now);
    yesterday.setDate(yesterday.getDate() - 1);
    var yesterdayName = Utilities.formatDate(yesterday, 'Asia/Tokyo', 'yyyy/MM/dd');
    var yesterdaySheet = ss.getSheetByName(yesterdayName);
    if (yesterdaySheet) {
      var yesterdayData = readDailySheetNormalized_(yesterdaySheet);
      for (var ur = 0; ur < yesterdayData.length; ur++) {
        var urReplied = yesterdayData[ur][DAILY_COL.REPLIED - 1];
        var urMsg = String(yesterdayData[ur][DAILY_COL.MESSAGE - 1] || '').trim();
        if (urReplied === true || !urMsg) continue;

        var urNotes = String(yesterdayData[ur][DAILY_COL.NOTES - 1] || '').trim();
        var carryNotes = urNotes ? '[引継] ' + urNotes : '[引継]';
        var carryRow = [];
        for (var uc = 0; uc < 11; uc++) carryRow.push(yesterdayData[ur][uc] || '');
        carryRow.push(false);
        carryRow.push(false);
        carryRow.push(carryNotes);
        while (carryRow.length < DAILY_TOTAL_COLS) carryRow.push('');
        unrepliedCarryRows.push(carryRow);
      }
    }
  } catch (e) {
    Logger.log('前日未返信取得エラー（無視可）: ' + e.message);
  }

  // カットオフ: 前日20時以降
  var cutoff = new Date(now);
  cutoff.setDate(cutoff.getDate() - 1);
  cutoff.setHours(20, 0, 0, 0);

  // 引き継ぎ済みメッセージのキーセット（重複防止用）
  var carryOverKeys = {};
  for (var ck = 0; ck < unrepliedCarryRows.length; ck++) {
    var ckName = String(unrepliedCarryRows[ck][DAILY_COL.NAME - 1] || '').trim();
    var ckMsg = String(unrepliedCarryRows[ck][DAILY_COL.MESSAGE - 1] || '').trim().substring(0, 50);
    var ckKey = ckName + '|' + ckMsg;
    carryOverKeys[ckKey] = true;
  }

  var lastRow = supportSheet.getLastRow();
  if (lastRow < 2 && unrepliedCarryRows.length === 0) {
    try { SpreadsheetApp.getUi().alert('サポート対応シートにデータがありません。'); } catch (_) {}
    Logger.log('createDailySheet: データなし');
    return;
  }

  var data = lastRow >= 2 ? supportSheet.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues() : [];
  var rows = [];
  var seenKeys = {};

  for (var i = 0; i < data.length; i++) {
    var timestamp = data[i][COL.TIMESTAMP - 1];
    if (!timestamp) continue;

    var msgDate;
    if (timestamp instanceof Date) {
      msgDate = timestamp;
    } else {
      msgDate = new Date(timestamp);
    }

    if (isNaN(msgDate.getTime())) continue;
    if (msgDate < cutoff) continue;

    var rowName = String(data[i][COL.NAME - 1] || '').trim();
    var rowMsg = String(data[i][COL.MESSAGE - 1] || '').trim().substring(0, 80);
    var rowUserId = String(data[i][COL.USER_ID - 1] || '').trim();

    // 日別シート引き継ぎ分と重複するメッセージはスキップ
    var carryKey = rowName + '|' + rowMsg.substring(0, 50);
    if (carryOverKeys[carryKey]) continue;

    // サポート対応シート内の同一メッセージ重複をスキップ
    var dedupKey = (rowUserId || rowName) + '|' + rowMsg;
    if (seenKeys[dedupKey]) {
      Logger.log('createDailySheet: 重複行スキップ: ' + dedupKey.substring(0, 60));
      continue;
    }
    seenKeys[dedupKey] = true;

    rows.push(data[i]);
  }

  if (rows.length === 0 && unrepliedCarryRows.length === 0) {
    try { SpreadsheetApp.getUi().alert('対象のメッセージがありません。'); } catch (_) {}
    Logger.log('createDailySheet: 対象メッセージなし');
    return;
  }

  var dailySheet = ss.insertSheet(sheetName);

  var DAILY_COLS = DAILY_HEADER.length;
  var headerWithElapsed = DAILY_HEADER.concat(['経過']);
  dailySheet.getRange(1, 1, 1, headerWithElapsed.length).setValues([headerWithElapsed]);
  dailySheet.getRange(1, 1, 1, headerWithElapsed.length)
    .setFontWeight('bold')
    .setBackground('#1a237e')
    .setFontColor('#ffffff');
  dailySheet.setFrozenRows(1);

  // マスタを1回で読み込み
  var masterMap = getMasterMapCached_();

  var dailyRows = [];
  var lstepLinks = [];
  for (var r = 0; r < rows.length; r++) {
    var plan = rows[r][COL.PLAN - 1] || '';
    var ts = rows[r][COL.TIMESTAMP - 1] || '';
    var customerName = rows[r][COL.NAME - 1] || '';
    var lineName = rows[r][COL.LINE_NAME - 1] || '';
    var message = rows[r][COL.MESSAGE - 1] || '';
    var intent = rows[r][COL.INTENT - 1] || '';
    var aiReply = rows[r][COL.DRAFT - 1] || '';
    var urgency = rows[r][COL.URGENCY - 1] || '';
    var action = rows[r][COL.ACTION - 1] || '';
    var staff = rows[r][COL.STAFF - 1] || '';
    var notes = rows[r][COL.NOTES - 1] || '';

    var intentDisplay = intent;
    if (urgency === '高') intentDisplay = '🔴 ' + intent;
    if (action) intentDisplay += '\n→ ' + action;

    // userId（サポート対応シートM列）
    var resolvedUserId = rows[r][COL.USER_ID - 1] || '';
    var lstepLink = '';

    // ① マスタ最優先で名前・Lステップ解決
    if (resolvedUserId) {
      var masterEntry = masterMap[resolvedUserId];
      if (masterEntry && masterEntry.name) {
        customerName = masterEntry.name;
        lineName = masterEntry.lineName || lineName;
        plan = masterEntry.plan || plan;
        lstepLink = masterEntry.regId
          ? buildLstepTalkUrl_(masterEntry.regId)
          : (masterEntry.lstep || '');
      }
    }

    // ② マスタになければ顧客DB検索（フォールバック）
    if (!lstepLink) {
      var lookupName = customerName || lineName;
      try {
        var custForLink = plan && PLAN_SHEET_MAP[plan]
          ? getCustomerData(lookupName, plan)
          : findCustomerByName(lookupName);
        if (custForLink && custForLink.found !== false) {
          if (custForLink.registerId) {
            lstepLink = buildLstepTalkUrl_(custForLink.registerId);
          }
          if (!resolvedUserId && custForLink.lstepId) {
            resolvedUserId = custForLink.lstepId;
          }
        }
      } catch (_) {}
    }

    dailyRows.push([
      staff, '', plan, resolvedUserId, ts, customerName, lineName,
      message, intentDisplay, aiReply, '', false, false, notes
    ]);
    lstepLinks.push(lstepLink);
  }


  // 過去の未返信分を先頭に挿入（共通関数で構築済み）
  if (unrepliedCarryRows.length > 0) {
    var carryLinks = [];
    for (var cl = 0; cl < unrepliedCarryRows.length; cl++) {
      while (unrepliedCarryRows[cl].length < DAILY_TOTAL_COLS) unrepliedCarryRows[cl].push('');
      if (unrepliedCarryRows[cl].length > DAILY_TOTAL_COLS) unrepliedCarryRows[cl] = unrepliedCarryRows[cl].slice(0, DAILY_TOTAL_COLS);
      carryLinks.push('');
    }
    lstepLinks = carryLinks.concat(lstepLinks);
    dailyRows = unrepliedCarryRows.concat(dailyRows);
  }

  if (dailyRows.length === 0) {
    SpreadsheetApp.getUi().alert('対象のメッセージがありません。');
    ss.deleteSheet(dailySheet);
    return;
  }

  dailySheet.getRange(2, 1, dailyRows.length, DAILY_COLS).setValues(dailyRows);
  dailySheet.getRange(2, DAILY_COL.TIMESTAMP, dailyRows.length, 1).setNumberFormat('MM/dd HH:mm');
  dailySheet.getRange(2, DAILY_COL.TEMP_REPLY, dailyRows.length, 1).insertCheckboxes();
  dailySheet.getRange(2, DAILY_COL.REPLIED, dailyRows.length, 1).insertCheckboxes();

  // ---- O列: 経過時間の数式（リアルタイム自動更新） ----
  var elapsedFormulas = [];
  for (var ef = 0; ef < dailyRows.length; ef++) {
    var rowNum = ef + 2;
    elapsedFormulas.push(['=IF(M' + rowNum + '=TRUE,"済",IF(E' + rowNum + '="","",IF(INT((NOW()-E' + rowNum + ')*24)>0,INT((NOW()-E' + rowNum + ')*24)&"h",INT((NOW()-E' + rowNum + ')*24*60)&"m")))']);
  }
  dailySheet.getRange(2, 15, dailyRows.length, 1).setValues(elapsedFormulas);

  // ---- 列幅一括設定（A担当者 B引継 Cプラン DuserId E時間 F本名 GLINE名 H問合せ I意図 JAI案 K返信 L一時返信 M済み Nメモ O経過） ----
  var colWidths = [70, 70, 35, 10, 85, 85, 85, 250, 110, 250, 250, 45, 45, 100, 45];
  for (var cw = 0; cw < colWidths.length; cw++) {
    dailySheet.setColumnWidth(cw + 1, colWidths[cw]);
  }
  dailySheet.hideColumns(DAILY_COL.USER_ID);
  dailySheet.setTabColor('#4285f4');

  // ---- 行高さ一括設定（setRowHeightsForced で高速化） ----
  try {
    dailySheet.setRowHeightsForced(2, dailyRows.length, DAILY_ROW_HEIGHT);
  } catch (_) {
    for (var rh = 0; rh < dailyRows.length; rh++) {
      dailySheet.setRowHeight(rh + 2, DAILY_ROW_HEIGHT);
    }
  }

  // ---- テキスト折返し一括設定 ----
  dailySheet.getRange(2, 1, dailyRows.length, DAILY_COLS).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

  // ---- LINE名にLステップリンクをハイパーリンク埋込 ----
  for (var lk = 0; lk < dailyRows.length; lk++) {
    var lkUrl = lstepLinks[lk];
    var lineName = String(dailyRows[lk][DAILY_COL.LINE_NAME - 1]).trim();
    if (lkUrl && lineName) {
      try {
        var linkCell = dailySheet.getRange(lk + 2, DAILY_COL.LINE_NAME);
        var richText = SpreadsheetApp.newRichTextValue()
          .setText(lineName)
          .setLinkUrl(lkUrl)
          .build();
        linkCell.setRichTextValue(richText);
        linkCell.setFontColor('#1155cc');
      } catch (_) {}
    }
  }

  // ---- M列（返信ずみ）チェック時のグレーアウト（条件付き書式） ----
  try {
    applyDailySheetGrayOutRule_(dailySheet);
  } catch (_) {}

  // ---- 色付け（分類色 → プラン色の順で、プラン色がC列のみ上書き） ----
  for (var h = 0; h < dailyRows.length; h++) {
    var rowPlan = String(dailyRows[h][DAILY_COL.PLAN - 1]).trim();
    var rowIntent = String(dailyRows[h][DAILY_COL.INTENT - 1]).trim();
    var isUrgent = rowIntent.indexOf('🔴') === 0;

    // ① 緊急度「高」→ 行全体を赤
    if (isUrgent) {
      dailySheet.getRange(h + 2, 1, 1, DAILY_COLS)
        .setBackground('#cc0000')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      continue;
    }

    // ② 分類色（行全体を塗る: CANCEL=赤, PAYMENT=オレンジ 等）
    try {
      var rowMsg = String(dailyRows[h][DAILY_COL.MESSAGE - 1]).trim();
      if (rowMsg) {
        var quickCls = preFilterTemplate(rowMsg);
        if (quickCls && quickCls !== 'NONE' && quickCls !== 'E1') {
          applyClassificationColor_(dailySheet, h + 2, quickCls);
        }
      }
    } catch (_) {}

    // ③ プラン色（C列のみ。分類色で行全体が塗られた後でもC列だけ上書き）
    var planCell = dailySheet.getRange(h + 2, DAILY_COL.PLAN);
    if (rowPlan === 'PRM') {
      planCell.setBackground('#ffe0b2').setFontWeight('bold');
    } else if (rowPlan === 'STD') {
      planCell.setBackground('#bbdefb').setFontWeight('bold');
    } else if (rowPlan === 'ELT') {
      planCell.setBackground('#c8e6c9').setFontWeight('bold');
    } else if (rowPlan === 'SPS') {
      planCell.setBackground('#ffcdd2').setFontWeight('bold');
    }
  }

  // ---- 担当者プルダウン設定（共通関数を使用） ----
  var staffRule = buildStaffValidationRule_();
  dailySheet.getRange(2, DAILY_COL.STAFF, dailyRows.length, 1).setDataValidation(staffRule);
  dailySheet.getRange(2, DAILY_COL.HANDOFF, dailyRows.length, 1).setDataValidation(staffRule);

  // 新シートが正常に完成したらバックアップを削除
  try {
    var bakSheet = ss.getSheetByName(sheetName + '_bak');
    if (bakSheet) ss.deleteSheet(bakSheet);
  } catch (_) {}

  var totalCount = dailyRows.length;
  var carryCount = unrepliedCarryRows.length;
  var todayCount = totalCount - carryCount;

  try {
    SpreadsheetApp.getUi().alert(
      '「' + sheetName + '」シートを作成しました。\n\n'
      + '合計: ' + totalCount + '件\n'
      + '  当日分: ' + todayCount + '件\n'
      + '  未返信引き継ぎ: ' + carryCount + '件'
    );
  } catch (_) {
    Logger.log('createDailySheet完了: ' + sheetName + ' (合計' + totalCount + '件, 引継' + carryCount + '件)');
  }
}


/**
 * 明日の返信シートを前もって作成する
 * 今日の未返信分を引き継いだ状態で明日のシートを準備できる
 */
function createTomorrowDailySheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  var tomorrowName = Utilities.formatDate(tomorrow, 'Asia/Tokyo', 'yyyy/MM/dd');

  var existing = ss.getSheetByName(tomorrowName);
  if (existing) {
    SpreadsheetApp.getUi().alert('シート「' + tomorrowName + '」は既に存在します。');
    return;
  }

  var dailySheet;
  try {
    dailySheet = ss.insertSheet(tomorrowName);
  } catch (e) {
    SpreadsheetApp.getUi().alert('シート作成エラー: ' + e.message);
    return;
  }

  try {
    var headerWithElapsed = DAILY_HEADER.concat(['経過']);
    dailySheet.getRange(1, 1, 1, headerWithElapsed.length).setValues([headerWithElapsed]);
    dailySheet.getRange(1, 1, 1, headerWithElapsed.length)
      .setFontWeight('bold')
      .setBackground('#1a237e')
      .setFontColor('#ffffff');
    dailySheet.setFrozenRows(1);

    // 列幅一括設定
    var colWidths = [70, 70, 35, 10, 85, 85, 85, 250, 110, 250, 250, 45, 45, 100, 45];
    for (var cw = 0; cw < colWidths.length; cw++) {
      dailySheet.setColumnWidth(cw + 1, colWidths[cw]);
    }
    dailySheet.hideColumns(DAILY_COL.USER_ID);

    // 過去の未返信を引き継ぎ
    var unrepliedRows = [];
    try {
      unrepliedRows = collectUnrepliedFromPast_(ss, tomorrowName);
    } catch (e) {
      Logger.log('明日シート: 未返信取得エラー（無視可）: ' + e.message);
    }

    if (unrepliedRows.length > 0) {
      // 各行が14列であることを保証
      for (var fix = 0; fix < unrepliedRows.length; fix++) {
        while (unrepliedRows[fix].length < DAILY_TOTAL_COLS) unrepliedRows[fix].push('');
        if (unrepliedRows[fix].length > DAILY_TOTAL_COLS) unrepliedRows[fix] = unrepliedRows[fix].slice(0, DAILY_TOTAL_COLS);
      }

      dailySheet.getRange(2, 1, unrepliedRows.length, DAILY_TOTAL_COLS).setValues(unrepliedRows);
      dailySheet.getRange(2, DAILY_COL.TEMP_REPLY, unrepliedRows.length, 1).insertCheckboxes();
      dailySheet.getRange(2, DAILY_COL.REPLIED, unrepliedRows.length, 1).insertCheckboxes();
      dailySheet.getRange(2, DAILY_COL.TIMESTAMP, unrepliedRows.length, 1).setNumberFormat('MM/dd HH:mm');

      // 経過時間数式
      var elapsedFormulas = [];
      for (var ef = 0; ef < unrepliedRows.length; ef++) {
        var r = ef + 2;
        elapsedFormulas.push([
          '=IF(M' + r + '=TRUE,"済",IF(E' + r + '="","",IF(INT((NOW()-E' + r + ')*24)>=1,INT((NOW()-E' + r + ')*24)&"h"&TEXT(MOD(INT((NOW()-E' + r + ')*1440),60),"00")&"m",INT((NOW()-E' + r + ')*1440)&"m")))'
        ]);
      }
      dailySheet.getRange(2, 15, unrepliedRows.length, 1).setValues(elapsedFormulas);

      try { dailySheet.setRowHeightsForced(2, unrepliedRows.length, DAILY_ROW_HEIGHT); } catch (_) {}
      dailySheet.getRange(2, 1, unrepliedRows.length, DAILY_TOTAL_COLS).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

      // LINE名にLステップリンクをハイパーリンク埋込
      try {
        var masterMap = getMasterMapCached_();
        for (var lk = 0; lk < unrepliedRows.length; lk++) {
          var lkUserId = String(unrepliedRows[lk][DAILY_COL.USER_ID - 1] || '').trim();
          var lkCustName = String(unrepliedRows[lk][DAILY_COL.NAME - 1] || '').trim();
          var lkLineName = String(unrepliedRows[lk][DAILY_COL.LINE_NAME - 1] || '').trim();
          var lkPlan = String(unrepliedRows[lk][DAILY_COL.PLAN - 1] || '').trim();
          var lkUrl = '';

          if (lkUserId && masterMap[lkUserId]) {
            var me = masterMap[lkUserId];
            lkUrl = me.regId ? buildLstepTalkUrl_(me.regId) : (me.lstep || '');
          }
          if (!lkUrl) {
            try {
              var cfl = lkPlan && PLAN_SHEET_MAP[lkPlan]
                ? getCustomerData(lkCustName || lkLineName, lkPlan)
                : findCustomerByName(lkCustName || lkLineName);
              if (cfl && cfl.found !== false && cfl.registerId) {
                lkUrl = buildLstepTalkUrl_(cfl.registerId);
              }
            } catch (_) {}
          }

          if (lkUrl && lkLineName) {
            try {
              var richText = SpreadsheetApp.newRichTextValue()
                .setText(lkLineName).setLinkUrl(lkUrl).build();
              dailySheet.getRange(lk + 2, DAILY_COL.LINE_NAME).setRichTextValue(richText).setFontColor('#1155cc');
            } catch (_) {}
          }
        }
      } catch (_) {}

      // 分類色 + プラン色
      for (var h = 0; h < unrepliedRows.length; h++) {
        var rowPlan = String(unrepliedRows[h][DAILY_COL.PLAN - 1]).trim();
        var rowIntent = String(unrepliedRows[h][DAILY_COL.INTENT - 1]).trim();

        if (rowIntent.indexOf('🔴') === 0) {
          dailySheet.getRange(h + 2, 1, 1, DAILY_TOTAL_COLS)
            .setBackground('#cc0000').setFontColor('#ffffff').setFontWeight('bold');
          continue;
        }

        try {
          var rowMsg = String(unrepliedRows[h][DAILY_COL.MESSAGE - 1]).trim();
          if (rowMsg) {
            var quickCls = preFilterTemplate(rowMsg);
            if (quickCls && quickCls !== 'NONE' && quickCls !== 'E1') {
              applyClassificationColor_(dailySheet, h + 2, quickCls);
            }
          }
        } catch (_) {}

        var planCell = dailySheet.getRange(h + 2, DAILY_COL.PLAN);
        if (rowPlan === 'PRM') planCell.setBackground('#ffe0b2').setFontWeight('bold');
        else if (rowPlan === 'STD') planCell.setBackground('#bbdefb').setFontWeight('bold');
        else if (rowPlan === 'ELT') planCell.setBackground('#c8e6c9').setFontWeight('bold');
        else if (rowPlan === 'SPS') planCell.setBackground('#ffcdd2').setFontWeight('bold');
      }

      // 担当者プルダウン
      try {
        var staffRule = buildStaffValidationRule_();
        if (staffRule) {
          dailySheet.getRange(2, DAILY_COL.STAFF, unrepliedRows.length, 1).setDataValidation(staffRule);
          dailySheet.getRange(2, DAILY_COL.HANDOFF, unrepliedRows.length, 1).setDataValidation(staffRule);
        }
      } catch (_) {}
    }

    // グレーアウトルール + タブ色
    try { applyDailySheetGrayOutRule_(dailySheet); } catch (_) {}
    dailySheet.setTabColor('#4285f4');

    SpreadsheetApp.getUi().alert(
      '「' + tomorrowName + '」シートを作成しました。\n\n'
      + '未返信引き継ぎ: ' + unrepliedRows.length + '件\n\n'
      + '※ 明日の朝、「朝の準備」を実行すると\n  新着メッセージの同期＋AI生成が行われます。'
    );
  } catch (e) {
    Logger.log('createTomorrowDailySheet エラー: ' + e.message + '\n' + (e.stack || ''));
    SpreadsheetApp.getUi().alert(
      'シート「' + tomorrowName + '」は作成されましたが、エラーが発生しました。\n\n'
      + 'エラー: ' + e.message + '\n\n'
      + '「🔄 シートをリフレッシュ」で修復できる場合があります。'
    );
  }
}

/**
 * 現在アクティブな日別シートを新レイアウト（14列: L=一時返信）に変換する
 * 旧レイアウト（13列: L=済み）のシートにL列を挿入し、既存データを維持する
 */
function migrateDailySheetToNewLayout() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert('日別シート（YYYY/MM/DD形式）を開いてから実行してください。');
    return;
  }

  if (isDailySheetNewLayout_(sheet)) {
    SpreadsheetApp.getUi().alert('このシートは既に新レイアウト（L=一時返信）です。変換不要です。');
    return;
  }

  var lastRow = sheet.getLastRow();

  // L列（旧:済み）の前に列を挿入 → 旧L列以降が右にずれる
  sheet.insertColumnAfter(11);

  // 新L列（一時返信）のヘッダーを設定
  sheet.getRange(1, 12).setValue('一時返信')
    .setFontWeight('bold')
    .setBackground('#1a237e')
    .setFontColor('#ffffff');

  // 新L列にチェックボックスを挿入
  if (lastRow >= 2) {
    sheet.getRange(2, 12, lastRow - 1, 1).insertCheckboxes();
  }

  // 列幅設定（新L列=一時返信: 45px）
  sheet.setColumnWidth(12, 45);

  // グレーアウトルールを更新（旧$L2 → 新$M2）
  applyDailySheetGrayOutRule_(sheet);

  // 経過時間数式を更新（旧L参照 → 新M参照、旧N列(14) → 新O列(15)）
  if (lastRow >= 2) {
    var dataRows = lastRow - 1;
    // 経過列が旧14列目→新15列目に移動済み（insertColumnAfterで自動シフト）
    // ただし数式内のL参照はMに更新が必要
    for (var r = 2; r <= lastRow; r++) {
      try {
        sheet.getRange(r, 15).setFormula(
          '=IF(M' + r + '=TRUE,"済",IF(E' + r + '="","",IF(INT((NOW()-E' + r + ')*24)>=1,INT((NOW()-E' + r + ')*24)&"h"&TEXT(MOD(INT((NOW()-E' + r + ')*1440),60),"00")&"m",INT((NOW()-E' + r + ')*1440)&"m")))'
        );
      } catch (_) {}
    }
  }

  SpreadsheetApp.getUi().alert(
    '「' + sheetName + '」を新レイアウトに変換しました。\n\n'
    + '・L列: 一時返信（新規追加）\n'
    + '・M列: 済み（旧L列）\n'
    + '・N列: メモ（旧M列）\n'
    + '・O列: 経過（旧N列）\n\n'
    + 'チェックボックス・書式・リンクは維持されています。'
  );
}

// ===================================================================
// ワンクリック操作（日常業務の効率化）
// ===================================================================

/**
 * 朝の準備（ワンクリック）
 * ① 当日シートを作成 or 同期
 * ② マスタを反映
 * ③ 未処理メッセージのAI回答を一括生成
 * ④ 未返信件数のサマリーを表示
 */
function morningSetup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');

  try {
    ss.toast('朝の準備を開始します...', '☀️', 30);
  } catch (_) {}

  // ① シート作成 or 同期
  var sheet = ss.getSheetByName(today);
  if (sheet) {
    // 旧レイアウトなら先に変換
    try {
      if (!isDailySheetNewLayout_(sheet)) {
        ss.setActiveSheet(sheet);
        migrateDailySheetToNewLayout();
        sheet = ss.getSheetByName(today);
      }
    } catch (e) {
      Logger.log('朝の準備: レイアウト変換エラー（無視可）: ' + e.message);
    }

    try {
      var supportSheet = ss.getSheetByName(SHEET_NAMES.SUPPORT);
      if (supportSheet) {
        syncDailySheetFromSupport_(ss, sheet, supportSheet);
      }
    } catch (e) {
      Logger.log('朝の準備: 同期エラー（無視可）: ' + e.message);
    }
  } else {
    try {
      createDailySheet();
    } catch (e) {
      Logger.log('朝の準備: シート作成エラー: ' + e.message);
      try { ss.toast('シート作成エラー: ' + e.message, 'エラー', 5); } catch (_) {}
    }
  }

  // 同期/作成後にシートを再取得
  sheet = ss.getSheetByName(today);
  if (!sheet) {
    Logger.log('朝の準備: 日別シートが見つかりません');
    return;
  }

  // ② マスタ反映
  try {
    var master = loadMasterMap_(ss);
    if (master.size > 0) {
      var lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        var data = sheet.getRange(2, 1, lastRow - 1, DAILY_COL.LINE_NAME).getValues();
        var updated = 0;
        for (var i = 0; i < data.length; i++) {
          var uid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
          if (!uid) continue;
          var m = master.data[uid];
          if (m && m.name && m.status.indexOf('未解決') < 0) {
            var curName = String(data[i][DAILY_COL.NAME - 1]).trim();
            if (curName !== m.name) {
              sheet.getRange(i + 2, DAILY_COL.NAME).setValue(m.name);
              updated++;
            }
          }
        }
        if (updated > 0) Logger.log('朝の準備: マスタから' + updated + '件の名前を更新');
      }
    }
  } catch (e) {
    Logger.log('朝の準備: マスタ反映エラー（無視可）: ' + e.message);
  }

  // ③ AI一括生成（未生成分のみ）
  ss.setActiveSheet(sheet);
  try {
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      showDailySummary_(sheet, today);
      return;
    }

    var data = sheet.getRange(2, 1, lastRow - 1, DAILY_TOTAL_COLS).getValues();
    var needsAI = 0;
    for (var j = 0; j < data.length; j++) {
      var msg = String(data[j][DAILY_COL.MESSAGE - 1] || '').trim();
      var aiReply = String(data[j][DAILY_COL.AI_REPLY - 1] || '').trim();
      var replied = data[j][DAILY_COL.REPLIED - 1];
      if (msg && !aiReply && replied !== true) needsAI++;
    }

    if (needsAI > 0) {
      ss.toast(needsAI + '件のAI回答を生成中...', '朝の準備', 30);
      processDailySheetMessages();
    }
  } catch (e) {
    Logger.log('朝の準備: AI生成エラー: ' + e.message);
  }

  // ④ サマリー表示
  showDailySummary_(sheet, today);

  // ⑤ ダッシュボード更新 + 自動更新トリガー確認
  try {
    updateDashboardForDates_(true);
    ensureDashboardAutoRefresh_();
  } catch (e) {
    Logger.log('朝の準備: ダッシュボード更新エラー（無視可）: ' + e.message);
  }
}

/**
 * AI案をそのまま送信（選択行）
 * K列（AI回答案）をL列（返信内容）にコピーし、N列（返信ずみ）にチェックを入れる
 * onEditInstallable トリガーによりLINE自動送信される
 */
/**
 * 日別シートをリフレッシュ（ワンクリックで全整備）
 * 経過時間の再計算、分類色の再適用、プラン色、ソート、行高さ固定、グレーアウトルールを一括実行
 */
function refreshDailySheet() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert('日別シート（YYYY/MM/DD形式）を開いてから実行してください。');
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getActiveSpreadsheet().toast('データがありません', '確認', 3);
    return;
  }

  var n = lastRow - 1;
  SpreadsheetApp.getActiveSpreadsheet().toast('リフレッシュ中...', '⚡', 30);

  // 1. 行高さ強制固定
  try { sheet.setRowHeightsForced(2, n, DAILY_ROW_HEIGHT); } catch (_) {}

  // 2. E列の表示形式
  sheet.getRange(2, DAILY_COL.TIMESTAMP, n, 1).setNumberFormat('MM/dd HH:mm');

  // 3. O列: 経過時間の数式を全行に再設定
  try {
    if (sheet.getLastColumn() < 15) sheet.insertColumnAfter(14);
    var elapsedFormulas = [];
    for (var ef = 0; ef < n; ef++) {
      var r = ef + 2;
      elapsedFormulas.push([
        '=IF(M' + r + '=TRUE,"済",IF(E' + r + '="","",IF(INT((NOW()-E' + r + ')*24)>=1,INT((NOW()-E' + r + ')*24)&"h"&TEXT(MOD(INT((NOW()-E' + r + ')*1440),60),"00")&"m",INT((NOW()-E' + r + ')*1440)&"m")))'
      ]);
    }
    sheet.getRange(2, 15, n, 1).setValues(elapsedFormulas);
  } catch (_) {}

  // 4. 分類色 + プラン色の再適用
  var data = sheet.getRange(2, 1, n, DAILY_TOTAL_COLS).getValues();
  for (var h = 0; h < n; h++) {
    var rowPlan = String(data[h][DAILY_COL.PLAN - 1]).trim();
    var rowMsg = String(data[h][DAILY_COL.MESSAGE - 1]).trim();
    var rowIntent = String(data[h][DAILY_COL.INTENT - 1]).trim();
    var rowReplied = data[h][DAILY_COL.REPLIED - 1];
    if (rowReplied === true) continue;

    var isUrgent = rowIntent.indexOf('🔴') === 0;
    if (isUrgent) {
      sheet.getRange(h + 2, 1, 1, DAILY_TOTAL_COLS)
        .setBackground('#cc0000').setFontColor('#ffffff').setFontWeight('bold');
      continue;
    }

    try {
      if (rowMsg) {
        var cls = preFilterTemplate(rowMsg);
        if (cls && cls !== 'NONE' && cls !== 'E1') {
          applyClassificationColor_(sheet, h + 2, cls);
        }
      }
    } catch (_) {}

    var planCell = sheet.getRange(h + 2, DAILY_COL.PLAN);
    if (rowPlan === 'PRM') planCell.setBackground('#ffe0b2').setFontWeight('bold');
    else if (rowPlan === 'STD') planCell.setBackground('#bbdefb').setFontWeight('bold');
    else if (rowPlan === 'ELT') planCell.setBackground('#c8e6c9').setFontWeight('bold');
    else if (rowPlan === 'SPS') planCell.setBackground('#ffcdd2').setFontWeight('bold');
  }

  // 5. グレーアウトルール再適用
  try { applyDailySheetGrayOutRule_(sheet); } catch (_) {}

  // 6. ソート（未対応が上、対応済みが下）
  sortDailySheet_(sheet);

  // 7. サマリー表示
  showDailySummary_(sheet, sheetName);

  // 8. ダッシュボード更新
  try { updateDashboardForDates_(true); } catch (_) {}
}

function sendAIReplyAsIs() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert('日別シート（YYYY/MM/DD形式）を開いてから実行してください。');
    return;
  }

  var row = sheet.getActiveRange().getRow();
  if (row < 2) {
    SpreadsheetApp.getUi().alert('データ行を選択してください。');
    return;
  }

  var aiReply = String(sheet.getRange(row, DAILY_COL.AI_REPLY).getValue()).trim();
  if (!aiReply) {
    SpreadsheetApp.getUi().alert('この行にAI回答案がありません。\nまずAI回答を生成してください。');
    return;
  }

  var staffName = String(sheet.getRange(row, DAILY_COL.STAFF).getValue()).trim();
  if (!staffName) {
    SpreadsheetApp.getUi().alert('担当者（A列）を選んでから実行してください。');
    return;
  }

  var customerName = String(sheet.getRange(row, DAILY_COL.NAME).getValue()).trim();
  var replied = sheet.getRange(row, DAILY_COL.REPLIED).getValue();
  if (replied === true) {
    SpreadsheetApp.getUi().alert('この行は既に返信済みです。');
    return;
  }

  var confirm = SpreadsheetApp.getUi().alert(
    'AI案で送信',
    '「' + customerName + '」さんにAI回答案をそのまま送信します。\n\n'
    + aiReply.substring(0, 200) + (aiReply.length > 200 ? '...' : '') + '\n\n'
    + '送信しますか？',
    SpreadsheetApp.getUi().ButtonSet.YES_NO
  );
  if (confirm !== SpreadsheetApp.getUi().Button.YES) return;

  sheet.getRange(row, DAILY_COL.HUMAN_REPLY).setValue(aiReply);
  sheet.getRange(row, DAILY_COL.REPLIED).setValue(true);
}

/**
 * 日別シートの未返信サマリーを表示する
 */
function showDailySummary_(sheet, sheetName) {
  if (!sheet) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    sheetName = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
    sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      SpreadsheetApp.getActiveSpreadsheet().toast('日別シートがありません', '確認', 3);
      return;
    }
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getActiveSpreadsheet().toast('メッセージ0件', sheetName, 3);
    return;
  }

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_TOTAL_COLS).getValues();
  var total = 0, unreplied = 0, aiReady = 0, done = 0, needHuman = 0;

  for (var i = 0; i < data.length; i++) {
    var msg = String(data[i][DAILY_COL.MESSAGE - 1] || '').trim();
    if (!msg) continue;
    total++;

    var replied = data[i][DAILY_COL.REPLIED - 1];
    var ai = String(data[i][DAILY_COL.AI_REPLY - 1] || '').trim();
    var intent = String(data[i][DAILY_COL.INTENT - 1] || '').trim();

    if (replied === true) {
      done++;
    } else if (intent.indexOf('🔴') === 0 || intent.indexOf('💰') === 0 || intent.indexOf('🟠') === 0) {
      needHuman++;
    } else if (ai) {
      aiReady++;
    } else {
      unreplied++;
    }
  }

  var summary = '📊 ' + sheetName + ' のステータス\n\n'
    + '全' + total + '件\n'
    + '  ✅ 返信済み: ' + done + '件\n'
    + '  🤖 AI案あり（送信待ち）: ' + aiReady + '件\n'
    + '  ⏳ AI未生成: ' + unreplied + '件\n'
    + '  🚨 人対応が必要: ' + needHuman + '件';

  SpreadsheetApp.getActiveSpreadsheet().toast(summary, 'ステータス', 10);
}

/**
 * 現在のシートの未返信サマリーを表示する（メニューから呼ぶ用）
 */
function showCurrentSheetSummary() {
  showDailySummary_(null, null);
}

/**
 * 既存の日別シートをサポート対応シートの最新データで同期する
 * 手動入力（返信内容[人間]、引き継ぎ者、チェックボックス、メモ）は保持し、
 * AI結果（意図/緊急度、返信文[AI]）と不足行のみ更新・追加する
 */
function syncDailySheetFromSupport_(ss, dailySheet, supportSheet) {
  var sheetName = dailySheet.getName();
  var cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - 7);
  cutoff.setHours(0, 0, 0, 0);

  // 既存データのキーセットを1回で取得
  var dailyLastRow = dailySheet.getLastRow();
  var existingKeys = {};
  var existingNameMsgKeys = {};
  if (dailyLastRow >= 2) {
    var dailyData = dailySheet.getRange(2, 1, dailyLastRow - 1, DAILY_TOTAL_COLS).getValues();
    for (var d = 0; d < dailyData.length; d++) {
      var dTs = String(dailyData[d][DAILY_COL.TIMESTAMP - 1]);
      var dName = String(dailyData[d][DAILY_COL.NAME - 1]).trim();
      var dMsg = String(dailyData[d][DAILY_COL.MESSAGE - 1] || '').substring(0, 50);
      existingKeys[dTs + '|' + dName + '|' + dMsg] = d + 2;
      existingNameMsgKeys[dName + '|' + dMsg] = true;
    }
  }

  // ---- 1. 過去の未返信を引き継ぎ（バッチ書き込み） ----
  var carryOverAdded = 0;
  try {
    var carryRows = collectUnrepliedFromPast_(ss, sheetName);
    var newCarryRows = [];
    for (var cr = 0; cr < carryRows.length; cr++) {
      var crName = String(carryRows[cr][DAILY_COL.NAME - 1] || '').trim();
      var crMsg = String(carryRows[cr][DAILY_COL.MESSAGE - 1] || '').trim().substring(0, 50);
      if (existingNameMsgKeys[crName + '|' + crMsg]) continue;
      newCarryRows.push(carryRows[cr]);
      existingNameMsgKeys[crName + '|' + crMsg] = true;
    }
    if (newCarryRows.length > 0) {
      var startRow = dailyLastRow < 2 ? 2 : dailyLastRow + 1;
      dailySheet.getRange(startRow, 1, newCarryRows.length, DAILY_TOTAL_COLS).setValues(newCarryRows);
      dailySheet.getRange(startRow, DAILY_COL.TEMP_REPLY, newCarryRows.length, 1).insertCheckboxes();
      dailySheet.getRange(startRow, DAILY_COL.REPLIED, newCarryRows.length, 1).insertCheckboxes();
      carryOverAdded = newCarryRows.length;
      dailyLastRow = startRow + newCarryRows.length - 1;
    }
  } catch (e) {
    Logger.log('同期時の引き継ぎエラー（無視可）: ' + e.message);
  }

  // ---- 2. サポート対応シートから不足行を追加（バッチ書き込み） ----
  var lastRow = supportSheet.getLastRow();
  var supportData = lastRow >= 2 ? supportSheet.getRange(2, 1, lastRow - 1, TOTAL_COLS).getValues() : [];

  // 引き継ぎ後の既存キーを再取得
  if (carryOverAdded > 0 && dailyLastRow >= 2) {
    var updatedData = dailySheet.getRange(2, 1, dailyLastRow - 1, DAILY_TOTAL_COLS).getValues();
    existingKeys = {};
    for (var ud = 0; ud < updatedData.length; ud++) {
      var udTs = String(updatedData[ud][DAILY_COL.TIMESTAMP - 1]);
      var udName = String(updatedData[ud][DAILY_COL.NAME - 1]).trim();
      var udMsg = String(updatedData[ud][DAILY_COL.MESSAGE - 1] || '').substring(0, 50);
      existingKeys[udTs + '|' + udName + '|' + udMsg] = ud + 2;
    }
  }

  var updatedCount = 0;
  var updateBatch = [];
  var newRows = [];

  for (var i = 0; i < supportData.length; i++) {
    var timestamp = supportData[i][COL.TIMESTAMP - 1];
    if (!timestamp) continue;

    var msgDate = (timestamp instanceof Date) ? timestamp : new Date(timestamp);
    if (isNaN(msgDate.getTime())) continue;
    if (msgDate < cutoff) continue;

    var plan = supportData[i][COL.PLAN - 1] || '';
    var ts = supportData[i][COL.TIMESTAMP - 1] || '';
    var custName = supportData[i][COL.NAME - 1] || '';
    var lineName = supportData[i][COL.LINE_NAME - 1] || '';
    var message = supportData[i][COL.MESSAGE - 1] || '';
    var intent = supportData[i][COL.INTENT - 1] || '';
    var aiReply = supportData[i][COL.DRAFT - 1] || '';
    var urgency = supportData[i][COL.URGENCY - 1] || '';
    var action = supportData[i][COL.ACTION - 1] || '';
    var staff = supportData[i][COL.STAFF - 1] || '';

    var intentDisplay = intent;
    if (urgency === '高') intentDisplay = '🔴 ' + intent;
    if (action) intentDisplay += '\n→ ' + action;

    var key = String(ts) + '|' + (custName || lineName).trim() + '|' + String(message).substring(0, 50);
    var existingRow = existingKeys[key];

    if (existingRow) {
      updateBatch.push({ row: existingRow, intent: intentDisplay, aiReply: aiReply, staff: staff, urgency: urgency });
    } else {
      var syncUserId = supportData[i][COL.USER_ID - 1] || '';
      newRows.push([
        staff, '', plan, syncUserId, ts, custName, lineName,
        message, intentDisplay, aiReply, '', false, false, ''
      ]);
    }
  }

  // 既存行のAI結果を一括更新
  for (var ub = 0; ub < updateBatch.length; ub++) {
    var upd = updateBatch[ub];
    var curRow = dailySheet.getRange(upd.row, 1, 1, DAILY_TOTAL_COLS).getValues()[0];
    var curIntent = String(curRow[DAILY_COL.INTENT - 1] || '').trim();
    var curAI = String(curRow[DAILY_COL.AI_REPLY - 1] || '').trim();
    if ((!curIntent && upd.intent) || (!curAI && upd.aiReply)) {
      if (upd.intent) dailySheet.getRange(upd.row, DAILY_COL.INTENT).setValue(upd.intent);
      if (upd.aiReply) dailySheet.getRange(upd.row, DAILY_COL.AI_REPLY).setValue(upd.aiReply);
      updatedCount++;
    }
  }

  // 新規行をバッチ書き込み
  var addedCount = 0;
  if (newRows.length > 0) {
    var insertStart = dailySheet.getLastRow() + 1;
    if (insertStart < 2) insertStart = 2;
    dailySheet.getRange(insertStart, 1, newRows.length, DAILY_TOTAL_COLS).setValues(newRows);
    dailySheet.getRange(insertStart, DAILY_COL.TEMP_REPLY, newRows.length, 1).insertCheckboxes();
    dailySheet.getRange(insertStart, DAILY_COL.REPLIED, newRows.length, 1).insertCheckboxes();
    addedCount = newRows.length;
  }

  SpreadsheetApp.getUi().alert(
    '「' + sheetName + '」シートを同期しました。\n\n'
    + '未返信引き継ぎ: ' + carryOverAdded + '件\n'
    + 'AI結果を更新: ' + updatedCount + '件\n'
    + '不足行を追加: ' + addedCount + '件\n'
    + '※ 手動入力（返信内容、チェック等）は保持されています。'
  );
}

/**
 * LINE Messaging APIからのWebhookを受信する
 * Webhook URLに ?plan=SPS|STD|ELT|PRM を付けてプラン識別する
 * 例: https://script.google.com/.../exec?plan=PRM
 * @param {Object} e - イベントオブジェクト
 * @returns {ContentService.TextOutput} レスポンス
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.type === 'cursor') {
    return handleCursorRequest(e);
  }
  return ContentService.createTextOutput('OK');
}

function doPost(e) {
  try {
    // 全リクエストの生データを記録（LSTEPが何を送っているか調査用）
    logRawWebhookPayload_(e);

    if (!e || !e.postData || !e.postData.contents) {
      Logger.log('Webhook: 不正なリクエスト（postDataなし）');
      return ContentService.createTextOutput(
        JSON.stringify({ status: 'error', message: 'invalid request' })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    // ---- カレンダー予約Webhook（?type=calendar）----
    if (e.parameter && e.parameter.type === 'calendar') {
      return handleCalendarReservationWebhook(e);
    }

    // ---- Cursor連携（?type=cursor）----
    if (e.parameter && e.parameter.type === 'cursor') {
      return handleCursorRequest(e);
    }

    // ---- Webhook署名検証（Channel Secretがある場合） ----
    var webhookPlan = '';
    if (e.parameter && e.parameter.plan) {
      webhookPlan = e.parameter.plan.toUpperCase();
    }

    if (!verifyWebhookSignature(e, webhookPlan)) {
      Logger.log('Webhook署名検証失敗（プラン: ' + (webhookPlan || '不明') + '）');
      return ContentService.createTextOutput(
        JSON.stringify({ status: 'error', message: 'invalid signature' })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    Logger.log('Webhook受信（プラン: ' + (webhookPlan || '不明') + '）');

    var json = JSON.parse(e.postData.contents);

    if (!json.events || json.events.length === 0) {
      return ContentService.createTextOutput(
        JSON.stringify({ status: 'ok' })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    // ---- ループ防止: GAS自身が転送したリクエストの再受信を防止 ----
    if (e.parameter && e.parameter.source === 'gas') {
      Logger.log('ループ防止: GAS転送由来のリクエストを無視');
      return ContentService.createTextOutput(
        JSON.stringify({ status: 'ok' })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    // Lステップの「LINE Webhook転送設定」経由でGASに届くため、
    // GASからLステップへの再転送は不要（実行すると無限ループになる）
    // forwardToLstep(e.postData.contents, webhookPlan);

    // ---- 排他制御: 同時Webhookによるデータ競合を防止 ----
    // 重複チェックもロック内で実行し、TOCTOU競合を防止する
    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(30000);
    } catch (lockErr) {
      Logger.log('ロック取得タイムアウト: ' + lockErr.message);
      return ContentService.createTextOutput(
        JSON.stringify({ status: 'ok' })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    try {
      json.events.forEach(function(event) {
        // ---- イベント単位の重複チェック（ロック内で実行） ----
        var eid = '';
        if (event && event.message && event.message.id) {
          eid = event.message.id;
        } else if (event && event.webhookEventId) {
          eid = 'evt_' + event.webhookEventId;
        } else if (event && event.timestamp) {
          eid = 'ts_' + (event.source ? event.source.userId || '' : '') + '_' + event.timestamp;
        }
        if (eid && isMessageProcessed(eid)) {
          Logger.log('重複イベントスキップ: ' + eid);
          return;
        }
        if (eid) markMessageProcessed(eid);

        // グループIDを自動検出して設定シートに記録
        if (event && event.source && event.source.type === 'group' && event.source.groupId) {
          try { saveDetectedGroupId_(event.source.groupId); } catch (_) {}
        }

        if (event && event.type === 'message'
            && event.message && event.message.type === 'text'
            && event.source) {
          handleLineMessage(event, webhookPlan);
        }

        // 画像・動画・音声・ファイル・スタンプをサポート対応シートに記録
        if (event && event.type === 'message'
            && event.message && event.message.type !== 'text'
            && event.source) {
          var mediaLabels = {
            'image': '📷 画像あり（L-stepで確認）',
            'video': '🎥 動画あり（L-stepで確認）',
            'audio': '🎵 音声あり（L-stepで確認）',
            'file':  '📎 ファイルあり（L-stepで確認）',
            'sticker': '😀 スタンプ'
          };
          var label = mediaLabels[event.message.type] || '📎 メディアあり';
          try {
            var mediaUserId = event.source.userId || '';

            // マスタ優先 → 顧客DB → LINE名の順で解決
            var mediaCustomer = null;
            var mediaDisplayName = mediaUserId;

            // LINE Profile APIで表示名を取得
            var mediaConfig = getConfig();
            var mediaToken = (webhookPlan && mediaConfig.lineChannelAccessToken[webhookPlan]) || '';
            if (mediaToken && mediaUserId) {
              var mediaProfile = getLineProfile(mediaUserId, mediaToken);
              if (mediaProfile && mediaProfile.displayName) {
                mediaDisplayName = mediaProfile.displayName;
              }
            }

            // マスタ最優先
            if (mediaUserId) {
              mediaCustomer = findCustomerByMaster_(mediaUserId);
            }

            // マスタになければ顧客DB
            if (!mediaCustomer && mediaUserId) {
              mediaCustomer = findCustomerByUserIdCached(mediaUserId, webhookPlan);
            }

            // それでもなければ表示名でDB検索
            if (!mediaCustomer && mediaDisplayName && mediaDisplayName !== mediaUserId) {
              mediaCustomer = findCustomerByLineName(mediaDisplayName, webhookPlan);
              if (mediaCustomer && mediaUserId) {
                try {
                  setCellValue(mediaCustomer.dbSheetName, mediaCustomer.row, DB_COL.LSTEP_ID, mediaUserId);
                  invalidateCustomerCache(mediaUserId);
                } catch (_) {}
              }
            }

            var mediaName = mediaCustomer ? mediaCustomer.name : mediaDisplayName;
            var mediaPlan = mediaCustomer ? mediaCustomer.plan : webhookPlan;

            var mediaMessageId = event.message.id || '';
            var mediaLabel = label;
            if (mediaMessageId && event.message.type === 'image') {
              mediaLabel = label + '\nmsgId:' + mediaMessageId;
            }
            addIncomingMessage({
              plan: mediaPlan,
              customerName: mediaName,
              lineName: mediaDisplayName,
              message: mediaLabel,
              userId: mediaUserId
            });
          } catch (mediaErr) {
            Logger.log('メディアメッセージ記録エラー: ' + mediaErr.message);
          }
        }

        if (event && event.type !== 'message') {
          logWebhookEvent_(event, webhookPlan);
        }
      });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    Logger.log('Webhook処理エラー: ' + err.message + '\nStack: ' + err.stack);
    try { notifyWebhookError(err.message); } catch (_) {}
  }

  return ContentService.createTextOutput(
    JSON.stringify({ status: 'ok' })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * LINEメッセージイベントを処理する
 * 設定シートの読み込みを1回に集約し、顧客検索結果を引き回して重複検索を防止
 * @param {Object} event - LINEイベントオブジェクト
 * @param {string} webhookPlan - URLパラメータから取得したプラン名（SPS/STD/ELT/PRM）
 */
function handleLineMessage(event, webhookPlan) {
  try {
    var userId = event.source.userId || '';
    var messageText = event.message.text || '';

    if (!messageText) {
      Logger.log('Webhook: 空のテキストメッセージを受信');
      return;
    }

    // ---- 設定を1回だけ読み込み（全ステップで共有） ----
    var config = getConfig();

    // ---- Lステップ自動応答キーワード判定 ----
    var isKeywordMessage = shouldSkipMessage(messageText);
    if (isKeywordMessage) {
      Logger.log('Lステップキーワード検知: ' + messageText);
    }

    // ---- Step 1: プラン別チャネルアクセストークンを取得（configから） ----
    var channelAccessToken = '';
    if (webhookPlan && config.lineChannelAccessToken[webhookPlan]) {
      channelAccessToken = config.lineChannelAccessToken[webhookPlan];
    }
    if (!channelAccessToken) {
      var plans = ['SPS', 'STD', 'ELT', 'PRM'];
      for (var p = 0; p < plans.length; p++) {
        if (config.lineChannelAccessToken[plans[p]]) {
          channelAccessToken = config.lineChannelAccessToken[plans[p]];
          break;
        }
      }
    }

    // ---- Step 2: LINE Profile APIで表示名を取得 ----
    var displayName = userId;
    if (channelAccessToken) {
      var profile = getLineProfile(userId, channelAccessToken);
      if (profile && profile.displayName) {
        displayName = profile.displayName;
      }
    }

    // ---- Step 3: userIdマスタで検索（最優先） ----
    var customerData = null;
    var masterData = null;
    if (userId) {
      masterData = findCustomerByMaster_(userId);
    }

    if (masterData) {
      customerData = masterData;
      // LINE名が変わっていたらマスタを自動更新
      if (displayName && displayName !== userId && masterData.lineName && displayName !== masterData.lineName) {
        try {
          updateMasterLineName_(userId, displayName);
          Logger.log('マスタLINE名更新: ' + masterData.lineName + ' → ' + displayName);
        } catch (e) {
          Logger.log('マスタLINE名更新エラー（無視可）: ' + e.message);
        }
      }
      Logger.log('マスタ解決: ' + masterData.name + ' (' + masterData.plan + ')');
    } else {
      // ---- Step 3b: マスタになければ顧客DB検索（フォールバック） ----
      if (userId) {
        customerData = findCustomerByUserIdCached(userId, webhookPlan);
      }

      // ---- Step 3c: それでもなければ displayName で検索 ----
      if (!customerData && displayName && displayName !== userId) {
        customerData = findCustomerByLineName(displayName, webhookPlan);

        if (customerData && userId) {
          try {
            setCellValue(customerData.dbSheetName, customerData.row, DB_COL.LSTEP_ID, userId);
            invalidateCustomerCache(userId);
          } catch (e) {
            Logger.log('userId自動保存エラー: ' + e.message);
          }
        }
      }
    }

    var customerName = displayName;
    var lineName = displayName;
    if (customerData) {
      customerName = customerData.name || displayName;
      lineName = customerData.lineName || displayName;
    }
    var planName = customerData ? customerData.plan : (webhookPlan || '');

    // ---- Step 5: 顧客DBの会話履歴に受信メッセージを追記 ----
    if (planName) {
      try {
        appendIncomingMessage(customerName, planName, messageText, isKeywordMessage, userId);
      } catch (e) {
        Logger.log('受信メッセージ即時保存エラー: ' + e.message);
      }
    } else {
      Logger.log('プラン不明のため会話履歴保存をスキップ: ' + displayName);
    }

    Logger.log('Webhook受信[' + (webhookPlan || '?') + ']: ' + displayName + ' (userId: ' + userId + ') - ' + messageText.substring(0, 50));

    if (isKeywordMessage) {
      Logger.log('キーワードメッセージのためサポート対応シート・AI生成をスキップ');
      return;
    }

    // ---- Step 6: サポート対応シートに記録 ----
    // 引き継ぎ者は手動運用のため自動設定しない
    var newRow = addIncomingMessage({
      plan: planName,
      customerName: customerName,
      lineName: lineName,
      message: messageText,
      handoff: '',
      userId: userId
    });

    // ---- Step 7: 30秒バッファリングでAI生成を集約 ----
    if (newRow) {
      try {
        bufferMessageForAI(userId, {
          row: newRow,
          plan: planName,
          customerName: customerName || displayName,
          lineName: displayName,
          userId: userId,
          message: messageText,
          staff: ''
        });
      } catch (e) {
        Logger.log('AI自動生成エラー（行' + newRow + '）: ' + e.message);
      }
    }
  } catch (err) {
    Logger.log('handleLineMessageエラー: ' + err.message + '\nStack: ' + (err.stack || ''));
  }
}

/**
 * 設定シートからプラン別LINE_CHANNEL_ACCESS_TOKENを直接取得する
 * （Webhook処理時にgetConfig()の全読み込みを回避するための軽量関数）
 * @param {string} planName - プラン名（SPS/STD/ELT/PRM）
 * @returns {string} チャネルアクセストークン
 */
function getLineChannelAccessToken(planName) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    if (!settingsSheet) return '';

    var lastRow = settingsSheet.getLastRow();
    if (lastRow < 2) return '';

    var targetKey = 'LINE_CHANNEL_ACCESS_TOKEN_' + (planName || '').toUpperCase();

    var data = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === targetKey) {
        return data[i][1] ? data[i][1].toString().trim() : '';
      }
    }
    return '';
  } catch (e) {
    Logger.log('LINE_CHANNEL_ACCESS_TOKEN取得エラー (' + planName + '): ' + e.message);
    return '';
  }
}

/**
 * LINE Profile APIを呼び出してユーザー情報を取得する
 * @param {string} userId - LINEユーザーID
 * @param {string} channelAccessToken - LINEチャネルアクセストークン
 * @returns {Object|null} { displayName, pictureUrl, statusMessage } or null
 */
function getLineProfile(userId, channelAccessToken) {
  if (!userId || !channelAccessToken) return null;

  try {
    var url = 'https://api.line.me/v2/bot/profile/' + userId;
    var response = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: {
        'Authorization': 'Bearer ' + channelAccessToken
      },
      muteHttpExceptions: true
    });

    if (response.getResponseCode() === 200) {
      var profile = JSON.parse(response.getContentText());
      Logger.log('LINE Profile取得成功: ' + profile.displayName);
      return profile;
    } else {
      Logger.log('LINE Profile API エラー (' + response.getResponseCode() + '): ' + response.getContentText());
      return null;
    }
  } catch (e) {
    Logger.log('LINE Profile API 呼び出しエラー: ' + e.message);
    return null;
  }
}

/**
 * LステップにWebhookを転送する（プラン別URL対応・署名付き）
 * ★ GAS側の処理よりも先に実行し、Lステップの動作を最優先で維持する
 * Channel Secretを使ってX-Line-Signatureを計算し、ヘッダーに付与して転送する
 * @param {string} postBody - 元のPOSTボディ
 * @param {string} planName - プラン名（SPS/STD/ELT/PRM）
 */
function forwardToLstep(postBody, planName) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    if (!settingsSheet) return;

    var lastRow = settingsSheet.getLastRow();
    if (lastRow < 2) return;

    var data = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();

    // 設定シートから必要な値を一括取得
    var lstepUrl = '';
    var channelSecret = '';
    var planUpper = planName ? planName.toUpperCase() : '';
    var urlKey = planUpper ? ('LSTEP_WEBHOOK_URL_' + planUpper) : '';
    var secretKey = planUpper ? ('LINE_CHANNEL_SECRET_' + planUpper) : '';

    for (var i = 0; i < data.length; i++) {
      var key = String(data[i][0]).trim();
      var val = data[i][1] ? data[i][1].toString().trim() : '';
      if (urlKey && key === urlKey) lstepUrl = val;
      if (secretKey && key === secretKey) channelSecret = val;
    }

    if (!lstepUrl) return;

    // X-Line-Signature を計算（Channel Secretがある場合）
    var headers = {};
    if (channelSecret) {
      var signature = Utilities.computeHmacSha256Signature(postBody, channelSecret);
      headers['X-Line-Signature'] = Utilities.base64Encode(signature);
    }

    var response = UrlFetchApp.fetch(lstepUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: headers,
      payload: postBody,
      muteHttpExceptions: true
    });
    var resCode = response.getResponseCode();
    Logger.log('Lステップへの転送 [' + (planName || '共通') + ']: HTTP ' + resCode + (channelSecret ? '（署名付き）' : '（署名なし）'));
  } catch (e) {
    Logger.log('Lステップ転送エラー: ' + e.message);
  }
}

// ===================================================================
// LINE Push API 返信送信
// ===================================================================

/**
 * サポート対応シートの選択行の回答案をLINE Push APIで送信する
 * メニューから実行する
 */
function sendLineReply() {
  var sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== SHEET_NAMES.SUPPORT) {
    SpreadsheetApp.getUi().alert('サポート対応シートで行を選択してから実行してください。');
    return;
  }

  var activeRow = sheet.getActiveRange().getRow();
  if (activeRow < 2) {
    SpreadsheetApp.getUi().alert('データ行を選択してください。');
    return;
  }

  var rowData = sheet.getRange(activeRow, 1, 1, TOTAL_COLS).getValues()[0];
  var planName = rowData[COL.PLAN - 1] ? rowData[COL.PLAN - 1].toString().trim() : '';
  var customerName = rowData[COL.NAME - 1] ? rowData[COL.NAME - 1].toString().trim() : '';
  var draft = rowData[COL.DRAFT - 1] ? rowData[COL.DRAFT - 1].toString().trim() : '';

  if (!draft) {
    SpreadsheetApp.getUi().alert('回答案（G列）が空です。先にAI回答を生成してください。');
    return;
  }

  // 顧客DBからuserIdを取得
  var customerData = findCustomerByName(customerName);
  if (!customerData || !customerData.lstepId) {
    SpreadsheetApp.getUi().alert(
      '顧客「' + customerName + '」のLINE userIdが見つかりません。\n'
      + '顧客DBのA列にuserIdが登録されているか確認してください。'
    );
    return;
  }

  var ui = SpreadsheetApp.getUi();
  var confirm = ui.alert(
    'LINE返信送信確認',
    '「' + customerName + '」さんに以下の内容をLINEで送信します。\n\n'
    + draft.substring(0, 200) + (draft.length > 200 ? '...' : '') + '\n\n'
    + '送信しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  try {
    var config = getConfig();
    var token = config.lineChannelAccessToken[planName] || '';
    if (!token) {
      ui.alert('プラン「' + planName + '」のLINE_CHANNEL_ACCESS_TOKENが設定されていません。');
      return;
    }

    sendLinePushMessage(customerData.lstepId, draft, token);

    sheet.getRange(activeRow, COL.STATUS).setValue(true);
    updateHistoryWithFinalReply(customerName, planName, draft);

    ui.alert('「' + customerName + '」さんにLINEメッセージを送信しました。');
    Logger.log('LINE Push送信完了: ' + customerName);
  } catch (e) {
    ui.alert('LINE送信エラー:\n' + e.message);
    Logger.log('LINE Push送信エラー: ' + e.message);
  }
}

/**
 * LINE Push APIでメッセージを送信する
 * @param {string} userId - LINE userId
 * @param {string} text - 送信テキスト
 * @param {string} channelAccessToken - チャネルアクセストークン
 */
function sendLinePushMessage(userId, text, channelAccessToken) {
  var url = 'https://api.line.me/v2/bot/message/push';

  var payload = {
    to: userId,
    messages: [{ type: 'text', text: text }]
  };

  var response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'Authorization': 'Bearer ' + channelAccessToken },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  var code = response.getResponseCode();
  if (code !== 200) {
    var body = response.getContentText();
    throw new Error('LINE Push API エラー (' + code + '): ' + body);
  }
}

// ===================================================================
// メッセージ集約バッファリング（同一ユーザーの30秒以内の複数メッセージを1回のAI生成にまとめる）
// ===================================================================

var MSG_BUFFER_TTL = 120; // バッファのキャッシュTTL（秒）
var MSG_BUFFER_WAIT = 30; // 集約待機時間（秒）

/**
 * メッセージをバッファに追加し、30秒後にまとめてAI生成する
 * 同一ユーザーから30秒以内に複数メッセージが来た場合、最後のメッセージの行に一括回答を書き込む
 * @param {string} userId - LINE userId
 * @param {Object} msgData - メッセージデータ
 */
function bufferMessageForAI(userId, msgData) {
  var cache = CacheService.getScriptCache();
  var bufferKey = 'msg_agg_' + (userId || msgData.customerName);

  var existing = cache.get(bufferKey);
  if (existing) {
    try {
      var buffer = JSON.parse(existing);
      buffer.messages.push(msgData);
      cache.put(bufferKey, JSON.stringify(buffer), MSG_BUFFER_TTL);
      Logger.log('メッセージをバッファに追加: ' + msgData.customerName
        + ' (' + buffer.messages.length + '件目)');
      return;
    } catch (e) {
      Logger.log('バッファ読み込みエラー: ' + e.message);
    }
  }

  // 新規バッファを作成
  var buffer = {
    messages: [msgData],
    createdAt: Date.now()
  };
  cache.put(bufferKey, JSON.stringify(buffer), MSG_BUFFER_TTL);

  // 30秒後に処理するトリガーを設定
  try {
    var props = PropertiesService.getScriptProperties();
    var pendingKeys = props.getProperty('pending_agg_keys') || '';
    var keyList = pendingKeys ? pendingKeys.split(',') : [];
    keyList.push(bufferKey);
    props.setProperty('pending_agg_keys', keyList.join(','));

    ScriptApp.newTrigger('processAggregatedMessages')
      .timeBased()
      .after(MSG_BUFFER_WAIT * 1000)
      .create();

    Logger.log('30秒後にAI生成予定: ' + msgData.customerName);
  } catch (e) {
    Logger.log('トリガー設定エラー、即時処理にフォールバック: ' + e.message);
    processBufferImmediate(bufferKey);
  }
}

/**
 * 集約トリガーから呼ばれる: バッファ内の全メッセージをまとめてAI生成する
 */
function processAggregatedMessages() {
  // トリガーを自身でクリーンアップ
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'processAggregatedMessages') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  var props = PropertiesService.getScriptProperties();
  var pendingKeys = props.getProperty('pending_agg_keys') || '';
  props.deleteProperty('pending_agg_keys');

  if (!pendingKeys) return;

  var keyList = pendingKeys.split(',');
  var cache = CacheService.getScriptCache();

  for (var k = 0; k < keyList.length; k++) {
    processBufferImmediate(keyList[k]);
  }
}

/**
 * 指定キーのバッファを即時処理する
 * @param {string} bufferKey - キャッシュキー
 */
function processBufferImmediate(bufferKey) {
  var cache = CacheService.getScriptCache();
  var raw = cache.get(bufferKey);
  cache.remove(bufferKey);

  if (!raw) return;

  var buffer;
  try {
    buffer = JSON.parse(raw);
  } catch (e) {
    Logger.log('バッファパースエラー: ' + e.message);
    return;
  }

  if (!buffer.messages || buffer.messages.length === 0) return;

  try {
    var config = getConfig();

    if (buffer.messages.length === 1) {
      processSingleMessage(buffer.messages[0], config);
      Logger.log('AI回答案を生成しました: 行' + buffer.messages[0].row);
    } else {
      var combinedMessage = buffer.messages.map(function(m) {
        return m.message;
      }).join('\n\n');

      var lastMsg = buffer.messages[buffer.messages.length - 1];
      lastMsg.message = combinedMessage;
      processSingleMessage(lastMsg, config);

      Logger.log('集約AI回答案を生成しました: '
        + buffer.messages.length + '件のメッセージ → 行' + lastMsg.row);
    }
  } catch (e) {
    Logger.log('集約AI生成エラー: ' + e.message);
  }
}

// ===================================================================
// Webhook署名検証
// ===================================================================

/**
 * LINE Webhook の X-Line-Signature を検証する
 * Channel Secretが設定されていない場合は検証をスキップ（後方互換）
 * @param {Object} e - doPostイベントオブジェクト
 * @param {string} planName - プラン名
 * @returns {boolean} 検証成功またはスキップならtrue
 */
function verifyWebhookSignature(e, planName) {
  if (!e.postData || !e.postData.contents) return false;

  var signature = '';
  if (e.parameter && e.parameter['X-Line-Signature']) {
    signature = e.parameter['X-Line-Signature'];
  }

  // GASではHTTPヘッダーに直接アクセスできないため、
  // headerが取れない場合はChannel Secretの設定有無で判断
  var channelSecret = getChannelSecret(planName);
  if (!channelSecret) {
    return true;
  }

  if (!signature) {
    // GASの制限でヘッダーが取れない場合がある: Channel Secretがあっても署名検証をスキップ
    Logger.log('X-Line-Signatureヘッダーが取得できないため署名検証をスキップ');
    return true;
  }

  try {
    var expectedSig = Utilities.base64Encode(
      Utilities.computeHmacSha256Signature(e.postData.contents, channelSecret)
    );
    return signature === expectedSig;
  } catch (err) {
    Logger.log('署名検証エラー: ' + err.message);
    return true;
  }
}

/**
 * 設定シートからプラン別Channel Secretを取得する
 * @param {string} planName - プラン名
 * @returns {string} Channel Secret（未設定なら空文字）
 */
function getChannelSecret(planName) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    if (!settingsSheet) return '';

    var lastRow = settingsSheet.getLastRow();
    if (lastRow < 2) return '';

    var targetKey = 'LINE_CHANNEL_SECRET_' + (planName || '').toUpperCase();
    var data = settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === targetKey) {
        return data[i][1] ? data[i][1].toString().trim() : '';
      }
    }
    return '';
  } catch (e) {
    return '';
  }
}

// ===================================================================
// Lステップキーワードフィルタ
// ===================================================================

/**
 * Lステップの自動応答キーワードに該当するメッセージかを判定する
 * 設定シートの SKIP_KEYWORDS に登録されたキーワードと完全一致（大文字小文字無視）した場合 true
 * @param {string} messageText - 受信メッセージ
 * @returns {boolean} スキップすべきなら true
 */
function shouldSkipMessage(messageText) {
  if (!messageText) return false;
  var trimmed = messageText.trim();
  if (!trimmed) return false;

  var cache = CacheService.getScriptCache();
  var cached = cache.get('skip_keywords');
  var keywordsStr = '';

  if (cached) {
    keywordsStr = cached;
  } else {
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
      if (settingsSheet) {
        var data = settingsSheet.getDataRange().getValues();
        for (var i = 1; i < data.length; i++) {
          if (String(data[i][0]).trim() === 'SKIP_KEYWORDS') {
            keywordsStr = data[i][1] ? data[i][1].toString() : '';
            break;
          }
        }
      }
      if (keywordsStr) {
        cache.put('skip_keywords', keywordsStr, 300);
      }
    } catch (e) {
      Logger.log('SKIP_KEYWORDS取得エラー: ' + e.message);
      return false;
    }
  }

  if (!keywordsStr) return false;

  var keywords = keywordsStr.split(',');
  var normalizedMsg = trimmed.toLowerCase();

  for (var i = 0; i < keywords.length; i++) {
    var keyword = keywords[i].trim().toLowerCase();
    if (keyword && normalizedMsg === keyword) {
      return true;
    }
  }
  return false;
}

/**
 * スキップキーワードのキャッシュをクリアする（設定変更後に呼ぶ）
 */
function clearSkipKeywordsCache() {
  try {
    CacheService.getScriptCache().remove('skip_keywords');
    Logger.log('SKIP_KEYWORDSキャッシュをクリアしました');
  } catch (e) {
    Logger.log('キャッシュクリアエラー: ' + e.message);
  }
}

// ===================================================================
// 重複排除（Lステップの再送によるメッセージ重複を防止）
// ===================================================================

/**
 * メッセージIDが処理済みかチェックする
 * CacheServiceを使って5分間保持
 * @param {string} messageId - LINEメッセージID
 * @returns {boolean} 処理済みならtrue
 */
function isMessageProcessed(messageId) {
  try {
    var cache = CacheService.getScriptCache();
    return cache.get('msg_' + messageId) !== null;
  } catch (e) {
    return false;
  }
}

/**
 * メッセージIDを処理済みとして記録する
 * @param {string} messageId - LINEメッセージID
 */
function markMessageProcessed(messageId) {
  try {
    var cache = CacheService.getScriptCache();
    cache.put('msg_' + messageId, '1', 300); // 5分間保持
  } catch (e) {
    Logger.log('キャッシュ書き込みエラー: ' + e.message);
  }
}

// ===================================================================
// Lステップ転送テスト（Webhook URL変更前に実行する安全確認）
// ===================================================================

/**
 * Lステップへの転送が正しく動作するかを事前テストする
 * ★ Webhook URLを変更する前にこの関数を実行して確認すること
 * ダミーのLINE Webhookペイロードを送り、HTTPレスポンスコードを確認する
 */
function testLstepForwarding() {
  var ui = SpreadsheetApp.getUi();

  // テスト対象のプランを選択
  var planResponse = ui.prompt(
    'Lステップ転送テスト',
    'テストするプラン名を入力してください（SPS / STD / ELT / PRM）:',
    ui.ButtonSet.OK_CANCEL
  );
  if (planResponse.getSelectedButton() !== ui.Button.OK) return;

  var planName = planResponse.getResponseText().trim().toUpperCase();
  if (!PLAN_SHEET_MAP[planName]) {
    ui.alert('エラー', '無効なプラン名です: ' + planName, ui.ButtonSet.OK);
    return;
  }

  // 設定シートからURLを取得
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!settingsSheet) {
    ui.alert('エラー', '設定シートが見つかりません', ui.ButtonSet.OK);
    return;
  }

  var data = settingsSheet.getDataRange().getValues();
  var lstepUrl = '';
  var targetKey = 'LSTEP_WEBHOOK_URL_' + planName;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === targetKey) {
      lstepUrl = data[i][1] ? data[i][1].toString().trim() : '';
      break;
    }
  }

  if (!lstepUrl) {
    ui.alert('エラー', '設定シートに「' + targetKey + '」が設定されていません。\n先に設定シートにLステップのWebhook URLを入力してください。', ui.ButtonSet.OK);
    return;
  }

  // ダミーのLINE Webhookペイロードを送信
  var dummyPayload = JSON.stringify({
    destination: 'test',
    events: []  // 空のイベント配列（Lステップに影響を与えない）
  });

  try {
    var response = UrlFetchApp.fetch(lstepUrl, {
      method: 'post',
      contentType: 'application/json',
      payload: dummyPayload,
      muteHttpExceptions: true
    });

    var code = response.getResponseCode();
    var body = response.getContentText().substring(0, 200);

    if (code >= 200 && code < 300) {
      ui.alert(
        '転送テスト成功 ✓',
        'プラン: ' + planName + '\n' +
        'URL: ' + lstepUrl + '\n' +
        'HTTPステータス: ' + code + '\n\n' +
        '→ GASからLステップへの転送は正常に動作します。\n' +
        '→ Webhook URLを安全に切り替えられます。',
        ui.ButtonSet.OK
      );
    } else if (code === 401 || code === 403) {
      ui.alert(
        '転送テスト失敗 ✗（署名検証エラーの可能性）',
        'プラン: ' + planName + '\n' +
        'URL: ' + lstepUrl + '\n' +
        'HTTPステータス: ' + code + '\n' +
        'レスポンス: ' + body + '\n\n' +
        '⚠️ Lステップが署名検証（X-Line-Signature）を行っている可能性があります。\n' +
        '→ Webhook URLの変更は危険です。別の方法を検討してください。',
        ui.ButtonSet.OK
      );
    } else {
      ui.alert(
        '転送テスト結果（要確認）',
        'プラン: ' + planName + '\n' +
        'URL: ' + lstepUrl + '\n' +
        'HTTPステータス: ' + code + '\n' +
        'レスポンス: ' + body + '\n\n' +
        '→ ステータスコードを確認してください。',
        ui.ButtonSet.OK
      );
    }
  } catch (e) {
    ui.alert(
      '転送テスト失敗 ✗',
      'エラー: ' + e.message + '\n\n' +
      '→ GASからLステップのURLに接続できません。URLを確認してください。',
      ui.ButtonSet.OK
    );
  }
}

// ===================================================================
// サポート対応シートのフォーマット設定
// ===================================================================

/**
 * サポート対応シートの行高さ固定 + プラン別色分けを設定する
 * メニューから実行、または初期セットアップ後に1回実行する
 */
function formatSupportSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAMES.SUPPORT);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('サポート対応シートが見つかりません。');
    return;
  }

  var maxRows = sheet.getMaxRows();
  var lastCol = TOTAL_COLS;

  // ---- 1. 行の高さをデフォルト（21px）に固定 ----
  if (maxRows >= 2) {
    sheet.setRowHeights(2, maxRows - 1, 21);
  }

  // ---- 2. テキスト折り返しをクリップに設定（行の自動拡張を防止） ----
  if (maxRows >= 2) {
    var allDataRange = sheet.getRange(2, 1, maxRows - 1, lastCol);
    allDataRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  }

  // ---- 3. 条件付き書式をリセットして再構築 ----
  var fullRange = sheet.getRange(2, 1, maxRows - 1, lastCol);
  var rules = [];

  // 優先度1: 緊急度「高」→ 赤ハイライト + 太字 + 白文字
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$H2="高"')
    .setBackground('#cc0000')
    .setFontColor('#ffffff')
    .setBold(true)
    .setRanges([fullRange])
    .build());

  // 優先度2: ステータスチェック済み → グレーアウト
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$J2=TRUE')
    .setBackground('#d9d9d9')
    .setFontColor('#999999')
    .setRanges([fullRange])
    .build());

  // 優先度3: プラン別色分け（薄い背景色で視認性を確保）
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$A2="SPS"')
    .setBackground('#f4cccc')
    .setRanges([fullRange])
    .build());

  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$A2="STD"')
    .setBackground('#c9daf8')
    .setRanges([fullRange])
    .build());

  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$A2="ELT"')
    .setBackground('#d9ead3')
    .setRanges([fullRange])
    .build());

  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$A2="PRM"')
    .setBackground('#fff2cc')
    .setRanges([fullRange])
    .build());

  sheet.setConditionalFormatRules(rules);

  // ---- 4. ヘッダー行を固定表示 ----
  if (sheet.getFrozenRows() < 1) {
    sheet.setFrozenRows(1);
  }

  SpreadsheetApp.getUi().alert(
    'フォーマット設定完了\n\n'
    + '・行の高さ: デフォルト固定（クリップ表示）\n'
    + '・SPS: 赤, STD: 青, ELT: 緑, PRM: 黄\n'
    + '・緊急度「高」: 赤ハイライト + 太字\n'
    + '・チェック済み（返信済み）: グレーアウト\n'
    + '・ヘッダー行: 固定表示'
  );
}

/**
 * 現在アクティブな日別シートにグレーアウト・行高さ・Lステップリンクを適用する
 * 既に作成済みのシートに後からフォーマットを適用したい場合に使用
 */
function formatDailySheet() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert('日別シート（YYYY/MM/DD形式）を選択してから実行してください。\n現在のシート: ' + sheetName);
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('データがありません。');
    return;
  }

  var dataRows = lastRow - 1;

  // ---- 1. 行高さ強制固定 ----
  try {
    sheet.setRowHeightsForced(2, dataRows, DAILY_ROW_HEIGHT);
  } catch (_) {
    for (var r = 0; r < dataRows; r++) {
      sheet.setRowHeight(r + 2, DAILY_ROW_HEIGHT);
    }
  }

  // ---- 2. テキスト折り返し・タイムスタンプフォーマット ----
  sheet.getRange(2, DAILY_COL.TIMESTAMP, dataRows, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
  sheet.getRange(2, DAILY_COL.MESSAGE, dataRows, 4).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sheet.getRange(2, DAILY_COL.HUMAN_REPLY, dataRows, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

  // ---- 3. M列（返信ずみ）チェック時のグレーアウト ----
  applyDailySheetGrayOutRule_(sheet);

  // ---- 4. LINE名にLステップリンクが無ければ追加（プラン指定で正確にマッチ） ----
  var lineNameRichTexts = sheet.getRange(2, DAILY_COL.LINE_NAME, dataRows, 1).getRichTextValues();
  var colC = sheet.getRange(2, DAILY_COL.NAME, dataRows, 1).getValues();
  var colA = sheet.getRange(2, DAILY_COL.PLAN, dataRows, 1).getValues();
  var linkAdded = 0;

  for (var lk = 0; lk < dataRows; lk++) {
    try {
      if (lineNameRichTexts[lk][0] && lineNameRichTexts[lk][0].getLinkUrl()) continue;
    } catch (_) {}
    var lineName = String(sheet.getRange(lk + 2, DAILY_COL.LINE_NAME).getValue()).trim();
    if (!lineName) continue;
    var name = String(colC[lk][0]).trim() || lineName;

    var rowPlan = String(colA[lk][0]).trim();
    try {
      var cust = rowPlan && PLAN_SHEET_MAP[rowPlan]
        ? getCustomerData(name, rowPlan)
        : findCustomerByName(name);
      if (cust && cust.found !== false && cust.registerId) {
        var fmtUrl = buildLstepTalkUrl_(cust.registerId);
        var richText = SpreadsheetApp.newRichTextValue()
          .setText(lineName)
          .setLinkUrl(fmtUrl)
          .build();
        sheet.getRange(lk + 2, DAILY_COL.LINE_NAME).setRichTextValue(richText).setFontColor('#1155cc');
        linkAdded++;
      }
    } catch (_) {}
  }

  SpreadsheetApp.getUi().alert(
    '「' + sheetName + '」フォーマット適用完了\n\n'
    + '・行高さ: ' + DAILY_ROW_HEIGHT + 'px に固定\n'
    + '・返信ずみチェック → グレーアウト\n'
    + '・Lステップリンク追加: ' + linkAdded + '件'
  );

}

/**
 * 既存の日別シートのデータズレを修復する
 * - LINE名が「トーク」→ クリア
 * - LINE名・Lステップリンクが未設定 → DBから補完（LINE名セルにハイパーリンク埋込）
 */
function repairDailySheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var sheetName = sheet.getName();

  // 日別シート名の自動検出（スクリプトエディタから実行した場合はアクティブシートが異なる可能性）
  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName) && !/^\d{8}$/.test(sheetName)) {
    // 今日の日別シートを探す
    var todayName = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
    sheet = ss.getSheetByName(todayName);
    if (!sheet) {
      Logger.log('日別シートが見つかりません: ' + todayName);
      try { SpreadsheetApp.getUi().alert('日別シート「' + todayName + '」が見つかりません。'); } catch (_) {}
      return;
    }
    sheetName = todayName;
    Logger.log('今日の日別シートを自動検出: ' + sheetName);
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('データがありません: ' + sheetName);
    try { SpreadsheetApp.getUi().alert('データがありません。'); } catch (_) {}
    return;
  }

  var dataRows = lastRow - 1;
  var fixedLineName = 0;
  var fixedLink = 0;
  var fixedUserId = 0;

  // ==== 設定読み込み（LINE Profile API用） ====
  var repairConfig = null;
  try { repairConfig = getConfig(); } catch (_) {}

  // ==== 顧客DBを全プラン一括読み込み → ルックアップテーブル構築 ====
  var custByName = {};
  var custByLineName = {};
  var allPlans = ['PRM', 'ELT', 'STD', 'SPS'];
  for (var p = 0; p < allPlans.length; p++) {
    var dbSheet = PLAN_SHEET_MAP[allPlans[p]];
    if (!dbSheet) continue;
    try {
      var dbS = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(dbSheet);
      if (!dbS || dbS.getLastRow() < 2) continue;
      var dbData = dbS.getRange(2, 1, dbS.getLastRow() - 1, DB_TOTAL_COLS).getValues();
      for (var d = 0; d < dbData.length; d++) {
        var cName = String(dbData[d][DB_COL.NAME - 1]).trim();
        var cLine = String(dbData[d][DB_COL.LINE_NAME - 1]).trim();
        var cRegId = String(dbData[d][DB_COL.REGISTER_ID - 1]).trim();
        var cObj = {
          name: cName, lineName: cLine, registerId: cRegId,
          plan: allPlans[p], found: true
        };
        if (cName) custByName[cName] = cObj;
        if (cLine) custByLineName[cLine] = cObj;
      }
    } catch (_) {}
  }
  Logger.log('顧客ルックアップ構築: 本名=' + Object.keys(custByName).length + '件, LINE名=' + Object.keys(custByLineName).length + '件');

  // ==== 一括読み込み（API呼び出し1回） ====
  var data = sheet.getRange(2, 1, dataRows, DAILY_TOTAL_COLS).getValues();

  // ==== メモリ上で全行を処理 ====
  var richTextUpdates = [];

  for (var r = 0; r < dataRows; r++) {
    var plan = String(data[r][DAILY_COL.PLAN - 1]).trim();
    var name = String(data[r][DAILY_COL.NAME - 1]).trim();
    var dVal = String(data[r][DAILY_COL.LINE_NAME - 1]).trim();

    // LINE名が「トーク」（旧レイアウトの残骸）→ クリア
    if (dVal === 'トーク') {
      data[r][DAILY_COL.LINE_NAME - 1] = '';
      dVal = '';
      fixedLink++;
    }

    // 本名がuserIdのまま → LINE Profile APIで表示名を取得し、DBから本名を解決
    if (/^U[0-9a-f]{32}$/.test(name) && repairConfig) {
      try {
        var token = (plan && repairConfig.lineChannelAccessToken[plan]) || '';
        if (!token) {
          var plans = ['PRM', 'ELT', 'STD', 'SPS'];
          for (var tp = 0; tp < plans.length; tp++) {
            if (repairConfig.lineChannelAccessToken[plans[tp]]) {
              token = repairConfig.lineChannelAccessToken[plans[tp]];
              break;
            }
          }
        }
        if (token) {
          var profile = getLineProfile(name, token);
          if (profile && profile.displayName) {
            var resolvedCust = findCustomerByLineName(profile.displayName, plan);
            if (resolvedCust && resolvedCust.found !== false) {
              data[r][DAILY_COL.NAME - 1] = resolvedCust.name;
              data[r][DAILY_COL.LINE_NAME - 1] = resolvedCust.lineName || profile.displayName;
              if (!resolvedCust.lstepId) {
                try {
                  setCellValue(resolvedCust.dbSheetName, resolvedCust.row, DB_COL.LSTEP_ID, name);
                } catch (_) {}
              }
            } else {
              data[r][DAILY_COL.LINE_NAME - 1] = profile.displayName;
            }
            name = String(data[r][DAILY_COL.NAME - 1]).trim();
            dVal = String(data[r][DAILY_COL.LINE_NAME - 1]).trim();
            fixedUserId++;
          }
        }
      } catch (_) {}
    }

    // DBからLINE名とLステップリンクを補完（メモリ上ルックアップ）
    if (name && !/^U[0-9a-f]{32}$/.test(name)) {
      var cust = custByName[name] || custByLineName[name] || null;

      if (cust) {
        if (cust.name) {
          data[r][DAILY_COL.NAME - 1] = cust.name;
        }

        if (cust.lineName) {
          data[r][DAILY_COL.LINE_NAME - 1] = cust.lineName;
          if (!dVal) fixedLineName++;
        }

        // LINE名にLステップリンクを埋め込み
        if (cust.registerId) {
          richTextUpdates.push({
            row: r + 2,
            lineName: cust.lineName || dVal,
            url: buildLstepTalkUrl_(cust.registerId)
          });
        }
      }
    }
  }

  // ==== 一括書き込み（API呼び出し1回） ====
  sheet.getRange(2, 1, dataRows, DAILY_TOTAL_COLS).setValues(data);

  // ==== RichText（LINE名にLステップリンク埋込）を一括適用 ====
  for (var rt = 0; rt < richTextUpdates.length; rt++) {
    var u = richTextUpdates[rt];
    if (!u.lineName) continue;
    var richText = SpreadsheetApp.newRichTextValue()
      .setText(u.lineName)
      .setLinkUrl(u.url)
      .build();
    sheet.getRange(u.row, DAILY_COL.LINE_NAME).setRichTextValue(richText).setFontColor('#1155cc');
  }

  // ==== 書式設定（一括） ====
  sheet.getRange(1, 1, 1, DAILY_TOTAL_COLS).setValues([DAILY_HEADER]);
  // 列幅: A担当者 B引継 Cプラン DuserId E時間 F本名 GLINE名 H問合せ I意図 JAI案 K返信 L一時返信 M済み Nメモ
  var colWidths = [70, 70, 35, 10, 100, 85, 85, 250, 110, 250, 250, 45, 45, 100];
  for (var w = 0; w < colWidths.length; w++) {
    sheet.setColumnWidth(w + 1, colWidths[w]);
  }
  sheet.hideColumns(DAILY_COL.USER_ID);
  sheet.setRowHeightsForced(2, dataRows, DAILY_ROW_HEIGHT);
  sheet.getRange(2, DAILY_COL.MESSAGE, dataRows, 4).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sheet.getRange(2, DAILY_COL.HUMAN_REPLY, dataRows, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

  applyDailySheetGrayOutRule_(sheet);

  var summary = '「' + sheetName + '」を修復しました。\n\n'
    + '・列幅: 全13列を統一\n'
    + '・userId→名前を解決: ' + fixedUserId + '件\n'
    + '・LINE名「トーク」をクリア: ' + fixedLink + '件\n'
    + '・LINE名を補完: ' + fixedLineName + '件\n'
    + '・LINE名リンク埋込: ' + richTextUpdates.length + '件\n'
    + '・行高さ: ' + DAILY_ROW_HEIGHT + 'px\n'
    + '・グレーアウト: 適用済み';
  Logger.log(summary);
  try { SpreadsheetApp.getActiveSpreadsheet().toast(summary, '修復完了', 10); } catch (_) {}
}

/**
 * 旧レイアウトのシートを新レイアウトに移行する
 * 現在は repairDailySheet に統合済み。こちらを実行すると repairDailySheet にリダイレクトする
 */
function migrateDailySheetLayout() {
  SpreadsheetApp.getUi().alert(
    'この関数は repairDailySheet に統合されました。\n'
    + 'repairDailySheet を実行してください。\n\n'
    + '※ ヘッダーが旧レイアウト（14列未満）の場合は、\n'
    + '   シートを削除して createDailySheet で再作成してください。'
  );
}

/**
 * 日別シートにM列（返信ずみ）チェック時のグレーアウトルールを適用する
 * - 既存のグレーアウトルール（K/L/M列の旧バージョン含む）をすべて除去してから再設定
 * - 範囲を1000行に設定し、追加行にも自動で効くようにする
 * - ルールの先頭に配置し、他のルールより優先させる
 * @param {Sheet} sheet - 日別シート
 */
function applyDailySheetGrayOutRule_(sheet) {
  var maxRows = Math.max(sheet.getMaxRows(), 1000);
  var fullRange = sheet.getRange(2, 1, maxRows - 1, DAILY_TOTAL_COLS);

  // 既存のグレーアウトルール（旧K/L/M列版）を除去
  var existingRules = sheet.getConditionalFormatRules();
  var cleanedRules = [];
  for (var i = 0; i < existingRules.length; i++) {
    try {
      var criteria = existingRules[i].getBooleanCondition().getCriteriaValues();
      var isOldGray = false;
      for (var c = 0; c < criteria.length; c++) {
        if (/=\$[K-O]2=TRUE/.test(criteria[c])) {
          isOldGray = true;
          break;
        }
      }
      if (!isOldGray) cleanedRules.push(existingRules[i]);
    } catch (_) {
      cleanedRules.push(existingRules[i]);
    }
  }

  // 一時返信チェック済み → 薄グレー（対応中だがまだ完了ではない）
  var tempReplyRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$L2=TRUE')
    .setBackground('#f0f0f0')
    .setFontColor('#888888')
    .setRanges([fullRange])
    .build();

  // 済みチェック済み → 濃グレー（完了）
  var grayRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$M2=TRUE')
    .setBackground('#d9d9d9')
    .setFontColor('#999999')
    .setRanges([fullRange])
    .build();

  cleanedRules.unshift(tempReplyRule);
  cleanedRules.unshift(grayRule);
  sheet.setConditionalFormatRules(cleanedRules);
}

// ===================================================================
// Webhookイベント診断ログ（postback等の調査用）
// ===================================================================

/**
 * テキストメッセージ以外のWebhookイベントを「Webhookログ」シートに記録する
 * カレンダー予約時のpostbackイベント等を調査するための診断機能
 * @param {Object} event - LINEイベントオブジェクト
 * @param {string} webhookPlan - プラン名
 */
/**
 * doPostに届く全リクエストの生データを「生Webhookログ」シートに記録する
 * LINE形式・LSTEP独自形式を問わず、署名検証より前に記録することで
 * 破棄されているデータを確実にキャプチャする
 */
function logRawWebhookPayload_(e) {
  try {
    var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    var params = '';
    try { params = e && e.parameter ? JSON.stringify(e.parameter) : '(なし)'; } catch (_) { params = '(取得不可)'; }
    var contentType = '';
    try { contentType = e && e.postData ? (e.postData.type || '') : '(なし)'; } catch (_) { contentType = '(取得不可)'; }
    var body = '';
    try { body = e && e.postData && e.postData.contents ? e.postData.contents.substring(0, 3000) : '(ボディなし)'; } catch (_) { body = '(取得不可)'; }
    var queryString = '';
    try { queryString = e && e.queryString ? e.queryString : ''; } catch (_) {}

    // userId / plan / displayName を抽出
    var extractedUid = '';
    var extractedPlan = '';
    var extractedDisplayName = '';
    try {
      var uidM = body.match(/"userId"\s*:\s*"(U[0-9a-f]{32})"/);
      if (uidM) extractedUid = uidM[1];
      if (e && e.parameter && e.parameter.plan) extractedPlan = e.parameter.plan;
    } catch (_) {}

    // LINE Profile APIでdisplayNameを取得
    try {
      if (extractedUid && extractedPlan) {
        var cfg = getConfig();
        var planKey = extractedPlan.toUpperCase();
        var token = (cfg.lineChannelAccessToken && cfg.lineChannelAccessToken[planKey]) || '';
        if (token) {
          var profile = getLineProfile(extractedUid, token);
          if (profile && profile.displayName) {
            extractedDisplayName = profile.displayName;
          }
        }
      }
    } catch (_) {}

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = '生Webhookログ';
    var logSheet = ss.getSheetByName(sheetName);
    if (!logSheet) {
      logSheet = ss.insertSheet(sheetName);
      var header = ['受信日時', 'URLパラメータ', 'queryString', 'Content-Type', 'POSTボディ（先頭3000文字）', 'userId', 'plan', 'LINE名'];
      logSheet.getRange(1, 1, 1, header.length).setValues([header]);
      logSheet.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#1a237e').setFontColor('#ffffff');
      logSheet.setFrozenRows(1);
      logSheet.setTabColor('#d50000');
      logSheet.setColumnWidth(1, 150);
      logSheet.setColumnWidth(2, 250);
      logSheet.setColumnWidth(3, 200);
      logSheet.setColumnWidth(4, 120);
      logSheet.setColumnWidth(5, 800);
      logSheet.setColumnWidth(6, 280);
      logSheet.setColumnWidth(7, 50);
      logSheet.setColumnWidth(8, 150);
    }

    logSheet.appendRow([now, params, queryString, contentType, body, extractedUid, extractedPlan, extractedDisplayName]);
  } catch (err) {
    Logger.log('生Webhookログ記録エラー（処理には影響なし）: ' + err.message);
  }
}

/**
 * 生WebhookログのH列（LINE名）が空の行を一括で埋める。
 * userId + plan からLINE Profile APIでdisplayNameを取得。
 * 手動実行用（メニューから呼び出す想定）。
 */
function backfillWebhookLogLineNames() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('生Webhookログ');
  if (!sheet) { Logger.log('生Webhookログシートが見つかりません'); return; }

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) { Logger.log('データなし'); return; }

  var data = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var config = getConfig();

  var profileCache = {};
  var updated = 0;
  var skipped = 0;
  var errors = 0;

  for (var i = 0; i < data.length; i++) {
    var uid = String(data[i][5]).trim();
    var plan = String(data[i][6]).trim().toUpperCase();
    var existing = String(data[i][7]).trim();

    if (existing || !uid || !uid.match(/^U[0-9a-f]{32}$/)) {
      skipped++;
      continue;
    }

    if (profileCache[uid]) {
      sheet.getRange(i + 2, 8).setValue(profileCache[uid]);
      updated++;
      continue;
    }

    var token = '';
    if (plan && config.lineChannelAccessToken[plan]) {
      token = config.lineChannelAccessToken[plan];
    } else {
      var plans = ['SPS', 'STD', 'ELT', 'PRM'];
      for (var p = 0; p < plans.length; p++) {
        if (config.lineChannelAccessToken[plans[p]]) {
          token = config.lineChannelAccessToken[plans[p]];
          break;
        }
      }
    }
    if (!token) { skipped++; continue; }

    try {
      var profile = getLineProfile(uid, token);
      if (profile && profile.displayName) {
        profileCache[uid] = profile.displayName;
        sheet.getRange(i + 2, 8).setValue(profile.displayName);
        updated++;
      } else {
        skipped++;
      }
    } catch (e) {
      errors++;
    }

    if ((updated + errors) % 30 === 0) Utilities.sleep(1000);
  }

  var msg = 'LINE名バックフィル完了: 更新' + updated + ' / スキップ' + skipped + ' / エラー' + errors + ' (全' + data.length + '行)';
  Logger.log(msg);
  SpreadsheetApp.getUi().alert(msg);
}

function logWebhookEvent_(event, webhookPlan) {
  try {
    var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    var userId = (event.source && event.source.userId) ? event.source.userId : '';
    var eventType = event.type || '';

    var detail = '';
    if (eventType === 'postback' && event.postback) {
      detail = event.postback.data || '';
      if (event.postback.params) {
        detail += ' | params: ' + JSON.stringify(event.postback.params);
      }
    } else {
      detail = JSON.stringify(event).substring(0, 1500);
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var logSheet = ss.getSheetByName('Webhookログ');
    if (!logSheet) {
      logSheet = ss.insertSheet('Webhookログ');
      var header = ['受信日時', 'プラン', 'イベントタイプ', 'userId', '詳細データ', '生データ（JSON）'];
      logSheet.getRange(1, 1, 1, header.length).setValues([header]);
      var headerRange = logSheet.getRange(1, 1, 1, header.length);
      headerRange.setFontWeight('bold');
      headerRange.setBackground('#333333');
      headerRange.setFontColor('#ffffff');
      logSheet.setFrozenRows(1);
      logSheet.setTabColor('#ff6d00');
      logSheet.setColumnWidth(1, 150);
      logSheet.setColumnWidth(2, 60);
      logSheet.setColumnWidth(3, 120);
      logSheet.setColumnWidth(4, 250);
      logSheet.setColumnWidth(5, 400);
      logSheet.setColumnWidth(6, 500);
    }

    var rawJson = JSON.stringify(event).substring(0, 2000);
    logSheet.appendRow([now, webhookPlan || '', eventType, userId, detail, rawJson]);

    Logger.log('Webhookイベントログ記録: type=' + eventType + ' userId=' + userId);
  } catch (e) {
    Logger.log('Webhookイベントログ記録エラー（処理には影響なし）: ' + e.message);
  }
}

// ===================================================================
// カレンダー予約 Webhook 受信
// ===================================================================

/**
 * LSTEPカレンダー予約Webhookを処理する
 * URL例: https://script.google.com/.../exec?type=calendar
 *
 * LSTEPから送られるJSONペイロードを解析し、カレンダー予約シートに記録する。
 * キー名はLSTEP側の設定に依存するため、複数パターンのキー名を探索する。
 *
 * @param {Object} e - doPostイベントオブジェクト
 * @returns {ContentService.TextOutput} JSONレスポンス
 */
function handleCalendarReservationWebhook(e) {
  try {
    var json = JSON.parse(e.postData.contents);
    Logger.log('カレンダー予約Webhook受信: ' + JSON.stringify(json).substring(0, 500));

    var eventName = extractField_(json, ['event_name', 'eventName', 'course_name', 'courseName',
                                          'menu_name', 'menuName', 'イベント名', 'コース名', 'メニュー名', 'title']);
    var reservationDate = extractField_(json, ['reservation_date', 'reservationDate', 'date', 'datetime',
                                                'booking_date', 'bookingDate', '予約日時', '予約日', 'start_time', 'startTime']);
    var lstepId = extractField_(json, ['id', 'lstep_id', 'lstepId', 'user_id', 'userId',
                                        'friend_id', 'friendId', 'ID', 'LSTEP登録ID', '登録ID']);
    var lineName = extractField_(json, ['display_name', 'displayName', 'line_name', 'lineName',
                                         'name', '表示名', 'LINE表示名', 'ユーザー名']);
    var memo = extractField_(json, ['memo', 'note', 'notes', 'comment', 'remarks', 'メモ', '備考']);

    var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');

    var rowData = new Array(RES_TOTAL_COLS);
    for (var i = 0; i < RES_TOTAL_COLS; i++) rowData[i] = '';

    rowData[RES_COL.RECEIVED_AT - 1] = now;
    rowData[RES_COL.EVENT_NAME - 1] = eventName || '';
    rowData[RES_COL.BOOKED_AT - 1] = reservationDate || '';
    rowData[RES_COL.LSTEP_ID - 1] = lstepId || '';
    rowData[RES_COL.LINE_NAME - 1] = lineName || '';
    rowData[RES_COL.MEMO - 1] = memo || '';
    rowData[RES_COL.SOURCE - 1] = 'Webhook';

    var sheet = getOrCreateReservationSheet_();
    sheet.appendRow(rowData);

    Logger.log('カレンダー予約を記録: ' + (lineName || lstepId || '不明') + ' / ' + (eventName || '不明'));

    return ContentService.createTextOutput(
      JSON.stringify({ status: 'ok' })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    Logger.log('カレンダー予約Webhookエラー: ' + err.message + '\nStack: ' + (err.stack || ''));

    // エラーでもペイロード全体を記録しておく（デバッグ用）
    try {
      var sheet = getOrCreateReservationSheet_();
      var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
      var rawData = e.postData ? e.postData.contents : '';
      sheet.appendRow([now, '【解析エラー】', '', '', '', rawData.substring(0, 1000), 'Webhook']);
    } catch (_) {}

    return ContentService.createTextOutput(
      JSON.stringify({ status: 'error', message: err.message })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * JSONオブジェクトから複数のキー名候補で値を探索する
 * ネストされたオブジェクト（1階層まで）も探索する
 * @param {Object} obj - JSONオブジェクト
 * @param {Array<string>} keys - キー名の候補リスト
 * @returns {string} 見つかった値（見つからなければ空文字）
 */
function extractField_(obj, keys) {
  if (!obj || typeof obj !== 'object') return '';

  for (var i = 0; i < keys.length; i++) {
    if (obj[keys[i]] !== undefined && obj[keys[i]] !== null && obj[keys[i]] !== '') {
      return String(obj[keys[i]]);
    }
  }

  // 1階層ネストも探索（例: { user: { id: 123 } }）
  var nestedKeys = Object.keys(obj);
  for (var n = 0; n < nestedKeys.length; n++) {
    var nested = obj[nestedKeys[n]];
    if (nested && typeof nested === 'object' && !Array.isArray(nested)) {
      for (var j = 0; j < keys.length; j++) {
        if (nested[keys[j]] !== undefined && nested[keys[j]] !== null && nested[keys[j]] !== '') {
          return String(nested[keys[j]]);
        }
      }
    }
  }

  return '';
}

/**
 * カレンダー予約シートを取得する（なければ自動作成）
 * @returns {Sheet} カレンダー予約シート
 */
function getOrCreateReservationSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAMES.CALENDAR_RESERVATION);
  if (sheet) return sheet;

  sheet = ss.insertSheet(SHEET_NAMES.CALENDAR_RESERVATION);
  var header = ['取得日時', 'イベント名', '予約日時', '面談日時', 'ステータス', 'キャンセル日時',
                'LINE表示名', 'LSTEP登録ID', '顧客名', 'プラン', '担当者', 'メモ', 'データソース'];
  sheet.getRange(1, 1, 1, header.length).setValues([header]);

  var headerRange = sheet.getRange(1, 1, 1, header.length);
  headerRange.setFontWeight('bold');

  headerRange.setBackground('#0d47a1');
  headerRange.setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  sheet.setTabColor('#0d47a1');

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 200);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(5, 150);
  sheet.setColumnWidth(6, 250);
  sheet.setColumnWidth(7, 100);

  Logger.log('カレンダー予約シートを自動作成しました');
  return sheet;
}

// ===================================================================
// カレンダー予約 CSV インポート
// ===================================================================

/**
 * LSTEPからエクスポートした予約CSVをカレンダー予約シートにインポートする
 * メニューから実行する
 */
function importReservationCSV() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // ---- Step 1: インポート元シートを選択 ----
  var allSheets = ss.getSheets();
  var knownSheets = {};
  var sheetNameValues = Object.keys(SHEET_NAMES).map(function(k) { return SHEET_NAMES[k]; });
  sheetNameValues.forEach(function(name) { knownSheets[name] = true; });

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
      + '1. LSTEPの予約管理から予約一覧をCSVエクスポート\n'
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

  // ---- Step 2: 確認 ----
  var confirm = ui.alert(
    'インポート確認',
    'シート「' + importSheetName + '」の予約データを\n'
    + '「' + SHEET_NAMES.CALENDAR_RESERVATION + '」にインポートします。\n\n'
    + '重複する予約（同一イベント名＋予約日時＋LSTEP ID）はスキップされます。\n\n'
    + 'よろしいですか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  // ---- Step 3: インポート実行 ----
  try {
    ss.toast('予約データのインポートを開始しています...', 'CSVインポート', -1);
    var result = executeReservationImport_(ss, importSheetName);

    ui.alert(
      'インポート完了\n\n'
      + '新規追加: ' + result.success + '件\n'
      + 'スキップ（重複）: ' + result.skipped + '件\n'
      + (result.errors.length > 0 ? '\nエラー:\n' + result.errors.slice(0, 10).join('\n') : '')
    );
  } catch (e) {
    ui.alert('インポートエラー:\n' + e.message);
  }
}

/**
 * 予約CSVインポートを実行する
 * @param {Spreadsheet} ss - スプレッドシート
 * @param {string} importSheetName - インポート元シート名
 * @returns {Object} { success, skipped, errors }
 */
function executeReservationImport_(ss, importSheetName) {
  var importSheet = ss.getSheetByName(importSheetName);
  if (!importSheet) throw new Error('シート「' + importSheetName + '」が見つかりません。');

  var lastRow = importSheet.getLastRow();
  var lastCol = importSheet.getLastColumn();
  if (lastRow < 2) throw new Error('データが不足しています（最低2行必要: ヘッダー + データ）。');

  // ヘッダー行を解析（1行目 or 2行目をヘッダーとして検出）
  var headerRowIdx = 1;
  var headers = importSheet.getRange(1, 1, 1, lastCol).getValues()[0];

  // 2行目がヘッダーの場合（LSTEPのCSVは2行ヘッダーの場合がある）
  if (lastRow >= 3) {
    var row2 = importSheet.getRange(2, 1, 1, lastCol).getValues()[0];
    var row2HasHeaders = false;
    for (var h = 0; h < row2.length; h++) {
      var val = row2[h].toString().trim();
      if (['ID', '表示名', '予約日時', 'イベント名', 'コース名', 'メニュー名'].indexOf(val) !== -1) {
        row2HasHeaders = true;
        break;
      }
    }
    if (row2HasHeaders) {
      headerRowIdx = 2;
      headers = row2;
    }
  }

  var colMap = buildReservationColumnMap_(headers);
  var dataStartRow = headerRowIdx + 1;
  if (dataStartRow > lastRow) throw new Error('データ行がありません。');

  var data = importSheet.getRange(dataStartRow, 1, lastRow - dataStartRow + 1, lastCol).getValues();

  // 既存データの重複チェック用セットを構築
  var destSheet = getOrCreateReservationSheet_();
  var existingKeys = buildExistingReservationKeys_(destSheet);

  var result = { success: 0, skipped: 0, errors: [] };
  var rowsToWrite = [];

  for (var i = 0; i < data.length; i++) {
    try {
      var row = data[i];
      var record = extractReservationRecord_(row, colMap);
      if (!record.eventName && !record.reservationDate) {
        result.skipped++;
        continue;
      }

      var dedupKey = (record.eventName || '') + '|' + (record.reservationDate || '') + '|' + (record.lstepId || '');
      if (existingKeys[dedupKey]) {
        result.skipped++;
        continue;
      }

      var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
      var newRow = new Array(RES_TOTAL_COLS);
      for (var c = 0; c < RES_TOTAL_COLS; c++) newRow[c] = '';

      newRow[RES_COL.RECEIVED_AT - 1] = now;
      newRow[RES_COL.EVENT_NAME - 1] = record.eventName || '';
      newRow[RES_COL.BOOKED_AT - 1] = record.reservationDate || '';
      newRow[RES_COL.LSTEP_ID - 1] = record.lstepId || '';
      newRow[RES_COL.LINE_NAME - 1] = record.lineName || '';
      newRow[RES_COL.MEMO - 1] = record.memo || '';
      newRow[RES_COL.SOURCE - 1] = 'CSVインポート';

      rowsToWrite.push(newRow);
      existingKeys[dedupKey] = true;
      result.success++;
    } catch (err) {
      result.errors.push('行' + (i + dataStartRow) + ': ' + err.message);
    }
  }

  if (rowsToWrite.length > 0) {
    var writeStartRow = destSheet.getLastRow() + 1;
    destSheet.getRange(writeStartRow, 1, rowsToWrite.length, RES_TOTAL_COLS).setValues(rowsToWrite);
    SpreadsheetApp.flush();
  }

  return result;
}

/**
 * ヘッダー行から予約CSVのカラムマッピングを構築する
 * @param {Array} headers - ヘッダー行の配列
 * @returns {Object} カラムインデックスのマップ
 */
function buildReservationColumnMap_(headers) {
  var map = {};
  for (var i = 0; i < headers.length; i++) {
    var h = headers[i].toString().trim();
    switch (h) {
      case 'イベント名':
      case 'コース名':
      case 'メニュー名':
      case '予約コース':
        map.eventName = i; break;
      case '予約日時':
      case '予約日':
      case '日時':
      case '開始日時':
        map.reservationDate = i; break;
      case 'ID':
      case 'LSTEP登録ID':
      case '登録ID':
      case 'ユーザーID':
        map.lstepId = i; break;
      case '表示名':
      case 'LINE表示名':
      case 'ユーザー名':
      case '名前':
      case '本名':
        map.lineName = i; break;
      case 'メモ':
      case '備考':
      case 'コメント':
        map.memo = i; break;
    }
  }
  return map;
}

/**
 * CSVの1行から予約レコードを抽出する
 * @param {Array} row - データ行
 * @param {Object} colMap - カラムマッピング
 * @returns {Object} 抽出されたレコード
 */
function extractReservationRecord_(row, colMap) {
  var get = function(key) {
    if (colMap[key] === undefined || row[colMap[key]] === undefined) return '';
    var val = row[colMap[key]];
    if (val instanceof Date && !isNaN(val.getTime())) {
      var y = val.getFullYear();
      var m = ('0' + (val.getMonth() + 1)).slice(-2);
      var d = ('0' + val.getDate()).slice(-2);
      var hh = ('0' + val.getHours()).slice(-2);
      var mm = ('0' + val.getMinutes()).slice(-2);
      return y + '/' + m + '/' + d + ' ' + hh + ':' + mm;
    }
    return val.toString().trim();
  };

  return {
    eventName: get('eventName'),
    reservationDate: get('reservationDate'),
    lstepId: get('lstepId'),
    lineName: get('lineName'),
    memo: get('memo')
  };
}

/**
 * 既存のカレンダー予約シートから重複チェック用のキーセットを構築する
 * @param {Sheet} sheet - カレンダー予約シート
 * @returns {Object} キーのセット（イベント名|予約日時|LSTEP ID → true）
 */
function buildExistingReservationKeys_(sheet) {
  var keys = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return keys;

  var data = sheet.getRange(2, 1, lastRow - 1, RES_TOTAL_COLS).getValues();
  for (var i = 0; i < data.length; i++) {
    var eventName = data[i][RES_COL.EVENT_NAME - 1] || '';
    var resDate = data[i][RES_COL.BOOKED_AT - 1] || '';
    var lstepId = data[i][RES_COL.LSTEP_ID - 1] || '';
    var key = eventName + '|' + resDate + '|' + lstepId;
    keys[key] = true;
  }
  return keys;
}

// ===================================================================
// Googleカレンダー予約データ取得
// ===================================================================

/**
 * このGASアカウントからアクセス可能なGoogleカレンダーの一覧を表示する
 * 正しいカレンダーIDを特定するための補助関数
 */
function listAccessibleCalendars() {
  var ui = SpreadsheetApp.getUi();
  try {
    var calList = Calendar.CalendarList.list({ maxResults: 250 });
    if (!calList.items || calList.items.length === 0) {
      ui.alert('アクセス可能なカレンダーが見つかりませんでした。');
      return;
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('カレンダー一覧');
    if (!sheet) {
      sheet = ss.insertSheet('カレンダー一覧');
    } else {
      sheet.clear();
    }

    var header = ['カレンダー名', 'カレンダーID', 'アクセス権限', '説明'];
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#1565c0').setFontColor('#fff');
    sheet.setFrozenRows(1);
    sheet.setTabColor('#1565c0');

    var rows = [];
    for (var i = 0; i < calList.items.length; i++) {
      var cal = calList.items[i];
      rows.push([
        cal.summary || '',
        cal.id || '',
        cal.accessRole || '',
        cal.description || ''
      ]);
    }

    sheet.getRange(2, 1, rows.length, header.length).setValues(rows);
    sheet.setColumnWidth(1, 250);
    sheet.setColumnWidth(2, 350);
    sheet.setColumnWidth(3, 120);
    sheet.setColumnWidth(4, 300);

    ui.alert('カレンダー一覧を出力しました！\n\n'
      + '「カレンダー一覧」シートに ' + rows.length + '件のカレンダーを出力しました。\n\n'
      + 'LSTEPと連携しているカレンダーの「カレンダーID」列の値を使って、\n'
      + '「Googleカレンダーのイベントデータを調査」を実行してください。');
  } catch (e) {
    ui.alert('カレンダー一覧の取得に失敗しました。\n\n'
      + 'エラー: ' + e.message + '\n\n'
      + 'GASの「サービス」にGoogle Calendar API（ID: Calendar）が\n'
      + '追加されているか確認してください。');
  }
}

/**
 * 直近のLSTEP連携イベントの全データをダンプする（調査用）
 * Calendar Advanced API を使用して拡張プロパティ等の全情報を取得する
 */
/**
 * 対象イベントのタイトルとdescriptionを一覧出力して、識別情報の有無を確認する
 */
function inspectEventDescriptions() {
  var settingsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SETTINGS);
  var calendarId = getSettingValue_(settingsSheet, 'CALENDAR_ID');
  if (!calendarId) {
    SpreadsheetApp.getUi().alert('設定シートにCALENDAR_IDがありません');
    return;
  }

  var now = new Date();
  var params = {
    maxResults: 250,
    singleEvents: true,
    timeMin: new Date(now.getTime() - 60 * 24 * 60 * 60 * 1000).toISOString(),
    timeMax: new Date(now.getTime() + 90 * 24 * 60 * 60 * 1000).toISOString(),
    orderBy: 'startTime'
  };

  var items = [];
  var pageToken = null;
  do {
    if (pageToken) params.pageToken = pageToken;
    var result = Calendar.Events.list(calendarId, params);
    if (result.items) {
      for (var i = 0; i < result.items.length; i++) items.push(result.items[i]);
    }
    pageToken = result.nextPageToken;
  } while (pageToken);

  var rows = [['タイトル', '説明(description)', 'creator', 'extendedProperties', '面談日時']];
  for (var i = 0; i < items.length; i++) {
    var ev = items[i];
    if (!isTargetReservationEvent_(ev)) continue;

    var creator = '';
    if (ev.creator) creator = (ev.creator.displayName || '') + ' <' + (ev.creator.email || '') + '>';
    var extProps = '';
    if (ev.extendedProperties) extProps = JSON.stringify(ev.extendedProperties);
    var startStr = '';
    if (ev.start) startStr = ev.start.dateTime || ev.start.date || '';

    rows.push([
      ev.summary || '',
      ev.description || '(なし)',
      creator,
      extProps,
      startStr
    ]);
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = 'イベント詳細調査';
  var sheet = ss.getSheetByName(sheetName);
  if (sheet) sheet.clear();
  else sheet = ss.insertSheet(sheetName);

  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#1565c0').setFontColor('#fff');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 300);
  sheet.setColumnWidth(2, 400);
  sheet.setColumnWidth(3, 200);
  sheet.setColumnWidth(4, 300);
  sheet.setColumnWidth(5, 180);

  SpreadsheetApp.getUi().alert('完了: ' + (rows.length - 1) + '件のイベントを出力しました。\n「イベント詳細調査」シートを確認してください。');
}

function inspectCalendarEvents() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.prompt(
    'Googleカレンダー調査',
    '連携しているGoogleカレンダーのカレンダーIDを入力してください。\n'
    + '（Googleカレンダー設定 → カレンダーの統合 → カレンダーID）\n\n'
    + '例: xxxx@group.calendar.google.com\n'
    + '※ メインカレンダーの場合はメールアドレス',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) return;
  var calendarId = response.getResponseText().trim();
  if (!calendarId) { ui.alert('カレンダーIDが入力されていません。'); return; }

  var now = new Date();
  var past = new Date(now.getTime() - 30 * 24 * 60 * 60 * 1000);
  var future = new Date(now.getTime() + 30 * 24 * 60 * 60 * 1000);

  var allItems = [];
  try {
    var pageToken = null;
    do {
      var params = {
        timeMin: past.toISOString(),
        timeMax: future.toISOString(),
        maxResults: 250,
        singleEvents: true,
        orderBy: 'startTime'
      };
      if (pageToken) params.pageToken = pageToken;

      var result = Calendar.Events.list(calendarId, params);
      if (result.items) {
        for (var i = 0; i < result.items.length; i++) {
          allItems.push(result.items[i]);
        }
      }
      pageToken = result.nextPageToken;
    } while (pageToken);
  } catch (e) {
    ui.alert('カレンダーの取得に失敗しました。\n\n'
      + 'エラー: ' + e.message + '\n\n'
      + '考えられる原因:\n'
      + '1. カレンダーIDが正しくない\n'
      + '2. このGoogleアカウントにカレンダーへのアクセス権がない\n'
      + '3. GASの「サービス」にGoogle Calendar APIが追加されていない\n\n'
      + '入力されたID: ' + calendarId);
    return;
  }

  var lstepItems = [];
  for (var j = 0; j < allItems.length; j++) {
    var item = allItems[j];
    var summary = item.summary || '';
    var desc = item.description || '';
    if (desc.indexOf('Lステップ') !== -1 || desc.indexOf('lステップ') !== -1
        || summary.indexOf('様') !== -1) {
      lstepItems.push(item);
    }
  }

  if (lstepItems.length === 0) {
    ui.alert('過去30日〜今後30日間にLSTEP連携イベントが見つかりませんでした。\n'
      + '全イベント数: ' + allItems.length + '\n\n'
      + 'イベントのタイトルに「様」または説明に「Lステップ」が含まれるものを\n'
      + '検索しましたが該当なしでした。');
    return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dumpSheet = ss.getSheetByName('カレンダー調査結果');
  if (!dumpSheet) {
    dumpSheet = ss.insertSheet('カレンダー調査結果');
  } else {
    dumpSheet.clear();
  }

  var header = ['タイトル', '開始日時', '終了日時', '説明（Description）',
                '作成者', 'ゲスト', 'ロケーション',
                '拡張プロパティ', 'イベントID', '全JSONデータ'];
  dumpSheet.getRange(1, 1, 1, header.length).setValues([header]);
  dumpSheet.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#1565c0').setFontColor('#fff');
  dumpSheet.setFrozenRows(1);
  dumpSheet.setTabColor('#1565c0');

  var rows = [];
  for (var k = 0; k < lstepItems.length && k < 50; k++) {
    var ev = lstepItems[k];

    var startStr = '';
    if (ev.start) {
      startStr = ev.start.dateTime || ev.start.date || '';
    }
    var endStr = '';
    if (ev.end) {
      endStr = ev.end.dateTime || ev.end.date || '';
    }
    try {
      if (startStr && startStr.indexOf('T') !== -1) {
        startStr = Utilities.formatDate(new Date(startStr), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      }
      if (endStr && endStr.indexOf('T') !== -1) {
        endStr = Utilities.formatDate(new Date(endStr), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      }
    } catch (_) {}

    var creatorStr = ev.creator ? (ev.creator.email || '') : '';
    var guestStr = '(なし)';
    if (ev.attendees && ev.attendees.length > 0) {
      var guestParts = [];
      for (var g = 0; g < ev.attendees.length; g++) {
        var att = ev.attendees[g];
        guestParts.push((att.email || '') + ' (' + (att.displayName || '') + ')');
      }
      guestStr = guestParts.join(', ');
    }

    var extProps = '(なし)';
    if (ev.extendedProperties) {
      extProps = JSON.stringify(ev.extendedProperties);
    }

    var fullJson = JSON.stringify(ev).substring(0, 4000);

    rows.push([
      ev.summary || '',
      startStr,
      endStr,
      ev.description || '',
      creatorStr,
      guestStr,
      ev.location || '(なし)',
      extProps,
      ev.id || '',
      fullJson
    ]);
  }

  if (rows.length > 0) {
    dumpSheet.getRange(2, 1, rows.length, header.length).setValues(rows);
  }

  dumpSheet.setColumnWidth(1, 280);
  dumpSheet.setColumnWidth(2, 140);
  dumpSheet.setColumnWidth(3, 140);
  dumpSheet.setColumnWidth(4, 350);
  dumpSheet.setColumnWidth(5, 200);
  dumpSheet.setColumnWidth(6, 250);
  dumpSheet.setColumnWidth(7, 150);
  dumpSheet.setColumnWidth(8, 400);
  dumpSheet.setColumnWidth(9, 200);
  dumpSheet.setColumnWidth(10, 800);

  ui.alert('調査完了！\n\n'
    + '「カレンダー調査結果」シートにLSTEP連携イベント ' + lstepItems.length + '件を出力しました。\n\n'
    + '特に「拡張プロパティ」列と「全JSONデータ」列を確認してください。\n'
    + 'LSTEPがLINE userIdや登録IDを埋め込んでいれば、\n'
    + '100%確実な照合が可能になります。');
}

// ===================================================================
// Googleカレンダー予約 自動取得（ポーリング）
// ===================================================================

/**
 * Googleカレンダーから新しいLSTEP予約イベントを取得してシートに記録する
 * 時間トリガーで15分間隔で実行する想定
 */
function pollCalendarReservations() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!settingsSheet) { Logger.log('設定シートが見つかりません'); return; }

  var calendarId = getSettingValue_(settingsSheet, 'CALENDAR_ID');
  if (!calendarId) {
    Logger.log('CALENDAR_IDが設定されていません。設定シートに追加してください。');
    return;
  }

  var lastCheck = getSettingValue_(settingsSheet, 'CALENDAR_LAST_CHECK');
  var now = new Date();
  var items = [];

  try {
    var params = {
      maxResults: 250,
      singleEvents: true
    };

    if (lastCheck) {
      params.updatedMin = new Date(lastCheck).toISOString();
      params.orderBy = 'updated';
    } else {
      params.timeMin = new Date(now.getTime() - 60 * 24 * 60 * 60 * 1000).toISOString();
      params.timeMax = new Date(now.getTime() + 90 * 24 * 60 * 60 * 1000).toISOString();
      params.orderBy = 'startTime';
    }

    var pageToken = null;
    do {
      if (pageToken) params.pageToken = pageToken;
      var result = Calendar.Events.list(calendarId, params);
      if (result.items) {
        for (var p = 0; p < result.items.length; p++) {
          items.push(result.items[p]);
        }
      }
      pageToken = result.nextPageToken;
    } while (pageToken);
  } catch (e) {
    Logger.log('カレンダー取得エラー: ' + e.message);
    return;
  }

  Logger.log('カレンダーから' + items.length + '件のイベントを取得');

  var resSheet = getOrCreateReservationSheet_();
  var existingKeys = buildExistingEventKeys_(resSheet);
  var masterData = loadNameMatchMaster_();
  var customerCache = loadCustomerDbCache_();
  var rowsToWrite = [];
  var nowStr = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');

  for (var i = 0; i < items.length; i++) {
    var ev = items[i];
    if (!isTargetReservationEvent_(ev)) continue;

    var resourceId = '';
    if (ev.extendedProperties && ev.extendedProperties.private) {
      resourceId = ev.extendedProperties.private.resource_id || '';
    }
    var eventId = ev.id || '';

    if (eventId && existingKeys['eid:' + eventId]) continue;

    var parsed = parseEventTitle_(ev.summary || '');

    var isCancelled = false;
    if (ev.extendedProperties && ev.extendedProperties.private
        && ev.extendedProperties.private.reservation_status === 'canceled') {
      isCancelled = true;
    }
    if (!isCancelled && (ev.summary || '').indexOf('キャンセル') !== -1) {
      isCancelled = true;
    }

    var cancelledAtStr = '';
    var statusStr = '予約済み';
    if (isCancelled) {
      if (ev.updated) {
        try {
          cancelledAtStr = Utilities.formatDate(new Date(ev.updated), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
        } catch (_) { cancelledAtStr = String(ev.updated); }
      }
      var startTime = ev.start ? (ev.start.dateTime || ev.start.date || '') : '';
      if (startTime && ev.updated && new Date(ev.updated) > new Date(startTime)) {
        statusStr = '無断キャンセル';
      } else {
        statusStr = 'キャンセル済み';
      }
    }

    var customer = resolveCustomer_(masterData, customerCache, parsed.lineName, parsed.planCode);

    var bookedAtStr = '';
    var createdRaw = ev.created || '';
    if (!createdRaw && ev.extendedProperties && ev.extendedProperties.private) {
      createdRaw = ev.extendedProperties.private.created || '';
    }
    if (createdRaw) {
      try {
        bookedAtStr = Utilities.formatDate(new Date(createdRaw), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
      } catch (_) { bookedAtStr = String(createdRaw); }
    }

    var sessionStr = '';
    var startRaw = '';
    if (ev.start) startRaw = ev.start.dateTime || ev.start.date || '';
    if (startRaw) {
      try {
        if (startRaw.indexOf('T') !== -1) sessionStr = Utilities.formatDate(new Date(startRaw), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
        else sessionStr = startRaw;
      } catch (_) { sessionStr = String(startRaw); }
    }

    var sourceLabel = 'Googleカレンダー';
    if (resourceId) sourceLabel += ' (rid:' + resourceId + ')';
    if (eventId) sourceLabel += ' (eid:' + eventId + ')';

    var memo = isCancelled ? '' : '';
    var row = [
      nowStr,                                // A: 取得日時
      ev.summary || '',                      // B: イベント名
      bookedAtStr,                           // C: 予約日時
      sessionStr,                            // D: 面談日時
      statusStr,                             // E: ステータス
      cancelledAtStr,                        // F: キャンセル日時
      parsed.lineName,                       // G: LINE表示名
      customer.registerId,                   // H: LSTEP登録ID
      customer.name,                         // I: 顧客名
      customer.plan,                         // J: プラン
      customer.staff,                        // K: 担当者
      customer.memo,                         // L: メモ
      sourceLabel                            // M: データソース
    ];

    rowsToWrite.push(row);
    if (eventId) existingKeys['eid:' + eventId] = true;
  }

  if (rowsToWrite.length > 0) {
    var lastRow = resSheet.getLastRow();
    resSheet.getRange(lastRow + 1, 1, rowsToWrite.length, RES_TOTAL_COLS).setValues(rowsToWrite);
    Logger.log('書き込み完了。先頭行の確認: ' + JSON.stringify(rowsToWrite[0]));
    if (rowsToWrite.length > 1) Logger.log('2行目の確認: ' + JSON.stringify(rowsToWrite[1]));
  }

  setSettingValue_(settingsSheet, 'CALENDAR_LAST_CHECK', now.toISOString());
  Logger.log('カレンダー予約取得完了: ' + rowsToWrite.length + '件追加（全' + items.length + '件チェック）');
}

/**
 * イベントタイトルを解析してLINE表示名・イベント名・プランコードを抽出する
 * タイトル例: "瞭太様 新入生1on1【プライム】"
 *            "[キャンセル済み]瞭太様 新入生1on1【プライム】 新入生1on1【プライム】"
 *            "中島(りゅう)様 ゴール設定 1on1"
 *            "【担当：中嶋】せきぐち　しゅんすけ様 ゴール設定 1on1"
 */
function parseEventTitle_(title) {
  var result = { lineName: '', eventName: '', planCode: '', memo: '' };
  if (!title) return result;

  var t = title.replace(/^\[キャンセル済み\]\s*/, '');
  t = t.replace(/【担当[：:].*?】\s*/g, '');

  var samaIdx = t.indexOf('様');
  if (samaIdx === -1) {
    result.eventName = t.trim();
    return result;
  }

  result.lineName = t.substring(0, samaIdx).trim();
  var rest = t.substring(samaIdx + 1).trim();

  var planMap = {
    'プライム': 'PRM', 'スタンダード': 'STD',
    'エリート': 'ELT', 'SPS': 'SPS',
    'PRM': 'PRM', 'STD': 'STD', 'ELT': 'ELT'
  };
  var planMatch = rest.match(/【(.+?)】/);
  if (planMatch) {
    var planText = planMatch[1];
    result.planCode = planMap[planText] || '';
    rest = rest.replace(/【.+?】/g, '').trim();
  }

  var parts = rest.split(/\s{2,}/);
  result.eventName = parts[0] || rest;

  return result;
}

/**
 * LINE表示名とプランコードで顧客DBを検索し、LSTEP登録IDを取得する
 * 複数ヒット時はコース名等で絞り込み、それでも確定できなければ要確認フラグを付ける
 */
/**
 * 名前照合マスタシートを読み込む
 * 返り値: { map: {LINE名→顧客情報}, pending: {LINE名→true}, sheet: Sheet }
 *   map: LSTEP IDが入力済みの確定エントリ
 *   pending: まだ未確認（LSTEP ID空欄）のLINE名セット
 */
function loadNameMatchMaster_() {
  var result = { map: {}, pending: {}, sheet: null };
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAMES.NAME_MATCH_MASTER);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAMES.NAME_MATCH_MASTER);
      var header = ['LINE表示名', 'LSTEP登録ID', '顧客名', 'プラン', '候補一覧', 'ステータス'];
      sheet.getRange(1, 1, 1, header.length).setValues([header]);
      sheet.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#ff6d00').setFontColor('#fff');
      sheet.setFrozenRows(1);
      sheet.setTabColor('#ff6d00');
      sheet.setColumnWidth(1, 200);
      sheet.setColumnWidth(2, 130);
      sheet.setColumnWidth(3, 150);
      sheet.setColumnWidth(4, 100);
      sheet.setColumnWidth(5, 350);
      sheet.setColumnWidth(6, 100);
    }
    result.sheet = sheet;

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return result;
    var data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    for (var i = 0; i < data.length; i++) {
      var lineName = String(data[i][0] || '').trim();
      var lstepId = String(data[i][1] || '').trim();
      if (!lineName) continue;
      if (lstepId) {
        result.map[lineName] = {
          registerId: lstepId,
          name: String(data[i][2] || '').trim(),
          plan: String(data[i][3] || '').trim(),
          staff: '',
          memo: ''
        };
      } else {
        result.pending[lineName] = true;
      }
    }
    Logger.log('名前照合マスタ: 確定' + Object.keys(result.map).length + '件, 未確認' + Object.keys(result.pending).length + '件');
  } catch (e) {
    Logger.log('名前照合マスタ読み込みエラー: ' + e.message);
  }
  return result;
}

/**
 * 名前照合マスタ → 顧客DBキャッシュの順で顧客を照合する
 * 要確認（同名複数）の場合、自動的に名前照合マスタに未確認エントリを追加する
 */
function resolveCustomer_(masterData, customerCache, lineName, planCode) {
  if (lineName && masterData.map[lineName]) {
    var matched = masterData.map[lineName];
    if (!matched.name || !matched.plan) {
      for (var i = 0; i < customerCache.length; i++) {
        if (customerCache[i].registerId === matched.registerId) {
          if (!matched.name) matched.name = customerCache[i].name;
          if (!matched.plan) matched.plan = customerCache[i].plan;
          matched.staff = customerCache[i].staff;
          break;
        }
      }
    }
    return matched;
  }

  var result = matchCustomerFromCache_(customerCache, lineName, planCode);

  if (result.memo && result.memo.indexOf('要確認') !== -1
      && lineName && !masterData.pending[lineName] && masterData.sheet) {
    try {
      masterData.sheet.appendRow([
        lineName, '', '', planCode || '', result.memo.replace('要確認（同名', '候補（同名'), '未確認'
      ]);
      masterData.pending[lineName] = true;
    } catch (_) {}
  }

  return result;
}

/**
 * 全プランの顧客DBを一括で読み込んでキャッシュ用配列を返す
 * pollCalendarReservations から1回だけ呼び出して使い回す
 */
function loadCustomerDbCache_() {
  var cache = [];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var allPlans = Object.keys(PLAN_SHEET_MAP);
  for (var p = 0; p < allPlans.length; p++) {
    var plan = allPlans[p];
    var dbSheetName = PLAN_SHEET_MAP[plan];
    if (!dbSheetName) continue;
    try {
      var sheet = ss.getSheetByName(dbSheetName);
      if (!sheet) continue;
      var lastRow = sheet.getLastRow();
      if (lastRow < 2) continue;
      var data = sheet.getRange(2, 1, lastRow - 1, DB_TOTAL_COLS).getValues();
      for (var i = 0; i < data.length; i++) {
        cache.push({
          lineName: String(data[i][DB_COL.LINE_NAME - 1] || '').trim(),
          registerId: String(data[i][DB_COL.REGISTER_ID - 1] || ''),
          name: String(data[i][DB_COL.NAME - 1] || ''),
          plan: plan,
          staff: String(data[i][DB_COL.STAFF - 1] || ''),
          course: String(data[i][DB_COL.COURSE - 1] || '')
        });
      }
    } catch (e) {
      Logger.log('顧客DB読み込みエラー（' + dbSheetName + '）: ' + e.message);
    }
  }
  Logger.log('顧客DBキャッシュ: ' + cache.length + '件読み込み');
  return cache;
}

/**
 * キャッシュ済みの顧客DBからLINE表示名で照合する
 */
function matchCustomerFromCache_(customerCache, lineName, planCode) {
  var noMatch = { registerId: '', name: '', plan: planCode || '', staff: '', memo: '顧客DB未登録' };
  if (!lineName) return noMatch;

  var candidates = [];
  for (var i = 0; i < customerCache.length; i++) {
    var c = customerCache[i];
    if (c.lineName === lineName) {
      if (!planCode || c.plan === planCode) {
        candidates.push(c);
      }
    }
  }
  if (candidates.length === 0 && planCode) {
    for (var i = 0; i < customerCache.length; i++) {
      if (customerCache[i].lineName === lineName) {
        candidates.push(customerCache[i]);
      }
    }
  }

  if (candidates.length === 0) return noMatch;
  if (candidates.length === 1) {
    return { registerId: candidates[0].registerId, name: candidates[0].name,
             plan: candidates[0].plan, staff: candidates[0].staff, memo: '' };
  }

  var ids = [];
  for (var j = 0; j < candidates.length; j++) {
    ids.push(candidates[j].registerId + '(' + candidates[j].plan + ')');
  }
  return {
    registerId: '',
    name: candidates[0].name,
    plan: planCode || '',
    staff: '',
    memo: '要確認（同名' + candidates.length + '名）: ' + ids.join(', ')
  };
}

function matchCustomerFromCalendar_(lineName, planCode) {
  var cache = loadCustomerDbCache_();
  return matchCustomerFromCache_(cache, lineName, planCode);
}

/**
 * カレンダーイベントが転記対象かどうか判定する
 * LSTEP連携イベント、またはゴール設定・面談・オンボーディング関連のイベントが対象
 */
function isTargetReservationEvent_(ev) {
  var summary = ev.summary || '';

  var excludeKeywords = ['面談枠調整'];
  for (var e = 0; e < excludeKeywords.length; e++) {
    if (summary.indexOf(excludeKeywords[e]) !== -1) return false;
  }

  if (ev.extendedProperties && ev.extendedProperties.private
      && ev.extendedProperties.private.resource_id) {
    return true;
  }
  var desc = ev.description || '';
  if (desc.indexOf('Lステップ') !== -1) return true;
  if (summary.indexOf('様') !== -1) return true;

  var keywords = ['ゴール設定', '1on1', '1-1', '面談', 'オンボーディング', '新入生'];
  for (var i = 0; i < keywords.length; i++) {
    if (summary.indexOf(keywords[i]) !== -1) return true;
  }
  return false;
}

/**
 * 既に記録済みのイベントIDとresource_idのセットを構築する（重複排除用）
 */
function buildExistingEventKeys_(sheet) {
  var keys = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return keys;
  var sourceCol = sheet.getRange(2, RES_COL.SOURCE, lastRow - 1, 1).getValues();
  for (var i = 0; i < sourceCol.length; i++) {
    var src = String(sourceCol[i][0]);
    var ridMatch = src.match(/rid:(\d+)/);
    if (ridMatch) keys['rid:' + ridMatch[1]] = true;
    var eidMatch = src.match(/eid:([^\s\)]+)/);
    if (eidMatch) keys['eid:' + eidMatch[1]] = true;
  }
  return keys;
}

function getSettingValue_(sheet, key) {
  var data = sheet.getDataRange().getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) return String(data[i][1] || '').trim();
  }
  return '';
}

function setSettingValue_(sheet, key, value) {
  var data = sheet.getDataRange().getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  var newRow = sheet.getLastRow() + 1;
  sheet.getRange(newRow, 1, 1, 2).setValues([[key, value]]);
}

/**
 * カレンダー予約ポーリングの15分トリガーを設定する
 */
function setupCalendarPollingTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'pollCalendarReservations') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('pollCalendarReservations')
    .timeBased()
    .everyMinutes(15)
    .create();
  SpreadsheetApp.getUi().alert(
    'カレンダー予約ポーリングを設定しました！\n\n'
    + '15分間隔でGoogleカレンダーの新規予約を自動取得します。\n\n'
    + '【事前設定が必要です】\n'
    + '設定シートに以下を追加してください:\n'
    + '  CALENDAR_ID = （カレンダーIDをここに入力）');
}

/**
 * カレンダー予約ポーリングのトリガーを停止する
 */
function stopCalendarPollingTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  var count = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'pollCalendarReservations') {
      ScriptApp.deleteTrigger(triggers[i]);
      count++;
    }
  }
  SpreadsheetApp.getUi().alert('カレンダーポーリングを停止しました。（' + count + '件のトリガーを削除）');
}

/**
 * 手動でカレンダー予約を今すぐ取得する（テスト用）
 */
function runCalendarPollingNow() {
  pollCalendarReservations();
  SpreadsheetApp.getUi().alert('カレンダー予約の取得を実行しました。\n「カレンダー予約」シートを確認してください。');
}

/**
 * カレンダー予約取得の診断を実行し、各段階の結果を「診断ログ」シートに出力する
 */
function runCalendarPollingDiagnostic() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  var log = [];

  log.push(['診断日時', Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss')]);
  log.push([]);

  if (!settingsSheet) {
    log.push(['エラー', '設定シートが見つかりません']);
    writeDiagnosticLog_(ss, log);
    SpreadsheetApp.getUi().alert('診断完了。エラー: 設定シートが見つかりません');
    return;
  }

  var calendarId = getSettingValue_(settingsSheet, 'CALENDAR_ID');
  log.push(['CALENDAR_ID', calendarId || '(未設定)']);
  log.push(['CALENDAR_ID長さ', (calendarId || '').length]);
  log.push(['CALENDAR_LAST_CHECK', getSettingValue_(settingsSheet, 'CALENDAR_LAST_CHECK') || '(なし=初回取得モード)']);
  log.push([]);

  if (!calendarId) {
    log.push(['エラー', 'CALENDAR_IDが設定されていません。設定シートに追加してください。']);
    writeDiagnosticLog_(ss, log);
    SpreadsheetApp.getUi().alert('診断完了。CALENDAR_IDが未設定です。');
    return;
  }

  var now = new Date();
  var params = {
    timeMin: new Date(now.getTime() - 60 * 24 * 60 * 60 * 1000).toISOString(),
    timeMax: new Date(now.getTime() + 90 * 24 * 60 * 60 * 1000).toISOString(),
    maxResults: 250,
    singleEvents: true,
    orderBy: 'startTime'
  };

  var items = [];
  var apiError = '';
  try {
    var result = Calendar.Events.list(calendarId, params);
    items = result.items || [];
  } catch (e) {
    apiError = e.message;
  }

  log.push(['API呼び出し', apiError || '成功']);
  log.push(['取得イベント数', items.length]);
  log.push([]);

  if (apiError) {
    log.push(['エラー詳細', apiError]);
    log.push(['考えられる原因', '1.カレンダーIDが誤り 2.このアカウントにアクセス権がない 3.Google Calendar APIが未有効']);
    writeDiagnosticLog_(ss, log);
    SpreadsheetApp.getUi().alert('診断完了。APIエラー: ' + apiError);
    return;
  }

  var lstepCount = 0;
  var sampleRows = [['タイトル', '説明(先頭80文字)', 'isLstepEvent', 'lineName', 'eventName', 'planCode']];
  for (var i = 0; i < Math.min(items.length, 20); i++) {
    var ev = items[i];
    var isLstep = isTargetReservationEvent_(ev);
    if (isLstep) lstepCount++;
    var parsed = parseEventTitle_(ev.summary || '');
    sampleRows.push([
      (ev.summary || '').substring(0, 60),
      (ev.description || '').substring(0, 80),
      isLstep ? '○' : '×',
      parsed.lineName,
      parsed.eventName,
      parsed.planCode
    ]);
  }

  log.push(['LSTEPイベント判定通過数', lstepCount + ' / ' + items.length]);
  log.push([]);
  log.push(['--- 先頭20件のサンプル ---', '']);

  writeDiagnosticLog_(ss, log, sampleRows);

  var msg = '診断完了。\n\n'
    + '取得イベント数: ' + items.length + '\n'
    + 'LSTEP判定通過: ' + lstepCount + '件\n\n'
    + '「診断ログ」シートで詳細を確認してください。';
  if (items.length === 0) {
    msg += '\n\n※0件の場合: カレンダーIDが誤っているか、このアカウントにアクセス権がありません。\n「カレンダー一覧を表示」で正しいIDを確認してください。';
  } else if (lstepCount === 0) {
    msg += '\n\n※イベントはあるがLSTEP判定0件: 説明に「Lステップ」またはタイトルに「様」が含まれるイベントがありません。';
  }
  SpreadsheetApp.getUi().alert(msg);
}

function writeDiagnosticLog_(ss, log, sampleRows) {
  var sheet = ss.getSheetByName('診断ログ');
  if (!sheet) sheet = ss.insertSheet('診断ログ');
  sheet.clear();

  for (var i = 0; i < log.length; i++) {
    while (log[i].length < 2) log[i].push('');
  }
  sheet.getRange(1, 1, log.length, 2).setValues(log);

  if (sampleRows && sampleRows.length > 0) {
    var cols = sampleRows[0].length;
    var startRow = log.length + 2;
    sheet.getRange(startRow, 1, sampleRows.length, cols).setValues(sampleRows);
    sheet.getRange(startRow, 1, 1, cols).setFontWeight('bold');
  }
  sheet.setTabColor('#ff9800');
}

/**
 * Webhookから検出したグループIDを設定シートに自動保存する
 * CANCEL_NOTIFY_GROUP_ID が空の場合のみ書き込む
 */
function saveDetectedGroupId_(groupId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!settingsSheet) return;

  var data = settingsSheet.getDataRange().getValues();
  var foundRow = -1;
  var currentValue = '';

  for (var i = 0; i < data.length; i++) {
    if (data[i][0] === 'CANCEL_NOTIFY_GROUP_ID') {
      foundRow = i + 1;
      currentValue = (data[i][1] || '').toString().trim();
      break;
    }
  }

  if (foundRow > 0 && currentValue) return;

  if (foundRow > 0) {
    settingsSheet.getRange(foundRow, 2).setValue(groupId);
  } else {
    settingsSheet.appendRow(['CANCEL_NOTIFY_GROUP_ID', groupId]);
  }

  Logger.log('グループID自動検出・保存: ' + groupId);
}

// ===================================================================
// ダッシュボード
// ===================================================================

function updateDashboard() {
  updateDashboardForDates_(false);
}

function updateDashboardAuto_() {
  updateDashboardForDates_(true);
}

function updateDashboardForDates_(silent) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var now = new Date();
  var todayName = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd');

  // 当日20:00のカットオフ時刻
  var todayCutoff = new Date(now);
  todayCutoff.setHours(20, 0, 0, 0);

  // 過去3日分の日別シートを収集
  var allData = [];
  var sheetDates = [];
  for (var d = 0; d < 3; d++) {
    var dt = new Date(now);
    dt.setDate(dt.getDate() - d);
    var dtName = Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyy/MM/dd');
    var dtSheet = ss.getSheetByName(dtName);
    if (dtSheet && dtSheet.getLastRow() >= 2) {
      var dtData = dtSheet.getRange(2, 1, dtSheet.getLastRow() - 1, DAILY_TOTAL_COLS).getValues();
      for (var r = 0; r < dtData.length; r++) {
        dtData[r].push(dtName);
        dtData[r].push(r + 2);
      }
      allData = allData.concat(dtData);
      sheetDates.push(dtName);
    }
  }

  if (allData.length === 0) {
    if (!silent) SpreadsheetApp.getUi().alert('日別シートが見つかりません。');
    return;
  }

  // 当日シートで顧客ごとの最初の未返信メッセージ時刻を取得（20時カットオフ判定用）
  var customerFirstUnreplied = {};
  for (var p = 0; p < allData.length; p++) {
    var pSheetDate = allData[p][DAILY_TOTAL_COLS] || '';
    if (pSheetDate !== todayName) continue;

    var pReplied = allData[p][DAILY_COL.REPLIED - 1] === true;
    if (pReplied) continue;

    var pUid = String(allData[p][DAILY_COL.USER_ID - 1]).trim();
    var pName = String(allData[p][DAILY_COL.NAME - 1]).trim();
    var pPlan = String(allData[p][DAILY_COL.PLAN - 1]).trim();
    var pKey = (pUid || pName) + '|' + pPlan;
    var pTs = allData[p][DAILY_COL.TIMESTAMP - 1];

    if (pTs) {
      var pTime = pTs instanceof Date ? pTs : new Date(pTs);
      if (!isNaN(pTime.getTime())) {
        if (!customerFirstUnreplied[pKey] || pTime < customerFirstUnreplied[pKey]) {
          customerFirstUnreplied[pKey] = pTime;
        }
      }
    }
  }

  var data = allData;

  // 集計
  var stats = {
    total: 0, replied: 0, unreplied: 0, unrepliedAfterHours: 0,
    byPlan: {}, byStaff: {}, byHandoff: {},
    urgent: 0, cancel: 0, overdue: [],
    categories: {}, carryOver: 0
  };

  for (var i = 0; i < data.length; i++) {
    var msg = String(data[i][DAILY_COL.MESSAGE - 1] || '').trim();
    if (!msg) continue;

    stats.total++;
    var isReplied = data[i][DAILY_COL.REPLIED - 1] === true;
    var sheetDate = data[i][DAILY_TOTAL_COLS] || '';
    var rowInSheet = data[i][DAILY_TOTAL_COLS + 1] || '';

    // 未返信の20時カットオフ判定（当日分のみ適用）
    var isAfterHours = false;
    if (!isReplied && sheetDate === todayName) {
      var uid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
      var custName = String(data[i][DAILY_COL.NAME - 1]).trim();
      var custPlan = String(data[i][DAILY_COL.PLAN - 1]).trim();
      var custKey = (uid || custName) + '|' + custPlan;
      var custNotes = String(data[i][DAILY_COL.NOTES - 1]).trim();
      var isCarryOverItem = custNotes.indexOf('[引継]') >= 0 || custNotes.indexOf('前日引継') >= 0;

      if (!isCarryOverItem && customerFirstUnreplied[custKey] && customerFirstUnreplied[custKey] >= todayCutoff) {
        isAfterHours = true;
      }
    }

    if (isReplied) {
      stats.replied++;
    } else if (isAfterHours) {
      stats.unrepliedAfterHours++;
    } else {
      stats.unreplied++;
    }

    var plan = String(data[i][DAILY_COL.PLAN - 1]).trim() || '不明';
    var staff = String(data[i][DAILY_COL.STAFF - 1]).trim() || '未割当';
    var handoff = String(data[i][DAILY_COL.HANDOFF - 1]).trim();
    var intent = String(data[i][DAILY_COL.INTENT - 1]).trim();
    var notes = String(data[i][DAILY_COL.NOTES - 1]).trim();
    var name = String(data[i][DAILY_COL.NAME - 1]).trim();
    var ts = data[i][DAILY_COL.TIMESTAMP - 1];

    // プラン別
    if (!stats.byPlan[plan]) stats.byPlan[plan] = { total: 0, replied: 0, unreplied: 0 };
    stats.byPlan[plan].total++;
    if (isReplied) stats.byPlan[plan].replied++;
    else if (!isAfterHours) stats.byPlan[plan].unreplied++;

    // 担当者別
    if (!stats.byStaff[staff]) stats.byStaff[staff] = { total: 0, replied: 0, unreplied: 0 };
    stats.byStaff[staff].total++;
    if (isReplied) stats.byStaff[staff].replied++;
    else if (!isAfterHours) stats.byStaff[staff].unreplied++;

    // 引き継ぎ者別
    if (handoff) {
      if (!stats.byHandoff[handoff]) stats.byHandoff[handoff] = { total: 0, unreplied: 0 };
      stats.byHandoff[handoff].total++;
      if (!isReplied && !isAfterHours) stats.byHandoff[handoff].unreplied++;
    }

    // 緊急・解約
    if (intent.indexOf('🔴') >= 0) stats.urgent++;
    if (/解約|退会|返金/.test(msg) || /解約|退会/.test(intent)) stats.cancel++;

    // 引継
    if (notes.indexOf('[引継]') >= 0 || notes.indexOf('前日引継') >= 0) stats.carryOver++;

    // 未返信で2時間以上経過（時間外は除外）
    if (!isReplied && !isAfterHours && ts) {
      var msgTime = ts instanceof Date ? ts : new Date(ts);
      if (!isNaN(msgTime.getTime()) && now.getTime() - msgTime.getTime() > 7200000) {
        stats.overdue.push({ name: name, plan: plan, date: sheetDate, row: rowInSheet });
      }
    }
  }

  // ダッシュボードシート作成・更新
  var dashName = 'ダッシュボード';
  var dash = ss.getSheetByName(dashName);
  if (!dash) {
    dash = ss.insertSheet(dashName, 0);
    dash.setTabColor('#ff6d00');
  }
  dash.clear();

  var rows = [];
  var r = 1;

  // ヘッダー
  dash.getRange(r, 1).setValue('📊 サポートLINE ダッシュボード');
  dash.getRange(r, 1).setFontSize(14).setFontWeight('bold');
  dash.getRange(r, 3, 1, 2).setValues([['対象: ' + sheetDates.join(', '), '更新: ' + Utilities.formatDate(now, 'Asia/Tokyo', 'HH:mm')]]);
  r += 2;

  // サマリー
  dash.getRange(r, 1, 1, 4).setValues([['📋 本日のサマリー', '', '', '']]);
  dash.getRange(r, 1).setFontSize(12).setFontWeight('bold').setBackground('#e3f2fd');
  dash.getRange(r, 1, 1, 4).setBackground('#e3f2fd');
  r++;
  dash.getRange(r, 1, 5, 2).setValues([
    ['総受信数', stats.total],
    ['返信済み', stats.replied],
    ['未返信（対応要）', stats.unreplied],
    ['時間外受信（20時〜）', stats.unrepliedAfterHours],
    ['引継', stats.carryOver]
  ]);
  dash.getRange(r + 2, 2).setFontWeight('bold').setFontColor(stats.unreplied > 0 ? '#d32f2f' : '#2e7d32');
  if (stats.unrepliedAfterHours > 0) {
    dash.getRange(r + 3, 2).setFontColor('#757575');
  }
  r += 6;

  // 緊急対応
  dash.getRange(r, 1, 1, 4).setValues([['🚨 緊急対応', '', '', '']]);
  dash.getRange(r, 1).setFontSize(12).setFontWeight('bold').setBackground('#fce4ec');
  dash.getRange(r, 1, 1, 4).setBackground('#fce4ec');
  r++;
  dash.getRange(r, 1, 3, 2).setValues([
    ['解約・退会関連', stats.cancel],
    ['緊急度「高」', stats.urgent],
    ['2時間以上未返信', stats.overdue.length]
  ]);
  if (stats.overdue.length > 0) {
    r += 3;
    dash.getRange(r, 1).setValue('⚠️ 2時間以上未返信の顧客:').setFontWeight('bold');
    r++;
    for (var od = 0; od < Math.min(stats.overdue.length, 20); od++) {
      dash.getRange(r, 1, 1, 4).setValues([[
        stats.overdue[od].name, stats.overdue[od].plan, stats.overdue[od].date, '行' + stats.overdue[od].row
      ]]);
      dash.getRange(r, 1, 1, 4).setBackground('#fff3e0');
      r++;
    }
  } else {
    r += 3;
  }
  r++;

  // プラン別
  dash.getRange(r, 1, 1, 4).setValues([['📦 プラン別', '', '', '']]);
  dash.getRange(r, 1).setFontSize(12).setFontWeight('bold').setBackground('#e8f5e9');
  dash.getRange(r, 1, 1, 4).setBackground('#e8f5e9');
  r++;
  dash.getRange(r, 1, 1, 4).setValues([['プラン', '総数', '返信済', '未返信']]).setFontWeight('bold');
  r++;
  var planOrder = ['PRM', 'ELT', 'STD', 'SPS'];
  for (var p = 0; p < planOrder.length; p++) {
    var ps = stats.byPlan[planOrder[p]];
    if (ps) {
      dash.getRange(r, 1, 1, 4).setValues([[planOrder[p], ps.total, ps.replied, ps.unreplied]]);
      if (ps.unreplied > 0) dash.getRange(r, 4).setFontColor('#d32f2f').setFontWeight('bold');
      r++;
    }
  }
  r++;

  // 担当者別
  dash.getRange(r, 1, 1, 4).setValues([['👤 担当者別', '', '', '']]);
  dash.getRange(r, 1).setFontSize(12).setFontWeight('bold').setBackground('#f3e5f5');
  dash.getRange(r, 1, 1, 4).setBackground('#f3e5f5');
  r++;
  dash.getRange(r, 1, 1, 4).setValues([['担当者', '総数', '返信済', '未返信']]).setFontWeight('bold');
  r++;
  for (var staffKey in stats.byStaff) {
    var ss2 = stats.byStaff[staffKey];
    dash.getRange(r, 1, 1, 4).setValues([[staffKey, ss2.total, ss2.replied, ss2.unreplied]]);
    if (ss2.unreplied > 0) dash.getRange(r, 4).setFontColor('#d32f2f').setFontWeight('bold');
    r++;
  }
  r++;

  // 引き継ぎ者別
  if (Object.keys(stats.byHandoff).length > 0) {
    dash.getRange(r, 1, 1, 4).setValues([['🔀 引き継ぎ者別', '', '', '']]);
    dash.getRange(r, 1).setFontSize(12).setFontWeight('bold').setBackground('#fff3e0');
    dash.getRange(r, 1, 1, 4).setBackground('#fff3e0');
    r++;
    dash.getRange(r, 1, 1, 3).setValues([['引き継ぎ者', '総数', '未返信']]).setFontWeight('bold');
    r++;
    for (var hk in stats.byHandoff) {
      var hv = stats.byHandoff[hk];
      dash.getRange(r, 1, 1, 3).setValues([[hk, hv.total, hv.unreplied]]);
      if (hv.unreplied > 0) dash.getRange(r, 3).setFontColor('#d32f2f').setFontWeight('bold');
      r++;
    }
  }

  // 列幅設定
  dash.setColumnWidth(1, 200);
  dash.setColumnWidth(2, 80);
  dash.setColumnWidth(3, 80);
  dash.setColumnWidth(4, 80);

  if (!silent) {
    SpreadsheetApp.getActiveSpreadsheet().toast('ダッシュボードを更新しました', '完了', 3);
  }
}

// ===================================================================
// ダッシュボード自動更新トリガー
// ===================================================================

function startDashboardAutoRefresh() {
  stopDashboardAutoRefresh();
  ScriptApp.newTrigger('updateDashboardAuto_')
    .timeBased()
    .everyMinutes(5)
    .create();
  SpreadsheetApp.getUi().alert(
    'ダッシュボードの自動更新を開始しました。\n5分ごとに自動更新されます。\n\n'
    + '停止するには「ダッシュボード自動更新を停止」を実行してください。'
  );
}

function stopDashboardAutoRefresh() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'updateDashboardAuto_') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  if (removed > 0) {
    SpreadsheetApp.getActiveSpreadsheet().toast('ダッシュボード自動更新を停止しました', '完了', 3);
  }
}

/**
 * ダッシュボード自動更新トリガーが存在しなければ自動作成する
 * morningSetup から呼ばれ、トリガーが消えていた場合に復元する
 */
function ensureDashboardAutoRefresh_() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'updateDashboardAuto_') {
      return;
    }
  }
  ScriptApp.newTrigger('updateDashboardAuto_')
    .timeBased()
    .everyMinutes(5)
    .create();
  Logger.log('ダッシュボード自動更新トリガーを復元しました');
}

// ===================================================================
// 使い方シート
// ===================================================================

/**
 * サポートLINE操作ガイドシートを作成する
 * 上から読んでいけば一通りの操作がわかるストーリー形式
 */
function createHelpSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var helpName = '📖 使い方ガイド';
  var existing = ss.getSheetByName(helpName);
  if (existing) {
    ss.deleteSheet(existing);
  }

  var sheet = ss.insertSheet(helpName, 0);
  sheet.setTabColor('#1565c0');

  var W = 2;

  var sec = function(r, title, bg) {
    sheet.getRange(r, 1, 1, W).merge().setValue(title)
      .setFontSize(14).setFontWeight('bold').setFontColor('#ffffff').setBackground(bg)
      .setVerticalAlignment('middle');
    sheet.setRowHeight(r, 36);
  };

  var sub = function(r, title, bg) {
    sheet.getRange(r, 1, 1, W).merge().setValue(title)
      .setFontSize(11).setFontWeight('bold').setBackground(bg);
    sheet.setRowHeight(r, 28);
  };

  var txt = function(r, text) {
    sheet.getRange(r, 1, 1, W).merge().setValue(text).setWrap(true)
      .setVerticalAlignment('top');
  };

  var pair = function(r, label, desc) {
    sheet.getRange(r, 1).setValue(label).setFontWeight('bold');
    sheet.getRange(r, 2).setValue(desc).setWrap(true);
  };

  var r = 1;

  // =========== タイトル ===========
  sheet.getRange(r, 1, 1, W).merge()
    .setValue('サポートLINE 返信シート ─ 操作ガイド')
    .setFontSize(18).setFontWeight('bold').setFontColor('#1565c0')
    .setBackground('#e3f2fd');
  sheet.setRowHeight(r, 50);
  r++;
  txt(r, 'このシートを上から順に読めば、日々のサポート対応の流れがわかります。\n困ったときはここに戻ってきてください。');
  sheet.setRowHeight(r, 40);
  r += 2;

  // =========== STEP 1: 朝の準備 ===========
  sec(r, 'STEP 1 ─ 朝いちばんにやること', '#1565c0'); r++;
  txt(r, 'メニューバー →「⚡ サポート」→「☀️ 朝の準備」をクリック。これだけでOK。'); r++;
  r++;
  sub(r, '「朝の準備」が自動でやってくれること：', '#e3f2fd'); r++;
  pair(r, '① シート作成', '今日の日付（例: 2026/04/10）のシートを自動作成'); r++;
  pair(r, '② 未返信の引継', '昨日までの未返信メッセージを今日のシートにコピー'); r++;
  pair(r, '③ AI回答生成', '未返信のメッセージにAIが回答案を自動作成'); r++;
  pair(r, '④ ダッシュボード', '対応状況のダッシュボードを更新'); r++;
  r++;
  txt(r, '💡 シートが既にある場合は、新着メッセージの同期だけ行います。\n💡 明日のシートを先に作りたい場合：「サポート対応」→「📅 明日の返信シートを作成」'); r++;
  r += 2;

  // =========== STEP 2: シートの見方 ===========
  sec(r, 'STEP 2 ─ シートの見方', '#2e7d32'); r++;
  txt(r, '日別シートを開くと、1行＝1つのお客様メッセージです。\n左から右に、こんな情報が並んでいます：'); r++;
  r++;
  sub(r, '【自動で入る列】触らなくてOK', '#e8f5e9'); r++;
  pair(r, 'C プロダクト', 'SPS / STD / ELT / PRM（色分けされる）'); r++;
  pair(r, 'E 時間', 'メッセージが届いた時刻'); r++;
  pair(r, 'F 本名', 'お客様の本名（自動で名前解決）'); r++;
  pair(r, 'G LINE名', 'クリックするとLステップのトーク画面を開ける'); r++;
  pair(r, 'H 問い合わせ', 'お客様が送ってきた内容'); r++;
  pair(r, 'I 意図/緊急度', 'AIが「何の相談か」を自動分類した結果'); r++;
  pair(r, 'J AI案', 'AIが作った回答の下書き（そのまま使ってもOK）'); r++;
  pair(r, 'O 経過', '受信からの経過時間（例: 2h30m）。対応が遅れてないかチェック'); r++;
  r++;
  sub(r, '【自分で操作する列】ここだけ触ればOK', '#c8e6c9'); r++;
  pair(r, 'A 担当者', 'プルダウンで自分の名前を選択。同じお客様の全行に自動反映'); r++;
  pair(r, 'B 引き継ぎ', '他のスタッフに引き継ぐ場合に選択'); r++;
  pair(r, 'K 返信入力', '実際に送る返信文を入力する欄（J列のAI案をコピペ編集してもOK）'); r++;
  pair(r, 'L 一時返信  ☐', 'チェック → 「一旦見たよ」マーク。行が薄グレーになる'); r++;
  pair(r, 'M 済み  ☐', 'チェック → K列の内容がLINEで自動送信される。完了！'); r++;
  pair(r, 'N メモ', '社内用メモ。送信履歴も自動追記される'); r++;
  r += 2;

  // =========== STEP 3: 返信する ===========
  sec(r, 'STEP 3 ─ お客様に返信する（3ステップ）', '#e65100'); r++;
  r++;
  sub(r, '通常の返信', '#fff3e0'); r++;
  pair(r, '❶ 確認する', 'H列（問い合わせ）を読む → J列（AI案）を参考にする'); r++;
  pair(r, '❷ 返信を書く', 'K列に返信文を入力。AI案をコピペして編集するのが最速'); r++;
  pair(r, '❸ チェックを入れる', 'M列（済み）にチェック ☑ → LINEに自動送信！ 完了！'); r++;
  r++;
  sub(r, 'よくあるパターン', '#fff3e0'); r++;
  pair(r, 'AI案をそのまま送りたい', 'J列の内容をK列にコピペ → M列チェック'); r++;
  pair(r, 'Lステップで既に対応済み', 'K列は空のまま → M列チェック（送信せず完了マーク）'); r++;
  pair(r, '今は返信できないけど見た', 'L列（一時返信）にチェック（薄グレーになる）→ 後でK列入力してM列チェック'); r++;
  pair(r, 'AI案を作り直したい', 'I列に「もっと丁寧に」など指示を書くとAI案が再生成される'); r++;
  r += 2;

  // =========== STEP 4: 色の早見表 ===========
  sec(r, 'STEP 4 ─ 色の早見表（パッと見で状態がわかる）', '#6a1b9a'); r++;
  txt(r, 'シートを開いたら、まず行の色をチェック。色で「何をすべきか」が一目でわかります。'); r++;
  r++;

  sub(r, '■ 行全体の背景色 ＝ 対応ステータス', '#ede7f6'); r++;
  var cs = r;
  pair(r, '　白（通常）', '未対応。返信が必要！ 上から順に対応していこう'); r++;
  pair(r, '　薄グレー', '一時返信マーク済み（L列チェック）。「見たよ」状態。あとで正式返信する'); r++;
  pair(r, '　濃グレー＋文字も薄い', '対応完了！（M列チェック済み）。もう何もしなくてOK'); r++;
  sheet.getRange(cs, 1, 1, W).setBackground('#ffffff').setFontColor('#000000');
  sheet.getRange(cs + 1, 1, 1, W).setBackground('#f0f0f0').setFontColor('#888888');
  sheet.getRange(cs + 2, 1, 1, W).setBackground('#d9d9d9').setFontColor('#999999');
  r++;

  sub(r, '■ 行全体の背景色 ＝ メッセージの緊急度（AIが自動判定）', '#ede7f6'); r++;
  var cs2 = r;
  pair(r, '　赤い行', '最優先！ 解約・退会・返金・クーリングオフなどの意図を検知。すぐ上長に相談'); r++;
  pair(r, '　オレンジの行', '支払い・契約に関する相談。慎重に対応が必要'); r++;
  pair(r, '　黄色の行', '感情ケアが必要（不満・不安を感じている）。寄り添った対応を'); r++;
  sheet.getRange(cs2, 1, 1, W).setBackground('#ffcdd2').setFontColor('#b71c1c');
  sheet.getRange(cs2 + 1, 1, 1, W).setBackground('#ffe0b2').setFontColor('#e65100');
  sheet.getRange(cs2 + 2, 1, 1, W).setBackground('#fff9c4').setFontColor('#f57f17');
  r++;

  sub(r, '■ C列（プロダクト）の背景色 ＝ プラン識別', '#ede7f6'); r++;
  var cs3 = r;
  pair(r, '　青（STD）', 'スタンダードプラン'); r++;
  pair(r, '　オレンジ（PRM）', 'プレミアムプラン'); r++;
  pair(r, '　緑（ELT）', 'エリートプラン'); r++;
  pair(r, '　赤（SPS）', 'スペシャルプラン'); r++;
  sheet.getRange(cs3, 1).setBackground('#bbdefb').setFontWeight('bold');
  sheet.getRange(cs3 + 1, 1).setBackground('#ffe0b2').setFontWeight('bold');
  sheet.getRange(cs3 + 2, 1).setBackground('#c8e6c9').setFontWeight('bold');
  sheet.getRange(cs3 + 3, 1).setBackground('#ffcdd2').setFontWeight('bold');
  r++;

  sub(r, '■ F-G列（名前）が紫 ＝ 複数メッセージ', '#ede7f6'); r++;
  var cs4 = r;
  pair(r, '　紫の名前欄', 'この人は複数回メッセージを送ってきている。最新の行（一番上）だけ対応すればOK。古い行は自動でグレーアウト＆下に移動する'); r++;
  sheet.getRange(cs4, 1).setBackground('#e1bee7');
  r += 2;

  // =========== STEP 5: 行の並び順 ===========
  sec(r, 'STEP 5 ─ 行の並び順（自動ソート）', '#00695c'); r++;
  txt(r, 'シートは自動でソートされます。「上から順に対応する」だけでOK。'); r++;
  r++;
  pair(r, '▲ いちばん上', '対応が必要な最新メッセージ（各お客様の一番新しいもの）'); r++;
  pair(r, '── 真ん中あたり', '同じお客様の古いメッセージ（薄グレー。参考用、直接対応不要）'); r++;
  pair(r, '▼ いちばん下', '対応完了（濃グレー）'); r++;
  r++;
  txt(r, '💡 新着メッセージが届くと自動的に正しい位置に挿入されます。\n💡 M列チェックで対応完了すると、その行は自動的に一番下へ移動します。'); r++;
  r += 2;

  // =========== 仕組みの解説 ===========
  sec(r, '仕組み ─ このシートの裏側で何が起きているか', '#37474f'); r++;
  txt(r, '知らなくても使えますが、知っておくとトラブル時に役立ちます。'); r++;
  r++;

  sub(r, '■ メッセージが届いてからシートに表示されるまで', '#eceff1'); r++;
  pair(r, '① お客様がLINEで送信', 'LINE公式アカウント（SPS/STD/ELT/PRM）にメッセージが届く'); r++;
  pair(r, '② Webhookで自動受信', 'LINEからこのスプレッドシートに自動転送される（数秒）'); r++;
  pair(r, '③ 顧客情報を自動解決', 'LINEのuserIdから顧客DBやマスタを検索し、本名・プランを特定'); r++;
  pair(r, '④ 日別シートに追記', '当日のシートに1行追加。LINE名にはLステップへのリンクも自動埋込'); r++;
  pair(r, '⑤ AI回答を自動生成', '30秒バッファリング後、AIが意図分類＋回答案を生成してJ列に書き込み'); r++;
  r++;

  sub(r, '■ M列チェック → LINE送信の仕組み', '#eceff1'); r++;
  pair(r, 'onEditトリガー', 'M列のチェックボックスを変更するとGASのonEditが発火'); r++;
  pair(r, 'K列の内容を確認', 'K列（返信入力）に内容があれば、LステップAPIでLINE送信'); r++;
  pair(r, 'K列が空なら', '送信せず「対応済み」マークのみ（既にLステップ等で対応した場合）'); r++;
  pair(r, '同一顧客を一括完了', '同じお客様の未返信行も全て自動でM列チェック → 下に移動'); r++;
  r++;

  sub(r, '■ シート間のデータ連携', '#eceff1'); r++;
  pair(r, 'サポート対応シート', '全メッセージの元データ。Webhook受信時にここに記録される'); r++;
  pair(r, '日別シート（yyyy/MM/dd）', 'サポート対応シートから当日分を抽出したもの。普段はこっちで作業'); r++;
  pair(r, '顧客DB（プラン別）', 'お客様の情報（名前・プラン・登録ID等）。LINE名の自動解決に使用'); r++;
  pair(r, 'userIdマスタ', 'LINE userId → 本名・プラン・LステップIDの対応表。最優先で参照'); r++;
  pair(r, 'ダッシュボード', 'プラン別・担当者別の対応状況を集計したシート。5分毎に自動更新'); r++;
  r++;

  sub(r, '■ 未返信の引き継ぎの仕組み', '#eceff1'); r++;
  txt(r, '過去7日分の日別シートから、M列が未チェック（未対応）の行を自動で引き継ぎます。\n引き継がれた行のN列（メモ）には [引継] と記載されます。\n前日に対応しきれなかったものが翌日のシートに自動で出てくるので、漏れがありません。'); r++;
  r += 2;

  // =========== 困ったとき ===========
  sec(r, '困ったときは', '#455a64'); r++;
  r++;
  sub(r, '■ 表示・見た目の問題', '#eceff1'); r++;
  pair(r, '表示がおかしい / 色がずれてる', '「⚡ サポート」→「🔄 シートをリフレッシュ」で経過時間・色・ソートを一括再適用'); r++;
  pair(r, 'LINE名のリンクがない', '「サポート対応」→「🔧 日別シートを修復」でリンク・名前を一括補完'); r++;
  pair(r, '旧シートにL列（一時返信）がない', '「サポート対応」→「🔄 現在のシートを新レイアウトに変換」'); r++;
  r++;
  sub(r, '■ AI回答の問題', '#eceff1'); r++;
  pair(r, 'AI案（J列）が空のまま', '「サポート対応」→「📋 このシートのAI回答を一括生成」'); r++;
  pair(r, 'AI案の内容がイマイチ', 'I列に「もっと丁寧に」「具体的な手順を」等の指示を書く → AI案が再生成される'); r++;
  pair(r, '特定の行だけAI再生成したい', '行を選択して「サポート対応」→「選択行のAI回答を再生成」'); r++;
  r++;
  sub(r, '■ 全体の把握', '#eceff1'); r++;
  pair(r, '全体の対応状況を見たい', '「サポート対応」→「📊 ダッシュボード更新」→「ダッシュボード」シートを確認'); r++;
  pair(r, '未返信が何件あるか知りたい', '「⚡ サポート」→「📊 未返信サマリー」で件数をトースト表示'); r++;
  r++;
  sub(r, '■ その他', '#eceff1'); r++;
  pair(r, '明日のシートを先に作りたい', '「サポート対応」→「📅 明日の返信シートを作成」'); r++;
  pair(r, 'メニューが表示されない', 'シートを閉じて開き直すとメニューが再読み込みされます'); r++;

  // =========== 書式設定 ===========
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 700);
  sheet.getRange(1, 1, r, W).setFontFamily('Meiryo').setFontSize(11);
  sheet.setFrozenRows(1);

  ss.setActiveSheet(sheet);
  ss.toast('📖 使い方ガイドを作成しました', '完了', 3);
}

// ===================================================================
// LINE User ID 一括取得
// ===================================================================

/**
 * LINE Messaging APIのフォロワーID取得エンドポイントを使い、
 * 指定プランの公式アカウントの全フォロワーUser IDを取得する
 * @param {string} planName - プラン名（SPS/STD/ELT/PRM）
 * @returns {string[]} User IDの配列
 */
function getFollowerIds(planName) {
  var token = getLineChannelAccessToken(planName);
  if (!token) {
    throw new Error('プラン「' + planName + '」のLINE_CHANNEL_ACCESS_TOKENが未設定です');
  }

  var allIds = [];
  var nextToken = null;

  do {
    var url = 'https://api.line.me/v2/bot/followers/ids?limit=300';
    if (nextToken) {
      url += '&start=' + nextToken;
    }

    var response = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });

    if (response.getResponseCode() !== 200) {
      var errBody = response.getContentText();
      Logger.log('Followers API エラー (' + response.getResponseCode() + '): ' + errBody);
      throw new Error('Followers API エラー: ' + response.getResponseCode() + ' ' + errBody);
    }

    var body = JSON.parse(response.getContentText());
    allIds = allIds.concat(body.userIds || []);
    nextToken = body.next || null;

  } while (nextToken);

  Logger.log('[' + planName + '] フォロワーID取得完了: ' + allIds.length + '件');
  return allIds;
}

/**
 * 全プランのフォロワーUser IDを取得し、新規シート「LINE_UserID一覧」に書き出す
 * メニューから実行する想定
 */
function exportAllFollowerIds() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var plans = ['SPS', 'STD', 'ELT', 'PRM'];
  var results = [];

  for (var p = 0; p < plans.length; p++) {
    var plan = plans[p];
    var token = getLineChannelAccessToken(plan);
    if (!token) {
      Logger.log('[' + plan + '] トークン未設定 → スキップ');
      continue;
    }

    try {
      var ids = getFollowerIds(plan);
      for (var i = 0; i < ids.length; i++) {
        results.push([plan, ids[i], '']);
      }
    } catch (e) {
      Logger.log('[' + plan + '] 取得エラー: ' + e.message);
    }
  }

  if (results.length === 0) {
    ui.alert('フォロワーIDが取得できませんでした。\nチャネルアクセストークンの設定を確認してください。');
    return;
  }

  var sheetName = 'LINE_UserID一覧';
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
  }

  sheet.getRange(1, 1, 1, 4).setValues([['プラン', 'LINE User ID', 'LINE表示名', '取得日時']]);
  sheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#4a86c8').setFontColor('#ffffff');

  for (var r = 0; r < results.length; r++) {
    results[r].push(new Date());
  }
  sheet.getRange(2, 1, results.length, 4).setValues(results);

  sheet.autoResizeColumns(1, 4);

  ss.toast(
    '合計 ' + results.length + '件のフォロワーIDを取得しました。\n' +
    '「LINE_UserID一覧」シートを確認してください。',
    '取得完了', 10
  );

  Logger.log('フォロワーID書き出し完了: ' + results.length + '件');
}

/**
 * フォロワーIDを取得後、Profile APIで表示名も一括取得する（時間がかかる場合あり）
 */
function exportAllFollowerIdsWithNames() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var confirm = ui.alert(
    'フォロワーID + 表示名の一括取得',
    'フォロワー数が多い場合、処理に時間がかかります（API制限: 数百件/分）。\n続行しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  var plans = ['SPS', 'STD', 'ELT', 'PRM'];
  var results = [];

  for (var p = 0; p < plans.length; p++) {
    var plan = plans[p];
    var token = getLineChannelAccessToken(plan);
    if (!token) continue;

    try {
      var ids = getFollowerIds(plan);
      for (var i = 0; i < ids.length; i++) {
        var displayName = '';
        try {
          var profile = getLineProfile(ids[i], token);
          if (profile && profile.displayName) {
            displayName = profile.displayName;
          }
        } catch (_) {}

        results.push([plan, ids[i], displayName, new Date()]);

        if (i > 0 && i % 50 === 0) {
          Utilities.sleep(1000);
        }
      }
    } catch (e) {
      Logger.log('[' + plan + '] 取得エラー: ' + e.message);
    }
  }

  if (results.length === 0) {
    ui.alert('フォロワーIDが取得できませんでした。');
    return;
  }

  var sheetName = 'LINE_UserID一覧';
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
  }

  sheet.getRange(1, 1, 1, 4).setValues([['プラン', 'LINE User ID', 'LINE表示名', '取得日時']]);
  sheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#4a86c8').setFontColor('#ffffff');
  sheet.getRange(2, 1, results.length, 4).setValues(results);
  sheet.autoResizeColumns(1, 4);

  ss.toast('合計 ' + results.length + '件取得完了', '完了', 10);
}

/**
 * 既存の顧客DBシートからLINE User IDを抽出して一覧化する（API不要）
 */
function exportUserIdsFromDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var planSheets = {
    'SPS': SHEET_NAMES.DB_SPS,
    'STD': SHEET_NAMES.DB_STD,
    'ELT': SHEET_NAMES.DB_ELT,
    'PRM': SHEET_NAMES.DB_PRM
  };

  var results = [];
  var planNames = Object.keys(planSheets);

  for (var p = 0; p < planNames.length; p++) {
    var plan = planNames[p];
    var sheetName = planSheets[plan];
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;

    var lastRow = sheet.getLastRow();
    if (lastRow < 3) continue;

    var data = sheet.getRange(3, DB_COL.LSTEP_ID, lastRow - 2, DB_COL.LINE_NAME).getValues();
    for (var i = 0; i < data.length; i++) {
      var userId = String(data[i][0]).trim();
      var customerName = String(data[i][DB_COL.NAME - 1] || '').trim();
      var lineName = String(data[i][DB_COL.LINE_NAME - 1] || '').trim();
      if (userId && userId !== '' && userId !== 'undefined') {
        results.push([plan, userId, customerName, lineName]);
      }
    }
  }

  if (results.length === 0) {
    SpreadsheetApp.getUi().alert('顧客DBにLINE User IDが見つかりませんでした。');
    return;
  }

  var sheetName = 'LINE_UserID一覧_DB';
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
  }

  sheet.getRange(1, 1, 1, 4).setValues([['プラン', 'LINE User ID', '顧客名', 'LINE表示名']]);
  sheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#4a86c8').setFontColor('#ffffff');
  sheet.getRange(2, 1, results.length, 4).setValues(results);
  sheet.autoResizeColumns(1, 4);

  ss.toast('顧客DBから ' + results.length + '件のUser IDを抽出しました', '完了', 10);
}
