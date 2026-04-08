/**
 * interviewProcessor.gs
 * 面談の文字起こしをGoogle Driveから自動取得 → AIで構造化 → 面談記録・顧客DBに反映
 *
 * フロー:
 * 1. Google Meet面談 → 文字起こしがGoogle Drive（指定フォルダ）に自動保存
 * 2. 時間トリガー（15分間隔）がフォルダをスキャン
 * 3. 未処理のファイルを検出 → テキスト読み取り
 * 4. ファイル名（= Googleカレンダーのイベント名 = LINE表示名）から受講生を特定
 * 5. OpenAI APIで面談内容を構造化抽出
 * 6. 面談記録スプレッドシートに保存
 * 7. 顧客DBのメモ欄に要約を自動追記
 * 8. 処理済みファイルを「処理済み」サブフォルダに移動
 */

// ===================================================================
// 面談記録スプレッドシートの取得
// ===================================================================

/**
 * 面談記録スプレッドシートを取得する
 * @returns {Spreadsheet} 面談記録スプレッドシート
 */
function getInterviewSpreadsheet() {
  var config = getConfig();
  var ssId = config.interviewSpreadsheetId;

  if (!ssId) {
    throw new Error(
      '面談記録スプレッドシートが設定されていません。\n'
      + '「面談記録スプレッドシートを初期セットアップ」を先に実行してください。'
    );
  }

  try {
    return SpreadsheetApp.openById(ssId);
  } catch (e) {
    throw new Error(
      '面談記録スプレッドシートを開けません（ID: ' + ssId + '）: ' + e.message
    );
  }
}

/**
 * 面談記録シートを取得する
 * @returns {Sheet} 面談記録シート
 */
function getInterviewSheet() {
  var ss = getInterviewSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAMES.INTERVIEW);
  if (!sheet) {
    throw new Error(
      '面談記録シートが見つかりません。初期セットアップを実行してください。'
    );
  }
  return sheet;
}

// ===================================================================
// Google Drive 自動スキャン（メイン自動処理）
// ===================================================================

/**
 * Google Driveの指定フォルダから未処理の面談文字起こしを自動取得・処理する
 * 時間トリガーまたはメニューから呼ばれる
 */
function scanAndProcessInterviews() {
  var config = getConfig();
  var folderId = config.interviewDriveFolderId;

  if (!folderId) {
    Logger.log('INTERVIEW_DRIVE_FOLDER_ID が未設定のためスキャンをスキップ');
    return;
  }

  var folder;
  try {
    folder = DriveApp.getFolderById(folderId);
  } catch (e) {
    Logger.log('面談フォルダを開けません（ID: ' + folderId + '）: ' + e.message);
    return;
  }

  // 処理済みサブフォルダを取得 or 作成
  var processedFolder = getOrCreateSubfolder(folder, '処理済み');

  // フォルダ内のファイルを取得（Google Docs + テキストファイル）
  var files = folder.getFiles();
  var processedCount = 0;
  var errorCount = 0;
  var errors = [];

  while (files.hasNext()) {
    var file = files.next();
    var mimeType = file.getMimeType();

    // Google ドキュメント or テキストファイルのみ処理
    var isDoc = (mimeType === MimeType.GOOGLE_DOCS);
    var isText = (mimeType === MimeType.PLAIN_TEXT);
    if (!isDoc && !isText) continue;

    try {
      processTranscriptFile(file, config, processedFolder);
      processedCount++;
    } catch (e) {
      errorCount++;
      errors.push(file.getName() + ': ' + e.message);
      Logger.log('面談ファイル処理エラー（' + file.getName() + '）: ' + e.message);
    }

    // API レートリミット対策
    Utilities.sleep(2000);
  }

  if (processedCount > 0 || errorCount > 0) {
    Logger.log('面談自動取り込み完了: 処理=' + processedCount + '件, エラー=' + errorCount + '件');
  }
}

/**
 * 手動でDriveスキャンを実行する（メニューから呼ばれる）
 */
function scanInterviewsManual() {
  var config = getConfig();

  if (!config.interviewDriveFolderId) {
    SpreadsheetApp.getUi().alert(
      '面談フォルダが設定されていません。\n\n'
      + '設定シートに「INTERVIEW_DRIVE_FOLDER_ID」を追加し、\n'
      + 'Google Driveの面談文字起こしフォルダのIDを入力してください。\n\n'
      + 'フォルダIDの確認方法:\n'
      + 'Driveでフォルダを開く → URLの末尾の文字列がIDです\n'
      + '例: https://drive.google.com/drive/folders/XXXXX ← このXXXXXがID'
    );
    return;
  }

  if (!config.interviewSpreadsheetId) {
    SpreadsheetApp.getUi().alert(
      '面談記録スプレッドシートが設定されていません。\n'
      + '先に「面談記録スプレッドシートを初期セットアップ」を実行してください。'
    );
    return;
  }

  scanAndProcessInterviews();

  SpreadsheetApp.getUi().alert('面談の自動取り込みが完了しました。\n面談記録スプレッドシートを確認してください。');
}

// ===================================================================
// ファイル単位の処理
// ===================================================================

/**
 * 1つの文字起こしファイルを処理する
 * @param {File} file - Google Driveファイル
 * @param {Object} config - 設定オブジェクト
 * @param {Folder} processedFolder - 処理済みフォルダ
 */
function processTranscriptFile(file, config, processedFolder) {
  var fileName = file.getName();
  Logger.log('面談ファイル処理開始: ' + fileName);

  // 1. ファイルからテキストを読み取り
  var transcript = readFileContent(file);
  if (!transcript || transcript.trim().length < 50) {
    Logger.log('スキップ（内容が短すぎる）: ' + fileName);
    file.moveTo(processedFolder);
    return;
  }

  // API送信用に切り詰め
  var transcriptForAI = transcript;
  if (transcriptForAI.length > 30000) {
    transcriptForAI = transcriptForAI.substring(0, 30000);
  }

  // 2. ファイル名からLINE表示名のヒントを抽出
  var nameHint = extractNameFromFileName(fileName);

  // 3. AIで構造化抽出
  var extracted = extractInterviewData(transcriptForAI, config);

  // 4. 受講生の特定（ファイル名 → AI抽出名 → 顧客DB照合）
  var matchResult = identifyStudent(nameHint, extracted.studentName);
  extracted.studentName = matchResult.name;

  // 5. ファイルの作成日時を面談日時として使用
  var fileDate = file.getDateCreated();
  var interviewDate = Utilities.formatDate(fileDate, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');

  // 6. 面談記録シートに保存
  saveInterviewRecord({
    date: interviewDate,
    studentName: extracted.studentName || '（不明）',
    plan: matchResult.plan || '',
    staff: extracted.staffName || '',
    type: '',
    extracted: extracted,
    transcript: transcript.substring(0, 40000),
    driveLink: file.getUrl(),
    status: matchResult.needsReview ? '要確認' : '処理済み'
  });

  // 7. 顧客DBメモ更新
  if (matchResult.customerData && matchResult.customerData.found && extracted.summary) {
    try {
      appendInterviewSummaryToMemo(matchResult.customerData, interviewDate, extracted);
    } catch (e) {
      Logger.log('顧客DBメモ更新エラー: ' + e.message);
    }
  }

  // 8. ファイルを処理済みフォルダに移動
  file.moveTo(processedFolder);
  Logger.log('面談処理完了: ' + fileName + ' → ' + (extracted.studentName || '不明'));
}

/**
 * ファイルの内容をテキストとして読み取る
 * @param {File} file - Google Driveファイル
 * @returns {string} テキスト内容
 */
function readFileContent(file) {
  var mimeType = file.getMimeType();

  if (mimeType === MimeType.GOOGLE_DOCS) {
    var doc = DocumentApp.openById(file.getId());
    return doc.getBody().getText();
  }

  // プレーンテキスト
  return file.getBlob().getDataAsString('UTF-8');
}

/**
 * ファイル名からLINE表示名（受講生名）のヒントを抽出する
 * Google Meetの文字起こしファイル名: "[カレンダーイベント名] - Transcript"
 * カレンダーイベント名はL-Step経由でLINE表示名が入る
 * @param {string} fileName - ファイル名
 * @returns {string} 抽出された名前ヒント
 */
function extractNameFromFileName(fileName) {
  if (!fileName) return '';

  // "〇〇 - Transcript" パターン
  var transcriptMatch = fileName.match(/^(.+?)\s*[-–—]\s*[Tt]ranscript/);
  if (transcriptMatch) return transcriptMatch[1].trim();

  // "Transcript - 〇〇" パターン
  var reverseMatch = fileName.match(/[Tt]ranscript\s*[-–—]\s*(.+?)(?:\.\w+)?$/);
  if (reverseMatch) return reverseMatch[1].trim();

  // "〇〇の文字起こし" パターン
  var jpMatch = fileName.match(/^(.+?)\s*(?:の文字起こし|の議事録|のトランスクリプト)/);
  if (jpMatch) return jpMatch[1].trim();

  // 拡張子を除去してそのまま返す
  return fileName.replace(/\.\w+$/, '').trim();
}

// ===================================================================
// 受講生の特定ロジック
// ===================================================================

/**
 * ファイル名のヒントとAI抽出名から受講生を顧客DBで特定する
 * @param {string} nameHint - ファイル名から抽出した名前ヒント
 * @param {string} aiExtractedName - AIが文字起こしから抽出した名前
 * @returns {Object} { name, plan, customerData, needsReview }
 */
function identifyStudent(nameHint, aiExtractedName) {
  var result = { name: '', plan: '', customerData: null, needsReview: false };

  // 戦略1: ファイル名ヒント（LINE表示名）で顧客DB検索
  if (nameHint) {
    var byLineName = findCustomerByLineName(nameHint);
    if (byLineName) {
      result.name = byLineName.name;
      result.plan = byLineName.plan;
      result.customerData = byLineName;
      return result;
    }

    // LINE表示名が見つからない場合、顧客名で検索
    var byName = findCustomerByName(nameHint);
    if (byName) {
      result.name = byName.name;
      result.plan = byName.plan;
      result.customerData = byName;
      return result;
    }

    // 部分一致で候補を検索
    var candidates = findCustomerCandidates(nameHint);
    if (candidates.length === 1) {
      result.name = candidates[0].name;
      result.plan = candidates[0].plan;
      result.customerData = candidates[0];
      return result;
    }
    if (candidates.length > 1) {
      // 複数候補 → AI抽出名で絞り込み
      if (aiExtractedName) {
        for (var i = 0; i < candidates.length; i++) {
          if (candidates[i].name === aiExtractedName
              || candidates[i].lineName === aiExtractedName) {
            result.name = candidates[i].name;
            result.plan = candidates[i].plan;
            result.customerData = candidates[i];
            return result;
          }
        }
      }
      // 絞り込めず → 要確認
      result.name = nameHint + '（候補' + candidates.length + '名）';
      result.needsReview = true;
      return result;
    }
  }

  // 戦略2: AI抽出名で顧客DB検索
  if (aiExtractedName) {
    var byAiName = findCustomerByName(aiExtractedName);
    if (byAiName) {
      result.name = byAiName.name;
      result.plan = byAiName.plan;
      result.customerData = byAiName;
      return result;
    }

    var byAiLineName = findCustomerByLineName(aiExtractedName);
    if (byAiLineName) {
      result.name = byAiLineName.name;
      result.plan = byAiLineName.plan;
      result.customerData = byAiLineName;
      return result;
    }

    result.name = aiExtractedName;
    result.needsReview = true;
    return result;
  }

  // 特定できず
  result.name = nameHint || '（不明）';
  result.needsReview = true;
  return result;
}

/**
 * 名前の部分一致で顧客候補を検索する
 * LINE表示名(E列)または顧客名(D列)に検索文字列を含む顧客を返す
 * @param {string} searchName - 検索する名前
 * @returns {Array<Object>} 候補の顧客データ配列
 */
function findCustomerCandidates(searchName) {
  if (!searchName) return [];

  var candidates = [];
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
        var custName = (data[i][DB_COL.NAME - 1] || '').toString();
        var lineName = (data[i][DB_COL.LINE_NAME - 1] || '').toString();

        if (custName && (custName.indexOf(searchName) !== -1 || searchName.indexOf(custName) !== -1)) {
          candidates.push(buildCustomerObject(data[i], planName, dbSheetName, i + 2));
        } else if (lineName && (lineName.indexOf(searchName) !== -1 || searchName.indexOf(lineName) !== -1)) {
          candidates.push(buildCustomerObject(data[i], planName, dbSheetName, i + 2));
        }
      }
    } catch (e) {
      Logger.log('候補検索エラー（' + dbSheetName + '）: ' + e.message);
    }
  }

  return candidates;
}

// ===================================================================
// 面談記録の保存
// ===================================================================

/**
 * 面談記録を面談記録スプレッドシートに保存する
 * @param {Object} record - 面談記録データ
 */
function saveInterviewRecord(record) {
  var interviewSheet = getInterviewSheet();
  var rowData = new Array(IV_TOTAL_COLS);
  for (var i = 0; i < IV_TOTAL_COLS; i++) rowData[i] = '';

  rowData[IV_COL.DATE - 1] = record.date;
  rowData[IV_COL.STUDENT_NAME - 1] = record.studentName;
  rowData[IV_COL.PLAN - 1] = record.plan;
  rowData[IV_COL.STAFF - 1] = record.staff;
  rowData[IV_COL.TYPE - 1] = record.type;
  rowData[IV_COL.CURRENT_SITUATION - 1] = record.extracted.currentSituation || '';
  rowData[IV_COL.GOALS - 1] = record.extracted.goals || '';
  rowData[IV_COL.CHALLENGES - 1] = record.extracted.challenges || '';
  rowData[IV_COL.ACTION_PLAN - 1] = record.extracted.actionPlan || '';
  rowData[IV_COL.FOLLOW_UP - 1] = record.extracted.followUp || '';
  rowData[IV_COL.SUMMARY - 1] = record.extracted.summary || '';
  rowData[IV_COL.TRANSCRIPT - 1] = record.transcript || '';
  rowData[IV_COL.DRIVE_LINK - 1] = record.driveLink || '';
  rowData[IV_COL.STATUS - 1] = record.status;

  interviewSheet.appendRow(rowData);
  Logger.log('面談記録を保存: ' + record.studentName);
}

// ===================================================================
// 時間トリガーの設定
// ===================================================================

/**
 * 面談自動取り込みの時間トリガーを設定する（15分間隔）
 */
function setupInterviewAutoTrigger() {
  // 既存の面談トリガーを削除
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scanAndProcessInterviews') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  ScriptApp.newTrigger('scanAndProcessInterviews')
    .timeBased()
    .everyMinutes(15)
    .create();

  SpreadsheetApp.getUi().alert(
    '面談自動取り込みトリガーを設定しました。\n\n'
    + '15分ごとにGoogle Driveフォルダをチェックし、\n'
    + '新しい文字起こしファイルを自動処理します。\n\n'
    + '※ 設定シートの INTERVIEW_DRIVE_FOLDER_ID に\n'
    + '  対象フォルダのIDが設定されていることを確認してください。'
  );
}

/**
 * 面談自動取り込みトリガーを停止する
 */
function stopInterviewAutoTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scanAndProcessInterviews') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }

  SpreadsheetApp.getUi().alert(
    removed > 0
      ? '面談自動取り込みトリガーを停止しました。'
      : '面談自動取り込みトリガーは設定されていません。'
  );
}

// ===================================================================
// 手動テキスト処理（フォールバック）
// ===================================================================

/**
 * 面談テキスト処理ダイアログを表示する
 */
function showInterviewDialog() {
  var html = HtmlService.createHtmlOutput(buildInterviewDialogHtml())
    .setWidth(700)
    .setHeight(600)
    .setTitle('面談テキストを処理');
  SpreadsheetApp.getUi().showModalDialog(html, '面談テキストを処理');
}

/**
 * 面談ダイアログのHTMLを構築する
 * @returns {string} HTML文字列
 */
function buildInterviewDialogHtml() {
  var staffList = getStaffList();
  var staffOptions = staffList.map(function(name) {
    return '<option value="' + name + '">' + name + '</option>';
  }).join('\n');

  return ''
    + '<!DOCTYPE html>'
    + '<html><head>'
    + '<style>'
    + 'body { font-family: "Hiragino Sans", "Yu Gothic", sans-serif; padding: 16px; }'
    + 'label { display: block; margin-top: 12px; font-weight: bold; font-size: 13px; }'
    + 'input, select, textarea { width: 100%; padding: 8px; margin-top: 4px; border: 1px solid #ccc; border-radius: 4px; font-size: 13px; box-sizing: border-box; }'
    + 'textarea { height: 200px; resize: vertical; }'
    + '.row { display: flex; gap: 12px; }'
    + '.row > div { flex: 1; }'
    + 'button { margin-top: 16px; padding: 10px 24px; background: #4285f4; color: white; border: none; border-radius: 4px; font-size: 14px; cursor: pointer; }'
    + 'button:hover { background: #3367d6; }'
    + 'button:disabled { background: #ccc; cursor: not-allowed; }'
    + '#status { margin-top: 12px; padding: 10px; border-radius: 4px; display: none; font-size: 13px; }'
    + '.success { background: #e8f5e9; color: #2e7d32; }'
    + '.error { background: #fce4ec; color: #c62828; }'
    + '.processing { background: #e3f2fd; color: #1565c0; }'
    + '</style>'
    + '</head><body>'
    + '<div class="row">'
    + '  <div>'
    + '    <label>受講生名（わかれば）</label>'
    + '    <input type="text" id="studentName" placeholder="空欄でもAIが推定します">'
    + '  </div>'
    + '  <div>'
    + '    <label>面談担当者</label>'
    + '    <select id="staffName">'
    + '      <option value="">-- 選択 --</option>'
    +        staffOptions
    + '    </select>'
    + '  </div>'
    + '</div>'
    + '<div class="row">'
    + '  <div>'
    + '    <label>面談日時</label>'
    + '    <input type="datetime-local" id="interviewDate">'
    + '  </div>'
    + '  <div>'
    + '    <label>面談種別</label>'
    + '    <select id="interviewType">'
    + '      <option value="">-- 選択 --</option>'
    + '      <option value="ゴール設定1-1">ゴール設定1-1</option>'
    + '      <option value="フォローアップ">フォローアップ</option>'
    + '      <option value="初回面談">初回面談</option>'
    + '      <option value="定期面談">定期面談</option>'
    + '      <option value="その他">その他</option>'
    + '    </select>'
    + '  </div>'
    + '</div>'
    + '<label>面談の文字起こしテキスト <span style="color:#c62828">*必須</span></label>'
    + '<textarea id="transcript" placeholder="ここに面談の文字起こしテキストを貼り付けてください..."></textarea>'
    + '<button id="processBtn" onclick="processInterview()">AIで構造化処理</button>'
    + '<div id="status"></div>'
    + '<script>'
    + 'function processInterview() {'
    + '  var transcript = document.getElementById("transcript").value.trim();'
    + '  if (!transcript) { showStatus("文字起こしテキストを入力してください。", "error"); return; }'
    + '  var btn = document.getElementById("processBtn");'
    + '  btn.disabled = true;'
    + '  btn.textContent = "処理中...（30秒〜1分かかります）";'
    + '  showStatus("AIで面談内容を分析中です...", "processing");'
    + '  var params = {'
    + '    transcript: transcript,'
    + '    studentName: document.getElementById("studentName").value.trim(),'
    + '    staffName: document.getElementById("staffName").value,'
    + '    interviewDate: document.getElementById("interviewDate").value,'
    + '    interviewType: document.getElementById("interviewType").value'
    + '  };'
    + '  google.script.run'
    + '    .withSuccessHandler(function(result) {'
    + '      btn.disabled = false;'
    + '      btn.textContent = "AIで構造化処理";'
    + '      showStatus(result, "success");'
    + '    })'
    + '    .withFailureHandler(function(err) {'
    + '      btn.disabled = false;'
    + '      btn.textContent = "AIで構造化処理";'
    + '      showStatus("エラー: " + err.message, "error");'
    + '    })'
    + '    .processInterviewText(params);'
    + '}'
    + 'function showStatus(msg, type) {'
    + '  var el = document.getElementById("status");'
    + '  el.textContent = msg;'
    + '  el.className = type;'
    + '  el.style.display = "block";'
    + '}'
    + '</script>'
    + '</body></html>';
}

/**
 * ダイアログから呼ばれる面談テキスト処理
 * @param {Object} params - ダイアログからのパラメータ
 * @returns {string} 処理結果メッセージ
 */
function processInterviewText(params) {
  if (!params.transcript || params.transcript.trim() === '') {
    throw new Error('文字起こしテキストが空です。');
  }

  var config = getConfig();
  var transcript = params.transcript.trim();

  var transcriptForAI = transcript;
  if (transcriptForAI.length > 30000) {
    transcriptForAI = transcriptForAI.substring(0, 30000);
  }

  var extracted = extractInterviewData(transcriptForAI, config);

  if (params.studentName) extracted.studentName = params.studentName;
  if (params.staffName) extracted.staffName = params.staffName;

  var interviewDate = params.interviewDate
    ? formatInterviewDate(params.interviewDate)
    : Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');

  // 受講生の特定
  var matchResult = identifyStudent('', extracted.studentName);
  if (params.studentName) {
    var directMatch = findCustomerByName(params.studentName);
    if (directMatch) {
      matchResult = { name: directMatch.name, plan: directMatch.plan, customerData: directMatch, needsReview: false };
    } else {
      matchResult.name = params.studentName;
    }
  }

  saveInterviewRecord({
    date: interviewDate,
    studentName: matchResult.name || extracted.studentName || '（不明）',
    plan: matchResult.plan || '',
    staff: extracted.staffName || '',
    type: params.interviewType || '',
    extracted: extracted,
    transcript: transcript.substring(0, 40000),
    driveLink: '',
    status: '手動入力'
  });

  var memoUpdated = false;
  if (matchResult.customerData && matchResult.customerData.found && extracted.summary) {
    try {
      appendInterviewSummaryToMemo(matchResult.customerData, interviewDate, extracted);
      memoUpdated = true;
    } catch (e) {
      Logger.log('顧客DBメモ更新エラー: ' + e.message);
    }
  }

  var resultMsg = '面談記録を保存しました！\n\n'
    + '受講生: ' + (matchResult.name || '（不明）') + '\n'
    + '要約: ' + (extracted.summary || '（なし）');

  if (memoUpdated) {
    resultMsg += '\n\n顧客DBのメモ欄にも要約を追記しました。';
  } else if (extracted.studentName && !matchResult.customerData) {
    resultMsg += '\n\n※ 顧客DBに該当者が見つからないため、メモ欄の更新はスキップしました。';
  }

  return resultMsg;
}

// ===================================================================
// AI構造化抽出
// ===================================================================

/**
 * 面談の文字起こしテキストからAIで構造化データを抽出する
 * @param {string} transcript - 文字起こしテキスト
 * @param {Object} config - 設定オブジェクト
 * @returns {Object} 抽出された構造化データ
 */
function extractInterviewData(transcript, config) {
  var systemPrompt = getInterviewSystemPrompt();
  var userPrompt = '以下の面談の文字起こしから、構造化された情報を抽出してください。\n\n'
    + '---\n\n'
    + transcript;

  try {
    var responseText = callOpenAI(systemPrompt, userPrompt, {
      apiKey: config.apiKey,
      model: config.model,
      maxTokens: config.maxTokens,
      temperature: 0.3
    });

    return parseInterviewResponse(responseText);
  } catch (e) {
    Logger.log('面談AI抽出エラー: ' + e.message);
    return {
      studentName: '',
      currentSituation: '',
      goals: '',
      challenges: '',
      actionPlan: '',
      followUp: '',
      summary: '（AI抽出失敗: ' + e.message + '）',
      staffName: ''
    };
  }
}

/**
 * 面談構造化抽出用のシステムプロンプトを返す
 * @returns {string} システムプロンプト
 */
function getInterviewSystemPrompt() {
  return ''
    + 'あなたはオンラインスクール「スキルプラス」（運営: アドネス）の面談記録アシスタントです。\n'
    + '面談の文字起こしから、以下の情報を正確に抽出してJSON形式で出力してください。\n\n'
    + 'スキルプラスは、AI・SNSマーケティング・広告・デザイン・Cursor・SNS運用代行など幅広いスキルを教えるオンライン教育スクールです。\n'
    + '面談の主な目的は「ゴール設定1-1」で、受講生の目標設定とアクションプラン策定を行います。\n\n'
    + '## 文字起こしの前処理\n'
    + 'この文字起こしはWhisper APIで自動生成されたものです。以下の点に注意してください:\n'
    + '- 音声認識の誤変換がある可能性があります。文脈から正しい意味を判断してください\n'
    + '- 特に以下の用語は正しく読み替えてください:\n'
    + '  - スキルプラス、アドネス（会社名/サービス名）\n'
    + '  - Dify、Cursor、ChatGPT、Claude（ツール名）\n'
    + '  - SNS運用代行、Webデザイン、LP（スキル/サービス名）\n'
    + '  - クラウドワークス、ランサーズ、ココナラ（プラットフォーム名）\n'
    + '  - SPS、STD、ELT、PRM（プラン名）\n'
    + '- 誤変換を修正した上で情報を抽出してください\n\n'
    + '## 抽出ルール\n'
    + '- 面談内の発言から事実のみを抽出する。推測や捏造をしない\n'
    + '- 受講生の発言を重視する（スタッフの質問は文脈理解のみに使用）\n'
    + '- 各項目は簡潔だが具体的に記述する（固有名詞・数値を含める）\n'
    + '- 面談で触れられなかった項目は空文字にする\n'
    + '- studentNameは面談中に呼ばれている名前を記入する（「〇〇さん」の〇〇部分）\n\n'
    + '## 出力形式（JSON）\n'
    + '```json\n'
    + '{\n'
    + '  "studentName": "受講生の名前（フルネーム or 呼ばれている名前）",\n'
    + '  "currentSituation": "現状の把握（今の学習状況・取り組み内容・スキルレベル）",\n'
    + '  "goals": "目標・理想像・やりたいこと（具体的な数値目標があれば含める）",\n'
    + '  "challenges": "課題・ギャップ（目標と現状の差、障壁になっていること）",\n'
    + '  "actionPlan": "具体的なアクションプラン・ロードマップ（期限付きで箇条書き）",\n'
    + '  "followUp": "次回までにやること・フォロー事項",\n'
    + '  "summary": "面談の要約（1-2行。最も重要なポイントを凝縮）",\n'
    + '  "staffName": "面談を行ったスタッフの名前"\n'
    + '}\n'
    + '```\n\n'
    + 'JSON以外のテキストは含めないでください。';
}

/**
 * AIのレスポンスをパースして面談データオブジェクトにする
 * @param {string} responseText - AIからのレスポンス
 * @returns {Object} パース結果
 */
function parseInterviewResponse(responseText) {
  try {
    var jsonStr = responseText;
    var jsonMatch = responseText.match(/```json?\s*([\s\S]*?)\s*```/);
    if (jsonMatch) {
      jsonStr = jsonMatch[1];
    }
    jsonStr = jsonStr.trim();

    var parsed = JSON.parse(jsonStr);

    return {
      studentName: parsed.studentName || '',
      currentSituation: parsed.currentSituation || '',
      goals: parsed.goals || '',
      challenges: parsed.challenges || '',
      actionPlan: parsed.actionPlan || '',
      followUp: parsed.followUp || '',
      summary: parsed.summary || '',
      staffName: parsed.staffName || ''
    };
  } catch (e) {
    Logger.log('面談レスポンスのJSONパース失敗: ' + e.message);
    return {
      studentName: '',
      currentSituation: '',
      goals: '',
      challenges: '',
      actionPlan: '',
      followUp: '',
      summary: '（パース失敗）' + responseText.substring(0, 200),
      staffName: ''
    };
  }
}

// ===================================================================
// 顧客DBへの面談要約追記
// ===================================================================

/**
 * 顧客DBのメモ欄（M列）に面談要約を追記する
 * @param {Object} customerData - 顧客データオブジェクト
 * @param {string} interviewDate - 面談日時
 * @param {Object} extracted - 抽出された面談データ
 */
function appendInterviewSummaryToMemo(customerData, interviewDate, extracted) {
  var dbSheetName = customerData.dbSheetName;
  var row = customerData.row;

  var currentMemo = customerData.memo || '';

  var memoEntry = '\n[面談 ' + interviewDate + '] '
    + extracted.summary;

  if (extracted.actionPlan) {
    var actionSnippet = extracted.actionPlan.substring(0, 150);
    if (extracted.actionPlan.length > 150) actionSnippet += '…';
    memoEntry += ' / アクション: ' + actionSnippet;
  }

  var updatedMemo = currentMemo + memoEntry;

  if (updatedMemo.length > 5000) {
    var lines = updatedMemo.split('\n');
    while (lines.join('\n').length > 4000 && lines.length > 1) {
      var removed = false;
      for (var i = 0; i < lines.length; i++) {
        if (lines[i].indexOf('[面談 ') === 0) {
          lines.splice(i, 1);
          removed = true;
          break;
        }
      }
      if (!removed) lines.shift();
    }
    updatedMemo = lines.join('\n');
  }

  setCellValue(dbSheetName, row, DB_COL.MEMO, updatedMemo);
  Logger.log('顧客「' + customerData.name + '」のメモ欄に面談要約を追記しました。');
}

// ===================================================================
// 面談記録の取得（AI返信での参照用）
// ===================================================================

/**
 * 指定した受講生の直近の面談記録を取得する
 * @param {string} customerName - 顧客名
 * @param {number} [limit] - 取得件数（デフォルト2）
 * @returns {Array<Object>} 面談記録の配列
 */
function getRecentInterviews(customerName, limit) {
  if (!limit) limit = 2;
  if (!customerName) return [];

  try {
    var config = getConfig();
    if (!config.interviewSpreadsheetId) return [];

    var sheet = getInterviewSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    var data = sheet.getRange(2, 1, lastRow - 1, IV_TOTAL_COLS).getValues();

    var interviews = [];
    for (var i = data.length - 1; i >= 0 && interviews.length < limit; i--) {
      var name = data[i][IV_COL.STUDENT_NAME - 1];
      if (name && name.toString().trim() === customerName) {
        interviews.push({
          date: data[i][IV_COL.DATE - 1] || '',
          type: data[i][IV_COL.TYPE - 1] || '',
          currentSituation: data[i][IV_COL.CURRENT_SITUATION - 1] || '',
          goals: data[i][IV_COL.GOALS - 1] || '',
          challenges: data[i][IV_COL.CHALLENGES - 1] || '',
          actionPlan: data[i][IV_COL.ACTION_PLAN - 1] || '',
          followUp: data[i][IV_COL.FOLLOW_UP - 1] || '',
          summary: data[i][IV_COL.SUMMARY - 1] || ''
        });
      }
    }

    return interviews;
  } catch (e) {
    Logger.log('面談記録取得エラー: ' + e.message);
    return [];
  }
}

/**
 * 面談記録をAI向けテキストに整形する
 * @param {Array<Object>} interviews - 面談記録の配列
 * @returns {string} 整形されたテキスト
 */
function formatInterviewsForAI(interviews) {
  if (!interviews || interviews.length === 0) return '';

  var sections = ['【直近の面談記録】'];

  for (var i = 0; i < interviews.length; i++) {
    var iv = interviews[i];
    var entry = '';

    if (iv.date) entry += '面談日: ' + iv.date;
    if (iv.type) entry += '（' + iv.type + '）';
    entry += '\n';

    if (iv.summary) entry += '要約: ' + iv.summary + '\n';
    if (iv.goals) entry += '目標: ' + iv.goals + '\n';
    if (iv.actionPlan) entry += 'アクション: ' + iv.actionPlan + '\n';
    if (iv.followUp) entry += 'フォロー: ' + iv.followUp + '\n';

    sections.push(entry.trim());
  }

  return sections.join('\n  ') + '\n';
}

// ===================================================================
// ヘルパー
// ===================================================================

/**
 * datetime-local形式をyyyy/MM/dd HH:mmに変換する
 * @param {string} dtStr - "2026-02-20T14:30" 形式の文字列
 * @returns {string} "2026/02/20 14:30" 形式
 */
function formatInterviewDate(dtStr) {
  if (!dtStr) return '';
  return dtStr.replace(/-/g, '/').replace('T', ' ');
}

/**
 * フォルダ内にサブフォルダを取得 or 作成する
 * @param {Folder} parentFolder - 親フォルダ
 * @param {string} subfolderName - サブフォルダ名
 * @returns {Folder} サブフォルダ
 */
function getOrCreateSubfolder(parentFolder, subfolderName) {
  var folders = parentFolder.getFoldersByName(subfolderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parentFolder.createFolder(subfolderName);
}
