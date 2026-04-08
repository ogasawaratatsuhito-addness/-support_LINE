/**
 * messageProcessor.gs
 * テンプレート駆動回答生成 + フォールバック意図分析
 *
 * フロー:
 * 1. スタッフ検出
 * 2. AI分類（E1/A1/CANCEL/NONE）
 * 3. E1・A1 → テンプレート回答をG列に出力
 *    CANCEL → 手動対応指示（G列は空欄）
 *    NONE   → 顧客情報＋会話履歴＋ナレッジ連携でAI回答案を生成しG列に出力
 */


/**
 * 未返信メッセージを一括処理するメイン関数
 */
function processAllMessages() {
  var config = getConfig();
  var messages = getUnrepliedMessages();

  if (messages.length === 0) {
    SpreadsheetApp.getUi().alert('未返信のメッセージはありません。');
    return;
  }

  var ui = SpreadsheetApp.getUi();
  var confirm = ui.alert(
    '処理確認',
    '未返信メッセージが ' + messages.length + ' 件あります。\n回答案を一括生成しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  var successCount = 0;
  var errorCount = 0;
  var templateCount = 0;
  var cancelCount = 0;
  var paymentCount = 0;
  var sensitiveCount = 0;
  var aiCount = 0;
  var errors = [];

  for (var i = 0; i < messages.length; i++) {
    var msg = messages[i];
    try {
      var result = processSingleMessage(msg, config);
      successCount++;
      if (result === 'TEMPLATE') templateCount++;
      if (result === 'CANCEL') cancelCount++;
      if (result === 'PAYMENT') paymentCount++;
      if (result === 'SENSITIVE') sensitiveCount++;
      if (result === 'FALLBACK') aiCount++;
    } catch (e) {
      errorCount++;
      errors.push('行' + msg.row + '（' + msg.customerName + '）: ' + e.message);
      Logger.log('メッセージ処理エラー（行' + msg.row + '）: ' + e.message);
    }

    if (i < messages.length - 1) {
      Utilities.sleep(1000);
    }
  }

  var resultMessage = '処理完了\n\n'
    + '成功: ' + successCount + '件\n'
    + '  テンプレート回答: ' + templateCount + '件\n'
    + '  AI回答生成: ' + aiCount + '件\n'
    + '  解約検知: ' + cancelCount + '件\n'
    + '  支払い・契約（人対応）: ' + paymentCount + '件\n'
    + '  感情ケア（人対応）: ' + sensitiveCount + '件\n'
    + 'エラー: ' + errorCount + '件';

  if (errors.length > 0) {
    resultMessage += '\n\n【エラー詳細】\n' + errors.join('\n');
  }

  SpreadsheetApp.getUi().alert(resultMessage);
}

/**
 * 1件のメッセージを処理する
 * @param {Object} msg - メッセージオブジェクト
 * @param {Object} config - 設定オブジェクト
 * @returns {string} 処理結果（'TEMPLATE' / 'CANCEL' / 'FALLBACK'）
 */
function processSingleMessage(msg, config) {
  var customerName = (msg.customerName || '').toString().trim();
  var customerMessage = (msg.message || '').toString().trim();

  if (!customerMessage) {
    Logger.log('メッセージが空のためスキップ（行' + msg.row + '）');
    return 'FALLBACK';
  }

  if (customerMessage.length > 3000) {
    customerMessage = customerMessage.substring(0, 3000);
  }

  // ---- Step 0: 返信担当者（自動セットはしない。既に設定されていればそれを使う） ----
  var staffName = '';
  try {
    if (msg.staff) {
      staffName = msg.staff.toString().trim();
    }
  } catch (e) {
    Logger.log('スタッフ取得エラー: ' + e.message);
  }


  // ---- Step 0.5: モニター案件ルーティング ----
  var monitorResult = detectMonitorCase(customerMessage);
  if (monitorResult) {
    var monitorStaff = monitorResult.staff;
    if (monitorStaff) {
      staffName = monitorStaff;
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.STAFF, monitorStaff);
    }

    var subLabel = monitorResult.subType === 'feedback' ? 'フィードバック → 小澤'
                 : monitorResult.subType === 'financial' ? '金銭面 → 中野'
                 : '→ ' + (staffName || '返信担当者');
    Logger.log('モニター案件検知（行' + msg.row + '）: ' + subLabel);

    try {
      syncAIOutputToDailySheet_(msg.row, {
        intentSummary: '📋 モニター案件（' + subLabel + '）',
        draft: '',
        urgency: '',
        action: subLabel
      });
    } catch (_) {}
  }

  // ---- Step 1: テンプレート分類（AI判定） ----
  var templateId = 'NONE';
  try {
    templateId = classifyForTemplate(customerMessage, config);
    Logger.log('テンプレート分類（行' + msg.row + '）: ' + templateId);
  } catch (e) {
    Logger.log('テンプレート分類エラー（行' + msg.row + '）: ' + e.message);
  }

  // ---- Step 2: テンプレートマッチ → 意図・緊急度を出力 + 日別シートにテンプレ回答を同期 ----
  var TEMPLATE_IDS = ['E1', 'A1', 'BOOKING_GOAL', 'BOOKING_ORIEN', 'RESCHEDULE', 'TROUBLE', 'CONFIRM'];
  if (TEMPLATE_IDS.indexOf(templateId) !== -1) {
    var templateResult = getTemplateReply(templateId, staffName, msg.plan);
    if (templateResult) {
      try {
        setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.INTENT, templateResult.intent + '→ ' + templateResult.action);
        setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.URGENCY, templateResult.urgency);
        setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.ACTION, templateResult.action);

        try {
          syncAIOutputToDailySheet_(msg.row, {
            intentSummary: templateResult.intent + ' → ' + templateResult.action,
            draft: templateResult.reply,
            urgency: templateResult.urgency,
            action: templateResult.action,
            classification: templateId
          });
        } catch (_) {}

        Logger.log('テンプレート分類出力完了（行' + msg.row + '）: ' + templateId);
      } catch (e) {
        Logger.log('テンプレート書き込みエラー（行' + msg.row + '）: ' + e.message);
      }
      return 'TEMPLATE';
    }
  }

  // ---- Step 3: 解約/退会 → 回答案なし、手動対応指示 ----
  if (templateId === 'CANCEL') {
    try {
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.INTENT, '解約・退会の意思');
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.URGENCY, '高');
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.ACTION, '上長に相談推奨');

      // 日別シートにも反映
      try {
        syncAIOutputToDailySheet_(msg.row, {
          intentSummary: '🔴 解約・退会の意思→ 上長に相談推奨',
          draft: '',
          urgency: '高',
          action: '上長に相談推奨'
        });
      } catch (_) {}

      Logger.log('解約意図検知 → 手動対応（行' + msg.row + '）');

      addCancelInquiry({
        lineName: msg.lineName || '',
        customerName: customerName,
        plan: msg.plan || '',
        message: customerMessage
      });
    } catch (e) {
      Logger.log('解約検知処理エラー（行' + msg.row + '）: ' + e.message);
    }
    return 'CANCEL';
  }

  // ---- Step 3.5: PAYMENT → 支払い・契約の問い合わせ → AI回答なし・人対応 ----
  if (templateId === 'PAYMENT') {
    try {
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.INTENT, '支払い・契約に関する問い合わせ');
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.URGENCY, '中');
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.ACTION, '人が確認して回答');

      try {
        syncAIOutputToDailySheet_(msg.row, {
          intentSummary: '💰 支払い・契約の問い合わせ → 人が確認して回答',
          draft: '',
          urgency: '中',
          action: '人が確認して回答',
          classification: 'PAYMENT'
        });
      } catch (_) {}

      Logger.log('支払い・契約系検知 → 人対応（行' + msg.row + '）');
    } catch (e) {
      Logger.log('PAYMENT処理エラー（行' + msg.row + '）: ' + e.message);
    }
    return 'PAYMENT';
  }

  // ---- Step 3.6: SENSITIVE → 感情ケアが必要 → AI回答なし・人が丁寧に対応 ----
  if (templateId === 'SENSITIVE') {
    try {
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.INTENT, 'サービスへの不満・不安の表明');
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.URGENCY, '中');
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.ACTION, '人が丁寧に対応（感情ケア）');

      try {
        syncAIOutputToDailySheet_(msg.row, {
          intentSummary: '🟠 感情ケアが必要 → 人が丁寧に対応',
          draft: '',
          urgency: '中',
          action: '人が丁寧に対応（感情ケア）',
          classification: 'SENSITIVE'
        });
      } catch (_) {}

      Logger.log('感情ケア必要 → 人対応（行' + msg.row + '）');
    } catch (e) {
      Logger.log('SENSITIVE処理エラー（行' + msg.row + '）: ' + e.message);
    }
    return 'SENSITIVE';
  }

  // ---- Step 4: NONE → AI回答生成（顧客情報＋会話履歴＋ナレッジ連携） ----

  var planName = (msg.plan || '').toString().trim();
  if (!planName && customerName) {
    try {
      var customer = findCustomerByName(customerName);
      if (customer) {
        planName = customer.plan;
        setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.PLAN, planName);
      }
    } catch (e) {
      Logger.log('プラン自動取得エラー: ' + e.message);
    }
  }

  var lineUserId = msg.userId || '';
  var customerData = null;
  if (customerName && planName) {
    try {
      customerData = getCustomerData(customerName, planName);
      if (lineUserId && customerData && customerData.found && !customerData.lstepId) {
        setCellValue(customerData.dbSheetName, customerData.row, DB_COL.LSTEP_ID, lineUserId);
      }
    } catch (e) {
      Logger.log('顧客データ取得エラー: ' + e.message);
    }
  }

  // 意図分析（退会検知との連携にも使う）
  var analysis = { intent: '', isCancelIntent: false };
  try {
    analysis = analyzeIntent(customerMessage, config);
    Logger.log('意図分析完了（行' + msg.row + '）: ' + analysis.intent
      + ' / 退会意図: ' + analysis.isCancelIntent);
  } catch (e) {
    Logger.log('意図分析エラー（行' + msg.row + '）: ' + e.message);
  }

  var keywordHit = detectUrgencyKeywords(customerMessage);
  if (keywordHit.isUrgent && analysis.isCancelIntent) {
    try {
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.INTENT, analysis.intent || '解約・退会の意思');
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.URGENCY, '高');
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.ACTION, '至急確認してください');
      Logger.log('退会意図確定（キーワード＋AI一致）→ 赤＋通知（行' + msg.row + '）');

      addCancelInquiry({
        lineName: msg.lineName || '',
        customerName: customerName,
        plan: msg.plan || '',
        message: customerMessage
      });
    } catch (e) {
      Logger.log('退会意図確定後の処理エラー: ' + e.message);
    }
    return 'FALLBACK';
  } else if (keywordHit.isUrgent) {
    Logger.log('キーワード検知あり・AI退会意図なし → 通常AI生成に進む（行' + msg.row + '）: ' + keywordHit.reason);
  } else if (analysis.isCancelIntent) {
    Logger.log('AI退会意図あり・キーワードなし → 通常AI生成に進む（行' + msg.row + '）');
  }

  // ---- AI回答生成 ----
  try {
    var customerInfo = '（顧客情報なし - データベースに未登録のお客様です）';
    if (customerData && customerData.found) {
      customerInfo = formatCustomerInfoForAI(customerData);
    }

    var conversationHistory = '(履歴なし)';
    if (planName && customerName) {
      try {
        var fullLog = getConvLog_(planName, customerName);
        if (fullLog) {
          conversationHistory = trimConvLog_(fullLog, 40);
        }
      } catch (e) {
        Logger.log('会話履歴取得エラー: ' + e.message);
      }
    }

    var knowledgeText = '';
    try {
      var knowledgeResults = searchKnowledge(customerMessage, planName);
      knowledgeText = formatKnowledgeForAI(knowledgeResults);
    } catch (e) {
      Logger.log('ナレッジ検索エラー: ' + e.message);
    }

    var aiResult = generateReplyWithAnalysis(
      customerMessage, customerInfo, conversationHistory,
      config, staffName, knowledgeText, ''
    );

    // サポート対応シート: 意図・緊急度・アクションのみ（AI返信案は書かない）
    setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.INTENT,
      aiResult.intentSummary || analysis.intent || '（要約生成失敗）');
    if (aiResult.urgency) setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.URGENCY, aiResult.urgency);
    if (aiResult.action) setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.ACTION, aiResult.action);

    // 日別シート: AI返信案を含む全情報を出力
    try {
      syncAIOutputToDailySheet_(msg.row, {
        intentSummary: aiResult.intentSummary || analysis.intent || '',
        draft: aiResult.draft || '',
        urgency: aiResult.urgency || '',
        action: aiResult.action || ''
      });
    } catch (dailyErr) {
      Logger.log('日別シートAI反映エラー: ' + dailyErr.message);
    }

    Logger.log('AI回答生成完了（行' + msg.row + '）: タイプ=' + (aiResult.messageType || '?'));
  } catch (e) {
    Logger.log('AI回答生成エラー（行' + msg.row + '）: ' + e.message);
    try {
      setCellValue(SHEET_NAMES.SUPPORT, msg.row, COL.INTENT,
        analysis.intent || '（要約生成失敗）');
    } catch (e2) {
      Logger.log('F列書き込みエラー: ' + e2.message);
    }
  }

  return 'FALLBACK';
}

// ===================================================================
// テンプレート駆動回答（AI分類 + テンプレート出力）
// ===================================================================

/**
 * メッセージをテンプレートカテゴリに分類する
 * プレフィルタ（ルールベース高速判定）→ AI分類の2段階で判定
 * @param {string} message - 受信メッセージ
 * @param {Object} config - 設定オブジェクト
 * @returns {string} テンプレートID（E1 / A1 / CANCEL / NONE）
 */
function classifyForTemplate(message, config) {
  // ---- Pre-filter: ルールベースで明確なケースを高速判定 ----
  var preResult = preFilterTemplate(message);
  if (preResult !== null) {
    Logger.log('プレフィルタ判定: ' + preResult);
    return preResult;
  }

  // ---- AI分類（プレフィルタで判定できなかった場合） ----
  var systemPrompt = 'このメッセージが以下のどれに該当するか判定してください。\n'
    + '確実に該当するもののみ選び、迷ったらNONEを返してください。\n'
    + 'IDのみ出力してください。\n\n'

    + '## E1: 一言応答（お礼・了解のみ）\n'
    + '以下の条件を全て満たす場合のみE1:\n'
    + '- メッセージ全体がお礼・了解・承知・挨拶だけで構成されている\n'
    + '- お礼や了解の後に、質問・報告・要望・情報が一切ない\n'
    + '- 具体的な日時・数字・URL・固有名詞を含まない\n'
    + '- 50文字以内\n\n'

    + 'E1の例: 「ありがとうございます」「承知しました」「了解です」「かしこまりました」\n\n'

    + 'E1ではない例（全てNONE）:\n'
    + '- 「ありがとうございます。〇〇は100件です」→ 報告を含む\n'
    + '- 「了解しました。4/5の9時からお願いします」→ 日程を含む\n'
    + '- 「承知しました。〇〇でお呼びすれば？」→ 質問を含む\n'
    + '- 「ありがとうございます。リスケお願いします」→ 要望を含む\n'
    + '- 「明日17時から了解いたしました」→ 日時確認を含む\n'
    + '- 「面談の予約をしました！」→ 報告を含む\n'
    + '- 「少々お時間ください」→ 要望を含む\n'
    + '- 「3月分の給与について確認できました。問題ありません。ご対応ありがとうございます」→ 確認報告を含む\n'
    + '- 「確認しました。大丈夫です。ありがとうございます」→ 確認報告を含む\n'
    + '- 「問題ありません。ご対応ありがとうございます」→ 確認報告を含む\n'
    + '- 「〇〇の件、了解しました。助かりました」→ 特定の案件への了解\n'
    + '- 50文字超の長文 → 一言ではない\n\n'
    + '★重要: 「確認しました」「問題ありません」「大丈夫です」等の確認・報告が含まれる場合、\n'
    + '  たとえ最後に「ありがとう」が付いていてもE1ではなくNONE。\n'
    + '  具体的な話題（給与、日程、作業等）に言及している場合も必ずNONE。\n\n'

    + '## A1: コースロック解除\n'
    + 'サクセスラーニングの講座が「ロック」「見れない」「開放してほしい」場合のみ。\n'
    + '「ロック」「見れない」「見られない」「開放」「解放」「鍵」のいずれかを含むこと。\n\n'

    + 'A1ではない例（全てNONE）:\n'
    + '- 「〇〇予約」（グルコン予約、合宿予約、1on1予約等）→ 予約\n'
    + '- 「〇〇コースを受けたい」→ 学習相談\n'
    + '- 「設定サポート」→ 設定相談\n'
    + '- 「アクション」→ 意図不明\n\n'

    + '## CANCEL: 解約・退会・返金の意思表示\n'
    + '「解約」「退会」「返金」「辞めたい」「契約終了」等の明確な意思。\n\n'

    + '## PAYMENT: 支払い・契約・料金に関する問い合わせ\n'
    + '料金、費用、支払い方法、分割、契約内容、契約期間、請求に関する質問。\n'
    + '受講料や支払い条件について聞いている場合。\n\n'

    + '## SENSITIVE: サービスへの不満・不信感・感情ケアが必要\n'
    + '「期待と違う」「効果がない」「後悔」「不満」「他のスクールの方が」等。\n'
    + 'サービス自体への不信感や強い感情が含まれるメッセージ。\n'
    + '※学習の悩み（「難しい」「進まない」「やる気が出ない」）はSENSITIVEではなくNONE。\n\n'

    + '## BOOKING_GOAL: ゴール設定1on1の予約希望\n'
    + '「ゴール設定の予約をしたい」「1on1を予約したい」「面談の予約をしたい」等。\n'
    + '※面談リスケ・日程変更はRESCHEDULE。どの面談か不明な場合はNONE。\n\n'

    + '## BOOKING_ORIEN: オリエンテーションの予約希望\n'
    + '「オリエンテーションを予約したい」「オリエンの予約」等。\n\n'

    + '## RESCHEDULE: 面談のリスケ・日程変更・キャンセル\n'
    + '「リスケしたい」「日程変更」「予約を変更したい」「予約をキャンセルしたい」等。\n\n'

    + '## TROUBLE: 不具合・トラブルの報告\n'
    + '「ログインできない」「表示されない」「エラーが出る」「動かない」等。\n'
    + '※学習の悩み（「進め方がわからない」）はTROUBLEではなくNONE。\n\n'

    + '## CONFIRM: 確認が必要な依頼\n'
    + 'セミナーで案内されたプロジェクト・特典の配布依頼。\n'
    + '講師への取り次ぎが必要な内容。\n'
    + 'スタッフが確認してから回答すべき事項。\n\n'

    + '## NONE: 上記以外（デフォルト）\n'
    + '少しでも迷ったらNONE。NONEが最も安全。';

  var classifyConfig = {
    apiKey: config.apiKey,
    model: config.modelClassifier || config.model,
    maxTokens: 10,
    temperature: 0.1
  };

  try {
    var response = callOpenAI(systemPrompt, message, classifyConfig);
    var id = response.trim().toUpperCase();
    if (['E1', 'A1', 'CANCEL', 'PAYMENT', 'SENSITIVE', 'BOOKING_GOAL', 'BOOKING_ORIEN', 'RESCHEDULE', 'TROUBLE', 'CONFIRM'].indexOf(id) !== -1) {
      return id;
    }
    return 'NONE';
  } catch (e) {
    Logger.log('テンプレート分類エラー: ' + e.message);
    return 'NONE';
  }
}

/**
 * ルールベースのプレフィルタ
 * CANCEL確定 / E1確定 / E1除外 を高速に判定し、誤分類を防止する
 * @param {string} message - 受信メッセージ
 * @returns {string|null} テンプレートID or null（AI判定に回す）
 */
function preFilterTemplate(message) {
  if (!message) return null;
  var msg = message.trim();

  // ---- メディアラベル（画像・動画・スタンプ等）→ スキップ ----
  if (/^(\u{1F4F7}|\u{1F3A5}|\u{1F3B5}|\u{1F4CE}|\u{1F600})\s/u.test(msg)) return 'NONE';

  // ---- CANCEL: 解約・退会・返金に関するメッセージ ----
  if (/^(解約|退会|返金)$/.test(msg)) return 'CANCEL';
  if (/解約したい|退会したい|解約を希望|退会を希望|解約手続き|途中解約|解約に伴う/.test(msg)) return 'CANCEL';
  if (/返金額|返金方法|解約手数料|解約後/.test(msg)) return 'CANCEL';
  if ((/辞めたい|やめたい|辞めます|やめます/.test(msg))
      && !(/仕事|会社|転職|バイト|パート|職場|今の/.test(msg))) return 'CANCEL';
  if (/続けられない|続けたくない|継続が難しい|継続できない/.test(msg)) return 'CANCEL';
  if (/支払いが厳しい|支払いが難しい|払えない|払っていけない/.test(msg)) return 'CANCEL';
  if (/休会したい|休会を希望/.test(msg)) return 'CANCEL';
  if (/クーリングオフ|クーリング・オフ/.test(msg)) return 'CANCEL';

  // ---- PAYMENT: スキルプラスの受講料・契約に関する問い合わせ → 人対応 ----
  // ※フリーランスの案件料金・給与の相談は除外（AIに回す）
  if (/支払い方法|分割払い|分割でき|月謝/.test(msg)) return 'PAYMENT';
  if (/契約内容|契約期間|契約条件|受講期間|受講料/.test(msg)) return 'PAYMENT';
  if (/請求書|領収書|振込先|口座/.test(msg)) return 'PAYMENT';
  if ((/料金|費用|値段|月額|年額|金額/.test(msg))
      && !(/案件|クライアント|見積.{0,3}(出|作|書)|納品|受注|フリーランス|副業|単価/.test(msg))) {
    return 'PAYMENT';
  }

  // ---- SENSITIVE: サービスへの不満・不信感 → 人が丁寧に対応 ----
  if (/期待と違|思っていたのと違|思ってたのと違|イメージと違/.test(msg)) return 'SENSITIVE';
  if (/話が違|聞いていたのと違|聞いてたのと違|説明と違/.test(msg)) return 'SENSITIVE';
  if (/効果がない|効果を感じない|効果が出ない|意味がない|意味を感じない/.test(msg)) return 'SENSITIVE';
  if (/無駄だった|後悔|騙された気分|裏切られた|不信感|信用でき|信頼でき/.test(msg)) return 'SENSITIVE';
  if (/他のスクール|他のサービス|別のスクール|乗り換え/.test(msg)) return 'SENSITIVE';
  if (/不満|苦情|改善してほしい|改善して欲しい/.test(msg)) return 'SENSITIVE';
  if (/お金だけ取|高い(だけ|のに)|払った(のに|意味)/.test(msg)) return 'SENSITIVE';

  // ---- A1: コースロック解除 ----
  if (/ロック(され|して|が)|見れない|見られない|開放して|解放して|鍵がかかっ/.test(msg)) return 'A1';

  // ---- BOOKING: 面談・予約の依頼 ----
  if (/ゴール設定.{0,5}(予約|1on1|取り|したい|受けたい)|1on1.{0,5}(予約|取り|したい)/.test(msg)) return 'BOOKING_GOAL';
  if (/オリエンテーション.{0,5}(予約|取り|したい)|オリエン.{0,5}(予約|取り|したい)/.test(msg)) return 'BOOKING_ORIEN';
  if (/リスケ|日程変更|予約(を)?変更|予約(を)?キャンセル/.test(msg)) return 'RESCHEDULE';

  // ---- TROUBLE: 不具合・トラブルの報告（丁寧語「〜ません」も対応） ----
  if (/ログイン.{0,5}(できな|できませ)/.test(msg)) return 'TROUBLE';
  if (/表示.{0,3}(されな|されませ)|開(かな|きませ|けな|けませ)/.test(msg)) return 'TROUBLE';
  if (/エラー(が|に|で)|エラーメッセージ|エラー画面/.test(msg)) return 'TROUBLE';
  if (/動(かな|きませ)|フリーズ|固まる|固まって|映(らな|りませ)|再生.{0,3}(できな|できませ)/.test(msg)) return 'TROUBLE';

  // ---- CONFIRM: 確認が必要な依頼（配布、特典、講師確認等）----
  if (/プロジェクト.{0,5}(配布|ください|いただ|欲しい|ほしい|もらえ)/.test(msg)) return 'CONFIRM';
  if (/ファイル.{0,5}(配布|ください|いただ|欲しい|ほしい|もらえ)/.test(msg)
      && /セミナー|講座|レッスン|講師/.test(msg)) return 'CONFIRM';
  if (/特典.{0,5}(ください|いただ|欲しい|ほしい|もらえ|確認|教え)/.test(msg)) return 'CONFIRM';

  // ---- E1にしない安全ガード（1つでも該当すればAI判定に回す） ----
  if (msg.length > 50) return null;
  if (msg.indexOf('\uFF1F') !== -1 || msg.indexOf('?') !== -1) return null;
  if (/予約|変更|キャンセル|面談|グルコン|セミナー|合宿|ブートキャンプ|ワークシート|カレンダー|アーカイブ|サポート/.test(msg)) return null;
  if (/\d+[時日月]|午前|午後/.test(msg)) return null;
  if (/給与|報酬|振込|入金|支払|請求|見積|納品|契約|費用|料金/.test(msg)) return null;
  if (/確認でき|確認しま|確認いた|問題あり|問題ない|問題なし|問題ござ|大丈夫/.test(msg)) return null;
  if (/修正|完了し|対応し|送付|提出|受領|報告/.test(msg)) return null;
  if (/解約|退会|返金/.test(msg)) return 'CANCEL';
  if (/辞め/.test(msg) && !(/仕事|会社|転職|バイト|パート|職場|今の/.test(msg))) return 'CANCEL';
  if (/https?:\/\//.test(msg)) return null;

  // ---- E1確定: 一言フレーズのみで構成されたメッセージ ----
  var e1Phrases = [
    '引き続きよろしくお願いいたします', '引き続きよろしくお願いします', '引き続きよろしくお願い致します',
    'よろしくお願いいたします', 'よろしくお願い致します', 'よろしくお願いします',
    'お願いいたします', 'お願いします',
    'ありがとうございました', 'ありがとうございます', 'ありがとう',
    '承知いたしました', '承知致しました', '承知しました',
    '了解いたしました', '了解致しました', '了解しました', '了解です',
    'かしこまりました',
    'わかりました', '分かりました', '分りました',
    'お世話になっております',
    'こちらこそ', '本当に', 'ご丁寧に',
    'ご返信', '返信', 'お返事', 'ご連絡', 'ご対応', '対応', 'いつも', '引き続き'
  ];

  var stripped = msg;
  for (var i = 0; i < e1Phrases.length; i++) {
    while (stripped.indexOf(e1Phrases[i]) !== -1) {
      stripped = stripped.replace(e1Phrases[i], '');
    }
  }
  stripped = stripped.replace(/[^\u3040-\u309F\u30A0-\u30FF\u4E00-\u9FAF\u3400-\u4DBFa-zA-Z0-9]/g, '').trim();

  if (stripped.length === 0) return 'E1';

  // ---- 判定できない → AI分類に回す ----
  return null;
}

/**
 * テンプレートIDに対応する回答を取得し、担当者名・リンクを埋めて返す
 * @param {string} templateId - テンプレートID
 * @param {string} staffName - 署名に使う担当者名
 * @param {string} [plan] - 顧客のプラン名（リンク取得用）
 * @returns {Object|null} { reply, intent, urgency, action }
 */
function getTemplateReply(templateId, staffName, plan) {
  var templates = {
    'E1': {
      reply: 'ご返信ありがとうございます✨\n\n'
        + 'またいつでもお気軽にご連絡ください☺️\n\n'
        + '引き続きよろしくお願いします😊\n'
        + '{担当者名}',
      intent: 'お礼・挨拶',
      urgency: '低',
      action: 'そのまま返信'
    },
    'A1': {
      reply: 'ご連絡ありがとうございます✨\n\n'
        + '下記リンクから全コースを一括で解放できますので\n'
        + 'まずはこちらをお試しください🙏\n\n'
        + '{コース開放リンク}\n\n'
        + '解放後もロックのままの場合は、\n'
        + '該当コース画面のスクショを送ってください🙇\n\n'
        + '引き続きよろしくお願いします😊\n'
        + '{担当者名}',
      intent: 'コースロック解除の依頼',
      urgency: '低',
      action: 'そのまま返信'
    },
    'BOOKING_GOAL': {
      reply: 'ご連絡ありがとうございます✨\n\n'
        + 'ゴール設定1on1のご予約はこちらからお願いします🙏\n\n'
        + '{ゴール設定1on1リンク}\n\n'
        + 'ご都合の良い日時でお取りください😊\n\n'
        + '{担当者名}',
      intent: 'ゴール設定1on1の予約希望',
      urgency: '低',
      action: 'そのまま返信'
    },
    'BOOKING_ORIEN': {
      reply: 'ご連絡ありがとうございます✨\n\n'
        + 'オリエンテーションのご予約はこちらからお願いします🙏\n\n'
        + '{オリエンテーションリンク}\n\n'
        + 'ご都合の良い日時でお取りください😊\n\n'
        + '{担当者名}',
      intent: 'オリエンテーションの予約希望',
      urgency: '低',
      action: 'そのまま返信'
    },
    'RESCHEDULE': {
      reply: 'ご連絡ありがとうございます🙏\n\n'
        + '日程変更について承知しました。\n'
        + 'ご希望の日時を教えていただけますか？\n\n'
        + '下記の予約ページから取り直していただくことも可能です😊\n\n'
        + '{担当者名}',
      intent: '面談リスケ・日程変更',
      urgency: '低',
      action: '希望日確認 or 予約ページ案内'
    },
    'TROUBLE': {
      reply: 'ご連絡ありがとうございます🙏\n\n'
        + '状況を確認させていただきたいので、\n'
        + '該当画面のスクリーンショットを送っていただけますか？📸\n\n'
        + 'また、以下も教えていただけると助かります：\n'
        + '・いつ頃から発生していますか？\n'
        + '・スマホ/PCどちらでしょうか？\n\n'
        + 'お手数おかけしますが、よろしくお願いします😊\n\n'
        + '{担当者名}',
      intent: '不具合・トラブルの報告',
      urgency: '中',
      action: 'スクショ待ち → 確認後対応'
    },
    'CONFIRM': {
      reply: 'ご連絡ありがとうございます！\n\n'
        + 'こちらで確認してご案内しますね🙏\n'
        + '少しお待ちください！\n\n'
        + '{担当者名}',
      intent: '確認が必要な依頼',
      urgency: '低',
      action: '確認してから回答'
    }
  };

  var tmpl = templates[templateId];
  if (!tmpl) return null;

  var reply = tmpl.reply.replace(/\n?\{担当者名\}/g, staffName ? '\n' + staffName : '');

  if (reply.indexOf('{コース開放リンク}') !== -1) {
    reply = reply.replace(/\{コース開放リンク\}/g, getCourseUnlockUrl_());
  }
  if (reply.indexOf('{ゴール設定1on1リンク}') !== -1) {
    reply = reply.replace(/\{ゴール設定1on1リンク\}/g, getOpsLink_('ゴール設定1on1', plan));
  }
  if (reply.indexOf('{オリエンテーションリンク}') !== -1) {
    reply = reply.replace(/\{オリエンテーションリンク\}/g, getOpsLink_('オリエンテーション', plan));
  }

  return {
    reply: reply,
    intent: tmpl.intent,
    urgency: tmpl.urgency,
    action: tmpl.action
  };
}

/**
 * 選択行のみを処理する（1件だけ処理したい場合）
 * サポート対応シートでも日別シートでも動作する
 */
function processSelectedRow() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  // 日別シート（yyyy/MM/dd形式）かどうかを判定
  var isDailySheet = /^\d{4}\/\d{2}\/\d{2}$/.test(sheetName);

  if (sheetName !== SHEET_NAMES.SUPPORT && !isDailySheet) {
    SpreadsheetApp.getUi().alert(
      '「' + SHEET_NAMES.SUPPORT + '」シートまたは日別シート（yyyy/MM/dd）で\n'
      + '処理したい行を選択してから実行してください。'
    );
    return;
  }

  var activeRow = sheet.getActiveRange().getRow();
  if (activeRow < 2) {
    SpreadsheetApp.getUi().alert('ヘッダー行は処理できません。データ行を選択してください。');
    return;
  }

  if (isDailySheet) {
    processDailySheetRow_(sheet, activeRow);
  } else {
    processSupportSheetRow_(sheet, activeRow);
  }
}

/**
 * サポート対応シートの選択行を処理する
 */
function processSupportSheetRow_(sheet, activeRow) {
  var config = getConfig();
  var rowData = sheet.getRange(activeRow, 1, 1, TOTAL_COLS).getValues()[0];

  if (rowData[COL.DRAFT - 1]) {
    var ui = SpreadsheetApp.getUi();
    var overwrite = ui.alert(
      '確認',
      'この行には既に回答案があります。\n上書きしますか？',
      ui.ButtonSet.YES_NO
    );
    if (overwrite !== ui.Button.YES) return;
  }

  var msg = {
    row: activeRow,
    plan: rowData[COL.PLAN - 1],
    timestamp: rowData[COL.TIMESTAMP - 1],
    customerName: rowData[COL.NAME - 1],
    lineName: rowData[COL.LINE_NAME - 1],
    message: rowData[COL.MESSAGE - 1],
    staff: rowData[COL.STAFF - 1]
  };

  try {
    var result = processSingleMessage(msg, config);
    var label = result === 'TEMPLATE' ? 'テンプレート回答' :
                result === 'CANCEL' ? '解約検知（手動対応）' : 'AI回答案';
    SpreadsheetApp.getUi().alert(
      '「' + msg.customerName + '」さん: ' + label + ' を出力しました。'
    );
  } catch (e) {
    SpreadsheetApp.getUi().alert('エラーが発生しました:\n' + e.message);
  }
}

/**
 * 日別シートの選択行を処理してAI回答を生成する
 */
function processDailySheetRow_(sheet, activeRow) {
  var rowData = sheet.getRange(activeRow, 1, 1, DAILY_TOTAL_COLS).getValues()[0];
  var aiReply = rowData[DAILY_COL.AI_REPLY - 1];

  if (aiReply) {
    var ui = SpreadsheetApp.getUi();
    var overwrite = ui.alert(
      '確認',
      'この行には既にAI回答案があります。\n上書きしますか？',
      ui.ButtonSet.YES_NO
    );
    if (overwrite !== ui.Button.YES) return;
  }

  var customerName = String(rowData[DAILY_COL.NAME - 1] || '').trim();
  var message = String(rowData[DAILY_COL.MESSAGE - 1] || '').trim();
  var plan = String(rowData[DAILY_COL.PLAN - 1] || '').trim();
  var staff = String(rowData[DAILY_COL.STAFF - 1] || '').trim();
  var userId = String(rowData[DAILY_COL.USER_ID - 1] || '').trim();
  var direction = String(rowData[DAILY_COL.NOTES - 1] || '').trim();

  if (!message) {
    SpreadsheetApp.getUi().alert('問い合わせ内容が空です。');
    return;
  }

  // 同一顧客の未返信メッセージを全て収集して結合
  var combinedMessage = gatherUnrepliedMessages_(sheet, activeRow, customerName, plan, userId);

  // ---- 安全分類チェック: CANCEL/PAYMENT/SENSITIVE は AI生成をスキップ ----
  var safetyCheck = preFilterTemplate(combinedMessage);
  if (safetyCheck === 'CANCEL' || safetyCheck === 'PAYMENT' || safetyCheck === 'SENSITIVE') {
    var safetyLabels = {
      'CANCEL':    { emoji: '🔴', label: '解約・退会の意思', urgency: '高', action: '上長に相談推奨' },
      'PAYMENT':   { emoji: '💰', label: '支払い・契約の問い合わせ', urgency: '中', action: '人が確認して回答' },
      'SENSITIVE': { emoji: '🟠', label: '感情ケアが必要な問い合わせ', urgency: '中', action: '人が丁寧に対応' }
    };
    var safetyInfo = safetyLabels[safetyCheck];
    var safetyIntent = safetyInfo.emoji + ' ' + safetyInfo.label + ' → ' + safetyInfo.action;
    sheet.getRange(activeRow, DAILY_COL.INTENT).setValue(safetyIntent);
    applyClassificationColor_(sheet, activeRow, safetyCheck);
    try { sheet.setRowHeightsForced(activeRow, 1, DAILY_ROW_HEIGHT); } catch (_) { sheet.setRowHeight(activeRow, DAILY_ROW_HEIGHT); }
    sheet.getRange(activeRow, 1, 1, DAILY_TOTAL_COLS).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    SpreadsheetApp.getUi().alert('「' + customerName + '」さん: ' + safetyInfo.label + '（人対応が必要です）');
    return;
  }

  // モニター案件ルーティング（日別シート）
  var monitorResult = detectMonitorCase(combinedMessage);
  if (monitorResult && monitorResult.staff) {
    staff = monitorResult.staff;
    sheet.getRange(activeRow, DAILY_COL.STAFF).setValue(monitorResult.staff);
  }

  try {
    var result = generateDailyReply_(combinedMessage, customerName, plan, staff, direction);
    sheet.getRange(activeRow, DAILY_COL.AI_REPLY).setValue(result.draft);

    var intentDisplay = result.intentSummary || '';
    if (monitorResult) {
      var subLabel = monitorResult.subType === 'feedback' ? 'フィードバック → 小澤'
                   : monitorResult.subType === 'financial' ? '金銭面 → 中野'
                   : '→ ' + (staff || '返信担当者');
      intentDisplay = '📋 モニター案件（' + subLabel + '）\n' + intentDisplay;
    }
    if (result.urgency === '高') intentDisplay = '🔴 ' + intentDisplay;
    if (result.action) intentDisplay += '\n→ ' + result.action;
    sheet.getRange(activeRow, DAILY_COL.INTENT).setValue(intentDisplay);

    try { sheet.setRowHeightsForced(activeRow, 1, DAILY_ROW_HEIGHT); } catch (_) { sheet.setRowHeight(activeRow, DAILY_ROW_HEIGHT); }
    sheet.getRange(activeRow, 1, 1, DAILY_TOTAL_COLS).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

    if (result.urgency === '高') {
      sheet.getRange(activeRow, 1, 1, DAILY_TOTAL_COLS)
        .setBackground('#cc0000').setFontColor('#ffffff').setFontWeight('bold');
    }

    SpreadsheetApp.getUi().alert(
      '「' + customerName + '」さん: AI回答案を出力しました。'
    );
  } catch (e) {
    SpreadsheetApp.getUi().alert('エラーが発生しました:\n' + e.message);
  }
}

/**
 * 同一顧客の未返信メッセージを時系列で結合する
 * 複数メッセージがある場合は番号付きで結合し、文脈を保持する
 */
function gatherUnrepliedMessages_(sheet, currentRow, customerName, plan, userId) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return String(sheet.getRange(currentRow, DAILY_COL.MESSAGE).getValue()).trim();

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_TOTAL_COLS).getValues();
  var messages = [];

  for (var i = 0; i < data.length; i++) {
    var r = i + 2;
    var replied = data[i][DAILY_COL.REPLIED - 1];
    if (replied === true) continue;

    var rowUid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    var rowName = String(data[i][DAILY_COL.NAME - 1]).trim();
    var rowPlan = String(data[i][DAILY_COL.PLAN - 1]).trim();
    var rowMsg = String(data[i][DAILY_COL.MESSAGE - 1]).trim();
    var rowTs = data[i][DAILY_COL.TIMESTAMP - 1];

    if (!rowMsg) continue;

    var isSame = false;
    if (userId && rowUid && userId === rowUid) isSame = true;
    else if (rowName === customerName && rowPlan === plan) isSame = true;

    if (isSame) {
      var tsStr = '';
      if (rowTs instanceof Date) {
        tsStr = Utilities.formatDate(rowTs, 'Asia/Tokyo', 'HH:mm');
      } else if (rowTs) {
        try { tsStr = Utilities.formatDate(new Date(rowTs), 'Asia/Tokyo', 'HH:mm'); } catch (_) {}
      }
      messages.push({ row: r, time: tsStr, text: rowMsg });
    }
  }

  if (messages.length <= 1) {
    return String(sheet.getRange(currentRow, DAILY_COL.MESSAGE).getValue()).trim();
  }

  var combined = '【この顧客から' + messages.length + '件の未返信メッセージがあります。全て読んで1通で回答してください】\n\n';
  for (var m = 0; m < messages.length; m++) {
    combined += '(' + (m + 1) + ') ' + (messages[m].time ? '[' + messages[m].time + '] ' : '') + messages[m].text + '\n\n';
  }

  return combined;
}

// ===================================================================
// 選択行のAI回答を再生成（確認なしで上書き）
// ===================================================================

function regenerateSelectedRowAI() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert('日別シート（YYYY/MM/DD形式）を開いてから実行してください。');
    return;
  }

  var activeRow = sheet.getActiveRange().getRow();
  if (activeRow < 2) {
    SpreadsheetApp.getUi().alert('データ行を選択してください。');
    return;
  }

  var rowData = sheet.getRange(activeRow, 1, 1, DAILY_TOTAL_COLS).getValues()[0];
  var customerName = String(rowData[DAILY_COL.NAME - 1] || '').trim();
  var plan = String(rowData[DAILY_COL.PLAN - 1] || '').trim();
  var staff = String(rowData[DAILY_COL.STAFF - 1] || '').trim();
  var userId = String(rowData[DAILY_COL.USER_ID - 1] || '').trim();
  var message = String(rowData[DAILY_COL.MESSAGE - 1] || '').trim();
  var notesDirection = String(rowData[DAILY_COL.NOTES - 1] || '').trim();
  var intentDirection = String(rowData[DAILY_COL.INTENT - 1] || '').trim();

  if (!message) {
    SpreadsheetApp.getUi().alert('問い合わせ内容が空です。');
    return;
  }

  // 方向性の取得: O列（対応中メモ）を優先、J列（意図/緊急度）も読む
  // J列のAI自動生成パターン（→や🔴で始まるもの）は除外
  var direction = notesDirection;
  if (!direction && intentDirection) {
    var isAutoGenerated = /^[🔴📋]/.test(intentDirection) || /^→/.test(intentDirection)
      || /→\s/.test(intentDirection);
    if (!isAutoGenerated) {
      direction = intentDirection;
    }
  }

  var combinedMessage = gatherUnrepliedMessages_(sheet, activeRow, customerName, plan, userId);

  try {
    var result = generateDailyReply_(combinedMessage, customerName, plan, staff, direction);
    sheet.getRange(activeRow, DAILY_COL.AI_REPLY).setValue(result.draft);

    var intentDisplay = result.intentSummary || '';
    if (result.urgency === '高') intentDisplay = '🔴 ' + intentDisplay;
    if (result.action) intentDisplay += '\n→ ' + result.action;
    sheet.getRange(activeRow, DAILY_COL.INTENT).setValue(intentDisplay);

    try { sheet.setRowHeightsForced(activeRow, 1, DAILY_ROW_HEIGHT); } catch (_) { sheet.setRowHeight(activeRow, DAILY_ROW_HEIGHT); }
    sheet.getRange(activeRow, 1, 1, DAILY_TOTAL_COLS).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

    var label = direction ? '（方向性: ' + direction.substring(0, 20) + '...）' : '';
    SpreadsheetApp.getActiveSpreadsheet().toast(customerName + 'さんのAI回答を再生成しました' + label, '完了', 3);
  } catch (e) {
    SpreadsheetApp.getUi().alert('エラー:\n' + e.message);
  }
}

// ===================================================================
// 未返信のAI回答を一括再生成
// ===================================================================

function regenerateUnrepliedAI() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert('日別シート（YYYY/MM/DD形式）を開いてから実行してください。');
    return;
  }

  var props = PropertiesService.getScriptProperties();
  var resumeKey = 'regen_resume_' + sheetName;
  var resumeIndex = parseInt(props.getProperty(resumeKey)) || 0;

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('データがありません。');
    return;
  }

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_TOTAL_COLS).getValues();

  var customerLatestRow = {};
  for (var i = 0; i < data.length; i++) {
    var message = String(data[i][DAILY_COL.MESSAGE - 1] || '').trim();
    var replied = data[i][DAILY_COL.REPLIED - 1];
    if (!message || replied === true) continue;

    var uid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    var name = String(data[i][DAILY_COL.NAME - 1]).trim();
    var plan = String(data[i][DAILY_COL.PLAN - 1]).trim();
    var key = (uid || name) + '|' + plan;
    customerLatestRow[key] = i + 2;
  }

  var targets = [];
  for (var k in customerLatestRow) {
    targets.push(customerLatestRow[k]);
  }
  targets.sort(function(a, b) { return a - b; });

  if (targets.length === 0) {
    props.deleteProperty(resumeKey);
    SpreadsheetApp.getUi().alert('未返信のメッセージはありません。');
    return;
  }

  if (resumeIndex === 0) {
    var confirm = SpreadsheetApp.getUi().alert(
      'AI回答を再生成',
      '未返信の ' + targets.length + ' 名分のAI回答を再生成します。\n'
      + '（既存のAI回答は上書きされます）\n\n続行しますか？',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (confirm !== SpreadsheetApp.getUi().Button.YES) return;
  } else {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      '前回の続きから再開します（' + resumeIndex + '/' + targets.length + '件目〜）', '自動再開', 3
    );
  }

  var success = 0;
  var errors = [];
  var startTime = new Date().getTime();

  for (var t = resumeIndex; t < targets.length; t++) {
    if (new Date().getTime() - startTime > 280000) {
      props.setProperty(resumeKey, String(t));
      scheduleRegenContinuation_();
      SpreadsheetApp.getActiveSpreadsheet().toast(
        t + '/' + targets.length + '件完了。残りは10秒後に自動で再開します。',
        '一時中断', 5
      );
      return;
    }

    var row = targets[t];
    var rowData = sheet.getRange(row, 1, 1, DAILY_TOTAL_COLS).getValues()[0];
    var customerName = String(rowData[DAILY_COL.NAME - 1] || '').trim();
    var plan = String(rowData[DAILY_COL.PLAN - 1] || '').trim();
    var staff = String(rowData[DAILY_COL.STAFF - 1] || '').trim();
    var userId = String(rowData[DAILY_COL.USER_ID - 1] || '').trim();

    var combinedMessage = gatherUnrepliedMessages_(sheet, row, customerName, plan, userId);
    var rowDirection = String(rowData[DAILY_COL.NOTES - 1] || '').trim();

    try {
      var result = generateDailyReply_(combinedMessage, customerName, plan, staff, rowDirection);
      sheet.getRange(row, DAILY_COL.AI_REPLY).setValue(result.draft);

      var intentDisplay = result.intentSummary || '';
      if (result.urgency === '高') intentDisplay = '🔴 ' + intentDisplay;
      if (result.action) intentDisplay += '\n→ ' + result.action;
      sheet.getRange(row, DAILY_COL.INTENT).setValue(intentDisplay);

      success++;
    } catch (e) {
      errors.push(customerName + ': ' + e.message);
    }

    if (t < targets.length - 1) Utilities.sleep(1000);
  }
  props.deleteProperty(resumeKey);
  cleanupRegenTriggers_();

  var summary = '再生成完了: ' + success + '/' + targets.length + '名';
  if (errors.length > 0) summary += '\nエラー: ' + errors.length + '件\n' + errors.slice(0, 5).join('\n');
  SpreadsheetApp.getUi().alert(summary);
}

function scheduleRegenContinuation_() {
  cleanupRegenTriggers_();
  ScriptApp.newTrigger('continueRegenUnrepliedAI_')
    .timeBased()
    .after(10000)
    .create();
}

function continueRegenUnrepliedAI_() {
  cleanupRegenTriggers_();

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();

  // 日別シートを見つける（プロパティキーから）
  var allProps = props.getProperties();
  var sheetName = '';
  for (var key in allProps) {
    if (key.indexOf('regen_resume_') === 0) {
      sheetName = key.replace('regen_resume_', '');
      break;
    }
  }
  if (!sheetName) return;

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) { props.deleteProperty('regen_resume_' + sheetName); return; }

  var resumeKey = 'regen_resume_' + sheetName;
  var resumeIndex = parseInt(props.getProperty(resumeKey)) || 0;

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { props.deleteProperty(resumeKey); return; }

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_TOTAL_COLS).getValues();

  var customerLatestRow = {};
  for (var i = 0; i < data.length; i++) {
    var message = String(data[i][DAILY_COL.MESSAGE - 1] || '').trim();
    var replied = data[i][DAILY_COL.REPLIED - 1];
    if (!message || replied === true) continue;
    var uid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    var name = String(data[i][DAILY_COL.NAME - 1]).trim();
    var plan = String(data[i][DAILY_COL.PLAN - 1]).trim();
    var key = (uid || name) + '|' + plan;
    customerLatestRow[key] = i + 2;
  }

  var targets = [];
  for (var k in customerLatestRow) { targets.push(customerLatestRow[k]); }
  targets.sort(function(a, b) { return a - b; });

  if (resumeIndex >= targets.length) {
    props.deleteProperty(resumeKey);
    return;
  }

  var success = 0;
  var startTime = new Date().getTime();

  for (var t = resumeIndex; t < targets.length; t++) {
    if (new Date().getTime() - startTime > 280000) {
      props.setProperty(resumeKey, String(t));
      scheduleRegenContinuation_();
      Logger.log('再生成: ' + t + '/' + targets.length + '件完了。自動再開をスケジュール。');
      return;
    }

    var row = targets[t];
    var rowData = sheet.getRange(row, 1, 1, DAILY_TOTAL_COLS).getValues()[0];
    var customerName = String(rowData[DAILY_COL.NAME - 1] || '').trim();
    var plan = String(rowData[DAILY_COL.PLAN - 1] || '').trim();
    var staff = String(rowData[DAILY_COL.STAFF - 1] || '').trim();
    var userId = String(rowData[DAILY_COL.USER_ID - 1] || '').trim();

    var combinedMessage = gatherUnrepliedMessages_(sheet, row, customerName, plan, userId);
    var rowDirection = String(rowData[DAILY_COL.NOTES - 1] || '').trim();

    try {
      var result = generateDailyReply_(combinedMessage, customerName, plan, staff, rowDirection);
      sheet.getRange(row, DAILY_COL.AI_REPLY).setValue(result.draft);
      var intentDisplay = result.intentSummary || '';
      if (result.urgency === '高') intentDisplay = '🔴 ' + intentDisplay;
      if (result.action) intentDisplay += '\n→ ' + result.action;
      sheet.getRange(row, DAILY_COL.INTENT).setValue(intentDisplay);
      success++;
    } catch (e) {
      Logger.log('再生成エラー（行' + row + '）: ' + e.message);
    }

    if (t < targets.length - 1) Utilities.sleep(1000);
  }

  props.deleteProperty(resumeKey);
  Logger.log('再生成: 全件完了（' + success + '件）');
}

function cleanupRegenTriggers_() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'continueRegenUnrepliedAI_') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

// ===================================================================
// 日別シート一括AI回答生成
// ===================================================================

/**
 * 現在開いている日別シートの未処理メッセージに一括でAI回答を生成する
 * メニューから実行する
 */
function processDailySheetMessages() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var sheetName = sheet.getName();

  if (!/^\d{4}\/\d{2}\/\d{2}$/.test(sheetName)) {
    SpreadsheetApp.getUi().alert(
      '日別シート（yyyy/MM/dd形式のタブ）を開いてから実行してください。\n'
      + '現在のシート: ' + sheetName
    );
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('このシートにデータがありません。');
    return;
  }

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_TOTAL_COLS).getValues();

  // 同一顧客の最新行のみを処理対象にする（重複回答を防止）
  var customerLatestRow = {};
  for (var i = 0; i < data.length; i++) {
    var message = String(data[i][DAILY_COL.MESSAGE - 1] || '').trim();
    var aiReply = String(data[i][DAILY_COL.AI_REPLY - 1] || '').trim();
    var replied = data[i][DAILY_COL.REPLIED - 1];

    if (!message || replied === true) continue;

    var uid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    var name = String(data[i][DAILY_COL.NAME - 1]).trim();
    var plan = String(data[i][DAILY_COL.PLAN - 1]).trim();
    var key = (uid || name) + '|' + plan;

    if (!aiReply) {
      customerLatestRow[key] = i + 2;
    }
  }

  var targets = [];
  var seen = {};
  for (var k in customerLatestRow) {
    var row = customerLatestRow[k];
    if (!seen[row]) {
      targets.push(row);
      seen[row] = true;
    }
  }

  if (targets.length === 0) {
    SpreadsheetApp.getUi().alert('AI回答が未生成のメッセージはありません。');
    return;
  }

  var ui = SpreadsheetApp.getUi();
  var confirm = ui.alert(
    '一括AI回答生成',
    '「' + sheetName + '」シートの未処理メッセージ ' + targets.length + ' 件に\n'
    + 'AI回答案を一括生成しますか？',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  var config = getConfig();
  var successCount = 0;
  var errorCount = 0;
  var errors = [];

  for (var t = 0; t < targets.length; t++) {
    var row = targets[t];
    var rowData = sheet.getRange(row, 1, 1, DAILY_TOTAL_COLS).getValues()[0];
    var customerName = String(rowData[DAILY_COL.NAME - 1] || '').trim();
    var plan = String(rowData[DAILY_COL.PLAN - 1] || '').trim();
    var staff = String(rowData[DAILY_COL.STAFF - 1] || '').trim();
    var userId = String(rowData[DAILY_COL.USER_ID - 1] || '').trim();

    var combinedMessage = gatherUnrepliedMessages_(sheet, row, customerName, plan, userId);
    var rowDirection = String(rowData[DAILY_COL.NOTES - 1] || '').trim();

    // 安全分類チェック: CANCEL/PAYMENT/SENSITIVE は AI生成をスキップして色付け
    var batchSafety = preFilterTemplate(combinedMessage);
    if (batchSafety === 'CANCEL' || batchSafety === 'PAYMENT' || batchSafety === 'SENSITIVE') {
      var batchLabels = {
        'CANCEL':    { emoji: '🔴', label: '解約・退会の意思', action: '上長に相談推奨' },
        'PAYMENT':   { emoji: '💰', label: '支払い・契約の問い合わせ', action: '人が確認して回答' },
        'SENSITIVE': { emoji: '🟠', label: '感情ケアが必要', action: '人が丁寧に対応' }
      };
      var bl = batchLabels[batchSafety];
      sheet.getRange(row, DAILY_COL.INTENT).setValue(bl.emoji + ' ' + bl.label + ' → ' + bl.action);
      applyClassificationColor_(sheet, row, batchSafety);
      successCount++;
      Logger.log('安全分類検知（行' + row + '）: ' + batchSafety + ' → AI生成スキップ');
      if (t < targets.length - 1) Utilities.sleep(200);
      continue;
    }

    try {
      var result = generateDailyReply_(combinedMessage, customerName, plan, staff, rowDirection);

      sheet.getRange(row, DAILY_COL.AI_REPLY).setValue(result.draft);

      var intentDisplay = result.intentSummary || '';
      if (result.urgency === '高') intentDisplay = '🔴 ' + intentDisplay;
      if (result.action) intentDisplay += '\n→ ' + result.action;
      sheet.getRange(row, DAILY_COL.INTENT).setValue(intentDisplay);

      if (result.urgency === '高') {
        sheet.getRange(row, 1, 1, DAILY_TOTAL_COLS)
          .setBackground('#cc0000').setFontColor('#ffffff').setFontWeight('bold');
      }

      successCount++;
      Logger.log('日別シートAI生成完了: 行' + row + ' (' + customerName + ')');
    } catch (e) {
      errorCount++;
      errors.push('行' + row + '（' + customerName + '）: ' + e.message);
      Logger.log('日別シートAI生成エラー（行' + row + '）: ' + e.message);
    }

    if (t < targets.length - 1) {
      Utilities.sleep(1000);
    }
  }

  var resultMessage = '「' + sheetName + '」一括AI生成完了\n\n'
    + '成功: ' + successCount + '件\n'
    + 'エラー: ' + errorCount + '件';
  if (errors.length > 0) {
    resultMessage += '\n\n【エラー詳細】\n' + errors.join('\n');
  }
  SpreadsheetApp.getUi().alert(resultMessage);
}

/**
 * 日別シートの1行からAI回答を生成する共通関数
 * 顧客情報・会話履歴・ナレッジを取得してgenerateReplyWithAnalysisを呼ぶ
 * @param {string} message - 受信メッセージ
 * @param {string} customerName - 顧客名
 * @param {string} plan - プラン名
 * @param {string} staff - 担当者名
 * @param {string} direction - スタッフからの方向性指示（任意）
 * @returns {Object} { draft, intentSummary, urgency, action }
 */
function generateDailyReply_(message, customerName, plan, staff, direction) {
  var config = getConfig();

  // 担当者は手動設定。自動セットしない

  var customerInfo = '（顧客情報なし - データベースに未登録のお客様です）';
  var customerData = null;
  if (customerName && plan && PLAN_SHEET_MAP[plan]) {
    try {
      customerData = getCustomerData(customerName, plan);
      if (customerData && customerData.found) {
        customerInfo = formatCustomerInfoForAI(customerData);
      }
    } catch (e) {
      Logger.log('顧客データ取得エラー: ' + e.message);
    }
  } else if (customerName) {
    try {
      var found = findCustomerByName(customerName);
      if (found) {
        customerData = getCustomerData(found.name, found.plan);
        if (customerData && customerData.found) {
          customerInfo = formatCustomerInfoForAI(customerData);
          plan = found.plan;
        }
      }
    } catch (e) {
      Logger.log('顧客名検索エラー: ' + e.message);
    }
  }

  var conversationHistory = '(履歴なし)';
  if (plan && customerName) {
    try {
      var fullLog = getConvLog_(plan, customerName);
      if (fullLog) {
        conversationHistory = trimConvLog_(fullLog, 40);
      }
    } catch (e) {
      Logger.log('会話履歴取得エラー: ' + e.message);
    }
  }

  var knowledgeText = '';
  try {
    var knowledgeResults = searchKnowledge(message, plan);
    knowledgeText = formatKnowledgeForAI(knowledgeResults);
  } catch (e) {
    Logger.log('ナレッジ検索エラー: ' + e.message);
  }

  return generateReplyWithAnalysis(
    message, customerInfo, conversationHistory,
    config, staff, knowledgeText, direction || ''
  );
}

// ===================================================================
// モニター案件ルーティング
// ===================================================================

var MONITOR_STAFF = {
  feedback: '小澤',
  financial: '中野'
};

/**
 * モニター案件の質問を検出し、サブタイプに応じた担当者を返す
 * @param {string} message - 受信メッセージ
 * @returns {Object|null} { isMonitor, subType, staff } or null
 */
function detectMonitorCase(message) {
  if (!message) return null;
  var msg = message.toString();

  var isMonitor = /【モニター案件[にについて\s]*[質問の]*】/.test(msg)
    || /モニター案件(について|の質問|に関して|についての)/.test(msg)
    || /お仕事チャレンジ/.test(msg)
    || /14日間体験記/.test(msg);

  if (!isMonitor) return null;

  var feedbackKw = ['フィードバック', 'FB', '添削', 'レビュー',
    '確認してほしい', '確認して欲しい', '見てほしい', '見て欲しい',
    'チェック', '見てもらい', '添削してほしい'];
  var financialKw = ['報酬', '支払い', '振込', '振り込み', '入金',
    '請求', '料金', '金額', 'いくら', 'お金', '費用', '単価',
    '手数料', '源泉', '税金', '口座'];

  for (var i = 0; i < feedbackKw.length; i++) {
    if (msg.indexOf(feedbackKw[i]) !== -1) {
      return { isMonitor: true, subType: 'feedback', staff: MONITOR_STAFF.feedback };
    }
  }
  for (var i = 0; i < financialKw.length; i++) {
    if (msg.indexOf(financialKw[i]) !== -1) {
      return { isMonitor: true, subType: 'financial', staff: MONITOR_STAFF.financial };
    }
  }

  return { isMonitor: true, subType: 'other', staff: '' };
}

/**
 * ナレッジ_運用から項目名にキーワードを含むエントリのURLを取得する
 * @param {string} keyword - 項目名の検索キーワード
 * @param {string} [plan] - プラン名（プラン別リンクがある場合）
 * @returns {string} URL or フォールバックメッセージ
 */
function getOpsLink_(keyword, plan) {
  try {
    var opsData = getKnowledgeData(KB_CACHE_KEY_OPS, SHEET_NAMES.KB_OPS);
    var kw = keyword.toLowerCase();
    var bestMatch = null;

    for (var i = 0; i < opsData.length; i++) {
      var name = (opsData[i]['項目名'] || '').toLowerCase();
      if (name.indexOf(kw) === -1) continue;

      var targetPlan = (opsData[i]['対象プラン'] || '').toUpperCase();
      var content = opsData[i]['内容/リンク'] || '';
      var urlMatch = content.match(/https?:\/\/\S+/);
      if (!urlMatch) continue;

      if (plan && targetPlan === plan.toUpperCase()) return urlMatch[0];
      if (targetPlan === '全プラン' || !targetPlan) bestMatch = urlMatch[0];
      if (!bestMatch) bestMatch = urlMatch[0];
    }

    if (bestMatch) return bestMatch;
  } catch (e) {
    Logger.log('ナレッジ_運用リンク取得エラー（' + keyword + '）: ' + e.message);
  }
  return '（' + keyword + 'のリンクがナレッジ_運用に未登録です）';
}

/**
 * ナレッジ_運用からコースロック全開放リンクを取得する
 * 項目名に「開放」「解放」「ロック」+「コース」を含むエントリのURLを返す
 * 見つからなければフォールバックURLを返す
 * @returns {string} URL
 */
function getCourseUnlockUrl_() {
  try {
    var opsData = getKnowledgeData(KB_CACHE_KEY_OPS, SHEET_NAMES.KB_OPS);
    for (var i = 0; i < opsData.length; i++) {
      var name = (opsData[i]['項目名'] || '').toLowerCase();
      if (name.indexOf('コース') === -1 && name.indexOf('ロック') === -1) continue;
      if (name.indexOf('開放') !== -1 || name.indexOf('解放') !== -1 || name.indexOf('ロック') !== -1 || name.indexOf('全コース') !== -1) {
        var content = opsData[i]['内容/リンク'] || '';
        var urlMatch = content.match(/https?:\/\/\S+/);
        if (urlMatch) return urlMatch[0];
      }
    }
  } catch (e) {
    Logger.log('コース開放リンク取得エラー: ' + e.message);
  }
  Logger.log('コース開放リンクがナレッジ_運用に見つかりません。ナレッジ_運用に「コースロック全開放リンク」を追加してください。');
  return '（コース開放リンクがナレッジ_運用に未登録です）';
}

// ===================================================================
// 分類テスト（テストシートで分類結果を一覧確認）
// ===================================================================

/**
 * 分類テストをHTMLダイアログで実行する
 * スプレッドシートに書き込まないのでタイムアウトしない
 * プレフィルタのみ実行（API不使用・高速）
 */
function runClassificationTest() {
  var samples = getTestSamples_();

  var colorMap = {
    'CANCEL': '#cc0000', 'SENSITIVE': '#d84315', 'PAYMENT': '#ef6c00',
    'TROUBLE': '#1565c0', 'BOOKING_GOAL': '#2e7d32', 'BOOKING_ORIEN': '#2e7d32',
    'RESCHEDULE': '#e65100', 'E1': '#9e9e9e', 'A1': '#2e7d32', 'CONFIRM': '#5c6bc0', 'NONE': '#666'
  };

  var html = '<style>'
    + 'body{font-family:sans-serif;font-size:13px;margin:0;padding:12px}'
    + 'table{border-collapse:collapse;width:100%}'
    + 'th{background:#4a148c;color:#fff;padding:6px 8px;text-align:left;position:sticky;top:0}'
    + 'td{padding:5px 8px;border-bottom:1px solid #eee}'
    + 'tr.pass td{background:#f1f8e9}'
    + 'tr.fail td{background:#ffebee;font-weight:bold}'
    
    + 'tr.section td{background:#ede7f6;font-weight:bold;font-size:14px;padding:10px 8px}'
    + '.badge{display:inline-block;padding:2px 8px;border-radius:3px;color:#fff;font-size:11px;font-weight:bold}'
    + '.summary{padding:12px;background:#f5f5f5;border-radius:6px;margin-bottom:12px;font-size:14px}'
    + '.summary b{font-size:18px}'
    + '</style>';

  var passed = 0, failed = 0, tested = 0;
  var rows = '';

  for (var i = 0; i < samples.length; i++) {
    var message = String(samples[i][0]).trim();
    var expected = String(samples[i][1]).trim().toUpperCase();

    if (!message) { continue; }
    if (message.indexOf('【') === 0) {
      rows += '<tr class="section"><td colspan="4">' + message + '</td></tr>';
      continue;
    }
    if (message.indexOf('---') === 0) {
      rows += '<tr class="section"><td colspan="4" style="background:#fff3e0;font-size:12px">⚠️ ' + message + '</td></tr>';
      continue;
    }

    tested++;
    var preResult = preFilterTemplate(message);
    var result = preResult !== null ? preResult : '→AI判定';
    var isMatch = (result === expected) || (result === '→AI判定' && expected === 'NONE');

    if (isMatch) { passed++; } else { failed++; }

    var badgeColor = colorMap[result] || '#999';
    var badge = '<span class="badge" style="background:' + badgeColor + '">' + result + '</span>';
    var rowClass = isMatch ? 'pass' : 'fail';
    var icon = isMatch ? '✅' : '❌';

    rows += '<tr class="' + rowClass + '">'
      + '<td>' + message + '</td>'
      + '<td>' + (expected || '') + '</td>'
      + '<td>' + badge + '</td>'
      + '<td style="text-align:center">' + icon + '</td>'
      + '</tr>';
  }

  html += '<div class="summary">'
    + '<b>' + (failed === 0 ? '✅ ALL PASS' : '❌ ' + failed + '件 不一致') + '</b><br>'
    + 'テスト数: ' + tested + '件 ／ 一致: ' + passed + '件 ／ 不一致: ' + failed + '件'
    + '</div>';

  html += '<table><tr><th>メッセージ</th><th>期待</th><th>結果</th><th></th></tr>'
    + rows + '</table>';

  var output = HtmlService.createHtmlOutput(html)
    .setWidth(800)
    .setHeight(600)
    .setTitle('分類テスト結果');
  SpreadsheetApp.getUi().showModalDialog(output, '🧪 分類テスト結果（プレフィルタ）');
}

/**
 * キーワード判定 + AI意図判定の両方を実行し、結果を並べて表示する
 * プレフィルタで捕まった行もAI判定を実行して一致を確認する
 * 両方が一致 → ✅ / どちらか片方だけ → ⚠️ / 期待と不一致 → ❌
 */
function runClassificationTestWithAI() {
  var config;
  try { config = getConfig(); } catch (e) {
    SpreadsheetApp.getUi().alert('設定エラー: ' + e.message);
    return;
  }

  var skipAI = false;
  try {
    callOpenAI('テスト。OKとだけ返して。', 'テスト', {
      apiKey: config.apiKey, model: config.modelClassifier || config.model,
      maxTokens: 5, temperature: 1
    });
  } catch (e) {
    var confirm = SpreadsheetApp.getUi().alert(
      'API接続エラー',
      'AI判定APIに接続できません。\n\nエラー: ' + e.message
      + '\n\nキーワード判定のみで続行しますか？',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (confirm !== SpreadsheetApp.getUi().Button.YES) return;
    skipAI = true;
  }

  var samples = getTestSamples_();

  var colorMap = {
    'CANCEL': '#cc0000', 'SENSITIVE': '#d84315', 'PAYMENT': '#ef6c00',
    'TROUBLE': '#1565c0', 'BOOKING_GOAL': '#2e7d32', 'BOOKING_ORIEN': '#2e7d32',
    'RESCHEDULE': '#e65100', 'E1': '#9e9e9e', 'A1': '#2e7d32', 'CONFIRM': '#5c6bc0', 'NONE': '#666'
  };

  var html = '<style>'
    + 'body{font-family:sans-serif;font-size:12px;margin:0;padding:12px}'
    + 'table{border-collapse:collapse;width:100%}'
    + 'th{background:#4a148c;color:#fff;padding:5px 6px;text-align:left;position:sticky;top:0;font-size:11px}'
    + 'td{padding:4px 6px;border-bottom:1px solid #eee;font-size:12px}'
    + 'tr.pass td{background:#f1f8e9}'
    + 'tr.fail td{background:#ffebee;font-weight:bold}'
    + 'tr.warn td{background:#fff8e1}'
    + 'tr.section td{background:#ede7f6;font-weight:bold;font-size:13px;padding:8px 6px}'
    + 'tr.subsection td{background:#fff3e0;font-size:11px;padding:6px}'
    + '.badge{display:inline-block;padding:1px 6px;border-radius:3px;color:#fff;font-size:10px;font-weight:bold}'
    + '.summary{padding:10px;background:#f5f5f5;border-radius:6px;margin-bottom:10px;font-size:13px}'
    + '.match{text-align:center;font-size:14px}'
    + '</style>';

  var passed = 0, warned = 0, failed = 0, tested = 0, apiCalls = 0;
  var rows = '';

  for (var i = 0; i < samples.length; i++) {
    var message = String(samples[i][0]).trim();
    var expected = String(samples[i][1]).trim().toUpperCase();

    if (!message) continue;
    if (message.indexOf('【') === 0) {
      rows += '<tr class="section"><td colspan="6">' + message + '</td></tr>';
      continue;
    }
    if (message.indexOf('---') === 0) {
      rows += '<tr class="subsection"><td colspan="6">⚠️ ' + message + '</td></tr>';
      continue;
    }

    tested++;

    var kwResult = preFilterTemplate(message);
    var kwDisplay = kwResult !== null ? kwResult : '-';

    var aiDisplay = skipAI ? '(skip)' : '-';
    if (!skipAI) try {
      var aiSystemPrompt = 'このメッセージが以下のどれに該当するか判定してください。\n'
        + '確実に該当するもののみ選び、迷ったらNONEを返してください。IDのみ出力。\n\n'
        + 'E1: 一言応答（お礼・了解のみ、50文字以内）\n'
        + 'A1: コースロック解除（「ロック」「見れない」「開放」を含む）\n'
        + 'CANCEL: 解約・退会・返金の意思表示\n'
        + 'PAYMENT: 支払い・契約・料金の問い合わせ（スクールの受講料について）\n'
        + 'SENSITIVE: サービスへの不満・不信感（学習の悩みは含まない）\n'
        + 'BOOKING_GOAL: ゴール設定1on1の予約希望\n'
        + 'BOOKING_ORIEN: オリエンテーションの予約希望\n'
        + 'RESCHEDULE: 面談のリスケ・日程変更・予約キャンセル\n'
        + 'TROUBLE: 不具合・トラブル（ログインできない、エラー等）\n'
        + 'NONE: 上記以外';
      var aiResponse = callOpenAI(aiSystemPrompt, message, {
        apiKey: config.apiKey, model: config.modelClassifier || config.model,
        maxTokens: 10, temperature: 1
      });
      aiDisplay = aiResponse.trim().toUpperCase();
      var validIds = ['E1','A1','CANCEL','PAYMENT','SENSITIVE','BOOKING_GOAL','BOOKING_ORIEN','RESCHEDULE','TROUBLE','CONFIRM','NONE'];
      if (validIds.indexOf(aiDisplay) === -1) aiDisplay = 'NONE';
      apiCalls++;
      if (apiCalls % 3 === 0) Utilities.sleep(1000);
    } catch (e) {
      aiDisplay = 'ERR';
      if (apiCalls === 0) {
        Logger.log('AI分類テスト最初のエラー: ' + e.message);
      }
    }

    var finalResult = kwResult !== null ? kwResult : aiDisplay;

    var kwColor = colorMap[kwDisplay] || '#ccc';
    var aiColor = colorMap[aiDisplay] || '#ccc';
    var kwBadge = kwDisplay === '-' ? '<span style="color:#999">-</span>' : '<span class="badge" style="background:' + kwColor + '">' + kwDisplay + '</span>';
    var aiBadge = aiDisplay === '-' ? '<span style="color:#999">-</span>' : '<span class="badge" style="background:' + aiColor + '">' + aiDisplay + '</span>';

    var icon = '';
    var rowClass = '';
    if (!expected) {
      icon = ''; rowClass = '';
    } else if (finalResult === expected || (finalResult === '→AI判定' && expected === 'NONE')) {
      icon = '✅'; rowClass = 'pass'; passed++;
    } else if (kwResult !== null && kwResult === expected && aiDisplay !== expected) {
      // キーワードが正しくキャッチ。AIは不一致だが本番ではAIは呼ばれないのでOK
      icon = '✅'; rowClass = 'pass'; passed++;
    } else {
      icon = '❌'; rowClass = 'fail'; failed++;
    }

    rows += '<tr class="' + rowClass + '">'
      + '<td>' + message + '</td>'
      + '<td>' + (expected || '') + '</td>'
      + '<td>' + kwBadge + '</td>'
      + '<td>' + aiBadge + '</td>'
      + '<td><span class="badge" style="background:' + (colorMap[finalResult] || '#999') + '">' + finalResult + '</span></td>'
      + '<td class="match">' + icon + '</td>'
      + '</tr>';
  }

  var statusText = failed === 0 ? '✅ ALL PASS' : '❌ ' + failed + '件 不一致';

  html += '<div class="summary">'
    + '<b>' + statusText + '</b><br>'
    + 'テスト: ' + tested + '件 ／ ✅' + passed + ' ❌' + failed
    + ' ／ API呼出: ' + apiCalls + '回'
    + '</div>';

  html += '<table><tr><th>メッセージ</th><th>期待</th><th>キーワード</th><th>AI判定</th><th>最終</th><th></th></tr>'
    + rows + '</table>';

  var output = HtmlService.createHtmlOutput(html).setWidth(900).setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(output, '🧪 分類テスト（キーワード + AI判定）');
}

/**
 * テストサンプルを返す（両テスト関数で共有）
 */
function getTestSamples_() {
  return [
    ['【CANCEL】', ''],
    ['解約したい', 'CANCEL'],
    ['退会を希望します', 'CANCEL'],
    ['返金してほしい', 'CANCEL'],
    ['もう続けられないです', 'CANCEL'],
    ['支払いが厳しいです', 'CANCEL'],
    ['辞めたいです', 'CANCEL'],
    ['休会したいのですが', 'CANCEL'],
    ['クーリングオフしたいです', 'CANCEL'],
    ['解約の手続きを教えてください', 'CANCEL'],
    ['返金額はいくらですか', 'CANCEL'],
    ['--- CANCELにしてはいけない ---', ''],
    ['仕事を辞めたいと思っています', 'NONE'],
    ['転職を考えています', 'NONE'],
    ['今月は忙しくて進められていません', 'NONE'],
    ['', ''],
    ['【PAYMENT】', ''],
    ['料金を教えてください', 'PAYMENT'],
    ['分割払いはできますか？', 'PAYMENT'],
    ['契約期間はどのくらいですか', 'PAYMENT'],
    ['請求書を発行してほしい', 'PAYMENT'],
    ['領収書をお願いします', 'PAYMENT'],
    ['月額いくらですか', 'PAYMENT'],
    ['受講料について確認したい', 'PAYMENT'],
    ['--- PAYMENTにしてはいけない ---', ''],
    ['案件の料金設定について相談したい', 'NONE'],
    ['クライアントへの見積もりの作り方を教えて', 'NONE'],
    ['フリーランスの単価の相場は？', 'NONE'],
    ['副業で月10万円稼ぎたい', 'NONE'],
    ['案件の金額を提示されたのですが妥当ですか', 'NONE'],
    ['納品した費用が振り込まれません', 'NONE'],
    ['', ''],
    ['【SENSITIVE】', ''],
    ['期待と違いました', 'SENSITIVE'],
    ['効果を感じないのですが', 'SENSITIVE'],
    ['他のスクールの方が良かったかも', 'SENSITIVE'],
    ['話が違うと思います', 'SENSITIVE'],
    ['お金だけ取られた感じがする', 'SENSITIVE'],
    ['高いだけで意味がない', 'SENSITIVE'],
    ['後悔しています', 'SENSITIVE'],
    ['聞いていたのと違います', 'SENSITIVE'],
    ['不満があります', 'SENSITIVE'],
    ['改善してほしいことがあります', 'SENSITIVE'],
    ['--- SENSITIVEにしてはいけない ---', ''],
    ['やる気が出ないです', 'NONE'],
    ['難しくて進まないです', 'NONE'],
    ['忙しくてモチベーションが下がっています', 'NONE'],
    ['', ''],
    ['【E1】', ''],
    ['ありがとうございます', 'E1'],
    ['承知しました', 'E1'],
    ['引き続きよろしくお願いします', 'E1'],
    ['了解です', 'E1'],
    ['--- E1にしてはいけない ---', ''],
    ['了解しました。4/5の9時からお願いします', 'NONE'],
    ['確認しました。問題ありません。ありがとうございます', 'NONE'],
    ['ありがとうございます。リスケお願いします', 'RESCHEDULE'],
    ['承知しました。あと質問なのですが…', 'NONE'],
    ['面談の予約をしました！', 'NONE'],
    ['', ''],
    ['【A1】', ''],
    ['コースがロックされています', 'A1'],
    ['講座が見れないのですが', 'A1'],
    ['--- A1にしてはいけない ---', ''],
    ['コースを追加したいのですが', 'NONE'],
    ['アクションマップの進め方がわからない', 'NONE'],
    ['', ''],
    ['【BOOKING_GOAL】', ''],
    ['ゴール設定1on1を予約したいです', 'BOOKING_GOAL'],
    ['1on1の予約をしたいのですが', 'BOOKING_GOAL'],
    ['ゴール設定の面談を受けたい', 'BOOKING_GOAL'],
    ['--- BOOKINGにしてはいけない ---', ''],
    ['面談を予約したいです', 'NONE'],
    ['何をすればいいかわからない', 'NONE'],
    ['', ''],
    ['【BOOKING_ORIEN】', ''],
    ['オリエンテーションの予約をしたい', 'BOOKING_ORIEN'],
    ['オリエンの予約をお願いします', 'BOOKING_ORIEN'],
    ['', ''],
    ['【RESCHEDULE】', ''],
    ['リスケお願いします', 'RESCHEDULE'],
    ['日程変更したいです', 'RESCHEDULE'],
    ['予約をキャンセルしたいです', 'RESCHEDULE'],
    ['予約を変更したいのですが', 'RESCHEDULE'],
    ['', ''],
    ['【TROUBLE】', ''],
    ['ログインできません', 'TROUBLE'],
    ['画面が表示されないです', 'TROUBLE'],
    ['エラーが出ます', 'TROUBLE'],
    ['動画が再生できません', 'TROUBLE'],
    ['サイトが開かないのですが', 'TROUBLE'],
    ['--- TROUBLEにしてはいけない ---', ''],
    ['使い方がわからない', 'NONE'],
    ['どうやって進めればいいですか', 'NONE'],
    ['', ''],
    ['【CONFIRM】', ''],
    ['クロードコードのプロジェクトを配布頂けるとのこと、宜しくお願い致します！', 'CONFIRM'],
    ['セミナーで案内されたプロジェクトファイルをいただきたいです', 'CONFIRM'],
    ['講師がスキルプラス生にはファイル配るって言ってたので欲しいです', 'CONFIRM'],
    ['特典をいただけると聞いたので確認させてください', 'CONFIRM'],
    ['--- CONFIRMにしてはいけない ---', ''],
    ['プロジェクトの進め方を教えてください', 'NONE'],
    ['ファイルの保存方法がわかりません', 'NONE'],
    ['', ''],
    ['【NONE（AI回答生成）】', ''],
    ['Difyの講座を受けたいのですが', 'NONE'],
    ['何から始めたらいいですか？', 'NONE'],
    ['最近忙しくて進められていないです', 'NONE'],
    ['案件に応募してみました！', 'NONE'],
    ['グルコンの時間を教えてください', 'NONE'],
    ['来月の合宿について教えてください', 'NONE'],
    ['Cursorの使い方を教えてください', 'NONE'],
    ['ポートフォリオのレビューをお願いしたい', 'NONE']
  ];
}
