/**
 * aiGenerator.gs
 * OpenAI API連携 - 2ステップ生成（分類→回答）によるハイブリッドモデル戦略
 * Step 1: メッセージ分類（軽量モデル）→ モデル選択
 * Step 2: 回答生成（選択されたモデル）
 */

/**
 * Step 1: メッセージを分類する（タイプ・緊急度・共感要否・応答長・検索キーワード）
 * 軽量モデルで高速に実行。searchTermsでナレッジ検索の精度を向上させる
 * @param {string} customerMessage - お客様からのメッセージ
 * @param {string} customerInfo - 整形済みの顧客情報
 * @param {Object} config - 設定オブジェクト
 * @returns {Object} {messageType, urgency, empathyNeeded, responseLength, searchTerms}
 */
function classifyMessage(customerMessage, customerInfo, config) {
  var userPrompt = '## 顧客情報\n' + customerInfo + '\n\n'
    + '## 今回のメッセージ\n' + customerMessage;

  var classifierConfig = {
    apiKey: config.apiKey,
    model: config.modelClassifier || config.model,
    maxTokens: 300,
    temperature: 0.1
  };

  try {
    var responseText = callOpenAI(config.classificationPrompt, userPrompt, classifierConfig);
    var jsonStr = responseText.trim();
    var jsonMatch = responseText.match(/```json?\s*([\s\S]*?)\s*```/);
    if (jsonMatch) jsonStr = jsonMatch[1].trim();

    var parsed = JSON.parse(jsonStr);
    return {
      messageType: parsed.messageType || 'B',
      urgency: parsed.urgency || '中',
      empathyNeeded: parsed.empathyNeeded !== false,
      responseLength: parsed.responseLength || 'medium',
      searchTerms: parsed.searchTerms || []
    };
  } catch (e) {
    Logger.log('メッセージ分類エラー（フォールバック使用）: ' + e.message);
    return {
      messageType: 'B',
      urgency: '中',
      empathyNeeded: true,
      responseLength: 'medium',
      searchTerms: []
    };
  }
}

/**
 * 分類結果と顧客属性からAPIモデルを選択する
 * 高リスク・重要案件 → 高品質モデル、それ以外 → デフォルトモデル
 * @param {Object} classification - classifyMessage() の結果
 * @param {string} customerInfo - 整形済みの顧客情報
 * @param {Object} config - 設定オブジェクト
 * @returns {string} 使用するモデル名
 */
function selectModel(classification, customerInfo, config) {
  // 高リスク: 緊急度「高」
  if (classification.urgency === '高') {
    return config.modelHigh || config.model;
  }

  // 重要: 初回問い合わせ / 30日以上ぶり / PRM / 解約リスク中以上 / 復帰メッセージ
  var isFirstContact = customerInfo.indexOf('問い合わせ状況: 初回') !== -1;
  var isDormant = /\d+日ぶり/.test(customerInfo);
  var isPRM = customerInfo.indexOf('プラン: PRM') !== -1;
  var hasChurnRisk = customerInfo.indexOf('解約リスク: 高') !== -1
    || customerInfo.indexOf('解約リスク: 中') !== -1;

  if (isFirstContact || isDormant || isPRM || hasChurnRisk || classification.messageType === 'D') {
    return config.modelHigh || config.model;
  }

  return config.model;
}

/**
 * OpenAI APIを呼び出して回答案一式を生成する（2ステップ方式）
 * Step 1: メッセージ分類（軽量モデル）→ モデル選択
 * Step 2: 回答生成（選択されたモデル）で分類結果を注入して高品質な回答を生成
 * @param {string} customerMessage - お客様からのメッセージ
 * @param {string} customerInfo - 整形済みの顧客情報
 * @param {string} conversationHistory - 整形済みの会話履歴
 * @param {Object} config - 設定オブジェクト
 * @param {string} staffName - 担当者名
 * @param {string} knowledgeText - 関連ナレッジテキスト
 * @returns {Object} {draft, intentSummary, urgency, action, messageType}
 */
function generateReplyWithAnalysis(customerMessage, customerInfo, conversationHistory, config, staffName, knowledgeText, direction) {
  // === Step 1: メッセージ分類 ===
  var classification = classifyMessage(customerMessage, customerInfo, config);
  Logger.log('分類結果: タイプ=' + classification.messageType
    + ', 緊急度=' + classification.urgency
    + ', 共感=' + classification.empathyNeeded
    + ', 長さ=' + classification.responseLength);

  // === Step 2: モデル選択 ===
  var selectedModel = selectModel(classification, customerInfo, config);
  // スタッフから指示がある場合は高品質モデルを使用
  if (direction && direction.toString().trim() !== '') {
    selectedModel = config.modelHigh || config.model;
  }
  Logger.log('選択モデル: ' + selectedModel + '（デフォルト: ' + config.model + '）');

  // === Step 3: 回答生成 ===
  var responseLengthGuide = {
    'short': '簡潔に。3〜5文程度。',
    'medium': '標準。必要な内容を過不足なく。',
    'long': '丁寧に。相手の状況に寄り添いつつ、必要な情報を網羅。'
  };

  var typeInstructions = '';
  if (classification.messageType === 'E') {
    typeInstructions = '\n★ タイプE判定です。1〜3文で十分です。学習アドバイス・ネクストアクション・サービス案内は一切不要。\n';
  } else if (classification.messageType === 'A') {
    typeInstructions = '\n★ タイプA判定です。回答は簡潔に。確認が必要な内容には「確認します」で止めること。メッセージの話題と無関係な学習アドバイスを追加しない。\n';
  }

  var systemPrompt = config.systemPrompt + '\n\n'
    + '【今回のメッセージ分類結果】\n'
    + 'メッセージタイプ: ' + classification.messageType + '\n'
    + '共感: ' + (classification.empathyNeeded ? '必要' : '不要') + '\n'
    + '応答の長さ: ' + (responseLengthGuide[classification.responseLength] || responseLengthGuide['medium']) + '\n'
    + typeInstructions + '\n'
    + '上記の分類に合った応答スタイルで回答すること。\n\n'
    + '【出力形式】\n'
    + '以下のJSON形式で出力してください。JSON以外の文字は含めないでください。\n'
    + '{\n'
    + '  "reply": "回答案のテキスト",\n'
    + '  "intent": "顧客の意図を1行で要約",\n'
    + '  "urgency": "高 or 中 or 低",\n'
    + '  "action": "推奨アクション（例: そのまま返信 / 電話でフォロー推奨 / 上長に相談推奨 等）"\n'
    + '}\n\n'
    + '【緊急度の判断基準】\n'
    + '- 高: 退会・解約・返金の要望、強い不満・クレーム、緊急のトラブル\n'
    + '- 中: 具体的な問題の相談、学習の躓き、支払いに関する質問\n'
    + '- 低: 一般的な質問、操作方法の確認、挨拶・お礼';

  var userPrompt = buildUserPrompt(customerMessage, customerInfo, conversationHistory, staffName, knowledgeText, direction);

  var maxTokens = config.maxTokens;
  if (classification.responseLength === 'short' || classification.messageType === 'E') {
    maxTokens = Math.min(maxTokens, 500);
  } else if (classification.messageType === 'A') {
    maxTokens = Math.min(maxTokens, 1500);
  }

  var generationConfig = {
    apiKey: config.apiKey,
    model: selectedModel,
    maxTokens: maxTokens,
    temperature: config.temperature
  };

  try {
    var responseText = callOpenAI(systemPrompt, userPrompt, generationConfig);
    var result = parseAIResponse(responseText);
    result.messageType = classification.messageType;
    return result;
  } catch (e) {
    Logger.log('AI回答生成エラー: ' + e.message);
    logAIError(e.message, customerMessage);
    return {
      draft: '【エラー】回答の生成に失敗しました: ' + e.message,
      intentSummary: '',
      urgency: classification.urgency || '中',
      action: '手動で対応してください',
      messageType: classification.messageType || 'B'
    };
  }
}

/**
 * AIのレスポンスをパースする
 * @param {string} responseText - AIからのレスポンステキスト
 * @returns {Object} パース結果
 */
function parseAIResponse(responseText) {
  try {
    // JSONブロックを抽出（```json ... ``` で囲まれている場合も対応）
    var jsonStr = responseText;
    var jsonMatch = responseText.match(/```json?\s*([\s\S]*?)\s*```/);
    if (jsonMatch) {
      jsonStr = jsonMatch[1];
    }

    // 前後の不要な文字を除去
    jsonStr = jsonStr.trim();

    var parsed = JSON.parse(jsonStr);

    var draft = parsed.reply || parsed.draft || '';
    draft = postProcessReply(draft);

    return {
      draft: draft,
      intentSummary: parsed.intent || parsed.intentSummary || '',
      urgency: parsed.urgency || '中',
      action: parsed.action || ''
    };
  } catch (e) {
    // JSONパースに失敗した場合、テキスト全体を回答案として扱う
    Logger.log('JSONパース失敗。テキストをそのまま回答案として使用: ' + e.message);
    logParseError(e.message);
    return {
      draft: postProcessReply(responseText),
      intentSummary: '（自動判定失敗）',
      urgency: '中',
      action: '内容を確認してください'
    };
  }
}

/**
 * メッセージの意図要約＋スキルプラス退会意図の判定を行う（1回のAPI呼び出し）
 * @param {string} customerMessage - お客様からのメッセージ
 * @param {Object} config - 設定オブジェクト
 * @returns {Object} { intent: string, isCancelIntent: boolean }
 */
function analyzeIntent(customerMessage, config) {
  var systemPrompt = 'あなたは「スキルプラス」というオンラインスクールのLINEサポートメッセージを分析するAIです。\n'
    + '以下の2つを判定し、必ずJSON形式で出力してください。\n\n'
    + '1. intent: メッセージの意図を1行（30文字以内）で要約。「何についての」意図か具体的に書くこと。\n'
    + '2. cancel: このメッセージに「スキルプラスを辞めたい・解約したい・退会したい・続けられない」という意図があるか（true/false）\n\n'
    + '【重要】cancelの判定基準:\n'
    + '- 「スキルプラス」や「講座」「受講」を辞めたい・解約・退会したい → true\n'
    + '- 「仕事を辞めたい」「転職したい」など、スキルプラス以外を辞める話 → false\n'
    + '- 学習の悩みや進捗の相談（辞める意図なし） → false\n'
    + '- 「マネタイズの方法がわからない」等の質問 → false\n\n'
    + '出力例:\n'
    + '{"intent":"スキルプラス解約の申し出","cancel":true}\n'
    + '{"intent":"マネタイズ方法の相談","cancel":false}\n'
    + '{"intent":"スキルプラス継続困難の相談","cancel":true}\n'
    + '{"intent":"転職相談と学習時間の悩み","cancel":false}';

  var intentConfig = {
    apiKey: config.apiKey,
    model: 'gpt-5.4',
    maxTokens: 100,
    temperature: 0.1
  };

  try {
    var result = callOpenAI(systemPrompt, customerMessage, intentConfig);
    var jsonStr = result.trim();
    var jsonMatch = result.match(/\{[\s\S]*\}/);
    if (jsonMatch) jsonStr = jsonMatch[0];

    var parsed = JSON.parse(jsonStr);
    return {
      intent: (parsed.intent || '').replace(/^[「『]|[」』]$/g, ''),
      isCancelIntent: parsed.cancel === true
    };
  } catch (e) {
    Logger.log('意図分析エラー: ' + e.message);
    return { intent: '【エラー】' + e.message, isCancelIntent: false };
  }
}

/**
 * ユーザープロンプトを構築する
 * @param {string} customerMessage - お客様からのメッセージ
 * @param {string} customerInfo - 顧客情報
 * @param {string} conversationHistory - 会話履歴
 * @param {string} staffName - 担当者名
 * @param {string} knowledgeText - ナレッジテキスト
 * @param {string} direction - スタッフからの方向性指示（任意）
 * @param {string} [actionLog] - 行動ログ（任意）
 * @returns {string} 構築されたプロンプト
 */
function buildUserPrompt(customerMessage, customerInfo, conversationHistory, staffName, knowledgeText, direction, actionLog) {
  var prompt = '';

  // スタッフからの方向性指示を最上部に配置（最優先）
  if (direction && direction.toString().trim() !== '') {
    prompt += '########################################\n';
    prompt += '## ★★★ スタッフからの指示（最優先で従うこと） ★★★\n';
    prompt += '########################################\n\n';
    prompt += direction.toString().trim() + '\n\n';
    prompt += '→ 上記の指示を最優先で反映した回答を作成すること。\n';
    prompt += '→ 指示の内容と矛盾するナレッジや一般ルールは無視してよい。\n';
    prompt += '→ 指示に書かれた方針・トーン・内容に忠実に従うこと。\n\n';
  }


  prompt += '## 顧客情報\n' + customerInfo + '\n\n';
  prompt += '> ★ 回答内で顧客名を使う場合、苗字（姓）だけで「〇〇さん」と呼ぶこと。例: 「小笠原 龍一」→「小笠原さん」。フルネームで呼ばない。漢字の読み替えや推測もしない。\n\n';

  if (customerInfo.indexOf('顧客情報なし') !== -1) {
    prompt += '## この受講生への対応ヒント\n'
      + '顧客DBに情報がないため、個人に合わせた詳細な提案は難しい状態です。\n'
      + '以下を心がけてください:\n'
      + '- 一般的すぎるアドバイスを避け、相手のメッセージ内容に具体的に反応する\n'
      + '- 状況をもう少し教えてもらうよう自然に聞く（「今どんな状況ですか？」等）\n'
      + '- 顧客情報がないからといって、パーソナライゼーションを諦めない。メッセージの文体・内容・絵文字から読み取れることがある\n\n';
  } else {
    var contextHints = generateContextHints(customerInfo);
    if (contextHints) {
      prompt += '## この受講生への対応ヒント\n' + contextHints + '\n\n';
    }
  }

  prompt += '## これまでの会話履歴\n';
  prompt += '> 形式: [日時] 客: お客様のメッセージ / SP: サポート回答 / 配信: 自動配信\n';
  prompt += '> 直近のやりとりほど重要。前回の会話の流れを踏まえて回答すること。\n';
  prompt += '> 前回と同じ締めフレーズ・同じ提案の繰返しを避けること。\n\n';
  prompt += conversationHistory + '\n\n';

  // 行動ログ（予約・ログイン・ボタンタップ等の行動履歴）
  if (actionLog && actionLog.toString().trim() !== '') {
    prompt += '## 直近の行動履歴\n';
    prompt += '> この受講生の最近の行動（予約・コース登録・ログイン等）。回答の参考にする。\n';
    prompt += actionLog + '\n\n';
  }

  prompt += '## 今回のメッセージ\n' + customerMessage + '\n\n';

  // ナレッジベースの参考情報
  if (knowledgeText && knowledgeText.toString().trim() !== '' && knowledgeText !== '（該当するナレッジが見つかりませんでした）') {
    prompt += '## 参考ナレッジ\n' + knowledgeText + '\n\n';
    prompt += '> ナレッジにあるURLのみ使用すること。URLを捏造しない。\n';
    prompt += '> コース名を1行目、URLを2行目に書く。[テキスト](URL) 形式禁止。\n';
    prompt += '> ナレッジに含まれるリンクを全て回答に入れる必要はない。顧客の質問に直接関係するもののみ使うこと。\n';
    prompt += '> 顧客の質問と関係のないリンク（ログインURL、作業会リンク等）は含めないこと。\n\n';
  }

  if (staffName && staffName.toString().trim() !== '') {
    prompt += '## 署名\n' + staffName + '\n\n';
  } else {
    prompt += '## 署名\n署名は入れないでください。\n\n';
  }

  var finalInstruction = '上記の全情報を踏まえ、メッセージ分類結果に基づいた応答スタイルで、出力前チェックを通してからJSON形式で出力してください。';
  if (direction && direction.toString().trim() !== '') {
    finalInstruction += '\n\n★ スタッフからの指示が最優先です。指示の方向性に沿った回答を必ず作成してください。';
  }
  prompt += finalInstruction;

  return prompt;
}

/**
 * 顧客情報から状況別マイクロ指示を生成する
 * formatCustomerInfoForAI() の出力フォーマットに合わせてパターンマッチする
 * @param {string} customerInfo - 整形済み顧客情報テキスト
 * @returns {string} 状況に応じた対応ヒント（なければ空文字）
 */
function generateContextHints(customerInfo) {
  if (!customerInfo) return '';
  var hints = [];

  // 入会経過日数の検出（フォーマット: 「入会日: 2025/01/15（30日目 / 初期）」）
  var daysMatch = customerInfo.match(/（(\d+)日目/);
  if (daysMatch) {
    var days = parseInt(daysMatch[1]);
    if (days <= 14) {
      hints.push('入会したばかり（' + days + '日目）です。学習相談の場合は、具体的に何から始めるかを明確にしてあげてください。ただし事務的質問やお礼には余計な学習アドバイスを足さないこと。');
    } else if (days <= 30) {
      hints.push('入会1ヶ月以内です。学習相談の場合は小さな成功体験につながるアクションを提案。ただし事務的質問やお礼には余計な学習アドバイスを足さないこと。');
    }
  }

  // 問い合わせ状況の検出（フォーマット: 「問い合わせ状況: 久しぶり（45日ぶり）」or「問い合わせ状況: 初回のお問い合わせ」）
  var contactMatch = customerInfo.match(/問い合わせ状況: (.*)/);
  if (contactMatch) {
    var contactInfo = contactMatch[1];
    // 久しぶり（X日ぶり）
    var daysSinceMatch = contactInfo.match(/(\d+)日ぶり/);
    if (daysSinceMatch) {
      var lastDays = parseInt(daysSinceMatch[1]);
      if (lastDays >= 30) {
        hints.push('前回の連絡から' + lastDays + '日経っています。久しぶりの連絡なので、プレッシャーをかけず、連絡してくれたこと自体を歓迎してください。停滞の理由を推測しないこと。');
      }
    }
  }

  // プランの検出
  var planMatch = customerInfo.match(/プラン: (\w+)/);
  if (planMatch && planMatch[1] === 'PRM') {
    hints.push('最上位プラン（PRM）の受講生です。より丁寧で手厚い対応を心がけてください。');
  }

  // 学習ステージの検出
  var stageMatch = customerInfo.match(/学習ステージ: (.*)/);
  if (stageMatch) {
    var stage = stageMatch[1];
    if (stage.indexOf('停滞') !== -1 || stage.indexOf('休止') !== -1) {
      hints.push('学習が停滞/休止中の可能性があります。理由を推測せず、まずは現状を聞いて、小さなステップから再開を提案してください。');
    }
  }

  return hints.join('\n');
}

/**
 * OpenAI Chat Completions APIを呼び出す（指数バックオフリトライ付き）
 * 429/5xxエラー時のみ最大3回リトライする
 * @param {string} systemPrompt - システムプロンプト
 * @param {string} userPrompt - ユーザープロンプト
 * @param {Object} config - 設定オブジェクト
 * @returns {string} APIからの応答テキスト
 */
function callOpenAI(systemPrompt, userPrompt, config) {
  var url = 'https://api.openai.com/v1/chat/completions';
  var MAX_RETRIES = 3;

  var payload = {
    model: config.model,
    messages: [
      { role: 'system', content: systemPrompt },
      { role: 'user', content: userPrompt }
    ],
    max_completion_tokens: config.maxTokens,
    temperature: config.temperature
  };

  var options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'Authorization': 'Bearer ' + config.apiKey
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  var lastError = null;

  for (var attempt = 0; attempt < MAX_RETRIES; attempt++) {
    var response = UrlFetchApp.fetch(url, options);
    var responseCode = response.getResponseCode();

    if (responseCode === 200) {
      var responseBody = JSON.parse(response.getContentText());
      if (!responseBody.choices || responseBody.choices.length === 0) {
        throw new Error('OpenAI APIから回答が返されませんでした。');
      }
      return responseBody.choices[0].message.content.trim();
    }

    var isRetryable = (responseCode === 429 || responseCode >= 500);
    var errorBody = {};
    try { errorBody = JSON.parse(response.getContentText()); } catch (_) {}
    var errorMessage = errorBody.error ? errorBody.error.message : '不明なエラー';
    lastError = 'OpenAI API エラー (' + responseCode + '): ' + errorMessage;

    if (!isRetryable || attempt === MAX_RETRIES - 1) {
      try { notifyApiError('OpenAI', lastError); } catch (_) {}
      throw new Error(lastError);
    }

    var waitMs = Math.pow(2, attempt) * 1000 + Math.floor(Math.random() * 500);
    Logger.log('OpenAI APIリトライ ' + (attempt + 1) + '/' + MAX_RETRIES
      + '（' + responseCode + '）: ' + waitMs + 'ms後に再試行');
    Utilities.sleep(waitMs);
  }

  throw new Error(lastError || 'OpenAI API呼び出しに失敗しました');
}

/**
 * AI回答の後処理を行う
 * 1. ボットっぽい表現を検出して自然な表現に置換
 * 2. 絵文字の後に別の文が続いている場合、改行を挿入
 * 3. マークダウンリンクをプレーンテキストに変換
 * 4. 箇条書きハイフンでリンクが並んでいる場合、ハイフンを除去
 * @param {string} reply - AI生成の回答テキスト
 * @returns {string} 後処理済みテキスト
 */
function postProcessReply(reply) {
  if (!reply) return reply;

  // === 1. ボットっぽいフレーズの置換（文全体ではなくフレーズ単位で安全に置換） ===
  var botPatterns = [
    // メタ分析フレーズの除去
    { pattern: /、?熱意を感じて(?:い|おり)ます[。！!]?/g, replace: '。' },
    { pattern: /、?意欲が伝わってきます[。！!]?/g, replace: '。' },
    { pattern: /、?感銘を受けて(?:い|おり)ます[。！!]?/g, replace: '。' },
    { pattern: /、?素晴らしい姿勢(?:です|ですね)[。！!]?/g, replace: '。' },
    { pattern: /積極的に.{1,15}に挑戦.{0,10}素晴らしい[。！!]?/g, replace: '' },
    { pattern: /ご連絡いただき.{0,10}嬉しく思います[。！!]?/g, replace: '' },
    // 形式的な受け止めフレーズの簡略化
    { pattern: /ご要望を(?:再度)?いただき、?/g, replace: '' },
    { pattern: /お申し出いただき、?/g, replace: '' },
    { pattern: /ご報告いただき、?/g, replace: '' },
    { pattern: /引き続きご興味を持っていただき、?/g, replace: '' },
    // 冗長な前置き
    { pattern: /について丁寧にご説明させていただきます[。]?/g, replace: 'についてお伝えしますね！' }
  ];

  for (var i = 0; i < botPatterns.length; i++) {
    reply = reply.replace(botPatterns[i].pattern, botPatterns[i].replace);
  }

  // 置換で残った不自然な句読点を整理（「。。」「、。」等）
  reply = reply.replace(/[。、]{2,}/g, '。');
  reply = reply.replace(/^\s*。\s*/gm, '');

  // === 2. 絵文字後の改行挿入 ===
  reply = reply.replace(/([\u{1F300}-\u{1F9FF}\u{2600}-\u{27BF}\u{FE00}-\u{FE0F}\u{200D}\u{20E3}\u{E0020}-\u{E007F}✨😊💪🙏📚🎉👏🔥⭐️❤️💡🌟🎯😄🥳👍✅❗️💪🏻]+)([^\n\s])/gu, '$1\n$2');

  // === 3. マークダウンリンクをプレーンテキストに変換 ===
  reply = reply.replace(/\[([^\]]+)\]\((https?:\/\/[^\)]+)\)/g, '$1\n$2');

  // === 4. ハイフン箇条書きのリンクを修正 ===
  // 「- コース名\n  URL」→ 「コース名\nURL」
  reply = reply.replace(/^- (.+)\n\s*(https?:\/\/)/gm, '$1\n$2');

  // === 5. 連続空行の整理（3行以上の空行を2行に） ===
  reply = reply.replace(/\n{4,}/g, '\n\n\n');

  // === 6. 先頭・末尾の不要な空行を除去 ===
  reply = reply.trim();

  return reply;
}

// ===================================================================
// 統合AI回答生成（コンテキスト収集→分類→検索→生成を最適な順序で実行）
// ===================================================================

/**
 * 統合AI回答生成関数
 * 分類→ナレッジ検索→履歴取得→回答生成を最適な順序で実行する
 * 分類結果のsearchTermsをナレッジ検索に活用し、検索精度を大幅に向上させる
 *
 * @param {Object} params
 * @param {string} params.message - 受信メッセージ
 * @param {string} params.customerName - 顧客名
 * @param {string} params.planName - プラン名
 * @param {string} params.staffName - 担当者名
 * @param {Object} params.config - 設定オブジェクト
 * @param {string} [params.direction] - スタッフからの方向性指示
 * @param {Object} [params.customerData] - 事前取得済みの顧客データ
 * @returns {Object} { draft, intentSummary, urgency, action, messageType, classification }
 */
function generateReplyFull(params) {
  var message = params.message;
  var customerName = params.customerName;
  var planName = params.planName;
  var staffName = params.staffName;
  var config = params.config;
  var direction = params.direction || '';
  var customerData = params.customerData || null;

  // === 1. 顧客情報の整形 ===
  var customerInfo = '（顧客情報なし - データベースに未登録のお客様です）';
  if (customerData && customerData.found) {
    customerInfo = formatCustomerInfoForAI(customerData);
  } else if (customerName && planName && PLAN_SHEET_MAP[planName]) {
    try {
      customerData = getCustomerData(customerName, planName);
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
          planName = found.plan;
        }
      }
    } catch (e) {
      Logger.log('顧客名検索エラー: ' + e.message);
    }
  }

  // === 2. メッセージ分類（searchTermsも同時取得） ===
  var classification = classifyMessage(message, customerInfo, config);
  Logger.log('分類結果: タイプ=' + classification.messageType
    + ', 緊急度=' + classification.urgency
    + ', 検索キーワード=' + (classification.searchTerms || []).join(','));

  // === 3. モデル選択 ===
  var selectedModel = selectModel(classification, customerInfo, config);
  if (direction && direction.toString().trim() !== '') {
    selectedModel = config.modelHigh || config.model;
  }
  Logger.log('選択モデル: ' + selectedModel);

  // === 4. ナレッジ検索（AI抽出キーワードを活用） ===
  var knowledgeText = '';
  try {
    var knowledgeResults = searchKnowledge(message, planName, classification.searchTerms);
    knowledgeText = formatKnowledgeForAI(knowledgeResults);
  } catch (e) {
    Logger.log('ナレッジ検索エラー: ' + e.message);
  }

  // === 5. トピック対応の会話履歴取得 ===
  var conversationHistory = '(履歴なし)';
  if (planName && customerName) {
    try {
      var fullLog = getConvLog_(planName, customerName);
      if (fullLog) {
        conversationHistory = smartTrimConvLog_(fullLog, 40, classification.searchTerms);
      }
    } catch (e) {
      Logger.log('会話履歴取得エラー: ' + e.message);
    }
  }

  // === 6. 行動ログ取得 ===
  var actionLog = '';
  if (planName && customerName) {
    try {
      actionLog = getActionLogForAI_(planName, customerName);
    } catch (e) {
      Logger.log('行動ログ取得エラー: ' + e.message);
    }
  }

  // === 7. 回答生成 ===
  var responseLengthGuide = {
    'short': '簡潔に。3〜5文程度。',
    'medium': '標準。必要な内容を過不足なく。',
    'long': '丁寧に。相手の状況に寄り添いつつ、必要な情報を網羅。'
  };

  var typeInstructions = '';
  if (classification.messageType === 'E') {
    typeInstructions = '\n★ タイプE判定です。1〜3文で十分です。学習アドバイス・ネクストアクション・サービス案内は一切不要。\n';
  } else if (classification.messageType === 'A') {
    typeInstructions = '\n★ タイプA判定です。回答は簡潔に。確認が必要な内容には「確認します」で止めること。メッセージの話題と無関係な学習アドバイスを追加しない。\n';
  }

  var systemPrompt = config.systemPrompt + '\n\n'
    + '【今回のメッセージ分類結果】\n'
    + 'メッセージタイプ: ' + classification.messageType + '\n'
    + '共感: ' + (classification.empathyNeeded ? '必要' : '不要') + '\n'
    + '応答の長さ: ' + (responseLengthGuide[classification.responseLength] || responseLengthGuide['medium']) + '\n'
    + typeInstructions + '\n'
    + '上記の分類に合った応答スタイルで回答すること。\n\n'
    + '【出力形式】\n'
    + '以下のJSON形式で出力してください。JSON以外の文字は含めないでください。\n'
    + '{\n'
    + '  "reply": "回答案のテキスト",\n'
    + '  "intent": "顧客の意図を1行で要約",\n'
    + '  "urgency": "高 or 中 or 低",\n'
    + '  "action": "推奨アクション（例: そのまま返信 / 電話でフォロー推奨 / 上長に相談推奨 等）"\n'
    + '}\n\n'
    + '【緊急度の判断基準】\n'
    + '- 高: 退会・解約・返金の要望、強い不満・クレーム、緊急のトラブル\n'
    + '- 中: 具体的な問題の相談、学習の躓き、支払いに関する質問\n'
    + '- 低: 一般的な質問、操作方法の確認、挨拶・お礼';

  var userPrompt = buildUserPrompt(message, customerInfo, conversationHistory,
    staffName, knowledgeText, direction, actionLog);

  var maxTokens = config.maxTokens;
  if (classification.responseLength === 'short' || classification.messageType === 'E') {
    maxTokens = Math.min(maxTokens, 500);
  } else if (classification.messageType === 'A') {
    maxTokens = Math.min(maxTokens, 1500);
  }

  var generationConfig = {
    apiKey: config.apiKey,
    model: selectedModel,
    maxTokens: maxTokens,
    temperature: config.temperature
  };

  try {
    var responseText = callOpenAI(systemPrompt, userPrompt, generationConfig);
    var result = parseAIResponse(responseText);
    result.messageType = classification.messageType;
    result.classification = classification;
    return result;
  } catch (e) {
    Logger.log('AI回答生成エラー: ' + e.message);
    logAIError(e.message, message);
    return {
      draft: '【エラー】回答の生成に失敗しました: ' + e.message,
      intentSummary: '',
      urgency: classification.urgency || '中',
      action: '手動で対応してください',
      messageType: classification.messageType || 'B',
      classification: classification
    };
  }
}
