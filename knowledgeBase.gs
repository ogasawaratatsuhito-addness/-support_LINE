/**
 * knowledgeBase.gs
 * ナレッジベース検索・キャッシュ・AIプロンプト用整形
 */

// ===================================================================
// キャッシュ管理
// ===================================================================

var KB_CACHE_KEY_FAQ = 'kb_faq_data';
var KB_CACHE_KEY_STUDENT_SITE = 'kb_student_site_data';
var KB_CACHE_KEY_SLS = 'kb_sls_data';
var KB_CACHE_KEY_OPS = 'kb_ops_data';
var KB_CACHE_TTL = 21600; // 6時間（秒）

// ===================================================================
// 同義語辞書（キーワードマッチの精度向上）
// キーが検出されたら値の単語群も検索ワードに追加する
// ===================================================================
var SYNONYM_MAP = {
  'ログイン': ['サインイン', 'ログ', '入れない', '開けない', 'パスワード'],
  'サインイン': ['ログイン'],
  '解約': ['退会', '辞めたい', 'やめたい', '解除', 'キャンセル'],
  '退会': ['解約', '辞めたい', 'やめたい'],
  '作業会': ['もくもく会', '自習室'],
  'もくもく会': ['作業会'],
  'グルコン': ['グループコンサル'],
  'グループコンサル': ['グルコン'],
  'オリエンテーション': ['オリエン', '初回面談'],
  'オリエン': ['オリエンテーション', '初回面談'],
  '1on1': ['ワンオンワン', '面談', 'ゴール設定'],
  '面談': ['1on1', '相談'],
  'リスケ': ['日程変更', '予約変更', 'キャンセル'],
  '日程変更': ['リスケ', '予約変更'],
  'コース': ['講座', 'レッスン', 'カリキュラム'],
  '講座': ['コース', 'レッスン'],
  '受講生サイト': ['マイページ', 'school'],
  'サクセスラーニング': ['サクラ', 'SL', 'success-learning'],
  'アクションマップ': ['AM', 'マップ'],
  '支払い': ['決済', '料金', '請求', '入金'],
  '分割': ['分割払い', '月払い'],
  '領収書': ['請求書', '明細'],
  '進捗': ['進み具合', '進行状況', '状況'],
  'マーケティング': ['マーケ', '集客'],
  'デザイン': ['Webデザイン', 'ウェブデザイン'],
  '広告': ['アド', '広告運用', 'Meta広告', 'Google広告'],
  '動画': ['動画編集', '映像'],
  'ライティング': ['コピーライティング', '文章'],
  'SNS': ['インスタ', 'Instagram', 'TikTok', 'YouTube', 'X'],
  'AI': ['人工知能', 'ChatGPT', 'Claude', 'Dify', 'Cursor'],
  '案件': ['仕事', '受注', '営業', '提案'],
  'ポートフォリオ': ['ポートフォリオサイト', '作品集'],
  '予約': ['リスケ', '申込', '申し込み'],
  'スクショ': ['スクリーンショット', '画面'],
  '不具合': ['バグ', 'エラー', '動かない', '表示されない'],
  'ロック': ['ロックされ', '閲覧できない', '見れない']
};

/**
 * ナレッジデータをキャッシュから取得（なければシートから読み込み）
 * @param {string} cacheKey - キャッシュキー
 * @param {string} sheetName - シート名
 * @returns {Array} データ配列
 */
function getKnowledgeData(cacheKey, sheetName) {
  var cache = CacheService.getScriptCache();
  var cached = cache.get(cacheKey);

  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {
      Logger.log('キャッシュパースエラー（' + cacheKey + '）: ' + e.message);
    }
  }

  // シートから読み込み
  var data = loadKnowledgeFromSheet(sheetName);

  // キャッシュに保存（サイズ制限: 100KB = 約100,000バイト）
  // 日本語はUTF-8で1文字3バイトのため、文字数×3で概算チェック
  try {
    var jsonStr = JSON.stringify(data);
    var estimatedBytes = jsonStr.length * 3; // マルチバイト文字を考慮した概算
    if (estimatedBytes < 100000) {
      cache.put(cacheKey, jsonStr, KB_CACHE_TTL);
    } else {
      Logger.log('ナレッジデータが大きすぎるためキャッシュをスキップ（' + sheetName + ': 約' + Math.round(estimatedBytes / 1024) + 'KB）');
    }
  } catch (e) {
    Logger.log('キャッシュ保存エラー: ' + e.message);
  }

  return data;
}

/**
 * シートからナレッジデータを読み込む
 * @param {string} sheetName - シート名
 * @returns {Array} データ配列（各行をオブジェクトとして）
 */
function loadKnowledgeFromSheet(sheetName) {
  try {
    var sheet = getSheet(sheetName);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    var lastCol = sheet.getLastColumn();
    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

    var result = [];
    for (var i = 0; i < data.length; i++) {
      // 空行をスキップ
      var hasData = false;
      for (var j = 0; j < data[i].length; j++) {
        if (data[i][j] && data[i][j].toString().trim() !== '') {
          hasData = true;
          break;
        }
      }
      if (!hasData) continue;

      var row = {};
      for (var j = 0; j < headers.length; j++) {
        row[headers[j]] = data[i][j] ? data[i][j].toString().trim() : '';
      }
      result.push(row);
    }
    return result;
  } catch (e) {
    Logger.log('ナレッジ読み込みエラー（' + sheetName + '）: ' + e.message);
    return [];
  }
}

/**
 * ナレッジキャッシュをすべてクリアする
 */
function clearKnowledgeCache() {
  var cache = CacheService.getScriptCache();
  cache.removeAll([KB_CACHE_KEY_FAQ, KB_CACHE_KEY_STUDENT_SITE, KB_CACHE_KEY_SLS, KB_CACHE_KEY_OPS]);
  Logger.log('ナレッジキャッシュをクリアしました。');
}

/**
 * メニューから呼び出す用のキャッシュクリア関数
 */
function reloadKnowledgeBase() {
  clearKnowledgeCache();
  SpreadsheetApp.getUi().alert(
    'ナレッジベースのキャッシュをクリアしました。\n'
    + '次回のAI回答生成時にシートから最新データが読み込まれます。'
  );
}

// ===================================================================
// ナレッジ検索
// ===================================================================

/**
 * メッセージに関連するナレッジを検索する
 * キーワード＋同義語展開＋AI抽出キーワードによるハイブリッド検索
 * @param {string} message - お客様からのメッセージ
 * @param {string} customerPlan - 顧客のプラン名（SPS/STD/ELT/PRM）
 * @param {Array<string>} [aiSearchTerms] - AI分類で抽出された検索キーワード
 * @returns {Object} { faqs: [], studentSite: [], sls: [], ops: [] }
 */
function searchKnowledge(message, customerPlan, aiSearchTerms) {
  if (!message || message.toString().trim() === '') {
    return { faqs: [], studentSite: [], sls: [], ops: [] };
  }

  var msg = message.toString().toLowerCase();
  var msgWords = extractMessageWords(msg, aiSearchTerms);

  var faqResults = searchFAQ(msg, msgWords);
  var studentSiteResults = searchStudentSite(msg, msgWords);
  var slsResults = searchSLS(msg, msgWords);
  var opsResults = searchOps(msg, msgWords, customerPlan);

  // AI抽出キーワードがある場合はより精度が高いので閾値を下げる
  var hasAI = aiSearchTerms && aiSearchTerms.length > 0;
  var MIN_SCORE_FAQ = hasAI ? 3 : 4;
  var MIN_SCORE_SITE = hasAI ? 3 : 4;
  var MIN_SCORE_SLS = hasAI ? 3 : 4;
  var MIN_SCORE_OPS = hasAI ? 3 : 4;

  faqResults = faqResults.filter(function(r) { return r.score >= MIN_SCORE_FAQ; });
  studentSiteResults = studentSiteResults.filter(function(r) { return r.score >= MIN_SCORE_SITE; });
  slsResults = slsResults.filter(function(r) { return r.score >= MIN_SCORE_SLS; });
  opsResults = opsResults.filter(function(r) { return r.score >= MIN_SCORE_OPS; });

  var serviceLink = selectServiceLink_(message.toString(), customerPlan);

  return {
    faqs: faqResults.slice(0, 3),
    studentSite: studentSiteResults.slice(0, 3),
    sls: slsResults.slice(0, 3),
    ops: opsResults.slice(0, 2),
    serviceLink: serviceLink
  };
}

/**
 * メッセージから検索用の単語を動的に抽出する
 * 句読点分割 + カタカナ・英数字・漢字熟語の個別抽出 + 同義語展開
 * @param {string} msg - メッセージ（小文字化済み）
 * @param {Array<string>} [aiTerms] - AI分類で抽出されたキーワード（あれば優先追加）
 * @returns {Array<string>} 単語配列
 */
function extractMessageWords(msg, aiTerms) {
  var result = [];
  var seen = {};

  function add(w) {
    w = w.trim();
    if (w.length >= 2 && !seen[w]) {
      seen[w] = true;
      result.push(w);
    }
  }

  // AI抽出キーワード（最優先で追加）
  if (aiTerms && aiTerms.length > 0) {
    for (var t = 0; t < aiTerms.length; t++) {
      add(aiTerms[t].toLowerCase());
    }
  }

  // 句読点・記号で分割
  var words = msg.split(/[\s、。！？!?\n…・「」『』（）()【】\[\]]+/);
  for (var i = 0; i < words.length; i++) {
    add(words[i]);
  }

  // カタカナ語（2文字以上）
  var katakana = msg.match(/[\u30A0-\u30FF\u30FC]{2,}/g) || [];
  for (var k = 0; k < katakana.length; k++) add(katakana[k]);

  // 英数字（2文字以上）
  var alpha = msg.match(/[a-zA-Z][a-zA-Z0-9]{1,}/g) || [];
  for (var a = 0; a < alpha.length; a++) add(alpha[a].toLowerCase());

  // 漢字熟語（2文字以上）
  var kanji = msg.match(/[\u4E00-\u9FAF\u3400-\u4DBF]{2,}/g) || [];
  for (var j = 0; j < kanji.length; j++) add(kanji[j]);

  // 同義語展開: 抽出済みワードの同義語を追加
  var baseWords = result.slice();
  for (var s = 0; s < baseWords.length; s++) {
    var word = baseWords[s];
    for (var key in SYNONYM_MAP) {
      if (word.indexOf(key.toLowerCase()) !== -1 || key.toLowerCase().indexOf(word) !== -1) {
        var synonyms = SYNONYM_MAP[key];
        for (var sy = 0; sy < synonyms.length; sy++) {
          add(synonyms[sy].toLowerCase());
        }
      }
    }
  }

  return result;
}

/**
 * FAQナレッジを検索する（動的スコアリング）
 * @param {string} msg - メッセージ（小文字化済み）
 * @param {Array<string>} msgWords - 抽出済みメッセージ単語
 * @returns {Array} スコア付きFAQ結果
 */
function searchFAQ(msg, msgWords) {
  var faqData = getKnowledgeData(KB_CACHE_KEY_FAQ, SHEET_NAMES.KB_FAQ);
  if (faqData.length === 0) return [];

  var results = [];

  for (var i = 0; i < faqData.length; i++) {
    var faq = faqData[i];
    var question = (faq['質問'] || '').toLowerCase();
    var answer = (faq['回答'] || '').toLowerCase();
    var category = (faq['カテゴリ'] || '').toLowerCase();
    var courseName = (faq['関連コース名'] || '').toLowerCase();
    var score = 0;

    for (var w = 0; w < msgWords.length; w++) {
      var word = msgWords[w];
      if (question.indexOf(word) !== -1) score += 3;
      if (answer.indexOf(word) !== -1) score += 1;
      if (category.indexOf(word) !== -1) score += 2;
      if (courseName && courseName.indexOf(word) !== -1) score += 2;
    }

    if (score > 0) {
      results.push({
        score: score,
        id: faq['ID'] || '',
        category: faq['カテゴリ'] || '',
        question: faq['質問'] || '',
        answer: faq['回答'] || '',
        courseName: faq['関連コース名'] || '',
        link: faq['関連リンク'] || ''
      });
    }
  }

  results.sort(function(a, b) { return b.score - a.score; });
  return results;
}

/**
 * 受講生サイト講座を検索する（動的スコアリング）
 * @param {string} msg - メッセージ（小文字化済み）
 * @param {Array<string>} msgWords - 抽出済みメッセージ単語
 * @returns {Array} スコア付き講座結果
 */
function searchStudentSite(msg, msgWords) {
  var data = getKnowledgeData(KB_CACHE_KEY_STUDENT_SITE, SHEET_NAMES.KB_STUDENT_SITE);
  if (data.length === 0) return [];

  var results = [];

  for (var i = 0; i < data.length; i++) {
    var item = data[i];
    var name = (item['講座名'] || '').toLowerCase();
    var category = (item['カテゴリ'] || '').toLowerCase();
    var score = 0;

    if (name.length >= 3 && msg.indexOf(name) !== -1) {
      score += 5;
    }

    for (var w = 0; w < msgWords.length; w++) {
      var word = msgWords[w];
      if (name.indexOf(word) !== -1) score += 3;
      if (category.indexOf(word) !== -1) score += 1;
    }

    if (score > 0) {
      results.push({
        score: score,
        name: item['講座名'] || '',
        link: item['リンク'] || '',
        category: item['カテゴリ'] || ''
      });
    }
  }

  results.sort(function(a, b) { return b.score - a.score; });
  return results;
}

/**
 * サクセスラーニング アクションマップを検索する（動的スコアリング）
 * @param {string} msg - メッセージ（小文字化済み）
 * @param {Array<string>} msgWords - 抽出済みメッセージ単語
 * @returns {Array} スコア付きアクションマップ結果
 */
function searchSLS(msg, msgWords) {
  var data = getKnowledgeData(KB_CACHE_KEY_SLS, SHEET_NAMES.KB_SLS);
  if (data.length === 0) return [];

  var results = [];

  for (var i = 0; i < data.length; i++) {
    var item = data[i];
    var courseName = (item['コース名'] || '').toLowerCase();
    var mapName = (item['アクションマップ名'] || '').toLowerCase();
    var score = 0;

    if (mapName.length >= 3 && msg.indexOf(mapName) !== -1) {
      score += 5;
    }

    for (var w = 0; w < msgWords.length; w++) {
      var word = msgWords[w];
      if (mapName.indexOf(word) !== -1) score += 3;
      if (courseName.indexOf(word) !== -1) score += 2;
    }

    if (score > 0) {
      results.push({
        score: score,
        courseName: item['コース名'] || '',
        mapName: item['アクションマップ名'] || '',
        enrollLink: item['登録リンク'] || ''
      });
    }
  }

  results.sort(function(a, b) { return b.score - a.score; });
  return results;
}

/**
 * 運用ナレッジを検索する（動的スコアリング）
 * @param {string} msg - メッセージ（小文字化済み）
 * @param {Array<string>} msgWords - 抽出済みメッセージ単語
 * @param {string} customerPlan - 顧客のプラン名
 * @returns {Array} スコア付き運用結果
 */
function searchOps(msg, msgWords, customerPlan) {
  var opsData = getKnowledgeData(KB_CACHE_KEY_OPS, SHEET_NAMES.KB_OPS);
  if (opsData.length === 0) return [];

  var results = [];

  for (var i = 0; i < opsData.length; i++) {
    var ops = opsData[i];
    var itemName = (ops['項目名'] || '').toLowerCase();
    var targetPlan = (ops['対象プラン'] || '').toUpperCase();
    var content = (ops['内容/リンク'] || '').toLowerCase();
    var memo = (ops['メモ'] || '').toLowerCase();
    var score = 0;

    for (var w = 0; w < msgWords.length; w++) {
      var word = msgWords[w];
      if (itemName.indexOf(word) !== -1) score += 3;
      if (content.indexOf(word) !== -1) score += 1;
      if (memo.indexOf(word) !== -1) score += 1;
    }

    if (customerPlan && targetPlan) {
      if (targetPlan === '全プラン' || targetPlan === customerPlan.toUpperCase()) {
        score += 1;
      } else if (targetPlan !== '全プラン' && targetPlan !== '' && targetPlan !== customerPlan.toUpperCase()) {
        score = Math.max(0, score - 2);
      }
    }

    // 予約リンク・Zoom・汎用リンクはsearchOpsからは除外（selectServiceLink_で別途選定）
    var isServiceLink = /予約リンク|Zoomリンク|開催時間|対応時間|コワーキング|サポートLINE対応|ログインURL/.test(ops['項目名'] || '');
    if (isServiceLink) continue;

    if (score > 0) {
      results.push({
        score: score,
        itemName: ops['項目名'] || '',
        targetPlan: ops['対象プラン'] || '',
        content: ops['内容/リンク'] || '',
        memo: ops['メモ'] || ''
      });
    }
  }

  results.sort(function(a, b) { return b.score - a.score; });
  return results;
}

/**
 * メッセージの意図に応じて案内すべきサービスリンクを1つ選定する
 * 明示的にサービス名が言及されている場合のみ返す（文脈推測では返さない）
 * AIが文脈を判断してサービスを案内すべきかはAI側に委ねる
 * @returns {Object|null} { itemName, content, memo } or null
 */
function selectServiceLink_(msg, customerPlan) {
  if (!msg) return null;
  var m = msg.toLowerCase();

  var opsData = getKnowledgeData(KB_CACHE_KEY_OPS, SHEET_NAMES.KB_OPS);
  if (opsData.length === 0) return null;

  var serviceName = '';

  // 明示的にサービス名が言及されている場合のみマッチ
  if (/作業会/.test(m)) serviceName = '毎日作業会予約リンク';
  else if (/グルコン|グループコンサル/.test(m)) serviceName = '毎日作業会 Zoomリンク';
  else if (/オリエンテーション|オリエン/.test(m)) serviceName = 'オリエンテーション予約リンク';
  else if (/ゴール設定.*1on1|1on1.*ゴール|1on1.*予約/.test(m)) serviceName = 'ゴール設定1on1 予約リンク';

  if (!serviceName) return null;

  for (var i = 0; i < opsData.length; i++) {
    var name = opsData[i]['項目名'] || '';
    var plan = (opsData[i]['対象プラン'] || '').toUpperCase();
    if (name !== serviceName) continue;
    if (plan === '全プラン' || plan === (customerPlan || '').toUpperCase()) {
      return { itemName: name, content: opsData[i]['内容/リンク'] || '', memo: opsData[i]['メモ'] || '' };
    }
  }

  return null;
}

// ===================================================================
// AIプロンプト用整形
// ===================================================================

/**
 * 検索結果をAIプロンプト用テキストに整形する
 * @param {Object} results - searchKnowledge()の結果
 * @returns {string} 整形済みテキスト
 */
function formatKnowledgeForAI(results) {
  var parts = [];

  // FAQ
  if (results.faqs && results.faqs.length > 0) {
    parts.push('■ 関連FAQ:');
    for (var i = 0; i < results.faqs.length; i++) {
      var faq = results.faqs[i];
      var faqText = '  Q: ' + faq.question + '\n  A: ' + faq.answer;
      if (faq.link) {
        faqText += '\n  リンク: ' + faq.link;
      }
      if (faq.courseName) {
        faqText += '\n  関連コース: ' + faq.courseName;
      }
      parts.push(faqText);
    }
  }

  // 受講生サイト講座
  if (results.studentSite && results.studentSite.length > 0) {
    parts.push('■ 受講生サイト講座（ログインして講義を閲覧）:');
    for (var i = 0; i < results.studentSite.length; i++) {
      var lecture = results.studentSite[i];
      var lectureText = '  講座名: ' + lecture.name;
      if (lecture.link) {
        lectureText += '\n  リンク: ' + lecture.link;
      }
      parts.push(lectureText);
    }
  }

  // サクセスラーニング アクションマップ
  if (results.sls && results.sls.length > 0) {
    parts.push('■ サクセスラーニング コース登録（タップするだけでコース追加）:');
    for (var i = 0; i < results.sls.length; i++) {
      var sls = results.sls[i];
      var slsText = '  コース: ' + sls.courseName + ' → ' + sls.mapName;
      if (sls.enrollLink) {
        slsText += '\n  登録リンク: ' + sls.enrollLink;
      }
      parts.push(slsText);
    }
  }

  // 運用情報
  if (results.ops && results.ops.length > 0) {
    parts.push('■ 運用情報:');
    for (var i = 0; i < results.ops.length; i++) {
      var ops = results.ops[i];
      var opsText = '  ' + ops.itemName;
      if (ops.targetPlan) {
        opsText += '（対象: ' + ops.targetPlan + '）';
      }
      opsText += '\n  ' + ops.content;
      if (ops.memo) {
        opsText += '\n  備考: ' + ops.memo;
      }
      parts.push(opsText);
    }
  }

  // 文脈に応じたサービスリンク（1つだけ）
  if (results.serviceLink) {
    parts.push('■ 案内候補のサービスリンク（必要な場合のみ使用）:');
    var sl = results.serviceLink;
    parts.push('  ' + sl.itemName + '\n  ' + sl.content + (sl.memo ? '\n  備考: ' + sl.memo : ''));
  }

  if (parts.length === 0) {
    return '（該当するナレッジが見つかりませんでした）';
  }

  var header = '【ナレッジ使用ルール】\n'
    + '- 以下はキーワードマッチで自動取得した参考情報。全てを回答に含める必要はない\n'
    + '- 顧客のメッセージに直接関係するナレッジのみ使用すること\n'
    + '- リンクは「顧客が明確に求めている情報」に対してのみ添付する\n'
    + '- ログインURL（/login）は「ログインできない」問題の相談時のみ使う。それ以外では絶対に添付しない\n'
    + '- 作業会・グルコン等のリンクは、顧客が明示的にそのサービスに言及した場合のみ案内する\n'
    + '- 関連性が低いナレッジは無視してよい\n'
    + '- 確認が必要な質問（配布、特典、日程変更等）にはナレッジのリンクを貼らず「確認します」で止める\n\n';

  return header + parts.join('\n\n');
}
