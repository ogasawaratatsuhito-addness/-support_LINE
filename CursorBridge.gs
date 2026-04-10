/**
 * CursorBridge.gs
 * Cursor連携用Webアプリエンドポイント
 *
 * main.gs の doPost と競合しないよう、
 * 専用URL（?type=cursor）経由でアクセスする。
 *
 * 【使い方】
 * main.gs の doPost 先頭（カレンダー処理の直後）に以下を追加:
 *
 *   if (e.parameter && e.parameter.type === 'cursor') {
 *     return handleCursorRequest(e);
 *   }
 *
 */


// ─── 担当顧客リスト ──────────────────────────
var CURSOR_MY_CUSTOMERS = [
  { name: '神瑛一郎', plan: 'PRM' },
  { name: '岡本', plan: 'PRM' },
  { name: 'ｵｶ', plan: 'PRM' },
  { name: '池野', plan: 'STD' },
];


var CURSOR_MY_NAME = '小笠原';
var CURSOR_FETCH_LIMIT = 30;
var CURSOR_HISTORY_LINES = 40;

var CURSOR_STAFF = {
  '小笠原': { name: '小笠原【スキルプラス運営】', iconUrl: 'https://lh3.googleusercontent.com/d/1WtqIER_s8PobAKJJDrmDdoM-vcS8BZAN' },
  '土屋':   { name: 'つちや【スキルプラス運営】',   iconUrl: 'https://lh3.googleusercontent.com/d/17QJDQeXfbhSNCwhgDUCva36uIUTipuL3' },
  '高山':   { name: '高山【スキルプラス運営】',     iconUrl: '' },
  '中嶋':   { name: '中嶋【スキルプラス運営】',     iconUrl: '' },
  '玉城':   { name: '玉城【スキルプラス運営】',     iconUrl: '' },
  '小澤':   { name: '小澤【スキルプラス運営】',     iconUrl: '' },
  '原田':   { name: '原田【スキルプラス運営】',     iconUrl: '' },
  '鞘野':   { name: '鞘野【スキルプラス運営】',     iconUrl: '' },
  '川口':   { name: '川口【スキルプラス運営】',     iconUrl: '' },
  '駒井':   { name: '駒井【スキルプラス運営】',     iconUrl: '' },
  '鎌田':   { name: '鎌田【スキルプラス運営】',     iconUrl: '' }
};

// ─── Lステップ API設定（担当者別トリガー） ─────────────────
// ★ 各担当者ごとにトリガーURLを設定すること。
//   未設定（空文字）の担当者で送信すると LINE Push API フォールバックになり、
//   担当者アイコンなしの公式アカウントアイコンで送信される。
//   別の担当者のトリガーを使い回すことは絶対にしない（アイコン不一致を防ぐため）。
var LSTEP_API = {
  SPS: {
    token: '',
    triggers: {
      '小笠原': '', '土屋': '', '高山': '', '中嶋': '', '玉城': '',
      '小澤': '', '原田': '', '鞘野': '', '川口': '', '駒井': '', '鎌田': ''
    }
  },
  STD: {
    token: '84132f14-ab45-4cc3-b7a4-8ff505ee8f8b',
    triggers: {
      '小笠原': 'https://api.lineml.jp/v1/api-codes/691/triggers/dc67e5d0-2e81-432d-a826-13dcb0e91edf',
      '土屋':   'https://api.lineml.jp/v1/api-codes/691/triggers/2479a89b-94bf-4022-8325-7cfe310c39d6',
      '高山':   'https://api.lineml.jp/v1/api-codes/691/triggers/5761d14d-49cd-47b2-b93c-32c81ca55595',
      '中嶋':   'https://api.lineml.jp/v1/api-codes/691/triggers/da0ac6d6-7170-41f0-b1fe-2f120c44189e',
      '玉城':   'https://api.lineml.jp/v1/api-codes/691/triggers/0fdf6f3d-d172-4aa4-b960-01042d9f908d',
      '小澤':   '',
      '原田':   'https://api.lineml.jp/v1/api-codes/691/triggers/2b9dc696-e85c-4650-88b9-bc5341b1ea2b',
      '鞘野':   'https://api.lineml.jp/v1/api-codes/691/triggers/97a6b96a-30e6-4c6a-8b07-b11fee071f43',
      '川口':   'https://api.lineml.jp/v1/api-codes/691/triggers/8f3ef582-1df9-42be-bc53-e24049051c93',
      '中野':   'https://api.lineml.jp/v1/api-codes/691/triggers/8b7a5529-7ade-41cf-bcc3-485bbd6e4368',
      '内田':   'https://api.lineml.jp/v1/api-codes/691/triggers/e5ebfe78-ffd8-4b1f-8124-105a7154bcaf',
      '駒井':   '',
      '鎌田':   ''
    }
  },
  ELT: {
    token: '',
    triggers: {
      '小笠原': '', '土屋': '', '高山': '', '中嶋': '', '玉城': '',
      '小澤': '', '原田': '', '鞘野': '', '川口': '', '駒井': '', '鎌田': ''
    }
  },
  PRM: {
    token: '0ad32add-3e12-496e-a1b8-4765401a6705',
    triggers: {
      '小笠原': 'https://api.lineml.jp/v1/api-codes/913/triggers/e684b99c-bd02-4606-bfcb-64e9edbf77c4',
      '土屋':   'https://api.lineml.jp/v1/api-codes/913/triggers/a70ce991-a4db-4ef7-8668-19fce1878c68',
      '高山':   'https://api.lineml.jp/v1/api-codes/913/triggers/5b1b1c78-a79f-4f9a-b529-bf274e702a3a',
      '中嶋':   'https://api.lineml.jp/v1/api-codes/913/triggers/01f7babd-35fd-44d7-beea-ab9d6e3d24e9',
      '玉城':   'https://api.lineml.jp/v1/api-codes/913/triggers/3ad84f85-9fa3-44d9-9fe3-9bc15de554d9',
      '小澤':   '',
      '原田':   'https://api.lineml.jp/v1/api-codes/913/triggers/8d803f2e-a403-429f-a1f4-a3437b034097',
      '鞘野':   'https://api.lineml.jp/v1/api-codes/913/triggers/5cad27a9-a424-4b85-a67d-801dc5158e23',
      '川口':   'https://api.lineml.jp/v1/api-codes/913/triggers/f7d3a416-b819-41c6-8db7-90b749887801',
      '中野':   'https://api.lineml.jp/v1/api-codes/913/triggers/54a6f7a2-d7ac-4724-9080-e87f46b91792',
      '内田':   'https://api.lineml.jp/v1/api-codes/913/triggers/11af76e5-47ae-4689-a5d5-2ecd42edec4b',
      '駒井':   '',
      '鎌田':   ''
    }
  }
};

// ─── メインハンドラ ──────────────────────────

function handleCursorRequest(e) {
  var params = e.parameter || {};
  var action = params.action || 'fetch';

  if (action === 'fetch') {
    var filter = params.filter || 'all';
    var limit = parseInt(params.limit) || CURSOR_FETCH_LIMIT;
    return cursorFetch_(filter, limit);

  }

  if (action === 'daily') {
    return cursorFetchDaily_(params);
  }

  if (action === 'migrateDaily') {
    return cursorMigrateDaily_(params);
  }

  if (action === 'fillUserIds') {
    return cursorFillUserIds_(params);
  }

  if (action === 'fixNames') {
    return cursorFixNames_(params);
  }

  if (action === 'resetAndFixAll') {
    return cursorResetAndFixAll_(params);
  }

  if (action === 'dailyReply') {
    return cursorDailyReply_(params);
  }

  if (action === 'context') {
    return cursorContext_(params.customer, params.plan);
  }

  if (action === 'reply') {
    return cursorReply_(params);
  }

  if (action === 'done') {
    var rows = params.rows ? params.rows.split(',') : [];
    return cursorDone_(rows);
  }

  return cursorJsonResponse_({ error: 'unknown action: ' + action });
}

// ─── daily: 日別シートから未返信メッセージを取得 ──────────

function cursorFetchDaily_(params) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var dateStr = params.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  var planFilter = (params.plan || '').toUpperCase();
  var unrepliedOnly = params.unreplied !== 'false';
  var limit = parseInt(params.limit) || 100;
  var withContext = params.context !== 'false';

  var sheet = ss.getSheetByName(dateStr);
  if (!sheet) {
    return cursorJsonResponse_({ error: 'シート「' + dateStr + '」が見つかりません', items: [] });
  }

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return cursorJsonResponse_({ date: dateStr, count: 0, items: [] });

  var data = readDailySheetNormalized_(sheet);
  var items = [];
  var contextCache = {};

  for (var i = 0; i < data.length; i++) {
    if (items.length >= limit) break;

    var plan       = String(data[i][DAILY_COL.PLAN - 1]).trim();
    var storedUid  = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    var timestamp  = data[i][DAILY_COL.TIMESTAMP - 1];
    var customer   = String(data[i][DAILY_COL.NAME - 1]).trim();
    var lineName   = String(data[i][DAILY_COL.LINE_NAME - 1]).trim();
    var message    = String(data[i][DAILY_COL.MESSAGE - 1]).trim();
    var intent     = String(data[i][DAILY_COL.INTENT - 1]).trim();
    var aiReply    = String(data[i][DAILY_COL.AI_REPLY - 1]).trim();
    var humanReply = String(data[i][DAILY_COL.HUMAN_REPLY - 1]).trim();
    var staff      = String(data[i][DAILY_COL.STAFF - 1]).trim();
    var handoff    = String(data[i][DAILY_COL.HANDOFF - 1]).trim();
    var replied    = data[i][DAILY_COL.REPLIED - 1];
    var notes      = String(data[i][DAILY_COL.NOTES - 1]).trim();
    var rowNum     = i + 2;

    if (!message) continue;
    if (planFilter && plan !== planFilter) continue;

    if (unrepliedOnly) {
      if (replied === true) continue;
      if (humanReply && humanReply !== '(未入力)') continue;
    }

    var item = {
      row: rowNum,
      plan: plan,
      userId: storedUid,
      customer: customer,
      lineName: lineName,
      message: message,
      intent: intent,
      aiReply: aiReply,
      humanReply: humanReply,
      staff: staff,
      handoff: handoff,
      replied: replied === true,
      notes: notes
    };

    if (withContext) {
      var cacheKey = plan + ':' + customer;
      var ctx = contextCache[cacheKey];
      if (!ctx) {
        ctx = buildCustomerContext_(customer, plan, message);
        contextCache[cacheKey] = ctx;
      }
      item.customerInfo = ctx.customerInfo;
      item.recentHistory = ctx.recentHistory;
      item.knowledge = ctx.knowledge;
    }

    items.push(item);
  }

  return cursorJsonResponse_({ date: dateStr, count: items.length, items: items });
}

// ─── migrateDaily: 既存日別シートにB列(userId)を挿入 ─────────

function cursorMigrateDaily_(params) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dateStr = params.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');

  var sheet = ss.getSheetByName(dateStr);
  if (!sheet) {
    return cursorJsonResponse_({ error: 'シート「' + dateStr + '」が見つかりません' });
  }

  var header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (String(header[1]).trim() === 'userId') {
    return cursorJsonResponse_({ status: 'already_migrated', message: 'B列にuserIdが既に存在します' });
  }

  sheet.insertColumnBefore(2);
  sheet.getRange(1, 2).setValue('userId');
  sheet.getRange(1, 2).setFontWeight('bold').setBackground('#1a237e').setFontColor('#ffffff');

  var lastRow = sheet.getLastRow();
  var resolved = 0;

  if (lastRow >= 2) {
    var plans = sheet.getRange(2, DAILY_COL.PLAN, lastRow - 1, 1).getValues();
    var names = sheet.getRange(2, DAILY_COL.NAME, lastRow - 1, 1).getValues();
    var lineNames = sheet.getRange(2, DAILY_COL.LINE_NAME, lastRow - 1, 1).getValues();

    for (var i = 0; i < lastRow - 1; i++) {
      var plan = String(plans[i][0]).trim();
      var name = String(names[i][0]).trim();
      var ln = String(lineNames[i][0]).trim();

      var uid = resolveUserId_(name, ln, plan);
      if (uid) {
        sheet.getRange(i + 2, DAILY_COL.USER_ID).setValue(uid);
        resolved++;
      }
    }
  }

  sheet.setColumnWidth(DAILY_COL.USER_ID, 10);
  sheet.hideColumns(DAILY_COL.USER_ID);

  return cursorJsonResponse_({
    status: 'migrated',
    date: dateStr,
    totalRows: lastRow - 1,
    resolvedUserIds: resolved
  });
}

// ─── fillUserIds: 日別シートの空userIdを一括補填 ──────────

function cursorFillUserIds_(params) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dateStr = params.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');

  var sheet = ss.getSheetByName(dateStr);
  if (!sheet) return cursorJsonResponse_({ error: 'シート「' + dateStr + '」が見つかりません' });

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return cursorJsonResponse_({ status: 'empty', filled: 0 });

  var logEntries = buildUidMapFromWebhookLog_();

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_COL.MESSAGE).getValues();

  // ステップ1: シート内の同一顧客からコピーするためのマップ
  var internalMap = {};
  for (var i = 0; i < data.length; i++) {
    var existingUid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    if (existingUid) {
      var k = String(data[i][DAILY_COL.NAME - 1]).trim() + '|' + String(data[i][DAILY_COL.PLAN - 1]).trim();
      if (!internalMap[k]) internalMap[k] = existingUid;
    }
  }

  var filled = 0;

  for (var i = 0; i < data.length; i++) {
    var currentUid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    if (currentUid) continue;

    var plan = String(data[i][DAILY_COL.PLAN - 1]).trim();
    var name = String(data[i][DAILY_COL.NAME - 1]).trim();
    var msg = String(data[i][DAILY_COL.MESSAGE - 1]).trim();
    var row = i + 2;
    var uid = '';

    // 1. シート内の同一顧客からコピー
    var ik = name + '|' + plan;
    if (internalMap[ik]) uid = internalMap[ik];

    // 2. Webhookログ: メッセージ本文 + プランで突合（最も正確）
    if (!uid && msg) {
      var msgFirst = msg.split('\n')[0].substring(0, 80);
      for (var j = logEntries.length - 1; j >= 0; j--) {
        var entry = logEntries[j];
        if (entry.plan !== plan) continue;
        if (!entry.text) continue;
        var logFirst = entry.text.split('\n')[0].substring(0, 80);
        if (logFirst === msgFirst) {
          uid = entry.uid;
          break;
        }
      }
    }

    if (uid) {
      sheet.getRange(row, DAILY_COL.USER_ID).setValue(uid);
      if (!internalMap[ik]) internalMap[ik] = uid;
      filled++;
    }
  }

  return cursorJsonResponse_({ status: 'done', date: dateStr, totalRows: lastRow - 1, filled: filled });
}

// ─── resetAndFixAll: B列クリア → メッセージ突合でuserIdを再設定 → 名前を修正 ───

function cursorResetAndFixAll_(params) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dateStr = params.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');

  var sheet = ss.getSheetByName(dateStr);
  if (!sheet) return cursorJsonResponse_({ error: 'シート「' + dateStr + '」が見つかりません' });

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return cursorJsonResponse_({ status: 'empty' });

  // ステップ1: B列（userId）を全クリア
  sheet.getRange(2, DAILY_COL.USER_ID, lastRow - 1, 1).clearContent();

  // ステップ2: Webhookログからメッセージ本文+プラン+タイムスタンプで突合
  var logEntries = buildUidMapFromWebhookLog_();

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_COL.MESSAGE).getValues();
  var uidFilled = 0;
  var skippedAmbiguous = 0;

  for (var i = 0; i < data.length; i++) {
    var plan = String(data[i][DAILY_COL.PLAN - 1]).trim();
    var msg = String(data[i][DAILY_COL.MESSAGE - 1]).trim();
    var sheetTs = data[i][DAILY_COL.TIMESTAMP - 1];
    var row = i + 2;

    if (!msg) continue;

    var sheetTime = null;
    if (sheetTs instanceof Date) {
      sheetTime = sheetTs.getTime();
    } else if (sheetTs) {
      sheetTime = new Date(sheetTs).getTime();
    }

    var msgFirst = msg.split('\n')[0].substring(0, 80);
    var candidates = [];

    for (var j = 0; j < logEntries.length; j++) {
      var entry = logEntries[j];
      if (entry.plan !== plan) continue;
      if (!entry.text) continue;
      var logFirst = entry.text.split('\n')[0].substring(0, 80);
      if (logFirst !== msgFirst) continue;

      // タイムスタンプが120秒以内か確認
      if (sheetTime && entry.timeMs) {
        var diff = Math.abs(sheetTime - entry.timeMs);
        if (diff > 120000) continue;
      }

      candidates.push(entry.uid);
    }

    // 候補が1つ、または全て同一uidの場合のみ採用
    var uniqueUids = [];
    for (var c = 0; c < candidates.length; c++) {
      if (uniqueUids.indexOf(candidates[c]) === -1) uniqueUids.push(candidates[c]);
    }

    if (uniqueUids.length === 1) {
      sheet.getRange(row, DAILY_COL.USER_ID).setValue(uniqueUids[0]);
      uidFilled++;
    } else if (uniqueUids.length > 1) {
      skippedAmbiguous++;
    }
  }

  // ステップ3: userId → 顧客DBから正しい名前を逆引きして修正
  var uidToCustomer = {};
  var plans = ['PRM', 'ELT', 'STD', 'SPS'];
  for (var p = 0; p < plans.length; p++) {
    var dbSheetName = PLAN_SHEET_MAP[plans[p]];
    if (!dbSheetName) continue;
    try {
      var dbSheet = getSheet(dbSheetName);
      var dbLastRow = dbSheet.getLastRow();
      if (dbLastRow < 2) continue;
      var dbData = dbSheet.getRange(2, 1, dbLastRow - 1, DB_COL.LINE_NAME).getValues();
      for (var d = 0; d < dbData.length; d++) {
        var dbUid = String(dbData[d][DB_COL.LSTEP_ID - 1]).trim();
        if (!dbUid) continue;
        uidToCustomer[dbUid] = {
          name: String(dbData[d][DB_COL.NAME - 1]).trim(),
          lineName: String(dbData[d][DB_COL.LINE_NAME - 1]).trim()
        };
      }
    } catch (_) {}
  }

  var nameFixed = 0;
  var nameChanges = [];

  var refreshed = sheet.getRange(2, 1, lastRow - 1, DAILY_COL.LINE_NAME).getValues();
  for (var i = 0; i < refreshed.length; i++) {
    var uid = String(refreshed[i][DAILY_COL.USER_ID - 1]).trim();
    if (!uid) continue;

    var currentName = String(refreshed[i][DAILY_COL.NAME - 1]).trim();
    var row = i + 2;

    var correct = uidToCustomer[uid];
    if (!correct) continue;

    if (currentName !== correct.name) {
      sheet.getRange(row, DAILY_COL.NAME).setValue(correct.name);
      sheet.getRange(row, DAILY_COL.LINE_NAME).setValue(correct.lineName);
      nameChanges.push(currentName + ' → ' + correct.name);
      nameFixed++;
    }
  }

  return cursorJsonResponse_({
    status: 'done',
    date: dateStr,
    totalRows: lastRow - 1,
    uidFilled: uidFilled,
    skippedAmbiguous: skippedAmbiguous,
    nameFixed: nameFixed,
    changes: nameChanges
  });
}

// ─── fixNames: userIdから正しい顧客名を逆引きして修正 ─────

function cursorFixNames_(params) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dateStr = params.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');

  var sheet = ss.getSheetByName(dateStr);
  if (!sheet) return cursorJsonResponse_({ error: 'シート「' + dateStr + '」が見つかりません' });

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return cursorJsonResponse_({ status: 'empty' });

  var data = sheet.getRange(2, 1, lastRow - 1, DAILY_COL.LINE_NAME).getValues();

  // userId → 正しい顧客名のマップを全顧客DBから構築
  var uidToCustomer = {};
  var plans = ['PRM', 'ELT', 'STD', 'SPS'];
  for (var p = 0; p < plans.length; p++) {
    var dbSheetName = PLAN_SHEET_MAP[plans[p]];
    if (!dbSheetName) continue;
    try {
      var dbSheet = getSheet(dbSheetName);
      var dbLastRow = dbSheet.getLastRow();
      if (dbLastRow < 2) continue;
      var dbData = dbSheet.getRange(2, 1, dbLastRow - 1, DB_COL.LINE_NAME).getValues();
      for (var d = 0; d < dbData.length; d++) {
        var uid = String(dbData[d][DB_COL.LSTEP_ID - 1]).trim();
        if (!uid) continue;
        uidToCustomer[uid] = {
          name: String(dbData[d][DB_COL.NAME - 1]).trim(),
          lineName: String(dbData[d][DB_COL.LINE_NAME - 1]).trim(),
          plan: plans[p]
        };
      }
    } catch (_) {}
  }

  var fixed = 0;
  var fixes = [];

  for (var i = 0; i < data.length; i++) {
    var uid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    if (!uid) continue;

    var currentName = String(data[i][DAILY_COL.NAME - 1]).trim();
    var row = i + 2;

    var correct = uidToCustomer[uid];
    if (!correct) continue;

    if (currentName !== correct.name) {
      sheet.getRange(row, DAILY_COL.NAME).setValue(correct.name);
      if (correct.lineName) {
        sheet.getRange(row, DAILY_COL.LINE_NAME).setValue(correct.lineName);
      }
      fixes.push({ row: row, old: currentName, new: correct.name });
      fixed++;
    }
  }

  return cursorJsonResponse_({ status: 'done', date: dateStr, fixed: fixed, details: fixes });
}

function buildUidMapFromWebhookLog_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName('生Webhookログ');
  if (!logSheet) return [];

  var lastRow = logSheet.getLastRow();
  if (lastRow <= 1) return [];

  var logData = logSheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var entries = [];

  for (var i = 0; i < logData.length; i++) {
    var timestamp = String(logData[i][0]).trim();
    var params = String(logData[i][1]);
    var body = String(logData[i][4]);
    if (!body || body === '(ボディなし)') continue;

    var uidMatch = body.match(/"userId"\s*:\s*"(U[0-9a-f]{32})"/);
    if (!uidMatch) continue;

    var plan = '';
    var planMatch = params.match(/"plan"\s*:\s*"([^"]+)"/);
    if (planMatch) plan = planMatch[1];

    var msgText = '';
    var textMatch = body.match(/"text"\s*:\s*"((?:[^"\\]|\\.)*)"/);
    if (textMatch) msgText = textMatch[1].replace(/\\n/g, '\n').replace(/\\"/g, '"');

    var timeMs = 0;
    try { timeMs = new Date(timestamp).getTime(); } catch (_) {}

    entries.push({
      timestamp: timestamp,
      timeMs: timeMs,
      uid: uidMatch[1],
      plan: plan,
      text: msgText
    });
  }

  return entries;
}

// ─── dailyReply: 日別シートに返信を書き込み＋LINE送信 ───────

function cursorDailyReply_(params) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dateStr = params.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  var rowNum = parseInt(params.row) || 0;
  var text = params.text || '';
  var staffName = params.staff || CURSOR_MY_NAME;
  var sendLine = params.send !== 'false';
  var plan = params.plan || '';
  var customerName = params.customer || '';

  if (!text) return cursorJsonResponse_({ error: 'text is required' });
  if (!rowNum) return cursorJsonResponse_({ error: 'row is required' });

  var sheet = ss.getSheetByName(dateStr);
  if (!sheet) return cursorJsonResponse_({ error: 'シート「' + dateStr + '」が見つかりません' });

  if (!plan) plan = String(sheet.getRange(rowNum, DAILY_COL.PLAN).getValue()).trim();
  if (!customerName) customerName = String(sheet.getRange(rowNum, DAILY_COL.NAME).getValue()).trim();
  var lineName = String(sheet.getRange(rowNum, DAILY_COL.LINE_NAME).getValue()).trim();

  var sendResult = { sent: false };

  if (sendLine) {
    var userId = resolveUserId_(customerName, lineName, plan);
    if (!userId) {
      return cursorJsonResponse_({ error: 'userId を解決できません（顧客: ' + customerName + ', プラン: ' + plan + '）' });
    }

    sendResult = sendMessageWithFallback_(userId, text, plan, staffName);
    if (!sendResult.sent) {
      return cursorJsonResponse_({ error: sendResult.error });
    }
    sendResult.userId = userId;
  }

  sheet.getRange(rowNum, DAILY_COL.HUMAN_REPLY).setValue(text);
  sheet.getRange(rowNum, DAILY_COL.STAFF).setValue(staffName);
  sheet.getRange(rowNum, getActualDailyCol_(sheet, DAILY_COL.REPLIED)).setValue(true);

  var ts = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MM/dd HH:mm');
  var actualNotesCol = getActualDailyCol_(sheet, DAILY_COL.NOTES);
  var existing = String(sheet.getRange(rowNum, actualNotesCol).getValue());
  var note = existing
    ? existing + '\n[' + ts + '] Cursorから送信'
    : '[' + ts + '] Cursorから送信';
  sheet.getRange(rowNum, actualNotesCol).setValue(note);

  if (customerName && plan) {
    try { updateHistoryWithFinalReply(customerName, plan, text); } catch (e) {}
  }

  return cursorJsonResponse_({
    success: true,
    row: rowNum,
    staff: staffName,
    send: sendResult
  });
}

// ─── fetch: 未対応メッセージを返す（顧客コンテキスト付き） ───

function cursorFetch_(filter, limit) {
  var sheet = getSheet(SHEET_NAMES.SUPPORT);
  if (!sheet) return cursorJsonResponse_({ error: 'sheet not found', items: [] });

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return cursorJsonResponse_({ items: [] });

  var data = sheet.getRange(1, 1, lastRow, COL.NOTES).getValues();
  var items = [];
  var contextCache = {};

  for (var i = 1; i < data.length; i++) {
    if (items.length >= limit) break;

    var plan     = String(data[i][COL.PLAN - 1]).trim();
    var customer = String(data[i][COL.NAME - 1]).trim();
    var lineName = String(data[i][COL.LINE_NAME - 1]).trim();
    var message  = String(data[i][COL.MESSAGE - 1]).trim();
    var intent   = String(data[i][COL.INTENT - 1]).trim();
    var urgency  = String(data[i][COL.URGENCY - 1]).trim();
    var action   = String(data[i][COL.ACTION - 1]).trim();
    var aiReply  = String(data[i][COL.DRAFT - 1]).trim();
    var status   = data[i][COL.STATUS - 1];
    var staff    = String(data[i][COL.STAFF - 1]).trim();
    var rowNum   = i + 1;

    if (!message) continue;
    if (aiReply) continue;

    if (status === true || status === 'TRUE'
        || String(status).indexOf('送信済み') >= 0
        || String(status).indexOf('対応済み') >= 0
        || String(status).indexOf('スキップ') >= 0) {
      continue;
    }

    // filter=mine の場合のみ担当顧客チェック
    if (filter === 'mine') {
      var isMyCustomer = false;
      for (var c = 0; c < CURSOR_MY_CUSTOMERS.length; c++) {
        var mc = CURSOR_MY_CUSTOMERS[c];
        if ((customer.indexOf(mc.name) >= 0 || lineName.indexOf(mc.name) >= 0)
            && plan === mc.plan) {
          isMyCustomer = true;
          break;
        }
      }
      if (!isMyCustomer) continue;
    }

    // 顧客コンテキストを取得（同一顧客はキャッシュ）
    var cacheKey = plan + ':' + customer;
    var ctx = contextCache[cacheKey];
    if (!ctx) {
      ctx = buildCustomerContext_(customer, plan, message);
      contextCache[cacheKey] = ctx;
    }

    var userId = resolveUserId_(customer, lineName, plan);

    items.push({
      rowNum: rowNum,
      plan: plan,
      customer: customer,
      lineName: lineName,
      userId: userId,
      message: message,
      intent: intent,
      urgency: urgency,
      action: action,
      staff: staff,
      customerInfo: ctx.customerInfo,
      recentHistory: ctx.recentHistory,
      knowledge: ctx.knowledge
    });
  }

  return cursorJsonResponse_({ count: items.length, items: items });
}

// ─── context: 特定顧客の詳細情報を返す ────────────

function cursorContext_(customerName, planName) {
  if (!customerName) {
    return cursorJsonResponse_({ error: 'customer param required' });
  }
  if (!planName) {
    var found = findCustomerByName(customerName);
    if (found) {
      planName = found.plan;
    } else {
      return cursorJsonResponse_({ error: 'customer not found: ' + customerName });
    }
  }

  var ctx = buildCustomerContext_(customerName, planName, '');

  var fullHistory = '';
  try {
    fullHistory = getConvLog_(planName, customerName) || '(履歴なし)';
  } catch (e) {
    fullHistory = '(取得エラー: ' + e.message + ')';
  }

  var actionLog = '';
  try {
    actionLog = getActionLog_(planName, customerName) || '(なし)';
  } catch (e) {
    actionLog = '(取得エラー)';
  }

  return cursorJsonResponse_({
    customer: customerName,
    plan: planName,
    customerInfo: ctx.customerInfo,
    fullHistory: fullHistory,
    actionLog: actionLog,
    knowledge: ctx.knowledge
  });
}

// ─── 顧客コンテキスト構築（fetch/context共通） ─────────

function buildCustomerContext_(customerName, planName, message) {
  var customerInfo = '(顧客情報なし)';
  var recentHistory = '(履歴なし)';
  var knowledge = '';

  try {
    if (customerName && planName && PLAN_SHEET_MAP[planName]) {
      var custData = getCustomerData(customerName, planName);
      if (custData && custData.found) {
        customerInfo = formatCustomerInfoForAI(custData);
      }
    }
  } catch (e) {
    customerInfo = '(取得エラー: ' + e.message + ')';
  }

  try {
    if (customerName && planName && PLAN_SHEET_MAP[planName]) {
      var fullLog = getConvLog_(planName, customerName);
      if (fullLog) {
        recentHistory = trimConvLog_(fullLog, CURSOR_HISTORY_LINES);
      }
    }
  } catch (e) {
    recentHistory = '(取得エラー: ' + e.message + ')';
  }

  try {
    if (message) {
      var results = searchKnowledge(message, planName);
      knowledge = formatKnowledgeForAI(results);
    }
  } catch (e) {
    knowledge = '(取得エラー)';
  }

  return {
    customerInfo: customerInfo,
    recentHistory: recentHistory,
    knowledge: knowledge
  };
}

// ─── reply: LINEに返信送信（スタッフアイコン付き） ──────

function cursorReply_(params) {
  var userId = params.userId || '';
  var plan = params.plan || '';
  var text = params.text || '';
  var staffName = params.staff || CURSOR_MY_NAME;
  var rowNum = parseInt(params.row) || 0;
  var customerName = params.customer || '';

  if (!text) return cursorJsonResponse_({ error: 'text is required' });
  if (!plan) return cursorJsonResponse_({ error: 'plan is required' });

  // userId解決
  if (!userId && customerName) {
    userId = resolveUserId_(customerName, '', plan);
  }
  if (!userId) {
    return cursorJsonResponse_({ error: 'userId could not be resolved. Provide userId or customer+plan.' });
  }



  // Lステップ API → LINE Push API フォールバック
  var sendResult = sendMessageWithFallback_(userId, text, plan, staffName);
  if (!sendResult.sent) {
    return cursorJsonResponse_({ error: sendResult.error });
  }

  // シート更新
  if (rowNum > 1) {
    try {
      var sheet = getSheet(SHEET_NAMES.SUPPORT);
      var ts = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MM/dd HH:mm');
      sheet.getRange(rowNum, COL.DRAFT).setValue(text);
      sheet.getRange(rowNum, COL.STATUS).setValue(true);
      sheet.getRange(rowNum, COL.STAFF).setValue(staffName);
      var existing = String(sheet.getRange(rowNum, COL.NOTES).getValue());
      var note = existing
        ? existing + '\n[' + ts + '] Cursorから送信済み'
        : '[' + ts + '] Cursorから送信済み';
      sheet.getRange(rowNum, COL.NOTES).setValue(note);
    } catch (e) {
      Logger.log('シート更新エラー: ' + e.message);
    }
  }

  // 会話履歴更新
  if (customerName && plan) {
    try {
      updateHistoryWithFinalReply(customerName, plan, text);
    } catch (e) {
      Logger.log('会話履歴更新エラー: ' + e.message);
    }
  }

  return cursorJsonResponse_({ success: true, userId: userId, staff: staffName, send: sendResult });
}



// ─── userId解決ヘルパー ─────────────────────────

function resolveUserId_(customerName, lineName, plan) {
  if (/^U[0-9a-f]{32}$/.test(customerName)) return customerName;
  if (/^U[0-9a-f]{32}$/.test(lineName)) return lineName;

  // 1. 顧客名で顧客DB検索
  try {
    if (customerName && plan && PLAN_SHEET_MAP[plan]) {
      var custData = getCustomerData(customerName, plan);
      if (custData && custData.found && custData.lstepId) {
        return custData.lstepId;
      }
    }
  } catch (e) {
    Logger.log('userId解決エラー(名前検索): ' + e.message);
  }

  // 2. LINE名で顧客DB検索（名前で見つからない or LSTEP_IDが空の場合）
  try {
    if (lineName) {
      var byLineName = findCustomerByLineName(lineName, plan);
      if (byLineName && byLineName.found && byLineName.lstepId) {
        return byLineName.lstepId;
      }
    }
  } catch (e) {
    Logger.log('userId解決エラー(LINE名検索): ' + e.message);
  }

  // 3. 顧客名がLINE名と異なる場合、顧客名でもLINE名検索
  try {
    if (customerName && customerName !== lineName) {
      var byName = findCustomerByLineName(customerName, plan);
      if (byName && byName.found && byName.lstepId) {
        return byName.lstepId;
      }
    }
  } catch (e) {
    Logger.log('userId解決エラー(顧客名LINE名検索): ' + e.message);
  }

  // 4. 生Webhookログから検索（直近24時間、LINE名 or 顧客名でJSON内を検索）
  try {
    var foundUid = searchWebhookLogForUserId_(customerName, lineName);
    if (foundUid) return foundUid;
  } catch (e) {
    Logger.log('userId解決エラー(Webhookログ検索): ' + e.message);
  }

  return '';
}

function searchWebhookLogForUserId_(customerName, lineName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('生Webhookログ');
  if (!sheet) return '';

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return '';

  var searchStart = Math.max(2, lastRow - 500);
  var data = sheet.getRange(searchStart, 1, lastRow - searchStart + 1, 5).getValues();

  var searchTerms = [];
  if (lineName) searchTerms.push(lineName);
  if (customerName && customerName !== lineName) searchTerms.push(customerName);
  if (searchTerms.length === 0) return '';

  for (var i = data.length - 1; i >= 0; i--) {
    var body = String(data[i][4]);
    if (!body || body === '(ボディなし)') continue;

    var matched = false;
    for (var s = 0; s < searchTerms.length; s++) {
      if (body.indexOf(searchTerms[s]) >= 0) { matched = true; break; }
    }
    if (!matched) continue;

    var uidMatch = body.match(/"userId"\s*:\s*"(U[0-9a-f]{32})"/);
    if (uidMatch) return uidMatch[1];
  }

  return '';
}

// ─── done: 対応済みに更新 ─────────────────────

function cursorDone_(rows) {
  var sheet = getSheet(SHEET_NAMES.SUPPORT);
  if (!sheet) return cursorJsonResponse_({ error: 'sheet not found', updated: 0 });

  var ts = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'MM/dd HH:mm');
  var updated = 0;

  for (var r = 0; r < rows.length; r++) {
    var rowNum = parseInt(rows[r], 10);
    if (!rowNum || rowNum <= 1) continue;

    var currentStatus = sheet.getRange(rowNum, COL.STATUS).getValue();
    if (currentStatus === true) continue;

    sheet.getRange(rowNum, COL.STATUS).setValue(true);
    sheet.getRange(rowNum, COL.STAFF).setValue(CURSOR_MY_NAME);

    var existing = String(sheet.getRange(rowNum, COL.NOTES).getValue());
    var note = existing
      ? existing + '\n[' + ts + '] Cursorで対応済み'
      : '[' + ts + '] Cursorで対応済み';
    sheet.getRange(rowNum, COL.NOTES).setValue(note);

    updated++;
  }

  return cursorJsonResponse_({ updated: updated });
}

// ─── Lステップ API送信 ─────────────────────────

var STAFF_NAME_NORMALIZE = {
  '小笠原龍一': '小笠原',
  '高山裕貴':   '高山',
  '鞘野緑':     '鞘野',
  '中野宏一':   '中野',
  '中嶋明優':   '中嶋'
};

function sendViaLstepApi_(userId, text, plan, staffName) {
  var apiConfig = LSTEP_API[plan];
  if (!apiConfig) {
    return { sent: false, error: 'プラン ' + plan + ' のLステップAPI設定がありません', fallback: true };
  }

  if (!apiConfig.token) {
    return { sent: false, error: 'プラン ' + plan + ' のLステップAPIトークンが未設定です', fallback: true };
  }

  // フルネーム → 苗字に正規化（プルダウンでフルネームが選ばれた場合の対応）
  var normalizedName = STAFF_NAME_NORMALIZE[staffName] || staffName;

  var endpoint = apiConfig.triggers[normalizedName];
  if (!endpoint) {
    // ★ 別の担当者のトリガーにフォールバックしない（アイコン不一致を防ぐ）
    Logger.log('⚠️ 担当者「' + staffName + '」のLステップトリガーが未設定（プラン: ' + plan + '）→ LINE Push APIにフォールバック');
    return { sent: false, error: '担当者「' + staffName + '」のLステップAPIトリガーが未設定です（プラン: ' + plan + '）。LSTEP_API設定にトリガーURLを追加してください。', fallback: true };
  }

  var payload = {
    uid: userId,
    params: {
      message_text: text
    }
  };

  try {
    var response = UrlFetchApp.fetch(endpoint, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'Authorization': 'Bearer ' + apiConfig.token },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    var code = response.getResponseCode();
    var body = response.getContentText();

    if (code >= 200 && code < 300) {
      return { sent: true, via: 'lstep', responseCode: code };
    }

    return { sent: false, error: 'Lステップ API エラー (' + code + '): ' + body, fallback: true };
  } catch (e) {
    return { sent: false, error: 'Lステップ API 例外: ' + e.message, fallback: true };
  }
}

function sendMessageWithFallback_(userId, text, plan, staffName) {
  var result = sendViaLstepApi_(userId, text, plan, staffName);
  if (result.sent) return result;

  Logger.log('Lステップ送信失敗: plan=' + plan + ', staff=' + staffName + ', error=' + (result.error || ''));

  if (!result.fallback) return result;

  // LINE Push API フォールバック（公式アカウントのアイコンで送信）
  try {
    var config = getConfig();
    var token = config.lineChannelAccessToken[plan];
    if (token) {
      sendLinePushMessage(userId, text, token);
      Logger.log('LINE Push APIフォールバック成功: plan=' + plan + ', staff=' + staffName);
      return { sent: true, via: 'line_push_fallback' };
    }
    Logger.log('LINE Push APIフォールバック不可: プラン ' + plan + ' のチャネルアクセストークンが未設定');
  } catch (e) {
    Logger.log('LINE Push APIフォールバック失敗: ' + e.message);
  }

  return result;
}


function syncReplyToLstep_(userId, text, plan, staffName, config) {
  var lstepUrl = config.lstepWebhookUrl[plan];
  if (!lstepUrl) return { synced: false, reason: 'Webhook URL未設定' };

  var staffInfo = CURSOR_STAFF[staffName];
  var senderName = staffInfo ? staffInfo.name : staffName;

  var fakeWebhook = {
    destination: 'cursor_bridge',
    events: [{
      type: 'message',
      message: {
        type: 'text',
        id: 'cb_' + new Date().getTime(),
        text: text
      },
      timestamp: new Date().getTime(),
      source: {
        type: 'user',
        userId: userId
      },
      replyToken: '00000000000000000000000000000000',
      mode: 'active',
      _cursorBridge: {
        direction: 'outbound',
        staff: senderName
      }
    }]
  };

  var payloadStr = JSON.stringify(fakeWebhook);

  var headers = { 'Content-Type': 'application/json' };
  var settingsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.SETTINGS);
  if (settingsSheet) {
    var secretKey = 'LINE_CHANNEL_SECRET_' + plan;
    var settingsData = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues();
    for (var i = 0; i < settingsData.length; i++) {
      if (String(settingsData[i][0]).trim() === secretKey && settingsData[i][1]) {
        var secret = settingsData[i][1].toString().trim();
        var signature = Utilities.computeHmacSha256Signature(payloadStr, secret);
        headers['X-Line-Signature'] = Utilities.base64Encode(signature);
        break;
      }
    }
  }

  try {
    var res = UrlFetchApp.fetch(lstepUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: headers,
      payload: payloadStr,
      muteHttpExceptions: true
    });
    return { synced: true, responseCode: res.getResponseCode() };
  } catch (e) {
    return { synced: false, reason: e.message };
  }
}

// ─── ユーティリティ ──────────────────────────

function cursorJsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
