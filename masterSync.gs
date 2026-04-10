// ===================================================================
// マスタ同期: マスタ要確認→userIdマスタ→日別シート の自動連携
// ===================================================================

/**
 * userIdマスタからuserIdで顧客情報を検索する（Webhook処理の最優先ソース）
 * 5分間キャッシュして高速化
 * @param {string} userId
 * @returns {Object|null} {name, lineName, plan, regId, lstep} or null
 */
function findCustomerByMaster_(userId) {
  if (!userId) return null;

  var cache = CacheService.getScriptCache();
  var cacheKey = 'master_' + userId;
  var cached = cache.get(cacheKey);
  if (cached) {
    try {
      var parsed = JSON.parse(cached);
      return parsed.found ? parsed : null;
    } catch (_) {}
  }

  var masterMap = getMasterMapCached_();
  var entry = masterMap[userId];

  if (entry && entry.name) {
    var result = {
      name: entry.name,
      lineName: entry.lineName,
      plan: entry.plan,
      regId: entry.regId,
      lstep: entry.lstep,
      found: true
    };
    cache.put(cacheKey, JSON.stringify(result), 300);
    return result;
  }

  cache.put(cacheKey, JSON.stringify({ found: false }), 300);
  return null;
}


/**
 * userIdマスタ全体をキャッシュ付きで読み込む
 */
function getMasterMapCached_() {
  var cache = CacheService.getScriptCache();
  var mapJson = cache.get('master_full_map');
  if (mapJson) {
    try { return JSON.parse(mapJson); } catch (_) {}
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName('userIdマスタ');
  if (!ws) return {};

  var data = ws.getDataRange().getValues();
  var map = {};
  for (var i = 1; i < data.length; i++) {
    var uid = String(data[i][0]).trim();
    var status = String(data[i][6]).trim();
    if (!uid || status.indexOf('未解決') >= 0) continue;

    map[uid] = {
      name: String(data[i][1]).trim(),
      lineName: String(data[i][2]).trim(),
      plan: String(data[i][3]).trim(),
      regId: String(data[i][4]).trim(),
      lstep: String(data[i][5]).trim()
    };
  }

  try {
    cache.put('master_full_map', JSON.stringify(map), 300);
  } catch (_) {}

  return map;
}

/**
 * userIdマスタのLINE名を更新する（LINE名変更検知時にGASから呼ばれる）
 */
function updateMasterLineName_(userId, newLineName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ws = ss.getSheetByName('userIdマスタ');
  if (!ws) return;

  var data = ws.getRange(2, 1, ws.getLastRow() - 1, 3).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === userId) {
      ws.getRange(i + 2, 3).setValue(newLineName);
      // キャッシュをクリア
      try {
        var cache = CacheService.getScriptCache();
        cache.remove('master_' + userId);
        cache.remove('master_full_map');
      } catch (_) {}
      return;
    }
  }
}


/**
 * 統合onEditトリガー（installable onEdit で設定）
 * - マスタ要確認のF列編集 → マスタ＆日別シート自動更新
 * - 日別シートのチェック編集 → 他の日別シートにも同期
 */
function onMasterConfirmEdit(e) {
  if (!e || !e.source || !e.range) return;
  try {
    var sheet = e.source.getActiveSheet();
    var sheetName = sheet.getName();

    // 日別シート（yyyy/MM/dd形式）のチェック同期
    if (sheetName.match(/^\d{4}\/\d{2}\/\d{2}$/)) {
      syncCheckAcrossDailySheets_(e, sheet, sheetName);
      return;
    }

    if (sheetName !== 'マスタ要確認') return;

    var col = e.range.getColumn();
    var row = e.range.getRow();
    if (col !== 6 || row <= 1) return;

    var confirmedName = String(e.range.getValue()).trim();
    if (!confirmedName) return;

    var rowData = sheet.getRange(row, 1, 1, 6).getValues()[0];
    var userId = String(rowData[0]).trim();
    var lineName = String(rowData[1]).trim();
    var plan = String(rowData[2]).trim();
    if (!userId) return;

    var ss = e.source;
    var regId = findRegIdByName_(ss, confirmedName, plan);
    var lstep = buildLstepTalkUrl_(regId);

    updateMasterRow_(ss, userId, confirmedName, regId, lstep);

    var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
    var dailySheet = ss.getSheetByName(today);
    if (dailySheet) {
      var count = updateDailyRows_(dailySheet, userId, confirmedName, lineName, lstep);
      ss.toast(confirmedName + ' → マスタ＆日別シート(' + count + '行)更新', '✓ 自動反映', 4);
    } else {
      ss.toast(confirmedName + ' → マスタ更新完了', '✓ 自動反映', 4);
    }
  } catch (err) {
    Logger.log('onMasterConfirmEdit エラー: ' + err.message);
  }
}


/**
 * メニューから実行: userIdマスタの情報を当日の日別シートに一括反映
 */
function applyMasterToDaily() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  var dailySheet = ss.getSheetByName(today);
  if (!dailySheet) {
    SpreadsheetApp.getUi().alert('今日の日別シート(' + today + ')が見つかりません');
    return;
  }

  var master = loadMasterMap_(ss);
  if (!master.size) {
    SpreadsheetApp.getUi().alert('userIdマスタが見つかりません');
    return;
  }

  var lastRow = dailySheet.getLastRow();
  if (lastRow <= 1) return;

  var data = dailySheet.getRange(2, 1, lastRow - 1, DAILY_TOTAL_COLS).getValues();
  var updated = 0;
  var unresolved = 0;
  var batch = [];

  for (var i = 0; i < data.length; i++) {
    var uid = String(data[i][DAILY_COL.USER_ID - 1]).trim();
    var curName = String(data[i][DAILY_COL.NAME - 1]).trim();
    var curLine = String(data[i][DAILY_COL.LINE_NAME - 1]).trim();
    var rowNum = i + 2;

    if (!uid || !uid.match(/^U[0-9a-f]{32}$/)) {
      uid = master.lineToUid[curLine] || master.lineToUid[curName] || '';
      if (uid) {
        dailySheet.getRange(rowNum, DAILY_COL.USER_ID).setValue(uid);
      }
    }

    var m = uid ? master.data[uid] : null;
    if (!m) {
      if (!curName || curName === curLine) {
        dailySheet.getRange(rowNum, DAILY_COL.NAME).setValue('⚠要確認(' + (curLine || '不明') + ')');
        unresolved++;
      }
      continue;
    }

    if (m.name && m.status.indexOf('未解決') < 0) {
      dailySheet.getRange(rowNum, DAILY_COL.NAME).setValue(m.name);
      updated++;
    } else if (m.status.indexOf('未解決') >= 0) {
      dailySheet.getRange(rowNum, DAILY_COL.NAME).setValue('⚠要確認(' + (m.lineName || curLine) + ')');
      unresolved++;
    }

    if (m.lineName && !curLine) {
      dailySheet.getRange(rowNum, DAILY_COL.LINE_NAME).setValue(m.lineName);
    }

    if (m.lstep && m.lstep.indexOf('http') === 0) {
      batch.push({ row: rowNum, url: m.lstep });
    }
  }

  if (batch.length > 0) {
    applyLstepLinks_(dailySheet, batch);
  }

  ss.toast('更新 ' + updated + '件 / ⚠要確認 ' + unresolved + '件', '✓ マスタ反映完了', 5);
}


// ── ヘルパー関数 ──────────────────────────

function loadMasterMap_(ss) {
  var result = { data: {}, lineToUid: {}, size: 0 };
  var ws = ss.getSheetByName('userIdマスタ');
  if (!ws) return result;

  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var uid = String(data[i][0]).trim();
    if (!uid) continue;
    var entry = {
      name: String(data[i][1]).trim(),
      lineName: String(data[i][2]).trim(),
      plan: String(data[i][3]).trim(),
      regId: String(data[i][4]).trim(),
      lstep: String(data[i][5]).trim(),
      status: String(data[i][6]).trim()
    };
    result.data[uid] = entry;
    result.size++;
    if (entry.lineName) {
      result.lineToUid[entry.lineName] = uid;
    }
  }
  return result;
}


function updateMasterRow_(ss, userId, name, regId, lstep) {
  var ws = ss.getSheetByName('userIdマスタ');
  if (!ws) return;

  var data = ws.getRange(2, 1, ws.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === userId) {
      var row = i + 2;
      ws.getRange(row, 2).setValue(name);
      ws.getRange(row, 7).setValue('手動確定');
      if (regId) {
        ws.getRange(row, 5).setValue(regId);
        ws.getRange(row, 6).setValue(lstep);
      }
      return;
    }
  }
}


function findRegIdByName_(ss, name, plan) {
  var norm = name.replace(/ /g, '').replace(/　/g, '').replace(/\t/g, '');
  var sheets = [];
  if (plan) sheets.push('顧客DB_' + plan.toUpperCase());
  ['顧客DB_SPS', '顧客DB_STD', '顧客DB_ELT', '顧客DB_PRM'].forEach(function(s) {
    if (sheets.indexOf(s) < 0) sheets.push(s);
  });

  for (var s = 0; s < sheets.length; s++) {
    try {
      var ws = ss.getSheetByName(sheets[s]);
      if (!ws) continue;
      var data = ws.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        var dbName = String(data[i][3]).replace(/ /g, '').replace(/　/g, '').replace(/\t/g, '');
        if (dbName === norm) {
          return String(data[i][1]).trim();
        }
      }
    } catch (e) {}
  }
  return '';
}


function updateDailyRows_(sheet, userId, name, lineName, lstep) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 0;

  var uids = sheet.getRange(2, DAILY_COL.USER_ID, lastRow - 1, 1).getValues();
  var count = 0;

  for (var i = 0; i < uids.length; i++) {
    if (String(uids[i][0]).trim() === userId) {
      var row = i + 2;
      sheet.getRange(row, DAILY_COL.NAME).setValue(name);
      if (lstep) {
        applyLstepLinks_(sheet, [{ row: row, url: lstep }]);
      }
      count++;
    }
  }
  return count;
}


function applyLstepLinks_(sheet, batch) {
  for (var i = 0; i < batch.length; i++) {
    try {
      var cell = sheet.getRange(batch[i].row, DAILY_COL.LINE_NAME);
      var currentName = String(cell.getValue()).trim() || 'トーク';
      var richText = SpreadsheetApp.newRichTextValue()
        .setText(currentName)
        .setLinkUrl(batch[i].url)
        .build();
      cell.setRichTextValue(richText).setFontColor('#1155cc');
    } catch (_) {}
  }
}



/**
 * 日別シートでチェックボックスが変更されたら、
 * 同じメッセージが他の日別シートにもあれば同期する。
 * 引き継ぎ行をチェック → 元の日別シートもチェックされる。
 */
function syncCheckAcrossDailySheets_(e, sheet, sheetName) {
  var rawCol = e.range.getColumn();
  var mappedCol = mapEditColumnToNew_(sheet, rawCol);
  var row = e.range.getRow();

  if (mappedCol !== DAILY_COL.REPLIED || row <= 1) return;

  var newValue = e.range.getValue();
  var rowNorm = readDailySheetNormalized_(sheet);
  if (row - 2 >= rowNorm.length) return;
  var rowData = rowNorm[row - 2];
  var uid = String(rowData[DAILY_COL.USER_ID - 1]).trim();
  var ts = String(rowData[DAILY_COL.TIMESTAMP - 1]).trim();
  var msg = String(rowData[DAILY_COL.MESSAGE - 1]).trim().substring(0, 30);

  if (!uid && !ts) return;

  var ss = e.source;
  var sheets = ss.getSheets();
  var synced = 0;

  for (var s = 0; s < sheets.length; s++) {
    var otherSheet = sheets[s];
    var otherName = otherSheet.getName();
    if (otherName === sheetName) continue;
    if (!otherName.match(/^\d{4}\/\d{2}\/\d{2}$/)) continue;

    var lastRow = otherSheet.getLastRow();
    if (lastRow <= 1) continue;

    var otherData = readDailySheetNormalized_(otherSheet);
    for (var r = 0; r < otherData.length; r++) {
      var oUid = String(otherData[r][DAILY_COL.USER_ID - 1]).trim();
      var oTs = String(otherData[r][DAILY_COL.TIMESTAMP - 1]).trim();
      var oMsg = String(otherData[r][DAILY_COL.MESSAGE - 1]).trim().substring(0, 30);

      if (uid && oUid === uid && oTs === ts) {
        otherSheet.getRange(r + 2, getActualDailyCol_(otherSheet, DAILY_COL.REPLIED)).setValue(newValue);
        synced++;
        break;
      }
      if (!uid && oTs === ts && oMsg === msg) {
        otherSheet.getRange(r + 2, getActualDailyCol_(otherSheet, DAILY_COL.REPLIED)).setValue(newValue);
        synced++;
        break;
      }
    }
  }

  if (synced > 0) {
    ss.toast(synced + '件の他シートのチェックも同期しました', '✓ チェック同期', 3);
  }
}


/**
 * カスタムメニューにマスタ関連の項目を追加
 */
function addMasterMenu_() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('📋 マスタ管理')
    .addItem('マスタ → 今日の日別シートに反映', 'applyMasterToDaily')
    .addItem('生WebhookログにLINE名を一括取得', 'backfillWebhookLogLineNames')
    .addToUi();
}
