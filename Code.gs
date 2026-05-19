const DOC_ID = 'ここにGoogle DocsのIDを入れる';
const SHEET_NAME = 'Doc Comments';

var HEADERS = [
  'Comment ID',
  '作成日時',
  '更新日時',
  '作成者',
  '作成者メール',
  'コメント対象テキスト',
  'コメント本文',
  '解決済み',
  '返信数',
  '返信本文',
  'Anchor'
];

// --- メイン関数 ---

/**
 * 全件取り直してシートを初期化出力する（初回 or 手動リセット用）
 */
function exportDocCommentsToSheet() {
  validateDocId_();

  var sheet = getOrCreateSheet_();
  sheet.clear();
  if (sheet.getFilter()) sheet.getFilter().remove();
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);

  var comments = fetchAllComments_();
  var rows = commentsToRows_(comments);

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
  }

  autoFormat_(sheet, HEADERS.length);
}

/**
 * 同期モード: API から全件取得し、シートと差分比較して追加・更新・削除を反映する。
 * 時間駆動トリガーで定期実行する想定。
 */
function syncDocComments() {
  validateDocId_();

  var sheet = getOrCreateSheet_();

  // シートが空ならフル出力
  if (sheet.getLastRow() < 1) {
    exportDocCommentsToSheet();
    return;
  }

  // ヘッダーがなければ書き込む
  if (sheet.getLastRow() === 0 || sheet.getRange(1, 1).getValue() !== HEADERS[0]) {
    sheet.insertRowBefore(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }

  // API から全件取得
  var apiComments = fetchAllComments_();
  var apiRows = commentsToRows_(apiComments);

  // API 側を Comment ID でマップ化
  var apiMap = {};
  for (var i = 0; i < apiRows.length; i++) {
    apiMap[apiRows[i][0]] = apiRows[i];
  }

  // シート側の既存データを読み込み (2行目以降)
  var lastRow = sheet.getLastRow();
  var sheetMap = {};
  var sheetOrder = [];
  if (lastRow >= 2) {
    var sheetData = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    for (var j = 0; j < sheetData.length; j++) {
      var cid = String(sheetData[j][0]);
      sheetMap[cid] = sheetData[j];
      sheetOrder.push(cid);
    }
  }

  // 差分検出
  var apiIds = {};
  for (var k = 0; k < apiRows.length; k++) {
    apiIds[apiRows[k][0]] = true;
  }

  var hasChanges = false;

  // 削除: シートにあるが API にないコメントを検出
  for (var m = 0; m < sheetOrder.length; m++) {
    if (!apiIds[sheetOrder[m]]) {
      hasChanges = true;
      break;
    }
  }

  // 追加・更新チェック
  if (!hasChanges) {
    for (var id in apiMap) {
      if (!sheetMap[id]) {
        hasChanges = true;
        break;
      }
      // 更新日時が変わっていれば更新対象
      if (String(sheetMap[id][2]) !== String(apiMap[id][2])) {
        hasChanges = true;
        break;
      }
    }
  }

  if (!hasChanges) return; // 変更なし

  // 変更がある場合、データ部分を丸ごと書き換え（フィルタは一時解除）
  if (sheet.getFilter()) sheet.getFilter().remove();

  // 既存データ行をクリア
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, HEADERS.length).clear();
  }

  if (apiRows.length > 0) {
    sheet.getRange(2, 1, apiRows.length, HEADERS.length).setValues(apiRows);
  }

  // 不要な余剰行を削除
  var newLastRow = apiRows.length + 1;
  var totalRows = sheet.getMaxRows();
  if (totalRows > newLastRow && newLastRow >= 1) {
    sheet.deleteRows(newLastRow + 1, totalRows - newLastRow);
  }

  autoFormat_(sheet, HEADERS.length);
}

/**
 * 時間駆動トリガーを設定する（5分ごと）
 */
function installSyncTrigger() {
  // 既存の syncDocComments トリガーがあれば削除
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'syncDocComments') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  ScriptApp.newTrigger('syncDocComments')
    .timeBased()
    .everyMinutes(5)
    .create();

  SpreadsheetApp.getUi().alert('同期トリガーを設定しました（5分ごと）。');
}

/**
 * 同期トリガーを解除する
 */
function uninstallSyncTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'syncDocComments') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }

  SpreadsheetApp.getUi().alert(removed > 0
    ? '同期トリガーを解除しました。'
    : '同期トリガーは設定されていませんでした。');
}

// --- ヘルパー関数 ---

function validateDocId_() {
  if (!DOC_ID || DOC_ID === 'ここにGoogle DocsのIDを入れる') {
    throw new Error('DOC_ID が設定されていません。Google Docs のファイル ID を設定してください。');
  }
}

function getOrCreateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  return sheet;
}

/**
 * コメント配列をシート行の2次元配列に変換する（削除済みを除外）
 */
function commentsToRows_(comments) {
  var rows = [];
  for (var i = 0; i < comments.length; i++) {
    var c = comments[i];
    if (c.deleted) continue;

    var replies = c.replies || [];
    rows.push([
      safeGet_(c.id),
      safeGet_(c.createdTime),
      safeGet_(c.modifiedTime),
      c.author ? safeGet_(c.author.displayName) : '',
      c.author ? safeGet_(c.author.emailAddress) : '',
      c.quotedFileContent ? safeGet_(c.quotedFileContent.value) : '',
      safeGet_(c.content),
      c.resolved ? '解決済み' : '未解決',
      countActiveReplies_(replies),
      formatReplies_(replies),
      safeGet_(c.anchor)
    ]);
  }
  return rows;
}

/**
 * Drive API でコメントをページネーション対応で全件取得する
 */
function fetchAllComments_() {
  var comments = [];
  var pageToken = null;

  try {
    do {
      var options = {
        fields: 'nextPageToken,comments(id,createdTime,modifiedTime,author(displayName,emailAddress),content,deleted,resolved,quotedFileContent,anchor,replies(id,createdTime,modifiedTime,author(displayName,emailAddress),content,deleted))',
        pageSize: 100
      };
      if (pageToken) {
        options.pageToken = pageToken;
      }

      var response = Drive.Comments.list(DOC_ID, options);
      var items = response.comments || [];
      comments = comments.concat(items);
      pageToken = response.nextPageToken;
    } while (pageToken);
  } catch (e) {
    if (e.message && e.message.indexOf('Drive') !== -1) {
      throw new Error(
        'Drive API の呼び出しに失敗しました。Apps Script エディタの「サービス」から Drive API が追加されているか確認してください。\n' +
        '詳細: ' + e.message
      );
    }
    throw e;
  }

  return comments;
}

function formatReplies_(replies) {
  if (!replies || replies.length === 0) return '';

  var lines = [];
  for (var i = 0; i < replies.length; i++) {
    var r = replies[i];
    if (r.deleted) continue;
    var name = r.author ? safeGet_(r.author.displayName) : '不明';
    lines.push('[' + name + '] ' + safeGet_(r.content));
  }
  return lines.join('\n---\n');
}

function countActiveReplies_(replies) {
  if (!replies || replies.length === 0) return 0;

  var count = 0;
  for (var i = 0; i < replies.length; i++) {
    if (!replies[i].deleted) count++;
  }
  return count;
}

function safeGet_(value) {
  return value != null ? value : '';
}

function autoFormat_(sheet, colCount) {
  for (var i = 1; i <= colCount; i++) {
    sheet.autoResizeColumn(i);
  }
  sheet.setFrozenRows(1);

  var lastRow = sheet.getLastRow();
  if (lastRow >= 1 && !sheet.getFilter()) {
    sheet.getRange(1, 1, lastRow, colCount).createFilter();
  }
}
