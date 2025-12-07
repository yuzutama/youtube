/**
 * スプレッドシート操作モジュール
 */

// シート名の定数
const SHEET_NAMES = {
  VIDEOS: '動画一覧',
  TRANSCRIPTS: '文字起こし',
  SETTINGS: '設定',
  LOG: '実行ログ',
  VIDEO_ANALYTICS: '動画アナリティクス',
  CHANNEL_SUMMARY: 'チャンネルサマリー',
  TRAFFIC_SOURCES: 'トラフィックソース',
  DEMOGRAPHICS: '視聴者層',
  DEVICES: 'デバイス別'
};

// 動画一覧シートのヘッダー
const VIDEO_HEADERS = [
  'サムネイル',
  '動画ID',
  'タイトル',
  '公開日時',
  '動画の長さ',
  '再生回数',
  '高評価数',
  'コメント数',
  'タグ',
  'カテゴリID',
  '説明文',
  '字幕取得済み',
  '最終更新日時',
  'サムネイルURL'
];

// 文字起こしシートのヘッダー
const TRANSCRIPT_HEADERS = [
  '動画ID',
  'タイトル',
  '文字起こし（全文）',
  '取得成功',
  '言語',
  '自動生成',
  '取得日時'
];

/**
 * スプレッドシートを初期化
 */
function initializeSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 設定シート
  initializeSettingsSheet();
  
  // 動画一覧シート
  initializeVideoSheet(ss);
  
  // 文字起こしシート
  initializeTranscriptSheet(ss);
  
  // ログシート
  initializeLogSheet(ss);
  
  log('スプレッドシートを初期化しました');
}

/**
 * 動画一覧シートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 */
function initializeVideoSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.VIDEOS);
    
    // ヘッダー設定
    sheet.getRange(1, 1, 1, VIDEO_HEADERS.length).setValues([VIDEO_HEADERS]);
    sheet.getRange(1, 1, 1, VIDEO_HEADERS.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, VIDEO_HEADERS.length).setBackground('#4285f4');
    sheet.getRange(1, 1, 1, VIDEO_HEADERS.length).setFontColor('#ffffff');
    
    // 1行目を固定
    sheet.setFrozenRows(1);
    
    // 列幅調整（新しい順序）
    sheet.setColumnWidth(1, 180);  // サムネイル（画像表示用）
    sheet.setColumnWidth(2, 120);  // 動画ID
    sheet.setColumnWidth(3, 300);  // タイトル
    sheet.setColumnWidth(4, 150);  // 公開日時
    sheet.setColumnWidth(5, 100);  // 動画の長さ
    sheet.setColumnWidth(6, 100);  // 再生回数
    sheet.setColumnWidth(7, 80);   // 高評価数
    sheet.setColumnWidth(8, 80);   // コメント数
    sheet.setColumnWidth(9, 200);  // タグ
    sheet.setColumnWidth(10, 80);  // カテゴリID
    sheet.setColumnWidth(11, 400); // 説明文
    sheet.setColumnWidth(12, 100); // 字幕取得済み
    sheet.setColumnWidth(13, 150); // 最終更新日時
    sheet.setColumnWidth(14, 50);  // サムネイルURL（非表示推奨）
  }
  
  return sheet;
}

/**
 * 文字起こしシートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 */
function initializeTranscriptSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.TRANSCRIPTS);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.TRANSCRIPTS);
    
    // ヘッダー設定
    sheet.getRange(1, 1, 1, TRANSCRIPT_HEADERS.length).setValues([TRANSCRIPT_HEADERS]);
    sheet.getRange(1, 1, 1, TRANSCRIPT_HEADERS.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, TRANSCRIPT_HEADERS.length).setBackground('#34a853');
    sheet.getRange(1, 1, 1, TRANSCRIPT_HEADERS.length).setFontColor('#ffffff');
    
    // 1行目を固定
    sheet.setFrozenRows(1);
    
    // 列幅調整
    sheet.setColumnWidth(1, 120);  // 動画ID
    sheet.setColumnWidth(2, 300);  // タイトル
    sheet.setColumnWidth(3, 800);  // 文字起こし
    sheet.setColumnWidth(4, 80);   // 取得成功
    sheet.setColumnWidth(5, 60);   // 言語
    sheet.setColumnWidth(6, 80);   // 自動生成
    sheet.setColumnWidth(7, 150);  // 取得日時
  }
  
  return sheet;
}

/**
 * ログシートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 */
function initializeLogSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.LOG);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.LOG);
    
    // ヘッダー設定
    const headers = ['日時', '処理', '結果', '詳細'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, headers.length).setBackground('#fbbc04');
    sheet.getRange(1, 1, 1, headers.length).setFontColor('#000000');
    
    // 1行目を固定
    sheet.setFrozenRows(1);
    
    // 列幅調整
    sheet.setColumnWidth(1, 180);
    sheet.setColumnWidth(2, 150);
    sheet.setColumnWidth(3, 100);
    sheet.setColumnWidth(4, 500);
  }
  
  return sheet;
}

/**
 * 動画データをシートに保存
 * @param {Array} videos - 動画情報の配列
 */
function saveVideosToSheet(videos) {
  if (!videos || videos.length === 0) {
    log('保存する動画がありません');
    return;
  }
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VIDEOS) || initializeVideoSheet(ss);
  
  // 既存の動画IDを取得（動画IDは2列目に変更）
  const existingData = sheet.getDataRange().getValues();
  const existingVideoIds = new Map();
  
  for (let i = 1; i < existingData.length; i++) {
    existingVideoIds.set(existingData[i][1], i + 1); // videoId（2列目） -> 行番号
  }
  
  const now = formatDate(new Date().toISOString());
  const newRows = [];
  const updateRows = [];
  
  for (const video of videos) {
    // IMAGE関数でサムネイルを表示（高さ90px、幅160pxに収める）
    const thumbnailFormula = video.thumbnailUrl 
      ? `=IMAGE("${video.thumbnailUrl}", 4, 90, 160)` 
      : '';
    
    const row = [
      thumbnailFormula,                           // サムネイル（IMAGE関数）
      video.videoId,
      video.title,
      video.publishedAtFormatted,
      video.durationFormatted,
      video.viewCount,
      video.likeCount,
      video.commentCount,
      video.tags,
      video.categoryId,
      video.description.substring(0, 1000),       // 説明文は1000文字まで
      'FALSE',                                    // 字幕取得済みフラグ
      now,
      video.thumbnailUrl                          // サムネイルURL（元データ保持）
    ];
    
    if (existingVideoIds.has(video.videoId)) {
      updateRows.push({
        rowNum: existingVideoIds.get(video.videoId),
        data: row
      });
    } else {
      newRows.push(row);
    }
  }
  
  // 新規動画を追加
  if (newRows.length > 0) {
    const lastRow = sheet.getLastRow();
    const startRow = lastRow + 1;
    sheet.getRange(startRow, 1, newRows.length, VIDEO_HEADERS.length).setValues(newRows);
    
    // 行の高さを設定（サムネイル表示用）
    for (let i = 0; i < newRows.length; i++) {
      sheet.setRowHeight(startRow + i, 100);
    }
    
    log(`${newRows.length}件の新規動画を追加しました`);
  }
  
  // 既存動画を更新
  for (const update of updateRows) {
    sheet.getRange(update.rowNum, 1, 1, VIDEO_HEADERS.length).setValues([update.data]);
    // 行の高さを設定
    sheet.setRowHeight(update.rowNum, 100);
  }
  
  if (updateRows.length > 0) {
    log(`${updateRows.length}件の動画を更新しました`);
  }
}

/**
 * 統計情報のみを更新
 * @param {Object} statsMap - videoId -> 統計情報 のマップ
 */
function updateVideoStatistics(statsMap) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  
  if (!sheet) {
    log('動画一覧シートが見つかりません', 'WARN');
    return;
  }
  
  const data = sheet.getDataRange().getValues();
  const now = formatDate(new Date().toISOString());
  let updateCount = 0;
  
  for (let i = 1; i < data.length; i++) {
    const videoId = data[i][1]; // 動画IDは2列目（インデックス1）
    
    if (statsMap[videoId]) {
      const stats = statsMap[videoId];
      const rowNum = i + 1;
      
      // 再生回数、高評価数、コメント数、最終更新日時を更新（列番号調整）
      sheet.getRange(rowNum, 6).setValue(stats.viewCount);    // 再生回数は6列目
      sheet.getRange(rowNum, 7).setValue(stats.likeCount);    // 高評価数は7列目
      sheet.getRange(rowNum, 8).setValue(stats.commentCount); // コメント数は8列目
      sheet.getRange(rowNum, 13).setValue(now);               // 最終更新日時は13列目
      
      updateCount++;
    }
  }
  
  log(`${updateCount}件の統計情報を更新しました`);
}

/**
 * 文字起こしをシートに保存
 * @param {Object} transcripts - videoId -> 文字起こし のマップ
 * @param {Object} videoTitles - videoId -> タイトル のマップ
 */
function saveTranscriptsToSheet(transcripts, videoTitles) {
  if (!transcripts || Object.keys(transcripts).length === 0) {
    log('保存する文字起こしがありません');
    return;
  }
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.TRANSCRIPTS) || initializeTranscriptSheet(ss);
  const videoSheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  
  // 既存の文字起こしを確認
  const existingData = sheet.getDataRange().getValues();
  const existingVideoIds = new Set();
  
  for (let i = 1; i < existingData.length; i++) {
    existingVideoIds.add(existingData[i][0]);
  }
  
  const newRows = [];
  let successCount = 0;
  
  for (const [videoId, transcript] of Object.entries(transcripts)) {
    // 既に取得済みはスキップ
    if (existingVideoIds.has(videoId)) {
      continue;
    }
    
    const title = videoTitles[videoId] || '';
    
    const row = [
      videoId,
      title,
      transcript.fullText || '',
      transcript.success ? 'TRUE' : 'FALSE',
      transcript.language || '',
      transcript.isAutoGenerated ? 'TRUE' : 'FALSE',
      transcript.fetchedAt || formatDate(new Date().toISOString())
    ];
    
    newRows.push(row);
    
    if (transcript.success) {
      successCount++;
    }
  }
  
  // 新規文字起こしを追加
  if (newRows.length > 0) {
    const lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, newRows.length, TRANSCRIPT_HEADERS.length).setValues(newRows);
    log(`${newRows.length}件の文字起こしを保存しました（成功: ${successCount}件）`);
  }
  
  // 動画一覧シートの字幕取得済みフラグを更新
  if (videoSheet) {
    updateTranscriptFlags(videoSheet, Object.keys(transcripts));
  }
}

/**
 * 動画一覧シートの字幕取得済みフラグを更新
 * @param {Sheet} sheet - 動画一覧シート
 * @param {Array} videoIds - 取得済みの動画ID配列
 */
function updateTranscriptFlags(sheet, videoIds) {
  const data = sheet.getDataRange().getValues();
  const videoIdSet = new Set(videoIds);
  
  for (let i = 1; i < data.length; i++) {
    const videoId = data[i][1]; // 動画IDは2列目（インデックス1）
    
    if (videoIdSet.has(videoId)) {
      sheet.getRange(i + 1, 12).setValue('TRUE'); // 字幕取得済みは12列目
    }
  }
}

/**
 * 字幕未取得の動画IDを取得
 * @returns {Array} 未取得の動画ID配列
 */
function getVideosWithoutTranscript() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  
  if (!sheet) {
    return [];
  }
  
  const data = sheet.getDataRange().getValues();
  const videoIds = [];
  
  for (let i = 1; i < data.length; i++) {
    const videoId = data[i][1];      // 動画IDは2列目（インデックス1）
    const hasTranscript = data[i][11]; // 字幕取得済みは12列目（インデックス11）
    
    if (videoId && hasTranscript !== 'TRUE' && hasTranscript !== true) {
      videoIds.push(videoId);
    }
  }
  
  return videoIds;
}

/**
 * 全動画IDを取得
 * @returns {Array} 動画ID配列
 */
function getAllVideoIdsFromSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  
  if (!sheet) {
    return [];
  }
  
  const data = sheet.getDataRange().getValues();
  const videoIds = [];
  
  for (let i = 1; i < data.length; i++) {
    const videoId = data[i][1]; // 動画IDは2列目（インデックス1）
    if (videoId) {
      videoIds.push(videoId);
    }
  }
  
  return videoIds;
}

/**
 * 動画タイトルマップを取得
 * @returns {Object} videoId -> タイトル のマップ
 */
function getVideoTitlesMap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  
  if (!sheet) {
    return {};
  }
  
  const data = sheet.getDataRange().getValues();
  const titles = {};
  
  for (let i = 1; i < data.length; i++) {
    const videoId = data[i][1]; // 動画IDは2列目（インデックス1）
    const title = data[i][2];   // タイトルは3列目（インデックス2）
    if (videoId) {
      titles[videoId] = title;
    }
  }
  
  return titles;
}

/**
 * 実行ログをシートに記録
 * @param {string} process - 処理名
 * @param {string} result - 結果（成功/失敗）
 * @param {string} details - 詳細
 */
function logToSheet(process, result, details) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAMES.LOG);
  
  if (!sheet) {
    sheet = initializeLogSheet(ss);
  }
  
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
  
  sheet.appendRow([now, process, result, details]);
  
  // 最大1000行まで保持
  const lastRow = sheet.getLastRow();
  if (lastRow > 1001) {
    sheet.deleteRows(2, lastRow - 1001);
  }
}

// ============================================
// アナリティクスシート関連
// ============================================

// 動画アナリティクスシートのヘッダー
const VIDEO_ANALYTICS_HEADERS = [
  '動画ID',
  'タイトル',
  '再生回数',
  '視聴時間(分)',
  '平均視聴時間(秒)',
  '平均視聴率(%)',
  '登録者獲得',
  '登録者減少',
  '純登録者',
  '高評価',
  'コメント',
  'シェア',
  '取得期間',
  '更新日時'
];

/**
 * 動画アナリティクスシートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 * @returns {Sheet} シート
 */
function initializeVideoAnalyticsSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.VIDEO_ANALYTICS);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.VIDEO_ANALYTICS);
    
    // ヘッダー設定
    sheet.getRange(1, 1, 1, VIDEO_ANALYTICS_HEADERS.length).setValues([VIDEO_ANALYTICS_HEADERS]);
    sheet.getRange(1, 1, 1, VIDEO_ANALYTICS_HEADERS.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, VIDEO_ANALYTICS_HEADERS.length).setBackground('#ea4335');
    sheet.getRange(1, 1, 1, VIDEO_ANALYTICS_HEADERS.length).setFontColor('#ffffff');
    
    sheet.setFrozenRows(1);
    
    // 列幅調整
    sheet.setColumnWidth(1, 120);   // 動画ID
    sheet.setColumnWidth(2, 300);   // タイトル
    sheet.setColumnWidth(3, 100);   // 再生回数
    sheet.setColumnWidth(4, 100);   // 視聴時間
    sheet.setColumnWidth(5, 120);   // 平均視聴時間
    sheet.setColumnWidth(6, 100);   // 平均視聴率
    sheet.setColumnWidth(7, 100);   // 登録者獲得
    sheet.setColumnWidth(8, 100);   // 登録者減少
    sheet.setColumnWidth(9, 100);   // 純登録者
    sheet.setColumnWidth(10, 80);   // 高評価
    sheet.setColumnWidth(11, 80);   // コメント
    sheet.setColumnWidth(12, 80);   // シェア
    sheet.setColumnWidth(13, 180);  // 取得期間
    sheet.setColumnWidth(14, 150);  // 更新日時
  }
  
  return sheet;
}

/**
 * 動画アナリティクスをシートに保存
 * @param {Object} analyticsMap - videoId -> アナリティクス のマップ
 * @param {Object} period - 期間情報
 */
function saveVideoAnalyticsToSheet(analyticsMap, period) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = initializeVideoAnalyticsSheet(ss);
  
  // タイトルマップを取得
  const videoTitles = getVideoTitlesMap();
  
  // 既存データをクリア（ヘッダー以外）
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, VIDEO_ANALYTICS_HEADERS.length).clearContent();
  }
  
  const periodStr = `${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}`;
  const now = formatDate(new Date().toISOString());
  
  const rows = [];
  for (const [videoId, analytics] of Object.entries(analyticsMap)) {
    rows.push([
      videoId,
      videoTitles[videoId] || '',
      analytics.views,
      analytics.estimatedMinutesWatched,
      analytics.averageViewDuration,
      analytics.averageViewPercentage,
      analytics.subscribersGained,
      analytics.subscribersLost,
      analytics.netSubscribers,
      analytics.likes,
      analytics.comments,
      analytics.shares,
      periodStr,
      now
    ]);
  }
  
  // 再生回数順にソート
  rows.sort((a, b) => b[2] - a[2]);
  
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, VIDEO_ANALYTICS_HEADERS.length).setValues(rows);
    log(`${rows.length}件の動画アナリティクスを保存しました`);
  }
}

/**
 * チャンネルサマリーシートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 * @returns {Sheet} シート
 */
function initializeChannelSummarySheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.CHANNEL_SUMMARY);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.CHANNEL_SUMMARY);
    
    // ヘッダー設定
    const headers = ['日付', '再生回数', '視聴時間(分)', '平均視聴時間(秒)', '平均視聴率(%)', 
                     '登録者獲得', '登録者減少', '純登録者', '高評価', 'コメント', 'シェア'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, headers.length).setBackground('#673ab7');
    sheet.getRange(1, 1, 1, headers.length).setFontColor('#ffffff');
    
    sheet.setFrozenRows(1);
  }
  
  return sheet;
}

/**
 * チャンネルサマリーをシートに保存
 * @param {Object} analytics - チャンネルアナリティクス
 * @param {Object} period - 期間情報
 */
function saveChannelSummaryToSheet(analytics, period) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = initializeChannelSummarySheet(ss);
  
  // 既存データをクリア（ヘッダー以外）
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 11).clearContent();
  }
  
  const rows = analytics.dailyData.map(day => [
    day.date,
    day.views,
    day.estimatedMinutesWatched,
    day.averageViewDuration,
    day.averageViewPercentage,
    day.subscribersGained,
    day.subscribersLost,
    day.netSubscribers,
    day.likes,
    day.comments,
    day.shares
  ]);
  
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, 11).setValues(rows);
    
    // 合計行を追加
    const totals = analytics.totals;
    const totalRow = [
      '合計',
      totals.views,
      totals.estimatedMinutesWatched,
      '-',
      '-',
      totals.subscribersGained,
      totals.subscribersLost,
      totals.netSubscribers,
      totals.likes,
      totals.comments,
      totals.shares
    ];
    sheet.getRange(rows.length + 2, 1, 1, 11).setValues([totalRow]);
    sheet.getRange(rows.length + 2, 1, 1, 11).setFontWeight('bold');
    sheet.getRange(rows.length + 2, 1, 1, 11).setBackground('#e8eaf6');
    
    log(`チャンネルサマリーを保存しました（${rows.length}日分）`);
  }
}

/**
 * トラフィックソースシートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 * @returns {Sheet} シート
 */
function initializeTrafficSourceSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.TRAFFIC_SOURCES);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.TRAFFIC_SOURCES);
    
    const headers = ['トラフィックソース', 'ソースコード', '再生回数', '視聴時間(分)', '取得期間', '更新日時'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, headers.length).setBackground('#00bcd4');
    sheet.getRange(1, 1, 1, headers.length).setFontColor('#ffffff');
    
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 180);
    sheet.setColumnWidth(2, 150);
    sheet.setColumnWidth(3, 100);
    sheet.setColumnWidth(4, 120);
    sheet.setColumnWidth(5, 200);
    sheet.setColumnWidth(6, 150);
  }
  
  return sheet;
}

/**
 * トラフィックソースをシートに保存
 * @param {Array} sources - トラフィックソースデータ
 * @param {Object} period - 期間情報
 */
function saveTrafficSourcesToSheet(sources, period) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = initializeTrafficSourceSheet(ss);
  
  // 既存データをクリア
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 6).clearContent();
  }
  
  const periodStr = `${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}`;
  const now = formatDate(new Date().toISOString());
  
  const rows = sources.map(source => [
    source.source,
    source.sourceCode,
    source.views,
    source.estimatedMinutesWatched,
    periodStr,
    now
  ]);
  
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, 6).setValues(rows);
    log(`${rows.length}件のトラフィックソースを保存しました`);
  }
}

/**
 * 視聴者層シートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 * @returns {Sheet} シート
 */
function initializeDemographicsSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.DEMOGRAPHICS);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.DEMOGRAPHICS);
    sheet.setFrozenRows(1);
  }
  
  return sheet;
}

/**
 * 視聴者層データをシートに保存
 * @param {Object} demographics - 視聴者層データ
 * @param {Object} period - 期間情報
 */
function saveDemographicsToSheet(demographics, period) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = initializeDemographicsSheet(ss);
  
  // シートをクリア
  sheet.clear();
  
  const periodStr = `${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}`;
  let currentRow = 1;
  
  // 期間情報
  sheet.getRange(currentRow, 1, 1, 2).setValues([['取得期間', periodStr]]);
  sheet.getRange(currentRow, 1).setFontWeight('bold');
  currentRow += 2;
  
  // 年齢別
  sheet.getRange(currentRow, 1).setValue('【年齢別】');
  sheet.getRange(currentRow, 1).setFontWeight('bold');
  sheet.getRange(currentRow, 1).setBackground('#e3f2fd');
  currentRow++;
  
  sheet.getRange(currentRow, 1, 1, 2).setValues([['年齢層', '割合(%)']]);
  sheet.getRange(currentRow, 1, 1, 2).setFontWeight('bold');
  currentRow++;
  
  if (demographics.ageGroups.length > 0) {
    const ageRows = demographics.ageGroups.map(ag => [ag.ageGroup, ag.percentage]);
    sheet.getRange(currentRow, 1, ageRows.length, 2).setValues(ageRows);
    currentRow += ageRows.length;
  }
  currentRow++;
  
  // 性別
  sheet.getRange(currentRow, 1).setValue('【性別】');
  sheet.getRange(currentRow, 1).setFontWeight('bold');
  sheet.getRange(currentRow, 1).setBackground('#fce4ec');
  currentRow++;
  
  sheet.getRange(currentRow, 1, 1, 2).setValues([['性別', '割合(%)']]);
  sheet.getRange(currentRow, 1, 1, 2).setFontWeight('bold');
  currentRow++;
  
  if (demographics.genders.length > 0) {
    const genderRows = demographics.genders.map(g => [g.gender, g.percentage]);
    sheet.getRange(currentRow, 1, genderRows.length, 2).setValues(genderRows);
    currentRow += genderRows.length;
  }
  currentRow++;
  
  // 国別
  sheet.getRange(currentRow, 1).setValue('【国別】');
  sheet.getRange(currentRow, 1).setFontWeight('bold');
  sheet.getRange(currentRow, 1).setBackground('#e8f5e9');
  currentRow++;
  
  sheet.getRange(currentRow, 1, 1, 4).setValues([['国', '国コード', '再生回数', '視聴時間(分)']]);
  sheet.getRange(currentRow, 1, 1, 4).setFontWeight('bold');
  currentRow++;
  
  if (demographics.countries.length > 0) {
    const countryRows = demographics.countries.map(c => [c.country, c.countryCode, c.views, c.estimatedMinutesWatched]);
    sheet.getRange(currentRow, 1, countryRows.length, 4).setValues(countryRows);
  }
  
  // 列幅調整
  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 100);
  sheet.setColumnWidth(3, 100);
  sheet.setColumnWidth(4, 120);
  
  log('視聴者層データを保存しました');
}

/**
 * デバイス別シートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 * @returns {Sheet} シート
 */
function initializeDeviceSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.DEVICES);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.DEVICES);
    
    const headers = ['デバイス', 'デバイスコード', '再生回数', '視聴時間(分)', '平均視聴時間(秒)', '取得期間', '更新日時'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, headers.length).setBackground('#ff9800');
    sheet.getRange(1, 1, 1, headers.length).setFontColor('#ffffff');
    
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 120);
    sheet.setColumnWidth(2, 120);
    sheet.setColumnWidth(3, 100);
    sheet.setColumnWidth(4, 120);
    sheet.setColumnWidth(5, 140);
    sheet.setColumnWidth(6, 200);
    sheet.setColumnWidth(7, 150);
  }
  
  return sheet;
}

/**
 * デバイス別データをシートに保存
 * @param {Array} devices - デバイス別データ
 * @param {Object} period - 期間情報
 */
function saveDeviceStatsToSheet(devices, period) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = initializeDeviceSheet(ss);
  
  // 既存データをクリア
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 7).clearContent();
  }
  
  const periodStr = `${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}`;
  const now = formatDate(new Date().toISOString());
  
  const rows = devices.map(device => [
    device.device,
    device.deviceCode,
    device.views,
    device.estimatedMinutesWatched,
    device.averageViewDuration,
    periodStr,
    now
  ]);
  
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, 7).setValues(rows);
    log(`${rows.length}件のデバイス別データを保存しました`);
  }
}

