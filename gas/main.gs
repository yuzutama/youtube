/**
 * YouTube文字起こし自動取得GAS
 * メイン処理モジュール
 * 
 * 使い方:
 * 1. このスクリプトをGoogleスプレッドシートにバインド
 * 2. YouTube Data API v3を有効化し、サービスに追加
 * 3. スクリプトプロパティにYOUTUBE_API_KEYを設定
 * 4. 設定シートにCHANNEL_IDを入力
 * 5. 初回は「初期セットアップ」を実行
 * 6. 以降は「データ更新」をトリガーで定期実行
 */

/**
 * メニューを追加
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('YouTube文字起こし')
    .addItem('初期セットアップ', 'initialSetup')
    .addSeparator()
    .addItem('全データ取得', 'fetchAllData')
    .addItem('新規動画のみ取得', 'fetchNewVideos')
    .addItem('統計情報を更新', 'updateStatistics')
    .addItem('未取得の文字起こしを取得', 'fetchMissingTranscripts')
    .addSeparator()
    .addSubMenu(ui.createMenu('📊 ダッシュボード・分析')
      .addItem('ダッシュボード更新', 'updateDashboardWithAlert')
      .addItem('パフォーマンス分析', 'analyzePerformanceWithAlert')
      .addSeparator()
      .addItem('週間レポート送信', 'testSendWeeklyReport'))
    .addSubMenu(ui.createMenu('📈 アナリティクス')
      .addItem('動画別アナリティクス取得', 'fetchVideoAnalytics')
      .addItem('チャンネルサマリー取得', 'fetchChannelSummary')
      .addItem('トラフィックソース取得', 'fetchTrafficSourceData')
      .addItem('視聴者層データ取得', 'fetchDemographicsData')
      .addItem('デバイス別データ取得', 'fetchDeviceData'))
    .addSeparator()
    .addItem('トリガー設定', 'showTriggerDialog')
    .addItem('週間レポートトリガー設定', 'showWeeklyReportTriggerDialog')
    .addToUi();
}

/**
 * 初期セットアップ
 * スプレッドシートの初期化とチャンネル情報の確認
 */
function initialSetup() {
  try {
    log('初期セットアップを開始します...');
    
    // スプレッドシートを初期化
    initializeSpreadsheet();
    
    // 設定を確認
    const config = getConfig();
    
    // チャンネル情報を取得して確認
    const channelInfo = getChannelInfo(config.CHANNEL_ID);
    
    const message = `セットアップ完了！\n\n` +
      `チャンネル名: ${channelInfo.title}\n` +
      `動画数: ${channelInfo.videoCount}本\n` +
      `登録者数: ${formatNumber(channelInfo.subscriberCount)}人\n\n` +
      `「全データ取得」を実行してデータを取得してください。`;
    
    SpreadsheetApp.getUi().alert('セットアップ完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
    logToSheet('初期セットアップ', '成功', `チャンネル: ${channelInfo.title}`);
    log('初期セットアップが完了しました');
    
  } catch (error) {
    logError('初期セットアップエラー', error);
    logToSheet('初期セットアップ', '失敗', error.message);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * 全データ取得
 * チャンネルの全動画と文字起こしを取得
 */
function fetchAllData() {
  const startTime = new Date();
  
  try {
    log('全データ取得を開始します...');
    
    const config = getConfig();
    
    // 1. 全動画IDを取得
    const videoIds = getAllVideoIds(config.CHANNEL_ID);
    
    if (videoIds.length === 0) {
      log('動画が見つかりませんでした');
      logToSheet('全データ取得', '完了', '動画なし');
      return;
    }
    
    // 2. 動画詳細を取得
    const videos = getVideoDetails(videoIds);
    
    // 3. スプレッドシートに保存
    saveVideosToSheet(videos);
    
    // 4. 文字起こしを取得
    if (config.FETCH_TRANSCRIPT !== 'FALSE' && config.FETCH_TRANSCRIPT !== false) {
      const videoTitles = {};
      videos.forEach(v => videoTitles[v.videoId] = v.title);
      
      const transcripts = getTranscriptsForVideos(videoIds, config.TRANSCRIPT_LANGUAGE || 'ja');
      saveTranscriptsToSheet(transcripts, videoTitles);
    }
    
    // 5. 最終更新日時を記録
    setLastUpdateTime(startTime);
    
    const duration = Math.round((new Date() - startTime) / 1000);
    const message = `取得完了: ${videos.length}本の動画（${duration}秒）`;
    
    log(message);
    logToSheet('全データ取得', '成功', message);
    
    SpreadsheetApp.getUi().alert('完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    logError('全データ取得エラー', error);
    logToSheet('全データ取得', '失敗', error.message);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * 新規動画のみ取得
 * 前回更新以降に公開された動画を取得
 */
function fetchNewVideos() {
  const startTime = new Date();
  
  try {
    log('新規動画の取得を開始します...');
    
    const config = getConfig();
    const lastUpdate = getLastUpdateTime();
    
    // 前回更新日時がない場合は全データ取得
    if (!lastUpdate) {
      log('前回更新日時が見つかりません。全データ取得を実行します。');
      fetchAllData();
      return;
    }
    
    // 1. 新規動画IDを取得
    const videoIds = getAllVideoIds(config.CHANNEL_ID, lastUpdate);
    
    if (videoIds.length === 0) {
      log('新規動画はありません');
      logToSheet('新規動画取得', '完了', '新規動画なし');
      
      // 統計情報のみ更新
      updateStatisticsInternal();
      return;
    }
    
    // 2. 動画詳細を取得
    const videos = getVideoDetails(videoIds);
    
    // 3. スプレッドシートに保存
    saveVideosToSheet(videos);
    
    // 4. 文字起こしを取得
    if (config.FETCH_TRANSCRIPT !== 'FALSE' && config.FETCH_TRANSCRIPT !== false) {
      const videoTitles = {};
      videos.forEach(v => videoTitles[v.videoId] = v.title);
      
      const transcripts = getTranscriptsForVideos(videoIds, config.TRANSCRIPT_LANGUAGE || 'ja');
      saveTranscriptsToSheet(transcripts, videoTitles);
    }
    
    // 5. 最終更新日時を記録
    setLastUpdateTime(startTime);
    
    const duration = Math.round((new Date() - startTime) / 1000);
    const message = `取得完了: ${videos.length}本の新規動画（${duration}秒）`;
    
    log(message);
    logToSheet('新規動画取得', '成功', message);
    
  } catch (error) {
    logError('新規動画取得エラー', error);
    logToSheet('新規動画取得', '失敗', error.message);
  }
}

/**
 * 統計情報を更新
 */
function updateStatistics() {
  try {
    updateStatisticsInternal();
    SpreadsheetApp.getUi().alert('完了', '統計情報を更新しました', SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (error) {
    logError('統計情報更新エラー', error);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * 統計情報更新の内部処理
 */
function updateStatisticsInternal() {
  log('統計情報の更新を開始します...');
  
  // シートから全動画IDを取得
  const videoIds = getAllVideoIdsFromSheet();
  
  if (videoIds.length === 0) {
    log('更新する動画がありません');
    return;
  }
  
  // 統計情報を取得
  const statsMap = getVideoStatistics(videoIds);
  
  // シートを更新
  updateVideoStatistics(statsMap);
  
  logToSheet('統計情報更新', '成功', `${Object.keys(statsMap).length}件更新`);
}

/**
 * 未取得の文字起こしを取得
 */
function fetchMissingTranscripts() {
  try {
    log('未取得の文字起こしを取得中...');
    
    const config = getConfig();
    
    // 未取得の動画IDを取得
    const videoIds = getVideosWithoutTranscript();
    
    if (videoIds.length === 0) {
      log('すべての動画の文字起こしが取得済みです');
      SpreadsheetApp.getUi().alert('完了', 'すべての動画の文字起こしが取得済みです', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    // タイトルマップを取得
    const videoTitles = getVideoTitlesMap();
    
    // 文字起こしを取得
    const transcripts = getTranscriptsForVideos(videoIds, config.TRANSCRIPT_LANGUAGE || 'ja');
    
    // 保存
    saveTranscriptsToSheet(transcripts, videoTitles);
    
    const successCount = Object.values(transcripts).filter(t => t.success).length;
    const message = `${successCount}/${videoIds.length}件の文字起こしを取得しました`;
    
    log(message);
    logToSheet('文字起こし取得', '成功', message);
    
    SpreadsheetApp.getUi().alert('完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    logError('文字起こし取得エラー', error);
    logToSheet('文字起こし取得', '失敗', error.message);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * 自動更新処理（トリガーから呼び出し）
 * 新規動画取得 + 統計情報更新 + アナリティクス更新 + ダッシュボード更新
 */
function autoUpdate() {
  const startTime = new Date();
  
  try {
    log('自動更新を開始します...');
    
    // 新規動画を取得
    fetchNewVideos();
    
    // 未取得の文字起こしを取得
    const config = getConfig();
    if (config.FETCH_TRANSCRIPT !== 'FALSE' && config.FETCH_TRANSCRIPT !== false) {
      const videoIds = getVideosWithoutTranscript();
      
      if (videoIds.length > 0) {
        const videoTitles = getVideoTitlesMap();
        const transcripts = getTranscriptsForVideos(videoIds, config.TRANSCRIPT_LANGUAGE || 'ja');
        saveTranscriptsToSheet(transcripts, videoTitles);
      }
    }
    
    // アナリティクスも自動取得（設定で有効な場合）
    if (config.AUTO_FETCH_ANALYTICS === 'TRUE' || config.AUTO_FETCH_ANALYTICS === true) {
      log('アナリティクスを自動取得中...');
      fetchAllAnalyticsInternal();
    }
    
    // ダッシュボードを更新（設定で有効な場合）
    if (config.AUTO_UPDATE_DASHBOARD === 'TRUE' || config.AUTO_UPDATE_DASHBOARD === true) {
      log('ダッシュボードを更新中...');
      updateDashboard();
    }
    
    // パフォーマンス分析を更新（設定で有効な場合）
    if (config.AUTO_ANALYZE_PERFORMANCE === 'TRUE' || config.AUTO_ANALYZE_PERFORMANCE === true) {
      log('パフォーマンス分析を更新中...');
      analyzePerformance();
    }
    
    const duration = Math.round((new Date() - startTime) / 1000);
    log(`自動更新完了（${duration}秒）`);
    logToSheet('自動更新', '成功', `処理時間: ${duration}秒`);
    
    // 更新完了通知を送信
    sendUpdateCompletionNotification({ duration: duration });
    
  } catch (error) {
    logError('自動更新エラー', error);
    logToSheet('自動更新', '失敗', error.message);
  }
}

/**
 * 全アナリティクスを一括取得（内部用・アラートなし）
 */
function fetchAllAnalyticsInternal() {
  try {
    const config = getConfig();
    const period = getAnalyticsPeriod(config);
    
    // 動画IDを取得
    const videoIds = getAllVideoIdsFromSheet();
    
    if (videoIds.length === 0) {
      log('アナリティクス取得: 動画がありません');
      return;
    }
    
    // 各データを取得
    const videoAnalytics = getVideoAnalytics(videoIds, period.startDate, period.endDate);
    const channelAnalytics = getChannelAnalytics(period.startDate, period.endDate);
    const trafficSources = getTrafficSources(null, period.startDate, period.endDate);
    const demographics = getAudienceDemographics(period.startDate, period.endDate);
    const devices = getDeviceStats(period.startDate, period.endDate);
    
    // 各シートに保存
    saveVideoAnalyticsToSheet(videoAnalytics, period);
    saveChannelSummaryToSheet(channelAnalytics, period);
    saveTrafficSourcesToSheet(trafficSources, period);
    saveDemographicsToSheet(demographics, period);
    saveDeviceStatsToSheet(devices, period);
    
    log(`アナリティクス自動取得完了: 動画数 ${Object.keys(videoAnalytics).length}`);
    logToSheet('アナリティクス自動取得', '成功', `動画数: ${Object.keys(videoAnalytics).length}`);
    
  } catch (error) {
    logError('アナリティクス自動取得エラー', error);
    logToSheet('アナリティクス自動取得', '失敗', error.message);
  }
}

/**
 * トリガー設定ダイアログを表示
 */
function showTriggerDialog() {
  const ui = SpreadsheetApp.getUi();
  
  const result = ui.alert(
    'トリガー設定',
    '自動更新トリガーを設定しますか？\n\n' +
    '毎日午前3時に自動更新を実行します。\n' +
    '既存のトリガーは削除されます。',
    ui.ButtonSet.YES_NO
  );
  
  if (result === ui.Button.YES) {
    setupDailyTrigger();
    ui.alert('完了', '毎日午前3時に自動更新を実行するトリガーを設定しました', ui.ButtonSet.OK);
  }
}

/**
 * 毎日のトリガーを設定
 */
function setupDailyTrigger() {
  // 既存のトリガーを削除
  const triggers = ScriptApp.getProjectTriggers();
  for (const trigger of triggers) {
    if (trigger.getHandlerFunction() === 'autoUpdate') {
      ScriptApp.deleteTrigger(trigger);
    }
  }
  
  // 新しいトリガーを作成（毎日午前3時）
  ScriptApp.newTrigger('autoUpdate')
    .timeBased()
    .atHour(3)
    .everyDays(1)
    .create();
  
  log('毎日午前3時の自動更新トリガーを設定しました');
  logToSheet('トリガー設定', '成功', '毎日午前3時');
}

/**
 * 週1回のトリガーを設定
 */
function setupWeeklyTrigger() {
  // 既存のトリガーを削除
  const triggers = ScriptApp.getProjectTriggers();
  for (const trigger of triggers) {
    if (trigger.getHandlerFunction() === 'autoUpdate') {
      ScriptApp.deleteTrigger(trigger);
    }
  }
  
  // 新しいトリガーを作成（毎週月曜日午前3時）
  ScriptApp.newTrigger('autoUpdate')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(3)
    .create();
  
  log('毎週月曜日午前3時の自動更新トリガーを設定しました');
  logToSheet('トリガー設定', '成功', '毎週月曜日午前3時');
}

/**
 * トリガーを削除
 */
function removeTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let count = 0;
  
  for (const trigger of triggers) {
    if (trigger.getHandlerFunction() === 'autoUpdate') {
      ScriptApp.deleteTrigger(trigger);
      count++;
    }
  }
  
  log(`${count}個のトリガーを削除しました`);
  logToSheet('トリガー削除', '成功', `${count}個削除`);
}

/**
 * 週間レポートトリガー設定ダイアログを表示
 */
function showWeeklyReportTriggerDialog() {
  const ui = SpreadsheetApp.getUi();
  
  const result = ui.alert(
    '週間レポートトリガー設定',
    '週間レポートを自動送信するトリガーを設定しますか？\n\n' +
    '毎週月曜日の朝9時にメールでレポートを送信します。\n' +
    '既存の週間レポートトリガーは削除されます。',
    ui.ButtonSet.YES_NO
  );
  
  if (result === ui.Button.YES) {
    setupWeeklyReportTrigger();
    ui.alert('完了', '毎週月曜日午前9時に週間レポートを送信するトリガーを設定しました', ui.ButtonSet.OK);
  }
}

/**
 * 週間レポートトリガーを設定
 */
function setupWeeklyReportTrigger() {
  // 既存のトリガーを削除
  const triggers = ScriptApp.getProjectTriggers();
  for (const trigger of triggers) {
    if (trigger.getHandlerFunction() === 'sendWeeklyReport') {
      ScriptApp.deleteTrigger(trigger);
    }
  }
  
  // 新しいトリガーを作成（毎週月曜日午前9時）
  ScriptApp.newTrigger('sendWeeklyReport')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(9)
    .create();
  
  log('毎週月曜日午前9時の週間レポートトリガーを設定しました');
  logToSheet('週間レポートトリガー設定', '成功', '毎週月曜日午前9時');
}

// ============================================
// アナリティクス関連機能
// ============================================

/**
 * 動画別アナリティクスを取得
 */
function fetchVideoAnalytics() {
  try {
    log('動画別アナリティクスを取得中...');
    
    const config = getConfig();
    const period = getAnalyticsPeriod(config);
    
    // シートから全動画IDを取得
    const videoIds = getAllVideoIdsFromSheet();
    
    if (videoIds.length === 0) {
      SpreadsheetApp.getUi().alert('エラー', '動画一覧が空です。先に「全データ取得」を実行してください。', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    // アナリティクスを取得
    const analyticsMap = getVideoAnalytics(videoIds, period.startDate, period.endDate);
    
    // シートに保存
    saveVideoAnalyticsToSheet(analyticsMap, period);
    
    const message = `${Object.keys(analyticsMap).length}件の動画アナリティクスを取得しました\n期間: ${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}`;
    
    log(message);
    logToSheet('動画アナリティクス取得', '成功', message);
    
    SpreadsheetApp.getUi().alert('完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    logError('動画アナリティクス取得エラー', error);
    logToSheet('動画アナリティクス取得', '失敗', error.message);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * チャンネルサマリーを取得
 */
function fetchChannelSummary() {
  try {
    log('チャンネルサマリーを取得中...');
    
    const config = getConfig();
    const period = getAnalyticsPeriod(config);
    
    // チャンネルアナリティクスを取得
    const analytics = getChannelAnalytics(period.startDate, period.endDate);
    
    // シートに保存
    saveChannelSummaryToSheet(analytics, period);
    
    const totals = analytics.totals;
    const message = `チャンネルサマリーを取得しました\n\n` +
      `期間: ${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}\n` +
      `総再生回数: ${formatNumber(totals.views)}\n` +
      `総視聴時間: ${formatWatchTime(totals.estimatedMinutesWatched)}\n` +
      `登録者増減: ${totals.netSubscribers >= 0 ? '+' : ''}${totals.netSubscribers}`;
    
    log(message);
    logToSheet('チャンネルサマリー取得', '成功', `再生: ${totals.views}, 視聴時間: ${totals.estimatedMinutesWatched}分`);
    
    SpreadsheetApp.getUi().alert('完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    logError('チャンネルサマリー取得エラー', error);
    logToSheet('チャンネルサマリー取得', '失敗', error.message);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * トラフィックソースデータを取得
 */
function fetchTrafficSourceData() {
  try {
    log('トラフィックソースを取得中...');
    
    const config = getConfig();
    const period = getAnalyticsPeriod(config);
    
    // トラフィックソースを取得（チャンネル全体）
    const sources = getTrafficSources(null, period.startDate, period.endDate);
    
    // シートに保存
    saveTrafficSourcesToSheet(sources, period);
    
    const message = `トラフィックソースを取得しました\n期間: ${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}`;
    
    log(message);
    logToSheet('トラフィックソース取得', '成功', `${sources.length}件のソース`);
    
    SpreadsheetApp.getUi().alert('完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    logError('トラフィックソース取得エラー', error);
    logToSheet('トラフィックソース取得', '失敗', error.message);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * 視聴者層データを取得
 */
function fetchDemographicsData() {
  try {
    log('視聴者層データを取得中...');
    
    const config = getConfig();
    const period = getAnalyticsPeriod(config);
    
    // 視聴者層データを取得
    const demographics = getAudienceDemographics(period.startDate, period.endDate);
    
    // シートに保存
    saveDemographicsToSheet(demographics, period);
    
    const message = `視聴者層データを取得しました\n期間: ${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}`;
    
    log(message);
    logToSheet('視聴者層データ取得', '成功', message);
    
    SpreadsheetApp.getUi().alert('完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    logError('視聴者層データ取得エラー', error);
    logToSheet('視聴者層データ取得', '失敗', error.message);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * デバイス別データを取得
 */
function fetchDeviceData() {
  try {
    log('デバイス別データを取得中...');
    
    const config = getConfig();
    const period = getAnalyticsPeriod(config);
    
    // デバイス別データを取得
    const devices = getDeviceStats(period.startDate, period.endDate);
    
    // シートに保存
    saveDeviceStatsToSheet(devices, period);
    
    const message = `デバイス別データを取得しました\n期間: ${formatDateForApi(period.startDate)} 〜 ${formatDateForApi(period.endDate)}`;
    
    log(message);
    logToSheet('デバイス別データ取得', '成功', `${devices.length}件のデバイス`);
    
    SpreadsheetApp.getUi().alert('完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    logError('デバイス別データ取得エラー', error);
    logToSheet('デバイス別データ取得', '失敗', error.message);
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * 全アナリティクスを一括取得
 */
function fetchAllAnalytics() {
  try {
    log('全アナリティクスを取得中...');
    
    const config = getConfig();
    const period = getAnalyticsPeriod(config);
    
    // 動画IDを取得
    const videoIds = getAllVideoIdsFromSheet();
    
    // 各データを取得
    const videoAnalytics = getVideoAnalytics(videoIds, period.startDate, period.endDate);
    const channelAnalytics = getChannelAnalytics(period.startDate, period.endDate);
    const trafficSources = getTrafficSources(null, period.startDate, period.endDate);
    const demographics = getAudienceDemographics(period.startDate, period.endDate);
    const devices = getDeviceStats(period.startDate, period.endDate);
    
    // 各シートに保存
    saveVideoAnalyticsToSheet(videoAnalytics, period);
    saveChannelSummaryToSheet(channelAnalytics, period);
    saveTrafficSourcesToSheet(trafficSources, period);
    saveDemographicsToSheet(demographics, period);
    saveDeviceStatsToSheet(devices, period);
    
    log('全アナリティクス取得完了');
    logToSheet('全アナリティクス取得', '成功', `動画数: ${Object.keys(videoAnalytics).length}`);
    
  } catch (error) {
    logError('全アナリティクス取得エラー', error);
    logToSheet('全アナリティクス取得', '失敗', error.message);
  }
}

/**
 * アナリティクス取得期間を取得
 * @param {Object} config - 設定オブジェクト
 * @returns {Object} {startDate, endDate}
 */
function getAnalyticsPeriod(config) {
  const daysBack = parseInt(config.ANALYTICS_DAYS) || 28;
  
  const endDate = new Date();
  endDate.setDate(endDate.getDate() - 1); // 昨日まで（当日のデータは不完全）
  
  const startDate = new Date(endDate);
  startDate.setDate(startDate.getDate() - daysBack + 1);
  
  return { startDate, endDate };
}

