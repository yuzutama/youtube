/**
 * ダッシュボード機能モジュール
 * チャンネルの状況を一目で把握できるサマリーを生成
 */

const SHEET_NAME_DASHBOARD = 'ダッシュボード';

/**
 * ダッシュボードを更新
 */
function updateDashboard() {
  try {
    log('ダッシュボードを更新中...');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = initializeDashboardSheet(ss);
    
    // データを収集
    const dashboardData = collectDashboardData();
    
    // ダッシュボードを描画
    renderDashboard(sheet, dashboardData);
    
    log('ダッシュボード更新完了');
    logToSheet('ダッシュボード更新', '成功', '');
    
    return dashboardData;
    
  } catch (error) {
    logError('ダッシュボード更新エラー', error);
    logToSheet('ダッシュボード更新', '失敗', error.message);
    throw error;
  }
}

/**
 * ダッシュボード用のデータを収集
 * @returns {Object} ダッシュボードデータ
 */
function collectDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const videoSheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  const analyticsSheet = ss.getSheetByName(SHEET_NAMES.VIDEO_ANALYTICS);
  
  const data = {
    overview: {},
    topVideos: [],
    recentVideos: [],
    lowPerformingVideos: [],
    trends: {},
    lastUpdated: new Date()
  };
  
  if (!videoSheet) {
    return data;
  }
  
  const videoData = videoSheet.getDataRange().getValues();
  const videos = [];
  
  // 動画データを配列に変換（ヘッダー除く）
  // 列順序: サムネイル(0), 動画ID(1), タイトル(2), 公開日時(3), 長さ(4), 再生(5), 高評価(6), コメント(7), タグ(8), カテゴリ(9), 説明(10), 字幕(11), 更新日時(12), サムネURL(13)
  for (let i = 1; i < videoData.length; i++) {
    const row = videoData[i];
    if (!row[1]) continue; // 動画IDがない行はスキップ（2列目）
    
    videos.push({
      videoId: row[1],
      title: row[2],
      publishedAt: row[3],
      duration: row[4],
      viewCount: parseInt(row[5]) || 0,
      likeCount: parseInt(row[6]) || 0,
      commentCount: parseInt(row[7]) || 0,
      thumbnailUrl: row[13],
      tags: row[8],
      hasTranscript: row[11] === 'TRUE' || row[11] === true
    });
  }
  
  // 概要データ
  data.overview = {
    totalVideos: videos.length,
    totalViews: videos.reduce((sum, v) => sum + v.viewCount, 0),
    totalLikes: videos.reduce((sum, v) => sum + v.likeCount, 0),
    totalComments: videos.reduce((sum, v) => sum + v.commentCount, 0),
    avgViews: videos.length > 0 ? Math.round(videos.reduce((sum, v) => sum + v.viewCount, 0) / videos.length) : 0,
    videosWithTranscript: videos.filter(v => v.hasTranscript).length
  };
  
  // 人気動画TOP10（再生回数順）
  data.topVideos = [...videos]
    .sort((a, b) => b.viewCount - a.viewCount)
    .slice(0, 10);
  
  // 最近の動画（公開日順）
  data.recentVideos = [...videos]
    .sort((a, b) => {
      const dateA = new Date(a.publishedAt);
      const dateB = new Date(b.publishedAt);
      return dateB - dateA;
    })
    .slice(0, 10);
  
  // 伸び悩み動画（再生回数が少ない順、最近30日以内の動画は除外）
  const thirtyDaysAgo = new Date();
  thirtyDaysAgo.setDate(thirtyDaysAgo.getDate() - 30);
  
  data.lowPerformingVideos = [...videos]
    .filter(v => {
      const publishedDate = new Date(v.publishedAt);
      return publishedDate < thirtyDaysAgo;
    })
    .sort((a, b) => a.viewCount - b.viewCount)
    .slice(0, 5);
  
  // トレンド計算
  const now = new Date();
  const thisMonth = now.getMonth();
  const thisYear = now.getFullYear();
  const lastMonth = thisMonth === 0 ? 11 : thisMonth - 1;
  const lastMonthYear = thisMonth === 0 ? thisYear - 1 : thisYear;
  
  const thisMonthVideos = videos.filter(v => {
    const d = new Date(v.publishedAt);
    return d.getMonth() === thisMonth && d.getFullYear() === thisYear;
  });
  
  const lastMonthVideos = videos.filter(v => {
    const d = new Date(v.publishedAt);
    return d.getMonth() === lastMonth && d.getFullYear() === lastMonthYear;
  });
  
  data.trends = {
    thisMonthVideos: thisMonthVideos.length,
    lastMonthVideos: lastMonthVideos.length,
    thisMonthViews: thisMonthVideos.reduce((sum, v) => sum + v.viewCount, 0),
    videoGrowth: lastMonthVideos.length > 0 
      ? Math.round((thisMonthVideos.length - lastMonthVideos.length) / lastMonthVideos.length * 100) 
      : 0
  };
  
  // アナリティクスデータがあれば追加
  if (analyticsSheet) {
    const analyticsData = analyticsSheet.getDataRange().getValues();
    let totalWatchTime = 0;
    let totalAvgViewDuration = 0;
    let count = 0;
    
    for (let i = 1; i < analyticsData.length; i++) {
      const row = analyticsData[i];
      if (row[3]) totalWatchTime += parseInt(row[3]) || 0; // 視聴時間(分)
      if (row[4]) {
        totalAvgViewDuration += parseInt(row[4]) || 0; // 平均視聴時間(秒)
        count++;
      }
    }
    
    data.overview.totalWatchTime = totalWatchTime;
    data.overview.avgViewDuration = count > 0 ? Math.round(totalAvgViewDuration / count) : 0;
  }
  
  return data;
}

/**
 * ダッシュボードシートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 * @returns {Sheet} シート
 */
function initializeDashboardSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAME_DASHBOARD);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME_DASHBOARD, 0); // 最初のシートとして挿入
  }
  
  // シートをクリア
  sheet.clear();
  
  // 列幅を設定
  sheet.setColumnWidth(1, 30);
  sheet.setColumnWidth(2, 200);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 200);
  sheet.setColumnWidth(5, 150);
  sheet.setColumnWidth(6, 200);
  sheet.setColumnWidth(7, 150);
  
  return sheet;
}

/**
 * ダッシュボードを描画
 * @param {Sheet} sheet - シート
 * @param {Object} data - ダッシュボードデータ
 */
function renderDashboard(sheet, data) {
  let currentRow = 1;
  
  // ========== ヘッダー ==========
  sheet.getRange(currentRow, 2, 1, 6).merge();
  sheet.getRange(currentRow, 2).setValue('📊 YouTubeチャンネル ダッシュボード');
  sheet.getRange(currentRow, 2).setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(currentRow, 2, 1, 6).setBackground('#1a73e8').setFontColor('#ffffff');
  currentRow += 2;
  
  // 最終更新日時
  sheet.getRange(currentRow, 2).setValue('最終更新: ' + Utilities.formatDate(data.lastUpdated, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'));
  sheet.getRange(currentRow, 2).setFontSize(10).setFontColor('#666666');
  currentRow += 2;
  
  // ========== 概要カード ==========
  renderOverviewCards(sheet, currentRow, data.overview);
  currentRow += 4;
  
  // ========== トレンド ==========
  renderTrends(sheet, currentRow, data.trends);
  currentRow += 4;
  
  // ========== 人気動画TOP10 ==========
  currentRow = renderVideoList(sheet, currentRow, '🏆 人気動画 TOP10', data.topVideos, '#ffc107');
  currentRow += 2;
  
  // ========== 最近の動画 ==========
  currentRow = renderVideoList(sheet, currentRow, '🆕 最近の動画', data.recentVideos, '#4caf50');
  currentRow += 2;
  
  // ========== 伸び悩み動画 ==========
  if (data.lowPerformingVideos.length > 0) {
    currentRow = renderVideoList(sheet, currentRow, '📉 改善の余地がある動画', data.lowPerformingVideos, '#ff5722');
  }
}

/**
 * 概要カードを描画
 */
function renderOverviewCards(sheet, startRow, overview) {
  const cards = [
    { label: '総動画数', value: formatNumber(overview.totalVideos) + '本', icon: '🎬', color: '#e3f2fd' },
    { label: '総再生回数', value: formatNumber(overview.totalViews), icon: '👁️', color: '#e8f5e9' },
    { label: '総高評価数', value: formatNumber(overview.totalLikes), icon: '👍', color: '#fff3e0' },
    { label: '総コメント数', value: formatNumber(overview.totalComments), icon: '💬', color: '#fce4ec' },
    { label: '平均再生回数', value: formatNumber(overview.avgViews), icon: '📈', color: '#f3e5f5' },
    { label: '文字起こし取得済み', value: formatNumber(overview.videosWithTranscript) + '本', icon: '📝', color: '#e0f7fa' }
  ];
  
  let col = 2;
  for (const card of cards) {
    sheet.getRange(startRow, col).setValue(card.icon + ' ' + card.label);
    sheet.getRange(startRow, col).setFontSize(10).setFontColor('#666666');
    
    sheet.getRange(startRow + 1, col).setValue(card.value);
    sheet.getRange(startRow + 1, col).setFontSize(16).setFontWeight('bold');
    
    sheet.getRange(startRow, col, 2, 1).setBackground(card.color);
    
    col++;
  }
}

/**
 * トレンドを描画
 */
function renderTrends(sheet, startRow, trends) {
  sheet.getRange(startRow, 2).setValue('📊 今月のトレンド');
  sheet.getRange(startRow, 2).setFontSize(12).setFontWeight('bold');
  startRow++;
  
  const growthSign = trends.videoGrowth >= 0 ? '+' : '';
  const growthColor = trends.videoGrowth >= 0 ? '#4caf50' : '#f44336';
  
  sheet.getRange(startRow, 2).setValue('今月の投稿数: ' + trends.thisMonthVideos + '本');
  sheet.getRange(startRow, 3).setValue('先月の投稿数: ' + trends.lastMonthVideos + '本');
  sheet.getRange(startRow, 4).setValue('成長率: ' + growthSign + trends.videoGrowth + '%');
  sheet.getRange(startRow, 4).setFontColor(growthColor).setFontWeight('bold');
  sheet.getRange(startRow, 5).setValue('今月の再生数: ' + formatNumber(trends.thisMonthViews));
}

/**
 * 動画リストを描画
 * @returns {number} 次の行番号
 */
function renderVideoList(sheet, startRow, title, videos, headerColor) {
  // タイトル
  sheet.getRange(startRow, 2, 1, 4).merge();
  sheet.getRange(startRow, 2).setValue(title);
  sheet.getRange(startRow, 2).setFontSize(12).setFontWeight('bold');
  sheet.getRange(startRow, 2, 1, 4).setBackground(headerColor).setFontColor('#ffffff');
  startRow++;
  
  // ヘッダー
  sheet.getRange(startRow, 2).setValue('順位');
  sheet.getRange(startRow, 3).setValue('タイトル');
  sheet.getRange(startRow, 4).setValue('再生回数');
  sheet.getRange(startRow, 5).setValue('高評価');
  sheet.getRange(startRow, 2, 1, 4).setFontWeight('bold').setBackground('#f5f5f5');
  startRow++;
  
  // 動画リスト
  for (let i = 0; i < videos.length; i++) {
    const video = videos[i];
    sheet.getRange(startRow, 2).setValue(i + 1);
    sheet.getRange(startRow, 3).setValue(video.title.substring(0, 40) + (video.title.length > 40 ? '...' : ''));
    sheet.getRange(startRow, 4).setValue(formatNumber(video.viewCount));
    sheet.getRange(startRow, 5).setValue(formatNumber(video.likeCount));
    
    // 交互の背景色
    if (i % 2 === 1) {
      sheet.getRange(startRow, 2, 1, 4).setBackground('#fafafa');
    }
    
    startRow++;
  }
  
  return startRow;
}

/**
 * ダッシュボードを更新してアラート表示
 */
function updateDashboardWithAlert() {
  try {
    updateDashboard();
    SpreadsheetApp.getUi().alert('完了', 'ダッシュボードを更新しました', SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (error) {
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

