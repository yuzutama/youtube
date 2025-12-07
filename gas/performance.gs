/**
 * パフォーマンス分析モジュール
 * 動画のパフォーマンスを詳細に分析
 */

const SHEET_NAME_PERFORMANCE = 'パフォーマンス分析';

/**
 * パフォーマンス分析を実行
 */
function analyzePerformance() {
  try {
    log('パフォーマンス分析を開始...');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = initializePerformanceSheet(ss);
    
    // 分析データを収集
    const analysisData = collectPerformanceData();
    
    // シートに描画
    renderPerformanceAnalysis(sheet, analysisData);
    
    log('パフォーマンス分析完了');
    logToSheet('パフォーマンス分析', '成功', `${analysisData.videos.length}本の動画を分析`);
    
    return analysisData;
    
  } catch (error) {
    logError('パフォーマンス分析エラー', error);
    logToSheet('パフォーマンス分析', '失敗', error.message);
    throw error;
  }
}

/**
 * パフォーマンスデータを収集
 * @returns {Object} 分析データ
 */
function collectPerformanceData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const videoSheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  const analyticsSheet = ss.getSheetByName(SHEET_NAMES.VIDEO_ANALYTICS);
  
  const data = {
    videos: [],
    rankings: {},
    insights: {},
    publishTimeAnalysis: {},
    tagAnalysis: []
  };
  
  if (!videoSheet) {
    return data;
  }
  
  const videoData = videoSheet.getDataRange().getValues();
  const analyticsMap = {};
  
  // アナリティクスデータをマップ化
  if (analyticsSheet) {
    const analyticsData = analyticsSheet.getDataRange().getValues();
    for (let i = 1; i < analyticsData.length; i++) {
      const row = analyticsData[i];
      if (row[0]) {
        analyticsMap[row[0]] = {
          views: parseInt(row[2]) || 0,
          watchTime: parseInt(row[3]) || 0,
          avgViewDuration: parseInt(row[4]) || 0,
          avgViewPercentage: parseFloat(row[5]) || 0,
          subscribersGained: parseInt(row[6]) || 0,
          likes: parseInt(row[9]) || 0,
          comments: parseInt(row[10]) || 0,
          shares: parseInt(row[11]) || 0
        };
      }
    }
  }
  
  // 動画データを処理
  // 列順序: サムネイル(0), 動画ID(1), タイトル(2), 公開日時(3), 長さ(4), 再生(5), 高評価(6), コメント(7), タグ(8)
  for (let i = 1; i < videoData.length; i++) {
    const row = videoData[i];
    if (!row[1]) continue; // 動画IDは2列目（インデックス1）
    
    const videoId = row[1];
    const publishedAt = new Date(row[3]);
    const now = new Date();
    const daysOld = Math.floor((now - publishedAt) / (1000 * 60 * 60 * 24));
    
    const viewCount = parseInt(row[5]) || 0;
    const likeCount = parseInt(row[6]) || 0;
    const commentCount = parseInt(row[7]) || 0;
    
    // パフォーマンス指標を計算
    const video = {
      videoId: videoId,
      title: row[2],
      publishedAt: publishedAt,
      publishedDay: publishedAt.getDay(), // 曜日
      publishedHour: publishedAt.getHours(), // 時間
      daysOld: daysOld,
      duration: row[4],
      viewCount: viewCount,
      likeCount: likeCount,
      commentCount: commentCount,
      tags: row[8] ? row[8].split(',').map(t => t.trim()) : [],
      
      // 計算指標
      engagementRate: viewCount > 0 ? ((likeCount + commentCount) / viewCount * 100).toFixed(2) : 0,
      viewsPerDay: daysOld > 0 ? Math.round(viewCount / daysOld) : viewCount,
      likeRate: viewCount > 0 ? (likeCount / viewCount * 100).toFixed(2) : 0,
      commentRate: viewCount > 0 ? (commentCount / viewCount * 100).toFixed(4) : 0,
      
      // アナリティクスデータ
      analytics: analyticsMap[videoId] || null
    };
    
    // 成長フェーズを判定
    video.growthPhase = determineGrowthPhase(video);
    
    // パフォーマンススコアを計算
    video.performanceScore = calculatePerformanceScore(video);
    
    data.videos.push(video);
  }
  
  // ランキングを作成
  data.rankings = createRankings(data.videos);
  
  // インサイトを生成
  data.insights = generateInsights(data.videos);
  
  // 投稿時間分析
  data.publishTimeAnalysis = analyzePublishTime(data.videos);
  
  // タグ分析
  data.tagAnalysis = analyzeTags(data.videos);
  
  return data;
}

/**
 * 成長フェーズを判定
 * @param {Object} video - 動画情報
 * @returns {string} 成長フェーズ
 */
function determineGrowthPhase(video) {
  if (video.daysOld <= 7) {
    return '🚀 初動期';
  } else if (video.daysOld <= 30) {
    return '📈 成長期';
  } else if (video.daysOld <= 90) {
    return '📊 安定期';
  } else {
    return '📦 アーカイブ期';
  }
}

/**
 * パフォーマンススコアを計算（100点満点）
 * @param {Object} video - 動画情報
 * @returns {number} スコア
 */
function calculatePerformanceScore(video) {
  let score = 0;
  
  // 再生回数スコア（最大40点）
  if (video.viewCount >= 100000) score += 40;
  else if (video.viewCount >= 50000) score += 35;
  else if (video.viewCount >= 10000) score += 30;
  else if (video.viewCount >= 5000) score += 25;
  else if (video.viewCount >= 1000) score += 20;
  else if (video.viewCount >= 500) score += 15;
  else if (video.viewCount >= 100) score += 10;
  else score += 5;
  
  // エンゲージメント率スコア（最大30点）
  const engRate = parseFloat(video.engagementRate);
  if (engRate >= 10) score += 30;
  else if (engRate >= 7) score += 25;
  else if (engRate >= 5) score += 20;
  else if (engRate >= 3) score += 15;
  else if (engRate >= 1) score += 10;
  else score += 5;
  
  // 日次再生回数スコア（最大30点）
  if (video.viewsPerDay >= 1000) score += 30;
  else if (video.viewsPerDay >= 500) score += 25;
  else if (video.viewsPerDay >= 100) score += 20;
  else if (video.viewsPerDay >= 50) score += 15;
  else if (video.viewsPerDay >= 10) score += 10;
  else score += 5;
  
  return Math.min(score, 100);
}

/**
 * ランキングを作成
 * @param {Array} videos - 動画配列
 * @returns {Object} ランキング
 */
function createRankings(videos) {
  return {
    // パフォーマンススコア順
    byPerformanceScore: [...videos].sort((a, b) => b.performanceScore - a.performanceScore).slice(0, 20),
    
    // エンゲージメント率順
    byEngagement: [...videos].sort((a, b) => parseFloat(b.engagementRate) - parseFloat(a.engagementRate)).slice(0, 20),
    
    // 日次再生回数順（勢いのある動画）
    byMomentum: [...videos].sort((a, b) => b.viewsPerDay - a.viewsPerDay).slice(0, 20),
    
    // 高評価率順
    byLikeRate: [...videos].sort((a, b) => parseFloat(b.likeRate) - parseFloat(a.likeRate)).slice(0, 20),
    
    // 改善が必要な動画（古くて再生数が少ない）
    needsImprovement: [...videos]
      .filter(v => v.daysOld > 30 && v.viewCount < 1000)
      .sort((a, b) => a.viewCount - b.viewCount)
      .slice(0, 10)
  };
}

/**
 * インサイトを生成
 * @param {Array} videos - 動画配列
 * @returns {Object} インサイト
 */
function generateInsights(videos) {
  if (videos.length === 0) {
    return { messages: ['動画データがありません'] };
  }
  
  const insights = {
    messages: [],
    stats: {}
  };
  
  // 平均値を計算
  const avgViews = Math.round(videos.reduce((s, v) => s + v.viewCount, 0) / videos.length);
  const avgEngagement = (videos.reduce((s, v) => s + parseFloat(v.engagementRate), 0) / videos.length).toFixed(2);
  const avgLikeRate = (videos.reduce((s, v) => s + parseFloat(v.likeRate), 0) / videos.length).toFixed(2);
  
  insights.stats = {
    avgViews: avgViews,
    avgEngagement: avgEngagement,
    avgLikeRate: avgLikeRate,
    totalVideos: videos.length
  };
  
  // 高パフォーマンス動画の特徴
  const highPerformers = videos.filter(v => v.performanceScore >= 70);
  if (highPerformers.length > 0) {
    insights.messages.push(`🌟 高パフォーマンス動画が${highPerformers.length}本あります（スコア70以上）`);
  }
  
  // エンゲージメントが高い動画
  const highEngagement = videos.filter(v => parseFloat(v.engagementRate) > 5);
  if (highEngagement.length > 0) {
    insights.messages.push(`💪 エンゲージメント率5%以上の動画が${highEngagement.length}本あります`);
  }
  
  // 改善の余地がある動画
  const lowPerformers = videos.filter(v => v.daysOld > 30 && v.viewCount < avgViews * 0.3);
  if (lowPerformers.length > 0) {
    insights.messages.push(`📉 改善の余地がある動画が${lowPerformers.length}本あります（平均の30%未満）`);
  }
  
  // 勢いのある動画
  const trending = videos.filter(v => v.daysOld <= 14 && v.viewsPerDay > avgViews / 30);
  if (trending.length > 0) {
    insights.messages.push(`🔥 勢いのある新着動画が${trending.length}本あります`);
  }
  
  return insights;
}

/**
 * 投稿時間を分析
 * @param {Array} videos - 動画配列
 * @returns {Object} 投稿時間分析
 */
function analyzePublishTime(videos) {
  const dayNames = ['日', '月', '火', '水', '木', '金', '土'];
  const byDay = {};
  const byHour = {};
  
  // 曜日別・時間帯別に集計
  for (let i = 0; i < 7; i++) {
    byDay[i] = { count: 0, totalViews: 0, videos: [] };
  }
  for (let i = 0; i < 24; i++) {
    byHour[i] = { count: 0, totalViews: 0, videos: [] };
  }
  
  for (const video of videos) {
    const day = video.publishedDay;
    const hour = video.publishedHour;
    
    byDay[day].count++;
    byDay[day].totalViews += video.viewCount;
    byDay[day].videos.push(video);
    
    byHour[hour].count++;
    byHour[hour].totalViews += video.viewCount;
    byHour[hour].videos.push(video);
  }
  
  // 平均再生回数を計算
  for (let i = 0; i < 7; i++) {
    byDay[i].avgViews = byDay[i].count > 0 ? Math.round(byDay[i].totalViews / byDay[i].count) : 0;
    byDay[i].dayName = dayNames[i];
  }
  for (let i = 0; i < 24; i++) {
    byHour[i].avgViews = byHour[i].count > 0 ? Math.round(byHour[i].totalViews / byHour[i].count) : 0;
  }
  
  // ベストな投稿曜日・時間を特定
  let bestDay = 0;
  let bestHour = 0;
  for (let i = 0; i < 7; i++) {
    if (byDay[i].avgViews > byDay[bestDay].avgViews) bestDay = i;
  }
  for (let i = 0; i < 24; i++) {
    if (byHour[i].avgViews > byHour[bestHour].avgViews) bestHour = i;
  }
  
  return {
    byDay: byDay,
    byHour: byHour,
    bestDay: { day: bestDay, name: dayNames[bestDay], avgViews: byDay[bestDay].avgViews },
    bestHour: { hour: bestHour, avgViews: byHour[bestHour].avgViews }
  };
}

/**
 * タグを分析
 * @param {Array} videos - 動画配列
 * @returns {Array} タグ分析結果
 */
function analyzeTags(videos) {
  const tagStats = {};
  
  for (const video of videos) {
    for (const tag of video.tags) {
      if (!tag) continue;
      
      if (!tagStats[tag]) {
        tagStats[tag] = {
          tag: tag,
          count: 0,
          totalViews: 0,
          videos: []
        };
      }
      
      tagStats[tag].count++;
      tagStats[tag].totalViews += video.viewCount;
      tagStats[tag].videos.push(video);
    }
  }
  
  // 平均再生回数を計算してソート
  const tagArray = Object.values(tagStats)
    .map(t => ({
      ...t,
      avgViews: Math.round(t.totalViews / t.count)
    }))
    .filter(t => t.count >= 2) // 2回以上使用されたタグのみ
    .sort((a, b) => b.avgViews - a.avgViews);
  
  return tagArray.slice(0, 20);
}

/**
 * パフォーマンス分析シートを初期化
 * @param {Spreadsheet} ss - スプレッドシート
 * @returns {Sheet} シート
 */
function initializePerformanceSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAME_PERFORMANCE);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME_PERFORMANCE);
  }
  
  sheet.clear();
  
  // 列幅設定
  sheet.setColumnWidth(1, 30);
  for (let i = 2; i <= 10; i++) {
    sheet.setColumnWidth(i, 120);
  }
  
  return sheet;
}

/**
 * パフォーマンス分析を描画
 * @param {Sheet} sheet - シート
 * @param {Object} data - 分析データ
 */
function renderPerformanceAnalysis(sheet, data) {
  let currentRow = 1;
  
  // ========== ヘッダー ==========
  sheet.getRange(currentRow, 2, 1, 8).merge();
  sheet.getRange(currentRow, 2).setValue('📈 パフォーマンス分析レポート');
  sheet.getRange(currentRow, 2).setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(currentRow, 2, 1, 8).setBackground('#4caf50').setFontColor('#ffffff');
  currentRow += 2;
  
  // 最終更新日時
  sheet.getRange(currentRow, 2).setValue('分析日時: ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'));
  sheet.getRange(currentRow, 2).setFontSize(10).setFontColor('#666666');
  currentRow += 2;
  
  // ========== サマリー ==========
  if (data.insights && data.insights.stats) {
    sheet.getRange(currentRow, 2).setValue('📊 サマリー');
    sheet.getRange(currentRow, 2).setFontSize(14).setFontWeight('bold');
    currentRow++;
    
    const stats = data.insights.stats;
    sheet.getRange(currentRow, 2).setValue('総動画数: ' + stats.totalVideos + '本');
    sheet.getRange(currentRow, 3).setValue('平均再生回数: ' + formatNumber(stats.avgViews));
    sheet.getRange(currentRow, 4).setValue('平均エンゲージメント率: ' + stats.avgEngagement + '%');
    sheet.getRange(currentRow, 5).setValue('平均高評価率: ' + stats.avgLikeRate + '%');
    currentRow += 2;
    
    // インサイトメッセージ
    for (const msg of data.insights.messages) {
      sheet.getRange(currentRow, 2).setValue(msg);
      currentRow++;
    }
    currentRow += 2;
  }
  
  // ========== パフォーマンススコアランキング ==========
  currentRow = renderRankingTable(sheet, currentRow, '🏆 パフォーマンススコア TOP20', 
    data.rankings.byPerformanceScore, 'performanceScore', '#ffc107');
  currentRow += 2;
  
  // ========== エンゲージメントランキング ==========
  currentRow = renderRankingTable(sheet, currentRow, '💪 エンゲージメント率 TOP20', 
    data.rankings.byEngagement, 'engagementRate', '#2196f3');
  currentRow += 2;
  
  // ========== 勢いのある動画 ==========
  currentRow = renderRankingTable(sheet, currentRow, '🔥 勢いのある動画（日次再生数）', 
    data.rankings.byMomentum, 'viewsPerDay', '#ff5722');
  currentRow += 2;
  
  // ========== 投稿時間分析 ==========
  currentRow = renderPublishTimeAnalysis(sheet, currentRow, data.publishTimeAnalysis);
  currentRow += 2;
  
  // ========== タグ分析 ==========
  currentRow = renderTagAnalysis(sheet, currentRow, data.tagAnalysis);
  currentRow += 2;
  
  // ========== 改善が必要な動画 ==========
  if (data.rankings.needsImprovement.length > 0) {
    currentRow = renderRankingTable(sheet, currentRow, '📉 改善の余地がある動画', 
      data.rankings.needsImprovement, 'viewCount', '#9e9e9e');
  }
}

/**
 * ランキングテーブルを描画
 * @returns {number} 次の行番号
 */
function renderRankingTable(sheet, startRow, title, videos, scoreField, headerColor) {
  // タイトル
  sheet.getRange(startRow, 2, 1, 6).merge();
  sheet.getRange(startRow, 2).setValue(title);
  sheet.getRange(startRow, 2).setFontSize(12).setFontWeight('bold');
  sheet.getRange(startRow, 2, 1, 6).setBackground(headerColor).setFontColor('#ffffff');
  startRow++;
  
  // ヘッダー
  const headers = ['順位', 'タイトル', '再生回数', scoreField === 'engagementRate' ? 'エンゲージ率' : 
                   scoreField === 'viewsPerDay' ? '日次再生' : 
                   scoreField === 'performanceScore' ? 'スコア' : '値', 'フェーズ', '経過日数'];
  for (let i = 0; i < headers.length; i++) {
    sheet.getRange(startRow, 2 + i).setValue(headers[i]);
  }
  sheet.getRange(startRow, 2, 1, 6).setFontWeight('bold').setBackground('#f5f5f5');
  startRow++;
  
  // データ
  for (let i = 0; i < videos.length; i++) {
    const video = videos[i];
    sheet.getRange(startRow, 2).setValue(i + 1);
    sheet.getRange(startRow, 3).setValue(video.title.substring(0, 35) + (video.title.length > 35 ? '...' : ''));
    sheet.getRange(startRow, 4).setValue(formatNumber(video.viewCount));
    
    let scoreValue = video[scoreField];
    if (scoreField === 'engagementRate' || scoreField === 'likeRate') {
      scoreValue = scoreValue + '%';
    } else if (typeof scoreValue === 'number') {
      scoreValue = formatNumber(scoreValue);
    }
    sheet.getRange(startRow, 5).setValue(scoreValue);
    sheet.getRange(startRow, 6).setValue(video.growthPhase);
    sheet.getRange(startRow, 7).setValue(video.daysOld + '日');
    
    if (i % 2 === 1) {
      sheet.getRange(startRow, 2, 1, 6).setBackground('#fafafa');
    }
    startRow++;
  }
  
  return startRow;
}

/**
 * 投稿時間分析を描画
 * @returns {number} 次の行番号
 */
function renderPublishTimeAnalysis(sheet, startRow, analysis) {
  // タイトル
  sheet.getRange(startRow, 2, 1, 4).merge();
  sheet.getRange(startRow, 2).setValue('⏰ 投稿時間分析');
  sheet.getRange(startRow, 2).setFontSize(12).setFontWeight('bold');
  sheet.getRange(startRow, 2, 1, 4).setBackground('#9c27b0').setFontColor('#ffffff');
  startRow++;
  
  // ベストな投稿時間
  sheet.getRange(startRow, 2).setValue('🎯 ベストな投稿曜日: ' + analysis.bestDay.name + '曜日（平均' + formatNumber(analysis.bestDay.avgViews) + '再生）');
  startRow++;
  sheet.getRange(startRow, 2).setValue('🎯 ベストな投稿時間: ' + analysis.bestHour.hour + '時台（平均' + formatNumber(analysis.bestHour.avgViews) + '再生）');
  startRow += 2;
  
  // 曜日別テーブル
  sheet.getRange(startRow, 2).setValue('曜日別パフォーマンス');
  sheet.getRange(startRow, 2).setFontWeight('bold');
  startRow++;
  
  const dayHeaders = ['曜日', '動画数', '平均再生回数'];
  for (let i = 0; i < dayHeaders.length; i++) {
    sheet.getRange(startRow, 2 + i).setValue(dayHeaders[i]);
  }
  sheet.getRange(startRow, 2, 1, 3).setFontWeight('bold').setBackground('#f5f5f5');
  startRow++;
  
  for (let i = 0; i < 7; i++) {
    const day = analysis.byDay[i];
    sheet.getRange(startRow, 2).setValue(day.dayName + '曜日');
    sheet.getRange(startRow, 3).setValue(day.count + '本');
    sheet.getRange(startRow, 4).setValue(formatNumber(day.avgViews));
    
    // ベストな曜日をハイライト
    if (i === analysis.bestDay.day) {
      sheet.getRange(startRow, 2, 1, 3).setBackground('#e8f5e9');
    }
    startRow++;
  }
  
  return startRow;
}

/**
 * タグ分析を描画
 * @returns {number} 次の行番号
 */
function renderTagAnalysis(sheet, startRow, tagAnalysis) {
  // タイトル
  sheet.getRange(startRow, 2, 1, 4).merge();
  sheet.getRange(startRow, 2).setValue('🏷️ タグ分析（効果的なタグ TOP20）');
  sheet.getRange(startRow, 2).setFontSize(12).setFontWeight('bold');
  sheet.getRange(startRow, 2, 1, 4).setBackground('#00bcd4').setFontColor('#ffffff');
  startRow++;
  
  if (tagAnalysis.length === 0) {
    sheet.getRange(startRow, 2).setValue('タグデータがありません');
    return startRow + 1;
  }
  
  // ヘッダー
  const headers = ['順位', 'タグ', '使用回数', '平均再生回数'];
  for (let i = 0; i < headers.length; i++) {
    sheet.getRange(startRow, 2 + i).setValue(headers[i]);
  }
  sheet.getRange(startRow, 2, 1, 4).setFontWeight('bold').setBackground('#f5f5f5');
  startRow++;
  
  // データ
  for (let i = 0; i < tagAnalysis.length; i++) {
    const tag = tagAnalysis[i];
    sheet.getRange(startRow, 2).setValue(i + 1);
    sheet.getRange(startRow, 3).setValue(tag.tag);
    sheet.getRange(startRow, 4).setValue(tag.count + '回');
    sheet.getRange(startRow, 5).setValue(formatNumber(tag.avgViews));
    
    if (i % 2 === 1) {
      sheet.getRange(startRow, 2, 1, 4).setBackground('#fafafa');
    }
    startRow++;
  }
  
  return startRow;
}

/**
 * パフォーマンス分析を実行してアラート表示
 */
function analyzePerformanceWithAlert() {
  try {
    analyzePerformance();
    SpreadsheetApp.getUi().alert('完了', 'パフォーマンス分析が完了しました', SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (error) {
    SpreadsheetApp.getUi().alert('エラー', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

