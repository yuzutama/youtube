/**
 * YouTube Analytics API モジュール
 * 詳細な動画分析データを取得
 */

/**
 * チャンネル全体のアナリティクスを取得
 * @param {Date} startDate - 開始日
 * @param {Date} endDate - 終了日
 * @returns {Object} チャンネルアナリティクス
 */
function getChannelAnalytics(startDate, endDate) {
  const config = getConfig();
  const channelId = config.CHANNEL_ID;
  
  const startDateStr = formatDateForApi(startDate);
  const endDateStr = formatDateForApi(endDate);
  
  try {
    const response = YouTubeAnalytics.Reports.query({
      ids: `channel==${channelId}`,
      startDate: startDateStr,
      endDate: endDateStr,
      metrics: 'views,estimatedMinutesWatched,averageViewDuration,averageViewPercentage,subscribersGained,subscribersLost,likes,comments,shares',
      dimensions: 'day',
      sort: 'day'
    });
    
    return parseChannelAnalyticsResponse(response);
    
  } catch (error) {
    logError('チャンネルアナリティクス取得エラー', error);
    throw error;
  }
}

/**
 * 動画ごとのアナリティクスを取得
 * @param {Array} videoIds - 動画IDの配列
 * @param {Date} startDate - 開始日
 * @param {Date} endDate - 終了日
 * @returns {Object} videoId -> アナリティクス のマップ
 */
function getVideoAnalytics(videoIds, startDate, endDate) {
  const config = getConfig();
  const channelId = config.CHANNEL_ID;
  
  const startDateStr = formatDateForApi(startDate);
  const endDateStr = formatDateForApi(endDate);
  
  const analyticsMap = {};
  
  // 動画IDをカンマ区切りで結合（最大200件ずつ）
  const chunks = chunkArray(videoIds, 200);
  
  log(`${videoIds.length}件の動画アナリティクスを取得中...`);
  
  for (let i = 0; i < chunks.length; i++) {
    const chunk = chunks[i];
    
    try {
      const response = YouTubeAnalytics.Reports.query({
        ids: `channel==${channelId}`,
        startDate: startDateStr,
        endDate: endDateStr,
        metrics: 'views,estimatedMinutesWatched,averageViewDuration,averageViewPercentage,subscribersGained,subscribersLost,likes,comments,shares',
        dimensions: 'video',
        filters: `video==${chunk.join(',')}`,
        sort: '-views',
        maxResults: 200
      });
      
      if (response.rows) {
        for (const row of response.rows) {
          const videoId = row[0];
          analyticsMap[videoId] = {
            views: row[1] || 0,
            estimatedMinutesWatched: Math.round(row[2] || 0),
            averageViewDuration: Math.round(row[3] || 0),
            averageViewPercentage: Math.round((row[4] || 0) * 100) / 100,
            subscribersGained: row[5] || 0,
            subscribersLost: row[6] || 0,
            netSubscribers: (row[5] || 0) - (row[6] || 0),
            likes: row[7] || 0,
            comments: row[8] || 0,
            shares: row[9] || 0
          };
        }
      }
      
      logProgress(i + 1, chunks.length, 'アナリティクス取得');
      
      // API制限対策
      if (i < chunks.length - 1) {
        Utilities.sleep(100);
      }
      
    } catch (error) {
      logError(`動画アナリティクス取得エラー（バッチ ${i + 1}）`, error);
    }
  }
  
  log(`${Object.keys(analyticsMap).length}件の動画アナリティクスを取得完了`);
  return analyticsMap;
}

/**
 * トラフィックソース別のデータを取得
 * @param {string} videoId - 動画ID（オプション、指定しない場合はチャンネル全体）
 * @param {Date} startDate - 開始日
 * @param {Date} endDate - 終了日
 * @returns {Array} トラフィックソースデータ
 */
function getTrafficSources(videoId, startDate, endDate) {
  const config = getConfig();
  const channelId = config.CHANNEL_ID;
  
  const startDateStr = formatDateForApi(startDate);
  const endDateStr = formatDateForApi(endDate);
  
  try {
    const options = {
      ids: `channel==${channelId}`,
      startDate: startDateStr,
      endDate: endDateStr,
      metrics: 'views,estimatedMinutesWatched',
      dimensions: 'insightTrafficSourceType',
      sort: '-views',
      maxResults: 25
    };
    
    if (videoId) {
      options.filters = `video==${videoId}`;
    }
    
    const response = YouTubeAnalytics.Reports.query(options);
    
    const sources = [];
    if (response.rows) {
      for (const row of response.rows) {
        sources.push({
          source: translateTrafficSource(row[0]),
          sourceCode: row[0],
          views: row[1] || 0,
          estimatedMinutesWatched: Math.round(row[2] || 0)
        });
      }
    }
    
    return sources;
    
  } catch (error) {
    logError('トラフィックソース取得エラー', error);
    return [];
  }
}

/**
 * 視聴者層データを取得
 * @param {Date} startDate - 開始日
 * @param {Date} endDate - 終了日
 * @returns {Object} 視聴者層データ
 */
function getAudienceDemographics(startDate, endDate) {
  const config = getConfig();
  const channelId = config.CHANNEL_ID;
  
  const startDateStr = formatDateForApi(startDate);
  const endDateStr = formatDateForApi(endDate);
  
  const demographics = {
    ageGroups: [],
    genders: [],
    countries: []
  };
  
  try {
    // 年齢・性別
    const ageGenderResponse = YouTubeAnalytics.Reports.query({
      ids: `channel==${channelId}`,
      startDate: startDateStr,
      endDate: endDateStr,
      metrics: 'viewerPercentage',
      dimensions: 'ageGroup,gender',
      sort: '-viewerPercentage'
    });
    
    if (ageGenderResponse.rows) {
      const ageMap = {};
      const genderMap = {};
      
      for (const row of ageGenderResponse.rows) {
        const ageGroup = row[0];
        const gender = row[1];
        const percentage = row[2] || 0;
        
        // 年齢別集計
        if (!ageMap[ageGroup]) ageMap[ageGroup] = 0;
        ageMap[ageGroup] += percentage;
        
        // 性別集計
        if (!genderMap[gender]) genderMap[gender] = 0;
        genderMap[gender] += percentage;
      }
      
      demographics.ageGroups = Object.entries(ageMap).map(([age, pct]) => ({
        ageGroup: translateAgeGroup(age),
        ageGroupCode: age,
        percentage: Math.round(pct * 100) / 100
      })).sort((a, b) => b.percentage - a.percentage);
      
      demographics.genders = Object.entries(genderMap).map(([gender, pct]) => ({
        gender: translateGender(gender),
        genderCode: gender,
        percentage: Math.round(pct * 100) / 100
      })).sort((a, b) => b.percentage - a.percentage);
    }
    
  } catch (error) {
    log(`年齢・性別データ取得エラー: ${error.message}`, 'WARN');
  }
  
  try {
    // 国別
    const countryResponse = YouTubeAnalytics.Reports.query({
      ids: `channel==${channelId}`,
      startDate: startDateStr,
      endDate: endDateStr,
      metrics: 'views,estimatedMinutesWatched',
      dimensions: 'country',
      sort: '-views',
      maxResults: 25
    });
    
    if (countryResponse.rows) {
      demographics.countries = countryResponse.rows.map(row => ({
        country: translateCountry(row[0]),
        countryCode: row[0],
        views: row[1] || 0,
        estimatedMinutesWatched: Math.round(row[2] || 0)
      }));
    }
    
  } catch (error) {
    log(`国別データ取得エラー: ${error.message}`, 'WARN');
  }
  
  return demographics;
}

/**
 * デバイス別のデータを取得
 * @param {Date} startDate - 開始日
 * @param {Date} endDate - 終了日
 * @returns {Array} デバイス別データ
 */
function getDeviceStats(startDate, endDate) {
  const config = getConfig();
  const channelId = config.CHANNEL_ID;
  
  const startDateStr = formatDateForApi(startDate);
  const endDateStr = formatDateForApi(endDate);
  
  try {
    const response = YouTubeAnalytics.Reports.query({
      ids: `channel==${channelId}`,
      startDate: startDateStr,
      endDate: endDateStr,
      metrics: 'views,estimatedMinutesWatched,averageViewDuration',
      dimensions: 'deviceType',
      sort: '-views'
    });
    
    const devices = [];
    if (response.rows) {
      for (const row of response.rows) {
        devices.push({
          device: translateDeviceType(row[0]),
          deviceCode: row[0],
          views: row[1] || 0,
          estimatedMinutesWatched: Math.round(row[2] || 0),
          averageViewDuration: Math.round(row[3] || 0)
        });
      }
    }
    
    return devices;
    
  } catch (error) {
    logError('デバイス別データ取得エラー', error);
    return [];
  }
}

/**
 * 日付をAPI用の形式に変換（YYYY-MM-DD）
 * @param {Date} date - 日付
 * @returns {string} YYYY-MM-DD形式
 */
function formatDateForApi(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

/**
 * チャンネルアナリティクスレスポンスをパース
 * @param {Object} response - APIレスポンス
 * @returns {Object} パースされたデータ
 */
function parseChannelAnalyticsResponse(response) {
  const dailyData = [];
  let totals = {
    views: 0,
    estimatedMinutesWatched: 0,
    subscribersGained: 0,
    subscribersLost: 0,
    likes: 0,
    comments: 0,
    shares: 0
  };
  
  if (response.rows) {
    for (const row of response.rows) {
      const dayData = {
        date: row[0],
        views: row[1] || 0,
        estimatedMinutesWatched: Math.round(row[2] || 0),
        averageViewDuration: Math.round(row[3] || 0),
        averageViewPercentage: Math.round((row[4] || 0) * 100) / 100,
        subscribersGained: row[5] || 0,
        subscribersLost: row[6] || 0,
        netSubscribers: (row[5] || 0) - (row[6] || 0),
        likes: row[7] || 0,
        comments: row[8] || 0,
        shares: row[9] || 0
      };
      
      dailyData.push(dayData);
      
      // 合計を計算
      totals.views += dayData.views;
      totals.estimatedMinutesWatched += dayData.estimatedMinutesWatched;
      totals.subscribersGained += dayData.subscribersGained;
      totals.subscribersLost += dayData.subscribersLost;
      totals.likes += dayData.likes;
      totals.comments += dayData.comments;
      totals.shares += dayData.shares;
    }
  }
  
  totals.netSubscribers = totals.subscribersGained - totals.subscribersLost;
  
  return {
    dailyData: dailyData,
    totals: totals,
    period: {
      start: response.rows && response.rows.length > 0 ? response.rows[0][0] : null,
      end: response.rows && response.rows.length > 0 ? response.rows[response.rows.length - 1][0] : null,
      days: response.rows ? response.rows.length : 0
    }
  };
}

/**
 * トラフィックソースを日本語に変換
 * @param {string} source - ソースコード
 * @returns {string} 日本語名
 */
function translateTrafficSource(source) {
  const translations = {
    'YT_SEARCH': 'YouTube検索',
    'SUGGESTED': 'おすすめ動画',
    'BROWSE': 'ブラウジング機能',
    'EXT_URL': '外部サイト',
    'YT_OTHER_PAGE': 'YouTubeその他',
    'YT_CHANNEL': 'チャンネルページ',
    'NOTIFICATION': '通知',
    'PLAYLIST': 'プレイリスト',
    'END_SCREEN': '終了画面',
    'ANNOTATION': 'アノテーション',
    'CARD': 'カード',
    'SUBSCRIBER': '登録チャンネル',
    'SHORTS': 'ショート動画',
    'HASHTAGS': 'ハッシュタグ',
    'LIVE_REDIRECT': 'ライブリダイレクト',
    'NO_LINK_EMBEDDED': '埋め込み',
    'NO_LINK_OTHER': 'その他'
  };
  
  return translations[source] || source;
}

/**
 * 年齢グループを日本語に変換
 * @param {string} ageGroup - 年齢グループコード
 * @returns {string} 日本語名
 */
function translateAgeGroup(ageGroup) {
  const translations = {
    'age13-17': '13-17歳',
    'age18-24': '18-24歳',
    'age25-34': '25-34歳',
    'age35-44': '35-44歳',
    'age45-54': '45-54歳',
    'age55-64': '55-64歳',
    'age65-': '65歳以上'
  };
  
  return translations[ageGroup] || ageGroup;
}

/**
 * 性別を日本語に変換
 * @param {string} gender - 性別コード
 * @returns {string} 日本語名
 */
function translateGender(gender) {
  const translations = {
    'male': '男性',
    'female': '女性',
    'user_specified': 'その他'
  };
  
  return translations[gender] || gender;
}

/**
 * 国コードを日本語に変換
 * @param {string} countryCode - 国コード
 * @returns {string} 国名
 */
function translateCountry(countryCode) {
  const translations = {
    'JP': '日本',
    'US': 'アメリカ',
    'IN': 'インド',
    'BR': 'ブラジル',
    'ID': 'インドネシア',
    'MX': 'メキシコ',
    'RU': 'ロシア',
    'KR': '韓国',
    'DE': 'ドイツ',
    'FR': 'フランス',
    'GB': 'イギリス',
    'CA': 'カナダ',
    'AU': 'オーストラリア',
    'TW': '台湾',
    'HK': '香港',
    'TH': 'タイ',
    'VN': 'ベトナム',
    'PH': 'フィリピン',
    'MY': 'マレーシア',
    'SG': 'シンガポール'
  };
  
  return translations[countryCode] || countryCode;
}

/**
 * デバイスタイプを日本語に変換
 * @param {string} deviceType - デバイスタイプコード
 * @returns {string} 日本語名
 */
function translateDeviceType(deviceType) {
  const translations = {
    'MOBILE': 'モバイル',
    'DESKTOP': 'パソコン',
    'TABLET': 'タブレット',
    'TV': 'テレビ',
    'GAME_CONSOLE': 'ゲーム機',
    'UNKNOWN': '不明'
  };
  
  return translations[deviceType] || deviceType;
}

/**
 * 秒数を読みやすい形式に変換（分:秒）
 * @param {number} seconds - 秒数
 * @returns {string} M:SS形式
 */
function formatViewDuration(seconds) {
  if (!seconds || seconds === 0) return '0:00';
  
  const minutes = Math.floor(seconds / 60);
  const secs = Math.floor(seconds % 60);
  
  return `${minutes}:${String(secs).padStart(2, '0')}`;
}

/**
 * 分数を時間形式に変換
 * @param {number} minutes - 分数
 * @returns {string} 読みやすい形式
 */
function formatWatchTime(minutes) {
  if (!minutes || minutes === 0) return '0分';
  
  if (minutes < 60) {
    return `${minutes}分`;
  } else if (minutes < 1440) {
    const hours = Math.floor(minutes / 60);
    const mins = minutes % 60;
    return mins > 0 ? `${hours}時間${mins}分` : `${hours}時間`;
  } else {
    const days = Math.floor(minutes / 1440);
    const hours = Math.floor((minutes % 1440) / 60);
    return hours > 0 ? `${days}日${hours}時間` : `${days}日`;
  }
}

