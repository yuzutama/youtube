/**
 * YouTube Data API関連モジュール
 */

/**
 * チャンネルの全動画IDを取得
 * @param {string} channelId - チャンネルID
 * @param {Date} publishedAfter - この日時以降に公開された動画のみ取得（オプション）
 * @returns {Array} 動画IDの配列
 */
function getAllVideoIds(channelId, publishedAfter = null) {
  const videoIds = [];
  let pageToken = '';
  
  log(`チャンネル ${channelId} の動画一覧を取得中...`);
  
  do {
    try {
      const options = {
        channelId: channelId,
        type: 'video',
        part: 'id',
        maxResults: 50,
        order: 'date'
      };
      
      if (pageToken) {
        options.pageToken = pageToken;
      }
      
      if (publishedAfter) {
        options.publishedAfter = publishedAfter.toISOString();
      }
      
      const response = YouTube.Search.list(options.part, options);
      
      if (response.items) {
        for (const item of response.items) {
          if (item.id && item.id.videoId) {
            videoIds.push(item.id.videoId);
          }
        }
      }
      
      pageToken = response.nextPageToken || '';
      
      // API制限対策で少し待機
      if (pageToken) {
        Utilities.sleep(100);
      }
      
    } catch (error) {
      logError('動画一覧取得エラー', error);
      throw error;
    }
    
  } while (pageToken);
  
  log(`${videoIds.length}件の動画IDを取得しました`);
  return videoIds;
}

/**
 * 動画の詳細情報を取得
 * @param {Array} videoIds - 動画IDの配列
 * @returns {Array} 動画詳細情報の配列
 */
function getVideoDetails(videoIds) {
  if (!videoIds || videoIds.length === 0) {
    return [];
  }
  
  const allDetails = [];
  
  // YouTube APIは1リクエストで最大50件まで
  const chunks = chunkArray(videoIds, 50);
  
  log(`${videoIds.length}件の動画詳細を取得中...（${chunks.length}バッチ）`);
  
  for (let i = 0; i < chunks.length; i++) {
    const chunk = chunks[i];
    
    try {
      const response = YouTube.Videos.list('snippet,statistics,contentDetails', {
        id: chunk.join(',')
      });
      
      if (response.items) {
        for (const item of response.items) {
          const detail = parseVideoDetail(item);
          allDetails.push(detail);
        }
      }
      
      logProgress(i + 1, chunks.length, '動画詳細取得');
      
      // API制限対策
      if (i < chunks.length - 1) {
        Utilities.sleep(100);
      }
      
    } catch (error) {
      logError(`動画詳細取得エラー（バッチ ${i + 1}）`, error);
      throw error;
    }
  }
  
  log(`${allDetails.length}件の動画詳細を取得完了`);
  return allDetails;
}

/**
 * 動画情報をパースして整形
 * @param {Object} item - YouTube APIレスポンスのitem
 * @returns {Object} 整形された動画情報
 */
function parseVideoDetail(item) {
  const snippet = item.snippet || {};
  const statistics = item.statistics || {};
  const contentDetails = item.contentDetails || {};
  
  // サムネイルURL（最高画質を優先）
  const thumbnails = snippet.thumbnails || {};
  const thumbnailUrl = 
    (thumbnails.maxres && thumbnails.maxres.url) ||
    (thumbnails.high && thumbnails.high.url) ||
    (thumbnails.medium && thumbnails.medium.url) ||
    (thumbnails.default && thumbnails.default.url) ||
    '';
  
  // タグの処理
  const tags = snippet.tags || [];
  const tagsString = tags.join(', ');
  
  // 動画の長さを秒数に変換
  const durationSeconds = parseDuration(contentDetails.duration);
  
  return {
    videoId: item.id,
    title: snippet.title || '',
    description: snippet.description || '',
    publishedAt: snippet.publishedAt || '',
    publishedAtFormatted: formatDate(snippet.publishedAt),
    channelId: snippet.channelId || '',
    channelTitle: snippet.channelTitle || '',
    thumbnailUrl: thumbnailUrl,
    tags: tagsString,
    categoryId: snippet.categoryId || '',
    defaultLanguage: snippet.defaultLanguage || '',
    defaultAudioLanguage: snippet.defaultAudioLanguage || '',
    duration: contentDetails.duration || '',
    durationSeconds: durationSeconds,
    durationFormatted: formatDuration(durationSeconds),
    definition: contentDetails.definition || '',
    caption: contentDetails.caption || 'false',
    licensedContent: contentDetails.licensedContent || false,
    viewCount: parseInt(statistics.viewCount || 0),
    likeCount: parseInt(statistics.likeCount || 0),
    commentCount: parseInt(statistics.commentCount || 0),
    fetchedAt: new Date().toISOString()
  };
}

/**
 * チャンネル情報を取得
 * @param {string} channelId - チャンネルID
 * @returns {Object} チャンネル情報
 */
function getChannelInfo(channelId) {
  try {
    const response = YouTube.Channels.list('snippet,statistics,contentDetails', {
      id: channelId
    });
    
    if (response.items && response.items.length > 0) {
      const channel = response.items[0];
      const snippet = channel.snippet || {};
      const statistics = channel.statistics || {};
      
      return {
        channelId: channel.id,
        title: snippet.title || '',
        description: snippet.description || '',
        customUrl: snippet.customUrl || '',
        publishedAt: snippet.publishedAt || '',
        thumbnailUrl: (snippet.thumbnails && snippet.thumbnails.high && snippet.thumbnails.high.url) || '',
        subscriberCount: parseInt(statistics.subscriberCount || 0),
        videoCount: parseInt(statistics.videoCount || 0),
        viewCount: parseInt(statistics.viewCount || 0)
      };
    }
    
    throw new Error('チャンネルが見つかりません');
    
  } catch (error) {
    logError('チャンネル情報取得エラー', error);
    throw error;
  }
}

/**
 * 動画の字幕トラック一覧を取得
 * @param {string} videoId - 動画ID
 * @returns {Array} 字幕トラック情報の配列
 */
function getCaptionTracks(videoId) {
  try {
    const response = YouTube.Captions.list('snippet', {
      videoId: videoId
    });
    
    if (response.items) {
      return response.items.map(item => ({
        id: item.id,
        language: item.snippet.language,
        name: item.snippet.name,
        trackKind: item.snippet.trackKind, // 'asr' = 自動生成
        isAutoSynced: item.snippet.isAutoSynced
      }));
    }
    
    return [];
    
  } catch (error) {
    // 字幕が無い場合などはエラーになる
    log(`字幕トラック取得失敗（${videoId}）: ${error.message}`, 'WARN');
    return [];
  }
}

/**
 * 特定の動画IDの最新統計情報のみを取得
 * @param {Array} videoIds - 動画IDの配列
 * @returns {Object} videoId -> statistics のマップ
 */
function getVideoStatistics(videoIds) {
  if (!videoIds || videoIds.length === 0) {
    return {};
  }
  
  const statsMap = {};
  const chunks = chunkArray(videoIds, 50);
  
  for (const chunk of chunks) {
    try {
      const response = YouTube.Videos.list('statistics', {
        id: chunk.join(',')
      });
      
      if (response.items) {
        for (const item of response.items) {
          const stats = item.statistics || {};
          statsMap[item.id] = {
            viewCount: parseInt(stats.viewCount || 0),
            likeCount: parseInt(stats.likeCount || 0),
            commentCount: parseInt(stats.commentCount || 0)
          };
        }
      }
      
      Utilities.sleep(100);
      
    } catch (error) {
      logError('統計情報取得エラー', error);
    }
  }
  
  return statsMap;
}

