/**
 * 通知機能モジュール
 * メール通知・Slack通知（オプション）を提供
 */

/**
 * 週間レポートをメールで送信
 */
function sendWeeklyReport() {
  try {
    log('週間レポートを作成中...');
    
    const config = getConfig();
    const email = config.NOTIFICATION_EMAIL || Session.getActiveUser().getEmail();
    
    if (!email) {
      log('通知先メールアドレスが設定されていません', 'WARN');
      return;
    }
    
    // レポートデータを収集
    const reportData = collectWeeklyReportData();
    
    // メール本文を作成
    const subject = `📊 YouTubeチャンネル週間レポート - ${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd')}`;
    const body = formatWeeklyReportEmail(reportData);
    
    // メール送信
    GmailApp.sendEmail(email, subject, '', {
      htmlBody: body
    });
    
    log(`週間レポートを送信しました: ${email}`);
    logToSheet('週間レポート送信', '成功', `送信先: ${email}`);
    
  } catch (error) {
    logError('週間レポート送信エラー', error);
    logToSheet('週間レポート送信', '失敗', error.message);
  }
}

/**
 * 週間レポートデータを収集
 * @returns {Object} レポートデータ
 */
function collectWeeklyReportData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const videoSheet = ss.getSheetByName(SHEET_NAMES.VIDEOS);
  const channelSummarySheet = ss.getSheetByName(SHEET_NAMES.CHANNEL_SUMMARY);
  
  const data = {
    period: {
      start: new Date(Date.now() - 7 * 24 * 60 * 60 * 1000),
      end: new Date()
    },
    newVideos: [],
    topPerformers: [],
    totalViews: 0,
    totalLikes: 0,
    totalComments: 0,
    subscriberChange: 0,
    milestones: []
  };
  
  if (!videoSheet) {
    return data;
  }
  
  const videoData = videoSheet.getDataRange().getValues();
  const videos = [];
  
  // 列順序: サムネイル(0), 動画ID(1), タイトル(2), 公開日時(3), 長さ(4), 再生(5), 高評価(6), コメント(7)
  for (let i = 1; i < videoData.length; i++) {
    const row = videoData[i];
    if (!row[1]) continue; // 動画IDは2列目（インデックス1）
    
    const publishedAt = new Date(row[3]);
    const video = {
      videoId: row[1],
      title: row[2],
      publishedAt: publishedAt,
      viewCount: parseInt(row[5]) || 0,
      likeCount: parseInt(row[6]) || 0,
      commentCount: parseInt(row[7]) || 0
    };
    
    videos.push(video);
    
    // 過去7日以内に公開された動画
    if (publishedAt >= data.period.start) {
      data.newVideos.push(video);
    }
  }
  
  // 全動画の合計
  data.totalViews = videos.reduce((sum, v) => sum + v.viewCount, 0);
  data.totalLikes = videos.reduce((sum, v) => sum + v.likeCount, 0);
  data.totalComments = videos.reduce((sum, v) => sum + v.commentCount, 0);
  
  // 今週のトップパフォーマー（新規動画の中で）
  data.topPerformers = [...data.newVideos]
    .sort((a, b) => b.viewCount - a.viewCount)
    .slice(0, 5);
  
  // チャンネルサマリーから登録者変動を取得
  if (channelSummarySheet) {
    const summaryData = channelSummarySheet.getDataRange().getValues();
    for (let i = 1; i < summaryData.length; i++) {
      const row = summaryData[i];
      if (row[7]) { // 純登録者列
        data.subscriberChange += parseInt(row[7]) || 0;
      }
    }
  }
  
  // マイルストーンチェック
  data.milestones = checkMilestones(videos);
  
  return data;
}

/**
 * マイルストーンをチェック
 * @param {Array} videos - 動画配列
 * @returns {Array} マイルストーン配列
 */
function checkMilestones(videos) {
  const milestones = [];
  const thresholds = [1000, 5000, 10000, 50000, 100000, 500000, 1000000];
  
  for (const video of videos) {
    for (const threshold of thresholds) {
      // しきい値を超えた動画を検出
      if (video.viewCount >= threshold && video.viewCount < threshold * 1.1) {
        milestones.push({
          video: video,
          milestone: threshold,
          type: 'views'
        });
      }
    }
  }
  
  return milestones;
}

/**
 * 週間レポートメールをフォーマット
 * @param {Object} data - レポートデータ
 * @returns {string} HTML本文
 */
function formatWeeklyReportEmail(data) {
  const periodStr = `${Utilities.formatDate(data.period.start, 'Asia/Tokyo', 'yyyy/MM/dd')} 〜 ${Utilities.formatDate(data.period.end, 'Asia/Tokyo', 'yyyy/MM/dd')}`;
  
  let html = `
    <div style="font-family: 'Helvetica Neue', Arial, sans-serif; max-width: 600px; margin: 0 auto; padding: 20px;">
      <h1 style="color: #1a73e8; border-bottom: 2px solid #1a73e8; padding-bottom: 10px;">
        📊 YouTubeチャンネル週間レポート
      </h1>
      <p style="color: #666;">期間: ${periodStr}</p>
      
      <h2 style="color: #333;">📈 今週のサマリー</h2>
      <table style="width: 100%; border-collapse: collapse; margin-bottom: 20px;">
        <tr style="background: #f5f5f5;">
          <td style="padding: 10px; border: 1px solid #ddd;"><strong>新規動画数</strong></td>
          <td style="padding: 10px; border: 1px solid #ddd;">${data.newVideos.length}本</td>
        </tr>
        <tr>
          <td style="padding: 10px; border: 1px solid #ddd;"><strong>総再生回数</strong></td>
          <td style="padding: 10px; border: 1px solid #ddd;">${formatNumber(data.totalViews)}</td>
        </tr>
        <tr style="background: #f5f5f5;">
          <td style="padding: 10px; border: 1px solid #ddd;"><strong>総高評価数</strong></td>
          <td style="padding: 10px; border: 1px solid #ddd;">${formatNumber(data.totalLikes)}</td>
        </tr>
        <tr>
          <td style="padding: 10px; border: 1px solid #ddd;"><strong>登録者増減</strong></td>
          <td style="padding: 10px; border: 1px solid #ddd; color: ${data.subscriberChange >= 0 ? '#4caf50' : '#f44336'};">
            ${data.subscriberChange >= 0 ? '+' : ''}${formatNumber(data.subscriberChange)}
          </td>
        </tr>
      </table>
  `;
  
  // 新規動画
  if (data.newVideos.length > 0) {
    html += `
      <h2 style="color: #333;">🆕 今週の新規動画</h2>
      <ul style="padding-left: 20px;">
    `;
    for (const video of data.newVideos) {
      html += `
        <li style="margin-bottom: 10px;">
          <strong>${escapeHtml(video.title)}</strong><br>
          <span style="color: #666; font-size: 12px;">
            再生: ${formatNumber(video.viewCount)} | 高評価: ${formatNumber(video.likeCount)}
          </span>
        </li>
      `;
    }
    html += '</ul>';
  }
  
  // マイルストーン
  if (data.milestones.length > 0) {
    html += `
      <h2 style="color: #ffc107;">🎉 マイルストーン達成！</h2>
      <ul style="padding-left: 20px;">
    `;
    for (const milestone of data.milestones) {
      html += `
        <li style="margin-bottom: 10px;">
          <strong>${escapeHtml(milestone.video.title)}</strong><br>
          <span style="color: #ffc107; font-weight: bold;">
            ${formatNumber(milestone.milestone)}再生を突破！
          </span>
        </li>
      `;
    }
    html += '</ul>';
  }
  
  // トップパフォーマー
  if (data.topPerformers.length > 0) {
    html += `
      <h2 style="color: #333;">🏆 今週のトップパフォーマー</h2>
      <ol style="padding-left: 20px;">
    `;
    for (const video of data.topPerformers) {
      html += `
        <li style="margin-bottom: 10px;">
          <strong>${escapeHtml(video.title)}</strong><br>
          <span style="color: #666; font-size: 12px;">
            再生: ${formatNumber(video.viewCount)}
          </span>
        </li>
      `;
    }
    html += '</ol>';
  }
  
  html += `
      <hr style="margin: 30px 0; border: none; border-top: 1px solid #ddd;">
      <p style="color: #999; font-size: 12px; text-align: center;">
        このメールはYouTube文字起こしGASから自動送信されています。
      </p>
    </div>
  `;
  
  return html;
}

/**
 * HTMLをエスケープ
 * @param {string} text - テキスト
 * @returns {string} エスケープされたテキスト
 */
function escapeHtml(text) {
  if (!text) return '';
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

/**
 * マイルストーン達成通知を送信
 * @param {Object} video - 動画情報
 * @param {number} milestone - マイルストーン値
 */
function sendMilestoneNotification(video, milestone) {
  try {
    const config = getConfig();
    const email = config.NOTIFICATION_EMAIL || Session.getActiveUser().getEmail();
    
    if (!email) return;
    
    const subject = `🎉 マイルストーン達成！ ${formatNumber(milestone)}再生突破`;
    const body = `
      <div style="font-family: Arial, sans-serif; padding: 20px;">
        <h1 style="color: #ffc107;">🎉 おめでとうございます！</h1>
        <p><strong>${escapeHtml(video.title)}</strong></p>
        <p style="font-size: 24px; color: #1a73e8; font-weight: bold;">
          ${formatNumber(milestone)}再生を突破しました！
        </p>
        <p>現在の再生回数: ${formatNumber(video.viewCount)}</p>
      </div>
    `;
    
    GmailApp.sendEmail(email, subject, '', { htmlBody: body });
    
    log(`マイルストーン通知を送信: ${video.title} - ${milestone}再生`);
    
  } catch (error) {
    logError('マイルストーン通知送信エラー', error);
  }
}

/**
 * 異常値検出通知を送信（急激な再生数の変化）
 * @param {Object} video - 動画情報
 * @param {number} changePercent - 変化率（%）
 */
function sendAnomalyNotification(video, changePercent) {
  try {
    const config = getConfig();
    const email = config.NOTIFICATION_EMAIL || Session.getActiveUser().getEmail();
    
    if (!email) return;
    
    const isPositive = changePercent > 0;
    const emoji = isPositive ? '📈' : '📉';
    const subject = `${emoji} 再生数の急激な変化を検出`;
    const body = `
      <div style="font-family: Arial, sans-serif; padding: 20px;">
        <h1 style="color: ${isPositive ? '#4caf50' : '#f44336'};">
          ${emoji} 再生数の急激な変化を検出
        </h1>
        <p><strong>${escapeHtml(video.title)}</strong></p>
        <p style="font-size: 24px; font-weight: bold; color: ${isPositive ? '#4caf50' : '#f44336'};">
          ${changePercent > 0 ? '+' : ''}${changePercent}%
        </p>
        <p>現在の再生回数: ${formatNumber(video.viewCount)}</p>
      </div>
    `;
    
    GmailApp.sendEmail(email, subject, '', { htmlBody: body });
    
    log(`異常値通知を送信: ${video.title} - ${changePercent}%変化`);
    
  } catch (error) {
    logError('異常値通知送信エラー', error);
  }
}

/**
 * 自動更新完了通知を送信
 * @param {Object} result - 更新結果
 */
function sendUpdateCompletionNotification(result) {
  try {
    const config = getConfig();
    
    // 通知が無効なら送信しない
    if (config.SEND_UPDATE_NOTIFICATION !== 'TRUE' && config.SEND_UPDATE_NOTIFICATION !== true) {
      return;
    }
    
    const email = config.NOTIFICATION_EMAIL || Session.getActiveUser().getEmail();
    if (!email) return;
    
    const subject = `✅ YouTube自動更新完了 - ${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')}`;
    const body = `
      <div style="font-family: Arial, sans-serif; padding: 20px;">
        <h1 style="color: #4caf50;">✅ 自動更新が完了しました</h1>
        <p>更新日時: ${Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss')}</p>
        ${result ? `<p>処理時間: ${result.duration || '-'}秒</p>` : ''}
      </div>
    `;
    
    GmailApp.sendEmail(email, subject, '', { htmlBody: body });
    
  } catch (error) {
    logError('更新完了通知送信エラー', error);
  }
}

/**
 * Slack通知を送信（Webhook URL設定時のみ）
 * @param {string} message - メッセージ
 */
function sendSlackNotification(message) {
  try {
    const config = getConfig();
    const webhookUrl = config.SLACK_WEBHOOK_URL;
    
    if (!webhookUrl) {
      return; // Webhook URLが設定されていなければスキップ
    }
    
    const payload = {
      text: message,
      username: 'YouTube Analytics Bot',
      icon_emoji: ':youtube:'
    };
    
    const options = {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
    
    const response = UrlFetchApp.fetch(webhookUrl, options);
    
    if (response.getResponseCode() !== 200) {
      log(`Slack通知エラー: ${response.getContentText()}`, 'WARN');
    }
    
  } catch (error) {
    logError('Slack通知送信エラー', error);
  }
}

/**
 * テスト用: 週間レポートを送信
 */
function testSendWeeklyReport() {
  sendWeeklyReport();
  SpreadsheetApp.getUi().alert('完了', '週間レポートを送信しました', SpreadsheetApp.getUi().ButtonSet.OK);
}

