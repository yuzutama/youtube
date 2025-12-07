/**
 * 設定管理モジュール
 * スプレッドシートとスクリプトプロパティから設定を取得
 */

/**
 * 設定値を取得
 * @returns {Object} 設定オブジェクト
 */
function getConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = ss.getSheetByName('設定');
  
  if (!settingsSheet) {
    throw new Error('設定シートが見つかりません。「設定」シートを作成してください。');
  }
  
  const data = settingsSheet.getDataRange().getValues();
  const config = {};
  
  // 設定シートから値を読み込み（A列: キー, B列: 値）
  for (let i = 1; i < data.length; i++) {
    const key = data[i][0];
    const value = data[i][1];
    if (key) {
      config[key] = value;
    }
  }
  
  // 必須設定のチェック
  if (!config.CHANNEL_ID) {
    throw new Error('CHANNEL_IDが設定されていません。設定シートに入力してください。');
  }
  
  return config;
}

/**
 * スクリプトプロパティからAPIキーを取得
 * @returns {string} APIキー
 */
function getApiKey() {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('YOUTUBE_API_KEY');
  
  if (!apiKey) {
    throw new Error('YOUTUBE_API_KEYがスクリプトプロパティに設定されていません。');
  }
  
  return apiKey;
}

/**
 * 最終更新日時を取得
 * @returns {Date|null} 最終更新日時
 */
function getLastUpdateTime() {
  const props = PropertiesService.getScriptProperties();
  const lastUpdate = props.getProperty('LAST_UPDATE_TIME');
  
  if (lastUpdate) {
    return new Date(lastUpdate);
  }
  return null;
}

/**
 * 最終更新日時を保存
 * @param {Date} date - 更新日時
 */
function setLastUpdateTime(date) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('LAST_UPDATE_TIME', date.toISOString());
}

/**
 * 設定シートを初期化（存在しない場合のみ作成）
 */
function initializeSettingsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let settingsSheet = ss.getSheetByName('設定');
  
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet('設定');
    
    // ヘッダー行
    settingsSheet.getRange('A1:B1').setValues([['設定項目', '値']]);
    settingsSheet.getRange('A1:B1').setFontWeight('bold');
    settingsSheet.getRange('A1:B1').setBackground('#4285f4');
    settingsSheet.getRange('A1:B1').setFontColor('#ffffff');
    
    // デフォルト設定項目
    const defaultSettings = [
      ['CHANNEL_ID', ''],
      ['MAX_RESULTS_PER_PAGE', '50'],
      ['FETCH_TRANSCRIPT', 'TRUE'],
      ['TRANSCRIPT_LANGUAGE', 'ja'],
      ['ANALYTICS_DAYS', '28'],
      ['', ''],
      ['--- 自動更新設定 ---', ''],
      ['AUTO_FETCH_ANALYTICS', 'TRUE'],
      ['AUTO_UPDATE_DASHBOARD', 'TRUE'],
      ['AUTO_ANALYZE_PERFORMANCE', 'FALSE'],
      ['', ''],
      ['--- 通知設定 ---', ''],
      ['NOTIFICATION_EMAIL', ''],
      ['SEND_UPDATE_NOTIFICATION', 'FALSE'],
      ['SLACK_WEBHOOK_URL', '']
    ];
    
    settingsSheet.getRange(2, 1, defaultSettings.length, 2).setValues(defaultSettings);
    
    // 列幅調整
    settingsSheet.setColumnWidth(1, 250);
    settingsSheet.setColumnWidth(2, 400);
    
    // 説明列を追加
    settingsSheet.getRange('C1').setValue('説明');
    settingsSheet.getRange('C1').setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
    
    const descriptions = [
      'YouTubeチャンネルID（UC...で始まる）',
      'APIリクエストの1ページあたり件数',
      '文字起こしを取得するか（TRUE/FALSE）',
      '文字起こしの優先言語',
      'アナリティクス取得期間（日数）',
      '',
      '',
      'アナリティクスを自動取得するか',
      'ダッシュボードを自動更新するか',
      'パフォーマンス分析を自動更新するか',
      '',
      '',
      '通知先メールアドレス（空白の場合は実行ユーザー）',
      '更新完了時に通知を送信するか',
      'Slack Webhook URL（オプション）'
    ];
    
    settingsSheet.getRange(2, 3, descriptions.length, 1).setValues(descriptions.map(d => [d]));
    settingsSheet.setColumnWidth(3, 350);
    
    Logger.log('設定シートを作成しました。CHANNEL_IDを入力してください。');
  }
  
  return settingsSheet;
}

/**
 * デフォルト設定値
 */
const DEFAULT_CONFIG = {
  MAX_RESULTS_PER_PAGE: 50,
  FETCH_TRANSCRIPT: true,
  TRANSCRIPT_LANGUAGE: 'ja',
  ANALYTICS_DAYS: 28,
  AUTO_FETCH_ANALYTICS: true,
  AUTO_UPDATE_DASHBOARD: true,
  AUTO_ANALYZE_PERFORMANCE: false,
  SEND_UPDATE_NOTIFICATION: false
};

