/**
 * ユーティリティ関数モジュール
 */

/**
 * ISO 8601形式の動画長さを秒数に変換
 * @param {string} duration - PT1H2M3S形式の文字列
 * @returns {number} 秒数
 */
function parseDuration(duration) {
  if (!duration) return 0;
  
  const match = duration.match(/PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?/);
  if (!match) return 0;
  
  const hours = parseInt(match[1] || 0);
  const minutes = parseInt(match[2] || 0);
  const seconds = parseInt(match[3] || 0);
  
  return hours * 3600 + minutes * 60 + seconds;
}

/**
 * 秒数を読みやすい形式に変換
 * @param {number} seconds - 秒数
 * @returns {string} HH:MM:SS形式
 */
function formatDuration(seconds) {
  if (!seconds || seconds === 0) return '0:00';
  
  const hours = Math.floor(seconds / 3600);
  const minutes = Math.floor((seconds % 3600) / 60);
  const secs = seconds % 60;
  
  if (hours > 0) {
    return `${hours}:${String(minutes).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
  }
  return `${minutes}:${String(secs).padStart(2, '0')}`;
}

/**
 * 日付を日本時間のフォーマットに変換
 * @param {string} isoDate - ISO形式の日付文字列
 * @returns {string} YYYY/MM/DD HH:mm形式
 */
function formatDate(isoDate) {
  if (!isoDate) return '';
  
  const date = new Date(isoDate);
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  const hours = String(date.getHours()).padStart(2, '0');
  const minutes = String(date.getMinutes()).padStart(2, '0');
  
  return `${year}/${month}/${day} ${hours}:${minutes}`;
}

/**
 * 数値をカンマ区切りでフォーマット
 * @param {number} num - 数値
 * @returns {string} カンマ区切りの文字列
 */
function formatNumber(num) {
  if (num === null || num === undefined) return '0';
  return Number(num).toLocaleString('ja-JP');
}

/**
 * HTMLエンティティをデコード
 * @param {string} text - エンコードされたテキスト
 * @returns {string} デコードされたテキスト
 */
function decodeHtmlEntities(text) {
  if (!text) return '';
  
  const entities = {
    '&amp;': '&',
    '&lt;': '<',
    '&gt;': '>',
    '&quot;': '"',
    '&#39;': "'",
    '&apos;': "'",
    '&#x27;': "'",
    '&#x2F;': '/',
    '&nbsp;': ' '
  };
  
  let decoded = text;
  for (const [entity, char] of Object.entries(entities)) {
    decoded = decoded.replace(new RegExp(entity, 'g'), char);
  }
  
  // 数値参照もデコード
  decoded = decoded.replace(/&#(\d+);/g, (match, dec) => String.fromCharCode(dec));
  decoded = decoded.replace(/&#x([0-9a-fA-F]+);/g, (match, hex) => String.fromCharCode(parseInt(hex, 16)));
  
  return decoded;
}

/**
 * 配列を指定サイズのチャンクに分割
 * @param {Array} array - 分割する配列
 * @param {number} size - チャンクサイズ
 * @returns {Array} チャンク配列
 */
function chunkArray(array, size) {
  const chunks = [];
  for (let i = 0; i < array.length; i += size) {
    chunks.push(array.slice(i, i + size));
  }
  return chunks;
}

/**
 * APIリクエストのリトライ処理
 * @param {Function} fn - 実行する関数
 * @param {number} maxRetries - 最大リトライ回数
 * @param {number} delay - リトライ間隔（ミリ秒）
 * @returns {*} 関数の戻り値
 */
function retryWithBackoff(fn, maxRetries = 3, delay = 1000) {
  let lastError;
  
  for (let i = 0; i < maxRetries; i++) {
    try {
      return fn();
    } catch (error) {
      lastError = error;
      Logger.log(`リトライ ${i + 1}/${maxRetries}: ${error.message}`);
      
      if (i < maxRetries - 1) {
        Utilities.sleep(delay * Math.pow(2, i)); // 指数バックオフ
      }
    }
  }
  
  throw lastError;
}

/**
 * ログ出力（タイムスタンプ付き）
 * @param {string} message - ログメッセージ
 * @param {string} level - ログレベル（INFO, WARN, ERROR）
 */
function log(message, level = 'INFO') {
  const timestamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  Logger.log(`[${timestamp}] [${level}] ${message}`);
}

/**
 * エラーログ出力
 * @param {string} message - エラーメッセージ
 * @param {Error} error - エラーオブジェクト
 */
function logError(message, error) {
  log(`${message}: ${error.message}`, 'ERROR');
  if (error.stack) {
    Logger.log(error.stack);
  }
}

/**
 * 処理の進捗をログ出力
 * @param {number} current - 現在の処理数
 * @param {number} total - 総数
 * @param {string} label - ラベル
 */
function logProgress(current, total, label = '処理中') {
  const percentage = Math.round((current / total) * 100);
  log(`${label}: ${current}/${total} (${percentage}%)`);
}

/**
 * 安全にJSONをパース
 * @param {string} jsonString - JSON文字列
 * @param {*} defaultValue - パース失敗時のデフォルト値
 * @returns {*} パース結果
 */
function safeJsonParse(jsonString, defaultValue = null) {
  try {
    return JSON.parse(jsonString);
  } catch (e) {
    return defaultValue;
  }
}

/**
 * 配列をユニークにする
 * @param {Array} array - 配列
 * @returns {Array} ユニークな配列
 */
function uniqueArray(array) {
  return [...new Set(array)];
}

/**
 * オブジェクトの空チェック
 * @param {Object} obj - チェック対象
 * @returns {boolean} 空の場合true
 */
function isEmpty(obj) {
  if (obj === null || obj === undefined) return true;
  if (typeof obj === 'string') return obj.trim() === '';
  if (Array.isArray(obj)) return obj.length === 0;
  if (typeof obj === 'object') return Object.keys(obj).length === 0;
  return false;
}

