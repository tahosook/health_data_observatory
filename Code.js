/**
 * ================================
 * Entry Points (Triggers)
 * ================================
 * README: https://github.com/tahosook/health_data_observatory/blob/main/README.md
 */

const TZ = 'Asia/Tokyo';
const SHEET_DAILY = 'DailyMetrics';
const SHEET_DASHBOARD = 'Dashboard';
const DAILY_SYNC_DAYS = 30;
const BACKFILL_START_DATE = ''; // 空文字にすると従来通り直近 DAILY_SYNC_DAYS 日分のみ取得
//const BACKFILL_START_DATE = '2026-04-01';
// Google Fit aggregate API の1リクエストあたりの取得期間制限に対応する分割単位
const AGGREGATE_CHUNK_DAYS = 30;
const WEEKLY_LOOKBACK_DAYS = 14;
const WEEK_DAYS = 7;
const TREND_THRESHOLD_KG = 0.5;

const METRIC_WEIGHT = 'com.google.weight';
const METRIC_BODY_FAT = 'com.google.body.fat.percentage';


/**
 * 週次レビューを実行し、
 * 判定結果とグラフをメールで通知する。
 *
 * 週次トリガーから呼び出す唯一の関数。
 */
function weeklyReviewAndNotify() {
  const verdict = evaluateWeeklyTrendVerdict();
  sendWeeklyReviewEmailWithDashboardCharts(verdict);
}

/**
 * Google Fit から日次メトリクス（体重・体脂肪率）を取得し、
 * DailyMetrics シートを最新状態に同期する。
 *
 * 使う場面:
 * - 毎朝の時間主導トリガー
 * - 手動での再同期
 */
function syncDailyMetricsFromFit() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) {
    Logger.log('[syncDailyMetricsFromFit] 別の同期処理が実行中のため終了します');
    return;
  }

  try {
    syncDailyMetricsFromFitLocked();
  } finally {
    lock.releaseLock();
  }
}

function syncDailyMetricsFromFitLocked() {
  const sheet = getOrCreateDailyMetricsSheet();

  const values = sheet.getDataRange().getValues();
  const header = values.shift();
  const dateCol = getRequiredHeaderIndex(
    header,
    'date',
    SHEET_DAILY
  );

  // 既存行の date を yyyy-MM-dd に正規化して Map 化
  const rowIndexByDate =
    buildRowIndexByDateKey(values, dateCol);

  // 取得開始日を解決する
  // BACKFILL_START_DATE が設定されていれば 4/1 から全量取得、
  // 未設定なら従来通り直近 DAILY_SYNC_DAYS 日分のみ取得
  const startDate =
    resolveSyncStartDate(values, dateCol);

  Logger.log(
    `[syncDailyMetricsFromFit] 取得対象: ${startDate} 〜 ${Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')}`
  );

  const weightByDate =
    fetchDailyMetricMapFromFit(
      METRIC_WEIGHT,
      startDate
    );
  const bodyFatByDate =
    fetchDailyMetricMapFromFit(
      METRIC_BODY_FAT,
      startDate
    );

  getUnionDateKeys(weightByDate, bodyFatByDate).sort().forEach(date => {
    const existingRow = getExistingRowByDate(
      values,
      dateCol,
      date
    );
    const row = [
      date,
      hasOwnProperty(weightByDate, date)
        ? weightByDate[date]
        : existingRow
          ? existingRow[1]
          : null,
      hasOwnProperty(bodyFatByDate, date)
        ? bodyFatByDate[date]
        : existingRow
          ? existingRow[2]
          : null
    ];

    if (rowIndexByDate[date]) {
      // 既存行を上書き
      sheet
        .getRange(rowIndexByDate[date], 1, 1, row.length)
        .setValues([row]);
    } else {
      // 新規日付のみ追加
      sheet.appendRow(row);
    }
  });
}


/**
 * ================================
 * Weekly Evaluation Logic
 * ================================
 */

/**
 * 直近2週間の体重データを使って、
 * 週次の傾向を「改善 / 横ばい / 悪化」で判定する。
 */
function evaluateWeeklyTrendVerdict() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(SHEET_DAILY);

  if (!sheet) return `判定不可（${SHEET_DAILY} が存在しない）`;

  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return '判定不可（データ不足）';

  const header = values.shift();
  const weightCol = header.indexOf('weight_kg');

  if (weightCol === -1) {
    return '判定不可（weight_kg 列なし）';
  }

  const dateCol = header.indexOf('date');
  if (dateCol === -1) {
    return '判定不可（date 列なし）';
  }

  const recentWeights = getRecentWeightRecords(
    values,
    dateCol,
    weightCol,
    WEEKLY_LOOKBACK_DAYS
  );

  if (recentWeights.length < WEEKLY_LOOKBACK_DAYS) {
    return `判定不可（${WEEKLY_LOOKBACK_DAYS}日分未満）`;
  }

  const prevWeekAvg =
    calculateAverage(recentWeights.slice(0, WEEK_DAYS));
  const thisWeekAvg =
    calculateAverage(recentWeights.slice(WEEK_DAYS));

  const diff = thisWeekAvg - prevWeekAvg;

  if (diff <= -TREND_THRESHOLD_KG) return '改善';
  if (diff >= TREND_THRESHOLD_KG) return '悪化';
  return '横ばい';
}


/**
 * ================================
 * Notification (Mail)
 * ================================
 */

/**
 * 週次レビュー結果と Dashboard のグラフを
 * メールで通知する。
 */
function sendWeeklyReviewEmailWithDashboardCharts(verdict) {
  const to = getRequiredScriptProperty('NOTIFY_EMAIL');

  const dashboardUrl = getDashboardUrl();

  const subject = `【健康・週次レビュー】${verdict}`;

  const body =
`今週の健康レビュー結果です。

判定：${verdict}

▼ Dashboard（1分で確認）
${dashboardUrl}

・添付グラフ
  1) 体重（7日移動平均）
  2) 体脂肪率`;

  const chartImages =
    exportDashboardChartsAsImages([0, 1]);

  MailApp.sendEmail({
    to,
    subject,
    body,
    attachments: chartImages
  });
}


/**
 * ================================
 * Dashboard Helpers
 * ================================
 */

/**
 * Dashboard シート上のグラフを
 * PNG 画像として取得する。
 */
function exportDashboardChartsAsImages(indices) {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(SHEET_DASHBOARD);

  if (!sheet) {
    throw new Error('Dashboard sheet not found');
  }

  const charts = sheet.getCharts();

  if (charts.length < 2) {
    throw new Error(
      `Dashboard に必要なグラフがありません（必要: 2個、実際: ${charts.length}個）`
    );
  }

  return indices.map(index =>
    charts[index]
      .getAs('image/png')
      .setName(`dashboard_chart_${index + 1}.png`)
  );
}

/**
 * Dashboard シートへの直接リンクを返す。
 */
function getDashboardUrl() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_DASHBOARD);

  if (!sheet) {
    throw new Error('Dashboard sheet not found');
  }

  return `${ss.getUrl()}#gid=${sheet.getSheetId()}`;
}


/**
 * ================================
 * Google Fit Integration
 * ================================
 */

/**
 * DailyMetrics シートを取得する。
 * 存在しない場合は新規作成する。
 */
function getOrCreateDailyMetricsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_DAILY);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DAILY);
    sheet.appendRow(['date', 'weight_kg', 'body_fat_pct']);
  }

  return sheet;
}

/**
 * Google Fit から指定した Body 系データを
 * 日次単位で取得し、date -> value の Map に変換する。
 *
 * Google Fit の aggregate API は 1 リクエストあたりの
 * 取得期間に制限があるため、AGGREGATE_CHUNK_DAYS 日ごとに
 * 分割してリクエストし、結果を 1 つの Map にまとめる。
 */
function fetchDailyMetricMapFromFit(dataTypeName, startDate) {
  const service = createGoogleFitOAuthService();

  if (!service.hasAccess()) {
    throw new Error(
      'Google Fit へのアクセス権がありません。' +
      'startGoogleFitAuthorization() で再認証してください。' +
      '（トークンが失効・取り消しされた場合は resetGoogleFitAuthorization() も実行）'
    );
  }

  const now = Date.now();
  // startDate は 'yyyy-MM-dd'（Asia/Tokyo）で受け取る
  const chunkStartMillis =
    new Date(startDate + 'T00:00:00+09:00').getTime();
  const chunkSizeMillis =
    AGGREGATE_CHUNK_DAYS * 24 * 60 * 60 * 1000;

  const result = {};

  for (
    let start = chunkStartMillis;
    start < now;
    start += chunkSizeMillis
  ) {
    const end = Math.min(start + chunkSizeMillis, now);

    const payload = {
      aggregateBy: [{ dataTypeName }],
      bucketByTime: { durationMillis: 24 * 60 * 60 * 1000 },
      startTimeMillis: start,
      endTimeMillis: end
    };

    const res = UrlFetchApp.fetch(
      'https://www.googleapis.com/fitness/v1/users/me/dataset:aggregate',
      {
        method: 'post',
        contentType: 'application/json',
        headers: {
          Authorization: 'Bearer ' + service.getAccessToken()
        },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      }
    );

    const responseCode = res.getResponseCode();
    const responseText = res.getContentText();
    if (responseCode < 200 || responseCode >= 300) {
      throw new Error(
        `Google Fit API error (${responseCode}): ${responseText.slice(0, 1000)}`
      );
    }

    const json = JSON.parse(responseText);

    if (!json.bucket) continue;

    json.bucket.forEach(bucket => {
      bucket.dataset.forEach(ds => {
        ds.point.forEach(p => {
          if (!p.value || !p.value[0]) return;

          const date = Utilities.formatDate(
            new Date(Number(p.endTimeNanos / 1e6)),
            TZ,
            'yyyy-MM-dd'
          );

          const value =
            p.value[0].fpVal ??
            p.value[0].intVal ??
            null;

          if (isFiniteNumber(value)) {
            // 同一日付は最後に返された有効値を採用する。
            result[date] = value;
          }
        });
      });
    });
  }

  return result;
}

/**
 * Google Fit API 用の OAuth2 Service を生成する。
 */
function createGoogleFitOAuthService() {
  return OAuth2.createService('GoogleFit')
    .setAuthorizationBaseUrl('https://accounts.google.com/o/oauth2/auth')
    .setTokenUrl('https://oauth2.googleapis.com/token')
    .setClientId(getRequiredScriptProperty('FIT_CLIENT_ID'))
    .setClientSecret(getRequiredScriptProperty('FIT_CLIENT_SECRET'))
    .setCallbackFunction('handleGoogleFitAuthCallback')
    .setPropertyStore(PropertiesService.getUserProperties())
    .setScope('https://www.googleapis.com/auth/fitness.body.read')
    .setParam('access_type', 'offline')
    .setParam('prompt', 'consent');
}

/**
 * Google OAuth 認可後のコールバック。
 * 初回セットアップ時のみ使用される。
 */
function handleGoogleFitAuthCallback(request) {
  const service = createGoogleFitOAuthService();
  const authorized = service.handleCallback(request);
  return HtmlService.createHtmlOutput(
    authorized ? 'Success' : 'Denied'
  );
}

/**
 * Google Fit への初回認証を開始する。
 */
function startGoogleFitAuthorization() {
  const service = createGoogleFitOAuthService();
  if (!service.hasAccess()) {
    Logger.log(service.getAuthorizationUrl());
  } else {
    Logger.log('Already authorized');
  }
}


/**
 * ================================
 * Utilities
 * ================================
 */

/**
 * 数値配列の平均を計算する。
 */
function calculateAverage(values) {
  return values.reduce((sum, v) => sum + v, 0) / values.length;
}

function getRequiredScriptProperty(name) {
  const value = PropertiesService
    .getScriptProperties()
    .getProperty(name);

  if (!value) {
    throw new Error(`${name} is not set in Script Properties`);
  }

  return value;
}

/**
 * ================================
 * Internal Helpers
 * ================================
 */

/**
 * Google Fit の OAuth トークンと認可状態をリセットする。
 * トークンが失効・取り消しされた場合に再認証するために使用する。
 */
function resetGoogleFitAuthorization() {
  const service = createGoogleFitOAuthService();
  service.reset();
  Logger.log('OAuth token has been reset. Run startGoogleFitAuthorization() to re-authorize.');
}

/**
 * 指定したヘッダの列インデックスを取得する。
 * 存在しない場合は例外を投げる。
 */
function getRequiredHeaderIndex(header, name, sheetName) {
  const index = header.indexOf(name);
  if (index === -1) {
    throw new Error(`${sheetName} に ${name} 列が存在しない`);
  }
  return index;
}

/**
 * 日付セル値を yyyy-MM-dd のキーに正規化する。
 */
function normalizeDateToKey(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, TZ, 'yyyy-MM-dd');
  }
  return String(value);
}

/**
 * 同期の取得開始日を解決する。
 *
 * BACKFILL_START_DATE が設定されている場合:
 *  - シートが空の場合は BACKFILL_START_DATE を返す
 *  - 既存データがある場合は「シート最古日付」と「BACKFILL_START_DATE」の
 *    小さい方（より過去）を返し、欠落を確実に埋める
 *
 * BACKFILL_START_DATE が未設定（null / 空文字）の場合:
 *  - 従来通り直近 DAILY_SYNC_DAYS 日分の開始日を返す
 */
function resolveSyncStartDate(values, dateCol) {
  if (BACKFILL_START_DATE) {
    const dates = values
      .map(row => normalizeDateToKey(row[dateCol]))
      .filter(Boolean)
      .sort();

    if (dates.length === 0) {
      return BACKFILL_START_DATE;
    }

    return dates[0] < BACKFILL_START_DATE
      ? dates[0]
      : BACKFILL_START_DATE;
  }

  const startMillis =
    Date.now() - DAILY_SYNC_DAYS * 24 * 60 * 60 * 1000;
  return Utilities.formatDate(
    new Date(startMillis),
    TZ,
    'yyyy-MM-dd'
  );
}

/**
 * date 列の値から、行番号(1-indexed)のMapを作る。
 */
function buildRowIndexByDateKey(values, dateCol) {
  const rowIndexByDate = Object.create(null);
  values.forEach((row, i) => {
    const cellDate = row[dateCol];
    if (!cellDate) return;
    rowIndexByDate[normalizeDateToKey(cellDate)] = i + 2; // header + 1, 1-indexed
  });
  return rowIndexByDate;
}

function getExistingRowByDate(values, dateCol, date) {
  for (let i = values.length - 1; i >= 0; i--) {
    if (normalizeDateToKey(values[i][dateCol]) === date) {
      return values[i];
    }
  }
  return null;
}

function hasOwnProperty(object, key) {
  return Object.prototype.hasOwnProperty.call(object, key);
}

function isFiniteNumber(value) {
  return typeof value === 'number' && isFinite(value);
}

/**
 * 複数の date -> value Map から date の集合を返す。
 */
function getUnionDateKeys() {
  const dates = new Set();
  for (let i = 0; i < arguments.length; i++) {
    Object.keys(arguments[i] || {}).forEach(d => dates.add(d));
  }
  return Array.from(dates);
}

/**
 * 日付順に並べた有効な体重測定から、最新の指定件数を抽出する。
 */
function getRecentWeightRecords(rows, dateCol, weightCol, count) {
  const recordByDate = Object.create(null);

  rows.forEach(row => {
    const date = normalizeDateToKey(row[dateCol]);
    const weight = row[weightCol];
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !isFiniteNumber(weight)) {
      return;
    }

    recordByDate[date] = { date, weight };
  });

  return Object.keys(recordByDate)
    .sort()
    .map(date => recordByDate[date].weight)
    .slice(-count);
}
