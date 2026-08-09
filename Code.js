/**
 * ================================
 * Entry Points (Triggers)
 * ================================
 */

const TZ = 'Asia/Tokyo';
const SHEET_DAILY = 'DailyMetrics';
const SHEET_DASHBOARD = 'Dashboard';
const DAILY_SYNC_DAYS = 30;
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

  const weightByDate =
    fetchDailyMetricMapFromFit(
      METRIC_WEIGHT,
      DAILY_SYNC_DAYS
    );
  const bodyFatByDate =
    fetchDailyMetricMapFromFit(
      METRIC_BODY_FAT,
      DAILY_SYNC_DAYS
    );

  getUnionDateKeys(weightByDate, bodyFatByDate).forEach(date => {
    const row = [
      date,
      weightByDate[date] ?? null,
      bodyFatByDate[date] ?? null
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

  const recentWeights =
    getRecentNumericValues(values, weightCol, WEEKLY_LOOKBACK_DAYS);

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
  const to = PropertiesService
    .getScriptProperties()
    .getProperty('NOTIFY_EMAIL');

  if (!to) {
    throw new Error('NOTIFY_EMAIL is not set in Script Properties');
  }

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
 */
function fetchDailyMetricMapFromFit(dataTypeName, days) {
  const service = createGoogleFitOAuthService();

  if (!service.hasAccess()) {
    throw new Error(
      'Google Fit へのアクセス権がありません。' +
      'startGoogleFitAuthorization() で再認証してください。' +
      '（トークンが失効・取り消しされた場合は resetGoogleFitAuthorization() も実行）'
    );
  }

  const now = Date.now();
  const start = now - days * 24 * 60 * 60 * 1000;

  const payload = {
    aggregateBy: [{ dataTypeName }],
    bucketByTime: { durationMillis: 24 * 60 * 60 * 1000 },
    startTimeMillis: start,
    endTimeMillis: now
  };

  const res = UrlFetchApp.fetch(
    'https://www.googleapis.com/fitness/v1/users/me/dataset:aggregate',
    {
      method: 'post',
      contentType: 'application/json',
      headers: {
        Authorization: 'Bearer ' + service.getAccessToken()
      },
      payload: JSON.stringify(payload)
    }
  );

  const json = JSON.parse(res.getContentText());
  const result = {};

  if (!json.bucket) return result;

  json.bucket.forEach(bucket => {
    bucket.dataset.forEach(ds => {
      ds.point.forEach(p => {
        const date = Utilities.formatDate(
          new Date(Number(p.endTimeNanos / 1e6)),
          TZ,
          'yyyy-MM-dd'
        );

        const value =
          p.value[0].fpVal ??
          p.value[0].intVal ??
          null;

        result[date] = value;
      });
    });
  });

  return result;
}

/**
 * Google Fit API 用の OAuth2 Service を生成する。
 */
function createGoogleFitOAuthService() {
  const props = PropertiesService.getScriptProperties();

  return OAuth2.createService('GoogleFit')
    .setAuthorizationBaseUrl('https://accounts.google.com/o/oauth2/auth')
    .setTokenUrl('https://oauth2.googleapis.com/token')
    .setClientId(props.getProperty('FIT_CLIENT_ID'))
    .setClientSecret(props.getProperty('FIT_CLIENT_SECRET'))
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
 * 末尾から指定数の数値のみ抽出する。
 */
function getRecentNumericValues(rows, colIndex, count) {
  return rows
    .slice(-count)
    .map(row => row[colIndex])
    .filter(v => typeof v === 'number');
}
