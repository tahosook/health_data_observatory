# Health Data Observatory

Google Fit APIから体重・体脂肪率を取得し、Googleスプレッドシートで可視化・週次レビューするGoogle Apps Scriptです。

目的は数値を集め続けることではなく、健康状態の「方向」を継続的に確認できるようにすることです。

## 構成

- `Code.js`: 同期、週次判定、メール通知、Google Fit OAuth
- `appsscript.json`: Apps Script設定、OAuthスコープ、OAuth2ライブラリ
- `Dashboard`: 体重・体脂肪率のグラフを置くスプレッドシート
- `DailyMetrics`: 日次データを蓄積するシート
- `docs/`: OAuth同意画面に設定するプライバシーポリシー

### DailyMetrics

| date | weight_kg | body_fat_pct |
| --- | ---: | ---: |
| 2026-02-08 | 72.3 | 18.4 |

`date` はJST基準の `yyyy-MM-dd` です。データがないメトリクスは空欄になります。

### Dashboard

Dashboardは可視化専用です。メール添付では、シート上の1番目のグラフを体重、2番目のグラフを体脂肪率として扱います。グラフの順序を変更した場合は、通知内容と一致することを確認してください。

## 自動処理

時間主導トリガーには次の2つだけを設定します。

- 日次: `syncDailyMetricsFromFit`
- 週次: `weeklyReviewAndNotify`

日次処理はGoogle Fitの次のデータタイプを取得します。

- `com.google.weight`
- `com.google.body.fat.percentage`

現在の `BACKFILL_START_DATE` は空文字なので、直近30日分を取得します。過去分を再取得する場合は、`Code.js` の定数に開始日を設定します。

週次判定では、日付順に並べた最新14件の有効な体重測定を前半7件・後半7件に分けて平均比較します。

- 差分 `<= -0.5kg`: 改善
- 差分 `>= +0.5kg`: 悪化
- その他: 横ばい
- 有効な測定が14件未満: 判定不可

## セットアップ

### Script Properties

次の値をApps ScriptのScript Propertiesに登録します。認証情報はコードやGitに保存しません。

- `FIT_CLIENT_ID`
- `FIT_CLIENT_SECRET`
- `NOTIFY_EMAIL`

### 初回認証

1. `startGoogleFitAuthorization()` を手動実行する
2. 実行ログの認証URLをブラウザで開き、Google Fitへのアクセスを許可する
3. `syncDailyMetricsFromFit()` を手動実行する
4. `weeklyReviewAndNotify()` を手動実行してメールと添付グラフを確認する
5. 日次・週次トリガーを設定する

## トラブルシューティング

OAuthトークンが失効・取り消しされた場合は、次の順に実行します。

1. `resetGoogleFitAuthorization()`
2. `startGoogleFitAuthorization()`
3. 認証URLで再認証
4. `syncDailyMetricsFromFit()`

解決しない場合は、Googleアカウントの権限、Google Cloud ConsoleのFitness API有効化、OAuth同意画面のテストユーザー、Script Propertiesを確認します。

## 検証

Apps Script固有のSpreadsheet、Google Fit、Mail、OAuthサービスに依存するため、完全な動作確認はApps Script上で行います。

ローカルで実行できる基本チェック:

```bash
node --check Code.js
git diff --check
```

Apps Script上では、設定値未登録、OAuth未認証、DailyMetricsの欠損データ、Dashboardのグラフ不足、通知メール送信を確認します。

## プライバシーポリシー

GitHub Pages向けのプライバシーポリシーは [`docs/README.md`](docs/README.md) と [`docs/index.html`](docs/index.html) にあります。
