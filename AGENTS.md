# AGENTS.md

このファイルは、リポジトリでCodexなどのコーディングエージェントが作業するときの最小限の運用指示です。プロジェクトの仕様・セットアップ・運用説明は [`README.md`](README.md) を正とし、ここでは重複させません。

## 作業前

- まず `README.md`、`appsscript.json`、対象ファイルを読む。
- `git status --short` と対象ファイルの差分を確認し、既存の利用者変更を保持する。
- 変更範囲を依頼内容に限定し、無関係なリファクタリングを行わない。
- Google Fitの健康データ、OAuthトークン、Script Propertiesの値をログ・コード・テストデータへ追加しない。

## 実装方針

- Apps Script V8ランタイムと既存のOAuth2ライブラリを前提にする。
- トリガーの公開エントリーポイントは `syncDailyMetricsFromFit` と `weeklyReviewAndNotify` のみとする。
- タイムゾーンは `Asia/Tokyo` を使用し、日付キーは `yyyy-MM-dd` に統一する。
- 同期処理では既存データを暗黙に削除しない。API欠損時は既存値を保持する。
- 外部APIのエラーは、アクセストークンなどの秘密情報を含めず、原因を確認できる形で扱う。
- Apps Scriptサービスを変更する場合は、必要なOAuthスコープとREADMEのセットアップ説明を確認する。

## 検証

変更後は、可能な範囲で次を実行する。

```bash
node --check Code.js
git diff --check
```

Apps Script固有の処理を変更した場合は、Apps Script上で関連する手動スモークテストも行う。テスト未実施の場合は、完了報告に理由を明記する。

## ファイルの役割

- ユーザー向け仕様・セットアップ・トラブルシューティング: `README.md`
- エージェント向け作業規約: `AGENTS.md`
- 実行ロジック: `Code.js`
- Apps Script設定: `appsscript.json`
- 公開プライバシーポリシー: `docs/`

詳細を追加する必要がある場合は、まず `docs/` に目的別の短い文書を追加し、ここにはリンクと作業上必要なルールだけを残す。AGENTS.mdを仕様書や長大な設計書にしない。
