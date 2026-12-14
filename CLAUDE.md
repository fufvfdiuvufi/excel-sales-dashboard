# CLAUDE.md — 開発方針

個人事業主・中小企業向け「売上・経費自動集計ツール」(Excel)。副業案件獲得用のポートフォリオとして GitHub で公開する。
**顧客にそのまま納品できる品質**を基準に判断すること。

## 絶対に守ること

1. **GitHub への公開 (remote 追加・push・リポジトリ作成) は、必ずユーザーの確認後に行う。**
2. 認証情報・個人情報・社名・メールアドレス・ローカルパスをコミットしない。コミット作者は GitHub のユーザー名と非公開用アドレス (noreply) を使う。
3. 配布する xlsx は**マクロなし**。マクロ/スクリプトが必要な機能は `tools/` に任意の追加機能として分離する。
4. データはすべて**架空**。実在しそうな社名・個人名を使わない。
5. 未実装・未検証の項目は README / `docs/テスト結果.md` に隠さず書く。テスト結果は実行した出力だけを書く。

## 構成

| パス | 役割 |
|---|---|
| `src/Build-Workbook.ps1` | xlsx を生成する入口。`dist/` に 2 ファイル出力 |
| `src/modules/*.ps1` | 共通部品とシート単位のビルド処理 (番号順に読み込み) |
| `src/New-SampleData.ps1` | 架空データの CSV を生成 (乱数シード固定) |
| `samples/` | サンプル CSV |
| `tools/csv-import/` | 任意機能: CSV 自動取込 (PowerShell) |
| `tests/Run-Tests.ps1` | 実機 Excel での自動テスト。`docs/テスト結果.md` を書き出す |
| `docs/` | 設計書・計画・マニュアル・機能一覧・紹介文 |
| `dist/` | 納品物 (生成物だが、ダウンロード用にコミットする) |

## コマンド (Windows + デスクトップ版 Excel が必要)

```powershell
powershell -ExecutionPolicy Bypass -File src/New-SampleData.ps1
powershell -ExecutionPolicy Bypass -File src/Build-Workbook.ps1
powershell -ExecutionPolicy Bypass -File tests/Run-Tests.ps1
```

## 実装ルール

- **xlsx を手で編集しない。** 必ず `src/` を直して再生成する (差分をレビュー可能に保つ)。
- 対応目標は Excel 2016 以降。`XLOOKUP` `FILTER` `SORT` `UNIQUE` `LET` `MAXIFS` `IFS` などは使わない。数式は `.Formula` で設定し、`.Formula2` (動的配列) は使わない。
- 集計は「入力シートの補助列 → `計算` シート → 表示シート」の一方向。表示シートで生データを二重集計しない。
- 入力シートの補助列は `INDEX($B:$B,ROW())` 形式で参照する。利用者が切り取り貼り付けをしても参照が壊れないため。
- 行数の上限やセル位置は `src/modules/00-Common.ps1` の `$Layout` に集約する。
- 金額が集計から黙って消えないこと。集計対象外は必ず件数を画面に出す。
- `.ps1` は **UTF-8 (BOM 付き)**。Windows PowerShell 5.1 が BOM なしの日本語を誤読するため。
- 色: ネイビー/ブルー基調。入力セル=クリーム、自動計算セル=淡いブルーグレー。
- 増減率は `+5.0%` / `-5.0%` と書く。日本の会計では ▲ がマイナスを意味するので矢印記号は使わない。

## 進め方

機能単位で「実装 → テスト → コミット」。コミット後に `PROGRESS.md` を更新する。
コミットメッセージは日本語、`feat:` `fix:` `test:` `docs:` の接頭辞を付ける。
