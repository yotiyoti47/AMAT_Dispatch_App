# AMAT Dispatch App（AMAT派遣アプリ）

このリポジトリは、AMAT派遣アプリ（Googleフォーム + Googleスプレッドシート + GAS + AppSheet）の仕様・運用設計を管理します。

## 仕様書（正本 / Single Source of Truth）
- 統合仕様書（暫定版）: `docs/spec.md`

## 更新ルール（運用）
- 原則: ブランチを切ってPRで `main` に反映する
  - ブランチ例: `spec/update-YYYYMMDD`、`spec/invite-codes` など
- 例外: 軽微な誤字修正・体裁調整のみ、直接コミット可

## ディレクトリ構成
- `docs/` : 仕様書・設計資料

## ステータス
- 仕様は暫定（今後頻繁に更新予定）
- 最終更新日: 2026-03-30