# 再雇用制度管理システム（Microsoft 365 E1 版）提案書・構築手順書

Microsoft 365 E1 と Power Platform の標準機能だけで「再雇用制度管理」システムを構築するための資料一式（2026-10-06 作成）。

## 収録ファイル

| ファイル | 内容 |
| --- | --- |
| 再雇用制度管理_機能説明書兼提案書.pptx | 機能説明書兼提案書（25 枚）。要件対応、E1 での可否（○／△／×）、画面イメージ、権限・記録保全、制約と代替策 |
| 再雇用制度管理_構築手順書兼仕様確認出典一覧.docx | 構築手順書（51 頁）。SharePoint リスト 19 本の列定義、案件単位の権限（REST）、フロー F01〜F12、Power Apps の数式、書類テンプレート、試験、運用、出典 URL 49 件 |
| build/sources.js | 出典一覧（両資料で共通） |
| build/make_pptx.js | PPTX 生成スクリプト（pptxgenjs） |
| build/make_docx.js | DOCX 生成スクリプト（docx） |

## 作り直し方

```
node build/make_pptx.js
node build/make_docx.js
```

pptxgenjs は `Desktop\Calude\node_modules`、docx はグローバル（`%APPDATA%\npm\node_modules`）のものを参照する。DOCX の目次は Word で開いたときに更新される。

## 前提

- 利用ライセンスは E1 のみ（標準コネクタのみ・Dataverse 不使用）
- 調査基準日 2026-10-06。Microsoft Learn・厚生労働省等の記事は更新されるため、構築時に出典を再確認する
- 実施対応者は情報システム部門の確認と指示の上で行う
