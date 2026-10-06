// 出典一覧（PPTX・DOCX 共通）。確認日は 2026-10-06（HTTP 200 と本文の該当箇所を確認）
const CHECKED = '2026-10-06';
const sources = [
  // ── ライセンス・上限 ──
  { id: 'S01', cat: 'ライセンス', title: 'Types of Power Automate licenses（Power Automate のライセンスの種類）', url: 'https://learn.microsoft.com/en-us/power-platform/admin/power-automate-licensing/types', note: '既定の利用（Free 相当）は標準コネクタのみ。プレミアム／カスタムコネクタ・Dataverse・マネージド環境は Premium ライセンスの権利（ms.date 2026-09-22）' },
  { id: 'S02', cat: 'ライセンス', title: 'Power Platform licensing FAQs', url: 'https://learn.microsoft.com/en-us/power-platform/admin/powerapps-flow-licensing-faq', note: 'ゲストがキャンバスアプリを使うには Power Apps ライセンスが必要。Dataverse for Teams は Teams 内専用・1 環境 2GB（ms.date 2026-08-14）' },
  { id: 'S03', cat: '上限', title: 'Requests limits and allocations（Power Platform 要求の上限）', url: 'https://learn.microsoft.com/en-us/power-platform/admin/api-request-limits-allocations', note: 'Office 365 ライセンス：正式上限 6,000 要求／ユーザー／24h、移行期間中は 10,000／フロー。インスタントフローは起動者、自動・スケジュールフローは所有者の上限を使う（ms.date 2026-09-08）' },
  { id: 'S04', cat: '上限', title: 'Limits and configuration in Power Automate', url: 'https://learn.microsoft.com/en-us/power-automate/limits-and-config', note: 'フロー 1 回の実行は最長 30 日。30 日を超えた保留中ステップはタイムアウト' },
  // ── コネクタ ──
  { id: 'S05', cat: 'コネクタ', title: 'Word Online (Business) connector', url: 'https://learn.microsoft.com/en-us/connectors/wordonlinebusiness/', note: 'Power Automate／Power Apps では Premium。「Populate a Microsoft Word template」「Convert Word Document to PDF」は E1 では使えない' },
  { id: 'S06', cat: 'コネクタ', title: 'OneDrive for Business connector', url: 'https://learn.microsoft.com/en-us/connectors/onedriveforbusiness/', note: 'Standard。「Convert file」で PDF 等へ変換（対応形式は aka.ms/onedriveconversions）。HTML→PDF の既知の問題は Graph 側の記事を参照' },
  { id: 'S07', cat: 'コネクタ', title: 'Convert to other formats（driveItem content?format=）', url: 'https://learn.microsoft.com/en-us/onedrive/developer/rest-api/api/driveitem_get_content_format', note: 'PDF への変換元形式の一覧と HTML→PDF 変換の既知の問題' },
  { id: 'S08', cat: 'コネクタ', title: 'SharePoint connector', url: 'https://learn.microsoft.com/en-us/connectors/sharepointonline/', note: 'Standard。「Send an HTTP request to SharePoint」で REST（権限の継承解除・付与、フォルダー指定の作成）を実行できる' },
  { id: 'S09', cat: 'コネクタ', title: 'Approvals connector', url: 'https://learn.microsoft.com/en-us/connectors/approvals/', note: 'Standard。承認の開始・待機・作成' },
  { id: 'S10', cat: 'コネクタ', title: 'Microsoft Teams connector', url: 'https://learn.microsoft.com/en-us/connectors/teams/', note: 'Standard。チャット／チャネル投稿、アダプティブカード' },
  { id: 'S11', cat: 'コネクタ', title: 'Office 365 Outlook connector', url: 'https://learn.microsoft.com/en-us/connectors/office365/', note: 'Standard。メール送信（共有メールボックスから送信を含む）、予定の作成' },
  { id: 'S12', cat: 'コネクタ', title: 'Excel Online (Business) connector', url: 'https://learn.microsoft.com/en-us/connectors/excelonlinebusiness/', note: 'Standard。テーブル行の取得・追加、Run script（Office Scripts）' },
  { id: 'S13', cat: 'コネクタ', title: 'Platform limits, requirements, and error messages for Office Scripts', url: 'https://learn.microsoft.com/en-us/office/dev/scripts/testing/platform-limits', note: 'Office 365 E1 は Power Automate からスクリプトを実行可（Excel 内の Power Automate 連携ボタンは無し）。Run script は 1 ユーザー 1 日 1,600 回' },
  { id: 'S14', cat: 'コネクタ', title: 'List of all Power Automate standard connectors', url: 'https://learn.microsoft.com/en-us/connectors/connector-reference/connector-reference-standard-connectors', note: '標準コネクタの一覧（設計時にこの一覧に無いものは使わない）' },
  // ── SharePoint ──
  { id: 'S15', cat: 'SharePoint', title: 'SharePoint limits（サービス記述）', url: 'https://learn.microsoft.com/en-us/office365/servicedescriptions/sharepoint-online-service-description/sharepoint-online-limits', note: 'リスト最大 3,000 万アイテム。一意の権限はリストあたりサポート上限 50,000・推奨 5,000。10 万件超のリスト／フォルダーは継承の解除不可。リスト添付 250MB' },
  { id: 'S16', cat: 'SharePoint', title: 'Set custom permissions on a list by using the REST interface', url: 'https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/set-custom-permissions-on-a-list-by-using-the-rest-interface', note: 'breakroleinheritance／roleassignments/addroleassignment の REST 呼び出し' },
  { id: 'S17', cat: 'SharePoint', title: 'Enable and configure versioning for a list or library', url: 'https://support.microsoft.com/en-us/office/enable-and-configure-versioning-for-a-list-or-library-1555d642-23ee-446a-990a-bcab618c7a37', note: 'リストのバージョン管理の有効化と保持数の設定' },
  { id: 'S18', cat: 'SharePoint', title: 'Version history limits for document library and OneDrive overview', url: 'https://learn.microsoft.com/en-us/sharepoint/document-library-version-history-limits', note: '組織・サイト・ライブラリ単位のバージョン上限（自動／手動）。上限超過分は完全削除され、ごみ箱に残らない' },
  { id: 'S19', cat: 'SharePoint', title: 'Plan version storage', url: 'https://learn.microsoft.com/en-us/sharepoint/plan-version-storage', note: 'バージョン数・期限の決め方' },
  { id: 'S20', cat: 'SharePoint', title: 'Use column formatting to customize SharePoint', url: 'https://learn.microsoft.com/en-us/sharepoint/dev/declarative-customization/column-formatting', note: 'JSON による列の書式（期限超過の色分け等）' },
  { id: 'S21', cat: 'SharePoint', title: 'External sharing overview', url: 'https://learn.microsoft.com/en-us/sharepoint/external-sharing-overview', note: '外部共有の仕組み（本システムのサイトは外部共有を無効にする）' },
  // ── Purview ──
  { id: 'S22', cat: 'Purview', title: 'Microsoft Purview service description', url: 'https://learn.microsoft.com/en-us/office365/servicedescriptions/microsoft-365-service-descriptions/microsoft-365-tenantlevel-services-licensing-guidance/microsoft-purview-service-description', note: 'Audit (Standard) は Office 365 E1 に含まれる。SharePoint を対象にした保持ポリシーの権利は E3／E5 等（E1 は Teams チャット等の場所のみ）（ms.date 2026-08-03）' },
  { id: 'S23', cat: 'Purview', title: 'Learn about auditing solutions in Microsoft Purview', url: 'https://learn.microsoft.com/en-us/purview/audit-solutions-overview', note: 'Audit (Standard) の保持は 180 日（2023-10-17 以降の記録）。1 年以上の保持・監査ログ保持ポリシーは Audit (Premium)' },
  { id: 'S24', cat: 'Purview', title: 'Search the audit log', url: 'https://learn.microsoft.com/en-us/purview/audit-search', note: '監査ログ検索と CSV エクスポート' },
  { id: 'S25', cat: 'Purview', title: 'Learn about retention for SharePoint and OneDrive', url: 'https://learn.microsoft.com/en-us/purview/retention-policies-sharepoint', note: '保持ポリシー適用時のバージョンの扱い（E1 では SharePoint 対象の保持ポリシーは使えない）' },
  // ── Power Apps ──
  { id: 'S26', cat: 'Power Apps', title: 'Understand delegation in a canvas app', url: 'https://learn.microsoft.com/en-us/power-apps/maker/canvas-apps/delegation-overview', note: '委任できない式は既定 500 件（最大 2,000 件）までしか処理しない' },
  { id: 'S27', cat: 'Power Apps', title: 'Connect to SharePoint from a canvas app', url: 'https://learn.microsoft.com/en-us/power-apps/maker/canvas-apps/connections/connection-sharepoint-online', note: 'SharePoint 接続の列型と委任の対応' },
  { id: 'S28', cat: 'Power Apps', title: 'Overview of modern controls and theming in canvas apps', url: 'https://learn.microsoft.com/en-us/power-apps/maker/canvas-apps/controls/modern-controls/overview-modern-controls', note: 'モダンコントロールとテーマ（Fluent 2 ベース）' },
  { id: 'S29', cat: 'Power Apps', title: 'Build responsive canvas apps', url: 'https://learn.microsoft.com/en-us/power-apps/maker/canvas-apps/create-responsive-layout', note: 'コンテナーによるレスポンシブ画面' },
  { id: 'S30', cat: 'Power Apps', title: 'Share a canvas app with guest users', url: 'https://learn.microsoft.com/en-us/power-apps/maker/canvas-apps/share-app-guests', note: 'ゲスト共有の前提（ゲストにも Power Apps ライセンスが必要）' },
  { id: 'S31', cat: 'Power Apps', title: 'Embed a canvas app in Teams', url: 'https://learn.microsoft.com/en-us/power-apps/maker/canvas-apps/embed-teams-app', note: 'キャンバスアプリを Teams のタブ／アプリとして追加' },
  // ── 管理 ──
  { id: 'S32', cat: '管理', title: 'Data loss prevention policies', url: 'https://learn.microsoft.com/en-us/power-platform/admin/wp-data-loss-prevention', note: 'コネクタの分類（Business／Non-business／Blocked）' },
  { id: 'S33', cat: '管理', title: 'Environments overview', url: 'https://learn.microsoft.com/en-us/power-platform/admin/environments-overview', note: '既定環境と環境の種類' },
  { id: 'S34', cat: '管理', title: 'About the Microsoft Dataverse for Teams environment', url: 'https://learn.microsoft.com/en-us/power-platform/admin/about-teams-environment', note: 'Dataverse for Teams 環境の容量と制約' },
  { id: 'S35', cat: '管理', title: 'Managed Environments licensing', url: 'https://learn.microsoft.com/en-us/power-platform/admin/managed-environment-licensing', note: 'マネージド環境はプレミアムライセンスが前提' },
  { id: 'S36', cat: '管理', title: 'Manage the Approvals app in Microsoft Teams', url: 'https://learn.microsoft.com/en-us/microsoftteams/approval-admin', note: 'Teams 承認アプリ（電子署名の承認は外部サービスの契約が別途必要）' },
  { id: 'S37', cat: '管理', title: 'Get started with approvals / Manage sequential approvals', url: 'https://learn.microsoft.com/en-us/power-automate/sequential-modern-approvals', note: '順次承認の作り方' },
  // ── 法令・制度 ──
  { id: 'L01', cat: '法令', title: '高年齢者等の雇用の安定等に関する法律（e-Gov 法令検索）', url: 'https://laws.e-gov.go.jp/law/346AC0000000068', note: '第9条 高年齢者雇用確保措置（65 歳まで）、第10条の2 高年齢者就業確保措置（70 歳まで・努力義務）' },
  { id: 'L02', cat: '法令', title: '厚生労働省「高年齢者雇用対策」', url: 'https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/koyou_roudou/koyou/koureisha/index.html', note: '継続雇用制度の対象者を労使協定で限定できる経過措置は 2025-03-31 で終了。2025-04-01 以降は希望者全員が 65 歳までの継続雇用の対象' },
  { id: 'L03', cat: '法令', title: '厚生労働省「高年齢者雇用安定法の改正～70歳までの就業機会確保～」', url: 'https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/koyou_roudou/koyou/koureisha/topics/tp120903-1_00001.html', note: '70 歳までの就業確保措置（努力義務・2021-04-01 施行）' },
  { id: 'L04', cat: '法令', title: '厚生労働省「2024年4月から労働条件明示のルールが変わります」', url: 'https://www.mhlw.go.jp/stf/newpage_32105.html', note: '就業場所・業務の変更の範囲、更新上限の有無と内容、無期転換申込機会と転換後の労働条件の明示' },
  { id: 'L05', cat: '法令', title: '有期契約労働者の無期転換サイト「労働条件明示のルール」', url: 'https://muki.mhlw.go.jp/rule.html', note: '明示事項の記載例' },
  { id: 'L06', cat: '法令', title: '厚生労働省「無期転換ルールについて」', url: 'https://www.mhlw.go.jp/stf/newpage_21917.html', note: '定年後継続雇用の高齢者は、第二種計画認定を受けると無期転換申込権が発生しない特例' },
  { id: 'L07', cat: '法令', title: '厚生労働省「同一労働同一賃金特集ページ」', url: 'https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000144972.html', note: 'パートタイム・有期雇用労働法、ガイドライン（定年後再雇用の有期労働者も対象）' },
  { id: 'L08', cat: '法令', title: 'ハローワーク「高年齢雇用継続給付の内容及び支給申請手続について」', url: 'https://www.hellowork.mhlw.go.jp/doc/kounenrei.pdf', note: '2025-04-01 以降に 60 歳に達した人の支給率は最大 10%（従来 15%）' },
  { id: 'L09', cat: '法令', title: '日本年金機構「在職老齢年金の計算方法」', url: 'https://www.nenkin.go.jp/service/jukyu/seido/roureinenkin/zaishoku/20150401-01.html', note: '令和8年4月以降の支給停止の基準額は 65 万円（令和8年度額・毎年度改定）。改正前は 51 万円' },
  { id: 'L10', cat: '法令', title: '労働基準法施行規則（e-Gov 法令検索）', url: 'https://laws.e-gov.go.jp/law/322M40000100023', note: '第5条第4項 労働者が希望した場合の電子メール等による労働条件の明示（書面で出力できるものに限る）' },
  { id: 'L11', cat: '法令', title: '労働基準法（e-Gov 法令検索）', url: 'https://laws.e-gov.go.jp/law/322AC0000000049', note: '第109条 記録の保存（5 年。附則第143条により当分の間 3 年）' },
  { id: 'L12', cat: '法令', title: '個人情報保護委員会「法令・ガイドライン等」', url: 'https://www.ppc.go.jp/personalinfo/legal/', note: '健康情報等の要配慮個人情報の取扱い' },
];
module.exports = { sources, CHECKED };
