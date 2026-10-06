// 再雇用制度管理システム 構築手順書兼仕様確認出典一覧（DOCX）生成
const path = require('path');
const fs = require('fs');
const D = require(path.join(process.env.APPDATA, 'npm/node_modules/docx'));
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType,
  HeadingLevel, TableOfContents, TableLayoutType, Header, Footer, PageNumber, TabStopType, BorderStyle, LevelFormat, ExternalHyperlink, PageBreak } = D;
const { sources, CHECKED } = require('./sources');

const OUT = path.join(__dirname, '..', '再雇用制度管理_構築手順書兼仕様確認出典一覧.docx');
const CW = 9638; // A4 縦・左右 20mm の本文幅（DXA）
const FONT = { ascii: 'Yu Gothic', eastAsia: 'Yu Gothic', hAnsi: 'Yu Gothic' };
const MONO = { ascii: 'Consolas', eastAsia: 'Yu Gothic', hAnsi: 'Consolas' };
const NAVY = '14365D', NAVY2 = '1F4E79', GRAY = '5B6573';

// ───── 部品 ─────
const body = [];
let listSeq = 0;
const numConfigs = [];
function runs(t, o = {}) {
  // **太字** を簡易に解釈
  const parts = String(t).split(/(\*\*[^*]+\*\*)/);
  return parts.filter((x) => x !== '').map((x) => x.startsWith('**') ? new TextRun(Object.assign({ text: x.slice(2, -2), bold: true, font: FONT }, o)) : new TextRun(Object.assign({ text: x, font: FONT }, o)));
}
const H1 = (t) => body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: runs(t) }));
const H2 = (t) => body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: runs(t), keepNext: true }));
const H3 = (t) => body.push(new Paragraph({ heading: HeadingLevel.HEADING_3, children: runs(t), keepNext: true }));
const P = (t, o = {}) => body.push(new Paragraph({ spacing: { after: 100, line: 300 }, children: runs(t, o) }));
function UL(items) {
  items.forEach((it) => {
    const sub = Array.isArray(it);
    (sub ? it : [it]).forEach((x) => body.push(new Paragraph({ numbering: { reference: 'bul', level: sub ? 1 : 0 }, spacing: { after: 60, line: 290 }, children: runs(x) })));
  });
}
function OL(items) {
  const ref = 'ol' + (++listSeq);
  numConfigs.push({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 440, hanging: 340 } } } },
    { level: 1, format: LevelFormat.LOWER_LETTER, text: '%2)', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 880, hanging: 340 } } } }] });
  items.forEach((it) => {
    if (Array.isArray(it)) it.forEach((x) => body.push(new Paragraph({ numbering: { reference: ref, level: 1 }, spacing: { after: 50, line: 290 }, children: runs(x) })));
    else body.push(new Paragraph({ numbering: { reference: ref, level: 0 }, spacing: { after: 60, line: 290 }, children: runs(it) }));
  });
}
function CODE(text) {
  // 空白の無い長い行（URI 等）は枠からはみ出すため、/ , ( の直後で折り返し「↩」を付ける
  const MAX = 88;
  let wrapped = false;
  const lines = [];
  String(text).replace(/\n$/, '').split('\n').forEach((l) => {
    let rest = l;
    const vw = (t) => [...t].reduce((a, ch) => a + (ch.charCodeAt(0) > 0xff ? 2 : 1), 0);
    while (vw(rest) > MAX) {
      // 表示幅 MAX に収まる最大の文字位置
      let lim = 0, acc = 0;
      for (const ch of rest) { acc += ch.charCodeAt(0) > 0xff ? 2 : 1; if (acc > MAX) break; lim++; }
      let cut = -1;
      for (let i = lim; i > lim / 2; i--) if ('/,( 、。'.includes(rest[i - 1])) { cut = i; break; }
      if (cut < 0) cut = lim;
      lines.push(rest.slice(0, cut) + ' ↩'); rest = '    ' + rest.slice(cut); wrapped = true;
    }
    lines.push(rest);
  });
  if (wrapped) lines.push('（↩ の行は折り返して表示している。入力時は前の行に続けて 1 行で入力する）');
  const cell = new TableCell({
    width: { size: CW, type: WidthType.DXA }, shading: { fill: 'F3F5F8', type: ShadingType.CLEAR, color: 'auto' },
    margins: { top: 80, bottom: 80, left: 140, right: 140 },
    children: lines.map((l) => new Paragraph({ spacing: { after: 0, line: 250 }, children: [new TextRun({ text: l || ' ', font: MONO, size: 17 })] })),
  });
  body.push(new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [CW], rows: [new TableRow({ children: [cell] })],
    borders: { top: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, bottom: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, left: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, right: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }, insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' } } }));
  body.push(new Paragraph({ spacing: { after: 60 }, children: [] }));
}
function NOTE(title, text, color = 'B26A00', fill = 'FCF0DC') {
  const cell = new TableCell({
    width: { size: CW, type: WidthType.DXA }, shading: { fill, type: ShadingType.CLEAR, color: 'auto' },
    margins: { top: 80, bottom: 80, left: 160, right: 140 },
    borders: { left: { style: BorderStyle.SINGLE, size: 24, color }, top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }, bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }, right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' } },
    children: [new Paragraph({ spacing: { after: 40 }, children: runs(title, { bold: true, color }) })].concat(
      (Array.isArray(text) ? text : [text]).map((t) => new Paragraph({ spacing: { after: 30, line: 280 }, children: runs(t, { size: 20 }) }))),
  });
  body.push(new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [CW], rows: [new TableRow({ children: [cell] })] }));
  body.push(new Paragraph({ spacing: { after: 80 }, children: [] }));
}
function cellPara(v, o) {
  if (v && typeof v === 'object' && v.link) return [new Paragraph({ spacing: { after: 0 }, children: [new ExternalHyperlink({ link: v.link, children: [new TextRun({ text: v.text || v.link, style: 'Hyperlink', font: FONT, size: o.size })] })] })];
  return String(v).split('\n').map((l) => new Paragraph({ spacing: { after: 0, line: 260 }, children: runs(l, { size: o.size, bold: o.bold, color: o.color }) }));
}
function TABLE(rows, widths, opt = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const ws = widths.map((w) => Math.round(w * CW / total));
  ws[ws.length - 1] += CW - ws.reduce((a, b) => a + b, 0);
  const size = opt.size || 18;
  const trs = rows.map((r, ri) => new TableRow({
    tableHeader: ri === 0, cantSplit: true,
    children: r.map((c, ci) => new TableCell({
      width: { size: ws[ci], type: WidthType.DXA },
      shading: ri === 0 ? { fill: NAVY2, type: ShadingType.CLEAR, color: 'auto' } : (ri % 2 === 0 ? { fill: 'F7F9FB', type: ShadingType.CLEAR, color: 'auto' } : undefined),
      margins: { top: 40, bottom: 40, left: 80, right: 80 },
      children: cellPara(c, ri === 0 ? { size, bold: true, color: 'FFFFFF' } : { size }),
    })),
  }));
  body.push(new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: ws, rows: trs, layout: TableLayoutType.FIXED,
    borders: { top: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, bottom: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, left: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, right: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' }, insideVertical: { style: BorderStyle.SINGLE, size: 4, color: 'C9D1DB' } } }));
  body.push(new Paragraph({ spacing: { after: 80 }, children: [] }));
}
const SRC = (ids) => P('出典：' + ids, { size: 17, color: GRAY });

// ───────────────────────── 本文 ─────────────────────────
// 目次
// 第1章
H1('第1章　本書の概要');
H2('1.1　目的');
P('本書は、Microsoft 365 E1 と Power Platform の標準機能だけで「再雇用制度管理システム」を構築するための手順書である。あわせて、設計の前提とした仕様（ライセンスで使える範囲・上限値・法令の改正内容）を確認した出典 URL を第15章にまとめる。機能の全体像と判断の背景は、別冊「機能説明書兼提案書（PowerPoint）」を参照する。');
NOTE('実施についての宣言', '本書は判断材料と作業手順の提供を目的とし、実施を前提としない。実施対応者は情報システム部門の確認と指示の上で行う。', NAVY2, 'EEF2F7');
H2('1.2　対象読者');
UL(['構築を担当する情報システム部門の担当者（SharePoint・Power Apps・Power Automate の作成権限を持つ人）', '運用を担う人事部の管理者（マスタ・文面・期限日数の保守を行う人）']);
H2('1.3　前提条件');
TABLE([
  ['項目', '前提'],
  ['ライセンス', '全利用者・サービスアカウントとも Office 365 E1（Microsoft 365 E1）。追加購入なし'],
  ['使うサービス', 'SharePoint、Exchange Online（共有メールボックス）、Teams、Power Apps／Power Automate（標準コネクタのみ）、Microsoft Forms、Purview 監査（Standard）'],
  ['データの置き場', 'SharePoint のリストとライブラリ（Dataverse は使わない）'],
  ['応募者', '定年到達予定の在籍社員（社内アカウントでサインインできる人）。退職済みの社外の人は第11章の Forms 受付で扱う'],
  ['利用端末', 'ブラウザー（Office デスクトップアプリは E1 に含まれない）、Teams、Power Apps モバイル'],
  ['調査基準日', CHECKED],
], [2, 7]);
H2('1.4　判定の表記');
TABLE([['表記', '意味'], ['○ 可', 'E1 の標準機能でそのまま実現できる'], ['△ 代替で可', 'E1 の範囲で別の方式に置き換えて実現する（制約を明記）'], ['× 不可', 'E1 では実現できない（必要なライセンス・サービスを明記）']], [1.5, 7.5]);
H2('1.5　本書の構成');
TABLE([
  ['章', '内容'],
  ['第2章', '事前確認と準備（ライセンス・環境・DLP・アカウント・決めておく値）'],
  ['第3章', '全体構成と命名規則'],
  ['第4章', 'SharePoint サイトとリスト・ライブラリの構築（列定義の全量）'],
  ['第5章', 'マスタの初期データ'],
  ['第6章', '権限の設定（サイト・リスト・案件単位）'],
  ['第7章', 'Power Automate フロー F01〜F12 の構築'],
  ['第8章', 'Power Apps 応募ポータルの構築'],
  ['第9章', 'Power Apps 管理コンソール（人事用・受入部署用）の構築'],
  ['第10章', '書類テンプレート（HTML→PDF）の作成'],
  ['第11章', '社外（退職済み）応募者の受付（Microsoft Forms）'],
  ['第12章', '試験'],
  ['第13章', '運用'],
  ['第14章', '仕様確認の結果（E1 での可否と根拠）'],
  ['第15章', '出典 URL 一覧'],
], [1.2, 7.8]);

// 第2章
H1('第2章　事前確認と準備');
H2('2.1　ライセンスの確認');
OL(['Microsoft 365 管理センター（admin.microsoft.com）で［課金情報］→［お使いの製品］を開き、Office 365 E1 を選ぶ。',
  '［アプリ］（サービスプラン）の一覧で、次が有効になっていることを確認する：SharePoint（Plan 1）、Exchange Online（Plan 1）、Microsoft Teams、Power Apps for Office 365、Power Automate for Office 365、Microsoft Forms。',
  'サービスアカウント（2.4）にも E1 を割り当てる。']);
NOTE('ライセンスで使える範囲の要点', ['Power Apps／Power Automate は標準コネクタのみ。プレミアム・カスタムコネクタ、Dataverse、マネージド環境、AI Builder は使えない（S01・S02・S35）。', 'フローの要求数は正式上限 6,000／ユーザー／24 時間（移行期間中は 10,000／フロー）（S03）。']);
H2('2.2　環境');
UL(['本番は Power Platform の**既定の環境**に作る（E1 だけでは容量を伴う環境を追加できない見込みのため）（S33）。',
  '作成・試験は、Power Platform 管理者が用意する**開発者環境**で行い、確認後に既定の環境へ同じ手順で作り直す（または非ソリューションのフローを「パッケージ（.zip）」でエクスポート→インポート）。',
  '既定の環境に Dataverse が無い場合、ソリューションは使えない。本書の手順はソリューションを使わない前提で書いている。']);
H2('2.3　データ損失防止（DLP）ポリシー');
P('Power Platform 管理センター（admin.powerplatform.microsoft.com）の［セキュリティ］→［データとプライバシー］→［データ ポリシー］で、既定の環境を対象に次のとおり分類する（S32）。');
TABLE([['分類', 'コネクタ'],
  ['Business（業務）', 'SharePoint、Office 365 Outlook、Office 365 Users、Microsoft Teams、Approvals（承認）、OneDrive for Business、Excel Online (Business)、Microsoft Forms、Notifications'],
  ['Blocked（ブロック）', '個人用のメール・ストレージ・SNS 系など、業務データの持ち出しにつながるもの（ブロック可能なものに限る）'],
  ['Non-business（非業務）', 'その他（既定）'],
], [2, 7]);
H2('2.4　アカウントとメールボックス');
TABLE([['名前（例）', '種類', '用途'],
  ['svc-reemploy01@貴社ドメイン', 'ユーザー（E1・MFA 必須）', 'フローの所有者・SharePoint への書き込み・権限設定。パスワードと MFA は情報システム部門が管理'],
  ['svc-reemploy02@貴社ドメイン', 'ユーザー（E1・MFA 必須）', '定期実行のフロー（F08・F11・F12）を持たせ、要求数を分散'],
  ['reemploy-hr@貴社ドメイン', '共有メールボックス', '通知・催促メールの差出人（返信の受け口）。svc-reemploy01／02 に「送信者」権限を付与'],
], [3, 2.5, 5]);
H2('2.5　Microsoft Entra のセキュリティグループ');
TABLE([['グループ名（例）', 'メンバー', '用途'],
  ['SG-RE-HR-Admin', '人事部の制度管理者', 'マスタ・設定の編集、全案件の閲覧'],
  ['SG-RE-HR-Staff', '人事部の担当者', '全案件の閲覧、担当案件の処理'],
  ['SG-RE-Audit', '内部監査など', '閲覧のみ（必要時）'],
  ['SG-RE-Applicants', '定年到達予定者（毎月 F11 で更新）または全社員', '応募ポータルの共有先'],
], [2.5, 3, 4]);
P('受入部署の審査者は案件ごとに異なるため、グループではなく案件単位の権限（第6章）で扱う。');
H2('2.6　構築前に決めておく値');
TABLE([['項目', '既定値（例）', '決める人'],
  ['定年年齢・継続雇用の上限年齢', '60 歳・65 歳（65 歳超は就業確保措置の方針による）', '人事部'],
  ['契約期間と更新', '1 年・更新あり・65 歳到達の月末まで', '人事部'],
  ['段階ごとの期限（営業日）', '審査 5／人事確認 5／覚書確認 5／書類発行 3／受領確認 5', '人事部'],
  ['合意の締切', '契約開始日の 20 営業日前', '人事部'],
  ['第二種計画認定の有無', '認定済み／未認定', '人事部（労務）'],
  ['書類の様式', '5 種（第10章）', '人事部・法務'],
  ['記録の保存期間', '契約終了後 5 年以上', '人事部・法務・情報システム部門'],
  ['拠点・部署の一覧', '人事システムから出力', '人事部'],
], [3, 4.5, 2]);

// 第3章
H1('第3章　全体構成と命名規則');
H2('3.1　コンポーネント一覧');
TABLE([['区分', '名前', '内容'],
  ['SharePoint サイト', '再雇用制度管理（/sites/reemploy）', 'データの置き場。外部共有は無効'],
  ['リスト', 'RE_Cases ほか 19 本', '第4章'],
  ['ライブラリ', 'RE_Docs／RE_DocTemplates／RE_Exports', '発行書類・テンプレート・出力ファイル'],
  ['Power Apps', 'RE 応募ポータル', '申請・汎用確認・再雇用確認（覚書）・書類・チャット'],
  ['Power Apps', 'RE 管理コンソール', '人事用（一覧→詳細）・受入部署用・項目表示設定'],
  ['Power Automate', 'RE-F01〜RE-F12', '第7章'],
  ['共有メールボックス', 'reemploy-hr', '通知の差出人'],
], [2, 3.5, 4]);
H2('3.2　命名規則');
UL(['リスト・ライブラリ・列は**英数字の名前で作成**し、作成後に表示名を日本語に変える。日本語のまま作ると内部名が「_x0030_…」のような符号になり、フローの式で扱いにくくなる。',
  'フローは「RE-F01_申請受付」のように番号＋日本語名。',
  'Power Apps のコントロールは種類の接頭辞（btn・lbl・txt・drp・dp・gal・cnt）＋意味。',
  '案件番号は「RE-西暦4桁-連番4桁」（例：RE-2026-0153）。']);
H2('3.3　データのつながり');
P('すべてのリストは案件番号（列 CaseNo、RE_Cases では Title）でつながる。労働条件は（CaseNo, Ver）で一意。');
CODE(`RE_Cases (1) ─┬─ (n) RE_Reviews            審査記録
              ├─ (n) RE_Terms              労働条件（版）
              │        └─ (n) RE_ComplianceChecks  版ごとのチェック結果
              ├─ (n) RE_NegotiationLog     交渉履歴（追記のみ）
              ├─ (1) RE_Sensitive          機微情報（別権限）
              ├─ (n) RE_Answers            確認回答
              ├─ (n) RE_Messages           メッセージ（案件フォルダー）
              ├─ (n) RE_Docs               発行書類（案件フォルダー）
              └─ (n) RE_ActivityLog        操作ログ`);

// 第4章
H1('第4章　SharePoint サイトとリスト・ライブラリの構築');
H2('4.1　サイトの作成');
OL(['SharePoint のスタートページで［＋サイトの作成］→［コミュニケーション サイト］→［空白］を選ぶ（Microsoft 365 グループを作らないため、メンバーの自動追加が起きない）。',
  'サイト名「再雇用制度管理」、アドレス「reemploy」、言語「日本語」で作成する。',
  'サイトの所有者に情報システム部門の担当者と svc-reemploy01 を追加する。',
  'SharePoint 管理センター→［サイト］→［アクティブなサイト］→ 対象サイト →［設定］→［外部ファイル共有］を「組織内のユーザーのみ」にする（S21）。']);
H2('4.2　権限レベル「追加と閲覧のみ」の作成');
OL(['［設定（歯車）］→［サイトのアクセス許可］→［詳細なアクセス許可の設定］→［権限レベル］を開く。',
  '「閲覧」を開き、下部の［権限レベルのコピー］を押す。',
  '名前「追加と閲覧のみ」とし、リストの権限で［アイテムの追加］にチェックを追加する。［アイテムの編集］［アイテムの削除］［バージョンの削除］にはチェックしない。',
  '保存する。交渉履歴・操作ログ・確認回答など「追記専用」のリストで、必要な人に付与する。']);
H2('4.3　SharePoint グループ');
TABLE([['グループ', 'メンバー', 'サイトでの権限'], ['再雇用_人事管理者', 'SG-RE-HR-Admin', '編集（マスタのリストのみ。案件系は第6章で個別に設定）'], ['再雇用_人事担当', 'SG-RE-HR-Staff', '閲覧'], ['再雇用_監査', 'SG-RE-Audit', '閲覧'], ['所有者', '情報システム部門・svc-reemploy01／02', 'フル コントロール']], [2.5, 3, 4]);
NOTE('削除権限の扱い', 'SharePoint 対象の保持ポリシーは E1 では使えない（S22）。記録を守るため、所有者以外の誰にも削除権限（編集・フル コントロール）を案件系リストで与えない。', 'B03A2E', 'F8E3E0');
H2('4.4　リスト作成の共通手順');
OL(['サイトの［＋新規］→［リスト］→［空白のリスト］で、英数字の名前（例：RE_Cases）で作成する。',
  '4.5 の列定義どおりに列を追加する。列は英数字の名前で作り、作成後に［列の設定］→［編集］で表示名を日本語に変える。',
  '［リストの設定］→［バージョン設定］で「アイテムの編集時にバージョンを作成する」を［はい］にし、保持数の上限は設けない（または十分大きな値）（S17）。',
  '［リストの設定］→［詳細設定］で、添付ファイルを［無効］（RE_Messages のみ「フォルダー」を［はい］）、機微なリストは「このリストのアイテムを検索結果に表示する」を［いいえ］にする。',
  '［リストの設定］→［インデックス付きの列］で、絞り込みに使う列（CaseNo、StatusCode、ApplicantEmail、DeptReviewerEmail、CurrentDue など）にインデックスを付ける（5,000 件を超えても絞り込めるようにする）。',
  'タイトル列を使わないリストは、タイトル列を［必須ではない］にして表示名を用途に合わせて変える。']);
H2('4.5　リストの列定義');
const LISTS = [
  ['RE_Cases', '応募（案件）', [
    ['Title', '案件番号', '1 行テキスト', 'RE-2026-0153。F01 が採番'],
    ['ApplicantEmail', '応募者メール', '1 行テキスト', '小文字で保存（索引）'],
    ['ApplicantName', '応募者氏名', '1 行テキスト', ''],
    ['EmployeeNo', '社員番号', '1 行テキスト', ''],
    ['OrgUnit', '現所属', '1 行テキスト', ''],
    ['WorkSite', '現拠点', '1 行テキスト', '拠点マスタの値'],
    ['BirthDate', '生年月日', '日付', ''],
    ['RetirementDate', '定年到達日', '日付', 'F11 の取込値で照合'],
    ['WorkStyle', '希望勤務形態', '1 行テキスト', '選択肢マスタの値'],
    ['DaysPerWeek', '希望勤務日数（週）', '数値', '1〜5'],
    ['HoursPerDay', '希望勤務時間（日）', '数値', '小数 1 桁'],
    ['DesiredLocation', '希望勤務地', '1 行テキスト', ''],
    ['DesiredJob', '希望業務', '1 行テキスト', ''],
    ['DesiredStart', '希望開始日', '日付', ''],
    ['SelfPR', '自己 PR', '複数行テキスト（書式なし）', '400 字以内'],
    ['ContactPhone', '連絡先電話', '1 行テキスト', ''],
    ['Status', 'ステータス', '1 行テキスト', '表示名（申請受付 等）'],
    ['StatusCode', 'ステータスコード', '数値', '10〜99（索引）'],
    ['HostDept', '受入部署', '1 行テキスト', ''],
    ['DeptReviewerEmail', '受入審査者メール', '1 行テキスト', '索引'],
    ['HrOwnerEmail', '人事担当メール', '1 行テキスト', '索引'],
    ['DueReview／DueHrCheck／DueOffer／DueDocs／DueReceipt', '各段階の期限', '日付', 'F01 が設定、段階ごとに再計算'],
    ['DueOverall', '合意の締切', '日付', '契約開始日の 20 営業日前'],
    ['CurrentDue', '現在の期限', '日付', '催促の判定に使う（索引）'],
    ['CurrentTermsVer', '現在の条件版', '数値', ''],
    ['SubmittedAt', '申請日時', '日付と時刻', ''],
    ['ClosedAt', '終了日時', '日付と時刻', ''],
    ['CloseReason', '終了理由', '複数行テキスト', '取下げ・不成立の理由'],
    ['Channel', '受付経路', '1 行テキスト', 'アプリ／Forms'],
    ['PermApplied', '権限設定済み', 'はい/いいえ', 'F01 が設定'],
  ]],
  ['RE_Sensitive', '機微情報', [
    ['Title', '案件番号', '1 行テキスト', ''],
    ['HealthNote', '健康面の配慮事項', '複数行テキスト', '要配慮個人情報'],
    ['FamilyNote', '家庭の事情（介護等）', '複数行テキスト', ''],
    ['Accommodation', '必要な配慮', '複数行テキスト', ''],
  ]],
  ['RE_Reviews', '審査記録', [
    ['Title', '案件番号', '1 行テキスト', ''],
    ['ReviewerEmail', '審査者', '1 行テキスト', ''],
    ['Decision', '判定', '1 行テキスト', '受入可／条件付きで受入可／受入不可'],
    ['AssignDept', '配置予定部署', '1 行テキスト', ''],
    ['JobDescription', '予定業務', '複数行テキスト', ''],
    ['ConditionDraft', '勤務条件の案', '複数行テキスト', ''],
    ['SalaryDraft', '賃金の目安（案）', '数値', ''],
    ['ReviewComment', '評価コメント', '複数行テキスト', '受入不可の場合は必須'],
    ['IsCurrent', '有効', 'はい/いいえ', '置き換えられたら「いいえ」'],
    ['DecidedAt', '判定日時', '日付と時刻', ''],
  ]],
  ['RE_Terms', '労働条件（版）', [
    ['Title', '案件番号', '1 行テキスト', ''],
    ['Ver', '版', '数値', '1 から連番'],
    ['TermState', '状態', '1 行テキスト', '案／提示中／合意／失効'],
    ['ContractStart／ContractEnd', '契約期間', '日付', ''],
    ['RenewalType', '更新の有無', '1 行テキスト', '自動更新／更新する場合があり得る／更新しない'],
    ['RenewalCap', '更新上限', '1 行テキスト', '例：通算 5 年まで（65 歳到達の月末）'],
    ['PlaceInitial／PlaceScope', '就業場所（雇入れ直後／変更の範囲）', '複数行テキスト', '2024 年 4 月改正の明示事項'],
    ['JobInitial／JobScope', '業務（雇入れ直後／変更の範囲）', '複数行テキスト', '同上'],
    ['DaysPerWeek／HoursPerDay', '勤務日数・時間', '数値', ''],
    ['WorkDays／Holidays', '勤務日・休日', '1 行テキスト', ''],
    ['WageType／WageAmount', '賃金の種類・額', 'テキスト／数値', '月給・日給・時給'],
    ['Allowances／Bonus', '手当・賞与', '複数行テキスト', ''],
    ['MukiTokurei', '無期転換の特例', 'はい/いいえ', '第二種計画認定に基づく'],
    ['SameDutyAsBefore', '定年前と職務・責任が同じ', 'はい/いいえ', 'C08'],
    ['PreRetireWage', '定年前の賃金（月額）', '数値', 'C08 の比較に使う（人事が入力）'],
    ['WageGapReason', '待遇差の理由', '複数行テキスト', 'C08 で必須になる場合あり'],
    ['PensionExplained／BenefitExplained', '年金・給付の説明済み', 'はい/いいえ', 'C10'],
    ['EDeliveryConsent', '電子交付の希望', 'はい/いいえ', 'C11'],
    ['PresentedAt／AgreedAt', '提示日時・合意日時', '日付と時刻', ''],
    ['AgreedBy', '合意者', '1 行テキスト', 'サインインしたアカウント'],
    ['ChangeReason', '変更理由', '複数行テキスト', '版 2 以降は必須'],
  ]],
  ['RE_ComplianceChecks', '法令・規程確認', [
    ['Title', '案件番号', '1 行テキスト', ''], ['Ver', '条件の版', '数値', ''], ['RuleId', '規則 ID', '1 行テキスト', 'C01〜C12'],
    ['Result', '結果', '1 行テキスト', 'OK／要確認／NG'], ['Detail', '判定内容', '複数行テキスト', ''],
    ['HrJudgement', '人事の判断', '1 行テキスト', '確認済み／是正済み／例外承認'], ['HrReason', '判断理由', '複数行テキスト', ''], ['CheckedAt', '判定日時', '日付と時刻', ''],
  ]],
  ['RE_NegotiationLog', '交渉履歴（追記のみ）', [
    ['Title', '案件番号', '1 行テキスト', ''], ['FromVer／ToVer', '版（前／後）', '数値', ''], ['Kind', '種別', '1 行テキスト', '申出／回答／変更／合意／取下げ'],
    ['ActorEmail', '行為者', '1 行テキスト', ''], ['Body', '内容', '複数行テキスト', ''], ['ChangedFields', '変更項目', '複数行テキスト', 'JSON（項目・前・後）'], ['LoggedAt', '記録日時', '日付と時刻', ''],
  ]],
  ['RE_Messages', 'メッセージ（案件フォルダー）', [
    ['Title', '案件番号', '1 行テキスト', 'フォルダー名も案件番号'], ['SenderEmail', '送信者', '1 行テキスト', ''], ['SenderName', '送信者名', '1 行テキスト', ''], ['Body', '本文', '複数行テキスト', '2,000 字以内'], ['SentAt', '送信日時', '日付と時刻', ''],
  ]],
  ['RE_Questions', '確認質問', [
    ['Title', '質問 ID', '1 行テキスト', 'Q-2027-05 等'], ['QText', '質問文', '複数行テキスト', ''], ['QType', '種類', '1 行テキスト', '選択／自由記述／日付／はい・いいえ'], ['Choices', '選択肢', '複数行テキスト', '「;」区切り'],
    ['Required', '必須', 'はい/いいえ', ''], ['Stage', '対象段階', '数値', 'StatusCode'], ['Audience', '対象', '1 行テキスト', '応募者／受入部署'], ['SortOrder', '並び順', '数値', ''], ['Active', '有効', 'はい/いいえ', ''],
  ]],
  ['RE_Answers', '確認回答（追記のみ）', [
    ['Title', '案件番号', '1 行テキスト', ''], ['QuestionId', '質問 ID', '1 行テキスト', ''], ['Answer', '回答', '複数行テキスト', ''], ['AnsweredBy', '回答者', '1 行テキスト', ''], ['AnsweredAt', '回答日時', '日付と時刻', ''],
  ]],
  ['RE_FieldPolicy', '項目表示設定', [
    ['Title', '画面', '1 行テキスト', '申請／確認／審査／人事'], ['FieldKey', '項目キー', '1 行テキスト', 'WorkStyle 等'], ['TargetType', '対象の種類', '1 行テキスト', '既定／ロール／個人'],
    ['Target', '対象', '1 行テキスト', 'ロール名またはメール'], ['Priority', '優先度', '数値', '既定 1／ロール 2／個人 3'], ['IsVisible', '表示', 'はい/いいえ', ''], ['IsEditable', '編集', 'はい/いいえ', ''],
    ['IsRequired', '必須', 'はい/いいえ', ''], ['MaxLen', '最大文字数', '数値', ''], ['LabelOverride', '表示名の上書き', '1 行テキスト', ''], ['SortOrder', '並び順', '数値', ''],
  ]],
  ['RE_DeadlineRules', '期限ルール', [
    ['Title', '段階コード', '1 行テキスト', '20／25／30／40／45／50／60'], ['StageName', '段階名', '1 行テキスト', ''], ['BizDays', '営業日数', '数値', ''], ['RemindBefore', '事前催促（営業日前）', '数値', '1'], ['EscalateAfter', '上長エスカレーション（超過営業日）', '数値', '2'],
  ]],
  ['RE_Holidays', '祝日・休業日', [['Title', '名称', '1 行テキスト', ''], ['HDate', '日付', '日付', 'yyyy-MM-dd で比較']]],
  ['RE_Rules', 'チェック規則', [
    ['Title', '規則 ID', '1 行テキスト', 'C01〜C12、V01〜（入力チェック）'], ['RuleName', '名前', '1 行テキスト', ''], ['NumMin／NumMax', '下限／上限', '数値', ''], ['TextValue', '値', '複数行テキスト', ''],
    ['ValidFrom／ValidTo', '適用期間', '日付', '年度改定に使う'], ['Severity', '重さ', '1 行テキスト', 'NG／要確認'], ['Message', '表示文', '複数行テキスト', ''],
  ]],
  ['RE_MinWage', '最低賃金', [['Title', '都道府県', '1 行テキスト', ''], ['HourlyYen', '時間額（円）', '数値', ''], ['EffectiveFrom', '発効日', '日付', '毎年 10 月頃に更新']]],
  ['RE_Templates', '通知文面', [['Title', '文面 ID', '1 行テキスト', 'T-REMIND-BEFORE 等'], ['Subject', '件名', '1 行テキスト', '{{案件番号}} 等の差込み可'], ['BodyHtml', '本文', '複数行テキスト（書式なし）', 'HTML'], ['Purpose', '用途', '1 行テキスト', '']]],
  ['RE_ActivityLog', '操作ログ（追記のみ）', [
    ['Title', '案件番号', '1 行テキスト', ''], ['ListName', 'リスト', '1 行テキスト', ''], ['ItemId', 'アイテム ID', '数値', ''], ['Action', '操作', '1 行テキスト', '作成／更新／権限／通知／発行'],
    ['FieldName', '項目', '1 行テキスト', ''], ['OldValue／NewValue', '変更前／後', '複数行テキスト', ''], ['Actor', '操作者', '1 行テキスト', 'アプリ利用者のメール'], ['RunId', 'フロー実行 ID', '1 行テキスト', 'workflow()?[\'run\']?[\'name\']'],
  ]],
  ['RE_Roles', 'ロール割当', [['Title', 'メール', '1 行テキスト', '小文字'], ['RoleName', 'ロール', '1 行テキスト', '人事管理者／人事担当'], ['Dept', '部署', '1 行テキスト', '']]],
  ['RE_Masters', '選択肢マスタ', [['Title', '区分', '1 行テキスト', '勤務形態／勤務地／業務／拠点'], ['ItemValue', '値', '1 行テキスト', ''], ['SortOrder', '並び順', '数値', ''], ['Active', '有効', 'はい/いいえ', '']]],
  ['RE_Settings', '設定', [['Title', 'キー', '1 行テキスト', 'TokureiNintei、SharedMailbox、PortalUrl、ConsoleUrl、OverallLeadDays 等'], ['SettingValue', '値', '複数行テキスト', '']]],
];
LISTS.forEach(([name, disp, cols], i) => {
  H3(`4.5.${i + 1}　${name}（${disp}）`);
  TABLE([['内部名', '表示名', '種類', '備考']].concat(cols), [3, 2.6, 2, 3.2], { size: 17 });
});
H2('4.6　ライブラリ');
TABLE([['内部名', '表示名', '設定'],
  ['RE_Docs', '発行書類', '案件ごとのフォルダー（F01 が作成し権限を設定）。バージョン管理：メジャー バージョン。チェックアウト不要'],
  ['RE_DocTemplates', '書類テンプレート', 'HTML テンプレート 5 種（第10章）。編集は人事管理者のみ'],
  ['RE_Exports', '出力', 'F11・F12 の出力先。閲覧は人事管理者のみ'],
], [2.2, 2, 5.5]);
H2('4.7　一覧の見やすさ（列の書式）');
P('SharePoint の一覧で直接確認する人事管理者向けに、RE_Cases の CurrentDue 列へ次の列の書式（JSON）を設定すると、期限超過を赤、2 日以内を黄で表示できる（S20）。');
CODE(`{
  "$schema": "https://developer.microsoft.com/json-schemas/sp/v2/column-formatting.schema.json",
  "elmType": "div",
  "txtContent": "@currentField.displayValue",
  "style": {
    "color": "=if(@currentField == '', '', if(@currentField < @now, '#B03A2E', if(@currentField <= @now + 172800000, '#B26A00', '')))",
    "font-weight": "=if(@currentField != '' && @currentField < @now, '600', '400')"
  }
}`);

// 第5章
H1('第5章　マスタの初期データ');
H2('5.1　期限ルール（RE_DeadlineRules）');
TABLE([['段階コード', '段階名', '営業日数', '事前催促', 'エスカレーション'],
  ['20', '受入部署審査', '5', '1', '2'], ['25', '差戻し（応募者の修正）', '5', '1', '2'], ['30', '人事確認（法令・規程）', '5', '1', '2'],
  ['40', '条件提示（覚書の確認）', '5', '1', '2'], ['45', '再交渉', '5', '1', '2'], ['50', '書類発行', '3', '1', '1'], ['60', '受領確認', '5', '1', '2']], [1.5, 3.5, 1.5, 1.5, 2]);
H2('5.2　チェック規則（RE_Rules）');
TABLE([['規則 ID', '名前', '判定内容（F04／F02 の実装）', '重さ'],
  ['V01', '必須項目', 'RE_FieldPolicy の IsRequired=はい の項目が空でない', 'NG'],
  ['V02', '勤務日数の範囲', 'DaysPerWeek が NumMin〜NumMax（1〜5）', 'NG'],
  ['V03', '勤務時間の範囲', 'HoursPerDay が NumMin〜NumMax（例 4〜8）', 'NG'],
  ['V04', '開始日の整合', 'DesiredStart ＞ RetirementDate', 'NG'],
  ['V05', '重複応募', '同じ ApplicantEmail で StatusCode＜90 の案件が無い', 'NG'],
  ['C01', '継続雇用の対象', '受入不可のまま不成立にする場合、解雇・退職事由の該当確認（HrReason）が入力済み', 'NG'],
  ['C02', '70 歳までの就業確保', '契約終了日が 65 歳到達日より後なら、方針確認（RE_Answers の該当質問）が回答済み', '要確認'],
  ['C03', '契約期間・更新上限', 'ContractStart・ContractEnd・RenewalType が入力済み。更新ありなら RenewalCap も', 'NG'],
  ['C04', '変更の範囲', 'PlaceInitial・PlaceScope・JobInitial・JobScope がすべて入力済み', 'NG'],
  ['C05', '無期転換の特例', 'RE_Settings の TokureiNintei と MukiTokurei が一致', 'NG'],
  ['C06', '最低賃金', '時給換算額 ≧ RE_MinWage（勤務地の都道府県）', 'NG'],
  ['C07', '社会保険・雇用保険', '週の所定時間 = DaysPerWeek×HoursPerDay が NumMin（例 20）以上なら「加入」と表示', '要確認'],
  ['C08', '同一労働同一賃金', 'SameDutyAsBefore=はい かつ 賃金が定年前より低い場合、WageGapReason が入力済み', 'NG'],
  ['C09', '社内規程の範囲', '嘱託規程の上下限（TextValue に JSON で保持）の範囲内', 'NG'],
  ['C10', '年金・給付の説明', 'PensionExplained・BenefitExplained が はい', '要確認'],
  ['C11', '電子での明示', '電子で書類を渡す場合 EDeliveryConsent が はい', 'NG'],
  ['C12', '健康情報の扱い', '健康情報が RE_Cases の自由入力欄に書かれていない（キーワード検知）', '要確認'],
], [1.1, 2.2, 6, 1]);
NOTE('金額・基準値は毎年度見直す', ['在職老齢年金の支給停止の基準額は令和8年度 65 万円で、毎年度改定される（L09）。高年齢雇用継続給付は 2025-04-01 以降に 60 歳に達した人は最大 10%（L08）。説明用の文面（RE_Templates）とあわせて更新する。', '社会保険の適用基準・最低賃金も改定がある。RE_Rules と RE_MinWage の ValidFrom で切り替える。']);
H2('5.3　通知文面（RE_Templates）の例');
TABLE([['文面 ID', '用途', '件名'],
  ['T-ACCEPT', '受付完了（応募者）', '【再雇用】応募を受け付けました（{{案件番号}}）'],
  ['T-REVIEW-REQ', '審査依頼（受入部署）', '【再雇用】審査のお願い（{{案件番号}}・期限 {{期限}}）'],
  ['T-REMIND-BEFORE', '期限前日', '【再雇用】明日が期限です（{{案件番号}}）'],
  ['T-REMIND-TODAY', '期限当日', '【再雇用】本日が期限です（{{案件番号}}）'],
  ['T-REMIND-OVER', '期限超過', '【再雇用】期限を過ぎています（{{案件番号}}・{{超過日数}} 営業日）'],
  ['T-OFFER', '条件提示（応募者）', '【再雇用】労働条件をご確認ください（{{案件番号}}）'],
  ['T-DOCS', '書類発行（応募者）', '【再雇用】書類を発行しました（{{案件番号}}）'],
  ['T-MSG', 'メッセージ着信', '【再雇用】新しいメッセージがあります（{{案件番号}}）'],
], [2.2, 2.5, 5.5]);
P('本文の例（T-REMIND-TODAY）：');
CODE(`<p>{{宛名}} 様</p>
<p>再雇用の手続き（案件番号 {{案件番号}}）で、<b>{{段階名}}</b> の期限が本日（{{期限}}）です。</p>
<p>次のリンクから内容をご確認ください。<br><a href="{{画面URL}}">{{画面URL}}</a></p>
<p>ご不明点は画面内のメッセージ、または本メールへの返信でお知らせください。</p>
<p>人事部 再雇用窓口</p>`);
H2('5.4　項目表示設定（RE_FieldPolicy）の初期値');
TABLE([['画面', '項目キー', '対象の種類', '対象', '優先度', '表示', '編集', '必須'],
  ['申請', 'WorkStyle', '既定', '—', '1', 'はい', 'はい', 'はい'],
  ['申請', 'DesiredLocation', '既定', '—', '1', 'はい', 'はい', 'はい'],
  ['申請', 'DesiredStart', '既定', '—', '1', 'はい', 'はい', 'はい'],
  ['申請', 'ContactPhone', '既定', '—', '1', 'はい', 'はい', 'はい'],
  ['申請', 'DesiredJob', '既定', '—', '1', 'はい', 'はい', 'いいえ'],
  ['申請', 'SelfPR', '既定', '—', '1', 'はい', 'はい', 'いいえ'],
  ['審査', 'HealthNote', 'ロール', '受入審査者', '2', 'いいえ', 'いいえ', 'いいえ'],
  ['審査', 'SalaryDraft', 'ロール', '受入審査者', '2', 'はい', 'はい', 'はい'],
  ['人事', 'HealthNote', '個人', '（産業保健担当のメール）', '3', 'はい', 'いいえ', 'いいえ'],
], [1, 1.8, 1.2, 2.2, 0.8, 0.8, 0.8, 0.8], { size: 17 });
H2('5.5　確認質問（RE_Questions）の例');
TABLE([['質問 ID', '質問文', '種類', '選択肢', '必須', '対象段階'],
  ['Q-01', '通勤手段を選んでください', '選択', '電車・バス;自家用車;徒歩・自転車;その他', 'はい', '10'],
  ['Q-02', '健康面で配慮を希望する事項はありますか', 'はい・いいえ', '', 'はい', '10'],
  ['Q-03', '在職老齢年金・高年齢雇用継続給付の説明を受けましたか', 'はい・いいえ', '', 'はい', '40'],
  ['Q-04', '労働条件通知書を電子（PDF）で受け取ることを希望しますか', 'はい・いいえ', '', 'はい', '40'],
  ['Q-05', '65 歳以降の就業の希望（参考）', '自由記述', '', 'いいえ', '40'],
], [1, 4, 1.3, 2.6, 0.7, 1]);

// 第6章
H1('第6章　権限の設定');
H2('6.1　リスト単位の権限');
P('［リストの設定］→［このリストに対する権限］→［権限の継承を中止］を押し、次の表のとおり設定する（サイトからの継承は使わない）。');
TABLE([['リスト', '再雇用_人事管理者', '再雇用_人事担当', '応募者・受入審査者', 'サービスアカウント'],
  ['RE_Cases／RE_Reviews／RE_Terms／RE_ComplianceChecks', '閲覧', '閲覧', '付与しない（案件単位で F01 が付与）', 'フル コントロール'],
  ['RE_Sensitive', '閲覧', '付与しない（担当案件のみ F01 が付与）', '付与しない（本人分のみ F01 が付与）', 'フル コントロール'],
  ['RE_NegotiationLog／RE_Answers／RE_ActivityLog', '閲覧', '閲覧', '付与しない（案件単位）', 'フル コントロール'],
  ['RE_Messages', '付与しない（案件フォルダー単位）', '付与しない', '付与しない', 'フル コントロール'],
  ['マスタ系（FieldPolicy・Rules・Templates・DeadlineRules・Holidays・MinWage・Masters・Questions・Settings）', '編集', '閲覧', '閲覧（アプリが読むため。Settings のみ付与しない）', 'フル コントロール'],
  ['RE_Roles', '編集', '閲覧', '閲覧', 'フル コントロール'],
  ['RE_Docs（ライブラリ）', '閲覧', '閲覧', '付与しない（案件フォルダー単位）', 'フル コントロール'],
], [3.2, 1.6, 1.8, 2.4, 1.4], { size: 17 });
NOTE('利用者に書き込み権限を与えない理由', '登録・更新はすべてフロー（サービスアカウントの接続）が行う。利用者は閲覧だけなので、SharePoint の画面や他のツールから記録を書き換えることができず、変更はすべてフローの実行履歴と操作ログに残る。', NAVY2, 'EEF2F7');
H2('6.2　案件単位の権限（F01 が実行する REST）');
P('SharePoint コネクタの「SharePoint に HTTP 要求を送信します」（標準）で次を順に実行する（S08・S16）。サイトのアドレスは https://貴社テナント.sharepoint.com/sites/reemploy。');
H3('6.2.1　ユーザーの ID を得る');
CODE(`方法: POST
URI: _api/web/ensureuser
ヘッダー: Accept = application/json;odata=nometadata
         Content-Type = application/json;odata=nometadata
本文: { "logonName": "i:0#.f|membership|@{variables('ApplicantEmail')}" }
→ 応答の body('…')?['Id'] を PrincipalId として使う`);
H3('6.2.2　アイテムの権限の継承を止める');
CODE(`方法: POST
URI: _api/web/lists/getbytitle('RE_Cases')/items(@{variables('ItemId')})/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)
ヘッダー: Accept = application/json;odata=nometadata`);
H3('6.2.3　権限を付与する');
CODE(`方法: POST
URI: _api/web/lists/getbytitle('RE_Cases')/items(@{variables('ItemId')})/roleassignments/addroleassignment(principalid=@{variables('PrincipalId')},roledefid=@{variables('RoleRead')})`);
P('roledefid は権限レベルの ID。テナントで次を一度実行して確認し、RE_Settings（RoleRead・RoleAddRead 等）に保存しておく。');
CODE(`方法: GET
URI: _api/web/roledefinitions?$select=Id,Name
→ 例：閲覧 1073741826、投稿 1073741827、編集 1073741830、フル コントロール 1073741829（既定値。カスタムの「追加と閲覧のみ」は別の ID）`);
P('継承を止めると、リスト単位の人事グループの権限も外れるため、同じ要求で SharePoint グループ（再雇用_人事管理者・再雇用_人事担当）とサービスアカウントにも付け直す。グループの ID は _api/web/sitegroups/getbyname(\'再雇用_人事担当\')?$select=Id で得る。');
H3('6.2.4　案件ごとに付与する権限');
TABLE([['対象', 'RE_Cases／RE_Terms／RE_Reviews 等', 'RE_Sensitive', 'RE_Messages（フォルダー）', 'RE_Docs（フォルダー）'],
  ['応募者', '閲覧（RE_Reviews は付与しない）', '閲覧（本人分）', '閲覧', '閲覧'],
  ['受入審査者', '閲覧（RE_Terms は提示後に付与）', '付与しない', '閲覧', '付与しない'],
  ['人事担当（案件の担当者）', '閲覧', '閲覧', '閲覧', '閲覧'],
  ['再雇用_人事管理者／人事担当グループ', '閲覧', '人事管理者のみ閲覧', '人事管理者のみ閲覧', '閲覧'],
  ['サービスアカウント', 'フル コントロール', 'フル コントロール', 'フル コントロール', 'フル コントロール'],
], [2.4, 2.4, 1.6, 1.8, 1.6], { size: 17 });
H3('6.2.5　メッセージ用フォルダーの作成（リスト）');
P('RE_Messages の［詳細設定］で「新しいフォルダー コマンドを使用可能にする」を［はい］にした上で、F01 が案件番号の名前でフォルダーを作る。');
CODE(`方法: POST
URI: _api/web/lists/getbytitle('RE_Messages')/AddValidateUpdateItemUsingPath
ヘッダー: Accept = application/json;odata=nometadata
         Content-Type = application/json;odata=nometadata
本文:
{
  "listItemCreateInfo": {
    "FolderPath": { "DecodedUrl": "/sites/reemploy/Lists/RE_Messages" },
    "UnderlyingObjectType": 1
  },
  "formValues": [ { "FieldName": "Title", "FieldValue": "@{variables('CaseNo')}" } ],
  "bNewDocumentUpdate": false
}
→ 応答 value の配列から FieldName が "Id" の要素の FieldValue がフォルダーのアイテム ID`);
P('作成したフォルダーのアイテム ID に 6.2.2〜6.2.3 と同じ手順で権限を設定する。メッセージ本体は F09 が同じ API で FolderPath を「/sites/reemploy/Lists/RE_Messages/案件番号」、UnderlyingObjectType を 0 にして作る（フォルダーの権限を引き継ぐ）。');
H3('6.2.6　書類フォルダーの作成（ライブラリ）');
P('SharePoint コネクタの「新しいフォルダーの作成」で RE_Docs に案件番号のフォルダーを作り、出力の ItemId に対して 6.2.2〜6.2.3 を実行する。');
H2('6.3　一意の権限の数の管理');
UL(['一意の権限は 1 リストあたり推奨 5,000、サポート上限 50,000（S15）。本設計では案件 1 件につき RE_Cases ほか各リストで 1 つずつ増える。',
  '年間の応募件数 × 保存年数が 5,000 に近づく見込みなら、年度ごとにリストを分ける（例：RE_Cases_2027）か、完了から一定期間が過ぎた案件をアーカイブ用のリストへ移す。',
  '10 万件を超えたリスト・フォルダーは継承の解除ができなくなる（S15）。']);

// 第7章
H1('第7章　Power Automate フローの構築');
H2('7.1　共通の作り方');
UL(['フローは svc-reemploy01 でサインインして作る（定期実行の F08・F11・F12 は svc-reemploy02）。',
  'Power Apps から呼ぶフロー（トリガー「Power Apps (V2)」）は、［詳細］→［実行専用ユーザー］→ 各接続で「この接続を使用（svc-reemploy01）」を選ぶ。利用者に書き込み権限が無くても、フローがサービスアカウントとして書き込める。',
  'インスタントフローの要求数は起動した利用者の枠で数えられる（S03）。定期・自動フローは所有者の枠なので、所有者を 2 つのアカウントに分ける。',
  'フロー 1 回の実行は最長 30 日（S04）。承認や回答を 1 回の実行で待ち続けず、利用者の操作（アプリ）を次のフローのきっかけにする。',
  '日時はすべて convertFromUtc(utcNow(),\'Tokyo Standard Time\') で日本時間に直して扱う。',
  '各フローの本体を「スコープ（Try）」に入れ、その後ろに「実行条件：失敗・タイムアウト」の「スコープ（Catch）」を置き、情報システム部門へ失敗通知を送る。',
  'Power Apps への応答は「Power App またはフローに応答する」で ok（"true"／"false"）と message を返す。']);
H2('7.2　営業日の計算（F01・F08 で共通に使う部品）');
P('組み込みの営業日関数は無いため、祝日リストを読み込んで 1 日ずつ進める。');
OL(['「複数の項目の取得」で RE_Holidays を取得（フィルター：HDate ge \'今年の1月1日\'）。',
  '「選択」で日付だけの配列にする：マップ = formatDateTime(item()?[\'HDate\'],\'yyyy-MM-dd\')',
  '変数 d（文字列）＝起点日、変数 n（整数）＝0 を用意する。',
  '「Do until」 n が BizDays と等しくなるまで：',
  ['作成（Compose）nextDay = addDays(variables(\'d\'),1,\'yyyy-MM-dd\')', '変数 d に outputs(\'nextDay\') を設定', '条件：and(not(contains(createArray(0,6), dayOfWeek(variables(\'d\')))), not(contains(body(\'選択\'), variables(\'d\'))))', 'はいの場合：変数 n を 1 増やす'],
  'ループ後の d が期限日。Do until の上限回数は 60 回（既定）のままでよい。']);
NOTE('注意', '変数の設定で自分自身を参照できないため、必ず Compose を挟む。日付は文字列（yyyy-MM-dd）で比べる。', 'B26A00', 'FCF0DC');
H2('7.3　RE-F01_申請受付（期限設定・権限付与）');
TABLE([['項目', '内容'], ['トリガー', 'Power Apps (V2)：テキスト入力 payload（申請内容の JSON）'], ['所有者', 'svc-reemploy01'], ['呼び出し元', '応募ポータルの［送信］']], [2, 7]);
OL(['「JSON の解析」で payload を解析する（スキーマは試験送信の値から生成）。',
  'F02 と同じ検証（7.4）を行い、NG があれば Power Apps へ ok=false と理由を返して終了。',
  "「項目の作成」で RE_Cases に仮の案件番号（Title＝申請中）で登録し（StatusCode=10、Status=申請受付、SubmittedAt=現在、Channel=アプリ、ApplicantEmail は toLower(...)）、続く「項目の更新」で Title を ID から作る：concat('RE-', formatDateTime(variables('Now'),'yyyy'), '-', formatNumber(outputs('項目の作成')?['body/ID'],'0000'))。ID は重複しないため、同時に申請されても番号がぶつからない。",
  '（案件番号の年は申請年、番号部分はリストの ID。年ごとに 1 から振り直す必要がある場合は、RE_Settings に年ごとの採番値を持ち、フローの同時実行を 1 にして採番する）',
  '受入部署と審査者を決める：RE_Masters（区分＝部署）の既定審査者、または人事が後から設定。決まらない場合は HostDept を空にして人事に割当依頼を送る。',
  '期限の計算：RE_DeadlineRules を取得し、受付日を起点に 7.2 の手順で DueReview（5 営業日）を求め、以降は前段の期限を起点に DueHrCheck・DueOffer…を順に求める。DueOverall は希望開始日から OverallLeadDays 営業日さかのぼる（さかのぼりは addDays(…,-1) で同じループ）。',
  '「項目の更新」で各期限と CurrentDue（=DueReview）、StatusCode=20、Status=受入部署審査中 を設定。',
  '権限設定：6.2 の手順で RE_Cases の当該アイテム、RE_Sensitive の本人分、RE_Messages と RE_Docs の案件フォルダーに権限を設定し、PermApplied=はい。',
  'RE_ActivityLog に「作成」「権限」を追記（Actor はトリガーの User email）。',
  '共有メールボックスから T-ACCEPT（応募者）と T-REVIEW-REQ（受入審査者）を送信。審査者へは Teams の「チャットまたはチャネルでメッセージを投稿する」（フロー ボット→ユーザー）でも通知し、管理コンソールへのリンク（ConsoleUrl&caseNo=…）を付ける。',
  'Power Apps へ ok=true、caseNo を返す。']);
H2('7.4　RE-F02_入力の再検証');
P('F01 の中の「スコープ（検証）」として実装する（子フローはソリューションが必要なため使わない）。結果は配列変数 Errors に追加していく。');
TABLE([['規則', '式の例（条件アクション）'],
  ['V01 必須', 'empty(body(\'JSON の解析\')?[\'WorkStyle\']) など、RE_FieldPolicy で IsRequired=はい の項目を「選択」で列挙し、各項目を empty() で判定'],
  ['V02 日数', 'or(less(float(p?[\'DaysPerWeek\']), min), greater(float(p?[\'DaysPerWeek\']), max))'],
  ['V04 開始日', 'lessOrEquals(p?[\'DesiredStart\'], p?[\'RetirementDate\'])（yyyy-MM-dd 文字列の比較）'],
  ['V05 重複', '「複数の項目の取得」フィルター：ApplicantEmail eq \'…\' and StatusCode lt 90 の件数 length(...) が 0 より大きい'],
], [2, 7]);
H2('7.5　RE-F03_審査（依頼・登録）');
TABLE([['項目', '内容'], ['トリガー', 'Power Apps (V2)：op（assign／review）、caseNo、payload'], ['呼び出し元', '管理コンソール（人事の審査者割当、受入部署の審査登録）']], [2, 7]);
OL(['op=assign：RE_Cases の HostDept・DeptReviewerEmail を更新し、6.2 で審査者に閲覧権限を付与、T-REVIEW-REQ を送信。前任者がいれば権限を外し（_api/…/roleassignments/removeroleassignment(principalid=…,roledefid=…)）、交代を操作ログに記録。',
  'op=review：呼び出し元のメール（トリガーの User email）が DeptReviewerEmail と一致するか確認（不一致なら拒否）。',
  'RE_Reviews の同じ案件で IsCurrent=はい の行を「いいえ」に更新し、新しい審査記録を追加（受入不可なら ReviewComment が空でないことを確認）。',
  'RE_Cases を StatusCode=30（人事確認中）に更新し、CurrentDue=DueHrCheck を再計算（審査完了日を起点に 7.2）。',
  '人事担当へ通知。受入不可の場合は件名に【要確認：受入不可】を付ける（C01 の対象）。']);
H2('7.6　RE-F04_法令・規程の自動チェック');
TABLE([['項目', '内容'], ['トリガー', 'Power Apps (V2)：op（check／judge）、caseNo、ver、payload'], ['呼び出し元', '管理コンソール（条件の保存後に自動で check、人事の判断登録で judge）']], [2, 7]);
OL(['RE_Terms（caseNo・ver）、RE_Cases、RE_Rules（ValidFrom ≦ 今日 ≦ ValidTo）、RE_Settings、RE_MinWage を取得。',
  'C01〜C12 を順に判定し、それぞれ RE_ComplianceChecks に 1 行追加（Result、Detail）。同じ版の古い結果は残したまま、新しい行を足す。',
  '時給換算（C06）：月給の場合 WageAmount ÷（DaysPerWeek × HoursPerDay × 52 ÷ 12）。式：div(float(t?[\'WageAmount\']), div(mul(mul(float(t?[\'DaysPerWeek\']), float(t?[\'HoursPerDay\'])), 52), 12))',
  'NG が 1 件でもあれば人事担当へ通知し、管理コンソールで書類発行のボタンを無効にする（アプリ側で RE_ComplianceChecks を参照）。',
  'op=judge：人事の判断（HrJudgement・HrReason）を、該当行を更新せず新しい行として追加する（判断の経過を残す）。']);
H2('7.7　RE-F05_条件の提示・確認・合意');
TABLE([['項目', '内容'], ['トリガー', 'Power Apps (V2)：op（present／answer／agree）、caseNo、ver、payload'], ['呼び出し元', 'present＝人事（管理コンソール）、answer・agree＝応募者（応募ポータル）']], [2, 7]);
OL(['op=present：F04 の最新結果に NG が無いことを確認。RE_Terms の当該版を TermState=提示中・PresentedAt=現在に更新。RE_Cases を StatusCode=40、CurrentDue=提示日から 5 営業日に更新。応募者と（提示後）受入審査者に RE_Terms の閲覧権限を付与し、T-OFFER を送信。',
  'op=answer：汎用確認ページの回答（配列）を RE_Answers に 1 件ずつ追加。',
  'op=agree：呼び出し元のメールが ApplicantEmail と一致し、かつ版が「提示中」であることを確認。RE_Terms を TermState=合意・AgreedAt・AgreedBy に更新。RE_NegotiationLog に Kind=合意 を追加。RE_Cases を StatusCode=50、CurrentDue=合意日から 3 営業日。人事へ通知。']);
NOTE('△ 覚書の位置付け', '合意は本人の社内アカウントによる操作として記録する。電子署名サービス（Premium コネクタと別契約が必要）は E1 では使えない（S05・S36）。署名の原本が必要な場合は F07 の PDF を印刷して署名する。');
H2('7.8　RE-F06_再交渉・版の作成');
TABLE([['項目', '内容'], ['トリガー', 'Power Apps (V2)：op（request／newver／saveDraft）、caseNo、payload'], ['呼び出し元', 'request＝応募者または人事、newver・saveDraft＝人事']], [2, 7]);
OL(['op=saveDraft：RE_Terms で TermState=案 の版があれば更新、無ければ Ver=最大版+1 で追加（初回は Ver=1）。提示中・合意・失効の版は更新しない。',
  'op=request：RE_NegotiationLog に Kind=申出 を追加（Body に申出内容）。RE_Cases を StatusCode=45、CurrentDue=5 営業日後に更新し、相手方へ通知。',
  'op=newver：現在の合意版（または提示中の版）を基に新しい版（TermState=案、ChangeReason 必須）を作成。旧版は合意済みでも書き換えず、新しい版が合意された時点で旧版を TermState=失効 に更新。',
  '差分の記録：旧版と新版の主要項目を「選択」で並べ、値が違う項目だけを「配列のフィルター」で抽出し、JSON 文字列にして RE_NegotiationLog の ChangedFields に保存する。']);
CODE(`選択（差分の材料）:
  From: createArray('ContractStart','ContractEnd','DaysPerWeek','HoursPerDay','WageAmount','PlaceInitial','JobInitial')
  マップ: { "field": item(), "old": body('旧版')?[item()], "new": body('新版')?[item()] }
配列のフィルター:
  not(equals(string(item()?['old']), string(item()?['new'])))`);
H2('7.9　RE-F07_書類の PDF 発行');
TABLE([['項目', '内容'], ['トリガー', 'Power Apps (V2)：caseNo、ver、docType（DECISION／CONTRACT／MEMO／CHANGE／GUIDE）'], ['呼び出し元', '人事（管理コンソール）']], [2, 7]);
OL(['RE_ComplianceChecks の当該版の最新結果に NG が無いこと、電子交付の場合は EDeliveryConsent=はい であることを確認。',
  'RE_DocTemplates から「ファイル コンテンツの取得」（SharePoint）でテンプレート（例：CONTRACT.html）を取得し、変数 Html に string(...) で入れる。',
  '差込み値の配列（キーと値）を「作成」で用意し、「それぞれに適用」（同時実行 1）で Compose：replace(variables(\'Html\'), concat(\'{{\', item()?[\'k\'], \'}}\'), item()?[\'v\']) → 変数 Html に設定。値は事前に & < > を置換（replace(replace(replace(v,\'&\',\'&amp;\'),\'<\',\'&lt;\'),\'>\',\'&gt;\')）。',
  'OneDrive for Business の「ファイルの作成」で /RE_tmp/{caseNo}_{docType}.html を作る（svc-reemploy01 の OneDrive）。',
  '「待ち時間」30 秒（変換の失敗を避けるため。S06 の既知の問題）。',
  'OneDrive for Business の「ファイルの変換」（File＝作成したファイルの ID、Target type＝PDF）。',
  'SharePoint の「ファイルの作成」で RE_Docs/{caseNo}/ に「{caseNo}_{書類名}_v{ver}_{yyyyMMddHHmm}.pdf」として保存。同名の再発行は日時で区別し、前の PDF は残す。',
  'OneDrive の一時ファイルを削除。RE_ActivityLog に「発行」を追記。',
  '全書類の発行後、RE_Cases を StatusCode=60、CurrentDue=5 営業日後に更新し、T-DOCS を応募者へ送信（PDF の添付はせず、画面のリンクを案内）。']);
NOTE('× Word 形式は使わない', 'Word Online (Business) の「Microsoft Word テンプレートを設定する」「Word 文書を PDF に変換する」は Premium（S05）。E1 では OneDrive の「ファイルの変換」（標準）で HTML から PDF を作る（S06・S07）。', 'B03A2E', 'F8E3E0');
H2('7.10　RE-F08_期限の催促（毎朝）');
TABLE([['項目', '内容'], ['トリガー', '繰り返し：毎日 8:00、タイムゾーン（UTC+09:00）大阪、札幌、東京、曜日＝月〜金'], ['所有者', 'svc-reemploy02']], [2, 7]);
OL(['今日が RE_Holidays に含まれる場合は終了（7.2 の配列を流用）。',
  '「複数の項目の取得」RE_Cases、フィルター クエリ：StatusCode lt 90 and CurrentDue le \'(今日+1 営業日)\'、上限 5,000（改ページを有効にして上限を設定）。',
  '各案件で：残日数を判定し、前日→T-REMIND-BEFORE、当日→T-REMIND-TODAY、超過→T-REMIND-OVER を選ぶ。宛先は段階で決める（20＝受入審査者、25・40・60＝応募者、30・45・50＝人事担当）。',
  '文面の {{…}} を F07 と同じ方法で置換し、Office 365 Outlook の「共有メールボックスからメールを送信する (V2)」で送る（差出人 reemploy-hr）。',
  '超過が EscalateAfter（2 営業日）以上なら、Office 365 Users の「上司の取得 (V2)」で宛先の上長を CC に加える。',
  '送信ごとに RE_ActivityLog に「通知」を追記（同じ日に同じ文面を重ねて送らないよう、送信前に当日分の記録の有無を確認）。']);
H2('7.11　RE-F09_メッセージ送信と通知');
TABLE([['項目', '内容'], ['トリガー', 'Power Apps (V2)：caseNo、body'], ['呼び出し元', '応募ポータル・管理コンソールのメッセージ画面']], [2, 7]);
OL(['呼び出し元のメールが、その案件の ApplicantEmail・DeptReviewerEmail・HrOwnerEmail、または再雇用_人事管理者のいずれかであることを確認（それ以外は拒否）。',
  '6.2.5 の API で RE_Messages/{caseNo} フォルダーにアイテムを作成（SenderEmail・SenderName・Body・SentAt）。',
  '送信者以外の当事者に T-MSG を送る。本文はメールに載せず、「新しいメッセージがあります」とリンクだけを送る。']);
H2('7.12　RE-F10_変更履歴の記録');
TABLE([['項目', '内容'], ['トリガー', 'SharePoint「項目が作成または変更されたとき」RE_Cases（RE_Terms・RE_Reviews にも同じフローを複製）'], ['所有者', 'svc-reemploy01']], [2, 7]);
OL(['「SharePoint に HTTP 要求を送信します」GET：_api/web/lists/getbytitle(\'RE_Cases\')/items(ID)/versions?$top=2 で最新と 1 つ前の版を取得（版が 1 つなら作成として記録して終了）。',
  '対象項目の配列（Status、StatusCode、CurrentDue、HostDept、DeptReviewerEmail、HrOwnerEmail、各期限）を「選択」で前後の値に並べ、「配列のフィルター」で違うものだけ残す。',
  '残った項目ごとに RE_ActivityLog へ FieldName・OldValue・NewValue を追加。Actor は版の Editor（サービスアカウントの場合は、直前に操作ログへ書かれたアプリ利用者を参照）。']);
P('このフローは RE_ActivityLog にしか書き込まないため、自分自身を再び起動する（無限ループ）ことはない。');
H2('7.13　RE-F11_データ連携');
TABLE([['項目', '内容'], ['トリガー', '繰り返し：毎月 1 日 7:00（取込み）／RE_Cases の StatusCode が 90 になったとき（出力）'], ['所有者', 'svc-reemploy02']], [2, 7]);
OL(['取込み：人事システムから出力した「定年到達予定者.xlsx」（テーブル名 tblRetirees）を RE_Exports/inbox に置く運用とし、Excel Online (Business) の「表内に存在する行を一覧表示」で読み込む。',
  'SG-RE-Applicants のメンバーは、取込んだ一覧をもとに情報システム部門が Entra ID の管理手順で更新する（または全社員を共有先にする）。F11 からは到達予定者へ応募ポータルの案内メールを送る。',
  '出力：完了案件の確定条件（RE_Terms の合意版）を「CSV テーブルの作成」で CSV にし、RE_Exports/outbox/{yyyyMMdd}_{caseNo}.csv として保存。人事・給与システムへの取込みは各システムの手順で行う。',
  'Excel の整形が必要な場合は Office Scripts を「スクリプトの実行」で呼ぶ（E1 は Power Automate からの実行が可。1 日 1,600 回まで）（S13）。']);
H2('7.14　RE-F12_月次の記録出力');
TABLE([['項目', '内容'], ['トリガー', '繰り返し：毎月 1 日 6:00'], ['所有者', 'svc-reemploy02']], [2, 7]);
OL(['前月の RE_Cases・RE_NegotiationLog・RE_ActivityLog を取得し、件数（受付・合意・取下げ・不成立）、段階ごとの期限遵守率、再交渉の回数を集計。',
  '「CSV テーブルの作成」で RE_Exports/monthly/{yyyyMM}_summary.csv を保存。',
  '情報システム部門へ「Purview 監査ログの月次出力」（第13章）の依頼メールを送る。']);

// 第8章
H1('第8章　Power Apps 応募ポータルの構築');
H2('8.1　アプリの作成');
OL(['make.powerapps.com で既定の環境を選び、［作成］→［空のアプリ］→［空のキャンバス アプリ］、名前「RE 応募ポータル」、形式「タブレット」で作成。',
  '［設定］→［表示］で「画面に合わせてスケーリング」をオフ、「縦横比をロック」をオフ（レスポンシブにするため）（S29）。',
  '［設定］→［更新］で「モダン コントロールとテーマ」をオンにする（S28）。',
  '［データ］で SharePoint のサイトを選び、RE_Cases、RE_Terms、RE_Messages、RE_Questions、RE_Answers、RE_FieldPolicy、RE_Masters、RE_Roles、RE_Docs を追加する。',
  '［Power Automate］から RE-F01、RE-F05、RE-F06、RE-F09 を追加する。']);
H2('8.2　App.Formulas と App.OnStart');
CODE(`// App.Formulas（名前付き数式）
nfMe = Lower(User().Email);
nfBrand = { Navy: ColorValue("#14365D"), Gold: ColorValue("#B8892E"), Teal: ColorValue("#1F7A8C"), Bg: ColorValue("#F6F8FB"), Err: ColorValue("#B03A2E") };
nfMyRoles = Filter(RE_Roles, Title = nfMe);

// App.OnStart
Set(varCaseNo, Param("caseNo"));
ClearCollect(colPolicyAll, Filter(RE_FieldPolicy, Title in ["申請", "確認"]));
// 自分に当てはまる行だけに絞る（既定・自分のロール・自分個人）
ClearCollect(colPolicyMine,
  Filter(colPolicyAll,
    TargetType = "既定" ||
    (TargetType = "ロール" && (Target = "応募者" || Target in nfMyRoles.RoleName)) ||
    (TargetType = "個人" && Lower(Target) = nfMe)));
// 項目ごとに優先度の最も高い行を採用
ClearCollect(colEff,
  ForAll(Distinct(colPolicyMine, FieldKey) As k,
    First(SortByColumns(Filter(colPolicyMine, FieldKey = k.Value), "Priority", SortOrder.Descending))));
ClearCollect(colMasters, Filter(RE_Masters, Active = true));
Set(varMyCase, First(SortByColumns(Filter(RE_Cases, ApplicantEmail = nfMe), "ID", SortOrder.Descending)));`);
P('項目ごとの表示・編集・必須は、各コントロール（またはその親のコンテナー）に次のように書く。設定が無い項目は「表示・編集可・任意」として扱う。');
CODE(`// 例：希望勤務形態のコンテナー
cntWorkStyle.Visible     = Coalesce(LookUp(colEff, FieldKey = "WorkStyle").IsVisible, true)
drpWorkStyle.DisplayMode = If(Coalesce(LookUp(colEff, FieldKey = "WorkStyle").IsEditable, true), DisplayMode.Edit, DisplayMode.View)
lblWorkStyle.Text        = Coalesce(LookUp(colEff, FieldKey = "WorkStyle").LabelOverride, "希望する勤務形態") &
                           If(LookUp(colEff, FieldKey = "WorkStyle").IsRequired, "  *必須", "")`);
NOTE('△ 表示設定はデータの権限ではない', 'SharePoint のリストには列単位の権限が無い。非表示にした項目も、そのアイテムの閲覧権限がある人は SharePoint の画面から見える。秘匿が必要な情報は RE_Sensitive のように別のリストに分け、リストの権限で守る（列単位の権限は Dataverse が必要＝E1 では不可）（S01・S15）。');
H2('8.3　画面の構成');
TABLE([['画面', '内容'],
  ['scrHome', '自分の案件の進み具合（ステップ表示）、期限、次にすること、お知らせ'],
  ['scrApply1〜3', '申請ページ（基本情報→希望条件→確認・送信）。3 段階のステップ表示'],
  ['scrConfirmQ', '汎用確認ページ（RE_Questions を段階・対象で絞って表示）'],
  ['scrOffer', '再雇用確認ページ（提示された労働条件・覚書の確認と合意、質問・再交渉の申出）'],
  ['scrDocs', '発行された書類の一覧（RE_Docs の自分の案件フォルダー）'],
  ['scrChat', 'メッセージ（自分の案件）'],
], [2, 7]);
H2('8.4　デザイン');
UL(['ヘッダー（高さ 96）：背景 nfBrand.Navy、アプリ名と一言（「これまでの経験を、次のステージへ。」等は人事部で決める）、右に氏名と所属。ロゴ画像を置く。',
  '本文の背景は nfBrand.Bg、入力欄は白いカード（角丸 8・枠線 #E1E6EE）に置く。1 画面の入力は 6 項目まで。',
  '主ボタンは nfBrand.Gold（白文字）、補助の操作はテキストリンク（nfBrand.Teal）。',
  '文字は本文 14pt 相当以上、ラベルは入力欄の上に置く。エラーは項目の真下に nfBrand.Err で「何をどう直すか」を書く。',
  '縦のコンテナーと横のコンテナーで組み、幅が 640 未満のときは 2 列を 1 列に切り替える：cntRow.LayoutDirection = If(App.Width < 640, LayoutDirection.Vertical, LayoutDirection.Horizontal)']);
H2('8.5　入力チェックと送信');
CODE(`// 送信ボタンの DisplayMode：必須がすべて埋まり、エラーが無いときだけ押せる
btnSubmit.DisplayMode =
  If(
    CountRows(Filter(colEff, IsRequired && IsVisible && FieldKey in colEmptyKeys.Value)) = 0 &&
    IsBlank(lblStartErr.Text),
    DisplayMode.Edit, DisplayMode.Disabled)

// colEmptyKeys は各入力の OnChange で更新するか、送信前に次で作る
ClearCollect(colEmptyKeys,
  If(IsBlank(drpWorkStyle.Selected.ItemValue), {Value: "WorkStyle"}),
  If(IsBlank(drpLocation.Selected.ItemValue), {Value: "DesiredLocation"}),
  If(IsBlank(dpStart.SelectedDate), {Value: "DesiredStart"}),
  If(IsBlank(txtPhone.Value), {Value: "ContactPhone"}));

// 開始日の整合チェック（エラー文）
lblStartErr.Text = If(!IsBlank(dpStart.SelectedDate) && dpStart.SelectedDate <= varRetirementDate,
  "希望開始日は定年到達日（" & Text(varRetirementDate, "yyyy/mm/dd") & "）の翌日以降で入力してください", "")

// 送信
Set(varRes, 'RE-F01_申請受付'.Run(JSON({
  ApplicantEmail: nfMe, ApplicantName: User().FullName,
  WorkStyle: drpWorkStyle.Selected.ItemValue, DaysPerWeek: Value(txtDays.Value), HoursPerDay: Value(txtHours.Value),
  DesiredLocation: drpLocation.Selected.ItemValue, DesiredJob: drpJob.Selected.ItemValue,
  DesiredStart: Text(dpStart.SelectedDate, "yyyy-mm-dd"), SelfPR: txtPR.Value, ContactPhone: txtPhone.Value
}, JSONFormat.IgnoreBinaryData)));
If(varRes.ok = "true",
  Notify("受け付けました（" & varRes.caseno & "）", NotificationType.Success); Navigate(scrHome),
  Notify(varRes.message, NotificationType.Error))`);
P('トリガーの出力名はフロー側で付けた名前の小文字になる（例：caseno）。画面でのチェックは操作を助けるためのもので、同じ規則を F01（F02 の検証）でもう一度判定する。');
H2('8.6　汎用確認ページ');
CODE(`galQ.Items = SortByColumns(Filter(RE_Questions, Active = true && Stage = varMyCase.StatusCode && Audience = "応募者"), "SortOrder")
// ギャラリー内のコントロールを種類で出し分け
drpAns.Visible  = ThisItem.QType = "選択"
drpAns.Items    = Split(ThisItem.Choices, ";")
txtAns.Visible  = ThisItem.QType = "自由記述"
dpAns.Visible   = ThisItem.QType = "日付"
tglAns.Visible  = ThisItem.QType = "はい・いいえ"
// 回答の送信
Set(varRes, 'RE-F05_提示確認合意'.Run("answer", varMyCase.Title, 0, JSON(
  ForAll(galQ.AllItems As q, { QuestionId: q.Title,
    Answer: Switch(q.QType, "選択", q.drpAns.Selected.Value, "自由記述", q.txtAns.Value,
                   "日付", Text(q.dpAns.SelectedDate, "yyyy-mm-dd"), If(q.tglAns.Checked, "はい", "いいえ")) }))));`);
H2('8.7　再雇用確認ページ（覚書）');
UL(['表示する版：LookUp(RE_Terms, Title = varMyCase.Title && TermState = "提示中")',
  '覚書の各項目（契約期間・更新・就業場所と変更の範囲・業務と変更の範囲・勤務日数と時間・賃金・無期転換の扱い・年金と給付の説明）をカードで並べ、それぞれに「確認しました」のチェックを置く。',
  '［合意する］は全チェックがオンのときだけ押せる。押すと確認ダイアログを出し、RE-F05（op=agree）を呼ぶ。',
  '［質問・条件の相談］は申出内容を入力して RE-F06（op=request）を呼ぶ。',
  '版が 2 以上なら、前の合意版との違い（RE_NegotiationLog の ChangedFields）を「変更点」として先頭に表示する。']);
H2('8.8　メッセージ画面');
CODE(`galMsg.Items = SortByColumns(Filter(RE_Messages, Title = varMyCase.Title), "SentAt", SortOrder.Ascending)
// 自分の発言は右寄せ・色分け
cntBubble.Fill = If(ThisItem.SenderEmail = nfMe, RGBA(227,241,244,1), Color.White)
btnSend.OnSelect = If(!IsBlank(txtMsg.Value),
  'RE-F09_メッセージ送信'.Run(varMyCase.Title, txtMsg.Value); Reset(txtMsg); Refresh(RE_Messages))`);
P('フォルダー内のアイテムも Filter で取得できる。閲覧権限のないフォルダーのメッセージは結果に含まれない。');
H2('8.9　公開と共有');
OL(['［保存］→［公開］。',
  '［共有］で SG-RE-Applicants をユーザーとして追加（共同所有者にはしない）。データ接続（SharePoint）の権限は第6章の設定に従うため、ここでは付与しない。',
  'Teams に追加する場合は、アプリの詳細から［Teams に追加］を選ぶ（S31）。']);

// 第9章
H1('第9章　Power Apps 管理コンソールの構築');
H2('9.1　ロールの判定');
CODE(`// App.Formulas
nfMe   = Lower(User().Email);
nfRole = Coalesce(LookUp(RE_Roles, Title = nfMe).RoleName, "受入審査者");
nfIsHr = nfRole in ["人事管理者", "人事担当"];`);
P('画面の切り替え：StartScreen = If(nfIsHr, scrHrList, scrDeptList)。ディープリンク（ConsoleUrl&caseNo=…）で開いた場合は Param("caseNo") の詳細画面へ移る。');
H2('9.2　人事用：一覧画面');
CODE(`// 件数タイル（進行中の案件は 2,000 件以内の前提でコレクションに読み込む）
ClearCollect(colActive, ShowColumns(Filter(RE_Cases, StatusCode < 90),
  "ID", "Title", "ApplicantName", "HostDept", "Status", "StatusCode", "CurrentDue", "HrOwnerEmail", "WorkSite"));
lblCntOver.Text = CountRows(Filter(colActive, CurrentDue < Today()))

// 一覧（絞り込みは SharePoint 側で処理できる書き方に限定）
galCases.Items = SortByColumns(
  Filter(RE_Cases,
    StatusCode < 90,
    drpStatus.Selected.Value = "すべて" || Status = drpStatus.Selected.Value,
    drpSite.Selected.Value = "すべて" || WorkSite = drpSite.Selected.Value,
    StartsWith(Title, txtSearch.Value) || StartsWith(ApplicantName, txtSearch.Value)),
  "CurrentDue", SortOrder.Ascending)
// 行を押したら詳細へ（絞り込み状態は変数に残るため、戻ると同じ一覧になる）
galCases.OnSelect = Set(varCase, ThisItem); Navigate(scrHrDetail)`);
NOTE('委任の注意', '委任できない式（例：in 演算子での部分一致、CountRows の直接指定）は、既定 500 件・最大 2,000 件までしか処理しない（S26）。一覧の絞り込みは =、<、StartsWith など委任できる書き方にし、件数の集計は対象を絞ったコレクションで行う。', 'B26A00', 'FCF0DC');
H2('9.3　人事用：詳細画面（ドリルダウン）');
UL(['上部に案件番号・氏名・ステータス・現在の期限（超過は赤）を固定表示。',
  'タブ（モダンのタブ リスト）：概要｜応募内容｜審査｜法令・規程チェック｜労働条件（版）｜交渉履歴｜書類｜メッセージ｜操作ログ。各タブは縦のコンテナーで、Visible = tabDetail.Selected.Value = "審査" のように切り替える。',
  '労働条件タブ：版の一覧（RE_Terms を Ver 降順）、［案を保存］（F06 saveDraft）、［新しい版を作る］（F06 newver）、［チェック実行］（F04 check）、［提示する］（F05 present）。',
  '版の比較：2 つの版をドロップダウンで選び、項目名・前・後の 3 列で違う項目だけを表示する。',
  '法令・規程チェックタブ：規則ごとに最新の結果を表示し、NG・要確認には［判断を登録］（F04 judge）。NG が残る間は書類タブの［発行］を DisplayMode.Disabled にする。',
  '書類タブ：書類 5 種の［発行］（F07）と、発行済み PDF の一覧（RE_Docs の案件フォルダー）。']);
CODE(`// 法令チェックで NG が残っているか（最新の判定と人事判断を考慮）
nfHasNg = CountRows(Filter(RE_ComplianceChecks, Title = varCase.Title && Ver = varVer && Result = "NG"
          && IsBlank(HrJudgement))) > 0
btnIssue.DisplayMode = If(nfHasNg, DisplayMode.Disabled, DisplayMode.Edit)`);
H2('9.4　受入部署用の画面');
CODE(`galDept.Items = SortByColumns(Filter(RE_Cases, DeptReviewerEmail = nfMe, StatusCode < 90), "CurrentDue")
// 審査の登録
btnReview.OnSelect =
  If(drpDecision.Selected.Value = "受入不可" && IsBlank(txtComment.Value),
     Notify("受入不可の場合は理由を入力してください", NotificationType.Error),
     Set(varRes, 'RE-F03_審査'.Run("review", varCase.Title, JSON({
        Decision: drpDecision.Selected.Value, AssignDept: txtAssignDept.Value, JobDescription: txtJob.Value,
        ConditionDraft: txtCond.Value, SalaryDraft: Value(txtSalary.Value), ReviewComment: txtComment.Value })));
     Notify(varRes.message))`);
H2('9.5　項目表示設定の画面（人事管理者のみ）');
UL(['画面の Visible：nfRole = "人事管理者"。',
  'RE_FieldPolicy を画面・項目キーで並べた編集可能なギャラリー。行ごとに表示・編集・必須のトグル、表示名の上書き、対象の種類・対象を編集し、Patch で保存する（マスタ系は人事管理者に編集権限がある）。',
  '［個人の設定を追加］：対象のメールを入力して、その項目の行を Priority=3 で追加。',
  '保存時に Priority を自動で設定する：Switch(drpType.Selected.Value, "既定", 1, "ロール", 2, "個人", 3)。']);

// 第10章
H1('第10章　書類テンプレート（HTML→PDF）の作成');
H2('10.1　テンプレートの一覧');
TABLE([['ファイル名', '書類', '主な差込み項目'],
  ['DECISION.html', '再雇用決定通知書', '氏名・契約開始日・問合せ先'],
  ['CONTRACT.html', '労働条件通知書兼雇用契約書', '契約期間・更新の有無と上限・就業場所と変更の範囲・業務と変更の範囲・始業終業・休日・賃金・手当・賞与・無期転換の扱い・電子交付の希望'],
  ['MEMO.html', '再雇用に関する覚書（合意事項確認書）', '確認した項目・合意日時・合意者・版番号'],
  ['CHANGE.html', '条件変更合意書', '変更前後の差分・理由・合意日時'],
  ['GUIDE.html', '提出書類のご案内', '提出物・期限・提出方法'],
], [2.2, 3, 5]);
P('明示事項（2024 年 4 月改正：就業場所・業務の変更の範囲、更新上限、無期転換の申込機会と転換後の条件）を CONTRACT.html に必ず含める（L04・L05）。第二種計画認定を受けている場合は、無期転換の特例の記載に切り替える（L06）。');
H2('10.2　テンプレートの書き方（例）');
CODE(`<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8">
<style>
  @page { size: A4; margin: 18mm 16mm; }
  body { font-family: "Yu Gothic", "Meiryo", sans-serif; font-size: 10.5pt; color: #1d2733; }
  h1 { font-size: 16pt; text-align: center; margin: 0 0 12pt; }
  table { width: 100%; border-collapse: collapse; }
  th, td { border: 1px solid #8a96a3; padding: 4pt 6pt; vertical-align: top; }
  th { background: #eef2f7; width: 28%; text-align: left; }
  .meta { text-align: right; font-size: 9pt; color: #5b6573; }
</style></head>
<body>
  <p class="meta">{{案件番号}}／第{{版}}版／発行 {{発行日時}}</p>
  <h1>労働条件通知書兼雇用契約書</h1>
  <p>{{氏名}} 殿</p>
  <table>
    <tr><th>契約期間</th><td>{{契約開始日}} ～ {{契約終了日}}</td></tr>
    <tr><th>契約の更新</th><td>{{更新の有無}}　更新上限：{{更新上限}}</td></tr>
    <tr><th>就業の場所</th><td>（雇入れ直後）{{就業場所}}<br>（変更の範囲）{{就業場所の変更範囲}}</td></tr>
    <tr><th>従事する業務</th><td>（雇入れ直後）{{業務}}<br>（変更の範囲）{{業務の変更範囲}}</td></tr>
    <tr><th>賃金</th><td>{{賃金の種類}} {{賃金額}} 円</td></tr>
    <tr><th>無期転換</th><td>{{無期転換の記載}}</td></tr>
  </table>
</body></html>`);
H2('10.3　確認すること');
UL(['HTML→PDF 変換では、ブラウザーと同じ見え方にならない場合がある（S07 の既知の問題）。各テンプレートを試験環境で PDF にして、改ページ・罫線・日本語フォントを目視で確認する。',
  '外部の画像・CSS は読み込まない（ロゴは小さい PNG を data URI で埋め込むか、使わない）。',
  '電子で渡す場合は、本人の希望の記録（EDeliveryConsent）と、印刷できる形式（PDF）であることを満たす（L10）。']);

// 第11章
H1('第11章　社外（退職済み）応募者の受付（Microsoft Forms）');
P('退職済みの元社員など、社内アカウントを持たない人は Power Apps を使えない（ゲストにも Power Apps ライセンスが必要：S02・S30）。必要な場合に限り、次の方式で受け付ける。');
OL(['Microsoft Forms で「再雇用 応募フォーム（社外）」を作り、回答できるユーザーを「すべてのユーザーが回答可能」にする。項目は申請ページと同じ選択肢・必須設定にする。',
  'Power Automate の「新しい応答が送信されるとき」→「応答の詳細を取得する」で受け取り、F01 と同じ手順（Channel=Forms）で RE_Cases に登録する。',
  '本人確認は人事が電話等で行い、確認済みにするまでステータスを進めない。',
  '以降の連絡（覚書・書類）はメールで行い、受領・合意は書面（PDF の印刷・署名）で受ける。']);
NOTE('制約', '社外の人は応募ポータルのチャット・再雇用確認ページを使えない。Forms はファイルの添付をサインインなしでは受け付けられないため、添付が必要な書類は郵送等で受ける。');

// 第12章
H1('第12章　試験');
H2('12.1　試験項目');
TABLE([['No', '観点', '操作', '期待結果'],
  ['T01', '必須チェック', '必須項目を空にして送信', '送信ボタンが押せない。F01 に直接送っても ok=false'],
  ['T02', '整合チェック', '希望開始日を定年到達日以前にする', '項目の下にエラー文。F01 でも NG'],
  ['T03', '重複', '同じ人が 2 件目を申請', 'F01 が拒否'],
  ['T04', '期限計算', '金曜受付・翌週月曜が祝日', 'DueReview が土日と祝日を除いた 5 営業日後'],
  ['T05', '権限（応募者）', '応募者 A で B の案件番号のリンクを開く', '何も表示されない'],
  ['T06', '権限（受入部署）', '割当外の受入審査者で一覧を開く', '自部署の割当案件だけが出る'],
  ['T07', '機微情報', '受入審査者で RE_Sensitive を SharePoint から直接開く', 'アクセス拒否'],
  ['T08', 'チャット秘匿', '当事者以外の社員でメッセージ一覧・SharePoint を開く', '見えない'],
  ['T09', '改ざん防止', '応募者・受入審査者で SharePoint の一覧から編集・削除を試す', '編集・削除できない'],
  ['T10', '表示設定', '個人の設定で HealthNote を表示にする', '対象者だけに項目が出る'],
  ['T11', '必須設定の変更', 'ContactPhone を必須→任意に変更', 'アプリの再起動後に任意になる'],
  ['T12', '法令チェック', '更新上限を空にして提示', 'C03 が NG、提示・発行ができない'],
  ['T13', '最低賃金', '勤務地の最低賃金を下回る時給', 'C06 が NG'],
  ['T14', '覚書', '全項目確認→合意', 'TermState=合意、AgreedBy=本人、交渉履歴に合意'],
  ['T15', '再交渉', '合意後に勤務日数を変更', 'v2 が作られ、v1 は合意のまま。v2 合意で v1 が失効。差分が記録される'],
  ['T16', '書類発行', '5 種を発行', 'PDF が案件フォルダーに保存。日本語・罫線が崩れない'],
  ['T17', '再発行', '同じ版を再発行', '前の PDF が残り、新しいファイル名に日時'],
  ['T18', '催促', 'CurrentDue を昨日にして F08 を手動実行', '超過の文面が届く。2 営業日超過で上長が CC'],
  ['T19', '二重送信防止', 'F08 を同日に 2 回実行', '2 回目は送られない'],
  ['T20', '変更履歴', 'ステータスを変える', '操作ログに前後の値'],
  ['T21', '委任', '試験データ 6,000 件で一覧を絞り込む', '期待どおりの件数（委任の警告なし）'],
  ['T22', 'フロー失敗', 'テンプレートを一時的に削除して F07', '失敗通知が情報システム部門に届く'],
], [0.8, 1.8, 3.6, 3.8], { size: 17 });

// 第13章
H1('第13章　運用');
H2('13.1　定常の作業');
TABLE([['頻度', '作業', '担当'],
  ['毎日', 'F08 の結果（送信件数・失敗）を確認', '人事担当'],
  ['毎月 1 日', 'F11 の取込みファイルを配置、F12 の集計を確認', '人事管理者'],
  ['毎月', 'Purview 監査ログの出力（13.2）', '情報システム部門'],
  ['4 月', '在職老齢年金の基準額などの説明文面を更新、RE_Rules の適用期間を切り替え', '人事管理者'],
  ['10 月頃', '最低賃金（RE_MinWage）を更新', '人事管理者'],
  ['12 月', '翌年の祝日・休業日（RE_Holidays）を登録', '人事管理者'],
  ['年度末', '全リストを Excel／CSV で書き出して保管、一意の権限の数を確認（6.3）', '情報システム部門'],
  ['担当交代時', 'F03（assign）で審査者を交代、RE_Roles を更新', '人事管理者'],
], [1.5, 6, 2]);
H2('13.2　監査ログの月次出力');
OL(['Microsoft Purview ポータル（purview.microsoft.com）→［監査］→［検索］を開く（監査ログの閲覧権限が必要）。',
  '期間＝前月 1 日〜末日、ワークロード＝SharePoint、サイト＝/sites/reemploy などの条件で検索する。',
  '検索が完了したら［エクスポート］で CSV を取得し、情報システム部門の保管場所に「yyyyMM_reemploy_audit.csv」として保存する（S24）。']);
NOTE('なぜ月次で出力するか', 'Audit (Standard) の保持は 180 日（S23）。1 年以上の保持や監査ログの保持ポリシーは Audit (Premium) が必要で、E1 では使えない。', 'B03A2E', 'F8E3E0');
H2('13.3　記録の保存期間');
P('労働基準法第109条は、雇入れ・退職に関する重要な書類の保存を 5 年（附則により当分の間 3 年）と定めている（L11）。本システムでは、契約終了後 5 年以上を運用ルールとして定めるのが良いと想定する。E1 では保持ポリシーを使えないため、削除権限を与えない運用と年度末の書き出しで担保する。');
H2('13.4　障害時の対応');
UL(['フローの失敗通知を受けたら、実行履歴で失敗したアクションを確認し、原因を直してから「再送信」する。',
  '要求数の上限に近い場合（PPAC の［ライセンス］→［Power Automate］→［使用状況］）、定期処理の時刻をずらすか、所有者を分ける（S03）。',
  'SharePoint の 5,000 件しきい値で取得が失敗した場合は、インデックスの付いた列で絞り込む。']);

// 第14章
H1('第14章　仕様確認の結果（E1 での可否と根拠）');
TABLE([['No', '確認した事項', '判定', '確認結果', '出典'],
  ['1', 'Power Apps／Power Automate で使えるコネクタ', '○', '標準コネクタは可。Premium・カスタムは不可', 'S01・S14'],
  ['2', 'SharePoint・Outlook・Teams・承認・OneDrive・Excel のコネクタ区分', '○', 'いずれも Standard', 'S06・S08〜S12'],
  ['3', 'Word テンプレート差し込み・Word→PDF', '×', 'Word Online (Business) は Premium', 'S05'],
  ['4', 'HTML→PDF 変換', '△', 'OneDrive の「Convert file」（標準）で可。見え方は要確認', 'S06・S07'],
  ['5', 'Office Scripts', '○', 'E1 は Power Automate からの実行が可（Excel 上の連携ボタンは無し）。1 日 1,600 回', 'S13'],
  ['6', 'Power Platform 要求の上限', '△', '6,000／ユーザー／24h（移行期間中 10,000／フロー）。インスタントは起動者、定期・自動は所有者の枠', 'S03'],
  ['7', 'フロー 1 回の実行時間', '△', '最長 30 日', 'S04'],
  ['8', 'リストの件数・添付', '○', '3,000 万件・添付 250MB', 'S15'],
  ['9', '一意の権限', '△', '推奨 5,000・上限 50,000／リスト。10 万件超は継承解除不可', 'S15'],
  ['10', 'アイテム単位の権限設定（REST）', '○', 'breakroleinheritance・addroleassignment を標準の HTTP 要求で実行', 'S08・S16'],
  ['11', 'リストのバージョン管理', '○', '有効化・保持数の設定が可', 'S17・S18'],
  ['12', '監査ログ', '○', 'Audit (Standard) は E1 に含まれる。保持 180 日', 'S22・S23'],
  ['13', '監査ログの長期保持', '×', 'Audit (Premium) が必要', 'S23'],
  ['14', 'SharePoint 対象の保持ポリシー', '×', 'E3／E5 等の権利。E1 は Teams チャット等の場所のみ', 'S22'],
  ['15', '列単位のセキュリティ', '×', 'Dataverse（Premium）が必要', 'S01'],
  ['16', 'Dataverse for Teams', '△', 'Teams 内専用・1 環境 2GB。本設計では使わない', 'S02・S34'],
  ['17', '社外ゲストのアプリ利用', '×', 'ゲストにも Power Apps ライセンスが必要', 'S02・S30'],
  ['18', 'マネージド環境', '×', 'プレミアムが前提', 'S35'],
  ['19', '電子署名', '×', '外部サービスの契約＋Premium コネクタ', 'S36'],
  ['20', '委任', '△', '委任できない式は 500 件（最大 2,000 件）まで', 'S26'],
], [0.5, 3, 0.6, 4.4, 1.5], { size: 17 });
H2('14.1　法令・制度の確認結果');
TABLE([['No', '事項', '確認結果', '出典'],
  ['1', '65 歳までの継続雇用', '労使協定で対象者を限定できる経過措置は 2025-03-31 で終了。以降は希望者全員', 'L01・L02'],
  ['2', '70 歳までの就業確保', '努力義務（2021-04-01 施行）', 'L01・L03'],
  ['3', '労働条件の明示', '2024-04-01 から就業場所・業務の変更の範囲、更新上限、無期転換の申込機会等を明示', 'L04・L05'],
  ['4', '無期転換の特例', '第二種計画認定を受けた事業主の定年後継続雇用者は無期転換申込権が発生しない', 'L06'],
  ['5', '同一労働同一賃金', '定年後再雇用の有期労働者もパートタイム・有期雇用労働法の対象', 'L07'],
  ['6', '高年齢雇用継続給付', '2025-04-01 以降に 60 歳に達した人は最大 10%', 'L08'],
  ['7', '在職老齢年金', '令和8年4月以降の支給停止の基準額は 65 万円（令和8年度額。毎年度改定）', 'L09'],
  ['8', '労働条件の電子での明示', '労働者が希望した場合に電子メール等で可（出力して書面にできるもの）', 'L10'],
  ['9', '記録の保存', '5 年（当分の間 3 年）', 'L11'],
], [0.5, 2.4, 5.6, 1.2], { size: 17 });
NOTE('法令の解釈について', '本書の法令の記載は公開情報の要約であり、個別の判断は貴社の労務・法務の確認を前提とする。', NAVY2, 'EEF2F7');

// 第15章
H1('第15章　出典 URL 一覧');
P(`確認日：${CHECKED}。各 URL が応答すること（HTTP 200）と、確認内容の欄に書いた該当箇所を本文で確認した。Microsoft Learn の記事は更新されるため、構築時に再確認する。`);
const cats = [...new Set(sources.map((s) => s.cat))];
cats.forEach((c) => {
  H2(`15.${cats.indexOf(c) + 1}　${c}`);
  TABLE([['No', '資料名', 'URL', '確認内容']].concat(sources.filter((s) => s.cat === c).map((s) => [s.id, s.title, { link: s.url, text: s.url }, s.note])), [0.6, 2.8, 3.4, 3.4], { size: 16 });
});

const cover = [
  new Paragraph({ spacing: { before: 2400, after: 200 }, children: runs('構築手順書兼仕様確認出典一覧', { size: 28, color: GRAY }) }),
  new Paragraph({ spacing: { after: 300 }, children: runs('再雇用制度管理システム', { size: 56, bold: true, color: NAVY }) }),
  new Paragraph({ spacing: { after: 1600 }, children: runs('Microsoft 365 E1 と Power Platform（標準機能）による構築', { size: 26, color: NAVY2 }) }),
  new Paragraph({ spacing: { after: 80 }, children: runs('第1.0版　2026年10月', { size: 22 }) }),
  new Paragraph({ spacing: { after: 80 }, children: runs('作成：導入推進担当', { size: 22 }) }),
  new Paragraph({ spacing: { after: 80 }, children: runs(`調査基準日：${CHECKED}`, { size: 22 }) }),
  new Paragraph({ spacing: { before: 600 }, children: runs('本書は判断材料と作業手順の提供を目的とし、実施を前提としない。実施対応者は情報システム部門の確認と指示の上で行う。', { size: 20, color: GRAY }) }),
];

const revTable = new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [1600, 1600, 6438], rows: [
  ['版', '日付', '内容'], ['1.0', '2026-10-06', '初版作成'],
].map((r, i) => new TableRow({ children: r.map((c, j) => new TableCell({ width: { size: [1600, 1600, 6438][j], type: WidthType.DXA }, shading: i === 0 ? { fill: NAVY2, type: ShadingType.CLEAR, color: 'auto' } : undefined, margins: { top: 40, bottom: 40, left: 80, right: 80 }, children: [new Paragraph({ children: runs(c, i === 0 ? { bold: true, color: 'FFFFFF', size: 18 } : { size: 18 }) })] })) })) });

const doc = new Document({
  creator: '導入推進担当', title: '再雇用制度管理システム 構築手順書兼仕様確認出典一覧', features: { updateFields: true },
  styles: {
    default: { document: { run: { font: FONT, size: 20 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 32, bold: true, color: NAVY }, paragraph: { spacing: { before: 120, after: 200 }, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: 'B8892E', space: 4 } } } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 26, bold: true, color: NAVY2 }, paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 1 } },
      { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 22, bold: true, color: '1F7A8C' }, paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 2 } },
    ],
  },
  numbering: { config: [{ reference: 'bul', levels: [
    { level: 0, format: LevelFormat.BULLET, text: '・', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 420, hanging: 280 } } } },
    { level: 1, format: LevelFormat.BULLET, text: '－', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 840, hanging: 280 } } } }] }].concat(numConfigs) },
  sections: [
    { properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } }, children: cover },
    {
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 }, pageNumbers: { start: 1 } } },
      headers: { default: new Header({ children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: CW }], children: runs('再雇用制度管理システム　構築手順書兼仕様確認出典一覧\t第1.0版', { size: 16, color: GRAY }) })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 18, font: FONT })] })] }) },
      children: [new Paragraph({ spacing: { after: 120 }, children: runs('改訂履歴', { bold: true, size: 26, color: NAVY }) }), revTable,
        new Paragraph({ spacing: { before: 400, after: 120 }, children: runs('目次', { bold: true, size: 26, color: NAVY }) }),
        new TableOfContents('目次', { hyperlink: true, headingStyleRange: '1-2' }),
        new Paragraph({ children: runs('（目次は Word で開いたときに更新される。更新されない場合は目次を右クリック→［フィールド更新］）', { size: 16, color: GRAY }) }),
      ].concat(body),
    },
  ],
});
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(OUT, buf); console.log('written', OUT, buf.length); });
