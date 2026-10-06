// 再雇用制度管理システム 機能説明書兼提案書（PPTX）生成
const path = require('path');
const PptxGenJS = require(path.join('C:/Users/HideoA/Desktop/Calude/node_modules/pptxgenjs'));
const { sources, CHECKED } = require('./sources');

const OUT = path.join(__dirname, '..', '再雇用制度管理_機能説明書兼提案書.pptx');
const C = {
  navy: '14365D', navy2: '1F4E79', teal: '1F7A8C', tealL: 'E3F1F4', gold: 'B8892E', goldL: 'F7EFDD',
  bg: 'F4F6F9', ink: '1D2733', gray: '5B6573', line: 'C9D1DB', white: 'FFFFFF',
  ok: '1E7B45', okL: 'E2F3E8', mid: 'B26A00', midL: 'FCF0DC', ng: 'B03A2E', ngL: 'F8E3E0',
};
const F = 'Yu Gothic UI';
const pptx = new PptxGenJS();
pptx.layout = 'LAYOUT_WIDE'; // 13.333 x 7.5 in
pptx.title = '再雇用制度管理システム 機能説明書兼提案書';
pptx.author = '導入推進担当';
pptx.company = '';
const W = 13.333, H = 7.5;
let pageNo = 0;

function base(title, kicker) {
  const s = pptx.addSlide();
  pageNo++;
  s.background = { color: C.white };
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: 0.95, fill: { color: C.navy }, line: { color: C.navy } });
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0.95, w: W, h: 0.06, fill: { color: C.gold }, line: { color: C.gold } });
  if (kicker) s.addText(kicker, { x: 0.5, y: 0.08, w: 9, h: 0.3, fontFace: F, fontSize: 11, color: 'C9D6E8' });
  s.addText(title, { x: 0.5, y: kicker ? 0.33 : 0.18, w: 12.3, h: 0.55, fontFace: F, fontSize: 24, bold: true, color: C.white });
  s.addText('再雇用制度管理システム　機能説明書兼提案書', { x: 0.5, y: H - 0.38, w: 8, h: 0.28, fontFace: F, fontSize: 9, color: C.gray });
  s.addText(String(pageNo), { x: W - 1.0, y: H - 0.38, w: 0.5, h: 0.28, fontFace: F, fontSize: 9, color: C.gray, align: 'right' });
  return s;
}
function text(s, t, x, y, w, h, o = {}) {
  s.addText(t, Object.assign({ x, y, w, h, fontFace: F, fontSize: 14, color: C.ink, valign: 'top', margin: 4 }, o));
}
function bullets(s, items, x, y, w, h, size = 14) {
  const runs = [];
  items.forEach((it, i) => {
    const sub = typeof it === 'object' && it.sub;
    const t = typeof it === 'object' ? it.t : it;
    runs.push({ text: t, options: { bullet: sub ? { indent: 18 } : { code: '25A0' }, indentLevel: sub ? 1 : 0, fontSize: sub ? size - 2 : size, color: sub ? C.gray : C.ink, breakLine: i < items.length - 1, paraSpaceAfter: 4 } });
  });
  s.addText(runs, { x, y, w, h, fontFace: F, valign: 'top', margin: 4 });
}
function box(s, x, y, w, h, title, body, color = C.teal, fill = C.tealL, size = 12) {
  s.addShape(pptx.ShapeType.rect, { x, y, w, h, fill: { color: fill }, line: { color: fill } });
  s.addShape(pptx.ShapeType.rect, { x, y, w: 0.08, h, fill: { color }, line: { color } });
  if (title) s.addText(title, { x: x + 0.18, y: y + 0.06, w: w - 0.25, h: 0.36, fontFace: F, fontSize: size + 2, bold: true, color });
  if (body) {
    if (Array.isArray(body)) bullets(s, body, x + 0.15, y + (title ? 0.42 : 0.08), w - 0.25, h - (title ? 0.48 : 0.14), size);
    else text(s, body, x + 0.15, y + (title ? 0.42 : 0.08), w - 0.25, h - (title ? 0.48 : 0.14), { fontSize: size });
  }
}
function table(s, rows, x, y, w, colW, o = {}) {
  const fs = o.fontSize || 11;
  const data = rows.map((r, ri) => r.map((c) => {
    const cell = typeof c === 'object' && c !== null && c.text !== undefined ? c : { text: String(c) };
    const opt = Object.assign({ fontFace: F, fontSize: fs, color: C.ink, valign: 'middle', margin: [3, 5, 3, 5] }, cell.options || {});
    if (ri === 0 && !o.noHeader) Object.assign(opt, { bold: true, color: C.white, fill: { color: C.navy2 } });
    else if (!opt.fill && ri % 2 === 0) opt.fill = { color: 'F7F9FB' };
    return { text: cell.text, options: opt };
  }));
  const rowH = o.h ? o.h / rows.length : o.rowH;
  s.addTable(data, { x, y, w, colW, border: { type: 'solid', pt: 0.5, color: C.line }, autoPage: false, rowH });
}
const J = { // 判定セル
  ok: (t = '○ 可') => ({ text: t, options: { bold: true, color: C.ok, fill: { color: C.okL }, align: 'center' } }),
  mid: (t = '△ 代替で可') => ({ text: t, options: { bold: true, color: C.mid, fill: { color: C.midL }, align: 'center' } }),
  ng: (t = '× 不可') => ({ text: t, options: { bold: true, color: C.ng, fill: { color: C.ngL }, align: 'center' } }),
};
function arrow(s, x1, y1, x2, y2, color = C.gray) {
  // 幅・高さが負だと PowerPoint が開けないため、正の値＋反転で表す
  s.addShape(pptx.ShapeType.line, {
    x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.max(Math.abs(x2 - x1), 0.001), h: Math.max(Math.abs(y2 - y1), 0.001),
    flipH: x2 < x1, flipV: y2 < y1, line: { color, width: 1.5, endArrowType: 'triangle' },
  });
}
function src(s, ids) { text(s, '出典：' + ids, 0.5, H - 0.68, 12.3, 0.28, { fontSize: 9, color: C.gray }); }

// ───────── 1. 表紙 ─────────
{
  const s = pptx.addSlide(); pageNo++;
  s.background = { color: C.navy };
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 4.55, w: W, h: 0.06, fill: { color: C.gold }, line: { color: C.gold } });
  s.addText('機能説明書兼提案書', { x: 0.8, y: 1.2, w: 11, h: 0.5, fontFace: F, fontSize: 20, color: 'C9D6E8' });
  s.addText('再雇用制度管理システム', { x: 0.8, y: 1.75, w: 11.5, h: 1.0, fontFace: F, fontSize: 44, bold: true, color: C.white });
  s.addText('Microsoft 365 E1 と Power Platform（標準機能）の範囲で構築する方式', { x: 0.8, y: 2.85, w: 11.5, h: 0.5, fontFace: F, fontSize: 20, color: C.white });
  s.addText('応募 → 受入部署審査 → 人事の法令・規程確認 → 覚書（合意）→ 書類発行 を、やり取りと変更履歴を残しながら一気通貫で管理する', { x: 0.8, y: 3.45, w: 11.5, h: 0.8, fontFace: F, fontSize: 14, color: 'C9D6E8' });
  s.addText([
    { text: '2026年10月　第1.0版　導入推進担当', options: { breakLine: true } },
    { text: `調査基準日 ${CHECKED}（Microsoft Learn・厚生労働省ほか公開情報）`, options: { breakLine: true } },
    { text: '本書は判断材料の提供を目的とし、実施を前提としない。実施対応者は情報システム部門の確認と指示の上で行う。' },
  ], { x: 0.8, y: 4.85, w: 11.8, h: 1.4, fontFace: F, fontSize: 13, color: C.white, valign: 'top' });
}

// ───────── 2. 本書の位置付け ─────────
{
  const s = base('本書の位置付けと前提', 'はじめに');
  box(s, 0.5, 1.3, 6.0, 2.6, '前提条件', [
    '利用ライセンスは Microsoft 365（Office 365）E1 のみ。追加購入なしで構築する',
    'Power Apps／Power Automate は E1 に含まれる「標準コネクタ」だけを使う',
    'データは SharePoint リスト・ライブラリに置く（Dataverse は使わない）',
    '応募者は定年到達予定の在籍社員（社内アカウントあり）を主対象とする',
  ], C.navy, 'EEF2F7', 13);
  box(s, 6.8, 1.3, 6.0, 2.6, '判定の表記', [
    '○ 可：E1 の標準機能でそのまま実現できる',
    '△ 代替で可：E1 の範囲で別の方式に置き換えて実現する（制約を明記）',
    '× 不可：E1 では実現できない（必要なライセンス・サービスを明記）',
  ], C.gold, C.goldL, 13);
  box(s, 0.5, 4.15, 12.3, 1.9, '必ず満たす要件と、それ以外の決め方', [
    '主要件①〜⑥・補助要件はすべて満たす。満たせない部分は「× 不可」と書き、代替策を示す',
    '要件に書かれていない事項（法令の改正対応、記録の保全、権限、上限値など）は、設計前に最新の公開情報を調べて決めた（3〜4ページ）',
    '構築手順と出典 URL の全件は、別冊「構築手順書兼仕様確認出典一覧（Word）」に記載する',
  ], C.teal, C.tealL, 13);
}

// ───────── 3. 法令・制度の最新動向 ─────────
{
  const s = base('設計前の調査①　法令・制度の最新動向（再雇用に直接関わるもの）', '最新トレンド調査');
  table(s, [
    ['時期', '改正・制度', 'システムへの反映'],
    ['2025-04-01', '継続雇用制度の対象者を労使協定で限定できる経過措置が終了。65 歳までは希望者全員が対象', '「不採用」判定には就業規則上の解雇・退職事由への該当確認を必須入力にし、人事の再確認へ回す'],
    ['2021-04-01〜', '70 歳までの就業確保措置（努力義務）', '65 歳以降の更新時に「就業確保措置の方針」確認項目を表示'],
    ['2024-04-01', '労働条件明示ルール改正：就業場所・業務の変更の範囲、更新上限、無期転換の申込機会', '覚書・労働条件通知書の必須項目に組み込み、空欄では発行できない'],
    ['随時（認定制度）', '無期転換ルールの特例（第二種計画認定）：定年後継続雇用者は認定があれば無期転換申込権が発生しない', '会社設定に認定の有無を持ち、書類の記載文を自動で切り替える'],
    ['2025-04-01', '高年齢雇用継続給付の支給率：最大 15% → 最大 10%（2025-04-01 以降に 60 歳到達の人）', '条件提示時の説明項目（説明済みの記録）に反映'],
    ['2026-04-01', '在職老齢年金の支給停止の基準額：51 万円 → 65 万円（令和8年度額・毎年度改定）', '説明項目に反映。金額はマスタで毎年度更新'],
    ['継続', '同一労働同一賃金（パートタイム・有期雇用労働法）。定年後再雇用の有期労働者も対象', '定年前と職務・責任が同じで賃金が下がる場合、差の理由の入力を必須化'],
  ], 0.5, 1.25, 12.3, [1.5, 5.4, 5.4], { fontSize: 12, h: 5.1 });
  src(s, 'L01 L02 L03 L04 L06 L07 L08 L09（別冊 第15章の出典一覧）');
}

// ───────── 4. 技術の最新動向 ─────────
{
  const s = base('設計前の調査②　Microsoft 365 / Power Platform の仕様（2026年10月時点）', '最新トレンド調査');
  table(s, [
    ['項目', '確認した仕様', '設計への影響'],
    ['コネクタの区分', 'E1 で使えるのは標準コネクタのみ。Word Online (Business) は Premium', 'Word テンプレート差し込みは使えない → HTML テンプレート＋OneDrive の PDF 変換（標準）で書類を作る'],
    ['Office Scripts', 'E1 は Power Automate からの実行は可（Excel 上の連携ボタンは無し）。1 日 1,600 回', '人事システム連携用の Excel 整形に使える'],
    ['要求の上限', 'Office 365 ライセンスは 6,000 要求／人／24h（移行期間中は 10,000／フロー）。インスタントフローは起動者の枠', '画面操作から呼ぶフローは起動者の枠で動かし、サービスアカウントへの集中を避ける'],
    ['フローの実行時間', '1 回の実行は最長 30 日。承認待ちも 30 日でタイムアウト', '承認を 1 本のフローで待ち続けず、判定は画面から登録→登録をきっかけに次のフローを起動'],
    ['権限の上限', '一意の権限はリストあたり推奨 5,000（上限 50,000）', '案件単位で権限を切る。年度ごとに件数を監視し、上限に近づいたらリストを分ける'],
    ['監査ログ', 'Audit (Standard) は E1 に含まれ、保持 180 日', '月次で CSV に出力して保管（1 年以上は Audit (Premium) が必要）'],
    ['保持ポリシー', 'SharePoint 対象の保持ポリシーは E3 以上', '削除権限を誰にも与えない運用＋バージョン管理＋追記専用ログで記録を守る'],
  ], 0.5, 1.25, 12.3, [1.7, 5.2, 5.4], { fontSize: 12, h: 5.1 });
  src(s, 'S01 S03 S04 S05 S06 S13 S15 S22 S23');
}

// ───────── 5. 要件対応マップ ─────────
{
  const s = base('要件と機能の対応一覧', '全体像');
  table(s, [
    ['区分', '要件', '実現する機能（機能 ID）', '判定'],
    ['主①', '日本の上場企業・全国拠点・一部海外拠点', '全社共通の 1 サイト／拠点・部署はマスタ管理／監査ログと記録保全（A-01〜A-03）', J.ok()],
    ['主②', '応募ページから申請', '応募ポータル（Power Apps）申請画面（P-01）', J.ok()],
    ['主③', '受入部署で審査', '受入部署用画面と審査記録（D-01〜D-03）', J.ok()],
    ['主④', '人事が法令・社内規定違反の有無を確認', '自動チェック 12 項目＋人事の確認記録（H-03）', J.ok()],
    ['主⑤', '人事と応募者で認識相違が無いか覚書', '条件の提示→応募者の確認・合意の記録（P-04・H-04）', J.mid('△ 代替で可')],
    ['主⑥', '契約書等の書類一式を発行', 'HTML テンプレート→PDF 化→案件フォルダーへ保存（H-05）', J.mid('△ 代替で可')],
    ['補助', 'システム内チャット（当事者以外は秘匿）', '案件ごとに権限を切ったメッセージ（C-01）', J.ok()],
    ['補助', '必須入力・最低限のチェック、選択肢＋自由入力', '項目ごとの必須設定・形式チェック・業務ルール（P-02）', J.ok()],
    ['補助', '申請ページと汎用確認ページ、項目ごと×アカウントごとの表示設定', '項目表示設定（表示／非表示・編集・必須）（P-03・H-07）', J.mid('△ 代替で可')],
    ['補助', '合意後の条件変更・再交渉の記録', '条件の版管理と交渉履歴（追記のみ）（H-06）', J.ok()],
    ['補助', '人事用・受入部署用・再雇用確認ページ、一覧→詳細', '人事用の一覧からドリルダウン（H-01・H-02）', J.ok()],
    ['補助', '期限を受付時に自動設定', '営業日で期限を計算し段階ごとに設定（F01）', J.ok()],
    ['補助', '自動機能（チェック・通知・定型文の催促・データ連携）', 'フロー 12 本（F01〜F12）', J.ok()],
  ], 0.5, 1.2, 12.3, [0.8, 4.0, 6.0, 1.5], { fontSize: 11.5, h: 5.3 });
  text(s, '△ の理由：⑤ 法的な電子署名、⑥ Word 形式の差し込み、表示設定のデータ層での秘匿 が E1 では使えないため（23ページ）', 0.5, 6.62, 12.3, 0.3, { fontSize: 11, color: C.mid });
}

// ───────── 6. E1 判定表 ─────────
{
  const s = base('E1 でできること・できないこと（本システムに関係する機能）', '仕様確認');
  table(s, [
    ['機能', '判定', '内容・根拠'],
    ['SharePoint リスト／ライブラリ、バージョン管理', J.ok(), 'データ基盤。リスト最大 3,000 万件、添付 250MB（S15）'],
    ['Power Apps キャンバスアプリ（標準コネクタ）', J.ok(), '応募ポータル・管理コンソール。Teams にも追加できる（S31）'],
    ['Power Automate（標準コネクタ）', J.ok(), 'SharePoint・Outlook・Teams・承認・OneDrive・Excel（S08〜S12）'],
    ['Office Scripts を Power Automate から実行', J.ok(), 'Excel 上の連携ボタンは無し（S13）'],
    ['Purview Audit (Standard)', J.ok(), '保持 180 日（S22・S23）'],
    ['HTML→PDF の書類作成', J.mid(), 'OneDrive の「Convert file」（標準）で PDF 化（S06・S07）'],
    ['Word テンプレート差し込み・Word→PDF（Word Online）', J.ng(), 'Premium コネクタ（S05）'],
    ['電子署名（Adobe Acrobat Sign・DocuSign 等）', J.ng(), 'Premium コネクタ＋各サービスの契約（S36）'],
    ['Dataverse（列単位のセキュリティ・監査）', J.ng(), 'Premium の権利。Dataverse for Teams は Teams 内専用・2GB（S02）'],
    ['Power Pages（社外向けポータル）／社外ゲストのアプリ利用', J.ng(), '別ライセンスが必要（S02・S30）'],
    ['SharePoint 対象の保持ポリシー', J.ng(), 'E3／E5 等の権利（S22）'],
    ['監査ログの 1 年以上保持（Audit Premium）', J.ng(), 'E5 等。E1 は月次出力で補う（S23）'],
    ['マネージド環境・AI Builder', J.ng(), 'Premium の権利（S01・S35）'],
  ], 0.5, 1.2, 12.3, [4.6, 1.5, 6.2], { fontSize: 11.5, h: 5.5 });
}

// ───────── 7. システム構成 ─────────
{
  const s = base('システム構成（すべて E1 の範囲）', '全体像');
  // 利用者
  const users = [['応募者', '定年到達予定の社員'], ['受入部署', '部門長・審査担当'], ['人事部', '担当者・管理者']];
  users.forEach((u, i) => {
    const y = 1.35 + i * 1.65;
    s.addShape(pptx.ShapeType.roundRect, { x: 0.5, y, w: 2.1, h: 1.2, rectRadius: 0.1, fill: { color: 'EEF2F7' }, line: { color: C.navy2 } });
    text(s, [{ text: u[0], options: { bold: true, fontSize: 15, breakLine: true } }, { text: u[1], options: { fontSize: 11, color: C.gray } }], 0.55, y + 0.15, 2.0, 0.9, { align: 'center' });
  });
  // Apps
  s.addShape(pptx.ShapeType.rect, { x: 3.2, y: 1.25, w: 3.2, h: 5.1, fill: { color: 'F2F7FA' }, line: { color: C.teal, dashType: 'dash' } });
  text(s, 'Power Apps（Teams タブにも追加）', 3.25, 1.28, 3.1, 0.3, { fontSize: 11, bold: true, color: C.teal });
  box(s, 3.35, 1.65, 2.9, 1.9, '応募ポータル', ['申請ページ', '汎用確認ページ', '再雇用確認ページ（覚書）', 'チャット'], C.teal, C.white, 12);
  box(s, 3.35, 3.75, 2.9, 2.45, '管理コンソール', ['人事用（一覧→詳細）', '受入部署用', '法令・規程チェック', '書類発行・再交渉', '項目表示設定（管理者）'], C.navy2, C.white, 12);
  // Flows
  s.addShape(pptx.ShapeType.rect, { x: 6.9, y: 1.25, w: 2.6, h: 5.1, fill: { color: 'FBF7EE' }, line: { color: C.gold, dashType: 'dash' } });
  text(s, 'Power Automate（標準）', 6.95, 1.28, 2.5, 0.3, { fontSize: 11, bold: true, color: C.gold });
  bullets(s, ['F01 受付・期限設定・権限', 'F02 入力の再検証', 'F03 審査依頼', 'F04 法令・規程の自動チェック', 'F05 覚書の提示・合意', 'F06 再交渉・版の作成', 'F07 書類の PDF 発行', 'F08 期限の催促（毎日）', 'F09 チャット通知', 'F10 変更履歴の記録', 'F11 データ連携', 'F12 月次の記録出力'], 6.95, 1.6, 2.55, 4.7, 10.5);
  // SharePoint
  s.addShape(pptx.ShapeType.rect, { x: 10.0, y: 1.25, w: 2.85, h: 5.1, fill: { color: 'EEF2F7' }, line: { color: C.navy } });
  text(s, 'SharePoint サイト「再雇用制度管理」', 10.05, 1.28, 2.75, 0.5, { fontSize: 11, bold: true, color: C.navy });
  bullets(s, ['応募（案件）', '審査記録／人事確認記録', '労働条件（版管理）', '交渉履歴（追記のみ）', 'メッセージ（案件別権限）', '確認質問／回答', '項目表示設定', '期限ルール・祝日', 'チェック規則・通知文面', '操作ログ', 'ライブラリ：書類・テンプレート'], 10.05, 1.8, 2.75, 4.5, 10.5);
  arrow(s, 2.6, 1.95, 3.35, 2.4, C.navy2); arrow(s, 2.6, 3.6, 3.35, 4.5, C.navy2); arrow(s, 2.6, 5.25, 3.35, 5.0, C.navy2);
  arrow(s, 6.25, 3.8, 6.9, 3.8, C.gold); arrow(s, 9.5, 3.8, 10.0, 3.8, C.gold);
  text(s, '通知：Outlook（人事の共有メールボックスから送信）／Teams　　認証：Microsoft Entra ID（社内アカウント）', 0.5, 6.5, 12.3, 0.3, { fontSize: 11, color: C.gray });
}

// ───────── 8. 業務フロー ─────────
{
  const s = base('業務の流れ（主要件②〜⑥）', '業務フロー');
  const lanes = ['応募者', '受入部署', '人事部', 'システム'];
  const lx = 0.5, lw = 12.3, top = 1.2, lh = 1.28;
  lanes.forEach((l, i) => {
    s.addShape(pptx.ShapeType.rect, { x: lx, y: top + i * lh, w: lw, h: lh, fill: { color: i % 2 ? 'FFFFFF' : 'F7F9FB' }, line: { color: C.line } });
    s.addShape(pptx.ShapeType.rect, { x: lx, y: top + i * lh, w: 1.2, h: lh, fill: { color: C.navy2 }, line: { color: C.navy2 } });
    text(s, l, lx, top + i * lh + 0.4, 1.2, 0.5, { fontSize: 13, bold: true, color: C.white, align: 'center' });
  });
  const step = (lane, col, t, color = C.teal) => {
    const x = 1.85 + col * 1.55, y = top + lane * lh + 0.22;
    s.addShape(pptx.ShapeType.roundRect, { x, y, w: 1.35, h: 0.84, rectRadius: 0.08, fill: { color: C.white }, line: { color, width: 1.25 } });
    text(s, t, x, y + 0.04, 1.35, 0.8, { fontSize: 9.5, align: 'center', valign: 'middle', margin: 1 });
    return { x, y };
  };
  step(0, 0, '② 応募を申請\n（必須チェック）');
  step(3, 0, '受付・採番\n期限を自動設定\n当事者だけに権限', C.gold);
  step(1, 1, '③ 審査\n配置・業務・\n条件案');
  step(2, 2, '④ 法令・規程の確認\n自動チェック＋判断', C.navy2);
  step(2, 3, '⑤ 条件・覚書を提示', C.navy2);
  step(0, 4, '覚書の確認\n合意／質問・再交渉');
  step(2, 5, '⑥ 書類一式を発行', C.navy2);
  step(3, 5, 'PDF 化・保存\n応募者へ通知', C.gold);
  step(0, 6, '受領・内容確認\n再雇用確認ページ');
  step(3, 3, '期限の催促\n定型文メール\n毎朝', C.gold);
  // arrows (approx)
  arrow(s, 2.5, 2.3, 2.5, 5.06); arrow(s, 3.2, 5.06, 3.45, 2.75);
  arrow(s, 4.75, 2.75, 5.0, 4.0); arrow(s, 6.3, 4.06, 6.5, 4.06);
  arrow(s, 7.85, 4.06, 8.05, 1.85); arrow(s, 9.4, 1.85, 9.6, 4.06);
  arrow(s, 10.3, 4.9, 10.3, 5.3); arrow(s, 10.95, 5.3, 11.15, 1.85);
  text(s, '差戻し・再交渉は ⑤⇄応募者 を何度でも往復でき、そのたびに条件の版と交渉履歴が追加される（16ページ）', 0.5, 6.42, 12.3, 0.3, { fontSize: 11, color: C.gray });
}

// ───────── 9. ステータスと期限 ─────────
{
  const s = base('ステータスと期限の自動設定（受付時にシステムが設定）', '期限管理');
  table(s, [
    ['コード', 'ステータス', '担当', '既定の期限（営業日）', '期限の起点'],
    ['10', '申請受付', 'システム', '—', '申請日時'],
    ['20', '受入部署審査中', '受入部署', '5', '受付日'],
    ['25', '差戻し（応募者の修正待ち）', '応募者', '5', '差戻し日'],
    ['30', '人事確認中（法令・規程）', '人事部', '5', '審査完了日'],
    ['40', '条件提示中（覚書の確認待ち）', '応募者', '5', '提示日'],
    ['45', '再交渉中', '人事部／応募者', '各 5', '再交渉の申出日'],
    ['50', '合意', '人事部', '3（書類発行まで）', '合意日'],
    ['60', '書類発行済（受領確認待ち）', '応募者', '5', '発行日'],
    ['90／95／99', '完了／取下げ／不成立（人事の再確認済み）', '—', '—', '—'],
  ], 0.5, 1.2, 7.6, [1.0, 2.9, 1.3, 1.3, 1.1], { fontSize: 11.5, h: 5.25 });
  box(s, 8.4, 1.2, 4.4, 2.5, '自動設定のしくみ', [
    '受付フロー（F01）が全段階の予定期限を一括で計算して書き込む',
    '土日と「祝日・休業日」リストの日を除いた営業日で数える',
    '段階が進むたびに実績日から残りの期限を引き直す',
  ], C.teal, C.tealL, 12);
  box(s, 8.4, 3.85, 4.4, 2.6, '全体の締切チェック', [
    '契約開始日の 20 営業日前までに「合意」に達しない見込みなら、人事に警告',
    '日数は「期限ルール」リストで人事管理者が変更できる（画面の改修は不要）',
    '期限前日・当日・超過で文面を変えて催促（F08）',
  ], C.gold, C.goldL, 12);
}

// ───────── 10. 申請ページ（デザイン）─────────
{
  const s = base('主要件②　申請ページ（応募ポータル）の画面イメージ', '応募者向け');
  // mock frame
  const fx = 0.5, fy = 1.2, fw = 7.6, fh = 5.25;
  s.addShape(pptx.ShapeType.rect, { x: fx, y: fy, w: fw, h: fh, fill: { color: 'F6F8FB' }, line: { color: C.line } });
  s.addShape(pptx.ShapeType.rect, { x: fx, y: fy, w: fw, h: 0.95, fill: { color: C.navy }, line: { color: C.navy } });
  text(s, [{ text: '再雇用制度　応募ポータル', options: { bold: true, fontSize: 16, color: C.white, breakLine: true } }, { text: 'これまでの経験を、次のステージへ。', options: { fontSize: 11, color: 'D9C48F' } }], fx + 0.25, fy + 0.1, 5, 0.8);
  text(s, '山田 太郎 さん｜営業本部', fx + 5.0, fy + 0.3, 2.45, 0.35, { fontSize: 10, color: C.white, align: 'right' });
  // stepper
  ['1 基本情報', '2 希望条件', '3 確認・送信'].forEach((t, i) => {
    const x = fx + 0.35 + i * 2.4;
    s.addShape(pptx.ShapeType.ellipse, { x, y: fy + 1.15, w: 0.34, h: 0.34, fill: { color: i === 1 ? C.gold : (i === 0 ? C.teal : C.line) }, line: { color: C.white } });
    text(s, t.slice(2), x + 0.42, fy + 1.15, 1.8, 0.34, { fontSize: 11, bold: i === 1, color: i === 1 ? C.ink : C.gray, valign: 'middle' });
  });
  s.addShape(pptx.ShapeType.rect, { x: fx + 0.3, y: fy + 1.62, w: fw - 0.6, h: 3.35, fill: { color: C.white }, line: { color: 'E1E6EE' } });
  const field = (lbl, val, x, y, w, req, type) => {
    text(s, lbl + (req ? '  *必須' : ''), x, y, w, 0.28, { fontSize: 10, color: req ? C.ng : C.gray });
    s.addShape(pptx.ShapeType.rect, { x, y: y + 0.28, w, h: 0.4, fill: { color: C.white }, line: { color: type === 'err' ? C.ng : 'B9C3D0' } });
    text(s, val, x + 0.05, y + 0.3, w - 0.1, 0.36, { fontSize: 10.5, color: val.startsWith('選択') || val.startsWith('自由') ? '98A2AE' : C.ink, valign: 'middle' });
  };
  field('希望する勤務形態', 'フルタイム（週5日）　▾', fx + 0.5, fy + 1.75, 3.3, true);
  field('希望勤務地', '現所属と同じ拠点　▾', fx + 4.0, fy + 1.75, 3.1, true);
  field('希望開始日', '2027/04/01　📅', fx + 0.5, fy + 2.5, 3.3, true);
  field('希望する業務（選択）', '技術指導・後進育成　▾', fx + 4.0, fy + 2.5, 3.1, false);
  field('自己 PR・活かしたい経験', '自由入力（400 字以内）', fx + 0.5, fy + 3.25, 6.6, false);
  text(s, '⚠ 希望開始日は定年到達日（2027/03/31）の翌日以降で入力してください', fx + 0.5, fy + 4.0, 6.6, 0.3, { fontSize: 10, color: C.ng });
  s.addShape(pptx.ShapeType.roundRect, { x: fx + 5.3, y: fy + 4.45, w: 1.9, h: 0.42, rectRadius: 0.08, fill: { color: C.gold }, line: { color: C.gold } });
  text(s, '次へ（確認）', fx + 5.3, fy + 4.47, 1.9, 0.38, { fontSize: 12, bold: true, color: C.white, align: 'center', valign: 'middle' });
  text(s, '途中保存　｜　よくある質問　｜　人事へのメッセージ', fx + 0.4, fy + 4.52, 4.5, 0.3, { fontSize: 10, color: C.teal });
  // design notes
  box(s, 8.4, 1.2, 4.4, 5.25, 'デザインの方針', [
    '濃紺（信頼）＋金（敬意）の 2 色に絞った落ち着いた配色。会社のロゴと写真を差し替えるだけで使える',
    '3 段階のステップ表示で「どこまで進んだか」を常に表示',
    '1 画面の入力は 6 項目まで。選択肢で答えられるものはプルダウン、補足だけ自由入力',
    'エラーは項目の真下に赤字で、直し方まで書く',
    'モダンコントロール＋コンテナーで PC・スマートフォン両対応',
    '文字は 14pt 相当以上、色のコントラストを確保（シニア層の読みやすさ）',
  ], C.navy, 'EEF2F7', 12);
  src(s, 'S28 S29');
}

// ───────── 11. 入力チェック ─────────
{
  const s = base('補助要件　申請ページの入力チェック（最低限のチェック機能）', '応募者向け');
  table(s, [
    ['種類', 'チェック内容（例）', 'どこで判定', '設定の変え方'],
    ['必須', '勤務形態・勤務地・開始日・連絡先 など「必須」に設定された項目が空欄でないか', '画面（送信ボタンを押せない）＋F02 で再検証', '項目表示設定の「必須」列を人事管理者が切り替え'],
    ['形式', '日付・数値・電話番号・メールの形式、文字数の上限', '画面', '項目表示設定の「最大文字数」「形式」'],
    ['範囲', '週の勤務日数 1〜5、1 日の時間が規程の範囲内', '画面＋F02', 'チェック規則リストの上下限'],
    ['整合', '希望開始日 ≧ 定年到達日の翌日、契約終了日 ≦ 65 歳到達日（初回）', '画面＋F02', 'チェック規則リスト'],
    ['重複', '同じ社員の未完了の応募が既にないか', 'F02', '—'],
    ['選択肢', '勤務形態・勤務地・業務・勤務日数はマスタから選ぶ（自由入力欄は補足のみ）', '画面', '選択肢マスタを更新'],
  ], 0.5, 1.2, 12.3, [1.0, 5.4, 2.8, 3.1], { fontSize: 11, h: 3.6 });
  box(s, 0.5, 4.95, 12.3, 1.5, '二重チェックにする理由', '画面のチェックは操作を助けるためのもので、SharePoint に直接書き込まれた場合には働かない。申請はフロー（F02）を通して登録し、同じ規則でもう一度確かめてから受付にする。規則はリストに置くので、画面とフローで同じ値を参照する。', C.teal, C.tealL, 13);
}

// ───────── 12. 汎用確認ページと表示設定 ─────────
{
  const s = base('補助要件　汎用確認ページと「項目ごと × アカウントごと」の表示設定', '設定機能');
  table(s, [
    ['画面', '項目キー', '対象（ロール／個人）', '表示', '編集', '必須', '表示名の上書き'],
    ['申請', 'WorkStyle', 'ロール：応募者', '表示', '可', '必須', '—'],
    ['申請', 'HealthNote', 'ロール：受入部署', '非表示', '—', '—', '—'],
    ['申請', 'HealthNote', '個人：hr-nurse@…', '表示', '不可', '—', '健康面の配慮事項'],
    ['審査', 'SalaryDraft', 'ロール：受入部署', '表示', '可', '必須', '賃金の目安（案）'],
    ['確認', 'Q-2027-05', 'ロール：応募者', '表示', '可', '必須', '通勤手段の確認'],
  ], 0.5, 1.2, 8.0, [0.8, 1.3, 1.9, 0.8, 0.7, 0.7, 1.8], { fontSize: 11, h: 2.3 });
  bullets(s, [
    '優先順位：個人の設定 ＞ ロールの設定 ＞ 既定（表示・編集可）',
    '設定は人事管理者が管理コンソールの「項目表示設定」で変更。アプリの改修は不要',
    '汎用確認ページの質問は「確認質問」リストに 1 行ずつ登録（種類：選択／自由記述／日付／はい・いいえ、選択肢、必須、対象段階、対象者）',
    '回答は「確認回答」リストに追記され、書き換えはできない',
  ], 0.5, 3.6, 8.0, 2.9, 12);
  box(s, 8.8, 1.2, 4.0, 5.25, '△ 制約（必ず説明する点）', [
    '表示設定は画面上の制御。SharePoint のリストは列単位で権限を分けられない',
    'そのため秘匿度の高い情報（健康・家族・賃金）は別リストに分け、そのリスト自体の権限で守る',
    '列単位の権限が必要な場合は Dataverse（Premium）が必要＝E1 では不可',
  ], C.mid, C.midL, 12);
  src(s, 'S15 S01 S02');
}

// ───────── 13. 受入部署 審査 ─────────
{
  const s = base('主要件③　受入部署での審査（受入部署用の画面）', '受入部署向け');
  box(s, 0.5, 1.2, 6.0, 5.25, '受入部署用の画面でできること', [
    '自部署に割り当てられた案件だけが一覧に出る（他部署の案件は権限で見えない）',
    '応募内容の閲覧（表示設定で許可された項目のみ）',
    '審査の入力：配置予定部署・業務内容・勤務条件の案・評価コメント',
    '判定：受入可／条件付きで受入可／受入不可（不可は理由が必須）',
    '人事・応募者とのメッセージ（当事者のみ）',
    '期限と残日数の表示、期限超過は赤表示',
  ], C.teal, C.tealL, 13);
  box(s, 6.8, 1.2, 6.0, 2.5, '判定の記録の残し方', [
    '判定は「審査記録」リストに 1 件ずつ追加（上書きしない）',
    '判定を変えたいときは新しい審査記録を追加し、前の記録は「置換済み」になる',
  ], C.navy2, 'EEF2F7', 13);
  box(s, 6.8, 3.9, 6.0, 2.55, '「受入不可」のときの扱い（2025年4月以降）', [
    '65 歳までは希望者全員が継続雇用の対象のため、受入部署の「不可」で終わらせない',
    '人事が他部署での受入れ、または就業規則上の解雇・退職事由への該当を確認して判断する',
  ], C.ng, C.ngL, 13);
  src(s, 'L01 L02');
}

// ───────── 14. 人事 法令・規程チェック ─────────
{
  const s = base('主要件④　人事部による法令・社内規程のチェック', '人事向け');
  table(s, [
    ['ID', 'チェック項目', '自動判定の内容', '根拠'],
    ['C01', '継続雇用の対象（65 歳まで）', '不成立にする場合、解雇・退職事由の該当確認が入力済みか', '高年法9条、L02'],
    ['C02', '70 歳までの就業確保', '65 歳以降の更新で方針の確認があるか', '高年法10条の2'],
    ['C03', '契約期間・更新上限の明示', '期間・更新の有無・上限（回数／通算期間）が埋まっているか', 'L04'],
    ['C04', '就業場所・業務の変更の範囲', '雇入れ直後と変更の範囲の両方が入っているか', 'L04'],
    ['C05', '無期転換の特例', '第二種計画認定の有無に応じた記載文になっているか', 'L06'],
    ['C06', '最低賃金', '時給換算が勤務地の都道府県の最低賃金以上か（金額はマスタ）', '最低賃金法'],
    ['C07', '社会保険・雇用保険', '所定労働時間・賃金から加入の要否を表示（基準はマスタ）', '各保険法'],
    ['C08', '同一労働同一賃金', '定年前と職務・責任が同じで賃金が下がる場合、理由が入力済みか', 'L07'],
    ['C09', '社内規程の範囲', '嘱託規程の勤務日数・時間・職位・賃金テーブルの範囲内か', '社内規程'],
    ['C10', '年金・給付の説明', '在職老齢年金（基準 65 万円）・高年齢雇用継続給付（最大 10%）を説明済みか', 'L08 L09'],
    ['C11', '電子での明示', '労働条件通知書を電子で渡す場合、本人の希望が記録されているか', '労基則5条4項'],
    ['C12', '健康情報の扱い', '健康情報は要配慮個人情報として別リストに保存されているか', 'L12'],
  ], 0.5, 1.2, 12.3, [0.7, 2.9, 6.5, 2.2], { fontSize: 11, h: 5.1 });
  text(s, '判定は「OK／要確認／NG」で表示し、最終判断は人事担当者が理由とともに記録する（システムが合否を決めない）。金額・基準値は「チェック規則」リストで毎年度更新する。', 0.5, 6.35, 12.3, 0.45, { fontSize: 11, color: C.gray });
}

// ───────── 15. 覚書 ─────────
{
  const s = base('主要件⑤　覚書（人事と応募者の認識合わせ）', '人事・応募者');
  const flow = ['人事が条件を確定\n（労働条件 v1）', '応募者へ提示\n再雇用確認ページ', '応募者が項目ごとに\n「確認した」をチェック', '合意／質問・\n再交渉の申出', '合意の記録\n（日時・本人・版）'];
  flow.forEach((t, i) => {
    const x = 0.5 + i * 2.5;
    s.addShape(pptx.ShapeType.chevron, { x, y: 1.3, w: 2.4, h: 1.0, fill: { color: i === 4 ? C.gold : C.navy2 }, line: { color: C.white } });
    text(s, t, x + 0.3, 1.33, 1.85, 0.95, { fontSize: 11, color: C.white, align: 'center', valign: 'middle', bold: true });
  });
  box(s, 0.5, 2.6, 6.0, 3.85, '覚書で確認する項目（例）', [
    '契約期間・更新の有無と上限・契約開始日',
    '就業場所・業務（雇入れ直後と変更の範囲）',
    '勤務日数・時間・休日・賃金・手当・賞与の有無',
    '無期転換の扱い（特例の有無）',
    '年金・高年齢雇用継続給付の説明を受けたこと',
    '労働条件通知書を電子で受け取るかどうか',
  ], C.navy2, 'EEF2F7', 13);
  box(s, 6.8, 2.6, 6.0, 3.85, '△ E1 での実現方法と限界', [
    '合意は応募者本人が社内アカウントでサインインした上での操作として記録（誰が・いつ・どの版に）',
    '合意した内容は PDF にして案件フォルダーに保存し、版番号と合意日時を記載',
    '電子署名サービス（Premium コネクタ＋契約）は使えない＝× 不可',
    '署名・押印の原本が必要な書類は、PDF を印刷して署名する運用で補う',
  ], C.mid, C.midL, 13);
}

// ───────── 16. 再交渉と変更履歴 ─────────
{
  const s = base('補助要件　合意後の条件変更・再交渉と変更履歴', '記録の保全');
  const vx = [0.6, 4.75, 8.9];
  [['労働条件 v1', '2026/12/10 提示', '2026/12/15 合意', '失効（v2 に置換）', C.gray],
   ['労働条件 v2', '2027/01/20 再提示', '勤務日数 5→4 日', '2027/01/24 合意', C.navy2],
   ['労働条件 v3（案）', '2027/02/05 作成', '勤務地の変更', '提示待ち', C.gold]].forEach((v, i) => {
    s.addShape(pptx.ShapeType.roundRect, { x: vx[i], y: 1.3, w: 3.8, h: 1.55, rectRadius: 0.08, fill: { color: C.white }, line: { color: v[4], width: 2 } });
    text(s, [{ text: v[0], options: { bold: true, fontSize: 14, color: v[4], breakLine: true } }, { text: v[1], options: { breakLine: true } }, { text: v[2], options: { breakLine: true } }, { text: v[3] }], vx[i] + 0.15, 1.38, 3.5, 1.45, { fontSize: 11 });
    if (i < 2) arrow(s, vx[i] + 3.8, 2.07, vx[i + 1], 2.07, C.gray);
  });
  box(s, 0.5, 3.15, 6.0, 3.3, '記録が必ず残るしくみ', [
    '条件を変えるときは版を新しく作り、前の版は書き換えない（「失効」にするだけ）',
    '交渉の申出・回答・変更理由は「交渉履歴」に追記。追記専用の権限で、だれも編集・削除できない',
    'リストのバージョン管理を有効にし、ステータス等の変更も全版が残る',
    'フロー（F10）が変更前後の値を「操作ログ」に書き出す',
  ], C.navy2, 'EEF2F7', 13);
  box(s, 6.8, 3.15, 6.0, 3.3, '変更差分の表示（人事用）', [
    '版を 2 つ選ぶと、違う項目だけを並べて表示（例：勤務日数 5 日 → 4 日）',
    '差分と合意日時は「条件変更合意書」PDF にも載る',
    '再交渉の回数・所要日数は月次の記録出力（F12）に含める',
  ], C.teal, C.tealL, 13);
  src(s, 'S16 S17 S18');
}

// ───────── 17. 書類発行 ─────────
{
  const s = base('主要件⑥　契約書等の書類一式の発行', '人事向け');
  table(s, [
    ['書類', '発行のタイミング', '主な記載内容'],
    ['再雇用決定通知書', '合意後', '決定の旨、契約開始日、問合せ先'],
    ['労働条件通知書兼雇用契約書', '合意後', '2024年4月改正の明示事項を含む全項目（変更の範囲・更新上限・無期転換）'],
    ['再雇用に関する覚書（合意事項確認書）', '合意時', '確認した項目と合意日時・版番号'],
    ['条件変更合意書', '再交渉の合意時', '変更前後の差分・理由・合意日時'],
    ['提出書類のご案内', '合意後', '提出物の一覧と期限（チェックリスト）'],
  ], 0.5, 1.2, 7.7, [2.7, 1.5, 3.5], { fontSize: 11, h: 2.6 });
  box(s, 8.5, 1.2, 4.3, 3.0, '作成方式（△ 代替で可）', [
    'テンプレートは HTML ファイルでライブラリに保管',
    'F07 が {{氏名}} 等の差込み箇所を置換',
    'OneDrive の「Convert file」（標準）で PDF に変換',
    '案件フォルダーに版番号付きで保存',
  ], C.mid, C.midL, 12);
  box(s, 8.5, 4.35, 4.3, 2.1, '使えないもの（× 不可）', [
    'Word テンプレートへの差し込み、Word→PDF（Word Online は Premium）',
    '電子署名サービス',
  ], C.ng, C.ngL, 12);
  box(s, 0.5, 4.0, 7.7, 2.45, '発行時の安全装置', [
    '法令・規程チェック（C03・C04 など）が「NG」のままでは発行ボタンが押せない',
    '同じ版の書類を再発行すると「再発行」と記載し、前の PDF は残す',
    '電子で渡すのは本人の希望が記録済みの場合のみ。希望がなければ印刷して手渡し',
  ], C.navy2, 'EEF2F7', 12);
  src(s, 'S05 S06 S07 L04 L10');
}

// ───────── 18. チャット ─────────
{
  const s = base('補助要件　システム内チャット（連絡担当者以外は秘匿）', 'コミュニケーション');
  // mock chat
  s.addShape(pptx.ShapeType.rect, { x: 0.5, y: 1.2, w: 5.6, h: 5.25, fill: { color: 'F6F8FB' }, line: { color: C.line } });
  text(s, '案件 RE-2026-0153 のメッセージ（参加者 3 名）', 0.65, 1.3, 5.3, 0.35, { fontSize: 11, bold: true, color: C.navy });
  const msg = (who, t, y, me) => {
    const x = me ? 2.2 : 0.7;
    s.addShape(pptx.ShapeType.roundRect, { x, y, w: 3.7, h: 0.85, rectRadius: 0.08, fill: { color: me ? C.tealL : C.white }, line: { color: me ? C.teal : C.line } });
    text(s, [{ text: who, options: { bold: true, fontSize: 9.5, color: C.gray, breakLine: true } }, { text: t, options: { fontSize: 11 } }], x + 0.08, y + 0.04, 3.55, 0.8);
  };
  msg('人事部 佐藤｜12/10 10:05', '勤務日数の希望について、週4日も可能か確認させてください。', 1.8, false);
  msg('山田 太郎｜12/10 13:22', '週4日でも問題ありません。水曜を休みにしたいです。', 2.8, true);
  msg('技術部 鈴木（受入）｜12/11 09:10', '水曜休みで調整できます。', 3.8, false);
  s.addShape(pptx.ShapeType.rect, { x: 0.7, y: 5.75, w: 4.2, h: 0.45, fill: { color: C.white }, line: { color: 'B9C3D0' } });
  text(s, 'メッセージを入力…', 0.75, 5.78, 4.0, 0.4, { fontSize: 10.5, color: '98A2AE', valign: 'middle' });
  s.addShape(pptx.ShapeType.roundRect, { x: 5.0, y: 5.75, w: 0.95, h: 0.45, rectRadius: 0.06, fill: { color: C.teal }, line: { color: C.teal } });
  text(s, '送信', 5.0, 5.77, 0.95, 0.4, { fontSize: 11, color: C.white, bold: true, align: 'center', valign: 'middle' });
  box(s, 6.4, 1.2, 6.4, 2.85, '秘匿のしくみ', [
    'メッセージは「メッセージ」リストの案件ごとのフォルダーに保存',
    'フォルダーの権限を、その案件の応募者・人事担当・受入担当だけに設定（F01）',
    '担当が替わったときは F01 と同じ処理で権限を付け替え、交代の記録を残す',
    'Teams のチャットは記録の正本にしない（通知だけに使う）',
  ], C.navy2, 'EEF2F7', 12);
  box(s, 6.4, 4.2, 6.4, 2.25, '記録としての扱い', [
    '送信はフロー経由で登録し、送信者は編集・削除できない',
    '新着はメール／Teams で「新しいメッセージがあります」とだけ通知（本文は送らない）',
  ], C.teal, C.tealL, 12);
  src(s, 'S08 S15 S16');
}

// ───────── 19. 人事用 一覧→詳細 ─────────
{
  const s = base('補助要件　人事用の管理画面（一覧から詳細へドリルダウン）', '人事向け');
  s.addShape(pptx.ShapeType.rect, { x: 0.5, y: 1.2, w: 7.3, h: 5.25, fill: { color: 'F6F8FB' }, line: { color: C.line } });
  // KPI tiles
  [['受付', '12'], ['審査中', '27'], ['人事確認', '9'], ['提示中', '14'], ['期限超過', '3']].forEach((k, i) => {
    const x = 0.65 + i * 1.42;
    s.addShape(pptx.ShapeType.rect, { x, y: 1.32, w: 1.32, h: 0.8, fill: { color: i === 4 ? C.ngL : C.white }, line: { color: i === 4 ? C.ng : 'E1E6EE' } });
    text(s, [{ text: k[1], options: { bold: true, fontSize: 18, color: i === 4 ? C.ng : C.navy, breakLine: true } }, { text: k[0], options: { fontSize: 9.5, color: C.gray } }], x, 1.33, 1.32, 0.78, { align: 'center' });
  });
  table(s, [
    ['案件番号', '氏名', '受入部署', 'ステータス', '期限', ''],
    ['RE-0153', '山田 太郎', '技術部', '提示中', { text: '12/17（残2）', options: { color: C.mid } }, '詳細 ›'],
    ['RE-0148', '田中 花子', '経理部', '人事確認', { text: '12/12（超過）', options: { color: C.ng, bold: true } }, '詳細 ›'],
    ['RE-0141', '高橋 一郎', '大阪支店', '審査中', '12/20', '詳細 ›'],
    ['RE-0139', '伊藤 誠', '品質保証部', '再交渉中', '12/19', '詳細 ›'],
  ], 0.65, 2.3, 7.0, [1.1, 1.3, 1.3, 1.2, 1.4, 0.7], { fontSize: 10.5 });
  text(s, 'ステータス・部署・拠点・期限・担当者で絞り込み／キーワード検索', 0.65, 4.55, 7.0, 0.3, { fontSize: 10, color: C.gray });
  s.addShape(pptx.ShapeType.rect, { x: 0.65, y: 4.9, w: 7.0, h: 1.4, fill: { color: C.white }, line: { color: C.teal } });
  text(s, '詳細（タブ）：概要｜応募内容｜審査｜法令・規程チェック｜労働条件（版）｜交渉履歴｜書類｜メッセージ｜操作ログ', 0.75, 4.95, 6.8, 0.6, { fontSize: 10.5, color: C.teal, bold: true });
  text(s, '各タブから元の一覧の絞り込み状態のまま戻れる', 0.75, 5.6, 6.8, 0.4, { fontSize: 10, color: C.gray });
  box(s, 8.1, 1.2, 4.7, 5.25, '3 種類の管理画面', [
    { t: '人事用' }, { t: '全案件の一覧・件数・期限超過を一目で確認し、1 件ずつ詳細へ', sub: true },
    { t: '受入部署用' }, { t: '自部署の案件だけ。審査の入力とメッセージ', sub: true },
    { t: '再雇用確認ページ（応募者）' }, { t: '自分の案件の進み具合、提示された条件の確認・合意、受け取った書類', sub: true },
    { t: '一覧の件数が多くても動くよう、絞り込みは SharePoint 側で処理できる書き方（委任）に限定', sub: false },
  ], C.navy2, 'EEF2F7', 12);
  src(s, 'S26 S27');
}

// ───────── 20. 自動機能 ─────────
{
  const s = base('補助要件　人事管理者向けの自動機能（チェック・通知・催促・データ連携）', '自動化');
  table(s, [
    ['ID', 'フロー名', 'きっかけ', '処理内容'],
    ['F01', '受付・期限設定・権限付与', '申請の登録', '採番、全段階の期限計算（営業日）、案件の権限設定、受付メール'],
    ['F02', '入力の再検証', 'F01 の中で実行', '必須・範囲・整合・重複を規則リストで再判定、NG なら差戻し'],
    ['F03', '審査依頼', '受付完了', '受入部署の担当へメール＋Teams 通知（画面への直接リンク付き）'],
    ['F04', '法令・規程の自動チェック', '審査完了・条件の保存', 'C01〜C12 を判定して結果を記録、NG は人事へ通知'],
    ['F05', '覚書の提示・合意', '人事の「提示」操作', '応募者へ通知、合意操作を記録、合意版を確定'],
    ['F06', '再交渉・版の作成', '再交渉の申出', '新しい版を作成、前の版を失効、交渉履歴へ追記'],
    ['F07', '書類の PDF 発行', '人事の「発行」操作', 'HTML テンプレートに差込み→PDF→案件フォルダーへ保存'],
    ['F08', '期限の催促', '毎朝 8:00', '期限前日・当日・超過を抽出し、定型文でメール。超過 2 営業日で上長にも'],
    ['F09', 'チャット通知', 'メッセージの登録', '当事者に新着通知（本文は送らない）'],
    ['F10', '変更履歴の記録', 'リストの更新', '変更前後の値を操作ログに追記'],
    ['F11', 'データ連携', '毎月 1 日／確定時', '定年到達予定者の取込み（Excel）、確定者の CSV 出力（人事・給与システム向け）'],
    ['F12', '月次の記録出力', '毎月 1 日', '案件・交渉・期限遵守の集計を Excel に出力、監査ログ出力の依頼メール'],
  ], 0.5, 1.2, 12.3, [0.7, 2.6, 2.2, 6.8], { fontSize: 11, h: 5.15 });
  text(s, 'すべて標準コネクタ（SharePoint・Office 365 Outlook・Teams・承認・OneDrive・Excel Online）のみで構成する。', 0.5, 6.4, 12.3, 0.3, { fontSize: 11, color: C.gray });
}

// ───────── 21. セキュリティ・権限 ─────────
{
  const s = base('権限とセキュリティの設計', 'セキュリティ');
  table(s, [
    ['ロール', '応募', '審査記録', '人事確認・条件', '健康等の機微情報', 'メッセージ', '設定・マスタ'],
    ['応募者', '自分の案件を閲覧', '—', '自分の提示条件を閲覧', '自分の分を閲覧', '自案件', '—'],
    ['受入部署 担当', '割当案件を閲覧', '割当案件を閲覧', '提示後の条件を閲覧', '—（必要時に人事が個別付与）', '割当案件', '—'],
    ['人事担当', '全件 閲覧', '全件 閲覧', '全件 閲覧', '担当案件のみ', '担当案件', '閲覧'],
    ['人事管理者', '全件 閲覧', '全件 閲覧', '全件 閲覧', '全件 閲覧', '全件', '編集'],
    ['サービスアカウント', '編集', '編集', '編集', '編集', '編集', '編集'],
  ], 0.5, 1.2, 12.3, [1.8, 1.7, 1.6, 1.9, 2.3, 1.3, 1.7], { fontSize: 11, h: 2.5 });
  box(s, 0.5, 3.85, 6.0, 2.6, '書き込みはフロー経由に統一', [
    '利用者には書き込み権限を与えず、登録・更新はすべてフローが実行（実行専用ユーザーにはフロー所有者の接続を使わせる）',
    '結果として、画面以外からの改ざんができず、全変更がフローの記録と操作ログに残る',
  ], C.navy2, 'EEF2F7', 12);
  box(s, 6.8, 3.85, 6.0, 2.6, 'そのほかの設定', [
    'サイトの外部共有は無効。Power Platform の DLP でコネクタを業務用に限定',
    'サービスアカウントは E1 を割り当てた専用アカウントで MFA 必須、パスワードは情報システム部門が管理',
    '削除権限はだれにも与えない（サイト管理者を除く）',
  ], C.teal, C.tealL, 12);
  src(s, 'S03 S15 S16 S21 S32');
}

// ───────── 22. 記録の保全 ─────────
{
  const s = base('記録の保全と上場企業としての統制', '記録の保全');
  table(s, [
    ['守りたいもの', 'E1 での手段', '保持の目安'],
    ['案件・条件の変更の経過', 'リストのバージョン管理（上限を十分大きく設定）＋条件の版管理', '契約終了後 5 年（運用で決定）'],
    ['交渉・メッセージ', '追記専用の権限（追加・閲覧のみ）', '同上'],
    ['発行した書類', 'ライブラリに版番号付きで保存、編集はサービスアカウントのみ', '同上'],
    ['だれが何を見た・変えたか', 'Purview Audit (Standard)（180 日）を毎月 CSV に出力して保管', '出力分を 5 年'],
    ['誤削除への備え', '削除権限を与えない、ごみ箱、年度末にリストを Excel／CSV で書き出し', '—'],
  ], 0.5, 1.2, 12.3, [2.8, 6.5, 3.0], { fontSize: 11.5, h: 2.95 });
  box(s, 0.5, 4.35, 6.0, 2.1, '× E1 では使えないもの', [
    'SharePoint 対象の保持ポリシー（削除を止める仕組み）は E3 以上',
    '監査ログの 1 年以上の保持は Audit (Premium)',
  ], C.ng, C.ngL, 12);
  box(s, 6.8, 4.35, 6.0, 2.1, '法令上の保存期間の目安', [
    '労働基準法 109 条：雇入れ等の重要書類は 5 年（当分の間 3 年）',
    '本システムでは長い方に合わせ、運用ルールで 5 年以上と定めるのが良いと想定する',
  ], C.navy2, 'EEF2F7', 12);
  src(s, 'S17 S18 S22 S23 S24 L11');
}

// ───────── 23. 制約と代替策 ─────────
{
  const s = base('不可のもの・制約と、E1 の範囲での代替策', '制約事項');
  table(s, [
    ['項目', '判定', 'E1 の範囲での扱い', '実現に必要なもの'],
    ['電子署名による契約締結', J.ng(), '本人のサインインによる合意記録＋PDF 保存。署名原本は印刷で対応', '電子署名サービスの契約＋Premium コネクタ'],
    ['Word 形式での書類差し込み', J.ng(), 'HTML テンプレート→PDF（レイアウトの自由度は Word より低い）', 'Power Automate Premium 等'],
    ['列（項目）単位のデータ権限', J.ng(), '機微情報を別リストに分割し、画面の表示設定と組み合わせる', 'Dataverse（Premium）'],
    ['社外（退職済み）の応募者のアプリ利用', J.ng(), 'Microsoft Forms（社外から回答可）で受け付け、フローで案件化', '各ゲストへの Power Apps ライセンス／Power Pages'],
    ['保持ポリシー・長期監査ログ', J.ng(), '削除権限なし＋バージョン管理＋月次の監査ログ出力', 'E3／E5、Audit (Premium)'],
    ['AI による要約・判定支援', J.ng(), '使わない（判定は規則＋人事の判断）', 'AI Builder／Copilot Studio 等'],
    ['案件数の上限', J.mid('△ 制約'), '一意の権限は推奨 5,000／リスト。年度ごとに件数を監視し、超える見込みならリストを分割', '—'],
    ['フローの要求数', J.mid('△ 制約'), '6,000 要求／人／日。画面からのフローは起動者の枠、定期処理は複数のサービスアカウントに分散', 'Process ライセンス等'],
  ], 0.5, 1.2, 12.3, [2.9, 1.3, 5.0, 3.1], { fontSize: 11, h: 5.2 });
  src(s, 'S01 S02 S03 S05 S15 S22 S23 S30 S36');
}

// ───────── 24. 構築の進め方 ─────────
{
  const s = base('構築の進め方（目安）', '計画');
  const ph = [
    ['1. 要件の確定', '2 週', '規程・書類様式・期限日数・ロールの確定。法務・労務の確認'],
    ['2. 基盤の構築', '2 週', 'サイト・リスト 19・ライブラリ 3・権限・マスタ投入'],
    ['3. 画面の構築', '4 週', '応募ポータル・管理コンソール・項目表示設定'],
    ['4. フローの構築', '4 週', 'F01〜F12、書類テンプレート 5 種'],
    ['5. 試験', '3 週', '単体・結合・権限（見えてはいけない人に見えないか）・期限計算'],
    ['6. 試行・本番', '3 週', '1 拠点で試行 → 全社展開、操作説明'],
  ];
  ph.forEach((p, i) => {
    const y = 1.3 + i * 0.85;
    s.addShape(pptx.ShapeType.rect, { x: 0.5, y, w: 3.0, h: 0.7, fill: { color: C.navy2 }, line: { color: C.navy2 } });
    text(s, p[0], 0.6, y + 0.12, 2.9, 0.45, { fontSize: 14, bold: true, color: C.white, valign: 'middle' });
    s.addShape(pptx.ShapeType.rect, { x: 3.5, y, w: 1.1, h: 0.7, fill: { color: C.goldL }, line: { color: C.goldL } });
    text(s, p[1], 3.5, y + 0.12, 1.1, 0.45, { fontSize: 14, bold: true, color: C.gold, align: 'center', valign: 'middle' });
    s.addShape(pptx.ShapeType.rect, { x: 4.6, y, w: 8.2, h: 0.7, fill: { color: 'F7F9FB' }, line: { color: 'E1E6EE' } });
    text(s, p[2], 4.75, y + 0.12, 8.0, 0.45, { fontSize: 12.5, valign: 'middle' });
  });
  text(s, '合計 約 18 週の想定。期間は要件確定の状況と担当者の体制で変わる。実施対応者は情報システム部門の確認と指示の上で行う。', 0.5, 6.45, 12.3, 0.35, { fontSize: 11, color: C.gray });
}

// ───────── 25. 出典 ─────────
{
  const s = base('主な出典（全件と確認内容は別冊 第15章）', '出典');
  const pick = sources.filter((x) => ['S01', 'S03', 'S04', 'S05', 'S06', 'S13', 'S15', 'S22', 'S23', 'L02', 'L04', 'L06', 'L08', 'L09'].includes(x.id));
  table(s, [['No', '資料名', 'URL']].concat(pick.map((x) => [x.id, x.title, { text: x.url, options: { hyperlink: { url: x.url }, color: '1F5FA8', fontSize: 9 } }])), 0.5, 1.2, 12.3, [0.6, 4.6, 7.1], { fontSize: 10, h: 5.3 });
  text(s, `確認日：${CHECKED}（各 URL の応答と該当箇所を確認）`, 0.5, 6.62, 12.3, 0.3, { fontSize: 10, color: C.gray });
}

pptx.writeFile({ fileName: OUT }).then((f) => console.log('written', f, 'slides', pageNo));
