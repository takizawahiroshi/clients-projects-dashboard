const PptxGenJS = require("pptxgenjs");
const pptx = new PptxGenJS();

// ── カラーパレット（DI ブランド × ミッドナイトエグゼクティブ） ──
const C = {
  navy:    "1E2761",  // 主背景（タイトル・セクション）
  red:     "C0392B",  // DI アクセント赤
  blue:    "1971C2",  // DI アクセント青
  ice:     "CADCFC",  // 薄いブルー（サブテキスト）
  light:   "F0F4FF",  // 本文スライド背景
  white:   "FFFFFF",
  gray:    "6B7280",
  darkTxt: "1E293B",
  // カテゴリカラー（v4 xlsx と統一）
  cat1:    "E74C3C",  // 集客
  cat2:    "E67E22",  // 転換
  cat3:    "16A085",  // 分析
  cat4:    "8E44AD",  // 運用
  cat5:    "C0392B",  // ブランド
};

// ── スライドサイズ（16:9） ──
pptx.layout = "LAYOUT_WIDE";

// ══════════════════════════════════════════
// ヘルパー関数
// ══════════════════════════════════════════

// 左上隅のロゴ帯（全スライド共通フッター）
function addFooter(slide, light = false) {
  const tc = light ? C.gray : C.ice;
  // 左ライン
  slide.addShape(pptx.ShapeType.rect, {
    x: 0, y: "92%", w: "100%", h: "8%",
    fill: { color: light ? "E5EAF5" : C.navy },
    line: { type: "none" },
  });
  slide.addText("Digital Identity", {
    x: 0.3, y: "93%", w: 3, h: "5%",
    fontSize: 9, bold: true,
    color: light ? C.navy : C.white,
  });
  slide.addText("顧客課題診断ダッシュボード v4/v5", {
    x: 0, y: "93%", w: "100%", h: "5%",
    fontSize: 9, color: light ? C.gray : C.ice,
    align: "right", margin: [0, 0.3, 0, 0],
  });
}

// セクション見出しブロック
function sectionTitle(slide, text, x, y, w = 4, color = C.navy) {
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w, h: 0.45,
    fill: { color },
    line: { type: "none" },
    rectRadius: 0.05,
  });
  slide.addText(text, {
    x, y, w, h: 0.45,
    fontSize: 13, bold: true, color: C.white,
    align: "center", valign: "middle",
  });
}

// カード（角丸矩形＋ヘッダー色）
function card(slide, x, y, w, h, headerColor, headerText, bodyLines) {
  // 外枠
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w, h,
    fill: { color: C.white },
    line: { color: "DDE3F0", width: 1 },
    rectRadius: 0.08,
  });
  // ヘッダー帯
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w, h: 0.38,
    fill: { color: headerColor },
    line: { type: "none" },
    rectRadius: 0.08,
  });
  // ヘッダーテキスト
  slide.addText(headerText, {
    x: x + 0.12, y, w: w - 0.12, h: 0.38,
    fontSize: 11, bold: true, color: C.white,
    valign: "middle",
  });
  // 本文
  if (bodyLines && bodyLines.length) {
    const paraLines = bodyLines.map(t => ({
      text: "· " + t,
      options: { fontSize: 10, color: C.darkTxt, breakLine: true },
    }));
    slide.addText(paraLines, {
      x: x + 0.12, y: y + 0.42, w: w - 0.24, h: h - 0.48,
      valign: "top",
    });
  }
}

// ステップブロック（プロセスフロー用）
function stepBlock(slide, x, y, num, title, desc, color) {
  const w = 1.7, h = 2.5;
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w, h,
    fill: { color: C.white },
    line: { color, width: 2 },
    rectRadius: 0.1,
  });
  // 番号円
  slide.addShape(pptx.ShapeType.ellipse, {
    x: x + (w - 0.5) / 2, y: y - 0.25, w: 0.5, h: 0.5,
    fill: { color },
    line: { type: "none" },
  });
  slide.addText(String(num), {
    x: x + (w - 0.5) / 2, y: y - 0.25, w: 0.5, h: 0.5,
    fontSize: 14, bold: true, color: C.white,
    align: "center", valign: "middle",
  });
  slide.addText(title, {
    x: x + 0.1, y: y + 0.35, w: w - 0.2, h: 0.5,
    fontSize: 11, bold: true, color,
    align: "center", valign: "middle",
  });
  slide.addText(desc, {
    x: x + 0.1, y: y + 0.9, w: w - 0.2, h: h - 1.0,
    fontSize: 9, color: C.gray,
    align: "left", valign: "top",
  });
}

// ══════════════════════════════════════════
// Slide 1: タイトル
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.navy };

  // DI ロゴ風 2×2 ドット
  const dots = [
    [0.35, 0.35, C.red],  [0.60, 0.35, C.blue],
    [0.35, 0.60, C.blue], [0.60, 0.60, C.red],
  ];
  dots.forEach(([x, y, c]) => {
    s.addShape(pptx.ShapeType.rect, {
      x, y, w: 0.2, h: 0.2,
      fill: { color: c }, line: { type: "none" }, rectRadius: 0.02,
    });
  });
  s.addText("Digital Identity", {
    x: 0.88, y: 0.3, w: 3, h: 0.5,
    fontSize: 14, bold: true, color: C.white,
  });

  // タイトル
  s.addText("顧客課題診断\nダッシュボード", {
    x: 1.0, y: 1.4, w: 8.0, h: 2.0,
    fontSize: 44, bold: true, color: C.white,
    charSpacing: 1,
  });

  // サブタイトル
  s.addShape(pptx.ShapeType.rect, {
    x: 1.0, y: 3.5, w: 5.5, h: 0.05,
    fill: { color: C.red }, line: { type: "none" },
  });
  s.addText("ヒアリング → 分析手法選定 → サービス提案を支援する意思決定ツール", {
    x: 1.0, y: 3.65, w: 8.0, h: 0.5,
    fontSize: 14, color: C.ice,
  });

  // バッジ群
  [
    ["v4 Excel", C.blue],
    ["v5 HTML", C.red],
    ["30課題項目", "16A085"],
  ].forEach(([label, color], i) => {
    s.addShape(pptx.ShapeType.rect, {
      x: 1.0 + i * 2.0, y: 4.4, w: 1.7, h: 0.38,
      fill: { color }, line: { type: "none" }, rectRadius: 0.19,
    });
    s.addText(label, {
      x: 1.0 + i * 2.0, y: 4.4, w: 1.7, h: 0.38,
      fontSize: 11, bold: true, color: C.white,
      align: "center", valign: "middle",
    });
  });

  // 右側装飾ライン
  for (let i = 0; i < 5; i++) {
    s.addShape(pptx.ShapeType.rect, {
      x: 8.8, y: 0.4 + i * 1.2, w: 0.15, h: 0.8,
      fill: { color: i % 2 === 0 ? C.red : C.blue },
      line: { type: "none" }, rectRadius: 0.07,
    });
  }
}

// ══════════════════════════════════════════
// Slide 2: ツール概要
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.light };
  addFooter(s, true);

  sectionTitle(s, "このツールについて", 0.4, 0.25, 3.5);

  s.addText("営業・アナリストが顧客課題をヒアリングした際に、\n適切な分析手法とサービスを迅速に提案できる意思決定支援ツールです。", {
    x: 0.4, y: 0.85, w: 9.2, h: 0.9,
    fontSize: 13, color: C.darkTxt, lineSpacingMultiple: 1.4,
  });

  // 3つの特徴カード
  const features = [
    { icon: "📋", title: "体系的な\nヒアリング", desc: "5カテゴリ・30課題項目で\n顧客の問題を漏れなく把握" },
    { icon: "🔄", title: "自動\nマッピング", desc: "課題→分析手法→推奨サービス\nまでを自動でひも付け" },
    { icon: "📊", title: "リアルタイム\n集計", desc: "入力と同時にダッシュボードが\n更新、提案方針を即座に提示" },
  ];
  features.forEach(({ icon, title, desc }, i) => {
    const x = 0.4 + i * 3.1;
    s.addShape(pptx.ShapeType.rect, {
      x, y: 1.95, w: 2.8, h: 3.0,
      fill: { color: C.white },
      line: { color: "C7D2F0", width: 1 },
      rectRadius: 0.12,
    });
    s.addShape(pptx.ShapeType.ellipse, {
      x: x + 1.0, y: 2.05, w: 0.8, h: 0.8,
      fill: { color: C.navy }, line: { type: "none" },
    });
    s.addText(icon, {
      x: x + 1.0, y: 2.05, w: 0.8, h: 0.8,
      fontSize: 20, align: "center", valign: "middle",
    });
    s.addText(title, {
      x: x + 0.1, y: 3.0, w: 2.6, h: 0.65,
      fontSize: 13, bold: true, color: C.navy,
      align: "center", valign: "middle",
    });
    s.addText(desc, {
      x: x + 0.15, y: 3.7, w: 2.5, h: 1.1,
      fontSize: 10, color: C.gray,
      align: "center", lineSpacingMultiple: 1.4,
    });
  });

  // 提供形式バナー
  s.addShape(pptx.ShapeType.rect, {
    x: 0.4, y: 5.1, w: 9.2, h: 0.58,
    fill: { color: C.navy }, line: { type: "none" }, rectRadius: 0.08,
  });
  s.addText("提供形式  📊 Excel ダッシュボード（v4）   🌐 HTML ヒアリングアプリ（v5）", {
    x: 0.6, y: 5.1, w: 9.0, h: 0.58,
    fontSize: 12, bold: true, color: C.white, valign: "middle",
  });
}

// ══════════════════════════════════════════
// Slide 3: 商談での使い方フロー
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.light };
  addFooter(s, true);

  sectionTitle(s, "商談での使い方 — 5ステップ", 0.4, 0.25, 4.0);

  const steps = [
    { num: 1, title: "ヒアリング",   color: C.blue,
      desc: "01_顧客ヒアリングシートに顧客名・業界・課題・保有データを記録。商談中にリアルタイムで入力できます。" },
    { num: 2, title: "課題分類",     color: "16A085",
      desc: "ダッシュボードで5カテゴリの選択数を自動集計。優先順位を顧客と合意してから次のステップへ進みます。" },
    { num: 3, title: "分析設計",     color: "8E44AD",
      desc: "02_分析手法マッピングシートを参照し、課題に対応する分析手法・必要データ・実施期間を選定します。" },
    { num: 4, title: "サービス提案", color: C.red,
      desc: "03_サービス一覧から課題に対応する推奨サービスを選択。類似業界の事例を交えて具体的に提案します。" },
    { num: 5, title: "提案書作成",   color: C.navy,
      desc: "各シートの情報を元に提案資料を作成。課題整理・施策内容・スケジュール・費用概算を盛り込みます。" },
  ];

  const rh = 0.84, ry0 = 0.85;
  steps.forEach(({ num, title, desc, color }, i) => {
    const ry = ry0 + i * (rh + 0.08);
    // 行背景
    s.addShape(pptx.ShapeType.rect, {
      x: 0.3, y: ry, w: 9.4, h: rh,
      fill: { color: C.white }, line: { color: "DDE3F0", width: 1 }, rectRadius: 0.08,
    });
    // 左カラーブロック
    s.addShape(pptx.ShapeType.rect, {
      x: 0.3, y: ry, w: 1.5, h: rh,
      fill: { color }, line: { type: "none" }, rectRadius: 0.08,
    });
    // ステップ番号
    s.addText(`STEP ${num}`, {
      x: 0.3, y: ry, w: 1.5, h: rh * 0.45,
      fontSize: 9, bold: true, color: "CADCFC",
      align: "center", valign: "bottom",
    });
    // タイトル
    s.addText(title, {
      x: 0.3, y: ry + rh * 0.44, w: 1.5, h: rh * 0.56,
      fontSize: 14, bold: true, color: C.white,
      align: "center", valign: "top",
    });
    // 説明
    s.addText(desc, {
      x: 2.0, y: ry + 0.1, w: 7.5, h: rh - 0.2,
      fontSize: 11, color: C.darkTxt, valign: "middle", lineSpacingMultiple: 1.4,
    });
  });
}

// ══════════════════════════════════════════
// Slide 4: 課題カテゴリ一覧
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.light };
  addFooter(s, true);

  sectionTitle(s, "課題カテゴリ — 5分類 30項目", 0.4, 0.25, 4.2);

  const cats = [
    { color: C.cat1, icon: "📡", name: "集客課題", count: 5,
      items: ["SEO順位が低い・下がった", "アクセス数が少ない・減少", "指名検索以外の流入がない", "広告のCPA・CPOが高い", "新規顧客の獲得が停滞"] },
    { color: C.cat2, icon: "🔄", name: "転換課題", count: 5,
      items: ["CVRが低い・改善しない", "UI/UXに問題がある", "LP・サイトの改善点が不明", "コンバージョンが頭打ち", "カート離脱率が高い"] },
    { color: C.cat3, icon: "📊", name: "分析・戦略課題", count: "10★",
      items: ["データはあるが活用できていない", "施策の効果測定ができていない", "どの施策に注力すべきか不明", "競合分析が必要（NEW）", "KPI設定ができていない（NEW）"] },
    { color: C.cat4, icon: "⚙️", name: "運用課題", count: 5,
      items: ["社内リソースが不足", "工数・コストを削減したい", "インハウス化を進めたい", "属人化を解消したい", "ツールを使いこなせない"] },
    { color: C.cat5, icon: "🎨", name: "ブランド・コンテンツ", count: 5,
      items: ["ブランド認知度が低い", "コンテンツ制作が追いつかない", "オウンドメディアを始めたい", "SNSエンゲージメントが低い", "クリエイティブの質を上げたい"] },
  ];

  // 上段3枚・下段2枚（中央揃え）― コンテンツに合わせた高さ
  const cw = 3.0, ch = 1.65;
  cats.forEach(({ color, icon, name, count, items }, i) => {
    let x, y;
    if (i < 3) {
      x = 0.3 + i * 3.2; y = 0.88;
    } else {
      x = 1.85 + (i - 3) * 3.2; y = 2.72;
    }
    card(s, x, y, cw, ch, color, `${icon}  ${name}  [${count}項目]`, items);
  });

  // 合計バナー
  s.addShape(pptx.ShapeType.rect, {
    x: 0.3, y: 4.52, w: 9.4, h: 0.55,
    fill: { color: C.navy }, line: { type: "none" }, rectRadius: 0.08,
  });
  s.addText("合計 30 課題項目　うち v4 アップデートで分析・戦略課題を 5 → 10 項目に拡張", {
    x: 0.5, y: 4.52, w: 9.2, h: 0.55,
    fontSize: 12, bold: true, color: C.white, valign: "middle", align: "center",
  });
}

// ══════════════════════════════════════════
// Slide 5: v4 新機能 — 分析・戦略課題
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.navy };
  addFooter(s, false);

  s.addText("v4 アップデート", {
    x: 0.5, y: 0.25, w: 5, h: 0.4,
    fontSize: 11, bold: true, color: C.red,
  });
  s.addText("分析・戦略課題 5 → 10 項目に拡張", {
    x: 0.5, y: 0.6, w: 9, h: 0.7,
    fontSize: 26, bold: true, color: C.white,
  });

  // 左：既存5項目
  s.addShape(pptx.ShapeType.rect, {
    x: 0.4, y: 1.5, w: 4.4, h: 3.8,
    fill: { color: "253370" }, line: { type: "none" }, rectRadius: 0.1,
  });
  s.addText("既存 5 項目", {
    x: 0.5, y: 1.55, w: 4.2, h: 0.45,
    fontSize: 12, bold: true, color: C.ice, valign: "middle",
  });
  [
    "データはあるが活用できていない",
    "施策の効果測定ができていない",
    "どの施策に注力すべきか不明",
    "競合分析ができていない",
    "意思決定に時間がかかる",
  ].forEach((t, i) => {
    s.addText("✓  " + t, {
      x: 0.55, y: 2.1 + i * 0.58, w: 4.0, h: 0.5,
      fontSize: 11, color: C.ice,
    });
  });

  // 矢印
  s.addText("＋", {
    x: 4.72, y: 3.1, w: 0.55, h: 0.55,
    fontSize: 28, bold: true, color: C.red,
    align: "center", valign: "middle",
  });

  // 右：追加5項目（NEWバッジ付き）
  s.addShape(pptx.ShapeType.rect, {
    x: 5.2, y: 1.5, w: 4.4, h: 3.8,
    fill: { color: "1A3A2A" }, line: { color: C.cat3, width: 2 }, rectRadius: 0.1,
  });
  // NEWバッジ
  s.addShape(pptx.ShapeType.rect, {
    x: 5.3, y: 1.55, w: 1.1, h: 0.38,
    fill: { color: C.cat3 }, line: { type: "none" }, rectRadius: 0.19,
  });
  s.addText("NEW", {
    x: 5.3, y: 1.55, w: 1.1, h: 0.38,
    fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle",
  });
  s.addText("追加 5 項目", {
    x: 6.5, y: 1.55, w: 3.0, h: 0.38,
    fontSize: 12, bold: true, color: "00DDAA",
  });
  [
    "競合分析が必要",
    "市場調査が不足",
    "KPI設定ができていない",
    "ROI計測ができていない",
    "予算配分が不明確",
  ].forEach((t, i) => {
    s.addShape(pptx.ShapeType.rect, {
      x: 5.3, y: 2.1 + i * 0.57, w: 0.22, h: 0.22,
      fill: { color: C.cat3 }, line: { type: "none" }, rectRadius: 0.04,
    });
    s.addText(t, {
      x: 5.6, y: 2.08 + i * 0.57, w: 3.8, h: 0.42,
      fontSize: 11, color: "AAFFDD",
    });
  });

  // 下部メモ
  s.addText("Excel の行番号: C23:C32（COUNTA 集計範囲も連動更新済み）", {
    x: 0.5, y: 5.4, w: 9.5, h: 0.4,
    fontSize: 10, color: C.gray, italic: true,
  });
}

// ══════════════════════════════════════════
// Slide 6: ダッシュボード機能
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.light };
  addFooter(s, true);

  sectionTitle(s, "ダッシュボード機能 — 自動集計と推奨アクション", 0.4, 0.25, 6.0);

  // 左：ダッシュボード概念図
  const sections = [
    { label: "顧客基本情報", color: C.blue, items: ["顧客名・業界・担当者・日付\n01_ヒアリングシートから自動転記"] },
    { label: "選択された課題", color: "16A085", items: ["5カテゴリ別に選択数を自動カウント\n優先度欄に手動入力可"] },
    { label: "推奨アクション", color: C.red, items: ["優先度高・次のステップ・提案方針\n課題内容に応じて自動切り替え"] },
    { label: "データ保有状況", color: "8E44AD", items: ["GA4・GSC・広告・CRM・売上\n✓入力で ✓/✗ を自動表示"] },
  ];
  sections.forEach(({ label, color, items }, i) => {
    const y = 0.95 + i * 1.12;
    s.addShape(pptx.ShapeType.rect, {
      x: 0.3, y, w: 0.08, h: 0.85,
      fill: { color }, line: { type: "none" },
    });
    s.addText(label, {
      x: 0.5, y, w: 4.2, h: 0.36,
      fontSize: 11, bold: true, color: C.navy,
    });
    s.addText(items[0], {
      x: 0.5, y: y + 0.36, w: 4.2, h: 0.55,
      fontSize: 10, color: C.gray, lineSpacingMultiple: 1.3,
    });
  });

  // 右：数式サンプル表示
  s.addShape(pptx.ShapeType.rect, {
    x: 5.2, y: 0.85, w: 4.5, h: 4.65,
    fill: { color: C.navy }, line: { type: "none" }, rectRadius: 0.1,
  });
  s.addText("COUNTA 集計数式（自動更新）", {
    x: 5.35, y: 0.92, w: 4.2, h: 0.38,
    fontSize: 10, bold: true, color: C.ice,
  });
  const formulas = [
    ["集客課題",        "=COUNTA(C11:C15)",      C.cat1],
    ["転換課題",        "=COUNTA(C17:C21)",      C.cat2],
    ["分析・戦略課題",  "=COUNTA(C23:C32)",      C.cat3],
    ["運用課題",        "=COUNTA(C34:C38)",      C.cat4],
    ["ブランド課題",    "=COUNTA(C40:C44)",      C.cat5],
  ];
  formulas.forEach(([label, formula, color], i) => {
    s.addShape(pptx.ShapeType.rect, {
      x: 5.3, y: 1.42 + i * 0.68, w: 0.1, h: 0.48,
      fill: { color }, line: { type: "none" },
    });
    s.addText(label, {
      x: 5.5, y: 1.42 + i * 0.68, w: 2.1, h: 0.48,
      fontSize: 10, color: C.ice, valign: "middle",
    });
    s.addText(formula, {
      x: 7.65, y: 1.42 + i * 0.68, w: 1.9, h: 0.48,
      fontSize: 9, color: "AAFFDD", fontFace: "Consolas", valign: "middle",
    });
  });
  s.addText("入力→集計→推奨アクション まで全自動", {
    x: 5.35, y: 4.85, w: 4.2, h: 0.4,
    fontSize: 10, bold: true, color: C.red, align: "center",
  });
}

// ══════════════════════════════════════════
// Slide 7: 推奨サービス一覧
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.light };
  addFooter(s, true);

  sectionTitle(s, "推奨サービス一覧", 0.4, 0.25, 3.0);

  // Digital Marketing 列
  s.addShape(pptx.ShapeType.rect, {
    x: 0.3, y: 0.82, w: 4.7, h: 0.38,
    fill: { color: C.blue }, line: { type: "none" }, rectRadius: 0.06,
  });
  s.addText("Digital Marketing", {
    x: 0.3, y: 0.82, w: 4.7, h: 0.38,
    fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle",
  });

  const dmServices = [
    ["📣", "AD事業",         "Google/Meta広告運用・CPA改善"],
    ["🔍", "SEO事業",        "検索順位向上・コンテンツ施策"],
    ["✍️", "CONTENTS事業",   "KW調査〜記事制作〜納品"],
    ["🎯", "AD CREATIVE事業", "LP・バナー高速PDCA"],
    ["🖥", "CREATIVE事業",   "CVR重視のサイト制作"],
    ["💬", "SNS/PR事業",     "Instagram/TikTok運用代行"],
  ];
  dmServices.forEach(([icon, name, desc], i) => {
    const row = Math.floor(i / 2), col = i % 2;
    const x = 0.3 + col * 2.4, y = 1.3 + row * 1.0;
    s.addShape(pptx.ShapeType.rect, {
      x, y, w: 2.25, h: 0.88,
      fill: { color: C.white }, line: { color: "C7D2F0", width: 1 }, rectRadius: 0.07,
    });
    s.addText(icon + "  " + name, {
      x: x + 0.1, y: y + 0.06, w: 2.05, h: 0.35,
      fontSize: 10, bold: true, color: C.navy,
    });
    s.addText(desc, {
      x: x + 0.1, y: y + 0.42, w: 2.05, h: 0.4,
      fontSize: 9, color: C.gray,
    });
  });

  // Marketing DX 列
  s.addShape(pptx.ShapeType.rect, {
    x: 5.3, y: 0.82, w: 4.3, h: 0.38,
    fill: { color: C.cat3 }, line: { type: "none" }, rectRadius: 0.06,
  });
  s.addText("Marketing DX", {
    x: 5.3, y: 0.82, w: 4.3, h: 0.38,
    fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle",
  });

  const dxServices = [
    ["🗺", "コンサルティング事業", "KPI設計〜全体戦略立案"],
    ["⚡", "DXコンサルティング", "ダッシュボード構築・自動化"],
    ["📈", "DATA事業",          "GA4・広告データ統合・BIツール"],
    ["🏠", "インハウス支援",     "スキルギャップ分析〜育成"],
  ];
  dxServices.forEach(([icon, name, desc], i) => {
    const y = 1.3 + i * 1.0;
    s.addShape(pptx.ShapeType.rect, {
      x: 5.3, y, w: 4.15, h: 0.88,
      fill: { color: C.white }, line: { color: "BBDDD0", width: 1 }, rectRadius: 0.07,
    });
    s.addText(icon + "  " + name, {
      x: 5.4, y: y + 0.06, w: 3.95, h: 0.35,
      fontSize: 10, bold: true, color: C.cat3,
    });
    s.addText(desc, {
      x: 5.4, y: y + 0.42, w: 3.95, h: 0.4,
      fontSize: 9, color: C.gray,
    });
  });
}

// ══════════════════════════════════════════
// Slide 8: HTML アプリ（v5）
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.light };
  addFooter(s, true);

  sectionTitle(s, "HTML ヒアリングアプリ v5 — ブラウザで完結", 0.4, 0.25, 5.5);

  // 左：機能説明
  const steps5 = [
    { step: "STEP 1", label: "基本情報入力",  desc: "顧客名・業界・日程・回答種別を入力" },
    { step: "STEP 2", label: "課題カテゴリ選択", desc: "5カテゴリから該当するものをすべて選択" },
    { step: "STEP 3", label: "課題の詳細",    desc: "カテゴリ内30項目から複数選択＋自由記述" },
    { step: "STEP 4", label: "深掘り診断",    desc: "回答あり/未確認で分岐。情報収集手法を提示" },
    { step: "STEP 5", label: "確認・出力",    desc: "内容確認 → 提案書・推奨サービスを自動表示" },
  ];
  steps5.forEach(({ step, label, desc }, i) => {
    s.addShape(pptx.ShapeType.rect, {
      x: 0.3, y: 0.9 + i * 0.88, w: 0.9, h: 0.68,
      fill: { color: C.navy }, line: { type: "none" }, rectRadius: 0.06,
    });
    s.addText(step, {
      x: 0.3, y: 0.9 + i * 0.88, w: 0.9, h: 0.68,
      fontSize: 8, bold: true, color: C.ice, align: "center", valign: "middle",
    });
    s.addText(label, {
      x: 1.3, y: 0.9 + i * 0.88, w: 4.0, h: 0.35,
      fontSize: 11, bold: true, color: C.navy,
    });
    s.addText(desc, {
      x: 1.3, y: 1.22 + i * 0.88, w: 4.0, h: 0.35,
      fontSize: 10, color: C.gray,
    });
  });

  // 右：特徴バッジ
  s.addShape(pptx.ShapeType.rect, {
    x: 5.8, y: 0.85, w: 3.8, h: 4.7,
    fill: { color: C.navy }, line: { type: "none" }, rectRadius: 0.12,
  });
  s.addText("v5 の特徴", {
    x: 5.9, y: 0.95, w: 3.6, h: 0.45,
    fontSize: 13, bold: true, color: C.white,
  });
  const features5 = [
    ["🌐", "インターネット接続不要", "file:// で開くだけ"],
    ["📋", "提案書を自動生成",       "診断データから即時組み立て"],
    ["🛠", "推奨サービスを優先度表示","課題数との関連度 % を算出"],
    ["📄", "詳細レポートを自動生成", "ヒアリング記録を一覧表示"],
  ];
  features5.forEach(([icon, title, sub], i) => {
    s.addText(icon + "  " + title, {
      x: 5.95, y: 1.55 + i * 0.9, w: 3.5, h: 0.38,
      fontSize: 11, bold: true, color: C.white,
    });
    s.addText("    " + sub, {
      x: 5.95, y: 1.92 + i * 0.9, w: 3.5, h: 0.35,
      fontSize: 9, color: C.ice,
    });
  });
}

// ══════════════════════════════════════════
// Slide 9: カスタマイズ方法
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.light };
  addFooter(s, true);

  sectionTitle(s, "カスタマイズ方法 — 別案件への転用", 0.4, 0.25, 4.5);

  // 2カラム
  const leftItems = [
    { title: "課題項目を追加する", color: C.blue,
      steps: ["create_dashboard.py の challenges リストに項目を追記",
              "add_dashboard_sheet.py の end_row を更新",
              "recalc.py で数式エラーが 0 件であることを確認"] },
    { title: "集計範囲を調整する", color: "16A085",
      steps: ["add_dashboard_sheet.py の categories リストを更新",
              "start_row / end_row を正しい行番号に設定",
              "data_sources の行番号も連動して確認"] },
  ];
  leftItems.forEach(({ title, color, steps }, i) => {
    const y = 0.9 + i * 2.3;
    s.addShape(pptx.ShapeType.rect, {
      x: 0.3, y, w: 4.5, h: 2.1,
      fill: { color: C.white }, line: { color, width: 2 }, rectRadius: 0.1,
    });
    s.addShape(pptx.ShapeType.rect, {
      x: 0.3, y, w: 4.5, h: 0.42,
      fill: { color }, line: { type: "none" }, rectRadius: 0.1,
    });
    s.addText(title, {
      x: 0.45, y, w: 4.2, h: 0.42,
      fontSize: 11, bold: true, color: C.white, valign: "middle",
    });
    steps.forEach((step, j) => {
      s.addShape(pptx.ShapeType.ellipse, {
        x: 0.42, y: y + 0.55 + j * 0.52, w: 0.22, h: 0.22,
        fill: { color }, line: { type: "none" },
      });
      s.addText(String(j + 1), {
        x: 0.42, y: y + 0.55 + j * 0.52, w: 0.22, h: 0.22,
        fontSize: 8, bold: true, color: C.white, align: "center", valign: "middle",
      });
      s.addText(step, {
        x: 0.72, y: y + 0.53 + j * 0.52, w: 3.9, h: 0.42,
        fontSize: 10, color: C.darkTxt, valign: "middle",
      });
    });
  });

  // 右：コード例
  s.addShape(pptx.ShapeType.rect, {
    x: 5.1, y: 0.85, w: 4.55, h: 4.65,
    fill: { color: C.navy }, line: { type: "none" }, rectRadius: 0.1,
  });
  s.addText("実行コマンド（PowerShell）", {
    x: 5.2, y: 0.92, w: 4.3, h: 0.38,
    fontSize: 10, bold: true, color: C.ice,
  });
  const cmds = [
    "# Step 1: 基本シート生成",
    "python create_dashboard.py",
    "",
    "# Step 2: ダッシュボード追加",
    "python add_dashboard_sheet.py",
    "",
    "# Step 3: 数式再計算",
    "python recalc.py \\",
    "  analysis_dashboard_with_dashboard.xlsx 45",
    "",
    "# 期待出力",
    '{ "status": "success",',
    '  "total_errors": 0,',
    '  "total_formulas": 22 }',
  ];
  s.addText(cmds.join("\n"), {
    x: 5.2, y: 1.38, w: 4.3, h: 4.0,
    fontSize: 8.5, color: "AAFFDD", fontFace: "Consolas",
    lineSpacingMultiple: 1.5,
    valign: "top",
  });
}

// ══════════════════════════════════════════
// Slide 10: ネクストステップ（結び）
// ══════════════════════════════════════════
{
  const s = pptx.addSlide();
  s.background = { color: C.navy };

  // 上部カラーバー
  s.addShape(pptx.ShapeType.rect, {
    x: 0, y: 0, w: "100%", h: 0.12,
    fill: { color: C.red }, line: { type: "none" },
  });

  s.addText("ネクストステップ", {
    x: 0.5, y: 0.4, w: 9, h: 0.6,
    fontSize: 11, bold: true, color: C.red,
  });
  s.addText("このツールを導入して\n商談品質を高めましょう", {
    x: 0.5, y: 0.9, w: 9, h: 1.4,
    fontSize: 30, bold: true, color: C.white, charSpacing: 0.5,
  });

  // 3ステップカード
  const nexts = [
    { num: "01", title: "ファイルをダウンロード", desc: "Excel ダッシュボード（v4）または HTML アプリ（v5）を取得して社内共有", color: C.blue },
    { num: "02", title: "次の商談で使ってみる", desc: "01_顧客ヒアリングシートを埋めながら商談を進め、ダッシュボードで即座に提案方針を確認", color: "16A085" },
    { num: "03", title: "自社向けにカスタマイズ", desc: "課題項目・サービス一覧・カラーを自社に合わせて調整し、オリジナル版として活用", color: C.red },
  ];
  nexts.forEach(({ num, title, desc, color }, i) => {
    const x = 0.4 + i * 3.1;
    s.addShape(pptx.ShapeType.rect, {
      x, y: 2.5, w: 2.85, h: 2.5,
      fill: { color: "253370" }, line: { color, width: 2 }, rectRadius: 0.12,
    });
    s.addText(num, {
      x: x + 0.15, y: 2.6, w: 1.0, h: 0.65,
      fontSize: 28, bold: true, color,
    });
    s.addText(title, {
      x: x + 0.15, y: 3.3, w: 2.55, h: 0.55,
      fontSize: 11, bold: true, color: C.white,
    });
    s.addText(desc, {
      x: x + 0.15, y: 3.88, w: 2.55, h: 1.0,
      fontSize: 9, color: C.ice, lineSpacingMultiple: 1.4,
    });
  });

  // フッター
  s.addShape(pptx.ShapeType.rect, {
    x: 0, y: 5.2, w: "100%", h: 0.9,
    fill: { color: "151E4A" }, line: { type: "none" },
  });
  s.addText("株式会社デジタルアイデンティティ  |  本社：東京都 恵比寿  |  大阪・福岡・札幌・名古屋 拠点  |  案件継続率 90% 以上", {
    x: 0.5, y: 5.25, w: 9.5, h: 0.42,
    fontSize: 9, color: C.ice, align: "center",
  });
  // DI ドット
  const dots10 = [
    [9.2, 5.4, C.red],  [9.45, 5.4, C.blue],
    [9.2, 5.65, C.blue],[9.45, 5.65, C.red],
  ];
  dots10.forEach(([x, y, c]) => {
    s.addShape(pptx.ShapeType.rect, {
      x, y, w: 0.18, h: 0.18,
      fill: { color: c }, line: { type: "none" }, rectRadius: 0.02,
    });
  });
}

// ── 保存 ──
pptx.writeFile({ fileName: "/home/claude/顧客課題診断ダッシュボード_v4.pptx" })
  .then(() => console.log("✅ PPTX 生成完了"))
  .catch(e => { console.error("❌ エラー:", e); process.exit(1); });
