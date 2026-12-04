// IPLメンバー向けの紹介資料（IPL標準フロー v1.2）を作る。
// 使い方（リポジトリの一番上で）：node tools/build/deck_ipl_members.js <出力.pptx>
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/root/.claude/skills/synced/e592ccf7-0a74-4018-9798-a3c1f17b50e9_d3c19d20-13f0-4b33-926a-3395a4da9b50/pptx/scripts/apply_theme.js");

const OUT = process.argv[2] || "deck_ipl_members.pptx";
const FLOW_PNG = "deliverables/IPL標準フロー_フローチャート_v1.2.png";
const THEME = {
  name: "IPL Flow",
  headFontFace: "Meiryo",
  bodyFontFace: "Meiryo",
  colors: {
    dk1: "1E2B33", lt1: "FFFFFF", dk2: "1F3A4D", lt2: "EEF3F5",
    accent1: "0F7C8C", accent2: "D9862B", accent3: "5B7083", accent4: "A9C7CF",
    accent5: "7A9A3A", accent6: "B4472F", hlink: "0F7C8C", folHlink: "5B7083",
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.title = "IPL標準フロー紹介（IPLメンバー向け）";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: THEME.colors.dk2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.9, w: 11.7, h: 1.8, fontSize: 40, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.95, w: 11.7, h: 1.8, fontSize: 20, color: C.accent4, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: THEME.colors.lt1 },
  margin: [0.5, 0.5, 0.6, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 12.1, h: 0.8, fontSize: 28, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { text: { text: "IPL標準フロー紹介（IPLメンバー向け）", options: { x: 0.6, y: 7.05, w: 6, h: 0.3, fontSize: 10, color: C.accent3, margin: 0 } } },
  ],
  slideNumber: { x: 12.2, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: C.accent3 },
});

const title = (s, t) => s.addText(t, { placeholder: "title" });
function card(s, name, x, y, w, h, fill) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill || C.background2 }, line: { color: fill || C.background2 }, objectName: name });
}
function circle(s, name, x, y, d, label, fill) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill || C.accent1 }, line: { color: fill || C.accent1 }, objectName: name });
  s.addText(label, { x, y, w: d, h: d, align: "center", valign: "middle", fontSize: d > 0.9 ? 24 : 16, bold: true, color: C.background1, margin: 0, isTextBox: true, objectName: name + "_t" });
}
function text(s, name, t, x, y, w, h, o) {
  s.addText(t, Object.assign({ x, y, w, h, fontSize: 14, color: C.text1, valign: "top", margin: 0, isTextBox: true, objectName: name }, o || {}));
}
function bullets(items, size) {
  return items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1, paraSpaceAfter: 6, fontSize: size || 14 } }));
}
function table(s, name, rows, x, y, w, colW, size) {
  const head = rows[0].map(t => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.accent1 } } }));
  const body = rows.slice(1).map(r => r.map(t => ({ text: t })));
  s.addTable([head, ...body], { x, y, w, colW, fontSize: size || 13, color: C.text1, border: { type: "solid", pt: 0.75, color: "C9D6DB" }, valign: "middle", margin: 0.06, objectName: name });
}

let s;
// ---------- 1 表紙
pres.addSection({ title: "はじめに" });
s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "はじめに" });
title(s, "IPL標準フローのご紹介");
s.addText("事業・研究の担当者が自らIPランドスケープを進め、\nIPL担当が伴走する進め方（v1.2）\nIPLメンバー向け　2026年12月", { placeholder: "body" });
s.addNotes("IPLメンバー向けに、IPL標準フロー v1.2 の考え方と、IPL担当の役割、今後お願いしたいことを紹介します。所要時間の目安は20〜25分です。");

// ---------- 2 今日お伝えしたいこと
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "はじめに" });
title(s, "今日お伝えしたい3つのこと");
const msgs = [
  ["1", "依頼を受けて調べる形から、伴走する形へ", "事業・研究の担当者が、自分で仮説を立て、確かめ、決める。IPL担当は2つの確認ポイントで品質を見る"],
  ["2", "調べる前に、仮説と決めることを置く", "「売れる・勝てる・儲かる・できそう」の4つの基準を1枚の仮説検証シートでつなぎ、調べる範囲を絞る"],
  ["3", "AIは作業を引き受け、判断は人が行う", "案内役のAIは問いかけて考えを引き出す。調べもの・検索式づくり・整理はAIに任せる"],
];
msgs.forEach((m, i) => {
  const y = 1.45 + i * 1.75;
  card(s, `msg_card_${i}`, 0.6, y, 12.1, 1.5);
  circle(s, `msg_num_${i}`, 0.9, y + 0.3, 0.9, m[0]);
  text(s, `msg_head_${i}`, m[1], 2.1, y + 0.22, 10.3, 0.5, { fontSize: 20, bold: true, color: C.text2 });
  text(s, `msg_body_${i}`, m[2], 2.1, y + 0.78, 10.3, 0.6, { fontSize: 15 });
});
s.addNotes("このあと、なぜ変えるのか、全体の流れ、IPL担当の役割、調査のルール、AIエージェント、お願いしたいことの順に説明します。");

// ---------- 3 なぜ変えるのか
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "はじめに" });
title(s, "なぜ進め方を変えるのか");
card(s, "why_before", 0.6, 1.4, 5.8, 4.1);
card(s, "why_after", 6.9, 1.4, 5.8, 4.1, "E3F1F2");
text(s, "why_note", "左は、依頼型で起きやすいと私たちが考えていることで、測った結果ではありません。パイロットで確かめます。", 0.6, 5.85, 12.1, 0.6, { fontSize: 14, color: C.accent3 });
text(s, "why_before_h", "起きやすいこと（依頼型）", 0.9, 1.6, 5.2, 0.5, { fontSize: 20, bold: true, color: C.accent6 });
s.addText(bullets([
  "「〇〇の特許動向を調べて」で始まり、何を決めるための調査かがあいまい",
  "読む量が増え続け、結論が出にくい",
  "結果が判断に使われたかが分からない",
  "事業・研究の側に、調べ方と考え方が残りにくい",
], 15), { x: 0.9, y: 2.25, w: 5.2, h: 3.0, valign: "top", color: C.text1, margin: 0, isTextBox: true, objectName: "why_before_b" });
text(s, "why_after_h", "このフローで目指すこと", 7.2, 1.6, 5.2, 0.5, { fontSize: 20, bold: true, color: C.accent1 });
s.addText(bullets([
  "お題 → 仮説 → 決めること（調査目的）の順に置いてから調べる",
  "確かめる仮説を選び、それ以外は「未確認」として先に進む",
  "判断メモ（Go／やめる）まで、本人が書く",
  "IPL担当は、作業ではなく確認と伴走に時間を使う",
], 15), { x: 7.2, y: 2.25, w: 5.2, h: 3.0, valign: "top", color: C.text1, margin: 0, isTextBox: true, objectName: "why_after_b" });
s.addNotes("左は、依頼型で起きやすいと私たちが考えていることです。定量的に測ったものではありません。パイロットで、本当にこう変わるかを確かめます。");

// ---------- 4 全体の流れ
pres.addSection({ title: "全体の流れ" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "全体の流れ" });
title(s, "全体の流れ：仮説を置いてから、検証ループで確かめる");
s.addImage({ path: FLOW_PNG, x: 0.6, y: 1.3, w: 8.2, h: 5.4, sizing: { type: "contain", w: 8.2, h: 5.4 }, altText: "IPL標準フローのフローチャート。STEP0〜3で仮説と調査目的を置き、STEP4〜7の検証ループで確かめ、STEP8で判断する", objectName: "flow_img" });
card(s, "flow_note", 9.1, 1.3, 3.6, 5.4);
s.addText([
  { text: "STEP0〜3", options: { bold: true, color: C.accent1, fontSize: 16, breakLine: true } },
  { text: "お題、顧客価値・事業の仮説、調査目的を置く（手元の情報と短い下調べ）", options: { fontSize: 14, breakLine: true } },
  { text: " ", options: { fontSize: 8, breakLine: true } },
  { text: "STEP4〜7", options: { bold: true, color: C.accent1, fontSize: 16, breakLine: true } },
  { text: "調査設計 → 情報探索 → 構造化・分析 → 検証・反証。足りなければ戻る", options: { fontSize: 14, breakLine: true } },
  { text: " ", options: { fontSize: 8, breakLine: true } },
  { text: "STEP8", options: { bold: true, color: C.accent1, fontSize: 16, breakLine: true } },
  { text: "依頼者が Go／No Go を決める。新しい問いは STEP0 から", options: { fontSize: 14 } },
], { x: 9.35, y: 1.5, w: 3.15, h: 5.0, valign: "top", color: C.text1, margin: 0, isTextBox: true, objectName: "flow_note_t" });
s.addNotes("必須の手順は最小限にし、深めるときの観点（任意）はエージェントが1つずつ提案します。戻る先は、事実が足りない→STEP4、目的とずれる→STEP3、顧客価値が弱い→STEP1です。");

// ---------- 5 4つの基準と仮説の文
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "全体の流れ" });
title(s, "4つの基準を、1本の「仮説の文」でつなぐ");
const crit = [
  ["①", "売れる", "実在の顧客が、どの場面で、どんなトレードオフに困っているか", "STEP1"],
  ["②", "追い風", "なぜ今、必要になるのか（規制・社会・技術の変化）", "STEP1"],
  ["③", "勝てる・できそう", "自社なら解ける理由と、競合ができない理由", "STEP2"],
  ["④", "儲かる", "誰がいくら払い、どこへ広がり、どう守るか", "STEP2"],
];
crit.forEach((c, i) => {
  const x = 0.6 + i * 3.1;
  card(s, `crit_card_${i}`, x, 1.45, 2.85, 3.6, i < 2 ? "E3F1F2" : C.background2);
  circle(s, `crit_num_${i}`, x + 0.25, 1.7, 0.8, c[0], i < 2 ? C.accent1 : C.accent2);
  text(s, `crit_step_${i}`, c[3] + " で書く", x + 1.2, 1.88, 1.5, 0.4, { fontSize: 13, color: C.accent3 });
  text(s, `crit_head_${i}`, c[1], x + 0.25, 2.7, 2.4, 0.5, { fontSize: 20, bold: true, color: C.text2 });
  text(s, `crit_body_${i}`, c[2], x + 0.25, 3.25, 2.4, 1.7, { fontSize: 14 });
});
card(s, "crit_rule", 0.6, 5.3, 12.1, 1.45);
s.addText(bullets([
  "各部分を仮説検証シートの1行にし、「状態（事実／予想／未確認）」と「崩れる条件」を書く",
  "空欄は「分かっていないこと」。STEP3 で、答えで判断が変わる行だけを確かめる仮説に選ぶ",
  "勝てる理由は、主語を競合に置き換えても成り立たないかを確かめる（競合置換テスト）",
], 14), { x: 0.9, y: 5.42, w: 11.5, h: 1.25, valign: "middle", color: C.text1, margin: 0, isTextBox: true, objectName: "crit_rule_t" });
s.addNotes("顧客の仮説と事業の仮説の書き方を1つにそろえました。STEP1 で①②、STEP2 で③④を書き足します。");

// ---------- 6 技術から入る入口
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "全体の流れ" });
title(s, "新しく追加：技術から入るときの入口（STEP1 の 1-0）");
const steps10 = [
  ["1", "制約を書く", "技術の特長と、できないこと（大きさ、気密の程度など）"],
  ["2", "過去の案件", "社内で検討した用途と、なぜ続かなかったか"],
  ["3", "候補を広げる", "AIが15〜20件。王道・隣接・ずれ・逆張り。技術が解くトレードオフから探す"],
  ["4", "印を付ける", "本人が ○ 意外／△ 既知／× 違和感"],
  ["5", "消し込む", "①その技術なしで足りるか ②今の方法で困るか（組み合わせも可）"],
];
steps10.forEach((p, i) => {
  const x = 0.6 + i * 2.47;
  card(s, `ent_card_${i}`, x, 1.45, 2.3, 3.75, i === 2 ? "E3F1F2" : C.background2);
  circle(s, `ent_num_${i}`, x + 0.75, 1.65, 0.8, p[0], i === 2 ? C.accent2 : C.accent1);
  text(s, `ent_head_${i}`, p[1], x + 0.15, 2.6, 2.0, 0.45, { fontSize: 17, bold: true, color: C.text2, align: "center" });
  text(s, `ent_body_${i}`, p[2], x + 0.18, 3.1, 1.95, 2.0, { fontSize: 13 });
});
card(s, "ent_note", 0.6, 5.45, 12.1, 1.3);
s.addText(bullets([
  "社内技術で試したところ、公開情報からは分からない制約と、過去の案件の経験が絞り込みの決め手になった（試行は1件）",
  "「この技術でしか解けない」は仮説として扱い、STEP7 で確かめる。足りない部分を補う技術は STEP2 で探す",
], 14), { x: 0.9, y: 5.55, w: 11.5, h: 1.1, valign: "middle", color: C.text1, margin: 0, isTextBox: true, objectName: "ent_note_t" });
s.addNotes("顧客がまだ見えない、技術シーズから入るお題のための入口です。自分たちが思いつかない候補はAIに出してもらい、選ぶのは本人です。1件の試行から作ったので、パイロットで有効性を確かめます。");

// ---------- 7 IPL担当の役割
pres.addSection({ title: "IPL担当の役割" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "IPL担当の役割" });
title(s, "IPL担当の役割：2つの確認ポイントで品質を見る");
card(s, "cp1", 0.6, 1.45, 5.95, 3.55, "E3F1F2");
card(s, "cp2", 6.75, 1.45, 5.95, 3.55, "E3F1F2");
circle(s, "cp1_num", 0.9, 1.7, 0.9, "①");
circle(s, "cp2_num", 7.05, 1.7, 0.9, "②");
text(s, "cp1_h", "STEP3 のあと（調べる前）", 2.0, 1.85, 4.4, 0.6, { fontSize: 18, bold: true, color: C.text2 });
text(s, "cp2_h", "STEP7 のあと（判断の前）", 8.15, 1.85, 4.4, 0.6, { fontSize: 18, bold: true, color: C.text2 });
s.addText(bullets([
  "決めたいことと、確かめる仮説がつながっているか",
  "調べる順番と範囲は妥当か",
  "ずれていれば STEP1・2 に戻す",
], 14), { x: 0.9, y: 2.85, w: 5.4, h: 2.0, valign: "top", color: C.text1, margin: 0, isTextBox: true, objectName: "cp1_b" });
s.addText(bullets([
  "判断の主な根拠が、確かさのランクA・Bか",
  "反証（外れている証拠）を探したか",
  "分かったことに結論が出ているか",
], 14), { x: 7.05, y: 2.85, w: 5.4, h: 2.0, valign: "top", color: C.text1, margin: 0, isTextBox: true, objectName: "cp2_b" });
table(s, "role_tbl", [
  ["時期", "利用者の進め方", "IPL担当"],
  ["2026年度", "IPL担当と一緒に進めながら、仮説の立て方と確かめ方を身につける", "手順書を使って伴走"],
  ["2027年度〜", "AIエージェントとのチャットで自分で進め、分からない点を相談", "確認ポイント①②と相談"],
], 0.6, 5.2, 12.1, [1.9, 6.9, 3.3], 13);
s.addNotes("確認ポイントで見られる件数は、IPL担当の人数と案件数の見込み次第です（未決事項U10）。");

// ---------- 8 調査のルール
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "IPL担当の役割" });
title(s, "調査（STEP4・5）の共通ルール");
const rules = [
  ["検索の中心を一言に", "「［技術分野］に関して、［構成・手段］が、［特徴］である」を本人が書き、重視すること（漏れの少なさ／ノイズの少なさ／簡易）を選ぶ"],
  ["検索式はエージェントで", "子エージェント「特許検索支援」が Shareresearch 用の式を作る。分類の記号は PMGS・J-PlatPat で確かめる。試し検索で確かめてから広げる"],
  ["AIの絞り込みを過信しない", "AIの判定は「見つからない」の根拠にしない。AIは明らかなノイズだけを外す。「関係ない」側も人が数件確かめる。社内のスクリーニングアプリ・Copilot を使い分ける"],
  ["扱わない調査", "侵害予防調査（クリアランス）・無効資料調査・出願前の先行技術調査は、知的財産センターに相談する"],
];
rules.forEach((r, i) => {
  const x = 0.6 + (i % 2) * 6.15, y = 1.45 + Math.floor(i / 2) * 2.7;
  card(s, `rule_card_${i}`, x, y, 5.95, 2.5, i === 3 ? "F6E7DC" : C.background2);
  text(s, `rule_h_${i}`, r[0], x + 0.3, y + 0.22, 5.35, 0.5, { fontSize: 18, bold: true, color: i === 3 ? C.accent6 : C.text2 });
  text(s, `rule_b_${i}`, r[1], x + 0.3, y + 0.8, 5.35, 1.6, { fontSize: 14 });
});
s.addNotes("IPLメンバーのみなさんには、とくに一言の書き方と、検索式の確かめ方（既知の特許・予備検索のヒット・審査の引用・主な会社が入っているか）を見ていただきたいと考えています。");

// ---------- 9 AIエージェント
pres.addSection({ title: "AIエージェント" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "AIエージェント" });
title(s, "AIエージェント（Copilot Studio）の構成");
card(s, "ag_nav", 0.6, 1.45, 12.1, 1.6, "E3F1F2");
circle(s, "ag_nav_i", 0.9, 1.8, 0.9, "案内");
text(s, "ag_nav_h", "案内役「IPLナビ」（ナレッジは手順書だけ、ウェブ検索なし）", 2.1, 1.65, 10.3, 0.5, { fontSize: 18, bold: true, color: C.text2 });
text(s, "ag_nav_b", "考える場面では、答えより先に問いを返す。2回つまずいたらヒントを1つ。作業を頼まれたらすぐ引き受ける。資料名は出さず、調べた事実には出典を付ける", 2.1, 2.2, 10.3, 0.8, { fontSize: 14 });
const kids = [
  ["Web調査", "STEP0・1・2 の下調べ、観点B、STEP5。出典URL・取得日・確かさのランク（最高B）を付けて返す。社外秘の言葉は検索に入れない"],
  ["特許検索支援", "STEP4 の検索式づくりと見直しだけ。一言と重視することを受け取り、観点の表・小さな式の一覧・確かめ方を返す"],
  ["検証", "外れている証拠を探す役。判断はしない"],
];
kids.forEach((k, i) => {
  const x = 0.6 + i * 4.1;
  card(s, `ag_kid_${i}`, x, 3.3, 3.9, 2.7);
  text(s, `ag_kid_h_${i}`, "子エージェント：" + k[0], x + 0.25, 3.5, 3.4, 0.5, { fontSize: 16, bold: true, color: C.accent1 });
  text(s, `ag_kid_b_${i}`, k[1], x + 0.25, 4.1, 3.4, 1.8, { fontSize: 14 });
});
text(s, "ag_note", "公開前にテスト質問55問で確かめる。β版は2027年1月末にパイロット参加者へ公開する目標", 0.6, 6.2, 12.1, 0.5, { fontSize: 14, color: C.accent3 });
s.addNotes("指示文は約4,600文字（上限8,000文字）。公開前にテスト質問55問で確かめます。β版はパイロット参加者に2027年1月末の公開を目標にしています。");

// ---------- 10 成果物
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "AIエージェント" });
title(s, "用意しているもの");
const items = [
  ["手順書（Word）", "利用者向けの公開版（46ページ）。はじめに・全体像・4つの基準・STEP0〜8・参考資料"],
  ["ワークシート集（Excel）", "お題シート、エッジ情報カード（探索ログ）、仮説の文、仮説検証シート、調査計画など21シート"],
  ["エージェント一式", "案内役と子エージェントの指示文、ナレッジの設計、設定ガイド"],
  ["テストセット", "55問。してはいけないこと（判断しない、社外秘を送らない、空白と言い切らない など）を含む"],
];
items.forEach((it, i) => {
  const y = 1.45 + i * 1.32;
  card(s, `item_card_${i}`, 0.6, y, 12.1, 1.15);
  circle(s, `item_num_${i}`, 0.85, y + 0.17, 0.8, String(i + 1), C.accent3);
  text(s, `item_h_${i}`, it[0], 1.95, y + 0.33, 3.2, 0.5, { fontSize: 17, bold: true, color: C.text2 });
  text(s, `item_b_${i}`, it[1], 5.2, y + 0.2, 7.3, 0.8, { fontSize: 14, valign: "middle" });
});
s.addNotes("手順書の全体版（付録つき）は標準化チーム・IPL担当向けに別にあります。");

// ---------- 11 お願いしたいこと
pres.addSection({ title: "お願い" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "お願い" });
title(s, "IPLメンバーにお願いしたいこと");
const asks = [
  ["手順書へのご意見", "各STEPについて、実務とずれている点、足りない点。12月25日の v1.3 確定に向けてヒアリングさせてください"],
  ["Shareresearch の書き方の例", "演算子・検索項目・分類の書き方と、社内で使っている式の例。特許検索支援エージェントのナレッジにします（優先度：高）"],
  ["スクリーニングアプリの使い方", "判定の基準を指定できるか、理由が出るか、Excel に出せるか。STEP5 の手順に反映します"],
  ["パイロット案件での伴走", "2〜3件で、確認ポイント①②と目安時間を実際に試します"],
];
asks.forEach((a, i) => {
  const x = 0.6 + (i % 2) * 6.15, y = 1.45 + Math.floor(i / 2) * 2.7;
  card(s, `ask_card_${i}`, x, y, 5.95, 2.5, i === 1 ? "E3F1F2" : C.background2);
  circle(s, `ask_num_${i}`, x + 0.25, y + 0.25, 0.7, String(i + 1), i === 1 ? C.accent2 : C.accent1);
  text(s, `ask_h_${i}`, a[0], x + 1.15, y + 0.33, 4.6, 0.5, { fontSize: 18, bold: true, color: C.text2 });
  text(s, `ask_b_${i}`, a[1], x + 0.3, y + 1.05, 5.35, 1.35, { fontSize: 14 });
});
s.addNotes("ほかの未決事項：発明塾資料の利用条件の確認（U1）、ウェブ検索で検索語が外部に送られることの社内の扱い（U12）、AIによる絞り込みの見落としの割合（U18）。");

// ---------- 12 予定
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "お願い" });
title(s, "今後の予定");
const ms = [
  ["2026年12月25日", "手順書 v1.3 確定", "ヒアリングで各STEP最低2人から意見を聞く"],
  ["2027年1月29日", "β版をパイロット参加者に公開", "案内役が「してはいけないこと」7問に全問合格"],
  ["2027年3月22日", "興味のある人へ配布開始", "テストセット合格、資料の利用条件と外部送信の扱いを確認済み"],
];
s.addShape(pres.shapes.LINE, { x: 1.2, y: 2.55, w: 10.9, h: 0, line: { color: C.accent4, width: 3 }, objectName: "ms_line" });
ms.forEach((m, i) => {
  const x = 0.6 + i * 4.1;
  circle(s, `ms_dot_${i}`, x + 0.4, 2.2, 0.7, String(i + 1), i === 0 ? C.accent2 : C.accent1);
  text(s, `ms_date_${i}`, m[0], x + 0.1, 1.45, 3.8, 0.5, { fontSize: 16, bold: true, color: C.accent3 });
  card(s, `ms_card_${i}`, x, 3.25, 3.9, 3.0);
  text(s, `ms_h_${i}`, m[1], x + 0.25, 3.45, 3.4, 0.8, { fontSize: 18, bold: true, color: C.text2 });
  text(s, `ms_b_${i}`, "条件：" + m[2], x + 0.25, 4.35, 3.4, 1.8, { fontSize: 14 });
});
s.addNotes("日付は推進計画（2026年度）の目標です。条件を満たせない場合は、範囲を絞るか延期します。");

// ---------- 13 締め
s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "お願い" });
title(s, "まずは、手順書へのご意見をください");
s.addText("ヒアリングの日程を別途ご相談します\n資料：手順書（Word 公開版）／ワークシート集（Excel）", { placeholder: "body" });

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("saved", OUT);
})();
