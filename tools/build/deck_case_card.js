// IPL事例カード（1案件1枚）のテンプレートと記入例を作る。
// 使い方（リポジトリの一番上で）：node tools/build/deck_case_card.js <出力.pptx>
// 構成：1枚目＝書き方とルール、2枚目＝空のカード、3枚目＝記入例（架空の案件）
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/root/.claude/skills/synced/e592ccf7-0a74-4018-9798-a3c1f17b50e9_d3c19d20-13f0-4b33-926a-3395a4da9b50/pptx/scripts/apply_theme.js");

const OUT = process.argv[2] || "deck_case_card.pptx";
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
pres.title = "IPL事例カード テンプレート";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;
const HINT = "7F8C95";

pres.defineSlideMaster({
  title: "CARD",
  background: { color: THEME.colors.lt1 },
  objects: [
    { text: { text: "IPL事例カード v1.0", options: { x: 0.4, y: 7.1, w: 4, h: 0.25, fontSize: 9, color: C.accent3, margin: 0 } } },
  ],
  slideNumber: { x: 12.45, y: 7.1, w: 0.5, h: 0.25, fontSize: 9, color: C.accent3 },
});

function box(s, name, x, y, w, h, fill) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill || C.background2 }, line: { color: fill || C.background2 }, objectName: name });
}
function text(s, name, t, x, y, w, h, o) {
  s.addText(t, Object.assign({ x, y, w, h, fontSize: 10, color: C.text1, valign: "top", margin: 0, isTextBox: true, objectName: name }, o || {}));
}
// 区画：見出しの帯＋本文
function section(s, key, label, x, y, w, h, body, hint) {
  box(s, `${key}_head`, x, y, w, 0.3, C.accent1);
  text(s, `${key}_label`, label, x + 0.1, y, w - 0.2, 0.3, { fontSize: 11, bold: true, color: C.background1, valign: "middle" });
  box(s, `${key}_body`, x, y + 0.3, w, h - 0.3);
  const runs = body.map((t, i) => ({ text: t, options: { breakLine: i < body.length - 1, paraSpaceAfter: 3 } }));
  text(s, `${key}_text`, runs, x + 0.1, y + 0.38, w - 0.2, h - 0.45, { fontSize: 9.5, color: hint ? HINT : C.text1 });
}

// d: カードの中身。hint=true なら書き方のヒントを灰色で出す
function cardSlide(d, hint) {
  const s = pres.addSlide({ masterName: "CARD" });
  // 見出し
  text(s, "case_title", d.title, 0.4, 0.25, 9.9, 0.5, { fontSize: 20, bold: true, color: C.text2, valign: "middle" });
  text(s, "case_meta", d.meta, 0.4, 0.78, 9.4, 0.32, { fontSize: 9.5, color: hint ? HINT : C.accent3, valign: "middle" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 10.5, y: 0.28, w: 2.43, h: 0.42, rectRadius: 0.06, fill: { color: C.accent2 }, line: { color: C.accent2 }, objectName: "scope_badge" });
  text(s, "scope_text", d.scope, 10.5, 0.28, 2.43, 0.42, { fontSize: 10.5, bold: true, color: C.background1, align: "center", valign: "middle" });
  text(s, "written", d.written, 9.9, 0.78, 3.03, 0.32, { fontSize: 8, color: hint ? HINT : C.accent3, align: "right", valign: "middle" });
  s.addShape(pres.shapes.LINE, { x: 0.4, y: 1.15, w: 12.53, h: 0, line: { color: C.accent4, width: 1.5 }, objectName: "head_line" });

  const L = 0.4, M = 4.65, R = 8.9, W = 4.1, RW = 4.03;
  // 左：仮説としたこと
  section(s, "s1", "① 当時の仮説（仮説の文）", L, 1.28, W, 2.92, d.s1, hint);
  section(s, "s2", "② したこと", L, 4.3, W, 1.95, d.s2, hint);
  // 中：判断・その後・基準
  section(s, "s3", "③ 判断（STEP8）", M, 1.28, W, 1.0, d.s3, hint);
  section(s, "s4", "④ その後（1〜2年後）", M, 2.38, W, 1.27, d.s4, hint);
  box(s, "s5_head", M, 3.75, W, 0.3, C.accent1);
  text(s, "s5_label", "⑤ 4つの基準の当たり外れ", M + 0.1, 3.75, W - 0.2, 0.3, { fontSize: 11, bold: true, color: C.background1, valign: "middle" });
  const head = ["基準", "結果", "何が当たり・外れたか"].map(t => ({ text: t, options: { bold: true, fill: { color: C.background2 }, color: C.text2 } }));
  const rows = d.s5.map(r => r.map((t, i) => ({ text: t, options: { color: hint && i > 0 ? HINT : C.text1, bold: i === 1 && !hint } })));
  s.addTable([head, ...rows], { x: M, y: 4.05, w: W, colW: [0.95, 0.8, 2.35], rowH: 0.4, fontSize: 9, border: { type: "solid", pt: 0.75, color: "C9D6DB" }, valign: "middle", margin: 0.05, objectName: "s5_table" });
  // 右：学び
  section(s, "s6", "⑥ よかった点（次も続ける）", R, 1.28, RW, 1.5, d.s6, hint);
  section(s, "s7", "⑦ 改善すべき点・失敗（やり方の問題として）", R, 2.88, RW, 1.92, d.s7, hint);
  section(s, "s8", "⑧ 標準フローへの示唆", R, 4.9, RW, 1.35, d.s8, hint);

  // 下：評価
  const ev = [
    ["判断の質", "当時の情報で妥当だったか"],
    ["進め方の質", "フロー・速さ・工数"],
    ["結果", "事業としての成果"],
    ["カードの確かさ", "何をもとに書いたか"],
  ];
  ev.forEach((e, i) => {
    const x = 0.4 + i * 3.16;
    box(s, `ev_box_${i}`, x, 6.35, 3.05, 0.65, i < 3 ? "E3F1F2" : "F6EBDD");
    text(s, `ev_label_${i}`, [{ text: e[0], options: { bold: true, color: C.text2, fontSize: 10, breakLine: true } }, { text: e[1], options: { fontSize: 8, color: C.accent3 } }], x + 0.1, 6.4, 1.75, 0.55, { valign: "middle" });
    text(s, `ev_val_${i}`, d.ev[i], x + 1.9, 6.4, 1.1, 0.55, { fontSize: i < 3 ? 10 : 8, bold: i < 3 && !hint, color: hint ? HINT : C.text1, valign: "middle" });
  });
  return s;
}

let s;
// ---------- 1 書き方とルール
s = pres.addSlide({ masterName: "CARD" });
text(s, "g_title", "IPL事例カードの書き方", 0.4, 0.25, 12.5, 0.55, { fontSize: 24, bold: true, color: C.text2, valign: "middle" });
text(s, "g_sub", "1案件を1枚にまとめ、ためていく。目的は3つ：①他部門への事例紹介 ②自部門での学び ③標準フローの改善", 0.4, 0.82, 12.5, 0.35, { fontSize: 12, color: C.accent3 });

box(s, "g_when", 0.4, 1.35, 6.1, 2.3);
text(s, "g_when_t", [
  { text: "いつ・誰が書くか", options: { bold: true, color: C.accent1, fontSize: 13, breakLine: true } },
  { text: "これからの案件：STEP8の直後に、依頼者とIPL担当が①〜③と⑥⑦を書く。1年後に④⑤と評価を書き足す（日付を決めておく）", options: { bullet: true, breakLine: true, paraSpaceAfter: 4 } },
  { text: "過去の案件：担当者に30〜60分聞き取り、IPL担当が書く。当時の資料（仮説検証シート、判断メモ）があれば、それを優先する", options: { bullet: true, breakLine: true, paraSpaceAfter: 4 } },
  { text: "聞き取りは4つの問いで：何をしようとしたか／実際に何が起きたか／なぜそうなったか／次に何を変えるか", options: { bullet: true } },
], 0.6, 1.5, 5.7, 2.1, { fontSize: 10.5 });

box(s, "g_rule", 6.8, 1.35, 6.13, 2.3, "F6EBDD");
text(s, "g_rule_t", [
  { text: "守ること", options: { bold: true, color: C.accent6, fontSize: 13, breakLine: true } },
  { text: "人ではなく、やり方の問題として書く。カードは人事評価に使わない", options: { bullet: true, breakLine: true, paraSpaceAfter: 4 } },
  { text: "覚えていないことは「不明」と書く。後から理由を作らない", options: { bullet: true, breakLine: true, paraSpaceAfter: 4 } },
  { text: "事実と推測を分ける。聞き取りだけで書いたカードは、確かさを「低」にする", options: { bullet: true, breakLine: true, paraSpaceAfter: 4 } },
  { text: "公開範囲を必ず付ける。他部門に見せるときは、顧客名・出願前の発明・事業計画を伏せる（社内規程を確認）", options: { bullet: true } },
], 7.0, 1.5, 5.75, 2.1, { fontSize: 10.5 });

text(s, "g_ev_h", "評価の3つの軸（4段階）：結果だけで評価しない", 0.4, 3.85, 12.5, 0.35, { fontSize: 13, bold: true, color: C.text2 });
const rub = [
  ["軸", "見ること", "4", "3", "2", "1"],
  ["判断の質", "当時手に入った情報で、妥当な判断だったか", "根拠と不確かさを書き、やめる条件も決めていた", "根拠はあるが、やめる条件があいまい", "一番あやしい仮説を確かめずに決めた", "根拠なく決めた／判断されなかった"],
  ["進め方の質", "フローを守れたか、速さ、工数", "確認ポイント①②を通り、予定内で終えた", "1つ抜けた、または予定を少し超えた", "調査目的があいまいなまま調べた", "調べた結果が判断に使われなかった"],
  ["結果", "事業としてどうなったか（1〜2年後）", "事業化・採用など目に見える成果", "次の段階（試作・共同開発）に進んだ", "方向転換した（学びはあった）", "成果なし・不明"],
];
const rhead = rub[0].map(t => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.accent1 }, align: "center" } }));
const rbody = rub.slice(1).map(r => r.map((t, i) => ({ text: t, options: { bold: i === 0 } })));
s.addTable([rhead, ...rbody], { x: 0.4, y: 4.25, w: 12.53, colW: [1.25, 2.68, 2.15, 2.15, 2.15, 2.15], rowH: 0.5, fontSize: 9.5, color: C.text1, border: { type: "solid", pt: 0.75, color: "C9D6DB" }, valign: "middle", margin: 0.06, objectName: "g_rubric" });
text(s, "g_note", "「結果」が1でも、「判断の質」が4なら、妥当に早くやめた良い案件として扱う。たまたまうまくいった案件を手本にしないため。⑤⑦⑧がたまったら並べて、共通する失敗を手順書の改訂案にする（件数が少ないうちは仮説として扱う）。", 0.4, 6.35, 12.53, 0.45, { fontSize: 9.5, color: C.accent3 });
text(s, "g_src", "考え方の元：After Action Review（米陸軍、NASA）。振り返りを学びにつなげるには、様式の統一と保管場所が要るとの指摘（米空軍工科大学の論文）による", 0.4, 6.8, 12.53, 0.28, { fontSize: 8, color: C.accent3 });
s.addNotes("出典\n・米陸軍 AAR fact sheet: https://webarchive.library.unt.edu/web/20121017093305/http:/usacac.army.mil/cac2/AOKM/repository/AOKM_FactSheet_AAR.pdf\n・NASA After Action Review: https://appel.nasa.gov/wp-content/uploads/2015/11/After-Action-Review.pdf\n・AFIT（DTIC）: https://apps.dtic.mil/sti/trecms/pdf/AD1177706.pdf\n・目的の分類（4つの観点・13の目的）：特許庁 経営戦略に資するIPランドスケープ実践ガイドブック https://www.jpo.go.jp/support/example/ip-landscape-guide/document/index/all_guidebook.pdf\n評価の基準の文言は案です。試しに数件書いてから見直してください。");

// ---------- 2 空のカード
cardSlide({
  title: "［案件名］",
  meta: "時期：［開始〜判断］／依頼者：［部署］／IPL担当：［ ］／目的：［事業戦略／技術開発・知財／パートナリング／外部向け可視化 から1つ］",
  scope: "公開範囲：［部門内／社内］",
  written: "書いた日：［年月日］／書いた人：［ ］",
  s1: ["①［誰］は［場面］で［課題］に困っている。［トレードオフ］なので今の手段では解けない", "②背景に［追い風］", "③［自社の強み］なら解け、競合は［理由］でできない", "④［誰が・いくら払う］、次に［広がる先］、［特許など］で守れる", "一番あやしいとしていた仮説：［番号と理由］"],
  s2: ["通ったSTEP・戻った回数：［ ］", "使った情報：特許［件数］、論文［件数］、ヒアリング［社数］、実験［ ］", "期間・工数：［月数］、依頼者［時間］、IPL担当［時間］", "使った道具：［AIエージェント、アプリなど］"],
  s3: ["［Go／条件付きGo／No Go／保留］と、その根拠を1〜2行", "最大の不確かさ：［ ］"],
  s4: ["［事業化・試作・共同開発・中止・方向転換］", "そうなった理由（分かる範囲で。不明なら「不明」）"],
  s5: [["売れる", "［ ］", "結果は 当たった／一部外れ／外れた／未検証 から選ぶ"], ["勝てる", "［ ］", "［ ］"], ["儲かる", "［ ］", "［ ］"], ["できそう", "［ ］", "［ ］"]],
  s6: ["次の案件でも続けたいこと（具体的に。どのSTEPで何をしたか）"],
  s7: ["こうすべきだったこと・外れた理由", "気づくのが遅れた点と、いつ気づけたはずか"],
  s8: ["STEP［番号］の［何］を［どう変える］"],
  ev: ["□4 □3 □2 □1", "□4 □3 □2 □1", "□4 □3 □2 □1", "□当時の資料\n□聞き取り"],
}, true);

// ---------- 3 記入例（架空）
s = cardSlide({
  title: "【記入例・架空】高耐熱フィルムの車載電池向け用途探索",
  meta: "時期：2024年10月〜2025年2月／依頼者：機能材料事業部 企画担当／IPL担当：［名前］／目的：事業戦略（新規用途の探索）",
  scope: "公開範囲：社内",
  written: "書いた日：2026年3月／書いた人：IPL担当",
  s1: ["①電池パックメーカーA社（架空）の設計担当は、セル間の熱の伝わりを防ぐ部材で困っている。薄くすると断熱が足りず、厚くすると容量が減るトレードオフ", "②背景に、電池の安全基準の強化", "③自社フィルムは耐熱性が高く薄くでき、競合は同じ厚みで耐熱が足りない", "④パックメーカーが1パックあたり数百円払う。次に定置用蓄電池。自社特許で守れる", "一番あやしいとしていた仮説：③（競合が薄くできない理由が弱い）"],
  s2: ["STEP0〜8を通る。STEP7からSTEP4に1回戻る", "特許 約1,200件から60件を精読、ヒアリング3社、試作評価1社", "4か月。依頼者 約40時間、IPL担当 約25時間", "AIエージェント（検索式の案、絞り込み）"],
  s3: ["条件付きGo：A社と試作評価を行う。断熱が合格し、価格が合えば次へ", "最大の不確かさ：受け入れられる価格"],
  s4: ["試作で断熱は合格。価格が合わず不採用（2025年秋）", "安価な別の材料系の部材が選ばれたと、A社から聞いた"],
  s5: [["売れる", "当たった", "課題は実在。現場の対処に時間がかかっていた"], ["勝てる", "一部外れ", "同じ材料系の競合には勝てたが、別の材料系を見落とした"], ["儲かる", "外れた", "求められた価格が想定の半分以下"], ["できそう", "当たった", "試作で性能を満たした"]],
  s6: ["ヒアリングで、今の対処に誰が何時間かけているかまで聞けた", "競合置換テストを行い、特許の空白を勝てる理由にしなかった"],
  s7: ["代わりの手段を、同じ材料系の中だけで探した。別の材料系の部材を候補表に入れなかった", "価格の聞き取りが試作の後になった。STEP7の最初のヒアリングで聞けたはず"],
  s8: ["STEP2：代わりの手段の候補に、別の材料系・別の方式を必ず1つ以上入れる", "STEP7：最初のヒアリング票に、受け入れられる価格帯の質問を入れる"],
  ev: ["3", "3", "2 方向転換", "当時の資料\n＋聞き取り"],
}, false);
text(s, "fiction_note", "この例は書き方を示すための架空の案件です。会社・数値は実在しません", 4.6, 7.1, 7.6, 0.25, { fontSize: 9, color: C.accent6, align: "right" });

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("saved", OUT);
})();
