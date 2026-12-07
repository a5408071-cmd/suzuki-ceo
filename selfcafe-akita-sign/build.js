/**
 * 未来屋書店 秋田店　入口サイン デザイン案（A4横 1ページ）
 */
const pptxgen = require("pptxgenjs");
const path = require("path");

const C = {
  bg:"FFFFFF", ink:"1A1A1A", body:"333333", muted:"767676",
  ruleS:"1A1A1A", ruleT:"808080", hair:"C8C8C8",
  band:"F2F2F2", soft:"F7F8F9", bandD:"E9F1EC",
  gr:"106838", grPale:"E9F1EC", white:"FFFFFF",
};
const FM = "Yu Mincho", FG = "Yu Gothic";
const W = 11.69, H = 8.27, M = 0.58, CW = W - M * 2, R = M + CW;

const pres = new pptxgen();
pres.defineLayout({ name: "A4L", width: W, height: H });
pres.layout = "A4L";
pres.author = "セルフカフェ株式会社";
pres.title = "秋田店 入口サイン デザイン案";

const s = pres.addSlide();
s.background = { color: C.bg };

s.addText("秋田店　入口サイン　デザイン案", {
  x: M, y: 0.34, w: CW - 3.3, h: 0.36,
  fontFace: FM, fontSize: 17, bold: true, color: C.ink, margin: 0, valign: "middle",
});
s.addText("「MIRAIYA Book & Cafe」併記／看板の設置位置・大きさ・素材は現行計画から変更しておりません", {
  x: M, y: 0.70, w: CW - 3.3, h: 0.2,
  fontFace: FG, fontSize: 8.5, color: C.body, margin: 0, valign: "middle",
});
s.addText("未来屋書店株式会社　御中", {
  x: R - 3.3, y: 0.32, w: 3.3, h: 0.2,
  fontFace: FG, fontSize: 9, color: C.ink, align: "right", margin: 0, valign: "middle",
});
s.addText("2026年12月7日　セルフカフェ株式会社", {
  x: R - 3.3, y: 0.52, w: 3.3, h: 0.18,
  fontFace: FG, fontSize: 8, color: C.muted, align: "right", margin: 0, valign: "middle",
});
s.addShape("rect", { x: M, y: 0.96, w: CW, h: 0.019, fill: { color: C.gr } });
s.addShape("rect", { x: M, y: 1.005, w: CW, h: 0.006, fill: { color: C.ruleS } });

let SEC = 0;
const sec = (x, y, w, t, note) => {
  SEC++;
  s.addText(SEC + "．" + t, { x, y, w, h: 0.24, fontFace: FM, fontSize: 11.5, bold: true, color: C.ink, margin: 0, valign: "middle" });
  if (note) s.addText(note, { x: x + w - 3.0, y, w: 3.0, h: 0.24, fontFace: FG, fontSize: 8, color: C.muted, align: "right", margin: 0, valign: "middle" });
  s.addShape("rect", { x, y: y + 0.25, w, h: 0.008, fill: { color: C.gr } });
};
const td = (t, o = {}) => ({
  text: t,
  options: { fill: { color: o.fill || C.white }, color: o.color || C.body, bold: !!o.bold, fontSize: o.size || 8.3, fontFace: FG, align: o.align || "left", valign: "middle", margin: [0.02, 0.08, 0.02, 0.08] },
});
const TB = { type: "solid", color: C.ruleT, pt: 0.5 };

/* ---------- 左：6案 ---------- */
const PW = 3.02, PH = PW / 1.9008, GX = 0.26, GY = 0.30;
const LW = PW * 2 + GX;
sec(M, 1.14, LW, "デザイン案", "全6案");
const cols = [M, M + PW + GX];
const rows = [1.72, 1.72 + PH + GY + 0.20, 1.72 + (PH + GY + 0.20) * 2];
const items = [
  ["①　黒　×あり", "img/p1.png"], ["②　深緑　×あり", "img/p2.png"],
  ["③　黒　細い罫", "img/p3.png"], ["④　深緑　細い罫", "img/p4.png"],
  ["⑤　黒　仕切りなし", "img/p5.png"], ["⑥　深緑　仕切りなし", "img/p6.png"],
];
items.forEach((it, i) => {
  const x = cols[i % 2], y = rows[Math.floor(i / 2)];
  s.addText(it[0], { x, y: y - 0.21, w: PW, h: 0.19, fontFace: FG, fontSize: 8.6, bold: true, color: C.gr, margin: 0, valign: "middle" });
  s.addImage({ path: path.join(__dirname, it[1]), x, y, w: PW, h: PH });
  s.addShape("rect", { x, y, w: PW, h: PH, fill: { type: "none" }, line: { color: C.hair, width: 0.75 } });
});

/* ---------- 右：仕様・説明 ---------- */
const RX = M + LW + 0.42, RW = R - RX;

sec(RX, 1.14, RW, "仕様");
s.addTable(
  [
    [td("パネル", { bold: true, fill: C.soft }), td("現行の位置・大きさ・素材のまま")],
    [td("地色", { bold: true, fill: C.soft }), td("黒 #161413 ／ 深緑 #0C261B")],
    [td("ゴールド", { bold: true, fill: C.soft }), td("金属調グラデーション\n#FCF0CD→#F0D68E→#E2BD6A→\n#FFF8DE→#D6AA54→#AA7E34", { size: 7.8 })],
    [td("罫", { bold: true, fill: C.soft }), td("外 #A88646 ／ 内 #604D2A")],
    [td("書体", { bold: true, fill: C.soft }), td("MIRAIYA：Cormorant Garamond\nBook & Cafe：Italianno", { size: 7.8 })],
    [td("ロゴ", { bold: true, fill: C.soft }), td("セルフカフェ現行ロゴ（横）")],
  ],
  { x: RX, y: 1.50, w: RW, colW: [0.92, RW - 0.92], rowH: [0.24, 0.24, 0.52, 0.24, 0.40, 0.24], border: TB, autoPage: false }
);

sec(RX, 3.52, RW, "構成の違い");
[
  ["①②　×あり", "2社の協業であることを明示いたします。新業態を共同で立ち上げる趣旨がそのまま伝わります。"],
  ["③④　細い罫", "区切りのみの中立的な表現でございます。看板として最も素直に読めます。"],
  ["⑤⑥　仕切りなし", "ひとつの店名としてまとまって見えます。最も静かで、高級感は強く出ます。"],
].forEach((t, i) => {
  const y = 3.90 + i * 0.56;
  s.addText(t[0], { x: RX, y, w: RW, h: 0.2, fontFace: FG, fontSize: 8.6, bold: true, color: C.gr, margin: 0, valign: "middle" });
  s.addText(t[1], { x: RX + 0.14, y: y + 0.19, w: RW - 0.14, h: 0.36, fontFace: FG, fontSize: 7.9, color: C.body, margin: 0, valign: "top", lineSpacingMultiple: 1.16 });
});

sec(RX, 5.62, RW, "ご確認事項");
[
  "看板の設置位置、大きさ、素材は現行計画から変更しておりません。変更しているのは地色、文字の配置、書体でございます。",
  "地色の見え方は照明と時間帯で変わります。ご採用の案が決まりましたら、実寸の色見本をご確認いただいたうえで確定させてください。",
  "本資料はデザインの方向性をご確認いただくためのものでございます。最終データは仕様確定後にご提出いたします。",
].forEach((t, i) => {
  const y = 6.00 + i * 0.42;
  s.addText("（" + (i + 1) + "）", { x: RX, y, w: 0.34, h: 0.18, fontFace: FG, fontSize: 7.9, color: C.ink, margin: 0, valign: "top" });
  s.addText(t, { x: RX + 0.34, y, w: RW - 0.34, h: 0.40, fontFace: FG, fontSize: 7.9, color: C.body, margin: 0, valign: "top", lineSpacingMultiple: 1.16 });
});

s.addShape("rect", { x: M, y: H - 0.70, w: CW, h: 0.006, fill: { color: C.hair } });
s.addText("※　画像はデザインイメージでございます。実際の看板では金属調の表現が照明により変化いたします。", {
  x: M, y: H - 0.62, w: CW - 2.6, h: 0.15, fontFace: FG, fontSize: 7.5, color: C.muted, margin: 0, valign: "middle",
});
s.addText("セルフカフェ株式会社", { x: R - 2.4, y: H - 0.3, w: 2.4, h: 0.16, fontFace: FG, fontSize: 7.5, color: C.muted, align: "right", margin: 0, valign: "middle" });

pres.writeFile({ fileName: path.join(__dirname, "akita-sign.pptx") }).then((f) => console.log("written:", f));
