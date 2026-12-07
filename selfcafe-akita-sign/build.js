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
s.addText("看板の設置位置・大きさ・素材は現行計画から変更しておりません", {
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
const PW = 3.12, PH = PW / 1.9008, GX = 0.24;
const LW = PW * 2 + GX;
sec(M, 1.14, LW, "デザイン案", "全6案");
const cols = [M, M + PW + GX];
const rows = [1.70, 3.72, 5.74];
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
    [td("パネル", { bold: true, fill: C.soft }), td("現行のまま（位置・大きさ・素材）")],
    [td("地色", { bold: true, fill: C.soft }), td("黒 #161413 ／ 深緑 #0C261B")],
    [td("ゴールド", { bold: true, fill: C.soft }), td("金属調グラデーション")],
    [td("書体", { bold: true, fill: C.soft }), td("Cormorant Garamond ／ Italianno", { size: 7.8 })],
    [td("ロゴ", { bold: true, fill: C.soft }), td("現行ロゴ（横）")],
  ],
  { x: RX, y: 1.50, w: RW, colW: [0.86, RW - 0.86], rowH: [0.26, 0.26, 0.26, 0.26, 0.26], border: TB, autoPage: false }
);

sec(RX, 3.12, RW, "構成");
[
  ["①②　×あり", "協業であることを明示"],
  ["③④　細い罫", "区切りのみ。中立的"],
  ["⑤⑥　仕切りなし", "ひとつの店名として一体に"],
].forEach((t, i) => {
  const y = 3.50 + i * 0.34;
  s.addText(t[0], { x: RX, y, w: 1.36, h: 0.24, fontFace: FG, fontSize: 8.4, bold: true, color: C.gr, margin: 0, valign: "middle" });
  s.addText(t[1], { x: RX + 1.40, y, w: RW - 1.40, h: 0.24, fontFace: FG, fontSize: 8.2, color: C.body, margin: 0, valign: "middle" });
});

sec(RX, 4.70, RW, "備考");
[
  "地色は照明により見え方が変わります。ご採用案の決定後、実寸の色見本をご確認ください。",
  "本資料はデザインの方向性をご確認いただくためのものでございます。",
].forEach((t, i) => {
  const y = 5.08 + i * 0.56;
  s.addText("（" + (i + 1) + "）", { x: RX, y, w: 0.34, h: 0.18, fontFace: FG, fontSize: 8, color: C.ink, margin: 0, valign: "top" });
  s.addText(t, { x: RX + 0.34, y, w: RW - 0.34, h: 0.52, fontFace: FG, fontSize: 8, color: C.body, margin: 0, valign: "top", lineSpacingMultiple: 1.18 });
});

s.addShape("rect", { x: M, y: H - 0.70, w: CW, h: 0.006, fill: { color: C.hair } });
s.addText("※　画像はデザインイメージでございます。", {
  x: M, y: H - 0.62, w: CW - 2.6, h: 0.15, fontFace: FG, fontSize: 7.5, color: C.muted, margin: 0, valign: "middle",
});
s.addText("セルフカフェ株式会社", { x: R - 2.4, y: H - 0.3, w: 2.4, h: 0.16, fontFace: FG, fontSize: 7.5, color: C.muted, align: "right", margin: 0, valign: "middle" });

pres.writeFile({ fileName: path.join(__dirname, "akita-sign.pptx") }).then((f) => console.log("written:", f));
