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
s.addText("黒・深緑　×　3構成　／　全6案", {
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

/* ---------- 6案 ---------- */
s.addText("看板の設置位置・大きさ・素材は現行計画から変更しておりません。デザインのみ6案ご用意いたしました。", {
  x: M, y: 1.28, w: CW, h: 0.24,
  fontFace: FG, fontSize: 9.5, color: C.body, margin: 0, valign: "middle",
});

const GX = 0.30, GY = 0.46;
const PW = (CW - GX * 2) / 3, PH = PW / 1.9008;
const cols = [M, M + PW + GX, M + (PW + GX) * 2];
const rowTop = 1.92;
const rows = [rowTop, rowTop + PH + 0.24 + GY];
const items = [
  ["①　黒　／　×あり", "img/p1.png"],
  ["②　黒　／　細い罫", "img/p3.png"],
  ["③　黒　／　仕切りなし", "img/p5.png"],
  ["④　深緑　／　×あり", "img/p2.png"],
  ["⑤　深緑　／　細い罫", "img/p4.png"],
  ["⑥　深緑　／　仕切りなし", "img/p6.png"],
];
items.forEach((it, i) => {
  const x = cols[i % 3], y = rows[Math.floor(i / 3)];
  s.addText(it[0], { x, y, w: PW, h: 0.22, fontFace: FG, fontSize: 9, bold: true, color: C.gr, margin: 0, valign: "middle" });
  s.addImage({ path: path.join(__dirname, it[1]), x, y: y + 0.24, w: PW, h: PH });
  s.addShape("rect", { x, y: y + 0.24, w: PW, h: PH, fill: { type: "none" }, line: { color: C.hair, width: 0.75 } });
});

s.addText("ご希望の方向性をお聞かせください。お選びいただいた案で、入口イメージと店内壁面イメージを作成いたします。", {
  x: M, y: rows[1] + PH + 0.24 + 0.36, w: CW, h: 0.26,
  fontFace: FG, fontSize: 9.5, bold: true, color: C.gr, margin: 0, valign: "middle",
});

s.addShape("rect", { x: M, y: H - 0.70, w: CW, h: 0.006, fill: { color: C.hair } });
s.addText("※　画像はデザインイメージでございます。地色の見え方は照明により変わります。", {
  x: M, y: H - 0.62, w: CW - 2.6, h: 0.15, fontFace: FG, fontSize: 7.5, color: C.muted, margin: 0, valign: "middle",
});
s.addText("セルフカフェ株式会社", { x: R - 2.4, y: H - 0.3, w: 2.4, h: 0.16, fontFace: FG, fontSize: 7.5, color: C.muted, align: "right", margin: 0, valign: "middle" });

pres.writeFile({ fileName: path.join(__dirname, "akita-sign.pptx") }).then((f) => console.log("written:", f));
