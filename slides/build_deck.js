// 生成讲解论文的 PPT（STAR 结构，约 9 分钟）：
//   PPTX_SKILL=<pptx skill 目录> node build_deck.js
// 需要 pptxgenjs、react、react-dom、react-icons、sharp；数据来自 ../results
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const Fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const R = path.join(__dirname, "..", "results");
const FIG = path.join(__dirname, "..", "figures");
const OUT = path.join(__dirname, "北京二手房特征价格研究_讲解.pptx");

// ---------- 数据 ----------
function csv(name) {
  const lines = fs.readFileSync(path.join(R, name), "utf8").trim().split(/\r?\n/);
  const head = lines[0].split(",");
  return lines.slice(1).map((l) => {
    const c = l.split(",");
    const o = {};
    head.forEach((h, i) => (o[h || "_"] = isNaN(+c[i]) || c[i] === "" ? c[i] : +c[i]));
    return o;
  });
}
const idx = csv("monthly_index.csv");
const regimes = csv("table4_regimes.csv");
const perf = csv("table6_performance.csv");
const me = csv("table7_marginal_effects.csv");
const dist = csv("table8_district_me.csv");
const pdp = JSON.parse(fs.readFileSync(path.join(R, "age_pdp.json"), "utf8"));
const meRow = (m) => me.find((r) => r._ === m);
const perfRow = (m) => perf.find((r) => r._.startsWith(m));
const mean = (a) => a.reduce((x, y) => x + y, 0) / a.length;
// 老房（40 年以上）相对新房：OLS 取 40 年以上分段系数；LightGBM/MLP 取 42–50 年部分依赖曲线的均值
const oldAge = (grp) => {
  const sel = pdp.age.map((a, i) => (a >= 42 ? i : -1)).filter((i) => i >= 0);
  return [pdp["OLS-" + grp].y.slice(-1)[0], mean(sel.map((i) => pdp["LightGBM-" + grp][i])), mean(sel.map((i) => pdp["MLP-" + grp][i]))];
};

// ---------- 主题：宫墙红 + 墨色，琉璃金与青灰作辅助 ----------
const THEME = {
  name: "Beijing Hedonic STAR",
  headFontFace: "Microsoft YaHei",
  bodyFontFace: "Microsoft YaHei",
  colors: {
    dk1: "1C2230", lt1: "FFFFFF", dk2: "5B6474", lt2: "F3F4F6",
    accent1: "B8322A", accent2: "D69A2D", accent3: "2F6F7E", accent4: "9AA3B2",
    accent5: "F7E7E5", accent6: "2A3242", hlink: "2F6F7E", folHlink: "5B6474",
  },
};
const HEX = { ink: "1C2230", red: "B8322A", gold: "D69A2D", teal: "2F6F7E", slate: "9AA3B2", muted: "6B7280", grid: "E5E7EB", card: "F3F4F6", tint: "F7E7E5", dark2: "2A3242", light: "D9DDE5" };
const STAR = [["S", "背景"], ["T", "任务"], ["A", "行动"], ["R", "结果"]];

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 × 7.5 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "地铁、城区与房龄如何被定价？";
pres.author = "Data Mining Project";
const C = pres.SchemeColor;

// ---------- 版式 ----------
pres.defineSlideMaster({
  title: "COVER_DARK",
  background: { color: THEME.colors.dk1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.25, w: 11.7, h: 1.25, fontSize: 44, bold: true, color: C.background1, valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 2.6, w: 11.7, h: 0.7, fontSize: 20, color: C.background2, valign: "top", align: "left" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: THEME.colors.lt1 },
  margin: [0.5, 0.6, 0.6, 0.6],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.68, w: 12.1, h: 0.8, fontSize: 30, bold: true, color: C.text1, valign: "middle", align: "left" }, text: "" } },
    { text: { text: "地铁、城区与房龄如何被定价？· 链家北京二手房 2011–2017", options: { x: 0.6, y: 7.0, w: 8, h: 0.3, fontSize: 10, color: C.text2 } } },
  ],
  slideNumber: { x: 12.2, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: THEME.colors.dk2, align: "right" },
});
pres.defineSlideMaster({
  title: "CLOSING_DARK",
  background: { color: THEME.colors.dk1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.68, w: 12.1, h: 0.8, fontSize: 30, bold: true, color: C.background1, valign: "middle", align: "left" }, text: "" } },
  ],
  slideNumber: { x: 12.2, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: "9AA3B2", align: "right" },
});

// ---------- 部件 ----------
async function iconPng(Icon, color) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Icon, { color: "#" + color, size: "256" }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
const ICON = {};
async function loadIcons() {
  const list = { pin: Fa.FaMapMarkerAlt, subway: Fa.FaSubway, building: Fa.FaBuilding, calendar: Fa.FaCalendarAlt, puzzle: Fa.FaPuzzlePiece,
    table: Fa.FaTable, tree: Fa.FaSitemap, brain: Fa.FaProjectDiagram, ruler: Fa.FaRulerHorizontal, target: Fa.FaBullseye, flag: Fa.FaFlagCheckered,
    lightbulb: Fa.FaLightbulb, search: Fa.FaSearch, database: Fa.FaDatabase };
  for (const [k, v] of Object.entries(list)) ICON[k] = await iconPng(v, "FFFFFF");
}
function iconCircle(s, x, y, d, key, fill, name) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill }, objectName: name + " circle" });
  const p = d * 0.26;
  s.addImage({ data: ICON[key], x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, objectName: name + " icon" });
}
// STAR 进度标记：右上角四个圆点，当前阶段为红色
function starTracker(s, active, dark) {
  STAR.forEach(([L], i) => {
    const on = L === active;
    const x = 10.95 + i * 0.46, y = 0.28;
    const fill = on ? HEX.red : dark ? HEX.dark2 : HEX.card;
    s.addShape(pres.shapes.OVAL, { x, y, w: 0.36, h: 0.36, fill: { color: fill }, line: { color: fill }, objectName: `star tracker ${L}` });
    s.addText(L, { x, y, w: 0.36, h: 0.36, fontSize: 12, bold: true, align: "center", valign: "middle", margin: 0, color: on ? "FFFFFF" : dark ? "8A93A6" : HEX.muted, isTextBox: true, objectName: `star tracker ${L} label` });
  });
}
function kicker(s, text, dark) {
  s.addText(text, { x: 0.6, y: 0.3, w: 8, h: 0.32, fontSize: 13, bold: true, color: dark ? "E8A39C" : C.accent1, margin: 0, isTextBox: true, objectName: "stage kicker" });
}
const STAGE = { S: "S · 背景 Situation", T: "T · 任务 Task", A: "A · 行动 Action", R: "R · 结果 Result" };
function content(stage, title, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(title, { placeholder: "title" });
  kicker(s, STAGE[stage]);
  starTracker(s, stage);
  return s;
}
function card(s, x, y, w, h, name, color) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: color || HEX.card }, line: { color: color || HEX.card }, objectName: name });
}
function txt(s, text, o) {
  s.addText(text, Object.assign({ margin: 0, isTextBox: true, color: C.text1, valign: "top" }, o));
}
const AX = () => ({
  catAxisLabelColor: HEX.muted, valAxisLabelColor: HEX.muted, catAxisLabelFontSize: 12, valAxisLabelFontSize: 11,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", valGridLine: { color: HEX.grid, size: 0.75 },
  catGridLine: { style: "none" }, legendFontFace: "+mn-lt", legendFontSize: 12, legendColor: "444444",
  dataLabelFontFace: "+mn-lt", dataLabelFontSize: 11, dataLabelColor: "333333", titleFontFace: "+mn-lt",
  titleFontSize: 14, titleColor: HEX.ink, catAxisLineShow: true, catAxisLineColor: "BFC5CF", valAxisLineShow: false,
});
const notes = (s, dur, cum, script) => s.addNotes(`【建议时长 ${dur}｜累计 ${cum}】\n${script}`);

async function build() {
  await loadIcons();

  // ================= 1. 封面 =================
  pres.addSection({ title: "开场" });
  {
    const s = pres.addSlide({ masterName: "COVER_DARK", sectionTitle: "开场" });
    txt(s, "研究汇报 · 链家北京二手房成交数据（2011–2017）", { x: 0.8, y: 0.75, w: 9, h: 0.4, fontSize: 15, bold: true, color: "E8A39C", objectName: "cover kicker" });
    s.addText("地铁、城区与房龄如何被定价？", { placeholder: "title" });
    s.addText("特征价格模型 × 机器学习：用 29.5 万条成交记录拆解北京房价", { placeholder: "body" });
    const road = [["S", "背景", "房价与调控、特征价格", "1′35″"], ["T", "任务", "三个问题、一个难点", "0′45″"],
      ["A", "行动", "数据、三类模型、两种信息集", "1′40″"], ["R", "结果", "区位、地铁房龄、政策、模型", "4′45″"]];
    road.forEach(([L, h, d, t], i) => {
      const x = 0.8 + i * 3.0;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 3.95, w: 2.8, h: 1.9, rectRadius: 0.08, fill: { color: HEX.dark2 }, line: { color: HEX.dark2 }, objectName: `roadmap card ${L}` });
      s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: 4.2, w: 0.62, h: 0.62, fill: { color: HEX.red }, line: { color: HEX.red }, objectName: `roadmap dot ${L}` });
      txt(s, L, { x: x + 0.25, y: 4.2, w: 0.62, h: 0.62, fontSize: 22, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `roadmap letter ${L}` });
      txt(s, h, { x: x + 1.05, y: 4.22, w: 1.1, h: 0.6, fontSize: 20, bold: true, color: "FFFFFF", valign: "middle", objectName: `roadmap head ${L}` });
      txt(s, t, { x: x + 1.85, y: 4.22, w: 0.8, h: 0.6, fontSize: 13, color: "8A93A6", align: "right", valign: "middle", objectName: `roadmap time ${L}` });
      txt(s, d, { x: x + 0.25, y: 5.0, w: 2.4, h: 0.7, fontSize: 13, color: HEX.light, objectName: `roadmap desc ${L}` });
    });
    txt(s, "汇报人：［姓名］　｜　［日期］　｜　全程约 9 分钟", { x: 0.8, y: 6.45, w: 11.7, h: 0.4, fontSize: 14, color: "8A93A6", objectName: "cover presenter" });
    notes(s, "0:20", "0:20", "各位老师、同学好。我汇报的题目是《地铁、城区与房龄如何被定价？》。我会按 STAR 的顺序来讲：先讲背景，再讲研究任务，然后是我做了什么，最后是发现了什么。全程大约 9 分钟。");
  }

  // ================= 2. S：房价与调控 =================
  pres.addSection({ title: "S 背景" });
  {
    const s = content("S", "2012–2017：北京房价一路走高，调控政策密集出台", "S 背景");
    const stats = [
      [[{ text: "2.2 → 6.7", options: { fontSize: 34, bold: true, color: C.accent1 } }, { text: " 万元/㎡", options: { fontSize: 16, color: C.text2 } }], "成交单价中位数：2012 年初 → 2017 年 3–4 月"],
      [[{ text: "31.9 万", options: { fontSize: 34, bold: true, color: C.text1 } }, { text: " 条", options: { fontSize: 16, color: C.text2 } }], "链家网二手房成交记录（Kaggle 公开数据）"],
      [[{ text: "6", options: { fontSize: 34, bold: true, color: C.text1 } }, { text: " 轮", options: { fontSize: 16, color: C.text2 } }], "2011–2017 年主要的调控或宽松政策"],
    ];
    stats.forEach(([big, label], i) => {
      const x = 0.6 + i * 4.125;
      card(s, x, 1.75, 3.85, 1.55, `context stat card ${i + 1}`);
      txt(s, big, { x: x + 0.3, y: 1.9, w: 3.3, h: 0.7, valign: "middle", objectName: `context stat value ${i + 1}` });
      txt(s, label, { x: x + 0.3, y: 2.65, w: 3.3, h: 0.5, fontSize: 13, color: C.text2, objectName: `context stat label ${i + 1}` });
    });
    const ev = [
      ["2011.02", "京十五条", "限购：非京籍须连续 5 年纳税或社保", true],
      ["2013.03", "京二十条", "严征二手房转让 20% 个税", true],
      ["2014.09", "“930”新政", "认贷不认房，放宽首套认定", false],
      ["2015.03", "“330”新政", "降低二套首付；营业税免征期 5 年→2 年", false],
      ["2016.09", "“930”新政", "提高首付比例", true],
      ["2017.03", "“317”新政", "认房又认贷", true],
    ];
    const ly = 4.55;
    s.addShape(pres.shapes.LINE, { x: 1.65, y: ly, w: 10.05, h: 0, line: { color: "C9CED6", width: 2 }, objectName: "timeline axis" });
    ev.forEach(([d, n, desc, tight], i) => {
      const cx = 1.65 + i * 2.01;
      const col = tight ? HEX.red : HEX.teal;
      txt(s, d, { x: cx - 0.95, y: ly - 0.72, w: 1.9, h: 0.4, fontSize: 15, bold: true, color: C.text2, align: "center", objectName: `timeline date ${i + 1}` });
      s.addShape(pres.shapes.OVAL, { x: cx - 0.17, y: ly - 0.17, w: 0.34, h: 0.34, fill: { color: col }, line: { color: "FFFFFF", width: 2 }, objectName: `timeline node ${i + 1}` });
      txt(s, n, { x: cx - 0.95, y: ly + 0.35, w: 1.9, h: 0.4, fontSize: 16, bold: true, color: col, align: "center", objectName: `timeline policy ${i + 1}` });
      txt(s, desc, { x: cx - 0.95, y: ly + 0.8, w: 1.9, h: 0.95, fontSize: 12, color: C.text2, align: "center", objectName: `timeline desc ${i + 1}` });
    });
    txt(s, [{ text: "● ", options: { color: HEX.red } }, { text: "收紧　　", options: {} }, { text: "● ", options: { color: HEX.teal } }, { text: "放松", options: {} }],
      { x: 0.6, y: 6.5, w: 4, h: 0.3, fontSize: 12, color: C.text2, objectName: "timeline legend" });
    notes(s, "0:50", "1:10", "先看背景。2012 到 2017 年，北京二手房成交单价的中位数从每平方米约 2.2 万涨到 6.7 万。同一时期，调控政策一轮接一轮：2011 年限购，2013 年“京二十条”严征个税，2014、2015 年两次放松，2016 年“930”提高首付，2017 年“317”认房又认贷——红色是收紧，青色是放松。房价在涨、政策在变，这就引出一个问题：一套房的价格到底由什么决定？政策又在多大程度上改变了它？");
  }

  // ================= 3. S：特征价格 =================
  {
    const s = content("S", "一套房的价格，可以拆成各项特征的“隐含价格”", "S 背景");
    const feats = [["pin", "区位", "所在区、所在小区"], ["subway", "交通", "是否临近地铁"], ["building", "建筑", "面积、房龄、楼层、电梯、装修"], ["calendar", "时间", "成交月份、政策环境"]];
    feats.forEach(([ic, h, d], i) => {
      const x = 0.6 + i * 3.12;
      card(s, x, 1.75, 2.72, 2.45, `feature card ${i + 1}`);
      iconCircle(s, x + 0.3, 1.98, 0.72, ic, HEX.red, `feature ${i + 1}`);
      txt(s, h, { x: x + 0.3, y: 2.85, w: 2.2, h: 0.5, fontSize: 20, bold: true, objectName: `feature head ${i + 1}` });
      txt(s, d, { x: x + 0.3, y: 3.38, w: 2.2, h: 0.7, fontSize: 14, color: C.text2, objectName: `feature desc ${i + 1}` });
      if (i < 3) txt(s, "+", { x: x + 2.72, y: 2.6, w: 0.4, h: 0.6, fontSize: 30, bold: true, color: C.accent1, align: "center", valign: "middle", objectName: `feature plus ${i + 1}` });
    });
    txt(s, [{ text: "特征价格模型（Rosen，1974）：", options: { bold: true, color: C.text1 } }, { text: "对数单价对各项特征回归，系数 ≈ 该特征带来的百分比溢价" }],
      { x: 0.6, y: 4.4, w: 12.1, h: 0.4, fontSize: 15, color: C.text2, valign: "middle", objectName: "hedonic idea" });
    card(s, 0.6, 5.05, 12.1, 1.65, "puzzle card", HEX.tint);
    iconCircle(s, 0.9, 5.4, 0.9, "puzzle", HEX.red, "puzzle");
    txt(s, "难点：特征彼此纠缠", { x: 2.1, y: 5.25, w: 10.3, h: 0.45, fontSize: 18, bold: true, color: C.accent1, objectName: "puzzle head" });
    txt(s, "二、三环内的小区往往更老、离地铁更近。直接比较“近地铁”和“不近地铁”的房子，量到的可能是地段，而不是地铁本身。",
      { x: 2.1, y: 5.75, w: 10.3, h: 0.8, fontSize: 15, objectName: "puzzle body" });
    notes(s, "0:45", "1:55", "经济学里回答这个问题的标准工具是特征价格模型：把一套房的价格看成各项特征价格的加总——区位、交通、建筑本身和成交时间。用对数单价对这些特征回归，系数就近似是每个特征的百分比溢价。但难点在于这些特征彼此纠缠：二、三环内的小区往往更老、离地铁更近。如果直接比较近地铁和不近地铁的房子，量到的可能是地段，而不是地铁本身。");
  }

  // ================= 4. T：研究任务 =================
  pres.addSection({ title: "T 任务" });
  {
    const s = content("T", "研究任务：回答三个问题，先解决一个难点", "T 任务");
    const qs = [
      ["01", "横截面定价", "地铁、城区、房龄、电梯、装修……控制住其他特征后，各值多少钱？"],
      ["02", "时间与政策", "质量调整后的房价怎么走？“930”“317”前后，价格和成交量如何反应？"],
      ["03", "方法比较", "LightGBM、神经网络比 OLS 准多少？它们给出的边际效应一致吗？"],
    ];
    qs.forEach(([n, h, d], i) => {
      const x = 0.6 + i * 4.125;
      card(s, x, 1.75, 3.85, 3.35, `question card ${i + 1}`);
      txt(s, n, { x: x + 0.35, y: 1.98, w: 1.5, h: 0.75, fontSize: 38, bold: true, color: C.accent1, objectName: `question num ${i + 1}` });
      txt(s, h, { x: x + 0.35, y: 2.85, w: 3.2, h: 0.5, fontSize: 21, bold: true, objectName: `question head ${i + 1}` });
      txt(s, d, { x: x + 0.35, y: 3.45, w: 3.2, h: 1.7, fontSize: 17, color: C.text2, objectName: `question body ${i + 1}` });
    });
    card(s, 0.6, 5.4, 12.1, 1.35, "task key card", HEX.ink);
    iconCircle(s, 0.9, 5.66, 0.82, "target", HEX.red, "task key");
    txt(s, [{ text: "做法上的要点：", options: { bold: true, color: "E8A39C" } }, { text: "把区位控制得足够细（区 → 小区），并让三类模型看到相同的信息，再比较它们的结论。" }],
      { x: 2.0, y: 5.4, w: 10.4, h: 1.35, fontSize: 17, color: "FFFFFF", valign: "middle", objectName: "task key text" });
    notes(s, "0:45", "2:40", "所以本研究的任务是回答三个问题。第一，横截面上，地铁、城区、房龄这些特征各值多少钱；第二，时间上，质量调整后的房价怎么走，“930”和“317”前后价格和成交量怎么反应；第三，方法上，机器学习比 OLS 准多少，它们给出的边际效应是否一致。贯穿三个问题的要点是：把区位控制得足够细，并让不同模型看到相同的信息，再比较结论。");
  }

  // ================= 5. A：数据 =================
  pres.addSection({ title: "A 行动" });
  {
    const s = content("A", "数据：29.5 万条成交记录，覆盖 3,736 个小区", "A 行动");
    const st = [["318,851", "原始成交记录"], ["295,430", "清洗后样本（保留 92.7%）"], ["3,736", "个小区"], ["13", "个区（含亦庄开发区）"]];
    st.forEach(([v, l], i) => {
      const y = 1.75 + i * 1.25;
      txt(s, v, { x: 0.6, y, w: 3.2, h: 0.62, fontSize: 32, bold: true, color: i === 1 ? C.accent1 : C.text1, valign: "middle", objectName: `data stat value ${i + 1}` });
      txt(s, l, { x: 0.6, y: y + 0.62, w: 3.2, h: 0.4, fontSize: 13, color: C.text2, objectName: `data stat label ${i + 1}` });
    });
    s.addImage({ path: path.join(FIG, "fig2_district_map.png"), x: 4.15, y: 1.75, w: 8.55, h: 8.55 * 860 / 2157, objectName: "district boxplot and map" });
    txt(s, "左：各区成交单价分布；右：成交房源的空间分布（颜色越深，单价越高）", { x: 4.15, y: 5.22, w: 8.55, h: 0.3, fontSize: 11, color: C.text2, objectName: "data figure caption" });
    card(s, 4.15, 5.65, 8.55, 1.1, "variables card");
    txt(s, [{ text: "因变量：", options: { bold: true } }, { text: "ln（成交单价）", options: { breakLine: true } },
      { text: "特征：", options: { bold: true } }, { text: "面积 · 户型 · 楼层 · 房龄 · 建筑类型与结构 · 装修 · 梯户比 · 电梯 · 近地铁 · 满五年" }],
    { x: 4.4, y: 5.65, w: 8.1, h: 1.1, fontSize: 14, valign: "middle", paraSpaceAfter: 4, objectName: "variables text" });
    notes(s, "0:40", "3:20", "数据来自 Kaggle 上公开的链家北京二手房成交记录，原始约 31.9 万条。我剔除了时间、价格、面积异常和建成年代缺失等记录，最终保留 29.5 万条，覆盖 3,736 个小区、13 个区。右边左图是各区的单价分布，右图是成交房源的空间分布，可以看到非常明显的中心—外围梯度。因变量是对数单价，特征包括面积、楼层、房龄、电梯、近地铁等。");
  }

  // ================= 6. A：方法 =================
  {
    const s = content("A", "方法：三类模型 × 两种信息集，用同一把尺子比较", "A 行动");
    const ms = [["table", "OLS（固定效应）", "基准模型：系数可直接解读；用区或小区固定效应控制区位"],
      ["tree", "LightGBM", "梯度提升树：自动捕捉非线性和特征之间的交互"],
      ["brain", "MLP + 嵌入层", "神经网络：为每个区、每个小区学习一个“位置指纹”"]];
    ms.forEach(([ic, h, d], i) => {
      const x = 0.6 + i * 4.2;
      card(s, x, 1.75, 3.7, 2.3, `model card ${i + 1}`);
      iconCircle(s, x + 0.3, 1.98, 0.68, ic, i === 0 ? HEX.ink : HEX.red, `model ${i + 1}`);
      txt(s, h, { x: x + 1.15, y: 1.98, w: 2.4, h: 0.68, fontSize: 18, bold: true, valign: "middle", objectName: `model head ${i + 1}` });
      txt(s, d, { x: x + 0.3, y: 2.85, w: 3.15, h: 1.05, fontSize: 14, color: C.text2, objectName: `model desc ${i + 1}` });
      if (i < 2) txt(s, "→", { x: x + 3.7, y: 2.6, w: 0.5, h: 0.6, fontSize: 26, bold: true, color: C.accent1, align: "center", valign: "middle", objectName: `model arrow ${i + 1}` });
    });
    card(s, 0.6, 4.3, 5.95, 2.45, "information set card");
    txt(s, "两种信息集", { x: 0.9, y: 4.45, w: 5.4, h: 0.45, fontSize: 18, bold: true, objectName: "information set head" });
    [["A", HEX.slate, "只告诉模型“在哪个区”", "OLS-M2 · LightGBM-A · MLP-A"], ["B", HEX.red, "再加上小区级位置", "OLS-M3 · LightGBM-B（经纬度）· MLP-B（小区嵌入）"]].forEach(([L, col, h, d], i) => {
      const y = 5.05 + i * 0.82;
      s.addShape(pres.shapes.OVAL, { x: 0.9, y, w: 0.55, h: 0.55, fill: { color: col }, line: { color: col }, objectName: `info set ${L} dot` });
      txt(s, L, { x: 0.9, y, w: 0.55, h: 0.55, fontSize: 18, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `info set ${L} letter` });
      txt(s, [{ text: h, options: { bold: true, breakLine: true } }, { text: d, options: { fontSize: 12, color: C.text2 } }], { x: 1.65, y: y - 0.06, w: 4.75, h: 0.7, fontSize: 15, valign: "middle", objectName: `info set ${L} text` });
    });
    card(s, 6.75, 4.3, 5.95, 2.45, "ame card", HEX.tint);
    iconCircle(s, 7.05, 4.5, 0.6, "ruler", HEX.red, "ame");
    txt(s, "同一把尺子：反事实平均边际效应（AME）", { x: 7.8, y: 4.5, w: 4.75, h: 0.6, fontSize: 17, bold: true, valign: "middle", objectName: "ame head" });
    txt(s, [{ text: "把测试集里每套房的“近地铁”在 0 和 1 之间切换，比较预测单价的平均差异；对 OLS 而言，它正好等于 e" }, { text: "β", options: { superscript: true } }, { text: " − 1。" }],
      { x: 7.05, y: 5.25, w: 5.4, h: 1.0, fontSize: 14, objectName: "ame body" });
    txt(s, "80/20 随机划分 · 测试集 59,133 条", { x: 7.05, y: 6.3, w: 5.4, h: 0.3, fontSize: 12, color: C.text2, objectName: "ame split" });
    notes(s, "1:00", "4:20", "方法上我用了三类模型。OLS 是基准，用区或小区的固定效应控制区位，系数可以直接解读；LightGBM 是梯度提升树，能自动捕捉非线性和交互；神经网络 MLP 用嵌入层为每个区、每个小区学习一个“位置指纹”。为了公平比较，我设置了两种信息集：A 只告诉模型在哪个区，B 再加上小区级的位置。最后用同一把尺子——反事实平均边际效应——来比较：把每套房的“近地铁”在 0 和 1 之间切换，看预测价格平均变化多少。对 OLS 来说，这个值正好等于 e 的 β 次方减 1。");
  }

  // ================= 7. R1：区位 =================
  pres.addSection({ title: "R 结果" });
  {
    const s = content("R", "发现①：区位是第一定价因素——西城比朝阳贵 55%", "R 结果");
    const labels = dist.map((r) => r._);
    s.addChart(pres.charts.BAR, [
      { name: "OLS-M2", labels, values: dist.map((r) => r["OLS-M2"]) },
      { name: "LightGBM-A", labels, values: dist.map((r) => r["LightGBM-A"]) },
      { name: "MLP-A", labels, values: dist.map((r) => r["MLP-A"]) },
    ], Object.assign(AX(), { x: 0.6, y: 1.7, w: 8.75, h: 5.1, barDir: "col", barGrouping: "clustered", barGapWidthPct: 45, chartColors: [HEX.ink, HEX.red, HEX.gold],
      showLegend: true, legendPos: "t", valAxisTitle: "相对朝阳区的溢价（%）", showValAxisTitle: true, valAxisTitleFontSize: 12, valAxisTitleColor: HEX.muted,
      catAxisLabelPos: "low", valAxisMinVal: -60, valAxisMaxVal: 60, valAxisMajorUnit: 20, objectName: "district premium chart" }));
    const big = [["+55%", "西城 vs 朝阳", C.accent1], ["+37%", "东城 vs 朝阳", C.accent1], ["−46%", "房山 vs 朝阳", C.text1]];
    big.forEach(([v, l, col], i) => {
      const y = 1.8 + i * 1.2;
      txt(s, v, { x: 9.75, y, w: 2.95, h: 0.68, fontSize: 36, bold: true, color: col, valign: "middle", objectName: `district stat value ${i + 1}` });
      txt(s, l, { x: 9.75, y: y + 0.68, w: 2.95, h: 0.35, fontSize: 13, color: C.text2, objectName: `district stat label ${i + 1}` });
    });
    card(s, 9.75, 5.5, 2.95, 1.3, "district note card", HEX.tint);
    txt(s, "三类模型几乎重合；西城、东城、海淀也是优质中小学最集中的区", { x: 9.95, y: 5.5, w: 2.6, h: 1.3, fontSize: 13, valign: "middle", objectName: "district note" });
    notes(s, "0:50", "5:10", "第一个发现：区位是第一定价因素。控制住房特征后，同样一套房，在西城比在朝阳贵 55%，东城贵 37%，海淀贵 30%；远郊的房山便宜 46%，算下来西城的单价约是房山的 2.9 倍。三种颜色分别是三类模型，几乎完全重合，最大差距不超过 5.3 个百分点。西城、东城、海淀恰好也是优质中小学最集中的三个区，所以城区溢价里有相当一部分可以理解为学区价值——不过数据里没有学校信息，这一点只能作为解读。");
  }

  // ================= 8. R2：地铁与房龄（故事高潮） =================
  {
    const s = content("R", "发现②：控制到小区后，地铁溢价消失、房龄折旧显现", "R 结果");
    const models = ["OLS", "LightGBM", "MLP"];
    const subA = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => meRow(m)["近地铁 %"]);
    const subB = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => meRow(m)["近地铁 %"]);
    const sA = [{ name: "A：只控制到区", labels: models }, { name: "B：控制到小区", labels: models }];
    const opt = (x, title, min, max, unit, name) => Object.assign(AX(), { x, y: 1.7, w: 5.95, h: 3.75, barDir: "col", barGrouping: "clustered", barGapWidthPct: 60,
      chartColors: [HEX.slate, HEX.red], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t",
      title, showTitle: true, valAxisMinVal: min, valAxisMaxVal: max, valAxisMajorUnit: unit, catAxisLabelPos: "low", objectName: name });
    s.addChart(pres.charts.BAR, [Object.assign({}, sA[0], { values: subA }), Object.assign({}, sA[1], { values: subB })], opt(0.6, "近地铁溢价（%）", -4, 12, 4, "subway premium chart"));
    s.addChart(pres.charts.BAR, [Object.assign({}, sA[0], { values: oldAge("A") }), Object.assign({}, sA[1], { values: oldAge("B") })], opt(6.75, "房龄 40 年以上 vs 0–5 年（%）", -20, 10, 5, "old building chart"));
    txt(s, "OLS 为 40 年以上分段系数；LightGBM、MLP 为 42–50 年部分依赖曲线的均值", { x: 6.75, y: 5.45, w: 5.95, h: 0.28, fontSize: 10, color: C.text2, objectName: "old building chart note" });
    card(s, 0.6, 5.85, 12.1, 0.95, "why card", HEX.tint);
    txt(s, [{ text: "为什么？", options: { bold: true, color: C.accent1 } },
      { text: "4,035 个小区中只有 570 个内部同时有近/不近地铁的房源——区级比较量到的是“地铁沿线的好地段”；老房多在二、三环，好地段掩盖了折旧。真实折旧约每 10 年 2%。" }],
    { x: 0.85, y: 5.85, w: 11.6, h: 0.95, fontSize: 14, valign: "middle", objectName: "why text" });
    notes(s, "1:15", "6:25", "第二个发现是整个研究最关键的一页。灰色是只控制到区，红色是控制到小区。左图：只控制到区时，三类模型都说近地铁贵 8% 到 10%；控制到小区后，溢价降到接近零。右图更反直觉：只控制到区时，40 年以上的老房反而比新房贵 5% 左右；控制到小区后，变成便宜 8% 左右。原因在下面这行：4,035 个小区里只有 570 个内部同时有近地铁和不近地铁的房子，区级比较量到的其实是“地铁沿线的好地段”；而老公房集中在二、三环，好地段掩盖了折旧。真实的折旧大约是每 10 年 2%——北京房价主要是土地、也就是区位的价值。");
  }

  // ================= 9. R3：政策 =================
  {
    const s = content("R", "发现③：“930”只让涨势暂停，“317”才让价格转跌", "R 结果");
    const labels = idx.map((r) => (r._.slice(5, 7) === "01" ? r._.slice(0, 4) : ""));
    s.addChart(pres.charts.LINE, [
      { name: "原始成交单价中位数（未调整）", labels, values: idx.map((r) => r.raw_median) },
      { name: "质量调整后的特征价格指数", labels, values: idx.map((r) => r.hedonic_M2) },
    ], Object.assign(AX(), { x: 0.6, y: 1.7, w: 7.9, h: 3.75, chartColors: [HEX.slate, HEX.red], lineSize: 2.5, lineDataSymbol: "none",
      showLegend: true, legendPos: "t", catAxisLabelFrequency: 1, catAxisLabelRotate: 0, valAxisMinVal: 50, valAxisMaxVal: 300, valAxisMajorUnit: 50,
      valAxisTitle: "2012 年平均 = 100", showValAxisTitle: true, valAxisTitleFontSize: 12, valAxisTitleColor: HEX.muted, objectName: "price index chart" }));
    const short = ["2012 平稳期", "京二十条后", "宽松期", "930 收紧后", "317 新政后"];
    regimes.forEach((r, i) => {
      const x = 0.6 + i * 1.6, v = r["累计涨幅%"];
      card(s, x, 5.6, 1.48, 1.2, `regime card ${i + 1}`);
      txt(s, (v > 0 ? "+" : "") + v.toFixed(1) + "%", { x: x + 0.1, y: 5.7, w: 1.28, h: 0.5, fontSize: 20, bold: true, color: v > 5 ? C.accent1 : v < -5 ? C.accent3 : C.text1, align: "center", valign: "middle", objectName: `regime value ${i + 1}` });
      txt(s, short[i], { x: 0.65 + i * 1.6, y: 6.25, w: 1.38, h: 0.45, fontSize: 12, color: C.text2, align: "center", objectName: `regime label ${i + 1}` });
    });
    const evc = [["930 新政（2016.09）", "2.3% → 0.1%", "−51%", "涨势暂停，数月后恢复上涨", HEX.card],
      ["317 新政（2017.03）", "1.5% → −0.6%", "−80%", "价格由涨转跌", HEX.tint]];
    evc.forEach(([h, g, v, d, fill], i) => {
      const y = 1.75 + i * 2.55;
      card(s, 8.85, y, 3.85, 2.35, `event card ${i + 1}`, fill);
      txt(s, h, { x: 9.1, y: y + 0.15, w: 3.4, h: 0.45, fontSize: 17, bold: true, objectName: `event head ${i + 1}` });
      txt(s, g, { x: 9.1, y: y + 0.65, w: 2.4, h: 0.55, fontSize: 21, bold: true, color: C.accent1, valign: "middle", objectName: `event growth ${i + 1}` });
      txt(s, "周均涨幅（前后 8 周）", { x: 9.1, y: y + 1.2, w: 2.4, h: 0.3, fontSize: 11, color: C.text2, objectName: `event growth label ${i + 1}` });
      txt(s, v, { x: 11.6, y: y + 0.65, w: 0.95, h: 0.55, fontSize: 21, bold: true, color: C.text1, valign: "middle", objectName: `event volume ${i + 1}` });
      txt(s, "周成交量", { x: 11.6, y: y + 1.2, w: 0.95, h: 0.3, fontSize: 11, color: C.text2, objectName: `event volume label ${i + 1}` });
      txt(s, d, { x: 9.1, y: y + 1.62, w: 3.4, h: 0.5, fontSize: 14, valign: "middle", objectName: `event desc ${i + 1}` });
    });
    notes(s, "1:00", "7:25", "第三个发现关于政策。我用月度固定效应构造了质量调整后的价格指数，2012 年等于 100，2017 年 4 月达到 283 的峰值。下面是各政策阶段的累计涨幅：2014 到 2016 年宽松期涨了 70%；2016 年“930”收紧之后，价格还涨了 25.6%。右边是周度事件研究：“930”后周均涨幅从 2.3% 降到 0.1%，成交量减半，但几个月后又恢复上涨；“317”认房又认贷之后，价格由涨转跌，成交量下降 80%。两次都是量先于价。");
  }

  // ================= 10. R4：模型比较 =================
  {
    const s = content("R", "发现④：机器学习预测更准，但结论与 OLS 一致", "R 结果");
    const models = ["OLS", "LightGBM", "MLP"];
    const mA = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => perfRow(m).MAPE_pct);
    const mB = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => perfRow(m).MAPE_pct);
    s.addChart(pres.charts.BAR, [{ name: "A：只控制到区", labels: models, values: mA }, { name: "B：控制到小区", labels: models, values: mB }],
      Object.assign(AX(), { x: 0.6, y: 1.7, w: 6.3, h: 5.1, barDir: "col", barGrouping: "clustered", barGapWidthPct: 60, chartColors: [HEX.slate, HEX.red],
        showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t", valAxisMinVal: 0, valAxisMaxVal: 20,
        title: "测试集平均百分比误差 MAPE（%，越低越好）", showTitle: true, catAxisLabelPos: "low", objectName: "mape chart" }));
    card(s, 7.25, 1.75, 5.45, 2.1, "prediction card");
    txt(s, "预测", { x: 7.5, y: 1.9, w: 2, h: 0.4, fontSize: 15, bold: true, color: C.text2, objectName: "prediction head" });
    txt(s, "6.4%", { x: 7.5, y: 2.3, w: 2.1, h: 0.75, fontSize: 36, bold: true, color: C.accent1, valign: "middle", objectName: "prediction value" });
    txt(s, "LightGBM-B（R² 0.955）", { x: 7.5, y: 3.1, w: 2.2, h: 0.35, fontSize: 12, color: C.text2, objectName: "prediction label" });
    txt(s, "加入小区位置后误差几乎减半，这一步的提升比换模型大得多", { x: 9.8, y: 2.3, w: 2.7, h: 1.4, fontSize: 14, valign: "middle", objectName: "prediction note" });
    txt(s, "边际效应：近地铁溢价（%）", { x: 7.25, y: 4.1, w: 5.45, h: 0.4, fontSize: 15, bold: true, objectName: "consistency head" });
    const hdr = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.ink }, align: "center" } });
    const row = (lab, ms, fill) => [{ text: lab, options: { bold: true, fill: { color: fill } } }].concat(ms.map((m) => ({ text: meRow(m)["近地铁 %"].toFixed(1), options: { align: "center", fill: { color: fill } } })));
    s.addTable([[hdr("信息集"), hdr("OLS"), hdr("LightGBM"), hdr("MLP")],
      row("A：只控制到区", ["OLS-M2", "LightGBM-A", "MLP-A"], HEX.card), row("B：控制到小区", ["OLS-M3", "LightGBM-B", "MLP-B"], HEX.tint)],
    { x: 7.25, y: 4.6, w: 5.45, colW: [1.85, 1.2, 1.2, 1.2], fontSize: 14, color: C.text1, border: { type: "solid", pt: 1, color: "FFFFFF" }, rowH: 0.5, valign: "middle", objectName: "consistency table" });
    txt(s, "结论差异来自信息集，而不是模型", { x: 7.25, y: 6.25, w: 5.45, h: 0.45, fontSize: 15, bold: true, color: C.accent1, valign: "middle", objectName: "consistency takeaway" });
    notes(s, "0:50", "8:15", "第四个发现是模型比较。左图是测试集的平均百分比误差，越低越好。LightGBM 在两组里都最准，加了小区位置后误差只有 6.4%。但更重要的是：从 A 组到 B 组，误差几乎减半，这一步的提升比换模型大得多。右边的表说明，在同一信息集里，三类模型给出的地铁溢价高度一致：A 组都在 8% 到 10%，B 组都在 0 附近。结论的差异来自信息集，而不是模型。");
  }

  // ================= 11. 结论 =================
  pres.addSection({ title: "结论" });
  {
    const s = pres.addSlide({ masterName: "CLOSING_DARK", sectionTitle: "结论" });
    s.addText("结论：控制了什么，比用什么模型更重要", { placeholder: "title" });
    kicker(s, "R · 结果 Result", true);
    starTracker(s, "R", true);
    const pts = [
      ["pin", "区位决定房价", "核心城区溢价 30%–55%，远郊折价 27%–46%；三类模型的估计一致"],
      ["search", "地铁与房龄要看控制", "区级比较的约 10% 地铁溢价来自地段；控制到小区，才看到每 10 年约 2% 的折旧"],
      ["flag", "政策与模型", "“317”认房又认贷才让价格转跌；机器学习预测更准，但同一信息下结论与 OLS 一致"],
    ];
    pts.forEach(([ic, h, d], i) => {
      const x = 0.6 + i * 4.125;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.75, w: 3.85, h: 3.45, rectRadius: 0.08, fill: { color: HEX.dark2 }, line: { color: HEX.dark2 }, objectName: `conclusion card ${i + 1}` });
      iconCircle(s, x + 0.3, 2.0, 0.75, ic, HEX.red, `conclusion ${i + 1}`);
      txt(s, h, { x: x + 0.3, y: 2.95, w: 3.3, h: 0.5, fontSize: 20, bold: true, color: "FFFFFF", objectName: `conclusion head ${i + 1}` });
      txt(s, d, { x: x + 0.3, y: 3.55, w: 3.3, h: 1.55, fontSize: 16, color: HEX.light, objectName: `conclusion body ${i + 1}` });
    });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.5, w: 12.1, h: 1.25, rectRadius: 0.08, fill: { color: HEX.red }, line: { color: HEX.red }, objectName: "implication card" });
    iconCircle(s, 0.9, 5.73, 0.8, "lightbulb", HEX.ink, "implication");
    txt(s, [{ text: "政策启示：", options: { bold: true } }, { text: "评估地铁、学区等公共品的价值时，必须把区位控制到小区甚至更细；直接压缩需求的限购比单纯调首付更能扭转价格。" }],
      { x: 2.0, y: 5.5, w: 10.45, h: 1.25, fontSize: 16, color: "FFFFFF", valign: "middle", objectName: "implication text" });
    notes(s, "0:50", "9:05", "总结一下。第一，区位决定房价，三类模型一致；第二，地铁溢价和房龄折旧都取决于区位控制得多细；第三，“317”这类直接压缩需求的限购才能扭转价格，机器学习预测更准，但在同样的信息下结论与 OLS 一致。所以我的核心结论是：控制了什么，比用什么模型更重要。对政策评估的启示是：评估地铁、学区这类公共品的价值时，必须把区位控制到小区甚至更细。");
  }

  // ================= 12. 谢谢 / 下一步 =================
  {
    const s = pres.addSlide({ masterName: "CLOSING_DARK", sectionTitle: "结论" });
    s.addText("谢谢！欢迎提问", { placeholder: "title" });
    txt(s, "局限与下一步", { x: 0.6, y: 1.9, w: 6, h: 0.45, fontSize: 18, bold: true, color: "E8A39C", objectName: "next head" });
    const nx = [["因果识别", "系数是条件相关；可用地铁新线开通做双重差分"], ["学区溢价", "城区溢价只是近似；可匹配小区对口学校直接估计"], ["预测验证", "目前为随机划分；真实预测需按时间切分验证"]];
    nx.forEach(([h, d], i) => {
      const x = 0.6 + i * 4.125;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.55, w: 3.85, h: 1.6, rectRadius: 0.08, fill: { color: HEX.dark2 }, line: { color: HEX.dark2 }, objectName: `next card ${i + 1}` });
      txt(s, h, { x: x + 0.3, y: 2.75, w: 3.3, h: 0.45, fontSize: 18, bold: true, color: "FFFFFF", objectName: `next title ${i + 1}` });
      txt(s, d, { x: x + 0.3, y: 3.25, w: 3.3, h: 0.8, fontSize: 15, color: HEX.light, objectName: `next body ${i + 1}` });
    });
    iconCircle(s, 0.6, 4.75, 0.6, "database", HEX.red, "repro");
    txt(s, "全部代码与结果见 analysis.ipynb，可一键复现；论文 PDF / Word 版见 paper/ 目录", { x: 1.4, y: 4.75, w: 11.3, h: 0.6, fontSize: 15, color: HEX.light, valign: "middle", objectName: "repro text" });
    notes(s, "0:15", "9:20", "研究也有局限：系数是条件相关；城区溢价只是学区价值的近似；预测用的是随机划分。下一步可以用地铁新线开通做双重差分、匹配学区信息、按时间切分验证。谢谢大家，欢迎提问。");
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
}

build().catch((e) => { console.error(e); process.exit(1); });
