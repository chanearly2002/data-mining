// 生成讲解论文的 PPT（学术汇报结构：目录 + 六章编号页，约 9 分钟）：
//   PPTX_SKILL=<pptx skill 目录> node build_deck.js
// 需要 pptxgenjs、react、react-dom、react-icons、sharp；数据来自 ../results，封面图由 make_cover_map.py 生成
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

// ---------- 主题：藏青为主色，宫墙红作强调，琉璃金作辅助 ----------
const THEME = {
  name: "Beijing Hedonic Academic",
  headFontFace: "Microsoft YaHei",
  bodyFontFace: "Microsoft YaHei",
  colors: {
    dk1: "1A1F2C", lt1: "FFFFFF", dk2: "5B6474", lt2: "F3F5F9",
    accent1: "1F3864", accent2: "B8322A", accent3: "D69A2D", accent4: "5D7AA8",
    accent5: "E9EEF6", accent6: "F8E9E7", hlink: "1F3864", folHlink: "5B6474",
  },
};
const HEX = { ink: "1A1F2C", navy: "1F3864", red: "B8322A", gold: "D69A2D", blue: "5D7AA8", slate: "9AA3B2", muted: "5B6474",
  grid: "E5E7EB", card: "F3F5F9", ntint: "E9EEF6", rtint: "F8E9E7" };
const SERIF = "Times New Roman";

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 × 7.5 in
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "地铁、城区与房龄如何被定价？";
pres.author = "Data Mining Project";
const C = pres.SchemeColor;

// ---------- 版式 ----------
pres.defineSlideMaster({
  title: "COVER",
  background: { color: THEME.colors.lt1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 1.3, w: 7.7, h: 0.95, fontSize: 36, bold: true, color: C.accent1, valign: "middle", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.7, y: 2.25, w: 7.7, h: 0.5, fontSize: 18, color: C.text2, valign: "top", align: "left" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: THEME.colors.lt1 },
  margin: [0.5, 0.6, 0.6, 0.6],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 1.62, y: 0.36, w: 11.1, h: 0.58, fontSize: 26, bold: true, color: C.accent1, valign: "middle", align: "left" }, text: "" } },
    { placeholder: { options: { name: "sub", type: "body", x: 1.62, y: 0.92, w: 11.1, h: 0.36, fontSize: 14, bold: true, fontFace: SERIF, color: C.text2, valign: "middle", align: "left" }, text: "" } },
    { text: { text: "地铁、城区与房龄如何被定价？· 链家北京二手房 2011–2017", options: { x: 0.6, y: 7.0, w: 8, h: 0.3, fontSize: 10, color: C.text2 } } },
  ],
  slideNumber: { x: 12.2, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: THEME.colors.dk2, align: "right" },
});

// ---------- 部件 ----------
async function iconPng(Icon, color) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Icon, { color: "#" + color, size: "256" }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
const ICON = {};
async function loadIcons() {
  const list = { list: Fa.FaListUl, pin: Fa.FaMapMarkerAlt, subway: Fa.FaSubway, building: Fa.FaBuilding, calendar: Fa.FaCalendarAlt,
    table: Fa.FaTable, tree: Fa.FaSitemap, brain: Fa.FaProjectDiagram, lightbulb: Fa.FaLightbulb, chart: Fa.FaChartLine, balance: Fa.FaBalanceScale };
  for (const [k, v] of Object.entries(list)) ICON[k] = await iconPng(v, "FFFFFF");
}
function iconCircle(s, x, y, d, key, fill, name) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill }, objectName: name + " circle" });
  const p = d * 0.26;
  s.addImage({ data: ICON[key], x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, objectName: name + " icon" });
}
function card(s, x, y, w, h, name, color) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: color || HEX.card }, line: { color: color || HEX.card }, objectName: name });
}
function txt(s, text, o) {
  s.addText(text, Object.assign({ margin: 0, isTextBox: true, color: C.text1, valign: "top" }, o));
}
// 章节编号徽标 + 中文标题 + 英文副标题（参考学术汇报的“1.1 标题 / English subtitle”样式）
function content(num, zh, en, section, icon) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(zh, { placeholder: "title" });
  s.addText(en, { placeholder: "sub" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 0.4, w: 0.86, h: 0.86, rectRadius: 0.1, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: "section badge" });
  if (icon) s.addImage({ data: ICON[icon], x: 0.81, y: 0.61, w: 0.44, h: 0.44, objectName: "section badge icon" });
  else txt(s, num, { x: 0.6, y: 0.4, w: 0.86, h: 0.86, fontSize: num.length > 2 ? 20 : 24, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: "section badge number" });
  return s;
}
// 小节标题：■ 中文 + 英文
function head(s, x, y, w, zh, en, name) {
  txt(s, [{ text: "■ ", options: { color: C.accent2, fontSize: 12 } }, { text: zh, options: { bold: true, color: C.accent1 } },
    { text: en ? "　" + en : "", options: { fontFace: SERIF, bold: true, color: C.text2, fontSize: 13 } }],
  { x, y, w, h: 0.4, fontSize: 17, valign: "middle", objectName: name });
}
// 页底 ★ 要点条
function takeaway(s, runs) {
  card(s, 0.6, 6.22, 12.13, 0.6, "takeaway card", HEX.rtint);
  txt(s, "★", { x: 0.75, y: 6.22, w: 0.45, h: 0.6, fontSize: 20, bold: true, color: C.accent2, align: "center", valign: "middle", objectName: "takeaway star" });
  txt(s, runs, { x: 1.3, y: 6.22, w: 11.3, h: 0.6, fontSize: 16, bold: true, valign: "middle", objectName: "takeaway text" });
}
const red = (t) => ({ text: t, options: { color: C.accent2 } });
const AX = () => ({
  catAxisLabelColor: HEX.muted, valAxisLabelColor: HEX.muted, catAxisLabelFontSize: 12, valAxisLabelFontSize: 11,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", valGridLine: { color: HEX.grid, size: 0.75 },
  catGridLine: { style: "none" }, legendFontFace: "+mn-lt", legendFontSize: 12, legendColor: "444444",
  dataLabelFontFace: "+mn-lt", dataLabelFontSize: 11, dataLabelColor: "333333", titleFontFace: "+mn-lt",
  titleFontSize: 14, titleColor: HEX.ink, catAxisLineShow: true, catAxisLineColor: "BFC5CF", valAxisLineShow: false,
});
// 讲稿：自动累计时长，便于控制在 9 分钟左右
let elapsed = 0;
const mmss = (sec) => `${Math.floor(sec / 60)}:${String(sec % 60).padStart(2, "0")}`;
const notes = (s, dur, script) => {
  const [m, sec] = dur.split(":").map(Number);
  elapsed += m * 60 + sec;
  s.addNotes(`【建议时长 ${dur}｜累计 ${mmss(elapsed)}】\n${script}`);
};
// 表格单元格
const th = (t, o) => ({ text: t, options: Object.assign({ bold: true, color: "FFFFFF", fill: { color: HEX.navy }, align: "center" }, o) });
const td = (t, fill, o) => ({ text: t, options: Object.assign({ fill: { color: fill } }, o) });
// 从 (x1,y1) 指向 (x2,y2) 的箭头
function arrow(s, x1, y1, x2, y2, name, o) {
  s.addShape(pres.shapes.LINE, Object.assign({ x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1),
    flipH: x2 < x1, flipV: y2 < y1, line: Object.assign({ color: HEX.muted, width: 1.75, endArrowType: "triangle" }, o || {}), objectName: name }));
}

async function build() {
  await loadIcons();

  // ================= 封面 =================
  pres.addSection({ title: "封面与目录" });
  {
    const s = pres.addSlide({ masterName: "COVER", sectionTitle: "封面与目录" });
    txt(s, "论文汇报 · Research Presentation", { x: 0.7, y: 0.75, w: 7.7, h: 0.4, fontSize: 15, bold: true, color: C.accent2, objectName: "cover kicker" });
    s.addText("地铁、城区与房龄如何被定价？", { placeholder: "title" });
    s.addText("——基于链家北京二手房成交数据的特征价格模型与机器学习比较", { placeholder: "body" });
    txt(s, "How Are Subway Access, Districts and Building Age Priced? Hedonic and Machine-Learning Evidence from Beijing’s Second-hand Housing Market",
      { x: 0.7, y: 2.95, w: 7.5, h: 0.85, fontSize: 16, bold: true, fontFace: SERIF, color: C.accent4, objectName: "cover english title" });
    const facts = [["295,430", "笔成交"], ["3,736", "个小区"], ["2011–2017", "成交年份"]];
    facts.forEach(([v, l], i) => {
      const x = 0.7 + i * 2.55;
      card(s, x, 4.15, 2.35, 1.0, `cover fact card ${i + 1}`, HEX.ntint);
      txt(s, v, { x: x + 0.2, y: 4.22, w: 2.0, h: 0.5, fontSize: 22, bold: true, color: C.accent1, valign: "middle", objectName: `cover fact value ${i + 1}` });
      txt(s, l, { x: x + 0.2, y: 4.72, w: 2.0, h: 0.32, fontSize: 13, color: C.text2, objectName: `cover fact label ${i + 1}` });
    });
    txt(s, [{ text: "汇报人：", options: { bold: true } }, { text: "［姓名］", options: { breakLine: true } }, { text: "日　期：", options: { bold: true } }, { text: "［日期］" }],
      { x: 0.7, y: 5.55, w: 5, h: 0.8, fontSize: 16, color: C.text1, paraSpaceAfter: 4, objectName: "cover presenter" });
    s.addImage({ path: path.join(__dirname, "assets", "cover_map.png"), x: 8.15, y: 0.55, w: 5.09, h: 5.09 * 1478 / 1296, objectName: "beijing transaction map" });
    txt(s, "每个点是一笔成交，越红单价越高", { x: 8.6, y: 6.45, w: 4.2, h: 0.3, fontSize: 11, color: C.text2, align: "center", objectName: "cover map caption" });
    notes(s, "0:20", "各位老师、同学好。我汇报的题目是《地铁、城区与房龄如何被定价？》，用链家北京二手房成交数据，比较特征价格模型和机器学习。右边这张图，每个点是一笔成交，越红越贵。");
  }

  // ================= 目录 =================
  {
    const s = content("", "目录", "CONTENTS", "封面与目录", "list");
    const ch = [
      ["01", "研究背景与动机", "Background & Motivation", "房价与调控 · 两大挑战 · 本文思路"],
      ["02", "数据与变量", "Data & Variables", "29.5 万条成交 · 样本清洗 · 空间分布"],
      ["03", "研究设计", "Research Design", "特征价格回归 · 机器学习 · 信息集与 AME"],
      ["04", "实证结果", "Empirical Results", "城区溢价 · 地铁与房龄 · 价格指数与政策"],
      ["05", "模型比较", "Model Comparison", "预测精度 · 边际效应一致性"],
      ["06", "讨论与总结", "Discussion & Conclusion", "主要发现 · 贡献 · 局限与展望"],
    ];
    ch.forEach(([n, zh, en, d], i) => {
      const y = 1.6 + i * 0.86;
      card(s, 0.6, y, 12.13, 0.72, `contents row ${n}`, HEX.ntint);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y, w: 1.0, h: 0.72, rectRadius: 0.08, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: `contents number box ${n}` });
      txt(s, n, { x: 0.6, y, w: 1.0, h: 0.72, fontSize: 24, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `contents number ${n}` });
      txt(s, zh, { x: 1.9, y, w: 2.9, h: 0.72, fontSize: 20, bold: true, color: C.accent1, valign: "middle", objectName: `contents title ${n}` });
      txt(s, en, { x: 4.85, y, w: 3.4, h: 0.72, fontSize: 15, bold: true, fontFace: SERIF, color: C.text2, valign: "middle", objectName: `contents english ${n}` });
      txt(s, d, { x: 8.3, y, w: 4.25, h: 0.72, fontSize: 14, color: C.text2, valign: "middle", objectName: `contents desc ${n}` });
    });
    notes(s, "0:15", "汇报分六部分：背景与动机、数据、研究设计、实证结果、模型比较，最后是讨论与总结。重点在第四、五部分。");
  }

  // ================= 1.1 研究背景 =================
  pres.addSection({ title: "01 研究背景与动机" });
  {
    const s = content("1.1", "研究背景：房价一路走高，调控密集出台", "Background: Soaring Prices and Frequent Policy Shifts", "01 研究背景与动机");
    const stats = [
      [[{ text: "2.2 → 6.7", options: { fontSize: 30, bold: true, color: C.accent2 } }, { text: " 万元/㎡", options: { fontSize: 15, color: C.text2 } }], "成交单价中位数，2012 初 → 2017 春"],
      [[{ text: "6", options: { fontSize: 30, bold: true, color: C.accent1 } }, { text: " 轮", options: { fontSize: 15, color: C.text2 } }], "2011–2017 年主要的调控或宽松政策，几乎每年一轮"],
      [[{ text: "31.9 万", options: { fontSize: 30, bold: true, color: C.accent1 } }, { text: " 条", options: { fontSize: 15, color: C.text2 } }], "链家网成交记录：大样本让区位能控制到小区一级"],
    ];
    stats.forEach(([big, label], i) => {
      const x = 0.6 + i * 4.125;
      card(s, x, 1.55, 3.88, 1.45, `context stat card ${i + 1}`);
      txt(s, big, { x: x + 0.25, y: 1.65, w: 3.4, h: 0.65, valign: "middle", objectName: `context stat value ${i + 1}` });
      txt(s, label, { x: x + 0.25, y: 2.33, w: 3.4, h: 0.55, fontSize: 14, color: C.text2, objectName: `context stat label ${i + 1}` });
    });
    head(s, 0.6, 3.3, 7, "主要调控政策", "Housing Policy Timeline", "timeline head");
    txt(s, [{ text: "● ", options: { color: HEX.red } }, { text: "收紧　　" }, { text: "● ", options: { color: HEX.blue } }, { text: "放松" }],
      { x: 9.73, y: 3.3, w: 3, h: 0.4, fontSize: 13, color: C.text2, align: "right", valign: "middle", objectName: "timeline legend" });
    const ev = [
      ["2011.02", "京十五条", ["限购：非京籍须", "连续 5 年纳税或社保"], true],
      ["2013.03", "京二十条", ["严征二手房转让", "20% 个人所得税"], true],
      ["2014.09", "“930”新政", ["认贷不认房", "放宽首套认定"], false],
      ["2015.03", "“330”新政", ["降低二套首付", "营业税免征 5 → 2 年"], false],
      ["2016.09", "“930”新政", ["提高首套、", "二套首付比例"], true],
      ["2017.03", "“317”新政", ["认房又认贷", "二套首付大幅提高"], true],
    ];
    const ly = 4.5;
    s.addShape(pres.shapes.LINE, { x: 1.65, y: ly, w: 10.05, h: 0, line: { color: "C9CED6", width: 2 }, objectName: "timeline axis" });
    ev.forEach(([d, n, desc, tight], i) => {
      const cx = 1.65 + i * 2.01;
      const col = tight ? HEX.red : HEX.blue;
      txt(s, d, { x: cx - 0.95, y: ly - 0.6, w: 1.9, h: 0.36, fontSize: 15, bold: true, color: C.text2, align: "center", objectName: `timeline date ${i + 1}` });
      s.addShape(pres.shapes.OVAL, { x: cx - 0.16, y: ly - 0.16, w: 0.32, h: 0.32, fill: { color: col }, line: { color: "FFFFFF", width: 2 }, objectName: `timeline node ${i + 1}` });
      txt(s, n, { x: cx - 0.95, y: ly + 0.3, w: 1.9, h: 0.38, fontSize: 16, bold: true, color: col, align: "center", objectName: `timeline policy ${i + 1}` });
      txt(s, desc.map((d, j) => ({ text: d, options: { breakLine: j === 0 } })), { x: cx - 0.95, y: ly + 0.72, w: 1.9, h: 0.6, fontSize: 13, color: C.text2, align: "center", objectName: `timeline desc ${i + 1}` });
    });
    takeaway(s, [{ text: "本文回答三个问题：" }, red("① 各项特征值多少钱　② 政策如何改变价格路径　③ 机器学习与 OLS 的结论是否一致")]);
    notes(s, "0:45", "先看背景。2012 到 2017 年，北京二手房成交单价中位数从每平方米 2.2 万涨到 6.7 万。政策一轮接一轮：2011 年限购、2013 年严征个税，2014、2015 年两次放松，2016 年“930”和 2017 年“317”再度收紧——红色是收紧，蓝色是放松。房价在涨、政策在变，所以本文回答三个问题：各项特征值多少钱？政策怎样改变价格路径？机器学习和传统回归的结论一致吗？");
  }

  // ================= 1.2 两大挑战 =================
  {
    const s = content("1.2", "两大挑战", "Two Core Challenges", "01 研究背景与动机");
    const cols = [0.6, 6.79];
    cols.forEach((x0, i) => {
      card(s, x0, 1.55, 5.94, 4.47, `challenge card ${i + 1}`);
      s.addShape(pres.shapes.OVAL, { x: x0 + 0.25, y: 1.72, w: 0.5, h: 0.5, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: `challenge number circle ${i + 1}` });
      txt(s, String(i + 1), { x: x0 + 0.25, y: 1.72, w: 0.5, h: 0.5, fontSize: 18, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `challenge number ${i + 1}` });
    });
    // ① 区位混杂
    txt(s, [{ text: "区位混杂", options: { bold: true, color: C.accent1 } }, { text: "　Location Confounding", options: { fontFace: SERIF, bold: true, color: C.text2, fontSize: 14 } }],
      { x: 1.5, y: 1.72, w: 4.9, h: 0.5, fontSize: 19, valign: "middle", objectName: "challenge 1 head" });
    txt(s, "好东西往往扎堆：二、三环内的小区更老、离地铁更近、学校也更好。", { x: 0.85, y: 2.36, w: 5.45, h: 0.55, fontSize: 14, objectName: "challenge 1 body" });
    const node = (x, y, w, t, fill, name) => {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.46, rectRadius: 0.08, fill: { color: fill }, line: { color: fill }, objectName: name + " box" });
      txt(s, t, { x, y, w, h: 0.46, fontSize: 14, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: name + " label" });
    };
    node(2.77, 3.0, 1.6, "区位 / 地段", HEX.navy, "dag location");
    node(1.0, 3.92, 1.85, "近地铁 · 房龄", HEX.blue, "dag treatment");
    node(4.3, 3.92, 1.85, "房价", HEX.red, "dag price");
    arrow(s, 3.15, 3.46, 2.2, 3.92, "dag arrow location to treatment");
    arrow(s, 4.0, 3.46, 4.95, 3.92, "dag arrow location to price");
    arrow(s, 2.85, 4.15, 4.3, 4.15, "dag arrow treatment to price", { dashType: "dash" });
    txt(s, "?", { x: 3.35, y: 3.78, w: 0.45, h: 0.32, fontSize: 15, bold: true, color: C.accent2, align: "center", objectName: "dag question mark" });
    txt(s, [{ text: "直接比较“近地铁 / 不近地铁”，量到的可能是地段", options: { bullet: true, breakLine: true } },
      { text: "4,035 个小区中仅 570 个内部有近 / 不近地铁之分", options: { bullet: true } }],
    { x: 0.85, y: 4.55, w: 5.45, h: 0.72, fontSize: 14, paraSpaceAfter: 4, objectName: "challenge 1 bullets" });
    card(s, 0.85, 5.4, 5.45, 0.45, "challenge 1 pointer", HEX.ntint);
    txt(s, "→ 03 章：小区固定效应 / 小区嵌入，把区位控制到小区", { x: 1.0, y: 5.4, w: 5.2, h: 0.45, fontSize: 14, bold: true, color: C.accent1, valign: "middle", objectName: "challenge 1 pointer text" });
    // ② 模型不可比
    txt(s, [{ text: "模型不可比", options: { bold: true, color: C.accent1 } }, { text: "　Model Comparability", options: { fontFace: SERIF, bold: true, color: C.text2, fontSize: 14 } }],
      { x: 7.69, y: 1.72, w: 4.9, h: 0.5, fontSize: 19, valign: "middle", objectName: "challenge 2 head" });
    txt(s, "机器学习预测更准，但没有“系数”；三类模型看到的位置信息也各不相同。", { x: 7.04, y: 2.36, w: 5.45, h: 0.55, fontSize: 14, objectName: "challenge 2 body" });
    [["table", "OLS", "输出：系数 β", "区位：区/小区"], ["tree", "LightGBM", "输出：预测值", "区位：区/经纬度"], ["brain", "MLP", "输出：预测值", "区位：区/小区嵌入"]].forEach(([ic, n, a, b], i) => {
      const x = 7.04 + i * 1.85;
      card(s, x, 2.98, 1.7, 1.42, `model chip ${i + 1}`, "FFFFFF");
      iconCircle(s, x + 0.12, 3.08, 0.42, ic, i === 0 ? HEX.navy : HEX.red, `model chip ${i + 1}`);
      txt(s, n, { x: x + 0.6, y: 3.08, w: 1.05, h: 0.42, fontSize: 13, bold: true, valign: "middle", objectName: `model chip name ${i + 1}` });
      txt(s, [{ text: a, options: { breakLine: true } }, { text: b }], { x: x + 0.12, y: 3.6, w: 1.55, h: 0.72, fontSize: 12, color: C.text2, paraSpaceAfter: 2, objectName: `model chip text ${i + 1}` });
    });
    txt(s, [{ text: "OLS 系数与 ML 特征重要性不在同一尺度", options: { bullet: true, breakLine: true } },
      { text: "信息不同的模型结论不同：分不清是模型还是信息", options: { bullet: true } }],
    { x: 7.04, y: 4.55, w: 5.45, h: 0.72, fontSize: 14, paraSpaceAfter: 4, objectName: "challenge 2 bullets" });
    card(s, 7.04, 5.4, 5.45, 0.45, "challenge 2 pointer", HEX.ntint);
    txt(s, "→ 03 章：按信息集对齐 + 反事实平均边际效应（AME）", { x: 7.19, y: 5.4, w: 5.2, h: 0.45, fontSize: 14, bold: true, color: C.accent1, valign: "middle", objectName: "challenge 2 pointer text" });
    takeaway(s, [{ text: "核心问题：" }, red("把区位控制到多细、换用什么模型，地铁与房龄的“价格”会不会变？")]);
    notes(s, "0:45", "要回答这些问题，有两大挑战。第一是区位混杂：好东西往往扎堆，二、三环里的小区更老、离地铁更近、学校更好。区位同时影响“近不近地铁”和房价，直接比较，量到的可能是地段。数据里 4,035 个小区只有 570 个内部有近地铁和不近地铁之分。第二是模型不可比：机器学习没有系数，三类模型看到的位置信息也不同，结论不一样时分不清是模型还是信息造成的。这两个挑战都在第三章解决。");
  }

  // ================= 1.3 已有研究与本文思路 =================
  {
    const s = content("1.3", "已有研究与本文思路", "Related Work & Key Idea", "01 研究背景与动机");
    head(s, 0.6, 1.5, 8, "已有研究及其局限", "Related Work & Limitations", "related work head");
    const rows = [
      ["特征价格理论", "Rosen (1974)", "系数 ≈ 各项特征的隐含价格", "前提：区位等其他特征已被控制"],
      ["交通与学区", "Gibbons & Machin (2005); Black (1999); Zheng & Kahn (2008)", "地铁、学校被资本化进房价", "公共品与好区位同现，对区位控制敏感"],
      ["限购政策", "Du & Zhang (2015); Sun et al. (2017)", "限购抑制房价涨幅与成交量", "本文覆盖 2014 放松至 2017 收紧"],
      ["机器学习", "Mullainathan & Spiess (2017); Ke et al. (2017)", "ML 擅长预测，经济学关心系数", "缺少与 OLS 可比的边际效应"],
    ];
    const body = rows.map((r, i) => {
      const f = i % 2 ? HEX.ntint : HEX.card;
      return [td(r[0], f, { bold: true, color: HEX.navy }), td(r[1], f, { fontFace: SERIF, fontSize: 13 }), td(r[2], f), td(r[3], f, { color: HEX.red })];
    });
    s.addTable([[th("方向"), th("代表文献"), th("主要发现"), th("局限 / 本文的补充")]].concat(body),
      { x: 0.6, y: 1.95, w: 12.13, colW: [1.6, 3.8, 3.15, 3.58], rowH: [0.4, 0.54, 0.54, 0.54, 0.54], fontSize: 14, color: C.text1, valign: "middle",
        margin: [2, 6, 2, 6], border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "related work table" });
    head(s, 0.6, 4.72, 8, "本文思路：问题 → 洞察 → 做法", "Key Idea", "key idea head");
    const flow = [["问题", "地铁、房龄与区位纠缠；ML 与 OLS 说法不一", HEX.slate], ["洞察", "结论取决于模型“看到”多少区位信息，而非模型本身", HEX.blue], ["做法", "区 → 小区逐级控制；三类模型按信息集对齐、用 AME 比较", HEX.navy]];
    flow.forEach(([l, t, col], i) => {
      const x = 0.6 + i * 4.125;
      card(s, x, 5.17, 3.75, 0.86, `key idea box ${i + 1}`);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 5.17, w: 0.78, h: 0.86, rectRadius: 0.08, fill: { color: col }, line: { color: col }, objectName: `key idea label box ${i + 1}` });
      txt(s, l, { x, y: 5.17, w: 0.78, h: 0.86, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `key idea label ${i + 1}` });
      txt(s, t, { x: x + 0.92, y: 5.17, w: 2.72, h: 0.86, fontSize: 14, valign: "middle", objectName: `key idea text ${i + 1}` });
      if (i < 2) txt(s, "→", { x: x + 3.75, y: 5.17, w: 0.375, h: 0.86, fontSize: 20, bold: true, color: C.accent2, align: "center", valign: "middle", objectName: `key idea arrow ${i + 1}` });
    });
    takeaway(s, [{ text: "本文贡献：" }, red("区级 vs 小区级系统对比　·　质量调整价格指数 + 周度事件研究　·　按信息集对齐的模型比较")]);
    notes(s, "0:40", "已有文献从 Rosen 的特征价格理论出发，发现地铁、学校会被资本化进房价，也研究了北京限购的效果；但公共品和好区位总是同时出现。机器学习文献则提醒我们：预测准，不等于参数对。所以本文的思路是：问题在于区位纠缠、模型说法不一；洞察是，结论取决于模型看到多少区位信息；做法是从区到小区逐级控制，并让三类模型按信息集对齐、用同一把尺子比较。");
  }

  // ================= 2.1 数据 =================
  pres.addSection({ title: "02 数据与变量" });
  {
    const s = content("2.1", "数据与变量：29.5 万条成交，覆盖 3,736 个小区", "Data & Variables: Lianjia Transactions, 2011–2017", "02 数据与变量");
    head(s, 0.6, 1.5, 3.6, "样本", "Sample", "sample head");
    const st = [["295,430", "清洗后样本（保留原始数据的 92.7%）", C.accent2], ["3,736", "个小区，分属 13 个区（含亦庄开发区）", C.accent1], ["79 个月", "成交时间 2011.06 – 2017.12", C.accent1]];
    st.forEach(([v, l, col], i) => {
      const y = 1.98 + i * 1.0;
      txt(s, v, { x: 0.6, y, w: 3.55, h: 0.5, fontSize: 28, bold: true, color: col, valign: "middle", objectName: `data stat value ${i + 1}` });
      txt(s, l, { x: 0.6, y: y + 0.5, w: 3.55, h: 0.42, fontSize: 13, color: C.text2, objectName: `data stat label ${i + 1}` });
    });
    card(s, 0.6, 5.05, 3.6, 0.98, "cleaning card", HEX.ntint);
    txt(s, [{ text: "剔除 23,421 条：", options: { bold: true, color: C.accent1, breakLine: true } },
      { text: "建成年代缺失或异常 19,119 · 价格 / 面积异常 1,206 · 其他 3,096" }],
    { x: 0.75, y: 5.05, w: 3.35, h: 0.98, fontSize: 13, valign: "middle", objectName: "cleaning text" });
    s.addImage({ path: path.join(FIG, "fig2_district_map.png"), x: 4.45, y: 1.5, w: 8.28, h: 8.28 * 860 / 2157, objectName: "district boxplot and map" });
    card(s, 4.45, 5.18, 8.28, 0.85, "variables card");
    txt(s, [{ text: "因变量：", options: { bold: true } }, { text: "ln（成交单价，元/㎡）", options: { breakLine: true } },
      { text: "特征：", options: { bold: true } }, { text: "面积 · 户型 · 楼层 · 房龄 · 建筑类型与结构 · 装修 · 梯户比 · 电梯 · 近地铁 · 满五年" }],
    { x: 4.65, y: 5.18, w: 7.9, h: 0.85, fontSize: 14, valign: "middle", paraSpaceAfter: 2, objectName: "variables text" });
    takeaway(s, [{ text: "强烈的中心—外围梯度：" }, red("西城、东城单价中位数超过 6 万元/㎡，顺义、房山、门头沟仅约 2–2.5 万元/㎡")]);
    notes(s, "0:40", "数据来自 Kaggle 公开的链家成交记录，原始约 31.9 万条。剔除建成年代缺失、价格面积异常等记录后，保留 29.5 万条，覆盖 3,736 个小区、13 个区，时间从 2011 年 6 月到 2017 年 12 月。左图是各区单价分布，右图是空间分布，中心—外围梯度非常明显。因变量是对数单价，特征包括面积、楼层、房龄、电梯、近地铁等。");
  }

  // ================= 3.1 特征价格回归 =================
  pres.addSection({ title: "03 研究设计" });
  {
    const s = content("3.1", "基准模型：对数单价特征价格回归", "Hedonic Regression with Fixed Effects", "03 研究设计");
    card(s, 0.6, 1.5, 12.13, 0.8, "equation card", HEX.ntint);
    const it = (t, o) => ({ text: t, options: Object.assign({ italic: true }, o || {}) });
    const sub = (t) => ({ text: t, options: { italic: true, subscript: true } });
    txt(s, [{ text: "ln " }, it("P"), sub("ijt"), { text: " = " }, it("X"), { text: "′" }, sub("ijt"), it("β"), { text: " + " }, it("μ"), sub("d(j)"),
      { text: " + " }, it("τ"), sub("t"), { text: " + " }, it("ε"), sub("ijt")],
    { x: 0.9, y: 1.5, w: 10.5, h: 0.8, fontSize: 26, fontFace: SERIF, align: "center", valign: "middle", objectName: "hedonic equation" });
    txt(s, "（1）", { x: 11.5, y: 1.5, w: 1.0, h: 0.8, fontSize: 16, color: C.text2, align: "right", valign: "middle", objectName: "equation number" });
    const terms = [["X", "住房特征", "ln面积、户型、楼层、房龄分段、电梯、近地铁、满五年、装修与结构"],
      ["μ", "区位固定效应", ["13 个区或 3,736 个小区", "吸收地段、学校等区位因素"]],
      ["τ", "时间固定效应", "年份或年月；年月效应即质量调整后的价格指数"],
      ["β", "隐含价格", [[{ text: "虚拟变量的溢价 = e" }, { text: "β", options: { superscript: true } }, { text: " − 1", options: { breakLine: true } }], "标准误在小区层面聚类"]]];
    terms.forEach(([sym, h, d], i) => {
      const x = 0.6 + i * 3.07;
      card(s, x, 2.48, 2.92, 1.4, `term card ${i + 1}`);
      txt(s, [{ text: sym, options: { fontFace: SERIF, italic: true, color: C.accent2, fontSize: 22 } }, { text: "　" + h, options: { bold: true } }],
        { x: x + 0.2, y: 2.55, w: 2.6, h: 0.45, fontSize: 15, valign: "middle", objectName: `term head ${i + 1}` });
      const runs = typeof d === "string" ? d : d.flatMap((p, j) => (typeof p === "string" ? [{ text: p, options: { breakLine: j < d.length - 1 } }] : p));
      txt(s, runs, { x: x + 0.2, y: 3.02, w: 2.6, h: 0.82, fontSize: 13, color: C.text2, objectName: `term desc ${i + 1}` });
    });
    head(s, 0.6, 4.02, 8, "三个逐步加强的设定", "Specifications", "spec head");
    const spec = [["M1", "区固定效应", "年份", "同一区内的不同房源", "0.759"], ["M2", "区固定效应", "年月", "同一区内的不同房源", "0.795"], ["M3", "小区固定效应", "年月", "同一小区内部的差异", "0.931"]];
    s.addTable([[th("设定"), th("区位控制"), th("时间控制"), th("识别来源"), th("R²")]].concat(spec.map((r, i) => {
      const f = i === 2 ? HEX.rtint : HEX.card;
      return [td(r[0], f, { bold: true, align: "center" }), td(r[1], f, { align: "center", bold: i === 2, color: i === 2 ? HEX.red : HEX.ink }), td(r[2], f, { align: "center" }), td(r[3], f), td(r[4], f, { align: "center" })];
    })), { x: 0.6, y: 4.45, w: 7.75, colW: [0.9, 1.9, 1.3, 2.75, 0.9], rowH: 0.4, fontSize: 14, color: C.text1, valign: "middle", margin: [2, 6, 2, 6],
      border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "specification table" });
    card(s, 8.6, 4.45, 4.13, 1.6, "why m3 card", HEX.rtint);
    txt(s, [{ text: "为什么要做 M3？", options: { bold: true, color: C.accent2, fontSize: 16, breakLine: true } },
      { text: "只比较同一小区里的房子：地段、学校、离地铁远近都相同，剩下的差异才是特征本身的价格。" }],
    { x: 8.8, y: 4.45, w: 3.78, h: 1.6, fontSize: 14, valign: "middle", paraSpaceAfter: 4, objectName: "why m3 text" });
    takeaway(s, [{ text: "M1 → M3 逐步加强区位控制：" }, red("哪个系数随之大幅变化，就说明它混入了区位")]);
    notes(s, "0:35", "基准模型是对数单价的特征价格回归：X 是住房特征，μ 是区位固定效应，τ 是时间固定效应，系数 β 就是隐含价格。我估计了三个逐步加强的设定：M1、M2 控制到区，M3 换成小区固定效应，只比较同一小区内部的房子，R² 从 0.80 升到 0.93。如果某个系数从 M2 到 M3 大幅变化，就说明它混入了区位。");
  }

  // ================= 3.2 机器学习与 AME =================
  {
    const s = content("3.2", "机器学习模型与可比的边际效应", "Machine Learning & Comparable Marginal Effects", "03 研究设计");
    const ms = [["tree", "LightGBM", "梯度提升树", ["自动捕捉非线性与交互；区作为类别变量输入", "B 组加入经纬度；学习率 0.08，127 叶，早停"]],
      ["brain", "MLP + 嵌入层", "多层感知机", ["区 4 维、月份 8 维、小区 16 维嵌入：“位置指纹”", "512–256–64 三层 ReLU，AdamW 训练 30 轮"]]];
    ms.forEach(([ic, n, sub, pts], i) => {
      const x = 0.6 + i * 6.19;
      card(s, x, 1.5, 5.94, 1.55, `ml model card ${i + 1}`);
      iconCircle(s, x + 0.25, 1.64, 0.56, ic, HEX.red, `ml model ${i + 1}`);
      txt(s, [{ text: n, options: { bold: true, color: C.accent1 } }, { text: "　" + sub, options: { fontSize: 14, color: C.text2 } }],
        { x: x + 0.95, y: 1.64, w: 4.75, h: 0.56, fontSize: 18, valign: "middle", objectName: `ml model head ${i + 1}` });
      txt(s, pts.map((p, j) => ({ text: p, options: { bullet: true, breakLine: j < pts.length - 1 } })),
        { x: x + 0.25, y: 2.3, w: 5.5, h: 0.65, fontSize: 14, paraSpaceAfter: 4, objectName: `ml model points ${i + 1}` });
    });
    head(s, 0.6, 3.25, 7.4, "两组信息集", "Information Sets", "info set head");
    const f1 = HEX.card, f2 = HEX.ntint;
    const c2 = (a, b, f, o) => td(a + "\n" + b, f, Object.assign({ align: "center" }, o || {}));
    s.addTable([
      [th("信息集"), th("OLS"), th("LightGBM"), th("MLP")],
      [c2("A：区级", "住房特征 + 区 + 月份", f1, { bold: true, align: "left" }), c2("M2", "（区 FE）", f1), c2("LightGBM-A", "（区作类别）", f1), c2("MLP-A", "（区、月份嵌入）", f1)],
      [c2("B：小区级", "再加入小区级位置", f2, { bold: true, align: "left", color: HEX.red }), c2("M3", "（小区 FE）", f2), c2("LightGBM-B", "（+ 经纬度）", f2), c2("MLP-B", "（+ 小区嵌入）", f2)],
    ], { x: 0.6, y: 3.7, w: 7.4, colW: [2.4, 1.45, 1.75, 1.8], rowH: [0.42, 0.78, 0.78], fontSize: 14, color: C.text1, valign: "middle", margin: [2, 6, 2, 6],
      border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "information set table" });
    txt(s, "B 组三个模型都看到小区级位置，只是表达方式不同：固定效应、经纬度、嵌入向量", { x: 0.6, y: 5.75, w: 7.4, h: 0.3, fontSize: 12, color: C.text2, objectName: "information set note" });
    card(s, 8.25, 3.25, 4.48, 2.8, "ame card", HEX.rtint);
    txt(s, "同一把尺子：反事实平均边际效应", { x: 8.45, y: 3.37, w: 4.1, h: 0.4, fontSize: 16, bold: true, color: C.accent2, valign: "middle", objectName: "ame head" });
    txt(s, [{ text: "AME = exp{ E[ " }, { text: "f", options: { italic: true } }, { text: "(" }, { text: "x", options: { italic: true } }, { text: ", " },
      { text: "D", options: { italic: true } }, { text: "=1) − " }, { text: "f", options: { italic: true } }, { text: "(" }, { text: "x", options: { italic: true } }, { text: ", " },
      { text: "D", options: { italic: true } }, { text: "=0) ] } − 1" }],
    { x: 8.45, y: 3.85, w: 4.1, h: 0.45, fontSize: 16, fontFace: SERIF, align: "center", valign: "middle", objectName: "ame formula" });
    txt(s, [{ text: "把每套房的“近地铁”在 0 / 1 间切换，比较预测的对数单价", options: { bullet: true, breakLine: true } },
      { text: "对 OLS 恰为 exp(β) − 1", options: { bullet: true, breakLine: true } },
      { text: "面积用 +10% 的反事实算弹性；房龄用部分依赖曲线（PDP）", options: { bullet: true } }],
    { x: 8.45, y: 4.42, w: 4.15, h: 1.55, fontSize: 14, paraSpaceAfter: 4, objectName: "ame body" });
    takeaway(s, [{ text: "可比的前提：" }, red("信息相同（A / B 组）＋ 尺子相同（AME）"), { text: "；统一 80/20 划分，测试集 59,133 条" }]);
    notes(s, "0:40", "机器学习用两个模型：LightGBM 是梯度提升树，自动捕捉非线性和交互；MLP 用嵌入层给每个区、每个小区学一个“位置指纹”。为了公平比较，我设了两组信息集：A 组只知道在哪个区，B 组再加小区级位置。尺子是反事实平均边际效应：把每套房的“近地铁”在 0 和 1 之间切换，看预测价格平均变多少，对 OLS 正好等于 e 的 β 次方减 1。");
  }

  // ================= 4.1 城区溢价 =================
  pres.addSection({ title: "04 实证结果" });
  {
    const s = content("4.1", "城区溢价：区位是第一定价因素", "District Premium: Location Comes First", "04 实证结果");
    const labels = dist.map((r) => r._);
    s.addChart(pres.charts.BAR, [
      { name: "OLS-M2", labels, values: dist.map((r) => r["OLS-M2"]) },
      { name: "LightGBM-A", labels, values: dist.map((r) => r["LightGBM-A"]) },
      { name: "MLP-A", labels, values: dist.map((r) => r["MLP-A"]) },
    ], Object.assign(AX(), { x: 0.6, y: 1.5, w: 8.35, h: 4.55, barDir: "col", barGrouping: "clustered", barGapWidthPct: 45, chartColors: [HEX.navy, HEX.blue, HEX.gold],
      showLegend: true, legendPos: "t", valAxisTitle: "相对朝阳区的溢价（%）", showValAxisTitle: true, valAxisTitleFontSize: 12, valAxisTitleColor: HEX.muted,
      catAxisLabelPos: "low", valAxisMinVal: -60, valAxisMaxVal: 60, valAxisMajorUnit: 20, objectName: "district premium chart" }));
    card(s, 9.2, 1.5, 3.53, 4.55, "district takeaway card", HEX.ntint);
    txt(s, [{ text: "结果解读", options: { bold: true, color: C.accent1 } }, { text: "　Takeaways", options: { fontFace: SERIF, bold: true, color: C.text2, fontSize: 13 } }],
      { x: 9.4, y: 1.62, w: 3.2, h: 0.4, fontSize: 16, valign: "middle", objectName: "district takeaway head" });
    [["+55%", "西城", C.accent2], ["+37%", "东城", C.accent2], ["+30%", "海淀", C.accent2], ["−46%", "房山", C.accent1]].forEach(([v, l, col], i) => {
      const x = 9.4 + (i % 2) * 1.6, y = 2.12 + Math.floor(i / 2) * 0.82;
      txt(s, v, { x, y, w: 1.5, h: 0.48, fontSize: 24, bold: true, color: col, valign: "middle", objectName: `district stat value ${i + 1}` });
      txt(s, l + " vs 朝阳", { x, y: y + 0.48, w: 1.5, h: 0.28, fontSize: 12, color: C.text2, objectName: `district stat label ${i + 1}` });
    });
    txt(s, [{ text: "三类模型几乎重合，最大差 5.3 个百分点（东城）", options: { bullet: { code: "2713" }, breakLine: true } },
      { text: "西城、东城、海淀也是名校最集中的区 → 可理解为学区价值", options: { bullet: { code: "2713" }, breakLine: true } },
      { text: "东西城溢价在上涨期扩大，2016 年达 56%", options: { bullet: { code: "2713" } } }],
    { x: 9.4, y: 3.85, w: 3.2, h: 2.1, fontSize: 13, paraSpaceAfter: 6, objectName: "district takeaway bullets" });
    takeaway(s, [{ text: "同一套“标准住房”：" }, red("西城单价约为房山的 2.9 倍"), { text: " —— 区位是第一定价因素" }]);
    notes(s, "0:40", "第一个结果：区位是第一定价因素。控制住房特征后，同样一套房，在西城比朝阳贵 55%，东城贵 37%，海淀贵 30%，房山便宜 46%，西城单价约是房山的 2.9 倍。三种颜色是三类模型，几乎重合。西城、东城、海淀也是名校最集中的区，所以这部分溢价可以理解为学区价值；而且核心区溢价在房价上涨期从 30% 扩大到 56%。");
  }

  // ================= 4.2 地铁与房龄 =================
  {
    const s = content("4.2", "地铁溢价与房龄折旧：都取决于区位控制", "Subway Premium & Depreciation Hinge on Location Controls", "04 实证结果");
    const models = ["OLS", "LightGBM", "MLP"];
    const subA = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => meRow(m)["近地铁 %"]);
    const subB = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => meRow(m)["近地铁 %"]);
    const sA = [{ name: "A：只控制到区", labels: models }, { name: "B：控制到小区", labels: models }];
    const opt = (x, title, min, max, unit, name) => Object.assign(AX(), { x, y: 1.5, w: 5.95, h: 3.3, barDir: "col", barGrouping: "clustered", barGapWidthPct: 60,
      chartColors: [HEX.slate, HEX.red], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t",
      title, showTitle: true, valAxisMinVal: min, valAxisMaxVal: max, valAxisMajorUnit: unit, catAxisLabelPos: "low", objectName: name });
    s.addChart(pres.charts.BAR, [Object.assign({}, sA[0], { values: subA }), Object.assign({}, sA[1], { values: subB })], opt(0.6, "近地铁溢价（%）", -4, 12, 4, "subway premium chart"));
    s.addChart(pres.charts.BAR, [Object.assign({}, sA[0], { values: oldAge("A") }), Object.assign({}, sA[1], { values: oldAge("B") })], opt(6.78, "房龄 40 年以上 vs 0–5 年（%）", -20, 10, 5, "old building chart"));
    txt(s, "OLS 为 40 年以上分段系数；LightGBM、MLP 为 42–50 年部分依赖曲线的均值", { x: 6.78, y: 4.82, w: 5.95, h: 0.26, fontSize: 10, color: C.text2, align: "center", objectName: "old building chart note" });
    const why = [["地铁：区级 +9.9% → 小区级 −0.6%", ["近地铁基本是小区属性：4,035 个小区仅 570 个内部有变化", "区级比较量到的其实是“地铁沿线的好地段”"]],
      ["房龄 40 年以上：区级 +5% → 小区级 −8%", ["老公房集中在二、三环，好地段掩盖了折旧", "控制到小区后：约每 10 年折价 2%"]]];
    why.forEach(([h, d], i) => {
      const x = 0.6 + i * 6.18;
      card(s, x, 5.12, 5.95, 0.96, `interpretation card ${i + 1}`, HEX.ntint);
      txt(s, [{ text: h, options: { bold: true, color: C.accent2, breakLine: true } }, { text: d[0], options: { breakLine: true } }, { text: d[1] }],
        { x: x + 0.2, y: 5.12, w: 5.6, h: 0.96, fontSize: 13, valign: "middle", paraSpaceAfter: 1, objectName: `interpretation text ${i + 1}` });
    });
    takeaway(s, [{ text: "北京房价主要是区位（土地）的价格：" }, red("地铁与房龄的“价格”，取决于区位控制得多细")]);
    notes(s, "0:55", "第二个结果是全文最关键的一页。灰色是只控制到区，红色是控制到小区。左图：只控制到区时，三类模型都说近地铁贵 8% 到 10%；控制到小区后，溢价降到接近零。右图更反直觉：只控制到区时，40 年以上的老房反而比新房贵约 5%；控制到小区后，变成便宜约 8%。原因在下面：近地铁基本是小区属性，区级比较量到的是“地铁沿线的好地段”；老公房集中在二、三环，好地段掩盖了折旧。真实折旧大约是每 10 年 2%，远低于建筑的物理折旧——北京房价主要是土地、也就是区位的价格。");
  }

  // ================= 4.3 价格指数与政策 =================
  {
    const s = content("4.3", "价格指数与调控政策：317 新政才让价格转跌", "Hedonic Price Index & Purchase Restrictions", "04 实证结果");
    const labels = idx.map((r) => (r._.slice(5, 7) === "01" ? r._.slice(0, 4) : ""));
    s.addChart(pres.charts.LINE, [
      { name: "原始成交单价中位数（未调整）", labels, values: idx.map((r) => r.raw_median) },
      { name: "质量调整后的特征价格指数（M2）", labels, values: idx.map((r) => r.hedonic_M2) },
    ], Object.assign(AX(), { x: 0.6, y: 1.5, w: 7.95, h: 3.55, chartColors: [HEX.slate, HEX.red], lineSize: 2.5, lineDataSymbol: "none",
      showLegend: true, legendPos: "t", catAxisLabelFrequency: 1, catAxisLabelRotate: 0, valAxisMinVal: 50, valAxisMaxVal: 300, valAxisMajorUnit: 50,
      valAxisTitle: "2012 年平均 = 100", showValAxisTitle: true, valAxisTitleFontSize: 12, valAxisTitleColor: HEX.muted, objectName: "price index chart" }));
    const short = ["2012 平稳期", "京二十条后", "宽松期", "“930”收紧后", "“317”新政后"];
    regimes.forEach((r, i) => {
      const x = 0.6 + i * 1.613, v = r["累计涨幅%"];
      card(s, x, 5.2, 1.5, 0.87, `regime card ${i + 1}`);
      txt(s, (v > 0 ? "+" : "") + v.toFixed(1).replace("-", "−") + "%", { x: x + 0.05, y: 5.24, w: 1.4, h: 0.44, fontSize: 18, bold: true, color: v > 5 ? C.accent2 : v < -5 ? C.accent1 : C.text1, align: "center", valign: "middle", objectName: `regime value ${i + 1}` });
      txt(s, short[i], { x: x + 0.05, y: 5.68, w: 1.4, h: 0.3, fontSize: 12, color: C.text2, align: "center", objectName: `regime label ${i + 1}` });
    });
    const evc = [["“930”新政（2016.09）", "2.3% → 0.1%", "−51%", "涨势暂停，约两个月后恢复上涨", HEX.card],
      ["“317”新政（2017.03）", "1.5% → −0.6%", "−80%", "价格由涨转跌，12–20 周后低 9.3%", HEX.rtint]];
    evc.forEach(([h, g, v, d, fill], i) => {
      const y = 1.5 + i * 2.33;
      card(s, 8.8, y, 3.93, 2.2, `event card ${i + 1}`, fill);
      txt(s, h, { x: 9.0, y: y + 0.12, w: 3.55, h: 0.42, fontSize: 16, bold: true, color: C.accent1, valign: "middle", objectName: `event head ${i + 1}` });
      txt(s, g, { x: 9.0, y: y + 0.6, w: 2.45, h: 0.5, fontSize: 20, bold: true, color: C.accent2, valign: "middle", objectName: `event growth ${i + 1}` });
      txt(s, "周均涨幅（前后 8 周）", { x: 9.0, y: y + 1.1, w: 2.45, h: 0.28, fontSize: 11, color: C.text2, objectName: `event growth label ${i + 1}` });
      txt(s, v, { x: 11.55, y: y + 0.6, w: 1.0, h: 0.5, fontSize: 20, bold: true, color: C.text1, valign: "middle", objectName: `event volume ${i + 1}` });
      txt(s, "周成交量", { x: 11.55, y: y + 1.1, w: 1.0, h: 0.28, fontSize: 11, color: C.text2, objectName: `event volume label ${i + 1}` });
      txt(s, d, { x: 9.0, y: y + 1.5, w: 3.55, h: 0.55, fontSize: 14, valign: "middle", objectName: `event desc ${i + 1}` });
    });
    takeaway(s, [red("“930”只让涨势暂停；“317”认房又认贷才让价格转跌"), { text: " —— 两次都是“量先于价”" }]);
    notes(s, "0:55", "第三个结果关于政策。我用月度固定效应构造了质量调整后的价格指数，2012 年等于 100，2017 年 4 月达到峰值 283，五年多涨了约 1.8 倍。灰线是原始中位数，峰值附近低于红线，因为高峰期成交向郊区倾斜。下面是各政策阶段：宽松期两年涨 70%；2016 年“930”之后半年又涨了 25.6%。右边是周度事件研究：“930”后周涨幅从 2.3% 降到 0.1%，成交量减半，但两个月后恢复上涨；“317”认房又认贷后，价格由涨转跌，成交量降了 80%。两次都是量先于价。");
  }

  // ================= 5.1 模型比较 =================
  pres.addSection({ title: "05 模型比较" });
  {
    const s = content("5.1", "预测精度与边际效应：信息集比模型更重要", "Predictive Accuracy vs. Consistent Marginal Effects", "05 模型比较");
    const models = ["OLS", "LightGBM", "MLP"];
    const mA = ["OLS-M2", "LightGBM-A", "MLP-A"].map((m) => perfRow(m).MAPE_pct);
    const mB = ["OLS-M3", "LightGBM-B", "MLP-B"].map((m) => perfRow(m).MAPE_pct);
    s.addChart(pres.charts.BAR, [{ name: "A：只控制到区", labels: models, values: mA }, { name: "B：控制到小区", labels: models, values: mB }],
      Object.assign(AX(), { x: 0.6, y: 1.5, w: 5.6, h: 4.55, barDir: "col", barGrouping: "clustered", barGapWidthPct: 60, chartColors: [HEX.slate, HEX.red],
        showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t", valAxisMinVal: 0, valAxisMaxVal: 20,
        title: "测试集 MAPE（%，越低越好）", showTitle: true, catAxisLabelPos: "low", objectName: "mape chart" }));
    head(s, 6.45, 1.5, 6.28, "平均边际效应", "Average Marginal Effects", "me table head");
    const cols = ["近地铁 %", "有电梯 %", "满五年 %", "面积弹性"];
    const fmt = (v, k) => (k === "面积弹性" ? v.toFixed(2) : v.toFixed(1)).replace("-", "−");
    const rowsA = ["OLS-M2", "LightGBM-A", "MLP-A"], rowsB = ["OLS-M3", "LightGBM-B", "MLP-B"];
    const mk = (m, f, b) => [td(m, f, { bold: true })].concat(cols.map((k) => td(fmt(meRow(m)[k], k), f, { align: "center", bold: b && k === "近地铁 %", color: b && k === "近地铁 %" ? HEX.red : HEX.ink })));
    s.addTable([[th("模型"), th("近地铁 %"), th("电梯 %"), th("满五年 %"), th("面积弹性")]]
      .concat(rowsA.map((m) => mk(m, HEX.card, false)), rowsB.map((m) => mk(m, HEX.ntint, true))),
    { x: 6.45, y: 1.95, w: 6.28, colW: [1.68, 1.15, 1.15, 1.15, 1.15], rowH: 0.38, fontSize: 14, color: C.text1, valign: "middle", margin: [2, 6, 2, 6],
      border: { type: "solid", pt: 1, color: "FFFFFF" }, objectName: "marginal effect table" });
    card(s, 6.45, 4.82, 6.28, 1.23, "model takeaway card", HEX.ntint);
    txt(s, [{ text: "加入小区位置，MAPE 几乎减半（OLS：16.9% → 8.9%）", options: { bullet: { code: "2713" }, breakLine: true } },
      { text: "B 组 ML 的地铁溢价略高：经纬度、嵌入不像固定效应那样完全吸收小区均值", options: { bullet: { code: "2713" } } }],
    { x: 6.65, y: 4.82, w: 5.95, h: 1.23, fontSize: 13, valign: "middle", paraSpaceAfter: 6, objectName: "model takeaway text" });
    takeaway(s, [{ text: "机器学习预测更准（LightGBM-B：MAPE 6.4%，R² 0.955），" }, red("但结论差异来自信息集，而不是模型")]);
    notes(s, "0:40", "接下来是模型比较。左图是测试集平均百分比误差，越低越好。LightGBM 在两组里都最准，B 组只有 6.4%。但更重要的是，从 A 组到 B 组，误差几乎减半，加信息比换模型提升更大。右表是边际效应：A 组三类模型的地铁溢价都在 8% 到 10%，B 组都降到 0 到 3%；电梯、满五年也是同样的规律。所以结论的差异来自信息集，而不是模型。");
  }

  // ================= 6.1 主要发现与讨论 =================
  pres.addSection({ title: "06 讨论与总结" });
  {
    const s = content("6.1", "主要发现与讨论", "Overall Findings and Discussion", "06 讨论与总结");
    const rows = [
      ["pin", "区位决定房价", "Location", ["西城、东城、海淀相对朝阳溢价 30%–55%，远郊区折价 27%–46%", "成交时间与区位合计贡献了 LightGBM 九成以上的增益"]],
      ["subway", "地铁与房龄看控制", "Subway & Age", ["区级约 10% 的地铁溢价，几乎全部来自小区之间的区位差异", "控制到小区后，老房约每 10 年折价 2%，40 年以上约折价 8%"]],
      ["calendar", "政策与价格周期", "Policy Cycle", ["质量调整后房价 5 年涨约 1.8 倍；317 新政后价格转跌、周成交量降 80%", "满五年溢价随个税、营业税调整而变化（税收资本化）"]],
      ["balance", "模型比较", "Model Comparison", ["LightGBM 预测最准，MLP 的小区嵌入接近", "同一信息集下，三类模型的边际效应高度一致"]],
      ["lightbulb", "政策启示", "Implications", ["评估地铁、学区等公共品的价值，必须把区位控制到小区", "直接压缩需求的限购（认房又认贷），比单纯调首付更能扭转价格"]],
    ];
    rows.forEach(([ic, zh, en, d], i) => {
      const y = 1.5 + i * 0.93;
      card(s, 0.6, y, 12.13, 0.82, `finding row ${i + 1}`, i === 4 ? HEX.rtint : HEX.card);
      iconCircle(s, 0.8, y + 0.13, 0.56, ic, i === 4 ? HEX.red : HEX.navy, `finding ${i + 1}`);
      txt(s, [{ text: zh, options: { bold: true, color: C.accent1, breakLine: true } }, { text: en, options: { fontFace: SERIF, bold: true, fontSize: 12, color: C.text2 } }],
        { x: 1.6, y, w: 2.45, h: 0.82, fontSize: 16, valign: "middle", objectName: `finding head ${i + 1}` });
      txt(s, [{ text: d[0], options: { breakLine: true } }, { text: d[1] }], { x: 4.15, y, w: 8.4, h: 0.82, fontSize: 14, valign: "middle", objectName: `finding text ${i + 1}` });
    });
    takeaway(s, [{ text: "一句话总结：" }, red("控制了什么，比用什么模型更重要")]);
    notes(s, "0:40", "总结主要发现：区位决定房价；地铁溢价和房龄折旧取决于区位控制得多细；“317”这类直接压缩需求的限购才扭转了价格，满五年溢价也随税收政策变化；机器学习预测更准，但同样信息下结论与 OLS 一致。政策启示是，评估地铁、学区这类公共品的价值，必须把区位控制到小区。一句话：控制了什么，比用什么模型更重要。");
  }

  // ================= 6.2 贡献、局限性与结论 =================
  {
    const s = content("6.2", "贡献、局限性与结论", "Contributions, Limitations, and Conclusion", "06 讨论与总结");
    const cols = [
      ["主要贡献 / Contributions", HEX.navy, "2713", [
        "在同一大样本上系统对比区级与小区级特征价格，揭示地铁溢价、房龄折旧对区位控制的敏感性",
        "构造质量调整月度价格指数，并用周度事件研究刻画“930”“317”前后的价格与成交量",
        "提出按信息集对齐的比较框架，用 AME 把 OLS、LightGBM、MLP 放到同一尺度"]],
      ["局限性 / Limitations", HEX.red, "2717", [
        "系数是条件相关：小区内未观测的质量差异（朝向、学位）无法排除",
        "数据只来自链家，早期样本少、偏向城区",
        "缺少学校信息，城区溢价只能近似学区价值",
        "以随机划分评价精度，未做时间外推验证"]],
      ["未来工作 / Future Work", HEX.blue, "25A1", [
        "利用地铁新线开通做双重差分，识别因果效应",
        "匹配小区对口学校，直接估计学区溢价",
        "按时间切分验证预测，结合挂牌与成交数据"]],
    ];
    cols.forEach(([h, col, code, items], i) => {
      const x = 0.6 + i * 4.125;
      card(s, x, 1.5, 3.88, 3.42, `conclusion column ${i + 1}`);
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.5, w: 3.88, h: 0.52, rectRadius: 0.08, fill: { color: col }, line: { color: col }, objectName: `conclusion column head box ${i + 1}` });
      txt(s, h, { x, y: 1.5, w: 3.88, h: 0.52, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `conclusion column head ${i + 1}` });
      txt(s, items.map((t, j) => ({ text: t, options: { bullet: { code }, breakLine: j < items.length - 1 } })),
        { x: x + 0.2, y: 2.16, w: 3.5, h: 2.68, fontSize: 14, paraSpaceAfter: 8, objectName: `conclusion column items ${i + 1}` });
    });
    card(s, 0.6, 5.07, 12.13, 0.93, "final conclusion card", HEX.rtint);
    txt(s, [{ text: "结论　", options: { bold: true, color: C.accent2 } }, { text: "区位决定北京房价；地铁、房龄的“价格”取决于区位控制得多细；相同信息下，机器学习与 OLS 的经济结论一致。" },
      { text: "→ 控制了什么，比用什么模型更重要。", options: { bold: true, color: C.accent2, softBreakBefore: true } }],
    { x: 0.85, y: 5.07, w: 11.7, h: 0.93, fontSize: 15, valign: "middle", objectName: "final conclusion text" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 6.15, w: 12.13, h: 0.68, rectRadius: 0.08, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: "thank you banner" });
    txt(s, [{ text: "谢谢聆听 / " }, { text: "Thank You", options: { fontFace: SERIF } }], { x: 0.6, y: 6.15, w: 12.13, h: 0.68, fontSize: 22, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: "thank you text" });
    notes(s, "0:30", "本文的贡献有三点，如左列所示。研究也有局限：系数是条件相关，数据只来自链家，缺少学校信息，预测用的是随机划分。下一步可以用地铁新线开通做双重差分、匹配对口学校、按时间切分验证。我的汇报就到这里，谢谢大家，欢迎提问。");
  }

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
}

build().catch((e) => { console.error(e); process.exit(1); });
